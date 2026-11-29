#!/usr/bin/env python3
"""Anonymizes a .docx written by another application, for tests/fixtures/ (see the README there).

    python3 -I tests/fixtures/sources/anonymize.py SOURCE.docx OUT.docx

Everything a person wrote or is named by is replaced, and nothing else is touched: a part with
nothing to replace comes back byte for byte, and in a part that has, only those characters change.

- Text (w:t, w:delText, DrawingML's a:t, a form field's default and list entries, a content
  control's list items, document variables, alt text, WordArt) is scrambled as LibreOffice's own
  test files are: each letter becomes x or X, each digit 0, entities and punctuation stay. So every
  run, paragraph, field result and table keeps its length and shape.
- Authors of comments and tracked changes become Reviewer A, B, …, initials RA, RB; people.xml's
  user IDs likewise. The properties' author, last modified by, title, subject, keywords,
  description, category, company, manager and custom values are scrambled.
- External links become https://example.com/ (e-mail addresses someone@example.com), and an attached
  template's local path C:\\Templates\\Template.dotx, in relationships, field instructions and
  the properties' copy of the links (HLinks).
- Pictures (PNG, JPEG, GIF, BMP, TIFF, the thumbnail) become blank ones of the same size and kind.
  A package with a picture this can't blank (EMF, WMF, PDF) or embedded fonts or objects is refused.
"""
import io
import re
import sys
import zipfile

from PIL import Image


def scramble(text):
    out, i = [], 0
    while i < len(text):
        c = text[i]
        if c == '&':
            j = text.find(';', i)
            if j != -1:
                ent = text[i:j + 1]
                out.append('x' if ent.startswith('&#') else ent)
                i = j + 1
                continue
        out.append(('X' if c.isupper() else 'x') if c.isalpha() else '0' if c.isdigit() else c)
        i += 1
    return ''.join(out)


TEXT_ELEMENTS = r'w:t|w:delText|a:t|dc:creator|cp:lastModifiedBy|dc:title|dc:subject|dc:description|cp:keywords|cp:category|cp:contentStatus|Company|Manager|HyperlinkBase'
TEXT_RE = re.compile(r'<(' + TEXT_ELEMENTS + r')((?:\s[^>]*)?)>([^<]*)</\1>')
VALUE_ATTRS = re.compile(
    r'(<w:(?:default|listEntry|statusText|helpText|docVar)\b[^>]*?\sw:val=")([^"]*)(")'
    r'|(<w:listItem\b[^>]*?\sw:(?:displayText|value)=")([^"]*)(")'
    r'|(\s(?:descr|title|o:title|string|w:tooltip)=")([^"]*)(")')
URL_RE = re.compile(r'(?:https?://|ftp://|www\.)[^"\s<>]*')
MAIL_RE = re.compile(r'mailto:[^"\s<>]*')
EMAIL_RE = re.compile(r'(?<![\w@])[\w.+-]+@[\w-]+(?:\.[\w-]+)+')
PATH_RE = re.compile(r'file:/{0,3}[^"\s<>]*|[A-Za-z]:\\\\?[^"<>]*?\.(?:dotx|dotm|dot|docx|docm|doc)')
NAMESPACE = re.compile(r'https?://(?:schemas\.(?:openxmlformats|microsoft)\.org|purl\.org|www\.w3\.org|schemas\.microsoft\.com|ns\.adobe\.com)/')


def scrub_urls(s):
    s = MAIL_RE.sub('mailto:someone@example.com', s)
    s = EMAIL_RE.sub('someone@example.com', s)
    s = PATH_RE.sub(r'C:\\Templates\\Template.dotx', s)
    return URL_RE.sub(lambda m: m.group(0) if NAMESPACE.match(m.group(0)) or m.group(0).startswith('https://example.com/') else 'https://example.com/', s)


class Authors:
    def __init__(self):
        self.names = {}

    def __call__(self, name):
        if name not in self.names:
            n = len(self.names)
            self.names[name] = 'Reviewer ' + (chr(65 + n) if n < 26 else str(n))
        return self.names[name]


def anonymize_xml(name, xml, authors):
    s = xml
    s = TEXT_RE.sub(lambda m: f'<{m.group(1)}{m.group(2)}>{scramble(m.group(3))}</{m.group(1)}>', s)

    def values(m):
        g = [x for x in m.groups() if x is not None]
        return g[0] + scramble(g[1]) + g[2]
    s = VALUE_ATTRS.sub(values, s)
    s = re.sub(r'(\sw:author=")([^"]*)(")', lambda m: m.group(1) + authors(m.group(2)) + m.group(3), s)
    s = re.sub(r'(\sw:initials=")([^"]*)(")', lambda m: m.group(1) + 'R' + m.group(3), s)
    s = re.sub(r'(\sw15:author=")([^"]*)(")', lambda m: m.group(1) + authors(m.group(2)) + m.group(3), s)
    s = re.sub(r'(\sw15:userId=")([^"]*)(")', lambda m: m.group(1) + authors(m.group(2).split('::')[1] if '::' in m.group(2) else m.group(2)) + m.group(3), s)
    s = re.sub(r'(\sw15:providerId=")([^"]*)(")', r'\1None\3', s)
    if name == 'docProps/app.xml':
        s = re.sub(r'<TitlesOfParts>.*?</TitlesOfParts>', lambda m: re.sub(r'(<vt:lpstr>)([^<]*)', lambda n: n.group(1) + scramble(n.group(2)), m.group(0)), s, flags=re.S)
        s = re.sub(r'(<vt:lpwstr>)([^<]*)', lambda m: m.group(1) + scrub_urls(m.group(2)), s)  # HLinks, Word's copy of the links
    if name == 'docProps/custom.xml':
        s = re.sub(r'(<vt:(?:lpwstr|lpstr)>)([^<]*)', lambda m: m.group(1) + scramble(m.group(2)), s)
    if name.startswith('customXml/item') and not name.startswith('customXml/itemProps'):
        s = re.sub(r'>([^<]*[^\s<][^<]*)<', lambda m: '>' + scramble(m.group(1)) + '<', s)
    s = re.sub(r'(<w:instrText\b[^>]*>)([^<]*)', lambda m: m.group(1) + scrub_urls(m.group(2)), s)
    s = re.sub(r'(\sw:instr=")([^"]*)', lambda m: m.group(1) + scrub_urls(m.group(2)), s)
    if name.endswith('.rels'):
        s = re.sub(r'(<Relationship\b[^>]*\sTarget=")([^"]*)("[^>]*TargetMode="External")',
                   lambda m: m.group(1) + scrub_urls(m.group(2)) + m.group(3), s)
        s = re.sub(r'(<Relationship\b[^>]*TargetMode="External"[^>]*\sTarget=")([^"]*)(")',
                   lambda m: m.group(1) + scrub_urls(m.group(2)) + m.group(3), s)
    return s


def blank(data, name):
    img = Image.open(io.BytesIO(data))
    fmt = img.format
    mode = img.mode if img.mode in ('1', 'L', 'RGB', 'RGBA', 'P', 'LA') else 'RGB'
    fill = {'1': 1, 'L': 255, 'P': 0, 'LA': (255, 0), 'RGBA': (255, 255, 255, 0)}.get(mode, (255, 255, 255))
    out = io.BytesIO()
    Image.new(mode, img.size, fill).save(out, fmt, **({'dpi': img.info['dpi']} if 'dpi' in img.info else {}))
    return out.getvalue()


def main(src, dst):
    zin = zipfile.ZipFile(src)
    authors = Authors()
    with zipfile.ZipFile(dst, 'w') as zout:
        for info in zin.infolist():
            data = zin.read(info)
            name = info.filename
            if re.search(r'\.(xml|rels)$', name, re.I):
                text = data.decode('utf-8')
                new = anonymize_xml(name, text, authors)
                if new != text:
                    data = new.encode('utf-8')
            elif re.search(r'\.(png|jpe?g|gif|bmp|tiff?)$', name, re.I):
                data = blank(data, name)
            elif not info.is_dir():
                sys.exit(f'{src}: {name} can\'t be anonymized here (not a picture this can blank)')
            zout.writestr(info, data, compress_type=info.compress_type)
    print(f'{dst}: authors {sorted(authors.names.values())}')


if __name__ == '__main__':
    main(*sys.argv[1:3])
