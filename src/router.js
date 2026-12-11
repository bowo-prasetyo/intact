import { createRouter, createWebHashHistory } from 'vue-router';
import HomeView from './views/HomeView.vue';
import { currentDoc } from './store.js';
import { watch } from 'vue';
import { lang, languageLoaded, t } from './i18n.js';
import { PAGE_DESCRIPTION, PAGE_TITLE } from './pageLanguages.js';

// Hash history works on GitHub Pages without any server-side rewrites.
const router = createRouter({
  history: createWebHashHistory(),
  routes: [
    { path: '/', name: 'home', component: HomeView },
    {
      path: '/edit',
      name: 'edit',
      component: () => import('./views/EditorView.vue'),
      beforeEnter: () => (currentDoc.value ? true : { name: 'home' }),
    },
    { path: '/about', name: 'about', component: () => import('./views/AboutView.vue') },
    { path: '/:pathMatch(.*)*', redirect: '/' },
  ],
});

// The page's title (and description) in the interface's language, as each language's copy of the
// page has them before any script runs (see pageLanguages.js).
function setTitle() {
  const to = router.currentRoute.value;
  document.title = to.name === 'edit' && currentDoc.value ? `${currentDoc.value.name} – Intact` : t(PAGE_TITLE);
  document.querySelector('meta[name="description"]')?.setAttribute('content', t(PAGE_DESCRIPTION));
}
router.afterEach(setTitle);
watch(lang, () => languageLoaded().then(setTitle)); // once its strings have loaded

export default router;
