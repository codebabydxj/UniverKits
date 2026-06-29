import { createRouter, createWebHistory } from 'vue-router'

const router = createRouter({
  history: createWebHistory(),
  routes: [
    {
      path: '/',
      name: 'home',
      component: () => import('../views/Home/index.vue'),
    },
    {
      path: '/sheets',
      name: 'sheets',
      component: () => import('../views/Univers/Sheets.vue'),
    },
  ],
})

export default router
