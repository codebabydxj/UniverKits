import { createApp } from 'vue'

import ElementPlus from "element-plus"
import * as ElementIcon from "@element-plus/icons-vue"
import zhCN from "element-plus/es/locale/lang/zh-cn"
import "element-plus/dist/index.css"
import "element-plus/theme-chalk/dark/css-vars.css"

import '../src/styles/base.scss'

import { createPinia } from 'pinia'

import App from './App.vue'
import router from './router'

const app = createApp(App)

/** 注册全局element、antd Icons组件 */
const Icons = { ...ElementIcon }
Object.keys(Icons).forEach(key => {
  app.component(key, Icons[key as keyof typeof Icons])
})

app.use(createPinia())
app.use(router).use(ElementPlus, { locale: zhCN })

app.mount('#app')
