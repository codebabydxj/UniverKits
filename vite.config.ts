import { fileURLToPath, URL } from 'node:url'

import { defineConfig, loadEnv, UserConfig, ConfigEnv } from 'vite'
import vue from '@vitejs/plugin-vue'
import vueJsx from '@vitejs/plugin-vue-jsx'
import vueDevTools from 'vite-plugin-vue-devtools'
import dts from 'vite-plugin-dts'
import { resolve } from 'path'

// https://vite.dev/config/
export default defineConfig(({ mode }: ConfigEnv): UserConfig => {
  const env = loadEnv(mode, __dirname);
  return {
    plugins: [
      vue(),
      vueJsx(),
      vueDevTools(),
      dts({
        cleanVueFileName: true,
        insertTypesEntry: true,
      }),
    ],
    server: {
      cors: true,
      port: 5000,
      host: true,
      proxy: {
        "/api": {
          target: env.VITE_PROXY,
          changeOrigin: true,
        },
      },
    },
    resolve: {
      alias: [
        {
          find: "@",
          replacement: resolve(__dirname, "src"),
        },
      ],
    },
    build: {
      target: "esnext",
      minify: true,
      emptyOutDir: true,
      rollupOptions: {
        // 忽略打包vue文件
        external: [
          "vue",
          "pinia",
          "axios",
          "element-plus",
          "vue-router",
          "sass",
          "dayjs",
          "lodash",
        ],
        output: {
          globals: {
            dayjs: 'dayjs'
          },
        }
      },
      lib: {
        entry: resolve(__dirname, "src/index.ts"),
        formats: ["es", "cjs", "umd"],
        name: "UniverKits",
        fileName: "index",
      },
    }
  };
});

