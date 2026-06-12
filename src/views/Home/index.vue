<template>
  <div>
    <el-space>
      <el-button type="primary" @click="jump">表格</el-button>
      <el-button type="warning">文档</el-button>
      <el-button type="danger">演示</el-button>
    </el-space>
  </div>
</template>

<script setup lang="ts">
import { ref } from 'vue'
import { useRouter } from 'vue-router'

const router = useRouter()
const jump = () => {
  router.push({
    path: '/sheets',
  })
}
</script>

<style scoped lang="scss"></style>