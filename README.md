简体中文 | [English](./README-US.md)

>注意:
本项目是基于@univerjs(0.25.0版本)完成

## 介绍

本项目基于[Luckyexcel](https://github.com/dream-num/Luckyexcel)的导入，添加了[Luckysheet](https://github.com/mengshukeji/Luckysheet)数据结构转换为[Univer](https://github.com/dream-num/univer)数据结构，可以直接导入后返回Univer所需的数据结构，并且本项目还实现了基于Univer的导出功能，支持导出.xlsx和.csv格式文件

## 特性
支持Univer导入excel和导出excel

- 单元格样式
- 单元格边框
- 单元格格式，如数字格式、日期、百分比等
- 公式
- 条件格式
- 排序
- 筛选
- 单元格图片、浮动图片

### 计划

目标是支持所有Univer支持的特性

- 数据透视表
- 图表
- 批注


## 用法

### ES 和 Node.js

#### 安装
```shell
npm install @hllight/univer-kits
```

#### ES导入
```js
import LuckyUniver from '@hllight/univer-kits'

// 导入excel到univer
LuckyUniver.transformExcelToUniver(
  file,
  async (exportJson: any) => {
    // 转换后获取工作表数据
  },
  (error: any) => {
    //如果抛出任何错误，则处理错误
  }
);

// 导出Univer到XLSX文件
// getBuffer：true不会下载文件，只会返回文件的buffer数据，false会直接下载
LuckyExcel.transformUniverToExcel({
  snapshot,
  fileName,
  getBuffer: true,
  success: (buffer: Buffer) => {
    console.log('success');
  },
  error: (error: Error) => {
    console.log('error', error);
  },
});
```

## 准备阶段
node -v && npm -v                    # 检查环境
npm init                              # 初始化项目
npm login                             # 登录 npm（可选，Token 方式可跳过）
npm whoami                            # 确认登录状态

## 开发阶段
npm run build                         # 构建代码（如果有构建步骤）
npm pack --dry-run                    # 预览要发布的文件

## Token 配置（绕过 2FA，推荐
npm config set //registry.npmjs.org/:_authToken "你的Token"

## 发布阶段
npm publish                           # 发布无作用域包
npm publish --access public           # 发布作用域公开包（免费！）

## 更新阶段
npm version patch && npm publish      # 升补丁版本 + 发布
npm version minor && npm publish      # 升次版本 + 发布
npm version major && npm publish      # 升主版本 + 发布


## 开发

### 环境
[Node.js](https://nodejs.org/en/) Version >= 6 

### 安装
```
pnpm install | npm install
```
### 开发
```
pnpm dev | npm run dev
```
### 打包
```
pnpm build | npm run build
```

项目中使用了第三方插件：[JSZip](https://github.com/Stuk/jszip)，感谢！

## 贡献者和感谢
- [@dream-num](https://github.com/dream-num)
