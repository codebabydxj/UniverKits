<template>
  <div class="univer-sheets">
    <el-row>
      <el-space>
        <el-upload ref="upload" action="#" :on-change="importExcel" :show-file-list="false" :auto-upload="false"
          accept=".xlsx,.xls">
          <el-button type="primary" icon="Upload">导入数据</el-button>
        </el-upload>
        <el-button type="warning" icon="Download" :loading="loading" @click="exportExcel()">导出数据</el-button>
      </el-space>
    </el-row>
    <div ref="univerContain" :style="{ height: sheetsMaxHeight }"></div>
  </div>
</template>

<script setup lang="ts">
import { LocaleType, mergeLocales, Univer, UniverInstanceType } from "@univerjs/core"
import { FUniver } from "@univerjs/core/facade"
import DesignZhCN from "@univerjs/design/locale/zh-CN"
import { UniverDocsPlugin } from "@univerjs/docs"
import { UniverDocsUIPlugin } from "@univerjs/docs-ui"
import DocsUIZhCN from "@univerjs/docs-ui/locale/zh-CN"
import { UniverFormulaEnginePlugin } from "@univerjs/engine-formula"
import { UniverRenderEnginePlugin } from "@univerjs/engine-render"
import FindReplaceZhCN from "@univerjs/find-replace/locale/zh-CN"
import { UniverSheetsPlugin } from "@univerjs/sheets"
import { UniverSheetsConditionalFormattingUIPlugin } from "@univerjs/sheets-conditional-formatting-ui"
import SheetsConditionalFormattingUIZhCN from "@univerjs/sheets-conditional-formatting-ui/locale/zh-CN"
import { UniverSheetsCrosshairHighlightPlugin } from "@univerjs/sheets-crosshair-highlight"
import SheetsCrosshairHighlightZhCN from "@univerjs/sheets-crosshair-highlight/locale/zh-CN"
import { UniverSheetsDataValidationPlugin } from "@univerjs/sheets-data-validation"
import { UniverSheetsDataValidationUIPlugin } from "@univerjs/sheets-data-validation-ui"
import SheetsDataValidationUIZhCN from "@univerjs/sheets-data-validation-ui/locale/zh-CN"
import { UniverSheetsFilterUIPlugin } from "@univerjs/sheets-filter-ui"
import SheetsFilterUIZhCN from "@univerjs/sheets-filter-ui/locale/zh-CN"
import { UniverSheetsFindReplacePlugin } from "@univerjs/sheets-find-replace"
import { UniverSheetsFormulaUIPlugin } from "@univerjs/sheets-formula-ui"
import SheetsFormulaUIZhCN from "@univerjs/sheets-formula-ui/locale/zh-CN"
import { UniverSheetsFormulaPlugin } from "@univerjs/sheets-formula"
import { UniverSheetsHyperLinkUIPlugin } from "@univerjs/sheets-hyper-link-ui"
import SheetsHyperLinkUIZhCN from "@univerjs/sheets-hyper-link-ui/locale/zh-CN"
import { UniverSheetsNoteUIPlugin } from "@univerjs/sheets-note-ui"
import SheetsNoteUIZhCN from "@univerjs/sheets-note-ui/locale/zh-CN"
import { UniverSheetsNumfmtUIPlugin } from "@univerjs/sheets-numfmt-ui"
import SheetsNumfmtUIZhCN from "@univerjs/sheets-numfmt-ui/locale/zh-CN"
import { UniverSheetsNumfmtPlugin } from "@univerjs/sheets-numfmt"
import { UniverSheetsSortUIPlugin } from "@univerjs/sheets-sort-ui"
import SheetsSortUIZhCN from "@univerjs/sheets-sort-ui/locale/zh-CN"
import { UniverSheetsTableUIPlugin } from "@univerjs/sheets-table-ui"
import SheetsTableUIZhCN from "@univerjs/sheets-table-ui/locale/zh-CN"
import { UniverSheetsThreadCommentUIPlugin } from "@univerjs/sheets-thread-comment-ui"
import SheetsThreadCommentUIZhCN from "@univerjs/sheets-thread-comment-ui/locale/zh-CN"
import { UniverSheetsUIPlugin } from "@univerjs/sheets-ui"
import SheetsUIZhCN from "@univerjs/sheets-ui/locale/zh-CN"
import { UniverSheetsZenEditorPlugin } from "@univerjs/sheets-zen-editor"
import SheetsZenEditorZhCN from "@univerjs/sheets-zen-editor/locale/zh-CN"
import SheetsZhCN from "@univerjs/sheets/locale/zh-CN"
import { UniverThreadCommentUIPlugin } from "@univerjs/thread-comment-ui"
import ThreadCommentUIZhCN from "@univerjs/thread-comment-ui/locale/zh-CN"
import { UniverUIPlugin } from "@univerjs/ui"
import UIZhCN from "@univerjs/ui/locale/zh-CN"
import { UniverWatermarkPlugin } from "@univerjs/watermark"

import "@univerjs/engine-formula/facade"
import "@univerjs/sheets/facade"
import "@univerjs/sheets-formula/facade"
import "@univerjs/sheets-numfmt/facade"

import { WORKBOOK_DATA, DEFAULT_WORKBOOK_DATA } from "../../utils/sheetData"

import "@univerjs/design/lib/index.css"
import "@univerjs/ui/lib/index.css"
import "@univerjs/docs-ui/lib/index.css"
import "@univerjs/sheets-ui/lib/index.css"
import "@univerjs/sheets-formula-ui/lib/index.css"
import "@univerjs/sheets-numfmt-ui/lib/index.css"
import "@univerjs/sheets-sort-ui/lib/index.css"
import "@univerjs/sheets-filter-ui/lib/index.css"
import "@univerjs/find-replace/lib/index.css"
import "@univerjs/sheets-conditional-formatting-ui/lib/index.css"
import "@univerjs/sheets-data-validation-ui/lib/index.css"
import "@univerjs/sheets-hyper-link-ui/lib/index.css"
import "@univerjs/sheets-note-ui/lib/index.css"
import "@univerjs/sheets-table-ui/lib/index.css"
import "@univerjs/thread-comment-ui/lib/index.css"
import "@univerjs/sheets-zen-editor/lib/index.css"
import "@univerjs/sheets-crosshair-highlight/lib/index.css"

import { ref, onMounted, nextTick, onBeforeMount, toRaw } from "vue"
import LuckyExcel from "@zwight/luckyexcel"
import { LuckyUniver } from "@/hooks/LuckExcel"
import { startLoading, endLoading } from "@/utils/fullLoading"

const univerContain = ref<HTMLElement | string | undefined>();
const sheetsMaxHeight = ref("calc(100vh - 32px)");
const _univer = ref<Univer | null>(null);
const univerAPI: any = ref(null);
const loading = ref(false)

onMounted(() => {
  nextTick(() => {
    initSheets()
  })
})

onBeforeMount(() => {
  destroyUniver()
})

const destroyUniver = async () => {
  toRaw(_univer.value)?.dispose()
  _univer.value = null
  univerAPI.value = null
}

const initSheets = () => {
  if (!univerContain.value) {
    throw new Error("报表容器未初始化完成！！！");
  }

  const univer = new Univer({
    locale: LocaleType.ZH_CN,
    locales: {
      [LocaleType.ZH_CN]: mergeLocales(
        DesignZhCN,
        UIZhCN,
        DocsUIZhCN,
        SheetsZhCN,
        SheetsUIZhCN,
        SheetsFormulaUIZhCN,
        SheetsNumfmtUIZhCN,
        SheetsFilterUIZhCN,
        SheetsConditionalFormattingUIZhCN,
        SheetsDataValidationUIZhCN,
        SheetsSortUIZhCN,
        FindReplaceZhCN,
        ThreadCommentUIZhCN,
        SheetsThreadCommentUIZhCN,
        SheetsNoteUIZhCN,
        SheetsHyperLinkUIZhCN,
        SheetsTableUIZhCN,
        SheetsCrosshairHighlightZhCN,
        SheetsZenEditorZhCN,
      ),
    },
  })

  _univer.value = univer

  univer.registerPlugin(UniverRenderEnginePlugin)
  univer.registerPlugin(UniverFormulaEnginePlugin)

  univer.registerPlugin(UniverUIPlugin, {
    container: univerContain.value,
    header: true,
    footer: true,
  })

  univer.registerPlugin(UniverDocsPlugin)
  univer.registerPlugin(UniverDocsUIPlugin)

  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverSheetsUIPlugin)
  univer.registerPlugin(UniverSheetsFormulaUIPlugin)
  univer.registerPlugin(UniverSheetsNumfmtUIPlugin)
  univer.registerPlugin(UniverSheetsFormulaPlugin)
  univer.registerPlugin(UniverSheetsNumfmtPlugin)

  univer.registerPlugin(UniverSheetsDataValidationPlugin)
  univer.registerPlugin(UniverSheetsDataValidationUIPlugin)
  univer.registerPlugin(UniverSheetsConditionalFormattingUIPlugin)
  univer.registerPlugin(UniverSheetsFilterUIPlugin)
  univer.registerPlugin(UniverSheetsSortUIPlugin)
  univer.registerPlugin(UniverSheetsFindReplacePlugin)
  univer.registerPlugin(UniverSheetsHyperLinkUIPlugin)
  univer.registerPlugin(UniverThreadCommentUIPlugin)
  univer.registerPlugin(UniverSheetsThreadCommentUIPlugin)
  univer.registerPlugin(UniverSheetsTableUIPlugin)
  univer.registerPlugin(UniverSheetsNoteUIPlugin)
  univer.registerPlugin(UniverWatermarkPlugin, {
    textWatermarkSettings: {
      content: 'Hello, UniverSheets',
      fontSize: 16,
      color: 'rgb(0,0,0)',
      bold: false,
      italic: false,
      direction: 'ltr',
      x: 60,
      y: 36,
      repeat: true,
      spacingX: 200,
      spacingY: 100,
      rotate: 0,
      opacity: 0.15,
    },
  })
  univer.registerPlugin(UniverSheetsCrosshairHighlightPlugin)
  univer.registerPlugin(UniverSheetsZenEditorPlugin)

  // 创建实例
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, DEFAULT_WORKBOOK_DATA)

  // 创建 Facade API 实例
  univerAPI.value = FUniver.newAPI(univer);
}

const getUniverSnapshot = () => {
  const activeWorkbook = univerAPI.value?.getActiveWorkbook();
  if (!activeWorkbook) {
    throw new Error('工作簿未初始化');
  }
  return activeWorkbook.save();
};

const importExcel = (file: any) => {
  if (file.status !== "ready") return;
  startLoading("正在导入，请稍等...");
  LuckyUniver.transformExcelToUniver(file.raw, (exportJson) => {
    _univer.value?.createUnit(UniverInstanceType.UNIVER_SHEET, exportJson || {});
    endLoading();
  }, (error) => {
    endLoading();
    throw new Error('导入失败', error);
  });
};

const exportExcel = async (fileName: any = '') => {
  loading.value = true
  const _snapshot = await getUniverSnapshot()
  LuckyUniver.transformUniverToExcel({
    snapshot: _snapshot,
    fileName: fileName || `excel_${(new Date).getTime()}.xlsx`,
    getBuffer: false, // 设为 true 时不会下载文件，仅返回文件的缓冲数据；设为 false 时则直接下载文件
    success: (buffer: any) => {
      // console.log('success', buffer);
      loading.value = false
    },
    error: (error: Error) => {
      loading.value = false
      throw new Error('导入失败', error);
    },
  });
}
</script>

<style scoped lang="scss">
.univer-container {
  width: 100%;
  height: 600px;
  border: 1px solid #e0e0e0;
  border-radius: 8px;
  overflow: hidden;
}
</style>