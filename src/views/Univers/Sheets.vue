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
import { LocaleType, mergeLocales, Univer, UniverInstanceType, WrapStrategy } from "@univerjs/core"
import { FUniver } from "@univerjs/core/facade"
import DesignZhCN from "@univerjs/design/locale/zh-CN"
import { UniverDocsPlugin } from "@univerjs/docs"
import { UniverDocsUIPlugin } from "@univerjs/docs-ui"
import DocsUIZhCN from "@univerjs/docs-ui/locale/zh-CN"
import { UniverFormulaEnginePlugin } from "@univerjs/engine-formula"
import { UniverRenderEnginePlugin, DeviceInputEventType } from "@univerjs/engine-render"
import FindReplaceZhCN from "@univerjs/find-replace/locale/zh-CN"
import { UniverSheetsPlugin, SelectionMoveType, SetSelectionsOperation } from "@univerjs/sheets"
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
// import { LuckyUniver } from "@/hooks/LuckExcel"
import { LuckyUniver } from "nuxt-univer-kits"
import { startLoading, endLoading } from "@/utils/fullLoading"
import { debounce } from "lodash"

const univerContain = ref<HTMLElement | string | undefined>();
const sheetsMaxHeight = ref("calc(100vh - 32px)");
const _univer = ref<Univer | null>(null);
const univerAPI: any = ref(null);
const univerSource: any = ref({})
const sheetRange: any = ref(null)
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
  univerSource.value = {}
  sheetRange.value = null
}

const initSheets = async () => {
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
      content: 'UniverKits',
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
  univerAPI.value = FUniver.newAPI(univer)

  // 初始化 Univer 表格信息
  univerSource.value = await getUniverInfo()

  // 初始化默认样式
  setSheetsDefaultStyles()

  // 初始化执行命令操作
  handleCommandExecuted()
}

const setSheetsDefaultStyles = () => {
  if (!univerAPI.value) throw Error('工作簿未初始化');
  const range = univerSource.value.activeSheet!.getRange(0, 0, 100, 50);

  range!.setFontFamily("宋体");
  range!.setWrapStrategy(WrapStrategy.WRAP);
  range!.setVerticalAlignment("middle");
  range!.setHorizontalAlignment("left");
}

const getUniverInfo = async () => {
  const activeWorkbook = univerAPI.value?.getActiveWorkbook();
  if (!activeWorkbook) {
    throw new Error('工作簿未初始化');
  }
  const activeSheet = activeWorkbook.getActiveSheet();
  return {
    activeWorkbook: activeWorkbook,
    activeSheet: activeSheet,
    unitId: activeWorkbook.getId(),
    subUnitId: activeSheet.getSheetId(),
    snapshot: activeWorkbook.save(),
    sheetName: activeSheet.getSheetName()
  }
};

const handleCommandExecuted = () => {
  if (!univerAPI.value) throw Error('工作簿未初始化');

  univerAPI.value.onCommandExecuted((command: any) => {
    const { id, type, params } = command;

    if (id === SetSelectionsOperation.id && params.type === SelectionMoveType.MOVE_END) {
      // 单击sheet
      handleClick(command);
    }

    //该 command id 未导出，用字符串代替
    if (id === "sheet.operation.set-cell-edit-visible") {
      // 双击sheets
      if (params.eventType === DeviceInputEventType.Dblclick) {
        handleDbClick?.();
      }
    }
  })
}

// 单击单元格
const handleClick = debounce((command: any) => {
  console.log("单击表格---------");
  selectSheetsInfo();
}, 100);

// 双击单元格
const handleDbClick = debounce(() => {
  console.log("双击表格---------");
  selectSheetsInfo();
}, 100);

const selectSheetsInfo = () => {
  const selection = univerAPI.value
    .getActiveWorkbook()
    .getActiveSheet()
    .getSelection();
  sheetRange.value = selection.getActiveRange();

  /**
   * 设置范围值，  如果清理范围值， 参数赋为null
   * */
  // sheetRange.value.setFontWeight('bold')
  // sheetRange.value.setFontLine('underline')
  // sheetRange.value.setFontFamily('Arial')
  // sheetRange.value.setFontSize(24)
  // sheetRange.value.setFontColor('red')

  console.log(
    "{",
    "\n",
    "当前选中val值---->",
    sheetRange.value.getValue(true),
    "\n",
    "x---->",
    sheetRange.value.getColumn(),
    "\n",
    "y---->",
    sheetRange.value.getRow(),
    "\n",
    "宽度(单元格数)---->",
    sheetRange.value.getWidth(),
    "\n",
    "高度(单元格数)---->",
    sheetRange.value.getHeight(),
    "\n",
    "单元格数据---->",
    sheetRange.value.getCellData(),
    "\n",
    "}"
  );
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
  const snapshot: any = (await getUniverInfo()).snapshot
  LuckyUniver.transformUniverToExcel({
    snapshot,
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