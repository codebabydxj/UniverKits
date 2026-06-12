import exceljs from "@zwight/exceljs";
import { WorkBook } from "@/hooks/LuckExcel/workbook";
import type { IWorkbookData } from "@univerjs/core";
import { HandleZip } from "./handleZip";
import { IuploadfileList } from "./interface";
import { LuckyFile } from "@/hooks/LuckExcel/luckyFile";
import { UniverWorkBook } from "@/components/LuckyToUniver/UniverWorkBook";

export class LuckyUniver {
  constructor() {

  }
  static async transformUniverToExcel(params: {
    snapshot: any,
    fileName?: string,
    getBuffer?: boolean,
    success?: (buffer?: exceljs.Buffer) => void,
    error?: (err: Error) => void
  }) {
    const { snapshot, fileName = `excel_${(new Date).getTime()}.xlsx`, getBuffer = false, success, error } = params;
    try {
      // console.log(snapshot, fileName, getBuffer);
      const workbook = new WorkBook(snapshot);
      const buffer = await workbook.xlsx.writeBuffer();
      if (getBuffer) {
        success?.(buffer);
      } else {
        this.downloadFile(fileName, buffer);
        success?.()
      }
    } catch (err: any) {
      error?.(err)
    }
  }

  private static downloadFile(fileName: string, buffer: exceljs.Buffer | string) {
    const link = document.createElement('a');
    let blob: Blob;
    if (typeof buffer === 'string') {
      blob = new Blob([buffer], { type: "text/csv;charset=utf-8;" });
    } else {
      blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;charset=UTF-8' });
    }

    const url = URL.createObjectURL(blob);
    link.href = url;
    link.download = fileName;
    document.body.appendChild(link);
    link.click();

    link.addEventListener('click', () => {
      link.remove();
      setTimeout(() => {
        URL.revokeObjectURL(url)
      }, 200);
    })
  }

  static transformExcelToUniver(
    excelFile: File,
    callback?: (files: IWorkbookData, fs?: string) => void,
    errorHandler?: (err: Error) => void
  ) {
    let handleZip: HandleZip = new HandleZip(excelFile);
    handleZip.unzipFile((files: IuploadfileList) => {
      console.log('input------>', files);
      let luckyFile = new LuckyFile(files, excelFile.name);
      console.log(luckyFile, 55555555555);
      let luckysheetfile = luckyFile.Parse();
      let exportJson = JSON.parse(luckysheetfile);
      console.log('output---->', exportJson, files)
      if (callback != undefined) {
        const univerData = new UniverWorkBook(exportJson)
        console.log(univerData, 99999999);
        callback(univerData.mode, luckysheetfile);
      }
    }, (err: Error) => {
      if (errorHandler) {
        errorHandler(err);
      } else {
        console.error(err);
      }
    });
  }
}