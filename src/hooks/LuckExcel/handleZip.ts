import JSZip from "@progress/jszip-esm";
import { IuploadfileList } from "./interface";
import { getBinaryContent } from "@/utils/index";

export class HandleZip {
  uploadFile: File;
  workBook?: JSZip;

  constructor(file?: any) {
    // Support nodejs fs to read files
    // if(file instanceof File){
    this.uploadFile = file;
    // }
  }

  unzipFile(successFunc: (file: IuploadfileList) => void, errorFunc: (err: Error) => void): void {
    const new_zip: JSZip = new JSZip();
    // 1) read the Blob
    new_zip.loadAsync(this.uploadFile)
      .then(function (zip: any) {
        let fileList: IuploadfileList = <IuploadfileList>{}, lastIndex: number = Object.keys(zip.files).length, index: number = 0;
        // 2) print entries
        zip.forEach(function (relativePath: any, zipEntry: any) {
          let fileName = zipEntry.name;
          let fileNameArr = fileName.split(".");
          let suffix = fileNameArr[fileNameArr.length - 1].toLowerCase();
          let fileType = "string";
          if (suffix in { "png": 1, "jpeg": 1, "jpg": 1, "gif": 1, "bmp": 1, "tif": 1, "webp": 1, }) {
            fileType = "base64";
          }
          else if (suffix == "emf") {
            fileType = "arraybuffer";
          }
          zipEntry.async(fileType).then(function (data: string) {
            if (fileType == "base64") {
              data = "data:image/" + suffix + ";base64," + data;
            }
            // console.log(data);
            fileList[zipEntry.name] = data;
            // console.log(fileList, zipEntry, lastIndex, index);
            if (lastIndex == index + 1) {
              successFunc(fileList);
            }
            index++;
          });
        });

      }, function (e: Error) {
        errorFunc(e);
      });
  }

  unzipFileByUrl(url: string, successFunc: (file: IuploadfileList) => void, errorFunc: (err: Error) => void): void {
    const new_zip: JSZip = new JSZip();
    getBinaryContent(url, function (err: any, data: any) {
      if (err) {
        throw err; // or handle err
      }

      new_zip.loadAsync(data).then(function (zip: any) {
        let fileList: IuploadfileList = <IuploadfileList>{}, lastIndex: number = Object.keys(zip.files).length, index: number = 0;
        // print entries
        zip.forEach(function (relativePath: any, zipEntry: any) {
          let fileName = zipEntry.name;
          let fileNameArr = fileName.split(".");
          let suffix = fileNameArr[fileNameArr.length - 1].toLowerCase();
          let fileType = "string";
          if (suffix in { "png": 1, "jpeg": 1, "jpg": 1, "gif": 1, "bmp": 1, "tif": 1, "webp": 1, }) {
            fileType = "base64";
          }
          else if (suffix == "emf") {
            fileType = "arraybuffer";
          }
          zipEntry.async(fileType).then(function (data: any) {
            if (fileType == "base64") {
              data = "data:image/" + suffix + ";base64," + data;
            }
            fileList[zipEntry.name] = data;
            // console.log(lastIndex, index);
            if (lastIndex == index + 1) {
              successFunc(fileList);
            }
            index++;
          });
        });

      }, function (e: Error) {
        errorFunc(e);
      });
    });
  }

  newZipFile(): void {
    const zip = new JSZip();
    this.workBook = zip;
  }

  addToZipFile(title: string, content: string): void {
    if (this.workBook == null) {
      const zip = new JSZip();
      this.workBook = zip;
    }
    this.workBook.file(title, content);
  }
}