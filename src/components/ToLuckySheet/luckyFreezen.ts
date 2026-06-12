import { getXmlAttibute } from "@/utils";
import { IluckysheetFrozen } from "./ILucky";
import { Element } from "@/hooks/LuckExcel/readXml";

export class LuckyFreezen implements IluckysheetFrozen {
  horizen: number;
  vertical: number;
  constructor(pane: Element) {
    const xSplit = getXmlAttibute(pane.attributeList, "xSplit", "0");
    const ySplit = getXmlAttibute(pane.attributeList, "ySplit", "0");
    this.horizen = Number(ySplit);
    this.vertical = Number(xSplit);
  }
}