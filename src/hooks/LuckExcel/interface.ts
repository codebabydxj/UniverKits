import { IDefinedNames } from "@/components/ToLuckySheet/LuckyDefineName";
import { IluckysheetDataVerificationType } from "@/components/ToLuckySheet/ILucky";

export enum CFRuleType {
  highlightCell = 'highlightCell',
  dataBar = 'dataBar',
  colorScale = 'colorScale',
  iconSet = 'iconSet',
}

export enum CFSubRuleType {
  uniqueValues = 'uniqueValues',
  duplicateValues = 'duplicateValues',
  rank = 'rank',
  text = 'text',
  timePeriod = 'timePeriod',
  number = 'number',
  average = 'average',
  formula = 'formula',
}

export interface IluckySheetSelection {
  row: number[], // selection start row and end row
  column: number[], // selection start column and end column
}

export interface IuploadfileList {
  [index: string]: string
}

export interface stringToNum {
  [index: string]: number
}

export interface numTostring {
  [index: number]: string
}

export interface IattributeList {
  [index: string]: string
}

export interface IDataVerificationMap {
  [key: string]: IluckysheetDataVerificationType;
}

export interface IDataVerificationType2Map {
  [key: string]: { [key: string]: string };
}

export interface IWorkBookInfo {
  defineNames?: IDefinedNames
}