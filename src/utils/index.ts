import { VerticalAlign, Nullable, IBorderData, IBorderStyleData, ThemeColorType, WrapStrategy, TextDecoration, HorizontalAlign, BooleanNumber } from "@univerjs/core";
import { columeHeader_word, columeHeader_word_index } from "@/components/ToLuckySheet/Constant";
import { IluckySheetSelection, IattributeList, stringToNum } from "@/hooks/LuckExcel/interface";
import { customAlphabet, nanoid } from "nanoid";
import { ReadXml } from "@/hooks/LuckExcel/readXml";
import { IluckySheetCelldata, IluckySheetborderInfoCellForImp, IluckySheetborderInfoCellValueStyle } from "@/components/ToLuckySheet/ILucky";

export const jsonParse = (str?: string) => {
  if (!str) return {};
  try {
    return JSON.parse(str);
  } catch (error) {
    return null
  }
}

export const isObject = (obj: any): obj is { [key: string]: any } => {
  return Object.prototype.toString.call(obj) === '[object Object]';
}

export const heightConvert = (height: number) => {
  return (height / 96) * 72
}

export const wdithConvert = (width: number) => {
  return (width - 10) / 8 + 0.83 + 0.64
}

export const hex2argb = (rgb: string, prefix = '') => {
  if (!rgb) return rgb;
  const colorName = colors[rgb];
  if (colorName) rgb = colorName
  return rgb.toLocaleUpperCase().replace('#', prefix);
}

export const colors: { [key: string]: string } = {
  "aliceblue": "#f0f8ff",
  "antiquewhite": "#faebd7",
  "aqua": "#00ffff",
  "aquamarine": "#7fffd4",
  "azure": "#f0ffff",
  "beige": "#f5f5dc",
  "bisque": "#ffe4c4",
  "black": "#000000",
  "blanchedalmond": "#ffebcd",
  "blue": "#0000ff",
  "blueviolet": "#8a2be2",
  "brown": "#a52a2a",
  "burlywood": "#deb887",
  "cadetblue": "#5f9ea0",
  "chartreuse": "#7fff00",
  "chocolate": "#d2691e",
  "coral": "#ff7f50",
  "cornflowerblue": "#6495ed",
  "cornsilk": "#fff8dc",
  "crimson": "#dc143c",
  "cyan": "#00ffff",
  "darkblue": "#00008b",
  "darkcyan": "#008b8b",
  "darkgoldenrod": "#b8860b",
  "darkgray": "#a9a9a9",
  "darkgreen": "#006400",
  "darkkhaki": "#bdb76b",
  "darkmagenta": "#8b008b",
  "darkolivegreen": "#556b2f",
  "darkorange": "#ff8c00",
  "darkorchid": "#9932cc",
  "darkred": "#8b0000",
  "darksalmon": "#e9967a",
  "darkseagreen": "#8fbc8f",
  "darkslateblue": "#483d8b",
  "darkslategray": "#2f4f4f",
  "darkturquoise": "#00ced1",
  "darkviolet": "#9400d3",
  "deeppink": "#ff1493",
  "deepskyblue": "#00bfff",
  "dimgray": "#696969",
  "dodgerblue": "#1e90ff",
  "firebrick": "#b22222",
  "floralwhite": "#fffaf0",
  "forestgreen": "#228b22",
  "fuchsia": "#ff00ff",
  "gainsboro": "#dcdcdc",
  "ghostwhite": "#f8f8ff",
  "gold": "#ffd700",
  "goldenrod": "#daa520",
  "gray": "#808080",
  "green": "#008000",
  "greenyellow": "#adff2f",
  "honeydew": "#f0fff0",
  "hotpink": "#ff69b4",
  "indianred ": "#cd5c5c",
  "indigo": "#4b0082",
  "ivory": "#fffff0",
  "khaki": "#f0e68c",
  "lavender": "#e6e6fa",
  "lavenderblush": "#fff0f5",
  "lawngreen": "#7cfc00",
  "lemonchiffon": "#fffacd",
  "lightblue": "#add8e6",
  "lightcoral": "#f08080",
  "lightcyan": "#e0ffff",
  "lightgoldenrodyellow": "#fafad2",
  "lightgrey": "#d3d3d3",
  "lightgreen": "#90ee90",
  "lightpink": "#ffb6c1",
  "lightsalmon": "#ffa07a",
  "lightseagreen": "#20b2aa",
  "lightskyblue": "#87cefa",
  "lightslategray": "#778899",
  "lightsteelblue": "#b0c4de",
  "lightyellow": "#ffffe0",
  "lime": "#00ff00",
  "limegreen": "#32cd32",
  "linen": "#faf0e6",
  "magenta": "#ff00ff",
  "maroon": "#800000",
  "mediumaquamarine": "#66cdaa",
  "mediumblue": "#0000cd",
  "mediumorchid": "#ba55d3",
  "mediumpurple": "#9370d8",
  "mediumseagreen": "#3cb371",
  "mediumslateblue": "#7b68ee",
  "mediumspringgreen": "#00fa9a",
  "mediumturquoise": "#48d1cc",
  "mediumvioletred": "#c71585",
  "midnightblue": "#191970",
  "mintcream": "#f5fffa",
  "mistyrose": "#ffe4e1",
  "moccasin": "#ffe4b5",
  "navajowhite": "#ffdead",
  "navy": "#000080",
  "oldlace": "#fdf5e6",
  "olive": "#808000",
  "olivedrab": "#6b8e23",
  "orange": "#ffa500",
  "orangered": "#ff4500",
  "orchid": "#da70d6",
  "palegoldenrod": "#eee8aa",
  "palegreen": "#98fb98",
  "paleturquoise": "#afeeee",
  "palevioletred": "#d87093",
  "papayawhip": "#ffefd5",
  "peachpuff": "#ffdab9",
  "peru": "#cd853f",
  "pink": "#ffc0cb",
  "plum": "#dda0dd",
  "powderblue": "#b0e0e6",
  "purple": "#800080",
  "rebeccapurple": "#663399",
  "red": "#ff0000",
  "rosybrown": "#bc8f8f",
  "royalblue": "#4169e1",
  "saddlebrown": "#8b4513",
  "salmon": "#fa8072",
  "sandybrown": "#f4a460",
  "seagreen": "#2e8b57",
  "seashell": "#fff5ee",
  "sienna": "#a0522d",
  "silver": "#c0c0c0",
  "skyblue": "#87ceeb",
  "slateblue": "#6a5acd",
  "slategray": "#708090",
  "snow": "#fffafa",
  "springgreen": "#00ff7f",
  "steelblue": "#4682b4",
  "tan": "#d2b48c",
  "teal": "#008080",
  "thistle": "#d8bfd8",
  "tomato": "#ff6347",
  "turquoise": "#40e0d0",
  "violet": "#ee82ee",
  "wheat": "#f5deb3",
  "white": "#ffffff",
  "whitesmoke": "#f5f5f5",
  "yellow": "#ffff00",
  "yellowgreen": "#9acd32"
}

/**
 * 删除对象中含undefined的值
 * @param object 
 * @returns 
 */
export const removeEmptyAttr = (object: any) => {
  for (const key in object) {
    if (Object.prototype.hasOwnProperty.call(object, key)) {
      if (object[key] === undefined) {
        delete object[key]; // 删除值为 undefined 的属性
      } else if (isObject(object[key]) && object[key] !== null) {
        removeEmptyAttr(object[key]); // 对子对象递归
      }
    }
  }
  return object;
}

export const isUndefined = (value: any, result?: any) => {
  if (value === undefined) return undefined;
  return result === undefined ? value : result;
}

export const convertSheetIdToName = (sheets: any, id: string) => {
  return sheets[id]?.name;
}

export const escapeCharacter = (str: string) => {
  if (str == null || str.length == 0) {
    return str;
  }

  return str.replace(/&amp;/g, "&").replace(/&quot;/g, '"').replace(/&#34;/g, '"').replace(/&#39;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&nbsp;/g, ' ').replace(/&apos;/g, "'").replace(/&iexcl;/g, "¡").replace(/&cent;/g, "¢").replace(/&pound;/g, "£").replace(/&curren;/g, "¤").replace(/&yen;/g, "¥").replace(/&brvbar;/g, "¦").replace(/&sect;/g, "§").replace(/&uml;/g, "¨").replace(/&copy;/g, "©").replace(/&ordf;/g, "ª").replace(/&laquo;/g, "«").replace(/&not;/g, "¬").replace(/&shy;/g, "­").replace(/&reg;/g, "®").replace(/&macr;/g, "¯").replace(/&deg;/g, "°").replace(/&plusmn;/g, "±").replace(/&sup2;/g, "²").replace(/&sup3;/g, "³").replace(/&acute;/g, "´").replace(/&micro;/g, "µ").replace(/&para;/g, "¶").replace(/&middot;/g, "·").replace(/&cedil;/g, "¸").replace(/&sup1;/g, "¹").replace(/&ordm;/g, "º").replace(/&raquo;/g, "»").replace(/&frac14;/g, "¼").replace(/&frac12;/g, "½").replace(/&frac34;/g, "¾").replace(/&iquest;/g, "¿").replace(/&times;/g, "×").replace(/&divide;/g, "÷").replace(/&Agrave;/g, "À").replace(/&Aacute;/g, "Á").replace(/&Acirc;/g, "Â").replace(/&Atilde;/g, "Ã").replace(/&Auml;/g, "Ä").replace(/&Aring;/g, "Å").replace(/&AElig;/g, "Æ").replace(/&Ccedil;/g, "Ç").replace(/&Egrave;/g, "È").replace(/&Eacute;/g, "É").replace(/&Ecirc;/g, "Ê").replace(/&Euml;/g, "Ë").replace(/&Igrave;/g, "Ì").replace(/&Iacute;/g, "Í").replace(/&Icirc;/g, "Î").replace(/&Iuml;/g, "Ï").replace(/&ETH;/g, "Ð").replace(/&Ntilde;/g, "Ñ").replace(/&Ograve;/g, "Ò").replace(/&Oacute;/g, "Ó").replace(/&Ocirc;/g, "Ô").replace(/&Otilde;/g, "Õ").replace(/&Ouml;/g, "Ö").replace(/&Oslash;/g, "Ø").replace(/&Ugrave;/g, "Ù").replace(/&Uacute;/g, "Ú").replace(/&Ucirc;/g, "Û").replace(/&Uuml;/g, "Ü").replace(/&Yacute;/g, "Ý").replace(/&THORN;/g, "Þ").replace(/&szlig;/g, "ß").replace(/&agrave;/g, "à").replace(/&aacute;/g, "á").replace(/&acirc;/g, "â").replace(/&atilde;/g, "ã").replace(/&auml;/g, "ä").replace(/&aring;/g, "å").replace(/&aelig;/g, "æ").replace(/&ccedil;/g, "ç").replace(/&egrave;/g, "è").replace(/&eacute;/g, "é").replace(/&ecirc;/g, "ê").replace(/&euml;/g, "ë").replace(/&igrave;/g, "ì").replace(/&iacute;/g, "í").replace(/&icirc;/g, "î").replace(/&iuml;/g, "ï").replace(/&eth;/g, "ð").replace(/&ntilde;/g, "ñ").replace(/&ograve;/g, "ò").replace(/&oacute;/g, "ó").replace(/&ocirc;/g, "ô").replace(/&otilde;/g, "õ").replace(/&ouml;/g, "ö").replace(/&oslash;/g, "ø").replace(/&ugrave;/g, "ù").replace(/&uacute;/g, "ú").replace(/&ucirc;/g, "û").replace(/&uuml;/g, "ü").replace(/&yacute;/g, "ý").replace(/&thorn;/g, "þ").replace(/&yuml;/g, "ÿ");
}

export class fromulaRef {

  static operator = '==|!=|<>|<=|>=|=|+|-|>|<|/|*|%|&|^'
  static error = {
    v: "#VALUE!",    //错误的参数或运算符
    n: "#NAME?",     //公式名称错误
    na: "#N/A",      //函数或公式中没有可用数值
    r: "#REF!",      //删除了由其他公式引用的单元格
    d: "#DIV/0!",    //除数是0或空单元格
    nm: "#NUM!",     //当公式或函数中某个数字有问题时
    nl: "#NULL!",    //交叉运算符（空格）使用不正确
    sp: "#SPILL!"    //数组范围有其它值
  }

  static operatorjson: stringToNum = null as any;

  static trim(str: string) {
    if (str == null) {
      str = "";
    }
    return str.replace(/(^\s*)|(\s*$)/g, "");
  }

  static functionCopy(txt: string, mode: string, step: number) {
    let _this = this;

    if (_this.operatorjson == null) {
      let arr = _this.operator.split("|"),
        op: stringToNum = {};

      for (let i = 0; i < arr.length; i++) {
        op[arr[i].toString()] = 1;
      }

      _this.operatorjson = op;
    }

    if (mode == null) {
      mode = "down";
    }

    if (step == null) {
      step = 1;
    }

    if (txt.substring(0, 1) == "=") {
      txt = txt.substring(1);
    }

    let funcstack = txt.split("");
    let i = 0,
      str = "",
      function_str = "",
      ispassby = true;

    let matchConfig = {
      "bracket": 0,
      "comma": 0,
      "squote": 0,
      "dquote": 0
    };

    while (i < funcstack.length) {
      let s = funcstack[i];

      if (s == "(" && matchConfig.dquote == 0) {
        matchConfig.bracket += 1;

        if (str.length > 0) {
          function_str += str + "(";
        }
        else {
          function_str += "(";
        }

        str = "";
      }
      else if (s == ")" && matchConfig.dquote == 0) {
        matchConfig.bracket -= 1;
        function_str += _this.functionCopy(str, mode, step) + ")";
        str = "";
      }
      else if (s == '"' && matchConfig.squote == 0) {
        if (matchConfig.dquote > 0) {
          function_str += str + '"';
          matchConfig.dquote -= 1;
          str = "";
        }
        else {
          matchConfig.dquote += 1;
          str += '"';
        }
      }
      else if (s == ',' && matchConfig.dquote == 0) {
        function_str += _this.functionCopy(str, mode, step) + ',';
        str = "";
      }
      else if (s == '&' && matchConfig.dquote == 0) {
        if (str.length > 0) {
          function_str += _this.functionCopy(str, mode, step) + "&";
          str = "";
        }
        else {
          function_str += "&";
        }
      }
      else if (s in _this.operatorjson && matchConfig.dquote == 0) {
        let s_next = "";

        if ((i + 1) < funcstack.length) {
          s_next = funcstack[i + 1];
        }

        let p = i - 1,
          s_pre = null;

        if (p >= 0) {
          do {
            s_pre = funcstack[p--];
          }
          while (p >= 0 && s_pre == " ")
        }

        if ((s + s_next) in _this.operatorjson) {
          if (str.length > 0) {
            function_str += _this.functionCopy(str, mode, step) + s + s_next;
            str = "";
          }
          else {
            function_str += s + s_next;
          }

          i++;
        }
        else if (!(/[^0-9]/.test(s_next)) && s == "-" && (s_pre == "(" || s_pre == null || s_pre == "," || s_pre == " " || s_pre in _this.operatorjson)) {
          str += s;
        }
        else {
          if (str.length > 0) {
            function_str += _this.functionCopy(str, mode, step) + s;
            str = "";
          }
          else {
            function_str += s;
          }
        }
      }
      else {
        str += s;
      }

      if (i == funcstack.length - 1) {
        if (_this.iscelldata(_this.trim(str))) {
          if (mode == "down") {
            function_str += _this.downparam(_this.trim(str), step);
          }
          else if (mode == "up") {
            function_str += _this.upparam(_this.trim(str), step);
          }
          else if (mode == "left") {
            function_str += _this.leftparam(_this.trim(str), step);
          }
          else if (mode == "right") {
            function_str += _this.rightparam(_this.trim(str), step);
          }
        }
        else {
          function_str += _this.trim(str);
        }
      }

      i++;
    }

    return function_str;
  }


  static downparam(txt: string, step: number) {
    return this.updateparam("d", txt, step);
  }

  static upparam(txt: string, step: number) {
    return this.updateparam("u", txt, step);
  }

  static leftparam(txt: string, step: number) {
    return this.updateparam("l", txt, step);
  }

  static rightparam(txt: string, step: number) {
    return this.updateparam("r", txt, step);
  }


  static updateparam(orient: string, txt: string, step: number) {
    let _this = this;
    let val = txt.split("!"),
      rangetxt, prefix = "";

    if (val.length > 1) {
      rangetxt = val[1];
      prefix = val[0] + "!";
    }
    else {
      rangetxt = val[0];
    }

    if (rangetxt.indexOf(":") == -1) {
      let row = parseInt(rangetxt.replace(/[^0-9]/g, ""));
      let col = ABCatNum(rangetxt.replace(/[^A-Za-z]/g, ""));
      let freezonFuc = isfreezonFuc(rangetxt);
      let $row = freezonFuc[0] ? "$" : "",
        $col = freezonFuc[1] ? "$" : "";

      if (orient == "u" && !freezonFuc[0]) {
        row -= step;
      }
      else if (orient == "r" && !freezonFuc[1]) {
        col += step;
      }
      else if (orient == "l" && !freezonFuc[1]) {
        col -= step;
      }
      else if (!freezonFuc[0]) {
        row += step;
      }

      if (row < 0 || col < 0) {
        return _this.error.r;
      }

      if (!isNaN(row) && !isNaN(col)) {
        return prefix + $col + chatatABC(col) + $row + (row);
      }
      else if (!isNaN(row)) {
        return prefix + $row + (row);
      }
      else if (!isNaN(col)) {
        return prefix + $col + chatatABC(col);
      }
      else {
        return txt;
      }
    }
    else {
      rangetxt = rangetxt.split(":");
      let row = [],
        col = [];

      row[0] = parseInt(rangetxt[0].replace(/[^0-9]/g, ""));
      row[1] = parseInt(rangetxt[1].replace(/[^0-9]/g, ""));
      if (row[0] > row[1]) {
        return txt;
      }

      col[0] = ABCatNum(rangetxt[0].replace(/[^A-Za-z]/g, ""));
      col[1] = ABCatNum(rangetxt[1].replace(/[^A-Za-z]/g, ""));
      if (col[0] > col[1]) {
        return txt;
      }

      let freezonFuc0 = isfreezonFuc(rangetxt[0]);
      let freezonFuc1 = isfreezonFuc(rangetxt[1]);
      let $row0 = freezonFuc0[0] ? "$" : "",
        $col0 = freezonFuc0[1] ? "$" : "";
      let $row1 = freezonFuc1[0] ? "$" : "",
        $col1 = freezonFuc1[1] ? "$" : "";

      if (orient == "u") {
        if (!freezonFuc0[0]) {
          row[0] -= step;
        }

        if (!freezonFuc1[0]) {
          row[1] -= step;
        }
      }
      else if (orient == "r") {
        if (!freezonFuc0[1]) {
          col[0] += step;
        }

        if (!freezonFuc1[1]) {
          col[1] += step;
        }
      }
      else if (orient == "l") {
        if (!freezonFuc0[1]) {
          col[0] -= step;
        }

        if (!freezonFuc1[1]) {
          col[1] -= step;
        }
      }
      else {
        if (!freezonFuc0[0]) {
          row[0] += step;
        }

        if (!freezonFuc1[0]) {
          row[1] += step;
        }
      }

      if (row[0] < 0 || col[0] < 0) {
        return _this.error.r;
      }

      if (isNaN(col[0]) && isNaN(col[1])) {
        return prefix + $row0 + (row[0]) + ":" + $row1 + (row[1]);
      }
      else if (isNaN(row[0]) && isNaN(row[1])) {
        return prefix + $col0 + chatatABC(col[0]) + ":" + $col1 + chatatABC(col[1]);
      }
      else {
        return prefix + $col0 + chatatABC(col[0]) + $row0 + (row[0]) + ":" + $col1 + chatatABC(col[1]) + $row1 + (row[1]);
      }
    }
  }


  static iscelldata(txt: string) { //判断是否为单元格格式
    let val = txt.split("!"),
      rangetxt;

    if (val.length > 1) {
      rangetxt = val[1];
    }
    else {
      rangetxt = val[0];
    }

    let reg_cell = /^(([a-zA-Z]+)|([$][a-zA-Z]+))(([0-9]+)|([$][0-9]+))$/g; //增加正则判断单元格为字母+数字的格式：如 A1:B3
    let reg_cellRange = /^(((([a-zA-Z]+)|([$][a-zA-Z]+))(([0-9]+)|([$][0-9]+)))|((([a-zA-Z]+)|([$][a-zA-Z]+))))$/g; //增加正则判断单元格为字母+数字或字母的格式：如 A1:B3，A:A

    if (rangetxt.indexOf(":") == -1) {
      let row = parseInt(rangetxt.replace(/[^0-9]/g, "")) - 1;
      let col = ABCatNum(rangetxt.replace(/[^A-Za-z]/g, ""));

      if (!isNaN(row) && !isNaN(col) && rangetxt.toString().match(reg_cell)) {
        return true;
      }
      else if (!isNaN(row)) {
        return false;
      }
      else if (!isNaN(col)) {
        return false;
      }
      else {
        return false;
      }
    }
    else {
      reg_cellRange = /^(((([a-zA-Z]+)|([$][a-zA-Z]+))(([0-9]+)|([$][0-9]+)))|((([a-zA-Z]+)|([$][a-zA-Z]+)))|((([0-9]+)|([$][0-9]+s))))$/g;

      rangetxt = rangetxt.split(":");

      let row = [], col = [];
      row[0] = parseInt(rangetxt[0].replace(/[^0-9]/g, "")) - 1;
      row[1] = parseInt(rangetxt[1].replace(/[^0-9]/g, "")) - 1;
      if (row[0] > row[1]) {
        return false;
      }

      col[0] = ABCatNum(rangetxt[0].replace(/[^A-Za-z]/g, ""));
      col[1] = ABCatNum(rangetxt[1].replace(/[^A-Za-z]/g, ""));
      if (col[0] > col[1]) {
        return false;
      }

      if (rangetxt[0].toString().match(reg_cellRange) && rangetxt[1].toString().match(reg_cellRange)) {
        return true;
      }
      else {
        return false;
      }
    }
  }
}

export const generateRandomIndex = (prefix: string): string => {
  if (prefix == null) {
    prefix = "Sheet";
  }

  let userAgent = navigator.userAgent.replace(/[^a-zA-Z0-9]/g, "").split("");

  let mid = "";

  for (let i = 0; i < 5; i++) {
    mid += userAgent[Math.round(Math.random() * (userAgent.length - 1))];
  }

  let time = new Date().getTime();

  return prefix + "_" + mid + "_" + time;
}

export const getXmlAttibute = (dom: IattributeList, attr: string, d: string | undefined | null) => {
  let value: any = dom[attr];
  value = value == null ? d : value;
  return value;
}

//列下标  数字转字母
const chatatABC = (index: number) => {
  let wordlen = columeHeader_word.length;

  if (index < wordlen) {
    return columeHeader_word[index];
  }
  else {
    let last = 0, pre = 0, ret = "";
    let i = 1, n = 0;

    while (index >= (wordlen / (wordlen - 1)) * (Math.pow(wordlen, i++) - 1)) {
      n = i;
    }

    let index_ab = index - (wordlen / (wordlen - 1)) * (Math.pow(wordlen, n - 1) - 1);//970
    last = index_ab + 1;

    for (let x = n; x > 0; x--) {
      let last1 = last, x1 = x;//-702=268, 3

      if (x == 1) {
        last1 = last1 % wordlen;

        if (last1 == 0) {
          last1 = 26;
        }

        return ret + columeHeader_word[last1 - 1];
      }

      last1 = Math.ceil(last1 / Math.pow(wordlen, x - 1));
      //last1 = last1 % wordlen;
      ret += columeHeader_word[last1 - 1];

      if (x > 1) {
        last = last - (last1 - 1) * wordlen;
      }
    }
  }
}

/** 
 * @return ratio, default 0.75 1in = 2.54cm = 25.4mm = 72pt = 6pc,  pt = 1/72 In, px = 1/dpi In
*/
export const getptToPxRatioByDPI = (): number => {
  return 72 / 96;
}

/** 
 * @emus EMUs, Excel drawing unit
 * @return pixel
*/
export const getPxByEMUs = (emus: number) => {
  if (emus == null) {
    return 0;
  }
  let inch = emus / 914400;
  let pt = inch * 72;
  let px = pt / getptToPxRatioByDPI();
  return px;
}

/** 
 * @emus EMUs, Excel drawing unit
 * @return pixel
*/
export const getEmusByPx = (px: number) => {
  const pt = px * getptToPxRatioByDPI();
  const inch = pt / 72;
  let emus = inch * 914400;
  return emus;
}

export const isfreezonFuc = (txt: string) => {
  let row = txt.replace(/[^0-9]/g, "");
  let col = txt.replace(/[^A-Za-z]/g, "");
  let row$ = txt.substring(txt.indexOf(row) - 1, txt.indexOf(row));
  let col$ = txt.substring(txt.indexOf(col) - 1, txt.indexOf(col));
  let ret = [false, false];

  if (row$ == "$") {
    ret[0] = true;
  }
  if (col$ == "$") {
    ret[1] = true;
  }

  return ret;
}

export const ABCToNumber = (a: string) => {
  if (a == null || a.length === 0) {
    return Number.NaN;
  }
  const str = a.toLowerCase().split('');
  const al = str.length;
  const getCharNumber = (charX: string) => charX.charCodeAt(0) - 96;
  let numOut = 0;
  let charnum = 0;
  for (let i = 0; i < al; i++) {
    charnum = getCharNumber(str[i]);
    numOut += charnum * 26 ** (al - i - 1);
  }
  if (numOut === 0) {
    return Number.NaN;
  }
  return numOut - 1;
}

const orderA = 'A'.charCodeAt(0);
const orderZ = 'Z'.charCodeAt(0);
/**
 * column subscript number to letters
 * @param n number
 * @returns
 */
export const numberToABC = (n: number) => {
  const len = orderZ - orderA + 1;

  let s = '';

  while (n >= 0) {
    s = String.fromCharCode((n % len) + orderA) + s;

    n = Math.floor(n / len) - 1;
  }

  return s;
}


export const getRangetxt = (range: IluckySheetSelection, sheettxt: string) => {
  let row0: any = range["row"][0], row1: any = range["row"][1];
  let column0: any = range["column"][0], column1: any = range["column"][1];

  if (row0 == null && row1 == null) {
    return sheettxt + numberToABC(column0) + ":" + numberToABC(column1);
  }
  else if (column0 == null && column1 == null) {
    return sheettxt + (row0 + 1) + ":" + (row1 + 1);
  }
  else {
    if (column0 == column1 && row0 == row1) {
      return sheettxt + numberToABC(column0) + (row0 + 1);
    }
    else {
      return sheettxt + numberToABC(column0) + (row0 + 1) + ":" + numberToABC(column1) + (row1 + 1);
    }
  }
}

export const isEmpty = (value: any) => {
  if (value === undefined || value === null) {
    return true;
  }
  return false
}

export const str2num = (val: string) => {
  if (val === undefined || val === null) {
    return val;
  }
  try {
    if (Number.isNaN(Number(val))) return val;
    return Number(val);
  } catch (error) {
    return val
  }
}

export const getBinaryContent = (path: any, options: any) => {
  let promise, resolve: any, reject: any;
  let callback: any;

  if (!options) {
    options = {};
  }

  let createStandardXHR = function () {
    try {
      return new window.XMLHttpRequest();
    } catch (e) { }
  }

  let createActiveXHR = function () {
    try {
      return new (window as any).ActiveXObject("Microsoft.XMLHTTP");
    } catch (e) { }
  }

  const createXHR = (typeof window !== "undefined" && (window as any).ActiveXObject) ?

    function () {
      return createStandardXHR() || createActiveXHR();
    } :
    createStandardXHR;

  if (typeof options === "function") {
    callback = options;
    options = {};
  } else if (typeof options.callback === 'function') {
    callback = options.callback;
  }

  resolve = function (data: any) { callback(null, data); };
  reject = function (err: any) { callback(err, null); };

  try {
    const xhr = createXHR();

    xhr.open('GET', path, true);

    // recent browsers
    if ("responseType" in xhr) {
      xhr.responseType = "arraybuffer";
    }

    // older browser
    if (xhr.overrideMimeType) {
      xhr.overrideMimeType("text/plain; charset=x-user-defined");
    }

    xhr.onreadystatechange = function (event: Event) {
      // use `xhr` and not `this`... thanks IE
      if (xhr.readyState === 4) {
        if (xhr.status === 200 || xhr.status === 0) {
          try {
            resolve(function (xhr: XMLHttpRequest) {
              // for xhr.responseText, the 0xFF mask is applied by JSZip
              return xhr.response || xhr.responseText;
            }(xhr));
          } catch (err: any) {
            reject(new Error(err));
          }
        } else {
          reject(new Error("Ajax error for " + path + " : " + this.status + " " + this.statusText));
        }
      }
    };

    if (options.progress) {
      xhr.onprogress = function (e: any) {
        options.progress({
          path: path,
          originalEvent: e,
          percent: e.loaded / e.total * 100,
          loaded: e.loaded,
          total: e.total
        });
      };
    }

    xhr.send();

  } catch (e: any) {
    reject(new Error(e), null);
  }

  return promise;
}

export const generateRandomId = (n: number = 21, alphabet?: string): string => {
  if (alphabet) {
    return customAlphabet(alphabet, n)();
  }
  return nanoid(n);
}

export const hexToRgbArray = (hex: string) => {
  let sColor = hex.toLowerCase();
  //十六进制颜色值的正则表达式
  let reg = /^#([0-9a-fA-f]{3}|[0-9a-fA-f]{6})$/;
  // 如果是16进制颜色
  if (sColor && reg.test(sColor)) {
    if (sColor.length === 4) {
      let sColorNew = "#";
      for (let i = 1; i < 4; i += 1) {
        sColorNew += sColor.slice(i, i + 1).concat(sColor.slice(i, i + 1));
      }
      sColor = sColorNew;
    }
    //处理六位的颜色值
    let sColorChange: number[] = [];
    for (let i = 1; i < 7; i += 2) {
      sColorChange.push(parseInt("0x" + sColor.slice(i, i + 2)));
    }
    return sColorChange;
  }
  return null;
}

/**
 * RGB 颜色值转换为 HSL.
 * 转换公式参考自 http://en.wikipedia.org/wiki/HSL_color_space.
 * r, g, 和 b 需要在 [0, 255] 范围内
 * 返回的 h, s, 和 l 在 [0, 1] 之间
 *
 * @param   Number  r       红色色值
 * @param   Number  g       绿色色值
 * @param   Number  b       蓝色色值
 * @return  Array           HSL各值数组
 */
const rgbToHsl = (r: number, g: number, b: number) => {
  r /= 255, g /= 255, b /= 255;
  let max = Math.max(r, g, b), min = Math.min(r, g, b);
  let h: any, s: any, l: any = (max + min) / 2;

  if (max == min) {
    h = s = 0; // achromatic
  } else {
    let d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    switch (max) {
      case r: h = (g - b) / d + (g < b ? 6 : 0); break;
      case g: h = (b - r) / d + 2; break;
      case b: h = (r - g) / d + 4; break;
    }
    h /= 6;
  }

  return [h, s, l];
}

/**
 * HSL颜色值转换为RGB. 
 * 换算公式改编自 http://en.wikipedia.org/wiki/HSL_color_space.
 * h, s, 和 l 设定在 [0, 1] 之间
 * 返回的 r, g, 和 b 在 [0, 255]之间
 *
 * @param   Number  h       色相
 * @param   Number  s       饱和度
 * @param   Number  l       亮度
 * @return  Array           RGB色值数值
 */
const hslToRgb = (h: number, s: number, l: number) => {
  let r, g, b;

  if (s == 0) {
    r = g = b = l; // achromatic
  } else {
    let hue2rgb = (p: number, q: number, t: number) => {
      if (t < 0) t += 1;
      if (t > 1) t -= 1;
      if (t < 1 / 6) return p + (q - p) * 6 * t;
      if (t < 1 / 2) return q;
      if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
      return p;
    }

    let q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    let p = 2 * l - q;
    r = hue2rgb(p, q, h + 1 / 3);
    g = hue2rgb(p, q, h);
    b = hue2rgb(p, q, h - 1 / 3);
  }

  return [Math.round(r * 255), Math.round(g * 255), Math.round(b * 255)];
}

const rgbToHex = (rgb: string) => {
  //十六进制颜色值的正则表达式
  let reg = /^#([0-9a-fA-f]{3}|[0-9a-fA-f]{6})$/;
  // 如果是rgb颜色表示
  if (/^(rgb|RGB)/.test(rgb)) {
    let aColor = rgb.replace(/(?:\(|\)|rgb|RGB)*/g, "").split(",");
    let strHex = "#";
    for (let i = 0; i < aColor.length; i++) {
      let hex = Number(aColor[i]).toString(16);
      if (hex.length < 2) {
        hex = '0' + hex;
      }
      strHex += hex;
    }
    if (strHex.length !== 7) {
      strHex = rgb;
    }
    return strHex;
  } else if (reg.test(rgb)) {
    let aNum = rgb.replace(/#/, "").split("");
    if (aNum.length === 6) {
      return rgb;
    } else if (aNum.length === 3) {
      let numHex = "#";
      for (let i = 0; i < aNum.length; i += 1) {
        numHex += (aNum[i] + aNum[i]);
      }
      return numHex;
    }
  }
  return rgb;
}

export const LightenDarkenColor = (sixColor: string, tint: number) => {
  let hex: string = sixColor.substring(sixColor.length - 6, sixColor.length);
  let rgbArray: any = hexToRgbArray("#" + hex);
  let hslArray = rgbToHsl(rgbArray[0], rgbArray[1], rgbArray[2]);
  if (tint > 0) {
    hslArray[2] = hslArray[2] * (1.0 - tint) + tint;
  }
  else if (tint < 0) {
    hslArray[2] = hslArray[2] * (1.0 + tint)
  }
  else {
    return "#" + hex;
  }

  let newRgbArray = hslToRgb(hslArray[0], hslArray[1], hslArray[2]);

  return rgbToHex("RGB(" + newRgbArray.join(",") + ")");
}

export const replaceSpecialWrap = (text: string): string => {
  text = text.replace(/_x000D_/g, "").replace(/&#13;&#10;/g, "\r\n").replace(/&#13;/g, "\r").replace(/&#10;/g, "\n");
  return text;
}

/**
 * get the value in the formula
 *
 * @param {string} value - extracted value
 * @returns {string[]}
 */
export const getMultiFormulaValue = (value: string): string[] => {
  if (!value || value?.length <= 0) return [];

  const lenReg = new RegExp("formula", "g");
  const len = (value.match(lenReg)?.length || 0) / 2;

  if (len === 0) return [];

  let retArr: any = [];
  for (let i = 1; i <= len; i++) {
    const startLen = `<formula${i}>`?.length;
    const start = value.indexOf(`<formula${i}>`);
    const end = value.indexOf(`</formula${i}>`);
    const _value = value.substring(start + startLen, end);
    retArr.push(escapeCharacter(_value.replace(/&quot;|^\"|\"$/g, "")));
  }
  return retArr;
}

/**
 * strip x14 format data
 *
 * @param {string} value
 * @returns {Object} - { formula, sqref }
 */
export const getPeelOffX14 = (value: string): { [key: string]: any } => {
  if (!value || value?.length <= 0) return {};

  // formula
  const formulaReg = new RegExp("</x14:formula[^]>", "g");
  const lastIndex = value.match(formulaReg)?.length;
  const lastValue = `</x14:formula${lastIndex}>`;
  const lastValueEnd = value.indexOf(lastValue);
  let formulaValue = value.substring(0, lastValueEnd + lastValue.length);
  formulaValue = formulaValue
    .replace(/<xm:f>/g, "")
    .replace(/<\/xm:f>/g, "")
    .replace(/x14:/g, "")
    .replace(/\/x14:/g, "");
  const formula = formulaValue;

  // sqref
  const xmSqrefLen = "<xm:sqref>".length;
  const sqrefStart = value.indexOf("<xm:sqref>");
  const sqrefEnd = value.indexOf("</xm:sqref>");
  const sqref = value.substring(sqrefStart + xmSqrefLen, sqrefEnd);

  return {
    formula,
    sqref,
  };
}

export const getRelationShip = (params: {
  rid: string,
  fileName: string,
  callback?: (src: string) => any,
  readXml: ReadXml
}) => {
  const { rid, fileName, callback, readXml } = params;
  let Relationships = readXml.getElementsByTagName("Relationships/Relationship", fileName);

  if (Relationships != null && Relationships.length > 0) {
    for (let i = 0; i < Relationships.length; i++) {
      let Relationship = Relationships[i];
      let attrList = Relationship.attributeList;
      let Id = getXmlAttibute(attrList, "Id", null);
      let src = getXmlAttibute(attrList, "Target", null);
      if (Id == rid) {
        src = src.replace(/\.\.\//g, "");
        if (callback) {
          return callback(src);
        } else {
          return src;
        }
      }
    }
  }
  return null;
}

//列下标  字母转数字
const ABCatNum = (abc: string) => {
  abc = abc.toUpperCase();

  let abc_len = abc.length;
  if (abc_len == 0) {
    return NaN;
  }

  let abc_array = abc.split("");
  let wordlen = columeHeader_word.length;
  let ret = 0;

  for (let i = abc_len - 1; i >= 0; i--) {
    if (i == abc_len - 1) {
      ret += columeHeader_word_index[abc_array[i]];
    }
    else {
      ret += Math.pow(wordlen, abc_len - i - 1) * (columeHeader_word_index[abc_array[i]] + 1);
    }
  }

  return ret;
}

export const getcellrange = (txt: string) => {
  let val = txt.split("!");

  let sheettxt = "", rangetxt = "";

  if (val.length > 1) {
    sheettxt = val[0];
    rangetxt = val[1];
  }
  else {
    rangetxt = val[0];
  }

  if (rangetxt.indexOf(":") == -1) {
    let row = parseInt(rangetxt.replace(/[^0-9]/g, "")) - 1;
    let col = ABCatNum(rangetxt.replace(/[^A-Za-z]/g, ""));

    if (!isNaN(row) && !isNaN(col)) {
      return {
        "row": [row, row],
        "column": [col, col],
      };
    }
    else {
      return null;
    }
  }
  else {
    let rangetxtArray: string[] = rangetxt.split(":");
    let row = [], col = [];
    row[0] = parseInt(rangetxtArray[0].replace(/[^0-9]/g, "")) - 1;
    row[1] = parseInt(rangetxtArray[1].replace(/[^0-9]/g, "")) - 1;
    // if (isNaN(row[0])) {
    //     row[0] = 0;
    // }
    // if (isNaN(row[1])) {
    //     row[1] = sheetdata.length - 1;
    // }
    if (row[0] > row[1]) {
      return null;
    }
    col[0] = ABCatNum(rangetxtArray[0].replace(/[^A-Za-z]/g, ""));
    col[1] = ABCatNum(rangetxtArray[1].replace(/[^A-Za-z]/g, ""));
    // if (isNaN(col[0])) {
    //     col[0] = 0;
    // }
    // if (isNaN(col[1])) {
    //     col[1] = sheetdata[0].length - 1;
    // }
    if (col[0] > col[1]) {
      return null;
    }

    return {
      "row": row,
      "column": col,
    };
  }
}

export const isChinese = (temp: string): boolean => {
  const re = /[^\u4e00-\u9fa5]/;
  const reg = /[\u3002|\uff1f|\uff01|\uff0c|\u3001|\uff1b|\uff1a|\u201c|\u201d|\u2018|\u2019|\uff08|\uff09|\u300a|\u300b|\u3008|\u3009|\u3010|\u3011|\u300e|\u300f|\u300c|\u300d|\ufe43|\ufe44|\u3014|\u3015|\u2026|\u2014|\uff5e|\ufe4f|\uffe5]/;
  if (reg.test(temp)) return true;
  if (re.test(temp)) return false;
  return true;
}

export const isJapanese = (temp: string): boolean => {
  const re = /[^\u0800-\u4e00]/;
  if (re.test(temp)) return false;
  return true;
}

export const isKoera = (chr: any): boolean => {
  if (((chr > 0x3130 && chr < 0x318F) ||
    (chr >= 0xAC00 && chr <= 0xD7A3))) {
    return true;
  }
  return false;
}

/** 
 * @columnWidth Excel column width
 * @return pixel column width
*/
export const getColumnWidthPixel = (columnWidth: number) => {
  let pix = Math.round((columnWidth - 0.83) * 8 + 5);
  return pix;
}

/** 
 * @rowHeight Excel row height
 * @return pixel row height
*/
export const getRowHeightPixel = (rowHeight: number) => {
  let pix = Math.round(rowHeight / getptToPxRatioByDPI());
  return pix;
}

/**
 * single sequence to number
 * example:
 *  1、A1 -> 0_0
 *  2、ES14 -> 13_4
 *
 * @param {string} sqref - before sequence
 * @returns {string} - after sequence
 */
export const getSingleSequenceToNum = (sqref: string): string => {
  let sqrefArray: any = sqref.match(/[A-Z]+|[0-9]+/g);
  let sqrefLen = sqrefArray.length;
  let regEn = new RegExp("^[A-Z]+$");
  let ret = "";
  for (let i = sqrefLen - 1; i >= 0; i--) {
    let cur = sqrefArray[i];
    if (regEn.test(cur)) {
      ret += ABCatNum(cur) + "_";
    } else {
      ret += parseInt(cur) - 1 + "_";
    }
  }
  return ret.substring(0, ret.length - 1);
}

/**
 * R1C1 to Sequence
 * example: sheet2!R1C1 => sheet!A1
 *
 * @param {string} value - R1C1 value
 * @returns
 */
export const getTransR1C1ToSequence = (value: string): string => {
  if (!value && value?.length <= 0) return "";

  const len = value.length;
  const index = value.lastIndexOf("!");
  const valueArr = [value.slice(0, index), value.slice(index + 1, len)];
  const repStr = valueArr[1] || "";
  const indexR = repStr.indexOf("R");
  const indexC = repStr.indexOf("C");

  const row = Number(repStr.slice(indexR + 1, indexC));
  const column = chatatABC(Number(repStr.slice(indexC + 1, repStr?.length)) - 1);

  return `${valueArr[0]}!${column}${row}`;
}

/**
 * get region sequence
 * example:
 *  1、[A1:C2'] -> ['A1', 'A2', 'B1', 'B2', 'C1', 'C2']
 *
 * @param {string[]} arr - formats arr
 * @returns {string[]} - after arr
 */
export const getRegionSequence = (arr: string[]): string[] => {
  let formatArr: string[] = [];

  const regEn = new RegExp(/[A-Z]+|[0-9]+/g);
  const startArr: any = arr[0]?.match(regEn);
  const lastArr: any = arr[1]?.match(regEn);
  const columnMax = Math.max(...[ABCatNum(startArr[0]), ABCatNum(lastArr[0])]);
  const columnMin = Math.min(...[ABCatNum(startArr[0]), ABCatNum(lastArr[0])]);
  const rowMax = Math.max(...[parseInt(startArr[1]), parseInt(lastArr[1])]);
  const rowMin = Math.min(...[parseInt(startArr[1]), parseInt(lastArr[1])]);

  for (let i = columnMin; i <= columnMax; i++) {
    for (let j = rowMin; j <= rowMax; j++) {
      formatArr.push(`${chatatABC(i)}${j}`);
    }
  }

  return formatArr;
}

/**
 * unified processing of conversion formats
 * example:
 *  1、['E38', 'A1:C2'] -> ['E38', 'A1', 'A2', 'B1', 'B2', 'C1', 'C2']
 *
 * @param {string[]} arr - formats arr
 * @returns {string[]} - after arr
 */
export const getSqrefRawArrFormat = (arr: string[]): string[] => {
  arr?.map((el) => {
    if (el.includes(":")) {
      let tempArr: string[] = el.split(":");
      if (tempArr?.length === 2) {
        arr = arr.concat(getRegionSequence(tempArr));
        arr.splice(arr.indexOf(el), 1);
      }
    }
  });

  const resultArr = arr.filter(
    (value, index, array) => array.indexOf(value) === index
  );

  return resultArr;
}

/**
 * multi sequence conversion
 * example:
 *  1、E14 -> 13_4
 *  2、E14 J14 O14 T14 Y14 AD14 AI14 AN14 AS14 AX14 ->
 *     ['13_4', '13_9','13_14', '13_19', '13_24', '13_3', '13_8',  '13_13', '13_18', '13_23']
 *  3、E46:E47 -> ['45_4',  '46_4']
 *
 * @param {string} sqref - before sequence
 * @returns {string[]}
 */
export const getMultiSequenceToNum = (sqref: string): string[] => {
  if (!sqref || sqref?.length <= 0) return [];
  sqref = sqref.toUpperCase();
  let sqrefRawArr = sqref.split(" ");
  let sqrefArr = sqrefRawArr.filter((e) => e && e.trim());
  let sqrefLastArr = getSqrefRawArrFormat(sqrefArr);

  let resArr: string[] = [];
  for (let i = 0; i < sqrefLastArr.length; i++) {
    let _res = getSingleSequenceToNum(sqrefLastArr[i]);
    if (_res) resArr.push(_res);
  }
  return resArr;
}

export const handleStyle = (
  row: IluckySheetCelldata,
  borderInfo?: IluckySheetborderInfoCellForImp,
  domContent: boolean = false
) => {
  const { v } = row;
  if (typeof v === 'string' || v === null || v === undefined) {
    return undefined;
  }
  // 0 middle, 1 up, 2 down
  const VerticalAlignMap: any = {
    0: VerticalAlign.MIDDLE,
    1: VerticalAlign.TOP,
    2: VerticalAlign.BOTTOM,
  };
  let border: Nullable<IBorderData> = undefined;
  if (borderInfo?.value && !domContent) {
    const handleBorder: (
      con: IluckySheetborderInfoCellValueStyle
    ) => IBorderStyleData | null = (con: IluckySheetborderInfoCellValueStyle) => {
      if (!con) return null;
      return {
        s: con.style,
        cl: { rgb: con.color, th: ThemeColorType.DARK1 },
      };
    };
    border = {
      t: handleBorder(borderInfo.value?.t),
      r: handleBorder(borderInfo.value?.r),
      b: handleBorder(borderInfo.value?.b),
      l: handleBorder(borderInfo.value?.l),
      bl_tr: handleBorder(borderInfo.value?.bl_tr),
      tl_br: handleBorder(borderInfo.value?.tl_br),
    };
  }
  const TextWrap: any = {
    0: WrapStrategy.CLIP,
    1: WrapStrategy.OVERFLOW,
    2: WrapStrategy.WRAP,
  };

  let angle = undefined;
  const vtMap: any = {
    1: 45,
    2: 135,
    3: 255,
    4: 90,
    5: 180,
  };
  if (v.tr) angle = vtMap[v.tr];
  if (v.rt) angle = v.rt;
  const unMap: any = {
    0: TextDecoration.DASH,
    1: TextDecoration.SINGLE,
    2: TextDecoration.DOUBLE,
    3: TextDecoration.SINGLE,
    4: TextDecoration.DOUBLE,
  };
  // 0 center, 1 left, 2 right
  const htMap: any = {
    0: HorizontalAlign.CENTER,
    1: HorizontalAlign.LEFT,
    2: HorizontalAlign.RIGHT,
  };
  return {
    // bbl: , // bottomBorerLine
    bd: border, // border
    bg: v.bg !== undefined ? { rgb: v.bg, th: ThemeColorType.DARK1 } : undefined, // background
    bl: v.bl, // bold 0: false 1: true
    cl: v.fc !== undefined ? { rgb: v.fc, th: ThemeColorType.DARK1 } : undefined, // foreground
    ff: v.ff, // fontFamily
    fs: v.fs, // fontSize
    ht: v.ht !== undefined ? htMap[v.ht] : undefined, // horizontalAlignment
    it: v.it, // italic 0: false 1: true
    n: v.ct?.fa !== undefined ? { pattern: v.ct.fa } : undefined, //Numfmt pattern
    // ol: { s: v.cl === 0 ? BooleanNumber.TRUE : BooleanNumber.FALSE}, // overline
    // pd: , // padding
    st:
      v.cl !== undefined
        ? { s: v.cl === 1 ? BooleanNumber.TRUE : BooleanNumber.FALSE }
        : undefined, // strikethrough
    tb: v.tb !== undefined ? TextWrap[v.tb] : undefined, // wrapStrategy
    // td: , // textDirection
    tr:
      angle !== undefined
        ? {
          a: angle,
          v: v.tr || v.rt ? BooleanNumber.TRUE : BooleanNumber.FALSE,
        }
        : undefined, // textRotation
    ul:
      v.un !== undefined
        ? {
          s: v.un === undefined ? BooleanNumber.FALSE : BooleanNumber.TRUE,
          t: v.un ? unMap[v.un] : TextDecoration.DASH,
        }
        : undefined, // underline
    // va: , // (Subscript 下标 /Superscript上标 Text)
    vt: v.vt !== undefined ? VerticalAlignMap[v.vt] : undefined, // verticalAlignment
  };
};