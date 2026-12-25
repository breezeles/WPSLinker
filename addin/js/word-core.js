/*!
 * WPS 超链接书签 - WPS 文字（Word）核心纯函数
 *
 * 负责：书签名校验、Word 超链接地址生成（含 Excel 分表）、显示文本规则，以及本地
 * .docx 书签 / .xlsx 工作表解析（ZIP 目录 + DEFLATE 解压）。
 *
 * 不依赖 DOM 与 WPS API，可同时在浏览器（window.WordLinkerCore）和 Node
 * （module.exports）中运行，方便单元测试。
 */
(function (root, factory) {
  var api = factory();
  if (typeof module === "object" && module.exports) {
    module.exports = api;
  }
  if (root) {
    root.WordLinkerCore = api;
  }
})(typeof window !== "undefined" ? window : globalThis, function () {
  "use strict";

  // 书签名会写进超链接的 SubAddress，不能包含 # 或换行
  var BOOKMARK_FORBIDDEN_RE = /[#\r\n]/;
  // 无需加引号的工作表名（与表格版保持一致）
  var SIMPLE_SHEET_RE = /^[A-Za-z_\u4e00-\u9fff][A-Za-z0-9_.\u4e00-\u9fff]*$/;
  var CELL_RE = /^[A-Za-z]{1,3}[1-9][0-9]{0,6}$/;
  // 文字版链接表格时固定定位到 A1，和表格版行为一致
  var FIXED_CELL = "A1";

  /**
   * 去掉路径最后一个点之后的扩展名（兼容 / 与 \ 分隔符）。
   * @param {string} token 文件名或完整路径
   * @returns {string}
   */
  function stripExtension(token) {
    var text = String(token || "");
    var slash = Math.max(text.lastIndexOf("/"), text.lastIndexOf("\\"));
    var base = text.slice(slash + 1);
    var dot = base.lastIndexOf(".");
    if (dot <= 0) {
      return text;
    }
    return text.slice(0, slash + 1 + dot);
  }

  /**
   * 校验并规范化书签名。
   * @param {string} name 书签名
   * @returns {string} 去掉首尾空白后的书签名
   * @throws {Error} 书签名为空或包含 # / 换行
   */
  function normalizeBookmark(name) {
    var text = name === undefined || name === null ? "" : String(name);
    var trimmed = text.replace(/^\s+|\s+$/g, "");
    if (!trimmed) {
      throw new Error("书签不能为空");
    }
    if (BOOKMARK_FORBIDDEN_RE.test(trimmed)) {
      throw new Error("书签名包含非法字符：" + trimmed);
    }
    return trimmed;
  }

  /**
   * 计算目标文档在地址里的写法：完整路径或文件名；同文档链接返回空字符串。
   * @param {Object} spec WordLinkSpec
   * @returns {string}
   * @throws {Error} 目标文档为空
   */
  function resolveAddress(spec) {
    var opts = spec.options || {};
    if (opts.internal) {
      return "";
    }
    var token = opts.absolutePath && spec.docPath ? spec.docPath : spec.docName;
    token = token === undefined || token === null ? "" : String(token).replace(/^\s+|\s+$/g, "");
    if (!token) {
      throw new Error("目标文档不能为空");
    }
    return token;
  }

  /**
   * 显示文本：优先调用方传入的内容，留空则默认 “文档名/书签名”。
   * @param {Object} spec WordLinkSpec
   * @returns {string}
   */
  function defaultDisplayText(spec) {
    var custom = String(spec.displayText || "").replace(/^\s+|\s+$/g, "");
    if (custom) {
      return custom;
    }
    var bookmark = normalizeBookmark(spec.target);
    var doc = stripExtension(String(spec.docName || ""));
    return doc ? doc + "/" + bookmark : bookmark;
  }

  /**
   * 按需给工作表名加单引号（始终加引号时符合 WPS 写法），并转义内部单引号。
   * @param {string} name 工作表名
   * @param {boolean} always 是否始终加引号
   * @returns {string}
   * @throws {Error} 工作表名为空
   */
  function quoteSheetName(name, always) {
    var text = name === undefined || name === null ? "" : String(name);
    if (!text.replace(/^\s+|\s+$/g, "")) {
      throw new Error("工作表名称不能为空");
    }
    var needsQuote = !!always || !SIMPLE_SHEET_RE.test(text) || CELL_RE.test(text);
    if (!needsQuote) {
      return text;
    }
    return "'" + text.replace(/'/g, "''") + "'";
  }

  /**
   * 根据 WordLinkSpec 生成 PreparedLink。
   * 支持三种目标：
   * - 定位 Word 书签（target 非空，默认）；
   * - 直接链接到文档本身（targetKind="file" / target 为空）；
   * - 链接到 Excel 工作簿的指定工作表 A1（targetKind="sheet"）。
   * linkText 仅用于界面反馈，不是 Word 内部存储格式（Word 用 Address + SubAddress 两个字段）。
   * @param {Object} spec
   * @returns {{address: string, subAddress: string, linkText: string, displayText: string, spec: Object}}
   */
  function prepareWordLink(spec) {
    var rawTarget = spec.target === undefined || spec.target === null ? "" : String(spec.target).trim();
    var address = resolveAddress(spec);

    // 链接到 Excel 分表：与表格版一致，SubAddress 写 '工作表'!A1
    if (spec.targetKind === "sheet") {
      var sheet = String(spec.sheet === undefined || spec.sheet === null ? "" : spec.sheet)
        .replace(/^\s+|\s+$/g, "");
      if (!sheet) {
        throw new Error("目标工作表不能为空");
      }
      var subAddress = quoteSheetName(sheet, true) + "!" + FIXED_CELL;
      var sheetDisplay = String(spec.displayText || "").replace(/^\s+|\s+$/g, "");
      if (!sheetDisplay) {
        var base = stripExtension(String(spec.docName || ""));
        sheetDisplay = base ? base + "/" + sheet : sheet;
      }
      return {
        address: address,
        subAddress: subAddress,
        linkText: address ? address + "#" + subAddress : "#" + subAddress,
        displayText: sheetDisplay,
        spec: spec
      };
    }

    // 直接链接到文档本身：不带书签，Word 中只需 Address
    if (spec.targetKind === "file" || !rawTarget) {
      var docDisplay = String(spec.displayText || "").trim() || String(spec.docName || "").trim();
      if (!docDisplay) {
        throw new Error("显示文本不能为空");
      }
      return {
        address: address,
        subAddress: "",
        linkText: address,
        displayText: docDisplay,
        spec: spec
      };
    }

    var bookmark = normalizeBookmark(spec.target);
    var displayText = defaultDisplayText(spec);
    return {
      address: address,
      subAddress: bookmark,
      linkText: address ? address + "#" + bookmark : "#" + bookmark,
      displayText: displayText,
      spec: spec
    };
  }

  /**
   * 只替换显示文本，保留地址与书签（写入前按选中文字覆盖显示文本时使用）。
   * @param {Object} link PreparedLink
   * @param {string} displayText 新的显示文本
   * @returns {Object}
   */
  function rebuildWordDisplay(link, displayText) {
    return {
      address: link.address,
      subAddress: link.subAddress,
      linkText: link.linkText,
      displayText: displayText,
      spec: link.spec
    };
  }

  /**
   * 把文件内容统一转成 Uint8Array。
   * @param {Uint8Array|ArrayBuffer|Array<number>} data
   * @returns {Uint8Array}
   * @throws {Error} 数据不可识别
   */
  function toUint8(data) {
    if (typeof Uint8Array !== "undefined" && data instanceof Uint8Array) {
      return data;
    }
    if (typeof ArrayBuffer !== "undefined" && data instanceof ArrayBuffer) {
      return new Uint8Array(data);
    }
    if (data && typeof data.length === "number") {
      return new Uint8Array(data);
    }
    throw new Error("无法读取文档内容");
  }

  function readU16(bytes, offset) {
    return bytes[offset] | (bytes[offset + 1] << 8);
  }

  function readU32(bytes, offset) {
    return (
      (bytes[offset] |
        (bytes[offset + 1] << 8) |
        (bytes[offset + 2] << 16) |
        (bytes[offset + 3] << 24)) >>>
      0
    );
  }

  function asciiFromBytes(bytes, start, length) {
    var out = "";
    for (var i = 0; i < length; i++) {
      out += String.fromCharCode(bytes[start + i]);
    }
    return out;
  }

  /**
   * 在 ZIP 中央目录中查找指定条目并取出原始内容（已解压）。
   * 只实现 docx 需要的 stored / deflate 两种压缩方式，避免引入完整 ZIP 库。
   * @param {Uint8Array} bytes ZIP 文件字节
   * @param {string} entryName 条目路径，如 word/document.xml
   * @param {Object} PakoLib pako 库（解压 deflate 用）
   * @returns {Uint8Array}
   * @throws {Error} 文件不是有效 ZIP、缺少条目或不支持压缩方式
   */
  function extractZipEntry(bytes, entryName, PakoLib) {
    var eocd = -1;
    var minOffset = Math.max(0, bytes.length - 65557);
    for (var i = bytes.length - 22; i >= minOffset; i--) {
      if (
        bytes[i] === 0x50 &&
        bytes[i + 1] === 0x4b &&
        bytes[i + 2] === 0x05 &&
        bytes[i + 3] === 0x06
      ) {
        eocd = i;
        break;
      }
    }
    if (eocd < 0) {
      throw new Error("不是有效的 docx 文件（缺少 ZIP 目录），请确认文件未损坏且不是 .doc 旧格式");
    }
    var total = readU16(bytes, eocd + 10);
    var offset = readU32(bytes, eocd + 16);
    for (var n = 0; n < total; n++) {
      if (offset + 46 > bytes.length || readU32(bytes, offset) !== 0x02014b50) {
        break;
      }
      var method = readU16(bytes, offset + 10);
      var compressedSize = readU32(bytes, offset + 20);
      var nameLen = readU16(bytes, offset + 28);
      var extraLen = readU16(bytes, offset + 30);
      var commentLen = readU16(bytes, offset + 32);
      var localOffset = readU32(bytes, offset + 42);
      var name = asciiFromBytes(bytes, offset + 46, nameLen);
      if (name === entryName) {
        if (localOffset + 30 > bytes.length || readU32(bytes, localOffset) !== 0x04034b50) {
          throw new Error("docx 文件结构损坏（本地文件头无效）");
        }
        var localNameLen = readU16(bytes, localOffset + 26);
        var localExtraLen = readU16(bytes, localOffset + 28);
        var dataStart = localOffset + 30 + localNameLen + localExtraLen;
        var dataEnd = dataStart + compressedSize;
        if (dataEnd > bytes.length) {
          throw new Error("docx 文件结构损坏（条目长度超出文件）");
        }
        var raw = bytes.subarray(dataStart, dataEnd);
        if (method === 0) {
          return raw;
        }
        if (method === 8) {
          if (!PakoLib || typeof PakoLib.inflateRaw !== "function") {
            throw new Error("缺少解压库（libs/pako.min.js）");
          }
          return PakoLib.inflateRaw(raw);
        }
        throw new Error("不支持的 ZIP 压缩方式：" + method);
      }
      offset += 46 + nameLen + extraLen + commentLen;
    }
    throw new Error("docx 中缺少 " + entryName + "，请确认为 WPS 文字 / Word 文档");
  }

  /**
   * 把 UTF-8 字节解码为字符串（不依赖 TextDecoder，兼容 Win7 旧内核）。
   * @param {Uint8Array} bytes
   * @returns {string}
   */
  function utf8Decode(bytes) {
    var chunks = [];
    var chunk = [];
    var i = 0;
    var len = bytes.length;
    function flush() {
      if (chunk.length) {
        chunks.push(chunk.join(""));
        chunk = [];
      }
    }
    while (i < len) {
      var b0 = bytes[i++];
      var code = 0xfffd;
      if (b0 < 0x80) {
        code = b0;
      } else if ((b0 & 0xe0) === 0xc0 && i < len) {
        code = ((b0 & 0x1f) << 6) | (bytes[i++] & 0x3f);
      } else if ((b0 & 0xf0) === 0xe0 && i + 1 < len) {
        code = ((b0 & 0x0f) << 12) | ((bytes[i++] & 0x3f) << 6) | (bytes[i++] & 0x3f);
      } else if ((b0 & 0xf8) === 0xf0 && i + 2 < len) {
        code =
          ((b0 & 0x07) << 18) |
          ((bytes[i++] & 0x3f) << 12) |
          ((bytes[i++] & 0x3f) << 6) |
          (bytes[i++] & 0x3f);
      }
      if (code > 0xffff) {
        code -= 0x10000;
        chunk.push(String.fromCharCode(0xd800 + (code >> 10), 0xdc00 + (code & 0x3ff)));
      } else {
        chunk.push(String.fromCharCode(code));
      }
      if (chunk.length >= 4096) {
        flush();
      }
    }
    flush();
    return chunks.join("");
  }

  /** 解码 XML 里常见的实体与数字引用。 */
  function decodeXmlEntities(text) {
    return String(text || "").replace(/&(#x?[0-9a-fA-F]+|amp|lt|gt|quot|apos);/g, function (all, code) {
      if (code === "amp") {
        return "&";
      }
      if (code === "lt") {
        return "<";
      }
      if (code === "gt") {
        return ">";
      }
      if (code === "quot") {
        return '"';
      }
      if (code === "apos") {
        return "'";
      }
      if (code.charAt(0) === "#") {
        var isHex = code.charAt(1) === "x" || code.charAt(1) === "X";
        var num = parseInt(isHex ? code.slice(2) : code.slice(1), isHex ? 16 : 10);
        if (!isNaN(num) && num > 0 && num <= 0x10ffff) {
          if (num > 0xffff) {
            num -= 0x10000;
            return String.fromCharCode(0xd800 + (num >> 10), 0xdc00 + (num & 0x3ff));
          }
          return String.fromCharCode(num);
        }
      }
      return all;
    });
  }

  /**
   * 从本地 .docx / .docm 中解析用户书签名称（按文档顺序、去重）。
   * 以 _ 开头的隐藏书签（_GoBack、目录 _Toc 等）会被忽略。
   * @param {Object} PakoLib pako 库
   * @param {Uint8Array|ArrayBuffer} data 文件内容
   * @returns {string[]} 书签名列表
   * @throws {Error} 文件不是有效 docx 或缺少 document.xml
   */
  function parseDocxBookmarks(PakoLib, data) {
    var bytes = toUint8(data);
    var xmlBytes = extractZipEntry(bytes, "word/document.xml", PakoLib);
    var xml = utf8Decode(xmlBytes);
    var seen = {};
    var result = [];
    var tagRe = /<(?:[A-Za-z0-9_]+:)?bookmarkStart\b[^>]*>/g;
    var match;
    while ((match = tagRe.exec(xml))) {
      var attr = /\b(?:[A-Za-z0-9_]+:)?name\s*=\s*"([^"]*)"/.exec(match[0]);
      if (!attr) {
        continue;
      }
      var name = decodeXmlEntities(attr[1]).replace(/^\s+|\s+$/g, "");
      if (!name || name.charAt(0) === "_" || seen[name]) {
        continue;
      }
      seen[name] = true;
      result.push(name);
    }
    return result;
  }

  /**
   * 从本地 .xlsx / .xlsm 中解析工作表名称（按工作簿中的顺序、去重）。
   * 只读取 xl/workbook.xml，不加载完整电子表格库，兼容 Win7 旧内核。
   * @param {Object} PakoLib pako 库
   * @param {Uint8Array|ArrayBuffer} data 文件内容
   * @returns {string[]} 工作表名称列表
   * @throws {Error} 文件不是有效 xlsx 或缺少 workbook.xml
   */
  function parseXlsxSheets(PakoLib, data) {
    var bytes = toUint8(data);
    var xmlBytes = extractZipEntry(bytes, "xl/workbook.xml", PakoLib);
    var xml = utf8Decode(xmlBytes);
    var seen = {};
    var result = [];
    var tagRe = /<(?:[A-Za-z0-9_]+:)?sheet\b[^>]*>/g;
    var match;
    while ((match = tagRe.exec(xml))) {
      var attr = /\b(?:[A-Za-z0-9_]+:)?name\s*=\s*"([^"]*)"/.exec(match[0]);
      if (!attr) {
        continue;
      }
      var name = decodeXmlEntities(attr[1]).replace(/^\s+|\s+$/g, "");
      if (!name || seen[name]) {
        continue;
      }
      seen[name] = true;
      result.push(name);
    }
    return result;
  }

  return {
    stripExtension: stripExtension,
    quoteSheetName: quoteSheetName,
    normalizeBookmark: normalizeBookmark,
    prepareWordLink: prepareWordLink,
    rebuildWordDisplay: rebuildWordDisplay,
    parseDocxBookmarks: parseDocxBookmarks,
    parseXlsxSheets: parseXlsxSheets,
    extractZipEntry: extractZipEntry,
    utf8Decode: utf8Decode
  };
});
