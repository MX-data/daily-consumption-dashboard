/* xlsx-lite.js —— 轻量 xlsx 读取器（纯前端 / Node 通用，无第三方依赖）
 * 原理：xlsx 本质是 zip，用浏览器原生 DecompressionStream 解 deflate-raw，
 *      再解析 xl/worksheets/sheetN.xml + xl/sharedStrings.xml。
 * 输出：二维数组 rows（字符串/数字），日期型表头会转成 'YYYY-MM-DD'。
 * 用法：const rows = await XLSX_LITE.read(arrayBuffer);
 */
(function (root) {
  'use strict';

  function dvOf(buf) {
    if (buf instanceof ArrayBuffer) return new DataView(buf);
    return new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  }

  async function inflateRaw(bytes) {
    if (typeof DecompressionStream === 'undefined') {
      throw new Error('当前浏览器不支持解压(zip)，请把 Excel 另存为 CSV 后再导入');
    }
    const ds = new DecompressionStream('deflate-raw');
    const stream = new Blob([bytes]).stream().pipeThrough(ds);
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  async function unzip(buf) {
    const dv = dvOf(buf);
    const len = dv.byteLength;
    let eocd = -1;
    for (let i = len - 22; i >= Math.max(0, len - 66000); i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('不是有效的 xlsx 文件（找不到 zip 目录）');
    const count = dv.getUint16(eocd + 10, true);
    let off = dv.getUint32(eocd + 16, true);
    const names = {};
    const dec = new TextDecoder('utf-8');
    for (let i = 0; i < count; i++) {
      if (off + 46 > len || dv.getUint32(off, true) !== 0x02014b50) break;
      const method = dv.getUint16(off + 10, true);
      const csize = dv.getUint32(off + 20, true);
      const nlen = dv.getUint16(off + 28, true);
      const elen = dv.getUint16(off + 30, true);
      const clen = dv.getUint16(off + 32, true);
      const lho = dv.getUint32(off + 42, true);
      const name = dec.decode(new Uint8Array(dv.buffer, dv.byteOffset + off + 46, nlen));
      names[name] = { method: method, csize: csize, lho: lho };
      off += 46 + nlen + elen + clen;
    }
    const files = {};
    for (const name in names) {
      const e = names[name];
      const lh = e.lho;
      if (dv.getUint32(lh, true) !== 0x04034b50) continue;
      const nlen = dv.getUint16(lh + 26, true);
      const elen = dv.getUint16(lh + 28, true);
      const start = lh + 30 + nlen + elen;
      const raw = new Uint8Array(dv.buffer, dv.byteOffset + start, e.csize);
      files[name] = e.method === 0 ? raw : await inflateRaw(raw);
    }
    return files;
  }

  function text(files, name) {
    const b = files[name];
    if (!b) return '';
    return new TextDecoder('utf-8').decode(b);
  }

  function decodeXml(s) {
    return s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'").replace(/&#(\d+);/g, function (m, d) { return String.fromCharCode(+d); })
      .replace(/&amp;/g, '&');
  }

  function colIndex(ref) {
    const m = /^([A-Z]+)/.exec(ref || '');
    if (!m) return 0;
    let n = 0;
    for (let i = 0; i < m[1].length; i++) n = n * 26 + (m[1].charCodeAt(i) - 64);
    return n - 1;
  }

  function parseShared(xml) {
    const out = [];
    const re = /<si\b[\s\S]*?<\/si>/g;
    let m;
    while ((m = re.exec(xml))) {
      let s = '';
      const t = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
      let mm;
      while ((mm = t.exec(m[0]))) s += mm[1];
      out.push(decodeXml(s));
    }
    return out;
  }

  // Excel 日期序列号 -> YYYY-MM-DD
  function serialToDate(n) {
    if (!isFinite(n) || n <= 0) return '';
    const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(n) * 86400000);
    if (isNaN(d.getTime())) return '';
    return d.toISOString().slice(0, 10);
  }

  function sheetToRows(xml, shared) {
    const rows = [];
    const rowRe = /<row\b([^>]*)>([\s\S]*?)<\/row>/g;
    let rm;
    while ((rm = rowRe.exec(xml))) {
      const rAttr = /r="(\d+)"/.exec(rm[1]);
      const rIdx = rAttr ? (+rAttr[1] - 1) : rows.length;
      const cells = [];
      const cRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
      let cm;
      while ((cm = cRe.exec(rm[2]))) {
        const attrs = cm[1] || '';
        const inner = cm[2] || '';
        const refM = /r="([A-Z]+\d+)"/.exec(attrs);
        const ci = colIndex(refM ? refM[1] : 'A');
        const tM = /t="([^"]+)"/.exec(attrs);
        const t = tM ? tM[1] : 'n';
        let val = '';
        if (t === 's') {
          const v = /<v>([\s\S]*?)<\/v>/.exec(inner);
          val = v ? (shared[+v[1]] || '') : '';
        } else if (t === 'inlineStr') {
          const it = /<t\b[^>]*>([\s\S]*?)<\/t>/.exec(inner);
          val = it ? decodeXml(it[1]) : '';
        } else if (t === 'str' || t === 'e') {
          const v = /<v>([\s\S]*?)<\/v>/.exec(inner);
          val = v ? decodeXml(v[1]) : '';
        } else if (t === 'b') {
          const v = /<v>([\s\S]*?)<\/v>/.exec(inner);
          val = v ? (v[1] === '1') : '';
        } else {
          const v = /<v>([\s\S]*?)<\/v>/.exec(inner);
          if (v) { const num = parseFloat(v[1]); val = isNaN(num) ? v[1] : num; }
        }
        cells[ci] = val;
      }
      for (let i = 0; i < cells.length; i++) if (cells[i] === undefined) cells[i] = '';
      rows[rIdx] = cells;
    }
    for (let i = 0; i < rows.length; i++) if (!rows[i]) rows[i] = [];
    return rows;
  }

  async function read(input) {
    const buf = input instanceof ArrayBuffer ? new Uint8Array(input) : input;
    const files = await unzip(buf);
    const shared = parseShared(text(files, 'xl/sharedStrings.xml'));
    const sheetNames = Object.keys(files)
      .filter(function (n) { return /^xl\/worksheets\/sheet\d+\.xml$/.test(n); })
      .sort(function (a, b) {
        const na = +(/(\d+)\.xml$/.exec(a) || [0, 0])[1];
        const nb = +(/(\d+)\.xml$/.exec(b) || [0, 0])[1];
        return na - nb;
      });
    if (!sheetNames.length) throw new Error('xlsx 中没有找到工作表');
    const rows = sheetToRows(text(files, sheetNames[0]), shared);
    // 表头里的日期序列号转日期
    if (rows.length) {
      rows[0] = rows[0].map(function (v) {
        if (typeof v === 'number' && Number.isInteger(v) && v > 20000 && v < 80000) return serialToDate(v);
        return v;
      });
    }
    return rows;
  }

  const api = { read: read, serialToDate: serialToDate };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.XLSX_LITE = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
