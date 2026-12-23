// docx2md.js —— 把 Word (.docx) 无损转换为 Markdown (.md)
//
// 能力：
//   - 标题（pStyle 1–6 → H1–H6）、段落、编号/项目列表、加粗/斜体
//   - Word 原生表格 → Markdown 表格（处理 gridSpan 横向合并 / vMerge 纵向合并）
//   - 图片（word/media/*）→ 提取为独立文件，md 里用 ./assets/ 相对路径引用
//   - 嵌入的 Excel OLE（ProgID 含 Excel、target 为 .xlsx）→ 渲染成 Markdown 表格（不保留 .xlsx 原文件）
//   - 外部超链接 → [文字](链接)
//
// 返回：{ markdown, images:[{filename,buffer,mime}], stats:{headings,tables,embeddedSheets,images,hyperlinks} }
//
// 依赖：jszip（读 zip 容器）+ fast-xml-parser（解析 OOXML / SpreadsheetML）。

'use strict';
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const { XMLParser } = require('fast-xml-parser');
const sharp = require('sharp');

// preserveOrder：按文档顺序保留 <w:p> 与 <w:tbl> 的交错顺序（正文与表格混排时必须）。
// removeNSPrefix：去掉 w:/a:/r:/v:/o: 前缀，元素名与属性名都变简洁（如 w:p → p、r:id → @_id）。
// trimValues:false / parseTagValue:false：保留文本原始空白、数值按字符串处理（避免 "0"/"12.50" 被改写）。
const XML_OPTS = {
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  removeNSPrefix: true,
  preserveOrder: true,
  trimValues: false,
  parseTagValue: false,
  parseAttributeValue: false
};

const MIME = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.bmp': 'image/bmp',
  '.webp': 'image/webp',
  '.svg': 'image/svg+xml'
};

function mimeFor(name) {
  return MIME[path.extname(name).toLowerCase()] || 'application/octet-stream';
}

// 按文件魔数识别真实图片格式（飞书导出常把 JPEG 存成 .png，扩展名不可靠）
function detectImageMime(buf) {
  if (buf.length >= 8 && buf[0] === 0x89 && buf[1] === 0x50 && buf[2] === 0x4e && buf[3] === 0x47) return { ext: '.png', mime: 'image/png' };
  if (buf.length >= 3 && buf[0] === 0xff && buf[1] === 0xd8) return { ext: '.jpg', mime: 'image/jpeg' };
  if (buf.length >= 6 && buf[0] === 0x47 && buf[1] === 0x49 && buf[2] === 0x46) return { ext: '.gif', mime: 'image/gif' };
  if (buf.length >= 2 && buf[0] === 0x42 && buf[1] === 0x4d) return { ext: '.bmp', mime: 'image/bmp' };
  if (buf.length >= 12 && buf.slice(0, 4).toString('latin1') === 'RIFF' && buf.slice(8, 12).toString('latin1') === 'WEBP') return { ext: '.webp', mime: 'image/webp' };
  return null;
}

// ===================== preserveOrder 树的读取辅助 =====================
// 每个元素节点形如 { tagName: [子节点...], (有属性时) ":@": { @_属性: 值 } }；
// 文本节点形如 { "#text": "字符串" }。
function nodeTag(node) {
  const keys = Object.keys(node || {});
  for (const k of keys) if (k !== ':@') return k;
  return null;
}
function nodeVal(node) { return node[nodeTag(node)]; }
function nodeAttrs(node) { return (node && node[':@']) || {}; }
function attr(node, name) { return node ? nodeAttrs(node)[name] : undefined; }
function childrenOf(node) {
  const v = nodeVal(node);
  return Array.isArray(v) ? v : [];
}
function textOf(node) {
  let s = '';
  for (const c of childrenOf(node)) {
    if (nodeTag(c) === '#text') s += nodeVal(c);
  }
  return decodeNumericEntities(s);
}

// fast-xml-parser 只解码命名实体（&amp;/&lt;/&gt;/&quot;/&apos;），不解码数值字符引用
// （&#xA;/&#10;/&#20013; 等），导致 Excel/Word 文本里的换行等以字面量 &#xA; 泄漏到输出。
// 这里手动解码数值字符引用，还原为真实字符（换行 → \n，再由各渲染器转成 <br>）。
function decodeNumericEntities(s) {
  if (s == null || s.indexOf('&#') === -1) return s;
  return String(s).replace(/&#(x[0-9A-Fa-f]+|\d+);/g, (m, n) => {
    const code = (n[0] === 'x' || n[0] === 'X') ? parseInt(n.slice(1), 16) : parseInt(n, 10);
    if (!Number.isFinite(code) || code < 0 || code > 0x10ffff) return m;
    try { return String.fromCodePoint(code); } catch (e) { return m; }
  });
}
function findChild(node, tag) {
  if (!node) return null;
  for (const c of childrenOf(node)) if (nodeTag(c) === tag) return c;
  return null;
}
function findDescendant(node, tag) {
  if (!node) return null;
  if (nodeTag(node) === tag) return node;
  for (const c of childrenOf(node)) {
    const r = findDescendant(c, tag);
    if (r) return r;
  }
  return null;
}
function findAllDescendants(node, tag, out) {
  out = out || [];
  if (nodeTag(node) === tag) out.push(node);
  for (const c of childrenOf(node)) findAllDescendants(c, tag, out);
  return out;
}

// 从 zip 里读字符串（缺失返回 ''）
async function zipString(zip, p) {
  const f = zip.file(p);
  return f ? await f.async('string') : '';
}

// ===================== 关系映射（rId → 目标） =====================
function parseRels(relsXml) {
  const map = {};
  if (!relsXml) return map;
  const tree = new XMLParser(XML_OPTS).parse(relsXml);
  const root = tree.find((n) => nodeTag(n) === 'Relationships');
  if (!root) return map;
  for (const c of childrenOf(root)) {
    if (nodeTag(c) !== 'Relationship') continue;
    const id = attr(c, '@_Id');
    if (id) {
      map[id] = {
        target: attr(c, '@_Target') || '',
        external: attr(c, '@_TargetMode') === 'External',
        type: attr(c, '@_Type') || ''
      };
    }
  }
  return map;
}

// ===================== 编号列表映射（numId → 各级 numFmt） =====================
function parseNumbering(numberingXml) {
  const map = { numToAbstract: {}, abstract: {} };
  if (!numberingXml) return { format: () => 'decimal' };
  const tree = new XMLParser(XML_OPTS).parse(numberingXml);
  const root = tree.find((n) => nodeTag(n) === 'numbering');
  if (!root) return { format: () => 'decimal' };
  for (const c of childrenOf(root)) {
    const t = nodeTag(c);
    if (t === 'abstractNum') {
      const aid = attr(c, '@_abstractNumId');
      const levels = {};
      for (const lvl of childrenOf(c).filter((x) => nodeTag(x) === 'lvl')) {
        // 飞书导出的单级 abstractNum 常省略 w:ilvl（隐式为第 0 级）；缺省按 0 处理，
        // 否则 numFmt 会被存到 undefined 键上，format() 永远查不到、退回 decimal。
        const ilvl = attr(lvl, '@_ilvl') || '0';
        const numFmt = attr(findChild(lvl, 'numFmt'), '@_val');
        levels[ilvl] = numFmt;
      }
      map.abstract[aid] = levels;
    } else if (t === 'num') {
      const nid = attr(c, '@_numId');
      const ref = findChild(c, 'abstractNumId');
      map.numToAbstract[nid] = attr(ref, '@_val');
    }
  }
  return {
    format(numId, ilvl) {
      const aid = map.numToAbstract[numId];
      const lv = aid != null ? map.abstract[aid] : null;
      return (lv && lv[ilvl]) || 'decimal';
    }
  };
}

// ===================== 内联格式渲染 =====================
// Word 高亮色名 → CSS 背景色（<w:highlight w:val="yellow"> 的兼容映射）
const HIGHLIGHT_COLORS = {
  yellow: '#FFFF00', green: '#00FF00', cyan: '#00FFFF', magenta: '#FF00FF',
  blue: '#0000FF', red: '#FF0000', darkBlue: '#000080', darkCyan: '#008080',
  darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000',
  darkYellow: '#808000', darkGray: '#808080', lightGray: '#C0C0C0', black: '#000000', white: '#FFFFFF'
};

// 提取 run 的字体色（w:rPr/w:color）——返回 6 位大写十六进制或 ''
function runColor(rPr) {
  if (!rPr) return '';
  const c = findChild(rPr, 'color');
  if (!c) return '';
  const v = attr(c, '@_val') || '';
  return /^[0-9A-Fa-f]{6}$/.test(v) ? v.toUpperCase() : '';
}

// 提取 run 的文字底纹/高亮——优先 w:shd/@_fill（十六进制），其次 w:highlight 命名色
function runHighlight(rPr) {
  if (!rPr) return '';
  const shd = findChild(rPr, 'shd');
  if (shd) {
    const fill = attr(shd, '@_fill') || '';
    if (/^[0-9A-Fa-f]{6}$/.test(fill)) return fill.toUpperCase();
  }
  const hl = findChild(rPr, 'highlight');
  if (hl) {
    const v = attr(hl, '@_val') || '';
    const c = HIGHLIGHT_COLORS[v];
    if (c) return c.replace('#', '');
  }
  return '';
}

function wrap(s, bold, italic, color, highlight) {
  const hasColor = !!color;
  const hasHighlight = !!highlight;
  if (!bold && !italic && !hasColor && !hasHighlight) return s;
  // 用内联 HTML（<strong>/<em>/<span>）而非 Markdown 的 **/*：中文文本里加粗若以标点结尾、
  // 后接汉字（如 `**标签：**正文`），CommonMark 左右侧翼规则会判定结束标记无法闭合，
  // 把 ** 泄漏成字面字符；HTML 标签不受此规则影响，且 marked 会原样透传。
  // 内容先做 HTML 转义，避免 Word 文本里的 < > & 被误当成标签或实体。
  const lead = (s.match(/^\s*/) || [''])[0];
  const trail = (s.match(/\s*$/) || [''])[0];
  const core = s.slice(lead.length, s.length - trail.length);
  if (!core) return s;
  const esc = escapeHtml(core);
  let out = esc;
  if (italic && bold) out = '<strong><em>' + out + '</em></strong>';
  else if (bold) out = '<strong>' + out + '</strong>';
  else if (italic) out = '<em>' + out + '</em>';
  if (hasColor || hasHighlight) {
    const styles = [];
    if (hasColor) styles.push('color:#' + color);
    if (hasHighlight) styles.push('background-color:#' + highlight);
    out = '<span style="' + styles.join(';') + '">' + out + '</span>';
  }
  return lead + out + trail;
}
function hasOn(rPr, tag) {
  if (!rPr) return false;
  const el = findChild(rPr, tag);
  if (!el) return false;
  const v = attr(el, '@_val');
  return !(v === 'false' || v === '0' || v === 'off');
}

// rel target（相对 word/）→ zip 内真实路径（posix 分隔）
function resolveZipPath(target) {
  const t = String(target || '').replace(/^\/+/, '');
  return path.posix.normalize(path.posix.join('word', t));
}

// 图片最长边像素上限：超过则用 sharp 等比缩小，避免超大 base64 造成内存/体积膨胀（合并导出 OOM）。
// 取 1920：图片统一转 WebP 无损后体积已明显减小，进一步降到 1920 兼顾体积与清晰度。
const IMAGE_MAX_DIM = 1920;

// 快速读取图片像素尺寸（仅解析文件头，不加载 sharp），用于判断是否需要降采样
function readImageDimensions(buf) {
  try {
    if (!buf || buf.length < 24) return null;
    if (buf[0] === 0x89 && buf[1] === 0x50 && buf[2] === 0x4E && buf[3] === 0x47) {
      return { width: buf.readUInt32BE(16), height: buf.readUInt32BE(20) }; // PNG
    }
    if (buf[0] === 0x47 && buf[1] === 0x49 && buf[2] === 0x46 && buf[3] === 0x38) {
      return { width: buf.readUInt16LE(6), height: buf.readUInt16LE(8) }; // GIF
    }
    if (buf[0] === 0xFF && buf[1] === 0xD8) {
      // JPEG：扫描 SOF 标记取尺寸
      let i = 2;
      while (i < buf.length - 9) {
        if (buf[i] !== 0xFF) { i++; continue; }
        const m = buf[i + 1];
        if ((m >= 0xC0 && m <= 0xCF) && m !== 0xC4 && m !== 0xC8 && m !== 0xCC) {
          return { height: buf.readUInt16BE(i + 5), width: buf.readUInt16BE(i + 7) };
        }
        i += 2 + buf.readUInt16BE(i + 2);
      }
      return null;
    }
    return null;
  } catch (e) {
    return null;
  }
}

// 用 sharp 处理图片：统一转 WebP 无损（体积更小、零失真）；最长边 > IMAGE_MAX_DIM 时先等比缩小防内存溢出；失败返回原 buffer
async function downscaleImageBuffer(buf) {
  const dims = readImageDimensions(buf);
  try {
    const img = sharp(buf);
    if (dims && dims.width && dims.height && Math.max(dims.width, dims.height) > IMAGE_MAX_DIM) {
      img.resize({ width: IMAGE_MAX_DIM, height: IMAGE_MAX_DIM, fit: 'inside', withoutEnlargement: true });
    }
    // 仅对文字/图表类图片轻锐化（熵高=照片/渐变丰富，锐化会显噪点，跳过）
    let isPhoto = false;
    try {
      const s = await sharp(buf).stats();
      isPhoto = (s.entropy != null && s.entropy >= 6.5);
    } catch (e) {}
    if (!isPhoto) {
      img.sharpen();
    }
    return { buffer: await img.webp({ lossless: true }).toBuffer(), mime: 'image/webp' };
  } catch (e) {
    return { buffer: buf, mime: '' };
  }
}

// 处理一张图片：MIME 检测 + 扩展名修正 + 大图降采样 → { outName, buffer, mime }
async function processImageBuffer(buf, filename) {
  const scaled = await downscaleImageBuffer(buf);
  const outBuf = scaled.buffer;
  let mime = scaled.mime;
  let outName = filename;
  if (mime) {
    const ext = mime === 'image/jpeg' ? '.jpg' : (mime === 'image/webp' ? '.webp' : '.png');
    outName = path.posix.basename(filename, path.posix.extname(filename)) + ext;
  } else {
    // 飞书导出常把 JPEG 存成 .png：按魔数修正扩展名与 MIME，避免内联/落盘格式错误
    const det = detectImageMime(outBuf);
    const origMime = mimeFor(filename);
    mime = (det && det.mime) || origMime;
    if (det && det.mime !== origMime) {
      outName = path.posix.basename(filename, path.posix.extname(filename)) + det.ext;
    }
  }
  return { outName, buffer: outBuf, mime };
}

// 预扫描 word/media/* 并并行降采样（限并发 4），填充缓存；遍历时 ensureImage 直接命中，避免顺序降采样拖慢大文档
async function preloadImages(zip, ctx) {
  const mediaPaths = Object.keys(zip.files).filter(p => /^word\/media\//.test(p));
  if (!mediaPaths.length) return;
  const LIMIT = 4;
  let idx = 0;
  const workers = Array.from({ length: Math.min(LIMIT, mediaPaths.length) }, async () => {
    while (idx < mediaPaths.length) {
      const p = mediaPaths[idx++];
      const filename = path.posix.basename(p);
      if (ctx.mediaByName.has(filename)) continue;
      let buf;
      try { buf = await zip.files[p].async('nodebuffer'); } catch (e) { continue; }
      const r = await processImageBuffer(buf, filename);
      if (!ctx.images.has(r.outName)) ctx.images.set(r.outName, { buffer: r.buffer, mime: r.mime });
      ctx.mediaByName.set(filename, r.outName);
    }
  });
  await Promise.all(workers);
}

async function ensureImage(target, filename, ctx) {
  // 预扫描命中：记录引用顺序并返回修正后的名字
  if (ctx.mediaByName.has(filename)) {
    const outName = ctx.mediaByName.get(filename);
    if (!ctx.referenced.has(outName)) {
      ctx.referenced.add(outName);
      ctx.imageOrder.push(outName);
      ctx.stats.images++;
    }
    return outName;
  }
  // 回退（非 word/media 下的图片）：按原逻辑读 + 处理
  const zipPath = resolveZipPath(target);
  const f = ctx.zip.file(zipPath);
  if (!f) return filename;
  let buf;
  try { buf = await f.async('nodebuffer'); } catch (e) { return filename; }
  const r = await processImageBuffer(buf, filename);
  if (ctx.images.has(r.outName)) return r.outName;
  ctx.images.set(r.outName, { buffer: r.buffer, mime: r.mime });
  ctx.imageOrder.push(r.outName);
  ctx.stats.images++;
  return r.outName;
}

// ===================== HTML 输出辅助（Word→HTML 无损表格用） =====================
function escapeHtml(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

// 提取已渲染 HTML 片段的纯文本（用于表头识别与字段筛选值）
function htmlToText(html) {
  return String(html == null ? '' : html)
    .replace(/<br\s*\/?>/gi, ' ')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/\s+/g, ' ')
    .trim();
}

// ARGB（如 FFFFF5EB）→ CSS 颜色（#FFF5EB）；6 位 RGB 原样；无效返回 ''
function argbToCss(rgb) {
  if (!rgb) return '';
  let s = String(rgb).replace(/^#/, '');
  if (s.length === 8) s = s.slice(2); // 去掉 ARGB 的 alpha（FF=不透明）
  if (!/^[0-9A-Fa-f]{6}$/.test(s)) return '';
  return '#' + s.toUpperCase();
}

// Word 单元格底纹（tcPr/shd）→ 背景色；nil（无底纹）或缺少填充色返回 ''。
// 注意：w:val="clear" 表示「纯色底纹」，背景色即 w:fill；只有 w:val="nil" 才是无底纹。
function cellFillColor(tcPr) {
  if (!tcPr) return '';
  const shd = findChild(tcPr, 'shd');
  if (!shd) return '';
  const val = attr(shd, '@_val') || '';
  if (val === 'nil') return '';
  const fill = attr(shd, '@_fill');
  if (!fill || fill === 'auto') return '';
  return argbToCss(fill);
}

// Word 表格边框色（tblPr/tblBorders/top 的 @_color）→ CSS 颜色；无边框或非纯色返回 ''
function tblBorderColor(tblNode) {
  const tblPr = findChild(tblNode, 'tblPr');
  if (!tblPr) return '';
  const borders = findChild(tblPr, 'tblBorders');
  if (!borders) return '';
  const top = findChild(borders, 'top');
  if (!top) return '';
  const color = attr(top, '@_color') || '';
  return /^[0-9A-Fa-f]{6}$/.test(color) ? '#' + color.toUpperCase() : '';
}

// 生成 <td> 的 style：始终给背景色（未着色用白色），以盖掉预览 CSS 的斑马纹，忠实还原原表
function tdStyle(fill, font, fmt) {
  const parts = [];
  parts.push(`background-color:${fill || '#ffffff'}`);
  if (font) parts.push(`color:${font}`);
  if (fmt && fmt.bold) parts.push('font-weight:bold');
  if (fmt && fmt.italic) parts.push('font-style:italic');
  if (fmt && fmt.underline) parts.push('text-decoration:underline');
  if (fmt && fmt.fontSize) parts.push(`font-size:${fmt.fontSize}pt`);
  const alignMap = { left: 'left', center: 'center', right: 'right', justify: 'justify' };
  if (fmt && fmt.alignH && alignMap[fmt.alignH]) parts.push(`text-align:${alignMap[fmt.alignH]}`);
  const vAlignMap = { top: 'top', center: 'middle', bottom: 'bottom' };
  if (fmt && fmt.alignV && vAlignMap[fmt.alignV]) parts.push(`vertical-align:${vAlignMap[fmt.alignV]}`);
  parts.push('overflow-wrap:break-word;word-break:break-all');
  return parts.join(';');
}

async function renderImageByRid(rId, ctx) {
  const rel = ctx.rels[rId];
  if (!rel || !rel.target) return '';
  const filename = path.posix.basename(rel.target);
  const outName = await ensureImage(rel.target, filename, ctx);
  return `![](./assets/${outName})`;
}

async function renderDrawing(dNode, ctx) {
  const blip = findDescendant(dNode, 'blip');
  if (!blip) return '';
  const rId = attr(blip, '@_embed');
  if (!rId) return '';
  return await renderImageByRid(rId, ctx);
}

async function renderPict(pNode, ctx) {
  const img = findDescendant(pNode, 'imagedata');
  if (img) {
    const rId = attr(img, '@_id');
    if (rId) return await renderImageByRid(rId, ctx);
  }
  return '';
}

async function renderObject(oNode, ctx) {
  const ole = findDescendant(oNode, 'OLEObject');
  if (!ole) return '';
  const rId = attr(ole, '@_id');
  const progId = attr(ole, '@_ProgID') || '';
  const rel = ctx.rels[rId];
  if (!rel || !rel.target) return '';
  // 嵌入 Excel：渲染成 Markdown 表格（不保留 .xlsx）
  if (/excel/i.test(progId) && /\.xlsx$/i.test(rel.target)) {
    const label = path.posix.basename(rel.target, '.xlsx').replace(/^Microsoft_Excel_/, '');
    const zipPath = resolveZipPath(rel.target);
    const f = ctx.zip.file(zipPath);
    if (f) {
      const buf = await f.async('nodebuffer');
      const table = await renderXlsx(buf, label);
      if (table) {
        ctx.stats.embeddedSheets++;
        return table;
      }
    }
  }
  // 非 Excel 的 OLE：回退为预览图
  const img = findDescendant(oNode, 'imagedata');
  if (img) {
    const irId = attr(img, '@_id');
    if (irId) return await renderImageByRid(irId, ctx);
  }
  return '';
}

// 提取一个 run 的纯文本、内嵌对象与加粗/斜体格式（供合并相邻同格式 run 使用）
async function runParts(rNode, ctx) {
  const rPr = findChild(rNode, 'rPr');
  const bold = hasOn(rPr, 'b');
  const italic = hasOn(rPr, 'i');
  const color = runColor(rPr);
  const highlight = runHighlight(rPr);
  const kids = childrenOf(rNode).filter((c) => nodeTag(c) !== 'rPr');
  let text = '';
  let extra = '';
  for (const k of kids) {
    const t = nodeTag(k);
    if (t === 't') text += textOf(k);
    else if (t === 'br' || t === 'cr') text += '\n';
    else if (t === 'tab') text += ' ';
    else if (t === 'noBreakHyphen') text += '-';
    else if (t === 'drawing') extra += await renderDrawing(k, ctx);
    else if (t === 'object') extra += await renderObject(k, ctx);
    else if (t === 'pict') extra += await renderPict(k, ctx);
    // instrText / fldChar / delText / sym 等忽略
  }
  return { text, extra, bold, italic, color, highlight };
}

async function renderInlines(children, ctx) {
  let out = '';
  // 相邻、加粗/斜体格式完全相同的纯文本 run 先合并再包裹，避免出现
  // `**a****b**` 这类让 marked 误解析、把 `**` 泄漏成字面字符的序列
  let buf = '';
  let bufBold = false;
  let bufItalic = false;
  let bufColor = '';
  let bufHighlight = '';
  const flush = () => {
    if (buf) {
      out += wrap(buf, bufBold, bufItalic, bufColor, bufHighlight);
      buf = '';
      bufBold = false;
      bufItalic = false;
      bufColor = '';
      bufHighlight = '';
    }
  };
  for (const c of children) {
    const t = nodeTag(c);
    if (t === '#text') {
      flush();
      out += nodeVal(c);
    } else if (t === 'r') {
      const { text, extra, bold, italic, color, highlight } = await runParts(c, ctx);
      if (extra) {
        // 含图片/对象等非文本内容：不参与合并，先 flush 再单独输出
        flush();
        if (text) out += wrap(text, bold, italic, color, highlight);
        if (text && extra) out += ' ';
        out += extra;
      } else if (text === '') {
        // 空 run：忽略
      } else if (buf !== '' && (bold !== bufBold || italic !== bufItalic || color !== bufColor || highlight !== bufHighlight)) {
        flush();
        buf = text;
        bufBold = bold;
        bufItalic = italic;
        bufColor = color;
        bufHighlight = highlight;
      } else {
        buf += text;
        bufBold = bold;
        bufItalic = italic;
        bufColor = color;
        bufHighlight = highlight;
      }
    } else if (t === 'hyperlink') {
      flush();
      out += await renderHyperlink(c, ctx);
    } else if (t === 'sdt') {
      const sc = findChild(c, 'sdtContent');
      if (sc) { flush(); out += await renderInlines(childrenOf(sc), ctx); }
    } else if (t === 'smartTag') {
      flush();
      out += await renderInlines(childrenOf(c), ctx);
    }
    // bookmarkStart/End、proofErr、commentRange* 等忽略
  }
  flush();
  return out;
}

async function renderHyperlink(hNode, ctx) {
  const rId = attr(hNode, '@_id');
  const rel = rId ? ctx.rels[rId] : null;
  const url = rel ? rel.target : '';
  const text = await renderInlines(childrenOf(hNode), ctx);
  if (!text) return '';
  ctx.stats.hyperlinks++;
  if (url) return `[${text}](${url})`;
  return text;
}

// ===================== HTML 内联渲染（表格单元格 / 嵌入对象用） =====================
async function renderHtmlImageByRid(rId, ctx) {
  const rel = ctx.rels[rId];
  if (!rel || !rel.target) return '';
  const filename = path.posix.basename(rel.target);
  const outName = await ensureImage(rel.target, filename, ctx);
  return `<img src="./assets/${outName}" alt="">`;
}

async function renderHtmlDrawing(dNode, ctx) {
  const blip = findDescendant(dNode, 'blip');
  if (!blip) return '';
  const rId = attr(blip, '@_embed');
  if (!rId) return '';
  return await renderHtmlImageByRid(rId, ctx);
}

async function renderHtmlPict(pNode, ctx) {
  const img = findDescendant(pNode, 'imagedata');
  if (img) {
    const rId = attr(img, '@_id');
    if (rId) return await renderHtmlImageByRid(rId, ctx);
  }
  return '';
}

async function renderHtmlObject(oNode, ctx) {
  const ole = findDescendant(oNode, 'OLEObject');
  if (!ole) return '';
  const rId = attr(ole, '@_id');
  const progId = attr(ole, '@_ProgID') || '';
  const rel = ctx.rels[rId];
  if (!rel || !rel.target) return '';
  // 嵌入 Excel：渲染成带颜色/合并的 HTML 表格（支持 .xlsx 与 WPS 编辑保存后的 .bin OLE 复合文件）
  if (/excel|wps|ket|spreadsheet/i.test(progId) || /\.(xlsx|xls|bin)$/i.test(rel.target)) {
    const zipPath = resolveZipPath(rel.target);
    const f = ctx.zip.file(zipPath);
    if (f) {
      const buf = await f.async('nodebuffer');
      let xlsxBuf = buf;
      // OLE 复合文件（CFB，magic D0 CF 11 E0）→ 从 package 流解出真正的 xlsx
      if (buf && buf.length >= 8 && buf[0] === 0xD0 && buf[1] === 0xCF && buf[2] === 0x11 && buf[3] === 0xE0) {
        try {
          const CFB = cfbLib();
          const cfb = CFB.read(buf, { type: 'buffer' });
          const pkg = (cfb.FileIndex || []).find((e) => /package/i.test(e.name || ''));
          if (pkg && pkg.content && pkg.content.length > 4) xlsxBuf = pkg.content;
          else xlsxBuf = null;
        } catch (e) { xlsxBuf = null; }
      }
      if (xlsxBuf) {
        const label = path.posix.basename(rel.target).replace(/\.[^.]+$/, '');
        const table = await renderXlsxHtml(xlsxBuf, label, ctx.filterable);
        if (table) {
          ctx.stats.embeddedSheets++;
          return table;
        }
      }
    }
  }
  // 非 Excel 或解析失败的 OLE：回退为预览图
  const img = findDescendant(oNode, 'imagedata');
  if (img) {
    const irId = attr(img, '@_id');
    if (irId) return await renderHtmlImageByRid(irId, ctx);
  }
  return '';
}

async function renderHtmlRun(rNode, ctx) {
  const rPr = findChild(rNode, 'rPr');
  const bold = hasOn(rPr, 'b');
  const italic = hasOn(rPr, 'i');
  const underline = hasOn(rPr, 'u');
  const strike = hasOn(rPr, 'strike');
  const color = runColor(rPr);
  const highlight = runHighlight(rPr);
  const kids = childrenOf(rNode).filter((c) => nodeTag(c) !== 'rPr');
  let text = '';
  let extra = '';
  for (const k of kids) {
    const t = nodeTag(k);
    if (t === 't') text += textOf(k);
    else if (t === 'br' || t === 'cr') text += '\n';
    else if (t === 'tab') text += ' ';
    else if (t === 'noBreakHyphen') text += '-';
    else if (t === 'drawing') extra += await renderHtmlDrawing(k, ctx);
    else if (t === 'object') extra += await renderHtmlObject(k, ctx);
    else if (t === 'pict') extra += await renderHtmlPict(k, ctx);
  }
  let s = escapeHtml(text).replace(/\n/g, '<br>');
  if (underline) s = `<u>${s}</u>`;
  if (strike) s = `<s>${s}</s>`;
  if (italic) s = `<em>${s}</em>`;
  if (bold) s = `<strong>${s}</strong>`;
  if (color || highlight) {
    const styles = [];
    if (color) styles.push('color:#' + color);
    if (highlight) styles.push('background-color:#' + highlight);
    s = `<span style="${styles.join(';')}">${s}</span>`;
  }
  if (extra) s += (s ? ' ' : '') + extra;
  return s;
}

async function renderHtmlHyperlink(hNode, ctx) {
  const rId = attr(hNode, '@_id');
  const rel = rId ? ctx.rels[rId] : null;
  const url = rel ? rel.target : '';
  const text = await renderHtmlInlines(childrenOf(hNode), ctx);
  if (!text) return '';
  ctx.stats.hyperlinks++;
  if (url) return `<a href="${escapeHtml(url)}">${text}</a>`;
  return text;
}

async function renderHtmlInlines(children, ctx) {
  let out = '';
  for (const c of children) {
    const t = nodeTag(c);
    if (t === '#text') out += escapeHtml(nodeVal(c));
    else if (t === 'r') out += await renderHtmlRun(c, ctx);
    else if (t === 'hyperlink') out += await renderHtmlHyperlink(c, ctx);
    else if (t === 'sdt') {
      const sc = findChild(c, 'sdtContent');
      if (sc) out += await renderHtmlInlines(childrenOf(sc), ctx);
    } else if (t === 'smartTag') out += await renderHtmlInlines(childrenOf(c), ctx);
  }
  return out;
}

// ===================== 段落 / 标题 / 列表 =====================
// 判断段落是否「仅含嵌入 Excel OLE 对象、无任何文本/图片/其他对象」
function isPureExcelParagraph(kids) {
  let excelCount = 0;
  let ok = true;
  const scan = (nodes) => {
    for (const n of nodes) {
      const t = nodeTag(n);
      if (t === '#text') { if (String(nodeVal(n)).trim()) ok = false; }
      else if (t === 'r') {
        for (const k of childrenOf(n).filter((x) => nodeTag(x) !== 'rPr')) {
          const kt = nodeTag(k);
          if (kt === 't') { if (textOf(k).trim()) ok = false; }
          else if (kt === 'object') {
            const ole = findDescendant(k, 'OLEObject');
            const progId = ole ? (attr(ole, '@_ProgID') || '') : '';
            if (/excel/i.test(progId)) excelCount++;
            else ok = false;
          } else if (kt === 'drawing' || kt === 'pict') ok = false;
        }
      } else if (t === 'hyperlink' || t === 'smartTag') scan(childrenOf(n));
      else if (t === 'sdt') {
        const sc = findChild(n, 'sdtContent');
        if (sc) scan(childrenOf(sc));
      }
    }
  };
  scan(kids);
  return ok && excelCount > 0;
}

// 「文本树」示意：用 ├ └ │ ┌ ┐ 等盒线字符画的多行树状/结构图。
// 这类内容在 Markdown 里，行间换行会被 marked 折叠成空格、行首缩进空格也会被 HTML 折叠，
// 竖线与对齐随之被破坏；识别后应整体放进代码块，用等宽字体 + white-space:pre 原样保留。
function isTextTree(text) {
  return text.includes('\n') && /[─-╿]/.test(text);
}

async function renderParagraph(pNode, ctx) {
  const pPr = findChild(pNode, 'pPr');
  const kids = childrenOf(pNode).filter((c) => nodeTag(c) !== 'pPr');

  // （Word→HTML）段落仅含嵌入 Excel 对象时，直接输出带颜色/合并的 HTML 表格
  if (ctx.htmlTables && isPureExcelParagraph(kids)) {
    const parts = [];
    for (const c of kids) {
      if (nodeTag(c) !== 'r') continue;
      for (const k of childrenOf(c).filter((x) => nodeTag(x) !== 'rPr')) {
        if (nodeTag(k) === 'object') {
          const html = await renderHtmlObject(k, ctx);
          if (html) parts.push(html);
        }
      }
    }
    if (parts.length) return parts.join('\n');
  }

  // 标题：优先按「大纲级别 outlineLvl」（标准 Word/WPS 标记标题的方式）；飞书导出用段落样式 1–6
  if (pPr) {
    let lvl = 0;
    // 大纲级别：0→H1 … 8→H9（封顶 H6）；9=正文、不参与大纲
    const outline = findChild(pPr, 'outlineLvl');
    if (outline) {
      const o = parseInt(attr(outline, '@_val') || '0', 10);
      if (o >= 0 && o <= 8) lvl = Math.min(o + 1, 6);
    }
    // 段落样式：飞书 1~6；Word/WPS 的 Heading1~Heading9 / 标题1~标题9 / a1~a9
    if (!lvl) {
      const pStyle = findChild(pPr, 'pStyle');
      if (pStyle) {
        const v = String(attr(pStyle, '@_val') || '');
        if (/^[1-9]$/.test(v)) lvl = Math.min(parseInt(v, 10), 6);
        else {
          const m = v.match(/^heading\s*([1-9])$/i) || v.match(/^标题\s*([1-9])$/) || v.match(/^a([1-9])$/);
          if (m) lvl = Math.min(parseInt(m[1], 10), 6);
        }
      }
    }
    if (lvl) {
      const text = (await renderInlines(kids, ctx)).trim();
      if (!text) return '';
      ctx.stats.headings++;
      return '#'.repeat(lvl) + ' ' + text;
    }
  }

  // 编号 / 项目列表
  if (pPr && findChild(pPr, 'numPr')) {
    const numPr = findChild(pPr, 'numPr');
    const ilvl = parseInt(attr(findChild(numPr, 'ilvl'), '@_val') || '0', 10);
    const numId = attr(findChild(numPr, 'numId'), '@_val');
    const fmt = ctx.numbering.format(numId, ilvl);
    const text = (await renderInlines(kids, ctx)).trim();
    if (!text) return '';
    const indent = '  '.repeat(ilvl);
    if (fmt === 'bullet') return indent + '- ' + text;
    const key = numId + ':' + ilvl;
    ctx.counters[key] = (ctx.counters[key] || 0) + 1;
    return indent + ctx.counters[key] + '. ' + text;
  }

  // 普通段落
  const text = (await renderInlines(kids, ctx)).trim();
  if (!text) return '';
  // 嵌入 Excel 的旧提示语「点击图片可查看完整电子表格」已无意义（Excel 已渲染为表格而非预览图），跳过
  if (text.replace(/<[^>]+>/g, '').trim() === '点击图片可查看完整电子表格') return '';
  // 文本树（├ └ │ 画的多行树状图）：放进代码块，避免换行/缩进被折叠破坏结构
  if (isTextTree(text)) return '```text\n' + text + '\n```';
  return text;
}

// ===================== 表格渲染 =====================
function escapeCell(s) {
  return String(s || '')
    .replace(/\\/g, '\\\\')
    .replace(/\|/g, '\\|')
    .replace(/\r?\n/g, '<br>');
}

// 嵌套表格（表格单元格里再套表格）：Markdown pipe 表格无法真正嵌套，
// 按「行间 <br>、列间 |」扁平化，外层 escapeCell 会把 | 转义，内容完整保留。
async function renderNestedTable(tblNode, ctx) {
  ctx.stats.tables++;
  const trs = childrenOf(tblNode).filter((c) => nodeTag(c) === 'tr');
  const rows = [];
  for (const tr of trs) {
    const cells = [];
    for (const tc of childrenOf(tr).filter((x) => nodeTag(x) === 'tc')) {
      cells.push(await renderCellText(tc, ctx));
    }
    rows.push(cells.join(' | '));
  }
  return rows.join('<br>');
}

async function renderCellText(tc, ctx) {
  const parts = [];
  for (const c of childrenOf(tc)) {
    const t = nodeTag(c);
    if (t === 'p') {
      const pPr = findChild(c, 'pPr');
      const kids = childrenOf(c).filter((x) => nodeTag(x) !== 'pPr');
      const txt = (await renderInlines(kids, ctx)).trim();
      if (txt) parts.push(txt);
    } else if (t === 'tbl') {
      const nested = await renderNestedTable(c, ctx);
      if (nested) parts.push(nested);
    }
  }
  return parts.join('<br>');
}

// 单格表格（1 行 1 单元格）判断：飞书把「同步块」导出成这种包裹结构
function isSingleCellTable(tblNode) {
  const trs = childrenOf(tblNode).filter((c) => nodeTag(c) === 'tr');
  if (trs.length !== 1) return false;
  return childrenOf(trs[0]).filter((c) => nodeTag(c) === 'tc').length === 1;
}
function singleCellOf(tblNode) {
  const tr = findChild(tblNode, 'tr');
  return tr ? findChild(tr, 'tc') : null;
}

async function renderTable(tblNode, ctx) {
  const trs = childrenOf(tblNode).filter((c) => nodeTag(c) === 'tr');
  const grid = [];
  let ncols = 0;
  for (const tr of trs) {
    const row = [];
    let c = 0;
    for (const tc of childrenOf(tr).filter((x) => nodeTag(x) === 'tc')) {
      const tcPr = findChild(tc, 'tcPr');
      const span = parseInt(attr(tcPr ? findChild(tcPr, 'gridSpan') : null, '@_val') || '1', 10);
      const vm = tcPr ? findChild(tcPr, 'vMerge') : null;
      const vmVal = vm ? attr(vm, '@_val') || 'continue' : null;
      const text = await renderCellText(tc, ctx);
      for (let k = 0; k < span; k++) {
        if (k === 0 && vmVal !== 'continue') row[c + k] = text;
        else if (row[c + k] === undefined) row[c + k] = '';
      }
      c += span;
    }
    grid.push(row);
    if (c > ncols) ncols = c;
  }
  for (const row of grid) {
    for (let i = 0; i < ncols; i++) if (row[i] === undefined) row[i] = '';
    row.length = ncols;
  }
  if (!grid.length) return '';

  const lines = [];
  lines.push('| ' + grid[0].map(escapeCell).join(' | ') + ' |');
  lines.push('| ' + grid[0].map(() => '---').join(' | ') + ' |');
  for (let i = 1; i < grid.length; i++) {
    lines.push('| ' + grid[i].map(escapeCell).join(' | ') + ' |');
  }
  return lines.join('\n');
}

// ===================== 嵌入 Excel → Markdown 表格 =====================
function parseCellRef(ref) {
  const m = /^([A-Z]+)(\d+)$/.exec(ref || '');
  if (!m) return { r: 0, col: 0 };
  let col = 0;
  for (const ch of m[1]) col = col * 26 + (ch.charCodeAt(0) - 64);
  return { r: parseInt(m[2], 10), col };
}
function parseMergeRef(ref) {
  const m = /^([A-Z]+\d+):([A-Z]+\d+)$/.exec(ref || '');
  if (!m) return null;
  const a = parseCellRef(m[1]);
  const b = parseCellRef(m[2]);
  return { r1: a.r, c1: a.col, r2: b.r, c2: b.col };
}

// 富文本单元格 → HTML：同一单元格内可分段着色/加粗（WPS 编辑保存后常见）
function richTextToHtml(siOrIs, theme) {
  const parts = [];
  for (const c of childrenOf(siOrIs)) {
    const t = nodeTag(c);
    if (t === 't') {
      parts.push(escapeHtml(textOf(c)).replace(/\n/g, '<br>'));
    } else if (t === 'r') {
      const rPr = findChild(c, 'rPr');
      const bold = hasOn(rPr, 'b');
      const italic = hasOn(rPr, 'i');
      const underline = hasOn(rPr, 'u');
      const color = resolveColorEl(findChild(rPr, 'color'), theme);
      const tt = findChild(c, 't');
      let s = tt ? escapeHtml(textOf(tt)).replace(/\n/g, '<br>') : '';
      if (bold) s = '<strong>' + s + '</strong>';
      if (italic) s = '<em>' + s + '</em>';
      if (underline) s = '<u>' + s + '</u>';
      if (color) s = '<span style="color:' + color + '">' + s + '</span>';
      parts.push(s);
    }
  }
  return parts.join('');
}

// 解析 sharedStrings：返回 [{ text, html }]；富文本（分段着色/加粗）额外产出 html
function parseSharedStrings(xml, theme) {
  const out = [];
  if (!xml) return out;
  const tree = new XMLParser(XML_OPTS).parse(xml);
  const root = tree.find((n) => nodeTag(n) === 'sst');
  if (!root) return out;
  for (const si of childrenOf(root).filter((c) => nodeTag(c) === 'si')) {
    let text = '';
    for (const t of findAllDescendants(si, 't')) text += textOf(t);
    const hasRich = childrenOf(si).some((c) => nodeTag(c) === 'r' && findChild(c, 'rPr'));
    out.push({ text, html: hasRich ? richTextToHtml(si, theme) : '' });
  }
  return out;
}

function pickSheet(zip) {
  if (zip.file('xl/worksheets/sheet1.xml')) return 'xl/worksheets/sheet1.xml';
  const names = Object.keys(zip.files)
    .filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n))
    .sort();
  return names[0] || 'xl/worksheets/sheet1.xml';
}

function parseSheet(xml, shared) {
  const tree = new XMLParser(XML_OPTS).parse(xml);
  const root = tree.find((n) => nodeTag(n) === 'worksheet');
  if (!root) return [];
  const grid = {}; // "r,c" → 文本
  let maxR = 0;
  let maxC = 0;
  const sheetData = findChild(root, 'sheetData');
  if (sheetData) {
    for (const row of childrenOf(sheetData).filter((c) => nodeTag(c) === 'row')) {
      const rIdx = parseInt(attr(row, '@_r') || '0', 10);
      for (const c of childrenOf(row).filter((x) => nodeTag(x) === 'c')) {
        const { r, col } = parseCellRef(attr(c, '@_r') || '');
        if (r <= 0 || col <= 0) continue;
        const t = attr(c, '@_t');
        let val = '';
        if (t === 's') {
          const v = findChild(c, 'v');
          const idx = v ? parseInt(textOf(v), 10) : -1;
          val = idx >= 0 && shared[idx] != null ? (shared[idx].text != null ? shared[idx].text : shared[idx]) : '';
        } else if (t === 'inlineStr') {
          const is = findChild(c, 'is');
          if (is) {
            let s = '';
            for (const tt of findAllDescendants(is, 't')) s += textOf(tt);
            val = s;
          }
        } else {
          const v = findChild(c, 'v');
          val = v ? textOf(v) : '';
        }
        grid[r + ',' + col] = val;
        if (r > maxR) maxR = r;
        if (col > maxC) maxC = col;
      }
    }
  }

  const merges = [];
  const mergeCells = findChild(root, 'mergeCells');
  if (mergeCells) {
    for (const mc of childrenOf(mergeCells).filter((c) => nodeTag(c) === 'mergeCell')) {
      const m = parseMergeRef(attr(mc, '@_ref') || '');
      if (m) {
        merges.push(m);
        if (m.r2 > maxR) maxR = m.r2;
        if (m.c2 > maxC) maxC = m.c2;
      }
    }
  }

  if (maxR <= 0 || maxC <= 0) return [];
  const rows = [];
  for (let r = 1; r <= maxR; r++) {
    const row = [];
    for (let c = 1; c <= maxC; c++) row.push(grid[r + ',' + c] || '');
    rows.push(row);
  }
  // 合并区只保留左上角，其余留空（pipe 表格不支持 colspan/rowspan，留空是标准做法）
  for (const m of merges) {
    for (let r = m.r1; r <= m.r2; r++) {
      for (let c = m.c1; c <= m.c2; c++) {
        if (r === m.r1 && c === m.c1) continue;
        rows[r - 1][c - 1] = '';
      }
    }
  }
  return trimGrid(rows);
}

function trimGrid(rows) {
  if (!rows.length) return rows;
  const H = rows.length;
  const W = rows[0].length;
  const rowEmpty = (i) => rows[i].every((v) => v === '');
  const colEmpty = (j) => rows.every((r) => r[j] === '');
  let r1 = 0;
  let r2 = H - 1;
  let c1 = 0;
  let c2 = W - 1;
  while (r1 <= r2 && rowEmpty(r1)) r1++;
  while (r2 >= r1 && rowEmpty(r2)) r2--;
  while (c1 <= c2 && colEmpty(c1)) c1++;
  while (c2 >= c1 && colEmpty(c2)) c2--;
  if (r1 > r2 || c1 > c2) return [];
  return rows.slice(r1, r2 + 1).map((r) => r.slice(c1, c2 + 1));
}

function gridToMarkdown(rows) {
  const lines = [];
  lines.push('| ' + rows[0].map(escapeCell).join(' | ') + ' |');
  lines.push('| ' + rows[0].map(() => '---').join(' | ') + ' |');
  for (let i = 1; i < rows.length; i++) {
    lines.push('| ' + rows[i].map(escapeCell).join(' | ') + ' |');
  }
  return lines.join('\n');
}

async function renderXlsx(buf, label) {
  const zip = await JSZip.loadAsync(buf);
  const shared = parseSharedStrings(await zipString(zip, 'xl/sharedStrings.xml'));
  const sheetXml = await zipString(zip, pickSheet(zip));
  const rows = parseSheet(sheetXml, shared);
  if (!rows.length) return '';
  return `**嵌入表格（${label}）**\n\n${gridToMarkdown(rows)}`;
}

// ===================== Word 表格 → HTML（colspan/rowspan + 底纹 + 字体颜色） =====================
async function renderHtmlCellText(tc, ctx) {
  const parts = [];
  for (const c of childrenOf(tc)) {
    const t = nodeTag(c);
    if (t === 'p') {
      const pPr = findChild(c, 'pPr');
      const kids = childrenOf(c).filter((x) => nodeTag(x) !== 'pPr');
      const txt = (await renderHtmlInlines(kids, ctx)).trim();
      if (txt) parts.push(txt);
    } else if (t === 'tbl') {
      const nested = await renderHtmlTable(c, ctx);
      if (nested) {
        ctx.stats.tables++;
        parts.push(nested);
      }
    }
  }
  return parts.join('<br>');
}

// 统计从某行起，同一列位置连续出现 vMerge="continue" 的行数（用于计算 rowspan）
function countVMergeContinues(rows, r, startCol) {
  let n = 0;
  for (let rr = r + 1; rr < rows.length; rr++) {
    const hit = rows[rr].some((c) => c.start === startCol && c.vMerge === 'continue');
    if (!hit) break;
    n++;
  }
  return n;
}

// 提取段落的纯文本（<w:br> → 换行），用于文本树（├ └ │ 结构图）识别
function rawParagraphText(kids) {
  let s = '';
  const walk = (nodes) => {
    for (const n of nodes) {
      const t = nodeTag(n);
      if (t === '#text') s += nodeVal(n);
      else if (t === 'r') {
        for (const k of childrenOf(n).filter((x) => nodeTag(x) !== 'rPr')) {
          const kt = nodeTag(k);
          if (kt === 't') s += textOf(k);
          else if (kt === 'br' || kt === 'cr') s += '\n';
          else if (kt === 'tab') s += ' ';
        }
      } else if (t === 'hyperlink' || t === 'smartTag') walk(childrenOf(n));
      else if (t === 'sdt') { const sc = findChild(n, 'sdtContent'); if (sc) walk(childrenOf(sc)); }
    }
  };
  walk(kids);
  return s;
}

// numFmt → 列表类型与 <ol> 的 type 属性（lowerLetter → a.，lowerRoman → i.，bullet → 无序）
function listSpec(fmt) {
  switch (fmt) {
    case 'bullet': return { tag: 'ul', attr: '' };
    case 'lowerLetter': return { tag: 'ol', attr: ' type="a"' };
    case 'upperLetter': return { tag: 'ol', attr: ' type="A"' };
    case 'lowerRoman': return { tag: 'ol', attr: ' type="i"' };
    case 'upperRoman': return { tag: 'ol', attr: ' type="I"' };
    default: return { tag: 'ol', attr: '' }; // decimal 及其它 → 1. 2. 3.
  }
}

// 高亮块（单格表格带背景底纹）内部内容 → HTML：标题 <h*>、嵌套列表 <ol>/<ul>、
// 文本树 <pre><code>、嵌套表格、普通段落 <p>。输出为纯 HTML 块，marked 原样透传，
// 避免 markdown 在 <div> 块级 HTML 内不被解析的问题。
async function renderCalloutHtml(tc, ctx) {
  // 第一遍：飞书把多级列表的层级编码在段落缩进 w:ind/@_left（而非 ilvl），
  // 收集所有列表项的缩进值，排序去重后按序映射为层级（0/1/2…）。
  const indents = new Set();
  for (const c of childrenOf(tc)) {
    if (nodeTag(c) !== 'p') continue;
    const pPr = findChild(c, 'pPr');
    if (!pPr || !findChild(pPr, 'numPr')) continue;
    const ind = findChild(pPr, 'ind');
    indents.add(parseInt(attr(ind, '@_left') || '0', 10));
  }
  const sortedIndents = Array.from(indents).sort((a, b) => a - b);
  const levelOf = (left) => {
    const i = sortedIndents.indexOf(left);
    return i < 0 ? 0 : i;
  };

  let lastNonBulletIndent = null;
  let lastNonBulletLevel = null;

  const parts = [];
  const stack = []; // 已打开列表：{ tag, attr, hasLi }
  const closeList = () => {
    const s = stack.pop();
    if (s.hasLi) parts.push('</li>');
    parts.push('</' + s.tag + '>');
  };
  const closeAll = () => { while (stack.length) closeList(); };
  // 调整已打开列表深度至 targetDepth，再追加一个 <li>（不立即闭合，供子列表嵌套）
  const emitItem = (targetDepth, spec, text) => {
    while (stack.length > targetDepth) closeList();
    if (stack.length === targetDepth && stack[stack.length - 1].tag !== spec.tag) closeList();
    while (stack.length < targetDepth) {
      parts.push('<' + spec.tag + spec.attr + '>');
      stack.push({ tag: spec.tag, attr: spec.attr, hasLi: false });
    }
    if (stack[stack.length - 1].hasLi) parts.push('</li>');
    parts.push('<li>' + text);
    stack[stack.length - 1].hasLi = true;
  };

  for (const c of childrenOf(tc)) {
    const t = nodeTag(c);
    if (t === 'p') {
      const pPr = findChild(c, 'pPr');
      const kids = childrenOf(c).filter((x) => nodeTag(x) !== 'pPr');
      if (pPr) {
        let lvl = 0;
        const outline = findChild(pPr, 'outlineLvl');
        if (outline) {
          const o = parseInt(attr(outline, '@_val') || '0', 10);
          if (o >= 0 && o <= 8) lvl = Math.min(o + 1, 6);
        }
        if (!lvl) {
          const pStyle = findChild(pPr, 'pStyle');
          if (pStyle) {
            const v = String(attr(pStyle, '@_val') || '');
            if (/^[1-9]$/.test(v)) lvl = Math.min(parseInt(v, 10), 6);
            else {
              const m = v.match(/^heading\s*([1-9])$/i) || v.match(/^标题\s*([1-9])$/) || v.match(/^a([1-9])$/);
              if (m) lvl = Math.min(parseInt(m[1], 10), 6);
            }
          }
        }
        if (lvl) {
          closeAll();
          const text = (await renderHtmlInlines(kids, ctx)).trim();
          if (text) { parts.push(`<h${lvl}>${text}</h${lvl}>`); ctx.stats.headings++; }
          continue;
        }
      }
      if (pPr && findChild(pPr, 'numPr')) {
        const numPr = findChild(pPr, 'numPr');
        const ilvl = parseInt(attr(findChild(numPr, 'ilvl'), '@_val') || '0', 10);
        const numId = attr(findChild(numPr, 'numId'), '@_val');
        const fmt = ctx.numbering.format(numId, ilvl);
        const text = (await renderHtmlInlines(kids, ctx)).trim();
        if (!text) continue;
        const ind = findChild(pPr, 'ind');
        const left = parseInt(attr(ind, '@_left') || '0', 10);
        let level = levelOf(left);
        // 飞书偶发「项目符号与上级同缩进」的不一致导出：项目符号是叶子，
        // 若其缩进不深于上一个非符号项，视为其下一级。
        if (fmt === 'bullet' && lastNonBulletLevel != null && left <= lastNonBulletIndent) {
          level = lastNonBulletLevel + 1;
        }
        if (fmt !== 'bullet') { lastNonBulletIndent = left; lastNonBulletLevel = level; }
        emitItem(level + 1, listSpec(fmt), text);
        continue;
      }
      // 仅顶层（无缩进）段落结束列表；缩进段落属于当前列表项，保留列表，作为 <li> 内的子内容。
      const ind = pPr ? findChild(pPr, 'ind') : null;
      const left = parseInt(attr(ind, '@_left') || '0', 10);
      if (left === 0) closeAll();
      const raw = rawParagraphText(kids);
      if (isTextTree(raw)) {
        parts.push('<pre><code>' + escapeHtml(raw) + '</code></pre>');
        continue;
      }
      const text = (await renderHtmlInlines(kids, ctx)).trim();
      if (text) parts.push(`<p>${text}</p>`);
    } else if (t === 'tbl') {
      closeAll();
      const nested = await renderHtmlTable(c, ctx);
      if (nested) { ctx.stats.tables++; parts.push(nested); }
    }
  }
  closeAll();
  return parts.join('\n');
}

// 标题行识别：给每行打分，选得分最高且超过阈值的行为字段标题行。
// 信号：非空率、字段名互不相同率、短文本、纯文本、加粗/底色、列数一致性（多数数据行的列数）。
// 所有行都低于阈值时返回 -1（宁可不出筛选项，避免把备注/修订记录误当标题行）。
// grid：前向填充后的二维文本；fmtGrid：可选，同形状的 0/1，表示该单元格是否加粗/有底色。
function detectHeaderRow(grid, fmtGrid) {
  const H = grid.length;
  if (!H) return -1;
  const W = grid[0] ? grid[0].length : 0;
  if (W < 2) return -1;

  // 每行非空列数 + 众数（多数数据行的列数，用于跳过修订记录等列数不同的前置行）
  const rowNonEmpty = grid.map((row) => {
    let n = 0;
    for (let c = 0; c < W; c++) if ((row[c] || '').trim()) n++;
    return n;
  });
  const freq = {};
  for (const n of rowNonEmpty) freq[n] = (freq[n] || 0) + 1;
  let majority = W, majorityFreq = 0;
  for (const k in freq) {
    if (freq[k] > majorityFreq) { majorityFreq = freq[k]; majority = Number(k); }
  }

  let best = -1, bestScore = -Infinity;
  for (let r = 0; r < H; r++) {
    const row = grid[r];
    let nonEmpty = 0, fmtCount = 0;
    const seen = new Set();
    for (let c = 0; c < W; c++) {
      const v = (row[c] || '').trim();
      if (!v) continue;
      nonEmpty++;
      seen.add(v);
      if (fmtGrid && fmtGrid[r] && fmtGrid[r][c]) fmtCount++;
    }
    if (nonEmpty < 2) continue;
    const nonEmptyRate = nonEmpty / W;
    const distinctRate = seen.size / nonEmpty;
    const fmtRate = fmtCount / nonEmpty;
    const colScore = rowNonEmpty[r] >= majority ? 1 : 0;
    // 数据量信号：标题行下方应有大量「数据样行」（非空率高）；深处数据行下方行数少
    let dataLikeBelow = 0, rowsBelow = 0;
    for (let rr = r + 1; rr < H; rr++) {
      rowsBelow++;
      if (rowNonEmpty[rr] / W >= 0.5) dataLikeBelow++;
    }
    const dataBelowRate = rowsBelow ? dataLikeBelow / rowsBelow : 0;

    // 位置信号：字段标题行通常靠表格顶部（最多前面是分组表头/修订记录等少量前置行）
    const positionScore = Math.max(0, 1 - r / 30);

    const score =
      nonEmptyRate * 2.0 +
      distinctRate * 2.0 +
      fmtRate * 2.0 +
      colScore * 2.0 +
      dataBelowRate * 1.5 +
      positionScore * 2.0;

    if (score > bestScore) { bestScore = score; best = r; }
  }

  // 阈值：明显不是字段标题行（空、重复、长文本、无格式、列数不符）则放弃
  if (best < 0 || bestScore < 5.5) return -1;
  return best;
}

async function renderHtmlTable(tblNode, ctx) {
  const trs = childrenOf(tblNode).filter((c) => nodeTag(c) === 'tr');
  const rows = [];
  for (const tr of trs) {
    const cells = [];
    let c = 0;
    for (const tc of childrenOf(tr).filter((x) => nodeTag(x) === 'tc')) {
      const tcPr = findChild(tc, 'tcPr');
      const span = parseInt(attr(tcPr ? findChild(tcPr, 'gridSpan') : null, '@_val') || '1', 10);
      const vm = tcPr ? findChild(tcPr, 'vMerge') : null;
      const vmVal = vm ? (attr(vm, '@_val') || 'restart') : null;
      const fill = cellFillColor(tcPr);
      const html = await renderHtmlCellText(tc, ctx);
      cells.push({ start: c, colspan: span, vMerge: vmVal, fill, html });
      c += span;
    }
    rows.push(cells);
  }
  if (!rows.length) return '';

  // 前向填充的逻辑网格（纵向/横向合并均铺开），用于表头识别与字段筛选值
  let W = 0;
  for (const r of rows) for (const cell of r) W = Math.max(W, cell.start + cell.colspan);
  const grid = rows.map(() => new Array(W).fill(''));
  const fmtGrid = rows.map(() => new Array(W).fill(0)); // 加粗信号（表头识别用）
  for (let r = 0; r < rows.length; r++) {
    for (const cell of rows[r]) {
      if (cell.vMerge === 'continue') continue; // 由上方 restart 前向填充
      const text = htmlToText(cell.html);
      const isBold = /<strong>|<b>/i.test(cell.html);
      const spanRows = cell.vMerge === 'restart' ? 1 + countVMergeContinues(rows, r, cell.start) : 1;
      for (let rr = r; rr < r + spanRows && rr < rows.length; rr++) {
        for (let cc = cell.start; cc < cell.start + cell.colspan; cc++) {
          grid[rr][cc] = text;
          if (isBold) fmtGrid[rr][cc] = 1;
        }
      }
    }
  }

  // 标题行识别：打分制，自动忽略备注/修订记录/合并单元格等非字段标题行
  const headerIdx = detectHeaderRow(grid, fmtGrid);

  // 筛选列 = 标题行非空的列；数据行 = 标题行以下；超过 15 行且存在筛选列 → 可筛选
  // 表头若含横向合并单元格（colspan），grid 会向前铺满导致同一字段名重复，按字段名去重
  const filterCols = [];
  const filterLabels = [];
  if (headerIdx >= 0) {
    const seen = new Set();
    for (let c = 0; c < W; c++) {
      const label = grid[headerIdx][c].trim();
      if (label && !seen.has(label)) {
        seen.add(label);
        filterCols.push(c);
        filterLabels.push(label);
      }
    }
  }
  // 筛选项列数上限 25 列（超出取前 25 列）
  if (filterCols.length > 25) { filterCols.length = 25; filterLabels.length = 25; }
  const dataRowCount = headerIdx >= 0 ? grid.length - headerIdx - 1 : 0;
  const filterable = ctx.filterable !== false && dataRowCount > 15 && filterCols.length > 0;
  const tableAttrs = [];
  if (filterable) {
    tableAttrs.push('data-filterable="1"');
    tableAttrs.push(`data-filter-meta="${escapeHtml(JSON.stringify({ cols: filterCols, labels: filterLabels, headerIdx: headerIdx }))}"`);
  }

  const out = [tableAttrs.length ? `<table ${tableAttrs.join(' ')}>` : '<table>'];
  for (let r = 0; r < rows.length; r++) {
    const rowAttrs = [];
    if (filterable) {
      for (let col = 0; col < W; col++) rowAttrs.push(`data-f${col}="${escapeHtml(grid[r][col])}"`);
    }
    out.push(rowAttrs.length ? `<tr ${rowAttrs.join(' ')}>` : '<tr>');
    for (const cell of rows[r]) {
      if (cell.vMerge === 'continue') continue; // 已被上方 rowspan 覆盖
      let rowspan = 1;
      if (cell.vMerge === 'restart') rowspan = 1 + countVMergeContinues(rows, r, cell.start);
      const attrs = [];
      if (cell.colspan > 1) attrs.push(`colspan="${cell.colspan}"`);
      if (rowspan > 1) attrs.push(`rowspan="${rowspan}"`);
      attrs.push(`style="${tdStyle(cell.fill, '')}"`);
      out.push(`<td ${attrs.join(' ')}>${cell.html || '&nbsp;'}</td>`);
    }
    // 补齐列数：Word 表格可能出现行间列数不一致（如上方是修订记录 4 列、下方是数据表 5 列），
    // 补空单元格使每行列数一致，避免浏览器渲染错位
    {
      let coverage = 0;
      for (const cell of rows[r]) coverage = Math.max(coverage, cell.start + cell.colspan);
      if (coverage < W) out.push(`<td colspan="${W - coverage}" style="${tdStyle('', '')}">&nbsp;</td>`);
    }
    out.push('</tr>');
  }
  out.push('</table>');
  return out.join('\n');
}

// ===================== Excel 日期/时间格式处理 =====================
// 内置数字格式 ID → 参考格式代码（用于判断是否日期/时间）
const BUILTIN_NUMFMT = {
  14: 'm/d/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy',
  18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss',
  22: 'm/d/yyyy h:mm',
  27: 'yyyy/m/d', 28: 'yyyy/m/d', 29: 'yyyy/m/d', 30: 'm/d/yy',
  31: 'yyyy/m/d', 32: 'h:mm', 33: 'h:mm:ss', 34: 'h:mm', 35: 'h:mm:ss',
  36: 'yyyy/m/d', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mmss.0',
  50: 'yyyy/m/d', 51: 'yyyy/m/d', 52: 'yyyy/m/d', 53: 'yyyy/m/d',
  54: 'yyyy/m/d', 55: 'yyyy/m/d', 56: 'yyyy/m/d', 57: 'yyyy/m/d', 58: 'yyyy/m/d'
};

// 判断 numFmtId 是否为日期/时间格式：返回 'date' / 'datetime' / null
function classifyDateFmt(numFmtId, numFmts) {
  const code = (numFmts && numFmts[numFmtId]) || BUILTIN_NUMFMT[numFmtId] || '';
  if (!code) return null;
  const hasY = /y/i.test(code);
  const hasD = /d/i.test(code);
  const hasH = /h/i.test(code) && !/\[h\]/i.test(code);
  const hasS = /s/i.test(code) && !/\[h\]/i.test(code);
  if (!hasY && !hasD) return null;   // 不是日期
  return (hasH || hasS) ? 'datetime' : 'date';
}

function pad2(n) { return (n < 10 ? '0' : '') + n; }

// Excel 日期序列号 → { y, mo, d, hh, mm, ss }（处理 1900 闰年 bug）
function excelSerialToDateTime(serial) {
  const n = Number(serial);
  if (!isFinite(n) || n <= 0) return null;
  const totalSec = Math.round(n * 86400);
  let days = Math.floor(totalSec / 86400);
  const secOfDay = totalSec - days * 86400;
  if (days >= 60) days -= 1;  // 跳过 Excel 虚构的 1900-02-29
  const date = new Date(Date.UTC(1899, 11, 31) + days * 86400000);
  return {
    y: date.getUTCFullYear(),
    mo: date.getUTCMonth() + 1,
    d: date.getUTCDate(),
    hh: Math.floor(secOfDay / 3600),
    mm: Math.floor((secOfDay % 3600) / 60),
    ss: secOfDay % 60
  };
}

function fmtDate(p) { return p.y + '-' + pad2(p.mo) + '-' + pad2(p.d); }
function fmtDateTime(p) { return fmtDate(p) + ' ' + pad2(p.hh) + ':' + pad2(p.mm) + ':' + pad2(p.ss); }

// .xls 单元格值 → 文本（Date 对象按是否含时间格式化为日期/日期时间）
function xlsCellText(t) {
  if (t instanceof Date) {
    const hasTime = t.getHours() || t.getMinutes() || t.getSeconds() || t.getMilliseconds();
    const p = { y: t.getFullYear(), mo: t.getMonth() + 1, d: t.getDate(), hh: t.getHours(), mm: t.getMinutes(), ss: t.getSeconds() };
    return hasTime ? fmtDateTime(p) : fmtDate(p);
  }
  return String(t == null ? '' : t);
}

// ===================== 嵌入 Excel → HTML（颜色 + 合并单元格） =====================

// Excel 标准索引色板（indexed 0-63），用于解析 @_indexed 颜色
const INDEXED_COLORS = [
  '000000','FFFFFF','FF0000','00FF00','0000FF','FFFF00','FF00FF','00FFFF',
  '000000','FFFFFF','FF0000','00FF00','0000FF','FFFF00','FF00FF','00FFFF',
  '800000','008000','000080','808000','800080','008080','C0C0C0','808080',
  '9999FF','993366','FFFFCC','CCFFFF','660066','FF8080','0066CC','CCCCFF',
  '000080','FF00FF','FFFF00','00FFFF','800080','800000','008080','0000FF',
  '00CCFF','CCFFFF','CCFFCC','FFFF99','99CCFF','FF99CC','CC99FF','FFCC99',
  '3366FF','33CCCC','99CC00','FFCC00','FF9900','FF6600','666699','969696',
  '003366','339966','003300','333300','993300','993366','333399','333333',
];

function hexToRgb(hex) {
  const s = String(hex || '').replace(/^#/, '');
  if (!/^[0-9A-Fa-f]{6}$/.test(s)) return null;
  return { r: parseInt(s.slice(0, 2), 16), g: parseInt(s.slice(2, 4), 16), b: parseInt(s.slice(4, 6), 16) };
}
function rgbToHex(r, g, b) {
  const h = (n) => Math.max(0, Math.min(255, Math.round(n))).toString(16).padStart(2, '0').toUpperCase();
  return '#' + h(r) + h(g) + h(b);
}
// 应用 Excel 的 tint / shade（HLS 亮度调整，忠实还原主题色变浅/加深）
function applyTintShade(hex, tint, shade) {
  const rgb = hexToRgb(hex);
  if (!rgb) return hex;
  const lum = (Math.max(rgb.r, rgb.g, rgb.b) + Math.min(rgb.r, rgb.g, rgb.b)) / 2 / 255;
  let nl = lum;
  if (shade != null && !Number.isNaN(shade)) nl = lum * (1 - shade);
  else if (tint != null && !Number.isNaN(tint)) nl = tint < 0 ? lum * (1 + tint) : lum * (1 - tint) + tint;
  if (nl <= 0) return '#000000';
  if (nl >= 1) return '#FFFFFF';
  const ratio = lum > 0 ? nl / lum : 0;
  return rgbToHex(rgb.r * ratio, rgb.g * ratio, rgb.b * ratio);
}

// 解析 xl/theme/theme1.xml 的 clrScheme → 主题色 index 0-11 的十六进制色
function parseTheme(xml) {
  const theme = [];
  if (!xml) return theme;
  try {
    const tree = new XMLParser(XML_OPTS).parse(xml);
    const root = tree.find((n) => nodeTag(n) === 'theme');
    const clrScheme = root ? findDescendant(root, 'clrScheme') : null;
    if (!clrScheme) return theme;
    const keys = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
    keys.forEach((key, idx) => {
      const el = findChild(clrScheme, key);
      if (!el) return;
      const srgb = findChild(el, 'srgbClr');
      if (srgb) {
        const v = attr(srgb, '@_val') || '';
        if (/^[0-9A-Fa-f]{6}$/.test(v)) theme[idx] = v.toUpperCase();
        return;
      }
      const sys = findChild(el, 'sysClr');
      if (sys) {
        const v = attr(sys, '@_val') || '';
        const lastClr = attr(sys, '@_lastClr') || '';
        if (v === 'window') theme[idx] = 'FFFFFF';
        else if (v === 'windowText') theme[idx] = '000000';
        else if (/^[0-9A-Fa-f]{6}$/.test(lastClr)) theme[idx] = lastClr.toUpperCase();
      }
    });
  } catch (e) {}
  return theme;
}

// 把一个 <color>/<fgColor>/<bgColor> 元素解析为 CSS 颜色（支持 rgb / theme / indexed + tint / shade）
function resolveColorEl(colorEl, theme) {
  if (!colorEl) return '';
  let hex = '';
  const rgb = attr(colorEl, '@_rgb');
  if (rgb) {
    hex = argbToCss(rgb);
  } else {
    const themeIdx = attr(colorEl, '@_theme');
    if (themeIdx != null && themeIdx !== '') {
      const t = theme[parseInt(themeIdx, 10)];
      if (t) hex = '#' + t;
    } else {
      const indexed = attr(colorEl, '@_indexed');
      if (indexed != null && indexed !== '') {
        const c = INDEXED_COLORS[parseInt(indexed, 10)];
        if (c) hex = '#' + c;
      }
    }
  }
  if (!hex) return '';
  const tint = attr(colorEl, '@_tint');
  const shade = attr(colorEl, '@_shade');
  if (shade != null && shade !== '') return applyTintShade(hex, null, parseFloat(shade));
  if (tint != null && tint !== '') return applyTintShade(hex, parseFloat(tint), null);
  return hex;
}

function parseStyles(xml, theme) {
  const fills = [];
  const fonts = [];
  const cellXfs = [];
  const numFmts = {};   // numFmtId → formatCode
  if (!xml) return { fills, fonts, cellXfs, numFmts };
  const tree = new XMLParser(XML_OPTS).parse(xml);
  const root = tree.find((n) => nodeTag(n) === 'styleSheet');
  if (!root) return { fills, fonts, cellXfs, numFmts };
  const fillsEl = findChild(root, 'fills');
  if (fillsEl) {
    for (const fill of childrenOf(fillsEl).filter((c) => nodeTag(c) === 'fill')) {
      const pf = findChild(fill, 'patternFill');
      if (!pf) { fills.push(null); continue; }
      const fg = findChild(pf, 'fgColor');
      let color = resolveColorEl(fg, theme);
      if (!color) {
        const bg = findChild(pf, 'bgColor');
        color = resolveColorEl(bg, theme);
      }
      fills.push(color || null);
    }
  }
  const fontsEl = findChild(root, 'fonts');
  if (fontsEl) {
    for (const font of childrenOf(fontsEl).filter((c) => nodeTag(c) === 'font')) {
      const colorEl = findChild(font, 'color');
      const color = resolveColorEl(colorEl, theme) || null;
      const bold = !!findChild(font, 'b');
      const italic = !!findChild(font, 'i');
      const underline = !!findChild(font, 'u');
      const szEl = findChild(font, 'sz');
      const sz = szEl ? (parseFloat(attr(szEl, '@_val')) || null) : null;
      fonts.push({ color, bold, italic, underline, sz });
    }
  }
  const numFmtsEl = findChild(root, 'numFmts');
  if (numFmtsEl) {
    for (const nf of childrenOf(numFmtsEl).filter((c) => nodeTag(c) === 'numFmt')) {
      const id = parseInt(attr(nf, '@_numFmtId') || '0', 10);
      const code = attr(nf, '@_formatCode') || '';
      if (id > 0) numFmts[id] = code;
    }
  }
  const cellXfsEl = findChild(root, 'cellXfs');
  if (cellXfsEl) {
    for (const xf of childrenOf(cellXfsEl).filter((c) => nodeTag(c) === 'xf')) {
      const fillId = parseInt(attr(xf, '@_fillId') || '0', 10);
      const fontId = parseInt(attr(xf, '@_fontId') || '0', 10);
      const numFmtId = parseInt(attr(xf, '@_numFmtId') || '0', 10);
      const alignment = findChild(xf, 'alignment');
      const alignH = alignment ? (attr(alignment, '@_horizontal') || '') : '';
      const alignV = alignment ? (attr(alignment, '@_vertical') || '') : '';
      cellXfs.push({ fill: fills[fillId] || null, font: fonts[fontId] || null, numFmtId, alignH, alignV });
    }
  }
  return { fills, fonts, cellXfs, numFmts };
}

function parseSheetHtml(xml, shared, cellXfs, numFmts, theme) {
  const tree = new XMLParser(XML_OPTS).parse(xml);
  const root = tree.find((n) => nodeTag(n) === 'worksheet');
  if (!root) return null;
  const grid = {};
  let maxR = 0;
  let maxC = 0;
  const sheetData = findChild(root, 'sheetData');
  if (sheetData) {
    for (const row of childrenOf(sheetData).filter((c) => nodeTag(c) === 'row')) {
      for (const c of childrenOf(row).filter((x) => nodeTag(x) === 'c')) {
        const { r, col } = parseCellRef(attr(c, '@_r') || '');
        if (r <= 0 || col <= 0) continue;
        const t = attr(c, '@_t');
        let val = '';
        let richHtml = '';
        if (t === 's') {
          const v = findChild(c, 'v');
          const idx = v ? parseInt(textOf(v), 10) : -1;
          const sh = idx >= 0 && shared[idx] != null ? shared[idx] : null;
          val = sh ? (sh.text != null ? sh.text : sh) : '';
          richHtml = sh && sh.html ? sh.html : '';
        } else if (t === 'inlineStr') {
          const is = findChild(c, 'is');
          if (is) {
            let s = '';
            for (const tt of findAllDescendants(is, 't')) s += textOf(tt);
            val = s;
            if (childrenOf(is).some((x) => nodeTag(x) === 'r' && findChild(x, 'rPr'))) {
              richHtml = richTextToHtml(is, theme);
            }
          }
        } else {
          const v = findChild(c, 'v');
          val = v ? textOf(v) : '';
        }
        const si = parseInt(attr(c, '@_s') || '0', 10);
        const st = cellXfs[si] || {};
        let text = val;
        const fmtType = classifyDateFmt(st.numFmtId, numFmts);
        if (fmtType && text !== '') {
          const p = excelSerialToDateTime(text);
          if (p) text = (fmtType === 'datetime') ? fmtDateTime(p) : fmtDate(p);
        }
        grid[r + ',' + col] = {
          text,
          html: richHtml,
          fill: st.fill || null,
          font: (st.font && st.font.color) || null,
          bold: !!(st.font && st.font.bold),
          italic: !!(st.font && st.font.italic),
          underline: !!(st.font && st.font.underline),
          fontSize: (st.font && st.font.sz) || null,
          alignH: st.alignH || '',
          alignV: st.alignV || ''
        };
        if (r > maxR) maxR = r;
        if (col > maxC) maxC = col;
      }
    }
  }
  const merges = [];
  const mergeCells = findChild(root, 'mergeCells');
  if (mergeCells) {
    for (const mc of childrenOf(mergeCells).filter((c) => nodeTag(c) === 'mergeCell')) {
      const m = parseMergeRef(attr(mc, '@_ref') || '');
      if (m) {
        merges.push(m);
        if (m.r2 > maxR) maxR = m.r2;
        if (m.c2 > maxC) maxC = m.c2;
      }
    }
  }
  if (maxR <= 0 || maxC <= 0) return null;
  const rows = [];
  for (let r = 1; r <= maxR; r++) {
    const row = [];
    for (let c = 1; c <= maxC; c++) row.push(grid[r + ',' + c] || { text: '', fill: null, font: null });
    rows.push(row);
  }
  return { rows, merges };
}

function trimSheetHtml(rows, merges) {
  if (!rows.length) return { rows, merges };
  const H = rows.length;
  const W = rows[0].length;
  const empty = (cell) => !cell || cell.text === '';
  const rowEmpty = (i) => rows[i].every(empty);
  const colEmpty = (j) => rows.every((r) => empty(r[j]));
  let r1 = 0;
  let r2 = H - 1;
  let c1 = 0;
  let c2 = W - 1;
  while (r1 <= r2 && rowEmpty(r1)) r1++;
  while (r2 >= r1 && rowEmpty(r2)) r2--;
  while (c1 <= c2 && colEmpty(c1)) c1++;
  while (c2 >= c1 && colEmpty(c2)) c2--;
  if (r1 > r2 || c1 > c2) return { rows: [], merges: [] };
  const newRows = rows.slice(r1, r2 + 1).map((r) => r.slice(c1, c2 + 1));
  const newMerges = merges
    .map((m) => ({
      r1: Math.max(m.r1, r1 + 1),
      c1: Math.max(m.c1, c1 + 1),
      r2: Math.min(m.r2, r2 + 1),
      c2: Math.min(m.c2, c2 + 1)
    }))
    .filter((m) => m.r1 <= m.r2 && m.c1 <= m.c2);
  return { rows: newRows, merges: newMerges };
}

function renderXlsxHtmlTable(rows, merges, allowFilter, fillWidth) {
  const H = rows.length;
  const W = rows[0].length;
  const covered = {};
  for (const m of merges) {
    for (let r = m.r1; r <= m.r2; r++) {
      for (let c = m.c1; c <= m.c2; c++) {
        if (r === m.r1 && c === m.c1) continue;
        covered[r + ',' + c] = true;
      }
    }
  }

  // 前向填充的逻辑网格（合并区域用左上角值铺满、空白规范化），用于表头识别与字段筛选值
  const norm = (s) => String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
  const grid = rows.map((row) => row.map((cell) => norm(cell && cell.text)));
  const fmtGrid = rows.map((row) => row.map((cell) => (cell && (cell.bold || cell.fill)) ? 1 : 0));
  for (const m of merges) {
    const val = grid[m.r1 - 1][m.c1 - 1];
    const fval = fmtGrid[m.r1 - 1][m.c1 - 1];
    for (let r = m.r1 - 1; r < m.r2; r++) {
      for (let c = m.c1 - 1; c < m.c2; c++) { grid[r][c] = val; fmtGrid[r][c] = fval; }
    }
  }

  // 标题行识别：打分制，自动忽略备注/修订记录/合并单元格等非字段标题行
  const headerIdx = detectHeaderRow(grid, fmtGrid);

  // 计算每列合理宽度（从标题行起算，忽略表名/备注等前置行；中文≈13px、ASCII≈7px，加 padding，最短 32px、单格贡献封顶 180px）
  const startRow = headerIdx >= 0 ? headerIdx : 0;
  const colWidths = [];
  for (let c = 0; c < W; c++) {
    let maxW = 0;
    for (let r = startRow; r < H; r++) {
      const s = grid[r][c] || '';
      let w = 0;
      for (const ch of s) w += /[⺀-鿿豈-﫿＀-￯]/.test(ch) ? 13 : 7;
      if (w > 180) w = 180;  // 单个单元格对列宽的最大贡献，超长文本靠换行而非无限撑宽
      if (w > maxW) maxW = w;
    }
    colWidths.push(Math.max(32, Math.min(maxW + 20, 320)));
  }

  // 筛选列 = 标题行非空的列；数据行 = 标题行以下；超过 15 行且存在筛选列 → 可筛选
  // 表头若含横向合并单元格，grid 会向前铺满导致同一字段名重复，按字段名去重
  const filterCols = [];
  const filterLabels = [];
  if (headerIdx >= 0) {
    const seen = new Set();
    for (let c = 0; c < W; c++) {
      const label = grid[headerIdx][c];
      if (label !== '' && !seen.has(label)) {
        seen.add(label);
        filterCols.push(c);
        filterLabels.push(label);
      }
    }
  }
  // 筛选项列数上限 25 列（超出取前 25 列）
  if (filterCols.length > 25) { filterCols.length = 25; filterLabels.length = 25; }
  const dataRowCount = headerIdx >= 0 ? H - headerIdx - 1 : 0;
  const filterable = allowFilter !== false && dataRowCount > 15 && filterCols.length > 0;
  const tableAttrs = [];
  if (filterable) {
    tableAttrs.push('data-filterable="1"');
    tableAttrs.push(`data-filter-meta="${escapeHtml(JSON.stringify({ cols: filterCols, labels: filterLabels, headerIdx: headerIdx }))}"`);
  }

  // 嵌入 Word 的 Excel（fillWidth）按内容占比换算成百分比并铺满 100%，与 Word 原生表格列宽一致；
  // 独立 Excel / CSV 保持固定像素宽度（贴合内容，不强行撑满整页）
  const totalWidth = colWidths.reduce((a, b) => a + b, 0);
  let colgroup, tableStyle;
  if (fillWidth) {
    colgroup = '<colgroup>' + colWidths.map((w) => `<col style="width:${totalWidth > 0 ? (w / totalWidth * 100).toFixed(2) : 0}%">`).join('') + '</colgroup>';
    tableStyle = 'table-layout:fixed;width:100%;border-collapse:collapse';
  } else {
    colgroup = '<colgroup>' + colWidths.map((w) => `<col style="width:${w}px">`).join('') + '</colgroup>';
    tableStyle = 'table-layout:fixed;width:auto;border-collapse:collapse';
  }
  const lines = [`<table class="xlsx-table" style="${tableStyle}"${tableAttrs.length ? ' ' + tableAttrs.join(' ') : ''}>`, colgroup];
  for (let r = 0; r < H; r++) {
    const rowAttrs = [];
    if (filterable) {
      for (let col = 0; col < W; col++) rowAttrs.push(`data-f${col}="${escapeHtml(grid[r][col])}"`);
    }
    lines.push(rowAttrs.length ? `<tr ${rowAttrs.join(' ')}>` : '<tr>');
    for (let c = 0; c < W; c++) {
      const key = (r + 1) + ',' + (c + 1);
      if (covered[key]) continue;
      const cell = rows[r][c];
      let colspan = 1;
      let rowspan = 1;
      for (const m of merges) {
        if (m.r1 === r + 1 && m.c1 === c + 1) {
          colspan = m.c2 - m.c1 + 1;
          rowspan = m.r2 - m.r1 + 1;
          break;
        }
      }
      const attrs = [];
      if (colspan > 1) attrs.push(`colspan="${colspan}"`);
      if (rowspan > 1) attrs.push(`rowspan="${rowspan}"`);
      attrs.push(`style="${tdStyle(cell.fill, cell.font, cell)};border:1px solid #D9D9D9"`);
      const cellHtml = cell.html || escapeHtml(cell.text).replace(/\r?\n/g, '<br>');
      lines.push(`<td ${attrs.join(' ')}>${cellHtml || '&nbsp;'}</td>`);
    }
    lines.push('</tr>');
  }
  lines.push('</table>');
  return lines.join('\n');
}

async function renderXlsxHtml(buf, label, allowFilter) {
  const zip = await JSZip.loadAsync(buf);
  const theme = parseTheme(await zipString(zip, 'xl/theme/theme1.xml'));
  const shared = parseSharedStrings(await zipString(zip, 'xl/sharedStrings.xml'), theme);
  const sheetXml = await zipString(zip, pickSheet(zip));
  const styles = parseStyles(await zipString(zip, 'xl/styles.xml'), theme);
  const parsed = parseSheetHtml(sheetXml, shared, styles.cellXfs, styles.numFmts, theme);
  if (!parsed || !parsed.rows.length) return '';
  const { rows, merges } = trimSheetHtml(parsed.rows, parsed.merges);
  if (!rows.length) return '';
  const table = renderXlsxHtmlTable(rows, merges, allowFilter, true);
  return table;
}

// 解析 CSV 文本为二维字符串数组（支持引号包裹的逗号、转义引号、CRLF/LF，去掉 BOM）
function parseCsv(text) {
  const s = String(text || '').replace(/^﻿/, '');
  const rows = [];
  let row = [];
  let cur = '';
  let inQuotes = false;
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (inQuotes) {
      if (ch === '"') {
        if (s[i + 1] === '"') { cur += '"'; i++; }
        else inQuotes = false;
      } else cur += ch;
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === ',') {
      row.push(cur); cur = '';
    } else if (ch === '\n') {
      row.push(cur); cur = '';
      rows.push(row); row = [];
    } else if (ch === '\r') {
      if (s[i + 1] === '\n') i++;
      row.push(cur); cur = '';
      rows.push(row); row = [];
    } else {
      cur += ch;
    }
  }
  row.push(cur); rows.push(row);
  while (rows.length && rows[rows.length - 1].every((c) => c === '')) rows.pop();
  return rows;
}

// CSV 文本 → 高保真 HTML 表格（复用嵌入 Excel 的表格渲染，含字段筛选）
function convertCsvToHtml(text, allowFilter) {
  const rawRows = parseCsv(text);
  if (!rawRows.length) return '';
  const rows = rawRows.map((r) => r.map((t) => ({ text: t || '', fill: undefined, font: undefined })));
  return renderXlsxHtmlTable(rows, [], allowFilter !== false);
}

// 列出 xlsx 的所有工作表（名称 + 文件路径）
async function listXlsxSheets(buf) {
  const zip = await JSZip.loadAsync(buf);
  const workbookXml = await zipString(zip, 'xl/workbook.xml');
  const rels = parseRels(await zipString(zip, 'xl/_rels/workbook.xml.rels'));
  const sheets = [];
  if (workbookXml) {
    const tree = new XMLParser(XML_OPTS).parse(workbookXml);
    const root = tree.find((n) => nodeTag(n) === 'workbook');
    const sheetsNode = root ? findChild(root, 'sheets') : null;
    if (sheetsNode) {
      for (const c of childrenOf(sheetsNode)) {
        if (nodeTag(c) !== 'sheet') continue;
        const name = attr(c, '@_name') || '';
        const rId = attr(c, '@_id') || '';
        const rel = rels[rId];
        let target = rel ? rel.target : '';
        if (target) {
          target = target.replace(/^\/+/, '');
          if (!/^xl\//.test(target)) target = 'xl/' + target;
        }
        sheets.push({ name, path: target });
      }
    }
  }
  // 兜底：按 sheetN.xml 顺序
  if (!sheets.length) {
    const names = Object.keys(zip.files).filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n)).sort();
    sheets.push(...names.map((p, i) => ({ name: 'Sheet' + (i + 1), path: p })));
  }
  // 只保留有内容的 Sheet（存在带值的单元格），空 Sheet 不参与选择/转换
  const withContent = [];
  for (const sh of sheets) {
    if (!sh.path) { withContent.push(sh); continue; }
    const xml = await zipString(zip, sh.path);
    if (xml && (/<v>[^<]/i.test(xml) || /<is\b/i.test(xml))) withContent.push(sh);
  }
  return withContent;
}

// xlsx buffer → 高保真 HTML（支持筛选多个工作表，按名称作为标题拼接）
async function convertXlsxToHtml(buf, allowFilter, sheetIndexes) {
  const zip = await JSZip.loadAsync(buf);
  const theme = parseTheme(await zipString(zip, 'xl/theme/theme1.xml'));
  const shared = parseSharedStrings(await zipString(zip, 'xl/sharedStrings.xml'), theme);
  const styles = parseStyles(await zipString(zip, 'xl/styles.xml'), theme);
  const allSheets = await listXlsxSheets(buf);
  const selected = (sheetIndexes && sheetIndexes.length) ? sheetIndexes.map((i) => allSheets[i]).filter(Boolean) : allSheets;
  const parts = [];
  for (const sh of selected) {
    if (!sh.path) continue;
    const sheetXml = await zipString(zip, sh.path);
    if (!sheetXml) continue;
    const parsed = parseSheetHtml(sheetXml, shared, styles.cellXfs, styles.numFmts, theme);
    if (!parsed || !parsed.rows.length) continue;
    const { rows, merges } = trimSheetHtml(parsed.rows, parsed.merges);
    if (!rows.length) continue;
    const table = renderXlsxHtmlTable(rows, merges, allowFilter !== false);
    if (!table) continue;
    if (selected.length > 1) {
      parts.push(`<h2 class="sheet-title">${escapeHtml(sh.name)}</h2>\n${table}`);
    } else {
      parts.push(table);
    }
  }
  return parts.join('\n');
}

// xlsx → 每个工作表独立 HTML 段（[{ name, html }]），供「按 Sheet 分屏」使用
async function convertXlsxToHtmlSheets(buf, allowFilter, sheetIndexes) {
  const zip = await JSZip.loadAsync(buf);
  const theme = parseTheme(await zipString(zip, 'xl/theme/theme1.xml'));
  const shared = parseSharedStrings(await zipString(zip, 'xl/sharedStrings.xml'), theme);
  const styles = parseStyles(await zipString(zip, 'xl/styles.xml'), theme);
  const allSheets = await listXlsxSheets(buf);
  const indexes = (sheetIndexes && sheetIndexes.length) ? sheetIndexes : allSheets.map((_, i) => i);
  const out = [];
  for (const i of indexes) {
    const sh = allSheets[i];
    if (!sh || !sh.path) continue;
    const sheetXml = await zipString(zip, sh.path);
    if (!sheetXml) continue;
    const parsed = parseSheetHtml(sheetXml, shared, styles.cellXfs, styles.numFmts, theme);
    if (!parsed || !parsed.rows.length) continue;
    const { rows, merges } = trimSheetHtml(parsed.rows, parsed.merges);
    if (!rows.length) continue;
    const table = renderXlsxHtmlTable(rows, merges, allowFilter !== false);
    if (!table) continue;
    out.push({ name: sh.name, html: table, index: i });
  }
  return out;
}

// .xls（老版二进制 Excel）支持：懒加载 SheetJS
let _xlsxLib = null;
function xlsxLib() {
  if (!_xlsxLib) _xlsxLib = require('xlsx');
  return _xlsxLib;
}

// OLE 复合文件（CFB，WPS 编辑保存的嵌入 Excel 常存成 .bin）解析：懒加载 cfb
let _cfbLib = null;
function cfbLib() {
  if (!_cfbLib) _cfbLib = require('cfb');
  return _cfbLib;
}

// .xls 中「有内容」的工作表名列表（过滤空 Sheet）
function xlsContentSheetNames(wb) {
  const XLSX = xlsxLib();
  return wb.SheetNames.filter((name) => {
    const ws = wb.Sheets[name];
    if (!ws) return false;
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
    return rows.some((r) => r.some((c) => c !== '' && c != null));
  });
}

// 列出 .xls 的所有工作表名称（仅含有内容的 Sheet）
function listXlsSheets(buf) {
  const XLSX = xlsxLib();
  const wb = XLSX.read(buf, { type: 'buffer' });
  return xlsContentSheetNames(wb).map((name) => ({ name }));
}

// .xls buffer → 高保真 HTML（多个工作表按名称作为标题拼接）
function convertXlsToHtml(buf, allowFilter, sheetIndexes) {
  const XLSX = xlsxLib();
  const wb = XLSX.read(buf, { type: 'buffer', cellDates: true });
  const names = xlsContentSheetNames(wb);
  const selected = (sheetIndexes && sheetIndexes.length) ? sheetIndexes.map((i) => names[i]).filter(Boolean) : names;
  const parts = [];
  for (const name of selected) {
    const ws = wb.Sheets[name];
    if (!ws) continue;
    const rawRows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
    while (rawRows.length && rawRows[rawRows.length - 1].every((c) => c === '' || c == null)) rawRows.pop();
    if (!rawRows.length) continue;
    const rows = rawRows.map((r) => r.map((t) => ({ text: xlsCellText(t), fill: undefined, font: undefined })));
    const merges = (ws['!merges'] || []).map((m) => ({ r1: m.s.r + 1, c1: m.s.c + 1, r2: m.e.r + 1, c2: m.e.c + 1 }));
    const table = renderXlsxHtmlTable(rows, merges, allowFilter !== false);
    if (!table) continue;
    if (selected.length > 1) parts.push(`<h2 class="sheet-title">${escapeHtml(name)}</h2>\n${table}`);
    else parts.push(table);
  }
  return parts.join('\n');
}

// .xls → 每个工作表独立 HTML 段（[{ name, html }]）
function convertXlsToHtmlSheets(buf, allowFilter, sheetIndexes) {
  const XLSX = xlsxLib();
  const wb = XLSX.read(buf, { type: 'buffer', cellDates: true });
  const names = xlsContentSheetNames(wb);
  const indexes = (sheetIndexes && sheetIndexes.length) ? sheetIndexes : names.map((_, i) => i);
  const out = [];
  for (const i of indexes) {
    const name = names[i];
    if (name == null) continue;
    const ws = wb.Sheets[name];
    if (!ws) continue;
    const rawRows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
    while (rawRows.length && rawRows[rawRows.length - 1].every((c) => c === '' || c == null)) rawRows.pop();
    if (!rawRows.length) continue;
    const rows = rawRows.map((r) => r.map((t) => ({ text: xlsCellText(t), fill: undefined, font: undefined })));
    const merges = (ws['!merges'] || []).map((m) => ({ r1: m.s.r + 1, c1: m.s.c + 1, r2: m.e.r + 1, c2: m.e.c + 1 }));
    const table = renderXlsxHtmlTable(rows, merges, allowFilter !== false);
    if (!table) continue;
    out.push({ name, html: table, index: i });
  }
  return out;
}

// ===================== 文档主体遍历 =====================
async function renderBlocks(children, ctx, out) {
  for (const c of children) {
    const t = nodeTag(c);
    if (t === 'p') {
      const md = await renderParagraph(c, ctx);
      if (md) out.push(md);
    } else if (t === 'tbl') {
      // 飞书「同步块」导出为单格表格：把单格表格当作透明容器，直接渲染其内部内容，
      // 避免把真正的表格/段落扁平化成一个大单元格。
      if (isSingleCellTable(c)) {
        const tc = singleCellOf(c);
        if (tc) {
          const fill = cellFillColor(findChild(tc, 'tcPr'));
          if (fill) {
            // 飞书「高亮块」也导出为单格表格，但单元格带背景底纹 + 彩色边框：
            // 渲染成带背景/边框的容器（内部内容渲染为纯 HTML），高保真保留高亮块外观。
            const body = await renderCalloutHtml(tc, ctx);
            const border = tblBorderColor(c);
            const style = `background-color:${fill};` + (border ? `border:1px solid ${border};` : '');
            out.push(`<div class="callout" style="${style}padding:8px 12px;border-radius:4px;">\n${body}\n</div>`);
          } else {
            await renderBlocks(childrenOf(tc), ctx, out);
          }
        }
      } else if (ctx.htmlTables) {
        const html = await renderHtmlTable(c, ctx);
        if (html) out.push(html);
      } else {
        const md = await renderTable(c, ctx);
        if (md) out.push(md);
      }
      ctx.stats.tables++;
    } else if (t === 'sdt') {
      const sc = findChild(c, 'sdtContent');
      if (sc) await renderBlocks(childrenOf(sc), ctx, out);
    }
    // sectPr / bookmarkStart 等忽略
  }
}

// ===================== 主入口 =====================
async function convertDocxToMarkdown(docxPath, opts) {
  opts = opts || {};
  const data = fs.readFileSync(docxPath);
  const zip = await JSZip.loadAsync(data);
  const docXml = await zipString(zip, 'word/document.xml');
  if (!docXml) throw new Error('不是有效的 .docx 文件（缺少 word/document.xml）');

  const rels = parseRels(await zipString(zip, 'word/_rels/document.xml.rels'));
  const numbering = parseNumbering(await zipString(zip, 'word/numbering.xml'));

  const docTree = new XMLParser(XML_OPTS).parse(docXml);
  const docNode = docTree.find((n) => nodeTag(n) === 'document');
  if (!docNode) throw new Error('解析 .docx 失败：找不到 document 节点');
  const body = findChild(docNode, 'body');
  if (!body) throw new Error('解析 .docx 失败：找不到 body 节点');

  const ctx = {
    zip,
    rels,
    numbering,
    images: new Map(),
    imageOrder: [],
    mediaByName: new Map(),
    referenced: new Set(),
    counters: {},
    htmlTables: !!opts.htmlTables,
    filterable: opts.filterable !== false,
    stats: { headings: 0, tables: 0, embeddedSheets: 0, images: 0, hyperlinks: 0 }
  };

  // 预扫描 + 并行降采样所有图片，避免遍历时顺序降采样拖慢大文档
  await preloadImages(zip, ctx);

  const blocks = [];
  await renderBlocks(childrenOf(body), ctx, blocks);
  const markdown = blocks.filter((b) => b != null && b !== '').join('\n\n') + '\n';
  const images = ctx.imageOrder.map((fn) => {
    const img = ctx.images.get(fn);
    return { filename: fn, buffer: img.buffer, mime: img.mime };
  });

  return { markdown, images, stats: ctx.stats };
}

// Word → HTML：与 markdown 版共用同一套遍历，区别是表格/嵌入 Excel 直接输出 HTML（保留颜色与合并）
async function convertDocxToHtml(docxPath, opts) {
  return convertDocxToMarkdown(docxPath, Object.assign({ htmlTables: true }, opts || {}));
}

module.exports = { convertDocxToMarkdown, convertDocxToHtml, convertXlsxToHtml, convertXlsxToHtmlSheets, convertCsvToHtml, listXlsxSheets, convertXlsToHtml, convertXlsToHtmlSheets, listXlsSheets };
