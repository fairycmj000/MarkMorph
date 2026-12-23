const { contextBridge, ipcRenderer, webUtils } = require('electron');

contextBridge.exposeInMainWorld('api', {
  // 获取拖入/选择文件的本地绝对路径（用于解析 markdown 中的相对图片路径）
  getFilePath: (file) => {
    try {
      if (webUtils && webUtils.getPathForFile) return webUtils.getPathForFile(file);
    } catch (e) {}
    return (file && file.path) || '';
  },
  previewMd: (mdContent, srcPath) => ipcRenderer.invoke('preview-md', { mdContent, srcPath }),
  convertMd: (mdContent, filename, srcPath) => ipcRenderer.invoke('convert-md', { mdContent, filename, srcPath }),
  convertHtml: (mdContent, filename, srcPath) => ipcRenderer.invoke('convert-html', { mdContent, filename, srcPath }),
  previewMerge: (files) => ipcRenderer.invoke('preview-merge', { files }),
  convertMerge: (files, filename) => ipcRenderer.invoke('convert-merge', { files, filename }),
  convertMergePdf: (files, filename) => ipcRenderer.invoke('convert-merge-pdf', { files, filename }),
  convertMergeWord: (files, filename) => ipcRenderer.invoke('convert-merge-word', { files, filename }),
  convertWord: (mdContent, filename, srcPath) => ipcRenderer.invoke('convert-word', { mdContent, filename, srcPath }),
  convertDocxToMd: (srcPath) => ipcRenderer.invoke('convert-docx-to-md', srcPath),
  saveDocxMd: (srcPath, editedContent) => ipcRenderer.invoke('save-docx-md', srcPath, editedContent),
  // Word → HTML：预览走专用 HTML 转换（表格/嵌入 Excel 保留颜色与合并），下载时另存为自包含 .html
  convertDocxToHtml: (srcPath, opts) => ipcRenderer.invoke('convert-docx-to-html', srcPath, opts),
  saveDocxHtml: (srcPath, editedHtml) => ipcRenderer.invoke('save-docx-html', srcPath, editedHtml),
  // Word → PDF：预览复用 Word→HTML 的高保真 HTML，下载时经 printToPDF 输出 .pdf（自动加书签、宽表 A3）
  saveDocxPdf: (srcPath) => ipcRenderer.invoke('save-docx-pdf', srcPath),
  // Excel / CSV → HTML / PDF（多 Sheet 筛选）
  listExcelSheets: (srcPath) => ipcRenderer.invoke('list-excel-sheets', srcPath),
  convertExcelToHtml: (srcPath, sheetIndexes, allowFilter) => ipcRenderer.invoke('convert-excel-to-html', srcPath, sheetIndexes, allowFilter),
  convertExcelToHtmlSplit: (srcPath, sheetIndexes, allowFilter) => ipcRenderer.invoke('convert-excel-to-html-split', srcPath, sheetIndexes, allowFilter),
  saveExcelHtml: (srcPath, sheetIndexes) => ipcRenderer.invoke('save-excel-html', srcPath, sheetIndexes),
  saveExcelPdf: (srcPath, sheetIndexes) => ipcRenderer.invoke('save-excel-pdf', srcPath, sheetIndexes),
  // 读取 HTML 文件（提取 body + 内联相对图片），供多文件入口预览/合并
  readHtmlFile: (srcPath) => ipcRenderer.invoke('read-html-file', srcPath),
  // 原始 HTML（.html 的 body / Excel 表格）→ 完整 HTML 文档（多文件分屏预览）
  previewRawHtml: (rawHtml) => ipcRenderer.invoke('preview-raw-html', rawHtml),
  // 原始 HTML 内容单独下载为 .html / .pdf
  saveRawHtml: (rawHtml, filename) => ipcRenderer.invoke('save-raw-html', rawHtml, filename),
  saveRawPdf: (rawHtml, filename) => ipcRenderer.invoke('save-raw-pdf', rawHtml, filename),
  // 筛选项开关（生成 HTML 时是否在表格上方加筛选项）
  setFilterEnabled: (enabled) => ipcRenderer.invoke('set-filter-enabled', enabled),
  // Excel 多 Sheet 模式开关（合并为一个文件 / 按 Sheet 分屏）
  setExcelSplitMode: (enabled) => ipcRenderer.invoke('set-excel-split-mode', enabled),
  downloadPdf: (mdContent, filename, srcPath) => ipcRenderer.invoke('download-pdf', { mdContent, filename, srcPath }),
  resizeLayout: (mode) => ipcRenderer.invoke('resize-layout', mode),
  selectBackground: () => ipcRenderer.invoke('select-background'),
  getBackground: () => ipcRenderer.invoke('get-background'),
  getAppInfo: () => ipcRenderer.invoke('get-app-info'),
  openExternal: (url) => ipcRenderer.invoke('open-external', url),
  openFileLocation: (filePath) => ipcRenderer.invoke('open-file-location', filePath),
  resetBackground: () => ipcRenderer.invoke('reset-background'),
  saveTool: (toolFile) => ipcRenderer.invoke('save-tool', toolFile),
  readMdFile: (filePath) => ipcRenderer.invoke('read-md-file', filePath),
  writeMdFile: (filePath, content) => ipcRenderer.invoke('write-md-file', { filePath, content }),
  onOpenFile: (cb) => ipcRenderer.on('open-file', (_event, filePaths) => cb(filePaths)),
  watchFile: (filePath) => ipcRenderer.invoke('watch-file', filePath),
  unwatchFile: (filePath) => ipcRenderer.invoke('unwatch-file', filePath),
  onFileChanged: (cb) => ipcRenderer.on('file-changed', (_event, filePath) => cb(filePath))
});
