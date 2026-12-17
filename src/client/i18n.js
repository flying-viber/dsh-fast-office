// SPDX-License-Identifier: AGPL-3.0-only
// dsh-fast-office — see LICENSE and THIRD_PARTY_NOTICES.md.

/**
 * In-UI copy for the dsh-fast-office viewers.
 *
 * The host's locale service (`ctx.locale`) is in the plugin's `inject` list,
 * and every read here stays defensive so a host without it still activates the
 * viewers. `apply()` subscribes to the service when
 * it exists and re-publishes the active language to `t()`.
 */

const DICT = {
  zh: {
    viewerOnlyOffice: 'Fast Office 文档',
    viewerDocx: 'Word 文档',
    viewerXlsx: 'Excel 表格',
    viewerPptx: 'PowerPoint 演示文稿',
    viewerMarkdown: 'Markdown 文档',
    viewerDrawio: 'Draw.io 图表',
    viewerPdf: 'PDF 文档',
    mdToc: '目录',
    mdSplitView: '分栏预览',
    mdSourceOnly: '纯源码',
    mdExportHtml: '导出 HTML',
    drawioEdit: '编辑图表',
    drawioLoading: '正在加载 Draw.io 画布…',
    drawioUnavailable: '未找到内置离线 Draw.io 资源包（sdk/drawio）。',
    pdfPreview: 'PDF 预览',

    loadingEngine: '正在加载 OnlyOffice 引擎…',
    openingDocument: '正在打开文档…',
    converting: '正在转换文档…',
    rendering: '正在加载编辑器…',
    slowHint: '首次打开需要下载并初始化 OnlyOffice 引擎，可能需要一点时间。',

    retry: '重试',
    reload: '重新加载',
    save: '保存',
    saving: '保存中…',
    unsaved: '未保存',
    savedShort: '已保存',
    previewMode: '极速预览',
    editDocument: '编辑文档',
    backToPreview: '返回预览',
    previewEmptySheet: '当前工作表为空',
    previewRowsShown: '已显示前 {shown} 行（共 {total} 行）',
    previewLoadMore: '加载更多',
    savedNotice: '已保存到原文件。',
    saveFailed: '保存失败',
    saveConflict: '文件已在磁盘上被修改，为避免覆盖已暂停自动保存',
    saveLocked: '其他用户正在编辑此文件，当前无法覆盖保存',
    saveAsCopy: '另存为冲突副本',
    saveAsCopyDone: '已另存为冲突副本：{fileName}',
    forceOverwrite: '强制覆盖',
    lockOtherEditing: '{holder} 正在编辑此文件（无新增编辑超过 1 分钟后将自动释放）',
    lockOtherUser: '其他用户',
    lockBusyNotice: '{holder} 正在编辑此文件，请稍候（对方超过 1 分钟无新编辑后将自动释放权限）',
    lockIdleReleased: '超过 1 分钟无新增编辑，已自动保存并释放编辑权限。',
    lockIdleReleasedClean: '超过 1 分钟无新增编辑，已自动释放编辑权限。',
    lockLostNotice: '编辑权限已释放或被他人接管，已暂停自动保存。',
    saveHint: '把编辑后的文档写回原文件',
    saveReadOnly: '当前是只读模式，切换到编辑后再保存',
    externalChanged: '文件已在磁盘上更新。',
    externalReload: '重新加载',
    reloadFailed: '重新加载失败',
    saveNoTarget: '没有可写回的原始文件路径（仅支持从文件树打开的文档）',
    saveUnsupported: '该格式不支持直接写回（仅 docx / xlsx / pptx），请用「导出下载」',
    export: '导出下载',
    exporting: '导出中…',
    fullscreen: '全屏',
    exitFullscreen: '退出全屏',
    readOnly: '只读',
    editable: '编辑',
    toggleReadOnly: '切换只读 / 编辑',
    openExternal: '在浏览器中打开',
    dismiss: '关闭',
    exportingHint: '正在导出，请稍候…',

    loadFailed: '无法打开该文档',
    errorStatus: '无法连接 Office 预览服务（/dsh-fast-office/status）。',
    errorStatusHint: '宿主端 dsh-fast-office 插件可能未启用，或该路由暂时不可用。',
    errorNoMedia: '没有可用的文件地址（mediaUrl 缺失）。',
    errorUnsupported: '当前环境不支持 File API，无法打开 Office 文档。',
    errorFetch: '无法读取文件内容。',
    errorEngine: 'OnlyOffice 引擎初始化失败。',
    errorConvert: '文档转换失败。',
    errorReady: '编辑器渲染超时。',
    errorTimeout: '加载超时。',
    errorTimeoutHint: '宿主端 SDK 路由可能不可达；可重试，或确认 dsh-fast-office 插件已启用。',
    errorRetryHint: '可以重试；若持续失败，请在文件树中下载该文件后用本地 Office 打开。',
    exportFailed: '导出失败',
    readonlyFailed: '切换只读状态失败',
  },
  en: {
    viewerOnlyOffice: 'Fast Office document',
    viewerDocx: 'Word document',
    viewerXlsx: 'Excel spreadsheet',
    viewerPptx: 'PowerPoint presentation',
    viewerMarkdown: 'Markdown document',
    viewerDrawio: 'Draw.io diagram',
    viewerPdf: 'PDF document',
    mdToc: 'Outline',
    mdSplitView: 'Split view',
    mdSourceOnly: 'Source only',
    mdExportHtml: 'Export HTML',
    drawioEdit: 'Edit diagram',
    drawioLoading: 'Loading Draw.io canvas…',
    drawioUnavailable: 'Bundled offline Draw.io assets (sdk/drawio) are missing.',
    pdfPreview: 'PDF Preview',

    loadingEngine: 'Loading the OnlyOffice engine…',
    openingDocument: 'Opening the document…',
    converting: 'Converting the document…',
    rendering: 'Loading the editor…',
    slowHint: 'The first open downloads and initializes the OnlyOffice engine, so it may take a while.',

    retry: 'Retry',
    reload: 'Reload',
    save: 'Save',
    saving: 'Saving…',
    unsaved: 'Unsaved',
    savedShort: 'Saved',
    previewMode: 'Fast Preview',
    editDocument: 'Edit',
    backToPreview: 'Preview',
    previewEmptySheet: 'Empty sheet',
    previewRowsShown: 'Showing first {shown} of {total} rows',
    previewLoadMore: 'Load more',
    savedNotice: 'Saved back to the original file.',
    saveFailed: 'Save failed',
    saveConflict: 'The file changed on disk — auto-save paused to prevent overwriting',
    saveLocked: 'Another user is currently editing this file',
    saveAsCopy: 'Save conflict copy',
    saveAsCopyDone: 'Saved conflict copy: {fileName}',
    forceOverwrite: 'Force overwrite',
    lockOtherEditing: '{holder} is editing this file (auto-releases after 1 min of no edits)',
    lockOtherUser: 'Another user',
    lockBusyNotice: '{holder} is currently editing this file. Edit access unlocks automatically after 1 min of inactivity.',
    lockIdleReleased: 'No new edits for 1 minute — changes were auto-saved and edit access released.',
    lockIdleReleasedClean: 'No new edits for 1 minute — edit access was released.',
    lockLostNotice: 'Edit lock was released or claimed by another user — auto-save paused.',
    saveHint: 'Write the edited document back to its file',
    saveReadOnly: 'The document is read-only; switch to editing before saving',
    externalChanged: 'The file changed on disk.',
    externalReload: 'Reload',
    reloadFailed: 'Reload failed',
    saveNoTarget: 'No original file path to save to (open the document from the file tree)',
    saveUnsupported: 'This format cannot be written back (docx / xlsx / pptx only); use Export instead',
    export: 'Export',
    exporting: 'Exporting…',
    fullscreen: 'Fullscreen',
    exitFullscreen: 'Exit fullscreen',
    readOnly: 'Read-only',
    editable: 'Editing',
    toggleReadOnly: 'Toggle read-only / editing',
    openExternal: 'Open in browser',
    dismiss: 'Dismiss',
    exportingHint: 'Exporting, please wait…',

    loadFailed: 'Could not open this document',
    errorStatus: 'Cannot reach the Office preview service (/dsh-fast-office/status).',
    errorStatusHint: 'The host-side dsh-fast-office plugin may be disabled, or the route is temporarily unavailable.',
    errorNoMedia: 'No file URL is available (mediaUrl is missing).',
    errorUnsupported: 'This environment has no File API, so Office documents cannot be opened.',
    errorFetch: 'Could not read the file contents.',
    errorEngine: 'The OnlyOffice engine failed to initialize.',
    errorConvert: 'The document conversion failed.',
    errorReady: 'The editor did not finish rendering in time.',
    errorTimeout: 'Loading timed out.',
    errorTimeoutHint: 'The host SDK route may be unreachable; retry, or check that the dsh-fast-office plugin is enabled.',
    errorRetryHint: 'You can retry; if it keeps failing, download the file from the tree and open it locally.',
    exportFailed: 'Export failed',
    readonlyFailed: 'Could not switch the read-only state',
  },
};

const FALLBACK_LANG = 'en';

let activeLang = detectLang();
const listeners = new Set();

function detectLang() {
  try {
    const nav = typeof navigator === 'undefined' ? undefined : navigator;
    const raw = String((nav && (nav.language || nav.languages?.[0])) || '');
    if (/^zh\b/i.test(raw)) return 'zh';
    if (raw) return 'en';
  } catch {
    /* ignore */
  }
  return FALLBACK_LANG;
}

/** Read the active locale id from a host locale service (defensive). */
function readLocaleLang(locale) {
  try {
    const snapshot = locale && typeof locale.getSnapshot === 'function' ? locale.getSnapshot() : undefined;
    const id = snapshot && typeof snapshot.active === 'string' ? snapshot.active : '';
    if (/^zh/i.test(id)) return 'zh';
    if (/^en/i.test(id)) return 'en';
    if (/^ja/i.test(id)) return 'zh';
  } catch {
    /* ignore */
  }
  return undefined;
}

function lookup(lang, key) {
  const table = DICT[lang] || DICT[FALLBACK_LANG];
  return table[key] ?? DICT[FALLBACK_LANG][key] ?? key;
}

/** Translate one key for the active language; `{name}` placeholders are filled from params. */
export function t(key, params) {
  let value = lookup(activeLang, key);
  if (params) {
    for (const name of Object.keys(params)) {
      value = value.split(`{${name}}`).join(String(params[name]));
    }
  }
  return value;
}

export function getLang() {
  return activeLang;
}

export function subscribeLang(listener) {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

function setLang(next) {
  if (!next || next === activeLang) return;
  activeLang = next;
  for (const listener of [...listeners]) {
    try {
      listener(activeLang);
    } catch {
      /* a subscriber must not break the others */
    }
  }
}

/**
 * Attach the host locale service when present: track its active language and
 * surface it through `t()`. Returns a disposer.
 */
export function attachLocale(ctx) {
  const locale = ctx && ctx.locale;
  if (!locale || typeof locale.subscribe !== 'function') return () => {};

  const sync = () => {
    const lang = readLocaleLang(locale);
    if (lang) setLang(lang);
  };

  sync();

  let unsubscribe;
  try {
    unsubscribe = locale.subscribe(sync);
  } catch {
    return () => {};
  }

  return () => {
    try {
      unsubscribe?.();
    } catch {
      /* ignore */
    }
  };
}
