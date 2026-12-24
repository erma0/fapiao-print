// =====================================================
// Print & PDF Functions (Rust layout backend)
// =====================================================
// Dependencies (global): isTauri, invoke, S, getSettings, getActiveFiles, buildPages, showLoading, hideLoading, toast, getSaveDir, setSaveDir, escHtml, calculateLayout

// 智能缓存：保存上一次的 LayoutRequest 和 PDF 路径
var _lastLayoutRequest = null;
var _lastPdfPath = null;

// 下发前剔除：Rust 结构体不认识、或生成路径不使用的纯前端字段
var _requestStrip = { copyBadge: 1, enhanceMinDpi: 1 };
// 仅缓存比较时忽略：只影响打印方式，不影响 PDF 内容
var _cacheIgnore = { printerName: 1, copies: 1, duplex: 1, collate: 1 };

/**
 * 深度比较两个对象是否相等
 */
function deepEqual(a, b) {
  if (a === b) return true;
  if (typeof a !== typeof b) return false;
  if (typeof a !== 'object' || a === null || b === null) return false;
  
  var keysA = Object.keys(a);
  var keysB = Object.keys(b);
  
  if (keysA.length !== keysB.length) return false;
  
  for (var ki = 0; ki < keysA.length; ki++) {
    var key = keysA[ki];
    if (keysB.indexOf(key) === -1) return false;
    if (!deepEqual(a[key], b[key])) return false;
  }
  
  return true;
}

/**
 * 检查是否可以使用缓存（比较当前和上次的 LayoutRequest）
 */
function _cacheComparable(req) {
  var settings = {};
  for (var k in req.settings) {
    if (!(k in _cacheIgnore)) settings[k] = req.settings[k];
  }
  var out = {};
  for (var key in req) {
    if (key === '_specKeys') continue;
    out[key] = req[key];
  }
  out.settings = settings;
  return out;
}

// 仅下发 Rust 认识的字段：_specKeys 只给前端清晰度体检反查用，不随请求跨 IPC
function toIpcRequest(req) {
  return { files: req.files, pages: req.pages, settings: req.settings };
}
function canUseCachedPdf(currentRequest) {
  if (!_lastLayoutRequest || !_lastPdfPath) return false;
  return deepEqual(_cacheComparable(currentRequest), _cacheComparable(_lastLayoutRequest));
}

/**
 * 更新缓存（生成 PDF 后调用）
 */
function updatePdfCache(request, pdfPath) {
  _lastLayoutRequest = request;
  _lastPdfPath = pdfPath;
}

/**
 * Build a LayoutRenderRequest for the new Rust backend.
 * Replaces the old approach of renderPageToCanvas + generate_and_print/save_pdf.
 *
 * **Optimization**: When a file has a disk path (_filePath), we pass the path
 * instead of the base64 dataUrl. Rust reads the file directly from disk,
 * skipping the expensive base64 encode→IPC→decode round-trip.
 * For rendered PDF pages and OFD images (no disk path), dataUrl is used.
 */
/**
 * 源文件唯一 key：清晰度体检/缓存等按它把结果反查回 fileObj。
 * 用 _filePath 时更稳定（预览图 URL 是内存 blob，会话间会变）；OFD 回退
 * previewUrl（_filePath 多页共享）；增强图也走 previewUrl（同路径可能存在
 * 原图（filePath 分支）与增强图（dataUrl 分支）两份 entry）。
 */
function fileSpecKey(fileObj) {
  if (!fileObj) return '';
  return (fileObj.type !== 'ofd' && fileObj._filePath && !fileObj._enhanced)
    ? fileObj._filePath
    : (fileObj.previewUrl || '');
}

// 双面 + 逐份（issue #62）：一个源文件拆出的多页算同一「份」，不同源文件之间必须
// 从新纸张正面开始。整份 PDF 是单个打印作业，驱动会把相邻两页排到同一张纸的正反面，
// 因此按页边界插入空白页把上一份补齐到偶数页，末尾也补齐，保证多份打印时每份都对齐。
// 空白页只在打印链路生成，预览与「保存为PDF」不插页；多拼模式下同页内混排无法隔离。
function duplexDocKey(f) {
  if (!f || f._placeholder || f._xmlInvoice) return '';
  if (f._pdfPath) return 'pdf:' + f._pdfPath + '|' + (f._batchId || f.id);
  if (f._filePath) return 'file:' + f._filePath;
  return 'id:' + (f.id || f.name || '');
}
function pageDocKey(page, fromEnd) {
  if (!page) return '';
  if (fromEnd) {
    for (var i = page.length - 1; i >= 0; i--) {
      var k = duplexDocKey(page[i]);
      if (k) return k;
    }
  } else {
    for (var j = 0; j < page.length; j++) {
      var k2 = duplexDocKey(page[j]);
      if (k2) return k2;
    }
  }
  return '';
}
function padDuplexSeparators(pages) {
  var out = [];
  for (var p = 0; p < pages.length; p++) {
    out.push(pages[p]);
    var next = pages[p + 1];
    if (!next || (out.length % 2) === 0) continue;
    var a = pageDocKey(pages[p], true);
    var b = pageDocKey(next, false);
    if (a && b && a !== b) out.push(null);
  }
  // 末尾无条件补齐偶数页：物理上只是占住最后一张纸的背面，不额外耗纸；
  // 同时让 pages 与「份数」解耦，改份数不会误判 PDF 缓存失效。
  if (out.length % 2 === 1) out.push(null);
  return out;
}

function buildLayoutRequest(files, settings, pageRange, opts) {
  // 1. Collect unique file specs
  var fileMap = {};
  var fileSpecs = [];
  var specKeys = [];

  function getFileIndex(fileObj) {
    if (!fileObj) return null;
    // XML 数电票 has no visual layout — skip from print layout
    if (fileObj._xmlInvoice) return null;
    // 空白占位：不打印任何内容，该槽位留白
    if (fileObj._placeholder) return null;
    // Use _filePath as dedup key when available (more stable than previewUrl).
    // For OFD, fall back to previewUrl since _filePath is shared across pages.
    // Enhanced files also key by previewUrl: same path may exist as both
    // original (filePath branch) and enhanced (dataUrl branch) entries.
    var key = fileSpecKey(fileObj);
    if (!key) return null;
    if (!(key in fileMap)) {
      fileMap[key] = fileSpecs.length;
      specKeys[fileMap[key]] = key;
      var spec = {
        ow: fileObj.ow || 0,
        oh: fileObj.oh || 0,
        rotation: fileObj.rotation || 0,
      };
      // Determine source type and path strategy
      // PDF pages have _pdfPath; OFD pages have type='ofd' even with _filePath
      if (fileObj._pdfPath) {
        spec.sourceType = 'pdf-page';
        // 直通/光栅回退都按 pdfPath 读取原件，预览 dataUrl 不再随请求传输
        spec.dataUrl = '';
        spec.filePath = null;
      } else if (fileObj.type === 'ofd') {
        spec.sourceType = 'ofd-page';
        spec.dataUrl = fileObj.previewUrl || '';
        spec.filePath = null;
      } else if (fileObj._filePath && !fileObj._enhanced) {
        spec.filePath = fileObj._filePath;
        spec.dataUrl = ''; // not needed — Rust reads from file
        spec.sourceType = 'image';
      } else {
        spec.dataUrl = fileObj.previewUrl || '';
        spec.filePath = null;
        spec.sourceType = 'image';
      }
      // Pass PDF source info for passthrough optimization
      if (fileObj._pdfPath) {
        spec.pdfPath = fileObj._pdfPath;
        spec.pdfPageIdx = fileObj._pdfPageIdx >= 0 ? fileObj._pdfPageIdx : null;
      }
      // 白边裁剪框（像素、原点左上，基于该文件渲染位图 ow × oh）。
      // PDF 直通路径用它做矢量裁切——否则矢量直通会嵌入整页原件，
      // 出现"预览裁了白边、打印没裁"。
      // 注意：图片文件 ow/oh 是原图尺寸，而 trimmedBox 基于预览缩略图
      //（THUMB_MAX_DIM=1600）坐标——须换算到原图坐标，Rust 读全分辨率原图
      // 才能对齐；PDF/OFD 页面 ow/oh 即渲染位图尺寸，无需换算。
      if (fileObj.trimmedBox) {
        var tb = fileObj.trimmedBox;
        var tw = fileObj.img ? fileObj.img.naturalWidth : 0;
        var th = fileObj.img ? fileObj.img.naturalHeight : 0;
        if (tw > 0 && th > 0 && fileObj.ow > 0 && fileObj.oh > 0 &&
            (tw !== fileObj.ow || th !== fileObj.oh)) {
          spec.trimBox = [
            Math.round(tb.x * fileObj.ow / tw),
            Math.round(tb.y * fileObj.oh / th),
            Math.round(tb.w * fileObj.ow / tw),
            Math.round(tb.h * fileObj.oh / th)
          ];
        } else {
          spec.trimBox = [tb.x, tb.y, tb.w, tb.h];
        }
      }
      fileSpecs.push(spec);
    }
    return fileMap[key];
  }

  // 2. Build pages (per-file copies already expanded in getActiveFiles,
  // global copies handled by SumatraPDF -print-settings Nx, not expanded here)
  var pages = buildPages(files, settings);
  // 页码范围（1 起、闭区间，与预览页码一致：同一套 getActiveFiles + buildPages）。
  // 页码属内容参数，切片后 pages 结构变化会让缓存自然失效，无需加入 _cacheExclude。
  if (pageRange && pageRange.from >= 1 && pageRange.from <= pageRange.to && pageRange.to <= pages.length) {
    pages = pages.slice(pageRange.from - 1, pageRange.to);
  }
  var expanded = pages;
  // 打印链路才插空白分隔页；保存 PDF 与预览保持原页序（pageRange 也以原页序为准）
  if (opts && opts.forPrint && settings.duplex && settings.collate) {
    expanded = padDuplexSeparators(expanded);
  }

  // 3. Build page specs with effective rotation
  var pageSpecs = [];
  // Pre-calculate layout so we know slot dimensions
  var layout = calculateLayout(settings);

  var perPage = getPerPage(settings);
  for (var i = 0; i < expanded.length; i++) {
    var pageFiles = expanded[i];
    if (pageFiles === null) { pageSpecs.push({ slots: [], blank: true }); continue; }
    var slots = [];
    for (var j = 0; j < perPage; j++) {
      var f = j < pageFiles.length ? pageFiles[j] : null;
      if (f) {
        var rot = getEffectiveRotation(f, j, settings, layout);
        var slotSpec = { fileIndex: getFileIndex(f), rotation: rot };
        // Per-slot adjustment: pass scale/offset if non-default
        if (f.slotScale && f.slotScale !== 1) slotSpec.scale = f.slotScale;
        if (f.slotOffsetX) slotSpec.offsetX = f.slotOffsetX;
        if (f.slotOffsetY) slotSpec.offsetY = f.slotOffsetY;
        slots.push(slotSpec);
      } else {
        slots.push({ fileIndex: null, rotation: 0 });
      }
    }
    pageSpecs.push({ slots: slots });
  }

  // 只剔除 Rust 用不到的前端字段；打印方式参数（printerName/copies/duplex/collate）
  // 照常下发，由 canUseCachedPdf 在比较时忽略，避免打印参数与请求体耦合。
  var layoutSettings = {};
  for (var k in settings) {
    if (!(k in _requestStrip)) layoutSettings[k] = settings[k];
  }
  // _specKeys 是纯前端字段（与 fileSpecs 同序），供清晰度体检把结果反查回 fileObj。
  // Rust 的 LayoutRenderRequest 不认识它，会被 serde 忽略。
  return { files: fileSpecs, pages: pageSpecs, settings: layoutSettings, _specKeys: specKeys };
}

/**
 * Compute effective rotation for a file in a slot.
 * Mirrors the logic from layout.js getRotation().
 */
function getEffectiveRotation(fileObj, slotIdx, settings, layout) {
  var slot = layout.slots[slotIdx];
  if (settings.globalRotation === 'auto') {
    var isSlotL = slot.w > slot.h;
    var dims = getObjDims(fileObj, settings);
    var isImgL = dims.w > dims.h;
    return (isSlotL !== isImgL) ? (fileObj.rotation + 90) % 360 : fileObj.rotation;
  }
  return ((parseInt(settings.globalRotation) || 0) + (fileObj.rotation || 0)) % 360;
}

/**
 * Listen for PDF generation progress events from Rust backend.
 * Uses Tauri 2.x event system via invoke('plugin:event|listen').
 * Returns an unlisten function.
 */
async function listenPdfProgress() {
  if (!isTauri || !invoke) return null;
  try {
    // Tauri 2.x: transformCallback registers a JS callback and returns an IPC callback ID
    var callbackId = window.__TAURI_INTERNALS__.transformCallback(function(evt) {
      var data = evt.payload;
      if (data && data.current !== undefined && data.total !== undefined) {
        updateLoadingProgress(data.phase || '', data.current, data.total);
      }
    });

    var eventId = await invoke('plugin:event|listen', {
      event: 'pdf-progress',
      target: { kind: 'Any' },
      handler: callbackId
    });

    // Return unlisten function
    return function() {
      try { invoke('plugin:event|unlisten', { event: 'pdf-progress', eventId: eventId }); } catch(e) {}
    };
  } catch(e) {
    console.warn('listen pdf-progress failed:', e);
    return null;
  }
}

/**
 * Print invoices — four independent paths:
 * - Confirm mode: custom dialog → PDFium/SumatraPDF silent print
 * - PDFium mode: vector print via PDFium engine (recommended)
 * - PDF reader mode: generate PDF → ShellExecute print via default reader
 * - Direct/SumatraPDF mode: SumatraPDF silent print
 */
async function doPrint() {
  var files = getActiveFiles();
  if (!files.length) { toast('请先添加发票！'); return; }
  var s = getSettings();
  var printMode = document.getElementById('printMode').value;

  if (printMode === 'confirm') {
    showPrintConfirm(files, s);
  } else if (printMode === 'pdfium') {
    warnDuplexSeparators(files, s);
    await doPdfiumPrint(files, s);
  } else if (printMode === 'pdf') {
    // PDF 阅读器模式通过 ShellExecute printto 委托系统默认 PDF 阅读器打印,
    // Edge/Chrome 内置查看器不支持 printto 指定打印机,会 fallback 到 print 动词使用系统默认打印机。
    // 双面设置同理无法下发，勾选了也控制不了。
    if (s.duplex || s.printerName) {
      toast(s.duplex
        ? 'PDF阅读器模式无法控制双面打印，建议改用「静默打印(PDFium)」'
        : 'PDF阅读器模式可能无法切换打印机,建议改用「静默打印(PDFium)」');
    }
    await doPdfReaderPrint(files, s);
  } else {
    warnDuplexSeparators(files, s);
    await doSumatraPrint(files, s);
  }
}

/**
 * 双面 + 逐份会按源文件插入空白分隔页，让每份发票从新纸正面开始。
 * 静默打印没有确认框，这里明确告知，避免用户以为「双面没生效」。
 */
function warnDuplexSeparators(files, s) {
  if (!(s.duplex && s.collate)) return;
  var pages = buildPages(files, s);
  var sepPages = padDuplexSeparators(pages).length - pages.length;
  if (sepPages > 0) {
    toast('双面 + 逐份：已插入 ' + sepPages + ' 个空白页，每份从新纸正面开始（需连续双面可关闭「逐份打印」）');
  }
}

function showPrintConfirm(files, s) {
  var printerName = s.printerName || '默认打印机';
  var layout;
  if (s.photoMode) {
    var pg = getPhotoGrid(s);
    layout = '相纸 ' + pg.cols + '\u00D7' + pg.rows + ' \u00B7 单张 ' + s.photoW + '\u00D7' + s.photoH + 'mm';
  } else if (s.reimburseMode) {
    layout = '报销单 ' + (s.reimburseHeight || 120) + 'mm 分段';
  } else {
    layout = S.layout.rows + '\u00D7' + S.layout.cols;
  }
  var ps = document.getElementById('paperSize').value;
  var orient = document.getElementById('orientation').value === 'portrait' ? '纵向' : '横向';
  var paper = ps === 'custom' ? (s.paperW + '\u00D7' + s.paperH + 'mm')
    : (PAPER[ps] && PAPER[ps].name ? (PAPER[ps].name + ' ' + s.paperW + '\u00D7' + s.paperH + 'mm') : ps.toUpperCase());
  var copies = s.copies || 1;
  var colorMode = document.getElementById('colorMode').value;
  var colorLabel = colorMode === 'color' ? '彩色' : colorMode === 'grayscale' ? '灰度' : '黑白';
  var activeCount = files.filter(function(f) { return !f._placeholder; }).length;

  var pages = buildPages(files, s);
  var totalPages = pages.length;
  var sepPages = (s.duplex && s.collate) ? padDuplexSeparators(pages).length - pages.length : 0;

  var fitLabel = s.fitMode === 'fit' ? '自适应' : s.fitMode === 'fill' ? '拉伸填充'
    : s.fitMode === 'original' ? '原始大小' : (Math.round(s.customScale * 100) + '%');
  var rotLabel = s.globalRotation === 'auto' ? '自动' : s.globalRotation + '\u00B0';
  var marginInfo = s.photoMode
    ? ('留边 ' + s.photoMargin + 'mm \u00B7 间距 ' + s.photoGap + 'mm')
    : (s.marginTop + '/' + s.marginBottom + '/' + s.marginLeft + '/' + s.marginRight + 'mm \u00B7 间距 ' + s.gapH + '/' + s.gapV + 'mm');

  var row = function(lbl, val, cls) {
    return '<div class="modal-row compact' + (cls ? ' ' + cls : '') + '"><span class="modal-lbl">' + lbl + '</span><span class="modal-val">' + val + '</span></div>';
  };

  var engineSelect = '<select id="confirmPrintEngine" style="padding:1px 4px;border-radius:4px;border:1px solid var(--border);background:var(--surface);color:var(--text-primary);font-size:12px">'
    + '<option value="pdfium">PDFium（推荐）</option>'
    + '<option value="sumatra">SumatraPDF（备用）</option>'
    + '</select>';

  var html = row('打印机', escHtml(printerName))
    + row('引擎', engineSelect)
    + row('发票', activeCount + ' 张 \u00D7 ' + copies + ' 份 \u2192 ' + totalPages + ' 页', 'highlight')
    + row('布局', layout + ' \u00B7 ' + paper + orient + ' \u00B7 ' + fitLabel + ' \u00B7 ' + rotLabel)
    + row('边距', marginInfo)
    + row('选项', colorLabel + ' \u00B7 ' + (s.duplex ? '双面' : '单面') + ' \u00B7 ' + (s.cutline ? '切割线' : '无切割线')
      + (sepPages ? ' \u00B7 逐份隔离 +' + sepPages + ' 空白页' : ''));

  document.getElementById('printConfirmBody').innerHTML = html;
  document.getElementById('printConfirmModal').classList.remove('hidden');
}

function closePrintConfirm() {
  document.getElementById('printConfirmModal').classList.add('hidden');
}

async function confirmPrint() {
  closePrintConfirm();
  var files = getActiveFiles();
  var s = getSettings();
  var engineEl = document.getElementById('confirmPrintEngine');
  var engine = engineEl ? engineEl.value : 'pdfium';

  if (engine === 'pdfium') {
    await doPdfiumPrint(files, s);
  } else {
    await doSumatraPrint(files, s);
  }
}

async function doSumatraPrint(files, s) {
  if (isTauri && invoke) {
    try {
      var available = await invoke('check_sumatrapdf_available');
      if (!available) {
        showSumatraPdfMissing();
        return;
      }
    } catch(e) {
      console.warn('check_sumatrapdf_available failed:', e);
    }
  }

  var currentRequest = buildLayoutRequest(files, s, null, { forPrint: true });
  if (canUseCachedPdf(currentRequest) && isTauri && invoke) {
    try {
      showLoading('正在使用缓存PDF打印...');
      var result = await invoke('sumatrapdf_print', {
        pdfPath: _lastPdfPath,
        printerName: s.printerName || null,
        copies: s.copies || 1,
        duplex: s.duplex || false,
        colorMode: s.colorMode || 'color',
        fitMode: s.fitMode,
        paperW: s.paperW || 210,
        paperH: s.paperH || 297
      });
      hideLoading();
      if (result.success) {
        toast('\uD83D\uDCA8 ' + result.message);
        markFilesAsPrinted(files);
        return;
      }
    } catch(e) {
      hideLoading();
      console.warn('Cached sumatrapdf print failed:', e);
    }
  }

  showLoading('正在准备打印...');
  var unlisten = await listenPdfProgress();
  try {
    if (isTauri && invoke) {
      document.getElementById('loadingText').textContent = '正在生成PDF，请稍候...';
      var tempDir = await invoke('get_temp_dir');
      var outputPath = tempDir + '\\ticketchan_print_output.pdf';
      var result = await invoke('generate_pdf_from_layout', {
        request: toIpcRequest(currentRequest),
        outputPath: outputPath,
        directPrint: false,
        printerName: null,
        printAfter: false
      });
      if (unlisten) unlisten();
      if (result.success) {
        updatePdfCache(currentRequest, result.pdfPath);
        showLoading('正在通过SumatraPDF打印...');
        try {
          var printResult = await invoke('sumatrapdf_print', {
            pdfPath: result.pdfPath,
            printerName: s.printerName || null,
            copies: s.copies || 1,
            duplex: s.duplex || false,
            colorMode: s.colorMode || 'color',
            fitMode: s.fitMode,
            paperW: s.paperW || 210,
            paperH: s.paperH || 297
          });
          hideLoading();
          if (printResult.success) {
            toast('\uD83D\uDCA8 ' + printResult.message);
            markFilesAsPrinted(files);
          } else {
            toast('打印失败：' + printResult.message);
          }
        } catch(e2) {
          hideLoading();
          if (String(e2).indexOf('SumatraPDF') >= 0) {
            showSumatraPdfMissing();
          } else {
            toast('打印出错：' + String(e2));
          }
        }
      } else {
        hideLoading();
        toast('PDF生成失败：' + result.message);
      }
    } else {
      if (unlisten) unlisten();
      hideLoading();
      fallbackPrint(files, s);
    }
  } catch (err) {
    if (unlisten) unlisten();
    hideLoading();
    console.error('SumatraPDF print error:', err);
    toast('打印出错：' + String(err));
  }
}

async function doPdfiumPrint(files, s) {
  if (isTauri && invoke) {
    try {
      var available = await invoke('check_pdfium_available');
      if (!available) {
        showPdfiumMissing('PDFium 打印引擎需要 pdfium.dll 才能工作。');
        return;
      }
    } catch(e) {
      console.warn('check_pdfium_available failed:', e);
    }
  }

  var currentRequest = buildLayoutRequest(files, s, null, { forPrint: true });
  if (canUseCachedPdf(currentRequest) && isTauri && invoke) {
    try {
      showLoading('正在使用缓存PDF打印（PDFium）...');
      var unlisten0 = await listenPdfProgress();
      var cacheResult = await invoke('pdfium_print_pdf', {
        pdfPath: _lastPdfPath,
        printerName: s.printerName || null,
        copies: s.copies || 1,
        duplex: s.duplex || false,
        collate: !!s.collate,
        colorMode: s.colorMode || 'color',
        paperW: s.paperW || 210,
        paperH: s.paperH || 297
      });
      if (unlisten0) unlisten0();
      hideLoading();
      if (cacheResult.success) {
        toast('\uD83D\uDCA8 ' + cacheResult.message);
        markFilesAsPrinted(files);
        return;
      }
      console.warn('Cached PDF PDFium print failed, regenerating:', cacheResult.message);
    } catch(e) {
      hideLoading();
      console.warn('Cached PDF PDFium print failed, regenerating:', e);
    }
  }

  showLoading('正在准备静默打印（PDFium）...');
  var unlisten = await listenPdfProgress();
  try {
    var layoutReq = currentRequest;

    if (isTauri && invoke) {
      document.getElementById('loadingText').textContent = '正在生成PDF并渲染...';
      var result = await invoke('pdfium_vector_print', {
        request: toIpcRequest(layoutReq),
        printerName: s.printerName || null,
        copies: s.copies || 1,
        duplex: s.duplex || false,
        collate: !!s.collate
      });
      if (unlisten) unlisten();
      hideLoading();
      if (result.success) {
        if (result.pdfPath) updatePdfCache(currentRequest, result.pdfPath);
        toast('\uD83D\uDCA8 ' + result.message);
        markFilesAsPrinted(files);
      } else {
        console.warn('PDFium print failed, falling back to SumatraPDF:', result.message);
        toast('PDFium打印失败，尝试使用 SumatraPDF...');
        await doSumatraPrint(files, s);
      }
    } else {
      if (unlisten) unlisten();
      hideLoading();
      fallbackPrint(files, s);
    }
  } catch (err) {
    if (unlisten) unlisten();
    hideLoading();
    console.error('PDFium vector print error:', err);
    console.warn('PDFium print failed, falling back to SumatraPDF');
    toast('PDFium打印失败，尝试使用 SumatraPDF...');
    await doSumatraPrint(files, s);
  }
}

async function doPdfReaderPrint(files, s) {
  var currentRequest = buildLayoutRequest(files, s);
  if (canUseCachedPdf(currentRequest) && isTauri && invoke) {
    try {
      showLoading('正在使用缓存PDF打印...');
      var cacheResult = await invoke('print_pdf_file', {
        pdfPath: _lastPdfPath,
        directPrint: true,
        printerName: s.printerName || null
      });
      hideLoading();
      if (cacheResult.success) {
        toast('\uD83D\uDCC4 ' + cacheResult.message);
        markFilesAsPrinted(files);
        return;
      }
    } catch(e) {
      hideLoading();
      console.warn('Cached PDF reuse failed, regenerating:', e);
    }
  }

  showLoading('正在准备打印...');
  var unlisten = await listenPdfProgress();
  try {
    var layoutReq = currentRequest;

    if (isTauri && invoke) {
      document.getElementById('loadingText').textContent = '正在生成PDF，请稍候...';
      var tempDir = await invoke('get_temp_dir');
      var outputPath = tempDir + '\\ticketchan_print_output.pdf';
      var result = await invoke('generate_pdf_from_layout', {
        request: toIpcRequest(layoutReq),
        outputPath: outputPath,
        directPrint: false,
        printerName: null,
        printAfter: false
      });
      if (unlisten) unlisten();
      if (result.success) {
        updatePdfCache(currentRequest, result.pdfPath);
        showLoading('正在通过PDF阅读器打印...');
        try {
          var printResult = await invoke('print_pdf_file', {
            pdfPath: result.pdfPath,
            directPrint: true,
            printerName: s.printerName || null
          });
          hideLoading();
          if (printResult.success) {
            toast('\uD83D\uDCC4 ' + printResult.message);
            markFilesAsPrinted(files);
          } else {
            toast('打印失败：' + printResult.message);
          }
        } catch(e2) {
          hideLoading();
          toast('打印出错：' + String(e2));
        }
      } else {
        hideLoading();
        toast('PDF生成失败：' + result.message);
      }
    } else {
      if (unlisten) unlisten();
      hideLoading();
      fallbackPrint(files, s);
    }
  } catch (err) {
    if (unlisten) unlisten();
    hideLoading();
    console.error('Print error:', err);
    toast('打印出错：' + String(err));
  }
}

/**
 * Save invoices as PDF — pop a dialog to pick the page range first
 * (全部 / 当前页 / 指定范围), then Rust does layout + PDF generation.
 * 单页文档无需选择，直接保存。
 */
function savePdf() {
  var files = getActiveFiles();
  if (!files.length) { toast('请先添加发票！'); return; }
  var totalPages = buildPages(files, getSettings()).length;
  if (totalPages <= 1) { doSavePdf(1, totalPages || 1); return; }
  showSavePdfDialog(totalPages);
}

function showSavePdfDialog(totalPages) {
  var cur = Math.min(S.currentPage + 1, totalPages);
  var opt = function(val, label, checked) {
    return '<label class="range-opt"><input type="radio" name="savePdfRange" value="' + val + '"'
      + (checked ? ' checked' : '') + ' onchange="syncSavePdfRangeUI()">' + label + '</label>';
  };
  var html = '<div class="modal-row compact highlight"><span class="modal-lbl">页数</span><span class="modal-val">共 ' + totalPages + ' 页</span></div>'
    + '<div class="modal-row"><span class="modal-lbl">范围</span><span class="modal-val range-opts">'
    + opt('all', '全部页面', true)
    + opt('current', '当前页（第 ' + cur + ' 页）', false)
    + opt('range', '指定页码范围', false)
    + '<div class="range-box" id="savePdfRangeBox">第 <input type="number" min="1" max="' + totalPages + '" id="savePdfFrom" value="1"> 页 至 第 <input type="number" min="1" max="' + totalPages + '" id="savePdfTo" value="' + totalPages + '"> 页</div>'
    + '</span></div>';
  document.getElementById('savePdfBody').innerHTML = html;
  document.getElementById('savePdfModal').classList.remove('hidden');
  syncSavePdfRangeUI();
}

function syncSavePdfRangeUI() {
  var sel = document.querySelector('input[name="savePdfRange"]:checked');
  var box = document.getElementById('savePdfRangeBox');
  if (!box) return;
  box.classList[sel && sel.value === 'range' ? 'add' : 'remove']('on');
}

function closeSavePdfDialog() {
  document.getElementById('savePdfModal').classList.add('hidden');
}

function confirmSavePdf() {
  var totalPages = buildPages(getActiveFiles(), getSettings()).length;
  if (!totalPages) { closeSavePdfDialog(); toast('请先添加发票！'); return; }
  var sel = document.querySelector('input[name="savePdfRange"]:checked');
  var mode = sel ? sel.value : 'all';
  var fromPage = 1, toPage = totalPages;
  if (mode === 'current') {
    fromPage = toPage = Math.min(S.currentPage + 1, totalPages);
  } else if (mode === 'range') {
    fromPage = parseInt(document.getElementById('savePdfFrom').value, 10);
    toPage = parseInt(document.getElementById('savePdfTo').value, 10);
    fromPage = isNaN(fromPage) ? 1 : Math.max(1, Math.min(totalPages, fromPage));
    toPage = isNaN(toPage) ? totalPages : Math.max(1, Math.min(totalPages, toPage));
    if (fromPage > toPage) { var tmp = fromPage; fromPage = toPage; toPage = tmp; }
  }
  closeSavePdfDialog();
  doSavePdf(fromPage, toPage);
}

async function doSavePdf(fromPage, toPage) {
  var files = getActiveFiles();
  if (!files.length) { toast('请先添加发票！'); return; }
  // 页范围属内容参数：切片后 pages 结构变化，缓存（deepEqual）自然失效
  var pageRange = (fromPage > 1 || toPage < buildPages(files, getSettings()).length)
    ? { from: fromPage, to: toPage } : null;
  var rangeSuffix = pageRange ? ('（第 ' + fromPage + '-' + toPage + ' 页）') : '';

  var savePath = null;
  var savedDir = getSaveDir();
  if (isTauri && invoke) {
    try {
      var now = new Date();
      var ts = now.getFullYear() + String(now.getMonth() + 1).padStart(2, '0') + String(now.getDate()).padStart(2, '0') + '_' + String(now.getHours()).padStart(2, '0') + String(now.getMinutes()).padStart(2, '0') + String(now.getSeconds()).padStart(2, '0');
      var defaultName = '发票酱_' + ts + '.pdf';
      // Validate savedDir exists before using it (os error 3 if deleted/moved)
      var dirExists = false;
      if (savedDir) {
        try {
          var checkResult = await invoke('check_path_exists', { path: savedDir });
          dirExists = checkResult && checkResult.exists;
        } catch(e) { /* ignore, fallback to dialog */ }
      }
      if (savedDir && dirExists) {
        savePath = savedDir + (savedDir.endsWith('\\') || savedDir.endsWith('/') ? '' : '\\') + defaultName;
      } else {
        if (savedDir && !dirExists) {
          console.warn('Saved directory no longer exists, clearing:', savedDir);
          clearSaveDir();
        }
        // Default to Downloads directory
        var defaultDir = savedDir;
        if (!defaultDir) {
          try { defaultDir = await invoke('get_downloads_dir'); } catch(e) { /* ignore */ }
        }
        savePath = await invoke('plugin:dialog|save', {
          options: {
            title: '保存发票PDF',
            defaultPath: defaultDir ? (defaultDir + (defaultDir.endsWith('\\') || defaultDir.endsWith('/') ? '' : '\\') + defaultName) : defaultName,
            filters: [{ name: 'PDF文件', extensions: ['pdf'] }]
          }
        });
        if (!savePath) return;
        var lastSep = Math.max(savePath.lastIndexOf('\\'), savePath.lastIndexOf('/'));
        var dir = lastSep >= 0 ? savePath.substring(0, lastSep) : '';
        if (dir) setSaveDir(dir);
      }
    } catch(e) { savePath = null; }
  }
  if (!savePath) { toast('已取消保存'); return; }

  var s = getSettings();
  var currentRequest = buildLayoutRequest(files, s, pageRange);
  // 检查是否可以利用缓存
  if (canUseCachedPdf(currentRequest) && isTauri && invoke) {
    try {
      // Verify cached file still exists before attempting copy
      var srcExists = false;
      try {
        var checkResult = await invoke('check_path_exists', { path: _lastPdfPath });
        srcExists = checkResult && checkResult.exists && checkResult.isFile;
      } catch(e) { /* ignore */ }
      if (!srcExists) {
        console.warn('Cached PDF no longer exists, regenerating:', _lastPdfPath);
        _lastPdfPath = null;
      } else {
        showLoading('正在复制缓存PDF...');
        var copyResult = await invoke('copy_file', {
          srcPath: _lastPdfPath,
          destPath: savePath
        });
        hideLoading();
        if (copyResult && copyResult.success) {
          toast('\u2705 PDF已保存（利用缓存）' + rangeSuffix + ': ' + savePath);
          if (S.feat.autoOpenPdf && savePath) {
            try { invoke('open_file', { path: savePath }); } catch(e) {}
          }
          return;
        }
      }
    } catch(e) {
      hideLoading();
      console.warn('Cached PDF copy failed, regenerating:', e);
      _lastPdfPath = null;
    }
  }

  showLoading('正在准备保存...');
  var unlisten = await listenPdfProgress();
  try {
    var layoutReq = currentRequest;

    if (isTauri && invoke) {
      document.getElementById('loadingText').textContent = '正在生成PDF...';
      // 先在临时目录生成，作为缓存
      var tempDir = await invoke('get_temp_dir');
      var tempPath = tempDir + '\\ticketchan_print_output.pdf';
      var result = await invoke('generate_pdf_from_layout', {
        request: toIpcRequest(layoutReq),
        outputPath: tempPath,
        directPrint: false,
        printerName: null,
        printAfter: false
      });
      if (unlisten) unlisten();
      hideLoading();
      if (result.success) {
        // 更新缓存（使用临时路径，不是用户保存路径）
        updatePdfCache(currentRequest, tempPath);
        
        // 复制到用户保存路径
        await invoke('copy_file', {
          srcPath: tempPath,
          destPath: savePath
        });
        
        toast('\u2705 PDF已保存' + rangeSuffix + ': ' + savePath);
        // Auto-open using ShellExecute (more reliable than open_url + file:///)
        if (S.feat.autoOpenPdf && savePath) {
          try { invoke('open_file', { path: savePath }); } catch(e) {}
        }
      } else {
        toast('PDF生成失败：' + result.message);
      }
    } else {
      if (unlisten) unlisten();
      hideLoading();
      fallbackPrint(files, s);
    }
  } catch (err) {
    if (unlisten) unlisten();
    hideLoading();
    console.error('PDF error:', err);
    toast('PDF生成出错：' + String(err));
  }
}

/**
 * Browser fallback: open print dialog in new window
 */
function fallbackPrint(files, s) {
  var w = window.open('', '_blank');
  if (!w) { alert('弹出窗口被阻止'); return; }
  var pages = buildPages(files, s);
  // 双面 + 逐份：HTML 兜底打印同样插入空白分隔页，保证与 PDFium / SumatraPDF 口径一致
  if (s.duplex && s.collate) pages = padDuplexSeparators(pages);
  var expanded = s.collate ? Array(s.copies).fill(pages).flat() : pages.flatMap(function(p) { return Array(s.copies).fill(p); });
  var html = '<!DOCTYPE html><html><head><meta charset="UTF-8"><title>发票酱</title><style>*{margin:0;padding:0;box-sizing:border-box}@page{size:' + s.paperW + 'mm ' + s.paperH + 'mm;margin:0}body{background:white}.page{width:' + s.paperW + 'mm;height:' + s.paperH + 'mm;position:relative;page-break-after:always;background:white;overflow:hidden}.slot{position:absolute;overflow:hidden;display:flex;align-items:center;justify-content:center}.slot img{max-width:100%;max-height:100%;object-fit:contain}';
  // Add cut line styles if enabled (reimburse mode always draws segment cut lines)
  if (s.cutline || s.reimburseMode) {
    html += '.cutline-v{position:absolute;top:0;bottom:0;width:0;border-right:1px dashed #ccc}.cutline-h{position:absolute;left:0;right:0;height:0;border-bottom:1px dashed #ccc}';
  }
  html += '</style></head><body>';
  expanded.forEach(function(page, pi) {
    if (page === null) { html += '<div class="page"></div>'; return; }
    html += '<div class="page">';
    var mt = s.marginTop, mb = s.marginBottom, ml = s.marginLeft, mr = s.marginRight;
    var fm = s.footerMargin || 0;
    // 粘贴单：独立边距（上=装订区高）+ 底部签字栏预留带，与 calculateLayout/Rust 一致
    var sigPx = 0;
    if (s.pasteMode) {
      mt = s.pasteTop != null ? s.pasteTop : 20.8;
      mb = s.pasteBottom != null ? s.pasteBottom : 4.1;
      ml = s.pasteLeft != null ? s.pasteLeft : 4.1;
      mr = s.pasteRight != null ? s.pasteRight : 4.1;
      if (s.pasteShowSig !== false) {
        sigPx = (s.pasteSigRowH != null ? s.pasteSigRowH : 8)
          + (s.pasteSigBodyH != null ? s.pasteSigBodyH : 14)
          + (s.pasteSigGap != null ? s.pasteSigGap : 2);
      }
    }
    var isReimb = !!s.reimburseMode;
    var isPhoto = !!s.photoMode;
    var segMm = s.reimburseHeight || 120;
    var segCount = isReimb ? Math.max(1, Math.floor(s.paperH / segMm)) : 0;
    // 相纸模式：槽位严格等于证件照实际尺寸、整版居中（与 calculateLayout / Rust 同源）
    var pg = isPhoto ? getPhotoGrid(s) : null;
    var photoStartX = pg ? (s.paperW - pg.gridW) / 2 : 0;
    var photoStartY = pg ? (s.paperH - pg.gridH) / 2 : 0;
    var effRows = isPhoto ? pg.rows : (isReimb ? segCount : s.rows);
    var effCols = isPhoto ? pg.cols : (isReimb ? 1 : s.cols);
    var slotW, slotH;
    if (isPhoto) {
      slotW = pg.w;
      slotH = pg.h;
    } else if (isReimb) {
      // 报销单分段：段高固定，mt/mb 为段内安全边距，裁切线在段边界绝对位置
      slotW = s.paperW - ml - mr;
      slotH = Math.max(10, segMm - mt - mb);
    } else {
      slotW = (s.paperW - s.cols * (ml + mr) - (s.cols - 1) * s.gapH) / s.cols;
      slotH = (s.paperH - s.rows * (mt + mb) - (s.rows - 1) * s.gapV - fm - sigPx) / s.rows;
    }
    // Draw cut lines (vertical + horizontal) between slots
    if (isPhoto) {
      // 裁切线画在间距中线，与 calculateLayout photo 分支同口径；沿用全局裁切线开关
      if (s.cutline) {
        for (var pc2 = 1; pc2 < pg.cols; pc2++) {
          html += '<div class="cutline-v" style="left:' + (photoStartX + pc2 * (pg.w + pg.gap) - pg.gap / 2) + 'mm;height:' + s.paperH + 'mm"></div>';
        }
        for (var pr2 = 1; pr2 < pg.rows; pr2++) {
          html += '<div class="cutline-h" style="top:' + (photoStartY + pr2 * (pg.h + pg.gap) - pg.gap / 2) + 'mm"></div>';
        }
      }
    } else if (isReimb) {
      // 段底裁切线：k = 1..segCount，每段底部一条（含最后一段）
      for (var k = 1; k <= segCount; k++) {
        html += '<div class="cutline-h" style="top:' + (k * segMm) + 'mm"></div>';
      }
    } else if (s.cutline && (s.cols > 1 || s.rows > 1 || sigPx > 0)) {
      var hasFb = s.pageNum || s.printDate || (s.footerText || '').trim();
      // 粘贴单：垂直线止于签字栏上沿（多让一个下边距，不切进签字栏）
      var vLineEnd = (hasFb || sigPx > 0) ? (s.paperH - fm - (sigPx > 0 ? sigPx + mb : 0)) : s.paperH;
      for (var c = 1; c < s.cols; c++) {
        var x = ml + c * (slotW + ml + mr + s.gapH) - s.gapH / 2;
        html += '<div class="cutline-v" style="left:' + x + 'mm;height:' + vLineEnd + 'mm"></div>';
      }
      for (var r = 1; r < s.rows; r++) {
        var y = mt + r * (slotH + mt + mb + s.gapV) - s.gapV / 2;
        html += '<div class="cutline-h" style="top:' + y + 'mm"></div>';
      }
    }
    for (var r = 0; r < effRows; r++) for (var c = 0; c < effCols; c++) {
      var f = page[r * effCols + c];
      var x, y;
      if (isPhoto) {
        x = photoStartX + c * (pg.w + pg.gap); y = photoStartY + r * (pg.h + pg.gap);
      } else if (isReimb) {
        x = ml; y = r * segMm + mt;
      } else {
        x = ml + c * (slotW + ml + mr + s.gapH); y = mt + r * (slotH + mt + mb + s.gapV);
      }
      if (f && f.previewUrl) {
        var src = s.trimWhite && f.trimmedUrl ? f.trimmedUrl : f.previewUrl;
        // Compute effective rotation (same logic as layout.js getRotation)
        var rot = 0;
        var slot = { w: slotW, h: slotH };
        if (s.globalRotation === 'auto') {
          var isSlotL = slotW > slotH;
          var _htmlDims = getObjDims(f, s);
          var isImgL = _htmlDims.w > _htmlDims.h;
          rot = (isSlotL !== isImgL) ? ((f.rotation || 0) + 90) % 360 : (f.rotation || 0);
        } else {
          rot = ((parseInt(s.globalRotation) || 0) + (f.rotation || 0)) % 360;
        }
        // For 90°/270° rotation, swap max-width/max-height constraints (same as preview fix)
        var isRotated90 = (rot === 90 || rot === 270);
        var sizeStyle = isRotated90
          ? 'max-width:' + slotH + 'mm;max-height:' + slotW + 'mm;'
          : 'max-width:100%;max-height:100%;';
        // Per-slot adjustment: scale & offset combined with rotation
        var perScale = f.slotScale || 1;
        var perOffX = f.slotOffsetX || 0;
        var perOffY = f.slotOffsetY || 0;
        var transforms = '';
        if (perOffX !== 0 || perOffY !== 0) transforms += 'translate(' + perOffX + 'mm,' + perOffY + 'mm) ';
        if (perScale !== 1) transforms += 'scale(' + perScale + ') ';
        if (rot) transforms += 'rotate(' + rot + 'deg) ';
        var transformStyle = transforms ? 'transform:' + transforms + ';' : '';
        // 报销单模式：纵向贴段顶，水平按设置；「裁剪白边」：垂直贴顶（水平仍居中）
        var slotAlignStyle = isReimb
          ? 'align-items:flex-start;justify-content:' + (s.reimburseAlign === 'center' ? 'center' : (s.reimburseAlign === 'right' ? 'flex-end' : 'flex-start')) + ';'
          : (s.trimWhite ? 'align-items:flex-start;' : '');
        html += '<div class="slot" style="left:' + x + 'mm;top:' + y + 'mm;width:' + slotW + 'mm;height:' + slotH + 'mm;' + slotAlignStyle + '"><img src="' + escHtml(src) + '" style="' + sizeStyle + transformStyle + '"></div>';
      }
    }
    // 文本位置：距页面底部 5mm 处（在页边距区域内）
    var textBottomMm = 5;
    var lineHeightMm = 7; // 行高 ~7mm，用于多行文本垂直偏移

    // Page number and print date (per-page, same as preview)
    if (s.pageNum) html += '<div style="position:absolute;bottom:' + textBottomMm + 'mm;left:0;right:0;text-align:center;font-size:10px;color:#94a3b8">第 ' + (pi + 1) + ' 页 / 共 ' + expanded.length + ' 页</div>';
    if (s.printDate) {
      var now = new Date();
      var dateStr = now.getFullYear() + '-' + String(now.getMonth() + 1).padStart(2, '0') + '-' + String(now.getDate()).padStart(2, '0');
      var dateBottomMm = textBottomMm;
      var dateStyle = s.pageNum ? 'position:absolute;bottom:' + dateBottomMm + 'mm;right:10mm;font-size:10px;color:#94a3b8' : 'position:absolute;bottom:' + dateBottomMm + 'mm;left:0;right:0;text-align:center;font-size:10px;color:#94a3b8';
      html += '<div style="' + dateStyle + '">打印日期 ' + dateStr + '</div>';
    }
    // Footer text (per-page, custom text)
    if (s.footerText) {
      var footerBottomMm = textBottomMm;
      if (s.pageNum || s.printDate) footerBottomMm += lineHeightMm;
      html += '<div style="position:absolute;bottom:' + footerBottomMm + 'mm;left:0;right:0;text-align:center;font-size:10px;color:#94a3b8">' + escHtml(s.footerText) + '</div>';
    }
    // 粘贴单：装订线 + 右下角签字栏（毫米单位，与预览同源）
    html += buildPasteSheetHtml(s, 1, 'mm');
    html += '</div>';
  });
  html += '</body></html>';
  w.document.write(html);
  w.document.close();
  w.onload = function() { setTimeout(function() { w.print(); }, 500); };
}

/**
 * Refresh printer list from system
 */
async function refreshPrinters() {
  if (!isTauri || !invoke) { toast('仅在桌面模式下可用'); return; }
  try {
    var printers = await invoke('get_printers');
    var sel = document.getElementById('printerSel');
    sel.innerHTML = '<option value="">默认打印机</option>';
    var saved = (typeof _savedPrinterName !== 'undefined') ? _savedPrinterName : null;
    var found = false;
    printers.forEach(function(p) {
      var isSelected = saved && p.name === saved;
      if (isSelected) found = true;
      sel.innerHTML += '<option value="' + escHtml(p.name) + '" ' + (isSelected ? 'selected' : '') + '>' + escHtml(p.name) + (p.isDefault ? ' (默认)' : '') + '</option>';
    });
    if (!found && saved) {
      // Saved printer no longer available, fall back to default
      _savedPrinterName = null;
    }
    toast('已刷新打印机列表');
  } catch(e) { toast('获取打印机列表失败'); }
}
