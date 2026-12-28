// =====================================================
// 发票酱 — Web 入口
// =====================================================
var APP_VERSION = '';

// =====================================================
// Constants
// =====================================================
// 纸张规格：w/h 为 mm；证件照另带常用像素尺寸（pxW/pxH，证件照按 300DPI，身份证照按 350DPI）
var PAPER = {
  A4:{w:210,h:297}, A5:{w:148,h:210}, B5:{w:176,h:250}, letter:{w:216,h:279}, legal:{w:216,h:356},
  photoPaper5:{w:89,h:127,name:'5寸相纸',usage:'3R，证件照拼版常用'},
  photoPaper6:{w:102,h:152,name:'6寸相纸',usage:'4R，证件照拼版常用'},
  photoSmall1:{w:22,h:32,name:'小一寸',usage:'驾驶证、部分准考证',pxW:260,pxH:378},
  photo1:{w:25,h:35,name:'一寸',usage:'简历、学籍、体检表、教资',pxW:295,pxH:413},
  photoBig1:{w:33,h:48,name:'大一寸',usage:'护照、港澳台通行证',pxW:390,pxH:567},
  photoSmall2:{w:35,h:45,name:'小二寸',usage:'签证、公考、资格审核',pxW:413,pxH:531},
  photo2:{w:35,h:49,name:'二寸',usage:'毕业证、职称、考试报名',pxW:413,pxH:579},
  photoId:{w:26,h:32,name:'身份证照片/社保卡',usage:'白底有回执，350DPI',pxW:358,pxH:441},
  // 身份证/银行卡实际卡片尺寸（85.6×54mm），只用于相纸模式的照片规格，不进纸张规格
  photoCard:{w:85.6,h:54,name:'身份证',usage:'实际卡片尺寸，可拼 A4 打印'}
};
var PAPER_STANDARD = ['A4','A5','B5','letter','legal'];
var PAPER_STANDARD_NAMES = { A4:'A4', A5:'A5', B5:'B5', letter:'Letter', legal:'Legal' };
var PAPER_PHOTO_PAPER = ['photoPaper5','photoPaper6'];
var PAPER_PHOTO = ['photoSmall1','photo1','photoBig1','photoSmall2','photo2','photoId'];
var PAPER_PHOTO_SIZES = PAPER_PHOTO.concat(['photoCard']);
var MM2PX = 96 / 25.4;
var PDF_RENDER_DPI = 300;  // Render/print DPI
var PDF_PREVIEW_DPI = 300;  // Preview DPI
var _loadingBatchActive = false;
var _slotUploadActive = false;   // 空槽上传进行中，防重复触发
var _insertSlotIdx = -1;         // 空槽上传的目标槽位；-1 = 普通上传（追加到末尾）
var _lastInsertedId = null;      // 空槽上传完成后用于定位/高亮的新文件 id
var _printedMap = {};
// 白边裁剪：R/G/B 均 >= 阈值视为白（严格小于才算内容）。
// 245 会把发票右侧「下载次数：1」这类 250 上下的浅灰细字当白边裁掉（实测复现）；
// 取 253 —— 电子发票白底是纯白（255），把 253/254 这类「抗锯齿 + JPEG 淡出」的
// 内容边缘也算作内容，避免印章/文字边缘被裁掉一点点。
// 白边裁剪分方向阈值：
// - 左右方向（列）用 WHITE_THRESHOLD=253（宽松）：发票右侧常有「下载次数：1」
//   这类 250 上下的浅灰细字（实测 245 阈值会把它们裁掉一小半），253 保护浅色小字
// - 上下方向（行）用 EDGE_THRESHOLD=245（严格）：页面顶/底的浅灰渐变、扫描
//   阴影是 R=G=B≈252 的纯灰，min 通道仍是 252，宽松阈值会把它们当内容导致
//   上下白边裁不干净；而红章是彩色的（G/B 通道远低），min 通道很低，照样保留
var WHITE_THRESHOLD = 253;
var EDGE_THRESHOLD = 245;
// 一行/列至少这么多非白像素才算「有内容」，抑制照片/JPEG 的孤立浅色噪点
var MIN_CONTENT_PIXELS = 2;

function nextFrame() { return new Promise(function(r) { requestAnimationFrame(function() { requestAnimationFrame(r); }); }); }

// Wait for async module scripts (pdf-client.js, idb-store.js) to be ready
function waitForGlobal(name, timeout) {
  timeout = timeout || 15000;
  if (window[name]) return Promise.resolve(window[name]);
  return new Promise(function(resolve, reject) {
    var start = Date.now();
    var timer = setInterval(function() {
      if (window[name]) { clearInterval(timer); resolve(window[name]); }
      else if (Date.now() - start > timeout) { clearInterval(timer); reject(new Error(name + ' not available after ' + timeout + 'ms')); }
    }, 50);
  });
}

// =====================================================
// State
// =====================================================
var S = {
  files: [],
  currentPage: 0,
  totalPages: 0,
  viewZoom: 0,
  layout: { cols: 1, rows: 1, orient: 'landscape' },
  editIdx: -1,
  selectedSlot: -1,  // Index of currently selected slot in preview (for per-slot adjustment)
  extraSlots: [],    // 多选：除主选中外的同页槽位索引；翻页/列表重排即清空（issue #64）
  amtMode: 'tax',
  printedFilter: 'all',
  fileFilter: 'all',   // 'all' | 'duplicates'
  typeFilter: 'all',   // 'all' | 'vat' | 'ticket' | 'toll' | 'nontax'
  formatFilter: 'all', // 'all' | 'pdf' | 'ofd' | 'image' | 'xml'
  filterCollapsed: true,
  fileView: 'list',    // 'list' | 'grid'
  feat: {
    cutline: true, number: false, border: false, trimWhite: false, trimPad: 3,
    watermark: false, pageNum: false,
    printDate: false, footer: false,
    pdfTextEnabled: true,
    customFM: false,
    copyBadge: false,
    photoMode: false
  }
};

// Track newly added file IDs for entrance animation
var _newFileIds = {};

var _activeFileIdx = -1;

// =====================================================
// File Object Factory — unified creation with defaults
// =====================================================
function createFileObj(opts) {
  var obj = {
    id: opts.id || ('f' + Date.now() + Math.random().toString(36).slice(2)),
    name: opts.name || '',
    size: opts.size || 0,
    type: opts.type || '',
    checked: true,
    previewUrl: opts.previewUrl || '',
    copies: 1,
    rotation: 0,
    note: '',
    amount: opts.amount || 0,
    amountTax: opts.amountTax || 0,
    amountNoTax: opts.amountNoTax || 0,
    taxAmount: opts.taxAmount || 0,
    img: opts.img || null,
    // Original dimensions: prefer explicit ow/oh (from Rust FileData.origW/origH for thumbnails),
    // fall back to img.naturalWidth/naturalHeight (full-size images and rendered PDF pages).
    ow: opts.ow || (opts.img ? opts.img.naturalWidth : 0),
    oh: opts.oh || (opts.img ? opts.img.naturalHeight : 0),
    renderDpi: opts.renderDpi || PDF_RENDER_DPI,
    sellerName: opts.sellerName || '',
    sellerCreditCode: opts.sellerCreditCode || '',
    invoiceNo: opts.invoiceNo || '',
    invoiceDate: opts.invoiceDate || '',
    buyerName: opts.buyerName || '',
    buyerCreditCode: opts.buyerCreditCode || '',
    invoiceType: opts.invoiceType || '',
    itemName: opts.itemName || '',            // 项目名称（发票明细首行，best-effort 识别）
    invoiceRemark: opts.invoiceRemark || '',  // 发票备注（票面「备注」栏，best-effort 识别）
    _isTicket: opts._isTicket || false,
    _loading: opts._loading || false,
    _placeholder: opts._placeholder || false,
    _xmlInvoice: opts._xmlInvoice || false,
    // Disk path for the original file (when available).
    // Used by Rust to read bytes directly, skipping base64 encode/decode.
    _filePath: opts.filePath || '',
    // 文件内容 SHA-256（读文件时顺带计算）：字节级去重依据（issue #73），
    // 不依赖发票识别结果；同一份 PDF 拆出的多页共享同一个哈希
    _fileHash: opts.fileHash || '',
    _pdfPath: opts.pdfPath || '',
    _pdfPageIdx: opts.pdfPageIdx != null ? opts.pdfPageIdx : -1,
    // Per-slot adjustment: scale & position within the layout slot
    slotScale: opts.slotScale || 1,        // 1.0 = default (contain-fit size)
    slotOffsetX: opts.slotOffsetX || 0,    // X offset in mm (0 = centered)
    slotOffsetY: opts.slotOffsetY || 0,    // Y offset in mm (0 = centered)
    _printed: false,                       // True after successful print
    // Vector print: embed original PDF page via pdf-lib embedPage
    srcPdfBytes: opts.srcPdfBytes || null,
    srcPageIndex: opts.srcPageIndex != null ? opts.srcPageIndex : -1,
    srcPageWidthPt: opts.srcPageWidthPt || 0,
    srcPageHeightPt: opts.srcPageHeightPt || 0,
    // 裁剪白边缓存：trimmedBox 为内容在原图中的像素范围（供矢量裁切换算），
    // trimmedW/trimmedH 为裁剪后尺寸，未裁剪时为 0（回退到 ow/oh）
    trimmedUrl: null,
    trimmedBox: null,
    trimmedW: 0,
    trimmedH: 0
  };

  // Apply saved per-file adjustments if memory is enabled
  if (S.feat.slotAdjMemory && S._fileAdjMap) {
    var saved = S._fileAdjMap[obj.name];
    if (saved) {
      obj.slotScale = saved.scale != null ? saved.scale : obj.slotScale;
      obj.slotOffsetX = saved.offX != null ? saved.offX : obj.slotOffsetX;
      obj.slotOffsetY = saved.offY != null ? saved.offY : obj.slotOffsetY;
    }
  }

  // Restore saved note for this file
  if (S._notesMap && S._notesMap[obj.name]) {
    obj.note = S._notesMap[obj.name];
  }
  // Restore printed state
  var printKey = obj._filePath || obj._pdfPath;
  if (printKey && _printedMap && _printedMap[printKey]) {
    obj._printed = true;
  }

  return obj;
}

// =====================================================
// Helpers
// =====================================================
var toastT = null;
function toast(msg, dur) { dur = dur || 2500; var e = document.getElementById('toast'); e.textContent = msg; e.classList.add('show'); clearTimeout(toastT); if (dur > 0) toastT = setTimeout(function() { e.classList.remove('show'); }, dur); else clearTimeout(toastT); }
function toastHtml(msg, dur) { dur = dur || 2500; var e = document.getElementById('toast'); e.innerHTML = msg; e.classList.add('show'); clearTimeout(toastT); if (dur > 0) toastT = setTimeout(function() { e.classList.remove('show'); }, dur); else clearTimeout(toastT); }
function toastLoading(msg) { toastHtml('<span class="toast-spinner"></span>' + msg, 0); }
function toastDone(msg) { toast(msg, 2500); }
function hideToast() { var e = document.getElementById('toast'); e.classList.remove('show'); clearTimeout(toastT); }
function syncSlider(s, n) { document.getElementById(n).value = s.value; }
function syncRange(n, s) { document.getElementById(s).value = n.value; }

/**
 * Enable mouse wheel to increment/decrement number inputs and range sliders.
 * Delegated to the sidebar; covers all settings panel inputs and adj panel inputs.
 * Focus-gated (issue #33): only responds after the input is clicked into focus,
 * so plain scrolling over the sidebar never mutates values or swallows the scroll.
 */
function setupInputWheelSupport() {
  var sidebar = document.querySelector('.sidebar');
  if (!sidebar) return;
  sidebar.addEventListener('wheel', function(e) {
    var t = e.target;
    if (t.tagName !== 'INPUT') return;
    if (t.type !== 'number' && t.type !== 'range') return;
    if (document.activeElement !== t) return;
    e.preventDefault();

    var step = parseFloat(t.step) || 1;
    if (t.type === 'range') step = parseFloat(t.step) || 1;
    var min = t.hasAttribute('min') ? parseFloat(t.min) : -Infinity;
    var max = t.hasAttribute('max') ? parseFloat(t.max) : Infinity;
    var val = parseFloat(t.value);
    if (isNaN(val)) val = 0;

    if (e.deltaY < 0) val += step;
    else if (e.deltaY > 0) val -= step;

    val = Math.max(min, Math.min(max, val));
    // Round to step precision to avoid floating-point noise
    var decimals = (step.toString().split('.')[1] || '').length;
    val = parseFloat(val.toFixed(Math.max(decimals, 0)));

    t.value = val;
    t.dispatchEvent(new Event('input', { bubbles: true }));
    t.dispatchEvent(new Event('change', { bubbles: true }));
  }, { passive: false });
}
function showLoading(t) { document.getElementById('loadingText').textContent = t || '处理中...'; document.getElementById('loadingProgress').classList.add('hidden'); document.getElementById('loadingDetail').classList.add('hidden'); document.getElementById('loading').classList.remove('hidden'); }
function hideLoading() { document.getElementById('loading').classList.add('hidden'); document.getElementById('loadingProgress').classList.add('hidden'); document.getElementById('loadingDetail').classList.add('hidden'); }
function updateLoadingProgress(phase, current, total) {
  var pct = total > 0 ? Math.round(current / total * 100) : 0;
  var bar = document.getElementById('loadingBar');
  var prog = document.getElementById('loadingProgress');
  var detail = document.getElementById('loadingDetail');
  var text = document.getElementById('loadingText');
  if (bar) bar.style.width = pct + '%';
  if (prog) prog.classList.remove('hidden');
  if (detail) {
    if (phase === 'build') {
      detail.textContent = current + ' / ' + total + ' 页';
      if (text) text.textContent = '正在排版...';
    } else if (phase === 'save') {
      detail.textContent = '';
      if (text) text.textContent = '正在写入PDF...';
    } else if (phase === 'print') {
      detail.textContent = current + ' / ' + total + ' 页';
      if (text) text.textContent = '正在渲染打印...';
    } else {
      detail.textContent = current + ' / ' + total;
      if (text) text.textContent = '正在处理...';
    }
    if (detail.textContent) detail.classList.remove('hidden'); else detail.classList.add('hidden');
  }
}
function fmtSize(b) { return b < 1024 ? b + 'B' : b < 1048576 ? (b / 1024).toFixed(1) + 'KB' : (b / 1048576).toFixed(1) + 'MB'; }
function escHtml(s) { return (s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }

function openExternal(url) {
  window.open(url, '_blank');
}



function showPdfiumMissing(reason) {
  toast('PDF 渲染引擎缺失，请确保服务端已安装 PDFium');
}

// Convert data URL to Uint8Array
function dataUrlToUint8Array(dataUrl) {
  var base64 = dataUrl.split(',')[1] || dataUrl;
  var binaryStr = atob(base64);
  var bytes = new Uint8Array(binaryStr.length);
  for (var i = 0; i < binaryStr.length; i++) bytes[i] = binaryStr.charCodeAt(i);
  return bytes;
}

// =====================================================
async function triggerUpload() {
  document.getElementById('fileInput').click();
}

// 槽位上传的插入准备：把「点击的槽位」换算成 S.files 里的落点
// - 目标槽位已有空白占位 → replaceIdx 命中，新文件直接顶替该占位
// - 目标槽位在现有文件之后 → insertAt 定位到队尾，blankCount 补齐中间空槽
function prepareSlotInsertion() {
  var perPage = getPerPage(getSettings());
  var pos = S.currentPage * perPage + _insertSlotIdx;
  if (pos < 0) return { insertAt: S.files.length, blankCount: 0, replaceIdx: -1 };
  var active = getActiveFiles();
  var target = pos < active.length ? active[pos] : null;
  if (target) {
    var targetIdx = S.files.indexOf(target);
    if (target._placeholder) return { insertAt: -1, blankCount: 0, replaceIdx: targetIdx };
    return { insertAt: targetIdx + 1, blankCount: 0, replaceIdx: -1 };
  }
  var insertAt = S.files.length;
  if (active.length > 0) {
    var last = S.files.indexOf(active[active.length - 1]);
    if (last >= 0) insertAt = last + 1;
  }
  return { insertAt: insertAt, blankCount: pos - active.length, replaceIdx: -1 };
}

// 在指定位置插入空白占位（版面留白）
function insertBlankSlots(insertAt, count) {
  for (var b = 0; b < count; b++) {
    var blank = createFileObj({ name: '空白占位', _placeholder: true });
    blank.checked = false;
    S.files.splice(insertAt + b, 0, blank);
  }
}

// 把本批新文件整体挪到点击的槽位，中间空槽补空白占位；返回首个新文件的 id
function applySlotInsertion(plan, newIds) {
  var batch = S.files.filter(function(f) { return newIds.indexOf(f.id) >= 0; });
  if (!batch.length) return null;
  S.files = S.files.filter(function(f) { return newIds.indexOf(f.id) < 0; });
  var at;
  if (plan.replaceIdx >= 0) {
    at = Math.min(plan.replaceIdx, S.files.length);
    // 占位让位给新文件：先摘掉它，再插入整批
    if (S.files[at] && S.files[at]._placeholder) S.files.splice(at, 1);
  } else {
    at = plan.insertAt < 0 ? S.files.length : Math.min(plan.insertAt, S.files.length);
    insertBlankSlots(at, plan.blankCount);
    at += plan.blankCount;
  }
  S.files.splice.apply(S.files, [at, 0].concat(batch));
  return batch[0].id;
}

// 槽位上传完成后定位到新插入的文件：翻到它所在页并选中对应槽位
function locateInsertedFile(id) {
  if (!id) return;
  var f = null;
  for (var i = 0; i < S.files.length; i++) {
    if (S.files[i].id === id) { f = S.files[i]; break; }
  }
  if (!f) return;
  var active = getActiveFiles();
  var activeIdx = active.indexOf(f);
  if (activeIdx < 0) return;
  var perPage = getPerPage(getSettings());
  S.currentPage = Math.floor(activeIdx / perPage);
  _activeFileIdx = S.files.indexOf(f);
  setSelectedSlot(activeIdx % perPage);
}

// 版面空槽点击上传：新文件精准落在点击的槽位，中间空隙自动补空白占位
function addFileToSlot(slotIdx) {
  if (_slotUploadActive || _loadingBatchActive) {
    toast('当前仍在加载发票，请稍候再补传');
    return;
  }
  _slotUploadActive = true;
  _insertSlotIdx = slotIdx;
  // 原生 input 取消选择不会触发 change，窗口重新获得焦点时释放槽位锁
  var inputEl = document.getElementById('fileInput');
  var onPickerFocus = function() {
    window.removeEventListener('focus', onPickerFocus);
    setTimeout(function() {
      if (!inputEl.files || inputEl.files.length === 0) {
        _insertSlotIdx = -1;
        _slotUploadActive = false;
      }
    }, 100);
  };
  window.addEventListener('focus', onPickerFocus);
  inputEl.click();
}

async function handleFileInput(fl) {
  if (!fl || !fl.length) return;
  try {
    await processFileList(Array.from(fl));
  } catch(e) {
    console.error('processFileList error:', e);
    toast('加载失败: ' + String(e));
    _loadingBatchActive = false;
    _slotUploadActive = false;
    _insertSlotIdx = -1;
  }
  document.getElementById('fileInput').value = '';
}

// Process File objects purely in the browser — IndexedDB for persistence
async function processFileList(fileList) {
  var total = fileList.length;
  var completed = 0;
  var added = 0;
  _loadingBatchActive = true;
  // 空槽上传：落点在加载前就算好，加载结束后整批搬过去
  var slotPlan = _insertSlotIdx >= 0 ? prepareSlotInsertion() : null;
  var batchIds = [];

  fileList.forEach(function(file) {
    var ph = createFileObj({
      name: file.name,
      size: file.size,
      type: (file.name.split('.').pop() || '').toLowerCase(),
      _loading: true
    });
    ph._placeholderKey = ph.id;
    file._phKey = ph._placeholderKey;
    S.files.push(ph);
    _newFileIds[ph.id] = true;
  });

  renderFileList(); updatePreview(); updatePdfBtn(); updateSummaryBtn();
  toastLoading('加载中 0/' + total);

  // Launch all file loads concurrently for speed
  var resolvedCount = 0;
  var loadPromises = fileList.map(function(file) {
    return loadFileFromFile(file).catch(function(err) {
      console.error('Load file error:', file.name, err);
      return null;
    }).then(function(r) {
      resolvedCount++;
      // Update toast as each file resolves (even before for-loop consumes it)
      toastLoading('加载中 ' + resolvedCount + '/' + total);
      return r;
    });
  });

  var startTime = Date.now();
  for (var fdIdx = 0; fdIdx < fileList.length; fdIdx++) {
    var r = await loadPromises[fdIdx];
    completed++;

    var file = fileList[fdIdx];

    var phIdx = -1;
    for (var i = 0; i < S.files.length; i++) {
      if (S.files[i]._placeholderKey === file._phKey) { phIdx = i; break; }
    }

    if (phIdx >= 0 && r) {
      var items = Array.isArray(r) ? r : [r];
      items.forEach(function(it) { _newFileIds[it.id] = true; batchIds.push(it.id); });
      S.files.splice.apply(S.files, [phIdx, 1].concat(items));
      finalizeMedicalDetailPages(items); // 加入列表后立即排除医疗明细页附件（幂等）
      added += items.length;
    } else if (phIdx >= 0) {
      S.files.splice(phIdx, 1);
    }

    renderFileList(); updatePreview(); updatePdfBtn(); updateSummaryBtn();
    await nextFrame();
  }
  if (slotPlan) {
    _lastInsertedId = applySlotInsertion(slotPlan, batchIds);
    locateInsertedFile(_lastInsertedId);
    renderFileList(); updatePreview();
  }
  toastLoading('加载完成');
  _loadingBatchActive = false;
  _slotUploadActive = false;
  maybeAutoTrim();  // 裁剪白边开关跨会话记忆：加载完成后自动补裁剪
  _insertSlotIdx = -1;
  _lastInsertedId = null;

  var elapsed = Date.now() - startTime;
  var minToastDelay = Math.max(300, 800 - elapsed);
  if (added > 0) {
    setTimeout(function() { toast('已加载 ' + added + ' 张发票', 2500); }, minToastDelay);
  } else {
    toast('文件加载失败');
  }
}
// =====================================================

function buildAmtBadge(f) {
  if (f.amountTax > 0 || f.amountNoTax > 0) {
    return '<span class="amt-badge">\u00A5' + (f.amountTax || f.amountNoTax).toFixed(2) + '</span>';
  }
  if (f._amtValidationFail) {
    var v = f._amtValidationFail;
    var tip = '\u26A0 金额校验失败\n含税: \u00A5' + v.amountTax.toFixed(2) +
      '\n不含税: \u00A5' + v.amountNoTax.toFixed(2) +
      '\n税额: \u00A5' + v.taxAmount.toFixed(2) +
      '\n验证: \u00A5' + v.amountNoTax.toFixed(2) + ' + \u00A5' + v.taxAmount.toFixed(2) + ' = \u00A5' + (Math.round((v.amountNoTax + v.taxAmount) * 100) / 100).toFixed(2) + ' \u2260 \u00A5' + v.amountTax.toFixed(2);
    return '<span class="amt-warn-badge" title="' + escHtml(tip) + '">\u26A0\u00A5' + v.amountTax.toFixed(2) + '</span>';
  }
  return '';
}

/**
 * Incrementally update a single file item's badges in the sidebar
 */
function updateFileItem(fileObj) {
  var idx = S.files.indexOf(fileObj);
  if (idx < 0) return;
  var list = document.getElementById('fileList');
  var items = list.querySelectorAll('.file-item');
  if (!items[idx]) { renderFileList(); return; }
  var f = fileObj;
  var cb = f.copies > 1 ? '<span class="copy-badge">' + f.copies + '份</span>' : '';
  var rb = f.rotation ? '<span class="rot-badge">' + f.rotation + '°</span>' : '';
  var ab = buildAmtBadge(f);
  var pd = f._printed ? '<span class="printed-dot" title="已打印">✓</span>' : '';
  if (S.fileView === 'grid') {
    // grid 卡片：更新 card-meta（与 renderFileList grid 分支字段顺序一致）
    var cardMetaEl = items[idx].querySelector('.card-meta');
    if (cardMetaEl) {
      var gdupb = f._dup ? '<span class="dup-badge" title="检测到重复发票">⚠</span>' : '';
      cardMetaEl.innerHTML = pd + ab + cb + rb + gdupb + '<span class="card-size" title="文件大小">' + fmtSize(f.size) + '</span>';
    }
    var gsellerInner = sellerRowHtml(f, false);
    var sellerLine = items[idx].querySelector('.card-seller');
    if (sellerLine) {
      sellerLine.innerHTML = gsellerInner;
      sellerLine.title = f.sellerName || '';
      sellerLine.style.display = gsellerInner ? '' : 'none';
    } else if (gsellerInner) {
      var cardNameEl = items[idx].querySelector('.card-name');
      if (cardNameEl && cardNameEl.parentElement) {
        var newSellerLine = document.createElement('div');
        newSellerLine.className = 'card-seller';
        newSellerLine.title = f.sellerName || '';
        newSellerLine.innerHTML = gsellerInner;
        cardNameEl.parentElement.insertBefore(newSellerLine, cardNameEl.nextSibling);
      }
    }
  } else {
    var sellerInner = sellerRowHtml(f, true);
    // 只更新 .file-meta-left，保留 file-meta-right 操作按钮与布局结构
    var leftEl = items[idx].querySelector('.file-meta-left');
    if (leftEl) {
      var dupb = f._dup ? '<span class="dup-badge" title="检测到重复发票：点击左上角「重复」筛选可一键勾选删除">⚠重复</span>' : '';
      leftEl.innerHTML = pd + ab + cb + rb + dupb + '<span class="file-size">' + fmtSize(f.size) + '</span>';
    }
    var sellerEl = items[idx].querySelector('.file-seller');
    if (sellerEl) {
      sellerEl.innerHTML = sellerInner;
      sellerEl.title = f.sellerName || '';
      sellerEl.style.display = sellerInner ? '' : 'none';
    } else if (sellerInner) {
      // .file-seller didn't exist at render time (no sellerName yet), insert it now
      var nameEl = items[idx].querySelector('.file-name');
      if (nameEl && nameEl.parentElement) {
        var newSeller = document.createElement('div');
        newSeller.className = 'file-seller';
        newSeller.title = f.sellerName || '';
        newSeller.innerHTML = sellerInner;
        nameEl.parentElement.insertBefore(newSeller, nameEl.nextSibling);
      }
    }
  }
  // 识别/提取完成后类型标记可能刚出现（如 _isTicket），重算该项筛选可见性
  items[idx].style.display = isFileHidden(f) ? 'none' : '';
}

/**
 * Render SVG string to PNG data URL via Canvas.
 * @param {string} svgString - SVG markup
 * @param {number} pageWidthMm - page width in mm
 * @param {number} pageHeightMm - page height in mm
 * @returns {Promise<string>} PNG data URL at 300 DPI
 */
function svgToPngDataUrl(svgString, pageWidthMm, pageHeightMm) {
  return new Promise(function(resolve, reject) {
    // OFD SVG scale=3.5, so viewBox = pageWidth * 3.5
    var svgScale = 3.5;
    var svgW = pageWidthMm * svgScale;
    var svgH = pageHeightMm * svgScale;
    // Target: 300 DPI
    var pxW = Math.round(pageWidthMm * PDF_RENDER_DPI / 25.4);
    var pxH = Math.round(pageHeightMm * PDF_RENDER_DPI / 25.4);

    var blob = new Blob([svgString], { type: 'image/svg+xml;charset=utf-8' });
    var url = URL.createObjectURL(blob);
    var img = new Image();
    img.onload = function() {
      var canvas = document.createElement('canvas');
      canvas.width = pxW;
      canvas.height = pxH;
      var ctx = canvas.getContext('2d');
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, pxW, pxH);
      ctx.drawImage(img, 0, 0, svgW, svgH, 0, 0, pxW, pxH);
      URL.revokeObjectURL(url);
      try {
        var pngUrl = canvas.toDataURL('image/png');
        resolve(pngUrl);
      } catch(e) {
        reject(new Error('Canvas toDataURL failed: ' + e.message));
      }
    };
    img.onerror = function() {
      URL.revokeObjectURL(url);
      reject(new Error('SVG image load failed'));
    };
    img.src = url;
  });
}

function readFileAsArrayBuffer(file) {
  return new Promise(function(resolve, reject) {
    var reader = new FileReader();
    reader.onload = function() { resolve(reader.result); };
    reader.onerror = function() { reject(reader.error); };
    reader.readAsArrayBuffer(file);
  });
}

// 用 Web Crypto 计算文件内容 SHA-256（小写十六进制）。
// 非安全上下文（如 file:// 直接打开）没有 crypto.subtle，返回空串退化为仅发票信息去重。
async function sha256BufferHex(buffer) {
  if (!(window.crypto && crypto.subtle)) return '';
  try {
    var digest = await crypto.subtle.digest('SHA-256', buffer);
    var b = new Uint8Array(digest), hex = '';
    for (var i = 0; i < b.length; i++) hex += (b[i] < 16 ? '0' : '') + b[i].toString(16);
    return hex;
  } catch (e) { return ''; }
}

async function loadXmlFromFile(file, id, name, size) {
  var xmlClient = await waitForGlobal('__xmlClient');
  var fileHash = await sha256BufferHex(await readFileAsArrayBuffer(file));
  var info = await xmlClient.parseXmlInvoice(file);
  if (!info.invoiceNo && !info.sellerName) {
    toast('无法识别的 XML 发票: ' + name);
    return null;
  }
  var fileObj = createFileObj({
    id: id,
    name: name,
    size: size,
    type: 'xml',
    previewUrl: '',
    img: null,
    ow: 0,
    oh: 0,
    fileHash: fileHash,
    _xmlInvoice: true
  });
  if (info.invoiceNo) fileObj.invoiceNo = info.invoiceNo;
  if (info.invoiceDate) fileObj.invoiceDate = info.invoiceDate;
  if (info.sellerName) fileObj.sellerName = info.sellerName;
  if (info.sellerTaxId) fileObj.sellerCreditCode = info.sellerTaxId;
  if (info.buyerName) fileObj.buyerName = info.buyerName;
  if (info.buyerTaxId) fileObj.buyerCreditCode = info.buyerTaxId;
  if (info.amountTax != null) fileObj.amountTax = info.amountTax;
  if (info.amountNoTax != null) fileObj.amountNoTax = info.amountNoTax;
  if (info.taxAmount != null) fileObj.taxAmount = info.taxAmount;
  if (info.invoiceType) fileObj.invoiceType = info.invoiceType;
  if (info.itemName) fileObj.itemName = info.itemName;
  if (info.remark) fileObj.invoiceRemark = info.remark;
  fileObj._pdfTextExtracted = true;
  return fileObj;
}

async function loadOfdFromFile(file, id, name, size) {
  var buffer = await readFileAsArrayBuffer(file);
  var fileHash = await sha256BufferHex(buffer);
  var ofdClient = await waitForGlobal('__ofdClient');
  var result = await ofdClient.parseOfdFromArrayBuffer(buffer);
  var previewUrl = await svgToPngDataUrl(result.svg, result.pageWidth, result.pageHeight);
  var pxW = Math.round(result.pageWidth * PDF_RENDER_DPI / 25.4);
  var pxH = Math.round(result.pageHeight * PDF_RENDER_DPI / 25.4);
  var fileObj = createFileObj({
    id: id,
    name: name,
    size: size,
    type: 'ofd',
    previewUrl: previewUrl,
    img: null,
    ow: pxW,
    oh: pxH,
    renderDpi: PDF_RENDER_DPI,
    fileHash: fileHash
  });
  var info = result.invoiceInfo || {};
  if (info.invoiceNo) fileObj.invoiceNo = info.invoiceNo;
  if (info.invoiceDate) fileObj.invoiceDate = info.invoiceDate;
  if (info.sellerName) fileObj.sellerName = info.sellerName;
  if (info.sellerCreditCode) fileObj.sellerCreditCode = info.sellerCreditCode;
  if (info.sellerTaxId) fileObj.sellerCreditCode = info.sellerTaxId;
  if (info.buyerName) fileObj.buyerName = info.buyerName;
  if (info.buyerTaxId) fileObj.buyerCreditCode = info.buyerTaxId;
  if (info.amountTax != null) fileObj.amountTax = info.amountTax;
  if (info.amountNoTax != null) fileObj.amountNoTax = info.amountNoTax;
  if (info.taxAmount != null) fileObj.taxAmount = info.taxAmount;
  if (info.invoiceType) fileObj.invoiceType = info.invoiceType;
  if (info.itemName) fileObj.itemName = info.itemName;
  if (info.remark) fileObj.invoiceRemark = info.remark;
  fileObj._ofdSvg = result.svg;
  fileObj._ofdPageWidth = result.pageWidth;
  fileObj._ofdPageHeight = result.pageHeight;
  fileObj._pdfTextExtracted = true;
  return fileObj;
}

var _pdfMissingFontToastShown = false;  // 防止批量加载时反复弹 toast

async function loadPdfFromFile(file, id, name, size) {
  var buffer = await readFileAsArrayBuffer(file);
  var fileHash = await sha256BufferHex(buffer);
  var srcBuffer = buffer.slice(0);
  var idb = await waitForGlobal('__idb');
  var pdfClient = await waitForGlobal('__pdfClient');
  await idb.putFile(id, name, file.type || 'application/pdf', buffer);
  var loaded = await pdfClient.loadPdfConcurrent(buffer);
  var results = [];
  var hadMissingFontInBatch = false;
  for (var p = 0; p < loaded.pages.length; p++) {
    var pg = loaded.pages[p];
    var fileObj = createFileObj({
      id: id + '_p' + (p + 1),
      name: loaded.pages.length > 1 ? name.replace(/\.pdf$/i, '') + '_第' + (p + 1) + '页.pdf' : name,
      size: size,
      type: 'pdf',
      previewUrl: pg.previewUrl,
      img: null,
      ow: pg.width || 0,
      oh: pg.height || 0,
      renderDpi: pg.renderDpi || PDF_RENDER_DPI,
      srcPdfBytes: srcBuffer,
      srcPageIndex: p,
      srcPageWidthPt: pg.pdfWidthPt || 0,
      srcPageHeightPt: pg.pdfHeightPt || 0,
      fileHash: fileHash
    });
    // 同一次加载拆出的多页属于同一个文件实体（共享哈希，不能互相判重）
    fileObj._batchId = id;
    // 补画的文字只存在于位图预览里：导出/打印必须走位图，否则又会嵌回缺字的源页
    if (pg.rawFallback) fileObj._forceRaster = true;

    // ---- 字体未嵌入检测（如 12306 铁路电子客票）----
    // pdf.js 依赖 ToUnicode CMap 做字形→Unicode 映射，字体未嵌入且无 ToUnicode 时
    // getTextContent() 返回空串，字段识别会全失败。这里检测并提示用户。
    var diag = pg.pdfTextResult && pg.pdfTextResult.textLayerDiagnostic;
    // 内容流兜底已还原出文字时不再告警：字段能正常识别，只是 pdf.js 画不出字形
    if (diag && diag.suspectMissingToUnicode && !pg.pdfTextResult.rawFallback) {
      fileObj._pdfTextMissingFonts = true;
      fileObj._pdfTextDiag = diag;
      hadMissingFontInBatch = true;
      console.warn('[PDF加载] 文字层缺失（字体未嵌入）:', name, diag);
    }

    if (pg.pdfTextResult && pg.pdfTextResult.hasTextLayer && pg.pdfTextResult.lines.length > 0) {
      if (typeof applyPdfTextResult === 'function') {
        applyPdfTextResult(fileObj, pg.pdfTextResult);
      }
    }
    fileObj._diagPage = buildPageDiag(pg.pdfTextResult);
    results.push(fileObj);
  }

  // 批量加载时只弹一次 toast
  if (hadMissingFontInBatch && !_pdfMissingFontToastShown) {
    _pdfMissingFontToastShown = true;
    toastHtml('<span style="font-weight:600">\u26A0 部分发票字体未嵌入</span><br>' +
      '<span style="font-size:12px;opacity:.9">字段无法自动识别（如 12306 电子客票），请手动填写金额/销售方/发票号</span>', 5000);
    setTimeout(function() { _pdfMissingFontToastShown = false; }, 6000);
  }

  return results;
}

async function loadImageFromFile(file, id, name, size, ext) {
  var fileHash = await sha256BufferHex(await readFileAsArrayBuffer(file));
  var dataUrl = await new Promise(function(resolve, reject) {
    var reader = new FileReader();
    reader.onload = function() { resolve(reader.result); };
    reader.onerror = function() { reject(reader.error); };
    reader.readAsDataURL(file);
  });
  var img = await new Promise(function(resolve, reject) {
    var i = new Image();
    i.onload = function() { resolve(i); };
    i.onerror = reject;
    i.src = dataUrl;
  });
  return createFileObj({
    id: id, name: name, size: size, type: ext,
    previewUrl: dataUrl, img: img,
    ow: img.naturalWidth, oh: img.naturalHeight,
    fileHash: fileHash
  });
}

async function loadFileFromFile(file) {
  var name = file.name;
  var size = file.size;
  var ext = (name.split('.').pop() || '').toLowerCase();
  var id = 'f' + Date.now() + Math.random().toString(36).slice(2);

  try {
    if (ext === 'pdf') {
      return await loadPdfFromFile(file, id, name, size);
    }
    if (['jpg','jpeg','png','bmp','webp','gif'].indexOf(ext) >= 0) {
      return await loadImageFromFile(file, id, name, size, ext);
    }
    if (ext === 'ofd' || ext === 'ofx') {
      return await loadOfdFromFile(file, id, name, size);
    }
    if (ext === 'xml') {
      return await loadXmlFromFile(file, id, name, size);
    }
    toast('不支持的格式: ' + ext);
    return null;
  } catch (e) {
    console.error('loadFileFromFile error:', name, e);
    toast('加载失败: ' + name);
    return null;
  }
}

// Drag & Drop (browser native)
function handleDragOver(e) { e.preventDefault(); e.stopPropagation(); document.getElementById('dropZone').classList.add('drag-over'); }
function handleDragLeave(e) { e.preventDefault(); e.stopPropagation(); document.getElementById('dropZone').classList.remove('drag-over'); }
async function handleDrop(e) {
  e.preventDefault(); e.stopPropagation();
  document.getElementById('dropZone').classList.remove('drag-over');
  if (e.dataTransfer.files && e.dataTransfer.files.length) {
    try {
      await processFileList(Array.from(e.dataTransfer.files));
    } catch(err) {
      toast('加载失败: ' + String(err));
    }
  }
}

// =====================================================
// File list management
// =====================================================
var TYPE_FILTER_LABELS = { special: '专票', plain: '普票', ticket: '车票', toll: '通行费', medical: '医疗', nontax: '非税', other: '其他' };
var FORMAT_FILTER_LABELS = { pdf: 'PDF', ofd: 'OFD', image: '图片', xml: 'XML' };

// 发票类型归一化：把各来源的原始类型串收敛成可比较的短标签
// 「电子发票(普通发票)」「增值税普通发票」「普通发票」→ 普票；含「专用」→ 专票；
// 含「非税」→ 非税票据（XML/OFD 财政票据的 invoiceType 直读，无 OCR 文本可用）
function normalizeInvoiceType(raw) {
  if (!raw) return '';
  var s = String(raw).replace(/\s/g, '');
  if (s.indexOf('专用') >= 0) return '专票';
  if (s.indexOf('普通') >= 0) return '普票';
  if (s.indexOf('非税') >= 0) return '非税票据';
  return s;
}

// 「发票类型」单一真源：分类标记（通行费 / 车票 / 非税票据）优先，其次结构化类型
// （XML / OFD 解析、PDF 文字层识别结果），最后兜底「发票」。
// 分类标记优先是必须的：通行费发票、车票也有专普属性，但它们按类别单独排版，
// 若让专普信息抢先，通行费发票会从「通行费发票」退化成「普票」。
// 不再写死「增值税发票」—— 那会让普通发票在汇总表里看起来像专票（issue #35）
function resolveInvoiceType(f) {
  if (!f) return '';
  if (f._isToll) return '通行费发票';
  if (f._isTicket) return f.sellerName || '车票'; // sellerName 存车票标签
  if (f._isMedical) return '医疗收费票据';
  if (f._ocrText && /非税/.test(f._ocrText)) return '非税票据';
  if (f.invoiceType) return normalizeInvoiceType(f.invoiceType);
  return '发票';
}

// 统一票种 chip：所有发票类型共用同一形状、按类型配色
// （专票金 / 普票灰 / 通行费青 / 车票蓝 / 非税紫）；无类型信息（兜底「发票」）
// 与无法归类的原始串（如「电子发票」）不渲染。缩略图徽章仍留给文件格式
function typeChipHtml(f) {
  var t = resolveInvoiceType(f);
  if (!t || t === '发票') return '';
  var cls = '', label = t, raw = '';
  if (t === '专票') { cls = ' special'; raw = f.invoiceType || ''; }
  else if (t === '普票') { raw = f.invoiceType || ''; }
  else if (t === '通行费发票') { cls = ' toll'; label = '通行费'; raw = f.invoiceType || ''; }
  else if (t === '非税票据') { cls = ' nontax'; label = '非税'; }
  else if (t === '医疗收费票据') { cls = ' medical'; label = '医疗'; }
  else if (f._isTicket) { cls = ' ticket'; } // 车票：sellerName 存标签全文
  else return '';
  return '<span class="vat-badge' + cls + '" title="识别到的票种：' + escHtml(raw || t) + '">' + escHtml(label) + '</span>';
}

// 医疗票附件徽章：同文件 PDF 的收费明细长页已自动排除打印，在汇总页上留痕
function detailBadgeHtml(f) {
  if (!f._medDetailCount) return '';
  return '<span class="vat-badge detail" title="同文件的收费明细长页已作为附件排除，未参与排版/统计">附' + f._medDetailCount + '页明细</span>';
}

// 销售方徽章：恒为灰色（类型信息全部由票种 chip 表达，不再靠变色）；
// 车票不渲染——其 sellerName 存的是车票标签，由票种 chip 展示
function sellerBadgeHtml(f, withTaxId) {
  if (!f.sellerName || f._isTicket) return '';
  var title = withTaxId ? ' title="' + escHtml(f.sellerCreditCode || f.sellerName) + '"' : '';
  return '<span class="seller-badge"' + title + '>' + escHtml(f.sellerName) + '</span>';
}

// 列表项销售方行内容 = 票种 chip + 附件徽章 + 销售方徽章（皆空返回空串，整行不渲染）
function sellerRowHtml(f, withTaxId) {
  return typeChipHtml(f) + detailBadgeHtml(f) + sellerBadgeHtml(f, withTaxId);
}

// 文件格式标签：jpeg 统一显示 jpg（缩略图徽章用）
function fileFormatLabel(f) {
  return f.type === 'jpeg' ? 'jpg' : String(f.type || '');
}

// 筛选区折叠：默认收起节省侧边栏垂直空间，摘要行仍实时反映激活的筛选
function toggleFilterPanel() {
  S.filterCollapsed = !S.filterCollapsed;
  syncFilterPanel();
  saveSettings();
}

function syncFilterPanel() {
  var sec = document.getElementById('filterSection');
  if (sec) sec.classList.toggle('open', !S.filterCollapsed);
}

function updateFilterSummary() {
  var parts = [];
  if (S.fileFilter === 'duplicates') parts.push('重复');
  else if (S.printedFilter === 'unprinted') parts.push('未打印');
  else if (S.printedFilter === 'printed') parts.push('已打印');
  if (S.typeFilter !== 'all') parts.push(TYPE_FILTER_LABELS[S.typeFilter] || S.typeFilter);
  if (S.formatFilter !== 'all') parts.push(FORMAT_FILTER_LABELS[S.formatFilter] || S.formatFilter);
  var el = document.getElementById('filterSummary');
  if (el) el.textContent = parts.join(' · ');
  var clearBtn = document.getElementById('filterClearBtn');
  if (clearBtn) clearBtn.classList.toggle('hidden', !parts.length);
}

function clearAllFilters(e) {
  e.stopPropagation();
  S.fileFilter = 'all';
  S.printedFilter = 'all';
  S.typeFilter = 'all';
  S.formatFilter = 'all';
  syncFilterButtons();
  syncTypeFilterButtons();
  syncFormatFilterButtons();
  updateFilterSummary();
  applyFilterSelection();
  renderFileList();
  updatePdfBtn();
  updateSummaryBtn();
}

function setPrintedFilter(filter) {
  S.printedFilter = filter;
  S.fileFilter = 'all';
  syncFilterButtons();
  updateFilterSummary();
  applyFilterSelection();
  renderFileList();
  updatePdfBtn();
  updateSummaryBtn();
}

// 按 S.fileFilter / S.printedFilter 统一同步筛选按钮高亮（仅状态行）
function syncFilterButtons() {
  var active = S.fileFilter === 'duplicates' ? 'duplicates' : S.printedFilter;
  document.querySelectorAll('#printFilterBar .pf-btn').forEach(function(b) {
    b.classList.toggle('pf-active', b.dataset.filter === active);
  });
}

function setFileFilter(filter) {
  if (filter === 'duplicates') { selectDuplicateExtras(); return; }
  S.fileFilter = 'all';
  syncFilterButtons();
  updateFilterSummary();
  applyFilterSelection();
  renderFileList();
  updatePdfBtn();
  updateSummaryBtn();
}

// 类型/格式/状态筛选 = 分批打印工作流维度：切换即切换工作批次，
// 全部非重复筛选的勾选集合 = 当前筛选结果（切换即自动勾选可见项、取消不可见项），
// 右侧预览随之只显示当前筛选结果，避免筛选车票打完后切到发票时残留勾选把车票再打一遍。
// 「重复」筛选除外：它有自己的勾选语义（只勾选每组第一份之后的可靠重复），由 selectDuplicateExtras 接管。
function selectFilteredOnly() {
  var n = 0;
  S.files.forEach(function(f) {
    if (f._loading) return;
    f.checked = !f._placeholder && !isFileHidden(f);
    if (f.checked) n++;
  });
  updatePreview();
  return n;
}

function applyFilterSelection() {
  var n = selectFilteredOnly();
  toast(n ? '已自动勾选当前筛选结果 ' + n + ' 张' : '当前筛选无结果');
}

function setTypeFilter(t) {
  if (S.typeFilter === t) return;
  S.typeFilter = t;
  syncTypeFilterButtons();
  updateFilterSummary();
  applyFilterSelection();
  renderFileList();
  updatePdfBtn();
  updateSummaryBtn();
}

function syncTypeFilterButtons() {
  var active = S.typeFilter;
  document.querySelectorAll('#typeFilterBar .pf-btn').forEach(function(b) {
    b.classList.toggle('pf-active', b.dataset.type === active);
  });
}

// 与票种 chip 共用 resolveInvoiceType 单一真源：非税/专票/普票对 XML/OFD/PDF 文字层
// 等非 OCR 来源同样生效；车票/通行费直判分类标记（resolve 对车票返回的是标签全文）。
// 「其他」= 列表上不渲染票种 chip 的文件（完全未识别 + 识别了但无法归专普的粗粒度串）
function isTypeMatch(f) {
  switch (S.typeFilter) {
    case 'ticket': return !!f._isTicket;
    case 'toll': return !!f._isToll;
    case 'medical': return !!f._isMedical;
    case 'nontax': return resolveInvoiceType(f) === '非税票据';
    case 'special': return resolveInvoiceType(f) === '专票';
    case 'plain': return resolveInvoiceType(f) === '普票';
    case 'other':
      if (f._isTicket || f._isToll || f._isMedical) return false;
      var t = resolveInvoiceType(f);
      return t !== '专票' && t !== '普票' && t !== '非税票据';
    default: return true; // 旧配置残留的 'vat' 等未知值按全部处理
  }
}

function setFormatFilter(t) {
  if (S.formatFilter === t) return;
  S.formatFilter = t;
  syncFormatFilterButtons();
  updateFilterSummary();
  applyFilterSelection();
  renderFileList();
  updatePdfBtn();
  updateSummaryBtn();
}

function syncFormatFilterButtons() {
  var active = S.formatFilter;
  document.querySelectorAll('#formatFilterBar .pf-btn').forEach(function(b) {
    b.classList.toggle('pf-active', b.dataset.format === active);
  });
}

// 格式判定基于 fileObj.type（扩展名）：pdf/ofd/xml 为专属值，
// 其余非空扩展名（jpeg/png/webp/heic/bmp...）均视为图片
function isFormatMatch(f) {
  switch (S.formatFilter) {
    case 'pdf': return f.type === 'pdf';
    case 'ofd': return f.type === 'ofd';
    case 'xml': return f.type === 'xml' || !!f._xmlInvoice;
    case 'image': return !!f.type && f.type !== 'pdf' && f.type !== 'ofd' && f.type !== 'xml';
    default: return true;
  }
}

// 文件在列表中是否隐藏（类型/格式/状态三维筛选合并判定）：
// renderFileList 全量渲染与 updateFileItem 单项更新共用，识别完成改写类型标记后可见性即时重算
function isFileHidden(f) {
  if (!isTypeMatch(f) || !isFormatMatch(f)) return true;
  if (S.fileFilter === 'duplicates') return !f._dup;
  if (S.printedFilter === 'printed') return !f._printed;
  if (S.printedFilter === 'unprinted') return f._printed;
  return false;
}

function getFilteredFiles() {
  var files = S.files;
  if (S.typeFilter !== 'all') files = files.filter(isTypeMatch);
  if (S.formatFilter !== 'all') files = files.filter(isFormatMatch);
  if (S.fileFilter === 'duplicates') return files.filter(function(f) { return f._dup; });
  if (S.printedFilter === 'all') return files;
  return files.filter(function(f) {
    if (S.printedFilter === 'printed') return f._printed;
    if (S.printedFilter === 'unprinted') return !f._printed;
    return true;
  });
}

// 生成发票去重key：优先发票号，回退到 销售方+含税金额+日期（针对重复下载被改名的文件）
function getDupKey(f) {
  if (f.invoiceNo) return 'no:' + String(f.invoiceNo).replace(/\s+/g, '').trim().toUpperCase();
  if (f.sellerName && f.amountTax > 0) {
    return 'sum:' + String(f.sellerName).replace(/\s+/g, '').toUpperCase() + '|' + Number(f.amountTax).toFixed(2) + '|' + String(f.invoiceDate || '').replace(/\D/g, '');
  }
  return null;
}

// 文件去重实体 id：单文件一个实体；一份 PDF 拆出的所有页共享同一次加载的批次 id，
// 视为同一个文件实体（多页不能互相判重，整份文件被复制时整批删除）。
function getFileEntityId(f) {
  return f._batchId ? 'pdf:' + f._batchId : f.id;
}

// 标记重复项（issue #73 文件哈希字节级去重，与发票信息去重互补）：
//   1. 发票信息去重：同 key（no: 发票号 / sum: 销方+金额+日期）出现多次 → 重复
//   2. 文件内容去重：_fileHash 相同的文件实体出现多个 → 重复（不依赖识别是否成功）
// 每组第一份（按 S.files 顺序）保留，其余副本满足“可靠”条件时置 _dupDrop 供删除/勾选；
// sum: 疑似组只置 _dup 与 _dupSuspect，不自动删。
function updateDuplicateMarks() {
  var counts = {}, firstFid = {};
  for (var i = 0; i < S.files.length; i++) {
    var f = S.files[i];
    if (f._placeholder || f._loading) continue;
    var k = getDupKey(f);
    if (!k) continue;
    counts[k] = (counts[k] || 0) + 1;
    if (!firstFid[k]) firstFid[k] = f.id;
  }
  // 文件级计数：同一文件实体只算一次（多页 PDF 各页共享 _fileHash 与批次 id）
  var hashCounts = {}, firstEntity = {}, seenEntity = {};
  for (var i = 0; i < S.files.length; i++) {
    var f = S.files[i];
    if (f._placeholder || f._loading || !f._fileHash) continue;
    var eid = getFileEntityId(f);
    if (seenEntity[eid]) continue;
    seenEntity[eid] = true;
    hashCounts[f._fileHash] = (hashCounts[f._fileHash] || 0) + 1;
    if (!firstEntity[f._fileHash]) firstEntity[f._fileHash] = eid;
  }
  for (var i = 0; i < S.files.length; i++) {
    var f = S.files[i];
    if (f._placeholder || f._loading) {
      f._dup = false; f._dupDrop = false; f._dupSuspect = false;
      continue;
    }
    var k = getDupKey(f);
    var dupKey = !!k && counts[k] > 1;
    var dupHash = !!f._fileHash && hashCounts[f._fileHash] > 1;
    f._dup = dupKey || dupHash;
    var drop = false, suspect = false;
    if (dupKey) {
      if (k.indexOf('no:') === 0) drop = firstFid[k] !== f.id;
      else suspect = firstFid[k] !== f.id;
    }
    if (dupHash && firstEntity[f._fileHash] !== getFileEntityId(f)) drop = true;
    f._dupDrop = drop;
    f._dupSuspect = suspect && !drop;
  }
  var dupCount = S.files.filter(function(f) { return f._dup; }).length;
  var dupEl = document.getElementById('duplicateCount');
  if (dupEl) dupEl.textContent = dupCount ? '(' + dupCount + ')' : '';
}

// 删除重复组中除第一份外的副本。可靠重复 = no: 发票号相同 或 文件内容哈希相同
// （_dupDrop，updateDuplicateMarks 计算）；sum:（同销售方+金额+日期）疑似重复
// 可能是同日同额的两张真发票，只标记不删除，交由人工勾选处理。
// 无 key、加载骨架一律不动。
// silent=true 为自动去重路径（识别完成后），删除后仍会 toast 告知用户。
function removeDuplicates(silent) {
  updateDuplicateMarks();
  var removed = 0;
  var active = _activeFileIdx >= 0 ? S.files[_activeFileIdx] : null;
  S.files = S.files.filter(function(f) {
    if (f._placeholder || f._loading || !f._dupDrop) return true;
    removed++;
    return false;
  });
  _activeFileIdx = active ? S.files.indexOf(active) : -1;
  updateDuplicateMarks();
  if (!silent) {
    S.fileFilter = 'all';
    S.printedFilter = 'all';
    syncFilterButtons();
    updateFilterSummary();
    selectFilteredOnly();
    renderFileList(); updatePreview(); updatePdfBtn(); updateSummaryBtn();
    toast(removed ? '已删除 ' + removed + ' 个重复项，保留每组第一份' : '未发现可删除的重复项');
  } else if (removed) {
    toast('已自动去重：删除 ' + removed + ' 个重复项（每组保留第一份）');
  }
  return removed;
}

// 一键勾选每组第一份之后的重复项，配合删除按钮安全去重。
// 可靠重复（发票号相同，或文件内容哈希相同）勾选除首份外的副本；
// sum:（同销售方+金额+日期）疑似重复只保留 ⚠ 标记供人工核对——同日同销售方同金额的
// 两张真发票会被误判，不能自动勾选删除。
// 注意：此操作会覆盖用户原有勾选，toast 中明确提示。
function selectDuplicateExtras() {
  updateDuplicateMarks();
  if (!S.files.some(function(f) { return f._dup; })) {
    toast('未发现重复项');
    return 0;
  }
  var selected = 0;
  var suspected = 0;
  S.files.forEach(function(f) {
    if (f._placeholder || f._loading || !f._dup) {
      f.checked = false;
      return;
    }
    f.checked = !!f._dupDrop;
    if (f._dupDrop) selected++;
    else if (f._dupSuspect) suspected++;
  });
  S.fileFilter = 'duplicates';
  S.printedFilter = 'all';
  syncFilterButtons();
  updateFilterSummary();
  renderFileList();
  if (selected) {
    toast('已覆盖原有勾选：选中 ' + selected + ' 个重复项（每组保留第一份），点击删除按钮即可去重' +
      (suspected ? '；另有 ' + suspected + ' 个疑似重复仅标记 ⚠，请人工核对' : ''));
  } else {
    toast('未发现可靠重复' + (suspected ? '；' + suspected + ' 个疑似重复（同销售方+金额+日期）仅标记 ⚠，请人工核对' : ''));
  }
  return selected;
}

function renderFileList() {
  updateDuplicateMarks();
  var list = document.getElementById('fileList');
  var scrollTop = list.scrollTop;
  var filtered = getFilteredFiles();
  var sel = filtered.filter(function(f) { return f.checked; }).length;
  document.getElementById('fileCount').textContent = filtered.length + ' 张，已选 ' + sel;
  var summaryEl = document.getElementById('amountSummary');
  if (!S.files.length) { list.innerHTML = ''; if (summaryEl) summaryEl.style.display = 'none'; updateAmountSummary(); return; }
  if (summaryEl) summaryEl.style.display = 'flex';

  // Snapshot and clear new-file IDs so animation only plays once
  var currentNewIds = _newFileIds;
  _newFileIds = {};

  var grid = S.fileView === 'grid';
  list.classList.toggle('grid', grid);

  list.innerHTML = S.files.map(function(f, i) {
    var cls = 'file-item';
    if (currentNewIds[f.id]) cls += ' entering';
    if (f._loading) cls += ' loading-item';
    if (i === _activeFileIdx) cls += ' active-item';
    var hidden = isFileHidden(f);
    var hideStyle = hidden ? ' style="display:none"' : '';
    if (grid) {
      var gcb = f.copies > 1 ? '<span class="copy-badge">' + f.copies + '份</span>' : '';
      var grb = f.rotation ? '<span class="rot-badge">' + f.rotation + '°</span>' : '';
      var gdupb = f._dup ? '<span class="dup-badge" title="检测到重复发票">⚠</span>' : '';
      var gab = buildAmtBadge(f);
      var gpd = f._printed ? '<span class="printed-dot" title="已打印">✓</span>' : '';
      var gsize = '<span class="card-size" title="文件大小">' + fmtSize(f.size) + '</span>';
      var gsellerInner = sellerRowHtml(f, false);
      var gseller = gsellerInner ? '<div class="card-seller"' + (f.sellerName ? ' title="' + escHtml(f.sellerName) + '"' : '') + '>' + gsellerInner + '</div>' : '';
      var gthumb = f._loading ? '' : (f.previewUrl ? '<img src="' + escHtml(f.previewUrl) + '">' : (f._xmlInvoice ? '<div class="xml-placeholder"><span class="xml-icon">XML</span>' + (f.invoiceNo ? '<span class="xml-no">' + escHtml(f.invoiceNo.slice(-4)) + '</span>' : '') + '</div>' : '\uD83D\uDCC4'));
      var gtype = f.type === 'jpeg' ? 'jpg' : escHtml(f.type);
      var gacts = '';
      if (!f._loading) {
        gacts = '<button class="ib card-ib' + (i === 0 ? ' disabled' : '') + '" onclick="moveFile(' + i + ',-1)" title="上移">\u25B2</button>' +
          '<button class="ib card-ib' + (i === S.files.length - 1 ? ' disabled' : '') + '" onclick="moveFile(' + i + ',1)" title="下移">\u25BC</button>' +
          '<button class="ib card-ib" onclick="rotFile(' + i + ')" title="旋转90°">\u21BB</button>' +
          '<button class="ib card-ib danger" onclick="rmFile(' + i + ')" title="删除">\u2715</button>';
      } else {
        gacts = '<button class="ib card-ib danger" onclick="rmFile(' + i + ')" title="删除">\u2715</button>';
      }
      return '<div class="' + cls + ' file-card" data-idx="' + i + '"' + hideStyle + ' onclick="clickFileItem(' + i + ',event)" ondblclick="openInvModal(' + i + ')">' +
        '<div class="file-thumb">' + gthumb + '<div class="type-badge">' + gtype + '</div>' +
        '<div class="file-check ' + (f.checked ? 'checked' : '') + '" onclick="togCheck(' + i + ')"></div>' +
        '<div class="card-actions">' + gacts + '</div></div>' +
        '<div class="card-name" title="' + escHtml(f.name) + '">' + escHtml(f.name) + '</div>' +
        gseller +
        '<div class="card-meta">' + gpd + gab + gcb + grb + gdupb + gsize + '</div></div>';
    }
    var cb = f.copies > 1 ? '<span class="copy-badge">' + f.copies + '份</span>' : '';
    var rb = f.rotation ? '<span class="rot-badge">' + f.rotation + '°</span>' : '';
    var dupb = f._dup ? '<span class="dup-badge" title="检测到重复发票：点击左上角「重复」筛选可一键勾选删除">⚠重复</span>' : '';
    var ab = buildAmtBadge(f);
    var sellerInner = sellerRowHtml(f, true);
    var sellerRow = sellerInner ? '<div class="file-seller"' + (f.sellerName ? ' title="' + escHtml(f.sellerName) + '"' : '') + '>' + sellerInner + '</div>' : '';
    // XSS FIX: escHtml(f.name) in both title and display text
    // XSS FIX: escHtml(f.previewUrl) in img src, escHtml(f.type) in type-badge
    var safePreviewUrl = escHtml(f.previewUrl || '');
    var typeBadgeText = f.type === 'jpeg' ? 'jpg' : escHtml(f.type);
    var thumbContent = f._loading ? '' : (f.previewUrl ? '<img src="' + safePreviewUrl + '">' : (f._xmlInvoice ? '<div class="xml-placeholder"><span class="xml-icon">XML</span>' + (f.invoiceNo ? '<span class="xml-no">' + escHtml(f.invoiceNo.slice(-4)) + '</span>' : '') + '</div>' : '\uD83D\uDCC4'));
    var pd = f._printed ? '<span class="printed-dot" title="已打印">✓</span>' : '';
    // 元徽章按重要性从左到右排：金额 > 份数 > 旋转 > 重复 > 文件大小
    // （.file-meta-left 溢出时裁掉右侧，金额徽章必须靠前，同步桌面版 issue #40）
    var metaActions = f._loading
      ? '<button class="ib danger" onclick="rmFile(' + i + ')">\u2715</button>'
      : '<div class="file-meta-left">' + pd + ab + cb + rb + dupb + '<span class="file-size">' + fmtSize(f.size) + '</span></div>' +
        '<div class="file-meta-sep"></div>' +
        '<div class="file-meta-right">' +
        '<button class="ib sort-btn' + (i === 0 ? ' disabled' : '') + '" onclick="moveFile(' + i + ',-1)" title="上移">\u25B2</button>' +
        '<button class="ib sort-btn' + (i === S.files.length - 1 ? ' disabled' : '') + '" onclick="moveFile(' + i + ',1)" title="下移">\u25BC</button>' +
        '<button class="ib" onclick="rotFile(' + i + ')" title="旋转90°">\u21BB</button><button class="ib danger" onclick="rmFile(' + i + ')">\u2715</button></div>';
    return '<div class="' + cls + '" data-idx="' + i + '" data-printed="' + (f._printed ? '1' : '0') + '"' + hideStyle + ' onclick="clickFileItem(' + i + ',event)" ondblclick="openInvModal(' + i + ')">' +
      '<div class="file-check ' + (f.checked ? 'checked' : '') + '" onclick="togCheck(' + i + ')"></div>' +
      '<div class="file-thumb">' + thumbContent + '<div class="type-badge">' + typeBadgeText + '</div></div>' +
      '<div class="file-info"><div class="file-name" title="' + escHtml(f.name) + '">' + escHtml(f.name) + '</div>' + sellerRow + '<div class="file-meta">' + metaActions + '</div></div>' +
    '</div>';
  }).join('');

  // Apply staggered animation delay for entering items
  var enteringItems = list.querySelectorAll('.file-item.entering');
  enteringItems.forEach(function(el, idx) {
    el.style.animationDelay = (idx * 30) + 'ms';
  });

  list.scrollTop = scrollTop;
  updateAmountSummary();
  syncSelectAllBtn();
}
function toggleFileView() {
  S.fileView = S.fileView === 'grid' ? 'list' : 'grid';
  syncFileViewBtn();
  saveSettings();
  renderFileList();
}
function syncFileViewBtn() {
  var btn = document.getElementById('fileViewBtn');
  if (!btn) return;
  var grid = S.fileView === 'grid';
  btn.innerHTML = grid ? ICONS.list : ICONS.grid;
  btn.title = grid ? '切换列表视图' : '切换缩略图视图';
}
function toggleCopyMenu() {
  var menu = document.getElementById('copyMenu');
  menu.classList.toggle('hidden');
}
function toggleSortMenu() {
  var menu = document.getElementById('sortMenu');
  menu.classList.toggle('hidden');
}
function sortByDate(dir) {
  document.getElementById('sortMenu').classList.add('hidden');
  if (!S.files.length) return;
  S.files.sort(function(a, b) {
    var da = _parseDate(a.invoiceDate);
    var db = _parseDate(b.invoiceDate);
    if (!da && !db) return 0;
    if (!da) return 1;
    if (!db) return -1;
    if (da < db) return -dir;
    if (da > db) return dir;
    return 0;
  });
  _activeFileIdx = -1;
  renderFileList();
  updatePreview();
}
// 按发票类型分组排序（同步桌面版 issue #40）：专票归一堆、普票归一堆，打印按列表顺序分批走
function sortByType() {
  document.getElementById('sortMenu').classList.add('hidden');
  if (!S.files.length) return;
  S.files.sort(function(a, b) { return _invoiceTypeRank(a) - _invoiceTypeRank(b); });
  _activeFileIdx = -1;
  renderFileList();
  updatePreview();
}
// 类型分组次序：专票 → 普票 → 通行费 → 医疗 → 非税 → 车票 → 其他（未识别）
function _invoiceTypeRank(f) {
  var t = resolveInvoiceType(f);
  if (t === '专票') return 0;
  if (t === '普票') return 1;
  if (t === '通行费发票') return 2;
  if (t === '医疗收费票据') return 3;
  if (t === '非税票据') return 4;
  if (f._isTicket) return 5;
  return 6;
}
function _parseDate(s) {
  if (!s || typeof s !== 'string') return null;
  var m = s.match(/(\d{4})[^\d]*(\d{1,2})[^\d]*(\d{1,2})/);
  if (!m) return null;
  var d = new Date(parseInt(m[1]), parseInt(m[2]) - 1, parseInt(m[3]));
  if (isNaN(d.getTime())) return null;
  return d;
}
function setAllCopies(e, n) {
  e.stopPropagation();
  var sel = S.files.filter(function(f) { return f.checked; });
  if (!sel.length) { toast('请先选择发票'); document.getElementById('copyMenu').classList.add('hidden'); return; }
  var selection = captureSlotSelection();
  sel.forEach(function(f) { f.copies = n; });
  document.getElementById('copyMenu').classList.add('hidden');
  refreshAfterCopiesChange(selection);
}
function togCheck(i) {
  if (S.files[i]._placeholder) return;
  var keep = captureSlotSelection();
  S.files[i].checked = !S.files[i].checked;
  reflowAfterListChange(keep);
}

// =====================================================
// 文件列表右键菜单 — 作用于被右键的单项，无需先勾选
// =====================================================
var _ctxIdx = -1;

function closeCtxMenu() {
  var m = document.getElementById('ctxMenu');
  if (m) m.classList.add('hidden');
}

function openFileContextMenu(e, idx) {
  _ctxIdx = idx;
  // 同步选中态：列表高亮 + 预览翻页定位到该项（不改变勾选状态）
  clickFileItem(idx, null, { autoCheck: false });
  var menu = document.getElementById('ctxMenu');
  // 单票调整组仅当该文件参与排版时可用（clickFileItem 已把 selectedSlot 定位到其首个槽位）
  _showSlotAdjGroup(S.selectedSlot >= 0 && !!getSelectedFileObj());
  // 先显示再测尺寸，右/下溢出时向内翻转
  menu.classList.remove('hidden');
  var rect = menu.getBoundingClientRect();
  var x = Math.min(e.clientX, window.innerWidth - rect.width - 4);
  var y = Math.min(e.clientY, window.innerHeight - rect.height - 4);
  menu.style.left = Math.max(0, x) + 'px';
  menu.style.top = Math.max(0, y) + 'px';
}

// 预览区槽位右键：右键即选中该槽位（与列表右键同步选中态的体验一致）
function openSlotContextMenu(e) {
  var slotEl = e.target.closest('.invoice-slot');
  var idx = parseInt(slotEl.dataset.slotIdx);
  if (isNaN(idx)) return false;
  var files = getActiveFiles();
  var settings = getSettings();
  var perPage = getPerPage(settings);
  var f = files[S.currentPage * perPage + idx];
  if (!f || f._placeholder) return false;
  selectSlot(idx);
  _ctxIdx = S.files.indexOf(f); // 统一菜单：份数/旋转/删除/复制同样按此文件操作
  _showSlotAdjGroup(true);
  var menu = document.getElementById('ctxMenu');
  menu.classList.remove('hidden');
  var rect = menu.getBoundingClientRect();
  var x = Math.min(e.clientX, window.innerWidth - rect.width - 4);
  var y = Math.min(e.clientY, window.innerHeight - rect.height - 4);
  menu.style.left = Math.max(0, x) + 'px';
  menu.style.top = Math.max(0, y) + 'px';
  return true;
}

function _showSlotAdjGroup(show) {
  var g = document.getElementById('ctxSlotAdjGroup');
  if (g) g.style.display = show ? '' : 'none';
}

function ctxSetCopies(n) {
  if (_ctxIdx < 0) return;
  var selection = captureSlotSelection();
  S.files[_ctxIdx].copies = n;
  closeCtxMenu();
  refreshAfterCopiesChange(selection);
}
function ctxRotate() { if (_ctxIdx >= 0) rotFile(_ctxIdx); closeCtxMenu(); }
function ctxDelete() { if (_ctxIdx >= 0) rmFile(_ctxIdx); closeCtxMenu(); }

// 预览区槽位右键动作（单票调整，同步桌面版 #33；菜单与列表右键统一，目标文件由 selectSlot/_ctxIdx 指向）
function ctxSlotReset() { closeCtxMenu(); resetSlotAdj(); }
function ctxSlotCenter() { closeCtxMenu(); setSlotAlignment('center', 'center'); }
function ctxSlotApplyAll() { closeCtxMenu(); applySlotAdjToAll(); }
function ctxSlotResetAll() { closeCtxMenu(); resetAllSlotAdj(); }

// 复制识别到的发票信息（非空字段逐行拼接）
function ctxCopyInfo() {
  if (_ctxIdx < 0) return;
  var f = S.files[_ctxIdx];
  closeCtxMenu();
  if (!f) return;
  var lines = [];
  function add(label, val) {
    if (val !== undefined && val !== null && String(val).trim() !== '') lines.push(label + '：' + String(val).trim());
  }
  add('发票类型', normalizeInvoiceType(f.invoiceType));
  add('发票号码', f.invoiceNo);
  add('开票日期', f.invoiceDate);
  add('购买方', f.buyerName);
  add('销售方', f.sellerName);
  add('金额（含税）', f.amountTax > 0 ? '¥' + f.amountTax.toFixed(2) : '');
  add('金额（不含税）', f.amountNoTax > 0 ? '¥' + f.amountNoTax.toFixed(2) : '');
  add('税额', f.taxAmount > 0 ? '¥' + f.taxAmount.toFixed(2) : '');
  if (!lines.length) { toast('该发票暂无识别信息，请先 OCR 或双击填写'); return; }
  var text = lines.join('\n');
  if (navigator.clipboard && navigator.clipboard.writeText) {
    navigator.clipboard.writeText(text).then(function() { toast('已复制发票信息', 2000); }).catch(function() { fallbackCopy(text, null); });
  } else {
    fallbackCopy(text, null);
  }
}

// =====================================================
// 诊断信息（对照桌面版「导出诊断信息」，issue #47）
// =====================================================
// 报告会被贴进 GitHub issue，任何用户原文（金额/名称/号码/文件名）都不能出现：
// 文本一律脱敏（汉字→汉 / 数字→9 / 字母→A / 空白→·，与桌面版
// invoice_engine::sanitize_text 一致），只保留结构、坐标与「有没有识别到」。
function sanitizeDiagText(s) {
  if (s == null) return '';
  var str = String(s);
  var out = '';
  for (var i = 0; i < str.length; i++) {
    var cp = str.charCodeAt(i);
    var ch = str[i];
    if ((cp >= 0x4E00 && cp <= 0x9FFF) || (cp >= 0x3400 && cp <= 0x4DBF) || (cp >= 0xF900 && cp <= 0xFAFF)) out += '汉';
    else if (/[0-9０-９]/.test(ch)) out += '9';
    else if (/[A-Za-zＡ-Ｚａ-ｚ]/.test(ch)) out += 'A';
    else if (/\s/.test(ch)) out += '·';
    else out += ch;
  }
  return out;
}

// 诊断摘要：仅固定词汇（布尔/枚举/计数，不含用户内容），因此不参与脱敏
// —— 否则「专票 / OFD / 有 / 无」这类枚举词会被打码
function buildDiagSummary(f) {
  var parts = [];
  parts.push('类型=' + (f._xmlInvoice ? 'XML数电票' : (resolveInvoiceType(f) || '未识别')));
  parts.push('票号=' + (f.invoiceNo ? '有' : '无'));
  parts.push('日期=' + (f.invoiceDate ? '有' : '无'));
  parts.push('销方=' + (f.sellerName ? '有' : '无'));
  parts.push('购方=' + (f.buyerName ? '有' : '无'));
  parts.push('金额=' + (f.amountTax > 0 ? '有' : '无'));
  parts.push('文字层=' + (f._diagPage ? (f._diagPage.lineCount ? '有' : '无') : '—'));
  parts.push('份数=' + (f.copies || 1));
  parts.push('旋转=' + (f.rotation || 0));
  return parts.join(' ');
}

// 每页文字层样本（诊断用）：只留字数/行数与前 40 个词的坐标
function buildPageDiag(res) {
  if (!res) return null;
  var words = [];
  var total = 0;
  (res.lines || []).forEach(function(line) {
    (line.words || []).forEach(function(w) {
      total++;
      if (words.length < 40) words.push({ text: w.text, x: w.x, y: w.y, w: w.w, h: w.h });
    });
  });
  return {
    textLen: (res.text || '').replace(/\s/g, '').length,
    lineCount: (res.lines || []).length,
    wordCount: total,
    raw: !!res.rawFallback,
    words: words
  };
}

function diagEnv() {
  var ua = navigator.userAgent || '';
  var m = ua.match(/(Edg|OPR|Chrome|Firefox|Version)\/(\d+)/);
  var name = m ? m[1] : 'unknown';
  var major = m ? m[2] : '?';
  var platform = (navigator.userAgentData && navigator.userAgentData.platform) || navigator.platform || '';
  return 'web · ' + name + ' ' + major + (platform ? ' · ' + platform : '');
}

// 结构化来源（XML/OFD）额外列出解析到的字段形态，值同样脱敏
function diagFieldLines(f) {
  var rows = [
    ['发票号码', f.invoiceNo],
    ['开票日期', f.invoiceDate],
    ['票种', f.invoiceType],
    ['销方名称', f.sellerName],
    ['销方税号', f.sellerCreditCode],
    ['购方名称', f.buyerName],
    ['购方税号', f.buyerCreditCode],
    ['不含税金额', f.amountNoTax ? f.amountNoTax.toFixed(2) : ''],
    ['税额', f.taxAmount ? f.taxAmount.toFixed(2) : ''],
    ['含税金额', f.amountTax ? f.amountTax.toFixed(2) : ''],
    ['项目名称', f.itemName],
    ['发票备注', f.invoiceRemark]
  ];
  return rows.map(function(r) {
    return '  ' + r[0] + ': ' + (r[1] ? sanitizeDiagText(r[1]) : '（无）');
  });
}

function buildDiagnosticsReport(f) {
  var out = [];
  out.push('发票酱 诊断报告');
  out.push('================');
  out.push('版本: ' + (APP_VERSION || '?') + ' (web 纯前端)');
  out.push('环境: ' + diagEnv());
  out.push('导出时间: ' + new Date().toLocaleString('zh-CN'));
  out.push('');
  out.push('说明: 报告已脱敏（汉字→汉 / 数字→9 / 字母→A / 空格→·），不含任何原文内容；');
  out.push('      数字、标点与坐标结构完整保留，用于定位渲染/识别问题。');
  out.push('');
  if (!f) {
    out.push('（未选中文件）');
  } else {
    out.push('【文件】' + sanitizeDiagText(f.name));
    out.push('大小: ' + (f.size / 1024).toFixed(1) + ' KB');
    out.push('格式: ' + (f.type || '?') + ' · ' + (f.ow || 0) + 'x' + (f.oh || 0) + 'px · ' + (f.renderDpi || PDF_RENDER_DPI) + 'dpi');
    out.push('识别摘要: ' + buildDiagSummary(f));
    if (f._pdfTextMissingFonts) out.push('字体: 未嵌入（pdf.js 无法渲染字形）');
    if (f._forceRaster) out.push('导出: 位图（文字由内容流兜底补画，源页缺字）');
    if (f._ofdSvg) out.push('来源: OFD（矢量转 PNG 预览）');
    if (f._xmlInvoice) out.push('来源: XML 数电票（无预览图，参与排版时按空白处理）');
    var pg = f._diagPage;
    if (pg) {
      out.push('[页] 文字层=' + (pg.lineCount ? '有' : '无') + ' 文本' + pg.textLen + '字 行' + pg.lineCount + ' 词' + pg.wordCount
        + (pg.raw ? ' 兜底=内容流(GBK)' : ''));
      pg.words.forEach(function(w) {
        out.push('  word "' + sanitizeDiagText(w.text) + '" x=' + w.x.toFixed(1) + ' y=' + w.y.toFixed(1)
          + ' w=' + w.w.toFixed(1) + ' h=' + w.h.toFixed(1));
      });
      if (pg.wordCount > pg.words.length) out.push('  …样本截断（最多 ' + pg.words.length + ' 词）');
    }
    if (f._xmlInvoice || f._ofdSvg) {
      out.push('解析字段:');
      out = out.concat(diagFieldLines(f));
    }
    var s = getSettings();
    out.push('排版: ' + s.paperW + 'x' + s.paperH + 'mm · ' + s.cols + 'x' + s.rows
      + ' · 适配=' + s.fitMode + ' · 全局旋转=' + s.globalRotation
      + ' · 裁剪白边=' + (s.trimWhite ? '开' : '关')
      + ' · 裁切线=' + (s.cutline ? '开' : '关')
      + ' · 页码=' + (s.pageNum ? '开' : '关'));
  }
  return out.join('\n');
}

function downloadDiagReport(text) {
  var d = new Date();
  function p2(n) { return String(n).padStart(2, '0'); }
  var name = '诊断报告_' + d.getFullYear() + p2(d.getMonth() + 1) + p2(d.getDate()) + '_' + p2(d.getHours()) + p2(d.getMinutes()) + '.txt';
  var blob = new Blob([text], { type: 'text/plain;charset=utf-8' });
  var a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = name;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(function() { URL.revokeObjectURL(a.href); }, 5000);
  toast('已下载 ' + name, 2500);
}

// 复制当前文件的脱敏诊断信息；剪贴板不可用（http/无权限）时退回下载文件
function ctxDiagnostics() {
  if (_ctxIdx < 0) return;
  var f = S.files[_ctxIdx];
  closeCtxMenu();
  if (!f) return;
  var text;
  try { text = buildDiagnosticsReport(f); } catch (e) { toast('生成诊断信息失败: ' + e); return; }
  if (navigator.clipboard && navigator.clipboard.writeText) {
    navigator.clipboard.writeText(text).then(function() {
      toast('已复制诊断信息（' + text.length + ' 字），可直接粘贴到 issue', 2600);
    }).catch(function() { downloadDiagReport(text); });
  } else {
    downloadDiagReport(text);
  }
}

// 右键分发：列表项/预览槽位弹自定义菜单（内容不同）；输入框保留原生菜单（复制/粘贴）；其余区域屏蔽浏览器默认菜单
document.addEventListener('contextmenu', function(e) {
  var item = e.target.closest('.file-item, .file-card');
  if (item) {
    var idx = parseInt(item.dataset.idx);
    var f = S.files[idx];
    if (f && !f._loading && !f._placeholder) {
      e.preventDefault();
      openFileContextMenu(e, idx);
      return;
    }
  }
  if (e.target.closest('.invoice-slot')) {
    e.preventDefault();
    if (openSlotContextMenu(e)) return;
  }
  var tag = e.target.tagName;
  if (tag === 'INPUT' || tag === 'TEXTAREA' || e.target.isContentEditable) return;
  e.preventDefault();
  closeCtxMenu();
});
var _fileListEl = document.getElementById('fileList');
if (_fileListEl) _fileListEl.addEventListener('scroll', closeCtxMenu);

// 当前筛选条件下可勾选的文件（全选/取消全选只作用于可见项，issue #27）
function getSelectableInView() {
  return getFilteredFiles().filter(function(f) { return !f._placeholder; });
}
function selectAll() { var keep = captureSlotSelection(); getSelectableInView().forEach(function(f) { f.checked = true; }); reflowAfterListChange(keep); }
function deselectAll() { var keep = captureSlotSelection(); getSelectableInView().forEach(function(f) { f.checked = false; }); reflowAfterListChange(keep); }
function toggleSelectAll() {
  var selectable = getSelectableInView();
  var all = selectable.length > 0 && selectable.every(function(f) { return f.checked; });
  if (all) deselectAll(); else selectAll();
}
function syncSelectAllBtn() {
  var btn = document.getElementById('selectAllBtn');
  if (!btn) return;
  var selectable = getSelectableInView();
  var all = selectable.length > 0 && selectable.every(function(f) { return f.checked; });
  btn.innerHTML = all ? ICONS.checkSquare : ICONS.square;
  btn.title = all ? '取消全选（仅当前筛选可见项）' : '全选（仅当前筛选可见项）';
}
function deleteSelected() {
  if (!S.files.some(function(f) { return f.checked; })) return;
  var active = _activeFileIdx >= 0 ? S.files[_activeFileIdx] : null;
  S.files = S.files.filter(function(f) { return !f.checked; });
  _activeFileIdx = active ? S.files.indexOf(active) : -1;
  // 预览里能选中的票必然是勾选状态，批量删除一定连带删掉它
  reflowAfterListChange(null);
}
// 列表增删 / 勾选 / 重排后统一收尾：槽位序号会整体挪动，选中必须按「文件对象」重定位，
// 沿用旧索引会指到别的票，接下来点删除 / 改份数就作用在错的发票上（选中票已不在排版里则清空）
function reflowAfterListChange(keep) {
  if (keep) refreshAfterCopiesChange(keep);
  else { setSelectedSlot(-1); renderFileList(); updatePreview(); }
  // 无票时 updatePreview 会提前返回，这里兜住工具条与单票调整面板
  updateAdjPanel();
  updatePdfBtn(); updateSummaryBtn();
}
function captureSlotSelection() {
  var f = getSelectedFileObj();
  if (!f) return null;
  var files = getActiveFiles();
  var pos = S.currentPage * getPerPage(getSettings()) + S.selectedSlot;
  var ordinal = 0;
  for (var i = 0; i < pos; i++) { if (files[i] === f) ordinal++; }
  return { file: f, ordinal: ordinal };
}
// 份数变动会重排展开序列：记住文件与第几份，不能沿用原槽位编号操作别的票。
function refreshAfterCopiesChange(selection) {
  if (selection) {
    var matches = [];
    getActiveFiles().forEach(function(f, i) { if (f === selection.file) matches.push(i); });
    if (matches.length) {
      var pos = matches[Math.min(selection.ordinal, matches.length - 1)];
      var perPage = getPerPage(getSettings());
      S.currentPage = Math.floor(pos / perPage);
      setSelectedSlot(pos % perPage);
    } else {
      setSelectedSlot(-1);
    }
  }
  renderFileList();
  updatePreview();
  if (S.selectedSlot >= 0) syncSidebarToSelectedSlot();
}
function rmFile(i) {
  var removed = S.files[i];
  var sel = getSelectedFileObj();
  var keep = (sel && sel !== removed) ? captureSlotSelection() : null;
  S.files.splice(i, 1);
  if (_activeFileIdx === i) _activeFileIdx = -1; else if (_activeFileIdx > i) _activeFileIdx--;
  reflowAfterListChange(keep);
}

// 医疗票明细页处理（幂等）：把「医疗收费明细」长页从列表移除（只留汇总首页），
// 在共享批次的主票上挂附件计数徽章，toast 明示排除行为。
// PDF 文字层完成后触发；_medDetailHandled 防空转。主票用 srcPdfBytes 引用分组 + srcPageIndex 排序。
function finalizeMedicalDetailPages(results) {
  if (!results || results.length === 0) return;
  var mainName = '', detailCount = 0;
  results.forEach(function(r) {
    if (!r._isMedicalDetail || r._medDetailHandled) return;
    var i = S.files.indexOf(r);
    if (i < 0) return;
    r._medDetailHandled = true;
    detailCount++;
    var main = null;
    // 同一 srcPdfBytes（同源 PDF）中的主票 = 首个非明细页
    if (r.srcPdfBytes) {
      var same = S.files.filter(function(o) { return o !== r && o.srcPdfBytes === r.srcPdfBytes && !o._isMedicalDetail; });
      same.sort(function(a, b) { return (a.srcPageIndex || 0) - (b.srcPageIndex || 0); });
      main = same[0] || null;
    }
    if (main) {
      main._medDetailCount = (main._medDetailCount || 0) + 1;
      mainName = main.name;
    }
    rmFile(i);
  });
  if (detailCount > 0) {
    updateDuplicateMarks();
    toast((mainName ? '“' + mainName + '”的' : '') + detailCount + ' 页收费明细已自动排除，仅保留汇总页');
  }
}
function rotFile(i) { S.files[i].rotation = (S.files[i].rotation + 90) % 360; renderFileList(); updatePreview(); }
// 旋转选中发票（浮动工具条入口，同步桌面版 #36；多选时批量旋转 #64）
function rotateSelected() {
  var targets = getSelectedSlotFileObjs();
  if (!targets.length) { toast('请先选中版面中的发票'); return; }
  targets.forEach(function(f) { f.rotation = (f.rotation + 90) % 360; });
  renderFileList();
  updatePreview();
  syncSlotToolbar();
}

// Click file item → navigate preview to the page containing this invoice
function clickFileItem(idx, event, opts) {
  // Ignore clicks on checkbox, sort buttons, and action buttons
  if (event && (event.target.closest('.file-check') || event.target.closest('.sort-btn') || event.target.closest('button'))) return;
  var f = S.files[idx];
  if (f._loading || f._placeholder) return;

  _activeFileIdx = idx;

  // Auto-check if unchecked so the file appears in preview
  // （opts.autoCheck=false：右键联动等场景只同步选中态，不改变勾选）
  if (!f.checked && (!opts || opts.autoCheck !== false)) {
    f.checked = true;
  }

  // Find which page this file is on
  var activeFiles = getActiveFiles();
  var perPage = getPerPage(getSettings());
  var activeIdx = -1;
  for (var i = 0; i < activeFiles.length; i++) {
    if (activeFiles[i].id === f.id) { activeIdx = i; break; }
  }
  if (activeIdx >= 0) {
    S.currentPage = Math.floor(activeIdx / perPage);
    setSelectedSlot(activeIdx % perPage);
    updatePreview();
  } else {
    // 不参与排版的文件（如 XML 数电票）：清除预览槽位选中态并刷新面板
    setSelectedSlot(-1);
    applySlotSelectionHighlight();
    updateAdjPanel();
  }

  updateActiveFileHighlight();
  renderFileList();
}

// Update sidebar highlight to match _activeFileIdx
function updateActiveFileHighlight() {
  var list = document.getElementById('fileList');
  if (!list) return;
  var items = list.querySelectorAll('.file-item');
  items.forEach(function(el, i) {
    el.classList.toggle('active-item', i === _activeFileIdx);
  });
}

// Sync _activeFileIdx with current preview page (called from updatePreview)
function syncActiveFileFromPage() {
  var activeFiles = getActiveFiles();
  var perPage = getPerPage(getSettings());
  var pageStart = S.currentPage * perPage;
  if (pageStart < activeFiles.length) {
    // 若当前 _activeFileIdx 已在当前页范围内,保持不变(用户点击列表项时不应被覆盖)
    if (_activeFileIdx >= 0) {
      var curFile = S.files[_activeFileIdx];
      var curActiveIdx = activeFiles.indexOf(curFile);
      if (curActiveIdx >= pageStart && curActiveIdx < pageStart + perPage) {
        return;
      }
    }
    var firstFileOnPage = activeFiles[pageStart];
    var newIdx = S.files.indexOf(firstFileOnPage);
    if (newIdx !== _activeFileIdx) {
      _activeFileIdx = newIdx;
      updateActiveFileHighlight();
    }
  }
}
// =====================================================
// File list sorting — move up / move down
// =====================================================
function moveFile(i, dir) {
  var target = i + dir;
  if (target < 0 || target >= S.files.length) return;
  var tmp = S.files[i];
  S.files[i] = S.files[target];
  S.files[target] = tmp;
  // Update active file index to follow the moved item
  if (_activeFileIdx === i) { _activeFileIdx = target; }
  else if (_activeFileIdx === target) { _activeFileIdx = i; }
  renderFileList();
  updatePreview();
  // Scroll to keep the moved item visible
  var list = document.getElementById('fileList');
  var items = list.querySelectorAll('.file-item');
  if (items[target]) items[target].scrollIntoView({ block: 'nearest' });
}

// =====================================================
// File list drag & drop sorting (#26)
// =====================================================
var _listDrag = null;
var _listDragBound = false;
var _listDragSuppressClick = false;
var _listDragHintShown = false;

// 单色 stroke 图标（16 基准，currentColor 跟随按钮色）——JS 动态按钮用
var ICONS = (function() {
  var a = 'viewBox="0 0 16 16" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"';
  return {
    search: '<svg ' + a + '><circle cx="7" cy="7" r="4.5"/><path d="m10.5 10.5 4 4"/></svg>',
    grid: '<svg ' + a + '><rect x="2" y="2" width="5" height="5" rx="1"/><rect x="9" y="2" width="5" height="5" rx="1"/><rect x="2" y="9" width="5" height="5" rx="1"/><rect x="9" y="9" width="5" height="5" rx="1"/></svg>',
    list: '<svg ' + a + '><path d="M5.5 4h8M5.5 8h8M5.5 12h8"/><path d="M2 4h.01M2 8h.01M2 12h.01"/></svg>',
    square: '<svg ' + a + '><rect x="2" y="2" width="12" height="12" rx="2"/></svg>',
    checkSquare: '<svg ' + a + '><rect x="2" y="2" width="12" height="12" rx="2"/><path d="m5.2 8.2 2 2 3.6-4"/></svg>'
  };
})();

// 列表拖拽排序仅在无筛选时启用：筛选态显示序 ≠ 底层序，拖拽会乱序
function canListDrag() { return S.fileFilter === 'all' && S.printedFilter === 'all' && S.typeFilter === 'all' && S.formatFilter === 'all'; }

function initListDrag() {
  if (_listDragBound) return;
  var list = document.getElementById('fileList');
  if (!list) return;
  _listDragBound = true;
  list.addEventListener('mousedown', onListMouseDown);
  // 拖拽松手后浏览器派发的合成 click 会误触选中/弹窗，capture 阶段吞掉一次
  document.addEventListener('click', function(e) {
    if (!_listDragSuppressClick) return;
    _listDragSuppressClick = false;
    e.stopPropagation();
    e.preventDefault();
  }, true);
}

function onListMouseDown(e) {
  if (e.button !== 0 || !canListDrag()) return;
  var itemEl = e.target.closest ? e.target.closest('#fileList .file-item') : null;
  if (!itemEl) return;
  // 勾选框/操作按钮区域保持原有点击行为，不启动拖拽
  if (e.target.closest('.file-check') || e.target.closest('button')) return;
  var idx = parseInt(itemEl.dataset.idx);
  if (isNaN(idx)) return;
  var f = S.files[idx];
  if (!f || f._loading) return;
  _listDrag = { itemEl: itemEl, idx: idx, startX: e.clientX, startY: e.clientY, moved: false, dropEl: null, dropIdx: -1, dropZone: '' };
  e.preventDefault();
  document.addEventListener('mousemove', onListMouseMove);
  document.addEventListener('mouseup', onListMouseUp);
}

function onListMouseMove(e) {
  if (!_listDrag) return;
  if (!_listDrag.moved) {
    var dx = e.clientX - _listDrag.startX;
    var dy = e.clientY - _listDrag.startY;
    if (Math.abs(dx) < 4 && Math.abs(dy) < 4) return;
    _listDrag.moved = true;
    _listDrag.itemEl.classList.add('dragging');
    showListDragHint();
  }
  e.preventDefault();
  updateListDropTarget(e);
}

function onListMouseUp(e) {
  if (!_listDrag) return;
  var d = _listDrag;
  _listDrag = null;
  document.removeEventListener('mousemove', onListMouseMove);
  document.removeEventListener('mouseup', onListMouseUp);
  d.itemEl.classList.remove('dragging');
  clearListDropTarget(d.dropEl);
  if (!d.moved) return;
  _listDragSuppressClick = true;
  setTimeout(function() { _listDragSuppressClick = false; }, 0);
  if (d.dropIdx >= 0 && d.dropIdx !== d.idx) {
    if (d.dropZone === 'before' || d.dropZone === 'after') {
      moveFileTo(d.idx, d.dropIdx, d.dropZone);
    } else {
      swapFiles(d.idx, d.dropIdx);
    }
  }
}

function findNearestListItem(x, y) {
  var best = null, bestD = Infinity;
  var items = document.querySelectorAll('#fileList .file-item');
  for (var i = 0; i < items.length; i++) {
    var r = items[i].getBoundingClientRect();
    var dx = Math.max(r.left - x, 0, x - r.right);
    var dy = Math.max(r.top - y, 0, y - r.bottom);
    var d = dx * dx + dy * dy;
    if (d < bestD) { bestD = d; best = items[i]; }
  }
  if (!best || bestD > 6400) return null;
  if (best.dataset.idx === undefined || parseInt(best.dataset.idx) === _listDrag.idx) return null;
  return best;
}

function updateListDropTarget(e) {
  var el = document.elementFromPoint(e.clientX, e.clientY);
  el = el && el.closest ? el.closest('.file-item') : null;
  if (el && !el.closest('#fileList')) el = null;
  var idx = el ? parseInt(el.dataset.idx) : -1;
  if (isNaN(idx)) idx = -1;
  if (idx < 0 || idx === _listDrag.idx) {
    var near = findNearestListItem(e.clientX, e.clientY);
    if (near) { el = near; idx = parseInt(el.dataset.idx); }
  }
  if (idx < 0) { el = null; idx = -1; }
  var zone = '';
  if (el) {
    var r = el.getBoundingClientRect();
    var ratio = (e.clientY - r.top) / (r.height || 1);
    // 相邻项不区分边缘/中间：顺位插入的结果和对调完全一样，近侧插入还是空操作（issue #70）
    zone = Math.abs(idx - _listDrag.idx) === 1 ? 'swap'
      : ratio < 0.25 ? 'before' : ratio > 0.75 ? 'after' : 'swap';
  }
  if (el === _listDrag.dropEl && zone === _listDrag.dropZone) return;
  clearListDropTarget(_listDrag.dropEl);
  _listDrag.dropEl = el;
  _listDrag.dropIdx = idx;
  _listDrag.dropZone = zone;
  if (!el) return;
  if (zone === 'swap') { el.classList.add('drop-target'); }
  else {
    el.classList.add('drop-insert');
    el.classList.add(zone === 'before' ? 'drop-at-start' : 'drop-at-end');
  }
}

function clearListDropTarget(el) {
  if (!el) return;
  el.classList.remove('drop-target', 'drop-insert', 'drop-at-start', 'drop-at-end');
}

function showListDragHint() {
  if (_listDragHintShown) return;
  _listDragHintShown = true;
  try {
    if (localStorage.getItem('ticketchan-list-drag-hint')) return;
    localStorage.setItem('ticketchan-list-drag-hint', '1');
  } catch (err) { return; }
  toast('拖到边缘松开 = 顺位插入，拖到中间松开 = 两张对调', 4000);
}

function swapFiles(ia, ib) {
  if (ia === ib || ia < 0 || ib < 0 || ia >= S.files.length || ib >= S.files.length) return;
  // 列表重排同样会让预览槽位换票：选中按对象重定位，别让工具条留在原槽位指向另一张
  var keep = captureSlotSelection();
  var tmp = S.files[ia]; S.files[ia] = S.files[ib]; S.files[ib] = tmp;
  if (_activeFileIdx === ia) { _activeFileIdx = ib; }
  else if (_activeFileIdx === ib) { _activeFileIdx = ia; }
  if (keep) refreshAfterCopiesChange(keep); else { renderFileList(); updatePreview(); }
  scrollToListItem(ib);
}

function moveFileTo(fromIdx, toIdx, zone) {
  if (fromIdx === toIdx || fromIdx < 0 || toIdx < 0 || fromIdx >= S.files.length || toIdx >= S.files.length) return;
  var a = S.files[fromIdx], b = S.files[toIdx];
  if (!a || !b || a === b) return;
  var keep = captureSlotSelection();
  S.files.splice(fromIdx, 1);
  var insertAt = zone === 'after' ? S.files.indexOf(b) + 1 : S.files.indexOf(b);
  S.files.splice(insertAt, 0, a);
  if (insertAt === fromIdx) return; // 落点即原位，顺序未变
  _activeFileIdx = S.files.indexOf(a);
  if (keep) refreshAfterCopiesChange(keep); else { renderFileList(); updatePreview(); }
  scrollToListItem(insertAt);
}

function scrollToListItem(idx) {
  var list = document.getElementById('fileList');
  if (!list) return;
  var items = list.querySelectorAll('.file-item');
  if (items[idx]) items[idx].scrollIntoView({ block: 'nearest' });
}

// Amount statistics
function updateAmountSummary() {
  var el = document.getElementById('amountSummary');
  if (!el) return;
  var checked = S.files.filter(function(f) { return f.checked; });
  var taxTotal = checked.reduce(function(s, f) { return s + (f.amountTax || 0); }, 0);
  var noTaxTotal = checked.reduce(function(s, f) { return s + (f.amountNoTax || 0); }, 0);
  var taxAmtTotal = checked.reduce(function(s, f) { return s + (f.taxAmount || 0); }, 0);
  var withAmt = checked.filter(function(f) { return (f.amountTax || f.amountNoTax) > 0; }).length;
  var warnAmt = checked.filter(function(f) { return f._amtValidationFail; }).length;

  // Container visibility: show when files exist, hide when empty
  // (renderFileList handles the initial show/hide; we only override when truly empty)
  if (!S.files.length) { el.style.display = 'none'; return; }
  el.style.display = '';

  if (checked.length === 0) {
    var textEl = document.getElementById('amountSummaryText');
    if (textEl) textEl.innerHTML = '';
    return;
  }

  var countHtml = '<span class="amt-count">' + withAmt + '/' + checked.length + ' 张已识别</span>';
  if (warnAmt > 0) {
    countHtml += '<span class="amt-warn-count" title="' + warnAmt + ' 张发票金额校验失败（含税≠不含税+税额）">' + warnAmt + ' 张校验异常</span>';
  }
  var mode = S.amtMode || 'tax';
  var amtHtml = '';
  if (mode === 'tax') {
    amtHtml = '<span class="amt-total">\u00A5' + taxTotal.toFixed(2) + '</span>';
  } else if (mode === 'notax') {
    amtHtml = '<span class="amt-total">\u00A5' + noTaxTotal.toFixed(2) + '</span>';
  } else {
    var detailLines = '<span>含税 \u00A5' + taxTotal.toFixed(2) + '</span>';
    if (taxAmtTotal > 0) {
      detailLines += '<span style="font-size:11px;color:var(--text-muted);font-weight:400">不含税 \u00A5' + noTaxTotal.toFixed(2) + ' | 税额 \u00A5' + taxAmtTotal.toFixed(2) + '</span>';
    } else {
      detailLines += '<span style="font-size:11px;color:var(--text-muted);font-weight:400">不含税 \u00A5' + noTaxTotal.toFixed(2) + '</span>';
    }
    amtHtml = '<span class="amt-total" style="font-size:12px;display:flex;flex-direction:column;align-items:flex-end;gap:1px">' + detailLines + '</span>';
  }
  var sellerNames = [];
  checked.forEach(function(f) {
    if (f.sellerName) { var n = f.sellerName.trim(); if (sellerNames.indexOf(n) < 0) sellerNames.push(n); }
  });
  var sellerHtml = sellerNames.length > 0
    ? '<span style="font-size:10px;color:var(--text-muted);margin-left:6px">' + sellerNames.length + '个销售方</span>'
    : '';
  var textEl = document.getElementById('amountSummaryText');
  if (textEl) textEl.innerHTML = countHtml + amtHtml + sellerHtml;

  // Total amount is already shown in amountSummary (bottom-left), no need to duplicate in statusbar
}

// Invoice modal
function openInvModal(i) {
  if (S.files[i]._loading) return; // Don't open modal for loading placeholders
  S.editIdx = i; var f = S.files[i];
  var _fw = 'width:140px;flex:none;text-align:right;font-size:12px';
  var _fwm = _fw + ';font-family:monospace';
  var mRF = function(label, html) { return '<div class="modal-row"><label class="modal-lbl">' + label + '</label><div class="modal-ctrl end">' + html + '</div></div>'; };
  var mRA = function(label, html) { return '<div class="modal-row"><label class="modal-lbl">' + label + '</label><div class="modal-ctrl">' + html + '</div></div>'; };
  // 顶部信息条：文件名 + 统一票种 chip + 状态标记 + 格式/大小（类型明细悬停 chip 可见，不再单设一行）
  var headMarks = (f._printed ? '<span style="font-size:11px;color:var(--success);flex-shrink:0">✓ 已打印</span>' : '') +
                  (f._dup ? '<span style="font-size:11px;color:var(--danger);flex-shrink:0">⚠ 重复</span>' : '');
  var headMeta = escHtml(fileFormatLabel(f).toUpperCase()) + ' · ' + fmtSize(f.size);
  document.getElementById('invModalBody').innerHTML =
    '<div style="font-size:13px;padding:8px 10px;background:var(--surface2);border-radius:6px;margin-bottom:10px;display:flex;align-items:center;gap:6px">' +
      '<span style="flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap" title="' + escHtml(f.name) + '">\uD83D\uDCC4 ' + escHtml(f.name) + '</span>' +
      typeChipHtml(f) + headMarks +
      '<span style="font-size:11px;color:var(--text-muted);flex-shrink:0">' + headMeta + '</span>' +
    '</div>' +
    mRF('排版份数', '<button class="btn btn-sm btn-icon" onclick="changeModalCopies(-1)">\u2212</button><input type="number" id="mCopies" value="' + f.copies + '" min="1" max="99" style="width:52px;text-align:center;flex:none"><button class="btn btn-sm btn-icon" onclick="changeModalCopies(1)">+</button>') +
    '<div style="font-size:10px;color:var(--text-muted);margin:-6px 0 8px 76px">同一发票在布局中占几个位置</div>' +
    mRF('含税价', '<span style="font-size:14px;font-weight:600;color:var(--success);flex-shrink:0">\u00A5</span><input type="number" id="mAmountTax" value="' + (f.amountTax || '') + '" min="0" step="0.01" placeholder="0.00" style="' + _fw + '">') +
    mRF('不含税', '<span style="font-size:14px;font-weight:600;color:var(--text-muted);flex-shrink:0">\u00A5</span><input type="number" id="mAmountNoTax" value="' + (f.amountNoTax || '') + '" min="0" step="0.01" placeholder="0.00" style="' + _fw + '">') +
    mRF('税额', '<span style="font-size:14px;font-weight:600;color:var(--warning,orange);flex-shrink:0">\u00A5</span><input type="number" id="mTaxAmount" value="' + (f.taxAmount || '') + '" min="0" step="0.01" placeholder="0.00" style="' + _fw + '">') +
    mRA('发票号码', '<input type="text" id="mInvoiceNo" value="' + escHtml(f.invoiceNo || '') + '" placeholder="自动识别" class="mono-input">') +
    mRA('开票日期', '<input type="text" id="mInvoiceDate" value="' + escHtml(f.invoiceDate || '') + '" placeholder="自动识别">') +
    mRA('购买方', '<input type="text" id="mBuyer" value="' + escHtml(f.buyerName || '') + '" placeholder="自动识别">') +
    mRA('购方代码', '<input type="text" id="mBuyerCreditCode" value="' + escHtml(f.buyerCreditCode || '') + '" placeholder="自动识别" class="mono-input">') +
    mRA('销售方', '<input type="text" id="mSeller" value="' + escHtml(f.sellerName || '') + '" placeholder="自动识别">') +
    mRA('信用代码', '<input type="text" id="mCreditCode" value="' + escHtml(f.sellerCreditCode || '') + '" placeholder="自动识别" class="mono-input">') +
    mRA('备注', '<input type="text" id="mNote" value="' + escHtml(f.note || '') + '" placeholder="手动备注（汇总表同步）">') +
    mRF('旋转', '<select id="mRot" style="width:140px;flex:none"><option value="0" ' + (f.rotation === 0 ? 'selected' : '') + '>不旋转</option><option value="90" ' + (f.rotation === 90 ? 'selected' : '') + '>90\u00B0</option><option value="180" ' + (f.rotation === 180 ? 'selected' : '') + '>180\u00B0</option><option value="270" ' + (f.rotation === 270 ? 'selected' : '') + '>270\u00B0</option></select>') +
    '<div style="border-top:1px dashed var(--border);margin-top:4px;padding-top:8px">' +
    '<div style="font-size:11px;font-weight:700;color:var(--text-secondary);margin-bottom:6px">🎯 单票调整</div>' +
    mRF('缩放', '<input type="number" id="mSlotScale" value="' + Math.round((f.slotScale || 1) * 100) + '" min="20" max="500" style="' + _fw + '"><span style="font-size:11px;color:var(--text-muted);width:16px;flex-shrink:0;text-align:left">%</span>') +
    mRF('X偏移', '<input type="number" id="mSlotOffX" value="' + (f.slotOffsetX || 0) + '" min="-50" max="50" step="0.5" style="' + _fw + '"><span style="font-size:11px;color:var(--text-muted);width:16px;flex-shrink:0;text-align:left">mm</span>') +
    mRF('Y偏移', '<input type="number" id="mSlotOffY" value="' + (f.slotOffsetY || 0) + '" min="-50" max="50" step="0.5" style="' + _fw + '"><span style="font-size:11px;color:var(--text-muted);width:16px;flex-shrink:0;text-align:left">mm</span>') +
    '</div>';
  document.getElementById('invModal').classList.remove('hidden');
}
function changeModalCopies(d) { var e = document.getElementById('mCopies'); e.value = Math.max(1, Math.min(99, parseInt(e.value) + d)); }
function closeInvModal() { document.getElementById('invModal').classList.add('hidden'); }
function confirmInvModal() {
  if (S.editIdx < 0) return;
  var selection = captureSlotSelection();
  var f = S.files[S.editIdx];
  f.copies = Math.max(1, parseInt(document.getElementById('mCopies').value) || 1);
  f.rotation = parseInt(document.getElementById('mRot').value) || 0;
  var at = parseFloat(document.getElementById('mAmountTax').value);
  var an = parseFloat(document.getElementById('mAmountNoTax').value);
  var ta = parseFloat(document.getElementById('mTaxAmount').value);
  f.amountTax = isNaN(at) || at < 0 ? 0 : Math.round(at * 100) / 100;
  f.amountNoTax = isNaN(an) || an < 0 ? 0 : Math.round(an * 100) / 100;
  f.taxAmount = isNaN(ta) || ta < 0 ? 0 : Math.round(ta * 100) / 100;
  f.amount = f.amountTax || f.amountNoTax;
  f.sellerName = document.getElementById('mSeller').value;
  f.sellerCreditCode = document.getElementById('mCreditCode').value;
  f.invoiceNo = document.getElementById('mInvoiceNo').value;
  f.invoiceDate = document.getElementById('mInvoiceDate').value;
  f.buyerName = document.getElementById('mBuyer').value;
  f.buyerCreditCode = document.getElementById('mBuyerCreditCode').value;
  f.note = document.getElementById('mNote').value;
  // Per-slot adjustments
  f.slotScale = Math.max(0.2, Math.min(5.0, (parseInt(document.getElementById('mSlotScale').value) || 100) / 100));
  f.slotOffsetX = parseFloat(document.getElementById('mSlotOffX').value) || 0;
  f.slotOffsetY = parseFloat(document.getElementById('mSlotOffY').value) || 0;
  closeInvModal(); refreshAfterCopiesChange(selection); updateAmountSummary();
}

function copyOcrText(btn) {
  var pre = btn.parentElement.querySelector('pre');
  if (!pre) return;
  var text = pre.textContent || pre.innerText;
  if (navigator.clipboard && navigator.clipboard.writeText) {
    navigator.clipboard.writeText(text).then(function() {
      btn.textContent = '✓ 已复制';
      setTimeout(function() { btn.innerHTML = '📋 复制'; }, 1500);
    }).catch(function() { fallbackCopy(text, btn); });
  } else {
    fallbackCopy(text, btn);
  }
}
function fallbackCopy(text, btn) {
  var ta = document.createElement('textarea');
  ta.value = text; ta.style.position = 'fixed'; ta.style.left = '-9999px';
  document.body.appendChild(ta); ta.select();
  try { document.execCommand('copy'); if (btn) { btn.textContent = '✓ 已复制'; setTimeout(function() { btn.innerHTML = '📋 复制'; }, 1500); } else { toast('已复制', 2000); } }
  catch(e) { toast('复制失败'); }
  document.body.removeChild(ta);
}

// =====================================================
// Per-slot Adjustment
// =====================================================
// 多选状态：selectedSlot 为主选中（工具条/调整面板指向它），extraSlots 保存同页其余选中槽位。
// 主选中存在时才可能有多选；翻页/列表变化统一经 setSelectedSlot 清空额外选中。
function setSlotSelection(primary, extras) {
  S.selectedSlot = (typeof primary === 'number' && primary >= 0) ? primary : -1;
  var out = [];
  (extras || []).forEach(function(i) {
    if (i >= 0 && i !== S.selectedSlot && out.indexOf(i) < 0) out.push(i);
  });
  S.extraSlots = S.selectedSlot >= 0 ? out : [];
}

function setSelectedSlot(idx) {
  setSlotSelection(idx, []);
}

function getSelectedSlotIndices() {
  var out = [];
  if (S.selectedSlot >= 0) out.push(S.selectedSlot);
  (S.extraSlots || []).forEach(function(i) {
    if (i >= 0 && i !== S.selectedSlot && out.indexOf(i) < 0) out.push(i);
  });
  return out;
}

function isSlotSelected(idx) {
  return S.selectedSlot === idx || (S.extraSlots || []).indexOf(idx) >= 0;
}

// 选中槽位对应的文件（去重：同一张票多份副本只返回一次）
// includePlaceholder=true 时包含空白占位（删除入口需要能删掉占位）
function getSelectedSlotFileObjs(includePlaceholder) {
  var files = getActiveFiles();
  var perPage = getPerPage(getSettings());
  var pageStart = S.currentPage * perPage;
  var out = [];
  getSelectedSlotIndices().forEach(function(i) {
    var f = files[pageStart + i];
    if (f && (includePlaceholder || !f._placeholder) && out.indexOf(f) < 0) out.push(f);
  });
  return out;
}

function applySlotSelectionHighlight() {
  document.querySelectorAll('.invoice-slot').forEach(function(el) {
    var i = parseInt(el.dataset.slotIdx);
    el.classList.toggle('selected', !isNaN(i) && isSlotSelected(i));
  });
}

// Ctrl+点击：加入/移出多选；移出主选中时把另一个选中项提升为主选中
function toggleSlotSelection(idx) {
  if (idx < 0) return;
  var files = getActiveFiles();
  var perPage = getPerPage(getSettings());
  var f = files[S.currentPage * perPage + idx];
  if (!f || f._placeholder) return;
  if (idx === S.selectedSlot) {
    var extras = S.extraSlots.slice();
    setSlotSelection(extras.length ? extras[0] : -1, extras.slice(1));
  } else if (S.extraSlots.indexOf(idx) >= 0) {
    setSlotSelection(S.selectedSlot, S.extraSlots.filter(function(i) { return i !== idx; }));
  } else if (S.selectedSlot < 0) {
    setSlotSelection(idx, []);
  } else {
    setSlotSelection(S.selectedSlot, S.extraSlots.concat([idx]));
  }
  updateAdjPanel();
  applySlotSelectionHighlight();
  if (S.selectedSlot >= 0) syncSidebarToSelectedSlot();
}

function selectSlot(idx) {
  setSelectedSlot(idx);
  updateAdjPanel();
  applySlotSelectionHighlight();
  if (idx >= 0) {
    // 首次选中提示隐藏手势（同步桌面版 #33 / #60）：工具条设份数 / 右键菜单，跨会话仅提示一次
    if (!window._slotHintShown) {
      window._slotHintShown = true;
      try {
        if (localStorage.getItem('ticketchan-slot-hint') !== '1') {
          localStorage.setItem('ticketchan-slot-hint', '1');
          toast('提示：选中票面后可用上方工具条设份数，右键有更多操作', 3500);
        }
      } catch(e) {}
    }
  }
  syncSidebarToSelectedSlot();
}

// 选中槽位浮动工具条：锚定槽位上方居中，随内容滚动（同步桌面版 #33）
function syncSlotToolbar() {
  var tb = document.getElementById('slotToolbar');
  if (!tb) return;
  // 拖拽/缩放进行中（layout.js _slotDrag）先隐藏，松手经 updateAdjPanel 恢复
  var slotEl = (!_slotDrag && S.selectedSlot >= 0) ? document.querySelector('.invoice-slot[data-slot-idx="' + S.selectedSlot + '"]') : null;
  var f = getSelectedFileObj();
  var wrap = document.getElementById('previewWrap');
  if (!slotEl || !f || !wrap) { tb.classList.add('hidden'); return; }
  tb.classList.remove('hidden'); // 先显示后测量：hidden 时 offsetWidth 为 0

  // 旋转按钮文案随角度变化（'旋转' → '90°' 约 +12px），必须先刷新再测量，
  // 否则下面钳制用的是上一次的宽度，贴边时会多越出十几像素
  var rotBtn = document.getElementById('slotRotateBtn');
  var rotText = rotBtn ? rotBtn.querySelector('.tb-text') : null;
  if (rotText) {
    var rot = f.rotation || 0;
    rotText.textContent = rot ? rot + '°' : '旋转';
    rotBtn.title = '旋转此票 90°（顺时针），当前 ' + rot + '°';
  }
  // 份数按钮同理：图标位显示当前份数（×1 / ×2 …），变更时宽度会变
  var copiesIco = document.getElementById('slotCopiesIco');
  if (copiesIco) copiesIco.textContent = '×' + (f.copies || 1);

  var wr = wrap.getBoundingClientRect();
  var sr = slotEl.getBoundingClientRect();
  // absolute 子元素位于滚动内容坐标系：可视偏移 + 滚动量
  var sl = wrap.scrollLeft, st = wrap.scrollTop;
  var tbW, tbH;
  // 窄格子（3×3 及以上、纵向纸张）：工具条比格子还宽时只留图标，否则横向必压邻格。
  // ⚠️ 判定必须用「非 compact」的固有宽度：直接读 offsetWidth 会拿到上一档的宽度，
  // 在 compact 与非 compact 之间来回翻转（3×3 中间列就卡在 395 宽、每边压邻格 66px）
  tb.classList.remove('compact');
  var fullW = tb.offsetWidth;
  if (fullW + 8 > sr.width) tb.classList.add('compact');
  tbW = tb.offsetWidth;
  tbH = tb.offsetHeight;
  var slotLeft = sr.left - wr.left + sl;
  var slotTop = sr.top - wr.top + st;
  var center = slotLeft + sr.width / 2;

  // 默认浮在本格子上方 36px
  var top = slotTop - 36;
  var inside = top < st + 2; // 视口顶部放不下 → 放回本格子内侧
  // 上方那块位置若落在别的格子里，工具条会骑在裁切线上压住邻格票面（同步桌面版 #43①：
  // 2×2 的下排第 3、4 格，上方正是上排发票）→ 同样改放本格子内侧
  if (!inside) {
    var slots = document.querySelectorAll('.invoice-slot');
    for (var i = 0; i < slots.length; i++) {
      if (slots[i] === slotEl) continue;
      var or = slots[i].getBoundingClientRect();
      var oL = or.left - wr.left + sl, oT = or.top - wr.top + st;
      if (center + tbW / 2 > oL && center - tbW / 2 < oL + or.width && top + tbH > oT && top < oT + or.height) {
        inside = true;
        break;
      }
    }
  }
  if (inside) top = Math.max(slotTop + 4, st + 2);
  // 内侧放置优先留在本格子框内（工具条比格子还宽时留给下面的预览区钳制兜底）
  if (inside && tbW + 8 <= sr.width) {
    center = Math.max(slotLeft + 4 + tbW / 2, Math.min(slotLeft + sr.width - 4 - tbW / 2, center));
  }
  // 水平越界时贴边（同步桌面版 #43①）：右列槽位按中心居中会让工具条右半截跑到预览框外
  var minC = sl + 8 + tbW / 2;
  var maxC = sl + wrap.clientWidth - 8 - tbW / 2;
  if (maxC < minC) center = sl + wrap.clientWidth / 2;
  else center = Math.max(minC, Math.min(maxC, center));
  tb.style.left = Math.round(center) + 'px';
  tb.style.top = Math.round(top) + 'px';
  tb.classList.remove('hidden');
}
document.getElementById('previewWrap').addEventListener('scroll', function() {
  closeSlotCopyMenu();
  syncSlotToolbar();
});
window.addEventListener('resize', syncSlotToolbar);

// 工具条「份数」：点击按钮弹出份数菜单（issue #59）
function toggleSlotCopyMenu(e) {
  if (e) e.stopPropagation();
  var menu = document.getElementById('slotCopyMenu');
  if (!menu) return;
  if (!menu.classList.contains('hidden')) { closeSlotCopyMenu(); return; }
  openSlotCopyMenu();
}
// 打开菜单（幂等）
function openSlotCopyMenu() {
  var menu = document.getElementById('slotCopyMenu');
  var btn = document.getElementById('slotCopiesBtn');
  if (!menu || !btn) return;
  var f = getSelectedFileObj();
  if (!f) return;
  var cur = f.copies || 1;
  Array.prototype.forEach.call(menu.querySelectorAll('.copy-menu-item[data-n]'), function(it) {
    it.classList.toggle('active', parseInt(it.dataset.n) === cur);
  });
  menu.classList.remove('hidden');
  // 锚在按钮下方居中，左右/上下钳制在窗口内
  var r = btn.getBoundingClientRect();
  var mw = menu.offsetWidth, mh = menu.offsetHeight;
  var left = Math.max(8, Math.min(window.innerWidth - mw - 8, r.left + r.width / 2 - mw / 2));
  var top = r.bottom + 4;
  if (top + mh > window.innerHeight - 8) top = Math.max(8, r.top - mh - 4);
  menu.style.left = Math.round(left) + 'px';
  menu.style.top = Math.round(top) + 'px';
}
function closeSlotCopyMenu() {
  var menu = document.getElementById('slotCopyMenu');
  if (menu) menu.classList.add('hidden');
}
function setSlotCopies(n) {
  closeSlotCopyMenu();
  var targets = getSelectedSlotFileObjs();
  if (!targets.length) return;
  var selection = captureSlotSelection();
  var v = Math.max(1, Math.min(99, parseInt(n) || 1));
  targets.forEach(function(f) { f.copies = v; });
  refreshAfterCopiesChange(selection);
}
// 「自定义…」：打开发票选项弹窗（含 1-99 份数输入），排版页无需再切回列表
function openSlotInvModal() {
  closeSlotCopyMenu();
  var f = getSelectedFileObj();
  if (!f) return;
  var idx = S.files.indexOf(f);
  if (idx >= 0) openInvModal(idx);
}

// 浮动工具条「✕ 删除」（同步桌面版 #43②）：删除选中槽位对应的发票（多选时批量删除）
function deleteSlotInvoice() {
  var targets = getSelectedSlotFileObjs(true);
  if (!targets.length) return;
  var idxs = [];
  targets.forEach(function(f) {
    var i = S.files.indexOf(f);
    if (i >= 0) idxs.push(i);
  });
  idxs.sort(function(a, b) { return b - a; });
  idxs.forEach(function(i) {
    S.files.splice(i, 1);
    if (_activeFileIdx === i) _activeFileIdx = -1;
    else if (_activeFileIdx > i) _activeFileIdx--;
  });
  setSelectedSlot(-1);
  reflowAfterListChange(null);
}

// 选中槽位 → 同步左侧列表高亮并滚动定位（列表与版面双向联动）
function syncSidebarToSelectedSlot() {
  var f = getSelectedFileObj();
  if (!f) return;
  var idx = S.files.indexOf(f);
  if (idx < 0) return;
  _activeFileIdx = idx;
  updateActiveFileHighlight();
  var list = document.getElementById('fileList');
  if (!list) return;
  var el = list.querySelector('.file-item[data-idx="' + idx + '"]');
  if (el) el.scrollIntoView({ block: 'nearest' });
}

function getSelectedFileObj() {
  if (S.selectedSlot < 0) return null;
  var files = getActiveFiles();
  var settings = getSettings();
  var perPage = getPerPage(settings);
  var pageStart = S.currentPage * perPage;
  var fileIdx = pageStart + S.selectedSlot;
  return fileIdx < files.length ? files[fileIdx] : null;
}

function updateAdjPanel() {
  var f = getSelectedFileObj();
  var empty = document.getElementById('adjEmpty');
  var content = document.getElementById('adjContent');
  if (!f) {
    empty.style.display = '';
    content.style.display = 'none';
    syncSlotToolbar();
    return;
  }
  empty.style.display = 'none';
  content.style.display = '';
  document.getElementById('adjFileName').textContent = f.name || '未命名';
  document.getElementById('adjScale').value = Math.round((f.slotScale || 1) * 100);
  document.getElementById('adjScaleN').value = Math.round((f.slotScale || 1) * 100);
  document.getElementById('adjOffX').value = f.slotOffsetX || 0;
  document.getElementById('adjOffXN').value = f.slotOffsetX || 0;
  document.getElementById('adjOffY').value = f.slotOffsetY || 0;
  document.getElementById('adjOffYN').value = f.slotOffsetY || 0;
  syncSlotToolbar();
}

function onAdjScaleChange() {
  var f = getSelectedFileObj();
  if (!f) return;
  f.slotScale = Math.max(0.2, Math.min(5.0, parseInt(document.getElementById('adjScale').value) / 100));
  updatePreview();
}

function onAdjOffsetChange() {
  var f = getSelectedFileObj();
  if (!f) return;
  f.slotOffsetX = parseFloat(document.getElementById('adjOffX').value) || 0;
  f.slotOffsetY = parseFloat(document.getElementById('adjOffY').value) || 0;
  updatePreview();
}

function resetSlotAdj() {
  var targets = getSelectedSlotFileObjs();
  if (!targets.length) return;
  targets.forEach(function(f) {
    f.slotScale = 1;
    f.slotOffsetX = 0;
    f.slotOffsetY = 0;
  });
  updateAdjPanel();
  updatePreview();
}

// 重置全部单票调整（同步桌面版 #33：与「应用到全部」对应的反向批量入口）
function resetAllSlotAdj() {
  if (!S.files.length) return;
  S.files.forEach(function(f) {
    f.slotScale = 1;
    f.slotOffsetX = 0;
    f.slotOffsetY = 0;
  });
  updateAdjPanel();
  updatePreview();
  toast('已重置全部单票调整');
}

function applySlotAdjToAll() {
  var f = getSelectedFileObj();
  if (!f) return;
  var scale = f.slotScale, ox = f.slotOffsetX, oy = f.slotOffsetY;
  S.files.forEach(function(file) {
    file.slotScale = scale;
    file.slotOffsetX = ox;
    file.slotOffsetY = oy;
  });
  updatePreview();
  toast('已应用到全部 ' + S.files.length + ' 张发票');
}

// 把单张票对齐到槽位边缘/居中（几何计算与 renderPage 镜像）
function alignFileInSlot(f, slot, settings, alignH, alignV) {
  // Use rotated visual dimensions — same as renderPage/PDF export (rotate-then-fit).
  // renderPage computes the wrapper from rotated visual dims; offsets move the
  // visual (post-rotation) box, so alignment gaps must use visual dims too.
  var _alignDims = getObjDims(f, settings);
  var imgObjW = _alignDims.w;
  var imgObjH = _alignDims.h;
  var alignRot = getRotation(f, slot, settings);
  var alignRot90 = (alignRot === 90 || alignRot === 270);
  var fitW = alignRot90 ? imgObjH : imgObjW;
  var fitH = alignRot90 ? imgObjW : imgObjH;

  var slotW_mm = slot.w / MM2PX;
  var slotH_mm = slot.h / MM2PX;

  // Calculate visual (post-rotation) wrapper dimensions in mm (mirrors renderPage)
  var containedW_mm, containedH_mm;
  if (settings.fitMode === 'original') {
    // original mode: image displays at native resolution; for alignment
    // we convert native px→mm using the render DPI the image was produced at.
    // If renderDpi is not set, fall back to PDF_RENDER_DPI (300).
    var rDpi = f.renderDpi || 300;
    var oPxPerMm = rDpi / 25.4;
    containedW_mm = fitW / oPxPerMm;
    containedH_mm = fitH / oPxPerMm;
  } else if (settings.fitMode === 'fill') {
    containedW_mm = slotW_mm;
    containedH_mm = slotH_mm;
  } else {
    // contain / custom: aspect-ratio fit of rotated visual dims inside slot
    // Both slot.w and fitW are in CSS coordinate space; ratio is correct.
    var fitScale = Math.min(slot.w / fitW, slot.h / fitH);
    containedW_mm = (fitW * fitScale) / MM2PX;
    containedH_mm = (fitH * fitScale) / MM2PX;
  }

  // Effective visual size = contained wrapper size × per-slot scale × custom scale.
  // CSS scale() transforms from center; the wrapper box stays at containedW_mm×containedH_mm
  // but the visible content is containedW_mm × effectiveScale.
  // Alignment must account for the actual visual footprint.
  var perScale = f.slotScale || 1;
  var customScale = (settings.fitMode === 'custom') ? (settings.customScale || 1) : 1;
  var effectiveScale = perScale * customScale;
  var gapX = (slotW_mm - containedW_mm * effectiveScale) / 2;
  var gapY = (slotH_mm - containedH_mm * effectiveScale) / 2;

  // Offset to move wrapper from centered position to target alignment
  var offsetX = 0, offsetY = 0;
  if (alignH === 'left')  offsetX = -gapX;
  if (alignH === 'right') offsetX =  gapX;
  if (alignV === 'top')   offsetY = -gapY;
  if (alignV === 'bottom') offsetY =  gapY;

  f.slotOffsetX = Math.round(offsetX * 10) / 10;
  f.slotOffsetY = Math.round(offsetY * 10) / 10;
}

/**
 * Quick alignment: snap the selected invoice(s) to a slot edge or center.
 * @param {string} alignH - 'left' | 'center' | 'right'
 * @param {string} alignV - 'top' | 'center' | 'bottom'
 */
function setSlotAlignment(alignH, alignV) {
  var files = getActiveFiles();
  var settings = getSettings();
  var perPage = getPerPage(settings);
  var pageStart = S.currentPage * perPage;
  var layout = calculateLayout(settings);
  var changed = 0;
  getSelectedSlotIndices().forEach(function(i) {
    var f = files[pageStart + i];
    var slot = layout.slots[i];
    if (!f || f._placeholder || !slot) return;
    alignFileInSlot(f, slot, settings, alignH, alignV);
    changed++;
  });
  if (!changed) return;
  updateAdjPanel();
  updatePreview();
}

// =====================================================
// Layout / Settings
// =====================================================
function setLayout(c, r, el) {
  S.layout = { cols: c, rows: r };
  document.querySelectorAll('.go').forEach(function(e) { e.classList.remove('active'); });
  if (el && el.classList.contains('go')) el.classList.add('active');
  else {
    document.querySelectorAll('.go').forEach(function(e) {
      if (parseInt(e.dataset.cols) === c && parseInt(e.dataset.rows) === r) e.classList.add('active');
    });
  }
  syncToolbarHighlight(c, r);
  document.getElementById('customRows').value = r;
  document.getElementById('customCols').value = c;
  saveSettings();
  updatePreview();
}
function quickLayout(c, r) {
  var orient = r > c ? 'portrait' : 'landscape';
  document.getElementById('orientation').value = orient;
  var goEl = null;
  document.querySelectorAll('.go').forEach(function(e) {
    if (parseInt(e.dataset.cols) === c && parseInt(e.dataset.rows) === r) goEl = e;
  });
  setLayout(c, r, goEl);
  document.getElementById('customRows').value = r;
  document.getElementById('customCols').value = c;
}
/** 标签宽度按「每个 .sec 分组」分别测算：组内标签统一到该组最宽的标签，
 *  这样组内起点对齐、又不会像整面板统一宽度那样让 1 字标签左侧空一大片。
 *  在初始化 / 窗口尺寸变化 / 分块显隐后调用；未测算时 CSS 回退为内容宽度。 */
function applyPerSectionLabelWidth() {
  document.querySelectorAll('.sec').forEach(function(sec) {
    sec.style.setProperty('--lbl-w', '0px');   // 先清零，量到的就是内容宽度
    var max = 0;
    sec.querySelectorAll('.lbl, .tlbl').forEach(function(lb) {
      if (lb.offsetWidth === 0) return;        // 隐藏行的标签不参与
      if (lb.offsetWidth > max) max = lb.offsetWidth;
    });
    sec.style.setProperty('--lbl-w', max + 'px');
  });
}

function toggleFeature(k, btn) {
  setTimeout(applyPerSectionLabelWidth, 0);   // 分块显隐后重算标签宽度
  var isOn = !S.feat[k]; // 切换后的状态
  S.feat[k] = isOn;
  btn.classList.toggle('on', isOn);

  var targets = ['pageNum', 'printDate', 'footer', 'customFM'];
  var isTarget = targets.indexOf(k) >= 0;

  if (isTarget) {
    // 按行数计算页脚边距：pageNum+printDate 共享一行，footerText 单独一行
    var lineCount = (S.feat.pageNum || S.feat.printDate ? 1 : 0) + (S.feat.footer ? 1 : 0);
    var fmRow = document.getElementById('footerMarginRow');
    var cfmRow = document.getElementById('customFMRow');

    // "自定义下边距"开关行：任何页脚功能开启时显示
    if (cfmRow) cfmRow.style.display = lineCount > 0 ? 'flex' : 'none';

    if (S.feat.customFM && lineCount > 0) {
      // 自定义下边距模式：显示滑块，自动设置最小值
      var minFM = lineCount >= 2 ? 16 : 8;
      var currentFM = parseFloat(document.getElementById('footerMargin').value) || 0;
      if (currentFM < minFM) {
        document.getElementById('footerMargin').value = minFM;
        document.getElementById('footerMarginN').value = minFM;
      }
      if (fmRow) fmRow.style.display = 'flex';
    } else {
      // 默认模式或全部关闭：隐藏滑块
      if (fmRow) fmRow.style.display = 'none';
    }
  }

  if (k === 'watermark') document.getElementById('wmOpts').style.display = S.feat[k] ? 'block' : 'none';
  if (k === 'trimWhite') document.getElementById('trimPadOpts').style.display = S.feat[k] ? 'block' : 'none';
  if (k === 'trimWhite' && S.feat[k]) processTrim();
  if (k === 'footer') {
    document.getElementById('footerOpts').style.display = S.feat[k] ? 'block' : 'none';
  }
  saveSettings();
  updatePreview();
}
function setLayoutPreset(c, r, orient, el) {
  if (!orient) orient = r > c ? 'portrait' : 'landscape';
  document.getElementById('orientation').value = orient;
  S.layout = { cols: c, rows: r };
  document.querySelectorAll('.go').forEach(function(e) { e.classList.remove('active'); });
  if (el) el.classList.add('active');
  syncToolbarHighlight(c, r);
  document.getElementById('customRows').value = r;
  document.getElementById('customCols').value = c;
  saveSettings();
  updatePreview();
}
function applyCustomLayout() {
  var r = Math.max(1, Math.min(10, parseInt(document.getElementById('customRows').value) || 1));
  var c = Math.max(1, Math.min(10, parseInt(document.getElementById('customCols').value) || 1));
  document.getElementById('customRows').value = r;
  document.getElementById('customCols').value = c;
  var orient = r > c ? 'portrait' : 'landscape';
  document.getElementById('orientation').value = orient;
  S.layout = { cols: c, rows: r };
  document.querySelectorAll('.go').forEach(function(e) {
    e.classList.remove('active');
    if (parseInt(e.dataset.cols) === c && parseInt(e.dataset.rows) === r) e.classList.add('active');
  });
  syncToolbarHighlight(c, r);
  saveSettings();
  updatePreview();
}
function showCustomLayoutModal() {
  var r = S.layout.rows, c = S.layout.cols;
  document.getElementById('customRows').value = r;
  document.getElementById('customCols').value = c;
  switchTab('settings', document.querySelectorAll('.sidebar-tab')[1]);
  setTimeout(function() { document.getElementById('customRows').focus(); document.getElementById('customRows').select(); }, 100);
}
function syncToolbarHighlight(c, r) {
  document.querySelectorAll('.ql-btn').forEach(function(e) {
    e.classList.remove('active');
    if (!e.classList.contains('ql-custom') && parseInt(e.dataset.cols) === c && parseInt(e.dataset.rows) === r) {
      e.classList.add('active');
    }
  });
}
function syncLayoutHighlight() {
  var c = S.layout.cols, r = S.layout.rows;
  document.querySelectorAll('.go').forEach(function(e) {
    e.classList.remove('active');
    if (parseInt(e.dataset.cols) === c && parseInt(e.dataset.rows) === r) {
      e.classList.add('active');
    }
  });
  syncToolbarHighlight(c, r);
}
function switchTab(n, el) {
  document.querySelectorAll('.sidebar-tab').forEach(function(t) { t.classList.remove('active'); });
  document.querySelectorAll('.sidebar-panel').forEach(function(p) { p.classList.add('hidden'); });
  el.classList.add('active');
  document.getElementById('panel-' + n).classList.remove('hidden');
}
// =====================================================
// 纸张规格与单位（issue #55）
// =====================================================
function getPaperUnit() {
  var el = document.getElementById('paperUnit');
  return el && el.value === 'px' ? 'px' : 'mm';
}
function paperMmToPx(mm) { return Math.round(mm * PDF_RENDER_DPI / 25.4); }
function paperPxToMm(px) { return Math.round(px * 25.4 / PDF_RENDER_DPI * 10) / 10; }
function getPaperPx(p) {
  if (p.pxW && p.pxH) return { w: p.pxW, h: p.pxH };
  return { w: paperMmToPx(p.w), h: paperMmToPx(p.h) };
}
function getPaperOptionText(id) {
  var p = PAPER[id];
  if (!p) return id;
  var px = getPaperPx(p);
  var size = getPaperUnit() === 'px' ? (px.w + '×' + px.h + 'px') : (p.w + '×' + p.h + 'mm');
  if (p.name) return p.name + ' ' + size + '（' + p.usage + '）';
  return (PAPER_STANDARD_NAMES[id] || id) + ' (' + size + ')';
}
function getPhotoSizeOptionText(id) {
  var p = PAPER[id];
  if (!p) return id;
  return p.name + ' ' + p.w + '×' + p.h + 'mm（' + p.usage + '）';
}
// 相纸模式的证件照规格下拉：与纸张规格一致，括号内标注常用场景
function renderPhotoSizeOptions() {
  var sel = document.getElementById('photoSize');
  if (!sel) return;
  var cur = sel.value || 'photo1';
  var html = '';
  PAPER_PHOTO_SIZES.forEach(function(id) { html += '<option value="' + id + '">' + getPhotoSizeOptionText(id) + '</option>'; });
  html += '<option value="custom">自定义</option>';
  sel.innerHTML = html;
  sel.value = (cur === 'custom' || PAPER[cur]) ? cur : 'photo1';
}
function renderPaperOptions() {
  var sel = document.getElementById('paperSize');
  if (!sel) return;
  var cur = sel.value || 'A4';
  var html = '<optgroup label="常用纸张">';
  PAPER_STANDARD.forEach(function(id) { html += '<option value="' + id + '">' + getPaperOptionText(id) + '</option>'; });
  html += '</optgroup><optgroup label="证件照 / 证件">';
  PAPER_PHOTO.forEach(function(id) { html += '<option value="' + id + '">' + getPaperOptionText(id) + '</option>'; });
  html += '</optgroup><optgroup label="相纸">';
  PAPER_PHOTO_PAPER.forEach(function(id) { html += '<option value="' + id + '">' + getPaperOptionText(id) + '</option>'; });
  html += '</optgroup><option value="custom">自定义</option>';
  sel.innerHTML = html;
  sel.value = (cur === 'custom' || PAPER[cur]) ? cur : 'A4';
}
function paperDisplayLabel(ps) {
  if (ps === 'custom') {
    var c = getCustomPaperMm();
    if (document.getElementById('orientation').value === 'landscape') { var t = c.w; c.w = c.h; c.h = t; }
    return '自定义 ' + c.w + '×' + c.h + 'mm';
  }
  var p = PAPER[ps];
  if (!p) return ps;
  if (p.name) return p.name + ' ' + p.w + '×' + p.h + 'mm';
  return PAPER_STANDARD_NAMES[ps] || ps;
}
function getCustomPaperMm() {
  var pxMode = getPaperUnit() === 'px';
  var w = parseFloat(document.getElementById('customW').value);
  var h = parseFloat(document.getElementById('customH').value);
  if (!(w > 0)) w = pxMode ? paperMmToPx(210) : 210;
  if (!(h > 0)) h = pxMode ? paperMmToPx(297) : 297;
  if (pxMode) return { w: paperPxToMm(w), h: paperPxToMm(h) };
  return { w: w, h: h };
}
function syncPaperUnitUI() {
  var pxMode = getPaperUnit() === 'px';
  var lbl = document.getElementById('customPaperUnit');
  if (lbl) lbl.textContent = pxMode ? 'px' : 'mm';
  var min = pxMode ? paperMmToPx(10) : 10;
  ['customW','customH'].forEach(function(id) {
    var el = document.getElementById(id);
    if (el) el.min = min;
  });
}
function onPaperUnitChange() {
  var toPx = getPaperUnit() === 'px';
  var wEl = document.getElementById('customW');
  var hEl = document.getElementById('customH');
  var w = parseFloat(wEl.value), h = parseFloat(hEl.value);
  if (w > 0 && h > 0) {
    wEl.value = toPx ? paperMmToPx(w) : paperPxToMm(w);
    hEl.value = toPx ? paperMmToPx(h) : paperPxToMm(h);
  }
  syncPaperUnitUI();
  renderPaperOptions();
  updatePreview();
}
function onPaperChange() {
  var ps = document.getElementById('paperSize').value;
  var p = PAPER[ps];
  // 证件照/证件预设一律纵向，避免 25×35mm 被横向摆成 35×25mm
  if (p && p.name) {
    var orEl = document.getElementById('orientation');
    if (orEl.value !== 'portrait') { orEl.value = 'portrait'; syncLayoutHighlight(); }
  }
  document.getElementById('customPaperRow').style.display = ps === 'custom' ? 'flex' : 'none';
  updatePreview();
}

// =====================================================
// 相纸模式（issue #55）：按证件照实际尺寸在相纸上整版排列
// =====================================================
function getPhotoSizeMm() {
  var id = document.getElementById('photoSize').value;
  if (id === 'custom') {
    var w = parseFloat(document.getElementById('photoCustomW').value) || 25;
    var h = parseFloat(document.getElementById('photoCustomH').value) || 35;
    return { w: Math.max(1, w), h: Math.max(1, h) };
  }
  var p = PAPER[id] || PAPER.photo1;
  return { w: p.w, h: p.h };
}
function syncPhotoModeUI() {
  var on = !!S.feat.photoMode;
  var opts = document.getElementById('photoModeOpts');
  if (opts) opts.style.display = on ? 'block' : 'none';
  var btn = document.getElementById('togglePhotoMode');
  if (btn) btn.classList.toggle('on', on);
  var ps = document.getElementById('photoSize');
  var customRow = document.getElementById('photoCustomRow');
  if (customRow && ps) customRow.style.display = ps.value === 'custom' ? 'flex' : 'none';
  // 裁切线保留开关（issue #57），只接管行列/边距/间距
  ['gridSel','customLayoutRow','marginSec','gapSec'].forEach(function(id) {
    var el = document.getElementById(id);
    if (!el) return;
    el.style.opacity = on ? '0.4' : '';
    el.style.pointerEvents = on ? 'none' : '';
  });
  var hint = document.getElementById('photoModeHint');
  if (hint) {
    if (!on) {
      hint.textContent = '';
    } else {
      var s = getSettings();
      var g = getPhotoGrid(s);
      var count = g.cols * g.rows;
      var warn = (g.w > s.paperW || g.h > s.paperH) ? '；照片大于纸张，可能被裁切' : '';
      var clamped = (s.photoCols > g.cols || s.photoRows > g.rows) ? '；手动行列超出纸张，已按上限收敛' : '';
      hint.textContent = '单张 ' + g.w + '×' + g.h + 'mm · 每页 ' + g.cols + '×' + g.rows + ' = ' + count + ' 张；自动居中排列，页脚 / 页码 / 日期 / 水印 / 白边裁剪不生效' + clamped + warn;
    }
  }
  if (on) renderPhotoCountPresets();
}
function onPhotoOptChange() {
  syncPhotoModeUI();
  updatePreview();
}
// 按目标张数寻找能放下的最顺眼排列（列×行），找不到返回 null
function findPhotoCountGrid(s, n) {
  var w = Math.max(1, parseFloat(s.photoW) || 25);
  var h = Math.max(1, parseFloat(s.photoH) || 35);
  var gap = Math.max(0, parseFloat(s.photoGap) || 0);
  var pw = s.paperW, ph = s.paperH;
  var best = null;
  for (var c = 1; c <= n; c++) {
    if (n % c !== 0) continue;
    var r = n / c;
    var gw = c * w + (c - 1) * gap;
    var gh = r * h + (r - 1) * gap;
    if (gw > pw + 1e-6 || gh > ph + 1e-6) continue;
    var score = Math.abs(gw / gh - pw / ph);
    if (!best || score < best.score) best = { cols: c, rows: r, score: score };
  }
  return best;
}
function renderPhotoCountPresets() {
  var box = document.getElementById('photoCountPresets');
  if (!box) return;
  var s = getSettings();
  var curC = parseInt(s.photoCols) || 0, curR = parseInt(s.photoRows) || 0;
  var counts = [0, 4, 6, 8, 9, 12, 16];
  box.innerHTML = counts.map(function(n) {
    var active = n === 0 ? (curC === 0 && curR === 0) : (curC * curR === n);
    var fit = n === 0 || !!findPhotoCountGrid(s, n);
    var title = n === 0 ? '自动铺满' : (fit ? ('每页 ' + n + ' 张') : ('当前纸张放不下 ' + n + ' 张，可减小间距/留边'));
    return '<button class="btn btn-sm' + (active ? ' btn-primary' : '') + '" ' + (fit ? '' : 'disabled') +
      ' onclick="setPhotoCount(' + n + ')" title="' + title + '">' + (n === 0 ? '自动' : n) + '</button>';
  }).join('');
}
function setPhotoCount(n) {
  var s = getSettings();
  if (n === 0) {
    document.getElementById('photoCols').value = 0;
    document.getElementById('photoRows').value = 0;
  } else {
    var grid = findPhotoCountGrid(s, n);
    if (!grid) { toast('当前纸张放不下 ' + n + ' 张，可减小间距 / 留边或换相纸'); return; }
    document.getElementById('photoCols').value = grid.cols;
    document.getElementById('photoRows').value = grid.rows;
  }
  onPhotoOptChange();
}
function togglePhotoMode(btn) {
  S.feat.photoMode = !S.feat.photoMode;
  if (S.feat.photoMode) {
    // 相纸模式不做白边裁剪：同步关掉功能开关（getSettings 里也会强制 false）
    if (S.feat.trimWhite) {
      S.feat.trimWhite = false;
      document.getElementById('toggleTrimWhite').classList.remove('on');
      document.getElementById('trimPadOpts').style.display = 'none';
    }
    document.getElementById('fitMode').value = 'fit';
    document.getElementById('customScaleRow').style.display = 'none';
    document.getElementById('customScaleHint').style.display = 'none';
    document.getElementById('globalRotation').value = '0';
  }
  syncPhotoModeUI();
  saveSettings();
  updatePreview();
}
function onFitChange() {
  var isCustom = document.getElementById('fitMode').value === 'custom';
  document.getElementById('customScaleRow').style.display = isCustom ? 'flex' : 'none';
  document.getElementById('customScaleHint').style.display = isCustom ? 'block' : 'none';
  updatePreview();
}
function setMP(t, b, l, r) {
  [['marginTop', 'marginTopN', t], ['marginBottom', 'marginBottomN', b], ['marginLeft', 'marginLeftN', l], ['marginRight', 'marginRightN', r]].forEach(function(arr) {
    document.getElementById(arr[0]).value = arr[2]; document.getElementById(arr[1]).value = arr[2];
  });
  updatePreview();
}
function changeCopies(d) { var e = document.getElementById('copies'); e.value = Math.max(1, Math.min(99, parseInt(e.value) + d)); updatePreview(); }

// Trim whitespace — client-side canvas implementation
// 返回 { url, box }：box 为裁剪后内容在原图中的像素范围（供 PDF 矢量裁切换算），
// 未发生裁剪（全白/失败）时 box 为 null，调用方按原图处理。
/** 裁剪留边（px）：默认值与上限，与桌面端 TRIM_PAD_DEFAULT / TRIM_PAD_MAX 一致 */
var TRIM_PAD_DEFAULT = 3;
var TRIM_PAD_MAX = 60;

/** 当前裁剪留边（px）：唯一数据源是 S.feat.trimPad，非法值回退默认 */
function getTrimPad() {
  var n = parseInt(S.feat.trimPad, 10);
  if (isNaN(n)) n = TRIM_PAD_DEFAULT;
  return Math.max(0, Math.min(TRIM_PAD_MAX, n));
}

/** 设置裁剪留边（px，0–TRIM_PAD_MAX）：改变后需清空白边缓存并按新值重算 */
function setTrimPad(v) {
  var n = parseInt(v, 10);
  if (isNaN(n)) n = TRIM_PAD_DEFAULT;
  n = Math.max(0, Math.min(TRIM_PAD_MAX, n));
  document.getElementById('trimPad').value = n;
  if (n === S.feat.trimPad) return;
  S.feat.trimPad = n;
  S.files.forEach(function(f) {
    f.trimmedUrl = null; f.trimmedBox = null; f.trimmedW = 0; f.trimmedH = 0;
  });
  if (S.feat.trimWhite) processTrim(); else updatePreview();
  saveSettings();
}

async function trimOneImage(dataUrl, pad) {
  return new Promise(function(resolve) {
    var img = new Image();
    img.onload = function() {
      var canvas = document.createElement('canvas');
      canvas.width = img.naturalWidth;
      canvas.height = img.naturalHeight;
      var ctx = canvas.getContext('2d');
      ctx.drawImage(img, 0, 0);
      try {
        var cw = canvas.width, ch = canvas.height;
        var data = ctx.getImageData(0, 0, cw, ch).data;
        var threshold = WHITE_THRESHOLD;                 // 左右方向（列）
        var edgeThr = Math.min(EDGE_THRESHOLD, threshold); // 上下方向（行）
        var minCount = MIN_CONTENT_PIXELS;

        // 行「非白」像素计数（上下方向：用严格的 EDGE_THRESHOLD，
        // 只认彩色/深色内容，忽略页面顶/底的浅灰渐变 —— R=G=B≈252 不算）
        var rowSoft = new Uint32Array(ch);
        for (var y = 0; y < ch; y++) {
          var ds = 0;
          for (var x = 0; x < cw; x++) {
            var i = (y * cw + x) * 4;
            if (Math.min(data[i], data[i+1], data[i+2]) < edgeThr) ds++;
          }
          rowSoft[y] = ds;
        }
        var top = -1;
        for (var y1 = 0; y1 < ch; y1++) { if (rowSoft[y1] >= minCount) { top = y1; break; } }
        if (top < 0) { resolve({ url: dataUrl, box: null }); return; }  // 全白：无内容可裁
        var bottom = -1;
        for (var y2 = ch - 1; y2 >= 0; y2--) { if (rowSoft[y2] >= minCount) { bottom = y2; break; } }
        if (bottom < 0) { resolve({ url: dataUrl, box: null }); return; }

        // 列统计扫全高（0..ch）：左右边界必须包含**所有**内容，不能限定在行检测的
        // top..bottom 内 —— 否则位于该范围外的左右内容（如超出主体行范围的竖排
        // 浅字）会被漏检，导致边界内缩、把内容裁掉。左右方向用宽松的
        // WHITE_THRESHOLD（保护「下载次数」这类浅色小字）
        var colSoft = new Uint32Array(cw);
        for (var x1 = 0; x1 < cw; x1++) {
          var cs = 0;
          for (var yy = 0; yy < ch; yy++) {
            var ii = (yy * cw + x1) * 4;
            if (Math.min(data[ii], data[ii+1], data[ii+2]) < threshold) cs++;
          }
          colSoft[x1] = cs;
        }
        var left = -1;
        for (var x2 = 0; x2 < cw; x2++) { if (colSoft[x2] >= minCount) { left = x2; break; } }
        var right = -1;
        for (var x3 = cw - 1; x3 >= 0; x3--) { if (colSoft[x3] >= minCount) { right = x3; break; } }
        if (left < 0 || right < 0) { resolve({ url: dataUrl, box: null }); return; }
        if (top >= bottom || left >= right) { resolve({ url: dataUrl, box: null }); return; }

        // 向外留边距再裁：容忍内容边缘的抗锯齿/尖角（如印章圆弧顶）与换算误差。
        // 四边统一 3px（≈0.25mm）—— 检测已按真实内容边界（列全高 + 左右宽松阈值
        // 保护浅字），无需按方向加大兜底。padR 曾单独设 28px 兜「下载次数」，
        // 但那会让没有该字段的发票白白多留 2.4mm 白边（用户实测反馈）。
        var _p = (typeof pad === 'number' && isFinite(pad)) ? Math.max(0, Math.min(TRIM_PAD_MAX, Math.floor(pad))) : TRIM_PAD_DEFAULT;
        var padL = _p, padT = _p, padR = _p, padB = _p;
        top = Math.max(0, top - padT); bottom = Math.min(ch - 1, bottom + padB);
        left = Math.max(0, left - padL); right = Math.min(cw - 1, right + padR);
        var w = right - left + 1, h = bottom - top + 1;
        var out = document.createElement('canvas');
        out.width = w; out.height = h;
        var octx = out.getContext('2d');
        octx.drawImage(canvas, left, top, w, h, 0, 0, w, h);
        resolve({ url: out.toDataURL('image/jpeg', 0.9), box: { x: left, y: top, w: w, h: h } });
      } catch (e) {
        resolve({ url: dataUrl, box: null });
      }
    };
    img.onerror = function() { resolve({ url: dataUrl, box: null }); };
    img.src = dataUrl;
  });
}

/** 批量加载结束后：若「裁剪白边」已开启（开关跨会话记忆），自动补裁剪 */
function maybeAutoTrim() {
  if (S.feat.trimWhite) processTrim();
}

async function processTrim() {
  // 无可裁剪项（已全部裁过 / 无图片）：直接返回，不闪 loading，也不弹无意义的「裁剪完成」
  var hasTarget = false;
  for (var k = 0; k < S.files.length; k++) {
    if (S.files[k].previewUrl && !S.files[k].trimmedUrl) { hasTarget = true; break; }
  }
  if (!hasTarget) return;
  showLoading('裁剪白边...');
  try {
    for (var i = 0; i < S.files.length; i++) {
      var f = S.files[i];
      if (f.previewUrl && !f.trimmedUrl) {
        var trimmed = await trimOneImage(f.previewUrl, getTrimPad());
        if (!trimmed || !trimmed.url) continue;
        f.trimmedUrl = trimmed.url;
        f.trimmedBox = trimmed.box;
        f.trimmedW = trimmed.box ? trimmed.box.w : 0;
        f.trimmedH = trimmed.box ? trimmed.box.h : 0;
      }
    }
    hideLoading();
    updatePreview();
    toast('裁剪完成');
  } catch (err) {
    hideLoading();
    console.error('[Trim] 裁剪失败:', err);
    toast('裁剪失败: ' + String(err));
  }
}

// Auto-calculate footer margin based on line count
// Must be >= actual text height (3mm bottom + lineCount * 5mm line height)
function _autoFooterMargin() {
  var lineCount = (S.feat.pageNum || S.feat.printDate ? 1 : 0) + (S.feat.footer ? 1 : 0);
  return 3 + lineCount * 5; // matches text layout: 3mm bottom padding + 5mm per line
}

// =====================================================
// Get settings
// =====================================================
function getSettings() {
  var ps = document.getElementById('paperSize').value;
  var pw, ph;
  if (ps === 'custom') { var c = getCustomPaperMm(); pw = c.w; ph = c.h; }
  else { var p = PAPER[ps] || PAPER.A4; pw = p.w; ph = p.h; }
  if (document.getElementById('orientation').value === 'landscape') { var tmp = pw; pw = ph; ph = tmp; }
  var photoMode = !!S.feat.photoMode;
  var photoSize = getPhotoSizeMm();
  return {
    paperW: pw, paperH: ph, cols: S.layout.cols, rows: S.layout.rows,
    marginTop: parseFloat(document.getElementById('marginTop').value),
    marginBottom: parseFloat(document.getElementById('marginBottom').value),
    marginLeft: parseFloat(document.getElementById('marginLeft').value),
    marginRight: parseFloat(document.getElementById('marginRight').value),
    gapH: parseFloat(document.getElementById('gapH').value),
    gapV: parseFloat(document.getElementById('gapV').value),
    // 相纸模式：按证件照实际尺寸整版排列，忽略普通行列 / 边距 / 间距
    photoMode: photoMode,
    photoW: photoSize.w, photoH: photoSize.h,
    photoGap: parseFloat(document.getElementById('photoGap').value) || 0,
    photoMargin: parseFloat(document.getElementById('photoMargin').value) || 0,
    photoCols: parseInt(document.getElementById('photoCols').value) || 0,
    photoRows: parseInt(document.getElementById('photoRows').value) || 0,
    fitMode: document.getElementById('fitMode').value,
    customScale: parseFloat(document.getElementById('customScale').value) / 100,
    colorMode: 'color',
    globalRotation: document.getElementById('globalRotation').value,
    cutline: S.feat.cutline, number: S.feat.number, border: S.feat.border,
    borderWidth: 1, borderColor: '#000000', trimWhite: photoMode ? false : S.feat.trimWhite,
    copyBadge: S.feat.copyBadge,
    watermark: photoMode ? false : S.feat.watermark,
    watermarkText: document.getElementById('wmText').value,
    watermarkOpacity: parseFloat(document.getElementById('wmOpacity').value) / 100,
    watermarkColor: document.getElementById('wmColor').value,
    watermarkAngle: parseFloat(document.getElementById('wmAngle').value),
    watermarkSize: parseFloat(document.getElementById('wmSize').value),
    pageNum: photoMode ? false : S.feat.pageNum, printDate: photoMode ? false : S.feat.printDate,
    footerText: !photoMode && S.feat.footer ? document.getElementById('footerText').value : '',
    footerMargin: !photoMode && (S.feat.pageNum || S.feat.printDate || S.feat.footer) ? (S.feat.customFM ? parseFloat(document.getElementById('footerMargin').value) || 0 : _autoFooterMargin()) : 0,
    customFM: S.feat.customFM,
    copies: parseInt(document.getElementById('copies').value) || 1
  };
}

// Get checked files WITHOUT copies expansion (for summary table, etc.)
function getCheckedFiles() {
  return S.files.filter(function(f) { return f.checked && !f._loading; });
}

function markFilesAsPrinted(files) {
  files.forEach(function(f) {
    f._printed = true;
    var key = f._filePath || f._pdfPath;
    if (key) _printedMap[key] = true;
  });
  saveSettings();
  renderFileList();
}

function getActiveFiles() {
  // 占位对象（_placeholder）虽未勾选，也参与排版占槽位（版面留白）
  var files = S.files.filter(function(f) { return (f.checked || f._placeholder) && !f._loading && !f._xmlInvoice; });
  var exp = [];
  files.forEach(function(f) { for (var c = 0; c < Math.max(1, f.copies); c++) exp.push(f); });
  return exp;
}

function buildPages(files, settings) {
  var perPage = getPerPage(settings);
  var pages = [];
  for (var i = 0; i < files.length; i += perPage) pages.push(files.slice(i, i + perPage));
  return pages;
}

// =====================================================
// Preview & Navigation
// =====================================================
var _saveTimer = null;
function updatePreview() {
  if (_saveTimer) clearTimeout(_saveTimer);
  _saveTimer = setTimeout(saveSettings, 500);
  var files = getActiveFiles();
  document.getElementById('stFiles').textContent = S.files.filter(function(f) { return f.checked; }).length + ' 张';
  var stLayoutText = S.layout.rows + '\u00D7' + S.layout.cols;
  if (S.feat.photoMode) {
    syncPhotoModeUI();
    var _pg = getPhotoGrid(getSettings());
    stLayoutText = '\u76f8\u7eb8 ' + _pg.cols + '\u00D7' + _pg.rows;
  }
  document.getElementById('stLayout').textContent = stLayoutText;
  var ps = document.getElementById('paperSize').value;
  document.getElementById('stPaper').textContent = paperDisplayLabel(ps) + ' ' + (document.getElementById('orientation').value === 'portrait' ? '纵' : '横');

  if (!files.length) {
    document.getElementById('emptyState').style.display = 'flex';
    document.getElementById('previewPages').style.display = 'none';
    document.getElementById('pageNav').style.display = 'none';
    document.getElementById('pageInfo').textContent = '\u2014 / \u2014';
    document.getElementById('prevBtn').disabled = true; document.getElementById('nextBtn').disabled = true;
    document.getElementById('stPages').textContent = '0 页'; return;
  }
  var settings = getSettings();
  // 多选只保留当前版式下真实存在的槽位；每页槽数变少时清掉越界索引（issue #64）
  var _perPageNow = getPerPage(settings);
  if (S.selectedSlot >= _perPageNow) {
    setSlotSelection(-1, []);
  } else {
    S.extraSlots = S.extraSlots.filter(function(i) { return i >= 0 && i < _perPageNow; });
  }
  var pages = buildPages(files, settings);
  S.totalPages = pages.length;
  var _prevPage = S.currentPage;
  S.currentPage = Math.max(0, Math.min(S.currentPage, pages.length - 1));
  if (S.currentPage !== _prevPage) setSlotSelection(-1, []);
  document.getElementById('stPages').textContent = pages.length + ' 页';
  renderPage(pages[S.currentPage], S.currentPage, pages.length, settings);
  updatePageDots(pages.length);
  syncActiveFileFromPage();
  if (typeof updateAdjPanel === 'function') updateAdjPanel();
}

function updatePageDots(t) {
  var d = document.getElementById('pageDots');
  if (t <= 1) { d.innerHTML = ''; return; }
  var MAX_DOTS = 9;
  if (t <= MAX_DOTS) {
    // All pages fit — show every dot
    d.innerHTML = Array.from({ length: t }, function(_, i) {
      return '<div class="page-dot ' + (i === S.currentPage ? 'active' : '') + '" onclick="gotoPage(' + i + ')"></div>';
    }).join('');
  } else {
    // Sliding window: show dots around current page with ellipsis indicators
    var cur = S.currentPage;
    var half = Math.floor((MAX_DOTS - 2) / 2); // dots on each side of center (reserve 2 for ellipsis)
    var start = Math.max(1, cur - half);
    var end = Math.min(t - 2, start + MAX_DOTS - 3);
    start = Math.max(1, end - (MAX_DOTS - 3));
    var html = '<div class="page-dot ' + (cur === 0 ? 'active' : '') + '" onclick="gotoPage(0)"></div>';
    if (start > 1) html += '<div class="page-dot ellipsis" title="更多页">···</div>';
    for (var i = start; i <= end; i++) {
      html += '<div class="page-dot ' + (i === cur ? 'active' : '') + '" onclick="gotoPage(' + i + ')"></div>';
    }
    if (end < t - 2) html += '<div class="page-dot ellipsis" title="更多页">···</div>';
    html += '<div class="page-dot ' + (cur === t - 1 ? 'active' : '') + '" onclick="gotoPage(' + (t - 1) + ')"></div>';
    d.innerHTML = html;
  }
}
function prevPage() { if (S.currentPage > 0) { S.currentPage--; setSelectedSlot(-1); updatePreview(); } }
function nextPage() { if (S.currentPage < S.totalPages - 1) { S.currentPage++; setSelectedSlot(-1); updatePreview(); } }
function gotoPage(i) { S.currentPage = i; setSelectedSlot(-1); updatePreview(); }
function getFitZoom() {
  var wrap = document.getElementById('previewWrap');
  if (!wrap) return 100;
  var ps = document.getElementById('paperSize').value;
  var pw, ph;
  if (ps === 'custom') { var c = getCustomPaperMm(); pw = c.w; ph = c.h; }
  else { var p = PAPER[ps] || PAPER.A4; pw = p.w; ph = p.h; }
  if (document.getElementById('orientation').value === 'landscape') { var tmp = pw; pw = ph; ph = tmp; }
  var fitScale = Math.min((wrap.clientWidth - 40) / (pw * MM2PX), (wrap.clientHeight - 40) / (ph * MM2PX), 1.2);
  return Math.round(fitScale * 100);
}
function updateZoomDisplay() {
  var label = document.getElementById('zoomLabel');
  if (!label) return;
  label.textContent = S.viewZoom === 0 ? '自适应' : S.viewZoom + '%';
}
function changeZoom(d) {
  var cur = S.viewZoom === 0 ? getFitZoom() : S.viewZoom;
  var newVal = Math.max(10, Math.min(500, cur + d));
  if (newVal === cur) return;
  S.viewZoom = newVal;
  updateZoomDisplay();
  updatePreview();
}
function setZoom(v) {
  if (v === 'fit' || v === 0) { S.viewZoom = 0; }
  else { S.viewZoom = Math.max(10, Math.min(500, parseInt(v) || 100)); }
  updateZoomDisplay();
  updatePreview();
  document.getElementById('zoomMenu').classList.add('hidden');
}
function toggleZoomMenu() {
  document.getElementById('zoomMenu').classList.toggle('hidden');
}
document.addEventListener('click', function(e) {
  if (!e.target.closest('.copy-ctrl')) {
    var cm = document.getElementById('copyMenu');
    if (cm) cm.classList.add('hidden');
    var sm = document.getElementById('sortMenu');
    if (sm) sm.classList.add('hidden');
  }
  if (!e.target.closest('.zoom-ctrl')) {
    var zm = document.getElementById('zoomMenu');
    if (zm) zm.classList.add('hidden');
  }
  var xm = document.getElementById('ctxMenu');
  if (xm && !xm.classList.contains('hidden') && !e.target.closest('#ctxMenu')) xm.classList.add('hidden');
  // 工具条份数菜单：点击外部关闭（菜单项与按钮各自有 onclick）
  if (!e.target.closest('#slotCopyMenu') && !e.target.closest('#slotCopiesBtn')) closeSlotCopyMenu();
});
function updatePdfBtn() { var has = S.files.some(function(f) { return f.checked; }); document.getElementById('pdfBtn').disabled = !has; document.getElementById('rasterPdfBtn').disabled = !has; }
function updateSummaryBtn() { var btn = document.getElementById('summaryBtn'); if (btn) btn.disabled = !S.files.some(function(f) { return f.checked; }); }

// =====================================================
// Save settings & Preferences
// =====================================================
function saveSettings() {
  var o = {
    layout: { cols: S.layout.cols, rows: S.layout.rows },
    fileView: S.fileView,
    filterCollapsed: S.filterCollapsed,
    paperSize: document.getElementById('paperSize').value,
    paperUnit: document.getElementById('paperUnit').value,
    orientation: document.getElementById('orientation').value,
    customW: document.getElementById('customW').value,
    customH: document.getElementById('customH').value,
    marginTop: document.getElementById('marginTop').value,
    marginBottom: document.getElementById('marginBottom').value,
    marginLeft: document.getElementById('marginLeft').value,
    marginRight: document.getElementById('marginRight').value,
    gapH: document.getElementById('gapH').value,
    gapV: document.getElementById('gapV').value,
    fitMode: document.getElementById('fitMode').value,
    customScale: document.getElementById('customScale').value,
    globalRotation: document.getElementById('globalRotation').value,
    copies: document.getElementById('copies').value,
    feat: {}
  };
  var featKeys = ['cutline','number','border','trimWhite','trimPad','watermark','pageNum','printDate','footer','customFM','slotAdjMemory','copyBadge','photoMode'];
  featKeys.forEach(function(k) { o.feat[k] = S.feat[k]; });
  // 相纸模式参数（始终保存，模式关闭时保留用户设置）
  o.photoSize = document.getElementById('photoSize').value;
  o.photoCustomW = document.getElementById('photoCustomW').value;
  o.photoCustomH = document.getElementById('photoCustomH').value;
  o.photoGap = document.getElementById('photoGap').value;
  o.photoMargin = document.getElementById('photoMargin').value;
  o.photoCols = document.getElementById('photoCols').value;
  o.photoRows = document.getElementById('photoRows').value;
  // Save per-file slot adjustments when memory is enabled
  if (S.feat.slotAdjMemory) {
    var adjMap = {};
    S.files.forEach(function(f) {
      if (f.name && (f.slotScale !== undefined || f.slotOffsetX !== undefined || f.slotOffsetY !== undefined)) {
        adjMap[f.name] = {
          scale: f.slotScale || 1,
          offX: f.slotOffsetX || 0,
          offY: f.slotOffsetY || 0
        };
      }
    });
    if (Object.keys(adjMap).length > 0) {
      o.fileAdjustments = adjMap;
    }
  }
  // Always save watermark/footer values so they survive feature toggles
  o.wmText = document.getElementById('wmText').value;
  o.wmOpacity = document.getElementById('wmOpacity').value;
  o.wmColor = document.getElementById('wmColor').value;
  o.wmAngle = document.getElementById('wmAngle').value;
  o.wmSize = document.getElementById('wmSize').value;
  o.footerText = document.getElementById('footerText').value;
  o.footerMargin = document.getElementById('footerMargin').value;
  if (_summaryActiveCols && _summaryActiveCols.length > 0) {
    o.summaryCols = _summaryActiveCols;
  }
  // Persist per-file notes (keyed by file name)
  var notesMap = {};
  S.files.forEach(function(f) { if (f.note && f.name) notesMap[f.name] = f.note; });
  if (Object.keys(notesMap).length > 0) o.summaryNotes = notesMap;
  // Save printed state
  var printedMap = {};
  S.files.forEach(function(f) {
    var key = f._filePath || f._pdfPath;
    if (key && f._printed) printedMap[key] = true;
  });
  o.printedMap = printedMap;
  try { localStorage.setItem('ticketchan-settings', JSON.stringify(o)); } catch(e) {}
}

function loadSettings() {
  var raw;
  try { raw = localStorage.getItem('ticketchan-settings'); } catch(e) { return; }
  if (!raw) return;
  var o;
  try { o = JSON.parse(raw); } catch(e) { return; }
  if (o.layout) {
    S.layout = { cols: o.layout.cols || 1, rows: o.layout.rows || 1 };
    document.getElementById('customRows').value = S.layout.rows;
    document.getElementById('customCols').value = S.layout.cols;
    document.querySelectorAll('.go').forEach(function(e) {
      e.classList.remove('active');
      if (parseInt(e.dataset.cols) === S.layout.cols && parseInt(e.dataset.rows) === S.layout.rows) e.classList.add('active');
    });
    syncToolbarHighlight(S.layout.cols, S.layout.rows);
  }
  if (o.fileView === 'grid' || o.fileView === 'list') {
    S.fileView = o.fileView;
    syncFileViewBtn();
  }
  if (o.filterCollapsed === false) S.filterCollapsed = false;
  syncFilterPanel();
  updateFilterSummary();
  if (o.paperUnit) document.getElementById('paperUnit').value = o.paperUnit === 'px' ? 'px' : 'mm';
  renderPaperOptions();
  renderPhotoSizeOptions();
  syncPaperUnitUI();
  if (o.paperSize) { document.getElementById('paperSize').value = o.paperSize; onPaperChange(); }
  if (o.orientation) document.getElementById('orientation').value = o.orientation;
  if (o.customW) document.getElementById('customW').value = o.customW;
  if (o.customH) document.getElementById('customH').value = o.customH;
  var sliders = ['marginTop','marginBottom','marginLeft','marginRight','gapH','gapV','customScale'];
  sliders.forEach(function(id) {
    if (o[id] != null) {
      document.getElementById(id).value = o[id];
      var nId = id + 'N';
      var nEl = document.getElementById(nId);
      if (nEl) nEl.value = o[id];
    }
  });
  if (o.fitMode) { document.getElementById('fitMode').value = o.fitMode; onFitChange(); }
  if (o.globalRotation) document.getElementById('globalRotation').value = o.globalRotation;
  if (o.copies) document.getElementById('copies').value = o.copies;
  if (o.feat) {
    var featMap = {
      cutline: 'toggleCutline', number: 'toggleNumber', border: 'toggleBorder',
      trimWhite: 'toggleTrimWhite', watermark: 'toggleWatermark',
      pageNum: 'togglePageNum', printDate: 'toggleDate',
      footer: 'toggleFooter', customFM: 'toggleCustomFM',
      slotAdjMemory: 'toggleSlotAdjMemory',
      copyBadge: 'toggleCopyBadge',
      photoMode: 'togglePhotoMode'
    };
    Object.keys(featMap).forEach(function(k) {
      if (o.feat[k] != null) {
        S.feat[k] = o.feat[k];
        var btn = document.getElementById(featMap[k]);
        if (btn) btn.classList.toggle('on', S.feat[k]);
      }
    });
    if (S.feat.watermark) {
      document.getElementById('wmOpts').style.display = 'block';
    }
    if (S.feat.trimWhite) {
      document.getElementById('trimPadOpts').style.display = 'block';
    }
    if (S.feat.footer) {
      document.getElementById('footerOpts').style.display = 'block';
    }
    var lineCount = (S.feat.pageNum || S.feat.printDate ? 1 : 0) + (S.feat.footer ? 1 : 0);
    if (S.feat.customFM && lineCount > 0) {
      document.getElementById('customFMRow').style.display = 'flex';
      document.getElementById('footerMarginRow').style.display = 'flex';
    } else if (lineCount > 0) {
      document.getElementById('customFMRow').style.display = 'flex';
    }
  }
  // Always restore watermark/footer values (even when features are off,
  // so the values are ready when user enables them later)
  if (o.wmText != null) document.getElementById('wmText').value = o.wmText;
  if (o.wmOpacity != null) { document.getElementById('wmOpacity').value = o.wmOpacity; document.getElementById('wmOpacityN').value = o.wmOpacity; }
  if (o.wmColor) document.getElementById('wmColor').value = o.wmColor;
  if (o.wmAngle != null) { document.getElementById('wmAngle').value = o.wmAngle; document.getElementById('wmAngleN').value = o.wmAngle; }
  if (o.wmSize != null) { document.getElementById('wmSize').value = o.wmSize; document.getElementById('wmSizeN').value = o.wmSize; }
  if (o.footerText != null) document.getElementById('footerText').value = o.footerText;
  if (o.footerMargin != null) {
    document.getElementById('footerMargin').value = o.footerMargin;
    document.getElementById('footerMarginN').value = o.footerMargin;
  }
  // 相纸模式参数恢复
  var photoIds = ['photoSize','photoCustomW','photoCustomH','photoGap','photoMargin','photoCols','photoRows'];
  photoIds.forEach(function(id) {
    if (o[id] != null) document.getElementById(id).value = o[id];
  });
  // Restore summary table column selection
  if (o.summaryCols && Array.isArray(o.summaryCols) && o.summaryCols.length > 0) {
    _summaryActiveCols = o.summaryCols;
    // v2.0.6 migration: ensure note column is included for existing users
    if (_summaryActiveCols.indexOf('note') < 0) _summaryActiveCols.push('note');
  }
  // Restore per-file notes (applied when files are added)
  S._notesMap = o.summaryNotes || {};
  // Load saved per-file slot adjustments (applied when files are added)
  S._fileAdjMap = (o.fileAdjustments && S.feat.slotAdjMemory) ? o.fileAdjustments : {};
  // Restore printed state (always, regardless of switch)
  if (o.printedMap) _printedMap = o.printedMap;
  else _printedMap = {};
  syncPhotoModeUI();
}

function togglePref(k, btn) {
  S.feat[k] = !S.feat[k];
  btn.classList.toggle('on', S.feat[k]);
  if (k === 'pdfTextEnabled') {
    try { localStorage.setItem('ticketchan-pdf-text-enabled', S.feat[k] ? '1' : '0'); } catch(e) {}
  }
  saveSettings();
}

function applyTheme() {
  var theme = document.getElementById('themeMode').value;
  if (theme === 'dark') { document.documentElement.classList.add('dark'); }
  else { document.documentElement.classList.remove('dark'); }
  try { localStorage.setItem('ticketchan-theme', theme); } catch(e) {}
}

function exportSettings() {
  var data = { layout: S.layout, feat: S.feat, paperSize: document.getElementById('paperSize').value, paperUnit: document.getElementById('paperUnit').value, orientation: document.getElementById('orientation').value, copies: document.getElementById('copies').value, photoSize: document.getElementById('photoSize').value, photoCustomW: document.getElementById('photoCustomW').value, photoCustomH: document.getElementById('photoCustomH').value, photoGap: document.getElementById('photoGap').value, photoMargin: document.getElementById('photoMargin').value, photoCols: document.getElementById('photoCols').value, photoRows: document.getElementById('photoRows').value };
  var blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' });
  var a = document.createElement('a'); a.href = URL.createObjectURL(blob);
  a.download = '发票酱设置.json'; a.click();
  toast('设置已导出');
}

function resetSettings(scope) {
  // scope='layout'：仅恢复「排版」页（纸张/行列/边距/间距/水印等），不动偏好（同步桌面版 #33）
  var layoutOnly = scope === 'layout';
  if (!confirm(layoutOnly ? '仅恢复「排版」页默认设置（纸张/行列/边距/间距/水印等），不影响主题等偏好？' : '确认恢复所有默认设置？')) return;
  var featDefaults = { cutline: true, number: false, border: false, trimWhite: false, trimPad: 3, watermark: false, footer: false, customFM: false, pageNum: false, printDate: false, pdfTextEnabled: true, slotAdjMemory: false, copyBadge: false, photoMode: false };
  S.layout = { cols: 1, rows: 1 };
  if (layoutOnly) {
    ['cutline','number','border','trimWhite','trimPad','watermark','copyBadge','photoMode'].forEach(function(k) { S.feat[k] = featDefaults[k]; });
  } else {
    S.feat = featDefaults;
  }
  S.viewZoom = 0;
  document.getElementById('paperUnit').value = 'mm';
  renderPaperOptions();
  syncPaperUnitUI();
  document.getElementById('paperSize').value = 'A4';
  document.getElementById('orientation').value = 'landscape';
  document.getElementById('customRows').value = 1;
  document.getElementById('customCols').value = 1;
  document.getElementById('marginTop').value = 5; document.getElementById('marginTopN').value = 5;
  document.getElementById('marginBottom').value = 5; document.getElementById('marginBottomN').value = 5;
  document.getElementById('marginLeft').value = 5; document.getElementById('marginLeftN').value = 5;
  document.getElementById('marginRight').value = 5; document.getElementById('marginRightN').value = 5;
  document.getElementById('gapH').value = 3; document.getElementById('gapHN').value = 3;
  document.getElementById('gapV').value = 3; document.getElementById('gapVN').value = 3;
  document.getElementById('fitMode').value = 'fit';
  document.getElementById('globalRotation').value = 'auto';
  document.getElementById('customW').value = 210;
  document.getElementById('customH').value = 297;
  document.getElementById('customScale').value = 100; document.getElementById('customScaleN').value = 100;
  document.getElementById('customPaperRow').style.display = 'none';
  document.getElementById('customScaleRow').style.display = 'none';
  document.getElementById('wmOpts').style.display = 'none';
  document.getElementById('trimPadOpts').style.display = 'none';
  document.getElementById('wmText').value = '已打印';
  document.getElementById('wmOpacity').value = 20; document.getElementById('wmOpacityN').value = 20;
  document.getElementById('wmColor').value = '#ff0000';
  document.getElementById('wmAngle').value = -30; document.getElementById('wmAngleN').value = -30;
  document.getElementById('wmSize').value = 15; document.getElementById('wmSizeN').value = 15;
  updateZoomDisplay();
  document.getElementById('toggleCutline').classList.add('on');
  document.getElementById('toggleNumber').classList.remove('on');
  document.getElementById('toggleCopyBadge').classList.remove('on');
  document.getElementById('toggleBorder').classList.remove('on');
  document.getElementById('toggleTrimWhite').classList.remove('on');
  document.getElementById('trimPad').value = 3;
  document.getElementById('toggleWatermark').classList.remove('on');
  // 相纸模式恢复默认
  document.getElementById('togglePhotoMode').classList.remove('on');
  document.getElementById('photoSize').value = 'photo1';
  document.getElementById('photoCustomW').value = 25;
  document.getElementById('photoCustomH').value = 35;
  document.getElementById('photoGap').value = 2;
  document.getElementById('photoMargin').value = 3;
  document.getElementById('photoCols').value = 0;
  document.getElementById('photoRows').value = 0;
  syncPhotoModeUI();
  if (layoutOnly) {
    syncLayoutHighlight();
    updatePreview();
    toast('已恢复默认版面设置');
    return;
  }
  S.fileView = 'list';
  S.fileFilter = 'all';
  S.printedFilter = 'all';
  S.typeFilter = 'all';
  S.formatFilter = 'all';
  syncFileViewBtn();
  syncFilterButtons();
  syncTypeFilterButtons();
  syncFormatFilterButtons();
  updateFilterSummary();
  document.getElementById('copies').value = 1;
  document.getElementById('footerText').value = '';
  document.getElementById('togglePageNum').classList.remove('on');
  document.getElementById('toggleDate').classList.remove('on');
  document.getElementById('togglePdfText').classList.add('on');
  document.getElementById('toggleFooter').classList.remove('on');
  document.getElementById('toggleCustomFM').classList.remove('on');
  document.getElementById('footerOpts').style.display = 'none';
  document.getElementById('customFMRow').style.display = 'none';
  document.getElementById('footerMarginRow').style.display = 'none';
  document.getElementById('footerMargin').value = 8; document.getElementById('footerMarginN').value = 8;
  document.getElementById('themeMode').value = 'light';
  document.documentElement.classList.remove('dark');
  try { localStorage.removeItem('ticketchan-theme'); } catch(e) {}
  try { localStorage.removeItem('ticketchan-amt-mode'); } catch(e) {}
  try { localStorage.removeItem('ticketchan-pdf-text-enabled'); } catch(e) {}
  try { localStorage.removeItem('ticketchan-settings'); } catch(e) {}
  _printedMap = {};
  _summaryActiveCols = [];
  S._fileAdjMap = {};
  S._notesMap = {};
  S.printedFilter = 'all';
  renderFileList();
  document.getElementById('amtMode').value = 'tax';
  S.amtMode = 'tax';
  syncLayoutHighlight();
  updatePreview();
  toast('已恢复默认设置');
}

// =====================================================
// Keyboard shortcuts
// =====================================================
document.addEventListener('keydown', function(e) {
  if (e.target.tagName === 'INPUT' || e.target.tagName === 'SELECT' || e.target.tagName === 'TEXTAREA') return;
  if (e.key === 'ArrowLeft' || e.key === 'ArrowUp') { e.preventDefault(); prevPage(); }
  if (e.key === 'ArrowRight' || e.key === 'ArrowDown') { e.preventDefault(); nextPage(); }
  if ((e.ctrlKey || e.metaKey) && e.key === 's') { e.preventDefault(); savePdf(); }
  if ((e.ctrlKey || e.metaKey) && e.key === 'o') { e.preventDefault(); triggerUpload(); }
  if ((e.ctrlKey || e.metaKey) && (e.key === '=' || e.key === '+')) { e.preventDefault(); changeZoom(5); }
  if ((e.ctrlKey || e.metaKey) && e.key === '-') { e.preventDefault(); changeZoom(-5); }
  if ((e.ctrlKey || e.metaKey) && e.key === '0') { e.preventDefault(); setZoom('fit'); }
  if (e.key === 'Escape') {
    var sm = document.getElementById('summaryModal');
    if (sm && !sm.classList.contains('hidden')) {
      e.preventDefault();
      closeSummaryModal();
    }
  }
});

// Wheel: selected slot + cursor over it → zoom slot; plain → flip page; Ctrl → zoom view
var _wheelFlipTs = 0; // 上次滚轮翻页时间，节流防触控板惯性连翻
document.getElementById('previewWrap').addEventListener('wheel', function(e) {
  if (!e.ctrlKey) {
    // 悬停在任一选中票面上滚轮：对全部选中票同步缩放（同步桌面版 #64）
    var slotEl = e.target.closest('.invoice-slot');
    var slotIdx = slotEl ? parseInt(slotEl.dataset.slotIdx) : -1;
    if (slotIdx >= 0 && isSlotSelected(slotIdx)) {
      var targets = getSelectedSlotFileObjs();
      if (targets.length) {
        e.preventDefault();
        var step = e.deltaY > 0 ? -5 : 5;
        targets.forEach(function(f) {
          var pct = Math.round((f.slotScale || 1) * 100) + step;
          f.slotScale = Math.max(0.2, Math.min(5.0, pct / 100));
        });
        updatePreview();
        updateAdjPanel();
        return;
      }
    }
  }
  if (!e.ctrlKey) {
    // Plain wheel: flip pages, unless the zoomed view still has content to scroll
    if (e.deltaY !== 0 && S.totalPages > 1) {
      var wrap = this;
      var canScroll = wrap.scrollHeight > wrap.clientHeight + 1;
      var atTop = wrap.scrollTop <= 0;
      var atBottom = wrap.scrollTop + wrap.clientHeight >= wrap.scrollHeight - 1;
      if (!canScroll || (e.deltaY > 0 && atBottom) || (e.deltaY < 0 && atTop)) {
        e.preventDefault();
        var now = Date.now();
        if (now - _wheelFlipTs > 150) {
          _wheelFlipTs = now;
          if (e.deltaY > 0) nextPage(); else prevPage();
        }
      }
    }
    return;
  }
  e.preventDefault();
  var step = 5;
  var curZoom = S.viewZoom === 0 ? getFitZoom() : S.viewZoom;
  var delta = e.deltaY > 0 ? -step : step;
  if (curZoom > 200) delta = delta * 2;
  var newZoom = Math.max(10, Math.min(500, curZoom + delta));
  if (newZoom === curZoom) return;

  var oldScale = curZoom / 100;
  var newScale = newZoom / 100;

  var container = document.querySelector('.preview-container');
  var logicalX = 0, logicalY = 0;
  if (container) {
    var cRect = container.getBoundingClientRect();
    logicalX = (e.clientX - cRect.left) / oldScale;
    logicalY = (e.clientY - cRect.top) / oldScale;
  }

  S.viewZoom = newZoom;
  updateZoomDisplay();
  updatePreview();

  var newContainer = document.querySelector('.preview-container');
  if (newContainer) {
    var ncRect = newContainer.getBoundingClientRect();
    var dx = (ncRect.left + logicalX * newScale) - e.clientX;
    var dy = (ncRect.top + logicalY * newScale) - e.clientY;
    var wrap = document.getElementById('previewWrap');
    wrap.scrollLeft += dx;
    wrap.scrollTop += dy;
  }
}, { passive: false });

// Double-click on blank preview area: reset view zoom（票面双击不设份数，见 issue #60）
document.getElementById('previewWrap').addEventListener('dblclick', function(e) {
  if (e.target.closest('.invoice-slot')) return;
  if (S.viewZoom !== 0) { setZoom('fit'); }
});

// Global drag & drop (browser fallback)
document.body.addEventListener('dragover', function(e) { e.preventDefault(); });

window.addEventListener('resize', function() { applyPerSectionLabelWidth(); if (S.files.length) updatePreview(); });

// beforeunload safety net — stop all work if the window is being destroyed
window.addEventListener('beforeunload', function() {
  _loadingBatchActive = false;
});


// =====================================================
// Initialization — restore saved preferences
// =====================================================
(function() {
  try {
    var saved = localStorage.getItem('ticketchan-theme');
    if (saved === 'dark') {
      document.getElementById('themeMode').value = 'dark';
      document.documentElement.classList.add('dark');
    }
  } catch(e) {}
})();

document.getElementById('orientation').value = 'landscape';

(function() {
  try {
    var m = localStorage.getItem('ticketchan-amt-mode');
    if (m && (m === 'tax' || m === 'notax' || m === 'both')) {
      S.amtMode = m;
      document.getElementById('amtMode').value = m;
    }
  } catch(e) {}
})();

// Restore PDF text extraction setting
(function() {
  try {
    var v = localStorage.getItem('ticketchan-pdf-text-enabled');
    var btn = document.getElementById('togglePdfText');
    if (v === '0') {
      S.feat.pdfTextEnabled = false;
      if (btn) btn.classList.remove('on');
    } else {
      S.feat.pdfTextEnabled = true;
      if (btn) btn.classList.add('on');
    }
  } catch(e) {}
})();

// Restore all layout & feature settings
renderPaperOptions();
renderPhotoSizeOptions();
loadSettings();
syncPhotoModeUI();
applyPerSectionLabelWidth();

// =====================================================
// App initialization
// =====================================================
(function() {
  function showApp() {
    // 与 package.json 的 version 保持一致（纯静态站点无构建步骤，需手动同步）
    APP_VERSION = '3.6.4';
    var el = document.getElementById('stVersionText');
    if (el) el.textContent = 'v' + APP_VERSION;
    console.log('发票酱 ' + APP_VERSION);
  }
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', function() { showApp(); bindFooterTextEvent(); setupInputWheelSupport(); initListDrag(); });
  } else {
    showApp(); bindFooterTextEvent(); setupInputWheelSupport(); initListDrag();
  }
})();

// =====================================================
// 发票汇总表 — 可编辑预览 + CSV 导出
// =====================================================

var SUMMARY_FIELDS = [
  { key: 'seq',       label: '序号',     type: 'seq',     default: true, editable: false },
  { key: 'invoiceNo', label: '发票号码',  type: 'text',    default: true, editable: true },
  { key: 'invoiceDate',label: '开票日期', type: 'text',    default: true, editable: true },
  { key: 'invoiceType',label:'发票类型',  type: 'text',    default: false, editable: false },
  { key: 'sellerName',label:'销售方名称', type: 'text',    default: true, editable: true },
  { key: 'sellerCreditCode',label:'销售方税号', type:'text',default: false, editable: true },
  { key: 'buyerName', label: '购买方名称',type: 'text',    default: false, editable: true },
  { key: 'buyerCreditCode',label:'购买方税号',type:'text', default: false, editable: true },
  { key: 'amountTax', label: '含税金额',  type: 'amount',  default: true, editable: true },
  { key: 'amountNoTax',label:'不含税金额',type: 'amount',  default: false, editable: true },
  { key: 'taxAmount', label: '税额',      type: 'amount',  default: false, editable: true },
  { key: 'name',      label: '文件名',    type: 'text',    default: false, editable: true },
  { key: 'copies',    label: '份数',      type: 'copies',  default: false, editable: true },
  { key: 'itemName',  label: '项目名称',  type: 'text',    default: false, editable: true },
  { key: 'invoiceRemark', label: '发票备注', type: 'text', default: false, editable: true },
  { key: 'note',      label: '备注',      type: 'text',    default: true, editable: true }
];

var _summaryActiveCols = []; // keys of currently visible columns
var _summaryOriginalData = []; // snapshot of original values when modal opens

function openSummaryModal() {
  var files = getCheckedFiles();
  if (!files.length) { toast('没有发票数据'); return; }

  // Snapshot original values for edited-cell highlighting
  _summaryOriginalData = files.map(function(f) {
    var snap = {};
    SUMMARY_FIELDS.forEach(function(field) {
      if (field.editable) snap[field.key] = getSummaryCellValue(f, field, 0);
    });
    return snap;
  });

  // Use persisted column selection (restored by loadSettings), or fall back to defaults
  if (!_summaryActiveCols || _summaryActiveCols.length === 0) {
    _summaryActiveCols = [];
    SUMMARY_FIELDS.forEach(function(f) { if (f.default) _summaryActiveCols.push(f.key); });
  }

  renderSummaryColumns();
  renderSummaryTable();

  document.getElementById('summaryModal').classList.remove('hidden');
}

function closeSummaryModal() {
  // Persist column selection via unified settings
  saveSettings();
  document.getElementById('summaryModal').classList.add('hidden');
}

// Render the column checkbox bar
function renderSummaryColumns() {
  var html = '';
  SUMMARY_FIELDS.forEach(function(f) {
    if (f.key === 'seq') return; // seq always shown, no toggle
    var checked = _summaryActiveCols.indexOf(f.key) >= 0 ? ' checked' : '';
    html += '<label class="summary-col-label"><input type="checkbox" data-key="' + f.key + '" ' + checked + ' onchange="onSummaryColToggle(this)">' + f.label + '</label>';
  });
  html += '<span class="summary-col-actions"><a onclick="summarySelectAll()">全选</a><a onclick="summaryDeselectAll()">取消全选</a></span>';
  document.getElementById('summaryColumns').innerHTML = html;
}

function onSummaryColToggle(cb) {
  var key = cb.dataset.key;
  var idx = _summaryActiveCols.indexOf(key);
  if (cb.checked && idx < 0) _summaryActiveCols.push(key);
  if (!cb.checked && idx >= 0) _summaryActiveCols.splice(idx, 1);
  renderSummaryTable();
}

function summarySelectAll() {
  _summaryActiveCols = [];
  SUMMARY_FIELDS.forEach(function(f) { if (f.key !== 'seq') _summaryActiveCols.push(f.key); });
  renderSummaryColumns();
  renderSummaryTable();
}

function summaryDeselectAll() {
  _summaryActiveCols = ['seq', 'invoiceNo'];
  renderSummaryColumns();
  renderSummaryTable();
}

// Get display value for a field on a fileObj
function getSummaryCellValue(fileObj, field, idx) {
  switch (field.key) {
    case 'seq': return String(idx + 1);
    case 'invoiceType':
      return resolveInvoiceType(fileObj);
    case 'amountTax': return fileObj.amountTax > 0 ? fileObj.amountTax.toFixed(2) : '';
    case 'amountNoTax': return fileObj.amountNoTax > 0 ? fileObj.amountNoTax.toFixed(2) : '';
    case 'taxAmount': return fileObj.taxAmount > 0 ? fileObj.taxAmount.toFixed(2) : '';
    case 'copies': return String(fileObj.copies || 1);
    default: return String(fileObj[field.key] || '');
  }
}

// Sync edited value back to fileObj
function setSummaryCellValue(fileObj, field, value) {
  switch (field.key) {
    case 'amountTax': fileObj.amountTax = parseFloat(value) || 0; break;
    case 'amountNoTax': fileObj.amountNoTax = parseFloat(value) || 0; break;
    case 'taxAmount': fileObj.taxAmount = parseFloat(value) || 0; break;
    case 'copies': fileObj.copies = Math.max(1, parseInt(value) || 1); break;
    case 'invoiceType': break; // doesn't sync back (derived field)
    default: fileObj[field.key] = value; break;
  }
}

// Enter: next row same column / Shift+Enter: previous row same column
function onSummaryKeyNav(e, input) {
  if (e.key !== 'Enter') return;
  var shift = e.shiftKey;
  var idx = parseInt(input.dataset.idx);
  var key = input.dataset.key;
  var files = getCheckedFiles();
  if (shift ? idx <= 0 : idx >= files.length - 1) return;
  e.preventDefault();
  input.blur(); // triggers onchange → renderSummaryTable (sync) if value changed
  var target = document.querySelector('#summaryTable input[data-idx="' + (idx + (shift ? -1 : 1)) + '"][data-key="' + key + '"]');
  if (target) { target.focus(); target.select(); }
}

// Render the data table based on current column selection
function renderSummaryTable() {
  var files = getCheckedFiles();
  var visibleFields = SUMMARY_FIELDS.filter(function(f) { return _summaryActiveCols.indexOf(f.key) >= 0; });
  if (visibleFields.length === 0) { _summaryActiveCols = ['seq', 'invoiceNo', 'amountTax']; visibleFields = SUMMARY_FIELDS.filter(function(f) { return _summaryActiveCols.indexOf(f.key) >= 0; }); }

  // Table header
  var html = '<thead><tr>';
  visibleFields.forEach(function(f) {
    var cls = '';
    if (f.key === 'seq') cls = 'col-seq';
    else if (f.type === 'amount' || f.type === 'copies') cls = 'col-' + (f.type === 'amount' ? 'amount' : 'copies');
    else if (f.type === 'text') cls = 'col-text';
    html += '<th class="' + cls + '">' + f.label + '</th>';
  });
  html += '</tr></thead><tbody>';

  var totalAmountTax = 0, totalAmountNoTax = 0, totalTaxAmount = 0;
  files.forEach(function(fileObj, idx) {
    html += '<tr>';
    visibleFields.forEach(function(f) {
      var val = getSummaryCellValue(fileObj, f, idx);
      var cls = '';
      if (f.key === 'seq') cls = 'col-seq';
      else if (f.type === 'amount') cls = 'col-amount';
      else if (f.key === 'copies') cls = 'col-copies';
      else if (f.type === 'text') cls = 'col-text';

      if (!f.editable) {
        html += '<td class="' + cls + ' summary-cell-static" style="padding:6px 10px">' + escHtml(val) + '</td>';
      } else {
        var inputCls = 'summary-cell-input' + (f.type === 'amount' || f.key === 'copies' ? ' number' : '');
        var isEdited = _summaryOriginalData[idx] && _summaryOriginalData[idx][f.key] !== undefined && _summaryOriginalData[idx][f.key] !== val;
        if (isEdited) inputCls += ' edited';
        html += '<td class="' + cls + '"><input class="' + inputCls + '" value="' + escHtml(val) + '" data-idx="' + idx + '" data-key="' + f.key + '" onchange="onSummaryCellEdit(this)" onfocus="this.select()" onkeydown="onSummaryKeyNav(event, this)"></td>';
      }

      if (f.key === 'amountTax' && fileObj.amountTax > 0) totalAmountTax += fileObj.amountTax;
      if (f.key === 'amountNoTax' && fileObj.amountNoTax > 0) totalAmountNoTax += fileObj.amountNoTax;
      if (f.key === 'taxAmount' && fileObj.taxAmount > 0) totalTaxAmount += fileObj.taxAmount;
    });
    html += '</tr>';
  });

  // Total row
  html += '<tr class="summary-total-row">';
  visibleFields.forEach(function(f, ci) {
    if (f.key === 'amountTax') {
      html += '<td class="col-amount"><span class="summary-total-cell">¥' + totalAmountTax.toFixed(2) + '</span></td>';
    } else if (f.key === 'amountNoTax') {
      html += '<td class="col-amount"><span class="summary-total-cell">¥' + totalAmountNoTax.toFixed(2) + '</span></td>';
    } else if (f.key === 'taxAmount') {
      html += '<td class="col-amount"><span class="summary-total-cell">¥' + totalTaxAmount.toFixed(2) + '</span></td>';
    } else if (ci === 0) {
      html += '<td class="col-seq summary-total-cell" style="padding:8px 10px">合计</td>';
    } else {
      html += '<td class="summary-total-cell" style="padding:8px 10px"></td>';
    }
  });
  html += '</tr>';

  html += '</tbody>';
  document.getElementById('summaryTable').innerHTML = html;

  // Update total below table
  var totalEl = document.getElementById('summaryTotal');
  totalEl.textContent = '共 ' + files.length + ' 张发票';
}

// Handle cell edit — sync back to fileObj + refresh all UI
function onSummaryCellEdit(input) {
  var idx = parseInt(input.dataset.idx);
  var key = input.dataset.key;
  var newVal = input.value;

  var files = getCheckedFiles();
  if (idx < 0 || idx >= files.length) return;

  var field = null;
  SUMMARY_FIELDS.forEach(function(f) { if (f.key === key) field = f; });
  if (!field) return;

  setSummaryCellValue(files[idx], field, newVal);

  // Rebuild table to sync all cells (including total row)
  renderSummaryTable();

  // Sync file list badges + bottom amount summary
  renderFileList();

  // Refresh preview in case amounts are overlaid
  updatePreview();


}

// Export to CSV (UTF-8 BOM for Excel compatibility)
async function exportSummaryCsv() {
  var files = getCheckedFiles();
  if (!files.length) { toast('没有发票数据可导出'); return; }

  var visibleFields = SUMMARY_FIELDS.filter(function(f) { return _summaryActiveCols.indexOf(f.key) >= 0; });
  if (visibleFields.length === 0) return;

  // Build CSV content
  var rows = [];
  // Header
  rows.push(visibleFields.map(function(f) { return csvEscape(f.label); }).join(','));
  // Data rows
  files.forEach(function(fileObj, idx) {
    rows.push(visibleFields.map(function(f) {
      return csvEscape(getSummaryCellValue(fileObj, f, idx));
    }).join(','));
  });
  // Total row
  var totalAmountTax = files.reduce(function(s, f) { return s + (f.amountTax || 0); }, 0);
  var totalAmountNoTax = files.reduce(function(s, f) { return s + (f.amountNoTax || 0); }, 0);
  var totalTaxAmount = files.reduce(function(s, f) { return s + (f.taxAmount || 0); }, 0);
  rows.push(visibleFields.map(function(f, ci) {
    if (f.key === 'amountTax') return csvEscape(totalAmountTax.toFixed(2));
    if (f.key === 'amountNoTax') return csvEscape(totalAmountNoTax.toFixed(2));
    if (f.key === 'taxAmount') return csvEscape(totalTaxAmount.toFixed(2));
    if (ci === 0) return csvEscape('合计');
    return '';
  }).join(','));

  var csvContent = '\uFEFF' + rows.join('\r\n');

  // Download via Blob
  var blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8' });
  var url = URL.createObjectURL(blob);
  var a = document.createElement('a'); a.href = url; a.download = '发票汇总表.csv';
  document.body.appendChild(a); a.click(); document.body.removeChild(a);
  URL.revokeObjectURL(url);
  closeSummaryModal();
  toast('汇总表已导出');
}

function csvEscape(val) {
  var s = String(val || '');
  // ≥15 位纯数字（发票号/税号）用文本公式 ="..." 包裹：Excel 打开 CSV 时会自动转数字，
  // 超 15 位精度截断变科学计数法（如 2.6952E+19），普通双引号是 CSV 字段边界、剥掉后照样转（issue #49）
  if (/^\d{15,}$/.test(s)) return '="' + s + '"';
  if (/[",\r\n]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
  return s;
}

function bindFooterTextEvent() {
  var el = document.getElementById('footerText');
  if (el) el.addEventListener('input', function() { updatePreview(); });
}
