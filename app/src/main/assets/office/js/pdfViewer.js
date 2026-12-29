/* ============================================================================
   Gehihi Office PC v5.0 — Dedicated Offline PDF Viewer (pdfViewer.js)
   - Powered by bundled offline PDF.js (vendor/pdf.min.js + pdf.worker.min.js)
   - Smooth continuous scrolling, left page thumbnails, Zoom 50%–200% & Fit Width
   - Selectable text layer (.pdf-text-layer) + Floating AI / Copy / Docs toolbar
   - Per-page Stylus Ink Annotation Layer (pointerType === 'pen' vs 'touch')
   - Undo/Redo ink strokes, Intraday Version History, Annotated PDF export
   - Scoped per-file state for Dual-Pane Split View compatibility
   ============================================================================ */
(function () {
  const S = () => window.OfficeStorage;
  const A = () => window.OfficeApp;
  const Ink = () => window.OfficeInk;
  const G = () => window.GeminiService;

  const BASE_SCALE = 1.22;

  if (window.pdfjsLib && window.pdfjsLib.GlobalWorkerOptions) {
    window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'vendor/pdf.worker.min.js';
  }

  const fileStates = new Map();
  const INK_COLORS = ['#DC2626', '#2563EB', '#16A34A', '#FACC15', '#9333EA', '#0F172A'];

  function getPdfState(file) {
    if (!fileStates.has(file.id)) {
      const pd = file.pdfData || S().defaultPdfData();
      const initInk = JSON.stringify(pd.pageInk || {});
      fileStates.set(file.id, {
        activeTab: 'home', // home | ink | ai
        ribbonCollapsed: false,
        showThumbs: window.innerWidth >= 960,
        zoom: 100,
        currentPage: 1,
        pageCount: pd.pageCount || 1,
        pdfDoc: null,
        loading: false,
        errorMsg: '',
        inkHandles: [],
        pageObserver: null,
        thumbObserver: null,
        undoStack: [initInk],
        redoStack: [],
        lastInkJson: initInk,
        pageSizes: {},
        renderedPages: new Set(),
        renderedThumbs: new Set(),
        mountEl: null,
        ribbonHost: null,
        renderGen: 0,
        zoomRenderTimer: 0,
        zoomedRenderScale: 0
      });
    }
    return fileStates.get(file.id);
  }

  function cleanupDomHandles(st) {
    if (!st) return;
    if (st.pageObserver) {
      try { st.pageObserver.disconnect(); } catch (_) {}
      st.pageObserver = null;
    }
    if (st.thumbObserver) {
      try { st.thumbObserver.disconnect(); } catch (_) {}
      st.thumbObserver = null;
    }
    if (Array.isArray(st.inkHandles)) {
      st.inkHandles.forEach((h) => {
        try { if (h && h.destroy) h.destroy(); } catch (_) {}
      });
    }
    st.inkHandles = [];
    st.renderedPages.clear();
    st.renderedThumbs.clear();
  }

  function hidePdfFloatingBar() {
    const old = document.getElementById('pdf-floating-toolbar');
    if (old) old.remove();
  }

  function totalStrokeCount(pdfData) {
    const map = (pdfData && pdfData.pageInk) || {};
    let total = 0;
    Object.keys(map).forEach((k) => {
      if (Array.isArray(map[k])) total += map[k].length;
    });
    return total;
  }

  function ensurePdfData(file) {
    if (!file.pdfData) file.pdfData = S().defaultPdfData();
    if (!file.pdfData.pageInk || typeof file.pdfData.pageInk !== 'object') {
      file.pdfData.pageInk = {};
    }
    if (file.pdfData.inkVisible == null) file.pdfData.inkVisible = true;
    return file.pdfData;
  }

  function commitInkChange(file, mountEl) {
    const st = getPdfState(file);
    const pd = ensurePdfData(file);
    const snap = JSON.stringify(pd.pageInk || {});
    if (snap !== st.lastInkJson) {
      st.undoStack.push(snap);
      if (st.undoStack.length > 40) st.undoStack.shift();
      st.redoStack = [];
      st.lastInkJson = snap;
    }
    file.updatedAt = Date.now();
    A().scheduleSave(file);
    syncInkToolbarUi(file, mountEl);
    updateStatsBar(file);
  }

  function syncInkToolbarUi(file, mountEl) {
    const root = mountEl || (getPdfState(file).mountEl);
    if (!root) return;
    const cnt = totalStrokeCount(file.pdfData);
    const visLbl = root.querySelector('[data-ink-vis]');
    if (visLbl && visLbl.parentElement && visLbl.parentElement.lastChild) {
      visLbl.parentElement.lastChild.textContent = ` Hiện lớp (${cnt})`;
    }
    const uBtn = root.querySelector('[data-ink-undo]');
    const cBtn = root.querySelector('[data-ink-clear]');
    const curArr = (file.pdfData && file.pdfData.pageInk && file.pdfData.pageInk[getPdfState(file).currentPage]) || [];
    if (uBtn) uBtn.disabled = !curArr.length;
    if (cBtn) cBtn.disabled = !curArr.length;
  }

  function redrawAllInkCanvases(st) {
    st.inkHandles.forEach((h) => {
      try { if (h && h.redraw) h.redraw(); } catch (_) {}
    });
  }

  function undo(file, mountEl) {
    const st = getPdfState(file);
    if (st.undoStack.length <= 1) return;
    st.redoStack.push(st.undoStack.pop());
    const prev = st.undoStack[st.undoStack.length - 1];
    ensurePdfData(file).pageInk = JSON.parse(prev);
    st.lastInkJson = prev;
    file.updatedAt = Date.now();
    A().scheduleSave(file);
    redrawAllInkCanvases(st);
    syncInkToolbarUi(file, mountEl);
    updateStatsBar(file);
  }

  function redo(file, mountEl) {
    const st = getPdfState(file);
    if (!st.redoStack.length) return;
    const next = st.redoStack.pop();
    st.undoStack.push(next);
    ensurePdfData(file).pageInk = JSON.parse(next);
    st.lastInkJson = next;
    file.updatedAt = Date.now();
    A().scheduleSave(file);
    redrawAllInkCanvases(st);
    syncInkToolbarUi(file, mountEl);
    updateStatsBar(file);
  }

  function updateStatsBar(file) {
    const st = getPdfState(file);
    const el = document.getElementById('status-stats-left');
    if (!el) return;
    const inkCnt = totalStrokeCount(file.pdfData);
    el.innerHTML = `<span>Trang ${st.currentPage} / ${st.pageCount}</span><span>•</span><span>PDF Viewer</span>${inkCnt ? `<span>•</span><span>${inkCnt} nét bút</span>` : ''}`;
  }

  function buildRibbonHtml(file) {
    const st = getPdfState(file);
    const pd = ensurePdfData(file);
    const inkCfg = Ink() ? Ink().toolConfig : { enabled: false, tool: 'pen', color: '#DC2626', width: 3 };
    const tabs = [
      { id: 'home', label: 'Trang đầu & Đọc PDF' },
      { id: 'ink', label: 'Bút cảm ứng & Chú thích' },
      { id: 'ai', label: 'AI & Xuất tệp' }
    ];

    let body = '';
    if (st.activeTab === 'home') {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg ${st.showThumbs ? 'active' : ''}" data-pdf-act="toggleThumbs">${window.icon('panelRight', 20)}<span>Thu nhỏ<br>trang</span></button>
        </div><div class="ribbon-group-label">Điều hướng</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content" style="align-items:center;gap:6px;">
          <button class="rbtn-sm" data-pdf-act="prevPage" title="Trang trước">◀</button>
          <input type="number" class="rbtn-select" data-pdf-jump min="1" max="${st.pageCount}" value="${st.currentPage}" style="width:54px;text-align:center;">
          <span style="font-size:12px;color:var(--text-secondary);">/ ${st.pageCount}</span>
          <button class="rbtn-sm" data-pdf-act="nextPage" title="Trang sau">▶</button>
        </div><div class="ribbon-group-label">Trang</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content" style="align-items:center;gap:4px;">
          <button class="rbtn-sm" data-pdf-act="zoomOut" title="Thu nhỏ">−</button>
          <button class="rbtn-sm" data-pdf-act="zoomReset" style="min-width:50px;">${st.zoom}%</button>
          <button class="rbtn-sm" data-pdf-act="zoomIn" title="Phóng to">+</button>
          <button class="rbtn-lg" data-pdf-act="fitWidth" data-touch-secondary="1">${window.icon('focus', 19)}<span>Vừa khung<br>ngang</span></button>
        </div><div class="ribbon-group-label">Thu phóng</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg ${inkCfg.enabled ? 'active' : ''}" data-pdf-act="toggleInk" style="${inkCfg.enabled ? 'color:var(--accent);' : ''}">${window.icon('stylus', 20)}<span>Bút Lenovo<br>(Alt+I)</span></button>
          <button class="rbtn-lg" data-pdf-act="exportAnnotated">${window.icon('pdf', 20)}<span>Xuất PDF<br>kèm nét bút</span></button>
        </div><div class="ribbon-group-label">Chú thích &amp; In</div></div>`;
    } else if (st.activeTab === 'ink') {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg ${inkCfg.enabled ? 'active' : ''}" data-pdf-act="toggleInk">${window.icon('stylus', 20)}<span>${inkCfg.enabled ? 'Đang bật' : 'Bật lớp'}<br>bút cảm ứng</span></button>
          <button class="rbtn-lg ${inkCfg.tool === 'pen' ? 'active' : ''}" data-pdf-tool="pen">${window.icon('pen', 20)}<span>Bút mực</span></button>
          <button class="rbtn-lg ${inkCfg.tool === 'highlighter' ? 'active' : ''}" data-pdf-tool="highlighter">${window.icon('hilite', 20)}<span>Dạ quang</span></button>
          <button class="rbtn-lg ${inkCfg.tool === 'shape' ? 'active' : ''}" data-pdf-tool="shape">${window.icon('shapesInk', 20)}<span>Hình khối</span></button>
          <button class="rbtn-lg ${inkCfg.tool === 'eraser' ? 'active' : ''}" data-pdf-tool="eraser">${window.icon('eraser', 20)}<span>Tẩy nét</span></button>
          <button class="rbtn-lg ${inkCfg.tool === 'select' ? 'active' : ''}" data-pdf-tool="select">${window.icon('lasso', 20)}<span>Lasso /<br>Di chuyển</span></button>
          <button class="rbtn-lg" data-pdf-act="stylusSettings">${window.icon('settingsGear', 20)}<span>Cài đặt<br>Bút</span></button>
        </div><div class="ribbon-group-label">Công cụ Bút Lenovo (Palm Rejection)</div></div>
        <div class="ribbon-group"><div class="ribbon-group-cols">
          <div class="ribbon-row" style="gap:5px;">
            ${INK_COLORS.map((c) => `<button type="button" class="ink-dot-btn ${inkCfg.color === c ? 'active' : ''}" data-pdf-col="${c}" style="background:${c};"></button>`).join('')}
          </div>
          <div class="ribbon-row" style="gap:6px;">
            <span style="font-size:11px;color:var(--text-secondary);">Nét:</span>
            <input type="range" data-pdf-width min="1.5" max="12" step="0.5" value="${inkCfg.width}" style="width:82px;">
            <label style="font-size:11px;display:inline-flex;align-items:center;gap:3px;cursor:pointer;">
              <input type="checkbox" data-pdf-vis ${pd.inkVisible !== false ? 'checked' : ''}> Hiện (${totalStrokeCount(pd)})
            </label>
          </div>
        </div><div class="ribbon-group-label">Màu sắc &amp; Độ dày</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-sm" data-pdf-act="undo">${window.icon('undo', 14)} Hoàn tác</button>
          <button class="rbtn-sm" data-pdf-act="redo">${window.icon('redo', 14)} Làm lại</button>
          <button class="rbtn-sm" data-pdf-act="clearPageInk" style="color:var(--danger);">${window.icon('trash', 14)} Xóa trang ${st.currentPage}</button>
        </div><div class="ribbon-group-label">Lịch sử nét</div></div>`;
    } else {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-pdf-act="aiSummarizePage" style="color:var(--accent);">${window.icon('ai', 20)}<span>AI Tóm tắt<br>trang này</span></button>
          <button class="rbtn-lg" data-pdf-act="aiTranslatePage">${window.icon('ai', 20)}<span>AI Dịch<br>Anh ↔ Việt</span></button>
          <button class="rbtn-lg" data-pdf-act="pageToDocs">${window.icon('wordBadge', 20)}<span>Chuyển trang<br>sang Docs</span></button>
        </div><div class="ribbon-group-label">Gehihi AI &amp; Trích xuất</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-pdf-act="exportAnnotated">${window.icon('pdf', 20)}<span>In / Xuất PDF<br>kèm nét bút</span></button>
          <button class="rbtn-lg" data-pdf-act="exportOriginal" data-touch-secondary="1">${window.icon('export', 20)}<span>Lưu tệp<br>PDF gốc</span></button>
          <button class="rbtn-lg" data-pdf-act="versions" data-touch-secondary="1">${window.icon('history', 20)}<span>Lịch sử<br>chú thích</span></button>
        </div><div class="ribbon-group-label">Tệp &amp; Phiên bản</div></div>`;
    }

    return `
      <div class="ribbon-shell">
        <div class="ribbon-tabs-bar">
          <button class="ribbon-file-btn" data-pdf-open-file>Tệp</button>
          ${tabs.map((t) => `<button class="ribbon-tab ${st.activeTab === t.id ? 'active' : ''}" data-pdf-tab="${t.id}">${t.label}</button>`).join('')}
          <div class="ribbon-tab-spacer"></div>
          ${A().renderTouchModeRibbonBtn ? A().renderTouchModeRibbonBtn() : ''}
          <button class="ribbon-collapse-btn" data-pdf-ribbon-toggle>${window.icon(st.ribbonCollapsed ? 'chevronDown' : 'chevronUp', 16)}</button>
        </div>
        <div class="ribbon-body ${st.ribbonCollapsed ? 'collapsed' : ''}">${body}</div>
      </div>`;
  }

  function mountRibbon(ribbonHost, mountEl, file) {
    if (!ribbonHost || !file) return;
    const st = getPdfState(file);
    st.ribbonHost = ribbonHost;
    if (mountEl) st.mountEl = mountEl;
    ribbonHost.innerHTML = buildRibbonHtml(file);

    const openBtn = ribbonHost.querySelector('[data-pdf-open-file]');
    if (openBtn) openBtn.onclick = () => A().openBackstage();
    if (A().setupRibbonTouchOverflow) A().setupRibbonTouchOverflow(ribbonHost);
    ribbonHost.querySelectorAll('[data-pdf-tab]').forEach((b) => {
      b.onclick = () => {
        st.activeTab = b.dataset.pdfTab;
        st.ribbonCollapsed = false;
        mountRibbon(ribbonHost, mountEl, file);
      };
    });
    const tog = ribbonHost.querySelector('[data-pdf-ribbon-toggle]');
    if (tog) tog.onclick = () => {
      st.ribbonCollapsed = !st.ribbonCollapsed;
      mountRibbon(ribbonHost, mountEl, file);
    };
    ribbonHost.querySelectorAll('[data-pdf-act]').forEach((b) => {
      b.onclick = () => runAction(b.dataset.pdfAct, file, mountEl);
    });
    const jumpInp = ribbonHost.querySelector('[data-pdf-jump]');
    if (jumpInp) {
      jumpInp.onchange = () => {
        const p = Math.max(1, Math.min(st.pageCount, Number(jumpInp.value) || 1));
        goToPage(p, file, mountEl);
      };
    }
    ribbonHost.querySelectorAll('[data-pdf-tool]').forEach((b) => {
      b.onclick = () => {
        if (!Ink()) return;
        Ink().toolConfig.enabled = true;
        Ink().toolConfig.tool = b.dataset.pdfTool;
        A().render();
      };
    });
    ribbonHost.querySelectorAll('[data-pdf-col]').forEach((b) => {
      b.onclick = () => {
        if (!Ink()) return;
        Ink().toolConfig.enabled = true;
        Ink().toolConfig.color = b.dataset.pdfCol;
        if (Ink().toolConfig.tool === 'eraser') Ink().toolConfig.tool = 'pen';
        A().render();
      };
    });
    const wInp = ribbonHost.querySelector('[data-pdf-width]');
    if (wInp) wInp.oninput = () => { if (Ink()) Ink().toolConfig.width = Number(wInp.value) || 3; };
    const visChk = ribbonHost.querySelector('[data-pdf-vis]');
    if (visChk) {
      visChk.onchange = () => {
        ensurePdfData(file).inkVisible = visChk.checked;
        file.updatedAt = Date.now();
        A().scheduleSave(file);
        redrawAllInkCanvases(st);
      };
    }
  }

  function goToPage(pageNum, file, mountEl) {
    const st = getPdfState(file);
    const root = mountEl || st.mountEl;
    if (!root) return;
    const p = Math.max(1, Math.min(st.pageCount, pageNum));
    st.currentPage = p;
    const card = root.querySelector(`.pdf-page-card[data-page-num="${p}"]`);
    if (card) card.scrollIntoView({ behavior: 'smooth', block: 'start' });
    root.querySelectorAll('.pdf-thumb-card').forEach((t) => {
      t.classList.toggle('active', Number(t.dataset.pdfThumb) === p);
    });
    const jump = st.ribbonHost && st.ribbonHost.querySelector('[data-pdf-jump]');
    if (jump) jump.value = String(p);
    updateStatsBar(file);
  }

  function scheduleCrispPdfReRender(file, st, root, delayMs = 190) {
    clearTimeout(st.zoomRenderTimer);
    st.zoomRenderTimer = setTimeout(() => {
      if (!st.pdfDoc || !root || !root.isConnected) return;
      const scroller = root.querySelector('.pdf-scroller');
      if (!scroller) return;
      const scale = BASE_SCALE * (st.zoom / 100);
      if (Math.abs((st.zoomedRenderScale || 0) - scale) < 0.015) return;
      st.zoomedRenderScale = scale;
      // Re-render visible + adjacent pages in-place without destroying DOM or ink handles
      const sRect = scroller.getBoundingClientRect();
      const cards = scroller.querySelectorAll('.pdf-page-card');
      cards.forEach((card) => {
        const cr = card.getBoundingClientRect();
        const isNear = cr.bottom >= sRect.top - 900 && cr.top <= sRect.bottom + 900;
        const p = Number(card.dataset.pageNum);
        if (isNear) {
          st.renderedPages.delete(p);
          renderSinglePage(file, st, p, card, scroller, st.renderGen);
        } else {
          st.renderedPages.delete(p);
        }
      });
      // Sharpen any active ink overlays cleanly
      st.inkHandles.forEach((h) => {
        if (h && h.syncResolution) h.syncResolution(false);
      });
    }, delayMs);
  }

  function setZoom(z, file, mountEl, opts = {}) {
    const st = getPdfState(file);
    const nz = Math.max(25, Math.min(300, Math.round(Number(z) || 100)));
    const oldZoom = st.zoom || 100;
    const targetMount = mountEl || st.mountEl;
    const scroller = targetMount && targetMount.querySelector('.pdf-scroller');
    const cards = scroller ? scroller.querySelectorAll('.pdf-page-card') : [];

    st.zoom = nz;
    const zr = document.getElementById('sb-zoom-reset');
    const zs = document.getElementById('sb-zoom-slider');
    if (zr) zr.textContent = nz + '% ▾';
    if (zs) zs.value = String(nz);
    if (st.ribbonHost) {
      const rz = st.ribbonHost.querySelector('[data-pdf-act="zoomReset"]');
      if (rz) rz.textContent = nz + '%';
    }

    if (scroller && cards.length > 0 && oldZoom > 0) {
      // Capture anchor point relative to viewport & document before resizing
      const sr = scroller.getBoundingClientRect();
      const vx = opts.anchorX != null ? (opts.anchorX - sr.left) : (sr.width / 2);
      const vy = opts.anchorY != null ? (opts.anchorY - sr.top) : (sr.height / 2);
      const oldScrollX = scroller.scrollLeft;
      const oldScrollY = scroller.scrollTop;
      const oldScale = BASE_SCALE * (oldZoom / 100);
      const newScale = BASE_SCALE * (nz / 100);
      const ratio = newScale / oldScale;

      // Measure anchor card for precise vertical tracking
      let anchorCard = null;
      let relTop = 0;
      let relLeft = 0;
      for (let i = 0; i < cards.length; i++) {
        const cr = cards[i].getBoundingClientRect();
        if (cr.bottom >= sr.top + vy) {
          anchorCard = cards[i];
          relTop = (sr.top + vy) - cr.top;
          relLeft = (sr.left + vx) - cr.left;
          break;
        }
      }

      // Instantly resize all page cards smoothly at 60fps (zero DOM teardown / zero flash!)
      cards.forEach((card) => {
        const p = Number(card.dataset.pageNum);
        const sz = st.pageSizes[p] || { w: 595, h: 842 };
        const cssW = Math.round(sz.w * newScale);
        const cssH = Math.round(sz.h * newScale);
        card.style.width = cssW + 'px';
        card.style.height = cssH + 'px';
        const cv = card.querySelector('canvas.pdf-render-canvas');
        if (cv) {
          cv.style.width = cssW + 'px';
          cv.style.height = cssH + 'px';
        }
        const tl = card.querySelector('.pdf-text-layer');
        if (tl) {
          tl.style.transformOrigin = 'top left';
          const renderScale = Number(tl.dataset.renderScale || newScale);
          tl.style.transform = `scale(${(newScale / renderScale).toFixed(4)})`;
        }
      });

      // Keep anchor point locked under fingers/cursor
      if (anchorCard) {
        const ar = anchorCard.getBoundingClientRect();
        const cardTopInScroll = (ar.top - sr.top) + scroller.scrollTop;
        const cardLeftInScroll = (ar.left - sr.left) + scroller.scrollLeft;
        scroller.scrollTop = Math.max(0, cardTopInScroll + relTop * ratio - vy);
        scroller.scrollLeft = Math.max(0, cardLeftInScroll + relLeft * ratio - vx);
      } else {
        scroller.scrollTop = Math.max(0, (oldScrollY + vy) * ratio - vy);
        scroller.scrollLeft = Math.max(0, (oldScrollX + vx) * ratio - vx);
      }

      // Re-render visible pages crisply at full HiDPI after zoom settles
      scheduleCrispPdfReRender(file, st, targetMount, opts.isGestureEnd ? 50 : 190);
    } else if (targetMount) {
      render(targetMount, file, { ribbonHost: st.ribbonHost && st.ribbonHost.isConnected ? st.ribbonHost : null });
    } else {
      A().render();
    }
  }

  async function fitWidth(file, mountEl) {
    const st = getPdfState(file);
    const root = mountEl || st.mountEl;
    if (!root || !st.pdfDoc) return;
    const scroller = root.querySelector('.pdf-scroller');
    if (!scroller) return;
    const sz = st.pageSizes[st.currentPage] || st.pageSizes[1];
    if (!sz) return;
    const availW = Math.max(240, scroller.clientWidth - 48);
    const desiredScale = availW / sz.w;
    const z = Math.round((desiredScale / BASE_SCALE) * 100);
    setZoom(z, file, root);
  }

  async function fitPage(file, mountEl) {
    const st = getPdfState(file);
    const root = mountEl || st.mountEl;
    if (!root || !st.pdfDoc) return;
    const scroller = root.querySelector('.pdf-scroller');
    if (!scroller) return;
    const sz = st.pageSizes[st.currentPage] || st.pageSizes[1];
    if (!sz) return;
    const availW = Math.max(240, scroller.clientWidth - 48);
    const availH = Math.max(200, scroller.clientHeight - 48);
    const desiredScale = Math.min(availW / sz.w, availH / sz.h);
    const z = Math.round((desiredScale / BASE_SCALE) * 100);
    setZoom(z, file, root);
  }

  async function extractPageText(file, pageNum) {
    const st = getPdfState(file);
    if (!st.pdfDoc) return '';
    const page = await st.pdfDoc.getPage(pageNum);
    const tc = await page.getTextContent();
    return (tc.items || []).map((it) => it.str || '').join(' ').replace(/\s+/g, ' ').trim();
  }

  function openPdfAiModal({ task, text, pageNum, file }) {
    const cleanText = String(text || '').trim();
    if (!cleanText) {
      A().toast('Trang PDF này không có lớp văn bản (có thể là ảnh scan).');
      return;
    }
    const title = task === 'translate' ? `AI Dịch Anh ↔ Việt (Trang ${pageNum})` : `AI Tóm tắt PDF (Trang ${pageNum})`;
    let pendingReqId = null;
    A().showModal({
      title,
      wide: true,
      hideConfirm: true,
      cancelText: 'Đóng',
      body: `
        <div class="form-row"><label>Văn bản gốc (trích từ PDF)</label>
          <div style="max-height:95px;overflow-y:auto;padding:8px 10px;border-radius:7px;background:var(--bg-chrome);font-size:12px;color:var(--text-secondary);">${S().escHtml(cleanText.slice(0, 1200))}${cleanText.length > 1200 ? '…' : ''}</div>
        </div>
        <div id="pdf-ai-status"></div>
        <div id="pdf-ai-out-wrap" style="display:none;flex-direction:column;gap:8px;">
          <textarea id="pdf-ai-textarea" rows="6" style="padding:10px;border:1px solid var(--border);border-radius:8px;background:var(--bg-surface);color:var(--text);font-size:13px;line-height:1.5;"></textarea>
          <div style="display:flex;gap:8px;justify-content:flex-end;">
            <button type="button" class="btn" id="pdf-ai-copy">Sao chép</button>
            <button type="button" class="btn btn-primary" id="pdf-ai-to-docs">Tạo tài liệu Docs từ kết quả</button>
          </div>
        </div>`,
      onOpen: (box, close) => {
        const stBox = box.querySelector('#pdf-ai-status');
        const outWrap = box.querySelector('#pdf-ai-out-wrap');
        const outArea = box.querySelector('#pdf-ai-textarea');

        const run = async () => {
          outWrap.style.display = 'none';
          if (!G().isConfigured()) {
            stBox.innerHTML = `<div class="ai-status-banner warn"><div>Chưa nhập Gemini API Key miễn phí.</div><button type="button" class="btn btn-sm btn-primary" id="pdf-ai-cfg">Mở Cài đặt AI</button></div>`;
            stBox.querySelector('#pdf-ai-cfg').onclick = () => { close(); A().openAiSettingsModal(); };
            return;
          }
          stBox.innerHTML = `<div class="ai-status-banner loading"><div style="display:flex;align-items:center;gap:9px;"><span class="ai-spinner"></span><span>Gemini đang xử lý...</span></div><button type="button" class="btn btn-sm btn-danger" id="pdf-ai-cancel">Hủy</button></div>`;
          stBox.querySelector('#pdf-ai-cancel').onclick = () => { if (pendingReqId) G().cancelRequest(pendingReqId); };
          try {
            const res = await G().runDocAiTask({
              task,
              text: cleanText.slice(0, 12000),
              onCancelReady: (id) => { pendingReqId = id; }
            });
            stBox.innerHTML = `<div class="ai-status-banner ok"><span>✓ Hoàn tất bởi <b>${S().escHtml(res.model)}</b> (${res.latencyMs}ms)</span></div>`;
            outArea.value = res.text;
            outWrap.style.display = 'flex';
          } catch (err) {
            if (err && err.code === 'ABORTED') {
              stBox.innerHTML = `<div class="ai-status-banner loading"><span>Đã hủy yêu cầu.</span><button type="button" class="btn btn-sm" id="pdf-ai-retry">Thử lại</button></div>`;
            } else {
              const is429 = err && err.code === 'RATE_LIMIT_429';
              stBox.innerHTML = `<div class="ai-status-banner ${is429 ? 'warn' : 'err'}"><div style="flex:1;">${S().escHtml((err && err.userMessage) || 'Lỗi gọi Gemini AI')}</div><button type="button" class="btn btn-sm btn-primary" id="pdf-ai-retry">Thử lại</button></div>`;
            }
            const rt = stBox.querySelector('#pdf-ai-retry');
            if (rt) rt.onclick = run;
          } finally {
            pendingReqId = null;
          }
        };

        box.querySelector('#pdf-ai-copy').onclick = () => {
          if (navigator.clipboard) navigator.clipboard.writeText(outArea.value).catch(() => {});
          A().toast('Đã sao chép kết quả AI.');
        };
        box.querySelector('#pdf-ai-to-docs').onclick = () => {
          const html = `<h1>${S().escHtml(file.title)} — ${task === 'translate' ? 'Bản dịch' : 'Tóm tắt'} Trang ${pageNum}</h1>` +
            outArea.value.trim().split(/\n{2,}/).map((p) => `<p>${S().escHtml(p).replace(/\n/g, '<br>')}</p>`).join('');
          close();
          A().registerImportedWordFile({ title: `${file.title} (AI Trang ${pageNum})`, html });
        };

        run();
      }
    });
  }

  function showPdfSelectionToolbar(text, rect, file) {
    hidePdfFloatingBar();
    const bar = document.createElement('div');
    bar.className = 'floating-mini-toolbar pdf-floating-toolbar';
    bar.id = 'pdf-floating-toolbar';
    bar.innerHTML = `
      <button type="button" data-pdf-sel="copy">${window.icon('copy', 13)}<span>Sao chép</span></button>
      <span class="fmt-sep"></span>
      <button type="button" class="fmt-ai-trigger" data-pdf-sel="summarize">${window.icon('ai', 14)}<span>AI Tóm tắt</span></button>
      <button type="button" data-pdf-sel="translate">${window.icon('ai', 13)}<span>Dịch Anh↔Việt</span></button>
      <span class="fmt-sep"></span>
      <button type="button" data-pdf-sel="toDocs">${window.icon('wordBadge', 14)}<span>Chép sang Docs</span></button>`;
    document.body.appendChild(bar);
    const bw = bar.offsetWidth || 340;
    const left = Math.max(8, Math.min(window.innerWidth - bw - 8, rect.left + rect.width / 2 - bw / 2));
    const top = rect.top > 92 ? (rect.top - 44) : (rect.bottom + 8);
    bar.style.left = left + 'px';
    bar.style.top = Math.max(46, Math.min(window.innerHeight - 54, top)) + 'px';

    bar.querySelectorAll('button').forEach((b) => {
      b.onpointerdown = (e) => { e.preventDefault(); e.stopPropagation(); };
    });
    bar.querySelector('[data-pdf-sel="copy"]').onclick = () => {
      if (navigator.clipboard) navigator.clipboard.writeText(text).catch(() => {});
      hidePdfFloatingBar();
      A().toast('Đã sao chép văn bản PDF.');
    };
    bar.querySelector('[data-pdf-sel="summarize"]').onclick = () => {
      hidePdfFloatingBar();
      openPdfAiModal({ task: 'summarize', text, pageNum: getPdfState(file).currentPage, file });
    };
    bar.querySelector('[data-pdf-sel="translate"]').onclick = () => {
      hidePdfFloatingBar();
      openPdfAiModal({ task: 'translate', text, pageNum: getPdfState(file).currentPage, file });
    };
    bar.querySelector('[data-pdf-sel="toDocs"]').onclick = () => {
      hidePdfFloatingBar();
      const html = `<h2>Trích dẫn từ ${S().escHtml(file.title)} (Trang ${getPdfState(file).currentPage})</h2><blockquote>${S().escHtml(text).replace(/\n/g, '<br>')}</blockquote><p><br></p>`;
      A().registerImportedWordFile({ title: `Trích dẫn - ${file.title}`, html });
    };
  }

  async function renderTextLayerSafe(page, textLayerEl, viewport) {
    textLayerEl.innerHTML = '';
    textLayerEl.style.setProperty('--scale-factor', String(viewport.scale));
    let textContent = null;
    try {
      textContent = await page.getTextContent();
    } catch (_) {
      return;
    }
    if (!textContent || !Array.isArray(textContent.items) || !textContent.items.length) return;

    if (window.pdfjsLib && typeof window.pdfjsLib.renderTextLayer === 'function') {
      try {
        const task = window.pdfjsLib.renderTextLayer({
          textContentSource: textContent,
          container: textLayerEl,
          viewport,
          textDivs: []
        });
        await task.promise;
        return;
      } catch (_) {
        textLayerEl.innerHTML = '';
      }
    }

    // Fallback manual positioning using PDF.js transform matrix
    textContent.items.forEach((item) => {
      if (!item || !item.str) return;
      const tx = window.pdfjsLib.Util.transform(viewport.transform, item.transform);
      const fontHeight = Math.hypot(tx[2], tx[3]) || 12;
      const span = document.createElement('span');
      span.textContent = item.str;
      span.style.left = tx[4] + 'px';
      span.style.top = (tx[5] - fontHeight) + 'px';
      span.style.fontSize = fontHeight + 'px';
      span.style.fontFamily = 'sans-serif';
      textLayerEl.appendChild(span);
    });
  }

  async function renderSinglePage(file, st, pageNum, cardEl, scrollerEl, gen) {
    if (st.renderGen !== gen || !st.pdfDoc || st.renderedPages.has(pageNum)) return;
    st.renderedPages.add(pageNum);
    try {
      const page = await st.pdfDoc.getPage(pageNum);
      if (st.renderGen !== gen || !cardEl.isConnected) return;

      const baseVp = page.getViewport({ scale: 1 });
      const scale = BASE_SCALE * (st.zoom / 100);
      const viewport = page.getViewport({ scale });
      const dpr = Math.min(window.devicePixelRatio || 1, 2);

      const cssW = Math.round(viewport.width);
      const cssH = Math.round(viewport.height);
      cardEl.style.width = cssW + 'px';
      cardEl.style.height = cssH + 'px';

      let canvas = cardEl.querySelector('canvas.pdf-render-canvas');
      if (!canvas) {
        canvas = document.createElement('canvas');
        canvas.className = 'pdf-render-canvas';
        cardEl.insertBefore(canvas, cardEl.firstChild);
      }
      canvas.width = Math.max(1, Math.round(cssW * dpr));
      canvas.height = Math.max(1, Math.round(cssH * dpr));
      canvas.style.width = cssW + 'px';
      canvas.style.height = cssH + 'px';

      const ctx = canvas.getContext('2d');
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, cssW, cssH);

      await page.render({ canvasContext: ctx, viewport }).promise;
      if (st.renderGen !== gen || !cardEl.isConnected) return;

      let textLayer = cardEl.querySelector('.pdf-text-layer');
      if (!textLayer) {
        textLayer = document.createElement('div');
        textLayer.className = 'pdf-text-layer';
        cardEl.appendChild(textLayer);
      }
      textLayer.dataset.renderScale = String(scale);
      textLayer.style.transform = '';
      st.zoomedRenderScale = scale;
      await renderTextLayerSafe(page, textLayer, viewport);
      if (st.renderGen !== gen || !cardEl.isConnected) return;

      const pd = ensurePdfData(file);
      if (Ink()) {
        if (cardEl._pdfInkHandle && cardEl._pdfInkHandle.syncResolution) {
          cardEl._pdfInkHandle.redraw();
        } else {
          const handle = Ink().attachSurface({
            hostEl: cardEl,
            scrollerEl,
            logicalW: Math.round(baseVp.width),
            logicalH: Math.round(baseVp.height),
            getStrokes: () => pd.pageInk[pageNum] || [],
            setStrokes: (next) => {
              pd.pageInk[pageNum] = next;
              commitInkChange(file, st.mountEl);
            },
            isVisible: () => pd.inkVisible !== false,
            getZoom: () => st.zoom,
            surfaceId: `${file.id}:p${pageNum}`,
            onRefreshToolbar: () => A().render(),
            onSetZoom: (z, opts) => { setZoom(z, file, st.mountEl, opts); }
          });
          if (handle) {
            cardEl._pdfInkHandle = handle;
            st.inkHandles.push(handle);
          }
        }
      }
    } catch (err) {
      st.renderedPages.delete(pageNum);
      if (!cardEl.querySelector('.pdf-page-err')) {
        cardEl.insertAdjacentHTML('beforeend', `<div class="pdf-page-err">Không thể vẽ trang ${pageNum}: ${S().escHtml((err && err.message) || '')}</div>`);
      }
    }
  }

  async function renderSingleThumb(st, pageNum, thumbCard, gen) {
    if (st.renderGen !== gen || !st.pdfDoc || st.renderedThumbs.has(pageNum)) return;
    st.renderedThumbs.add(pageNum);
    try {
      const page = await st.pdfDoc.getPage(pageNum);
      if (st.renderGen !== gen || !thumbCard.isConnected) return;
      const baseVp = page.getViewport({ scale: 1 });
      const scale = 128 / baseVp.width;
      const vp = page.getViewport({ scale });
      const canvas = thumbCard.querySelector('canvas');
      if (!canvas) return;
      canvas.width = Math.max(1, Math.round(vp.width));
      canvas.height = Math.max(1, Math.round(vp.height));
      const ctx = canvas.getContext('2d');
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      await page.render({ canvasContext: ctx, viewport: vp }).promise;
    } catch (_) {
      st.renderedThumbs.delete(pageNum);
    }
  }

  async function ensurePdfLoaded(file, st) {
    if (st.pdfDoc) return st.pdfDoc;
    if (!window.pdfjsLib) throw new Error('Thư viện PDF.js chưa được nạp.');
    const bytes = await S().loadPdfBytes(file);
    const loadingTask = window.pdfjsLib.getDocument({
      data: bytes.slice(),
      useSystemFonts: true
    });
    const doc = await loadingTask.promise;
    st.pdfDoc = doc;
    st.pageCount = doc.numPages;
    ensurePdfData(file).pageCount = doc.numPages;
    for (let p = 1; p <= doc.numPages; p++) {
      const pg = await doc.getPage(p);
      const vp = pg.getViewport({ scale: 1 });
      st.pageSizes[p] = { w: Math.round(vp.width), h: Math.round(vp.height) };
    }
    return doc;
  }

  async function render(mountEl, file, opts = {}) {
    if (!mountEl || !file) return;
    const st = getPdfState(file);
    ensurePdfData(file);
    cleanupDomHandles(st);
    hidePdfFloatingBar();

    st.renderGen += 1;
    const gen = st.renderGen;
    st.mountEl = mountEl;
    if (opts.ribbonHost) mountRibbon(opts.ribbonHost, mountEl, file);

    const pd = file.pdfData;
    const inkOn = Ink() && Ink().toolConfig.enabled;
    mountEl.innerHTML = `
      <div class="pdf-shell">
        ${st.showThumbs ? `
          <aside class="pdf-thumbs-pane">
            <div class="pane-header"><span>Trang PDF (${st.pageCount})</span><button class="icon-act" style="width:22px;height:22px;" data-pdf-close-thumbs>${window.icon('close', 13)}</button></div>
            <div class="pdf-thumbs-list"></div>
          </aside>` : ''}
        <div class="pdf-center">
          ${inkOn ? Ink().renderInkToolbarHtml({ visible: pd.inkVisible !== false, strokeCount: totalStrokeCount(pd), onPrefix: file.id, surfaceId: `${file.id}:p${st.currentPage}` }) : ''}
          <div class="pdf-scroller">
            <div class="pdf-loading-state"><span class="ai-spinner"></span><span>Đang kết xuất tài liệu PDF...</span></div>
          </div>
        </div>
      </div>`;

    const closeThumbs = mountEl.querySelector('[data-pdf-close-thumbs]');
    if (closeThumbs) closeThumbs.onclick = () => { st.showThumbs = false; A().render(); };

    const scroller = mountEl.querySelector('.pdf-scroller');
    if (Ink()) {
      Ink().bindInkToolbar(mountEl, {
        surfaceId: `${file.id}:p${st.currentPage}`,
        getStrokes: () => pd.pageInk[st.currentPage] || [],
        setStrokes: (next) => {
          pd.pageInk[st.currentPage] = next;
          commitInkChange(file, mountEl);
          redrawAllInkCanvases(st);
        },
        isVisible: () => pd.inkVisible !== false,
        setVisible: (v) => {
          pd.inkVisible = v;
          file.updatedAt = Date.now();
          A().scheduleSave(file);
          redrawAllInkCanvases(st);
        },
        onRefresh: () => A().render()
      });
    }

    scroller.addEventListener('scroll', hidePdfFloatingBar, { passive: true });
    scroller.addEventListener('pointerup', () => {
      if (Ink() && Ink().toolConfig.enabled && Ink().toolConfig.allowMouse) return;
      setTimeout(() => {
        const sel = window.getSelection();
        if (!sel || sel.isCollapsed || !sel.rangeCount) { hidePdfFloatingBar(); return; }
        const text = sel.toString().trim();
        if (!text) { hidePdfFloatingBar(); return; }
        const r = sel.getRangeAt(0);
        if (!scroller.contains(r.commonAncestorContainer)) { hidePdfFloatingBar(); return; }
        const rect = r.getBoundingClientRect();
        if (rect && (rect.width > 0 || rect.height > 0)) {
          showPdfSelectionToolbar(text, rect, file);
        }
      }, 30);
    });

    try {
      const pdfDoc = await ensurePdfLoaded(file, st);
      if (st.renderGen !== gen || !scroller.isConnected) return;
      updateStatsBar(file);
      if (st.ribbonHost && st.ribbonHost.isConnected) mountRibbon(st.ribbonHost, mountEl, file);

      const scale = BASE_SCALE * (st.zoom / 100);
      scroller.innerHTML = '';
      const listEl = mountEl.querySelector('.pdf-thumbs-list');
      if (listEl) listEl.innerHTML = '';

      for (let p = 1; p <= pdfDoc.numPages; p++) {
        const sz = st.pageSizes[p] || { w: 595, h: 842 };
        const card = document.createElement('div');
        card.className = 'pdf-page-card';
        card.dataset.pageNum = String(p);
        card.style.width = Math.round(sz.w * scale) + 'px';
        card.style.height = Math.round(sz.h * scale) + 'px';
        card.innerHTML = `<span class="pdf-page-badge">Trang ${p}</span>`;
        scroller.appendChild(card);

        if (listEl) {
          const th = document.createElement('button');
          th.type = 'button';
          th.className = `pdf-thumb-card ${p === st.currentPage ? 'active' : ''}`;
          th.dataset.pdfThumb = String(p);
          th.innerHTML = `<canvas></canvas><span>${p}</span>`;
          th.onclick = () => goToPage(p, file, mountEl);
          listEl.appendChild(th);
        }
      }

      // Immediately render first pages so content is visible right away
      const eagerCount = Math.min(3, pdfDoc.numPages);
      for (let p = 1; p <= eagerCount; p++) {
        const card = scroller.querySelector(`.pdf-page-card[data-page-num="${p}"]`);
        if (card) renderSinglePage(file, st, p, card, scroller, gen);
        if (listEl) {
          const th = listEl.querySelector(`.pdf-thumb-card[data-pdf-thumb="${p}"]`);
          if (th) renderSingleThumb(st, p, th, gen);
        }
      }

      if (typeof IntersectionObserver !== 'undefined') {
        st.pageObserver = new IntersectionObserver((entries) => {
          entries.forEach((entry) => {
            const p = Number(entry.target.dataset.pageNum);
            if (entry.isIntersecting) {
              renderSinglePage(file, st, p, entry.target, scroller, gen);
              if (entry.intersectionRatio >= 0.45 && st.currentPage !== p) {
                st.currentPage = p;
                updateStatsBar(file);
                const jump = st.ribbonHost && st.ribbonHost.querySelector('[data-pdf-jump]');
                if (jump) jump.value = String(p);
                mountEl.querySelectorAll('.pdf-thumb-card').forEach((t) => {
                  t.classList.toggle('active', Number(t.dataset.pdfThumb) === p);
                });
                syncInkToolbarUi(file, mountEl);
              }
            }
          });
        }, { root: scroller, rootMargin: '800px 0px', threshold: [0, 0.45] });
        scroller.querySelectorAll('.pdf-page-card').forEach((c) => st.pageObserver.observe(c));

        if (listEl) {
          st.thumbObserver = new IntersectionObserver((entries) => {
            entries.forEach((entry) => {
              if (entry.isIntersecting) {
                renderSingleThumb(st, Number(entry.target.dataset.pdfThumb), entry.target, gen);
              }
            });
          }, { root: listEl, rootMargin: '250px 0px' });
          listEl.querySelectorAll('.pdf-thumb-card').forEach((t) => st.thumbObserver.observe(t));
        }
      }
    } catch (err) {
      if (st.renderGen !== gen || !scroller.isConnected) return;
      st.errorMsg = (err && err.message) || 'Không thể mở tệp PDF này.';
      scroller.innerHTML = `
        <div class="pdf-error-state">
          ${window.icon('pdfBadge', 48)}
          <h3>Không thể hiển thị tệp PDF</h3>
          <p>${S().escHtml(st.errorMsg)}</p>
          <p style="font-size:12px;color:var(--text-muted);">Hệ thống đã chặn hiển thị ký tự nhị phân thô để bảo vệ màn hình làm việc.</p>
        </div>`;
    }
  }

  function runAction(act, file, mountEl) {
    const st = getPdfState(file);
    const root = mountEl || st.mountEl;
    switch (act) {
      case 'toggleThumbs': st.showThumbs = !st.showThumbs; A().render(); break;
      case 'prevPage': goToPage(st.currentPage - 1, file, root); break;
      case 'nextPage': goToPage(st.currentPage + 1, file, root); break;
      case 'zoomIn': setZoom(st.zoom + 15, file, root); break;
      case 'zoomOut': setZoom(st.zoom - 15, file, root); break;
      case 'zoomReset': setZoom(100, file, root); break;
      case 'fitWidth': fitWidth(file, root); break;
      case 'toggleInk': A().toggleInkLayer(); break;
      case 'stylusSettings': if (Ink() && Ink().openStylusSettingsModal) Ink().openStylusSettingsModal(() => A().render()); break;
      case 'undo': undo(file, root); break;
      case 'redo': redo(file, root); break;
      case 'clearPageInk': {
        const pd = ensurePdfData(file);
        pd.pageInk[st.currentPage] = [];
        commitInkChange(file, root);
        redrawAllInkCanvases(st);
        A().toast(`Đã xóa nét bút trên trang ${st.currentPage}.`);
        break;
      }
      case 'aiSummarizePage':
        extractPageText(file, st.currentPage).then((t) => openPdfAiModal({ task: 'summarize', text: t, pageNum: st.currentPage, file }));
        break;
      case 'aiTranslatePage':
        extractPageText(file, st.currentPage).then((t) => openPdfAiModal({ task: 'translate', text: t, pageNum: st.currentPage, file }));
        break;
      case 'pageToDocs':
        extractPageText(file, st.currentPage).then((t) => {
          if (!t) { A().toast('Trang này không có lớp văn bản để chuyển sang Docs.'); return; }
          const html = `<h1>${S().escHtml(file.title)} (Trang ${st.currentPage})</h1>` +
            t.split(/\n+/).map((p) => `<p>${S().escHtml(p)}</p>`).join('');
          A().registerImportedWordFile({ title: `${file.title} - Trang ${st.currentPage}`, html });
        });
        break;
      case 'exportAnnotated': A().printDocById(file.id); break;
      case 'exportOriginal': A().exportDocNative(file.id, 'pdf'); break;
      case 'versions': A().openVersionHistory(file.id); break;
    }
  }

  function handleShortcut(e, file, mountEl) {
    const mod = e.ctrlKey || e.metaKey;
    const k = (e.key || '').toLowerCase();
    const tag = (e.target && e.target.tagName) || '';
    if (tag === 'INPUT' || tag === 'TEXTAREA') return false;
    if (mod && k === 'z') { e.preventDefault(); if (e.shiftKey) redo(file, mountEl); else undo(file, mountEl); return true; }
    if (mod && k === 'y') { e.preventDefault(); redo(file, mountEl); return true; }
    if (mod && k === 'p') { e.preventDefault(); A().printDocById(file.id); return true; }
    if (e.key === 'PageDown') { e.preventDefault(); runAction('nextPage', file, mountEl); return true; }
    if (e.key === 'PageUp') { e.preventDefault(); runAction('prevPage', file, mountEl); return true; }
    return false;
  }

  function getCommands(file, mountEl) {
    const go = (act) => () => runAction(act, file, mountEl);
    return [
      { label: 'PDF: Vừa chiều ngang màn hình (Fit Width)', group: 'PDF Viewer', icon: 'focus', act: go('fitWidth') },
      { label: 'PDF: Bật/tắt thanh trang thu nhỏ', group: 'PDF Viewer', icon: 'panelRight', act: go('toggleThumbs') },
      { label: 'PDF: Bật/tắt Lớp chú thích Bút Lenovo', group: 'PDF Viewer', icon: 'stylus', shortcut: 'Alt+I', act: go('toggleInk') },
      { label: 'PDF: ✨ AI Tóm tắt trang hiện tại', group: 'PDF AI', icon: 'ai', act: go('aiSummarizePage') },
      { label: 'PDF: ✨ AI Dịch Anh ↔ Việt trang hiện tại', group: 'PDF AI', icon: 'ai', act: go('aiTranslatePage') },
      { label: 'PDF: Chuyển nội dung trang sang tài liệu Docs', group: 'PDF Viewer', icon: 'wordBadge', act: go('pageToDocs') },
      { label: 'PDF: In / Xuất PDF kèm chú thích bút cảm ứng', group: 'PDF Viewer', icon: 'pdf', act: go('exportAnnotated') },
      { label: 'PDF: Tải / Xuất tệp PDF gốc', group: 'PDF Viewer', icon: 'export', act: go('exportOriginal') }
    ];
  }

  async function buildPrintStage(file) {
    const st = getPdfState(file);
    const pd = ensurePdfData(file);
    const pdfDoc = await ensurePdfLoaded(file, st);
    const pagesHtml = [];
    let firstW = 595, firstH = 842;

    for (let p = 1; p <= pdfDoc.numPages; p++) {
      const page = await pdfDoc.getPage(p);
      const baseVp = page.getViewport({ scale: 1 });
      if (p === 1) { firstW = baseVp.width; firstH = baseVp.height; }
      const renderVp = page.getViewport({ scale: 1.6 });
      const canvas = document.createElement('canvas');
      canvas.width = Math.max(1, Math.round(renderVp.width));
      canvas.height = Math.max(1, Math.round(renderVp.height));
      const ctx = canvas.getContext('2d');
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      await page.render({ canvasContext: ctx, viewport: renderVp }).promise;
      const dataUrl = canvas.toDataURL('image/png');
      const inkSvg = (Ink() && pd.inkVisible !== false)
        ? Ink().strokesToSvgOverlay(pd.pageInk[p] || [], Math.round(baseVp.width), Math.round(baseVp.height))
        : '';
      pagesHtml.push(`
        <div class="print-pdf-page" style="position:relative;width:100%;height:${firstW > firstH ? '208.5mm' : '295.5mm'};display:flex;align-items:center;justify-content:center;margin:0 auto;${p === pdfDoc.numPages ? 'page-break-after:auto;break-after:auto;' : 'page-break-after:always;break-after:page;'}background:#FFFFFF;overflow:hidden;">
          <div style="position:relative;max-width:100%;max-height:100%;width:auto;height:auto;display:inline-block;">
            <img src="${dataUrl}" style="display:block;max-width:${firstW > firstH ? '297mm' : '210mm'};max-height:${firstW > firstH ? '208mm' : '295mm'};width:auto;height:auto;">
            ${inkSvg}
          </div>
        </div>`);
    }
    return { landscape: firstW > firstH, html: pagesHtml.join('') };
  }

  window.OfficePDF = {
    render,
    mountRibbon,
    undo,
    redo,
    getZoom: (file) => getPdfState(file).zoom,
    setZoom,
    fitWidth,
    fitPage,
    updateStatsBar,
    handleShortcut,
    runAction,
    getCommands,
    buildPrintStage
  };
})();
