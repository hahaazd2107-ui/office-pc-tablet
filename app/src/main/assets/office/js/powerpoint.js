/* ============================================================================
   Gehihi Office PC v7.0 — Presentation Engine (100% Offline)
   49 Vector Shapes, 22 Transitions, 16 Animations, 8 SmartArt Diagrams,
   Multi-Select (Shift+Click & Marquee), Alt+Drag Clone, Shift+Resize Lock,
   Full Copy/Cut/Paste & Style Painter, Zoom 25%–300%, PC Keyboard & Mouse UX
   ============================================================================ */
(function () {
  const S = () => window.OfficeStorage;
  const A = () => window.OfficeApp;
  const T = () => window.OfficeTools;
  const F = () => window.OfficeFonts;
  const CB = () => window.OfficeClipboard;

  const SHAPE_CATEGORIES = [
    {
      id: 'basic',
      label: 'Hình cơ bản',
      items: [
        { key: 'rect', label: 'Chữ nhật' },
        { key: 'roundRect', label: 'Bo góc' },
        { key: 'snipRect', label: 'Cắt góc' },
        { key: 'pill', label: 'Viên thuốc' },
        { key: 'circle', label: 'Hình tròn' },
        { key: 'triangle', label: 'Tam giác' },
        { key: 'rightTriangle', label: 'Tam giác vuông' },
        { key: 'diamond', label: 'Hình thoi' },
        { key: 'parallelogram', label: 'Bình hành' },
        { key: 'trapezoid', label: 'Hình thang' },
        { key: 'pentagon', label: 'Ngũ giác' },
        { key: 'hexagon', label: 'Lục giác' },
        { key: 'octagon', label: 'Bát giác' },
        { key: 'donut', label: 'Hình nhẫn' },
        { key: 'frame', label: 'Khung viền' },
        { key: 'cross', label: 'Chữ thập' }
      ]
    },
    {
      id: 'symbols',
      label: 'Biểu tượng',
      items: [
        { key: 'heart', label: 'Trái tim' },
        { key: 'lightning', label: 'Tia sét' },
        { key: 'moonShape', label: 'Mặt trăng' },
        { key: 'cloud', label: 'Đám mây' },
        { key: 'shield', label: 'Khiên' },
        { key: 'drop', label: 'Giọt nước' }
      ]
    },
    {
      id: 'arrows',
      label: 'Mũi tên',
      items: [
        { key: 'arrow', label: 'Mũi tên phải' },
        { key: 'arrowLeft', label: 'Mũi tên trái' },
        { key: 'arrowUp', label: 'Mũi tên lên' },
        { key: 'arrowDown', label: 'Mũi tên xuống' },
        { key: 'arrowLR', label: 'Hai chiều ngang' },
        { key: 'arrowUD', label: 'Hai chiều dọc' },
        { key: 'chevron', label: 'Mũi tên V' },
        { key: 'notchedArrow', label: 'Mũi tên khía' },
        { key: 'bentArrow', label: 'Mũi tên cong' }
      ]
    },
    {
      id: 'flowchart',
      label: 'Lưu đồ',
      items: [
        { key: 'flowProcess', label: 'Tiến trình' },
        { key: 'flowDecision', label: 'Quyết định' },
        { key: 'flowData', label: 'Dữ liệu' },
        { key: 'flowTerminator', label: 'Bắt đầu / KT' },
        { key: 'flowDocument', label: 'Tài liệu' },
        { key: 'flowDatabase', label: 'CSDL' },
        { key: 'flowManual', label: 'Thao tác tay' }
      ]
    },
    {
      id: 'stars',
      label: 'Sao & Băng rôn',
      items: [
        { key: 'star4', label: 'Sao 4 cánh' },
        { key: 'star', label: 'Sao 5 cánh' },
        { key: 'star6', label: 'Sao 6 cánh' },
        { key: 'burst12', label: 'Sao nổ 12' },
        { key: 'badge', label: 'Huy hiệu' },
        { key: 'ribbonBanner', label: 'Ruy-băng' }
      ]
    },
    {
      id: 'callouts',
      label: 'Hộp thoại & Đường',
      items: [
        { key: 'callout', label: 'Hộp thoại vuông' },
        { key: 'calloutOval', label: 'Hộp thoại tròn' },
        { key: 'calloutCloud', label: 'Đám mây nghĩ' },
        { key: 'line', label: 'Đường thẳng' },
        { key: 'arrowLine', label: 'Đường mũi tên' }
      ]
    }
  ];

  const SHAPES = SHAPE_CATEGORIES.flatMap((c) => c.items.map((it) => ({ ...it, category: c.id, categoryLabel: c.label })));

  const GRADIENT_PRESETS = [
    { id: 'none', label: 'Đơn sắc', stops: null },
    { id: 'aurora', label: 'Antigravity', stops: ['#06B6D4', '#6366F1'] },
    { id: 'officeBlue', label: 'Xanh Office', stops: ['#1D4ED8', '#0EA5E9'] },
    { id: 'sunset', label: 'Cam Slides', stops: ['#EA580C', '#F59E0B'] },
    { id: 'emerald', label: 'Ngọc bích', stops: ['#059669', '#14B8A6'] },
    { id: 'berry', label: 'Tím Hồng', stops: ['#7C3AED', '#EC4899'] },
    { id: 'crimson', label: 'Đỏ Ruby', stops: ['#B91C1C', '#F43F5E'] },
    { id: 'midnight', label: 'Đêm Vũ trụ', stops: ['#0F172A', '#334155'] },
    { id: 'gold', label: 'Vàng Kim', stops: ['#B45309', '#FCD34D'] }
  ];

  const TRANSITIONS = [
    { key: 'none', label: 'Không', cat: 'Tinh tế' },
    { key: 'fade', label: 'Mờ dần', cat: 'Tinh tế' },
    { key: 'dissolve', label: 'Hòa tan', cat: 'Tinh tế' },
    { key: 'flash', label: 'Chớp sáng', cat: 'Tinh tế' },
    { key: 'push', label: 'Đẩy ngang', cat: 'Quét & Rèm' },
    { key: 'pushUp', label: 'Đẩy lên', cat: 'Quét & Rèm' },
    { key: 'slide', label: 'Trượt mượt', cat: 'Quét & Rèm' },
    { key: 'uncover', label: 'Kéo mở', cat: 'Quét & Rèm' },
    { key: 'wipeRight', label: 'Quét ngang', cat: 'Quét & Rèm' },
    { key: 'wipeDown', label: 'Quét xuống', cat: 'Quét & Rèm' },
    { key: 'splitV', label: 'Rèm ngang', cat: 'Quét & Rèm' },
    { key: 'splitH', label: 'Rèm dọc', cat: 'Quét & Rèm' },
    { key: 'circleReveal', label: 'Vòng Iris', cat: 'Ấn tượng' },
    { key: 'diamondReveal', label: 'Hình thoi', cat: 'Ấn tượng' },
    { key: 'blinds', label: 'Mành chớp', cat: 'Ấn tượng' },
    { key: 'zoom', label: 'Phóng tới', cat: 'Không gian 3D' },
    { key: 'zoomOut', label: 'Thu xa', cat: 'Không gian 3D' },
    { key: 'cube', label: 'Khối 3D', cat: 'Không gian 3D' },
    { key: 'flip', label: 'Lật 3D', cat: 'Không gian 3D' },
    { key: 'fallOver', label: 'Đổ trang', cat: 'Không gian 3D' },
    { key: 'vortex', label: 'Xoay Vortex', cat: 'Ấn tượng' },
    { key: 'ripple', label: 'Sóng lan', cat: 'Ấn tượng' }
  ];

  const ANIMATIONS = [
    { key: 'none', label: 'Không' },
    { key: 'fadeIn', label: 'Hiện dần' },
    { key: 'flyUp', label: 'Bay lên' },
    { key: 'flyDown', label: 'Từ trên' },
    { key: 'flyLeft', label: 'Từ trái' },
    { key: 'flyRight', label: 'Từ phải' },
    { key: 'zoomIn', label: 'Phóng to' },
    { key: 'bounceIn', label: 'Nảy nhẹ' },
    { key: 'elasticIn', label: 'Đàn hồi' },
    { key: 'wipeIn', label: 'Quét lộ' },
    { key: 'flip3d', label: 'Lật 3D' },
    { key: 'dropIn', label: 'Rơi xuống' },
    { key: 'spinIn', label: 'Xoay vào' },
    { key: 'floatUp', label: 'Lơ lửng' },
    { key: 'pulse', label: 'Nhịp đập' },
    { key: 'teeter', label: 'Lắc nhẹ' }
  ];

  const Ink = () => window.OfficeInk;
  const AI = () => window.GeminiService;
  const states = {};
  const mounts = {};
  function newState() {
    return {
      activeTab: 'home', ribbonCollapsed: false, showInspector: true, showGrid: false,
      notesCollapsed: false, sorterMode: false, slideIdx: 0, selectedElId: null, selectedElIds: [], editingElId: null,
      zoom: 100, docId: null, undoStack: [], redoStack: [], lastJson: '',
      presenterTimerSec: 0, presenterRunning: false, presenterInterval: null,
      inkHandle: null, smartLayoutBanner: null
    };
  }
  let state = newState();
  let activePptFileRef = null;
  let lastSlideClipMeta = { slideId: null, plain: '' };
  let pendingKeyPasteTimer = null;

  function use(file, mountEl) {
    if (!file) return state;
    activePptFileRef = file;
    state = states[file.id] || (states[file.id] = newState());
    if (!Array.isArray(state.selectedElIds)) state.selectedElIds = state.selectedElId ? [state.selectedElId] : [];
    if (mountEl) mounts[file.id] = mountEl;
    return state;
  }
  function mountOf(file) {
    const m = mounts[file.id];
    return m && m.isConnected ? m : document;
  }

  let showOverlayEl = null;
  let presenterOverlayEl = null;
  let autoPlayTimer = null;
  let inkTool = 'none'; // none | laser | pen | hilite
  let shapeSvgSeq = 0;

  function getDims(file) {
    return ((file.pptData && file.pptData.aspect) || '16:9') === '4:3' ? { w: 960, h: 720 } : { w: 960, h: 540 };
  }

  function currentSlide(file) {
    const slides = (file.pptData && file.pptData.slides) || [];
    if (!slides.length) file.pptData.slides = [S().makeSlide()];
    state.slideIdx = Math.max(0, Math.min(file.pptData.slides.length - 1, state.slideIdx));
    return file.pptData.slides[state.slideIdx];
  }

  function setSelection(ids) {
    const arr = Array.isArray(ids) ? ids : (ids ? [ids] : []);
    const uniq = Array.from(new Set(arr.filter(Boolean)));
    state.selectedElIds = uniq;
    state.selectedElId = uniq.length ? uniq[uniq.length - 1] : null;
  }

  function clearSelection() {
    state.selectedElIds = [];
    state.selectedElId = null;
    state.editingElId = null;
  }

  function isElSelected(id) {
    if (!id) return false;
    return (Array.isArray(state.selectedElIds) && state.selectedElIds.includes(id)) || state.selectedElId === id;
  }

  function selectedEl(file) {
    return currentSlide(file).elements.find((e) => e.id === state.selectedElId) || null;
  }

  function selectedEls(file) {
    const sl = currentSlide(file);
    const idSet = new Set(state.selectedElIds && state.selectedElIds.length ? state.selectedElIds : (state.selectedElId ? [state.selectedElId] : []));
    return sl.elements.filter((e) => idSet.has(e.id));
  }

  function ensureHistory(file) {
    if (state.docId !== file.id) {
      state.docId = file.id;
      state.slideIdx = 0; clearSelection();
      const snap = JSON.stringify(file.pptData);
      state.undoStack = [snap]; state.redoStack = []; state.lastJson = snap;
    }
  }

  function commitChange(file) {
    use(file);
    const snap = JSON.stringify(file.pptData);
    if (snap !== state.lastJson) {
      state.undoStack.push(snap);
      if (state.undoStack.length > 45) state.undoStack.shift();
      state.redoStack = []; state.lastJson = snap;
    }
    file.updatedAt = Date.now();
    A().scheduleSave(file);
  }

  function undo(file) {
    use(file);
    if (state.undoStack.length <= 1) return;
    state.redoStack.push(state.undoStack.pop());
    const prev = state.undoStack[state.undoStack.length - 1];
    file.pptData = JSON.parse(prev); state.lastJson = prev; clearSelection();
    A().scheduleSave(); A().render();
  }

  function redo(file) {
    use(file);
    if (!state.redoStack.length) return;
    const next = state.redoStack.pop();
    state.undoStack.push(next);
    file.pptData = JSON.parse(next); state.lastJson = next; clearSelection();
    A().scheduleSave(); A().render();
  }

  /* ==================== V7.0 SLIDES COPY / CUT / PASTE & STYLE PAINTER ==================== */
  async function copySelected(file) {
    use(file);
    const els = selectedEls(file);
    if (!els.length) { A().toast('Hãy chọn ít nhất 1 đối tượng để sao chép.'); return false; }
    const sl = currentSlide(file);
    const clones = JSON.parse(JSON.stringify(els));
    const plain = clones.map((e) => (e.text || '').trim()).filter(Boolean).join('\n') || `${clones.length} đối tượng Slide`;
    lastSlideClipMeta = { slideId: sl.id, plain };
    if (CB()) {
      CB().setSlideClip(clones);
      await CB().writeRich({ text: plain, html: '', slideEls: clones, source: file.title });
    }
    A().toast(clones.length > 1 ? `Đã sao chép ${clones.length} đối tượng.` : 'Đã sao chép đối tượng.');
    return true;
  }

  async function cutSelected(file) {
    use(file);
    const els = selectedEls(file);
    if (!els.length) { A().toast('Hãy chọn đối tượng để cắt.'); return false; }
    await copySelected(file);
    const sl = currentSlide(file);
    const delIds = new Set(els.filter((e) => !e.locked).map((e) => e.id));
    sl.elements = sl.elements.filter((x) => !delIds.has(x.id));
    clearSelection();
    commitChange(file);
    A().render();
    A().toast(delIds.size > 1 ? `Đã cắt ${delIds.size} đối tượng.` : 'Đã cắt đối tượng.');
    return true;
  }

  function insertPastedSlideElements(rawEls, file, offset = 20) {
    if (!Array.isArray(rawEls) || !rawEls.length) return false;
    use(file);
    const sl = currentSlide(file);
    const dims = getDims(file);
    const newIds = [];
    rawEls.forEach((raw) => {
      const c = JSON.parse(JSON.stringify(raw));
      c.id = S().uid('el');
      c.locked = false;
      c.x = Math.max(0, Math.min(dims.w - 40, (c.x || 80) + offset));
      c.y = Math.max(0, Math.min(dims.h - 30, (c.y || 80) + offset));
      sl.elements.push(c);
      newIds.push(c.id);
    });
    setSelection(newIds);
    state.editingElId = null;
    commitChange(file);
    A().render();
    return true;
  }

  function pasteFromPayload(payload, file) {
    if (!payload) return false;
    use(file);
    const sl = currentSlide(file);
    const dims = getDims(file);
    if (Array.isArray(payload.slideEls) && payload.slideEls.length) {
      return insertPastedSlideElements(payload.slideEls, file, 20);
    }
    if (payload.imageSrc) {
      const w = 440, h = 280;
      const imgEl = S().makeEl({
        type: 'image',
        x: Math.round((dims.w - w) / 2),
        y: Math.round((dims.h - h) / 2),
        w, h,
        src: payload.imageSrc
      });
      sl.elements.push(imgEl);
      setSelection([imgEl.id]);
      if (CB()) CB().recordHistory({ imageSrc: payload.imageSrc, text: 'Ảnh dán lên Slide', source: file.title });
      commitChange(file);
      A().render();
      A().toast('✓ Đã dán hình ảnh lên Slide.');
      return true;
    }
    const txt = String(payload.text || '').trim();
    if (txt) {
      const w = 620, h = Math.min(340, Math.max(96, 48 + txt.split('\n').length * 32));
      const tEl = S().makeEl({
        type: 'text',
        x: Math.round((dims.w - w) / 2),
        y: Math.round((dims.h - h) / 2),
        w, h,
        text: txt,
        fontSize: 24,
        color: '#1F2937'
      });
      sl.elements.push(tEl);
      setSelection([tEl.id]);
      if (CB()) CB().recordHistory({ text: txt, source: file.title });
      commitChange(file);
      A().render();
      A().toast('✓ Đã dán văn bản thành hộp chữ.');
      return true;
    }
    return false;
  }

  async function pasteIntoSlide(file, mountEl) {
    use(file, mountEl);
    const sl = currentSlide(file);
    const clip = CB() ? CB().getSlideClip() : null;
    if (clip && Array.isArray(clip.elements) && clip.elements.length) {
      const off = lastSlideClipMeta.slideId === sl.id ? 20 : 0;
      insertPastedSlideElements(clip.elements, file, off);
      A().toast(clip.elements.length > 1 ? `Đã dán ${clip.elements.length} đối tượng.` : 'Đã dán đối tượng.');
      return true;
    }
    if (CB()) {
      const sys = await CB().readSystem();
      if (pasteFromPayload(sys, file)) return true;
    }
    A().toast('Bộ nhớ tạm đang trống.');
    return false;
  }

  function pasteClipboardEntry(entry, mode, file, mountEl) {
    use(file, mountEl);
    if (!entry) return;
    if (entry.kind === 'slide-els' && Array.isArray(entry.slideEls)) {
      insertPastedSlideElements(entry.slideEls, file, 20);
      return;
    }
    pasteFromPayload({
      imageSrc: entry.imageSrc || '',
      text: entry.text || S().stripTags(entry.html || '')
    }, file);
  }

  const STYLE_COPY_KEYS = [
    'fill', 'fillGrad', 'stroke', 'strokeWidth', 'strokeStyle', 'radius', 'shadow', 'opacity',
    'fontFamily', 'fontSize', 'color', 'bold', 'italic', 'underline', 'align'
  ];

  function copyStyle(file) {
    use(file);
    const el = selectedEl(file);
    if (!el) { A().toast('Hãy chọn 1 đối tượng mẫu để sao chép kiểu dáng.'); return; }
    const stObj = {};
    STYLE_COPY_KEYS.forEach((k) => { if (el[k] !== undefined) stObj[k] = el[k]; });
    if (CB()) CB().setSlideStyleClip(stObj);
    A().toast('✓ Đã sao chép kiểu dáng đối tượng (Ctrl+Alt+V để dán kiểu).');
  }

  function pasteStyle(file) {
    use(file);
    const stObj = CB() ? CB().getSlideStyleClip() : null;
    if (!stObj) { A().toast('Chưa sao chép kiểu dáng nào (dùng Ctrl+Alt+C trước).'); return; }
    const els = selectedEls(file).filter((e) => !e.locked);
    if (!els.length) { A().toast('Hãy chọn đối tượng cần áp dụng kiểu dáng.'); return; }
    els.forEach((el) => {
      STYLE_COPY_KEYS.forEach((k) => { if (stObj[k] !== undefined) el[k] = stObj[k]; });
    });
    commitChange(file);
    A().render();
    A().toast(`✓ Đã áp dụng kiểu dáng cho ${els.length} đối tượng.`);
  }

  // System paste listener for Slides (images/screenshots, external text, and clean inline text)
  document.addEventListener('paste', async (e) => {
    if (showOverlayEl || presenterOverlayEl) return;
    if (!activePptFileRef) return;
    const hostPane = mountOf(activePptFileRef);
    if (!hostPane || hostPane === document || !hostPane.querySelector('.ppt-slide-canvas')) return;

    const tgt = e.target;
    if (tgt && tgt.closest && (tgt.closest('[data-el-text]') || tgt.closest('[data-tbl-cell]'))) {
      e.preventDefault();
      const plain = (e.clipboardData && e.clipboardData.getData('text/plain')) || '';
      if (plain) {
        try { document.execCommand('insertText', false, plain); } catch (_) {}
      }
      return;
    }
    const tag = (tgt && tgt.tagName) || '';
    if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || (tgt && tgt.isContentEditable)) return;

    // Only intercept if a PPT tab is actually visible and active
    if (document.querySelector('.modal-backdrop, .cmd-backdrop')) return;
    if (pendingKeyPasteTimer) { clearTimeout(pendingKeyPasteTimer); pendingKeyPasteTimer = null; }
    e.preventDefault();
    if (!CB()) return;
    const extracted = await CB().extractFromPasteEvent(e);
    if (extracted.imageSrc) {
      pasteFromPayload({ imageSrc: extracted.imageSrc }, activePptFileRef);
      return;
    }
    const clip = CB().getSlideClip();
    if (clip && clip.elements && clip.elements.length && (!extracted.text || extracted.text.trim() === lastSlideClipMeta.plain.trim())) {
      const sl = currentSlide(activePptFileRef);
      insertPastedSlideElements(clip.elements, activePptFileRef, lastSlideClipMeta.slideId === sl.id ? 20 : 0);
      return;
    }
    if (extracted.text) {
      pasteFromPayload({ text: extracted.text }, activePptFileRef);
      return;
    }
    pasteIntoSlide(activePptFileRef, hostPane);
  });

  function slideBgStyle(sl) {
    if (sl.bgImage) return `url('${sl.bgImage}') center/cover no-repeat`;
    return sl.bgGrad || sl.bg || '#FFFFFF';
  }

  /* ==================== 49 VECTOR SHAPES & ELEMENT RENDERERS ==================== */
  function isDarkHex(hex) {
    if (!hex || typeof hex !== 'string' || !hex.startsWith('#')) return false;
    const h = hex.length === 4 ? `#${hex[1]}${hex[1]}${hex[2]}${hex[2]}${hex[3]}${hex[3]}` : hex;
    const r = parseInt(h.slice(1, 3), 16), g = parseInt(h.slice(3, 5), 16), b = parseInt(h.slice(5, 7), 16);
    if ([r, g, b].some(Number.isNaN)) return false;
    return (0.299 * r + 0.587 * g + 0.114 * b) < 150;
  }

  function renderShapeSvg(el) {
    const rawFill = el.fill && el.fill !== 'transparent' ? el.fill : 'none';
    const stroke = el.stroke && el.stroke !== 'transparent' ? el.stroke : 'none';
    const sw = el.strokeWidth != null ? Number(el.strokeWidth) : (stroke !== 'none' ? 2 : 0);
    const s = el.shape || 'rect';
    const dash = el.strokeStyle === 'dashed' ? 'stroke-dasharray="8,5"' : el.strokeStyle === 'dotted' ? 'stroke-dasharray="2.5,3.5"' : '';
    const gradDefObj = el.fillGrad && el.fillGrad !== 'none'
      ? (typeof el.fillGrad === 'string' ? GRADIENT_PRESETS.find((g) => g.id === el.fillGrad) : { stops: el.fillGrad })
      : null;

    let defs = '';
    let fill = rawFill;
    if (gradDefObj && Array.isArray(gradDefObj.stops) && gradDefObj.stops.length >= 2) {
      const gid = `sg_${++shapeSvgSeq}`;
      defs = `<defs><linearGradient id="${gid}" x1="0%" y1="0%" x2="100%" y2="100%"><stop offset="0%" stop-color="${gradDefObj.stops[0]}"/><stop offset="100%" stop-color="${gradDefObj.stops[1]}"/></linearGradient></defs>`;
      fill = `url(#${gid})`;
    }

    if (s === 'roundRect' && !gradDefObj && (!el.strokeStyle || el.strokeStyle === 'solid')) {
      return `<div style="width:100%;height:100%;background:${el.fill || 'transparent'};border:${sw}px solid ${stroke === 'none' ? 'transparent' : stroke};border-radius:${el.radius || 14}px;"></div>`;
    }

    const attr = `fill="${fill}" stroke="${stroke}" stroke-width="${sw}" stroke-linejoin="round" ${dash}`;
    const lineCol = rawFill !== 'none' ? rawFill : (stroke !== 'none' ? stroke : '#185ABD');
    const lineW = Math.max(2, sw || 4);

    if (s === 'line') return `<svg viewBox="0 0 100 20" preserveAspectRatio="none" width="100%" height="100%">${defs}<line x1="2" y1="10" x2="98" y2="10" stroke="${gradDefObj ? fill : lineCol}" stroke-width="${lineW}" stroke-linecap="round" ${dash}/></svg>`;
    if (s === 'arrowLine') return `<svg viewBox="0 0 100 24" preserveAspectRatio="none" width="100%" height="100%">${defs}<line x1="2" y1="12" x2="88" y2="12" stroke="${gradDefObj ? fill : lineCol}" stroke-width="${lineW}" stroke-linecap="round" ${dash}/><polygon points="82,4 98,12 82,20" fill="${gradDefObj ? fill : lineCol}"/></svg>`;

    const map = {
      rect: `<rect x="2" y="2" width="96" height="96" ${attr}/>`,
      roundRect: `<rect x="2" y="2" width="96" height="96" rx="${Math.min(28, Math.max(6, Math.round((el.radius || 14) * 0.8)))}" ${attr}/>`,
      snipRect: `<polygon points="16,2 84,2 98,16 98,98 2,98 2,16" ${attr}/>`,
      pill: `<rect x="2" y="16" width="96" height="68" rx="34" ${attr}/>`,
      circle: `<ellipse cx="50" cy="50" rx="47" ry="47" ${attr}/>`,
      triangle: `<polygon points="50,4 96,96 4,96" ${attr}/>`,
      rightTriangle: `<polygon points="4,4 96,96 4,96" ${attr}/>`,
      diamond: `<polygon points="50,3 97,50 50,97 3,50" ${attr}/>`,
      parallelogram: `<polygon points="22,6 97,6 78,94 3,94" ${attr}/>`,
      trapezoid: `<polygon points="20,6 80,6 97,94 3,94" ${attr}/>`,
      pentagon: `<polygon points="50,3 96,38 78,95 22,95 4,38" ${attr}/>`,
      hexagon: `<polygon points="26,4 74,4 97,50 74,96 26,96 3,50" ${attr}/>`,
      octagon: `<polygon points="30,3 70,3 97,30 97,70 70,97 30,97 3,70 3,30" ${attr}/>`,
      donut: `<path d="M50,4 A46,46 0 1,0 50,96 A46,46 0 1,0 50,4 Z M50,27 A23,23 0 1,1 50,73 A23,23 0 1,1 50,27 Z" fill-rule="evenodd" ${attr}/>`,
      frame: `<path d="M4,4 H96 V96 H4 Z M19,19 V81 H81 V19 Z" fill-rule="evenodd" ${attr}/>`,
      cross: `<polygon points="35,4 65,4 65,35 96,35 96,65 65,65 65,96 35,96 35,65 4,65 4,35 35,35" ${attr}/>`,
      heart: `<path d="M50,91 C48,91 8,62 8,33 C8,16 21,6 34,6 C43,6 48,11 50,18 C52,11 57,6 66,6 C79,6 92,16 92,33 C92,62 52,91 50,91 Z" ${attr}/>`,
      lightning: `<polygon points="58,3 14,56 47,56 38,97 86,42 52,42" ${attr}/>`,
      moonShape: `<path d="M68,7 A44,44 0 1,0 68,93 A35,35 0 1,1 68,7 Z" ${attr}/>`,
      cloud: `<path d="M26,78 H76 A18,18 0 0,0 78,42 A24,24 0 0,0 32,34 A19,19 0 0,0 10,56 A18,18 0 0,0 26,78 Z" ${attr}/>`,
      shield: `<path d="M50,4 L91,18 V48 C91,72 72,88 50,96 C28,88 9,72 9,48 V18 Z" ${attr}/>`,
      drop: `<path d="M50,5 C50,5 88,46 88,65 A38,32 0 1,1 12,65 C12,46 50,5 50,5 Z" ${attr}/>`,
      arrow: `<polygon points="3,32 62,32 62,12 97,50 62,88 62,68 3,68" ${attr}/>`,
      arrowLeft: `<polygon points="97,32 38,32 38,12 3,50 38,88 38,68 97,68" ${attr}/>`,
      arrowUp: `<polygon points="32,97 32,38 12,38 50,3 88,38 68,38 68,97" ${attr}/>`,
      arrowDown: `<polygon points="32,3 32,62 12,62 50,97 88,62 68,62 68,3" ${attr}/>`,
      arrowLR: `<polygon points="3,50 28,22 28,37 72,37 72,22 97,50 72,78 72,63 28,63 28,78" ${attr}/>`,
      arrowUD: `<polygon points="50,3 78,28 63,28 63,72 78,72 50,97 22,72 37,72 37,28 22,28" ${attr}/>`,
      chevron: `<polygon points="6,14 68,14 96,50 68,86 6,86 34,50" ${attr}/>`,
      notchedArrow: `<polygon points="4,30 62,30 62,12 96,50 62,88 62,70 4,70 20,50" ${attr}/>`,
      bentArrow: `<path d="M10,92 V38 C10,20 22,12 40,12 H66 V3 L94,25 L66,47 V35 H40 C35,35 32,38 32,44 V92 Z" ${attr}/>`,
      flowProcess: `<rect x="4" y="16" width="92" height="68" rx="4" ${attr}/>`,
      flowDecision: `<polygon points="50,4 96,50 50,96 4,50" ${attr}/>`,
      flowData: `<polygon points="20,14 96,14 80,86 4,86" ${attr}/>`,
      flowTerminator: `<rect x="4" y="20" width="92" height="60" rx="30" ${attr}/>`,
      flowDocument: `<path d="M4,8 H96 V76 C74,60 26,96 4,78 Z" ${attr}/>`,
      flowDatabase: `<path d="M12,18 A38,12 0 1,1 88,18 V82 A38,12 0 1,1 12,82 Z" ${attr}/><ellipse cx="50" cy="18" rx="38" ry="12" fill="rgba(255,255,255,0.22)" stroke="${stroke}" stroke-width="${sw}"/>`,
      flowManual: `<polygon points="4,18 96,18 82,84 18,84" ${attr}/>`,
      star4: `<polygon points="50,3 63,37 97,50 63,63 50,97 37,63 3,50 37,37" ${attr}/>`,
      star: `<polygon points="50,4 63,36 97,38 71,60 79,94 50,75 21,94 29,60 3,38 37,36" ${attr}/>`,
      star6: `<polygon points="50,3 63,27 91,27 77,50 91,73 63,73 50,97 37,73 9,73 23,50 9,27 37,27" ${attr}/>`,
      burst12: `<polygon points="50,2 59,18 76,7 75,26 95,25 83,41 98,51 82,59 93,76 74,75 74,95 59,83 50,98 41,83 26,95 26,75 7,76 18,59 2,51 17,41 5,25 25,26 24,7 41,18" ${attr}/>`,
      badge: `<polygon points="10,6 90,6 98,50 90,94 10,94 2,50" ${attr}/>`,
      ribbonBanner: `<polygon points="2,14 98,14 86,50 98,86 2,86 14,50" ${attr}/>`,
      callout: `<path d="M8,6 H92 A6,6 0 0 1 98,12 V68 A6,6 0 0 1 92,74 H38 L20,94 L24,74 H8 A6,6 0 0 1 2,68 V12 A6,6 0 0 1 8,6 Z" ${attr}/>`,
      calloutOval: `<path d="M50,6 C77,6 96,21 96,40 C96,59 77,74 50,74 C44,74 39,73 34,72 L16,92 L22,67 C11,60 4,51 4,40 C4,21 23,6 50,6 Z" ${attr}/>`,
      calloutCloud: `<path d="M24,68 H78 A16,16 0 0,0 80,36 A22,22 0 0,0 38,24 A18,18 0 0,0 12,44 A16,16 0 0,0 24,68 Z" ${attr}/><circle cx="24" cy="80" r="6" ${attr}/><circle cx="14" cy="91" r="4" ${attr}/>`
    };
    const body = map[s] || map.rect;
    return `<svg viewBox="0 0 100 100" preserveAspectRatio="${s === 'star' || s === 'circle' || s === 'donut' || s === 'star4' || s === 'star6' || s === 'burst12' ? 'xMidYMid meet' : 'none'}" width="100%" height="100%">${defs}${body}</svg>`;
  }

  function renderElementHtml(el, interactive = false, isSelected = false, isEditing = false, playAnims = false, animIndex = 0, isMultiSel = false) {
    const shadow = el.shadow ? 'filter:drop-shadow(0 6px 12px rgba(15,23,42,.22));' : '';
    const transform = `rotate(${el.rotation || 0}deg)`;
    const style = `left:${el.x}px;top:${el.y}px;width:${el.w}px;height:${el.h}px;opacity:${el.opacity == null ? 1 : el.opacity};transform:${transform};${shadow}`;
    const animCls = playAnims && el.anim && el.anim !== 'none' ? `el-anim-${el.anim}` : '';
    const animDurCss = el.animDur ? `animation-duration:${el.animDur}ms;` : '';
    const animDelay = playAnims && el.anim && el.anim !== 'none' ? `animation-delay:${animIndex * 220}ms;${animDurCss}` : '';
    const fontStack = F() ? F().resolveStack(el.fontFamily || 'Be Vietnam Pro') : `'${el.fontFamily || 'Segoe UI'}',sans-serif`;
    const flipCss = (el.flipX || el.flipY) ? `transform:${el.flipX ? 'scaleX(-1) ' : ''}${el.flipY ? 'scaleY(-1)' : ''};` : '';

    let inner = '';
    if (el.type === 'text') {
      const justify = el.vAlign === 'middle' ? 'center' : el.vAlign === 'bottom' ? 'flex-end' : 'flex-start';
      const txtStyle = `font-family:${fontStack};font-size:${el.fontSize || 22}px;color:${el.color || '#1F2937'};font-weight:${el.bold ? 700 : 400};font-style:${el.italic ? 'italic' : 'normal'};text-decoration:${el.underline ? 'underline' : 'none'};text-align:${el.align || 'left'};background:${el.fill || 'transparent'};border:${el.strokeWidth || 0}px solid ${el.stroke || 'transparent'};border-radius:${el.radius || 0}px;display:flex;flex-direction:column;justify-content:${justify};line-height:${el.lineHeight || 1.3};`;
      inner = `<div class="ppt-el-text" data-el-text="${el.id}" ${isEditing ? 'contenteditable="true"' : ''} style="${txtStyle}">${S().escHtml(el.text || '')}</div>`;
    } else if (el.type === 'shape') {
      const shapeWrap = `<div class="ppt-shape-svg-wrap" style="width:100%;height:100%;${flipCss}">${renderShapeSvg(el)}</div>`;
      if ((el.text && String(el.text).length) || isEditing) {
        const autoTxtColor = el.color || (el.fillGrad && el.fillGrad !== 'none' ? '#FFFFFF' : (isDarkHex(el.fill) ? '#FFFFFF' : '#1E293B'));
        const txtStyle = `font-family:${fontStack};font-size:${el.fontSize || 16}px;color:${autoTxtColor};font-weight:${el.bold ? 700 : 600};font-style:${el.italic ? 'italic' : 'normal'};text-decoration:${el.underline ? 'underline' : 'none'};text-align:${el.align || 'center'};display:flex;flex-direction:column;justify-content:center;padding:8px 12px;`;
        inner = `${shapeWrap}<div class="ppt-el-text ppt-shape-text" data-el-text="${el.id}" ${isEditing ? 'contenteditable="true"' : ''} style="${txtStyle}">${S().escHtml(el.text || '')}</div>`;
      } else {
        inner = shapeWrap;
      }
    } else if (el.type === 'image') {
      inner = `<img src="${el.src || ''}" draggable="false" style="width:100%;height:100%;object-fit:contain;border-radius:${el.radius || 0}px;border:${el.strokeWidth || 0}px solid ${el.stroke || 'transparent'};pointer-events:none;${flipCss}">`;
    } else if (el.type === 'table' && el.table) {
      const rows = el.table.rows || [];
      inner = `<table>${rows.map((r, ri) => `<tr>${r.map((c, ci) => {
        const tag = ri === 0 ? 'th' : 'td';
        const st = ri === 0 ? `background:${el.table.headerBg || '#185ABD'};color:${el.table.headerColor || '#FFFFFF'};font-weight:700;` : 'background:#FFFFFF;color:#1F2937;';
        return `<${tag} data-tbl-cell="${el.id}:${ri}:${ci}" ${isEditing ? 'contenteditable="true"' : ''} style="${st}font-size:15px;font-family:${fontStack};">${S().escHtml(c)}</${tag}>`;
      }).join('')}</tr>`).join('')}</table>`;
    } else if (el.type === 'chart') {
      inner = `<div style="width:100%;height:100%;overflow:hidden;">${T().renderChartSvg(el.chart, el.w, el.h)}</div>`;
    }

    const handles = interactive && isSelected && !isMultiSel && !isEditing && !el.locked ? `
      <div class="ppt-rot-stem"></div><div class="ppt-handle rot" data-h="rot"></div>
      <div class="ppt-handle nw" data-h="nw"></div><div class="ppt-handle n" data-h="n"></div>
      <div class="ppt-handle ne" data-h="ne"></div><div class="ppt-handle e" data-h="e"></div>
      <div class="ppt-handle se" data-h="se"></div><div class="ppt-handle s" data-h="s"></div>
      <div class="ppt-handle sw" data-h="sw"></div><div class="ppt-handle w" data-h="w"></div>` : '';

    return `<div class="ppt-el ${isSelected && !isMultiSel ? 'selected' : ''} ${isMultiSel ? 'multi-sel' : ''} ${isEditing ? 'ppt-el-editing' : ''} ${el.locked ? 'locked' : ''}" data-el-id="${el.id}" style="${style}">
      <div class="ppt-el-content ${animCls}" style="${animDelay}">${inner}</div>
      ${handles}
    </div>`;
  }

  function renderSlideInner(sl, playAnims = false) {
    let animCounter = 0;
    return (sl.elements || []).map((el) => {
      const idx = el.anim && el.anim !== 'none' ? animCounter++ : 0;
      return renderElementHtml(el, false, false, false, playAnims, idx);
    }).join('');
  }

  function renderMiniSlide(sl, dims, frameW) {
    const scale = frameW / dims.w;
    const frameH = Math.round(dims.h * scale);
    return `<div style="width:${frameW}px;height:${frameH}px;position:relative;overflow:hidden;background:${slideBgStyle(sl)};">
      <div style="width:${dims.w}px;height:${dims.h}px;transform:scale(${scale});transform-origin:top left;position:absolute;top:0;left:0;pointer-events:none;">
        ${renderSlideInner(sl, false)}
      </div>
    </div>`;
  }

  /* ==================== 8 SMARTART DIAGRAM BUILDER ==================== */
  function promptSmartArt(file) {
    A().showModal({
      title: 'Chèn Sơ đồ SmartArt chuyên nghiệp (8 mẫu)',
      wide: true,
      body: `
        <div class="form-row"><label>Chọn kiểu sơ đồ</label>
          <select id="sa-kind">
            <option value="process">Quy trình 4 bước (Process Cards)</option>
            <option value="swot">Ma trận SWOT (4 ô 2×2)</option>
            <option value="timeline">Dòng thời gian (Timeline 4 mốc)</option>
            <option value="org">Sơ đồ tổ chức / Phân cấp (Org Chart)</option>
            <option value="pyramid">Kim tự tháp 4 tầng (Pyramid)</option>
            <option value="funnel">Phễu chuyển đổi 4 cấp (Funnel)</option>
            <option value="cycle">Vòng tuần hoàn 4 bước (Cycle)</option>
            <option value="venn">Giao thoa 3 vòng tròn (Venn Diagram)</option>
          </select>
        </div>
        <div class="form-row"><label>Các nhãn chính (cách nhau bằng dấu phẩy)</label>
          <input id="sa-items" value="Bước 1: Khởi tạo, Bước 2: Phân tích, Bước 3: Triển khai, Bước 4: Nghiệm thu">
        </div>
      `,
      confirmText: 'Chèn SmartArt',
      onOpen: (box) => {
        const sel = box.querySelector('#sa-kind');
        const inp = box.querySelector('#sa-items');
        sel.onchange = () => {
          const defaults = {
            swot: 'Điểm mạnh (S), Điểm yếu (W), Cơ hội (O), Thách thức (T)',
            timeline: 'Q1: Khảo sát, Q2: Phát triển, Q3: Ra mắt, Q4: Mở rộng',
            org: 'Ban Giám đốc, Phòng Kinh doanh, Phòng Kỹ thuật, Phòng Hành chính',
            pyramid: 'Tầm nhìn, Chiến lược, Kế hoạch, Thực thi',
            funnel: 'Nhận biết (100%), Quan tâm (60%), Cân nhắc (35%), Chốt đơn (15%)',
            cycle: 'Lập kế hoạch, Thực hiện, Kiểm tra, Cải tiến',
            venn: 'Kỹ thuật, Thiết kế, Kinh doanh',
            process: 'Bước 1: Khởi tạo, Bước 2: Phân tích, Bước 3: Triển khai, Bước 4: Nghiệm thu'
          };
          inp.value = defaults[sel.value] || defaults.process;
        };
      },
      onConfirm: () => {
        const kind = document.getElementById('sa-kind').value;
        const labels = document.getElementById('sa-items').value.split(',').map((s) => s.trim()).filter(Boolean);
        while (labels.length < 4) labels.push('Mục ' + (labels.length + 1));
        const sl = currentSlide(file);
        const palette = ['#185ABD', '#0F766E', '#D97706', '#C43E1C'];

        if (kind === 'process') {
          labels.slice(0, 4).forEach((lbl, i) => {
            const x = 48 + i * 222;
            sl.elements.push(
              S().makeEl({ type: 'shape', shape: 'roundRect', x, y: 175, w: 196, h: 175, fill: palette[i], radius: 14, shadow: true, anim: 'flyUp' }),
              S().makeEl({ type: 'text', x: x + 12, y: 198, w: 172, h: 130, text: `0${i + 1}\n\n${lbl}`, fontSize: 18, bold: true, color: '#FFFFFF', align: 'center', vAlign: 'middle', anim: 'fadeIn' })
            );
          });
        } else if (kind === 'swot') {
          const coords = [[70, 120], [500, 120], [70, 315], [500, 315]];
          const bgs = ['#ECFDF5', '#FEF2F2', '#EFF6FF', '#FFFBEB'];
          const fgs = ['#047857', '#B91C1C', '#1D4ED8', '#B45309'];
          labels.slice(0, 4).forEach((lbl, i) => {
            const [x, y] = coords[i];
            sl.elements.push(
              S().makeEl({ type: 'shape', shape: 'roundRect', x, y, w: 390, h: 170, fill: bgs[i], stroke: fgs[i], strokeWidth: 2, radius: 12, anim: 'zoomIn' }),
              S().makeEl({ type: 'text', x: x + 16, y: y + 16, w: 358, h: 138, text: `${lbl}\n\n• Nhấn đúp để nhập chi tiết...`, fontSize: 18, bold: true, color: fgs[i] })
            );
          });
        } else if (kind === 'timeline') {
          sl.elements.push(S().makeEl({ type: 'shape', shape: 'line', x: 70, y: 268, w: 820, h: 12, fill: '#185ABD', strokeWidth: 6 }));
          labels.slice(0, 4).forEach((lbl, i) => {
            const cx = 135 + i * 225;
            sl.elements.push(
              S().makeEl({ type: 'shape', shape: 'circle', x: cx - 22, y: 252, w: 44, h: 44, fill: palette[i], stroke: '#FFFFFF', strokeWidth: 3, anim: 'bounceIn' }),
              S().makeEl({ type: 'text', x: cx - 95, y: i % 2 === 0 ? 155 : 315, w: 190, h: 75, text: lbl, fontSize: 16, bold: true, color: '#1E293B', align: 'center', fill: '#F8FAFC', stroke: '#CBD5E1', strokeWidth: 1, radius: 8 })
            );
          });
        } else if (kind === 'pyramid') {
          const tiers = [
            { w: 260, y: 112, fill: '#6366F1' },
            { w: 400, y: 196, fill: '#2563EB' },
            { w: 560, y: 280, fill: '#0D9488' },
            { w: 720, y: 364, fill: '#EA580C' }
          ];
          tiers.forEach((tr, i) => {
            sl.elements.push(
              S().makeEl({ type: 'shape', shape: 'trapezoid', x: Math.round((960 - tr.w) / 2), y: tr.y, w: tr.w, h: 74, fill: tr.fill, stroke: '#FFFFFF', strokeWidth: 2, text: labels[i], fontSize: 18, bold: true, color: '#FFFFFF', align: 'center', shadow: true, anim: 'flyUp' })
            );
          });
        } else if (kind === 'funnel') {
          const rows = [
            { w: 720, y: 112, fill: '#1D4ED8' },
            { w: 570, y: 196, fill: '#0284C7' },
            { w: 430, y: 280, fill: '#0D9488' },
            { w: 290, y: 364, fill: '#EA580C' }
          ];
          rows.forEach((rw, i) => {
            sl.elements.push(
              S().makeEl({ type: 'shape', shape: 'trapezoid', x: Math.round((960 - rw.w) / 2), y: rw.y, w: rw.w, h: 72, fill: rw.fill, flipY: true, text: labels[i], fontSize: 17, bold: true, color: '#FFFFFF', align: 'center', shadow: true, anim: 'zoomIn' })
            );
          });
        } else if (kind === 'cycle') {
          const nodes = [
            { x: 375, y: 92 }, { x: 615, y: 225 },
            { x: 375, y: 358 }, { x: 135, y: 225 }
          ];
          sl.elements.push(
            S().makeEl({ type: 'shape', shape: 'donut', x: 295, y: 118, w: 370, h: 310, fill: 'rgba(99,102,241,0.16)', stroke: '#6366F1', strokeWidth: 2 })
          );
          nodes.forEach((pt, i) => {
            sl.elements.push(
              S().makeEl({ type: 'shape', shape: 'pill', x: pt.x, y: pt.y, w: 210, h: 82, fill: palette[i], stroke: '#FFFFFF', strokeWidth: 3, text: `${i + 1}. ${labels[i]}`, fontSize: 16, bold: true, color: '#FFFFFF', align: 'center', shadow: true, anim: 'bounceIn' })
            );
          });
        } else if (kind === 'venn') {
          const circles = [
            { x: 290, y: 98, w: 260, h: 260, fill: '#2563EB', lbl: labels[0] },
            { x: 410, y: 98, w: 260, h: 260, fill: '#7C3AED', lbl: labels[1] },
            { x: 350, y: 222, w: 260, h: 260, fill: '#0D9488', lbl: labels[2] }
          ];
          circles.forEach((c) => {
            sl.elements.push(
              S().makeEl({ type: 'shape', shape: 'circle', x: c.x, y: c.y, w: c.w, h: c.h, fill: c.fill, opacity: 0.68, stroke: '#FFFFFF', strokeWidth: 3, text: c.lbl, fontSize: 20, bold: true, color: '#FFFFFF', align: 'center', anim: 'zoomIn' })
            );
          });
        } else {
          // Org chart
          sl.elements.push(
            S().makeEl({ type: 'shape', shape: 'roundRect', x: 350, y: 115, w: 260, h: 72, fill: '#185ABD', radius: 10, shadow: true }),
            S().makeEl({ type: 'text', x: 360, y: 125, w: 240, h: 52, text: labels[0], fontSize: 19, bold: true, color: '#FFFFFF', align: 'center', vAlign: 'middle' }),
            S().makeEl({ type: 'shape', shape: 'line', x: 180, y: 240, w: 600, h: 10, fill: '#94A3B8', strokeWidth: 4 })
          );
          labels.slice(1, 4).forEach((lbl, i) => {
            const x = 75 + i * 285;
            sl.elements.push(
              S().makeEl({ type: 'shape', shape: 'roundRect', x, y: 285, w: 240, h: 90, fill: palette[i + 1], radius: 10, shadow: true, anim: 'flyUp' }),
              S().makeEl({ type: 'text', x: x + 12, y: 298, w: 216, h: 64, text: lbl, fontSize: 17, bold: true, color: '#FFFFFF', align: 'center', vAlign: 'middle' })
            );
          });
        }
        commitChange(file); A().render();
        A().toast('Đã chèn sơ đồ SmartArt — nhấn đúp vào từng ô hoặc hình khối để sửa chữ.');
      }
    });
  }

  /* ==================== LAYOUTS, CHARTS, SHAPES MODALS ==================== */
  function createSlideFromLayout(layout, file) {
    const theme = S().PPT_THEMES.find((t) => t.id === file.pptData.themeId) || S().PPT_THEMES[0];
    const els = [];
    if (layout === 'title') {
      els.push(
        S().makeEl({ type: 'shape', shape: 'rect', x: 0, y: 0, w: 18, h: getDims(file).h, fill: theme.primary }),
        S().makeEl({ type: 'text', x: 76, y: 175, w: 800, h: 110, text: 'Tiêu đề slide chính', fontSize: 48, bold: true, color: theme.titleColor, anim: 'fadeIn' }),
        S().makeEl({ type: 'text', x: 76, y: 295, w: 680, h: 64, text: 'Nhấn đúp để nhập phụ đề', fontSize: 22, color: theme.textColor, anim: 'flyUp' })
      );
    } else if (layout === 'titleContent') {
      els.push(
        S().makeEl({ type: 'shape', shape: 'rect', x: 0, y: 0, w: 960, h: 10, fill: theme.primary }),
        S().makeEl({ type: 'text', x: 60, y: 38, w: 840, h: 56, text: 'Tiêu đề trang trình chiếu', fontSize: 34, bold: true, color: theme.titleColor }),
        S().makeEl({ type: 'text', x: 60, y: 120, w: 840, h: 350, text: '• Ý chính thứ nhất\n\n• Ý chính thứ hai\n\n• Ý chính thứ ba', fontSize: 22, color: theme.textColor })
      );
    } else if (layout === 'twoCol') {
      els.push(
        S().makeEl({ type: 'text', x: 60, y: 38, w: 840, h: 56, text: 'So sánh hai cột', fontSize: 32, bold: true, color: theme.titleColor }),
        S().makeEl({ type: 'shape', shape: 'roundRect', x: 60, y: 120, w: 400, h: 350, fill: '#F8FAFC', stroke: '#CBD5E1', strokeWidth: 2, radius: 10 }),
        S().makeEl({ type: 'text', x: 80, y: 145, w: 360, h: 290, text: 'Cột bên trái\n\n• Nội dung 1\n• Nội dung 2', fontSize: 20, color: '#334155' }),
        S().makeEl({ type: 'shape', shape: 'roundRect', x: 500, y: 120, w: 400, h: 350, fill: '#F8FAFC', stroke: '#CBD5E1', strokeWidth: 2, radius: 10 }),
        S().makeEl({ type: 'text', x: 520, y: 145, w: 360, h: 290, text: 'Cột bên phải\n\n• Nội dung 1\n• Nội dung 2', fontSize: 20, color: '#334155' })
      );
    } else if (layout === 'section') {
      els.push(
        S().makeEl({ type: 'text', x: 80, y: 200, w: 800, h: 90, text: 'PHẦN MỚI', fontSize: 52, bold: true, color: theme.titleColor, align: 'center', anim: 'zoomIn' }),
        S().makeEl({ type: 'shape', shape: 'rect', x: 380, y: 300, w: 200, h: 6, fill: theme.accent })
      );
    } else if (layout === 'comparison') {
      els.push(
        S().makeEl({ type: 'text', x: 60, y: 36, w: 840, h: 52, text: 'So sánh Phương án A & B', fontSize: 30, bold: true, color: theme.titleColor }),
        S().makeEl({ type: 'shape', shape: 'roundRect', x: 60, y: 118, w: 400, h: 50, fill: theme.primary, radius: 6 }),
        S().makeEl({ type: 'text', x: 60, y: 123, w: 400, h: 40, text: 'Phương án A', fontSize: 20, bold: true, color: '#FFFFFF', align: 'center', vAlign: 'middle' }),
        S().makeEl({ type: 'text', x: 70, y: 185, w: 380, h: 260, text: '• Điểm nổi bật 1\n• Điểm nổi bật 2', fontSize: 19, color: '#334155' }),
        S().makeEl({ type: 'shape', shape: 'roundRect', x: 500, y: 118, w: 400, h: 50, fill: theme.accent, radius: 6 }),
        S().makeEl({ type: 'text', x: 500, y: 123, w: 400, h: 40, text: 'Phương án B', fontSize: 20, bold: true, color: '#FFFFFF', align: 'center', vAlign: 'middle' }),
        S().makeEl({ type: 'text', x: 510, y: 185, w: 380, h: 260, text: '• Điểm nổi bật 1\n• Điểm nổi bật 2', fontSize: 19, color: '#334155' })
      );
    }
    const sl = S().makeSlide({ bg: theme.bg, bgGrad: layout === 'section' ? theme.bgGrad : '', elements: els });
    file.pptData.slides.splice(state.slideIdx + 1, 0, sl);
    state.slideIdx++; clearSelection(); commitChange(file); A().render();
  }

  function promptNewSlideLayout(file) {
    A().showModal({
      title: 'Chọn bố cục Slide mới', wide: true, hideConfirm: true,
      body: `<div style="display:grid;grid-template-columns:repeat(3,1fr);gap:10px;">
        ${[['title', 'Slide tiêu đề'], ['titleContent', 'Tiêu đề & Nội dung'], ['twoCol', 'Hai cột nội dung'], ['section', 'Chuyển phần'], ['comparison', 'So sánh A / B'], ['blank', 'Slide trống']]
          .map(([k, lbl]) => `<button class="btn" data-sl-layout="${k}" style="height:74px;flex-direction:column;gap:4px;">${window.icon('template', 22)}<span>${lbl}</span></button>`).join('')}
      </div>`,
      onOpen: (box, close) => { box.querySelectorAll('[data-sl-layout]').forEach((b) => { b.onclick = () => { createSlideFromLayout(b.dataset.slLayout, file); close(); }; }); }
    });
  }

  function promptChartModal(file, existingEl) {
    const ch = (existingEl && existingEl.chart) || { kind: 'bar', title: 'Biểu đồ doanh số', labels: ['Q1', 'Q2', 'Q3', 'Q4'], values: [120, 190, 165, 240], colors: ['#185ABD', '#C43E1C', '#0F766E', '#F59E0B'] };
    A().showModal({
      title: existingEl ? 'Chỉnh sửa biểu đồ SVG' : 'Chèn biểu đồ SVG',
      body: `
        <div class="form-row"><label>Loại biểu đồ</label><select id="ch-kind"><option value="bar" ${ch.kind === 'bar' ? 'selected' : ''}>Cột đứng</option><option value="hbar" ${ch.kind === 'hbar' ? 'selected' : ''}>Cột ngang</option><option value="line" ${ch.kind === 'line' ? 'selected' : ''}>Đường</option><option value="pie" ${ch.kind === 'pie' ? 'selected' : ''}>Tròn</option></select></div>
        <div class="form-row"><label>Tiêu đề</label><input id="ch-title" value="${S().escHtml(ch.title)}"></div>
        <div class="form-row"><label>Nhãn (cách bằng dấu phẩy)</label><input id="ch-labels" value="${S().escHtml(ch.labels.join(', '))}"></div>
        <div class="form-row"><label>Giá trị số (cách bằng dấu phẩy)</label><input id="ch-values" value="${S().escHtml(ch.values.join(', '))}"></div>`,
      confirmText: existingEl ? 'Cập nhật' : 'Chèn biểu đồ',
      onConfirm: () => {
        const nextChart = {
          kind: document.getElementById('ch-kind').value,
          title: document.getElementById('ch-title').value.trim(),
          labels: document.getElementById('ch-labels').value.split(',').map((s) => s.trim()).filter(Boolean),
          values: document.getElementById('ch-values').value.split(',').map((s) => Number(s.trim()) || 0),
          colors: ch.colors || ['#185ABD', '#C43E1C', '#0F766E', '#F59E0B', '#6D28D9']
        };
        if (!nextChart.labels.length) nextChart.labels = ['A', 'B'];
        if (existingEl) {
          existingEl.chart = nextChart;
          commitChange(file); A().render();
        } else {
          insertElementSmart(file, { type: 'chart', w: 480, h: 300, chart: nextChart, anim: 'zoomIn' }, { label: 'Biểu đồ' });
        }
      }
    });
  }

  function promptShapePicker(file) {
    let activeCat = 'all';
    let pickedColor = '#185ABD';
    let pickedStroke = '#1E3A8A';
    let pickedGrad = 'none';
    const quickCols = [
      { label: 'Xanh Office', fill: '#185ABD', stroke: '#1E3A8A', grad: 'none' },
      { label: 'Cam Slides', fill: '#C43E1C', stroke: '#9A3412', grad: 'none' },
      { label: 'Xanh Ngọc', fill: '#0F766E', stroke: '#115E59', grad: 'none' },
      { label: 'Tím Antigravity', fill: '#6366F1', stroke: '#4338CA', grad: 'aurora' },
      { label: 'Vàng Gold', fill: '#D97706', stroke: '#92400E', grad: 'gold' },
      { label: 'Đỏ Ruby', fill: '#DC2626', stroke: '#991B1B', grad: 'none' },
      { label: 'Trống viền', fill: 'transparent', stroke: '#334155', grad: 'none' }
    ];

    A().showModal({
      title: `Kho Hình khối Vector (${SHAPES.length} mẫu chuyên nghiệp)`,
      wide: true,
      hideConfirm: true,
      body: `
        <div class="shape-picker-top">
          <input type="text" id="sp-search" placeholder="Tìm hình khối (mũi tên, lưu đồ, ngôi sao, đám mây...)" style="flex:1;height:32px;padding:0 10px;border:1px solid var(--border);border-radius:7px;background:var(--bg-surface);color:var(--text);font-size:12.5px;">
          <div style="display:flex;gap:5px;flex-wrap:wrap;align-items:center;">
            ${quickCols.map((c, idx) => `<button type="button" class="sp-color-dot ${idx === 0 ? 'active' : ''}" data-sp-col="${idx}" title="${c.label}" style="background:${c.grad !== 'none' ? `linear-gradient(135deg,${(GRADIENT_PRESETS.find((g) => g.id === c.grad) || {}).stops.join(',')})` : (c.fill === 'transparent' ? '#FFFFFF' : c.fill)};border-color:${c.stroke};"></button>`).join('')}
          </div>
        </div>
        <div class="shape-cat-tabs">
          <button type="button" class="btn btn-sm btn-primary" data-sp-cat="all">Tất cả (${SHAPES.length})</button>
          ${SHAPE_CATEGORIES.map((c) => `<button type="button" class="btn btn-sm" data-sp-cat="${c.id}">${c.label} (${c.items.length})</button>`).join('')}
        </div>
        <div id="sp-grid" class="shape-picker-grid"></div>
        <div style="font-size:11.5px;color:var(--text-muted);">Mẹo: Sau khi chèn hình khối, <b>nhấn đúp vào hình</b> để nhập chữ trực tiếp bên trong!</div>
      `,
      onOpen: (box, close) => {
        const grid = box.querySelector('#sp-grid');
        const searchInp = box.querySelector('#sp-search');
        const drawGrid = () => {
          const q = (searchInp.value || '').trim().toLowerCase();
          const list = SHAPES.filter((s) => (activeCat === 'all' || s.category === activeCat) && (!q || s.label.toLowerCase().includes(q) || s.categoryLabel.toLowerCase().includes(q) || s.key.toLowerCase().includes(q)));
          grid.innerHTML = list.map((s) => `
            <button type="button" class="shape-tile-btn" data-add-shape="${s.key}">
              <div style="width:36px;height:28px;">${renderShapeSvg({ shape: s.key, fill: pickedColor, fillGrad: pickedGrad, stroke: pickedStroke, strokeWidth: 3 })}</div>
              <span>${s.label}</span>
            </button>`).join('') || '<div style="grid-column:1/-1;padding:18px;text-align:center;color:var(--text-muted);font-size:12.5px;">Không tìm thấy hình khối phù hợp.</div>';
          grid.querySelectorAll('[data-add-shape]').forEach((b) => {
            b.onclick = () => {
              const k = b.dataset.addShape;
              const isLine = k === 'line' || k === 'arrowLine';
              const el = S().makeEl({
                type: 'shape',
                shape: k,
                x: isLine ? 310 : 370,
                y: isLine ? 255 : 190,
                w: isLine ? 320 : 200,
                h: isLine ? 24 : 145,
                fill: pickedColor,
                fillGrad: pickedGrad,
                stroke: pickedStroke,
                strokeWidth: isLine ? 5 : 2,
                radius: 14,
                fontFamily: 'Be Vietnam Pro',
                fontSize: 16,
                align: 'center',
                color: pickedColor === 'transparent' ? '#1E293B' : '#FFFFFF'
              });
              currentSlide(file).elements.push(el);
              setSelection([el.id]);
              commitChange(file);
              close();
              A().render();
            };
          });
        };
        box.querySelectorAll('[data-sp-cat]').forEach((tb) => {
          tb.onclick = () => {
            activeCat = tb.dataset.spCat;
            box.querySelectorAll('[data-sp-cat]').forEach((x) => x.classList.toggle('btn-primary', x.dataset.spCat === activeCat));
            drawGrid();
          };
        });
        box.querySelectorAll('[data-sp-col]').forEach((cb) => {
          cb.onclick = () => {
            const c = quickCols[Number(cb.dataset.spCol)];
            if (!c) return;
            pickedColor = c.fill; pickedStroke = c.stroke; pickedGrad = c.grad;
            box.querySelectorAll('[data-sp-col]').forEach((x) => x.classList.toggle('active', x === cb));
            drawGrid();
          };
        });
        searchInp.oninput = drawGrid;
        drawGrid();
      }
    });
  }

  function promptTransitionPicker(file) {
    const sl = currentSlide(file);
    const cats = ['Tinh tế', 'Quét & Rèm', 'Không gian 3D', 'Ấn tượng'];
    A().showModal({
      title: `Kho Hiệu ứng Chuyển cảnh (${TRANSITIONS.length} hiệu ứng)`,
      wide: true,
      hideConfirm: true,
      body: cats.map((cat) => `
        <div class="sym-cat-title">${cat}</div>
        <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:8px;margin-bottom:8px;">
          ${TRANSITIONS.filter((t) => t.cat === cat).map((tr) => `
            <button type="button" class="btn ${sl.transition === tr.key ? 'btn-primary' : ''}" data-modal-tr="${tr.key}" style="height:48px;font-size:12px;gap:6px;justify-content:center;">
              ${window.icon('transition', 15)}<span>${tr.label}</span>
            </button>`).join('')}
        </div>`).join(''),
      onOpen: (box, close) => {
        box.querySelectorAll('[data-modal-tr]').forEach((b) => {
          b.onclick = () => {
            const nextTr = b.dataset.modalTr;
            currentSlide(file).transition = nextTr;
            commitChange(file);
            close();
            A().render();
            if (nextTr !== 'none') requestAnimationFrame(() => runAction('previewTr', file));
          };
        });
      }
    });
  }

  /* ==================== FLUENT 2 RIBBON & INSPECTOR ==================== */
  function renderRibbon(file) {
    const sl = currentSlide(file);
    const sel = selectedEl(file);
    const canFmtTxt = sel && (sel.type === 'text' || sel.type === 'shape');
    const curFontName = (sel && sel.fontFamily) || 'Be Vietnam Pro';
    const tabs = [
      { id: 'home', label: 'Trang đầu' },
      { id: 'insert', label: 'Chèn' },
      { id: 'design', label: 'Thiết kế' },
      { id: 'transitions', label: 'Chuyển tiếp' },
      { id: 'animations', label: 'Hoạt ảnh' },
      { id: 'show', label: 'Trình chiếu' }
    ];

    let body = '';
    if (state.activeTab === 'home') {
      const selCount = selectedEls(file).length;
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content" style="gap:3px;">
          <button class="rbtn-lg" data-p-act="pasteEl" title="Dán đối tượng / ảnh / chữ (Ctrl+V)">${window.icon('paste', 19)}<span>Dán</span></button>
          <div class="ribbon-group-cols" style="gap:2px;">
            <button class="rbtn-sm" data-p-act="cutEl" ${selCount ? '' : 'disabled'} style="justify-content:flex-start;padding:0 6px;gap:4px;" title="Cắt (Ctrl+X)">${window.icon('cut', 13)}<span>Cắt</span></button>
            <button class="rbtn-sm" data-p-act="copyEl" ${selCount ? '' : 'disabled'} style="justify-content:flex-start;padding:0 6px;gap:4px;" title="Sao chép (Ctrl+C)">${window.icon('copy', 13)}<span>Sao chép</span></button>
          </div>
          <div class="ribbon-group-cols" style="gap:2px;">
            <button class="rbtn-sm" data-p-act="copyStyle" data-touch-secondary="1" ${sel ? '' : 'disabled'} style="justify-content:flex-start;padding:0 6px;gap:4px;" title="Sao chép kiểu dáng (Ctrl+Alt+C)">${window.icon('brush', 13)}<span>Chép kiểu</span></button>
            <button class="rbtn-sm" data-p-act="pasteStyle" data-touch-secondary="1" ${selCount ? '' : 'disabled'} style="justify-content:flex-start;padding:0 6px;gap:4px;" title="Dán kiểu dáng (Ctrl+Alt+V)">${window.icon('paste', 13)}<span>Dán kiểu</span></button>
          </div>
        </div><div class="ribbon-group-label">Bộ nhớ tạm</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-p-act="newSlide">${window.icon('plus', 20)}<span>Slide mới</span></button>
          <div class="ribbon-group-cols">
            <button class="rbtn-sm" data-p-act="dupSlide">${window.icon('copy', 14)} Nhân bản</button>
            <button class="rbtn-sm" data-p-act="delSlide" style="color:var(--danger);">${window.icon('trash', 14)} Xóa</button>
          </div>
        </div><div class="ribbon-group-label">Slide</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-p-act="addText">${window.icon('textBox', 20)}<span>Hộp chữ</span></button>
          <button class="rbtn-lg" data-p-act="addShape">${window.icon('shape', 20)}<span>Hình khối<br>(${SHAPES.length})</span></button>
          <button class="rbtn-lg" data-p-act="addSmartArt">${window.icon('smartart', 20)}<span>SmartArt<br>(8 mẫu)</span></button>
          <div class="ribbon-group-cols">
            <button class="rbtn-sm" data-p-act="dupEl" ${selCount ? '' : 'disabled'}>${window.icon('copy', 14)} Nhân bản</button>
            <button class="rbtn-sm" data-p-act="delEl" ${selCount ? '' : 'disabled'} style="color:var(--danger);">${window.icon('trash', 14)} Xóa</button>
          </div>
        </div><div class="ribbon-group-label">Đối tượng</div></div>
        <div class="ribbon-group"><div class="ribbon-group-cols">
          <div class="ribbon-row">
            <button type="button" class="rbtn-select font-picker-btn" id="p-font-btn" style="width:132px;text-align:left;font-family:${F() ? F().resolveStack(curFontName) : 'inherit'};" ${canFmtTxt ? '' : 'disabled'}>${S().escHtml(curFontName)} ▾</button>
            <select class="rbtn-select" id="p-font-size" style="width:52px;" ${canFmtTxt ? '' : 'disabled'}>
              ${[10, 12, 14, 16, 18, 20, 22, 24, 28, 32, 36, 42, 48, 54, 64, 72].map((s) => `<option value="${s}" ${sel && sel.fontSize === s ? 'selected' : ''}>${s}</option>`).join('')}
            </select>
            <button class="rbtn-sm ${sel && sel.bold ? 'active' : ''}" data-p-fmt="bold" ${canFmtTxt ? '' : 'disabled'}><b>B</b></button>
            <button class="rbtn-sm ${sel && sel.italic ? 'active' : ''}" data-p-fmt="italic" ${canFmtTxt ? '' : 'disabled'}><i>I</i></button>
            <button class="rbtn-sm ${sel && sel.underline ? 'active' : ''}" data-p-fmt="underline" ${canFmtTxt ? '' : 'disabled'}><u>U</u></button>
          </div>
          <div class="ribbon-row">
            <button class="rbtn-sm ${sel && sel.align === 'left' ? 'active' : ''}" data-p-align="left" ${canFmtTxt ? '' : 'disabled'}>${window.icon('alignL', 14)}</button>
            <button class="rbtn-sm ${sel && sel.align === 'center' ? 'active' : ''}" data-p-align="center" ${canFmtTxt ? '' : 'disabled'}>${window.icon('alignC', 14)}</button>
            <button class="rbtn-sm ${sel && sel.align === 'right' ? 'active' : ''}" data-p-align="right" ${canFmtTxt ? '' : 'disabled'}>${window.icon('alignR', 14)}</button>
            <button class="rbtn-sm ${sel && sel.flipX ? 'active' : ''}" data-p-act="flipX" data-touch-secondary="1" ${sel ? '' : 'disabled'} title="Lật ngang">${window.icon('flipH', 14)}</button>
            <button class="rbtn-sm ${sel && sel.flipY ? 'active' : ''}" data-p-act="flipY" data-touch-secondary="1" ${sel ? '' : 'disabled'} title="Lật dọc">${window.icon('flipV', 14)}</button>
            <button class="rbtn-sm ${sel && sel.locked ? 'active' : ''}" data-p-act="toggleLock" data-touch-secondary="1" ${sel ? '' : 'disabled'} title="Khóa vị trí">${window.icon(sel && sel.locked ? 'lock' : 'unlock', 14)}</button>
          </div>
        </div><div class="ribbon-group-label">Phông chữ, Lật &amp; Khóa</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-p-act="playAll" style="color:var(--ppt-orange);">${window.icon('play', 21)}<span>Trình chiếu</span></button>
          <button class="rbtn-lg ${state.showInspector ? 'active' : ''}" data-p-act="toggleInsp">${window.icon('panelRight', 20)}<span>Thuộc tính</span></button>
          <button class="rbtn-lg" data-p-act="focusMode" data-touch-secondary="1">${window.icon('focus', 20)}<span>Tập trung</span></button>
          <button class="rbtn-lg" data-p-act="aiOutline" title="AI tạo dàn ý Slide (Ctrl+Shift+G)">${window.icon('ai', 19)}<span>Dàn ý AI</span></button>
        </div><div class="ribbon-group-label">Xem &amp; Trợ lý</div></div>`;
    } else if (state.activeTab === 'insert') {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-p-act="addText">${window.icon('textBox', 20)}<span>Hộp chữ</span></button>
          <button class="rbtn-lg" data-p-act="addImage">${window.icon('image', 20)}<span>Hình ảnh</span></button>
          <button class="rbtn-lg" data-p-act="addShape">${window.icon('shape', 20)}<span>Hình khối<br>(${SHAPES.length} mẫu)</span></button>
        </div><div class="ribbon-group-label">Cơ bản</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-p-act="addSmartArt" style="color:var(--ppt-orange);">${window.icon('smartart', 20)}<span>SmartArt<br>(8 sơ đồ)</span></button>
          <button class="rbtn-lg" data-p-act="addTable">${window.icon('table', 20)}<span>Bảng biểu</span></button>
          <button class="rbtn-lg" data-p-act="addChart">${window.icon('chart', 20)}<span>Biểu đồ<br>SVG</span></button>
        </div><div class="ribbon-group-label">Dữ liệu &amp; Sơ đồ</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-p-act="drawPad" data-touch-secondary="1">${window.icon('pen', 20)}<span>Vẽ tay<br>Bút Lenovo</span></button>
          <button class="rbtn-lg" data-p-act="addQr">${window.icon('qr', 20)}<span>Mã QR<br>Offline</span></button>
          <button class="rbtn-lg" data-p-act="addSlideNum" data-touch-secondary="1">${window.icon('header', 20)}<span>Số trang</span></button>
          <button class="rbtn-lg" data-p-act="aiOutline">${window.icon('ai', 20)}<span>AI Dàn ý<br>Slide</span></button>
        </div><div class="ribbon-group-label">Công cụ Tablet</div></div>`;
    } else if (state.activeTab === 'design') {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content" style="gap:5px;">
          ${S().PPT_THEMES.map((t) => `<button data-p-theme="${t.id}" title="${t.name}" style="width:48px;height:44px;border-radius:6px;background:${t.bgGrad};border:2px solid ${file.pptData.themeId === t.id ? '#D97706' : 'var(--border)'};display:flex;align-items:flex-end;padding:4px;"><span style="width:100%;height:5px;border-radius:2px;background:${t.primary};"></span></button>`).join('')}
        </div><div class="ribbon-group-label">Chủ đề Gehihi Slides (10 mẫu)</div></div>
        <div class="ribbon-group"><div class="ribbon-group-cols">
          <div class="ribbon-row">
            <input type="color" id="p-bg-color" value="${sl.bg || '#FFFFFF'}" style="width:30px;height:25px;border:none;cursor:pointer;" title="Màu nền">
            <button class="rbtn-sm" data-p-act="setBgImage">${window.icon('image', 14)} Ảnh nền</button>
            ${sl.bgImage ? '<button class="rbtn-sm" data-p-act="clearBgImage">Xóa ảnh</button>' : ''}
            <button class="rbtn-sm" data-p-act="applyBgAll">Áp dụng hết</button>
          </div>
          <div class="ribbon-row">
            <button class="rbtn-sm ${file.pptData.aspect === '16:9' ? 'active' : ''}" data-p-aspect="16:9">16:9</button>
            <button class="rbtn-sm ${file.pptData.aspect === '4:3' ? 'active' : ''}" data-p-aspect="4:3">4:3</button>
            <button class="rbtn-sm ${state.showGrid ? 'active' : ''}" data-p-act="toggleGrid">${window.icon('gridLines', 14)} Lưới căn</button>
          </div>
        </div><div class="ribbon-group-label">Nền, Tỷ lệ &amp; Lưới</div></div>`;
    } else if (state.activeTab === 'transitions') {
      body = `
        <div class="ribbon-group" style="max-width:70vw;"><div class="ribbon-group-content ribbon-scroll-strip">
          ${TRANSITIONS.map((tr) => `<button class="rbtn-lg ${sl.transition === tr.key ? 'active' : ''}" data-p-tr="${tr.key}" style="min-width:60px;">${window.icon('transition', 17)}<span>${tr.label}</span></button>`).join('')}
        </div><div class="ribbon-group-label">Hiệu ứng chuyển Slide (${TRANSITIONS.length} hiệu ứng — cuộn ngang)</div></div>
        <div class="ribbon-group"><div class="ribbon-group-cols">
          <div class="ribbon-row">
            <span style="font-size:11.5px;">Tốc độ:</span>
            <select class="rbtn-select" id="p-tr-dur">${[250, 450, 650, 900, 1200, 1600, 2000].map((d) => `<option value="${d}" ${(sl.duration || 500) === d ? 'selected' : ''}>${d / 1000}s</option>`).join('')}</select>
            <button class="rbtn-sm" data-p-act="trModal">Bảng đầy đủ ▾</button>
          </div>
          <div class="ribbon-row">
            <button class="rbtn-sm" data-p-act="previewTr">${window.icon('play', 14)} Xem thử</button>
            <button class="rbtn-sm" data-p-act="trAll">Áp dụng hết</button>
          </div>
        </div><div class="ribbon-group-label">Thời gian &amp; Xem</div></div>`;
    } else if (state.activeTab === 'animations') {
      body = `
        <div class="ribbon-group" style="max-width:70vw;"><div class="ribbon-group-content ribbon-scroll-strip">
          ${ANIMATIONS.map((an) => `<button class="rbtn-lg ${sel && (sel.anim || 'none') === an.key ? 'active' : ''}" data-p-anim="${an.key}" ${sel ? '' : 'disabled'} style="min-width:56px;">${window.icon('sparkle', 17)}<span>${an.label}</span></button>`).join('')}
        </div><div class="ribbon-group-label">Hoạt ảnh đối tượng (${ANIMATIONS.length} mẫu) ${sel ? '• Đang chọn' : '• Chọn 1 đối tượng'}</div></div>
        <div class="ribbon-group"><div class="ribbon-group-cols">
          <div class="ribbon-row">
            <span style="font-size:11.5px;">Tốc độ:</span>
            <select class="rbtn-select" id="p-anim-dur" ${sel ? '' : 'disabled'}>${[350, 650, 1000, 1400].map((d) => `<option value="${d}" ${((sel && sel.animDur) || 650) === d ? 'selected' : ''}>${d / 1000}s</option>`).join('')}</select>
          </div>
          <div class="ribbon-row">
            <button class="rbtn-sm" data-p-act="previewAnims">${window.icon('play', 14)} Chạy thử hoạt ảnh</button>
          </div>
        </div><div class="ribbon-group-label">Xem trước</div></div>`;
    } else if (state.activeTab === 'show') {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-p-act="playAll" style="color:var(--ppt-orange);">${window.icon('play', 22)}<span>Từ đầu<br>(F5)</span></button>
          <button class="rbtn-lg" data-p-act="playCur">${window.icon('play', 20)}<span>Từ Slide<br>hiện tại</span></button>
          <button class="rbtn-lg" data-p-act="presenter">${window.icon('presenter', 22)}<span>Chế độ<br>Diễn giả</span></button>
        </div><div class="ribbon-group-label">Bắt đầu trình chiếu</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg ${state.sorterMode ? 'active' : ''}" data-p-act="toggleSorter" data-touch-secondary="1">${window.icon('sorter', 20)}<span>Sắp xếp<br>Slide</span></button>
          <button class="rbtn-lg" data-p-act="toggleHide" data-touch-secondary="1">${window.icon('eyeOff', 20)}<span>${sl.hidden ? 'Hiện Slide' : 'Ẩn Slide'}</span></button>
          <button class="rbtn-lg" data-p-act="versions" data-touch-secondary="1">${window.icon('history', 20)}<span>Lịch sử<br>phiên bản</span></button>
          <button class="rbtn-lg" data-p-act="exportPdf">${window.icon('pdf', 20)}<span>Xuất PDF</span></button>
          <button class="rbtn-lg" data-p-act="exportPptx">${window.icon('pptBadge', 20)}<span>Xuất .pptx</span></button>
          <button class="rbtn-lg" data-p-act="exportMore">${window.icon('export', 20)}<span>Định dạng khác…</span></button>
          <button class="rbtn-lg" data-p-act="exportHtml" data-touch-secondary="1">${window.icon('export', 20)}<span>Xuất HTML</span></button>
        </div><div class="ribbon-group-label">Quản lý &amp; Xuất</div></div>`;
    }

    return `
      <div class="ribbon-shell">
        <div class="ribbon-tabs-bar">
          <button class="ribbon-file-btn" id="ribbon-open-file">Tệp</button>
          ${tabs.map((t) => `<button class="ribbon-tab ${state.activeTab === t.id ? 'active' : ''}" data-p-tab="${t.id}">${t.label}</button>`).join('')}
          <div class="ribbon-tab-spacer"></div>
          ${A().renderTouchModeRibbonBtn ? A().renderTouchModeRibbonBtn() : ''}
          <button class="ribbon-collapse-btn" id="p-ribbon-toggle">${window.icon(state.ribbonCollapsed ? 'chevronDown' : 'chevronUp', 16)}</button>
        </div>
        <div class="ribbon-body ${state.ribbonCollapsed ? 'collapsed' : ''}">${body}</div>
      </div>`;
  }

  function renderInspector(file) {
    if (!state.showInspector || state.sorterMode) return '';
    const sl = currentSlide(file);
    const multiList = selectedEls(file);
    const el = selectedEl(file);
    const layerLabel = (e, idx) => {
      if (e.type === 'text') return `Chữ: ${(e.text || '').replace(/\n/g, ' ').slice(0, 16) || 'Hộp chữ'}`;
      if (e.type === 'shape') {
        const meta = SHAPES.find((s) => s.key === e.shape);
        return `Hình: ${(meta && meta.label) || e.shape || 'rect'}`;
      }
      if (e.type === 'chart') return `Biểu đồ: ${(e.chart && e.chart.title) || 'SVG'}`;
      if (e.type === 'table') return 'Bảng biểu';
      return `Ảnh #${idx + 1}`;
    };

    const layersHtml = `
      <div class="insp-section">
        <div class="insp-title">Danh sách Lớp (${sl.elements.length})</div>
        <div style="display:flex;flex-direction:column;gap:3px;max-height:140px;overflow-y:auto;">
          ${sl.elements.slice().reverse().map((item, i) => `
            <button class="layer-row ${isElSelected(item.id) ? 'active' : ''}" data-sel-layer="${item.id}">
              <span style="flex:1;text-align:left;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${S().escHtml(layerLabel(item, i))}</span>
              ${item.locked ? window.icon('lock', 12) : ''}
              ${item.anim && item.anim !== 'none' ? `<span style="font-size:9.5px;color:var(--ppt-orange);">✦</span>` : ''}
            </button>`).join('') || '<div style="font-size:11.5px;color:var(--text-muted);">Slide trống</div>'}
        </div>
      </div>`;

    if (multiList.length > 1) {
      return `<aside class="ppt-inspector">
        <div class="pane-header"><span>Đã chọn ${multiList.length} đối tượng</span><button class="icon-act" style="width:22px;height:22px;" id="p-insp-close">${window.icon('close', 13)}</button></div>
        <div class="inspector-scroll">
          <div class="insp-section">
            <div class="insp-title">Thao tác nhóm chọn</div>
            <div class="insp-grid2">
              <button class="btn btn-sm" data-p-act="copyEl">Sao chép</button>
              <button class="btn btn-sm" data-p-act="dupEl">Nhân bản</button>
              <button class="btn btn-sm" data-p-act="centerH">Giữa ngang</button>
              <button class="btn btn-sm" data-p-act="centerV">Giữa dọc</button>
              <button class="btn btn-sm" data-p-act="front">Lên trên cùng</button>
              <button class="btn btn-sm" data-p-act="back">Xuống đáy</button>
              <button class="btn btn-sm" data-p-act="pasteStyle">Dán kiểu</button>
              <button class="btn btn-sm btn-danger" data-p-act="delEl">Xóa nhóm</button>
            </div>
            <div style="font-size:11px;color:var(--text-muted);margin-top:8px;">Mẹo: Kéo thả hoặc dùng phím Mũi tên để di chuyển cả nhóm. Giữ Alt khi kéo để nhân bản nhanh.</div>
          </div>
          ${layersHtml}
        </div>
      </aside>`;
    }

    if (!el) {
      return `<aside class="ppt-inspector">
        <div class="pane-header"><span>Thuộc tính &amp; Lớp</span><button class="icon-act" style="width:22px;height:22px;" id="p-insp-close">${window.icon('close', 13)}</button></div>
        <div class="inspector-scroll">
          ${layersHtml}
          <div class="insp-section">
            <div class="insp-title">Thao tác Slide ${state.slideIdx + 1}</div>
            <div style="display:flex;flex-direction:column;gap:6px;">
              <button class="btn btn-sm" data-p-act="moveSlideUp">▲ Di chuyển lên</button>
              <button class="btn btn-sm" data-p-act="moveSlideDown">▼ Di chuyển xuống</button>
              <button class="btn btn-sm" data-p-act="dupSlide">Nhân bản Slide</button>
              <button class="btn btn-sm btn-danger" data-p-act="delSlide">Xóa Slide này</button>
            </div>
          </div>
        </div>
      </aside>`;
    }

    const canTxt = el.type === 'text' || el.type === 'shape';
    return `<aside class="ppt-inspector">
      <div class="pane-header"><span>Định dạng đối tượng</span><button class="icon-act" style="width:22px;height:22px;" id="p-insp-close">${window.icon('close', 13)}</button></div>
      <div class="inspector-scroll">
        <div class="insp-section">
          <div class="insp-title">Vị trí, Kích thước &amp; Lật</div>
          <div class="insp-grid2">
            <label class="insp-field">X<input type="number" id="in-x" value="${Math.round(el.x)}"></label>
            <label class="insp-field">Y<input type="number" id="in-y" value="${Math.round(el.y)}"></label>
            <label class="insp-field">Rộng<input type="number" id="in-w" value="${Math.round(el.w)}"></label>
            <label class="insp-field">Cao<input type="number" id="in-h" value="${Math.round(el.h)}"></label>
            <label class="insp-field">Xoay (°)<input type="number" id="in-rot" value="${Math.round(el.rotation || 0)}"></label>
            <label class="insp-field">Độ mờ<input type="range" id="in-op" min="0.1" max="1" step="0.05" value="${el.opacity == null ? 1 : el.opacity}"></label>
          </div>
          <div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:4px;margin-top:6px;">
            <button class="btn btn-sm" data-p-act="toggleLock" title="Khóa">${window.icon(el.locked ? 'lock' : 'unlock', 13)}</button>
            <button class="btn btn-sm ${el.flipX ? 'btn-primary' : ''}" data-p-act="flipX" title="Lật ngang">${window.icon('flipH', 13)}</button>
            <button class="btn btn-sm ${el.flipY ? 'btn-primary' : ''}" data-p-act="flipY" title="Lật dọc">${window.icon('flipV', 13)}</button>
          </div>
        </div>
        ${canTxt ? `<div class="insp-section"><div class="insp-title">${el.type === 'shape' ? 'Chữ bên trong hình' : 'Phông chữ &amp; Màu chữ'}</div>
          <button type="button" class="btn btn-sm" id="in-font-btn" style="width:100%;justify-content:space-between;margin-bottom:6px;font-family:${F() ? F().resolveStack(el.fontFamily || 'Be Vietnam Pro') : 'inherit'};"><span>${S().escHtml(el.fontFamily || 'Be Vietnam Pro')}</span><span>▾</span></button>
          <div class="insp-grid2">
            <label class="insp-field">Cỡ chữ<input type="number" id="in-fs" value="${el.fontSize || (el.type === 'shape' ? 16 : 22)}"></label>
            <label class="insp-field">Màu chữ<input type="color" id="in-tc" value="${el.color || '#1F2937'}"></label>
          </div>
          ${el.type === 'shape' ? `<button type="button" class="btn btn-sm" id="in-edit-shape-txt" style="width:100%;margin-top:6px;">✎ Nhập / sửa chữ trong hình</button>` : ''}
        </div>` : ''}
        ${el.type !== 'chart' ? `<div class="insp-section"><div class="insp-title">Nền, Gradient &amp; Đường viền</div><div class="insp-grid2">
          <label class="insp-field">Màu nền<input type="color" id="in-fill" value="${el.fill && el.fill.startsWith('#') ? el.fill : '#FFFFFF'}"></label>
          <label class="insp-field">Màu viền<input type="color" id="in-stroke" value="${el.stroke && el.stroke.startsWith('#') ? el.stroke : '#94A3B8'}"></label>
          <label class="insp-field">Dày viền<input type="number" id="in-sw" min="0" max="16" value="${el.strokeWidth || 0}"></label>
          <label class="insp-field">Kiểu nét<select id="in-stroke-style">
            <option value="solid" ${(!el.strokeStyle || el.strokeStyle === 'solid') ? 'selected' : ''}>Liền</option>
            <option value="dashed" ${el.strokeStyle === 'dashed' ? 'selected' : ''}>Nét đứt</option>
            <option value="dotted" ${el.strokeStyle === 'dotted' ? 'selected' : ''}>Chấm bi</option>
          </select></label>
        </div>
        ${el.type === 'shape' ? `<div style="margin-top:7px;"><div style="font-size:10.5px;color:var(--text-muted);margin-bottom:4px;">Màu chuyển sắc (Gradient)</div>
          <div class="grad-swatch-grid">${GRADIENT_PRESETS.map((g) => `<button type="button" class="grad-swatch-btn ${(el.fillGrad || 'none') === g.id ? 'active' : ''}" data-in-grad="${g.id}" title="${g.label}" style="background:${g.stops ? `linear-gradient(135deg,${g.stops[0]},${g.stops[1]})` : '#E2E8F0'};">${g.stops ? '' : '×'}</button>`).join('')}</div></div>` : ''}
        <div class="insp-grid2" style="margin-top:6px;">
          <label class="insp-field">Bo góc<input type="number" id="in-rad" min="0" max="80" value="${el.radius || 0}"></label>
          <label style="display:flex;align-items:center;gap:6px;font-size:12px;padding-top:14px;"><input type="checkbox" id="in-shadow" ${el.shadow ? 'checked' : ''}> Đổ bóng</label>
        </div>
        </div>` : `<div class="insp-section"><button class="btn btn-primary btn-sm" id="in-edit-chart" style="width:100%;">Sửa số liệu biểu đồ</button></div>`}
        <div class="insp-section">
          <div class="insp-title">Căn lề Slide &amp; Lớp</div>
          <div class="insp-grid2">
            <button class="btn btn-sm" data-p-act="front">Lên trên cùng</button>
            <button class="btn btn-sm" data-p-act="back">Xuống đáy</button>
            <button class="btn btn-sm" data-p-act="centerH">Giữa ngang</button>
            <button class="btn btn-sm" data-p-act="centerV">Giữa dọc</button>
          </div>
        </div>
        ${layersHtml}
      </div>
    </aside>`;
  }

  function render(container, file, opts = {}) {
    const st = use(file, container);
    if (st.inkHandle && st.inkHandle.destroy) { st.inkHandle.destroy(); st.inkHandle = null; }
    ensureHistory(file);
    if (opts.ribbonHost) mountRibbon(opts.ribbonHost, container, file);
    const pd = file.pptData;
    const dims = getDims(file);
    const sl = currentSlide(file);
    if (!pd.slides.length) pd.slides.push(S().makeSlide());
    container.dataset.pptPane = '1';
    container.dataset.fileId = file.id;
    updateStatsBar(file);

    if (state.sorterMode) {
      container.innerHTML = `<div class="ppt-shell"><div class="ppt-sorter-view">
        ${pd.slides.map((s, i) => `<div class="sorter-card ${i === state.slideIdx ? 'active' : ''}" data-sorter-idx="${i}">
          <div style="overflow:hidden;border-radius:4px;">${renderMiniSlide(s, dims, 210)}</div>
          <div class="sorter-card-foot"><span>Slide ${i + 1}${s.hidden ? ' (Ẩn)' : ''}</span><span style="font-size:10.5px;color:var(--text-muted);">${s.transition || 'none'}</span></div>
        </div>`).join('')}
      </div></div>`;
      bindEvents(container, file, dims);
      return;
    }

    const inkOn = Ink() && Ink().toolConfig.enabled;
    const selList = selectedEls(file);
    const isMulti = selList.length > 1;
    container.innerHTML = `
      <div class="ppt-shell">
        <aside class="ppt-thumbs-pane">
          <div class="pane-header"><span>Slides (${pd.slides.length})</span><button class="icon-act" style="width:24px;height:24px;" data-p-act="newSlide" title="Thêm Slide">${window.icon('plus', 15)}</button></div>
          <div class="ppt-thumbs-list">
            ${pd.slides.map((s, i) => `<div class="ppt-thumb-row ${i === state.slideIdx ? 'active' : ''} ${s.hidden ? 'hidden-slide' : ''}" data-go-slide="${i}">
              <span class="ppt-thumb-num">${i + 1}</span>
              <div class="ppt-thumb-frame">${renderMiniSlide(s, dims, 144)}${s.transition && s.transition !== 'none' ? `<span class="ppt-thumb-badge">${s.transition}</span>` : ''}</div>
            </div>`).join('')}
          </div>
        </aside>
        <section class="ppt-center">
          ${inkOn ? Ink().renderInkToolbarHtml({ visible: sl.inkVisible !== false, strokeCount: (sl.inkStrokes || []).length, onPrefix: file.id, surfaceId: `${file.id}:s${state.slideIdx}` }) : ''}
          <div class="ppt-stage-scroller">
            <div class="ppt-slide-host">
              <div class="ppt-slide-canvas ${state.showGrid ? 'show-grid' : ''}"
                   style="width:${dims.w}px;height:${dims.h}px;background:${slideBgStyle(sl)};--tr-dur:${sl.duration || 500}ms;">
                ${sl.elements.map((el) => renderElementHtml(el, true, isElSelected(el.id), el.id === state.editingElId, false, 0, isMulti && isElSelected(el.id))).join('')}
              </div>
            </div>
          </div>
          <div class="ppt-notes-bar ${state.notesCollapsed ? 'collapsed' : ''}">
            <div class="ppt-notes-head"><span>Ghi chú diễn giả (Speaker Notes)</span><span>${state.notesCollapsed ? '▲ Mở' : '▼ Thu'}</span></div>
            ${state.notesCollapsed ? '' : `<textarea placeholder="Nhập ghi chú gợi ý cho người thuyết trình...">${S().escHtml(sl.notes || '')}</textarea>`}
          </div>
          ${state.smartLayoutBanner && sl.elements.some((x) => x.id === state.smartLayoutBanner.elId) ? `
            <div class="ppt-smart-layout-bar" id="ppt-smart-layout-bar">
              <span class="slb-msg">Slide đang khá chật để đặt ${S().escHtml(state.smartLayoutBanner.kindLabel || 'đối tượng')} không đè chữ:</span>
              <button type="button" class="btn btn-sm btn-primary" data-slb-act="twoCol">${window.icon('layoutCols', 14)} Chuyển sang layout 2 cột</button>
              <button type="button" class="btn btn-sm" data-slb-act="newSlide">${window.icon('plus', 14)} Tạo Slide trắng mới</button>
              <button type="button" class="icon-act" style="width:26px;height:26px;" data-slb-act="dismiss" title="Đóng gợi ý">${window.icon('close', 13)}</button>
            </div>` : ''}
        </section>
        ${renderInspector(file)}
      </div>`;
    bindEvents(container, file, dims);
    attachSlideInk(container, file, dims);
    requestAnimationFrame(() => fitStage(file, container));
  }

  function attachSlideInk(container, file, dims) {
    if (!Ink()) return;
    const st = use(file, container);
    const sl = currentSlide(file);
    const sid = `${file.id}:s${st.slideIdx}`;
    if (!Array.isArray(sl.inkStrokes)) sl.inkStrokes = [];
    const host = container.querySelector('.ppt-slide-host');
    if (!host) return;
    const syncInkBar = (next) => {
      const visLbl = container.querySelector('[data-ink-vis]');
      if (visLbl && visLbl.parentElement) {
        visLbl.parentElement.lastChild.textContent = ` Hiện lớp (${next.length})`;
      }
      const uBtn = container.querySelector('[data-ink-undo]');
      const rBtn = container.querySelector('[data-ink-redo]');
      const cBtn = container.querySelector('[data-ink-clear]');
      if (uBtn) uBtn.disabled = !(Ink().canUndo(sid) || next.length > 0);
      if (rBtn) rBtn.disabled = !Ink().canRedo(sid);
      if (cBtn) cBtn.disabled = !next.length;
    };
    Ink().bindInkToolbar(container, {
      surfaceId: sid,
      getStrokes: () => sl.inkStrokes || [],
      setStrokes: (next) => { sl.inkStrokes = next; commitChange(file); syncInkBar(next); },
      isVisible: () => sl.inkVisible !== false,
      setVisible: (v) => { sl.inkVisible = v; commitChange(file); },
      onRefresh: () => A().render()
    });
    st.inkHandle = Ink().attachSurface({
      surfaceId: sid,
      hostEl: host, scrollerEl: container.querySelector('.ppt-stage-scroller'),
      logicalW: dims.w, logicalH: dims.h,
      getStrokes: () => sl.inkStrokes || [],
      setStrokes: (next) => {
        sl.inkStrokes = next;
        commitChange(file);
        syncInkBar(next);
      },
      isVisible: () => sl.inkVisible !== false,
      getZoom: () => st.zoom,
      onRefreshToolbar: () => A().render(),
      onSetZoom: (z, opts) => {
        setZoom(z, file, container, opts);
      }
    });
  }

  function updateStatsBar(file) {
    use(file);
    const el = document.getElementById('status-stats-left');
    if (!el || !file.pptData) return;
    const cnt = selectedEls(file).length;
    el.innerHTML = `<span>Slide ${state.slideIdx + 1} / ${file.pptData.slides.length}</span><span>•</span><span>${file.pptData.aspect || '16:9'}</span>${cnt > 1 ? `<span>•</span><span>Đã chọn ${cnt} đối tượng</span>` : ''}`;
  }

  function mountRibbon(host, mountEl, file) {
    if (!host || !file) return;
    use(file, mountEl);
    host.innerHTML = renderRibbon(file);
    host.querySelectorAll('.ribbon-body button').forEach((b) => { b.onpointerdown = (e) => e.preventDefault(); });
    bindEvents(host, file, getDims(file));
    if (A().setupRibbonTouchOverflow) A().setupRibbonTouchOverflow(host);
  }

  function fitStage(file, paneEl) {
    use(file);
    const root = paneEl || mountOf(file);
    const scroller = root.querySelector('.ppt-stage-scroller');
    const host = root.querySelector('.ppt-slide-host');
    const canvas = root.querySelector('.ppt-slide-canvas');
    if (!scroller || !host || !canvas) return 1;
    const dims = getDims(file);
    const availW = Math.max(180, scroller.clientWidth - 40);
    const availH = Math.max(120, scroller.clientHeight - 40);
    const baseScale = Math.min(availW / dims.w, availH / dims.h, 1.35);
    const scale = Math.max(0.15, baseScale * (state.zoom / 100));
    host.style.width = Math.round(dims.w * scale) + 'px';
    host.style.height = Math.round(dims.h * scale) + 'px';
    canvas.style.transform = `scale(${scale})`;
    canvas.dataset.scale = String(scale);
    if (state.inkHandle && state.inkHandle.scheduleSyncResolution) {
      state.inkHandle.scheduleSyncResolution(140);
    }
    return scale;
  }

  function setZoom(z, file, mountEl, opts = {}) {
    use(file, mountEl);
    const root = mountEl || mountOf(file);
    const scroller = root.querySelector('.ppt-stage-scroller');
    const host = root.querySelector('.ppt-slide-host');
    const canvas = root.querySelector('.ppt-slide-canvas');
    const oldScale = canvas ? (parseFloat(canvas.dataset.scale || '1') || 1) : 1;
    const clamped = Math.max(25, Math.min(300, Math.round(Number(z) || 100)));
    state.zoom = clamped;

    if (scroller && host && oldScale > 0) {
      const sr = scroller.getBoundingClientRect();
      const hr = host.getBoundingClientRect();
      const vx = opts.anchorX != null ? (opts.anchorX - sr.left) : (sr.width / 2);
      const vy = opts.anchorY != null ? (opts.anchorY - sr.top) : (sr.height / 2);
      const slideX = (sr.left + vx - hr.left) / oldScale;
      const slideY = (sr.top + vy - hr.top) / oldScale;

      const newScale = fitStage(file, mountEl);
      const hrAfter = host.getBoundingClientRect();
      const contentHostLeft = (hrAfter.left - sr.left) + scroller.scrollLeft;
      const contentHostTop = (hrAfter.top - sr.top) + scroller.scrollTop;
      scroller.scrollLeft = Math.max(0, contentHostLeft + slideX * newScale - vx);
      scroller.scrollTop = Math.max(0, contentHostTop + slideY * newScale - vy);
    } else {
      fitStage(file, mountEl);
    }

    if (state.inkHandle) {
      if (opts.isGestureEnd && state.inkHandle.syncResolution) {
        state.inkHandle.syncResolution(false);
      } else if (state.inkHandle.scheduleSyncResolution) {
        state.inkHandle.scheduleSyncResolution(130);
      }
    }

    const slider = document.getElementById('sb-zoom-slider');
    const btn = document.getElementById('sb-zoom-reset');
    if (slider) slider.value = String(clamped);
    if (btn) btn.textContent = `${clamped}% ▾`;
  }

  function fitWidth(file, mountEl) {
    use(file, mountEl);
    const root = mountEl || mountOf(file);
    const scroller = root.querySelector('.ppt-stage-scroller');
    if (!scroller) { setZoom(100, file, mountEl); return 100; }
    const dims = getDims(file);
    const availW = Math.max(180, scroller.clientWidth - 40);
    const availH = Math.max(120, scroller.clientHeight - 40);
    const baseScale = Math.min(availW / dims.w, availH / dims.h, 1.35);
    const target = Math.max(25, Math.min(300, Math.round(((availW / dims.w) / baseScale) * 100)));
    setZoom(target, file, mountEl);
    return target;
  }

  function fitPage(file, mountEl) {
    setZoom(100, file, mountEl);
    return 100;
  }

  /* ==================== SMART LAYOUT ANTI-OVERLAP ENGINE (v7.2) ==================== */
  function isForegroundObstacle(el) {
    if (!el || el.hidden) return false;
    if (el.type === 'shape' && !el.text && el.opacity != null && el.opacity <= 0.3) return false;
    return true;
  }

  function rectsOverlap(a, b, pad = 0) {
    return a.x < b.x + b.w + pad && a.x + a.w + pad > b.x && a.y < b.y + b.h + pad && a.y + a.h + pad > b.y;
  }

  function findSmartPlacement(sl, reqW, reqH, dims, opts = {}) {
    const padX = 44, padTop = 36, padBottom = 36, gap = 16;
    const minX = padX, maxX = dims.w - padX;
    const minY = padTop, maxY = dims.h - padBottom;
    const obstacles = (sl.elements || []).filter(isForegroundObstacle);

    if (!obstacles.length) {
      return {
        x: Math.round((dims.w - reqW) / 2),
        y: Math.round((dims.h - reqH) / 2),
        w: reqW,
        h: reqH,
        crowded: false
      };
    }

    const clampX = (v) => Math.max(minX, Math.min(maxX, v));
    const clampY = (v) => Math.max(minY, Math.min(maxY, v));
    const xSet = new Set([minX, maxX]);
    const ySet = new Set([minY, maxY]);
    obstacles.forEach((o) => {
      xSet.add(Math.round(clampX(o.x - gap)));
      xSet.add(Math.round(clampX(o.x + o.w + gap)));
      ySet.add(Math.round(clampY(o.y - gap)));
      ySet.add(Math.round(clampY(o.y + o.h + gap)));
    });
    const xs = Array.from(xSet).sort((a, b) => a - b);
    const ys = Array.from(ySet).sort((a, b) => a - b);
    const nx = xs.length - 1, ny = ys.length - 1;

    // Occupancy matrix across coordinate-compressed grid
    const occ = [];
    for (let r = 0; r < ny; r++) {
      const row = [];
      const cy = (ys[r] + ys[r + 1]) / 2;
      for (let c = 0; c < nx; c++) {
        const cx = (xs[c] + xs[c + 1]) / 2;
        let hit = false;
        for (let i = 0; i < obstacles.length; i++) {
          const o = obstacles[i];
          if (cx > o.x - gap + 0.5 && cx < o.x + o.w + gap - 0.5 && cy > o.y - gap + 0.5 && cy < o.y + o.h + gap - 0.5) {
            hit = true;
            break;
          }
        }
        row.push(hit ? 1 : 0);
      }
      occ.push(row);
    }

    const minW = opts.keepSquare ? Math.min(reqW, 130) : Math.max(160, Math.round(reqW * 0.56));
    const minH = opts.keepSquare ? Math.min(reqH, 130) : Math.max(120, Math.round(reqH * 0.56));

    let bestFull = null;
    let bestFullScore = -Infinity;
    let bestFit = null;
    let bestFitScore = -Infinity;

    for (let r1 = 0; r1 < ny; r1++) {
      const blockedCol = new Array(nx).fill(0);
      for (let r2 = r1; r2 < ny; r2++) {
        for (let c = 0; c < nx; c++) if (occ[r2][c]) blockedCol[c] = 1;
        let c1 = 0;
        while (c1 < nx) {
          if (blockedCol[c1]) { c1++; continue; }
          let c2 = c1;
          while (c2 < nx && !blockedCol[c2]) c2++;
          const rx = xs[c1], ry = ys[r1], rw = xs[c2] - rx, rh = ys[r2 + 1] - ry;
          if (rw >= minW && rh >= minH) {
            const belowTitleBonus = ry >= 100 ? 40000 : 0;
            const centerBonus = -Math.abs((rx + rw / 2) - dims.w * 0.52) * 18;
            if (rw >= reqW && rh >= reqH) {
              const score = belowTitleBonus + (rw * rh * 0.25) + centerBonus;
              if (score > bestFullScore) {
                bestFullScore = score;
                bestFull = { x: rx, y: ry, w: rw, h: rh };
              }
            } else {
              const areaScore = belowTitleBonus + rw * rh + centerBonus;
              if (areaScore > bestFitScore) {
                bestFitScore = areaScore;
                bestFit = { x: rx, y: ry, w: rw, h: rh };
              }
            }
          }
          c1 = c2 + 1;
        }
      }
    }

    if (bestFull) {
      return {
        x: Math.round(bestFull.x + (bestFull.w - reqW) / 2),
        y: Math.round(bestFull.y + (bestFull.h - reqH) / 2),
        w: reqW,
        h: reqH,
        crowded: false
      };
    }

    if (bestFit) {
      let fitW = Math.min(reqW, bestFit.w);
      let fitH = Math.min(reqH, bestFit.h);
      if (opts.keepSquare) {
        const s = Math.min(fitW, fitH);
        fitW = s; fitH = s;
      } else if (opts.keepAspect && reqW > 0 && reqH > 0) {
        const k = Math.min(fitW / reqW, fitH / reqH);
        fitW = reqW * k; fitH = reqH * k;
      }
      fitW = Math.round(fitW);
      fitH = Math.round(fitH);
      return {
        x: Math.round(bestFit.x + (bestFit.w - fitW) / 2),
        y: Math.round(bestFit.y + (bestFit.h - fitH) / 2),
        w: fitW,
        h: fitH,
        crowded: false,
        autoScaled: true
      };
    }

    // Slide is crowded -> place compact preview & surface Smart Layout banner
    const cw = Math.min(reqW, 420);
    const ch = Math.min(reqH, 240);
    return {
      x: Math.round((dims.w - cw) / 2),
      y: Math.round((dims.h - ch) / 2),
      w: cw,
      h: ch,
      crowded: true
    };
  }

  function insertElementSmart(file, elSpec, meta = {}) {
    use(file);
    const sl = currentSlide(file);
    const dims = getDims(file);
    const hadObstacles = (sl.elements || []).some(isForegroundObstacle);
    const pos = findSmartPlacement(sl, elSpec.w, elSpec.h, dims, meta);
    const el = S().makeEl({ ...elSpec, x: pos.x, y: pos.y, w: pos.w, h: pos.h });
    sl.elements.push(el);
    setSelection([el.id]);
    if (pos.crowded) {
      state.smartLayoutBanner = {
        elId: el.id,
        kindLabel: meta.label || 'đối tượng',
        reqW: elSpec.w,
        reqH: elSpec.h,
        keepAspect: !!meta.keepAspect,
        keepSquare: !!meta.keepSquare
      };
      A().toast(`Slide đã chật — đã hiển thị gợi ý Layout 2 cột hoặc Tạo Slide mới.`);
    } else {
      state.smartLayoutBanner = null;
      if (hadObstacles) {
        A().toast(`Đã tự động đặt ${meta.label || 'đối tượng'} vào vùng trống không đè chữ.`);
      }
    }
    commitChange(file);
    A().render();
    return el;
  }

  function applyTwoColumnReflow(file, elId) {
    use(file);
    const sl = currentSlide(file);
    const dims = getDims(file);
    const newEl = sl.elements.find((x) => x.id === elId);
    if (!newEl) { state.smartLayoutBanner = null; A().render(); return; }
    const banner = state.smartLayoutBanner || { reqW: newEl.w, reqH: newEl.h };

    const headerEls = sl.elements.filter((o) =>
      o !== newEl && isForegroundObstacle(o) && (o.y + o.h <= 145 || (o.y <= 55 && o.h <= 16))
    );
    const headerSet = new Set(headerEls);
    const bodyTop = headerEls.length
      ? Math.min(156, Math.max(110, Math.max(...headerEls.map((h) => h.y + h.h)) + 16))
      : 52;
    const leftEls = sl.elements.filter((o) => o !== newEl && isForegroundObstacle(o) && !headerSet.has(o));

    const colGap = 24;
    const usableW = dims.w - 88 - colGap;
    const leftCol = { x: 44, y: bodyTop, w: Math.round(usableW * 0.48), h: dims.h - bodyTop - 36 };
    const rightCol = { x: leftCol.x + leftCol.w + colGap, y: bodyTop, w: usableW - Math.round(usableW * 0.48), h: dims.h - bodyTop - 36 };

    if (leftEls.length) {
      const bx = Math.min(...leftEls.map((o) => o.x));
      const by = Math.min(...leftEls.map((o) => o.y));
      const bMaxX = Math.max(...leftEls.map((o) => o.x + o.w));
      const bMaxY = Math.max(...leftEls.map((o) => o.y + o.h));
      const bw = Math.max(1, bMaxX - bx);
      const bh = Math.max(1, bMaxY - by);
      const sx = leftCol.w / bw;
      const sy = leftCol.h / bh;
      const fontScale = Math.max(0.62, Math.min(1.0, Math.min(sx, sy)));
      leftEls.forEach((o) => {
        o.x = Math.round(leftCol.x + (o.x - bx) * sx);
        o.y = Math.round(leftCol.y + (o.y - by) * sy);
        o.w = Math.max(24, Math.round(o.w * sx));
        o.h = Math.max(16, Math.round(o.h * sy));
        if (typeof o.fontSize === 'number' && o.fontSize > 0) {
          o.fontSize = Math.max(11, Math.round(o.fontSize * fontScale));
        }
      });
    }

    let nw = Math.min(banner.reqW || newEl.w, rightCol.w);
    let nh = Math.min(banner.reqH || newEl.h, rightCol.h);
    if (banner.keepSquare) {
      const s = Math.min(nw, nh);
      nw = s; nh = s;
    } else if (banner.keepAspect && banner.reqW > 0 && banner.reqH > 0) {
      const k = Math.min(nw / banner.reqW, nh / banner.reqH);
      nw = banner.reqW * k; nh = banner.reqH * k;
    } else {
      nw = rightCol.w;
      nh = Math.min(rightCol.h, Math.max(180, Math.round((banner.reqH || newEl.h) * (rightCol.w / Math.max(1, banner.reqW || newEl.w)))));
    }
    newEl.w = Math.round(nw);
    newEl.h = Math.round(nh);
    newEl.x = Math.round(rightCol.x + (rightCol.w - newEl.w) / 2);
    newEl.y = Math.round(rightCol.y + (rightCol.h - newEl.h) / 2);

    state.smartLayoutBanner = null;
    setSelection([newEl.id]);
    commitChange(file);
    A().render();
    A().toast('Đã chuyển Slide sang layout 2 cột gọn gàng, không đè chữ.');
  }

  function moveElementToNewSlide(file, elId) {
    use(file);
    const pd = file.pptData;
    const curSl = currentSlide(file);
    const dims = getDims(file);
    const idx = curSl.elements.findIndex((x) => x.id === elId);
    if (idx < 0) { state.smartLayoutBanner = null; A().render(); return; }
    const [newEl] = curSl.elements.splice(idx, 1);
    const banner = state.smartLayoutBanner || { reqW: newEl.w, reqH: newEl.h };
    const reqW = Math.min(dims.w - 88, banner.reqW || newEl.w);
    const reqH = Math.min(dims.h - 88, banner.reqH || newEl.h);
    newEl.w = Math.round(reqW);
    newEl.h = Math.round(reqH);
    newEl.x = Math.round((dims.w - newEl.w) / 2);
    newEl.y = Math.round((dims.h - newEl.h) / 2);

    const freshSlide = S().makeSlide({ bg: curSl.bg || '#FFFFFF', bgGrad: curSl.bgGrad || '', elements: [newEl] });
    pd.slides.splice(state.slideIdx + 1, 0, freshSlide);
    state.slideIdx += 1;
    state.smartLayoutBanner = null;
    setSelection([newEl.id]);
    commitChange(file);
    A().render();
    A().toast('Đã tạo Slide trắng mới và đặt đối tượng ngay giữa trang.');
  }

  /* ==================== SMART MAGNETIC ALIGNMENT GUIDES (BLUE #2563EB) ==================== */
  const SNAP = 8;
  function computeSnap(el, nx, ny, others, dims) {
    const xs = [0, dims.w / 2, dims.w], ys = [0, dims.h / 2, dims.h];
    others.forEach((o) => { xs.push(o.x, o.x + o.w / 2, o.x + o.w); ys.push(o.y, o.y + o.h / 2, o.y + o.h); });
    const best = (pos, size, targets) => {
      let res = null;
      [0, size / 2, size].forEach((off) => {
        targets.forEach((t) => {
          const d = t - (pos + off);
          if (Math.abs(d) <= SNAP && (!res || Math.abs(d) < Math.abs(res.d))) res = { d, line: t };
        });
      });
      return res;
    };
    const guides = { v: [], h: [], space: [] };
    const bx = best(nx, el.w, xs);
    if (bx) {
      nx += bx.d;
      const vSet = new Set([Math.round(bx.line * 10) / 10]);
      [nx, nx + el.w / 2, nx + el.w].forEach((edge) => {
        xs.forEach((t) => { if (Math.abs(edge - t) <= 0.6) vSet.add(Math.round(t * 10) / 10); });
      });
      guides.v = Array.from(vSet);
    }
    const by = best(ny, el.h, ys);
    if (by) {
      ny += by.d;
      const hSet = new Set([Math.round(by.line * 10) / 10]);
      [ny, ny + el.h / 2, ny + el.h].forEach((edge) => {
        ys.forEach((t) => { if (Math.abs(edge - t) <= 0.6) hSet.add(Math.round(t * 10) / 10); });
      });
      guides.h = Array.from(hSet);
    }

    const overlapY = (o) => o.y < ny + el.h && o.y + o.h > ny;
    const row = others.filter(overlapY).sort((a, b) => a.x - b.x);
    const left = row.filter((o) => o.x + o.w <= nx + 1).pop();
    const right = row.find((o) => o.x >= nx + el.w - 1);
    if (left && right) {
      const total = right.x - (left.x + left.w) - el.w;
      if (total > 0) {
        const gap = total / 2, tx = left.x + left.w + gap;
        if (Math.abs(tx - nx) <= SNAP) {
          nx = tx; guides.v = [];
          const cy = ny + el.h / 2;
          guides.space.push({ x1: left.x + left.w, x2: nx, y: cy, val: Math.round(gap) }, { x1: nx + el.w, x2: right.x, y: cy, val: Math.round(gap) });
        }
      }
    } else if (left && row.length >= 2) {
      const prev = row.filter((o) => o.x + o.w <= left.x + 1).pop();
      if (prev) {
        const g = left.x - (prev.x + prev.w), tx = left.x + left.w + g;
        if (g > 0 && Math.abs(tx - nx) <= SNAP) {
          nx = tx; guides.v = [];
          const cy = ny + el.h / 2;
          guides.space.push({ x1: prev.x + prev.w, x2: left.x, y: cy, val: Math.round(g) }, { x1: left.x + left.w, x2: nx, y: cy, val: Math.round(g) });
        }
      }
    }
    const overlapX = (o) => o.x < nx + el.w && o.x + o.w > nx;
    const col = others.filter(overlapX).sort((a, b) => a.y - b.y);
    const up = col.filter((o) => o.y + o.h <= ny + 1).pop();
    const down = col.find((o) => o.y >= ny + el.h - 1);
    if (up && down) {
      const total = down.y - (up.y + up.h) - el.h;
      if (total > 0) {
        const gap = total / 2, ty = up.y + up.h + gap;
        if (Math.abs(ty - ny) <= SNAP) {
          ny = ty; guides.h = [];
          const cx = nx + el.w / 2;
          guides.space.push({ y1: up.y + up.h, y2: ny, x: cx, val: Math.round(gap) }, { y1: ny + el.h, y2: down.y, x: cx, val: Math.round(gap) });
        }
      }
    }
    return { x: nx, y: ny, guides };
  }

  function drawGuides(canvas, g) {
    canvas.querySelectorAll('.smart-guide-v,.smart-guide-h,.smart-space-line').forEach((n) => n.remove());
    const add = (html) => canvas.insertAdjacentHTML('beforeend', html);
    g.v.forEach((x) => add(`<div class="smart-guide-v" style="left:${x}px"></div>`));
    g.h.forEach((y) => add(`<div class="smart-guide-h" style="top:${y}px"></div>`));
    g.space.forEach((sp) => {
      if (sp.x1 != null) add(`<div class="smart-space-line" style="left:${sp.x1}px;top:${sp.y - 1}px;width:${Math.max(1, sp.x2 - sp.x1)}px;height:2px;background:#2563EB;"><span class="smart-space-pill">${sp.val}</span></div>`);
      else add(`<div class="smart-space-line" style="top:${sp.y1}px;left:${sp.x - 1}px;height:${Math.max(1, sp.y2 - sp.y1)}px;width:2px;background:#2563EB;"><span class="smart-space-pill">${sp.val}</span></div>`);
    });
  }

  function attachCanvasPointer(canvas, file, dims) {
    canvas.onpointerdown = (e) => {
      use(file);
      if (e.button !== 0) return;
      if (canvas.closest('.is-pan-ready, .is-panning')) return;
      if (e.pointerType === 'pen' && Ink() && Ink().toolConfig.enabled) return;
      if (state.editingElId && e.target.closest(`[data-el-id="${state.editingElId}"]`)) return;

      const scale = parseFloat(canvas.dataset.scale || '1') || 1;
      const rect = canvas.getBoundingClientRect();
      const handle = e.target.closest('[data-h]');
      const elNode = e.target.closest('[data-el-id]');

      // Click or Marquee Drag on empty slide background
      if (!elNode) {
        e.preventDefault();
        const hadSel = !!(state.selectedElId || state.selectedElIds.length || state.editingElId);
        const startCanvasX = (e.clientX - rect.left) / scale;
        const startCanvasY = (e.clientY - rect.top) / scale;
        const baseIds = e.shiftKey ? state.selectedElIds.slice() : [];
        let marqueeEl = null;
        let didMarquee = false;
        let lastHits = [];

        const onMarqueeMove = (mv) => {
          const curX = (mv.clientX - rect.left) / scale;
          const curY = (mv.clientY - rect.top) / scale;
          const x1 = Math.min(startCanvasX, curX), y1 = Math.min(startCanvasY, curY);
          const w = Math.abs(curX - startCanvasX), h = Math.abs(curY - startCanvasY);
          if (w < 5 && h < 5) return;
          didMarquee = true;
          if (!marqueeEl) {
            marqueeEl = document.createElement('div');
            marqueeEl.className = 'ppt-marquee-box';
            canvas.appendChild(marqueeEl);
          }
          marqueeEl.style.left = x1 + 'px';
          marqueeEl.style.top = y1 + 'px';
          marqueeEl.style.width = w + 'px';
          marqueeEl.style.height = h + 'px';

          const hits = currentSlide(file).elements
            .filter((item) => !item.hidden && item.x < x1 + w && item.x + item.w > x1 && item.y < y1 + h && item.y + item.h > y1)
            .map((item) => item.id);
          lastHits = Array.from(new Set([...baseIds, ...hits]));
          canvas.querySelectorAll('[data-el-id]').forEach((n) => {
            n.classList.toggle('multi-sel', lastHits.includes(n.dataset.elId));
          });
        };

        const onMarqueeUp = () => {
          document.removeEventListener('pointermove', onMarqueeMove);
          document.removeEventListener('pointerup', onMarqueeUp);
          if (marqueeEl) marqueeEl.remove();
          use(file);
          if (didMarquee) {
            setSelection(lastHits);
            state.editingElId = null;
            A().render();
          } else if (hadSel && !e.shiftKey) {
            clearSelection();
            A().render();
          }
        };
        document.addEventListener('pointermove', onMarqueeMove);
        document.addEventListener('pointerup', onMarqueeUp);
        return;
      }

      const id = elNode.dataset.elId;
      const sl = currentSlide(file);
      const el = sl.elements.find((x) => x.id === id);
      if (!el) return;

      // Shift+Click toggles element in multi-selection
      if (e.shiftKey && !handle) {
        e.preventDefault();
        state.editingElId = null;
        const cur = state.selectedElIds.slice();
        const idx = cur.indexOf(id);
        if (idx >= 0) cur.splice(idx, 1);
        else cur.push(id);
        setSelection(cur);
        A().render();
        return;
      }

      let selectionChanged = false;
      if (!isElSelected(id)) {
        setSelection([id]);
        state.editingElId = null;
        selectionChanged = true;
      } else if (state.editingElId) {
        state.editingElId = null;
        selectionChanged = true;
      }

      if (el.locked) {
        if (selectionChanged) A().render();
        return;
      }

      e.preventDefault(); e.stopPropagation();
      const mode = handle ? handle.dataset.h : 'move';
      const startX = e.clientX, startY = e.clientY;
      const startWithAlt = !!e.altKey && mode === 'move';
      const orig = { x: el.x, y: el.y, w: el.w, h: el.h, rotation: el.rotation || 0 };
      const cx = rect.left + (orig.x + orig.w / 2) * scale;
      const cy = rect.top + (orig.y + orig.h / 2) * scale;

      const movingEls = mode === 'move'
        ? selectedEls(file).filter((item) => !item.locked).map((item) => ({
            el: item,
            node: canvas.querySelector(`[data-el-id="${item.id}"]`),
            origX: item.x,
            origY: item.y
          }))
        : [{ el, node: elNode, origX: el.x, origY: el.y }];
      const movingIdSet = new Set(movingEls.map((m) => m.el.id));
      const others = sl.elements.filter((x) => !movingIdSet.has(x.id) && !x.hidden);

      let moved = false;
      let altClonedOriginals = null;

      const onMove = (ev) => {
        use(file);
        const dx = (ev.clientX - startX) / scale;
        const dy = (ev.clientY - startY) / scale;
        if (Math.abs(dx) > 1.5 || Math.abs(dy) > 1.5) moved = true;
        if (!moved) return;

        // Alt + Drag leaves original copies behind cleanly
        if (startWithAlt && !altClonedOriginals) {
          altClonedOriginals = movingEls.map((m) => {
            const copy = JSON.parse(JSON.stringify(m.el));
            copy.id = S().uid('el');
            copy.x = m.origX;
            copy.y = m.origY;
            return copy;
          });
          altClonedOriginals.forEach((ghost) => {
            canvas.insertAdjacentHTML('beforeend', `<div data-alt-ghost="1" style="pointer-events:none;opacity:0.78;">${renderElementHtml(ghost, false, false, false, false, 0)}</div>`);
          });
        }

        if (mode === 'move') {
          let snapDx = dx, snapDy = dy;
          if (movingEls.length === 1) {
            let nx = orig.x + dx, ny = orig.y + dy;
            if (state.showGrid) { nx = Math.round(nx / 20) * 20; ny = Math.round(ny / 20) * 20; }
            if (ev.altKey && !startWithAlt) {
              drawGuides(canvas, { v: [], h: [], space: [] });
            } else {
              const sn = computeSnap({ w: orig.w, h: orig.h }, nx, ny, others, dims);
              nx = sn.x; ny = sn.y; drawGuides(canvas, sn.guides);
            }
            snapDx = nx - orig.x;
            snapDy = ny - orig.y;
          } else {
            const minOX = Math.min(...movingEls.map((m) => m.origX));
            const minOY = Math.min(...movingEls.map((m) => m.origY));
            const maxOX = Math.max(...movingEls.map((m) => m.origX + m.el.w));
            const maxOY = Math.max(...movingEls.map((m) => m.origY + m.el.h));
            const gw = maxOX - minOX, gh = maxOY - minOY;
            let nx = minOX + dx, ny = minOY + dy;
            if (state.showGrid) { nx = Math.round(nx / 20) * 20; ny = Math.round(ny / 20) * 20; }
            if (ev.altKey && !startWithAlt) {
              drawGuides(canvas, { v: [], h: [], space: [] });
            } else {
              const sn = computeSnap({ w: gw, h: gh }, nx, ny, others, dims);
              nx = sn.x; ny = sn.y; drawGuides(canvas, sn.guides);
            }
            snapDx = nx - minOX;
            snapDy = ny - minOY;
          }

          movingEls.forEach((m) => {
            m.el.x = m.origX + snapDx;
            m.el.y = m.origY + snapDy;
            if (m.node) {
              m.node.style.left = m.el.x + 'px';
              m.node.style.top = m.el.y + 'px';
            }
          });
        } else if (mode === 'rot') {
          let deg = Math.round(Math.atan2(ev.clientY - cy, ev.clientX - cx) * (180 / Math.PI) + 90);
          if (ev.shiftKey) deg = Math.round(deg / 15) * 15;
          el.rotation = deg;
          elNode.style.transform = `rotate(${el.rotation || 0}deg)`;
        } else {
          let { x, y, w, h } = orig;
          if (mode.includes('e')) w = Math.max(30, orig.w + dx);
          if (mode.includes('s')) h = Math.max(16, orig.h + dy);
          if (mode.includes('w')) { const nw = Math.max(30, orig.w - dx); x = orig.x + (orig.w - nw); w = nw; }
          if (mode.includes('n')) { const nh = Math.max(16, orig.h - dy); y = orig.y + (orig.h - nh); h = nh; }

          // Snap dragged edges to slide center & other objects with blue guides
          const rg = { v: [], h: [], space: [] };
          const xsT = [0, dims.w / 2, dims.w];
          const ysT = [0, dims.h / 2, dims.h];
          others.forEach((o) => { xsT.push(o.x, o.x + o.w / 2, o.x + o.w); ysT.push(o.y, o.y + o.h / 2, o.y + o.h); });
          if (mode.includes('e')) {
            const hit = xsT.find((t) => Math.abs((x + w) - t) <= SNAP);
            if (hit != null && hit - x >= 30) { w = hit - x; rg.v.push(hit); }
          } else if (mode.includes('w')) {
            const hit = xsT.find((t) => Math.abs(x - t) <= SNAP);
            if (hit != null && (orig.x + orig.w - hit) >= 30) { w = orig.x + orig.w - hit; x = hit; rg.v.push(hit); }
          }
          if (mode.includes('s')) {
            const hit = ysT.find((t) => Math.abs((y + h) - t) <= SNAP);
            if (hit != null && hit - y >= 16) { h = hit - y; rg.h.push(hit); }
          } else if (mode.includes('n')) {
            const hit = ysT.find((t) => Math.abs(y - t) <= SNAP);
            if (hit != null && (orig.y + orig.h - hit) >= 16) { h = orig.y + orig.h - hit; y = hit; rg.h.push(hit); }
          }
          drawGuides(canvas, rg);

          // Shift + Corner Resize locks aspect ratio
          const isCorner = mode.length === 2;
          if (ev.shiftKey && isCorner && orig.h > 0) {
            const ratio = orig.w / orig.h;
            if (Math.abs(w - orig.w) / Math.max(1, orig.w) >= Math.abs(h - orig.h) / Math.max(1, orig.h)) {
              const nh = Math.max(16, Math.round(w / ratio));
              if (mode.includes('n')) y = orig.y + (orig.h - nh);
              h = nh;
            } else {
              const nw = Math.max(30, Math.round(h * ratio));
              if (mode.includes('w')) x = orig.x + (orig.w - nw);
              w = nw;
            }
          }
          el.x = x; el.y = y; el.w = w; el.h = h;
          elNode.style.left = el.x + 'px'; elNode.style.top = el.y + 'px';
          elNode.style.width = el.w + 'px'; elNode.style.height = el.h + 'px';
        }
      };

      const onUp = () => {
        use(file);
        document.removeEventListener('pointermove', onMove);
        document.removeEventListener('pointerup', onUp);
        drawGuides(canvas, { v: [], h: [], space: [] });
        canvas.querySelectorAll('[data-alt-ghost]').forEach((g) => g.remove());
        if (moved) {
          if (altClonedOriginals && altClonedOriginals.length) {
            sl.elements.unshift(...altClonedOriginals);
          }
          commitChange(file);
          A().render();
        } else if (selectionChanged) {
          A().render();
        }
      };
      document.addEventListener('pointermove', onMove);
      document.addEventListener('pointerup', onUp);
    };

    // Rich PC PowerPoint Right-Click Context Menu
    canvas.oncontextmenu = (e) => {
      e.preventDefault();
      use(file);
      const sl = currentSlide(file);
      const elNode = e.target.closest('[data-el-id]');
      if (elNode) {
        const id = elNode.dataset.elId;
        const el = sl.elements.find((x) => x.id === id);
        if (!el) return;
        if (!isElSelected(id)) {
          setSelection([id]);
          state.editingElId = null;
          A().render();
        }
        A().showContextMenu([
          { label: 'Cắt (Ctrl+X)', icon: 'cut', action: () => cutSelected(file) },
          { label: 'Sao chép (Ctrl+C)', icon: 'copy', action: () => copySelected(file) },
          { label: 'Dán (Ctrl+V)', icon: 'paste', action: () => pasteIntoSlide(file) },
          { label: 'Nhân bản (Ctrl+D)', icon: 'copy', action: () => runAction('dupEl', file) },
          { sep: true },
          { label: 'Sao chép kiểu dáng (Ctrl+Alt+C)', icon: 'brush', action: () => copyStyle(file) },
          { label: 'Dán kiểu dáng (Ctrl+Alt+V)', icon: 'paste', action: () => pasteStyle(file) },
          { sep: true },
          { label: 'Đưa lên trên cùng (Ctrl+])', icon: 'layers', action: () => runAction('front', file) },
          { label: 'Đưa xuống dưới cùng (Ctrl+[)', icon: 'layers', action: () => runAction('back', file) },
          { label: 'Căn giữa ngang Slide', icon: 'alignC', action: () => runAction('centerH', file) },
          { label: 'Căn giữa dọc Slide', icon: 'alignC', action: () => runAction('centerV', file) },
          { label: el.locked ? 'Mở khóa vị trí' : 'Khóa vị trí', icon: el.locked ? 'unlock' : 'lock', action: () => runAction('toggleLock', file) },
          { sep: true },
          { label: 'Xóa đối tượng (Del)', icon: 'trash', danger: true, action: () => runAction('delEl', file) }
        ], e.clientX, e.clientY);
      } else {
        const scale = parseFloat(canvas.dataset.scale || '1') || 1;
        const rect = canvas.getBoundingClientRect();
        const clickX = Math.max(20, Math.min(dims.w - 220, Math.round((e.clientX - rect.left) / scale)));
        const clickY = Math.max(20, Math.min(dims.h - 90, Math.round((e.clientY - rect.top) / scale)));
        A().showContextMenu([
          { label: 'Dán lên Slide (Ctrl+V)', icon: 'paste', action: () => pasteIntoSlide(file) },
          { label: 'Lịch sử bộ nhớ tạm (Ctrl+Shift+H)', icon: 'clipboardHist', action: () => A().openClipboardHistory() },
          { sep: true },
          { label: 'Chèn hộp chữ tại vị trí này', icon: 'textBox', action: () => {
            const t = S().makeEl({ type: 'text', x: clickX, y: clickY, w: 360, h: 88, text: 'Nhấn đúp để nhập chữ...', fontSize: 26, color: '#1F2937' });
            sl.elements.push(t); setSelection([t.id]); commitChange(file); A().render();
          } },
          { label: 'Chèn Hình khối...', icon: 'shape', action: () => runAction('addShape', file) },
          { sep: true },
          { label: 'Thêm Slide mới (Ctrl+M)', icon: 'plus', action: () => runAction('newSlide', file) },
          { label: 'Nhân bản Slide hiện tại', icon: 'copy', action: () => runAction('dupSlide', file) }
        ], e.clientX, e.clientY);
      }
    };

    canvas.ondblclick = (e) => {
      use(file);
      const elNode = e.target.closest('[data-el-id]');
      if (!elNode) return;
      const el = currentSlide(file).elements.find((x) => x.id === elNode.dataset.elId);
      if (!el || el.locked) return;
      if (el.type === 'chart') { promptChartModal(file, el); return; }
      if (el.type === 'text' || el.type === 'shape' || el.type === 'table') {
        setSelection([el.id]); state.editingElId = el.id; A().render();
        setTimeout(() => {
          const root = mountOf(file);
          const target = root.querySelector(`[data-el-text="${el.id}"]`) || root.querySelector(`[data-tbl-cell^="${el.id}:0:0"]`);
          if (target) target.focus();
        }, 30);
      }
    };
  }

  /* ==================== FULLSCREEN SLIDE SHOW (v3.0) ==================== */
  function startSlideShow(file, startIdx = 0) {
    use(file);
    exitOverlays();
    const pd = file.pptData;
    const visibleIndices = pd.slides.map((s, i) => s.hidden ? -1 : i).filter((i) => i >= 0);
    if (!visibleIndices.length) { A().toast('Tất cả slide đang bị ẩn.'); return; }
    let pos = Math.max(0, visibleIndices.indexOf(startIdx));
    const dims = getDims(file);
    inkTool = 'none';
    let curtainMode = ''; // '' | 'black' | 'white'
    let autoPlayOn = false;

    const ov = document.createElement('div');
    ov.className = 'slideshow-overlay'; ov.id = 'slideshow-overlay';
    ov.innerHTML = `
      <div id="ss-stage" style="position:relative;overflow:hidden;"></div>
      <canvas class="slideshow-ink-canvas" id="ss-ink"></canvas>
      <div class="slideshow-curtain" id="ss-curtain"></div>
      <div class="laser-dot" id="ss-laser" style="display:none;"></div>
      <div class="slideshow-controls">
        <button id="ss-prev" title="Trước">◀</button>
        <span id="ss-counter" style="font-size:12px;padding:0 5px;">1/${visibleIndices.length}</span>
        <button id="ss-next" title="Tiếp">▶</button>
        <span style="opacity:.35;">|</span>
        <button id="ss-btn-laser" title="Bút Laser đỏ">${window.icon('laser', 16)}</button>
        <button id="ss-btn-pen" title="Bút vẽ đỏ">${window.icon('pen', 15)}</button>
        <button id="ss-btn-hilite" title="Bút dạ quang vàng">${window.icon('hilite', 15)}</button>
        <button id="ss-btn-clear" title="Xóa nét vẽ">${window.icon('eraser', 15)}</button>
        <span style="opacity:.35;">|</span>
        <button id="ss-btn-black" title="Màn hình đen (B)" style="font-weight:700;">B</button>
        <button id="ss-btn-auto" title="Tự động chuyển 5 giây">${window.icon('timer', 15)}</button>
        <button id="ss-btn-exit" title="Thoát (ESC)">${window.icon('close', 15)}</button>
      </div>`;
    document.body.appendChild(ov);
    showOverlayEl = ov;

    const ink = ov.querySelector('#ss-ink');
    const laser = ov.querySelector('#ss-laser');
    const stage = ov.querySelector('#ss-stage');
    const curtain = ov.querySelector('#ss-curtain');
    const counter = ov.querySelector('#ss-counter');

    const getShowSize = () => ({
      vw: ov.clientWidth || window.innerWidth,
      vh: ov.clientHeight || window.innerHeight
    });

    const syncShowSize = () => {
      const { vw, vh } = getShowSize();
      const dpr = Math.max(1, Math.min(window.devicePixelRatio || 1, 2.5));
      ink.width = Math.round(vw * dpr);
      ink.height = Math.round(vh * dpr);
      ink.style.width = vw + 'px';
      ink.style.height = vh + 'px';
      const ctx = ink.getContext('2d');
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      const scale = Math.min(vw / dims.w, vh / dims.h);
      stage.style.width = Math.round(dims.w * scale) + 'px';
      stage.style.height = Math.round(dims.h * scale) + 'px';
      const cv = stage.querySelector('.ppt-slide-canvas');
      if (cv) cv.style.transform = `scale(${scale})`;
      return scale;
    };
    syncShowSize();
    ov._resizeHandler = syncShowSize;
    window.addEventListener('resize', ov._resizeHandler);

    let activeInkId = null, ssStroke = null, ssCommitted = [], swipeX = null;

    const drawSlide = () => {
      const sl = pd.slides[visibleIndices[pos]];
      const { vw, vh } = getShowSize();
      const scale = Math.min(vw / dims.w, vh / dims.h);
      stage.style.width = Math.round(dims.w * scale) + 'px';
      stage.style.height = Math.round(dims.h * scale) + 'px';
      const cls = sl.transition && sl.transition !== 'none' ? `tr-${sl.transition}` : '';
      stage.innerHTML = `<div class="ss-transition-wrap ${cls}" style="width:100%;height:100%;--tr-dur:${sl.duration || 500}ms;">
        <div class="ppt-slide-canvas" style="width:${dims.w}px;height:${dims.h}px;background:${slideBgStyle(sl)};transform:scale(${scale});">
          ${renderSlideInner(sl, true)}
        </div>
      </div>`;
      counter.textContent = `${pos + 1} / ${visibleIndices.length}`;
      ssCommitted = [];
      ssStroke = null;
      const ictx = ink.getContext('2d');
      ictx.save();
      ictx.setTransform(1, 0, 0, 1, 0, 0);
      ictx.clearRect(0, 0, ink.width, ink.height);
      ictx.restore();
    };
    drawSlide();

    const go = (d, loop = false) => {
      let next = pos + d;
      if (next < 0) return;
      if (next >= visibleIndices.length) {
        if (loop) next = 0; else { exitOverlays(); return; }
      }
      pos = next; drawSlide();
    };

    const setTool = (t) => {
      inkTool = inkTool === t ? 'none' : t;
      ov.querySelector('#ss-btn-laser').classList.toggle('active', inkTool === 'laser');
      ov.querySelector('#ss-btn-pen').classList.toggle('active', inkTool === 'pen');
      ov.querySelector('#ss-btn-hilite').classList.toggle('active', inkTool === 'hilite');
      ink.classList.toggle('drawing', inkTool === 'pen' || inkTool === 'hilite');
      laser.style.display = 'none';
    };

    const toggleCurtain = (col) => {
      curtainMode = curtainMode === col ? '' : col;
      curtain.style.display = curtainMode ? 'block' : 'none';
      curtain.style.background = curtainMode === 'white' ? '#FFFFFF' : '#000000';
      ov.querySelector('#ss-btn-black').classList.toggle('active', !!curtainMode);
    };

    const clearSsInk = () => {
      const ictx = ink.getContext('2d');
      ictx.save();
      ictx.setTransform(1, 0, 0, 1, 0, 0);
      ictx.clearRect(0, 0, ink.width, ink.height);
      ictx.restore();
    };

    ov.querySelector('#ss-prev').onclick = (e) => { e.stopPropagation(); go(-1); };
    ov.querySelector('#ss-next').onclick = (e) => { e.stopPropagation(); go(1); };
    ov.querySelector('#ss-btn-laser').onclick = (e) => { e.stopPropagation(); setTool('laser'); };
    ov.querySelector('#ss-btn-pen').onclick = (e) => { e.stopPropagation(); setTool('pen'); };
    ov.querySelector('#ss-btn-hilite').onclick = (e) => { e.stopPropagation(); setTool('hilite'); };
    ov.querySelector('#ss-btn-clear').onclick = (e) => { e.stopPropagation(); clearSsInk(); };
    ov.querySelector('#ss-btn-black').onclick = (e) => { e.stopPropagation(); toggleCurtain('black'); };
    ov.querySelector('#ss-btn-auto').onclick = (e) => {
      e.stopPropagation();
      autoPlayOn = !autoPlayOn;
      ov.querySelector('#ss-btn-auto').classList.toggle('active', autoPlayOn);
      clearInterval(autoPlayTimer);
      if (autoPlayOn) autoPlayTimer = setInterval(() => go(1, true), 5000);
    };
    ov.querySelector('#ss-btn-exit').onclick = (e) => { e.stopPropagation(); exitOverlays(); };

    ink.style.touchAction = 'none';
    ink.style.userSelect = 'none';
    ink.style.webkitUserSelect = 'none';
    const ssCtx = ink.getContext('2d');
    const repaintSsInk = () => {
      const dpr = Math.max(1, Math.min(window.devicePixelRatio || 1, 2.5));
      ssCtx.setTransform(1, 0, 0, 1, 0, 0);
      ssCtx.clearRect(0, 0, ink.width, ink.height);
      ssCtx.setTransform(dpr, 0, 0, dpr, 0, 0);
      if (Ink() && Ink().drawSingleStroke) {
        ssCommitted.forEach((s) => Ink().drawSingleStroke(ssCtx, s));
        if (ssStroke) Ink().drawSingleStroke(ssCtx, ssStroke);
      }
    };
    ov.querySelector('#ss-btn-clear').onclick = (e) => { e.stopPropagation(); ssCommitted = []; ssStroke = null; clearSsInk(); };
    ov.querySelector('#ss-prev').onclick = (e) => { e.stopPropagation(); ssCommitted = []; ssStroke = null; go(-1); };
    ov.querySelector('#ss-next').onclick = (e) => { e.stopPropagation(); ssCommitted = []; ssStroke = null; go(1); };
    const isInkDrawAllowed = (e) => (inkTool === 'pen' || inkTool === 'hilite') && (e.pointerType === 'pen' || e.pointerType === 'mouse');

    ink.addEventListener('pointerdown', (e) => {
      if (!isInkDrawAllowed(e)) {
        if (e.pointerType === 'touch') swipeX = e.clientX;
        return;
      }
      e.preventDefault();
      e.stopPropagation();
      try { e.currentTarget.setPointerCapture(e.pointerId); } catch (_) {}
      activeInkId = e.pointerId;
      const p = (e.pressure && e.pressure > 0) ? e.pressure : 0.5;
      ssStroke = {
        tool: inkTool === 'hilite' ? 'highlighter' : 'pen',
        color: inkTool === 'hilite' ? '#FACC15' : '#EF4444',
        width: inkTool === 'hilite' ? 6 : 4,
        points: [[e.clientX, e.clientY, p]]
      };
      repaintSsInk();
    }, { passive: false });
    ink.addEventListener('pointermove', (e) => {
      if (activeInkId === null || e.pointerId !== activeInkId || !ssStroke) return;
      e.preventDefault();
      e.stopPropagation();
      const evs = (typeof e.getCoalescedEvents === 'function' && e.getCoalescedEvents().length) ? e.getCoalescedEvents() : [e];
      let added = false;
      evs.forEach((ev) => {
        const pts = ssStroke.points;
        const prev = pts[pts.length - 1];
        const p = (ev.pressure && ev.pressure > 0) ? ev.pressure : prev[2];
        if (Math.hypot(ev.clientX - prev[0], ev.clientY - prev[1]) >= 0.4) {
          pts.push([ev.clientX, ev.clientY, p]);
          added = true;
        }
      });
      if (added) repaintSsInk();
    }, { passive: false });
    const endSsInk = (e) => {
      if (activeInkId !== null && (!e || e.pointerId === activeInkId)) {
        try { if (e && e.currentTarget && e.currentTarget.releasePointerCapture) e.currentTarget.releasePointerCapture(e.pointerId); } catch (_) {}
        if (ssStroke) { ssCommitted.push(ssStroke); ssStroke = null; repaintSsInk(); }
        activeInkId = null;
        return;
      }
      if (e && e.pointerType === 'touch' && swipeX != null) {
        const diff = e.clientX - swipeX; swipeX = null;
        if (Math.abs(diff) > 55) { ssCommitted = []; go(diff < 0 ? 1 : -1); }
      }
    };
    ink.addEventListener('pointerup', endSsInk);
    ink.addEventListener('pointercancel', endSsInk);
    ink.addEventListener('lostpointercapture', endSsInk);

    ov.onpointerdown = (e) => {
      if (e.target.closest('.slideshow-controls')) return;
      if (e.target === ink) return;
      if (inkTool === 'laser') {
        laser.style.display = 'block'; laser.style.left = e.clientX + 'px'; laser.style.top = e.clientY + 'px';
      } else if (!isInkDrawAllowed(e)) {
        swipeX = e.clientX;
      }
    };
    ov.onpointermove = (e) => {
      if (inkTool === 'laser') {
        laser.style.display = 'block'; laser.style.left = e.clientX + 'px'; laser.style.top = e.clientY + 'px';
      }
    };
    ov.onpointerup = (e) => {
      if (e.target === ink) return;
      if (inkTool === 'laser') { laser.style.display = 'none'; return; }
      if (e.target.closest('.slideshow-controls')) return;
      if (swipeX != null) {
        const diff = e.clientX - swipeX; swipeX = null;
        if (Math.abs(diff) > 55) go(diff < 0 ? 1 : -1); else go(1);
      }
    };
    ov.onpointercancel = () => { activeInkId = null; ssStroke = null; swipeX = null; };
    ov._keyHandler = (e) => {
      if (e.key === 'ArrowRight' || e.key === ' ' || e.key === 'PageDown') go(1);
      else if (e.key === 'ArrowLeft' || e.key === 'PageUp') go(-1);
      else if (e.key.toLowerCase() === 'b') toggleCurtain('black');
      else if (e.key.toLowerCase() === 'w') toggleCurtain('white');
      else if (e.key.toLowerCase() === 'l') setTool('laser');
      else if (e.key.toLowerCase() === 'p') setTool('pen');
      else if (e.key.toLowerCase() === 'h') setTool('hilite');
      else if (e.key.toLowerCase() === 'e') ink.getContext('2d').clearRect(0, 0, ink.width, ink.height);
      else if (e.key === 'Home') { pos = 0; drawSlide(); }
      else if (e.key === 'End') { pos = visibleIndices.length - 1; drawSlide(); }
      else if (e.key === 'Escape') exitOverlays();
    };
    document.addEventListener('keydown', ov._keyHandler);
  }

  function startPresenterView(file, fromIdx) {
    use(file);
    exitOverlays();
    const st = state;
    const pd = file.pptData;
    const dims = getDims(file);
    let idx = fromIdx != null ? fromIdx : st.slideIdx;
    let notesSize = 17;
    st.presenterTimerSec = 0; st.presenterRunning = true;
    const fmtTime = (n) => `${String(Math.floor(n / 60)).padStart(2, '0')}:${String(n % 60).padStart(2, '0')}`;
    const clock = () => new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' });
    const ov = document.createElement('div');
    ov.className = 'presenter-overlay'; ov.id = 'presenter-overlay';
    document.body.appendChild(ov); presenterOverlayEl = ov;

    const go = (d) => { const n = idx + d; if (n >= 0 && n < pd.slides.length) { idx = n; renderP(); } };
    const renderP = () => {
      const cur = pd.slides[idx], next = pd.slides[idx + 1];
      ov.innerHTML = `
        <div class="presenter-top">
          <div><strong>Chế độ Diễn giả</strong> — ${S().escHtml(file.title)} (Slide ${idx + 1}/${pd.slides.length})</div>
          <div style="display:flex;align-items:center;gap:10px;">
            <span id="pv-clock" style="font-size:13px;color:#9CA3AF;">${clock()}</span>
            <span class="presenter-timer" id="pv-timer">${fmtTime(st.presenterTimerSec)}</span>
            <button class="btn btn-sm" id="pv-toggle-tm">${st.presenterRunning ? 'Tạm dừng' : 'Tiếp tục'}</button>
            <button class="btn btn-sm" id="pv-reset-tm">Đặt lại</button>
            <button class="btn btn-sm btn-primary" id="pv-exit">Kết thúc</button>
          </div>
        </div>
        <div class="presenter-body">
          <div class="presenter-left">
            <div style="font-size:12px;color:#9CA3AF;">Slide hiện tại</div>
            <div style="flex:1;display:flex;align-items:center;justify-content:center;background:#030712;border-radius:10px;padding:10px;overflow:hidden;">${renderMiniSlide(cur, dims, Math.min(540, Math.max(260, window.innerWidth * 0.5)))}</div>
            <div class="presenter-nav">
              <button class="btn btn-sm" id="pv-prev" ${idx <= 0 ? 'disabled' : ''}>◀ Slide trước</button>
              <button class="btn btn-sm btn-primary" id="pv-next" ${idx >= pd.slides.length - 1 ? 'disabled' : ''}>Slide tiếp ▶</button>
              <button class="btn btn-sm" id="pv-full" style="margin-left:auto;">Chiếu toàn màn hình</button>
            </div>
          </div>
          <div class="presenter-right">
            <div style="font-size:12px;color:#9CA3AF;">Slide tiếp theo</div>
            <div style="background:#030712;border-radius:10px;padding:10px;display:flex;justify-content:center;">${next ? renderMiniSlide(next, dims, 240) : '<div style="padding:36px;color:#6B7280;font-size:13px;">Hết bài thuyết trình</div>'}</div>
            <div style="display:flex;align-items:center;gap:6px;font-size:12px;color:#9CA3AF;margin-top:4px;">Ghi chú diễn giả
              <button class="btn btn-sm" id="pv-fs-minus" style="margin-left:auto;">A−</button><button class="btn btn-sm" id="pv-fs-plus">A+</button></div>
            <div class="presenter-notes-card" id="pv-notes" style="font-size:${notesSize}px;">${S().escHtml(cur.notes || 'Chưa có ghi chú cho slide này.')}</div>
          </div>
        </div>`;
      ov.querySelector('#pv-exit').onclick = exitOverlays;
      ov.querySelector('#pv-prev').onclick = () => go(-1);
      ov.querySelector('#pv-next').onclick = () => go(1);
      ov.querySelector('#pv-full').onclick = () => startSlideShow(file, idx);
      ov.querySelector('#pv-toggle-tm').onclick = () => { st.presenterRunning = !st.presenterRunning; renderP(); };
      ov.querySelector('#pv-reset-tm').onclick = () => { st.presenterTimerSec = 0; renderP(); };
      ov.querySelector('#pv-fs-minus').onclick = () => { notesSize = Math.max(11, notesSize - 2); ov.querySelector('#pv-notes').style.fontSize = notesSize + 'px'; };
      ov.querySelector('#pv-fs-plus').onclick = () => { notesSize = Math.min(40, notesSize + 2); ov.querySelector('#pv-notes').style.fontSize = notesSize + 'px'; };
    };
    renderP();
    ov._keyHandler = (e) => {
      if (e.key === 'ArrowRight' || e.key === ' ' || e.key === 'PageDown') { e.preventDefault(); go(1); }
      else if (e.key === 'ArrowLeft' || e.key === 'PageUp') { e.preventDefault(); go(-1); }
      else if (e.key === 'Escape') exitOverlays();
      else if (e.key === 'F5') { e.preventDefault(); startSlideShow(file, idx); }
    };
    document.addEventListener('keydown', ov._keyHandler);
    st.presenterInterval = setInterval(() => {
      if (st.presenterRunning) st.presenterTimerSec++;
      const t = ov.querySelector('#pv-timer'); if (t) t.textContent = fmtTime(st.presenterTimerSec);
      const c = ov.querySelector('#pv-clock'); if (c) c.textContent = clock();
    }, 1000);
  }

  /* ==================== GEMINI AI: TẠO DÀN Ý SLIDE (v4.0) ==================== */
  function buildSlidesFromOutline(file, outline) {
    const theme = S().PPT_THEMES.find((t) => t.id === file.pptData.themeId) || S().PPT_THEMES[0];
    const dims = getDims(file);
    const bulletText = (arr) => arr.map((b) => '• ' + b).join('\n\n');
    return outline.slides.map((o) => {
      const els = [];
      if (o.layout === 'title') {
        els.push(
          S().makeEl({ type: 'shape', shape: 'rect', x: 0, y: 0, w: 18, h: dims.h, fill: theme.primary }),
          S().makeEl({ type: 'text', x: 76, y: 165, w: 800, h: 120, text: o.title, fontSize: 46, bold: true, color: theme.titleColor, anim: 'fadeIn' }),
          S().makeEl({ type: 'text', x: 76, y: 300, w: 700, h: 70, text: o.subtitle || (o.bullets || []).join(' • '), fontSize: 22, color: theme.textColor, anim: 'flyUp' })
        );
      } else if (o.layout === 'twoCol') {
        els.push(
          S().makeEl({ type: 'text', x: 60, y: 36, w: 840, h: 56, text: o.title, fontSize: 32, bold: true, color: theme.titleColor }),
          S().makeEl({ type: 'shape', shape: 'roundRect', x: 60, y: 118, w: 400, h: 350, fill: '#F8FAFC', stroke: '#CBD5E1', strokeWidth: 2, radius: 10 }),
          S().makeEl({ type: 'text', x: 78, y: 138, w: 364, h: 310, text: bulletText(o.bullets), fontSize: 19, color: '#334155' }),
          S().makeEl({ type: 'shape', shape: 'roundRect', x: 500, y: 118, w: 400, h: 350, fill: '#F8FAFC', stroke: '#CBD5E1', strokeWidth: 2, radius: 10 }),
          S().makeEl({ type: 'text', x: 518, y: 138, w: 364, h: 310, text: bulletText(o.rightColumn), fontSize: 19, color: '#334155' })
        );
      } else {
        els.push(
          S().makeEl({ type: 'shape', shape: 'rect', x: 0, y: 0, w: 960, h: 10, fill: theme.primary }),
          S().makeEl({ type: 'text', x: 60, y: 38, w: 840, h: 56, text: o.title, fontSize: 34, bold: true, color: theme.titleColor }),
          S().makeEl({ type: 'text', x: 60, y: 120, w: 840, h: 350, text: bulletText(o.bullets), fontSize: 23, color: theme.textColor })
        );
      }
      return S().makeSlide({ bg: theme.bg, bgGrad: o.layout === 'title' ? theme.bgGrad : '', elements: els, notes: o.speakerNotes || '' });
    });
  }

  function promptAiOutline(file) {
    use(file);
    const docs = (A().getAvailableDocsForAi && A().getAvailableDocsForAi()) || [];
    let pendingReqId = null, busy = false;
    A().showModal({
      title: 'AI Tạo dàn ý Slide (Gemini)', wide: true, hideConfirm: true, cancelText: 'Đóng',
      body: `
        <div class="form-row"><label>Chủ đề thuyết trình</label><textarea id="ao-topic" rows="3" placeholder="Ví dụ: Kế hoạch marketing quý 4 cho sản phẩm mới..."></textarea></div>
        <div class="form-row"><label>Hoặc lấy nội dung từ tài liệu Docs</label>
          <select id="ao-doc"><option value="">— Không dùng tài liệu —</option>${docs.map((d) => `<option value="${d.id}">${S().escHtml(d.title)}${d.isOpen ? ' (đang mở)' : ''}</option>`).join('')}</select></div>
        <div class="form-row"><label>Số slide: <b id="ao-cnt-lbl">6</b></label><input type="range" id="ao-cnt" min="3" max="12" value="6"></div>
        <div id="ao-status"></div>
        <div style="display:flex;gap:8px;margin-top:10px;">
          <button class="btn btn-primary" id="ao-go">${window.icon('ai', 15)} Tạo dàn ý</button>
          <button class="btn" id="ao-cancel" style="display:none;">Hủy yêu cầu</button>
        </div>`,
      onOpen: (box, close) => {
        const $ = (q) => box.querySelector(q);
        const status = (cls, html) => { $('#ao-status').innerHTML = html ? `<div class="ai-status-banner ${cls}">${html}</div>` : ''; };
        $('#ao-cnt').oninput = () => { $('#ao-cnt-lbl').textContent = $('#ao-cnt').value; };
        $('#ao-cancel').onclick = () => { if (pendingReqId) AI().cancelRequest(pendingReqId); };
        const run = async () => {
          if (busy) return;
          use(file);
          const topic = $('#ao-topic').value.trim();
          const docId = $('#ao-doc').value;
          const doc = docs.find((d) => d.id === docId);
          if (!topic && !doc) { status('warn', 'Hãy nhập chủ đề hoặc chọn một tài liệu Docs.'); return; }
          if (!AI().isConfigured()) {
            status('warn', 'Chưa có API Key Gemini. <button class="btn btn-sm" id="ao-open-set">Mở Cài đặt AI</button>');
            const b = $('#ao-open-set'); if (b) b.onclick = () => { close(); A().openAiSettingsModal(); };
            return;
          }
          busy = true; $('#ao-go').disabled = true; $('#ao-cancel').style.display = '';
          status('loading', '<span class="ai-spinner"></span> Gemini đang soạn dàn ý...');
          try {
            const outline = await AI().generateSlidesOutline({
              topic, sourceDocTitle: doc && doc.title, sourceDocText: doc && doc.plainText,
              slideCount: Number($('#ao-cnt').value), onCancelReady: (id) => { pendingReqId = id; }
            });
            use(file);
            const newSlides = buildSlidesFromOutline(file, outline);
            file.pptData.slides.splice(state.slideIdx + 1, 0, ...newSlides);
            state.slideIdx = state.slideIdx + 1; clearSelection();
            commitChange(file); close(); A().render();
            A().toast(`Đã tạo ${newSlides.length} slide kèm ghi chú diễn giả.`);
          } catch (err) {
            busy = false; $('#ao-go').disabled = false; $('#ao-cancel').style.display = 'none';
            if (err && err.code === 'ABORTED') { status('warn', 'Đã hủy yêu cầu.'); return; }
            const is429 = err && err.code === 'RATE_LIMIT_429';
            const isKey = err && err.code === 'INVALID_KEY';
            status(is429 ? 'warn' : 'err',
              `<div style="flex:1;">${S().escHtml((err && err.userMessage) || 'Lỗi kết nối AI')}</div>` +
              `<div style="display:flex;gap:6px;">` +
              `${isKey ? '<button type="button" class="btn btn-sm" id="ao-fix-key">Đổi Key</button>' : ''}` +
              `<button type="button" class="btn btn-sm btn-primary" id="ao-retry">Thử lại</button>` +
              `</div>`);
            const fk = $('#ao-fix-key'); if (fk) fk.onclick = () => { close(); A().openAiSettingsModal(); };
            const rb = $('#ao-retry'); if (rb) rb.onclick = run;
          } finally {
            pendingReqId = null;
          }
        };
        $('#ao-go').onclick = run;
      }
    });
  }

  function exitOverlays() {
    clearInterval(autoPlayTimer); autoPlayTimer = null;
    if (showOverlayEl) {
      if (showOverlayEl._keyHandler) document.removeEventListener('keydown', showOverlayEl._keyHandler);
      if (showOverlayEl._resizeHandler) window.removeEventListener('resize', showOverlayEl._resizeHandler);
      showOverlayEl.remove(); showOverlayEl = null;
    }
    if (presenterOverlayEl) { if (presenterOverlayEl._keyHandler) document.removeEventListener('keydown', presenterOverlayEl._keyHandler); presenterOverlayEl.remove(); presenterOverlayEl = null; }
    Object.values(states).forEach((st) => { if (st.presenterInterval) { clearInterval(st.presenterInterval); st.presenterInterval = null; } });
  }

  function runAction(act, file, mountEl) {
    use(file, mountEl);
    const pd = file.pptData, sl = currentSlide(file), el = selectedEl(file), selList = selectedEls(file), dims = getDims(file);
    switch (act) {
      case 'copyEl': copySelected(file); break;
      case 'cutEl': cutSelected(file); break;
      case 'pasteEl': pasteIntoSlide(file, mountEl); break;
      case 'copyStyle': copyStyle(file); break;
      case 'pasteStyle': pasteStyle(file); break;
      case 'newSlide': promptNewSlideLayout(file); break;
      case 'dupSlide': { const c = JSON.parse(JSON.stringify(sl)); c.id = S().uid('sl'); c.elements.forEach((x) => { x.id = S().uid('el'); }); pd.slides.splice(state.slideIdx + 1, 0, c); state.slideIdx++; clearSelection(); commitChange(file); A().render(); break; }
      case 'delSlide': if (pd.slides.length <= 1) { A().toast('Phải giữ ít nhất 1 slide.'); break; } pd.slides.splice(state.slideIdx, 1); state.slideIdx = Math.max(0, state.slideIdx - 1); state.smartLayoutBanner = null; clearSelection(); commitChange(file); A().render(); break;
      case 'moveSlideUp': if (state.slideIdx > 0) { const [m] = pd.slides.splice(state.slideIdx, 1); pd.slides.splice(state.slideIdx - 1, 0, m); state.slideIdx--; commitChange(file); A().render(); } break;
      case 'moveSlideDown': if (state.slideIdx < pd.slides.length - 1) { const [m] = pd.slides.splice(state.slideIdx, 1); pd.slides.splice(state.slideIdx + 1, 0, m); state.slideIdx++; commitChange(file); A().render(); } break;
      case 'addText': { const t = S().makeEl({ type: 'text', x: 260, y: 210, w: 440, h: 100, text: 'Nhấn đúp để nhập chữ...', fontSize: 28, color: '#1F2937' }); sl.elements.push(t); setSelection([t.id]); commitChange(file); A().render(); break; }
      case 'addShape': promptShapePicker(file); break;
      case 'addSmartArt': promptSmartArt(file); break;
      case 'addImage': S().pickImage((uri) => { insertElementSmart(file, { type: 'image', w: 400, h: 260, src: uri }, { label: 'Hình ảnh', keepAspect: true }); }); break;
      case 'drawPad': T().openDrawingPad((png) => { insertElementSmart(file, { type: 'image', w: 400, h: 190, src: png }, { label: 'Hình vẽ tay', keepAspect: true }); }); break;
      case 'addQr': T().openQrModal((uri) => { insertElementSmart(file, { type: 'image', w: 180, h: 180, src: uri }, { label: 'Mã QR', keepSquare: true }); }); break;
      case 'addTable': insertElementSmart(file, { type: 'table', w: 580, h: 220, table: { rows: [['Hạng mục', 'Quý I', 'Quý II', 'Ghi chú'], ['Mục tiêu', '100', '120', 'Đúng tiến độ'], ['Thực hiện', '108', '132', 'Vượt kế hoạch']], headerBg: '#D97706', headerColor: '#FFFFFF' } }, { label: 'Bảng biểu' }); break;
      case 'addChart': promptChartModal(file, null); break;
      case 'addSlideNum': { const num = S().makeEl({ type: 'text', x: dims.w - 110, y: dims.h - 46, w: 90, h: 32, text: `${state.slideIdx + 1} / ${pd.slides.length}`, fontSize: 14, color: '#64748B', align: 'right' }); sl.elements.push(num); setSelection([num.id]); commitChange(file); A().render(); break; }
      case 'dupEl': {
        if (selList.length) {
          insertPastedSlideElements(selList, file, 24);
        }
        break;
      }
      case 'delEl': {
        if (selList.length) {
          const delIds = new Set(selList.filter((x) => !x.locked).map((x) => x.id));
          if (!delIds.size) { A().toast('Đối tượng đang bị khóa.'); break; }
          sl.elements = sl.elements.filter((x) => !delIds.has(x.id));
          if (state.smartLayoutBanner && delIds.has(state.smartLayoutBanner.elId)) state.smartLayoutBanner = null;
          clearSelection(); commitChange(file); A().render();
        }
        break;
      }
      case 'toggleLock': if (el) { el.locked = !el.locked; commitChange(file); A().render(); } break;
      case 'flipX': if (el) { el.flipX = !el.flipX; commitChange(file); A().render(); } break;
      case 'flipY': if (el) { el.flipY = !el.flipY; commitChange(file); A().render(); } break;
      case 'trModal': promptTransitionPicker(file); break;
      case 'front': {
        if (selList.length) {
          const idSet = new Set(selList.map((x) => x.id));
          const moved = sl.elements.filter((x) => idSet.has(x.id));
          sl.elements = [...sl.elements.filter((x) => !idSet.has(x.id)), ...moved];
          commitChange(file); A().render();
        }
        break;
      }
      case 'back': {
        if (selList.length) {
          const idSet = new Set(selList.map((x) => x.id));
          const moved = sl.elements.filter((x) => idSet.has(x.id));
          sl.elements = [...moved, ...sl.elements.filter((x) => !idSet.has(x.id))];
          commitChange(file); A().render();
        }
        break;
      }
      case 'centerH': {
        const unlocked = selList.filter((x) => !x.locked);
        if (unlocked.length === 1) {
          unlocked[0].x = (dims.w - unlocked[0].w) / 2;
          commitChange(file); A().render();
        } else if (unlocked.length > 1) {
          const minX = Math.min(...unlocked.map((u) => u.x));
          const maxX = Math.max(...unlocked.map((u) => u.x + u.w));
          const shift = (dims.w - (maxX - minX)) / 2 - minX;
          unlocked.forEach((u) => { u.x += shift; });
          commitChange(file); A().render();
        }
        break;
      }
      case 'centerV': {
        const unlocked = selList.filter((x) => !x.locked);
        if (unlocked.length === 1) {
          unlocked[0].y = (dims.h - unlocked[0].h) / 2;
          commitChange(file); A().render();
        } else if (unlocked.length > 1) {
          const minY = Math.min(...unlocked.map((u) => u.y));
          const maxY = Math.max(...unlocked.map((u) => u.y + u.h));
          const shift = (dims.h - (maxY - minY)) / 2 - minY;
          unlocked.forEach((u) => { u.y += shift; });
          commitChange(file); A().render();
        }
        break;
      }
      case 'setBgImage': S().pickImage((uri) => { sl.bgImage = uri; commitChange(file); A().render(); }); break;
      case 'clearBgImage': sl.bgImage = ''; commitChange(file); A().render(); break;
      case 'applyBgAll': pd.slides.forEach((s) => { s.bg = sl.bg; s.bgGrad = sl.bgGrad; s.bgImage = sl.bgImage; }); commitChange(file); A().toast('Đã áp dụng nền cho toàn bộ slide.'); break;
      case 'toggleGrid': state.showGrid = !state.showGrid; A().render(); break;
      case 'trAll': pd.slides.forEach((s) => { s.transition = sl.transition; s.duration = sl.duration; }); commitChange(file); A().toast('Đã áp dụng chuyển tiếp cho tất cả slide.'); break;
      case 'previewTr': {
        const root = mountOf(file);
        const host = root.querySelector('.ppt-slide-host');
        const cv = root.querySelector('.ppt-slide-canvas');
        const trClasses = TRANSITIONS.filter((t) => t.key !== 'none').map((t) => `tr-${t.key}`);
        if (cv) cv.classList.remove(...trClasses);
        if (host && sl.transition && sl.transition !== 'none') {
          host.classList.remove(...trClasses);
          host.style.setProperty('--tr-dur', (sl.duration || 500) + 'ms');
          void host.offsetWidth;
          const cls = `tr-${sl.transition}`;
          host.classList.add(cls);
          host.addEventListener('animationend', () => host.classList.remove(cls), { once: true });
        }
        break;
      }
      case 'previewAnims': {
        const cv = mountOf(file).querySelector('.ppt-slide-canvas');
        if (cv) {
          cv.innerHTML = renderSlideInner(sl, true);
          setTimeout(() => A().render(), 1800);
        }
        break;
      }
      case 'playAll': startSlideShow(file, 0); break;
      case 'playCur': startSlideShow(file, state.slideIdx); break;
      case 'presenter': startPresenterView(file); break;
      case 'toggleInsp': state.showInspector = !state.showInspector; A().render(); break;
      case 'toggleSorter': state.sorterMode = !state.sorterMode; A().render(); break;
      case 'toggleHide': sl.hidden = !sl.hidden; commitChange(file); A().render(); break;
      case 'focusMode': A().toggleFocusMode(); break;
      case 'aiOutline': promptAiOutline(file); break;
      case 'inkToggle': if (Ink()) { Ink().toolConfig.enabled = !Ink().toolConfig.enabled; A().render(); } break;
      case 'versions': A().openVersionHistory(file.id); break;
      case 'exportPdf': A().printDocById(file.id); break;
      case 'exportPptx': window.OfficeExport.exportAs(file, 'pptx'); break;
      case 'exportMore': window.OfficeExport.openExportDialog(file); break;
      case 'exportHtml': A().exportDocNative(file.id, 'html'); break;
    }
  }

  function bindEvents(container, file, dims) {
    const st = use(file);
    const fileBtn = container.querySelector('#ribbon-open-file');
    if (fileBtn) fileBtn.onclick = () => A().openBackstage();
    container.querySelectorAll('[data-p-tab]').forEach((t) => { t.onclick = () => { use(file); st.activeTab = t.dataset.pTab; st.ribbonCollapsed = false; A().render(); }; });
    const rTog = container.querySelector('#p-ribbon-toggle');
    if (rTog) rTog.onclick = () => { use(file); st.ribbonCollapsed = !st.ribbonCollapsed; A().render(); };
    container.querySelectorAll('[data-p-act]').forEach((b) => { b.onclick = () => { use(file); runAction(b.dataset.pAct, file); }; });
    container.querySelectorAll('[data-slb-act]').forEach((b) => {
      b.onclick = () => {
        use(file);
        const act = b.dataset.slbAct;
        const banner = st.smartLayoutBanner;
        if (act === 'twoCol' && banner) applyTwoColumnReflow(file, banner.elId);
        else if (act === 'newSlide' && banner) moveElementToNewSlide(file, banner.elId);
        else { st.smartLayoutBanner = null; A().render(); }
      };
    });

    const sel = selectedEl(file);
    container.querySelectorAll('[data-p-fmt]').forEach((b) => { b.onclick = () => { use(file); if (sel) { sel[b.dataset.pFmt] = !sel[b.dataset.pFmt]; commitChange(file); A().render(); } }; });
    container.querySelectorAll('[data-p-align]').forEach((b) => { b.onclick = () => { use(file); if (sel) { sel.align = b.dataset.pAlign; commitChange(file); A().render(); } }; });
    const fsSel = container.querySelector('#p-font-size');
    if (fsSel) fsSel.onchange = () => { use(file); if (sel) { sel.fontSize = Number(fsSel.value); commitChange(file); A().render(); } };
    const openSlideFontPicker = (anchor) => {
      if (!F() || !sel) return;
      F().openPicker({
        anchorEl: anchor,
        currentFont: sel.fontFamily || 'Be Vietnam Pro',
        onSelect: (entry) => { use(file); sel.fontFamily = entry.name; commitChange(file); A().render(); }
      });
    };
    const pFontBtn = container.querySelector('#p-font-btn');
    if (pFontBtn) pFontBtn.onclick = () => openSlideFontPicker(pFontBtn);
    const inFontBtn = container.querySelector('#in-font-btn');
    if (inFontBtn) inFontBtn.onclick = () => openSlideFontPicker(inFontBtn);
    const inEditShTxt = container.querySelector('#in-edit-shape-txt');
    if (inEditShTxt) inEditShTxt.onclick = () => {
      use(file);
      if (!sel) return;
      state.editingElId = sel.id;
      A().render();
      setTimeout(() => {
        const target = mountOf(file).querySelector(`[data-el-text="${sel.id}"]`);
        if (target) target.focus();
      }, 30);
    };

    container.querySelectorAll('[data-p-theme]').forEach((b) => {
      b.onclick = () => {
        use(file);
        const th = S().PPT_THEMES.find((t) => t.id === b.dataset.pTheme);
        if (!th) return;
        file.pptData.themeId = th.id;
        currentSlide(file).bg = th.bg; currentSlide(file).bgGrad = th.bgGrad; currentSlide(file).bgImage = '';
        commitChange(file); A().render();
      };
    });
    const bgInp = container.querySelector('#p-bg-color');
    if (bgInp) bgInp.onchange = () => { use(file); const s = currentSlide(file); s.bg = bgInp.value; s.bgGrad = ''; s.bgImage = ''; commitChange(file); A().render(); };
    container.querySelectorAll('[data-p-aspect]').forEach((b) => { b.onclick = () => { use(file); file.pptData.aspect = b.dataset.pAspect; commitChange(file); A().render(); }; });
    container.querySelectorAll('[data-p-tr]').forEach((b) => {
      b.onclick = () => {
        use(file);
        const nextTr = b.dataset.pTr;
        currentSlide(file).transition = nextTr;
        commitChange(file);
        A().render();
        if (nextTr && nextTr !== 'none') {
          requestAnimationFrame(() => runAction('previewTr', file));
        }
      };
    });
    const durSel = container.querySelector('#p-tr-dur');
    if (durSel) durSel.onchange = () => { use(file); currentSlide(file).duration = Number(durSel.value); commitChange(file); };
    const animDurSel = container.querySelector('#p-anim-dur');
    if (animDurSel) animDurSel.onchange = () => { use(file); if (sel) { sel.animDur = Number(animDurSel.value); commitChange(file); } };
    container.querySelectorAll('[data-p-anim]').forEach((b) => { b.onclick = () => { use(file); if (sel) { sel.anim = b.dataset.pAnim; commitChange(file); A().render(); } }; });

    container.querySelectorAll('[data-go-slide]').forEach((r) => {
      const idx = Number(r.dataset.goSlide);
      r.onclick = () => { use(file); st.slideIdx = idx; st.smartLayoutBanner = null; clearSelection(); A().render(); };
      r.oncontextmenu = (e) => {
        e.preventDefault();
        use(file);
        st.slideIdx = idx;
        clearSelection();
        const targetSl = file.pptData.slides[idx];
        A().showContextMenu([
          { label: 'Thêm Slide mới sau đây', icon: 'plus', action: () => runAction('newSlide', file) },
          { label: 'Nhân bản Slide', icon: 'copy', action: () => runAction('dupSlide', file) },
          { sep: true },
          { label: 'Di chuyển lên', icon: 'chevronUp', action: () => runAction('moveSlideUp', file) },
          { label: 'Di chuyển xuống', icon: 'chevronDown', action: () => runAction('moveSlideDown', file) },
          { label: targetSl && targetSl.hidden ? 'Hiện Slide này' : 'Ẩn Slide này', icon: 'eyeOff', action: () => runAction('toggleHide', file) },
          { sep: true },
          { label: 'Xóa Slide này', icon: 'trash', danger: true, action: () => runAction('delSlide', file) }
        ], e.clientX, e.clientY);
      };
    });
    container.querySelectorAll('[data-sorter-idx]').forEach((r) => { r.onclick = () => { use(file); st.slideIdx = Number(r.dataset.sorterIdx); st.sorterMode = false; clearSelection(); A().render(); }; });
    container.querySelectorAll('[data-sel-layer]').forEach((b) => {
      b.onclick = (e) => {
        use(file);
        const lid = b.dataset.selLayer;
        if (e.shiftKey) {
          const cur = state.selectedElIds.slice();
          const idx = cur.indexOf(lid);
          if (idx >= 0) cur.splice(idx, 1); else cur.push(lid);
          setSelection(cur);
        } else {
          setSelection([lid]);
        }
        st.editingElId = null;
        A().render();
      };
    });

    const notesTog = container.querySelector('.ppt-notes-head');
    if (notesTog) notesTog.onclick = () => { use(file); st.notesCollapsed = !st.notesCollapsed; A().render(); };
    const notesArea = container.querySelector('.ppt-notes-bar textarea');
    if (notesArea) notesArea.oninput = () => { use(file); currentSlide(file).notes = notesArea.value; A().scheduleSave(file); };

    const inspClose = container.querySelector('#p-insp-close');
    if (inspClose) inspClose.onclick = () => { use(file); st.showInspector = false; A().render(); };
    if (sel) {
      const bindNum = (id, key, min) => {
        const inp = container.querySelector(id);
        if (inp) inp.onchange = () => { use(file); let v = Number(inp.value); if (!Number.isFinite(v)) return; if (min != null) v = Math.max(min, v); sel[key] = v; commitChange(file); A().render(); };
      };
      bindNum('#in-x', 'x'); bindNum('#in-y', 'y'); bindNum('#in-w', 'w', 20); bindNum('#in-h', 'h', 16);
      bindNum('#in-rot', 'rotation'); bindNum('#in-fs', 'fontSize', 8); bindNum('#in-sw', 'strokeWidth', 0); bindNum('#in-rad', 'radius', 0);
      const op = container.querySelector('#in-op'); if (op) op.oninput = () => { use(file); sel.opacity = Number(op.value); commitChange(file); A().render(); };
      const bindCol = (id, key) => { const inp = container.querySelector(id); if (inp) inp.onchange = () => { use(file); sel[key] = inp.value; if (key === 'fill') sel.fillGrad = 'none'; commitChange(file); A().render(); }; };
      bindCol('#in-tc', 'color'); bindCol('#in-fill', 'fill'); bindCol('#in-stroke', 'stroke');
      const ssSel = container.querySelector('#in-stroke-style');
      if (ssSel) ssSel.onchange = () => { use(file); sel.strokeStyle = ssSel.value; commitChange(file); A().render(); };
      container.querySelectorAll('[data-in-grad]').forEach((gb) => {
        gb.onclick = () => { use(file); sel.fillGrad = gb.dataset.inGrad; commitChange(file); A().render(); };
      });
      const sh = container.querySelector('#in-shadow'); if (sh) sh.onchange = () => { use(file); sel.shadow = sh.checked; commitChange(file); A().render(); };
      const ech = container.querySelector('#in-edit-chart'); if (ech) ech.onclick = () => { use(file); promptChartModal(file, sel); };
    }

    container.querySelectorAll('[data-el-text]').forEach((t) => {
      t.oninput = () => { use(file); const el = currentSlide(file).elements.find((x) => x.id === t.dataset.elText); if (el) { el.text = t.innerText; A().scheduleSave(file); } };
      t.onblur = () => { use(file); commitChange(file); };
    });
    container.querySelectorAll('[data-tbl-cell]').forEach((td) => {
      td.oninput = () => { use(file); const [elId, r, c] = td.dataset.tblCell.split(':'); const el = currentSlide(file).elements.find((x) => x.id === elId); if (el && el.table && el.table.rows[Number(r)]) { el.table.rows[Number(r)][Number(c)] = td.textContent; A().scheduleSave(file); } };
      td.onblur = () => { use(file); commitChange(file); };
    });

    const canvas = container.querySelector('.ppt-slide-canvas');
    if (canvas) attachCanvasPointer(canvas, file, dims);
  }

  function buildPrintStage(file) {
    use(file);
    const pd = file.pptData, dims = getDims(file);
    // Exact ISO A4 landscape dimensions in CSS px at 96dpi: 297mm = 1122.52px, 209.2mm = 790.68px
    const pageW = 1122.52;
    const pageH = 790.68;
    const fitScale = Math.min(pageW / dims.w, pageH / dims.h);
    const visibleSlides = pd.slides.filter((s) => !s.hidden);
    const html = visibleSlides.map((sl, idx) => `
      <div class="print-slide-page" style="width:297mm;height:208.5mm;display:flex;align-items:center;justify-content:center;background:#FFFFFF;overflow:hidden;position:relative;${idx === visibleSlides.length - 1 ? 'page-break-after:auto;break-after:auto;' : ''}">
        <div class="print-slide-inner" style="width:${dims.w}px;height:${dims.h}px;background:${slideBgStyle(sl)};transform:scale(${fitScale.toFixed(4)});transform-origin:center center;position:relative;overflow:hidden;flex-shrink:0;">
          ${renderSlideInner(sl, false)}
          ${Ink() && sl.inkVisible !== false ? Ink().strokesToSvgOverlay(sl.inkStrokes || [], dims.w, dims.h) : ''}
        </div>
      </div>`).join('');
    return { landscape: true, html };
  }

  function handleShortcut(e, file, mountEl) {
    use(file, mountEl);
    if (showOverlayEl || presenterOverlayEl) return false;
    const mod = e.ctrlKey || e.metaKey;
    const tag = (e.target && e.target.tagName) || '';
    const typing = state.editingElId || tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || (e.target && e.target.isContentEditable);

    if (e.key === 'F5' && e.altKey) { e.preventDefault(); startPresenterView(file); return true; }
    if (e.key === 'F5') { e.preventDefault(); startSlideShow(file, e.shiftKey ? state.slideIdx : 0); return true; }
    if (mod && e.shiftKey && e.key.toLowerCase() === 'g') { e.preventDefault(); promptAiOutline(file); return true; }

    // Escape exits inline text editing back to selected element, or deselects all
    if (e.key === 'Escape') {
      if (state.editingElId) {
        e.preventDefault();
        state.editingElId = null;
        commitChange(file);
        A().render();
        return true;
      }
      if (state.selectedElId || state.selectedElIds.length) {
        e.preventDefault();
        clearSelection();
        A().render();
        return true;
      }
      return false;
    }

    if (typing) return false;
    const k = (e.key || '').toLowerCase();
    const sl = currentSlide(file);
    const selList = selectedEls(file);

    if (mod && k === 'z') { e.preventDefault(); if (e.shiftKey) redo(file); else undo(file); return true; }
    if (mod && k === 'y') { e.preventDefault(); redo(file); return true; }
    if (mod && e.altKey && k === 'c') { e.preventDefault(); copyStyle(file); return true; }
    if (mod && e.altKey && k === 'v') { e.preventDefault(); pasteStyle(file); return true; }
    if (mod && !e.altKey && !e.shiftKey && k === 'c' && selList.length) { e.preventDefault(); copySelected(file); return true; }
    if (mod && !e.altKey && !e.shiftKey && k === 'x' && selList.length) { e.preventDefault(); cutSelected(file); return true; }
    if (mod && !e.altKey && !e.shiftKey && k === 'v') {
      // Allow native paste event to run first (for screenshots/external text); fallback after 40ms for internal/synthetic paste
      clearTimeout(pendingKeyPasteTimer);
      pendingKeyPasteTimer = setTimeout(() => {
        pendingKeyPasteTimer = null;
        pasteIntoSlide(file, mountEl);
      }, 40);
      return true;
    }
    if (mod && !e.altKey && !e.shiftKey && k === 'a') {
      e.preventDefault();
      const ids = sl.elements.filter((x) => !x.locked && !x.hidden).map((x) => x.id);
      if (ids.length) { setSelection(ids); A().render(); }
      return true;
    }
    if (mod && k === 'm') { e.preventDefault(); runAction('newSlide', file, mountEl); return true; }
    if (mod && k === 'd') { e.preventDefault(); runAction(selList.length ? 'dupEl' : 'dupSlide', file, mountEl); return true; }
    if (mod && e.key === ']' && selList.length) { e.preventDefault(); runAction('front', file, mountEl); return true; }
    if (mod && e.key === '[' && selList.length) { e.preventDefault(); runAction('back', file, mountEl); return true; }
    if ((e.key === 'Delete' || e.key === 'Backspace') && selList.length) { e.preventDefault(); runAction('delEl', file, mountEl); return true; }

    // Tab / Shift+Tab cycles selection through elements on the slide
    if (e.key === 'Tab' && !mod && !e.altKey && sl.elements.length) {
      e.preventDefault();
      const curIdx = sl.elements.findIndex((x) => x.id === state.selectedElId);
      const nextIdx = curIdx < 0
        ? (e.shiftKey ? sl.elements.length - 1 : 0)
        : (curIdx + (e.shiftKey ? -1 : 1) + sl.elements.length) % sl.elements.length;
      setSelection([sl.elements[nextIdx].id]);
      A().render();
      return true;
    }

    // Enter enters inline text edit mode on the selected element
    if (e.key === 'Enter' && !mod && !e.altKey && selList.length === 1) {
      const el = selList[0];
      if (el && !el.locked && (el.type === 'text' || el.type === 'shape' || el.type === 'table')) {
        e.preventDefault();
        state.editingElId = el.id;
        A().render();
        setTimeout(() => {
          const root = mountOf(file);
          const target = root.querySelector(`[data-el-text="${el.id}"]`) || root.querySelector(`[data-tbl-cell^="${el.id}:0:0"]`);
          if (target) target.focus();
        }, 30);
        return true;
      }
    }

    // PageUp / PageDown navigate slides
    if ((e.key === 'PageUp' || e.key === 'PageDown') && !mod && !e.altKey) {
      e.preventDefault();
      const next = Math.max(0, Math.min(file.pptData.slides.length - 1, state.slideIdx + (e.key === 'PageDown' ? 1 : -1)));
      if (next !== state.slideIdx) {
        state.slideIdx = next;
        clearSelection();
        A().render();
      }
      return true;
    }

    // Arrow keys nudge all selected unlocked elements (1px or 10px with Shift)
    if (selList.length && ['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(e.key)) {
      const unlocked = selList.filter((x) => !x.locked);
      if (unlocked.length) {
        e.preventDefault();
        const step = e.shiftKey ? 10 : 1;
        unlocked.forEach((el) => {
          if (e.key === 'ArrowLeft') el.x -= step;
          else if (e.key === 'ArrowRight') el.x += step;
          else if (e.key === 'ArrowUp') el.y -= step;
          else el.y += step;
        });
        commitChange(file);
        A().render();
        return true;
      }
    }
    return false;
  }

  function getCommands(file, mountEl) {
    const go = (act) => () => runAction(act, file, mountEl);
    return [
      { label: 'Sao chép đối tượng đang chọn', group: 'Bộ nhớ tạm', icon: 'copy', shortcut: 'Ctrl+C', keywords: 'copy sao chep slide', act: go('copyEl') },
      { label: 'Dán đối tượng / ảnh / chữ lên Slide', group: 'Bộ nhớ tạm', icon: 'paste', shortcut: 'Ctrl+V', keywords: 'paste dan slide', act: go('pasteEl') },
      { label: 'Sao chép kiểu dáng đối tượng', group: 'Bộ nhớ tạm', icon: 'brush', shortcut: 'Ctrl+Alt+C', keywords: 'copy style kieu dang', act: go('copyStyle') },
      { label: 'Dán kiểu dáng đối tượng', group: 'Bộ nhớ tạm', icon: 'paste', shortcut: 'Ctrl+Alt+V', keywords: 'paste style kieu dang', act: go('pasteStyle') },
      { label: 'AI Tạo dàn ý Slide từ chủ đề / Docs', group: 'Gemini AI', icon: 'ai', shortcut: 'Ctrl+Shift+G', keywords: 'gemini ai dan y outline', act: go('aiOutline') },
      { label: 'Thêm Slide mới (chọn bố cục)', group: 'Slides', icon: 'plus', shortcut: 'Ctrl+M', act: go('newSlide') },
      { label: 'Nhân bản Slide', group: 'Slides', icon: 'copy', act: go('dupSlide') },
      { label: `Chèn Hình khối Vector (${SHAPES.length} mẫu)`, group: 'Slides', icon: 'shape', keywords: 'shape hinh khoi flowchart arrow', act: go('addShape') },
      { label: 'Chèn Sơ đồ SmartArt (8 mẫu)', group: 'Slides', icon: 'smartart', keywords: 'smartart pyramid funnel cycle venn', act: go('addSmartArt') },
      { label: `Mở kho Hiệu ứng chuyển cảnh (${TRANSITIONS.length})`, group: 'Slides', icon: 'transition', keywords: 'transition chuyen canh 3d cube', act: go('trModal') },
      { label: 'Chèn Biểu đồ SVG', group: 'Slides', icon: 'chart', act: go('addChart') },
      { label: 'Chèn Bảng biểu', group: 'Slides', icon: 'table', act: go('addTable') },
      { label: 'Chèn Mã QR', group: 'Slides', icon: 'qr', act: go('addQr') },
      { label: 'Vẽ tay Bút Lenovo chèn lên Slide', group: 'Slides', icon: 'pen', act: go('drawPad') },
      { label: 'Bật/tắt Lớp chú thích bút cảm ứng', group: 'Slides', icon: 'stylus', keywords: 'ink pen but', act: go('inkToggle') },
      { label: 'Bật/tắt Lưới căn chỉnh', group: 'Slides', icon: 'gridLines', act: go('toggleGrid') },
      { label: 'Trình chiếu từ đầu', group: 'Trình chiếu', icon: 'play', shortcut: 'F5', act: go('playAll') },
      { label: 'Trình chiếu từ Slide hiện tại', group: 'Trình chiếu', icon: 'play', shortcut: 'Shift+F5', act: go('playCur') },
      { label: 'Mở Chế độ Diễn giả (Presenter View)', group: 'Trình chiếu', icon: 'presenter', shortcut: 'Alt+F5', act: go('presenter') },
      { label: 'Sắp xếp Slide (lưới)', group: 'Slides', icon: 'sorter', act: go('toggleSorter') },
      { label: 'Lịch sử phiên bản', group: 'Tệp', icon: 'history', act: go('versions') },
      { label: 'Xuất Gehihi Slides (.pptx)', group: 'Tệp', icon: 'pptBadge', keywords: 'export pptx slides powerpoint xuat', act: () => window.OfficeExport.exportAs(file, 'pptx') },
      { label: 'Xuất sang định dạng khác (PNG, MD, TXT, HTML)', group: 'Tệp', icon: 'export', act: () => window.OfficeExport.openExportDialog(file) },
      { label: 'Xuất PDF', group: 'Tệp', icon: 'pdf', act: go('exportPdf') }
    ];
  }

  window.OfficePPT = {
    SHAPES, SHAPE_CATEGORIES, GRADIENT_PRESETS, TRANSITIONS, ANIMATIONS, renderShapeSvg,
    render, mountRibbon, undo, redo, updateStatsBar, getCommands,
    get state() { return state; },
    getZoom: (file) => use(file).zoom,
    setZoom, fitWidth, fitPage, pasteClipboardEntry,
    fitStage, renderSlideInner, buildPrintStage, handleShortcut,
    isOverlayOpen: () => !!(showOverlayEl || presenterOverlayEl),
    exitOverlays, runAction, promptAiOutline, computeSnap,
    findSmartPlacement, insertElementSmart, applyTwoColumnReflow, moveElementToNewSlide
  };
})();
