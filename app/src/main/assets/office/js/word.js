/* ============================================================================
   Gehihi Office PC v7.0 — Docs Engine (word.js)
   - Scoped per-pane DOM & per-file state (supports Split View)
   - Full PC Keyboard & Mouse UX: Rich Copy/Paste + Paste Options Pill +
     Clipboard History, AutoFormat, Table Tab + Auto-Row, Paragraph Reorder,
     Live Find & Replace, Right-Click Context Menu, Left-Margin Select,
     Draggable Image Corner Handles, Anchored Zoom 25%–300% + Fit Width/Page
   - 5 PC-Grade Ribbon Tabs, 28+ offline fonts, KaTeX, Lenovo Pencil, Gemini AI
   ============================================================================ */
(function () {
  const S = () => window.OfficeStorage;
  const A = () => window.OfficeApp;
  const T = () => window.OfficeTools;
  const Lx = () => window.OfficeLatex;
  const Ink = () => window.OfficeInk;
  const G = () => window.GeminiService;
  const CB = () => window.OfficeClipboard;

  const F = () => window.OfficeFonts;
  const P = () => window.OfficePPT;

  const SIZES = [8, 9, 10, 10.5, 11, 12, 13, 14, 15, 16, 18, 20, 22, 24, 26, 28, 32, 36, 42, 48, 56, 72, 96];
  const COLORS = [
    '#000000', '#1E293B', '#374151', '#6B7280', '#9CA3AF', '#CBD5E1', '#F1F5F9', '#FFFFFF',
    '#7F1D1D', '#B91C1C', '#DC2626', '#EA580C', '#D97706', '#CA8A04', '#FACC15', '#FEF08A',
    '#14532D', '#15803D', '#16A34A', '#0F766E', '#0D9488', '#0284C7', '#0EA5E9', '#DBEAFE',
    '#1E3A8A', '#185ABD', '#2563EB', '#4F46E5', '#6366F1', '#7C3AED', '#DB2777', '#FCE7F3'
  ];

  const WORDART_EFFECTS = [
    { id: 'shadow', label: 'Đổ bóng mềm', cls: 'wa-shadow', preview: 'color:#1E3A8A;text-shadow:2px 2px 4px rgba(15,23,42,0.38);font-weight:700;' },
    { id: 'emboss', label: 'Chữ nổi 3D', cls: 'wa-emboss', preview: 'color:#1D4ED8;text-shadow:0 1px 0 #93C5FD,0 2px 0 #3B82F6,0 3px 5px rgba(15,23,42,0.32);font-weight:800;' },
    { id: 'outline', label: 'Chữ viền rỗng', cls: 'wa-outline', preview: 'color:transparent;-webkit-text-stroke:1.2px #185ABD;font-weight:800;' },
    { id: 'glow', label: 'Phát sáng Neon Xanh', cls: 'wa-glow', preview: 'color:#0369A1;text-shadow:0 0 8px rgba(14,165,233,0.85),0 0 14px rgba(56,189,248,0.65);font-weight:700;' },
    { id: 'aurora', label: 'Gradient Antigravity', cls: 'wa-aurora', preview: 'background:linear-gradient(90deg,#06B6D4,#6366F1,#EC4899);-webkit-background-clip:text;color:transparent;font-weight:800;' },
    { id: 'gold', label: 'Chữ Vàng Hoàng gia', cls: 'wa-gold', preview: 'background:linear-gradient(135deg,#92400E,#F59E0B,#B45309);-webkit-background-clip:text;color:transparent;font-weight:800;' },
    { id: 'pill', label: 'Nhãn nổi bật (Badge)', cls: 'wa-pill', preview: 'background:#DBEAFE;color:#1E40AF;padding:1px 7px;border-radius:99px;font-weight:700;' },
    { id: 'clear', label: 'Xóa hiệu ứng chữ', cls: '', preview: 'color:var(--text-secondary);' }
  ];

  const CALLOUT_PRESETS = [
    { id: 'info', title: 'Thông tin:', bg: '#EFF6FF', border: '#2563EB', icon: 'ℹ️', desc: 'Tóm tắt điểm cần nắm' },
    { id: 'tip', title: 'Mẹo hay:', bg: '#ECFDF5', border: '#059669', icon: '💡', desc: 'Gợi ý thực hành nhanh' },
    { id: 'warn', title: 'Lưu ý / Cảnh báo:', bg: '#FFFBEB', border: '#D97706', icon: '⚠️', desc: 'Điểm dễ nhầm lẫn' },
    { id: 'danger', title: 'Quan trọng:', bg: '#FEF2F2', border: '#DC2626', icon: '❗', desc: 'Yêu cầu bắt buộc' },
    { id: 'theorem', title: 'Định lý / Công thức:', bg: '#F5F3FF', border: '#7C3AED', icon: '📐', desc: 'Đóng khung kiến thức lõi' }
  ];

  const DIVIDER_PRESETS = [
    { id: 'vn', label: 'Kẻ đôi Công văn VN', html: '<div class="doc-divider-vn" contenteditable="false"><span></span><b>✦</b><span></span></div><p><br></p>' },
    { id: 'aurora', label: 'Dải màu Antigravity', html: '<div class="doc-divider-aurora" contenteditable="false"></div><p><br></p>' },
    { id: 'diamond', label: 'Hoa văn Kim cương', html: '<div class="doc-divider-diamond" contenteditable="false">◆ ◇ ◆</div><p><br></p>' },
    { id: 'cut', label: 'Đường cắt rời', html: '<div class="doc-divider-cut" contenteditable="false">✂ &nbsp; - - - - - - - - - - - - - - - - - - - - - - - - -</div><p><br></p>' }
  ];

  const STAMP_PRESETS = [
    { id: 'approved', label: 'ĐÃ PHÊ DUYỆT', color: '#059669' },
    { id: 'urgent', label: 'KHẨN / HỎA TỐC', color: '#DC2626' },
    { id: 'original', label: 'BẢN GỐC', color: '#185ABD' },
    { id: 'internal', label: 'NỘI BỘ', color: '#7C3AED' }
  ];

  const TABLE_STYLES = [
    { id: 'officeBlue', label: 'Xanh Office', headBg: '#185ABD', headFg: '#FFFFFF', stripe: '#EFF6FF', border: '#93C5FD', mode: 'grid' },
    { id: 'zebraSlate', label: 'Sọc Zebra', headBg: '#334155', headFg: '#FFFFFF', stripe: '#F1F5F9', border: '#CBD5E1', mode: 'zebra' },
    { id: 'academic', label: 'Học thuật 3 đường', headBg: '#FFFFFF', headFg: '#0F172A', stripe: 'transparent', border: '#0F172A', mode: 'booktabs' },
    { id: 'emeraldFin', label: 'Xanh Tài chính', headBg: '#0F766E', headFg: '#FFFFFF', stripe: '#ECFDF5', border: '#6EE7B7', mode: 'zebra' },
    { id: 'orangeSlides', label: 'Cam Nổi bật', headBg: '#C43E1C', headFg: '#FFFFFF', stripe: '#FFF7ED', border: '#FDBA74', mode: 'zebra' },
    { id: 'darkLux', label: 'Tối Sang trọng', headBg: '#0F172A', headFg: '#F8FAFC', stripe: '#1E293B', border: '#475569', mode: 'dark' }
  ];

  const SYMBOL_CATEGORIES = [
    { name: 'Toán học', items: ['±', '×', '÷', '≠', '≤', '≥', '≈', '≡', '∞', '√', '∑', '∏', '∫', '∂', '∇', '∈', '∉', '⊂', '∪', '∩', '∀', '∃', 'π', 'α', 'β', 'γ', 'Δ', 'Ω', 'μ', '¼', '½', '¾'] },
    { name: 'Mũi tên', items: ['←', '→', '↑', '↓', '↔', '⇐', '⇒', '⇔', '➜', '➤', '↩', '↪', '↻', '↺', '↗', '↘'] },
    { name: 'Dấu tích & Ký hiệu', items: ['✓', '✔', '✗', '✘', '★', '☆', '•', '◦', '▪', '▸', '©', '®', '™', '§', '¶', '–', '—', '…', '⚠', 'ℹ'] },
    { name: 'Đơn vị & Tiền tệ', items: ['₫', '$', '€', '£', '¥', '°', '°C', '°F', '‰', '%', 'm²', 'm³', 'cm', 'mm', 'kg', 'Hz', 'kW', 'Ω'] }
  ];

  const PAPER_COLORS = [
    { label: 'Trắng', hex: '#FFFFFF' },
    { label: 'Kem', hex: '#FAF6EC' },
    { label: 'Vàng nhạt', hex: '#FEF9C3' },
    { label: 'Đọc sách', hex: '#F3EAD8' }
  ];

  const CM_TO_PX = 37.8;
  const PAPER_PX = { A4: { w: 794, h: 1123 }, Letter: { w: 816, h: 1056 }, Legal: { w: 816, h: 1344 } };
  const MARGINS_PX = {
    normal: { top: 76, right: 76, bottom: 76, left: 76 },
    vn: { top: 64, right: 60, bottom: 64, left: 94 },
    narrow: { top: 42, right: 42, bottom: 42, left: 42 },
    wide: { top: 96, right: 120, bottom: 96, left: 120 }
  };

  const AI_TASKS = [
    { id: 'summarize', label: 'Tóm tắt ngắn gọn' },
    { id: 'rewrite', label: 'Viết lại mạch lạc hơn' },
    { id: 'grammar', label: 'Sửa lỗi chính tả / ngữ pháp' },
    { id: 'translate', label: 'Dịch nhanh Anh ↔ Việt' },
    { id: 'latex', label: 'Chuyển thành khối LaTeX' }
  ];

  const COVER_TEMPLATES = [
    {
      id: 'academic', name: 'Báo cáo học thuật', desc: 'Tối giản, thanh lịch, chuẩn bài nghiên cứu',
      bg: '#EFF6FF', accent: '#185ABD',
      html: () => `<div class="cover-block" style="border:2px solid #185ABD;border-top:10px solid #185ABD;background:#F8FAFC;text-align:center;">
        <p style="font-size:11pt;letter-spacing:2px;font-weight:700;color:#185ABD;margin-top:16px;">BÁO CÁO NGHIÊN CỨU HỌC THUẬT</p>
        <h1 style="font-size:24pt;color:#0F2B5B;margin:26px 0 12px;">TIÊU ĐỀ BÁO CÁO</h1>
        <p style="font-size:13pt;color:#475569;font-style:italic;">Phụ đề hoặc tóm tắt phạm vi đề tài</p>
        <hr style="width:120px;margin:28px auto;border:none;border-top:2px solid #185ABD;">
        <p style="font-size:12pt;color:#334155;"><b>Tác giả:</b> Họ và tên<br><b>Đơn vị / Khoa:</b> Khoa Công nghệ Thông tin<br><b>Ngày lập:</b> ${new Date().toLocaleDateString('vi-VN')}</p>
      </div>`
    },
    {
      id: 'thesis', name: 'Đồ án / Luận văn', desc: 'Khung viền đôi truyền thống chuẩn đại học VN',
      bg: '#FFFFFF', accent: '#1E3A8A',
      html: () => `<div class="cover-block" style="border:4px double #1E3A8A;background:#FFFFFF;text-align:center;padding:34px 28px;">
        <p style="font-size:11.5pt;font-weight:700;margin:0;">BỘ GIÁO DỤC VÀ ĐÀO TẠO</p>
        <p style="font-size:12.5pt;font-weight:700;color:#1E3A8A;margin:4px 0 26px;">TRƯỜNG ĐẠI HỌC ...</p>
        <p style="font-size:13pt;letter-spacing:1.5px;font-weight:700;color:#B91C1C;">ĐỒ ÁN TỐT NGHIỆP</p>
        <h1 style="font-size:22pt;color:#0F172A;margin:18px 0 14px;">TÊN ĐỀ TÀI ĐỒ ÁN</h1>
        <p style="font-size:12pt;color:#475569;margin-bottom:34px;">Chuyên ngành: ........................</p>
        <table style="width:86%;margin:20px auto 12px;border:none;text-align:left;font-size:11.5pt;">
          <tr><td style="border:none;padding:3px;"><b>Giảng viên hướng dẫn:</b></td><td style="border:none;padding:3px;">TS. Nguyễn Văn A</td></tr>
          <tr><td style="border:none;padding:3px;"><b>Sinh viên thực hiện:</b></td><td style="border:none;padding:3px;">Trần Thị B — MSSV: 2026xxxx</td></tr>
        </table>
        <p style="margin-top:28px;font-size:11.5pt;font-weight:600;">Hà Nội — Năm ${new Date().getFullYear()}</p>
      </div>`
    },
    {
      id: 'official', name: 'Công văn / Hồ sơ', desc: 'Trang bìa văn bản hành chính & doanh nghiệp',
      bg: '#F8FAFC', accent: '#0F766E',
      html: () => `<div class="cover-block" style="border-left:10px solid #0F766E;background:#F8FAFC;text-align:left;padding:34px;">
        <p style="font-size:10.5pt;font-weight:700;letter-spacing:2px;color:#0F766E;">HỒ SƠ CÔNG VĂN CHÍNH THỨC</p>
        <p style="font-size:11pt;color:#64748B;margin-top:4px;">Số hiệu: 01/2026/CV-GHH</p>
        <h1 style="font-size:24pt;color:#0F172A;margin:30px 0 10px;">TIÊU ĐỀ VĂN BẢN</h1>
        <p style="font-size:13pt;color:#334155;">Kính gửi: Ban Lãnh đạo / Quý Cơ quan</p>
        <p style="margin-top:46px;font-size:11.5pt;color:#475569;">Đơn vị phát hành: Phòng Tổng hợp<br>Ngày ban hành: ${new Date().toLocaleDateString('vi-VN')}</p>
      </div>`
    },
    {
      id: 'notebook', name: 'Sổ tay ghi chép', desc: 'Ấm áp, gọn gàng cho học tập & ghi chú ngày',
      bg: '#FFFBEB', accent: '#D97706',
      html: () => `<div class="cover-block" style="border:1.5px solid #FCD34D;border-top:12px solid #D97706;background:#FFFBEB;text-align:left;padding:34px;">
        <p style="font-size:11pt;font-weight:700;color:#B45309;letter-spacing:1.5px;">SỔ TAY CÁ NHÂN • GEHIHI DOCS</p>
        <h1 style="font-size:25pt;color:#451A03;margin:24px 0 10px;">Ghi chép Học tập &amp; Ý tưởng</h1>
        <p style="font-size:13pt;color:#78350F;">Tập hợp bài giảng, công thức KaTeX và ghi chú Bút Lenovo.</p>
        <p style="margin-top:42px;font-size:11.5pt;color:#92400E;"><b>Chủ sở hữu:</b> Bạn<br><b>Cập nhật:</b> ${new Date().toLocaleDateString('vi-VN')}</p>
      </div>`
    }
  ];

  const fileStates = new Map();
  let selectedImg = null;
  let lastCtrlReleaseAt = 0;
  let ctrlPressedAlone = false;
  let painterClickTimer = null;

  function getDocState(file) {
    if (!fileStates.has(file.id)) {
      const html = (file.wordData && file.wordData.html) || '<p><br></p>';
      fileStates.set(file.id, {
        activeTab: 'home',
        ribbonCollapsed: false,
        showRuler: true,
        showGridlines: false,
        showOutline: window.innerWidth >= 900,
        showComments: false,
        showFind: false,
        showTts: false,
        ttsRate: 1.0,
        typewriterMode: false,
        eyeProtection: false,
        twoPageSpread: false,
        trackChanges: false,
        darkPaper: false,
        viewMode: 'page',
        zoom: 100,
        savedRange: null,
        activeCell: null,
        inTable: false,
        painterStyle: null,
        painterLocked: false,
        undoStack: [html],
        redoStack: [],
        lastHtml: html,
        snapTimer: null,
        textColor: '#DC2626',
        highlightColor: '#FEF08A',
        inkHandle: null,
        inlineAiTimer: null,
        findQuery: '',
        findReplace: '',
        findCase: false,
        findIdx: -1,
        caseCycleIdx: 0,
        lastPasteSession: null
      });
    }
    return fileStates.get(file.id);
  }

  function getPaperMetrics(file) {
    const st = getDocState(file);
    const wd = (file && file.wordData) || S().defaultWordData();
    const base = PAPER_PX[wd.paperSize] || PAPER_PX.A4;
    const singleW = wd.orientation === 'landscape' ? base.h : base.w;
    const pH = wd.orientation === 'landscape' ? base.w : base.h;
    const pW = st.twoPageSpread ? (singleW * 2 + 28) : singleW;
    return { pW, pH, singleW };
  }

  function syncZoomSpacer(file, mountEl) {
    if (!mountEl || !file) return;
    const st = getDocState(file);
    const spacer = mountEl.querySelector('.word-zoom-spacer');
    const zoomWrap = mountEl.querySelector('.word-paper-zoom');
    const paper = mountEl.querySelector('.word-paper');
    if (!spacer || !zoomWrap || !paper) return;
    const { pW, pH } = getPaperMetrics(file);
    if (st.viewMode === 'page') {
      const scale = st.zoom / 100;
      const naturalH = Math.max(pH, paper.offsetHeight || pH);
      zoomWrap.style.width = pW + 'px';
      zoomWrap.style.transform = `scale(${scale})`;
      spacer.style.width = Math.round(pW * scale) + 'px';
      spacer.style.height = Math.round(naturalH * scale) + 'px';
    } else {
      zoomWrap.style.width = '100%';
      zoomWrap.style.transform = 'none';
      spacer.style.width = '100%';
      spacer.style.height = 'auto';
    }
    const rTrack = mountEl.querySelector('.word-ruler-track');
    if (rTrack) rTrack.style.transform = `scaleX(${st.zoom / 100})`;
  }

  function setZoom(z, file, mountEl, opts = {}) {
    if (!file) return;
    const st = getDocState(file);
    const oldScale = st.zoom / 100;
    const clamped = Math.max(25, Math.min(300, Math.round(Number(z) || 100)));
    st.zoom = clamped;
    const newScale = clamped / 100;

    if (!mountEl) {
      A().render();
      return;
    }
    const scroller = mountEl.querySelector('.word-scroller');
    const spacer = mountEl.querySelector('.word-zoom-spacer');

    if (scroller && spacer && st.viewMode === 'page' && oldScale > 0) {
      const sr = scroller.getBoundingClientRect();
      const spBefore = spacer.getBoundingClientRect();
      const vx = opts.anchorX != null ? (opts.anchorX - sr.left) : (sr.width / 2);
      const vy = opts.anchorY != null ? (opts.anchorY - sr.top) : (sr.height / 2);
      const docX = (sr.left + vx - spBefore.left) / oldScale;
      const docY = (sr.top + vy - spBefore.top) / oldScale;

      syncZoomSpacer(file, mountEl);

      const spAfter = spacer.getBoundingClientRect();
      const contentSpLeft = (spAfter.left - sr.left) + scroller.scrollLeft;
      const contentSpTop = (spAfter.top - sr.top) + scroller.scrollTop;
      scroller.scrollLeft = Math.max(0, contentSpLeft + docX * newScale - vx);
      scroller.scrollTop = Math.max(0, contentSpTop + docY * newScale - vy);
    } else {
      syncZoomSpacer(file, mountEl);
    }

    if (st.inkHandle) {
      if (opts.isGestureEnd && st.inkHandle.syncResolution) {
        st.inkHandle.syncResolution(false);
      } else if (st.inkHandle.scheduleSyncResolution) {
        st.inkHandle.scheduleSyncResolution(130);
      }
    }

    const slider = document.getElementById('sb-zoom-slider');
    const btn = document.getElementById('sb-zoom-reset');
    if (slider) slider.value = String(clamped);
    if (btn) btn.textContent = `${clamped}% ▾`;
    if (selectedImg) repositionImgResizer();
  }

  function fitWidth(file, mountEl) {
    if (!file) return 100;
    const scroller = mountEl && mountEl.querySelector('.word-scroller');
    const { pW } = getPaperMetrics(file);
    const availW = Math.max(280, (scroller ? scroller.clientWidth : window.innerWidth) - 56);
    const target = Math.max(25, Math.min(300, Math.round((availW / pW) * 100)));
    setZoom(target, file, mountEl, {});
    return target;
  }

  function fitPage(file, mountEl) {
    if (!file) return 100;
    const scroller = mountEl && mountEl.querySelector('.word-scroller');
    const { pW, pH } = getPaperMetrics(file);
    const availW = Math.max(280, (scroller ? scroller.clientWidth : window.innerWidth) - 56);
    const availH = Math.max(280, (scroller ? scroller.clientHeight : (window.innerHeight - 180)) - 56);
    const target = Math.max(25, Math.min(300, Math.round(Math.min(availW / pW, availH / pH) * 100)));
    setZoom(target, file, mountEl, {});
    return target;
  }

  function getMarginsPx(wd) {
    if (wd && wd.customMarginsCm && typeof wd.customMarginsCm === 'object') {
      const cm = wd.customMarginsCm;
      const clamp = (v, fb) => Math.max(19, Math.min(227, Math.round((Number(v) || fb) * CM_TO_PX)));
      return {
        top: clamp(cm.top, 2.0),
        right: clamp(cm.right, 2.0),
        bottom: clamp(cm.bottom, 2.0),
        left: clamp(cm.left, 2.0)
      };
    }
    return MARGINS_PX[(wd && wd.margins) || 'normal'] || MARGINS_PX.normal;
  }

  function getMarginsCm(wd) {
    const px = getMarginsPx(wd);
    const toCm = (n) => Number((n / CM_TO_PX).toFixed(1));
    return {
      top: toCm(px.top),
      right: toCm(px.right),
      bottom: toCm(px.bottom),
      left: toCm(px.left)
    };
  }

  function getEditorEl(mountEl) {
    return mountEl ? mountEl.querySelector('.word-content') : document.querySelector('.word-content');
  }

  function getCleanEditorHtml(ed) {
    if (!ed) return '<p><br></p>';
    const hasMarks = ed.querySelector('mark.doc-find-hl, [data-pb-s], [data-pb-e]');
    if (!hasMarks) return ed.innerHTML;
    const clone = ed.cloneNode(true);
    clone.querySelectorAll('mark.doc-find-hl').forEach((m) => {
      const frag = document.createDocumentFragment();
      while (m.firstChild) frag.appendChild(m.firstChild);
      m.replaceWith(frag);
    });
    clone.querySelectorAll('[data-pb-s], [data-pb-e]').forEach((m) => m.remove());
    clone.normalize();
    return clone.innerHTML;
  }

  function saveSelection(file, mountEl) {
    const st = getDocState(file);
    const ed = getEditorEl(mountEl);
    if (!ed) return;
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      const r = sel.getRangeAt(0);
      if (ed.contains(r.commonAncestorContainer)) {
        st.savedRange = r.cloneRange();
      }
    }
    updateTableContext(file, mountEl);
  }

  function restoreSelection(file, mountEl) {
    const st = getDocState(file);
    const ed = getEditorEl(mountEl);
    if (!ed) return;
    const sel = window.getSelection();
    if (document.activeElement === ed && sel && sel.rangeCount > 0 && ed.contains(sel.getRangeAt(0).commonAncestorContainer)) {
      st.savedRange = sel.getRangeAt(0).cloneRange();
      return;
    }
    ed.focus();
    if (st.savedRange) {
      try {
        sel.removeAllRanges();
        sel.addRange(st.savedRange);
      } catch (_) {}
    }
  }

  function updateTableContext(file, mountEl) {
    const st = getDocState(file);
    const ed = getEditorEl(mountEl);
    const sel = window.getSelection();
    let node = sel && sel.rangeCount > 0 ? sel.anchorNode : null;
    let cell = null;
    while (node && node !== ed) {
      if (node.nodeType === 1 && (node.tagName === 'TD' || node.tagName === 'TH')) { cell = node; break; }
      node = node.parentNode;
    }
    const wasIn = st.inTable;
    st.activeCell = cell;
    st.inTable = !!cell;
    if (wasIn !== st.inTable) {
      if (!st.inTable && st.activeTab === 'table') st.activeTab = 'home';
      const tabBtn = document.querySelector('#shared-ribbon-host [data-w-tab="table"]');
      if (tabBtn) tabBtn.style.display = st.inTable ? 'inline-flex' : 'none';
    }
  }

  function pushSnapshot(file, mountEl, immediate = false) {
    const st = getDocState(file);
    const ed = getEditorEl(mountEl);
    if (!ed) return;
    const run = () => {
      const cur = getCleanEditorHtml(ed);
      if (cur !== st.lastHtml) {
        st.undoStack.push(cur);
        if (st.undoStack.length > 60) st.undoStack.shift();
        st.redoStack = [];
        st.lastHtml = cur;
      }
    };
    if (immediate) { clearTimeout(st.snapTimer); run(); }
    else { clearTimeout(st.snapTimer); st.snapTimer = setTimeout(run, 420); }
  }

  function syncFromDom(file, mountEl) {
    const st = getDocState(file);
    const ed = getEditorEl(mountEl);
    if (!ed || !file) return;
    file.wordData.html = getCleanEditorHtml(ed);
    file.updatedAt = Date.now();
    A().scheduleSave(file);
    updateStatsBar(file);
    if (st.showOutline) refreshOutline(file, mountEl);
    if (st.typewriterMode) applyTypewriterFocus(file, mountEl);
    syncZoomSpacer(file, mountEl);
  }

  function undo(file, mountEl) {
    const st = getDocState(file);
    const ed = getEditorEl(mountEl);
    if (!ed || st.undoStack.length <= 1) return;
    if (CB()) CB().hidePasteOptionsPill();
    st.redoStack.push(st.undoStack.pop());
    const prev = st.undoStack[st.undoStack.length - 1];
    ed.innerHTML = prev; st.lastHtml = prev; syncFromDom(file, mountEl);
  }

  function redo(file, mountEl) {
    const st = getDocState(file);
    const ed = getEditorEl(mountEl);
    if (!ed || !st.redoStack.length) return;
    const next = st.redoStack.pop();
    st.undoStack.push(next);
    ed.innerHTML = next; st.lastHtml = next; syncFromDom(file, mountEl);
  }

  function exec(cmd, value, file, mountEl) {
    restoreSelection(file, mountEl);
    try { document.execCommand(cmd, false, value); } catch (_) {}
    saveSelection(file, mountEl);
    pushSnapshot(file, mountEl, true);
    syncFromDom(file, mountEl);
  }

  function insertHtmlAtCursor(html, file, mountEl) {
    restoreSelection(file, mountEl);
    const ed = getEditorEl(mountEl);
    if (!ed) return;
    try {
      if (!document.execCommand('insertHTML', false, html)) {
        ed.insertAdjacentHTML('beforeend', html);
      }
    } catch (_) {
      ed.insertAdjacentHTML('beforeend', html);
    }
    saveSelection(file, mountEl);
    pushSnapshot(file, mountEl, true);
    syncFromDom(file, mountEl);
  }

  function applyFontSizePt(pt, file, mountEl) {
    restoreSelection(file, mountEl);
    const ed = getEditorEl(mountEl);
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || !ed) return;
    const range = sel.getRangeAt(0);
    if (range.collapsed) {
      const span = document.createElement('span');
      span.style.fontSize = pt + 'pt'; span.innerHTML = '&#8203;';
      range.insertNode(span); range.setStart(span.firstChild, 1); range.collapse(true);
      sel.removeAllRanges(); sel.addRange(range);
    } else {
      document.execCommand('fontSize', false, '7');
      ed.querySelectorAll('font[size="7"]').forEach((f) => {
        const sp = document.createElement('span');
        sp.style.fontSize = pt + 'pt'; sp.innerHTML = f.innerHTML;
        f.parentNode.replaceChild(sp, f);
      });
    }
    saveSelection(file, mountEl); pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl);
  }

  function adjustFontSize(delta, file, mountEl) {
    restoreSelection(file, mountEl);
    const sel = window.getSelection();
    let cur = 14;
    if (sel && sel.anchorNode) {
      const el = sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement;
      if (el) { const px = parseFloat(window.getComputedStyle(el).fontSize); if (px) cur = Math.round(px * 0.75); }
    }
    applyFontSizePt(Math.max(8, Math.min(72, cur + delta)), file, mountEl);
  }

  function getCurrentBlock(mountEl) {
    const sel = window.getSelection();
    const ed = getEditorEl(mountEl);
    let node = sel && sel.anchorNode;
    while (node && node !== ed) {
      if (node.nodeType === 1 && ['P', 'DIV', 'H1', 'H2', 'H3', 'LI', 'BLOCKQUOTE', 'TABLE'].includes(node.tagName)) return node;
      node = node.parentNode;
    }
    return null;
  }

  /* ==================== TAB 1: WORD TYPESETTING ("DỌN DẸP VĂN BẢN") ==================== */
  function runTypesetOperation(op, file, mountEl) {
    const ed = getEditorEl(mountEl);
    if (!ed) return;
    S().recordAutoVersion(file, 'Trước khi dọn dẹp văn bản', true);
    let stats = [];

    const doBlankLines = () => {
      let removed = 0;
      const isEmptyBlk = (el) => {
        if (!el || el.nodeType !== 1) return false;
        if (!['P', 'DIV'].includes(el.tagName)) return false;
        if (el.classList.contains('page-break') || el.classList.contains('cover-block') || el.classList.contains('latex-math-node')) return false;
        if (el.querySelector('img, table, svg, .latex-math-node')) return false;
        return !(el.textContent || '').replace(/\u00A0|\u200B/g, '').trim();
      };
      const kids = Array.from(ed.children);
      for (let i = kids.length - 1; i >= 0; i--) {
        if (isEmptyBlk(kids[i]) && (i === 0 || isEmptyBlk(kids[i - 1]) || kids.length > 1)) {
          kids[i].remove();
          removed++;
        }
      }
      if (removed) stats.push(`xóa ${removed} dòng trống thừa`);
    };

    const doTrimSpaces = () => {
      let fixes = 0;
      const walker = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
      let n;
      while ((n = walker.nextNode())) {
        const p = n.parentElement;
        if (!p || p.closest('pre, code, .latex-math-node, .toc-block, .doc-footnotes-section')) continue;
        const orig = n.nodeValue;
        const next = orig.replace(/[ \t\u00A0]{2,}/g, ' ');
        if (next !== orig) { n.nodeValue = next; fixes++; }
      }
      ed.querySelectorAll('p, li, h1, h2, h3, blockquote').forEach((blk) => {
        if (blk.firstChild && blk.firstChild.nodeType === 3) {
          const t = blk.firstChild.nodeValue.replace(/^[ \t\u00A0]+/, '');
          if (t !== blk.firstChild.nodeValue) { blk.firstChild.nodeValue = t; fixes++; }
        }
        if (blk.lastChild && blk.lastChild.nodeType === 3) {
          const t = blk.lastChild.nodeValue.replace(/[ \t\u00A0]+$/, '');
          if (t !== blk.lastChild.nodeValue) { blk.lastChild.nodeValue = t; fixes++; }
        }
      });
      if (fixes) stats.push(`gọn ${fixes} khoảng trắng`);
    };

    const doIndentHalfInch = () => {
      let cnt = 0;
      ed.querySelectorAll('p').forEach((p) => {
        if (p.closest('table, .cover-block, .callout-box, .toc-block, .doc-footnotes-section')) return;
        const al = (p.style.textAlign || '').toLowerCase();
        if (al === 'center' || al === 'right') return;
        if (!(p.textContent || '').trim()) return;
        p.style.textIndent = '0.5in';
        cnt++;
      });
      if (cnt) stats.push(`thụt lề 0.5in cho ${cnt} đoạn`);
    };

    const doNormalizePunct = () => {
      let fixes = 0;
      const walker = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
      let n;
      while ((n = walker.nextNode())) {
        const p = n.parentElement;
        if (!p || p.closest('pre, code, a, .latex-math-node, .doc-fn-ref')) continue;
        const orig = n.nodeValue;
        if (/https?:\/\//i.test(orig)) continue;
        let s = orig;
        // Remove space before punctuation , . ; : ! ?
        s = s.replace(/[ \t]+([,.;:!?])/g, '$1');
        // Add single space after punctuation followed directly by a Unicode letter (preserve 3.14, 94,5, 08:30)
        s = s.replace(/([,.;:!?])(?=[A-Za-zÀ-ỹĐđ])/g, '$1 ');
        // Collapse double spaces
        s = s.replace(/[ \t]{2,}/g, ' ');
        if (s !== orig) { n.nodeValue = s; fixes++; }
      }
      if (fixes) stats.push(`chuẩn hóa dấu câu (${fixes} chỗ)`);
    };

    if (op === 'blank' || op === 'all') doBlankLines();
    if (op === 'spaces' || op === 'all') doTrimSpaces();
    if (op === 'indent' || op === 'all') doIndentHalfInch();
    if (op === 'punct' || op === 'all') doNormalizePunct();

    pushSnapshot(file, mountEl, true);
    syncFromDom(file, mountEl);
    A().toast(stats.length ? `✓ Đã dọn dẹp: ${stats.join(', ')}.` : 'Văn bản đã sạch và chuẩn bố cục!');
  }

  function showTypesetPopover(anchorEl, file, mountEl) {
    const old = document.getElementById('w-typeset-pop');
    if (old) { old.remove(); return; }
    const r = anchorEl.getBoundingClientRect();
    const pop = document.createElement('div');
    pop.id = 'w-typeset-pop';
    pop.className = 'typeset-popover';
    pop.innerHTML = `
      <button type="button" class="ts-all-btn" data-ts-op="all">${window.icon('sparkle', 15)}<span>Dọn dẹp toàn bộ (1 chạm)</span></button>
      <button type="button" data-ts-op="blank">${window.icon('typeset', 15)}<span>Xóa dòng trống thừa liên tiếp</span></button>
      <button type="button" data-ts-op="spaces">${window.icon('alignL', 15)}<span>Xóa khoảng trắng thừa đầu/cuối câu</span></button>
      <button type="button" data-ts-op="indent">${window.icon('indent', 15)}<span>Tự động thụt lề đầu dòng (0.5 in)</span></button>
      <button type="button" data-ts-op="punct">${window.icon('check', 15)}<span>Chuẩn hóa dấu câu (chấm, phẩy...)</span></button>
    `;
    document.body.appendChild(pop);
    pop.style.left = Math.max(8, Math.min(window.innerWidth - 300, r.left)) + 'px';
    pop.style.top = (r.bottom + 6) + 'px';
    pop.querySelectorAll('button').forEach((b) => {
      b.onpointerdown = (e) => { e.preventDefault(); e.stopPropagation(); };
      b.onclick = () => {
        runTypesetOperation(b.dataset.tsOp, file, mountEl);
        pop.remove();
      };
    });
    setTimeout(() => {
      const close = (ev) => {
        if (!pop.contains(ev.target) && !anchorEl.contains(ev.target)) {
          pop.remove();
          document.removeEventListener('pointerdown', close);
        }
      };
      document.addEventListener('pointerdown', close);
    }, 10);
  }

  /* ==================== TAB 1: FORMAT PAINTER (1x / 2x LOCK) ==================== */
  function capturePainterStyle(file, mountEl) {
    restoreSelection(file, mountEl);
    const sel = window.getSelection();
    if (!sel || !sel.anchorNode) return null;
    const el = sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement;
    if (!el) return null;
    const cs = window.getComputedStyle(el);
    return {
      inline: {
        fontFamily: cs.fontFamily,
        fontSize: cs.fontSize,
        fontWeight: cs.fontWeight,
        fontStyle: cs.fontStyle,
        textDecorationLine: cs.textDecorationLine === 'none' ? '' : cs.textDecorationLine,
        color: cs.color,
        backgroundColor: cs.backgroundColor === 'rgba(0, 0, 0, 0)' ? '' : cs.backgroundColor
      },
      block: {
        textAlign: cs.textAlign,
        lineHeight: cs.lineHeight,
        textIndent: cs.textIndent !== '0px' ? cs.textIndent : ''
      }
    };
  }

  function armFormatPainter(lockContinuous, file, mountEl) {
    const st = getDocState(file);
    if (st.painterStyle && ((lockContinuous && st.painterLocked) || (!lockContinuous && !st.painterLocked))) {
      st.painterStyle = null;
      st.painterLocked = false;
      A().render();
      A().toast('Đã tắt Chổi định dạng.');
      return;
    }
    const styleObj = capturePainterStyle(file, mountEl);
    if (!styleObj) { A().toast('Hãy đặt con trỏ vào đoạn mẫu cần sao chép định dạng.'); return; }
    st.painterStyle = styleObj;
    st.painterLocked = !!lockContinuous;
    A().render();
    A().toast(lockContinuous
      ? 'Đã khóa Chổi định dạng (Nhấp đúp) — Bôi đen liên tục các đoạn muốn áp dụng, bấm lại hoặc Esc để tắt.'
      : 'Đã sao chép định dạng — Bôi đen hoặc nhấp vào đoạn tiếp theo để áp dụng 1 lần.');
  }

  function cancelFormatPainter() {
    let changed = false;
    fileStates.forEach((st) => {
      if (st.painterStyle) { st.painterStyle = null; st.painterLocked = false; changed = true; }
    });
    if (changed) A().render();
  }

  /* ==================== TAB 5: TRACK CHANGES ==================== */
  function acceptOrRejectAllChanges(mode, file, mountEl) {
    const ed = getEditorEl(mountEl);
    if (!ed) return;
    const insList = Array.from(ed.querySelectorAll('ins.tc-ins'));
    const delList = Array.from(ed.querySelectorAll('del.tc-del'));
    if (!insList.length && !delList.length) {
      A().toast('Không có thay đổi nào đang chờ duyệt.');
      return;
    }
    S().recordAutoVersion(file, mode === 'accept' ? 'Trước khi chấp nhận thay đổi' : 'Trước khi từ chối thay đổi', true);

    if (mode === 'accept') {
      insList.forEach((el) => {
        const frag = document.createDocumentFragment();
        while (el.firstChild) frag.appendChild(el.firstChild);
        el.replaceWith(frag);
      });
      delList.forEach((el) => el.remove());
      A().toast(`✓ Đã chấp nhận ${insList.length + delList.length} thay đổi.`);
    } else {
      insList.forEach((el) => el.remove());
      delList.forEach((el) => {
        const frag = document.createDocumentFragment();
        while (el.firstChild) frag.appendChild(el.firstChild);
        el.replaceWith(frag);
      });
      A().toast(`↺ Đã từ chối ${insList.length + delList.length} thay đổi và khôi phục bản gốc.`);
    }
    pushSnapshot(file, mountEl, true);
    syncFromDom(file, mountEl);
  }

  function handleTrackChangesBeforeInput(e, file, mountEl) {
    const st = getDocState(file);
    if (!st.trackChanges) return;
    const type = e.inputType || '';
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return;
    const range = sel.getRangeAt(0);

    if (type === 'insertText' || type === 'insertFromPaste') {
      const txt = type === 'insertText' ? (e.data || '') : (e.dataTransfer ? e.dataTransfer.getData('text/plain') : '');
      if (!txt) return;
      const ancestor = range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement;
      if (ancestor && ancestor.closest('ins.tc-ins')) {
        // Already typing inside an active <ins> tag -> let browser insert naturally
        return;
      }
      e.preventDefault();
      if (!range.collapsed) {
        const oldText = range.toString();
        const delNode = document.createElement('del');
        delNode.className = 'tc-del';
        delNode.setAttribute('contenteditable', 'false');
        delNode.textContent = oldText;
        range.deleteContents();
        range.insertNode(delNode);
        range.setStartAfter(delNode);
        range.collapse(true);
      }
      const ins = document.createElement('ins');
      ins.className = 'tc-ins';
      ins.textContent = txt;
      range.insertNode(ins);
      range.setStartAfter(ins.firstChild || ins);
      range.collapse(true);
      sel.removeAllRanges();
      sel.addRange(range);
      pushSnapshot(file, mountEl, true);
      syncFromDom(file, mountEl);
      return;
    }

    if (type === 'deleteContentBackward' || type === 'deleteContentForward' || type === 'deleteByCut') {
      const ancestor = range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement;
      if (ancestor && ancestor.closest('ins.tc-ins') && range.collapsed) {
        // Deleting inside newly inserted <ins> is normal backspace
        return;
      }
      if (!range.collapsed) {
        e.preventDefault();
        const txt = range.toString();
        const delNode = document.createElement('del');
        delNode.className = 'tc-del';
        delNode.setAttribute('contenteditable', 'false');
        delNode.textContent = txt;
        range.deleteContents();
        range.insertNode(delNode);
        range.setStartAfter(delNode);
        range.collapse(true);
        sel.removeAllRanges();
        sel.addRange(range);
        pushSnapshot(file, mountEl, true);
        syncFromDom(file, mountEl);
        return;
      }
      // Collapsed single-char backspace over normal text
      if (range.startContainer.nodeType === 3) {
        const tNode = range.startContainer;
        const off = range.startOffset;
        if (type === 'deleteContentBackward' && off > 0) {
          e.preventDefault();
          const ch = tNode.nodeValue[off - 1];
          range.setStart(tNode, off - 1);
          range.setEnd(tNode, off);
          const delNode = document.createElement('del');
          delNode.className = 'tc-del';
          delNode.setAttribute('contenteditable', 'false');
          delNode.textContent = ch;
          range.deleteContents();
          range.insertNode(delNode);
          range.setStartBefore(delNode);
          range.collapse(true);
          sel.removeAllRanges();
          sel.addRange(range);
          pushSnapshot(file, mountEl, true);
          syncFromDom(file, mountEl);
        } else if (type === 'deleteContentForward' && off < tNode.nodeValue.length) {
          e.preventDefault();
          const ch = tNode.nodeValue[off];
          range.setStart(tNode, off);
          range.setEnd(tNode, off + 1);
          const delNode = document.createElement('del');
          delNode.className = 'tc-del';
          delNode.setAttribute('contenteditable', 'false');
          delNode.textContent = ch;
          range.deleteContents();
          range.insertNode(delNode);
          range.setStartAfter(delNode);
          range.collapse(true);
          sel.removeAllRanges();
          sel.addRange(range);
          pushSnapshot(file, mountEl, true);
          syncFromDom(file, mountEl);
        }
      }
    }
  }

  /* ==================== FOCUS / TYPEWRITER MODE ==================== */
  function applyTypewriterFocus(file, mountEl) {
    const st = getDocState(file);
    if (!st.typewriterMode || !mountEl) return;
    const ed = getEditorEl(mountEl);
    const scroller = mountEl.querySelector('.word-scroller');
    if (!ed || !scroller) return;

    ed.querySelectorAll('.tw-focus-block').forEach((n) => n.classList.remove('tw-focus-block'));
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return;

    let topChild = sel.anchorNode;
    while (topChild && topChild.parentNode !== ed && topChild !== ed) {
      topChild = topChild.parentNode;
    }
    if (topChild && topChild !== ed && topChild.nodeType === 1) {
      topChild.classList.add('tw-focus-block');
    }

    const r = sel.getRangeAt(0).getBoundingClientRect();
    if (r && (r.height > 0 || r.top > 0)) {
      const sr = scroller.getBoundingClientRect();
      const targetY = sr.top + sr.height * 0.46;
      const delta = r.top - targetY;
      if (Math.abs(delta) > 22) {
        scroller.scrollTop += delta;
      }
    }
  }

  /* ==================== INLINE CURSOR "GEHIHI AI PROMPT" (CTRLx2 / /ai) ==================== */
  function markdownWithLatexToHtml(raw) {
    const src = String(raw || '').replace(/\r\n/g, '\n');
    const tokens = [];
    // Extract $$...$$ block math first
    let work = src.replace(/\$\$([\s\S]+?)\$\$/g, (_, tex) => {
      const idx = tokens.push({ disp: true, tex: tex.trim() }) - 1;
      return `\n__LATEX_TOK_${idx}__\n`;
    });
    // Extract inline $...$
    work = work.replace(/\$([^$\n]+?)\$/g, (_, tex) => {
      const idx = tokens.push({ disp: false, tex: tex.trim() }) - 1;
      return `__LATEX_TOK_${idx}__`;
    });

    const formatInline = (s) => {
      let out = S().escHtml(s)
        .replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>')
        .replace(/\*([^*]+)\*/g, '<em>$1</em>')
        .replace(/`([^`]+)`/g, '<code style="background:#F1F5F9;padding:1px 4px;border-radius:4px;">$1</code>');
      out = out.replace(/__LATEX_TOK_(\d+)__/g, (_, i) => {
        const tok = tokens[Number(i)];
        return tok ? Lx().renderHtml(tok.tex, tok.disp) : '';
      });
      return out;
    };

    const lines = work.split('\n');
    const htmlParts = [];
    let inList = false;
    const closeList = () => { if (inList) { htmlParts.push('</ul>'); inList = false; } };

    lines.forEach((line) => {
      const t = line.trim();
      if (!t) { closeList(); return; }
      const soloTok = t.match(/^__LATEX_TOK_(\d+)__$/);
      if (soloTok && tokens[Number(soloTok[1])] && tokens[Number(soloTok[1])].disp) {
        closeList();
        htmlParts.push(Lx().renderHtml(tokens[Number(soloTok[1])].tex, true));
        return;
      }
      const hm = t.match(/^(#{1,3})\s+(.*)$/);
      if (hm) { closeList(); htmlParts.push(`<h${hm[1].length}>${formatInline(hm[2])}</h${hm[1].length}>`); return; }
      const lm = t.match(/^[-*+]\s+(.*)$/);
      if (lm) { if (!inList) { htmlParts.push('<ul>'); inList = true; } htmlParts.push(`<li>${formatInline(lm[1])}</li>`); return; }
      closeList();
      htmlParts.push(`<p>${formatInline(t)}</p>`);
    });
    closeList();
    return htmlParts.join('') || '<p><br></p>';
  }

  function getCaretRect(ed) {
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      const r = sel.getRangeAt(0).cloneRange();
      r.collapse(true);
      let rect = r.getBoundingClientRect();
      if (!rect || (rect.width === 0 && rect.height === 0 && rect.top === 0)) {
        const marker = document.createElement('span');
        marker.textContent = '\u200B';
        try {
          r.insertNode(marker);
          rect = marker.getBoundingClientRect();
          marker.remove();
        } catch (_) {}
      }
      if (rect && rect.top > 0) return rect;
    }
    const er = ed ? ed.getBoundingClientRect() : { left: 160, top: 200, bottom: 224 };
    return { left: er.left + 40, top: er.top + 80, bottom: er.top + 104 };
  }

  function openInlineAiPrompt(file, mountEl) {
    const old = document.getElementById('gehihi-inline-ai-bar');
    if (old) old.remove();
    hideFloatingToolbar();
    const ed = getEditorEl(mountEl);
    if (!ed) return;
    saveSelection(file, mountEl);

    const selObj = window.getSelection();
    const selectedText = selObj && !selObj.isCollapsed ? selObj.toString().trim() : '';
    const caretRect = getCaretRect(ed);

    // Gather text preceding cursor for context
    let precedingText = '';
    try {
      const st = getDocState(file);
      if (st.savedRange) {
        const pre = document.createRange();
        pre.selectNodeContents(ed);
        pre.setEnd(st.savedRange.startContainer, st.savedRange.startOffset);
        precedingText = pre.toString().slice(-4000);
      } else {
        precedingText = (ed.innerText || '').slice(-3000);
      }
    } catch (_) {}

    const bar = document.createElement('div');
    bar.id = 'gehihi-inline-ai-bar';
    bar.innerHTML = `
      <div class="inline-ai-head">
        <span style="display:inline-flex;align-items:center;gap:6px;">${window.icon('ai', 15)} Gehihi AI Prompt</span>
        <span style="font-size:10.5px;color:var(--text-muted);font-weight:500;">Ctrl×2 hoặc /ai • Esc để đóng</span>
      </div>
      <div class="inline-ai-row">
        <input type="text" id="gehihi-ai-inp" placeholder="Ra lệnh: Viết tiếp đoạn này, Lập dàn ý, Giải bài toán trên, Tóm tắt...">
        <button type="button" class="btn btn-primary btn-sm" id="gehihi-ai-send" style="height:34px;">Gửi</button>
        <button type="button" class="btn btn-sm btn-danger" id="gehihi-ai-stop" style="display:none;height:34px;">Hủy</button>
        <button type="button" class="icon-act" id="gehihi-ai-close" style="width:28px;height:28px;">${window.icon('close', 14)}</button>
      </div>
      <div class="inline-ai-chips">
        ${['Viết tiếp đoạn này', 'Lập dàn ý', 'Giải bài toán trên', 'Tóm tắt'].map((lbl) => `<button type="button" class="inline-ai-chip" data-ai-chip="${lbl}">${lbl}</button>`).join('')}
      </div>
      <div class="inline-ai-status" id="gehihi-ai-status" style="display:none;"></div>
    `;
    document.body.appendChild(bar);

    const bw = Math.min(500, window.innerWidth - 24);
    const left = Math.max(12, Math.min(window.innerWidth - bw - 12, caretRect.left));
    const top = Math.max(52, Math.min(window.innerHeight - 175, caretRect.bottom + 8));
    bar.style.left = left + 'px';
    bar.style.top = top + 'px';

    const inp = bar.querySelector('#gehihi-ai-inp');
    const sendBtn = bar.querySelector('#gehihi-ai-send');
    const stopBtn = bar.querySelector('#gehihi-ai-stop');
    const statusEl = bar.querySelector('#gehihi-ai-status');
    let pendingReqId = null;

    setTimeout(() => inp.focus(), 20);

    const closeBar = () => {
      if (pendingReqId) G().cancelRequest(pendingReqId);
      bar.remove();
    };
    bar.querySelector('#gehihi-ai-close').onclick = closeBar;
    stopBtn.onclick = () => { if (pendingReqId) G().cancelRequest(pendingReqId); };

    const executePrompt = async (cmdText) => {
      const instruction = String(cmdText || inp.value || '').trim();
      if (!instruction) { inp.focus(); return; }
      if (!G().isConfigured()) {
        statusEl.style.display = 'flex';
        statusEl.className = 'inline-ai-status ai-status-banner warn';
        statusEl.innerHTML = `<span>Chưa nhập Gemini API Key.</span><button type="button" class="btn btn-sm btn-primary" id="inl-open-cfg">Cài đặt</button>`;
        statusEl.querySelector('#inl-open-cfg').onclick = () => { closeBar(); A().openAiSettingsModal(); };
        return;
      }

      sendBtn.disabled = true;
      inp.disabled = true;
      stopBtn.style.display = 'inline-flex';
      statusEl.style.display = 'flex';
      statusEl.className = 'inline-ai-status ai-status-banner loading';
      statusEl.innerHTML = `<span class="ai-spinner"></span><span>Gehihi AI đang soạn nội dung tại con trỏ...</span>`;

      try {
        const res = await G().runInlineCursorPrompt({
          instruction,
          precedingText,
          selectedText,
          docTitle: file.title,
          onCancelReady: (id) => { pendingReqId = id; }
        });
        S().recordAutoVersion(file, 'Trước khi Gehihi AI Prompt chèn', true);
        const outHtml = markdownWithLatexToHtml(res.text);
        closeBar();
        insertHtmlAtCursor(outHtml, file, mountEl);
        A().toast(`✓ Gehihi AI đã chèn nội dung (${res.latencyMs}ms).`);
      } catch (err) {
        sendBtn.disabled = false;
        inp.disabled = false;
        stopBtn.style.display = 'none';
        if (err && err.code === 'ABORTED') {
          statusEl.className = 'inline-ai-status ai-status-banner loading';
          statusEl.textContent = 'Đã hủy yêu cầu AI.';
        } else {
          statusEl.className = `inline-ai-status ai-status-banner ${err && err.code === 'RATE_LIMIT_429' ? 'warn' : 'err'}`;
          statusEl.textContent = (err && err.userMessage) || 'Không thể gọi Gemini API.';
        }
      } finally {
        pendingReqId = null;
      }
    };

    sendBtn.onclick = () => executePrompt(inp.value);
    bar.querySelectorAll('[data-ai-chip]').forEach((chip) => {
      chip.onclick = () => { inp.value = chip.dataset.aiChip; executePrompt(chip.dataset.aiChip); };
    });
    inp.onkeydown = (e) => {
      if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); executePrompt(inp.value); }
      else if (e.key === 'Escape') { e.preventDefault(); closeBar(); }
    };
  }

  function tryTriggerSlashAi(ed, file, mountEl) {
    const sel = window.getSelection();
    if (!sel || !sel.isCollapsed || !sel.rangeCount) return false;
    const node = sel.anchorNode;
    if (!node || node.nodeType !== 3) return false;
    const txt = (node.nodeValue || '').replace(/\u200B|\u00A0/g, ' ').trim();
    if (txt.toLowerCase() !== '/ai') return false;
    let blk = node.parentElement;
    if (blk && blk !== ed && (blk.textContent || '').replace(/\u200B|\u00A0/g, ' ').trim().toLowerCase() === '/ai') {
      blk.innerHTML = '<br>';
      const r = document.createRange();
      r.setStart(blk, 0);
      r.collapse(true);
      sel.removeAllRanges();
      sel.addRange(r);
      saveSelection(file, mountEl);
      openInlineAiPrompt(file, mountEl);
      return true;
    }
    return false;
  }

  /* ==================== FLOATING MINI TOOLBAR & GEMINI AI WORKFLOW ==================== */
  function hideFloatingToolbar() {
    const oldBar = document.getElementById('floating-mini-toolbar');
    if (oldBar) oldBar.remove();
    const oldPop = document.getElementById('fmt-ai-popover');
    if (oldPop) oldPop.remove();
  }

  function maybeShowFloatingToolbar(file, mountEl) {
    const ed = getEditorEl(mountEl);
    if (!ed) return;
    const sel = window.getSelection();
    if (!sel || sel.isCollapsed || !sel.rangeCount) { hideFloatingToolbar(); return; }
    const text = sel.toString().trim();
    if (!text) { hideFloatingToolbar(); return; }
    const range = sel.getRangeAt(0);
    if (!ed.contains(range.commonAncestorContainer)) { hideFloatingToolbar(); return; }
    saveSelection(file, mountEl);

    const rect = range.getBoundingClientRect();
    if (!rect || (rect.width === 0 && rect.height === 0)) return;

    hideFloatingToolbar();
    const bar = document.createElement('div');
    bar.className = 'floating-mini-toolbar';
    bar.id = 'floating-mini-toolbar';
    bar.innerHTML = `
      <button type="button" class="fmt-ai-trigger" id="fmt-btn-ai">${window.icon('ai', 14)}<span>AI ▾</span></button>
      <span class="fmt-sep"></span>
      <button type="button" data-fmt-cmd="bold" title="Đậm"><b>B</b></button>
      <button type="button" data-fmt-cmd="italic" title="Nghiêng"><i>I</i></button>
      <button type="button" data-fmt-cmd="underline" title="Gạch chân"><u>U</u></button>
      <button type="button" data-fmt-cmd="strikeThrough" title="Gạch ngang"><s>S</s></button>
      <button type="button" data-fmt-hi="#FEF08A" title="Tô sáng vàng"><span style="background:#FEF08A;color:#111;padding:0 4px;border-radius:3px;font-weight:700;">ab</span></button>
      <span class="fmt-sep"></span>
      <button type="button" data-fmt-blk="H1" title="Heading 1"><b>H1</b></button>
      <button type="button" data-fmt-blk="H2" title="Heading 2"><b>H2</b></button>
      <button type="button" data-fmt-latex="1" title="Chuyển thành LaTeX (KaTeX)">∑x²</button>
      <button type="button" data-fmt-comment="1" title="Bình luận">${window.icon('comment', 14)}</button>
    `;
    document.body.appendChild(bar);

    const bw = bar.offsetWidth || 380;
    const left = Math.max(8, Math.min(window.innerWidth - bw - 8, rect.left + rect.width / 2 - bw / 2));
    const top = rect.top > 92 ? (rect.top - 46) : (rect.bottom + 10);
    bar.style.left = left + 'px';
    bar.style.top = Math.max(46, Math.min(window.innerHeight - 54, top)) + 'px';

    bar.querySelectorAll('button').forEach((b) => {
      b.onpointerdown = (e) => { e.preventDefault(); e.stopPropagation(); };
    });
    bar.querySelectorAll('[data-fmt-cmd]').forEach((b) => { b.onclick = () => exec(b.dataset.fmtCmd, null, file, mountEl); });
    bar.querySelectorAll('[data-fmt-hi]').forEach((b) => { b.onclick = () => { exec('hiliteColor', b.dataset.fmtHi, file, mountEl); hideFloatingToolbar(); }; });
    bar.querySelectorAll('[data-fmt-blk]').forEach((b) => { b.onclick = () => { exec('formatBlock', b.dataset.fmtBlk, file, mountEl); hideFloatingToolbar(); }; });
    bar.querySelector('[data-fmt-latex]').onclick = () => {
      hideFloatingToolbar();
      Lx().openEditorModal({
        initialLatex: text,
        initialDisplay: false,
        onInsert: (tex, disp) => insertHtmlAtCursor(Lx().renderHtml(tex, disp) + '&nbsp;', file, mountEl)
      });
    };
    bar.querySelector('[data-fmt-comment]').onclick = () => { hideFloatingToolbar(); promptAddComment(file, mountEl, text); };
    bar.querySelector('#fmt-btn-ai').onclick = () => showAiSubPopover(bar.querySelector('#fmt-btn-ai'), text, file, mountEl);
  }

  function showAiSubPopover(anchorBtn, selectedText, file, mountEl) {
    const old = document.getElementById('fmt-ai-popover');
    if (old) { old.remove(); return; }
    const r = anchorBtn.getBoundingClientRect();
    const pop = document.createElement('div');
    pop.className = 'fmt-ai-popover';
    pop.id = 'fmt-ai-popover';
    pop.innerHTML = AI_TASKS.map((t) => `
      <button type="button" data-ai-task="${t.id}">${window.icon(t.id === 'latex' ? 'latex' : 'ai', 15)}<span>${t.label}</span></button>
    `).join('') + `
      <div class="ctx-sep"></div>
      <button type="button" data-ai-inline="1">${window.icon('sparkle', 14)}<span>Gehihi AI Prompt tại con trỏ (Ctrl×2)</span></button>
      <button type="button" data-ai-cfg="1">${window.icon('key', 14)}<span>Cài đặt Gemini API...</span></button>
    `;
    document.body.appendChild(pop);
    pop.style.left = Math.max(8, Math.min(window.innerWidth - 255, r.left)) + 'px';
    pop.style.top = Math.min(window.innerHeight - 290, r.bottom + 6) + 'px';

    pop.querySelectorAll('button').forEach((b) => { b.onpointerdown = (e) => { e.preventDefault(); e.stopPropagation(); }; });
    pop.querySelectorAll('[data-ai-task]').forEach((b) => {
      b.onclick = () => { const task = b.dataset.aiTask; hideFloatingToolbar(); openDocAiPreviewModal({ task, selectedText, file, mountEl }); };
    });
    pop.querySelector('[data-ai-inline]').onclick = () => { hideFloatingToolbar(); openInlineAiPrompt(file, mountEl); };
    pop.querySelector('[data-ai-cfg]').onclick = () => { hideFloatingToolbar(); A().openAiSettingsModal(); };
  }

  function openDocAiPreviewModal({ task, selectedText, file, mountEl }) {
    const st = getDocState(file);
    let text = String(selectedText || '').trim();
    if (!text) {
      restoreSelection(file, mountEl);
      const sel = window.getSelection();
      text = sel ? sel.toString().trim() : '';
    }
    if (!text) { A().toast('Hãy bôi đen một đoạn văn bản trước khi dùng AI.'); return; }

    const taskMeta = AI_TASKS.find((t) => t.id === task) || AI_TASKS[0];
    let pendingReqId = null;

    A().showModal({
      title: `✨ Gemini AI — ${taskMeta.label}`,
      wide: true,
      hideConfirm: true,
      body: `
        <div class="form-row">
          <label>Đoạn văn bản đang chọn</label>
          <div style="max-height:90px;overflow-y:auto;padding:8px 10px;border-radius:7px;background:var(--bg-chrome);font-size:12px;color:var(--text-secondary);">${S().escHtml(text)}</div>
        </div>
        <div style="display:flex;gap:6px;flex-wrap:wrap;">
          ${AI_TASKS.map((t) => `<button type="button" class="btn btn-sm ${t.id === task ? 'btn-primary' : ''}" data-switch-ai="${t.id}">${t.label}</button>`).join('')}
        </div>
        <div id="doc-ai-state-area"></div>
        <div id="doc-ai-output-wrap" style="display:none;flex-direction:column;gap:8px;">
          <label style="font-size:12px;font-weight:600;color:var(--text-secondary);">Kết quả xem trước (có thể chỉnh lại trước khi chèn)</label>
          <textarea id="doc-ai-textarea" rows="5" style="padding:10px;border:1px solid var(--border);border-radius:8px;background:var(--bg-surface);color:var(--text);font-size:13px;line-height:1.5;"></textarea>
          <div id="doc-ai-latex-preview" style="display:none;padding:12px;border:1px solid var(--border);border-radius:8px;background:#FFFFFF;color:#0F172A;justify-content:center;overflow-x:auto;"></div>
          <div style="display:flex;gap:8px;justify-content:flex-end;flex-wrap:wrap;margin-top:4px;">
            <button type="button" class="btn" id="doc-ai-retry">↻ Tạo lại</button>
            <button type="button" class="btn" id="doc-ai-below">Chèn bên dưới</button>
            <button type="button" class="btn btn-primary" id="doc-ai-replace">Chèn thay thế</button>
          </div>
        </div>
      `,
      onOpen: (box, close) => {
        let curTask = task;
        const stateArea = box.querySelector('#doc-ai-state-area');
        const outWrap = box.querySelector('#doc-ai-output-wrap');
        const outArea = box.querySelector('#doc-ai-textarea');
        const lxPrev = box.querySelector('#doc-ai-latex-preview');

        const runQuery = async () => {
          outWrap.style.display = 'none';
          if (!G().isConfigured()) {
            stateArea.innerHTML = `<div class="ai-status-banner warn"><div><strong>Chưa cấu hình Gemini API Key:</strong> Nhập API Key miễn phí từ Google AI Studio.</div><button type="button" class="btn btn-sm btn-primary" id="doc-ai-go-cfg">Cài đặt Gemini API</button></div>`;
            stateArea.querySelector('#doc-ai-go-cfg').onclick = () => { close(); A().openAiSettingsModal(); };
            return;
          }
          stateArea.innerHTML = `<div class="ai-status-banner loading"><div style="display:flex;align-items:center;gap:9px;"><span class="ai-spinner"></span><span>Gemini đang xử lý yêu cầu "${S().escHtml((AI_TASKS.find((x) => x.id === curTask) || {}).label)}"...</span></div><button type="button" class="btn btn-sm btn-danger" id="doc-ai-cancel">Hủy</button></div>`;
          stateArea.querySelector('#doc-ai-cancel').onclick = () => { if (pendingReqId) G().cancelRequest(pendingReqId); };

          try {
            const res = await G().runDocAiTask({ task: curTask, text, onCancelReady: (id) => { pendingReqId = id; } });
            stateArea.innerHTML = `<div class="ai-status-banner ok"><span>✓ Hoàn tất bởi <b>${S().escHtml(res.model)}</b> (${res.latencyMs}ms)</span></div>`;
            outWrap.style.display = 'flex';
            outArea.value = res.text;
            if (curTask === 'latex') {
              lxPrev.style.display = 'flex';
              lxPrev.innerHTML = Lx().renderHtml(outArea.value, true);
              outArea.oninput = () => { lxPrev.innerHTML = Lx().renderHtml(outArea.value, true); };
            } else {
              lxPrev.style.display = 'none';
              outArea.oninput = null;
            }
          } catch (err) {
            if (err && err.code === 'ABORTED') {
              stateArea.innerHTML = `<div class="ai-status-banner loading"><span>Đã hủy yêu cầu AI.</span><button type="button" class="btn btn-sm" id="doc-ai-err-retry">Thử lại</button></div>`;
            } else {
              const is429 = err && err.code === 'RATE_LIMIT_429';
              stateArea.innerHTML = `<div class="ai-status-banner ${is429 ? 'warn' : 'err'}"><div style="flex:1;">${S().escHtml((err && err.userMessage) || 'Lỗi kết nối AI')}</div><div style="display:flex;gap:6px;">${err && err.code === 'INVALID_KEY' ? '<button type="button" class="btn btn-sm" id="doc-ai-fix-key">Đổi Key</button>' : ''}<button type="button" class="btn btn-sm btn-primary" id="doc-ai-err-retry">Thử lại (Retry)</button></div></div>`;
              const fk = stateArea.querySelector('#doc-ai-fix-key');
              if (fk) fk.onclick = () => { close(); A().openAiSettingsModal(); };
            }
            const rt = stateArea.querySelector('#doc-ai-err-retry');
            if (rt) rt.onclick = runQuery;
          } finally { pendingReqId = null; }
        };

        box.querySelectorAll('[data-switch-ai]').forEach((b) => {
          b.onclick = () => {
            if (pendingReqId) G().cancelRequest(pendingReqId);
            curTask = b.dataset.switchAi;
            box.querySelectorAll('[data-switch-ai]').forEach((x) => x.classList.toggle('btn-primary', x.dataset.switchAi === curTask));
            runQuery();
          };
        });
        box.querySelector('#doc-ai-retry').onclick = runQuery;
        const buildInsertHtml = () => {
          const val = outArea.value.trim();
          if (curTask === 'latex') return Lx().renderHtml(val, true) + '<p><br></p>';
          return val.split(/\n{2,}/).map((p) => `<p>${S().escHtml(p).replace(/\n/g, '<br>')}</p>`).join('');
        };
        box.querySelector('#doc-ai-replace').onclick = () => {
          S().recordAutoVersion(file, 'Trước khi AI thay thế', true);
          restoreSelection(file, mountEl);
          insertHtmlAtCursor(buildInsertHtml(), file, mountEl);
          close();
          A().toast('Đã chèn thay thế bằng kết quả Gemini AI.');
        };
        box.querySelector('#doc-ai-below').onclick = () => {
          if (st.savedRange) st.savedRange.collapse(false);
          restoreSelection(file, mountEl);
          insertHtmlAtCursor('<br>' + buildInsertHtml(), file, mountEl);
          close();
          A().toast('Đã chèn kết quả AI bên dưới đoạn gốc.');
        };
        runQuery();
      }
    });
  }

  /* ==================== STATS, OUTLINE, LINKED TOC & FOOTNOTES ==================== */
  function countStats(file) {
    const wd = file.wordData || S().defaultWordData();
    const txt = S().stripTags(wd.html);
    const words = txt ? txt.split(/\s+/).filter(Boolean).length : 0;
    const chars = txt.length;
    const charsNoSpace = txt.replace(/\s+/g, '').length;
    const tmp = document.createElement('div'); tmp.innerHTML = wd.html || '';
    const paragraphs = Math.max(1, tmp.querySelectorAll('p,h1,h2,h3,li,blockquote').length);
    const tables = tmp.querySelectorAll('table:not(.lx-mat-table)').length;
    const images = tmp.querySelectorAll('img').length;
    const formulas = tmp.querySelectorAll('.latex-math-node,.equation-block').length;
    const pages = Math.max(1, Math.max(tmp.querySelectorAll('.page-break').length + 1, Math.ceil(words / 380)));
    const readMin = Math.max(1, Math.ceil(words / 200));
    return { words, chars, charsNoSpace, paragraphs, tables, images, formulas, pages, readMin };
  }

  function updateStatsBar(file) {
    const el = document.getElementById('status-stats-left');
    if (!el || !file) return;
    const st = countStats(file);
    el.innerHTML = `<span>Trang 1/${st.pages}</span><span>•</span><span>${st.words} từ</span><span>•</span><span>${st.chars} ký tự</span>`;
  }

  function openWordCountModal(file, mountEl) {
    if (!file) return;
    const s = countStats(file);
    const sel = window.getSelection();
    const selTxt = sel && !sel.isCollapsed ? sel.toString().trim() : '';
    const selWords = selTxt ? selTxt.split(/\s+/).filter(Boolean).length : 0;
    A().showModal({
      title: 'Thống kê tài liệu (Word Count)',
      body: `${selWords ? `<div style="padding:8px 11px;border-radius:7px;background:var(--accent-light);color:var(--accent);font-size:12.5px;font-weight:600;">Đang chọn: ${selWords} từ • ${selTxt.length} ký tự</div>` : ''}
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:9px;font-size:13px;">
          <div class="bs-card" style="margin:0;"><strong>Số từ:</strong> ${s.words.toLocaleString('vi-VN')}</div>
          <div class="bs-card" style="margin:0;"><strong>Số trang ước tính:</strong> ${s.pages}</div>
          <div class="bs-card" style="margin:0;"><strong>Ký tự (có khoảng trắng):</strong> ${s.chars.toLocaleString('vi-VN')}</div>
          <div class="bs-card" style="margin:0;"><strong>Ký tự (không khoảng trắng):</strong> ${s.charsNoSpace.toLocaleString('vi-VN')}</div>
          <div class="bs-card" style="margin:0;"><strong>Số đoạn văn:</strong> ${s.paragraphs}</div>
          <div class="bs-card" style="margin:0;"><strong>Thời gian đọc:</strong> ~${s.readMin} phút</div>
          <div class="bs-card" style="margin:0;"><strong>Bảng / Công thức KaTeX:</strong> ${s.tables} / ${s.formulas}</div>
          <div class="bs-card" style="margin:0;"><strong>Hình ảnh / Chú thích:</strong> ${s.images} / ${(file.wordData.footnotes || []).length}</div>
        </div>`,
      hideConfirm: true
    });
  }

  /* ==================== V7.0 PC CLIPBOARD, SMART PASTE & PASTE OPTIONS PILL ==================== */
  function extractSelectionPayload(ed) {
    const sel = window.getSelection();
    if (!sel || sel.isCollapsed || !sel.rangeCount || !ed) return null;
    const r = sel.getRangeAt(0);
    if (!ed.contains(r.commonAncestorContainer)) return null;
    const frag = r.cloneContents();
    const holder = document.createElement('div');
    holder.appendChild(frag);
    return { text: sel.toString(), html: holder.innerHTML };
  }

  async function copySelection(file, mountEl) {
    restoreSelection(file, mountEl);
    const ed = getEditorEl(mountEl);
    const data = extractSelectionPayload(ed);
    if (!data || (!data.text && !data.html)) {
      A().toast('Hãy bôi đen đoạn văn bản cần sao chép.');
      return;
    }
    try { document.execCommand('copy'); } catch (_) {}
    if (CB()) await CB().writeRich({ text: data.text, html: data.html, source: file.title });
    A().toast('Đã sao chép.');
  }

  async function cutSelection(file, mountEl) {
    restoreSelection(file, mountEl);
    const ed = getEditorEl(mountEl);
    const data = extractSelectionPayload(ed);
    if (!data || (!data.text && !data.html)) {
      A().toast('Hãy bôi đen đoạn văn bản cần cắt.');
      return;
    }
    if (CB()) await CB().writeRich({ text: data.text, html: data.html, source: file.title });
    try {
      if (!document.execCommand('delete')) {
        const sel = window.getSelection();
        if (sel && sel.rangeCount) sel.getRangeAt(0).deleteContents();
      }
    } catch (_) {}
    saveSelection(file, mountEl);
    pushSnapshot(file, mountEl, true);
    syncFromDom(file, mountEl);
    A().toast('Đã cắt.');
  }

  function stripPasteMarkers(ed) {
    if (!ed) return;
    ed.querySelectorAll('[data-pb-s], [data-pb-e]').forEach((m) => m.remove());
  }

  function buildPasteHtmlForPayload(payload, mode) {
    if (!payload) return '';
    if (payload.imageSrc) {
      return `<p style="text-align:center;"><img src="${payload.imageSrc}" style="max-width:100%;height:auto;border-radius:4px;"></p><p><br></p>`;
    }
    if (mode === 'plain') {
      const plain = payload.text || S().stripTags(payload.html || '');
      return CB() ? CB().plainTextToHtml(plain) : S().escHtml(plain);
    }
    if (payload.html && CB()) {
      const cleaned = CB().sanitizeHtml(payload.html, mode);
      if (cleaned) return cleaned;
    }
    const fallback = payload.text || '';
    return CB() ? CB().plainTextToHtml(fallback) : S().escHtml(fallback);
  }

  function performSmartPaste(payload, mode, file, mountEl) {
    const ed = getEditorEl(mountEl);
    if (!ed || !payload) return;
    const hasContent = !!(payload.imageSrc || payload.html || payload.text);
    if (!hasContent) {
      A().toast('Bộ nhớ tạm đang trống.');
      return;
    }
    const st = getDocState(file);
    restoreSelection(file, mountEl);
    stripPasteMarkers(ed);
    if (CB()) CB().hidePasteOptionsPill();

    if (CB()) {
      CB().recordHistory({
        text: payload.text || '',
        html: payload.html || '',
        imageSrc: payload.imageSrc || '',
        source: payload.source || file.title
      });
    }

    const preHtml = getCleanEditorHtml(ed);
    const batchId = 'pb_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6);
    const insertHtml = buildPasteHtmlForPayload(payload, mode);
    const wrapped = `<span data-pb-s="${batchId}" style="display:none"></span>${insertHtml}<span data-pb-e="${batchId}" style="display:none"></span>`;

    try {
      if (!document.execCommand('insertHTML', false, wrapped)) {
        ed.insertAdjacentHTML('beforeend', wrapped);
      }
    } catch (_) {
      ed.insertAdjacentHTML('beforeend', wrapped);
    }

    const endMarker = ed.querySelector(`[data-pb-e="${batchId}"]`);
    if (endMarker) {
      try {
        const sel = window.getSelection();
        const r = document.createRange();
        r.setStartAfter(endMarker);
        r.collapse(true);
        sel.removeAllRanges();
        sel.addRange(r);
      } catch (_) {}
    }

    saveSelection(file, mountEl);
    pushSnapshot(file, mountEl, true);
    syncFromDom(file, mountEl);
    st.lastPasteSession = { batchId, payload, mode, preHtml };

    const keepPreview = payload.html && CB() ? CB().sanitizeHtml(payload.html, 'keep') : '';
    const plainPreview = CB() ? CB().plainTextToHtml(payload.text || S().stripTags(payload.html || '')) : '';
    const hasRichChoice = !!(payload.html && !payload.imageSrc && keepPreview && keepPreview !== plainPreview);

    if (hasRichChoice && CB()) {
      const anchorRect = (endMarker && endMarker.getBoundingClientRect && endMarker.getBoundingClientRect().top > 0)
        ? endMarker.getBoundingClientRect()
        : getCaretRect(ed);
      CB().showPasteOptionsPill({
        anchorRect,
        currentMode: mode,
        onSwitchMode: (nextMode) => {
          const sEl = ed.querySelector(`[data-pb-s="${batchId}"]`);
          const eEl = ed.querySelector(`[data-pb-e="${batchId}"]`);
          const nextHtml = buildPasteHtmlForPayload(payload, nextMode);
          if (sEl && eEl && ed.contains(sEl) && ed.contains(eEl)) {
            try {
              const r = document.createRange();
              r.setStartAfter(sEl);
              r.setEndBefore(eEl);
              r.deleteContents();
              const sel = window.getSelection();
              sel.removeAllRanges();
              sel.addRange(r);
              if (!document.execCommand('insertHTML', false, nextHtml)) {
                const tpl = document.createElement('template');
                tpl.innerHTML = nextHtml;
                r.insertNode(tpl.content);
              }
              const rEnd = document.createRange();
              rEnd.setStartAfter(eEl);
              rEnd.collapse(true);
              sel.removeAllRanges();
              sel.addRange(rEnd);
            } catch (_) {
              ed.innerHTML = preHtml;
              ed.insertAdjacentHTML('beforeend', nextHtml);
            }
          } else {
            ed.innerHTML = preHtml;
            ed.insertAdjacentHTML('beforeend', nextHtml);
          }
          st.lastPasteSession.mode = nextMode;
          const cleanNow = getCleanEditorHtml(ed);
          if (st.undoStack.length) st.undoStack[st.undoStack.length - 1] = cleanNow;
          st.lastHtml = cleanNow;
          saveSelection(file, mountEl);
          syncFromDom(file, mountEl);
        }
      });
    } else {
      stripPasteMarkers(ed);
    }
  }

  async function pasteFromSystem(mode, file, mountEl) {
    if (!CB()) return;
    const data = await CB().readSystem();
    if (!data || (!data.text && !data.html && !data.imageSrc)) {
      A().toast('Bộ nhớ tạm chưa có nội dung để dán.');
      return;
    }
    performSmartPaste(data, mode || 'keep', file, mountEl);
  }

  function pasteClipboardEntry(entry, mode, file, mountEl) {
    if (!entry) return;
    if (entry.kind === 'slide-els' && Array.isArray(entry.slideEls)) {
      const txt = entry.slideEls.map((el) => el.text || '').filter(Boolean).join('\n') || entry.text || '';
      performSmartPaste({ text: txt, html: '', source: entry.source }, 'plain', file, mountEl);
      return;
    }
    performSmartPaste({
      text: entry.text || '',
      html: entry.html || '',
      imageSrc: entry.imageSrc || '',
      source: entry.source || ''
    }, mode || 'keep', file, mountEl);
  }

  /* ==================== V7.0 PC KEYBOARD HELPERS (FORMAT, AUTOFORMAT, TABLE TAB, REORDER) ==================== */
  function copyFormatShortcut(file, mountEl) {
    const st = getDocState(file);
    const styleObj = capturePainterStyle(file, mountEl);
    if (!styleObj) { A().toast('Hãy đặt con trỏ vào đoạn mẫu cần sao chép định dạng.'); return; }
    st.painterStyle = styleObj;
    st.painterLocked = false;
    A().toast('✓ Đã sao chép định dạng (Ctrl+Alt+V để áp dụng).');
  }

  function applyFormatPainterDirect(file, mountEl) {
    const st = getDocState(file);
    if (!st.painterStyle) { A().toast('Chưa sao chép định dạng nào (dùng Ctrl+Alt+C trước).'); return; }
    restoreSelection(file, mountEl);
    const sel = window.getSelection();
    const pStyle = st.painterStyle;
    let applied = false;
    if (sel && !sel.isCollapsed && sel.rangeCount) {
      const span = document.createElement('span');
      Object.assign(span.style, pStyle.inline || {});
      try {
        const r = sel.getRangeAt(0);
        span.appendChild(r.extractContents());
        r.insertNode(span);
        applied = true;
      } catch (_) {}
    } else {
      const blk = getCurrentBlock(mountEl);
      if (blk) {
        Object.assign(blk.style, pStyle.inline || {}, pStyle.block || {});
        applied = true;
      }
    }
    if (applied) {
      pushSnapshot(file, mountEl, true);
      syncFromDom(file, mountEl);
      A().toast('✓ Đã dán định dạng.');
    }
  }

  function moveCurrentBlock(dir, file, mountEl) {
    const ed = getEditorEl(mountEl);
    if (!ed) return false;
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return false;
    let node = sel.anchorNode;
    let target = null;
    while (node && node !== ed) {
      if (node.nodeType === 1 && node.tagName === 'LI') { target = node; break; }
      if (node.parentNode === ed && node.nodeType === 1) { target = node; break; }
      node = node.parentNode;
    }
    if (!target || !target.parentNode) return false;
    const parent = target.parentNode;
    if (dir < 0) {
      const prev = target.previousElementSibling;
      if (!prev) return false;
      parent.insertBefore(target, prev);
    } else {
      const next = target.nextElementSibling;
      if (!next) return false;
      parent.insertBefore(next, target);
    }
    try {
      const r = document.createRange();
      r.selectNodeContents(target);
      r.collapse(false);
      sel.removeAllRanges();
      sel.addRange(r);
    } catch (_) {}
    saveSelection(file, mountEl);
    pushSnapshot(file, mountEl, true);
    syncFromDom(file, mountEl);
    return true;
  }

  function handleTableTab(e, ed, file, mountEl) {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return false;
    let node = sel.anchorNode;
    let cell = null;
    while (node && node !== ed) {
      if (node.nodeType === 1 && (node.tagName === 'TD' || node.tagName === 'TH')) { cell = node; break; }
      node = node.parentNode;
    }
    if (!cell) return false;
    const table = cell.closest('table');
    if (!table) return false;
    e.preventDefault();
    const cells = Array.from(table.rows).flatMap((row) => Array.from(row.children));
    const idx = cells.indexOf(cell);
    let targetCell = null;

    if (e.shiftKey) {
      targetCell = idx > 0 ? cells[idx - 1] : cells[0];
    } else if (idx < cells.length - 1) {
      targetCell = cells[idx + 1];
    } else {
      const lastRow = table.rows[table.rows.length - 1];
      const colCount = lastRow ? lastRow.children.length : 2;
      const newRow = document.createElement('tr');
      for (let i = 0; i < colCount; i++) {
        const td = document.createElement('td');
        td.innerHTML = '<br>';
        newRow.appendChild(td);
      }
      (table.tBodies[0] || table).appendChild(newRow);
      targetCell = newRow.children[0];
      pushSnapshot(file, mountEl, true);
      syncFromDom(file, mountEl);
    }

    if (targetCell) {
      const r = document.createRange();
      r.selectNodeContents(targetCell);
      sel.removeAllRanges();
      sel.addRange(r);
      saveSelection(file, mountEl);
    }
    return true;
  }

  function handleAutoFormat(e, ed, file, mountEl) {
    const sel = window.getSelection();
    if (!sel || !sel.isCollapsed || !sel.rangeCount) return false;
    const node = sel.anchorNode;
    const blk = getCurrentBlock(mountEl);
    if (!blk || blk.closest('pre, code, table, .toc-block')) return false;

    if (e.key === ' ' && node && node.nodeType === 3) {
      const before = node.nodeValue.slice(0, sel.anchorOffset).replace(/\u00A0/g, ' ');
      const fullBlockText = (blk.textContent || '').replace(/\u00A0|\u200B/g, ' ').trim();
      if (before.trim() !== fullBlockText) return false;
      const tok = before.trim();
      if (tok === '-' || tok === '*') {
        e.preventDefault();
        blk.innerHTML = '<br>';
        const r = document.createRange(); r.setStart(blk, 0); r.collapse(true);
        sel.removeAllRanges(); sel.addRange(r);
        exec('insertUnorderedList', null, file, mountEl);
        return true;
      }
      if (tok === '1.') {
        e.preventDefault();
        blk.innerHTML = '<br>';
        const r = document.createRange(); r.setStart(blk, 0); r.collapse(true);
        sel.removeAllRanges(); sel.addRange(r);
        exec('insertOrderedList', null, file, mountEl);
        return true;
      }
      if (tok === '#' || tok === '##' || tok === '###') {
        e.preventDefault();
        blk.innerHTML = '<br>';
        const r = document.createRange(); r.setStart(blk, 0); r.collapse(true);
        sel.removeAllRanges(); sel.addRange(r);
        exec('formatBlock', 'H' + tok.length, file, mountEl);
        return true;
      }
      if (tok === '>') {
        e.preventDefault();
        blk.innerHTML = '<br>';
        const r = document.createRange(); r.setStart(blk, 0); r.collapse(true);
        sel.removeAllRanges(); sel.addRange(r);
        exec('formatBlock', 'BLOCKQUOTE', file, mountEl);
        return true;
      }
    } else if (e.key === 'Enter') {
      const txt = (blk.textContent || '').replace(/\u00A0|\u200B/g, '').trim();
      if (txt === '---' || txt === '***') {
        e.preventDefault();
        const hr = document.createElement('hr');
        const nextP = document.createElement('p');
        nextP.innerHTML = '<br>';
        blk.replaceWith(hr);
        hr.insertAdjacentElement('afterend', nextP);
        const r = document.createRange(); r.setStart(nextP, 0); r.collapse(true);
        sel.removeAllRanges(); sel.addRange(r);
        saveSelection(file, mountEl);
        pushSnapshot(file, mountEl, true);
        syncFromDom(file, mountEl);
        return true;
      }
    }
    return false;
  }

  /* ==================== V7.0 LIVE FIND & REPLACE WITH DOM HIGHLIGHTS ==================== */
  function clearFindHighlights(ed) {
    if (!ed) return;
    const marks = ed.querySelectorAll('mark.doc-find-hl');
    if (!marks.length) return;
    marks.forEach((m) => {
      const frag = document.createDocumentFragment();
      while (m.firstChild) frag.appendChild(m.firstChild);
      m.replaceWith(frag);
    });
    ed.normalize();
  }

  function updateFindCountUi(mountEl, activeIdx, total, query) {
    const pill = mountEl && mountEl.querySelector('[data-find-count]');
    if (!pill) return;
    if (!query) { pill.textContent = ''; return; }
    pill.textContent = total > 0 ? `${activeIdx + 1}/${total}` : '0/0';
    pill.style.color = total > 0 ? 'var(--text-secondary)' : 'var(--danger)';
  }

  function runLiveFind(file, mountEl, preserveIdx = false) {
    const st = getDocState(file);
    const ed = getEditorEl(mountEl);
    if (!ed) return 0;
    clearFindHighlights(ed);
    const q = st.findQuery || '';
    if (!q) {
      st.findIdx = -1;
      updateFindCountUi(mountEl, -1, 0, '');
      return 0;
    }

    const qCmp = st.findCase ? q : q.toLowerCase();
    const walker = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
    const textNodes = [];
    let n;
    while ((n = walker.nextNode())) {
      if (!n.nodeValue) continue;
      const p = n.parentElement;
      if (p && p.closest('.toc-block, .doc-footnotes-section, script, style')) continue;
      textNodes.push(n);
    }

    const marks = [];
    textNodes.forEach((tn) => {
      const val = tn.nodeValue;
      const cmp = st.findCase ? val : val.toLowerCase();
      let pos = 0;
      let idx = cmp.indexOf(qCmp, pos);
      if (idx === -1) return;
      const frag = document.createDocumentFragment();
      while (idx !== -1) {
        if (idx > pos) frag.appendChild(document.createTextNode(val.slice(pos, idx)));
        const mk = document.createElement('mark');
        mk.className = 'doc-find-hl';
        mk.textContent = val.slice(idx, idx + q.length);
        frag.appendChild(mk);
        marks.push(mk);
        pos = idx + q.length;
        idx = cmp.indexOf(qCmp, pos);
      }
      if (pos < val.length) frag.appendChild(document.createTextNode(val.slice(pos)));
      tn.parentNode.replaceChild(frag, tn);
    });

    if (!marks.length) {
      st.findIdx = -1;
      updateFindCountUi(mountEl, -1, 0, q);
      return 0;
    }
    st.findIdx = preserveIdx && st.findIdx >= 0 ? Math.min(st.findIdx, marks.length - 1) : 0;
    marks[st.findIdx].classList.add('active');
    marks[st.findIdx].scrollIntoView({ behavior: 'smooth', block: 'center' });
    updateFindCountUi(mountEl, st.findIdx, marks.length, q);
    return marks.length;
  }

  function jumpFindMatch(delta, file, mountEl) {
    const st = getDocState(file);
    const ed = getEditorEl(mountEl);
    if (!ed) return;
    let marks = Array.from(ed.querySelectorAll('mark.doc-find-hl'));
    if (!marks.length && st.findQuery) {
      runLiveFind(file, mountEl, false);
      marks = Array.from(ed.querySelectorAll('mark.doc-find-hl'));
    }
    if (!marks.length) {
      if (st.findQuery) A().toast('Không tìm thấy "' + st.findQuery + '".');
      return;
    }
    marks.forEach((m) => m.classList.remove('active'));
    st.findIdx = ((st.findIdx < 0 ? 0 : st.findIdx) + delta + marks.length) % marks.length;
    marks[st.findIdx].classList.add('active');
    marks[st.findIdx].scrollIntoView({ behavior: 'smooth', block: 'center' });
    updateFindCountUi(mountEl, st.findIdx, marks.length, st.findQuery);
  }

  function replaceCurrentMatch(file, mountEl) {
    const st = getDocState(file);
    const ed = getEditorEl(mountEl);
    if (!ed || !st.findQuery) return;
    let active = ed.querySelector('mark.doc-find-hl.active');
    if (!active) {
      runLiveFind(file, mountEl, false);
      active = ed.querySelector('mark.doc-find-hl.active');
    }
    if (!active) { A().toast('Không tìm thấy kết quả để thay thế.'); return; }
    active.replaceWith(document.createTextNode(st.findReplace || ''));
    ed.normalize();
    pushSnapshot(file, mountEl, true);
    syncFromDom(file, mountEl);
    runLiveFind(file, mountEl, true);
  }

  function replaceAllMatches(file, mountEl) {
    const st = getDocState(file);
    const ed = getEditorEl(mountEl);
    const q = st.findQuery || '';
    const rep = st.findReplace || '';
    if (!ed || !q) return;
    runLiveFind(file, mountEl, false);
    const marks = Array.from(ed.querySelectorAll('mark.doc-find-hl'));
    if (!marks.length) { A().toast('Không tìm thấy kết quả nào.'); return; }
    marks.forEach((m) => m.replaceWith(document.createTextNode(rep)));
    ed.normalize();
    st.findIdx = -1;
    updateFindCountUi(mountEl, -1, 0, q);
    pushSnapshot(file, mountEl, true);
    syncFromDom(file, mountEl);
    A().toast(`✓ Đã thay thế ${marks.length} kết quả.`);
  }

  function refreshOutline(file, mountEl) {
    if (!mountEl) return;
    const box = mountEl.querySelector('.word-outline-list');
    const ed = getEditorEl(mountEl);
    if (!box || !ed) return;
    const headings = Array.from(ed.querySelectorAll('h1, h2, h3')).filter((h) => !h.closest('.toc-block'));
    if (!headings.length) {
      box.innerHTML = '<div style="padding:12px;color:var(--text-muted);font-size:12px;">Áp dụng kiểu <b>Heading 1 / 2 / 3</b> để tạo thanh điều hướng tự động.</div>';
      return;
    }
    box.innerHTML = headings.map((h, i) => `
      <button type="button" class="outline-item ${h.tagName.toLowerCase()}" data-jump-h="${i}">${S().escHtml(h.textContent.trim() || '(Trống)')}</button>
    `).join('');
    box.querySelectorAll('[data-jump-h]').forEach((btn) => {
      btn.onclick = () => {
        const h = headings[Number(btn.dataset.jumpH)];
        if (h) h.scrollIntoView({ behavior: 'smooth', block: 'center' });
      };
    });
  }

  function insertOrUpdateAutoToc(file, mountEl) {
    const ed = getEditorEl(mountEl);
    if (!ed) return;
    const headings = Array.from(ed.querySelectorAll('h1, h2, h3')).filter((h) => !h.closest('.toc-block'));
    if (!headings.length) { A().toast('Tài liệu chưa có Tiêu đề (Heading 1/2/3).'); return; }

    const wd = file.wordData || S().defaultWordData();
    const base = PAPER_PX[wd.paperSize] || PAPER_PX.A4;
    const pageH = wd.orientation === 'landscape' ? base.w : base.h;
    const edTop = ed.getBoundingClientRect().top || 0;

    const items = headings.map((h, idx) => {
      if (!h.id) h.id = `doc-h-${file.id.slice(-4)}-${idx + 1}`;
      const lvl = h.tagName === 'H1' ? 0 : h.tagName === 'H2' ? 18 : 34;
      const weight = h.tagName === 'H1' ? 'font-weight:700;' : '';
      let pageNum = 1;
      try {
        const breaksBefore = Array.from(ed.querySelectorAll('.page-break')).filter((pb) =>
          (pb.compareDocumentPosition(h) & Node.DOCUMENT_POSITION_FOLLOWING)
        ).length;
        const relY = Math.max(0, h.getBoundingClientRect().top - edTop);
        pageNum = Math.max(breaksBefore + 1, Math.floor(relY / Math.max(500, pageH - 140)) + 1);
      } catch (_) {}
      return `<div style="padding-left:${lvl}px;${weight}display:flex;justify-content:space-between;gap:10px;margin:4px 0;">
        <a href="#${S().escHtml(h.id)}" class="toc-jump-link" data-toc-target="${S().escHtml(h.id)}">${S().escHtml(h.textContent.trim() || '(Trống)')}</a>
        <span style="color:#64748B;font-variant-numeric:tabular-nums;">${pageNum}</span>
      </div>`;
    }).join('');

    const innerHtml = `<h3 style="margin-top:0;color:#185ABD;">MỤC LỤC TỰ ĐỘNG</h3>${items}`;
    const existing = ed.querySelector('.toc-block');
    if (existing) {
      existing.setAttribute('contenteditable', 'false');
      existing.innerHTML = innerHtml;
      A().toast(`✓ Đã cập nhật Mục lục tại chỗ (${headings.length} mục).`);
    } else {
      ed.insertAdjacentHTML('afterbegin', `<div class="toc-block" contenteditable="false">${innerHtml}</div><p><br></p>`);
      A().toast(`✓ Đã chèn Mục lục tự động gồm ${headings.length} mục.`);
    }
    pushSnapshot(file, mountEl, true);
    syncFromDom(file, mountEl);
  }

  function promptInsertFootnote(file, mountEl) {
    saveSelection(file, mountEl);
    A().showModal({
      title: 'Chèn Chú thích chân trang (Footnote)',
      body: `<div class="form-row"><label>Nội dung chú thích nguồn / giải thích</label><textarea id="fn-text-inp" rows="3" placeholder="Ví dụ: Nguồn: Báo cáo thống kê năm 2026..."></textarea></div>`,
      confirmText: 'Chèn chú thích',
      onConfirm: () => {
        const text = (document.getElementById('fn-text-inp').value || '').trim();
        if (!text) return;
        if (!Array.isArray(file.wordData.footnotes)) file.wordData.footnotes = [];
        const id = S().uid('fn');
        const num = file.wordData.footnotes.length + 1;
        file.wordData.footnotes.push({ id, text, createdAt: Date.now() });
        insertHtmlAtCursor(`<sup class="doc-fn-ref" contenteditable="false" data-fn-id="${id}" title="${S().escHtml(text)}">[${num}]</sup>&nbsp;`, file, mountEl);
        A().render();
        A().toast(`Đã chèn chú thích chân trang [${num}].`);
      }
    });
  }

  function promptAddComment(file, mountEl, preQuote = '') {
    saveSelection(file, mountEl);
    const sel = window.getSelection();
    const quote = preQuote || (sel && !sel.isCollapsed ? sel.toString().slice(0, 80) : '');
    const st = getDocState(file);
    A().showModal({
      title: 'Thêm ghi chú / bình luận lề phải',
      body: `${quote ? `<div style="font-size:12px;padding:7px 10px;border-left:3px solid #D97706;background:rgba(254,240,138,0.28);border-radius:4px;">Đoạn trích: "<i>${S().escHtml(quote)}</i>"</div>` : ''}
        <div class="form-row"><label>Nội dung ghi chú / bình luận</label><textarea id="cm-body" rows="3" placeholder="Nhập ghi chú phản biện hoặc việc cần sửa..."></textarea></div>`,
      confirmText: 'Thêm bình luận',
      onConfirm: () => {
        const text = (document.getElementById('cm-body').value || '').trim();
        if (!text) return;
        const id = S().uid('cm');
        if (!Array.isArray(file.wordData.comments)) file.wordData.comments = [];
        file.wordData.comments.unshift({ id, quote, text, resolved: false, createdAt: Date.now() });
        // Wrap selected text with comment highlight marker if available
        if (st.savedRange && !st.savedRange.collapsed) {
          try {
            const mark = document.createElement('mark');
            mark.className = 'doc-comment-highlight';
            mark.dataset.cmId = id;
            mark.appendChild(st.savedRange.extractContents());
            st.savedRange.insertNode(mark);
            syncFromDom(file, mountEl);
          } catch (_) {}
        }
        st.showComments = true;
        file.updatedAt = Date.now(); A().scheduleSave(file); A().render();
      }
    });
  }

  function openCoverPageModal(file, mountEl) {
    A().showModal({
      title: 'Thư viện 4 mẫu Trang bìa (Cover Page)',
      wide: true,
      hideConfirm: true,
      body: `<div class="cover-gallery-grid">
        ${COVER_TEMPLATES.map((c) => `
          <button type="button" class="cover-tpl-card" data-pick-cover="${c.id}">
            <div class="cover-mini-sheet" style="background:${c.bg};border:1.5px solid ${c.accent};border-top:5px solid ${c.accent};">
              <div style="height:4px;background:${c.accent};width:75%;border-radius:2px;"></div>
              <div style="height:2.5px;background:#94A3B8;width:90%;"></div>
              <div style="height:2.5px;background:#CBD5E1;width:65%;"></div>
            </div>
            <div>
              <strong style="display:block;font-size:13.5px;margin-bottom:3px;">${c.name}</strong>
              <span style="font-size:12px;color:var(--text-secondary);line-height:1.4;">${c.desc}</span>
            </div>
          </button>`).join('')}
      </div>`,
      onOpen: (box, close) => {
        box.querySelectorAll('[data-pick-cover]').forEach((b) => {
          b.onclick = () => {
            const tpl = COVER_TEMPLATES.find((x) => x.id === b.dataset.pickCover);
            if (!tpl) return;
            const ed = getEditorEl(mountEl);
            if (ed) {
              const oldCover = ed.querySelector(':scope > .cover-block');
              if (oldCover) oldCover.remove();
              ed.insertAdjacentHTML('afterbegin', tpl.html() + '<div class="page-break">NGẮT TRANG</div><p><br></p>');
              pushSnapshot(file, mountEl, true);
              syncFromDom(file, mountEl);
            }
            close();
            A().toast(`Đã chèn mẫu trang bìa "${tpl.name}".`);
          };
        });
      }
    });
  }

  function applyTableStylePreset(styleId, file, mountEl) {
    const st = getDocState(file);
    const cell = st.activeCell;
    const table = cell && cell.closest('table');
    const preset = TABLE_STYLES.find((x) => x.id === styleId);
    if (!table || !preset) { A().toast('Hãy đặt con trỏ vào trong một ô bảng trước.'); return; }
    table.dataset.tblStyle = styleId;
    Array.from(table.rows).forEach((row, rIdx) => {
      Array.from(row.children).forEach((c) => {
        c.style.color = '';
        c.style.background = '';
        c.style.border = '';
        c.style.borderTop = '';
        c.style.borderBottom = '';
        if (preset.mode === 'booktabs') {
          c.style.border = 'none';
          if (rIdx === 0) {
            c.style.borderTop = `2px solid ${preset.border}`;
            c.style.borderBottom = `1.5px solid ${preset.border}`;
            c.style.fontWeight = '700';
            c.style.color = preset.headFg;
          } else if (rIdx === table.rows.length - 1) {
            c.style.borderBottom = `2px solid ${preset.border}`;
          }
        } else if (preset.mode === 'dark') {
          c.style.border = `1px solid ${preset.border}`;
          if (rIdx === 0) {
            c.style.background = preset.headBg;
            c.style.color = preset.headFg;
            c.style.fontWeight = '700';
          } else {
            c.style.background = rIdx % 2 === 1 ? '#1E293B' : '#0F172A';
            c.style.color = '#F1F5F9';
          }
        } else {
          c.style.border = `1px solid ${preset.border}`;
          if (rIdx === 0) {
            c.style.background = preset.headBg;
            c.style.color = preset.headFg;
            c.style.fontWeight = '700';
          } else if (preset.mode === 'zebra' && rIdx % 2 === 0) {
            c.style.background = preset.stripe;
          } else {
            c.style.background = '#FFFFFF';
          }
        }
      });
    });
    pushSnapshot(file, mountEl, true);
    syncFromDom(file, mountEl);
    A().toast(`✓ Đã áp dụng mẫu bảng "${preset.label}".`);
  }

  function tableAction(action, file, mountEl) {
    const st = getDocState(file);
    const cell = st.activeCell;
    if (!cell) { A().toast('Hãy đặt con trỏ vào trong một ô bảng trước.'); return; }
    const tr = cell.parentElement;
    const table = cell.closest('table');
    if (!table || !tr) return;
    const colIdx = Array.from(tr.children).indexOf(cell);
    const colCount = tr.children.length;

    if (action === 'addRowAbove' || action === 'addRowBelow') {
      const newTr = document.createElement('tr');
      for (let i = 0; i < colCount; i++) { const td = document.createElement('td'); td.innerHTML = '<br>'; newTr.appendChild(td); }
      if (action === 'addRowAbove') tr.parentNode.insertBefore(newTr, tr);
      else tr.parentNode.insertBefore(newTr, tr.nextSibling);
    } else if (action === 'delRow') {
      if (table.rows.length <= 1) table.remove(); else tr.remove();
    } else if (action === 'addColLeft' || action === 'addColRight') {
      Array.from(table.rows).forEach((row, rIdx) => {
        const cellEl = document.createElement(rIdx === 0 && row.querySelector('th') ? 'th' : 'td');
        cellEl.innerHTML = '<br>';
        const ref = row.children[colIdx];
        if (action === 'addColLeft') row.insertBefore(cellEl, ref || null);
        else row.insertBefore(cellEl, ref ? ref.nextSibling : null);
      });
    } else if (action === 'delCol') {
      if (colCount <= 1) table.remove();
      else Array.from(table.rows).forEach((row) => { if (row.children[colIdx]) row.children[colIdx].remove(); });
    } else if (action === 'mergeRight') {
      const next = cell.nextElementSibling;
      if (!next) { A().toast('Không có ô bên phải để gộp.'); return; }
      const cs1 = Number(cell.getAttribute('colspan') || 1);
      const cs2 = Number(next.getAttribute('colspan') || 1);
      if (next.textContent.trim()) cell.innerHTML += ' ' + next.innerHTML;
      cell.setAttribute('colspan', String(cs1 + cs2));
      next.remove();
      A().toast('✓ Đã gộp ô sang phải.');
    } else if (action === 'mergeDown') {
      const nextTr = tr.nextElementSibling;
      const below = nextTr && nextTr.children[colIdx];
      if (!below) { A().toast('Không có ô phía dưới để gộp.'); return; }
      const rs1 = Number(cell.getAttribute('rowspan') || 1);
      const rs2 = Number(below.getAttribute('rowspan') || 1);
      if (below.textContent.trim()) cell.innerHTML += '<br>' + below.innerHTML;
      cell.setAttribute('rowspan', String(rs1 + rs2));
      below.remove();
      A().toast('✓ Đã gộp ô xuống dưới.');
    } else if (action === 'splitCell') {
      const cs = Number(cell.getAttribute('colspan') || 1);
      if (cs > 1) {
        cell.removeAttribute('colspan');
        for (let i = 1; i < cs; i++) {
          const td = document.createElement(cell.tagName.toLowerCase());
          td.innerHTML = '<br>';
          tr.insertBefore(td, cell.nextSibling);
        }
        A().toast('✓ Đã tách ô theo cột.');
      } else {
        A().toast('Ô hiện tại chưa gộp (colspan = 1).');
      }
    } else if (action === 'vTop' || action === 'vMid' || action === 'vBot') {
      cell.style.verticalAlign = action === 'vTop' ? 'top' : action === 'vMid' ? 'middle' : 'bottom';
    } else if (action === 'headerShade') {
      const firstRow = table.rows[0];
      if (firstRow) Array.from(firstRow.children).forEach((c) => { c.style.background = '#185ABD'; c.style.color = '#FFFFFF'; c.style.fontWeight = '700'; });
    } else if (action === 'borderless') {
      const hide = table.dataset.borderless === '1';
      table.dataset.borderless = hide ? '0' : '1';
      table.querySelectorAll('td,th').forEach((c) => { c.style.border = hide ? '1px solid #94A3B8' : '1px dashed #CBD5E1'; });
    } else if (action === 'delTable') {
      table.remove(); st.activeCell = null; st.inTable = false; st.activeTab = 'home'; A().render();
    }
    pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl);
  }

  /* ==================== V6.0 WPS / WORD TYPOGRAPHY & PARAGRAPH HELPERS ==================== */
  function openMenuPopover(anchorEl, id, html, onBind) {
    const old = document.getElementById(id);
    if (old) {
      const same = old._anchor === anchorEl;
      old.remove();
      if (same) return;
    }
    const r = anchorEl.getBoundingClientRect();
    const pop = document.createElement('div');
    pop.id = id;
    pop.className = 'w-menu-popover';
    pop._anchor = anchorEl;
    pop.innerHTML = html;
    document.body.appendChild(pop);
    const pw = pop.offsetWidth || 240;
    pop.style.left = Math.max(8, Math.min(window.innerWidth - pw - 8, r.left)) + 'px';
    pop.style.top = Math.max(46, Math.min(window.innerHeight - Math.min(pop.offsetHeight || 300, 420) - 10, r.bottom + 5)) + 'px';
    pop.querySelectorAll('button').forEach((b) => { b.onpointerdown = (e) => { e.preventDefault(); e.stopPropagation(); }; });
    const closePop = () => { pop.remove(); document.removeEventListener('pointerdown', onOutside); };
    const onOutside = (ev) => { if (!pop.contains(ev.target) && !anchorEl.contains(ev.target)) closePop(); };
    if (typeof onBind === 'function') onBind(pop, closePop);
    setTimeout(() => document.addEventListener('pointerdown', onOutside), 12);
  }

  function applyInlineSpanStyle(styleObj, className, file, mountEl) {
    restoreSelection(file, mountEl);
    const ed = getEditorEl(mountEl);
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || !ed) return null;
    const range = sel.getRangeAt(0);
    if (range.collapsed) {
      const sp = document.createElement('span');
      if (className) sp.className = className;
      Object.assign(sp.style, styleObj || {});
      sp.innerHTML = '&#8203;';
      range.insertNode(sp);
      range.setStart(sp.firstChild, 1);
      range.collapse(true);
      sel.removeAllRanges();
      sel.addRange(range);
      saveSelection(file, mountEl);
      pushSnapshot(file, mountEl, true);
      syncFromDom(file, mountEl);
      return sp;
    }
    const marker = '__GHH_MRK_' + Date.now();
    try {
      document.execCommand('fontName', false, marker);
      const fonts = ed.querySelectorAll(`font[face="${marker}"]`);
      if (fonts.length) {
        fonts.forEach((f) => {
          const sp = document.createElement('span');
          if (className) sp.className = className;
          Object.assign(sp.style, styleObj || {});
          sp.innerHTML = f.innerHTML;
          f.parentNode.replaceChild(sp, f);
        });
      } else {
        const sp = document.createElement('span');
        if (className) sp.className = className;
        Object.assign(sp.style, styleObj || {});
        sp.appendChild(range.extractContents());
        range.insertNode(sp);
      }
    } catch (_) {
      const sp = document.createElement('span');
      if (className) sp.className = className;
      Object.assign(sp.style, styleObj || {});
      sp.appendChild(range.extractContents());
      range.insertNode(sp);
    }
    saveSelection(file, mountEl);
    pushSnapshot(file, mountEl, true);
    syncFromDom(file, mountEl);
    return true;
  }

  function applyFontFamily(fontEntry, file, mountEl) {
    if (!fontEntry) return;
    getDocState(file).currentFont = fontEntry.name;
    applyInlineSpanStyle({ fontFamily: fontEntry.stack }, '', file, mountEl);
    const btn = document.querySelector('#shared-ribbon-host [data-w-font-picker]');
    if (btn) {
      btn.style.fontFamily = fontEntry.stack;
      btn.innerHTML = `<span>${S().escHtml(fontEntry.label)}</span><span>▾</span>`;
    }
  }

  function applyUnderlineStyle(mode, file, mountEl) {
    if (mode === 'none') {
      applyInlineSpanStyle({ textDecoration: 'none', textDecorationStyle: 'solid', textDecorationColor: 'initial' }, '', file, mountEl);
      return;
    }
    const styles = {
      single: { textDecorationLine: 'underline', textDecorationStyle: 'solid', textDecorationColor: 'currentColor' },
      double: { textDecorationLine: 'underline', textDecorationStyle: 'double', textDecorationColor: 'currentColor' },
      wavy: { textDecorationLine: 'underline', textDecorationStyle: 'wavy', textDecorationColor: 'currentColor' },
      dashed: { textDecorationLine: 'underline', textDecorationStyle: 'dashed', textDecorationColor: 'currentColor' },
      dotted: { textDecorationLine: 'underline', textDecorationStyle: 'dotted', textDecorationColor: 'currentColor' },
      redWavy: { textDecorationLine: 'underline', textDecorationStyle: 'wavy', textDecorationColor: '#DC2626' }
    };
    if (styles[mode]) applyInlineSpanStyle(styles[mode], '', file, mountEl);
  }

  function applyChangeCase(mode, file, mountEl) {
    restoreSelection(file, mountEl);
    const ed = getEditorEl(mountEl);
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || !ed) return;
    if (sel.isCollapsed) { A().toast('Hãy bôi đen đoạn văn bản cần đổi kiểu chữ HOA/thường.'); return; }
    const range = sel.getRangeAt(0);
    const transform = (txt) => {
      if (mode === 'upper') return txt.toUpperCase();
      if (mode === 'lower') return txt.toLowerCase();
      if (mode === 'title') return txt.toLowerCase().replace(/(^|[\s.,;:!?()[\]–—-])([a-zà-ỹđ])/g, (_, sep, ch) => sep + ch.toUpperCase());
      if (mode === 'sentence') {
        let capNext = true;
        return txt.toLowerCase().replace(/([.!?]\s*)|([a-zà-ỹđ])/g, (m, endP, ch) => {
          if (endP) { capNext = true; return endP; }
          if (capNext) { capNext = false; return ch.toUpperCase(); }
          return ch;
        });
      }
      if (mode === 'toggle') return Array.from(txt).map((ch) => ch === ch.toUpperCase() ? ch.toLowerCase() : ch.toUpperCase()).join('');
      return txt;
    };

    const txtNodes = [];
    const walker = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
    let n;
    while ((n = walker.nextNode())) {
      if (range.intersectsNode(n)) txtNodes.push(n);
    }
    txtNodes.forEach((tn) => {
      const start = tn === range.startContainer ? range.startOffset : 0;
      const end = tn === range.endContainer ? range.endOffset : tn.nodeValue.length;
      if (start < end) {
        tn.nodeValue = tn.nodeValue.slice(0, start) + transform(tn.nodeValue.slice(start, end)) + tn.nodeValue.slice(end);
      }
    });
    saveSelection(file, mountEl);
    pushSnapshot(file, mountEl, true);
    syncFromDom(file, mountEl);
  }

  function applyTextEffect(effectId, file, mountEl) {
    const ef = WORDART_EFFECTS.find((x) => x.id === effectId);
    if (!ef) return;
    if (effectId === 'clear') {
      exec('removeFormat', null, file, mountEl);
      A().toast('Đã xóa hiệu ứng chữ.');
      return;
    }
    applyInlineSpanStyle({}, ef.cls, file, mountEl);
    A().toast(`✓ Đã áp dụng hiệu ứng "${ef.label}".`);
  }

  function applyBulletStyle(styleKey, file, mountEl) {
    restoreSelection(file, mountEl);
    const ed = getEditorEl(mountEl);
    if (!ed) return;
    let blk = getCurrentBlock(mountEl);
    let ul = blk && blk.closest('ul');
    if (!ul) {
      document.execCommand('insertUnorderedList', false, null);
      blk = getCurrentBlock(mountEl);
      ul = blk && blk.closest('ul');
    }
    if (ul) {
      ul.className = ul.className.replace(/\bbullet-custom-\S+/g, '').trim();
      ul.style.listStyleType = '';
      if (['disc', 'circle', 'square'].includes(styleKey)) {
        ul.style.listStyleType = styleKey;
      } else {
        ul.classList.add(`bullet-custom-${styleKey}`);
      }
    }
    saveSelection(file, mountEl);
    pushSnapshot(file, mountEl, true);
    syncFromDom(file, mountEl);
  }

  function applyNumberStyle(listStyleType, file, mountEl) {
    restoreSelection(file, mountEl);
    let blk = getCurrentBlock(mountEl);
    let ol = blk && blk.closest('ol');
    if (!ol) {
      document.execCommand('insertOrderedList', false, null);
      blk = getCurrentBlock(mountEl);
      ol = blk && blk.closest('ol');
    }
    if (ol) ol.style.listStyleType = listStyleType;
    saveSelection(file, mountEl);
    pushSnapshot(file, mountEl, true);
    syncFromDom(file, mountEl);
  }

  function getSelectedTopBlocks(mountEl) {
    const ed = getEditorEl(mountEl);
    if (!ed) return [];
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return [];
    const range = sel.getRangeAt(0);
    const hits = Array.from(ed.children).filter((ch) => range.intersectsNode(ch) && ['P', 'DIV', 'H1', 'H2', 'H3', 'BLOCKQUOTE'].includes(ch.tagName));
    if (hits.length) return hits;
    const blk = getCurrentBlock(mountEl);
    return blk ? [blk] : [];
  }

  function sortSelectedParagraphs(file, mountEl) {
    restoreSelection(file, mountEl);
    const blk = getCurrentBlock(mountEl);
    const list = blk && blk.closest('ul, ol');
    if (list) {
      const items = Array.from(list.children).filter((x) => x.tagName === 'LI');
      items.sort((a, b) => a.textContent.trim().localeCompare(b.textContent.trim(), 'vi'));
      items.forEach((it) => list.appendChild(it));
      pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl);
      A().toast(`✓ Đã sắp xếp ${items.length} mục theo bảng chữ cái A→Z.`);
      return;
    }
    const blocks = getSelectedTopBlocks(mountEl);
    if (blocks.length < 2) { A().toast('Hãy bôi đen từ 2 đoạn (hoặc đặt con trỏ trong danh sách) để sắp xếp A→Z.'); return; }
    const parent = blocks[0].parentNode;
    const anchor = blocks[blocks.length - 1].nextSibling;
    const sorted = blocks.slice().sort((a, b) => a.textContent.trim().localeCompare(b.textContent.trim(), 'vi'));
    sorted.forEach((b) => parent.insertBefore(b, anchor));
    pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl);
    A().toast(`✓ Đã sắp xếp ${sorted.length} đoạn theo A→Z.`);
  }

  function applyIndentMode(mode, file, mountEl) {
    restoreSelection(file, mountEl);
    const targets = getSelectedTopBlocks(mountEl);
    if (!targets.length) { A().toast('Hãy đặt con trỏ vào đoạn văn cần thụt lề.'); return; }
    targets.forEach((blk) => {
      if (mode === 'first') { blk.style.paddingLeft = ''; blk.style.paddingRight = ''; blk.style.textIndent = '1.27cm'; }
      else if (mode === 'hanging') { blk.style.paddingLeft = '1.27cm'; blk.style.textIndent = '-1.27cm'; blk.style.paddingRight = ''; }
      else if (mode === 'block') { blk.style.paddingLeft = '1.2cm'; blk.style.paddingRight = '1.2cm'; blk.style.textIndent = ''; }
      else if (mode === 'plus') {
        const cur = parseFloat(blk.style.textIndent) || 0;
        blk.style.textIndent = (cur + 0.5) + 'cm';
      } else if (mode === 'clear') { blk.style.textIndent = ''; blk.style.paddingLeft = ''; blk.style.paddingRight = ''; }
    });
    pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl);
  }

  function applyParagraphSpacing(prop, val, file, mountEl) {
    restoreSelection(file, mountEl);
    const targets = getSelectedTopBlocks(mountEl);
    const ed = getEditorEl(mountEl);
    if (!targets.length && ed) {
      if (prop === 'lineHeight') ed.style.lineHeight = val;
      pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl);
      return;
    }
    targets.forEach((blk) => {
      if (prop === 'reset') { blk.style.marginTop = '0pt'; blk.style.marginBottom = '0pt'; blk.style.lineHeight = '1.15'; }
      else blk.style[prop] = val;
    });
    pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl);
  }

  function applyParagraphBorder(preset, file, mountEl) {
    restoreSelection(file, mountEl);
    const targets = getSelectedTopBlocks(mountEl);
    if (!targets.length) { A().toast('Hãy đặt con trỏ vào đoạn văn cần tạo khung/nền.'); return; }
    targets.forEach((blk) => {
      if (preset === 'clear') {
        blk.style.border = ''; blk.style.borderLeft = ''; blk.style.borderTop = ''; blk.style.borderBottom = '';
        blk.style.background = ''; blk.style.padding = ''; blk.style.borderRadius = ''; blk.style.boxShadow = '';
      } else if (preset === 'box') {
        blk.style.border = '1.5px solid #185ABD'; blk.style.padding = '8px 12px'; blk.style.borderRadius = '6px';
      } else if (preset === 'shadowBox') {
        blk.style.border = '1px solid #CBD5E1'; blk.style.padding = '10px 14px'; blk.style.borderRadius = '8px';
        blk.style.boxShadow = '0 4px 12px rgba(15,23,42,0.12)';
      } else if (preset === 'leftBar') {
        blk.style.borderLeft = '4px solid #185ABD'; blk.style.padding = '4px 12px'; blk.style.background = '#F8FAFC';
      } else if (preset === 'topBottom') {
        blk.style.borderTop = '1.5px solid #334155'; blk.style.borderBottom = '1.5px solid #334155'; blk.style.padding = '8px 4px';
      } else if (preset === 'bottomLine') {
        blk.style.borderBottom = '1.5px solid #64748B'; blk.style.paddingBottom = '6px';
      } else if (preset.startsWith('bg:')) {
        blk.style.background = preset.slice(3); blk.style.padding = '6px 10px'; blk.style.borderRadius = '5px';
      }
    });
    pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl);
  }

  function toggleDropCap(file, mountEl) {
    restoreSelection(file, mountEl);
    const blk = getCurrentBlock(mountEl);
    if (!blk || !['P', 'DIV', 'BLOCKQUOTE'].includes(blk.tagName)) {
      A().toast('Hãy đặt con trỏ vào đoạn văn muốn tạo chữ cái lớn đầu đoạn (Drop Cap).');
      return;
    }
    blk.classList.toggle('drop-cap');
    pushSnapshot(file, mountEl, true);
    syncFromDom(file, mountEl);
    A().toast(blk.classList.contains('drop-cap') ? '✓ Đã bật Drop Cap cho đoạn văn.' : 'Đã tắt Drop Cap.');
  }

  function openCalloutPickerModal(file, mountEl) {
    A().showModal({
      title: 'Chèn Hộp ghi chú / Callout Box (5 kiểu)',
      wide: true,
      hideConfirm: true,
      body: `<div style="display:flex;flex-direction:column;gap:8px;">
        ${CALLOUT_PRESETS.map((c) => `
          <button type="button" class="callout-pick-btn" data-pick-callout="${c.id}" style="background:${c.bg};border:1px solid ${c.border};border-left:5px solid ${c.border};">
            <span style="font-size:20px;">${c.icon}</span>
            <div style="text-align:left;"><strong style="color:#0F172A;">${c.title}</strong><div style="font-size:11.5px;color:#475569;">${c.desc}</div></div>
          </button>`).join('')}
      </div>`,
      onOpen: (box, close) => {
        box.querySelectorAll('[data-pick-callout]').forEach((b) => {
          b.onclick = () => {
            const c = CALLOUT_PRESETS.find((x) => x.id === b.dataset.pickCallout);
            if (!c) return;
            insertHtmlAtCursor(`<div class="callout-box" style="background:${c.bg};border-color:${c.border};border-left:4px solid ${c.border};"><strong>${c.icon} ${c.title}</strong> Nhập nội dung tại đây...</div><p><br></p>`, file, mountEl);
            close();
          };
        });
      }
    });
  }

  function openDividerStampModal(file, mountEl) {
    A().showModal({
      title: 'Đường phân cách trang trí & Con dấu (Stamps)',
      wide: true,
      hideConfirm: true,
      body: `
        <div class="sym-cat-title">Đường kẻ phân cách trang trí</div>
        <div style="display:flex;flex-direction:column;gap:8px;margin-bottom:14px;">
          ${DIVIDER_PRESETS.map((d) => `<button type="button" class="btn" data-pick-div="${d.id}" style="height:44px;justify-content:space-between;padding:0 14px;"><span>${d.label}</span><span style="opacity:.65;font-size:11px;">Chèn →</span></button>`).join('')}
        </div>
        <div class="sym-cat-title">Con dấu đóng tài liệu (Official Stamps)</div>
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;">
          ${STAMP_PRESETS.map((s) => `<button type="button" class="btn" data-pick-stamp="${s.id}" style="height:54px;justify-content:center;"><span class="doc-stamp-badge" style="color:${s.color};border-color:${s.color};">${s.label}</span></button>`).join('')}
        </div>`,
      onOpen: (box, close) => {
        box.querySelectorAll('[data-pick-div]').forEach((b) => {
          b.onclick = () => {
            const d = DIVIDER_PRESETS.find((x) => x.id === b.dataset.pickDiv);
            if (d) insertHtmlAtCursor(d.html, file, mountEl);
            close();
          };
        });
        box.querySelectorAll('[data-pick-stamp]').forEach((b) => {
          b.onclick = () => {
            const s = STAMP_PRESETS.find((x) => x.id === b.dataset.pickStamp);
            if (s) insertHtmlAtCursor(`<p style="text-align:right;margin:10px 0;"><span class="doc-stamp-badge" contenteditable="false" style="color:${s.color};border-color:${s.color};">${s.label} • ${new Date().toLocaleDateString('vi-VN')}</span></p><p><br></p>`, file, mountEl);
            close();
          };
        });
      }
    });
  }

  function openDocsShapePicker(file, mountEl) {
    if (!P() || !P().SHAPE_CATEGORIES || !P().renderShapeSvg) {
      A().toast('Thư viện hình khối chưa sẵn sàng.');
      return;
    }
    let activeCat = 'all';
    const allShapes = P().SHAPES;
    A().showModal({
      title: `Chèn Hình khối Vector vào Docs (${allShapes.length} mẫu)`,
      wide: true,
      hideConfirm: true,
      body: `
        <div class="shape-cat-tabs">
          <button type="button" class="btn btn-sm btn-primary" data-dsp-cat="all">Tất cả (${allShapes.length})</button>
          ${P().SHAPE_CATEGORIES.map((c) => `<button type="button" class="btn btn-sm" data-dsp-cat="${c.id}">${c.label}</button>`).join('')}
        </div>
        <div id="dsp-grid" class="shape-picker-grid"></div>`,
      onOpen: (box, close) => {
        const grid = box.querySelector('#dsp-grid');
        const draw = () => {
          const list = activeCat === 'all' ? allShapes : allShapes.filter((s) => s.category === activeCat);
          grid.innerHTML = list.map((s) => `<button type="button" class="shape-tile-btn" data-d-shape="${s.key}"><div style="width:34px;height:26px;">${P().renderShapeSvg({ shape: s.key, fill: '#185ABD', stroke: '#1E3A8A', strokeWidth: 3 })}</div><span>${s.label}</span></button>`).join('');
          grid.querySelectorAll('[data-d-shape]').forEach((b) => {
            b.onclick = () => {
              const svg = P().renderShapeSvg({ shape: b.dataset.dShape, fill: '#185ABD', stroke: '#1E3A8A', strokeWidth: 3 });
              insertHtmlAtCursor(`<span class="doc-vector-shape" contenteditable="false" style="display:inline-block;width:110px;height:80px;vertical-align:middle;margin:4px 6px;">${svg}</span>&nbsp;`, file, mountEl);
              close();
            };
          });
        };
        box.querySelectorAll('[data-dsp-cat]').forEach((tb) => {
          tb.onclick = () => {
            activeCat = tb.dataset.dspCat;
            box.querySelectorAll('[data-dsp-cat]').forEach((x) => x.classList.toggle('btn-primary', x.dataset.dspCat === activeCat));
            draw();
          };
        });
        draw();
      }
    });
  }

  /* ==================== 5-TAB PC RIBBON RENDER & MOUNT ==================== */
  function buildRibbonHtml(file) {
    const st = getDocState(file);
    const wd = file.wordData;
    const cm = getMarginsCm(wd);
    const curFont = st.currentFont || 'Times New Roman';
    const curFontStack = F() ? F().resolveStack(curFont) : curFont;
    const tabs = [
      { id: 'home', label: 'Trang đầu' },
      { id: 'insert', label: 'Chèn' },
      { id: 'layout', label: 'Bố cục' },
      { id: 'review', label: 'Tham khảo & AI' },
      { id: 'view', label: 'Xem' }
    ];

    let body = '';
    if (st.activeTab === 'home') {
      body = `
        <div class="ribbon-group">
          <div class="ribbon-group-content" style="gap:3px;">
            <div style="display:flex;flex-direction:column;align-items:center;">
              <button class="rbtn-lg" data-w-act="pasteSmart" style="height:40px;padding:3px 7px;" title="Dán (Ctrl+V)">${window.icon('paste', 18)}<span>Dán</span></button>
              <button class="rbtn-sm" data-w-pastemenu="1" style="height:16px;padding:0 8px;font-size:10px;width:100%;" title="Tùy chọn dán &amp; Lịch sử bộ nhớ tạm">▾</button>
            </div>
            <div class="ribbon-group-cols" style="gap:2px;">
              <button class="rbtn-sm" data-w-act="cutSel" style="justify-content:flex-start;padding:0 6px;gap:4px;" title="Cắt (Ctrl+X)">${window.icon('cut', 13)}<span>Cắt</span></button>
              <button class="rbtn-sm" data-w-act="copySel" style="justify-content:flex-start;padding:0 6px;gap:4px;" title="Sao chép (Ctrl+C)">${window.icon('copy', 13)}<span>Sao chép</span></button>
            </div>
            <button class="rbtn-lg ${st.painterStyle ? (st.painterLocked ? 'painter-locked' : 'active') : ''}" data-w-painter="1" title="Nhấp 1 lần: sao chép 1 lượt • Nhấp đúp: giữ chổi (Ctrl+Alt+C/V)">${window.icon('brush', 18)}<span>Chổi định<br>dạng${st.painterLocked ? ' 🔒' : ''}</span></button>
            <button class="rbtn-lg" data-w-typeset="1" title="Dọn dẹp văn bản">${window.icon('typeset', 18)}<span>Dọn dẹp<br>văn bản ▾</span></button>
            <button class="rbtn-lg ${Ink().toolConfig.enabled ? 'active' : ''}" data-w-act="toggleInk" title="Bút Lenovo (Alt+I)">${window.icon('stylus', 18)}<span>Bút Lenovo<br>Chú thích</span></button>
          </div>
          <div class="ribbon-group-label">Bộ nhớ tạm &amp; Công cụ</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-cols">
            <div class="ribbon-row">
              <button type="button" class="rbtn-select font-picker-btn" data-w-font-picker style="width:142px;text-align:left;font-family:${curFontStack};" title="28+ phông chữ Việt offline"><span>${S().escHtml(curFont)}</span><span>▾</span></button>
              <select class="rbtn-select" data-w-size style="width:50px;">${SIZES.map((s) => `<option value="${s}" ${s === 14 ? 'selected' : ''}>${s}</option>`).join('')}</select>
              <button class="rbtn-sm" data-w-act="sizeUp" title="Tăng cỡ chữ"><b>A▲</b></button>
              <button class="rbtn-sm" data-w-act="sizeDown" title="Giảm cỡ chữ">A▼</button>
              <button class="rbtn-sm" data-w-case="1" title="Đổi kiểu chữ HOA/thường"><b>Aa▾</b></button>
              <button class="rbtn-sm" data-w-act="clearFmt" title="Xóa định dạng">${window.icon('clearFmt', 14)}</button>
            </div>
            <div class="ribbon-row">
              <button class="rbtn-sm" data-w-cmd="bold" title="Đậm (Ctrl+B)"><b>B</b></button>
              <button class="rbtn-sm" data-w-cmd="italic" title="Nghiêng (Ctrl+I)"><i>I</i></button>
              <div class="ribbon-split-btn">
                <button class="rbtn-sm" data-w-cmd="underline" title="Gạch chân"><u>U</u></button>
                <button class="rbtn-sm split-chev" data-w-ustyle="1" title="Kiểu gạch chân">▾</button>
              </div>
              <button class="rbtn-sm" data-w-cmd="strikeThrough" data-touch-secondary="1" title="Gạch ngang"><s>S</s></button>
              <button class="rbtn-sm" data-w-cmd="subscript" data-touch-secondary="1" title="Chỉ số dưới (H₂O)">X<sub>2</sub></button>
              <button class="rbtn-sm" data-w-cmd="superscript" data-touch-secondary="1" title="Chỉ số trên (x²)">X<sup>2</sup></button>
              <button class="rbtn-sm" data-w-wordart="1" data-touch-secondary="1" title="Hiệu ứng chữ WordArt">${window.icon('wordArt', 15)}</button>
              <button class="rbtn-sm" data-w-kerning="1" data-touch-secondary="1" title="Khoảng cách ký tự (Kerning)"><b>AV▾</b></button>
              <button class="rcolor-btn" data-w-forecolor title="Màu chữ"><b style="font-size:13px;">A</b><span class="rcolor-bar" style="background:${st.textColor}"></span></button>
              <button class="rcolor-btn" data-w-hilite title="Tô sáng"><span style="font-size:11px;font-weight:700;background:${st.highlightColor};color:#111;padding:0 2px;">ab</span><span class="rcolor-bar" style="background:${st.highlightColor}"></span></button>
            </div>
          </div>
          <div class="ribbon-group-label">Phông chữ</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-cols">
            <div class="ribbon-row">
              <div class="ribbon-split-btn">
                <button class="rbtn-sm" data-w-cmd="insertUnorderedList" title="Dấu đầu dòng">${window.icon('bullets', 14)}</button>
                <button class="rbtn-sm split-chev" data-w-bulletmenu="1" title="8 kiểu đầu dòng">▾</button>
              </div>
              <div class="ribbon-split-btn">
                <button class="rbtn-sm" data-w-cmd="insertOrderedList" title="Đánh số">${window.icon('numbers', 14)}</button>
                <button class="rbtn-sm split-chev" data-w-nummenu="1" title="6 kiểu đánh số">▾</button>
              </div>
              <button class="rbtn-sm" data-w-act="checklist" title="Danh sách tick">${window.icon('checkList', 14)}</button>
              <button class="rbtn-sm" data-w-cmd="outdent" title="Giảm lề">${window.icon('outdent', 14)}</button>
              <button class="rbtn-sm" data-w-cmd="indent" title="Tăng lề">${window.icon('indent', 14)}</button>
              <button class="rbtn-sm" data-w-act="sortAZ" data-touch-secondary="1" title="Sắp xếp A→Z">${window.icon('sortAZ', 15)}</button>
              <button class="rbtn-sm" data-w-spmenu="1" title="Giãn dòng &amp; Khoảng cách trước/sau đoạn">↕ Giãn▾</button>
            </div>
            <div class="ribbon-row">
              <button class="rbtn-sm" data-w-cmd="justifyLeft" title="Căn trái (Ctrl+L)">${window.icon('alignL', 14)}</button>
              <button class="rbtn-sm" data-w-cmd="justifyCenter" title="Căn giữa (Ctrl+E)">${window.icon('alignC', 14)}</button>
              <button class="rbtn-sm" data-w-cmd="justifyRight" title="Căn phải (Ctrl+R)">${window.icon('alignR', 14)}</button>
              <button class="rbtn-sm" data-w-cmd="justifyFull" title="Căn đều 2 bên (Ctrl+J)">${window.icon('alignJ', 14)}</button>
              <button class="rbtn-sm" data-w-act="distribute" data-touch-secondary="1" title="Căn giãn đều dòng">${window.icon('distribute', 14)}</button>
              <button class="rbtn-sm" data-w-indentmenu="1" title="Thụt đầu dòng, Thụt treo (Hanging Indent)">⇥ Lề▾</button>
              <button class="rbtn-sm" data-w-pborder="1" data-touch-secondary="1" title="Khung viền &amp; Nền đoạn văn">${window.icon('paraBorder', 14)}</button>
            </div>
          </div>
          <div class="ribbon-group-label">Đoạn văn &amp; Căn lề</div>
        </div>
        <div class="ribbon-group" data-touch-secondary="1">
          <div class="ribbon-group-content styles-gallery ribbon-scroll-strip" style="max-width:340px;">
            <button class="style-tile" data-w-style="normal"><span class="st-preview" style="font-size:12px;">AaBb</span><span class="st-name">Normal</span></button>
            <button class="style-tile" data-w-style="noSpacing"><span class="st-preview" style="font-size:11.5px;letter-spacing:-0.3px;">AaBb</span><span class="st-name">Không giãn</span></button>
            <button class="style-tile" data-w-style="title"><span class="st-preview" style="font-size:14.5px;font-weight:800;color:#0F172A;">AaBb</span><span class="st-name">Tiêu đề lớn</span></button>
            <button class="style-tile" data-w-style="subtitle"><span class="st-preview" style="font-size:12px;color:#475569;">AaBb</span><span class="st-name">Phụ đề</span></button>
            <button class="style-tile" data-w-style="h1"><span class="st-preview" style="font-size:13.5px;font-weight:700;color:#0D9488;">AaBb</span><span class="st-name">Heading 1</span></button>
            <button class="style-tile" data-w-style="h2"><span class="st-preview" style="font-size:12.5px;font-weight:700;color:#0F766E;">AaBb</span><span class="st-name">Heading 2</span></button>
            <button class="style-tile" data-w-style="h3"><span class="st-preview" style="font-size:11.5px;font-weight:700;">AaBb</span><span class="st-name">Heading 3</span></button>
            <button class="style-tile" data-w-style="quote"><span class="st-preview" style="font-size:11px;font-style:italic;color:#64748B;">"AaBb"</span><span class="st-name">Trích dẫn</span></button>
            <button class="style-tile" data-w-style="code"><span class="st-preview" style="font-size:10.5px;font-family:'JetBrains Mono',monospace;">&lt;code&gt;</span><span class="st-name">Khối Code</span></button>
          </div>
          <div class="ribbon-group-label">Kiểu văn bản</div>
        </div>
        <div class="ribbon-group" data-touch-secondary="1">
          <div class="ribbon-group-content">
            <button class="rbtn-lg ${st.showFind ? 'active' : ''}" data-w-act="toggleFind">${window.icon('replace', 19)}<span>Tìm &amp;<br>Thay thế</span></button>
          </div>
          <div class="ribbon-group-label">Soạn thảo</div>
        </div>`;
    } else if (st.activeTab === 'insert') {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-w-act="coverPage" style="color:var(--accent);">${window.icon('cover', 20)}<span>Trang bìa<br>(4 mẫu)</span></button>
          <button class="rbtn-lg" data-w-act="pageBreak">${window.icon('pageBreak', 20)}<span>Ngắt trang</span></button>
          <button class="rbtn-lg" data-w-act="dropCap" data-touch-secondary="1">${window.icon('dropCap', 20)}<span>Drop Cap<br>Chữ lớn</span></button>
        </div><div class="ribbon-group-label">Trang &amp; Báo chí</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-w-act="insertLatex" style="color:var(--accent);">${window.icon('latex', 22)}<span>LaTeX /<br>KaTeX</span></button>
          <button class="rbtn-lg" data-w-act="insertSymbol" data-touch-secondary="1">${window.icon('symbol', 19)}<span>Ký tự<br>đặc biệt</span></button>
          <button class="rbtn-lg" data-w-act="insertQr">${window.icon('qr', 20)}<span>Mã QR<br>Offline</span></button>
        </div><div class="ribbon-group-label">Toán học &amp; Mã</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-w-act="insertTable">${window.icon('table', 20)}<span>Bảng biểu</span></button>
          <button class="rbtn-lg" data-w-act="insertShape">${window.icon('shape', 20)}<span>Hình khối<br>(49 mẫu)</span></button>
          <button class="rbtn-lg" data-w-act="insertCallout" data-touch-secondary="1">${window.icon('calloutIcon', 20)}<span>Hộp ghi chú<br>(5 kiểu)</span></button>
          <button class="rbtn-lg" data-w-act="insertDivStamp" data-touch-secondary="1">${window.icon('stamp', 20)}<span>Dấu &amp;<br>Kẻ trang trí</span></button>
        </div><div class="ribbon-group-label">Khối, Hộp &amp; Con dấu</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-w-act="insertImage">${window.icon('image', 20)}<span>Hình ảnh<br>SVG/PNG</span></button>
          <button class="rbtn-lg" data-w-act="insertChart">${window.icon('chart', 20)}<span>Biểu đồ</span></button>
          <button class="rbtn-lg" data-w-act="drawPad">${window.icon('pen', 20)}<span>Ký tên<br>Bút Lenovo</span></button>
          <button class="rbtn-lg" data-w-act="insertLink" data-touch-secondary="1">${window.icon('link', 19)}<span>Liên kết</span></button>
          <button class="rbtn-lg" data-w-act="insertDate" data-touch-secondary="1">${window.icon('calendar', 19)}<span>Ngày giờ</span></button>
          <button class="rbtn-lg" data-w-act="editHF" data-touch-secondary="1">${window.icon('header', 19)}<span>Đầu/Chân</span></button>
        </div><div class="ribbon-group-label">Minh họa &amp; Tiện ích</div></div>`;
    } else if (st.activeTab === 'layout') {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-cols">
          <div class="ribbon-row">
            <span style="font-size:11px;">Khổ:</span>
            <select class="rbtn-select" data-w-paper><option value="A4" ${wd.paperSize === 'A4' ? 'selected' : ''}>A4</option><option value="Letter" ${wd.paperSize === 'Letter' ? 'selected' : ''}>Letter</option><option value="Legal" ${wd.paperSize === 'Legal' ? 'selected' : ''}>Legal</option></select>
          </div>
          <div class="ribbon-row">
            <button class="rbtn-sm ${wd.orientation === 'portrait' ? 'active' : ''}" data-w-orient="portrait">Dọc</button>
            <button class="rbtn-sm ${wd.orientation === 'landscape' ? 'active' : ''}" data-w-orient="landscape">Ngang</button>
          </div>
        </div><div class="ribbon-group-label">Khổ giấy &amp; Hướng</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content" style="gap:8px;align-items:center;">
          <div class="margin-inputs-grid">
            <label class="margin-num-field">Trên <input type="number" step="0.1" min="0.5" max="6" data-w-mcm="top" value="${cm.top}"></label>
            <label class="margin-num-field">Dưới <input type="number" step="0.1" min="0.5" max="6" data-w-mcm="bottom" value="${cm.bottom}"></label>
            <label class="margin-num-field">Trái <input type="number" step="0.1" min="0.5" max="6" data-w-mcm="left" value="${cm.left}"></label>
            <label class="margin-num-field">Phải <input type="number" step="0.1" min="0.5" max="6" data-w-mcm="right" value="${cm.right}"></label>
          </div>
          <select class="rbtn-select" data-w-margin-preset style="height:24px;font-size:11px;">
            <option value="">Mẫu lề...</option>
            <option value="normal">Chuẩn (2.0cm)</option>
            <option value="vn">NĐ 30 (Trái 2.5cm)</option>
            <option value="narrow">Hẹp (1.1cm)</option>
            <option value="wide">Rộng (3.2cm)</option>
          </select>
        </div><div class="ribbon-group-label">Căn lề (cm)</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg ${wd.columns === 1 ? 'active' : ''}" data-w-cols="1">${window.icon('pageMode', 18)}<span>1 Cột</span></button>
          <button class="rbtn-lg ${wd.columns === 2 ? 'active' : ''}" data-w-cols="2">${window.icon('columns', 18)}<span>2 Cột</span></button>
          <button class="rbtn-lg ${wd.columns === 3 ? 'active' : ''}" data-w-cols="3">${window.icon('gridLines', 18)}<span>3 Cột</span></button>
        </div><div class="ribbon-group-label">Chia cột</div></div>
        <div class="ribbon-group"><div class="ribbon-group-cols">
          <div class="ribbon-row">
            <select class="rbtn-select" data-w-border>
              <option value="none" ${(wd.pageBorder || 'none') === 'none' ? 'selected' : ''}>Không viền</option>
              <option value="single" ${wd.pageBorder === 'single' ? 'selected' : ''}>Viền đơn</option>
              <option value="double" ${wd.pageBorder === 'double' ? 'selected' : ''}>Viền kép</option>
              <option value="art" ${wd.pageBorder === 'art' ? 'selected' : ''}>Khung vàng</option>
            </select>
            <button class="rbtn-sm" data-w-act="watermark" data-touch-secondary="1">${window.icon('watermark', 13)} Watermark</button>
          </div>
          <div class="ribbon-row paper-swatch-row">
            ${PAPER_COLORS.map((pc) => `<button type="button" class="paper-swatch-btn ${(wd.pageColor || '#FFFFFF').toUpperCase() === pc.hex ? 'active' : ''}" data-w-pcol="${pc.hex}" style="background:${pc.hex};">${pc.label}</button>`).join('')}
            <button class="rbtn-sm" data-w-pagecolor data-touch-secondary="1" title="Chọn màu giấy khác">…</button>
          </div>
        </div><div class="ribbon-group-label">Viền, Màu giấy &amp; Watermark</div></div>`;
    } else if (st.activeTab === 'review') {
      const cCnt = (wd.comments || []).filter((c) => !c.resolved).length;
      const fnCnt = (wd.footnotes || []).length;
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-w-ai="summarize" style="color:var(--accent);">${window.icon('ai', 19)}<span>AI Tóm tắt<br>đoạn chọn</span></button>
          <button class="rbtn-lg" data-w-ai="rewrite">${window.icon('ai', 19)}<span>AI Viết lại<br>mạch lạc</span></button>
          <button class="rbtn-lg" data-w-ai="grammar">${window.icon('ai', 19)}<span>AI Sửa<br>chính tả</span></button>
          <button class="rbtn-lg" data-w-ai="translate">${window.icon('ai', 19)}<span>AI Dịch<br>Anh↔Việt</span></button>
          <button class="rbtn-lg" data-w-ai="latex">${window.icon('latex', 20)}<span>AI Chuyển<br>LaTeX</span></button>
        </div><div class="ribbon-group-label">Trợ lý Gehihi AI</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-w-act="autoToc">${window.icon('toc', 20)}<span>Mục lục<br>tự động</span></button>
          <button class="rbtn-lg" data-w-act="insertFootnote">${window.icon('footnote', 20)}<span>Chú thích<br>chân (${fnCnt})</span></button>
          <button class="rbtn-lg" data-w-act="addComment">${window.icon('comment', 20)}<span>Thêm<br>bình luận</span></button>
          <button class="rbtn-lg ${st.showComments ? 'active' : ''}" data-w-act="toggleComments">${window.icon('panelRight', 19)}<span>Ghi chú<br>(${cCnt})</span></button>
        </div><div class="ribbon-group-label">Tham khảo &amp; Bình luận</div></div>
        <div class="ribbon-group" data-touch-secondary="1"><div class="ribbon-group-content">
          <button class="rbtn-lg ${st.showTts ? 'active' : ''}" data-w-act="toggleTts">${window.icon('speaker', 20)}<span>Đọc thành<br>tiếng</span></button>
          <button class="rbtn-lg" data-w-act="versions">${window.icon('history', 20)}<span>Lịch sử<br>phiên bản</span></button>
          <button class="rbtn-lg" data-w-act="wordStats">${window.icon('info', 20)}<span>Thống kê</span></button>
        </div><div class="ribbon-group-label">Tiện ích</div></div>`;
    } else if (st.activeTab === 'view') {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg ${st.eyeProtection ? 'active' : ''}" data-w-act="toggleEyeCare" style="${st.eyeProtection ? 'color:#166534;' : ''}">${window.icon('eyeCare', 20)}<span>Bảo vệ<br>mắt</span></button>
          <button class="rbtn-lg ${st.twoPageSpread ? 'active' : ''}" data-w-act="toggleTwoPages">${window.icon('twoPages', 20)}<span>Xem hai<br>trang</span></button>
          <button class="rbtn-lg ${st.typewriterMode ? 'active' : ''}" data-w-act="toggleTypewriter">${window.icon('typewriter', 20)}<span>Typewriter<br>Focus</span></button>
          <button class="rbtn-lg" data-w-act="splitView">${window.icon('split', 20)}<span>Split View<br>Chia đôi</span></button>
          <button class="rbtn-lg ${st.darkPaper ? 'active' : ''}" data-w-act="toggleDarkPaper">${window.icon('moon', 20)}<span>Giấy tối</span></button>
        </div><div class="ribbon-group-label">Hiển thị 13-inch</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg ${st.trackChanges ? 'active' : ''}" data-w-act="toggleTrackChanges">${window.icon('trackChanges', 20)}<span>Theo dõi<br>thay đổi</span></button>
          <div class="ribbon-group-cols" style="justify-content:center;gap:4px;">
            <button class="rbtn-sm" data-w-act="acceptChanges" style="color:#0F766E;font-weight:700;">✓ Chấp nhận</button>
            <button class="rbtn-sm" data-w-act="rejectChanges" style="color:#DC2626;font-weight:700;">✕ Từ chối</button>
          </div>
        </div><div class="ribbon-group-label">Track Changes</div></div>
        <div class="ribbon-group"><div class="ribbon-check-col">
          <label class="ribbon-check-item"><input type="checkbox" data-w-chk="ruler" ${st.showRuler ? 'checked' : ''}> Thước kẻ (Ruler)</label>
          <label class="ribbon-check-item"><input type="checkbox" data-w-chk="gridlines" ${st.showGridlines ? 'checked' : ''}> Đường lưới (Gridlines)</label>
          <label class="ribbon-check-item"><input type="checkbox" data-w-chk="nav" ${st.showOutline ? 'checked' : ''}> Thanh điều hướng</label>
        </div><div class="ribbon-group-label">Hiện / Ẩn</div></div>
        <div class="ribbon-group" data-touch-secondary="1"><div class="ribbon-group-content">
          <button class="rbtn-lg ${st.viewMode === 'page' ? 'active' : ''}" data-w-view="page">${window.icon('pageMode', 19)}<span>Trang in</span></button>
          <button class="rbtn-lg ${st.viewMode === 'web' ? 'active' : ''}" data-w-view="web">${window.icon('webMode', 19)}<span>Web</span></button>
          <button class="rbtn-lg ${st.viewMode === 'read' ? 'active' : ''}" data-w-view="read">${window.icon('readMode', 19)}<span>Đọc sách</span></button>
        </div><div class="ribbon-group-label">Bố cục xem</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-w-act="exportDocx">${window.icon('wordBadge', 19)}<span>Xuất<br>.docx</span></button>
          <button class="rbtn-lg" data-w-act="exportMore">${window.icon('export', 19)}<span>Định dạng<br>khác…</span></button>
          <button class="rbtn-lg" data-w-act="exportDoc" data-touch-secondary="1">${window.icon('export', 19)}<span>Xuất<br>(.doc)</span></button>
          <button class="rbtn-lg" data-w-act="exportPdf">${window.icon('pdf', 19)}<span>Xuất PDF</span></button>
        </div><div class="ribbon-group-label">Xuất tệp</div></div>`;
    } else if (st.activeTab === 'table') {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-cols">
          <div class="ribbon-row">
            <button class="rbtn-sm" data-t-act="addRowAbove">+ Dòng trên</button>
            <button class="rbtn-sm" data-t-act="addRowBelow">+ Dòng dưới</button>
            <button class="rbtn-sm" data-t-act="delRow" style="color:var(--danger);">− Dòng</button>
          </div>
          <div class="ribbon-row">
            <button class="rbtn-sm" data-t-act="addColLeft">+ Cột trái</button>
            <button class="rbtn-sm" data-t-act="addColRight">+ Cột phải</button>
            <button class="rbtn-sm" data-t-act="delCol" style="color:var(--danger);">− Cột</button>
          </div>
        </div><div class="ribbon-group-label">Hàng &amp; Cột</div></div>
        <div class="ribbon-group"><div class="ribbon-group-cols">
          <div class="ribbon-row">
            <button class="rbtn-sm" data-t-act="mergeRight">Gộp phải</button>
            <button class="rbtn-sm" data-t-act="mergeDown">Gộp dưới</button>
            <button class="rbtn-sm" data-t-act="splitCell">Tách ô</button>
          </div>
          <div class="ribbon-row">
            <button class="rbtn-sm" data-t-act="vTop">Dọc: Trên</button>
            <button class="rbtn-sm" data-t-act="vMid">Giữa</button>
            <button class="rbtn-sm" data-t-act="vBot">Dưới</button>
          </div>
        </div><div class="ribbon-group-label">Gộp ô &amp; Căn dọc</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content" style="gap:5px;">
          ${TABLE_STYLES.map((ts) => `<button type="button" class="tbl-style-chip" data-t-style="${ts.id}" title="${ts.label}"><span style="display:block;height:8px;background:${ts.headBg};border-bottom:1px solid ${ts.border};"></span><span style="display:block;height:6px;background:${ts.stripe === 'transparent' ? '#FFF' : ts.stripe};"></span></button>`).join('')}
        </div><div class="ribbon-group-label">6 Mẫu Thiết kế bảng</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-sm" data-w-cellcolor>Màu ô</button>
          <button class="rbtn-sm" data-t-act="borderless">Viền mờ</button>
          <button class="rbtn-sm" data-t-act="delTable" style="color:var(--danger);">Xóa bảng</button>
        </div><div class="ribbon-group-label">Tùy chỉnh</div></div>`;
    }

    return `
      <div class="ribbon-shell">
        <div class="ribbon-tabs-bar">
          <button class="ribbon-file-btn" data-w-open-file>Tệp</button>
          ${tabs.map((t) => `<button class="ribbon-tab ${st.activeTab === t.id ? 'active' : ''}" data-w-tab="${t.id}">${t.label}</button>`).join('')}
          <button class="ribbon-tab contextual ${st.activeTab === 'table' ? 'active' : ''}" data-w-tab="table" style="display:${st.inTable ? 'inline-flex' : 'none'}">Thiết kế Bảng</button>
          <div class="ribbon-tab-spacer"></div>
          ${A().renderTouchModeRibbonBtn ? A().renderTouchModeRibbonBtn() : ''}
          <button class="ribbon-collapse-btn" data-w-ribbon-toggle title="Thu gọn / Mở rộng Ribbon">${window.icon(st.ribbonCollapsed ? 'chevronDown' : 'chevronUp', 16)}</button>
        </div>
        <div class="ribbon-body ${st.ribbonCollapsed ? 'collapsed' : ''}">${body}</div>
      </div>`;
  }

  function mountRibbon(ribbonHost, mountEl, file) {
    if (!ribbonHost || !file) return;
    const st = getDocState(file);
    ribbonHost.innerHTML = buildRibbonHtml(file);

    ribbonHost.querySelector('[data-w-open-file]').onclick = () => A().openBackstage();
    ribbonHost.querySelectorAll('.ribbon-body button').forEach((b) => {
      b.onpointerdown = (e) => { saveSelection(file, mountEl); e.preventDefault(); };
    });
    ribbonHost.querySelectorAll('[data-w-tab]').forEach((t) => {
      t.onclick = () => { st.activeTab = t.dataset.wTab; st.ribbonCollapsed = false; mountRibbon(ribbonHost, mountEl, file); };
    });
    ribbonHost.querySelector('[data-w-ribbon-toggle]').onclick = () => {
      st.ribbonCollapsed = !st.ribbonCollapsed;
      mountRibbon(ribbonHost, mountEl, file);
    };

    ribbonHost.querySelectorAll('[data-w-cmd]').forEach((b) => { b.onclick = () => exec(b.dataset.wCmd, null, file, mountEl); });
    ribbonHost.querySelectorAll('[data-w-act]').forEach((b) => { b.onclick = () => runAction(b.dataset.wAct, file, mountEl); });
    ribbonHost.querySelectorAll('[data-w-ai]').forEach((b) => {
      b.onclick = () => openDocAiPreviewModal({ task: b.dataset.wAi, selectedText: '', file, mountEl });
    });

    // Paste Options dropdown (Dán ▾)
    const pasteMenuBtn = ribbonHost.querySelector('[data-w-pastemenu]');
    if (pasteMenuBtn) pasteMenuBtn.onclick = () => openMenuPopover(pasteMenuBtn, 'w-paste-pop', `
      <button type="button" data-pm-act="keep">${window.icon('paste', 14)}<span>Dán giữ định dạng gốc (Ctrl+V)</span></button>
      <button type="button" data-pm-act="merge">${window.icon('brush', 14)}<span>Dán khớp định dạng tài liệu</span></button>
      <button type="button" data-pm-act="plain">${window.icon('pastePlain', 14)}<span>Dán chỉ lấy chữ thuần (Ctrl+Shift+V)</span></button>
      <div class="ctx-sep"></div>
      <button type="button" data-pm-act="history">${window.icon('clipboardHist', 14)}<span>Mở Lịch sử bộ nhớ tạm (Ctrl+Shift+H)</span></button>
    `, (pop, close) => {
      pop.querySelectorAll('[data-pm-act]').forEach((b) => {
        b.onclick = () => {
          const act = b.dataset.pmAct;
          close();
          if (act === 'history') A().openClipboardHistory();
          else pasteFromSystem(act, file, mountEl);
        };
      });
    });

    // Visual 28-Font Picker
    const fpBtn = ribbonHost.querySelector('[data-w-font-picker]');
    if (fpBtn) fpBtn.onclick = () => {
      saveSelection(file, mountEl);
      if (F()) F().openPicker({
        anchorEl: fpBtn,
        currentFont: st.currentFont || 'Times New Roman',
        onSelect: (entry) => applyFontFamily(entry, file, mountEl)
      });
    };

    // Change Case (Aa▾)
    const caseBtn = ribbonHost.querySelector('[data-w-case]');
    if (caseBtn) caseBtn.onclick = () => openMenuPopover(caseBtn, 'w-case-pop', `
      <button type="button" data-case="upper"><b>CHỮ HOA</b> (UPPERCASE)</button>
      <button type="button" data-case="lower">chữ thường (lowercase)</button>
      <button type="button" data-case="title">Viết Hoa Đầu Mỗi Từ</button>
      <button type="button" data-case="sentence">Viết hoa chữ đầu câu</button>
      <button type="button" data-case="toggle">đẢO hOA / tHƯỜNG</button>
    `, (pop, close) => {
      pop.querySelectorAll('[data-case]').forEach((b) => { b.onclick = () => { applyChangeCase(b.dataset.case, file, mountEl); close(); }; });
    });

    // Underline Styles (U▾)
    const uBtn = ribbonHost.querySelector('[data-w-ustyle]');
    if (uBtn) uBtn.onclick = () => openMenuPopover(uBtn, 'w-ustyle-pop', `
      <button type="button" data-us="single"><span style="text-decoration:underline;">Gạch chân đơn</span></button>
      <button type="button" data-us="double"><span style="text-decoration:underline double;">Gạch chân đôi (Double)</span></button>
      <button type="button" data-us="wavy"><span style="text-decoration:underline wavy;">Gạch lượn sóng (Wavy)</span></button>
      <button type="button" data-us="dashed"><span style="text-decoration:underline dashed;">Gạch nét đứt (Dashed)</span></button>
      <button type="button" data-us="dotted"><span style="text-decoration:underline dotted;">Gạch chấm (Dotted)</span></button>
      <button type="button" data-us="redWavy"><span style="text-decoration:underline wavy #DC2626;">Gạch sóng đỏ nhấn mạnh</span></button>
      <button type="button" data-us="none">Bỏ gạch chân</button>
    `, (pop, close) => {
      pop.querySelectorAll('[data-us]').forEach((b) => { b.onclick = () => { applyUnderlineStyle(b.dataset.us, file, mountEl); close(); }; });
    });

    // WordArt Text Effects (A✨)
    const waBtn = ribbonHost.querySelector('[data-w-wordart]');
    if (waBtn) waBtn.onclick = () => openMenuPopover(waBtn, 'w-wordart-pop', WORDART_EFFECTS.map((ef) => `
      <button type="button" data-wa="${ef.id}"><span style="font-size:15px;${ef.preview}">Abc</span><span style="font-size:11.5px;margin-left:auto;color:var(--text-secondary);">${ef.label}</span></button>
    `).join(''), (pop, close) => {
      pop.querySelectorAll('[data-wa]').forEach((b) => { b.onclick = () => { applyTextEffect(b.dataset.wa, file, mountEl); close(); }; });
    });

    // Character Spacing / Kerning (AV▾)
    const kBtn = ribbonHost.querySelector('[data-w-kerning]');
    if (kBtn) kBtn.onclick = () => openMenuPopover(kBtn, 'w-kern-pop', `
      <button type="button" data-kern="-0.6px"><span style="letter-spacing:-0.6px;">Co hẹp (−0.6px)</span></button>
      <button type="button" data-kern="0px"><span>Bình thường (0px)</span></button>
      <button type="button" data-kern="0.8px"><span style="letter-spacing:0.8px;">Thoáng (+0.8px)</span></button>
      <button type="button" data-kern="2px"><span style="letter-spacing:2px;">Rộng (+2px)</span></button>
      <button type="button" data-kern="4px"><span style="letter-spacing:4px;">Rất rộng (+4px)</span></button>
    `, (pop, close) => {
      pop.querySelectorAll('[data-kern]').forEach((b) => { b.onclick = () => { applyInlineSpanStyle({ letterSpacing: b.dataset.kern }, '', file, mountEl); close(); }; });
    });

    // Multi-style Bullets (•▾)
    const bulBtn = ribbonHost.querySelector('[data-w-bulletmenu]');
    if (bulBtn) bulBtn.onclick = () => openMenuPopover(bulBtn, 'w-bul-pop', `
      <div class="sym-cat-title" style="margin:2px 6px 4px;">8 kiểu đầu dòng (Bullets)</div>
      <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:4px;">
        ${[['disc', '•', 'Tròn đặc'], ['circle', '○', 'Tròn rỗng'], ['square', '■', 'Vuông'], ['diamond', '◆', 'Kim cương'], ['arrow', '➤', 'Mũi tên'], ['check', '✓', 'Dấu tích'], ['star', '★', 'Ngôi sao'], ['tri', '▸', 'Tam giác']].map(([k, ch, lbl]) => `<button type="button" data-bul="${k}" title="${lbl}" style="justify-content:center;font-size:16px;height:36px;">${ch}</button>`).join('')}
      </div>
    `, (pop, close) => {
      pop.querySelectorAll('[data-bul]').forEach((b) => { b.onclick = () => { applyBulletStyle(b.dataset.bul, file, mountEl); close(); }; });
    });

    // Multi-style Numbering (1.▾)
    const numBtn = ribbonHost.querySelector('[data-w-nummenu]');
    if (numBtn) numBtn.onclick = () => openMenuPopover(numBtn, 'w-num-pop', `
      <button type="button" data-num="decimal">1, 2, 3 (Số thường)</button>
      <button type="button" data-num="decimal-leading-zero">01, 02, 03 (Hai chữ số)</button>
      <button type="button" data-num="upper-roman">I, II, III (La Mã hoa)</button>
      <button type="button" data-num="lower-roman">i, ii, iii (La Mã thường)</button>
      <button type="button" data-num="upper-alpha">A, B, C (Chữ hoa)</button>
      <button type="button" data-num="lower-alpha">a, b, c (Chữ thường)</button>
    `, (pop, close) => {
      pop.querySelectorAll('[data-num]').forEach((b) => { b.onclick = () => { applyNumberStyle(b.dataset.num, file, mountEl); close(); }; });
    });

    // Line & Paragraph Spacing Menu (Before/After + 8 Line Heights)
    const spBtn = ribbonHost.querySelector('[data-w-spmenu]');
    if (spBtn) spBtn.onclick = () => openMenuPopover(spBtn, 'w-sp-pop', `
      <div class="sym-cat-title" style="margin:2px 6px 4px;">Giãn dòng (Line Height)</div>
      <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:3px;margin-bottom:6px;">
        ${['1.0', '1.15', '1.3', '1.5', '1.75', '2.0', '2.5', '3.0'].map((lh) => `<button type="button" data-lh="${lh}" style="justify-content:center;font-size:11.5px;">${lh}</button>`).join('')}
      </div>
      <div class="sym-cat-title" style="margin:4px 6px;">Khoảng cách Trước đoạn (Before)</div>
      <div style="display:flex;gap:3px;margin-bottom:6px;">
        ${['0pt', '6pt', '12pt', '18pt', '24pt'].map((v) => `<button type="button" data-mt="${v}" style="justify-content:center;font-size:11px;padding:4px 6px;">${v}</button>`).join('')}
      </div>
      <div class="sym-cat-title" style="margin:4px 6px;">Khoảng cách Sau đoạn (After)</div>
      <div style="display:flex;gap:3px;margin-bottom:6px;">
        ${['0pt', '6pt', '8pt', '12pt', '18pt'].map((v) => `<button type="button" data-mb="${v}" style="justify-content:center;font-size:11px;padding:4px 6px;">${v}</button>`).join('')}
      </div>
      <button type="button" data-sp-reset="1" style="color:var(--accent);font-weight:600;">Xóa giãn trước/sau (No Spacing)</button>
    `, (pop, close) => {
      pop.querySelectorAll('[data-lh]').forEach((b) => { b.onclick = () => { applyParagraphSpacing('lineHeight', b.dataset.lh, file, mountEl); close(); }; });
      pop.querySelectorAll('[data-mt]').forEach((b) => { b.onclick = () => { applyParagraphSpacing('marginTop', b.dataset.mt, file, mountEl); close(); }; });
      pop.querySelectorAll('[data-mb]').forEach((b) => { b.onclick = () => { applyParagraphSpacing('marginBottom', b.dataset.mb, file, mountEl); close(); }; });
      pop.querySelector('[data-sp-reset]').onclick = () => { applyParagraphSpacing('reset', '', file, mountEl); close(); };
    });

    // Indentation Menu (First-line / Hanging / Block)
    const indBtn = ribbonHost.querySelector('[data-w-indentmenu]');
    if (indBtn) indBtn.onclick = () => openMenuPopover(indBtn, 'w-ind-pop', `
      <button type="button" data-ind="first">⇥ Thụt đầu dòng (1.27 cm)</button>
      <button type="button" data-ind="hanging">↩ Thụt dòng thứ 2 (Hanging Indent)</button>
      <button type="button" data-ind="block">‖ Thụt khối trích dẫn 2 bên (1.2 cm)</button>
      <button type="button" data-ind="plus">+ Tăng thụt đầu dòng (+0.5 cm)</button>
      <button type="button" data-ind="clear">✕ Xóa thụt lề đoạn</button>
    `, (pop, close) => {
      pop.querySelectorAll('[data-ind]').forEach((b) => { b.onclick = () => { applyIndentMode(b.dataset.ind, file, mountEl); close(); }; });
    });

    // Paragraph Borders & Pastel Shading
    const pbBtn = ribbonHost.querySelector('[data-w-pborder]');
    if (pbBtn) pbBtn.onclick = () => openMenuPopover(pbBtn, 'w-pb-pop', `
      <button type="button" data-pb="box">▭ Đóng khung viền đơn quanh đoạn</button>
      <button type="button" data-pb="shadowBox">❐ Khung đổ bóng nổi</button>
      <button type="button" data-pb="leftBar">▍ Viền trái nhấn mạnh xanh</button>
      <button type="button" data-pb="topBottom">═ Viền trên &amp; dưới đoạn</button>
      <button type="button" data-pb="bottomLine">＿ Đường kẻ chân đoạn</button>
      <div class="sym-cat-title" style="margin:6px 6px 4px;">Tô nền đoạn (Shading)</div>
      <div style="display:flex;gap:5px;padding:0 6px 6px;">
        ${['#EFF6FF', '#FEF9C3', '#ECFDF5', '#FCE7F3', '#F5F3FF', '#F1F5F9'].map((hx) => `<button type="button" class="swatch" data-pb="bg:${hx}" style="background:${hx};"></button>`).join('')}
      </div>
      <button type="button" data-pb="clear" style="color:var(--danger);">✕ Xóa khung &amp; màu nền đoạn</button>
    `, (pop, close) => {
      pop.querySelectorAll('[data-pb]').forEach((b) => { b.onclick = () => { applyParagraphBorder(b.dataset.pb, file, mountEl); close(); }; });
    });

    // Format Painter: single click vs double click (continuous lock)
    const pBtn = ribbonHost.querySelector('[data-w-painter]');
    if (pBtn) {
      pBtn.onclick = () => {
        clearTimeout(painterClickTimer);
        painterClickTimer = setTimeout(() => armFormatPainter(false, file, mountEl), 210);
      };
      pBtn.ondblclick = (e) => {
        e.preventDefault();
        clearTimeout(painterClickTimer);
        armFormatPainter(true, file, mountEl);
      };
    }

    // Typesetting popover
    const tsBtn = ribbonHost.querySelector('[data-w-typeset]');
    if (tsBtn) tsBtn.onclick = () => showTypesetPopover(tsBtn, file, mountEl);

    ribbonHost.querySelectorAll('[data-w-style]').forEach((b) => {
      b.onclick = () => {
        const k = b.dataset.wStyle;
        if (k === 'normal') { exec('formatBlock', 'P', file, mountEl); applyParagraphSpacing('lineHeight', '1.5', file, mountEl); }
        else if (k === 'noSpacing') { exec('formatBlock', 'P', file, mountEl); applyParagraphSpacing('reset', '', file, mountEl); }
        else if (k === 'title') {
          exec('formatBlock', 'H1', file, mountEl);
          const blk = getCurrentBlock(mountEl);
          if (blk) { blk.style.fontSize = '24pt'; blk.style.textAlign = 'center'; blk.style.color = '#0F172A'; pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl); }
        }
        else if (k === 'subtitle') {
          exec('formatBlock', 'P', file, mountEl);
          const blk = getCurrentBlock(mountEl);
          if (blk) { blk.style.fontSize = '15pt'; blk.style.textAlign = 'center'; blk.style.color = '#475569'; blk.style.fontStyle = 'italic'; pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl); }
        }
        else if (k === 'h1') exec('formatBlock', 'H1', file, mountEl);
        else if (k === 'h2') exec('formatBlock', 'H2', file, mountEl);
        else if (k === 'h3') exec('formatBlock', 'H3', file, mountEl);
        else if (k === 'quote') exec('formatBlock', 'BLOCKQUOTE', file, mountEl);
        else if (k === 'code') insertHtmlAtCursor('<pre class="doc-code-block">// Nhập đoạn mã nguồn...</pre><p><br></p>', file, mountEl);
        else if (k === 'callout') openCalloutPickerModal(file, mountEl);
      };
    });
    ribbonHost.querySelectorAll('[data-t-act]').forEach((b) => { b.onclick = () => tableAction(b.dataset.tAct, file, mountEl); });
    ribbonHost.querySelectorAll('[data-t-style]').forEach((b) => { b.onclick = () => applyTableStylePreset(b.dataset.tStyle, file, mountEl); });

    const sizeSel = ribbonHost.querySelector('[data-w-size]');
    if (sizeSel) sizeSel.onchange = () => applyFontSizePt(Number(sizeSel.value), file, mountEl);

    const foreBtn = ribbonHost.querySelector('[data-w-forecolor]');
    if (foreBtn) foreBtn.onclick = () => showColorPopover(foreBtn, (c) => { st.textColor = c === 'transparent' ? '#000000' : c; exec('foreColor', st.textColor, file, mountEl); foreBtn.querySelector('.rcolor-bar').style.background = st.textColor; }, 'Màu chữ (32 màu)');
    const hilBtn = ribbonHost.querySelector('[data-w-hilite]');
    if (hilBtn) hilBtn.onclick = () => showColorPopover(hilBtn, (c) => { st.highlightColor = c; exec('hiliteColor', c, file, mountEl); hilBtn.querySelector('.rcolor-bar').style.background = c === 'transparent' ? '#FFFFFF' : c; }, 'Tô sáng chữ');
    const cellBtn = ribbonHost.querySelector('[data-w-cellcolor]');
    if (cellBtn) cellBtn.onclick = () => showColorPopover(cellBtn, (c) => { if (st.activeCell) { st.activeCell.style.background = c; pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl); } }, 'Màu nền ô');
    const pageColBtn = ribbonHost.querySelector('[data-w-pagecolor]');
    if (pageColBtn) pageColBtn.onclick = () => showColorPopover(pageColBtn, (c) => { file.wordData.pageColor = c === 'transparent' ? '#FFFFFF' : c; st.eyeProtection = false; A().scheduleSave(file); A().render(); }, 'Màu trang giấy');

    ribbonHost.querySelectorAll('[data-w-pcol]').forEach((b) => {
      b.onclick = () => {
        file.wordData.pageColor = b.dataset.wPcol;
        st.eyeProtection = false;
        A().scheduleSave(file);
        A().render();
      };
    });

    // 4 Direct Margin Numeric Inputs (cm)
    const applyLiveMargins = () => {
      const m = getMarginsPx(file.wordData);
      const paper = mountEl && mountEl.querySelector('.word-paper');
      if (paper) paper.style.padding = `${m.top}px ${m.right}px ${m.bottom}px ${m.left}px`;
      const leftShade = mountEl && mountEl.querySelector('.ruler-margin-shade.left');
      const rightShade = mountEl && mountEl.querySelector('.ruler-margin-shade.right');
      if (leftShade) leftShade.style.width = m.left + 'px';
      if (rightShade) rightShade.style.width = m.right + 'px';
    };
    ribbonHost.querySelectorAll('[data-w-mcm]').forEach((inp) => {
      inp.oninput = () => {
        if (!file.wordData.customMarginsCm) file.wordData.customMarginsCm = getMarginsCm(file.wordData);
        const side = inp.dataset.wMcm;
        const val = Math.max(0.5, Math.min(6.0, Number(inp.value) || 1.5));
        file.wordData.customMarginsCm[side] = val;
        applyLiveMargins();
        A().scheduleSave(file);
      };
    });
    const mPreset = ribbonHost.querySelector('[data-w-margin-preset]');
    if (mPreset) {
      mPreset.onchange = () => {
        if (!mPreset.value) return;
        file.wordData.margins = mPreset.value;
        file.wordData.customMarginsCm = null;
        A().scheduleSave(file);
        A().render();
      };
    }

    const paperSel = ribbonHost.querySelector('[data-w-paper]');
    if (paperSel) paperSel.onchange = () => { file.wordData.paperSize = paperSel.value; A().scheduleSave(file); A().render(); };
    const borderSel = ribbonHost.querySelector('[data-w-border]');
    if (borderSel) borderSel.onchange = () => { file.wordData.pageBorder = borderSel.value; A().scheduleSave(file); A().render(); };
    ribbonHost.querySelectorAll('[data-w-orient]').forEach((b) => { b.onclick = () => { file.wordData.orientation = b.dataset.wOrient; A().scheduleSave(file); A().render(); }; });
    ribbonHost.querySelectorAll('[data-w-cols]').forEach((b) => { b.onclick = () => { file.wordData.columns = Number(b.dataset.wCols); A().scheduleSave(file); A().render(); }; });
    ribbonHost.querySelectorAll('[data-w-view]').forEach((b) => { b.onclick = () => { st.viewMode = b.dataset.wView; A().render(); }; });

    // View tab checkboxes: Ruler, Gridlines, Navigation Pane
    ribbonHost.querySelectorAll('[data-w-chk]').forEach((chk) => {
      chk.onchange = () => {
        const k = chk.dataset.wChk;
        if (k === 'ruler') st.showRuler = chk.checked;
        else if (k === 'gridlines') st.showGridlines = chk.checked;
        else if (k === 'nav') st.showOutline = chk.checked;
        A().render();
      };
    });
    if (A().setupRibbonTouchOverflow) A().setupRibbonTouchOverflow(ribbonHost);
  }

  function renderRuler(file) {
    const st = getDocState(file);
    const wd = file.wordData;
    if (!st.showRuler || st.viewMode !== 'page') return '';
    const base = PAPER_PX[wd.paperSize] || PAPER_PX.A4;
    const width = wd.orientation === 'landscape' ? base.h : base.w;
    const m = getMarginsPx(wd);
    const maxCm = Math.floor(width / CM_TO_PX);
    let ticks = '';
    for (let i = 0; i <= maxCm; i++) {
      const x = i * CM_TO_PX;
      ticks += `<span class="ruler-tick" style="left:${x}px;height:8px;"></span>`;
      if (i > 0 && i < maxCm) ticks += `<span class="ruler-num" style="left:${x}px;">${i}</span>`;
      if (i < maxCm) ticks += `<span class="ruler-tick" style="left:${x + CM_TO_PX / 2}px;height:4px;"></span>`;
    }
    return `<div class="word-ruler-bar"><div class="word-ruler-track" style="width:${width}px;transform:scaleX(${st.zoom / 100});transform-origin:center;"><div class="ruler-margin-shade left" style="left:0;width:${m.left}px;"></div><div class="ruler-margin-shade right" style="right:0;width:${m.right}px;"></div>${ticks}</div></div>`;
  }

  function renderFootnotesSection(file) {
    const list = (file.wordData && file.wordData.footnotes) || [];
    if (!list.length) return '';
    return `
      <div class="doc-footnotes-section" contenteditable="false">
        ${list.map((fn, idx) => `
          <div class="doc-fn-item" data-fn-entry="${fn.id}">
            <span class="doc-fn-num" data-fn-back="${fn.id}" title="Nhảy lên vị trí trích dẫn">[${idx + 1}]</span>
            <span style="flex:1;">${S().escHtml(fn.text)}</span>
            <button type="button" class="icon-act" style="width:18px;height:18px;opacity:0.65;" data-fn-del="${fn.id}" title="Xóa chú thích">${window.icon('close', 11)}</button>
          </div>`).join('')}
      </div>`;
  }

  function renderCommentsPane(file) {
    const st = getDocState(file);
    if (!st.showComments) return '';
    const list = file.wordData.comments || [];
    return `
      <aside class="word-comments-pane">
        <div class="pane-header">
          <span>Ghi chú / Bình luận (${list.length})</span>
          <div style="display:flex;gap:4px;">
            <button class="icon-act" style="width:24px;height:24px;" data-pane-add-comment title="Thêm">${window.icon('plus', 14)}</button>
            <button class="icon-act" style="width:24px;height:24px;" data-pane-close-comments>${window.icon('close', 13)}</button>
          </div>
        </div>
        <div class="word-comments-list">
          ${list.length ? list.map((c) => `
            <div class="comment-card ${c.resolved ? 'resolved' : ''}" data-cm-jump="${c.id}">
              <div class="comment-meta"><span>${S().formatDate(c.createdAt)}</span><span>${c.resolved ? '✓ Đã xong' : 'Đang mở'}</span></div>
              ${c.quote ? `<div class="comment-quote">"${S().escHtml(c.quote)}"</div>` : ''}
              <div style="line-height:1.45;margin-bottom:6px;">${S().escHtml(c.text)}</div>
              <div style="display:flex;gap:6px;">
                <button class="btn btn-sm" style="height:23px;font-size:11px;" data-cm-resolve="${c.id}">${c.resolved ? 'Mở lại' : 'Xong'}</button>
                <button class="btn btn-sm btn-danger" style="height:23px;font-size:11px;" data-cm-del="${c.id}">Xóa</button>
              </div>
            </div>`).join('') : '<div style="padding:14px;color:var(--text-muted);font-size:12px;">Chưa có ghi chú nào.</div>'}
        </div>
      </aside>`;
  }

  /* ==================== MAIN PANE RENDER ==================== */
  function render(mountEl, file, opts = {}) {
    if (!mountEl || !file) return;
    if (!file.wordData) file.wordData = S().defaultWordData();
    const st = getDocState(file);
    if (st.inkHandle && st.inkHandle.destroy) st.inkHandle.destroy();

    if (opts.ribbonHost) {
      mountRibbon(opts.ribbonHost, mountEl, file);
    }

    const wd = file.wordData;
    if (!Array.isArray(wd.inkStrokes)) wd.inkStrokes = [];
    if (!Array.isArray(wd.footnotes)) wd.footnotes = [];
    if (wd.inkVisible == null) wd.inkVisible = true;

    const base = PAPER_PX[wd.paperSize] || PAPER_PX.A4;
    const singleW = wd.orientation === 'landscape' ? base.h : base.w;
    const pH = wd.orientation === 'landscape' ? base.w : base.h;
    const m = getMarginsPx(wd);
    const pW = st.twoPageSpread ? (singleW * 2 + 28) : singleW;
    const scale = st.viewMode === 'page' ? st.zoom / 100 : 1;
    const borderCls = wd.pageBorder && wd.pageBorder !== 'none' ? `border-${wd.pageBorder}` : '';

    let contentColStyle = '';
    if (st.twoPageSpread) {
      contentColStyle = `column-count:2;column-gap:${m.left + m.right + 28}px;`;
    } else if (wd.columns === 2 || wd.columns === 3) {
      contentColStyle = `column-count:${wd.columns};column-gap:28px;column-rule:1px solid #E5E7EB;`;
    }

    const paperClasses = [
      'word-paper',
      borderCls,
      st.darkPaper ? 'dark-paper' : '',
      st.eyeProtection ? 'eye-care-paper' : '',
      st.showGridlines ? 'show-gridlines' : '',
      st.twoPageSpread ? 'two-page-spread' : '',
      st.viewMode === 'web' ? 'web-mode' : st.viewMode === 'read' ? 'read-mode' : ''
    ].filter(Boolean).join(' ');

    mountEl.innerHTML = `
      <div class="word-shell">
        ${st.showOutline ? `
          <aside class="word-nav-pane">
            <div class="pane-header"><span>Thanh điều hướng</span><button class="icon-act" style="width:22px;height:22px;" data-pane-close-outline>${window.icon('close', 13)}</button></div>
            <div class="word-outline-list"></div>
          </aside>` : ''}
        <div class="word-editor-col">
          ${Ink().renderInkToolbarHtml({ visible: wd.inkVisible, strokeCount: wd.inkStrokes.length, onPrefix: file.id, surfaceId: file.id })}
          ${st.trackChanges ? `<div class="ink-floating-bar" style="background:rgba(15,118,110,0.08);">
            <span class="ink-badge" style="background:rgba(15,118,110,0.16);color:#0F766E;">${window.icon('trackChanges', 14)} Đang theo dõi thay đổi (Track Changes)</span>
            <span style="font-size:11.5px;color:var(--text-secondary);">Chữ mới gạch xanh, chữ xóa gạch đỏ.</span>
            <button type="button" class="btn btn-sm" style="margin-left:auto;color:#0F766E;" data-tc-bar="accept">✓ Chấp nhận tất cả</button>
            <button type="button" class="btn btn-sm btn-danger" data-tc-bar="reject">✕ Từ chối tất cả</button>
          </div>` : ''}
          ${renderRuler(file)}
          ${st.showFind ? `
            <div class="word-find-bar">
              <input type="text" data-find-inp value="${S().escHtml(st.findQuery || '')}" placeholder="Tìm kiếm (Enter)...">
              <span class="find-count-pill" data-find-count></span>
              <button type="button" class="btn btn-sm" data-find-prev title="Kết quả trước (Shift+Enter)" style="padding:0 7px;">▲</button>
              <button type="button" class="btn btn-sm" data-find-next title="Kết quả kế tiếp (Enter)" style="padding:0 7px;">▼</button>
              <button type="button" class="btn btn-sm ${st.findCase ? 'btn-primary' : ''}" data-find-case title="Phân biệt chữ HOA / thường" style="padding:0 7px;font-weight:700;">Aa</button>
              <input type="text" data-replace-inp value="${S().escHtml(st.findReplace || '')}" placeholder="Thay thế bằng...">
              <button type="button" class="btn btn-sm" data-replace-one>Thay 1</button>
              <button type="button" class="btn btn-sm btn-primary" data-replace-all>Thay tất cả</button>
              <button type="button" class="icon-act" data-find-close title="Đóng (Esc)">${window.icon('close', 15)}</button>
            </div>` : ''}
          ${st.showTts ? `
            <div class="word-tts-bar">
              ${window.icon('speaker', 16)}<strong>Đọc thành tiếng:</strong>
              <button class="btn btn-sm btn-primary" data-tts-play>▶ Đọc bài</button>
              <button class="btn btn-sm" data-tts-stop>■ Dừng</button>
              <select class="rbtn-select" data-tts-rate style="width:74px;">
                <option value="0.8" ${st.ttsRate === 0.8 ? 'selected' : ''}>0.8x</option>
                <option value="1" ${st.ttsRate === 1 ? 'selected' : ''}>1.0x</option>
                <option value="1.25" ${st.ttsRate === 1.25 ? 'selected' : ''}>1.25x</option>
                <option value="1.5" ${st.ttsRate === 1.5 ? 'selected' : ''}>1.5x</option>
              </select>
              <button class="icon-act" data-tts-close style="margin-left:auto;">${window.icon('close', 14)}</button>
            </div>` : ''}
          <div class="word-scroller ${st.typewriterMode ? 'typewriter-scroll' : ''}">
            <div class="word-zoom-spacer" style="width:${st.viewMode === 'page' ? Math.round(pW * scale) + 'px' : '100%'};">
              <div class="word-paper-zoom" style="width:${st.viewMode === 'page' ? pW + 'px' : '100%'};transform:${st.viewMode === 'page' ? `scale(${scale})` : 'none'};">
                <div class="${paperClasses}"
                     style="width:${pW}px; min-height:${pH}px; padding:${m.top}px ${m.right}px ${m.bottom}px ${m.left}px; background:${st.eyeProtection ? '#CCE8CF' : (wd.pageColor || '#FFFFFF')};">
                  ${wd.watermark ? `<div class="word-watermark"><span>${S().escHtml(wd.watermark)}</span></div>` : ''}
                  <div class="word-hf word-header-ed" contenteditable="true" data-placeholder="Tiêu đề đầu trang (Header)...">${S().escHtml(wd.header || '')}</div>
                  <div class="word-content ${st.typewriterMode ? 'typewriter-dim' : ''} ${st.painterStyle ? 'painter-cursor' : ''}" contenteditable="true" spellcheck="false"
                       style="${contentColStyle}">${wd.html || '<p><br></p>'}</div>
                  ${renderFootnotesSection(file)}
                  <div class="word-hf footer">
                    <div class="word-footer-ed" contenteditable="true" data-placeholder="Chân trang (Footer)..." style="flex:1;outline:none;">${S().escHtml(wd.footer || '')}</div>
                    <span style="font-size:10.5px;color:#9CA3AF;margin-left:12px;">${st.twoPageSpread ? 'Trang 1 – 2' : 'Trang 1'}</span>
                  </div>
                </div>
              </div>
            </div>
          </div>
        </div>
        ${renderCommentsPane(file)}
      </div>`;

    bindPaneEvents(mountEl, file, pW, pH);
    syncZoomSpacer(file, mountEl);
    requestAnimationFrame(() => syncZoomSpacer(file, mountEl));
    if (st.showOutline) refreshOutline(file, mountEl);
    if (st.showFind && st.findQuery) runLiveFind(file, mountEl, true);
  }

  function bindPaneEvents(mountEl, file, pW, pH) {
    const st = getDocState(file);
    const wd = file.wordData;
    const paperEl = mountEl.querySelector('.word-paper');
    const scrollerEl = mountEl.querySelector('.word-scroller');
    const ed = getEditorEl(mountEl);

    Ink().bindInkToolbar(mountEl, {
      surfaceId: file.id,
      getStrokes: () => wd.inkStrokes || [],
      setStrokes: (next) => { wd.inkStrokes = next; file.updatedAt = Date.now(); A().scheduleSave(file); },
      isVisible: () => wd.inkVisible !== false,
      setVisible: (v) => { wd.inkVisible = v; file.updatedAt = Date.now(); A().scheduleSave(file); },
      onRefresh: () => A().render()
    });

    if (paperEl) {
      st.inkHandle = Ink().attachSurface({
        surfaceId: file.id,
        hostEl: paperEl,
        scrollerEl,
        logicalW: pW,
        logicalH: Math.max(pH, paperEl.offsetHeight || pH),
        getStrokes: () => wd.inkStrokes || [],
        setStrokes: (next) => {
          wd.inkStrokes = next;
          file.updatedAt = Date.now();
          A().scheduleSave(file);
          const visLbl = mountEl.querySelector('[data-ink-vis]');
          if (visLbl && visLbl.parentElement && visLbl.parentElement.lastChild) {
            visLbl.parentElement.lastChild.textContent = ` Hiện lớp (${next.length})`;
          }
          const uBtn = mountEl.querySelector('[data-ink-undo]');
          const rBtn = mountEl.querySelector('[data-ink-redo]');
          const cBtn = mountEl.querySelector('[data-ink-clear]');
          if (uBtn) uBtn.disabled = !(Ink().canUndo(file.id) || next.length > 0);
          if (rBtn) rBtn.disabled = !Ink().canRedo(file.id);
          if (cBtn) cBtn.disabled = !next.length;
        },
        isVisible: () => wd.inkVisible !== false,
        getZoom: () => st.zoom,
        onRefreshToolbar: () => A().render(),
        onSetZoom: (z, opts) => {
          setZoom(z, file, mountEl, opts);
        }
      });

      // PC Word Left-Margin Click -> select whole paragraph at that Y coordinate
      paperEl.addEventListener('pointerdown', (e) => {
        if (e.button !== 0 || !ed || e.target !== paperEl) return;
        const er = ed.getBoundingClientRect();
        if (e.clientX < er.left && e.clientY >= er.top && e.clientY <= er.bottom) {
          const hit = Array.from(ed.children).find((ch) => {
            const r = ch.getBoundingClientRect();
            return e.clientY >= r.top - 4 && e.clientY <= r.bottom + 4;
          });
          if (hit) {
            e.preventDefault();
            ed.focus();
            const sel = window.getSelection();
            const r = document.createRange();
            r.selectNodeContents(hit);
            sel.removeAllRanges();
            sel.addRange(r);
            saveSelection(file, mountEl);
            setTimeout(() => maybeShowFloatingToolbar(file, mountEl), 25);
          }
        }
      });
    }

    mountEl.querySelectorAll('[data-tc-bar]').forEach((b) => {
      b.onclick = () => acceptOrRejectAllChanges(b.dataset.tcBar, file, mountEl);
    });

    // Footnote delete & jump back
    mountEl.querySelectorAll('[data-fn-back]').forEach((el) => {
      el.onclick = () => {
        const ref = ed && ed.querySelector(`.doc-fn-ref[data-fn-id="${el.dataset.fnBack}"]`);
        if (ref) ref.scrollIntoView({ behavior: 'smooth', block: 'center' });
      };
    });
    mountEl.querySelectorAll('[data-fn-del]').forEach((btn) => {
      btn.onclick = () => {
        const fid = btn.dataset.fnDel;
        wd.footnotes = (wd.footnotes || []).filter((x) => x.id !== fid);
        if (ed) {
          const ref = ed.querySelector(`.doc-fn-ref[data-fn-id="${fid}"]`);
          if (ref) ref.remove();
          wd.footnotes.forEach((fItem, i) => {
            const rEl = ed.querySelector(`.doc-fn-ref[data-fn-id="${fItem.id}"]`);
            if (rEl) rEl.textContent = `[${i + 1}]`;
          });
          wd.html = getCleanEditorHtml(ed);
        }
        A().scheduleSave(file);
        A().render();
      };
    });

    const closeOut = mountEl.querySelector('[data-pane-close-outline]');
    if (closeOut) closeOut.onclick = () => { st.showOutline = false; A().render(); };
    const closeCm = mountEl.querySelector('[data-pane-close-comments]');
    if (closeCm) closeCm.onclick = () => { st.showComments = false; A().render(); };
    const addCm = mountEl.querySelector('[data-pane-add-comment]');
    if (addCm) addCm.onclick = () => promptAddComment(file, mountEl);

    mountEl.querySelectorAll('[data-cm-jump]').forEach((card) => {
      card.onclick = (e) => {
        if (e.target.closest('button')) return;
        const mEl = ed && ed.querySelector(`.doc-comment-highlight[data-cm-id="${card.dataset.cmJump}"]`);
        if (mEl) mEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
      };
    });
    mountEl.querySelectorAll('[data-cm-resolve]').forEach((b) => {
      b.onclick = () => {
        const cm = (wd.comments || []).find((x) => x.id === b.dataset.cmResolve);
        if (cm) { cm.resolved = !cm.resolved; A().scheduleSave(file); A().render(); }
      };
    });
    mountEl.querySelectorAll('[data-cm-del]').forEach((b) => {
      b.onclick = () => {
        const cid = b.dataset.cmDel;
        wd.comments = (wd.comments || []).filter((x) => x.id !== cid);
        if (ed) {
          const mark = ed.querySelector(`.doc-comment-highlight[data-cm-id="${cid}"]`);
          if (mark) {
            const frag = document.createDocumentFragment();
            while (mark.firstChild) frag.appendChild(mark.firstChild);
            mark.replaceWith(frag);
            wd.html = getCleanEditorHtml(ed);
          }
        }
        A().scheduleSave(file); A().render();
      };
    });

    // TTS bar
    const ttsPlay = mountEl.querySelector('[data-tts-play]');
    if (ttsPlay) ttsPlay.onclick = () => { T().speak(S().stripTags(wd.html), st.ttsRate); A().toast('Đang đọc văn bản...'); };
    const ttsStop = mountEl.querySelector('[data-tts-stop]');
    if (ttsStop) ttsStop.onclick = () => { T().stopSpeak(); A().toast('Đã dừng đọc.'); };
    const ttsRate = mountEl.querySelector('[data-tts-rate]');
    if (ttsRate) ttsRate.onchange = () => { st.ttsRate = Number(ttsRate.value) || 1.0; };
    const ttsClose = mountEl.querySelector('[data-tts-close]');
    if (ttsClose) ttsClose.onclick = () => { T().stopSpeak(); st.showTts = false; A().render(); };

    // Live Find & Replace (v7.0)
    const findInp = mountEl.querySelector('[data-find-inp]');
    const repInp = mountEl.querySelector('[data-replace-inp]');
    const findClose = mountEl.querySelector('[data-find-close]');
    const findPrev = mountEl.querySelector('[data-find-prev]');
    const findNext = mountEl.querySelector('[data-find-next]');
    const findCase = mountEl.querySelector('[data-find-case]');
    const repOne = mountEl.querySelector('[data-replace-one]');
    const repAll = mountEl.querySelector('[data-replace-all]');

    const closeFindBar = () => {
      clearFindHighlights(ed);
      st.showFind = false;
      st.findIdx = -1;
      A().render();
    };
    if (findClose) findClose.onclick = closeFindBar;
    if (findInp) {
      findInp.oninput = () => {
        st.findQuery = findInp.value;
        runLiveFind(file, mountEl, false);
      };
      findInp.onkeydown = (e) => {
        if (e.key === 'Enter') {
          e.preventDefault();
          jumpFindMatch(e.shiftKey ? -1 : 1, file, mountEl);
        } else if (e.key === 'Escape') {
          e.preventDefault();
          closeFindBar();
        }
      };
    }
    if (repInp) {
      repInp.oninput = () => { st.findReplace = repInp.value; };
      repInp.onkeydown = (e) => {
        if (e.key === 'Enter') { e.preventDefault(); replaceCurrentMatch(file, mountEl); }
        else if (e.key === 'Escape') { e.preventDefault(); closeFindBar(); }
      };
    }
    if (findPrev) findPrev.onclick = () => jumpFindMatch(-1, file, mountEl);
    if (findNext) findNext.onclick = () => jumpFindMatch(1, file, mountEl);
    if (findCase) findCase.onclick = () => {
      st.findCase = !st.findCase;
      findCase.classList.toggle('btn-primary', st.findCase);
      runLiveFind(file, mountEl, false);
    };
    if (repOne) repOne.onclick = () => replaceCurrentMatch(file, mountEl);
    if (repAll) repAll.onclick = () => replaceAllMatches(file, mountEl);

    const hdr = mountEl.querySelector('.word-header-ed');
    if (hdr) hdr.oninput = () => { wd.header = hdr.textContent; A().scheduleSave(file); };
    const ftr = mountEl.querySelector('.word-footer-ed');
    if (ftr) ftr.oninput = () => { wd.footer = ftr.textContent; A().scheduleSave(file); };

    if (scrollerEl) {
      scrollerEl.addEventListener('scroll', () => {
        hideFloatingToolbar();
        if (selectedImg) repositionImgResizer();
      }, { passive: true });
    }

    if (ed) {
      ed.addEventListener('beforeinput', (e) => handleTrackChangesBeforeInput(e, file, mountEl));

      // Full Rich Copy / Cut / Paste & Direct Image Paste
      ed.addEventListener('copy', () => {
        const data = extractSelectionPayload(ed);
        if (data && (data.text || data.html) && CB()) {
          CB().recordHistory({ text: data.text, html: data.html, source: file.title });
          if (S().hasNative() && window.NativeOffice && window.NativeOffice.writeClipboardHtml) {
            try { window.NativeOffice.writeClipboardHtml(data.text, data.html); } catch (_) {}
          }
        }
      });

      ed.addEventListener('cut', () => {
        const data = extractSelectionPayload(ed);
        if (data && (data.text || data.html) && CB()) {
          CB().recordHistory({ text: data.text, html: data.html, source: file.title });
          if (S().hasNative() && window.NativeOffice && window.NativeOffice.writeClipboardHtml) {
            try { window.NativeOffice.writeClipboardHtml(data.text, data.html); } catch (_) {}
          }
        }
      });

      ed.addEventListener('paste', async (e) => {
        if (!CB()) return;
        e.preventDefault();
        saveSelection(file, mountEl);
        const extracted = await CB().extractFromPasteEvent(e);
        if (extracted.imageSrc || extracted.html || extracted.text) {
          performSmartPaste(extracted, 'keep', file, mountEl);
        } else {
          pasteFromSystem('keep', file, mountEl);
        }
      });

      // PC Word Right-Click Context Menu (Text / Paste / Table / Image)
      ed.oncontextmenu = (e) => {
        e.preventDefault();
        saveSelection(file, mountEl);
        const items = [];
        const hitImg = e.target && e.target.tagName === 'IMG' ? e.target : null;
        const hitCell = e.target && e.target.closest ? e.target.closest('td, th') : null;
        const sel = window.getSelection();
        const hasSel = !!(sel && !sel.isCollapsed && sel.toString().trim());

        if (hitImg) {
          showImgToolbar(hitImg, file, mountEl);
          items.push(
            { label: 'Ảnh cỡ 50%', icon: 'image', action: () => { hitImg.style.width = '50%'; hitImg.style.height = 'auto'; repositionImgResizer(); pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl); } },
            { label: 'Ảnh cỡ 100%', icon: 'image', action: () => { hitImg.style.width = '100%'; hitImg.style.height = 'auto'; repositionImgResizer(); pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl); } },
            { label: 'Căn giữa ảnh', icon: 'alignC', action: () => { hitImg.style.display = 'block'; hitImg.style.marginLeft = 'auto'; hitImg.style.marginRight = 'auto'; repositionImgResizer(); pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl); } },
            { label: 'Xóa ảnh', icon: 'trash', danger: true, action: () => { hitImg.remove(); removeImgToolbar(); pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl); } },
            { sep: true }
          );
        }

        if (hitCell && ed.contains(hitCell)) {
          st.activeCell = hitCell;
          st.inTable = true;
          items.push(
            { label: 'Chèn dòng bên trên', icon: 'table', action: () => tableAction('addRowAbove', file, mountEl) },
            { label: 'Chèn dòng bên dưới', icon: 'table', action: () => tableAction('addRowBelow', file, mountEl) },
            { label: 'Chèn cột bên phải', icon: 'table', action: () => tableAction('addColRight', file, mountEl) },
            { label: 'Gộp ô sang phải', icon: 'table', action: () => tableAction('mergeRight', file, mountEl) },
            { label: 'Xóa dòng hiện tại', icon: 'trash', danger: true, action: () => tableAction('delRow', file, mountEl) },
            { sep: true }
          );
        }

        items.push(
          { label: 'Cắt (Ctrl+X)', icon: 'cut', action: () => cutSelection(file, mountEl) },
          { label: 'Sao chép (Ctrl+C)', icon: 'copy', action: () => copySelection(file, mountEl) },
          { label: 'Dán (Ctrl+V)', icon: 'paste', action: () => pasteFromSystem('keep', file, mountEl) },
          { label: 'Dán chỉ lấy chữ (Ctrl+Shift+V)', icon: 'pastePlain', action: () => pasteFromSystem('plain', file, mountEl) },
          { label: 'Dán khớp định dạng', icon: 'brush', action: () => pasteFromSystem('merge', file, mountEl) },
          { label: 'Lịch sử bộ nhớ tạm (Ctrl+Shift+H)', icon: 'clipboardHist', action: () => A().openClipboardHistory() },
          { sep: true },
          { label: 'Chọn tất cả (Ctrl+A)', icon: 'check', action: () => { ed.focus(); document.execCommand('selectAll'); saveSelection(file, mountEl); } },
          { label: 'Xóa định dạng (Ctrl+Space)', icon: 'clearFmt', action: () => runAction('clearFmt', file, mountEl) },
          { label: 'Chèn liên kết (Ctrl+Alt+K)', icon: 'link', action: () => runAction('insertLink', file, mountEl) },
          { label: 'Thêm bình luận', icon: 'comment', action: () => promptAddComment(file, mountEl) }
        );

        if (hasSel) {
          items.push(
            { sep: true },
            { label: 'Hỏi AI về đoạn chọn (Ctrl+Alt+J)', icon: 'ai', action: () => openDocAiPreviewModal({ task: 'rewrite', selectedText: sel.toString(), file, mountEl }) }
          );
        }
        A().showContextMenu(items, e.clientX, e.clientY);
      };

      ed.onclick = (e) => {
        const tocLink = e.target.closest('a.toc-jump-link');
        if (tocLink) {
          e.preventDefault();
          const targetId = tocLink.dataset.tocTarget;
          const targetEl = targetId ? ed.querySelector('#' + CSS.escape(targetId)) : null;
          if (targetEl) targetEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
          return;
        }
        // PC Word Ctrl+Click on hyperlink opens URL
        const extLink = e.target.closest('a[href]');
        if (extLink && (e.ctrlKey || e.metaKey)) {
          const href = (extLink.getAttribute('href') || '').trim();
          if (href && href !== '#' && !href.startsWith('#')) {
            e.preventDefault();
            if (S().hasNative() && window.NativeOffice && window.NativeOffice.openExternalUrl) {
              window.NativeOffice.openExternalUrl(href);
            } else {
              window.open(href, '_blank', 'noopener');
            }
            return;
          }
        }
        const fnRef = e.target.closest('.doc-fn-ref');
        if (fnRef) {
          e.preventDefault();
          const fnEntry = mountEl.querySelector(`[data-fn-entry="${fnRef.dataset.fnId}"]`);
          if (fnEntry) fnEntry.scrollIntoView({ behavior: 'smooth', block: 'center' });
        }
      };

      ed.oninput = () => {
        hideFloatingToolbar();
        if (CB()) CB().hidePasteOptionsPill();
        stripPasteMarkers(ed);
        pushSnapshot(file, mountEl, false);
        syncFromDom(file, mountEl);
        clearTimeout(st.inlineAiTimer);
        const sel = window.getSelection();
        const curText = sel && sel.anchorNode && sel.anchorNode.nodeType === 3
          ? sel.anchorNode.nodeValue.trim().toLowerCase() : '';
        if (curText === '/ai') {
          st.inlineAiTimer = setTimeout(() => tryTriggerSlashAi(ed, file, mountEl), 320);
        }
      };

      ed.onkeydown = (e) => {
        if (e.key === 'Tab' && !e.ctrlKey && !e.metaKey && !e.altKey) {
          if (handleTableTab(e, ed, file, mountEl)) return;
          const blk = getCurrentBlock(mountEl);
          if (blk && blk.closest('li')) {
            e.preventDefault();
            exec(e.shiftKey ? 'outdent' : 'indent', null, file, mountEl);
            return;
          }
          e.preventDefault();
          if (e.shiftKey) {
            exec('outdent', null, file, mountEl);
          } else {
            const sel = window.getSelection();
            if (sel && !sel.isCollapsed && sel.toString().includes('\n')) {
              exec('indent', null, file, mountEl);
            } else {
              exec('insertText', '\u00A0\u00A0\u00A0\u00A0', file, mountEl);
            }
          }
          return;
        }

        if ((e.key === 'Enter' || e.key === ' ') && !e.ctrlKey && !e.metaKey && !e.altKey) {
          if (tryTriggerSlashAi(ed, file, mountEl)) {
            e.preventDefault();
            clearTimeout(st.inlineAiTimer);
            return;
          }
          if (handleAutoFormat(e, ed, file, mountEl)) return;
        }
      };

      ed.onkeyup = (e) => {
        saveSelection(file, mountEl);
        if (st.typewriterMode) applyTypewriterFocus(file, mountEl);
        if (e.shiftKey) maybeShowFloatingToolbar(file, mountEl);
      };

      ed.onpointerup = (e) => {
        saveSelection(file, mountEl);
        if (st.typewriterMode) applyTypewriterFocus(file, mountEl);
        setTimeout(() => maybeShowFloatingToolbar(file, mountEl), 35);

        if (st.painterStyle) {
          const sel = window.getSelection();
          const pStyle = st.painterStyle;
          let applied = false;
          if (sel && !sel.isCollapsed) {
            const span = document.createElement('span');
            Object.assign(span.style, pStyle.inline || {});
            try {
              const r = sel.getRangeAt(0);
              span.appendChild(r.extractContents());
              r.insertNode(span);
              applied = true;
            } catch (_) {}
          } else {
            const blk = getCurrentBlock(mountEl);
            if (blk) {
              Object.assign(blk.style, pStyle.inline || {}, pStyle.block || {});
              applied = true;
            }
          }
          if (applied) {
            pushSnapshot(file, mountEl, true);
            syncFromDom(file, mountEl);
            if (!st.painterLocked) {
              st.painterStyle = null;
              A().render();
            } else {
              A().toast('Đã áp dụng định dạng (Chổi đang khóa — Esc để tắt).');
            }
          }
        }
        if (e.target && e.target.tagName === 'IMG') showImgToolbar(e.target, file, mountEl);
        else removeImgToolbar();
      };

      ed.ondblclick = (e) => {
        const lxNode = e.target.closest('.latex-math-node');
        if (lxNode) {
          e.preventDefault();
          const curTex = lxNode.getAttribute('data-latex') || '';
          const curDisp = lxNode.getAttribute('data-display') === '1';
          Lx().openEditorModal({
            initialLatex: curTex,
            initialDisplay: curDisp,
            onInsert: (newTex, newDisp) => {
              const temp = document.createElement('div');
              temp.innerHTML = Lx().renderHtml(newTex, newDisp);
              if (temp.firstElementChild) {
                lxNode.replaceWith(temp.firstElementChild);
                pushSnapshot(file, mountEl, true);
                syncFromDom(file, mountEl);
              }
            }
          });
        }
      };
    }
  }

  let imgOutsideHandler = null;

  function repositionImgResizer() {
    const box = document.getElementById('doc-img-resizer');
    if (!box || !selectedImg || !document.body.contains(selectedImg)) {
      if (box) box.remove();
      return;
    }
    const r = selectedImg.getBoundingClientRect();
    const scroller = selectedImg.closest('.word-scroller');
    const sr = scroller ? scroller.getBoundingClientRect() : { top: 44, bottom: window.innerHeight };
    if (r.width <= 0 || r.height <= 0 || r.bottom < sr.top || r.top > sr.bottom) {
      box.style.display = 'none';
      return;
    }
    box.style.display = 'block';
    box.style.left = r.left + 'px';
    box.style.top = r.top + 'px';
    box.style.width = r.width + 'px';
    box.style.height = r.height + 'px';
    const badge = box.querySelector('.doc-img-size-badge');
    if (badge) badge.textContent = `${Math.round(selectedImg.offsetWidth || r.width)} × ${Math.round(selectedImg.offsetHeight || r.height)} px`;
  }

  function showImgToolbar(img, file, mountEl) {
    removeImgToolbar();
    selectedImg = img;
    img.classList.add('img-selected');
    const st = getDocState(file);

    // Mount floating 4-corner draggable resize handles overlay
    const resizer = document.createElement('div');
    resizer.className = 'doc-img-resizer';
    resizer.id = 'doc-img-resizer';
    resizer.innerHTML = `
      <div class="doc-img-handle nw" data-ih="nw"></div>
      <div class="doc-img-handle ne" data-ih="ne"></div>
      <div class="doc-img-handle sw" data-ih="sw"></div>
      <div class="doc-img-handle se" data-ih="se"></div>
      <div class="doc-img-size-badge"></div>`;
    document.body.appendChild(resizer);
    repositionImgResizer();

    resizer.querySelectorAll('[data-ih]').forEach((h) => {
      h.onpointerdown = (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        const dir = h.dataset.ih;
        const startX = ev.clientX;
        const scale = Math.max(0.25, (st.zoom || 100) / 100);
        const startW = img.offsetWidth || img.getBoundingClientRect().width / scale || 220;
        const maxW = (img.parentElement ? img.parentElement.clientWidth : 660) || 660;
        const sign = (dir === 'nw' || dir === 'sw') ? -1 : 1;

        const onMove = (mv) => {
          const dx = (mv.clientX - startX) / scale;
          const nextW = Math.max(48, Math.min(maxW, Math.round(startW + sign * dx)));
          img.style.width = nextW + 'px';
          img.style.height = 'auto';
          repositionImgResizer();
        };
        const onUp = () => {
          document.removeEventListener('pointermove', onMove);
          document.removeEventListener('pointerup', onUp);
          pushSnapshot(file, mountEl, true);
          syncFromDom(file, mountEl);
          repositionImgResizer();
        };
        document.addEventListener('pointermove', onMove);
        document.addEventListener('pointerup', onUp);
      };
    });

    const bar = document.createElement('div');
    bar.className = 'word-img-toolbar'; bar.id = 'word-img-toolbar';
    bar.innerHTML = `<span style="font-size:11px;opacity:.75;margin-right:4px;">Ảnh:</span>
      <button data-iw="25%">25%</button><button data-iw="50%">50%</button><button data-iw="75%">75%</button><button data-iw="100%">100%</button>
      <span style="opacity:.4">|</span><button data-ia="left">Trái</button><button data-ia="center">Giữa</button><button data-ia="right">Phải</button>
      <span style="opacity:.4">|</span><button data-id="del" style="color:#FCA5A5;">Xóa</button>`;
    document.body.appendChild(bar);
    bar.querySelectorAll('[data-iw]').forEach((b) => {
      b.onclick = () => { img.style.width = b.dataset.iw; img.style.height = 'auto'; pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl); repositionImgResizer(); };
    });
    bar.querySelectorAll('[data-ia]').forEach((b) => {
      b.onclick = () => {
        img.style.display = 'block';
        if (b.dataset.ia === 'left') { img.style.marginLeft = '0'; img.style.marginRight = 'auto'; }
        else if (b.dataset.ia === 'center') { img.style.marginLeft = 'auto'; img.style.marginRight = 'auto'; }
        else { img.style.marginLeft = 'auto'; img.style.marginRight = '0'; }
        pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl); repositionImgResizer();
      };
    });
    bar.querySelector('[data-id="del"]').onclick = () => { img.remove(); removeImgToolbar(); pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl); };

    imgOutsideHandler = (ev) => {
      if (ev.target === img || resizer.contains(ev.target) || bar.contains(ev.target)) return;
      removeImgToolbar();
    };
    setTimeout(() => {
      if (imgOutsideHandler) document.addEventListener('pointerdown', imgOutsideHandler, true);
    }, 30);
  }

  function removeImgToolbar() {
    if (imgOutsideHandler) {
      document.removeEventListener('pointerdown', imgOutsideHandler, true);
      imgOutsideHandler = null;
    }
    const old = document.getElementById('word-img-toolbar');
    if (old) old.remove();
    const res = document.getElementById('doc-img-resizer');
    if (res) res.remove();
    if (selectedImg) { selectedImg.classList.remove('img-selected'); selectedImg = null; }
  }

  function showColorPopover(anchorEl, onPick, title = 'Chọn màu') {
    const old = document.getElementById('w-color-pop');
    if (old) old.remove();
    const r = anchorEl.getBoundingClientRect();
    const pop = document.createElement('div');
    pop.id = 'w-color-pop'; pop.className = 'color-popover';
    pop.style.left = Math.min(window.innerWidth - 226, Math.max(8, r.left)) + 'px';
    pop.style.top = (r.bottom + 6) + 'px';
    pop.innerHTML = `<div style="font-size:11.5px;font-weight:600;margin-bottom:6px;color:var(--text-secondary);">${title}</div>
      <div class="swatch-grid">${COLORS.map((c) => `<button class="swatch" data-c="${c}" style="background:${c};"></button>`).join('')}</div>
      <div style="display:flex;align-items:center;gap:6px;font-size:11.5px;"><span>Tùy chỉnh:</span><input type="color" id="w-custom-color" value="#185ABD" style="height:26px;border:none;cursor:pointer;"><button class="btn btn-sm" id="w-clear-color" style="margin-left:auto;">Xóa màu</button></div>`;
    document.body.appendChild(pop);
    pop.querySelectorAll('.swatch').forEach((s) => { s.onpointerdown = (e) => e.preventDefault(); s.onclick = () => { onPick(s.dataset.c); pop.remove(); }; });
    pop.querySelector('#w-custom-color').onchange = (e) => { onPick(e.target.value); pop.remove(); };
    pop.querySelector('#w-clear-color').onclick = () => { onPick('transparent'); pop.remove(); };
    setTimeout(() => {
      const close = (ev) => { if (!pop.contains(ev.target) && ev.target !== anchorEl) { pop.remove(); document.removeEventListener('pointerdown', close); } };
      document.addEventListener('pointerdown', close);
    }, 10);
  }

  /* ==================== DOCS ACTIONS & SHORTCUTS ==================== */
  function runAction(act, file, mountEl) {
    const st = getDocState(file);
    switch (act) {
      case 'inlineAi': openInlineAiPrompt(file, mountEl); break;
      case 'aiMenu': openDocAiPreviewModal({ task: 'rewrite', selectedText: '', file, mountEl }); break;
      case 'pasteSmart': pasteFromSystem('keep', file, mountEl); break;
      case 'pasteMerge': pasteFromSystem('merge', file, mountEl); break;
      case 'pastePlain': pasteFromSystem('plain', file, mountEl); break;
      case 'copySel': copySelection(file, mountEl); break;
      case 'cutSel': cutSelection(file, mountEl); break;
      case 'clipHistory': A().openClipboardHistory(); break;
      case 'toggleInk': A().toggleInkLayer(); break;
      case 'insertLatex':
        Lx().openEditorModal({
          onInsert: (tex, disp) => insertHtmlAtCursor(Lx().renderHtml(tex, disp) + (disp ? '<p><br></p>' : '&nbsp;'), file, mountEl)
        });
        break;
      case 'toggleTypewriter':
        st.typewriterMode = !st.typewriterMode; A().render();
        A().toast(st.typewriterMode ? 'Đã bật Focus / Typewriter Mode.' : 'Đã tắt Typewriter Mode.');
        break;
      case 'toggleEyeCare':
        st.eyeProtection = !st.eyeProtection; A().render();
        A().toast(st.eyeProtection ? 'Đã bật Chế độ bảo vệ mắt (tông xanh dịu).' : 'Đã tắt Chế độ bảo vệ mắt.');
        break;
      case 'toggleTwoPages':
        st.twoPageSpread = !st.twoPageSpread; A().render();
        A().toast(st.twoPageSpread ? 'Đã bật chế độ Xem hai trang (Two Pages).' : 'Đã quay về chế độ 1 trang.');
        break;
      case 'toggleTrackChanges':
        st.trackChanges = !st.trackChanges; A().render();
        A().toast(st.trackChanges ? 'Đã bật Theo dõi thay đổi (Track Changes).' : 'Đã tắt Theo dõi thay đổi.');
        break;
      case 'acceptChanges': acceptOrRejectAllChanges('accept', file, mountEl); break;
      case 'rejectChanges': acceptOrRejectAllChanges('reject', file, mountEl); break;
      case 'splitView': A().toggleSplitView(); break;
      case 'sizeUp': adjustFontSize(2, file, mountEl); break;
      case 'sizeDown': adjustFontSize(-2, file, mountEl); break;
      case 'clearFmt': exec('removeFormat', null, file, mountEl); break;
      case 'checklist': insertHtmlAtCursor('<ul class="checklist"><li><input type="checkbox"> Đầu việc mới</li></ul><p><br></p>', file, mountEl); break;
      case 'distribute': {
        restoreSelection(file, mountEl);
        getSelectedTopBlocks(mountEl).forEach((blk) => { blk.style.textAlign = 'justify'; blk.style.textAlignLast = 'justify'; });
        pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl);
        A().toast('✓ Đã căn giãn đều dòng (Distribute).');
        break;
      }
      case 'sortAZ': sortSelectedParagraphs(file, mountEl); break;
      case 'dropCap': toggleDropCap(file, mountEl); break;
      case 'insertShape': openDocsShapePicker(file, mountEl); break;
      case 'insertCallout': openCalloutPickerModal(file, mountEl); break;
      case 'insertDivStamp': openDividerStampModal(file, mountEl); break;
      case 'firstIndent': {
        restoreSelection(file, mountEl);
        const blk = getCurrentBlock(mountEl);
        if (blk) { blk.style.textIndent = blk.style.textIndent ? '' : '0.5in'; pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl); }
        break;
      }
      case 'toggleFind': {
        const ed = getEditorEl(mountEl);
        if (st.showFind) {
          clearFindHighlights(ed);
          st.showFind = false;
          st.findIdx = -1;
          A().render();
        } else {
          const sel = window.getSelection();
          const selText = sel && !sel.isCollapsed ? sel.toString().trim() : '';
          if (selText && selText.length <= 80 && !selText.includes('\n')) st.findQuery = selText;
          st.showFind = true;
          A().render();
          setTimeout(() => {
            const inp = document.querySelector('[data-find-inp]');
            if (inp) { inp.focus(); inp.select(); }
          }, 20);
        }
        break;
      }
      case 'coverPage': openCoverPageModal(file, mountEl); break;
      case 'pageBreak': insertHtmlAtCursor('<div class="page-break">NGẮT TRANG</div><p><br></p>', file, mountEl); break;
      case 'insertTable':
        A().showModal({
          title: 'Chèn bảng biểu',
          body: '<div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;"><div class="form-row"><label>Số dòng</label><input type="number" id="tbl-rows" value="4" min="1" max="20"></div><div class="form-row"><label>Số cột</label><input type="number" id="tbl-cols" value="4" min="1" max="10"></div></div><label style="display:flex;align-items:center;gap:8px;font-size:13px;"><input type="checkbox" id="tbl-head" checked> Có dòng tiêu đề xanh</label>',
          confirmText: 'Chèn bảng',
          onConfirm: () => {
            const rows = Math.max(1, Math.min(20, Number(document.getElementById('tbl-rows').value) || 3));
            const cols = Math.max(1, Math.min(10, Number(document.getElementById('tbl-cols').value) || 3));
            const head = document.getElementById('tbl-head').checked;
            let html = '<table>';
            for (let r = 0; r < rows; r++) {
              html += '<tr>';
              for (let c = 0; c < cols; c++) html += (r === 0 && head) ? `<th style="background:#185ABD;color:#FFFFFF;">Cột ${c + 1}</th>` : '<td><br></td>';
              html += '</tr>';
            }
            insertHtmlAtCursor(html + '</table><p><br></p>', file, mountEl);
          }
        });
        break;
      case 'insertImage': S().pickImage((uri) => insertHtmlAtCursor(`<p style="text-align:center;"><img src="${uri}" style="width:70%;height:auto;"></p><p><br></p>`, file, mountEl)); break;
      case 'insertChart':
        A().showModal({
          title: 'Chèn Biểu đồ SVG vào Gehihi Docs',
          body: `<div class="form-row"><label>Loại biểu đồ</label><select id="wch-kind"><option value="bar">Cột đứng</option><option value="hbar">Cột ngang</option><option value="line">Đường</option><option value="pie">Tròn</option></select></div>
            <div class="form-row"><label>Tiêu đề</label><input id="wch-title" value="Biểu đồ tổng hợp số liệu"></div>
            <div class="form-row"><label>Nhãn (phẩy)</label><input id="wch-labels" value="Quý 1, Quý 2, Quý 3, Quý 4"></div>
            <div class="form-row"><label>Số liệu (phẩy)</label><input id="wch-vals" value="120, 155, 142, 198"></div>`,
          confirmText: 'Chèn biểu đồ',
          onConfirm: () => {
            const chart = {
              kind: document.getElementById('wch-kind').value,
              title: document.getElementById('wch-title').value.trim(),
              labels: document.getElementById('wch-labels').value.split(',').map((s) => s.trim()).filter(Boolean),
              values: document.getElementById('wch-vals').value.split(',').map((s) => Number(s.trim()) || 0),
              colors: ['#185ABD', '#C43E1C', '#0F766E', '#F59E0B', '#6D28D9']
            };
            insertHtmlAtCursor(`<p style="text-align:center;"><img src="${T().chartToDataUri(chart, 540, 320)}" style="width:82%;height:auto;"></p><p><br></p>`, file, mountEl);
          }
        });
        break;
      case 'drawPad': T().openDrawingPad((png) => insertHtmlAtCursor(`<p style="text-align:center;"><img src="${png}" style="width:45%;height:auto;"></p><p><br></p>`, file, mountEl)); break;
      case 'insertQr': T().openQrModal((uri) => insertHtmlAtCursor(`<p style="text-align:center;"><img src="${uri}" style="width:150px;height:150px;"></p><p><br></p>`, file, mountEl)); break;
      case 'insertDate': insertHtmlAtCursor(new Date().toLocaleDateString('vi-VN', { weekday: 'long', day: '2-digit', month: '2-digit', year: 'numeric' }), file, mountEl); break;
      case 'insertLink':
        A().showModal({
          title: 'Chèn liên kết (Hyperlink)',
          body: '<div class="form-row"><label>Chữ hiển thị</label><input id="lnk-t" value="Xem tài liệu"></div><div class="form-row"><label>Địa chỉ URL</label><input id="lnk-u" value="https://"></div>',
          confirmText: 'Chèn',
          onConfirm: () => insertHtmlAtCursor(`<a href="${S().escHtml(document.getElementById('lnk-u').value || '#')}" style="color:#185ABD;text-decoration:underline;">${S().escHtml(document.getElementById('lnk-t').value || 'Liên kết')}</a>`, file, mountEl)
        });
        break;
      case 'insertSymbol':
        A().showModal({
          title: 'Ký tự đặc biệt (Toán học, Mũi tên, Dấu tích, Đơn vị)',
          wide: true,
          hideConfirm: true,
          body: SYMBOL_CATEGORIES.map((cat) => `
            <div class="sym-cat-title">${cat.name}</div>
            <div class="symbol-grid">${cat.items.map((s) => `<button type="button" class="symbol-btn" data-sym="${S().escHtml(s)}">${s}</button>`).join('')}</div>
          `).join(''),
          onOpen: (box, close) => {
            box.querySelectorAll('[data-sym]').forEach((b) => {
              b.onclick = () => { insertHtmlAtCursor(b.dataset.sym, file, mountEl); close(); };
            });
          }
        });
        break;
      case 'editHF':
        A().showModal({
          title: 'Chỉnh sửa Đầu & Chân trang',
          body: `<div class="form-row"><label>Đầu trang (Header)</label><input id="hf-head" value="${S().escHtml(file.wordData.header || '')}"></div><div class="form-row"><label>Chân trang (Footer)</label><input id="hf-foot" value="${S().escHtml(file.wordData.footer || '')}"></div>`,
          confirmText: 'Lưu',
          onConfirm: () => { file.wordData.header = document.getElementById('hf-head').value; file.wordData.footer = document.getElementById('hf-foot').value; A().scheduleSave(file); A().render(); }
        });
        break;
      case 'watermark':
        A().showModal({
          title: 'Watermark (Chữ chìm chéo trang)',
          body: `<div style="display:flex;gap:6px;flex-wrap:wrap;">${['', 'BẢO MẬT', 'TÀI LIỆU NỘI BỘ', 'GEHIHI', 'BẢN NHÁP'].map((w) => `<button type="button" class="btn btn-sm" data-wm="${w}">${w || 'Không dùng'}</button>`).join('')}</div>
            <div class="form-row"><label>Chữ chìm tùy chỉnh</label><input id="wm-inp" value="${S().escHtml(file.wordData.watermark || '')}" placeholder="Ví dụ: GEHIHI"></div>`,
          confirmText: 'Áp dụng',
          onOpen: (box) => { box.querySelectorAll('[data-wm]').forEach((b) => { b.onclick = () => { box.querySelector('#wm-inp').value = b.dataset.wm; }; }); },
          onConfirm: () => { file.wordData.watermark = document.getElementById('wm-inp').value.trim(); A().scheduleSave(file); A().render(); }
        });
        break;
      case 'autoToc': insertOrUpdateAutoToc(file, mountEl); break;
      case 'insertFootnote': promptInsertFootnote(file, mountEl); break;
      case 'addComment': promptAddComment(file, mountEl); break;
      case 'toggleComments': st.showComments = !st.showComments; A().render(); break;
      case 'toggleTts': st.showTts = !st.showTts; if (!st.showTts) T().stopSpeak(); A().render(); break;
      case 'versions': A().openVersionHistory(file.id); break;
      case 'toggleRuler': st.showRuler = !st.showRuler; A().render(); break;
      case 'toggleOutline': st.showOutline = !st.showOutline; A().render(); break;
      case 'toggleDarkPaper': st.darkPaper = !st.darkPaper; A().render(); break;
      case 'wordStats': openWordCountModal(file, mountEl); break;
      case 'exportDocx': window.OfficeExport.exportAs(file, 'docx'); break;
      case 'exportMore': window.OfficeExport.openExportDialog(file); break;
      case 'exportDoc': A().exportDocNative(file.id, 'doc'); break;
      case 'exportPdf': A().printDocById(file.id); break;
    }
  }

  function buildPrintStage(file) {
    const wd = file.wordData || S().defaultWordData();
    const base = PAPER_PX[wd.paperSize] || PAPER_PX.A4;
    const pW = wd.orientation === 'landscape' ? base.h : base.w;
    const pH = wd.orientation === 'landscape' ? base.w : base.h;
    const m = getMarginsPx(wd);
    // Match the live editor ink logical surface height when available
    const livePaper = document.querySelector('.word-paper');
    const inkH = Math.max(pH, (livePaper && livePaper.offsetHeight) ? livePaper.offsetHeight : pH);
    const inkSvg = (Ink() && wd.inkVisible !== false) ? Ink().strokesToSvgOverlay(wd.inkStrokes, pW, inkH) : '';
    const colCss = (wd.columns === 2 || wd.columns === 3) ? `column-count:${wd.columns};column-gap:24px;` : '';
    const fnHtml = renderFootnotesSection(file);

    return {
      landscape: wd.orientation === 'landscape',
      html: `<div class="print-word-page" style="width:${pW}px;max-width:100%;margin:0 auto;padding:${m.top}px ${m.right}px ${m.bottom}px ${m.left}px;background:${wd.pageColor || '#FFFFFF'};min-height:${inkH}px;box-sizing:border-box;">
        ${inkSvg}
        ${wd.watermark ? `<div style="position:fixed;top:40%;left:10%;right:10%;text-align:center;font-size:64pt;font-weight:800;color:rgba(15,23,42,0.06);transform:rotate(-32deg);pointer-events:none;z-index:1;">${S().escHtml(wd.watermark)}</div>` : ''}
        ${wd.header ? `<div style="font-size:9.5pt;color:#6B7280;border-bottom:1px solid #E5E7EB;padding-bottom:4px;margin-bottom:14px;position:relative;z-index:2;">${S().escHtml(wd.header)}</div>` : ''}
        <div style="${colCss}line-height:1.5;font-size:13pt;position:relative;z-index:2;">${wd.html || ''}</div>
        ${fnHtml}
        ${wd.footer ? `<div style="font-size:9.5pt;color:#6B7280;border-top:1px solid #E5E7EB;padding-top:4px;margin-top:16px;position:relative;z-index:2;">${S().escHtml(wd.footer)}</div>` : ''}
      </div>`
    };
  }

  /* ==================== DOUBLE-CTRL LISTENER FOR GEHIHI AI PROMPT ==================== */
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Control' && !e.altKey && !e.shiftKey && !e.metaKey) {
      if (!e.repeat) ctrlPressedAlone = true;
    } else if (ctrlPressedAlone) {
      ctrlPressedAlone = false;
    }
  });
  document.addEventListener('keyup', (e) => {
    if (e.key === 'Control' && ctrlPressedAlone) {
      ctrlPressedAlone = false;
      const now = Date.now();
      if (now - lastCtrlReleaseAt <= 420) {
        lastCtrlReleaseAt = 0;
        const activeEd = document.querySelector('#pane-mount-right .word-content') && document.getElementById('split-pane-right')?.classList.contains('active-pane')
          ? document.querySelector('#pane-mount-right')
          : document.querySelector('#editor-mount-single, #pane-mount-left');
        if (activeEd && activeEd.querySelector('.word-content')) {
          const fid = activeEd.dataset.fileId;
          const entry = fileStates.has(fid) ? fid : null;
          if (entry && window.__activeWordFileRef && window.__activeWordFileRef.id === fid) {
            openInlineAiPrompt(window.__activeWordFileRef, activeEd);
          } else if (window.__activeWordFileRef) {
            openInlineAiPrompt(window.__activeWordFileRef, activeEd);
          }
        }
      } else {
        lastCtrlReleaseAt = now;
      }
    }
  });

  function handleShortcut(e, file, mountEl) {
    const st = getDocState(file);
    const mod = e.ctrlKey || e.metaKey;
    const k = (e.key || '').toLowerCase();

    // Non-Ctrl PC Word shortcuts
    if (!mod && e.shiftKey && !e.altKey && e.key === 'F3') {
      e.preventDefault();
      const modes = ['lower', 'title', 'upper'];
      const mode = modes[st.caseCycleIdx % modes.length];
      st.caseCycleIdx = (st.caseCycleIdx + 1) % modes.length;
      applyChangeCase(mode, file, mountEl);
      return true;
    }
    if (!mod && e.altKey && e.shiftKey && (e.key === 'ArrowUp' || e.key === 'ArrowDown')) {
      e.preventDefault();
      moveCurrentBlock(e.key === 'ArrowUp' ? -1 : 1, file, mountEl);
      return true;
    }
    if (!mod && e.key === 'Escape' && st.showFind) {
      e.preventDefault();
      clearFindHighlights(getEditorEl(mountEl));
      st.showFind = false;
      st.findIdx = -1;
      A().render();
      return true;
    }

    if (!mod) return false;

    if (k === 'z') { e.preventDefault(); if (e.shiftKey) redo(file, mountEl); else undo(file, mountEl); return true; }
    if (k === 'y') { e.preventDefault(); redo(file, mountEl); return true; }

    // Clipboard & Format Copy/Paste
    if (k === 'v' && e.shiftKey && !e.altKey) { e.preventDefault(); pasteFromSystem('plain', file, mountEl); return true; }
    if (e.altKey && !e.shiftKey && k === 'c') { e.preventDefault(); copyFormatShortcut(file, mountEl); return true; }
    if (e.altKey && !e.shiftKey && k === 'v') { e.preventDefault(); applyFormatPainterDirect(file, mountEl); return true; }

    // Alignment (standard PC Word: Ctrl+L/E/R/J)
    if (!e.altKey && !e.shiftKey && k === 'l') { e.preventDefault(); exec('justifyLeft', null, file, mountEl); return true; }
    if (!e.altKey && !e.shiftKey && k === 'e') { e.preventDefault(); exec('justifyCenter', null, file, mountEl); return true; }
    if (!e.altKey && !e.shiftKey && k === 'r') { e.preventDefault(); exec('justifyRight', null, file, mountEl); return true; }
    if (!e.altKey && !e.shiftKey && k === 'j') { e.preventDefault(); exec('justifyFull', null, file, mountEl); return true; }

    // Line spacing (Ctrl+1 / Ctrl+2 / Ctrl+5)
    if (!e.altKey && !e.shiftKey && (e.key === '1' || e.key === '2' || e.key === '5')) {
      e.preventDefault();
      const map = { '1': '1.0', '2': '2.0', '5': '1.5' };
      applyParagraphSpacing('lineHeight', map[e.key], file, mountEl);
      A().toast(`Giãn dòng ${map[e.key]}`);
      return true;
    }

    // Font Size Up/Down (Ctrl+] / Ctrl+[ or Ctrl+Shift+> / <)
    if (!e.altKey && (e.key === ']' || (e.shiftKey && e.key === '>'))) { e.preventDefault(); runAction('sizeUp', file, mountEl); return true; }
    if (!e.altKey && (e.key === '[' || (e.shiftKey && e.key === '<'))) { e.preventDefault(); runAction('sizeDown', file, mountEl); return true; }

    // Clear Formatting (Ctrl+Space)
    if (!e.altKey && !e.shiftKey && (e.code === 'Space' || e.key === ' ')) { e.preventDefault(); runAction('clearFmt', file, mountEl); return true; }

    // Headings (Ctrl+Alt+1/2/3/0)
    if (e.altKey && !e.shiftKey && ['1', '2', '3', '0'].includes(e.key)) { e.preventDefault(); exec('formatBlock', e.key === '0' ? 'P' : ('H' + e.key), file, mountEl); return true; }

    // Insert Hyperlink (Ctrl+Alt+K) & Comment (Ctrl+Alt+M) & AI Rewrite (Ctrl+Alt+J)
    if (e.altKey && !e.shiftKey && k === 'k') { e.preventDefault(); runAction('insertLink', file, mountEl); return true; }
    if (e.altKey && !e.shiftKey && k === 'm') { e.preventDefault(); promptAddComment(file, mountEl); return true; }
    if (e.altKey && !e.shiftKey && k === 'j') {
      e.preventDefault();
      const sel = window.getSelection();
      openDocAiPreviewModal({ task: 'rewrite', selectedText: sel ? sel.toString() : '', file, mountEl });
      return true;
    }

    if (k === 'f' && e.shiftKey) { e.preventDefault(); runAction('toggleTypewriter', file, mountEl); return true; }
    if (k === 'o' && e.shiftKey) { e.preventDefault(); runAction('toggleOutline', file, mountEl); return true; }
    if (k === 'x' && e.shiftKey) { e.preventDefault(); exec('strikeThrough', null, file, mountEl); return true; }
    if ((e.key === '8' || e.key === '*') && e.shiftKey) { e.preventDefault(); exec('insertUnorderedList', null, file, mountEl); return true; }
    if ((e.key === '7' || e.key === '&') && e.shiftKey) { e.preventDefault(); exec('insertOrderedList', null, file, mountEl); return true; }
    if (k === 'm' && !e.altKey && !e.shiftKey) { e.preventDefault(); runAction('insertLatex', file, mountEl); return true; }

    if ((k === 'f' || k === 'h') && !e.shiftKey && !e.altKey) {
      e.preventDefault();
      const sel = window.getSelection();
      const selText = sel && !sel.isCollapsed ? sel.toString().trim() : '';
      if (selText && selText.length <= 80 && !selText.includes('\n')) st.findQuery = selText;
      if (!st.showFind) {
        st.showFind = true;
        A().render();
      }
      setTimeout(() => {
        const inp = document.querySelector(k === 'h' && st.findQuery ? '[data-replace-inp]' : '[data-find-inp]');
        if (inp) { inp.focus(); inp.select(); }
      }, 25);
      return true;
    }

    if (k === 'p') { e.preventDefault(); A().printDocById(file.id); return true; }
    if (e.key === 'Enter') { e.preventDefault(); runAction('pageBreak', file, mountEl); return true; }
    return false;
  }

  function getCommands(file, mountEl) {
    return [
      { label: 'Dán chỉ lấy chữ thuần (Paste Plain Text)', group: 'Bộ nhớ tạm', icon: 'pastePlain', shortcut: 'Ctrl+Shift+V', keywords: 'paste plain text dan chi chu', act: () => pasteFromSystem('plain', file, mountEl) },
      { label: 'Dán khớp định dạng tài liệu (Merge Formatting)', group: 'Bộ nhớ tạm', icon: 'brush', keywords: 'paste merge dan khop dinh dang', act: () => pasteFromSystem('merge', file, mountEl) },
      { label: 'Thống kê chi tiết từ & ký tự (Word Count)', group: 'Docs', icon: 'info', keywords: 'word count thong ke tu ky tu', act: () => openWordCountModal(file, mountEl) },
      { label: 'Gehihi AI Prompt ngay tại con trỏ', group: 'Docs AI', icon: 'ai', shortcut: 'Ctrl×2', keywords: 'ai prompt cursor /ai viet tiep', act: () => openInlineAiPrompt(file, mountEl) },
      { label: 'Gemini AI: Viết lại đoạn văn đang bôi đen', group: 'Docs AI', icon: 'ai', shortcut: 'Ctrl+Alt+J', keywords: 'ai rewrite viet lai', act: () => openDocAiPreviewModal({ task: 'rewrite', selectedText: '', file, mountEl }) },
      { label: 'Gemini AI: Tóm tắt ngắn gọn đoạn chọn', group: 'Docs AI', icon: 'ai', keywords: 'ai summarize tom tat', act: () => openDocAiPreviewModal({ task: 'summarize', selectedText: '', file, mountEl }) },
      { label: 'Gemini AI: Sửa lỗi chính tả & ngữ pháp', group: 'Docs AI', icon: 'ai', keywords: 'ai grammar chinh ta', act: () => openDocAiPreviewModal({ task: 'grammar', selectedText: '', file, mountEl }) },
      { label: 'Gemini AI: Dịch nhanh Anh ↔ Việt', group: 'Docs AI', icon: 'ai', keywords: 'ai translate dich', act: () => openDocAiPreviewModal({ task: 'translate', selectedText: '', file, mountEl }) },
      { label: 'Gemini AI: Chuyển mô tả sang KaTeX / LaTeX', group: 'Docs AI', icon: 'latex', keywords: 'ai latex katex cong thuc', act: () => openDocAiPreviewModal({ task: 'latex', selectedText: '', file, mountEl }) },
      { label: 'Dọn dẹp văn bản toàn bộ (Typesetting 1 chạm)', group: 'Docs', icon: 'typeset', keywords: 'typeset don dep chuan hoa', act: () => runTypesetOperation('all', file, mountEl) },
      { label: 'Chèn công thức toán học KaTeX / LaTeX', group: 'Docs', icon: 'latex', shortcut: 'Ctrl+M', keywords: 'latex katex math toan cong thuc', act: () => runAction('insertLatex', file, mountEl) },
      { label: 'Chèn Trang bìa (4 mẫu)', group: 'Docs', icon: 'cover', keywords: 'cover page trang bia', act: () => runAction('coverPage', file, mountEl) },
      { label: 'Bật / Tắt Chữ lớn đầu đoạn (Drop Cap)', group: 'Docs', icon: 'dropCap', keywords: 'drop cap chu lon bao chi', act: () => runAction('dropCap', file, mountEl) },
      { label: 'Thụt dòng thứ 2 (Hanging Indent)', group: 'Docs', icon: 'indent', keywords: 'hanging indent thut treo tham khao', act: () => applyIndentMode('hanging', file, mountEl) },
      { label: 'Căn giãn đều dòng (Distribute)', group: 'Docs', icon: 'distribute', keywords: 'distribute can gian deu', act: () => runAction('distribute', file, mountEl) },
      { label: 'Đổi chữ thành CHỮ HOA (UPPERCASE)', group: 'Docs', icon: 'fontIcon', shortcut: 'Shift+F3', keywords: 'uppercase chu hoa change case', act: () => applyChangeCase('upper', file, mountEl) },
      { label: 'Sắp xếp danh sách / đoạn văn A→Z', group: 'Docs', icon: 'sortAZ', keywords: 'sort az sap xep', act: () => runAction('sortAZ', file, mountEl) },
      { label: 'Chèn Hình khối Vector vào Docs (49 mẫu)', group: 'Docs', icon: 'shape', keywords: 'shape hinh khoi vector', act: () => runAction('insertShape', file, mountEl) },
      { label: 'Chèn Hộp ghi chú Callout (5 kiểu)', group: 'Docs', icon: 'calloutIcon', keywords: 'callout hop ghi chu', act: () => runAction('insertCallout', file, mountEl) },
      { label: 'Chèn Đường phân cách / Con dấu (Stamps)', group: 'Docs', icon: 'stamp', keywords: 'stamp con dau divider ke ngang', act: () => runAction('insertDivStamp', file, mountEl) },
      { label: 'Chèn / Cập nhật Mục lục tự động (Auto TOC)', group: 'Docs', icon: 'toc', keywords: 'toc muc luc', act: () => runAction('autoToc', file, mountEl) },
      { label: 'Chèn Chú thích chân trang (Footnote)', group: 'Docs', icon: 'footnote', keywords: 'footnote chu thich chan trang', act: () => runAction('insertFootnote', file, mountEl) },
      { label: 'Bật / Tắt Chế độ bảo vệ mắt (Eye Care)', group: 'Docs', icon: 'eyeCare', keywords: 'eye protection bao ve mat xanh', act: () => runAction('toggleEyeCare', file, mountEl) },
      { label: 'Bật / Tắt Xem hai trang (Two Pages Spread)', group: 'Docs', icon: 'twoPages', keywords: 'two pages hai trang spread', act: () => runAction('toggleTwoPages', file, mountEl) },
      { label: 'Bật / Tắt Theo dõi thay đổi (Track Changes)', group: 'Docs', icon: 'trackChanges', keywords: 'track changes theo doi thay doi', act: () => runAction('toggleTrackChanges', file, mountEl) },
      { label: 'Bật / Tắt Focus / Typewriter Mode', group: 'Docs', icon: 'typewriter', shortcut: 'Ctrl+Shift+F', keywords: 'typewriter focus tap trung', act: () => runAction('toggleTypewriter', file, mountEl) },
      { label: 'Bật / Tắt Thanh điều hướng (Outline)', group: 'Docs', icon: 'outline', shortcut: 'Ctrl+Shift+O', keywords: 'outline muc luc', act: () => runAction('toggleOutline', file, mountEl) },
      { label: 'Chèn bảng biểu mới', group: 'Docs', icon: 'table', keywords: 'table bang', act: () => runAction('insertTable', file, mountEl) },
      { label: 'Tìm kiếm & Thay thế văn bản', group: 'Docs', icon: 'replace', shortcut: 'Ctrl+F', keywords: 'find replace tim', act: () => runAction('toggleFind', file, mountEl) },
      { label: 'Xuất Gehihi Docs (.docx)', group: 'Xuất tệp', icon: 'wordBadge', keywords: 'export docx word gehihi xuat', act: () => window.OfficeExport.exportAs(file, 'docx') },
      { label: 'Xuất sang định dạng khác (ODT, RTF, MD, HTML, TXT)', group: 'Xuất tệp', icon: 'export', keywords: 'export odt rtf md markdown', act: () => window.OfficeExport.openExportDialog(file) },
      { label: 'Xuất tệp tương thích (.doc)', group: 'Xuất tệp', icon: 'wordBadge', keywords: 'export doc word tuong thich', act: () => runAction('exportDoc', file, mountEl) }
    ];
  }

  window.OfficeWord = {
    render: (mountEl, file, opts) => {
      window.__activeWordFileRef = file;
      return render(mountEl, file, opts);
    },
    mountRibbon: (ribbonHost, mountEl, file) => {
      window.__activeWordFileRef = file;
      return mountRibbon(ribbonHost, mountEl, file);
    },
    undo,
    redo,
    getZoom: (file) => getDocState(file).zoom,
    setZoom,
    fitWidth,
    fitPage,
    isTypewriter: (file) => getDocState(file).typewriterMode,
    updateStatsBar,
    openWordCountModal,
    pasteClipboardEntry,
    pasteFromSystem,
    buildPrintStage,
    handleShortcut,
    runAction,
    runTypesetOperation,
    openInlineAiPrompt,
    openDocAiPreviewModal,
    cancelFormatPainter,
    cleanupOverlays: () => { removeImgToolbar(); hideFloatingToolbar(); },
    getCommands
  };
})();
