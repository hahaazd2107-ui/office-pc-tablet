/* ============================================================================
   PC-Grade Microsoft PowerPoint Engine v3.0 (100% Offline)
   SmartArt Builder, Object Entrance Animations, Layer Selection Pane, Gridlines,
   Lock & Flip, Background Image, S-Pen Drawing, Offline QR, Presenter View,
   Laser + Pen + Highlighter + Black/White Curtain + Auto-Play Slide Show
   ============================================================================ */
(function () {
  const S = () => window.OfficeStorage;
  const A = () => window.OfficeApp;
  const T = () => window.OfficeTools;

  const SHAPES = [
    { key: 'rect', label: 'Chữ nhật' }, { key: 'roundRect', label: 'Bo góc' },
    { key: 'circle', label: 'Hình tròn' }, { key: 'triangle', label: 'Tam giác' },
    { key: 'diamond', label: 'Hình thoi' }, { key: 'arrow', label: 'Mũi tên' },
    { key: 'star', label: 'Ngôi sao' }, { key: 'callout', label: 'Hộp thoại' },
    { key: 'badge', label: 'Huy hiệu' }, { key: 'line', label: 'Đường kẻ' }
  ];

  const TRANSITIONS = [
    { key: 'none', label: 'Không' }, { key: 'fade', label: 'Mờ dần' },
    { key: 'push', label: 'Đẩy' }, { key: 'slide', label: 'Trượt' },
    { key: 'zoom', label: 'Thu phóng' }, { key: 'flip', label: 'Lật 3D' }
  ];

  const ANIMATIONS = [
    { key: 'none', label: 'Không' },
    { key: 'fadeIn', label: 'Hiện dần' },
    { key: 'flyUp', label: 'Bay lên' },
    { key: 'flyLeft', label: 'Trượt vào' },
    { key: 'zoomIn', label: 'Phóng to' },
    { key: 'bounceIn', label: 'Nảy nhẹ' }
  ];

  const state = {
    activeTab: 'home', // home | insert | design | transitions | animations | show
    ribbonCollapsed: false,
    showInspector: true,
    showGrid: false,
    notesCollapsed: false,
    sorterMode: false,
    slideIdx: 0,
    selectedElId: null,
    editingElId: null,
    zoom: 100,
    docId: null,
    undoStack: [],
    redoStack: [],
    lastJson: '',
    presenterTimerSec: 0,
    presenterRunning: false,
    presenterInterval: null
  };

  let showOverlayEl = null;
  let presenterOverlayEl = null;
  let autoPlayTimer = null;
  let inkTool = 'none'; // none | laser | pen | hilite

  function getDims(file) {
    return ((file.pptData && file.pptData.aspect) || '16:9') === '4:3' ? { w: 960, h: 720 } : { w: 960, h: 540 };
  }

  function currentSlide(file) {
    const slides = (file.pptData && file.pptData.slides) || [];
    if (!slides.length) file.pptData.slides = [S().makeSlide()];
    state.slideIdx = Math.max(0, Math.min(file.pptData.slides.length - 1, state.slideIdx));
    return file.pptData.slides[state.slideIdx];
  }

  function selectedEl(file) {
    return currentSlide(file).elements.find((e) => e.id === state.selectedElId) || null;
  }

  function ensureHistory(file) {
    if (state.docId !== file.id) {
      state.docId = file.id;
      state.slideIdx = 0; state.selectedElId = null; state.editingElId = null;
      const snap = JSON.stringify(file.pptData);
      state.undoStack = [snap]; state.redoStack = []; state.lastJson = snap;
    }
  }

  function commitChange(file) {
    const snap = JSON.stringify(file.pptData);
    if (snap !== state.lastJson) {
      state.undoStack.push(snap);
      if (state.undoStack.length > 45) state.undoStack.shift();
      state.redoStack = []; state.lastJson = snap;
    }
    file.updatedAt = Date.now();
    A().scheduleSave();
  }

  function undo(file) {
    if (state.undoStack.length <= 1) return;
    state.redoStack.push(state.undoStack.pop());
    const prev = state.undoStack[state.undoStack.length - 1];
    file.pptData = JSON.parse(prev); state.lastJson = prev; state.selectedElId = null;
    A().scheduleSave(); A().render();
  }

  function redo(file) {
    if (!state.redoStack.length) return;
    const next = state.redoStack.pop();
    state.undoStack.push(next);
    file.pptData = JSON.parse(next); state.lastJson = next; state.selectedElId = null;
    A().scheduleSave(); A().render();
  }

  function slideBgStyle(sl) {
    if (sl.bgImage) return `url('${sl.bgImage}') center/cover no-repeat`;
    return sl.bgGrad || sl.bg || '#FFFFFF';
  }

  /* ==================== SHAPE & ELEMENT RENDERERS ==================== */
  function renderShapeSvg(el) {
    const fill = el.fill && el.fill !== 'transparent' ? el.fill : 'none';
    const stroke = el.stroke && el.stroke !== 'transparent' ? el.stroke : 'none';
    const sw = el.strokeWidth || (stroke !== 'none' ? 2 : 0);
    const s = el.shape || 'rect';
    if (s === 'rect') return `<svg viewBox="0 0 100 100" preserveAspectRatio="none" width="100%" height="100%"><rect x="1" y="1" width="98" height="98" fill="${fill}" stroke="${stroke}" stroke-width="${sw}"/></svg>`;
    if (s === 'roundRect') return `<div style="width:100%;height:100%;background:${el.fill || 'transparent'};border:${sw}px solid ${stroke === 'none' ? 'transparent' : stroke};border-radius:${el.radius || 14}px;"></div>`;
    if (s === 'circle') return `<svg viewBox="0 0 100 100" preserveAspectRatio="none" width="100%" height="100%"><ellipse cx="50" cy="50" rx="48" ry="48" fill="${fill}" stroke="${stroke}" stroke-width="${sw}"/></svg>`;
    if (s === 'triangle') return `<svg viewBox="0 0 100 100" preserveAspectRatio="none" width="100%" height="100%"><polygon points="50,3 97,97 3,97" fill="${fill}" stroke="${stroke}" stroke-width="${sw}" stroke-linejoin="round"/></svg>`;
    if (s === 'diamond') return `<svg viewBox="0 0 100 100" preserveAspectRatio="none" width="100%" height="100%"><polygon points="50,3 97,50 50,97 3,50" fill="${fill}" stroke="${stroke}" stroke-width="${sw}" stroke-linejoin="round"/></svg>`;
    if (s === 'arrow') return `<svg viewBox="0 0 100 100" preserveAspectRatio="none" width="100%" height="100%"><polygon points="3,32 62,32 62,12 97,50 62,88 62,68 3,68" fill="${fill}" stroke="${stroke}" stroke-width="${sw}" stroke-linejoin="round"/></svg>`;
    if (s === 'star') return `<svg viewBox="0 0 100 100" width="100%" height="100%"><polygon points="50,4 63,36 97,38 71,60 79,94 50,75 21,94 29,60 3,38 37,36" fill="${fill}" stroke="${stroke}" stroke-width="${sw}" stroke-linejoin="round"/></svg>`;
    if (s === 'callout') return `<svg viewBox="0 0 100 100" preserveAspectRatio="none" width="100%" height="100%"><path d="M8,6 H92 A6,6 0 0 1 98,12 V68 A6,6 0 0 1 92,74 H38 L20,94 L24,74 H8 A6,6 0 0 1 2,68 V12 A6,6 0 0 1 8,6 Z" fill="${fill}" stroke="${stroke}" stroke-width="${sw}" stroke-linejoin="round"/></svg>`;
    if (s === 'badge') return `<svg viewBox="0 0 100 100" preserveAspectRatio="none" width="100%" height="100%"><polygon points="10,6 90,6 98,50 90,94 10,94 2,50" fill="${fill}" stroke="${stroke}" stroke-width="${sw}" stroke-linejoin="round"/></svg>`;
    if (s === 'line') return `<svg viewBox="0 0 100 20" preserveAspectRatio="none" width="100%" height="100%"><line x1="0" y1="10" x2="100" y2="10" stroke="${fill !== 'none' ? fill : (stroke !== 'none' ? stroke : '#185ABD')}" stroke-width="${Math.max(2, sw || 4)}" stroke-linecap="round"/></svg>`;
    return '';
  }

  function renderElementHtml(el, interactive = false, isSelected = false, isEditing = false, playAnims = false, animIndex = 0) {
    const shadow = el.shadow ? 'filter:drop-shadow(0 6px 12px rgba(15,23,42,.22));' : '';
    const transform = `rotate(${el.rotation || 0}deg)${el.flipX ? ' scaleX(-1)' : ''}`;
    const style = `left:${el.x}px;top:${el.y}px;width:${el.w}px;height:${el.h}px;opacity:${el.opacity == null ? 1 : el.opacity};transform:${transform};${shadow}`;
    const animCls = playAnims && el.anim && el.anim !== 'none' ? `el-anim-${el.anim}` : '';
    const animDelay = playAnims && el.anim && el.anim !== 'none' ? `animation-delay:${animIndex * 220}ms;` : '';

    let inner = '';
    if (el.type === 'text') {
      const justify = el.vAlign === 'middle' ? 'center' : el.vAlign === 'bottom' ? 'flex-end' : 'flex-start';
      const txtStyle = `font-family:'${el.fontFamily || 'Segoe UI'}',sans-serif;font-size:${el.fontSize || 22}px;color:${el.color || '#1F2937'};font-weight:${el.bold ? 700 : 400};font-style:${el.italic ? 'italic' : 'normal'};text-decoration:${el.underline ? 'underline' : 'none'};text-align:${el.align || 'left'};background:${el.fill || 'transparent'};border:${el.strokeWidth || 0}px solid ${el.stroke || 'transparent'};border-radius:${el.radius || 0}px;display:flex;flex-direction:column;justify-content:${justify};`;
      inner = `<div class="ppt-el-text" data-el-text="${el.id}" ${isEditing ? 'contenteditable="true"' : ''} style="${txtStyle}">${S().escHtml(el.text || '')}</div>`;
    } else if (el.type === 'shape') {
      inner = renderShapeSvg(el);
    } else if (el.type === 'image') {
      inner = `<img src="${el.src || ''}" draggable="false" style="width:100%;height:100%;object-fit:contain;border-radius:${el.radius || 0}px;border:${el.strokeWidth || 0}px solid ${el.stroke || 'transparent'};pointer-events:none;">`;
    } else if (el.type === 'table' && el.table) {
      const rows = el.table.rows || [];
      inner = `<table>${rows.map((r, ri) => `<tr>${r.map((c, ci) => {
        const tag = ri === 0 ? 'th' : 'td';
        const st = ri === 0 ? `background:${el.table.headerBg || '#185ABD'};color:${el.table.headerColor || '#FFFFFF'};font-weight:700;` : 'background:#FFFFFF;color:#1F2937;';
        return `<${tag} data-tbl-cell="${el.id}:${ri}:${ci}" ${isEditing ? 'contenteditable="true"' : ''} style="${st}font-size:15px;">${S().escHtml(c)}</${tag}>`;
      }).join('')}</tr>`).join('')}</table>`;
    } else if (el.type === 'chart') {
      inner = `<div style="width:100%;height:100%;overflow:hidden;">${T().renderChartSvg(el.chart, el.w, el.h)}</div>`;
    }

    const handles = interactive && isSelected && !isEditing && !el.locked ? `
      <div class="ppt-rot-stem"></div><div class="ppt-handle rot" data-h="rot"></div>
      <div class="ppt-handle nw" data-h="nw"></div><div class="ppt-handle n" data-h="n"></div>
      <div class="ppt-handle ne" data-h="ne"></div><div class="ppt-handle e" data-h="e"></div>
      <div class="ppt-handle se" data-h="se"></div><div class="ppt-handle s" data-h="s"></div>
      <div class="ppt-handle sw" data-h="sw"></div><div class="ppt-handle w" data-h="w"></div>` : '';

    return `<div class="ppt-el ${isSelected ? 'selected' : ''} ${isEditing ? 'ppt-el-editing' : ''} ${el.locked ? 'locked' : ''}" data-el-id="${el.id}" style="${style}">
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

  /* ==================== SMARTART DIAGRAM BUILDER ==================== */
  function promptSmartArt(file) {
    A().showModal({
      title: 'Chèn Sơ đồ SmartArt chuyên nghiệp',
      wide: true,
      body: `
        <div class="form-row"><label>Chọn kiểu sơ đồ</label>
          <select id="sa-kind">
            <option value="process">Quy trình 4 bước (Process Cards)</option>
            <option value="swot">Ma trận SWOT (4 ô 2×2)</option>
            <option value="timeline">Dòng thời gian (Timeline 4 mốc)</option>
            <option value="org">Sơ đồ tổ chức / Phân cấp (Org Chart)</option>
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
          if (sel.value === 'swot') inp.value = 'Điểm mạnh (S), Điểm yếu (W), Cơ hội (O), Thách thức (T)';
          else if (sel.value === 'timeline') inp.value = 'Q1: Khảo sát, Q2: Phát triển, Q3: Ra mắt, Q4: Mở rộng';
          else if (sel.value === 'org') inp.value = 'Ban Giám đốc, Phòng Kinh doanh, Phòng Kỹ thuật, Phòng Hành chính';
          else inp.value = 'Bước 1: Khởi tạo, Bước 2: Phân tích, Bước 3: Triển khai, Bước 4: Nghiệm thu';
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
        A().toast('Đã chèn sơ đồ SmartArt — nhấn đúp vào từng ô để sửa chữ.');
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
    state.slideIdx++; state.selectedElId = null; commitChange(file); A().render();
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
        if (existingEl) existingEl.chart = nextChart;
        else { const el = S().makeEl({ type: 'chart', x: 180, y: 120, w: 560, h: 330, chart: nextChart, anim: 'zoomIn' }); currentSlide(file).elements.push(el); state.selectedElId = el.id; }
        commitChange(file); A().render();
      }
    });
  }

  function promptShapePicker(file) {
    A().showModal({
      title: 'Chèn hình khối Vector (10 mẫu)', hideConfirm: true,
      body: `<div style="display:grid;grid-template-columns:repeat(5,1fr);gap:8px;">
        ${SHAPES.map((s) => `<button class="btn" data-add-shape="${s.key}" style="height:68px;flex-direction:column;font-size:11px;gap:4px;"><div style="width:28px;height:22px;">${renderShapeSvg({ shape: s.key, fill: '#C43E1C', stroke: '#7C2D12', strokeWidth: 3 })}</div><span>${s.label}</span></button>`).join('')}
      </div>`,
      onOpen: (box, close) => {
        box.querySelectorAll('[data-add-shape]').forEach((b) => {
          b.onclick = () => {
            const k = b.dataset.addShape;
            const el = S().makeEl({ type: 'shape', shape: k, x: 340, y: 190, w: k === 'line' ? 280 : 180, h: k === 'line' ? 20 : 140, fill: '#C43E1C', stroke: '#9A3412', strokeWidth: k === 'line' ? 4 : 2, radius: 14 });
            currentSlide(file).elements.push(el); state.selectedElId = el.id; commitChange(file); close(); A().render();
          };
        });
      }
    });
  }

  /* ==================== FLUENT 2 RIBBON & INSPECTOR ==================== */
  function renderRibbon(file) {
    const sl = currentSlide(file);
    const sel = selectedEl(file);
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
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-p-act="newSlide">${window.icon('plus', 20)}<span>Slide mới</span></button>
          <div class="ribbon-group-cols">
            <button class="rbtn-sm" data-p-act="dupSlide">${window.icon('copy', 14)} Nhân bản</button>
            <button class="rbtn-sm" data-p-act="delSlide" style="color:var(--danger);">${window.icon('trash', 14)} Xóa</button>
          </div>
        </div><div class="ribbon-group-label">Slide</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-p-act="addText">${window.icon('textBox', 20)}<span>Hộp chữ</span></button>
          <button class="rbtn-lg" data-p-act="addShape">${window.icon('shape', 20)}<span>Hình khối</span></button>
          <button class="rbtn-lg" data-p-act="addSmartArt">${window.icon('smartart', 20)}<span>SmartArt</span></button>
          <div class="ribbon-group-cols">
            <button class="rbtn-sm" data-p-act="dupEl" ${sel ? '' : 'disabled'}>${window.icon('copy', 14)} Nhân bản</button>
            <button class="rbtn-sm" data-p-act="delEl" ${sel ? '' : 'disabled'} style="color:var(--danger);">${window.icon('trash', 14)} Xóa</button>
          </div>
        </div><div class="ribbon-group-label">Đối tượng</div></div>
        <div class="ribbon-group"><div class="ribbon-group-cols">
          <div class="ribbon-row">
            <select class="rbtn-select" id="p-font-size" style="width:54px;" ${sel && sel.type === 'text' ? '' : 'disabled'}>
              ${[12, 14, 16, 18, 20, 22, 24, 28, 32, 36, 42, 48, 54, 64].map((s) => `<option value="${s}" ${sel && sel.fontSize === s ? 'selected' : ''}>${s}</option>`).join('')}
            </select>
            <button class="rbtn-sm ${sel && sel.bold ? 'active' : ''}" data-p-fmt="bold" ${sel && sel.type === 'text' ? '' : 'disabled'}><b>B</b></button>
            <button class="rbtn-sm ${sel && sel.italic ? 'active' : ''}" data-p-fmt="italic" ${sel && sel.type === 'text' ? '' : 'disabled'}><i>I</i></button>
            <button class="rbtn-sm ${sel && sel.underline ? 'active' : ''}" data-p-fmt="underline" ${sel && sel.type === 'text' ? '' : 'disabled'}><u>U</u></button>
          </div>
          <div class="ribbon-row">
            <button class="rbtn-sm ${sel && sel.align === 'left' ? 'active' : ''}" data-p-align="left" ${sel && sel.type === 'text' ? '' : 'disabled'}>${window.icon('alignL', 14)}</button>
            <button class="rbtn-sm ${sel && sel.align === 'center' ? 'active' : ''}" data-p-align="center" ${sel && sel.type === 'text' ? '' : 'disabled'}>${window.icon('alignC', 14)}</button>
            <button class="rbtn-sm ${sel && sel.align === 'right' ? 'active' : ''}" data-p-align="right" ${sel && sel.type === 'text' ? '' : 'disabled'}>${window.icon('alignR', 14)}</button>
            <button class="rbtn-sm ${sel && sel.locked ? 'active' : ''}" data-p-act="toggleLock" ${sel ? '' : 'disabled'} title="Khóa vị trí">${window.icon(sel && sel.locked ? 'lock' : 'unlock', 14)}</button>
          </div>
        </div><div class="ribbon-group-label">Phông chữ &amp; Khóa</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-p-act="playAll" style="color:var(--ppt-orange);">${window.icon('play', 21)}<span>Trình chiếu</span></button>
          <button class="rbtn-lg ${state.showInspector ? 'active' : ''}" data-p-act="toggleInsp">${window.icon('panelRight', 20)}<span>Thuộc tính</span></button>
          <button class="rbtn-lg" data-p-act="focusMode">${window.icon('focus', 20)}<span>Tập trung</span></button>
        </div><div class="ribbon-group-label">Xem &amp; Chạy</div></div>`;
    } else if (state.activeTab === 'insert') {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-p-act="addText">${window.icon('textBox', 20)}<span>Hộp chữ</span></button>
          <button class="rbtn-lg" data-p-act="addImage">${window.icon('image', 20)}<span>Hình ảnh</span></button>
          <button class="rbtn-lg" data-p-act="addShape">${window.icon('shape', 20)}<span>Hình khối<br>(10 mẫu)</span></button>
        </div><div class="ribbon-group-label">Cơ bản</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-p-act="addSmartArt" style="color:var(--ppt-orange);">${window.icon('smartart', 20)}<span>Sơ đồ<br>SmartArt</span></button>
          <button class="rbtn-lg" data-p-act="addTable">${window.icon('table', 20)}<span>Bảng biểu</span></button>
          <button class="rbtn-lg" data-p-act="addChart">${window.icon('chart', 20)}<span>Biểu đồ<br>SVG</span></button>
        </div><div class="ribbon-group-label">Dữ liệu &amp; Sơ đồ</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-p-act="drawPad">${window.icon('pen', 20)}<span>Vẽ tay<br>S-Pen</span></button>
          <button class="rbtn-lg" data-p-act="addQr">${window.icon('qr', 20)}<span>Mã QR<br>Offline</span></button>
          <button class="rbtn-lg" data-p-act="addSlideNum">${window.icon('header', 20)}<span>Số trang</span></button>
        </div><div class="ribbon-group-label">Công cụ Tablet</div></div>`;
    } else if (state.activeTab === 'design') {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content" style="gap:5px;">
          ${S().PPT_THEMES.map((t) => `<button data-p-theme="${t.id}" title="${t.name}" style="width:48px;height:44px;border-radius:6px;background:${t.bgGrad};border:2px solid ${file.pptData.themeId === t.id ? '#C43E1C' : 'var(--border)'};display:flex;align-items:flex-end;padding:4px;"><span style="width:100%;height:5px;border-radius:2px;background:${t.primary};"></span></button>`).join('')}
        </div><div class="ribbon-group-label">Chủ đề Office (10 mẫu)</div></div>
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
        <div class="ribbon-group"><div class="ribbon-group-content">
          ${TRANSITIONS.map((tr) => `<button class="rbtn-lg ${sl.transition === tr.key ? 'active' : ''}" data-p-tr="${tr.key}">${window.icon('transition', 19)}<span>${tr.label}</span></button>`).join('')}
        </div><div class="ribbon-group-label">Hiệu ứng chuyển Slide</div></div>
        <div class="ribbon-group"><div class="ribbon-group-cols">
          <div class="ribbon-row">
            <span style="font-size:11.5px;">Tốc độ:</span>
            <select class="rbtn-select" id="p-tr-dur">${[250, 500, 750, 1000, 1500].map((d) => `<option value="${d}" ${(sl.duration || 500) === d ? 'selected' : ''}>${d / 1000}s</option>`).join('')}</select>
          </div>
          <div class="ribbon-row">
            <button class="rbtn-sm" data-p-act="previewTr">${window.icon('play', 14)} Xem thử</button>
            <button class="rbtn-sm" data-p-act="trAll">Áp dụng hết</button>
          </div>
        </div><div class="ribbon-group-label">Thời gian</div></div>`;
    } else if (state.activeTab === 'animations') {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content">
          ${ANIMATIONS.map((an) => `<button class="rbtn-lg ${sel && (sel.anim || 'none') === an.key ? 'active' : ''}" data-p-anim="${an.key}" ${sel ? '' : 'disabled'}>${window.icon('sparkle', 19)}<span>${an.label}</span></button>`).join('')}
        </div><div class="ribbon-group-label">Hoạt ảnh xuất hiện đối tượng ${sel ? '(Đang chọn)' : '(Chọn 1 đối tượng trước)'}</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-p-act="previewAnims">${window.icon('play', 20)}<span>Chạy thử<br>hoạt ảnh</span></button>
        </div><div class="ribbon-group-label">Xem trước</div></div>`;
    } else if (state.activeTab === 'show') {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-p-act="playAll" style="color:var(--ppt-orange);">${window.icon('play', 22)}<span>Từ đầu<br>(F5)</span></button>
          <button class="rbtn-lg" data-p-act="playCur">${window.icon('play', 20)}<span>Từ Slide<br>hiện tại</span></button>
          <button class="rbtn-lg" data-p-act="presenter">${window.icon('presenter', 22)}<span>Chế độ<br>Diễn giả</span></button>
        </div><div class="ribbon-group-label">Bắt đầu trình chiếu</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg ${state.sorterMode ? 'active' : ''}" data-p-act="toggleSorter">${window.icon('sorter', 20)}<span>Sắp xếp<br>Slide</span></button>
          <button class="rbtn-lg" data-p-act="toggleHide">${window.icon('eyeOff', 20)}<span>${sl.hidden ? 'Hiện Slide' : 'Ẩn Slide'}</span></button>
          <button class="rbtn-lg" data-p-act="versions">${window.icon('history', 20)}<span>Lịch sử<br>phiên bản</span></button>
          <button class="rbtn-lg" data-p-act="exportPdf">${window.icon('pdf', 20)}<span>Xuất PDF</span></button>
          <button class="rbtn-lg" data-p-act="exportHtml">${window.icon('export', 20)}<span>Xuất HTML</span></button>
        </div><div class="ribbon-group-label">Quản lý &amp; Xuất</div></div>`;
    }

    return `
      <div class="ribbon-shell">
        <div class="ribbon-tabs-bar">
          <button class="ribbon-file-btn" id="ribbon-open-file">Tệp</button>
          ${tabs.map((t) => `<button class="ribbon-tab ${state.activeTab === t.id ? 'active' : ''}" data-p-tab="${t.id}">${t.label}</button>`).join('')}
          <div class="ribbon-tab-spacer"></div>
          <button class="ribbon-collapse-btn" id="p-ribbon-toggle">${window.icon(state.ribbonCollapsed ? 'chevronDown' : 'chevronUp', 16)}</button>
        </div>
        <div class="ribbon-body ${state.ribbonCollapsed ? 'collapsed' : ''}">${body}</div>
      </div>`;
  }

  function renderInspector(file) {
    if (!state.showInspector || state.sorterMode) return '';
    const sl = currentSlide(file);
    const el = selectedEl(file);
    const layerLabel = (e, idx) => {
      if (e.type === 'text') return `Chữ: ${(e.text || '').replace(/\n/g, ' ').slice(0, 16) || 'Hộp chữ'}`;
      if (e.type === 'shape') return `Hình: ${e.shape || 'rect'}`;
      if (e.type === 'chart') return `Biểu đồ: ${(e.chart && e.chart.title) || 'SVG'}`;
      if (e.type === 'table') return 'Bảng biểu';
      return `Ảnh #${idx + 1}`;
    };

    const layersHtml = `
      <div class="insp-section">
        <div class="insp-title">Danh sách Lớp (${sl.elements.length})</div>
        <div style="display:flex;flex-direction:column;gap:3px;max-height:140px;overflow-y:auto;">
          ${sl.elements.slice().reverse().map((item, i) => `
            <button class="layer-row ${item.id === state.selectedElId ? 'active' : ''}" data-sel-layer="${item.id}">
              <span style="flex:1;text-align:left;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${S().escHtml(layerLabel(item, i))}</span>
              ${item.locked ? window.icon('lock', 12) : ''}
              ${item.anim && item.anim !== 'none' ? `<span style="font-size:9.5px;color:var(--ppt-orange);">✦</span>` : ''}
            </button>`).join('') || '<div style="font-size:11.5px;color:var(--text-muted);">Slide trống</div>'}
        </div>
      </div>`;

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

    return `<aside class="ppt-inspector">
      <div class="pane-header"><span>Định dạng đối tượng</span><button class="icon-act" style="width:22px;height:22px;" id="p-insp-close">${window.icon('close', 13)}</button></div>
      <div class="inspector-scroll">
        <div class="insp-section">
          <div class="insp-title">Vị trí, Kích thước &amp; Khóa</div>
          <div class="insp-grid2">
            <label class="insp-field">X<input type="number" id="in-x" value="${Math.round(el.x)}"></label>
            <label class="insp-field">Y<input type="number" id="in-y" value="${Math.round(el.y)}"></label>
            <label class="insp-field">Rộng<input type="number" id="in-w" value="${Math.round(el.w)}"></label>
            <label class="insp-field">Cao<input type="number" id="in-h" value="${Math.round(el.h)}"></label>
            <label class="insp-field">Xoay (°)<input type="number" id="in-rot" value="${Math.round(el.rotation || 0)}"></label>
            <label class="insp-field">Độ mờ<input type="range" id="in-op" min="0.1" max="1" step="0.05" value="${el.opacity == null ? 1 : el.opacity}"></label>
          </div>
          <div class="insp-grid2" style="margin-top:6px;">
            <button class="btn btn-sm" data-p-act="toggleLock">${window.icon(el.locked ? 'lock' : 'unlock', 13)} ${el.locked ? 'Mở khóa' : 'Khóa'}</button>
            <button class="btn btn-sm" data-p-act="flipX">${window.icon('flipH', 13)} Lật ngang</button>
          </div>
        </div>
        ${el.type === 'text' ? `<div class="insp-section"><div class="insp-title">Chữ &amp; Màu chữ</div><div class="insp-grid2">
          <label class="insp-field">Cỡ chữ<input type="number" id="in-fs" value="${el.fontSize || 22}"></label>
          <label class="insp-field">Màu chữ<input type="color" id="in-tc" value="${el.color || '#1F2937'}"></label>
        </div></div>` : ''}
        ${el.type !== 'chart' ? `<div class="insp-section"><div class="insp-title">Nền &amp; Đường viền</div><div class="insp-grid2">
          <label class="insp-field">Màu nền<input type="color" id="in-fill" value="${el.fill && el.fill.startsWith('#') ? el.fill : '#FFFFFF'}"></label>
          <label class="insp-field">Màu viền<input type="color" id="in-stroke" value="${el.stroke && el.stroke.startsWith('#') ? el.stroke : '#94A3B8'}"></label>
          <label class="insp-field">Dày viền<input type="number" id="in-sw" min="0" max="16" value="${el.strokeWidth || 0}"></label>
          <label class="insp-field">Bo góc<input type="number" id="in-rad" min="0" max="80" value="${el.radius || 0}"></label>
        </div>
        <label style="display:flex;align-items:center;gap:6px;margin-top:7px;font-size:12px;"><input type="checkbox" id="in-shadow" ${el.shadow ? 'checked' : ''}> Đổ bóng (Shadow)</label>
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

  function render(container, file) {
    ensureHistory(file);
    const pd = file.pptData;
    const dims = getDims(file);
    const sl = currentSlide(file);
    const statusLeft = document.getElementById('status-stats-left');
    if (statusLeft) statusLeft.innerHTML = `<span>Slide ${state.slideIdx + 1} / ${pd.slides.length}</span><span>•</span><span>${pd.aspect || '16:9'}</span>`;

    if (state.sorterMode) {
      container.innerHTML = `${renderRibbon(file)}<div class="ppt-shell"><div class="ppt-sorter-view">
        ${pd.slides.map((s, i) => `<div class="sorter-card ${i === state.slideIdx ? 'active' : ''}" data-sorter-idx="${i}">
          <div style="overflow:hidden;border-radius:4px;">${renderMiniSlide(s, dims, 210)}</div>
          <div class="sorter-card-foot"><span>Slide ${i + 1}${s.hidden ? ' (Ẩn)' : ''}</span><span style="font-size:10.5px;color:var(--text-muted);">${s.transition || 'none'}</span></div>
        </div>`).join('')}
      </div></div>`;
      bindEvents(container, file, dims);
      return;
    }

    container.innerHTML = `
      ${renderRibbon(file)}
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
          <div class="ppt-stage-scroller" id="ppt-stage-scroller">
            <div class="ppt-slide-host" id="ppt-slide-host">
              <div class="ppt-slide-canvas ${state.showGrid ? 'show-grid' : ''}" id="ppt-slide-canvas"
                   style="width:${dims.w}px;height:${dims.h}px;background:${slideBgStyle(sl)};--tr-dur:${sl.duration || 500}ms;">
                ${sl.elements.map((el) => renderElementHtml(el, true, el.id === state.selectedElId, el.id === state.editingElId, false, 0)).join('')}
              </div>
            </div>
          </div>
          <div class="ppt-notes-bar ${state.notesCollapsed ? 'collapsed' : ''}">
            <div class="ppt-notes-head" id="p-notes-toggle"><span>Ghi chú diễn giả (Speaker Notes)</span><span>${state.notesCollapsed ? '▲ Mở' : '▼ Thu'}</span></div>
            ${state.notesCollapsed ? '' : `<textarea id="p-notes-area" placeholder="Nhập ghi chú gợi ý cho người thuyết trình...">${S().escHtml(sl.notes || '')}</textarea>`}
          </div>
        </section>
        ${renderInspector(file)}
      </div>`;
    bindEvents(container, file, dims);
    requestAnimationFrame(() => fitStage(file));
  }

  function fitStage(file) {
    const scroller = document.getElementById('ppt-stage-scroller');
    const host = document.getElementById('ppt-slide-host');
    const canvas = document.getElementById('ppt-slide-canvas');
    if (!scroller || !host || !canvas) return;
    const dims = getDims(file);
    const availW = Math.max(180, scroller.clientWidth - 40);
    const availH = Math.max(120, scroller.clientHeight - 40);
    const baseScale = Math.min(availW / dims.w, availH / dims.h, 1.35);
    const scale = Math.max(0.2, baseScale * (state.zoom / 100));
    host.style.width = Math.round(dims.w * scale) + 'px';
    host.style.height = Math.round(dims.h * scale) + 'px';
    canvas.style.transform = `scale(${scale})`;
    canvas.dataset.scale = String(scale);
  }

  function attachCanvasPointer(canvas, file, dims) {
    canvas.onpointerdown = (e) => {
      if (state.editingElId && e.target.closest(`[data-el-id="${state.editingElId}"]`)) return;
      const handle = e.target.closest('[data-h]');
      const elNode = e.target.closest('[data-el-id]');
      if (!elNode) {
        if (state.selectedElId || state.editingElId) { state.selectedElId = null; state.editingElId = null; A().render(); }
        return;
      }
      const id = elNode.dataset.elId;
      const el = currentSlide(file).elements.find((x) => x.id === id);
      if (!el) return;
      if (state.selectedElId !== id) { state.selectedElId = id; state.editingElId = null; A().render(); return; }
      if (el.locked) return;

      e.preventDefault(); e.stopPropagation();
      const scale = parseFloat(canvas.dataset.scale || '1') || 1;
      const mode = handle ? handle.dataset.h : 'move';
      const startX = e.clientX, startY = e.clientY;
      const orig = { x: el.x, y: el.y, w: el.w, h: el.h, rotation: el.rotation || 0 };
      const rect = canvas.getBoundingClientRect();
      const cx = rect.left + (orig.x + orig.w / 2) * scale;
      const cy = rect.top + (orig.y + orig.h / 2) * scale;
      const guideV = document.createElement('div'); guideV.className = 'snap-guide-v'; guideV.style.display = 'none';
      const guideH = document.createElement('div'); guideH.className = 'snap-guide-h'; guideH.style.display = 'none';
      canvas.appendChild(guideV); canvas.appendChild(guideH);

      let moved = false;
      const onMove = (ev) => {
        const dx = (ev.clientX - startX) / scale;
        const dy = (ev.clientY - startY) / scale;
        if (Math.abs(dx) > 1 || Math.abs(dy) > 1) moved = true;
        guideV.style.display = 'none'; guideH.style.display = 'none';

        if (mode === 'move') {
          let nx = orig.x + dx, ny = orig.y + dy;
          if (state.showGrid) { nx = Math.round(nx / 20) * 20; ny = Math.round(ny / 20) * 20; }
          if (Math.abs(nx + orig.w / 2 - dims.w / 2) < 9) { nx = dims.w / 2 - orig.w / 2; guideV.style.left = (dims.w / 2) + 'px'; guideV.style.display = 'block'; }
          if (Math.abs(ny + orig.h / 2 - dims.h / 2) < 9) { ny = dims.h / 2 - orig.h / 2; guideH.style.top = (dims.h / 2) + 'px'; guideH.style.display = 'block'; }
          el.x = nx; el.y = ny;
        } else if (mode === 'rot') {
          el.rotation = Math.round(Math.atan2(ev.clientY - cy, ev.clientX - cx) * (180 / Math.PI) + 90);
        } else {
          let { x, y, w, h } = orig;
          if (mode.includes('e')) w = Math.max(30, orig.w + dx);
          if (mode.includes('s')) h = Math.max(16, orig.h + dy);
          if (mode.includes('w')) { const nw = Math.max(30, orig.w - dx); x = orig.x + (orig.w - nw); w = nw; }
          if (mode.includes('n')) { const nh = Math.max(16, orig.h - dy); y = orig.y + (orig.h - nh); h = nh; }
          el.x = x; el.y = y; el.w = w; el.h = h;
        }
        elNode.style.left = el.x + 'px'; elNode.style.top = el.y + 'px';
        elNode.style.width = el.w + 'px'; elNode.style.height = el.h + 'px';
        elNode.style.transform = `rotate(${el.rotation || 0}deg)${el.flipX ? ' scaleX(-1)' : ''}`;
      };
      const onUp = () => {
        document.removeEventListener('pointermove', onMove);
        document.removeEventListener('pointerup', onUp);
        guideV.remove(); guideH.remove();
        if (moved) { commitChange(file); A().render(); }
      };
      document.addEventListener('pointermove', onMove);
      document.addEventListener('pointerup', onUp);
    };

    canvas.ondblclick = (e) => {
      const elNode = e.target.closest('[data-el-id]');
      if (!elNode) return;
      const el = currentSlide(file).elements.find((x) => x.id === elNode.dataset.elId);
      if (!el || el.locked) return;
      if (el.type === 'chart') { promptChartModal(file, el); return; }
      if (el.type === 'text' || el.type === 'table') {
        state.selectedElId = el.id; state.editingElId = el.id; A().render();
        setTimeout(() => {
          const target = document.querySelector(`[data-el-text="${el.id}"]`) || document.querySelector(`[data-tbl-cell^="${el.id}:0:0"]`);
          if (target) target.focus();
        }, 30);
      }
    };
  }

  /* ==================== FULLSCREEN SLIDE SHOW (v3.0) ==================== */
  function startSlideShow(file, startIdx = 0) {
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
    ink.width = window.innerWidth; ink.height = window.innerHeight;

    const drawSlide = () => {
      const sl = pd.slides[visibleIndices[pos]];
      const scale = Math.min(window.innerWidth / dims.w, window.innerHeight / dims.h);
      stage.style.width = Math.round(dims.w * scale) + 'px';
      stage.style.height = Math.round(dims.h * scale) + 'px';
      const cls = sl.transition && sl.transition !== 'none' ? `tr-${sl.transition}` : '';
      stage.innerHTML = `<div class="ppt-slide-canvas ${cls}" style="width:${dims.w}px;height:${dims.h}px;background:${slideBgStyle(sl)};transform:scale(${scale});--tr-dur:${sl.duration || 500}ms;">
        ${renderSlideInner(sl, true)}
      </div>`;
      counter.textContent = `${pos + 1} / ${visibleIndices.length}`;
      ink.getContext('2d').clearRect(0, 0, ink.width, ink.height);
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

    ov.querySelector('#ss-prev').onclick = (e) => { e.stopPropagation(); go(-1); };
    ov.querySelector('#ss-next').onclick = (e) => { e.stopPropagation(); go(1); };
    ov.querySelector('#ss-btn-laser').onclick = (e) => { e.stopPropagation(); setTool('laser'); };
    ov.querySelector('#ss-btn-pen').onclick = (e) => { e.stopPropagation(); setTool('pen'); };
    ov.querySelector('#ss-btn-hilite').onclick = (e) => { e.stopPropagation(); setTool('hilite'); };
    ov.querySelector('#ss-btn-clear').onclick = (e) => { e.stopPropagation(); ink.getContext('2d').clearRect(0, 0, ink.width, ink.height); };
    ov.querySelector('#ss-btn-black').onclick = (e) => { e.stopPropagation(); toggleCurtain('black'); };
    ov.querySelector('#ss-btn-auto').onclick = (e) => {
      e.stopPropagation();
      autoPlayOn = !autoPlayOn;
      ov.querySelector('#ss-btn-auto').classList.toggle('active', autoPlayOn);
      clearInterval(autoPlayTimer);
      if (autoPlayOn) autoPlayTimer = setInterval(() => go(1, true), 5000);
    };
    ov.querySelector('#ss-btn-exit').onclick = (e) => { e.stopPropagation(); exitOverlays(); };

    let drawing = false, swipeX = null;
    ov.onpointerdown = (e) => {
      if (e.target.closest('.slideshow-controls')) return;
      if (inkTool === 'pen' || inkTool === 'hilite') {
        drawing = true;
        const ctx = ink.getContext('2d');
        ctx.strokeStyle = inkTool === 'hilite' ? 'rgba(250, 204, 21, 0.45)' : '#EF4444';
        ctx.lineWidth = inkTool === 'hilite' ? 18 : 4;
        ctx.lineCap = 'round';
        ctx.beginPath(); ctx.moveTo(e.clientX, e.clientY);
      } else if (inkTool === 'laser') {
        laser.style.display = 'block'; laser.style.left = e.clientX + 'px'; laser.style.top = e.clientY + 'px';
      } else { swipeX = e.clientX; }
    };
    ov.onpointermove = (e) => {
      if ((inkTool === 'pen' || inkTool === 'hilite') && drawing) { const ctx = ink.getContext('2d'); ctx.lineTo(e.clientX, e.clientY); ctx.stroke(); }
      else if (inkTool === 'laser') { laser.style.display = 'block'; laser.style.left = e.clientX + 'px'; laser.style.top = e.clientY + 'px'; }
    };
    ov.onpointerup = (e) => {
      if (inkTool === 'pen' || inkTool === 'hilite') { drawing = false; return; }
      if (inkTool === 'laser') { laser.style.display = 'none'; return; }
      if (e.target.closest('.slideshow-controls')) return;
      if (swipeX != null) {
        const diff = e.clientX - swipeX; swipeX = null;
        if (Math.abs(diff) > 55) go(diff < 0 ? 1 : -1); else go(1);
      }
    };
    ov._keyHandler = (e) => {
      if (e.key === 'ArrowRight' || e.key === ' ' || e.key === 'PageDown') go(1);
      else if (e.key === 'ArrowLeft' || e.key === 'PageUp') go(-1);
      else if (e.key.toLowerCase() === 'b') toggleCurtain('black');
      else if (e.key.toLowerCase() === 'w') toggleCurtain('white');
      else if (e.key === 'Escape') exitOverlays();
    };
    document.addEventListener('keydown', ov._keyHandler);
  }

  function startPresenterView(file) {
    exitOverlays();
    const pd = file.pptData;
    const dims = getDims(file);
    let idx = state.slideIdx;
    state.presenterTimerSec = 0; state.presenterRunning = true;
    const fmtTime = (s) => `${String(Math.floor(s / 60)).padStart(2, '0')}:${String(s % 60).padStart(2, '0')}`;
    const ov = document.createElement('div');
    ov.className = 'presenter-overlay'; ov.id = 'presenter-overlay';
    document.body.appendChild(ov); presenterOverlayEl = ov;

    const renderP = () => {
      const cur = pd.slides[idx], next = pd.slides[idx + 1];
      ov.innerHTML = `
        <div class="presenter-top">
          <div><strong>Chế độ Diễn giả</strong> — ${S().escHtml(file.title)} (Slide ${idx + 1}/${pd.slides.length})</div>
          <div style="display:flex;align-items:center;gap:10px;">
            <span class="presenter-timer" id="pv-timer">${fmtTime(state.presenterTimerSec)}</span>
            <button class="btn btn-sm" id="pv-toggle-tm">${state.presenterRunning ? 'Tạm dừng' : 'Tiếp tục'}</button>
            <button class="btn btn-sm" id="pv-reset-tm">Đặt lại</button>
            <button class="btn btn-sm btn-primary" id="pv-exit">Kết thúc</button>
          </div>
        </div>
        <div class="presenter-body">
          <div class="presenter-left">
            <div style="font-size:12px;color:#9CA3AF;">Slide hiện tại</div>
            <div style="flex:1;display:flex;align-items:center;justify-content:center;background:#030712;border-radius:10px;padding:10px;overflow:hidden;">${renderMiniSlide(cur, dims, Math.min(540, Math.max(260, window.innerWidth * 0.52)))}</div>
            <div class="presenter-nav">
              <button class="btn btn-sm" id="pv-prev" ${idx <= 0 ? 'disabled' : ''}>◀ Slide trước</button>
              <button class="btn btn-sm btn-primary" id="pv-next" ${idx >= pd.slides.length - 1 ? 'disabled' : ''}>Slide tiếp ▶</button>
              <button class="btn btn-sm" id="pv-full" style="margin-left:auto;">Mở toàn màn hình</button>
            </div>
          </div>
          <div class="presenter-right">
            <div style="font-size:12px;color:#9CA3AF;">Slide tiếp theo</div>
            <div style="background:#030712;border-radius:10px;padding:10px;display:flex;justify-content:center;">${next ? renderMiniSlide(next, dims, 240) : '<div style="padding:36px;color:#6B7280;font-size:13px;">Hết bài thuyết trình</div>'}</div>
            <div style="font-size:12px;color:#9CA3AF;margin-top:4px;">Ghi chú diễn giả</div>
            <div class="presenter-notes-card">${S().escHtml(cur.notes || 'Chưa có ghi chú cho slide này.')}</div>
          </div>
        </div>`;
      ov.querySelector('#pv-exit').onclick = exitOverlays;
      ov.querySelector('#pv-prev').onclick = () => { if (idx > 0) { idx--; renderP(); } };
      ov.querySelector('#pv-next').onclick = () => { if (idx < pd.slides.length - 1) { idx++; renderP(); } };
      ov.querySelector('#pv-full').onclick = () => startSlideShow(file, idx);
      ov.querySelector('#pv-toggle-tm').onclick = () => { state.presenterRunning = !state.presenterRunning; renderP(); };
      ov.querySelector('#pv-reset-tm').onclick = () => { state.presenterTimerSec = 0; renderP(); };
    };
    renderP();
    state.presenterInterval = setInterval(() => {
      if (state.presenterRunning) { state.presenterTimerSec++; const t = document.getElementById('pv-timer'); if (t) t.textContent = fmtTime(state.presenterTimerSec); }
    }, 1000);
  }

  function exitOverlays() {
    clearInterval(autoPlayTimer); autoPlayTimer = null;
    if (showOverlayEl) { if (showOverlayEl._keyHandler) document.removeEventListener('keydown', showOverlayEl._keyHandler); showOverlayEl.remove(); showOverlayEl = null; }
    if (presenterOverlayEl) { presenterOverlayEl.remove(); presenterOverlayEl = null; }
    if (state.presenterInterval) { clearInterval(state.presenterInterval); state.presenterInterval = null; }
  }

  function runAction(act, file) {
    const pd = file.pptData, sl = currentSlide(file), el = selectedEl(file), dims = getDims(file);
    switch (act) {
      case 'newSlide': promptNewSlideLayout(file); break;
      case 'dupSlide': { const c = JSON.parse(JSON.stringify(sl)); c.id = S().uid('sl'); c.elements.forEach((x) => { x.id = S().uid('el'); }); pd.slides.splice(state.slideIdx + 1, 0, c); state.slideIdx++; commitChange(file); A().render(); break; }
      case 'delSlide': if (pd.slides.length <= 1) { A().toast('Phải giữ ít nhất 1 slide.'); break; } pd.slides.splice(state.slideIdx, 1); state.slideIdx = Math.max(0, state.slideIdx - 1); state.selectedElId = null; commitChange(file); A().render(); break;
      case 'moveSlideUp': if (state.slideIdx > 0) { const [m] = pd.slides.splice(state.slideIdx, 1); pd.slides.splice(state.slideIdx - 1, 0, m); state.slideIdx--; commitChange(file); A().render(); } break;
      case 'moveSlideDown': if (state.slideIdx < pd.slides.length - 1) { const [m] = pd.slides.splice(state.slideIdx, 1); pd.slides.splice(state.slideIdx + 1, 0, m); state.slideIdx++; commitChange(file); A().render(); } break;
      case 'addText': { const t = S().makeEl({ type: 'text', x: 260, y: 210, w: 440, h: 100, text: 'Nhấn đúp để nhập chữ...', fontSize: 28, color: '#1F2937' }); sl.elements.push(t); state.selectedElId = t.id; commitChange(file); A().render(); break; }
      case 'addShape': promptShapePicker(file); break;
      case 'addSmartArt': promptSmartArt(file); break;
      case 'addImage': S().pickImage((uri) => { const img = S().makeEl({ type: 'image', x: 260, y: 120, w: 420, h: 280, src: uri }); sl.elements.push(img); state.selectedElId = img.id; commitChange(file); A().render(); }); break;
      case 'drawPad': T().openDrawingPad((png) => { const img = S().makeEl({ type: 'image', x: 240, y: 140, w: 440, h: 190, src: png }); sl.elements.push(img); state.selectedElId = img.id; commitChange(file); A().render(); }); break;
      case 'addQr': T().openQrModal((uri) => { const img = S().makeEl({ type: 'image', x: 730, y: 310, w: 180, h: 180, src: uri }); sl.elements.push(img); state.selectedElId = img.id; commitChange(file); A().render(); }); break;
      case 'addTable': { const tbl = S().makeEl({ type: 'table', x: 160, y: 150, w: 640, h: 220, table: { rows: [['Hạng mục', 'Quý I', 'Quý II', 'Ghi chú'], ['Mục tiêu', '100', '120', 'Đúng tiến độ'], ['Thực hiện', '108', '132', 'Vượt kế hoạch']], headerBg: '#C43E1C', headerColor: '#FFFFFF' } }); sl.elements.push(tbl); state.selectedElId = tbl.id; commitChange(file); A().render(); break; }
      case 'addChart': promptChartModal(file, null); break;
      case 'addSlideNum': { const num = S().makeEl({ type: 'text', x: dims.w - 110, y: dims.h - 46, w: 90, h: 32, text: `${state.slideIdx + 1} / ${pd.slides.length}`, fontSize: 14, color: '#64748B', align: 'right' }); sl.elements.push(num); state.selectedElId = num.id; commitChange(file); A().render(); break; }
      case 'dupEl': if (el) { const c = JSON.parse(JSON.stringify(el)); c.id = S().uid('el'); c.x += 24; c.y += 24; c.locked = false; sl.elements.push(c); state.selectedElId = c.id; commitChange(file); A().render(); } break;
      case 'delEl': if (el) { sl.elements = sl.elements.filter((x) => x.id !== el.id); state.selectedElId = null; commitChange(file); A().render(); } break;
      case 'toggleLock': if (el) { el.locked = !el.locked; commitChange(file); A().render(); } break;
      case 'flipX': if (el) { el.flipX = !el.flipX; commitChange(file); A().render(); } break;
      case 'front': if (el) { sl.elements = sl.elements.filter((x) => x.id !== el.id); sl.elements.push(el); commitChange(file); A().render(); } break;
      case 'back': if (el) { sl.elements = sl.elements.filter((x) => x.id !== el.id); sl.elements.unshift(el); commitChange(file); A().render(); } break;
      case 'centerH': if (el) { el.x = (dims.w - el.w) / 2; commitChange(file); A().render(); } break;
      case 'centerV': if (el) { el.y = (dims.h - el.h) / 2; commitChange(file); A().render(); } break;
      case 'setBgImage': S().pickImage((uri) => { sl.bgImage = uri; commitChange(file); A().render(); }); break;
      case 'clearBgImage': sl.bgImage = ''; commitChange(file); A().render(); break;
      case 'applyBgAll': pd.slides.forEach((s) => { s.bg = sl.bg; s.bgGrad = sl.bgGrad; s.bgImage = sl.bgImage; }); commitChange(file); A().toast('Đã áp dụng nền cho toàn bộ slide.'); break;
      case 'toggleGrid': state.showGrid = !state.showGrid; A().render(); break;
      case 'trAll': pd.slides.forEach((s) => { s.transition = sl.transition; s.duration = sl.duration; }); commitChange(file); A().toast('Đã áp dụng chuyển tiếp cho tất cả slide.'); break;
      case 'previewTr': { const cv = document.getElementById('ppt-slide-canvas'); if (cv && sl.transition && sl.transition !== 'none') { cv.classList.remove(`tr-${sl.transition}`); void cv.offsetWidth; cv.classList.add(`tr-${sl.transition}`); } break; }
      case 'previewAnims': {
        const cv = document.getElementById('ppt-slide-canvas');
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
      case 'versions': A().openVersionHistory(file.id); break;
      case 'exportPdf': A().printDocById(file.id); break;
      case 'exportHtml': A().exportDocNative(file.id, 'html'); break;
    }
  }

  function bindEvents(container, file, dims) {
    const fileBtn = container.querySelector('#ribbon-open-file');
    if (fileBtn) fileBtn.onclick = () => A().openBackstage();
    container.querySelectorAll('[data-p-tab]').forEach((t) => { t.onclick = () => { state.activeTab = t.dataset.pTab; state.ribbonCollapsed = false; A().render(); }; });
    const rTog = container.querySelector('#p-ribbon-toggle');
    if (rTog) rTog.onclick = () => { state.ribbonCollapsed = !state.ribbonCollapsed; A().render(); };
    container.querySelectorAll('[data-p-act]').forEach((b) => { b.onclick = () => runAction(b.dataset.pAct, file); });

    const sel = selectedEl(file);
    container.querySelectorAll('[data-p-fmt]').forEach((b) => { b.onclick = () => { if (sel) { sel[b.dataset.pFmt] = !sel[b.dataset.pFmt]; commitChange(file); A().render(); } }; });
    container.querySelectorAll('[data-p-align]').forEach((b) => { b.onclick = () => { if (sel) { sel.align = b.dataset.pAlign; commitChange(file); A().render(); } }; });
    const fsSel = container.querySelector('#p-font-size');
    if (fsSel) fsSel.onchange = () => { if (sel) { sel.fontSize = Number(fsSel.value); commitChange(file); A().render(); } };

    container.querySelectorAll('[data-p-theme]').forEach((b) => {
      b.onclick = () => {
        const th = S().PPT_THEMES.find((t) => t.id === b.dataset.pTheme);
        if (!th) return;
        file.pptData.themeId = th.id;
        currentSlide(file).bg = th.bg; currentSlide(file).bgGrad = th.bgGrad; currentSlide(file).bgImage = '';
        commitChange(file); A().render();
      };
    });
    const bgInp = container.querySelector('#p-bg-color');
    if (bgInp) bgInp.onchange = () => { const s = currentSlide(file); s.bg = bgInp.value; s.bgGrad = ''; s.bgImage = ''; commitChange(file); A().render(); };
    container.querySelectorAll('[data-p-aspect]').forEach((b) => { b.onclick = () => { file.pptData.aspect = b.dataset.pAspect; commitChange(file); A().render(); }; });
    container.querySelectorAll('[data-p-tr]').forEach((b) => { b.onclick = () => { currentSlide(file).transition = b.dataset.pTr; commitChange(file); A().render(); }; });
    const durSel = container.querySelector('#p-tr-dur');
    if (durSel) durSel.onchange = () => { currentSlide(file).duration = Number(durSel.value); commitChange(file); };
    container.querySelectorAll('[data-p-anim]').forEach((b) => { b.onclick = () => { if (sel) { sel.anim = b.dataset.pAnim; commitChange(file); A().render(); } }; });

    container.querySelectorAll('[data-go-slide]').forEach((r) => { r.onclick = () => { state.slideIdx = Number(r.dataset.goSlide); state.selectedElId = null; state.editingElId = null; A().render(); }; });
    container.querySelectorAll('[data-sorter-idx]').forEach((r) => { r.onclick = () => { state.slideIdx = Number(r.dataset.sorterIdx); state.sorterMode = false; A().render(); }; });
    container.querySelectorAll('[data-sel-layer]').forEach((b) => { b.onclick = () => { state.selectedElId = b.dataset.selLayer; state.editingElId = null; A().render(); }; });

    const notesTog = container.querySelector('#p-notes-toggle');
    if (notesTog) notesTog.onclick = () => { state.notesCollapsed = !state.notesCollapsed; A().render(); };
    const notesArea = container.querySelector('#p-notes-area');
    if (notesArea) notesArea.oninput = () => { currentSlide(file).notes = notesArea.value; A().scheduleSave(); };

    const inspClose = container.querySelector('#p-insp-close');
    if (inspClose) inspClose.onclick = () => { state.showInspector = false; A().render(); };
    if (sel) {
      const bindNum = (id, key, min) => {
        const inp = container.querySelector(id);
        if (inp) inp.onchange = () => { let v = Number(inp.value); if (!Number.isFinite(v)) return; if (min != null) v = Math.max(min, v); sel[key] = v; commitChange(file); A().render(); };
      };
      bindNum('#in-x', 'x'); bindNum('#in-y', 'y'); bindNum('#in-w', 'w', 20); bindNum('#in-h', 'h', 16);
      bindNum('#in-rot', 'rotation'); bindNum('#in-fs', 'fontSize', 8); bindNum('#in-sw', 'strokeWidth', 0); bindNum('#in-rad', 'radius', 0);
      const op = container.querySelector('#in-op'); if (op) op.oninput = () => { sel.opacity = Number(op.value); commitChange(file); A().render(); };
      const bindCol = (id, key) => { const inp = container.querySelector(id); if (inp) inp.onchange = () => { sel[key] = inp.value; commitChange(file); A().render(); }; };
      bindCol('#in-tc', 'color'); bindCol('#in-fill', 'fill'); bindCol('#in-stroke', 'stroke');
      const sh = container.querySelector('#in-shadow'); if (sh) sh.onchange = () => { sel.shadow = sh.checked; commitChange(file); A().render(); };
      const ech = container.querySelector('#in-edit-chart'); if (ech) ech.onclick = () => promptChartModal(file, sel);
    }

    container.querySelectorAll('[data-el-text]').forEach((t) => {
      t.oninput = () => { const el = currentSlide(file).elements.find((x) => x.id === t.dataset.elText); if (el) { el.text = t.innerText; A().scheduleSave(); } };
      t.onblur = () => commitChange(file);
    });
    container.querySelectorAll('[data-tbl-cell]').forEach((td) => {
      td.oninput = () => { const [elId, r, c] = td.dataset.tblCell.split(':'); const el = currentSlide(file).elements.find((x) => x.id === elId); if (el && el.table && el.table.rows[Number(r)]) { el.table.rows[Number(r)][Number(c)] = td.textContent; A().scheduleSave(); } };
      td.onblur = () => commitChange(file);
    });

    const canvas = container.querySelector('#ppt-slide-canvas');
    if (canvas) attachCanvasPointer(canvas, file, dims);
  }

  function buildPrintStage(file) {
    const pd = file.pptData, dims = getDims(file);
    const scale = dims.w > dims.h ? 1.0 : 0.72;
    const html = pd.slides.filter((s) => !s.hidden).map((sl) => `
      <div class="print-slide-page" style="width:${dims.w}px;height:${dims.h}px;background:${slideBgStyle(sl)};transform:scale(${scale});transform-origin:top left;">
        ${renderSlideInner(sl, false)}
      </div>`).join('');
    return { landscape: true, html };
  }

  function handleShortcut(e, file) {
    if (showOverlayEl || presenterOverlayEl) return false;
    if (e.key === 'F5') { e.preventDefault(); startSlideShow(file, 0); return true; }
    const mod = e.ctrlKey || e.metaKey;
    if (mod && e.key.toLowerCase() === 'z') { e.preventDefault(); undo(file); return true; }
    if (mod && e.key.toLowerCase() === 'y') { e.preventDefault(); redo(file); return true; }
    if (mod && e.key.toLowerCase() === 'd' && state.selectedElId) { e.preventDefault(); runAction('dupEl', file); return true; }
    if (e.key === 'Delete' && state.selectedElId && !state.editingElId) { runAction('delEl', file); return true; }
    return false;
  }

  window.OfficePPT = {
    render, state, undo, redo,
    setZoom: (z, file) => { state.zoom = Math.max(50, Math.min(200, z)); fitStage(file); },
    fitStage, renderSlideInner, buildPrintStage, handleShortcut,
    isOverlayOpen: () => !!(showOverlayEl || presenterOverlayEl),
    exitOverlays, runAction,
    commands: [
      { label: 'Chèn Sơ đồ SmartArt (Quy trình / SWOT / Timeline)', group: 'PowerPoint', act: (f) => runAction('addSmartArt', f) },
      { label: 'Vẽ tay S-Pen chèn lên Slide', group: 'PowerPoint', act: (f) => runAction('drawPad', f) },
      { label: 'Tạo & chèn Mã QR lên Slide', group: 'PowerPoint', act: (f) => runAction('addQr', f) },
      { label: 'Thêm Slide mới (chọn bố cục)', group: 'PowerPoint', act: (f) => runAction('newSlide', f) },
      { label: 'Chèn Biểu đồ SVG (Cột / Đường / Tròn)', group: 'PowerPoint', act: (f) => runAction('addChart', f) },
      { label: 'Chèn Hình khối Vector (10 mẫu)', group: 'PowerPoint', act: (f) => runAction('addShape', f) },
      { label: 'Bật/tắt Lưới căn chỉnh (Gridlines)', group: 'PowerPoint', act: (f) => runAction('toggleGrid', f) },
      { label: 'Trình chiếu từ đầu (F5)', group: 'PowerPoint', act: (f) => runAction('playAll', f) },
      { label: 'Mở Chế độ Diễn giả', group: 'PowerPoint', act: (f) => runAction('presenter', f) },
      { label: 'Lưu / Khôi phục Lịch sử phiên bản', group: 'PowerPoint', act: (f) => runAction('versions', f) }
    ]
  };
})();
