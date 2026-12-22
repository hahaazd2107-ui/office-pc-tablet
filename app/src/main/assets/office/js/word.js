/* ============================================================================
   PC-Grade Microsoft Word Engine (100% Offline)
   Touch-safe selection, Undo/Redo, Format Painter, Contextual Table Tools,
   Header/Footer, Ruler, Outline Pane, Styles Gallery, Watermark, PDF Export
   ============================================================================ */
(function () {
  const S = () => window.OfficeStorage;
  const A = () => window.OfficeApp;

  const FONTS = [
    'Times New Roman', 'Calibri', 'Arial', 'Segoe UI',
    'Tahoma', 'Georgia', 'Verdana', 'Courier New'
  ];
  const SIZES = [8, 9, 10, 11, 12, 13, 14, 16, 18, 20, 22, 24, 28, 32, 36, 48, 72];
  const COLORS = [
    '#000000', '#374151', '#6B7280', '#9CA3AF', '#FFFFFF', '#DC2626',
    '#EA580C', '#D97706', '#CA8A04', '#16A34A', '#0F766E', '#0284C7',
    '#185ABD', '#4F46E5', '#7C3AED', '#DB2777', '#7F1D1D', '#78350F',
    '#14532D', '#0C4A6E', '#1E3A8A', '#4C1D95', '#FEF08A', '#DBEAFE'
  ];
  const SYMBOLS = [
    '©', '®', '™', '§', '¶', '•', '–', '—',
    '←', '→', '↑', '↓', '↔', '✓', '✗', '★',
    '±', '×', '÷', '≠', '≤', '≥', '≈', '∞',
    '°', '‰', '€', '£', '¥', '₫', 'α', 'β',
    'Ω', 'μ', 'π', '∑', '√', '¼', '½', '¾'
  ];

  const PAPER_PX = {
    A4: { w: 794, h: 1123 },
    Letter: { w: 816, h: 1056 },
    Legal: { w: 816, h: 1344 }
  };
  const MARGINS_PX = {
    normal: { top: 76, right: 76, bottom: 76, left: 76, label: 'Chuẩn (2.54cm)', cmL: 2.54, cmR: 2.54 },
    vn: { top: 64, right: 60, bottom: 64, left: 94, label: 'Hành chính VN (NĐ 30)', cmL: 3.0, cmR: 2.0 },
    narrow: { top: 42, right: 42, bottom: 42, left: 42, label: 'Hẹp (1.27cm)', cmL: 1.27, cmR: 1.27 },
    wide: { top: 96, right: 120, bottom: 96, left: 120, label: 'Rộng (3.8cm)', cmL: 3.8, cmR: 3.8 }
  };

  const state = {
    activeTab: 'home', // home | insert | layout | view | table
    ribbonCollapsed: false,
    showRuler: true,
    showOutline: false,
    showFind: false,
    viewMode: 'page', // page | web | read
    zoom: 100,
    savedRange: null,
    selectedImg: null,
    activeCell: null,
    inTable: false,
    painterStyle: null,
    docId: null,
    undoStack: [],
    redoStack: [],
    lastHtml: '',
    textColor: '#DC2626',
    highlightColor: '#FEF08A'
  };

  let snapTimer = null;

  function ensureDocHistory(file) {
    if (state.docId !== file.id) {
      state.docId = file.id;
      const html = (file.wordData && file.wordData.html) || '';
      state.undoStack = [html];
      state.redoStack = [];
      state.lastHtml = html;
      state.selectedImg = null;
      state.activeCell = null;
      state.inTable = false;
      state.painterStyle = null;
    }
  }

  function editorEl() {
    return document.getElementById('word-editable');
  }

  function saveSelection() {
    const ed = editorEl();
    if (!ed) return;
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      const r = sel.getRangeAt(0);
      if (ed.contains(r.commonAncestorContainer)) {
        state.savedRange = r.cloneRange();
      }
    }
    updateTableContext();
  }

  function restoreSelection() {
    const ed = editorEl();
    if (!ed) return;
    ed.focus();
    if (state.savedRange) {
      try {
        const sel = window.getSelection();
        sel.removeAllRanges();
        sel.addRange(state.savedRange);
      } catch (_) {}
    }
  }

  function getActiveCellFromSelection() {
    const sel = window.getSelection();
    let node = sel && sel.rangeCount > 0 ? sel.anchorNode : null;
    const ed = editorEl();
    while (node && node !== ed) {
      if (node.nodeType === 1 && (node.tagName === 'TD' || node.tagName === 'TH')) return node;
      node = node.parentNode;
    }
    return null;
  }

  function updateTableContext() {
    const cell = getActiveCellFromSelection();
    const wasInTable = state.inTable;
    state.activeCell = cell;
    state.inTable = !!cell;
    if (wasInTable !== state.inTable) {
      if (!state.inTable && state.activeTab === 'table') state.activeTab = 'home';
      const tabBtn = document.getElementById('word-tab-table');
      if (tabBtn) tabBtn.style.display = state.inTable ? 'inline-flex' : 'none';
    }
  }

  function pushSnapshot(immediate = false) {
    const ed = editorEl();
    if (!ed) return;
    const run = () => {
      const cur = ed.innerHTML;
      if (cur !== state.lastHtml) {
        state.undoStack.push(cur);
        if (state.undoStack.length > 60) state.undoStack.shift();
        state.redoStack = [];
        state.lastHtml = cur;
      }
    };
    if (immediate) { clearTimeout(snapTimer); run(); }
    else { clearTimeout(snapTimer); snapTimer = setTimeout(run, 420); }
  }

  function syncFromDom(file) {
    const ed = editorEl();
    if (!ed || !file) return;
    file.wordData.html = ed.innerHTML;
    file.updatedAt = Date.now();
    A().scheduleSave();
    updateWordStats(file);
    if (state.showOutline) refreshOutline();
  }

  function undo(file) {
    const ed = editorEl();
    if (!ed || state.undoStack.length <= 1) return;
    const cur = state.undoStack.pop();
    state.redoStack.push(cur);
    const prev = state.undoStack[state.undoStack.length - 1];
    ed.innerHTML = prev;
    state.lastHtml = prev;
    syncFromDom(file);
  }

  function redo(file) {
    const ed = editorEl();
    if (!ed || state.redoStack.length === 0) return;
    const next = state.redoStack.pop();
    state.undoStack.push(next);
    ed.innerHTML = next;
    state.lastHtml = next;
    syncFromDom(file);
  }

  function exec(cmd, value, file) {
    restoreSelection();
    try {
      document.execCommand(cmd, false, value);
    } catch (_) {}
    saveSelection();
    pushSnapshot(true);
    syncFromDom(file);
  }

  function applyFontSizePt(pt, file) {
    restoreSelection();
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return;
    const range = sel.getRangeAt(0);
    if (range.collapsed) {
      const span = document.createElement('span');
      span.style.fontSize = pt + 'pt';
      span.innerHTML = '&#8203;';
      range.insertNode(span);
      range.setStart(span.firstChild, 1);
      range.collapse(true);
      sel.removeAllRanges();
      sel.addRange(range);
    } else {
      document.execCommand('fontSize', false, '7');
      const ed = editorEl();
      ed.querySelectorAll('font[size="7"]').forEach((f) => {
        const sp = document.createElement('span');
        sp.style.fontSize = pt + 'pt';
        sp.innerHTML = f.innerHTML;
        f.parentNode.replaceChild(sp, f);
      });
    }
    saveSelection();
    pushSnapshot(true);
    syncFromDom(file);
  }

  function adjustFontSize(delta, file) {
    restoreSelection();
    const sel = window.getSelection();
    let cur = 14;
    if (sel && sel.anchorNode) {
      const el = sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement;
      if (el) {
        const px = parseFloat(window.getComputedStyle(el).fontSize);
        if (px) cur = Math.round(px * 0.75);
      }
    }
    const next = Math.max(8, Math.min(72, cur + delta));
    applyFontSizePt(next, file);
    const szSel = document.getElementById('w-size-sel');
    if (szSel) szSel.value = String(SIZES.reduce((a, b) => Math.abs(b - next) < Math.abs(a - next) ? b : a));
  }

  function applyCaseTransform(mode, file) {
    restoreSelection();
    const sel = window.getSelection();
    if (!sel || sel.isCollapsed) { A().toast('Hãy bôi đen đoạn chữ cần đổi kiểu chữ.'); return; }
    const txt = sel.toString();
    let out = txt;
    if (mode === 'upper') out = txt.toUpperCase();
    else if (mode === 'lower') out = txt.toLowerCase();
    else if (mode === 'title') out = txt.toLowerCase().replace(/(^|\s)\S/g, (c) => c.toUpperCase());
    document.execCommand('insertText', false, out);
    saveSelection();
    pushSnapshot(true);
    syncFromDom(file);
  }

  function applyLineSpacing(val, file) {
    restoreSelection();
    const sel = window.getSelection();
    const ed = editorEl();
    if (!sel || !ed) return;
    let node = sel.anchorNode;
    while (node && node !== ed && !['P', 'DIV', 'H1', 'H2', 'H3', 'LI', 'BLOCKQUOTE'].includes(node.tagName)) {
      node = node.parentNode;
    }
    if (node && node !== ed) {
      node.style.lineHeight = val;
    } else {
      ed.style.lineHeight = val;
    }
    pushSnapshot(true);
    syncFromDom(file);
  }

  function insertHtmlAtCursor(html, file) {
    restoreSelection();
    const ed = editorEl();
    if (!ed) return;
    try {
      document.execCommand('insertHTML', false, html);
    } catch (_) {
      ed.insertAdjacentHTML('beforeend', html);
    }
    saveSelection();
    pushSnapshot(true);
    syncFromDom(file);
  }

  function applyStylePreset(styleKey, file) {
    restoreSelection();
    if (styleKey === 'normal') exec('formatBlock', 'P', file);
    else if (styleKey === 'h1') exec('formatBlock', 'H1', file);
    else if (styleKey === 'h2') exec('formatBlock', 'H2', file);
    else if (styleKey === 'h3') exec('formatBlock', 'H3', file);
    else if (styleKey === 'quote') exec('formatBlock', 'BLOCKQUOTE', file);
    else if (styleKey === 'callout') {
      insertHtmlAtCursor('<div class="callout-box"><strong>Ghi chú nổi bật:</strong> Nhập nội dung tại đây...</div><p><br></p>', file);
    }
  }

  function countStats(file) {
    const wd = file.wordData || S().defaultWordData();
    const txt = S().stripTags(wd.html);
    const words = txt ? txt.split(/\s+/).filter(Boolean).length : 0;
    const chars = txt.length;
    const tmp = document.createElement('div');
    tmp.innerHTML = wd.html || '';
    const paragraphs = Math.max(1, tmp.querySelectorAll('p,h1,h2,h3,li,blockquote').length);
    const tables = tmp.querySelectorAll('table').length;
    const images = tmp.querySelectorAll('img').length;
    const pages = Math.max(1, Math.ceil((tmp.querySelectorAll('.page-break').length + 1) > 1 ? tmp.querySelectorAll('.page-break').length + 1 : words / 380));
    return { words, chars, paragraphs, tables, images, pages };
  }

  function updateWordStats(file) {
    const el = document.getElementById('status-stats-left');
    if (!el) return;
    const st = countStats(file);
    el.innerHTML = `<span>Trang 1/${st.pages}</span><span>•</span><span>${st.words} từ</span><span>•</span><span>${st.chars} ký tự</span>`;
  }

  function refreshOutline() {
    const box = document.getElementById('word-outline-list');
    const ed = editorEl();
    if (!box || !ed) return;
    const headings = Array.from(ed.querySelectorAll('h1, h2, h3'));
    if (!headings.length) {
      box.innerHTML = '<div style="padding:12px;color:var(--text-muted);font-size:12px;">Thêm <b>Tiêu đề 1 / 2 / 3</b> từ thanh Kiểu để tạo mục lục tự động.</div>';
      return;
    }
    box.innerHTML = headings.map((h, i) => `
      <button class="outline-item ${h.tagName.toLowerCase()}" data-jump-h="${i}">${S().escHtml(h.textContent.trim() || '(Trống)')}</button>
    `).join('');
    box.querySelectorAll('[data-jump-h]').forEach((btn) => {
      btn.onclick = () => {
        const h = headings[Number(btn.dataset.jumpH)];
        if (h) h.scrollIntoView({ behavior: 'smooth', block: 'center' });
      };
    });
  }

  /* ==================== TABLE MANIPULATION ==================== */
  function tableAction(action, file) {
    const cell = state.activeCell;
    if (!cell) { A().toast('Hãy đặt con trỏ vào trong một ô bảng trước.'); return; }
    const tr = cell.parentElement;
    const table = cell.closest('table');
    if (!table || !tr) return;
    const colIdx = Array.from(tr.children).indexOf(cell);
    const colCount = tr.children.length;

    if (action === 'addRowAbove' || action === 'addRowBelow') {
      const newTr = document.createElement('tr');
      for (let i = 0; i < colCount; i++) {
        const td = document.createElement('td');
        td.innerHTML = '<br>';
        newTr.appendChild(td);
      }
      if (action === 'addRowAbove') tr.parentNode.insertBefore(newTr, tr);
      else tr.parentNode.insertBefore(newTr, tr.nextSibling);
    } else if (action === 'delRow') {
      if (table.rows.length <= 1) table.remove();
      else tr.remove();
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
    } else if (action === 'headerShade') {
      const firstRow = table.rows[0];
      if (firstRow) {
        Array.from(firstRow.children).forEach((c) => {
          c.style.background = '#185ABD';
          c.style.color = '#FFFFFF';
          c.style.fontWeight = '700';
        });
      }
    } else if (action === 'borderless') {
      const hide = table.dataset.borderless === '1';
      table.dataset.borderless = hide ? '0' : '1';
      table.querySelectorAll('td,th').forEach((c) => {
        c.style.border = hide ? '1px solid #94A3B8' : '1px dashed #CBD5E1';
      });
    } else if (action === 'delTable') {
      table.remove();
      state.activeCell = null;
      state.inTable = false;
      state.activeTab = 'home';
      A().render();
    }
    pushSnapshot(true);
    syncFromDom(file);
  }

  /* ==================== RIBBON HTML ==================== */
  function renderRibbon(file) {
    const wd = file.wordData;
    const tabs = [
      { id: 'home', label: 'Trang đầu' },
      { id: 'insert', label: 'Chèn' },
      { id: 'layout', label: 'Bố cục' },
      { id: 'view', label: 'Xem xét & Xem' }
    ];

    let body = '';
    if (state.activeTab === 'home') {
      body = `
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-act="paste">${window.icon('paste', 20)}<span>Dán</span></button>
            <div class="ribbon-group-cols">
              <button class="rbtn-sm" data-w-act="cut" title="Cắt">${window.icon('cut', 15)}<span>Cắt</span></button>
              <button class="rbtn-sm" data-w-act="copy" title="Sao chép">${window.icon('copy', 15)}<span>Chép</span></button>
            </div>
            <button class="rbtn-lg ${state.painterStyle ? 'active' : ''}" data-w-act="painter" title="Sao chép định dạng">${window.icon('brush', 20)}<span>Chổi định<br>dạng</span></button>
          </div>
          <div class="ribbon-group-label">Bảng tạm</div>
        </div>

        <div class="ribbon-group">
          <div class="ribbon-group-cols">
            <div class="ribbon-row">
              <select class="rbtn-select" id="w-font-sel" style="width:128px;">
                ${FONTS.map((f) => `<option value="${f}">${f}</option>`).join('')}
              </select>
              <select class="rbtn-select" id="w-size-sel" style="width:52px;">
                ${SIZES.map((s) => `<option value="${s}" ${s === 14 ? 'selected' : ''}>${s}</option>`).join('')}
              </select>
              <button class="rbtn-sm" data-w-act="sizeUp" title="Tăng cỡ chữ"><b>A▲</b></button>
              <button class="rbtn-sm" data-w-act="sizeDown" title="Giảm cỡ chữ">A▼</button>
              <button class="rbtn-sm" data-w-act="case" title="Đổi HOA / thường">Aa</button>
              <button class="rbtn-sm" data-w-act="clearFmt" title="Xóa định dạng">${window.icon('clearFmt', 15)}</button>
            </div>
            <div class="ribbon-row">
              <button class="rbtn-sm" data-w-cmd="bold" title="In đậm (Ctrl+B)"><b>B</b></button>
              <button class="rbtn-sm" data-w-cmd="italic" title="In nghiêng (Ctrl+I)"><i>I</i></button>
              <button class="rbtn-sm" data-w-cmd="underline" title="Gạch chân (Ctrl+U)"><u>U</u></button>
              <button class="rbtn-sm" data-w-cmd="strikeThrough" title="Gạch ngang"><s>S</s></button>
              <button class="rbtn-sm" data-w-cmd="subscript" title="Chỉ số dưới">x<sub>2</sub></button>
              <button class="rbtn-sm" data-w-cmd="superscript" title="Chỉ số trên">x<sup>2</sup></button>
              <button class="rcolor-btn" id="w-btn-forecolor" title="Màu chữ"><b style="font-size:13px;">A</b><span class="rcolor-bar" style="background:${state.textColor}"></span></button>
              <button class="rcolor-btn" id="w-btn-hilite" title="Tô nền chữ"><span style="font-size:11px;font-weight:700;background:${state.highlightColor};padding:0 2px;">ab</span><span class="rcolor-bar" style="background:${state.highlightColor}"></span></button>
            </div>
          </div>
          <div class="ribbon-group-label">Phông chữ</div>
        </div>

        <div class="ribbon-group">
          <div class="ribbon-group-cols">
            <div class="ribbon-row">
              <button class="rbtn-sm" data-w-cmd="insertUnorderedList" title="Danh sách dấu đầu dòng">${window.icon('bullets', 16)}</button>
              <button class="rbtn-sm" data-w-cmd="insertOrderedList" title="Danh sách đánh số">${window.icon('numbers', 16)}</button>
              <button class="rbtn-sm" data-w-act="checklist" title="Danh sách kiểm tra">${window.icon('checkList', 16)}</button>
              <button class="rbtn-sm" data-w-cmd="outdent" title="Giảm thụt lề">${window.icon('outdent', 16)}</button>
              <button class="rbtn-sm" data-w-cmd="indent" title="Tăng thụt lề">${window.icon('indent', 16)}</button>
              <select class="rbtn-select" id="w-spacing-sel" title="Giãn dòng" style="width:54px;">
                <option value="1.0">1.0</option>
                <option value="1.15">1.15</option>
                <option value="1.5" selected>1.5</option>
                <option value="2.0">2.0</option>
              </select>
            </div>
            <div class="ribbon-row">
              <button class="rbtn-sm" data-w-cmd="justifyLeft" title="Căn trái">${window.icon('alignL', 16)}</button>
              <button class="rbtn-sm" data-w-cmd="justifyCenter" title="Căn giữa">${window.icon('alignC', 16)}</button>
              <button class="rbtn-sm" data-w-cmd="justifyRight" title="Căn phải">${window.icon('alignR', 16)}</button>
              <button class="rbtn-sm" data-w-cmd="justifyFull" title="Căn đều hai bên">${window.icon('alignJ', 16)}</button>
              <button class="rbtn-sm" data-w-style="callout" title="Khung tô nền">${window.icon('textBox', 15)} Hộp</button>
            </div>
          </div>
          <div class="ribbon-group-label">Đoạn văn</div>
        </div>

        <div class="ribbon-group">
          <div class="ribbon-group-content styles-gallery">
            <button class="style-tile" data-w-style="normal"><span class="st-preview" style="font-size:12px;">AaBb</span><span class="st-name">Bình thường</span></button>
            <button class="style-tile" data-w-style="h1"><span class="st-preview" style="font-size:14px;font-weight:700;color:#103F91;">AaBb</span><span class="st-name">Tiêu đề 1</span></button>
            <button class="style-tile" data-w-style="h2"><span class="st-preview" style="font-size:13px;font-weight:700;color:#185ABD;">AaBb</span><span class="st-name">Tiêu đề 2</span></button>
            <button class="style-tile" data-w-style="h3"><span class="st-preview" style="font-size:12px;font-weight:700;">AaBb</span><span class="st-name">Tiêu đề 3</span></button>
            <button class="style-tile" data-w-style="quote"><span class="st-preview" style="font-size:11.5px;font-style:italic;color:#475569;">"AaBb"</span><span class="st-name">Trích dẫn</span></button>
          </div>
          <div class="ribbon-group-label">Kiểu (Styles)</div>
        </div>

        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg ${state.showFind ? 'active' : ''}" data-w-act="toggleFind">${window.icon('replace', 20)}<span>Tìm &amp;<br>Thay thế</span></button>
          </div>
          <div class="ribbon-group-label">Chỉnh sửa</div>
        </div>
      `;
    } else if (state.activeTab === 'insert') {
      body = `
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-act="coverPage">${window.icon('cover', 21)}<span>Trang bìa</span></button>
            <button class="rbtn-lg" data-w-act="pageBreak">${window.icon('pageBreak', 21)}<span>Ngắt trang</span></button>
          </div>
          <div class="ribbon-group-label">Trang</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-act="insertTable">${window.icon('table', 21)}<span>Bảng biểu</span></button>
            <button class="rbtn-lg" data-w-act="insertImage">${window.icon('image', 21)}<span>Hình ảnh</span></button>
          </div>
          <div class="ribbon-group-label">Bảng &amp; Ảnh</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-style="callout">${window.icon('textBox', 20)}<span>Hộp ghi chú</span></button>
            <button class="rbtn-lg" data-w-act="insertHr">${window.icon('hr', 20)}<span>Đường kẻ</span></button>
            <button class="rbtn-lg" data-w-act="insertSig">${window.icon('signature', 20)}<span>Chữ ký</span></button>
            <button class="rbtn-lg" data-w-act="insertDate">${window.icon('calendar', 20)}<span>Ngày giờ</span></button>
          </div>
          <div class="ribbon-group-label">Khối nội dung</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-act="insertLink">${window.icon('link', 20)}<span>Liên kết</span></button>
            <button class="rbtn-lg" data-w-act="insertSymbol">${window.icon('symbol', 20)}<span>Ký hiệu</span></button>
            <button class="rbtn-lg" data-w-act="editHF">${window.icon('header', 20)}<span>Đầu/Chân<br>trang</span></button>
          </div>
          <div class="ribbon-group-label">Tiện ích</div>
        </div>
      `;
    } else if (state.activeTab === 'layout') {
      body = `
        <div class="ribbon-group">
          <div class="ribbon-group-cols">
            <div class="ribbon-row">
              <span style="font-size:11.5px;color:var(--text-secondary);">Khổ:</span>
              <select class="rbtn-select" id="w-paper-sel">
                <option value="A4" ${wd.paperSize === 'A4' ? 'selected' : ''}>A4 (210×297mm)</option>
                <option value="Letter" ${wd.paperSize === 'Letter' ? 'selected' : ''}>Letter</option>
                <option value="Legal" ${wd.paperSize === 'Legal' ? 'selected' : ''}>Legal</option>
              </select>
            </div>
            <div class="ribbon-row">
              <button class="rbtn-sm ${wd.orientation === 'portrait' ? 'active' : ''}" data-w-orient="portrait">Dọc</button>
              <button class="rbtn-sm ${wd.orientation === 'landscape' ? 'active' : ''}" data-w-orient="landscape">Ngang</button>
            </div>
          </div>
          <div class="ribbon-group-label">Khổ giấy &amp; Hướng</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg ${wd.margins === 'normal' ? 'active' : ''}" data-w-margin="normal">${window.icon('margins', 19)}<span>Chuẩn<br>2.54cm</span></button>
            <button class="rbtn-lg ${wd.margins === 'vn' ? 'active' : ''}" data-w-margin="vn">${window.icon('margins', 19)}<span>Hành chính<br>VN (NĐ 30)</span></button>
            <button class="rbtn-lg ${wd.margins === 'narrow' ? 'active' : ''}" data-w-margin="narrow">${window.icon('margins', 19)}<span>Hẹp<br>1.27cm</span></button>
            <button class="rbtn-lg ${wd.margins === 'wide' ? 'active' : ''}" data-w-margin="wide">${window.icon('margins', 19)}<span>Rộng<br>3.8cm</span></button>
          </div>
          <div class="ribbon-group-label">Căn lề trang</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg ${wd.columns === 1 ? 'active' : ''}" data-w-cols="1">${window.icon('pageMode', 19)}<span>1 Cột</span></button>
            <button class="rbtn-lg ${wd.columns === 2 ? 'active' : ''}" data-w-cols="2">${window.icon('columns', 19)}<span>2 Cột</span></button>
          </div>
          <div class="ribbon-group-label">Chia cột</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-act="watermark">${window.icon('watermark', 20)}<span>Dấu mờ<br>Watermark</span></button>
            <button class="rbtn-lg" id="w-btn-pagecolor">${window.icon('theme', 20)}<span>Màu trang</span></button>
          </div>
          <div class="ribbon-group-label">Nền trang</div>
        </div>
      `;
    } else if (state.activeTab === 'view') {
      body = `
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-act="wordStats">${window.icon('info', 20)}<span>Thống kê<br>từ &amp; trang</span></button>
            <button class="rbtn-lg" data-w-act="trimSpaces">${window.icon('clearFmt', 20)}<span>Chuẩn hóa<br>khoảng trắng</span></button>
          </div>
          <div class="ribbon-group-label">Xem xét</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg ${state.showRuler ? 'active' : ''}" data-w-act="toggleRuler">${window.icon('ruler', 20)}<span>Thước kẻ<br>ngang</span></button>
            <button class="rbtn-lg ${state.showOutline ? 'active' : ''}" data-w-act="toggleOutline">${window.icon('outline', 20)}<span>Ngăn mục<br>lục trái</span></button>
          </div>
          <div class="ribbon-group-label">Hiển thị</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg ${state.viewMode === 'page' ? 'active' : ''}" data-w-view="page">${window.icon('pageMode', 20)}<span>Bố cục<br>trang in</span></button>
            <button class="rbtn-lg ${state.viewMode === 'web' ? 'active' : ''}" data-w-view="web">${window.icon('webMode', 20)}<span>Bố cục<br>Web rộng</span></button>
            <button class="rbtn-lg ${state.viewMode === 'read' ? 'active' : ''}" data-w-view="read">${window.icon('readMode', 20)}<span>Chế độ<br>Đọc</span></button>
          </div>
          <div class="ribbon-group-label">Chế độ xem</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-act="exportDoc">${window.icon('export', 20)}<span>Xuất Word<br>(.doc)</span></button>
            <button class="rbtn-lg" data-w-act="exportPdf">${window.icon('pdf', 20)}<span>Xuất PDF<br>/ In</span></button>
          </div>
          <div class="ribbon-group-label">Xuất tệp</div>
        </div>
      `;
    } else if (state.activeTab === 'table') {
      body = `
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-sm" data-t-act="addRowAbove">+ Dòng trên</button>
            <button class="rbtn-sm" data-t-act="addRowBelow">+ Dòng dưới</button>
            <button class="rbtn-sm" data-t-act="delRow" style="color:var(--danger);">− Xóa dòng</button>
          </div>
          <div class="ribbon-group-label">Hàng</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-sm" data-t-act="addColLeft">+ Cột trái</button>
            <button class="rbtn-sm" data-t-act="addColRight">+ Cột phải</button>
            <button class="rbtn-sm" data-t-act="delCol" style="color:var(--danger);">− Xóa cột</button>
          </div>
          <div class="ribbon-group-label">Cột</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-sm" data-t-act="headerShade">Tô màu tiêu đề</button>
            <button class="rbtn-sm" id="w-btn-cellcolor">Màu nền ô</button>
            <button class="rbtn-sm" data-t-act="borderless">Bật/tắt viền mờ</button>
            <button class="rbtn-sm" data-t-act="delTable" style="color:var(--danger);">Xóa bảng</button>
          </div>
          <div class="ribbon-group-label">Thiết kế bảng</div>
        </div>
      `;
    }

    return `
      <div class="ribbon-tabs-bar">
        <button class="ribbon-file-btn" id="ribbon-open-file">Tệp</button>
        ${tabs.map((t) => `<button class="ribbon-tab ${state.activeTab === t.id ? 'active' : ''}" data-w-tab="${t.id}">${t.label}</button>`).join('')}
        <button class="ribbon-tab contextual ${state.activeTab === 'table' ? 'active' : ''}" id="word-tab-table" data-w-tab="table" style="display:${state.inTable ? 'inline-flex' : 'none'}">Thiết kế Bảng</button>
        <div class="ribbon-tab-spacer"></div>
        <button class="ribbon-collapse-btn" id="w-ribbon-toggle" title="Thu gọn / Mở rộng Ribbon">${window.icon(state.ribbonCollapsed ? 'chevronDown' : 'chevronUp', 16)}</button>
      </div>
      <div class="ribbon-body ${state.ribbonCollapsed ? 'collapsed' : ''}" id="word-ribbon-body">${body}</div>
    `;
  }

  function renderRuler(wd) {
    if (!state.showRuler || state.viewMode !== 'page') return '';
    const base = PAPER_PX[wd.paperSize] || PAPER_PX.A4;
    const width = wd.orientation === 'landscape' ? base.h : base.w;
    const m = MARGINS_PX[wd.margins] || MARGINS_PX.normal;
    const cmPx = 37.8;
    const maxCm = Math.floor(width / cmPx);
    let ticks = '';
    for (let i = 0; i <= maxCm; i++) {
      const x = i * cmPx;
      ticks += `<span class="ruler-tick" style="left:${x}px;height:8px;"></span>`;
      if (i > 0 && i < maxCm) ticks += `<span class="ruler-num" style="left:${x}px;">${i}</span>`;
      if (i < maxCm) ticks += `<span class="ruler-tick" style="left:${x + cmPx / 2}px;height:4px;"></span>`;
    }
    return `
      <div class="word-ruler-bar">
        <div class="word-ruler-track" style="width:${width}px;transform:scaleX(${state.zoom / 100});transform-origin:center;">
          <div class="ruler-margin-shade" style="left:0;width:${m.left}px;"></div>
          <div class="ruler-margin-shade" style="right:0;width:${m.right}px;"></div>
          ${ticks}
        </div>
      </div>`;
  }

  function render(container, file) {
    ensureDocHistory(file);
    if (!file.wordData) file.wordData = S().defaultWordData();
    const wd = file.wordData;
    const base = PAPER_PX[wd.paperSize] || PAPER_PX.A4;
    const pW = wd.orientation === 'landscape' ? base.h : base.w;
    const pH = wd.orientation === 'landscape' ? base.w : base.h;
    const m = MARGINS_PX[wd.margins] || MARGINS_PX.normal;

    const scale = state.viewMode === 'page' ? state.zoom / 100 : 1;

    container.innerHTML = `
      ${renderRibbon(file)}
      <div class="word-shell">
        ${state.showOutline ? `
          <aside class="word-nav-pane">
            <div class="pane-header"><span>Mục lục tài liệu</span><button class="icon-act" style="width:22px;height:22px;" id="w-close-outline">${window.icon('close', 13)}</button></div>
            <div class="word-outline-list" id="word-outline-list"></div>
          </aside>
        ` : ''}
        <div class="word-editor-col">
          ${renderRuler(wd)}
          ${state.showFind ? `
            <div class="word-find-bar">
              <input type="text" id="w-find-inp" placeholder="Tìm văn bản...">
              <input type="text" id="w-replace-inp" placeholder="Thay thế bằng...">
              <button class="btn btn-sm btn-primary" id="w-find-next">Tìm tiếp</button>
              <button class="btn btn-sm" id="w-replace-all">Thay thế tất cả</button>
              <button class="icon-act" id="w-find-close">${window.icon('close', 15)}</button>
            </div>
          ` : ''}
          <div class="word-scroller" id="word-scroller">
            <div class="word-paper-zoom" style="transform:scale(${scale});">
              <div class="word-paper ${state.viewMode === 'web' ? 'web-mode' : state.viewMode === 'read' ? 'read-mode' : ''}"
                   id="word-paper"
                   style="width:${pW}px; min-height:${pH}px; padding:${m.top}px ${m.right}px ${m.bottom}px ${m.left}px; background:${wd.pageColor || '#FFFFFF'};">
                ${wd.watermark ? `<div class="word-watermark"><span>${S().escHtml(wd.watermark)}</span></div>` : ''}
                <div class="word-hf" id="word-header" contenteditable="true" data-placeholder="Nhấn vào đây để nhập tiêu đề đầu trang (Header)...">${S().escHtml(wd.header || '')}</div>
                <div class="word-content" id="word-editable" contenteditable="true" spellcheck="false"
                     style="${wd.columns === 2 ? 'column-count:2;column-gap:32px;column-rule:1px solid #E5E7EB;' : ''}">${wd.html || '<p><br></p>'}</div>
                <div class="word-hf footer" id="word-footer-wrap">
                  <div id="word-footer" contenteditable="true" data-placeholder="Chân trang (Footer)..." style="flex:1;outline:none;">${S().escHtml(wd.footer || '')}</div>
                  <span style="font-size:10.5px;color:#9CA3AF;margin-left:12px;">Trang 1</span>
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>
    `;

    bindEvents(container, file);
    updateWordStats(file);
    if (state.showOutline) refreshOutline();
  }

  function showImgToolbar(img, file) {
    removeImgToolbar();
    state.selectedImg = img;
    img.classList.add('img-selected');
    const bar = document.createElement('div');
    bar.className = 'word-img-toolbar';
    bar.id = 'word-img-toolbar';
    bar.innerHTML = `
      <span style="font-size:11px;opacity:.75;margin-right:4px;">Ảnh:</span>
      <button data-iw="25%">25%</button>
      <button data-iw="50%">50%</button>
      <button data-iw="75%">75%</button>
      <button data-iw="100%">100%</button>
      <span style="opacity:.4">|</span>
      <button data-ia="left">Trái</button>
      <button data-ia="center">Giữa</button>
      <button data-ia="right">Phải</button>
      <span style="opacity:.4">|</span>
      <button data-id="del" style="color:#FCA5A5;">Xóa</button>
    `;
    document.body.appendChild(bar);
    bar.querySelectorAll('[data-iw]').forEach((b) => {
      b.onclick = () => {
        img.style.width = b.dataset.iw;
        img.style.height = 'auto';
        pushSnapshot(true); syncFromDom(file);
      };
    });
    bar.querySelectorAll('[data-ia]').forEach((b) => {
      b.onclick = () => {
        img.style.display = 'block';
        if (b.dataset.ia === 'left') { img.style.marginLeft = '0'; img.style.marginRight = 'auto'; }
        else if (b.dataset.ia === 'center') { img.style.marginLeft = 'auto'; img.style.marginRight = 'auto'; }
        else { img.style.marginLeft = 'auto'; img.style.marginRight = '0'; }
        pushSnapshot(true); syncFromDom(file);
      };
    });
    bar.querySelector('[data-id="del"]').onclick = () => {
      img.remove(); removeImgToolbar(); pushSnapshot(true); syncFromDom(file);
    };
  }

  function removeImgToolbar() {
    const old = document.getElementById('word-img-toolbar');
    if (old) old.remove();
    if (state.selectedImg) {
      state.selectedImg.classList.remove('img-selected');
      state.selectedImg = null;
    }
  }

  function showColorPopover(anchorEl, onPick, title = 'Chọn màu') {
    const old = document.getElementById('w-color-pop');
    if (old) old.remove();
    const r = anchorEl.getBoundingClientRect();
    const pop = document.createElement('div');
    pop.id = 'w-color-pop';
    pop.className = 'color-popover';
    pop.style.left = Math.min(window.innerWidth - 224, Math.max(8, r.left)) + 'px';
    pop.style.top = (r.bottom + 6) + 'px';
    pop.innerHTML = `
      <div style="font-size:11.5px;font-weight:600;margin-bottom:6px;color:var(--text-secondary);">${title}</div>
      <div class="swatch-grid">${COLORS.map((c) => `<button class="swatch" data-c="${c}" style="background:${c};"></button>`).join('')}</div>
      <div style="display:flex;align-items:center;gap:6px;font-size:11.5px;">
        <span>Tùy chỉnh:</span>
        <input type="color" id="w-custom-color" value="#185ABD" style="height:26px;border:none;cursor:pointer;">
        <button class="btn btn-sm" id="w-clear-color" style="margin-left:auto;">Xóa màu</button>
      </div>
    `;
    document.body.appendChild(pop);
    pop.querySelectorAll('.swatch').forEach((s) => {
      s.onpointerdown = (e) => e.preventDefault();
      s.onclick = () => { onPick(s.dataset.c); pop.remove(); };
    });
    pop.querySelector('#w-custom-color').onchange = (e) => { onPick(e.target.value); pop.remove(); };
    pop.querySelector('#w-clear-color').onclick = () => { onPick('transparent'); pop.remove(); };
    setTimeout(() => {
      const close = (ev) => { if (!pop.contains(ev.target) && ev.target !== anchorEl) { pop.remove(); document.removeEventListener('pointerdown', close); } };
      document.addEventListener('pointerdown', close);
    }, 10);
  }

  function promptInsertTable(file) {
    A().showModal({
      title: 'Chèn bảng biểu',
      body: `
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;">
          <div class="form-row"><label>Số dòng</label><input type="number" id="tbl-rows" value="4" min="1" max="20"></div>
          <div class="form-row"><label>Số cột</label><input type="number" id="tbl-cols" value="4" min="1" max="10"></div>
        </div>
        <label style="display:flex;align-items:center;gap:8px;font-size:13px;"><input type="checkbox" id="tbl-head" checked> Có dòng tiêu đề tô nền xanh</label>
      `,
      confirmText: 'Chèn bảng',
      onConfirm: () => {
        const rows = Math.max(1, Math.min(20, Number(document.getElementById('tbl-rows').value) || 3));
        const cols = Math.max(1, Math.min(10, Number(document.getElementById('tbl-cols').value) || 3));
        const head = document.getElementById('tbl-head').checked;
        let html = '<table>';
        for (let r = 0; r < rows; r++) {
          html += '<tr>';
          for (let c = 0; c < cols; c++) {
            if (r === 0 && head) html += `<th style="background:#185ABD;color:#FFFFFF;">Cột ${c + 1}</th>`;
            else html += '<td><br></td>';
          }
          html += '</tr>';
        }
        html += '</table><p><br></p>';
        insertHtmlAtCursor(html, file);
      }
    });
  }

  function promptSymbols(file) {
    A().showModal({
      title: 'Chèn ký hiệu đặc biệt (Ω)',
      body: `<div class="symbol-grid">${SYMBOLS.map((s) => `<button class="symbol-btn" data-sym="${S().escHtml(s)}">${s}</button>`).join('')}</div>`,
      hideConfirm: true,
      onOpen: (box, close) => {
        box.querySelectorAll('[data-sym]').forEach((b) => {
          b.onclick = () => { insertHtmlAtCursor(b.dataset.sym, file); close(); };
        });
      }
    });
  }

  function promptWatermark(file) {
    const wd = file.wordData;
    A().showModal({
      title: 'Dấu mờ Watermark',
      body: `
        <div class="form-row"><label>Chọn mẫu nhanh</label>
          <div style="display:flex;gap:6px;flex-wrap:wrap;">
            ${['', 'BẢN NHÁP', 'MẬT', 'NỘI BỘ', 'SAO Y BẢN CHÍNH'].map((w) => `<button class="btn btn-sm" data-wm="${w}">${w || 'Không dùng'}</button>`).join('')}
          </div>
        </div>
        <div class="form-row"><label>Chữ tùy chỉnh</label><input type="text" id="wm-inp" value="${S().escHtml(wd.watermark || '')}" placeholder="Ví dụ: TÀI LIỆU HỌP"></div>
      `,
      confirmText: 'Áp dụng',
      onOpen: (box) => {
        box.querySelectorAll('[data-wm]').forEach((b) => {
          b.onclick = () => { box.querySelector('#wm-inp').value = b.dataset.wm; };
        });
      },
      onConfirm: () => {
        wd.watermark = document.getElementById('wm-inp').value.trim();
        file.updatedAt = Date.now(); A().scheduleSave(); A().render();
      }
    });
  }

  function promptHeaderFooter(file) {
    const wd = file.wordData;
    A().showModal({
      title: 'Chỉnh sửa Đầu & Chân trang',
      body: `
        <div class="form-row"><label>Tiêu đề đầu trang (Header)</label><input type="text" id="hf-head" value="${S().escHtml(wd.header || '')}"></div>
        <div class="form-row"><label>Nội dung chân trang (Footer)</label><input type="text" id="hf-foot" value="${S().escHtml(wd.footer || '')}"></div>
      `,
      confirmText: 'Lưu',
      onConfirm: () => {
        wd.header = document.getElementById('hf-head').value;
        wd.footer = document.getElementById('hf-foot').value;
        file.updatedAt = Date.now(); A().scheduleSave(); A().render();
      }
    });
  }

  function runAction(act, file) {
    switch (act) {
      case 'paste':
        if (navigator.clipboard && navigator.clipboard.readText) {
          navigator.clipboard.readText().then((t) => insertHtmlAtCursor(S().escHtml(t).replace(/\n/g, '<br>'), file)).catch(() => exec('paste', null, file));
        } else exec('paste', null, file);
        break;
      case 'cut': exec('cut', null, file); break;
      case 'copy': exec('copy', null, file); break;
      case 'painter': {
        if (state.painterStyle) { state.painterStyle = null; A().render(); break; }
        const sel = window.getSelection();
        if (!sel || !sel.anchorNode) { A().toast('Chọn đoạn chữ mẫu trước.'); break; }
        const el = sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement;
        const cs = window.getComputedStyle(el);
        state.painterStyle = {
          fontFamily: cs.fontFamily,
          fontSize: cs.fontSize,
          fontWeight: cs.fontWeight,
          fontStyle: cs.fontStyle,
          color: cs.color,
          backgroundColor: cs.backgroundColor
        };
        A().toast('Đã sao chép định dạng — hãy bôi đen đoạn chữ đích.');
        A().render();
        break;
      }
      case 'sizeUp': adjustFontSize(2, file); break;
      case 'sizeDown': adjustFontSize(-2, file); break;
      case 'case': applyCaseTransform('upper', file); break;
      case 'clearFmt': exec('removeFormat', null, file); break;
      case 'checklist':
        insertHtmlAtCursor('<ul class="checklist"><li><input type="checkbox"> Đầu việc mới</li></ul><p><br></p>', file);
        break;
      case 'toggleFind': state.showFind = !state.showFind; A().render(); break;
      case 'coverPage':
        insertHtmlAtCursor('<div class="cover-block"><p style="color:#185ABD;font-weight:700;letter-spacing:2px;">TÀI LIỆU CHÍNH THỨC</p><h1 style="font-size:24pt;">TIÊU ĐỀ BÁO CÁO</h1><p>Phụ đề hoặc mô tả ngắn gọn nội dung</p><p style="margin-top:24px;color:#6B7280;">Tác giả • ' + new Date().toLocaleDateString('vi-VN') + '</p></div><div class="page-break">NGẮT TRANG</div><p><br></p>', file);
        break;
      case 'pageBreak': insertHtmlAtCursor('<div class="page-break">NGẮT TRANG</div><p><br></p>', file); break;
      case 'insertTable': promptInsertTable(file); break;
      case 'insertImage':
        S().pickImage((dataUri) => {
          insertHtmlAtCursor(`<p style="text-align:center;"><img src="${dataUri}" style="width:70%;height:auto;"></p><p><br></p>`, file);
        });
        break;
      case 'insertHr': insertHtmlAtCursor('<hr><p><br></p>', file); break;
      case 'insertSig':
        insertHtmlAtCursor('<table style="width:100%;border:none;margin-top:20px;"><tr><td style="border:none;width:50%;"></td><td style="border:none;width:50%;text-align:center;"><p><em>Ngày ' + new Date().getDate() + ' tháng ' + (new Date().getMonth() + 1) + ' năm ' + new Date().getFullYear() + '</em></p><p><strong>NGƯỜI LẬP BIỂU</strong></p><p style="margin-top:42px;"><em>(Ký và ghi rõ họ tên)</em></p></td></tr></table>', file);
        break;
      case 'insertDate':
        insertHtmlAtCursor(new Date().toLocaleDateString('vi-VN', { weekday: 'long', day: '2-digit', month: '2-digit', year: 'numeric' }), file);
        break;
      case 'insertLink':
        A().showModal({
          title: 'Chèn liên kết (Hyperlink)',
          body: '<div class="form-row"><label>Chữ hiển thị</label><input id="lnk-t" value="Xem tài liệu"></div><div class="form-row"><label>Địa chỉ URL</label><input id="lnk-u" value="https://"></div>',
          confirmText: 'Chèn',
          onConfirm: () => {
            const t = document.getElementById('lnk-t').value || 'Liên kết';
            const u = document.getElementById('lnk-u').value || '#';
            insertHtmlAtCursor(`<a href="${S().escHtml(u)}" style="color:#185ABD;text-decoration:underline;">${S().escHtml(t)}</a>`, file);
          }
        });
        break;
      case 'insertSymbol': promptSymbols(file); break;
      case 'editHF': promptHeaderFooter(file); break;
      case 'watermark': promptWatermark(file); break;
      case 'toggleRuler': state.showRuler = !state.showRuler; A().render(); break;
      case 'toggleOutline': state.showOutline = !state.showOutline; A().render(); break;
      case 'wordStats': {
        const st = countStats(file);
        A().showModal({
          title: 'Thống kê tài liệu chi tiết',
          body: `<div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;font-size:13.5px;">
            <div class="bs-card" style="margin:0;"><strong>Số từ:</strong> ${st.words}</div>
            <div class="bs-card" style="margin:0;"><strong>Số ký tự:</strong> ${st.chars}</div>
            <div class="bs-card" style="margin:0;"><strong>Số đoạn văn:</strong> ${st.paragraphs}</div>
            <div class="bs-card" style="margin:0;"><strong>Ước tính trang:</strong> ${st.pages}</div>
            <div class="bs-card" style="margin:0;"><strong>Số bảng biểu:</strong> ${st.tables}</div>
            <div class="bs-card" style="margin:0;"><strong>Số hình ảnh:</strong> ${st.images}</div>
          </div>`,
          hideConfirm: true
        });
        break;
      }
      case 'trimSpaces': {
        const ed = editorEl();
        if (ed) {
          ed.innerHTML = ed.innerHTML.replace(/(&nbsp;|\s){2,}/g, ' ');
          pushSnapshot(true); syncFromDom(file);
          A().toast('Đã chuẩn hóa khoảng trắng thừa.');
        }
        break;
      }
      case 'exportDoc': A().exportDocNative(file.id, 'doc'); break;
      case 'exportPdf': A().printDocById(file.id); break;
    }
  }

  function bindEvents(container, file) {
    const fileBtn = container.querySelector('#ribbon-open-file');
    if (fileBtn) fileBtn.onclick = () => A().openBackstage();

    // Prevent focus steal on ribbon action buttons (critical for Android touchscreen!)
    container.querySelectorAll('#word-ribbon-body button').forEach((b) => {
      b.onpointerdown = (e) => e.preventDefault();
    });

    container.querySelectorAll('[data-w-tab]').forEach((t) => {
      t.onclick = () => { state.activeTab = t.dataset.wTab; state.ribbonCollapsed = false; A().render(); };
    });

    const toggle = container.querySelector('#w-ribbon-toggle');
    if (toggle) toggle.onclick = () => { state.ribbonCollapsed = !state.ribbonCollapsed; A().render(); };

    container.querySelectorAll('[data-w-cmd]').forEach((b) => {
      b.onclick = () => exec(b.dataset.wCmd, null, file);
    });
    container.querySelectorAll('[data-w-act]').forEach((b) => {
      b.onclick = () => runAction(b.dataset.wAct, file);
    });
    container.querySelectorAll('[data-w-style]').forEach((b) => {
      b.onclick = () => applyStylePreset(b.dataset.wStyle, file);
    });
    container.querySelectorAll('[data-t-act]').forEach((b) => {
      b.onclick = () => tableAction(b.dataset.tAct, file);
    });

    const fontSel = container.querySelector('#w-font-sel');
    if (fontSel) fontSel.onchange = () => exec('fontName', fontSel.value, file);
    const sizeSel = container.querySelector('#w-size-sel');
    if (sizeSel) sizeSel.onchange = () => applyFontSizePt(Number(sizeSel.value), file);
    const spSel = container.querySelector('#w-spacing-sel');
    if (spSel) spSel.onchange = () => applyLineSpacing(spSel.value, file);

    const foreBtn = container.querySelector('#w-btn-forecolor');
    if (foreBtn) foreBtn.onclick = () => showColorPopover(foreBtn, (c) => {
      state.textColor = c === 'transparent' ? '#000000' : c;
      exec('foreColor', state.textColor, file);
      const bar = foreBtn.querySelector('.rcolor-bar');
      if (bar) bar.style.background = state.textColor;
    }, 'Màu chữ');

    const hilBtn = container.querySelector('#w-btn-hilite');
    if (hilBtn) hilBtn.onclick = () => showColorPopover(hilBtn, (c) => {
      state.highlightColor = c;
      exec('hiliteColor', c === 'transparent' ? 'transparent' : c, file);
      const bar = hilBtn.querySelector('.rcolor-bar');
      if (bar) bar.style.background = c === 'transparent' ? '#FFFFFF' : c;
    }, 'Tô sáng chữ');

    const cellBtn = container.querySelector('#w-btn-cellcolor');
    if (cellBtn) cellBtn.onclick = () => showColorPopover(cellBtn, (c) => {
      if (state.activeCell) {
        state.activeCell.style.background = c;
        pushSnapshot(true); syncFromDom(file);
      }
    }, 'Màu nền ô bảng');

    const pageColBtn = container.querySelector('#w-btn-pagecolor');
    if (pageColBtn) pageColBtn.onclick = () => showColorPopover(pageColBtn, (c) => {
      file.wordData.pageColor = c === 'transparent' ? '#FFFFFF' : c;
      file.updatedAt = Date.now(); A().scheduleSave(); A().render();
    }, 'Màu nền trang giấy');

    const paperSel = container.querySelector('#w-paper-sel');
    if (paperSel) paperSel.onchange = () => { file.wordData.paperSize = paperSel.value; A().scheduleSave(); A().render(); };
    container.querySelectorAll('[data-w-orient]').forEach((b) => {
      b.onclick = () => { file.wordData.orientation = b.dataset.wOrient; A().scheduleSave(); A().render(); };
    });
    container.querySelectorAll('[data-w-margin]').forEach((b) => {
      b.onclick = () => { file.wordData.margins = b.dataset.wMargin; A().scheduleSave(); A().render(); };
    });
    container.querySelectorAll('[data-w-cols]').forEach((b) => {
      b.onclick = () => { file.wordData.columns = Number(b.dataset.wCols); A().scheduleSave(); A().render(); };
    });
    container.querySelectorAll('[data-w-view]').forEach((b) => {
      b.onclick = () => { state.viewMode = b.dataset.wView; A().render(); };
    });

    const closeOut = container.querySelector('#w-close-outline');
    if (closeOut) closeOut.onclick = () => { state.showOutline = false; A().render(); };

    // Find & Replace
    const findClose = container.querySelector('#w-find-close');
    if (findClose) findClose.onclick = () => { state.showFind = false; A().render(); };
    const findNext = container.querySelector('#w-find-next');
    if (findNext) findNext.onclick = () => {
      const q = document.getElementById('w-find-inp').value;
      if (q && window.find) {
        if (!window.find(q, false, false, true, false, false, false)) A().toast('Không tìm thấy thêm "' + q + '"');
      }
    };
    const repAll = container.querySelector('#w-replace-all');
    if (repAll) repAll.onclick = () => {
      const q = document.getElementById('w-find-inp').value;
      const rep = document.getElementById('w-replace-inp').value;
      const ed = editorEl();
      if (!q || !ed) return;
      let count = 0;
      const walker = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
      const nodes = [];
      let n;
      while ((n = walker.nextNode())) nodes.push(n);
      nodes.forEach((tn) => {
        if (tn.nodeValue.includes(q)) {
          const parts = tn.nodeValue.split(q);
          count += parts.length - 1;
          tn.nodeValue = parts.join(rep);
        }
      });
      pushSnapshot(true); syncFromDom(file);
      A().toast(`Đã thay thế ${count} kết quả.`);
    };

    // Header / Footer live sync
    const hdr = container.querySelector('#word-header');
    if (hdr) hdr.oninput = () => { file.wordData.header = hdr.textContent; A().scheduleSave(); };
    const ftr = container.querySelector('#word-footer');
    if (ftr) ftr.oninput = () => { file.wordData.footer = ftr.textContent; A().scheduleSave(); };

    // Editor events
    const ed = editorEl();
    if (ed) {
      ed.oninput = () => { pushSnapshot(false); syncFromDom(file); };
      ed.onkeyup = saveSelection;
      ed.onpointerup = (e) => {
        saveSelection();
        if (state.painterStyle) {
          const sel = window.getSelection();
          if (sel && !sel.isCollapsed) {
            const st = state.painterStyle;
            const span = document.createElement('span');
            Object.assign(span.style, st);
            try {
              const r = sel.getRangeAt(0);
              span.appendChild(r.extractContents());
              r.insertNode(span);
              state.painterStyle = null;
              pushSnapshot(true); syncFromDom(file); A().render();
            } catch (_) { state.painterStyle = null; }
          }
        }
        if (e.target && e.target.tagName === 'IMG') showImgToolbar(e.target, file);
        else removeImgToolbar();
      };
      ed.onclick = (e) => {
        if (e.target && e.target.tagName === 'IMG') showImgToolbar(e.target, file);
        else if (e.target && e.target.tagName === 'INPUT' && e.target.type === 'checkbox') {
          setTimeout(() => { pushSnapshot(true); syncFromDom(file); }, 20);
        }
      };
    }
  }

  function buildPrintStage(file) {
    const wd = file.wordData || S().defaultWordData();
    const m = MARGINS_PX[wd.margins] || MARGINS_PX.normal;
    const isLand = wd.orientation === 'landscape';
    return {
      landscape: isLand,
      html: `<div class="print-word-page" style="padding:${Math.round(m.top * 0.6)}px ${Math.round(m.right * 0.6)}px; background:${wd.pageColor || '#FFFFFF'};">
        ${wd.watermark ? `<div style="position:fixed;top:40%;left:10%;right:10%;text-align:center;font-size:64pt;font-weight:800;color:rgba(15,23,42,0.06);transform:rotate(-32deg);pointer-events:none;">${S().escHtml(wd.watermark)}</div>` : ''}
        ${wd.header ? `<div style="font-size:9.5pt;color:#6B7280;border-bottom:1px solid #E5E7EB;padding-bottom:4px;margin-bottom:14px;">${S().escHtml(wd.header)}</div>` : ''}
        <div style="${wd.columns === 2 ? 'column-count:2;column-gap:26px;' : ''}line-height:1.5;font-size:13pt;">${wd.html || ''}</div>
        ${wd.footer ? `<div style="font-size:9.5pt;color:#6B7280;border-top:1px solid #E5E7EB;padding-top:4px;margin-top:16px;">${S().escHtml(wd.footer)}</div>` : ''}
      </div>`
    };
  }

  function handleShortcut(e, file) {
    const mod = e.ctrlKey || e.metaKey;
    if (!mod) return false;
    const k = e.key.toLowerCase();
    if (k === 'z') { e.preventDefault(); if (e.shiftKey) redo(file); else undo(file); return true; }
    if (k === 'y') { e.preventDefault(); redo(file); return true; }
    if (k === 'f') { e.preventDefault(); state.showFind = !state.showFind; A().render(); return true; }
    if (k === 'p') { e.preventDefault(); A().printDocById(file.id); return true; }
    return false;
  }

  window.OfficeWord = {
    render,
    state,
    undo,
    redo,
    setZoom: (z, file) => { state.zoom = Math.max(50, Math.min(200, z)); A().render(); },
    buildPrintStage,
    handleShortcut,
    runAction,
    commands: [
      { label: 'Chèn bảng biểu mới', group: 'Word', act: (f) => runAction('insertTable', f) },
      { label: 'Chèn hình ảnh từ máy tính bảng', group: 'Word', act: (f) => runAction('insertImage', f) },
      { label: 'Chèn trang bìa chuyên nghiệp', group: 'Word', act: (f) => runAction('coverPage', f) },
      { label: 'Chèn ngắt trang', group: 'Word', act: (f) => runAction('pageBreak', f) },
      { label: 'Chèn ký hiệu đặc biệt (Ω)', group: 'Word', act: (f) => runAction('insertSymbol', f) },
      { label: 'Tìm kiếm & Thay thế', group: 'Word', act: (f) => runAction('toggleFind', f) },
      { label: 'Bật/tắt thanh thước kẻ ngang', group: 'Word', act: (f) => runAction('toggleRuler', f) },
      { label: 'Bật/tắt mục lục điều hướng', group: 'Word', act: (f) => runAction('toggleOutline', f) },
      { label: 'Cài đặt dấu mờ Watermark', group: 'Word', act: (f) => runAction('watermark', f) },
      { label: 'Chỉnh Đầu & Chân trang (Header/Footer)', group: 'Word', act: (f) => runAction('editHF', f) },
      { label: 'Thống kê số từ & số trang', group: 'Word', act: (f) => runAction('wordStats', f) },
      { label: 'Xuất tệp Word (.doc)', group: 'Word', act: (f) => runAction('exportDoc', f) }
    ]
  };
})();
