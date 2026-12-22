/* ============================================================================
   PC-Grade Microsoft Word Engine v3.0 (100% Offline)
   Auto TOC, Footnotes, Comments Pane, S-Pen Drawing/Signature, Offline QR,
   SVG Charts, Math Equations, Page Borders, Drop Cap, Read Aloud TTS, Dark Paper
   ============================================================================ */
(function () {
  const S = () => window.OfficeStorage;
  const A = () => window.OfficeApp;
  const T = () => window.OfficeTools;

  const FONTS = ['Times New Roman', 'Calibri', 'Arial', 'Segoe UI', 'Tahoma', 'Georgia', 'Verdana', 'Courier New'];
  const SIZES = [8, 9, 10, 11, 12, 13, 14, 16, 18, 20, 22, 24, 28, 32, 36, 48, 72];
  const COLORS = [
    '#000000', '#374151', '#6B7280', '#9CA3AF', '#FFFFFF', '#DC2626',
    '#EA580C', '#D97706', '#CA8A04', '#16A34A', '#0F766E', '#0284C7',
    '#185ABD', '#4F46E5', '#7C3AED', '#DB2777', '#7F1D1D', '#78350F',
    '#14532D', '#0C4A6E', '#1E3A8A', '#4C1D95', '#FEF08A', '#DBEAFE'
  ];
  const SYMBOLS = [
    '©', '®', '™', '§', '¶', '•', '–', '—', '←', '→', '↑', '↓', '↔', '✓', '✗', '★',
    '±', '×', '÷', '≠', '≤', '≥', '≈', '∞', '°', '‰', '€', '£', '¥', '₫', 'α', 'β',
    'Ω', 'μ', 'π', '∑', '√', '¼', '½', '¾'
  ];
  const EQUATIONS = [
    { label: 'Nghiệm PT bậc 2', html: 'x = (-b ± √(b² - 4ac)) / 2a' },
    { label: 'Định lý Pytago', html: 'a² + b² = c²' },
    { label: 'Tích phân xác định', html: '∫<sub>a</sub><sup>b</sup> f(x) dx = F(b) − F(a)' },
    { label: 'Tổng Sigma', html: '∑<sub>i=1</sub><sup>n</sup> x<sub>i</sub> / n' },
    { label: 'Năng lượng Einstein', html: 'E = m · c²' },
    { label: 'Diện tích hình tròn', html: 'S = π · r²' },
    { label: 'Xác suất điều kiện', html: 'P(A|B) = P(A ∩ B) / P(B)' },
    { label: 'Giới hạn hàm số', html: 'lim<sub>x→∞</sub> (1 + 1/x)<sup>x</sup> = e' }
  ];

  const PAPER_PX = { A4: { w: 794, h: 1123 }, Letter: { w: 816, h: 1056 }, Legal: { w: 816, h: 1344 } };
  const MARGINS_PX = {
    normal: { top: 76, right: 76, bottom: 76, left: 76 },
    vn: { top: 64, right: 60, bottom: 64, left: 94 },
    narrow: { top: 42, right: 42, bottom: 42, left: 42 },
    wide: { top: 96, right: 120, bottom: 96, left: 120 }
  };

  const state = {
    activeTab: 'home', // home | insert | layout | review | view | table
    ribbonCollapsed: false,
    showRuler: true,
    showOutline: false,
    showComments: false,
    showFind: false,
    showTts: false,
    ttsRate: 1.0,
    darkPaper: false,
    viewMode: 'page',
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

  function editorEl() { return document.getElementById('word-editable'); }

  function saveSelection() {
    const ed = editorEl();
    if (!ed) return;
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      const r = sel.getRangeAt(0);
      if (ed.contains(r.commonAncestorContainer)) state.savedRange = r.cloneRange();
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
    const wasIn = state.inTable;
    state.activeCell = cell;
    state.inTable = !!cell;
    if (wasIn !== state.inTable) {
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
    state.redoStack.push(state.undoStack.pop());
    const prev = state.undoStack[state.undoStack.length - 1];
    ed.innerHTML = prev; state.lastHtml = prev; syncFromDom(file);
  }

  function redo(file) {
    const ed = editorEl();
    if (!ed || !state.redoStack.length) return;
    const next = state.redoStack.pop();
    state.undoStack.push(next);
    ed.innerHTML = next; state.lastHtml = next; syncFromDom(file);
  }

  function exec(cmd, value, file) {
    restoreSelection();
    try { document.execCommand(cmd, false, value); } catch (_) {}
    saveSelection(); pushSnapshot(true); syncFromDom(file);
  }

  function applyFontSizePt(pt, file) {
    restoreSelection();
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return;
    const range = sel.getRangeAt(0);
    if (range.collapsed) {
      const span = document.createElement('span');
      span.style.fontSize = pt + 'pt'; span.innerHTML = '&#8203;';
      range.insertNode(span); range.setStart(span.firstChild, 1); range.collapse(true);
      sel.removeAllRanges(); sel.addRange(range);
    } else {
      document.execCommand('fontSize', false, '7');
      editorEl().querySelectorAll('font[size="7"]').forEach((f) => {
        const sp = document.createElement('span');
        sp.style.fontSize = pt + 'pt'; sp.innerHTML = f.innerHTML;
        f.parentNode.replaceChild(sp, f);
      });
    }
    saveSelection(); pushSnapshot(true); syncFromDom(file);
  }

  function adjustFontSize(delta, file) {
    restoreSelection();
    const sel = window.getSelection();
    let cur = 14;
    if (sel && sel.anchorNode) {
      const el = sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement;
      if (el) { const px = parseFloat(window.getComputedStyle(el).fontSize); if (px) cur = Math.round(px * 0.75); }
    }
    const next = Math.max(8, Math.min(72, cur + delta));
    applyFontSizePt(next, file);
  }

  function getCurrentBlock() {
    const sel = window.getSelection();
    const ed = editorEl();
    let node = sel && sel.anchorNode;
    while (node && node !== ed) {
      if (node.nodeType === 1 && ['P', 'DIV', 'H1', 'H2', 'H3', 'LI', 'BLOCKQUOTE'].includes(node.tagName)) return node;
      node = node.parentNode;
    }
    return null;
  }

  function insertHtmlAtCursor(html, file) {
    restoreSelection();
    const ed = editorEl();
    if (!ed) return;
    try { document.execCommand('insertHTML', false, html); }
    catch (_) { ed.insertAdjacentHTML('beforeend', html); }
    saveSelection(); pushSnapshot(true); syncFromDom(file);
  }

  function countStats(file) {
    const wd = file.wordData || S().defaultWordData();
    const txt = S().stripTags(wd.html);
    const words = txt ? txt.split(/\s+/).filter(Boolean).length : 0;
    const chars = txt.length;
    const tmp = document.createElement('div'); tmp.innerHTML = wd.html || '';
    const paragraphs = Math.max(1, tmp.querySelectorAll('p,h1,h2,h3,li,blockquote').length);
    const tables = tmp.querySelectorAll('table').length;
    const images = tmp.querySelectorAll('img').length;
    const pages = Math.max(1, Math.max(tmp.querySelectorAll('.page-break').length + 1, Math.ceil(words / 380)));
    const readMin = Math.max(1, Math.ceil(words / 200));
    return { words, chars, paragraphs, tables, images, pages, readMin };
  }

  function updateWordStats(file) {
    const el = document.getElementById('status-stats-left');
    if (!el) return;
    const st = countStats(file);
    el.innerHTML = `<span>Trang 1/${st.pages}</span><span>•</span><span>${st.words} từ</span><span>•</span><span>~${st.readMin} phút đọc</span>`;
  }

  function refreshOutline() {
    const box = document.getElementById('word-outline-list');
    const ed = editorEl();
    if (!box || !ed) return;
    const headings = Array.from(ed.querySelectorAll('h1, h2, h3'));
    if (!headings.length) {
      box.innerHTML = '<div style="padding:12px;color:var(--text-muted);font-size:12px;">Áp dụng kiểu <b>Tiêu đề 1 / 2 / 3</b> để tạo mục lục tự động.</div>';
      return;
    }
    box.innerHTML = headings.map((h, i) => `
      <button class="outline-item ${h.tagName.toLowerCase()}" data-jump-h="${i}">${S().escHtml(h.textContent.trim() || '(Trống)')}</button>
    `).join('');
    box.querySelectorAll('[data-jump-h]').forEach((btn) => {
      btn.onclick = () => { const h = headings[Number(btn.dataset.jumpH)]; if (h) h.scrollIntoView({ behavior: 'smooth', block: 'center' }); };
    });
  }

  /* ==================== NEW v3.0 WORD MODALS & FEATURES ==================== */
  function insertAutoToc(file) {
    const ed = editorEl();
    if (!ed) return;
    const headings = Array.from(ed.querySelectorAll('h1, h2, h3'));
    if (!headings.length) {
      A().toast('Tài liệu chưa có Tiêu đề (Heading 1/2/3). Hãy tạo tiêu đề trước!');
      return;
    }
    const items = headings.map((h, idx) => {
      const lvl = h.tagName === 'H1' ? 0 : h.tagName === 'H2' ? 18 : 34;
      const weight = h.tagName === 'H1' ? 'font-weight:700;' : '';
      return `<div style="padding-left:${lvl}px;${weight}display:flex;justify-content:space-between;margin:4px 0;"><span>${S().escHtml(h.textContent.trim())}</span><span style="color:#64748B;">${idx + 1}</span></div>`;
    }).join('');
    const tocHtml = `<div class="toc-block"><h3>MỤC LỤC TỰ ĐỘNG</h3>${items}</div><p><br></p>`;
    ed.insertAdjacentHTML('afterbegin', tocHtml);
    pushSnapshot(true); syncFromDom(file);
    A().toast(`Đã chèn Mục lục tự động gồm ${headings.length} đề mục.`);
  }

  function promptInsertEquation(file) {
    A().showModal({
      title: 'Chèn Công thức Toán học & Khoa học',
      wide: true,
      body: `
        <div class="form-row"><label>Mẫu công thức nhanh (chạm để điền)</label>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:7px;">
            ${EQUATIONS.map((eq, i) => `<button type="button" class="btn btn-sm" data-eq-i="${i}" style="justify-content:flex-start;height:auto;padding:7px 10px;text-align:left;"><span><b>${eq.label}:</b> ${eq.html}</span></button>`).join('')}
          </div>
        </div>
        <div class="form-row"><label>Hoặc tự nhập công thức (hỗ trợ HTML sup/sub)</label><input id="eq-custom" value="a² + b² = c²"></div>
      `,
      confirmText: 'Chèn công thức',
      onOpen: (box) => {
        box.querySelectorAll('[data-eq-i]').forEach((b) => {
          b.onclick = () => { box.querySelector('#eq-custom').value = EQUATIONS[Number(b.dataset.eqI)].html; };
        });
      },
      onConfirm: () => {
        const val = document.getElementById('eq-custom').value.trim();
        if (val) insertHtmlAtCursor(`<p style="text-align:center;"><span class="equation-block">${val}</span></p><p><br></p>`, file);
      }
    });
  }

  function promptWordChart(file) {
    A().showModal({
      title: 'Chèn Biểu đồ SVG vào Word',
      body: `
        <div class="form-row"><label>Loại biểu đồ</label>
          <select id="wch-kind">
            <option value="bar">Biểu đồ cột đứng</option>
            <option value="hbar">Biểu đồ cột ngang</option>
            <option value="line">Biểu đồ đường tăng trưởng</option>
            <option value="pie">Biểu đồ tròn tỷ trọng</option>
          </select>
        </div>
        <div class="form-row"><label>Tiêu đề</label><input id="wch-title" value="Biểu đồ tổng hợp số liệu"></div>
        <div class="form-row"><label>Nhãn các mục (cách nhau bằng dấu phẩy)</label><input id="wch-labels" value="Quý 1, Quý 2, Quý 3, Quý 4"></div>
        <div class="form-row"><label>Số liệu (cách nhau bằng dấu phẩy)</label><input id="wch-vals" value="120, 155, 142, 198"></div>
      `,
      confirmText: 'Chèn biểu đồ',
      onConfirm: () => {
        const chart = {
          kind: document.getElementById('wch-kind').value,
          title: document.getElementById('wch-title').value.trim(),
          labels: document.getElementById('wch-labels').value.split(',').map((s) => s.trim()).filter(Boolean),
          values: document.getElementById('wch-vals').value.split(',').map((s) => Number(s.trim()) || 0),
          colors: ['#185ABD', '#C43E1C', '#0F766E', '#F59E0B', '#6D28D9']
        };
        const uri = T().chartToDataUri(chart, 540, 320);
        insertHtmlAtCursor(`<p style="text-align:center;"><img src="${uri}" style="width:82%;height:auto;"></p><p><br></p>`, file);
      }
    });
  }

  function promptAddComment(file) {
    const sel = window.getSelection();
    const quote = sel && !sel.isCollapsed ? sel.toString().slice(0, 80) : '';
    A().showModal({
      title: 'Thêm nhận xét / bình luận mới',
      body: `
        ${quote ? `<div style="font-size:12px;padding:7px 10px;border-left:3px solid var(--accent);background:var(--bg-chrome);border-radius:4px;">Đoạn trích: "<i>${S().escHtml(quote)}</i>"</div>` : ''}
        <div class="form-row"><label>Nội dung bình luận</label><textarea id="cm-body" rows="3" placeholder="Ví dụ: Cần bổ sung số liệu Quý 4 tại mục này..."></textarea></div>
      `,
      confirmText: 'Thêm bình luận',
      onConfirm: () => {
        const text = (document.getElementById('cm-body').value || '').trim();
        if (!text) return;
        if (!Array.isArray(file.wordData.comments)) file.wordData.comments = [];
        file.wordData.comments.unshift({ id: S().uid('cm'), quote, text, resolved: false, createdAt: Date.now() });
        state.showComments = true;
        file.updatedAt = Date.now(); A().scheduleSave(); A().render();
      }
    });
  }

  function promptInsertFootnote(file) {
    A().showModal({
      title: 'Chèn Chú thích cuối trang (Footnote)',
      body: '<div class="form-row"><label>Nội dung chú thích</label><input id="fn-text" placeholder="Ví dụ: Nguồn số liệu Tổng cục Thống kê 2026"></div>',
      confirmText: 'Chèn',
      onConfirm: () => {
        const text = (document.getElementById('fn-text').value || '').trim();
        if (!text) return;
        const ed = editorEl();
        const existing = ed ? ed.querySelectorAll('.fn-ref').length + 1 : 1;
        insertHtmlAtCursor(`<sup class="fn-ref" style="color:#185ABD;font-weight:700;">[${existing}]</sup>`, file);
        if (ed) {
          let block = ed.querySelector('.footnote-block');
          if (!block) {
            ed.insertAdjacentHTML('beforeend', `<div class="footnote-block"><strong>Chú thích:</strong></div>`);
            block = ed.querySelector('.footnote-block');
          }
          block.insertAdjacentHTML('beforeend', `<div>[${existing}] ${S().escHtml(text)}</div>`);
          pushSnapshot(true); syncFromDom(file);
        }
      }
    });
  }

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
    } else if (action === 'headerShade') {
      const firstRow = table.rows[0];
      if (firstRow) Array.from(firstRow.children).forEach((c) => { c.style.background = '#185ABD'; c.style.color = '#FFFFFF'; c.style.fontWeight = '700'; });
    } else if (action === 'borderless') {
      const hide = table.dataset.borderless === '1';
      table.dataset.borderless = hide ? '0' : '1';
      table.querySelectorAll('td,th').forEach((c) => { c.style.border = hide ? '1px solid #94A3B8' : '1px dashed #CBD5E1'; });
    } else if (action === 'delTable') {
      table.remove(); state.activeCell = null; state.inTable = false; state.activeTab = 'home'; A().render();
    }
    pushSnapshot(true); syncFromDom(file);
  }

  /* ==================== FLUENT 2 FLOATING RIBBON ==================== */
  function renderRibbon(file) {
    const wd = file.wordData;
    const tabs = [
      { id: 'home', label: 'Trang đầu' },
      { id: 'insert', label: 'Chèn' },
      { id: 'layout', label: 'Bố cục' },
      { id: 'review', label: 'Tham khảo & Xem xét' },
      { id: 'view', label: 'Xem' }
    ];

    let body = '';
    if (state.activeTab === 'home') {
      body = `
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-act="paste">${window.icon('paste', 20)}<span>Dán</span></button>
            <div class="ribbon-group-cols">
              <button class="rbtn-sm" data-w-act="cut">${window.icon('cut', 14)}<span>Cắt</span></button>
              <button class="rbtn-sm" data-w-act="copy">${window.icon('copy', 14)}<span>Chép</span></button>
            </div>
            <button class="rbtn-lg ${state.painterStyle ? 'active' : ''}" data-w-act="painter">${window.icon('brush', 20)}<span>Chổi định<br>dạng</span></button>
          </div>
          <div class="ribbon-group-label">Bảng tạm</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-cols">
            <div class="ribbon-row">
              <select class="rbtn-select" id="w-font-sel" style="width:128px;">${FONTS.map((f) => `<option value="${f}">${f}</option>`).join('')}</select>
              <select class="rbtn-select" id="w-size-sel" style="width:52px;">${SIZES.map((s) => `<option value="${s}" ${s === 14 ? 'selected' : ''}>${s}</option>`).join('')}</select>
              <button class="rbtn-sm" data-w-act="sizeUp"><b>A▲</b></button>
              <button class="rbtn-sm" data-w-act="sizeDown">A▼</button>
              <button class="rbtn-sm" data-w-act="case" title="Đổi HOA / thường">Aa</button>
              <button class="rbtn-sm" data-w-act="clearFmt" title="Xóa định dạng">${window.icon('clearFmt', 15)}</button>
            </div>
            <div class="ribbon-row">
              <button class="rbtn-sm" data-w-cmd="bold"><b>B</b></button>
              <button class="rbtn-sm" data-w-cmd="italic"><i>I</i></button>
              <button class="rbtn-sm" data-w-cmd="underline"><u>U</u></button>
              <button class="rbtn-sm" data-w-cmd="strikeThrough"><s>S</s></button>
              <button class="rbtn-sm" data-w-cmd="subscript">x<sub>2</sub></button>
              <button class="rbtn-sm" data-w-cmd="superscript">x<sup>2</sup></button>
              <button class="rcolor-btn" id="w-btn-forecolor" title="Màu chữ"><b style="font-size:13px;">A</b><span class="rcolor-bar" style="background:${state.textColor}"></span></button>
              <button class="rcolor-btn" id="w-btn-hilite" title="Tô sáng"><span style="font-size:11px;font-weight:700;background:${state.highlightColor};color:#111;padding:0 2px;">ab</span><span class="rcolor-bar" style="background:${state.highlightColor}"></span></button>
            </div>
          </div>
          <div class="ribbon-group-label">Phông chữ</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-cols">
            <div class="ribbon-row">
              <button class="rbtn-sm" data-w-cmd="insertUnorderedList">${window.icon('bullets', 15)}</button>
              <button class="rbtn-sm" data-w-cmd="insertOrderedList">${window.icon('numbers', 15)}</button>
              <button class="rbtn-sm" data-w-act="checklist">${window.icon('checkList', 15)}</button>
              <button class="rbtn-sm" data-w-cmd="outdent">${window.icon('outdent', 15)}</button>
              <button class="rbtn-sm" data-w-cmd="indent">${window.icon('indent', 15)}</button>
              <button class="rbtn-sm" data-w-act="firstIndent" title="Thụt đầu dòng 1.27cm">⇥ Đầu dòng</button>
              <select class="rbtn-select" id="w-spacing-sel" title="Giãn dòng" style="width:52px;"><option value="1.0">1.0</option><option value="1.15">1.15</option><option value="1.5" selected>1.5</option><option value="2.0">2.0</option></select>
            </div>
            <div class="ribbon-row">
              <button class="rbtn-sm" data-w-cmd="justifyLeft">${window.icon('alignL', 15)}</button>
              <button class="rbtn-sm" data-w-cmd="justifyCenter">${window.icon('alignC', 15)}</button>
              <button class="rbtn-sm" data-w-cmd="justifyRight">${window.icon('alignR', 15)}</button>
              <button class="rbtn-sm" data-w-cmd="justifyFull">${window.icon('alignJ', 15)}</button>
              <button class="rbtn-sm" data-w-act="dropCap" title="Chữ lớn đầu đoạn"><b>A</b> DropCap</button>
              <button class="rbtn-sm" data-w-style="callout">${window.icon('textBox', 14)} Hộp</button>
            </div>
          </div>
          <div class="ribbon-group-label">Đoạn văn</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content styles-gallery">
            <button class="style-tile" data-w-style="normal"><span class="st-preview" style="font-size:12px;">AaBb</span><span class="st-name">Bình thường</span></button>
            <button class="style-tile" data-w-style="h1"><span class="st-preview" style="font-size:14px;font-weight:700;color:#185ABD;">AaBb</span><span class="st-name">Tiêu đề 1</span></button>
            <button class="style-tile" data-w-style="h2"><span class="st-preview" style="font-size:13px;font-weight:700;color:#2B7CD3;">AaBb</span><span class="st-name">Tiêu đề 2</span></button>
            <button class="style-tile" data-w-style="h3"><span class="st-preview" style="font-size:12px;font-weight:700;">AaBb</span><span class="st-name">Tiêu đề 3</span></button>
            <button class="style-tile" data-w-style="quote"><span class="st-preview" style="font-size:11.5px;font-style:italic;color:#64748B;">"AaBb"</span><span class="st-name">Trích dẫn</span></button>
          </div>
          <div class="ribbon-group-label">Kiểu (Styles)</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg ${state.showFind ? 'active' : ''}" data-w-act="toggleFind">${window.icon('replace', 20)}<span>Tìm &amp;<br>Thay thế</span></button>
          </div>
          <div class="ribbon-group-label">Tìm kiếm</div>
        </div>`;
    } else if (state.activeTab === 'insert') {
      body = `
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-act="coverPage">${window.icon('cover', 20)}<span>Trang bìa</span></button>
            <button class="rbtn-lg" data-w-act="pageBreak">${window.icon('pageBreak', 20)}<span>Ngắt trang</span></button>
          </div>
          <div class="ribbon-group-label">Trang</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-act="insertTable">${window.icon('table', 20)}<span>Bảng biểu</span></button>
            <button class="rbtn-lg" data-w-act="insertImage">${window.icon('image', 20)}<span>Hình ảnh</span></button>
            <button class="rbtn-lg" data-w-act="insertChart">${window.icon('chart', 20)}<span>Biểu đồ<br>SVG</span></button>
          </div>
          <div class="ribbon-group-label">Bảng &amp; Minh họa</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-act="drawPad" style="color:var(--accent);">${window.icon('pen', 20)}<span>Vẽ / Ký tay<br>S-Pen</span></button>
            <button class="rbtn-lg" data-w-act="insertQr">${window.icon('qr', 20)}<span>Mã QR<br>Offline</span></button>
            <button class="rbtn-lg" data-w-act="insertEquation">${window.icon('equation', 20)}<span>Công thức<br>Toán học</span></button>
          </div>
          <div class="ribbon-group-label">Công cụ Tablet</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-act="insertSig">${window.icon('signature', 19)}<span>Khối chữ ký</span></button>
            <button class="rbtn-lg" data-w-act="insertDate">${window.icon('calendar', 19)}<span>Ngày giờ</span></button>
            <button class="rbtn-lg" data-w-act="insertLink">${window.icon('link', 19)}<span>Liên kết</span></button>
            <button class="rbtn-lg" data-w-act="insertSymbol">${window.icon('symbol', 19)}<span>Ký hiệu</span></button>
            <button class="rbtn-lg" data-w-act="editHF">${window.icon('header', 19)}<span>Đầu/Chân</span></button>
          </div>
          <div class="ribbon-group-label">Tiện ích</div>
        </div>`;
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
            <button class="rbtn-lg ${wd.margins === 'vn' ? 'active' : ''}" data-w-margin="vn">${window.icon('margins', 19)}<span>Hành chính<br>NĐ 30</span></button>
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
          <div class="ribbon-group-cols">
            <div class="ribbon-row">
              <span style="font-size:11px;">Viền trang:</span>
              <select class="rbtn-select" id="w-border-sel">
                <option value="none" ${(wd.pageBorder || 'none') === 'none' ? 'selected' : ''}>Không viền</option>
                <option value="single" ${wd.pageBorder === 'single' ? 'selected' : ''}>Viền đơn xanh</option>
                <option value="double" ${wd.pageBorder === 'double' ? 'selected' : ''}>Viền kép tiểu luận</option>
                <option value="art" ${wd.pageBorder === 'art' ? 'selected' : ''}>Khung vàng trang trọng</option>
              </select>
            </div>
            <div class="ribbon-row">
              <button class="rbtn-sm" data-w-act="watermark">${window.icon('watermark', 14)} Watermark</button>
              <button class="rbtn-sm" id="w-btn-pagecolor">${window.icon('theme', 14)} Màu giấy</button>
            </div>
          </div>
          <div class="ribbon-group-label">Nền &amp; Khung trang</div>
        </div>`;
    } else if (state.activeTab === 'review') {
      const cCnt = (wd.comments || []).filter((c) => !c.resolved).length;
      body = `
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-act="autoToc">${window.icon('toc', 20)}<span>Tạo Mục lục<br>tự động</span></button>
            <button class="rbtn-lg" data-w-act="footnote">${window.icon('header', 19)}<span>Chú thích<br>cuối trang</span></button>
          </div>
          <div class="ribbon-group-label">Tham khảo</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-act="addComment">${window.icon('comment', 20)}<span>Thêm<br>bình luận</span></button>
            <button class="rbtn-lg ${state.showComments ? 'active' : ''}" data-w-act="toggleComments">${window.icon('comment', 20)}<span>Bình luận<br>(${cCnt})</span></button>
          </div>
          <div class="ribbon-group-label">Nhận xét</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg ${state.showTts ? 'active' : ''}" data-w-act="toggleTts">${window.icon('speaker', 20)}<span>Đọc thành<br>tiếng</span></button>
            <button class="rbtn-lg" data-w-act="wordStats">${window.icon('info', 20)}<span>Thống kê<br>chi tiết</span></button>
            <button class="rbtn-lg" data-w-act="trimSpaces">${window.icon('clearFmt', 20)}<span>Dọn khoảng<br>trắng thừa</span></button>
          </div>
          <div class="ribbon-group-label">Kiểm tra &amp; Giọng đọc</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-act="versions">${window.icon('history', 20)}<span>Lịch sử<br>phiên bản</span></button>
          </div>
          <div class="ribbon-group-label">An toàn</div>
        </div>`;
    } else if (state.activeTab === 'view') {
      body = `
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg ${state.showRuler ? 'active' : ''}" data-w-act="toggleRuler">${window.icon('ruler', 20)}<span>Thước kẻ<br>ngang</span></button>
            <button class="rbtn-lg ${state.showOutline ? 'active' : ''}" data-w-act="toggleOutline">${window.icon('outline', 20)}<span>Mục lục<br>điều hướng</span></button>
            <button class="rbtn-lg ${state.darkPaper ? 'active' : ''}" data-w-act="toggleDarkPaper">${window.icon('moon', 20)}<span>Giấy tối<br>ban đêm</span></button>
            <button class="rbtn-lg" data-w-act="focusMode">${window.icon('focus', 20)}<span>Chế độ<br>Tập trung</span></button>
          </div>
          <div class="ribbon-group-label">Hiển thị</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg ${state.viewMode === 'page' ? 'active' : ''}" data-w-view="page">${window.icon('pageMode', 20)}<span>Trang in</span></button>
            <button class="rbtn-lg ${state.viewMode === 'web' ? 'active' : ''}" data-w-view="web">${window.icon('webMode', 20)}<span>Web rộng</span></button>
            <button class="rbtn-lg ${state.viewMode === 'read' ? 'active' : ''}" data-w-view="read">${window.icon('readMode', 20)}<span>Đọc sách</span></button>
          </div>
          <div class="ribbon-group-label">Chế độ xem</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-act="exportDoc">${window.icon('export', 20)}<span>Xuất Word<br>(.doc)</span></button>
            <button class="rbtn-lg" data-w-act="exportPdf">${window.icon('pdf', 20)}<span>Xuất PDF<br>/ In</span></button>
          </div>
          <div class="ribbon-group-label">Xuất tệp</div>
        </div>`;
    } else if (state.activeTab === 'table') {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-sm" data-t-act="addRowAbove">+ Dòng trên</button>
          <button class="rbtn-sm" data-t-act="addRowBelow">+ Dòng dưới</button>
          <button class="rbtn-sm" data-t-act="delRow" style="color:var(--danger);">− Xóa dòng</button>
        </div><div class="ribbon-group-label">Hàng</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-sm" data-t-act="addColLeft">+ Cột trái</button>
          <button class="rbtn-sm" data-t-act="addColRight">+ Cột phải</button>
          <button class="rbtn-sm" data-t-act="delCol" style="color:var(--danger);">− Xóa cột</button>
        </div><div class="ribbon-group-label">Cột</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-sm" data-t-act="headerShade">Tô tiêu đề</button>
          <button class="rbtn-sm" id="w-btn-cellcolor">Màu nền ô</button>
          <button class="rbtn-sm" data-t-act="borderless">Viền mờ</button>
          <button class="rbtn-sm" data-t-act="delTable" style="color:var(--danger);">Xóa bảng</button>
        </div><div class="ribbon-group-label">Thiết kế bảng</div></div>`;
    }

    return `
      <div class="ribbon-shell">
        <div class="ribbon-tabs-bar">
          <button class="ribbon-file-btn" id="ribbon-open-file">Tệp</button>
          ${tabs.map((t) => `<button class="ribbon-tab ${state.activeTab === t.id ? 'active' : ''}" data-w-tab="${t.id}">${t.label}</button>`).join('')}
          <button class="ribbon-tab contextual ${state.activeTab === 'table' ? 'active' : ''}" id="word-tab-table" data-w-tab="table" style="display:${state.inTable ? 'inline-flex' : 'none'}">Thiết kế Bảng</button>
          <div class="ribbon-tab-spacer"></div>
          <button class="ribbon-collapse-btn" id="w-ribbon-toggle" title="Thu gọn / Mở rộng Ribbon">${window.icon(state.ribbonCollapsed ? 'chevronDown' : 'chevronUp', 16)}</button>
        </div>
        <div class="ribbon-body ${state.ribbonCollapsed ? 'collapsed' : ''}" id="word-ribbon-body">${body}</div>
      </div>`;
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
    return `<div class="word-ruler-bar"><div class="word-ruler-track" style="width:${width}px;transform:scaleX(${state.zoom / 100});transform-origin:center;"><div class="ruler-margin-shade" style="left:0;width:${m.left}px;"></div><div class="ruler-margin-shade" style="right:0;width:${m.right}px;"></div>${ticks}</div></div>`;
  }

  function renderCommentsPane(file) {
    if (!state.showComments) return '';
    const list = file.wordData.comments || [];
    return `
      <aside class="word-comments-pane">
        <div class="pane-header">
          <span>Bình luận (${list.length})</span>
          <div style="display:flex;gap:4px;">
            <button class="icon-act" style="width:24px;height:24px;" data-w-act="addComment" title="Thêm">${window.icon('plus', 14)}</button>
            <button class="icon-act" style="width:24px;height:24px;" id="w-close-comments">${window.icon('close', 13)}</button>
          </div>
        </div>
        <div class="word-comments-list">
          ${list.length ? list.map((c) => `
            <div class="comment-card ${c.resolved ? 'resolved' : ''}">
              <div class="comment-meta"><span>${S().formatDate(c.createdAt)}</span><span>${c.resolved ? '✓ Đã xong' : 'Đang mở'}</span></div>
              ${c.quote ? `<div class="comment-quote">"${S().escHtml(c.quote)}"</div>` : ''}
              <div style="line-height:1.45;margin-bottom:6px;">${S().escHtml(c.text)}</div>
              <div style="display:flex;gap:6px;">
                <button class="btn btn-sm" style="height:23px;font-size:11px;" data-cm-resolve="${c.id}">${c.resolved ? 'Mở lại' : 'Đánh dấu xong'}</button>
                <button class="btn btn-sm btn-danger" style="height:23px;font-size:11px;" data-cm-del="${c.id}">Xóa</button>
              </div>
            </div>
          `).join('') : '<div style="padding:14px;color:var(--text-muted);font-size:12px;">Chưa có bình luận nào. Bấm dấu + để thêm nhận xét lề phải.</div>'}
        </div>
      </aside>`;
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
    const borderCls = wd.pageBorder && wd.pageBorder !== 'none' ? `border-${wd.pageBorder}` : '';

    container.innerHTML = `
      ${renderRibbon(file)}
      <div class="word-shell">
        ${state.showOutline ? `
          <aside class="word-nav-pane">
            <div class="pane-header"><span>Mục lục tài liệu</span><button class="icon-act" style="width:22px;height:22px;" id="w-close-outline">${window.icon('close', 13)}</button></div>
            <div class="word-outline-list" id="word-outline-list"></div>
          </aside>` : ''}
        <div class="word-editor-col">
          ${renderRuler(wd)}
          ${state.showFind ? `
            <div class="word-find-bar">
              <input type="text" id="w-find-inp" placeholder="Tìm văn bản...">
              <input type="text" id="w-replace-inp" placeholder="Thay thế bằng...">
              <button class="btn btn-sm btn-primary" id="w-find-next">Tìm tiếp</button>
              <button class="btn btn-sm" id="w-replace-all">Thay thế tất cả</button>
              <button class="icon-act" id="w-find-close">${window.icon('close', 15)}</button>
            </div>` : ''}
          ${state.showTts ? `
            <div class="word-tts-bar">
              ${window.icon('speaker', 16)}<strong>Đọc văn bản thành tiếng:</strong>
              <button class="btn btn-sm btn-primary" id="w-tts-play">▶ Đọc toàn bài</button>
              <button class="btn btn-sm" id="w-tts-stop">■ Dừng</button>
              <select class="rbtn-select" id="w-tts-rate" style="width:74px;">
                <option value="0.8" ${state.ttsRate === 0.8 ? 'selected' : ''}>0.8x</option>
                <option value="1" ${state.ttsRate === 1 ? 'selected' : ''}>1.0x</option>
                <option value="1.25" ${state.ttsRate === 1.25 ? 'selected' : ''}>1.25x</option>
                <option value="1.5" ${state.ttsRate === 1.5 ? 'selected' : ''}>1.5x</option>
              </select>
              <button class="icon-act" id="w-tts-close" style="margin-left:auto;">${window.icon('close', 14)}</button>
            </div>` : ''}
          <div class="word-scroller" id="word-scroller">
            <div class="word-paper-zoom" style="transform:scale(${scale});">
              <div class="word-paper ${borderCls} ${state.darkPaper ? 'dark-paper' : ''} ${state.viewMode === 'web' ? 'web-mode' : state.viewMode === 'read' ? 'read-mode' : ''}"
                   id="word-paper"
                   style="width:${pW}px; min-height:${pH}px; padding:${m.top}px ${m.right}px ${m.bottom}px ${m.left}px; background:${wd.pageColor || '#FFFFFF'};">
                ${wd.watermark ? `<div class="word-watermark"><span>${S().escHtml(wd.watermark)}</span></div>` : ''}
                <div class="word-hf" id="word-header" contenteditable="true" data-placeholder="Tiêu đề đầu trang (Header)...">${S().escHtml(wd.header || '')}</div>
                <div class="word-content" id="word-editable" contenteditable="true" spellcheck="false"
                     style="${wd.columns === 2 ? 'column-count:2;column-gap:32px;column-rule:1px solid #E5E7EB;' : ''}">${wd.html || '<p><br></p>'}</div>
                <div class="word-hf footer">
                  <div id="word-footer" contenteditable="true" data-placeholder="Chân trang (Footer)..." style="flex:1;outline:none;">${S().escHtml(wd.footer || '')}</div>
                  <span style="font-size:10.5px;color:#9CA3AF;margin-left:12px;">Trang 1</span>
                </div>
              </div>
            </div>
          </div>
        </div>
        ${renderCommentsPane(file)}
      </div>`;

    bindEvents(container, file);
    updateWordStats(file);
    if (state.showOutline) refreshOutline();
  }

  function showImgToolbar(img, file) {
    removeImgToolbar();
    state.selectedImg = img;
    img.classList.add('img-selected');
    const bar = document.createElement('div');
    bar.className = 'word-img-toolbar'; bar.id = 'word-img-toolbar';
    bar.innerHTML = `<span style="font-size:11px;opacity:.75;margin-right:4px;">Ảnh:</span>
      <button data-iw="25%">25%</button><button data-iw="50%">50%</button><button data-iw="75%">75%</button><button data-iw="100%">100%</button>
      <span style="opacity:.4">|</span><button data-ia="left">Trái</button><button data-ia="center">Giữa</button><button data-ia="right">Phải</button>
      <span style="opacity:.4">|</span><button data-id="del" style="color:#FCA5A5;">Xóa</button>`;
    document.body.appendChild(bar);
    bar.querySelectorAll('[data-iw]').forEach((b) => { b.onclick = () => { img.style.width = b.dataset.iw; img.style.height = 'auto'; pushSnapshot(true); syncFromDom(file); }; });
    bar.querySelectorAll('[data-ia]').forEach((b) => {
      b.onclick = () => {
        img.style.display = 'block';
        if (b.dataset.ia === 'left') { img.style.marginLeft = '0'; img.style.marginRight = 'auto'; }
        else if (b.dataset.ia === 'center') { img.style.marginLeft = 'auto'; img.style.marginRight = 'auto'; }
        else { img.style.marginLeft = 'auto'; img.style.marginRight = '0'; }
        pushSnapshot(true); syncFromDom(file);
      };
    });
    bar.querySelector('[data-id="del"]').onclick = () => { img.remove(); removeImgToolbar(); pushSnapshot(true); syncFromDom(file); };
  }

  function removeImgToolbar() {
    const old = document.getElementById('word-img-toolbar');
    if (old) old.remove();
    if (state.selectedImg) { state.selectedImg.classList.remove('img-selected'); state.selectedImg = null; }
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

  function runAction(act, file) {
    switch (act) {
      case 'paste':
        if (navigator.clipboard && navigator.clipboard.readText) navigator.clipboard.readText().then((t) => insertHtmlAtCursor(S().escHtml(t).replace(/\n/g, '<br>'), file)).catch(() => exec('paste', null, file));
        else exec('paste', null, file);
        break;
      case 'cut': exec('cut', null, file); break;
      case 'copy': exec('copy', null, file); break;
      case 'painter': {
        if (state.painterStyle) { state.painterStyle = null; A().render(); break; }
        const sel = window.getSelection();
        if (!sel || !sel.anchorNode) { A().toast('Chọn đoạn chữ mẫu trước.'); break; }
        const el = sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement;
        const cs = window.getComputedStyle(el);
        state.painterStyle = { fontFamily: cs.fontFamily, fontSize: cs.fontSize, fontWeight: cs.fontWeight, fontStyle: cs.fontStyle, color: cs.color, backgroundColor: cs.backgroundColor };
        A().toast('Đã lấy mẫu định dạng — bôi đen đoạn chữ đích để áp dụng.'); A().render();
        break;
      }
      case 'sizeUp': adjustFontSize(2, file); break;
      case 'sizeDown': adjustFontSize(-2, file); break;
      case 'case': {
        restoreSelection();
        const sel = window.getSelection();
        if (!sel || sel.isCollapsed) { A().toast('Hãy bôi đen đoạn chữ trước.'); break; }
        const t = sel.toString();
        const out = t === t.toUpperCase() ? t.toLowerCase() : t.toUpperCase();
        document.execCommand('insertText', false, out);
        saveSelection(); pushSnapshot(true); syncFromDom(file);
        break;
      }
      case 'clearFmt': exec('removeFormat', null, file); break;
      case 'checklist': insertHtmlAtCursor('<ul class="checklist"><li><input type="checkbox"> Đầu việc mới</li></ul><p><br></p>', file); break;
      case 'firstIndent': {
        restoreSelection();
        const blk = getCurrentBlock();
        if (blk) { blk.style.textIndent = blk.style.textIndent ? '' : '36px'; pushSnapshot(true); syncFromDom(file); }
        break;
      }
      case 'dropCap': {
        restoreSelection();
        const blk = getCurrentBlock();
        if (blk) { blk.classList.toggle('drop-cap'); pushSnapshot(true); syncFromDom(file); }
        break;
      }
      case 'toggleFind': state.showFind = !state.showFind; A().render(); break;
      case 'coverPage': insertHtmlAtCursor('<div class="cover-block"><p style="color:#185ABD;font-weight:700;letter-spacing:2px;">TÀI LIỆU CHÍNH THỨC</p><h1 style="font-size:24pt;">TIÊU ĐỀ BÁO CÁO</h1><p>Phụ đề hoặc mô tả ngắn gọn</p><p style="margin-top:24px;color:#6B7280;">' + new Date().toLocaleDateString('vi-VN') + '</p></div><div class="page-break">NGẮT TRANG</div><p><br></p>', file); break;
      case 'pageBreak': insertHtmlAtCursor('<div class="page-break">NGẮT TRANG</div><p><br></p>', file); break;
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
            insertHtmlAtCursor(html + '</table><p><br></p>', file);
          }
        });
        break;
      case 'insertImage': S().pickImage((uri) => insertHtmlAtCursor(`<p style="text-align:center;"><img src="${uri}" style="width:70%;height:auto;"></p><p><br></p>`, file)); break;
      case 'insertChart': promptWordChart(file); break;
      case 'drawPad': T().openDrawingPad((png) => insertHtmlAtCursor(`<p style="text-align:center;"><img src="${png}" style="width:45%;height:auto;"></p><p><br></p>`, file)); break;
      case 'insertQr': T().openQrModal((uri) => insertHtmlAtCursor(`<p style="text-align:center;"><img src="${uri}" style="width:150px;height:150px;"></p><p><br></p>`, file)); break;
      case 'insertEquation': promptInsertEquation(file); break;
      case 'insertSig': insertHtmlAtCursor('<table style="width:100%;border:none;margin-top:20px;"><tr><td style="border:none;width:50%;"></td><td style="border:none;width:50%;text-align:center;"><p><em>Ngày ' + new Date().getDate() + ' tháng ' + (new Date().getMonth() + 1) + ' năm ' + new Date().getFullYear() + '</em></p><p><strong>NGƯỜI LẬP BIỂU</strong></p><p style="margin-top:42px;"><em>(Ký và ghi rõ họ tên)</em></p></td></tr></table>', file); break;
      case 'insertDate': insertHtmlAtCursor(new Date().toLocaleDateString('vi-VN', { weekday: 'long', day: '2-digit', month: '2-digit', year: 'numeric' }), file); break;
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
      case 'insertSymbol':
        A().showModal({
          title: 'Chèn ký hiệu đặc biệt (Ω)',
          body: `<div class="symbol-grid">${SYMBOLS.map((s) => `<button class="symbol-btn" data-sym="${S().escHtml(s)}">${s}</button>`).join('')}</div>`,
          hideConfirm: true,
          onOpen: (box, close) => { box.querySelectorAll('[data-sym]').forEach((b) => { b.onclick = () => { insertHtmlAtCursor(b.dataset.sym, file); close(); }; }); }
        });
        break;
      case 'editHF':
        A().showModal({
          title: 'Chỉnh sửa Đầu & Chân trang',
          body: `<div class="form-row"><label>Đầu trang (Header)</label><input id="hf-head" value="${S().escHtml(file.wordData.header || '')}"></div><div class="form-row"><label>Chân trang (Footer)</label><input id="hf-foot" value="${S().escHtml(file.wordData.footer || '')}"></div>`,
          confirmText: 'Lưu',
          onConfirm: () => { file.wordData.header = document.getElementById('hf-head').value; file.wordData.footer = document.getElementById('hf-foot').value; A().scheduleSave(); A().render(); }
        });
        break;
      case 'watermark':
        A().showModal({
          title: 'Dấu mờ Watermark',
          body: `<div style="display:flex;gap:6px;flex-wrap:wrap;">${['', 'BẢN NHÁP', 'MẬT', 'NỘI BỘ', 'SAO Y BẢN CHÍNH'].map((w) => `<button class="btn btn-sm" data-wm="${w}">${w || 'Không dùng'}</button>`).join('')}</div><div class="form-row"><label>Chữ tùy chỉnh</label><input id="wm-inp" value="${S().escHtml(file.wordData.watermark || '')}"></div>`,
          confirmText: 'Áp dụng',
          onOpen: (box) => { box.querySelectorAll('[data-wm]').forEach((b) => { b.onclick = () => { box.querySelector('#wm-inp').value = b.dataset.wm; }; }); },
          onConfirm: () => { file.wordData.watermark = document.getElementById('wm-inp').value.trim(); A().scheduleSave(); A().render(); }
        });
        break;
      case 'autoToc': insertAutoToc(file); break;
      case 'footnote': promptInsertFootnote(file); break;
      case 'addComment': promptAddComment(file); break;
      case 'toggleComments': state.showComments = !state.showComments; A().render(); break;
      case 'toggleTts': state.showTts = !state.showTts; if (!state.showTts) T().stopSpeak(); A().render(); break;
      case 'versions': A().openVersionHistory(file.id); break;
      case 'toggleRuler': state.showRuler = !state.showRuler; A().render(); break;
      case 'toggleOutline': state.showOutline = !state.showOutline; A().render(); break;
      case 'toggleDarkPaper': state.darkPaper = !state.darkPaper; A().render(); break;
      case 'focusMode': A().toggleFocusMode(); break;
      case 'wordStats': {
        const st = countStats(file);
        A().showModal({
          title: 'Thống kê tài liệu chi tiết',
          body: `<div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;font-size:13.5px;">
            <div class="bs-card" style="margin:0;"><strong>Số từ:</strong> ${st.words}</div>
            <div class="bs-card" style="margin:0;"><strong>Số ký tự:</strong> ${st.chars}</div>
            <div class="bs-card" style="margin:0;"><strong>Ước tính trang:</strong> ${st.pages}</div>
            <div class="bs-card" style="margin:0;"><strong>Thời gian đọc:</strong> ~${st.readMin} phút</div>
            <div class="bs-card" style="margin:0;"><strong>Số bảng biểu:</strong> ${st.tables}</div>
            <div class="bs-card" style="margin:0;"><strong>Số hình ảnh:</strong> ${st.images}</div>
          </div>`,
          hideConfirm: true
        });
        break;
      }
      case 'trimSpaces': {
        const ed = editorEl();
        if (ed) { ed.innerHTML = ed.innerHTML.replace(/(&nbsp;|\s){2,}/g, ' '); pushSnapshot(true); syncFromDom(file); A().toast('Đã dọn sạch khoảng trắng thừa.'); }
        break;
      }
      case 'exportDoc': A().exportDocNative(file.id, 'doc'); break;
      case 'exportPdf': A().printDocById(file.id); break;
    }
  }

  function bindEvents(container, file) {
    const fileBtn = container.querySelector('#ribbon-open-file');
    if (fileBtn) fileBtn.onclick = () => A().openBackstage();

    container.querySelectorAll('#word-ribbon-body button').forEach((b) => { b.onpointerdown = (e) => e.preventDefault(); });
    container.querySelectorAll('[data-w-tab]').forEach((t) => { t.onclick = () => { state.activeTab = t.dataset.wTab; state.ribbonCollapsed = false; A().render(); }; });
    const toggle = container.querySelector('#w-ribbon-toggle');
    if (toggle) toggle.onclick = () => { state.ribbonCollapsed = !state.ribbonCollapsed; A().render(); };

    container.querySelectorAll('[data-w-cmd]').forEach((b) => { b.onclick = () => exec(b.dataset.wCmd, null, file); });
    container.querySelectorAll('[data-w-act]').forEach((b) => { b.onclick = () => runAction(b.dataset.wAct, file); });
    container.querySelectorAll('[data-w-style]').forEach((b) => {
      b.onclick = () => {
        const k = b.dataset.wStyle;
        if (k === 'normal') exec('formatBlock', 'P', file);
        else if (k === 'h1') exec('formatBlock', 'H1', file);
        else if (k === 'h2') exec('formatBlock', 'H2', file);
        else if (k === 'h3') exec('formatBlock', 'H3', file);
        else if (k === 'quote') exec('formatBlock', 'BLOCKQUOTE', file);
        else if (k === 'callout') insertHtmlAtCursor('<div class="callout-box"><strong>Ghi chú nổi bật:</strong> Nhập nội dung tại đây...</div><p><br></p>', file);
      };
    });
    container.querySelectorAll('[data-t-act]').forEach((b) => { b.onclick = () => tableAction(b.dataset.tAct, file); });

    const fontSel = container.querySelector('#w-font-sel');
    if (fontSel) fontSel.onchange = () => exec('fontName', fontSel.value, file);
    const sizeSel = container.querySelector('#w-size-sel');
    if (sizeSel) sizeSel.onchange = () => applyFontSizePt(Number(sizeSel.value), file);
    const spSel = container.querySelector('#w-spacing-sel');
    if (spSel) spSel.onchange = () => {
      restoreSelection();
      const blk = getCurrentBlock();
      if (blk) blk.style.lineHeight = spSel.value; else if (editorEl()) editorEl().style.lineHeight = spSel.value;
      pushSnapshot(true); syncFromDom(file);
    };

    const foreBtn = container.querySelector('#w-btn-forecolor');
    if (foreBtn) foreBtn.onclick = () => showColorPopover(foreBtn, (c) => { state.textColor = c === 'transparent' ? '#000000' : c; exec('foreColor', state.textColor, file); foreBtn.querySelector('.rcolor-bar').style.background = state.textColor; }, 'Màu chữ');
    const hilBtn = container.querySelector('#w-btn-hilite');
    if (hilBtn) hilBtn.onclick = () => showColorPopover(hilBtn, (c) => { state.highlightColor = c; exec('hiliteColor', c, file); hilBtn.querySelector('.rcolor-bar').style.background = c === 'transparent' ? '#FFFFFF' : c; }, 'Tô sáng chữ');
    const cellBtn = container.querySelector('#w-btn-cellcolor');
    if (cellBtn) cellBtn.onclick = () => showColorPopover(cellBtn, (c) => { if (state.activeCell) { state.activeCell.style.background = c; pushSnapshot(true); syncFromDom(file); } }, 'Màu nền ô');
    const pageColBtn = container.querySelector('#w-btn-pagecolor');
    if (pageColBtn) pageColBtn.onclick = () => showColorPopover(pageColBtn, (c) => { file.wordData.pageColor = c === 'transparent' ? '#FFFFFF' : c; A().scheduleSave(); A().render(); }, 'Màu trang giấy');

    const paperSel = container.querySelector('#w-paper-sel');
    if (paperSel) paperSel.onchange = () => { file.wordData.paperSize = paperSel.value; A().scheduleSave(); A().render(); };
    const borderSel = container.querySelector('#w-border-sel');
    if (borderSel) borderSel.onchange = () => { file.wordData.pageBorder = borderSel.value; A().scheduleSave(); A().render(); };
    container.querySelectorAll('[data-w-orient]').forEach((b) => { b.onclick = () => { file.wordData.orientation = b.dataset.wOrient; A().scheduleSave(); A().render(); }; });
    container.querySelectorAll('[data-w-margin]').forEach((b) => { b.onclick = () => { file.wordData.margins = b.dataset.wMargin; A().scheduleSave(); A().render(); }; });
    container.querySelectorAll('[data-w-cols]').forEach((b) => { b.onclick = () => { file.wordData.columns = Number(b.dataset.wCols); A().scheduleSave(); A().render(); }; });
    container.querySelectorAll('[data-w-view]').forEach((b) => { b.onclick = () => { state.viewMode = b.dataset.wView; A().render(); }; });

    const closeOut = container.querySelector('#w-close-outline');
    if (closeOut) closeOut.onclick = () => { state.showOutline = false; A().render(); };
    const closeCm = container.querySelector('#w-close-comments');
    if (closeCm) closeCm.onclick = () => { state.showComments = false; A().render(); };

    container.querySelectorAll('[data-cm-resolve]').forEach((b) => {
      b.onclick = () => {
        const cm = (file.wordData.comments || []).find((x) => x.id === b.dataset.cmResolve);
        if (cm) { cm.resolved = !cm.resolved; A().scheduleSave(); A().render(); }
      };
    });
    container.querySelectorAll('[data-cm-del]').forEach((b) => {
      b.onclick = () => {
        file.wordData.comments = (file.wordData.comments || []).filter((x) => x.id !== b.dataset.cmDel);
        A().scheduleSave(); A().render();
      };
    });

    // TTS bar
    const ttsPlay = container.querySelector('#w-tts-play');
    if (ttsPlay) ttsPlay.onclick = () => { T().speak(S().stripTags(file.wordData.html), state.ttsRate); A().toast('Đang đọc văn bản...'); };
    const ttsStop = container.querySelector('#w-tts-stop');
    if (ttsStop) ttsStop.onclick = () => { T().stopSpeak(); A().toast('Đã dừng đọc.'); };
    const ttsRate = container.querySelector('#w-tts-rate');
    if (ttsRate) ttsRate.onchange = () => { state.ttsRate = Number(ttsRate.value) || 1.0; };
    const ttsClose = container.querySelector('#w-tts-close');
    if (ttsClose) ttsClose.onclick = () => { T().stopSpeak(); state.showTts = false; A().render(); };

    // Find & Replace
    const findClose = container.querySelector('#w-find-close');
    if (findClose) findClose.onclick = () => { state.showFind = false; A().render(); };
    const findNext = container.querySelector('#w-find-next');
    if (findNext) findNext.onclick = () => {
      const q = document.getElementById('w-find-inp').value;
      if (q && window.find && !window.find(q, false, false, true, false, false, false)) A().toast('Không tìm thấy thêm "' + q + '"');
    };
    const repAll = container.querySelector('#w-replace-all');
    if (repAll) repAll.onclick = () => {
      const q = document.getElementById('w-find-inp').value;
      const rep = document.getElementById('w-replace-inp').value;
      const ed = editorEl();
      if (!q || !ed) return;
      let count = 0;
      const walker = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
      const nodes = []; let n;
      while ((n = walker.nextNode())) nodes.push(n);
      nodes.forEach((tn) => { if (tn.nodeValue.includes(q)) { const parts = tn.nodeValue.split(q); count += parts.length - 1; tn.nodeValue = parts.join(rep); } });
      pushSnapshot(true); syncFromDom(file); A().toast(`Đã thay thế ${count} kết quả.`);
    };

    const hdr = container.querySelector('#word-header');
    if (hdr) hdr.oninput = () => { file.wordData.header = hdr.textContent; A().scheduleSave(); };
    const ftr = container.querySelector('#word-footer');
    if (ftr) ftr.oninput = () => { file.wordData.footer = ftr.textContent; A().scheduleSave(); };

    const ed = editorEl();
    if (ed) {
      ed.oninput = () => { pushSnapshot(false); syncFromDom(file); };
      ed.onkeyup = saveSelection;
      ed.onpointerup = (e) => {
        saveSelection();
        if (state.painterStyle) {
          const sel = window.getSelection();
          if (sel && !sel.isCollapsed) {
            const span = document.createElement('span'); Object.assign(span.style, state.painterStyle);
            try { const r = sel.getRangeAt(0); span.appendChild(r.extractContents()); r.insertNode(span); state.painterStyle = null; pushSnapshot(true); syncFromDom(file); A().render(); } catch (_) { state.painterStyle = null; }
          }
        }
        if (e.target && e.target.tagName === 'IMG') showImgToolbar(e.target, file); else removeImgToolbar();
      };
      ed.onclick = (e) => {
        if (e.target && e.target.tagName === 'IMG') showImgToolbar(e.target, file);
        else if (e.target && e.target.tagName === 'INPUT' && e.target.type === 'checkbox') setTimeout(() => { pushSnapshot(true); syncFromDom(file); }, 20);
      };
    }
  }

  function buildPrintStage(file) {
    const wd = file.wordData || S().defaultWordData();
    const m = MARGINS_PX[wd.margins] || MARGINS_PX.normal;
    return {
      landscape: wd.orientation === 'landscape',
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
    render, state, undo, redo,
    setZoom: (z) => { state.zoom = Math.max(50, Math.min(200, z)); A().render(); },
    buildPrintStage, handleShortcut, runAction,
    commands: [
      { label: 'Tạo Mục lục tự động (Auto TOC)', group: 'Word', act: (f) => runAction('autoToc', f) },
      { label: 'Vẽ tay / Ký tên bằng S-Pen', group: 'Word', act: (f) => runAction('drawPad', f) },
      { label: 'Tạo & chèn Mã QR Offline', group: 'Word', act: (f) => runAction('insertQr', f) },
      { label: 'Chèn Biểu đồ SVG vào Word', group: 'Word', act: (f) => runAction('insertChart', f) },
      { label: 'Chèn Công thức Toán học', group: 'Word', act: (f) => runAction('insertEquation', f) },
      { label: 'Thêm Bình luận / Nhận xét', group: 'Word', act: (f) => runAction('addComment', f) },
      { label: 'Đọc văn bản thành tiếng (TTS)', group: 'Word', act: (f) => runAction('toggleTts', f) },
      { label: 'Chèn Bảng biểu mới', group: 'Word', act: (f) => runAction('insertTable', f) },
      { label: 'Chèn Hình ảnh từ thư viện', group: 'Word', act: (f) => runAction('insertImage', f) },
      { label: 'Tìm kiếm & Thay thế', group: 'Word', act: (f) => runAction('toggleFind', f) },
      { label: 'Lưu / Khôi phục Lịch sử phiên bản', group: 'Word', act: (f) => runAction('versions', f) },
      { label: 'Bật Chế độ Tập trung (Focus)', group: 'Word', act: () => A().toggleFocusMode() }
    ]
  };
})();
