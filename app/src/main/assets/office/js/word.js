/* ============================================================================
   PC-Grade Docs Engine v4.0 (word.js) — Scoped Dual-Pane Workstation Edition
   - Scoped per-pane DOM & per-file state (supports Split View 2 Docs or Docs+Slides)
   - Floating Mini Toolbar on mouse/stylus text selection with inline "✨ AI" menu
   - Gemini AI tasks: Summarize, Rewrite, Grammar, Translate EN<->VI, Text->LaTeX
     with Preview (Replace / Insert Below / Cancel), Abort/Cancel & 429 Retry
   - Offline LaTeX Math Blocks & Inline formulas (double-click to edit)
   - Focus / Typewriter Mode (paragraph dimming + vertical center-line lock)
   - Left Document Outline (H1/H2/H3) + Stylus Ink Layer (pen vs touch + PDF export)
   ============================================================================ */
(function () {
  const S = () => window.OfficeStorage;
  const A = () => window.OfficeApp;
  const T = () => window.OfficeTools;
  const Lx = () => window.OfficeLatex;
  const Ink = () => window.OfficeInk;
  const G = () => window.GeminiService;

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

  const fileStates = new Map();
  let selectedImg = null;

  function getDocState(file) {
    if (!fileStates.has(file.id)) {
      const html = (file.wordData && file.wordData.html) || '<p><br></p>';
      fileStates.set(file.id, {
        activeTab: 'home',
        ribbonCollapsed: false,
        showRuler: true,
        showOutline: window.innerWidth >= 900,
        showComments: false,
        showFind: false,
        showTts: false,
        ttsRate: 1.0,
        typewriterMode: false,
        darkPaper: false,
        viewMode: 'page',
        zoom: 100,
        savedRange: null,
        activeCell: null,
        inTable: false,
        painterStyle: null,
        undoStack: [html],
        redoStack: [],
        lastHtml: html,
        snapTimer: null,
        textColor: '#DC2626',
        highlightColor: '#FEF08A',
        inkHandle: null
      });
    }
    return fileStates.get(file.id);
  }

  function getEditorEl(mountEl) {
    return mountEl ? mountEl.querySelector('.word-content') : document.querySelector('.word-content');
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
    ed.focus();
    if (st.savedRange) {
      try {
        const sel = window.getSelection();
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
      const cur = ed.innerHTML;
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
    file.wordData.html = ed.innerHTML;
    file.updatedAt = Date.now();
    A().scheduleSave(file);
    updateStatsBar(file);
    if (st.showOutline) refreshOutline(file, mountEl);
    if (st.typewriterMode) applyTypewriterFocus(file, mountEl);
  }

  function undo(file, mountEl) {
    const st = getDocState(file);
    const ed = getEditorEl(mountEl);
    if (!ed || st.undoStack.length <= 1) return;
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
    if (!sel || sel.isCollapsed || !sel.rangeCount) {
      hideFloatingToolbar();
      return;
    }
    const text = sel.toString().trim();
    if (!text) {
      hideFloatingToolbar();
      return;
    }
    const range = sel.getRangeAt(0);
    if (!ed.contains(range.commonAncestorContainer)) {
      hideFloatingToolbar();
      return;
    }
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
      <button type="button" data-fmt-latex="1" title="Chuyển thành LaTeX">∑x²</button>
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

    bar.querySelectorAll('[data-fmt-cmd]').forEach((b) => {
      b.onclick = () => { exec(b.dataset.fmtCmd, null, file, mountEl); };
    });
    bar.querySelectorAll('[data-fmt-hi]').forEach((b) => {
      b.onclick = () => { exec('hiliteColor', b.dataset.fmtHi, file, mountEl); hideFloatingToolbar(); };
    });
    bar.querySelectorAll('[data-fmt-blk]').forEach((b) => {
      b.onclick = () => { exec('formatBlock', b.dataset.fmtBlk, file, mountEl); hideFloatingToolbar(); };
    });
    bar.querySelector('[data-fmt-latex]').onclick = () => {
      hideFloatingToolbar();
      Lx().openEditorModal({
        initialLatex: text,
        initialDisplay: false,
        onInsert: (tex, disp) => insertHtmlAtCursor(Lx().renderHtml(tex, disp) + '&nbsp;', file, mountEl)
      });
    };
    bar.querySelector('[data-fmt-comment]').onclick = () => {
      hideFloatingToolbar();
      promptAddComment(file, mountEl, text);
    };
    bar.querySelector('#fmt-btn-ai').onclick = () => {
      showAiSubPopover(bar.querySelector('#fmt-btn-ai'), text, file, mountEl);
    };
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
      <button type="button" data-ai-cfg="1">${window.icon('key', 14)}<span>Cài đặt Gemini API...</span></button>
    `;
    document.body.appendChild(pop);
    pop.style.left = Math.max(8, Math.min(window.innerWidth - 255, r.left)) + 'px';
    pop.style.top = Math.min(window.innerHeight - 250, r.bottom + 6) + 'px';

    pop.querySelectorAll('button').forEach((b) => {
      b.onpointerdown = (e) => { e.preventDefault(); e.stopPropagation(); };
    });
    pop.querySelectorAll('[data-ai-task]').forEach((b) => {
      b.onclick = () => {
        const task = b.dataset.aiTask;
        hideFloatingToolbar();
        openDocAiPreviewModal({ task, selectedText, file, mountEl });
      };
    });
    pop.querySelector('[data-ai-cfg]').onclick = () => {
      hideFloatingToolbar();
      A().openAiSettingsModal();
    };
  }

  function openDocAiPreviewModal({ task, selectedText, file, mountEl }) {
    const st = getDocState(file);
    let text = String(selectedText || '').trim();
    if (!text) {
      restoreSelection(file, mountEl);
      const sel = window.getSelection();
      text = sel ? sel.toString().trim() : '';
    }
    if (!text) {
      A().toast('Hãy bôi đen một đoạn văn bản trước khi dùng AI.');
      return;
    }

    const taskMeta = AI_TASKS.find((t) => t.id === task) || AI_TASKS[0];
    let pendingReqId = null;
    let latestResult = '';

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
            stateArea.innerHTML = `
              <div class="ai-status-banner warn">
                <div><strong>Chưa cấu hình Gemini API Key:</strong> Nhập API Key miễn phí từ Google AI Studio để sử dụng tính năng này.</div>
                <button type="button" class="btn btn-sm btn-primary" id="doc-ai-go-cfg">Cài đặt Gemini API</button>
              </div>`;
            stateArea.querySelector('#doc-ai-go-cfg').onclick = () => { close(); A().openAiSettingsModal(); };
            return;
          }

          stateArea.innerHTML = `
            <div class="ai-status-banner loading">
              <div style="display:flex;align-items:center;gap:9px;"><span class="ai-spinner"></span><span>Gemini đang xử lý yêu cầu "${S().escHtml((AI_TASKS.find((x) => x.id === curTask) || {}).label)}"...</span></div>
              <button type="button" class="btn btn-sm btn-danger" id="doc-ai-cancel">Hủy</button>
            </div>`;
          stateArea.querySelector('#doc-ai-cancel').onclick = () => {
            if (pendingReqId) G().cancelRequest(pendingReqId);
          };

          try {
            const res = await G().runDocAiTask({
              task: curTask,
              text,
              onCancelReady: (id) => { pendingReqId = id; }
            });
            latestResult = res.text;
            stateArea.innerHTML = `<div class="ai-status-banner ok"><span>✓ Hoàn tất bởi <b>${S().escHtml(res.model)}</b> (${res.latencyMs}ms)</span></div>`;
            outWrap.style.display = 'flex';
            outArea.value = latestResult;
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
              stateArea.innerHTML = `
                <div class="ai-status-banner ${is429 ? 'warn' : 'err'}">
                  <div style="flex:1;">${S().escHtml((err && err.userMessage) || 'Lỗi kết nối AI')}</div>
                  <div style="display:flex;gap:6px;">
                    ${err && err.code === 'INVALID_KEY' ? '<button type="button" class="btn btn-sm" id="doc-ai-fix-key">Đổi Key</button>' : ''}
                    <button type="button" class="btn btn-sm btn-primary" id="doc-ai-err-retry">Thử lại (Retry)</button>
                  </div>
                </div>`;
              const fk = stateArea.querySelector('#doc-ai-fix-key');
              if (fk) fk.onclick = () => { close(); A().openAiSettingsModal(); };
            }
            const rt = stateArea.querySelector('#doc-ai-err-retry');
            if (rt) rt.onclick = runQuery;
          } finally {
            pendingReqId = null;
          }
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
          const html = buildInsertHtml();
          restoreSelection(file, mountEl);
          insertHtmlAtCursor(html, file, mountEl);
          close();
          A().toast('Đã chèn thay thế bằng kết quả Gemini AI.');
        };

        box.querySelector('#doc-ai-below').onclick = () => {
          const html = buildInsertHtml();
          if (st.savedRange) {
            st.savedRange.collapse(false);
          }
          restoreSelection(file, mountEl);
          insertHtmlAtCursor('<br>' + html, file, mountEl);
          close();
          A().toast('Đã chèn kết quả AI bên dưới đoạn gốc.');
        };

        runQuery();
      }
    });
  }

  /* ==================== STATS & OUTLINE ==================== */
  function countStats(file) {
    const wd = file.wordData || S().defaultWordData();
    const txt = S().stripTags(wd.html);
    const words = txt ? txt.split(/\s+/).filter(Boolean).length : 0;
    const chars = txt.length;
    const tmp = document.createElement('div'); tmp.innerHTML = wd.html || '';
    const paragraphs = Math.max(1, tmp.querySelectorAll('p,h1,h2,h3,li,blockquote').length);
    const tables = tmp.querySelectorAll('table:not(.lx-mat-table)').length;
    const images = tmp.querySelectorAll('img').length;
    const formulas = tmp.querySelectorAll('.latex-math-node,.equation-block').length;
    const pages = Math.max(1, Math.max(tmp.querySelectorAll('.page-break').length + 1, Math.ceil(words / 380)));
    const readMin = Math.max(1, Math.ceil(words / 200));
    return { words, chars, paragraphs, tables, images, formulas, pages, readMin };
  }

  function updateStatsBar(file) {
    const el = document.getElementById('status-stats-left');
    if (!el || !file) return;
    const st = countStats(file);
    el.innerHTML = `<span>Trang 1/${st.pages}</span><span>•</span><span>${st.words} từ</span><span>•</span><span>${st.chars} ký tự</span>`;
  }

  function refreshOutline(file, mountEl) {
    if (!mountEl) return;
    const box = mountEl.querySelector('.word-outline-list');
    const ed = getEditorEl(mountEl);
    if (!box || !ed) return;
    const headings = Array.from(ed.querySelectorAll('h1, h2, h3'));
    if (!headings.length) {
      box.innerHTML = '<div style="padding:12px;color:var(--text-muted);font-size:12px;">Áp dụng kiểu <b>Heading 1 / 2 / 3</b> để tạo mục lục điều hướng tự động.</div>';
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

  /* ==================== DOCS DIALOGS & TABLE ACTIONS ==================== */
  function insertAutoToc(file, mountEl) {
    const ed = getEditorEl(mountEl);
    if (!ed) return;
    const headings = Array.from(ed.querySelectorAll('h1, h2, h3'));
    if (!headings.length) { A().toast('Tài liệu chưa có Tiêu đề (H1/H2/H3).'); return; }
    const items = headings.map((h, idx) => {
      const lvl = h.tagName === 'H1' ? 0 : h.tagName === 'H2' ? 18 : 34;
      const weight = h.tagName === 'H1' ? 'font-weight:700;' : '';
      return `<div style="padding-left:${lvl}px;${weight}display:flex;justify-content:space-between;margin:4px 0;"><span>${S().escHtml(h.textContent.trim())}</span><span style="color:#64748B;">${idx + 1}</span></div>`;
    }).join('');
    ed.insertAdjacentHTML('afterbegin', `<div class="toc-block"><h3>MỤC LỤC TỰ ĐỘNG</h3>${items}</div><p><br></p>`);
    pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl);
    A().toast(`Đã tạo Mục lục gồm ${headings.length} mục.`);
  }

  function promptAddComment(file, mountEl, preQuote = '') {
    const sel = window.getSelection();
    const quote = preQuote || (sel && !sel.isCollapsed ? sel.toString().slice(0, 80) : '');
    const st = getDocState(file);
    A().showModal({
      title: 'Thêm nhận xét / bình luận mới',
      body: `${quote ? `<div style="font-size:12px;padding:7px 10px;border-left:3px solid var(--accent);background:var(--bg-chrome);border-radius:4px;">Đoạn trích: "<i>${S().escHtml(quote)}</i>"</div>` : ''}
        <div class="form-row"><label>Nội dung bình luận</label><textarea id="cm-body" rows="3" placeholder="Nhập ghi chú phản biện..."></textarea></div>`,
      confirmText: 'Thêm bình luận',
      onConfirm: () => {
        const text = (document.getElementById('cm-body').value || '').trim();
        if (!text) return;
        if (!Array.isArray(file.wordData.comments)) file.wordData.comments = [];
        file.wordData.comments.unshift({ id: S().uid('cm'), quote, text, resolved: false, createdAt: Date.now() });
        st.showComments = true;
        file.updatedAt = Date.now(); A().scheduleSave(file); A().render();
      }
    });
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

  /* ==================== RIBBON RENDER & MOUNT ==================== */
  function buildRibbonHtml(file) {
    const st = getDocState(file);
    const wd = file.wordData;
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
          <div class="ribbon-group-content">
            <button class="rbtn-lg" data-w-act="aiMenu" style="color:var(--accent);">${window.icon('ai', 20)}<span>Trợ lý<br>Gemini AI</span></button>
            <button class="rbtn-lg ${Ink().toolConfig.enabled ? 'active' : ''}" data-w-act="toggleInk">${window.icon('stylus', 20)}<span>Bút S-Pen<br>Chú thích</span></button>
          </div>
          <div class="ribbon-group-label">AI &amp; Bút</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-cols">
            <div class="ribbon-row">
              <select class="rbtn-select" data-w-font style="width:124px;">${FONTS.map((f) => `<option value="${f}">${f}</option>`).join('')}</select>
              <select class="rbtn-select" data-w-size style="width:50px;">${SIZES.map((s) => `<option value="${s}" ${s === 14 ? 'selected' : ''}>${s}</option>`).join('')}</select>
              <button class="rbtn-sm" data-w-act="sizeUp"><b>A▲</b></button>
              <button class="rbtn-sm" data-w-act="sizeDown">A▼</button>
              <button class="rbtn-sm" data-w-act="clearFmt" title="Xóa định dạng">${window.icon('clearFmt', 15)}</button>
            </div>
            <div class="ribbon-row">
              <button class="rbtn-sm" data-w-cmd="bold"><b>B</b></button>
              <button class="rbtn-sm" data-w-cmd="italic"><i>I</i></button>
              <button class="rbtn-sm" data-w-cmd="underline"><u>U</u></button>
              <button class="rbtn-sm" data-w-cmd="strikeThrough"><s>S</s></button>
              <button class="rbtn-sm" data-w-act="insertLatex" title="Chèn khối LaTeX (Ctrl+M)"><b>∑x²</b></button>
              <button class="rcolor-btn" data-w-forecolor title="Màu chữ"><b style="font-size:13px;">A</b><span class="rcolor-bar" style="background:${st.textColor}"></span></button>
              <button class="rcolor-btn" data-w-hilite title="Tô sáng"><span style="font-size:11px;font-weight:700;background:${st.highlightColor};color:#111;padding:0 2px;">ab</span><span class="rcolor-bar" style="background:${st.highlightColor}"></span></button>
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
              <select class="rbtn-select" data-w-spacing style="width:52px;"><option value="1.0">1.0</option><option value="1.15">1.15</option><option value="1.5" selected>1.5</option><option value="2.0">2.0</option></select>
            </div>
            <div class="ribbon-row">
              <button class="rbtn-sm" data-w-cmd="justifyLeft">${window.icon('alignL', 15)}</button>
              <button class="rbtn-sm" data-w-cmd="justifyCenter">${window.icon('alignC', 15)}</button>
              <button class="rbtn-sm" data-w-cmd="justifyRight">${window.icon('alignR', 15)}</button>
              <button class="rbtn-sm" data-w-cmd="justifyFull">${window.icon('alignJ', 15)}</button>
              <button class="rbtn-sm" data-w-act="firstIndent">⇥ Đầu dòng</button>
              <button class="rbtn-sm" data-w-style="callout">Hộp</button>
            </div>
          </div>
          <div class="ribbon-group-label">Đoạn văn</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content styles-gallery">
            <button class="style-tile" data-w-style="normal"><span class="st-preview" style="font-size:12px;">AaBb</span><span class="st-name">Bình thường</span></button>
            <button class="style-tile" data-w-style="h1"><span class="st-preview" style="font-size:14px;font-weight:700;color:#185ABD;">AaBb</span><span class="st-name">Heading 1</span></button>
            <button class="style-tile" data-w-style="h2"><span class="st-preview" style="font-size:13px;font-weight:700;color:#2B7CD3;">AaBb</span><span class="st-name">Heading 2</span></button>
            <button class="style-tile" data-w-style="h3"><span class="st-preview" style="font-size:12px;font-weight:700;">AaBb</span><span class="st-name">Heading 3</span></button>
            <button class="style-tile" data-w-style="quote"><span class="st-preview" style="font-size:11.5px;font-style:italic;color:#64748B;">"AaBb"</span><span class="st-name">Trích dẫn</span></button>
          </div>
          <div class="ribbon-group-label">Kiểu (Styles)</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-content">
            <button class="rbtn-lg ${st.typewriterMode ? 'active' : ''}" data-w-act="toggleTypewriter">${window.icon('typewriter', 20)}<span>Typewriter<br>Focus</span></button>
            <button class="rbtn-lg ${st.showFind ? 'active' : ''}" data-w-act="toggleFind">${window.icon('replace', 20)}<span>Tìm &amp;<br>Thay thế</span></button>
          </div>
          <div class="ribbon-group-label">Soạn thảo</div>
        </div>`;
    } else if (st.activeTab === 'insert') {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-w-act="insertLatex" style="color:var(--accent);">${window.icon('latex', 22)}<span>Công thức<br>LaTeX</span></button>
          <button class="rbtn-lg" data-w-act="insertTable">${window.icon('table', 20)}<span>Bảng biểu</span></button>
          <button class="rbtn-lg" data-w-act="insertImage">${window.icon('image', 20)}<span>Hình ảnh</span></button>
          <button class="rbtn-lg" data-w-act="insertChart">${window.icon('chart', 20)}<span>Biểu đồ<br>SVG</span></button>
        </div><div class="ribbon-group-label">Toán học &amp; Minh họa</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-w-act="drawPad">${window.icon('pen', 20)}<span>Ký tên<br>S-Pen</span></button>
          <button class="rbtn-lg" data-w-act="insertQr">${window.icon('qr', 20)}<span>Mã QR<br>Offline</span></button>
          <button class="rbtn-lg" data-w-act="coverPage">${window.icon('cover', 20)}<span>Trang bìa</span></button>
          <button class="rbtn-lg" data-w-act="pageBreak">${window.icon('pageBreak', 20)}<span>Ngắt trang</span></button>
        </div><div class="ribbon-group-label">Trang &amp; Bút</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-w-act="insertLink">${window.icon('link', 19)}<span>Liên kết</span></button>
          <button class="rbtn-lg" data-w-act="insertSymbol">${window.icon('symbol', 19)}<span>Ký hiệu</span></button>
          <button class="rbtn-lg" data-w-act="insertDate">${window.icon('calendar', 19)}<span>Ngày giờ</span></button>
          <button class="rbtn-lg" data-w-act="editHF">${window.icon('header', 19)}<span>Đầu/Chân</span></button>
        </div><div class="ribbon-group-label">Tiện ích</div></div>`;
    } else if (st.activeTab === 'layout') {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-cols">
          <div class="ribbon-row">
            <span style="font-size:11.5px;">Khổ:</span>
            <select class="rbtn-select" data-w-paper><option value="A4" ${wd.paperSize === 'A4' ? 'selected' : ''}>A4</option><option value="Letter" ${wd.paperSize === 'Letter' ? 'selected' : ''}>Letter</option><option value="Legal" ${wd.paperSize === 'Legal' ? 'selected' : ''}>Legal</option></select>
          </div>
          <div class="ribbon-row">
            <button class="rbtn-sm ${wd.orientation === 'portrait' ? 'active' : ''}" data-w-orient="portrait">Dọc</button>
            <button class="rbtn-sm ${wd.orientation === 'landscape' ? 'active' : ''}" data-w-orient="landscape">Ngang</button>
          </div>
        </div><div class="ribbon-group-label">Khổ giấy</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg ${wd.margins === 'normal' ? 'active' : ''}" data-w-margin="normal">${window.icon('margins', 19)}<span>Chuẩn<br>2.54cm</span></button>
          <button class="rbtn-lg ${wd.margins === 'vn' ? 'active' : ''}" data-w-margin="vn">${window.icon('margins', 19)}<span>Hành chính<br>NĐ 30</span></button>
          <button class="rbtn-lg ${wd.margins === 'narrow' ? 'active' : ''}" data-w-margin="narrow">${window.icon('margins', 19)}<span>Hẹp<br>1.27cm</span></button>
          <button class="rbtn-lg ${wd.margins === 'wide' ? 'active' : ''}" data-w-margin="wide">${window.icon('margins', 19)}<span>Rộng<br>3.8cm</span></button>
        </div><div class="ribbon-group-label">Căn lề</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg ${wd.columns === 1 ? 'active' : ''}" data-w-cols="1">${window.icon('pageMode', 19)}<span>1 Cột</span></button>
          <button class="rbtn-lg ${wd.columns === 2 ? 'active' : ''}" data-w-cols="2">${window.icon('columns', 19)}<span>2 Cột</span></button>
        </div><div class="ribbon-group-label">Chia cột</div></div>
        <div class="ribbon-group"><div class="ribbon-group-cols">
          <div class="ribbon-row">
            <select class="rbtn-select" data-w-border>
              <option value="none" ${(wd.pageBorder || 'none') === 'none' ? 'selected' : ''}>Không viền</option>
              <option value="single" ${wd.pageBorder === 'single' ? 'selected' : ''}>Viền đơn</option>
              <option value="double" ${wd.pageBorder === 'double' ? 'selected' : ''}>Viền kép</option>
              <option value="art" ${wd.pageBorder === 'art' ? 'selected' : ''}>Khung vàng</option>
            </select>
          </div>
          <div class="ribbon-row">
            <button class="rbtn-sm" data-w-act="watermark">Watermark</button>
            <button class="rbtn-sm" data-w-pagecolor>Màu giấy</button>
          </div>
        </div><div class="ribbon-group-label">Nền &amp; Khung</div></div>`;
    } else if (st.activeTab === 'review') {
      const cCnt = (wd.comments || []).filter((c) => !c.resolved).length;
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-w-ai="summarize" style="color:var(--accent);">${window.icon('ai', 19)}<span>AI Tóm tắt<br>đoạn chọn</span></button>
          <button class="rbtn-lg" data-w-ai="rewrite">${window.icon('ai', 19)}<span>AI Viết lại<br>mạch lạc</span></button>
          <button class="rbtn-lg" data-w-ai="grammar">${window.icon('ai', 19)}<span>AI Sửa<br>chính tả</span></button>
          <button class="rbtn-lg" data-w-ai="translate">${window.icon('ai', 19)}<span>AI Dịch<br>Anh↔Việt</span></button>
          <button class="rbtn-lg" data-w-ai="latex">${window.icon('latex', 20)}<span>AI Chuyển<br>LaTeX</span></button>
        </div><div class="ribbon-group-label">Trợ lý Gemini AI</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-w-act="autoToc">${window.icon('toc', 20)}<span>Mục lục<br>tự động</span></button>
          <button class="rbtn-lg" data-w-act="addComment">${window.icon('comment', 20)}<span>Thêm<br>bình luận</span></button>
          <button class="rbtn-lg ${st.showComments ? 'active' : ''}" data-w-act="toggleComments">${window.icon('comment', 20)}<span>Bình luận<br>(${cCnt})</span></button>
        </div><div class="ribbon-group-label">Tham khảo &amp; Nhận xét</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg ${st.showTts ? 'active' : ''}" data-w-act="toggleTts">${window.icon('speaker', 20)}<span>Đọc thành<br>tiếng</span></button>
          <button class="rbtn-lg" data-w-act="versions">${window.icon('history', 20)}<span>Lịch sử<br>phiên bản</span></button>
          <button class="rbtn-lg" data-w-act="wordStats">${window.icon('info', 20)}<span>Thống kê</span></button>
        </div><div class="ribbon-group-label">Giọng đọc &amp; Lịch sử</div></div>`;
    } else if (st.activeTab === 'view') {
      body = `
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg ${st.showOutline ? 'active' : ''}" data-w-act="toggleOutline">${window.icon('outline', 20)}<span>Mục lục<br>bên trái</span></button>
          <button class="rbtn-lg ${st.showRuler ? 'active' : ''}" data-w-act="toggleRuler">${window.icon('ruler', 20)}<span>Thước kẻ<br>ngang</span></button>
          <button class="rbtn-lg ${st.typewriterMode ? 'active' : ''}" data-w-act="toggleTypewriter">${window.icon('typewriter', 20)}<span>Typewriter<br>Focus</span></button>
          <button class="rbtn-lg" data-w-act="splitView">${window.icon('split', 20)}<span>Split View<br>Chia đôi</span></button>
          <button class="rbtn-lg ${st.darkPaper ? 'active' : ''}" data-w-act="toggleDarkPaper">${window.icon('moon', 20)}<span>Giấy tối</span></button>
        </div><div class="ribbon-group-label">Không gian 13-inch</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg ${st.viewMode === 'page' ? 'active' : ''}" data-w-view="page">${window.icon('pageMode', 20)}<span>Trang in</span></button>
          <button class="rbtn-lg ${st.viewMode === 'web' ? 'active' : ''}" data-w-view="web">${window.icon('webMode', 20)}<span>Web rộng</span></button>
          <button class="rbtn-lg ${st.viewMode === 'read' ? 'active' : ''}" data-w-view="read">${window.icon('readMode', 20)}<span>Đọc sách</span></button>
        </div><div class="ribbon-group-label">Chế độ xem</div></div>
        <div class="ribbon-group"><div class="ribbon-group-content">
          <button class="rbtn-lg" data-w-act="exportDoc">${window.icon('export', 20)}<span>Xuất Word<br>(.doc)</span></button>
          <button class="rbtn-lg" data-w-act="exportPdf">${window.icon('pdf', 20)}<span>Xuất PDF</span></button>
        </div><div class="ribbon-group-label">Xuất tệp</div></div>`;
    } else if (st.activeTab === 'table') {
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
          <button class="rbtn-sm" data-w-cellcolor>Màu nền ô</button>
          <button class="rbtn-sm" data-t-act="borderless">Viền mờ</button>
          <button class="rbtn-sm" data-t-act="delTable" style="color:var(--danger);">Xóa bảng</button>
        </div><div class="ribbon-group-label">Thiết kế bảng</div></div>`;
    }

    return `
      <div class="ribbon-shell">
        <div class="ribbon-tabs-bar">
          <button class="ribbon-file-btn" data-w-open-file>Tệp</button>
          ${tabs.map((t) => `<button class="ribbon-tab ${st.activeTab === t.id ? 'active' : ''}" data-w-tab="${t.id}">${t.label}</button>`).join('')}
          <button class="ribbon-tab contextual ${st.activeTab === 'table' ? 'active' : ''}" data-w-tab="table" style="display:${st.inTable ? 'inline-flex' : 'none'}">Thiết kế Bảng</button>
          <div class="ribbon-tab-spacer"></div>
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
    ribbonHost.querySelectorAll('.ribbon-body button').forEach((b) => { b.onpointerdown = (e) => e.preventDefault(); });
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
    ribbonHost.querySelectorAll('[data-w-style]').forEach((b) => {
      b.onclick = () => {
        const k = b.dataset.wStyle;
        if (k === 'normal') exec('formatBlock', 'P', file, mountEl);
        else if (k === 'h1') exec('formatBlock', 'H1', file, mountEl);
        else if (k === 'h2') exec('formatBlock', 'H2', file, mountEl);
        else if (k === 'h3') exec('formatBlock', 'H3', file, mountEl);
        else if (k === 'quote') exec('formatBlock', 'BLOCKQUOTE', file, mountEl);
        else if (k === 'callout') insertHtmlAtCursor('<div class="callout-box"><strong>Ghi chú nổi bật:</strong> Nhập nội dung tại đây...</div><p><br></p>', file, mountEl);
      };
    });
    ribbonHost.querySelectorAll('[data-t-act]').forEach((b) => { b.onclick = () => tableAction(b.dataset.tAct, file, mountEl); });

    const fontSel = ribbonHost.querySelector('[data-w-font]');
    if (fontSel) fontSel.onchange = () => exec('fontName', fontSel.value, file, mountEl);
    const sizeSel = ribbonHost.querySelector('[data-w-size]');
    if (sizeSel) sizeSel.onchange = () => applyFontSizePt(Number(sizeSel.value), file, mountEl);
    const spSel = ribbonHost.querySelector('[data-w-spacing]');
    if (spSel) spSel.onchange = () => {
      restoreSelection(file, mountEl);
      const blk = getCurrentBlock(mountEl);
      const ed = getEditorEl(mountEl);
      if (blk) blk.style.lineHeight = spSel.value; else if (ed) ed.style.lineHeight = spSel.value;
      pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl);
    };

    const foreBtn = ribbonHost.querySelector('[data-w-forecolor]');
    if (foreBtn) foreBtn.onclick = () => showColorPopover(foreBtn, (c) => { st.textColor = c === 'transparent' ? '#000000' : c; exec('foreColor', st.textColor, file, mountEl); foreBtn.querySelector('.rcolor-bar').style.background = st.textColor; }, 'Màu chữ');
    const hilBtn = ribbonHost.querySelector('[data-w-hilite]');
    if (hilBtn) hilBtn.onclick = () => showColorPopover(hilBtn, (c) => { st.highlightColor = c; exec('hiliteColor', c, file, mountEl); hilBtn.querySelector('.rcolor-bar').style.background = c === 'transparent' ? '#FFFFFF' : c; }, 'Tô sáng chữ');
    const cellBtn = ribbonHost.querySelector('[data-w-cellcolor]');
    if (cellBtn) cellBtn.onclick = () => showColorPopover(cellBtn, (c) => { if (st.activeCell) { st.activeCell.style.background = c; pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl); } }, 'Màu nền ô');
    const pageColBtn = ribbonHost.querySelector('[data-w-pagecolor]');
    if (pageColBtn) pageColBtn.onclick = () => showColorPopover(pageColBtn, (c) => { file.wordData.pageColor = c === 'transparent' ? '#FFFFFF' : c; A().scheduleSave(file); A().render(); }, 'Màu trang giấy');

    const paperSel = ribbonHost.querySelector('[data-w-paper]');
    if (paperSel) paperSel.onchange = () => { file.wordData.paperSize = paperSel.value; A().scheduleSave(file); A().render(); };
    const borderSel = ribbonHost.querySelector('[data-w-border]');
    if (borderSel) borderSel.onchange = () => { file.wordData.pageBorder = borderSel.value; A().scheduleSave(file); A().render(); };
    ribbonHost.querySelectorAll('[data-w-orient]').forEach((b) => { b.onclick = () => { file.wordData.orientation = b.dataset.wOrient; A().scheduleSave(file); A().render(); }; });
    ribbonHost.querySelectorAll('[data-w-margin]').forEach((b) => { b.onclick = () => { file.wordData.margins = b.dataset.wMargin; A().scheduleSave(file); A().render(); }; });
    ribbonHost.querySelectorAll('[data-w-cols]').forEach((b) => { b.onclick = () => { file.wordData.columns = Number(b.dataset.wCols); A().scheduleSave(file); A().render(); }; });
    ribbonHost.querySelectorAll('[data-w-view]').forEach((b) => { b.onclick = () => { st.viewMode = b.dataset.wView; A().render(); }; });
  }

  function renderRuler(file) {
    const st = getDocState(file);
    const wd = file.wordData;
    if (!st.showRuler || st.viewMode !== 'page') return '';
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
    return `<div class="word-ruler-bar"><div class="word-ruler-track" style="width:${width}px;transform:scaleX(${st.zoom / 100});transform-origin:center;"><div class="ruler-margin-shade" style="left:0;width:${m.left}px;"></div><div class="ruler-margin-shade" style="right:0;width:${m.right}px;"></div>${ticks}</div></div>`;
  }

  function renderCommentsPane(file) {
    const st = getDocState(file);
    if (!st.showComments) return '';
    const list = file.wordData.comments || [];
    return `
      <aside class="word-comments-pane">
        <div class="pane-header">
          <span>Bình luận (${list.length})</span>
          <div style="display:flex;gap:4px;">
            <button class="icon-act" style="width:24px;height:24px;" data-pane-add-comment title="Thêm">${window.icon('plus', 14)}</button>
            <button class="icon-act" style="width:24px;height:24px;" data-pane-close-comments>${window.icon('close', 13)}</button>
          </div>
        </div>
        <div class="word-comments-list">
          ${list.length ? list.map((c) => `
            <div class="comment-card ${c.resolved ? 'resolved' : ''}">
              <div class="comment-meta"><span>${S().formatDate(c.createdAt)}</span><span>${c.resolved ? '✓ Đã xong' : 'Đang mở'}</span></div>
              ${c.quote ? `<div class="comment-quote">"${S().escHtml(c.quote)}"</div>` : ''}
              <div style="line-height:1.45;margin-bottom:6px;">${S().escHtml(c.text)}</div>
              <div style="display:flex;gap:6px;">
                <button class="btn btn-sm" style="height:23px;font-size:11px;" data-cm-resolve="${c.id}">${c.resolved ? 'Mở lại' : 'Xong'}</button>
                <button class="btn btn-sm btn-danger" style="height:23px;font-size:11px;" data-cm-del="${c.id}">Xóa</button>
              </div>
            </div>`).join('') : '<div style="padding:14px;color:var(--text-muted);font-size:12px;">Chưa có bình luận nào.</div>'}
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
    if (wd.inkVisible == null) wd.inkVisible = true;

    const base = PAPER_PX[wd.paperSize] || PAPER_PX.A4;
    const pW = wd.orientation === 'landscape' ? base.h : base.w;
    const pH = wd.orientation === 'landscape' ? base.w : base.h;
    const m = MARGINS_PX[wd.margins] || MARGINS_PX.normal;
    const scale = st.viewMode === 'page' ? st.zoom / 100 : 1;
    const borderCls = wd.pageBorder && wd.pageBorder !== 'none' ? `border-${wd.pageBorder}` : '';

    mountEl.innerHTML = `
      <div class="word-shell">
        ${st.showOutline ? `
          <aside class="word-nav-pane">
            <div class="pane-header"><span>Mục lục (H1–H3)</span><button class="icon-act" style="width:22px;height:22px;" data-pane-close-outline>${window.icon('close', 13)}</button></div>
            <div class="word-outline-list"></div>
          </aside>` : ''}
        <div class="word-editor-col">
          ${Ink().renderInkToolbarHtml({ visible: wd.inkVisible, strokeCount: wd.inkStrokes.length, onPrefix: file.id })}
          ${renderRuler(file)}
          ${st.showFind ? `
            <div class="word-find-bar">
              <input type="text" data-find-inp placeholder="Tìm văn bản...">
              <input type="text" data-replace-inp placeholder="Thay thế bằng...">
              <button class="btn btn-sm btn-primary" data-find-next>Tìm tiếp</button>
              <button class="btn btn-sm" data-replace-all>Thay thế tất cả</button>
              <button class="icon-act" data-find-close>${window.icon('close', 15)}</button>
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
            <div class="word-paper-zoom" style="transform:scale(${scale});">
              <div class="word-paper ${borderCls} ${st.darkPaper ? 'dark-paper' : ''} ${st.viewMode === 'web' ? 'web-mode' : st.viewMode === 'read' ? 'read-mode' : ''}"
                   style="width:${pW}px; min-height:${pH}px; padding:${m.top}px ${m.right}px ${m.bottom}px ${m.left}px; background:${wd.pageColor || '#FFFFFF'};">
                ${wd.watermark ? `<div class="word-watermark"><span>${S().escHtml(wd.watermark)}</span></div>` : ''}
                <div class="word-hf word-header-ed" contenteditable="true" data-placeholder="Tiêu đề đầu trang (Header)...">${S().escHtml(wd.header || '')}</div>
                <div class="word-content ${st.typewriterMode ? 'typewriter-dim' : ''}" contenteditable="true" spellcheck="false"
                     style="${wd.columns === 2 ? 'column-count:2;column-gap:32px;column-rule:1px solid #E5E7EB;' : ''}">${wd.html || '<p><br></p>'}</div>
                <div class="word-hf footer">
                  <div class="word-footer-ed" contenteditable="true" data-placeholder="Chân trang (Footer)..." style="flex:1;outline:none;">${S().escHtml(wd.footer || '')}</div>
                  <span style="font-size:10.5px;color:#9CA3AF;margin-left:12px;">Trang 1</span>
                </div>
              </div>
            </div>
          </div>
        </div>
        ${renderCommentsPane(file)}
      </div>`;

    bindPaneEvents(mountEl, file, pW, pH);
    if (st.showOutline) refreshOutline(file, mountEl);
  }

  function bindPaneEvents(mountEl, file, pW, pH) {
    const st = getDocState(file);
    const wd = file.wordData;
    const paperEl = mountEl.querySelector('.word-paper');
    const scrollerEl = mountEl.querySelector('.word-scroller');
    const ed = getEditorEl(mountEl);

    // Attach Stylus Ink Layer (pen draws/erases, touch scrolls & pinch-zooms)
    Ink().bindInkToolbar(mountEl, {
      getStrokes: () => wd.inkStrokes || [],
      setStrokes: (next) => { wd.inkStrokes = next; file.updatedAt = Date.now(); A().scheduleSave(file); },
      isVisible: () => wd.inkVisible !== false,
      setVisible: (v) => { wd.inkVisible = v; file.updatedAt = Date.now(); A().scheduleSave(file); },
      onRefresh: () => A().render()
    });

    if (paperEl) {
      st.inkHandle = Ink().attachSurface({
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
          if (visLbl && visLbl.parentElement) {
            visLbl.parentElement.lastChild.textContent = ` Hiện lớp (${next.length})`;
          }
          const uBtn = mountEl.querySelector('[data-ink-undo]');
          const cBtn = mountEl.querySelector('[data-ink-clear]');
          if (uBtn) uBtn.disabled = !next.length;
          if (cBtn) cBtn.disabled = !next.length;
        },
        isVisible: () => wd.inkVisible !== false,
        getZoom: () => st.zoom,
        onSetZoom: (z) => {
          setZoom(z, file, mountEl);
          A().renderStatusbar(file);
        }
      });
    }

    const closeOut = mountEl.querySelector('[data-pane-close-outline]');
    if (closeOut) closeOut.onclick = () => { st.showOutline = false; A().render(); };
    const closeCm = mountEl.querySelector('[data-pane-close-comments]');
    if (closeCm) closeCm.onclick = () => { st.showComments = false; A().render(); };
    const addCm = mountEl.querySelector('[data-pane-add-comment]');
    if (addCm) addCm.onclick = () => promptAddComment(file, mountEl);

    mountEl.querySelectorAll('[data-cm-resolve]').forEach((b) => {
      b.onclick = () => {
        const cm = (wd.comments || []).find((x) => x.id === b.dataset.cmResolve);
        if (cm) { cm.resolved = !cm.resolved; A().scheduleSave(file); A().render(); }
      };
    });
    mountEl.querySelectorAll('[data-cm-del]').forEach((b) => {
      b.onclick = () => {
        wd.comments = (wd.comments || []).filter((x) => x.id !== b.dataset.cmDel);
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

    // Find & Replace
    const findClose = mountEl.querySelector('[data-find-close]');
    if (findClose) findClose.onclick = () => { st.showFind = false; A().render(); };
    const findNext = mountEl.querySelector('[data-find-next]');
    if (findNext) findNext.onclick = () => {
      const q = mountEl.querySelector('[data-find-inp]').value;
      if (q && window.find && !window.find(q, false, false, true, false, false, false)) A().toast('Không tìm thấy thêm "' + q + '"');
    };
    const repAll = mountEl.querySelector('[data-replace-all]');
    if (repAll) repAll.onclick = () => {
      const q = mountEl.querySelector('[data-find-inp]').value;
      const rep = mountEl.querySelector('[data-replace-inp]').value;
      if (!q || !ed) return;
      let count = 0;
      const walker = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
      const nodes = []; let n;
      while ((n = walker.nextNode())) nodes.push(n);
      nodes.forEach((tn) => {
        if (tn.nodeValue.includes(q)) {
          const parts = tn.nodeValue.split(q);
          count += parts.length - 1;
          tn.nodeValue = parts.join(rep);
        }
      });
      pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl);
      A().toast(`Đã thay thế ${count} kết quả.`);
    };

    const hdr = mountEl.querySelector('.word-header-ed');
    if (hdr) hdr.oninput = () => { wd.header = hdr.textContent; A().scheduleSave(file); };
    const ftr = mountEl.querySelector('.word-footer-ed');
    if (ftr) ftr.oninput = () => { wd.footer = ftr.textContent; A().scheduleSave(file); };

    if (scrollerEl) {
      scrollerEl.addEventListener('scroll', hideFloatingToolbar, { passive: true });
    }

    if (ed) {
      ed.oninput = () => {
        hideFloatingToolbar();
        pushSnapshot(file, mountEl, false);
        syncFromDom(file, mountEl);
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
          if (sel && !sel.isCollapsed) {
            const span = document.createElement('span');
            Object.assign(span.style, st.painterStyle);
            try {
              const r = sel.getRangeAt(0);
              span.appendChild(r.extractContents());
              r.insertNode(span);
              st.painterStyle = null;
              pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl); A().render();
            } catch (_) { st.painterStyle = null; }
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

  function showImgToolbar(img, file, mountEl) {
    removeImgToolbar();
    selectedImg = img;
    img.classList.add('img-selected');
    const bar = document.createElement('div');
    bar.className = 'word-img-toolbar'; bar.id = 'word-img-toolbar';
    bar.innerHTML = `<span style="font-size:11px;opacity:.75;margin-right:4px;">Ảnh:</span>
      <button data-iw="25%">25%</button><button data-iw="50%">50%</button><button data-iw="75%">75%</button><button data-iw="100%">100%</button>
      <span style="opacity:.4">|</span><button data-ia="left">Trái</button><button data-ia="center">Giữa</button><button data-ia="right">Phải</button>
      <span style="opacity:.4">|</span><button data-id="del" style="color:#FCA5A5;">Xóa</button>`;
    document.body.appendChild(bar);
    bar.querySelectorAll('[data-iw]').forEach((b) => { b.onclick = () => { img.style.width = b.dataset.iw; img.style.height = 'auto'; pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl); }; });
    bar.querySelectorAll('[data-ia]').forEach((b) => {
      b.onclick = () => {
        img.style.display = 'block';
        if (b.dataset.ia === 'left') { img.style.marginLeft = '0'; img.style.marginRight = 'auto'; }
        else if (b.dataset.ia === 'center') { img.style.marginLeft = 'auto'; img.style.marginRight = 'auto'; }
        else { img.style.marginLeft = 'auto'; img.style.marginRight = '0'; }
        pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl);
      };
    });
    bar.querySelector('[data-id="del"]').onclick = () => { img.remove(); removeImgToolbar(); pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl); };
  }

  function removeImgToolbar() {
    const old = document.getElementById('word-img-toolbar');
    if (old) old.remove();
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
      case 'aiMenu':
        openDocAiPreviewModal({ task: 'rewrite', selectedText: '', file, mountEl });
        break;
      case 'toggleInk':
        A().toggleInkLayer();
        break;
      case 'insertLatex':
        Lx().openEditorModal({
          onInsert: (tex, disp) => insertHtmlAtCursor(Lx().renderHtml(tex, disp) + (disp ? '<p><br></p>' : '&nbsp;'), file, mountEl)
        });
        break;
      case 'toggleTypewriter':
        st.typewriterMode = !st.typewriterMode;
        A().render();
        A().toast(st.typewriterMode ? 'Đã bật Focus / Typewriter Mode (Làm mờ đoạn phụ & giữ dòng giữa màn hình).' : 'Đã tắt Typewriter Mode.');
        break;
      case 'splitView':
        A().toggleSplitView();
        break;
      case 'sizeUp': adjustFontSize(2, file, mountEl); break;
      case 'sizeDown': adjustFontSize(-2, file, mountEl); break;
      case 'clearFmt': exec('removeFormat', null, file, mountEl); break;
      case 'checklist': insertHtmlAtCursor('<ul class="checklist"><li><input type="checkbox"> Đầu việc mới</li></ul><p><br></p>', file, mountEl); break;
      case 'firstIndent': {
        restoreSelection(file, mountEl);
        const blk = getCurrentBlock(mountEl);
        if (blk) { blk.style.textIndent = blk.style.textIndent ? '' : '36px'; pushSnapshot(file, mountEl, true); syncFromDom(file, mountEl); }
        break;
      }
      case 'toggleFind': st.showFind = !st.showFind; A().render(); break;
      case 'coverPage': insertHtmlAtCursor('<div class="cover-block"><p style="color:#185ABD;font-weight:700;letter-spacing:2px;">TÀI LIỆU CHÍNH THỨC</p><h1 style="font-size:24pt;">TIÊU ĐỀ BÁO CÁO</h1><p>Phụ đề hoặc mô tả ngắn gọn</p><p style="margin-top:24px;color:#6B7280;">' + new Date().toLocaleDateString('vi-VN') + '</p></div><div class="page-break">NGẮT TRANG</div><p><br></p>', file, mountEl); break;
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
          title: 'Chèn Biểu đồ SVG vào Docs',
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
          title: 'Chèn ký hiệu đặc biệt (Ω)',
          body: `<div class="symbol-grid">${SYMBOLS.map((s) => `<button class="symbol-btn" data-sym="${S().escHtml(s)}">${s}</button>`).join('')}</div>`,
          hideConfirm: true,
          onOpen: (box, close) => { box.querySelectorAll('[data-sym]').forEach((b) => { b.onclick = () => { insertHtmlAtCursor(b.dataset.sym, file, mountEl); close(); }; }); }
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
          title: 'Dấu mờ Watermark',
          body: `<div style="display:flex;gap:6px;flex-wrap:wrap;">${['', 'BẢN NHÁP', 'MẬT', 'NỘI BỘ', 'SAO Y BẢN CHÍNH'].map((w) => `<button class="btn btn-sm" data-wm="${w}">${w || 'Không dùng'}</button>`).join('')}</div><div class="form-row"><label>Chữ tùy chỉnh</label><input id="wm-inp" value="${S().escHtml(file.wordData.watermark || '')}"></div>`,
          confirmText: 'Áp dụng',
          onOpen: (box) => { box.querySelectorAll('[data-wm]').forEach((b) => { b.onclick = () => { box.querySelector('#wm-inp').value = b.dataset.wm; }; }); },
          onConfirm: () => { file.wordData.watermark = document.getElementById('wm-inp').value.trim(); A().scheduleSave(file); A().render(); }
        });
        break;
      case 'autoToc': insertAutoToc(file, mountEl); break;
      case 'addComment': promptAddComment(file, mountEl); break;
      case 'toggleComments': st.showComments = !st.showComments; A().render(); break;
      case 'toggleTts': st.showTts = !st.showTts; if (!st.showTts) T().stopSpeak(); A().render(); break;
      case 'versions': A().openVersionHistory(file.id); break;
      case 'toggleRuler': st.showRuler = !st.showRuler; A().render(); break;
      case 'toggleOutline': st.showOutline = !st.showOutline; A().render(); break;
      case 'toggleDarkPaper': st.darkPaper = !st.darkPaper; A().render(); break;
      case 'wordStats': {
        const s = countStats(file);
        A().showModal({
          title: 'Thống kê tài liệu chi tiết',
          body: `<div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;font-size:13.5px;">
            <div class="bs-card" style="margin:0;"><strong>Số từ:</strong> ${s.words}</div>
            <div class="bs-card" style="margin:0;"><strong>Số ký tự:</strong> ${s.chars}</div>
            <div class="bs-card" style="margin:0;"><strong>Ước tính trang:</strong> ${s.pages}</div>
            <div class="bs-card" style="margin:0;"><strong>Thời gian đọc:</strong> ~${s.readMin} phút</div>
            <div class="bs-card" style="margin:0;"><strong>Công thức LaTeX:</strong> ${s.formulas}</div>
            <div class="bs-card" style="margin:0;"><strong>Bảng / Ảnh:</strong> ${s.tables} / ${s.images}</div>
          </div>`,
          hideConfirm: true
        });
        break;
      }
      case 'exportDoc': A().exportDocNative(file.id, 'doc'); break;
      case 'exportPdf': A().printDocById(file.id); break;
    }
  }

  function buildPrintStage(file) {
    const wd = file.wordData || S().defaultWordData();
    const base = PAPER_PX[wd.paperSize] || PAPER_PX.A4;
    const pW = wd.orientation === 'landscape' ? base.h : base.w;
    const pH = wd.orientation === 'landscape' ? base.w : base.h;
    const m = MARGINS_PX[wd.margins] || MARGINS_PX.normal;
    const inkSvg = wd.inkVisible !== false ? Ink().strokesToSvgOverlay(wd.inkStrokes, pW, pH) : '';

    return {
      landscape: wd.orientation === 'landscape',
      html: `<div class="print-word-page" style="padding:${Math.round(m.top * 0.6)}px ${Math.round(m.right * 0.6)}px; background:${wd.pageColor || '#FFFFFF'}; min-height:${Math.round(pH * 0.85)}px;">
        ${inkSvg}
        ${wd.watermark ? `<div style="position:fixed;top:40%;left:10%;right:10%;text-align:center;font-size:64pt;font-weight:800;color:rgba(15,23,42,0.06);transform:rotate(-32deg);pointer-events:none;">${S().escHtml(wd.watermark)}</div>` : ''}
        ${wd.header ? `<div style="font-size:9.5pt;color:#6B7280;border-bottom:1px solid #E5E7EB;padding-bottom:4px;margin-bottom:14px;">${S().escHtml(wd.header)}</div>` : ''}
        <div style="${wd.columns === 2 ? 'column-count:2;column-gap:26px;' : ''}line-height:1.5;font-size:13pt;">${wd.html || ''}</div>
        ${wd.footer ? `<div style="font-size:9.5pt;color:#6B7280;border-top:1px solid #E5E7EB;padding-top:4px;margin-top:16px;">${S().escHtml(wd.footer)}</div>` : ''}
      </div>`
    };
  }

  function handleShortcut(e, file, mountEl) {
    const mod = e.ctrlKey || e.metaKey;
    if (!mod) return false;
    const k = (e.key || '').toLowerCase();

    if (k === 'z') { e.preventDefault(); if (e.shiftKey) redo(file, mountEl); else undo(file, mountEl); return true; }
    if (k === 'y') { e.preventDefault(); redo(file, mountEl); return true; }
    if (k === 'f' && e.shiftKey) { e.preventDefault(); runAction('toggleTypewriter', file, mountEl); return true; }
    if (k === 'o' && e.shiftKey) { e.preventDefault(); runAction('toggleOutline', file, mountEl); return true; }
    if (k === 'x' && e.shiftKey) { e.preventDefault(); exec('strikeThrough', null, file, mountEl); return true; }
    if ((e.key === '8' || e.key === '*') && e.shiftKey) { e.preventDefault(); exec('insertUnorderedList', null, file, mountEl); return true; }
    if ((e.key === '7' || e.key === '&') && e.shiftKey) { e.preventDefault(); exec('insertOrderedList', null, file, mountEl); return true; }
    if (e.altKey && ['1', '2', '3', '0'].includes(e.key)) {
      e.preventDefault();
      exec('formatBlock', e.key === '0' ? 'P' : ('H' + e.key), file, mountEl);
      return true;
    }
    if (e.altKey && k === 'm') { e.preventDefault(); promptAddComment(file, mountEl); return true; }
    if (k === 'm' && !e.altKey && !e.shiftKey) { e.preventDefault(); runAction('insertLatex', file, mountEl); return true; }
    if (k === 'j' && !e.shiftKey) {
      const sel = window.getSelection();
      if (sel && !sel.isCollapsed) {
        e.preventDefault();
        openDocAiPreviewModal({ task: 'rewrite', selectedText: sel.toString(), file, mountEl });
        return true;
      }
    }
    if ((k === 'f' || k === 'h') && !e.shiftKey) { e.preventDefault(); const st = getDocState(file); st.showFind = !st.showFind; A().render(); return true; }
    if (k === 'p') { e.preventDefault(); A().printDocById(file.id); return true; }
    if (e.key === 'Enter') { e.preventDefault(); runAction('pageBreak', file, mountEl); return true; }
    return false;
  }

  function getCommands(file, mountEl) {
    return [
      { label: '✨ Gemini AI: Viết lại đoạn văn đang bôi đen', group: 'Docs AI', icon: 'ai', shortcut: 'Ctrl+J', keywords: 'ai rewrite viet lai', act: () => openDocAiPreviewModal({ task: 'rewrite', selectedText: '', file, mountEl }) },
      { label: '✨ Gemini AI: Tóm tắt ngắn gọn đoạn chọn', group: 'Docs AI', icon: 'ai', keywords: 'ai summarize tom tat', act: () => openDocAiPreviewModal({ task: 'summarize', selectedText: '', file, mountEl }) },
      { label: '✨ Gemini AI: Sửa lỗi chính tả & ngữ pháp', group: 'Docs AI', icon: 'ai', keywords: 'ai grammar chinh ta', act: () => openDocAiPreviewModal({ task: 'grammar', selectedText: '', file, mountEl }) },
      { label: '✨ Gemini AI: Dịch nhanh Anh ↔ Việt', group: 'Docs AI', icon: 'ai', keywords: 'ai translate dich', act: () => openDocAiPreviewModal({ task: 'translate', selectedText: '', file, mountEl }) },
      { label: '✨ Gemini AI: Chuyển mô tả sang khối LaTeX', group: 'Docs AI', icon: 'latex', keywords: 'ai latex cong thuc', act: () => openDocAiPreviewModal({ task: 'latex', selectedText: '', file, mountEl }) },
      { label: 'Chèn khối công thức toán học LaTeX', group: 'Docs', icon: 'latex', shortcut: 'Ctrl+M', keywords: 'latex math toan cong thuc', act: () => runAction('insertLatex', file, mountEl) },
      { label: 'Bật / Tắt Focus / Typewriter Mode', group: 'Docs', icon: 'typewriter', shortcut: 'Ctrl+Shift+F', keywords: 'typewriter focus tap trung', act: () => runAction('toggleTypewriter', file, mountEl) },
      { label: 'Bật / Tắt Sidebar Mục lục tự động (Outline)', group: 'Docs', icon: 'outline', shortcut: 'Ctrl+Shift+O', keywords: 'outline muc luc', act: () => runAction('toggleOutline', file, mountEl) },
      { label: 'Chèn Bảng mục lục tự động (Auto TOC) vào trang', group: 'Docs', icon: 'toc', keywords: 'toc muc luc', act: () => runAction('autoToc', file, mountEl) },
      { label: 'Chèn bảng biểu mới', group: 'Docs', icon: 'table', keywords: 'table bang', act: () => runAction('insertTable', file, mountEl) },
      { label: 'Tìm kiếm & Thay thế văn bản', group: 'Docs', icon: 'replace', shortcut: 'Ctrl+F', keywords: 'find replace tim', act: () => runAction('toggleFind', file, mountEl) },
      { label: 'Xuất tệp Microsoft Word (.doc)', group: 'Xuất tệp', icon: 'wordBadge', keywords: 'export doc word', act: () => runAction('exportDoc', file, mountEl) }
    ];
  }

  window.OfficeWord = {
    render,
    mountRibbon,
    undo,
    redo,
    getZoom: (file) => getDocState(file).zoom,
    setZoom: (z, file, mountEl) => {
      const st = getDocState(file);
      st.zoom = Math.max(50, Math.min(200, z));
      if (mountEl) {
        const zWrap = mountEl.querySelector('.word-paper-zoom');
        if (zWrap && st.viewMode === 'page') zWrap.style.transform = `scale(${st.zoom / 100})`;
        const rTrack = mountEl.querySelector('.word-ruler-track');
        if (rTrack) rTrack.style.transform = `scaleX(${st.zoom / 100})`;
      } else {
        A().render();
      }
    },
    isTypewriter: (file) => getDocState(file).typewriterMode,
    updateStatsBar,
    buildPrintStage,
    handleShortcut,
    runAction,
    openDocAiPreviewModal,
    getCommands
  };
})();
