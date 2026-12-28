/* ============================================================================
   Gehihi Office PC v7.0 — Full PC Clipboard, Rich Paste & History Engine
   - System clipboard bridge (Native Android ClipboardManager + Web Clipboard API)
   - Rich HTML sanitizer: Keep Source Formatting / Merge Formatting / Plain Text
   - Direct Image Paste (screenshots & copied images) for Docs & Slides
   - Word-style Floating "Paste Options" pill right after pasting
   - 20-item Clipboard History Drawer with Pin & Search (Ctrl+Shift+H)
   - Shared Slides multi-element clipboard & element Style Painter
   ============================================================================ */
(function () {
  'use strict';

  const S = () => window.OfficeStorage;
  const A = () => window.OfficeApp;
  const HIST_KEY = 'gehihi_clip_hist_v7';
  const MAX_HIST = 20;

  let history = loadHistory();
  let slideClip = null;      // { elements: [...], fromSlideId, fromFileId, ts }
  let slideStyleClip = null; // { fill, fillGrad, stroke, strokeWidth, strokeStyle, radius, shadow, opacity, fontFamily, fontSize, color, bold, italic, underline, align }
  let pastePillEl = null;
  let pastePillOutside = null;
  let drawerEl = null;

  function loadHistory() {
    try {
      const raw = localStorage.getItem(HIST_KEY);
      const arr = raw ? JSON.parse(raw) : [];
      return Array.isArray(arr) ? arr.slice(0, MAX_HIST) : [];
    } catch (_) {
      return [];
    }
  }

  function saveHistory() {
    try {
      // Avoid blowing up localStorage with huge raw image payloads
      const slim = history.slice(0, MAX_HIST).map((it) => {
        if (it.imageSrc && it.imageSrc.length > 320000) {
          return { ...it, imageSrc: '', _memOnlyImage: true };
        }
        return it;
      });
      localStorage.setItem(HIST_KEY, JSON.stringify(slim));
    } catch (_) {
      // ignore quota
    }
  }

  function recordHistory(entry) {
    if (!entry) return;
    const text = String(entry.text || '').trim();
    const html = String(entry.html || '').trim();
    const imageSrc = entry.imageSrc || '';
    const slideEls = Array.isArray(entry.slideEls) && entry.slideEls.length ? entry.slideEls : null;
    if (!text && !html && !imageSrc && !slideEls) return;

    const kind = slideEls ? 'slide-els' : imageSrc ? 'image' : (html && html !== text ? 'html' : 'text');
    const sig = kind + '::' + (slideEls ? JSON.stringify(slideEls).slice(0, 240) : imageSrc ? imageSrc.slice(0, 120) : (html || text).slice(0, 240));

    const existingIdx = history.findIndex((h) => h.sig === sig);
    let pinned = false;
    if (existingIdx >= 0) {
      pinned = !!history[existingIdx].pinned;
      history.splice(existingIdx, 1);
    }
    history.unshift({
      id: S() ? S().uid('clip') : ('clip_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6)),
      kind,
      text: entry.text || '',
      html: entry.html || '',
      imageSrc,
      slideEls,
      source: entry.source || '',
      pinned,
      sig,
      ts: Date.now()
    });

    // Keep pinned items + newest unpinned up to MAX_HIST
    const pinnedItems = history.filter((x) => x.pinned);
    const unpinned = history.filter((x) => !x.pinned).slice(0, Math.max(4, MAX_HIST - pinnedItems.length));
    history = [...pinnedItems, ...unpinned].sort((a, b) => (Number(!!b.pinned) - Number(!!a.pinned)) || (b.ts - a.ts));
    saveHistory();
    if (drawerEl) refreshDrawerList();
  }

  async function writeRich({ text = '', html = '', slideEls = null, imageSrc = '', source = '' }) {
    recordHistory({ text, html, slideEls, imageSrc, source });
    if (slideEls) {
      slideClip = { elements: JSON.parse(JSON.stringify(slideEls)), ts: Date.now() };
    }
    const plain = String(text || '');
    const rich = String(html || '');
    if (S() && S().hasNative() && window.NativeOffice && window.NativeOffice.writeClipboardHtml) {
      try {
        window.NativeOffice.writeClipboardHtml(plain, rich);
        return true;
      } catch (_) {}
    }
    if (navigator.clipboard) {
      try {
        if (rich && typeof ClipboardItem === 'function' && navigator.clipboard.write) {
          const item = new ClipboardItem({
            'text/plain': new Blob([plain || rich.replace(/<[^>]+>/g, ' ')], { type: 'text/plain' }),
            'text/html': new Blob([rich], { type: 'text/html' })
          });
          await navigator.clipboard.write([item]);
          return true;
        }
        if (plain && navigator.clipboard.writeText) {
          await navigator.clipboard.writeText(plain);
          return true;
        }
      } catch (_) {}
    }
    return false;
  }

  async function readSystem() {
    // 1. Native Android ClipboardManager (supports HTML + Plain Text + Image content:// URIs)
    if (S() && S().hasNative() && window.NativeOffice && window.NativeOffice.readClipboardJson) {
      try {
        const raw = window.NativeOffice.readClipboardJson();
        if (raw) {
          const parsed = JSON.parse(raw);
          if (parsed && (parsed.text || parsed.html || parsed.imageDataUri)) {
            return {
              text: parsed.text || '',
              html: parsed.html || '',
              imageSrc: parsed.imageDataUri || ''
            };
          }
        }
      } catch (_) {}
    }
    // 2. Web Async Clipboard API
    if (navigator.clipboard) {
      try {
        if (navigator.clipboard.read) {
          const items = await navigator.clipboard.read();
          let text = '', html = '', imageSrc = '';
          for (const item of items) {
            const imgType = (item.types || []).find((t) => t.startsWith('image/'));
            if (imgType && !imageSrc) {
              const blob = await item.getType(imgType);
              imageSrc = await blobToCompressedDataUri(blob);
            }
            if ((item.types || []).includes('text/html') && !html) {
              html = await (await item.getType('text/html')).text();
            }
            if ((item.types || []).includes('text/plain') && !text) {
              text = await (await item.getType('text/plain')).text();
            }
          }
          if (text || html || imageSrc) return { text, html, imageSrc };
        }
      } catch (_) {}
      try {
        if (navigator.clipboard.readText) {
          const text = await navigator.clipboard.readText();
          if (text) return { text, html: '', imageSrc: '' };
        }
      } catch (_) {}
    }
    // 3. Fallback to most recent in-app history item
    const top = history[0];
    if (top) {
      return { text: top.text || '', html: top.html || '', imageSrc: top.imageSrc || '', slideEls: top.slideEls || null };
    }
    return { text: '', html: '', imageSrc: '' };
  }

  function blobToCompressedDataUri(blob) {
    return new Promise((resolve) => {
      const reader = new FileReader();
      reader.onload = () => {
        const rawUri = String(reader.result || '');
        if (!rawUri.startsWith('data:image/')) { resolve(''); return; }
        const img = new Image();
        img.onload = () => {
          const maxDim = 1600;
          let w = img.naturalWidth || 600, h = img.naturalHeight || 400;
          if (w <= maxDim && h <= maxDim && rawUri.length < 600000) { resolve(rawUri); return; }
          const scale = Math.min(1, maxDim / Math.max(w, h));
          const c = document.createElement('canvas');
          c.width = Math.max(1, Math.round(w * scale));
          c.height = Math.max(1, Math.round(h * scale));
          c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
          resolve(c.toDataURL('image/png'));
        };
        img.onerror = () => resolve(rawUri);
        img.src = rawUri;
      };
      reader.onerror = () => resolve('');
      reader.readAsDataURL(blob);
    });
  }

  async function extractFromPasteEvent(e) {
    const dt = e && e.clipboardData;
    if (!dt) return { text: '', html: '', imageSrc: '' };
    const text = dt.getData('text/plain') || '';
    const html = dt.getData('text/html') || '';
    let imageSrc = '';
    const items = Array.from(dt.items || []);
    const imgItem = items.find((it) => it.kind === 'file' && it.type && it.type.startsWith('image/'));
    if (imgItem) {
      const file = imgItem.getAsFile();
      if (file) imageSrc = await blobToCompressedDataUri(file);
    } else if (dt.files && dt.files.length) {
      const f = Array.from(dt.files).find((x) => x.type && x.type.startsWith('image/'));
      if (f) imageSrc = await blobToCompressedDataUri(f);
    }
    return { text, html, imageSrc };
  }

  /* ==================== RICH HTML SANITIZER (KEEP / MERGE / PLAIN) ==================== */
  const ALLOWED_TAGS = new Set([
    'P', 'DIV', 'SPAN', 'BR', 'HR',
    'H1', 'H2', 'H3', 'H4', 'H5', 'H6',
    'B', 'STRONG', 'I', 'EM', 'U', 'S', 'STRIKE', 'DEL', 'INS', 'SUB', 'SUP', 'MARK',
    'UL', 'OL', 'LI', 'BLOCKQUOTE', 'PRE', 'CODE',
    'TABLE', 'THEAD', 'TBODY', 'TFOOT', 'TR', 'TH', 'TD',
    'A', 'IMG'
  ]);
  const KEEP_STYLES = [
    'color', 'background-color', 'font-family', 'font-size', 'font-weight',
    'font-style', 'text-decoration', 'text-align', 'line-height', 'text-indent',
    'margin-left', 'padding-left', 'border', 'border-collapse', 'width', 'max-width'
  ];
  const MERGE_STYLES = ['text-align', 'text-indent'];

  function plainTextToHtml(text) {
    const esc = (s) => String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    const norm = String(text || '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
    if (!norm) return '';
    if (!norm.includes('\n')) return esc(norm);
    const paras = norm.split(/\n{2,}/);
    if (paras.length === 1) {
      return norm.split('\n').map(esc).join('<br>');
    }
    return paras.map((p) => `<p>${p.split('\n').map(esc).join('<br>')}</p>`).join('');
  }

  function sanitizeHtml(rawHtml, mode = 'keep') {
    if (!rawHtml) return '';
    if (mode === 'plain') {
      const tmp = document.createElement('div');
      tmp.innerHTML = rawHtml;
      tmp.querySelectorAll('script,style,meta,title,head').forEach((n) => n.remove());
      return plainTextToHtml(tmp.innerText || tmp.textContent || '');
    }

    const doc = new DOMParser().parseFromString(rawHtml, 'text/html');
    const body = doc.body;
    if (!body) return '';
    body.querySelectorAll('script,style,meta,link,title,head,iframe,object,embed,form,button,noscript,svg').forEach((n) => n.remove());

    const allowedStyles = mode === 'merge' ? MERGE_STYLES : KEEP_STYLES;

    function cleanNode(node) {
      if (node.nodeType === 3) {
        return document.createTextNode(node.nodeValue);
      }
      if (node.nodeType !== 1) return document.createDocumentFragment();
      const tag = node.tagName.toUpperCase();

      if (!ALLOWED_TAGS.has(tag)) {
        const frag = document.createDocumentFragment();
        Array.from(node.childNodes).forEach((c) => frag.appendChild(cleanNode(c)));
        return frag;
      }

      // Normalize <font> or useless empty wrapper spans
      const out = document.createElement(tag.toLowerCase());

      // Copy safe attributes
      if (tag === 'A') {
        const href = (node.getAttribute('href') || '').trim();
        if (href && !/^javascript:/i.test(href)) {
          out.setAttribute('href', href);
          out.setAttribute('target', '_blank');
          out.setAttribute('rel', 'noopener noreferrer');
        }
      } else if (tag === 'IMG') {
        const src = (node.getAttribute('src') || '').trim();
        if (!src || /^javascript:/i.test(src)) return document.createDocumentFragment();
        out.setAttribute('src', src);
        const alt = node.getAttribute('alt');
        if (alt) out.setAttribute('alt', alt);
        out.style.maxWidth = '100%';
        out.style.height = 'auto';
        return out;
      } else if (tag === 'TD' || tag === 'TH') {
        const cs = parseInt(node.getAttribute('colspan'), 10);
        const rs = parseInt(node.getAttribute('rowspan'), 10);
        if (cs > 1) out.setAttribute('colspan', String(cs));
        if (rs > 1) out.setAttribute('rowspan', String(rs));
      }

      // Preserve inline safe styles
      if (node.style && node.style.length) {
        allowedStyles.forEach((prop) => {
          const val = node.style.getPropertyValue(prop);
          if (!val) return;
          if (/expression|javascript|url\(/i.test(val)) return;
          // Strip white/transparent web backgrounds on merge or generic page copy
          if (prop === 'background-color' && /^(transparent|rgba\(0,\s*0,\s*0,\s*0\)|rgb\(255,\s*255,\s*255\)|#fff(fff)?)$/i.test(val.trim())) return;
          if (prop === 'color' && mode === 'merge') return;
          out.style.setProperty(prop, val);
        });
      }

      if (mode === 'merge') {
        // In merge mode, still keep bold/italic from inline styles on spans
        const fw = node.style && node.style.fontWeight;
        const fs = node.style && node.style.fontStyle;
        const td = node.style && (node.style.textDecorationLine || node.style.textDecoration || '');
        if (fw && (fw === 'bold' || Number(fw) >= 600)) out.style.fontWeight = 'bold';
        if (fs === 'italic') out.style.fontStyle = 'italic';
        if (/underline/.test(td)) out.style.textDecoration = 'underline';
        if (/line-through/.test(td)) out.style.textDecoration = 'line-through';
      }

      Array.from(node.childNodes).forEach((c) => out.appendChild(cleanNode(c)));

      // Unwrap bare <span> with no attributes/styles
      if (tag === 'SPAN' && !out.getAttribute('style') && !out.attributes.length) {
        const frag = document.createDocumentFragment();
        while (out.firstChild) frag.appendChild(out.firstChild);
        return frag;
      }
      return out;
    }

    const holder = document.createElement('div');
    Array.from(body.childNodes).forEach((c) => holder.appendChild(cleanNode(c)));
    return holder.innerHTML.trim();
  }

  /* ==================== FLOATING WORD PASTE OPTIONS PILL ==================== */
  function hidePasteOptionsPill() {
    if (pastePillEl) { pastePillEl.remove(); pastePillEl = null; }
    if (pastePillOutside) {
      document.removeEventListener('pointerdown', pastePillOutside, true);
      pastePillOutside = null;
    }
  }

  function showPasteOptionsPill({ anchorRect, currentMode = 'keep', onSwitchMode }) {
    hidePasteOptionsPill();
    const pill = document.createElement('div');
    pill.className = 'paste-opt-pill';
    pill.id = 'word-paste-options-pill';
    pill.innerHTML = `
      <span class="paste-opt-label">Dán:</span>
      <button type="button" class="paste-opt-btn ${currentMode === 'keep' ? 'active' : ''}" data-pm="keep" title="Giữ nguyên định dạng gốc">Giữ gốc</button>
      <button type="button" class="paste-opt-btn ${currentMode === 'merge' ? 'active' : ''}" data-pm="merge" title="Khớp phông & cỡ chữ tài liệu hiện tại">Khớp định dạng</button>
      <button type="button" class="paste-opt-btn ${currentMode === 'plain' ? 'active' : ''}" data-pm="plain" title="Chỉ giữ văn bản thuần (Ctrl+Shift+V)">Chỉ lấy chữ</button>
    `;
    document.body.appendChild(pill);
    pastePillEl = pill;

    const r = anchorRect || { left: window.innerWidth / 2 - 130, bottom: 220 };
    const pw = pill.offsetWidth || 280;
    const ph = pill.offsetHeight || 34;
    const left = Math.max(10, Math.min(window.innerWidth - pw - 10, (r.left || 200)));
    const top = Math.max(54, Math.min(window.innerHeight - ph - 40, (r.bottom || 220) + 6));
    pill.style.left = left + 'px';
    pill.style.top = top + 'px';

    pill.onpointerdown = (e) => e.preventDefault();
    pill.querySelectorAll('[data-pm]').forEach((btn) => {
      btn.onclick = () => {
        const mode = btn.dataset.pm;
        pill.querySelectorAll('[data-pm]').forEach((x) => x.classList.toggle('active', x.dataset.pm === mode));
        if (typeof onSwitchMode === 'function') onSwitchMode(mode);
      };
    });

    pastePillOutside = (e) => {
      if (pastePillEl && !pastePillEl.contains(e.target)) hidePasteOptionsPill();
    };
    setTimeout(() => {
      if (pastePillOutside) document.addEventListener('pointerdown', pastePillOutside, true);
    }, 60);
  }

  /* ==================== CLIPBOARD HISTORY DRAWER (Ctrl+Shift+H) ==================== */
  let drawerCtx = null;

  function closeHistoryDrawer() {
    if (drawerEl) { drawerEl.remove(); drawerEl = null; }
    drawerCtx = null;
  }

  function refreshDrawerList() {
    if (!drawerEl || !drawerCtx) return;
    const q = (drawerEl.querySelector('#clip-hist-search')?.value || '').trim().toLowerCase();
    const listEl = drawerEl.querySelector('#clip-hist-list');
    if (!listEl) return;

    const filtered = history.filter((it) => {
      if (!q) return true;
      return (it.text || '').toLowerCase().includes(q) || (it.source || '').toLowerCase().includes(q);
    });

    if (!filtered.length) {
      listEl.innerHTML = `<div style="text-align:center;padding:34px 14px;color:var(--text-muted);font-size:12.5px;">
        ${q ? 'Không tìm thấy mục nào phù hợp.' : 'Lịch sử bộ nhớ tạm đang trống.<br><span style="font-size:11.5px;opacity:.8;">Sao chép chữ, ảnh hoặc đối tượng Slide để lưu tại đây.</span>'}
      </div>`;
      return;
    }

    const kindLabels = { html: 'Định dạng', text: 'Văn bản', image: 'Hình ảnh', 'slide-els': 'Đối tượng Slide' };
    listEl.innerHTML = filtered.map((it) => {
      const previewText = it.kind === 'slide-els'
        ? `${(it.slideEls || []).length} đối tượng Slide${it.text ? ': ' + it.text : ''}`
        : (it.text || (it.kind === 'image' ? 'Hình ảnh đã sao chép' : 'Nội dung HTML'));
      const timeStr = new Date(it.ts).toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' });
      return `
        <div class="clip-item ${it.pinned ? 'pinned' : ''}" data-clip-paste="${it.id}">
          <div class="clip-item-top">
            <span class="clip-kind-badge">${kindLabels[it.kind] || 'Văn bản'}</span>
            <span style="font-size:10.5px;color:var(--text-muted);">${timeStr}${it.pinned ? ' • Đã ghim' : ''}</span>
          </div>
          ${it.imageSrc ? `<img class="clip-item-thumb" src="${it.imageSrc}" alt="">` : `<div class="clip-item-preview">${S().escHtml(previewText.slice(0, 260))}</div>`}
          <div class="clip-item-actions">
            <button type="button" class="btn btn-sm btn-primary" style="height:24px;font-size:11px;padding:0 8px;" data-clip-do-paste="${it.id}">Dán</button>
            ${it.kind === 'html' ? `<button type="button" class="btn btn-sm" style="height:24px;font-size:11px;padding:0 8px;" data-clip-do-plain="${it.id}">Chỉ chữ</button>` : ''}
            <button type="button" class="btn btn-sm" style="height:24px;font-size:11px;padding:0 7px;margin-left:auto;" data-clip-pin="${it.id}" title="${it.pinned ? 'Bỏ ghim' : 'Ghim mục này'}">${it.pinned ? 'Bỏ ghim' : 'Ghim'}</button>
            <button type="button" class="icon-act" style="width:24px;height:24px;" data-clip-del="${it.id}" title="Xóa">${window.icon('trash', 13)}</button>
          </div>
        </div>`;
    }).join('');

    listEl.querySelectorAll('[data-clip-do-paste]').forEach((b) => {
      b.onclick = (e) => {
        e.stopPropagation();
        const entry = history.find((x) => x.id === b.dataset.clipDoPaste);
        if (entry && drawerCtx && drawerCtx.onPasteEntry) drawerCtx.onPasteEntry(entry, 'keep');
        closeHistoryDrawer();
      };
    });
    listEl.querySelectorAll('[data-clip-do-plain]').forEach((b) => {
      b.onclick = (e) => {
        e.stopPropagation();
        const entry = history.find((x) => x.id === b.dataset.clipDoPlain);
        if (entry && drawerCtx && drawerCtx.onPasteEntry) drawerCtx.onPasteEntry(entry, 'plain');
        closeHistoryDrawer();
      };
    });
    listEl.querySelectorAll('[data-clip-pin]').forEach((b) => {
      b.onclick = (e) => {
        e.stopPropagation();
        const entry = history.find((x) => x.id === b.dataset.clipPin);
        if (entry) {
          entry.pinned = !entry.pinned;
          history.sort((a, b2) => (Number(!!b2.pinned) - Number(!!a.pinned)) || (b2.ts - a.ts));
          saveHistory();
          refreshDrawerList();
        }
      };
    });
    listEl.querySelectorAll('[data-clip-del]').forEach((b) => {
      b.onclick = (e) => {
        e.stopPropagation();
        history = history.filter((x) => x.id !== b.dataset.clipDel);
        saveHistory();
        refreshDrawerList();
      };
    });
    listEl.querySelectorAll('[data-clip-paste]').forEach((card) => {
      card.onclick = () => {
        const entry = history.find((x) => x.id === card.dataset.clipPaste);
        if (entry && drawerCtx && drawerCtx.onPasteEntry) drawerCtx.onPasteEntry(entry, 'keep');
        closeHistoryDrawer();
      };
    });
  }

  function toggleHistoryDrawer(ctx) {
    if (drawerEl) { closeHistoryDrawer(); return; }
    drawerCtx = ctx || {};
    const d = document.createElement('aside');
    d.className = 'clip-hist-drawer';
    d.id = 'clip-hist-drawer';
    d.innerHTML = `
      <div class="clip-hist-head">
        <span style="display:inline-flex;align-items:center;gap:7px;">${window.icon('clipboardHist', 16)} Lịch sử bộ nhớ tạm (${history.length})</span>
        <button type="button" class="icon-act" id="clip-hist-close" title="Đóng (Esc)">${window.icon('close', 15)}</button>
      </div>
      <div class="clip-hist-tools">
        <input type="text" id="clip-hist-search" placeholder="Tìm trong lịch sử copy...">
        <button type="button" class="btn btn-sm" id="clip-hist-clear" title="Xóa các mục chưa ghim">Dọn sạch</button>
      </div>
      <div class="clip-hist-list" id="clip-hist-list"></div>
    `;
    document.body.appendChild(d);
    drawerEl = d;
    d.querySelector('#clip-hist-close').onclick = closeHistoryDrawer;
    d.querySelector('#clip-hist-search').oninput = refreshDrawerList;
    d.querySelector('#clip-hist-clear').onclick = () => {
      history = history.filter((x) => x.pinned);
      saveHistory();
      refreshDrawerList();
      if (A()) A().toast('Đã dọn các mục bộ nhớ tạm chưa ghim.');
    };
    refreshDrawerList();
    setTimeout(() => d.querySelector('#clip-hist-search')?.focus(), 40);
  }

  window.OfficeClipboard = {
    writeRich,
    readSystem,
    extractFromPasteEvent,
    recordHistory,
    getHistory: () => history.slice(),
    sanitizeHtml,
    plainTextToHtml,
    showPasteOptionsPill,
    hidePasteOptionsPill,
    toggleHistoryDrawer,
    closeHistoryDrawer,
    isDrawerOpen: () => !!drawerEl,
    setSlideClip: (els) => { slideClip = els && els.length ? { elements: JSON.parse(JSON.stringify(els)), ts: Date.now() } : null; },
    getSlideClip: () => slideClip,
    setSlideStyleClip: (st) => { slideStyleClip = st ? { ...st } : null; },
    getSlideStyleClip: () => slideStyleClip
  };
})();
