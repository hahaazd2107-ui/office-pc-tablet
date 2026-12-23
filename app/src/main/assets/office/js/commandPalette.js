/* ============================================================================
   Gehihi Office PC v5.0 — Desktop Command Palette (Ctrl + K)
   Vietnamese diacritic-insensitive search, arrow navigation & shortcut badges
   ============================================================================ */
(function () {
  let overlayEl = null;
  let selectedIdx = 0;

  function norm(s) {
    return String(s || '')
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd');
  }

  function esc(s) {
    return window.OfficeStorage.escHtml(s);
  }

  function isOpen() {
    return !!overlayEl;
  }

  function close() {
    if (overlayEl) {
      overlayEl.remove();
      overlayEl = null;
    }
  }

  function toggle(getCommandsFn) {
    if (isOpen()) { close(); return; }
    open(getCommandsFn);
  }

  function open(getCommandsFn) {
    close();
    const allCommands = typeof getCommandsFn === 'function' ? getCommandsFn() : [];
    let filtered = allCommands.slice();
    selectedIdx = 0;

    const ov = document.createElement('div');
    ov.className = 'cmd-palette-backdrop';
    ov.id = 'cmd-palette-overlay';
    ov.innerHTML = `
      <div class="cmd-palette-box" role="dialog" aria-label="Command Palette">
        <div class="cmd-palette-head">
          ${window.icon('cmd', 19)}
          <input id="cmd-palette-input" type="text" placeholder="Gõ lệnh nhanh (VD: Split View, AI, LaTeX, Typewriter, PDF, Bút mực...)" autocomplete="off">
          <kbd class="kbd-chip">ESC</kbd>
        </div>
        <div class="cmd-palette-list" id="cmd-palette-list"></div>
        <div class="cmd-palette-foot">
          <span><kbd class="kbd-chip">↑</kbd> <kbd class="kbd-chip">↓</kbd> Di chuyển</span>
          <span><kbd class="kbd-chip">Enter</kbd> Thực thi</span>
          <span><kbd class="kbd-chip">Ctrl + K</kbd> Mở nhanh mọi lúc</span>
        </div>
      </div>
    `;
    document.body.appendChild(ov);
    overlayEl = ov;

    const inp = ov.querySelector('#cmd-palette-input');
    const listEl = ov.querySelector('#cmd-palette-list');

    const renderList = () => {
      if (!filtered.length) {
        listEl.innerHTML = '<div style="padding:26px;text-align:center;color:var(--text-muted);font-size:13px;">Không tìm thấy lệnh nào khớp từ khóa.</div>';
        return;
      }
      selectedIdx = Math.max(0, Math.min(filtered.length - 1, selectedIdx));
      listEl.innerHTML = filtered.map((cmd, idx) => `
        <button type="button" class="cmd-palette-item ${idx === selectedIdx ? 'active' : ''}" data-cp-idx="${idx}">
          <span class="cp-icon">${window.icon(cmd.icon || 'sparkle', 17)}</span>
          <span class="cp-label">${esc(cmd.label)}</span>
          <span class="cp-group">${esc(cmd.group || '')}</span>
          ${cmd.shortcut ? `<kbd class="kbd-chip">${esc(cmd.shortcut)}</kbd>` : ''}
        </button>
      `).join('');

      listEl.querySelectorAll('[data-cp-idx]').forEach((b) => {
        b.onmouseenter = () => {
          selectedIdx = Number(b.dataset.cpIdx);
          listEl.querySelectorAll('.cmd-palette-item').forEach((el, i) => el.classList.toggle('active', i === selectedIdx));
        };
        b.onclick = () => {
          const item = filtered[Number(b.dataset.cpIdx)];
          close();
          if (item && item.act) item.act();
        };
      });

      const activeItem = listEl.querySelector('.cmd-palette-item.active');
      if (activeItem) activeItem.scrollIntoView({ block: 'nearest' });
    };

    inp.oninput = () => {
      const q = norm(inp.value.trim());
      filtered = !q
        ? allCommands.slice()
        : allCommands.filter((c) => norm(c.label + ' ' + (c.group || '') + ' ' + (c.keywords || '') + ' ' + (c.shortcut || '')).includes(q));
      selectedIdx = 0;
      renderList();
    };

    inp.onkeydown = (e) => {
      if (e.key === 'ArrowDown') {
        e.preventDefault();
        if (filtered.length) { selectedIdx = (selectedIdx + 1) % filtered.length; renderList(); }
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        if (filtered.length) { selectedIdx = (selectedIdx - 1 + filtered.length) % filtered.length; renderList(); }
      } else if (e.key === 'Enter') {
        e.preventDefault();
        const item = filtered[selectedIdx];
        close();
        if (item && item.act) item.act();
      } else if (e.key === 'Escape') {
        e.preventDefault();
        close();
      }
    };

    ov.onclick = (e) => { if (e.target === ov) close(); };
    renderList();
    setTimeout(() => inp.focus(), 20);
  }

  window.OfficeCommandPalette = {
    open,
    close,
    toggle,
    isOpen
  };
})();
