/* ============================================================================
   Office PC Suite v3.0 — Main Shell, 4 Themes, Focus Mode, Version History & PIN
   ============================================================================ */
(function () {
  const S = () => window.OfficeStorage;

  let ws = S().loadWorkspace();
  let saveTimer = null;
  let backstageOpen = false;
  let backstageTab = 'info';
  let focusMode = false;
  let activeModalEl = null;
  let activeCtxEl = null;
  const unlockedSessionIds = new Set();

  function activeFile() {
    if (ws.activeTab === 'hub') return null;
    const f = ws.files.find((x) => x.id === ws.activeTab && !x.isTrashed);
    if (!f) { ws.activeTab = 'hub'; return null; }
    return f;
  }

  function setStatusText(text) {
    const el = document.getElementById('autosave-text');
    if (el) el.textContent = text;
  }

  function scheduleSave() {
    setStatusText('Đang lưu...');
    clearTimeout(saveTimer);
    saveTimer = setTimeout(() => {
      const ok = S().saveWorkspace(ws);
      setStatusText(ok ? 'Đã lưu' : 'Lỗi lưu');
    }, 320);
  }

  function flushSave() {
    clearTimeout(saveTimer);
    const ok = S().saveWorkspace(ws);
    setStatusText(ok ? 'Đã lưu' : 'Lỗi lưu');
    return ok;
  }
  window.__flushAutoSave = flushSave;

  function toast(msg) {
    if (S().hasNative()) { window.NativeOffice.showToast(msg); return; }
    const old = document.querySelector('.toast');
    if (old) old.remove();
    const el = document.createElement('div');
    el.className = 'toast'; el.textContent = msg;
    document.body.appendChild(el);
    setTimeout(() => el.remove(), 2600);
  }

  function updateThemeAccent(file) {
    document.body.classList.remove('mode-hub', 'mode-word', 'mode-ppt', 'ui-light', 'ui-dark', 'ui-colorful', 'ui-sepia');
    const uiTheme = ws.uiTheme || 'colorful';
    document.body.classList.add('ui-' + uiTheme);

    let statusHex = '#0F6CBD';
    if (!file) document.body.classList.add('mode-hub');
    else if (file.type === 'word') { document.body.classList.add('mode-word'); statusHex = '#185ABD'; }
    else { document.body.classList.add('mode-ppt'); statusHex = '#C43E1C'; }

    if (uiTheme === 'dark') statusHex = '#14171D';
    else if (uiTheme === 'light') statusHex = '#D9E4F2';
    else if (uiTheme === 'sepia') statusHex = '#5C432B';

    if (S().hasNative() && window.NativeOffice.setStatusBarColor) {
      window.NativeOffice.setStatusBarColor(statusHex);
    }
  }

  function setUiTheme(themeId) {
    ws.uiTheme = themeId;
    scheduleSave();
    render();
    const info = S().UI_THEMES.find((t) => t.id === themeId);
    if (info) toast('Giao diện: ' + info.label);
  }

  function toggleFocusMode(forceVal) {
    focusMode = typeof forceVal === 'boolean' ? forceVal : !focusMode;
    document.body.classList.toggle('focus-mode', focusMode);
    const oldPill = document.getElementById('focus-exit-pill');
    if (oldPill) oldPill.remove();
    if (focusMode) {
      const btn = document.createElement('button');
      btn.id = 'focus-exit-pill';
      btn.className = 'focus-exit-pill';
      btn.innerHTML = `${window.icon('focus', 14)} Thoát chế độ tập trung`;
      btn.onclick = () => toggleFocusMode(false);
      document.body.appendChild(btn);
    }
    const f = activeFile();
    if (f && f.type === 'ppt') setTimeout(() => window.OfficePPT.fitStage(f), 50);
  }

  function promptThemePicker() {
    showModal({
      title: 'Chọn chủ đề giao diện Office PC',
      hideConfirm: true,
      body: `<div style="display:flex;flex-direction:column;gap:8px;">
        ${S().UI_THEMES.map((t) => `
          <button class="quick-card" data-pick-ui="${t.id}" style="border-color:${ws.uiTheme === t.id ? 'var(--accent)' : 'var(--border-light)'};">
            ${window.icon(t.id === 'dark' ? 'moon' : 'theme', 24)}
            <div class="quick-card-text"><strong>${t.label} ${ws.uiTheme === t.id ? '✓' : ''}</strong><span>${t.desc}</span></div>
          </button>`).join('')}
      </div>`,
      onOpen: (box, close) => {
        box.querySelectorAll('[data-pick-ui]').forEach((b) => {
          b.onclick = () => { setUiTheme(b.dataset.pickUi); close(); };
        });
      }
    });
  }

  /* ==================== TITLEBAR & STATUSBAR ==================== */
  function renderTitlebar(file) {
    const bar = document.getElementById('titlebar');
    const openTabFiles = ws.openTabs.map((id) => ws.files.find((f) => f.id === id && !f.isTrashed)).filter(Boolean);

    bar.innerHTML = `
      <div class="app-brand" id="tb-brand" title="Office PC v3.0">
        ${window.icon('hub', 20)}<span>Office PC</span>
      </div>
      <div class="qat">
        <button class="qat-btn" id="qat-save" title="Lưu ngay (Ctrl+S)">${window.icon('save', 16)}</button>
        <button class="qat-btn" id="qat-undo" title="Hoàn tác" ${file ? '' : 'disabled'}>${window.icon('undo', 16)}</button>
        <button class="qat-btn" id="qat-redo" title="Làm lại" ${file ? '' : 'disabled'}>${window.icon('redo', 16)}</button>
        <button class="qat-btn" id="qat-pdf" title="Xuất PDF / In" ${file ? '' : 'disabled'}>${window.icon('pdf', 16)}</button>
      </div>
      <div class="doc-tabs">
        <div class="doc-tab hub-tab ${ws.activeTab === 'hub' ? 'active' : ''}" data-tab="hub">${window.icon('folderLine', 14)}<span>Quản lý tệp</span></div>
        ${openTabFiles.map((f) => `
          <div class="doc-tab ${ws.activeTab === f.id ? 'active' : ''}" data-tab="${f.id}" title="${S().escHtml(f.title)}">
            ${window.icon(f.type === 'word' ? 'wordBadge' : 'pptBadge', 15)}
            <span class="doc-tab-title">${S().escHtml(f.title)}</span>
            <button class="doc-tab-close" data-close-tab="${f.id}">${window.icon('close', 11)}</button>
          </div>`).join('')}
      </div>
      <div class="titlebar-right">
        <div class="cmd-search-wrap">${window.icon('search', 13)}<input id="cmd-search-inp" type="text" placeholder="Tìm nhanh tính năng..."></div>
        <button class="qat-btn" id="tb-theme-btn" title="Đổi giao diện (Sáng / Tối / Màu sắc / Giấy ấm)">${window.icon(ws.uiTheme === 'dark' ? 'moon' : 'theme', 17)}</button>
        ${file ? `<button class="qat-btn" id="tb-focus-btn" title="Chế độ tập trung">${window.icon('focus', 16)}</button>` : ''}
        <div class="autosave-pill"><span class="autosave-dot"></span><span id="autosave-text">Đã lưu</span></div>
      </div>`;

    bar.querySelector('#tb-brand').onclick = () => { ws.activeTab = 'hub'; scheduleSave(); render(); };
    bar.querySelector('#qat-save').onclick = () => { flushSave(); toast('Đã lưu toàn bộ tài liệu.'); };
    bar.querySelector('#qat-undo').onclick = () => { if (!file) return; if (file.type === 'word') window.OfficeWord.undo(file); else window.OfficePPT.undo(file); };
    bar.querySelector('#qat-redo').onclick = () => { if (!file) return; if (file.type === 'word') window.OfficeWord.redo(file); else window.OfficePPT.redo(file); };
    bar.querySelector('#qat-pdf').onclick = () => { if (file) printDocById(file.id); };
    bar.querySelector('#tb-theme-btn').onclick = promptThemePicker;
    const fb = bar.querySelector('#tb-focus-btn'); if (fb) fb.onclick = () => toggleFocusMode(true);

    bar.querySelectorAll('[data-tab]').forEach((t) => { t.onclick = () => { ws.activeTab = t.dataset.tab; scheduleSave(); render(); }; });
    bar.querySelectorAll('[data-close-tab]').forEach((b) => { b.onclick = (e) => { e.stopPropagation(); closeTab(b.dataset.closeTab); }; });
    const cs = bar.querySelector('#cmd-search-inp');
    cs.oninput = () => showCommandDropdown(cs.value, file);
    cs.onfocus = () => { if (cs.value.trim()) showCommandDropdown(cs.value, file); };
  }

  function showCommandDropdown(query, file) {
    const old = document.getElementById('cmd-dropdown');
    if (old) old.remove();
    const q = query.trim().toLowerCase();
    if (!q) return;

    const allCmds = [
      { label: 'Về trang Quản lý tệp (Hub)', group: 'Chung', act: () => { ws.activeTab = 'hub'; render(); } },
      { label: 'Đổi chủ đề giao diện (Dark Mode / Sáng / Sepia)', group: 'Giao diện', act: promptThemePicker },
      { label: 'Bật Chế độ Tập trung (Toàn màn hình)', group: 'Giao diện', act: () => toggleFocusMode(true) },
      { label: 'Tạo tài liệu Word mới', group: 'Tạo mới', act: () => createFromTemplate('w-blank', null) },
      { label: 'Tạo bài trình chiếu PowerPoint mới', group: 'Tạo mới', act: () => createFromTemplate('p-blank', null) },
      { label: 'Mở menu Tệp (Backstage)', group: 'Chung', act: () => openBackstage() },
      { label: 'Sao lưu toàn bộ dữ liệu (.pcoffice)', group: 'An toàn', act: () => exportWorkspaceBackup() },
      ...(file && file.type === 'word' ? window.OfficeWord.commands.map((c) => ({ label: c.label, group: c.group, act: () => c.act(file) })) : []),
      ...(file && file.type === 'ppt' ? window.OfficePPT.commands.map((c) => ({ label: c.label, group: c.group, act: () => c.act(file) })) : [])
    ].filter((c) => c.label.toLowerCase().includes(q) || c.group.toLowerCase().includes(q));

    const dd = document.createElement('div');
    dd.className = 'cmd-dropdown'; dd.id = 'cmd-dropdown';
    dd.innerHTML = allCmds.length
      ? allCmds.map((c, i) => `<button class="cmd-item" data-cmd-i="${i}"><span>${S().escHtml(c.label)}</span><small>${c.group}</small></button>`).join('')
      : '<div style="padding:12px;color:var(--text-muted);font-size:12px;">Không tìm thấy tính năng phù hợp.</div>';
    document.body.appendChild(dd);
    dd.querySelectorAll('[data-cmd-i]').forEach((b) => {
      b.onclick = () => { const it = allCmds[Number(b.dataset.cmdI)]; dd.remove(); document.getElementById('cmd-search-inp').value = ''; if (it) it.act(); };
    });
    setTimeout(() => {
      const close = (ev) => { if (!dd.contains(ev.target) && ev.target.id !== 'cmd-search-inp') { dd.remove(); document.removeEventListener('pointerdown', close); } };
      document.addEventListener('pointerdown', close);
    }, 10);
  }

  function renderStatusbar(file) {
    const sb = document.getElementById('statusbar');
    if (!file) {
      const cnt = ws.files.filter((f) => !f.isTrashed).length;
      const fld = ws.folders.filter((f) => !f.isTrashed).length;
      sb.innerHTML = `<div class="status-left"><span>Office PC 3.0 (Offline)</span><span>•</span><span>${fld} thư mục, ${cnt} tệp</span></div><div class="status-right"><button class="status-btn" id="sb-theme-quick">${window.icon('theme', 12)} Giao diện</button></div>`;
      sb.querySelector('#sb-theme-quick').onclick = promptThemePicker;
      return;
    }

    const z = file.type === 'word' ? window.OfficeWord.state.zoom : window.OfficePPT.state.zoom;
    const modes = file.type === 'word'
      ? `<button class="status-btn ${window.OfficeWord.state.viewMode === 'page' ? 'active' : ''}" id="sb-m-page">${window.icon('pageMode', 13)} Trang</button>
         <button class="status-btn ${window.OfficeWord.state.viewMode === 'web' ? 'active' : ''}" id="sb-m-web">${window.icon('webMode', 13)} Web</button>
         <button class="status-btn ${window.OfficeWord.state.viewMode === 'read' ? 'active' : ''}" id="sb-m-read">${window.icon('readMode', 13)} Đọc</button>`
      : `<button class="status-btn ${window.OfficePPT.state.sorterMode ? 'active' : ''}" id="sb-m-sort">${window.icon('sorter', 13)} Sắp xếp</button>
         <button class="status-btn" id="sb-m-play">${window.icon('play', 12)} Trình chiếu</button>`;

    sb.innerHTML = `<div class="status-left" id="status-stats-left"></div><div class="status-right">${modes}<button class="status-btn" id="sb-zoom-minus">−</button><input type="range" class="zoom-slider" id="sb-zoom-slider" min="50" max="200" step="5" value="${z}"><button class="status-btn" id="sb-zoom-plus">+</button><button class="status-btn" id="sb-zoom-reset">${z}%</button></div>`;

    const setZ = (val) => {
      const nv = Math.max(50, Math.min(200, val));
      if (file.type === 'word') window.OfficeWord.setZoom(nv, file);
      else { window.OfficePPT.setZoom(nv, file); sb.querySelector('#sb-zoom-reset').textContent = nv + '%'; sb.querySelector('#sb-zoom-slider').value = String(nv); }
    };
    sb.querySelector('#sb-zoom-minus').onclick = () => setZ(z - 10);
    sb.querySelector('#sb-zoom-plus').onclick = () => setZ(z + 10);
    sb.querySelector('#sb-zoom-reset').onclick = () => setZ(100);
    sb.querySelector('#sb-zoom-slider').oninput = (e) => setZ(Number(e.target.value));
    if (file.type === 'word') {
      sb.querySelector('#sb-m-page').onclick = () => { window.OfficeWord.state.viewMode = 'page'; render(); };
      sb.querySelector('#sb-m-web').onclick = () => { window.OfficeWord.state.viewMode = 'web'; render(); };
      sb.querySelector('#sb-m-read').onclick = () => { window.OfficeWord.state.viewMode = 'read'; render(); };
    } else {
      sb.querySelector('#sb-m-sort').onclick = () => window.OfficePPT.runAction('toggleSorter', file);
      sb.querySelector('#sb-m-play').onclick = () => window.OfficePPT.runAction('playCur', file);
    }
  }

  function render() {
    const file = activeFile();
    updateThemeAccent(file);
    renderTitlebar(file);
    renderStatusbar(file);
    const workspace = document.getElementById('workspace');
    if (!file) window.OfficeExplorer.render(workspace, ws);
    else if (file.type === 'word') window.OfficeWord.render(workspace, file);
    else window.OfficePPT.render(workspace, file);
  }

  /* ==================== VERSION HISTORY, PIN LOCK, TAGS & QUICK PREVIEW ==================== */
  function openVersionHistory(id) {
    const f = ws.files.find((x) => x.id === id);
    if (!f) return;
    if (!Array.isArray(f.versions)) f.versions = [];
    const renderBody = () => `
      <div style="display:flex;gap:8px;">
        <input id="vh-note" placeholder="Tên bản lưu (VD: Bản nháp 1, Bản đã duyệt...)" style="flex:1;padding:8px 10px;border:1px solid var(--border);border-radius:7px;background:var(--bg-surface);color:var(--text);">
        <button class="btn btn-primary" id="vh-save-now">Lưu mốc này</button>
      </div>
      <div style="display:flex;flex-direction:column;gap:8px;max-height:290px;overflow-y:auto;">
        ${f.versions.length ? f.versions.map((v, i) => `
          <div class="bs-card" style="margin:0;padding:10px 12px;display:flex;align-items:center;justify-content:space-between;gap:10px;">
            <div><strong style="font-size:13px;">${S().escHtml(v.label)}</strong><div style="font-size:11px;color:var(--text-muted);">${S().formatDate(v.savedAt)}</div></div>
            <div style="display:flex;gap:6px;">
              <button class="btn btn-sm btn-primary" data-vh-restore="${i}">Khôi phục</button>
              <button class="btn btn-sm btn-danger" data-vh-del="${i}">Xóa</button>
            </div>
          </div>`).join('') : '<div style="padding:18px;text-align:center;color:var(--text-muted);font-size:12.5px;">Chưa có bản lưu mốc nào. Hãy bấm "Lưu mốc này" trước khi chỉnh sửa lớn.</div>'}
      </div>`;

    showModal({
      title: `Lịch sử phiên bản — ${f.title}`,
      wide: true,
      hideConfirm: true,
      body: renderBody(),
      onOpen: (box, close) => {
        box.querySelector('#vh-save-now').onclick = () => {
          const label = (box.querySelector('#vh-note').value || '').trim() || `Phiên bản #${f.versions.length + 1}`;
          const snapshot = JSON.parse(JSON.stringify(f.type === 'word' ? f.wordData : f.pptData));
          f.versions.unshift({ id: S().uid('ver'), label, savedAt: Date.now(), snapshot });
          if (f.versions.length > 15) f.versions.pop();
          scheduleSave(); close(); openVersionHistory(id); toast('Đã lưu mốc phiên bản: ' + label);
        };
        box.querySelectorAll('[data-vh-restore]').forEach((b) => {
          b.onclick = () => {
            const v = f.versions[Number(b.dataset.vhRestore)];
            if (!v) return;
            if (f.type === 'word') f.wordData = JSON.parse(JSON.stringify(v.snapshot));
            else f.pptData = JSON.parse(JSON.stringify(v.snapshot));
            f.updatedAt = Date.now(); scheduleSave(); close(); render(); toast('Đã khôi phục phiên bản: ' + v.label);
          };
        });
        box.querySelectorAll('[data-vh-del]').forEach((b) => {
          b.onclick = () => { f.versions.splice(Number(b.dataset.vhDel), 1); scheduleSave(); close(); openVersionHistory(id); };
        });
      }
    });
  }

  function promptSetTag(id) {
    const f = ws.files.find((x) => x.id === id);
    if (!f) return;
    showModal({
      title: `Gắn thẻ màu cho "${f.title}"`,
      hideConfirm: true,
      body: `<div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button class="btn" data-tag-pick="">Không gắn thẻ</button>
        ${S().FILE_TAGS.map((t) => `<button class="btn" data-tag-pick="${t.id}" style="border-color:${t.color};color:${t.color};"><span class="tag-dot" style="background:${t.color};"></span>${t.label}</button>`).join('')}
      </div>`,
      onOpen: (box, close) => {
        box.querySelectorAll('[data-tag-pick]').forEach((b) => {
          b.onclick = () => { f.tag = b.dataset.tagPick || ''; scheduleSave(); close(); render(); };
        });
      }
    });
  }

  function promptSetPin(id) {
    const f = ws.files.find((x) => x.id === id);
    if (!f) return;
    showModal({
      title: f.pin ? 'Đổi hoặc Gỡ mật khẩu PIN' : 'Đặt mật khẩu khóa tệp (PIN)',
      body: `<div class="form-row"><label>Nhập mã PIN (để trống để gỡ khóa)</label><input id="pin-inp" type="password" inputmode="numeric" value="${S().escHtml(f.pin || '')}" placeholder="Ví dụ: 1234"></div>`,
      confirmText: 'Lưu khóa',
      onConfirm: () => {
        f.pin = (document.getElementById('pin-inp').value || '').trim();
        unlockedSessionIds.delete(f.id);
        scheduleSave(); render();
        toast(f.pin ? 'Đã bật khóa mật khẩu PIN cho tệp.' : 'Đã gỡ khóa mật khẩu PIN.');
      }
    });
  }

  function quickPreviewFile(id) {
    const f = ws.files.find((x) => x.id === id);
    if (!f) return;
    if (f.pin && !unlockedSessionIds.has(f.id)) { openFile(id); return; }
    let previewHtml = '';
    if (f.type === 'word') {
      previewHtml = `<div style="background:#FFFFFF;color:#111827;padding:18px;border-radius:8px;border:1px solid var(--border);max-height:55vh;overflow-y:auto;font-family:'Times New Roman',serif;font-size:13pt;line-height:1.5;">${(f.wordData && f.wordData.html) || ''}</div>`;
    } else {
      const sl = f.pptData && f.pptData.slides && f.pptData.slides[0];
      const dims = f.pptData && f.pptData.aspect === '4:3' ? { w: 960, h: 720 } : { w: 960, h: 540 };
      const scale = 560 / dims.w;
      previewHtml = sl ? `<div style="display:flex;justify-content:center;"><div style="width:560px;height:${Math.round(dims.h * scale)}px;position:relative;overflow:hidden;border-radius:6px;border:1px solid var(--border);background:${sl.bgGrad || sl.bg || '#FFF'};"><div style="width:${dims.w}px;height:${dims.h}px;transform:scale(${scale});transform-origin:top left;pointer-events:none;">${window.OfficePPT.renderSlideInner(sl, false)}</div></div></div><div style="text-align:center;font-size:12px;color:var(--text-muted);margin-top:8px;">Tổng cộng ${f.pptData.slides.length} slide</div>` : '';
    }
    showModal({
      title: `Xem nhanh: ${f.title}`,
      wide: true,
      body: previewHtml,
      confirmText: 'Mở để chỉnh sửa',
      onConfirm: () => openFile(f.id)
    });
  }

  /* ==================== BACKSTAGE ==================== */
  function openBackstage(tab = 'info') { backstageOpen = true; backstageTab = tab; renderBackstage(); }
  function closeBackstage() { backstageOpen = false; const old = document.getElementById('backstage-overlay'); if (old) old.remove(); }

  function renderBackstage() {
    const old = document.getElementById('backstage-overlay'); if (old) old.remove();
    if (!backstageOpen) return;
    const file = activeFile();

    let bodyHtml = '';
    if (backstageTab === 'info' && file) {
      const sz = S().formatBytes(S().estimateFileSize(file));
      bodyHtml = `
        <h2 class="bs-heading">Thông tin tài liệu</h2>
        <div class="bs-card">
          <div style="display:flex;align-items:center;gap:14px;margin-bottom:14px;">
            ${window.icon(file.type === 'word' ? 'wordBadge' : 'pptBadge', 46)}
            <div><div style="font-size:19px;font-weight:700;">${S().escHtml(file.title)}</div><div style="font-size:12.5px;color:var(--text-muted);">${file.type === 'word' ? 'Microsoft Word (.doc)' : 'Microsoft PowerPoint'} • ${sz}</div></div>
          </div>
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            <button class="btn" id="bs-rename">${window.icon('edit', 15)} Đổi tên</button>
            <button class="btn" id="bs-dup">${window.icon('copy', 15)} Nhân bản</button>
            <button class="btn" id="bs-tag">${window.icon('tag', 15)} Gắn thẻ màu</button>
            <button class="btn" id="bs-pin">${window.icon(file.pin ? 'unlock' : 'lock', 15)} ${file.pin ? 'Quản lý PIN' : 'Khóa PIN'}</button>
            <button class="btn" id="bs-ver">${window.icon('history', 15)} Lịch sử phiên bản (${(file.versions || []).length})</button>
          </div>
        </div>
        <div class="bs-card" style="font-size:13px;line-height:1.9;">
          <div><strong>Ngày tạo:</strong> ${S().formatDate(file.createdAt)}</div>
          <div><strong>Sửa gần nhất:</strong> ${S().formatDate(file.updatedAt)}</div>
          <div><strong>Phiên bản ứng dụng:</strong> Office PC v3.0.0 (100% Offline)</div>
        </div>`;
    } else if (backstageTab === 'export' && file) {
      bodyHtml = `<h2 class="bs-heading">Xuất tệp &amp; Chia sẻ</h2>
        <div class="bs-export-grid">
          <button class="quick-card" id="bs-exp-pdf">${window.icon('pdf', 32)}<div class="quick-card-text"><strong>Xuất PDF / In</strong><span>Bản in sắc nét chuẩn A4</span></div></button>
          ${file.type === 'word'
            ? `<button class="quick-card" id="bs-exp-doc">${window.icon('wordBadge', 32)}<div class="quick-card-text"><strong>Tệp Word (.doc)</strong><span>Mở được trên Word PC</span></div></button>
               <button class="quick-card" id="bs-exp-html">${window.icon('webMode', 32)}<div class="quick-card-text"><strong>Trang web (.html)</strong><span>Giữ nguyên bảng, ảnh, biểu đồ</span></div></button>
               <button class="quick-card" id="bs-exp-txt">${window.icon('pageMode', 32)}<div class="quick-card-text"><strong>Văn bản thuần (.txt)</strong><span>Chỉ lấy chữ</span></div></button>`
            : `<button class="quick-card" id="bs-exp-html">${window.icon('pptBadge', 32)}<div class="quick-card-text"><strong>Trình chiếu Web (.html)</strong><span>Chạy trực tiếp trên mọi trình duyệt</span></div></button>`}
          <button class="quick-card" id="bs-exp-share">${window.icon('share', 32)}<div class="quick-card-text"><strong>Chia sẻ ngay</strong><span>Gửi qua Zalo, Gmail, Drive...</span></div></button>
        </div>`;
    } else if (backstageTab === 'theme') {
      bodyHtml = `<h2 class="bs-heading">Chủ đề giao diện (Office 2024 Fluent)</h2>
        <div class="bs-export-grid">
          ${S().UI_THEMES.map((t) => `<button class="quick-card" data-bs-ui="${t.id}" style="border-color:${ws.uiTheme === t.id ? 'var(--accent)' : 'var(--border-light)'};">
            ${window.icon(t.id === 'dark' ? 'moon' : 'theme', 30)}
            <div class="quick-card-text"><strong>${t.label} ${ws.uiTheme === t.id ? '✓' : ''}</strong><span>${t.desc}</span></div>
          </button>`).join('')}
        </div>`;
    } else {
      bodyHtml = `<h2 class="bs-heading">Tạo tài liệu mới (14 mẫu PC)</h2>
        <div class="template-grid">${[...S().WORD_TEMPLATES, ...S().PPT_TEMPLATES].map((t) => `<button class="template-card" data-bs-tpl="${t.id}"><div class="template-info"><strong>${window.icon(t.type === 'word' ? 'wordBadge' : 'pptBadge', 16)} ${S().escHtml(t.name)}</strong><span>${S().escHtml(t.desc)}</span></div></button>`).join('')}</div>`;
    }

    const ov = document.createElement('div');
    ov.className = 'backstage-overlay'; ov.id = 'backstage-overlay';
    ov.innerHTML = `
      <nav class="backstage-rail">
        <button class="bs-back" id="bs-close">${window.icon('back', 18)}<span>Quay lại</span></button>
        <button class="bs-item" id="bs-go-hub">${window.icon('home', 17)}<span>Trang chủ / Tệp</span></button>
        <button class="bs-item ${backstageTab === 'new' ? 'active' : ''}" data-bs-tab="new">${window.icon('plus', 17)}<span>Tạo mới (14 mẫu)</span></button>
        <button class="bs-item" id="bs-import">${window.icon('import', 17)}<span>Mở tệp từ máy</span></button>
        <div class="bs-sep"></div>
        ${file ? `
          <button class="bs-item ${backstageTab === 'info' ? 'active' : ''}" data-bs-tab="info">${window.icon('info', 17)}<span>Thông tin &amp; PIN</span></button>
          <button class="bs-item" id="bs-save">${window.icon('save', 17)}<span>Lưu ngay</span></button>
          <button class="bs-item ${backstageTab === 'export' ? 'active' : ''}" data-bs-tab="export">${window.icon('export', 17)}<span>Xuất tệp &amp; Chia sẻ</span></button>
          <button class="bs-item" id="bs-print">${window.icon('pdf', 17)}<span>In / Xuất PDF</span></button>
          <div class="bs-sep"></div>
          <button class="bs-item" id="bs-close-doc">${window.icon('close', 17)}<span>Đóng tệp này</span></button>` : ''}
        <button class="bs-item ${backstageTab === 'theme' ? 'active' : ''}" data-bs-tab="theme">${window.icon('theme', 17)}<span>Giao diện &amp; Dark Mode</span></button>
        <button class="bs-item" id="bs-backup">${window.icon('folderLine', 17)}<span>Sao lưu (.pcoffice)</span></button>
      </nav>
      <main class="backstage-body">${bodyHtml}</main>`;
    document.body.appendChild(ov);

    ov.querySelector('#bs-close').onclick = closeBackstage;
    ov.querySelector('#bs-go-hub').onclick = () => { closeBackstage(); ws.activeTab = 'hub'; render(); };
    ov.querySelector('#bs-import').onclick = () => { closeBackstage(); importFromDevice(); };
    ov.querySelector('#bs-backup').onclick = () => exportWorkspaceBackup();
    ov.querySelectorAll('[data-bs-tab]').forEach((b) => { b.onclick = () => { backstageTab = b.dataset.bsTab; renderBackstage(); }; });
    ov.querySelectorAll('[data-bs-tpl]').forEach((b) => { b.onclick = () => { closeBackstage(); createFromTemplate(b.dataset.bsTpl, null); }; });
    ov.querySelectorAll('[data-bs-ui]').forEach((b) => { b.onclick = () => { setUiTheme(b.dataset.bsUi); renderBackstage(); }; });

    if (file) {
      const bind = (id, fn) => { const x = ov.querySelector(id); if (x) x.onclick = fn; };
      bind('#bs-save', () => { flushSave(); toast('Đã lưu tài liệu.'); });
      bind('#bs-print', () => { closeBackstage(); printDocById(file.id); });
      bind('#bs-close-doc', () => { closeBackstage(); closeTab(file.id); });
      bind('#bs-rename', () => { closeBackstage(); promptRenameFile(file.id); });
      bind('#bs-dup', () => { closeBackstage(); duplicateFile(file.id); });
      bind('#bs-tag', () => { closeBackstage(); promptSetTag(file.id); });
      bind('#bs-pin', () => { closeBackstage(); promptSetPin(file.id); });
      bind('#bs-ver', () => { closeBackstage(); openVersionHistory(file.id); });
      bind('#bs-exp-pdf', () => { closeBackstage(); printDocById(file.id); });
      bind('#bs-exp-doc', () => exportDocNative(file.id, 'doc'));
      bind('#bs-exp-html', () => exportDocNative(file.id, 'html'));
      bind('#bs-exp-txt', () => exportDocNative(file.id, 'txt'));
      bind('#bs-exp-share', () => shareDocById(file.id));
    }
  }

  /* ==================== CRUD, EXPORT & PDF ==================== */
  function openFile(id) {
    const f = ws.files.find((x) => x.id === id && !x.isTrashed);
    if (!f) return;
    if (f.pin && !unlockedSessionIds.has(f.id)) {
      showModal({
        title: `Mở khóa "${f.title}"`,
        body: '<div class="form-row"><label>Tệp này được bảo vệ bằng mật khẩu PIN</label><input id="unlock-pin" type="password" inputmode="numeric" placeholder="Nhập mã PIN..."></div>',
        confirmText: 'Mở khóa',
        onConfirm: () => {
          const v = (document.getElementById('unlock-pin').value || '').trim();
          if (v === f.pin) { unlockedSessionIds.add(f.id); openFile(id); }
          else toast('Sai mã PIN!');
        }
      });
      return;
    }
    if (!ws.openTabs.includes(id)) ws.openTabs.push(id);
    ws.activeTab = id;
    scheduleSave(); render();
  }

  function closeTab(id) {
    flushSave();
    ws.openTabs = ws.openTabs.filter((x) => x !== id);
    if (ws.activeTab === id) ws.activeTab = ws.openTabs.length ? ws.openTabs[ws.openTabs.length - 1] : 'hub';
    scheduleSave(); render();
  }

  function createFromTemplate(tplId, folderId) {
    const tpl = [...S().WORD_TEMPLATES, ...S().PPT_TEMPLATES].find((t) => t.id === tplId);
    if (!tpl) return;
    const now = Date.now();
    const doc = { id: S().uid(tpl.type === 'word' ? 'doc' : 'ppt'), title: tpl.name, type: tpl.type, folderId: folderId || null, tag: '', starred: false, isTrashed: false, pin: '', versions: [], createdAt: now, updatedAt: now };
    if (tpl.type === 'word') doc.wordData = tpl.create(); else doc.pptData = tpl.create();
    ws.files.unshift(doc); openFile(doc.id); toast(`Đã tạo "${doc.title}"`);
  }

  function showCreateDialog(folderId) {
    showModal({
      title: 'Tạo tài liệu Office mới', wide: true,
      body: `<div class="form-row"><label>Tên tài liệu</label><input id="new-doc-name" value="Tài liệu mới"></div>
        <div class="form-row"><label>Chọn loại &amp; mẫu (14 mẫu)</label>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;max-height:270px;overflow-y:auto;">
            ${[...S().WORD_TEMPLATES, ...S().PPT_TEMPLATES].map((t, i) => `
              <label style="display:flex;align-items:center;gap:8px;border:1px solid var(--border-light);padding:8px 10px;border-radius:7px;cursor:pointer;">
                <input type="radio" name="new-tpl" value="${t.id}" ${i === 0 ? 'checked' : ''}>
                ${window.icon(t.type === 'word' ? 'wordBadge' : 'pptBadge', 20)}
                <div><div style="font-weight:600;font-size:12.5px;">${S().escHtml(t.name)}</div><div style="font-size:10.5px;color:var(--text-muted);">${t.type === 'word' ? 'Word' : 'PowerPoint'}</div></div>
              </label>`).join('')}
          </div>
        </div>`,
      confirmText: 'Tạo ngay',
      onConfirm: () => {
        const checked = document.querySelector('input[name="new-tpl"]:checked');
        const name = (document.getElementById('new-doc-name').value || '').trim();
        createFromTemplate(checked ? checked.value : 'w-blank', folderId);
        if (name) { const f = activeFile(); if (f) { f.title = name; scheduleSave(); render(); } }
      }
    });
  }

  function promptNewFolder(parentId) {
    showModal({
      title: 'Tạo thư mục mới',
      body: '<div class="form-row"><label>Tên thư mục</label><input id="new-fld-inp" placeholder="Ví dụ: Tài liệu học tập"></div>',
      confirmText: 'Tạo thư mục',
      onConfirm: () => { const n = (document.getElementById('new-fld-inp').value || '').trim(); if (!n) return; ws.folders.push({ id: S().uid('fld'), name: n, parentId: parentId || null, createdAt: Date.now(), isTrashed: false }); scheduleSave(); render(); toast('Đã tạo thư mục "' + n + '"'); }
    });
  }

  function promptRenameFolder(id) {
    const f = ws.folders.find((x) => x.id === id); if (!f) return;
    showModal({ title: 'Đổi tên thư mục', body: `<div class="form-row"><label>Tên mới</label><input id="ren-fld-inp" value="${S().escHtml(f.name)}"></div>`, confirmText: 'Lưu', onConfirm: () => { const v = (document.getElementById('ren-fld-inp').value || '').trim(); if (v) { f.name = v; scheduleSave(); render(); } } });
  }
  function trashFolder(id) { const f = ws.folders.find((x) => x.id === id); if (!f) return; f.isTrashed = true; ws.files.forEach((d) => { if (d.folderId === id) d.isTrashed = true; }); scheduleSave(); render(); toast('Đã chuyển thư mục vào Thùng rác.'); }
  function restoreFolder(id) { const f = ws.folders.find((x) => x.id === id); if (f) { f.isTrashed = false; scheduleSave(); render(); } }
  function deleteFolderPermanently(id) { ws.folders = ws.folders.filter((x) => x.id !== id); ws.files = ws.files.filter((x) => x.folderId !== id); scheduleSave(); render(); }

  function promptRenameFile(id) {
    const f = ws.files.find((x) => x.id === id); if (!f) return;
    showModal({ title: 'Đổi tên tệp', body: `<div class="form-row"><label>Tên tệp mới</label><input id="ren-f-inp" value="${S().escHtml(f.title)}"></div>`, confirmText: 'Lưu', onConfirm: () => { const v = (document.getElementById('ren-f-inp').value || '').trim(); if (v) { f.title = v; f.updatedAt = Date.now(); scheduleSave(); render(); } } });
  }
  function duplicateFile(id) {
    const f = ws.files.find((x) => x.id === id); if (!f) return;
    const copy = JSON.parse(JSON.stringify(f)); copy.id = S().uid(f.type === 'word' ? 'doc' : 'ppt'); copy.title = f.title + ' (Bản sao)'; copy.createdAt = Date.now(); copy.updatedAt = Date.now();
    ws.files.unshift(copy); scheduleSave(); render(); toast('Đã nhân bản tệp.');
  }
  function toggleStar(id) { const f = ws.files.find((x) => x.id === id); if (f) { f.starred = !f.starred; scheduleSave(); render(); } }
  function promptMoveFiles(ids) {
    const folders = ws.folders.filter((f) => !f.isTrashed);
    showModal({
      title: `Di chuyển ${ids.length} tệp`,
      body: `<div class="form-row"><label>Chọn thư mục đích</label><select id="mv-dest"><option value="">(Thư mục gốc)</option>${folders.map((f) => `<option value="${f.id}">${S().escHtml(f.name)}</option>`).join('')}</select></div>`,
      confirmText: 'Di chuyển',
      onConfirm: () => { const dest = document.getElementById('mv-dest').value || null; ids.forEach((id) => { const d = ws.files.find((x) => x.id === id); if (d) d.folderId = dest; }); window.OfficeExplorer.state.selectedIds.clear(); scheduleSave(); render(); toast('Đã di chuyển tệp.'); }
    });
  }
  function trashFiles(ids) { ids.forEach((id) => { const f = ws.files.find((x) => x.id === id); if (f) f.isTrashed = true; ws.openTabs = ws.openTabs.filter((t) => t !== id); if (ws.activeTab === id) ws.activeTab = 'hub'; }); scheduleSave(); render(); toast(`Đã chuyển ${ids.length} tệp vào Thùng rác.`); }
  function restoreFile(id) { const f = ws.files.find((x) => x.id === id); if (f) { f.isTrashed = false; scheduleSave(); render(); } }
  function deleteFilePermanently(id, silent = false) { ws.files = ws.files.filter((x) => x.id !== id); ws.openTabs = ws.openTabs.filter((t) => t !== id); if (ws.activeTab === id) ws.activeTab = 'hub'; scheduleSave(); if (!silent) render(); }
  function emptyTrash() { if (!confirm('Xóa vĩnh viễn toàn bộ Thùng rác?')) return; ws.files = ws.files.filter((f) => !f.isTrashed); ws.folders = ws.folders.filter((f) => !f.isTrashed); scheduleSave(); render(); toast('Đã dọn sạch Thùng rác.'); }

  function safeName(title) { return (title || 'OfficeDocument').replace(/[\\/:*?"<>|]/g, '_'); }
  function exportDocNative(id, fmt) {
    const f = ws.files.find((x) => x.id === id); if (!f) return;
    if (f.type === 'word') {
      if (fmt === 'doc') S().exportFile(safeName(f.title) + '.doc', 'application/msword', S().buildWordDocFile(f));
      else if (fmt === 'txt') S().exportFile(safeName(f.title) + '.txt', 'text/plain', S().buildWordTxtFile(f));
      else S().exportFile(safeName(f.title) + '.html', 'text/html', S().buildWordHtmlFile(f));
    } else {
      S().exportFile(safeName(f.title) + '.html', 'text/html', S().buildPptHtmlFile(f, (sl) => window.OfficePPT.renderSlideInner(sl, false)));
    }
  }
  function shareDocById(id) {
    const f = ws.files.find((x) => x.id === id); if (!f) return;
    if (f.type === 'word') S().shareFile(safeName(f.title) + '.doc', 'application/msword', S().buildWordDocFile(f));
    else S().shareFile(safeName(f.title) + '.html', 'text/html', S().buildPptHtmlFile(f, (sl) => window.OfficePPT.renderSlideInner(sl, false)));
  }
  function exportWorkspaceBackup() {
    S().exportFile('OfficePC-Backup-' + new Date().toISOString().slice(0, 10) + '.pcoffice', 'application/json', JSON.stringify({ ...ws, exportedAt: Date.now() }, null, 2));
  }
  function importFromDevice() {
    S().importFromDevice((name, content) => {
      const low = (name || '').toLowerCase();
      if (low.endsWith('.pcoffice') || low.endsWith('.json')) {
        try {
          const parsed = JSON.parse(content);
          if (parsed && Array.isArray(parsed.files)) {
            parsed.files.forEach((f) => { if (!ws.files.some((x) => x.id === f.id)) ws.files.push(f); });
            (parsed.folders || []).forEach((fld) => { if (!ws.folders.some((x) => x.id === fld.id)) ws.folders.push(fld); });
            scheduleSave(); render(); toast('Đã khôi phục sao lưu từ "' + name + '"'); return;
          }
        } catch (_) {}
      }
      const title = name.replace(/\.[^.]+$/, '') || 'Tài liệu nhập';
      const isHtml = low.endsWith('.html') || low.endsWith('.htm') || low.endsWith('.doc') || /<html|<body|<p|<table/i.test(content);
      const html = isHtml ? content.replace(/^[\s\S]*<body[^>]*>/i, '').replace(/<\/body>[\s\S]*$/i, '') : '<p>' + S().escHtml(content).replace(/\n/g, '</p><p>') + '</p>';
      const doc = { id: S().uid('doc'), title, type: 'word', folderId: null, tag: '', starred: false, isTrashed: false, pin: '', versions: [], createdAt: Date.now(), updatedAt: Date.now(), wordData: S().defaultWordData(html) };
      ws.files.unshift(doc); openFile(doc.id); toast('Đã mở tệp "' + title + '"');
    });
  }
  function printDocById(id) {
    const f = ws.files.find((x) => x.id === id); if (!f) return;
    const stage = document.getElementById('print-stage');
    const result = f.type === 'word' ? window.OfficeWord.buildPrintStage(f) : window.OfficePPT.buildPrintStage(f);
    stage.innerHTML = result.html;
    if (S().hasNative()) window.NativeOffice.printDocument(safeName(f.title), !!result.landscape);
    else window.print();
  }

  /* ==================== MODAL & CONTEXT MENU ==================== */
  function showModal(opts) {
    if (activeModalEl) activeModalEl.remove();
    const bd = document.createElement('div');
    bd.className = 'modal-backdrop';
    bd.innerHTML = `<div class="modal-box ${opts.wide ? 'wide' : ''}">
      <div class="modal-head"><span>${S().escHtml(opts.title || '')}</span><button class="icon-act" data-m-close>${window.icon('close', 16)}</button></div>
      <div class="modal-body">${opts.body || ''}</div>
      <div class="modal-foot">
        <button class="btn" data-m-close>${opts.cancelText || (opts.hideConfirm ? 'Đóng' : 'Hủy')}</button>
        ${opts.hideConfirm ? '' : `<button class="btn btn-primary" data-m-ok>${opts.confirmText || 'Đồng ý'}</button>`}
      </div></div>`;
    document.body.appendChild(bd); activeModalEl = bd;
    const close = () => { bd.remove(); activeModalEl = null; };
    bd.querySelectorAll('[data-m-close]').forEach((b) => { b.onclick = close; });
    bd.onclick = (e) => { if (e.target === bd) close(); };
    const ok = bd.querySelector('[data-m-ok]');
    if (ok) ok.onclick = () => { if (opts.onConfirm) opts.onConfirm(); close(); };
    if (opts.onOpen) opts.onOpen(bd, close);
  }

  function showContextMenu(items, x, y) {
    if (activeCtxEl) activeCtxEl.remove();
    const menu = document.createElement('div'); menu.className = 'context-menu';
    menu.innerHTML = items.map((it, i) => it.sep ? '<div class="ctx-sep"></div>' : `<button class="ctx-item ${it.danger ? 'danger' : ''}" data-ctx-i="${i}">${window.icon(it.icon, 16)}<span>${S().escHtml(it.label)}</span></button>`).join('');
    document.body.appendChild(menu); activeCtxEl = menu;
    const mw = menu.offsetWidth || 220, mh = menu.offsetHeight || 240;
    menu.style.left = Math.min(window.innerWidth - mw - 8, Math.max(8, x)) + 'px';
    menu.style.top = Math.min(window.innerHeight - mh - 8, Math.max(8, y)) + 'px';
    menu.querySelectorAll('[data-ctx-i]').forEach((b) => { b.onclick = () => { const it = items[Number(b.dataset.ctxI)]; menu.remove(); activeCtxEl = null; if (it && it.action) it.action(); }; });
    setTimeout(() => {
      const close = (ev) => { if (!menu.contains(ev.target)) { menu.remove(); activeCtxEl = null; document.removeEventListener('pointerdown', close); } };
      document.addEventListener('pointerdown', close);
    }, 10);
  }

  document.addEventListener('keydown', (e) => {
    const mod = e.ctrlKey || e.metaKey;
    if (mod && e.key.toLowerCase() === 's') { e.preventDefault(); flushSave(); toast('Đã lưu tài liệu.'); return; }
    if (e.key === 'Escape') {
      if (focusMode) { toggleFocusMode(false); return; }
      if (activeCtxEl) { activeCtxEl.remove(); activeCtxEl = null; return; }
      if (activeModalEl) { activeModalEl.remove(); activeModalEl = null; return; }
      if (backstageOpen) { closeBackstage(); return; }
      if (window.OfficePPT.isOverlayOpen()) { window.OfficePPT.exitOverlays(); return; }
    }
    const f = activeFile();
    if (!f) return;
    if (f.type === 'word') window.OfficeWord.handleShortcut(e, f);
    else window.OfficePPT.handleShortcut(e, f);
  });

  window.addEventListener('resize', () => { const f = activeFile(); if (f && f.type === 'ppt') window.OfficePPT.fitStage(f); });

  window.__handleAndroidBack = function () {
    if (focusMode) { toggleFocusMode(false); return 'handled'; }
    if (activeCtxEl) { activeCtxEl.remove(); activeCtxEl = null; return 'handled'; }
    if (activeModalEl) { activeModalEl.remove(); activeModalEl = null; return 'handled'; }
    if (window.OfficePPT.isOverlayOpen()) { window.OfficePPT.exitOverlays(); return 'handled'; }
    if (backstageOpen) { closeBackstage(); return 'handled'; }
    if (ws.activeTab !== 'hub') { flushSave(); ws.activeTab = 'hub'; render(); return 'handled'; }
    if (window.OfficeExplorer.state.currentFolderId) { window.OfficeExplorer.state.currentFolderId = null; render(); return 'handled'; }
    return 'exit';
  };

  window.OfficeApp = {
    render, scheduleSave, flushSave, toast, setUiTheme, toggleFocusMode,
    openBackstage, closeBackstage, openFile, closeTab, createFromTemplate,
    showCreateDialog, promptNewFolder, promptRenameFolder, trashFolder, restoreFolder,
    deleteFolderPermanently, promptRenameFile, duplicateFile, toggleStar, promptMoveFiles,
    trashFiles, restoreFile, deleteFilePermanently, emptyTrash, exportDocNative, shareDocById,
    exportWorkspaceBackup, importFromDevice, printDocById, openVersionHistory, promptSetTag,
    promptSetPin, quickPreviewFile, showModal, showContextMenu
  };

  render();
})();
