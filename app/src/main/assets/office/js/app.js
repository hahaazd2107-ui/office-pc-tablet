/* ============================================================================
   Gehihi Office PC v7.3 — 13-Inch Tablet Workstation Shell
   Multi-Tab, Split View, Command Palette, Onboarding, Tablet Touch Mode (44px),
   Pro Stylus Studio (Lasso, Shapes, 3-Mode Eraser, Quick Pen Box, Gestures)
   ============================================================================ */
(function () {
  const S = () => window.OfficeStorage;
  const G = () => window.GeminiService;
  const Ink = () => window.OfficeInk;
  const LS_ONBOARDING_KEY = 'gehihi_onboarding_done_v1';
  const LS_TOUCH_MODE_KEY = 'gehihi_tablet_touch_mode';

  let ws = S().loadWorkspace();
  let saveTimer = null;
  let backstageOpen = false;
  let backstageTab = 'info';
  let focusMode = false;
  let activeModalEl = null;
  let activeCtxEl = null;
  let ribbonOverflowEl = null;
  let ribbonOverflowOutside = null;
  let tabletTouchMode = false;
  try {
    tabletTouchMode = localStorage.getItem(LS_TOUCH_MODE_KEY) === '1';
  } catch (_) {}
  document.body.classList.toggle('tablet-touch-mode', tabletTouchMode);
  const unlockedSessionIds = new Set();

  function getValidFile(id) {
    if (!id || id === 'hub') return null;
    const f = ws.files.find((x) => x.id === id && !x.isTrashed);
    if (!f) return null;
    if (f.pin && !unlockedSessionIds.has(f.id)) return null;
    return f;
  }

  function leftFile() {
    const f = getValidFile(ws.activeTab);
    if (!f && ws.activeTab !== 'hub') ws.activeTab = 'hub';
    return f;
  }

  function rightFile() {
    if (!ws.splitView || !ws.splitView.enabled) return null;
    return getValidFile(ws.splitView.rightTabId);
  }

  function activeFile() {
    const lf = leftFile();
    if (!lf) return null;
    const rf = rightFile();
    if (ws.splitView && ws.splitView.enabled && ws.splitView.activePane === 'right' && rf) {
      return rf;
    }
    return lf;
  }

  function activeMountEl() {
    if (ws.splitView && ws.splitView.enabled && rightFile()) {
      return document.getElementById(ws.splitView.activePane === 'right' ? 'pane-mount-right' : 'pane-mount-left');
    }
    return document.getElementById('editor-mount-single');
  }

  function setStatusText(text) {
    const el = document.getElementById('autosave-text');
    if (el) el.textContent = text;
  }

  function scheduleSave(modifiedFile) {
    setStatusText('Đang lưu...');
    clearTimeout(saveTimer);
    saveTimer = setTimeout(() => {
      const target = modifiedFile || activeFile();
      if (target) S().recordAutoVersion(target, '', false);
      const ok = S().saveWorkspace(ws);
      setStatusText(ok ? 'Đã lưu' : 'Lỗi lưu');
    }, 320);
  }

  function flushSave() {
    clearTimeout(saveTimer);
    const f = activeFile();
    if (f) S().recordAutoVersion(f, '', false);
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
    setTimeout(() => el.remove(), 2800);
  }

  function editorFor(file) {
    if (!file) return null;
    if (file.type === 'word') return window.OfficeWord;
    if (file.type === 'pdf') return window.OfficePDF;
    return window.OfficePPT;
  }

  function typeLabelShort(type) {
    if (type === 'word') return 'Docs';
    if (type === 'pdf') return 'PDF';
    return 'Slides';
  }

  function updateThemeAccent(file) {
    document.body.classList.remove('mode-hub', 'mode-word', 'mode-ppt', 'mode-pdf', 'ui-light', 'ui-dark', 'ui-colorful', 'ui-sepia');
    const uiTheme = ws.uiTheme || 'light';
    document.body.classList.add('ui-' + uiTheme);

    let statusHex = '#0F3D3E';
    if (!file) document.body.classList.add('mode-hub');
    else if (file.type === 'word') { document.body.classList.add('mode-word'); statusHex = '#0D9488'; }
    else if (file.type === 'pdf') { document.body.classList.add('mode-pdf'); statusHex = '#7E22CE'; }
    else { document.body.classList.add('mode-ppt'); statusHex = '#B45309'; }

    if (uiTheme === 'dark') statusHex = '#14171D';
    else if (uiTheme === 'light') statusHex = '#EAECEF';
    else if (uiTheme === 'sepia') statusHex = '#5A422A';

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
      btn.innerHTML = `${window.icon('focus', 14)} Thoát chế độ tập trung (Esc)`;
      btn.onclick = () => toggleFocusMode(false);
      document.body.appendChild(btn);
    }
    refreshSlideStages();
  }

  function refreshSlideStages() {
    setTimeout(() => {
      document.querySelectorAll('[data-ppt-pane]').forEach((paneEl) => {
        const fid = paneEl.dataset.fileId;
        const f = getValidFile(fid);
        if (f && f.type === 'ppt') window.OfficePPT.fitStage(f, paneEl);
      });
    }, 45);
  }

  function promptThemePicker() {
    showModal({
      title: 'Chọn chủ đề giao diện Gehihi Office PC',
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

  /* ==================== SPLIT VIEW MANAGEMENT ==================== */
  function pickDefaultRightFileId(leftId) {
    const othersOpen = ws.openTabs.filter((id) => id !== leftId && getValidFile(id));
    if (othersOpen.length) return othersOpen[othersOpen.length - 1];
    const anyOther = ws.files.find((f) => !f.isTrashed && !f.pin && f.id !== leftId);
    if (anyOther) {
      if (!ws.openTabs.includes(anyOther.id)) ws.openTabs.push(anyOther.id);
      return anyOther.id;
    }
    return leftId;
  }

  function toggleSplitView(optionalRightId) {
    const lf = leftFile();
    if (!lf) {
      const first = ws.files.find((f) => !f.isTrashed && !f.pin);
      if (!first) { toast('Hãy tạo hoặc mở ít nhất 1 tài liệu để dùng Split View.'); return; }
      if (!ws.openTabs.includes(first.id)) ws.openTabs.push(first.id);
      ws.activeTab = first.id;
    }
    const curLeftId = ws.activeTab;
    if (optionalRightId) {
      if (!ws.openTabs.includes(optionalRightId)) ws.openTabs.push(optionalRightId);
      ws.splitView.enabled = true;
      ws.splitView.rightTabId = optionalRightId;
      ws.splitView.activePane = 'right';
    } else if (ws.splitView.enabled) {
      ws.splitView.enabled = false;
      ws.splitView.activePane = 'left';
    } else {
      ws.splitView.enabled = true;
      ws.splitView.rightTabId = getValidFile(ws.splitView.rightTabId) && ws.splitView.rightTabId !== curLeftId
        ? ws.splitView.rightTabId
        : pickDefaultRightFileId(curLeftId);
      ws.splitView.activePane = 'left';
    }
    scheduleSave();
    render();
  }

  function focusSplitPane(side) {
    if (!ws.splitView.enabled || !rightFile()) return;
    if (ws.splitView.activePane === side) return;
    ws.splitView.activePane = side;
    const f = activeFile();
    updateThemeAccent(f);
    renderTitlebar(f);
    renderStatusbar(f);

    const leftPane = document.getElementById('split-pane-left');
    const rightPane = document.getElementById('split-pane-right');
    if (leftPane) leftPane.classList.toggle('active-pane', side === 'left');
    if (rightPane) rightPane.classList.toggle('active-pane', side === 'right');

    const ribbonHost = document.getElementById('shared-ribbon-host');
    const mount = activeMountEl();
    if (ribbonHost && mount && f) {
      editorFor(f).mountRibbon(ribbonHost, mount, f);
    }
  }

  function swapSplitPanes() {
    if (!ws.splitView.enabled || !rightFile()) return;
    const tmp = ws.activeTab;
    ws.activeTab = ws.splitView.rightTabId;
    ws.splitView.rightTabId = tmp;
    scheduleSave();
    render();
  }

  /* ==================== GEMINI API SETTINGS (GOOGLE AI STUDIO - FREE TIER) ==================== */
  function openAiSettingsModal() {
    const cfg = G().getConfig();
    let pendingReqId = null;

    showModal({
      title: 'Cài đặt Gemini API (Google AI Studio - Free Tier)',
      wide: true,
      body: `
        <div class="ai-guide-card">
          <strong>Hướng dẫn lấy Gemini API Key miễn phí (30 giây):</strong><br>
          1. Mở trình duyệt truy cập <b>aistudio.google.com/apikey</b> và đăng nhập tài khoản Google.<br>
          2. Bấm <b>Create API key</b> → Sao chép chuỗi key và dán vào ô bên dưới.<br>
          3. Key được lưu <b>cục bộ riêng tư 100%</b> trên máy tính bảng này (không bao giờ đính kèm khi xuất tệp).
        </div>

        <div class="form-row">
          <label>Gemini API Key</label>
          <div style="display:flex;gap:6px;">
            <input id="ai-cfg-key" type="password" value="${S().escHtml(cfg.apiKey)}" placeholder="AIzaSy..." style="flex:1;font-family:monospace;">
            <button type="button" class="btn btn-sm" id="ai-toggle-key" style="height:35px;">Hiện</button>
            <button type="button" class="btn btn-sm btn-danger" id="ai-clear-key" style="height:35px;">Xóa</button>
          </div>
        </div>

        <div class="form-row">
          <label style="display:flex;justify-content:space-between;align-items:center;">
            <span>Base URL (Mặc định chuẩn Gemini v1beta)</span>
            <button type="button" class="btn btn-sm btn-ghost" id="ai-reset-url" style="height:22px;font-size:11px;">Đặt lại mặc định</button>
          </label>
          <input id="ai-cfg-url" type="text" value="${S().escHtml(cfg.baseUrl)}" placeholder="https://generativelanguage.googleapis.com/v1beta">
        </div>

        <div class="form-row">
          <label style="display:flex;justify-content:space-between;align-items:center;">
            <span>Tên Model (Ưu tiên dòng Flash / Lite tốc độ cao cho gói miễn phí)</span>
            <button type="button" class="btn btn-sm" id="ai-fetch-models" style="height:26px;border-color:var(--accent);color:var(--accent);">↻ Tải danh sách model khả dụng</button>
          </label>
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            <input id="ai-cfg-model" type="text" value="${S().escHtml(cfg.model)}" placeholder="gemini-2.5-flash" style="flex:1;min-width:190px;">
            <select id="ai-cfg-model-select" class="rbtn-select" style="height:35px;min-width:220px;display:${cfg.cachedModels.length ? 'inline-block' : 'none'};">
              ${cfg.cachedModels.map((m) => `<option value="${S().escHtml(m.id)}" ${m.id === cfg.model ? 'selected' : ''}>${S().escHtml(m.id)}${m.freeFriendly ? ' ★ Nhanh/Free' : ''}</option>`).join('')}
            </select>
          </div>
        </div>

        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
          <button type="button" class="btn" id="ai-test-btn" style="border-color:var(--accent);color:var(--accent);font-weight:600;">
            ${window.icon('ai', 15)} Test Connection (Kiểm tra kết nối)
          </button>
          <button type="button" class="btn btn-danger" id="ai-cancel-btn" style="display:none;">Hủy yêu cầu</button>
          <button type="button" class="btn btn-sm btn-ghost" id="ai-reopen-onb" style="margin-left:auto;">Mở lại màn hình Chào mừng</button>
        </div>

        <div id="ai-test-result" style="display:none;"></div>
      `,
      confirmText: 'Lưu cấu hình Gemini',
      onOpen: (box, closeModal) => {
        const keyInp = box.querySelector('#ai-cfg-key');
        const reopenOnbBtn = box.querySelector('#ai-reopen-onb');
        if (reopenOnbBtn) reopenOnbBtn.onclick = () => { if (closeModal) closeModal(); openOnboardingModal(true); };
        const urlInp = box.querySelector('#ai-cfg-url');
        const modInp = box.querySelector('#ai-cfg-model');
        const modSel = box.querySelector('#ai-cfg-model-select');
        const toggleKeyBtn = box.querySelector('#ai-toggle-key');
        const fetchBtn = box.querySelector('#ai-fetch-models');
        const testBtn = box.querySelector('#ai-test-btn');
        const cancelBtn = box.querySelector('#ai-cancel-btn');
        const resBox = box.querySelector('#ai-test-result');

        let cachedList = cfg.cachedModels.slice();

        const setBusy = (busy, msg) => {
          fetchBtn.disabled = busy;
          testBtn.disabled = busy;
          cancelBtn.style.display = busy ? 'inline-flex' : 'none';
          if (busy) {
            resBox.style.display = 'flex';
            resBox.className = 'ai-status-banner loading';
            resBox.innerHTML = `<div style="display:flex;align-items:center;gap:9px;"><span class="ai-spinner"></span><span>${S().escHtml(msg)}</span></div>`;
          }
        };

        const showResultError = (err, retryFn) => {
          if (err && err.code === 'ABORTED') {
            resBox.style.display = 'flex';
            resBox.className = 'ai-status-banner loading';
            resBox.innerHTML = `<span>Đã hủy kiểm tra theo yêu cầu.</span>`;
            return;
          }
          const is429 = err && err.code === 'RATE_LIMIT_429';
          resBox.style.display = 'flex';
          resBox.className = `ai-status-banner ${is429 ? 'warn' : 'err'}`;
          resBox.innerHTML = `
            <div style="flex:1;"><strong>${is429 ? 'Giới hạn tốc độ gói miễn phí (429):' : 'Lỗi kết nối:'}</strong> ${S().escHtml((err && err.userMessage) || (err && err.message) || 'Không xác định')}</div>
            <button type="button" class="btn btn-sm" id="ai-err-retry">Thử lại</button>
          `;
          resBox.querySelector('#ai-err-retry').onclick = retryFn;
        };

        toggleKeyBtn.onclick = () => {
          const isPw = keyInp.type === 'password';
          keyInp.type = isPw ? 'text' : 'password';
          toggleKeyBtn.textContent = isPw ? 'Ẩn' : 'Hiện';
        };
        box.querySelector('#ai-clear-key').onclick = () => {
          keyInp.value = '';
          keyInp.focus();
        };
        box.querySelector('#ai-reset-url').onclick = () => {
          urlInp.value = G().DEFAULT_BASE_URL;
        };
        modSel.onchange = () => {
          modInp.value = modSel.value;
        };

        const doFetchModels = async () => {
          setBusy(true, 'Đang tải danh sách model khả dụng từ Gemini API (/models)...');
          try {
            const list = await G().fetchAvailableModels({
              baseUrl: urlInp.value,
              apiKey: keyInp.value,
              onCancelReady: (id) => { pendingReqId = id; }
            });
            cachedList = list;
            modSel.style.display = 'inline-block';
            modSel.innerHTML = list.map((m) => `<option value="${S().escHtml(m.id)}">${S().escHtml(m.id)}${m.freeFriendly ? ' ★ Nhanh/Free' : ''}</option>`).join('');
            if (list.length) {
              const preferred = list.find((m) => m.id === modInp.value.trim()) || list[0];
              modInp.value = preferred.id;
              modSel.value = preferred.id;
            }
            G().saveConfig({ baseUrl: urlInp.value, apiKey: keyInp.value, model: modInp.value, cachedModels: cachedList });
            resBox.style.display = 'flex';
            resBox.className = 'ai-status-banner ok';
            resBox.innerHTML = `<span>✓ Đã tải ${list.length} model hỗ trợ generateContent. Đã ưu tiên chọn <b>${S().escHtml(modInp.value)}</b>.</span>`;
            box._cachedList = cachedList;
          } catch (err) {
            showResultError(err, doFetchModels);
          } finally {
            pendingReqId = null;
            fetchBtn.disabled = false;
            testBtn.disabled = false;
            cancelBtn.style.display = 'none';
          }
        };

        const doTestConn = async () => {
          setBusy(true, `Đang kiểm tra kết nối tới model "${modInp.value.trim() || G().DEFAULT_MODEL}"...`);
          try {
            const res = await G().testConnection({
              baseUrl: urlInp.value,
              apiKey: keyInp.value,
              model: modInp.value,
              onCancelReady: (id) => { pendingReqId = id; }
            });
            G().saveConfig({ baseUrl: urlInp.value, apiKey: keyInp.value, model: modInp.value, cachedModels: cachedList });
            resBox.style.display = 'flex';
            resBox.className = 'ai-status-banner ok';
            resBox.innerHTML = `<div><strong>✓ Kết nối thành công!</strong> Model <b>${S().escHtml(res.model)}</b> phản hồi trong <b>${res.latencyMs}ms</b>: "${S().escHtml(res.reply)}"</div>`;
            renderTitlebar(activeFile());
            renderStatusbar(activeFile());
          } catch (err) {
            showResultError(err, doTestConn);
          } finally {
            pendingReqId = null;
            fetchBtn.disabled = false;
            testBtn.disabled = false;
            cancelBtn.style.display = 'none';
          }
        };

        fetchBtn.onclick = doFetchModels;
        testBtn.onclick = doTestConn;
        cancelBtn.onclick = () => {
          if (pendingReqId) G().cancelRequest(pendingReqId);
        };
        box._cachedList = cachedList;
      },
      onConfirm: () => {
        const box = document.querySelector('.modal-backdrop');
        const keyVal = document.getElementById('ai-cfg-key').value;
        const urlVal = document.getElementById('ai-cfg-url').value;
        const modVal = document.getElementById('ai-cfg-model').value;
        G().saveConfig({
          baseUrl: urlVal,
          apiKey: keyVal,
          model: modVal,
          cachedModels: (box && box._cachedList) || cfg.cachedModels
        });
        if (pendingReqId) G().cancelRequest(pendingReqId);
        renderTitlebar(activeFile());
        renderStatusbar(activeFile());
        toast('Đã lưu cấu hình Gemini API cục bộ.');
      }
    });
  }

  /* ==================== COMMAND PALETTE COMMAND REGISTRY ==================== */
  function buildCommandPaletteList() {
    const f = activeFile();
    const mount = activeMountEl();
    const cmds = [
      { label: 'Bật / Tắt chế độ Chia đôi màn hình (Split View)', group: 'Workspace', icon: 'split', shortcut: 'Ctrl+\\', keywords: 'chia doi split song song', act: () => toggleSplitView() },
      { label: 'Đổi vị trí 2 khung Trái ⇄ Phải trong Split View', group: 'Workspace', icon: 'swap', keywords: 'swap doi ben', act: () => swapSplitPanes() },
      { label: 'Cài đặt Gemini API (API Key, Model, Test Connection)', group: 'Gemini AI', icon: 'ai', shortcut: 'Ctrl+,', keywords: 'gemini api key settings cau hinh model', act: () => openAiSettingsModal() },
      { label: 'Bật / Tắt chế độ Tablet Touch Mode (chạm tay 44px)', group: 'Giao diện', icon: 'touchMode', keywords: 'touch tablet mode cham tay 44px', act: () => toggleTabletTouchMode() },
      { label: 'Mở màn hình Chào mừng / Cài đặt nhanh (Onboarding)', group: 'Gemini AI', icon: 'aiBadge', keywords: 'onboarding chao mung welcome setup', act: () => openOnboardingModal(true) },
      { label: 'Bật / Tắt Lớp chú thích Bút Lenovo (Stylus Ink)', group: 'Bút Lenovo', icon: 'stylus', shortcut: 'Alt+I', keywords: 'pen stylus ink but lenovo ve chu thich', act: () => toggleInkLayer() },
      { label: 'Cài đặt Bút Lenovo & Cử chỉ chạm (Lasso, Tẩy, 2/3 ngón)', group: 'Bút Lenovo', icon: 'settingsGear', keywords: 'stylus settings cai dat but lenovo lasso eraser', act: () => Ink().openStylusSettingsModal && Ink().openStylusSettingsModal(() => render()) },
      { label: 'Mở liên kết (Google Docs / Slides / Drive / PDF)', group: 'Tệp', icon: 'cloudLink', keywords: 'url link google docs drive mo lien ket', act: () => window.OfficeFileDispatcher.openUrlModal() },
      { label: 'Đồng bộ nhanh danh sách tệp trong thư mục', group: 'Tệp', icon: 'sync', keywords: 'sync dong bo refresh', act: () => quickSyncWorkspace() },
      { label: 'Tạo Gehihi Docs mới (khổ A4 chuẩn PC)', group: 'Tệp', icon: 'wordBadge', shortcut: 'Ctrl+N', keywords: 'new word docs tao moi', act: () => createFromTemplate('w-blank', null) },
      { label: 'Tạo Gehihi Slides mới (tỉ lệ 16:9)', group: 'Tệp', icon: 'pptBadge', keywords: 'new slide ppt tao moi', act: () => createFromTemplate('p-blank', null) },
      { label: 'Về trang Quản lý tệp (Gehihi Hub)', group: 'Tệp', icon: 'folderLine', shortcut: 'Ctrl+O', keywords: 'hub explorer tep', act: () => { ws.activeTab = 'hub'; render(); } },
      { label: 'Mở Lịch sử bộ nhớ tạm (Clipboard History)', group: 'Tiện ích PC', icon: 'clipboardHist', shortcut: 'Ctrl+Shift+H', keywords: 'clipboard copy paste lich su bo nho tam', act: () => openClipboardHistory() },
      { label: 'Xem bảng phím tắt PC (Chuột & Bàn phím)', group: 'Tiện ích PC', icon: 'keyboard', shortcut: 'Ctrl+/', keywords: 'shortcuts phim tat ban phim chuot help', act: () => openShortcutsModal() },
      { label: 'Đổi chủ đề giao diện (Sáng Mica / Tối / Cổ điển / Sepia)', group: 'Giao diện', icon: 'moon', keywords: 'dark mode theme sang toi', act: () => promptThemePicker() },
      { label: 'Bật / Tắt Chế độ Toàn màn hình (Focus UI)', group: 'Giao diện', icon: 'focus', keywords: 'focus fullscreen tap trung', act: () => toggleFocusMode() },
      { label: 'Sao lưu toàn bộ dữ liệu (.pcoffice)', group: 'An toàn', icon: 'export', keywords: 'backup sao luu', act: () => exportWorkspaceBackup() }
    ];

    if (f) {
      if (f.type !== 'pdf') {
        cmds.unshift({
          label: `Xuất "${f.title}" (.docx / .pptx / định dạng khác…)`,
          group: 'Xuất tệp', icon: 'export', shortcut: 'Ctrl+Shift+E',
          keywords: 'export docx pptx odt rtf md png xuat tep',
          act: () => window.OfficeExport.openExportDialog(f)
        });
      }
      cmds.unshift(
        { label: `Thu phóng vừa chiều rộng màn hình (Fit Width)`, group: 'Thu phóng', icon: 'fitPage', shortcut: 'Ctrl+Shift+0', keywords: 'zoom fit width vua ngang', act: () => fitActiveEditor('width') },
        { label: `In / Xuất PDF "${f.title}"`, group: 'Xuất tệp', icon: 'pdf', shortcut: 'Ctrl+P', keywords: 'print pdf in xuat', act: () => printDocById(f.id) },
        { label: `Lịch sử phiên bản & Tua lại mốc sửa (${(f.versions || []).length})`, group: 'An toàn', icon: 'history', keywords: 'version history lich su tua lai', act: () => openVersionHistory(f.id) },
        { label: 'Đóng tab tài liệu hiện tại', group: 'Workspace', icon: 'close', shortcut: 'Ctrl+W', keywords: 'close dong tab', act: () => closeTab(f.id) }
      );
      const activeEd = editorFor(f);
      if (activeEd && activeEd.getCommands) {
        cmds.push(...activeEd.getCommands(f, mount));
      }
    }
    return cmds;
  }

  function toggleInkLayer() {
    const f = activeFile();
    if (!f) { toast('Hãy mở một tài liệu Docs, Slides hoặc PDF để dùng Bút Lenovo.'); return; }
    Ink().toolConfig.enabled = !Ink().toolConfig.enabled;
    if (Ink().refreshAllInteractivity) Ink().refreshAllInteractivity();
    render();
    toast(Ink().toolConfig.enabled
      ? 'Đã bật Lớp chú thích Bút Lenovo (Bút vẽ nét mượt, ngón tay cuộn/zoom).'
      : 'Đã đóng thanh công cụ Bút Lenovo.');
  }

  /* ==================== TABLET TOUCH MODE & RIBBON OVERFLOW ==================== */
  function closeRibbonOverflow() {
    if (ribbonOverflowEl) { ribbonOverflowEl.remove(); ribbonOverflowEl = null; }
    if (ribbonOverflowOutside) {
      document.removeEventListener('pointerdown', ribbonOverflowOutside, true);
      ribbonOverflowOutside = null;
    }
  }

  function isTabletTouchMode() {
    return tabletTouchMode;
  }

  function toggleTabletTouchMode(forceVal, opts = {}) {
    tabletTouchMode = typeof forceVal === 'boolean' ? forceVal : !tabletTouchMode;
    try { localStorage.setItem(LS_TOUCH_MODE_KEY, tabletTouchMode ? '1' : '0'); } catch (_) {}
    document.body.classList.toggle('tablet-touch-mode', tabletTouchMode);
    document.querySelectorAll('[data-touch-mode-toggle], #sb-touch-quick').forEach((btn) => {
      btn.classList.toggle('active', tabletTouchMode);
    });
    closeRibbonOverflow();
    if (typeof refreshSlideStages === 'function') refreshSlideStages();
    if (!opts.silent) {
      toast(tabletTouchMode
        ? 'Đã bật Tablet Touch Mode (nút lớn 44px, giữ nguyên phím tắt Bluetooth).'
        : 'Đã tắt Tablet Touch Mode (về giao diện chuẩn PC nhỏ gọn).');
    }
  }

  function renderTouchModeRibbonBtn() {
    return `<button type="button" class="ribbon-touch-btn ${tabletTouchMode ? 'active' : ''}" data-touch-mode-toggle title="Bật/tắt chế độ Tablet Touch Mode (nút lớn 44px cho chạm tay)">${window.icon('touchMode', 15)}<span>Touch</span></button>`;
  }

  function setupRibbonTouchOverflow(ribbonHost) {
    if (!ribbonHost) return;
    closeRibbonOverflow();
    ribbonHost.querySelectorAll('[data-touch-mode-toggle]').forEach((btn) => {
      btn.onpointerdown = (e) => e.preventDefault();
      btn.onclick = () => toggleTabletTouchMode();
    });
    const bodyEl = ribbonHost.querySelector('.ribbon-body');
    if (!bodyEl) return;

    const seen = new Set();
    const secondaryBtns = [];
    bodyEl.querySelectorAll('[data-touch-secondary="1"]').forEach((node) => {
      const list = node.tagName === 'BUTTON' ? [node] : Array.from(node.querySelectorAll('button'));
      list.forEach((b) => {
        if (!seen.has(b)) {
          seen.add(b);
          secondaryBtns.push(b);
        }
      });
    });
    if (!secondaryBtns.length) return;

    const existingMore = bodyEl.querySelector('.ribbon-touch-more-group');
    if (existingMore) existingMore.remove();

    const moreGroup = document.createElement('div');
    moreGroup.className = 'ribbon-group ribbon-touch-more-group';
    moreGroup.innerHTML = `<div class="ribbon-group-content"><button type="button" class="rbtn-lg ribbon-touch-more-btn" data-ribbon-touch-more title="Xem các lệnh phụ đã thu gọn">${window.icon('more', 20)}<span>Thêm…</span></button></div><div class="ribbon-group-label">Mở rộng</div>`;
    bodyEl.appendChild(moreGroup);

    const moreBtn = moreGroup.querySelector('[data-ribbon-touch-more]');
    moreBtn.onpointerdown = (e) => e.preventDefault();
    moreBtn.onclick = () => {
      if (ribbonOverflowEl) { closeRibbonOverflow(); return; }
      const pop = document.createElement('div');
      pop.className = 'ribbon-overflow-popover';
      pop.id = 'ribbon-overflow-popover';
      secondaryBtns.forEach((origBtn) => {
        const item = document.createElement('button');
        item.type = 'button';
        item.className = 'ribbon-overflow-item' + (origBtn.classList.contains('active') ? ' active' : '');
        item.disabled = !!origBtn.disabled;
        let label = '';
        if (origBtn.classList.contains('style-tile')) {
          const stName = origBtn.querySelector('.st-name');
          label = 'Kiểu: ' + ((stName && stName.textContent.trim()) || origBtn.textContent.replace(/\s+/g, ' ').trim());
        } else {
          const txt = origBtn.textContent.replace(/\s+/g, ' ').trim();
          const ttl = (origBtn.getAttribute('title') || '').trim();
          label = (!txt || txt.length <= 3) ? (ttl || txt || 'Lệnh') : txt;
        }
        const svg = origBtn.querySelector('svg');
        if (svg) {
          const cloned = svg.cloneNode(true);
          cloned.setAttribute('width', '18');
          cloned.setAttribute('height', '18');
          cloned.style.flexShrink = '0';
          item.appendChild(cloned);
        }
        const span = document.createElement('span');
        span.textContent = label;
        item.appendChild(span);
        item.onpointerdown = (ev) => ev.preventDefault();
        item.onclick = () => {
          closeRibbonOverflow();
          if (!origBtn.disabled) origBtn.click();
        };
        pop.appendChild(item);
      });
      document.body.appendChild(pop);
      ribbonOverflowEl = pop;

      const r = moreBtn.getBoundingClientRect();
      const pw = Math.min(340, pop.offsetWidth || 260);
      const ph = pop.offsetHeight || 280;
      const left = Math.max(12, Math.min(window.innerWidth - pw - 12, r.right - pw));
      const top = Math.max(12, Math.min(window.innerHeight - ph - 12, r.bottom + 6));
      pop.style.left = left + 'px';
      pop.style.top = top + 'px';

      ribbonOverflowOutside = (ev) => {
        if (ribbonOverflowEl && !ribbonOverflowEl.contains(ev.target) && !moreBtn.contains(ev.target)) {
          closeRibbonOverflow();
        }
      };
      setTimeout(() => {
        if (ribbonOverflowOutside) document.addEventListener('pointerdown', ribbonOverflowOutside, true);
      }, 30);
    };
  }

  /* ==================== FIRST-LAUNCH ONBOARDING (GLASSMORPHISM BENTO) ==================== */
  function openOnboardingModal(force = false) {
    if (!force) {
      try { if (localStorage.getItem(LS_ONBOARDING_KEY) === '1') return; } catch (_) {}
    }
    const old = document.getElementById('gehihi-onboarding-overlay');
    if (old) old.remove();

    const cfg = G().getConfig();
    const bd = document.createElement('div');
    bd.id = 'gehihi-onboarding-overlay';
    bd.className = 'onb-backdrop';
    bd.innerHTML = `
      <div class="onb-card" role="dialog" aria-modal="true" aria-label="Chào mừng đến với Gehihi Office PC">
        <div class="onb-head">
          <img class="onb-logo" src="img/gehihi-logo.png" alt="Gehihi Office">
          <div>
            <h2>Chào mừng đến với Gehihi Office PC</h2>
            <p>Bộ công cụ soạn thảo &amp; trình chiếu chuẩn máy tính cho Lenovo Xiaoxin Pad Pro 13 &amp; Bút Lenovo Pencil</p>
          </div>
        </div>
        <div class="onb-bento-grid">
          <div class="onb-bento-tile">
            ${window.icon('wordBadge', 34)}
            <strong>Gehihi Docs</strong>
            <span>Soạn thảo A4, LaTeX, Mục lục tự động &amp; xuất .docx</span>
          </div>
          <div class="onb-bento-tile">
            ${window.icon('pptBadge', 34)}
            <strong>Gehihi Slides</strong>
            <span>Smart Layout chống đè chữ, đường gióng xanh &amp; xuất .pptx</span>
          </div>
          <div class="onb-bento-tile">
            ${window.icon('pdfBadge', 34)}
            <strong>Gehihi PDF</strong>
            <span>Đọc mượt, thu phóng sắc nét &amp; xuất PDF kèm mực</span>
          </div>
          <div class="onb-bento-tile">
            ${window.icon('inkBadge', 34)}
            <strong>Bút Lenovo &amp; Touch</strong>
            <span>Chống chạm tay, chọn/di chuyển nét vẽ &amp; nút lớn 44px</span>
          </div>
        </div>
        <div class="onb-ai-box">
          <div class="onb-ai-head">
            ${window.icon('aiBadge', 34)}
            <div>
              <strong>Kích hoạt Gehihi AI (Gemini Free Tier)</strong>
              <span>Tùy chọn — có thể bỏ qua để làm việc Offline 100% ngay lập tức.</span>
            </div>
          </div>
          <div style="display:flex;gap:7px;align-items:center;flex-wrap:wrap;">
            <input id="onb-api-key" type="password" value="${S().escHtml(cfg.apiKey || '')}" placeholder="Dán Gemini API Key (AIzaSy...) nếu có" style="flex:1;min-width:200px;height:36px;padding:0 10px;border:1px solid var(--border);border-radius:8px;background:var(--bg-surface);color:var(--text);font-family:monospace;font-size:12.5px;">
            <button type="button" class="btn btn-sm" id="onb-toggle-key" style="height:36px;">Hiện</button>
            <button type="button" class="btn btn-sm" id="onb-test-key" style="height:36px;border-color:var(--accent);color:var(--accent);font-weight:600;">Kiểm tra</button>
          </div>
          <div style="font-size:11.5px;color:var(--text-secondary);">Lấy key miễn phí tại <b>aistudio.google.com/apikey</b> • Lưu cục bộ trên máy này, không chia sẻ ra ngoài.</div>
          <div id="onb-status" style="display:none;"></div>
          <label style="display:flex;align-items:center;gap:8px;font-size:12.5px;cursor:pointer;margin-top:2px;">
            <input type="checkbox" id="onb-touch-mode" ${tabletTouchMode ? 'checked' : ''}>
            <span>Bật sẵn <b>Tablet Touch Mode</b> (nút lớn 44px cho thao tác chạm tay, vẫn giữ đủ phím tắt Bluetooth)</span>
          </label>
        </div>
        <div class="onb-foot">
          <button type="button" class="btn" id="onb-skip-btn">Bỏ qua — Dùng Offline ngay</button>
          <button type="button" class="btn btn-primary" id="onb-save-btn">Lưu &amp; Bắt đầu</button>
        </div>
      </div>`;
    document.body.appendChild(bd);

    const keyInp = bd.querySelector('#onb-api-key');
    const toggleBtn = bd.querySelector('#onb-toggle-key');
    const testBtn = bd.querySelector('#onb-test-key');
    const statusBox = bd.querySelector('#onb-status');
    const touchChk = bd.querySelector('#onb-touch-mode');

    toggleBtn.onclick = () => {
      const isPw = keyInp.type === 'password';
      keyInp.type = isPw ? 'text' : 'password';
      toggleBtn.textContent = isPw ? 'Ẩn' : 'Hiện';
    };

    testBtn.onclick = async () => {
      const k = (keyInp.value || '').trim();
      if (!k) {
        statusBox.style.display = 'flex';
        statusBox.className = 'ai-status-banner warn';
        statusBox.textContent = 'Hãy dán Gemini API Key trước khi kiểm tra, hoặc bấm Bỏ qua để dùng Offline.';
        return;
      }
      testBtn.disabled = true;
      statusBox.style.display = 'flex';
      statusBox.className = 'ai-status-banner loading';
      statusBox.innerHTML = `<div style="display:flex;align-items:center;gap:8px;"><span class="ai-spinner"></span><span>Đang kiểm tra kết nối Gemini API...</span></div>`;
      try {
        const res = await G().testConnection({ apiKey: k });
        statusBox.className = 'ai-status-banner ok';
        statusBox.innerHTML = `<span>✓ Kết nối thành công (${S().escHtml(res.model)} • ${res.latencyMs}ms).</span>`;
      } catch (err) {
        statusBox.className = 'ai-status-banner ' + (err && err.code === 'RATE_LIMIT_429' ? 'warn' : 'err');
        statusBox.textContent = (err && (err.userMessage || err.message)) || 'Không thể kết nối tới Gemini API.';
      } finally {
        testBtn.disabled = false;
      }
    };

    const finishOnboarding = (saveKey) => {
      if (saveKey) {
        const trimmed = (keyInp.value || '').trim();
        if (trimmed) G().saveConfig({ apiKey: trimmed });
      }
      if (touchChk && touchChk.checked !== tabletTouchMode) {
        toggleTabletTouchMode(touchChk.checked, { silent: true });
      }
      try { localStorage.setItem(LS_ONBOARDING_KEY, '1'); } catch (_) {}
      bd.remove();
      renderTitlebar(activeFile());
      renderStatusbar(activeFile());
      if (saveKey && (keyInp.value || '').trim()) {
        toast('Đã lưu cài đặt nhanh & kích hoạt Gehihi AI.');
      }
    };

    bd.querySelector('#onb-skip-btn').onclick = () => finishOnboarding(false);
    bd.querySelector('#onb-save-btn').onclick = () => finishOnboarding(true);
  }

  /* ==================== TITLEBAR & STATUSBAR ==================== */
  let zoomHudTimer = null;
  let zoomPopoverEl = null;
  let zoomPopoverOutside = null;

  function showZoomHud(val) {
    let hud = document.getElementById('zoom-hud-pill');
    if (!hud) {
      hud = document.createElement('div');
      hud.id = 'zoom-hud-pill';
      hud.className = 'zoom-hud-pill';
      document.body.appendChild(hud);
    }
    hud.textContent = Math.round(val) + '%';
    hud.classList.add('show');
    clearTimeout(zoomHudTimer);
    zoomHudTimer = setTimeout(() => { if (hud) hud.classList.remove('show'); }, 800);
  }

  function closeZoomPopover() {
    if (zoomPopoverEl) { zoomPopoverEl.remove(); zoomPopoverEl = null; }
    if (zoomPopoverOutside) {
      document.removeEventListener('pointerdown', zoomPopoverOutside, true);
      zoomPopoverOutside = null;
    }
  }

  function applyZoom(val, file, mountEl, opts = {}) {
    const f = file || activeFile();
    if (!f) return;
    const m = mountEl || activeMountEl();
    const ed = editorFor(f);
    const nv = Math.max(25, Math.min(300, Math.round(val)));
    ed.setZoom(nv, f, m, opts);
    const zr = document.getElementById('sb-zoom-reset');
    const zs = document.getElementById('sb-zoom-slider');
    if (zr) zr.textContent = nv + '% ▾';
    if (zs) zs.value = String(nv);
    if (opts.showHud) showZoomHud(nv);
  }

  function fitActiveEditor(mode = 'width', file, mountEl) {
    const f = file || activeFile();
    if (!f) return;
    const m = mountEl || activeMountEl();
    const ed = editorFor(f);
    if (mode === 'page' && typeof ed.fitPage === 'function') {
      ed.fitPage(f, m);
    } else if (typeof ed.fitWidth === 'function') {
      ed.fitWidth(f, m);
    } else {
      ed.setZoom(100, f, m);
    }
    setTimeout(() => {
      const z = ed.getZoom(f);
      const zr = document.getElementById('sb-zoom-reset');
      const zs = document.getElementById('sb-zoom-slider');
      if (zr) zr.textContent = z + '% ▾';
      if (zs) zs.value = String(z);
      showZoomHud(z);
    }, 20);
  }

  function openZoomPickerPopover(file) {
    if (zoomPopoverEl) { closeZoomPopover(); return; }
    const ed = editorFor(file);
    const cur = ed.getZoom(file);
    const presets = [50, 75, 100, 125, 150, 200, 250, 300];
    const pop = document.createElement('div');
    pop.className = 'zoom-picker-pop';
    pop.id = 'zoom-picker-pop';
    pop.innerHTML = `
      <div class="zoom-picker-title">Mức thu phóng (25% – 300%)</div>
      <div class="zoom-preset-grid">
        ${presets.map((p) => `<button type="button" class="zoom-preset-btn ${cur === p ? 'active' : ''}" data-zp="${p}">${p}%</button>`).join('')}
      </div>
      <div class="zoom-fit-row">
        <button type="button" class="btn btn-sm" data-zfit="width">Vừa chiều rộng</button>
        <button type="button" class="btn btn-sm" data-zfit="page">Vừa một trang</button>
      </div>
      <div class="zoom-custom-row">
        <input type="number" id="zp-custom-inp" min="25" max="300" step="5" value="${cur}" placeholder="25-300">
        <button type="button" class="btn btn-sm btn-primary" id="zp-apply">Áp dụng</button>
      </div>
      <div style="font-size:10.5px;color:var(--text-muted);line-height:1.4;">Mẹo: Giữ <b>Ctrl + lăn chuột</b> hoặc <b>Ctrl + / − / 0</b> để thu phóng nhanh.</div>
    `;
    document.body.appendChild(pop);
    zoomPopoverEl = pop;

    pop.querySelectorAll('[data-zp]').forEach((b) => {
      b.onclick = () => { applyZoom(Number(b.dataset.zp), file, activeMountEl(), { showHud: true }); closeZoomPopover(); };
    });
    pop.querySelectorAll('[data-zfit]').forEach((b) => {
      b.onclick = () => { fitActiveEditor(b.dataset.zfit, file, activeMountEl()); closeZoomPopover(); };
    });
    const applyCustom = () => {
      const v = parseInt(pop.querySelector('#zp-custom-inp').value, 10);
      if (Number.isFinite(v)) applyZoom(v, file, activeMountEl(), { showHud: true });
      closeZoomPopover();
    };
    pop.querySelector('#zp-apply').onclick = applyCustom;
    pop.querySelector('#zp-custom-inp').onkeydown = (e) => { if (e.key === 'Enter') applyCustom(); };

    zoomPopoverOutside = (e) => {
      if (zoomPopoverEl && !zoomPopoverEl.contains(e.target) && !e.target.closest('#sb-zoom-reset')) closeZoomPopover();
    };
    setTimeout(() => { if (zoomPopoverOutside) document.addEventListener('pointerdown', zoomPopoverOutside, true); }, 50);
  }

  function openClipboardHistory() {
    if (!window.OfficeClipboard) return;
    const f = activeFile();
    window.OfficeClipboard.toggleHistoryDrawer({
      activeType: f ? f.type : 'hub',
      onPasteEntry: (entry, mode) => {
        const cur = activeFile();
        const curMount = activeMountEl();
        if (!cur) { toast('Hãy mở một tài liệu Docs hoặc Slides để dán.'); return; }
        if (cur.type === 'word' && window.OfficeWord && window.OfficeWord.pasteClipboardEntry) {
          window.OfficeWord.pasteClipboardEntry(entry, mode, cur, curMount);
        } else if (cur.type === 'ppt' && window.OfficePPT && window.OfficePPT.pasteClipboardEntry) {
          window.OfficePPT.pasteClipboardEntry(entry, cur, curMount);
        } else {
          toast('Chế độ xem hiện tại không hỗ trợ dán.');
        }
      }
    });
  }

  function openShortcutsModal() {
    const row = (label, keys) => `<div class="kbd-row"><span>${label}</span><span class="kbd-keys">${keys.map((k) => `<span class="kbd-key">${k}</span>`).join('')}</span></div>`;
    showModal({
      title: 'Phím tắt Bàn phím & Chuột PC (Gehihi Office PC v7.3)',
      wide: true,
      hideConfirm: true,
      cancelText: 'Đóng',
      body: `<div class="kbd-grid">
        <div class="kbd-section">
          <h4>Thu phóng &amp; Di chuyển (Zoom &amp; Pan)</h4>
          ${row('Thu phóng mượt theo con trỏ', ['Ctrl', 'Cuộn chuột'])}
          ${row('Phóng to / Thu nhỏ (+10%)', ['Ctrl', '+ / −'])}
          ${row('Về mặc định 100%', ['Ctrl', '0'])}
          ${row('Vừa chiều rộng màn hình', ['Ctrl', 'Shift', '0'])}
          ${row('Kéo di chuyển trang (Pan)', ['Chuột giữa', 'Space + Kéo'])}
          ${row('Chia đôi màn hình / Đổi tab', ['Ctrl+\\', 'Ctrl+Tab'])}
        </div>
        <div class="kbd-section">
          <h4>Sao chép &amp; Dán nâng cao (Clipboard)</h4>
          ${row('Cắt / Sao chép / Dán giữ định dạng', ['Ctrl', 'X / C / V'])}
          ${row('Dán chỉ lấy chữ thuần (Plain Text)', ['Ctrl', 'Shift', 'V'])}
          ${row('Lịch sử bộ nhớ tạm (20 mục + Ghim)', ['Ctrl', 'Shift', 'H'])}
          ${row('Sao chép / Dán định dạng (Format Painter)', ['Ctrl', 'Alt', 'C / V'])}
          ${row('Dán ảnh trực tiếp từ Clipboard', ['Ctrl', 'V'])}
        </div>
        <div class="kbd-section">
          <h4>Soạn thảo Gehihi Docs</h4>
          ${row('Đậm / Nghiêng / Gạch chân / Gạch ngang', ['Ctrl', 'B / I / U / Shift+X'])}
          ${row('Căn Trái / Giữa / Phải / Đều 2 bên', ['Ctrl', 'L / E / R / J'])}
          ${row('Tăng / Giảm cỡ chữ', ['Ctrl', '] / ['])}
          ${row('Giãn dòng 1.0 / 1.5 / 2.0', ['Ctrl', '1 / 5 / 2'])}
          ${row('Đổi chữ HOA / Đầu Từ / thường', ['Shift', 'F3'])}
          ${row('Di chuyển đoạn văn lên / xuống', ['Alt', 'Shift', '↑ / ↓'])}
          ${row('Xóa định dạng / Ngắt trang', ['Ctrl+Space', 'Ctrl+Enter'])}
          ${row('Tìm &amp; Thay thế trực tiếp', ['Ctrl', 'F / H'])}
          ${row('Mở liên kết / Chọn đoạn ở lề trái', ['Ctrl+Click', 'Click lề trái'])}
        </div>
        <div class="kbd-section">
          <h4>Trình chiếu Gehihi Slides</h4>
          ${row('Chọn nhiều đối tượng', ['Shift+Click', 'Kéo khung'])}
          ${row('Nhân bản nhanh khi kéo', ['Alt', 'Kéo chuột'])}
          ${row('Giữ tỉ lệ khi kéo góc', ['Shift', 'Kéo góc'])}
          ${row('Nhân bản / Thêm slide mới', ['Ctrl', 'D / M'])}
          ${row('Dịch chuyển chính xác 1px / 10px', ['↑↓←→', 'Shift+↑↓←→'])}
          ${row('Chuyển đối tượng / Vào sửa chữ', ['Tab', 'Enter'])}
          ${row('Chuyển slide trước / sau', ['PgUp', 'PgDn'])}
          ${row('Xuất tệp đa định dạng / Lệnh nhanh', ['Ctrl+Shift+E', 'Ctrl+K'])}
        </div>
      </div>`
    });
  }

  function renderTitlebar(file) {
    const bar = document.getElementById('titlebar');
    const openTabFiles = ws.openTabs.map((id) => ws.files.find((f) => f.id === id && !f.isTrashed)).filter(Boolean);
    const isSplit = !!(ws.splitView && ws.splitView.enabled && leftFile());

    bar.innerHTML = `
      <div class="app-brand" id="tb-brand" title="Gehihi Office PC v7.3 — 13-inch Tablet Workstation">
        ${window.icon('hub', 22)}<span>Gehihi Office</span>
      </div>
      <div class="qat">
        <button class="qat-btn" id="qat-save" title="Lưu ngay (Ctrl+S)">${window.icon('save', 16)}</button>
        <button class="qat-btn" id="qat-undo" title="Hoàn tác (Ctrl+Z)" ${file ? '' : 'disabled'}>${window.icon('undo', 16)}</button>
        <button class="qat-btn" id="qat-redo" title="Làm lại (Ctrl+Y)" ${file ? '' : 'disabled'}>${window.icon('redo', 16)}</button>
        <button class="qat-btn" id="qat-pdf" title="Xuất PDF / In (Ctrl+P)" ${file ? '' : 'disabled'}>${window.icon('pdf', 16)}</button>
        <button class="qat-btn" id="qat-export" title="Xuất tệp (.docx / .pptx / định dạng khác) — Ctrl+Shift+E" ${file ? '' : 'disabled'}>${window.icon('export', 16)}</button>
      </div>
      <div class="doc-tabs">
        <div class="doc-tab hub-tab ${ws.activeTab === 'hub' ? 'active' : ''}" data-tab="hub">${window.icon('folderLine', 14)}<span>Quản lý tệp</span></div>
        ${openTabFiles.map((f) => {
          const isActive = ws.activeTab === f.id || (isSplit && ws.splitView.rightTabId === f.id);
          return `
          <div class="doc-tab ${isActive ? 'active' : ''}" data-tab="${f.id}" title="${S().escHtml(f.title)} (Chuột phải để chia đôi • Chuột giữa để đóng)">
            ${window.icon(S().fileBadgeIcon(f.type), 15)}
            <span class="doc-tab-title">${S().escHtml(f.title)}</span>
            <button class="doc-tab-close" data-close-tab="${f.id}">${window.icon('close', 11)}</button>
          </div>`;
        }).join('')}
      </div>
      <div class="titlebar-right">
        ${!file ? `<button class="qat-btn tb-pill-btn" id="tb-sync-btn" title="Đồng bộ nhanh danh sách tệp">${window.icon('sync', 13)}<span>Đồng bộ</span></button>` : ''}
        <button class="qat-btn tb-pill-btn" id="tb-cmd-btn" title="Tìm nhanh lệnh & tính năng (Ctrl+K)">
          ${window.icon('search', 13)}<span>Tìm lệnh</span><kbd>Ctrl+K</kbd>
        </button>
        ${file && file.type !== 'pdf' ? `<button class="qat-btn" id="tb-clip-btn" title="Lịch sử bộ nhớ tạm (Ctrl+Shift+H)">${window.icon('clipboardHist', 16)}</button>` : ''}
        <button class="qat-btn" id="tb-split-btn" title="Chia đôi màn hình Split View (Ctrl+\\)" style="${isSplit ? 'background:rgba(128,128,128,0.24);' : ''}">${window.icon('split', 16)}</button>
        ${file ? `<button class="qat-btn" id="tb-ink-btn" title="Lớp chú thích Bút Lenovo (Alt+I)" style="${Ink().toolConfig.enabled ? 'background:rgba(128,128,128,0.24);' : ''}">${window.icon('stylus', 15)}</button>` : ''}
        <button class="qat-btn" id="tb-ai-btn" title="Cài đặt Gemini API (Ctrl+,)">${window.icon('ai', 15)}</button>
        <button class="qat-btn" id="tb-theme-btn" title="Đổi giao diện">${window.icon(ws.uiTheme === 'dark' ? 'moon' : 'theme', 16)}</button>
        <div class="autosave-pill"><span class="autosave-dot"></span><span id="autosave-text">Đã lưu</span></div>
      </div>`;

    bar.querySelector('#tb-brand').onclick = () => { ws.activeTab = 'hub'; scheduleSave(); render(); };
    const tbSync = bar.querySelector('#tb-sync-btn');
    if (tbSync) tbSync.onclick = quickSyncWorkspace;
    bar.querySelector('#qat-save').onclick = () => {
      const f = activeFile();
      if (f) S().recordAutoVersion(f, '', true);
      flushSave();
      toast('Đã lưu tài liệu & ghi mốc an toàn.');
    };
    bar.querySelector('#qat-undo').onclick = () => {
      if (!file) return;
      editorFor(file).undo(file, activeMountEl());
    };
    bar.querySelector('#qat-redo').onclick = () => {
      if (!file) return;
      editorFor(file).redo(file, activeMountEl());
    };
    bar.querySelector('#qat-pdf').onclick = () => { if (file) printDocById(file.id); };
    bar.querySelector('#qat-export').onclick = () => {
      if (!file) return;
      if (file.type === 'pdf') exportDocNative(file.id, 'pdf');
      else window.OfficeExport.openExportDialog(file);
    };
    bar.querySelector('#tb-cmd-btn').onclick = () => window.OfficeCommandPalette.toggle(buildCommandPaletteList);
    const tbClip = bar.querySelector('#tb-clip-btn');
    if (tbClip) tbClip.onclick = openClipboardHistory;
    bar.querySelector('#tb-split-btn').onclick = () => toggleSplitView();
    const inkBtn = bar.querySelector('#tb-ink-btn');
    if (inkBtn) inkBtn.onclick = toggleInkLayer;
    bar.querySelector('#tb-ai-btn').onclick = openAiSettingsModal;
    bar.querySelector('#tb-theme-btn').onclick = promptThemePicker;

    bar.querySelectorAll('[data-tab]').forEach((t) => {
      const tid = t.dataset.tab;
      t.onclick = () => {
        if (tid === 'hub') {
          ws.activeTab = 'hub';
        } else if (ws.splitView.enabled && ws.splitView.activePane === 'right' && ws.activeTab !== 'hub') {
          ws.splitView.rightTabId = tid;
        } else {
          ws.activeTab = tid;
        }
        scheduleSave();
        render();
      };
      t.onauxclick = (e) => {
        if (e.button === 1 && tid !== 'hub') { e.preventDefault(); closeTab(tid); }
      };
      if (tid !== 'hub') {
        t.oncontextmenu = (e) => {
          e.preventDefault();
          showContextMenu([
            { label: 'Mở ở khung bên trái', icon: 'split', action: () => { ws.activeTab = tid; ws.splitView.activePane = 'left'; render(); } },
            { label: 'Mở song song ở khung bên phải (Split View)', icon: 'split', action: () => toggleSplitView(tid) },
            { sep: true },
            { label: 'Đổi tên tệp...', icon: 'edit', action: () => promptRenameFile(tid) },
            { label: 'Nhân bản tệp', icon: 'copy', action: () => duplicateFile(tid) },
            { sep: true },
            { label: 'Đóng tab này', icon: 'close', danger: true, action: () => closeTab(tid) }
          ], e.clientX, e.clientY);
        };
      }
    });
    bar.querySelectorAll('[data-close-tab]').forEach((b) => {
      b.onclick = (e) => { e.stopPropagation(); closeTab(b.dataset.closeTab); };
    });
  }

  function renderStatusbar(file) {
    const sb = document.getElementById('statusbar');

    if (!file) {
      const cnt = ws.files.filter((f) => !f.isTrashed).length;
      const fld = ws.folders.filter((f) => !f.isTrashed).length;
      sb.innerHTML = `
        <div class="status-left"><span>Gehihi Office PC v7.3</span><span>•</span><span>${fld} thư mục, ${cnt} tệp</span></div>
        <div class="status-right">
          <button class="status-btn ${tabletTouchMode ? 'active' : ''}" id="sb-touch-quick" title="Bật/tắt Tablet Touch Mode (nút lớn 44px)">${window.icon('touchMode', 13)} Touch Mode</button>
          <button class="status-btn" id="sb-kbd-help" title="Bảng phím tắt PC (Ctrl+/)">${window.icon('keyboard', 13)} Phím tắt</button>
          <button class="status-btn" id="sb-theme-quick">${window.icon('theme', 12)} Giao diện</button>
        </div>`;
      sb.querySelector('#sb-touch-quick').onclick = () => toggleTabletTouchMode();
      sb.querySelector('#sb-kbd-help').onclick = openShortcutsModal;
      sb.querySelector('#sb-theme-quick').onclick = promptThemePicker;
      return;
    }

    const ed = editorFor(file);
    const z = ed.getZoom(file);

    let modes = '';
    if (file.type === 'word') {
      modes = `<button class="status-btn ${Ink().toolConfig.enabled ? 'active' : ''}" id="sb-m-ink" title="Bút Lenovo (Alt+I)">${window.icon('stylus', 13)} Bút Lenovo</button>
         <button class="status-btn ${window.OfficeWord.isTypewriter(file) ? 'active' : ''}" id="sb-m-tw" title="Focus / Typewriter Mode (Ctrl+Shift+F)">${window.icon('typewriter', 13)} Tập trung</button>
         <button class="status-btn" id="sb-m-split" title="Split View (Ctrl+\\)">${window.icon('split', 13)} Chia đôi</button>`;
    } else if (file.type === 'pdf') {
      modes = `<button class="status-btn ${Ink().toolConfig.enabled ? 'active' : ''}" id="sb-m-ink" title="Bút Lenovo (Alt+I)">${window.icon('stylus', 13)} Bút Lenovo</button>
         <button class="status-btn" id="sb-m-split" title="Split View (Ctrl+\\)">${window.icon('split', 13)} Chia đôi</button>`;
    } else {
      modes = `<button class="status-btn ${Ink().toolConfig.enabled ? 'active' : ''}" id="sb-m-ink" title="Bút Lenovo (Alt+I)">${window.icon('stylus', 13)} Bút Lenovo</button>
         <button class="status-btn" id="sb-m-split" title="Split View (Ctrl+\\)">${window.icon('split', 13)} Chia đôi</button>
         <button class="status-btn" id="sb-m-play" title="Trình chiếu (Shift+F5)">${window.icon('play', 12)} Trình chiếu</button>`;
    }

    sb.innerHTML = `
      <div class="status-left">
        <button type="button" class="status-stats-btn" id="status-stats-left" title="${file.type === 'word' ? 'Bấm để xem thống kê chi tiết văn bản' : 'Thông tin tài liệu'}"></button>
      </div>
      <div class="status-right">
        ${modes}
        <button class="status-btn" id="sb-kbd-help" title="Bảng phím tắt PC (Ctrl+/)">${window.icon('keyboard', 13)}</button>
        <button class="status-btn" id="sb-zoom-fit" title="Thu phóng vừa chiều rộng (Ctrl+Shift+0)">${window.icon('fitPage', 13)}</button>
        <button class="status-btn" id="sb-zoom-minus" title="Thu nhỏ (Ctrl+−)">−</button>
        <input type="range" class="zoom-slider" id="sb-zoom-slider" min="25" max="300" step="5" value="${z}">
        <button class="status-btn" id="sb-zoom-plus" title="Phóng to (Ctrl++)">+</button>
        <button class="status-btn" id="sb-zoom-reset" title="Chọn mức thu phóng / Ctrl+0 về 100%" style="min-width:52px;font-variant-numeric:tabular-nums;">${z}% ▾</button>
      </div>`;

    ed.updateStatsBar(file);

    const statsBtn = sb.querySelector('#status-stats-left');
    if (statsBtn && file.type === 'word' && window.OfficeWord && window.OfficeWord.openWordCountModal) {
      statsBtn.onclick = () => window.OfficeWord.openWordCountModal(file, activeMountEl());
    }
    sb.querySelector('#sb-kbd-help').onclick = openShortcutsModal;
    sb.querySelector('#sb-zoom-fit').onclick = () => fitActiveEditor('width', file, activeMountEl());
    sb.querySelector('#sb-zoom-minus').onclick = () => applyZoom(ed.getZoom(file) - 10, file, activeMountEl(), { showHud: true });
    sb.querySelector('#sb-zoom-plus').onclick = () => applyZoom(ed.getZoom(file) + 10, file, activeMountEl(), { showHud: true });
    sb.querySelector('#sb-zoom-reset').onclick = () => openZoomPickerPopover(file);
    sb.querySelector('#sb-zoom-slider').oninput = (e) => applyZoom(Number(e.target.value), file, activeMountEl(), { showHud: true });

    const spBtn = sb.querySelector('#sb-m-split');
    if (spBtn) spBtn.onclick = () => toggleSplitView();
    const sbInk = sb.querySelector('#sb-m-ink');
    if (sbInk) sbInk.onclick = toggleInkLayer;
    if (file.type === 'word') {
      sb.querySelector('#sb-m-tw').onclick = () => window.OfficeWord.runAction('toggleTypewriter', file, activeMountEl());
    } else if (file.type === 'ppt') {
      sb.querySelector('#sb-m-play').onclick = () => window.OfficePPT.runAction('playCur', file, activeMountEl());
    }
  }

  /* ==================== MAIN WORKSPACE RENDER (SINGLE + DUAL SPLIT VIEW) ==================== */
  function mountEditorIntoPane(mountEl, file, paneId, ribbonHost) {
    if (!mountEl || !file) return;
    mountEl.dataset.fileId = file.id;
    mountEl.dataset.paneId = paneId;
    delete mountEl.dataset.pptPane;
    if (file.type === 'word') {
      window.OfficeWord.render(mountEl, file, { paneId, ribbonHost });
    } else if (file.type === 'pdf') {
      window.OfficePDF.render(mountEl, file, { paneId, ribbonHost });
    } else {
      mountEl.dataset.pptPane = '1';
      window.OfficePPT.render(mountEl, file, { paneId, ribbonHost });
    }
  }

  function render() {
    if (window.OfficeWord && window.OfficeWord.cleanupOverlays) window.OfficeWord.cleanupOverlays();
    if (window.OfficeClipboard) window.OfficeClipboard.hidePasteOptionsPill();
    const lf = leftFile();
    const rf = rightFile();
    const focused = activeFile();

    updateThemeAccent(focused);
    renderTitlebar(focused);

    const workspace = document.getElementById('workspace');
    if (!lf) {
      window.OfficeExplorer.render(workspace, ws);
      renderStatusbar(null);
      return;
    }

    const availableDocs = ws.files.filter((x) => !x.isTrashed && (!x.pin || unlockedSessionIds.has(x.id)));

    if (ws.splitView && ws.splitView.enabled && rf) {
      const ratio = Math.max(30, Math.min(70, Number(ws.splitView.ratio) || 50));
      const actSide = ws.splitView.activePane === 'right' ? 'right' : 'left';

      workspace.innerHTML = `
        <div id="shared-ribbon-host"></div>
        <div class="split-workspace" id="split-workspace" style="--split-ratio:${ratio}%;">
          <section class="split-pane pane-left ${actSide === 'left' ? 'active-pane' : ''}" id="split-pane-left">
            <div class="split-pane-header">
              <span class="pane-focus-dot"></span>
              <span>Khung Trái:</span>
              <select class="pane-doc-select" id="split-sel-left">
                ${availableDocs.map((d) => `<option value="${d.id}" ${d.id === lf.id ? 'selected' : ''}>[${typeLabelShort(d.type)}] ${S().escHtml(d.title)}</option>`).join('')}
              </select>
              <span style="margin-left:auto;font-size:10.5px;color:var(--text-muted);">Alt+1</span>
            </div>
            <div class="pane-body-mount" id="pane-mount-left"></div>
          </section>

          <div class="split-resizer" id="split-resizer" title="Kéo để thay đổi kích thước 2 khung"></div>

          <section class="split-pane pane-right ${actSide === 'right' ? 'active-pane' : ''}" id="split-pane-right">
            <div class="split-pane-header">
              <span class="pane-focus-dot"></span>
              <span>Khung Phải:</span>
              <select class="pane-doc-select" id="split-sel-right">
                ${availableDocs.map((d) => `<option value="${d.id}" ${d.id === rf.id ? 'selected' : ''}>[${typeLabelShort(d.type)}] ${S().escHtml(d.title)}</option>`).join('')}
              </select>
              <button class="icon-act" style="margin-left:auto;width:24px;height:24px;" id="split-swap-btn" title="Đổi vị trí 2 khung">${window.icon('swap', 14)}</button>
              <button class="icon-act" style="width:24px;height:24px;" id="split-close-btn" title="Đóng Split View (Ctrl+\\)">${window.icon('close', 13)}</button>
            </div>
            <div class="pane-body-mount" id="pane-mount-right"></div>
          </section>
        </div>
      `;

      const ribbonHost = document.getElementById('shared-ribbon-host');
      const leftMount = document.getElementById('pane-mount-left');
      const rightMount = document.getElementById('pane-mount-right');

      mountEditorIntoPane(leftMount, lf, 'left', actSide === 'left' ? ribbonHost : null);
      mountEditorIntoPane(rightMount, rf, 'right', actSide === 'right' ? ribbonHost : null);

      document.getElementById('split-pane-left').addEventListener('pointerdown', () => focusSplitPane('left'), { capture: true });
      document.getElementById('split-pane-right').addEventListener('pointerdown', () => focusSplitPane('right'), { capture: true });

      document.getElementById('split-sel-left').onchange = (e) => {
        const nid = e.target.value;
        if (!ws.openTabs.includes(nid)) ws.openTabs.push(nid);
        ws.activeTab = nid; ws.splitView.activePane = 'left'; scheduleSave(); render();
      };
      document.getElementById('split-sel-right').onchange = (e) => {
        const nid = e.target.value;
        if (!ws.openTabs.includes(nid)) ws.openTabs.push(nid);
        ws.splitView.rightTabId = nid; ws.splitView.activePane = 'right'; scheduleSave(); render();
      };
      document.getElementById('split-swap-btn').onclick = swapSplitPanes;
      document.getElementById('split-close-btn').onclick = () => toggleSplitView();

      const resizer = document.getElementById('split-resizer');
      const splitWrap = document.getElementById('split-workspace');
      resizer.onpointerdown = (e) => {
        e.preventDefault();
        resizer.setPointerCapture(e.pointerId);
        resizer.classList.add('dragging');
        const onMove = (ev) => {
          const r = splitWrap.getBoundingClientRect();
          const pct = Math.max(30, Math.min(70, Math.round(((ev.clientX - r.left) / r.width) * 100)));
          ws.splitView.ratio = pct;
          splitWrap.style.setProperty('--split-ratio', pct + '%');
          refreshSlideStages();
        };
        const onUp = () => {
          resizer.classList.remove('dragging');
          resizer.removeEventListener('pointermove', onMove);
          resizer.removeEventListener('pointerup', onUp);
          scheduleSave();
        };
        resizer.addEventListener('pointermove', onMove);
        resizer.addEventListener('pointerup', onUp);
      };
    } else {
      workspace.innerHTML = `
        <div id="shared-ribbon-host"></div>
        <div class="editor-host-single" id="editor-mount-single"></div>
      `;
      mountEditorIntoPane(
        document.getElementById('editor-mount-single'),
        lf,
        'single',
        document.getElementById('shared-ribbon-host')
      );
    }

    renderStatusbar(focused);
  }

  /* ==================== INTRADAY VERSION HISTORY ==================== */
  function openVersionHistory(id) {
    const f = ws.files.find((x) => x.id === id);
    if (!f) return;
    if (!Array.isArray(f.versions)) f.versions = [];

    const renderBody = () => `
      <div style="font-size:12px;color:var(--text-secondary);">Hệ thống tự động ghi lại các mốc chỉnh sửa trong ngày (Auto-Checkpoint) và trước mỗi lần AI thay thế nội dung để bạn tua lại bất cứ lúc nào.</div>
      <div style="display:flex;gap:8px;">
        <input id="vh-note" placeholder="Đặt tên mốc thủ công (VD: Bản trước khi rút gọn...)" style="flex:1;padding:8px 10px;border:1px solid var(--border);border-radius:7px;background:var(--bg-surface);color:var(--text);">
        <button class="btn btn-primary" id="vh-save-now">Lưu mốc ngay</button>
      </div>
      <div style="display:flex;flex-direction:column;gap:8px;max-height:320px;overflow-y:auto;">
        ${f.versions.length ? f.versions.map((v, i) => `
          <div class="bs-card" style="margin:0;padding:10px 12px;display:flex;align-items:center;justify-content:space-between;gap:10px;">
            <div>
              <div style="display:flex;align-items:center;gap:6px;">
                <strong style="font-size:13px;">${S().escHtml(v.label)}</strong>
                <span class="tag-pill" style="background:${v.auto ? 'var(--bg-chrome-2)' : 'var(--accent-light)'};color:${v.auto ? 'var(--text-secondary)' : 'var(--accent)'};">${v.auto ? 'Tự động' : 'Thủ công'}</span>
                ${v.summary ? `<span style="font-size:11px;color:var(--text-muted);">• ${S().escHtml(v.summary)}</span>` : ''}
              </div>
              <div style="font-size:11px;color:var(--text-muted);margin-top:2px;">${S().formatDate(v.savedAt)}</div>
            </div>
            <div style="display:flex;gap:6px;">
              <button class="btn btn-sm btn-primary" data-vh-restore="${i}">Tua lại mốc này</button>
              <button class="btn btn-sm btn-danger" data-vh-del="${i}">Xóa</button>
            </div>
          </div>`).join('') : '<div style="padding:20px;text-align:center;color:var(--text-muted);font-size:12.5px;">Chưa có mốc lịch sử nào. Các mốc tự động sẽ xuất hiện khi bạn soạn thảo hoặc bấm "Lưu mốc ngay".</div>'}
      </div>`;

    showModal({
      title: `Lịch sử phiên bản & Tua lại — ${f.title}`,
      wide: true,
      hideConfirm: true,
      body: renderBody(),
      onOpen: (box, close) => {
        box.querySelector('#vh-save-now').onclick = () => {
          const label = (box.querySelector('#vh-note').value || '').trim() || `Mốc thủ công #${f.versions.length + 1}`;
          S().recordAutoVersion(f, label, true);
          scheduleSave(); close(); openVersionHistory(id); toast('Đã lưu mốc: ' + label);
        };
        box.querySelectorAll('[data-vh-restore]').forEach((b) => {
          b.onclick = () => {
            const v = f.versions[Number(b.dataset.vhRestore)];
            if (!v) return;
            S().recordAutoVersion(f, 'Trước khi tua lại', true);
            if (f.type === 'word') f.wordData = JSON.parse(JSON.stringify(v.snapshot));
            else if (f.type === 'pdf') {
              f.pdfData = S().defaultPdfData(Object.assign({}, f.pdfData, {
                pageInk: JSON.parse(JSON.stringify((v.snapshot && v.snapshot.pageInk) || {})),
                inkVisible: !v.snapshot || v.snapshot.inkVisible !== false
              }));
            } else f.pptData = JSON.parse(JSON.stringify(v.snapshot));
            f.updatedAt = Date.now(); scheduleSave(); close(); render(); toast('Đã tua lại mốc: ' + v.label);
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
        toast(f.pin ? 'Đã bật khóa mật khẩu PIN.' : 'Đã gỡ khóa PIN.');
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
    } else if (f.type === 'pdf') {
      const pd = f.pdfData || S().defaultPdfData();
      const inkCnt = Object.values(pd.pageInk || {}).reduce((sum, arr) => sum + (Array.isArray(arr) ? arr.length : 0), 0);
      previewHtml = `<div style="display:flex;gap:14px;align-items:flex-start;padding:18px;border-radius:10px;border:1px solid var(--border);background:var(--bg-chrome);">
        ${window.icon('pdfBadge', 56)}
        <div style="flex:1;line-height:1.6;">
          <div style="font-size:16px;font-weight:700;">${S().escHtml(f.title)}.pdf</div>
          <div style="font-size:12.5px;color:var(--text-secondary);"><b>${pd.pageCount || 1}</b> trang • <b>${S().formatBytes(pd.byteSize || 0)}</b> • <b>${inkCnt}</b> nét chú thích bút cảm ứng</div>
          ${pd.textPreview ? `<div style="margin-top:8px;padding:10px;border-radius:7px;background:#FFFFFF;color:#1E293B;font-size:12.5px;border:1px solid var(--border-light);">${S().escHtml(pd.textPreview)}…</div>` : `<div style="margin-top:8px;font-size:12px;color:var(--text-muted);">Mở bằng PDF Viewer để xem sắc nét, phóng to và viết chú thích Bút Lenovo.</div>`}
        </div>
      </div>`;
    } else {
      const sl = f.pptData && f.pptData.slides && f.pptData.slides[0];
      const dims = f.pptData && f.pptData.aspect === '4:3' ? { w: 960, h: 720 } : { w: 960, h: 540 };
      const scale = 560 / dims.w;
      previewHtml = sl ? `<div style="display:flex;justify-content:center;"><div style="width:560px;height:${Math.round(dims.h * scale)}px;position:relative;overflow:hidden;border-radius:6px;border:1px solid var(--border);background:${sl.bgGrad || sl.bg || '#FFF'};"><div style="width:${dims.w}px;height:${dims.h}px;transform:scale(${scale});transform-origin:top left;pointer-events:none;">${window.OfficePPT.renderSlideInner(sl, false)}</div></div></div><div style="text-align:center;font-size:12px;color:var(--text-muted);margin-top:8px;">Tổng cộng ${f.pptData.slides.length} slide</div>` : '';
    }
    showModal({
      title: `Xem nhanh: ${f.title}`,
      wide: true,
      body: `
        ${previewHtml}
        <div style="display:flex;justify-content:flex-end;gap:8px;">
          <button type="button" class="btn btn-sm" id="qp-open-split">${window.icon('split', 14)} Mở sang khung bên phải (Split View)</button>
        </div>
      `,
      confirmText: f.type === 'pdf' ? 'Mở PDF Viewer' : 'Mở chỉnh sửa',
      onOpen: (box, close) => {
        box.querySelector('#qp-open-split').onclick = () => { close(); toggleSplitView(f.id); };
      },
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
      const kindLabel = file.type === 'word' ? 'Gehihi Docs (.docx / .doc)' : file.type === 'pdf' ? 'Tài liệu PDF (.pdf)' : 'Gehihi Slides (.pptx)';
      bodyHtml = `
        <h2 class="bs-heading">Thông tin tài liệu</h2>
        <div class="bs-card">
          <div style="display:flex;align-items:center;gap:14px;margin-bottom:14px;">
            ${window.icon(S().fileBadgeIcon(file.type), 46)}
            <div><div style="font-size:19px;font-weight:700;">${S().escHtml(file.title)}</div><div style="font-size:12.5px;color:var(--text-muted);">${kindLabel} • ${sz}</div></div>
          </div>
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            <button class="btn" id="bs-rename">${window.icon('edit', 15)} Đổi tên</button>
            <button class="btn" id="bs-dup">${window.icon('copy', 15)} Nhân bản</button>
            <button class="btn" id="bs-split">${window.icon('split', 15)} Chia đôi màn hình</button>
            <button class="btn" id="bs-tag">${window.icon('tag', 15)} Gắn thẻ màu</button>
            <button class="btn" id="bs-pin">${window.icon(file.pin ? 'unlock' : 'lock', 15)} ${file.pin ? 'Quản lý PIN' : 'Khóa PIN'}</button>
            <button class="btn" id="bs-ver">${window.icon('history', 15)} Lịch sử phiên bản (${(file.versions || []).length})</button>
          </div>
        </div>
        <div class="bs-card" style="font-size:13px;line-height:1.9;">
          <div><strong>Ngày tạo:</strong> ${S().formatDate(file.createdAt)}</div>
          <div><strong>Sửa gần nhất:</strong> ${S().formatDate(file.updatedAt)}</div>
          <div><strong>Phiên bản:</strong> Gehihi Office PC v7.3.0 — 13-inch Tablet Workstation (Pro Stylus Studio: 4 đầu bút + Hộp bút nhanh, 16 hình khối + Hold-to-Snap, Tẩy 3 chế độ + Scribble Erase, Lasso xoay &amp; hành động nổi, Cử chỉ 2/3 ngón)</div>
        </div>`;
    } else if (backstageTab === 'export' && file) {
      const shareExt = file.type === 'word' ? '.docx' : file.type === 'ppt' ? '.pptx' : '.pdf';
      const cardsHtml = file.type === 'pdf'
        ? `<button class="quick-card" id="bs-exp-pdf">${window.icon('pdf', 32)}<div class="quick-card-text"><strong>Xuất PDF / In</strong><span>Hỗ trợ gộp cả chú thích Bút Lenovo</span></div></button>
           <button class="quick-card" id="bs-exp-orig-pdf">${window.icon('pdfBadge', 32)}<div class="quick-card-text"><strong>Lưu tệp PDF gốc</strong><span>Xuất nguyên bản .pdf ra máy tính bảng</span></div></button>`
        : (window.OfficeExport.FORMATS[file.type] || []).map((f) => `<button class="quick-card" data-bs-exp-fmt="${f[0]}">${window.icon(f[3], 32)}<div class="quick-card-text"><strong>${f[1]}</strong><span>${f[2]}</span></div></button>`).join('');
      bodyHtml = `<h2 class="bs-heading">Xuất tệp &amp; Chia sẻ</h2>
        <div class="bs-export-grid">
          ${cardsHtml}
          <button class="quick-card" id="bs-exp-share">${window.icon('share', 32)}<div class="quick-card-text"><strong>Chia sẻ ngay (${shareExt})</strong><span>Gửi qua Zalo, Gmail, Drive...</span></div></button>
        </div>`;
    } else if (backstageTab === 'theme') {
      bodyHtml = `<h2 class="bs-heading">Giao diện &amp; Trợ lý AI</h2>
        <div class="bs-card">
          <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;">
            <div><strong>Google Gemini API (Free Tier - BYOK)</strong><div style="font-size:12px;color:var(--text-muted);margin-top:2px;">Model hiện tại: <b>${S().escHtml(G().getConfig().model)}</b> • Trạng thái: ${G().isConfigured() ? '<span style="color:var(--success);font-weight:600;">Đã nhập API Key</span>' : '<span style="color:var(--warn);font-weight:600;">Chưa nhập Key</span>'}</div></div>
            <button class="btn btn-primary" id="bs-open-ai-cfg">${window.icon('ai', 15)} Mở Cài đặt Gemini API</button>
          </div>
        </div>
        <div class="bs-export-grid">
          ${S().UI_THEMES.map((t) => `<button class="quick-card" data-bs-ui="${t.id}" style="border-color:${ws.uiTheme === t.id ? 'var(--accent)' : 'var(--border-light)'};">
            ${window.icon(t.id === 'dark' ? 'moon' : 'theme', 30)}
            <div class="quick-card-text"><strong>${t.label} ${ws.uiTheme === t.id ? '✓' : ''}</strong><span>${t.desc}</span></div>
          </button>`).join('')}
        </div>`;
    } else {
      bodyHtml = `<h2 class="bs-heading">Tạo tài liệu mới (14 mẫu Docs &amp; Slides)</h2>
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
          <button class="bs-item ${backstageTab === 'info' ? 'active' : ''}" data-bs-tab="info">${window.icon('info', 17)}<span>Thông tin &amp; Lịch sử</span></button>
          <button class="bs-item" id="bs-save">${window.icon('save', 17)}<span>Lưu ngay</span></button>
          <button class="bs-item ${backstageTab === 'export' ? 'active' : ''}" data-bs-tab="export">${window.icon('export', 17)}<span>Xuất tệp &amp; Chia sẻ</span></button>
          <button class="bs-item" id="bs-print">${window.icon('pdf', 17)}<span>In / Xuất PDF</span></button>
          <div class="bs-sep"></div>
          <button class="bs-item" id="bs-close-doc">${window.icon('close', 17)}<span>Đóng tệp này</span></button>` : ''}
        <button class="bs-item" id="bs-gemini-direct">${window.icon('ai', 17)}<span>Cài đặt Gemini API</span></button>
        <button class="bs-item ${backstageTab === 'theme' ? 'active' : ''}" data-bs-tab="theme">${window.icon('theme', 17)}<span>Giao diện &amp; Dark Mode</span></button>
        <button class="bs-item" id="bs-backup">${window.icon('folderLine', 17)}<span>Sao lưu (.pcoffice)</span></button>
      </nav>
      <main class="backstage-body">${bodyHtml}</main>`;
    document.body.appendChild(ov);

    ov.querySelector('#bs-close').onclick = closeBackstage;
    ov.querySelector('#bs-go-hub').onclick = () => { closeBackstage(); ws.activeTab = 'hub'; render(); };
    ov.querySelector('#bs-import').onclick = () => { closeBackstage(); importFromDevice(); };
    ov.querySelector('#bs-backup').onclick = () => exportWorkspaceBackup();
    ov.querySelector('#bs-gemini-direct').onclick = () => { closeBackstage(); openAiSettingsModal(); };
    const aiSubBtn = ov.querySelector('#bs-open-ai-cfg');
    if (aiSubBtn) aiSubBtn.onclick = () => { closeBackstage(); openAiSettingsModal(); };
    ov.querySelectorAll('[data-bs-tab]').forEach((b) => { b.onclick = () => { backstageTab = b.dataset.bsTab; renderBackstage(); }; });
    ov.querySelectorAll('[data-bs-tpl]').forEach((b) => { b.onclick = () => { closeBackstage(); createFromTemplate(b.dataset.bsTpl, null); }; });
    ov.querySelectorAll('[data-bs-ui]').forEach((b) => { b.onclick = () => { setUiTheme(b.dataset.bsUi); renderBackstage(); }; });

    if (file) {
      const bind = (id, fn) => { const x = ov.querySelector(id); if (x) x.onclick = fn; };
      bind('#bs-save', () => { S().recordAutoVersion(file, '', true); flushSave(); toast('Đã lưu tài liệu.'); });
      bind('#bs-print', () => { closeBackstage(); printDocById(file.id); });
      bind('#bs-close-doc', () => { closeBackstage(); closeTab(file.id); });
      bind('#bs-rename', () => { closeBackstage(); promptRenameFile(file.id); });
      bind('#bs-dup', () => { closeBackstage(); duplicateFile(file.id); });
      bind('#bs-split', () => { closeBackstage(); toggleSplitView(); });
      bind('#bs-tag', () => { closeBackstage(); promptSetTag(file.id); });
      bind('#bs-pin', () => { closeBackstage(); promptSetPin(file.id); });
      bind('#bs-ver', () => { closeBackstage(); openVersionHistory(file.id); });
      bind('#bs-exp-pdf', () => { closeBackstage(); printDocById(file.id); });
      bind('#bs-exp-orig-pdf', () => exportDocNative(file.id, 'pdf'));
      ov.querySelectorAll('[data-bs-exp-fmt]').forEach((btn) => {
        btn.onclick = () => { closeBackstage(); window.OfficeExport.exportAs(file, btn.dataset.bsExpFmt); };
      });
      bind('#bs-exp-share', () => shareDocById(file.id));
    }
  }

  /* ==================== CRUD, DOC SOURCES FOR SLIDES AI, EXPORT & PDF ==================== */
  function getAvailableDocsForAi() {
    const openSet = new Set(ws.openTabs);
    return ws.files
      .filter((f) => !f.isTrashed && f.type === 'word' && (!f.pin || unlockedSessionIds.has(f.id)))
      .sort((a, b) => (Number(openSet.has(b.id)) - Number(openSet.has(a.id))) || (b.updatedAt - a.updatedAt))
      .map((f) => ({
        id: f.id,
        title: f.title,
        isOpen: openSet.has(f.id),
        plainText: S().stripTags((f.wordData && f.wordData.html) || '')
      }));
  }

  function openFile(id, inRightSplit = false) {
    const f = ws.files.find((x) => x.id === id && !x.isTrashed);
    if (!f) return;
    if (f.pin && !unlockedSessionIds.has(f.id)) {
      showModal({
        title: `Mở khóa "${f.title}"`,
        body: '<div class="form-row"><label>Tệp này được bảo vệ bằng mật khẩu PIN</label><input id="unlock-pin" type="password" inputmode="numeric" placeholder="Nhập mã PIN..."></div>',
        confirmText: 'Mở khóa',
        onConfirm: () => {
          const v = (document.getElementById('unlock-pin').value || '').trim();
          if (v === f.pin) { unlockedSessionIds.add(f.id); openFile(id, inRightSplit); }
          else toast('Sai mã PIN!');
        }
      });
      return;
    }
    f.openCount = (f.openCount || 0) + 1;
    f.lastOpenedAt = Date.now();
    if (!ws.openTabs.includes(id)) ws.openTabs.push(id);
    if (inRightSplit && leftFile()) {
      ws.splitView.enabled = true;
      ws.splitView.rightTabId = id;
      ws.splitView.activePane = 'right';
    } else {
      ws.activeTab = id;
    }
    scheduleSave(); render();
  }

  function togglePinFile(id) {
    const f = ws.files.find((x) => x.id === id);
    if (!f) return;
    f.pinned = !f.pinned;
    scheduleSave();
    render();
    toast(f.pinned ? `Đã ghim "${f.title}" vào Ghim nhanh.` : `Đã bỏ ghim "${f.title}".`);
  }

  function quickSyncWorkspace() {
    flushSave();
    const fresh = S().loadWorkspace();
    let added = 0;
    if (fresh && Array.isArray(fresh.files)) {
      fresh.files.forEach((nf) => {
        const idx = ws.files.findIndex((x) => x.id === nf.id);
        if (idx < 0) {
          ws.files.push(nf);
          added++;
        } else if ((nf.updatedAt || 0) > (ws.files[idx].updatedAt || 0)) {
          ws.files[idx] = nf;
        }
      });
    }
    if (fresh && Array.isArray(fresh.folders)) {
      fresh.folders.forEach((nf) => {
        if (!ws.folders.some((x) => x.id === nf.id)) ws.folders.push(nf);
      });
    }
    if (window.OfficeExplorer && window.OfficeExplorer.state) {
      window.OfficeExplorer.state.sortBy = 'updatedAt';
      window.OfficeExplorer.state.sortDir = 'desc';
    }
    const activeCnt = ws.files.filter((f) => !f.isTrashed).length;
    render();
    toast(`✓ Đồng bộ nhanh hoàn tất — Đã quét ${activeCnt} tệp${added ? ` (+${added} tệp mới)` : ''}.`);
  }

  function closeTab(id) {
    flushSave();
    ws.openTabs = ws.openTabs.filter((x) => x !== id);
    if (ws.splitView && ws.splitView.rightTabId === id) {
      ws.splitView.rightTabId = null;
      ws.splitView.enabled = false;
      ws.splitView.activePane = 'left';
    }
    if (ws.activeTab === id) {
      ws.activeTab = ws.openTabs.length ? ws.openTabs[ws.openTabs.length - 1] : 'hub';
    }
    scheduleSave(); render();
  }

  function createFromTemplate(tplId, folderId) {
    const tpl = [...S().WORD_TEMPLATES, ...S().PPT_TEMPLATES].find((t) => t.id === tplId);
    if (!tpl) return;
    const now = Date.now();
    const doc = { id: S().uid(tpl.type === 'word' ? 'doc' : 'ppt'), title: tpl.name, type: tpl.type, folderId: folderId || null, tag: '', starred: false, pinned: false, openCount: 0, isTrashed: false, pin: '', versions: [], createdAt: now, updatedAt: now };
    if (tpl.type === 'word') doc.wordData = tpl.create(); else doc.pptData = tpl.create();
    ws.files.unshift(doc); openFile(doc.id); toast(`Đã tạo "${doc.title}"`);
  }

  function showCreateBottomSheet(folderId) {
    const old = document.getElementById('create-bottom-sheet');
    if (old) old.remove();
    const bd = document.createElement('div');
    bd.className = 'bottom-sheet-backdrop';
    bd.id = 'create-bottom-sheet';
    bd.innerHTML = `
      <div class="bottom-sheet-panel" role="dialog" aria-label="Tạo mới hoặc nhập tệp">
        <div class="bottom-sheet-handle"></div>
        <div class="bottom-sheet-head">
          <div>
            <h3>Tạo mới cùng Gehihi Office PC</h3>
            <span>Chọn nhanh định dạng làm việc chuẩn PC cho máy tính bảng 13 inch</span>
          </div>
          <button type="button" class="icon-act" id="bs-sheet-close">${window.icon('close', 17)}</button>
        </div>
        <div class="bottom-sheet-grid">
          <button type="button" class="bs-choice-card docs" id="bs-new-docs">
            <div class="bs-choice-ico">${window.icon('wordBadge', 40)}</div>
            <div class="bs-choice-text">
              <strong>Tạo Gehihi Docs mới</strong>
              <span>Khổ A4 chuẩn PC • 5 tab Ribbon, KaTeX &amp; AI tại con trỏ</span>
            </div>
          </button>
          <button type="button" class="bs-choice-card slides" id="bs-new-slides">
            <div class="bs-choice-ico">${window.icon('pptBadge', 40)}</div>
            <div class="bs-choice-text">
              <strong>Tạo Gehihi Slides mới</strong>
              <span>Tỉ lệ 16:9 • Smart Alignment Guides &amp; chuyển cảnh mượt</span>
            </div>
          </button>
          <button type="button" class="bs-choice-card import" id="bs-import-file">
            <div class="bs-choice-ico">${window.icon('import', 34)}</div>
            <div class="bs-choice-text">
              <strong>Nhập tệp .docx, .pptx, .pdf từ thiết bị</strong>
              <span>Mở sạch giữ nguyên định dạng &amp; viết chú thích Bút Lenovo</span>
            </div>
          </button>
        </div>
        <div class="bottom-sheet-foot">
          <button type="button" class="btn btn-sm btn-ghost" id="bs-open-gallery">${window.icon('template', 14)} Hoặc chọn từ kho 14 mẫu báo cáo, công văn &amp; slide có sẵn →</button>
        </div>
      </div>`;
    document.body.appendChild(bd);
    const close = () => bd.remove();
    bd.onclick = (e) => { if (e.target === bd) close(); };
    bd.querySelector('#bs-sheet-close').onclick = close;
    bd.querySelector('#bs-new-docs').onclick = () => { close(); createFromTemplate('w-blank', folderId); };
    bd.querySelector('#bs-new-slides').onclick = () => { close(); createFromTemplate('p-blank', folderId); };
    bd.querySelector('#bs-import-file').onclick = () => { close(); importFromDevice(); };
    bd.querySelector('#bs-open-gallery').onclick = () => { close(); showCreateDialog(folderId); };
  }

  function showCreateDialog(folderId) {
    showModal({
      title: 'Chọn mẫu Gehihi Docs / Slides (14 mẫu)', wide: true,
      body: `<div class="form-row"><label>Tên tài liệu</label><input id="new-doc-name" value="Tài liệu mới"></div>
        <div class="form-row"><label>Chọn loại &amp; mẫu (Docs &amp; Slides)</label>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;max-height:270px;overflow-y:auto;">
            ${[...S().WORD_TEMPLATES, ...S().PPT_TEMPLATES].map((t, i) => `
              <label style="display:flex;align-items:center;gap:8px;border:1px solid var(--border-light);padding:8px 10px;border-radius:7px;cursor:pointer;">
                <input type="radio" name="new-tpl" value="${t.id}" ${i === 0 ? 'checked' : ''}>
                ${window.icon(t.type === 'word' ? 'wordBadge' : 'pptBadge', 20)}
                <div><div style="font-weight:600;font-size:12.5px;">${S().escHtml(t.name)}</div><div style="font-size:10.5px;color:var(--text-muted);">${t.type === 'word' ? 'Gehihi Docs' : 'Gehihi Slides'}</div></div>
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
  function cleanupFileBlobs(f) {
    if (!f || f.type !== 'pdf' || !f.pdfData) return;
    if (f.pdfData.blobName && S().hasNative() && window.NativeOffice.deleteBlobFile) {
      try { window.NativeOffice.deleteBlobFile(f.pdfData.blobName); } catch (_) {}
    }
    if (f.pdfData.browserBlobId && S().deleteBrowserBlob) {
      S().deleteBrowserBlob(f.pdfData.browserBlobId).catch(() => {});
    }
  }

  async function duplicateFile(id) {
    const f = ws.files.find((x) => x.id === id); if (!f) return;
    const copy = JSON.parse(JSON.stringify(f));
    copy.id = S().uid(f.type === 'word' ? 'doc' : f.type === 'pdf' ? 'pdf' : 'ppt');
    copy.title = f.title + ' (Bản sao)';
    copy.createdAt = Date.now();
    copy.updatedAt = Date.now();
    if (f.type === 'pdf' && copy.pdfData) {
      if (copy.pdfData.blobName && S().hasNative() && window.NativeOffice.cloneBlobFile) {
        const nb = window.NativeOffice.cloneBlobFile(copy.pdfData.blobName);
        if (nb) {
          copy.pdfData.blobName = nb;
          copy.pdfData.blobUrl = 'https://appassets.androidplatform.net/blobs/' + nb;
        }
      } else if (copy.pdfData.browserBlobId && S().cloneBrowserBlob) {
        const nid = S().uid('pdfblob');
        await S().cloneBrowserBlob(copy.pdfData.browserBlobId, nid);
        copy.pdfData.browserBlobId = nid;
      }
    }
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
  function trashFiles(ids) { ids.forEach((id) => { const f = ws.files.find((x) => x.id === id); if (f) f.isTrashed = true; closeTab(id); }); scheduleSave(); render(); toast(`Đã chuyển ${ids.length} tệp vào Thùng rác.`); }
  function restoreFile(id) { const f = ws.files.find((x) => x.id === id); if (f) { f.isTrashed = false; scheduleSave(); render(); } }
  function deleteFilePermanently(id, silent = false) {
    const victim = ws.files.find((x) => x.id === id);
    cleanupFileBlobs(victim);
    ws.files = ws.files.filter((x) => x.id !== id);
    ws.openTabs = ws.openTabs.filter((t) => t !== id);
    if (ws.activeTab === id) ws.activeTab = 'hub';
    scheduleSave(); if (!silent) render();
  }
  function emptyTrash() {
    if (!confirm('Xóa vĩnh viễn toàn bộ Thùng rác?')) return;
    ws.files.filter((f) => f.isTrashed).forEach(cleanupFileBlobs);
    ws.files = ws.files.filter((f) => !f.isTrashed);
    ws.folders = ws.folders.filter((f) => !f.isTrashed);
    scheduleSave(); render(); toast('Đã dọn sạch Thùng rác.');
  }

  function safeName(title) { return (title || 'OfficeDocument').replace(/[\\/:*?"<>|]/g, '_'); }
  function exportDocNative(id, fmt) {
    const f = ws.files.find((x) => x.id === id); if (!f) return;
    if (f.type === 'word') {
      if (fmt === 'doc') S().exportFile(safeName(f.title) + '.doc', 'application/msword', S().buildWordDocFile(f));
      else if (fmt === 'txt') S().exportFile(safeName(f.title) + '.txt', 'text/plain', S().buildWordTxtFile(f));
      else S().exportFile(safeName(f.title) + '.html', 'text/html', S().buildWordHtmlFile(f));
    } else if (f.type === 'pdf') {
      if (S().hasNative() && f.pdfData && f.pdfData.blobName && window.NativeOffice.exportBlobToDevice) {
        window.NativeOffice.exportBlobToDevice(f.pdfData.blobName, safeName(f.title) + '.pdf', 'application/pdf');
      } else {
        S().loadPdfBytes(f).then((u8) => {
          const blob = new Blob([u8], { type: 'application/pdf' });
          const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = safeName(f.title) + '.pdf';
          document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 200);
        }).catch((err) => toast((err && err.message) || 'Không thể tải tệp PDF gốc.'));
      }
    } else {
      S().exportFile(safeName(f.title) + '.html', 'text/html', S().buildPptHtmlFile(f, (sl) => window.OfficePPT.renderSlideInner(sl, false)));
    }
  }
  function shareDocById(id) {
    const f = ws.files.find((x) => x.id === id); if (!f) return;
    if (f.type === 'word' || f.type === 'ppt') {
      window.OfficeExport.shareAs(f);
    } else if (f.type === 'pdf') {
      if (S().hasNative() && f.pdfData && f.pdfData.blobName && window.NativeOffice.shareBlobFile) {
        window.NativeOffice.shareBlobFile(f.pdfData.blobName, safeName(f.title) + '.pdf', 'application/pdf');
      } else {
        toast('Chia sẻ hệ thống hoạt động trên ứng dụng Android APK.');
      }
    }
  }
  function exportWorkspaceBackup() {
    S().exportFile('GehihiOfficePC-Backup-' + new Date().toISOString().slice(0, 10) + '.pcoffice', 'application/json', JSON.stringify({ ...ws, exportedAt: Date.now() }, null, 2));
  }
  function registerImportedWordFile({ title, html }) {
    const folderId = (window.OfficeExplorer && window.OfficeExplorer.state.section === 'files')
      ? (window.OfficeExplorer.state.currentFolderId || null) : null;
    const now = Date.now();
    const doc = {
      id: S().uid('doc'), title: title || 'Tài liệu nhập', type: 'word',
      folderId, tag: '', starred: false, pinned: false, openCount: 0, isTrashed: false, pin: '',
      versions: [], createdAt: now, updatedAt: now,
      wordData: S().defaultWordData(html || '<p><br></p>')
    };
    ws.files.unshift(doc);
    scheduleSave(doc);
    openFile(doc.id);
    toast('Đã mở Gehihi Docs "' + doc.title + '"');
    return doc;
  }
  function registerImportedPdfFile({ title, pdfData }) {
    const folderId = (window.OfficeExplorer && window.OfficeExplorer.state.section === 'files')
      ? (window.OfficeExplorer.state.currentFolderId || null) : null;
    const now = Date.now();
    const doc = {
      id: S().uid('pdf'), title: title || 'Tài liệu PDF', type: 'pdf',
      folderId, tag: '', starred: false, pinned: false, openCount: 0, isTrashed: false, pin: '',
      versions: [], createdAt: now, updatedAt: now,
      pdfData: S().defaultPdfData(pdfData || {})
    };
    ws.files.unshift(doc);
    scheduleSave(doc);
    openFile(doc.id);
    toast('Đã mở PDF "' + doc.title + '" (' + (doc.pdfData.pageCount || 1) + ' trang)');
    return doc;
  }
  function registerImportedPptFile({ title, pptData }) {
    const folderId = (window.OfficeExplorer && window.OfficeExplorer.state.section === 'files')
      ? (window.OfficeExplorer.state.currentFolderId || null) : null;
    const now = Date.now();
    const doc = {
      id: S().uid('ppt'), title: title || 'Bản trình chiếu nhập', type: 'ppt',
      folderId, tag: '', starred: false, pinned: false, openCount: 0, isTrashed: false, pin: '',
      versions: [], createdAt: now, updatedAt: now,
      pptData: pptData || { themeId: 'office-light', aspect: '16:9', slides: [S().makeSlide()] }
    };
    ws.files.unshift(doc);
    scheduleSave(doc);
    openFile(doc.id);
    toast('Đã mở Gehihi Slides "' + doc.title + '" (' + doc.pptData.slides.length + ' slide)');
    return doc;
  }
  function restoreWorkspaceBackupObject(parsed, fileName) {
    if (!parsed || !Array.isArray(parsed.files)) return;
    parsed.files.forEach((f) => { if (!ws.files.some((x) => x.id === f.id)) ws.files.push(f); });
    (parsed.folders || []).forEach((fld) => { if (!ws.folders.some((x) => x.id === fld.id)) ws.folders.push(fld); });
    scheduleSave(); render(); toast('Đã khôi phục sao lưu từ "' + (fileName || 'bản sao lưu') + '"');
  }
  function importFromDevice() {
    window.OfficeFileDispatcher.openFilePicker();
  }
  async function printDocById(id) {
    const f = ws.files.find((x) => x.id === id); if (!f) return;
    try {
      if (f.type === 'pdf') toast('Đang chuẩn bị các trang PDF kèm chú thích...');
      const stage = document.getElementById('print-stage');
      const result = await Promise.resolve(editorFor(f).buildPrintStage(f));
      const isLand = !!result.landscape;

      // Dynamically enforce exact A4 orientation & zero default margin for Android PrintManager & PDF export
      let pageStyle = document.getElementById('print-page-style');
      if (!pageStyle) {
        pageStyle = document.createElement('style');
        pageStyle.id = 'print-page-style';
        document.head.appendChild(pageStyle);
      }
      pageStyle.textContent = `@page { size: ${isLand ? '297mm 210mm' : '210mm 297mm'}; margin: 0; }`;

      stage.classList.toggle('print-landscape', isLand);
      stage.classList.toggle('print-portrait', !isLand);
      stage.innerHTML = result.html;

      // Wait for embedded images (PDF pages, slide photos, charts) to decode fully before printing
      const imgs = Array.from(stage.querySelectorAll('img'));
      if (imgs.length) {
        await Promise.all(imgs.map((img) => {
          if (img.complete && img.naturalWidth > 0) return Promise.resolve();
          if (typeof img.decode === 'function') {
            return img.decode().catch(() => {});
          }
          return new Promise((res) => {
            img.addEventListener('load', res, { once: true });
            img.addEventListener('error', res, { once: true });
          });
        }));
      }
      // Wait 2 frames for SVG ink overlays & CSS transforms to paint cleanly in WebView
      await new Promise((res) => requestAnimationFrame(() => requestAnimationFrame(res)));

      if (S().hasNative()) window.NativeOffice.printDocument(safeName(f.title), isLand);
      else window.print();
    } catch (err) {
      toast('Lỗi xuất PDF / In: ' + ((err && err.message) || 'Không xác định'));
    }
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

  /* ==================== GLOBAL PC KEYBOARD, MOUSE ZOOM & CANVAS PAN ==================== */
  let spacePanReady = false;

  function isEditableTarget(el) {
    if (!el) return false;
    const tag = (el.tagName || '').toUpperCase();
    return tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || !!el.isContentEditable;
  }

  function resolvePaneFromTarget(target) {
    const rightMount = target && target.closest ? target.closest('#pane-mount-right') : null;
    if (rightMount && ws.splitView && ws.splitView.enabled) {
      const rf = rightFile();
      if (rf) return { file: rf, mount: rightMount };
    }
    const leftMount = target && target.closest ? target.closest('#pane-mount-left, #editor-mount-single') : null;
    if (leftMount) {
      const lf = leftFile();
      if (lf) return { file: lf, mount: leftMount };
    }
    return { file: activeFile(), mount: activeMountEl() };
  }

  // Smooth Ctrl + Mouse Wheel / Touchpad Pinch Zoom (anchored around cursor)
  window.addEventListener('wheel', (e) => {
    if (!e.ctrlKey && !e.metaKey) return;
    const { file, mount } = resolvePaneFromTarget(e.target);
    if (!file || !mount) return;
    if (window.OfficePPT && window.OfficePPT.isOverlayOpen && window.OfficePPT.isOverlayOpen()) return;
    e.preventDefault();
    const ed = editorFor(file);
    const cur = ed.getZoom(file);
    const absY = Math.abs(e.deltaY);
    const step = absY < 36 ? Math.max(2, Math.min(8, Math.round(absY * 0.45))) : 10;
    const dir = e.deltaY < 0 ? 1 : -1;
    const next = Math.max(25, Math.min(300, cur + dir * step));
    applyZoom(next, file, mount, { anchorX: e.clientX, anchorY: e.clientY, showHud: true });
  }, { passive: false });

  // Middle-Mouse Drag OR Space + Left-Drag Canvas Panning (Word / PowerPoint / PDF)
  document.addEventListener('pointerdown', (e) => {
    const scroller = e.target && e.target.closest ? e.target.closest('.word-scroller, .ppt-stage-scroller, .pdf-scroller') : null;
    if (!scroller) return;
    const middleBtn = e.button === 1;
    const spaceDrag = e.button === 0 && spacePanReady;
    if (!middleBtn && !spaceDrag) return;
    e.preventDefault();
    const startX = e.clientX, startY = e.clientY;
    const startSL = scroller.scrollLeft, startST = scroller.scrollTop;
    scroller.classList.add('is-panning');
    const onMove = (ev) => {
      scroller.scrollLeft = startSL - (ev.clientX - startX);
      scroller.scrollTop = startST - (ev.clientY - startY);
    };
    const onUp = () => {
      scroller.classList.remove('is-panning');
      document.removeEventListener('pointermove', onMove);
      document.removeEventListener('pointerup', onUp);
      document.removeEventListener('pointercancel', onUp);
    };
    document.addEventListener('pointermove', onMove);
    document.addEventListener('pointerup', onUp);
    document.addEventListener('pointercancel', onUp);
  });

  document.addEventListener('keyup', (e) => {
    if (e.code === 'Space' && spacePanReady) {
      spacePanReady = false;
      document.querySelectorAll('.is-pan-ready').forEach((n) => n.classList.remove('is-pan-ready'));
    }
  });

  document.addEventListener('keydown', (e) => {
    const mod = e.ctrlKey || e.metaKey;
    const k = (e.key || '').toLowerCase();

    if (e.code === 'Space' && !mod && !e.altKey && !e.shiftKey && !isEditableTarget(e.target)) {
      const f = activeFile();
      if (f && (!window.OfficePPT || !window.OfficePPT.isOverlayOpen())) {
        e.preventDefault();
        if (!spacePanReady) {
          spacePanReady = true;
          document.querySelectorAll('.word-scroller, .ppt-stage-scroller, .pdf-scroller').forEach((n) => n.classList.add('is-pan-ready'));
        }
        return;
      }
    }

    if (mod && e.shiftKey && k === 'e') {
      const f = activeFile();
      if (f && f.type !== 'pdf') {
        e.preventDefault();
        window.OfficeExport.openExportDialog(f);
        return;
      }
    }
    if (mod && e.shiftKey && k === 'h') {
      e.preventDefault();
      openClipboardHistory();
      return;
    }
    if (mod && (e.key === '/' || e.key === '?')) {
      e.preventDefault();
      openShortcutsModal();
      return;
    }
    if (mod && !e.altKey && !e.shiftKey && k === 'k') {
      e.preventDefault();
      window.OfficeCommandPalette.toggle(buildCommandPaletteList);
      return;
    }
    if (mod && e.key === '\\') {
      e.preventDefault();
      toggleSplitView();
      return;
    }
    if (e.altKey && !mod && (e.key === '1' || e.key === '2')) {
      e.preventDefault();
      focusSplitPane(e.key === '1' ? 'left' : 'right');
      return;
    }
    if (e.altKey && !mod && k === 'i') {
      e.preventDefault();
      toggleInkLayer();
      return;
    }
    if (mod && e.key === ',') {
      e.preventDefault();
      openAiSettingsModal();
      return;
    }
    if (mod && k === 's') {
      e.preventDefault();
      const f = activeFile();
      if (f) S().recordAutoVersion(f, '', true);
      flushSave();
      toast('Đã lưu tài liệu.');
      return;
    }
    if (mod && k === 'n') {
      e.preventDefault();
      showCreateDialog(null);
      return;
    }
    if (mod && k === 'o' && !e.shiftKey) {
      e.preventDefault();
      ws.activeTab = 'hub';
      render();
      return;
    }
    if (mod && k === 'w') {
      const f = activeFile();
      if (f) { e.preventDefault(); closeTab(f.id); return; }
    }
    if (e.ctrlKey && e.key === 'Tab') {
      if (ws.openTabs.length > 1) {
        e.preventDefault();
        const curIdx = ws.openTabs.indexOf(ws.activeTab);
        const dir = e.shiftKey ? -1 : 1;
        const nextIdx = (curIdx + dir + ws.openTabs.length) % ws.openTabs.length;
        ws.activeTab = ws.openTabs[nextIdx];
        render();
        return;
      }
    }
    if (mod && !e.altKey && (e.key === '=' || e.key === '+' || e.key === '-' || e.key === '0' || e.key === ')' || e.code === 'NumpadAdd' || e.code === 'NumpadSubtract' || e.code === 'Numpad0')) {
      const f = activeFile();
      if (f) {
        e.preventDefault();
        const m = activeMountEl();
        if (e.shiftKey && (e.key === '0' || e.key === ')' || e.code === 'Digit0')) {
          fitActiveEditor('width', f, m);
          return;
        }
        const ed = editorFor(f);
        const cur = ed.getZoom(f);
        const isReset = e.key === '0' || e.code === 'Numpad0';
        const isMinus = e.key === '-' || e.code === 'NumpadSubtract';
        const next = isReset ? 100 : (isMinus ? cur - 10 : cur + 10);
        applyZoom(next, f, m, { showHud: true });
        return;
      }
    }
    if (e.key === 'Escape') {
      if (document.querySelector('.ink-popover.open, .ink-style-popover.open') && Ink().closeAllInkPopovers) {
        Ink().closeAllInkPopovers(); return;
      }
      if (ribbonOverflowEl) { closeRibbonOverflow(); return; }
      const onb = document.getElementById('gehihi-onboarding-overlay');
      if (onb) { try { localStorage.setItem(LS_ONBOARDING_KEY, '1'); } catch (_) {} onb.remove(); return; }
      if (zoomPopoverEl) { closeZoomPopover(); return; }
      if (window.OfficeClipboard && window.OfficeClipboard.isDrawerOpen()) { window.OfficeClipboard.closeHistoryDrawer(); return; }
      if (window.OfficeClipboard) window.OfficeClipboard.hidePasteOptionsPill();
      const sheet = document.getElementById('create-bottom-sheet');
      if (sheet) { sheet.remove(); return; }
      const inlineAi = document.getElementById('gehihi-inline-ai-bar');
      if (inlineAi) { inlineAi.remove(); return; }
      if (window.OfficeCommandPalette.isOpen()) { window.OfficeCommandPalette.close(); return; }
      if (focusMode) { toggleFocusMode(false); return; }
      if (activeCtxEl) { activeCtxEl.remove(); activeCtxEl = null; return; }
      if (activeModalEl) { activeModalEl.remove(); activeModalEl = null; return; }
      if (backstageOpen) { closeBackstage(); return; }
      if (window.OfficePPT.isOverlayOpen()) { window.OfficePPT.exitOverlays(); return; }
      if (window.OfficeWord && window.OfficeWord.cancelFormatPainter) {
        window.OfficeWord.cancelFormatPainter();
      }
    }

    const f = activeFile();
    if (!f) return;
    const mount = activeMountEl();
    editorFor(f).handleShortcut(e, f, mount);
  });

  window.addEventListener('resize', refreshSlideStages);
  window.addEventListener('dragover', (e) => {
    if (e.dataTransfer && Array.from(e.dataTransfer.types || []).includes('Files')) {
      e.preventDefault();
    }
  });
  window.addEventListener('drop', (e) => {
    if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) {
      e.preventDefault();
      if (window.OfficeFileDispatcher && window.OfficeFileDispatcher.dispatchFileList) {
        window.OfficeFileDispatcher.dispatchFileList(e.dataTransfer.files);
      }
    }
  });

  window.__handleAndroidBack = function () {
    if (document.querySelector('.ink-popover.open, .ink-style-popover.open') && Ink().closeAllInkPopovers) {
      Ink().closeAllInkPopovers(); return 'handled';
    }
    if (ribbonOverflowEl) { closeRibbonOverflow(); return 'handled'; }
    const onb = document.getElementById('gehihi-onboarding-overlay');
    if (onb) { try { localStorage.setItem(LS_ONBOARDING_KEY, '1'); } catch (_) {} onb.remove(); return 'handled'; }
    if (zoomPopoverEl) { closeZoomPopover(); return 'handled'; }
    if (window.OfficeClipboard && window.OfficeClipboard.isDrawerOpen()) { window.OfficeClipboard.closeHistoryDrawer(); return 'handled'; }
    if (window.OfficeClipboard) window.OfficeClipboard.hidePasteOptionsPill();
    const sheet = document.getElementById('create-bottom-sheet');
    if (sheet) { sheet.remove(); return 'handled'; }
    const inlineAi = document.getElementById('gehihi-inline-ai-bar');
    if (inlineAi) { inlineAi.remove(); return 'handled'; }
    if (window.OfficeCommandPalette.isOpen()) { window.OfficeCommandPalette.close(); return 'handled'; }
    if (focusMode) { toggleFocusMode(false); return 'handled'; }
    if (activeCtxEl) { activeCtxEl.remove(); activeCtxEl = null; return 'handled'; }
    if (activeModalEl) { activeModalEl.remove(); activeModalEl = null; return 'handled'; }
    if (window.OfficePPT.isOverlayOpen()) { window.OfficePPT.exitOverlays(); return 'handled'; }
    if (backstageOpen) { closeBackstage(); return 'handled'; }
    if (ws.splitView && ws.splitView.enabled) { ws.splitView.enabled = false; render(); return 'handled'; }
    if (ws.activeTab !== 'hub') { flushSave(); ws.activeTab = 'hub'; render(); return 'handled'; }
    if (window.OfficeExplorer.state.currentFolderId) { window.OfficeExplorer.state.currentFolderId = null; render(); return 'handled'; }
    return 'exit';
  };

  window.OfficeApp = {
    render, scheduleSave, flushSave, toast, setUiTheme, toggleFocusMode,
    toggleSplitView, focusSplitPane, swapSplitPanes, toggleInkLayer,
    isTabletTouchMode, toggleTabletTouchMode, renderTouchModeRibbonBtn, setupRibbonTouchOverflow,
    openOnboardingModal,
    openAiSettingsModal, getAvailableDocsForAi,
    openClipboardHistory, openShortcutsModal, applyZoom, fitActiveEditor, showZoomHud,
    openBackstage, closeBackstage, openFile, closeTab, createFromTemplate,
    showCreateDialog, showCreateBottomSheet, togglePinFile, quickSyncWorkspace,
    promptNewFolder, promptRenameFolder, trashFolder, restoreFolder,
    deleteFolderPermanently, promptRenameFile, duplicateFile, toggleStar, promptMoveFiles,
    trashFiles, restoreFile, deleteFilePermanently, emptyTrash, exportDocNative, shareDocById,
    exportWorkspaceBackup, importFromDevice, printDocById, openVersionHistory, promptSetTag,
    promptSetPin, quickPreviewFile, showModal, showContextMenu, renderStatusbar,
    registerImportedWordFile, registerImportedPdfFile, registerImportedPptFile, restoreWorkspaceBackupObject
  };

  render();
  openOnboardingModal(false);
})();
