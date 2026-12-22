/* ============================================================================
   Office PC Hub & Windows-Style File Explorer
   Nested folders, Breadcrumb, Details/Tiles view, Multi-select, Search, Templates, Recycle Bin
   ============================================================================ */
(function () {
  const S = () => window.OfficeStorage;
  const A = () => window.OfficeApp;

  const state = {
    section: 'home', // home | templates | files | word | ppt | starred | trash
    currentFolderId: null,
    viewMode: 'tiles', // tiles | details
    sortBy: 'updatedAt', // title | updatedAt | type | size
    sortDir: 'desc',
    search: '',
    templateFilter: 'all', // all | word | ppt
    selectedIds: new Set()
  };

  function getFolderPath(ws, folderId) {
    const chain = [];
    let cur = folderId;
    const seen = new Set();
    while (cur && !seen.has(cur)) {
      seen.add(cur);
      const f = ws.folders.find((x) => x.id === cur && !x.isTrashed);
      if (!f) break;
      chain.unshift(f);
      cur = f.parentId;
    }
    return chain;
  }

  function folderName(ws, folderId) {
    if (!folderId) return 'Tệp của tôi';
    const f = ws.folders.find((x) => x.id === folderId);
    return f ? f.name : 'Tệp của tôi';
  }

  function matchesSearch(file, q) {
    if (!q) return true;
    const low = q.toLowerCase();
    if ((file.title || '').toLowerCase().includes(low)) return true;
    if (file.type === 'word' && file.wordData) {
      if (S().stripTags(file.wordData.html).toLowerCase().includes(low)) return true;
    }
    if (file.type === 'ppt' && file.pptData && Array.isArray(file.pptData.slides)) {
      for (const sl of file.pptData.slides) {
        if ((sl.notes || '').toLowerCase().includes(low)) return true;
        for (const el of (sl.elements || [])) {
          if ((el.text || '').toLowerCase().includes(low)) return true;
        }
      }
    }
    return false;
  }

  function sortItems(items) {
    const dir = state.sortDir === 'asc' ? 1 : -1;
    return items.slice().sort((a, b) => {
      if (state.sortBy === 'title') return (a.title || a.name || '').localeCompare(b.title || b.name || '', 'vi') * dir;
      if (state.sortBy === 'type') return String(a.type || 'folder').localeCompare(String(b.type || 'folder')) * dir;
      if (state.sortBy === 'size') return ((a._size || 0) - (b._size || 0)) * dir;
      return ((a.updatedAt || a.createdAt || 0) - (b.updatedAt || b.createdAt || 0)) * dir;
    });
  }

  function renderFilePreview(file) {
    if (file.type === 'word') {
      const txt = S().stripTags((file.wordData && file.wordData.html) || '').slice(0, 180) || 'Tài liệu trống...';
      return `<div class="tile-doc-mini">
        <div style="font-weight:700;color:#185ABD;font-size:6px;margin-bottom:3px;border-bottom:1px solid #DBEAFE;padding-bottom:2px;">${S().escHtml(file.title)}</div>
        <div>${S().escHtml(txt)}</div>
      </div>`;
    }
    const sl = file.pptData && file.pptData.slides && file.pptData.slides[0];
    const bg = (sl && (sl.bgGrad || sl.bg)) || '#FFFFFF';
    const headline = sl && sl.elements
      ? (sl.elements.find((e) => e.type === 'text' && e.text) || {}).text || file.title
      : file.title;
    const dark = bg.includes('#0F172A') || bg.includes('#0C4A6E') || bg.includes('#103F91') || bg.includes('#0F766E') || bg.includes('#064E3B');
    const slideCount = (file.pptData && file.pptData.slides && file.pptData.slides.length) || 0;
    return `<div class="tile-slide-mini" style="background:${bg};color:${dark ? '#FFFFFF' : '#1E293B'}">
      <div style="font-size:9px;font-weight:700;line-height:1.25;overflow:hidden;display:-webkit-box;-webkit-line-clamp:3;-webkit-box-orient:vertical;">${S().escHtml(headline.replace(/\n/g, ' '))}</div>
      <div style="font-size:7px;opacity:0.75;margin-top:4px;">${slideCount} slide</div>
    </div>`;
  }

  function renderSidebar(ws) {
    const activeFiles = ws.files.filter((f) => !f.isTrashed);
    const wordCount = activeFiles.filter((f) => f.type === 'word').length;
    const pptCount = activeFiles.filter((f) => f.type === 'ppt').length;
    const starCount = activeFiles.filter((f) => f.starred).length;
    const trashCount = ws.files.filter((f) => f.isTrashed).length + ws.folders.filter((f) => f.isTrashed).length;

    const navBtn = (key, ico, label, count) => `
      <button class="hub-nav-item ${state.section === key ? 'active' : ''}" data-hub-nav="${key}">
        ${window.icon(ico, 18)}
        <span>${label}</span>
        ${count != null ? `<em class="hub-nav-count">${count}</em>` : ''}
      </button>`;

    return `
      <aside class="hub-sidebar">
        <button class="hub-create-btn" id="hub-btn-create">
          ${window.icon('plus', 17)}<span>Tạo mới</span>
        </button>
        ${navBtn('home', 'home', 'Trang chủ')}
        ${navBtn('templates', 'template', 'Mẫu văn bản', S().WORD_TEMPLATES.length + S().PPT_TEMPLATES.length)}
        ${navBtn('files', 'folderLine', 'Tệp của tôi', activeFiles.length)}
        <div class="hub-nav-sep"></div>
        ${navBtn('word', 'wordBadge', 'Microsoft Word', wordCount)}
        ${navBtn('ppt', 'pptBadge', 'PowerPoint', pptCount)}
        <div class="hub-nav-sep"></div>
        ${navBtn('starred', 'star', 'Đã gắn sao', starCount)}
        ${navBtn('trash', 'trash', 'Thùng rác', trashCount)}
      </aside>
    `;
  }

  function renderTemplatesSection() {
    const all = [
      ...S().WORD_TEMPLATES.map((t) => ({ ...t })),
      ...S().PPT_TEMPLATES.map((t) => ({ ...t }))
    ].filter((t) => state.templateFilter === 'all' || t.type === state.templateFilter);

    return `
      <div class="hub-header">
        <h1 class="hub-title">Kho mẫu văn bản &amp; trình chiếu</h1>
        <div style="margin-left:auto;display:flex;gap:6px;">
          <button class="btn btn-sm ${state.templateFilter === 'all' ? 'btn-primary' : ''}" data-tpl-filter="all">Tất cả (10)</button>
          <button class="btn btn-sm ${state.templateFilter === 'word' ? 'btn-primary' : ''}" data-tpl-filter="word">Word (6)</button>
          <button class="btn btn-sm ${state.templateFilter === 'ppt' ? 'btn-primary' : ''}" data-tpl-filter="ppt">PowerPoint (4)</button>
        </div>
      </div>
      <div class="hub-scroll">
        <div class="template-grid">
          ${all.map((t) => `
            <button class="template-card" data-use-tpl="${t.id}">
              <div class="template-thumb" style="background:${t.type === 'word' ? '#EEF2F7' : '#F3F4F6'}">
                ${t.type === 'word'
                  ? `<div style="width:82px;height:102px;background:${t.color};border-top:6px solid ${t.accent};border-radius:2px;box-shadow:0 3px 10px rgba(0,0,0,.14);padding:7px;text-align:left;">
                      <div style="height:4px;background:${t.accent};opacity:.7;margin-bottom:5px;border-radius:2px;width:72%;"></div>
                      <div style="height:2.5px;background:#CBD5E1;margin-bottom:4px;"></div>
                      <div style="height:2.5px;background:#CBD5E1;margin-bottom:4px;width:85%;"></div>
                      <div style="height:2.5px;background:#CBD5E1;margin-bottom:8px;width:65%;"></div>
                      <div style="height:18px;border:1px solid #CBD5E1;border-radius:2px;"></div>
                    </div>`
                  : `<div style="width:170px;height:96px;background:${t.bg};border-radius:4px;box-shadow:0 4px 12px rgba(0,0,0,.18);padding:12px;display:flex;flex-direction:column;justify-content:center;">
                      <div style="height:5px;width:62%;background:${t.accent};border-radius:2px;margin-bottom:6px;"></div>
                      <div style="height:3px;width:84%;background:rgba(148,163,184,.65);border-radius:2px;margin-bottom:4px;"></div>
                      <div style="height:3px;width:48%;background:rgba(148,163,184,.45);border-radius:2px;"></div>
                    </div>`
                }
              </div>
              <div class="template-info">
                <strong>${window.icon(t.type === 'word' ? 'wordBadge' : 'pptBadge', 16)} ${S().escHtml(t.name)}</strong>
                <span>${S().escHtml(t.desc)}</span>
              </div>
            </button>
          `).join('')}
        </div>
      </div>
    `;
  }

  function renderExplorerBody(ws) {
    const isTrash = state.section === 'trash';
    const isFiles = state.section === 'files';
    const isHome = state.section === 'home';
    const q = state.search.trim();

    let folders = [];
    let files = [];

    if (isTrash) {
      folders = ws.folders.filter((f) => f.isTrashed && (!q || f.name.toLowerCase().includes(q.toLowerCase())));
      files = ws.files.filter((f) => f.isTrashed && matchesSearch(f, q));
    } else if (isFiles && !q) {
      folders = ws.folders.filter((f) => !f.isTrashed && (f.parentId || null) === (state.currentFolderId || null));
      files = ws.files.filter((f) => !f.isTrashed && (f.folderId || null) === (state.currentFolderId || null));
    } else if (isHome) {
      folders = q ? ws.folders.filter((f) => !f.isTrashed && f.name.toLowerCase().includes(q.toLowerCase())) : ws.folders.filter((f) => !f.isTrashed && !f.parentId);
      files = ws.files.filter((f) => !f.isTrashed && matchesSearch(f, q));
    } else if (state.section === 'word') {
      files = ws.files.filter((f) => !f.isTrashed && f.type === 'word' && matchesSearch(f, q));
    } else if (state.section === 'ppt') {
      files = ws.files.filter((f) => !f.isTrashed && f.type === 'ppt' && matchesSearch(f, q));
    } else if (state.section === 'starred') {
      files = ws.files.filter((f) => !f.isTrashed && f.starred && matchesSearch(f, q));
    } else if (isFiles && q) {
      folders = ws.folders.filter((f) => !f.isTrashed && f.name.toLowerCase().includes(q.toLowerCase()));
      files = ws.files.filter((f) => !f.isTrashed && matchesSearch(f, q));
    }

    files = files.map((f) => ({ ...f, _size: S().estimateFileSize(f) }));
    const sortedFolders = sortItems(folders);
    const sortedFiles = sortItems(files);

    const titles = {
      home: 'Trang chủ Office PC',
      files: 'Quản lý tệp (File Explorer)',
      word: 'Tài liệu Microsoft Word',
      ppt: 'Bản trình chiếu PowerPoint',
      starred: 'Tài liệu đã gắn sao',
      trash: 'Thùng rác (Recycle Bin)'
    };

    const crumbs = isFiles ? getFolderPath(ws, state.currentFolderId) : [];

    const selectedArr = Array.from(state.selectedIds);
    const bulkHtml = selectedArr.length > 0 ? `
      <div class="bulk-bar">
        <strong>Đã chọn ${selectedArr.length} tệp</strong>
        ${isTrash ? `
          <button class="btn btn-sm" id="bulk-restore">${window.icon('restore', 14)} Khôi phục</button>
          <button class="btn btn-sm btn-danger" id="bulk-delete-perm">${window.icon('trash', 14)} Xóa vĩnh viễn</button>
        ` : `
          <button class="btn btn-sm" id="bulk-move">${window.icon('move', 14)} Di chuyển</button>
          <button class="btn btn-sm btn-danger" id="bulk-trash">${window.icon('trash', 14)} Chuyển vào thùng rác</button>
        `}
        <button class="btn btn-sm btn-ghost" id="bulk-clear" style="margin-left:auto;">Bỏ chọn</button>
      </div>
    ` : '';

    const quickHtml = isHome && !q ? `
      <div class="quick-new-strip">
        <button class="quick-card" data-use-tpl="w-blank">
          ${window.icon('wordBadge', 34)}
          <div class="quick-card-text"><strong>Word trống</strong><span>Soạn thảo văn bản</span></div>
        </button>
        <button class="quick-card" data-use-tpl="w-cong-van">
          ${window.icon('wordBadge', 34)}
          <div class="quick-card-text"><strong>Công văn VN</strong><span>Chuẩn Nghị định 30</span></div>
        </button>
        <button class="quick-card" data-use-tpl="p-blank">
          ${window.icon('pptBadge', 34)}
          <div class="quick-card-text"><strong>PowerPoint trống</strong><span>Trình chiếu 16:9</span></div>
        </button>
        <button class="quick-card" data-use-tpl="p-pitch">
          ${window.icon('pptBadge', 34)}
          <div class="quick-card-text"><strong>Pitch Deck</strong><span>5 slides có biểu đồ</span></div>
        </button>
      </div>
    ` : '';

    const foldersBlock = sortedFolders.length > 0 ? `
      <div class="section-heading"><span>Thư mục (${sortedFolders.length})</span></div>
      <div class="tiles-grid" style="margin-bottom:20px;">
        ${sortedFolders.map((f) => `
          <div class="file-tile" data-open-folder="${f.id}" data-ctx-folder="${f.id}">
            <div style="display:flex;align-items:center;gap:10px;padding:12px;">
              ${window.icon('folder', 34)}
              <div style="min-width:0;flex:1;">
                <div style="font-weight:600;font-size:13px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${S().escHtml(f.name)}</div>
                <div style="font-size:11px;color:var(--text-muted);">${ws.files.filter((x) => !x.isTrashed && x.folderId === f.id).length} tệp</div>
              </div>
              <button class="icon-act" data-folder-more="${f.id}" title="Tùy chọn">${window.icon('more', 16)}</button>
            </div>
          </div>
        `).join('')}
      </div>
    ` : '';

    let filesHtml = '';
    if (sortedFiles.length === 0 && sortedFolders.length === 0) {
      filesHtml = `<div class="empty-state">
        ${window.icon(isTrash ? 'trash' : 'folderLine', 46)}
        <div style="font-size:15px;font-weight:600;color:var(--text);">${isTrash ? 'Thùng rác đang trống' : 'Chưa có tệp nào phù hợp'}</div>
        <div style="font-size:12.5px;">${isTrash ? 'Các tệp đã xóa sẽ xuất hiện tại đây để bạn có thể khôi phục.' : 'Nhấn "Tạo mới" hoặc "Nhập tệp" để bắt đầu làm việc.'}</div>
      </div>`;
    } else if (state.viewMode === 'details') {
      const sortArrow = (k) => state.sortBy === k ? (state.sortDir === 'asc' ? ' ▲' : ' ▼') : '';
      filesHtml = `
        <div class="section-heading"><span>Tệp tin (${sortedFiles.length})</span></div>
        <div class="explorer-table-wrap">
          <table class="explorer-table">
            <thead>
              <tr>
                <th style="width:36px;"><input type="checkbox" id="chk-all" ${sortedFiles.length && sortedFiles.every((f) => state.selectedIds.has(f.id)) ? 'checked' : ''}></th>
                <th data-sort="title">Tên tệp${sortArrow('title')}</th>
                <th data-sort="type" style="width:120px;">Loại${sortArrow('type')}</th>
                <th style="width:150px;">Thư mục</th>
                <th data-sort="updatedAt" style="width:140px;">Sửa gần nhất${sortArrow('updatedAt')}</th>
                <th data-sort="size" style="width:90px;">Kích thước${sortArrow('size')}</th>
                <th style="width:110px;text-align:right;">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              ${sortedFiles.map((f) => `
                <tr class="${state.selectedIds.has(f.id) ? 'selected' : ''}" data-ctx-file="${f.id}">
                  <td><input type="checkbox" data-chk-file="${f.id}" ${state.selectedIds.has(f.id) ? 'checked' : ''}></td>
                  <td>
                    <div class="file-cell-name" data-open-file="${f.id}">
                      ${window.icon(f.type === 'word' ? 'wordBadge' : 'pptBadge', 22)}
                      <span>${S().escHtml(f.title)}</span>
                    </div>
                  </td>
                  <td>${f.type === 'word' ? 'Word (.doc)' : 'PowerPoint'}</td>
                  <td style="color:var(--text-muted);">${S().escHtml(folderName(ws, f.folderId))}</td>
                  <td style="color:var(--text-muted);">${S().formatDate(f.updatedAt)}</td>
                  <td style="color:var(--text-muted);">${S().formatBytes(f._size)}</td>
                  <td>
                    <div class="row-actions">
                      ${!isTrash ? `<button class="icon-act ${f.starred ? 'starred' : ''}" data-star-file="${f.id}" title="Gắn sao">${window.icon(f.starred ? 'starFill' : 'star', 16)}</button>` : ''}
                      <button class="icon-act" data-file-more="${f.id}" title="Tùy chọn">${window.icon('more', 16)}</button>
                    </div>
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>`;
    } else {
      filesHtml = `
        <div class="section-heading"><span>${isHome ? 'Tài liệu gần đây' : 'Tệp tin'} (${sortedFiles.length})</span></div>
        <div class="tiles-grid">
          ${sortedFiles.map((f) => `
            <div class="file-tile ${state.selectedIds.has(f.id) ? 'selected' : ''}" data-open-file="${f.id}" data-ctx-file="${f.id}">
              <div class="tile-preview">
                <input type="checkbox" class="tile-check" data-chk-file="${f.id}" ${state.selectedIds.has(f.id) ? 'checked' : ''}>
                ${renderFilePreview(f)}
                <button class="icon-act tile-more" data-file-more="${f.id}" title="Tùy chọn">${window.icon('more', 16)}</button>
              </div>
              <div class="tile-meta">
                <div class="tile-title">
                  ${window.icon(f.type === 'word' ? 'wordBadge' : 'pptBadge', 18)}
                  <span>${S().escHtml(f.title)}</span>
                </div>
                <div class="tile-sub">
                  <span>${S().formatDate(f.updatedAt)}</span>
                  ${!isTrash ? `<button class="icon-act ${f.starred ? 'starred' : ''}" style="width:22px;height:22px;" data-star-file="${f.id}">${window.icon(f.starred ? 'starFill' : 'star', 14)}</button>` : ''}
                </div>
              </div>
            </div>
          `).join('')}
        </div>`;
    }

    return `
      <div class="hub-header">
        <h1 class="hub-title">${titles[state.section] || 'Office PC'}</h1>
        <div style="margin-left:auto;display:flex;gap:6px;flex-wrap:wrap;">
          ${isTrash ? `<button class="btn btn-danger btn-sm" id="btn-empty-trash">${window.icon('trash', 15)} Dọn sạch thùng rác</button>` : `
            <button class="btn btn-sm" id="btn-new-folder">${window.icon('folderPlus', 15)} Thư mục mới</button>
            <button class="btn btn-sm" id="btn-import-device">${window.icon('import', 15)} Nhập tệp</button>
            <button class="btn btn-sm" id="btn-backup-ws">${window.icon('export', 15)} Sao lưu</button>
          `}
        </div>
      </div>
      ${isFiles ? `
        <div class="breadcrumb">
          <button class="crumb-btn ${!state.currentFolderId ? 'current' : ''}" data-crumb="">${window.icon('folderLine', 13)} Tệp của tôi</button>
          ${crumbs.map((c, idx) => `<span>›</span><button class="crumb-btn ${idx === crumbs.length - 1 ? 'current' : ''}" data-crumb="${c.id}">${S().escHtml(c.name)}</button>`).join('')}
        </div>
      ` : ''}
      <div class="hub-toolbar">
        <div class="search-box">
          ${window.icon('search', 15)}
          <input type="text" id="hub-search-input" placeholder="Tìm tên tệp hoặc nội dung bên trong..." value="${S().escHtml(state.search)}">
          ${state.search ? `<button class="icon-act" style="width:20px;height:20px;" id="hub-search-clear">${window.icon('close', 12)}</button>` : ''}
        </div>
        <select class="rbtn-select" id="hub-sort-select" style="height:32px;">
          <option value="updatedAt:desc" ${state.sortBy === 'updatedAt' && state.sortDir === 'desc' ? 'selected' : ''}>Mới sửa nhất</option>
          <option value="updatedAt:asc" ${state.sortBy === 'updatedAt' && state.sortDir === 'asc' ? 'selected' : ''}>Cũ nhất</option>
          <option value="title:asc" ${state.sortBy === 'title' && state.sortDir === 'asc' ? 'selected' : ''}>Tên A → Z</option>
          <option value="title:desc" ${state.sortBy === 'title' && state.sortDir === 'desc' ? 'selected' : ''}>Tên Z → A</option>
          <option value="size:desc" ${state.sortBy === 'size' && state.sortDir === 'desc' ? 'selected' : ''}>Dung lượng lớn</option>
        </select>
        <div style="display:flex;border:1px solid var(--border);border-radius:5px;overflow:hidden;">
          <button class="icon-act ${state.viewMode === 'tiles' ? 'active' : ''}" style="border-radius:0;background:${state.viewMode === 'tiles' ? 'var(--accent-light)' : '#FFF'};color:${state.viewMode === 'tiles' ? 'var(--accent)' : 'inherit'};" id="btn-view-tiles" title="Lưới thẻ lớn">${window.icon('grid', 16)}</button>
          <button class="icon-act ${state.viewMode === 'details' ? 'active' : ''}" style="border-radius:0;background:${state.viewMode === 'details' ? 'var(--accent-light)' : '#FFF'};color:${state.viewMode === 'details' ? 'var(--accent)' : 'inherit'};" id="btn-view-details" title="Chi tiết dạng bảng">${window.icon('list', 16)}</button>
        </div>
      </div>
      ${bulkHtml}
      <div class="hub-scroll">
        ${quickHtml}
        ${foldersBlock}
        ${filesHtml}
      </div>
    `;
  }

  function render(container, ws) {
    container.innerHTML = `
      <div class="hub-layout">
        ${renderSidebar(ws)}
        <section class="hub-main">
          ${state.section === 'templates' ? renderTemplatesSection() : renderExplorerBody(ws)}
        </section>
      </div>
    `;
    bindEvents(container, ws);
  }

  function showFileContextMenu(file, x, y) {
    const isTrash = file.isTrashed;
    const items = isTrash ? [
      { label: 'Khôi phục tệp', icon: 'restore', action: () => A().restoreFile(file.id) },
      { sep: true },
      { label: 'Xóa vĩnh viễn', icon: 'trash', danger: true, action: () => A().deleteFilePermanently(file.id) }
    ] : [
      { label: 'Mở tài liệu', icon: file.type === 'word' ? 'wordBadge' : 'pptBadge', action: () => A().openFile(file.id) },
      { label: file.starred ? 'Bỏ gắn sao' : 'Gắn sao yêu thích', icon: file.starred ? 'starFill' : 'star', action: () => A().toggleStar(file.id) },
      { sep: true },
      { label: 'Đổi tên tệp...', icon: 'edit', action: () => A().promptRenameFile(file.id) },
      { label: 'Nhân bản (Tạo bản sao)', icon: 'copy', action: () => A().duplicateFile(file.id) },
      { label: 'Di chuyển tới thư mục...', icon: 'move', action: () => A().promptMoveFiles([file.id]) },
      { sep: true },
      { label: file.type === 'word' ? 'Xuất tệp Word (.doc)' : 'Xuất trình chiếu (.html)', icon: 'export', action: () => A().exportDocNative(file.id, file.type === 'word' ? 'doc' : 'html') },
      { label: 'In / Xuất PDF', icon: 'pdf', action: () => A().printDocById(file.id) },
      { label: 'Chia sẻ qua ứng dụng khác', icon: 'share', action: () => A().shareDocById(file.id) },
      { sep: true },
      { label: 'Chuyển vào Thùng rác', icon: 'trash', danger: true, action: () => A().trashFiles([file.id]) }
    ];
    A().showContextMenu(items, x, y);
  }

  function showFolderContextMenu(folder, x, y) {
    const isTrash = folder.isTrashed;
    const items = isTrash ? [
      { label: 'Khôi phục thư mục', icon: 'restore', action: () => A().restoreFolder(folder.id) },
      { sep: true },
      { label: 'Xóa vĩnh viễn', icon: 'trash', danger: true, action: () => A().deleteFolderPermanently(folder.id) }
    ] : [
      { label: 'Mở thư mục', icon: 'folder', action: () => { state.section = 'files'; state.currentFolderId = folder.id; A().render(); } },
      { label: 'Đổi tên thư mục...', icon: 'edit', action: () => A().promptRenameFolder(folder.id) },
      { sep: true },
      { label: 'Chuyển vào Thùng rác', icon: 'trash', danger: true, action: () => A().trashFolder(folder.id) }
    ];
    A().showContextMenu(items, x, y);
  }

  function bindEvents(container, ws) {
    container.querySelectorAll('[data-hub-nav]').forEach((btn) => {
      btn.onclick = () => {
        state.section = btn.dataset.hubNav;
        state.selectedIds.clear();
        if (state.section !== 'files') state.currentFolderId = null;
        A().render();
      };
    });

    const createBtn = container.querySelector('#hub-btn-create');
    if (createBtn) createBtn.onclick = () => A().showCreateDialog(state.currentFolderId);

    container.querySelectorAll('[data-tpl-filter]').forEach((btn) => {
      btn.onclick = () => { state.templateFilter = btn.dataset.tplFilter; A().render(); };
    });

    container.querySelectorAll('[data-use-tpl]').forEach((btn) => {
      btn.onclick = () => A().createFromTemplate(btn.dataset.useTpl, state.currentFolderId);
    });

    container.querySelectorAll('[data-crumb]').forEach((btn) => {
      btn.onclick = () => { state.currentFolderId = btn.dataset.crumb || null; state.selectedIds.clear(); A().render(); };
    });

    const newFld = container.querySelector('#btn-new-folder');
    if (newFld) newFld.onclick = () => A().promptNewFolder(state.currentFolderId);

    const impBtn = container.querySelector('#btn-import-device');
    if (impBtn) impBtn.onclick = () => A().importFromDevice();

    const bakBtn = container.querySelector('#btn-backup-ws');
    if (bakBtn) bakBtn.onclick = () => A().exportWorkspaceBackup();

    const emptyTrash = container.querySelector('#btn-empty-trash');
    if (emptyTrash) emptyTrash.onclick = () => A().emptyTrash();

    const searchInp = container.querySelector('#hub-search-input');
    if (searchInp) {
      searchInp.oninput = (e) => {
        state.search = e.target.value;
        const pos = searchInp.selectionStart;
        A().render();
        const nextInp = document.getElementById('hub-search-input');
        if (nextInp) {
          nextInp.focus();
          try { nextInp.setSelectionRange(pos, pos); } catch (_) {}
        }
      };
    }
    const clearSearch = container.querySelector('#hub-search-clear');
    if (clearSearch) clearSearch.onclick = () => { state.search = ''; A().render(); };

    const sortSel = container.querySelector('#hub-sort-select');
    if (sortSel) {
      sortSel.onchange = () => {
        const [b, d] = sortSel.value.split(':');
        state.sortBy = b;
        state.sortDir = d;
        A().render();
      };
    }

    container.querySelectorAll('th[data-sort]').forEach((th) => {
      th.onclick = () => {
        const k = th.dataset.sort;
        if (state.sortBy === k) state.sortDir = state.sortDir === 'asc' ? 'desc' : 'asc';
        else { state.sortBy = k; state.sortDir = k === 'title' ? 'asc' : 'desc'; }
        A().render();
      };
    });

    const vt = container.querySelector('#btn-view-tiles');
    const vd = container.querySelector('#btn-view-details');
    if (vt) vt.onclick = () => { state.viewMode = 'tiles'; A().render(); };
    if (vd) vd.onclick = () => { state.viewMode = 'details'; A().render(); };

    // Bulk controls
    const chkAll = container.querySelector('#chk-all');
    if (chkAll) {
      chkAll.onchange = () => {
        const ids = Array.from(container.querySelectorAll('[data-chk-file]')).map((el) => el.dataset.chkFile);
        if (chkAll.checked) ids.forEach((id) => state.selectedIds.add(id));
        else ids.forEach((id) => state.selectedIds.delete(id));
        A().render();
      };
    }
    container.querySelectorAll('[data-chk-file]').forEach((chk) => {
      chk.onclick = (e) => e.stopPropagation();
      chk.onchange = () => {
        if (chk.checked) state.selectedIds.add(chk.dataset.chkFile);
        else state.selectedIds.delete(chk.dataset.chkFile);
        A().render();
      };
    });

    const bulkClear = container.querySelector('#bulk-clear');
    if (bulkClear) bulkClear.onclick = () => { state.selectedIds.clear(); A().render(); };
    const bulkMove = container.querySelector('#bulk-move');
    if (bulkMove) bulkMove.onclick = () => { A().promptMoveFiles(Array.from(state.selectedIds)); };
    const bulkTrash = container.querySelector('#bulk-trash');
    if (bulkTrash) bulkTrash.onclick = () => { A().trashFiles(Array.from(state.selectedIds)); state.selectedIds.clear(); };
    const bulkRestore = container.querySelector('#bulk-restore');
    if (bulkRestore) bulkRestore.onclick = () => { Array.from(state.selectedIds).forEach((id) => A().restoreFile(id)); state.selectedIds.clear(); };
    const bulkDelPerm = container.querySelector('#bulk-delete-perm');
    if (bulkDelPerm) bulkDelPerm.onclick = () => {
      if (confirm('Xóa vĩnh viễn các tệp đã chọn?')) {
        Array.from(state.selectedIds).forEach((id) => A().deleteFilePermanently(id, true));
        state.selectedIds.clear();
        A().render();
      }
    };

    // Open folder / file
    container.querySelectorAll('[data-open-folder]').forEach((el) => {
      el.onclick = () => {
        const f = ws.folders.find((x) => x.id === el.dataset.openFolder);
        if (!f || f.isTrashed) return;
        state.section = 'files';
        state.currentFolderId = f.id;
        state.selectedIds.clear();
        A().render();
      };
    });
    container.querySelectorAll('[data-open-file]').forEach((el) => {
      el.onclick = () => {
        const f = ws.files.find((x) => x.id === el.dataset.openFile);
        if (!f) return;
        if (f.isTrashed) A().toast('Hãy khôi phục tệp khỏi Thùng rác trước khi mở.');
        else A().openFile(f.id);
      };
    });

    // Star buttons
    container.querySelectorAll('[data-star-file]').forEach((btn) => {
      btn.onclick = (e) => { e.stopPropagation(); A().toggleStar(btn.dataset.starFile); };
    });

    // More buttons & right-click context menus
    container.querySelectorAll('[data-file-more]').forEach((btn) => {
      btn.onclick = (e) => {
        e.stopPropagation();
        const f = ws.files.find((x) => x.id === btn.dataset.fileMore);
        if (!f) return;
        const r = btn.getBoundingClientRect();
        showFileContextMenu(f, r.left, r.bottom + 4);
      };
    });
    container.querySelectorAll('[data-folder-more]').forEach((btn) => {
      btn.onclick = (e) => {
        e.stopPropagation();
        const f = ws.folders.find((x) => x.id === btn.dataset.folderMore);
        if (!f) return;
        const r = btn.getBoundingClientRect();
        showFolderContextMenu(f, r.left, r.bottom + 4);
      };
    });
    container.querySelectorAll('[data-ctx-file]').forEach((el) => {
      el.oncontextmenu = (e) => {
        e.preventDefault();
        const f = ws.files.find((x) => x.id === el.dataset.ctxFile);
        if (f) showFileContextMenu(f, e.clientX, e.clientY);
      };
    });
    container.querySelectorAll('[data-ctx-folder]').forEach((el) => {
      el.oncontextmenu = (e) => {
        e.preventDefault();
        const f = ws.folders.find((x) => x.id === el.dataset.ctxFolder);
        if (f) showFolderContextMenu(f, e.clientX, e.clientY);
      };
    });
  }

  window.OfficeExplorer = {
    render,
    state
  };
})();
