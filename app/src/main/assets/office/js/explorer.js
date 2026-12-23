/* ============================================================================
   Gehihi Office PC v5.0 Hub & File Explorer
   Hero Greeting Banner, Mở liên kết (Google Docs/Drive), Ghim nhanh,
   Đồng bộ nhanh, Bottom Sheet + Tạo mới, Color Tags, PIN Lock & Quick Preview
   ============================================================================ */
(function () {
  const S = () => window.OfficeStorage;
  const A = () => window.OfficeApp;

  const state = {
    section: 'home', // home | frequent | templates | files | word | ppt | pdf | starred | trash | tag:<id>
    currentFolderId: null,
    viewMode: 'tiles',
    sortBy: 'updatedAt',
    sortDir: 'desc',
    search: '',
    templateFilter: 'all',
    selectedIds: new Set()
  };

  function greetingText() {
    const h = new Date().getHours();
    if (h < 12) return 'Chào buổi sáng!';
    if (h < 18) return 'Chào buổi chiều!';
    return 'Chào buổi tối!';
  }

  function getFolderPath(ws, folderId) {
    const chain = []; let cur = folderId; const seen = new Set();
    while (cur && !seen.has(cur)) {
      seen.add(cur);
      const f = ws.folders.find((x) => x.id === cur && !x.isTrashed);
      if (!f) break;
      chain.unshift(f); cur = f.parentId;
    }
    return chain;
  }

  function folderName(ws, folderId) {
    if (!folderId) return 'Tệp của tôi';
    const f = ws.folders.find((x) => x.id === folderId);
    return f ? f.name : 'Tệp của tôi';
  }

  function tagInfo(tagId) {
    return S().FILE_TAGS.find((t) => t.id === tagId) || null;
  }

  function renderTagPill(tagId) {
    const t = tagInfo(tagId);
    if (!t) return '';
    return `<span class="tag-pill" style="background:${t.bg};color:${t.color};"><span class="tag-dot" style="background:${t.color};width:6px;height:6px;"></span>${S().escHtml(t.label)}</span>`;
  }

  function matchesSearch(file, q) {
    if (!q) return true;
    const low = q.toLowerCase();
    if ((file.title || '').toLowerCase().includes(low)) return true;
    if (file.type === 'word' && file.wordData && S().stripTags(file.wordData.html).toLowerCase().includes(low)) return true;
    if (file.type === 'pdf' && file.pdfData && (file.pdfData.textPreview || '').toLowerCase().includes(low)) return true;
    if (file.type === 'ppt' && file.pptData && Array.isArray(file.pptData.slides)) {
      for (const sl of file.pptData.slides) {
        if ((sl.notes || '').toLowerCase().includes(low)) return true;
        for (const el of (sl.elements || [])) if ((el.text || '').toLowerCase().includes(low)) return true;
      }
    }
    return false;
  }

  function sortItems(items) {
    const dir = state.sortDir === 'asc' ? 1 : -1;
    return items.slice().sort((a, b) => {
      if (state.section === 'frequent') {
        const pinDiff = (Number(!!b.pinned) - Number(!!a.pinned));
        if (pinDiff !== 0) return pinDiff;
        const cntDiff = ((b.openCount || 0) - (a.openCount || 0));
        if (cntDiff !== 0) return cntDiff;
        return ((b.lastOpenedAt || b.updatedAt || 0) - (a.lastOpenedAt || a.updatedAt || 0));
      }
      if (state.sortBy === 'title') return (a.title || a.name || '').localeCompare(b.title || b.name || '', 'vi') * dir;
      if (state.sortBy === 'type') return String(a.type || 'folder').localeCompare(String(b.type || 'folder')) * dir;
      if (state.sortBy === 'size') return ((a._size || 0) - (b._size || 0)) * dir;
      return ((a.updatedAt || a.createdAt || 0) - (b.updatedAt || b.createdAt || 0)) * dir;
    });
  }

  function renderFilePreview(file) {
    if (file.pin) {
      return `<div style="display:flex;flex-direction:column;align-items:center;gap:6px;color:var(--text-muted);">
        ${window.icon('lock', 30)}<span style="font-size:11px;font-weight:600;">Đã khóa PIN</span>
      </div>`;
    }
    if (file.type === 'word') {
      const txt = S().stripTags((file.wordData && file.wordData.html) || '').slice(0, 180) || 'Tài liệu trống...';
      return `<div class="tile-doc-mini"><div style="font-weight:700;color:#185ABD;font-size:6px;margin-bottom:3px;border-bottom:1px solid #DBEAFE;padding-bottom:2px;">${S().escHtml(file.title)}</div><div>${S().escHtml(txt)}</div></div>`;
    }
    if (file.type === 'pdf') {
      const pd = file.pdfData || S().defaultPdfData();
      const snip = (pd.textPreview || file.title || '').slice(0, 140);
      return `<div class="tile-doc-mini" style="border-top:4px solid #B91C1C;">
        <div style="display:flex;justify-content:space-between;align-items:center;font-weight:700;color:#B91C1C;font-size:6.5px;margin-bottom:3px;border-bottom:1px solid #FECACA;padding-bottom:2px;">
          <span>PDF</span><span>${pd.pageCount || 1} trang</span>
        </div>
        <div style="color:#334155;">${S().escHtml(snip)}</div>
      </div>`;
    }
    const sl = file.pptData && file.pptData.slides && file.pptData.slides[0];
    const bg = (sl && (sl.bgGrad || sl.bg)) || '#FFFFFF';
    const headline = sl && sl.elements ? (sl.elements.find((e) => e.type === 'text' && e.text) || {}).text || file.title : file.title;
    const dark = bg.includes('#0F172A') || bg.includes('#0C4A6E') || bg.includes('#103F91') || bg.includes('#0F766E') || bg.includes('#064E3B') || bg.includes('#312E81');
    const cnt = (file.pptData && file.pptData.slides && file.pptData.slides.length) || 0;
    return `<div class="tile-slide-mini" style="background:${bg};color:${dark ? '#FFFFFF' : '#1E293B'}">
      <div style="font-size:9px;font-weight:700;line-height:1.25;overflow:hidden;display:-webkit-box;-webkit-line-clamp:3;-webkit-box-orient:vertical;">${S().escHtml(headline.replace(/\n/g, ' '))}</div>
      <div style="font-size:7px;opacity:0.78;margin-top:4px;">${cnt} slide</div>
    </div>`;
  }

  function renderSidebar(ws) {
    const activeFiles = ws.files.filter((f) => !f.isTrashed);
    const wordCount = activeFiles.filter((f) => f.type === 'word').length;
    const pptCount = activeFiles.filter((f) => f.type === 'ppt').length;
    const pdfCount = activeFiles.filter((f) => f.type === 'pdf').length;
    const starCount = activeFiles.filter((f) => f.starred).length;
    const freqCount = activeFiles.filter((f) => f.pinned || (f.openCount || 0) > 0).length;
    const trashCount = ws.files.filter((f) => f.isTrashed).length + ws.folders.filter((f) => f.isTrashed).length;
    const totalTpl = S().WORD_TEMPLATES.length + S().PPT_TEMPLATES.length;

    const navBtn = (key, ico, label, count) => `
      <button class="hub-nav-item ${state.section === key ? 'active' : ''}" data-hub-nav="${key}">
        ${window.icon(ico, 18)}<span>${label}</span>
        ${count != null ? `<em class="hub-nav-count">${count}</em>` : ''}
      </button>`;

    return `
      <aside class="hub-sidebar">
        <button class="hub-create-btn" id="hub-btn-create">${window.icon('plus', 17)}<span>Tạo mới</span></button>
        <button class="hub-nav-item hub-link-btn" id="hub-btn-open-url" data-hub-action="open-url">
          ${window.icon('cloudLink', 18)}<span>Mở liên kết</span>
        </button>
        ${navBtn('home', 'home', 'Trang chủ')}
        ${navBtn('frequent', 'pin', 'Ghim nhanh', freqCount)}
        ${navBtn('templates', 'template', 'Kho mẫu PC', totalTpl)}
        ${navBtn('files', 'folderLine', 'Tệp của tôi', activeFiles.length)}
        <div class="hub-nav-sep"></div>
        ${navBtn('word', 'wordBadge', 'Gehihi Docs', wordCount)}
        ${navBtn('ppt', 'pptBadge', 'Gehihi Slides', pptCount)}
        ${navBtn('pdf', 'pdfBadge', 'Tài liệu PDF', pdfCount)}
        <div class="hub-nav-sep"></div>
        ${navBtn('starred', 'star', 'Đã gắn sao', starCount)}
        ${navBtn('trash', 'trash', 'Thùng rác', trashCount)}
        <div class="hub-nav-sep"></div>
        <div class="hub-tags-section">Thẻ phân loại</div>
        ${S().FILE_TAGS.map((t) => {
          const cnt = activeFiles.filter((f) => f.tag === t.id).length;
          return `<button class="hub-nav-item ${state.section === 'tag:' + t.id ? 'active' : ''}" data-hub-nav="tag:${t.id}">
            <span class="tag-dot" style="background:${t.color};"></span>
            <span>${t.label}</span>
            ${cnt ? `<em class="hub-nav-count">${cnt}</em>` : ''}
          </button>`;
        }).join('')}
      </aside>`;
  }

  function renderTemplatesSection() {
    const wLen = S().WORD_TEMPLATES.length, pLen = S().PPT_TEMPLATES.length;
    const all = [...S().WORD_TEMPLATES, ...S().PPT_TEMPLATES].filter((t) => state.templateFilter === 'all' || t.type === state.templateFilter);
    return `
      <div class="hub-header">
        <h1 class="hub-title">Kho mẫu chuyên nghiệp (${wLen + pLen} mẫu)</h1>
        <div style="margin-left:auto;display:flex;gap:6px;">
          <button class="btn btn-sm ${state.templateFilter === 'all' ? 'btn-primary' : ''}" data-tpl-filter="all">Tất cả (${wLen + pLen})</button>
          <button class="btn btn-sm ${state.templateFilter === 'word' ? 'btn-primary' : ''}" data-tpl-filter="word">Gehihi Docs (${wLen})</button>
          <button class="btn btn-sm ${state.templateFilter === 'ppt' ? 'btn-primary' : ''}" data-tpl-filter="ppt">Gehihi Slides (${pLen})</button>
        </div>
      </div>
      <div class="hub-scroll">
        <div class="template-grid">
          ${all.map((t) => `
            <button class="template-card" data-use-tpl="${t.id}">
              <div class="template-thumb">
                ${t.type === 'word'
                  ? `<div style="width:82px;height:102px;background:${t.color};border-top:6px solid ${t.accent};border-radius:3px;box-shadow:0 3px 10px rgba(0,0,0,.14);padding:7px;text-align:left;">
                      <div style="height:4px;background:${t.accent};opacity:.75;margin-bottom:5px;border-radius:2px;width:72%;"></div>
                      <div style="height:2.5px;background:#CBD5E1;margin-bottom:4px;"></div>
                      <div style="height:2.5px;background:#CBD5E1;margin-bottom:4px;width:85%;"></div>
                      <div style="height:2.5px;background:#CBD5E1;margin-bottom:8px;width:65%;"></div>
                      <div style="height:18px;border:1px solid #CBD5E1;border-radius:2px;"></div>
                    </div>`
                  : `<div style="width:170px;height:96px;background:${t.bg};border-radius:5px;box-shadow:0 4px 12px rgba(0,0,0,.2);padding:12px;display:flex;flex-direction:column;justify-content:center;">
                      <div style="height:5px;width:62%;background:${t.accent};border-radius:2px;margin-bottom:6px;"></div>
                      <div style="height:3px;width:84%;background:rgba(148,163,184,.65);border-radius:2px;margin-bottom:4px;"></div>
                      <div style="height:3px;width:48%;background:rgba(148,163,184,.45);border-radius:2px;"></div>
                    </div>`}
              </div>
              <div class="template-info">
                <strong>${window.icon(t.type === 'word' ? 'wordBadge' : 'pptBadge', 16)} ${S().escHtml(t.name)}</strong>
                <span>${S().escHtml(t.desc)}</span>
              </div>
            </button>`).join('')}
        </div>
      </div>`;
  }

  function renderExplorerBody(ws) {
    const isTrash = state.section === 'trash';
    const isFiles = state.section === 'files';
    const isHome = state.section === 'home';
    const isFrequent = state.section === 'frequent';
    const isTag = state.section.startsWith('tag:');
    const activeTagId = isTag ? state.section.slice(4) : null;
    const q = state.search.trim();

    let folders = [], files = [];
    if (isTrash) {
      folders = ws.folders.filter((f) => f.isTrashed && (!q || f.name.toLowerCase().includes(q.toLowerCase())));
      files = ws.files.filter((f) => f.isTrashed && matchesSearch(f, q));
    } else if (isFiles && !q) {
      folders = ws.folders.filter((f) => !f.isTrashed && (f.parentId || null) === (state.currentFolderId || null));
      files = ws.files.filter((f) => !f.isTrashed && (f.folderId || null) === (state.currentFolderId || null));
    } else if (isHome) {
      folders = q ? ws.folders.filter((f) => !f.isTrashed && f.name.toLowerCase().includes(q.toLowerCase())) : ws.folders.filter((f) => !f.isTrashed && !f.parentId);
      files = ws.files.filter((f) => !f.isTrashed && matchesSearch(f, q));
    } else if (isFrequent) {
      files = ws.files.filter((f) => !f.isTrashed && (f.pinned || (f.openCount || 0) > 0) && matchesSearch(f, q));
    } else if (state.section === 'word') {
      files = ws.files.filter((f) => !f.isTrashed && f.type === 'word' && matchesSearch(f, q));
    } else if (state.section === 'ppt') {
      files = ws.files.filter((f) => !f.isTrashed && f.type === 'ppt' && matchesSearch(f, q));
    } else if (state.section === 'pdf') {
      files = ws.files.filter((f) => !f.isTrashed && f.type === 'pdf' && matchesSearch(f, q));
    } else if (state.section === 'starred') {
      files = ws.files.filter((f) => !f.isTrashed && f.starred && matchesSearch(f, q));
    } else if (isTag) {
      files = ws.files.filter((f) => !f.isTrashed && f.tag === activeTagId && matchesSearch(f, q));
    } else if (isFiles && q) {
      folders = ws.folders.filter((f) => !f.isTrashed && f.name.toLowerCase().includes(q.toLowerCase()));
      files = ws.files.filter((f) => !f.isTrashed && matchesSearch(f, q));
    }

    files = files.map((f) => ({ ...f, _size: S().estimateFileSize(f) }));
    const sortedFolders = sortItems(folders);
    const sortedFiles = sortItems(files);

    const activeAll = ws.files.filter((f) => !f.isTrashed);
    const heroHtml = isHome && !q ? `
      <div class="hub-hero">
        <div style="z-index:1;display:flex;align-items:center;gap:16px;">
          <img src="img/gehihi-logo.png" class="hub-hero-avatar" alt="Gehihi Office PC v6.1">
          <div>
            <h2>${greetingText()} Sẵn sàng làm việc cùng Gehihi Office PC v6.1</h2>
            <p>28+ phông chữ Việt offline, Docs chuẩn WPS/Word, Slides 49 hình khối &amp; 22 chuyển cảnh, xuất chuẩn .docx, .pptx, PDF, ODT, RTF, Markdown &amp; ảnh Slide PNG, PDF Viewer &amp; Bút Lenovo.</p>
          </div>
        </div>
        <div class="hub-hero-stats">
          <div class="hero-stat"><strong>${activeAll.length}</strong><span>Tất cả tệp</span></div>
          <div class="hero-stat"><strong>${activeAll.filter((f) => f.type === 'word').length}</strong><span>Docs</span></div>
          <div class="hero-stat"><strong>${activeAll.filter((f) => f.type === 'ppt').length}</strong><span>Slides</span></div>
          <div class="hero-stat"><strong>${activeAll.filter((f) => f.type === 'pdf').length}</strong><span>PDF</span></div>
        </div>
      </div>` : '';

    const quickHtml = isHome && !q ? `
      <div class="quick-new-strip">
        <button class="quick-card" data-use-tpl="w-blank">${window.icon('wordBadge', 34)}<div class="quick-card-text"><strong>Gehihi Docs mới</strong><span>Khổ A4 chuẩn PC</span></div></button>
        <button class="quick-card" data-use-tpl="w-cong-van">${window.icon('wordBadge', 34)}<div class="quick-card-text"><strong>Công văn NĐ 30</strong><span>Chuẩn hành chính VN</span></div></button>
        <button class="quick-card" data-use-tpl="p-blank">${window.icon('pptBadge', 34)}<div class="quick-card-text"><strong>Gehihi Slides mới</strong><span>Tỉ lệ 16:9</span></div></button>
        <button class="quick-card" data-hub-quick-url="1">${window.icon('cloudLink', 30)}<div class="quick-card-text"><strong>Mở liên kết</strong><span>Google Docs / Drive</span></div></button>
      </div>` : '';

    const titles = {
      home: 'Trang chủ Gehihi Office PC',
      frequent: 'Ghim nhanh (Frequently Used)',
      files: 'Quản lý tệp (File Explorer)',
      word: 'Tài liệu Gehihi Docs (.docx)',
      ppt: 'Bản trình chiếu Gehihi Slides (.pptx)',
      pdf: 'Tài liệu PDF & Chú thích Bút Lenovo',
      starred: 'Tài liệu đã gắn sao',
      trash: 'Thùng rác (Recycle Bin)'
    };
    const headerTitle = isTag ? `Thẻ: ${(tagInfo(activeTagId) || {}).label || ''}` : (titles[state.section] || 'Gehihi Office PC');
    const crumbs = isFiles ? getFolderPath(ws, state.currentFolderId) : [];

    const selectedArr = Array.from(state.selectedIds);
    const bulkHtml = selectedArr.length > 0 ? `
      <div class="bulk-bar">
        <strong>Đã chọn ${selectedArr.length} tệp</strong>
        ${isTrash ? `<button class="btn btn-sm" id="bulk-restore">${window.icon('restore', 14)} Khôi phục</button><button class="btn btn-sm btn-danger" id="bulk-delete-perm">${window.icon('trash', 14)} Xóa vĩnh viễn</button>`
          : `<button class="btn btn-sm" id="bulk-move">${window.icon('move', 14)} Di chuyển</button><button class="btn btn-sm btn-danger" id="bulk-trash">${window.icon('trash', 14)} Vào thùng rác</button>`}
        <button class="btn btn-sm btn-ghost" id="bulk-clear" style="margin-left:auto;">Bỏ chọn</button>
      </div>` : '';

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
              <button class="icon-act" data-folder-more="${f.id}">${window.icon('more', 16)}</button>
            </div>
          </div>`).join('')}
      </div>` : '';

    let filesHtml = '';
    if (!sortedFiles.length && !sortedFolders.length) {
      filesHtml = `<div class="empty-state">${window.icon(isTrash ? 'trash' : isFrequent ? 'pin' : 'folderLine', 46)}<div style="font-size:15px;font-weight:600;color:var(--text);">${isTrash ? 'Thùng rác đang trống' : isFrequent ? 'Chưa có tệp nào được ghim hoặc mở gần đây' : 'Chưa có tệp nào phù hợp'}</div><div style="font-size:12.5px;">${isFrequent ? 'Bấm chuột phải (hoặc nút ⋮) vào một tệp để chọn "Ghim vào Ghim nhanh".' : 'Nhấn "+ Tạo mới", "Mở liên kết" hoặc "Nhập tệp" để bắt đầu.'}</div></div>`;
    } else if (state.viewMode === 'details') {
      const sortArrow = (k) => state.sortBy === k ? (state.sortDir === 'asc' ? ' ▲' : ' ▼') : '';
      filesHtml = `<div class="section-heading"><span>Tệp tin (${sortedFiles.length})</span></div>
        <div class="explorer-table-wrap"><table class="explorer-table"><thead><tr>
          <th style="width:36px;"><input type="checkbox" id="chk-all" ${sortedFiles.length && sortedFiles.every((f) => state.selectedIds.has(f.id)) ? 'checked' : ''}></th>
          <th data-sort="title">Tên tệp${sortArrow('title')}</th>
          <th style="width:110px;">Thẻ</th>
          <th data-sort="type" style="width:124px;">Loại${sortArrow('type')}</th>
          <th style="width:130px;">Thư mục</th>
          <th data-sort="updatedAt" style="width:136px;">Sửa gần nhất${sortArrow('updatedAt')}</th>
          <th data-sort="size" style="width:84px;">Dung lượng${sortArrow('size')}</th>
          <th style="width:134px;text-align:right;">Thao tác</th>
        </tr></thead><tbody>
        ${sortedFiles.map((f) => `<tr class="${state.selectedIds.has(f.id) ? 'selected' : ''}" data-ctx-file="${f.id}">
          <td><input type="checkbox" data-chk-file="${f.id}" ${state.selectedIds.has(f.id) ? 'checked' : ''}></td>
          <td><div class="file-cell-name" data-open-file="${f.id}">${window.icon(S().fileBadgeIcon(f.type), 22)}<span>${S().escHtml(f.title)}</span>${f.pinned ? window.icon('pinFill', 13) : ''}${f.pin ? window.icon('lock', 13) : ''}</div></td>
          <td>${renderTagPill(f.tag)}</td>
          <td>${f.type === 'word' ? 'Gehihi Docs' : f.type === 'pdf' ? 'Tài liệu PDF' : 'Gehihi Slides'}</td>
          <td style="color:var(--text-muted);">${S().escHtml(folderName(ws, f.folderId))}</td>
          <td style="color:var(--text-muted);">${S().formatDate(f.updatedAt)}</td>
          <td style="color:var(--text-muted);">${S().formatBytes(f._size)}</td>
          <td><div class="row-actions">
            ${!isTrash ? `<button class="icon-act" data-pin-file="${f.id}" title="${f.pinned ? 'Bỏ ghim nhanh' : 'Ghim nhanh'}">${window.icon(f.pinned ? 'pinFill' : 'pin', 14)}</button>` : ''}
            ${!isTrash ? `<button class="icon-act" data-preview-file="${f.id}" title="Xem nhanh">${window.icon('eye', 15)}</button>` : ''}
            ${!isTrash ? `<button class="icon-act ${f.starred ? 'starred' : ''}" data-star-file="${f.id}">${window.icon(f.starred ? 'starFill' : 'star', 15)}</button>` : ''}
            <button class="icon-act" data-file-more="${f.id}">${window.icon('more', 15)}</button>
          </div></td>
        </tr>`).join('')}</tbody></table></div>`;
    } else {
      filesHtml = `<div class="section-heading"><span>${isHome ? 'Tài liệu gần đây' : isFrequent ? 'Tệp ghim & hay dùng' : 'Tệp tin'} (${sortedFiles.length})</span></div>
        <div class="tiles-grid">
          ${sortedFiles.map((f) => `<div class="file-tile ${state.selectedIds.has(f.id) ? 'selected' : ''}" data-open-file="${f.id}" data-ctx-file="${f.id}">
            <div class="tile-preview">
              <input type="checkbox" class="tile-check" data-chk-file="${f.id}" ${state.selectedIds.has(f.id) ? 'checked' : ''}>
              ${renderFilePreview(f)}
              ${f.pinned ? `<span class="tile-pin-badge" title="Đã ghim nhanh">${window.icon('pinFill', 12)}</span>` : ''}
              ${f.pin ? `<span class="tile-lock-badge">${window.icon('lock', 11)} Khóa</span>` : ''}
              <button class="icon-act tile-more" data-file-more="${f.id}">${window.icon('more', 16)}</button>
            </div>
            <div class="tile-meta">
              <div class="tile-title">${window.icon(S().fileBadgeIcon(f.type), 18)}<span>${S().escHtml(f.title)}</span></div>
              <div class="tile-sub">
                <span>${f.openCount ? `Mở ${f.openCount}× • ` : ''}${S().formatDate(f.updatedAt)}</span>
                <div style="display:flex;align-items:center;gap:4px;">
                  ${renderTagPill(f.tag)}
                  ${!isTrash ? `<button class="icon-act ${f.starred ? 'starred' : ''}" style="width:22px;height:22px;" data-star-file="${f.id}">${window.icon(f.starred ? 'starFill' : 'star', 14)}</button>` : ''}
                </div>
              </div>
            </div>
          </div>`).join('')}
        </div>`;
    }

    return `
      <div class="hub-header">
        <h1 class="hub-title">${headerTitle}</h1>
        <div style="margin-left:auto;display:flex;gap:6px;flex-wrap:wrap;">
          ${isTrash ? `<button class="btn btn-danger btn-sm" id="btn-empty-trash">${window.icon('trash', 15)} Dọn sạch thùng rác</button>` : `
            <button class="btn btn-sm" id="btn-quick-sync" title="Quét lại tệp mới sửa trong thư mục làm việc">${window.icon('sync', 15)} Đồng bộ nhanh</button>
            <button class="btn btn-sm" id="btn-new-folder">${window.icon('folderPlus', 15)} Thư mục mới</button>
            <button class="btn btn-sm" id="btn-import-device">${window.icon('import', 15)} Nhập tệp</button>
            <button class="btn btn-sm" id="btn-backup-ws">${window.icon('export', 15)} Sao lưu</button>`}
        </div>
      </div>
      ${isFiles ? `<div class="breadcrumb"><button class="crumb-btn ${!state.currentFolderId ? 'current' : ''}" data-crumb="">${window.icon('folderLine', 13)} Tệp của tôi</button>${crumbs.map((c, i) => `<span>›</span><button class="crumb-btn ${i === crumbs.length - 1 ? 'current' : ''}" data-crumb="${c.id}">${S().escHtml(c.name)}</button>`).join('')}</div>` : ''}
      <div class="hub-toolbar">
        <div class="search-box">${window.icon('search', 15)}<input type="text" id="hub-search-input" placeholder="Tìm tên tệp hoặc nội dung bên trong..." value="${S().escHtml(state.search)}">${state.search ? `<button class="icon-act" style="width:20px;height:20px;" id="hub-search-clear">${window.icon('close', 12)}</button>` : ''}</div>
        <select class="rbtn-select" id="hub-sort-select" style="height:33px;">
          <option value="updatedAt:desc" ${state.sortBy === 'updatedAt' && state.sortDir === 'desc' ? 'selected' : ''}>Mới sửa nhất</option>
          <option value="updatedAt:asc" ${state.sortBy === 'updatedAt' && state.sortDir === 'asc' ? 'selected' : ''}>Cũ nhất</option>
          <option value="title:asc" ${state.sortBy === 'title' && state.sortDir === 'asc' ? 'selected' : ''}>Tên A → Z</option>
          <option value="title:desc" ${state.sortBy === 'title' && state.sortDir === 'desc' ? 'selected' : ''}>Tên Z → A</option>
          <option value="size:desc" ${state.sortBy === 'size' && state.sortDir === 'desc' ? 'selected' : ''}>Dung lượng lớn</option>
        </select>
        <div style="display:flex;border:1px solid var(--border);border-radius:7px;overflow:hidden;">
          <button class="icon-act" style="border-radius:0;background:${state.viewMode === 'tiles' ? 'var(--accent-light)' : 'var(--bg-surface)'};color:${state.viewMode === 'tiles' ? 'var(--accent)' : 'inherit'};" id="btn-view-tiles">${window.icon('grid', 16)}</button>
          <button class="icon-act" style="border-radius:0;background:${state.viewMode === 'details' ? 'var(--accent-light)' : 'var(--bg-surface)'};color:${state.viewMode === 'details' ? 'var(--accent)' : 'inherit'};" id="btn-view-details">${window.icon('list', 16)}</button>
        </div>
      </div>
      ${bulkHtml}
      <div class="hub-scroll">${heroHtml}${quickHtml}${foldersBlock}${filesHtml}</div>`;
  }

  function render(container, ws) {
    container.innerHTML = `<div class="hub-layout">${renderSidebar(ws)}<section class="hub-main">${state.section === 'templates' ? renderTemplatesSection() : renderExplorerBody(ws)}</section></div>`;
    bindEvents(container, ws);
  }

  function showFileContextMenu(file, x, y) {
    const items = file.isTrashed ? [
      { label: 'Khôi phục tệp', icon: 'restore', action: () => A().restoreFile(file.id) },
      { sep: true },
      { label: 'Xóa vĩnh viễn', icon: 'trash', danger: true, action: () => A().deleteFilePermanently(file.id) }
    ] : [
      { label: 'Mở tài liệu', icon: S().fileBadgeIcon(file.type), action: () => A().openFile(file.id) },
      { label: 'Xem nhanh (Quick Preview)', icon: 'eye', action: () => A().quickPreviewFile(file.id) },
      { label: file.pinned ? 'Bỏ ghim khỏi Ghim nhanh' : 'Ghim vào Ghim nhanh', icon: file.pinned ? 'pinFill' : 'pin', action: () => A().togglePinFile(file.id) },
      { label: file.starred ? 'Bỏ gắn sao' : 'Gắn sao yêu thích', icon: file.starred ? 'starFill' : 'star', action: () => A().toggleStar(file.id) },
      { label: 'Gắn thẻ màu phân loại...', icon: 'tag', action: () => A().promptSetTag(file.id) },
      { sep: true },
      { label: 'Đổi tên tệp...', icon: 'edit', action: () => A().promptRenameFile(file.id) },
      { label: 'Nhân bản (Tạo bản sao)', icon: 'copy', action: () => A().duplicateFile(file.id) },
      { label: 'Di chuyển tới thư mục...', icon: 'move', action: () => A().promptMoveFiles([file.id]) },
      { label: 'Lịch sử phiên bản', icon: 'history', action: () => A().openVersionHistory(file.id) },
      { label: file.pin ? 'Đổi / Gỡ mật khẩu PIN' : 'Đặt mật khẩu khóa tệp (PIN)', icon: file.pin ? 'unlock' : 'lock', action: () => A().promptSetPin(file.id) },
      { sep: true },
      ...(file.type === 'pdf'
        ? [
            { label: 'Lưu tệp PDF gốc', icon: 'export', action: () => A().exportDocNative(file.id, 'pdf') },
            { label: 'In / Xuất PDF kèm chú thích', icon: 'pdf', action: () => A().printDocById(file.id) }
          ]
        : [
            { label: file.type === 'word' ? 'Xuất Word chuẩn (.docx)' : 'Xuất PowerPoint chuẩn (.pptx)', icon: file.type === 'word' ? 'wordBadge' : 'pptBadge', action: () => window.OfficeExport.exportAs(file, file.type === 'word' ? 'docx' : 'pptx') },
            { label: 'Xuất sang định dạng khác…', icon: 'export', action: () => window.OfficeExport.openExportDialog(file) },
            { label: 'In / Xuất PDF', icon: 'pdf', action: () => A().printDocById(file.id) }
          ]),
      { label: 'Chia sẻ qua ứng dụng khác', icon: 'share', action: () => A().shareDocById(file.id) },
      { sep: true },
      { label: 'Chuyển vào Thùng rác', icon: 'trash', danger: true, action: () => A().trashFiles([file.id]) }
    ];
    A().showContextMenu(items, x, y);
  }

  function showFolderContextMenu(folder, x, y) {
    const items = folder.isTrashed ? [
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
      btn.onclick = () => { state.section = btn.dataset.hubNav; state.selectedIds.clear(); if (state.section !== 'files') state.currentFolderId = null; A().render(); };
    });
    const openUrlBtn = container.querySelector('#hub-btn-open-url');
    if (openUrlBtn) openUrlBtn.onclick = () => window.OfficeFileDispatcher.openUrlModal();
    container.querySelectorAll('[data-hub-quick-url]').forEach((b) => {
      b.onclick = () => window.OfficeFileDispatcher.openUrlModal();
    });
    const createBtn = container.querySelector('#hub-btn-create');
    if (createBtn) createBtn.onclick = () => A().showCreateBottomSheet(state.currentFolderId);
    container.querySelectorAll('[data-tpl-filter]').forEach((b) => { b.onclick = () => { state.templateFilter = b.dataset.tplFilter; A().render(); }; });
    container.querySelectorAll('[data-use-tpl]').forEach((b) => { b.onclick = () => A().createFromTemplate(b.dataset.useTpl, state.currentFolderId); });
    container.querySelectorAll('[data-crumb]').forEach((b) => { b.onclick = () => { state.currentFolderId = b.dataset.crumb || null; state.selectedIds.clear(); A().render(); }; });
    const syncBtn = container.querySelector('#btn-quick-sync'); if (syncBtn) syncBtn.onclick = () => A().quickSyncWorkspace();
    const nf = container.querySelector('#btn-new-folder'); if (nf) nf.onclick = () => A().promptNewFolder(state.currentFolderId);
    const im = container.querySelector('#btn-import-device'); if (im) im.onclick = () => A().importFromDevice();
    const bk = container.querySelector('#btn-backup-ws'); if (bk) bk.onclick = () => A().exportWorkspaceBackup();
    const et = container.querySelector('#btn-empty-trash'); if (et) et.onclick = () => A().emptyTrash();

    const searchInp = container.querySelector('#hub-search-input');
    if (searchInp) {
      searchInp.oninput = (e) => {
        state.search = e.target.value;
        const pos = searchInp.selectionStart;
        A().render();
        const nextInp = document.getElementById('hub-search-input');
        if (nextInp) { nextInp.focus(); try { nextInp.setSelectionRange(pos, pos); } catch (_) {} }
      };
    }
    const cs = container.querySelector('#hub-search-clear'); if (cs) cs.onclick = () => { state.search = ''; A().render(); };
    const sortSel = container.querySelector('#hub-sort-select');
    if (sortSel) sortSel.onchange = () => { const [b, d] = sortSel.value.split(':'); state.sortBy = b; state.sortDir = d; A().render(); };
    container.querySelectorAll('th[data-sort]').forEach((th) => {
      th.onclick = () => { const k = th.dataset.sort; if (state.sortBy === k) state.sortDir = state.sortDir === 'asc' ? 'desc' : 'asc'; else { state.sortBy = k; state.sortDir = k === 'title' ? 'asc' : 'desc'; } A().render(); };
    });
    const vt = container.querySelector('#btn-view-tiles'); if (vt) vt.onclick = () => { state.viewMode = 'tiles'; A().render(); };
    const vd = container.querySelector('#btn-view-details'); if (vd) vd.onclick = () => { state.viewMode = 'details'; A().render(); };

    const chkAll = container.querySelector('#chk-all');
    if (chkAll) chkAll.onchange = () => { const ids = Array.from(container.querySelectorAll('[data-chk-file]')).map((el) => el.dataset.chkFile); if (chkAll.checked) ids.forEach((id) => state.selectedIds.add(id)); else ids.forEach((id) => state.selectedIds.delete(id)); A().render(); };
    container.querySelectorAll('[data-chk-file]').forEach((chk) => { chk.onclick = (e) => e.stopPropagation(); chk.onchange = () => { if (chk.checked) state.selectedIds.add(chk.dataset.chkFile); else state.selectedIds.delete(chk.dataset.chkFile); A().render(); }; });

    const bc = container.querySelector('#bulk-clear'); if (bc) bc.onclick = () => { state.selectedIds.clear(); A().render(); };
    const bm = container.querySelector('#bulk-move'); if (bm) bm.onclick = () => A().promptMoveFiles(Array.from(state.selectedIds));
    const bt = container.querySelector('#bulk-trash'); if (bt) bt.onclick = () => { A().trashFiles(Array.from(state.selectedIds)); state.selectedIds.clear(); };
    const br = container.querySelector('#bulk-restore'); if (br) br.onclick = () => { Array.from(state.selectedIds).forEach((id) => A().restoreFile(id)); state.selectedIds.clear(); };
    const bd = container.querySelector('#bulk-delete-perm'); if (bd) bd.onclick = () => { if (confirm('Xóa vĩnh viễn các tệp đã chọn?')) { Array.from(state.selectedIds).forEach((id) => A().deleteFilePermanently(id, true)); state.selectedIds.clear(); A().render(); } };

    container.querySelectorAll('[data-open-folder]').forEach((el) => { el.onclick = () => { const f = ws.folders.find((x) => x.id === el.dataset.openFolder); if (!f || f.isTrashed) return; state.section = 'files'; state.currentFolderId = f.id; state.selectedIds.clear(); A().render(); }; });
    container.querySelectorAll('[data-open-file]').forEach((el) => { el.onclick = () => { const f = ws.files.find((x) => x.id === el.dataset.openFile); if (!f) return; if (f.isTrashed) A().toast('Hãy khôi phục tệp khỏi Thùng rác trước.'); else A().openFile(f.id); }; });
    container.querySelectorAll('[data-pin-file]').forEach((b) => { b.onclick = (e) => { e.stopPropagation(); A().togglePinFile(b.dataset.pinFile); }; });
    container.querySelectorAll('[data-preview-file]').forEach((b) => { b.onclick = (e) => { e.stopPropagation(); A().quickPreviewFile(b.dataset.previewFile); }; });
    container.querySelectorAll('[data-star-file]').forEach((b) => { b.onclick = (e) => { e.stopPropagation(); A().toggleStar(b.dataset.starFile); }; });
    container.querySelectorAll('[data-file-more]').forEach((b) => { b.onclick = (e) => { e.stopPropagation(); const f = ws.files.find((x) => x.id === b.dataset.fileMore); if (f) { const r = b.getBoundingClientRect(); showFileContextMenu(f, r.left, r.bottom + 4); } }; });
    container.querySelectorAll('[data-folder-more]').forEach((b) => { b.onclick = (e) => { e.stopPropagation(); const f = ws.folders.find((x) => x.id === b.dataset.folderMore); if (f) { const r = b.getBoundingClientRect(); showFolderContextMenu(f, r.left, r.bottom + 4); } }; });
    container.querySelectorAll('[data-ctx-file]').forEach((el) => { el.oncontextmenu = (e) => { e.preventDefault(); const f = ws.files.find((x) => x.id === el.dataset.ctxFile); if (f) showFileContextMenu(f, e.clientX, e.clientY); }; });
    container.querySelectorAll('[data-ctx-folder]').forEach((el) => { el.oncontextmenu = (e) => { e.preventDefault(); const f = ws.folders.find((x) => x.id === el.dataset.ctxFolder); if (f) showFolderContextMenu(f, e.clientX, e.clientY); }; });
  }

  window.OfficeExplorer = { render, state };
})();
