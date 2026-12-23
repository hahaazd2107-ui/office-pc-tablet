/* ============================================================================
   Gehihi Office PC v6.1 — Offline 28-Font Registry & Visual Font Picker
   Backed by bundled Vietnamese + Latin .woff2 subsets in vendor/fonts/
   ============================================================================ */
(function () {
  const RECENT_KEY = 'gehihi_recent_fonts_v6';

  const CATEGORIES = [
    {
      id: 'sans',
      name: 'Phông Tiếng Việt Hiện đại (Sans-Serif)',
      fonts: [
        { name: 'Be Vietnam Pro', label: 'Be Vietnam Pro', stack: "'Be Vietnam Pro', sans-serif", badge: 'Offline' },
        { name: 'Inter', label: 'Inter', stack: "'Inter', sans-serif", badge: 'Offline' },
        { name: 'Montserrat', label: 'Montserrat', stack: "'Montserrat', sans-serif", badge: 'Offline' },
        { name: 'Nunito', label: 'Nunito', stack: "'Nunito', sans-serif", badge: 'Offline' },
        { name: 'Calibri', label: 'Calibri', stack: "'Calibri', 'Nunito', sans-serif", badge: 'Office' },
        { name: 'Segoe UI', label: 'Segoe UI', stack: "'Segoe UI', 'Inter', sans-serif" },
        { name: 'Roboto', label: 'Roboto', stack: "'Roboto', 'Inter', sans-serif" },
        { name: 'Arial', label: 'Arial', stack: "Arial, Helvetica, sans-serif" },
        { name: 'Tahoma', label: 'Tahoma', stack: "Tahoma, 'Be Vietnam Pro', sans-serif" },
        { name: 'Verdana', label: 'Verdana', stack: "Verdana, Geneva, sans-serif" }
      ]
    },
    {
      id: 'serif',
      name: 'Hành chính, Sách & Học thuật (Serif)',
      fonts: [
        { name: 'Times New Roman', label: 'Times New Roman', stack: "'Times New Roman', 'Lora', serif" },
        { name: 'Lora', label: 'Lora', stack: "'Lora', Georgia, serif", badge: 'Offline' },
        { name: 'Merriweather', label: 'Merriweather', stack: "'Merriweather', Georgia, serif", badge: 'Offline' },
        { name: 'Playfair Display', label: 'Playfair Display', stack: "'Playfair Display', Georgia, serif", badge: 'Offline' },
        { name: 'Cambria', label: 'Cambria', stack: "'Cambria', 'Merriweather', serif", badge: 'Office' },
        { name: 'Garamond', label: 'Garamond', stack: "'Garamond', 'Lora', serif", badge: 'Office' },
        { name: 'Georgia', label: 'Georgia', stack: "Georgia, 'Lora', serif" },
        { name: 'Noto Serif', label: 'Noto Serif', stack: "'Noto Serif', 'Merriweather', serif" }
      ]
    },
    {
      id: 'display',
      name: 'Tiêu đề, Poster & Trưng bày (Display)',
      fonts: [
        { name: 'Oswald', label: 'Oswald', stack: "'Oswald', sans-serif", badge: 'Offline' },
        { name: 'Impact', label: 'Impact', stack: "Impact, 'Oswald', sans-serif" },
        { name: 'Trebuchet MS', label: 'Trebuchet MS', stack: "'Trebuchet MS', 'Montserrat', sans-serif" },
        { name: 'Arial Black', label: 'Arial Black', stack: "'Arial Black', 'Montserrat', sans-serif" }
      ]
    },
    {
      id: 'handwriting',
      name: 'Viết tay & Nghệ thuật (Handwriting)',
      fonts: [
        { name: 'Dancing Script', label: 'Dancing Script', stack: "'Dancing Script', cursive", badge: 'Offline' },
        { name: 'Patrick Hand', label: 'Patrick Hand', stack: "'Patrick Hand', cursive", badge: 'Offline' },
        { name: 'Comic Sans MS', label: 'Comic Sans MS', stack: "'Comic Sans MS', 'Patrick Hand', cursive" }
      ]
    },
    {
      id: 'mono',
      name: 'Lập trình & Kỹ thuật (Monospace)',
      fonts: [
        { name: 'JetBrains Mono', label: 'JetBrains Mono', stack: "'JetBrains Mono', monospace", badge: 'Offline' },
        { name: 'Consolas', label: 'Consolas', stack: "'Consolas', 'JetBrains Mono', monospace", badge: 'Office' },
        { name: 'Courier New', label: 'Courier New', stack: "'Courier New', 'JetBrains Mono', monospace" }
      ]
    }
  ];

  const LIST = CATEGORIES.flatMap((c) => c.fonts.map((f) => ({ ...f, category: c.id, categoryName: c.name })));

  function findByName(name) {
    if (!name) return null;
    const clean = String(name).replace(/['"]/g, '').split(',')[0].trim().toLowerCase();
    return LIST.find((f) => f.name.toLowerCase() === clean) || null;
  }

  function resolveStack(name) {
    const found = findByName(name);
    return found ? found.stack : (name ? `'${String(name).replace(/['"]/g, '')}', 'Be Vietnam Pro', sans-serif` : "'Be Vietnam Pro', sans-serif");
  }

  function getRecent() {
    try {
      const arr = JSON.parse(localStorage.getItem(RECENT_KEY) || '[]');
      if (Array.isArray(arr)) return arr.map(findByName).filter(Boolean).slice(0, 5);
    } catch (_) {}
    return [];
  }

  function pushRecent(name) {
    try {
      const arr = JSON.parse(localStorage.getItem(RECENT_KEY) || '[]').filter((x) => x !== name);
      arr.unshift(name);
      localStorage.setItem(RECENT_KEY, JSON.stringify(arr.slice(0, 5)));
    } catch (_) {}
  }

  function openPicker({ anchorEl, currentFont = '', onSelect }) {
    const old = document.getElementById('office-font-popover');
    if (old) {
      const sameAnchor = old._anchor === anchorEl;
      old.remove();
      if (sameAnchor) return;
    }

    const r = anchorEl ? anchorEl.getBoundingClientRect() : { left: 100, bottom: 100 };
    const pop = document.createElement('div');
    pop.id = 'office-font-popover';
    pop.className = 'font-picker-popover';
    pop._anchor = anchorEl;

    const curNorm = (findByName(currentFont) || {}).name || String(currentFont || '').replace(/['"]/g, '').split(',')[0].trim();

    pop.innerHTML = `
      <div class="fp-search-wrap">
        <input type="text" class="fp-search-inp" placeholder="Tìm nhanh trong ${LIST.length} phông chữ..." autocomplete="off">
      </div>
      <div class="fp-body"></div>
    `;
    document.body.appendChild(pop);

    const pw = Math.min(340, window.innerWidth - 16);
    const left = Math.max(8, Math.min(window.innerWidth - pw - 8, r.left));
    const top = Math.max(46, Math.min(window.innerHeight - 440, (r.bottom || 80) + 6));
    pop.style.width = pw + 'px';
    pop.style.left = left + 'px';
    pop.style.top = top + 'px';

    const body = pop.querySelector('.fp-body');
    const inp = pop.querySelector('.fp-search-inp');

    const renderList = (query = '') => {
      const q = query.trim().toLowerCase();
      let html = '';

      if (!q) {
        const rec = getRecent();
        if (rec.length) {
          html += `<div class="fp-cat-title">Gần đây</div>`;
          html += rec.map((f) => renderRow(f)).join('');
        }
      }

      let totalMatches = 0;
      CATEGORIES.forEach((cat) => {
        const hits = q
          ? cat.fonts.filter((f) => f.label.toLowerCase().includes(q) || cat.name.toLowerCase().includes(q))
          : cat.fonts;
        if (!hits.length) return;
        totalMatches += hits.length;
        html += `<div class="fp-cat-title">${cat.name}</div>`;
        html += hits.map((f) => renderRow(f)).join('');
      });

      if (!totalMatches) {
        html = `<div style="padding:18px;text-align:center;font-size:12px;color:var(--text-muted);">Không tìm thấy phông "${query.replace(/[<>]/g, '')}"</div>`;
      }
      body.innerHTML = html;

      body.querySelectorAll('.fp-item').forEach((btn) => {
        btn.onpointerdown = (e) => { e.preventDefault(); e.stopPropagation(); };
        btn.onclick = () => {
          const entry = findByName(btn.dataset.fpName);
          if (entry) {
            pushRecent(entry.name);
            if (typeof onSelect === 'function') onSelect(entry);
          }
          cleanup();
        };
      });
    };

    const renderRow = (f) => {
      const active = f.name === curNorm ? 'active' : '';
      return `<button type="button" class="fp-item ${active}" data-fp-name="${f.name}">
        <div class="fp-item-main">
          <span class="fp-item-name" style="font-family:${f.stack};">${f.label}</span>
          <span class="fp-item-sample" style="font-family:${f.stack};">Tiếng Việt AaBb 123</span>
        </div>
        ${f.badge ? `<span class="fp-badge ${f.badge === 'Offline' ? 'offline' : ''}">${f.badge}</span>` : ''}
      </button>`;
    };

    renderList('');

    inp.oninput = () => renderList(inp.value);
    inp.onkeydown = (e) => {
      if (e.key === 'Escape') { e.preventDefault(); cleanup(); }
    };

    const onOutside = (ev) => {
      if (!pop.contains(ev.target) && (!anchorEl || !anchorEl.contains(ev.target))) {
        cleanup();
      }
    };
    const cleanup = () => {
      pop.remove();
      document.removeEventListener('pointerdown', onOutside);
    };
    setTimeout(() => document.addEventListener('pointerdown', onOutside), 15);
  }

  window.OfficeFonts = {
    CATEGORIES,
    LIST,
    findByName,
    resolveStack,
    openPicker
  };
})();
