/* ============================================================================
   Gehihi Office PC v5.0 Shared Offline Utilities:
   1. Pure-JS Offline QR Code Generator (Reed-Solomon Version 1-6 Byte Mode)
   2. Touch & Stylus Drawing / Handwritten Signature Pad -> Transparent PNG
   3. Shared SVG Chart Renderer (used by both Word & PowerPoint)
   4. Offline Read Aloud (Native Android TTS + Web Speech fallback)
   ============================================================================ */
(function () {
  /* ==================== 1. PURE-JS QR CODE GENERATOR ==================== */
  // Compact standard QR Code encoder (Versions 1..6, Error Correction Level L, Byte mode)
  const QR = (function () {
    const EXP = new Uint8Array(512);
    const LOG = new Uint8Array(256);
    let x = 1;
    for (let i = 0; i < 255; i++) {
      EXP[i] = x;
      LOG[x] = i;
      x <<= 1;
      if (x & 0x100) x ^= 0x11d;
    }
    for (let i = 255; i < 512; i++) EXP[i] = EXP[i - 255];

    const gfMul = (a, b) => (a && b ? EXP[LOG[a] + LOG[b]] : 0);

    function rsGen(deg) {
      let poly = [1];
      for (let i = 0; i < deg; i++) {
        const next = new Array(poly.length + 1).fill(0);
        const factor = EXP[i];
        for (let j = 0; j < poly.length; j++) {
          next[j] ^= poly[j];
          next[j + 1] ^= gfMul(poly[j], factor);
        }
        poly = next;
      }
      return poly;
    }

    function rsEncode(data, ecLen) {
      const gen = rsGen(ecLen);
      const res = new Uint8Array(data.length + ecLen);
      res.set(data);
      for (let i = 0; i < data.length; i++) {
        const coef = res[i];
        if (coef !== 0) {
          for (let j = 0; j < gen.length; j++) {
            res[i + j] ^= gfMul(gen[j], coef);
          }
        }
      }
      return Array.from(res.slice(data.length));
    }

    // Version table (Level L): [totalDataCodewords, ecPerBlock, blocks, alignmentCenters]
    const VER = [
      null,
      { dc: 19, ec: 7, align: [] },
      { dc: 34, ec: 10, align: [6, 18] },
      { dc: 55, ec: 15, align: [6, 22] },
      { dc: 80, ec: 20, align: [6, 26] },
      { dc: 108, ec: 26, align: [6, 30] },
      { dc: 136, ec: 18, blocks: 2, align: [6, 34] }
    ];

    function utf8Bytes(str) {
      const out = [];
      for (let i = 0; i < str.length; i++) {
        let c = str.charCodeAt(i);
        if (c < 0x80) out.push(c);
        else if (c < 0x800) out.push(0xc0 | (c >> 6), 0x80 | (c & 0x3f));
        else out.push(0xe0 | (c >> 12), 0x80 | ((c >> 6) & 0x3f), 0x80 | (c & 0x3f));
      }
      return out;
    }

    function makeMatrix(text) {
      const bytes = utf8Bytes(String(text || 'Gehihi Office PC').slice(0, 128));
      let v = 1;
      while (v < 6 && bytes.length + 2 > VER[v].dc) v++;
      const spec = VER[v];
      const size = v * 4 + 17;

      const bits = [];
      const pushBits = (val, len) => { for (let i = len - 1; i >= 0; i--) bits.push((val >> i) & 1); };
      pushBits(0b0100, 4); // Byte mode
      pushBits(bytes.length, 8);
      bytes.forEach((b) => pushBits(b, 8));
      pushBits(0, Math.min(4, spec.dc * 8 - bits.length));
      while (bits.length % 8 !== 0) bits.push(0);
      const data = [];
      for (let i = 0; i < bits.length; i += 8) {
        let b = 0;
        for (let j = 0; j < 8; j++) b = (b << 1) | bits[i + j];
        data.push(b);
      }
      const pads = [0xec, 0x11];
      let pi = 0;
      while (data.length < spec.dc) data.push(pads[pi++ & 1]);

      let codewords;
      if (spec.blocks === 2) {
        const half = spec.dc / 2;
        const b1 = data.slice(0, half);
        const b2 = data.slice(half);
        const e1 = rsEncode(b1, spec.ec);
        const e2 = rsEncode(b2, spec.ec);
        codewords = [];
        for (let i = 0; i < half; i++) codewords.push(b1[i], b2[i]);
        for (let i = 0; i < spec.ec; i++) codewords.push(e1[i], e2[i]);
      } else {
        codewords = data.concat(rsEncode(data, spec.ec));
      }

      const mat = Array.from({ length: size }, () => new Int8Array(size).fill(-1));
      const resv = Array.from({ length: size }, () => new Uint8Array(size));
      const setMod = (r, c, val, isFunc = true) => {
        if (r >= 0 && c >= 0 && r < size && c < size) {
          mat[r][c] = val ? 1 : 0;
          if (isFunc) resv[r][c] = 1;
        }
      };

      const drawFinder = (tr, tc) => {
        for (let r = -1; r <= 7; r++) {
          for (let c = -1; c <= 7; c++) {
            const on = (r >= 0 && r <= 6 && (c === 0 || c === 6)) ||
              (c >= 0 && c <= 6 && (r === 0 || r === 6)) ||
              (r >= 2 && r <= 4 && c >= 2 && c <= 4);
            setMod(tr + r, tc + c, on);
          }
        }
      };
      drawFinder(0, 0);
      drawFinder(0, size - 7);
      drawFinder(size - 7, 0);

      // Timing patterns
      for (let i = 8; i < size - 8; i++) {
        setMod(6, i, i % 2 === 0);
        setMod(i, 6, i % 2 === 0);
      }

      // Alignment patterns
      if (spec.align.length) {
        for (const ar of spec.align) {
          for (const ac of spec.align) {
            if (resv[ar][ac]) continue;
            for (let dr = -2; dr <= 2; dr++) {
              for (let dc = -2; dc <= 2; dc++) {
                setMod(ar + dr, ac + dc, Math.max(Math.abs(dr), Math.abs(dc)) !== 1);
              }
            }
          }
        }
      }

      // Format info reservation + dark module
      for (let i = 0; i < 9; i++) {
        if (!resv[8][i]) { resv[8][i] = 1; mat[8][i] = 0; }
        if (!resv[i][8]) { resv[i][8] = 1; mat[i][8] = 0; }
      }
      for (let i = 0; i < 8; i++) {
        resv[8][size - 1 - i] = 1; mat[8][size - 1 - i] = 0;
        resv[size - 1 - i][8] = 1; mat[size - 1 - i][8] = 0;
      }
      setMod(size - 8, 8, 1);

      // Place data bits with mask 0 ((r + c) % 2 === 0)
      const allBits = [];
      codewords.forEach((cw) => { for (let i = 7; i >= 0; i--) allBits.push((cw >> i) & 1); });
      let bi = 0;
      let up = true;
      for (let col = size - 1; col > 0; col -= 2) {
        if (col === 6) col--;
        for (let step = 0; step < size; step++) {
          const r = up ? size - 1 - step : step;
          for (let d = 0; d < 2; d++) {
            const c = col - d;
            if (!resv[r][c]) {
              const bit = bi < allBits.length ? allBits[bi++] : 0;
              mat[r][c] = ((r + c) % 2 === 0) ? (bit ^ 1) : bit;
            }
          }
        }
        up = !up;
      }

      // Format bits for Level L (01) + Mask 0 (000) -> 0x77C4 (111011111000100)
      const fmt = 0x77c4;
      const fb = (i) => (fmt >> (14 - i)) & 1;
      const topCoords = [[8,0],[8,1],[8,2],[8,3],[8,4],[8,5],[8,7],[8,8],[7,8],[5,8],[4,8],[3,8],[2,8],[1,8],[0,8]];
      topCoords.forEach(([r, c], i) => { mat[r][c] = fb(i); });
      for (let i = 0; i < 7; i++) mat[size - 1 - i][8] = fb(i);
      for (let i = 7; i < 15; i++) mat[8][size - 15 + i] = fb(i);

      return mat;
    }

    function toDataUri(text, fg = '#0F172A', bg = '#FFFFFF', px = 260) {
      const m = makeMatrix(text);
      const n = m.length;
      const quiet = 3;
      const total = n + quiet * 2;
      let rects = `<rect width="${total}" height="${total}" fill="${bg}"/>`;
      for (let r = 0; r < n; r++) {
        for (let c = 0; c < n; c++) {
          if (m[r][c] === 1) rects += `<rect x="${c + quiet}" y="${r + quiet}" width="1" height="1" fill="${fg}"/>`;
        }
      }
      const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${total} ${total}" width="${px}" height="${px}" shape-rendering="crispEdges">${rects}</svg>`;
      return 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
    }

    return { toDataUri };
  })();

  /* ==================== 2. LENOVO PENCIL DRAWING & SIGNATURE PAD ==================== */
  function openDrawingPad(onInsert, title = 'Vẽ tay / Chữ ký viết tay (Bút Lenovo)') {
    const A = window.OfficeApp;
    A.showModal({
      title,
      wide: true,
      body: `
        <div style="display:flex;flex-wrap:wrap;align-items:center;gap:8px;">
          <span style="font-size:12px;font-weight:600;color:var(--text-secondary);">Màu bút:</span>
          ${['#0F172A', '#185ABD', '#DC2626', '#0F766E', '#7C3AED'].map((c, i) => `
            <button type="button" class="swatch" data-pen-col="${c}" style="background:${c};outline:${i === 0 ? '2px solid var(--accent)' : 'none'};outline-offset:2px;"></button>
          `).join('')}
          <span style="margin-left:8px;font-size:12px;font-weight:600;color:var(--text-secondary);">Nét:</span>
          <select id="dp-size" class="rbtn-select">
            <option value="2">Mảnh (2px)</option>
            <option value="4" selected>Vừa (4px)</option>
            <option value="7">Đậm (7px)</option>
            <option value="12">Bút lông (12px)</option>
          </select>
          <button type="button" class="btn btn-sm" id="dp-undo" style="margin-left:auto;">Hoàn tác nét</button>
          <button type="button" class="btn btn-sm btn-danger" id="dp-clear">Xóa bảng</button>
        </div>
        <div class="draw-canvas-wrap">
          <canvas id="dp-canvas" width="640" height="240" style="touch-action:none;user-select:none;-webkit-user-select:none;"></canvas>
        </div>
        <div style="font-size:11.5px;color:var(--text-muted);">Mẹo: Dùng <b>Bút Lenovo</b> hoặc chuột để ký tên / phác thảo sơ đồ (hỗ trợ lực nhấn nét mượt) rồi bấm <b>Chèn vào tài liệu</b>.</div>
      `,
      confirmText: 'Chèn vào tài liệu',
      onOpen: (box) => {
        const cv = box.querySelector('#dp-canvas');
        const ctx = cv.getContext('2d');
        let color = '#0F172A';
        let size = 4;
        let activeId = null;
        const strokes = [];
        let curStroke = null;

        const redraw = () => {
          ctx.clearRect(0, 0, cv.width, cv.height);
          strokes.forEach((st) => {
            const pts = st.pts;
            if (!pts.length) return;
            ctx.save();
            ctx.strokeStyle = st.color;
            ctx.fillStyle = st.color;
            ctx.lineCap = 'round';
            ctx.lineJoin = 'round';
            if (pts.length === 1) {
              ctx.beginPath();
              ctx.arc(pts[0].x, pts[0].y, Math.max(1, st.size * 0.5), 0, Math.PI * 2);
              ctx.fill();
              ctx.restore();
              return;
            }
            let px = pts[0].x, py = pts[0].y;
            let sp = pts[0].p || 0.5;
            for (let i = 1; i < pts.length; i++) {
              const cur = pts[i];
              const nxt = i < pts.length - 1 ? pts[i + 1] : null;
              const ex = nxt ? (cur.x + nxt.x) / 2 : cur.x;
              const ey = nxt ? (cur.y + nxt.y) / 2 : cur.y;
              sp = sp * 0.55 + (cur.p || 0.5) * 0.45;
              ctx.lineWidth = Math.max(0.8, st.size * (0.6 + sp * 0.8));
              ctx.beginPath();
              ctx.moveTo(px, py);
              ctx.quadraticCurveTo(cur.x, cur.y, ex, ey);
              ctx.stroke();
              px = ex; py = ey;
            }
            ctx.restore();
          });
        };

        const getPt = (e) => {
          const r = cv.getBoundingClientRect();
          const p = (e.pressure && e.pressure > 0) ? e.pressure : 0.5;
          return { x: (e.clientX - r.left) * (cv.width / r.width), y: (e.clientY - r.top) * (cv.height / r.height), p };
        };

        cv.addEventListener('pointerdown', (e) => {
          if (e.pointerType === 'touch') {
            // Do not draw accidental palm/finger strokes inside Bút Lenovo pad
            return;
          }
          e.preventDefault();
          try { e.currentTarget.setPointerCapture(e.pointerId); } catch (_) {}
          activeId = e.pointerId;
          const p = getPt(e);
          curStroke = { color, size, pts: [p] };
          strokes.push(curStroke);
          redraw();
        }, { passive: false });
        cv.addEventListener('pointermove', (e) => {
          if (activeId === null || e.pointerId !== activeId || !curStroke) return;
          e.preventDefault();
          const evs = (typeof e.getCoalescedEvents === 'function' && e.getCoalescedEvents().length) ? e.getCoalescedEvents() : [e];
          evs.forEach((ev) => {
            const pt = getPt(ev);
            const prev = curStroke.pts[curStroke.pts.length - 1];
            if (!prev || Math.hypot(pt.x - prev.x, pt.y - prev.y) >= 0.4) curStroke.pts.push(pt);
          });
          redraw();
        }, { passive: false });
        const end = (e) => {
          if (activeId !== null && (!e || e.pointerId === activeId)) {
            activeId = null; curStroke = null;
          }
        };
        cv.addEventListener('pointerup', end);
        cv.addEventListener('pointercancel', end);
        cv.addEventListener('lostpointercapture', end);

        box.querySelectorAll('[data-pen-col]').forEach((b) => {
          b.onclick = () => {
            color = b.dataset.penCol;
            box.querySelectorAll('[data-pen-col]').forEach((x) => { x.style.outline = 'none'; });
            b.style.outline = '2px solid var(--accent)';
          };
        });
        box.querySelector('#dp-size').onchange = (e) => { size = Number(e.target.value) || 4; };
        box.querySelector('#dp-undo').onclick = () => { strokes.pop(); redraw(); };
        box.querySelector('#dp-clear').onclick = () => { strokes.length = 0; redraw(); };
        box._getPng = () => (strokes.length ? cv.toDataURL('image/png') : '');
      },
      onConfirm: () => {
        const box = document.querySelector('.modal-backdrop');
        const png = box && box._getPng ? box._getPng() : '';
        if (png && onInsert) onInsert(png);
        else if (!png) A.toast('Bạn chưa vẽ nét nào.');
      }
    });
  }

  /* ==================== 3. QR CODE MODAL ==================== */
  function openQrModal(onInsert) {
    const A = window.OfficeApp;
    A.showModal({
      title: 'Tạo mã QR Offline (Liên kết / Wi-Fi / SĐT)',
      body: `
        <div class="form-row"><label>Nội dung mã QR</label><input id="qr-text" value="https://office-pc.local" placeholder="Nhập link web, số điện thoại hoặc văn bản..."></div>
        <div style="display:flex;align-items:center;gap:12px;">
          <label class="insp-field" style="flex:1;">Màu mã QR<input type="color" id="qr-fg" value="#0F172A"></label>
          <div id="qr-preview" style="width:128px;height:128px;border:1px solid var(--border);border-radius:8px;display:flex;align-items:center;justify-content:center;background:#FFF;padding:6px;"></div>
        </div>
      `,
      confirmText: 'Chèn mã QR',
      onOpen: (box) => {
        const inp = box.querySelector('#qr-text');
        const col = box.querySelector('#qr-fg');
        const prev = box.querySelector('#qr-preview');
        const refresh = () => {
          const uri = QR.toDataUri(inp.value || 'Gehihi Office PC', col.value || '#0F172A', '#FFFFFF', 260);
          prev.innerHTML = `<img src="${uri}" style="width:112px;height:112px;">`;
          box._qrUri = uri;
        };
        inp.oninput = refresh;
        col.onchange = refresh;
        refresh();
      },
      onConfirm: () => {
        const box = document.querySelector('.modal-backdrop');
        if (box && box._qrUri && onInsert) onInsert(box._qrUri);
      }
    });
  }

  /* ==================== 4. SHARED SVG CHART RENDERER ==================== */
  function renderChartSvg(chart, w = 520, h = 320) {
    const esc = window.OfficeStorage.escHtml;
    const labels = (chart && chart.labels) || ['A', 'B', 'C'];
    const values = ((chart && chart.values) || [10, 20, 30]).map((v) => Number(v) || 0);
    const colors = (chart && chart.colors) || ['#185ABD', '#C43E1C', '#0F766E', '#F59E0B', '#6D28D9'];
    const kind = (chart && chart.kind) || 'bar';
    const title = (chart && chart.title) || '';
    const maxVal = Math.max(1, ...values);

    const padTop = title ? 42 : 20;
    const padBot = 38;
    const padL = kind === 'hbar' ? 92 : 44;
    const padR = 20;
    const plotW = Math.max(80, w - padL - padR);
    const plotH = Math.max(60, h - padTop - padBot);

    let inner = title ? `<text x="${w / 2}" y="26" text-anchor="middle" font-size="16" font-weight="700" fill="#1E293B" font-family="Segoe UI, Arial">${esc(title)}</text>` : '';

    if (kind === 'pie') {
      const total = Math.max(0.001, values.reduce((a, b) => a + Math.max(0, b), 0));
      const r = Math.min(plotW * 0.48, plotH * 0.48, 120);
      const cx = Math.min(w * 0.35, padL + r + 10);
      const cy = padTop + plotH / 2;
      let angle = -Math.PI / 2;
      values.forEach((v, i) => {
        const val = Math.max(0, v);
        const slice = (val / total) * Math.PI * 2;
        const x1 = cx + r * Math.cos(angle);
        const y1 = cy + r * Math.sin(angle);
        angle += slice;
        const x2 = cx + r * Math.cos(angle);
        const y2 = cy + r * Math.sin(angle);
        const large = slice > Math.PI ? 1 : 0;
        const col = colors[i % colors.length];
        inner += `<path d="M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${large} 1 ${x2} ${y2} Z" fill="${col}" stroke="#FFFFFF" stroke-width="2"/>`;
        const ly = padTop + 26 + i * 24;
        const pct = Math.round((val / total) * 100);
        inner += `<rect x="${cx + r + 22}" y="${ly - 11}" width="13" height="13" rx="3" fill="${col}"/>`;
        inner += `<text x="${cx + r + 42}" y="${ly}" font-size="12.5" fill="#334155" font-family="Segoe UI, Arial">${esc(labels[i] || '')}: ${val} (${pct}%)</text>`;
      });
    } else if (kind === 'hbar') {
      const rowH = plotH / Math.max(1, labels.length);
      const barH = Math.min(34, rowH * 0.62);
      labels.forEach((lbl, i) => {
        const val = Math.max(0, values[i] || 0);
        const bw = (val / maxVal) * plotW;
        const y = padTop + i * rowH + (rowH - barH) / 2;
        const col = colors[i % colors.length];
        inner += `<text x="${padL - 8}" y="${y + barH / 2 + 4}" text-anchor="end" font-size="12" fill="#334155" font-family="Segoe UI, Arial">${esc(lbl)}</text>`;
        inner += `<rect x="${padL}" y="${y}" width="${bw}" height="${barH}" rx="4" fill="${col}"/>`;
        inner += `<text x="${padL + bw + 6}" y="${y + barH / 2 + 4}" font-size="12" font-weight="600" fill="#1E293B" font-family="Segoe UI, Arial">${val}</text>`;
      });
      inner += `<line x1="${padL}" y1="${padTop}" x2="${padL}" y2="${padTop + plotH}" stroke="#94A3B8" stroke-width="1.5"/>`;
    } else if (kind === 'line') {
      for (let g = 0; g <= 4; g++) {
        const gy = padTop + plotH - (plotH * g) / 4;
        const gv = Math.round((maxVal * g) / 4);
        inner += `<line x1="${padL}" y1="${gy}" x2="${padL + plotW}" y2="${gy}" stroke="#E2E8F0" stroke-width="1"/>`;
        inner += `<text x="${padL - 7}" y="${gy + 4}" text-anchor="end" font-size="10.5" fill="#64748B">${gv}</text>`;
      }
      const step = labels.length > 1 ? plotW / (labels.length - 1) : plotW;
      const pts = labels.map((_, i) => ({
        x: padL + i * step,
        y: padTop + plotH - ((Math.max(0, values[i] || 0)) / maxVal) * plotH
      }));
      const col = colors[0] || '#185ABD';
      const pathD = pts.map((p, i) => `${i === 0 ? 'M' : 'L'} ${p.x} ${p.y}`).join(' ');
      inner += `<path d="${pathD} L ${pts[pts.length - 1].x} ${padTop + plotH} L ${pts[0].x} ${padTop + plotH} Z" fill="${col}" opacity="0.12"/>`;
      inner += `<path d="${pathD}" fill="none" stroke="${col}" stroke-width="3.5" stroke-linejoin="round" stroke-linecap="round"/>`;
      pts.forEach((p, i) => {
        inner += `<circle cx="${p.x}" cy="${p.y}" r="5.5" fill="#FFFFFF" stroke="${col}" stroke-width="3"/>`;
        inner += `<text x="${p.x}" y="${p.y - 10}" text-anchor="middle" font-size="11.5" font-weight="700" fill="#1E293B">${values[i] || 0}</text>`;
        inner += `<text x="${p.x}" y="${padTop + plotH + 20}" text-anchor="middle" font-size="11.5" fill="#475569">${esc(labels[i])}</text>`;
      });
    } else {
      for (let g = 0; g <= 4; g++) {
        const gy = padTop + plotH - (plotH * g) / 4;
        const gv = Math.round((maxVal * g) / 4);
        inner += `<line x1="${padL}" y1="${gy}" x2="${padL + plotW}" y2="${gy}" stroke="#E2E8F0" stroke-width="1"/>`;
        inner += `<text x="${padL - 7}" y="${gy + 4}" text-anchor="end" font-size="10.5" fill="#64748B">${gv}</text>`;
      }
      const slot = plotW / Math.max(1, labels.length);
      const bw = Math.min(62, slot * 0.58);
      labels.forEach((lbl, i) => {
        const val = Math.max(0, values[i] || 0);
        const bh = (val / maxVal) * plotH;
        const x = padL + i * slot + (slot - bw) / 2;
        const y = padTop + plotH - bh;
        const col = colors[i % colors.length];
        inner += `<rect x="${x}" y="${y}" width="${bw}" height="${bh}" rx="4" fill="${col}"/>`;
        inner += `<text x="${x + bw / 2}" y="${y - 6}" text-anchor="middle" font-size="12" font-weight="700" fill="#1E293B">${val}</text>`;
        inner += `<text x="${x + bw / 2}" y="${padTop + plotH + 20}" text-anchor="middle" font-size="12" fill="#475569">${esc(lbl)}</text>`;
      });
      inner += `<line x1="${padL}" y1="${padTop + plotH}" x2="${padL + plotW}" y2="${padTop + plotH}" stroke="#94A3B8" stroke-width="1.5"/>`;
    }

    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" style="max-width:100%;height:auto;background:#FFFFFF;border-radius:8px;border:1px solid #E2E8F0;">${inner}</svg>`;
  }

  function chartToDataUri(chart, w = 520, h = 320) {
    return 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(renderChartSvg(chart, w, h));
  }

  /* ==================== 5. READ ALOUD (NATIVE TTS + WEB SPEECH) ==================== */
  function speak(text, rate = 1.0) {
    const clean = String(text || '').trim();
    if (!clean) return;
    if (window.NativeOffice && typeof window.NativeOffice.speakText === 'function') {
      window.NativeOffice.speakText(clean, Number(rate) || 1.0);
      return;
    }
    if (window.speechSynthesis) {
      window.speechSynthesis.cancel();
      const u = new SpeechSynthesisUtterance(clean);
      u.lang = 'vi-VN';
      u.rate = Number(rate) || 1.0;
      window.speechSynthesis.speak(u);
    }
  }

  function stopSpeak() {
    if (window.NativeOffice && typeof window.NativeOffice.stopSpeaking === 'function') {
      window.NativeOffice.stopSpeaking();
    }
    if (window.speechSynthesis) window.speechSynthesis.cancel();
  }

  window.OfficeTools = {
    QR,
    openDrawingPad,
    openQrModal,
    renderChartSvg,
    chartToDataUri,
    speak,
    stopSpeak
  };
})();
