/* ============================================================================
   Office PC v4.0 — Stylus & Touch Ink Annotation Layer (inkLayer.js)
   - Hardware pointer discrimination:
     * pointerType === 'pen' -> Draws / Highlights / Erases with pressure support
     * pointerType === 'touch' -> Scrolls & 2-finger pinch-zooms naturally (palm rejection!)
     * pointerType === 'mouse' -> Normal text/slide editing unless "Vẽ bằng chuột" is enabled
   - Vector stroke persistence + show/hide toggle + crisp SVG composite for PDF Export
   ============================================================================ */
(function () {
  const INK_COLORS = ['#DC2626', '#185ABD', '#0F172A', '#0F766E', '#7C3AED', '#F59E0B'];

  const toolConfig = {
    enabled: false,       // Whether Ink Annotation bar & pen capture are active
    tool: 'pen',          // 'pen' | 'highlighter' | 'eraser'
    color: '#DC2626',
    width: 3.5,
    allowMouse: false,    // Optional mouse-draw toggle for desktop mouse / testing
    exportPdf: true       // Include ink annotations when printing / exporting PDF
  };

  function distToSegment(px, py, x1, y1, x2, y2) {
    const dx = x2 - x1, dy = y2 - y1;
    const lenSq = dx * dx + dy * dy;
    if (lenSq === 0) return Math.hypot(px - x1, py - y1);
    let t = ((px - x1) * dx + (py - y1) * dy) / lenSq;
    t = Math.max(0, Math.min(1, t));
    return Math.hypot(px - (x1 + t * dx), py - (y1 + t * dy));
  }

  function strokeHitsPoint(stroke, x, y, radius = 14) {
    const pts = stroke.points || [];
    if (!pts.length) return false;
    if (pts.length === 1) return Math.hypot(x - pts[0][0], y - pts[0][1]) <= radius;
    for (let i = 1; i < pts.length; i++) {
      if (distToSegment(x, y, pts[i - 1][0], pts[i - 1][1], pts[i][0], pts[i][1]) <= radius + (stroke.width || 3) * 0.5) {
        return true;
      }
    }
    return false;
  }

  function drawStrokesOnCanvas(canvas, strokes, visible = true) {
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    if (!visible || !Array.isArray(strokes) || !strokes.length) return;

    strokes.forEach((st) => {
      const pts = st.points || [];
      if (!pts.length) return;
      ctx.save();
      ctx.lineCap = 'round';
      ctx.lineJoin = 'round';
      ctx.strokeStyle = st.color || '#DC2626';
      const isHi = st.tool === 'highlighter';
      ctx.globalAlpha = isHi ? 0.34 : 0.96;
      const baseW = isHi ? Math.max(14, (st.width || 4) * 3.6) : (st.width || 3.5);

      if (pts.length === 1) {
        ctx.fillStyle = st.color || '#DC2626';
        ctx.beginPath();
        ctx.arc(pts[0][0], pts[0][1], baseW / 2, 0, Math.PI * 2);
        ctx.fill();
        ctx.restore();
        return;
      }

      ctx.lineWidth = baseW;
      ctx.beginPath();
      ctx.moveTo(pts[0][0], pts[0][1]);
      for (let i = 1; i < pts.length - 1; i++) {
        const mx = (pts[i][0] + pts[i + 1][0]) / 2;
        const my = (pts[i][1] + pts[i + 1][1]) / 2;
        ctx.quadraticCurveTo(pts[i][0], pts[i][1], mx, my);
      }
      const last = pts[pts.length - 1];
      ctx.lineTo(last[0], last[1]);
      ctx.stroke();
      ctx.restore();
    });
  }

  function strokesToSvgOverlay(strokes, logicalW, logicalH) {
    if (!toolConfig.exportPdf || !Array.isArray(strokes) || !strokes.length) return '';
    const paths = strokes.map((st) => {
      const pts = st.points || [];
      if (!pts.length) return '';
      const isHi = st.tool === 'highlighter';
      const op = isHi ? 0.34 : 0.95;
      const sw = isHi ? Math.max(14, (st.width || 4) * 3.6) : (st.width || 3.5);
      if (pts.length === 1) {
        return `<circle cx="${pts[0][0].toFixed(1)}" cy="${pts[0][1].toFixed(1)}" r="${(sw / 2).toFixed(1)}" fill="${st.color || '#DC2626'}" fill-opacity="${op}"/>`;
      }
      const d = pts.map((p, idx) => `${idx === 0 ? 'M' : 'L'}${p[0].toFixed(1)} ${p[1].toFixed(1)}`).join(' ');
      return `<path d="${d}" fill="none" stroke="${st.color || '#DC2626'}" stroke-width="${sw.toFixed(1)}" stroke-opacity="${op}" stroke-linecap="round" stroke-linejoin="round"/>`;
    }).join('');
    return `<svg class="ink-print-svg" viewBox="0 0 ${logicalW} ${logicalH}" width="${logicalW}" height="${logicalH}" style="position:absolute;left:0;top:0;width:100%;height:100%;pointer-events:none;z-index:20;">${paths}</svg>`;
  }

  /**
   * Attaches Stylus-vs-Touch Ink Annotation Layer to a logical paper/slide surface.
   * - `hostEl`: positioned element representing the paper or slide
   * - `scrollerEl`: scrollable ancestor (supports 2-finger touch pinch-zoom!)
   * - `logicalW`, `logicalH`: coordinate space of the surface
   * - `getStrokes()` / `setStrokes(next)` / `isVisible()` / `onZoomDelta(newZoom)`
   */
  function attachSurface({ hostEl, scrollerEl, logicalW, logicalH, getStrokes, setStrokes, isVisible, getZoom, onSetZoom }) {
    if (!hostEl) return null;
    let canvas = hostEl.querySelector(':scope > canvas.ink-annotation-canvas');
    if (!canvas) {
      canvas = document.createElement('canvas');
      canvas.className = 'ink-annotation-canvas';
      hostEl.appendChild(canvas);
    }
    canvas.width = logicalW;
    canvas.height = logicalH;
    drawStrokesOnCanvas(canvas, getStrokes(), isVisible());

    const toLogical = (clientX, clientY) => {
      const r = hostEl.getBoundingClientRect();
      const sx = r.width > 0 ? logicalW / r.width : 1;
      const sy = r.height > 0 ? logicalH / r.height : 1;
      return [
        Math.max(0, Math.min(logicalW, (clientX - r.left) * sx)),
        Math.max(0, Math.min(logicalH, (clientY - r.top) * sy))
      ];
    };

    let activePointerId = null;
    let currentStroke = null;
    let erasedDuringDrag = false;

    const shouldCaptureAsInk = (e) => {
      if (!isVisible()) return false;
      // Hardware pen ALWAYS writes when Ink Layer is enabled (even without clicking mouse mode!)
      if (e.pointerType === 'pen' && toolConfig.enabled) return true;
      if (e.pointerType === 'mouse' && toolConfig.enabled && toolConfig.allowMouse) return true;
      // Touch ('touch') NEVER writes ink -> passes straight through for scroll & pinch-zoom!
      return false;
    };

    const onPointerDownCapture = (e) => {
      if (!shouldCaptureAsInk(e)) return;
      e.preventDefault();
      e.stopPropagation();
      activePointerId = e.pointerId;
      const [lx, ly] = toLogical(e.clientX, e.clientY);

      if (toolConfig.tool === 'eraser') {
        erasedDuringDrag = false;
        const list = getStrokes();
        const filtered = list.filter((s) => !strokeHitsPoint(s, lx, ly));
        if (filtered.length !== list.length) {
          erasedDuringDrag = true;
          setStrokes(filtered);
          drawStrokesOnCanvas(canvas, filtered, isVisible());
        }
        return;
      }

      const pressure = e.pressure && e.pressure > 0 ? e.pressure : 0.5;
      currentStroke = {
        tool: toolConfig.tool,
        color: toolConfig.color,
        width: toolConfig.width * (0.8 + pressure * 0.4),
        points: [[Math.round(lx * 10) / 10, Math.round(ly * 10) / 10]]
      };
      const next = getStrokes().concat([currentStroke]);
      drawStrokesOnCanvas(canvas, next, isVisible());
    };

    const onPointerMove = (e) => {
      if (activePointerId === null || e.pointerId !== activePointerId) return;
      e.preventDefault();
      const [lx, ly] = toLogical(e.clientX, e.clientY);

      if (toolConfig.tool === 'eraser') {
        const list = getStrokes();
        const filtered = list.filter((s) => !strokeHitsPoint(s, lx, ly));
        if (filtered.length !== list.length) {
          erasedDuringDrag = true;
          setStrokes(filtered);
          drawStrokesOnCanvas(canvas, filtered, isVisible());
        }
        return;
      }

      if (currentStroke) {
        const pts = currentStroke.points;
        const prev = pts[pts.length - 1];
        if (!prev || Math.hypot(lx - prev[0], ly - prev[1]) >= 1.5) {
          pts.push([Math.round(lx * 10) / 10, Math.round(ly * 10) / 10]);
          drawStrokesOnCanvas(canvas, getStrokes().concat([currentStroke]), isVisible());
        }
      }
    };

    const finishPointer = (e) => {
      if (activePointerId === null || (e && e.pointerId !== activePointerId)) return;
      activePointerId = null;
      if (currentStroke) {
        const next = getStrokes().concat([currentStroke]);
        currentStroke = null;
        setStrokes(next);
        drawStrokesOnCanvas(canvas, next, isVisible());
      } else if (erasedDuringDrag) {
        erasedDuringDrag = false;
      }
    };

    hostEl.addEventListener('pointerdown', onPointerDownCapture, { capture: true });
    window.addEventListener('pointermove', onPointerMove, { passive: false });
    window.addEventListener('pointerup', finishPointer);
    window.addEventListener('pointercancel', finishPointer);

    // 2-finger Touch Pinch-to-Zoom on scrollerEl (strictly pointerType === 'touch')
    if (scrollerEl && typeof getZoom === 'function' && typeof onSetZoom === 'function' && !scrollerEl._pinchBound) {
      scrollerEl._pinchBound = true;
      const touches = new Map();
      let startDist = 0;
      let startZoom = 100;

      scrollerEl.addEventListener('pointerdown', (e) => {
        if (e.pointerType !== 'touch') return;
        touches.set(e.pointerId, { x: e.clientX, y: e.clientY });
        if (touches.size === 2) {
          const pts = Array.from(touches.values());
          startDist = Math.hypot(pts[0].x - pts[1].x, pts[0].y - pts[1].y);
          startZoom = getZoom();
        }
      });
      scrollerEl.addEventListener('pointermove', (e) => {
        if (e.pointerType !== 'touch' || !touches.has(e.pointerId)) return;
        touches.set(e.pointerId, { x: e.clientX, y: e.clientY });
        if (touches.size === 2 && startDist > 25) {
          const pts = Array.from(touches.values());
          const curDist = Math.hypot(pts[0].x - pts[1].x, pts[0].y - pts[1].y);
          const nextZ = Math.round((startZoom * (curDist / startDist)) / 5) * 5;
          onSetZoom(Math.max(50, Math.min(200, nextZ)));
        }
      });
      const rmTouch = (e) => { touches.delete(e.pointerId); if (touches.size < 2) startDist = 0; };
      scrollerEl.addEventListener('pointerup', rmTouch);
      scrollerEl.addEventListener('pointercancel', rmTouch);
    }

    return {
      redraw: () => drawStrokesOnCanvas(canvas, getStrokes(), isVisible()),
      destroy: () => {
        hostEl.removeEventListener('pointerdown', onPointerDownCapture, { capture: true });
        window.removeEventListener('pointermove', onPointerMove);
        window.removeEventListener('pointerup', finishPointer);
        window.removeEventListener('pointercancel', finishPointer);
      }
    };
  }

  function renderInkToolbarHtml({ visible, strokeCount, onPrefix }) {
    if (!toolConfig.enabled) return '';
    return `
      <div class="ink-floating-bar" data-ink-bar="${onPrefix}">
        <span class="ink-badge">${window.icon('stylus', 14)} Bút cảm ứng (Pen)</span>
        <button type="button" class="rbtn-sm ${toolConfig.tool === 'pen' ? 'active' : ''}" data-ink-tool="pen">Bút mực</button>
        <button type="button" class="rbtn-sm ${toolConfig.tool === 'highlighter' ? 'active' : ''}" data-ink-tool="highlighter">Dạ quang</button>
        <button type="button" class="rbtn-sm ${toolConfig.tool === 'eraser' ? 'active' : ''}" data-ink-tool="eraser">Tẩy</button>
        <span class="ink-sep"></span>
        ${INK_COLORS.map((c) => `
          <button type="button" class="ink-dot-btn ${toolConfig.color === c ? 'selected' : ''}" data-ink-col="${c}" style="background:${c};"></button>
        `).join('')}
        <select class="rbtn-select" data-ink-width style="height:25px;font-size:11.5px;">
          ${[2, 3.5, 6, 10].map((w) => `<option value="${w}" ${toolConfig.width === w ? 'selected' : ''}>${w}px</option>`).join('')}
        </select>
        <span class="ink-sep"></span>
        <label style="display:inline-flex;align-items:center;gap:4px;font-size:11.5px;cursor:pointer;" title="Bật khi bạn muốn dùng chuột thay cho bút S-Pen">
          <input type="checkbox" data-ink-mouse ${toolConfig.allowMouse ? 'checked' : ''}> Chuột
        </label>
        <label style="display:inline-flex;align-items:center;gap:4px;font-size:11.5px;cursor:pointer;" title="Hiện hoặc ẩn lớp chú thích viết tay">
          <input type="checkbox" data-ink-vis ${visible ? 'checked' : ''}> Hiện lớp (${strokeCount})
        </label>
        <label style="display:inline-flex;align-items:center;gap:4px;font-size:11.5px;cursor:pointer;" title="Gộp nét viết tay khi xuất ra PDF">
          <input type="checkbox" data-ink-pdf ${toolConfig.exportPdf ? 'checked' : ''}> Xuất kèm PDF
        </label>
        <button type="button" class="rbtn-sm" data-ink-undo ${strokeCount ? '' : 'disabled'}>Hoàn tác</button>
        <button type="button" class="rbtn-sm" data-ink-clear ${strokeCount ? '' : 'disabled'} style="color:var(--danger);">Xóa mực</button>
        <button type="button" class="icon-act" style="width:24px;height:24px;" data-ink-close title="Đóng thanh bút">${window.icon('close', 13)}</button>
      </div>
    `;
  }

  function bindInkToolbar(rootEl, { getStrokes, setStrokes, isVisible, setVisible, onRefresh }) {
    const bar = rootEl.querySelector('.ink-floating-bar');
    if (!bar) return;
    bar.querySelectorAll('[data-ink-tool]').forEach((b) => {
      b.onclick = () => { toolConfig.tool = b.dataset.inkTool; onRefresh(); };
    });
    bar.querySelectorAll('[data-ink-col]').forEach((b) => {
      b.onclick = () => { toolConfig.color = b.dataset.inkCol; if (toolConfig.tool === 'eraser') toolConfig.tool = 'pen'; onRefresh(); };
    });
    const wSel = bar.querySelector('[data-ink-width]');
    if (wSel) wSel.onchange = () => { toolConfig.width = Number(wSel.value) || 3.5; };
    const mChk = bar.querySelector('[data-ink-mouse]');
    if (mChk) mChk.onchange = () => { toolConfig.allowMouse = mChk.checked; };
    const vChk = bar.querySelector('[data-ink-vis]');
    if (vChk) vChk.onchange = () => { setVisible(vChk.checked); onRefresh(); };
    const pChk = bar.querySelector('[data-ink-pdf]');
    if (pChk) pChk.onchange = () => { toolConfig.exportPdf = pChk.checked; };
    const uBtn = bar.querySelector('[data-ink-undo]');
    if (uBtn) uBtn.onclick = () => { const s = getStrokes().slice(0, -1); setStrokes(s); onRefresh(); };
    const cBtn = bar.querySelector('[data-ink-clear]');
    if (cBtn) cBtn.onclick = () => { setStrokes([]); onRefresh(); };
    const xBtn = bar.querySelector('[data-ink-close]');
    if (xBtn) xBtn.onclick = () => { toolConfig.enabled = false; onRefresh(); };
  }

  window.OfficeInk = {
    toolConfig,
    attachSurface,
    drawStrokesOnCanvas,
    strokesToSvgOverlay,
    renderInkToolbarHtml,
    bindInkToolbar
  };
})();
