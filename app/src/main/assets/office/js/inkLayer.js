/* ============================================================================
   Gehihi Office PC v5.0 — Stylus & Touch Ink Annotation Layer (inkLayer.js)
   - Engineered for Lenovo Pencil (USI / Wacom AES) continuous stroke capture:
     * Direct <canvas> pointer listeners with touch-action: none & setPointerCapture
     * High-frequency coalesced samples (getCoalescedEvents) + sub-pixel precision
     * Pressure-sensitive quadratic Bezier interpolation (zero broken strokes!)
   - Strict hardware discrimination:
     * pointerType === 'pen' -> Draws / Highlights / Erases continuously
     * pointerType === 'touch' -> NEVER draws; 1-finger scrolls, 2-finger pinch-zooms
     * pointerType === 'mouse' -> Normal editing unless "Chuột" draw mode is toggled
   - Vector stroke persistence + show/hide toggle + smooth Bezier SVG PDF export
   ============================================================================ */
(function () {
  const INK_COLORS = ['#DC2626', '#185ABD', '#0F172A', '#0F766E', '#7C3AED', '#F59E0B'];

  const toolConfig = {
    enabled: false,       // Whether Ink Annotation bar & Lenovo Pencil capture are active
    tool: 'pen',          // 'pen' | 'highlighter' | 'eraser'
    color: '#DC2626',
    width: 3.5,
    allowMouse: false,    // Optional mouse-draw toggle for desktop mouse / testing
    exportPdf: true       // Include ink annotations when printing / exporting PDF
  };

  const activeSurfaces = new Set();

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

  function pointPressure(pt, fallback = 0.5) {
    if (pt && pt.length >= 3 && typeof pt[2] === 'number' && pt[2] > 0) {
      return Math.max(0.05, Math.min(1.0, pt[2]));
    }
    return fallback;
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
      const color = st.color || '#DC2626';
      ctx.strokeStyle = color;
      ctx.fillStyle = color;
      const isHi = st.tool === 'highlighter';
      ctx.globalAlpha = isHi ? 0.34 : 0.96;
      const baseW = isHi ? Math.max(14, (st.width || 4) * 3.6) : (st.width || 3.5);

      if (pts.length === 1) {
        const p = pointPressure(pts[0], 0.5);
        const r = (isHi ? baseW : baseW * (0.65 + p * 0.7)) / 2;
        ctx.beginPath();
        ctx.arc(pts[0][0], pts[0][1], Math.max(0.8, r), 0, Math.PI * 2);
        ctx.fill();
        ctx.restore();
        return;
      }

      if (isHi || pts.length === 2) {
        // Single continuous quadratic Bezier stroke so highlighter never double-blends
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
        return;
      }

      // Pressure-sensitive smooth quadratic Bezier pen rendering
      let prevX = pts[0][0];
      let prevY = pts[0][1];
      let smoothP = pointPressure(pts[0], 0.5);
      for (let i = 1; i < pts.length; i++) {
        const cur = pts[i];
        const next = i < pts.length - 1 ? pts[i + 1] : null;
        const endX = next ? (cur[0] + next[0]) / 2 : cur[0];
        const endY = next ? (cur[1] + next[1]) / 2 : cur[1];
        const targetP = pointPressure(cur, smoothP);
        smoothP = smoothP * 0.55 + targetP * 0.45;
        ctx.lineWidth = Math.max(0.9, baseW * (0.62 + smoothP * 0.78));
        ctx.beginPath();
        ctx.moveTo(prevX, prevY);
        ctx.quadraticCurveTo(cur[0], cur[1], endX, endY);
        ctx.stroke();
        prevX = endX;
        prevY = endY;
      }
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
      let d = `M${pts[0][0].toFixed(1)} ${pts[0][1].toFixed(1)}`;
      for (let i = 1; i < pts.length - 1; i++) {
        const mx = (pts[i][0] + pts[i + 1][0]) / 2;
        const my = (pts[i][1] + pts[i + 1][1]) / 2;
        d += ` Q${pts[i][0].toFixed(1)} ${pts[i][1].toFixed(1)} ${mx.toFixed(1)} ${my.toFixed(1)}`;
      }
      const last = pts[pts.length - 1];
      d += ` L${last[0].toFixed(1)} ${last[1].toFixed(1)}`;
      return `<path d="${d}" fill="none" stroke="${st.color || '#DC2626'}" stroke-width="${sw.toFixed(1)}" stroke-opacity="${op}" stroke-linecap="round" stroke-linejoin="round"/>`;
    }).join('');
    return `<svg class="ink-print-svg" viewBox="0 0 ${logicalW} ${logicalH}" width="${logicalW}" height="${logicalH}" style="position:absolute;left:0;top:0;width:100%;height:100%;pointer-events:none;z-index:20;">${paths}</svg>`;
  }

  function refreshAllInteractivity() {
    activeSurfaces.forEach((fn) => {
      try { fn(); } catch (_) {}
    });
  }

  /**
   * Attaches Lenovo Pencil vs Touch Ink Annotation Layer to a logical paper/slide/PDF surface.
   * Listeners attach directly to <canvas> with touch-action: none and setPointerCapture.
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
    // Enforce anti-cancellation CSS inline as well as via stylesheet
    canvas.style.touchAction = 'none';
    canvas.style.userSelect = 'none';
    canvas.style.webkitUserSelect = 'none';
    drawStrokesOnCanvas(canvas, getStrokes(), isVisible());

    const syncInteractivity = () => {
      const active = !!(toolConfig.enabled && isVisible());
      canvas.classList.toggle('ink-active', active);
    };
    syncInteractivity();
    activeSurfaces.add(syncInteractivity);

    const toLogical = (clientX, clientY) => {
      const r = canvas.getBoundingClientRect();
      const sx = r.width > 0 ? logicalW / r.width : 1;
      const sy = r.height > 0 ? logicalH / r.height : 1;
      return [
        Math.max(0, Math.min(logicalW, (clientX - r.left) * sx)),
        Math.max(0, Math.min(logicalH, (clientY - r.top) * sy))
      ];
    };

    const round2 = (n) => Math.round(n * 100) / 100;
    const round3 = (n) => Math.round(n * 1000) / 1000;

    let activePenId = null;
    let currentStroke = null;
    let erasedDuringDrag = false;
    let baseStrokesCache = null;

    // Touch pan & 2-finger pinch-zoom tracker when canvas is active
    const touchPoints = new Map();
    let lastPan = null;
    let pinchStartDist = 0;
    let pinchStartZoom = 100;

    const shouldCaptureAsInk = (e) => {
      if (!isVisible() || !toolConfig.enabled) return false;
      if (e.pointerType === 'pen') return true;
      if (e.pointerType === 'mouse' && toolConfig.allowMouse) return true;
      return false;
    };

    const appendCoalescedPoints = (e) => {
      const list = (typeof e.getCoalescedEvents === 'function' && e.getCoalescedEvents().length)
        ? e.getCoalescedEvents()
        : [e];
      let added = false;
      for (let i = 0; i < list.length; i++) {
        const ev = list[i];
        const [lx, ly] = toLogical(ev.clientX, ev.clientY);
        const p = (ev.pressure && ev.pressure > 0) ? ev.pressure : 0.5;
        const pts = currentStroke.points;
        const prev = pts[pts.length - 1];
        if (!prev || Math.hypot(lx - prev[0], ly - prev[1]) >= 0.35) {
          pts.push([round2(lx), round2(ly), round3(p)]);
          added = true;
        }
      }
      return added;
    };

    const onCanvasPointerDown = (e) => {
      if (shouldCaptureAsInk(e)) {
        e.preventDefault();
        e.stopPropagation();
        try { e.currentTarget.setPointerCapture(e.pointerId); } catch (_) {}
        activePenId = e.pointerId;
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

        const pressure = (e.pressure && e.pressure > 0) ? e.pressure : 0.5;
        baseStrokesCache = getStrokes().slice();
        currentStroke = {
          tool: toolConfig.tool,
          color: toolConfig.color,
          width: toolConfig.width,
          points: [[round2(lx), round2(ly), round3(pressure)]]
        };
        drawStrokesOnCanvas(canvas, baseStrokesCache.concat([currentStroke]), isVisible());
        return;
      }

      // Touch ('touch') NEVER draws ink -> handle 1-finger smooth scroll & 2-finger pinch-zoom!
      if (e.pointerType === 'touch') {
        e.preventDefault();
        try { e.currentTarget.setPointerCapture(e.pointerId); } catch (_) {}
        touchPoints.set(e.pointerId, { x: e.clientX, y: e.clientY });
        if (touchPoints.size === 1) {
          lastPan = { x: e.clientX, y: e.clientY };
          pinchStartDist = 0;
        } else if (touchPoints.size === 2 && typeof getZoom === 'function' && typeof onSetZoom === 'function') {
          const pts = Array.from(touchPoints.values());
          pinchStartDist = Math.hypot(pts[0].x - pts[1].x, pts[0].y - pts[1].y);
          pinchStartZoom = getZoom();
          lastPan = null;
        }
      }
    };

    const onCanvasPointerMove = (e) => {
      if (activePenId !== null && e.pointerId === activePenId) {
        e.preventDefault();
        if (toolConfig.tool === 'eraser') {
          const evs = (typeof e.getCoalescedEvents === 'function' && e.getCoalescedEvents().length) ? e.getCoalescedEvents() : [e];
          let changed = false;
          let list = getStrokes();
          for (let i = 0; i < evs.length; i++) {
            const [lx, ly] = toLogical(evs[i].clientX, evs[i].clientY);
            const filtered = list.filter((s) => !strokeHitsPoint(s, lx, ly));
            if (filtered.length !== list.length) {
              list = filtered;
              changed = true;
            }
          }
          if (changed) {
            erasedDuringDrag = true;
            setStrokes(list);
            drawStrokesOnCanvas(canvas, list, isVisible());
          }
          return;
        }

        if (currentStroke && appendCoalescedPoints(e)) {
          drawStrokesOnCanvas(canvas, (baseStrokesCache || getStrokes()).concat([currentStroke]), isVisible());
        }
        return;
      }

      if (e.pointerType === 'touch' && touchPoints.has(e.pointerId)) {
        e.preventDefault();
        touchPoints.set(e.pointerId, { x: e.clientX, y: e.clientY });
        if (touchPoints.size === 1 && lastPan && scrollerEl) {
          const dx = e.clientX - lastPan.x;
          const dy = e.clientY - lastPan.y;
          scrollerEl.scrollLeft -= dx;
          scrollerEl.scrollTop -= dy;
          lastPan = { x: e.clientX, y: e.clientY };
        } else if (touchPoints.size === 2 && pinchStartDist > 24 && typeof onSetZoom === 'function') {
          const pts = Array.from(touchPoints.values());
          const curDist = Math.hypot(pts[0].x - pts[1].x, pts[0].y - pts[1].y);
          const nextZ = Math.round((pinchStartZoom * (curDist / pinchStartDist)) / 5) * 5;
          onSetZoom(Math.max(50, Math.min(200, nextZ)));
        }
      }
    };

    const finishPointer = (e) => {
      if (e && touchPoints.has(e.pointerId)) {
        touchPoints.delete(e.pointerId);
        if (touchPoints.size === 1) {
          const remaining = Array.from(touchPoints.values())[0];
          lastPan = { x: remaining.x, y: remaining.y };
          pinchStartDist = 0;
        } else if (touchPoints.size === 0) {
          lastPan = null;
          pinchStartDist = 0;
        }
        try { if (e.currentTarget && e.currentTarget.releasePointerCapture) e.currentTarget.releasePointerCapture(e.pointerId); } catch (_) {}
      }

      if (activePenId === null || (e && e.pointerId !== activePenId)) return;
      try { if (e && e.currentTarget && e.currentTarget.releasePointerCapture) e.currentTarget.releasePointerCapture(e.pointerId); } catch (_) {}
      activePenId = null;

      if (currentStroke) {
        const next = (baseStrokesCache || getStrokes()).concat([currentStroke]);
        currentStroke = null;
        baseStrokesCache = null;
        setStrokes(next);
        drawStrokesOnCanvas(canvas, next, isVisible());
      } else if (erasedDuringDrag) {
        erasedDuringDrag = false;
      }
    };

    canvas.addEventListener('pointerdown', onCanvasPointerDown, { passive: false });
    canvas.addEventListener('pointermove', onCanvasPointerMove, { passive: false });
    canvas.addEventListener('pointerup', finishPointer);
    canvas.addEventListener('pointercancel', finishPointer);
    canvas.addEventListener('lostpointercapture', finishPointer);

    // Scroller fallback 2-finger pinch-zoom when Ink mode is OFF
    if (scrollerEl && typeof getZoom === 'function' && typeof onSetZoom === 'function' && !scrollerEl._pinchBound) {
      scrollerEl._pinchBound = true;
      const touches = new Map();
      let startDist = 0;
      let startZoom = 100;

      scrollerEl.addEventListener('pointerdown', (e) => {
        if (e.pointerType !== 'touch' || toolConfig.enabled) return;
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
      redraw: () => {
        syncInteractivity();
        drawStrokesOnCanvas(canvas, getStrokes(), isVisible());
      },
      destroy: () => {
        activeSurfaces.delete(syncInteractivity);
        canvas.removeEventListener('pointerdown', onCanvasPointerDown);
        canvas.removeEventListener('pointermove', onCanvasPointerMove);
        canvas.removeEventListener('pointerup', finishPointer);
        canvas.removeEventListener('pointercancel', finishPointer);
        canvas.removeEventListener('lostpointercapture', finishPointer);
      }
    };
  }

  function renderInkToolbarHtml({ visible, strokeCount, onPrefix }) {
    if (!toolConfig.enabled) return '';
    return `
      <div class="ink-floating-bar" data-ink-bar="${onPrefix}">
        <span class="ink-badge">${window.icon('stylus', 14)} Bút Lenovo</span>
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
        <label style="display:inline-flex;align-items:center;gap:4px;font-size:11.5px;cursor:pointer;" title="Bật khi bạn muốn vẽ bằng chuột thay cho Bút Lenovo">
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
        <button type="button" class="icon-act" style="width:24px;height:24px;" data-ink-close title="Đóng thanh Bút Lenovo">${window.icon('close', 13)}</button>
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
    if (vChk) vChk.onchange = () => { setVisible(vChk.checked); refreshAllInteractivity(); onRefresh(); };
    const pChk = bar.querySelector('[data-ink-pdf]');
    if (pChk) pChk.onchange = () => { toolConfig.exportPdf = pChk.checked; };
    const uBtn = bar.querySelector('[data-ink-undo]');
    if (uBtn) uBtn.onclick = () => { const s = getStrokes().slice(0, -1); setStrokes(s); onRefresh(); };
    const cBtn = bar.querySelector('[data-ink-clear]');
    if (cBtn) cBtn.onclick = () => { setStrokes([]); onRefresh(); };
    const xBtn = bar.querySelector('[data-ink-close]');
    if (xBtn) xBtn.onclick = () => { toolConfig.enabled = false; refreshAllInteractivity(); onRefresh(); };
  }

  window.OfficeInk = {
    toolConfig,
    attachSurface,
    drawStrokesOnCanvas,
    strokesToSvgOverlay,
    renderInkToolbarHtml,
    bindInkToolbar,
    refreshAllInteractivity
  };
})();
