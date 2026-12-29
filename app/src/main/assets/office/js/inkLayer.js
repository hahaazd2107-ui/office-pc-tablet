/* ============================================================================
   Gehihi Office PC v7.1 — Crisp HiDPI Ink Engine & iPad-Style Pinch Zoom
   - Razor-sharp dynamic HiDPI backing buffer (scales with zoom × DPR)
   - Smooth variable-width ribbon outline rendering (Apple Pencil / GoodNotes feel)
     shared identically between live Canvas AND infinitely sharp vector SVG PDF export
   - Offscreen static stroke cache + coalesced/predicted events for zero-lag drawing
   - Strict palm rejection & hardware discrimination (pen draws, touch pans/pinches)
   - Continuous 60fps 2-finger pinch-to-zoom & simultaneous pan with anchor locking
   ============================================================================ */
(function () {
  const INK_COLORS = ['#DC2626', '#4F46E5', '#0D9488', '#D97706', '#7E22CE', '#0F172A'];
  const MAX_CANVAS_SIDE = 4096;
  const MAX_CANVAS_AREA = 12000000;
  const PALM_GRACE_MS = 320;

  const toolConfig = {
    enabled: false,       // Whether Ink Annotation bar & Lenovo Pencil capture are active
    tool: 'pen',          // 'pen' | 'highlighter' | 'eraser' | 'select'
    drawSubTool: 'pen',   // Remembers last drawing tool ('pen' | 'highlighter')
    color: '#DC2626',
    width: 3.5,
    allowMouse: false,    // Optional mouse-draw toggle for desktop mouse / testing
    exportPdf: true       // Include ink annotations when printing / exporting PDF
  };

  const activeSurfaces = new Set();
  const surfaceControllers = new Set();
  const globalActivePens = new Set(); // Track active pen pointers across surfaces for palm rejection
  let lastPenActivityAt = 0;

  function isPalmBlocked() {
    return globalActivePens.size > 0 || (Date.now() - lastPenActivityAt) < PALM_GRACE_MS;
  }

  function getStrokeBounds(st) {
    const pts = (st && st.points) || [];
    if (!pts.length) return null;
    let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    for (let i = 0; i < pts.length; i++) {
      const px = pts[i][0], py = pts[i][1];
      if (px < minX) minX = px;
      if (py < minY) minY = py;
      if (px > maxX) maxX = px;
      if (py > maxY) maxY = py;
    }
    const pad = Math.max(5, (st.width || 3.5) * (st.tool === 'highlighter' ? 1.8 : 0.65));
    return { minX: minX - pad, minY: minY - pad, maxX: maxX + pad, maxY: maxY + pad };
  }

  function getSelectionBounds(list, idxSet) {
    let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    idxSet.forEach((idx) => {
      const b = getStrokeBounds(list[idx]);
      if (!b) return;
      if (b.minX < minX) minX = b.minX;
      if (b.minY < minY) minY = b.minY;
      if (b.maxX > maxX) maxX = b.maxX;
      if (b.maxY > maxY) maxY = b.maxY;
    });
    if (!Number.isFinite(minX)) return null;
    let w = maxX - minX, h = maxY - minY;
    if (w < 22) { const cx = (minX + maxX) / 2; minX = cx - 11; w = 22; }
    if (h < 22) { const cy = (minY + maxY) / 2; minY = cy - 11; h = 22; }
    return { x: minX, y: minY, w, h };
  }

  function strokeIntersectsRect(st, x1, y1, x2, y2) {
    const b = getStrokeBounds(st);
    if (!b) return false;
    if (b.maxX < x1 || b.minX > x2 || b.maxY < y1 || b.minY > y2) return false;
    const pts = st.points || [];
    for (let i = 0; i < pts.length; i++) {
      const px = pts[i][0], py = pts[i][1];
      if (px >= x1 && px <= x2 && py >= y1 && py <= y2) return true;
    }
    return true;
  }

  // Single global key listener for deleting/clearing selected strokes in Select mode
  document.addEventListener('keydown', (e) => {
    if (!toolConfig.enabled || toolConfig.tool !== 'select') return;
    const tag = (e.target && e.target.tagName) || '';
    if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || (e.target && e.target.isContentEditable)) return;
    if (e.key === 'Delete' || e.key === 'Backspace') {
      let deleted = false;
      surfaceControllers.forEach((ctrl) => {
        if (ctrl.deleteSelected && ctrl.deleteSelected()) deleted = true;
      });
      if (deleted) { e.preventDefault(); e.stopPropagation(); }
    } else if (e.key === 'Escape') {
      surfaceControllers.forEach((ctrl) => {
        if (ctrl.clearSelection) ctrl.clearSelection();
      });
    }
  });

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
    const pad = (stroke.width || 3) * (stroke.tool === 'highlighter' ? 1.8 : 0.6);
    for (let i = 1; i < pts.length; i++) {
      if (distToSegment(x, y, pts[i - 1][0], pts[i - 1][1], pts[i][0], pts[i][1]) <= radius + pad) {
        return true;
      }
    }
    return false;
  }

  function hasRealPressure(pt) {
    return !!(pt && pt.length >= 3 && typeof pt[2] === 'number' && pt[2] > 0 && pt[2] < 1.0);
  }

  function pointPressure(pt, fallback = 0.5) {
    if (pt && pt.length >= 3 && typeof pt[2] === 'number' && pt[2] > 0) {
      return Math.max(0.08, Math.min(1.0, pt[2]));
    }
    return fallback;
  }

  /**
   * Subtle point stabilization (EMA streamline) keeping endpoints exact.
   * Eliminates Lenovo Pencil micro-jitter while preserving fast loops & corners.
   */
  function smoothPoints(rawPts, factor = 0.32) {
    if (!rawPts || rawPts.length <= 2) return rawPts ? rawPts.slice() : [];
    const out = [rawPts[0]];
    let sx = rawPts[0][0];
    let sy = rawPts[0][1];
    let sp = pointPressure(rawPts[0], 0.5);
    for (let i = 1; i < rawPts.length - 1; i++) {
      const pt = rawPts[i];
      const p = pointPressure(pt, sp);
      // Fast motion keeps more responsiveness; slow careful strokes get extra smoothing
      const dist = Math.hypot(pt[0] - sx, pt[1] - sy);
      const t = dist > 18 ? 0.68 : dist > 8 ? 0.5 : (1 - factor);
      sx = sx + (pt[0] - sx) * t;
      sy = sy + (pt[1] - sy) * t;
      sp = sp + (p - sp) * 0.42;
      out.push([sx, sy, sp]);
    }
    out.push(rawPts[rawPts.length - 1]);
    return out;
  }

  /**
   * Generates a closed smooth ribbon outline polygon for pressure-sensitive pen ink.
   * Produces silky GoodNotes / Apple Pencil strokes with rounded start/end caps,
   * zero stepped segments, and zero alpha-overlap artifacts.
   */
  function buildPenOutlinePoints(rawPts, baseW) {
    if (!rawPts || rawPts.length === 0) return null;
    if (rawPts.length === 1) return null;

    const pts = smoothPoints(rawPts, 0.35);
    // Filter degenerate duplicate points
    const clean = [pts[0]];
    for (let i = 1; i < pts.length; i++) {
      if (Math.hypot(pts[i][0] - clean[clean.length - 1][0], pts[i][1] - clean[clean.length - 1][1]) >= 0.3) {
        clean.push(pts[i]);
      }
    }
    if (clean.length < 2) return null;

    // Detect if stylus supplied real varying hardware pressure
    let minP = 1, maxP = 0;
    for (let i = 0; i < clean.length; i++) {
      const pv = pointPressure(clean[i], 0.5);
      if (pv < minP) minP = pv;
      if (pv > maxP) maxP = pv;
    }
    const useHwPressure = (maxP - minP) > 0.045 && clean.some(hasRealPressure);

    // Cumulative arc length for natural subtle start/end taper
    const dists = [0];
    let totalLen = 0;
    for (let i = 1; i < clean.length; i++) {
      const d = Math.hypot(clean[i][0] - clean[i - 1][0], clean[i][1] - clean[i - 1][1]);
      totalLen += d;
      dists.push(totalLen);
    }
    const taperLen = Math.min(Math.max(baseW * 2.4, 8), totalLen * 0.28);

    const left = [];
    const right = [];
    let prevRadius = baseW * 0.48;
    let lastNx = 0, lastNy = -1;

    for (let i = 0; i < clean.length; i++) {
      const cur = clean[i];
      const prev = i > 0 ? clean[i - 1] : cur;
      const next = i < clean.length - 1 ? clean[i + 1] : cur;
      let tx = next[0] - prev[0];
      let ty = next[1] - prev[1];
      const tLen = Math.hypot(tx, ty);
      let nx, ny;
      if (tLen < 0.0001) {
        nx = lastNx;
        ny = lastNy;
      } else {
        nx = -ty / tLen;
        ny = tx / tLen;
        // Blend rapid tangent flips at very sharp corners to keep ribbon outline silky
        if (i > 0 && (nx * lastNx + ny * lastNy) < 0.15) {
          const bx = lastNx + nx, by = lastNy + ny;
          const bLen = Math.hypot(bx, by);
          if (bLen > 0.05) { nx = bx / bLen; ny = by / bLen; }
        }
        lastNx = nx;
        lastNy = ny;
      }

      // Compute width factor
      let factor;
      if (useHwPressure) {
        const p = pointPressure(cur, 0.5);
        // Smooth nonlinear curve feels like a real ballpoint/fountain pen
        factor = 0.46 + Math.pow(p, 0.85) * 0.82;
      } else {
        // Gentle velocity simulation for flat-pressure / mouse input
        const seg = i > 0 ? Math.hypot(cur[0] - prev[0], cur[1] - prev[1]) : 3;
        const speedNorm = Math.max(0, Math.min(1, (seg - 1.5) / 22));
        factor = 1.06 - speedNorm * 0.28;
      }

      // Subtle start & end taper (never drops to 0 razor point on short taps)
      if (taperLen > 2) {
        const dStart = dists[i];
        const dEnd = totalLen - dists[i];
        if (dStart < taperLen) {
          const k = dStart / taperLen;
          factor *= (0.76 + 0.24 * Math.sin((k * Math.PI) / 2));
        }
        if (dEnd < taperLen) {
          const k = dEnd / taperLen;
          factor *= (0.64 + 0.36 * Math.sin((k * Math.PI) / 2));
        }
      }

      const targetR = Math.max(0.42, (baseW * factor) / 2);
      const r = i === 0 ? targetR : (prevRadius * 0.48 + targetR * 0.52);
      prevRadius = r;

      left.push([cur[0] + nx * r, cur[1] + ny * r]);
      right.push([cur[0] - nx * r, cur[1] - ny * r]);
    }

    // Build smooth rounded start cap & end cap using half-circle arcs
    const buildCap = (center, fromPt, toPt, steps = 5) => {
      const a0 = Math.atan2(fromPt[1] - center[1], fromPt[0] - center[0]);
      const a1 = Math.atan2(toPt[1] - center[1], toPt[0] - center[0]);
      let diff = a1 - a0;
      while (diff > Math.PI) diff -= Math.PI * 2;
      while (diff < -Math.PI) diff += Math.PI * 2;
      const r = Math.hypot(fromPt[0] - center[0], fromPt[1] - center[1]);
      const cap = [];
      for (let s = 1; s < steps; s++) {
        const ang = a0 + (diff * s) / steps;
        cap.push([center[0] + Math.cos(ang) * r, center[1] + Math.sin(ang) * r]);
      }
      return cap;
    };

    const startCenter = clean[0];
    const endCenter = clean[clean.length - 1];
    const endCap = buildCap(endCenter, left[left.length - 1], right[right.length - 1], 5);
    const startCap = buildCap(startCenter, right[0], left[0], 5);

    return left.concat(endCap, right.reverse(), startCap);
  }

  function traceClosedSmoothPath(ctx, poly) {
    if (!poly || poly.length < 3) return;
    const len = poly.length;
    ctx.beginPath();
    const startMx = (poly[len - 1][0] + poly[0][0]) / 2;
    const startMy = (poly[len - 1][1] + poly[0][1]) / 2;
    ctx.moveTo(startMx, startMy);
    for (let i = 0; i < len; i++) {
      const p = poly[i];
      const next = poly[(i + 1) % len];
      const mx = (p[0] + next[0]) / 2;
      const my = (p[1] + next[1]) / 2;
      ctx.quadraticCurveTo(p[0], p[1], mx, my);
    }
    ctx.closePath();
  }

  function closedPolygonToSvgD(poly) {
    if (!poly || poly.length < 3) return '';
    const len = poly.length;
    const f = (n) => (Math.round(n * 100) / 100).toString();
    const startMx = (poly[len - 1][0] + poly[0][0]) / 2;
    const startMy = (poly[len - 1][1] + poly[0][1]) / 2;
    let d = `M${f(startMx)} ${f(startMy)}`;
    for (let i = 0; i < len; i++) {
      const p = poly[i];
      const next = poly[(i + 1) % len];
      d += ` Q${f(p[0])} ${f(p[1])} ${f((p[0] + next[0]) / 2)} ${f((p[1] + next[1]) / 2)}`;
    }
    return d + ' Z';
  }

  function drawSingleStroke(ctx, st) {
    const pts = st && st.points;
    if (!pts || !pts.length) return;

    ctx.save();
    const color = st.color || '#DC2626';
    const isHi = st.tool === 'highlighter';
    const baseW = isHi ? Math.max(14, (st.width || 4) * 3.6) : (st.width || 3.5);

    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.strokeStyle = color;
    ctx.fillStyle = color;

    if (isHi) {
      // Multiply blend keeps underlying dark text sharp and legible like GoodNotes
      ctx.globalCompositeOperation = 'multiply';
      ctx.globalAlpha = 0.36;
      if (pts.length === 1) {
        ctx.beginPath();
        ctx.arc(pts[0][0], pts[0][1], baseW / 2, 0, Math.PI * 2);
        ctx.fill();
      } else {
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
      }
      ctx.restore();
      return;
    }

    ctx.globalAlpha = 0.98;
    if (pts.length === 1) {
      const p = pointPressure(pts[0], 0.5);
      const r = Math.max(0.9, (baseW * (0.72 + p * 0.52)) / 2);
      ctx.beginPath();
      ctx.arc(pts[0][0], pts[0][1], r, 0, Math.PI * 2);
      ctx.fill();
      ctx.restore();
      return;
    }

    const poly = buildPenOutlinePoints(pts, baseW);
    if (poly && poly.length >= 3) {
      traceClosedSmoothPath(ctx, poly);
      ctx.fill();
    } else {
      ctx.lineWidth = baseW;
      ctx.beginPath();
      ctx.moveTo(pts[0][0], pts[0][1]);
      ctx.lineTo(pts[pts.length - 1][0], pts[pts.length - 1][1]);
      ctx.stroke();
    }
    ctx.restore();
  }

  function applyLogicalTransform(ctx, canvas, logicalW, logicalH) {
    const sx = logicalW > 0 ? canvas.width / logicalW : 1;
    const sy = logicalH > 0 ? canvas.height / logicalH : 1;
    ctx.setTransform(sx, 0, 0, sy, 0, 0);
  }

  function drawStrokesOnCanvas(canvas, strokes, visible = true, logicalW, logicalH) {
    if (!canvas) return;
    const lw = logicalW || Number(canvas.dataset.logicalW) || canvas.width;
    const lh = logicalH || Number(canvas.dataset.logicalH) || canvas.height;
    const ctx = canvas.getContext('2d');
    ctx.setTransform(1, 0, 0, 1, 0, 0);
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    if (!visible || !Array.isArray(strokes) || !strokes.length) return;
    applyLogicalTransform(ctx, canvas, lw, lh);
    for (let i = 0; i < strokes.length; i++) {
      drawSingleStroke(ctx, strokes[i]);
    }
  }

  function computeHiDpiSize(canvas, logicalW, logicalH) {
    const dpr = Math.max(1, Math.min(window.devicePixelRatio || 1, 2.5));
    const rect = canvas.getBoundingClientRect();
    // Use actual displayed CSS size when connected; fallback to logical * dpr
    const dispW = rect.width > 40 ? rect.width : logicalW;
    const dispH = rect.height > 40 ? rect.height : logicalH;
    // Guarantee at least 1.5x supersampling so zoomed-out or newly mounted strokes look ultra crisp
    let targetW = Math.max(Math.round(logicalW * 1.5), Math.round(dispW * dpr));
    let targetH = Math.max(Math.round(logicalH * 1.5), Math.round(dispH * dpr));
    // Maintain exact logical aspect ratio
    const scale = Math.min(
      targetW / Math.max(1, logicalW),
      targetH / Math.max(1, logicalH),
      MAX_CANVAS_SIDE / Math.max(1, logicalW),
      MAX_CANVAS_SIDE / Math.max(1, logicalH),
      Math.sqrt(MAX_CANVAS_AREA / Math.max(1, logicalW * logicalH))
    );
    return {
      w: Math.max(1, Math.round(logicalW * scale)),
      h: Math.max(1, Math.round(logicalH * scale)),
      scale
    };
  }

  /**
   * Produces infinitely sharp vector SVG overlay for PDF export / Print.
   * Uses the EXACT same variable-width ribbon outlines as live HiDPI rendering.
   */
  function strokesToSvgOverlay(strokes, logicalW, logicalH) {
    if (!toolConfig.exportPdf || !Array.isArray(strokes) || !strokes.length) return '';
    const f = (n) => (Math.round(n * 100) / 100).toString();
    const shapes = strokes.map((st) => {
      const pts = st && st.points;
      if (!pts || !pts.length) return '';
      const color = st.color || '#DC2626';
      const isHi = st.tool === 'highlighter';
      const baseW = isHi ? Math.max(14, (st.width || 4) * 3.6) : (st.width || 3.5);

      if (isHi) {
        if (pts.length === 1) {
          return `<circle cx="${f(pts[0][0])}" cy="${f(pts[0][1])}" r="${f(baseW / 2)}" fill="${color}" fill-opacity="0.36" style="mix-blend-mode:multiply;"/>`;
        }
        let d = `M${f(pts[0][0])} ${f(pts[0][1])}`;
        for (let i = 1; i < pts.length - 1; i++) {
          const mx = (pts[i][0] + pts[i + 1][0]) / 2;
          const my = (pts[i][1] + pts[i + 1][1]) / 2;
          d += ` Q${f(pts[i][0])} ${f(pts[i][1])} ${f(mx)} ${f(my)}`;
        }
        const last = pts[pts.length - 1];
        d += ` L${f(last[0])} ${f(last[1])}`;
        return `<path d="${d}" fill="none" stroke="${color}" stroke-width="${f(baseW)}" stroke-opacity="0.36" stroke-linecap="round" stroke-linejoin="round" style="mix-blend-mode:multiply;"/>`;
      }

      if (pts.length === 1) {
        const p = pointPressure(pts[0], 0.5);
        const r = Math.max(0.9, (baseW * (0.72 + p * 0.52)) / 2);
        return `<circle cx="${f(pts[0][0])}" cy="${f(pts[0][1])}" r="${f(r)}" fill="${color}" fill-opacity="0.98"/>`;
      }

      const poly = buildPenOutlinePoints(pts, baseW);
      if (poly && poly.length >= 3) {
        return `<path d="${closedPolygonToSvgD(poly)}" fill="${color}" fill-opacity="0.98" stroke="none"/>`;
      }
      const last = pts[pts.length - 1];
      return `<path d="M${f(pts[0][0])} ${f(pts[0][1])} L${f(last[0])} ${f(last[1])}" fill="none" stroke="${color}" stroke-width="${f(baseW)}" stroke-opacity="0.98" stroke-linecap="round" stroke-linejoin="round"/>`;
    }).join('');
    if (!shapes) return '';
    return `<svg xmlns="http://www.w3.org/2000/svg" class="ink-print-svg" viewBox="0 0 ${logicalW} ${logicalH}" preserveAspectRatio="none" overflow="visible" style="position:absolute;left:0;top:0;width:100%;height:100%;pointer-events:none;z-index:99;">${shapes}</svg>`;
  }

  function refreshAllInteractivity() {
    activeSurfaces.forEach((fn) => {
      try { fn(); } catch (_) {}
    });
  }

  /**
   * Reusable iPad-style 2-finger pinch-to-zoom & simultaneous pan binder.
   * Works cleanly on Slides, Docs, and PDF whether Ink Mode is ON or OFF!
   */
  function attachPinchZoom({ scrollerEl, getZoom, onSetZoom, onZoomHud }) {
    if (!scrollerEl || typeof getZoom !== 'function' || typeof onSetZoom !== 'function') return;
    if (scrollerEl._pinchZoomState) {
      scrollerEl._pinchZoomState.getZoom = getZoom;
      scrollerEl._pinchZoomState.onSetZoom = onSetZoom;
      scrollerEl._pinchZoomState.onZoomHud = onZoomHud;
      return;
    }

    const state = {
      getZoom,
      onSetZoom,
      onZoomHud,
      touches: new Map(),
      startDist: 0,
      startZoom: 100,
      lastMidX: 0,
      lastMidY: 0,
      active: false,
      rafId: 0,
      pendingZoom: null,
      pendingMidX: 0,
      pendingMidY: 0,
      pendingDx: 0,
      pendingDy: 0
    };
    scrollerEl._pinchZoomState = state;

    const flushPinch = () => {
      state.rafId = 0;
      if (!state.active || state.pendingZoom == null) return;
      const dx = state.pendingDx;
      const dy = state.pendingDy;
      state.pendingDx = 0;
      state.pendingDy = 0;
      if (dx || dy) {
        scrollerEl.scrollLeft -= dx;
        scrollerEl.scrollTop -= dy;
      }
      state.onSetZoom(state.pendingZoom, {
        anchorX: state.pendingMidX,
        anchorY: state.pendingMidY,
        isGesture: true
      });
      if (state.onZoomHud) state.onZoomHud(state.pendingZoom);
    };

    scrollerEl.addEventListener('pointerdown', (e) => {
      if (e.pointerType !== 'touch') return;
      // Palm rejection: never zoom/pan while Lenovo Pencil is actively drawing!
      if (globalActivePens.size > 0) return;
      state.touches.set(e.pointerId, { x: e.clientX, y: e.clientY });
      if (state.touches.size === 2) {
        const pts = Array.from(state.touches.values());
        state.startDist = Math.hypot(pts[0].x - pts[1].x, pts[0].y - pts[1].y);
        state.startZoom = state.getZoom();
        state.lastMidX = (pts[0].x + pts[1].x) / 2;
        state.lastMidY = (pts[0].y + pts[1].y) / 2;
        state.active = state.startDist > 20;
        if (state.active) {
          scrollerEl.classList.add('is-pinching');
        }
      }
    }, { passive: true });

    scrollerEl.addEventListener('pointermove', (e) => {
      if (e.pointerType !== 'touch' || !state.touches.has(e.pointerId)) return;
      if (globalActivePens.size > 0) {
        state.touches.clear();
        state.active = false;
        scrollerEl.classList.remove('is-pinching');
        return;
      }
      state.touches.set(e.pointerId, { x: e.clientX, y: e.clientY });
      if (state.touches.size === 2 && state.active && state.startDist > 20) {
        const pts = Array.from(state.touches.values());
        const curDist = Math.hypot(pts[0].x - pts[1].x, pts[0].y - pts[1].y);
        const midX = (pts[0].x + pts[1].x) / 2;
        const midY = (pts[0].y + pts[1].y) / 2;
        const dx = midX - state.lastMidX;
        const dy = midY - state.lastMidY;
        state.lastMidX = midX;
        state.lastMidY = midY;
        // Smooth continuous zoom (no jumpy 5% snapping!)
        const rawZoom = state.startZoom * (curDist / state.startDist);
        state.pendingZoom = Math.max(25, Math.min(300, Math.round(rawZoom * 2) / 2));
        state.pendingMidX = midX;
        state.pendingMidY = midY;
        state.pendingDx += dx;
        state.pendingDy += dy;
        if (!state.rafId) state.rafId = requestAnimationFrame(flushPinch);
      }
    }, { passive: true });

    const endTouch = (e) => {
      state.touches.delete(e.pointerId);
      if (state.touches.size < 2 && state.active) {
        state.active = false;
        state.startDist = 0;
        scrollerEl.classList.remove('is-pinching');
        if (state.rafId) {
          cancelAnimationFrame(state.rafId);
          state.rafId = 0;
        }
        if (state.pendingZoom != null) {
          const finalZ = Math.max(25, Math.min(300, Math.round(state.pendingZoom)));
          state.pendingZoom = null;
          state.onSetZoom(finalZ, {
            anchorX: state.pendingMidX,
            anchorY: state.pendingMidY,
            isGestureEnd: true
          });
        }
      }
    };
    scrollerEl.addEventListener('pointerup', endTouch, { passive: true });
    scrollerEl.addEventListener('pointercancel', endTouch, { passive: true });
    // Prevent native Android WebView multi-touch browser zoom interference during pinch
    scrollerEl.addEventListener('touchmove', (e) => {
      if (e.touches && e.touches.length >= 2) e.preventDefault();
    }, { passive: false });
  }

  /**
   * Attaches crisp HiDPI Lenovo Pencil vs Touch Ink Annotation Layer.
   */
  function attachSurface({ hostEl, scrollerEl, logicalW, logicalH, getStrokes, setStrokes, isVisible, getZoom, onSetZoom }) {
    if (!hostEl) return null;
    let canvas = hostEl.querySelector(':scope > canvas.ink-annotation-canvas');
    if (!canvas) {
      canvas = document.createElement('canvas');
      canvas.className = 'ink-annotation-canvas';
      hostEl.appendChild(canvas);
    }

    canvas.dataset.logicalW = String(logicalW);
    canvas.dataset.logicalH = String(logicalH);
    canvas.style.touchAction = 'none';
    canvas.style.userSelect = 'none';
    canvas.style.webkitUserSelect = 'none';

    // Offscreen static cache for ultra-responsive 120Hz live ink rendering
    const staticCache = document.createElement('canvas');
    let cacheDirty = true;
    let currentStroke = null;
    let predictedPts = null;
    let activePenId = null;
    let erasedDuringDrag = false;
    let baseStrokesCache = null;
    let renderRaf = 0;
    let resolutionTimer = 0;

    // Selection / Move / Resize / Delete state for toolConfig.tool === 'select'
    let selectedIndices = new Set();
    let selectDrag = null;
    let previewStrokes = null;

    const getDisplayScale = () => {
      const r = canvas.getBoundingClientRect();
      return r.width > 40 ? r.width / Math.max(1, logicalW) : 1;
    };

    const getDeleteBadgePos = (b) => ({
      x: Math.max(14, Math.min(logicalW - 14, b.x + b.w + 10)),
      y: Math.max(14, Math.min(logicalH - 14, b.y - 10))
    });

    const hitTestSelectionControl = (lx, ly, b) => {
      const dispScale = getDisplayScale();
      const hitR = Math.max(11, 16 / Math.max(0.25, dispScale));
      const del = getDeleteBadgePos(b);
      if (Math.hypot(lx - del.x, ly - del.y) <= hitR) return 'del';
      const corners = [
        ['nw', b.x, b.y],
        ['ne', b.x + b.w, b.y],
        ['se', b.x + b.w, b.y + b.h],
        ['sw', b.x, b.y + b.h]
      ];
      for (let i = 0; i < corners.length; i++) {
        if (Math.hypot(lx - corners[i][1], ly - corners[i][2]) <= hitR) return corners[i][0];
      }
      if (lx >= b.x - 6 && lx <= b.x + b.w + 6 && ly >= b.y - 6 && ly <= b.y + b.h + 6) return 'body';
      return null;
    };

    const rebuildStaticCache = (strokesList) => {
      staticCache.width = canvas.width;
      staticCache.height = canvas.height;
      const sctx = staticCache.getContext('2d');
      sctx.setTransform(1, 0, 0, 1, 0, 0);
      sctx.clearRect(0, 0, staticCache.width, staticCache.height);
      if (isVisible() && Array.isArray(strokesList) && strokesList.length) {
        applyLogicalTransform(sctx, staticCache, logicalW, logicalH);
        for (let i = 0; i < strokesList.length; i++) {
          drawSingleStroke(sctx, strokesList[i]);
        }
      }
      cacheDirty = false;
    };

    const drawSelectionOverlay = (ctx) => {
      if (!toolConfig.enabled || toolConfig.tool !== 'select') return;
      const dispScale = getDisplayScale();
      const inv = 1 / Math.max(0.35, Math.min(2.5, dispScale));
      const working = previewStrokes || getStrokes();

      if (selectedIndices.size > 0) {
        const b = getSelectionBounds(working, selectedIndices);
        if (b) {
          ctx.save();
          applyLogicalTransform(ctx, canvas, logicalW, logicalH);
          // Translucent selection tint + dashed cobalt outline
          ctx.fillStyle = 'rgba(37, 99, 235, 0.06)';
          ctx.fillRect(b.x, b.y, b.w, b.h);
          ctx.strokeStyle = '#2563EB';
          ctx.lineWidth = Math.max(1.2, 1.8 * inv);
          ctx.setLineDash([6 * inv, 4 * inv]);
          ctx.strokeRect(b.x, b.y, b.w, b.h);
          ctx.setLineDash([]);

          // 4 Corner resize handles
          const hr = Math.max(4.5, 6.5 * inv);
          const pts = [
            [b.x, b.y], [b.x + b.w, b.y],
            [b.x + b.w, b.y + b.h], [b.x, b.y + b.h]
          ];
          pts.forEach(([hx, hy]) => {
            ctx.beginPath();
            ctx.arc(hx, hy, hr, 0, Math.PI * 2);
            ctx.fillStyle = '#FFFFFF';
            ctx.fill();
            ctx.lineWidth = Math.max(1.4, 2 * inv);
            ctx.strokeStyle = '#2563EB';
            ctx.stroke();
          });

          // Red Delete badge
          const del = getDeleteBadgePos(b);
          const dr = Math.max(8, 11 * inv);
          ctx.beginPath();
          ctx.arc(del.x, del.y, dr, 0, Math.PI * 2);
          ctx.fillStyle = '#DC2626';
          ctx.fill();
          ctx.lineWidth = Math.max(1.4, 2 * inv);
          ctx.strokeStyle = '#FFFFFF';
          ctx.stroke();
          const xr = dr * 0.42;
          ctx.beginPath();
          ctx.moveTo(del.x - xr, del.y - xr);
          ctx.lineTo(del.x + xr, del.y + xr);
          ctx.moveTo(del.x + xr, del.y - xr);
          ctx.lineTo(del.x - xr, del.y + xr);
          ctx.lineWidth = Math.max(1.4, 2 * inv);
          ctx.lineCap = 'round';
          ctx.strokeStyle = '#FFFFFF';
          ctx.stroke();
          ctx.restore();
        }
      }

      if (selectDrag && selectDrag.mode === 'marquee') {
        const x1 = Math.min(selectDrag.startX, selectDrag.curX);
        const y1 = Math.min(selectDrag.startY, selectDrag.curY);
        const mw = Math.abs(selectDrag.curX - selectDrag.startX);
        const mh = Math.abs(selectDrag.curY - selectDrag.startY);
        ctx.save();
        applyLogicalTransform(ctx, canvas, logicalW, logicalH);
        ctx.fillStyle = 'rgba(37, 99, 235, 0.10)';
        ctx.fillRect(x1, y1, mw, mh);
        ctx.strokeStyle = '#2563EB';
        ctx.lineWidth = Math.max(1.1, 1.5 * inv);
        ctx.setLineDash([5 * inv, 4 * inv]);
        ctx.strokeRect(x1, y1, mw, mh);
        ctx.restore();
      }
    };

    const paintLiveFrame = () => {
      renderRaf = 0;
      const ctx = canvas.getContext('2d');
      ctx.setTransform(1, 0, 0, 1, 0, 0);
      ctx.clearRect(0, 0, canvas.width, canvas.height);
      if (!isVisible()) return;
      if (cacheDirty) {
        rebuildStaticCache(previewStrokes || baseStrokesCache || getStrokes());
      }
      ctx.drawImage(staticCache, 0, 0);
      if (currentStroke) {
        applyLogicalTransform(ctx, canvas, logicalW, logicalH);
        if (predictedPts && predictedPts.length) {
          drawSingleStroke(ctx, {
            tool: currentStroke.tool,
            color: currentStroke.color,
            width: currentStroke.width,
            points: currentStroke.points.concat(predictedPts)
          });
        } else {
          drawSingleStroke(ctx, currentStroke);
        }
      }
      drawSelectionOverlay(ctx);
    };

    const scheduleLivePaint = () => {
      if (!renderRaf) renderRaf = requestAnimationFrame(paintLiveFrame);
    };

    const deleteSelected = () => {
      if (!selectedIndices.size) return false;
      const list = getStrokes();
      const filtered = list.filter((_, idx) => !selectedIndices.has(idx));
      selectedIndices.clear();
      selectDrag = null;
      previewStrokes = null;
      setStrokes(filtered);
      cacheDirty = true;
      rebuildStaticCache(filtered);
      paintLiveFrame();
      return true;
    };

    const clearSelection = () => {
      if (!selectedIndices.size && !selectDrag) return;
      selectedIndices.clear();
      selectDrag = null;
      previewStrokes = null;
      paintLiveFrame();
    };

    const syncResolution = (force = false) => {
      // Never resize backing canvas mid-stroke (would flicker or clear active ink)
      if ((activePenId !== null || selectDrag !== null) && !force) return;
      const { w, h } = computeHiDpiSize(canvas, logicalW, logicalH);
      const changed = Math.abs(canvas.width - w) > 8 || Math.abs(canvas.height - h) > 8 || !canvas.width;
      if (changed || force) {
        canvas.width = w;
        canvas.height = h;
        cacheDirty = true;
        rebuildStaticCache(previewStrokes || getStrokes());
        paintLiveFrame();
      }
    };

    const scheduleSyncResolution = (delayMs = 130) => {
      clearTimeout(resolutionTimer);
      resolutionTimer = setTimeout(() => syncResolution(false), delayMs);
    };

    // Initial crisp HiDPI sizing & draw
    syncResolution(true);
    // Refine once layout finishes settling (e.g. after fitStage scales hostEl)
    requestAnimationFrame(() => syncResolution(false));

    const syncInteractivity = () => {
      const active = !!(toolConfig.enabled && isVisible());
      canvas.classList.toggle('ink-active', active);
      const isSelect = active && toolConfig.tool === 'select';
      canvas.classList.toggle('ink-select-mode', isSelect);
      if (!isSelect && (selectedIndices.size || selectDrag)) {
        selectedIndices.clear();
        selectDrag = null;
        previewStrokes = null;
        paintLiveFrame();
      }
    };
    syncInteractivity();
    activeSurfaces.add(syncInteractivity);

    const surfaceCtrl = { deleteSelected, clearSelection };
    surfaceControllers.add(surfaceCtrl);

    // Wire iPad-style 2-finger pinch-zoom on scroller
    if (scrollerEl && typeof getZoom === 'function' && typeof onSetZoom === 'function') {
      attachPinchZoom({
        scrollerEl,
        getZoom,
        onSetZoom: (z, opts) => {
          onSetZoom(z, opts);
          if (opts && opts.isGestureEnd) syncResolution(false);
          else scheduleSyncResolution(150);
        }
      });
    }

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

    // Touch pan & 2-finger pinch-zoom directly on canvas when Ink Mode is active
    const touchPoints = new Map();
    let lastPan = null;
    let pinchStartDist = 0;
    let pinchStartZoom = 100;
    let pinchActive = false;

    const shouldCaptureAsInk = (e) => {
      if (!isVisible() || !toolConfig.enabled) return false;
      if (toolConfig.tool === 'select') return false; // Never draw in Select mode!
      if (e.pointerType === 'pen') return true;
      if (e.pointerType === 'mouse' && toolConfig.allowMouse && e.button === 0) return true;
      return false;
    };

    const appendCoalescedPoints = (e) => {
      const list = (typeof e.getCoalescedEvents === 'function' && e.getCoalescedEvents().length)
        ? e.getCoalescedEvents()
        : [e];
      let added = false;
      const pts = currentStroke.points;
      for (let i = 0; i < list.length; i++) {
        const ev = list[i];
        const [lx, ly] = toLogical(ev.clientX, ev.clientY);
        const p = (ev.pressure && ev.pressure > 0) ? ev.pressure : 0.5;
        const prev = pts[pts.length - 1];
        if (!prev || Math.hypot(lx - prev[0], ly - prev[1]) >= 0.25) {
          pts.push([round2(lx), round2(ly), round3(p)]);
          added = true;
        }
      }
      // Low-latency predicted tip (rendered ephemerally, never persisted!)
      if (typeof e.getPredictedEvents === 'function') {
        const preds = e.getPredictedEvents();
        if (preds && preds.length) {
          predictedPts = preds.slice(0, 3).map((ev) => {
            const [lx, ly] = toLogical(ev.clientX, ev.clientY);
            const p = (ev.pressure && ev.pressure > 0) ? ev.pressure : 0.5;
            return [round2(lx), round2(ly), round3(p)];
          });
        } else {
          predictedPts = null;
        }
      } else {
        predictedPts = null;
      }
      return added || !!(predictedPts && predictedPts.length);
    };

    const onContextMenu = (e) => {
      if (toolConfig.enabled && isVisible()) e.preventDefault();
    };

    const onPenProximity = (e) => {
      if (e && e.pointerType === 'pen') {
        lastPenActivityAt = Date.now();
      }
    };

    const onCanvasPointerDown = (e) => {
      if (e.pointerType === 'pen') lastPenActivityAt = Date.now();

      // SELECT / MOVE / RESIZE / DELETE MODE — strictly prevents accidental ink creation!
      if (isVisible() && toolConfig.enabled && toolConfig.tool === 'select') {
        const isPrimaryMouse = e.pointerType === 'mouse' && e.button === 0;
        const isPen = e.pointerType === 'pen';
        const isTouch = e.pointerType === 'touch';
        if (isTouch && isPalmBlocked()) return; // Palm rejection

        if (isPen || isPrimaryMouse || isTouch) {
          const [lx, ly] = toLogical(e.clientX, e.clientY);
          const list = getStrokes();
          const dispScale = getDisplayScale();
          const hitR = Math.max(12, 16 / Math.max(0.25, dispScale));

          if (selectedIndices.size > 0) {
            const b = getSelectionBounds(list, selectedIndices);
            if (b) {
              const ctrl = hitTestSelectionControl(lx, ly, b);
              if (ctrl === 'del') {
                e.preventDefault(); e.stopPropagation();
                deleteSelected();
                return;
              }
              if (ctrl === 'body' || ctrl === 'nw' || ctrl === 'ne' || ctrl === 'se' || ctrl === 'sw') {
                e.preventDefault(); e.stopPropagation();
                try { e.currentTarget.setPointerCapture(e.pointerId); } catch (_) {}
                selectDrag = {
                  mode: ctrl === 'body' ? 'move' : 'resize',
                  handle: ctrl,
                  pointerId: e.pointerId,
                  startX: lx,
                  startY: ly,
                  origBounds: { ...b },
                  origStrokes: list.map((s) => JSON.parse(JSON.stringify(s))),
                  moved: false
                };
                previewStrokes = selectDrag.origStrokes.slice();
                if (isPen) globalActivePens.add(e.pointerId);
                return;
              }
            }
          }

          // Hit-test topmost stroke
          let hitIdx = -1;
          for (let i = list.length - 1; i >= 0; i--) {
            if (strokeHitsPoint(list[i], lx, ly, hitR)) { hitIdx = i; break; }
          }
          if (hitIdx >= 0) {
            e.preventDefault(); e.stopPropagation();
            try { e.currentTarget.setPointerCapture(e.pointerId); } catch (_) {}
            if (e.shiftKey) {
              if (selectedIndices.has(hitIdx)) selectedIndices.delete(hitIdx);
              else selectedIndices.add(hitIdx);
            } else if (!selectedIndices.has(hitIdx)) {
              selectedIndices = new Set([hitIdx]);
            }
            const b = getSelectionBounds(list, selectedIndices);
            if (b && selectedIndices.size > 0) {
              selectDrag = {
                mode: 'move',
                handle: 'body',
                pointerId: e.pointerId,
                startX: lx,
                startY: ly,
                origBounds: { ...b },
                origStrokes: list.map((s) => JSON.parse(JSON.stringify(s))),
                moved: false
              };
              previewStrokes = selectDrag.origStrokes.slice();
              if (isPen) globalActivePens.add(e.pointerId);
            }
            paintLiveFrame();
            return;
          }

          // Missed all strokes
          if (selectedIndices.size > 0) {
            selectedIndices.clear();
            paintLiveFrame();
          }
          if (isPen || isPrimaryMouse) {
            e.preventDefault(); e.stopPropagation();
            try { e.currentTarget.setPointerCapture(e.pointerId); } catch (_) {}
            selectDrag = {
              mode: 'marquee',
              pointerId: e.pointerId,
              startX: lx,
              startY: ly,
              curX: lx,
              curY: ly,
              moved: false
            };
            if (isPen) globalActivePens.add(e.pointerId);
            paintLiveFrame();
            return;
          }
          // Touch on empty canvas falls through to smooth scroll / 2-finger pinch!
        }
      }

      if (shouldCaptureAsInk(e)) {
        e.preventDefault();
        e.stopPropagation();
        try { e.currentTarget.setPointerCapture(e.pointerId); } catch (_) {}
        activePenId = e.pointerId;
        if (e.pointerType === 'pen') {
          globalActivePens.add(e.pointerId);
          lastPenActivityAt = Date.now();
        }
        // Cancel any lingering palm touch pan immediately
        touchPoints.clear();
        lastPan = null;
        pinchActive = false;

        // Ensure canvas matches current zoom sharply before drawing starts
        syncResolution(true);

        const [lx, ly] = toLogical(e.clientX, e.clientY);

        if (toolConfig.tool === 'eraser') {
          erasedDuringDrag = false;
          const list = getStrokes();
          const filtered = list.filter((s) => !strokeHitsPoint(s, lx, ly));
          if (filtered.length !== list.length) {
            erasedDuringDrag = true;
            setStrokes(filtered);
            cacheDirty = true;
            rebuildStaticCache(filtered);
            paintLiveFrame();
          }
          return;
        }

        const pressure = (e.pressure && e.pressure > 0) ? e.pressure : 0.5;
        baseStrokesCache = getStrokes().slice();
        rebuildStaticCache(baseStrokesCache);
        predictedPts = null;
        currentStroke = {
          tool: toolConfig.tool === 'highlighter' ? 'highlighter' : 'pen',
          color: toolConfig.color,
          width: toolConfig.width,
          points: [[round2(lx), round2(ly), round3(pressure)]]
        };
        paintLiveFrame();
        return;
      }

      // Touch ('touch') NEVER draws ink -> handle palm rejection + smooth 1-finger pan & 2-finger pinch-zoom!
      if (e.pointerType === 'touch') {
        if (isPalmBlocked() || activePenId !== null) return; // Strict palm rejection
        e.preventDefault();
        try { e.currentTarget.setPointerCapture(e.pointerId); } catch (_) {}
        touchPoints.set(e.pointerId, { x: e.clientX, y: e.clientY });
        if (touchPoints.size === 1) {
          lastPan = { x: e.clientX, y: e.clientY };
          pinchStartDist = 0;
          pinchActive = false;
        } else if (touchPoints.size === 2 && typeof getZoom === 'function' && typeof onSetZoom === 'function') {
          const pts = Array.from(touchPoints.values());
          pinchStartDist = Math.hypot(pts[0].x - pts[1].x, pts[0].y - pts[1].y);
          pinchStartZoom = getZoom();
          lastPan = { x: (pts[0].x + pts[1].x) / 2, y: (pts[0].y + pts[1].y) / 2 };
          pinchActive = pinchStartDist > 20;
        }
      }
    };

    const onCanvasPointerMove = (e) => {
      if (e.pointerType === 'pen') lastPenActivityAt = Date.now();

      if (selectDrag && e.pointerId === selectDrag.pointerId) {
        e.preventDefault();
        const [lx, ly] = toLogical(e.clientX, e.clientY);
        if (selectDrag.mode === 'marquee') {
          selectDrag.curX = lx;
          selectDrag.curY = ly;
          selectDrag.moved = true;
          scheduleLivePaint();
          return;
        }
        const dx = lx - selectDrag.startX;
        const dy = ly - selectDrag.startY;
        if (Math.hypot(dx, dy) > 1.2) selectDrag.moved = true;
        if (!selectDrag.moved) return;

        if (selectDrag.mode === 'move') {
          const updated = selectDrag.origStrokes.slice();
          selectedIndices.forEach((idx) => {
            const orig = selectDrag.origStrokes[idx];
            if (!orig) return;
            updated[idx] = {
              ...orig,
              points: orig.points.map((pt) => [
                round2(Math.max(0, Math.min(logicalW, pt[0] + dx))),
                round2(Math.max(0, Math.min(logicalH, pt[1] + dy))),
                pt[2]
              ])
            };
          });
          previewStrokes = updated;
          cacheDirty = true;
          scheduleLivePaint();
          return;
        }

        if (selectDrag.mode === 'resize') {
          const ob = selectDrag.origBounds;
          const h = selectDrag.handle;
          const ax = h.includes('e') ? ob.x : ob.x + ob.w;
          const ay = h.includes('s') ? ob.y : ob.y + ob.h;
          const newW = Math.max(18, Math.abs(lx - ax));
          const newH = Math.max(18, Math.abs(ly - ay));
          const sx = newW / Math.max(1, ob.w);
          const sy = newH / Math.max(1, ob.h);
          const swScale = Math.sqrt(sx * sy);
          const signX = h.includes('e') ? 1 : -1;
          const signY = h.includes('s') ? 1 : -1;
          const updated = selectDrag.origStrokes.slice();
          selectedIndices.forEach((idx) => {
            const orig = selectDrag.origStrokes[idx];
            if (!orig) return;
            updated[idx] = {
              ...orig,
              width: Math.max(1, Math.min(36, round2((orig.width || 3.5) * swScale))),
              points: orig.points.map((pt) => [
                round2(Math.max(0, Math.min(logicalW, ax + signX * Math.abs(pt[0] - ax) * sx))),
                round2(Math.max(0, Math.min(logicalH, ay + signY * Math.abs(pt[1] - ay) * sy))),
                pt[2]
              ])
            };
          });
          previewStrokes = updated;
          cacheDirty = true;
          scheduleLivePaint();
          return;
        }
      }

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
            cacheDirty = true;
            rebuildStaticCache(list);
            paintLiveFrame();
          }
          return;
        }

        if (currentStroke && appendCoalescedPoints(e)) {
          scheduleLivePaint();
        }
        return;
      }

      if (e.pointerType === 'touch' && touchPoints.has(e.pointerId)) {
        if (globalActivePens.size > 0 || activePenId !== null) return;
        e.preventDefault();
        touchPoints.set(e.pointerId, { x: e.clientX, y: e.clientY });
        if (touchPoints.size === 1 && lastPan && scrollerEl) {
          if ((Date.now() - lastPenActivityAt) < PALM_GRACE_MS) return; // Palm grace filter
          const dx = e.clientX - lastPan.x;
          const dy = e.clientY - lastPan.y;
          scrollerEl.scrollLeft -= dx;
          scrollerEl.scrollTop -= dy;
          lastPan = { x: e.clientX, y: e.clientY };
        } else if (touchPoints.size === 2 && pinchActive && pinchStartDist > 20 && typeof onSetZoom === 'function') {
          const pts = Array.from(touchPoints.values());
          const curDist = Math.hypot(pts[0].x - pts[1].x, pts[0].y - pts[1].y);
          const midX = (pts[0].x + pts[1].x) / 2;
          const midY = (pts[0].y + pts[1].y) / 2;
          if (lastPan && scrollerEl) {
            scrollerEl.scrollLeft -= (midX - lastPan.x);
            scrollerEl.scrollTop -= (midY - lastPan.y);
          }
          lastPan = { x: midX, y: midY };
          const nextZ = Math.max(25, Math.min(300, Math.round((pinchStartZoom * (curDist / pinchStartDist)) * 2) / 2));
          onSetZoom(nextZ, { anchorX: midX, anchorY: midY, isGesture: true });
          scheduleSyncResolution(160);
        }
      }
    };

    const finishPointer = (e) => {
      if (selectDrag && (!e || e.pointerId === selectDrag.pointerId)) {
        try { if (e && e.currentTarget && e.currentTarget.releasePointerCapture) e.currentTarget.releasePointerCapture(e.pointerId); } catch (_) {}
        if (e && e.pointerType === 'pen') globalActivePens.delete(e.pointerId);
        const drag = selectDrag;
        selectDrag = null;
        if (drag.mode === 'marquee') {
          const x1 = Math.min(drag.startX, drag.curX);
          const y1 = Math.min(drag.startY, drag.curY);
          const x2 = Math.max(drag.startX, drag.curX);
          const y2 = Math.max(drag.startY, drag.curY);
          if (x2 - x1 > 4 || y2 - y1 > 4) {
            const list = getStrokes();
            const hits = new Set();
            list.forEach((st, i) => { if (strokeIntersectsRect(st, x1, y1, x2, y2)) hits.add(i); });
            selectedIndices = hits;
          }
          paintLiveFrame();
        } else if ((drag.mode === 'move' || drag.mode === 'resize') && drag.moved && previewStrokes) {
          const committed = previewStrokes;
          previewStrokes = null;
          setStrokes(committed);
          cacheDirty = true;
          rebuildStaticCache(committed);
          paintLiveFrame();
        } else {
          previewStrokes = null;
          paintLiveFrame();
        }
        return;
      }

      if (e && touchPoints.has(e.pointerId)) {
        touchPoints.delete(e.pointerId);
        if (touchPoints.size === 1) {
          const remaining = Array.from(touchPoints.values())[0];
          lastPan = { x: remaining.x, y: remaining.y };
          pinchStartDist = 0;
          if (pinchActive && typeof onSetZoom === 'function') {
            pinchActive = false;
            onSetZoom(Math.round(getZoom()), { isGestureEnd: true });
            scheduleSyncResolution(60);
          }
        } else if (touchPoints.size === 0) {
          lastPan = null;
          pinchStartDist = 0;
          if (pinchActive && typeof onSetZoom === 'function') {
            pinchActive = false;
            onSetZoom(Math.round(getZoom()), { isGestureEnd: true });
            scheduleSyncResolution(60);
          }
        }
        try { if (e.currentTarget && e.currentTarget.releasePointerCapture) e.currentTarget.releasePointerCapture(e.pointerId); } catch (_) {}
      }

      if (activePenId === null || (e && e.pointerId !== activePenId)) return;
      try { if (e && e.currentTarget && e.currentTarget.releasePointerCapture) e.currentTarget.releasePointerCapture(e.pointerId); } catch (_) {}
      globalActivePens.delete(activePenId);
      activePenId = null;
      predictedPts = null;

      if (renderRaf) {
        cancelAnimationFrame(renderRaf);
        renderRaf = 0;
      }

      if (currentStroke) {
        const finalStroke = currentStroke;
        const next = (baseStrokesCache || getStrokes()).concat([finalStroke]);
        currentStroke = null;
        baseStrokesCache = null;
        // Incrementally stamp final stroke into staticCache for instant commit
        const sctx = staticCache.getContext('2d');
        applyLogicalTransform(sctx, staticCache, logicalW, logicalH);
        drawSingleStroke(sctx, finalStroke);
        setStrokes(next);
        paintLiveFrame();
      } else if (erasedDuringDrag) {
        erasedDuringDrag = false;
      }
    };

    canvas.addEventListener('pointerenter', onPenProximity);
    canvas.addEventListener('pointerdown', onCanvasPointerDown, { passive: false });
    canvas.addEventListener('pointermove', onCanvasPointerMove, { passive: false });
    canvas.addEventListener('pointerup', finishPointer);
    canvas.addEventListener('pointercancel', finishPointer);
    canvas.addEventListener('lostpointercapture', finishPointer);
    canvas.addEventListener('contextmenu', onContextMenu);

    return {
      redraw: () => {
        syncInteractivity();
        cacheDirty = true;
        syncResolution(false);
        if (cacheDirty) rebuildStaticCache(previewStrokes || getStrokes());
        paintLiveFrame();
      },
      deleteSelected,
      clearSelection,
      syncResolution: (force) => syncResolution(!!force),
      scheduleSyncResolution: (delay) => scheduleSyncResolution(delay),
      destroy: () => {
        clearTimeout(resolutionTimer);
        if (renderRaf) cancelAnimationFrame(renderRaf);
        if (activePenId !== null) globalActivePens.delete(activePenId);
        activeSurfaces.delete(syncInteractivity);
        surfaceControllers.delete(surfaceCtrl);
        canvas.removeEventListener('pointerenter', onPenProximity);
        canvas.removeEventListener('pointerdown', onCanvasPointerDown);
        canvas.removeEventListener('pointermove', onCanvasPointerMove);
        canvas.removeEventListener('pointerup', finishPointer);
        canvas.removeEventListener('pointercancel', finishPointer);
        canvas.removeEventListener('lostpointercapture', finishPointer);
        canvas.removeEventListener('contextmenu', onContextMenu);
      }
    };
  }

  function renderInkToolbarHtml({ visible, strokeCount, onPrefix }) {
    if (!toolConfig.enabled) return '';
    const isDrawing = toolConfig.tool === 'pen' || toolConfig.tool === 'highlighter';
    const drawIcon = toolConfig.drawSubTool === 'highlighter' ? 'hilite' : 'pen';
    const drawLabel = toolConfig.drawSubTool === 'highlighter' ? 'Dạ quang' : 'Vẽ nét mực';
    return `
      <div class="ink-floating-bar" data-ink-bar="${onPrefix}">
        <span class="ink-badge">${window.icon('inkBadge', 18)}<span>Bút Lenovo</span></span>
        <span class="ink-sep"></span>
        <button type="button" class="ink-pill-btn ${isDrawing ? 'active' : ''}" data-ink-tool="draw" title="Vẽ nét mực / Dạ quang bằng Bút Lenovo">
          ${window.icon(drawIcon, 15)}<span>${drawLabel}</span>
        </button>
        <button type="button" class="ink-pill-btn ${toolConfig.tool === 'eraser' ? 'active' : ''}" data-ink-tool="eraser" title="Tẩy nét mực">
          ${window.icon('eraser', 15)}<span>Tẩy nét</span>
        </button>
        <button type="button" class="ink-pill-btn ${toolConfig.tool === 'select' ? 'active' : ''}" data-ink-tool="select" title="Chọn, kéo thả, phóng to/thu nhỏ hoặc xóa từng nét vẽ">
          ${window.icon('inkSelect', 15)}<span>Chọn / Di chuyển</span>
        </button>
        <button type="button" class="ink-pill-btn" data-ink-style-toggle="1" title="Đổi màu, độ dày nét và tùy chọn chống tì tay">
          <span class="ink-style-chip-dot" style="background:${toolConfig.color};"></span>
          ${window.icon('palette', 15)}<span>${toolConfig.width}px ▾</span>
        </button>
        <span class="ink-sep"></span>
        <button type="button" class="ink-pill-btn" data-ink-undo ${strokeCount ? '' : 'disabled'} title="Hoàn tác nét cuối">${window.icon('undo', 14)}</button>
        <button type="button" class="ink-pill-btn" data-ink-clear ${strokeCount ? '' : 'disabled'} style="color:var(--danger);" title="Xóa toàn bộ mực">${window.icon('trash', 14)}</button>
        <button type="button" class="icon-act" style="width:28px;height:28px;" data-ink-close title="Đóng thanh Bút Lenovo">${window.icon('close', 14)}</button>

        <div class="ink-style-popover" data-ink-style-pop="1">
          <div class="ink-pop-row" style="justify-content:space-between;">
            <span class="ink-pop-label">Loại bút</span>
            <div style="display:flex;gap:5px;">
              <button type="button" class="rbtn-sm ${toolConfig.drawSubTool === 'pen' && isDrawing ? 'active' : ''}" data-ink-sub="pen">${window.icon('pen', 14)} Bút mực</button>
              <button type="button" class="rbtn-sm ${toolConfig.drawSubTool === 'highlighter' && isDrawing ? 'active' : ''}" data-ink-sub="highlighter">${window.icon('hilite', 14)} Dạ quang</button>
            </div>
          </div>
          <div class="ink-pop-row">
            <span class="ink-pop-label" style="width:100%;">Màu mực</span>
            ${INK_COLORS.map((c) => `
              <button type="button" class="ink-dot-btn ${toolConfig.color === c ? 'selected' : ''}" data-ink-col="${c}" style="background:${c};" title="Màu ${c}"></button>
            `).join('')}
          </div>
          <div class="ink-pop-row" style="justify-content:space-between;">
            <span class="ink-pop-label">Độ dày nét</span>
            <select class="rbtn-select" data-ink-width style="height:28px;font-size:12px;">
              ${[1.5, 2, 3.5, 4, 5, 8, 12].map((w) => `<option value="${w}" ${toolConfig.width === w ? 'selected' : ''}>${w}px</option>`).join('')}
            </select>
          </div>
          <div class="ink-palm-pill">🛡 Chống tì tay (Palm Rejection): Đang bật — ngón tay chỉ cuộn/zoom.</div>
          <div class="ink-pop-row" style="gap:10px;font-size:12px;">
            <label style="display:inline-flex;align-items:center;gap:4px;cursor:pointer;" title="Bật khi bạn muốn vẽ bằng chuột thay cho Bút Lenovo">
              <input type="checkbox" data-ink-mouse ${toolConfig.allowMouse ? 'checked' : ''}> Vẽ bằng chuột
            </label>
            <label style="display:inline-flex;align-items:center;gap:4px;cursor:pointer;" title="Hiện hoặc ẩn lớp chú thích viết tay">
              <input type="checkbox" data-ink-vis ${visible ? 'checked' : ''}> Hiện lớp (${strokeCount})
            </label>
            <label style="display:inline-flex;align-items:center;gap:4px;cursor:pointer;" title="Gộp nét viết tay khi xuất ra PDF">
              <input type="checkbox" data-ink-pdf ${toolConfig.exportPdf ? 'checked' : ''}> Xuất kèm PDF
            </label>
          </div>
        </div>
      </div>
    `;
  }

  function bindInkToolbar(rootEl, { getStrokes, setStrokes, isVisible, setVisible, onRefresh }) {
    const bar = rootEl.querySelector('.ink-floating-bar');
    if (!bar) return;
    const pop = bar.querySelector('[data-ink-style-pop]');
    const styleBtn = bar.querySelector('[data-ink-style-toggle]');
    if (styleBtn && pop) {
      styleBtn.onclick = (e) => {
        e.stopPropagation();
        pop.classList.toggle('open');
      };
      bar.addEventListener('pointerdown', (e) => e.stopPropagation());
      const closePop = (e) => {
        if (!bar.isConnected) { document.removeEventListener('pointerdown', closePop); return; }
        if (!bar.contains(e.target)) pop.classList.remove('open');
      };
      document.addEventListener('pointerdown', closePop);
    }

    bar.querySelectorAll('[data-ink-tool]').forEach((b) => {
      b.onclick = () => {
        const nextTool = b.dataset.inkTool;
        if (nextTool === 'draw') {
          toolConfig.tool = toolConfig.drawSubTool || 'pen';
        } else {
          toolConfig.tool = nextTool;
        }
        refreshAllInteractivity();
        onRefresh();
      };
    });
    bar.querySelectorAll('[data-ink-sub]').forEach((b) => {
      b.onclick = () => {
        toolConfig.drawSubTool = b.dataset.inkSub === 'highlighter' ? 'highlighter' : 'pen';
        toolConfig.tool = toolConfig.drawSubTool;
        refreshAllInteractivity();
        onRefresh();
      };
    });
    bar.querySelectorAll('[data-ink-col]').forEach((b) => {
      b.onclick = () => {
        toolConfig.color = b.dataset.inkCol;
        if (toolConfig.tool === 'eraser' || toolConfig.tool === 'select') {
          toolConfig.tool = toolConfig.drawSubTool || 'pen';
        }
        refreshAllInteractivity();
        onRefresh();
      };
    });
    const wSel = bar.querySelector('[data-ink-width]');
    if (wSel) wSel.onchange = () => {
      toolConfig.width = Number(wSel.value) || 3.5;
      if (styleBtn) {
        const lbl = styleBtn.querySelector('span:last-child');
        if (lbl) lbl.textContent = `${toolConfig.width}px ▾`;
      }
    };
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
    attachPinchZoom,
    drawSingleStroke,
    drawStrokesOnCanvas,
    strokesToSvgOverlay,
    renderInkToolbarHtml,
    bindInkToolbar,
    refreshAllInteractivity
  };
})();
