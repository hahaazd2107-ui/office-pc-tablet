/* ============================================================================
   Gehihi Office PC v7.3 — Pro Stylus Studio & Crisp HiDPI Ink Engine
   - 5 Pen Styles (Bút máy, Bút bi, Bút lông, Bút chì, Dạ quang) with
     Pressure Sensitivity, Thickness, Stroke Stabilization & Quick Pen Box
   - 16 Vector Ink Shapes (shared Canvas + infinitely sharp SVG PDF export)
   - Hold-to-Snap Auto-Shape (line, ellipse/circle, triangle, rect)
   - 3-Mode Smart Eraser (Stroke, Partial Pixel Split, Lasso) + Scribble Erase
     + Highlighter-Only + Auto-Deselect Eraser + Single-Snapshot Undo
   - True Freehand Lasso + Rectangle Select + Rotation Handle + Action Bar
     (Recolor, Duplicate, Copy/Paste, Delete) + Per-Surface Undo/Redo (40 steps)
   - Lenovo Pencil Hardware Hooks, Palm Rejection, 2-Finger Undo & 3-Finger Redo
   ============================================================================ */
(function () {
  const LS_PREFS_KEY = 'gehihi_ink_prefs_v1';
  const INK_COLORS = ['#DC2626', '#4F46E5', '#0D9488', '#D97706', '#7E22CE', '#0F172A'];
  const HI_COLORS = ['#FACC15', '#4ADE80', '#38BDF8', '#FB7185', '#C084FC', '#FB923C'];
  const SHAPE_LIST = [
    { id: 'line', label: 'Đường thẳng' },
    { id: 'dashedLine', label: 'Nét đứt' },
    { id: 'arrow', label: 'Mũi tên' },
    { id: 'doubleArrow', label: 'Mũi tên 2 đầu' },
    { id: 'wavyLine', label: 'Sóng' },
    { id: 'angle', label: 'Góc vuông/nhọn' },
    { id: 'rect', label: 'Hình chữ nhật' },
    { id: 'roundRect', label: 'Chữ nhật bo' },
    { id: 'ellipse', label: 'Hình tròn/Elip' },
    { id: 'triangle', label: 'Tam giác' },
    { id: 'rightTriangle', label: 'Tam giác vuông' },
    { id: 'diamond', label: 'Hình thoi' },
    { id: 'parallelogram', label: 'Bình hành' },
    { id: 'trapezoid', label: 'Hình thang' },
    { id: 'star', label: 'Ngôi sao' },
    { id: 'brace', label: 'Dấu ngoặc }' }
  ];
  const DEFAULT_PEN_BOX = [
    { penType: 'ballpoint', tool: 'pen', color: '#0F172A', width: 2.5, label: 'Đen 2.5' },
    { penType: 'fountain', tool: 'pen', color: '#DC2626', width: 3.5, label: 'Đỏ 3.5' },
    { penType: 'ballpoint', tool: 'pen', color: '#2563EB', width: 2.5, label: 'Xanh 2.5' },
    { penType: 'highlighter', tool: 'highlighter', color: '#FACC15', width: 16, opacity: 0.36, label: 'Dạ quang' }
  ];
  const MAX_CANVAS_SIDE = 4096;
  const MAX_CANVAS_AREA = 12000000;
  const MAX_HISTORY = 40;

  const toolConfig = {
    enabled: false,       // Whether Ink Annotation bar & Lenovo Pencil capture are active
    tool: 'pen',          // 'pen' | 'highlighter' | 'shape' | 'eraser' | 'select'
    drawSubTool: 'pen',   // Remembers last drawing tool ('pen' | 'highlighter' | 'shape')
    color: '#DC2626',
    width: 3.5,
    allowMouse: false,
    exportPdf: true,

    // v7.3 Pen settings
    penType: 'fountain',          // 'fountain' | 'ballpoint' | 'marker' | 'pencil'
    pressureSensitivity: 50,      // 0..100
    stabilization: 30,            // 0..100
    holdToSnap: true,

    // v7.3 Highlighter settings
    hiColor: '#FACC15',
    hiWidth: 16,
    hiOpacity: 0.36,
    hiStraightLine: true,

    // v7.3 Shape settings
    shapeType: 'rect',
    shapeWidth: 3,
    shapeColor: '#2563EB',
    shapeFillEnabled: false,
    shapeFillColor: '#2563EB',
    shapeFillSync: true,

    // v7.3 Eraser settings
    eraserMode: 'stroke',         // 'stroke' | 'partial' | 'lasso'
    eraserSize: 18,               // 6..48 logical px
    eraserPressure: false,
    scribbleErase: false,
    eraseHighlighterOnly: false,
    autoDeselectEraser: false,

    // v7.3 Select / Lasso settings
    selectMode: 'lasso',          // 'lasso' | 'rect'
    selectFilter: 'all',          // 'all' | 'pen' | 'highlighter' | 'shape'

    // v7.3 Lenovo Pencil & Touch Gestures
    barrelHoldAction: 'temp_eraser',  // 'temp_eraser' | 'temp_lasso' | 'toggle_eraser' | 'off'
    barrelClickAction: 'toggle_eraser', // 'toggle_eraser' | 'select' | 'undo' | 'highlighter' | 'off'
    doubleClickAction: 'toggle_eraser', // 'toggle_eraser' | 'select' | 'undo' | 'pen_box' | 'off'
    twoFingerUndo: true,
    threeFingerRedo: true,
    palmGraceMs: 320,

    // v7.3 Quick Pen Box
    penBoxVisible: true,
    penBoxCollapsed: false,
    penBox: DEFAULT_PEN_BOX.map((x) => ({ ...x }))
  };

  function loadPrefs() {
    try {
      const raw = localStorage.getItem(LS_PREFS_KEY);
      if (!raw) return;
      const p = JSON.parse(raw);
      if (!p || typeof p !== 'object') return;
      const copyKeys = [
        'penType', 'pressureSensitivity', 'stabilization', 'holdToSnap',
        'hiColor', 'hiWidth', 'hiOpacity', 'hiStraightLine',
        'shapeType', 'shapeWidth', 'shapeColor', 'shapeFillEnabled', 'shapeFillColor', 'shapeFillSync',
        'eraserMode', 'eraserSize', 'eraserPressure', 'scribbleErase', 'eraseHighlighterOnly', 'autoDeselectEraser',
        'selectMode', 'selectFilter',
        'barrelHoldAction', 'barrelClickAction', 'doubleClickAction',
        'twoFingerUndo', 'threeFingerRedo', 'palmGraceMs',
        'penBoxVisible', 'penBoxCollapsed', 'color', 'width', 'exportPdf'
      ];
      copyKeys.forEach((k) => { if (p[k] !== undefined) toolConfig[k] = p[k]; });
      if (Array.isArray(p.penBox) && p.penBox.length) {
        toolConfig.penBox = p.penBox.slice(0, 8).map((x) => ({ ...x }));
      }
    } catch (_) {}
  }

  function savePrefs() {
    try {
      const payload = {
        penType: toolConfig.penType,
        pressureSensitivity: toolConfig.pressureSensitivity,
        stabilization: toolConfig.stabilization,
        holdToSnap: toolConfig.holdToSnap,
        hiColor: toolConfig.hiColor,
        hiWidth: toolConfig.hiWidth,
        hiOpacity: toolConfig.hiOpacity,
        hiStraightLine: toolConfig.hiStraightLine,
        shapeType: toolConfig.shapeType,
        shapeWidth: toolConfig.shapeWidth,
        shapeColor: toolConfig.shapeColor,
        shapeFillEnabled: toolConfig.shapeFillEnabled,
        shapeFillColor: toolConfig.shapeFillColor,
        shapeFillSync: toolConfig.shapeFillSync,
        eraserMode: toolConfig.eraserMode,
        eraserSize: toolConfig.eraserSize,
        eraserPressure: toolConfig.eraserPressure,
        scribbleErase: toolConfig.scribbleErase,
        eraseHighlighterOnly: toolConfig.eraseHighlighterOnly,
        autoDeselectEraser: toolConfig.autoDeselectEraser,
        selectMode: toolConfig.selectMode,
        selectFilter: toolConfig.selectFilter,
        barrelHoldAction: toolConfig.barrelHoldAction,
        barrelClickAction: toolConfig.barrelClickAction,
        doubleClickAction: toolConfig.doubleClickAction,
        twoFingerUndo: toolConfig.twoFingerUndo,
        threeFingerRedo: toolConfig.threeFingerRedo,
        palmGraceMs: toolConfig.palmGraceMs,
        penBoxVisible: toolConfig.penBoxVisible,
        penBoxCollapsed: toolConfig.penBoxCollapsed,
        color: toolConfig.color,
        width: toolConfig.width,
        exportPdf: toolConfig.exportPdf,
        penBox: toolConfig.penBox
      };
      localStorage.setItem(LS_PREFS_KEY, JSON.stringify(payload));
    } catch (_) {}
  }
  loadPrefs();

  const activeSurfaces = new Set();
  const surfaceControllers = new Map(); // surfaceId -> Set<ctrl> (single active per id usually)
  const historyBySurface = new Map();   // surfaceId -> { undo: [], redo: [] }
  const globalActivePens = new Set();
  let lastPenActivityAt = 0;
  let lastActiveSurfaceId = 'default';
  let inkClipboard = [];
  let activeTempToolRestore = null;
  let lastNativeClickAt = 0;
  let singleClickTimer = null;

  function toast(msg) {
    if (window.OfficeApp && window.OfficeApp.toast) window.OfficeApp.toast(msg);
  }

  function cloneStrokes(list) {
    try { return JSON.parse(JSON.stringify(list || [])); } catch (_) { return []; }
  }

  function getHistory(surfaceId) {
    const id = surfaceId || 'default';
    if (!historyBySurface.has(id)) {
      historyBySurface.set(id, { undo: [], redo: [] });
    }
    return historyBySurface.get(id);
  }

  function canUndo(surfaceId) {
    const h = getHistory(surfaceId || lastActiveSurfaceId);
    return h.undo.length > 0;
  }

  function canRedo(surfaceId) {
    const h = getHistory(surfaceId || lastActiveSurfaceId);
    return h.redo.length > 0;
  }

  function syncToolbarUndoRedo(surfaceId) {
    const id = surfaceId || lastActiveSurfaceId;
    const h = getHistory(id);
    const ctrl = getSurfaceCtrl(id);
    const hasStrokes = ctrl ? ctrl.getStrokeCount() > 0 : false;
    document.querySelectorAll('.ink-floating-bar').forEach((bar) => {
      const barId = bar.dataset.inkSurface || bar.dataset.inkBar || 'default';
      if (barId !== id && surfaceId) return;
      const uBtn = bar.querySelector('[data-ink-undo]');
      const rBtn = bar.querySelector('[data-ink-redo]');
      const cBtn = bar.querySelector('[data-ink-clear]');
      if (uBtn) uBtn.disabled = !(h.undo.length > 0 || hasStrokes);
      if (rBtn) rBtn.disabled = h.redo.length === 0;
      if (cBtn) cBtn.disabled = !hasStrokes;
      const visLbl = bar.querySelector('[data-ink-vis]');
      if (visLbl && visLbl.parentElement && visLbl.parentElement.lastChild && ctrl) {
        visLbl.parentElement.lastChild.textContent = ` Hiện lớp (${ctrl.getStrokeCount()})`;
      }
    });
  }

  function pushUndoSnapshot(surfaceId, prevStrokes) {
    const h = getHistory(surfaceId);
    h.undo.push(cloneStrokes(prevStrokes));
    if (h.undo.length > MAX_HISTORY) h.undo.shift();
    h.redo = [];
  }

  function getSurfaceCtrl(surfaceId) {
    const id = surfaceId || lastActiveSurfaceId;
    if (surfaceControllers.has(id)) return surfaceControllers.get(id);
    const all = Array.from(surfaceControllers.values());
    return all.length ? all[all.length - 1] : null;
  }

  function undoSurface(surfaceId) {
    const id = surfaceId || lastActiveSurfaceId;
    const ctrl = getSurfaceCtrl(id);
    if (!ctrl) return false;
    const h = getHistory(id);
    const cur = ctrl.getStrokes();
    if (h.undo.length > 0) {
      h.redo.push(cloneStrokes(cur));
      if (h.redo.length > MAX_HISTORY) h.redo.shift();
      const prev = h.undo.pop();
      ctrl.applyStrokesRaw(prev);
      syncToolbarUndoRedo(id);
      return true;
    }
    // Graceful fallback if user reopened a saved file with existing strokes
    if (cur.length > 0) {
      h.redo.push(cloneStrokes(cur));
      ctrl.applyStrokesRaw(cur.slice(0, -1));
      syncToolbarUndoRedo(id);
      return true;
    }
    return false;
  }

  function redoSurface(surfaceId) {
    const id = surfaceId || lastActiveSurfaceId;
    const ctrl = getSurfaceCtrl(id);
    if (!ctrl) return false;
    const h = getHistory(id);
    if (!h.redo.length) return false;
    h.undo.push(cloneStrokes(ctrl.getStrokes()));
    if (h.undo.length > MAX_HISTORY) h.undo.shift();
    const next = h.redo.pop();
    ctrl.applyStrokesRaw(next);
    syncToolbarUndoRedo(id);
    return true;
  }

  function isPalmBlocked() {
    return globalActivePens.size > 0 || (Date.now() - lastPenActivityAt) < (toolConfig.palmGraceMs || 320);
  }

  function isEraserTargetAllowed(st) {
    if (!toolConfig.eraseHighlighterOnly) return true;
    return st && st.tool === 'highlighter';
  }

  function isSelectFilterAllowed(st) {
    const f = toolConfig.selectFilter || 'all';
    if (f === 'all') return true;
    if (f === 'highlighter') return st.tool === 'highlighter';
    if (f === 'shape') return st.tool === 'shape';
    return st.tool === 'pen' || (!st.tool);
  }

  /* ==================== VECTOR GEOMETRY (SHAPES, BOUNDS, LASSO, ROTATE) ==================== */
  function rotatePt(px, py, cx, cy, rad) {
    if (!rad) return [px, py];
    const cos = Math.cos(rad), sin = Math.sin(rad);
    const dx = px - cx, dy = py - cy;
    return [cx + dx * cos - dy * sin, cy + dx * sin + dy * cos];
  }

  function getShapeGeometry(st) {
    const x1 = st.x1 || 0, y1 = st.y1 || 0, x2 = st.x2 || 0, y2 = st.y2 || 0;
    const minX = Math.min(x1, x2), maxX = Math.max(x1, x2);
    const minY = Math.min(y1, y2), maxY = Math.max(y1, y2);
    const w = Math.max(1, maxX - minX), h = Math.max(1, maxY - minY);
    const cx = (x1 + x2) / 2, cy = (y1 + y2) / 2;
    const rot = st.rotation || 0;
    const type = st.shapeType || 'rect';
    const rp = (x, y) => rotatePt(x, y, cx, cy, rot);

    let subpaths = [];
    if (type === 'ellipse') {
      const rx = w / 2, ry = h / 2;
      const pts = [];
      for (let i = 0; i < 40; i++) {
        const a = (i / 40) * Math.PI * 2;
        pts.push(rp(cx + Math.cos(a) * rx, cy + Math.sin(a) * ry));
      }
      subpaths.push({ pts, closed: true, isEllipse: true, cx, cy, rx, ry, rotation: rot });
    } else if (type === 'line' || type === 'dashedLine') {
      subpaths.push({ pts: [rp(x1, y1), rp(x2, y2)], closed: false, dashed: type === 'dashedLine' });
    } else if (type === 'arrow' || type === 'doubleArrow') {
      const ang = Math.atan2(y2 - y1, x2 - x1);
      const len = Math.hypot(x2 - x1, y2 - y1);
      const hs = Math.max(10, Math.min(24, Math.min(len * 0.35, (st.width || 3) * 4.2)));
      subpaths.push({ pts: [rp(x1, y1), rp(x2, y2)], closed: false });
      subpaths.push({
        pts: [
          rp(x2 - hs * Math.cos(ang - 0.52), y2 - hs * Math.sin(ang - 0.52)),
          rp(x2, y2),
          rp(x2 - hs * Math.cos(ang + 0.52), y2 - hs * Math.sin(ang + 0.52))
        ],
        closed: false,
        noFill: true
      });
      if (type === 'doubleArrow') {
        subpaths.push({
          pts: [
            rp(x1 + hs * Math.cos(ang - 0.52), y1 + hs * Math.sin(ang - 0.52)),
            rp(x1, y1),
            rp(x1 + hs * Math.cos(ang + 0.52), y1 + hs * Math.sin(ang + 0.52))
          ],
          closed: false,
          noFill: true
        });
      }
    } else if (type === 'wavyLine') {
      const len = Math.max(1, Math.hypot(x2 - x1, y2 - y1));
      const ang = Math.atan2(y2 - y1, x2 - x1);
      const nx = -Math.sin(ang), ny = Math.cos(ang);
      const amp = Math.max(5, Math.min(18, len * 0.08));
      const waves = Math.max(2, Math.round(len / 34));
      const steps = waves * 10;
      const pts = [];
      for (let i = 0; i <= steps; i++) {
        const t = i / steps;
        const bx = x1 + (x2 - x1) * t;
        const by = y1 + (y2 - y1) * t;
        const off = Math.sin(t * waves * Math.PI * 2) * amp;
        pts.push(rp(bx + nx * off, by + ny * off));
      }
      subpaths.push({ pts, closed: false, noFill: true });
    } else if (type === 'angle') {
      subpaths.push({ pts: [rp(minX, minY), rp(minX, maxY), rp(maxX, maxY)], closed: false, noFill: true });
    } else if (type === 'roundRect') {
      const r = Math.min(w, h) * 0.22;
      const pts = [];
      const corners = [
        [maxX - r, minY + r, -Math.PI / 2, 0],
        [maxX - r, maxY - r, 0, Math.PI / 2],
        [minX + r, maxY - r, Math.PI / 2, Math.PI],
        [minX + r, minY + r, Math.PI, Math.PI * 1.5]
      ];
      corners.forEach(([ccx, ccy, a0, a1]) => {
        for (let i = 0; i <= 4; i++) {
          const a = a0 + ((a1 - a0) * i) / 4;
          pts.push(rp(ccx + Math.cos(a) * r, ccy + Math.sin(a) * r));
        }
      });
      subpaths.push({ pts, closed: true });
    } else if (type === 'triangle') {
      subpaths.push({ pts: [rp(cx, minY), rp(maxX, maxY), rp(minX, maxY)], closed: true });
    } else if (type === 'rightTriangle') {
      subpaths.push({ pts: [rp(minX, minY), rp(maxX, maxY), rp(minX, maxY)], closed: true });
    } else if (type === 'diamond') {
      subpaths.push({ pts: [rp(cx, minY), rp(maxX, cy), rp(cx, maxY), rp(minX, cy)], closed: true });
    } else if (type === 'parallelogram') {
      const sk = w * 0.22;
      subpaths.push({ pts: [rp(minX + sk, minY), rp(maxX, minY), rp(maxX - sk, maxY), rp(minX, maxY)], closed: true });
    } else if (type === 'trapezoid') {
      const sk = w * 0.2;
      subpaths.push({ pts: [rp(minX + sk, minY), rp(maxX - sk, minY), rp(maxX, maxY), rp(minX, maxY)], closed: true });
    } else if (type === 'star') {
      const outerX = w / 2, outerY = h / 2;
      const innerX = outerX * 0.42, innerY = outerY * 0.42;
      const pts = [];
      for (let i = 0; i < 10; i++) {
        const a = -Math.PI / 2 + (i * Math.PI) / 5;
        const rx = i % 2 === 0 ? outerX : innerX;
        const ry = i % 2 === 0 ? outerY : innerY;
        pts.push(rp(cx + Math.cos(a) * rx, cy + Math.sin(a) * ry));
      }
      subpaths.push({ pts, closed: true });
    } else if (type === 'brace') {
      const xm = minX + w * 0.5;
      const q = Math.min(h * 0.14, 18);
      const pts = [
        rp(minX, minY), rp(xm - w * 0.12, minY),
        rp(xm, minY + q), rp(xm, cy - q),
        rp(maxX, cy),
        rp(xm, cy + q), rp(xm, maxY - q),
        rp(xm - w * 0.12, maxY), rp(minX, maxY)
      ];
      subpaths.push({ pts, closed: false, noFill: true });
    } else {
      // rect
      subpaths.push({ pts: [rp(minX, minY), rp(maxX, minY), rp(maxX, maxY), rp(minX, maxY)], closed: true });
    }

    let bMinX = Infinity, bMinY = Infinity, bMaxX = -Infinity, bMaxY = -Infinity;
    subpaths.forEach((sp) => {
      sp.pts.forEach(([px, py]) => {
        if (px < bMinX) bMinX = px;
        if (py < bMinY) bMinY = py;
        if (px > bMaxX) bMaxX = px;
        if (py > bMaxY) bMaxY = py;
      });
    });
    return { subpaths, bbox: { minX: bMinX, minY: bMinY, maxX: bMaxX, maxY: bMaxY } };
  }

  function getStrokeBounds(st) {
    if (!st) return null;
    if (st.tool === 'shape') {
      const g = getShapeGeometry(st);
      const pad = Math.max(5, (st.width || 3) * 0.9);
      return {
        minX: g.bbox.minX - pad, minY: g.bbox.minY - pad,
        maxX: g.bbox.maxX + pad, maxY: g.bbox.maxY + pad
      };
    }
    const pts = st.points || [];
    if (!pts.length) return null;
    let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    for (let i = 0; i < pts.length; i++) {
      const px = pts[i][0], py = pts[i][1];
      if (px < minX) minX = px;
      if (py < minY) minY = py;
      if (px > maxX) maxX = px;
      if (py > maxY) maxY = py;
    }
    const pad = Math.max(5, (st.width || 3.5) * (st.tool === 'highlighter' ? 1.1 : 0.7));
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

  function pointInPolygon(px, py, poly) {
    let inside = false;
    for (let i = 0, j = poly.length - 1; i < poly.length; j = i++) {
      const xi = poly[i][0], yi = poly[i][1];
      const xj = poly[j][0], yj = poly[j][1];
      const hit = ((yi > py) !== (yj > py)) && (px < ((xj - xi) * (py - yi)) / ((yj - yi) || 1e-9) + xi);
      if (hit) inside = !inside;
    }
    return inside;
  }

  function segmentsIntersect(ax, ay, bx, by, cx, cy, dx, dy) {
    const ccw = (p1x, p1y, p2x, p2y, p3x, p3y) => (p3y - p1y) * (p2x - p1x) > (p2y - p1y) * (p3x - p1x);
    return ccw(ax, ay, cx, cy, dx, dy) !== ccw(bx, by, cx, cy, dx, dy) &&
           ccw(ax, ay, bx, by, cx, cy) !== ccw(ax, ay, bx, by, dx, dy);
  }

  function getStrokeSamplePoints(st) {
    if (st.tool === 'shape') {
      const g = getShapeGeometry(st);
      const out = [];
      g.subpaths.forEach((sp) => {
        sp.pts.forEach((p) => out.push(p));
      });
      return out;
    }
    return st.points || [];
  }

  function strokeIntersectsRect(st, x1, y1, x2, y2) {
    const b = getStrokeBounds(st);
    if (!b || b.maxX < x1 || b.minX > x2 || b.maxY < y1 || b.minY > y2) return false;
    const pts = getStrokeSamplePoints(st);
    for (let i = 0; i < pts.length; i++) {
      if (pts[i][0] >= x1 && pts[i][0] <= x2 && pts[i][1] >= y1 && pts[i][1] <= y2) return true;
    }
    return true;
  }

  function strokeMatchesLasso(st, poly) {
    if (!poly || poly.length < 3) return false;
    let pMinX = Infinity, pMinY = Infinity, pMaxX = -Infinity, pMaxY = -Infinity;
    for (let i = 0; i < poly.length; i++) {
      const [px, py] = poly[i];
      if (px < pMinX) pMinX = px;
      if (py < pMinY) pMinY = py;
      if (px > pMaxX) pMaxX = px;
      if (py > pMaxY) pMaxY = py;
    }
    const b = getStrokeBounds(st);
    if (!b || b.maxX < pMinX || b.minX > pMaxX || b.maxY < pMinY || b.minY > pMaxY) return false;

    const pts = getStrokeSamplePoints(st);
    for (let i = 0; i < pts.length; i++) {
      if (pointInPolygon(pts[i][0], pts[i][1], poly)) return true;
    }
    const cx = (b.minX + b.maxX) / 2, cy = (b.minY + b.maxY) / 2;
    if (pointInPolygon(cx, cy, poly)) return true;

    for (let i = 1; i < pts.length; i++) {
      const ax = pts[i - 1][0], ay = pts[i - 1][1], bx = pts[i][0], by = pts[i][1];
      for (let j = 0; j < poly.length; j++) {
        const p1 = poly[j], p2 = poly[(j + 1) % poly.length];
        if (segmentsIntersect(ax, ay, bx, by, p1[0], p1[1], p2[0], p2[1])) return true;
      }
    }
    return false;
  }

  function distToSegment(px, py, x1, y1, x2, y2) {
    const dx = x2 - x1, dy = y2 - y1;
    const lenSq = dx * dx + dy * dy;
    if (lenSq === 0) return Math.hypot(px - x1, py - y1);
    let t = ((px - x1) * dx + (py - y1) * dy) / lenSq;
    t = Math.max(0, Math.min(1, t));
    return Math.hypot(px - (x1 + t * dx), py - (y1 + t * dy));
  }

  function strokeHitsPoint(stroke, x, y, radius = 14) {
    if (!stroke) return false;
    if (stroke.tool === 'shape') {
      const g = getShapeGeometry(stroke);
      const pad = radius + (stroke.width || 3) * 0.8;
      if (x < g.bbox.minX - pad || x > g.bbox.maxX + pad || y < g.bbox.minY - pad || y > g.bbox.maxY + pad) return false;
      for (let s = 0; s < g.subpaths.length; s++) {
        const sp = g.subpaths[s];
        const pts = sp.pts;
        const count = sp.closed ? pts.length : pts.length - 1;
        for (let i = 0; i < count; i++) {
          const a = pts[i], b = pts[(i + 1) % pts.length];
          if (distToSegment(x, y, a[0], a[1], b[0], b[1]) <= pad) return true;
        }
        if (stroke.fill && sp.closed && !sp.noFill && pointInPolygon(x, y, pts)) return true;
      }
      return false;
    }
    const pts = stroke.points || [];
    if (!pts.length) return false;
    const pad = stroke.tool === 'highlighter' ? (stroke.width || 16) * 0.55 : (stroke.width || 3) * 0.65;
    if (pts.length === 1) return Math.hypot(x - pts[0][0], y - pts[0][1]) <= radius + pad;
    for (let i = 1; i < pts.length; i++) {
      if (distToSegment(x, y, pts[i - 1][0], pts[i - 1][1], pts[i][0], pts[i][1]) <= radius + pad) {
        return true;
      }
    }
    return false;
  }

  function partialEraseStroke(st, lx, ly, radius) {
    if (st.tool === 'shape') {
      return strokeHitsPoint(st, lx, ly, radius) ? [] : [st];
    }
    const pts = st.points || [];
    if (!pts.length) return [];
    const hitR = radius + (st.tool === 'highlighter' ? (st.width || 16) * 0.25 : (st.width || 3) * 0.35);
    // Quick bbox reject
    const b = getStrokeBounds(st);
    if (!b || lx < b.minX - hitR || lx > b.maxX + hitR || ly < b.minY - hitR || ly > b.maxY + hitR) {
      return [st];
    }
    // Subdivide long segments (~4px spacing) so partial erasure feels crisp
    const dense = [pts[0]];
    for (let i = 1; i < pts.length; i++) {
      const a = pts[i - 1], c = pts[i];
      const d = Math.hypot(c[0] - a[0], c[1] - a[1]);
      if (d > 4.5) {
        const steps = Math.min(24, Math.ceil(d / 4));
        for (let k = 1; k < steps; k++) {
          const t = k / steps;
          dense.push([
            Math.round((a[0] + (c[0] - a[0]) * t) * 100) / 100,
            Math.round((a[1] + (c[1] - a[1]) * t) * 100) / 100,
            Math.round(((a[2] || 0.5) + ((c[2] || 0.5) - (a[2] || 0.5)) * t) * 1000) / 1000
          ]);
        }
      }
      dense.push(c);
    }

    const runs = [];
    let curRun = [];
    let anyRemoved = false;
    for (let i = 0; i < dense.length; i++) {
      if (Math.hypot(dense[i][0] - lx, dense[i][1] - ly) <= hitR) {
        anyRemoved = true;
        if (curRun.length >= 2) runs.push(curRun);
        curRun = [];
      } else {
        curRun.push(dense[i]);
      }
    }
    if (curRun.length >= 2) runs.push(curRun);
    if (!anyRemoved) return [st];
    return runs.map((ptsRun) => ({ ...st, points: ptsRun }));
  }

  function isScribbleGesture(st) {
    if (!st || st.tool !== 'pen' || !st.points || st.points.length < 10) return false;
    const pts = st.points;
    let totalLen = 0;
    for (let i = 1; i < pts.length; i++) totalLen += Math.hypot(pts[i][0] - pts[i - 1][0], pts[i][1] - pts[i - 1][1]);
    if (totalLen < 60) return false;
    const b = getStrokeBounds(st);
    const bw = b.maxX - b.minX, bh = b.maxY - b.minY;
    if (Math.hypot(bw, bh) > 340) return false;

    // Resample coarse direction vectors (>= 7px step)
    const dirs = [];
    let anchor = pts[0];
    for (let i = 1; i < pts.length; i++) {
      const dx = pts[i][0] - anchor[0], dy = pts[i][1] - anchor[1];
      const len = Math.hypot(dx, dy);
      if (len >= 7) {
        dirs.push([dx / len, dy / len]);
        anchor = pts[i];
      }
    }
    let reversals = 0;
    for (let i = 1; i < dirs.length; i++) {
      const dot = dirs[i - 1][0] * dirs[i][0] + dirs[i - 1][1] * dirs[i][1];
      if (dot < -0.5) reversals++;
    }
    return reversals >= 3;
  }

  function recognizeAutoShape(pts, isHighlighter) {
    if (!pts || pts.length < 6) return null;
    const first = pts[0], last = pts[pts.length - 1];
    let pathLen = 0;
    let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    for (let i = 0; i < pts.length; i++) {
      const [px, py] = pts[i];
      if (px < minX) minX = px;
      if (py < minY) minY = py;
      if (px > maxX) maxX = px;
      if (py > maxY) maxY = py;
      if (i > 0) pathLen += Math.hypot(px - pts[i - 1][0], py - pts[i - 1][1]);
    }
    if (pathLen < 30) return null;
    const chord = Math.hypot(last[0] - first[0], last[1] - first[1]);
    const bw = Math.max(1, maxX - minX), bh = Math.max(1, maxY - minY);
    const diag = Math.hypot(bw, bh);

    // Line snap (also the only snap mode for Highlighter)
    let maxDev = 0;
    for (let i = 1; i < pts.length - 1; i++) {
      const d = distToSegment(pts[i][0], pts[i][1], first[0], first[1], last[0], last[1]);
      if (d > maxDev) maxDev = d;
    }
    const isLine = isHighlighter || (chord / pathLen > 0.86 && maxDev < Math.max(9, chord * 0.085));
    if (isLine) {
      let ex = last[0], ey = last[1];
      const ang = Math.atan2(ey - first[1], ex - first[0]);
      if (Math.abs(Math.sin(ang)) < 0.105) ey = first[1];
      else if (Math.abs(Math.cos(ang)) < 0.105) ex = first[0];
      return { shapeType: 'line', x1: first[0], y1: first[1], x2: ex, y2: ey };
    }

    // Closed shapes: ellipse/circle, triangle, rect
    const closed = chord < Math.max(36, diag * 0.28);
    if (!closed) return null;

    // Count strong corners along loop for triangle vs rect vs ellipse
    const cx = (minX + maxX) / 2, cy = (minY + maxY) / 2;
    const rx = bw / 2, ry = bh / 2;
    let ellipseErr = 0;
    for (let i = 0; i < pts.length; i++) {
      const norm = Math.hypot((pts[i][0] - cx) / Math.max(1, rx), (pts[i][1] - cy) / Math.max(1, ry));
      ellipseErr += Math.abs(norm - 1);
    }
    ellipseErr /= pts.length;

    // Sample box perimeter fit vs ellipse fit
    let rectErr = 0;
    for (let i = 0; i < pts.length; i++) {
      const dxEdge = Math.min(Math.abs(pts[i][0] - minX), Math.abs(pts[i][0] - maxX));
      const dyEdge = Math.min(Math.abs(pts[i][1] - minY), Math.abs(pts[i][1] - maxY));
      rectErr += Math.min(dxEdge, dyEdge);
    }
    rectErr /= (pts.length * Math.max(1, Math.min(rx, ry)));

    if (ellipseErr < 0.18 && ellipseErr <= rectErr * 1.15) {
      const ratio = rx / Math.max(1, ry);
      if (ratio >= 0.84 && ratio <= 1.19) {
        const r = (rx + ry) / 2;
        return { shapeType: 'ellipse', x1: cx - r, y1: cy - r, x2: cx + r, y2: cy + r };
      }
      return { shapeType: 'ellipse', x1: minX, y1: minY, x2: maxX, y2: maxY };
    }

    // Check triangle by top-vs-bottom horizontal spread
    let topPts = 0, botPts = 0;
    for (let i = 0; i < pts.length; i++) {
      if (pts[i][1] < minY + bh * 0.28) topPts++;
      else if (pts[i][1] > maxY - bh * 0.28) botPts++;
    }
    if (rectErr < 0.24) {
      return { shapeType: 'rect', x1: minX, y1: minY, x2: maxX, y2: maxY };
    }
    if (botPts > topPts * 1.8 || topPts > botPts * 1.8) {
      return { shapeType: 'triangle', x1: minX, y1: minY, x2: maxX, y2: maxY };
    }
    return { shapeType: 'rect', x1: minX, y1: minY, x2: maxX, y2: maxY };
  }

  /* ==================== PEN RIBBON ENGINE (SHARED CANVAS + SVG) ==================== */
  function hasRealPressure(pt) {
    return !!(pt && pt.length >= 3 && typeof pt[2] === 'number' && pt[2] > 0 && pt[2] < 1.0);
  }

  function pointPressure(pt, fallback = 0.5) {
    if (pt && pt.length >= 3 && typeof pt[2] === 'number' && pt[2] > 0) {
      return Math.max(0.08, Math.min(1.0, pt[2]));
    }
    return fallback;
  }

  function smoothPoints(rawPts, factor = 0.32) {
    if (!rawPts || rawPts.length <= 2) return rawPts ? rawPts.slice() : [];
    const out = [rawPts[0]];
    let sx = rawPts[0][0], sy = rawPts[0][1];
    let sp = pointPressure(rawPts[0], 0.5);
    const stab = Math.max(0.05, Math.min(0.75, factor));
    for (let i = 1; i < rawPts.length - 1; i++) {
      const pt = rawPts[i];
      const p = pointPressure(pt, sp);
      const dist = Math.hypot(pt[0] - sx, pt[1] - sy);
      const t = dist > 20 ? Math.max(0.35, 1 - stab * 0.65) : Math.max(0.22, 1 - stab);
      sx = sx + (pt[0] - sx) * t;
      sy = sy + (pt[1] - sy) * t;
      sp = sp + (p - sp) * 0.42;
      out.push([sx, sy, sp]);
    }
    out.push(rawPts[rawPts.length - 1]);
    return out;
  }

  function buildPenOutlinePoints(rawPts, baseW, opts = {}) {
    if (!rawPts || rawPts.length < 2) return null;
    const penType = opts.penType || 'fountain';
    const stab = opts.stabilization !== undefined ? opts.stabilization : 30;
    const pSens = opts.pressureSensitivity !== undefined ? opts.pressureSensitivity : 50;
    const smoothFactor = 0.06 + (Math.max(0, Math.min(100, stab)) / 100) * 0.64;

    const pts = smoothPoints(rawPts, smoothFactor);
    const clean = [pts[0]];
    for (let i = 1; i < pts.length; i++) {
      if (Math.hypot(pts[i][0] - clean[clean.length - 1][0], pts[i][1] - clean[clean.length - 1][1]) >= 0.3) {
        clean.push(pts[i]);
      }
    }
    if (clean.length < 2) return null;

    let minP = 1, maxP = 0;
    for (let i = 0; i < clean.length; i++) {
      const pv = pointPressure(clean[i], 0.5);
      if (pv < minP) minP = pv;
      if (pv > maxP) maxP = pv;
    }
    const useHwPressure = pSens > 0 && (maxP - minP) > 0.04 && clean.some(hasRealPressure);
    const sensNorm = Math.max(0, Math.min(1, pSens / 100));

    let typeAmp = 1.0, widthMult = 1.0, taperScale = 1.0;
    if (penType === 'ballpoint') { typeAmp = 0.32; widthMult = 0.92; taperScale = 0.25; }
    else if (penType === 'marker') { typeAmp = 0.55; widthMult = 1.45; taperScale = 0.35; }
    else if (penType === 'pencil') { typeAmp = 0.5; widthMult = 0.85; taperScale = 0.55; }

    const effW = baseW * widthMult;
    const dists = [0];
    let totalLen = 0;
    for (let i = 1; i < clean.length; i++) {
      totalLen += Math.hypot(clean[i][0] - clean[i - 1][0], clean[i][1] - clean[i - 1][1]);
      dists.push(totalLen);
    }
    const taperLen = Math.min(Math.max(effW * 2.4, 8), totalLen * 0.28) * taperScale;

    const left = [], right = [];
    let prevRadius = effW * 0.48;
    let lastNx = 0, lastNy = -1;

    for (let i = 0; i < clean.length; i++) {
      const cur = clean[i];
      const prev = i > 0 ? clean[i - 1] : cur;
      const next = i < clean.length - 1 ? clean[i + 1] : cur;
      let tx = next[0] - prev[0], ty = next[1] - prev[1];
      const tLen = Math.hypot(tx, ty);
      let nx, ny;
      if (tLen < 0.0001) { nx = lastNx; ny = lastNy; }
      else {
        nx = -ty / tLen; ny = tx / tLen;
        if (i > 0 && (nx * lastNx + ny * lastNy) < 0.15) {
          const bx = lastNx + nx, by = lastNy + ny;
          const bLen = Math.hypot(bx, by);
          if (bLen > 0.05) { nx = bx / bLen; ny = by / bLen; }
        }
        lastNx = nx; lastNy = ny;
      }

      let factor = 1.0;
      if (useHwPressure) {
        const p = pointPressure(cur, 0.5);
        const swell = (Math.pow(p, 0.85) - 0.5) * 1.45 * sensNorm * typeAmp;
        factor = Math.max(0.32, Math.min(1.62, 1.0 + swell));
      } else if (penType === 'fountain') {
        const seg = i > 0 ? Math.hypot(cur[0] - prev[0], cur[1] - prev[1]) : 3;
        const speedNorm = Math.max(0, Math.min(1, (seg - 1.5) / 22));
        factor = 1.06 - speedNorm * 0.28 * sensNorm;
      }

      if (taperLen > 2) {
        const dStart = dists[i], dEnd = totalLen - dists[i];
        if (dStart < taperLen) factor *= (0.76 + 0.24 * Math.sin(((dStart / taperLen) * Math.PI) / 2));
        if (dEnd < taperLen) factor *= (0.64 + 0.36 * Math.sin(((dEnd / taperLen) * Math.PI) / 2));
      }

      const targetR = Math.max(0.42, (effW * factor) / 2);
      const r = i === 0 ? targetR : (prevRadius * 0.48 + targetR * 0.52);
      prevRadius = r;
      left.push([cur[0] + nx * r, cur[1] + ny * r]);
      right.push([cur[0] - nx * r, cur[1] - ny * r]);
    }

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

    return left.concat(
      buildCap(clean[clean.length - 1], left[left.length - 1], right[right.length - 1], 5),
      right.reverse(),
      buildCap(clean[0], right[right.length - 1], left[0], 5)
    );
  }

  function traceClosedSmoothPath(ctx, poly) {
    if (!poly || poly.length < 3) return;
    const len = poly.length;
    ctx.beginPath();
    ctx.moveTo((poly[len - 1][0] + poly[0][0]) / 2, (poly[len - 1][1] + poly[0][1]) / 2);
    for (let i = 0; i < len; i++) {
      const p = poly[i], next = poly[(i + 1) % len];
      ctx.quadraticCurveTo(p[0], p[1], (p[0] + next[0]) / 2, (p[1] + next[1]) / 2);
    }
    ctx.closePath();
  }

  function closedPolygonToSvgD(poly) {
    if (!poly || poly.length < 3) return '';
    const len = poly.length;
    const f = (n) => (Math.round(n * 100) / 100).toString();
    let d = `M${f((poly[len - 1][0] + poly[0][0]) / 2)} ${f((poly[len - 1][1] + poly[0][1]) / 2)}`;
    for (let i = 0; i < len; i++) {
      const p = poly[i], next = poly[(i + 1) % len];
      d += ` Q${f(p[0])} ${f(p[1])} ${f((p[0] + next[0]) / 2)} ${f((p[1] + next[1]) / 2)}`;
    }
    return d + ' Z';
  }

  function drawSingleStroke(ctx, st) {
    if (!st) return;
    ctx.save();
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';

    if (st.tool === 'shape') {
      const g = getShapeGeometry(st);
      const sw = st.width || 3;
      const strokeColor = st.color || '#2563EB';
      ctx.strokeStyle = strokeColor;
      ctx.lineWidth = sw;
      g.subpaths.forEach((sp) => {
        if (!sp.pts || sp.pts.length < 2) return;
        ctx.save();
        if (sp.dashed) ctx.setLineDash([Math.max(6, sw * 2.4), Math.max(4, sw * 1.6)]);
        ctx.beginPath();
        ctx.moveTo(sp.pts[0][0], sp.pts[0][1]);
        for (let i = 1; i < sp.pts.length; i++) ctx.lineTo(sp.pts[i][0], sp.pts[i][1]);
        if (sp.closed) ctx.closePath();
        if (sp.closed && st.fill && !sp.noFill) {
          ctx.fillStyle = st.fill;
          ctx.globalAlpha = st.fillOpacity !== undefined ? st.fillOpacity : 0.24;
          ctx.fill();
          ctx.globalAlpha = 1;
        }
        ctx.stroke();
        ctx.restore();
      });
      ctx.restore();
      return;
    }

    const pts = st.points;
    if (!pts || !pts.length) { ctx.restore(); return; }

    const color = st.color || '#DC2626';
    const isHi = st.tool === 'highlighter';
    const penType = st.penType || 'fountain';
    const baseW = isHi ? Math.max(8, st.width || 16) : (st.width || 3.5);

    ctx.strokeStyle = color;
    ctx.fillStyle = color;

    if (isHi) {
      ctx.globalCompositeOperation = 'multiply';
      ctx.globalAlpha = st.opacity !== undefined ? st.opacity : 0.36;
      if (pts.length === 1) {
        ctx.beginPath(); ctx.arc(pts[0][0], pts[0][1], baseW / 2, 0, Math.PI * 2); ctx.fill();
      } else {
        ctx.lineWidth = baseW;
        ctx.beginPath();
        ctx.moveTo(pts[0][0], pts[0][1]);
        for (let i = 1; i < pts.length - 1; i++) {
          ctx.quadraticCurveTo(pts[i][0], pts[i][1], (pts[i][0] + pts[i + 1][0]) / 2, (pts[i][1] + pts[i + 1][1]) / 2);
        }
        ctx.lineTo(pts[pts.length - 1][0], pts[pts.length - 1][1]);
        ctx.stroke();
      }
      ctx.restore();
      return;
    }

    const alpha = penType === 'pencil' ? 0.68 : penType === 'marker' ? 0.90 : 0.98;
    ctx.globalAlpha = alpha;
    if (pts.length === 1) {
      const p = pointPressure(pts[0], 0.5);
      const r = Math.max(0.9, (baseW * (0.72 + p * 0.5)) / 2);
      ctx.beginPath(); ctx.arc(pts[0][0], pts[0][1], r, 0, Math.PI * 2); ctx.fill();
      ctx.restore();
      return;
    }

    const poly = buildPenOutlinePoints(pts, baseW, {
      penType,
      pressureSensitivity: st.pressureSensitivity !== undefined ? st.pressureSensitivity : 50,
      stabilization: st.stabilization !== undefined ? st.stabilization : 30
    });
    if (poly && poly.length >= 3) {
      traceClosedSmoothPath(ctx, poly);
      ctx.fill();
      if (penType === 'pencil') {
        // Subtle graphite tooth pass for realistic pencil texture
        ctx.globalAlpha = 0.24;
        ctx.lineWidth = Math.max(0.8, baseW * 0.35);
        ctx.setLineDash([2, 2.5]);
        ctx.beginPath();
        ctx.moveTo(pts[0][0] + 0.5, pts[0][1] + 0.5);
        for (let i = 1; i < pts.length; i++) ctx.lineTo(pts[i][0] + 0.5, pts[i][1] + 0.5);
        ctx.stroke();
      }
    } else {
      ctx.lineWidth = baseW;
      ctx.beginPath(); ctx.moveTo(pts[0][0], pts[0][1]); ctx.lineTo(pts[pts.length - 1][0], pts[pts.length - 1][1]); ctx.stroke();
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
    for (let i = 0; i < strokes.length; i++) drawSingleStroke(ctx, strokes[i]);
  }

  function computeHiDpiSize(canvas, logicalW, logicalH) {
    const dpr = Math.max(1, Math.min(window.devicePixelRatio || 1, 2.5));
    const rect = canvas.getBoundingClientRect();
    const dispW = rect.width > 40 ? rect.width : logicalW;
    const dispH = rect.height > 40 ? rect.height : logicalH;
    const targetW = Math.max(Math.round(logicalW * 1.5), Math.round(dispW * dpr));
    const targetH = Math.max(Math.round(logicalH * 1.5), Math.round(dispH * dpr));
    const scale = Math.min(
      targetW / Math.max(1, logicalW),
      targetH / Math.max(1, logicalH),
      MAX_CANVAS_SIDE / Math.max(1, logicalW),
      MAX_CANVAS_SIDE / Math.max(1, logicalH),
      Math.sqrt(MAX_CANVAS_AREA / Math.max(1, logicalW * logicalH))
    );
    return { w: Math.max(1, Math.round(logicalW * scale)), h: Math.max(1, Math.round(logicalH * scale)), scale };
  }

  function strokesToSvgOverlay(strokes, logicalW, logicalH) {
    if (!toolConfig.exportPdf || !Array.isArray(strokes) || !strokes.length) return '';
    const f = (n) => (Math.round(n * 100) / 100).toString();
    const shapes = strokes.map((st) => {
      if (!st) return '';
      if (st.tool === 'shape') {
        const g = getShapeGeometry(st);
        const sw = st.width || 3;
        const sc = st.color || '#2563EB';
        const fo = st.fillOpacity !== undefined ? st.fillOpacity : 0.24;
        return g.subpaths.map((sp) => {
          if (!sp.pts || sp.pts.length < 2) return '';
          let d = `M${f(sp.pts[0][0])} ${f(sp.pts[0][1])}`;
          for (let i = 1; i < sp.pts.length; i++) d += ` L${f(sp.pts[i][0])} ${f(sp.pts[i][1])}`;
          if (sp.closed) d += ' Z';
          const fillAttr = (sp.closed && st.fill && !sp.noFill) ? `fill="${st.fill}" fill-opacity="${fo}"` : 'fill="none"';
          const dashAttr = sp.dashed ? `stroke-dasharray="${f(Math.max(6, sw * 2.4))} ${f(Math.max(4, sw * 1.6))}"` : '';
          return `<path d="${d}" ${fillAttr} stroke="${sc}" stroke-width="${f(sw)}" stroke-linecap="round" stroke-linejoin="round" ${dashAttr}/>`;
        }).join('');
      }
      const pts = st.points;
      if (!pts || !pts.length) return '';
      const color = st.color || '#DC2626';
      const isHi = st.tool === 'highlighter';
      const penType = st.penType || 'fountain';
      const baseW = isHi ? Math.max(8, st.width || 16) : (st.width || 3.5);
      const hiAlpha = st.opacity !== undefined ? st.opacity : 0.36;

      if (isHi) {
        if (pts.length === 1) {
          return `<circle cx="${f(pts[0][0])}" cy="${f(pts[0][1])}" r="${f(baseW / 2)}" fill="${color}" fill-opacity="${hiAlpha}" style="mix-blend-mode:multiply;"/>`;
        }
        let d = `M${f(pts[0][0])} ${f(pts[0][1])}`;
        for (let i = 1; i < pts.length - 1; i++) {
          d += ` Q${f(pts[i][0])} ${f(pts[i][1])} ${f((pts[i][0] + pts[i + 1][0]) / 2)} ${f((pts[i][1] + pts[i + 1][1]) / 2)}`;
        }
        const last = pts[pts.length - 1];
        d += ` L${f(last[0])} ${f(last[1])}`;
        return `<path d="${d}" fill="none" stroke="${color}" stroke-width="${f(baseW)}" stroke-opacity="${hiAlpha}" stroke-linecap="round" stroke-linejoin="round" style="mix-blend-mode:multiply;"/>`;
      }

      const alpha = penType === 'pencil' ? 0.68 : penType === 'marker' ? 0.90 : 0.98;
      if (pts.length === 1) {
        const r = Math.max(0.9, (baseW * (0.72 + pointPressure(pts[0], 0.5) * 0.5)) / 2);
        return `<circle cx="${f(pts[0][0])}" cy="${f(pts[0][1])}" r="${f(r)}" fill="${color}" fill-opacity="${alpha}"/>`;
      }
      const poly = buildPenOutlinePoints(pts, baseW, {
        penType,
        pressureSensitivity: st.pressureSensitivity !== undefined ? st.pressureSensitivity : 50,
        stabilization: st.stabilization !== undefined ? st.stabilization : 30
      });
      if (poly && poly.length >= 3) {
        let out = `<path d="${closedPolygonToSvgD(poly)}" fill="${color}" fill-opacity="${alpha}" stroke="none"/>`;
        if (penType === 'pencil') {
          let gd = `M${f(pts[0][0] + 0.5)} ${f(pts[0][1] + 0.5)}`;
          for (let i = 1; i < pts.length; i++) gd += ` L${f(pts[i][0] + 0.5)} ${f(pts[i][1] + 0.5)}`;
          out += `<path d="${gd}" fill="none" stroke="${color}" stroke-opacity="0.24" stroke-width="${f(Math.max(0.8, baseW * 0.35))}" stroke-dasharray="2 2.5" stroke-linecap="round"/>`;
        }
        return out;
      }
      const last = pts[pts.length - 1];
      return `<path d="M${f(pts[0][0])} ${f(pts[0][1])} L${f(last[0])} ${f(last[1])}" fill="none" stroke="${color}" stroke-width="${f(baseW)}" stroke-opacity="${alpha}" stroke-linecap="round"/>`;
    }).join('');
    if (!shapes) return '';
    return `<svg xmlns="http://www.w3.org/2000/svg" class="ink-print-svg" viewBox="0 0 ${logicalW} ${logicalH}" preserveAspectRatio="none" overflow="visible" style="position:absolute;left:0;top:0;width:100%;height:100%;pointer-events:none;z-index:99;">${shapes}</svg>`;
  }

  function refreshAllInteractivity() {
    activeSurfaces.forEach((fn) => { try { fn(); } catch (_) {} });
  }

  /* ==================== iPAD-STYLE 2-FINGER PINCH ZOOM ==================== */
  function attachPinchZoom({ scrollerEl, getZoom, onSetZoom, onZoomHud }) {
    if (!scrollerEl || typeof getZoom !== 'function' || typeof onSetZoom !== 'function') return;
    if (scrollerEl._pinchZoomState) {
      scrollerEl._pinchZoomState.getZoom = getZoom;
      scrollerEl._pinchZoomState.onSetZoom = onSetZoom;
      scrollerEl._pinchZoomState.onZoomHud = onZoomHud;
      return;
    }
    const state = {
      getZoom, onSetZoom, onZoomHud,
      touches: new Map(), startDist: 0, startZoom: 100,
      lastMidX: 0, lastMidY: 0, active: false, rafId: 0,
      pendingZoom: null, pendingMidX: 0, pendingMidY: 0, pendingDx: 0, pendingDy: 0
    };
    scrollerEl._pinchZoomState = state;
    const flushPinch = () => {
      state.rafId = 0;
      if (!state.active || state.pendingZoom == null) return;
      const dx = state.pendingDx, dy = state.pendingDy;
      state.pendingDx = 0; state.pendingDy = 0;
      if (dx || dy) { scrollerEl.scrollLeft -= dx; scrollerEl.scrollTop -= dy; }
      state.onSetZoom(state.pendingZoom, { anchorX: state.pendingMidX, anchorY: state.pendingMidY, isGesture: true });
      if (state.onZoomHud) state.onZoomHud(state.pendingZoom);
    };
    scrollerEl.addEventListener('pointerdown', (e) => {
      if (e.pointerType !== 'touch' || globalActivePens.size > 0) return;
      state.touches.set(e.pointerId, { x: e.clientX, y: e.clientY });
      if (state.touches.size === 2) {
        const pts = Array.from(state.touches.values());
        state.startDist = Math.hypot(pts[0].x - pts[1].x, pts[0].y - pts[1].y);
        state.startZoom = state.getZoom();
        state.lastMidX = (pts[0].x + pts[1].x) / 2;
        state.lastMidY = (pts[0].y + pts[1].y) / 2;
        state.active = state.startDist > 20;
        if (state.active) scrollerEl.classList.add('is-pinching');
      }
    }, { passive: true });
    scrollerEl.addEventListener('pointermove', (e) => {
      if (e.pointerType !== 'touch' || !state.touches.has(e.pointerId)) return;
      if (globalActivePens.size > 0) {
        state.touches.clear(); state.active = false; scrollerEl.classList.remove('is-pinching'); return;
      }
      state.touches.set(e.pointerId, { x: e.clientX, y: e.clientY });
      if (state.touches.size === 2 && state.active && state.startDist > 20) {
        const pts = Array.from(state.touches.values());
        const curDist = Math.hypot(pts[0].x - pts[1].x, pts[0].y - pts[1].y);
        const midX = (pts[0].x + pts[1].x) / 2, midY = (pts[0].y + pts[1].y) / 2;
        state.pendingDx += midX - state.lastMidX;
        state.pendingDy += midY - state.lastMidY;
        state.lastMidX = midX; state.lastMidY = midY;
        const rawZoom = state.startZoom * (curDist / state.startDist);
        state.pendingZoom = Math.max(25, Math.min(300, Math.round(rawZoom * 2) / 2));
        state.pendingMidX = midX; state.pendingMidY = midY;
        if (!state.rafId) state.rafId = requestAnimationFrame(flushPinch);
      }
    }, { passive: true });
    const endTouch = (e) => {
      state.touches.delete(e.pointerId);
      if (state.touches.size < 2 && state.active) {
        state.active = false; state.startDist = 0;
        scrollerEl.classList.remove('is-pinching');
        if (state.rafId) { cancelAnimationFrame(state.rafId); state.rafId = 0; }
        if (state.pendingZoom != null) {
          const finalZ = Math.max(25, Math.min(300, Math.round(state.pendingZoom)));
          state.pendingZoom = null;
          state.onSetZoom(finalZ, { anchorX: state.pendingMidX, anchorY: state.pendingMidY, isGestureEnd: true });
        }
      }
    };
    scrollerEl.addEventListener('pointerup', endTouch, { passive: true });
    scrollerEl.addEventListener('pointercancel', endTouch, { passive: true });
    scrollerEl.addEventListener('touchmove', (e) => { if (e.touches && e.touches.length >= 2) e.preventDefault(); }, { passive: false });
  }

  /* ==================== GLOBAL KEYBOARD SHORTCUTS (SELECT MODE) ==================== */
  document.addEventListener('keydown', (e) => {
    if (!toolConfig.enabled) return;
    const tag = (e.target && e.target.tagName) || '';
    if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || (e.target && e.target.isContentEditable)) return;
    const ctrl = getSurfaceCtrl(lastActiveSurfaceId);
    if (!ctrl) return;
    const mod = e.ctrlKey || e.metaKey;
    if (toolConfig.tool === 'select') {
      if (e.key === 'Delete' || e.key === 'Backspace') {
        if (ctrl.deleteSelected && ctrl.deleteSelected()) { e.preventDefault(); e.stopPropagation(); }
      } else if (e.key === 'Escape') {
        if (ctrl.clearSelection) ctrl.clearSelection();
      } else if (mod && (e.key === 'c' || e.key === 'C')) {
        if (ctrl.copySelected && ctrl.copySelected()) { e.preventDefault(); e.stopPropagation(); }
      } else if (mod && (e.key === 'd' || e.key === 'D')) {
        if (ctrl.duplicateSelected && ctrl.duplicateSelected()) { e.preventDefault(); e.stopPropagation(); }
      } else if (mod && (e.key === 'v' || e.key === 'V') && inkClipboard.length > 0) {
        if (ctrl.pasteClipboard && ctrl.pasteClipboard()) { e.preventDefault(); e.stopPropagation(); }
      }
    }
  });

  /* ==================== ATTACH SURFACE ==================== */
  function attachSurface({ hostEl, scrollerEl, logicalW, logicalH, getStrokes, setStrokes, isVisible, getZoom, onSetZoom, surfaceId, onRefreshToolbar }) {
    if (!hostEl) return null;
    const sid = surfaceId || hostEl.dataset.inkSurfaceId || 'default';
    hostEl.dataset.inkSurfaceId = sid;
    lastActiveSurfaceId = sid;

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

    const staticCache = document.createElement('canvas');
    let cacheDirty = true;
    let currentStroke = null;
    let predictedPts = null;
    let activePenId = null;
    let baseStrokesCache = null;
    let renderRaf = 0;
    let resolutionTimer = 0;
    let snapTimer = 0;
    let snapAnchor = null;
    let snappedActive = false;
    let eraserCursor = null;
    let eraserWorkingList = null;
    let eraserSnapshotOrig = null;
    let eraserChanged = false;
    let lassoErasePts = null;
    let tempToolRestoreLocal = null;

    // Select / Lasso / Rotate / Resize / Move state
    let selectedIndices = new Set();
    let selectDrag = null;
    let previewStrokes = null;
    let actionBarEl = null;

    const removeActionBar = () => {
      if (actionBarEl) { actionBarEl.remove(); actionBarEl = null; }
    };

    const getDisplayScale = () => {
      const r = canvas.getBoundingClientRect();
      return r.width > 40 ? r.width / Math.max(1, logicalW) : 1;
    };

    const getDeleteBadgePos = (b) => ({
      x: Math.max(14, Math.min(logicalW - 14, b.x + b.w + 10)),
      y: Math.max(14, Math.min(logicalH - 14, b.y - 10))
    });

    const getRotateHandlePos = (b) => {
      const inv = 1 / Math.max(0.35, Math.min(2.5, getDisplayScale()));
      return { x: b.x + b.w / 2, y: Math.max(12, b.y - 26 * inv) };
    };

    const hitTestSelectionControl = (lx, ly, b) => {
      const dispScale = getDisplayScale();
      const hitR = Math.max(12, 16 / Math.max(0.25, dispScale));
      const del = getDeleteBadgePos(b);
      if (Math.hypot(lx - del.x, ly - del.y) <= hitR) return 'del';
      const rot = getRotateHandlePos(b);
      if (Math.hypot(lx - rot.x, ly - rot.y) <= hitR) return 'rot';
      const corners = [
        ['nw', b.x, b.y], ['ne', b.x + b.w, b.y],
        ['se', b.x + b.w, b.y + b.h], ['sw', b.x, b.y + b.h]
      ];
      for (let i = 0; i < corners.length; i++) {
        if (Math.hypot(lx - corners[i][1], ly - corners[i][2]) <= hitR) return corners[i][0];
      }
      if (lx >= b.x - 6 && lx <= b.x + b.w + 6 && ly >= b.y - 6 && ly <= b.y + b.h + 6) return 'body';
      return null;
    };

    const commitWithHistory = (prevList, nextList) => {
      pushUndoSnapshot(sid, prevList);
      setStrokes(nextList);
      syncToolbarUndoRedo(sid);
    };

    const syncActionBar = () => {
      if (!toolConfig.enabled || toolConfig.tool !== 'select' || !selectedIndices.size || selectDrag) {
        removeActionBar();
        return;
      }
      const list = getStrokes();
      const b = getSelectionBounds(list, selectedIndices);
      if (!b) { removeActionBar(); return; }
      if (!actionBarEl) {
        actionBarEl = document.createElement('div');
        actionBarEl.className = 'ink-sel-action-bar';
        actionBarEl.innerHTML = `
          ${INK_COLORS.map((c) => `<button type="button" class="ink-sel-dot" data-sel-color="${c}" style="background:${c};" title="Đổi màu nét đã chọn"></button>`).join('')}
          <span class="ink-sep" style="height:16px;"></span>
          <button type="button" class="ink-sel-btn" data-sel-act="dup" title="Nhân bản">${window.icon('duplicate', 15)}</button>
          <button type="button" class="ink-sel-btn" data-sel-act="copy" title="Sao chép">${window.icon('copy', 15)}</button>
          <button type="button" class="ink-sel-btn danger" data-sel-act="del" title="Xóa">${window.icon('trash', 15)}</button>
        `;
        actionBarEl.addEventListener('pointerdown', (ev) => ev.stopPropagation());
        actionBarEl.querySelectorAll('[data-sel-color]').forEach((btn) => {
          btn.onclick = (ev) => {
            ev.stopPropagation();
            recolorSelected(btn.dataset.selColor);
          };
        });
        actionBarEl.querySelectorAll('[data-sel-act]').forEach((btn) => {
          btn.onclick = (ev) => {
            ev.stopPropagation();
            const act = btn.dataset.selAct;
            if (act === 'dup') duplicateSelected();
            else if (act === 'copy') copySelected();
            else if (act === 'del') deleteSelected();
          };
        });
        hostEl.appendChild(actionBarEl);
      }
      const dispScale = getDisplayScale();
      const hostW = hostEl.clientWidth || logicalW * dispScale;
      const cxPx = (b.x + b.w / 2) * dispScale;
      const topPx = b.y * dispScale - 76;
      const yPx = topPx > 6 ? topPx : Math.min((hostEl.clientHeight || logicalH * dispScale) - 44, (b.y + b.h) * dispScale + 12);
      const clampedX = Math.max(130, Math.min(Math.max(130, hostW - 130), cxPx));
      actionBarEl.style.left = `${clampedX}px`;
      actionBarEl.style.top = `${yPx}px`;
    };

    const rebuildStaticCache = (strokesList) => {
      staticCache.width = canvas.width;
      staticCache.height = canvas.height;
      const sctx = staticCache.getContext('2d');
      sctx.setTransform(1, 0, 0, 1, 0, 0);
      sctx.clearRect(0, 0, staticCache.width, staticCache.height);
      if (isVisible() && Array.isArray(strokesList) && strokesList.length) {
        applyLogicalTransform(sctx, staticCache, logicalW, logicalH);
        for (let i = 0; i < strokesList.length; i++) drawSingleStroke(sctx, strokesList[i]);
      }
      cacheDirty = false;
    };

    const drawSelectionOverlay = (ctx) => {
      if (!toolConfig.enabled) return;
      const dispScale = getDisplayScale();
      const inv = 1 / Math.max(0.35, Math.min(2.5, dispScale));

      if (lassoErasePts && lassoErasePts.length > 1) {
        ctx.save();
        applyLogicalTransform(ctx, canvas, logicalW, logicalH);
        ctx.beginPath();
        ctx.moveTo(lassoErasePts[0][0], lassoErasePts[0][1]);
        for (let i = 1; i < lassoErasePts.length; i++) ctx.lineTo(lassoErasePts[i][0], lassoErasePts[i][1]);
        ctx.closePath();
        ctx.fillStyle = 'rgba(220, 38, 38, 0.12)';
        ctx.fill();
        ctx.strokeStyle = '#DC2626';
        ctx.lineWidth = Math.max(1.4, 2 * inv);
        ctx.setLineDash([6 * inv, 4 * inv]);
        ctx.stroke();
        ctx.restore();
      }

      if (eraserCursor && toolConfig.tool === 'eraser' && toolConfig.eraserMode !== 'lasso') {
        ctx.save();
        applyLogicalTransform(ctx, canvas, logicalW, logicalH);
        ctx.beginPath();
        ctx.arc(eraserCursor.x, eraserCursor.y, eraserCursor.r, 0, Math.PI * 2);
        ctx.fillStyle = 'rgba(255, 255, 255, 0.25)';
        ctx.fill();
        ctx.strokeStyle = '#475569';
        ctx.lineWidth = Math.max(1.1, 1.5 * inv);
        ctx.setLineDash([3 * inv, 3 * inv]);
        ctx.stroke();
        ctx.restore();
      }

      if (toolConfig.tool !== 'select') return;
      const working = previewStrokes || getStrokes();

      if (selectedIndices.size > 0) {
        const b = getSelectionBounds(working, selectedIndices);
        if (b) {
          ctx.save();
          applyLogicalTransform(ctx, canvas, logicalW, logicalH);
          ctx.fillStyle = 'rgba(37, 99, 235, 0.06)';
          ctx.fillRect(b.x, b.y, b.w, b.h);
          ctx.strokeStyle = '#2563EB';
          ctx.lineWidth = Math.max(1.2, 1.8 * inv);
          ctx.setLineDash([6 * inv, 4 * inv]);
          ctx.strokeRect(b.x, b.y, b.w, b.h);
          ctx.setLineDash([]);

          // Rotation stem & handle
          const rot = getRotateHandlePos(b);
          ctx.beginPath();
          ctx.moveTo(b.x + b.w / 2, b.y);
          ctx.lineTo(rot.x, rot.y);
          ctx.strokeStyle = '#2563EB';
          ctx.lineWidth = Math.max(1.2, 1.6 * inv);
          ctx.stroke();
          ctx.beginPath();
          ctx.arc(rot.x, rot.y, Math.max(5.5, 7.5 * inv), 0, Math.PI * 2);
          ctx.fillStyle = '#FFFFFF';
          ctx.fill();
          ctx.lineWidth = Math.max(1.5, 2 * inv);
          ctx.strokeStyle = '#2563EB';
          ctx.stroke();

          // 4 Corner resize handles
          const hr = Math.max(4.5, 6.5 * inv);
          [[b.x, b.y], [b.x + b.w, b.y], [b.x + b.w, b.y + b.h], [b.x, b.y + b.h]].forEach(([hx, hy]) => {
            ctx.beginPath(); ctx.arc(hx, hy, hr, 0, Math.PI * 2);
            ctx.fillStyle = '#FFFFFF'; ctx.fill();
            ctx.lineWidth = Math.max(1.4, 2 * inv); ctx.strokeStyle = '#2563EB'; ctx.stroke();
          });

          // Red Delete badge
          const del = getDeleteBadgePos(b);
          const dr = Math.max(8, 11 * inv);
          ctx.beginPath(); ctx.arc(del.x, del.y, dr, 0, Math.PI * 2);
          ctx.fillStyle = '#DC2626'; ctx.fill();
          ctx.lineWidth = Math.max(1.4, 2 * inv); ctx.strokeStyle = '#FFFFFF'; ctx.stroke();
          const xr = dr * 0.42;
          ctx.beginPath();
          ctx.moveTo(del.x - xr, del.y - xr); ctx.lineTo(del.x + xr, del.y + xr);
          ctx.moveTo(del.x + xr, del.y - xr); ctx.lineTo(del.x - xr, del.y + xr);
          ctx.lineCap = 'round'; ctx.strokeStyle = '#FFFFFF'; ctx.stroke();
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
      } else if (selectDrag && selectDrag.mode === 'lasso' && selectDrag.poly && selectDrag.poly.length > 1) {
        ctx.save();
        applyLogicalTransform(ctx, canvas, logicalW, logicalH);
        ctx.beginPath();
        ctx.moveTo(selectDrag.poly[0][0], selectDrag.poly[0][1]);
        for (let i = 1; i < selectDrag.poly.length; i++) ctx.lineTo(selectDrag.poly[i][0], selectDrag.poly[i][1]);
        ctx.closePath();
        ctx.fillStyle = 'rgba(37, 99, 235, 0.09)';
        ctx.fill();
        ctx.strokeStyle = '#2563EB';
        ctx.lineWidth = Math.max(1.3, 1.8 * inv);
        ctx.setLineDash([6 * inv, 4 * inv]);
        ctx.stroke();
        ctx.restore();
      }
    };

    const paintLiveFrame = () => {
      renderRaf = 0;
      const ctx = canvas.getContext('2d');
      ctx.setTransform(1, 0, 0, 1, 0, 0);
      ctx.clearRect(0, 0, canvas.width, canvas.height);
      if (!isVisible()) { removeActionBar(); return; }
      if (cacheDirty) {
        rebuildStaticCache(eraserWorkingList || previewStrokes || baseStrokesCache || getStrokes());
      }
      ctx.drawImage(staticCache, 0, 0);
      if (currentStroke) {
        applyLogicalTransform(ctx, canvas, logicalW, logicalH);
        if (currentStroke.tool === 'shape' || !predictedPts || !predictedPts.length) {
          drawSingleStroke(ctx, currentStroke);
        } else {
          drawSingleStroke(ctx, { ...currentStroke, points: currentStroke.points.concat(predictedPts) });
        }
      }
      drawSelectionOverlay(ctx);
      syncActionBar();
    };

    const scheduleLivePaint = () => { if (!renderRaf) renderRaf = requestAnimationFrame(paintLiveFrame); };

    const applyStrokesRaw = (nextList) => {
      setStrokes(nextList);
      selectedIndices.clear();
      selectDrag = null;
      previewStrokes = null;
      eraserWorkingList = null;
      cacheDirty = true;
      rebuildStaticCache(nextList);
      paintLiveFrame();
    };

    const deleteSelected = () => {
      if (!selectedIndices.size) return false;
      const list = getStrokes();
      const filtered = list.filter((_, idx) => !selectedIndices.has(idx));
      selectedIndices.clear();
      selectDrag = null;
      previewStrokes = null;
      commitWithHistory(list, filtered);
      cacheDirty = true;
      rebuildStaticCache(filtered);
      paintLiveFrame();
      return true;
    };

    const recolorSelected = (color) => {
      if (!selectedIndices.size) return false;
      const list = getStrokes();
      const next = list.map((st, idx) => {
        if (!selectedIndices.has(idx)) return st;
        const copy = cloneStrokes(st);
        copy.color = color;
        if (copy.tool === 'shape' && copy.fill && toolConfig.shapeFillSync) copy.fill = color;
        return copy;
      });
      commitWithHistory(list, next);
      cacheDirty = true;
      rebuildStaticCache(next);
      paintLiveFrame();
      return true;
    };

    const shiftStroke = (st, dx, dy) => {
      const c = cloneStrokes(st);
      if (c.tool === 'shape') {
        c.x1 = Math.round((c.x1 + dx) * 100) / 100;
        c.y1 = Math.round((c.y1 + dy) * 100) / 100;
        c.x2 = Math.round((c.x2 + dx) * 100) / 100;
        c.y2 = Math.round((c.y2 + dy) * 100) / 100;
      } else {
        c.points = (c.points || []).map((pt) => [
          round2(Math.max(0, Math.min(logicalW, pt[0] + dx))),
          round2(Math.max(0, Math.min(logicalH, pt[1] + dy))),
          pt[2]
        ]);
      }
      return c;
    };

    const duplicateSelected = () => {
      if (!selectedIndices.size) return false;
      const list = getStrokes();
      const clones = [];
      selectedIndices.forEach((idx) => {
        if (list[idx]) clones.push(shiftStroke(list[idx], 22, 22));
      });
      const next = list.concat(clones);
      const newSel = new Set();
      for (let i = list.length; i < next.length; i++) newSel.add(i);
      commitWithHistory(list, next);
      selectedIndices = newSel;
      cacheDirty = true;
      rebuildStaticCache(next);
      paintLiveFrame();
      toast(`Đã nhân bản ${clones.length} nét vẽ.`);
      return true;
    };

    const copySelected = () => {
      if (!selectedIndices.size) return false;
      const list = getStrokes();
      inkClipboard = [];
      selectedIndices.forEach((idx) => {
        if (list[idx]) inkClipboard.push(cloneStrokes(list[idx]));
      });
      toast(`Đã sao chép ${inkClipboard.length} nét vẽ.`);
      return inkClipboard.length > 0;
    };

    const pasteClipboard = () => {
      if (!inkClipboard.length) { toast('Chưa có nét vẽ nào trong bộ nhớ tạm.'); return false; }
      const list = getStrokes();
      const pasted = inkClipboard.map((st) => shiftStroke(st, 24, 24));
      inkClipboard = pasted.map(cloneStrokes);
      const next = list.concat(pasted);
      const newSel = new Set();
      for (let i = list.length; i < next.length; i++) newSel.add(i);
      commitWithHistory(list, next);
      toolConfig.tool = 'select';
      selectedIndices = newSel;
      refreshAllInteractivity();
      cacheDirty = true;
      rebuildStaticCache(next);
      paintLiveFrame();
      toast(`Đã dán ${pasted.length} nét vẽ.`);
      return true;
    };

    const clearSelection = () => {
      if (!selectedIndices.size && !selectDrag) return;
      selectedIndices.clear();
      selectDrag = null;
      previewStrokes = null;
      removeActionBar();
      paintLiveFrame();
    };

    const syncResolution = (force = false) => {
      if ((activePenId !== null || selectDrag !== null) && !force) return;
      const { w, h } = computeHiDpiSize(canvas, logicalW, logicalH);
      const changed = Math.abs(canvas.width - w) > 8 || Math.abs(canvas.height - h) > 8 || !canvas.width;
      if (changed || force) {
        canvas.width = w;
        canvas.height = h;
        cacheDirty = true;
        rebuildStaticCache(eraserWorkingList || previewStrokes || getStrokes());
        paintLiveFrame();
      }
    };

    const scheduleSyncResolution = (delayMs = 130) => {
      clearTimeout(resolutionTimer);
      resolutionTimer = setTimeout(() => syncResolution(false), delayMs);
    };

    syncResolution(true);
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
        removeActionBar();
        paintLiveFrame();
      }
    };
    syncInteractivity();
    activeSurfaces.add(syncInteractivity);

    const surfaceCtrl = {
      deleteSelected, clearSelection, duplicateSelected, copySelected, recolorSelected, pasteClipboard,
      getStrokes, getStrokeCount: () => (getStrokes() || []).length,
      applyStrokesRaw,
      clearWithHistory: () => {
        const list = getStrokes();
        if (!list.length) return;
        commitWithHistory(list, []);
        selectedIndices.clear();
        cacheDirty = true;
        rebuildStaticCache([]);
        paintLiveFrame();
      }
    };
    surfaceControllers.set(sid, surfaceCtrl);

    if (scrollerEl && typeof getZoom === 'function' && typeof onSetZoom === 'function') {
      attachPinchZoom({
        scrollerEl, getZoom,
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

    const effectiveEraserRadius = (pressure) => {
      const base = Math.max(6, Math.min(48, toolConfig.eraserSize || 18));
      if (!toolConfig.eraserPressure) return base;
      const p = (pressure && pressure > 0) ? pressure : 0.5;
      return base * (0.55 + p * 0.95);
    };

    const cancelSnapTimer = () => {
      if (snapTimer) { clearTimeout(snapTimer); snapTimer = 0; }
      snapAnchor = null;
    };

    const scheduleHoldToSnap = (lx, ly) => {
      if (snappedActive || !currentStroke) return;
      const isHi = currentStroke.tool === 'highlighter';
      if (isHi && !toolConfig.hiStraightLine) return;
      if (!isHi && (!toolConfig.holdToSnap || currentStroke.tool !== 'pen')) return;
      if (!snapAnchor || Math.hypot(lx - snapAnchor.x, ly - snapAnchor.y) > 4.5) {
        if (snapTimer) clearTimeout(snapTimer);
        snapAnchor = { x: lx, y: ly };
        snapTimer = setTimeout(() => {
          snapTimer = 0;
          if (!currentStroke || currentStroke.tool === 'shape') return;
          const recognized = recognizeAutoShape(currentStroke.points, currentStroke.tool === 'highlighter');
          if (!recognized) return;
          snappedActive = true;
          predictedPts = null;
          if (currentStroke.tool === 'highlighter') {
            currentStroke = {
              ...currentStroke,
              points: [[round2(recognized.x1), round2(recognized.y1), 0.5], [round2(recognized.x2), round2(recognized.y2), 0.5]]
            };
          } else {
            currentStroke = {
              tool: 'shape',
              shapeType: recognized.shapeType,
              color: currentStroke.color,
              width: Math.max(2, currentStroke.width || 3),
              fill: '',
              x1: round2(recognized.x1), y1: round2(recognized.y1),
              x2: round2(recognized.x2), y2: round2(recognized.y2),
              rotation: 0
            };
          }
          paintLiveFrame();
        }, 450);
      }
    };

    // Multi-touch pan / pinch / 2-finger Undo / 3-finger Redo state
    const touchPoints = new Map();
    let lastPan = null;
    let pinchStartDist = 0;
    let pinchStartZoom = 100;
    let pinchActive = false;
    let tapState = { maxCount: 0, startAt: 0, maxMove: 0 };

    const shouldCaptureAsInk = (e) => {
      if (!isVisible() || !toolConfig.enabled) return false;
      if (toolConfig.tool === 'select') return false;
      if (e.pointerType === 'pen') return true;
      if (e.pointerType === 'mouse' && toolConfig.allowMouse && e.button === 0) return true;
      return false;
    };

    const appendCoalescedPoints = (e) => {
      const list = (typeof e.getCoalescedEvents === 'function' && e.getCoalescedEvents().length) ? e.getCoalescedEvents() : [e];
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
      if (typeof e.getPredictedEvents === 'function') {
        const preds = e.getPredictedEvents();
        predictedPts = (preds && preds.length)
          ? preds.slice(0, 3).map((ev) => {
              const [lx, ly] = toLogical(ev.clientX, ev.clientY);
              return [round2(lx), round2(ly), round3((ev.pressure && ev.pressure > 0) ? ev.pressure : 0.5)];
            })
          : null;
      } else predictedPts = null;
      return added || !!(predictedPts && predictedPts.length);
    };

    const applyEraserAt = (lx, ly, pressure) => {
      const r = effectiveEraserRadius(pressure);
      eraserCursor = { x: lx, y: ly, r };
      if (!eraserWorkingList) {
        eraserSnapshotOrig = getStrokes();
        eraserWorkingList = eraserSnapshotOrig.slice();
      }
      if (toolConfig.eraserMode === 'partial') {
        const nextList = [];
        let changed = false;
        for (let i = 0; i < eraserWorkingList.length; i++) {
          const st = eraserWorkingList[i];
          if (!isEraserTargetAllowed(st)) { nextList.push(st); continue; }
          const res = partialEraseStroke(st, lx, ly, r);
          if (res.length !== 1 || res[0] !== st) changed = true;
          for (let j = 0; j < res.length; j++) nextList.push(res[j]);
        }
        if (changed) {
          eraserWorkingList = nextList;
          eraserChanged = true;
          cacheDirty = true;
        }
      } else {
        const filtered = eraserWorkingList.filter((s) => !isEraserTargetAllowed(s) || !strokeHitsPoint(s, lx, ly, r));
        if (filtered.length !== eraserWorkingList.length) {
          eraserWorkingList = filtered;
          eraserChanged = true;
          cacheDirty = true;
        }
      }
      scheduleLivePaint();
    };

    const onContextMenu = (e) => { if (toolConfig.enabled && isVisible()) e.preventDefault(); };
    const onPenProximity = (e) => { if (e && e.pointerType === 'pen') lastPenActivityAt = Date.now(); };

    const onCanvasPointerDown = (e) => {
      lastActiveSurfaceId = sid;
      if (e.pointerType === 'pen') lastPenActivityAt = Date.now();

      // Web PointerEvent Barrel Button press-and-hold shortcut (e.buttons & 32 or e.button === 5)
      if (e.pointerType === 'pen' && ((e.buttons & 32) !== 0 || e.button === 5) && toolConfig.barrelHoldAction !== 'off') {
        if (!tempToolRestoreLocal && toolConfig.barrelHoldAction === 'temp_eraser') {
          tempToolRestoreLocal = toolConfig.tool;
          toolConfig.tool = 'eraser';
        } else if (!tempToolRestoreLocal && toolConfig.barrelHoldAction === 'temp_lasso') {
          tempToolRestoreLocal = toolConfig.tool;
          toolConfig.tool = 'select';
        }
      }

      // SELECT / LASSO / MOVE / RESIZE / ROTATE / DELETE
      if (isVisible() && toolConfig.enabled && toolConfig.tool === 'select') {
        const isPrimaryMouse = e.pointerType === 'mouse' && e.button === 0;
        const isPen = e.pointerType === 'pen';
        const isTouch = e.pointerType === 'touch';
        if (isTouch && isPalmBlocked()) return;

        if (isPen || isPrimaryMouse || isTouch) {
          const [lx, ly] = toLogical(e.clientX, e.clientY);
          const list = getStrokes();
          const dispScale = getDisplayScale();
          const hitR = Math.max(12, 16 / Math.max(0.25, dispScale));

          if (selectedIndices.size > 0) {
            const b = getSelectionBounds(list, selectedIndices);
            if (b) {
              const ctrl = hitTestSelectionControl(lx, ly, b);
              if (ctrl === 'del') { e.preventDefault(); e.stopPropagation(); deleteSelected(); return; }
              if (ctrl === 'body' || ctrl === 'rot' || ctrl === 'nw' || ctrl === 'ne' || ctrl === 'se' || ctrl === 'sw') {
                e.preventDefault(); e.stopPropagation();
                try { e.currentTarget.setPointerCapture(e.pointerId); } catch (_) {}
                selectDrag = {
                  mode: ctrl === 'body' ? 'move' : ctrl === 'rot' ? 'rotate' : 'resize',
                  handle: ctrl, pointerId: e.pointerId,
                  startX: lx, startY: ly,
                  cx: b.x + b.w / 2, cy: b.y + b.h / 2,
                  startAngle: Math.atan2(ly - (b.y + b.h / 2), lx - (b.x + b.w / 2)),
                  origBounds: { ...b },
                  origStrokes: cloneStrokes(list),
                  moved: false
                };
                previewStrokes = selectDrag.origStrokes.slice();
                removeActionBar();
                if (isPen) globalActivePens.add(e.pointerId);
                return;
              }
            }
          }

          let hitIdx = -1;
          for (let i = list.length - 1; i >= 0; i--) {
            if (isSelectFilterAllowed(list[i]) && strokeHitsPoint(list[i], lx, ly, hitR)) { hitIdx = i; break; }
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
                mode: 'move', handle: 'body', pointerId: e.pointerId,
                startX: lx, startY: ly, origBounds: { ...b },
                origStrokes: cloneStrokes(list), moved: false
              };
              previewStrokes = selectDrag.origStrokes.slice();
              removeActionBar();
              if (isPen) globalActivePens.add(e.pointerId);
            }
            paintLiveFrame();
            return;
          }

          if (selectedIndices.size > 0) { selectedIndices.clear(); removeActionBar(); paintLiveFrame(); }
          if (isPen || isPrimaryMouse) {
            e.preventDefault(); e.stopPropagation();
            try { e.currentTarget.setPointerCapture(e.pointerId); } catch (_) {}
            selectDrag = {
              mode: toolConfig.selectMode === 'rect' ? 'marquee' : 'lasso',
              pointerId: e.pointerId,
              startX: lx, startY: ly, curX: lx, curY: ly,
              poly: [[lx, ly]], moved: false
            };
            if (isPen) globalActivePens.add(e.pointerId);
            paintLiveFrame();
            return;
          }
        }
      }

      if (shouldCaptureAsInk(e)) {
        e.preventDefault(); e.stopPropagation();
        try { e.currentTarget.setPointerCapture(e.pointerId); } catch (_) {}
        activePenId = e.pointerId;
        if (e.pointerType === 'pen') {
          globalActivePens.add(e.pointerId);
          lastPenActivityAt = Date.now();
        }
        touchPoints.clear(); lastPan = null; pinchActive = false;
        syncResolution(true);
        const [lx, ly] = toLogical(e.clientX, e.clientY);

        if (toolConfig.tool === 'eraser') {
          eraserSnapshotOrig = getStrokes();
          eraserWorkingList = eraserSnapshotOrig.slice();
          eraserChanged = false;
          if (toolConfig.eraserMode === 'lasso') {
            lassoErasePts = [[lx, ly]];
            paintLiveFrame();
          } else {
            applyEraserAt(lx, ly, e.pressure);
          }
          return;
        }

        if (toolConfig.tool === 'shape') {
          baseStrokesCache = getStrokes().slice();
          rebuildStaticCache(baseStrokesCache);
          const sc = toolConfig.shapeColor || toolConfig.color || '#2563EB';
          const fillCol = toolConfig.shapeFillEnabled ? (toolConfig.shapeFillSync ? sc : toolConfig.shapeFillColor) : '';
          currentStroke = {
            tool: 'shape',
            shapeType: toolConfig.shapeType || 'rect',
            color: sc,
            width: toolConfig.shapeWidth || 3,
            fill: fillCol,
            fillOpacity: 0.24,
            x1: round2(lx), y1: round2(ly),
            x2: round2(lx), y2: round2(ly),
            rotation: 0
          };
          paintLiveFrame();
          return;
        }

        const isHi = toolConfig.tool === 'highlighter';
        const pressure = (e.pressure && e.pressure > 0) ? e.pressure : 0.5;
        baseStrokesCache = getStrokes().slice();
        rebuildStaticCache(baseStrokesCache);
        predictedPts = null;
        snappedActive = false;
        cancelSnapTimer();
        currentStroke = {
          tool: isHi ? 'highlighter' : 'pen',
          penType: isHi ? undefined : (toolConfig.penType || 'fountain'),
          color: isHi ? (toolConfig.hiColor || '#FACC15') : toolConfig.color,
          width: isHi ? (toolConfig.hiWidth || 16) : toolConfig.width,
          opacity: isHi ? (toolConfig.hiOpacity !== undefined ? toolConfig.hiOpacity : 0.36) : undefined,
          pressureSensitivity: isHi ? undefined : toolConfig.pressureSensitivity,
          stabilization: isHi ? undefined : toolConfig.stabilization,
          points: [[round2(lx), round2(ly), round3(pressure)]]
        };
        paintLiveFrame();
        return;
      }

      // Touch ('touch') -> palm rejection, multi-finger tap undo/redo, 1-finger pan, 2-finger pinch
      if (e.pointerType === 'touch') {
        if (isPalmBlocked() || activePenId !== null) return;
        e.preventDefault();
        try { e.currentTarget.setPointerCapture(e.pointerId); } catch (_) {}
        touchPoints.set(e.pointerId, { x: e.clientX, y: e.clientY, startX: e.clientX, startY: e.clientY });
        if (touchPoints.size === 1) {
          tapState = { maxCount: 1, startAt: Date.now(), maxMove: 0 };
          lastPan = { x: e.clientX, y: e.clientY };
          pinchStartDist = 0; pinchActive = false;
        } else {
          if (touchPoints.size > tapState.maxCount) tapState.maxCount = touchPoints.size;
          if (touchPoints.size === 2 && typeof getZoom === 'function' && typeof onSetZoom === 'function') {
            const pts = Array.from(touchPoints.values());
            pinchStartDist = Math.hypot(pts[0].x - pts[1].x, pts[0].y - pts[1].y);
            pinchStartZoom = getZoom();
            lastPan = { x: (pts[0].x + pts[1].x) / 2, y: (pts[0].y + pts[1].y) / 2 };
            pinchActive = pinchStartDist > 20;
          }
        }
      }
    };

    const onCanvasPointerMove = (e) => {
      if (e.pointerType === 'pen') lastPenActivityAt = Date.now();

      if (selectDrag && e.pointerId === selectDrag.pointerId) {
        e.preventDefault();
        const [lx, ly] = toLogical(e.clientX, e.clientY);
        if (selectDrag.mode === 'marquee') {
          selectDrag.curX = lx; selectDrag.curY = ly; selectDrag.moved = true;
          scheduleLivePaint(); return;
        }
        if (selectDrag.mode === 'lasso') {
          const prev = selectDrag.poly[selectDrag.poly.length - 1];
          if (!prev || Math.hypot(lx - prev[0], ly - prev[1]) >= 4) {
            selectDrag.poly.push([lx, ly]);
            selectDrag.moved = true;
            scheduleLivePaint();
          }
          return;
        }
        const dx = lx - selectDrag.startX, dy = ly - selectDrag.startY;
        if (Math.hypot(dx, dy) > 1.2) selectDrag.moved = true;
        if (!selectDrag.moved) return;

        if (selectDrag.mode === 'move') {
          const updated = selectDrag.origStrokes.slice();
          selectedIndices.forEach((idx) => {
            if (selectDrag.origStrokes[idx]) updated[idx] = shiftStroke(selectDrag.origStrokes[idx], dx, dy);
          });
          previewStrokes = updated; cacheDirty = true; scheduleLivePaint(); return;
        }

        if (selectDrag.mode === 'rotate') {
          const dAng = Math.atan2(ly - selectDrag.cy, lx - selectDrag.cx) - selectDrag.startAngle;
          const updated = selectDrag.origStrokes.slice();
          selectedIndices.forEach((idx) => {
            const orig = selectDrag.origStrokes[idx];
            if (!orig) return;
            if (orig.tool === 'shape') {
              const scx = (orig.x1 + orig.x2) / 2, scy = (orig.y1 + orig.y2) / 2;
              const [ncx, ncy] = rotatePt(scx, scy, selectDrag.cx, selectDrag.cy, dAng);
              const hw = (orig.x2 - orig.x1) / 2, hh = (orig.y2 - orig.y1) / 2;
              updated[idx] = {
                ...orig,
                x1: round2(ncx - hw), y1: round2(ncy - hh),
                x2: round2(ncx + hw), y2: round2(ncy + hh),
                rotation: round3((orig.rotation || 0) + dAng)
              };
            } else {
              updated[idx] = {
                ...orig,
                points: (orig.points || []).map((pt) => {
                  const [rx, ry] = rotatePt(pt[0], pt[1], selectDrag.cx, selectDrag.cy, dAng);
                  return [round2(Math.max(0, Math.min(logicalW, rx))), round2(Math.max(0, Math.min(logicalH, ry))), pt[2]];
                })
              };
            }
          });
          previewStrokes = updated; cacheDirty = true; scheduleLivePaint(); return;
        }

        if (selectDrag.mode === 'resize') {
          const ob = selectDrag.origBounds, h = selectDrag.handle;
          const ax = h.includes('e') ? ob.x : ob.x + ob.w;
          const ay = h.includes('s') ? ob.y : ob.y + ob.h;
          const sx = Math.max(18, Math.abs(lx - ax)) / Math.max(1, ob.w);
          const sy = Math.max(18, Math.abs(ly - ay)) / Math.max(1, ob.h);
          const swScale = Math.sqrt(sx * sy);
          const signX = h.includes('e') ? 1 : -1, signY = h.includes('s') ? 1 : -1;
          const mapX = (px) => round2(Math.max(0, Math.min(logicalW, ax + signX * Math.abs(px - ax) * sx)));
          const mapY = (py) => round2(Math.max(0, Math.min(logicalH, ay + signY * Math.abs(py - ay) * sy)));
          const updated = selectDrag.origStrokes.slice();
          selectedIndices.forEach((idx) => {
            const orig = selectDrag.origStrokes[idx];
            if (!orig) return;
            if (orig.tool === 'shape') {
              updated[idx] = { ...orig, x1: mapX(orig.x1), y1: mapY(orig.y1), x2: mapX(orig.x2), y2: mapY(orig.y2) };
            } else {
              updated[idx] = {
                ...orig,
                width: Math.max(1, Math.min(36, round2((orig.width || 3.5) * swScale))),
                points: orig.points.map((pt) => [mapX(pt[0]), mapY(pt[1]), pt[2]])
              };
            }
          });
          previewStrokes = updated; cacheDirty = true; scheduleLivePaint(); return;
        }
      }

      if (activePenId !== null && e.pointerId === activePenId) {
        e.preventDefault();
        const [lx, ly] = toLogical(e.clientX, e.clientY);

        if (toolConfig.tool === 'eraser') {
          if (toolConfig.eraserMode === 'lasso') {
            if (lassoErasePts) {
              const prev = lassoErasePts[lassoErasePts.length - 1];
              if (!prev || Math.hypot(lx - prev[0], ly - prev[1]) >= 4) {
                lassoErasePts.push([lx, ly]);
                scheduleLivePaint();
              }
            }
          } else {
            const evs = (typeof e.getCoalescedEvents === 'function' && e.getCoalescedEvents().length) ? e.getCoalescedEvents() : [e];
            for (let i = 0; i < evs.length; i++) {
              const [ex, ey] = toLogical(evs[i].clientX, evs[i].clientY);
              applyEraserAt(ex, ey, evs[i].pressure);
            }
          }
          return;
        }

        if (currentStroke && currentStroke.tool === 'shape') {
          currentStroke.x2 = round2(lx);
          currentStroke.y2 = round2(ly);
          scheduleLivePaint();
          return;
        }

        if (currentStroke) {
          if (snappedActive && currentStroke.tool === 'highlighter') {
            currentStroke.points[1] = [round2(lx), round2(ly), 0.5];
            scheduleLivePaint();
            return;
          }
          if (appendCoalescedPoints(e)) scheduleLivePaint();
          scheduleHoldToSnap(lx, ly);
        }
        return;
      }

      if (e.pointerType === 'touch' && touchPoints.has(e.pointerId)) {
        if (globalActivePens.size > 0 || activePenId !== null) return;
        e.preventDefault();
        const rec = touchPoints.get(e.pointerId);
        const moveDist = Math.hypot(e.clientX - rec.startX, e.clientY - rec.startY);
        if (moveDist > tapState.maxMove) tapState.maxMove = moveDist;
        rec.x = e.clientX; rec.y = e.clientY;
        if (touchPoints.size === 1 && lastPan && scrollerEl) {
          if ((Date.now() - lastPenActivityAt) < (toolConfig.palmGraceMs || 320)) return;
          scrollerEl.scrollLeft -= (e.clientX - lastPan.x);
          scrollerEl.scrollTop -= (e.clientY - lastPan.y);
          lastPan = { x: e.clientX, y: e.clientY };
        } else if (touchPoints.size === 2 && pinchActive && pinchStartDist > 20 && typeof onSetZoom === 'function') {
          if (tapState.maxMove < 12) return; // Don't jitter zoom during a clean 2-finger tap
          const pts = Array.from(touchPoints.values());
          const curDist = Math.hypot(pts[0].x - pts[1].x, pts[0].y - pts[1].y);
          const midX = (pts[0].x + pts[1].x) / 2, midY = (pts[0].y + pts[1].y) / 2;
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

    const restoreTempToolIfNeeded = () => {
      if (tempToolRestoreLocal) {
        toolConfig.tool = tempToolRestoreLocal;
        tempToolRestoreLocal = null;
        refreshAllInteractivity();
        if (onRefreshToolbar) onRefreshToolbar();
      }
    };

    const finishPointer = (e) => {
      cancelSnapTimer();

      if (selectDrag && (!e || e.pointerId === selectDrag.pointerId)) {
        try { if (e && e.currentTarget && e.currentTarget.releasePointerCapture) e.currentTarget.releasePointerCapture(e.pointerId); } catch (_) {}
        if (e && e.pointerType === 'pen') globalActivePens.delete(e.pointerId);
        const drag = selectDrag;
        selectDrag = null;
        if (drag.mode === 'marquee') {
          const x1 = Math.min(drag.startX, drag.curX), y1 = Math.min(drag.startY, drag.curY);
          const x2 = Math.max(drag.startX, drag.curX), y2 = Math.max(drag.startY, drag.curY);
          if (x2 - x1 > 4 || y2 - y1 > 4) {
            const hits = new Set();
            getStrokes().forEach((st, i) => { if (isSelectFilterAllowed(st) && strokeIntersectsRect(st, x1, y1, x2, y2)) hits.add(i); });
            selectedIndices = hits;
          }
          paintLiveFrame();
        } else if (drag.mode === 'lasso') {
          if (drag.poly && drag.poly.length >= 3) {
            const hits = new Set();
            getStrokes().forEach((st, i) => { if (isSelectFilterAllowed(st) && strokeMatchesLasso(st, drag.poly)) hits.add(i); });
            selectedIndices = hits;
          }
          paintLiveFrame();
        } else if ((drag.mode === 'move' || drag.mode === 'resize' || drag.mode === 'rotate') && drag.moved && previewStrokes) {
          const committed = previewStrokes;
          previewStrokes = null;
          commitWithHistory(drag.origStrokes, committed);
          cacheDirty = true;
          rebuildStaticCache(committed);
          paintLiveFrame();
        } else {
          previewStrokes = null;
          paintLiveFrame();
        }
        restoreTempToolIfNeeded();
        return;
      }

      if (e && touchPoints.has(e.pointerId)) {
        touchPoints.delete(e.pointerId);
        if (touchPoints.size === 0) {
          const elapsed = Date.now() - tapState.startAt;
          const isQuickTap = elapsed < 280 && tapState.maxMove < 14 && !isPalmBlocked();
          if (isQuickTap && tapState.maxCount === 2 && toolConfig.twoFingerUndo) {
            if (undoSurface(sid)) toast('Hoàn tác nét (chạm 2 ngón)');
          } else if (isQuickTap && tapState.maxCount === 3 && toolConfig.threeFingerRedo) {
            if (redoSurface(sid)) toast('Làm lại nét (chạm 3 ngón)');
          }
          tapState = { maxCount: 0, startAt: 0, maxMove: 0 };
          lastPan = null; pinchStartDist = 0;
          if (pinchActive && typeof onSetZoom === 'function') {
            pinchActive = false;
            onSetZoom(Math.round(getZoom()), { isGestureEnd: true });
            scheduleSyncResolution(60);
          }
        } else if (touchPoints.size === 1) {
          const rem = Array.from(touchPoints.values())[0];
          lastPan = { x: rem.x, y: rem.y };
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
      snappedActive = false;
      eraserCursor = null;

      if (renderRaf) { cancelAnimationFrame(renderRaf); renderRaf = 0; }

      if (toolConfig.tool === 'eraser') {
        let didErase = false;
        if (toolConfig.eraserMode === 'lasso' && lassoErasePts && lassoErasePts.length >= 3) {
          const orig = eraserSnapshotOrig || getStrokes();
          const kept = orig.filter((st) => !isEraserTargetAllowed(st) || !strokeMatchesLasso(st, lassoErasePts));
          if (kept.length !== orig.length) {
            commitWithHistory(orig, kept);
            didErase = true;
          }
          lassoErasePts = null;
          eraserWorkingList = null;
          eraserSnapshotOrig = null;
          cacheDirty = true;
          rebuildStaticCache(getStrokes());
          paintLiveFrame();
        } else if (eraserChanged && eraserWorkingList && eraserSnapshotOrig) {
          commitWithHistory(eraserSnapshotOrig, eraserWorkingList);
          didErase = true;
          eraserChanged = false;
          eraserWorkingList = null;
          eraserSnapshotOrig = null;
          paintLiveFrame();
        } else {
          eraserWorkingList = null;
          eraserSnapshotOrig = null;
          lassoErasePts = null;
          paintLiveFrame();
        }
        if (didErase && toolConfig.autoDeselectEraser) {
          toolConfig.tool = toolConfig.drawSubTool === 'highlighter' || toolConfig.drawSubTool === 'shape' ? toolConfig.drawSubTool : 'pen';
          refreshAllInteractivity();
          if (onRefreshToolbar) onRefreshToolbar();
        }
        restoreTempToolIfNeeded();
        return;
      }

      if (currentStroke) {
        const finalStroke = currentStroke;
        const prevList = baseStrokesCache || getStrokes();
        currentStroke = null;
        baseStrokesCache = null;

        // Scribble-to-Erase detection on pen strokes
        if (toolConfig.scribbleErase && finalStroke.tool === 'pen' && isScribbleGesture(finalStroke)) {
          const sb = getStrokeBounds(finalStroke);
          const kept = prevList.filter((st) => !isEraserTargetAllowed(st) || !strokeIntersectsRect(st, sb.minX, sb.minY, sb.maxX, sb.maxY));
          if (kept.length < prevList.length) {
            commitWithHistory(prevList, kept);
            cacheDirty = true;
            rebuildStaticCache(kept);
            paintLiveFrame();
            toast(`Đã xóa ${prevList.length - kept.length} nét bằng cử chỉ gạch bỏ.`);
            restoreTempToolIfNeeded();
            return;
          }
        }

        // Reject degenerate zero-size shapes
        if (finalStroke.tool === 'shape' && Math.hypot(finalStroke.x2 - finalStroke.x1, finalStroke.y2 - finalStroke.y1) < 6) {
          paintLiveFrame();
          restoreTempToolIfNeeded();
          return;
        }

        const next = prevList.concat([finalStroke]);
        commitWithHistory(prevList, next);
        const sctx = staticCache.getContext('2d');
        applyLogicalTransform(sctx, staticCache, logicalW, logicalH);
        drawSingleStroke(sctx, finalStroke);
        paintLiveFrame();
      }
      restoreTempToolIfNeeded();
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
      deleteSelected, clearSelection, duplicateSelected, copySelected, recolorSelected, pasteClipboard,
      syncResolution: (force) => syncResolution(!!force),
      scheduleSyncResolution: (delay) => scheduleSyncResolution(delay),
      destroy: () => {
        cancelSnapTimer();
        clearTimeout(resolutionTimer);
        if (renderRaf) cancelAnimationFrame(renderRaf);
        removeActionBar();
        if (activePenId !== null) globalActivePens.delete(activePenId);
        activeSurfaces.delete(syncInteractivity);
        if (surfaceControllers.get(sid) === surfaceCtrl) surfaceControllers.delete(sid);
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

  /* ==================== SHAPE THUMBNAIL SVG ==================== */
  function renderShapeMiniSvg(type) {
    const map = {
      line: '<line x1="4" y1="20" x2="20" y2="4"/>',
      dashedLine: '<line x1="4" y1="20" x2="20" y2="4" stroke-dasharray="3.5 2.5"/>',
      arrow: '<line x1="4" y1="18" x2="19" y2="6"/><polyline points="12,5 19,6 18,13"/>',
      doubleArrow: '<line x1="5" y1="12" x2="19" y2="12"/><polyline points="9,8 5,12 9,16"/><polyline points="15,8 19,12 15,16"/>',
      wavyLine: '<path d="M3 12c2.5-6 5 6 7.5 0s5 6 7.5 0 2.5-4 3-2"/>',
      angle: '<polyline points="6,5 6,19 20,19"/>',
      rect: '<rect x="4" y="6" width="16" height="12"/>',
      roundRect: '<rect x="4" y="6" width="16" height="12" rx="4"/>',
      ellipse: '<ellipse cx="12" cy="12" rx="8.5" ry="6"/>',
      triangle: '<polygon points="12,4 20,19 4,19"/>',
      rightTriangle: '<polygon points="5,5 20,19 5,19"/>',
      diamond: '<polygon points="12,3 21,12 12,21 3,12"/>',
      parallelogram: '<polygon points="8,6 21,6 16,18 3,18"/>',
      trapezoid: '<polygon points="7,6 17,6 21,18 3,18"/>',
      star: '<polygon points="12,3 14.8,9 21,9.6 16.2,13.8 17.6,20 12,16.8 6.4,20 7.8,13.8 3,9.6 9.2,9"/>',
      brace: '<path d="M8 4h3c1.5 0 2 1 2 2.5V10c0 1 1 2 2.5 2-1.5 0-2.5 1-2.5 2v3.5c0 1.5-.5 2.5-2 2.5H8"/>'
    };
    return `<svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">${map[type] || map.rect}</svg>`;
  }

  function penNibIconName(penType) {
    if (penType === 'ballpoint') return 'ballpointPen';
    if (penType === 'marker') return 'markerPen';
    if (penType === 'pencil') return 'pencilPen';
    if (penType === 'highlighter') return 'hilite';
    return 'fountainPen';
  }

  /* ==================== TOOLBAR, POPOVERS & QUICK PEN BOX ==================== */
  function renderInkToolbarHtml({ visible, strokeCount, onPrefix, surfaceId }) {
    if (!toolConfig.enabled) return '';
    const sid = surfaceId || onPrefix || 'default';
    const h = getHistory(sid);
    const isPen = toolConfig.tool === 'pen';
    const isHi = toolConfig.tool === 'highlighter';
    const isShape = toolConfig.tool === 'shape';
    const isEraser = toolConfig.tool === 'eraser';
    const isSelect = toolConfig.tool === 'select';
    const activeColor = isHi ? toolConfig.hiColor : isShape ? toolConfig.shapeColor : toolConfig.color;
    const activeWidth = isHi ? toolConfig.hiWidth : isShape ? toolConfig.shapeWidth : toolConfig.width;

    const penBoxHtml = toolConfig.penBoxVisible ? `
      <div class="ink-pen-box ${toolConfig.penBoxCollapsed ? 'collapsed' : ''}" data-penbox="${onPrefix}">
        <button type="button" class="ink-pb-toggle" data-penbox-toggle title="${toolConfig.penBoxCollapsed ? 'Mở Hộp bút nhanh' : 'Thu gọn Hộp bút nhanh'}">${toolConfig.penBoxCollapsed ? '›' : '‹'}</button>
        ${toolConfig.penBoxCollapsed ? '' : `
          <div class="ink-pb-list">
            ${(toolConfig.penBox || []).map((preset, idx) => {
              const matched = (preset.tool === 'highlighter' && isHi && toolConfig.hiColor === preset.color) ||
                              (preset.tool === 'pen' && isPen && toolConfig.penType === preset.penType && toolConfig.color === preset.color && Math.abs(toolConfig.width - preset.width) < 0.2);
              return `
                <div class="ink-pb-chip ${matched ? 'active' : ''}" data-penbox-pick="${idx}" title="${preset.label || 'Bút mẫu'}">
                  <span class="ink-pb-nib" style="color:${preset.color};">${window.icon(penNibIconName(preset.tool === 'highlighter' ? 'highlighter' : preset.penType), 20)}</span>
                  <span class="ink-pb-meta">${preset.width}px</span>
                  ${toolConfig.penBox.length > 1 ? `<button type="button" class="ink-pb-del" data-penbox-del="${idx}" title="Gỡ khỏi hộp bút">×</button>` : ''}
                </div>`;
            }).join('')}
            ${(toolConfig.penBox || []).length < 8 ? `<button type="button" class="ink-pb-add" data-penbox-add title="Lưu bút hiện tại vào Hộp bút">+</button>` : ''}
          </div>
        `}
      </div>` : '';

    return `
      <div class="ink-floating-bar" data-ink-bar="${onPrefix}" data-ink-surface="${sid}">
        <button type="button" class="ink-pill-btn ink-icon-only" data-ink-undo ${h.undo.length || strokeCount ? '' : 'disabled'} title="Hoàn tác nét (Chạm 2 ngón)">${window.icon('undo', 15)}</button>
        <button type="button" class="ink-pill-btn ink-icon-only" data-ink-redo ${h.redo.length ? '' : 'disabled'} title="Làm lại nét (Chạm 3 ngón)">${window.icon('redo', 15)}</button>
        <span class="ink-sep"></span>

        <button type="button" class="ink-pill-btn ${isPen ? 'active' : ''}" data-ink-tool="draw" title="Vẽ nét mực (bấm lại để chỉnh 4 đầu bút)">
          ${window.icon(penNibIconName(toolConfig.penType), 15)}<span>Bút${isPen ? ' ▾' : ''}</span>
        </button>
        <button type="button" class="ink-pill-btn ${isHi ? 'active' : ''}" data-ink-tool="highlighter" title="Bút dạ quang (bấm lại để chỉnh độ mờ/màu)">
          ${window.icon('hilite', 15)}<span>Dạ quang${isHi ? ' ▾' : ''}</span>
        </button>
        <button type="button" class="ink-pill-btn ${isShape ? 'active' : ''}" data-ink-tool="shape" title="Hình khối Vector (16 hình)">
          ${window.icon('shapesInk', 15)}<span>Hình khối${isShape ? ' ▾' : ''}</span>
        </button>
        <button type="button" class="ink-pill-btn ${isEraser ? 'active' : ''}" data-ink-tool="eraser" title="Tẩy thông minh (bấm lại để chọn 3 chế độ tẩy)">
          ${window.icon('eraser', 15)}<span>Tẩy${isEraser ? ' ▾' : ''}</span>
        </button>
        <button type="button" class="ink-pill-btn ${isSelect ? 'active' : ''}" data-ink-tool="select" title="Lasso chọn, kéo thả, xoay & phóng to nét">
          ${window.icon(toolConfig.selectMode === 'rect' ? 'rectSelect' : 'lasso', 15)}<span>Lasso${isSelect ? ' ▾' : ''}</span>
        </button>
        <span class="ink-sep"></span>

        <button type="button" class="ink-pill-btn" data-ink-style-toggle="1" title="Màu nhanh, độ dày nét & tùy chọn lớp mực">
          <span class="ink-style-chip-dot" style="background:${activeColor};"></span>
          ${window.icon('palette', 15)}<span>${activeWidth}px ▾</span>
        </button>
        <button type="button" class="ink-pill-btn ink-icon-only" data-ink-settings="1" title="Cài đặt Bút Lenovo & Cử chỉ">${window.icon('settingsGear', 15)}</button>
        <button type="button" class="icon-act" style="width:28px;height:28px;" data-ink-close title="Đóng thanh Bút Lenovo">${window.icon('close', 14)}</button>

        <!-- Quick Style / Compatibility Popover -->
        <div class="ink-style-popover" data-ink-style-pop="1">
          <div class="ink-pop-row" style="justify-content:space-between;">
            <span class="ink-pop-label">Loại bút</span>
            <div style="display:flex;gap:5px;">
              <button type="button" class="rbtn-sm ${isPen ? 'active' : ''}" data-ink-sub="pen">${window.icon('pen', 14)} Bút mực</button>
              <button type="button" class="rbtn-sm ${isHi ? 'active' : ''}" data-ink-sub="highlighter">${window.icon('hilite', 14)} Dạ quang</button>
            </div>
          </div>
          <div class="ink-pop-row">
            <span class="ink-pop-label" style="width:100%;">Màu mực</span>
            ${INK_COLORS.map((c) => `<button type="button" class="ink-dot-btn ${toolConfig.color === c ? 'selected' : ''}" data-ink-col="${c}" style="background:${c};" title="Màu ${c}"></button>`).join('')}
          </div>
          <div class="ink-pop-row" style="justify-content:space-between;">
            <span class="ink-pop-label">Độ dày nét</span>
            <select class="rbtn-select" data-ink-width style="height:28px;font-size:12px;">
              ${[1.5, 2, 2.5, 3.5, 4, 5, 8, 12, 16].map((w) => `<option value="${w}" ${toolConfig.width === w ? 'selected' : ''}>${w}px</option>`).join('')}
            </select>
          </div>
          <div class="ink-palm-pill">🛡 Chống tì tay (Palm Rejection): Đang bật (${toolConfig.palmGraceMs || 320}ms) — ngón tay chỉ cuộn/zoom.</div>
          <div class="ink-pop-row" style="gap:10px;font-size:12px;">
            <label style="display:inline-flex;align-items:center;gap:4px;cursor:pointer;"><input type="checkbox" data-ink-mouse ${toolConfig.allowMouse ? 'checked' : ''}> Vẽ bằng chuột</label>
            <label style="display:inline-flex;align-items:center;gap:4px;cursor:pointer;"><input type="checkbox" data-ink-vis ${visible ? 'checked' : ''}> Hiện lớp (${strokeCount})</label>
            <label style="display:inline-flex;align-items:center;gap:4px;cursor:pointer;"><input type="checkbox" data-ink-pdf ${toolConfig.exportPdf ? 'checked' : ''}> Xuất kèm PDF</label>
          </div>
          <div class="ink-pop-row" style="justify-content:space-between;border-top:1px solid var(--border-light);padding-top:8px;">
            <button type="button" class="btn btn-sm" data-ink-settings="1">${window.icon('settingsGear', 13)} Cài đặt Bút Lenovo</button>
            <button type="button" class="btn btn-sm" style="color:var(--danger);border-color:rgba(220,38,38,0.3);" data-ink-clear ${strokeCount ? '' : 'disabled'}>${window.icon('trash', 13)} Xóa trang</button>
          </div>
        </div>

        <!-- Dedicated Tool Popovers (StarNote Style) -->
        <div class="ink-popover" data-ink-pop="pen">
          <div class="ink-pop-head"><span>Cấu hình Bút viết</span><span class="ink-pop-tag">4 đầu bút</span></div>
          <div class="ink-nib-grid">
            ${[
              ['fountain', 'Bút máy', 'fountainPen'],
              ['ballpoint', 'Bút bi', 'ballpointPen'],
              ['marker', 'Bút lông', 'markerPen'],
              ['pencil', 'Bút chì', 'pencilPen']
            ].map(([id, lbl, ic]) => `
              <button type="button" class="ink-nib-card ${toolConfig.penType === id ? 'active' : ''}" data-pen-type="${id}">
                ${window.icon(ic, 24)}<span>${lbl}</span>
              </button>`).join('')}
          </div>
          <div class="ink-slider-row"><span>Độ nhạy lực nhấn</span><strong data-lbl-pressure>${toolConfig.pressureSensitivity}%</strong>
            <input type="range" min="0" max="100" step="5" value="${toolConfig.pressureSensitivity}" data-pen-pressure>
          </div>
          <div class="ink-slider-row"><span>Độ dày nét</span><strong data-lbl-penw>${toolConfig.width}px</strong>
            <input type="range" min="1" max="14" step="0.5" value="${toolConfig.width}" data-pen-width>
          </div>
          <div class="ink-slider-row"><span>Chống rung nét (Stabilization)</span><strong data-lbl-stab>${toolConfig.stabilization}%</strong>
            <input type="range" min="0" max="100" step="5" value="${toolConfig.stabilization}" data-pen-stab>
          </div>
          <div class="ink-pop-row">
            ${INK_COLORS.map((c) => `<button type="button" class="ink-dot-btn ${toolConfig.color === c ? 'selected' : ''}" data-pen-col="${c}" style="background:${c};"></button>`).join('')}
          </div>
          <label class="ink-toggle-row"><span>Giữ bút 0.45s tự nhận dạng hình (Auto-Shape)</span><input type="checkbox" data-hold-snap ${toolConfig.holdToSnap ? 'checked' : ''}></label>
          <button type="button" class="btn btn-sm btn-primary" style="width:100%;justify-content:center;" data-penbox-add>+ Thêm vào Hộp bút nhanh</button>
        </div>

        <div class="ink-popover" data-ink-pop="highlighter">
          <div class="ink-pop-head"><span>Bút dạ quang</span><span class="ink-pop-tag">Multiply</span></div>
          <div class="ink-slider-row"><span>Độ rộng</span><strong data-lbl-hiw>${toolConfig.hiWidth}px</strong>
            <input type="range" min="8" max="36" step="2" value="${toolConfig.hiWidth}" data-hi-width>
          </div>
          <div class="ink-slider-row"><span>Độ đậm mực</span><strong data-lbl-hio>${Math.round((toolConfig.hiOpacity || 0.36) * 100)}%</strong>
            <input type="range" min="15" max="75" step="5" value="${Math.round((toolConfig.hiOpacity || 0.36) * 100)}" data-hi-opacity>
          </div>
          <div class="ink-pop-row">
            ${HI_COLORS.map((c) => `<button type="button" class="ink-dot-btn ${toolConfig.hiColor === c ? 'selected' : ''}" data-hi-col="${c}" style="background:${c};"></button>`).join('')}
          </div>
          <label class="ink-toggle-row"><span>Giữ bút tự kẻ đường thẳng</span><input type="checkbox" data-hi-straight ${toolConfig.hiStraightLine ? 'checked' : ''}></label>
        </div>

        <div class="ink-popover ink-popover-wide" data-ink-pop="shape">
          <div class="ink-pop-head"><span>Hình khối Vector (PDF sắc nét)</span><span class="ink-pop-tag">16 hình</span></div>
          <div class="ink-shape-grid">
            ${SHAPE_LIST.map((sh) => `
              <button type="button" class="ink-shape-btn ${toolConfig.shapeType === sh.id ? 'active' : ''}" data-shape-type="${sh.id}" title="${sh.label}">
                ${renderShapeMiniSvg(sh.id)}
              </button>`).join('')}
          </div>
          <div class="ink-slider-row"><span>Độ dày viền</span><strong data-lbl-shw>${toolConfig.shapeWidth}px</strong>
            <input type="range" min="1" max="12" step="0.5" value="${toolConfig.shapeWidth}" data-shape-width>
          </div>
          <div class="ink-pop-row">
            <span class="ink-pop-label" style="width:100%;">Màu viền</span>
            ${INK_COLORS.map((c) => `<button type="button" class="ink-dot-btn ${toolConfig.shapeColor === c ? 'selected' : ''}" data-shape-col="${c}" style="background:${c};"></button>`).join('')}
          </div>
          <label class="ink-toggle-row"><span>Tô màu nền bên trong (Shape Fill)</span><input type="checkbox" data-shape-fill-on ${toolConfig.shapeFillEnabled ? 'checked' : ''}></label>
          <label class="ink-toggle-row"><span>Đồng bộ màu nền theo màu viền</span><input type="checkbox" data-shape-fill-sync ${toolConfig.shapeFillSync ? 'checked' : ''}></label>
          <div class="ink-pop-row" data-shape-fill-row style="display:${toolConfig.shapeFillEnabled && !toolConfig.shapeFillSync ? 'flex' : 'none'};">
            ${INK_COLORS.map((c) => `<button type="button" class="ink-dot-btn ${toolConfig.shapeFillColor === c ? 'selected' : ''}" data-shape-fill-col="${c}" style="background:${c};"></button>`).join('')}
          </div>
        </div>

        <div class="ink-popover" data-ink-pop="eraser">
          <div class="ink-pop-head"><span>Tẩy thông minh</span><span class="ink-pop-tag">3 chế độ</span></div>
          <div class="ink-mode-pills">
            ${[
              ['partial', 'Cắt nét', 'eraserPartial'],
              ['stroke', 'Xóa nguyên', 'eraserStroke'],
              ['lasso', 'Khoanh xóa', 'eraserLasso']
            ].map(([id, lbl, ic]) => `
              <button type="button" class="ink-mode-card ${toolConfig.eraserMode === id ? 'active' : ''}" data-eraser-mode="${id}">
                ${window.icon(ic, 22)}<span>${lbl}</span>
              </button>`).join('')}
          </div>
          <div class="ink-slider-row"><span>Kích thước tẩy</span><strong data-lbl-esize>${toolConfig.eraserSize}px</strong>
            <input type="range" min="6" max="48" step="2" value="${toolConfig.eraserSize}" data-eraser-size>
          </div>
          <label class="ink-toggle-row"><span>Tẩy theo lực nhấn bút</span><input type="checkbox" data-eraser-pressure ${toolConfig.eraserPressure ? 'checked' : ''}></label>
          <label class="ink-toggle-row"><span>Gạch chéo để xóa nhanh (Scribble)</span><input type="checkbox" data-eraser-scribble ${toolConfig.scribbleErase ? 'checked' : ''}></label>
          <label class="ink-toggle-row"><span>Chỉ xóa bút dạ quang</span><input type="checkbox" data-eraser-hionly ${toolConfig.eraseHighlighterOnly ? 'checked' : ''}></label>
          <label class="ink-toggle-row"><span>Tự quay về bút sau khi tẩy</span><input type="checkbox" data-eraser-autodesel ${toolConfig.autoDeselectEraser ? 'checked' : ''}></label>
          <button type="button" class="btn btn-sm" style="width:100%;justify-content:center;color:var(--danger);border-color:rgba(220,38,38,0.35);" data-ink-clear ${strokeCount ? '' : 'disabled'}>Xóa toàn bộ mực trang này</button>
        </div>

        <div class="ink-popover" data-ink-pop="select">
          <div class="ink-pop-head"><span>Chọn nét vẽ (Lasso)</span></div>
          <div class="ink-mode-pills two-col">
            <button type="button" class="ink-mode-card ${toolConfig.selectMode === 'lasso' ? 'active' : ''}" data-select-mode="lasso">${window.icon('lasso', 22)}<span>Khoanh tự do</span></button>
            <button type="button" class="ink-mode-card ${toolConfig.selectMode === 'rect' ? 'active' : ''}" data-select-mode="rect">${window.icon('rectSelect', 22)}<span>Khung chữ nhật</span></button>
          </div>
          <div class="ink-pop-label" style="margin-top:4px;">Bộ lọc đối tượng chọn</div>
          <div class="ink-filter-row">
            ${[['all', 'Tất cả'], ['pen', 'Bút mực'], ['highlighter', 'Dạ quang'], ['shape', 'Hình khối']].map(([id, lbl]) => `
              <button type="button" class="ink-filter-pill ${toolConfig.selectFilter === id ? 'active' : ''}" data-select-filter="${id}">${lbl}</button>
            `).join('')}
          </div>
          <button type="button" class="btn btn-sm" style="width:100%;justify-content:center;" data-ink-paste>${window.icon('pasteInk', 15)} Dán nét đã sao chép (${inkClipboard.length})</button>
        </div>
      </div>
      ${penBoxHtml}
    `;
  }

  function closeAllInkPopovers(root) {
    (root || document).querySelectorAll('.ink-popover.open, .ink-style-popover.open').forEach((p) => p.classList.remove('open'));
  }

  function bindInkToolbar(rootEl, { getStrokes, setStrokes, isVisible, setVisible, onRefresh, surfaceId }) {
    const bar = rootEl.querySelector('.ink-floating-bar');
    if (!bar) return;
    const sid = surfaceId || bar.dataset.inkSurface || bar.dataset.inkBar || 'default';
    bar.dataset.inkSurface = sid;
    lastActiveSurfaceId = sid;

    const stylePop = bar.querySelector('[data-ink-style-pop]');
    const styleBtn = bar.querySelector('[data-ink-style-toggle]');
    bar.addEventListener('pointerdown', (e) => e.stopPropagation());

    const openPop = (name) => {
      const target = name === 'style' ? stylePop : bar.querySelector(`[data-ink-pop="${name}"]`);
      if (!target) return;
      const wasOpen = target.classList.contains('open');
      closeAllInkPopovers(bar);
      if (!wasOpen) target.classList.add('open');
    };

    const closeOutside = (e) => {
      if (!bar.isConnected) { document.removeEventListener('pointerdown', closeOutside); return; }
      if (!bar.contains(e.target)) closeAllInkPopovers(bar);
    };
    document.addEventListener('pointerdown', closeOutside);

    if (styleBtn) styleBtn.onclick = (e) => { e.stopPropagation(); openPop('style'); };

    bar.querySelectorAll('[data-ink-tool]').forEach((b) => {
      b.onclick = (e) => {
        e.stopPropagation();
        const t = b.dataset.inkTool;
        const targetTool = t === 'draw' ? 'pen' : t;
        const alreadyActive = toolConfig.tool === targetTool;
        if (alreadyActive) {
          openPop(targetTool);
          return;
        }
        toolConfig.tool = targetTool;
        if (targetTool === 'pen' || targetTool === 'highlighter' || targetTool === 'shape') {
          toolConfig.drawSubTool = targetTool;
        }
        savePrefs();
        refreshAllInteractivity();
        onRefresh();
      };
    });

    // Pen popover
    bar.querySelectorAll('[data-pen-type]').forEach((b) => {
      b.onclick = () => {
        toolConfig.penType = b.dataset.penType;
        toolConfig.tool = 'pen'; toolConfig.drawSubTool = 'pen';
        savePrefs(); refreshAllInteractivity(); onRefresh();
      };
    });
    const pSensInp = bar.querySelector('[data-pen-pressure]');
    if (pSensInp) pSensInp.oninput = () => {
      toolConfig.pressureSensitivity = Number(pSensInp.value);
      const l = bar.querySelector('[data-lbl-pressure]'); if (l) l.textContent = `${toolConfig.pressureSensitivity}%`;
      savePrefs();
    };
    const pWInp = bar.querySelector('[data-pen-width]');
    if (pWInp) pWInp.oninput = () => {
      toolConfig.width = Number(pWInp.value);
      const l = bar.querySelector('[data-lbl-penw]'); if (l) l.textContent = `${toolConfig.width}px`;
      if (styleBtn) { const sp = styleBtn.querySelector('span:last-child'); if (sp) sp.textContent = `${toolConfig.width}px ▾`; }
      savePrefs();
    };
    const pStabInp = bar.querySelector('[data-pen-stab]');
    if (pStabInp) pStabInp.oninput = () => {
      toolConfig.stabilization = Number(pStabInp.value);
      const l = bar.querySelector('[data-lbl-stab]'); if (l) l.textContent = `${toolConfig.stabilization}%`;
      savePrefs();
    };
    const holdChk = bar.querySelector('[data-hold-snap]');
    if (holdChk) holdChk.onchange = () => { toolConfig.holdToSnap = holdChk.checked; savePrefs(); };

    // Highlighter popover
    const hiW = bar.querySelector('[data-hi-width]');
    if (hiW) hiW.oninput = () => {
      toolConfig.hiWidth = Number(hiW.value);
      const l = bar.querySelector('[data-lbl-hiw]'); if (l) l.textContent = `${toolConfig.hiWidth}px`;
      savePrefs();
    };
    const hiO = bar.querySelector('[data-hi-opacity]');
    if (hiO) hiO.oninput = () => {
      toolConfig.hiOpacity = Number(hiO.value) / 100;
      const l = bar.querySelector('[data-lbl-hio]'); if (l) l.textContent = `${Math.round(toolConfig.hiOpacity * 100)}%`;
      savePrefs();
    };
    bar.querySelectorAll('[data-hi-col]').forEach((b) => {
      b.onclick = () => {
        toolConfig.hiColor = b.dataset.hiCol; toolConfig.tool = 'highlighter'; toolConfig.drawSubTool = 'highlighter';
        savePrefs(); refreshAllInteractivity(); onRefresh();
      };
    });
    const hiStr = bar.querySelector('[data-hi-straight]');
    if (hiStr) hiStr.onchange = () => { toolConfig.hiStraightLine = hiStr.checked; savePrefs(); };

    // Shape popover
    bar.querySelectorAll('[data-shape-type]').forEach((b) => {
      b.onclick = () => {
        toolConfig.shapeType = b.dataset.shapeType; toolConfig.tool = 'shape'; toolConfig.drawSubTool = 'shape';
        savePrefs(); refreshAllInteractivity(); onRefresh();
      };
    });
    const shW = bar.querySelector('[data-shape-width]');
    if (shW) shW.oninput = () => {
      toolConfig.shapeWidth = Number(shW.value);
      const l = bar.querySelector('[data-lbl-shw]'); if (l) l.textContent = `${toolConfig.shapeWidth}px`;
      savePrefs();
    };
    bar.querySelectorAll('[data-shape-col]').forEach((b) => {
      b.onclick = () => { toolConfig.shapeColor = b.dataset.shapeCol; savePrefs(); onRefresh(); };
    });
    const shFillOn = bar.querySelector('[data-shape-fill-on]');
    if (shFillOn) shFillOn.onchange = () => {
      toolConfig.shapeFillEnabled = shFillOn.checked;
      const row = bar.querySelector('[data-shape-fill-row]');
      if (row) row.style.display = toolConfig.shapeFillEnabled && !toolConfig.shapeFillSync ? 'flex' : 'none';
      savePrefs();
    };
    const shFillSync = bar.querySelector('[data-shape-fill-sync]');
    if (shFillSync) shFillSync.onchange = () => {
      toolConfig.shapeFillSync = shFillSync.checked;
      const row = bar.querySelector('[data-shape-fill-row]');
      if (row) row.style.display = toolConfig.shapeFillEnabled && !toolConfig.shapeFillSync ? 'flex' : 'none';
      savePrefs();
    };
    bar.querySelectorAll('[data-shape-fill-col]').forEach((b) => {
      b.onclick = () => { toolConfig.shapeFillColor = b.dataset.shapeFillCol; savePrefs(); onRefresh(); };
    });

    // Eraser popover
    bar.querySelectorAll('[data-eraser-mode]').forEach((b) => {
      b.onclick = () => { toolConfig.eraserMode = b.dataset.eraserMode; toolConfig.tool = 'eraser'; savePrefs(); onRefresh(); };
    });
    const eSize = bar.querySelector('[data-eraser-size]');
    if (eSize) eSize.oninput = () => {
      toolConfig.eraserSize = Number(eSize.value);
      const l = bar.querySelector('[data-lbl-esize]'); if (l) l.textContent = `${toolConfig.eraserSize}px`;
      savePrefs();
    };
    const bindChk = (sel, key) => {
      const el = bar.querySelector(sel);
      if (el) el.onchange = () => { toolConfig[key] = el.checked; savePrefs(); };
    };
    bindChk('[data-eraser-pressure]', 'eraserPressure');
    bindChk('[data-eraser-scribble]', 'scribbleErase');
    bindChk('[data-eraser-hionly]', 'eraseHighlighterOnly');
    bindChk('[data-eraser-autodesel]', 'autoDeselectEraser');

    // Select / Lasso popover
    bar.querySelectorAll('[data-select-mode]').forEach((b) => {
      b.onclick = () => { toolConfig.selectMode = b.dataset.selectMode; toolConfig.tool = 'select'; savePrefs(); onRefresh(); };
    });
    bar.querySelectorAll('[data-select-filter]').forEach((b) => {
      b.onclick = () => { toolConfig.selectFilter = b.dataset.selectFilter; savePrefs(); onRefresh(); };
    });
    const pasteBtn = bar.querySelector('[data-ink-paste]');
    if (pasteBtn) pasteBtn.onclick = () => {
      closeAllInkPopovers(bar);
      const ctrl = getSurfaceCtrl(sid);
      if (ctrl) ctrl.pasteClipboard();
    };

    // Quick style popover & shared actions
    bar.querySelectorAll('[data-ink-sub]').forEach((b) => {
      b.onclick = () => {
        toolConfig.drawSubTool = b.dataset.inkSub === 'highlighter' ? 'highlighter' : 'pen';
        toolConfig.tool = toolConfig.drawSubTool;
        savePrefs(); refreshAllInteractivity(); onRefresh();
      };
    });
    bar.querySelectorAll('[data-ink-col], [data-pen-col]').forEach((b) => {
      b.onclick = () => {
        toolConfig.color = b.dataset.inkCol || b.dataset.penCol;
        if (toolConfig.tool === 'eraser' || toolConfig.tool === 'select') toolConfig.tool = 'pen';
        savePrefs(); refreshAllInteractivity(); onRefresh();
      };
    });
    const wSel = bar.querySelector('[data-ink-width]');
    if (wSel) wSel.onchange = () => {
      toolConfig.width = Number(wSel.value) || 3.5;
      if (styleBtn) { const lbl = styleBtn.querySelector('span:last-child'); if (lbl) lbl.textContent = `${toolConfig.width}px ▾`; }
      savePrefs();
    };
    const mChk = bar.querySelector('[data-ink-mouse]');
    if (mChk) mChk.onchange = () => { toolConfig.allowMouse = mChk.checked; };
    const vChk = bar.querySelector('[data-ink-vis]');
    if (vChk) vChk.onchange = () => { setVisible(vChk.checked); refreshAllInteractivity(); onRefresh(); };
    const pChk = bar.querySelector('[data-ink-pdf]');
    if (pChk) pChk.onchange = () => { toolConfig.exportPdf = pChk.checked; savePrefs(); };

    const uBtn = bar.querySelector('[data-ink-undo]');
    if (uBtn) uBtn.onclick = () => { if (!undoSurface(sid)) { const s = getStrokes().slice(0, -1); setStrokes(s); onRefresh(); } else onRefresh(); };
    const rBtn = bar.querySelector('[data-ink-redo]');
    if (rBtn) rBtn.onclick = () => { if (redoSurface(sid)) onRefresh(); };
    bar.querySelectorAll('[data-ink-clear]').forEach((cBtn) => {
      cBtn.onclick = () => {
        const ctrl = getSurfaceCtrl(sid);
        if (ctrl && ctrl.clearWithHistory) ctrl.clearWithHistory();
        else setStrokes([]);
        onRefresh();
      };
    });
    bar.querySelectorAll('[data-ink-settings]').forEach((sBtn) => {
      sBtn.onclick = () => { closeAllInkPopovers(bar); openStylusSettingsModal(onRefresh); };
    });
    const xBtn = bar.querySelector('[data-ink-close]');
    if (xBtn) xBtn.onclick = () => { toolConfig.enabled = false; refreshAllInteractivity(); onRefresh(); };

    // Add to Quick Pen Box (inside popover OR pen box)
    const handleAddPreset = () => {
      if ((toolConfig.penBox || []).length >= 8) { toast('Hộp bút nhanh tối đa 8 cây.'); return; }
      const isHi = toolConfig.tool === 'highlighter';
      const item = isHi
        ? { tool: 'highlighter', penType: 'highlighter', color: toolConfig.hiColor, width: toolConfig.hiWidth, opacity: toolConfig.hiOpacity, label: `Dạ quang ${toolConfig.hiWidth}px` }
        : { tool: 'pen', penType: toolConfig.penType, color: toolConfig.color, width: toolConfig.width, label: `${toolConfig.penType} ${toolConfig.width}px` };
      toolConfig.penBox.push(item);
      toolConfig.penBoxVisible = true;
      toolConfig.penBoxCollapsed = false;
      savePrefs();
      toast('Đã thêm bút vào Hộp bút nhanh.');
      onRefresh();
    };
    bar.querySelectorAll('[data-penbox-add]').forEach((b) => { b.onclick = handleAddPreset; });

    // Bind Quick Pen Box floating widget (sibling of bar inside rootEl)
    const penBox = rootEl.querySelector('.ink-pen-box');
    if (penBox) {
      penBox.addEventListener('pointerdown', (e) => e.stopPropagation());
      const tBtn = penBox.querySelector('[data-penbox-toggle]');
      if (tBtn) tBtn.onclick = () => { toolConfig.penBoxCollapsed = !toolConfig.penBoxCollapsed; savePrefs(); onRefresh(); };
      const aBtn = penBox.querySelector('[data-penbox-add]');
      if (aBtn) aBtn.onclick = handleAddPreset;
      penBox.querySelectorAll('[data-penbox-pick]').forEach((el) => {
        el.onclick = () => {
          const p = toolConfig.penBox[Number(el.dataset.penboxPick)];
          if (!p) return;
          if (p.tool === 'highlighter') {
            toolConfig.tool = 'highlighter'; toolConfig.drawSubTool = 'highlighter';
            toolConfig.hiColor = p.color; toolConfig.hiWidth = p.width;
            if (p.opacity !== undefined) toolConfig.hiOpacity = p.opacity;
          } else {
            toolConfig.tool = 'pen'; toolConfig.drawSubTool = 'pen';
            toolConfig.penType = p.penType || 'fountain';
            toolConfig.color = p.color; toolConfig.width = p.width;
          }
          savePrefs(); refreshAllInteractivity(); onRefresh();
        };
      });
      penBox.querySelectorAll('[data-penbox-del]').forEach((el) => {
        el.onclick = (ev) => {
          ev.stopPropagation();
          const idx = Number(el.dataset.penboxDel);
          if (toolConfig.penBox.length > 1) {
            toolConfig.penBox.splice(idx, 1);
            savePrefs(); onRefresh();
          }
        };
      });
    }
  }

  /* ==================== LENOVO PENCIL HARDWARE HOOKS & SETTINGS MODAL ==================== */
  let lastToolBeforeToggle = 'pen';
  function runConfiguredAction(actionId) {
    if (!toolConfig.enabled || !actionId || actionId === 'off') return;
    if (actionId === 'toggle_eraser') {
      if (toolConfig.tool === 'eraser') {
        toolConfig.tool = lastToolBeforeToggle || 'pen';
      } else {
        lastToolBeforeToggle = toolConfig.tool;
        toolConfig.tool = 'eraser';
      }
      refreshAllInteractivity();
      if (window.OfficeApp && window.OfficeApp.render) window.OfficeApp.render();
      toast(toolConfig.tool === 'eraser' ? 'Bút Lenovo: Chuyển sang Tẩy' : 'Bút Lenovo: Quay về công cụ trước');
    } else if (actionId === 'select') {
      if (toolConfig.tool === 'select') {
        toolConfig.tool = lastToolBeforeToggle || 'pen';
      } else {
        lastToolBeforeToggle = toolConfig.tool;
        toolConfig.tool = 'select';
      }
      refreshAllInteractivity();
      if (window.OfficeApp && window.OfficeApp.render) window.OfficeApp.render();
      toast(toolConfig.tool === 'select' ? 'Bút Lenovo: Chuyển sang Lasso' : 'Bút Lenovo: Quay về công cụ trước');
    } else if (actionId === 'highlighter') {
      toolConfig.tool = 'highlighter'; toolConfig.drawSubTool = 'highlighter';
      refreshAllInteractivity();
      if (window.OfficeApp && window.OfficeApp.render) window.OfficeApp.render();
    } else if (actionId === 'undo') {
      if (undoSurface(lastActiveSurfaceId)) toast('Bút Lenovo: Hoàn tác nét');
    } else if (actionId === 'pen_box') {
      toolConfig.penBoxVisible = !toolConfig.penBoxVisible;
      savePrefs();
      if (window.OfficeApp && window.OfficeApp.render) window.OfficeApp.render();
    }
  }

  function onNativeStylusEvent(kind, state) {
    if (!toolConfig.enabled) return;
    if (kind === 'tail_eraser') {
      if (state === 'down' && !activeTempToolRestore) {
        activeTempToolRestore = toolConfig.tool;
        toolConfig.tool = 'eraser';
        refreshAllInteractivity();
      } else if (state === 'up' && activeTempToolRestore) {
        toolConfig.tool = activeTempToolRestore;
        activeTempToolRestore = null;
        refreshAllInteractivity();
      }
      return;
    }
    if (kind === 'barrel_hold') {
      const act = toolConfig.barrelHoldAction;
      if (act === 'off') return;
      if (state === 'down') {
        if (act === 'temp_eraser' && !activeTempToolRestore) {
          activeTempToolRestore = toolConfig.tool;
          toolConfig.tool = 'eraser';
          refreshAllInteractivity();
        } else if (act === 'temp_lasso' && !activeTempToolRestore) {
          activeTempToolRestore = toolConfig.tool;
          toolConfig.tool = 'select';
          refreshAllInteractivity();
        } else if (act === 'toggle_eraser') {
          runConfiguredAction('toggle_eraser');
        }
      } else if (state === 'up' && activeTempToolRestore) {
        toolConfig.tool = activeTempToolRestore;
        activeTempToolRestore = null;
        refreshAllInteractivity();
      }
      return;
    }
    if (kind === 'double_click') {
      runConfiguredAction(toolConfig.doubleClickAction);
      return;
    }
    if ((kind === 'primary_click' || kind === 'secondary_click') && state === 'down') {
      const now = Date.now();
      if (now - lastNativeClickAt < 400) {
        if (singleClickTimer) { clearTimeout(singleClickTimer); singleClickTimer = null; }
        lastNativeClickAt = 0;
        runConfiguredAction(toolConfig.doubleClickAction);
      } else {
        lastNativeClickAt = now;
        singleClickTimer = setTimeout(() => {
          singleClickTimer = null;
          runConfiguredAction(toolConfig.barrelClickAction);
        }, 280);
      }
    }
  }

  function openStylusSettingsModal(onAfterSave) {
    const A = window.OfficeApp;
    if (!A || !A.showModal) return;
    const selOpt = (cur, list) => list.map(([v, l]) => `<option value="${v}" ${cur === v ? 'selected' : ''}>${l}</option>`).join('');
    A.showModal({
      title: 'Cài đặt Bút Lenovo & Cử chỉ chạm',
      wide: true,
      confirmText: 'Lưu cài đặt',
      body: `
        <div class="stylus-set-grid">
          <div class="stylus-set-card">
            <h4>Nút cứng Bút Lenovo Pencil</h4>
            <div class="form-row">
              <label>Nhấn giữ nút thân bút (Press &amp; Hold)</label>
              <select id="ss-barrel-hold">${selOpt(toolConfig.barrelHoldAction, [['temp_eraser', 'Tạm chuyển sang Tẩy'], ['temp_lasso', 'Tạm chuyển sang Lasso'], ['toggle_eraser', 'Đổi Bút ↔ Tẩy'], ['off', 'Tắt']])}</select>
            </div>
            <div class="form-row">
              <label>Bấm đơn nút thân bút (Primary Click)</label>
              <select id="ss-barrel-click">${selOpt(toolConfig.barrelClickAction, [['toggle_eraser', 'Đổi Bút ↔ Tẩy'], ['select', 'Chuyển sang Lasso'], ['undo', 'Hoàn tác nét'], ['highlighter', 'Bút dạ quang'], ['off', 'Tắt']])}</select>
            </div>
            <div class="form-row">
              <label>Bấm đúp nút thân bút (Double Click)</label>
              <select id="ss-double-click">${selOpt(toolConfig.doubleClickAction, [['toggle_eraser', 'Đổi Bút ↔ Tẩy'], ['select', 'Chuyển sang Lasso'], ['undo', 'Hoàn tác nét'], ['pen_box', 'Ẩn / Hiện Hộp bút nhanh'], ['off', 'Tắt']])}</select>
            </div>
            <div class="stylus-os-note">
              <b>Lưu ý trên máy Lenovo:</b> Đuôi tẩy (nếu bút hỗ trợ) được tự động nhận diện. Các cử chỉ <i>Bóp thân (Squeeze)</i> và <i>Vuốt lên/xuống (Swipe)</i> hiện do hệ điều hành Lenovo khóa lại, không mở cho ứng dụng bên thứ ba.
            </div>
          </div>

          <div class="stylus-set-card">
            <h4>Cử chỉ chạm &amp; Trải nghiệm viết</h4>
            <label class="ink-toggle-row"><span>Chạm <b>2 ngón</b> để Hoàn tác nét (Undo)</span><input type="checkbox" id="ss-2f-undo" ${toolConfig.twoFingerUndo ? 'checked' : ''}></label>
            <label class="ink-toggle-row"><span>Chạm <b>3 ngón</b> để Làm lại nét (Redo)</span><input type="checkbox" id="ss-3f-redo" ${toolConfig.threeFingerRedo ? 'checked' : ''}></label>
            <label class="ink-toggle-row"><span>Giữ bút 0.45s tự nhận dạng hình (Auto-Shape)</span><input type="checkbox" id="ss-hold-snap" ${toolConfig.holdToSnap ? 'checked' : ''}></label>
            <label class="ink-toggle-row"><span>Hiện thanh nổi <b>Hộp bút nhanh</b> bên trái</span><input type="checkbox" id="ss-penbox" ${toolConfig.penBoxVisible ? 'checked' : ''}></label>
            <div class="form-row" style="margin-top:6px;">
              <label>Độ nhạy chống tì tay (Palm Rejection)</label>
              <select id="ss-palm-grace">${selOpt(String(toolConfig.palmGraceMs || 320), [['320', 'Tiêu chuẩn (320ms)'], ['600', 'Chống tì tay mạnh (600ms)']])}</select>
            </div>
          </div>
        </div>
      `,
      onConfirm: () => {
        toolConfig.barrelHoldAction = document.getElementById('ss-barrel-hold').value;
        toolConfig.barrelClickAction = document.getElementById('ss-barrel-click').value;
        toolConfig.doubleClickAction = document.getElementById('ss-double-click').value;
        toolConfig.twoFingerUndo = document.getElementById('ss-2f-undo').checked;
        toolConfig.threeFingerRedo = document.getElementById('ss-3f-redo').checked;
        toolConfig.holdToSnap = document.getElementById('ss-hold-snap').checked;
        toolConfig.penBoxVisible = document.getElementById('ss-penbox').checked;
        toolConfig.palmGraceMs = Number(document.getElementById('ss-palm-grace').value) || 320;
        savePrefs();
        refreshAllInteractivity();
        if (onAfterSave) onAfterSave();
        else if (window.OfficeApp && window.OfficeApp.render) window.OfficeApp.render();
        toast('Đã lưu cài đặt Bút Lenovo & Cử chỉ.');
      }
    });
  }

  window.OfficeInk = {
    toolConfig,
    SHAPE_LIST,
    attachSurface,
    attachPinchZoom,
    drawSingleStroke,
    drawStrokesOnCanvas,
    strokesToSvgOverlay,
    renderInkToolbarHtml,
    bindInkToolbar,
    refreshAllInteractivity,
    closeAllInkPopovers,
    openStylusSettingsModal,
    onNativeStylusEvent,
    undoSurface,
    redoSurface,
    canUndo,
    canRedo,
    getHistory,
    pasteClipboard: () => {
      const c = getSurfaceCtrl(lastActiveSurfaceId);
      return c ? c.pasteClipboard() : false;
    },
    getClipboardCount: () => inkClipboard.length
  };
})();
