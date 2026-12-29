/* Gehihi Office PC v6.1 — Export engine (offline, pure JS) */
(function () {
  'use strict';
  const S = () => window.OfficeStorage;
  const enc = new TextEncoder();
  const esc = (s) => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const safeName = (t) => String(t || 'Tai-lieu').replace(/[\\/:*?"<>|]+/g, '_').trim() || 'Tai-lieu';
  const toast = (m) => window.OfficeApp && window.OfficeApp.toast && window.OfficeApp.toast(m);

  /* ---------- ZIP writer (STORE) ---------- */
  const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc32(u8) { let c = 0xFFFFFFFF; for (let i = 0; i < u8.length; i++) c = CRC[(c ^ u8[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
  function makeZip(entries) { // [{name, data:Uint8Array|string}]
    const parts = [], central = []; let offset = 0;
    entries.forEach((e) => {
      const nameB = enc.encode(e.name); const data = typeof e.data === 'string' ? enc.encode(e.data) : e.data; const crc = crc32(data);
      const lh = new DataView(new ArrayBuffer(30)); lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true); lh.setUint16(8, 0, true);
      lh.setUint16(10, 0, true); lh.setUint16(12, 0x21, true); lh.setUint32(14, crc, true); lh.setUint32(18, data.length, true); lh.setUint32(22, data.length, true); lh.setUint16(26, nameB.length, true); lh.setUint16(28, 0, true);
      parts.push(new Uint8Array(lh.buffer), nameB, data);
      const ch = new DataView(new ArrayBuffer(46)); ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true); ch.setUint16(10, 0, true);
      ch.setUint16(12, 0, true); ch.setUint16(14, 0x21, true); ch.setUint32(16, crc, true); ch.setUint32(20, data.length, true); ch.setUint32(24, data.length, true); ch.setUint16(28, nameB.length, true); ch.setUint32(42, offset, true);
      central.push(new Uint8Array(ch.buffer), nameB);
      offset += 30 + nameB.length + data.length;
    });
    let csize = 0; central.forEach((c) => { csize += c.length; });
    const end = new DataView(new ArrayBuffer(22)); end.setUint32(0, 0x06054b50, true); end.setUint16(8, entries.length, true); end.setUint16(10, entries.length, true); end.setUint32(12, csize, true); end.setUint32(16, offset, true);
    return new Blob([...parts, ...central, new Uint8Array(end.buffer)], { type: 'application/zip' });
  }

  /* ---------- delivery ---------- */
  function blobToBase64(blob) { return new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(String(r.result).split(',')[1] || ''); r.onerror = rej; r.readAsDataURL(blob); }); }
  async function deliver(name, mime, blobOrText) {
    try {
      const blob = blobOrText instanceof Blob ? blobOrText : new Blob([blobOrText], { type: mime + ';charset=utf-8' });
      if (S().hasNative()) { window.NativeOffice.exportFileToDevice(name, mime, await blobToBase64(blob), true); }
      else { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 400); }
      toast('Đã xuất ' + name);
    } catch (err) { showError(err); }
  }
  function showError(err) {
    console.warn('export failed', err);
    if (window.OfficeApp && window.OfficeApp.showModal) window.OfficeApp.showModal({ title: 'Không thể xuất tệp', body: '<p>Có lỗi khi tạo tệp: ' + esc((err && err.message) || err) + '</p>', hideConfirm: true });
    else toast('Không thể xuất tệp');
  }

  /* ---------- image helpers ---------- */
  function loadImg(src) { return new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = () => rej(new Error('img')); i.src = src; }); }
  async function toPng(src, w, h, scale) {
    const img = await loadImg(src); const sc = scale || 2;
    const W = Math.max(1, Math.round((w || img.naturalWidth || 300) * sc)), H = Math.max(1, Math.round((h || img.naturalHeight || 150) * sc));
    const c = document.createElement('canvas'); c.width = W; c.height = H; c.getContext('2d').drawImage(img, 0, 0, W, H);
    const d = c.toDataURL('image/png'); return { bytes: dataUriBytes(d), w: W, h: H };
  }
  function dataUriBytes(d) { const b = atob(d.split(',')[1]); const u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i); return u; }
  async function anyImageToPng(src, w, h) {
    if (/^data:image\/(png|jpeg)/.test(src)) { const img = await loadImg(src); return { bytes: dataUriBytes(src), ext: /jpeg/.test(src) ? 'jpeg' : 'png', w: img.naturalWidth, h: img.naturalHeight }; }
    const p = await toPng(src, w, h, 1.5); return { bytes: p.bytes, ext: 'png', w: p.w, h: p.h };
  }
  const svgUri = (svg) => 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
  const hex = (c, def) => { if (!c) return def; c = String(c).trim(); let m = c.match(/^#([0-9a-f]{6})$/i); if (m) return m[1].toUpperCase(); m = c.match(/^#([0-9a-f])([0-9a-f])([0-9a-f])$/i); if (m) return (m[1] + m[1] + m[2] + m[2] + m[3] + m[3]).toUpperCase(); m = c.match(/rgba?\((\d+)[ ,]+(\d+)[ ,]+(\d+)/i); if (m) return [m[1], m[2], m[3]].map((x) => (+x).toString(16).padStart(2, '0')).join('').toUpperCase(); return def; };

  /* =====================================================================
     DOCX
     ===================================================================== */
  const PAPER = { A4: [11906, 16838], A3: [16838, 23811], A5: [8391, 11906], Letter: [12240, 15840], Legal: [12240, 20160] };
  async function buildDocx(file) {
    const wd = file.wordData || {}; const media = []; let relId = 10; const rels = [];
    const root = document.createElement('div'); root.innerHTML = wd.html || '';
    const numDefs = []; // {ordered}
    const addMedia = async (src, wpx, hpx) => {
      const im = await anyImageToPng(src, wpx, hpx); const id = 'rId' + (++relId); const nm = 'image' + (media.length + 1) + '.' + im.ext;
      media.push({ name: 'word/media/' + nm, data: im.bytes }); rels.push(`<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${nm}"/>`);
      return { id, w: im.w, h: im.h, n: media.length };
    };
    const drawing = (m, wpx, hpx) => {
      const cx = Math.round(wpx * 9525), cy = Math.round(hpx * 9525);
      return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${m.n}" name="Picture ${m.n}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${m.n}" name="image${m.n}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${m.id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
    };
    const px2pt = (v) => { const m = String(v || '').match(/(-?[\d.]+)\s*(px|pt|em|rem)?/); if (!m) return 0; const n = parseFloat(m[1]); return m[2] === 'pt' ? n : m[2] === 'em' || m[2] === 'rem' ? n * 12 : n * 0.75; };
    const fontOf = (v) => String(v || '').split(',')[0].replace(/["']/g, '').trim();
    const rPr = (st) => {
      let x = '';
      if (st.font) x += `<w:rFonts w:ascii="${esc(st.font)}" w:hAnsi="${esc(st.font)}" w:cs="${esc(st.font)}" w:eastAsia="${esc(st.font)}"/>`;
      if (st.b) x += '<w:b/>';
      if (st.i) x += '<w:i/>';
      if (st.s) x += '<w:strike/>';
      if (st.color) x += `<w:color w:val="${st.color}"/>`;
      if (st.size) { const hp = Math.max(2, Math.round(st.size * 2)); x += `<w:sz w:val="${hp}"/><w:szCs w:val="${hp}"/>`; }
      if (st.u) x += '<w:u w:val="single"/>';
      if (st.hl) x += `<w:shd w:val="clear" w:color="auto" w:fill="${st.hl}"/>`;
      if (st.sup) x += '<w:vertAlign w:val="superscript"/>';
      else if (st.sub) x += '<w:vertAlign w:val="subscript"/>';
      return x ? `<w:rPr>${x}</w:rPr>` : '';
    };
    const FONT_SZ_MAP = [8, 10, 12, 14, 18, 24, 36];
    const styleFrom = (el, st) => {
      const n = Object.assign({}, st); const tag = el.tagName; const s = el.style || {};
      if (tag === 'B' || tag === 'STRONG') n.b = true; if (tag === 'I' || tag === 'EM') n.i = true; if (tag === 'U') n.u = true;
      if (tag === 'S' || tag === 'STRIKE' || tag === 'DEL' || (el.classList && el.classList.contains('tc-del'))) n.s = true;
      if (tag === 'SUP') n.sup = true; if (tag === 'SUB') n.sub = true; if (tag === 'MARK') n.hl = 'FFFF00'; if (tag === 'A') { n.color = '0563C1'; n.u = true; }
      if (tag === 'CODE' || tag === 'PRE') n.font = 'Consolas';
      if (s.fontWeight && (s.fontWeight === 'bold' || +s.fontWeight >= 600)) n.b = true; if (s.fontStyle === 'italic') n.i = true;
      const td = s.textDecorationLine || s.textDecoration || ''; if (/underline/.test(td)) n.u = true; if (/line-through/.test(td)) n.s = true;
      if (s.color) n.color = hex(s.color, n.color);
      if (el.getAttribute && el.getAttribute('color')) n.color = hex(el.getAttribute('color'), n.color);
      if (s.backgroundColor) n.hl = hex(s.backgroundColor, n.hl);
      if (s.fontFamily) n.font = fontOf(s.fontFamily);
      if (s.fontSize) { const p = px2pt(s.fontSize); if (p) n.size = p; }
      if (tag === 'FONT' && el.getAttribute) {
        const fsz = parseInt(el.getAttribute('size'), 10);
        if (fsz >= 1 && fsz <= 7) n.size = FONT_SZ_MAP[fsz - 1];
      }
      if (el.getAttribute && el.getAttribute('face')) n.font = fontOf(el.getAttribute('face'));
      return n;
    };
    const run = (t, st) => t ? `<w:r>${rPr(st)}<w:t xml:space="preserve">${esc(t)}</w:t></w:r>` : '';
    async function inline(node, st, ctx) {
      let out = '';
      for (const c of Array.from(node.childNodes)) {
        if (c.nodeType === 3) { out += run(c.nodeValue.replace(/\s+/g, ' '), st); continue; }
        if (c.nodeType !== 1) continue; const tag = c.tagName;
        if (tag === 'BR') { out += '<w:r><w:br/></w:r>'; continue; }
        if (c.classList.contains('page-break')) { out += '<w:r><w:br w:type="page"/></w:r>'; continue; }
        if (tag === 'IMG') { try { const src = c.getAttribute('src') || ''; const w = parseFloat(c.getAttribute('width')) || parseFloat(c.style.width) || c.width || 300; const h = parseFloat(c.getAttribute('height')) || parseFloat(c.style.height) || c.height || 0; const m = await addMedia(src, w, h || 0); out += drawing(m, w, h || w * m.h / m.w); } catch (e) { out += run('[Hình ảnh]', st); } continue; }
        if (tag === 'SVG' || tag === 'svg' || c.classList.contains('doc-vector-shape') || c.classList.contains('latex-math-node') || c.querySelector && c.querySelector('.katex') && !c.closest('.katex')) {
          const txt = c.classList.contains('latex-math-node') ? (c.getAttribute('data-latex') || c.textContent) : '';
          if (txt) { out += run(' ' + txt + ' ', Object.assign({}, st, { font: 'Cambria Math', i: true })); continue; }
          const svg = tag.toLowerCase() === 'svg' ? c : c.querySelector('svg');
          if (svg) {
            try {
              const vb = (svg.getAttribute('viewBox') || '').trim().split(/[\s,]+/).map(Number);
              const bb = svg.getBoundingClientRect ? svg.getBoundingClientRect() : { width: 0, height: 0 };
              const w = parseFloat(svg.getAttribute('width')) || parseFloat(svg.style && svg.style.width) || (vb.length === 4 && vb[2] > 0 ? vb[2] : 0) || bb.width || 200;
              const h = parseFloat(svg.getAttribute('height')) || parseFloat(svg.style && svg.style.height) || (vb.length === 4 && vb[3] > 0 ? vb[3] : 0) || bb.height || 100;
              const clone = svg.cloneNode(true);
              if (!clone.getAttribute('xmlns')) clone.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
              clone.setAttribute('width', String(w));
              clone.setAttribute('height', String(h));
              const m = await addMedia(svgUri(new XMLSerializer().serializeToString(clone)), w, h);
              out += drawing(m, w, h);
            } catch (e) { out += run(c.textContent, st); }
            continue;
          }
        }
        if (tag === 'A' && c.getAttribute('href')) {
          const id = 'rId' + (++relId); rels.push(`<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${esc(c.getAttribute('href'))}" TargetMode="External"/>`);
          out += `<w:hyperlink r:id="${id}">${await inline(c, styleFrom(c, st), ctx)}</w:hyperlink>`; continue;
        }
        if (tag === 'INPUT') { out += run(c.checked ? '☑ ' : '☐ ', st); continue; }
        out += await inline(c, styleFrom(c, st), ctx);
      }
      return out;
    }
    const jc = (a) => ({ center: 'center', right: 'right', justify: 'both', left: 'left', end: 'right' }[a] || '');
    function pPr(el, pStyleXml, numPrXml) {
      // Strict ECMA-376 CT_PPr order: pStyle -> numPr -> pBdr -> shd -> spacing -> ind -> jc
      const s = (el && el.style) || {};
      let x = (pStyleXml || '') + (numPrXml || '');
      if (s.borderLeft) x += `<w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="${hex(s.borderLeftColor, '999999')}"/></w:pBdr>`;
      const bg = s.backgroundColor && hex(s.backgroundColor);
      if (bg) x += `<w:shd w:val="clear" w:color="auto" w:fill="${bg}"/>`;
      const sp = [];
      if (s.marginTop) sp.push(`w:before="${Math.round(Math.max(0, px2pt(s.marginTop)) * 20)}"`);
      if (s.marginBottom) sp.push(`w:after="${Math.round(Math.max(0, px2pt(s.marginBottom)) * 20)}"`);
      const lh = parseFloat(s.lineHeight);
      if (lh && lh < 5) sp.push(`w:line="${Math.round(lh * 240)}" w:lineRule="auto"`);
      if (sp.length) x += `<w:spacing ${sp.join(' ')}/>`;
      const ml = Math.round(px2pt(s.marginLeft || s.paddingLeft) * 20);
      const ti = parseFloat(s.textIndent) ? Math.round(px2pt(s.textIndent) * 20) : 0;
      if (ml || ti) x += `<w:ind${ml > 0 ? ` w:left="${ml}"` : ''}${ti > 0 ? ` w:firstLine="${ti}"` : ti < 0 ? ` w:hanging="${-ti}"` : ''}/>`;
      const j = jc(s.textAlign);
      if (j) x += `<w:jc w:val="${j}"/>`;
      return x ? `<w:pPr>${x}</w:pPr>` : '';
    }
    const HSTYLE = { H1: 'Heading1', H2: 'Heading2', H3: 'Heading3', H4: 'Heading4' };
    async function table(t) {
      const rows = Array.from(t.rows); const grid = []; const span = {}; let ncols = 0;
      rows.forEach((r) => { let n = 0; Array.from(r.cells).forEach((c) => { n += c.colSpan || 1; }); ncols = Math.max(ncols, n); });
      const tw = 9000, cw = Math.floor(tw / Math.max(1, ncols)); for (let i = 0; i < ncols; i++) grid.push(`<w:gridCol w:w="${cw}"/>`);
      let x = `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((b) => `<w:${b} w:val="single" w:sz="4" w:space="0" w:color="808080"/>`).join('')}</w:tblBorders></w:tblPr><w:tblGrid>${grid.join('')}</w:tblGrid>`;
      for (let ri = 0; ri < rows.length; ri++) {
        x += '<w:tr>'; let col = 0;
        for (const c of Array.from(rows[ri].cells)) {
          while (span[ri + ':' + col]) { x += `<w:tc><w:tcPr><w:tcW w:w="${cw}" w:type="dxa"/><w:vMerge/></w:tcPr><w:p/></w:tc>`; col++; }
          const cs = c.colSpan || 1, rs = c.rowSpan || 1; let tcp = `<w:tcW w:w="${cw * cs}" w:type="dxa"/>`;
          if (cs > 1) tcp += `<w:gridSpan w:val="${cs}"/>`;
          if (rs > 1) { tcp += '<w:vMerge w:val="restart"/>'; for (let k = 1; k < rs; k++) for (let j = 0; j < cs; j++) span[(ri + k) + ':' + (col + j)] = true; }
          const bg = c.style.backgroundColor && hex(c.style.backgroundColor); if (bg) tcp += `<w:shd w:val="clear" w:color="auto" w:fill="${bg}"/>`;
          const st0 = c.tagName === 'TH' ? { b: true } : {}; const body = await blocks(c, styleFrom(c, st0)); x += `<w:tc><w:tcPr>${tcp}</w:tcPr>${body || '<w:p/>'}</w:tc>`; col += cs;
        }
        while (span[ri + ':' + col]) { x += `<w:tc><w:tcPr><w:tcW w:w="${cw}" w:type="dxa"/><w:vMerge/></w:tcPr><w:p/></w:tc>`; col++; }
        x += '</w:tr>';
      }
      return x + '</w:tbl><w:p/>';
    }
    async function blocks(parent, st, listCtx) {
      let out = ''; let loose = '';
      const flush = () => { if (loose.trim()) out += `<w:p>${loose}</w:p>`; loose = ''; };
      for (const c of Array.from(parent.childNodes)) {
        if (c.nodeType === 3) { loose += run(c.nodeValue.replace(/\s+/g, ' '), st); continue; }
        if (c.nodeType !== 1) continue; const tag = c.tagName;
        if (/^(P|DIV|H[1-6]|BLOCKQUOTE|PRE|LI|FIGURE|SECTION|ARTICLE|ASIDE)$/.test(tag) && !c.querySelector('table, ul, ol, p, div, h1, h2, h3, blockquote') || tag === 'P' || /^H[1-6]$/.test(tag)) {
          flush();
          if (c.classList.contains('page-break')) { out += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'; continue; }
          let sty = ''; if (HSTYLE[tag]) sty = `<w:pStyle w:val="${HSTYLE[tag]}"/>`; else if (tag === 'BLOCKQUOTE') sty = '<w:pStyle w:val="Quote"/>';
          let s2 = styleFrom(c, st); if (tag === 'PRE') s2.font = 'Consolas';
          out += `<w:p>${pPr(c, sty, '')}${await inline(c, s2, {})}</w:p>`; continue;
        }
        if (tag === 'UL' || tag === 'OL') { flush(); const ordered = tag === 'OL'; numDefs.push(ordered); const numId = numDefs.length; out += await listBlocks(c, st, numId, 0); continue; }
        if (tag === 'TABLE') { flush(); out += await table(c); continue; }
        if (tag === 'HR') { flush(); out += '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="808080"/></w:pBdr></w:pPr></w:p>'; continue; }
        if (c.classList.contains('page-break')) { flush(); out += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'; continue; }
        if (/^(DIV|SECTION|ARTICLE|ASIDE|FIGURE|DETAILS|BLOCKQUOTE|PRE|LI|MAIN)$/.test(tag)) { flush(); const inner = await blocks(c, styleFrom(c, st)); out += inner; continue; }
        loose += await inline({ childNodes: [c] }, st, {});
      }
      flush(); return out;
    }
    async function listBlocks(list, st, numId, lvl) {
      let out = '';
      for (const li of Array.from(list.children)) {
        if (li.tagName !== 'LI') continue;
        let txt = ''; for (const c of Array.from(li.childNodes)) { if (c.nodeType === 1 && /^(UL|OL)$/.test(c.tagName)) continue; txt += await inline({ childNodes: [c] }, styleFrom(li, st), {}); }
        out += `<w:p>${pPr(li, '', `<w:numPr><w:ilvl w:val="${lvl}"/><w:numId w:val="${numId}"/></w:numPr>`)}${txt}</w:p>`;
        for (const c of Array.from(li.children)) if (/^(UL|OL)$/.test(c.tagName)) { numDefs.push(c.tagName === 'OL'); out += await listBlocks(c, st, numDefs.length, Math.min(lvl + 1, 8)); }
      }
      return out;
    }
    let body = await blocks(root, {});
    if (wd.watermark && (wd.watermark.text || typeof wd.watermark === 'string')) body = `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${run('— ' + (wd.watermark.text || wd.watermark) + ' —', { color: 'BFBFBF', b: true, size: 20 })}</w:p>` + body;
    const ps = PAPER[wd.paperSize] || PAPER.A4; let [pw, ph] = ps; const land = wd.orientation === 'landscape'; if (land) [pw, ph] = [ph, pw];
    const mg = wd.customMarginsCm || {}; const cm = (v, d) => Math.round((Number.isFinite(+v) && v !== undefined && v !== null && v !== '' ? +v : d) * 567);
    const mt = cm(mg.top, 2.54), mb = cm(mg.bottom, 2.54), ml = cm(mg.left, 2.54), mr = cm(mg.right, 2.54);
    const hasHdr = !!(wd.header && String(wd.header).replace(/<[^>]*>/g, '').trim()), hasFtr = !!(wd.footer && String(wd.footer).replace(/<[^>]*>/g, '').trim());
    const extra = [];
    if (hasHdr) { rels.push('<Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>'); extra.push({ name: 'word/header1.xml', data: wrap('hdr', `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${run(S().stripTags(wd.header), {})}</w:p>`) }); }
    if (hasFtr) { rels.push('<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>'); extra.push({ name: 'word/footer1.xml', data: wrap('ftr', `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${run(S().stripTags(wd.footer), {})}<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`) }); }
    function wrap(tag, inner) { return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${tag} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${inner}</w:${tag}>`; }
    const cols = wd.columns > 1 ? `<w:cols w:num="${wd.columns}" w:space="720"/>` : '';
    const sect = `<w:sectPr>${hasHdr ? '<w:headerReference w:type="default" r:id="rId8"/>' : ''}${hasFtr ? '<w:footerReference w:type="default" r:id="rId9"/>' : ''}<w:pgSz w:w="${pw}" w:h="${ph}"${land ? ' w:orient="landscape"' : ''}/><w:pgMar w:top="${mt}" w:right="${mr}" w:bottom="${mb}" w:left="${ml}" w:header="708" w:footer="708" w:gutter="0"/>${cols}</w:sectPr>`;
    const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
    const doc = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body || '<w:p/>'}${sect}</w:body></w:document>`;
    const hs = (id, name, sz, color) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="${id.slice(-1) - 1}"/></w:pPr><w:rPr><w:b/><w:color w:val="${color}"/><w:sz w:val="${sz}"/></w:rPr></w:style>`;
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman" w:eastAsia="Times New Roman"/><w:sz w:val="26"/><w:lang w:val="vi-VN"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>${hs('Heading1', 'heading 1', 40, '185ABD')}${hs('Heading2', 'heading 2', 32, '185ABD')}${hs('Heading3', 'heading 3', 28, '333333')}${hs('Heading4', 'heading 4', 26, '333333')}<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:ind w:left="720"/></w:pPr><w:rPr><w:i/><w:color w:val="595959"/></w:rPr></w:style></w:styles>`;
    const fmts = ['decimal', 'lowerLetter', 'lowerRoman'];
    const absN = numDefs.map((ord, i) => `<w:abstractNum w:abstractNumId="${i}"><w:multiLevelType w:val="hybridMultilevel"/>${[0, 1, 2, 3, 4, 5, 6, 7, 8].map((l) => `<w:lvl w:ilvl="${l}"><w:start w:val="1"/><w:numFmt w:val="${ord ? fmts[l % 3] : 'bullet'}"/><w:lvlText w:val="${ord ? '%' + (l + 1) + '.' : ['•', '○', '▪'][l % 3]}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 + l * 360}" w:hanging="360"/></w:pPr></w:lvl>`).join('')}</w:abstractNum>`).join('');
    const nums = numDefs.map((_, i) => `<w:num w:numId="${i + 1}"><w:abstractNumId w:val="${i}"/></w:num>`).join('');
    const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${absN}${nums}</w:numbering>`;
    const exts = new Set(media.map((m) => m.name.split('.').pop()));
    const ct = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${exts.has('png') ? '<Default Extension="png" ContentType="image/png"/>' : ''}${exts.has('jpeg') ? '<Default Extension="jpeg" ContentType="image/jpeg"/>' : ''}<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>${hasHdr ? '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' : ''}${hasFtr ? '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' : ''}</Types>`;
    const docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>${rels.join('')}</Relationships>`;
    return makeZip([
      { name: '[Content_Types].xml', data: ct },
      { name: '_rels/.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>' },
      { name: 'word/document.xml', data: doc }, { name: 'word/styles.xml', data: styles }, { name: 'word/numbering.xml', data: numbering },
      { name: 'word/_rels/document.xml.rels', data: docRels }, ...extra, ...media
    ]);
  }

  /* =====================================================================
     PPTX
     ===================================================================== */
  const PRST = {
    rect: 'rect', roundRect: 'roundRect', snipRect: 'snip2SameRect', pill: 'roundRect',
    circle: 'ellipse', ellipse: 'ellipse', triangle: 'triangle', rightTriangle: 'rtTriangle',
    diamond: 'diamond', parallelogram: 'parallelogram', trapezoid: 'trapezoid',
    pentagon: 'pentagon', hexagon: 'hexagon', octagon: 'octagon', donut: 'donut',
    frame: 'frame', cross: 'plus',
    heart: 'heart', lightning: 'lightningBolt', moonShape: 'moon', cloud: 'cloud',
    drop: 'teardrop',
    arrow: 'rightArrow', arrowLeft: 'leftArrow', arrowUp: 'upArrow', arrowDown: 'downArrow',
    arrowLR: 'leftRightArrow', arrowUD: 'upDownArrow', chevron: 'chevron',
    notchedArrow: 'notchedRightArrow', bentArrow: 'bentArrow',
    flowProcess: 'flowChartProcess', flowDecision: 'flowChartDecision',
    flowData: 'flowChartInputOutput', flowTerminator: 'flowChartTerminator',
    flowDocument: 'flowChartDocument', flowDatabase: 'flowChartMagneticDisk',
    flowManual: 'flowChartManualInput',
    star4: 'star4', star: 'star5', star6: 'star6', burst12: 'star12',
    ribbonBanner: 'ribbon2',
    callout: 'wedgeRectCallout', calloutOval: 'wedgeEllipseCallout', calloutCloud: 'cloudCallout',
    line: 'line', arrowLine: 'line'
  };
  async function buildPptx(file) {
    const pd = file.pptData || { slides: [] }; const wide = pd.aspect !== '4:3';
    const SW = wide ? 12192000 : 9144000, SH = wide ? 6858000 : 6858000, PW = 960, PH = wide ? 540 : 720; const k = SW / PW, kv = SH / PH;
    const media = []; const files = []; const slideCt = []; const presRels = []; const presIds = [];
    const emu = (v) => Math.round(v * k), emv = (v) => Math.round(v * kv);
    const solid = (c) => `<a:solidFill><a:srgbClr val="${hex(c, '000000')}"/></a:solidFill>`;
    function gradOf(el) {
      const g = el.fillGrad && el.fillGrad !== 'none' ? (typeof el.fillGrad === 'string' ? ((window.OfficePPT.GRADIENT_PRESETS.find((x) => x.id === el.fillGrad) || {}).stops) : el.fillGrad) : null;
      return Array.isArray(g) && g.length >= 2 ? g : null;
    }
    const gradXml = (stops, ang) => `<a:gradFill rotWithShape="1"><a:gsLst>${stops.map((c, i) => `<a:gs pos="${Math.round(i * 100000 / (stops.length - 1))}"><a:srgbClr val="${hex(c, '000000')}"/></a:gs>`).join('')}</a:gsLst><a:lin ang="${ang || 2700000}" scaled="0"/></a:gradFill>`;
    const fillXml = (el) => { const g = gradOf(el); if (g) return gradXml(g); return el.fill && el.fill !== 'transparent' && el.fill !== 'none' ? solid(el.fill) : '<a:noFill/>'; };
    const lineXml = (el) => { const has = el.stroke && el.stroke !== 'transparent'; if (!has) return '<a:ln><a:noFill/></a:ln>'; const dash = el.strokeStyle === 'dashed' ? '<a:prstDash val="dash"/>' : el.strokeStyle === 'dotted' ? '<a:prstDash val="sysDot"/>' : ''; return `<a:ln w="${Math.round((el.strokeWidth != null ? el.strokeWidth : 2) * 9525)}">${solid(el.stroke)}${dash}</a:ln>`; };
    const xfrm = (el) => `<a:xfrm${el.rotation ? ` rot="${Math.round(el.rotation * 60000)}"` : ''}${el.flipX ? ' flipH="1"' : ''}${el.flipY ? ' flipV="1"' : ''}><a:off x="${emu(el.x || 0)}" y="${emv(el.y || 0)}"/><a:ext cx="${Math.max(1, emu(el.w || 10))}" cy="${Math.max(1, emv(el.h || 10))}"/></a:xfrm>`;
    const paras = (el, defAlign) => {
      const lines = String(el.text || '').split('\n'); const al = { center: 'ctr', right: 'r', justify: 'just', left: 'l' }[el.align || defAlign] || 'l';
      const sz = Math.round((el.fontSize || 20) * 75);
      const rp = `sz="${sz}"${el.bold ? ' b="1"' : ''}${el.italic ? ' i="1"' : ''}${el.underline ? ' u="sng"' : ''} lang="vi-VN"`;
      const font = el.fontFamily ? String(el.fontFamily).split(',')[0].replace(/["']/g, '').trim() : 'Calibri';
      return lines.map((t) => t === ''
        ? `<a:p><a:pPr algn="${al}"/><a:endParaRPr lang="vi-VN" sz="${sz}"/></a:p>`
        : `<a:p><a:pPr algn="${al}"/><a:r><a:rPr ${rp} dirty="0">${solid(el.color || '#000000')}<a:latin typeface="${esc(font)}"/><a:cs typeface="${esc(font)}"/></a:rPr><a:t>${esc(t)}</a:t></a:r></a:p>`).join('');
    };
    const anchor = (el) => el.type === 'shape' ? 'ctr' : ({ top: 't', bottom: 'b', middle: 'ctr', center: 'ctr' }[el.vAlign] || 't');
    let shapeSeq = 1;
    const grpSpPr = '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';
    const slideCount = pd.slides.length;
    for (let si = 0; si < slideCount; si++) {
      const sl = pd.slides[si]; const rels = [`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>`];
      let rid = 1; let tree = ''; shapeSeq = 1;
      let bg = '';
      if (sl.bgGrad && sl.bgGrad !== 'none') { const g = typeof sl.bgGrad === 'string' ? ((window.OfficePPT.GRADIENT_PRESETS.find((x) => x.id === sl.bgGrad) || {}).stops) : sl.bgGrad; if (Array.isArray(g) && g.length >= 2) bg = `<p:bg><p:bgPr>${gradXml(g, 5400000)}<a:effectLst/></p:bgPr></p:bg>`; }
      if (!bg && sl.bg) bg = `<p:bg><p:bgPr>${solid(sl.bg)}<a:effectLst/></p:bgPr></p:bg>`;
      const addPic = async (src, el, w, h) => {
        const im = await anyImageToPng(src, w, h); const n = 'img_' + (media.length + 1) + '.' + im.ext; media.push({ name: 'ppt/media/' + n, data: im.bytes, ext: im.ext });
        const id = 'rId' + (++rid); rels.push(`<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${n}"/>`);
        return `<p:pic><p:nvPicPr><p:cNvPr id="${++shapeSeq}" name="Picture ${shapeSeq}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(el)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
      };
      if (sl.bgImage) { try { tree += await addPic(sl.bgImage, { x: 0, y: 0, w: PW, h: PH }, PW, PH); } catch (e) { /* skip */ } }
      for (const el of sl.elements || []) {
        try {
          if (el.type === 'text') {
            tree += `<p:sp><p:nvSpPr><p:cNvPr id="${++shapeSeq}" name="TextBox ${shapeSeq}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(el)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fillXml(el)}${lineXml(el)}</p:spPr><p:txBody><a:bodyPr wrap="square" rtlCol="0" anchor="${anchor(el)}"><a:noAutofit/></a:bodyPr><a:lstStyle/>${paras(el, 'left')}</p:txBody></p:sp>`;
          } else if (el.type === 'shape') {
            const prst = PRST[el.shape];
            if (el.shape === 'line' || el.shape === 'arrowLine') {
              const lw = Math.round((el.strokeWidth || 3) * 9525);
              const c = el.stroke && el.stroke !== 'transparent' ? el.stroke : (el.fill && el.fill !== 'transparent' ? el.fill : '#185ABD');
              const dash = el.strokeStyle === 'dashed' ? '<a:prstDash val="dash"/>' : el.strokeStyle === 'dotted' ? '<a:prstDash val="sysDot"/>' : '';
              tree += `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${++shapeSeq}" name="Line ${shapeSeq}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm(el)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="${lw}">${solid(c)}${dash}${el.shape === 'arrowLine' ? '<a:tailEnd type="triangle"/>' : ''}</a:ln></p:spPr></p:cxnSp>`;
            } else if (prst) {
              const adj = (el.shape === 'roundRect' || el.shape === 'pill') ? `<a:avLst><a:gd name="adj" fmla="val ${el.shape === 'pill' ? 50000 : Math.min(50000, Math.round((el.radius || 12) / Math.max(1, Math.min(el.w, el.h)) * 100000))}"/></a:avLst>` : '<a:avLst/>';
              const tx = el.text ? `<p:txBody><a:bodyPr wrap="square" anchor="${anchor(el)}"><a:noAutofit/></a:bodyPr><a:lstStyle/>${paras(el, 'center')}</p:txBody>` : '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="vi-VN"/></a:p></p:txBody>';
              tree += `<p:sp><p:nvSpPr><p:cNvPr id="${++shapeSeq}" name="Shape ${shapeSeq}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(el)}<a:prstGeom prst="${prst}">${adj}</a:prstGeom>${fillXml(el)}${lineXml(el)}</p:spPr>${tx}</p:sp>`;
            } else {
              const svg = window.OfficePPT.renderShapeSvg(Object.assign({}, el, { text: '' }));
              const full = /<svg/i.test(svg) ? svg : `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${el.w} ${el.h}" width="${el.w}" height="${el.h}"><rect width="${el.w}" height="${el.h}" rx="${el.radius || 12}" fill="${el.fill || 'none'}" stroke="${el.stroke || 'none'}" stroke-width="${el.strokeWidth || 0}"/></svg>`;
              let fixed = full.includes('xmlns=') ? full : full.replace('<svg', '<svg xmlns="http://www.w3.org/2000/svg"');
              fixed = fixed.replace(/width="100%"/, `width="${Math.max(1, Math.round(el.w))}"`).replace(/height="100%"/, `height="${Math.max(1, Math.round(el.h))}"`);
              tree += await addPic(svgUri(fixed), Object.assign({}, el, { rotation: el.rotation }), el.w, el.h);
              if (el.text) tree += `<p:sp><p:nvSpPr><p:cNvPr id="${++shapeSeq}" name="Text ${shapeSeq}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(el)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" anchor="ctr"/><a:lstStyle/>${paras(el, 'center')}</p:txBody></p:sp>`;
            }
          } else if (el.type === 'image' && el.src) {
            tree += await addPic(el.src, el, el.w, el.h);
          } else if (el.type === 'chart' && el.chart) {
            const svg = window.OfficeTools ? window.OfficeTools.renderChartSvg(el.chart, el.w, el.h) : null;
            if (svg) tree += await addPic(svgUri(svg), el, el.w, el.h);
          } else if (el.type === 'table' && el.table) {
            const rows = el.table.rows || []; const nc = Math.max(1, ...rows.map((r) => r.length)); const cw = Math.floor(emu(el.w) / nc), rh = Math.floor(emv(el.h) / Math.max(1, rows.length));
            const cell = (t, hd) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="vi-VN" sz="${Math.round((el.fontSize || 16) * 75)}"${hd ? ' b="1"' : ''}>${solid(hd ? (el.table.headerColor || '#FFFFFF') : (el.color || '#222222'))}</a:rPr><a:t>${esc(t)}</a:t></a:r></a:p></a:txBody><a:tcPr>${['L', 'R', 'T', 'B'].map((s) => `<a:ln${s} w="9525">${solid('#9CA3AF')}</a:ln${s}>`).join('')}${solid(hd ? (el.table.headerBg || '#185ABD') : '#FFFFFF')}</a:tcPr></a:tc>`;
            tree += `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${++shapeSeq}" name="Table ${shapeSeq}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${emu(el.x)}" y="${emv(el.y)}"/><a:ext cx="${cw * nc}" cy="${rh * rows.length}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/><a:tblGrid>${Array.from({ length: nc }, () => `<a:gridCol w="${cw}"/>`).join('')}</a:tblGrid>${rows.map((r, ri) => `<a:tr h="${rh}">${Array.from({ length: nc }, (_, ci) => cell(r[ci] || '', ri === 0)).join('')}</a:tr>`).join('')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
          }
        } catch (e) { console.warn('pptx el skipped', e); }
      }
      if (sl.notes && String(sl.notes).trim()) {
        const nid = 'rId' + (++rid); rels.push(`<Relationship Id="${nid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide${si + 1}.xml"/>`);
        files.push({ name: `ppt/notesSlides/notesSlide${si + 1}.xml`, data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>${grpSpPr}<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${String(sl.notes).split('\n').map((t) => `<a:p><a:r><a:rPr lang="vi-VN"/><a:t>${esc(t)}</a:t></a:r></a:p>`).join('')}</p:txBody></p:sp></p:spTree></p:cSld></p:notes>` });
        files.push({ name: `ppt/notesSlides/_rels/notesSlide${si + 1}.xml.rels`, data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide${si + 1}.xml"/></Relationships>` });
        slideCt.push(`<Override PartName="/ppt/notesSlides/notesSlide${si + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`);
      }
      const trans = sl.transition && sl.transition !== 'none' ? '<p:transition spd="med"><p:fade/></p:transition>' : '';
      files.push({ name: `ppt/slides/slide${si + 1}.xml`, data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"${sl.hidden ? ' show="0"' : ''}><p:cSld>${bg}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>${grpSpPr}${tree}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${trans}</p:sld>` });
      files.push({ name: `ppt/slides/_rels/slide${si + 1}.xml.rels`, data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>` });
      slideCt.push(`<Override PartName="/ppt/slides/slide${si + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`);
      presRels.push(`<Relationship Id="rId${si + 10}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${si + 1}.xml"/>`);
      presIds.push(`<p:sldId id="${256 + si}" r:id="rId${si + 10}"/>`);
    }
    const NSP = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
    const emptyTree = `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>${grpSpPr}</p:spTree></p:cSld>`;
    const theme = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Gehihi"><a:themeElements><a:clrScheme name="Gehihi"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F2937"/></a:dk2><a:lt2><a:srgbClr val="F3F4F6"/></a:lt2><a:accent1><a:srgbClr val="185ABD"/></a:accent1><a:accent2><a:srgbClr val="06B6D4"/></a:accent2><a:accent3><a:srgbClr val="6366F1"/></a:accent3><a:accent4><a:srgbClr val="F59E0B"/></a:accent4><a:accent5><a:srgbClr val="059669"/></a:accent5><a:accent6><a:srgbClr val="EC4899"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Gehihi"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Gehihi"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="28575"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>';
    const clrMap = '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';
    const hasNotes = files.some((f) => f.name.startsWith('ppt/notesSlides/notesSlide'));
    const exts = new Set(media.map((m) => m.ext));
    const ct = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${exts.has('png') ? '<Default Extension="png" ContentType="image/png"/>' : ''}${exts.has('jpeg') ? '<Default Extension="jpeg" ContentType="image/jpeg"/>' : ''}<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>${hasNotes ? '<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/><Override PartName="/ppt/theme/theme2.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' : ''}${slideCt.join('')}</Types>`;
    const R = (id, t, tg) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${t}" Target="${tg}"/>`;
    const hdr = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    const RS = (x) => `${hdr}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${x}</Relationships>`;
    const pres = `${hdr}<p:presentation ${NSP}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>${hasNotes ? '<p:notesMasterIdLst><p:notesMasterId r:id="rId3"/></p:notesMasterIdLst>' : ''}<p:sldIdLst>${presIds.join('')}</p:sldIdLst><p:sldSz cx="${SW}" cy="${SH}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`;
    const out = [
      { name: '[Content_Types].xml', data: ct },
      { name: '_rels/.rels', data: RS(R('rId1', 'officeDocument', 'ppt/presentation.xml')) },
      { name: 'ppt/presentation.xml', data: pres },
      { name: 'ppt/_rels/presentation.xml.rels', data: RS(R('rId1', 'slideMaster', 'slideMasters/slideMaster1.xml') + R('rId2', 'theme', 'theme/theme1.xml') + (hasNotes ? R('rId3', 'notesMaster', 'notesMasters/notesMaster1.xml') : '') + presRels.join('')) },
      { name: 'ppt/slideMasters/slideMaster1.xml', data: `${hdr}<p:sldMaster ${NSP}>${emptyTree}${clrMap}<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>` },
      { name: 'ppt/slideMasters/_rels/slideMaster1.xml.rels', data: RS(R('rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml') + R('rId2', 'theme', '../theme/theme1.xml')) },
      { name: 'ppt/slideLayouts/slideLayout1.xml', data: `${hdr}<p:sldLayout ${NSP} type="blank" preserve="1">${emptyTree}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>` },
      { name: 'ppt/slideLayouts/_rels/slideLayout1.xml.rels', data: RS(R('rId1', 'slideMaster', '../slideMasters/slideMaster1.xml')) },
      { name: 'ppt/theme/theme1.xml', data: theme }
    ];
    if (hasNotes) {
      out.push({ name: 'ppt/notesMasters/notesMaster1.xml', data: `${hdr}<p:notesMaster ${NSP}>${emptyTree}${clrMap}</p:notesMaster>` });
      out.push({ name: 'ppt/notesMasters/_rels/notesMaster1.xml.rels', data: RS(R('rId1', 'theme', '../theme/theme2.xml')) });
      out.push({ name: 'ppt/theme/theme2.xml', data: theme });
    }
    return makeZip(out.concat(files, media.map((m) => ({ name: m.name, data: m.data }))));
  }

  /* =====================================================================
     Text-like formats
     ===================================================================== */
  function htmlToMarkdown(html) {
    const root = document.createElement('div'); root.innerHTML = html || '';
    const walk = (n, ctx) => {
      if (n.nodeType === 3) return n.nodeValue.replace(/\s+/g, ' ');
      if (n.nodeType !== 1) return ''; const kids = () => Array.from(n.childNodes).map((c) => walk(c, ctx)).join(''); const t = n.tagName;
      if (/^H[1-6]$/.test(t)) return '\n\n' + '#'.repeat(+t[1]) + ' ' + kids().trim() + '\n\n';
      if (t === 'P' || t === 'DIV') return '\n\n' + kids().trim() + '\n\n'; if (t === 'BR') return '  \n';
      if (t === 'B' || t === 'STRONG') return '**' + kids() + '**'; if (t === 'I' || t === 'EM') return '*' + kids() + '*';
      if (t === 'S' || t === 'DEL') return '~~' + kids() + '~~'; if (t === 'CODE') return '`' + kids() + '`'; if (t === 'PRE') return '\n\n```\n' + n.textContent + '\n```\n\n';
      if (t === 'A') return '[' + kids() + '](' + (n.getAttribute('href') || '') + ')'; if (t === 'IMG') return '![' + (n.alt || 'image') + '](' + (/^data:/.test(n.src) ? 'image-embedded' : n.src) + ')';
      if (t === 'BLOCKQUOTE') return '\n\n> ' + kids().trim().replace(/\n/g, '\n> ') + '\n\n'; if (t === 'HR') return '\n\n---\n\n';
      if (t === 'UL' || t === 'OL') { let i = 0; return '\n' + Array.from(n.children).map((li) => { i++; return (ctx.d ? '  '.repeat(ctx.d) : '') + (t === 'OL' ? i + '. ' : '- ') + Array.from(li.childNodes).map((c) => walk(c, { d: (ctx.d || 0) + 1 })).join('').trim(); }).join('\n') + '\n\n'; }
      if (t === 'TABLE') { const rows = Array.from(n.rows).map((r) => Array.from(r.cells).map((c) => c.textContent.trim().replace(/\|/g, '/'))); if (!rows.length) return ''; const w = Math.max(...rows.map((r) => r.length)); const line = (r) => '| ' + Array.from({ length: w }, (_, i) => r[i] || '').join(' | ') + ' |'; return '\n\n' + line(rows[0]) + '\n| ' + Array.from({ length: w }, () => '---').join(' | ') + ' |\n' + rows.slice(1).map(line).join('\n') + '\n\n'; }
      if (n.classList && n.classList.contains('latex-math-node')) return ' $' + (n.getAttribute('data-latex') || n.textContent) + '$ ';
      return kids();
    };
    return walk(root, {}).replace(/\n{3,}/g, '\n\n').trim() + '\n';
  }
  function htmlToRtf(html, title) {
    const root = document.createElement('div'); root.innerHTML = html || '';
    const u = (s) => Array.from(String(s)).map((ch) => { const c = ch.codePointAt(0); if (ch === '\\' || ch === '{' || ch === '}') return '\\' + ch; if (c > 126) return c > 0xFFFF ? '' : '\\u' + (c > 32767 ? c - 65536 : c) + '?'; return ch; }).join('');
    const walk = (n) => {
      if (n.nodeType === 3) return u(n.nodeValue.replace(/\s+/g, ' ')); if (n.nodeType !== 1) return ''; const k = () => Array.from(n.childNodes).map(walk).join(''); const t = n.tagName;
      if (/^H[1-3]$/.test(t)) return '\\pard\\sb200\\sa100\\b\\fs' + (t === 'H1' ? 40 : t === 'H2' ? 32 : 28) + ' ' + k() + '\\b0\\fs26\\par\n';
      if (t === 'P' || t === 'DIV' || t === 'BLOCKQUOTE') { const a = { center: '\\qc', right: '\\qr', justify: '\\qj' }[n.style.textAlign] || '\\ql'; return '\\pard' + a + ' ' + k() + '\\par\n'; }
      if (t === 'LI') return '\\pard\\li360 \\bullet  ' + k() + '\\par\n'; if (t === 'BR') return '\\line '; if (t === 'B' || t === 'STRONG') return '{\\b ' + k() + '}'; if (t === 'I' || t === 'EM') return '{\\i ' + k() + '}'; if (t === 'U') return '{\\ul ' + k() + '}';
      if (t === 'TR') return Array.from(n.cells).map((c) => c.textContent.trim()).map(u).join(' \\tab ') + '\\par\n'; if (t === 'IMG') return u('[Hình ảnh]');
      return k();
    };
    return '{\\rtf1\\ansi\\deff0\\uc1{\\fonttbl{\\f0 Times New Roman;}}\\fs26 ' + walk(root) + '}';
  }
  async function buildOdt(file) {
    const root = document.createElement('div'); root.innerHTML = (file.wordData && file.wordData.html) || '';
    const walk = (n) => {
      if (n.nodeType === 3) return esc(n.nodeValue.replace(/\s+/g, ' ')); if (n.nodeType !== 1) return ''; const k = () => Array.from(n.childNodes).map(walk).join(''); const t = n.tagName;
      if (/^H[1-6]$/.test(t)) return `<text:h text:outline-level="${t[1]}">${k()}</text:h>`; if (t === 'P' || t === 'DIV' || t === 'BLOCKQUOTE') return `<text:p>${k()}</text:p>`;
      if (t === 'UL' || t === 'OL') return `<text:list>${Array.from(n.children).map((li) => `<text:list-item><text:p>${Array.from(li.childNodes).map(walk).join('')}</text:p></text:list-item>`).join('')}</text:list>`;
      if (t === 'BR') return '<text:line-break/>'; if (t === 'B' || t === 'STRONG') return `<text:span text:style-name="B">${k()}</text:span>`; if (t === 'I' || t === 'EM') return `<text:span text:style-name="I">${k()}</text:span>`;
      if (t === 'TABLE') return `<table:table>${Array.from(n.rows).map((r) => `<table:table-row>${Array.from(r.cells).map((c) => `<table:table-cell office:value-type="string"><text:p>${esc(c.textContent.trim())}</text:p></table:table-cell>`).join('')}</table:table-row>`).join('')}</table:table>`;
      return k();
    };
    const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"';
    const content = `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS} office:version="1.2"><office:automatic-styles><style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style><style:style style:name="I" style:family="text"><style:text-properties fo:font-style="italic"/></style:style></office:automatic-styles><office:body><office:text>${walk(root)}</office:text></office:body></office:document-content>`;
    return makeZip([{ name: 'mimetype', data: 'application/vnd.oasis.opendocument.text' }, { name: 'META-INF/manifest.xml', data: '<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>' }, { name: 'content.xml', data: content }]);
  }
  function slidesOutline(file, md) {
    return (file.pptData.slides || []).map((sl, i) => {
      const texts = (sl.elements || []).filter((e) => e.text && String(e.text).trim()).sort((a, b) => (a.y - b.y) || (a.x - b.x)).map((e) => String(e.text).trim());
      const title = texts[0] || 'Slide ' + (i + 1); const rest = texts.slice(1);
      return md ? `## Slide ${i + 1}: ${title}\n\n${rest.map((t) => '- ' + t.replace(/\n/g, ' ')).join('\n')}${sl.notes ? '\n\n> Ghi chú: ' + sl.notes : ''}\n` : `Slide ${i + 1}: ${title}\n${rest.map((t) => '  - ' + t.replace(/\n/g, ' ')).join('\n')}${sl.notes ? '\n  [Ghi chú] ' + sl.notes : ''}\n`;
    }).join('\n');
  }
  function drawRoundedRectPath(ctx, x, y, w, h, r) {
    const rad = Math.max(0, Math.min(r, w / 2, h / 2));
    ctx.beginPath();
    ctx.moveTo(x + rad, y);
    ctx.arcTo(x + w, y, x + w, y + h, rad);
    ctx.arcTo(x + w, y + h, x, y + h, rad);
    ctx.arcTo(x, y + h, x, y, rad);
    ctx.arcTo(x, y, x + w, y, rad);
    ctx.closePath();
  }
  function drawWrappedText(ctx, text, x, y, w, h, opts) {
    const raw = String(text || '');
    if (!raw.trim()) return;
    const size = opts.fontSize || 16;
    const lh = size * (opts.lineHeight || 1.28);
    const fam = opts.fontFamily ? `'${String(opts.fontFamily).split(',')[0].replace(/["']/g, '').trim()}', sans-serif` : 'sans-serif';
    ctx.font = `${opts.italic ? 'italic ' : ''}${opts.bold ? '700 ' : '400 '}${size}px ${fam}`;
    ctx.fillStyle = opts.color || '#1F2937';
    ctx.textBaseline = 'top';
    const padX = opts.padX != null ? opts.padX : 8;
    const padY = opts.padY != null ? opts.padY : 6;
    const maxW = Math.max(10, w - padX * 2);
    const lines = [];
    raw.split('\n').forEach((para) => {
      if (!para) { lines.push(''); return; }
      const words = para.split(/\s+/);
      let cur = '';
      words.forEach((word) => {
        const test = cur ? cur + ' ' + word : word;
        if (ctx.measureText(test).width <= maxW || !cur) cur = test;
        else { lines.push(cur); cur = word; }
      });
      if (cur) lines.push(cur);
    });
    const totalH = lines.length * lh;
    let cy = y + padY;
    if (opts.vAlign === 'middle' || opts.vAlign === 'center') cy = y + (h - totalH) / 2;
    else if (opts.vAlign === 'bottom') cy = y + h - totalH - padY;
    const al = opts.align || 'left';
    ctx.textAlign = al === 'center' ? 'center' : al === 'right' ? 'right' : 'left';
    const tx = al === 'center' ? x + w / 2 : al === 'right' ? x + w - padX : x + padX;
    lines.forEach((line, idx) => {
      const ly = cy + idx * lh;
      ctx.fillText(line, tx, ly);
      if (opts.underline && line) {
        const mw = ctx.measureText(line).width;
        const ux = al === 'center' ? tx - mw / 2 : al === 'right' ? tx - mw : tx;
        ctx.fillRect(ux, ly + size * 1.05, mw, Math.max(1, size * 0.06));
      }
    });
  }
  async function renderSlidePngBytes(sl, W, H, scale = 1.5) {
    const c = document.createElement('canvas');
    c.width = Math.max(1, Math.round(W * scale));
    c.height = Math.max(1, Math.round(H * scale));
    const ctx = c.getContext('2d');
    ctx.scale(scale, scale);

    // Background fill / gradient / image
    const bgGradObj = sl.bgGrad && sl.bgGrad !== 'none'
      ? (typeof sl.bgGrad === 'string' ? ((window.OfficePPT && window.OfficePPT.GRADIENT_PRESETS.find((g) => g.id === sl.bgGrad)) || null) : { stops: sl.bgGrad })
      : null;
    if (bgGradObj && Array.isArray(bgGradObj.stops) && bgGradObj.stops.length >= 2) {
      const grad = ctx.createLinearGradient(0, 0, W, H);
      bgGradObj.stops.forEach((col, idx) => grad.addColorStop(idx / (bgGradObj.stops.length - 1), col));
      ctx.fillStyle = grad;
    } else {
      ctx.fillStyle = sl.bg || '#FFFFFF';
    }
    ctx.fillRect(0, 0, W, H);
    if (sl.bgImage) {
      try { const bgImg = await loadImg(sl.bgImage); ctx.drawImage(bgImg, 0, 0, W, H); } catch (_) {}
    }

    // Elements
    for (const el of sl.elements || []) {
      const ew = Math.max(1, Number(el.w) || 10);
      const eh = Math.max(1, Number(el.h) || 10);
      const ex = Number(el.x) || 0;
      const ey = Number(el.y) || 0;
      ctx.save();
      ctx.globalAlpha = el.opacity != null ? Math.max(0, Math.min(1, Number(el.opacity))) : 1;
      ctx.translate(ex + ew / 2, ey + eh / 2);
      if (el.rotation) ctx.rotate((Number(el.rotation) * Math.PI) / 180);
      if (el.flipX || el.flipY) ctx.scale(el.flipX ? -1 : 1, el.flipY ? -1 : 1);
      ctx.translate(-ew / 2, -eh / 2);
      try {
        if (el.type === 'shape') {
          const svgRaw = window.OfficePPT.renderShapeSvg(Object.assign({}, el, { text: '' }));
          if (/<svg/i.test(svgRaw)) {
            let fixed = svgRaw.includes('xmlns=') ? svgRaw : svgRaw.replace('<svg', '<svg xmlns="http://www.w3.org/2000/svg"');
            fixed = fixed.replace(/width="100%"/, `width="${Math.round(ew)}"`).replace(/height="100%"/, `height="${Math.round(eh)}"`);
            const sImg = await loadImg(svgUri(fixed));
            ctx.drawImage(sImg, 0, 0, ew, eh);
          } else {
            drawRoundedRectPath(ctx, 0, 0, ew, eh, el.radius || 14);
            if (el.fill && el.fill !== 'transparent' && el.fill !== 'none') { ctx.fillStyle = el.fill; ctx.fill(); }
            if (el.stroke && el.stroke !== 'transparent' && el.stroke !== 'none' && (el.strokeWidth || 0) > 0) {
              ctx.strokeStyle = el.stroke; ctx.lineWidth = Number(el.strokeWidth) || 2; ctx.stroke();
            }
          }
          if (el.text) {
            drawWrappedText(ctx, el.text, 0, 0, ew, eh, {
              fontFamily: el.fontFamily, fontSize: el.fontSize || 16, bold: el.bold !== false,
              italic: !!el.italic, underline: !!el.underline, color: el.color || '#FFFFFF',
              align: el.align || 'center', vAlign: 'middle', padX: 10, padY: 6
            });
          }
        } else if (el.type === 'text') {
          if (el.fill && el.fill !== 'transparent' && el.fill !== 'none') {
            drawRoundedRectPath(ctx, 0, 0, ew, eh, el.radius || 0);
            ctx.fillStyle = el.fill; ctx.fill();
          }
          if (el.stroke && el.stroke !== 'transparent' && el.stroke !== 'none' && (el.strokeWidth || 0) > 0) {
            drawRoundedRectPath(ctx, 0, 0, ew, eh, el.radius || 0);
            ctx.strokeStyle = el.stroke; ctx.lineWidth = Number(el.strokeWidth) || 1; ctx.stroke();
          }
          drawWrappedText(ctx, el.text || '', 0, 0, ew, eh, {
            fontFamily: el.fontFamily, fontSize: el.fontSize || 22, bold: !!el.bold,
            italic: !!el.italic, underline: !!el.underline, color: el.color || '#1F2937',
            align: el.align || 'left', vAlign: el.vAlign || 'top', lineHeight: el.lineHeight || 1.3
          });
        } else if (el.type === 'image' && el.src) {
          const img = await loadImg(el.src);
          ctx.drawImage(img, 0, 0, ew, eh);
        } else if (el.type === 'chart' && el.chart && window.OfficeTools) {
          const svg = window.OfficeTools.renderChartSvg(el.chart, ew, eh);
          if (svg) {
            const cImg = await loadImg(svgUri(svg));
            ctx.drawImage(cImg, 0, 0, ew, eh);
          }
        } else if (el.type === 'table' && el.table) {
          const rows = el.table.rows || [];
          const nr = Math.max(1, rows.length);
          const nc = Math.max(1, ...rows.map((r) => r.length));
          const cw = ew / nc;
          const rh = eh / nr;
          rows.forEach((r, ri) => {
            for (let ci = 0; ci < nc; ci++) {
              const cx = ci * cw, cy = ri * rh;
              ctx.fillStyle = ri === 0 ? (el.table.headerBg || '#185ABD') : '#FFFFFF';
              ctx.fillRect(cx, cy, cw, rh);
              ctx.strokeStyle = '#9CA3AF'; ctx.lineWidth = 1;
              ctx.strokeRect(cx, cy, cw, rh);
              drawWrappedText(ctx, r[ci] || '', cx, cy, cw, rh, {
                fontFamily: el.fontFamily, fontSize: el.fontSize || 15, bold: ri === 0,
                color: ri === 0 ? (el.table.headerColor || '#FFFFFF') : (el.color || '#1F2937'),
                align: 'left', vAlign: 'middle', padX: 6, padY: 3
              });
            }
          });
        }
      } catch (e) { console.warn('png el skipped', e); }
      ctx.restore();
    }

    // Lenovo Pencil ink strokes
    if (Array.isArray(sl.inkStrokes)) {
      sl.inkStrokes.forEach((st) => {
        const pts = (st && st.points) || [];
        if (pts.length < 2) return;
        ctx.save();
        ctx.strokeStyle = st.color || '#EF4444';
        ctx.lineWidth = Number(st.width) || 3;
        ctx.lineCap = 'round';
        ctx.lineJoin = 'round';
        ctx.globalAlpha = st.tool === 'highlighter' ? 0.35 : 1;
        ctx.beginPath();
        ctx.moveTo(pts[0][0], pts[0][1]);
        for (let i = 1; i < pts.length; i++) ctx.lineTo(pts[i][0], pts[i][1]);
        ctx.stroke();
        ctx.restore();
      });
    }
    return dataUriBytes(c.toDataURL('image/png'));
  }
  async function slidesPngZip(file) {
    const pd = file.pptData; const W = 960, H = pd.aspect === '4:3' ? 720 : 540; const entries = [];
    for (let i = 0; i < pd.slides.length; i++) {
      const bytes = await renderSlidePngBytes(pd.slides[i], W, H, 1.5);
      entries.push({ name: `slide-${String(i + 1).padStart(2, '0')}.png`, data: bytes });
    }
    return makeZip(entries);
  }

  /* ---------- dispatcher & share ---------- */
  const MIME = {
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    odt: 'application/vnd.oasis.opendocument.text',
    rtf: 'application/rtf',
    md: 'text/markdown',
    txt: 'text/plain',
    html: 'text/html',
    doc: 'application/msword',
    png: 'image/png',
    zip: 'application/zip'
  };
  async function exportAs(file, fmt) {
    if (!file) return;
    try {
      const base = safeName(file.title);
      if (fmt !== 'pdf') toast('Đang tạo tệp ' + (fmt === 'pngSingle' ? 'ảnh PNG' : fmt === 'png' ? '.zip ảnh slide' : '.' + fmt) + '…');
      if (file.type === 'word') {
        const html = (file.wordData && file.wordData.html) || '';
        if (fmt === 'docx') return deliver(base + '.docx', MIME.docx, await buildDocx(file));
        if (fmt === 'doc') return deliver(base + '.doc', MIME.doc, S().buildWordDocFile(file));
        if (fmt === 'odt') return deliver(base + '.odt', MIME.odt, await buildOdt(file));
        if (fmt === 'rtf') return deliver(base + '.rtf', MIME.rtf, htmlToRtf(html, base));
        if (fmt === 'md') return deliver(base + '.md', MIME.md, htmlToMarkdown(html));
        if (fmt === 'txt') return deliver(base + '.txt', MIME.txt, S().buildWordTxtFile(file));
        if (fmt === 'html') return deliver(base + '.html', MIME.html, S().buildWordHtmlFile(file));
        if (fmt === 'pdf') return window.OfficeApp.printDocById(file.id);
      } else if (file.type === 'ppt') {
        if (fmt === 'pptx') return deliver(base + '.pptx', MIME.pptx, await buildPptx(file));
        if (fmt === 'pngSingle') {
          const pd = file.pptData || { slides: [] };
          const idx = Math.max(0, Math.min(pd.slides.length - 1, (window.OfficePPT && window.OfficePPT.state && window.OfficePPT.state.slideIdx) || 0));
          const W = 960, H = pd.aspect === '4:3' ? 720 : 540;
          const bytes = await renderSlidePngBytes(pd.slides[idx], W, H, 1.5);
          return deliver(`${base}-slide-${idx + 1}.png`, MIME.png, new Blob([bytes], { type: MIME.png }));
        }
        if (fmt === 'png') return deliver(base + '-slides.zip', MIME.zip, await slidesPngZip(file));
        if (fmt === 'md') return deliver(base + '.md', MIME.md, slidesOutline(file, true));
        if (fmt === 'txt') return deliver(base + '.txt', MIME.txt, slidesOutline(file, false));
        if (fmt === 'html') return deliver(base + '.html', MIME.html, S().buildPptHtmlFile(file, (sl) => window.OfficePPT.renderSlideInner(sl, false)));
        if (fmt === 'pdf') return window.OfficeApp.printDocById(file.id);
      }
      toast('Định dạng chưa được hỗ trợ cho loại tệp này.');
    } catch (err) { showError(err); }
  }
  async function shareAs(file) {
    if (!file) return;
    try {
      const base = safeName(file.title);
      let blob, name, mime;
      if (file.type === 'word') {
        toast('Đang chuẩn bị tệp .docx để chia sẻ…');
        blob = await buildDocx(file); name = base + '.docx'; mime = MIME.docx;
      } else if (file.type === 'ppt') {
        toast('Đang chuẩn bị tệp .pptx để chia sẻ…');
        blob = await buildPptx(file); name = base + '.pptx'; mime = MIME.pptx;
      } else return;
      if (S().hasNative() && window.NativeOffice.shareBase64File) {
        window.NativeOffice.shareBase64File(name, mime, await blobToBase64(blob));
        return;
      }
      if (typeof File === 'function' && navigator.canShare) {
        const fObj = new File([blob], name, { type: mime });
        if (navigator.canShare({ files: [fObj] })) { await navigator.share({ files: [fObj], title: file.title }); return; }
      }
      await deliver(name, mime, blob);
      toast('Chia sẻ trực tiếp hoạt động trên APK; đã tải xuống ' + name);
    } catch (err) { showError(err); }
  }
  const FORMATS = {
    word: [
      ['docx', 'Gehihi Docs (.docx)', 'Chuẩn OOXML mở trên mọi bộ Office', 'wordBadge'],
      ['pdf', 'PDF / In', 'Lưu PDF kèm chú thích Bút Lenovo', 'pdf'],
      ['odt', 'OpenDocument (.odt)', 'LibreOffice & Google Docs', 'wordBadge'],
      ['rtf', 'Rich Text (.rtf)', 'Tương thích mọi trình soạn thảo', 'pageMode'],
      ['md', 'Markdown (.md)', 'GitHub, Notion & Obsidian', 'pageMode'],
      ['html', 'Trang web (.html)', 'Giữ bảng, ảnh & công thức LaTeX', 'webMode'],
      ['txt', 'Văn bản (.txt)', 'Chỉ lấy chữ thuần UTF-8', 'pageMode'],
      ['doc', 'Tài liệu cũ (.doc)', 'Tương thích bản tài liệu cũ', 'wordBadge']
    ],
    ppt: [
      ['pptx', 'Gehihi Slides (.pptx)', 'Chuẩn OOXML mở trên mọi bộ Office', 'pptBadge'],
      ['pdf', 'PDF / In', 'Lưu PDF toàn bộ các slide', 'pdf'],
      ['pngSingle', 'Ảnh slide hiện tại (.png)', 'Xuất nét cao 1.5x cho 1 slide', 'pptBadge'],
      ['png', 'Tất cả slide (.zip PNG)', 'Mỗi slide thành một ảnh PNG', 'pptBadge'],
      ['html', 'Trình chiếu Web (.html)', 'Chạy trên mọi trình duyệt PC', 'webMode'],
      ['md', 'Dàn ý (.md)', 'Tiêu đề, ý chính & Speaker Notes', 'pageMode'],
      ['txt', 'Dàn ý (.txt)', 'Văn bản thuần UTF-8', 'pageMode']
    ]
  };
  function openExportDialog(file) {
    if (!file || !FORMATS[file.type]) return;
    window.OfficeApp.showModal({ title: 'Xuất tệp sang định dạng khác', wide: true, hideConfirm: true, body: `<div class="bs-export-grid">${FORMATS[file.type].map((f) => `<button class="quick-card" data-exp-fmt="${f[0]}">${window.icon(f[3], 30)}<div class="quick-card-text"><strong>${f[1]}</strong><span>${f[2]}</span></div></button>`).join('')}</div>`, onOpen: (box, close) => { box.querySelectorAll('[data-exp-fmt]').forEach((b) => { b.onclick = () => { close(); exportAs(file, b.dataset.expFmt); }; }); } });
  }
  window.OfficeExport = { exportAs, shareAs, openExportDialog, buildDocx, buildPptx, renderSlidePngBytes, makeZip, crc32, FORMATS, htmlToMarkdown, htmlToRtf };
})();
