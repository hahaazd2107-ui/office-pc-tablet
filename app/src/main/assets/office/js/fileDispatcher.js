/* ============================================================================
   Gehihi Office PC v5.0 — Unified File Dispatcher (fileDispatcher.js)
   - Single entry point for SAF, ACTION_VIEW, browser picker, drag-drop, & URLs
   - Validates BOTH file extension AND binary magic bytes before decoding
   - .txt / .md / .csv -> strict UTF-8/UTF-16 decoding + NUL/control-byte guard
   - .docx (PK) -> ZIP entry check + offline Mammoth HTML converter
   - .pptx (PK) -> Pure-JS ZIP + XML/rels extractor into editable Gehihi Slides
   - .pdf (%PDF) -> PDF.js validation + binary blob storage + OfficePDF viewer
   - Cloud URL opener: Google Docs -> .docx, Slides -> .pptx, Drive -> direct
   - Zero raw binary or replacement characters (U+FFFD) ever displayed
   ============================================================================ */
(function () {
  const S = () => window.OfficeStorage;
  const A = () => window.OfficeApp;

  const TEXT_EXTS = new Set(['txt', 'md', 'markdown', 'csv', 'pcoffice', 'json', 'html', 'htm', 'doc']);
  const MAX_BYTES = 80 * 1024 * 1024;
  const pendingUrlDownloads = new Map();

  window.__onNativeUrlDownloaded = function (reqId, payload) {
    const entry = pendingUrlDownloads.get(reqId);
    if (!entry) return;
    pendingUrlDownloads.delete(reqId);
    entry.resolve(payload || { ok: false, error: 'Không nhận được phản hồi tải tệp.' });
  };

  function extOf(fileName) {
    const clean = String(fileName || '').trim();
    const dot = clean.lastIndexOf('.');
    return dot >= 0 ? clean.slice(dot + 1).toLowerCase() : '';
  }

  function titleOf(fileName) {
    return String(fileName || 'Tài liệu').replace(/\.[^.]+$/, '').trim() || 'Tài liệu nhập';
  }

  function deleteNativeBlobQuiet(blobName) {
    if (blobName && S().hasNative() && window.NativeOffice.deleteBlobFile) {
      try { window.NativeOffice.deleteBlobFile(blobName); } catch (_) {}
    }
  }

  function showImportError(fileName, reasonText) {
    const AObj = A();
    if (!AObj || !AObj.showModal) {
      alert(`Không thể mở tệp "${fileName}": ${reasonText}`);
      return;
    }
    AObj.showModal({
      title: `Không thể mở tệp "${fileName || 'không rõ tên'}"`,
      hideConfirm: true,
      cancelText: 'Đã hiểu',
      body: `
        <div class="ai-status-banner err" style="margin-bottom:10px;">
          <div style="flex:1;line-height:1.5;">${S().escHtml(String(reasonText || 'Định dạng tệp không được hỗ trợ hoặc tệp đã bị hỏng.'))}</div>
        </div>
        <div style="font-size:12.5px;color:var(--text-secondary);line-height:1.6;">
          <strong>Các định dạng Gehihi Office PC hỗ trợ mở an toàn:</strong><br>
          • <b>Gehihi Docs</b>: <code>.docx</code> (chuyển sạch giữ nguyên định dạng)<br>
          • <b>Gehihi Slides</b>: <code>.pptx</code> (trích xuất slide, chữ, ảnh &amp; Speaker Notes)<br>
          • <b>Tài liệu PDF</b>: <code>.pdf</code> (mở bằng PDF Viewer chuẩn, chọn chữ &amp; viết Bút Lenovo)<br>
          • <b>Văn bản thuần</b>: <code>.txt</code>, <code>.md</code>, <code>.csv</code> (UTF-8)<br>
          • <b>Sao lưu &amp; Web</b>: <code>.pcoffice</code>, <code>.json</code>, <code>.html</code>
        </div>`
    });
  }

  function startsWithBytes(u8, seq, offset = 0) {
    if (u8.byteLength < offset + seq.length) return false;
    for (let i = 0; i < seq.length; i++) {
      if (u8[offset + i] !== seq[i]) return false;
    }
    return true;
  }

  function findPdfMagic(u8) {
    const limit = Math.min(64, u8.byteLength - 4);
    for (let i = 0; i <= limit; i++) {
      if (u8[i] === 0x25 && u8[i + 1] === 0x50 && u8[i + 2] === 0x44 && u8[i + 3] === 0x46) {
        return true; // %PDF
      }
    }
    return false;
  }

  function detectBinaryLabel(u8) {
    if (startsWithBytes(u8, [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1])) return 'OLE2';
    if (startsWithBytes(u8, [0x89, 0x50, 0x4E, 0x47])) return 'Ảnh PNG';
    if (startsWithBytes(u8, [0xFF, 0xD8, 0xFF])) return 'Ảnh JPEG';
    if (startsWithBytes(u8, [0x47, 0x49, 0x46, 0x38])) return 'Ảnh GIF';
    if (startsWithBytes(u8, [0x52, 0x49, 0x46, 0x46])) return 'Tệp đa phương tiện RIFF/WebP';
    if (startsWithBytes(u8, [0x52, 0x61, 0x72, 0x21])) return 'Tệp nén RAR';
    if (startsWithBytes(u8, [0x37, 0x7A, 0xBC, 0xAF])) return 'Tệp nén 7-Zip';
    if (startsWithBytes(u8, [0x1F, 0x8B])) return 'Tệp nén GZIP';
    if (startsWithBytes(u8, [0x4D, 0x5A])) return 'Tệp thực thi Windows (.exe/.dll)';
    if (startsWithBytes(u8, [0x7F, 0x45, 0x4C, 0x46])) return 'Tệp thực thi ELF';
    if (startsWithBytes(u8, [0x53, 0x51, 0x4C, 0x69])) return 'Cơ sở dữ liệu SQLite';
    if (u8.byteLength >= 12 && startsWithBytes(u8, [0x66, 0x74, 0x79, 0x70], 4)) return 'Video/Ảnh MP4/HEIC';
    return '';
  }

  /* ==================== PURE-JS ZIP READER (EOCD + DEFLATE-RAW) ==================== */
  function readZipDirectory(u8) {
    const view = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    const decoder = new TextDecoder('utf-8', { fatal: false });
    const entries = new Map();

    const minOff = Math.max(0, u8.byteLength - 65557);
    let eocdOff = -1;
    for (let i = u8.byteLength - 22; i >= minOff; i--) {
      if (view.getUint32(i, true) === 0x06054b50) {
        eocdOff = i;
        break;
      }
    }

    if (eocdOff >= 0 && eocdOff + 22 <= u8.byteLength) {
      const cdOffset = view.getUint32(eocdOff + 16, true);
      const totalEntries = view.getUint16(eocdOff + 10, true);
      let pos = cdOffset;
      let count = 0;
      while (pos + 46 <= u8.byteLength && count < totalEntries && count < 4096) {
        if (view.getUint32(pos, true) !== 0x02014b50) break;
        const method = view.getUint16(pos + 10, true);
        const compSize = view.getUint32(pos + 20, true);
        const uncompSize = view.getUint32(pos + 24, true);
        const nameLen = view.getUint16(pos + 28, true);
        const extraLen = view.getUint16(pos + 30, true);
        const commentLen = view.getUint16(pos + 32, true);
        const localHeaderOff = view.getUint32(pos + 42, true);
        if (pos + 46 + nameLen > u8.byteLength) return null;
        const name = decoder.decode(u8.subarray(pos + 46, pos + 46 + nameLen)).replace(/\\/g, '/');
        entries.set(name.toLowerCase(), { name, method, compSize, uncompSize, localHeaderOff });
        pos += 46 + nameLen + extraLen + commentLen;
        count++;
      }
    }

    if (!entries.size) {
      let pos = 0;
      let guard = 0;
      while (pos + 30 <= u8.byteLength && guard < 2048) {
        if (view.getUint32(pos, true) !== 0x04034b50) break;
        const method = view.getUint16(pos + 8, true);
        const compSize = view.getUint32(pos + 18, true);
        const uncompSize = view.getUint32(pos + 22, true);
        const nameLen = view.getUint16(pos + 26, true);
        const extraLen = view.getUint16(pos + 28, true);
        if (pos + 30 + nameLen > u8.byteLength) return null;
        const name = decoder.decode(u8.subarray(pos + 30, pos + 30 + nameLen)).replace(/\\/g, '/');
        entries.set(name.toLowerCase(), { name, method, compSize, uncompSize, localHeaderOff: pos });
        const next = pos + 30 + nameLen + extraLen + compSize;
        if (next <= pos || next > u8.byteLength) break;
        pos = next;
        guard++;
      }
    }
    return entries.size ? entries : null;
  }

  function inspectZipEntries(u8) {
    const entries = readZipDirectory(u8);
    if (!entries) return 'corrupt_zip';
    if (entries.has('word/document.xml')) return 'docx';
    if (entries.has('xl/workbook.xml')) return 'xlsx';
    if (entries.has('ppt/presentation.xml')) return 'pptx';
    return 'generic_zip';
  }

  async function extractZipEntryBytes(u8, entry) {
    if (!entry) return null;
    const view = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    const lho = entry.localHeaderOff;
    if (lho + 30 > u8.byteLength || view.getUint32(lho, true) !== 0x04034b50) {
      throw new Error('Bad ZIP local header');
    }
    const nameLen = view.getUint16(lho + 26, true);
    const extraLen = view.getUint16(lho + 28, true);
    const dataStart = lho + 30 + nameLen + extraLen;
    const dataEnd = dataStart + entry.compSize;
    if (dataEnd > u8.byteLength) throw new Error('ZIP entry out of range');
    const slice = u8.subarray(dataStart, dataEnd);
    if (entry.method === 0) return slice.slice();
    if (entry.method === 8) {
      if (typeof DecompressionStream !== 'function') {
        throw new Error('Thiết bị chưa hỗ trợ giải nén DEFLATE cho tệp .pptx.');
      }
      const ds = new DecompressionStream('deflate-raw');
      const writer = ds.writable.getWriter();
      writer.write(slice);
      writer.close();
      const buf = await new Response(ds.readable).arrayBuffer();
      return new Uint8Array(buf);
    }
    throw new Error('Phương thức nén ZIP không được hỗ trợ (' + entry.method + ').');
  }

  function u8ToBase64(bytes) {
    let bin = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(bin);
  }

  function guessImageMime(path) {
    const e = extOf(path);
    if (e === 'png') return 'image/png';
    if (e === 'jpg' || e === 'jpeg') return 'image/jpeg';
    if (e === 'gif') return 'image/gif';
    if (e === 'webp') return 'image/webp';
    if (e === 'svg') return 'image/svg+xml';
    return 'image/png';
  }

  function resolveZipRelativePath(baseDir, target) {
    const raw = String(target || '').replace(/\\/g, '/');
    if (raw.startsWith('/')) return raw.slice(1).toLowerCase();
    const parts = (baseDir + raw).split('/');
    const out = [];
    for (const p of parts) {
      if (!p || p === '.') continue;
      if (p === '..') out.pop();
      else out.push(p);
    }
    return out.join('/').toLowerCase();
  }

  function decodeSafeText(u8) {
    if (startsWithBytes(u8, [0xFF, 0xFE])) {
      return new TextDecoder('utf-16le', { fatal: true }).decode(u8.subarray(2)).replace(/\uFFFD/g, '');
    }
    if (startsWithBytes(u8, [0xFE, 0xFF])) {
      return new TextDecoder('utf-16be', { fatal: true }).decode(u8.subarray(2)).replace(/\uFFFD/g, '');
    }
    const checkLen = Math.min(65536, u8.byteLength);
    let ctrlCount = 0;
    for (let i = 0; i < checkLen; i++) {
      const b = u8[i];
      if (b === 0x00) throw new Error('BINARY_DETECTED');
      if (b < 0x20 && b !== 0x09 && b !== 0x0A && b !== 0x0D) ctrlCount++;
    }
    if (checkLen > 0 && (ctrlCount / checkLen) > 0.02) {
      throw new Error('BINARY_DETECTED');
    }
    let start = 0;
    if (startsWithBytes(u8, [0xEF, 0xBB, 0xBF])) start = 3;
    const text = new TextDecoder('utf-8', { fatal: true }).decode(u8.subarray(start));
    return text.replace(/\uFFFD/g, '').replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '');
  }

  function sanitizeImportedHtml(rawHtml) {
    const clean = String(rawHtml || '').replace(/\uFFFD/g, '').replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '');
    const doc = new DOMParser().parseFromString(clean, 'text/html');
    doc.querySelectorAll('script, style, iframe, object, embed, meta, link').forEach((n) => n.remove());
    doc.querySelectorAll('*').forEach((el) => {
      Array.from(el.attributes).forEach((attr) => {
        const name = attr.name.toLowerCase();
        const val = String(attr.value || '').trim().toLowerCase();
        if (name.startsWith('on')) el.removeAttribute(attr.name);
        if ((name === 'href' || name === 'src') && val.startsWith('javascript:')) {
          el.removeAttribute(attr.name);
        }
      });
    });
    return doc.body.innerHTML || '<p><br></p>';
  }

  function parseCsvRows(text) {
    const rows = [];
    let row = [];
    let field = '';
    let inQuotes = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (inQuotes) {
        if (ch === '"' && text[i + 1] === '"') { field += '"'; i++; }
        else if (ch === '"') inQuotes = false;
        else field += ch;
      } else {
        if (ch === '"') inQuotes = true;
        else if (ch === ',') { row.push(field); field = ''; }
        else if (ch === '\r') { /* skip */ }
        else if (ch === '\n') { row.push(field); rows.push(row); row = []; field = ''; }
        else field += ch;
      }
    }
    if (field.length > 0 || row.length > 0) { row.push(field); rows.push(row); }
    return rows.filter((r) => r.some((c) => c.trim() !== ''));
  }

  function csvToHtmlTable(text) {
    const rows = parseCsvRows(text);
    if (!rows.length) return '<p><br></p>';
    const cols = Math.max(...rows.map((r) => r.length));
    let html = '<table>';
    rows.forEach((r, idx) => {
      html += '<tr>';
      for (let c = 0; c < cols; c++) {
        const val = S().escHtml(r[c] || '');
        if (idx === 0) html += `<th style="background:#185ABD;color:#FFFFFF;">${val || '&nbsp;'}</th>`;
        else html += `<td>${val || '<br>'}</td>`;
      }
      html += '</tr>';
    });
    return html + '</table><p><br></p>';
  }

  function formatInlineMd(str) {
    let s = S().escHtml(str);
    s = s.replace(/`([^`]+)`/g, '<code style="background:#F1F5F9;padding:1px 5px;border-radius:4px;">$1</code>');
    s = s.replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>');
    s = s.replace(/\*([^*]+)\*/g, '<em>$1</em>');
    return s;
  }

  function markdownToCleanHtml(md) {
    const lines = String(md || '').replace(/\r\n/g, '\n').split('\n');
    const out = [];
    let inList = false;
    let inCode = false;
    let codeBuf = [];

    const closeList = () => { if (inList) { out.push('</ul>'); inList = false; } };

    lines.forEach((line) => {
      if (line.trim().startsWith('```')) {
        closeList();
        if (!inCode) { inCode = true; codeBuf = []; }
        else {
          out.push(`<pre style="background:#0F172A;color:#F8FAFC;padding:12px;border-radius:8px;overflow-x:auto;"><code>${S().escHtml(codeBuf.join('\n'))}</code></pre>`);
          inCode = false;
        }
        return;
      }
      if (inCode) { codeBuf.push(line); return; }
      const t = line.trim();
      if (!t) { closeList(); return; }
      const hm = t.match(/^(#{1,3})\s+(.*)$/);
      if (hm) {
        closeList();
        const lvl = hm[1].length;
        out.push(`<h${lvl}>${formatInlineMd(hm[2])}</h${lvl}>`);
        return;
      }
      const lm = t.match(/^[-*+]\s+(.*)$/);
      if (lm) {
        if (!inList) { out.push('<ul>'); inList = true; }
        out.push(`<li>${formatInlineMd(lm[1])}</li>`);
        return;
      }
      closeList();
      if (t.startsWith('> ')) {
        out.push(`<blockquote>${formatInlineMd(t.slice(2))}</blockquote>`);
      } else {
        out.push(`<p>${formatInlineMd(t)}</p>`);
      }
    });
    closeList();
    if (inCode) {
      out.push(`<pre style="background:#0F172A;color:#F8FAFC;padding:12px;border-radius:8px;overflow-x:auto;"><code>${S().escHtml(codeBuf.join('\n'))}</code></pre>`);
    }
    return out.join('') || '<p><br></p>';
  }

  /* ==================== PPTX IMPORTER (OPENXML -> GEHIHI SLIDES) ==================== */
  function firstByLocal(parent, localName) {
    if (!parent) return null;
    const list = parent.getElementsByTagName('*');
    for (let i = 0; i < list.length; i++) {
      if (list[i].localName === localName) return list[i];
    }
    return null;
  }

  function allByLocal(parent, localName) {
    const out = [];
    if (!parent) return out;
    const list = parent.getElementsByTagName('*');
    for (let i = 0; i < list.length; i++) {
      if (list[i].localName === localName) out.push(list[i]);
    }
    return out;
  }

  function parseSrgbColor(node, fallback) {
    const srgb = firstByLocal(node, 'srgbClr');
    if (srgb) {
      const v = (srgb.getAttribute('val') || '').trim();
      if (/^[0-9a-fA-F]{6}$/.test(v)) return '#' + v.toUpperCase();
    }
    return fallback;
  }

  async function handlePptx({ fileName, u8, blobName }) {
    const entries = readZipDirectory(u8);
    if (!entries || !entries.has('ppt/presentation.xml')) {
      deleteNativeBlobQuiet(blobName);
      showImportError(fileName, 'Tệp PowerPoint (.pptx) không hợp lệ hoặc thiếu ppt/presentation.xml.');
      return false;
    }

    try {
      const dec = new TextDecoder('utf-8', { fatal: false });
      const parser = new DOMParser();

      const presBytes = await extractZipEntryBytes(u8, entries.get('ppt/presentation.xml'));
      const presDoc = parser.parseFromString(dec.decode(presBytes), 'application/xml');
      const sldSz = firstByLocal(presDoc, 'sldSz');
      const emuW = Number(sldSz && sldSz.getAttribute('cx')) || 12192000;
      const emuH = Number(sldSz && sldSz.getAttribute('cy')) || 6858000;
      const is43 = (emuW / emuH) < 1.5;
      const targetW = 960;
      const targetH = is43 ? 720 : 540;
      const sx = targetW / emuW;
      const sy = targetH / emuH;

      const slideKeys = Array.from(entries.keys())
        .filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k))
        .sort((a, b) => {
          const na = Number((a.match(/slide(\d+)\.xml/) || [])[1] || 0);
          const nb = Number((b.match(/slide(\d+)\.xml/) || [])[1] || 0);
          return na - nb;
        });

      if (!slideKeys.length) {
        throw new Error('Không tìm thấy slide nào bên trong tệp .pptx.');
      }

      const slides = [];
      for (let i = 0; i < slideKeys.length; i++) {
        const sKey = slideKeys[i];
        const sNum = Number((sKey.match(/slide(\d+)\.xml/) || [])[1] || (i + 1));
        const sBytes = await extractZipEntryBytes(u8, entries.get(sKey));
        const sDoc = parser.parseFromString(dec.decode(sBytes), 'application/xml');

        // Load relationships for images & notes
        const relKey = `ppt/slides/_rels/slide${sNum}.xml.rels`;
        const relMap = {};
        let notesKey = '';
        if (entries.has(relKey)) {
          const rBytes = await extractZipEntryBytes(u8, entries.get(relKey));
          const rDoc = parser.parseFromString(dec.decode(rBytes), 'application/xml');
          allByLocal(rDoc, 'Relationship').forEach((rel) => {
            const rid = rel.getAttribute('Id') || '';
            const tgt = rel.getAttribute('Target') || '';
            const type = (rel.getAttribute('Type') || '').toLowerCase();
            if (!rid || !tgt) return;
            const resolved = resolveZipRelativePath('ppt/slides/', tgt);
            relMap[rid] = resolved;
            if (type.includes('notesslide')) notesKey = resolved;
          });
        }

        // Background color
        let bg = '#FFFFFF';
        const bgNode = firstByLocal(sDoc, 'bg');
        if (bgNode) {
          bg = parseSrgbColor(bgNode, '#FFFFFF');
        }
        const isDarkBg = (() => {
          const m = bg.match(/^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i);
          if (!m) return false;
          const lum = 0.299 * parseInt(m[1], 16) + 0.587 * parseInt(m[2], 16) + 0.114 * parseInt(m[3], 16);
          return lum < 110;
        })();

        const REV_PRST = {
          rect: 'rect', roundRect: 'roundRect', snip2SameRect: 'snipRect', ellipse: 'circle',
          triangle: 'triangle', rtTriangle: 'rightTriangle', diamond: 'diamond',
          parallelogram: 'parallelogram', trapezoid: 'trapezoid', pentagon: 'pentagon',
          hexagon: 'hexagon', octagon: 'octagon', donut: 'donut', frame: 'frame', plus: 'cross',
          heart: 'heart', lightningBolt: 'lightning', moon: 'moonShape', cloud: 'cloud',
          teardrop: 'drop', rightArrow: 'arrow', leftArrow: 'arrowLeft', upArrow: 'arrowUp',
          downArrow: 'arrowDown', leftRightArrow: 'arrowLR', upDownArrow: 'arrowUD',
          chevron: 'chevron', notchedRightArrow: 'notchedArrow', bentArrow: 'bentArrow',
          flowChartProcess: 'flowProcess', flowChartDecision: 'flowDecision',
          flowChartInputOutput: 'flowData', flowChartTerminator: 'flowTerminator',
          flowChartDocument: 'flowDocument', flowChartMagneticDisk: 'flowDatabase',
          flowChartManualInput: 'flowManual', star4: 'star4', star5: 'star', star6: 'star6',
          star12: 'burst12', ribbon2: 'ribbonBanner', wedgeRectCallout: 'callout',
          wedgeEllipseCallout: 'calloutOval', cloudCallout: 'calloutCloud'
        };

        const elements = [];
        const spTree = firstByLocal(sDoc, 'spTree');
        if (spTree) {
          const children = Array.from(spTree.children || []);
          let textIdx = 0;
          for (const node of children) {
            if (node.localName === 'sp') {
              const txBody = firstByLocal(node, 'txBody');
              const ph = firstByLocal(node, 'ph');
              const phType = ph ? (ph.getAttribute('type') || 'body').toLowerCase() : '';
              const cNvSpPr = firstByLocal(node, 'cNvSpPr');
              const isTxBox = !!(cNvSpPr && cNvSpPr.getAttribute('txBox') === '1');
              const xfrm = firstByLocal(node, 'xfrm');
              const off = firstByLocal(xfrm, 'off');
              const ext = firstByLocal(xfrm, 'ext');

              let x = off ? Math.round((Number(off.getAttribute('x')) || 0) * sx) : 70;
              let y = off ? Math.round((Number(off.getAttribute('y')) || 0) * sy) : (phType.includes('title') ? 56 : 168 + textIdx * 100);
              let w = ext ? Math.round((Number(ext.getAttribute('cx')) || 0) * sx) : (targetW - 140);
              let h = ext ? Math.round((Number(ext.getAttribute('cy')) || 0) * sy) : (phType.includes('title') ? 96 : 240);
              if (phType === 'ctrtitle' && !off) { y = 175; h = 110; }
              if (phType === 'subtitle' && !off) { y = 300; h = 80; }
              x = Math.max(0, Math.min(targetW - 40, x));
              y = Math.max(0, Math.min(targetH - 30, y));
              w = Math.max(40, Math.min(targetW - x, w));
              h = Math.max(24, Math.min(targetH - y, h));

              const spPr = firstByLocal(node, 'spPr');
              const prstGeom = spPr ? firstByLocal(spPr, 'prstGeom') : null;
              const prstAttr = prstGeom ? (prstGeom.getAttribute('prst') || '') : '';
              const mappedShape = REV_PRST[prstAttr] || '';
              const solidFill = spPr ? firstByLocal(spPr, 'solidFill') : null;
              const shapeFill = solidFill ? parseSrgbColor(solidFill, 'transparent') : 'transparent';
              const lnNode = spPr ? firstByLocal(spPr, 'ln') : null;
              const lnNoFill = lnNode ? firstByLocal(lnNode, 'noFill') : null;
              const lnSolid = lnNode && !lnNoFill ? firstByLocal(lnNode, 'solidFill') : null;
              const stroke = lnSolid ? parseSrgbColor(lnSolid, 'transparent') : 'transparent';
              const strokeWidth = lnNode && lnSolid ? Math.max(1, Math.round((Number(lnNode.getAttribute('w')) || 12700) / 9525)) : 0;

              let fullText = '';
              let fSize = phType.includes('title') ? (phType === 'ctrtitle' ? 38 : 30) : (phType === 'subtitle' ? 21 : 19);
              let isBold = phType.includes('title');
              let isItalic = false;
              let isUnderline = false;
              let fontFamily = '';
              let color = isDarkBg ? '#F8FAFC' : '#1E293B';
              let align = phType === 'ctrtitle' || phType === 'subtitle' ? 'center' : 'left';

              if (txBody) {
                const paras = allByLocal(txBody, 'p');
                const lines = [];
                for (const pNode of paras) {
                  const pPr = firstByLocal(pNode, 'pPr');
                  if (pPr) {
                    const algn = pPr.getAttribute('algn');
                    if (algn === 'ctr') align = 'center';
                    else if (algn === 'r') align = 'right';
                    else if (algn === 'just') align = 'justify';
                  }
                  const runs = allByLocal(pNode, 'r');
                  let pText = '';
                  if (runs.length) {
                    for (const rNode of runs) {
                      const rPr = firstByLocal(rNode, 'rPr');
                      if (rPr && !pText) {
                        const szAttr = Number(rPr.getAttribute('sz'));
                        if (szAttr > 0) fSize = Math.max(10, Math.min(64, Math.round(szAttr / 100)));
                        if (rPr.getAttribute('b') === '1') isBold = true;
                        if (rPr.getAttribute('i') === '1') isItalic = true;
                        if (rPr.getAttribute('u') && rPr.getAttribute('u') !== 'none') isUnderline = true;
                        const latin = firstByLocal(rPr, 'latin');
                        if (latin && latin.getAttribute('typeface')) fontFamily = latin.getAttribute('typeface');
                        color = parseSrgbColor(rPr, color);
                      }
                      allByLocal(rNode, 't').forEach((tNode) => { pText += tNode.textContent || ''; });
                    }
                  } else {
                    allByLocal(pNode, 't').forEach((tNode) => { pText += tNode.textContent || ''; });
                  }
                  if (pText.trim()) lines.push(pText.trim());
                }
                fullText = lines.join('\n').trim();
              }

              if (!isTxBox && !ph && mappedShape && (mappedShape !== 'rect' || shapeFill !== 'transparent' || stroke !== 'transparent')) {
                const shapeEl = {
                  type: 'shape',
                  shape: mappedShape,
                  x, y, w, h,
                  fill: shapeFill,
                  stroke,
                  strokeWidth,
                  text: fullText,
                  fontSize: fSize,
                  bold: isBold,
                  italic: isItalic,
                  underline: isUnderline,
                  color,
                  align: align || 'center'
                };
                if (fontFamily) shapeEl.fontFamily = fontFamily;
                elements.push(S().makeEl(shapeEl));
              } else if (fullText) {
                const txtEl = {
                  type: 'text',
                  x, y, w, h,
                  fill: shapeFill,
                  stroke,
                  strokeWidth,
                  text: fullText,
                  fontSize: fSize,
                  bold: isBold,
                  italic: isItalic,
                  underline: isUnderline,
                  color,
                  align
                };
                if (fontFamily) txtEl.fontFamily = fontFamily;
                elements.push(S().makeEl(txtEl));
                textIdx++;
              } else if (shapeFill !== 'transparent' || stroke !== 'transparent') {
                elements.push(S().makeEl({
                  type: 'shape', shape: mappedShape || 'rect', x, y, w, h, fill: shapeFill, stroke, strokeWidth
                }));
              }
            } else if (node.localName === 'graphicFrame') {
              const tbl = firstByLocal(node, 'tbl');
              if (tbl) {
                const xfrm = firstByLocal(node, 'xfrm');
                const off = firstByLocal(xfrm, 'off');
                const ext = firstByLocal(xfrm, 'ext');
                const x = off ? Math.round((Number(off.getAttribute('x')) || 0) * sx) : 80;
                const y = off ? Math.round((Number(off.getAttribute('y')) || 0) * sy) : 160;
                const w = ext ? Math.max(120, Math.round((Number(ext.getAttribute('cx')) || 0) * sx)) : 600;
                const h = ext ? Math.max(60, Math.round((Number(ext.getAttribute('cy')) || 0) * sy)) : 200;
                const rows = allByLocal(tbl, 'tr').map((tr) =>
                  allByLocal(tr, 'tc').map((tc) =>
                    allByLocal(tc, 't').map((tNode) => tNode.textContent || '').join('').trim()
                  )
                ).filter((r) => r.length > 0);
                if (rows.length) {
                  elements.push(S().makeEl({
                    type: 'table',
                    x, y, w, h,
                    table: { rows, headerBg: '#185ABD', headerColor: '#FFFFFF' }
                  }));
                }
              }
            } else if (node.localName === 'pic') {
              const blip = firstByLocal(node, 'blip');
              const rid = blip ? (blip.getAttribute('r:embed') || blip.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed') || '') : '';
              const mediaKey = rid ? relMap[rid] : '';
              if (mediaKey && entries.has(mediaKey)) {
                const mediaEntry = entries.get(mediaKey);
                if (mediaEntry.uncompSize <= 6 * 1024 * 1024) {
                  const xfrm = firstByLocal(node, 'xfrm');
                  const off = firstByLocal(xfrm, 'off');
                  const ext = firstByLocal(xfrm, 'ext');
                  const x = off ? Math.round((Number(off.getAttribute('x')) || 0) * sx) : 120;
                  const y = off ? Math.round((Number(off.getAttribute('y')) || 0) * sy) : 120;
                  const w = ext ? Math.max(40, Math.round((Number(ext.getAttribute('cx')) || 0) * sx)) : 320;
                  const h = ext ? Math.max(40, Math.round((Number(ext.getAttribute('cy')) || 0) * sy)) : 200;
                  const imgBytes = await extractZipEntryBytes(u8, mediaEntry);
                  const mime = guessImageMime(mediaEntry.name);
                  elements.push(S().makeEl({
                    type: 'image',
                    x, y, w, h,
                    src: `data:${mime};base64,${u8ToBase64(imgBytes)}`
                  }));
                }
              }
            }
          }
        }

        // Speaker notes
        let notes = '';
        if (notesKey && entries.has(notesKey)) {
          try {
            const nBytes = await extractZipEntryBytes(u8, entries.get(notesKey));
            const nDoc = parser.parseFromString(dec.decode(nBytes), 'application/xml');
            const noteParts = [];
            allByLocal(nDoc, 'sp').forEach((sp) => {
              const ph = firstByLocal(sp, 'ph');
              const phType = ph ? (ph.getAttribute('type') || '').toLowerCase() : '';
              if (phType === 'body') {
                allByLocal(sp, 'p').forEach((pn) => {
                  const t = allByLocal(pn, 't').map((x) => x.textContent || '').join('').trim();
                  if (t) noteParts.push(t);
                });
              }
            });
            notes = noteParts.join('\n').trim();
          } catch (_) {}
        }

        if (!elements.length) {
          elements.push(S().makeEl({
            type: 'text', x: 80, y: 180, w: targetW - 160, h: 120,
            text: `Slide ${i + 1}`, fontSize: 32, bold: true,
            color: isDarkBg ? '#F8FAFC' : '#1E293B', align: 'center'
          }));
        }

        slides.push(S().makeSlide({ bg, notes, elements }));
      }

      deleteNativeBlobQuiet(blobName);
      A().registerImportedPptFile({
        title: titleOf(fileName),
        pptData: {
          themeId: 'office-light',
          aspect: is43 ? '4:3' : '16:9',
          slides
        }
      });
      return true;
    } catch (err) {
      deleteNativeBlobQuiet(blobName);
      showImportError(fileName, 'Không thể đọc tệp .pptx: ' + ((err && err.message) || 'Cấu trúc tệp không hợp lệ.'));
      return false;
    }
  }

  async function handlePdf({ fileName, u8, blobName, blobUrl }) {
    if (!window.pdfjsLib) {
      deleteNativeBlobQuiet(blobName);
      showImportError(fileName, 'Bộ đọc PDF.js chưa được tải xong. Vui lòng khởi động lại ứng dụng.');
      return false;
    }
    let pdfDoc = null;
    try {
      const task = window.pdfjsLib.getDocument({ data: u8.slice(), useSystemFonts: true });
      pdfDoc = await task.promise;
      const pageCount = pdfDoc.numPages || 1;
      let textPreview = '';
      try {
        const p1 = await pdfDoc.getPage(1);
        const tc = await p1.getTextContent();
        textPreview = (tc.items || []).map((i) => i.str || '').join(' ')
          .replace(/\uFFFD/g, '')
          .replace(/[\x00-\x1F]/g, ' ')
          .replace(/\s+/g, ' ')
          .trim()
          .slice(0, 240);
      } catch (_) {}
      try { await pdfDoc.destroy(); } catch (_) {}

      let browserBlobId = '';
      if (!blobUrl) {
        browserBlobId = S().uid('pdfblob');
        await S().saveBrowserBlob(browserBlobId, u8);
      }
      const pdfData = S().defaultPdfData({
        blobName: blobName || '',
        blobUrl: blobUrl || '',
        browserBlobId,
        byteSize: u8.byteLength,
        pageCount,
        textPreview,
        pageInk: {},
        inkVisible: true
      });
      A().registerImportedPdfFile({ title: titleOf(fileName), pdfData });
      return true;
    } catch (err) {
      if (pdfDoc) { try { await pdfDoc.destroy(); } catch (_) {} }
      deleteNativeBlobQuiet(blobName);
      const name = (err && err.name) || '';
      if (name === 'PasswordException') {
        showImportError(fileName, 'Tệp PDF này đang được khóa bằng mật khẩu bảo vệ nên chưa thể mở trực tiếp.');
      } else {
        showImportError(fileName, 'Tệp PDF bị hỏng hoặc cấu trúc không hợp lệ nên không thể đọc.');
      }
      return false;
    }
  }

  async function handleDocx({ fileName, u8, blobName }) {
    const zipKind = inspectZipEntries(u8);
    if (zipKind === 'xlsx') {
      deleteNativeBlobQuiet(blobName);
      showImportError(fileName, 'Gehihi Office PC chỉ tập trung vào Docs, Slides và PDF — không hỗ trợ mở bảng tính Excel (.xlsx).');
      return false;
    }
    if (zipKind === 'pptx') {
      return handlePptx({ fileName, u8, blobName });
    }
    if (zipKind !== 'docx') {
      deleteNativeBlobQuiet(blobName);
      showImportError(fileName, 'Tệp nén này không phải tài liệu Word (.docx) hoặc PowerPoint (.pptx) hợp lệ.');
      return false;
    }
    if (!window.mammoth || typeof window.mammoth.convertToHtml !== 'function') {
      deleteNativeBlobQuiet(blobName);
      showImportError(fileName, 'Bộ giải mã Word (.docx) chưa sẵn sàng. Vui lòng thử mở lại ứng dụng.');
      return false;
    }
    try {
      const slicedBuf = u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength);
      const result = await window.mammoth.convertToHtml({ arrayBuffer: slicedBuf });
      const html = sanitizeImportedHtml(result && result.value);
      deleteNativeBlobQuiet(blobName);
      A().registerImportedWordFile({ title: titleOf(fileName), html });
      return true;
    } catch (err) {
      deleteNativeBlobQuiet(blobName);
      showImportError(fileName, 'Không thể đọc cấu trúc tệp .docx này (có thể tệp bị hỏng hoặc mã hóa mật khẩu).');
      return false;
    }
  }

  async function dispatchBuffer({ fileName, arrayBuffer, blobName = '', blobUrl = '' }) {
    if (!arrayBuffer) {
      deleteNativeBlobQuiet(blobName);
      showImportError(fileName, 'Không có dữ liệu tệp để đọc.');
      return false;
    }
    const u8 = arrayBuffer instanceof Uint8Array ? arrayBuffer : new Uint8Array(arrayBuffer);
    const ext = extOf(fileName);

    if (u8.byteLength === 0) {
      deleteNativeBlobQuiet(blobName);
      showImportError(fileName, 'Tệp rỗng (0 byte).');
      return false;
    }
    if (u8.byteLength > MAX_BYTES) {
      deleteNativeBlobQuiet(blobName);
      showImportError(fileName, 'Tệp vượt quá giới hạn dung lượng 80 MB.');
      return false;
    }

    const isPdfMagic = findPdfMagic(u8);
    const isZipMagic = startsWithBytes(u8, [0x50, 0x4B, 0x03, 0x04]) ||
      startsWithBytes(u8, [0x50, 0x4B, 0x05, 0x06]) ||
      startsWithBytes(u8, [0x50, 0x4B, 0x07, 0x08]);

    // 1. PDF dispatch
    if (isPdfMagic || ext === 'pdf') {
      if (!isPdfMagic) {
        deleteNativeBlobQuiet(blobName);
        showImportError(fileName, 'Tệp có đuôi .pdf nhưng không có chữ ký chuẩn %PDF ở đầu tệp hoặc đã bị hỏng.');
        return false;
      }
      return handlePdf({ fileName, u8, blobName, blobUrl });
    }

    // 2. DOCX / PPTX / ZIP dispatch
    if (isZipMagic || ext === 'docx' || ext === 'pptx') {
      if (!isZipMagic) {
        deleteNativeBlobQuiet(blobName);
        showImportError(fileName, 'Tệp không đúng chữ ký gói nén Office OpenXML (PK) hoặc đã bị hỏng.');
        return false;
      }
      const zipKind = inspectZipEntries(u8);
      if (zipKind === 'pptx') return handlePptx({ fileName, u8, blobName });
      return handleDocx({ fileName, u8, blobName });
    }

    // 3. Reject OLE2 legacy binary & known binary signatures immediately
    const binLabel = detectBinaryLabel(u8);
    if (binLabel) {
      deleteNativeBlobQuiet(blobName);
      if (binLabel === 'OLE2') {
        showImportError(fileName, 'Tệp định dạng nhị phân Office 97–2003 cũ (.doc/.xls/.ppt) không đọc trực tiếp được. Vui lòng lưu lại thành .docx, .pptx hoặc .pdf rồi mở lại.');
      } else {
        showImportError(fileName, `Phát hiện định dạng nhị phân (${binLabel}). Ứng dụng đã chặn hiển thị ký tự rác để bảo vệ tài liệu.`);
      }
      return false;
    }

    // 4. Only explicitly allowed text extensions may use UTF-8 text decoding
    if (!TEXT_EXTS.has(ext)) {
      deleteNativeBlobQuiet(blobName);
      showImportError(fileName, `Định dạng ".${ext || 'không rõ'}" chưa được hỗ trợ mở trực tiếp.`);
      return false;
    }

    let text = '';
    try {
      text = decodeSafeText(u8);
    } catch (err) {
      deleteNativeBlobQuiet(blobName);
      showImportError(fileName, 'Tệp chứa dữ liệu nhị phân hoặc mã hóa không phải UTF-8 hợp lệ nên đã bị chặn (tránh lỗi ký tự rác).');
      return false;
    }

    deleteNativeBlobQuiet(blobName);

    if (ext === 'pcoffice' || ext === 'json') {
      try {
        const parsed = JSON.parse(text);
        if (parsed && Array.isArray(parsed.files)) {
          A().restoreWorkspaceBackupObject(parsed, fileName);
          return true;
        }
        if (ext === 'pcoffice') {
          showImportError(fileName, 'Tệp sao lưu .pcoffice không đúng cấu trúc dữ liệu.');
          return false;
        }
        A().registerImportedWordFile({
          title: titleOf(fileName),
          html: `<pre style="background:#F1F5F9;padding:12px;border-radius:8px;overflow-x:auto;">${S().escHtml(JSON.stringify(parsed, null, 2))}</pre>`
        });
        return true;
      } catch (_) {
        showImportError(fileName, 'Nội dung tệp JSON / .pcoffice bị lỗi cú pháp.');
        return false;
      }
    }

    let html = '';
    if (ext === 'csv') {
      html = csvToHtmlTable(text);
    } else if (ext === 'md' || ext === 'markdown') {
      html = markdownToCleanHtml(text);
    } else if (ext === 'html' || ext === 'htm' || ext === 'doc') {
      if (/<html|<body|<p|<div|<table|<h[1-6]/i.test(text)) {
        const bodyOnly = text.replace(/^[\s\S]*<body[^>]*>/i, '').replace(/<\/body>[\s\S]*$/i, '');
        html = sanitizeImportedHtml(bodyOnly);
      } else {
        html = text.replace(/\r\n/g, '\n').split(/\n{2,}/).map((p) => `<p>${S().escHtml(p).replace(/\n/g, '<br>')}</p>`).join('') || '<p><br></p>';
      }
    } else {
      html = text.replace(/\r\n/g, '\n').split(/\n{2,}/).map((p) => `<p>${S().escHtml(p).replace(/\n/g, '<br>')}</p>`).join('') || '<p><br></p>';
    }

    A().registerImportedWordFile({ title: titleOf(fileName), html });
    return true;
  }

  async function dispatchNativeStaged(meta) {
    if (!meta || !meta.blobUrl) {
      showImportError((meta && meta.fileName) || '', 'Không nhận được đường dẫn tệp tạm từ hệ thống Android.');
      return false;
    }
    A().toast(`Đang kiểm tra & mở "${meta.fileName || 'tệp'}"...`);
    try {
      const r = await fetch(meta.blobUrl);
      if (!r.ok) throw new Error('HTTP ' + r.status);
      const buf = await r.arrayBuffer();
      return await dispatchBuffer({
        fileName: meta.fileName || 'imported_file',
        arrayBuffer: buf,
        blobName: meta.blobName || '',
        blobUrl: meta.blobUrl
      });
    } catch (err) {
      deleteNativeBlobQuiet(meta.blobName);
      showImportError(meta.fileName || '', 'Không thể nạp dữ liệu tệp từ bộ nhớ tạm Android.');
      return false;
    }
  }

  async function dispatchFileList(fileList) {
    const files = Array.from(fileList || []);
    for (const f of files) {
      try {
        const buf = await f.arrayBuffer();
        await dispatchBuffer({ fileName: f.name, arrayBuffer: buf });
      } catch (err) {
        showImportError(f.name, 'Không thể đọc tệp từ trình duyệt.');
      }
    }
  }

  /* ==================== CLOUD URL CONVERTER & OPENER ==================== */
  function convertCloudShareUrl(rawUrl) {
    const clean = String(rawUrl || '').trim();
    if (!clean) return { ok: false, error: 'Hãy dán liên kết Google Docs, Slides, Drive hoặc đường dẫn tệp trực tiếp.' };
    let parsed;
    try { parsed = new URL(clean); } catch (_) {
      return { ok: false, error: 'Địa chỉ liên kết không hợp lệ (cần bắt đầu bằng https:// hoặc http://).' };
    }
    if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
      return { ok: false, error: 'Chỉ hỗ trợ liên kết HTTP/HTTPS.' };
    }
    const host = parsed.hostname.toLowerCase();
    const path = parsed.pathname;

    if (host.includes('docs.google.com')) {
      if (/\/spreadsheets\//i.test(path)) {
        return { ok: false, error: 'Gehihi Office PC chỉ tập trung vào Docs, Slides và PDF — không mở bảng tính Google Sheets.' };
      }
      const docM = path.match(/\/document\/d\/([a-zA-Z0-9_-]+)/);
      if (docM) {
        return {
          ok: true,
          kind: 'Google Docs → .docx',
          suggestedName: 'GoogleDocs.docx',
          downloadUrl: `https://docs.google.com/document/d/${docM[1]}/export?format=docx`
        };
      }
      const slM = path.match(/\/presentation\/d\/([a-zA-Z0-9_-]+)/);
      if (slM) {
        return {
          ok: true,
          kind: 'Google Slides → .pptx',
          suggestedName: 'GoogleSlides.pptx',
          downloadUrl: `https://docs.google.com/presentation/d/${slM[1]}/export/pptx`
        };
      }
    }

    if (host.includes('drive.google.com')) {
      const idPath = path.match(/\/file\/d\/([a-zA-Z0-9_-]+)/);
      const idParam = parsed.searchParams.get('id');
      const fileId = (idPath && idPath[1]) || idParam;
      if (fileId) {
        return {
          ok: true,
          kind: 'Google Drive → tải trực tiếp',
          suggestedName: 'GoogleDriveFile',
          downloadUrl: `https://drive.google.com/uc?export=download&id=${encodeURIComponent(fileId)}`
        };
      }
    }

    const tail = decodeURIComponent(path.split('/').pop() || 'tai-lieu');
    return {
      ok: true,
      kind: 'Liên kết tệp trực tiếp',
      suggestedName: tail,
      downloadUrl: clean
    };
  }

  function openUrlModal() {
    let activeReqId = null;
    let activeAbort = null;

    A().showModal({
      title: 'Mở liên kết (Google Docs / Slides / Drive / PDF)',
      wide: true,
      hideConfirm: true,
      body: `
        <div class="ai-guide-card">
          Dán link <b>Google Docs</b>, <b>Google Slides</b>, <b>Google Drive</b> (chế độ <i>Bất kỳ ai có liên kết</i>) hoặc link trực tiếp tới tệp <code>.docx</code>, <code>.pptx</code>, <code>.pdf</code>. Gehihi Office PC sẽ tự chuyển sang link tải và mở ngay trong ứng dụng.
        </div>
        <div class="form-row">
          <label>Liên kết tài liệu</label>
          <input type="url" id="cloud-url-input" placeholder="https://docs.google.com/document/d/... hoặc https://drive.google.com/file/d/...">
        </div>
        <div id="cloud-url-detect" style="font-size:12px;color:var(--text-secondary);min-height:18px;"></div>
        <div id="cloud-url-status" style="display:none;"></div>
        <div style="display:flex;justify-content:flex-end;gap:8px;">
          <button type="button" class="btn btn-danger" id="cloud-url-cancel" style="display:none;">Hủy tải</button>
          <button type="button" class="btn btn-primary" id="cloud-url-open">${window.icon('cloudLink', 15)} Tải &amp; Mở ngay</button>
        </div>
      `,
      onOpen: (box, close) => {
        const inp = box.querySelector('#cloud-url-input');
        const det = box.querySelector('#cloud-url-detect');
        const st = box.querySelector('#cloud-url-status');
        const openBtn = box.querySelector('#cloud-url-open');
        const cancelBtn = box.querySelector('#cloud-url-cancel');

        const refreshDetect = () => {
          const v = inp.value.trim();
          if (!v) { det.textContent = ''; return; }
          const conv = convertCloudShareUrl(v);
          if (conv.ok) {
            det.innerHTML = `<span style="color:var(--accent);font-weight:600;">✓ ${S().escHtml(conv.kind)}</span> → <code style="font-size:11px;word-break:break-all;">${S().escHtml(conv.downloadUrl)}</code>`;
          } else {
            det.innerHTML = `<span style="color:var(--danger);">${S().escHtml(conv.error)}</span>`;
          }
        };
        inp.oninput = refreshDetect;
        setTimeout(() => inp.focus(), 40);

        cancelBtn.onclick = () => {
          if (activeReqId && S().hasNative() && window.NativeOffice.cancelHttpRequest) {
            try { window.NativeOffice.cancelHttpRequest(activeReqId); } catch (_) {}
          }
          if (activeAbort) {
            try { activeAbort.abort(); } catch (_) {}
          }
        };

        openBtn.onclick = async () => {
          const conv = convertCloudShareUrl(inp.value);
          if (!conv.ok) {
            st.style.display = 'flex';
            st.className = 'ai-status-banner err';
            st.textContent = conv.error;
            return;
          }
          openBtn.disabled = true;
          cancelBtn.style.display = 'inline-flex';
          st.style.display = 'flex';
          st.className = 'ai-status-banner loading';
          st.innerHTML = `<div style="display:flex;align-items:center;gap:8px;"><span class="ai-spinner"></span><span>Đang tải tệp từ liên kết (${S().escHtml(conv.kind)})...</span></div>`;

          try {
            if (S().hasNative() && window.NativeOffice.downloadUrlToBlobAsync) {
              const reqId = 'url_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 6);
              activeReqId = reqId;
              const meta = await new Promise((resolve) => {
                pendingUrlDownloads.set(reqId, { resolve });
                window.NativeOffice.downloadUrlToBlobAsync(reqId, conv.downloadUrl, conv.suggestedName);
              });
              activeReqId = null;
              if (!meta || !meta.ok) {
                throw new Error((meta && meta.error) || 'Không thể tải tệp từ liên kết.');
              }
              close();
              await dispatchNativeStaged(meta);
            } else {
              activeAbort = new AbortController();
              const res = await fetch(conv.downloadUrl, { signal: activeAbort.signal });
              if (!res.ok) throw new Error(`Máy chủ trả về lỗi HTTP ${res.status}.`);
              const disp = res.headers.get('Content-Disposition') || '';
              let fName = conv.suggestedName;
              const mUtf = disp.match(/filename\*\s*=\s*UTF-8''([^;]+)/i);
              const mPlain = disp.match(/filename\s*=\s*"?([^";]+)"?/i);
              if (mUtf) fName = decodeURIComponent(mUtf[1].trim());
              else if (mPlain) fName = mPlain[1].trim();
              const buf = await res.arrayBuffer();
              activeAbort = null;
              close();
              await dispatchBuffer({ fileName: fName, arrayBuffer: buf });
            }
          } catch (err) {
            st.style.display = 'flex';
            st.className = 'ai-status-banner err';
            st.textContent = (err && err.name === 'AbortError')
              ? 'Đã hủy tải liên kết.'
              : ((err && err.message) || 'Không thể tải tệp (có thể bị chặn CORS hoặc thiếu quyền chia sẻ).');
          } finally {
            activeReqId = null;
            activeAbort = null;
            openBtn.disabled = false;
            cancelBtn.style.display = 'none';
          }
        };
      }
    });
  }

  function openFilePicker() {
    if (S().hasNative()) {
      window.NativeOffice.importFileFromDevice();
      return;
    }
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.docx,.pptx,.pdf,.txt,.md,.markdown,.csv,.doc,.html,.htm,.json,.pcoffice';
    input.onchange = () => {
      if (input.files && input.files.length) dispatchFileList(input.files);
    };
    input.click();
  }

  window.OfficeFileDispatcher = {
    openFilePicker,
    openUrlModal,
    convertCloudShareUrl,
    dispatchBuffer,
    dispatchNativeStaged,
    dispatchFileList,
    showImportError,
    inspectZipEntries,
    decodeSafeText,
    markdownToCleanHtml,
    csvToHtmlTable
  };
})();
