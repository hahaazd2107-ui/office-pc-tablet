/* ============================================================================
   Office PC Suite v4.1 — Unified File Dispatcher (fileDispatcher.js)
   - Single entry point for all file opens/imports (Android SAF, ACTION_VIEW,
     browser file picker, and drag-and-drop)
   - Validates BOTH file extension AND binary magic bytes before decoding
   - .txt / .md / .csv -> strict UTF-8/UTF-16 decoding + NUL/control-byte guard
   - .docx (PK / 0x50 0x4B) -> ZIP entry check + offline Mammoth HTML converter
   - .pdf (%PDF) -> PDF.js validation + binary blob storage + OfficePDF viewer
   - Zero raw binary or replacement characters (U+FFFD) ever displayed
   ============================================================================ */
(function () {
  const S = () => window.OfficeStorage;
  const A = () => window.OfficeApp;

  const TEXT_EXTS = new Set(['txt', 'md', 'markdown', 'csv', 'pcoffice', 'json', 'html', 'htm', 'doc']);
  const MAX_BYTES = 80 * 1024 * 1024;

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
          <strong>Các định dạng Office PC hỗ trợ mở an toàn:</strong><br>
          • <b>Tài liệu Word</b>: <code>.docx</code> (chuyển sạch sang Docs giữ định dạng)<br>
          • <b>Tài liệu PDF</b>: <code>.pdf</code> (mở bằng PDF Viewer chuẩn, chọn chữ &amp; viết bút S-Pen)<br>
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

  function inspectZipEntries(u8) {
    const view = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    const names = new Set();
    const decoder = new TextDecoder('utf-8', { fatal: false });

    // Try End of Central Directory (reliable even with data descriptors)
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
        const nameLen = view.getUint16(pos + 28, true);
        const extraLen = view.getUint16(pos + 30, true);
        const commentLen = view.getUint16(pos + 32, true);
        if (pos + 46 + nameLen > u8.byteLength) return 'corrupt_zip';
        const rawName = u8.subarray(pos + 46, pos + 46 + nameLen);
        names.add(decoder.decode(rawName).toLowerCase());
        pos += 46 + nameLen + extraLen + commentLen;
        count++;
      }
    }

    // Fallback: scan local file headers
    if (!names.size) {
      let pos = 0;
      let guard = 0;
      while (pos + 30 <= u8.byteLength && guard < 2048) {
        if (view.getUint32(pos, true) !== 0x04034b50) break;
        const compSize = view.getUint32(pos + 18, true);
        const nameLen = view.getUint16(pos + 26, true);
        const extraLen = view.getUint16(pos + 28, true);
        if (pos + 30 + nameLen > u8.byteLength) return 'corrupt_zip';
        const rawName = u8.subarray(pos + 30, pos + 30 + nameLen);
        names.add(decoder.decode(rawName).toLowerCase());
        const next = pos + 30 + nameLen + extraLen + compSize;
        if (next <= pos || next > u8.byteLength) break;
        pos = next;
        guard++;
      }
    }

    if (!names.size) return 'corrupt_zip';
    if (names.has('word/document.xml')) return 'docx';
    if (names.has('xl/workbook.xml')) return 'xlsx';
    if (names.has('ppt/presentation.xml')) return 'pptx';
    return 'generic_zip';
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
      showImportError(fileName, 'Office PC chỉ tập trung vào Docs, Slides và PDF — không hỗ trợ mở bảng tính Excel (.xlsx).');
      return false;
    }
    if (zipKind === 'pptx') {
      deleteNativeBlobQuiet(blobName);
      showImportError(fileName, 'Tệp PowerPoint (.pptx) chưa hỗ trợ mở trực tiếp; bạn hãy xuất sang PDF để xem và ghi chú bằng bút cảm ứng trên Office PC.');
      return false;
    }
    if (zipKind !== 'docx') {
      deleteNativeBlobQuiet(blobName);
      showImportError(fileName, 'Tệp nén này không phải tài liệu Word (.docx) hợp lệ hoặc đã bị hỏng (thiếu word/document.xml).');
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

    // 1. PDF dispatch (magic bytes take precedence, also verify .pdf extension)
    if (isPdfMagic || ext === 'pdf') {
      if (!isPdfMagic) {
        deleteNativeBlobQuiet(blobName);
        showImportError(fileName, 'Tệp có đuôi .pdf nhưng không có chữ ký chuẩn %PDF ở đầu tệp hoặc đã bị hỏng.');
        return false;
      }
      return handlePdf({ fileName, u8, blobName, blobUrl });
    }

    // 2. DOCX / ZIP dispatch (magic bytes PK / 0x50 0x4B)
    if (isZipMagic || ext === 'docx') {
      if (!isZipMagic) {
        deleteNativeBlobQuiet(blobName);
        showImportError(fileName, 'Tệp .docx không đúng chữ ký gói nén Office OpenXML (PK) hoặc đã bị hỏng.');
        return false;
      }
      return handleDocx({ fileName, u8, blobName });
    }

    // 3. Reject OLE2 legacy binary & known binary signatures immediately
    const binLabel = detectBinaryLabel(u8);
    if (binLabel) {
      deleteNativeBlobQuiet(blobName);
      if (binLabel === 'OLE2') {
        showImportError(fileName, 'Tệp định dạng nhị phân Office 97–2003 cũ (.doc/.xls/.ppt) không đọc trực tiếp được. Vui lòng lưu lại thành .docx hoặc .pdf rồi mở lại.');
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
      // .txt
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

  function openFilePicker() {
    if (S().hasNative()) {
      window.NativeOffice.importFileFromDevice();
      return;
    }
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.docx,.pdf,.txt,.md,.markdown,.csv,.doc,.html,.htm,.json,.pcoffice';
    input.onchange = () => {
      if (input.files && input.files.length) dispatchFileList(input.files);
    };
    input.click();
  }

  window.OfficeFileDispatcher = {
    openFilePicker,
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
