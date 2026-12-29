/* ============================================================================
   Gehihi Office PC Storage Engine v5.0
   Virtual File System, Color Tags, Version Snapshots, PIN Lock, 14 Templates
   ============================================================================ */
(function () {
  const LS_KEY = 'office_pc_workspace_v2';
  const hasNative = () => !!(window.NativeOffice && typeof window.NativeOffice.loadWorkspaceJson === 'function');

  function uid(prefix = 'id') {
    return prefix + '_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 8);
  }

  function escHtml(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function stripTags(html) {
    const tmp = document.createElement('div');
    tmp.innerHTML = html || '';
    return (tmp.textContent || tmp.innerText || '').replace(/\s+/g, ' ').trim();
  }

  function formatDate(ts) {
    const d = new Date(ts || Date.now());
    const p = (n) => String(n).padStart(2, '0');
    return `${p(d.getDate())}/${p(d.getMonth() + 1)}/${d.getFullYear()} ${p(d.getHours())}:${p(d.getMinutes())}`;
  }

  function formatBytes(len) {
    if (len < 1024) return len + ' B';
    if (len < 1024 * 1024) return (len / 1024).toFixed(1) + ' KB';
    return (len / (1024 * 1024)).toFixed(2) + ' MB';
  }

  function fileBadgeIcon(type) {
    if (type === 'word') return 'wordBadge';
    if (type === 'pdf') return 'pdfBadge';
    return 'pptBadge';
  }

  function defaultPdfData(overrides = {}) {
    return Object.assign({
      blobName: '',
      blobUrl: '',
      browserBlobId: '',
      byteSize: 0,
      pageCount: 1,
      textPreview: '',
      pageInk: {},
      inkVisible: true
    }, overrides);
  }

  function estimateFileSize(file) {
    try {
      if (file.type === 'pdf') {
        return (file.pdfData && file.pdfData.byteSize) || new Blob([JSON.stringify(file.pdfData || {})]).size;
      }
      return new Blob([JSON.stringify(file.type === 'word' ? file.wordData : file.pptData)]).size;
    } catch (_) {
      return JSON.stringify(file).length;
    }
  }

  const FILE_TAGS = [
    { id: 'important', label: 'Quan trọng', color: '#DC2626', bg: 'rgba(220,38,38,0.12)' },
    { id: 'work', label: 'Công việc', color: '#185ABD', bg: 'rgba(24,90,189,0.12)' },
    { id: 'study', label: 'Học tập', color: '#7C3AED', bg: 'rgba(124,58,237,0.12)' },
    { id: 'personal', label: 'Cá nhân', color: '#D97706', bg: 'rgba(217,119,6,0.13)' },
    { id: 'done', label: 'Hoàn tất', color: '#0F766E', bg: 'rgba(15,118,110,0.12)' }
  ];

  const UI_THEMES = [
    { id: 'colorful', label: 'Màu sắc Gehihi Classic', desc: 'Thanh trên màu ngọc Docs / hổ phách Slides / tím PDF' },
    { id: 'light', label: 'Sáng Hiện Đại (Mica)', desc: 'Giao diện Fluent 2 sáng nhẹ, thanh thoát' },
    { id: 'dark', label: 'Chế độ Tối (Dark)', desc: 'Dịu mắt ban đêm, tiết kiệm pin màn hình OLED' },
    { id: 'sepia', label: 'Giấy Ấm (Sepia)', desc: 'Tông màu ấm áp cho phiên đọc và soạn thảo dài' }
  ];

  const PPT_THEMES = [
    { id: 'office-light', name: 'Ngọc Sáng Gehihi', bg: '#FFFFFF', bgGrad: 'linear-gradient(135deg, #FFFFFF 0%, #ECFDF5 100%)', primary: '#0D9488', accent: '#14B8A6', titleColor: '#0F3D3E', textColor: '#334155' },
    { id: 'fluent-orange', name: 'Hổ phách Gehihi', bg: '#FFFFFF', bgGrad: 'linear-gradient(135deg, #FFFDFB 0%, #FEF3C7 100%)', primary: '#D97706', accent: '#F59E0B', titleColor: '#78350F', textColor: '#374151' },
    { id: 'midnight', name: 'Xanh Đêm (Dark)', bg: '#0F172A', bgGrad: 'linear-gradient(135deg, #0F172A 0%, #1E293B 100%)', primary: '#38BDF8', accent: '#F59E0B', titleColor: '#F8FAFC', textColor: '#CBD5E1' },
    { id: 'emerald', name: 'Ngọc Lục Bảo', bg: '#FFFFFF', bgGrad: 'linear-gradient(135deg, #F0FDF4 0%, #FFFFFF 100%)', primary: '#0F766E', accent: '#10B981', titleColor: '#064E3B', textColor: '#334155' },
    { id: 'royal-purple', name: 'Tím Hiện Đại', bg: '#FAF5FF', bgGrad: 'linear-gradient(135deg, #FAF5FF 0%, #EDE9FE 100%)', primary: '#6D28D9', accent: '#A855F7', titleColor: '#3B0764', textColor: '#374151' },
    { id: 'corporate-slate', name: 'Doanh Nghiệp Xám', bg: '#F8FAFC', bgGrad: 'linear-gradient(135deg, #F8FAFC 0%, #E2E8F0 100%)', primary: '#1E293B', accent: '#0F6CBD', titleColor: '#0F172A', textColor: '#334155' },
    { id: 'warm-gold', name: 'Vàng Cổ Điển', bg: '#FFFBEB', bgGrad: 'linear-gradient(135deg, #FFFBEB 0%, #FEF3C7 100%)', primary: '#92400E', accent: '#D97706', titleColor: '#451A03', textColor: '#44403C' },
    { id: 'ocean-dark', name: 'Đại Dương Đậm', bg: '#0C4A6E', bgGrad: 'linear-gradient(135deg, #082F49 0%, #0369A1 100%)', primary: '#38BDF8', accent: '#FACC15', titleColor: '#FFFFFF', textColor: '#E0F2FE' },
    { id: 'aurora-mesh', name: 'Cực Quang Mesh', bg: '#0F172A', bgGrad: 'radial-gradient(circle at 15% 20%, #312E81 0%, #0F172A 55%, #064E3B 100%)', primary: '#818CF8', accent: '#34D399', titleColor: '#FFFFFF', textColor: '#E2E8F0' },
    { id: 'sunset-pro', name: 'Hoàng Hôn Năng Động', bg: '#FFF7ED', bgGrad: 'linear-gradient(135deg, #FFF1F2 0%, #FFEDD5 55%, #FEF9C3 100%)', primary: '#BE123C', accent: '#EA580C', titleColor: '#881337', textColor: '#44403C' }
  ];

  function defaultWordData(html = '<p><br></p>', opts = {}) {
    return {
      html,
      header: opts.header || '',
      footer: opts.footer || '',
      paperSize: opts.paperSize || 'A4',
      orientation: opts.orientation || 'portrait',
      margins: opts.margins || 'normal',
      customMarginsCm: opts.customMarginsCm || null,
      columns: opts.columns || 1,
      pageColor: opts.pageColor || '#FFFFFF',
      pageBorder: opts.pageBorder || 'none', // none | single | double | art
      watermark: opts.watermark || '',
      comments: opts.comments || [],
      footnotes: opts.footnotes || [],
      inkStrokes: opts.inkStrokes || [],
      inkVisible: opts.inkVisible !== false
    };
  }

  function makeEl(overrides) {
    return Object.assign({
      id: uid('el'),
      type: 'text',
      x: 80, y: 80, w: 300, h: 80,
      rotation: 0, opacity: 1, shadow: false,
      locked: false, flipX: false,
      anim: 'none', // none | fadeIn | flyUp | flyLeft | zoomIn | bounceIn
      fill: 'transparent', stroke: 'transparent', strokeWidth: 0, radius: 0,
      text: '', fontFamily: 'Segoe UI', fontSize: 22, color: '#1F2937',
      bold: false, italic: false, underline: false, align: 'left', vAlign: 'top',
      shape: 'rect'
    }, overrides);
  }

  function makeSlide(overrides = {}) {
    return Object.assign({
      id: uid('sl'),
      bg: '#FFFFFF', bgGrad: '', bgImage: '',
      transition: 'fade', duration: 500, hidden: false,
      notes: '', elements: [],
      inkStrokes: [], inkVisible: true
    }, overrides);
  }

  /* ==================== 14 BUILT-IN PC TEMPLATES (8 WORD + 6 PPT) ==================== */
  const WORD_TEMPLATES = [
    {
      id: 'w-blank', type: 'word', name: 'Tài liệu trống', desc: 'Trang A4 chuẩn Gehihi Docs',
      color: '#FFFFFF', accent: '#185ABD',
      create: () => defaultWordData('<p>Bắt đầu nhập nội dung tại đây...</p>', { margins: 'normal', footer: 'Gehihi Office PC • Tài liệu' })
    },
    {
      id: 'w-cong-van', type: 'word', name: 'Công văn hành chính VN', desc: 'Chuẩn Nghị định 30 (Quốc hiệu, tiêu ngữ)',
      color: '#F8FAFC', accent: '#185ABD',
      create: () => defaultWordData(`
<table style="width:100%; border:none; margin-top:0;">
  <tr>
    <td style="border:none; width:44%; text-align:center; vertical-align:top; padding:2px 6px;">
      <p style="margin:0; font-size:12pt;">TÊN CƠ QUAN CHỦ QUẢN</p>
      <p style="margin:2px 0; font-size:12pt;"><strong><u>TÊN ĐƠN VỊ BAN HÀNH</u></strong></p>
      <p style="margin:6px 0 0; font-size:12pt;">Số: 125/CV-KHĐT</p>
    </td>
    <td style="border:none; width:56%; text-align:center; vertical-align:top; padding:2px 6px;">
      <p style="margin:0; font-size:12pt;"><strong>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</strong></p>
      <p style="margin:2px 0; font-size:12.5pt;"><strong><u>Độc lập - Tự do - Hạnh phúc</u></strong></p>
      <p style="margin:6px 0 0; font-size:12pt;"><em>Hà Nội, ngày 22 tháng 12 năm 2026</em></p>
    </td>
  </tr>
</table>
<p style="text-align:center; margin-top:18px;"><strong>V/v đề xuất kế hoạch triển khai công việc năm 2027</strong></p>
<p style="text-align:center; margin:12px 0;"><strong>Kính gửi:</strong> Ban Giám đốc / Thủ trưởng đơn vị</p>
<p style="text-indent:32px; text-align:justify;">Căn cứ tình hình thực hiện nhiệm vụ năm 2026 và phương hướng phát triển giai đoạn tiếp theo, Phòng Kế hoạch - Tổng hợp trân trọng báo cáo và kính trình Ban Giám đốc xem xét, phê duyệt các nội dung trọng tâm như sau:</p>
<p style="text-indent:32px; text-align:justify;"><strong>1. Mục tiêu trọng tâm:</strong> Chuẩn hóa quy trình làm việc số hóa, nâng cao hiệu suất xử lý hồ sơ trên máy tính bảng.</p>
<p style="text-indent:32px; text-align:justify;"><strong>2. Kinh phí và lộ trình dự kiến:</strong> Thực hiện theo 03 giai đoạn trong Quý I đến Quý III năm 2027.</p>
<p style="text-indent:32px; text-align:justify;">Kính mong Ban Giám đốc quan tâm xem xét và chỉ đạo thực hiện. Trân trọng./.</p>
<table style="width:100%; border:none; margin-top:24px;">
  <tr>
    <td style="border:none; width:50%; vertical-align:top; font-size:11pt;"><p><strong><em>Nơi nhận:</em></strong></p><p>- Như trên;<br>- Lưu: VT, KH.</p></td>
    <td style="border:none; width:50%; text-align:center; vertical-align:top;"><p><strong>TRƯỞNG PHÒNG</strong></p><p style="margin-top:46px;"><em>(Ký, ghi rõ họ tên)</em></p><p><strong>Nguyễn Văn An</strong></p></td>
  </tr>
</table>`, { margins: 'vn', footer: 'Văn bản hành chính chuẩn NĐ 30' })
    },
    {
      id: 'w-report', type: 'word', name: 'Báo cáo chuyên nghiệp', desc: 'Trang bìa, mục tiêu, bảng số liệu',
      color: '#EFF6FF', accent: '#103F91',
      create: () => defaultWordData(`
<div class="cover-block">
  <p style="font-size:12pt; color:#185ABD; letter-spacing:2px; font-weight:700;">BÁO CÁO TỔNG KẾT</p>
  <h1 style="font-size:24pt; color:#0F2B5B; margin:16px 0 10px;">KẾ HOẠCH CHUYỂN ĐỔI SỐ 2027</h1>
  <p style="font-size:13pt; color:#4B5563;">Đánh giá tiến độ triển khai và đề xuất giải pháp trọng tâm</p>
  <p style="margin-top:28px; font-size:11.5pt; color:#6B7280;">Người lập: Bộ phận Chiến lược &bull; Tháng 12/2026</p>
</div>
<div class="page-break">NGẮT TRANG</div>
<h1>1. Tóm tắt điều hành</h1>
<p style="text-align:justify;">Trong năm vừa qua, toàn bộ các chỉ tiêu về năng suất lao động và chất lượng dịch vụ khách hàng đều vượt kế hoạch đề ra.</p>
<div class="callout-box"><strong>Điểm nổi bật:</strong> Tỷ lệ hoàn thành dự án đúng hạn đạt <strong>94,5%</strong>, tiết kiệm <strong>28%</strong> thời gian xử lý văn bản.</div>
<h2>2. Bảng tổng hợp kết quả theo quý</h2>
<table>
  <tr><th>Quý</th><th>Chỉ tiêu</th><th>Thực hiện</th><th>Tỷ lệ đạt</th></tr>
  <tr><td>Quý I</td><td>120</td><td>126</td><td>105%</td></tr>
  <tr><td>Quý II</td><td>140</td><td>148</td><td>106%</td></tr>
  <tr><td>Quý III</td><td>150</td><td>142</td><td>95%</td></tr>
  <tr><td>Quý IV</td><td>160</td><td>175</td><td>109%</td></tr>
</table>
<h2>3. Đề xuất kế hoạch tiếp theo</h2>
<ul><li>Mở rộng đào tạo sử dụng bộ công cụ Gehihi Office PC trên máy tính bảng.</li><li>Tối ưu hóa quy trình phê duyệt nội bộ và sao lưu định kỳ.</li></ul>`, { header: 'Báo cáo tổng kết chiến lược 2027', footer: 'Tài liệu lưu hành nội bộ' })
    },
    {
      id: 'w-contract', type: 'word', name: 'Hợp đồng dịch vụ', desc: 'Điều khoản 2 bên, chữ ký chuẩn',
      color: '#F8FAFC', accent: '#1E3A8A',
      create: () => defaultWordData(`
<p style="text-align:center;"><strong>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</strong><br><strong><u>Độc lập - Tự do - Hạnh phúc</u></strong></p>
<h1 style="text-align:center; color:#1E293B;">HỢP ĐỒNG CUNG CẤP DỊCH VỤ</h1>
<p style="text-align:center;"><em>Số: 08/2026/HĐDV</em></p>
<p>Hôm nay, ngày 22 tháng 12 năm 2026, chúng tôi gồm có:</p>
<p><strong>BÊN A:</strong> Công ty TNHH Minh Phát — Đại diện: Ông Trần Minh Tuấn (Giám đốc)</p>
<p><strong>BÊN B:</strong> Công ty CP Giải pháp Số Việt — Đại diện: Bà Lê Thị Hoa (Giám đốc)</p>
<h2>Điều 1. Nội dung công việc</h2>
<p style="text-align:justify;">Bên B thực hiện tư vấn, thiết kế và bàn giao trọn gói bộ tài liệu vận hành theo đúng yêu cầu kỹ thuật của Bên A.</p>
<h2>Điều 2. Giá trị hợp đồng</h2>
<p style="text-align:justify;">Tổng giá trị: <strong>50.000.000 VNĐ</strong> (Năm mươi triệu đồng). Thanh toán thành 02 đợt.</p>
<table style="width:100%; border:none; margin-top:26px;">
  <tr>
    <td style="border:none; width:50%; text-align:center;"><strong>ĐẠI DIỆN BÊN A</strong><br><br><br><br><em>(Ký và đóng dấu)</em></td>
    <td style="border:none; width:50%; text-align:center;"><strong>ĐẠI DIỆN BÊN B</strong><br><br><br><br><em>(Ký và đóng dấu)</em></td>
  </tr>
</table>`, { margins: 'vn', footer: 'Hợp đồng dịch vụ • Mẫu chuẩn' })
    },
    {
      id: 'w-cv', type: 'word', name: 'Hồ sơ năng lực (CV)', desc: 'CV ứng tuyển hiện đại, gọn gàng',
      color: '#F0F9FF', accent: '#0F6CBD',
      create: () => defaultWordData(`
<table style="width:100%; border:none; background:#0F6CBD; color:#FFFFFF; margin-top:0;">
  <tr><td style="border:none; padding:20px 22px; color:#FFFFFF;">
    <p style="font-size:22pt; font-weight:700; margin:0; color:#FFFFFF;">NGUYỄN MINH KHÔI</p>
    <p style="font-size:12.5pt; margin:4px 0 0; color:#DBEAFE;">Chuyên viên Quản lý Dự án &bull; Hà Nội, Việt Nam</p>
    <p style="font-size:10.5pt; margin:8px 0 0; color:#EFF6FF;">Email: minhkhoi@example.com &bull; SĐT: 0912 345 678</p>
  </td></tr>
</table>
<h2>MỤC TIÊU NGHỀ NGHIỆP</h2>
<p style="text-align:justify;">Hơn 5 năm kinh nghiệm điều phối dự án phần mềm và tối ưu quy trình vận hành.</p>
<h2>KINH NGHIỆM LÀM VIỆC</h2>
<p><strong>Trưởng nhóm Dự án — Công ty Công nghệ ABC</strong> <em>(2023 – Nay)</em></p>
<ul><li>Quản lý 12 nhân sự, hoàn thành 100% dự án đúng tiến độ.</li><li>Giảm 20% chi phí vận hành nhờ chuẩn hóa tài liệu.</li></ul>
<h2>HỌC VẤN &amp; KỸ NĂNG</h2>
<table><tr><th>Học vấn</th><th>Kỹ năng nổi bật</th></tr><tr><td>Cử nhân Quản trị Kinh doanh (2017–2021)</td><td>Lập kế hoạch, Office nâng cao, Tiếng Anh IELTS 7.0</td></tr></table>`, { margins: 'narrow' })
    },
    {
      id: 'w-minutes', type: 'word', name: 'Biên bản cuộc họp', desc: 'Ghi nhận nội dung & phân công',
      color: '#FFFFFF', accent: '#0F766E',
      create: () => defaultWordData(`
<h1 style="text-align:center;">BIÊN BẢN CUỘC HỌP</h1>
<p><strong>Chủ đề:</strong> Họp giao ban đầu tuần &amp; phân công tiến độ<br><strong>Thời gian:</strong> 08:30 – 10:00, ngày 22/12/2026<br><strong>Chủ trì:</strong> Anh Nguyễn Hoàng Nam &nbsp;|&nbsp; <strong>Thư ký:</strong> Chị Phạm Thu Trang</p>
<hr>
<h2>1. Nội dung trao đổi chính</h2>
<ol><li>Đánh giá kết quả thực hiện các đầu việc tuần trước.</li><li>Thống nhất kế hoạch phát hành sản phẩm mới.</li></ol>
<h2>2. Bảng phân công nhiệm vụ</h2>
<table><tr><th>STT</th><th>Công việc</th><th>Phụ trách</th><th>Hạn</th></tr><tr><td>1</td><td>Hoàn thiện slide thuyết trình</td><td>Thu Trang</td><td>25/12/2026</td></tr><tr><td>2</td><td>Kiểm thử và đóng gói tài liệu</td><td>Hoàng Nam</td><td>28/12/2026</td></tr></table>`, { footer: 'Biên bản họp nội bộ' })
    },
    {
      id: 'w-don', type: 'word', name: 'Đơn xin việc / Đề nghị', desc: 'Mẫu đơn chuẩn hành chính Việt Nam',
      color: '#FFFFFF', accent: '#1D4ED8',
      create: () => defaultWordData(`
<p style="text-align:center;"><strong>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</strong><br><strong><u>Độc lập - Tự do - Hạnh phúc</u></strong></p>
<h1 style="text-align:center;">ĐƠN XIN ỨNG TUYỂN</h1>
<p><strong>Kính gửi:</strong> Phòng Nhân sự &amp; Ban Giám đốc Công ty</p>
<p>Tôi tên là: <strong>Nguyễn Minh Anh</strong> — Sinh ngày: 15/08/2000<br>Số điện thoại: 0987 654 321 — Email: minhanh@example.com</p>
<p style="text-indent:30px; text-align:justify;">Qua tìm hiểu thông tin tuyển dụng, tôi được biết Quý Công ty đang tìm kiếm nhân sự cho vị trí Chuyên viên Điều phối. Với kinh nghiệm thực tế và tinh thần trách nhiệm cao, tôi viết đơn này kính đề nghị Quý Công ty xem xét cho tôi được tham gia phỏng vấn.</p>
<p style="text-indent:30px; text-align:justify;">Tôi xin cam đoan các thông tin trong hồ sơ là hoàn toàn đúng sự thật. Trân trọng cảm ơn!</p>
<p style="text-align:right; margin-top:26px;"><em>Hà Nội, ngày 22 tháng 12 năm 2026</em><br><strong>Người làm đơn</strong><br><br><br><em>(Ký và ghi rõ họ tên)</em></p>`, { margins: 'vn' })
    },
    {
      id: 'w-thesis', type: 'word', name: 'Tiểu luận / Nghiên cứu', desc: 'Bìa khung đôi, mục lục, chương & trích dẫn',
      color: '#FAF5FF', accent: '#6D28D9',
      create: () => defaultWordData(`
<div class="cover-block" style="border-color:#6D28D9;border-top-color:#6D28D9;">
  <p style="font-weight:700;font-size:12pt;">BỘ GIÁO DỤC VÀ ĐÀO TẠO &bull; TRƯỜNG ĐẠI HỌC QUỐC GIA</p>
  <h1 style="font-size:22pt;color:#3B0764;margin:28px 0 12px;">BÀI TIỂU LUẬN KẾT THÚC HỌC PHẦN</h1>
  <p style="font-size:14pt;font-weight:700;">Đề tài: Ứng dụng công nghệ số trong nâng cao hiệu suất học tập</p>
  <p style="margin-top:34px;font-size:12pt;">Sinh viên thực hiện: <strong>Trần Gia Bảo</strong> — MSSV: 20240123<br>Giảng viên hướng dẫn: TS. Lê Hoàng Minh</p>
</div>
<div class="page-break">NGẮT TRANG</div>
<h1>CHƯƠNG 1. ĐẶT VẤN ĐỀ</h1>
<p class="drop-cap" style="text-align:justify;">Trong kỷ nguyên chuyển đổi số, máy tính bảng kết hợp với bộ công cụ văn phòng chuẩn PC đang thay đổi cách sinh viên và nhân viên tri thức soạn thảo, nghiên cứu và trình bày ý tưởng mọi lúc mọi nơi.</p>
<h2>1.1. Mục tiêu nghiên cứu</h2>
<p style="text-align:justify;">Đánh giá hiệu quả của giao diện soạn thảo trực quan và phương pháp trình bày dữ liệu bằng biểu đồ.</p>
<h1>CHƯƠNG 2. KẾT QUẢ &amp; THẢO LUẬN</h1>
<p>Phương trình mô tả tốc độ tăng trưởng hiệu suất:</p>
<p style="text-align:center;"><span class="equation-block">E = (Q<sub>out</sub> / T<sub>work</sub>) × 100%</span></p>`, { pageBorder: 'double', header: 'Tiểu luận nghiên cứu khoa học', footer: 'Trang' })
    }
  ];

  const PPT_TEMPLATES = [
    {
      id: 'p-blank', type: 'ppt', name: 'Trình chiếu trống (16:9)', desc: 'Slide tiêu đề sạch, sẵn sàng thiết kế',
      bg: 'linear-gradient(135deg, #FFFFFF 0%, #F1F5F9 100%)', accent: '#C43E1C',
      create: () => ({
        aspect: '16:9', themeId: 'fluent-orange',
        slides: [
          makeSlide({
            bg: '#FFFFFF', bgGrad: 'linear-gradient(135deg, #FFFFFF 0%, #FCEEE8 100%)',
            elements: [
              makeEl({ type: 'shape', shape: 'rect', x: 0, y: 0, w: 18, h: 540, fill: '#C43E1C' }),
              makeEl({ type: 'text', x: 76, y: 180, w: 808, h: 100, text: 'Tiêu đề bài thuyết trình', fontSize: 48, bold: true, color: '#7C2D12', anim: 'fadeIn' }),
              makeEl({ type: 'text', x: 76, y: 292, w: 680, h: 60, text: 'Nhấn đúp vào khung chữ để nhập phụ đề hoặc tên tác giả', fontSize: 22, color: '#4B5563', anim: 'flyUp' })
            ],
            notes: 'Giới thiệu tổng quan về chủ đề và mục tiêu buổi thuyết trình.'
          })
        ]
      })
    },
    {
      id: 'p-pitch', type: 'ppt', name: 'Pitch Deck Kinh doanh', desc: '5 slides: Vấn đề, Giải pháp, Biểu đồ & Lộ trình',
      bg: 'linear-gradient(135deg, #0F172A 0%, #1E293B 100%)', accent: '#38BDF8',
      create: () => ({
        aspect: '16:9', themeId: 'midnight',
        slides: [
          makeSlide({
            bg: '#0F172A', bgGrad: 'linear-gradient(135deg, #0F172A 0%, #1E3A5F 100%)', transition: 'fade',
            notes: 'Slide mở đầu: Nêu rõ tầm nhìn sản phẩm trong 30 giây.',
            elements: [
              makeEl({ type: 'shape', shape: 'roundRect', x: 70, y: 120, w: 180, h: 36, fill: '#0284C7', radius: 18 }),
              makeEl({ type: 'text', x: 70, y: 124, w: 180, h: 30, text: 'PITCH DECK 2027', fontSize: 13, bold: true, color: '#FFFFFF', align: 'center', vAlign: 'middle' }),
              makeEl({ type: 'text', x: 70, y: 180, w: 780, h: 158, text: 'GIẢI PHÁP VĂN PHÒNG\nTHẾ HỆ MỚI', fontSize: 52, bold: true, color: '#FFFFFF', anim: 'flyUp' }),
              makeEl({ type: 'text', x: 70, y: 344, w: 660, h: 68, text: 'Tối ưu năng suất làm việc trên máy tính bảng với giao diện PC chuẩn mực.', fontSize: 21, color: '#CBD5E1', anim: 'fadeIn' }),
              makeEl({ type: 'shape', shape: 'circle', x: 760, y: 150, w: 260, h: 260, fill: '#38BDF8', opacity: 0.14 }),
              makeEl({ type: 'shape', shape: 'circle', x: 820, y: 260, w: 170, h: 170, fill: '#F59E0B', opacity: 0.16 })
            ]
          }),
          makeSlide({
            bg: '#FFFFFF', transition: 'slide',
            notes: 'So sánh rõ thách thức hiện tại và giải pháp của chúng ta.',
            elements: [
              makeEl({ type: 'shape', shape: 'rect', x: 0, y: 0, w: 960, h: 10, fill: '#0F6CBD' }),
              makeEl({ type: 'text', x: 60, y: 42, w: 840, h: 58, text: 'Vấn đề & Cơ hội thị trường', fontSize: 34, bold: true, color: '#0F172A' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 60, y: 135, w: 400, h: 320, fill: '#FEF2F2', stroke: '#FECACA', strokeWidth: 2, radius: 14, anim: 'flyLeft' }),
              makeEl({ type: 'text', x: 86, y: 162, w: 348, h: 42, text: '⚠ Thách thức hiện tại', fontSize: 22, bold: true, color: '#B91C1C' }),
              makeEl({ type: 'text', x: 86, y: 218, w: 348, h: 210, text: '• Giao diện mobile bị cắt giảm nhiều tính năng.\n• Khó chỉnh sửa bảng, bố cục và biểu đồ.\n• Phụ thuộc Internet và tài khoản đám mây.', fontSize: 18, color: '#374151' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 500, y: 135, w: 400, h: 320, fill: '#ECFDF5', stroke: '#A7F3D0', strokeWidth: 2, radius: 14, anim: 'flyUp' }),
              makeEl({ type: 'text', x: 526, y: 162, w: 348, h: 42, text: '✓ Giải pháp Gehihi Office PC', fontSize: 22, bold: true, color: '#047857' }),
              makeEl({ type: 'text', x: 526, y: 218, w: 348, h: 210, text: '• Thanh Ribbon đầy đủ như trên máy tính.\n• Chạy offline 100%, lưu trữ an toàn trên máy.\n• Xuất PDF và tệp Gehihi Docs (.docx) chuyên nghiệp.', fontSize: 18, color: '#374151' })
            ]
          }),
          makeSlide({
            bg: '#FFFFFF', transition: 'push',
            notes: 'Giải thích tốc độ tăng trưởng doanh thu qua biểu đồ cột.',
            elements: [
              makeEl({ type: 'shape', shape: 'rect', x: 0, y: 0, w: 960, h: 10, fill: '#0D9488' }),
              makeEl({ type: 'text', x: 60, y: 40, w: 840, h: 52, text: 'Tăng trưởng doanh thu theo quý', fontSize: 32, bold: true, color: '#0F172A' }),
              makeEl({
                type: 'chart', x: 65, y: 118, w: 540, h: 350, anim: 'zoomIn',
                chart: { kind: 'bar', title: 'Doanh thu (tỷ VNĐ)', labels: ['Q1/26', 'Q2/26', 'Q3/26', 'Q4/26'], values: [12, 18, 25, 34], colors: ['#0D9488', '#D97706', '#7E22CE', '#4F46E5'] }
              }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 640, y: 140, w: 255, h: 130, fill: '#ECFDF5', radius: 12 }),
              makeEl({ type: 'text', x: 660, y: 158, w: 215, h: 52, text: '+183%', fontSize: 42, bold: true, color: '#0D9488', align: 'center' }),
              makeEl({ type: 'text', x: 660, y: 214, w: 215, h: 38, text: 'Tăng trưởng cả năm', fontSize: 16, color: '#334155', align: 'center' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 640, y: 298, w: 255, h: 130, fill: '#FFFBEB', radius: 12 }),
              makeEl({ type: 'text', x: 660, y: 316, w: 215, h: 52, text: '89 Tỷ', fontSize: 40, bold: true, color: '#D97706', align: 'center' }),
              makeEl({ type: 'text', x: 660, y: 372, w: 215, h: 38, text: 'Tổng doanh thu 2026', fontSize: 16, color: '#334155', align: 'center' })
            ]
          }),
          makeSlide({
            bg: '#FFFFFF', transition: 'zoom',
            elements: [
              makeEl({ type: 'shape', shape: 'rect', x: 0, y: 0, w: 960, h: 10, fill: '#D97706' }),
              makeEl({ type: 'text', x: 60, y: 40, w: 840, h: 52, text: 'Lộ trình triển khai 2027', fontSize: 32, bold: true, color: '#0F172A' }),
              makeEl({
                type: 'table', x: 60, y: 130, w: 840, h: 280,
                table: {
                  rows: [
                    ['Giai đoạn', 'Mục tiêu chính', 'Thời gian', 'Trạng thái'],
                    ['Giai đoạn 1', 'Ra mắt Gehihi Docs & Gehihi Slides', 'Tháng 1', 'Hoàn thành'],
                    ['Giai đoạn 2', 'SmartArt, Hoạt ảnh & Bút Lenovo', 'Tháng 3', 'Hoàn thành'],
                    ['Giai đoạn 3', 'Mở rộng hệ sinh thái Tablet', 'Tháng 6', 'Kế hoạch']
                  ],
                  headerBg: '#0D9488', headerColor: '#FFFFFF'
                }
              })
            ]
          }),
          makeSlide({
            bg: '#0F172A', bgGrad: 'linear-gradient(135deg, #0C4A6E 0%, #0F172A 100%)', transition: 'fade',
            elements: [
              makeEl({ type: 'text', x: 80, y: 185, w: 800, h: 90, text: 'XIN CẢM ƠN!', fontSize: 54, bold: true, color: '#FFFFFF', align: 'center', anim: 'zoomIn' }),
              makeEl({ type: 'text', x: 140, y: 285, w: 680, h: 60, text: 'Rất mong nhận được câu hỏi và góp ý từ Quý vị.', fontSize: 22, color: '#BAE6FD', align: 'center' })
            ]
          })
        ]
      })
    },
    {
      id: 'p-edu', type: 'ppt', name: 'Bài giảng / Học thuật', desc: '4 slides bố cục rõ ràng, dễ thuyết trình',
      bg: 'linear-gradient(135deg, #F0FDF4 0%, #DCFCE7 100%)', accent: '#0F766E',
      create: () => ({
        aspect: '16:9', themeId: 'emerald',
        slides: [
          makeSlide({
            bg: '#FFFFFF', bgGrad: 'linear-gradient(135deg, #0F766E 0%, #115E59 100%)',
            elements: [
              makeEl({ type: 'text', x: 70, y: 170, w: 820, h: 100, text: 'CHỦ ĐỀ BÀI GIẢNG', fontSize: 48, bold: true, color: '#FFFFFF', align: 'center' }),
              makeEl({ type: 'text', x: 140, y: 285, w: 680, h: 56, text: 'Giảng viên / Nhóm trình bày • Học kỳ I', fontSize: 22, color: '#CCFBF1', align: 'center' })
            ]
          }),
          makeSlide({
            bg: '#FFFFFF',
            elements: [
              makeEl({ type: 'text', x: 60, y: 40, w: 840, h: 54, text: 'Nội dung bài học', fontSize: 34, bold: true, color: '#064E3B' }),
              makeEl({ type: 'shape', shape: 'rect', x: 60, y: 102, w: 120, h: 5, fill: '#10B981' }),
              makeEl({ type: 'text', x: 60, y: 140, w: 840, h: 320, text: '1. Khái niệm nền tảng và bối cảnh.\n\n2. Phân tích cấu trúc và nguyên lý.\n\n3. Ví dụ thực tế minh họa.\n\n4. Tổng kết và thảo luận.', fontSize: 23, color: '#334155' })
            ]
          }),
          makeSlide({
            bg: '#F8FAFC',
            elements: [
              makeEl({ type: 'text', x: 60, y: 42, w: 840, h: 54, text: '3 Điểm chính cần ghi nhớ', fontSize: 34, bold: true, color: '#064E3B' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 60, y: 140, w: 260, h: 280, fill: '#ECFDF5', stroke: '#6EE7B7', strokeWidth: 2, radius: 12 }),
              makeEl({ type: 'text', x: 80, y: 165, w: 220, h: 42, text: 'Ý tưởng 1', fontSize: 22, bold: true, color: '#047857', align: 'center' }),
              makeEl({ type: 'text', x: 80, y: 220, w: 220, h: 160, text: 'Tóm tắt khái niệm cốt lõi ngắn gọn.', fontSize: 17, color: '#374151', align: 'center' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 350, y: 140, w: 260, h: 280, fill: '#EFF6FF', stroke: '#93C5FD', strokeWidth: 2, radius: 12 }),
              makeEl({ type: 'text', x: 370, y: 165, w: 220, h: 42, text: 'Ý tưởng 2', fontSize: 22, bold: true, color: '#1D4ED8', align: 'center' }),
              makeEl({ type: 'text', x: 370, y: 220, w: 220, h: 160, text: 'Liên hệ thực tiễn dễ áp dụng.', fontSize: 17, color: '#374151', align: 'center' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 640, y: 140, w: 260, h: 280, fill: '#FFFBEB', stroke: '#FCD34D', strokeWidth: 2, radius: 12 }),
              makeEl({ type: 'text', x: 660, y: 165, w: 220, h: 42, text: 'Ý tưởng 3', fontSize: 22, bold: true, color: '#B45309', align: 'center' }),
              makeEl({ type: 'text', x: 660, y: 220, w: 220, h: 160, text: 'Đưa ra bài học kinh nghiệm.', fontSize: 17, color: '#374151', align: 'center' })
            ]
          }),
          makeSlide({
            bg: '#064E3B',
            elements: [
              makeEl({ type: 'text', x: 80, y: 195, w: 800, h: 80, text: 'HỎI & ĐÁP (Q&A)', fontSize: 48, bold: true, color: '#FFFFFF', align: 'center' }),
              makeEl({ type: 'text', x: 140, y: 290, w: 680, h: 50, text: 'Cảm ơn các bạn đã chú ý lắng nghe!', fontSize: 22, color: '#A7F3D0', align: 'center' })
            ]
          })
        ]
      })
    },
    {
      id: 'p-quarterly', type: 'ppt', name: 'Báo cáo Quý có Biểu đồ', desc: 'Biểu đồ tròn, đường KPI & phân tích',
      bg: 'linear-gradient(135deg, #EFF6FF 0%, #DBEAFE 100%)', accent: '#185ABD',
      create: () => ({
        aspect: '16:9', themeId: 'office-light',
        slides: [
          makeSlide({
            bg: '#FFFFFF', bgGrad: 'linear-gradient(135deg, #103F91 0%, #185ABD 100%)',
            elements: [
              makeEl({ type: 'text', x: 70, y: 160, w: 820, h: 110, text: 'BÁO CÁO KẾT QUẢ\nKINH DOANH QUÝ IV', fontSize: 46, bold: true, color: '#FFFFFF' }),
              makeEl({ type: 'text', x: 70, y: 310, w: 640, h: 50, text: 'Phân tích số liệu, thị phần và kế hoạch Quý tiếp theo', fontSize: 21, color: '#DBEAFE' })
            ]
          }),
          makeSlide({
            bg: '#FFFFFF',
            elements: [
              makeEl({ type: 'text', x: 60, y: 38, w: 840, h: 52, text: 'Cơ cấu thị phần theo khu vực', fontSize: 32, bold: true, color: '#103F91' }),
              makeEl({ type: 'chart', x: 70, y: 112, w: 460, h: 360, chart: { kind: 'pie', title: 'Tỷ trọng (%)', labels: ['Miền Bắc', 'Miền Nam', 'Miền Trung', 'Quốc tế'], values: [38, 42, 12, 8], colors: ['#185ABD', '#C43E1C', '#0F766E', '#F59E0B'] } }),
              makeEl({ type: 'text', x: 560, y: 160, w: 340, h: 260, text: '• Miền Nam dẫn đầu với 42%.\n\n• Miền Bắc tăng trưởng ổn định 38%.\n\n• Thị trường quốc tế mở rộng nhanh.', fontSize: 19, color: '#334155' })
            ]
          }),
          makeSlide({
            bg: '#FFFFFF',
            elements: [
              makeEl({ type: 'text', x: 60, y: 38, w: 840, h: 52, text: 'Hiệu suất các phòng ban', fontSize: 32, bold: true, color: '#103F91' }),
              makeEl({ type: 'chart', x: 80, y: 120, w: 800, h: 350, chart: { kind: 'line', title: 'Hoàn thành KPI (%)', labels: ['T7', 'T8', 'T9', 'T10', 'T11', 'T12'], values: [86, 91, 89, 95, 102, 108], colors: ['#185ABD'] } })
            ]
          })
        ]
      })
    },
    {
      id: 'p-company', type: 'ppt', name: 'Hồ sơ Công ty (Profile)', desc: 'Phong cách cực quang hiện đại, sang trọng',
      bg: 'radial-gradient(circle at 20% 20%, #312E81 0%, #0F172A 65%, #064E3B 100%)', accent: '#818CF8',
      create: () => ({
        aspect: '16:9', themeId: 'aurora-mesh',
        slides: [
          makeSlide({
            bg: '#0F172A', bgGrad: 'radial-gradient(circle at 15% 20%, #312E81 0%, #0F172A 55%, #064E3B 100%)',
            elements: [
              makeEl({ type: 'text', x: 70, y: 145, w: 820, h: 120, text: 'COMPANY PROFILE\n2027', fontSize: 54, bold: true, color: '#FFFFFF', anim: 'fadeIn' }),
              makeEl({ type: 'text', x: 70, y: 295, w: 640, h: 58, text: 'Kiến tạo giá trị bền vững bằng đổi mới sáng tạo & công nghệ', fontSize: 21, color: '#C7D2FE' }),
              makeEl({ type: 'shape', shape: 'rect', x: 70, y: 375, w: 140, h: 6, fill: '#34D399' })
            ]
          }),
          makeSlide({
            bg: '#FFFFFF',
            elements: [
              makeEl({ type: 'text', x: 60, y: 36, w: 840, h: 52, text: 'Con số ấn tượng', fontSize: 34, bold: true, color: '#1E1B4B' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 60, y: 138, w: 260, h: 220, fill: '#EEF2FF', radius: 16 }),
              makeEl({ type: 'text', x: 70, y: 175, w: 240, h: 65, text: '10+ Năm', fontSize: 40, bold: true, color: '#4F46E5', align: 'center' }),
              makeEl({ type: 'text', x: 70, y: 250, w: 240, h: 60, text: 'Kinh nghiệm triển khai dự án doanh nghiệp', fontSize: 15, color: '#475569', align: 'center' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 350, y: 138, w: 260, h: 220, fill: '#ECFDF5', radius: 16 }),
              makeEl({ type: 'text', x: 360, y: 175, w: 240, h: 65, text: '500+', fontSize: 42, bold: true, color: '#059669', align: 'center' }),
              makeEl({ type: 'text', x: 360, y: 250, w: 240, h: 60, text: 'Khách hàng tin tưởng toàn quốc', fontSize: 15, color: '#475569', align: 'center' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 640, y: 138, w: 260, h: 220, fill: '#FFF7ED', radius: 16 }),
              makeEl({ type: 'text', x: 650, y: 175, w: 240, h: 65, text: '99.2%', fontSize: 42, bold: true, color: '#EA580C', align: 'center' }),
              makeEl({ type: 'text', x: 650, y: 250, w: 240, h: 60, text: 'Mức độ hài lòng sau bàn giao', fontSize: 15, color: '#475569', align: 'center' })
            ]
          })
        ]
      })
    },
    {
      id: 'p-process', type: 'ppt', name: 'Infographic Quy trình', desc: 'Sơ đồ 4 bước trực quan & SWOT',
      bg: 'linear-gradient(135deg, #FFF1F2 0%, #FFEDD5 55%, #FEF9C3 100%)', accent: '#BE123C',
      create: () => ({
        aspect: '16:9', themeId: 'sunset-pro',
        slides: [
          makeSlide({
            bg: '#FFFFFF', bgGrad: 'linear-gradient(135deg, #FFF1F2 0%, #FFEDD5 55%, #FEF9C3 100%)',
            elements: [
              makeEl({ type: 'text', x: 60, y: 38, w: 840, h: 54, text: 'Quy trình triển khai 4 Bước', fontSize: 34, bold: true, color: '#881337' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 50, y: 175, w: 190, h: 210, fill: '#185ABD', radius: 14, shadow: true }),
              makeEl({ type: 'text', x: 60, y: 198, w: 170, h: 170, text: '01\nKhảo sát\n\nThu thập yêu cầu & phân tích mục tiêu', fontSize: 17, bold: true, color: '#FFFFFF', align: 'center' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 270, y: 175, w: 190, h: 210, fill: '#0F766E', radius: 14, shadow: true }),
              makeEl({ type: 'text', x: 280, y: 198, w: 170, h: 170, text: '02\nThiết kế\n\nLên khung giải pháp & giao diện mẫu', fontSize: 17, bold: true, color: '#FFFFFF', align: 'center' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 490, y: 175, w: 190, h: 210, fill: '#D97706', radius: 14, shadow: true }),
              makeEl({ type: 'text', x: 500, y: 198, w: 170, h: 170, text: '03\nTriển khai\n\nThực thi & kiểm thử chất lượng', fontSize: 17, bold: true, color: '#FFFFFF', align: 'center' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 710, y: 175, w: 190, h: 210, fill: '#C43E1C', radius: 14, shadow: true }),
              makeEl({ type: 'text', x: 720, y: 198, w: 170, h: 170, text: '04\nBàn giao\n\nĐào tạo sử dụng & hỗ trợ lâu dài', fontSize: 17, bold: true, color: '#FFFFFF', align: 'center' })
            ]
          })
        ]
      })
    }
  ];

  function createStarterWorkspace() {
    const f1 = { id: 'fld_admin', name: 'Công việc & Hành chính', parentId: null, createdAt: Date.now() - 86400000 * 5, isTrashed: false };
    const f2 = { id: 'fld_proj', name: 'Dự án & Báo cáo', parentId: null, createdAt: Date.now() - 86400000 * 4, isTrashed: false };
    const f3 = { id: 'fld_pres', name: 'Bài thuyết trình', parentId: null, createdAt: Date.now() - 86400000 * 3, isTrashed: false };
    const now = Date.now();
    return {
      version: 3,
      uiTheme: 'light',
      folders: [f1, f2, f3],
      files: [
        { id: 'doc_cv1', title: 'Công văn đề xuất kế hoạch 2027', type: 'word', folderId: f1.id, tag: 'work', starred: true, isTrashed: false, pin: '', versions: [], createdAt: now - 3600000 * 12, updatedAt: now - 3600000 * 2, wordData: WORD_TEMPLATES[1].create() },
        { id: 'doc_rp1', title: 'Báo cáo tổng kết dự án số hóa', type: 'word', folderId: f2.id, tag: 'important', starred: false, isTrashed: false, pin: '', versions: [], createdAt: now - 3600000 * 40, updatedAt: now - 3600000 * 8, wordData: WORD_TEMPLATES[2].create() },
        { id: 'ppt_p1', title: 'Thuyết trình chiến lược sản phẩm', type: 'ppt', folderId: f3.id, tag: 'important', starred: true, isTrashed: false, pin: '', versions: [], createdAt: now - 3600000 * 30, updatedAt: now - 3600000 * 1, pptData: PPT_TEMPLATES[1].create() },
        { id: 'ppt_q4', title: 'Báo cáo kết quả kinh doanh Quý IV', type: 'ppt', folderId: f2.id, tag: 'done', starred: false, isTrashed: false, pin: '', versions: [], createdAt: now - 3600000 * 60, updatedAt: now - 3600000 * 15, pptData: PPT_TEMPLATES[3].create() }
      ],
      openTabs: [],
      activeTab: 'hub',
      splitView: { enabled: false, rightTabId: null, activePane: 'left', ratio: 50 }
    };
  }

  function summarizeFileMetrics(file) {
    if (!file) return '';
    if (file.type === 'word') {
      const txt = stripTags((file.wordData && file.wordData.html) || '');
      const words = txt ? txt.split(/\s+/).filter(Boolean).length : 0;
      return `${words} từ`;
    }
    if (file.type === 'pdf') {
      return `${(file.pdfData && file.pdfData.pageCount) || 1} trang PDF`;
    }
    const cnt = (file.pptData && Array.isArray(file.pptData.slides)) ? file.pptData.slides.length : 0;
    return `${cnt} slide`;
  }

  function recordAutoVersion(file, customLabel = '', force = false) {
    if (!file) return false;
    if (!Array.isArray(file.versions)) file.versions = [];
    const now = Date.now();
    const latest = file.versions[0];
    // Throttle automatic checkpoints to 90s unless forced (e.g. before AI replace)
    if (!force && latest && latest.auto && (now - (latest.savedAt || 0) < 90000)) {
      return false;
    }
    const payload = file.type === 'word'
      ? file.wordData
      : file.type === 'pdf'
        ? { pageInk: (file.pdfData && file.pdfData.pageInk) || {}, inkVisible: !file.pdfData || file.pdfData.inkVisible !== false }
        : file.pptData;
    const snapStr = JSON.stringify(payload);
    if (latest && JSON.stringify(latest.snapshot) === snapStr) return false;

    const d = new Date(now);
    const hhmm = `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
    const metric = summarizeFileMetrics(file);
    file.versions.unshift({
      id: uid('ver'),
      label: customLabel || `Mốc tự động ${hhmm}`,
      summary: metric,
      auto: !customLabel,
      savedAt: now,
      snapshot: JSON.parse(snapStr)
    });
    if (file.versions.length > 25) file.versions.length = 25;
    return true;
  }

  function loadWorkspace() {
    let raw = '';
    try {
      raw = hasNative() ? (window.NativeOffice.loadWorkspaceJson() || '') : (localStorage.getItem(LS_KEY) || '');
    } catch (_) { raw = ''; }
    if (raw) {
      try {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.files) && Array.isArray(parsed.folders)) {
          parsed.openTabs = Array.isArray(parsed.openTabs) ? parsed.openTabs : [];
          parsed.activeTab = parsed.activeTab || 'hub';
          parsed.uiTheme = parsed.uiTheme || 'colorful';
          parsed.splitView = Object.assign(
            { enabled: false, rightTabId: null, activePane: 'left', ratio: 50 },
            parsed.splitView || {}
          );
          parsed.files.forEach((f) => {
            if (!Array.isArray(f.versions)) f.versions = [];
            if (f.type === 'word' && f.wordData) {
              if (!Array.isArray(f.wordData.comments)) f.wordData.comments = [];
              if (!Array.isArray(f.wordData.inkStrokes)) f.wordData.inkStrokes = [];
              if (f.wordData.inkVisible == null) f.wordData.inkVisible = true;
            }
            if (f.type === 'ppt' && f.pptData && Array.isArray(f.pptData.slides)) {
              f.pptData.slides.forEach((sl) => {
                if (!Array.isArray(sl.inkStrokes)) sl.inkStrokes = [];
                if (sl.inkVisible == null) sl.inkVisible = true;
              });
            }
            if (f.type === 'pdf') {
              f.pdfData = defaultPdfData(f.pdfData || {});
            }
          });
          return parsed;
        }
      } catch (_) {}
    }
    const ws = createStarterWorkspace();
    saveWorkspace(ws);
    return ws;
  }

  function saveWorkspace(ws) {
    const json = JSON.stringify(ws);
    try {
      if (hasNative()) return !!window.NativeOffice.saveWorkspaceJson(json);
      localStorage.setItem(LS_KEY, json);
      return true;
    } catch (e) {
      console.error('Save workspace failed', e);
      return false;
    }
  }

  function buildWordDocFile(file) {
    const wd = file.wordData || defaultWordData();
    const isLand = wd.orientation === 'landscape';
    const marginMap = { normal: '2.54cm', vn: '2cm 2cm 2cm 3cm', narrow: '1.27cm', wide: '3.8cm' };
    const pad = marginMap[wd.margins] || '2.54cm';
    return `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
<head><meta charset="utf-8"><title>${escHtml(file.title)}</title>
<style>
  @page { size: ${wd.paperSize === 'Letter' ? 'letter' : wd.paperSize === 'Legal' ? 'legal' : 'A4'} ${isLand ? 'landscape' : 'portrait'}; margin: ${pad}; }
  body { font-family: "Times New Roman", serif; font-size: 13pt; line-height: 1.45; color: #111827; background: ${wd.pageColor || '#FFFFFF'}; }
  h1 { font-size: 19pt; color: #103F91; } h2 { font-size: 15pt; color: #185ABD; }
  table { border-collapse: collapse; width: 100%; } td, th { border: 1px solid #94A3B8; padding: 6px 8px; vertical-align: top; }
  th { background: #E8F0FE; font-weight: bold; } .page-break { page-break-after: always; }
</style></head><body>
${wd.header ? `<div style="font-size:10pt;color:#666;border-bottom:1px solid #ddd;margin-bottom:12px;padding-bottom:4px;">${escHtml(wd.header)}</div>` : ''}
${wd.html || ''}
${wd.footer ? `<div style="font-size:10pt;color:#666;border-top:1px solid #ddd;margin-top:16px;padding-top:4px;">${escHtml(wd.footer)}</div>` : ''}
</body></html>`;
  }

  function buildWordTxtFile(file) {
    const wd = file.wordData || defaultWordData();
    const tmp = document.createElement('div');
    tmp.innerHTML = wd.html || '';
    return tmp.innerText || tmp.textContent || '';
  }

  function buildPptHtmlFile(file, renderSlideInnerFn) {
    const pd = file.pptData || { aspect: '16:9', slides: [] };
    const W = 960, H = pd.aspect === '4:3' ? 720 : 540;
    const slidesHtml = pd.slides.map((sl, i) => `
      <div class="slide" data-idx="${i}" style="display:${i === 0 ? 'block' : 'none'}; width:${W}px; height:${H}px; background:${sl.bgImage ? `url('${sl.bgImage}') center/cover` : (sl.bgGrad || sl.bg || '#FFFFFF')}; position:relative; overflow:hidden; box-shadow:0 12px 40px rgba(0,0,0,.45);">
        ${renderSlideInnerFn(sl)}
      </div>`).join('');
    return `<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8"><title>${escHtml(file.title)}</title>
<style>
  body { margin:0; background:#0F172A; display:flex; flex-direction:column; align-items:center; justify-content:center; min-height:100vh; font-family:"Segoe UI",Arial,sans-serif; color:#FFF; }
  .controls { margin-top:16px; display:flex; gap:12px; align-items:center; }
  button { padding:8px 16px; border:none; border-radius:6px; background:#C43E1C; color:#FFF; font-weight:600; cursor:pointer; }
  .ppt-el { position:absolute; box-sizing:border-box; } .ppt-el-content { width:100%; height:100%; overflow:hidden; }
  .ppt-el-text { width:100%; height:100%; padding:8px 10px; white-space:pre-wrap; line-height:1.32; }
  table { width:100%; height:100%; border-collapse:collapse; } td, th { border:1px solid rgba(100,116,139,.5); padding:5px 7px; }
</style></head><body>${slidesHtml}
<div class="controls"><button onclick="go(-1)">◀ Trước</button><span id="lbl">1 / ${pd.slides.length}</span><button onclick="go(1)">Tiếp ▶</button></div>
<script>let idx=0,total=${pd.slides.length};function go(d){const els=document.querySelectorAll('.slide');els[idx].style.display='none';idx=(idx+d+total)%total;els[idx].style.display='block';document.getElementById('lbl').textContent=(idx+1)+' / '+total;}document.addEventListener('keydown',e=>{if(e.key==='ArrowRight'||e.key===' ')go(1);if(e.key==='ArrowLeft')go(-1);});</script></body></html>`;
  }

  function exportFile(fileName, mimeType, content) {
    if (hasNative()) { window.NativeOffice.exportFileToDevice(fileName, mimeType, content, false); return; }
    const blob = new Blob([content], { type: mimeType + ';charset=utf-8' });
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = fileName;
    document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 200);
  }

  function shareFile(fileName, mimeType, content) {
    if (hasNative()) { window.NativeOffice.shareFile(fileName, mimeType, content); return; }
    window.OfficeApp && window.OfficeApp.toast('Chia sẻ hệ thống hoạt động trên ứng dụng Android APK.');
  }

  const imageCallbacks = {};
  window.__onNativeImagePicked = function (cbId, dataUri) {
    const fn = imageCallbacks[cbId];
    if (fn) { delete imageCallbacks[cbId]; fn(dataUri); }
  };

  function pickImage(callback) {
    if (hasNative()) { const cbId = uid('imgcb'); imageCallbacks[cbId] = callback; window.NativeOffice.pickImageFromDevice(cbId); return; }
    const input = document.createElement('input'); input.type = 'file'; input.accept = 'image/svg+xml,image/png,image/jpeg,image/webp,image/*';
    input.onchange = () => { const f = input.files && input.files[0]; if (!f) return; const r = new FileReader(); r.onload = () => callback(String(r.result || '')); r.readAsDataURL(f); };
    input.click();
  }

  /* ==================== BINARY BLOB STORE (IndexedDB + Memory Fallback) ==================== */
  const IDB_NAME = 'office_pc_blobs_v1';
  const IDB_STORE = 'blobs';
  const memBlobs = new Map();

  function openBlobDb() {
    return new Promise((resolve) => {
      if (typeof indexedDB === 'undefined') { resolve(null); return; }
      try {
        const req = indexedDB.open(IDB_NAME, 1);
        req.onupgradeneeded = () => {
          const db = req.result;
          if (!db.objectStoreNames.contains(IDB_STORE)) db.createObjectStore(IDB_STORE);
        };
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => resolve(null);
      } catch (_) {
        resolve(null);
      }
    });
  }

  async function saveBrowserBlob(blobId, data) {
    if (!blobId || !data) return false;
    const u8 = data instanceof Uint8Array ? data.slice() : new Uint8Array(data);
    memBlobs.set(blobId, u8);
    const db = await openBlobDb();
    if (!db) return true;
    return new Promise((resolve) => {
      try {
        const tx = db.transaction(IDB_STORE, 'readwrite');
        tx.objectStore(IDB_STORE).put(u8, blobId);
        tx.oncomplete = () => resolve(true);
        tx.onerror = () => resolve(true);
      } catch (_) {
        resolve(true);
      }
    });
  }

  async function loadBrowserBlob(blobId) {
    if (!blobId) return null;
    if (memBlobs.has(blobId)) return memBlobs.get(blobId).slice();
    const db = await openBlobDb();
    if (!db) return null;
    return new Promise((resolve) => {
      try {
        const tx = db.transaction(IDB_STORE, 'readonly');
        const req = tx.objectStore(IDB_STORE).get(blobId);
        req.onsuccess = () => {
          const val = req.result;
          if (!val) { resolve(null); return; }
          const u8 = val instanceof Uint8Array ? val : new Uint8Array(val);
          memBlobs.set(blobId, u8);
          resolve(u8.slice());
        };
        req.onerror = () => resolve(null);
      } catch (_) {
        resolve(null);
      }
    });
  }

  async function deleteBrowserBlob(blobId) {
    if (!blobId) return false;
    memBlobs.delete(blobId);
    const db = await openBlobDb();
    if (!db) return true;
    return new Promise((resolve) => {
      try {
        const tx = db.transaction(IDB_STORE, 'readwrite');
        tx.objectStore(IDB_STORE).delete(blobId);
        tx.oncomplete = () => resolve(true);
        tx.onerror = () => resolve(false);
      } catch (_) {
        resolve(false);
      }
    });
  }

  async function cloneBrowserBlob(srcId, dstId) {
    const bytes = await loadBrowserBlob(srcId);
    if (!bytes) return false;
    return saveBrowserBlob(dstId, bytes);
  }

  async function loadPdfBytes(file) {
    const pd = (file && file.pdfData) || {};
    if (pd.blobUrl) {
      const r = await fetch(pd.blobUrl);
      if (!r.ok) throw new Error('Không tìm thấy dữ liệu tệp PDF gốc trên máy.');
      return new Uint8Array(await r.arrayBuffer());
    }
    if (pd.browserBlobId) {
      const u8 = await loadBrowserBlob(pd.browserBlobId);
      if (!u8) throw new Error('Dữ liệu tệp PDF cục bộ không còn khả dụng. Hãy mở lại tệp từ máy.');
      return u8;
    }
    throw new Error('Thiếu nguồn dữ liệu nhị phân của tệp PDF này.');
  }

  function importFromDevice() {
    if (window.OfficeFileDispatcher && window.OfficeFileDispatcher.openFilePicker) {
      window.OfficeFileDispatcher.openFilePicker();
      return;
    }
    if (hasNative()) { window.NativeOffice.importFileFromDevice(); }
  }

  window.OfficeStorage = {
    hasNative, uid, escHtml, stripTags, formatDate, formatBytes, estimateFileSize,
    fileBadgeIcon, defaultPdfData,
    FILE_TAGS, UI_THEMES, PPT_THEMES, WORD_TEMPLATES, PPT_TEMPLATES,
    defaultWordData, makeEl, makeSlide, loadWorkspace, saveWorkspace,
    summarizeFileMetrics, recordAutoVersion,
    buildWordDocFile, buildWordHtmlFile: buildWordDocFile, buildWordTxtFile, buildPptHtmlFile,
    exportFile, shareFile, pickImage, importFromDevice,
    saveBrowserBlob, loadBrowserBlob, deleteBrowserBlob, cloneBrowserBlob, loadPdfBytes
  };
})();
