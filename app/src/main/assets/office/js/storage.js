/* ============================================================================
   Office PC Storage Engine, Virtual File System, 10 Templates & Exporters
   100% Offline — Native Android bridge + Browser fallback for testing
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

  function estimateFileSize(file) {
    try {
      return new Blob([JSON.stringify(file.type === 'word' ? file.wordData : file.pptData)]).size;
    } catch (_) {
      return JSON.stringify(file).length;
    }
  }

  /* ==================== CURATED POWERPOINT THEMES ==================== */
  const PPT_THEMES = [
    {
      id: 'office-light',
      name: 'Văn phòng Xanh',
      bg: '#FFFFFF',
      bgGrad: 'linear-gradient(135deg, #FFFFFF 0%, #EEF4FC 100%)',
      primary: '#185ABD',
      accent: '#2B7CD3',
      titleColor: '#0F2B5B',
      textColor: '#334155',
      barColor: '#185ABD'
    },
    {
      id: 'fluent-orange',
      name: 'PowerPoint Cam',
      bg: '#FFFFFF',
      bgGrad: 'linear-gradient(135deg, #FFFDFB 0%, #FCEEE8 100%)',
      primary: '#C43E1C',
      accent: '#EA580C',
      titleColor: '#7C2D12',
      textColor: '#374151',
      barColor: '#C43E1C'
    },
    {
      id: 'midnight',
      name: 'Xanh Đêm (Dark)',
      bg: '#0F172A',
      bgGrad: 'linear-gradient(135deg, #0F172A 0%, #1E293B 100%)',
      primary: '#38BDF8',
      accent: '#F59E0B',
      titleColor: '#F8FAFC',
      textColor: '#CBD5E1',
      barColor: '#38BDF8'
    },
    {
      id: 'emerald',
      name: 'Ngọc Lục Bảo',
      bg: '#FFFFFF',
      bgGrad: 'linear-gradient(135deg, #F0FDF4 0%, #FFFFFF 100%)',
      primary: '#0F766E',
      accent: '#10B981',
      titleColor: '#064E3B',
      textColor: '#334155',
      barColor: '#0F766E'
    },
    {
      id: 'royal-purple',
      name: 'Tím Hiện Đại',
      bg: '#FAF5FF',
      bgGrad: 'linear-gradient(135deg, #FAF5FF 0%, #EDE9FE 100%)',
      primary: '#6D28D9',
      accent: '#A855F7',
      titleColor: '#3B0764',
      textColor: '#374151',
      barColor: '#6D28D9'
    },
    {
      id: 'corporate-slate',
      name: 'Doanh Nghiệp Xám',
      bg: '#F8FAFC',
      bgGrad: 'linear-gradient(135deg, #F8FAFC 0%, #E2E8F0 100%)',
      primary: '#1E293B',
      accent: '#0F6CBD',
      titleColor: '#0F172A',
      textColor: '#334155',
      barColor: '#0F6CBD'
    },
    {
      id: 'warm-gold',
      name: 'Vàng Cổ Điển',
      bg: '#FFFBEB',
      bgGrad: 'linear-gradient(135deg, #FFFBEB 0%, #FEF3C7 100%)',
      primary: '#92400E',
      accent: '#D97706',
      titleColor: '#451A03',
      textColor: '#44403C',
      barColor: '#B45309'
    },
    {
      id: 'ocean-dark',
      name: 'Đại Dương Đậm',
      bg: '#0C4A6E',
      bgGrad: 'linear-gradient(135deg, #082F49 0%, #0369A1 100%)',
      primary: '#38BDF8',
      accent: '#FACC15',
      titleColor: '#FFFFFF',
      textColor: '#E0F2FE',
      barColor: '#FACC15'
    }
  ];

  function defaultWordData(html = '<p><br></p>', opts = {}) {
    return {
      html,
      header: opts.header || '',
      footer: opts.footer || '',
      paperSize: opts.paperSize || 'A4',
      orientation: opts.orientation || 'portrait',
      margins: opts.margins || 'normal', // normal | vn | narrow | wide
      columns: opts.columns || 1,
      pageColor: opts.pageColor || '#FFFFFF',
      watermark: opts.watermark || ''
    };
  }

  function makeEl(overrides) {
    return Object.assign({
      id: uid('el'),
      type: 'text', // text | shape | image | table | chart
      x: 80,
      y: 80,
      w: 300,
      h: 80,
      rotation: 0,
      opacity: 1,
      shadow: false,
      fill: 'transparent',
      stroke: 'transparent',
      strokeWidth: 0,
      radius: 0,
      text: '',
      fontFamily: 'Segoe UI',
      fontSize: 22,
      color: '#1F2937',
      bold: false,
      italic: false,
      underline: false,
      align: 'left',
      vAlign: 'top',
      shape: 'rect'
    }, overrides);
  }

  function makeSlide(overrides = {}) {
    return Object.assign({
      id: uid('sl'),
      bg: '#FFFFFF',
      bgGrad: '',
      transition: 'fade',
      duration: 500,
      hidden: false,
      notes: '',
      elements: []
    }, overrides);
  }

  /* ==================== 10 BUILT-IN PC TEMPLATES ==================== */
  const WORD_TEMPLATES = [
    {
      id: 'w-blank',
      type: 'word',
      name: 'Tài liệu trống',
      desc: 'Trang A4 chuẩn Microsoft Word',
      color: '#FFFFFF',
      accent: '#185ABD',
      create: () => defaultWordData('<p>Bắt đầu nhập nội dung tại đây...</p>', {
        margins: 'normal',
        footer: 'Office PC • Tài liệu'
      })
    },
    {
      id: 'w-cong-van',
      type: 'word',
      name: 'Công văn hành chính VN',
      desc: 'Chuẩn Nghị định 30 (Quốc hiệu, tiêu ngữ)',
      color: '#F8FAFC',
      accent: '#185ABD',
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
<p style="text-indent:32px; text-align:justify;"><strong>1. Mục tiêu trọng tâm:</strong> Chuẩn hóa quy trình làm việc số hóa, nâng cao hiệu suất xử lý hồ sơ trên thiết bị di động và máy tính bảng.</p>
<p style="text-indent:32px; text-align:justify;"><strong>2. Kinh phí và lộ trình dự kiến:</strong> Thực hiện theo 03 giai đoạn trong Quý I đến Quý III năm 2027.</p>
<p style="text-indent:32px; text-align:justify;">Kính mong Ban Giám đốc quan tâm xem xét và chỉ đạo thực hiện. Trân trọng./.</p>
<table style="width:100%; border:none; margin-top:24px;">
  <tr>
    <td style="border:none; width:50%; vertical-align:top; font-size:11pt;">
      <p><strong><em>Nơi nhận:</em></strong></p>
      <p>- Như trên;<br>- Lưu: VT, KH.</p>
    </td>
    <td style="border:none; width:50%; text-align:center; vertical-align:top;">
      <p><strong>TRƯỞNG PHÒNG</strong></p>
      <p style="margin-top:46px;"><em>(Ký, ghi rõ họ tên)</em></p>
      <p><strong>Nguyễn Văn An</strong></p>
    </td>
  </tr>
</table>`, { margins: 'vn', footer: 'Văn bản hành chính chuẩn NĐ 30' })
    },
    {
      id: 'w-report',
      type: 'word',
      name: 'Báo cáo chuyên nghiệp',
      desc: 'Trang bìa, mục tiêu, bảng số liệu',
      color: '#EFF6FF',
      accent: '#103F91',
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
<div class="callout-box"><strong>Điểm nổi bật:</strong> Tỷ lệ hoàn thành dự án đúng hạn đạt <strong>94,5%</strong>, tiết kiệm <strong>28%</strong> thời gian xử lý văn bản nhờ tự động hóa.</div>
<h2>2. Bảng tổng hợp kết quả theo quý</h2>
<table>
  <tr><th>Quý</th><th>Chỉ tiêu</th><th>Thực hiện</th><th>Tỷ lệ đạt</th></tr>
  <tr><td>Quý I</td><td>120</td><td>126</td><td>105%</td></tr>
  <tr><td>Quý II</td><td>140</td><td>148</td><td>106%</td></tr>
  <tr><td>Quý III</td><td>150</td><td>142</td><td>95%</td></tr>
  <tr><td>Quý IV</td><td>160</td><td>175</td><td>109%</td></tr>
</table>
<h2>3. Đề xuất kế hoạch tiếp theo</h2>
<ul>
  <li>Mở rộng đào tạo sử dụng bộ công cụ văn phòng trên máy tính bảng.</li>
  <li>Tối ưu hóa quy trình phê duyệt nội bộ và sao lưu định kỳ.</li>
</ul>`, { header: 'Báo cáo tổng kết chiến lược 2027', footer: 'Tài liệu lưu hành nội bộ' })
    },
    {
      id: 'w-contract',
      type: 'word',
      name: 'Hợp đồng dịch vụ',
      desc: 'Mẫu điều khoản hai bên, chữ ký chuẩn',
      color: '#F8FAFC',
      accent: '#1E3A8A',
      create: () => defaultWordData(`
<p style="text-align:center;"><strong>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</strong><br><strong><u>Độc lập - Tự do - Hạnh phúc</u></strong></p>
<h1 style="text-align:center; color:#1E293B;">HỢP ĐỒNG CUNG CẤP DỊCH VỤ</h1>
<p style="text-align:center;"><em>Số: 08/2026/HĐDV</em></p>
<p>Hôm nay, ngày 22 tháng 12 năm 2026, chúng tôi gồm có:</p>
<p><strong>BÊN A (Bên sử dụng dịch vụ):</strong> Công ty TNHH Minh Phát<br>Địa chỉ: Quận Cầu Giấy, TP. Hà Nội<br>Đại diện: Ông Trần Minh Tuấn — Chức vụ: Giám đốc</p>
<p><strong>BÊN B (Bên cung cấp dịch vụ):</strong> Công ty CP Giải pháp Số Việt<br>Địa chỉ: Quận 1, TP. Hồ Chí Minh<br>Đại diện: Bà Lê Thị Hoa — Chức vụ: Giám đốc</p>
<h2>Điều 1. Nội dung công việc</h2>
<p style="text-align:justify;">Bên B thực hiện tư vấn, thiết kế và bàn giao trọn gói bộ tài liệu vận hành nội bộ theo đúng yêu cầu kỹ thuật của Bên A.</p>
<h2>Điều 2. Giá trị hợp đồng và thanh toán</h2>
<p style="text-align:justify;">Tổng giá trị hợp đồng: <strong>50.000.000 VNĐ</strong> (Bằng chữ: Năm mươi triệu đồng chẵn). Thanh toán thành 02 đợt bằng chuyển khoản.</p>
<table style="width:100%; border:none; margin-top:26px;">
  <tr>
    <td style="border:none; width:50%; text-align:center;"><strong>ĐẠI DIỆN BÊN A</strong><br><br><br><br><em>(Ký và đóng dấu)</em></td>
    <td style="border:none; width:50%; text-align:center;"><strong>ĐẠI DIỆN BÊN B</strong><br><br><br><br><em>(Ký và đóng dấu)</em></td>
  </tr>
</table>`, { margins: 'vn', footer: 'Hợp đồng dịch vụ • Mẫu chuẩn' })
    },
    {
      id: 'w-cv',
      type: 'word',
      name: 'Hồ sơ năng lực (CV)',
      desc: 'Thiết kế CV ứng tuyển hiện đại, gọn gàng',
      color: '#F0F9FF',
      accent: '#0F6CBD',
      create: () => defaultWordData(`
<table style="width:100%; border:none; background:#0F6CBD; color:#FFFFFF; margin-top:0;">
  <tr>
    <td style="border:none; padding:20px 22px; color:#FFFFFF;">
      <p style="font-size:22pt; font-weight:700; margin:0; color:#FFFFFF;">NGUYỄN MINH KHÔI</p>
      <p style="font-size:12.5pt; margin:4px 0 0; color:#DBEAFE;">Chuyên viên Quản lý Dự án &bull; Hà Nội, Việt Nam</p>
      <p style="font-size:10.5pt; margin:8px 0 0; color:#EFF6FF;">Email: minhkhoi@example.com &bull; SĐT: 0912 345 678</p>
    </td>
  </tr>
</table>
<h2>MỤC TIÊU NGHỀ NGHIỆP</h2>
<p style="text-align:justify;">Hơn 5 năm kinh nghiệm điều phối dự án phần mềm và tối ưu quy trình vận hành. Mong muốn đóng góp năng lực quản trị tiến độ và làm việc nhóm hiệu quả vào sự phát triển bền vững của công ty.</p>
<h2>KINH NGHIỆM LÀM VIỆC</h2>
<p><strong>Trưởng nhóm Dự án — Công ty Công nghệ ABC</strong> <em>(2023 – Nay)</em></p>
<ul>
  <li>Quản lý đội ngũ 12 nhân sự, hoàn thành 100% dự án đúng tiến độ.</li>
  <li>Giảm 20% chi phí vận hành nhờ chuẩn hóa tài liệu và báo cáo định kỳ.</li>
</ul>
<p><strong>Chuyên viên Phân tích — Tập đoàn XYZ</strong> <em>(2021 – 2023)</em></p>
<ul>
  <li>Xây dựng biểu mẫu báo cáo, thuyết trình trực tiếp cho khách hàng lớn.</li>
</ul>
<h2>HỌC VẤN &amp; KỸ NĂNG</h2>
<table>
  <tr><th>Học vấn</th><th>Kỹ năng nổi bật</th></tr>
  <tr><td>Cử nhân Quản trị Kinh doanh<br>Đại học Kinh tế Quốc dân (2017–2021)</td><td>Lập kế hoạch, Word/PowerPoint nâng cao, Giao tiếp, Tiếng Anh IELTS 7.0</td></tr>
</table>`, { margins: 'narrow' })
    },
    {
      id: 'w-minutes',
      type: 'word',
      name: 'Biên bản cuộc họp',
      desc: 'Ghi nhận nội dung, phân công đầu việc',
      color: '#FFFFFF',
      accent: '#0F766E',
      create: () => defaultWordData(`
<h1 style="text-align:center;">BIÊN BẢN CUỘC HỌP</h1>
<p><strong>Chủ đề:</strong> Họp giao ban đầu tuần &amp; phân công tiến độ<br>
<strong>Thời gian:</strong> 08:30 – 10:00, ngày 22/12/2026<br>
<strong>Địa điểm:</strong> Phòng họp Tầng 4 / Trực tuyến<br>
<strong>Chủ trì:</strong> Anh Nguyễn Hoàng Nam &nbsp;|&nbsp; <strong>Thư ký:</strong> Chị Phạm Thu Trang</p>
<hr>
<h2>1. Nội dung trao đổi chính</h2>
<ol>
  <li>Đánh giá kết quả thực hiện các đầu việc tuần trước.</li>
  <li>Thống nhất kế hoạch phát hành sản phẩm mới trước Tết.</li>
</ol>
<h2>2. Bảng phân công nhiệm vụ</h2>
<table>
  <tr><th>STT</th><th>Nội dung công việc</th><th>Phụ trách</th><th>Hạn hoàn thành</th></tr>
  <tr><td>1</td><td>Hoàn thiện slide thuyết trình</td><td>Thu Trang</td><td>25/12/2026</td></tr>
  <tr><td>2</td><td>Kiểm thử và đóng gói tài liệu</td><td>Hoàng Nam</td><td>28/12/2026</td></tr>
</table>
<h2>3. Kết luận</h2>
<p>Cuộc họp kết thúc vào lúc 10:00 cùng ngày. Các thành viên thống nhất thực hiện đúng tiến độ đã phân công.</p>`, { footer: 'Biên bản họp nội bộ' })
    }
  ];

  const PPT_TEMPLATES = [
    {
      id: 'p-blank',
      type: 'ppt',
      name: 'Trình chiếu trống (16:9)',
      desc: 'Slide tiêu đề sạch, sẵn sàng thiết kế',
      bg: 'linear-gradient(135deg, #FFFFFF 0%, #F1F5F9 100%)',
      accent: '#C43E1C',
      create: () => ({
        aspect: '16:9',
        themeId: 'fluent-orange',
        slides: [
          makeSlide({
            bg: '#FFFFFF',
            bgGrad: 'linear-gradient(135deg, #FFFFFF 0%, #FCEEE8 100%)',
            elements: [
              makeEl({ type: 'shape', shape: 'rect', x: 0, y: 0, w: 18, h: 540, fill: '#C43E1C' }),
              makeEl({ type: 'text', x: 76, y: 180, w: 808, h: 100, text: 'Tiêu đề bài thuyết trình', fontSize: 48, bold: true, color: '#7C2D12', align: 'left' }),
              makeEl({ type: 'text', x: 76, y: 292, w: 680, h: 60, text: 'Nhấn đúp vào khung chữ để nhập phụ đề hoặc tên tác giả', fontSize: 22, color: '#4B5563', align: 'left' })
            ],
            notes: 'Giới thiệu tổng quan về chủ đề và mục tiêu buổi thuyết trình.'
          })
        ]
      })
    },
    {
      id: 'p-pitch',
      type: 'ppt',
      name: 'Pitch Deck Kinh doanh',
      desc: '5 slides: Vấn đề, Giải pháp, Tăng trưởng, Biểu đồ',
      bg: 'linear-gradient(135deg, #0F172A 0%, #1E293B 100%)',
      accent: '#38BDF8',
      create: () => ({
        aspect: '16:9',
        themeId: 'midnight',
        slides: [
          makeSlide({
            bg: '#0F172A',
            bgGrad: 'linear-gradient(135deg, #0F172A 0%, #1E3A5F 100%)',
            transition: 'fade',
            notes: 'Slide mở đầu: Tạo ấn tượng mạnh, nêu rõ tầm nhìn sản phẩm trong 30 giây.',
            elements: [
              makeEl({ type: 'shape', shape: 'roundRect', x: 70, y: 120, w: 180, h: 36, fill: '#0284C7', radius: 18 }),
              makeEl({ type: 'text', x: 70, y: 124, w: 180, h: 30, text: 'PITCH DECK 2027', fontSize: 13, bold: true, color: '#FFFFFF', align: 'center', vAlign: 'middle' }),
              makeEl({ type: 'text', x: 70, y: 182, w: 780, h: 120, text: 'GIẢI PHÁP VĂN PHÒNG\nTHẾ HỆ MỚI', fontSize: 52, bold: true, color: '#FFFFFF', align: 'left' }),
              makeEl({ type: 'text', x: 70, y: 332, w: 660, h: 64, text: 'Tối ưu năng suất làm việc trên máy tính bảng với giao diện PC chuẩn mực.', fontSize: 21, color: '#CBD5E1' }),
              makeEl({ type: 'shape', shape: 'circle', x: 760, y: 150, w: 260, h: 260, fill: '#38BDF8', opacity: 0.14 }),
              makeEl({ type: 'shape', shape: 'circle', x: 820, y: 260, w: 170, h: 170, fill: '#F59E0B', opacity: 0.16 })
            ]
          }),
          makeSlide({
            bg: '#FFFFFF',
            transition: 'slide',
            notes: 'Nhấn mạnh 2 vấn đề cốt lõi người dùng tablet đang gặp phải.',
            elements: [
              makeEl({ type: 'shape', shape: 'rect', x: 0, y: 0, w: 960, h: 10, fill: '#0F6CBD' }),
              makeEl({ type: 'text', x: 60, y: 42, w: 840, h: 58, text: 'Vấn đề & Cơ hội thị trường', fontSize: 34, bold: true, color: '#0F172A' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 60, y: 135, w: 400, h: 320, fill: '#FEF2F2', stroke: '#FECACA', strokeWidth: 2, radius: 14 }),
              makeEl({ type: 'text', x: 86, y: 162, w: 348, h: 42, text: '⚠ Thách thức hiện tại', fontSize: 22, bold: true, color: '#B91C1C' }),
              makeEl({ type: 'text', x: 86, y: 218, w: 348, h: 210, text: '• Giao diện mobile bị cắt giảm nhiều tính năng.\n• Khó chỉnh sửa bảng, bố cục và biểu đồ.\n• Phụ thuộc Internet và tài khoản đám mây.', fontSize: 18, color: '#374151' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 500, y: 135, w: 400, h: 320, fill: '#ECFDF5', stroke: '#A7F3D0', strokeWidth: 2, radius: 14 }),
              makeEl({ type: 'text', x: 526, y: 162, w: 348, h: 42, text: '✓ Giải pháp Office PC', fontSize: 22, bold: true, color: '#047857' }),
              makeEl({ type: 'text', x: 526, y: 218, w: 348, h: 210, text: '• Thanh Ribbon đầy đủ như trên máy tính.\n• Chạy offline 100%, lưu trữ an toàn trên máy.\n• Xuất PDF và tệp Word (.doc) chuyên nghiệp.', fontSize: 18, color: '#374151' })
            ]
          }),
          makeSlide({
            bg: '#FFFFFF',
            transition: 'push',
            notes: 'Giải thích tốc độ tăng trưởng doanh thu dự kiến qua biểu đồ cột.',
            elements: [
              makeEl({ type: 'shape', shape: 'rect', x: 0, y: 0, w: 960, h: 10, fill: '#0F6CBD' }),
              makeEl({ type: 'text', x: 60, y: 40, w: 840, h: 52, text: 'Tăng trưởng doanh thu theo quý', fontSize: 32, bold: true, color: '#0F172A' }),
              makeEl({
                type: 'chart', x: 65, y: 118, w: 540, h: 350,
                chart: {
                  kind: 'bar',
                  title: 'Doanh thu (tỷ VNĐ)',
                  labels: ['Q1/26', 'Q2/26', 'Q3/26', 'Q4/26'],
                  values: [12, 18, 25, 34],
                  colors: ['#185ABD', '#2B7CD3', '#0F766E', '#C43E1C']
                }
              }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 640, y: 140, w: 255, h: 130, fill: '#EBF3FC', radius: 12 }),
              makeEl({ type: 'text', x: 660, y: 158, w: 215, h: 52, text: '+183%', fontSize: 42, bold: true, color: '#185ABD', align: 'center' }),
              makeEl({ type: 'text', x: 660, y: 214, w: 215, h: 38, text: 'Tăng trưởng cả năm', fontSize: 16, color: '#334155', align: 'center' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 640, y: 298, w: 255, h: 130, fill: '#FDF0EC', radius: 12 }),
              makeEl({ type: 'text', x: 660, y: 316, w: 215, h: 52, text: '89 Tỷ', fontSize: 40, bold: true, color: '#C43E1C', align: 'center' }),
              makeEl({ type: 'text', x: 660, y: 372, w: 215, h: 38, text: 'Tổng doanh thu 2026', fontSize: 16, color: '#334155', align: 'center' })
            ]
          }),
          makeSlide({
            bg: '#FFFFFF',
            transition: 'zoom',
            notes: 'Trình bày lộ trình thực hiện theo 4 cột mốc chính.',
            elements: [
              makeEl({ type: 'shape', shape: 'rect', x: 0, y: 0, w: 960, h: 10, fill: '#C43E1C' }),
              makeEl({ type: 'text', x: 60, y: 40, w: 840, h: 52, text: 'Lộ trình triển khai 2027', fontSize: 32, bold: true, color: '#0F172A' }),
              makeEl({
                type: 'table', x: 60, y: 130, w: 840, h: 280,
                table: {
                  rows: [
                    ['Giai đoạn', 'Mục tiêu chính', 'Thời gian', 'Trạng thái'],
                    ['Giai đoạn 1', 'Ra mắt Word & PowerPoint PC', 'Tháng 1', 'Hoàn thành'],
                    ['Giai đoạn 2', 'Mở rộng kho biểu mẫu VN', 'Tháng 3', 'Đang làm'],
                    ['Giai đoạn 3', 'Tối ưu bút cảm ứng & DeX', 'Tháng 6', 'Kế hoạch']
                  ],
                  headerBg: '#185ABD',
                  headerColor: '#FFFFFF'
                }
              })
            ]
          }),
          makeSlide({
            bg: '#0F172A',
            bgGrad: 'linear-gradient(135deg, #0C4A6E 0%, #0F172A 100%)',
            transition: 'fade',
            notes: 'Cảm ơn khán giả và mở phần hỏi đáp Q&A.',
            elements: [
              makeEl({ type: 'text', x: 80, y: 185, w: 800, h: 90, text: 'XIN CẢM ƠN!', fontSize: 54, bold: true, color: '#FFFFFF', align: 'center' }),
              makeEl({ type: 'text', x: 140, y: 285, w: 680, h: 60, text: 'Rất mong nhận được câu hỏi và góp ý từ Quý vị.', fontSize: 22, color: '#BAE6FD', align: 'center' })
            ]
          })
        ]
      })
    },
    {
      id: 'p-edu',
      type: 'ppt',
      name: 'Bài giảng / Học thuật',
      desc: '4 slides bố cục rõ ràng, dễ thuyết trình',
      bg: 'linear-gradient(135deg, #F0FDF4 0%, #DCFCE7 100%)',
      accent: '#0F766E',
      create: () => ({
        aspect: '16:9',
        themeId: 'emerald',
        slides: [
          makeSlide({
            bg: '#FFFFFF',
            bgGrad: 'linear-gradient(135deg, #0F766E 0%, #115E59 100%)',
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
              makeEl({ type: 'text', x: 60, y: 140, w: 840, h: 320, text: '1. Khái niệm nền tảng và bối cảnh.\n\n2. Phân tích cấu trúc và nguyên lý hoạt động.\n\n3. Ví dụ thực tế minh họa.\n\n4. Tổng kết và câu hỏi thảo luận.', fontSize: 23, color: '#334155' })
            ]
          }),
          makeSlide({
            bg: '#F8FAFC',
            elements: [
              makeEl({ type: 'text', x: 60, y: 42, w: 840, h: 54, text: 'Điểm chính cần ghi nhớ', fontSize: 34, bold: true, color: '#064E3B' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 60, y: 140, w: 260, h: 280, fill: '#ECFDF5', stroke: '#6EE7B7', strokeWidth: 2, radius: 12 }),
              makeEl({ type: 'text', x: 80, y: 165, w: 220, h: 42, text: 'Ý tưởng 1', fontSize: 22, bold: true, color: '#047857', align: 'center' }),
              makeEl({ type: 'text', x: 80, y: 220, w: 220, h: 160, text: 'Tóm tắt khái niệm cốt lõi ngắn gọn, dễ nhớ.', fontSize: 17, color: '#374151', align: 'center' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 350, y: 140, w: 260, h: 280, fill: '#EFF6FF', stroke: '#93C5FD', strokeWidth: 2, radius: 12 }),
              makeEl({ type: 'text', x: 370, y: 165, w: 220, h: 42, text: 'Ý tưởng 2', fontSize: 22, bold: true, color: '#1D4ED8', align: 'center' }),
              makeEl({ type: 'text', x: 370, y: 220, w: 220, h: 160, text: 'Liên hệ thực tiễn để người nghe dễ áp dụng.', fontSize: 17, color: '#374151', align: 'center' }),
              makeEl({ type: 'shape', shape: 'roundRect', x: 640, y: 140, w: 260, h: 280, fill: '#FFFBEB', stroke: '#FCD34D', strokeWidth: 2, radius: 12 }),
              makeEl({ type: 'text', x: 660, y: 165, w: 220, h: 42, text: 'Ý tưởng 3', fontSize: 22, bold: true, color: '#B45309', align: 'center' }),
              makeEl({ type: 'text', x: 660, y: 220, w: 220, h: 160, text: 'Đưa ra kết luận hoặc bài học kinh nghiệm.', fontSize: 17, color: '#374151', align: 'center' })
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
      id: 'p-quarterly',
      type: 'ppt',
      name: 'Báo cáo Quý có Biểu đồ',
      desc: '4 slides gồm biểu đồ tròn & cột + bảng KPI',
      bg: 'linear-gradient(135deg, #EFF6FF 0%, #DBEAFE 100%)',
      accent: '#185ABD',
      create: () => ({
        aspect: '16:9',
        themeId: 'office-light',
        slides: [
          makeSlide({
            bg: '#FFFFFF',
            bgGrad: 'linear-gradient(135deg, #103F91 0%, #185ABD 100%)',
            elements: [
              makeEl({ type: 'text', x: 70, y: 160, w: 820, h: 110, text: 'BÁO CÁO KẾT QUẢ\nKINH DOANH QUÝ IV', fontSize: 46, bold: true, color: '#FFFFFF' }),
              makeEl({ type: 'text', x: 70, y: 310, w: 640, h: 50, text: 'Phân tích số liệu, thị phần và kế hoạch Quý tiếp theo', fontSize: 21, color: '#DBEAFE' })
            ]
          }),
          makeSlide({
            bg: '#FFFFFF',
            elements: [
              makeEl({ type: 'text', x: 60, y: 38, w: 840, h: 52, text: 'Cơ cấu thị phần theo khu vực', fontSize: 32, bold: true, color: '#103F91' }),
              makeEl({
                type: 'chart', x: 70, y: 112, w: 460, h: 360,
                chart: {
                  kind: 'pie',
                  title: 'Tỷ trọng (%)',
                  labels: ['Miền Bắc', 'Miền Nam', 'Miền Trung', 'Quốc tế'],
                  values: [38, 42, 12, 8],
                  colors: ['#185ABD', '#C43E1C', '#0F766E', '#F59E0B']
                }
              }),
              makeEl({
                type: 'text', x: 560, y: 160, w: 340, h: 260,
                text: '• Miền Nam dẫn đầu với 42% tổng doanh thu.\n\n• Miền Bắc tăng trưởng ổn định ở mức 38%.\n\n• Khu vực miền Trung và xuất khẩu đang mở rộng nhanh.',
                fontSize: 19, color: '#334155'
              })
            ]
          }),
          makeSlide({
            bg: '#FFFFFF',
            elements: [
              makeEl({ type: 'text', x: 60, y: 38, w: 840, h: 52, text: 'Hiệu suất các phòng ban', fontSize: 32, bold: true, color: '#103F91' }),
              makeEl({
                type: 'chart', x: 80, y: 120, w: 800, h: 350,
                chart: {
                  kind: 'line',
                  title: 'Chỉ số hoàn thành KPI (%)',
                  labels: ['T7', 'T8', 'T9', 'T10', 'T11', 'T12'],
                  values: [86, 91, 89, 95, 102, 108],
                  colors: ['#185ABD']
                }
              })
            ]
          })
        ]
      })
    }
  ];

  /* ==================== DEFAULT STARTER WORKSPACE ==================== */
  function createStarterWorkspace() {
    const f1 = { id: 'fld_admin', name: 'Công việc & Hành chính', parentId: null, createdAt: Date.now() - 86400000 * 5, isTrashed: false };
    const f2 = { id: 'fld_proj', name: 'Dự án & Báo cáo', parentId: null, createdAt: Date.now() - 86400000 * 4, isTrashed: false };
    const f3 = { id: 'fld_pres', name: 'Bài thuyết trình', parentId: null, createdAt: Date.now() - 86400000 * 3, isTrashed: false };

    const now = Date.now();
    const files = [
      {
        id: 'doc_cv1',
        title: 'Công văn đề xuất kế hoạch 2027',
        type: 'word',
        folderId: f1.id,
        starred: true,
        isTrashed: false,
        createdAt: now - 3600000 * 12,
        updatedAt: now - 3600000 * 2,
        wordData: WORD_TEMPLATES[1].create()
      },
      {
        id: 'doc_rp1',
        title: 'Báo cáo tổng kết dự án số hóa',
        type: 'word',
        folderId: f2.id,
        starred: false,
        isTrashed: false,
        createdAt: now - 3600000 * 40,
        updatedAt: now - 3600000 * 8,
        wordData: WORD_TEMPLATES[2].create()
      },
      {
        id: 'ppt_p1',
        title: 'Thuyết trình chiến lược sản phẩm',
        type: 'ppt',
        folderId: f3.id,
        starred: true,
        isTrashed: false,
        createdAt: now - 3600000 * 30,
        updatedAt: now - 3600000 * 1,
        pptData: PPT_TEMPLATES[1].create()
      },
      {
        id: 'ppt_q4',
        title: 'Báo cáo kết quả kinh doanh Quý IV',
        type: 'ppt',
        folderId: f2.id,
        starred: false,
        isTrashed: false,
        createdAt: now - 3600000 * 60,
        updatedAt: now - 3600000 * 15,
        pptData: PPT_TEMPLATES[3].create()
      }
    ];

    return {
      version: 2,
      folders: [f1, f2, f3],
      files,
      openTabs: [],
      activeTab: 'hub'
    };
  }

  function loadWorkspace() {
    let raw = '';
    try {
      if (hasNative()) raw = window.NativeOffice.loadWorkspaceJson() || '';
      else raw = localStorage.getItem(LS_KEY) || '';
    } catch (_) {
      raw = '';
    }
    if (raw) {
      try {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.files) && Array.isArray(parsed.folders)) {
          parsed.openTabs = Array.isArray(parsed.openTabs) ? parsed.openTabs : [];
          parsed.activeTab = parsed.activeTab || 'hub';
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
      if (hasNative()) {
        return !!window.NativeOffice.saveWorkspaceJson(json);
      }
      localStorage.setItem(LS_KEY, json);
      return true;
    } catch (e) {
      console.error('Save workspace failed', e);
      return false;
    }
  }

  /* ==================== EXPORT GENERATORS ==================== */
  function buildWordDocFile(file) {
    const wd = file.wordData || defaultWordData();
    const isLand = wd.orientation === 'landscape';
    const marginMap = { normal: '2.54cm', vn: '2cm 2cm 2cm 3cm', narrow: '1.27cm', wide: '3.8cm' };
    const pad = marginMap[wd.margins] || '2.54cm';
    return `<html xmlns:o="urn:schemas-microsoft-com:office:office"
      xmlns:w="urn:schemas-microsoft-com:office:word"
      xmlns="http://www.w3.org/TR/REC-html40">
<head>
<meta charset="utf-8">
<title>${escHtml(file.title)}</title>
<!--[if gte mso 9]><xml><w:WordDocument><w:View>Print</w:View><w:Zoom>100</w:Zoom></w:WordDocument></xml><![endif]-->
<style>
  @page { size: ${wd.paperSize === 'Letter' ? 'letter' : wd.paperSize === 'Legal' ? 'legal' : 'A4'} ${isLand ? 'landscape' : 'portrait'}; margin: ${pad}; }
  body { font-family: "Times New Roman", serif; font-size: 13pt; line-height: 1.45; color: #111827; background: ${wd.pageColor || '#FFFFFF'}; }
  h1 { font-size: 19pt; color: #103F91; }
  h2 { font-size: 15pt; color: #185ABD; }
  table { border-collapse: collapse; width: 100%; }
  td, th { border: 1px solid #94A3B8; padding: 6px 8px; vertical-align: top; }
  th { background: #E8F0FE; font-weight: bold; }
  .page-break { page-break-after: always; }
</style>
</head>
<body>
${wd.header ? `<div style="font-size:10pt;color:#666;border-bottom:1px solid #ddd;margin-bottom:12px;padding-bottom:4px;">${escHtml(wd.header)}</div>` : ''}
${wd.html || ''}
${wd.footer ? `<div style="font-size:10pt;color:#666;border-top:1px solid #ddd;margin-top:16px;padding-top:4px;">${escHtml(wd.footer)}</div>` : ''}
</body>
</html>`;
  }

  function buildWordHtmlFile(file) {
    return buildWordDocFile(file);
  }

  function buildWordTxtFile(file) {
    const wd = file.wordData || defaultWordData();
    const tmp = document.createElement('div');
    tmp.innerHTML = wd.html || '';
    return tmp.innerText || tmp.textContent || '';
  }

  function buildPptHtmlFile(file, renderSlideInnerFn) {
    const pd = file.pptData || { aspect: '16:9', slides: [] };
    const W = 960;
    const H = pd.aspect === '4:3' ? 720 : 540;
    const slidesHtml = pd.slides.map((sl, i) => `
      <div class="slide" data-idx="${i}" style="display:${i === 0 ? 'block' : 'none'}; width:${W}px; height:${H}px; background:${sl.bgGrad || sl.bg || '#FFFFFF'}; position:relative; overflow:hidden; box-shadow:0 12px 40px rgba(0,0,0,.45);">
        ${renderSlideInnerFn(sl)}
      </div>`).join('');
    return `<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8"><title>${escHtml(file.title)}</title>
<style>
  body { margin:0; background:#0F172A; display:flex; flex-direction:column; align-items:center; justify-content:center; min-height:100vh; font-family:"Segoe UI",Arial,sans-serif; color:#FFF; }
  .controls { margin-top:16px; display:flex; gap:12px; align-items:center; }
  button { padding:8px 16px; border:none; border-radius:6px; background:#C43E1C; color:#FFF; font-weight:600; cursor:pointer; }
  .ppt-el { position:absolute; box-sizing:border-box; }
  .ppt-el-content { width:100%; height:100%; overflow:hidden; }
  .ppt-el-text { width:100%; height:100%; padding:8px 10px; white-space:pre-wrap; line-height:1.32; }
  table { width:100%; height:100%; border-collapse:collapse; }
  td, th { border:1px solid rgba(100,116,139,.5); padding:5px 7px; }
</style></head><body>
${slidesHtml}
<div class="controls"><button onclick="go(-1)">◀ Trước</button><span id="lbl">1 / ${pd.slides.length}</span><button onclick="go(1)">Tiếp ▶</button></div>
<script>
let idx = 0, total = ${pd.slides.length};
function go(d){ const els=document.querySelectorAll('.slide'); els[idx].style.display='none'; idx=(idx+d+total)%total; els[idx].style.display='block'; document.getElementById('lbl').textContent=(idx+1)+' / '+total; }
document.addEventListener('keydown',e=>{ if(e.key==='ArrowRight'||e.key===' ') go(1); if(e.key==='ArrowLeft') go(-1); });
</script></body></html>`;
  }

  function exportFile(fileName, mimeType, content) {
    if (hasNative()) {
      window.NativeOffice.exportFileToDevice(fileName, mimeType, content, false);
      return;
    }
    const blob = new Blob([content], { type: mimeType + ';charset=utf-8' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 200);
  }

  function shareFile(fileName, mimeType, content) {
    if (hasNative()) {
      window.NativeOffice.shareFile(fileName, mimeType, content);
      return;
    }
    window.OfficeApp && window.OfficeApp.toast('Chức năng chia sẻ hệ thống hoạt động trên ứng dụng Android APK.');
  }

  const imageCallbacks = {};
  window.__onNativeImagePicked = function (cbId, dataUri) {
    const fn = imageCallbacks[cbId];
    if (fn) {
      delete imageCallbacks[cbId];
      fn(dataUri);
    }
  };

  function pickImage(callback) {
    if (hasNative()) {
      const cbId = uid('imgcb');
      imageCallbacks[cbId] = callback;
      window.NativeOffice.pickImageFromDevice(cbId);
      return;
    }
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = 'image/*';
    input.onchange = () => {
      const f = input.files && input.files[0];
      if (!f) return;
      const reader = new FileReader();
      reader.onload = () => callback(String(reader.result || ''));
      reader.readAsDataURL(f);
    };
    input.click();
  }

  function importFromDevice(onImported) {
    window.__onNativeFileImported = onImported;
    if (hasNative()) {
      window.NativeOffice.importFileFromDevice();
      return;
    }
    const input = document.createElement('input');
    input.type = 'file';
    input.onchange = () => {
      const f = input.files && input.files[0];
      if (!f) return;
      const reader = new FileReader();
      reader.onload = () => onImported(f.name, String(reader.result || ''));
      reader.readAsText(f);
    };
    input.click();
  }

  window.OfficeStorage = {
    hasNative,
    uid,
    escHtml,
    stripTags,
    formatDate,
    formatBytes,
    estimateFileSize,
    PPT_THEMES,
    WORD_TEMPLATES,
    PPT_TEMPLATES,
    defaultWordData,
    makeEl,
    makeSlide,
    loadWorkspace,
    saveWorkspace,
    buildWordDocFile,
    buildWordHtmlFile,
    buildWordTxtFile,
    buildPptHtmlFile,
    exportFile,
    shareFile,
    pickImage,
    importFromDevice
  };
})();
