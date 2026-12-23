/* ============================================================================
   Gehihi Office PC v5.0 — Dedicated Google Gemini API Service (Google AI Studio Free Tier)
   - Zero hardcoded API Key (Stored locally in isolated private storage)
   - Native Android HttpURLConnection transport (0 CORS issues) + fetch fallback
   - /models discovery prioritizing fast Free-Tier models (Flash / Helium / Hydrogen)
   - Cancelable requests (AbortController + Native cancelHttpRequest)
   - Friendly Free Tier Rate Limit (429) handling with Retry support
   ============================================================================ */
(function () {
  const LS_AI_KEY = 'office_pc_gemini_config_v4';
  const DEFAULT_BASE_URL = 'https://generativelanguage.googleapis.com/v1beta';
  const DEFAULT_MODEL = 'gemini-2.5-flash';

  const pendingNative = new Map();
  const activeCancels = new Map();

  function hasNativeHttp() {
    return !!(window.NativeOffice && typeof window.NativeOffice.httpRequestAsync === 'function');
  }

  function hasNativeAiStore() {
    return !!(window.NativeOffice && typeof window.NativeOffice.loadAiConfigJson === 'function');
  }

  window.__onNativeHttpResponse = function (reqId, status, body, error, retryAfter) {
    const entry = pendingNative.get(reqId);
    if (!entry) return;
    pendingNative.delete(reqId);
    activeCancels.delete(reqId);
    entry.resolve({
      status: Number(status) || 0,
      body: String(body || ''),
      error: String(error || ''),
      retryAfter: String(retryAfter || '')
    });
  };

  function normalizeBaseUrl(url) {
    let clean = String(url || '').trim();
    if (!clean) return DEFAULT_BASE_URL;
    clean = clean.replace(/\/+$/, '');
    clean = clean.replace(/\/models$/i, '');
    return clean;
  }

  function normalizeModelName(model) {
    const clean = String(model || '').trim().replace(/^models\//i, '');
    return clean || DEFAULT_MODEL;
  }

  function getConfig() {
    let raw = '';
    try {
      raw = hasNativeAiStore()
        ? (window.NativeOffice.loadAiConfigJson() || '')
        : (localStorage.getItem(LS_AI_KEY) || '');
    } catch (_) {
      raw = '';
    }
    let parsed = {};
    if (raw) {
      try { parsed = JSON.parse(raw) || {}; } catch (_) { parsed = {}; }
    }
    return {
      baseUrl: normalizeBaseUrl(parsed.baseUrl || DEFAULT_BASE_URL),
      apiKey: String(parsed.apiKey || '').trim(),
      model: normalizeModelName(parsed.model || DEFAULT_MODEL),
      cachedModels: Array.isArray(parsed.cachedModels) ? parsed.cachedModels : []
    };
  }

  function saveConfig(partial) {
    const cur = getConfig();
    const next = {
      baseUrl: normalizeBaseUrl(partial.baseUrl != null ? partial.baseUrl : cur.baseUrl),
      apiKey: partial.apiKey != null ? String(partial.apiKey).trim() : cur.apiKey,
      model: normalizeModelName(partial.model != null ? partial.model : cur.model),
      cachedModels: Array.isArray(partial.cachedModels) ? partial.cachedModels : cur.cachedModels
    };
    const json = JSON.stringify(next);
    try {
      if (hasNativeAiStore()) window.NativeOffice.saveAiConfigJson(json);
      else localStorage.setItem(LS_AI_KEY, json);
    } catch (_) {}
    return next;
  }

  function isConfigured() {
    return !!getConfig().apiKey;
  }

  function makeAiError(code, userMessage, details = {}) {
    const err = new Error(userMessage);
    err.isAiError = true;
    err.code = code;
    err.userMessage = userMessage;
    err.status = details.status || 0;
    err.retryAfterSec = details.retryAfterSec || 0;
    err.rawDetail = details.rawDetail || '';
    return err;
  }

  function parseRetryDelaySec(bodyObj, retryAfterHeader) {
    if (retryAfterHeader && /^\d+$/.test(retryAfterHeader.trim())) {
      return Math.min(120, Math.max(2, Number(retryAfterHeader.trim())));
    }
    try {
      const details = bodyObj && bodyObj.error && bodyObj.error.details;
      if (Array.isArray(details)) {
        for (const d of details) {
          if (d && typeof d.retryDelay === 'string') {
            const m = d.retryDelay.match(/(\d+)/);
            if (m) return Math.min(120, Math.max(2, Number(m[1])));
          }
        }
      }
    } catch (_) {}
    return 8;
  }

  function classifyHttpError(status, bodyText, netError, retryAfter, modelName) {
    if (netError === 'ABORTED') {
      return makeAiError('ABORTED', 'Đã hủy yêu cầu AI.');
    }
    if (status === 0 || netError) {
      if (netError === 'NETWORK_TIMEOUT') {
        return makeAiError('NETWORK_ERROR', 'Kết nối tới Gemini quá thời gian chờ (Timeout). Vui lòng thử lại.', { rawDetail: netError });
      }
      return makeAiError('NETWORK_ERROR', 'Không có kết nối Internet hoặc không thể kết nối tới máy chủ Gemini. Vui lòng kiểm tra Wi-Fi/4G trên máy tính bảng.', { rawDetail: netError });
    }

    let parsed = null;
    try { parsed = JSON.parse(bodyText); } catch (_) {}
    const apiMsg = (parsed && parsed.error && parsed.error.message) ? String(parsed.error.message) : '';
    const apiStatus = (parsed && parsed.error && parsed.error.status) ? String(parsed.error.status) : '';

    if (status === 429 || apiStatus === 'RESOURCE_EXHAUSTED') {
      const waitSec = parseRetryDelaySec(parsed, retryAfter);
      return makeAiError(
        'RATE_LIMIT_429',
        'Đã chạm giới hạn tạm thời của gói miễn phí, vui lòng chờ vài giây rồi thử lại.',
        { status: 429, retryAfterSec: waitSec, rawDetail: apiMsg }
      );
    }

    if (status === 401 || status === 403 || (status === 400 && /API_KEY|key not valid|API key/i.test(apiMsg + ' ' + bodyText))) {
      return makeAiError(
        'INVALID_KEY',
        'API Key không hợp lệ hoặc không có quyền truy cập. Vui lòng kiểm tra lại key từ Google AI Studio.',
        { status, rawDetail: apiMsg }
      );
    }

    if (status === 404 || apiStatus === 'NOT_FOUND') {
      return makeAiError(
        'MODEL_NOT_FOUND',
        `Không tìm thấy model "${modelName || ''}" hoặc sai Base URL (Lỗi 404). Hãy bấm "Tải danh sách model khả dụng" để chọn đúng tên model.`,
        { status: 404, rawDetail: apiMsg }
      );
    }

    if (status === 400) {
      return makeAiError(
        'BAD_REQUEST',
        `Yêu cầu không hợp lệ (Lỗi 400): ${apiMsg || 'Vui lòng kiểm tra tên model hoặc nội dung gửi đi.'}`,
        { status: 400, rawDetail: apiMsg }
      );
    }

    if (status >= 500) {
      return makeAiError(
        'SERVER_ERROR',
        `Máy chủ Gemini đang bận tạm thời (Lỗi ${status}). Vui lòng chờ vài giây rồi thử lại.`,
        { status, rawDetail: apiMsg }
      );
    }

    return makeAiError('UNKNOWN_ERROR', apiMsg || `Lỗi gọi Gemini API (Mã HTTP ${status}).`, { status, rawDetail: apiMsg });
  }

  async function sendHttpRequest({ url, method = 'GET', headers = {}, body = '', modelForError = '', onCancelReady }) {
    const reqId = 'ai_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 7);

    if (hasNativeHttp()) {
      const cancelFn = () => {
        try { window.NativeOffice.cancelHttpRequest(reqId); } catch (_) {}
      };
      activeCancels.set(reqId, cancelFn);
      if (typeof onCancelReady === 'function') onCancelReady(reqId, cancelFn);

      const rawResp = await new Promise((resolve) => {
        pendingNative.set(reqId, { resolve });
        window.NativeOffice.httpRequestAsync(reqId, url, method, JSON.stringify(headers), body || '');
      });

      if (rawResp.error || rawResp.status < 200 || rawResp.status >= 300) {
        throw classifyHttpError(rawResp.status, rawResp.body, rawResp.error, rawResp.retryAfter, modelForError);
      }
      return rawResp.body;
    }

    // Browser / Playwright fallback using standard fetch + AbortController
    const controller = new AbortController();
    const cancelFn = () => controller.abort();
    activeCancels.set(reqId, cancelFn);
    if (typeof onCancelReady === 'function') onCancelReady(reqId, cancelFn);

    try {
      if (typeof navigator !== 'undefined' && navigator.onLine === false) {
        throw classifyHttpError(0, '', 'NETWORK_OFFLINE', '', modelForError);
      }
      const res = await fetch(url, {
        method,
        headers,
        body: method === 'GET' ? undefined : body,
        signal: controller.signal
      });
      const text = await res.text();
      const retryAfter = res.headers ? (res.headers.get('Retry-After') || '') : '';
      if (!res.ok) {
        throw classifyHttpError(res.status, text, '', retryAfter, modelForError);
      }
      return text;
    } catch (e) {
      if (e && e.isAiError) throw e;
      if (e && (e.name === 'AbortError' || /aborted/i.test(String(e.message)))) {
        throw classifyHttpError(0, '', 'ABORTED', '', modelForError);
      }
      throw classifyHttpError(0, '', (e && e.message) || 'NETWORK_ERROR', '', modelForError);
    } finally {
      activeCancels.delete(reqId);
    }
  }

  function cancelRequest(reqId) {
    if (!reqId) {
      activeCancels.forEach((fn) => { try { fn(); } catch (_) {} });
      activeCancels.clear();
      return;
    }
    const fn = activeCancels.get(reqId);
    if (fn) {
      activeCancels.delete(reqId);
      try { fn(); } catch (_) {}
    }
  }

  function scoreModelForFreeTier(id) {
    const low = id.toLowerCase();
    if (/flash-lite|helium|hydrogen/.test(low)) return 0;
    if (/2\.5-flash|2\.0-flash/.test(low)) return 1;
    if (/flash/.test(low)) return 2;
    if (/pro/.test(low)) return 3;
    return 4;
  }

  async function fetchAvailableModels({ baseUrl, apiKey, onCancelReady } = {}) {
    const cfg = getConfig();
    const bUrl = normalizeBaseUrl(baseUrl != null ? baseUrl : cfg.baseUrl);
    const key = String(apiKey != null ? apiKey : cfg.apiKey).trim();
    if (!key) {
      throw makeAiError('MISSING_KEY', 'Vui lòng nhập Gemini API Key trước khi tải danh sách model.');
    }

    const url = `${bUrl}/models?pageSize=100&key=${encodeURIComponent(key)}`;
    const raw = await sendHttpRequest({ url, method: 'GET', onCancelReady });
    let data = {};
    try { data = JSON.parse(raw) || {}; } catch (_) {
      throw makeAiError('PARSE_ERROR', 'Phản hồi danh sách model không đúng định dạng JSON. Hãy kiểm tra lại Base URL.');
    }

    const list = (data.models || [])
      .filter((m) => Array.isArray(m.supportedGenerationMethods) && m.supportedGenerationMethods.includes('generateContent'))
      .map((m) => {
        const id = String(m.name || '').replace(/^models\//, '');
        const tierScore = scoreModelForFreeTier(id);
        return {
          id,
          displayName: m.displayName || id,
          freeFriendly: tierScore <= 2,
          tierScore
        };
      })
      .filter((m) => m.id && !/embedding|imagen|veo|aqa|tts|audio/i.test(m.id))
      .sort((a, b) => (a.tierScore - b.tierScore) || a.id.localeCompare(b.id));

    if (!list.length) {
      throw makeAiError('MODEL_NOT_FOUND', 'Key hợp lệ nhưng không tìm thấy model nào hỗ trợ generateContent.');
    }
    return list;
  }

  async function generateContent({
    prompt,
    systemInstruction = '',
    responseMimeType = 'text/plain',
    temperature = 0.4,
    maxOutputTokens = 2048,
    overrideConfig = null,
    onCancelReady
  }) {
    const cfg = overrideConfig ? {
      baseUrl: normalizeBaseUrl(overrideConfig.baseUrl),
      apiKey: String(overrideConfig.apiKey || '').trim(),
      model: normalizeModelName(overrideConfig.model)
    } : getConfig();

    if (!cfg.apiKey) {
      throw makeAiError('MISSING_KEY', 'Bạn chưa cấu hình Gemini API Key. Hãy mở Cài đặt Gemini API để nhập key miễn phí từ Google AI Studio.');
    }

    const url = `${cfg.baseUrl}/models/${encodeURIComponent(cfg.model)}:generateContent?key=${encodeURIComponent(cfg.apiKey)}`;
    const payload = {
      contents: [{ role: 'user', parts: [{ text: String(prompt || '') }] }],
      generationConfig: {
        temperature,
        maxOutputTokens
      }
    };
    if (responseMimeType && responseMimeType !== 'text/plain') {
      payload.generationConfig.responseMimeType = responseMimeType;
    }
    if (systemInstruction) {
      payload.systemInstruction = { parts: [{ text: systemInstruction }] };
    }

    const t0 = Date.now();
    const raw = await sendHttpRequest({
      url,
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
      modelForError: cfg.model,
      onCancelReady
    });
    const latencyMs = Date.now() - t0;

    let parsed = {};
    try { parsed = JSON.parse(raw) || {}; } catch (_) {
      throw makeAiError('PARSE_ERROR', 'Không thể đọc phản hồi JSON từ Gemini API.');
    }

    const candidates = parsed.candidates || [];
    if (!candidates.length) {
      const blockReason = parsed.promptFeedback && parsed.promptFeedback.blockReason;
      throw makeAiError('EMPTY_RESPONSE', blockReason ? `Nội dung bị bộ lọc từ chối (${blockReason}).` : 'Gemini không trả về kết quả nào.');
    }

    const parts = (candidates[0].content && candidates[0].content.parts) || [];
    const text = parts.map((p) => p.text || '').join('').trim();
    if (!text) {
      throw makeAiError('EMPTY_RESPONSE', 'Gemini trả về phản hồi rỗng. Hãy thử lại với nội dung rõ hơn.');
    }

    return { text, latencyMs, model: cfg.model };
  }

  async function testConnection({ baseUrl, apiKey, model, onCancelReady } = {}) {
    const res = await generateContent({
      prompt: 'Trả lời ngắn gọn đúng cụm từ: Kết nối Gemini thành công!',
      temperature: 0.1,
      maxOutputTokens: 32,
      overrideConfig: { baseUrl, apiKey, model },
      onCancelReady
    });
    return { ok: true, model: res.model, reply: res.text, latencyMs: res.latencyMs };
  }

  async function runDocAiTask({ task, text, onCancelReady }) {
    const clean = String(text || '').trim();
    if (!clean) throw makeAiError('BAD_REQUEST', 'Hãy bôi đen một đoạn văn bản trước khi gọi AI.');

    const prompts = {
      summarize: {
        sys: 'Bạn là biên tập viên văn phòng chuyên nghiệp. Chỉ trả về kết quả tóm tắt trực tiếp, không thêm lời chào mở đầu.',
        user: `Hãy tóm tắt ngắn gọn, súc tích và rõ ý nhất đoạn văn bản sau (giữ nguyên ngôn ngữ của văn bản gốc):\n\n${clean}`
      },
      rewrite: {
        sys: 'Bạn là chuyên gia biên tập văn bản cấp cao. Chỉ trả về đoạn văn đã viết lại, không giải thích dài dòng.',
        user: `Hãy viết lại đoạn văn sau cho mạch lạc, trôi chảy và chuyên nghiệp hơn nhưng giữ nguyên ý nghĩa cốt lõi:\n\n${clean}`
      },
      grammar: {
        sys: 'Bạn là trình hiệu đính chính tả và ngữ pháp chính xác. Chỉ trả về văn bản đã sửa sạch lỗi.',
        user: `Hãy kiểm tra và sửa toàn bộ lỗi chính tả, dấu câu, ngữ pháp trong đoạn văn sau (giữ nguyên giọng văn gốc):\n\n${clean}`
      },
      translate: {
        sys: 'Bạn là biên dịch viên song ngữ Anh - Việt chuyên nghiệp. Chỉ trả về bản dịch chuẩn xác nhất.',
        user: `Nếu đoạn văn dưới đây là Tiếng Việt, hãy dịch sang Tiếng Anh tự nhiên, trang trọng. Nếu là Tiếng Anh (hoặc ngôn ngữ khác), hãy dịch sang Tiếng Việt mạch lạc:\n\n${clean}`
      },
      latex: {
        sys: 'Bạn là chuyên gia soạn thảo toán học LaTeX. CHỈ trả về duy nhất chuỗi mã công thức LaTeX thuần túy (KHÔNG bọc trong ```latex, KHÔNG bọc trong $$ hay $, KHÔNG giải thích thêm). Hỗ trợ các lệnh \\frac, \\sqrt, \\sum, \\int, \\lim, \\begin{pmatrix}...\\end{pmatrix}, ký hiệu Hy Lạp.',
        user: `Chuyển mô tả hoặc biểu thức sau thành mã công thức LaTeX chuẩn:\n\n${clean}`
      }
    };

    const spec = prompts[task] || prompts.rewrite;
    const res = await generateContent({
      systemInstruction: spec.sys,
      prompt: spec.user,
      temperature: task === 'latex' || task === 'grammar' ? 0.15 : 0.45,
      maxOutputTokens: 2048,
      onCancelReady
    });

    let out = res.text;
    if (task === 'latex') {
      out = out
        .replace(/^```(?:latex|tex)?\s*/i, '')
        .replace(/\s*```$/i, '')
        .replace(/^\$\$\s*/, '')
        .replace(/\s*\$\$$/, '')
        .replace(/^\$\s*/, '')
        .replace(/\s*\$$/, '')
        .trim();
    }
    return { text: out, latencyMs: res.latencyMs, model: res.model };
  }

  function extractJsonPayload(raw) {
    let cleaned = String(raw || '').trim();
    cleaned = cleaned.replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/i, '').trim();
    try { return JSON.parse(cleaned); } catch (_) {}
    const first = cleaned.indexOf('{');
    const last = cleaned.lastIndexOf('}');
    if (first >= 0 && last > first) {
      return JSON.parse(cleaned.slice(first, last + 1));
    }
    throw makeAiError('PARSE_ERROR', 'AI trả về cấu trúc dàn ý chưa đúng JSON. Vui lòng bấm Thử lại.');
  }

  async function generateSlidesOutline({ topic, sourceDocTitle, sourceDocText, slideCount = 6, onCancelReady }) {
    const count = Math.max(3, Math.min(12, Number(slideCount) || 6));
    const hasDoc = !!(sourceDocText && sourceDocText.trim());
    const inputContext = hasDoc
      ? `Tài liệu nguồn "${sourceDocTitle || 'Docs'}":\n${sourceDocText.trim().slice(0, 12000)}\n${topic ? `\nYêu cầu nhấn mạnh thêm: ${topic}` : ''}`
      : `Chủ đề thuyết trình: ${String(topic || '').trim()}`;

    const sys = `Bạn là chuyên gia thiết kế bài thuyết trình PowerPoint cấp độ doanh nghiệp.
Hãy trả về DUY NHẤT một đối tượng JSON hợp lệ theo đúng cấu trúc sau (không thêm markdown ngoài JSON):
{
  "deckTitle": "Tên bài thuyết trình ấn tượng",
  "slides": [
    {
      "layout": "title",
      "title": "Tiêu đề chính ngắn gọn",
      "subtitle": "Phụ đề tóm tắt thông điệp",
      "bullets": [],
      "rightColumn": [],
      "speakerNotes": "Ghi chú chi tiết 2-3 câu cho diễn giả nói ở slide này."
    },
    {
      "layout": "bullets",
      "title": "Tiêu đề slide nội dung",
      "bullets": ["Ý ngắn gọn 1 (dưới 14 từ)", "Ý ngắn gọn 2", "Ý ngắn gọn 3", "Ý ngắn gọn 4"],
      "rightColumn": [],
      "speakerNotes": "Lời dẫn thuyết trình tự nhiên cho diễn giả."
    }
  ]
}
Quy tắc:
- Tạo đúng ${count} slides. Slide đầu tiên dùng "layout": "title". Các slide giữa kết hợp "bullets" và ít nhất 1 slide "twoCol" (có cả "bullets" cho cột trái và "rightColumn" cho cột phải).
- Mỗi gạch đầu dòng cô đọng, súc tích chuẩn slide chuyên nghiệp, không viết đoạn văn dài trên slide.
- Mọi slide ĐỀU PHẢI CÓ "speakerNotes" sâu sắc bằng tiếng Việt.`;

    const res = await generateContent({
      systemInstruction: sys,
      prompt: inputContext,
      responseMimeType: 'application/json',
      temperature: 0.45,
      maxOutputTokens: 3200,
      onCancelReady
    });

    const data = extractJsonPayload(res.text);
    if (!data || !Array.isArray(data.slides) || !data.slides.length) {
      throw makeAiError('PARSE_ERROR', 'Dàn ý AI trả về không có danh sách slide hợp lệ. Vui lòng thử lại.');
    }

    return {
      deckTitle: String(data.deckTitle || topic || sourceDocTitle || 'Bài thuyết trình AI').trim(),
      slides: data.slides.map((s, idx) => ({
        layout: idx === 0 ? 'title' : (['bullets', 'twoCol', 'title'].includes(s.layout) ? s.layout : 'bullets'),
        title: String(s.title || `Slide ${idx + 1}`).trim(),
        subtitle: String(s.subtitle || '').trim(),
        bullets: Array.isArray(s.bullets) ? s.bullets.map((b) => String(b).trim()).filter(Boolean) : [],
        rightColumn: Array.isArray(s.rightColumn) ? s.rightColumn.map((b) => String(b).trim()).filter(Boolean) : [],
        speakerNotes: String(s.speakerNotes || '').trim()
      })),
      model: res.model,
      latencyMs: res.latencyMs
    };
  }

  async function runInlineCursorPrompt({ instruction, precedingText = '', selectedText = '', docTitle = '', onCancelReady }) {
    const cleanCmd = String(instruction || '').trim();
    if (!cleanCmd) throw makeAiError('BAD_REQUEST', 'Hãy nhập yêu cầu cho Gehihi AI Prompt.');

    const sys = `Bạn là Gehihi AI Assistant tích hợp trực tiếp trong trình soạn thảo văn bản Gehihi Office PC.
Quy tắc trả lời:
- Chỉ trả về nội dung để chèn trực tiếp vào tài liệu (không thêm lời chào như "Chào bạn, dưới đây là...").
- Viết bằng tiếng Việt tự nhiên, mạch lạc (trừ khi người dùng yêu cầu ngôn ngữ khác).
- Nếu có công thức Toán/Lý/Hóa, bọc công thức khối bằng $$...$$ hoặc công thức trong dòng bằng $...$ để bộ KaTeX tự động hiển thị đẹp mắt.
- Có thể dùng tiêu đề ngắn ##, gạch đầu dòng "- ", hoặc **in đậm** cho cấu trúc rõ ràng.`;

    const ctxParts = [];
    if (docTitle) ctxParts.push(`Tên tài liệu: "${docTitle}"`);
    if (selectedText && selectedText.trim()) ctxParts.push(`Đoạn văn bản đang bôi đen:\n${selectedText.trim().slice(0, 2000)}`);
    if (precedingText && precedingText.trim()) ctxParts.push(`Ngữ cảnh văn bản ngay phía trước con trỏ:\n${precedingText.trim().slice(-4000)}`);
    ctxParts.push(`Yêu cầu của người dùng: ${cleanCmd}`);

    const res = await generateContent({
      systemInstruction: sys,
      prompt: ctxParts.join('\n\n'),
      temperature: 0.45,
      maxOutputTokens: 2048,
      onCancelReady
    });
    return { text: res.text, latencyMs: res.latencyMs, model: res.model };
  }

  window.GeminiService = {
    DEFAULT_BASE_URL,
    DEFAULT_MODEL,
    getConfig,
    saveConfig,
    isConfigured,
    fetchAvailableModels,
    testConnection,
    generateContent,
    runDocAiTask,
    runInlineCursorPrompt,
    generateSlidesOutline,
    cancelRequest
  };
})();
