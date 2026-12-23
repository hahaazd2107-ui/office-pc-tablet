/* ============================================================================
   Gehihi Office PC v5.0 — Offline KaTeX Mathematical Formula Engine & Editor
   Uses bundled KaTeX (vendor/katex/) with pure-JS fallback; supports Toán/Lý/Hóa
   formulas, \frac, \sqrt[n]{x}, \sum, \int, matrices, Greek letters & AI LaTeX
   ============================================================================ */
(function () {
  const GREEK = {
    alpha: 'α', beta: 'β', gamma: 'γ', delta: 'δ', epsilon: 'ε', varepsilon: 'ε',
    zeta: 'ζ', eta: 'η', theta: 'θ', vartheta: 'ϑ', iota: 'ι', kappa: 'κ',
    lambda: 'λ', mu: 'μ', nu: 'ν', xi: 'ξ', pi: 'π', rho: 'ρ', sigma: 'σ',
    tau: 'τ', upsilon: 'υ', phi: 'φ', varphi: 'ϕ', chi: 'χ', psi: 'ψ', omega: 'ω',
    Gamma: 'Γ', Delta: 'Δ', Theta: 'Θ', Lambda: 'Λ', Xi: 'Ξ', Pi: 'Π',
    Sigma: 'Σ', Upsilon: 'Υ', Phi: 'Φ', Psi: 'Ψ', Omega: 'Ω'
  };

  const SYMBOLS = {
    pm: '±', mp: '∓', times: '×', div: '÷', cdot: '·', ast: '∗', star: '⋆',
    leq: '≤', le: '≤', geq: '≥', ge: '≥', neq: '≠', ne: '≠', approx: '≈',
    equiv: '≡', sim: '∼', simeq: '≃', propto: '∝', infty: '∞', partial: '∂',
    nabla: '∇', in: '∈', notin: '∉', ni: '∋', subset: '⊂', subseteq: '⊆',
    supset: '⊃', supseteq: '⊇', cup: '∪', cap: '∩', emptyset: '∅',
    forall: '∀', exists: '∃', neg: '¬', land: '∧', lor: '∨',
    to: '→', rightarrow: '→', leftarrow: '←', leftrightarrow: '↔',
    Rightarrow: '⇒', Leftarrow: '⇐', Leftrightarrow: '⇔', iff: '⟺',
    mapsto: '↦', therefore: '∴', because: '∵', angle: '∠', perp: '⊥',
    parallel: '∥', triangle: '△', degree: '°', circ: '∘', dots: '…',
    cdots: '⋯', ldots: '…', vdots: '⋮', ddots: '⋱', prime: '′'
  };

  const BIG_OPS = {
    sum: '∑', prod: '∏', coprod: '∐', int: '∫', iint: '∬', iiint: '∭',
    oint: '∮', bigcup: '⋃', bigcap: '⋂'
  };

  const FUNCS = new Set([
    'sin', 'cos', 'tan', 'cot', 'sec', 'csc', 'arcsin', 'arccos', 'arctan',
    'sinh', 'cosh', 'tanh', 'log', 'ln', 'lg', 'exp', 'min', 'max', 'sup', 'inf', 'det', 'gcd'
  ]);

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function readGroup(src, idx) {
    while (idx < src.length && src[idx] === ' ') idx++;
    if (idx >= src.length) return { content: '', next: idx };
    if (src[idx] === '{') {
      let depth = 1;
      let i = idx + 1;
      while (i < src.length && depth > 0) {
        if (src[i] === '\\') { i += 2; continue; }
        if (src[i] === '{') depth++;
        else if (src[i] === '}') depth--;
        i++;
      }
      return { content: src.slice(idx + 1, Math.max(idx + 1, i - 1)), next: i };
    }
    if (src[idx] === '\\') {
      let i = idx + 1;
      while (i < src.length && /[a-zA-Z]/.test(src[i])) i++;
      if (i === idx + 1 && i < src.length) i++;
      return { content: src.slice(idx, i), next: i };
    }
    return { content: src[idx], next: idx + 1 };
  }

  function readBracketArg(src, idx) {
    while (idx < src.length && src[idx] === ' ') idx++;
    if (src[idx] !== '[') return null;
    let depth = 1;
    let i = idx + 1;
    while (i < src.length && depth > 0) {
      if (src[i] === '[') depth++;
      else if (src[i] === ']') depth--;
      i++;
    }
    return { content: src.slice(idx + 1, i - 1), next: i };
  }

  function readSubSup(src, idx) {
    let sub = null, sup = null;
    let cur = idx;
    for (let step = 0; step < 2; step++) {
      while (cur < src.length && src[cur] === ' ') cur++;
      if (src[cur] === '_' && sub === null) {
        const g = readGroup(src, cur + 1);
        sub = g.content; cur = g.next;
      } else if (src[cur] === '^' && sup === null) {
        const g = readGroup(src, cur + 1);
        sup = g.content; cur = g.next;
      } else {
        break;
      }
    }
    return { sub, sup, next: cur };
  }

  function attachSubSupHtml(baseHtml, sub, sup) {
    if (sub === null && sup === null) return baseHtml;
    if (sub !== null && sup !== null) {
      return `<span class="lx-base-scripts">${baseHtml}<span class="lx-scripts"><sup class="lx-sup">${parseLatex(sup)}</sup><sub class="lx-sub">${parseLatex(sub)}</sub></span></span>`;
    }
    if (sup !== null) return `${baseHtml}<sup class="lx-sup">${parseLatex(sup)}</sup>`;
    return `${baseHtml}<sub class="lx-sub">${parseLatex(sub)}</sub>`;
  }

  function renderMatrixEnv(env, body) {
    const rows = body.trim().split(/\\\\/).filter((r) => r.trim().length > 0);
    const cellsHtml = rows.map((r) => {
      const cols = r.split('&');
      return `<tr>${cols.map((c) => `<td class="lx-mat-td">${parseLatex(c.trim())}</td>`).join('')}</tr>`;
    }).join('');
    let leftB = '(', rightB = ')';
    if (env === 'bmatrix') { leftB = '['; rightB = ']'; }
    else if (env === 'Bmatrix') { leftB = '{'; rightB = '}'; }
    else if (env === 'vmatrix') { leftB = '|'; rightB = '|'; }
    else if (env === 'cases') { leftB = '{'; rightB = ''; }
    else if (env === 'matrix' || env === 'aligned') { leftB = ''; rightB = ''; }
    return `<span class="lx-matrix">${leftB ? `<span class="lx-delim">${leftB}</span>` : ''}<table class="lx-mat-table"><tbody>${cellsHtml}</tbody></table>${rightB ? `<span class="lx-delim">${rightB}</span>` : ''}</span>`;
  }

  function parseLatex(input) {
    const src = String(input || '');
    let out = '';
    let i = 0;

    while (i < src.length) {
      const ch = src[i];
      if (ch === ' ') { i++; continue; }
      if (ch === '{') {
        const g = readGroup(src, i);
        const ss = readSubSup(src, g.next);
        out += attachSubSupHtml(`<span class="lx-grp">${parseLatex(g.content)}</span>`, ss.sub, ss.sup);
        i = ss.next;
        continue;
      }
      if (ch === '\\') {
        if (i + 1 < src.length && !/[a-zA-Z]/.test(src[i + 1])) {
          const sym = src[i + 1];
          if (sym === ',' || sym === ';' || sym === ' ') out += '&thinsp;';
          else if (sym === 'quad') out += '&emsp;';
          else if (sym === '\\') out += '<br>';
          else out += esc(sym);
          i += 2;
          continue;
        }
        let j = i + 1;
        while (j < src.length && /[a-zA-Z]/.test(src[j])) j++;
        const cmd = src.slice(i + 1, j);
        i = j;

        if (cmd === 'left' || cmd === 'right') {
          while (i < src.length && src[i] === ' ') i++;
          if (src[i] === '.') { i++; continue; }
          if (src[i] === '\\' && (src[i + 1] === '{' || src[i + 1] === '}')) {
            out += `<span class="lx-delim">${src[i + 1]}</span>`;
            i += 2; continue;
          }
          if (i < src.length) {
            out += `<span class="lx-delim">${esc(src[i])}</span>`;
            i++;
          }
          continue;
        }

        if (cmd === 'begin') {
          const envG = readGroup(src, i);
          const envName = envG.content.trim();
          const endToken = `\\end{${envName}}`;
          const endPos = src.indexOf(endToken, envG.next);
          if (endPos >= 0) {
            const inner = src.slice(envG.next, endPos);
            out += renderMatrixEnv(envName, inner);
            i = endPos + endToken.length;
            continue;
          }
        }

        if (cmd === 'frac' || cmd === 'dfrac' || cmd === 'tfrac') {
          const num = readGroup(src, i);
          const den = readGroup(src, num.next);
          const ss = readSubSup(src, den.next);
          const fracHtml = `<span class="lx-frac"><span class="lx-num">${parseLatex(num.content)}</span><span class="lx-den">${parseLatex(den.content)}</span></span>`;
          out += attachSubSupHtml(fracHtml, ss.sub, ss.sup);
          i = ss.next;
          continue;
        }

        if (cmd === 'sqrt') {
          const opt = readBracketArg(src, i);
          const rad = readGroup(src, opt ? opt.next : i);
          const ss = readSubSup(src, rad.next);
          const rootHtml = `<span class="lx-sqrt">${opt ? `<sup class="lx-root-idx">${parseLatex(opt.content)}</sup>` : ''}<span class="lx-rad-sign">√</span><span class="lx-rad-body">${parseLatex(rad.content)}</span></span>`;
          out += attachSubSupHtml(rootHtml, ss.sub, ss.sup);
          i = ss.next;
          continue;
        }

        if (cmd === 'text' || cmd === 'mathrm' || cmd === 'operatorname') {
          const g = readGroup(src, i);
          out += `<span class="lx-rm">${esc(g.content)}</span>`;
          i = g.next;
          continue;
        }
        if (cmd === 'mathbf' || cmd === 'boldsymbol') {
          const g = readGroup(src, i);
          out += `<strong class="lx-bf">${parseLatex(g.content)}</strong>`;
          i = g.next;
          continue;
        }
        if (cmd === 'mathbb') {
          const g = readGroup(src, i);
          out += `<strong class="lx-bb">${esc(g.content)}</strong>`;
          i = g.next;
          continue;
        }
        if (cmd === 'overline' || cmd === 'bar') {
          const g = readGroup(src, i);
          out += `<span class="lx-overline">${parseLatex(g.content)}</span>`;
          i = g.next;
          continue;
        }
        if (cmd === 'vec' || cmd === 'overrightarrow') {
          const g = readGroup(src, i);
          out += `<span class="lx-accent-wrap"><span class="lx-accent-mark">→</span><span>${parseLatex(g.content)}</span></span>`;
          i = g.next;
          continue;
        }
        if (cmd === 'hat') {
          const g = readGroup(src, i);
          out += `<span class="lx-accent-wrap"><span class="lx-accent-mark">^</span><span>${parseLatex(g.content)}</span></span>`;
          i = g.next;
          continue;
        }
        if (cmd === 'quad' || cmd === 'qquad') {
          out += cmd === 'qquad' ? '&emsp;&emsp;' : '&emsp;';
          continue;
        }

        if (BIG_OPS[cmd] || cmd === 'lim') {
          const ss = readSubSup(src, i);
          const opLabel = cmd === 'lim' ? '<span class="lx-rm">lim</span>' : `<span class="lx-bigop-sym">${BIG_OPS[cmd]}</span>`;
          out += `<span class="lx-bigop">${ ss.sup !== null ? `<span class="lx-op-sup">${parseLatex(ss.sup)}</span>` : '' }${opLabel}${ ss.sub !== null ? `<span class="lx-op-sub">${parseLatex(ss.sub)}</span>` : '' }</span>`;
          i = ss.next;
          continue;
        }

        if (FUNCS.has(cmd)) {
          const ss = readSubSup(src, i);
          out += attachSubSupHtml(`<span class="lx-fn">${cmd}</span>`, ss.sub, ss.sup);
          i = ss.next;
          continue;
        }

        if (GREEK[cmd]) {
          const ss = readSubSup(src, i);
          out += attachSubSupHtml(`<span class="lx-sym">${GREEK[cmd]}</span>`, ss.sub, ss.sup);
          i = ss.next;
          continue;
        }

        if (SYMBOLS[cmd]) {
          out += `<span class="lx-op">${SYMBOLS[cmd]}</span>`;
          continue;
        }

        out += `<span class="lx-rm">${esc(cmd)}</span>`;
        continue;
      }

      // Regular token (variable, digit, operator)
      const ss = readSubSup(src, i + 1);
      let tokHtml;
      if (/[a-zA-Z]/.test(ch)) tokHtml = `<i class="lx-var">${esc(ch)}</i>`;
      else if (/[+\-=<>]/.test(ch)) tokHtml = `<span class="lx-op">${ch === '-' ? '−' : esc(ch)}</span>`;
      else tokHtml = `<span class="lx-num-ch">${esc(ch)}</span>`;
      out += attachSubSupHtml(tokHtml, ss.sub, ss.sup);
      i = ss.next;
    }

    return out;
  }

  function renderHtml(tex, displayMode = true) {
    const clean = String(tex || '').trim();
    const expr = clean || 'x';
    let inner = '';
    if (window.katex && typeof window.katex.renderToString === 'function') {
      try {
        inner = window.katex.renderToString(expr, {
          displayMode: !!displayMode,
          throwOnError: false,
          strict: false,
          trust: false,
          output: 'html'
        });
      } catch (_) {
        inner = parseLatex(expr);
      }
    } else {
      inner = parseLatex(expr);
    }
    if (displayMode) {
      return `<div class="latex-math-node latex-display" contenteditable="false" data-latex="${esc(clean)}" data-display="1" title="Nhấp đúp để chỉnh sửa công thức LaTeX (KaTeX)">${inner}</div>`;
    }
    return `<span class="latex-math-node latex-inline" contenteditable="false" data-latex="${esc(clean)}" data-display="0" title="Nhấp đúp để chỉnh sửa công thức LaTeX (KaTeX)">${inner}</span>`;
  }

  const PRESETS = [
    { label: 'Nghiệm bậc 2', tex: 'x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}' },
    { label: 'Tích phân', tex: '\\int_{0}^{\\pi} \\sin(x) \\, dx = 2' },
    { label: 'Tổng Sigma', tex: '\\sum_{i=1}^{n} i^2 = \\frac{n(n+1)(2n+1)}{6}' },
    { label: 'Giới hạn', tex: '\\lim_{x \\to 0} \\frac{\\sin(x)}{x} = 1' },
    { label: 'Ma trận 2×2', tex: 'A = \\begin{pmatrix} a_{11} & a_{12} \\\\ a_{21} & a_{22} \\end{pmatrix}' },
    { label: 'Hệ phương trình', tex: 'f(x) = \\begin{cases} x^2 + 1 & x \\geq 0 \\\\ -x & x < 0 \\end{cases}' },
    { label: 'Đạo hàm riêng', tex: '\\frac{\\partial^2 u}{\\partial t^2} = c^2 \\nabla^2 u' },
    { label: 'Vật lý (Tương đối)', tex: 'E = \\frac{m_0 c^2}{\\sqrt{1 - v^2/c^2}}' },
    { label: 'Hóa học (Phản ứng)', tex: '\\text{2H}_2 + \\text{O}_2 \\xrightarrow{t^\\circ} \\text{2H}_2\\text{O}' },
    { label: 'Định lý Euler', tex: 'e^{i\\pi} + 1 = 0' }
  ];

  function openEditorModal({ initialLatex = 'x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}', initialDisplay = true, onInsert }) {
    const A = window.OfficeApp;
    let activeReqId = null;

    A.showModal({
      title: 'Soạn thảo Công thức Toán học LaTeX',
      wide: true,
      body: `
        <div style="display:flex;flex-wrap:wrap;gap:6px;">
          ${PRESETS.map((p, idx) => `<button type="button" class="btn btn-sm" data-lx-preset="${idx}">${p.label}</button>`).join('')}
        </div>
        <div class="form-row">
          <label style="display:flex;justify-content:space-between;align-items:center;">
            <span>Mã nguồn LaTeX</span>
            <label style="display:inline-flex;align-items:center;gap:6px;font-weight:500;">
              <input type="checkbox" id="lx-display-chk" ${initialDisplay ? 'checked' : ''}> Khối công thức căn giữa (Display Block)
            </label>
          </label>
          <textarea id="lx-src-input" rows="3" style="font-family:'Courier New',monospace;font-size:13.5px;">${esc(initialLatex)}</textarea>
        </div>
        <div style="display:flex;gap:6px;align-items:center;">
          <input id="lx-ai-desc" placeholder="Hoặc mô tả bằng tiếng Việt để Gemini chuyển sang LaTeX (VD: tích phân từ 0 đến vô cùng của e mũ trừ x bình)..." style="flex:1;height:32px;padding:0 10px;border:1px solid var(--border);border-radius:6px;background:var(--bg-surface);color:var(--text);font-size:12px;">
          <button type="button" class="btn btn-sm" id="lx-ai-btn" style="border-color:var(--accent);color:var(--accent);">${window.icon('ai', 14)} AI Tạo LaTeX</button>
        </div>
        <div id="lx-ai-status" style="display:none;font-size:12px;"></div>
        <div class="form-row">
          <label>Xem trước trực tiếp</label>
          <div id="lx-live-preview" style="min-height:84px;padding:16px;border:1px solid var(--border);border-radius:8px;background:#FFFFFF;color:#0F172A;display:flex;align-items:center;justify-content:center;overflow-x:auto;"></div>
        </div>
      `,
      confirmText: 'Chèn công thức LaTeX',
      onOpen: (box) => {
        const inp = box.querySelector('#lx-src-input');
        const chk = box.querySelector('#lx-display-chk');
        const prev = box.querySelector('#lx-live-preview');
        const aiInp = box.querySelector('#lx-ai-desc');
        const aiBtn = box.querySelector('#lx-ai-btn');
        const aiSt = box.querySelector('#lx-ai-status');

        const update = () => {
          prev.innerHTML = renderHtml(inp.value, chk.checked);
        };
        inp.oninput = update;
        chk.onchange = update;
        update();

        box.querySelectorAll('[data-lx-preset]').forEach((b) => {
          b.onclick = () => {
            inp.value = PRESETS[Number(b.dataset.lxPreset)].tex;
            update();
          };
        });

        aiBtn.onclick = async () => {
          if (activeReqId) {
            window.GeminiService.cancelRequest(activeReqId);
            activeReqId = null;
            return;
          }
          const desc = (aiInp.value || inp.value || '').trim();
          if (!desc) { A.toast('Hãy nhập mô tả công thức cần tạo.'); return; }
          if (!window.GeminiService.isConfigured()) {
            aiSt.style.display = 'block';
            aiSt.innerHTML = `<span style="color:var(--danger);">Chưa nhập Gemini API Key.</span> <button type="button" class="btn btn-sm" id="lx-open-cfg">Mở Cài đặt Gemini API</button>`;
            aiSt.querySelector('#lx-open-cfg').onclick = () => A.openAiSettingsModal();
            return;
          }
          aiBtn.textContent = 'Hủy...';
          aiSt.style.display = 'block';
          aiSt.style.color = 'var(--text-secondary)';
          aiSt.textContent = 'Đang nhờ Gemini chuyển thành mã LaTeX...';
          try {
            const res = await window.GeminiService.runDocAiTask({
              task: 'latex',
              text: desc,
              onCancelReady: (id) => { activeReqId = id; }
            });
            inp.value = res.text;
            update();
            aiSt.style.color = 'var(--success)';
            aiSt.textContent = `✓ Đã tạo mã LaTeX (${res.latencyMs}ms)`;
          } catch (err) {
            aiSt.style.color = err.code === 'RATE_LIMIT_429' ? 'var(--warn)' : 'var(--danger)';
            aiSt.textContent = err.userMessage || err.message;
          } finally {
            activeReqId = null;
            aiBtn.innerHTML = `${window.icon('ai', 14)} AI Tạo LaTeX`;
          }
        };
      },
      onConfirm: () => {
        const inp = document.getElementById('lx-src-input');
        const chk = document.getElementById('lx-display-chk');
        if (inp && onInsert) {
          onInsert(inp.value.trim(), chk ? chk.checked : true);
        }
      }
    });
  }

  window.OfficeLatex = {
    parseLatex,
    renderHtml,
    openEditorModal
  };
})();
