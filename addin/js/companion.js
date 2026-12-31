(function () {
  'use strict';

  const BASE = window.location.origin;
  const TOKEN = window.WPS_AI_TOKEN || '';

  let lastStatus = { active: false, host: 'none' };
  let lastHostRendered = '';
  let lastSelText = '';
  let selUserEdited = false;
  let lastRewriteText = '';
  let lastAuditIssues = [];
  let agentHistory = [];
  let pinMode = 'smart';
  let execMode = 'auto'; // auto | rewrite | agent
  let loadedConfig = null;
  let autoStartEnabled = false;
  let currentAbort = null;

  const $ = (id) => document.getElementById(id);

  function toast(msg) {
    const el = $('toast');
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(el._t);
    el._t = setTimeout(() => el.classList.remove('show'), 2100);
  }

  async function api(path, method = 'GET', body = null) {
    const opts = { method, headers: { 'x-wps-token': TOKEN } };
    if (body !== null) {
      opts.headers['Content-Type'] = 'application/json';
      opts.body = JSON.stringify(body);
    }
    const resp = await fetch(BASE + path, opts);
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) throw new Error(data.error || ('HTTP ' + resp.status));
    return data;
  }

  function escapeHtml(s) {
    return String(s || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;');
  }

  function renderDiffHtml(oldStr, newStr) {
    const a = Array.from(oldStr || '');
    const b = Array.from(newStr || '');
    if (a.length === 0 || b.length === 0 || a.length * b.length > 400000) {
      return escapeHtml(newStr);
    }
    const n = a.length;
    const m = b.length;
    const dp = new Uint16Array((n + 1) * (m + 1));
    for (let i = n - 1; i >= 0; i--) {
      for (let j = m - 1; j >= 0; j--) {
        const idx = i * (m + 1) + j;
        if (a[i] === b[j]) dp[idx] = dp[(i + 1) * (m + 1) + (j + 1)] + 1;
        else {
          const d1 = dp[(i + 1) * (m + 1) + j];
          const d2 = dp[i * (m + 1) + (j + 1)];
          dp[idx] = d1 >= d2 ? d1 : d2;
        }
      }
    }
    let i = 0, j = 0, html = '';
    while (i < n && j < m) {
      if (a[i] === b[j]) { html += escapeHtml(a[i++]); j++; }
      else if (dp[(i + 1) * (m + 1) + j] >= dp[i * (m + 1) + (j + 1)]) {
        html += '<span class="diff-del">' + escapeHtml(a[i++]) + '</span>';
      } else {
        html += '<span class="diff-ins">' + escapeHtml(b[j++]) + '</span>';
      }
    }
    while (i < n) html += '<span class="diff-del">' + escapeHtml(a[i++]) + '</span>';
    while (j < m) html += '<span class="diff-ins">' + escapeHtml(b[j++]) + '</span>';
    return html;
  }

  function scrollFeed() {
    const sc = $('aiScroll');
    sc.scrollTop = sc.scrollHeight;
  }

  function renderPinBtn() {
    const btn = $('btnPin');
    btn.classList.toggle('active', pinMode !== 'off');
    btn.textContent = pinMode === 'always' ? '全局置顶' : pinMode === 'smart' ? '智能置顶' : '未置顶';
  }

  async function syncPinState() {
    try {
      const r = await api('/office/pin');
      pinMode = r.mode || (r.pinned ? 'smart' : 'off');
      renderPinBtn();
    } catch (_) {}
  }

  // Host-adaptive quick actions
  const HOST_ACTIONS = {
    word: [
      { label: '修订润色', kind: 'rewrite', prompt: '润色文字使其更专业流畅，保持原意不变' },
      { label: '精简压缩', kind: 'rewrite', prompt: '精简压缩为更凝练的表达，保留关键数据与条款' },
      { label: '正式条款', kind: 'rewrite', prompt: '改写为严谨规范的正式合同条款表述' },
      { label: '风险审阅', kind: 'rewrite', prompt: '以法务与业务审核视角逐条指出风险点并给出修改建议' },
      { label: '0ms 体检', kind: 'agent', prompt: '对当前文档执行确定性体检，汇总高危问题并写入批注' },
      { label: '剪贴板 OCR', kind: 'ocr' },
    ],
    excel: [
      { label: '分析选区', kind: 'agent', prompt: '读取当前 Excel 选区数据并分析关键指标与异常' },
      { label: '生成公式', kind: 'agent', prompt: '读取当前 Excel 选区并给出可直接写入的汇总公式' },
      { label: '清洗规范', kind: 'rewrite', prompt: '清洗并规范化当前单元格文本格式' },
      { label: '中英互译', kind: 'rewrite', prompt: '中英互译，术语准确' },
      { label: '剪贴板 OCR', kind: 'ocr' },
      { label: '切到体检', kind: 'tab', tab: 'audit' },
    ],
    powerpoint: [
      { label: '写演讲稿', kind: 'agent', prompt: '读取当前 PPT 页全部内容，为其撰写自然流畅的演讲稿并直接写入本页备注' },
      { label: '精简要点', kind: 'rewrite', prompt: '将选中文本提炼为适合 PPT 展示的 3 条核心要点' },
      { label: '专业润色', kind: 'rewrite', prompt: '润色为更具说服力的汇报演示文案' },
      { label: '中英互译', kind: 'rewrite', prompt: '中英互译，适合商务演示' },
      { label: '剪贴板 OCR', kind: 'ocr' },
      { label: '切到设置', kind: 'tab', tab: 'settings' },
    ],
  };

  function renderHostActions(host) {
    const key = HOST_ACTIONS[host] ? host : 'word';
    if (lastHostRendered === key) return;
    lastHostRendered = key;
    const grid = $('actionGrid');
    grid.innerHTML = '';
    HOST_ACTIONS[key].forEach((act) => {
      const btn = document.createElement('button');
      btn.className = 'act-card';
      btn.textContent = act.label;
      btn.addEventListener('click', () => {
        if (act.kind === 'rewrite') runStreamRewrite(act.prompt, act.label);
        else if (act.kind === 'agent') runAgent(act.prompt);
        else if (act.kind === 'ocr') runClipboardOcr();
        else if (act.kind === 'tab') switchTab(act.tab);
      });
      grid.appendChild(btn);
    });
  }

  function updateSelPreview() {
    const txt = ($('selInput').value || '').trim();
    if (!txt) {
      $('selPreview').textContent = '在文档中选中文字后自动同步（点击可手动输入）';
    } else {
      const snip = txt.replace(/\s+/g, ' ').slice(0, 38);
      $('selPreview').innerHTML = '<strong>已选 ' + txt.length + ' 字</strong> · ' + escapeHtml(snip) + (txt.length > 38 ? '…' : '');
    }
  }

  async function pollStatus() {
    try {
      const st = await api('/office/status');
      lastStatus = st;
      const dot = $('hostDot');
      const docName = $('docName');
      const docMeta = $('docMeta');
      const compatTag = $('compatTag');
      const restrictTag = $('restrictTag');

      if (!st.active) {
        dot.className = 'host-dot none';
        dot.textContent = '○';
        docName.textContent = '等待 Office / WPS 文档';
        docMeta.textContent = '打开 Word / Excel / PPT 后自动连接';
        compatTag.style.display = 'none';
        restrictTag.style.display = 'none';
        renderHostActions('word');
        return;
      }

      const h = st.host || 'word';
      dot.className = 'host-dot ' + (h === 'powerpoint' ? 'ppt' : h);
      dot.textContent = h === 'word' ? 'W' : h === 'excel' ? 'X' : h === 'powerpoint' ? 'P' : '•';
      const dName = st.docName || '(未命名文档)';
      docName.textContent = dName;

      if (h === 'excel') {
        docMeta.textContent = (st.sheetName || 'Sheet') + ' · ' + (st.address || '');
      } else if (h === 'powerpoint') {
        docMeta.textContent = '第 ' + (st.slideIndex || 1) + ' / ' + (st.slides || 1) + ' 页';
      } else {
        docMeta.textContent = (st.paragraphs || 0) + ' 段 · ' + (st.tables || 0) + ' 表';
      }

      const isCompat = h === 'word' && /\.doc$/i.test(dName);
      const isRestrict = h === 'word' && st.writable === false;
      compatTag.style.display = isCompat ? 'inline-block' : 'none';
      restrictTag.style.display = isRestrict ? 'inline-block' : 'none';

      renderHostActions(h);

      const selStr = typeof st.selectionText === 'string' ? st.selectionText : '';
      if (selStr !== lastSelText) {
        lastSelText = selStr;
        if (!selUserEdited && selStr.trim().length > 0) {
          $('selInput').value = selStr;
          updateSelPreview();
        }
      }
    } catch (_) {}
  }

  function switchTab(name) {
    document.querySelectorAll('.seg-tab').forEach((b) => b.classList.toggle('active', b.dataset.tab === name));
    document.querySelectorAll('.pane').forEach((p) => p.classList.toggle('active', p.id === 'pane-' + name));
    if (name === 'settings') loadSettings();
  }

  document.querySelectorAll('.seg-tab').forEach((btn) => {
    btn.addEventListener('click', () => switchTab(btn.dataset.tab));
  });

  document.querySelectorAll('.mode-pill').forEach((btn) => {
    btn.addEventListener('click', () => {
      execMode = btn.dataset.mode;
      document.querySelectorAll('.mode-pill').forEach((b) => b.classList.toggle('active', b === btn));
    });
  });

  $('selPillHead').addEventListener('click', (e) => {
    if (e.target.id === 'btnSyncSel') return;
    $('selPill').classList.toggle('expanded');
  });
  $('selInput').addEventListener('input', () => {
    selUserEdited = true;
    updateSelPreview();
  });
  $('btnSyncSel').addEventListener('click', () => {
    selUserEdited = false;
    $('selInput').value = lastStatus.selectionText || '';
    updateSelPreview();
    toast('已同步选区');
  });

  // Topbar controls
  $('btnDock').addEventListener('click', async () => {
    try {
      const r = await api('/office/dock', 'POST', {});
      toast(r.docked ? '已贴边吸附到 Office 右侧' : '未检测到可吸附窗口');
    } catch (e) { toast('贴边失败: ' + e.message); }
  });

  $('btnPin').addEventListener('click', async () => {
    const next = pinMode === 'smart' ? 'always' : pinMode === 'always' ? 'off' : 'smart';
    try {
      const r = await api('/office/pin', 'POST', { mode: next });
      pinMode = r.mode || next;
      renderPinBtn();
      toast(pinMode === 'smart' ? '智能置顶（切走 Office 自动退后）' : pinMode === 'always' ? '全局置顶' : '已取消置顶');
    } catch (e) { toast('置顶失败: ' + e.message); }
  });

  async function hideSelf() {
    try { await api('/office/hide', 'POST', {}); } catch (_) {}
  }
  $('btnHide').addEventListener('click', hideSelf);

  // Streaming Rewrite Card
  async function writeBackText(text, trackChanges) {
    if (!text || !text.trim()) { toast('没有可写回内容'); return; }
    try {
      const r = await api('/office/replace', 'POST', { text, trackChanges });
      toast((r.tracked || r.trackChanges) ? '已按修订模式写回' : '已写回文档');
      selUserEdited = false;
    } catch (e) { toast('写回失败: ' + e.message); }
  }

  async function runStreamRewrite(prompt, title) {
    const srcText = $('selInput').value.trim();
    if (!srcText) {
      toast('请先在文档中选中一段文字');
      $('selPill').classList.add('expanded');
      $('selInput').focus();
      return;
    }

    const t0 = performance.now();
    const card = document.createElement('div');
    card.className = 'result-card';
    card.innerHTML =
      '<div class="result-head"><span class="r-title">' + escapeHtml(title || 'AI 改写') + '</span>' +
      '<div class="row"><label style="display:flex;align-items:center;gap:3px;cursor:pointer"><input type="checkbox" class="r-diff" checked /> Diff</label>' +
      '<span class="r-time">生成中...</span></div></div>' +
      '<div class="result-body"></div>' +
      '<div class="result-actions">' +
      '<button class="btn primary r-track" style="flex:1">修订写回 (Ctrl+Enter)</button>' +
      '<button class="btn r-direct">替换</button>' +
      '<button class="btn r-cmt">批注</button>' +
      '<button class="btn r-copy">复制</button>' +
      '</div>';
    $('feed').appendChild(card);
    scrollFeed();

    const bodyEl = card.querySelector('.result-body');
    const timeEl = card.querySelector('.r-time');
    const diffChk = card.querySelector('.r-diff');
    let output = '';

    const refreshView = () => {
      if (diffChk.checked && srcText && output) bodyEl.innerHTML = renderDiffHtml(srcText, output);
      else bodyEl.textContent = output;
    };
    diffChk.addEventListener('change', refreshView);
    card.querySelector('.r-track').addEventListener('click', () => writeBackText(output, true));
    card.querySelector('.r-direct').addEventListener('click', () => writeBackText(output, false));
    card.querySelector('.r-cmt').addEventListener('click', async () => {
      if (!output.trim()) return;
      try {
        const r = await api('/office/comments', 'POST', { comments: [{ quote: srcText.slice(0, 60), comment: output.trim() }] });
        toast('已写入 ' + (r.added || 0) + ' 条批注');
      } catch (e) { toast('批注失败: ' + e.message); }
    });
    card.querySelector('.r-copy').addEventListener('click', async () => {
      if (!output) return;
      await navigator.clipboard.writeText(output);
      toast('已复制');
    });

    if (currentAbort) currentAbort.abort();
    currentAbort = new AbortController();
    $('btnStop').style.display = 'inline-block';
    $('btnSend').disabled = true;

    try {
      const resp = await fetch(BASE + '/ai/stream', {
        method: 'POST',
        signal: currentAbort.signal,
        headers: { 'Content-Type': 'application/json', 'x-wps-token': TOKEN },
        body: JSON.stringify({
          task: 'custom',
          prompt,
          text: srcText,
          docOutline: lastStatus.docName || '',
        }),
      });
      if (!resp.ok) throw new Error('HTTP ' + resp.status);
      const reader = resp.body.getReader();
      const decoder = new TextDecoder('utf-8');
      let buf = '';
      while (true) {
        const { value, done } = await reader.read();
        if (done) break;
        buf += decoder.decode(value, { stream: true });
        const lines = buf.split('\n');
        buf = lines.pop() || '';
        for (const line of lines) {
          const trimmed = line.trim();
          if (!trimmed.startsWith('data:')) continue;
          const payload = trimmed.slice(5).trim();
          if (payload === '[DONE]') continue;
          try {
            const obj = JSON.parse(payload);
            if (obj.delta) {
              output += obj.delta;
              bodyEl.textContent = output;
              scrollFeed();
            } else if (obj.error) {
              throw new Error(obj.error);
            }
          } catch (e) {
            if (e.message && !e.message.includes('JSON')) throw e;
          }
        }
      }
      lastRewriteText = output;
      refreshView();
      timeEl.textContent = ((performance.now() - t0) / 1000).toFixed(1) + 's';
    } catch (e) {
      if (e.name === 'AbortError') timeEl.textContent = '已停止';
      else {
        bodyEl.textContent = '失败: ' + e.message;
        timeEl.textContent = '错误';
      }
    } finally {
      currentAbort = null;
      $('btnStop').style.display = 'none';
      $('btnSend').disabled = false;
      scrollFeed();
    }
  }

  $('btnStop').addEventListener('click', () => {
    if (currentAbort) currentAbort.abort();
  });

  // Clipboard OCR directly into Feed Card
  async function runClipboardOcr() {
    toast('正在识别剪贴板图片...');
    try {
      const r = await api('/ocrclip', 'POST', {});
      const txt = (r.text || '').trim();
      if (!txt) { toast('未识别到文字'); return; }
      lastRewriteText = txt;
      const card = document.createElement('div');
      card.className = 'result-card';
      card.innerHTML =
        '<div class="result-head"><span>WinRT 剪贴板 OCR</span><span>0ms 本地识别</span></div>' +
        '<div class="result-body">' + escapeHtml(txt) + '</div>' +
        '<div class="result-actions">' +
        '<button class="btn ok r-ins" style="flex:1">写入当前选区</button>' +
        '<button class="btn r-cp">复制</button>' +
        '</div>';
      card.querySelector('.r-ins').addEventListener('click', () => writeBackText(txt, false));
      card.querySelector('.r-cp').addEventListener('click', async () => {
        await navigator.clipboard.writeText(txt);
        toast('已复制');
      });
      $('feed').appendChild(card);
      scrollFeed();
    } catch (e) { toast('OCR 失败: ' + e.message); }
  }

  // 11-Tool COM Agent
  const AGENT_TOOLS = [
    { type: 'function', function: { name: 'get_office_status', description: '获取当前活动 Office/WPS 文档状态、文件名、保护状态与选区文字', parameters: { type: 'object', properties: {} } } },
    { type: 'function', function: { name: 'run_deterministic_audit', description: '对当前活动 Word 文档执行 0ms 本地确定性体检', parameters: { type: 'object', properties: {} } } },
    { type: 'function', function: { name: 'read_paragraphs', description: '分页或按关键词读取当前 Word 文档段落', parameters: { type: 'object', properties: { start: { type: 'integer' }, limit: { type: 'integer' }, keyword: { type: 'string' } } } } },
    { type: 'function', function: { name: 'replace_selection', description: '替换当前 Word/Excel/PPT 选区文字，支持 Word 修订模式', parameters: { type: 'object', properties: { text: { type: 'string' }, trackChanges: { type: 'boolean' } }, required: ['text'] } } },
    { type: 'function', function: { name: 'add_comments', description: '向当前 Word 文档批量插入定位批注', parameters: { type: 'object', properties: { comments: { type: 'array', items: { type: 'object', properties: { quote: { type: 'string' }, comment: { type: 'string' } }, required: ['comment'] } } }, required: ['comments'] } } },
    { type: 'function', function: { name: 'read_table', description: '读取当前 Word 文档指定编号（从 1 开始）的表格', parameters: { type: 'object', properties: { tableIndex: { type: 'integer' } }, required: ['tableIndex'] } } },
    { type: 'function', function: { name: 'insert_table', description: '在当前 Word 光标处插入二维数组表格', parameters: { type: 'object', properties: { rows: { type: 'array', items: { type: 'array', items: { type: 'string' } } } }, required: ['rows'] } } },
    { type: 'function', function: { name: 'excel_read_selection', description: '读取当前 Excel 活动工作表的选中单元格二维数据', parameters: { type: 'object', properties: {} } } },
    { type: 'function', function: { name: 'excel_set_formula', description: '向当前 Excel 指定单元格写入公式或值', parameters: { type: 'object', properties: { cell: { type: 'string' }, formula: { type: 'string' } }, required: ['cell', 'formula'] } } },
    { type: 'function', function: { name: 'ppt_read_slide', description: '读取当前 PowerPoint 幻灯片的全部文本和演讲稿备注', parameters: { type: 'object', properties: {} } } },
    { type: 'function', function: { name: 'ppt_set_notes', description: '向当前 PowerPoint 幻灯片写入演讲稿备注', parameters: { type: 'object', properties: { notes: { type: 'string' } }, required: ['notes'] } } },
  ];

  async function execAgentTool(name, args) {
    if (name === 'get_office_status') return await api('/office/status');
    if (name === 'run_deterministic_audit') return await api('/office/audit', 'POST', {});
    if (name === 'read_paragraphs') return await api('/office/paragraphs', 'POST', args || {});
    if (name === 'replace_selection') return await api('/office/replace', 'POST', { text: args.text || '', trackChanges: args.trackChanges !== false });
    if (name === 'add_comments') return await api('/office/comments', 'POST', { comments: args.comments || [] });
    if (name === 'read_table') return await api('/office/table', 'POST', { tableIndex: args.tableIndex || 1 });
    if (name === 'insert_table') return await api('/office/insert-table', 'POST', { rows: args.rows || [] });
    if (name === 'excel_read_selection') return await api('/office/excel/read', 'POST', {});
    if (name === 'excel_set_formula') return await api('/office/excel/formula', 'POST', { cell: args.cell || '', formula: args.formula || '' });
    if (name === 'ppt_read_slide') return await api('/office/ppt/slide');
    if (name === 'ppt_set_notes') return await api('/office/ppt/notes', 'POST', { notes: args.notes || '' });
    return { error: 'unknown tool: ' + name };
  }

  function appendFeedNode(cls, text) {
    const div = document.createElement('div');
    div.className = cls;
    div.textContent = text;
    $('feed').appendChild(div);
    scrollFeed();
    return div;
  }

  async function runAgent(q) {
    appendFeedNode('msg-user', q);
    agentHistory.push({ role: 'user', content: q });
    $('btnSend').disabled = true;
    try {
      for (let step = 0; step < 6; step++) {
        const res = await api('/agent/turn', 'POST', {
          messages: agentHistory,
          tools: AGENT_TOOLS,
          host: lastStatus.host || 'word',
          context: lastStatus.docName || '',
        });
        const msg = res.message || {};
        const calls = msg.tool_calls || [];
        if (calls.length > 0) {
          agentHistory.push(msg);
          for (const tc of calls) {
            const fnName = tc.function && tc.function.name;
            let fnArgs = {};
            try { fnArgs = JSON.parse((tc.function && tc.function.arguments) || '{}'); } catch (_) {}
            const badge = appendFeedNode('msg-tool', '⏳ ' + fnName);
            let toolRes;
            try {
              toolRes = await execAgentTool(fnName, fnArgs);
              badge.textContent = '✓ ' + fnName;
            } catch (e) {
              toolRes = { error: e.message };
              badge.textContent = '✕ ' + fnName + ' · ' + e.message;
            }
            agentHistory.push({ role: 'tool', tool_call_id: tc.id, name: fnName, content: JSON.stringify(toolRes) });
          }
          continue;
        }
        const reply = msg.content || res.text || '(完成)';
        agentHistory.push({ role: 'assistant', content: reply });
        appendFeedNode('msg-ai', reply);
        break;
      }
    } catch (e) {
      appendFeedNode('msg-ai', '执行失败: ' + e.message);
    } finally {
      $('btnSend').disabled = false;
    }
  }

  function handleSend() {
    const q = $('cmdInput').value.trim();
    if (!q) return;
    $('cmdInput').value = '';
    $('cmdInput').style.height = 'auto';

    const agentRe = /(体检|批注|表格|公式|ppt|演讲稿|备注|读取|插入|核对|汇总|全文|章节|选区数据)/i;
    const hasSel = $('selInput').value.trim().length > 0;
    const useAgent = execMode === 'agent' || (execMode === 'auto' && (agentRe.test(q) || !hasSel));
    if (useAgent) runAgent(q);
    else runStreamRewrite(q, q.slice(0, 14));
  }

  $('btnSend').addEventListener('click', handleSend);
  $('cmdInput').addEventListener('input', function () {
    this.style.height = 'auto';
    this.style.height = Math.min(this.scrollHeight, 96) + 'px';
  });
  $('cmdInput').addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && !e.shiftKey && !e.ctrlKey) {
      e.preventDefault();
      handleSend();
    }
  });

  // Global Keyboard Shortcuts inside Companion
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      e.preventDefault();
      hideSelf();
    } else if (e.ctrlKey && e.key === 'Enter' && lastRewriteText) {
      e.preventDefault();
      writeBackText(lastRewriteText, true);
    }
  });

  // Tab 2: Audit & Reference Compare
  function renderIssues(issues, summaryText) {
    lastAuditIssues = issues || [];
    $('auditSummary').textContent = summaryText;
    $('btnCommentAll').disabled = lastAuditIssues.length === 0;
    $('auditList').innerHTML = '';
    if (lastAuditIssues.length === 0) {
      $('auditList').innerHTML = '<div class="card">未发现异常项</div>';
      return;
    }
    lastAuditIssues.forEach((it, idx) => {
      const div = document.createElement('div');
      const sev = (it.severity || 'warn').toLowerCase();
      const detail = it.message || it.detail || it.suggestion || '';
      div.className = 'issue ' + (sev === 'high' || sev === 'error' ? 'high' : '');
      div.innerHTML =
        '<div class="issue-head"><span>' + escapeHtml(it.title || it.category || ('问题 ' + (idx + 1))) +
        '</span><button class="btn" style="padding:2px 8px;font-size:11px">批注</button></div>' +
        (it.quote ? '<div class="issue-quote">' + escapeHtml(it.quote) + '</div>' : '') +
        '<div>' + escapeHtml(detail) + '</div>' +
        (it.suggestion && it.suggestion !== detail ? '<div class="issue-sug">建议: ' + escapeHtml(it.suggestion) + '</div>' : '');
      div.querySelector('button').addEventListener('click', async () => {
        try {
          const r = await api('/office/comments', 'POST', {
            comments: [{ quote: it.quote || '', comment: '[' + (it.category || '审校') + '] ' + detail + (it.suggestion ? ' | 建议: ' + it.suggestion : '') }],
          });
          toast('已写入 ' + (r.added || 0) + ' 条批注');
        } catch (e) { toast('批注失败: ' + e.message); }
      });
      $('auditList').appendChild(div);
    });
  }

  $('btnRunAudit').addEventListener('click', async () => {
    $('btnRunAudit').disabled = true;
    $('auditSummary').textContent = '0ms 规则扫描中...';
    try {
      const res = await api('/office/audit', 'POST', {});
      const issues = res.issues || [];
      renderIssues(issues, (res.docName || '当前文档') + ' · 共 ' + issues.length + ' 项 (高危 ' + (res.errorCount || 0) + ')');
    } catch (e) { $('auditSummary').textContent = '扫描失败: ' + e.message; }
    finally { $('btnRunAudit').disabled = false; }
  });

  $('btnPickRef').addEventListener('click', async () => {
    $('btnPickRef').disabled = true;
    try {
      const r = await api('/office/pick-file', 'POST', {});
      if (r.ok && r.path) {
        $('refPathInput').value = r.path;
        toast('已选定范本文件');
      }
    } catch (e) { toast('打开文件框失败: ' + e.message); }
    finally { $('btnPickRef').disabled = false; }
  });

  $('btnCompareRef').addEventListener('click', async () => {
    const refPath = $('refPathInput').value.trim();
    const refText = $('refTextInput').value.trim();
    if (!refPath && !refText) { toast('请先选择范本文件或粘贴条款'); return; }
    $('btnCompareRef').disabled = true;
    $('auditSummary').textContent = 'AI 正在逐条比对...';
    try {
      const res = await api('/office/compare-ref', 'POST', { refPath, refText });
      const issues = Array.isArray(res.issues) ? res.issues : [];
      renderIssues(issues, '比对完成 · ' + (res.refName || '范本') + ' · 共 ' + issues.length + ' 处差异');
    } catch (e) { $('auditSummary').textContent = '比对失败: ' + e.message; }
    finally { $('btnCompareRef').disabled = false; }
  });

  $('btnCommentAll').addEventListener('click', async () => {
    if (!lastAuditIssues.length) return;
    $('btnCommentAll').disabled = true;
    try {
      const payload = lastAuditIssues.slice(0, 30).map((it) => {
        const detail = it.message || it.detail || it.suggestion || '';
        return { quote: it.quote || '', comment: '[' + (it.category || '审校') + '] ' + detail + (it.suggestion ? ' | 建议: ' + it.suggestion : '') };
      });
      const r = await api('/office/comments', 'POST', { comments: payload });
      toast('已批量写入 ' + (r.added || 0) + ' 条批注');
    } catch (e) { toast('批量批注失败: ' + e.message); }
    finally { $('btnCommentAll').disabled = false; }
  });

  // Tab 3: Settings
  async function loadSettings() {
    try {
      const [asRes, cfg] = await Promise.all([api('/autostart'), api('/config')]);
      autoStartEnabled = !!asRes.enabled;
      $('btnAutoStart').textContent = autoStartEnabled ? '已开启' : '未开启';
      $('btnAutoStart').classList.toggle('ok', autoStartEnabled);
      loadedConfig = cfg;
      const o = cfg.openai || {};
      $('cfgBaseUrl').value = o.baseUrl || '';
      $('cfgModel').value = o.model || '';
      $('cfgVision').value = o.visionModel || '';
      $('cfgKey').value = o.apiKey || '';
    } catch (e) { $('cfgStatus').textContent = '加载失败: ' + e.message; }
  }

  $('btnAutoStart').addEventListener('click', async () => {
    try {
      const r = await api('/autostart', 'POST', { enabled: !autoStartEnabled });
      autoStartEnabled = !!r.enabled;
      $('btnAutoStart').textContent = autoStartEnabled ? '已开启' : '未开启';
      $('btnAutoStart').classList.toggle('ok', autoStartEnabled);
      toast(autoStartEnabled ? '已开启开机自启' : '已关闭开机自启');
    } catch (e) { toast('切换失败: ' + e.message); }
  });

  $('btnSaveCfg').addEventListener('click', async () => {
    if (!loadedConfig) return;
    loadedConfig.openai = loadedConfig.openai || {};
    loadedConfig.openai.baseUrl = $('cfgBaseUrl').value.trim();
    loadedConfig.openai.model = $('cfgModel').value.trim();
    loadedConfig.openai.visionModel = $('cfgVision').value.trim();
    loadedConfig.openai.apiKey = $('cfgKey').value.trim();
    try {
      await api('/config', 'POST', loadedConfig);
      $('cfgStatus').textContent = '配置已保存并热生效';
      toast('配置已保存');
    } catch (e) { $('cfgStatus').textContent = '保存失败: ' + e.message; }
  });

  $('btnTestCfg').addEventListener('click', async () => {
    $('cfgStatus').textContent = '测试连接中...';
    try {
      const r = await api('/test-ai', 'POST', {});
      $('cfgStatus').textContent = '连接正常 · ' + (r.model || '') + ' (' + (r.elapsedMs || 0) + 'ms)';
    } catch (e) { $('cfgStatus').textContent = '连接失败: ' + e.message; }
  });

  renderHostActions('word');
  syncPinState();
  pollStatus();
  setInterval(pollStatus, 700);
})();
