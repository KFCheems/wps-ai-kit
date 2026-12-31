(function () {
  'use strict';

  const BASE = window.location.origin;
  const TOKEN = window.WPS_AI_TOKEN || '';

  let lastStatus = { active: false, host: 'none' };
  let lastSelText = '';
  let selUserEdited = false;
  let lastAiOutput = '';
  let lastAuditIssues = [];
  let agentHistory = [];
  let isPinned = true;

  function renderPinBtn() {
    const btn = $('btnPin');
    if (!btn) return;
    btn.classList.toggle('active', isPinned);
    btn.textContent = isPinned ? '已置顶' : '置顶';
  }

  async function syncPinState() {
    try {
      const res = await api('/office/pin');
      isPinned = !!res.pinned;
      renderPinBtn();
      if (isPinned) {
        await api('/office/pin', 'POST', { pinned: true });
      }
    } catch (_) {}
  }

  const $ = (id) => document.getElementById(id);

  function toast(msg) {
    const el = $('toast');
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(el._t);
    el._t = setTimeout(() => el.classList.remove('show'), 2200);
  }

  async function api(path, method = 'GET', body = null) {
    const opts = {
      method,
      headers: { 'x-wps-token': TOKEN },
    };
    if (body !== null) {
      opts.headers['Content-Type'] = 'application/json';
      opts.body = JSON.stringify(body);
    }
    const resp = await fetch(BASE + path, opts);
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) {
      throw new Error(data.error || ('HTTP ' + resp.status));
    }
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
        if (a[i] === b[j]) {
          dp[idx] = dp[(i + 1) * (m + 1) + (j + 1)] + 1;
        } else {
          const d1 = dp[(i + 1) * (m + 1) + j];
          const d2 = dp[i * (m + 1) + (j + 1)];
          dp[idx] = d1 >= d2 ? d1 : d2;
        }
      }
    }
    let i = 0;
    let j = 0;
    let html = '';
    while (i < n && j < m) {
      if (a[i] === b[j]) {
        html += escapeHtml(a[i]);
        i++;
        j++;
      } else if (dp[(i + 1) * (m + 1) + j] >= dp[i * (m + 1) + (j + 1)]) {
        html += '<span class="diff-del">' + escapeHtml(a[i]) + '</span>';
        i++;
      } else {
        html += '<span class="diff-ins">' + escapeHtml(b[j]) + '</span>';
        j++;
      }
    }
    while (i < n) html += '<span class="diff-del">' + escapeHtml(a[i++]) + '</span>';
    while (j < m) html += '<span class="diff-ins">' + escapeHtml(b[j++]) + '</span>';
    return html;
  }

  function updateOutBox() {
    const box = $('outBox');
    if ($('chkDiff').checked && $('selInput').value.trim() && lastAiOutput) {
      box.innerHTML = renderDiffHtml($('selInput').value, lastAiOutput);
    } else {
      box.textContent = lastAiOutput;
    }
  }

  async function pollStatus() {
    try {
      const st = await api('/office/status');
      lastStatus = st;
      const badge = $('hostBadge');
      const docName = $('docName');
      const selMeta = $('selMeta');
      const flagRow = $('flagRow');
      const compatBadge = $('compatBadge');
      const restrictBadge = $('restrictBadge');
      const revBadge = $('revBadge');

      if (!st.active) {
        badge.className = 'badge none';
        badge.textContent = '未连接';
        docName.textContent = '请打开 Word / Excel / PPT';
        selMeta.textContent = '';
        flagRow.style.display = 'none';
        return;
      }

      const hostKey = st.host === 'powerpoint' ? 'ppt' : (st.host || 'none');
      badge.className = 'badge ' + hostKey;
      badge.textContent = st.host === 'word' ? 'Word' : st.host === 'excel' ? 'Excel' : st.host === 'powerpoint' ? 'PPT' : st.host;
      const dName = st.docName || st.document || '(未命名文档)';
      docName.textContent = dName;
      const selStr = typeof st.selectionText === 'string' ? st.selectionText : (st.selection || '');
      const selLen = typeof st.selectionLen === 'number' ? st.selectionLen : selStr.length;
      selMeta.textContent = st.host === 'excel'
        ? (st.address || '')
        : (selLen > 0 ? ('已选 ' + selLen + ' 字') : '未选中');

      const isDocCompat = st.host === 'word' && /\.doc$/i.test(dName);
      const isRestricted = st.host === 'word' && st.writable === false;
      const showFlags = isDocCompat || isRestricted;
      flagRow.style.display = showFlags ? 'flex' : 'none';
      compatBadge.style.display = isDocCompat ? 'inline-flex' : 'none';
      restrictBadge.style.display = isRestricted ? 'inline-flex' : 'none';
      if (isRestricted) {
        restrictBadge.textContent = '编辑受限 (' + (st.protectionMode || '受保护') + ')';
      }
      revBadge.style.display = 'none';

      if (selStr !== lastSelText) {
        lastSelText = selStr;
        if (!selUserEdited && selStr.trim().length > 0) {
          $('selInput').value = selStr;
        }
      }
    } catch (_) {}
  }

  // Tabs
  document.querySelectorAll('.tab').forEach((btn) => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('.tab').forEach((b) => b.classList.remove('active'));
      document.querySelectorAll('.pane').forEach((p) => p.classList.remove('active'));
      btn.classList.add('active');
      $('pane-' + btn.dataset.tab).classList.add('active');
    });
  });

  $('selInput').addEventListener('input', () => { selUserEdited = true; });
  $('btnSyncSel').addEventListener('click', () => {
    selUserEdited = false;
    $('selInput').value = lastStatus.selectionText || lastStatus.selection || '';
    toast('已同步选区');
  });
  $('chkDiff').addEventListener('change', updateOutBox);

  document.querySelectorAll('.chip[data-preset]').forEach((btn) => {
    btn.addEventListener('click', () => {
      $('promptInput').value = btn.dataset.preset;
      runStreamRewrite();
    });
  });

  async function runStreamRewrite() {
    const text = $('selInput').value.trim();
    const prompt = $('promptInput').value.trim() || '润色文字使其更专业流畅';
    if (!text) {
      toast('请先在文档中选中文字');
      return;
    }
    $('btnGen').disabled = true;
    lastAiOutput = '';
    $('outBox').textContent = '生成中...';
    try {
      const resp = await fetch(BASE + '/ai/stream', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'x-wps-token': TOKEN,
        },
        body: JSON.stringify({
          mode: 'rewrite',
          prompt,
          text,
          context: lastStatus.docName || lastStatus.document || '',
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
              lastAiOutput += obj.delta;
              $('outBox').textContent = lastAiOutput;
            } else if (obj.error) {
              throw new Error(obj.error);
            }
          } catch (e) {
            if (e.message && !e.message.includes('JSON')) throw e;
          }
        }
      }
      updateOutBox();
    } catch (e) {
      $('outBox').textContent = '失败: ' + e.message;
    } finally {
      $('btnGen').disabled = false;
    }
  }

  $('btnGen').addEventListener('click', runStreamRewrite);
  $('promptInput').addEventListener('keydown', (e) => {
    if (e.key === 'Enter') runStreamRewrite();
  });

  $('btnCopyOut').addEventListener('click', async () => {
    if (!lastAiOutput) return;
    await navigator.clipboard.writeText(lastAiOutput);
    toast('已复制');
  });

  async function writeBack(trackChanges) {
    if (!lastAiOutput.trim()) {
      toast('没有可写回的内容');
      return;
    }
    try {
      const res = await api('/office/replace', 'POST', {
        text: lastAiOutput,
        trackChanges,
      });
      toast((res.tracked || res.trackChanges) ? '已按修订模式写回' : '已写回文档');
      selUserEdited = false;
    } catch (e) {
      toast('写回失败: ' + e.message);
    }
  }

  $('btnWriteTrack').addEventListener('click', () => writeBack(true));
  $('btnWriteDirect').addEventListener('click', () => writeBack(false));
  $('btnWriteComment').addEventListener('click', async () => {
    if (!lastAiOutput.trim()) return;
    try {
      const quote = ($('selInput').value || '').trim().slice(0, 60);
      const res = await api('/office/comments', 'POST', {
        comments: [{ quote, comment: lastAiOutput.trim() }],
      });
      toast('已写入 ' + (res.added || 0) + ' 条批注');
    } catch (e) {
      toast('批注失败: ' + e.message);
    }
  });

  // Audit
  async function runAudit() {
    $('btnRunAudit').disabled = true;
    $('auditSummary').textContent = '扫描中...';
    $('auditList').innerHTML = '';
    try {
      const res = await api('/office/audit', 'POST', {});
      const issues = res.issues || [];
      lastAuditIssues = issues;
      $('auditSummary').textContent =
        (res.document || '当前文档') + ' · 共 ' + issues.length + ' 项 (' + (res.elapsedMs || 0) + 'ms)';
      $('btnCommentAll').disabled = issues.length === 0;
      if (issues.length === 0) {
        $('auditList').innerHTML = '<div class="card">未发现确定性异常项</div>';
        return;
      }
      issues.forEach((it, idx) => {
        const div = document.createElement('div');
        const sev = (it.severity || 'warn').toLowerCase();
        const detail = it.message || it.detail || it.suggestion || '';
        div.className = 'issue ' + (sev === 'high' || sev === 'error' ? 'high' : sev === 'info' ? 'info' : '');
        div.innerHTML =
          '<div class="issue-head"><span>' + escapeHtml(it.title || it.category || ('问题 ' + (idx + 1))) +
          '</span><button class="btn" data-i="' + idx + '" style="padding:2px 7px;font-size:11px">批注</button></div>' +
          (it.quote ? '<div class="issue-quote">' + escapeHtml(it.quote) + '</div>' : '') +
          '<div>' + escapeHtml(detail) + '</div>' +
          (it.suggestion && it.suggestion !== detail ? '<div style="font-size:11.5px;color:#15803d">建议: ' + escapeHtml(it.suggestion) + '</div>' : '');
        div.querySelector('button').addEventListener('click', async () => {
          try {
            const r = await api('/office/comments', 'POST', {
              comments: [{
                quote: it.quote || '',
                comment: '[' + (it.category || '体检') + '] ' + detail + (it.suggestion ? ' | 建议: ' + it.suggestion : ''),
              }],
            });
            toast('已写入 ' + (r.added || 0) + ' 条批注');
          } catch (e) {
            toast('批注失败: ' + e.message);
          }
        });
        $('auditList').appendChild(div);
      });
    } catch (e) {
      $('auditSummary').textContent = '扫描失败: ' + e.message;
    } finally {
      $('btnRunAudit').disabled = false;
    }
  }

  $('btnRunAudit').addEventListener('click', runAudit);
  $('btnCommentAll').addEventListener('click', async () => {
    if (!lastAuditIssues.length) return;
    $('btnCommentAll').disabled = true;
    try {
      const payload = lastAuditIssues.slice(0, 30).map((it) => {
        const detail = it.message || it.detail || it.suggestion || '';
        return {
          quote: it.quote || '',
          comment: '[' + (it.category || '体检') + '] ' + detail + (it.suggestion ? ' | 建议: ' + it.suggestion : ''),
        };
      });
      const r = await api('/office/comments', 'POST', { comments: payload });
      toast('已批量写入 ' + (r.added || 0) + ' 条批注');
    } catch (e) {
      toast('批量批注失败: ' + e.message);
    } finally {
      $('btnCommentAll').disabled = false;
    }
  });

  // Agent
  const AGENT_TOOLS = [
    {
      type: 'function',
      function: {
        name: 'get_office_status',
        description: '获取当前活动 Office 文档状态、文件名、保护状态与选区文字',
        parameters: { type: 'object', properties: {} },
      },
    },
    {
      type: 'function',
      function: {
        name: 'run_deterministic_audit',
        description: '对当前活动 Word 文档执行 0ms 本地确定性体检（金额合计、大小写、占位符、重复词等）',
        parameters: { type: 'object', properties: {} },
      },
    },
    {
      type: 'function',
      function: {
        name: 'replace_selection',
        description: '将当前 Word/Excel/PPT 选区替换为指定文字，支持 Word 修订模式 (Track Changes)',
        parameters: {
          type: 'object',
          properties: {
            text: { type: 'string', description: '替换后的文本' },
            trackChanges: { type: 'boolean', description: '是否启用修订模式，默认 true' },
          },
          required: ['text'],
        },
      },
    },
    {
      type: 'function',
      function: {
        name: 'add_comments',
        description: '向当前 Word 文档批量插入定位批注',
        parameters: {
          type: 'object',
          properties: {
            comments: {
              type: 'array',
              items: {
                type: 'object',
                properties: {
                  quote: { type: 'string', description: '原文定位片段' },
                  comment: { type: 'string', description: '批注内容' },
                },
                required: ['comment'],
              },
            },
          },
          required: ['comments'],
        },
      },
    },
    {
      type: 'function',
      function: {
        name: 'read_table',
        description: '读取当前 Word 文档指定编号（从 1 开始）的表格内容',
        parameters: {
          type: 'object',
          properties: {
            tableIndex: { type: 'integer', description: '表格索引，从 1 开始' },
          },
          required: ['tableIndex'],
        },
      },
    },
    {
      type: 'function',
      function: {
        name: 'excel_set_formula',
        description: '向当前 Excel 工作表指定单元格写入公式或值',
        parameters: {
          type: 'object',
          properties: {
            cell: { type: 'string', description: '单元格地址如 E10' },
            formula: { type: 'string', description: '公式或值如 =SUM(E2:E9)' },
          },
          required: ['cell', 'formula'],
        },
      },
    },
  ];

  function appendChat(role, text) {
    const div = document.createElement('div');
    div.className = 'msg ' + role;
    div.textContent = text;
    $('chatLog').appendChild(div);
    $('chatLog').scrollTop = $('chatLog').scrollHeight;
  }

  async function execAgentTool(name, args) {
    if (name === 'get_office_status') return await api('/office/status');
    if (name === 'run_deterministic_audit') return await api('/office/audit', 'POST', {});
    if (name === 'replace_selection') {
      return await api('/office/replace', 'POST', {
        text: args.text || '',
        trackChanges: args.trackChanges !== false,
      });
    }
    if (name === 'add_comments') {
      return await api('/office/comments', 'POST', { comments: args.comments || [] });
    }
    if (name === 'read_table') {
      return await api('/office/table', 'POST', { tableIndex: args.tableIndex || 1 });
    }
    if (name === 'excel_set_formula') {
      return await api('/office/excel/formula', 'POST', {
        cell: args.cell || '',
        formula: args.formula || '',
      });
    }
    return { error: 'unknown tool: ' + name };
  }

  async function sendAgent(text) {
    const q = (text || $('agentInput').value).trim();
    if (!q) return;
    $('agentInput').value = '';
    $('btnAgentSend').disabled = true;
    appendChat('user', q);
    agentHistory.push({ role: 'user', content: q });

    try {
      for (let step = 0; step < 6; step++) {
        const res = await api('/agent/turn', 'POST', {
          messages: agentHistory,
          tools: AGENT_TOOLS,
          host: lastStatus.host || 'word',
          context: lastStatus.docName || lastStatus.document || '',
        });
        const msg = res.message || {};
        const calls = msg.tool_calls || [];
        if (calls.length > 0) {
          agentHistory.push(msg);
          for (const tc of calls) {
            const fnName = tc.function && tc.function.name;
            let fnArgs = {};
            try { fnArgs = JSON.parse((tc.function && tc.function.arguments) || '{}'); } catch (_) {}
            appendChat('tool', '调用 ' + fnName + '(' + JSON.stringify(fnArgs).slice(0, 120) + ')');
            let toolRes;
            try {
              toolRes = await execAgentTool(fnName, fnArgs);
            } catch (e) {
              toolRes = { error: e.message };
            }
            agentHistory.push({
              role: 'tool',
              tool_call_id: tc.id,
              name: fnName,
              content: JSON.stringify(toolRes),
            });
          }
          continue;
        }
        const reply = msg.content || res.text || '(空回复)';
        agentHistory.push({ role: 'assistant', content: reply });
        appendChat('assistant', reply);
        break;
      }
    } catch (e) {
      appendChat('assistant', '执行失败: ' + e.message);
    } finally {
      $('btnAgentSend').disabled = false;
    }
  }

  $('btnAgentSend').addEventListener('click', () => sendAgent());
  $('agentInput').addEventListener('keydown', (e) => {
    if (e.key === 'Enter') sendAgent();
  });
  document.querySelectorAll('.agent-quick').forEach((btn) => {
    btn.addEventListener('click', () => sendAgent(btn.dataset.q));
  });

  // Tools
  $('btnOcr').addEventListener('click', async () => {
    $('btnOcr').disabled = true;
    try {
      const res = await api('/ocrclip', 'POST', {});
      $('ocrOut').value = res.text || '';
      toast('OCR 完成');
    } catch (e) {
      toast('OCR 失败: ' + e.message);
    } finally {
      $('btnOcr').disabled = false;
    }
  });
  $('btnOcrInsert').addEventListener('click', async () => {
    const t = $('ocrOut').value.trim();
    if (!t) return;
    try {
      await api('/office/replace', 'POST', { text: t, trackChanges: false });
      toast('已写入当前选区');
    } catch (e) {
      toast('写入失败: ' + e.message);
    }
  });
  $('btnOcrCopy').addEventListener('click', async () => {
    if (!$('ocrOut').value) return;
    await navigator.clipboard.writeText($('ocrOut').value);
    toast('已复制');
  });

  $('btnXlWrite').addEventListener('click', async () => {
    const cell = $('xlCell').value.trim();
    const formula = $('xlFormula').value.trim();
    if (!cell || !formula) return;
    try {
      await api('/office/excel/formula', 'POST', { cell, formula });
      toast('已写入 ' + cell);
    } catch (e) {
      toast('写入失败: ' + e.message);
    }
  });

  $('btnReadTbl').addEventListener('click', async () => {
    const idx = parseInt($('tblIdx').value, 10) || 1;
    try {
      const res = await api('/office/table', 'POST', { tableIndex: idx });
      $('tblOut').textContent = (res.rows || []).map((r) => r.join(' | ')).join('\n') || '(空表)';
    } catch (e) {
      $('tblOut').textContent = '读取失败: ' + e.message;
    }
  });

  $('btnPin').addEventListener('click', async () => {
    try {
      const res = await api('/office/pin', 'POST', { pinned: !isPinned });
      isPinned = !!res.pinned;
      renderPinBtn();
      toast(isPinned ? '已置顶在最顶端' : '已取消置顶');
    } catch (e) {
      toast('置顶切换失败: ' + e.message);
    }
  });

  syncPinState();
  pollStatus();
  setInterval(pollStatus, 700);
})();
