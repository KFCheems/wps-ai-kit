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
  let pinMode = 'smart';
  let loadedConfig = null;
  let autoStartEnabled = false;

  const $ = (id) => document.getElementById(id);

  function toast(msg) {
    const el = $('toast');
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(el._t);
    el._t = setTimeout(() => el.classList.remove('show'), 2200);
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

  function renderPinBtn() {
    const btn = $('btnPin');
    if (!btn) return;
    btn.classList.toggle('active', pinMode !== 'off');
    btn.textContent = pinMode === 'always' ? '全局置顶' : pinMode === 'smart' ? '智能置顶' : '未置顶';
  }

  async function syncPinState() {
    try {
      const res = await api('/office/pin');
      pinMode = res.mode || (res.pinned ? 'smart' : 'off');
      renderPinBtn();
    } catch (_) {}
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
        html += '<span class="diff-del">' + escapeHtml(a[i++]) + '</span>';
      } else {
        html += '<span class="diff-ins">' + escapeHtml(b[j++]) + '</span>';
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
      const selStr = typeof st.selectionText === 'string' ? st.selectionText : '';
      const selLen = typeof st.selectionLen === 'number' ? st.selectionLen : selStr.length;
      selMeta.textContent = st.host === 'excel'
        ? (st.address || '')
        : st.host === 'powerpoint'
          ? ('第 ' + (st.slideIndex || 1) + '/' + (st.slides || 1) + ' 页')
          : (selLen > 0 ? ('已选 ' + selLen + ' 字') : '');

      const isDocCompat = st.host === 'word' && /\.doc$/i.test(dName);
      const isRestricted = st.host === 'word' && st.writable === false;
      flagRow.style.display = (isDocCompat || isRestricted) ? 'flex' : 'none';
      compatBadge.style.display = isDocCompat ? 'inline-flex' : 'none';
      restrictBadge.style.display = isRestricted ? 'inline-flex' : 'none';
      if (isRestricted) {
        restrictBadge.textContent = '编辑受限 (' + (st.protectionMode || '受保护') + ')';
      }

      if (selStr !== lastSelText) {
        lastSelText = selStr;
        if (!selUserEdited && selStr.trim().length > 0) {
          $('selInput').value = selStr;
        }
      }
    } catch (_) {}
  }

  // Topbar actions
  $('btnDock').addEventListener('click', async () => {
    try {
      const r = await api('/office/dock', 'POST', {});
      toast(r.docked ? '已贴边吸附到 Office 右侧' : '未检测到可吸附窗口');
    } catch (e) {
      toast('贴边失败: ' + e.message);
    }
  });

  $('btnPin').addEventListener('click', async () => {
    const next = pinMode === 'smart' ? 'always' : pinMode === 'always' ? 'off' : 'smart';
    try {
      const r = await api('/office/pin', 'POST', { mode: next });
      pinMode = r.mode || next;
      renderPinBtn();
      toast(pinMode === 'smart' ? '已切为智能置顶 (切走 Office 自动退后)' : pinMode === 'always' ? '已切为全局置顶' : '已取消置顶');
    } catch (e) {
      toast('置顶切换失败: ' + e.message);
    }
  });

  // Tabs
  document.querySelectorAll('.tab').forEach((btn) => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('.tab').forEach((b) => b.classList.remove('active'));
      document.querySelectorAll('.pane').forEach((p) => p.classList.remove('active'));
      btn.classList.add('active');
      $('pane-' + btn.dataset.tab).classList.add('active');
      if (btn.dataset.tab === 'settings') loadSettings();
    });
  });

  $('selInput').addEventListener('input', () => { selUserEdited = true; });
  $('btnSyncSel').addEventListener('click', () => {
    selUserEdited = false;
    $('selInput').value = lastStatus.selectionText || '';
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
    if (!text) { toast('请先在文档中选中文字'); return; }
    $('btnGen').disabled = true;
    lastAiOutput = '';
    $('outBox').textContent = '生成中...';
    try {
      const resp = await fetch(BASE + '/ai/stream', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'x-wps-token': TOKEN },
        body: JSON.stringify({
          mode: 'rewrite',
          prompt,
          text,
          context: lastStatus.docName || '',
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
  $('promptInput').addEventListener('keydown', (e) => { if (e.key === 'Enter') runStreamRewrite(); });
  $('btnCopyOut').addEventListener('click', async () => {
    if (!lastAiOutput) return;
    await navigator.clipboard.writeText(lastAiOutput);
    toast('已复制');
  });

  async function writeBack(trackChanges) {
    if (!lastAiOutput.trim()) { toast('没有可写回的内容'); return; }
    try {
      const res = await api('/office/replace', 'POST', { text: lastAiOutput, trackChanges });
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

  // Audit & Reference Compare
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
              comment: '[' + (it.category || '审校') + '] ' + detail + (it.suggestion ? ' | 建议: ' + it.suggestion : ''),
            }],
          });
          toast('已写入 ' + (r.added || 0) + ' 条批注');
        } catch (e) {
          toast('批注失败: ' + e.message);
        }
      });
      $('auditList').appendChild(div);
    });
  }

  $('btnRunAudit').addEventListener('click', async () => {
    $('btnRunAudit').disabled = true;
    $('auditSummary').textContent = '扫描中...';
    try {
      const res = await api('/office/audit', 'POST', {});
      const issues = res.issues || [];
      renderIssues(issues, (res.docName || '当前文档') + ' · 共 ' + issues.length + ' 项 (高危 ' + (res.errorCount || 0) + ')');
    } catch (e) {
      $('auditSummary').textContent = '扫描失败: ' + e.message;
    } finally {
      $('btnRunAudit').disabled = false;
    }
  });

  $('btnCompareRef').addEventListener('click', async () => {
    const refPath = $('refPathInput').value.trim();
    const refText = $('refTextInput').value.trim();
    if (!refPath && !refText) {
      toast('请填写范本路径或粘贴范本条款');
      return;
    }
    $('btnCompareRef').disabled = true;
    $('auditSummary').textContent = 'AI 正在逐条比对...';
    try {
      const res = await api('/office/compare-ref', 'POST', { refPath, refText });
      const issues = Array.isArray(res.issues) ? res.issues : [];
      renderIssues(issues, '比对完成 · ' + (res.refName || '范本') + ' · 发现 ' + issues.length + ' 处差异');
    } catch (e) {
      $('auditSummary').textContent = '比对失败: ' + e.message;
    } finally {
      $('btnCompareRef').disabled = false;
    }
  });

  $('btnCommentAll').addEventListener('click', async () => {
    if (!lastAuditIssues.length) return;
    $('btnCommentAll').disabled = true;
    try {
      const payload = lastAuditIssues.slice(0, 30).map((it) => {
        const detail = it.message || it.detail || it.suggestion || '';
        return {
          quote: it.quote || '',
          comment: '[' + (it.category || '审校') + '] ' + detail + (it.suggestion ? ' | 建议: ' + it.suggestion : ''),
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

  // Agent with 11 full COM tools
  const AGENT_TOOLS = [
    { type: 'function', function: { name: 'get_office_status', description: '获取当前活动 Office/WPS 文档状态、文件名、保护状态与选区文字', parameters: { type: 'object', properties: {} } } },
    { type: 'function', function: { name: 'run_deterministic_audit', description: '对当前活动 Word 文档执行 0ms 本地确定性体检（金额合计、大小写金额、甲乙方一致性、表格合计、占位符）', parameters: { type: 'object', properties: {} } } },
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
            appendChat('tool', '调用 ' + fnName + '(' + JSON.stringify(fnArgs).slice(0, 110) + ')');
            let toolRes;
            try { toolRes = await execAgentTool(fnName, fnArgs); } catch (e) { toolRes = { error: e.message }; }
            agentHistory.push({ role: 'tool', tool_call_id: tc.id, name: fnName, content: JSON.stringify(toolRes) });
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
  $('agentInput').addEventListener('keydown', (e) => { if (e.key === 'Enter') sendAgent(); });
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
    } catch (e) { toast('OCR 失败: ' + e.message); }
    finally { $('btnOcr').disabled = false; }
  });
  $('btnOcrInsert').addEventListener('click', async () => {
    const t = $('ocrOut').value.trim();
    if (!t) return;
    try { await api('/office/replace', 'POST', { text: t, trackChanges: false }); toast('已写入当前选区'); }
    catch (e) { toast('写入失败: ' + e.message); }
  });
  $('btnOcrCopy').addEventListener('click', async () => {
    if (!$('ocrOut').value) return;
    await navigator.clipboard.writeText($('ocrOut').value);
    toast('已复制');
  });

  $('btnXlRead').addEventListener('click', async () => {
    try {
      const res = await api('/office/excel/read', 'POST', {});
      $('xlOut').textContent = '[' + (res.sheet || '') + ' ' + (res.address || '') + ']\n' +
        (res.rows || []).map((r) => r.join(' | ')).join('\n');
    } catch (e) { $('xlOut').textContent = '读取失败: ' + e.message; }
  });
  $('btnXlWrite').addEventListener('click', async () => {
    const cell = $('xlCell').value.trim();
    const formula = $('xlFormula').value.trim();
    if (!cell || !formula) return;
    try {
      const r = await api('/office/excel/formula', 'POST', { cell, formula });
      toast('已写入 ' + cell + (r.result ? (' = ' + r.result) : ''));
    } catch (e) { toast('写入失败: ' + e.message); }
  });

  $('btnPptRead').addEventListener('click', async () => {
    try {
      const r = await api('/office/ppt/slide');
      $('pptNotes').value = r.notes || (r.texts || []).join('\n');
      toast('已读取第 ' + (r.slideIndex || 1) + ' 页');
    } catch (e) { toast('读取失败: ' + e.message); }
  });
  $('btnPptWriteNotes').addEventListener('click', async () => {
    const notes = $('pptNotes').value.trim();
    if (!notes) return;
    try {
      const r = await api('/office/ppt/notes', 'POST', { notes });
      toast('已写入第 ' + (r.slideIndex || 1) + ' 页备注');
    } catch (e) { toast('写入失败: ' + e.message); }
  });

  $('btnReadTbl').addEventListener('click', async () => {
    const idx = parseInt($('tblIdx').value, 10) || 1;
    try {
      const res = await api('/office/table', 'POST', { tableIndex: idx });
      $('tblOut').textContent = (res.rows || []).map((r) => r.join(' | ')).join('\n') || '(空表)';
    } catch (e) { $('tblOut').textContent = '读取失败: ' + e.message; }
  });

  // Settings
  async function loadSettings() {
    try {
      const [asRes, cfg] = await Promise.all([api('/autostart'), api('/config')]);
      autoStartEnabled = !!asRes.enabled;
      $('btnAutoStart').textContent = autoStartEnabled ? '已开启 (点击关闭)' : '未开启 (点击开启)';
      $('btnAutoStart').classList.toggle('ok', autoStartEnabled);
      loadedConfig = cfg;
      const o = cfg.openai || {};
      $('cfgBaseUrl').value = o.baseUrl || '';
      $('cfgModel').value = o.model || '';
      $('cfgVision').value = o.visionModel || '';
      $('cfgKey').value = o.apiKey || '';
    } catch (e) {
      $('cfgStatus').textContent = '加载失败: ' + e.message;
    }
  }

  $('btnAutoStart').addEventListener('click', async () => {
    try {
      const r = await api('/autostart', 'POST', { enabled: !autoStartEnabled });
      autoStartEnabled = !!r.enabled;
      $('btnAutoStart').textContent = autoStartEnabled ? '已开启 (点击关闭)' : '未开启 (点击开启)';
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

  syncPinState();
  pollStatus();
  setInterval(pollStatus, 700);
})();
