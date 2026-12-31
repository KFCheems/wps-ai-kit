(function () {
  'use strict';

  var BASE = window.location.origin;
  var abortCtrl = null;
  var agentAbort = false;
  var lastSource = '';
  var lastResult = '';

  function $(id) { return document.getElementById(id); }
  function getToken() { return window.WPS_AI_TOKEN || ''; }
  function esc(s) {
    return String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }
  function setStatus(id, msg, cls) {
    var el = $(id);
    if (!el) return;
    el.textContent = msg || '';
    el.className = 'status' + (cls ? ' ' + cls : '');
  }

  function apiGet(path) {
    return fetch(BASE + path, {
      headers: { 'X-WPS-Token': getToken() }
    }).then(function (r) { return r.json(); });
  }

  function apiPost(path, payload) {
    return fetch(BASE + path, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'X-WPS-Token': getToken() },
      body: JSON.stringify(payload || {})
    }).then(function (r) {
      return r.json().then(function (j) {
        if (!r.ok || j.error) throw new Error(j.error || ('HTTP ' + r.status));
        return j;
      });
    });
  }

  function switchTab(name) {
    document.querySelectorAll('.tab').forEach(function (t) {
      t.classList.toggle('active', t.getAttribute('data-tab') === name);
    });
    document.querySelectorAll('.panel').forEach(function (p) {
      p.classList.toggle('active', p.id === 'tab-' + name);
    });
  }

  async function refreshHealth() {
    try {
      var h = await apiGet('/health');
      $('svcDot').className = 'dot ok';
      $('modelBadge').textContent = (h.provider || 'local') + ' v' + (h.version || '');
    } catch (e) {
      $('svcDot').className = 'dot err';
      $('modelBadge').textContent = '离线';
    }
  }

  async function pullSelection() {
    try {
      var sel = await window.OfficeHost.readSelection();
      lastSource = sel.text || '';
      $('selPill').textContent = lastSource
        ? ((sel.source === 'selection' ? '已读取选区 · ' : '已读取正文 · ') + lastSource.length + ' 字')
        : '未检测到选中文本';
      $('selPill').className = 'sel-pill' + (lastSource ? '' : ' empty');
      $('selPreview').textContent = lastSource.slice(0, 140);
      return lastSource;
    } catch (e) {
      setStatus('aiStatus', '读取选区失败: ' + e.message, 'err');
      return '';
    }
  }

  async function runStream(task, prompt) {
    var src = $('manualInput').value.trim() || (await pullSelection());
    if (!src && !prompt) { setStatus('aiStatus', '请先在文档中选中文本或输入指令', 'err'); return; }
    if (abortCtrl) abortCtrl.abort();
    abortCtrl = new AbortController();
    lastResult = '';
    $('aiOutput').value = '';
    $('btnStop').style.display = '';
    setStatus('aiStatus', '流式生成中...');
    try {
      var resp = await fetch(BASE + '/ai/stream', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'X-WPS-Token': getToken() },
        body: JSON.stringify({ task: task, text: src, prompt: prompt || '', lang: 'auto', useRefs: true }),
        signal: abortCtrl.signal
      });
      if (!resp.ok) throw new Error('HTTP ' + resp.status);
      var reader = resp.body.getReader();
      var dec = new TextDecoder('utf-8');
      var buf = '';
      var backend = '';
      while (true) {
        var s = await reader.read();
        if (s.done) break;
        buf += dec.decode(s.value, { stream: true });
        var parts = buf.split('\n\n');
        buf = parts.pop() || '';
        for (var i = 0; i < parts.length; i++) {
          var line = parts[i].trim();
          if (!line.startsWith('data:')) continue;
          var ev = JSON.parse(line.slice(5).trim());
          if (ev.error) throw new Error(ev.error);
          if (ev.meta && ev.meta.backend) backend = ev.meta.backend;
          if (ev.delta) {
            lastResult += ev.delta;
            $('aiOutput').value = lastResult;
            $('aiOutput').scrollTop = $('aiOutput').scrollHeight;
          }
          if (ev.done && ev.backend) backend = ev.backend;
        }
      }
      setStatus('aiStatus', '完成 · ' + backend, 'ok');
    } catch (e) {
      if (e.name !== 'AbortError') setStatus('aiStatus', '执行失败: ' + e.message, 'err');
    } finally {
      $('btnStop').style.display = 'none';
    }
  }

  function appendAgentStep(title, detail, isErr) {
    var box = $('agentLog');
    var div = document.createElement('div');
    div.className = 'review-item';
    if (isErr) div.style.borderColor = '#fecaca';
    div.innerHTML =
      '<div class="review-quote">' + esc(title) + '</div>' +
      '<div class="review-issue">' + esc(String(detail || '').slice(0, 260)) + '</div>';
    box.appendChild(div);
    box.scrollTop = box.scrollHeight;
  }

  async function runAgent(goalText) {
    var goal = String(goalText || '').trim();
    if (!goal) { setStatus('agentStatus', '请输入智能体任务指令', 'err'); return; }
    agentAbort = false;
    $('btnAgentRun').disabled = true;
    $('btnAgentStop').style.display = '';
    $('agentLog').innerHTML = '';
    $('agentAnswer').value = '';
    var host = window.OfficeHost.detectOfficeHost();
    var tools = window.OfficeHost.getAgentSchemas();
    var messages = [
      { role: 'system', content: '你是运行在 Microsoft Office（' + host + '）内的原生文档智能体。优先调用工具读取真实内容后再操作，Word 文字改写优先使用修订模式。' },
      { role: 'user', content: goal }
    ];
    try {
      for (var step = 1; step <= 8; step++) {
        if (agentAbort) { setStatus('agentStatus', '已手动停止', 'err'); break; }
        setStatus('agentStatus', '第 ' + step + '/8 轮推理中...');
        var resp = await apiPost('/agent/turn', { messages: messages, tools: tools });
        messages.push(resp.message || { role: 'assistant', content: resp.content || '' });
        var calls = Array.isArray(resp.tool_calls) ? resp.tool_calls : [];
        if (!calls.length) {
          $('agentAnswer').value = resp.content || '';
          setStatus('agentStatus', '完成（' + step + ' 轮 · ' + (resp.backend || '') + '）', 'ok');
          break;
        }
        for (var i = 0; i < calls.length; i++) {
          if (agentAbort) break;
          var tc = calls[i];
          var fnName = tc.function && tc.function.name ? tc.function.name : '';
          var rawArgs = tc.function && tc.function.arguments ? tc.function.arguments : '{}';
          var parsedArgs = {};
          try { parsedArgs = typeof rawArgs === 'string' ? JSON.parse(rawArgs || '{}') : (rawArgs || {}); } catch (e) {}
          appendAgentStep('Step ' + step + ' 调用 ' + fnName, rawArgs, false);
          var toolRes = await window.OfficeHost.executeAgentTool(fnName, parsedArgs, { apiPost: apiPost });
          var resStr = JSON.stringify(toolRes);
          appendAgentStep('返回 ' + fnName, resStr, !!(toolRes && toolRes.error));
          messages.push({ role: 'tool', tool_call_id: tc.id || ('call_' + step + '_' + i), content: resStr.slice(0, 12000) });
        }
      }
    } catch (e) {
      setStatus('agentStatus', '执行失败: ' + e.message, 'err');
    } finally {
      $('btnAgentRun').disabled = false;
      $('btnAgentStop').style.display = 'none';
    }
  }

  async function runAudit() {
    setStatus('auditStatus', '正在读取全文并执行 0ms 本地硬审计...');
    try {
      var payload = await window.OfficeHost.collectAuditPayload();
      if (!payload) { setStatus('auditStatus', '当前宿主不是 Microsoft Word', 'err'); return; }
      var j = await apiPost('/audit', payload);
      var issues = Array.isArray(j.issues) ? j.issues : [];
      var box = $('auditList');
      box.innerHTML = '';
      issues.forEach(function (it) {
        var div = document.createElement('div');
        div.className = 'review-item';
        div.innerHTML =
          '<div class="review-quote">[' + esc(it.severity || 'warn') + '] ' + esc(it.category || '体检') + '</div>' +
          '<div class="review-issue">' + esc(it.detail || it.message || '') + '</div>';
        box.appendChild(div);
      });
      setStatus('auditStatus', '体检完成（' + (j.elapsedMs || 0) + 'ms）：发现 ' + issues.length + ' 处问题', issues.length ? 'err' : 'ok');
      $('btnAuditComment').onclick = async function () {
        if (!issues.length) return;
        var res = await window.OfficeHost.addComments(issues);
        setStatus('auditStatus', res.ok ? ('已写入 ' + res.added + ' 条 Word 批注') : ('写入批注失败: ' + (res.error || res.reason)), res.ok ? 'ok' : 'err');
      };
    } catch (e) {
      setStatus('auditStatus', '体检失败: ' + e.message, 'err');
    }
  }

  function bindUi() {
    document.querySelectorAll('.tab').forEach(function (t) {
      t.onclick = function () { switchTab(t.getAttribute('data-tab')); };
    });
    $('btnRefreshSel').onclick = pullSelection;
    $('btnRunCmd').onclick = function () {
      var c = $('customPrompt').value.trim();
      runStream(c ? 'custom' : 'polish', c);
    };
    $('btnStop').onclick = function () { if (abortCtrl) abortCtrl.abort(); };
    $('customPrompt').addEventListener('keydown', function (e) {
      if (e.key === 'Enter') { e.preventDefault(); $('btnRunCmd').click(); }
    });
    document.querySelectorAll('button[data-task]').forEach(function (b) {
      b.onclick = function () { runStream(b.getAttribute('data-task'), $('customPrompt').value.trim()); };
    });
    $('btnApplyTrack').onclick = async function () {
      var txt = $('aiOutput').value;
      if (!txt) return;
      var res = await window.OfficeHost.replaceSelection(txt, true);
      setStatus('aiStatus', res.ok ? '已按修订模式写回文档' : ('写回失败: ' + res.error), res.ok ? 'ok' : 'err');
    };
    $('btnApplyDirect').onclick = async function () {
      var txt = $('aiOutput').value;
      if (!txt) return;
      var res = await window.OfficeHost.replaceSelection(txt, false);
      setStatus('aiStatus', res.ok ? '已直接写回文档' : ('写回失败: ' + res.error), res.ok ? 'ok' : 'err');
    };
    $('btnCopyOut').onclick = function () {
      navigator.clipboard && navigator.clipboard.writeText($('aiOutput').value || '');
      setStatus('aiStatus', '已复制到剪贴板', 'ok');
    };
    $('btnAgentRun').onclick = function () { runAgent($('agentInput').value); };
    $('btnAgentStop').onclick = function () { agentAbort = true; };
    $('agentInput').addEventListener('keydown', function (e) {
      if (e.key === 'Enter') { e.preventDefault(); runAgent($('agentInput').value); }
    });
    document.querySelectorAll('button[data-agent-prompt]').forEach(function (b) {
      b.onclick = function () {
        var p = b.getAttribute('data-agent-prompt');
        $('agentInput').value = p;
        runAgent(p);
      };
    });
    $('btnRunAudit').onclick = runAudit;
    $('btnClipOcr').onclick = async function () {
      setStatus('ocrStatus', 'WinRT OCR 识别中...');
      try {
        var j = await apiPost('/ocrclip', {});
        $('ocrOut').value = j.text || '';
        setStatus('ocrStatus', 'OCR 完成（' + (j.elapsedMs || 0) + 'ms）', 'ok');
      } catch (e) {
        setStatus('ocrStatus', 'OCR 失败: ' + e.message, 'err');
      }
    };
    $('btnOcrInsert').onclick = async function () {
      var txt = $('ocrOut').value;
      if (!txt) return;
      var res = await window.OfficeHost.replaceSelection(txt, false);
      setStatus('ocrStatus', res.ok ? '已插入文档' : ('插入失败: ' + res.error), res.ok ? 'ok' : 'err');
    };
  }

  function start() {
    var host = window.OfficeHost.detectOfficeHost();
    $('appBadge').textContent = host.toUpperCase();
    bindUi();
    refreshHealth();
    pullSelection();
    setInterval(refreshHealth, 8000);
  }

  if (window.Office && typeof window.Office.onReady === 'function') {
    window.Office.onReady(start);
  } else {
    window.addEventListener('DOMContentLoaded', start);
  }
})();
