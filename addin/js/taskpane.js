(function () {
  var BASE = 'http' + '://127.0.0.1:18080';
  var state = {
    app: 'wps',
    chat: [],
    refs: [],
    lastStructured: null,
    lastOcrStructured: null,
    abortCtrl: null,
    cfg: null
  };

  function $(id) { return document.getElementById(id); }
  function getToken() { return window.WPS_AI_TOKEN || ''; }

  function detectApp() {
    try {
      var app = window.Application;
      if (app) {
        if (app.ActiveDocument) return 'wps';
        if (app.ActiveSheet || app.ActiveWorkbook) return 'et';
        if (app.ActivePresentation) return 'wpp';
      }
    } catch (e) {}
    return 'wps';
  }

  function setStatus(id, msg, kind) {
    var el = $(id);
    if (!el) return;
    el.textContent = msg || '';
    el.className = 'status' + (kind ? (' ' + kind) : '');
  }

  async function apiGet(path) {
    var r = await fetch(BASE + path, {
      headers: { 'X-WPS-Token': getToken() }
    });
    var j = await r.json();
    if (!r.ok || j.error) throw new Error(j.error || ('HTTP ' + r.status));
    return j;
  }

  async function apiPost(path, payload) {
    var r = await fetch(BASE + path, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'X-WPS-Token': getToken()
      },
      body: JSON.stringify(payload || {})
    });
    var j = await r.json();
    if (!r.ok || j.error) throw new Error(j.error || ('HTTP ' + r.status));
    return j;
  }

  // ---- WPS / ET / WPP Native Bridges ----
  function readSelection() {
    var app = window.Application;
    state.app = detectApp();
    $('appBadge').textContent = state.app.toUpperCase();
    try {
      if (state.app === 'wps' && app && app.Selection) {
        return String(app.Selection.Text || '').replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
      }
      if (state.app === 'et' && app && app.Selection) {
        var vals = app.Selection.Value2;
        if (Array.isArray(vals)) return JSON.stringify(vals);
        return vals != null ? String(vals) : '';
      }
      if (state.app === 'wpp' && app && app.ActiveWindow && app.ActiveWindow.Selection) {
        var sr = app.ActiveWindow.Selection.TextRange;
        if (sr && sr.Text) return String(sr.Text).trim();
      }
    } catch (e) {}
    return '';
  }

  function readAllContext() {
    var app = window.Application;
    state.app = detectApp();
    $('appBadge').textContent = state.app.toUpperCase();
    try {
      if (state.app === 'wps' && app && app.ActiveDocument) {
        return String(app.ActiveDocument.Content.Text || '').replace(/\r/g, '\n').trim().slice(0, 12000);
      }
      if (state.app === 'et' && app && app.ActiveSheet) {
        var rng = app.Selection || app.ActiveSheet.UsedRange;
        var vals = rng.Value2;
        if (Array.isArray(vals)) return JSON.stringify(vals.slice(0, 80));
        return vals != null ? String(vals) : '';
      }
      if (state.app === 'wpp' && app && app.ActivePresentation) {
        var slides = app.ActivePresentation.Slides;
        var arr = [];
        for (var i = 1; i <= slides.Count; i++) {
          var sl = slides.Item(i);
          var parts = [];
          for (var j = 1; j <= sl.Shapes.Count; j++) {
            try {
              var sh = sl.Shapes.Item(j);
              if (sh.HasTextFrame && sh.TextFrame.HasText) {
                var t = String(sh.TextFrame.TextRange.Text || '').trim();
                if (t) parts.push(t);
              }
            } catch (e) {}
          }
          arr.push({ index: i, text: parts.join(' | ') });
        }
        return JSON.stringify(arr);
      }
    } catch (e) {}
    return '';
  }

  function getDocOutline() {
    try {
      var app = window.Application;
      if (state.app === 'wps' && app && app.ActiveDocument) {
        var paras = app.ActiveDocument.Paragraphs;
        var lines = [];
        var maxP = Math.min(paras.Count, 120);
        for (var i = 1; i <= maxP; i++) {
          var t = String(paras.Item(i).Range.Text || '').replace(/[\r\n]+/g, ' ').trim();
          if (t && t.length <= 60) lines.push(t);
          if (lines.join('\n').length > 1400) break;
        }
        return lines.join('\n');
      }
    } catch (e) {}
    return '';
  }

  function applyWriterText(text, mode) {
    var app = window.Application;
    var doc = app && app.ActiveDocument;
    if (!app || !doc) {
      setStatus('aiStatus', '未检测到 WPS 文字文档', 'err');
      return;
    }
    var prevTrack = false;
    if (mode === 'track') {
      try { prevTrack = !!doc.TrackRevisions; doc.TrackRevisions = true; } catch (e) {}
    }
    try {
      if (mode === 'insert') {
        doc.Content.InsertAfter('\n' + text);
      } else if (app.Selection) {
        app.Selection.Text = text;
      }
      setStatus('aiStatus', mode === 'track' ? '已按修订模式写回' : '已写入文档', 'ok');
    } catch (e) {
      setStatus('aiStatus', '写入失败: ' + e.message, 'err');
    } finally {
      if (mode === 'track') {
        try { doc.TrackRevisions = prevTrack; } catch (e) {}
      }
    }
  }

  function applyWriterComments(items) {
    var app = window.Application;
    var doc = app && app.ActiveDocument;
    if (!doc) { setStatus('aiStatus', '未检测到 WPS 文字文档', 'err'); return; }
    if (!Array.isArray(items) || !items.length) {
      setStatus('aiStatus', '当前结果不含可插入的批注 JSON', 'err');
      return;
    }
    var added = 0;
    for (var i = 0; i < items.length; i++) {
      var it = items[i] || {};
      var quote = String(it.quote || '').trim();
      var note = '【' + (it.issue || '审阅意见') + '】\n建议：' + (it.suggestion || '');
      try {
        var rng = doc.Content.Duplicate;
        var found = false;
        if (quote) {
          rng.Find.ClearFormatting();
          rng.Find.Text = quote;
          found = !!rng.Find.Execute();
        }
        if (found) {
          doc.Comments.Add(rng, note);
          added++;
        } else if (app.Selection && app.Selection.Range) {
          doc.Comments.Add(app.Selection.Range, (quote ? ('「' + quote + '」 ') : '') + note);
          added++;
        }
      } catch (e) {}
    }
    setStatus('aiStatus', '已写入 ' + added + ' 条原生批注', 'ok');
  }

  function applyEtTable(structured) {
    var app = window.Application;
    if (!app || !app.ActiveSheet) { setStatus('aiStatus', '未检测到 WPS 表格', 'err'); return; }
    if (!structured || (!Array.isArray(structured.headers) && !Array.isArray(structured.rows))) {
      setStatus('aiStatus', '当前结果不含表格 JSON', 'err');
      return;
    }
    var sel = app.Selection || app.ActiveCell || app.ActiveSheet.Range('A1');
    var startRow = sel.Row || 1;
    var startCol = (sel.Column || 1) + (sel.Columns ? sel.Columns.Count : 0);
    var allRows = [];
    if (Array.isArray(structured.headers) && structured.headers.length) allRows.push(structured.headers);
    if (Array.isArray(structured.rows)) {
      for (var i = 0; i < structured.rows.length; i++) allRows.push(structured.rows[i]);
    }
    for (var r = 0; r < allRows.length; r++) {
      var row = Array.isArray(allRows[r]) ? allRows[r] : [allRows[r]];
      for (var c = 0; c < row.length; c++) {
        app.ActiveSheet.Cells.Item(startRow + r, startCol + c).Value2 = row[c] != null ? row[c] : '';
      }
    }
    setStatus('aiStatus', '已写回 ' + allRows.length + ' 行到相邻列', 'ok');
  }

  function applyWppNotes(structured) {
    var app = window.Application;
    if (!app || !app.ActivePresentation) { setStatus('aiStatus', '未检测到 WPS 演示', 'err'); return; }
    if (!Array.isArray(structured) || !structured.length) {
      setStatus('aiStatus', '当前结果不含 PPT 备注 JSON', 'err');
      return;
    }
    var slides = app.ActivePresentation.Slides;
    var count = 0;
    for (var i = 0; i < structured.length; i++) {
      var idx = Number(structured[i].index);
      var note = String(structured[i].notes || '').trim();
      if (idx >= 1 && idx <= slides.Count && note) {
        try {
          slides.Item(idx).NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = note;
          count++;
        } catch (e) {}
      }
    }
    setStatus('aiStatus', '已写入 ' + count + ' 页演讲者备注', 'ok');
  }

  function insertNativeTable(structured, statusId) {
    var app = window.Application;
    if (!structured || (!Array.isArray(structured.headers) && !Array.isArray(structured.rows))) {
      setStatus(statusId, '未检测到结构化表格数据', 'err');
      return;
    }
    var allRows = [];
    if (Array.isArray(structured.headers) && structured.headers.length) allRows.push(structured.headers);
    if (Array.isArray(structured.rows)) {
      for (var r = 0; r < structured.rows.length; r++) allRows.push(structured.rows[r]);
    }
    var nRows = allRows.length;
    var nCols = 0;
    for (var i = 0; i < nRows; i++) {
      if (Array.isArray(allRows[i]) && allRows[i].length > nCols) nCols = allRows[i].length;
    }
    if (!nRows || !nCols) return;

    state.app = detectApp();
    if (state.app === 'et' && app && app.ActiveSheet) {
      var cell = app.ActiveCell || app.ActiveSheet.Range('A1');
      var r0 = cell.Row || 1;
      var c0 = cell.Column || 1;
      for (var rr = 0; rr < nRows; rr++) {
        for (var cc = 0; cc < nCols; cc++) {
          app.ActiveSheet.Cells.Item(r0 + rr, c0 + cc).Value2 = (allRows[rr] && allRows[rr][cc] != null) ? allRows[rr][cc] : '';
        }
      }
      setStatus(statusId, '已写入 ' + nRows + 'x' + nCols + ' 单元格', 'ok');
      return;
    }

    var doc = app && app.ActiveDocument;
    if (doc && app.Selection) {
      var tbl = doc.Tables.Add(app.Selection.Range, nRows, nCols);
      for (var r2 = 0; r2 < nRows; r2++) {
        for (var c2 = 0; c2 < nCols; c2++) {
          try {
            tbl.Cell(r2 + 1, c2 + 1).Range.Text = (allRows[r2] && allRows[r2][c2] != null) ? String(allRows[r2][c2]) : '';
          } catch (e) {}
        }
      }
      setStatus(statusId, '已插入 ' + nRows + 'x' + nCols + ' 原生表格', 'ok');
    } else {
      setStatus(statusId, '未检测到活动文档', 'err');
    }
  }

  // ---- SSE Streaming & Structured AI ----
  async function runAiTask(task, overridePrompt) {
    var input = $('aiInput').value.trim();
    if (!input) {
      input = (task === 'wpp_notes' || task === 'et_table') ? readAllContext() : readSelection();
      if (input) $('aiInput').value = input;
    }
    if (!input) {
      setStatus('aiStatus', '请先输入或选中内容', 'err');
      return;
    }

    var payload = {
      task: task,
      text: input,
      lang: 'auto',
      prompt: overridePrompt != null ? overridePrompt : $('customPrompt').value.trim(),
      docOutline: $('chkOutline').checked ? getDocOutline() : '',
      useRefs: state.refs.length > 0
    };

    var isStructured = (task === 'review' || task === 'et_table' || task === 'wpp_notes');
    state.lastStructured = null;
    $('aiOutput').value = '';

    if (isStructured) {
      setStatus('aiStatus', '正在生成结构化结果...');
      try {
        var res = await apiPost('/ai', payload);
        state.lastStructured = res.structured;
        $('aiOutput').value = res.structured ? JSON.stringify(res.structured, null, 2) : (res.text || '');
        setStatus('aiStatus', '完成 · ' + (res.backend || ''), 'ok');
      } catch (e) {
        setStatus('aiStatus', '失败: ' + e.message, 'err');
      }
      return;
    }

    // Multi-turn chat mode
    if ($('chkMultiTurn').checked) {
      state.chat.push({ role: 'user', content: input });
      payload.messages = state.chat.slice(-10);
    }

    if (state.abortCtrl) state.abortCtrl.abort();
    state.abortCtrl = new AbortController();
    $('btnStop').style.display = 'inline-block';
    setStatus('aiStatus', '流式生成中...');

    var full = '';
    var backend = '';
    try {
      var resp = await fetch(BASE + '/ai/stream', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'X-WPS-Token': getToken()
        },
        body: JSON.stringify(payload),
        signal: state.abortCtrl.signal
      });
      if (!resp.ok) throw new Error('HTTP ' + resp.status);
      var reader = resp.body.getReader();
      var dec = new TextDecoder('utf-8');
      var buf = '';
      while (true) {
        var step = await reader.read();
        if (step.done) break;
        buf += dec.decode(step.value, { stream: true });
        var parts = buf.split('\n\n');
        buf = parts.pop() || '';
        for (var i = 0; i < parts.length; i++) {
          var line = parts[i].trim();
          if (!line.startsWith('data:')) continue;
          try {
            var ev = JSON.parse(line.slice(5).trim());
            if (ev.error) throw new Error(ev.error);
            if (ev.meta && ev.meta.backend) backend = ev.meta.backend;
            if (ev.delta) {
              full += ev.delta;
              $('aiOutput').value = full;
              $('aiOutput').scrollTop = $('aiOutput').scrollHeight;
            }
            if (ev.done && ev.backend) backend = ev.backend;
          } catch (pe) {
            if (pe.message && !pe.message.includes('JSON')) throw pe;
          }
        }
      }
      if ($('chkMultiTurn').checked && full) {
        state.chat.push({ role: 'assistant', content: full });
      }
      setStatus('aiStatus', '完成 · ' + backend, 'ok');
    } catch (e) {
      if (e.name === 'AbortError') {
        setStatus('aiStatus', '已手动中止', '');
      } else {
        setStatus('aiStatus', '失败: ' + e.message, 'err');
      }
    } finally {
      $('btnStop').style.display = 'none';
      state.abortCtrl = null;
    }
  }

  // ---- RAG Refs ----
  function renderRefs() {
    var box = $('refList');
    box.innerHTML = '';
    for (var i = 0; i < state.refs.length; i++) {
      var d = state.refs[i];
      var sp = document.createElement('span');
      sp.className = 'chip';
      sp.textContent = d.name + ' (' + d.chars + '字)';
      box.appendChild(sp);
    }
  }

  async function loadRefs() {
    try {
      var j = await apiGet('/refs');
      state.refs = j.refs || [];
      renderRefs();
    } catch (e) {}
  }

  // ---- Vision / OCR ----
  async function ocrUploadFile(file) {
    if (!file) return;
    setStatus('ocrStatus', '正在识别...');
    var b64 = await new Promise(function (resolve, reject) {
      var fr = new FileReader();
      fr.onload = function () {
        var s = String(fr.result || '');
        var idx = s.indexOf(',');
        resolve(idx >= 0 ? s.slice(idx + 1) : s);
      };
      fr.onerror = reject;
      fr.readAsDataURL(file);
    });
    try {
      var j = await apiPost('/ocr', { name: file.name || 'img.png', data: b64 });
      $('ocrOutput').value = j.text || '';
      setStatus('ocrStatus', '完成 · ' + (j.elapsedMs || 0) + 'ms (' + (j.engine || 'winrt') + ')', 'ok');
    } catch (e) {
      setStatus('ocrStatus', '失败: ' + e.message, 'err');
    }
  }

  // ---- Presets ----
  async function loadPresets() {
    try {
      var j = await apiGet('/presets');
      var list = j.presets || [];
      var box = $('presetList');
      box.innerHTML = '';
      for (var i = 0; i < list.length; i++) {
        (function (p) {
          var div = document.createElement('div');
          div.className = 'preset-item';
          var left = document.createElement('div');
          left.innerHTML = '<span class="preset-title">' + p.name + '</span><span class="preset-tag">' + p.app.toUpperCase() + '</span>';
          var btn = document.createElement('button');
          btn.className = 'primary';
          btn.textContent = '运行';
          btn.onclick = function () { runPreset(p); };
          div.appendChild(left);
          div.appendChild(btn);
          box.appendChild(div);
        })(list[i]);
      }
    } catch (e) {
      setStatus('presetStatus', '加载技能包失败: ' + e.message, 'err');
    }
  }

  async function runPreset(p) {
    if (p.action === 'vision_table') {
      switchTab('vision');
      $('btnVisTable').click();
      return;
    }
    switchTab('ai');
    if (p.action === 'stream') {
      await runAiTask('custom', p.prompt);
    } else {
      await runAiTask(p.action, p.prompt);
    }
  }

  // ---- Settings ----
  async function loadConfig() {
    try {
      var c = await apiGet('/config');
      state.cfg = c;
      $('cfgProvider').value = c.provider || 'local';
      $('cfgIdleMin').value = c.idleUnloadMinutes || 5;
      $('cfgWpsExit').checked = c.autoUnloadOnWpsExit !== false;
      $('cfgPureMode').checked = c.pureMode !== false;
      $('cfgBaseUrl').value = (c.openai && c.openai.baseUrl) || '';
      $('cfgApiKey').value = (c.openai && c.openai.apiKey) || '';
      $('cfgModel').value = (c.openai && c.openai.model) || '';
      $('cfgVisionModel').value = (c.openai && c.openai.visionModel) || '';
      $('cfgLlamaExe').value = (c.local && c.local.llamaExe) || '';
      $('cfgModelPath').value = (c.local && c.local.modelPath) || '';
      $('cfgGpuLayers').value = (c.local && c.local.gpuLayers != null) ? c.local.gpuLayers : 99;
      $('cfgCtxSize').value = (c.local && c.local.ctxSize) || 4096;
    } catch (e) {
      setStatus('cfgStatus', '读取配置失败: ' + e.message, 'err');
    }
  }

  async function saveConfig() {
    var base = state.cfg || { port: 18080, local: { llamaPort: 8099, threads: 8 }, openai: {} };
    var next = {
      port: base.port || 18080,
      provider: $('cfgProvider').value,
      idleUnloadMinutes: Number($('cfgIdleMin').value) || 5,
      autoUnloadOnWpsExit: $('cfgWpsExit').checked,
      pureMode: $('cfgPureMode').checked,
      openai: {
        baseUrl: $('cfgBaseUrl').value.trim(),
        apiKey: $('cfgApiKey').value.trim(),
        model: $('cfgModel').value.trim(),
        visionModel: $('cfgVisionModel').value.trim()
      },
      local: {
        llamaPort: (base.local && base.local.llamaPort) || 8099,
        llamaExe: $('cfgLlamaExe').value.trim(),
        modelPath: $('cfgModelPath').value.trim(),
        gpuLayers: Number($('cfgGpuLayers').value) || 99,
        ctxSize: Number($('cfgCtxSize').value) || 4096,
        threads: (base.local && base.local.threads) || 8
      }
    };
    try {
      await apiPost('/config', next);
      state.cfg = next;
      setStatus('cfgStatus', '已保存并即时生效', 'ok');
      refreshHealth();
    } catch (e) {
      setStatus('cfgStatus', '保存失败: ' + e.message, 'err');
    }
  }

  // ---- Health & Tabs ----
  async function refreshHealth() {
    state.app = detectApp();
    $('appBadge').textContent = state.app.toUpperCase();
    try {
      var h = await fetch(BASE + '/health').then(function (r) { return r.json(); });
      $('svcDot').className = 'dot ok';
      $('modelBadge').textContent = h.provider + (h.llama ? ' · GPU就绪' : ' · 按需休眠');
    } catch (e) {
      $('svcDot').className = 'dot err';
      $('modelBadge').textContent = '服务未启动';
    }
  }

  function switchTab(name) {
    var tabs = document.querySelectorAll('.tab');
    for (var i = 0; i < tabs.length; i++) {
      tabs[i].classList.toggle('active', tabs[i].getAttribute('data-tab') === name);
    }
    var panels = document.querySelectorAll('.panel');
    for (var j = 0; j < panels.length; j++) {
      panels[j].classList.toggle('active', panels[j].id === 'tab-' + name);
    }
  }

  // ---- Bind Events ----
  document.querySelectorAll('.tab').forEach(function (t) {
    t.onclick = function () { switchTab(t.getAttribute('data-tab')); };
  });

  document.querySelectorAll('button[data-task]').forEach(function (b) {
    b.onclick = function () { runAiTask(b.getAttribute('data-task')); };
  });

  $('btnStop').onclick = function () { if (state.abortCtrl) state.abortCtrl.abort(); };
  $('btnReadSel').onclick = function () {
    var s = readSelection();
    if (s) $('aiInput').value = s;
    else setStatus('aiStatus', '当前未选中文字', 'err');
  };
  $('btnReadAll').onclick = function () {
    var s = readAllContext();
    if (s) $('aiInput').value = s;
    else setStatus('aiStatus', '未读取到内容', 'err');
  };
  $('btnClearChat').onclick = function () {
    state.chat = [];
    $('aiOutput').value = '';
    setStatus('aiStatus', '已开启新对话', '');
  };

  $('btnAddRef').onclick = async function () {
    var p = $('refPath').value.trim();
    if (!p) return;
    setStatus('aiStatus', '解析参考文档中...');
    try {
      var j = await apiPost('/refs/add', { path: p });
      state.refs = j.refs || [];
      renderRefs();
      $('refPath').value = '';
      setStatus('aiStatus', '已挂载参考文档', 'ok');
    } catch (e) {
      setStatus('aiStatus', '挂载失败: ' + e.message, 'err');
    }
  };
  $('btnClearRef').onclick = async function () {
    try {
      await apiPost('/refs/clear', {});
      state.refs = [];
      renderRefs();
      setStatus('aiStatus', '已清空参考文档', '');
    } catch (e) {}
  };

  $('btnApplyTrack').onclick = function () { applyWriterText($('aiOutput').value, 'track'); };
  $('btnApplyReplace').onclick = function () { applyWriterText($('aiOutput').value, 'replace'); };
  $('btnApplyInsert').onclick = function () { applyWriterText($('aiOutput').value, 'insert'); };
  $('btnApplyComments').onclick = function () { applyWriterComments(state.lastStructured); };
  $('btnApplyEt').onclick = function () { applyEtTable(state.lastStructured); };
  $('btnApplyWpp').onclick = function () { applyWppNotes(state.lastStructured); };
  $('btnCopyOut').onclick = function () {
    navigator.clipboard.writeText($('aiOutput').value || '');
    setStatus('aiStatus', '已复制', 'ok');
  };

  $('btnOcrClip').onclick = async function () {
    setStatus('ocrStatus', 'WinRT 原生识别中...');
    state.lastOcrStructured = null;
    try {
      var j = await apiPost('/ocrclip', {});
      $('ocrOutput').value = j.text || '';
      setStatus('ocrStatus', '完成 · ' + (j.elapsedMs || 0) + 'ms (' + (j.source || 'clipboard') + ')', 'ok');
    } catch (e) {
      setStatus('ocrStatus', '失败: ' + e.message, 'err');
    }
  };

  $('btnVisTable').onclick = async function () {
    setStatus('ocrStatus', '多模态解析表格中...');
    state.lastOcrStructured = null;
    try {
      var j = await apiPost('/vision', { mode: 'table' });
      state.lastOcrStructured = j.structured;
      $('ocrOutput').value = j.structured ? JSON.stringify(j.structured, null, 2) : (j.text || '');
      setStatus('ocrStatus', '表格解析完成 · ' + (j.backend || ''), 'ok');
    } catch (e) {
      setStatus('ocrStatus', '失败: ' + e.message, 'err');
    }
  };

  $('btnVisFormula').onclick = async function () {
    setStatus('ocrStatus', '多模态识别公式中...');
    try {
      var j = await apiPost('/vision', { mode: 'formula' });
      $('ocrOutput').value = j.text || '';
      setStatus('ocrStatus', 'LaTeX 识别完成 · ' + (j.backend || ''), 'ok');
    } catch (e) {
      setStatus('ocrStatus', '失败: ' + e.message, 'err');
    }
  };

  $('btnOcrPath').onclick = async function () {
    var p = $('imgPath').value.trim();
    if (!p) return;
    setStatus('ocrStatus', '识别中...');
    try {
      var j = await apiPost('/ocrpath', { path: p });
      $('ocrOutput').value = j.text || '';
      setStatus('ocrStatus', '完成 · ' + (j.elapsedMs || 0) + 'ms', 'ok');
    } catch (e) {
      setStatus('ocrStatus', '失败: ' + e.message, 'err');
    }
  };

  var dz = $('dropZone');
  dz.onclick = function () { $('fileInput').click(); };
  $('fileInput').onchange = function (e) { if (e.target.files[0]) ocrUploadFile(e.target.files[0]); };
  dz.ondragover = function (e) { e.preventDefault(); dz.classList.add('over'); };
  dz.ondragleave = function () { dz.classList.remove('over'); };
  dz.ondrop = function (e) {
    e.preventDefault();
    dz.classList.remove('over');
    if (e.dataTransfer.files[0]) ocrUploadFile(e.dataTransfer.files[0]);
  };
  document.addEventListener('paste', function (e) {
    var items = (e.clipboardData || {}).items || [];
    for (var i = 0; i < items.length; i++) {
      if (items[i].type && items[i].type.indexOf('image/') === 0) {
        ocrUploadFile(items[i].getAsFile());
        break;
      }
    }
  });

  $('btnOcrInsert').onclick = function () {
    var txt = $('ocrOutput').value;
    if (!txt) return;
    try {
      window.Application.Selection.TypeText(txt);
      setStatus('ocrStatus', '已插入光标处', 'ok');
    } catch (e) {
      setStatus('ocrStatus', '插入失败: ' + e.message, 'err');
    }
  };
  $('btnOcrTableInsert').onclick = function () { insertNativeTable(state.lastOcrStructured, 'ocrStatus'); };
  $('btnOcrProofread').onclick = async function () {
    var txt = $('ocrOutput').value.trim();
    if (!txt) return;
    setStatus('ocrStatus', 'AI 校对中...');
    try {
      var j = await apiPost('/ai', { task: 'proofread', text: txt });
      $('ocrOutput').value = j.text || txt;
      setStatus('ocrStatus', '校对完成 · ' + (j.backend || ''), 'ok');
    } catch (e) {
      setStatus('ocrStatus', '校对失败: ' + e.message, 'err');
    }
  };
  $('btnOcrCopy').onclick = function () {
    navigator.clipboard.writeText($('ocrOutput').value || '');
    setStatus('ocrStatus', '已复制', 'ok');
  };

  $('btnUnloadTop').onclick = async function () {
    try {
      await apiPost('/unload', {});
      refreshHealth();
      setStatus('aiStatus', '已释放本地模型显存', 'ok');
    } catch (e) {
      setStatus('aiStatus', '释放失败: ' + e.message, 'err');
    }
  };

  $('btnSaveCfg').onclick = saveConfig;
  $('btnReloadCfg').onclick = loadConfig;
  $('btnTestAi').onclick = async function () {
    setStatus('cfgStatus', '正在测试连通性...');
    try {
      var j = await apiPost('/test-ai', {});
      setStatus('cfgStatus', '连通成功 · ' + j.latencyMs + 'ms · ' + j.backend, 'ok');
      refreshHealth();
    } catch (e) {
      setStatus('cfgStatus', '测试失败: ' + e.message, 'err');
    }
  };

  async function refreshPurifyStatus() {
    try {
      var st = await apiGet('/purify/status');
      var parts = [];
      parts.push(st.telemetryDisabled ? '遥测已关' : '遥测开启');
      parts.push(st.docerMallDisabled ? '推广已关' : '推广开启');
      parts.push('离线规则 ' + (st.firewallRules || 0) + ' 条');
      parts.push('伴生进程 ' + (st.runningBloatProcs || 0));
      setStatus('purifyStatus', parts.join(' · '), st.firewallRules > 0 ? 'ok' : '');
    } catch (e) {}
  }

  $('btnPurifyApply').onclick = async function () {
    setStatus('purifyStatus', '正在应用洁净 WPS...');
    try {
      var j = await apiPost('/purify/apply', { blockOutbound: true });
      var msg = '已生效（清理进程 ' + (j.killedBloatProcs || 0) + '，离线规则 ' + (j.firewallRulesAdded || 0) + '）';
      if (j.firewallNeedsAdmin) msg += ' · 需管理员权限写入防火墙';
      setStatus('purifyStatus', msg, 'ok');
      refreshPurifyStatus();
    } catch (e) {
      setStatus('purifyStatus', '失败: ' + e.message, 'err');
    }
  };
  $('btnPurifyRestore').onclick = async function () {
    setStatus('purifyStatus', '正在恢复...');
    try {
      await apiPost('/purify/restore', {});
      setStatus('purifyStatus', '已恢复 WPS 默认联网与推广设置', 'ok');
      refreshPurifyStatus();
    } catch (e) {
      setStatus('purifyStatus', '恢复失败: ' + e.message, 'err');
    }
  };

  refreshHealth();
  loadPresets();
  loadRefs();
  loadConfig();
  refreshPurifyStatus();
  setInterval(refreshHealth, 8000);
})();
