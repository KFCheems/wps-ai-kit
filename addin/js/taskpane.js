(function () {
  var BASE = 'http' + '://127.0.0.1:18080';
  var state = {
    app: 'wps',
    chat: [],
    refs: [],
    liveTarget: null,     // { app, kind, text, start, end, inTable, label }
    lockedTarget: null,   // snapshot captured at execution start
    sourceText: '',
    lastStructured: null,
    lastOcrStructured: null,
    abortCtrl: null,
    cfg: null,
    viewMode: 'diff',
    manualMode: false,
    useFullNext: false
  };

  function $(id) { return document.getElementById(id); }
  function getToken() { return window.WPS_AI_TOKEN || ''; }

  function cleanWpsText(raw) {
    return String(raw || '').replace(/\u0007/g, '').replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
  }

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

  function updateAppVisibility() {
    var kind = state.app;
    $('appBadge').textContent = kind.toUpperCase();
    document.querySelectorAll('[data-app]').forEach(function (el) {
      var a = el.getAttribute('data-app');
      el.style.display = (a === 'all' || a === kind) ? '' : 'none';
    });
  }

  function setStatus(id, msg, kind) {
    var el = $(id);
    if (!el) return;
    el.textContent = msg || '';
    el.className = 'status' + (kind ? (' ' + kind) : '');
  }

  async function apiGet(path) {
    var r = await fetch(BASE + path, { headers: { 'X-WPS-Token': getToken() } });
    var j = await r.json();
    if (!r.ok || j.error) throw new Error(j.error || ('HTTP ' + r.status));
    return j;
  }

  async function apiPost(path, payload) {
    var r = await fetch(BASE + path, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'X-WPS-Token': getToken() },
      body: JSON.stringify(payload || {})
    });
    var j = await r.json();
    if (!r.ok || j.error) throw new Error(j.error || ('HTTP ' + r.status));
    return j;
  }

  // ---- Real-Time Live Selection Sensor (350ms) ----
  function captureLiveTarget(forceFull) {
    var app = window.Application;
    state.app = detectApp();
    updateAppVisibility();
    if (!app) return null;

    try {
      if (state.app === 'wps' && app.ActiveDocument) {
        var doc = app.ActiveDocument;
        if (forceFull) {
          var fullTxt = cleanWpsText(doc.Content.Text).slice(0, 12000);
          return fullTxt ? { app: 'wps', kind: 'full', text: fullTxt, start: 0, end: doc.Content.End, inTable: false, label: '全文 · ' + fullTxt.length + ' 字' } : null;
        }
        var sel = app.Selection;
        if (sel) {
          var inTable = false;
          try { inTable = !!sel.Information(12); } catch (e) {}
          var selTxt = cleanWpsText(sel.Text);
          if (selTxt) {
            return {
              app: 'wps',
              kind: 'selection',
              text: selTxt,
              start: sel.Range.Start,
              end: sel.Range.End,
              inTable: inTable,
              label: (inTable ? '表格选区 · ' : '已选中 · ') + selTxt.length + ' 字'
            };
          }
          // Smart fallback: paragraph at cursor
          try {
            var pRng = sel.Paragraphs.Item(1).Range;
            var pTxt = cleanWpsText(pRng.Text);
            if (pTxt) {
              var endPos = pRng.End > pRng.Start ? pRng.End - 1 : pRng.End;
              return {
                app: 'wps',
                kind: 'paragraph',
                text: pTxt,
                start: pRng.Start,
                end: endPos,
                inTable: inTable,
                label: '当前段落 · ' + pTxt.length + ' 字'
              };
            }
          } catch (e) {}
        }
      }

      if (state.app === 'et' && app.ActiveSheet) {
        var rng = forceFull ? app.ActiveSheet.UsedRange : (app.Selection || app.ActiveSheet.UsedRange);
        var vals = rng ? rng.Value2 : null;
        var addr = '';
        try { addr = rng.Address(false, false); } catch (e) {}
        var serialized = Array.isArray(vals) ? JSON.stringify(vals.slice(0, 80)) : (vals != null ? String(vals) : '');
        if (serialized) {
          return { app: 'et', kind: 'et_range', text: serialized, label: '表格区域 · ' + (addr || '已选') };
        }
      }

      if (state.app === 'wpp' && app.ActivePresentation) {
        if (!forceFull && app.ActiveWindow && app.ActiveWindow.Selection && app.ActiveWindow.Selection.TextRange) {
          var tr = cleanWpsText(app.ActiveWindow.Selection.TextRange.Text);
          if (tr) return { app: 'wpp', kind: 'wpp_sel', text: tr, label: '幻灯片选区 · ' + tr.length + ' 字' };
        }
        var slides = app.ActivePresentation.Slides;
        var arr = [];
        for (var i = 1; i <= slides.Count; i++) {
          var sl = slides.Item(i);
          var parts = [];
          for (var j = 1; j <= sl.Shapes.Count; j++) {
            try {
              var sh = sl.Shapes.Item(j);
              if (sh.HasTextFrame && sh.TextFrame.HasText) {
                var t = cleanWpsText(sh.TextFrame.TextRange.Text);
                if (t) parts.push(t);
              }
            } catch (e) {}
          }
          arr.push({ index: i, text: parts.join(' | ') });
        }
        if (arr.length) {
          return { app: 'wpp', kind: 'wpp_all', text: JSON.stringify(arr), label: '全套 PPT · ' + arr.length + ' 页' };
        }
      }
    } catch (e) {}
    return null;
  }

  function pollSelection() {
    if (state.manualMode) return;
    var t = captureLiveTarget(state.useFullNext);
    if (t) {
      state.liveTarget = t;
      $('selPill').textContent = t.label;
      $('selPill').className = 'sel-pill';
      $('selPreview').textContent = t.text.slice(0, 180);
    } else if (!state.liveTarget) {
      $('selPill').textContent = '在正文选中文字即可直接处理';
      $('selPill').className = 'sel-pill empty';
      $('selPreview').textContent = '';
    }
  }

  function getDocOutline() {
    try {
      var app = window.Application;
      if (state.app === 'wps' && app && app.ActiveDocument) {
        var paras = app.ActiveDocument.Paragraphs;
        var lines = [];
        var maxP = Math.min(paras.Count, 120);
        for (var i = 1; i <= maxP; i++) {
          var t = cleanWpsText(paras.Item(i).Range.Text);
          if (t && t.length <= 60) lines.push(t);
          if (lines.join('\n').length > 1400) break;
        }
        return lines.join('\n');
      }
    } catch (e) {}
    return '';
  }

  // ---- Lightweight Token Diff Renderer ----
  function escapeHtml(s) {
    return String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }

  function tokenize(s) {
    return String(s || '').match(/[\u4e00-\u9fa5]|[A-Za-z0-9_]+|\s+|[^\s\u4e00-\u9fa5A-Za-z0-9_]/g) || [];
  }

  function renderDiff(oldStr, newStr) {
    var box = $('diffView');
    if (!oldStr || !newStr) {
      box.textContent = newStr || '';
      return;
    }
    var a = tokenize(oldStr);
    var b = tokenize(newStr);
    if (a.length * b.length > 160000) {
      box.textContent = newStr;
      return;
    }
    var n = a.length, m = b.length;
    var dp = new Array(n + 1);
    for (var i = 0; i <= n; i++) dp[i] = new Uint16Array(m + 1);
    for (var i2 = n - 1; i2 >= 0; i2--) {
      for (var j2 = m - 1; j2 >= 0; j2--) {
        if (a[i2] === b[j2]) dp[i2][j2] = dp[i2 + 1][j2 + 1] + 1;
        else dp[i2][j2] = dp[i2 + 1][j2] >= dp[i2][j2 + 1] ? dp[i2 + 1][j2] : dp[i2][j2 + 1];
      }
    }
    var html = [];
    var x = 0, y = 0;
    while (x < n && y < m) {
      if (a[x] === b[y]) {
        html.push(escapeHtml(a[x]));
        x++; y++;
      } else if (dp[x + 1][y] >= dp[x][y + 1]) {
        var del = '';
        while (x < n && (y >= m || (a[x] !== b[y] && dp[x + 1][y] >= dp[x][y + 1]))) { del += a[x++]; }
        html.push('<span class="diff-del">' + escapeHtml(del) + '</span>');
      } else {
        var add = '';
        while (y < m && (x >= n || (a[x] !== b[y] && dp[x][y + 1] > dp[x + 1][y]))) { add += b[y++]; }
        html.push('<span class="diff-add">' + escapeHtml(add) + '</span>');
      }
    }
    if (x < n) html.push('<span class="diff-del">' + escapeHtml(a.slice(x).join('')) + '</span>');
    if (y < m) html.push('<span class="diff-add">' + escapeHtml(b.slice(y).join('')) + '</span>');
    box.innerHTML = html.join('');
  }

  function syncOutputView() {
    var isReview = Array.isArray(state.lastStructured) && state.lastStructured.length > 0 && state.lastStructured[0] && state.lastStructured[0].issue;
    if (isReview) {
      $('reviewView').style.display = 'flex';
      $('diffView').style.display = 'none';
      $('aiOutput').style.display = 'none';
      return;
    }
    $('reviewView').style.display = 'none';
    if (state.viewMode === 'diff') {
      $('diffView').style.display = 'block';
      $('aiOutput').style.display = 'none';
      $('btnViewDiff').classList.add('primary');
      $('btnViewEdit').classList.remove('primary');
      renderDiff(state.sourceText, $('aiOutput').value);
    } else {
      $('diffView').style.display = 'none';
      $('aiOutput').style.display = 'block';
      $('btnViewEdit').classList.add('primary');
      $('btnViewDiff').classList.remove('primary');
    }
  }

  function renderReviewCards(items) {
    var box = $('reviewView');
    box.innerHTML = '';
    for (var i = 0; i < items.length; i++) {
      (function (it) {
        var div = document.createElement('div');
        div.className = 'review-item';
        div.innerHTML =
          '<div class="review-quote">「' + escapeHtml(it.quote || '定位片段') + '」</div>' +
          '<div class="review-issue">' + escapeHtml(it.issue || '') + '</div>' +
          '<div class="review-sugg">建议：' + escapeHtml(it.suggestion || '') + '</div>';
        div.onclick = function () {
          try {
            var doc = window.Application && window.Application.ActiveDocument;
            if (!doc || !it.quote) return;
            var rng = doc.Content.Duplicate;
            rng.Find.ClearFormatting();
            rng.Find.Text = String(it.quote);
            if (rng.Find.Execute()) rng.Select();
          } catch (e) {}
        };
        box.appendChild(div);
      })(items[i]);
    }
  }

  // ---- Writeback Bridges (Range-Safe!) ----
  function captureStyleDna(rng) {
    var dna = {};
    try {
      dna.name = rng.Font.Name;
      dna.nameFE = rng.Font.NameFarEast;
      dna.size = rng.Font.Size;
      dna.bold = rng.Font.Bold;
      dna.color = rng.Font.Color;
    } catch (e) {}
    return dna;
  }

  function applyStyleDna(rng, dna) {
    if (!dna) return;
    try {
      if (dna.name) rng.Font.Name = dna.name;
      if (dna.nameFE) rng.Font.NameFarEast = dna.nameFE;
      if (dna.size) rng.Font.Size = dna.size;
      if (dna.bold != null) rng.Font.Bold = dna.bold;
      if (dna.color != null) rng.Font.Color = dna.color;
    } catch (e) {}
  }

  function applyWriterText(text, mode) {
    var app = window.Application;
    var doc = app && app.ActiveDocument;
    if (!doc) { setStatus('aiStatus', '未检测到 WPS 文字文档', 'err'); return; }
    var tgt = state.lockedTarget || state.liveTarget;
    var dna = null;
    try {
      var origRng = (tgt && tgt.start != null && tgt.end != null) ? doc.Range(tgt.start, tgt.end) : app.Selection.Range;
      dna = captureStyleDna(origRng);
    } catch (e) {}
    var guard = (window.DocGuard && window.DocGuard.inspectWriterProtection)
      ? window.DocGuard.inspectWriterProtection(doc)
      : { code: -1, mode: 'none', writable: true, reason: '' };
    if (guard.mode === 'comments_only') {
      setStatus('aiStatus', guard.reason + '（请点击“复制”手动粘贴）', 'err');
      return;
    }
    var prevTrack = false;
    if (mode === 'track' && guard.mode !== 'revisions_only') {
      try { prevTrack = !!doc.TrackRevisions; doc.TrackRevisions = true; } catch (e) {}
    }
    try {
      var doWrite = function () {
        var out = (tgt && tgt.inTable) ? String(text || '').replace(/[\r\n]+$/, '') : String(text || '');
        if (mode === 'insert') {
          if (tgt && tgt.end != null) {
            var insRng = doc.Range(tgt.end, tgt.end);
            insRng.InsertAfter('\n' + out);
          } else {
            doc.Content.InsertAfter('\n' + out);
          }
        } else if (tgt && tgt.start != null && tgt.end != null && tgt.kind !== 'full') {
          var rng = doc.Range(tgt.start, tgt.end);
          rng.Text = out;
          applyStyleDna(doc.Range(tgt.start, tgt.start + out.length), dna);
          state.lockedTarget = { app: 'wps', kind: tgt.kind, text: out, start: tgt.start, end: tgt.start + out.length, inTable: tgt.inTable, label: tgt.label };
        } else if (app.Selection) {
          app.Selection.Text = out;
        }
      };
      if (window.DocGuard && window.DocGuard.withUndoRecord) {
        window.DocGuard.withUndoRecord(mode === 'track' ? '修订写回' : '写入文档', doWrite);
      } else {
        doWrite();
      }
      setStatus('aiStatus', mode === 'track' ? '已按修订模式原位写回（可一次 Ctrl+Z 撤销）' : '已写入文档', 'ok');
    } catch (e) {
      var errMsg = (e && e.message) ? String(e.message) : String(e);
      if (guard.code !== -1 || /protect|lock|read.?only|受保护|受限/i.test(errMsg)) {
        setStatus('aiStatus', (guard.reason || '当前选区位于文档受保护区域，无法直接改写') + '（请点击“复制”手动粘贴）', 'err');
      } else {
        setStatus('aiStatus', '写入失败: ' + errMsg, 'err');
      }
    } finally {
      if (mode === 'track' && guard.mode !== 'revisions_only') {
        try { doc.TrackRevisions = prevTrack; } catch (e) {}
      }
    }
  }

  function applyWriterComments(items) {
    var app = window.Application;
    var doc = app && app.ActiveDocument;
    if (!doc || !Array.isArray(items) || !items.length) return 0;
    var tgt = state.lockedTarget || state.liveTarget;
    var added = 0;
    for (var i = 0; i < items.length; i++) {
      var it = items[i] || {};
      var quote = String(it.quote || '').trim();
      var note = '【' + (it.issue || '审阅意见') + '】\n建议：' + (it.suggestion || '');
      try {
        var rng = (tgt && tgt.start != null && tgt.end != null) ? doc.Range(tgt.start, tgt.end) : doc.Content.Duplicate;
        var found = false;
        if (quote) {
          rng.Find.ClearFormatting();
          rng.Find.Text = quote;
          found = !!rng.Find.Execute();
        }
        if (found) {
          doc.Comments.Add(rng, note);
          added++;
        } else {
          var fb = (tgt && tgt.start != null && tgt.end != null) ? doc.Range(tgt.start, tgt.end) : app.Selection.Range;
          doc.Comments.Add(fb, (quote ? ('「' + quote + '」 ') : '') + note);
          added++;
        }
      } catch (e) {}
    }
    return added;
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

  // ---- Selection-First Execution ----
  async function runAiTask(task, overridePrompt) {
    var input = '';
    if (state.manualMode && $('manualInput').value.trim()) {
      input = $('manualInput').value.trim();
      state.lockedTarget = null;
    } else {
      var fresh = captureLiveTarget(state.useFullNext || task === 'wpp_notes');
      state.useFullNext = false;
      $('btnUseFull').classList.remove('primary');
      var tgt = fresh || state.liveTarget;
      if (tgt && tgt.text) {
        state.liveTarget = tgt;
        state.lockedTarget = tgt;
        input = tgt.text;
        $('selPill').textContent = tgt.label;
        $('selPill').className = 'sel-pill';
        $('selPreview').textContent = tgt.text.slice(0, 180);
      }
    }

    if (!input) {
      setStatus('aiStatus', '请先在正文选中文字（或将光标放入段落中）', 'err');
      return;
    }

    state.sourceText = input;
    state.lastStructured = null;
    $('aiOutput').value = '';
    $('diffView').textContent = '';
    $('reviewView').innerHTML = '';
    $('deltaBadge').style.display = 'none';

    var payload = {
      task: task,
      text: input,
      lang: 'auto',
      prompt: overridePrompt != null ? overridePrompt : $('customPrompt').value.trim(),
      docOutline: $('chkOutline').checked ? getDocOutline() : '',
      useRefs: state.refs.length > 0
    };

    var isStructured = (task === 'review' || task === 'et_table' || task === 'wpp_notes');
    if (isStructured) {
      setStatus('aiStatus', '正在分析选中内容...');
      try {
        var res = await apiPost('/ai', payload);
        state.lastStructured = res.structured;
        if (task === 'review' && Array.isArray(res.structured) && res.structured.length) {
          renderReviewCards(res.structured);
          var n = applyWriterComments(res.structured);
          syncOutputView();
          setStatus('aiStatus', '已自动写入 ' + n + ' 条原生批注（点击卡片可定位）', 'ok');
        } else {
          $('aiOutput').value = res.structured ? JSON.stringify(res.structured, null, 2) : (res.text || '');
          state.viewMode = 'edit';
          syncOutputView();
          setStatus('aiStatus', '完成 · ' + (res.backend || ''), 'ok');
        }
      } catch (e) {
        setStatus('aiStatus', '失败: ' + e.message, 'err');
      }
      return;
    }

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
        headers: { 'Content-Type': 'application/json', 'X-WPS-Token': getToken() },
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
              if (state.viewMode === 'diff') {
                $('diffView').textContent = full;
                $('diffView').scrollTop = $('diffView').scrollHeight;
              } else {
                $('aiOutput').scrollTop = $('aiOutput').scrollHeight;
              }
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
      syncOutputView();
      var diffLen = full.length - input.length;
      $('deltaBadge').textContent = input.length + ' → ' + full.length + ' 字 (' + (diffLen >= 0 ? '+' : '') + diffLen + ')';
      $('deltaBadge').style.display = 'inline-flex';

      if ($('chkAutoApply').checked && full && state.app === 'wps') {
        applyWriterText(full, 'track');
      } else {
        setStatus('aiStatus', '完成 · ' + backend, 'ok');
      }
    } catch (e) {
      if (e.name === 'AbortError') setStatus('aiStatus', '已中止', '');
      else setStatus('aiStatus', '失败: ' + e.message, 'err');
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
          btn.onclick = function () {
            if (p.action === 'vision_table') { switchTab('vision'); $('btnVisTable').click(); return; }
            switchTab('ai');
            runAiTask(p.action === 'stream' ? 'custom' : p.action, p.prompt);
          };
          div.appendChild(left);
          div.appendChild(btn);
          box.appendChild(div);
        })(list[i]);
      }
    } catch (e) {
      setStatus('presetStatus', '加载技能包失败: ' + e.message, 'err');
    }
  }

  // ---- Settings & Pure Mode ----
  async function loadConfig() {
    try {
      var c = await apiGet('/config');
      state.cfg = c;
      $('cfgProvider').value = c.provider || 'local';
      $('cfgIdleMin').value = c.idleUnloadMinutes || 5;
      $('cfgAutoExit').checked = c.autoExitWithWps !== false;
      $('cfgPureMode').checked = c.pureMode !== false;
      $('cfgPrivacyMask').checked = c.privacyMask !== false;
      $('cfgPrivacyTerms').value = Array.isArray(c.privacyTerms) ? c.privacyTerms.join(', ') : '';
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
      autoUnloadOnWpsExit: $('cfgAutoExit').checked,
      autoExitWithWps: $('cfgAutoExit').checked,
      pureMode: $('cfgPureMode').checked,
      privacyMask: $('cfgPrivacyMask').checked,
      privacyTerms: $('cfgPrivacyTerms').value.split(/[,，]/).map(function (s) { return s.trim(); }).filter(Boolean),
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

  async function refreshPurifyStatus() {
    try {
      var st = await apiGet('/purify/status');
      var parts = [];
      parts.push(st.telemetryDisabled ? '遥测已关' : '遥测开启');
      parts.push(st.docerMallDisabled ? '推广已关' : '推广开启');
      parts.push('伴生进程 ' + (st.runningBloatProcs || 0));
      setStatus('purifyStatus', parts.join(' · '), st.telemetryDisabled ? 'ok' : '');
    } catch (e) {}
  }

  async function refreshHealth() {
    state.app = detectApp();
    updateAppVisibility();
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
    document.querySelectorAll('.tab').forEach(function (t) {
      t.classList.toggle('active', t.getAttribute('data-tab') === name);
    });
    document.querySelectorAll('.panel').forEach(function (p) {
      p.classList.toggle('active', p.id === 'tab-' + name);
    });
  }

  // ---- Bind Events ----
  document.querySelectorAll('.tab').forEach(function (t) {
    t.onclick = function () { switchTab(t.getAttribute('data-tab')); };
  });

  document.querySelectorAll('button[data-task]').forEach(function (b) {
    b.onclick = function () { runAiTask(b.getAttribute('data-task')); };
  });

  $('btnRunCmd').onclick = function () {
    var cmd = $('customPrompt').value.trim();
    runAiTask(cmd ? 'custom' : 'polish', cmd);
  };
  $('customPrompt').addEventListener('keydown', function (e) {
    if (e.key === 'Enter') {
      e.preventDefault();
      $('btnRunCmd').click();
    }
  });

  $('btnStop').onclick = function () { if (state.abortCtrl) state.abortCtrl.abort(); };
  $('btnToggleManual').onclick = function () {
    state.manualMode = !state.manualMode;
    $('manualInput').style.display = state.manualMode ? 'block' : 'none';
    $('btnToggleManual').classList.toggle('primary', state.manualMode);
    if (state.manualMode) {
      $('selPill').textContent = '手动输入模式';
      $('manualInput').focus();
    } else {
      pollSelection();
    }
  };
  $('btnUseFull').onclick = function () {
    state.useFullNext = !state.useFullNext;
    $('btnUseFull').classList.toggle('primary', state.useFullNext);
    pollSelection();
  };
  $('btnClearChat').onclick = function () {
    state.chat = [];
    $('aiOutput').value = '';
    $('diffView').textContent = '';
    $('reviewView').innerHTML = '';
    $('deltaBadge').style.display = 'none';
    setStatus('aiStatus', '', '');
  };

  $('btnViewDiff').onclick = function () { state.viewMode = 'diff'; syncOutputView(); };
  $('btnViewEdit').onclick = function () { state.viewMode = 'edit'; syncOutputView(); };

  $('btnApplyTrack').onclick = function () { applyWriterText($('aiOutput').value, 'track'); };
  $('btnApplyReplace').onclick = function () { applyWriterText($('aiOutput').value, 'replace'); };
  $('btnApplyInsert').onclick = function () { applyWriterText($('aiOutput').value, 'insert'); };
  $('btnApplyEt').onclick = function () { applyEtTable(state.lastStructured); };
  $('btnApplyWpp').onclick = function () { applyWppNotes(state.lastStructured); };
  $('btnUndo').onclick = function () {
    try {
      var doc = window.Application && window.Application.ActiveDocument;
      if (doc) { doc.Undo(1); setStatus('aiStatus', '已撤销上次写入', 'ok'); }
    } catch (e) {
      setStatus('aiStatus', '请直接在文档中按 Ctrl+Z 撤销', '');
    }
  };
  $('btnCopyOut').onclick = function () {
    navigator.clipboard.writeText($('aiOutput').value || '');
    setStatus('aiStatus', '已复制', 'ok');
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
    } catch (e) { setStatus('aiStatus', '挂载失败: ' + e.message, 'err'); }
  };
  $('btnClearRef').onclick = async function () {
    try { await apiPost('/refs/clear', {}); state.refs = []; renderRefs(); } catch (e) {}
  };

  $('btnOcrClip').onclick = async function () {
    setStatus('ocrStatus', 'WinRT 原生识别中...');
    state.lastOcrStructured = null;
    try {
      var j = await apiPost('/ocrclip', {});
      $('ocrOutput').value = j.text || '';
      setStatus('ocrStatus', '完成 · ' + (j.elapsedMs || 0) + 'ms', 'ok');
    } catch (e) { setStatus('ocrStatus', '失败: ' + e.message, 'err'); }
  };
  $('btnVisTable').onclick = async function () {
    setStatus('ocrStatus', '多模态解析表格中...');
    state.lastOcrStructured = null;
    try {
      var j = await apiPost('/vision', { mode: 'table' });
      state.lastOcrStructured = j.structured;
      $('ocrOutput').value = j.structured ? JSON.stringify(j.structured, null, 2) : (j.text || '');
      setStatus('ocrStatus', '表格解析完成 · ' + (j.backend || ''), 'ok');
    } catch (e) { setStatus('ocrStatus', '失败: ' + e.message, 'err'); }
  };
  $('btnVisFormula').onclick = async function () {
    setStatus('ocrStatus', '多模态识别公式中...');
    try {
      var j = await apiPost('/vision', { mode: 'formula' });
      $('ocrOutput').value = j.text || '';
      setStatus('ocrStatus', 'LaTeX 识别完成 · ' + (j.backend || ''), 'ok');
    } catch (e) { setStatus('ocrStatus', '失败: ' + e.message, 'err'); }
  };
  $('btnOcrPath').onclick = async function () {
    var p = $('imgPath').value.trim();
    if (!p) return;
    setStatus('ocrStatus', '识别中...');
    try {
      var j = await apiPost('/ocrpath', { path: p });
      $('ocrOutput').value = j.text || '';
      setStatus('ocrStatus', '完成 · ' + (j.elapsedMs || 0) + 'ms', 'ok');
    } catch (e) { setStatus('ocrStatus', '失败: ' + e.message, 'err'); }
  };

  var dz = $('dropZone');
  dz.onclick = function () { $('fileInput').click(); };
  $('fileInput').onchange = function (e) { if (e.target.files[0]) ocrUploadFile(e.target.files[0]); };
  dz.ondragover = function (e) { e.preventDefault(); dz.classList.add('over'); };
  dz.ondragleave = function () { dz.classList.remove('over'); };
  dz.ondrop = function (e) { e.preventDefault(); dz.classList.remove('over'); if (e.dataTransfer.files[0]) ocrUploadFile(e.dataTransfer.files[0]); };
  document.addEventListener('paste', function (e) {
    var items = (e.clipboardData || {}).items || [];
    for (var i = 0; i < items.length; i++) {
      if (items[i].type && items[i].type.indexOf('image/') === 0) { ocrUploadFile(items[i].getAsFile()); break; }
    }
  });

  $('btnOcrInsert').onclick = function () {
    var txt = $('ocrOutput').value;
    if (!txt) return;
    try { window.Application.Selection.TypeText(txt); setStatus('ocrStatus', '已插入光标处', 'ok'); }
    catch (e) { setStatus('ocrStatus', '插入失败: ' + e.message, 'err'); }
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
    } catch (e) { setStatus('ocrStatus', '校对失败: ' + e.message, 'err'); }
  };
  $('btnOcrCopy').onclick = function () { navigator.clipboard.writeText($('ocrOutput').value || ''); setStatus('ocrStatus', '已复制', 'ok'); };

  $('btnUnloadTop').onclick = async function () {
    try { await apiPost('/unload', {}); refreshHealth(); setStatus('aiStatus', '已释放显存', 'ok'); }
    catch (e) { setStatus('aiStatus', '释放失败: ' + e.message, 'err'); }
  };
  $('btnSaveCfg').onclick = saveConfig;
  $('btnReloadCfg').onclick = loadConfig;
  $('btnTestAi').onclick = async function () {
    setStatus('cfgStatus', '正在测试连通性...');
    try {
      var j = await apiPost('/test-ai', {});
      setStatus('cfgStatus', '连通成功 · ' + j.latencyMs + 'ms · ' + j.backend, 'ok');
      refreshHealth();
    } catch (e) { setStatus('cfgStatus', '测试失败: ' + e.message, 'err'); }
  };
  $('btnPurifyApply').onclick = async function () {
    setStatus('purifyStatus', '正在应用洁净 WPS...');
    try {
      var j = await apiPost('/purify/apply', { blockOutbound: true });
      setStatus('purifyStatus', '已生效（清理进程 ' + (j.killedBloatProcs || 0) + '）', 'ok');
      refreshPurifyStatus();
    } catch (e) { setStatus('purifyStatus', '失败: ' + e.message, 'err'); }
  };
  $('btnPurifyRestore').onclick = async function () {
    try { await apiPost('/purify/restore', {}); setStatus('purifyStatus', '已恢复默认', 'ok'); refreshPurifyStatus(); }
    catch (e) { setStatus('purifyStatus', '恢复失败: ' + e.message, 'err'); }
  };

  // ---- v3.0 Deterministic Audit & Project Workspace ----
  var lastAuditIssues = [];

  function extractAllWordTables() {
    var tablesOut = [];
    try {
      var doc = window.Application && window.Application.ActiveDocument;
      if (!doc || !doc.Tables) return tablesOut;
      var tCount = Math.min(doc.Tables.Count, 30);
      for (var t = 1; t <= tCount; t++) {
        var tbl = doc.Tables.Item(t);
        var rows = [];
        var rCount = Math.min(tbl.Rows.Count, 120);
        var cCount = Math.min(tbl.Columns.Count, 16);
        for (var r = 1; r <= rCount; r++) {
          var rowVals = [];
          for (var c = 1; c <= cCount; c++) {
            try { rowVals.push(cleanWpsText(tbl.Cell(r, c).Range.Text)); }
            catch (e) { rowVals.push(''); }
          }
          rows.push(rowVals);
        }
        tablesOut.push(rows);
      }
    } catch (e) {}
    return tablesOut;
  }

  function jumpToQuote(q) {
    try {
      var doc = window.Application && window.Application.ActiveDocument;
      if (!doc || !q) return;
      var rng = doc.Content.Duplicate;
      rng.Find.ClearFormatting();
      rng.Find.Text = String(q);
      if (rng.Find.Execute()) rng.Select();
    } catch (e) {}
  }

  $('btnRunAudit').onclick = async function () {
    var doc = window.Application && window.Application.ActiveDocument;
    if (!doc) { setStatus('auditStatus', '未检测到活动 WPS 文字文档', 'err'); return; }
    setStatus('auditStatus', 'Rust 确定性扫描中...');
    try {
      var text = cleanWpsText(doc.Content.Text);
      var tables = extractAllWordTables();
      var res = await apiPost('/audit', { text: text, tables: tables });
      lastAuditIssues = res.issues || [];
      var box = $('auditList');
      box.innerHTML = '';
      for (var i = 0; i < lastAuditIssues.length; i++) {
        (function (it) {
          var div = document.createElement('div');
          div.className = 'review-item';
          if (it.severity === 'error') {
            div.style.borderColor = '#fca5a5';
            div.style.background = '#fef2f2';
          }
          div.innerHTML =
            '<div class="review-quote">[' + (it.severity === 'error' ? '错误' : '提醒') + '] 「' + escapeHtml(it.quote || it.category) + '」</div>' +
            '<div class="review-issue">' + escapeHtml(it.message) + '</div>' +
            '<div class="review-sugg">建议：' + escapeHtml(it.suggestion) + '</div>';
          div.onclick = function () { jumpToQuote(it.quote); };
          box.appendChild(div);
        })(lastAuditIssues[i]);
      }
      setStatus('auditStatus', '扫描 ' + (res.tableCount || 0) + ' 个表格：发现 ' + (res.errorCount || 0) + ' 处数值/结构错误，' + (res.warnCount || 0) + ' 处规范提醒', (res.errorCount || 0) > 0 ? 'err' : 'ok');
    } catch (e) {
      setStatus('auditStatus', '体检失败: ' + e.message, 'err');
    }
  };

  $('btnAuditComment').onclick = function () {
    if (!lastAuditIssues.length) { setStatus('auditStatus', '请先运行体检', 'err'); return; }
    var mapped = lastAuditIssues.map(function (it) {
      return { quote: it.quote, issue: it.message, suggestion: it.suggestion };
    });
    var n = applyWriterComments(mapped);
    setStatus('auditStatus', '已写入 ' + n + ' 条体检批注', 'ok');
  };

  $('btnFixPunct').onclick = function () {
    try {
      var doc = window.Application && window.Application.ActiveDocument;
      if (!doc) return;
      var pairs = [['。。', '。'], ['，，', '，'], ['、、', '、']];
      var fixed = 0;
      for (var i = 0; i < pairs.length; i++) {
        var rng = doc.Content.Duplicate;
        rng.Find.ClearFormatting();
        rng.Find.Text = pairs[i][0];
        rng.Find.Replacement.Text = pairs[i][1];
        if (rng.Find.Execute(undefined, false, false, false, false, false, true, 1, false, pairs[i][1], 2)) fixed++;
      }
      setStatus('auditStatus', '已执行重复标点一键清理', 'ok');
    } catch (e) {
      setStatus('auditStatus', '清理失败: ' + e.message, 'err');
    }
  };

  function renderWorkspaceFiles(files) {
    var box = $('wsFiles');
    box.innerHTML = '';
    for (var i = 0; i < (files || []).length; i++) {
      (function (f) {
        var sp = document.createElement('span');
        sp.className = 'chip';
        sp.style.cursor = 'pointer';
        sp.textContent = '@' + f.name;
        sp.title = '点击插入 @引用到指令栏';
        sp.onclick = function () {
          switchTab('ai');
          $('customPrompt').value = ('@' + f.name + ' ' + $('customPrompt').value).trim();
          $('customPrompt').focus();
        };
        box.appendChild(sp);
      })(files[i]);
    }
  }

  async function loadWorkspaceFiles() {
    try {
      var j = await apiGet('/workspace/files');
      if (j.root) $('wsPath').value = j.root;
      renderWorkspaceFiles(j.files || []);
    } catch (e) {}
  }

  $('btnOpenWs').onclick = async function () {
    var p = $('wsPath').value.trim();
    if (!p) {
      try {
        var docPath = window.Application && window.Application.ActiveDocument && window.Application.ActiveDocument.Path;
        if (docPath) { p = docPath; $('wsPath').value = p; }
      } catch (e) {}
    }
    if (!p) { setStatus('wsStatus', '请输入项目目录路径', 'err'); return; }
    setStatus('wsStatus', '正在索引项目文件夹...');
    try {
      var j = await apiPost('/workspace/open', { path: p });
      renderWorkspaceFiles(j.files || []);
      setStatus('wsStatus', '已索引 ' + (j.files || []).length + ' 个文档（点击标签可插入 @引用）', 'ok');
    } catch (e) {
      setStatus('wsStatus', '索引失败: ' + e.message, 'err');
    }
  };

  $('btnSyncCheck').onclick = async function () {
    var doc = window.Application && window.Application.ActiveDocument;
    if (!doc) { setStatus('wsStatus', '请先打开需要核对的 Word 文档', 'err'); return; }
    setStatus('wsStatus', '正在交叉比对工作区 Excel 与当前 Word...');
    try {
      var j = await apiPost('/workspace/sync-check', { text: cleanWpsText(doc.Content.Text) });
      var list = j.mismatches || [];
      var box = $('syncList');
      box.innerHTML = '';
      for (var i = 0; i < list.length; i++) {
        (function (m) {
          var div = document.createElement('div');
          div.className = 'review-item';
          div.innerHTML =
            '<div class="review-quote">[' + escapeHtml(m.sourceFile) + '] ' + escapeHtml(m.item) + '</div>' +
            '<div class="review-issue">Excel 数值：' + escapeHtml(m.excelValue) + ' · Word 片段未匹配</div>' +
            '<div class="review-sugg">' + escapeHtml(m.wordExcerpt) + '</div>';
          div.onclick = function () { jumpToQuote(m.item); };
          box.appendChild(div);
        })(list[i]);
      }
      setStatus('wsStatus', '共核对 ' + (j.checkedItems || 0) + ' 项：发现 ' + list.length + ' 处数值差异', list.length > 0 ? 'err' : 'ok');
    } catch (e) {
      setStatus('wsStatus', '核对失败: ' + e.message, 'err');
    }
  };

  // --- UNIT 3: NATIVE TOOL-CALLING AGENT LOOP ---
  var agentAbort = false;

  function appendAgentStep(title, detail, isErr) {
    var box = $('agentLog');
    if (!box) return;
    var div = document.createElement('div');
    div.className = 'review-item';
    if (isErr) div.style.borderColor = '#fecaca';
    div.innerHTML =
      '<div class="review-quote">' + escapeHtml(title) + '</div>' +
      '<div class="review-issue">' + escapeHtml(String(detail || '').slice(0, 260)) + '</div>';
    box.appendChild(div);
    box.scrollTop = box.scrollHeight;
  }

  async function runAgentLoop(goalText) {
    var goal = String(goalText || '').trim();
    if (!goal) { setStatus('agentStatus', '请输入智能体任务指令', 'err'); return; }
    if (!window.WpsAgentTools) { setStatus('agentStatus', '工具注册表未加载', 'err'); return; }

    agentAbort = false;
    $('btnAgentRun').disabled = true;
    $('btnAgentStop').style.display = '';
    $('agentLog').innerHTML = '';
    $('agentAnswer').value = '';
    setStatus('agentStatus', '智能体规划中...');

    var host = (window.DocGuard && window.DocGuard.detectHost) ? window.DocGuard.detectHost() : 'wps';
    var tools = window.WpsAgentTools.getSchemasForHost(host);
    var messages = [
      {
        role: 'system',
        content: '你是运行在 WPS Office 内的原生文档智能体（当前宿主：' + host + '）。请优先调用工具获取真实文档内容再操作；涉及文字改写优先使用修订留痕模式；如工具返回文档受保护（protected=true），切勿重试强制覆盖，改为清晰告知用户并提供修改文本。'
      },
      { role: 'user', content: goal }
    ];

    try {
      var maxSteps = 8;
      for (var step = 1; step <= maxSteps; step++) {
        if (agentAbort) { setStatus('agentStatus', '已手动停止', 'err'); break; }
        setStatus('agentStatus', '第 ' + step + '/' + maxSteps + ' 轮推理中...');
        var resp = await apiPost('/agent/turn', { messages: messages, tools: tools });
        var assistantMsg = resp.message || { role: 'assistant', content: resp.content || '' };
        messages.push(assistantMsg);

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
          var toolRes = await window.WpsAgentTools.executeTool(fnName, parsedArgs, { apiPost: apiPost });
          var resStr = JSON.stringify(toolRes);
          appendAgentStep('返回 ' + fnName, resStr, !!(toolRes && (toolRes.error || toolRes.protected)));
          messages.push({
            role: 'tool',
            tool_call_id: tc.id || ('call_' + step + '_' + i),
            content: resStr.slice(0, 12000)
          });
        }
        if (step === maxSteps) {
          setStatus('agentStatus', '已达最大步数上限（' + maxSteps + ' 步）', 'err');
        }
      }
    } catch (e) {
      setStatus('agentStatus', '智能体执行失败: ' + e.message, 'err');
    } finally {
      $('btnAgentRun').disabled = false;
      $('btnAgentStop').style.display = 'none';
    }
  }

  if ($('btnAgentRun')) {
    $('btnAgentRun').onclick = function () { runAgentLoop($('agentInput').value); };
    $('btnAgentStop').onclick = function () { agentAbort = true; };
    $('agentInput').addEventListener('keydown', function (e) {
      if (e.key === 'Enter') { e.preventDefault(); runAgentLoop($('agentInput').value); }
    });
    document.querySelectorAll('button[data-agent-prompt]').forEach(function (btn) {
      btn.onclick = function () {
        var p = btn.getAttribute('data-agent-prompt');
        $('agentInput').value = p;
        runAgentLoop(p);
      };
    });
  }

  function consumePendingRibbonIntents() {
    try {
      var st = window.Application && window.Application.PluginStorage;
      if (!st) return;
      var pendingTab = st.getItem('wps_ai_kit_pending_tab');
      if (pendingTab) {
        st.setItem('wps_ai_kit_pending_tab', '');
        switchTab(pendingTab);
      }
      var pendingRes = st.getItem('wps_ai_kit_pending_result');
      if (pendingRes) {
        st.setItem('wps_ai_kit_pending_result', '');
        var obj = JSON.parse(pendingRes);
        if (obj.result && $('aiOutput')) $('aiOutput').value = obj.result;
        if (obj.notice) setStatus('aiStatus', obj.notice, 'err');
      }
    } catch (e) {}
  }

  refreshHealth();
  pollSelection();
  consumePendingRibbonIntents();
  loadPresets();
  loadRefs();
  loadWorkspaceFiles();
  loadConfig();
  refreshPurifyStatus();
  setInterval(function () { pollSelection(); consumePendingRibbonIntents(); }, 350);
  setInterval(refreshHealth, 8000);
})();
