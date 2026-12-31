(function () {
  var BASE = 'http' + '://127.0.0.1:18080';
  var PANE_KEY = 'wps_ai_kit_taskpane_id_v2';
  var PENDING_TAB_KEY = 'wps_ai_kit_pending_tab';
  var PENDING_RESULT_KEY = 'wps_ai_kit_pending_result';
  var cachedProvider = '';

  var RIBBON_META = {
    btnInline:      { icon: 'images/inline.png',    hosts: ['wps'] },
    btnOpenPane:    { icon: 'images/pane.png',      hosts: ['wps', 'et', 'wpp'] },
    btnAgent:       { icon: 'images/agent.png',     hosts: ['wps', 'et', 'wpp'] },
    grpWriter:      { icon: '',                     hosts: ['wps'] },
    btnTrackPolish: { icon: 'images/polish.png',    hosts: ['wps'] },
    btnTrackShorten:{ icon: 'images/shorten.png',   hosts: ['wps'] },
    btnReview:      { icon: 'images/review.png',    hosts: ['wps'] },
    btnAudit:       { icon: 'images/audit.png',     hosts: ['wps'] },
    btnTranslate:   { icon: 'images/translate.png', hosts: ['wps'] },
    grpSuite:       { icon: '',                     hosts: ['et', 'wpp'] },
    btnEtClean:     { icon: 'images/et.png',        hosts: ['et'] },
    btnWppNotes:    { icon: 'images/wpp.png',       hosts: ['wpp'] },
    btnClipOcr:     { icon: 'images/ocr.png',       hosts: ['wps', 'et', 'wpp'] },
    btnVisionTable: { icon: 'images/table.png',     hosts: ['wps', 'et'] },
    btnPurify:      { icon: 'images/purify.png',    hosts: ['wps', 'et', 'wpp'] },
    btnUnload:      { icon: 'images/unload.png',    hosts: ['wps', 'et', 'wpp'] }
  };

  function getToken() {
    return (typeof window !== 'undefined' && window.WPS_AI_TOKEN) ? window.WPS_AI_TOKEN : '';
  }

  function setBar(msg) {
    try {
      if (window.Application) window.Application.StatusBar = 'WPS AI Kit: ' + msg;
    } catch (e) {}
  }

  function detectApp() {
    if (window.DocGuard && window.DocGuard.detectHost) return window.DocGuard.detectHost();
    try {
      if (window.Application) {
        if (window.Application.ActiveDocument) return 'wps';
        if (window.Application.ActiveSheet || window.Application.ActiveWorkbook) return 'et';
        if (window.Application.ActivePresentation) return 'wpp';
      }
    } catch (e) {}
    return 'wps';
  }

  function cleanWpsText(raw) {
    return String(raw || '').replace(/\u0007/g, '').replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
  }

  function apiPost(path, payload) {
    return fetch(BASE + path, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'X-WPS-Token': getToken()
      },
      body: JSON.stringify(payload || {})
    }).then(function (r) {
      return r.json().then(function (j) {
        if (!r.ok || j.error) throw new Error(j.error || ('HTTP ' + r.status));
        return j;
      });
    });
  }

  function captureWriterTarget() {
    var app = window.Application;
    var doc = app && app.ActiveDocument;
    if (!app || !doc || !app.Selection) return null;
    var sel = app.Selection;
    var raw = cleanWpsText(sel.Text);
    var inTable = false;
    try { inTable = !!sel.Information(12); } catch (e) {}
    if (raw) {
      return { text: raw, start: sel.Range.Start, end: sel.Range.End, inTable: inTable };
    }
    try {
      var pRng = sel.Paragraphs.Item(1).Range;
      var pTxt = cleanWpsText(pRng.Text);
      if (pTxt) {
        var endPos = pRng.End > pRng.Start ? pRng.End - 1 : pRng.End;
        return { text: pTxt, start: pRng.Start, end: endPos, inTable: inTable };
      }
    } catch (e) {}
    return null;
  }

  function insertNativeTable(headers, rows) {
    var app = window.Application;
    var kind = detectApp();
    var allRows = [];
    if (Array.isArray(headers) && headers.length) allRows.push(headers);
    if (Array.isArray(rows)) {
      for (var r = 0; r < rows.length; r++) allRows.push(rows[r]);
    }
    if (!allRows.length) return;
    var nRows = allRows.length;
    var nCols = 0;
    for (var i = 0; i < nRows; i++) {
      if (Array.isArray(allRows[i]) && allRows[i].length > nCols) nCols = allRows[i].length;
    }
    if (!nCols) return;

    if (kind === 'et' && app.ActiveSheet) {
      var cell = app.ActiveCell || app.ActiveSheet.Range('A1');
      var r0 = cell.Row || 1;
      var c0 = cell.Column || 1;
      for (var r2 = 0; r2 < nRows; r2++) {
        for (var c2 = 0; c2 < nCols; c2++) {
          var val = (allRows[r2] && allRows[r2][c2] != null) ? allRows[r2][c2] : '';
          app.ActiveSheet.Cells.Item(r0 + r2, c0 + c2).Value2 = val;
        }
      }
      return;
    }

    var doc = app && app.ActiveDocument;
    if (doc && app.Selection) {
      var writeFn = function () {
        var tbl = doc.Tables.Add(app.Selection.Range, nRows, nCols);
        for (var rr = 0; rr < nRows; rr++) {
          for (var cc = 0; cc < nCols; cc++) {
            var txt = (allRows[rr] && allRows[rr][cc] != null) ? String(allRows[rr][cc]) : '';
            try { tbl.Cell(rr + 1, cc + 1).Range.Text = txt; } catch (e) {}
          }
        }
      };
      if (window.DocGuard && window.DocGuard.withUndoRecord) {
        window.DocGuard.withUndoRecord('插入识别表格', writeFn);
      } else {
        writeFn();
      }
    }
  }

  function openTaskPane(tabName, pendingResult) {
    try {
      if (tabName && window.Application && window.Application.PluginStorage) {
        window.Application.PluginStorage.setItem(PENDING_TAB_KEY, tabName);
      }
      if (pendingResult && window.Application && window.Application.PluginStorage) {
        window.Application.PluginStorage.setItem(PENDING_RESULT_KEY, JSON.stringify(pendingResult));
      }
      var tsId = window.Application.PluginStorage.getItem(PANE_KEY);
      if (tsId) {
        var existing = window.Application.GetTaskPane(tsId);
        if (existing) {
          existing.Visible = true;
          return;
        }
      }
      var url = GetUrlPath() + '/ui/taskpane.html';
      var pane = window.Application.CreateTaskPane(url);
      if (pane) {
        window.Application.PluginStorage.setItem(PANE_KEY, pane.ID);
        pane.DockPosition = window.Application.Enum ? window.Application.Enum.msoCTPDockPositionRight : 2;
        pane.Width = 430;
        pane.Visible = true;
      }
    } catch (e) {
      alert('打开侧边栏失败: ' + e.message);
    }
  }

  function GetUrlPath() {
    var e = document.location.toString();
    return e.substring(0, e.lastIndexOf('/'));
  }

  function runQuickWriter(task, track, label) {
    var target = captureWriterTarget();
    if (!target) { openTaskPane(); return; }
    setBar('正在' + label + '（' + target.text.length + ' 字）...');
    apiPost('/ai', { task: task, text: target.text, lang: 'auto' })
      .then(function (j) {
        var res = window.DocGuard.safeWriterReplace(target, j.text, track, label);
        if (res.ok) {
          setBar(label + '完成（可一次 Ctrl+Z 撤销）');
        } else {
          setBar(res.reason + '，结果已转入侧边栏供复制');
          openTaskPane('ai', { source: target.text, result: j.text, notice: res.reason });
        }
      })
      .catch(function (e) { setBar(label + '失败: ' + e.message); });
  }

  function ensureBackendRunning() {
    try {
      fetch(BASE + '/health')
        .then(function (r) { return r.json(); })
        .then(function (h) {
          if (h && h.provider) cachedProvider = String(h.provider);
        })
        .catch(function () {
          try {
            if (window.WPS_AI_EXE && window.Application && window.Application.OAAssist && window.Application.OAAssist.ShellExecute) {
              window.Application.OAAssist.ShellExecute(window.WPS_AI_EXE, '--follow-wps');
            }
          } catch (e) {}
        });
    } catch (e) {}
  }

  window.OnAddinLoad = function () { ensureBackendRunning(); };

  window.GetImage = function (ctrl) {
    var id = ctrl && ctrl.Id ? String(ctrl.Id) : '';
    var meta = RIBBON_META[id];
    return (meta && meta.icon) ? meta.icon : 'images/pane.png';
  };

  window.OnGetVisible = function (ctrl) {
    var id = ctrl && ctrl.Id ? String(ctrl.Id) : '';
    if (id === 'btnUnload' && cachedProvider === 'openai') return false;
    var meta = RIBBON_META[id];
    if (!meta || !meta.hosts) return true;
    var host = detectApp();
    return meta.hosts.indexOf(host) !== -1;
  };

  window.OnOpenTaskPane = function () { openTaskPane('ai'); };
  window.OnOpenAgent = function () { openTaskPane('agent'); };

  window.OnOpenInline = function () {
    try {
      var url = GetUrlPath() + '/ui/inline.html';
      window.Application.ShowDialog(url, 'WPS AI 原地改写', 540, 290, false);
    } catch (e) {
      openTaskPane('ai');
    }
  };

  window.OnTrackPolish = function () { runQuickWriter('polish', true, '修订润色'); };
  window.OnTrackShorten = function () { runQuickWriter('shorten', true, '精简压缩'); };
  window.OnQuickTranslate = function () { runQuickWriter('translate', true, '翻译'); };

  window.OnReviewComments = function () {
    var target = captureWriterTarget();
    if (!target) { openTaskPane('ai'); return; }
    setBar('正在审阅（' + target.text.length + ' 字）...');
    apiPost('/ai', { task: 'review', text: target.text })
      .then(function (j) {
        if (Array.isArray(j.structured) && j.structured.length) {
          var res = window.DocGuard.safeAddComments(j.structured, target, 'AI 审阅批注');
          if (res.ok) {
            setBar('已插入 ' + res.added + ' 条原生批注（可一次 Ctrl+Z 撤销）');
          } else {
            setBar(res.reason + '，审阅意见已转入侧边栏');
            openTaskPane('ai', { result: j.text, notice: res.reason });
          }
        } else {
          setBar('未发现明显问题');
        }
      })
      .catch(function (e) { setBar('审阅失败: ' + e.message); });
  };

  window.OnAuditDoc = function () {
    var payload = window.DocGuard.collectWriterAuditPayload();
    if (!payload) { openTaskPane('audit'); return; }
    setBar('正在执行 0ms 本地文档硬审计...');
    apiPost('/audit', payload)
      .then(function (j) {
        var issues = Array.isArray(j.issues) ? j.issues : [];
        if (!issues.length) {
          setBar('文档体检通过：未发现求和差错、序号断层或占位符（' + (j.elapsedMs || 0) + 'ms）');
          return;
        }
        var commentItems = issues.map(function (it) {
          return {
            quote: it.quote || '',
            issue: '[' + (it.severity || 'warn') + '] ' + (it.category || '文档体检'),
            suggestion: it.detail || it.message || ''
          };
        });
        var res = window.DocGuard.safeAddComments(commentItems, null, '文档体检批注');
        if (res.ok) {
          setBar('体检发现 ' + issues.length + ' 处问题，已写入 ' + res.added + ' 条批注（' + (j.elapsedMs || 0) + 'ms）');
        } else {
          setBar('体检发现 ' + issues.length + ' 处问题（文档受保护，已在侧边栏展示）');
          openTaskPane('audit');
        }
      })
      .catch(function (e) { setBar('文档体检失败: ' + e.message); });
  };

  window.OnQuickEtTable = function () { openTaskPane('ai'); };

  window.OnQuickWppNotes = function () {
    var app = window.Application;
    if (!app || !app.ActivePresentation) { openTaskPane('ai'); return; }
    try {
      var slides = app.ActivePresentation.Slides;
      var payload = [];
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
        payload.push({ index: i, text: parts.join(' | ') });
      }
      if (!payload.length) return;
      setBar('正在生成 ' + payload.length + ' 页演讲稿...');
      apiPost('/ai', { task: 'wpp_notes', text: JSON.stringify(payload) })
        .then(function (res) {
          var arr = Array.isArray(res.structured) ? res.structured : [];
          var count = 0;
          for (var k = 0; k < arr.length; k++) {
            var idx = Number(arr[k].index);
            var note = String(arr[k].notes || '').trim();
            if (idx >= 1 && idx <= slides.Count && note) {
              try {
                slides.Item(idx).NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = note;
                count++;
              } catch (e) {}
            }
          }
          setBar('已写入 ' + count + ' 页 PPT 演讲者备注');
        })
        .catch(function (e) { setBar('生成演讲稿失败: ' + e.message); });
    } catch (e) {
      setBar('读取 PPT 失败: ' + e.message);
    }
  };

  window.OnClipboardOcr = function () {
    setBar('WinRT OCR 识别中...');
    apiPost('/ocrclip', {})
      .then(function (j) {
        if (!j.text) return;
        var app = window.Application;
        if (app && app.Selection) app.Selection.TypeText(j.text);
        setBar('OCR 完成（' + (j.elapsedMs || 0) + 'ms）');
      })
      .catch(function (e) { setBar('剪贴板 OCR 失败: ' + e.message); });
  };

  window.OnVisionTable = function () {
    setBar('多模态表格解析中...');
    apiPost('/vision', { mode: 'table' })
      .then(function (j) {
        if (j.structured && (j.structured.headers || j.structured.rows)) {
          insertNativeTable(j.structured.headers, j.structured.rows);
          setBar('已插入原生表格');
        } else {
          setBar('未识别到表格结构');
        }
      })
      .catch(function (e) { setBar('截图转表格失败: ' + e.message); });
  };

  window.OnPurifyWps = function () {
    apiPost('/purify/apply', { blockOutbound: true })
      .then(function (j) {
        setBar('洁净 WPS 已生效（清理进程 ' + (j.killedBloatProcs || 0) + '）');
      })
      .catch(function (e) { setBar('洁净模式失败: ' + e.message); });
  };

  window.OnUnloadModel = function () {
    apiPost('/unload', {})
      .then(function () { setBar('已释放本地模型显存'); })
      .catch(function (e) { setBar('释放失败: ' + e.message); });
  };
})();
