(function () {
  var BASE = 'http' + '://127.0.0.1:18080';
  var PANE_KEY = 'wps_ai_kit_taskpane_id_v2';

  function getToken() {
    return (typeof window !== 'undefined' && window.WPS_AI_TOKEN) ? window.WPS_AI_TOKEN : '';
  }

  function detectApp() {
    try {
      if (window.Application) {
        if (window.Application.ActiveDocument) return 'wps';
        if (window.Application.ActiveSheet || window.Application.ActiveWorkbook) return 'et';
        if (window.Application.ActivePresentation) return 'wpp';
      }
    } catch (e) {}
    return 'wps';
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

  function getSelectionText() {
    try {
      var app = window.Application;
      if (app && app.Selection && app.Selection.Text) {
        return String(app.Selection.Text).replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
      }
    } catch (e) {}
    return '';
  }

  function replaceSelection(text, trackChanges) {
    var app = window.Application;
    if (!app || !app.Selection) return;
    var doc = app.ActiveDocument;
    var prevTrack = false;
    if (trackChanges && doc) {
      try {
        prevTrack = !!doc.TrackRevisions;
        doc.TrackRevisions = true;
      } catch (e) {}
    }
    try {
      app.Selection.Text = text;
    } finally {
      if (trackChanges && doc) {
        try { doc.TrackRevisions = prevTrack; } catch (e) {}
      }
    }
  }

  function addNativeComments(items) {
    var app = window.Application;
    var doc = app && app.ActiveDocument;
    if (!doc || !Array.isArray(items) || !items.length) return 0;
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
    return added;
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
      var tbl = doc.Tables.Add(app.Selection.Range, nRows, nCols);
      for (var rr = 0; rr < nRows; rr++) {
        for (var cc = 0; cc < nCols; cc++) {
          var txt = (allRows[rr] && allRows[rr][cc] != null) ? String(allRows[rr][cc]) : '';
          try {
            tbl.Cell(rr + 1, cc + 1).Range.Text = txt;
          } catch (e) {}
        }
      }
    }
  }

  function openTaskPane() {
    try {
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
        pane.Width = 420;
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

  window.OnAddinLoad = function () {};
  window.GetImage = function () { return 'images/icon.svg'; };
  window.OnOpenTaskPane = function () { openTaskPane(); };

  window.OnTrackPolish = function () {
    var txt = getSelectionText();
    if (!txt) { openTaskPane(); return; }
    apiPost('/ai', { task: 'polish', text: txt })
      .then(function (j) { replaceSelection(j.text, true); })
      .catch(function (e) { alert('润色失败: ' + e.message); });
  };

  window.OnReviewComments = function () {
    var txt = getSelectionText();
    if (!txt) { openTaskPane(); return; }
    apiPost('/ai', { task: 'review', text: txt })
      .then(function (j) {
        if (Array.isArray(j.structured) && j.structured.length) {
          var n = addNativeComments(j.structured);
          alert('已插入 ' + n + ' 条原生批注');
        } else {
          alert(j.text || '未发现明显问题');
        }
      })
      .catch(function (e) { alert('审阅失败: ' + e.message); });
  };

  window.OnQuickTranslate = function () {
    var txt = getSelectionText();
    if (!txt) { openTaskPane(); return; }
    apiPost('/ai', { task: 'translate', text: txt, lang: 'auto' })
      .then(function (j) { replaceSelection(j.text, false); })
      .catch(function (e) { alert('翻译失败: ' + e.message); });
  };

  window.OnQuickEtTable = function () {
    openTaskPane();
  };

  window.OnQuickWppNotes = function () {
    var app = window.Application;
    if (!app || !app.ActivePresentation) { openTaskPane(); return; }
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
              var t = String(sh.TextFrame.TextRange.Text || '').trim();
              if (t) parts.push(t);
            }
          } catch (e) {}
        }
        payload.push({ index: i, text: parts.join(' | ') });
      }
      if (!payload.length) return;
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
          alert('已写入 ' + count + ' 页 PPT 演讲者备注');
        })
        .catch(function (e) { alert('生成演讲稿失败: ' + e.message); });
    } catch (e) {
      alert('读取 PPT 失败: ' + e.message);
    }
  };

  window.OnClipboardOcr = function () {
    apiPost('/ocrclip', {})
      .then(function (j) {
        if (!j.text) return;
        var app = window.Application;
        if (app && app.Selection) {
          app.Selection.TypeText(j.text);
        }
      })
      .catch(function (e) { alert('剪贴板 OCR 失败: ' + e.message); });
  };

  window.OnVisionTable = function () {
    apiPost('/vision', { mode: 'table' })
      .then(function (j) {
        if (j.structured && (j.structured.headers || j.structured.rows)) {
          insertNativeTable(j.structured.headers, j.structured.rows);
        } else {
          alert(j.text || '未识别到表格结构');
        }
      })
      .catch(function (e) { alert('截图转表格失败: ' + e.message); });
  };

  window.OnPurifyWps = function () {
    apiPost('/purify/apply', { blockOutbound: true })
      .then(function (j) {
        var msg = '洁净 WPS 已应用（清理进程 ' + (j.killedBloatProcs || 0) + '，禁用更新任务 ' + (j.disabledTasks || 0) + '，离线防火墙规则 ' + (j.firewallRulesAdded || 0) + '）';
        if (j.firewallNeedsAdmin) msg += '\n提示：离线防火墙规则需以管理员运行一次安装脚本或服务。';
        alert(msg);
      })
      .catch(function (e) { alert('洁净模式失败: ' + e.message); });
  };

  window.OnUnloadModel = function () {
    apiPost('/unload', {})
      .then(function () { alert('已释放本地模型显存'); })
      .catch(function (e) { alert('释放失败: ' + e.message); });
  };
})();
