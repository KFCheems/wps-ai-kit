(function () {
  var BASE = 'http' + '://127.0.0.1:18080';
  var PANE_KEY = 'wps_ai_kit_taskpane_id_v2';

  function getToken() {
    return (typeof window !== 'undefined' && window.WPS_AI_TOKEN) ? window.WPS_AI_TOKEN : '';
  }

  function setBar(msg) {
    try {
      if (window.Application) window.Application.StatusBar = 'WPS AI Kit: ' + msg;
    } catch (e) {}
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
      return {
        text: raw,
        start: sel.Range.Start,
        end: sel.Range.End,
        inTable: inTable
      };
    }
    try {
      var pRng = sel.Paragraphs.Item(1).Range;
      var pTxt = cleanWpsText(pRng.Text);
      if (pTxt) {
        var endPos = pRng.End > pRng.Start ? pRng.End - 1 : pRng.End;
        return {
          text: pTxt,
          start: pRng.Start,
          end: endPos,
          inTable: inTable
        };
      }
    } catch (e) {}
    return null;
  }

  function replaceTarget(target, text, trackChanges) {
    var app = window.Application;
    var doc = app && app.ActiveDocument;
    if (!doc || !target) return;
    var prevTrack = false;
    if (trackChanges) {
      try { prevTrack = !!doc.TrackRevisions; doc.TrackRevisions = true; } catch (e) {}
    }
    try {
      var out = target.inTable ? String(text || '').replace(/[\r\n]+$/, '') : String(text || '');
      var rng = doc.Range(target.start, target.end);
      rng.Text = out;
    } finally {
      if (trackChanges) {
        try { doc.TrackRevisions = prevTrack; } catch (e) {}
      }
    }
  }

  function addNativeComments(items, target) {
    var app = window.Application;
    var doc = app && app.ActiveDocument;
    if (!doc || !Array.isArray(items) || !items.length) return 0;
    var added = 0;
    for (var i = 0; i < items.length; i++) {
      var it = items[i] || {};
      var quote = String(it.quote || '').trim();
      var note = '【' + (it.issue || '审阅意见') + '】\n建议：' + (it.suggestion || '');
      try {
        var rng = target ? doc.Range(target.start, target.end) : doc.Content.Duplicate;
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
          var fallback = target ? doc.Range(target.start, target.end) : app.Selection.Range;
          doc.Comments.Add(fallback, (quote ? ('「' + quote + '」 ') : '') + note);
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
          try { tbl.Cell(rr + 1, cc + 1).Range.Text = txt; } catch (e) {}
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

  function runQuickWriter(task, track, label) {
    var target = captureWriterTarget();
    if (!target) { openTaskPane(); return; }
    setBar('正在' + label + '（' + target.text.length + ' 字）...');
    apiPost('/ai', { task: task, text: target.text, lang: 'auto' })
      .then(function (j) {
        replaceTarget(target, j.text, track);
        setBar(label + '完成（可 Ctrl+Z 撤销）');
      })
      .catch(function (e) { setBar(label + '失败: ' + e.message); });
  }

  function ensureBackendRunning() {
    try {
      fetch(BASE + '/health').catch(function () {
        try {
          if (window.WPS_AI_EXE && window.Application && window.Application.OAAssist && window.Application.OAAssist.ShellExecute) {
            window.Application.OAAssist.ShellExecute(window.WPS_AI_EXE, '--follow-wps');
          }
        } catch (e) {}
      });
    } catch (e) {}
  }

  window.OnAddinLoad = function () { ensureBackendRunning(); };
  window.GetImage = function () { return 'images/icon.svg'; };
  window.OnOpenTaskPane = function () { openTaskPane(); };
  window.OnOpenInline = function () {
    try {
      var url = GetUrlPath() + '/ui/inline.html';
      window.Application.ShowDialog(url, 'WPS AI 原地改写', 540, 290, false);
    } catch (e) {
      openTaskPane();
    }
  };

  window.OnTrackPolish = function () { runQuickWriter('polish', true, '修订润色'); };
  window.OnTrackShorten = function () { runQuickWriter('shorten', true, '精简压缩'); };
  window.OnQuickTranslate = function () { runQuickWriter('translate', true, '翻译'); };

  window.OnReviewComments = function () {
    var target = captureWriterTarget();
    if (!target) { openTaskPane(); return; }
    setBar('正在审阅（' + target.text.length + ' 字）...');
    apiPost('/ai', { task: 'review', text: target.text })
      .then(function (j) {
        if (Array.isArray(j.structured) && j.structured.length) {
          var n = addNativeComments(j.structured, target);
          setBar('已插入 ' + n + ' 条原生批注');
        } else {
          setBar('未发现明显问题');
        }
      })
      .catch(function (e) { setBar('审阅失败: ' + e.message); });
  };

  window.OnQuickEtTable = function () { openTaskPane(); };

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
