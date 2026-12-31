(function (global) {
  'use strict';

  var PROTECTION_LABELS = {
    '-1': { mode: 'none', writable: true, commentsAllowed: true, reason: '' },
    '0': { mode: 'revisions_only', writable: true, commentsAllowed: true, reason: '文档仅允许修订模式' },
    '1': { mode: 'comments_only', writable: false, commentsAllowed: true, reason: '文档处于仅允许批注保护状态，不可直接改写正文' },
    '2': { mode: 'forms_only', writable: false, commentsAllowed: false, reason: '文档处于窗体受限编辑状态，仅可编辑开放区域' },
    '3': { mode: 'read_only', writable: false, commentsAllowed: false, reason: '文档处于编辑受限（只读）状态，仅黄色可编辑区域允许修改' }
  };

  function detectHost() {
    try {
      var app = global.Application;
      if (!app) return 'wps';
      if (app.ActiveDocument || app.Documents) return 'wps';
      if (app.ActiveSheet || app.ActiveWorkbook || app.Workbooks) return 'et';
      if (app.ActivePresentation || app.Presentations) return 'wpp';
    } catch (e) {}
    return 'wps';
  }

  function cleanText(raw) {
    return String(raw || '').replace(/\u0007/g, '').replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
  }

  function inspectWriterProtection(doc) {
    if (!doc) {
      return { code: -1, mode: 'none', writable: false, commentsAllowed: false, reason: '未检测到活动文档' };
    }
    var code = -1;
    try {
      if (typeof doc.ProtectionType === 'number') code = doc.ProtectionType;
    } catch (e) {}
    var info = PROTECTION_LABELS[String(code)] || {
      mode: 'unknown',
      writable: false,
      commentsAllowed: false,
      reason: '文档存在未知写保护（ProtectionType=' + code + '）'
    };
    return {
      code: code,
      mode: info.mode,
      writable: info.writable,
      commentsAllowed: info.commentsAllowed,
      reason: info.reason
    };
  }

  function withUndoRecord(label, fn) {
    var app = global.Application;
    var rec = null;
    var started = false;
    try {
      rec = app && app.UndoRecord;
      if (rec && typeof rec.StartCustomRecord === 'function') {
        rec.StartCustomRecord('WPS AI Kit: ' + (label || 'AI 编辑'));
        started = true;
      }
    } catch (e) {}
    try {
      return fn();
    } finally {
      if (started && rec && typeof rec.EndCustomRecord === 'function') {
        try { rec.EndCustomRecord(); } catch (e) {}
      }
    }
  }

  function safeWriterReplace(target, text, trackChanges, label) {
    var app = global.Application;
    var doc = app && app.ActiveDocument;
    if (!doc || !target) {
      return { ok: false, protected: false, reason: '未检测到目标选区或活动文档' };
    }
    var guard = inspectWriterProtection(doc);
    if (guard.mode === 'comments_only') {
      return { ok: false, protected: true, mode: guard.mode, reason: guard.reason };
    }
    var prevTrack = false;
    var changedTrack = false;
    if (trackChanges && guard.mode !== 'revisions_only') {
      try {
        prevTrack = !!doc.TrackRevisions;
        doc.TrackRevisions = true;
        changedTrack = true;
      } catch (e) {}
    }
    try {
      withUndoRecord(label || '修订替换', function () {
        var out = target.inTable ? String(text || '').replace(/[\r\n]+$/, '') : String(text || '');
        var rng = doc.Range(target.start, target.end);
        rng.Text = out;
      });
      return { ok: true, protected: guard.code !== -1, mode: guard.mode, reason: '' };
    } catch (e) {
      var msg = (e && e.message) ? String(e.message) : String(e);
      var isProt = guard.code !== -1 || /protect|lock|read.?only|受保护|受限|不允许/i.test(msg);
      return {
        ok: false,
        protected: isProt,
        mode: guard.mode,
        reason: isProt ? (guard.reason || '当前选区位于文档受保护区域，无法直接改写') : ('写回失败: ' + msg)
      };
    } finally {
      if (changedTrack) {
        try { doc.TrackRevisions = prevTrack; } catch (e) {}
      }
    }
  }

  function safeAddComments(items, target, label) {
    var app = global.Application;
    var doc = app && app.ActiveDocument;
    if (!doc || !Array.isArray(items) || !items.length) {
      return { ok: true, added: 0, protected: false, reason: '' };
    }
    var guard = inspectWriterProtection(doc);
    var added = 0;
    var lastErr = '';
    withUndoRecord(label || '批量批注', function () {
      for (var i = 0; i < items.length; i++) {
        var it = items[i] || {};
        var quote = String(it.quote || '').trim();
        var note = it.note
          ? String(it.note)
          : ('【' + (it.issue || it.category || '审阅意见') + '】\n建议：' + (it.suggestion || it.detail || ''));
        try {
          var rng = target ? doc.Range(target.start, target.end) : doc.Content.Duplicate;
          var found = false;
          if (quote) {
            rng.Find.ClearFormatting();
            rng.Find.Text = quote.slice(0, 120);
            found = !!rng.Find.Execute();
          }
          if (found) {
            doc.Comments.Add(rng, note);
            added++;
          } else {
            var fallback = target ? doc.Range(target.start, target.end) : (app.Selection ? app.Selection.Range : doc.Range(0, 0));
            doc.Comments.Add(fallback, (quote ? ('「' + quote.slice(0, 60) + '」 ') : '') + note);
            added++;
          }
        } catch (e) {
          lastErr = (e && e.message) ? String(e.message) : String(e);
        }
      }
    });
    if (added === 0 && lastErr) {
      return {
        ok: false,
        added: 0,
        protected: guard.code !== -1,
        reason: guard.code !== -1 ? (guard.reason || '文档受保护，无法写入批注') : lastErr
      };
    }
    return { ok: true, added: added, protected: guard.code !== -1, reason: '' };
  }

  function collectWriterAuditPayload() {
    var app = global.Application;
    var doc = app && app.ActiveDocument;
    if (!doc) return null;
    var paragraphs = [];
    try {
      var pCount = Math.min(doc.Paragraphs.Count, 800);
      for (var i = 1; i <= pCount; i++) {
        try {
          var t = cleanText(doc.Paragraphs.Item(i).Range.Text);
          if (t) paragraphs.push(t);
        } catch (e) {}
      }
    } catch (e) {}
    var tables = [];
    try {
      var tCount = Math.min(doc.Tables.Count, 40);
      for (var ti = 1; ti <= tCount; ti++) {
        try {
          var tbl = doc.Tables.Item(ti);
          var rows = [];
          var rMax = Math.min(tbl.Rows.Count, 100);
          var cMax = Math.min(tbl.Columns.Count, 20);
          for (var r = 1; r <= rMax; r++) {
            var row = [];
            for (var c = 1; c <= cMax; c++) {
              try {
                row.push(cleanText(tbl.Cell(r, c).Range.Text));
              } catch (e) {
                row.push('');
              }
            }
            rows.push(row);
          }
          tables.push(rows);
        } catch (e) {}
      }
    } catch (e) {}
    var fullText = paragraphs.join('\n');
    return {
      title: String(doc.Name || ''),
      text: fullText,
      paragraphs: paragraphs,
      tables: tables
    };
  }

  global.DocGuard = {
    detectHost: detectHost,
    cleanText: cleanText,
    inspectWriterProtection: inspectWriterProtection,
    withUndoRecord: withUndoRecord,
    safeWriterReplace: safeWriterReplace,
    safeAddComments: safeAddComments,
    collectWriterAuditPayload: collectWriterAuditPayload
  };
})(typeof window !== 'undefined' ? window : globalThis);
