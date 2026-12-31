(function (global) {
  'use strict';

  function detectOfficeHost() {
    try {
      if (global.Office && global.Office.context && global.Office.context.host) {
        var h = String(global.Office.context.host).toLowerCase();
        if (h.indexOf('word') !== -1) return 'word';
        if (h.indexOf('excel') !== -1) return 'excel';
        if (h.indexOf('powerpoint') !== -1) return 'powerpoint';
      }
    } catch (e) {}
    return 'word';
  }

  function cleanText(raw) {
    return String(raw || '').replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
  }

  function readSelection() {
    var host = detectOfficeHost();
    if (host === 'word' && global.Word) {
      return global.Word.run(function (ctx) {
        var sel = ctx.document.getSelection();
        sel.load('text');
        return ctx.sync().then(function () {
          var txt = cleanText(sel.text);
          if (txt) return { host: 'word', text: txt, source: 'selection' };
          var body = ctx.document.body;
          body.load('text');
          return ctx.sync().then(function () {
            var full = cleanText(body.text);
            return { host: 'word', text: full.slice(0, 6000), source: 'document' };
          });
        });
      });
    }
    if (host === 'excel' && global.Excel) {
      return global.Excel.run(function (ctx) {
        var rng = ctx.workbook.getSelectedRange();
        rng.load(['address', 'text']);
        return ctx.sync().then(function () {
          var lines = (rng.text || []).map(function (r) { return r.join('\t'); });
          return { host: 'excel', address: rng.address, text: lines.join('\n'), source: 'selection' };
        });
      });
    }
    return new Promise(function (resolve) {
      if (!global.Office || !global.Office.context || !global.Office.context.document) {
        resolve({ host: host, text: '', source: 'none' });
        return;
      }
      global.Office.context.document.getSelectedDataAsync(global.Office.CoercionType.Text, function (res) {
        if (res.status === global.Office.AsyncResultStatus.Succeeded) {
          resolve({ host: host, text: cleanText(res.value), source: 'selection' });
        } else {
          resolve({ host: host, text: '', source: 'none' });
        }
      });
    });
  }

  function replaceSelection(text, trackChanges) {
    var host = detectOfficeHost();
    var out = String(text || '');
    if (host === 'word' && global.Word) {
      return global.Word.run(function (ctx) {
        var doc = ctx.document;
        var sel = doc.getSelection();
        var prevMode = null;
        var canTrack = trackChanges && global.Word.ChangeTrackingMode && typeof doc.changeTrackingMode !== 'undefined';
        if (canTrack) {
          try { doc.load('changeTrackingMode'); } catch (e) { canTrack = false; }
        }
        return ctx.sync().then(function () {
          if (canTrack) {
            try {
              prevMode = doc.changeTrackingMode;
              doc.changeTrackingMode = global.Word.ChangeTrackingMode.trackAll;
            } catch (e) {}
          }
          sel.insertText(out, global.Word.InsertLocation.replace);
          return ctx.sync();
        }).then(function () {
          if (canTrack && prevMode !== null) {
            try { doc.changeTrackingMode = prevMode; } catch (e) {}
            return ctx.sync().catch(function () {});
          }
        }).then(function () {
          return { ok: true, host: 'word', tracked: !!canTrack };
        });
      }).catch(function (e) {
        return { ok: false, error: (e && e.message) ? e.message : String(e) };
      });
    }
    if (host === 'excel' && global.Excel) {
      return global.Excel.run(function (ctx) {
        var rng = ctx.workbook.getSelectedRange();
        rng.values = [[out]];
        return ctx.sync().then(function () { return { ok: true, host: 'excel' }; });
      }).catch(function (e) {
        return { ok: false, error: (e && e.message) ? e.message : String(e) };
      });
    }
    return new Promise(function (resolve) {
      global.Office.context.document.setSelectedDataAsync(out, { coercionType: global.Office.CoercionType.Text }, function (res) {
        if (res.status === global.Office.AsyncResultStatus.Succeeded) resolve({ ok: true, host: host });
        else resolve({ ok: false, error: res.error ? res.error.message : '写入失败' });
      });
    });
  }

  function addComments(items) {
    if (detectOfficeHost() !== 'word' || !global.Word || !Array.isArray(items) || !items.length) {
      return Promise.resolve({ ok: false, added: 0, reason: '仅 Microsoft Word 支持原生批注' });
    }
    return global.Word.run(function (ctx) {
      var body = ctx.document.body;
      var sel = ctx.document.getSelection();
      var searches = items.map(function (it) {
        var q = String(it.quote || '').trim().slice(0, 100);
        return q ? body.search(q, { matchCase: false }) : null;
      });
      searches.forEach(function (s) { if (s) s.load('items'); });
      return ctx.sync().then(function () {
        var added = 0;
        for (var i = 0; i < items.length; i++) {
          var it = items[i] || {};
          var note = '【' + (it.issue || it.category || '审阅意见') + '】\n建议：' + (it.suggestion || it.detail || '');
          var targetRng = (searches[i] && searches[i].items && searches[i].items.length) ? searches[i].items[0] : sel;
          try {
            if (typeof targetRng.insertComment === 'function') {
              targetRng.insertComment(note);
              added++;
            }
          } catch (e) {}
        }
        return ctx.sync().then(function () { return { ok: true, added: added }; });
      });
    }).catch(function (e) {
      return { ok: false, added: 0, error: (e && e.message) ? e.message : String(e) };
    });
  }

  function collectAuditPayload() {
    if (detectOfficeHost() !== 'word' || !global.Word) {
      return Promise.resolve(null);
    }
    return global.Word.run(function (ctx) {
      var paras = ctx.document.body.paragraphs;
      var tables = ctx.document.body.tables;
      paras.load('items/text');
      tables.load('items/values');
      return ctx.sync().then(function () {
        var pList = [];
        for (var i = 0; i < Math.min(paras.items.length, 800); i++) {
          var t = cleanText(paras.items[i].text);
          if (t) pList.push(t);
        }
        var tList = [];
        for (var ti = 0; ti < Math.min(tables.items.length, 40); ti++) {
          tList.push(tables.items[ti].values || []);
        }
        return {
          title: 'Word Document',
          text: pList.join('\n'),
          paragraphs: pList,
          tables: tList
        };
      });
    });
  }

  function readDocumentOutline(maxParas) {
    if (detectOfficeHost() !== 'word' || !global.Word) {
      return Promise.resolve({ error: '当前宿主不是 Microsoft Word' });
    }
    var limit = Math.min(Number(maxParas) || 80, 200);
    return global.Word.run(function (ctx) {
      var paras = ctx.document.body.paragraphs;
      var tables = ctx.document.body.tables;
      paras.load('items/text,items/style');
      tables.load('items');
      return ctx.sync().then(function () {
        var items = [];
        for (var i = 0; i < Math.min(paras.items.length, limit); i++) {
          var t = cleanText(paras.items[i].text);
          if (t) items.push({ index: i + 1, style: paras.items[i].style || '', text: t.slice(0, 180) });
        }
        return { totalParagraphs: paras.items.length, totalTables: tables.items.length, paragraphs: items };
      });
    });
  }

  function readTable(tableIndex) {
    if (detectOfficeHost() !== 'word' || !global.Word) {
      return Promise.resolve({ error: '当前宿主不是 Microsoft Word' });
    }
    return global.Word.run(function (ctx) {
      var tables = ctx.document.body.tables;
      tables.load('items/values');
      return ctx.sync().then(function () {
        var idx = Number(tableIndex) || 1;
        if (idx < 1 || idx > tables.items.length) {
          return { error: '表格序号超出范围，当前文档共 ' + tables.items.length + ' 个表格' };
        }
        var vals = tables.items[idx - 1].values || [];
        return { tableIndex: idx, totalRows: vals.length, rows: vals.slice(0, 40) };
      });
    });
  }

  function etReadRange(address) {
    if (detectOfficeHost() !== 'excel' || !global.Excel) {
      return Promise.resolve({ error: '当前宿主不是 Microsoft Excel' });
    }
    return global.Excel.run(function (ctx) {
      var sheet = ctx.workbook.worksheets.getActiveWorksheet();
      var rng = address ? sheet.getRange(String(address)) : ctx.workbook.getSelectedRange();
      sheet.load('name');
      rng.load(['address', 'text']);
      return ctx.sync().then(function () {
        return { sheet: sheet.name, address: rng.address, rows: rng.text || [] };
      });
    });
  }

  function etWriteRange(startCell, rows) {
    if (detectOfficeHost() !== 'excel' || !global.Excel) {
      return Promise.resolve({ error: '当前宿主不是 Microsoft Excel' });
    }
    var arr = Array.isArray(rows) ? rows : [];
    if (!arr.length) return Promise.resolve({ ok: true, writtenRows: 0 });
    var nRows = arr.length;
    var nCols = arr[0].length || 1;
    return global.Excel.run(function (ctx) {
      var sheet = ctx.workbook.worksheets.getActiveWorksheet();
      var rng = sheet.getRange(String(startCell)).getResizedRange(nRows - 1, nCols - 1);
      rng.values = arr;
      return ctx.sync().then(function () { return { ok: true, writtenRows: nRows }; });
    });
  }

  function etSetFormula(cell, formula) {
    if (detectOfficeHost() !== 'excel' || !global.Excel) {
      return Promise.resolve({ error: '当前宿主不是 Microsoft Excel' });
    }
    return global.Excel.run(function (ctx) {
      var sheet = ctx.workbook.worksheets.getActiveWorksheet();
      var rng = sheet.getRange(String(cell));
      rng.formulas = [[String(formula)]];
      return ctx.sync().then(function () { return { ok: true, cell: String(cell), formula: String(formula) }; });
    });
  }

  function getAgentSchemas() {
    var host = detectOfficeHost();
    if (host === 'word') {
      return [
        { type: 'function', function: { name: 'read_selection', description: '读取 Word 当前选区或正文内容', parameters: { type: 'object', properties: {} } } },
        { type: 'function', function: { name: 'read_document_outline', description: '读取 Word 文档段落大纲与表格数', parameters: { type: 'object', properties: { max_paragraphs: { type: 'integer' } } } } },
        { type: 'function', function: { name: 'read_table', description: '读取 Word 中第 table_index 个表格（1-based）', parameters: { type: 'object', properties: { table_index: { type: 'integer' } }, required: ['table_index'] } } },
        { type: 'function', function: { name: 'replace_selection_tracked', description: '按修订留痕替换 Word 当前选区文本', parameters: { type: 'object', properties: { text: { type: 'string' }, track_changes: { type: 'boolean' } }, required: ['text'] } } },
        { type: 'function', function: { name: 'batch_add_comments', description: '按原文片段定位并批量插入 Word 原生批注', parameters: { type: 'object', properties: { items: { type: 'array', items: { type: 'object', properties: { quote: { type: 'string' }, issue: { type: 'string' }, suggestion: { type: 'string' } }, required: ['issue', 'suggestion'] } } }, required: ['items'] } } },
        { type: 'function', function: { name: 'run_deterministic_audit', description: '调用本地 Rust 0ms 确定性硬审计引擎检查求和差错、序号断层与占位符', parameters: { type: 'object', properties: {} } } }
      ];
    }
    if (host === 'excel') {
      return [
        { type: 'function', function: { name: 'et_read_range', description: '读取 Excel 指定区域或当前选区', parameters: { type: 'object', properties: { address: { type: 'string' } } } } },
        { type: 'function', function: { name: 'et_write_range', description: '向 Excel 写入二维数据数组', parameters: { type: 'object', properties: { start_cell: { type: 'string' }, rows: { type: 'array', items: { type: 'array', items: { type: 'string' } } } }, required: ['start_cell', 'rows'] } } },
        { type: 'function', function: { name: 'et_set_formula', description: '向 Excel 单元格写入公式', parameters: { type: 'object', properties: { cell: { type: 'string' }, formula: { type: 'string' } }, required: ['cell', 'formula'] } } }
      ];
    }
    return [
      { type: 'function', function: { name: 'read_selection', description: '读取 PowerPoint 当前选中文本', parameters: { type: 'object', properties: {} } } },
      { type: 'function', function: { name: 'replace_selection_tracked', description: '替换 PowerPoint 当前选中文本', parameters: { type: 'object', properties: { text: { type: 'string' } }, required: ['text'] } } }
    ];
  }

  function executeAgentTool(name, args, ctx) {
    if (name === 'read_selection') return readSelection();
    if (name === 'read_document_outline') return readDocumentOutline(args && args.max_paragraphs);
    if (name === 'read_table') return readTable(args && args.table_index);
    if (name === 'replace_selection_tracked') return replaceSelection(args && args.text, args.track_changes !== false);
    if (name === 'batch_add_comments') return addComments(args && args.items);
    if (name === 'run_deterministic_audit') {
      return collectAuditPayload().then(function (p) {
        if (!p) return { error: '当前宿主不支持 Word 文档体检' };
        return ctx.apiPost('/audit', p);
      });
    }
    if (name === 'et_read_range') return etReadRange(args && args.address);
    if (name === 'et_write_range') return etWriteRange(args && args.start_cell, args && args.rows);
    if (name === 'et_set_formula') return etSetFormula(args && args.cell, args && args.formula);
    return Promise.resolve({ error: '未知工具: ' + name });
  }

  global.OfficeHost = {
    detectOfficeHost: detectOfficeHost,
    readSelection: readSelection,
    replaceSelection: replaceSelection,
    addComments: addComments,
    collectAuditPayload: collectAuditPayload,
    getAgentSchemas: getAgentSchemas,
    executeAgentTool: executeAgentTool
  };
})(typeof window !== 'undefined' ? window : globalThis);
