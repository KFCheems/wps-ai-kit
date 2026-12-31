(function (global) {
  'use strict';

  function dg() {
    return global.DocGuard;
  }

  function clean(raw) {
    return dg() ? dg().cleanText(raw) : String(raw || '').replace(/\u0007/g, '').trim();
  }

  function getDoc() {
    return global.Application && global.Application.ActiveDocument;
  }

  function getSheet() {
    return global.Application && global.Application.ActiveSheet;
  }

  function getPres() {
    return global.Application && global.Application.ActivePresentation;
  }

  var SCHEMAS = [
    // --- WPS Writer (10 tools) ---
    {
      hosts: ['wps'],
      schema: {
        type: 'function',
        function: {
          name: 'read_selection',
          description: '读取 WPS 文字当前选中文本、所在段落与文档受限保护状态',
          parameters: { type: 'object', properties: {}, required: [] }
        }
      },
      run: function () {
        var app = global.Application;
        var doc = getDoc();
        if (!doc) return { error: '未打开 WPS 文字文档' };
        var sel = app.Selection;
        var text = sel ? clean(sel.Text) : '';
        var start = 0, end = 0, inTable = false;
        try { start = sel.Range.Start; end = sel.Range.End; } catch (e) {}
        try { inTable = !!sel.Information(12); } catch (e) {}
        if (!text && sel && sel.Paragraphs && sel.Paragraphs.Count >= 1) {
          try {
            var pRng = sel.Paragraphs.Item(1).Range;
            text = clean(pRng.Text);
            start = pRng.Start;
            end = pRng.End > pRng.Start ? pRng.End - 1 : pRng.End;
          } catch (e) {}
        }
        return {
          docName: String(doc.Name || ''),
          text: text,
          start: start,
          end: end,
          inTable: inTable,
          protection: dg().inspectWriterProtection(doc)
        };
      }
    },
    {
      hosts: ['wps'],
      schema: {
        type: 'function',
        function: {
          name: 'read_document_outline',
          description: '读取当前文档目录大纲、总段落数、表格数与保护状态',
          parameters: {
            type: 'object',
            properties: {
              max_paragraphs: { type: 'integer', description: '最多返回段落数，默认 80' }
            }
          }
        }
      },
      run: function (args) {
        var doc = getDoc();
        if (!doc) return { error: '未打开 WPS 文字文档' };
        var limit = Math.min(Number(args && args.max_paragraphs) || 80, 200);
        var items = [];
        var total = 0;
        try { total = doc.Paragraphs.Count; } catch (e) {}
        for (var i = 1; i <= Math.min(total, limit); i++) {
          try {
            var p = doc.Paragraphs.Item(i);
            var t = clean(p.Range.Text);
            if (!t) continue;
            var lvl = 10;
            try { lvl = p.OutlineLevel; } catch (e) {}
            items.push({ index: i, level: lvl, text: t.slice(0, 180) });
          } catch (e) {}
        }
        return {
          docName: String(doc.Name || ''),
          totalParagraphs: total,
          totalTables: doc.Tables ? doc.Tables.Count : 0,
          protection: dg().inspectWriterProtection(doc),
          paragraphs: items
        };
      }
    },
    {
      hosts: ['wps'],
      schema: {
        type: 'function',
        function: {
          name: 'read_revisions',
          description: '读取当前文档中的原生修订记录列表（作者、类型、文本）',
          parameters: {
            type: 'object',
            properties: { limit: { type: 'integer', description: '最多返回条数，默认 30' } }
          }
        }
      },
      run: function (args) {
        var doc = getDoc();
        if (!doc) return { error: '未打开 WPS 文字文档' };
        var limit = Math.min(Number(args && args.limit) || 30, 100);
        var out = [];
        var total = 0;
        try { total = doc.Revisions.Count; } catch (e) {}
        for (var i = 1; i <= Math.min(total, limit); i++) {
          try {
            var rev = doc.Revisions.Item(i);
            out.push({
              index: i,
              author: String(rev.Author || ''),
              type: Number(rev.Type || 0),
              text: clean(rev.Range ? rev.Range.Text : '').slice(0, 200)
            });
          } catch (e) {}
        }
        return { totalRevisions: total, revisions: out };
      }
    },
    {
      hosts: ['wps'],
      schema: {
        type: 'function',
        function: {
          name: 'accept_reject_revision',
          description: '接受或拒绝指定序号的原生修订记录（1-based index）',
          parameters: {
            type: 'object',
            properties: {
              index: { type: 'integer', description: '修订序号（从 1 开始）' },
              action: { type: 'string', enum: ['accept', 'reject'], description: 'accept 或 reject' }
            },
            required: ['index', 'action']
          }
        }
      },
      run: function (args) {
        var doc = getDoc();
        if (!doc) return { error: '未打开 WPS 文字文档' };
        var idx = Number(args && args.index);
        var act = String(args && args.action || '');
        try {
          var rev = doc.Revisions.Item(idx);
          dg().withUndoRecord('处理修订', function () {
            if (act === 'accept') rev.Accept();
            else rev.Reject();
          });
          return { ok: true, index: idx, action: act };
        } catch (e) {
          return { ok: false, error: (e && e.message) ? e.message : String(e) };
        }
      }
    },
    {
      hosts: ['wps'],
      schema: {
        type: 'function',
        function: {
          name: 'read_comments',
          description: '读取当前文档已有批注列表（作者、批注内容、关联原文）',
          parameters: {
            type: 'object',
            properties: { limit: { type: 'integer', description: '最多返回条数，默认 30' } }
          }
        }
      },
      run: function (args) {
        var doc = getDoc();
        if (!doc) return { error: '未打开 WPS 文字文档' };
        var limit = Math.min(Number(args && args.limit) || 30, 100);
        var out = [];
        var total = 0;
        try { total = doc.Comments.Count; } catch (e) {}
        for (var i = 1; i <= Math.min(total, limit); i++) {
          try {
            var c = doc.Comments.Item(i);
            out.push({
              index: i,
              author: String(c.Author || ''),
              note: clean(c.Range ? c.Range.Text : ''),
              scope: clean(c.Scope ? c.Scope.Text : '').slice(0, 120)
            });
          } catch (e) {}
        }
        return { totalComments: total, comments: out };
      }
    },
    {
      hosts: ['wps'],
      schema: {
        type: 'function',
        function: {
          name: 'batch_add_comments',
          description: '按原文片段定位并批量插入 WPS 原生批注，自动包裹单次撤销事务',
          parameters: {
            type: 'object',
            properties: {
              items: {
                type: 'array',
                items: {
                  type: 'object',
                  properties: {
                    quote: { type: 'string', description: '原文定位片段' },
                    issue: { type: 'string', description: '问题摘要' },
                    suggestion: { type: 'string', description: '修改建议' }
                  },
                  required: ['issue', 'suggestion']
                }
              }
            },
            required: ['items']
          }
        }
      },
      run: function (args) {
        return dg().safeAddComments(args && args.items, null, 'Agent 批量批注');
      }
    },
    {
      hosts: ['wps'],
      schema: {
        type: 'function',
        function: {
          name: 'read_table',
          description: '读取文档中第 table_index 个表格的二维单元格内容（1-based）',
          parameters: {
            type: 'object',
            properties: {
              table_index: { type: 'integer', description: '表格序号（从 1 开始）' },
              max_rows: { type: 'integer', description: '最多读取行数，默认 40' }
            },
            required: ['table_index']
          }
        }
      },
      run: function (args) {
        var doc = getDoc();
        if (!doc) return { error: '未打开 WPS 文字文档' };
        var idx = Number(args && args.table_index) || 1;
        if (!doc.Tables || idx < 1 || idx > doc.Tables.Count) {
          return { error: '表格序号超出范围，当前文档共 ' + (doc.Tables ? doc.Tables.Count : 0) + ' 个表格' };
        }
        var tbl = doc.Tables.Item(idx);
        var rMax = Math.min(tbl.Rows.Count, Number(args && args.max_rows) || 40);
        var cMax = Math.min(tbl.Columns.Count, 20);
        var rows = [];
        for (var r = 1; r <= rMax; r++) {
          var row = [];
          for (var c = 1; c <= cMax; c++) {
            try { row.push(clean(tbl.Cell(r, c).Range.Text)); } catch (e) { row.push(''); }
          }
          rows.push(row);
        }
        return { tableIndex: idx, totalRows: tbl.Rows.Count, totalCols: tbl.Columns.Count, rows: rows };
      }
    },
    {
      hosts: ['wps'],
      schema: {
        type: 'function',
        function: {
          name: 'write_table_cell',
          description: '修改文档中指定表格的单元格文本（自动受保护检测与撤销事务）',
          parameters: {
            type: 'object',
            properties: {
              table_index: { type: 'integer' },
              row: { type: 'integer' },
              col: { type: 'integer' },
              text: { type: 'string' },
              track_changes: { type: 'boolean', description: '是否开启修订留痕，默认 true' }
            },
            required: ['table_index', 'row', 'col', 'text']
          }
        }
      },
      run: function (args) {
        var doc = getDoc();
        if (!doc) return { error: '未打开 WPS 文字文档' };
        try {
          var tbl = doc.Tables.Item(Number(args.table_index));
          var cellRng = tbl.Cell(Number(args.row), Number(args.col)).Range;
          var endPos = cellRng.End > cellRng.Start ? cellRng.End - 1 : cellRng.End;
          return dg().safeWriterReplace(
            { start: cellRng.Start, end: endPos, inTable: true },
            String(args.text || ''),
            args.track_changes !== false,
            '修改表格单元格'
          );
        } catch (e) {
          return { ok: false, error: (e && e.message) ? e.message : String(e) };
        }
      }
    },
    {
      hosts: ['wps'],
      schema: {
        type: 'function',
        function: {
          name: 'replace_selection_tracked',
          description: '以修订留痕方式替换当前选区或指定起止范围文本，遇到编辑受限自动保护不报错崩溃',
          parameters: {
            type: 'object',
            properties: {
              text: { type: 'string', description: '替换后的新文本' },
              start: { type: 'integer', description: '可选起始字符偏移' },
              end: { type: 'integer', description: '可选结束字符偏移' },
              track_changes: { type: 'boolean', description: '是否开启修订留痕，默认 true' }
            },
            required: ['text']
          }
        }
      },
      run: function (args) {
        var app = global.Application;
        var doc = getDoc();
        if (!doc) return { error: '未打开 WPS 文字文档' };
        var sel = app.Selection;
        var target = {
          start: typeof args.start === 'number' ? args.start : sel.Range.Start,
          end: typeof args.end === 'number' ? args.end : sel.Range.End,
          inTable: false
        };
        try { target.inTable = !!sel.Information(12); } catch (e) {}
        return dg().safeWriterReplace(target, String(args.text || ''), args.track_changes !== false, 'Agent 修订替换');
      }
    },
    {
      hosts: ['wps'],
      schema: {
        type: 'function',
        function: {
          name: 'format_paragraph_style',
          description: '设置指定段落的字体、字号、加粗或对齐方式（1-based paragraph_index）',
          parameters: {
            type: 'object',
            properties: {
              paragraph_index: { type: 'integer' },
              font_name: { type: 'string' },
              font_size: { type: 'number' },
              bold: { type: 'boolean' },
              alignment: { type: 'string', enum: ['left', 'center', 'right', 'justify'] }
            },
            required: ['paragraph_index']
          }
        }
      },
      run: function (args) {
        var doc = getDoc();
        if (!doc) return { error: '未打开 WPS 文字文档' };
        var guard = dg().inspectWriterProtection(doc);
        if (!guard.writable && guard.mode !== 'revisions_only') {
          return { ok: false, protected: true, reason: guard.reason };
        }
        try {
          var p = doc.Paragraphs.Item(Number(args.paragraph_index));
          var alignMap = { left: 0, center: 1, right: 2, justify: 3 };
          dg().withUndoRecord('调整段落样式', function () {
            if (args.font_name) p.Range.Font.Name = String(args.font_name);
            if (typeof args.font_size === 'number') p.Range.Font.Size = args.font_size;
            if (typeof args.bold === 'boolean') p.Range.Font.Bold = args.bold ? 1 : 0;
            if (args.alignment && alignMap[args.alignment] !== undefined) {
              p.Alignment = alignMap[args.alignment];
            }
          });
          return { ok: true, paragraphIndex: Number(args.paragraph_index) };
        } catch (e) {
          return { ok: false, error: (e && e.message) ? e.message : String(e) };
        }
      }
    },

    // --- Deterministic Rust Audit (WPS Writer) ---
    {
      hosts: ['wps'],
      schema: {
        type: 'function',
        function: {
          name: 'run_deterministic_audit',
          description: '调用本地 Rust 0ms 确定性硬审计引擎，检查全篇分项求和差错、表格合计不一致、序号断层、空白占位符与中英文括号混用',
          parameters: { type: 'object', properties: {}, required: [] }
        }
      },
      run: function (_args, ctx) {
        var payload = dg().collectWriterAuditPayload();
        if (!payload) return { error: '未打开 WPS 文字文档' };
        return ctx.apiPost('/audit', payload);
      }
    },

    // --- WPS Spreadsheets (3 tools) ---
    {
      hosts: ['et'],
      schema: {
        type: 'function',
        function: {
          name: 'et_read_range',
          description: '读取 WPS 表格指定区域或当前选区的值（如 A1:F20）',
          parameters: {
            type: 'object',
            properties: { address: { type: 'string', description: '可选 A1 区域地址，留空读取当前选区' } }
          }
        }
      },
      run: function (args) {
        var sh = getSheet();
        if (!sh) return { error: '未打开 WPS 表格' };
        var rng = (args && args.address) ? sh.Range(String(args.address)) : global.Application.Selection;
        var rows = [];
        var rMax = Math.min(rng.Rows.Count, 80);
        var cMax = Math.min(rng.Columns.Count, 26);
        for (var r = 1; r <= rMax; r++) {
          var row = [];
          for (var c = 1; c <= cMax; c++) {
            try { row.push(rng.Cells.Item(r, c).Text); } catch (e) { row.push(''); }
          }
          rows.push(row);
        }
        return { sheet: String(sh.Name || ''), address: String(rng.Address || ''), rows: rows };
      }
    },
    {
      hosts: ['et'],
      schema: {
        type: 'function',
        function: {
          name: 'et_write_range',
          description: '从起始单元格起写入二维数据数组到 WPS 表格',
          parameters: {
            type: 'object',
            properties: {
              start_cell: { type: 'string', description: '起始单元格如 A1' },
              rows: { type: 'array', items: { type: 'array', items: { type: 'string' } } }
            },
            required: ['start_cell', 'rows']
          }
        }
      },
      run: function (args) {
        var sh = getSheet();
        if (!sh) return { error: '未打开 WPS 表格' };
        var start = sh.Range(String(args.start_cell));
        var r0 = start.Row, c0 = start.Column;
        var rows = Array.isArray(args.rows) ? args.rows : [];
        for (var r = 0; r < rows.length; r++) {
          var row = Array.isArray(rows[r]) ? rows[r] : [];
          for (var c = 0; c < row.length; c++) {
            sh.Cells.Item(r0 + r, c0 + c).Value2 = row[c];
          }
        }
        return { ok: true, writtenRows: rows.length };
      }
    },
    {
      hosts: ['et'],
      schema: {
        type: 'function',
        function: {
          name: 'et_set_formula',
          description: '在指定单元格写入 Excel/WPS 公式（如 =SUM(B2:B10)）',
          parameters: {
            type: 'object',
            properties: {
              cell: { type: 'string' },
              formula: { type: 'string' }
            },
            required: ['cell', 'formula']
          }
        }
      },
      run: function (args) {
        var sh = getSheet();
        if (!sh) return { error: '未打开 WPS 表格' };
        sh.Range(String(args.cell)).Formula = String(args.formula);
        return { ok: true, cell: String(args.cell), formula: String(args.formula) };
      }
    },

    // --- WPS Presentation (3 tools) ---
    {
      hosts: ['wpp'],
      schema: {
        type: 'function',
        function: {
          name: 'wpp_read_slides',
          description: '读取当前 PPT 所有幻灯片文本与演讲者备注',
          parameters: { type: 'object', properties: {}, required: [] }
        }
      },
      run: function () {
        var pres = getPres();
        if (!pres) return { error: '未打开 WPS 演示' };
        var out = [];
        for (var i = 1; i <= pres.Slides.Count; i++) {
          var sl = pres.Slides.Item(i);
          var texts = [];
          for (var j = 1; j <= sl.Shapes.Count; j++) {
            try {
              var sh = sl.Shapes.Item(j);
              if (sh.HasTextFrame && sh.TextFrame.HasText) {
                var t = clean(sh.TextFrame.TextRange.Text);
                if (t) texts.push({ shapeIndex: j, text: t });
              }
            } catch (e) {}
          }
          var notes = '';
          try { notes = clean(sl.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text); } catch (e) {}
          out.push({ slideIndex: i, shapes: texts, notes: notes });
        }
        return { totalSlides: pres.Slides.Count, slides: out };
      }
    },
    {
      hosts: ['wpp'],
      schema: {
        type: 'function',
        function: {
          name: 'wpp_write_notes',
          description: '写入指定页幻灯片的演讲者备注（1-based slide_index）',
          parameters: {
            type: 'object',
            properties: {
              slide_index: { type: 'integer' },
              notes: { type: 'string' }
            },
            required: ['slide_index', 'notes']
          }
        }
      },
      run: function (args) {
        var pres = getPres();
        if (!pres) return { error: '未打开 WPS 演示' };
        var sl = pres.Slides.Item(Number(args.slide_index));
        sl.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = String(args.notes || '');
        return { ok: true, slideIndex: Number(args.slide_index) };
      }
    },
    {
      hosts: ['wpp'],
      schema: {
        type: 'function',
        function: {
          name: 'wpp_replace_shape_text',
          description: '修改指定幻灯片指定形状的文本内容',
          parameters: {
            type: 'object',
            properties: {
              slide_index: { type: 'integer' },
              shape_index: { type: 'integer' },
              text: { type: 'string' }
            },
            required: ['slide_index', 'shape_index', 'text']
          }
        }
      },
      run: function (args) {
        var pres = getPres();
        if (!pres) return { error: '未打开 WPS 演示' };
        var sh = pres.Slides.Item(Number(args.slide_index)).Shapes.Item(Number(args.shape_index));
        sh.TextFrame.TextRange.Text = String(args.text || '');
        return { ok: true, slideIndex: Number(args.slide_index), shapeIndex: Number(args.shape_index) };
      }
    }
  ];

  function getSchemasForHost(host) {
    var h = host || (dg() ? dg().detectHost() : 'wps');
    var list = [];
    for (var i = 0; i < SCHEMAS.length; i++) {
      if (SCHEMAS[i].hosts.indexOf(h) !== -1) list.push(SCHEMAS[i].schema);
    }
    return list;
  }

  function executeTool(name, args, ctx) {
    for (var i = 0; i < SCHEMAS.length; i++) {
      if (SCHEMAS[i].schema.function.name === name) {
        try {
          var res = SCHEMAS[i].run(args || {}, ctx || {});
          if (res && typeof res.then === 'function') return res;
          return Promise.resolve(res);
        } catch (e) {
          return Promise.resolve({ error: (e && e.message) ? e.message : String(e) });
        }
      }
    }
    return Promise.resolve({ error: '未知工具: ' + name });
  }

  global.WpsAgentTools = {
    getSchemasForHost: getSchemasForHost,
    executeTool: executeTool
  };
})(typeof window !== 'undefined' ? window : globalThis);
