(() => {
  'use strict';

  const API = location.origin;
  const TOKEN = () => window.WPS_AI_TOKEN || '';
  const $ = (id) => document.getElementById(id);

  const state = {
    view: 'work',
    mode: 'auto',
    docName: '',
    host: '',
    paragraphs: 0,
    tables: 0,
    selection: '',
    pinMode: 'smart',
    issues: [],
    tableSummaries: [],
    resolvedSet: new Set(),
    lastAuditDoc: '',
    lastRewriteSource: '',
    busy: false,
  };

  function toast(msg, ms = 2200) {
    const el = $('toast');
    if (!el) return;
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(toast._t);
    toast._t = setTimeout(() => el.classList.remove('show'), ms);
  }

  function escHtml(s) {
    return String(s || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  async function api(path, body = null, method = null) {
    const m = method || (body !== null ? 'POST' : 'GET');
    const headers = { 'x-wps-token': TOKEN() };
    const opts = { method: m, headers };
    if (body !== null) {
      headers['content-type'] = 'application/json';
      opts.body = JSON.stringify(body);
    }
    const resp = await fetch(API + path, opts);
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) throw new Error(data.error || ('HTTP ' + resp.status));
    return data;
  }

  function postNative(cmd) {
    if (window.ipc && typeof window.ipc.postMessage === 'function') {
      window.ipc.postMessage(cmd);
      return true;
    }
    return false;
  }

  // Native file drag-drop hooks invoked by Rust wry
  window.__onNativeDragState = (active) => {
    const ov = $('dropOverlay');
    if (ov) ov.classList.toggle('show', !!active);
  };

  window.__onNativeFileDrop = (filePath) => {
    const ov = $('dropOverlay');
    if (ov) ov.classList.remove('show');
    if (!filePath) return;
    switchView('audit');
    $('refDrawer').classList.add('open');
    $('refPath').value = filePath;
    toast('已加载范本，点击「AI 逐条比对」开始');
  };

  // Filter out self-comment text from selection pill noise
  function isSelfCommentNoise(txt) {
    const t = (txt || '').trim();
    return /^\[(placeholder|punctuation|rmb|entity|diff|date|number)\]/i.test(t)
      || t.includes('建议: 交付前请替换为确定内容');
  }

  // Switch between Work / Audit views
  function switchView(name) {
    state.view = name;
    document.querySelectorAll('.seg-btn').forEach((b) => {
      b.classList.toggle('active', b.dataset.view === name);
    });
    $('viewWork').classList.toggle('active', name === 'work');
    $('viewAudit').classList.toggle('active', name === 'audit');
    if (name === 'audit' && state.issues.length === 0 && state.docName) {
      runAudit(false);
    }
  }

  // Update pin button visuals
  function renderPin() {
    const btn = $('btnPin');
    if (!btn) return;
    const map = { smart: '智能', always: '常驻', off: '不置顶' };
    btn.textContent = map[state.pinMode] || '智能';
    btn.classList.toggle('active', state.pinMode !== 'off');
  }

  // Poll active Office status
  async function syncOfficeStatus(forceAudit = false) {
    try {
      const st = await api('/office/status');
      const isConn = !!(st && (st.active || st.connected));
      if (!isConn) {
        $('docName').textContent = '等待连接 Word / WPS...';
        $('docMeta').textContent = '打开任意文档后自动同步';
        $('hostBadge').textContent = 'W';
        $('hostBadge').className = 'host-badge idle';
        return;
      }
      const prevDoc = state.docName;
      state.docName = st.docName || '未命名文档';
      state.host = st.host || 'word';
      state.paragraphs = st.paragraphs || 0;
      state.tables = st.tables || 0;
      const rawSel = (st.selectionText || st.selection || '').trim();
      state.selection = isSelfCommentNoise(rawSel) ? '' : rawSel;

      $('docName').textContent = state.docName;
      $('docName').title = state.docName;
      $('docMeta').textContent = `${state.paragraphs} 段 · ${state.tables} 表${st.writable === false ? ' · 只读' : ''}`;

      const badge = $('hostBadge');
      if (state.host === 'excel') {
        badge.textContent = 'X';
        badge.className = 'host-badge excel';
      } else if (state.host === 'ppt') {
        badge.textContent = 'P';
        badge.className = 'host-badge ppt';
      } else {
        badge.textContent = 'W';
        badge.className = 'host-badge';
      }

      const pill = $('selPill');
      const selEl = $('selText');
      if (state.selection) {
        pill.classList.add('has-sel');
        const preview = state.selection.replace(/\s+/g, ' ').slice(0, 38);
        selEl.innerHTML = `<b>已选 ${state.selection.length} 字</b> · ${escHtml(preview)}${state.selection.length > 38 ? '…' : ''}`;
      } else {
        pill.classList.remove('has-sel');
        selEl.textContent = '未选中正文，可直接提问或点击下方脉搏卡处理问题';
      }

      if ((state.docName && state.docName !== prevDoc && state.docName !== state.lastAuditDoc) || forceAudit) {
        state.lastAuditDoc = state.docName;
        runAudit(true);
      }
    } catch (_) {
      // silent during transient poll
    }
  }

  // Run 0ms deterministic audit and populate both Document Pulse & Audit Stream
  async function runAudit(silent = false) {
    try {
      if (!silent) $('pulseTitle').textContent = '文档脉搏 · 扫描中...';
      const res = await api('/office/audit', {});
      const list = Array.isArray(res.issues) ? res.issues : [];
      state.issues = list.map((it, idx) => ({ ...it, _id: idx }));
      state.tableSummaries = Array.isArray(res.tableSummaries) ? res.tableSummaries : [];
      state.resolvedSet.clear();
      renderPulse();
      renderAuditList();
      if (!silent) toast(`扫描完成，发现 ${state.issues.length} 项`);
    } catch (e) {
      $('pulseTitle').textContent = '文档脉搏 · 暂未连接 Word';
      if (!silent) toast('体检失败: ' + e.message);
    }
  }

  function remainingIssues() {
    return state.issues.filter((it) => !state.resolvedSet.has(it._id));
  }

  function fixableIssues() {
    return remainingIssues().filter((it) => it.fixable && it.quote && typeof it.replacement === 'string');
  }

  function renderPulse() {
    const rem = remainingIssues();
    const fixable = fixableIssues();
    const ph = rem.filter((i) => i.kind === 'placeholder');
    const errs = rem.filter((i) => i.severity === 'error');

    const dot = $('pulseDot');
    const title = $('pulseTitle');
    const stats = $('pulseStats');
    const actions = $('pulseActions');
    const badge = $('auditBadge');

    badge.textContent = String(rem.length);
    badge.classList.toggle('hidden', state.issues.length === 0);
    badge.classList.toggle('ok', rem.length === 0 && state.issues.length > 0);

    if (rem.length === 0) {
      dot.className = 'pulse-dot';
      title.textContent = state.issues.length > 0 ? '文档脉搏 · 全部问题已清零' : '文档脉搏 · 状态良好';
    } else if (errs.length > 0) {
      dot.className = 'pulse-dot err';
      title.textContent = `文档脉搏 · 待处理 ${rem.length} 项`;
    } else {
      dot.className = 'pulse-dot warn';
      title.textContent = `文档脉搏 · 待处理 ${rem.length} 项`;
    }

    const chips = [];
    if (errs.length > 0) chips.push(`<span class="stat-chip err">高危 ${errs.length}</span>`);
    if (fixable.length > 0) chips.push(`<span class="stat-chip fix">可一键修复 ${fixable.length}</span>`);
    if (ph.length > 0) chips.push(`<span class="stat-chip ph">待填占位符 ${ph.length}</span>`);
    if (chips.length === 0) chips.push('<span class="stat-chip fix">0 处明显格式或占位符问题</span>');
    stats.innerHTML = chips.join('');

    actions.innerHTML = '';
    if (rem.length > 0) {
      const btnGo = document.createElement('button');
      btnGo.className = 'btn primary sm';
      btnGo.textContent = `进入审校消项 (${rem.length})`;
      btnGo.onclick = () => switchView('audit');
      actions.appendChild(btnGo);
    }
    if (fixable.length > 0) {
      const btnFix = document.createElement('button');
      btnFix.className = 'btn ok sm';
      btnFix.textContent = `一键修复格式 (${fixable.length})`;
      btnFix.onclick = () => runBatchFix();
      actions.appendChild(btnFix);
    }

    // Table jump strip
    const tStrip = $('tableStrip');
    if (state.tableSummaries.length > 0) {
      tStrip.style.display = 'flex';
      tStrip.innerHTML = '';
      state.tableSummaries.slice(0, 8).forEach((t) => {
        const b = document.createElement('button');
        b.className = 'tbl-chip';
        const idx = t.tableIndex || t.index || 1;
        b.textContent = `表 ${idx} (${t.rows || '?'}×${t.cols || '?'})`;
        b.title = t.preview || `跳转到第 ${idx} 个表格`;
        b.onclick = () => jumpToOffice(0, idx, '');
        tStrip.appendChild(b);
      });
    } else {
      tStrip.style.display = 'none';
    }
  }

  // Highlight quote inside context snippet
  function highlightContext(ctx, quote) {
    const raw = ctx || quote || '';
    if (!quote) return escHtml(raw);
    const idx = raw.indexOf(quote);
    if (idx < 0) return `<mark>${escHtml(quote)}</mark>`;
    return escHtml(raw.slice(0, idx))
      + `<mark>${escHtml(quote)}</mark>`
      + escHtml(raw.slice(idx + quote.length));
  }

  function renderAuditList() {
    const total = state.issues.length;
    const done = state.resolvedSet.size;
    $('progText').textContent = `已处理 ${done} / ${total}`;
    $('progFill').style.width = total > 0 ? `${Math.round((done / total) * 100)}%` : '0%';

    const fixable = fixableIssues();
    const btnBatch = $('btnBatchFix');
    if (fixable.length > 0) {
      btnBatch.style.display = 'inline-flex';
      btnBatch.textContent = `一键修复全部格式 (${fixable.length})`;
    } else {
      btnBatch.style.display = 'none';
    }

    const box = $('issueList');
    box.innerHTML = '';
    if (total === 0) {
      box.innerHTML = '<div style="text-align:center;color:var(--muted);padding:32px 12px">当前文档未检出待处理项，可点击上方「参考范本比对」进行 AI 逐条核对</div>';
      return;
    }

    // Sort unresolved first
    const ordered = [...state.issues].sort((a, b) => {
      const ra = state.resolvedSet.has(a._id) ? 1 : 0;
      const rb = state.resolvedSet.has(b._id) ? 1 : 0;
      return ra - rb;
    });

    ordered.forEach((it) => {
      const isDone = state.resolvedSet.has(it._id);
      const card = document.createElement('div');
      card.className = 'issue-card' + (it.severity === 'error' ? ' err' : '') + (isDone ? ' resolved' : '');

      const catLabel = it.categoryLabel || (it.category === 'diff' ? '范本差异' : it.category || '提醒');
      const locText = it.paragraphIndex > 0
        ? `第 ${it.paragraphIndex} 段`
        : (it.tableIndex > 0 ? `表 ${it.tableIndex}` : '全文定位');

      card.innerHTML = `
        <div class="issue-head">
          <div class="issue-tags">
            <span class="cat-tag">${escHtml(isDone ? '已处理' : catLabel)}</span>
            <span class="loc-tag">${escHtml(locText)}</span>
          </div>
          <span style="font-size:11px;color:var(--muted)">点击定位</span>
        </div>
        <div class="ctx-box">${highlightContext(it.context, it.quote)}</div>
        <div class="issue-msg">${escHtml(it.message || '')}</div>
        ${it.suggestion ? `<div class="issue-sug">${escHtml(it.suggestion)}</div>` : ''}
      `;

      // Click card body -> COM jump to exact paragraph/quote in Word
      card.addEventListener('click', (ev) => {
        if (ev.target.closest('button, input')) return;
        jumpToOffice(it.paragraphIndex || 0, it.tableIndex || 0, it.quote || '');
      });

      const foot = document.createElement('div');
      foot.className = 'issue-foot';

      if (!isDone) {
        if (it.fixable && it.quote && typeof it.replacement === 'string') {
          const bFix = document.createElement('button');
          bFix.className = 'btn ok sm';
          bFix.textContent = '一键修订修复';
          bFix.onclick = async () => {
            bFix.disabled = true;
            try {
              await api('/office/fix', {
                paragraphIndex: it.paragraphIndex || 0,
                quote: it.quote,
                replacement: it.replacement,
                trackChanges: true,
              });
              state.resolvedSet.add(it._id);
              $('btnAuditUndo').style.display = 'inline-flex';
              renderPulse();
              renderAuditList();
              toast('已以修订模式原地修复');
            } catch (e) {
              toast('修复失败: ' + e.message);
              bFix.disabled = false;
            }
          };
          foot.appendChild(bFix);
        } else if (it.kind === 'placeholder' && it.quote) {
          const inp = document.createElement('input');
          inp.className = 'fill-inp';
          inp.placeholder = `填入替换「${it.quote}」的内容...`;
          const bFill = document.createElement('button');
          bFill.className = 'btn primary sm';
          bFill.textContent = '原地填入';
          const doFill = async () => {
            const val = inp.value.trim();
            if (!val) { inp.focus(); return; }
            bFill.disabled = true;
            try {
              await api('/office/fix', {
                paragraphIndex: it.paragraphIndex || 0,
                quote: it.quote,
                replacement: val,
                trackChanges: true,
              });
              state.resolvedSet.add(it._id);
              $('btnAuditUndo').style.display = 'inline-flex';
              renderPulse();
              renderAuditList();
              toast('已原地填入并保留修订痕迹');
            } catch (e) {
              toast('填入失败: ' + e.message);
              bFill.disabled = false;
            }
          };
          bFill.onclick = doFill;
          inp.addEventListener('keydown', (e) => { if (e.key === 'Enter') doFill(); });
          foot.appendChild(inp);
          foot.appendChild(bFill);
        }

        const bCom = document.createElement('button');
        bCom.className = 'btn sm';
        bCom.textContent = '批注';
        bCom.onclick = async () => {
          bCom.disabled = true;
          try {
            await api('/office/comment', {
              quote: it.quote || '',
              comment: `[${catLabel}] ${it.message}${it.suggestion ? ' | ' + it.suggestion : ''}`,
            });
            state.resolvedSet.add(it._id);
            renderPulse();
            renderAuditList();
            toast('已添加 Word 批注');
          } catch (e) {
            toast('批注失败: ' + e.message);
            bCom.disabled = false;
          }
        };
        foot.appendChild(bCom);

        const bSkip = document.createElement('button');
        bSkip.className = 'btn sm';
        bSkip.textContent = '忽略';
        bSkip.onclick = () => {
          state.resolvedSet.add(it._id);
          renderPulse();
          renderAuditList();
        };
        foot.appendChild(bSkip);
      } else {
        const bUndo = document.createElement('button');
        bUndo.className = 'btn sm';
        bUndo.textContent = '恢复待处理';
        bUndo.onclick = () => {
          state.resolvedSet.delete(it._id);
          renderPulse();
          renderAuditList();
        };
        foot.appendChild(bUndo);
      }

      card.appendChild(foot);
      box.appendChild(card);
    });
  }

  async function jumpToOffice(paragraphIndex, tableIndex, quote) {
    try {
      await api('/office/jump', { paragraphIndex, tableIndex, quote });
      toast(tableIndex > 0 ? `已定位到表 ${tableIndex}` : (paragraphIndex > 0 ? `已定位到第 ${paragraphIndex} 段` : '已在文档中高亮定位'));
    } catch (e) {
      toast('定位失败: ' + e.message);
    }
  }

  async function runBatchFix() {
    const list = fixableIssues();
    if (list.length === 0) return;
    try {
      const items = list.map((i) => ({
        paragraphIndex: i.paragraphIndex || 0,
        quote: i.quote,
        replacement: i.replacement,
      }));
      const res = await api('/office/batch-fix', { items, trackChanges: true });
      list.forEach((i) => state.resolvedSet.add(i._id));
      $('btnAuditUndo').style.display = 'inline-flex';
      renderPulse();
      renderAuditList();
      toast(`已原子修订修复 ${res.fixed || list.length} 处格式问题`);
    } catch (e) {
      toast('批量修复失败: ' + e.message);
    }
  }

  // Render AI response with clickable [P123] / [T6] / [T6:R2:C4] coordinate pills
  function setAiMessageHtml(bodyEl, rawText, idxMeta = null) {
    bodyEl.dataset.rawText = rawText || '';
    const escaped = escHtml(rawText || '');
    const withCites = escaped.replace(/\[(P(\d+)|T(\d+)(?::R\d+)?(?::C\d+)?)\]/g, (_m, full, pNum, tNum) => {
      if (pNum) {
        return `<button type="button" class="cite-pill" data-p="${pNum}" title="跳转到第 ${pNum} 段">第 ${pNum} 段</button>`;
      }
      if (tNum) {
        return `<button type="button" class="cite-pill" data-t="${tNum}" title="跳转到表 ${tNum}">表 ${tNum}</button>`;
      }
      return escHtml(full);
    });
    const badgeHtml = idxMeta && idxMeta.indexUsed
      ? `<div class="idx-badge">索引取证 · 省 ${idxMeta.tokenSavedPct || 0}% Token</div>\n`
      : '';
    bodyEl.innerHTML = badgeHtml + withCites;
    bodyEl.querySelectorAll('.cite-pill').forEach((btn) => {
      btn.onclick = () => {
        const p = Number(btn.dataset.p || 0);
        const t = Number(btn.dataset.t || 0);
        jumpToOffice(p, t, '');
      };
    });
  }

  function getMsgPlainText(bodyEl) {
    return bodyEl.dataset.rawText || bodyEl.textContent || '';
  }

  // Chat & AI Rewrite
  function appendMsg(role, text, isRewrite = false) {
    $('pulseCard').classList.add('compact');
    const div = document.createElement('div');
    div.className = 'msg ' + role;
    const body = document.createElement('div');
    body.className = 'msg-body';
    body.dataset.rawText = text || '';
    body.textContent = text;
    div.appendChild(body);

    if (role === 'ai') {
      if (isRewrite) {
        const tones = document.createElement('div');
        tones.className = 'tone-row';
        [
          ['更强硬', '将上述改写调整为更强硬严谨的商务与法务语气，仅输出改写正文'],
          ['更委婉', '将上述改写调整为更委婉得体的沟通语气，仅输出改写正文'],
          ['更简短', '将上述改写压缩精简 30%，保留核心要点，仅输出改写正文'],
        ].forEach(([lbl, p]) => {
          const tb = document.createElement('button');
          tb.className = 'tone-pill';
          tb.textContent = lbl;
          tb.onclick = () => runAi(p, getMsgPlainText(body), true);
          tones.appendChild(tb);
        });
        div.appendChild(tones);
      }

      const tools = document.createElement('div');
      tools.className = 'msg-tools';

      const bWrite = document.createElement('button');
      bWrite.className = 'btn primary sm';
      bWrite.textContent = '修订写回';
      bWrite.onclick = async () => {
        bWrite.disabled = true;
        try {
          await api('/office/replace', { text: getMsgPlainText(body), trackChanges: true });
          bWrite.textContent = '已写回';
          const bUndo = document.createElement('button');
          bUndo.className = 'btn sm';
          bUndo.textContent = '撤回';
          bUndo.onclick = async () => {
            try {
              await api('/office/undo', { steps: 1 });
              bUndo.remove();
              bWrite.disabled = false;
              bWrite.textContent = '修订写回';
              toast('已撤回 Word 中的上次写回');
            } catch (e) { toast('撤回失败: ' + e.message); }
          };
          tools.appendChild(bUndo);
          toast('已以修订模式写回 Word');
        } catch (e) {
          toast('写回失败: ' + e.message);
          bWrite.disabled = false;
        }
      };

      const bCom = document.createElement('button');
      bCom.className = 'btn sm';
      bCom.textContent = '加批注';
      bCom.onclick = async () => {
        try {
          await api('/office/comment', { quote: state.selection.slice(0, 30), comment: getMsgPlainText(body) });
          toast('已插入批注');
        } catch (e) { toast('批注失败: ' + e.message); }
      };

      const bCopy = document.createElement('button');
      bCopy.className = 'btn sm';
      bCopy.textContent = '复制';
      bCopy.onclick = () => {
        navigator.clipboard.writeText(getMsgPlainText(body)).then(() => toast('已复制'));
      };

      tools.appendChild(bWrite);
      tools.appendChild(bCom);
      tools.appendChild(bCopy);
      div.appendChild(tools);
    }

    $('chatList').appendChild(div);
    $('workScroll').scrollTop = $('workScroll').scrollHeight;
    return body;
  }

  async function runAi(promptText, sourceText = '', isRewrite = false) {
    if (state.busy) return;
    state.busy = true;
    const src = sourceText || state.selection;
    appendMsg('user', promptText);
    const aiBody = appendMsg('ai', '思考中...', isRewrite);

    try {
      const useAgent = state.mode === 'agent';
      if (useAgent) {
        const res = await api('/agent/turn', {
          prompt: promptText,
          docName: state.docName,
          selection: src,
        });
        setAiMessageHtml(aiBody, res.reply || res.text || '已完成', null);
      } else {
        const res = await api('/ai', {
          task: isRewrite ? 'rewrite' : 'custom',
          prompt: promptText,
          text: src,
          lang: 'zh-CN',
          doc_outline: state.docName,
          use_refs: false,
        });
        setAiMessageHtml(aiBody, res.text || '无返回内容', res);
      }
      $('workScroll').scrollTop = $('workScroll').scrollHeight;
    } catch (e) {
      aiBody.textContent = '执行失败: ' + e.message;
    } finally {
      state.busy = false;
    }
  }

  // Settings drawer
  async function openSettings() {
    $('drawerMask').classList.add('open');
    $('settingsDrawer').classList.add('open');
    try {
      const [cfg, auto, health] = await Promise.all([
        api('/config'),
        api('/autostart'),
        api('/health'),
      ]);
      const cloud = cfg.cloud || {};
      $('cfgBaseUrl').value = cloud.base_url || '';
      $('cfgModel').value = cloud.model || '';
      $('cfgVision').value = cloud.vision_model || '';
      $('cfgKey').value = cloud.api_key || '';
      renderAutostartBtn(!!auto.enabled);
      $('verFoot').textContent = `WPS AI Kit v${health.version || '4.0.0'} · ${health.nativeWebview ? 'Native WebView2' : 'Companion'}`;
    } catch (_) {}
  }

  function closeSettings() {
    $('drawerMask').classList.remove('open');
    $('settingsDrawer').classList.remove('open');
  }

  function renderAutostartBtn(enabled) {
    const b = $('btnAutostart');
    b.textContent = enabled ? '已开启' : '未开启';
    b.className = enabled ? 'btn ok sm' : 'btn sm';
  }

  // Bind all UI events
  function initEvents() {
    // Native frameless drag
    $('dragArea').addEventListener('mousedown', (e) => {
      if (e.button !== 0) return;
      if (!postNative('drag')) {
        api('/office/drag', {}).catch(() => {});
      }
    });

    $('btnDock').onclick = () => {
      if (!postNative('dock')) api('/office/dock', {}).catch(() => {});
      toast('已贴边吸附');
    };

    $('btnPin').onclick = async () => {
      try {
        const res = await api('/office/pin', {});
        state.pinMode = res.mode || 'smart';
        renderPin();
        toast(state.pinMode === 'always' ? '已常驻置顶' : (state.pinMode === 'smart' ? '已切换智能置顶' : '已取消置顶'));
      } catch (_) {}
    };

    $('btnHide').onclick = () => {
      if (!postNative('hide')) api('/office/hide', {}).catch(() => {});
    };

    $('btnSettings').onclick = openSettings;
    $('btnCloseSettings').onclick = closeSettings;
    $('drawerMask').onclick = closeSettings;

    // 2-mode switcher
    document.querySelectorAll('.seg-btn').forEach((b) => {
      b.onclick = () => switchView(b.dataset.view);
    });

    // Selection & Pulse buttons
    $('btnSyncSel').onclick = () => syncOfficeStatus(false).then(() => toast('已同步选区'));
    $('btnPulseRefresh').onclick = () => runAudit(false);
    $('btnRescan').onclick = () => runAudit(false);

    // Quick action chips
    document.querySelectorAll('.q-chip').forEach((b) => {
      b.onclick = async () => {
        const act = b.dataset.act;
        if (act === 'audit') {
          switchView('audit');
          runAudit(false);
          return;
        }
        if (act === 'ocr') {
          try {
            const r = await api('/ocr/clipboard', {});
            appendMsg('ai', r.text || '剪贴板未检测到图片文字', false);
          } catch (e) { toast('OCR 失败: ' + e.message); }
          return;
        }
        await syncOfficeStatus(false);
        if (!state.selection) {
          toast('请先在 Word 中选中一段文字');
          return;
        }
        const prompts = {
          polish: '请在不改变原意的前提下，用专业流畅的中文公文/商务风格润色下面段落，仅输出润色后正文',
          shorten: '请将下面段落精简压缩约 35%，保留全部关键数字与事实，仅输出精简后正文',
          formal: '请将下面内容改写为严谨规范的合同/制度条款表述，仅输出条款正文',
          risk: '请以法务审校视角指出下面条款中的潜在风险、模糊权责与修改建议',
        };
        runAi(prompts[act] || prompts.polish, state.selection, act !== 'risk');
      };
    });

    // Composer mode pills & send
    document.querySelectorAll('.m-pill').forEach((b) => {
      b.onclick = () => {
        state.mode = b.dataset.mode;
        document.querySelectorAll('.m-pill').forEach((x) => x.classList.toggle('active', x === b));
      };
    });

    const input = $('promptInput');
    const doSend = () => {
      const q = input.value.trim();
      if (!q) return;
      input.value = '';
      runAi(q, state.selection, state.mode === 'rewrite');
    };
    $('btnSend').onclick = doSend;
    input.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && !e.shiftKey && !e.ctrlKey) {
        e.preventDefault();
        doSend();
      } else if (e.key === 'Enter' && e.ctrlKey) {
        e.preventDefault();
        const lastBtn = document.querySelector('#chatList .msg.ai:last-child .btn.primary');
        if (lastBtn) lastBtn.click();
      }
    });

    // Audit toolbar
    $('btnBatchFix').onclick = runBatchFix;
    $('btnToggleRef').onclick = () => $('refDrawer').classList.toggle('open');
    $('btnPickRef').onclick = async () => {
      try {
        const r = await api('/office/pick-file', {});
        if (r.ok && r.path) $('refPath').value = r.path;
      } catch (e) { toast('选择文件失败: ' + e.message); }
    };
    $('btnRunCompare').onclick = async () => {
      const refPath = $('refPath').value.trim();
      const refText = $('refText').value.trim();
      if (!refPath && !refText) { toast('请先拖入文件、选择文件或粘贴条款'); return; }
      const btn = $('btnRunCompare');
      btn.disabled = true;
      btn.textContent = 'AI 逐条比对中...';
      try {
        const res = await api('/office/compare-ref', { refPath, refText });
        const diffs = Array.isArray(res.issues) ? res.issues : [];
        const baseId = state.issues.length;
        diffs.forEach((d, i) => {
          state.issues.unshift({
            ...d,
            category: 'diff',
            categoryLabel: '范本差异',
            kind: 'data',
            paragraphIndex: d.paragraphIndex || 0,
            context: d.quote || '',
            _id: baseId + i,
          });
        });
        $('refDrawer').classList.remove('open');
        renderPulse();
        renderAuditList();
        toast(`比对完成，新增 ${diffs.length} 项差异`);
      } catch (e) {
        toast('比对失败: ' + e.message);
      } finally {
        btn.disabled = false;
        btn.textContent = 'AI 逐条比对并加入审校清单';
      }
    };

    $('btnCommentAll').onclick = async () => {
      const rem = remainingIssues();
      if (rem.length === 0) { toast('没有待批注项'); return; }
      let ok = 0;
      for (const it of rem.slice(0, 20)) {
        try {
          await api('/office/comment', {
            quote: it.quote || '',
            comment: `[${it.categoryLabel || it.category}] ${it.message}`,
          });
          ok++;
        } catch (_) {}
      }
      toast(`已写入 ${ok} 条批注`);
    };

    $('btnAuditUndo').onclick = async () => {
      try {
        await api('/office/undo', { steps: 1 });
        toast('已撤回 Word 中的上次修复');
        runAudit(true);
      } catch (e) { toast('撤回失败: ' + e.message); }
    };

    // Settings actions
    $('btnAutostart').onclick = async () => {
      try {
        const r = await api('/autostart', {});
        renderAutostartBtn(!!r.enabled);
        toast(r.enabled ? '已开启开机自启' : '已关闭开机自启');
      } catch (e) { toast('设置失败: ' + e.message); }
    };

    $('btnSaveCfg').onclick = async () => {
      try {
        const cur = await api('/config');
        cur.provider = 'cloud';
        cur.cloud = {
          ...(cur.cloud || {}),
          base_url: $('cfgBaseUrl').value.trim(),
          model: $('cfgModel').value.trim(),
          vision_model: $('cfgVision').value.trim(),
          api_key: $('cfgKey').value.trim(),
        };
        await api('/config', cur);
        $('cfgStatus').textContent = '已保存并热生效';
        toast('配置已热生效');
      } catch (e) { $('cfgStatus').textContent = '保存失败: ' + e.message; }
    };

    $('btnTestCfg').onclick = async () => {
      $('cfgStatus').textContent = '测试连接中...';
      try {
        const r = await api('/ai/test', {});
        $('cfgStatus').textContent = r.ok ? `连接正常 (${r.latencyMs || 0}ms)` : (r.error || '连接失败');
      } catch (e) { $('cfgStatus').textContent = '连接失败: ' + e.message; }
    };

    // Global Esc: close drawer if open, otherwise hide window
    window.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        if ($('settingsDrawer').classList.contains('open')) {
          closeSettings();
        } else if (!postNative('hide')) {
          api('/office/hide', {}).catch(() => {});
        }
      }
    });
  }

  // Boot
  initEvents();
  api('/office/pin').then((r) => { state.pinMode = r.mode || 'smart'; renderPin(); }).catch(() => {});
  syncOfficeStatus(true);
  setInterval(() => syncOfficeStatus(false), 1800);
})();
