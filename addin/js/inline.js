(function () {
  var BASE = 'http' + '://127.0.0.1:18080';
  var target = null;
  var resultText = '';
  var abortCtrl = null;

  function $(id) { return document.getElementById(id); }
  function getToken() { return window.WPS_AI_TOKEN || ''; }
  function cleanWpsText(raw) {
    return String(raw || '').replace(/\u0007/g, '').replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
  }
  function esc(s) {
    return String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }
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

  function captureTarget() {
    try {
      var app = window.Application;
      var doc = app && app.ActiveDocument;
      if (!doc || !app.Selection) return null;
      var sel = app.Selection;
      var inTable = false;
      try { inTable = !!sel.Information(12); } catch (e) {}
      var txt = cleanWpsText(sel.Text);
      if (txt) {
        return { text: txt, start: sel.Range.Start, end: sel.Range.End, inTable: inTable, dna: captureStyleDna(sel.Range) };
      }
      var pRng = sel.Paragraphs.Item(1).Range;
      var pTxt = cleanWpsText(pRng.Text);
      if (pTxt) {
        var endPos = pRng.End > pRng.Start ? pRng.End - 1 : pRng.End;
        return { text: pTxt, start: pRng.Start, end: endPos, inTable: inTable, dna: captureStyleDna(pRng) };
      }
    } catch (e) {}
    return null;
  }

  function renderDiff(oldStr, newStr) {
    var a = String(oldStr || '').match(/[\u4e00-\u9fa5]|[A-Za-z0-9_]+|\s+|[^\s\u4e00-\u9fa5A-Za-z0-9_]/g) || [];
    var b = String(newStr || '').match(/[\u4e00-\u9fa5]|[A-Za-z0-9_]+|\s+|[^\s\u4e00-\u9fa5A-Za-z0-9_]/g) || [];
    if (a.length * b.length > 120000) { $('diffBox').textContent = newStr; return; }
    var n = a.length, m = b.length;
    var dp = new Array(n + 1);
    for (var i = 0; i <= n; i++) dp[i] = new Uint16Array(m + 1);
    for (var i2 = n - 1; i2 >= 0; i2--) {
      for (var j2 = m - 1; j2 >= 0; j2--) {
        dp[i2][j2] = (a[i2] === b[j2]) ? dp[i2 + 1][j2 + 1] + 1 : Math.max(dp[i2 + 1][j2], dp[i2][j2 + 1]);
      }
    }
    var out = [], x = 0, y = 0;
    while (x < n && y < m) {
      if (a[x] === b[y]) { out.push(esc(a[x])); x++; y++; }
      else if (dp[x + 1][y] >= dp[x][y + 1]) {
        var d = ''; while (x < n && (y >= m || (a[x] !== b[y] && dp[x + 1][y] >= dp[x][y + 1]))) d += a[x++];
        out.push('<span class="diff-del">' + esc(d) + '</span>');
      } else {
        var ad = ''; while (y < m && (x >= n || (a[x] !== b[y] && dp[x][y + 1] > dp[x + 1][y]))) ad += b[y++];
        out.push('<span class="diff-add">' + esc(ad) + '</span>');
      }
    }
    if (x < n) out.push('<span class="diff-del">' + esc(a.slice(x).join('')) + '</span>');
    if (y < m) out.push('<span class="diff-add">' + esc(b.slice(y).join('')) + '</span>');
    $('diffBox').innerHTML = out.join('');
  }

  async function run(task, prompt) {
    if (!target) target = captureTarget();
    if (!target) { $('st').textContent = '未检测到正文选区'; return; }
    if (abortCtrl) abortCtrl.abort();
    abortCtrl = new AbortController();
    resultText = '';
    $('diffBox').textContent = '';
    $('btnAccept').disabled = true;
    $('btnReplace').disabled = true;
    $('st').textContent = '流式生成中...';

    try {
      var resp = await fetch(BASE + '/ai/stream', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'X-WPS-Token': getToken() },
        body: JSON.stringify({ task: task, text: target.text, prompt: prompt || '', lang: 'auto', useRefs: true }),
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
            resultText += ev.delta;
            $('diffBox').textContent = resultText;
            $('diffBox').scrollTop = $('diffBox').scrollHeight;
          }
          if (ev.done && ev.backend) backend = ev.backend;
        }
      }
      renderDiff(target.text, resultText);
      $('btnAccept').disabled = !resultText;
      $('btnReplace').disabled = !resultText;
      $('st').textContent = '完成 · ' + backend + ' · 按 Tab 修订接受';
    } catch (e) {
      if (e.name !== 'AbortError') $('st').textContent = '失败: ' + e.message;
    }
  }

  function apply(track) {
    if (!target || !resultText) return;
    var doc = window.Application && window.Application.ActiveDocument;
    if (!doc) return;
    if (window.DocGuard && window.DocGuard.safeWriterReplace) {
      var res = window.DocGuard.safeWriterReplace(target, resultText, track, '原地改写');
      if (!res.ok) {
        $('st').textContent = res.reason + '（请点击上方文本手动复制）';
        return;
      }
      var out = target.inTable ? resultText.replace(/[\r\n]+$/, '') : resultText;
      applyStyleDna(doc.Range(target.start, target.start + out.length), target.dna);
      window.close();
      return;
    }
    var prev = false;
    if (track) { try { prev = !!doc.TrackRevisions; doc.TrackRevisions = true; } catch (e) {} }
    try {
      var out2 = target.inTable ? resultText.replace(/[\r\n]+$/, '') : resultText;
      var rng = doc.Range(target.start, target.end);
      rng.Text = out2;
      applyStyleDna(doc.Range(target.start, target.start + out2.length), target.dna);
    } finally {
      if (track) { try { doc.TrackRevisions = prev; } catch (e) {} }
    }
    window.close();
  }

  target = captureTarget();
  if (target) {
    $('selPill').textContent = (target.inTable ? '表格选区 · ' : '已锁定 · ') + target.text.length + ' 字';
    $('diffBox').textContent = target.text;
  } else {
    $('selPill').textContent = '未检测到选区';
  }

  document.querySelectorAll('button[data-task]').forEach(function (b) {
    b.onclick = function () { run(b.getAttribute('data-task'), $('cmd').value.trim()); };
  });
  $('btnGo').onclick = function () {
    var c = $('cmd').value.trim();
    run(c ? 'custom' : 'polish', c);
  };
  $('btnAccept').onclick = function () { apply(true); };
  $('btnReplace').onclick = function () { apply(false); };
  $('btnCancel').onclick = function () { window.close(); };

  document.addEventListener('keydown', function (e) {
    if (e.key === 'Escape') { window.close(); }
    else if (e.key === 'Enter' && document.activeElement === $('cmd')) { e.preventDefault(); $('btnGo').click(); }
    else if (e.key === 'Tab' && resultText && !$('btnAccept').disabled) { e.preventDefault(); apply(true); }
  });
})();
