// WpsLocalTools v2.0 TaskPane: token-authenticated OCR + safe-preview AI
var LOCAL_API = "http://127.0.0.1:18080";
var LAST_REQ_TS = 0;

function setStatus(msg) {
    var el = document.getElementById("status");
    if (el) el.textContent = msg || "";
}

function switchTab(name) {
    var isAi = name === "ai";
    document.getElementById("tabOcr").className = isAi ? "tab" : "tab active";
    document.getElementById("tabAi").className = isAi ? "tab active" : "tab";
    document.getElementById("panelOcr").className = isAi ? "panel" : "panel active";
    document.getElementById("panelAi").className = isAi ? "panel active" : "panel";
}

function apiPost(endpoint, payload, onOk, onErr) {
    var xhr = new XMLHttpRequest();
    xhr.open("POST", LOCAL_API + endpoint, true);
    xhr.setRequestHeader("Content-Type", "application/json; charset=utf-8");
    xhr.setRequestHeader("X-Wps-Token", window.WPS_LOCAL_TOKEN || "");
    xhr.timeout = 300000;
    xhr.onload = function () {
        if (xhr.status >= 200 && xhr.status < 300) {
            try { onOk(JSON.parse(xhr.responseText)); } catch (e) { onErr("响应解析失败"); }
            return;
        }
        var m = xhr.responseText;
        try { m = JSON.parse(xhr.responseText).error || m; } catch (e) { }
        onErr("(" + xhr.status + ") " + m);
    };
    xhr.onerror = function () { onErr("本地服务未启动（双击 wps-ai-kit.exe）"); };
    xhr.ontimeout = function () { onErr("请求超时"); };
    xhr.send(JSON.stringify(payload || {}));
}

function getSelectedText() {
    var app = window.Application;
    if (!app || !app.ActiveDocument) return "";
    try { return (app.Selection && app.Selection.Text) ? String(app.Selection.Text) : ""; } catch (e) { return ""; }
}

function insertAtCursor(text) {
    var app = window.Application;
    if (!app || !app.ActiveDocument) return false;
    try {
        if (app.Selection && typeof app.Selection.TypeText === "function") {
            app.Selection.TypeText(text);
            return true;
        }
    } catch (e) { }
    try { app.Selection.Range.Text = text; return true; } catch (e2) { }
    return false;
}

function replaceSelection(text) {
    var app = window.Application;
    if (!app || !app.ActiveDocument) return false;
    try { app.Selection.Range.Text = text; return true; } catch (e) { }
    try { app.Selection.Text = text; return true; } catch (e2) { }
    return false;
}

function insertAfterSelection(text) {
    var app = window.Application;
    if (!app || !app.ActiveDocument) return false;
    try {
        var r = app.Selection.Range;
        r.Collapse(0); // wdCollapseEnd
        r.Text = "\r" + text;
        return true;
    } catch (e) { }
    return insertAtCursor("\r" + text);
}

function copyText(el) {
    if (!el || !el.value) return;
    el.select();
    try { document.execCommand("copy"); setStatus("已复制到剪贴板"); } catch (e) { setStatus("复制失败"); }
}

function runAiTask(task, sourceText, customPrompt) {
    var text = sourceText !== undefined ? sourceText : getSelectedText();
    if (!text || !text.replace(/[\s\r\n]/g, "")) {
        setStatus("请先在文档中选中文字");
        return;
    }
    switchTab("ai");
    setStatus("正在处理…");
    apiPost("/ai", { task: task, text: text, lang: "auto", prompt: customPrompt || "" }, function (res) {
        document.getElementById("aiOut").value = res.text || "";
        if (res.backend) document.getElementById("backendInfo").textContent = res.backend;
        setStatus("已完成，确认后点替换或插入");
    }, function (err) {
        setStatus("处理失败：" + err);
    });
}

// Tab buttons
document.getElementById("tabOcr").onclick = function () { switchTab("ocr"); };
document.getElementById("tabAi").onclick = function () { switchTab("ai"); };

// OCR actions
document.getElementById("btnOcrClip").onclick = function () {
    setStatus("正在识别剪贴板…");
    apiPost("/ocrclip", {}, function (res) {
        document.getElementById("ocrOut").value = res.text || "";
        setStatus("识别完成（" + (res.lines || []).length + " 行，" + (res.source || "clipboard") + "）");
    }, function (err) { setStatus("识别失败：" + err); });
};

document.getElementById("btnOcrPath").onclick = function () {
    var p = (document.getElementById("path").value || "").trim();
    if (!p) { setStatus("请先填入图片路径"); return; }
    setStatus("正在识别…");
    apiPost("/ocrpath", { path: p }, function (res) {
        document.getElementById("ocrOut").value = res.text || "";
        setStatus("识别完成（" + (res.lines || []).length + " 行）");
    }, function (err) { setStatus("识别失败：" + err); });
};

document.getElementById("btnOcrFile").onclick = function () {
    document.getElementById("file").click();
};
document.getElementById("file").onchange = function () {
    var f = this.files[0];
    if (!f) return;
    setStatus("正在识别 " + f.name + " …");
    var reader = new FileReader();
    reader.onload = function () {
        var b64 = String(reader.result).split(",")[1] || "";
        apiPost("/ocr", { name: f.name, data: b64 }, function (res) {
            document.getElementById("ocrOut").value = res.text || "";
            setStatus("识别完成（" + (res.lines || []).length + " 行）");
        }, function (err) { setStatus("识别失败：" + err); });
    };
    reader.readAsDataURL(f);
};

document.getElementById("btnOcrProof").onclick = function () {
    var t = (document.getElementById("ocrOut").value || "").trim();
    if (!t) { setStatus("没有可校对的识别结果"); return; }
    setStatus("正在 AI 校对…");
    apiPost("/ai", { task: "proofread", text: t }, function (res) {
        document.getElementById("ocrOut").value = res.text || t;
        if (res.backend) document.getElementById("backendInfo").textContent = res.backend;
        setStatus("校对完成");
    }, function (err) { setStatus("校对失败：" + err); });
};

document.getElementById("btnOcrInsert").onclick = function () {
    var t = document.getElementById("ocrOut").value || "";
    if (!t.trim()) { setStatus("没有可插入的文字"); return; }
    setStatus(insertAtCursor(t) ? "已插入到光标处" : "插入失败，请先点击文档光标");
};
document.getElementById("btnOcrCopy").onclick = function () { copyText(document.getElementById("ocrOut")); };

// AI actions
var taskBtns = document.querySelectorAll("button[data-task]");
for (var i = 0; i < taskBtns.length; i++) {
    taskBtns[i].onclick = function () { runAiTask(this.getAttribute("data-task")); };
}
document.getElementById("btnCustomRun").onclick = function () {
    var p = (document.getElementById("customPrompt").value || "").trim();
    if (!p) { setStatus("请先输入自定义指令"); return; }
    runAiTask("custom", undefined, p);
};
document.getElementById("btnAiReplace").onclick = function () {
    var t = document.getElementById("aiOut").value || "";
    if (!t.trim()) { setStatus("没有可写入的内容"); return; }
    setStatus(replaceSelection(t) ? "已替换选区" : "替换失败");
};
document.getElementById("btnAiInsert").onclick = function () {
    var t = document.getElementById("aiOut").value || "";
    if (!t.trim()) { setStatus("没有可插入的内容"); return; }
    setStatus(insertAfterSelection(t) ? "已插入到选区下方" : "插入失败");
};
document.getElementById("btnAiCopy").onclick = function () { copyText(document.getElementById("aiOut")); };

document.getElementById("btnUnload").onclick = function () {
    apiPost("/unload", {}, function () { setStatus("已卸载本地模型并释放显存"); }, function (e) { setStatus(e); });
};

// Poll Ribbon trigger requests from PluginStorage
function checkRibbonRequest() {
    try {
        var raw = window.Application && window.Application.PluginStorage.getItem("wpsLocal_req");
        if (!raw) return;
        var req = JSON.parse(raw);
        if (!req || !req.ts || req.ts <= LAST_REQ_TS) return;
        LAST_REQ_TS = req.ts;
        if (req.tab) switchTab(req.tab);
        if (req.task) runAiTask(req.task);
    } catch (e) { }
}
checkRibbonRequest();
setInterval(checkRibbonRequest, 400);
