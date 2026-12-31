// WpsLocalTools v2.0 Ribbon handler: opens unified TaskPane for safe preview-before-apply
var LOCAL_IMAGE = "images/local.svg";

function OnAddinLoad(ribbonUI) {
    window.Application.ribbonUI = ribbonUI;
    return true;
}

function GetImage(control) {
    var map = {
        btnOcrPane: "images/ocr.svg",
        btnTranslate: "images/translate.svg",
        btnPolish: "images/polish.svg",
        btnOutline: "images/outline.svg",
        btnSummary: "images/summary.svg"
    };
    return map[control.Id] || LOCAL_IMAGE;
}

function GetUrlPath() {
    var e = document.location.toString();
    if (decodeURI(e).indexOf("/") !== -1) {
        e = decodeURI(e);
        e = e.substring(0, e.lastIndexOf("/"));
    }
    return e;
}

function OpenLocalPane(tab, autoTask) {
    var app = window.Application;
    try {
        app.PluginStorage.setItem("wpsLocal_req", JSON.stringify({
            tab: tab || "ocr",
            task: autoTask || "",
            ts: Date.now()
        }));
    } catch (e) { }

    var id = app.PluginStorage.getItem("localTaskPane_id");
    if (id) {
        try {
            var pane = app.GetTaskPane(id);
            if (pane) {
                pane.Visible = true;
                return;
            }
        } catch (e) { }
    }
    var url = GetUrlPath() + "/ui/taskpane.html";
    var tsk = app.CreateTaskPane(url);
    app.PluginStorage.setItem("localTaskPane_id", tsk.ID);
    tsk.Visible = true;
}

function OnAction(control) {
    switch (control.Id) {
        case "btnOcrPane": OpenLocalPane("ocr", ""); break;
        case "btnTranslate": OpenLocalPane("ai", "translate"); break;
        case "btnPolish": OpenLocalPane("ai", "polish"); break;
        case "btnOutline": OpenLocalPane("ai", "outline"); break;
        case "btnSummary": OpenLocalPane("ai", "summary"); break;
        default: OpenLocalPane("ocr", "");
    }
}
