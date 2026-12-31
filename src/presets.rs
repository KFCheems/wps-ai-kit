use serde::{Deserialize, Serialize};
use std::fs;
use std::path::Path;

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct WorkflowPreset {
    pub id: String,
    pub name: String,
    pub app: String,   // "wps" | "et" | "wpp" | "all"
    pub action: String, // "review" | "stream" | "et_table" | "wpp_notes" | "vision_table"
    pub prompt: String,
}

pub fn default_presets() -> Vec<WorkflowPreset> {
    vec![
        WorkflowPreset {
            id: "contract-review".into(),
            name: "合同红线逐条批注".into(),
            app: "wps".into(),
            action: "review".into(),
            prompt: "作为资深法务审阅合同条款，识别违约责任不对等、付款风险、知识产权归属、模糊期限或单方解约隐患，逐条给出原文摘录、风险说明与修改建议。".into(),
        },
        WorkflowPreset {
            id: "official-revise".into(),
            name: "公文/方案修订校准".into(),
            app: "wps".into(),
            action: "stream".into(),
            prompt: "按规范公文与汇报材料标准润色，消除口语化与冗余表述，统一数字与标点，保留原意与数据。只输出修改后的正文。".into(),
        },
        WorkflowPreset {
            id: "screenshot-table".into(),
            name: "截图直变原生表格".into(),
            app: "all".into(),
            action: "vision_table".into(),
            prompt: "提取截图中的完整表格结构（表头与每一行），保持数字与单位精确。".into(),
        },
        WorkflowPreset {
            id: "et-formula-clean".into(),
            name: "表格智能公式与清洗".into(),
            app: "et".into(),
            action: "et_table".into(),
            prompt: "分析选中表格的表头与样本数据，为每行生成对应的清洗/计算结果或标准 Excel 公式。".into(),
        },
        WorkflowPreset {
            id: "wpp-speaker-notes".into(),
            name: "PPT 逐页演讲稿".into(),
            app: "wpp".into(),
            action: "wpp_notes".into(),
            prompt: "根据每页幻灯片的标题和要点，为每一页撰写自然流畅、重点突出的 100~180 字口播演讲稿。".into(),
        },
    ]
}

pub fn load_presets(root: &Path) -> Vec<WorkflowPreset> {
    let p = root.join("presets.json");
    if let Ok(raw) = fs::read_to_string(&p) {
        if let Ok(list) = serde_json::from_str::<Vec<WorkflowPreset>>(&raw) {
            if !list.is_empty() {
                return list;
            }
        }
    }
    default_presets()
}
