//! 诊断导出（issue #47 配套）——用户一键导出「脱敏」的文件结构与识别摘要，
//! 经 GitHub issue 回传后即可在本地精确复现渲染/识别问题，无需再靠截图猜测。
//!
//! 硬约束：报告会公开传递，任何用户原文（金额/名称/号码/文件名/路径）都不得出现——
//! 文本一律经 `invoice_engine::sanitize_text` 脱敏（汉字→汉 / 数字→9 / 字母→A / 空格→·），
//! 文件名同样脱敏且只保留文件名（不含目录），系统元数据（版本/尺寸/坐标）原样输出。
//! PDF 注标（印章/签章）只输出结构与标志位（类型/标志/矩形/外观流形态/资源键名），
//! 从不输出外观流内容或状态名原文。

use serde::Deserialize;

/// 前端传入的诊断项。`summary` 仅允许包含布尔/枚举/计数等固定词汇
/// （由前端 `buildDiagSummary` 保证，不含用户内容），因此不参与脱敏——
/// 否则「专票 / OFD / 有 / 无」这类枚举词会被误替换。
#[derive(Deserialize)]
pub struct DiagItem {
    pub path: String,
    #[serde(default)]
    pub summary: String,
}

#[tauri::command]
pub async fn export_diagnostics(files: Vec<DiagItem>, exported_at: String) -> Result<String, String> {
    tauri::async_runtime::spawn_blocking(move || build_report(&files, &exported_at))
        .await
        .map_err(|e| format!("任务执行失败: {}", e))
}

/// 文件名脱敏：只保留文件名（不含目录），主体文本脱敏，扩展名原样保留。
fn sanitize_file_name(path: &str) -> String {
    let p = std::path::Path::new(path);
    let stem = p.file_stem().map(|s| s.to_string_lossy().to_string()).unwrap_or_default();
    let ext = p.extension().map(|s| s.to_string_lossy().to_string()).unwrap_or_default();
    let stem_s = invoice_engine::sanitize_text(&stem);
    if ext.is_empty() { stem_s } else { format!("{}.{}", stem_s, ext) }
}

fn build_report(files: &[DiagItem], exported_at: &str) -> String {
    let mut r = String::new();
    r.push_str("发票酱 诊断报告\n");
    r.push_str("================\n");
    r.push_str(&format!(
        "版本: {} ({})\n",
        env!("CARGO_PKG_VERSION"),
        if cfg!(feature = "ocr") { "OCR版" } else { "轻量版" }
    ));
    r.push_str(&format!("系统: {}\n", std::env::consts::OS));
    r.push_str(&format!("导出时间: {}\n", exported_at));
    r.push_str("\n说明: 报告已脱敏（汉字→汉 / 数字→9 / 字母→A / 空格→·），不含任何原文内容；\n");
    r.push_str("      数字、标点与坐标结构完整保留，用于定位渲染/识别问题。\n");
    r.push_str("      坐标原点为左上角；PDF 文字层单位为 pt，图片为像素。\n");
    r.push_str("      PDF 注标（印章/签章）仅输出结构与标志位，坐标为 pt，不含外观内容。\n");

    for (i, f) in files.iter().enumerate() {
        r.push_str(&format!("\n【文件 #{}】{}\n", i + 1, sanitize_file_name(&f.path)));
        match std::fs::metadata(&f.path) {
            Ok(m) => r.push_str(&format!("大小: {:.1} KB\n", m.len() as f64 / 1024.0)),
            Err(e) => {
                r.push_str(&format!("（无法读取文件: {}）\n", e));
                continue;
            }
        }
        if !f.summary.is_empty() {
            r.push_str(&format!("识别摘要: {}\n", f.summary));
        }
        let ext = std::path::Path::new(&f.path)
            .extension()
            .map(|e| e.to_string_lossy().to_lowercase())
            .unwrap_or_default();
        let part = match ext.as_str() {
            "ofd" => invoice_engine::dump_ofd_structure(&f.path),
            "pdf" => dump_pdf(&f.path),
            "xml" => dump_xml(&f.path),
            "jpg" | "jpeg" | "png" | "bmp" => dump_image(&f.path),
            _ => Ok("（未知类型，仅输出摘要）\n".to_string()),
        };
        match part {
            Ok(t) => r.push_str(&t),
            Err(e) => r.push_str(&format!("（结构提取失败: {}）\n", e)),
        }
    }

    // 体积兜底：报告要能贴进 issue，限制 512 KB（按 char 边界截断，避免切坏多字节字符）
    const MAX: usize = 512 * 1024;
    if r.len() > MAX {
        let mut cut = MAX;
        while cut > 0 && !r.is_char_boundary(cut) {
            cut -= 1;
        }
        r.truncate(cut);
        r.push_str("\n…（报告超过 512 KB 已截断）\n");
    }
    r
}

/// 诊断关键词：只报告文字层里有没有这些结构词、大概在哪（固定词汇，不含用户原文）。
/// 「备 / 注」按整词匹配，避免命中「设备」「注明」等正文词。
const DIAG_KEYWORDS: &[&str] = &[
    "备注", "备", "注", "价税合计", "金额合计", "大写", "小写", "合计",
    "开票人", "收款人", "复核人", "项目名称", "规格型号",
    "购买方", "销售方", "纳税人识别号",
];

/// 每页一行关键词命中表：`备注=无 价税合计=有@(x,y) …`（取首次命中词的坐标中心）。
fn keyword_hits(lines: &[crate::pdf_engine::PdfTextLine]) -> String {
    let mut hits = Vec::new();
    for kw in DIAG_KEYWORDS {
        let mut found: Option<(f64, f64)> = None;
        'scan: for line in lines {
            for w in &line.words {
                let t: String = w.text.chars().filter(|c| !c.is_whitespace()).collect();
                // 单字按整词匹配（len() 是字节数，中文恒为 3，必须用 chars().count()）
                let hit = if kw.chars().count() == 1 { t == *kw } else { t.contains(*kw) };
                if hit {
                    found = Some((w.x + w.w / 2.0, w.y + w.h / 2.0));
                    break 'scan;
                }
            }
        }
        hits.push(match found {
            Some((x, y)) => format!("{}=有@({:.0},{:.0})", kw, x, y),
            None => format!("{}=无", kw),
        });
    }
    hits.join(" ")
}

/// 诊断页数上限（与文字层一致）与每页注标输出上限
const MAX_DIAG_PAGES: u32 = 3;
const MAX_ANNOTS_PER_PAGE: usize = 50;

/// 解引用（间接引用 → 目标对象），失败返回 None。
fn resolve<'a>(doc: &'a lopdf::Document, obj: &'a lopdf::Object) -> Option<&'a lopdf::Object> {
    match obj {
        lopdf::Object::Reference(id) => doc.get_object(*id).ok(),
        other => Some(other),
    }
}

/// 数字数组（Rect / BBox / Matrix），元素允许间接引用。
fn num_array(doc: &lopdf::Document, obj: &lopdf::Object) -> Option<Vec<f32>> {
    let arr = match resolve(doc, obj)? {
        lopdf::Object::Array(a) => a,
        _ => return None,
    };
    let mut out = Vec::with_capacity(arr.len());
    for item in arr {
        match resolve(doc, item)? {
            lopdf::Object::Integer(i) => out.push(*i as f32),
            lopdf::Object::Real(f) => out.push(*f),
            _ => return None,
        }
    }
    Some(out)
}

fn fmt_nums(v: &[f32]) -> String {
    v.iter().map(|x| format!("{:.1}", x)).collect::<Vec<_>>().join(",")
}

/// 注标子类型：只报告固定词汇，未知类型统一记「其它」（不输出可能含用户内容的名字）
fn annot_subtype(dict: &lopdf::Dictionary) -> String {
    const KNOWN: &[&str] = &[
        "Text", "Link", "FreeText", "Line", "Square", "Circle", "Polygon", "PolyLine",
        "Highlight", "Underline", "Squiggly", "StrikeOut", "Stamp", "Caret", "Ink",
        "Popup", "FileAttachment", "Sound", "Movie", "Widget", "Screen", "PrinterMark",
        "TrapNet", "Watermark", "3D", "Redact", "RichMedia", "Projection",
    ];
    let name = match dict.get(b"Subtype") {
        Ok(lopdf::Object::Name(n)) => String::from_utf8_lossy(n).to_string(),
        _ => return "未知".to_string(),
    };
    if KNOWN.contains(&name.as_str()) { name } else { "其它".to_string() }
}

/// 外观流资源字典的键名：只报告标准键，其余归「其它」
fn resource_key_label(key: &[u8]) -> &'static str {
    const KNOWN: &[&str] = &[
        "Font", "XObject", "ExtGState", "ColorSpace", "Pattern", "Shading", "Properties", "ProcSet",
    ];
    let k = String::from_utf8_lossy(key);
    KNOWN.iter().copied().find(|x| x.eq_ignore_ascii_case(&k)).unwrap_or("其它")
}

/// 外观流（Form XObject）的关键结构：决定印章能否被正确烘焙与定位
fn stream_desc(doc: &lopdf::Document, s: &lopdf::Stream) -> String {
    let mut parts: Vec<String> = Vec::new();
    if let Ok(obj) = s.dict.get(b"BBox") {
        if let Some(v) = num_array(doc, obj) {
            if v.len() == 4 {
                let reversed = v[0] > v[2] || v[1] > v[3];
                parts.push(format!("BBox=[{}]{}", fmt_nums(&v), if reversed { "(反序)" } else { "" }));
            }
        }
    }
    if let Ok(obj) = s.dict.get(b"Matrix") {
        if let Some(v) = num_array(doc, obj) {
            if v.len() == 6 {
                parts.push(format!("Matrix=[{}]", fmt_nums(&v)));
            }
        }
    }
    parts.push(format!("Group={}", if s.dict.get(b"Group").is_ok() { "有" } else { "无" }));
    parts.push(format!("SMask={}", if s.dict.get(b"SMask").is_ok() { "有" } else { "无" }));
    if let Ok(obj) = s.dict.get(b"Resources") {
        if let Some(lopdf::Object::Dictionary(res)) = resolve(doc, obj) {
            let keys: Vec<&str> = res.iter().map(|(k, _)| resource_key_label(k)).collect();
            parts.push(format!("资源={{{}}}", keys.join(",")));
        }
    }
    parts.join(" ")
}

/// /AP /N 的形态：流、外观状态字典（签章系统常见）、或缺失。
/// 状态名脱敏后再输出（保持「AS 是否命中」的可比性）。
fn ap_normal_desc(doc: &lopdf::Document, annot: &lopdf::Dictionary) -> String {
    let ap = match annot.get(b"AP") {
        Ok(obj) => match resolve(doc, obj) {
            Some(lopdf::Object::Dictionary(d)) => d,
            _ => return "AP=无".to_string(),
        },
        Err(_) => return "AP=无".to_string(),
    };
    let n_obj = match ap.get(b"N") {
        Ok(obj) => obj,
        Err(_) => return "AP=有(缺/N)".to_string(),
    };
    match resolve(doc, n_obj) {
        Some(lopdf::Object::Stream(s)) => format!("N=流({})", stream_desc(doc, s)),
        Some(lopdf::Object::Dictionary(states)) => {
            let state_names: Vec<String> = states
                .iter()
                .map(|(k, _)| invoice_engine::sanitize_text(&String::from_utf8_lossy(k)))
                .collect();
            let as_name = match annot.get(b"AS") {
                Ok(lopdf::Object::Name(n)) => Some(String::from_utf8_lossy(n).to_string()),
                _ => None,
            };
            let current = as_name
                .as_ref()
                .and_then(|n| states.get(n.as_bytes()).ok())
                .and_then(|obj| match resolve(doc, obj) {
                    Some(lopdf::Object::Stream(s)) => Some(s),
                    _ => None,
                })
                .or_else(|| states.iter().find_map(|(_, v)| match resolve(doc, v) {
                    Some(lopdf::Object::Stream(s)) => Some(s),
                    _ => None,
                }));
            let desc = match current {
                Some(s) => stream_desc(doc, s),
                None => "无可渲染外观流".to_string(),
            };
            format!(
                "N=状态字典{{{}}}({}) AS={}",
                state_names.join(","),
                desc,
                as_name.map(|n| invoice_engine::sanitize_text(&n)).unwrap_or_else(|| "无".to_string())
            )
        }
        _ => "N=无有效外观".to_string(),
    }
}

/// /Annots 的三种合法形态 + 解析出的注标字典（顺序与数组一致）
fn annots_of_page(doc: &lopdf::Document, page: &lopdf::Dictionary) -> (&'static str, Vec<lopdf::Dictionary>) {
    let annots = match page.get(b"Annots") {
        Ok(obj) => obj,
        Err(_) => return ("无", Vec::new()),
    };
    let indirect = matches!(annots, lopdf::Object::Reference(_));
    match resolve(doc, annots) {
        Some(lopdf::Object::Array(arr)) => {
            let dicts = arr
                .iter()
                .filter_map(|item| match resolve(doc, item) {
                    Some(lopdf::Object::Dictionary(d)) => Some(d.clone()),
                    _ => None,
                })
                .collect();
            (if indirect { "间接数组" } else { "直接数组" }, dicts)
        }
        Some(lopdf::Object::Dictionary(d)) => ("单字典", vec![d.clone()]),
        _ => ("未知", Vec::new()),
    }
}

/// 每页注标结构：印章在预览里有、保存/打印后消失时，用它判断问题出在注标形态
/// （/Annots 间接数组、/AP /N 状态字典、BBox/Rect 反序、缺 Print 标志等）。
fn dump_annotations(doc: &lopdf::Document, total: u32) -> String {
    let pages = doc.get_pages();
    let mut r = String::from("注标结构（印章/签章/表单域，坐标单位 pt）:\n");
    for idx in 0..total.min(MAX_DIAG_PAGES) {
        // lopdf 页号从 1 开始
        let page_id = match pages.get(&(idx + 1)) {
            Some(id) => *id,
            None => continue,
        };
        let page = match doc.get_dictionary(page_id) {
            Ok(d) => d,
            Err(_) => {
                r.push_str(&format!("  [第{}页] 页面字典读取失败\n", idx));
                continue;
            }
        };
        let page_box = match crate::pdf_engine::get_page_effective_box(doc, page_id) {
            Ok(((x1, y1, x2, y2), _)) => format!("有效框=[{}]", fmt_nums(&[x1, y1, x2, y2])),
            Err(e) => format!("有效框=({})", e),
        };
        let rot = crate::pdf_engine::get_page_rotation(doc, page_id);
        let (form, dicts) = annots_of_page(doc, page);
        r.push_str(&format!(
            "  [第{}页] {} Rotate={} 注标={}({})\n",
            idx, page_box, rot, dicts.len(), form
        ));
        for (i, annot) in dicts.iter().enumerate().take(MAX_ANNOTS_PER_PAGE) {
            let flags = match annot.get(b"F") {
                Ok(lopdf::Object::Integer(f)) => *f,
                Ok(lopdf::Object::Real(f)) => *f as i64,
                _ => 0,
            };
            let flags_desc = if annot.get(b"F").is_ok() { flags.to_string() } else { "无".to_string() };
            let rect_desc = match annot.get(b"Rect") {
                Ok(obj) => num_array(doc, obj)
                    .map(|v| {
                        if v.len() == 4 {
                            let reversed = v[0] > v[2] || v[1] > v[3];
                            format!("Rect=[{}]{}", fmt_nums(&v), if reversed { "(反序)" } else { "" })
                        } else {
                            "Rect=非法".to_string()
                        }
                    })
                    .unwrap_or_else(|| "Rect=无".to_string()),
                Err(_) => "Rect=无".to_string(),
            };
            // Print 标志（bit 3 = 4）：缺失时部分阅读器打印会跳过注标
            let print_mark = if flags & 4 == 0 { "(无打印标志)" } else { "" };
            let hidden_mark = if flags & 2 != 0 { "(隐藏)" } else { "" };
            r.push_str(&format!(
                "    annot[{}] 类型={} 标志={}{}{} {} {}\n",
                i,
                annot_subtype(annot),
                flags_desc,
                print_mark,
                hidden_mark,
                rect_desc,
                ap_normal_desc(doc, annot)
            ));
        }
        if dicts.len() > MAX_ANNOTS_PER_PAGE {
            r.push_str(&format!("    …其余 {} 个注标省略\n", dicts.len() - MAX_ANNOTS_PER_PAGE));
        }
    }
    if total > MAX_DIAG_PAGES {
        r.push_str(&format!("（注标仅分析前 {} 页，共 {} 页）\n", MAX_DIAG_PAGES, total));
    }
    r
}

/// PDF：页数 + 注标结构 + 文字层提取结果（前 3 页、每页最多 1000 个词的脱敏文本与坐标）
/// 词样本按行顺序输出，1000 词可覆盖标题、购销方信息块与备注/页脚区
fn dump_pdf(path: &str) -> Result<String, String> {
    let doc = lopdf::Document::load(path).map_err(|e| format!("PDF 加载失败: {}", e))?;
    let total = doc.get_pages().len() as u32;
    let idxs: Vec<u32> = (0..total.min(MAX_DIAG_PAGES)).collect();
    let mut r = format!("总页数: {}\n", total);
    r.push_str(&dump_annotations(&doc, total));
    match crate::pdf_engine::extract_pdf_texts(path, &idxs) {
        Ok(map) => {
            for idx in &idxs {
                if let Some(res) = map.get(idx) {
                    r.push_str(&format!(
                        "[第{}页] 页面尺寸={}x{} 文字层={} 文本{}字 行{}\n",
                        idx, res.img_w, res.img_h,
                        if res.has_text_layer { "有" } else { "无" },
                        res.text.chars().count(),
                        res.lines.len()
                    ));
                    r.push_str(&format!("  关键词: {}\n", keyword_hits(&res.lines)));
                    let mut n = 0usize;
                    'outer: for line in &res.lines {
                        for w in &line.words {
                            if n >= 1000 {
                                break 'outer;
                            }
                            r.push_str(&format!(
                                "  word \"{}\" x={:.1} y={:.1} w={:.1} h={:.1}\n",
                                invoice_engine::sanitize_text(&w.text),
                                w.x, w.y, w.w, w.h
                            ));
                            n += 1;
                        }
                    }
                    if n >= 1000 {
                        r.push_str("  …样本截断（每页最多 1000 词）\n");
                    }
                }
            }
            if total > MAX_DIAG_PAGES {
                r.push_str(&format!("（仅分析前 {} 页，共 {} 页）\n", MAX_DIAG_PAGES, total));
            }
        }
        Err(e) => r.push_str(&format!("文字层提取失败: {}\n", e)),
    }
    Ok(r)
}

/// XML 数电票：解析出的字段清单（值全部脱敏——只看「解析到没有」与值形态）
fn dump_xml(path: &str) -> Result<String, String> {
    let info = invoice_engine::parse_xml_invoice(path)?;
    let s = |o: &Option<String>| {
        o.as_deref()
            .map(invoice_engine::sanitize_text)
            .unwrap_or_else(|| "（无）".to_string())
    };
    let n = |o: &Option<f64>| {
        o.map(|v| invoice_engine::sanitize_text(&format!("{:.2}", v)))
            .unwrap_or_else(|| "（无）".to_string())
    };
    let mut r = String::from("解析字段:\n");
    r.push_str(&format!("  发票号码: {}\n", s(&info.invoice_no)));
    r.push_str(&format!("  开票日期: {}\n", s(&info.invoice_date)));
    r.push_str(&format!("  票种: {}\n", s(&info.invoice_type)));
    r.push_str(&format!("  销方名称: {}\n", s(&info.seller_name)));
    r.push_str(&format!("  销方税号: {}\n", s(&info.seller_tax_id)));
    r.push_str(&format!("  购方名称: {}\n", s(&info.buyer_name)));
    r.push_str(&format!("  购方税号: {}\n", s(&info.buyer_tax_id)));
    r.push_str(&format!("  不含税金额: {}\n", n(&info.amount_no_tax)));
    r.push_str(&format!("  税额: {}\n", n(&info.tax_amount)));
    r.push_str(&format!("  含税金额: {}\n", n(&info.amount_tax)));
    r.push_str(&format!(
        "  通行费标记: {}\n",
        info.is_toll.map(|b| b.to_string()).unwrap_or_else(|| "（无）".to_string())
    ));
    r.push_str(&format!("  项目名称: {}\n", s(&info.item_name)));
    r.push_str(&format!("  发票备注: {}\n", s(&info.remark)));
    Ok(r)
}

/// 图片：像素尺寸（EXIF/DPI 等信息量有限，先不采集）
fn dump_image(path: &str) -> Result<String, String> {
    match image::image_dimensions(path) {
        Ok((w, h)) => Ok(format!("图像尺寸: {}x{}\n", w, h)),
        Err(e) => Ok(format!("（图像读取失败: {}）\n", e)),
    }
}