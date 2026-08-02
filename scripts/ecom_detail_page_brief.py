from __future__ import annotations

import argparse
import csv
import html
import json
import re
import shutil
import zipfile
from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Any


IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".webp"}


@dataclass
class ConcernRule:
    name: str
    triggers: tuple[str, ...]
    action_hint: str


CONCERN_RULES = [
    ConcernRule("使用结果是否稳定", ("效果", "好用", "不好用", "成功", "失败", "成膜", "起泡", "清洁", "去污", "香", "口感", "发酵", "蓬松"), "首屏先把可感知结果讲清楚，避免只堆产品名和促销。"),
    ConcernRule("规格选择与购买成本", ("规格", "尺寸", "大小", "容量", "几斤", "多少", "价格", "贵", "便宜", "划算", "套餐", "赠品", "斤", "克"), "详情页要给选择表、用量参考和购买理由，降低下单前计算成本。"),
    ConcernRule("材质成分与安全信任", ("材质", "成分", "添加", "安全", "异味", "无味", "健康", "认证", "配料", "食品", "环保"), "把成分、材质、检测、适用边界前置，用证据替代口号。"),
    ConcernRule("保存包装是否可靠", ("包装", "破", "漏", "压坏", "保存", "密封", "到手", "日期", "新鲜", "保质期"), "单独安排包装和到手状态屏，解释储存方式和售后边界。"),
    ConcernRule("操作步骤是否简单", ("教程", "步骤", "怎么用", "不会", "方便", "简单", "安装", "清洗", "操作", "说明"), "用步骤图或流程图降低第一次使用门槛。"),
    ConcernRule("适配场景是否明确", ("适合", "家用", "商用", "宝宝", "老人", "空气炸锅", "烤箱", "面包机", "场景", "用途"), "让场景、设备、使用人群和不适用场景同时出现。"),
    ConcernRule("物流售后与风险边界", ("物流", "快递", "发货", "退货", "售后", "客服", "退款", "坏了", "补发"), "售后和风险边界不要藏在底部，避免买前不确定。"),
    ConcernRule("品牌与同类差异", ("品牌", "官方", "正品", "旗舰", "进口", "国产", "同款", "区别", "对比", "升级"), "用可验证差异解释为什么不是随便买一款。"),
]


def read_xlsx(path: Path) -> list[list[Any]]:
    try:
        import openpyxl
    except Exception:
        return []
    rows: list[list[Any]] = []
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                rows.append(list(row))
    finally:
        wb.close()
    return rows


def read_csv(path: Path) -> list[list[str]]:
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            with path.open("r", encoding=enc, newline="") as f:
                return [row for row in csv.reader(f)]
        except UnicodeDecodeError:
            continue
    return []


def read_text_file(path: Path) -> str:
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            return path.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
    return ""


def cell_to_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if not text:
        return ""
    return re.sub(r"\s+", " ", text)


def is_signal_text(text: str) -> bool:
    if len(text) < 6:
        return False
    if text.startswith("[") and "alicdn.com" in text:
        return False
    if text.startswith("//") or text.startswith("http"):
        return False
    return bool(re.search(r"[\u4e00-\u9fff]", text))


def normalize_header(value: Any) -> str:
    return re.sub(r"[\s/_（）()【】\[\]:：-]+", "", cell_to_text(value)).lower()


def select_columns_by_header(header: list[Any], include_keywords: tuple[str, ...], exclude_keywords: tuple[str, ...] = ()) -> list[int]:
    indexes: list[int] = []
    normalized = [normalize_header(value) for value in header]
    for index, name in enumerate(normalized):
        if not name:
            continue
        if any(keyword.lower() in name for keyword in exclude_keywords):
            continue
        if any(keyword.lower() in name for keyword in include_keywords):
            indexes.append(index)
    return indexes


def values_by_columns(row: list[Any], indexes: list[int]) -> list[Any]:
    return [row[index] for index in indexes if index < len(row)]


def collect_table_texts(folder: Path) -> tuple[list[str], list[str], list[dict[str, str]]]:
    reviews: list[str] = []
    questions: list[str] = []
    product_rows: list[dict[str, str]] = []
    for path in folder.rglob("*"):
        if not path.is_file():
            continue
        suffix = path.suffix.lower()
        rows: list[list[Any]] = []
        if suffix == ".xlsx":
            rows = read_xlsx(path)
        elif suffix == ".csv":
            rows = read_csv(path)
        elif suffix in {".txt", ".md"}:
            text = read_text_file(path)
            target = questions if "问" in path.name else reviews
            target.extend([line.strip() for line in text.splitlines() if is_signal_text(line)])
            continue
        if not rows:
            continue
        if "产品" in str(path.parent) or "资料" in str(path.parent) or "商品数据" in path.name:
            header = [cell_to_text(v) for v in rows[0]]
            for row in rows[1:]:
                item = {header[i] if i < len(header) and header[i] else f"字段{i+1}": cell_to_text(v) for i, v in enumerate(row)}
                if any(item.values()):
                    product_rows.append(item)
        else:
            target = questions if ("问" in path.name or "大家" in path.name) else reviews
            header = rows[0] if rows else []
            if target is questions:
                column_indexes = select_columns_by_header(
                    header,
                    include_keywords=("问题", "问答", "回答", "答案"),
                    exclude_keywords=("昵称", "时间", "序号", "商品", "sku", "图片", "视频", "晒图"),
                )
                fallback_indexes = [2, 3]
            else:
                column_indexes = select_columns_by_header(
                    header,
                    include_keywords=("初评", "评价内容", "评价", "评论", "追评"),
                    exclude_keywords=("评价类型", "旺旺", "昵称", "序号", "sku", "图片", "视频", "晒图", "有用", "时间"),
                )
                fallback_indexes = [5, 8]
            if not column_indexes:
                column_indexes = fallback_indexes
            for row in rows[1:]:
                values = values_by_columns(row, column_indexes) or row
                for value in values:
                    text = cell_to_text(value)
                    if is_signal_text(text):
                        target.append(text)
    return reviews, questions, product_rows


def count_source_rows(folder: Path) -> dict[str, int]:
    counts = {"review_rows": 0, "qa_rows": 0}
    if not folder.exists():
        return counts
    for path in folder.rglob("*"):
        if not path.is_file():
            continue
        if "产品" in str(path.parent) or "资料" in str(path.parent) or "商品数据" in path.name:
            continue
        suffix = path.suffix.lower()
        row_count = 0
        if suffix == ".xlsx":
            rows = read_xlsx(path)
            row_count = max(0, len(rows) - 1)
        elif suffix == ".csv":
            rows = read_csv(path)
            row_count = max(0, len(rows) - 1)
        elif suffix in {".txt", ".md"}:
            row_count = sum(1 for line in read_text_file(path).splitlines() if is_signal_text(line))
        if "问" in path.name or "大家" in path.name:
            counts["qa_rows"] += row_count
        else:
            counts["review_rows"] += row_count
    return counts


def extract_images(folder: Path, output_assets: Path) -> list[Path]:
    output_assets.mkdir(parents=True, exist_ok=True)
    images: list[Path] = []
    for path in folder.rglob("*"):
        if not path.is_file():
            continue
        suffix = path.suffix.lower()
        if suffix in IMAGE_EXTS:
            dest = output_assets / path.name
            if path.resolve() != dest.resolve():
                shutil.copy2(path, dest)
            images.append(dest)
        elif suffix == ".zip":
            with zipfile.ZipFile(path) as zf:
                for info in zf.infolist():
                    name = Path(info.filename)
                    if name.suffix.lower() not in IMAGE_EXTS:
                        continue
                    safe_name = name.name
                    dest = output_assets / safe_name
                    with zf.open(info) as src, dest.open("wb") as dst:
                        shutil.copyfileobj(src, dst)
                    images.append(dest)
    return sorted(set(images), key=lambda p: p.name)


def image_size(path: Path) -> tuple[int, int] | None:
    try:
        from PIL import Image
        with Image.open(path) as image:
            return image.size
    except Exception:
        return None


def is_detail_module_image(path: Path) -> bool:
    size = image_size(path)
    if not size:
        return True
    width, height = size
    if width <= 0 or height <= 0:
        return False
    ratio = height / width
    file_size = path.stat().st_size
    # 店透视导出的详情图包里常混入补贴券、活动横幅、声明条，这类图通常很扁且文件较小。
    if ratio < 0.65:
        return False
    if ratio < 1.0 and file_size < 80_000:
        return False
    return True


def select_display_images(images: list[Path], limit: int = 8) -> tuple[list[Path], int]:
    selected = [image for image in images if is_detail_module_image(image)]
    if not selected and images:
        selected = images[:limit]
    return selected[:limit], max(0, len(images) - len(selected))


def infer_product(product_rows: list[dict[str, str]], product_name: str | None) -> dict[str, str]:
    if product_name:
        return {"商品标题": product_name}
    merged: dict[str, str] = {}
    for row in product_rows:
        for k, v in row.items():
            if v and (k not in merged or len(v) > len(merged[k])):
                merged[k] = v
    if "商品标题" not in merged:
        candidates = [v for row in product_rows for v in row.values() if len(v) >= 10]
        if candidates:
            merged["商品标题"] = max(candidates, key=len)
    return merged


def summarize_concerns(review_texts: list[str], qa_texts: list[str]) -> list[dict[str, Any]]:
    scores: dict[str, int] = defaultdict(int)
    review_scores: dict[str, int] = defaultdict(int)
    qa_scores: dict[str, int] = defaultdict(int)
    examples: dict[str, list[str]] = defaultdict(list)
    source_examples: dict[str, dict[str, list[str]]] = defaultdict(lambda: {"评价": [], "问大家": []})

    def scan(texts: list[str], source: str) -> None:
        target_scores = qa_scores if source == "问大家" else review_scores
        for text in texts:
            for rule in CONCERN_RULES:
                hits = sum(1 for trigger in rule.triggers if trigger in text)
                if hits:
                    scores[rule.name] += hits
                    target_scores[rule.name] += hits
                    if len(examples[rule.name]) < 4:
                        examples[rule.name].append(text[:100])
                    if len(source_examples[rule.name][source]) < 2:
                        source_examples[rule.name][source].append(text[:100])

    scan(review_texts, "评价")
    scan(qa_texts, "问大家")

    rows = []
    for rule in CONCERN_RULES:
        review_score = review_scores.get(rule.name, 0)
        qa_score = qa_scores.get(rule.name, 0)
        total_score = review_score + qa_score
        if total_score and review_score / total_score >= 0.65:
            source_bias = "偏评价"
        elif total_score and qa_score / total_score >= 0.65:
            source_bias = "偏问大家"
        elif review_score and qa_score:
            source_bias = "评价+问大家"
        else:
            source_bias = "问大家" if qa_score > review_score else "评价"
        rows.append({
            "name": rule.name,
            "score": scores.get(rule.name, 0),
            "review_score": review_score,
            "qa_score": qa_score,
            "source_bias": source_bias,
            "action_hint": rule.action_hint,
            "examples": examples.get(rule.name, []),
            "source_examples": source_examples.get(rule.name, {"评价": [], "问大家": []}),
        })
    rows.sort(key=lambda x: x["score"], reverse=True)
    return rows


def has_concern(concerns: list[dict[str, Any]], name: str) -> bool:
    return any(c["name"] == name and c["score"] > 0 for c in concerns)


def mapped_concern(concerns: list[dict[str, Any]], preferred: str, fallback: str) -> str:
    return preferred if has_concern(concerns, preferred) else fallback


def context_terms(product_title: str, concerns: list[dict[str, Any]]) -> str:
    title = product_title or ""
    if any(word in title for word in ("帐篷", "露营", "户外", "天幕")):
        return "一键开合、收纳步骤、防雨稳定性、户外露营、儿童/家庭、便携折叠"
    if any(word in title for word in ("面粉", "烘焙", "吐司", "披萨", "小麦粉")):
        return "日期新鲜、密封包装、保存方式、吐司/披萨/面包效果、粉质细腻、到手状态"
    if any(word in title for word in ("空气炸锅", "电器", "锅", "机")):
        return "容量适配、使用步骤、安全边界、清洗便利、场景效果、收纳尺寸"
    if any(word in title for word in ("收纳", "置物", "架", "盒")):
        return "尺寸适配、承重稳定、安装步骤、空间对比、材质厚度、收纳前后"
    top_terms = "、".join(c["name"] for c in concerns[:3] if c["score"] > 0)
    return top_terms or "核心结果、使用场景、规格选择、可信证据、售后边界"


def action_recommendations(product_title: str, concerns: list[dict[str, Any]]) -> list[dict[str, str]]:
    top_names = [c["name"] for c in concerns if c["score"] > 0]
    first = top_names[0] if top_names else "使用结果是否稳定"
    term_text = context_terms(product_title, concerns)
    action_map = {
        "操作步骤是否简单": "把打开/安装/收纳/使用步骤提前到前 3 屏，不要一上来只放氛围图或促销图。",
        "保存包装是否可靠": "把到手状态、包装密封、日期/保存方式提前说明，不要等到详情页底部才讲交易风险。",
        "规格选择与购买成本": "把尺寸、人数、用量、套餐差异和适配场景做成选择表，先降低下单计算成本。",
        "材质成分与安全信任": "把材质、成分、检测、适用边界和细节证据提前，用证据替代空泛卖点。",
        "使用结果是否稳定": "把可感知结果和失败风险先讲清楚，让买家知道买回去能稳定解决什么问题。",
        "品牌与同类差异": "把同类差异讲成可验证对比，不要只写品牌词和升级词。",
        "适配场景是否明确": "把适用人群、使用场景和不适用边界并排说明，避免买家自己猜。",
        "物流售后与风险边界": "把发货、退换、补发、安装/使用异常处理前置，减少买前最后一层犹豫。",
    }
    actions = [
        {"title": first, "body": action_map.get(first, "先把样本里最高频的买家顾虑放进前 3 屏回答。")},
        {"title": "详情页顺序", "body": "先回答顾虑，再讲卖点；先讲买家正在犹豫的问题，再讲商家想表达的优势。"},
        {"title": "当前类目关键词", "body": f"作图和文案 Brief 里要带入：{term_text}。"},
    ]
    return actions


def build_brief(product: dict[str, str], concerns: list[dict[str, Any]], image_count: int, has_self_detail: bool) -> list[dict[str, str]]:
    title = product.get("商品标题") or "当前商品"
    top = [c["name"] for c in concerns if c["score"] > 0][:5]
    if not top:
        top = ["使用结果是否稳定", "规格选择与购买成本", "材质成分与安全信任"]
    top_concern = top[0]
    result_concern = mapped_concern(concerns, "使用结果是否稳定", top_concern)
    proof_concern = mapped_concern(concerns, "材质成分与安全信任", result_concern)
    spec_concern = mapped_concern(concerns, "规格选择与购买成本", top_concern)
    operation_concern = mapped_concern(concerns, "操作步骤是否简单", top_concern)
    scene_concern = mapped_concern(concerns, "适配场景是否明确", top_concern)
    compare_concern = mapped_concern(concerns, "品牌与同类差异", top_concern)
    package_concern = mapped_concern(concerns, "保存包装是否可靠", top_concern)
    service_concern = mapped_concern(concerns, "物流售后与风险边界", top_concern)
    screen_defs = [
        ("01", "首屏结果承诺", top_concern, "用一句结果承诺回答最大顾虑，让用户先知道这页解决什么问题。", "产品大主体 + 结果短句 + 1 个可信证据点"),
        ("02", "痛点场景", top_concern, "把买家评论和问大家里的真实犹豫翻译成使用场景。", "场景化问题画面 + 买家常见疑问"),
        ("03", "核心解决方案", top_concern, "说明产品凭什么解决这个问题，不急着堆参数。", "产品结构/核心卖点三点式展示"),
        ("04", "机制解释", result_concern, "把效果背后的原因讲清楚，降低玄学感。", "机制流程图或原理分解图"),
        ("05", "证据屏", proof_concern, "把成分、材质、检测、工艺、规格等可验证信息前置。", "证据卡片 + 局部细节 + 参数标签"),
        ("06", "规格/SKU选择", spec_concern, "帮助买家判断买哪一款、买多少、适合什么使用频率。", "规格对照表 + 用量/场景参考"),
        ("07", "使用步骤", operation_concern, "让第一次使用的人知道怎么开始。", "三到五步操作流程 + 注意事项"),
        ("08", "高频场景/人群", scene_concern, "说明谁用、在哪用、什么情况下更适合。", "多场景拼图或人群标签"),
        ("09", "同类对比", compare_concern, "解释为什么不是随便买一款同类产品。", "对比表 + 差异点高亮"),
        ("10", "包装/到手状态", package_concern, "解决买家对到手、保存、运输的担心。", "包装拆解 + 到手状态 + 保存建议"),
        ("11", "FAQ/售后边界", service_concern, "把剩余问题一次性回答，避免客服重复解释。", "FAQ列表 + 售后承诺边界"),
        ("12", "下单理由收口", top_concern, "用结果、证据、适用人群和购买理由做收口。", "产品主体 + 三个购买理由 + 行动短句"),
    ]
    rows = []
    for no, role, concern, task, visual in screen_defs:
        rows.append({
            "屏序": no,
            "屏幕任务": role,
            "回答的顾虑": concern,
            "经营判断": task,
            "建议画面": visual,
            "建议主文案": f"{role}：先回答“{concern}”",
            "AI作图Prompt": make_prompt(title, role, concern, visual, context_terms(title, concerns)),
        })
    if not has_self_detail:
        rows[0]["经营判断"] += " 当前未提供自家详情页，本版按竞品与买家反馈生成，不做旧页逐屏对照。"
    return rows


def make_prompt(product_title: str, role: str, concern: str, visual: str, context: str = "") -> str:
    context_line = f"必须结合当前类目关键词：{context}。" if context else ""
    return (
        f"电商详情页单屏设计，产品：{product_title}。屏幕任务：{role}。"
        f"需要回答的买家顾虑：{concern}。画面结构：{visual.rstrip('。')}。"
        f"{context_line}"
        "风格专业克制，信息层级清晰，产品主体真实突出，白色/浅灰商业背景，"
        "标题短而有力，避免夸大承诺、医疗化表达、绝对化词语。"
    )


def build_main_image_prompts(product_title: str, concerns: list[dict[str, Any]]) -> list[dict[str, str]]:
    top = [c["name"] for c in concerns if c["score"] > 0][:4] or ["使用结果是否稳定", "规格选择与购买成本", "材质成分与安全信任"]
    ctx = context_terms(product_title, concerns)
    result_concern = mapped_concern(concerns, "使用结果是否稳定", top[0])
    proof_concern = mapped_concern(concerns, "材质成分与安全信任", result_concern)
    spec_concern = mapped_concern(concerns, "规格选择与购买成本", top[0])
    scene_concern = mapped_concern(concerns, "适配场景是否明确", top[0])
    risk_concern = mapped_concern(concerns, "保存包装是否可靠", mapped_concern(concerns, "物流售后与风险边界", top[0]))
    roles = [
        ("搜索首图", top[0], "产品大主体占据画面核心，1句结果承诺，1个证据点，控制促销信息。"),
        ("信任证据图", proof_concern, "材质/成分/资质/细节证据集中展示，减少空口卖点。"),
        ("规格选择图", spec_concern, "用对照表说明适用规格、数量、场景和购买成本。"),
        ("场景结果图", scene_concern, "产品在真实使用场景中的结果展示，突出前后差异或使用状态。"),
        ("风险解释图", risk_concern, "包装、到手、保存、售后边界可视化，减少买前不确定。"),
    ]
    return [{"图位": role, "回答顾虑": concern, "画面方向": visual, "AI作图Prompt": make_prompt(product_title, role, concern, visual, ctx)} for role, concern, visual in roles]


def write_csv(path: Path, rows: list[dict[str, Any]]) -> None:
    if not rows:
        return
    fields = list(rows[0].keys())
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        for row in rows:
            writer.writerow({k: json.dumps(v, ensure_ascii=False) if isinstance(v, (list, dict)) else v for k, v in row.items()})


def esc(value: Any) -> str:
    return html.escape(str(value), quote=True)


def render_md(path: Path, product: dict[str, str], stats: dict[str, Any], concerns: list[dict[str, Any]], brief: list[dict[str, str]], prompts: list[dict[str, str]]) -> None:
    lines = [
        "# 详情页顾虑顺序 Brief",
        "",
        f"- 商品：{product.get('商品标题', '当前商品')}",
        f"- 评价样本行：{stats['review_rows']}（有效文本片段 {stats['review_count']}）",
        f"- 问大家样本行：{stats['qa_rows']}（有效文本片段 {stats['qa_count']}）",
        f"- 竞品详情页图：{stats['competitor_image_count']}",
        f"- 自家详情页：{'已提供' if stats['self_image_count'] else '未提供'}",
        "",
        "## 优先回答的顾虑",
    ]
    for c in concerns[:6]:
        lines.append(f"- {c['name']}：{c['score']} 次信号。{c['action_hint']}")
    lines.extend(["", "## 12 屏详情页 Brief", ""])
    for row in brief:
        lines.extend([
            f"### {row['屏序']} {row['屏幕任务']}",
            f"- 回答顾虑：{row['回答的顾虑']}",
            f"- 经营判断：{row['经营判断']}",
            f"- 建议画面：{row['建议画面']}",
            f"- 建议主文案：{row['建议主文案']}",
            f"- AI作图Prompt：{row['AI作图Prompt']}",
            "",
        ])
    lines.extend(["## 主图/详情页作图 Prompt", ""])
    for row in prompts:
        lines.append(f"- {row['图位']}：{row['AI作图Prompt']}")
    path.write_text("\n".join(lines), encoding="utf-8")


def bar(width: int) -> str:
    return f"style=\"--w:{max(4, min(100, width))}%\""


def render_html(path: Path, product: dict[str, str], stats: dict[str, Any], concerns: list[dict[str, Any]], brief: list[dict[str, str]], prompts: list[dict[str, str]], images: list[Path], skipped_image_count: int) -> None:
    max_score = max([c["score"] for c in concerns] + [1])
    product_title = product.get("商品标题", "当前商品")
    concern_cards = "\n".join(
        f"""
        <article class="concern-card">
          <div class="concern-top"><span>{esc(c['name'])}</span><strong>{esc(c['score'])}</strong></div>
          <div class="bar"><i {bar(int(c['score'] / max_score * 100))}></i></div>
          <div class="source-split"><span>评价 {esc(c.get('review_score', 0))}</span><span>问大家 {esc(c.get('qa_score', 0))}</span><em>{esc(c.get('source_bias', ''))}</em></div>
          <p>{esc(c['action_hint'])}</p>
        </article>
        """
        for c in concerns[:6]
    )
    action_items = action_recommendations(product_title, concerns)
    top_actions = "\n".join(
        f"<li><b>{esc(item['title'])}</b><span>{esc(item['body'])}</span></li>"
        for item in action_items
    )
    screen_rows = "\n".join(
        f"""
        <tr>
          <td class="mono">{esc(row['屏序'])}</td>
          <td><b>{esc(row['屏幕任务'])}</b><small>{esc(row['回答的顾虑'])}</small></td>
          <td>{esc(row['经营判断'])}</td>
          <td>{esc(row['建议画面'])}</td>
          <td>{esc(row['建议主文案'])}</td>
        </tr>
        """
        for row in brief
    )
    prompt_cards = "\n".join(
        f"""
        <article class="prompt-card">
          <div class="prompt-head"><b>{esc(row['图位'])}</b><span>{esc(row['回答顾虑'])}</span></div>
          <p>{esc(row['画面方向'])}</p>
          <pre>{esc(row['AI作图Prompt'])}</pre>
        </article>
        """
        for row in prompts
    )
    evidence_rows = "\n".join(
        f"""
        <tr>
          <td>{esc(c['name'])}</td>
          <td>{esc(c['score'])}<small>评价 {esc(c.get('review_score', 0))} / 问大家 {esc(c.get('qa_score', 0))}</small></td>
          <td>{esc(c.get('source_bias', ''))}</td>
          <td>{esc(' / '.join(c['examples'][:2]) if c['examples'] else '暂无明显原文样例')}</td>
          <td>{esc(c['action_hint'])}</td>
        </tr>
        """
        for c in concerns[:8]
    )
    image_tiles = "\n".join(
        f"<figure><img src=\"assets/detail_images/{esc(img.name)}\" alt=\"竞品详情页图\"><figcaption>{esc(img.name)}</figcaption></figure>"
        for img in images[:8]
    )
    html_text = f"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>详情页顾虑顺序 Brief 报告</title>
<style>
:root {{
  --bg-a: hsl(42, 36%, 91%);
  --bg-b: hsl(34, 34%, 88%);
  --bg-c: hsl(76, 18%, 88%);
  --surface: hsl(42, 34%, 97%);
  --surface-soft: hsl(38, 30%, 95%);
  --surface-raised: hsl(42, 38%, 99%);
  --ink: hsl(28, 20%, 16%);
  --ink-2: hsl(30, 12%, 38%);
  --muted: hsl(32, 10%, 52%);
  --accent: hsl(26, 58%, 44%);
  --accent-2: hsl(36, 50%, 48%);
  --accent-blue: hsl(211, 74%, 48%);
  --border: hsla(28, 20%, 16%, 0.12);
  --border-strong: hsla(28, 20%, 16%, 0.22);
  --glow: hsla(36, 48%, 60%, 0.18);
  --gradient-page: radial-gradient(circle at 12% 10%, var(--glow), transparent 30%), linear-gradient(135deg, var(--bg-a), var(--bg-b), var(--bg-c));
  --gradient-dark: radial-gradient(circle at 78% 16%, hsla(36, 48%, 60%, 0.2), transparent 38%), linear-gradient(135deg, hsl(222, 30%, 14%), hsl(210, 28%, 20%), hsl(164, 32%, 20%));
  --gradient-number: linear-gradient(90deg, var(--accent-blue), hsl(178, 52%, 38%));
  --shadow-sm: 0 8px 20px hsla(28, 20%, 16%, 0.08);
  --shadow-md: 0 18px 46px hsla(28, 20%, 16%, 0.14);
  --radius-sm: 6px;
  --radius-md: 8px;
  --radius-lg: 12px;
  --space-1: 4px;
  --space-2: 8px;
  --space-3: 12px;
  --space-4: 16px;
  --space-6: 24px;
  --space-8: 32px;
  --space-12: 48px;
  --space-16: 64px;
  --text-xs: 0.75rem;
  --text-sm: 0.875rem;
  --text-base: 1rem;
  --text-lg: 1.125rem;
  --text-xl: 1.25rem;
  --text-2xl: 1.5rem;
  --text-3xl: 1.875rem;
  --text-4xl: 2.25rem;
  --leading-normal: 1.55;
  --leading-relaxed: 1.85;
}}
* {{ box-sizing: border-box; }}
body {{
  margin: 0;
  font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Microsoft YaHei", sans-serif;
  color: var(--ink);
  background: var(--gradient-page);
  line-height: var(--leading-normal);
}}
.page {{ width: min(1320px, calc(100% - 64px)); margin: 0 auto; padding: var(--space-8) 0 var(--space-16); }}
.hero {{
  min-height: 720px;
  display: grid;
  grid-template-columns: 0.78fr 1.22fr;
  gap: var(--space-8);
  align-items: center;
  padding: var(--space-12);
  background: var(--gradient-dark);
  border-radius: var(--radius-lg);
  box-shadow: var(--shadow-md);
  color: var(--surface-raised);
}}
.brand {{ display: inline-flex; border: 1px solid hsla(42, 34%, 97%, 0.22); border-radius: var(--radius-sm); padding: var(--space-2) var(--space-3); font-weight: 700; }}
h1 {{ font-size: var(--text-4xl); line-height: 1.15; margin: var(--space-6) 0 var(--space-4); letter-spacing: 0; }}
.lead {{ max-width: 560px; font-size: var(--text-lg); color: hsla(42, 34%, 97%, 0.86); line-height: var(--leading-relaxed); }}
.verdict {{ margin-top: var(--space-8); padding: var(--space-6); background: hsla(42, 34%, 97%, 0.1); border-left: 4px solid var(--accent-blue); border-radius: var(--radius-md); font-size: var(--text-xl); font-weight: 800; }}
.hero-card {{ background: var(--surface-raised); color: var(--ink); border-radius: var(--radius-lg); padding: var(--space-8); box-shadow: var(--shadow-md); }}
.kicker {{ color: var(--accent-blue); font-weight: 800; font-size: var(--text-sm); }}
.hero-card h2 {{ margin: var(--space-2) 0 var(--space-6); font-size: var(--text-3xl); }}
.stats {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: var(--space-3); }}
.stat {{ border: 1px solid var(--border); border-radius: var(--radius-md); padding: var(--space-4); background: linear-gradient(180deg, var(--surface-raised), var(--surface-soft)); }}
.stat b {{ display: block; font-size: var(--text-2xl); }}
.stat span {{ color: var(--muted); font-size: var(--text-sm); }}
.read-first {{ margin-top: var(--space-6); border: 1px solid var(--border); border-radius: var(--radius-md); padding: var(--space-6); background: var(--surface-soft); }}
.read-first h3 {{ margin-top: 0; }}
.read-first ol {{ padding-left: 1.2rem; margin-bottom: 0; }}
.read-first li {{ margin: var(--space-3) 0; }}
.read-first span {{ display: block; color: var(--ink-2); margin-top: var(--space-1); }}
section {{ margin-top: var(--space-12); padding: var(--space-8); background: var(--surface); border: 1px solid var(--border); border-radius: var(--radius-lg); box-shadow: var(--shadow-sm); }}
.section-head {{ display: flex; justify-content: space-between; gap: var(--space-6); align-items: end; margin-bottom: var(--space-6); }}
.section-head h2 {{ margin: 0; font-size: var(--text-2xl); }}
.section-head p {{ margin: var(--space-2) 0 0; color: var(--ink-2); max-width: 680px; }}
.concerns {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: var(--space-4); }}
.concern-card {{ padding: var(--space-5, 20px); border: 1px solid var(--border); border-radius: var(--radius-md); background: linear-gradient(180deg, var(--surface-raised), var(--surface-soft)); }}
.concern-top {{ display: flex; justify-content: space-between; gap: var(--space-3); font-weight: 800; }}
.concern-top strong {{ font-size: var(--text-xl); background: var(--gradient-number); -webkit-background-clip: text; color: transparent; }}
.bar {{ height: 9px; background: hsla(211, 30%, 48%, 0.14); border-radius: 999px; margin: var(--space-3) 0; overflow: hidden; }}
.bar i {{ display: block; height: 100%; width: var(--w); background: var(--gradient-number); border-radius: 999px; }}
.concern-card p {{ margin: 0; color: var(--ink-2); }}
.source-split {{ display: flex; flex-wrap: wrap; gap: var(--space-2); margin: 0 0 var(--space-3); font-size: var(--text-xs); color: var(--muted); }}
.source-split span, .source-split em {{ border: 1px solid var(--border); border-radius: 999px; padding: var(--space-1) var(--space-2); background: var(--surface-raised); font-style: normal; }}
.flow {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: var(--space-3); }}
.flow-item {{ border: 1px solid var(--border); border-radius: var(--radius-md); padding: var(--space-4); background: var(--surface-raised); }}
.flow-item b {{ display: block; color: var(--accent); margin-bottom: var(--space-2); }}
.table-scroll {{ overflow-x: auto; border: 1px solid var(--border); border-radius: var(--radius-md); }}
table {{ width: 100%; border-collapse: collapse; min-width: 980px; background: var(--surface-raised); }}
th {{ text-align: left; background: hsl(38, 30%, 90%); color: var(--ink); padding: var(--space-3); font-size: var(--text-sm); }}
td {{ padding: var(--space-3); border-top: 1px solid var(--border); vertical-align: top; }}
td small {{ display: block; color: var(--muted); margin-top: var(--space-1); }}
.mono {{ font-weight: 900; color: var(--accent-blue); }}
.prompt-grid {{ display: grid; grid-template-columns: repeat(2, 1fr); gap: var(--space-4); }}
.prompt-card {{ border: 1px solid var(--border); border-radius: var(--radius-md); background: var(--surface-raised); padding: var(--space-5, 20px); }}
.prompt-head {{ display: flex; justify-content: space-between; gap: var(--space-3); margin-bottom: var(--space-3); }}
.prompt-head span {{ color: var(--accent); font-weight: 700; }}
pre {{ white-space: pre-wrap; word-break: break-word; margin: var(--space-3) 0 0; padding: var(--space-4); border-radius: var(--radius-sm); background: hsl(36, 30%, 92%); color: var(--ink-2); font-family: inherit; }}
.image-grid {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: var(--space-4); }}
figure {{ margin: 0; border: 1px solid var(--border); background: var(--surface-raised); border-radius: var(--radius-md); overflow: hidden; }}
figure img {{ width: 100%; aspect-ratio: 3 / 4; object-fit: cover; display: block; background: var(--surface-soft); }}
figcaption {{ padding: var(--space-2) var(--space-3); color: var(--muted); font-size: var(--text-sm); }}
.note {{ color: var(--muted); font-size: var(--text-sm); }}
@media (max-width: 980px) {{
  .page {{ width: min(100% - 32px, 760px); }}
  .hero {{ grid-template-columns: 1fr; min-height: auto; padding: var(--space-8); }}
  .stats, .concerns, .flow, .prompt-grid, .image-grid {{ grid-template-columns: 1fr; }}
}}
</style>
</head>
<body>
<main class="page">
  <header class="hero">
    <div>
      <span class="brand">详情页顾虑顺序 Brief Skill</span>
      <h1>详情页不是越长越好，先把顾虑排对</h1>
      <p class="lead">把评价、问大家、产品资料和竞品详情页合成一份 12 屏详情页 Brief。先判断买家最担心什么，再决定每一屏该回答什么。</p>
      <div class="verdict">最终判断：这份详情页应优先解决「{esc(brief[0]['回答的顾虑'])}」，再补充规格、证据、使用和售后边界。</div>
      <p class="lead" style="margin-top: var(--space-4); font-size: var(--text-base);">本报告不预设类目答案，顾虑排序来自当前样本。不同类目第一屏要回答的问题会变化。</p>
    </div>
    <div class="hero-card">
      <div class="kicker">DETAIL PAGE BRIEF DASHBOARD</div>
      <h2>{esc(stats['total_text'])} 条有效文本片段</h2>
      <div class="stats">
        <div class="stat"><b>{esc(stats['review_rows'])}</b><span>评价样本行</span></div>
        <div class="stat"><b>{esc(stats['qa_rows'])}</b><span>问大家样本行</span></div>
        <div class="stat"><b>{esc(stats['competitor_image_count'])}</b><span>竞品详情页图</span></div>
        <div class="stat"><b>{esc(len(brief))}</b><span>屏 Brief</span></div>
      </div>
      <div class="read-first">
        <h3>先看这里</h3>
        <ol>{top_actions}</ol>
      </div>
    </div>
  </header>

  <section>
    <div class="section-head">
      <div><h2>买家顾虑排序</h2><p>评价和问大家一起看：评价偏购买后的真实反馈，问大家偏下单前的不确定。</p></div>
      <span class="note">按关键词信号强度粗排</span>
    </div>
    <div class="concerns">{concern_cards}</div>
  </section>

  <section>
    <div class="section-head">
      <div><h2>12 屏详情页任务链</h2><p>每一屏只承担一个主要任务，避免把卖点、证书、场景和促销全部塞到一起。</p></div>
    </div>
    <div class="flow">
      <div class="flow-item"><b>先承诺结果</b>首屏和痛点先回答为什么要继续看。</div>
      <div class="flow-item"><b>再补证据</b>机制、材质、规格让卖点可信。</div>
      <div class="flow-item"><b>再降门槛</b>步骤、场景、对比帮助买家判断适不适合。</div>
      <div class="flow-item"><b>最后收风险</b>包装、售后、FAQ 处理下单前最后犹豫。</div>
    </div>
    <div class="table-scroll" style="margin-top: var(--space-6);">
      <table>
        <thead><tr><th>屏序</th><th>屏幕任务</th><th>经营判断</th><th>建议画面</th><th>建议主文案</th></tr></thead>
        <tbody>{screen_rows}</tbody>
      </table>
    </div>
  </section>

  <section>
    <div class="section-head">
      <div><h2>作图 Prompt Brief</h2><p>这里不是最终画面，而是给设计师或详情页出图技能使用的图位任务。</p></div>
    </div>
    <div class="prompt-grid">{prompt_cards}</div>
  </section>

  <section>
    <div class="section-head">
      <div><h2>证据索引</h2><p>把顾虑、出现强度、买家原话和经营动作对应起来，方便回查。</p></div>
    </div>
    <div class="table-scroll">
      <table>
        <thead><tr><th>顾虑主题</th><th>信号数</th><th>主要来源</th><th>买家文本节选</th><th>对应动作</th></tr></thead>
        <tbody>{evidence_rows}</tbody>
      </table>
    </div>
  </section>

  <section>
    <div class="section-head">
      <div><h2>筛选后的详情页模块样例</h2><p>本报告只展示与详情页信息承接相关的素材，活动券、补贴横幅、声明条等不进入预览。</p></div>
      <span class="note">展示 {esc(len(images))} 张，过滤 {esc(skipped_image_count)} 张</span>
    </div>
    <div class="image-grid">{image_tiles}</div>
  </section>
</main>
</body>
</html>"""
    path.write_text(html_text, encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--input-dir", required=True)
    parser.add_argument("--output-dir", required=True)
    parser.add_argument("--product-name")
    parser.add_argument("--export-csv", action="store_true", help="Also export CSV tables for automation or spreadsheet review.")
    args = parser.parse_args()

    input_dir = Path(args.input_dir)
    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    assets_dir = output_dir / "assets" / "detail_images"

    reviews, qa, product_rows = [], [], []
    for sub in ["00-评价和问大家", "02-产品资料"]:
        folder = input_dir / sub
        if folder.exists():
            r, q, p = collect_table_texts(folder)
            reviews.extend(r)
            qa.extend(q)
            product_rows.extend(p)
    source_counts = count_source_rows(input_dir / "00-评价和问大家")

    competitor_images = extract_images(input_dir / "01-竞品详情页图", assets_dir) if (input_dir / "01-竞品详情页图").exists() else []
    display_images, skipped_image_count = select_display_images(competitor_images)
    self_images = extract_images(input_dir / "03-自家当前详情页_可选", output_dir / "assets" / "self_detail_images") if (input_dir / "03-自家当前详情页_可选").exists() else []

    product = infer_product(product_rows, args.product_name)
    all_texts = reviews + qa
    concerns = summarize_concerns(reviews, qa)
    brief = build_brief(product, concerns, len(competitor_images), bool(self_images))
    prompts = build_main_image_prompts(product.get("商品标题", "当前商品"), concerns)
    stats = {
        "review_count": len(reviews),
        "qa_count": len(qa),
        "review_rows": source_counts["review_rows"] or len(reviews),
        "qa_rows": source_counts["qa_rows"] or len(qa),
        "total_text": len(all_texts),
        "competitor_image_count": len(competitor_images),
        "self_image_count": len(self_images),
    }

    concern_rows = [
        {"顾虑主题": c["name"], "信号数": c["score"], "评价信号": c.get("review_score", 0), "问大家信号": c.get("qa_score", 0), "主要来源": c.get("source_bias", ""), "经营动作": c["action_hint"], "证据节选": c["examples"]}
        for c in concerns
    ]
    if args.export_csv:
        tables_dir = output_dir / "内部表格_可选"
        tables_dir.mkdir(parents=True, exist_ok=True)
        write_csv(tables_dir / "concern_summary.csv", concern_rows)
        write_csv(tables_dir / "detail_page_brief_12_screens.csv", brief)
        write_csv(tables_dir / "detail_page_image_prompts.csv", prompts)
    render_md(output_dir / "详情页顾虑顺序Brief.md", product, stats, concerns, brief, prompts)
    render_html(output_dir / "详情页顾虑顺序Brief报告.html", product, stats, concerns, brief, prompts, display_images, skipped_image_count)
    (output_dir / "detail_brief.json").write_text(json.dumps({
        "product": product,
        "stats": stats,
        "concerns": concerns,
        "brief": brief,
        "image_prompts": prompts,
        "competitor_images": [str(p) for p in competitor_images],
        "display_images": [str(p) for p in display_images],
        "skipped_preview_image_count": skipped_image_count,
        "self_detail_available": bool(self_images),
    }, ensure_ascii=False, indent=2), encoding="utf-8")
    print(str(output_dir / "详情页顾虑顺序Brief报告.html"))


if __name__ == "__main__":
    main()
