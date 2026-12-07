#!/usr/bin/env python3
"""Validate a checklist manuscript and render a simple, table-free DOCX."""

import argparse
import io
import json
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

BLUE_INTRO = "*建议优先提供英文资料，中文资料也可。"
BLUE_FIRST = "*其余产品小类请按实际情况继续补充，可参照以上框架提供资料。"
BLUE_OTHER = "*请根据实际产品类目补充该大类下的产品小类，并参照以上框架提供资料。"
BLUE_TRENDS = "*此部分可提供已有行业文章、技术文章、白皮书、展会资料、公众号文章、行业报告或内部培训资料。"
PRODUCT_LABELS = (
    "产品概述 (Product Overview)：",
    "产品特性 (Product Features)：",
    "应用场景 (Applications)：",
    "产品规格参数 (Product Specifications)：",
)
HEADING = re.compile(r"^(\d+(?:\.\d+)*)(?:\.\s+|\s+)(\S.*)$")
CJK = re.compile(r"[\u3400-\u9fff]")
BILINGUAL = re.compile(r"(?P<zh>.*[\u3400-\u9fff].*?)\s*\((?P<en>[^()\u3400-\u9fff]*[A-Za-z][^()\u3400-\u9fff]*)\)")
PURE_MODEL = re.compile(r"(?=[^()]*\d)[A-Za-z0-9][A-Za-z0-9 ._/+\-]*")
INVALID_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff\ud800-\udfff]")
RESTRICTION = re.compile(r"不提交|无需提交|不提供|无需提供|脱敏|公开授权|获准公开|批准公开|获授权")
MAX_RESTRICTION_PARAGRAPHS = 6
SMALL_WORDS = {"a", "an", "and", "as", "at", "but", "by", "for", "from", "in",
               "into", "of", "on", "or", "per", "the", "to", "via", "vs",
               "with", "without"}
LIST_NUMBER = re.compile(r"^\s*(?:\d+[.、)）]|[（(]\d+[)）])")
RESEARCH_LEAK = re.compile(r"截图|官网索引|公开索引|索引显示|官网显示|下架|域名|双站|核对.{0,30}(?:中文名|展示名|名称)")
TEMPLATE_RESIDUE = re.compile(r"源代码|源码|访问凭证|软件接口|数据接口|接口资料")
QUALITY_TRACE = re.compile(r"(?<![A-Za-z])(?i:COA)(?![A-Za-z])|分析证书|批号|批次|标签|追溯")
MAX_QUALITY_TRACE_PARAGRAPHS = 5
FAQ_FILE_QUERY = re.compile(r"(?<![A-Za-z])(?i:COA|M?SDS)(?![A-Za-z])|证书|报告|文件|批号|下载|索取|获取|查询")
MAX_FAQ_FILE_QUERIES = 2
SYSTEM_WORD_LIMITS = {"条目": 3, "正式用途": 3, "适用时": 3, "相关": 12}
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _strings(value, name):
    if not isinstance(value, list) or not value:
        raise ValueError(f"{name} 必须是非空字符串数组。")
    if any(not isinstance(s, str) or not s.strip() or s != s.strip() for s in value):
        raise ValueError(f"{name} 必须只包含非空、首尾无空白的字符串。")
    if len(set(value)) != len(value):
        raise ValueError(f"{name} 中有重复名称。")
    return value


def _check_bilingual(name, original):
    """Titles must be “中文 (English)”; a pure model number (digits, no brackets, no Chinese) is exempt."""
    if PURE_MODEL.fullmatch(name):
        return
    if not BILINGUAL.fullmatch(name):
        raise ValueError(f"标题须为“中文 (English)”格式（中文译名在前，括号内为英文原名）：{original}")


def validate(data):
    if not isinstance(data, dict):
        raise ValueError("JSON 顶层必须是对象。")
    categories = _strings(data.get("product_categories"), "product_categories")
    subcategories = _strings(data.get("first_category_subcategories"), "first_category_subcategories")
    paragraphs = data.get("paragraphs")
    if not isinstance(paragraphs, list) or not paragraphs:
        raise ValueError("paragraphs 必须是非空数组。")
    for i, p in enumerate(paragraphs):
        if not isinstance(p, dict) or p.get("kind") not in {"title", "heading", "label", "text", "blue", "list"}:
            raise ValueError(f"第 {i + 1} 段的 kind 无效。")
        text = p.get("text")
        if not isinstance(text, str) or not text.strip() or text != text.strip():
            raise ValueError(f"第 {i + 1} 段的 text 必须为非空且首尾无空白的字符串。")
        if INVALID_XML.search(text) or "\n" in text or "\r" in text:
            raise ValueError(f"第 {i + 1} 段包含 XML 无效字符或换行，请拆成独立段落。")
        if p["kind"] == "label":
            _check_bilingual(re.sub(r"[：:]$", "", text), text)
        if p["kind"] == "list" and LIST_NUMBER.match(text):
            raise ValueError("编号列表项不要手写编号。")
    if paragraphs[0]["kind"] != "title" or sum(p["kind"] == "title" for p in paragraphs) != 1:
        raise ValueError("必须仅有一个 title，且位于第一段。")
    if len(paragraphs) < 2 or paragraphs[1] != {"kind": "blue", "text": BLUE_INTRO}:
        raise ValueError("标题后必须紧接英文资料蓝色提示。")

    headings = {}
    last_child = {}
    current = None
    for i, p in enumerate(paragraphs):
        if p["kind"] != "heading":
            continue
        match = HEADING.fullmatch(p["text"])
        if not match:
            raise ValueError(f"第 {i + 1} 段标题编号格式无效：{p['text']}")
        parts = tuple(int(s) for s in match.group(1).split("."))
        if len(parts) > 3 or any(n < 1 for n in parts):
            raise ValueError(f"第 {i + 1} 段标题层级无效。")
        parent = parts[:-1]
        if parent and (parent not in headings or current is None or current[:len(parent)] != parent):
            raise ValueError(f"标题 {match.group(1)} 的父标题缺失或不在当前章节。")
        if parts[-1] != last_child.get(parent, 0) + 1:
            raise ValueError(f"标题 {match.group(1)} 的编号不连续。")
        last_child[parent] = parts[-1]
        _check_bilingual(match.group(2), p["text"])
        headings[parts] = (i, match.group(2))
        current = parts
    for number in [(1,), (2,), (3,), (4,), (5,), (6,), (7,),
                   (1, 1), (1, 2), (1, 3), (3, 1), (3, 2),
                   (4, 1), (4, 2), (5, 1), (5, 2)]:
        if number not in headings:
            raise ValueError(f"缺少必要标题 {'.'.join(map(str, number))}。")
    if any(key[0] > 7 for key in headings):
        raise ValueError("只能包含 1 至 7 七个一级章节。")

    allowed_sections = {1: 3, 3: 2, 4: 2, 5: 2, 6: 0, 7: 0}
    for key in headings:
        if len(key) == 2 and key[0] != 2 and key[1] > allowed_sections[key[0]]:
            raise ValueError(f"模板不允许额外的二级标题 {key[0]}.{key[1]}。")
    solution_titles = {
        (3, 1): (r"ODM/OEM\s*解决方案\s*\(ODM/OEM Solutions\)",
                 "ODM/OEM 解决方案 (ODM/OEM Solutions)"),
        (3, 2): (r"行业解决方案\s*\(Industry Solutions\)",
                 "行业解决方案 (Industry Solutions)"),
    }
    for key, (pattern, title) in solution_titles.items():
        if not re.fullmatch(pattern, headings[key][1]):
            raise ValueError(f"标题 {key[0]}.{key[1]} 必须是：{title}")

    for n, category in enumerate(categories, 1):
        key = (2, n)
        expected = f"产品大类{n}：{category}"
        if key not in headings or headings[key][1] != expected:
            raise ValueError(f"产品大类 {n} 必须是：2.{n} {expected}")
    actual_categories = [k for k in headings if len(k) == 2 and k[0] == 2]
    if len(actual_categories) != len(categories):
        raise ValueError("产品大类标题数量与目录不一致。")
    expected_subs = subcategories[:5]
    actual_subs = [k for k in headings if len(k) == 3 and k[:2] == (2, 1)]
    if len(actual_subs) != len(expected_subs):
        raise ValueError("第一大类只应展开实际存在的前五个小类。")
    for n, name in enumerate(expected_subs, 1):
        key = (2, 1, n)
        if key not in headings or headings[key][1] != name:
            raise ValueError(f"小类 2.1.{n} 与目录名称或顺序不一致。")
        start = headings[key][0] + 1
        next_heading = next((i for i in range(start, len(paragraphs))
                             if paragraphs[i]["kind"] == "heading"), len(paragraphs))
        block = paragraphs[start:next_heading]
        labels = [p["text"] for p in block if p["kind"] == "label"]
        if labels != list(PRODUCT_LABELS):
            raise ValueError(f"小类 2.1.{n} 必须依次包含四个标准产品资料要点。")
        for label in PRODUCT_LABELS:
            idx = next(i for i, p in enumerate(block) if p["kind"] == "label" and p["text"] == label)
            if idx + 1 >= len(block) or block[idx + 1]["kind"] != "text":
                raise ValueError(f"小类 2.1.{n} 的 {label} 后缺少正文。")
    if any(k[0] == 2 and len(k) == 3 and k[1] != 1 for k in headings):
        raise ValueError("其他产品大类不能展开小类。")

    expected_blue_positions = {1: BLUE_INTRO}
    for n in range(1, len(categories) + 1):
        start = headings[(2, n)][0]
        end = headings[(2, n + 1)][0] if n < len(categories) else headings[(3,)][0]
        block = paragraphs[start + 1:end]
        if n == 1:
            if not block or block[-1] != {"kind": "blue", "text": BLUE_FIRST}:
                raise ValueError("第一产品大类结尾缺少蓝色补充提示。")
            expected_blue_positions[end - 1] = BLUE_FIRST
        else:
            if block != [{"kind": "blue", "text": BLUE_OTHER}]:
                raise ValueError(f"产品大类 {n} 只能包含大类标题和蓝色补充提示。")
            expected_blue_positions[start + 1] = BLUE_OTHER
    trends = headings[(5,)][0] + 1
    expected_blue_positions[trends] = BLUE_TRENDS
    actual_blue_positions = {i: p["text"] for i, p in enumerate(paragraphs) if p["kind"] == "blue"}
    if actual_blue_positions != expected_blue_positions:
        raise ValueError("蓝色提示的内容、位置或数量有误。")

    six_start = headings[(6,)][0]
    seven_start = headings[(7,)][0]
    list_indices = [i for i, p in enumerate(paragraphs) if p["kind"] == "list"]
    if any(i <= six_start or i >= seven_start for i in list_indices):
        raise ValueError("编号列表只能用于第 6 章示例问题。")
    if any(p["kind"] == "label" for p in paragraphs[six_start + 1:seven_start]):
        raise ValueError("第 6 章示例问题请使用 list，不使用资料要点标题。")
    chapter_lists = [i for i in list_indices if six_start < i < seven_start]
    if (len(chapter_lists) != 7
            or chapter_lists != list(range(chapter_lists[0], chapter_lists[0] + 7))):
        raise ValueError("第 6 章须包含 7 个连续的示例问题编号列表。")
    _knowledge_profile(data, expected_subs)
    return paragraphs


def _knowledge_profile(data, expanded):
    """Return the validated industry-agnostic knowledge profile, or None when absent."""
    profile = data.get("knowledge_profile")
    if profile is None:
        return None
    if (not isinstance(profile, dict) or "required_fields" not in profile
            or set(profile) - {"required_fields", "subcategory_focus"}):
        raise ValueError("knowledge_profile 必须是对象，含 required_fields 及可选的 subcategory_focus。")
    fields = profile["required_fields"]
    if not isinstance(fields, list) or not fields:
        raise ValueError("knowledge_profile.required_fields 必须是非空数组。")
    names = []
    for field in fields:
        if (not isinstance(field, dict) or not {"name", "keywords"} <= set(field) <= {"name", "keywords", "condition"}
                or not isinstance(field["name"], str) or not field["name"].strip()
                or not isinstance(field.get("condition", "x"), str) or not field.get("condition", "x").strip()):
            raise ValueError("required_fields 每项必须含非空 name 和 keywords，可选非空 condition。")
        _strings(field["keywords"], f"字段“{field['name']}”的 keywords")
        names.append(field["name"])
    if len(set(names)) != len(names):
        raise ValueError("required_fields 中有重复字段名。")
    focus = profile.get("subcategory_focus", {})
    if not isinstance(focus, dict):
        raise ValueError("knowledge_profile.subcategory_focus 必须是对象。")
    for name, keywords in focus.items():
        if name not in expanded:
            raise ValueError(f"subcategory_focus 中的“{name}”不是已展开的小类。")
        _strings(keywords, f"小类“{name}”的 subcategory_focus")
    return {"required_fields": fields, "subcategory_focus": focus}


def _has_keyword(text, keywords):
    lowered = text.lower()
    return any(k.lower() in lowered for k in keywords)


def profile_warnings(data, paragraphs):
    """Warn when expanded subcategories do not collect the profile's required fields."""
    expanded = data["first_category_subcategories"][:5]
    profile = _knowledge_profile(data, expanded)
    if profile is None:
        return ["警告：稿件未提供 knowledge_profile；请先按当前行业建立知识画像和必收字段，"
                "确认每个展开小类都收集了相关产品与行业知识。"]
    starts = {}
    for i, p in enumerate(paragraphs):
        match = HEADING.fullmatch(p["text"]) if p["kind"] == "heading" else None
        if match and match.group(1).startswith("2.1.") and match.group(1).count(".") == 2:
            starts[match.group(2)] = i
    warnings = []
    for name in expanded:
        start = starts.get(name)
        if start is None:
            continue
        end = next((i for i in range(start + 1, len(paragraphs))
                    if paragraphs[i]["kind"] == "heading"), len(paragraphs))
        block = "\n".join(p["text"] for p in paragraphs[start + 1:end]
                          if p["kind"] in {"label", "text"})
        missing = [f["name"] + (f"（{f['condition']}）" if "condition" in f else "")
                   for f in profile["required_fields"]
                   if not _has_keyword(block, f["keywords"])]
        focus = profile["subcategory_focus"].get(name)
        if focus and not _has_keyword(block, focus):
            missing.append("分类名所指属性（" + "、".join(focus) + "）")
        if missing:
            warnings.append(f"警告：小类“{name}”未覆盖知识画像中的必收字段：" + "；".join(missing)
                            + "。请在产品要点中实际收集这些资料，不要只堆砌关键词。")
        sections, label = {}, None
        for p in paragraphs[start + 1:end]:
            if p["kind"] == "label":
                label = p["text"]
            elif p["kind"] == "text" and label:
                sections[label] = sections.get(label, "") + p["text"]
        repeated = []
        for f in profile["required_fields"]:
            hits = [re.sub(r"\s*\(.*$", "", lab) for lab, body in sections.items()
                    if _has_keyword(body, f["keywords"])]
            if len(hits) > 1:
                repeated.append(f"{f['name']}（{'、'.join(hits)}）")
        if repeated:
            warnings.append(f"警告：小类“{name}”中同一必收字段出现在多个产品要点：" + "；".join(repeated)
                            + "。请按分工只在一个要点中收集（概述放身份，特性放性能/质量/鉴别，"
                            "应用场景放用途与边界，规格参数放规格/形态/包装/使用与储运条件），确需关联时简短引用。")
    return warnings


def word_count(paragraphs):
    text = "\n".join(p["text"] for p in paragraphs)
    return len(re.findall(r"[\u3400-\u9fff]", text)) + len(re.findall(r"[A-Za-z]+(?:[-'][A-Za-z]+)*", text))


def _title_case_violation(text):
    parens = re.findall(r"\([^()]*\)", text)
    if not parens:
        return False
    for i, word in enumerate(parens[-1][1:-1].split()):
        for j, segment in enumerate(word.split("-")):
            if not segment or not "a" <= segment[0] <= "z":
                continue
            if i == 0 and j == 0:
                return True
            if segment.lower() not in SMALL_WORDS:
                return True
    return False


def style_warnings(paragraphs):
    warnings = []
    count = word_count(paragraphs)
    if count > 6000:
        warnings.append(
            f"警告：篇幅超过 6000 字上限（当前 {count}）；请压缩各要点表述，优先删除重复限定语，不要删减模板主题。")
    elif count < 4500:
        warnings.append(
            f"警告：篇幅明显少于约 6000 字目标（当前 {count}）；请确认各板块未过于空泛，不要虚构内容凑字。")
    restricted = sum(1 for p in paragraphs
                     if p["kind"] == "text" and RESTRICTION.search(p["text"]))
    if restricted > MAX_RESTRICTION_PARAGRAPHS:
        warnings.append(
            f"警告：{restricted} 个正文段落包含限制性表述（上限 {MAX_RESTRICTION_PARAGRAPHS}）；"
            "公开资料边界应集中在开头说明及案例、认证等必要位置，其余段落只写需要提供的资料。")
    bad_titles = []
    for p in paragraphs:
        if p["kind"] in {"heading", "label"} and _title_case_violation(p["text"]):
            if p["text"] not in bad_titles:
                bad_titles.append(p["text"])
    if bad_titles:
        warnings.append("警告：以下标题英文未使用 Title Case：\n"
                        + "\n".join(f"  - {text}" for text in bad_titles))
    leaks = [p["text"] for p in paragraphs
             if p["kind"] in {"label", "text", "list"} and RESEARCH_LEAK.search(p["text"])]
    if leaks:
        warnings.append("警告：以下段落像研究记录或网站整改要求（截图、官网索引、域名、下架、核对名称等），"
                        "不应出现在客户版；请改写为“请提供……”的资料收集要求：\n"
                        + "\n".join(f"  - {text}" for text in leaks))
    body_start = next((i for i, p in enumerate(paragraphs) if p["kind"] == "heading"), 0)
    residue = [p["text"] for p in paragraphs[body_start:]
               if p["kind"] in {"label", "text", "list"} and TEMPLATE_RESIDUE.search(p["text"])]
    if residue:
        warnings.append("警告：以下段落提到源代码、访问凭证或软件/数据接口；仅当行业确实涉及软件、控制系统或数据接口时保留，"
                        "否则是其他行业模板残留，请删除或改写为本行业资料：\n"
                        + "\n".join(f"  - {text}" for text in residue))
    trace = sum(1 for p in paragraphs
                if p["kind"] in {"text", "list"} and QUALITY_TRACE.search(p["text"]))
    if trace > MAX_QUALITY_TRACE_PARAGRAPHS:
        warnings.append(
            f"警告：{trace} 个正文段落提到 COA、批号、标签或追溯（上限 {MAX_QUALITY_TRACE_PARAGRAPHS}）；"
            "请集中放在认证与资质、质量能力及第 7 章质量/追溯条目，产品、方案、案例、趋势和 FAQ 改为收集产品与行业知识。")
    faq_files = [p["text"] for p in paragraphs
                 if p["kind"] == "list" and FAQ_FILE_QUERY.search(p["text"])]
    if len(faq_files) > MAX_FAQ_FILE_QUERIES:
        warnings.append(
            f"警告：第 6 章有 {len(faq_files)} 个示例问题围绕文件或证书查询（上限 {MAX_FAQ_FILE_QUERIES}）；"
            "请改为覆盖产品基础知识、术语、质量文件含义、用途限制、选型或采购及售后。")
    body = "\n".join(p["text"] for p in paragraphs if p["kind"] in {"text", "list"})
    overused = [f"“{word}” {body.count(word)} 次（上限 {limit}）"
                for word, limit in SYSTEM_WORD_LIMITS.items() if body.count(word) > limit]
    if overused:
        warnings.append("警告：系统化措辞重复过多：" + "；".join(overused)
                        + "。请改用自然、简洁、客户能理解的说法，术语保持专业准确。")
    return warnings


def _section_text(paragraphs, start_prefix, stop):
    """Text/list bodies after the heading starting with start_prefix until stop(heading text) is true."""
    start = next((i for i, p in enumerate(paragraphs)
                  if p["kind"] == "heading" and p["text"].startswith(start_prefix)), None)
    if start is None:
        return None
    out = []
    for p in paragraphs[start + 1:]:
        if p["kind"] == "heading" and stop(p["text"]):
            break
        if p["kind"] in {"text", "list"}:
            out.append(p["text"])
    return "\n".join(out)


def structure_warnings(paragraphs):
    """Check generic, industry-agnostic instructions in the opening, product chapter and trends."""
    warnings = []
    first_heading = next((i for i, p in enumerate(paragraphs) if p["kind"] == "heading"), len(paragraphs))
    intro = "\n".join(p["text"] for p in paragraphs[:first_heading] if p["kind"] == "text")
    gaps = [name for name, pattern in (
        ("对应产品或规格", r"产品|规格|型号"), ("单位", r"单位"),
        ("检测方法", r"检测方法|测试方法|试验方法"), ("测试条件", r"测试条件|试验条件|检测条件"),
        ("可追溯编号（批次、序列号、版本等）", r"编号|序列号|版本"),
    ) if not re.search(pattern, intro)]
    if gaps:
        warnings.append("警告：开头统一说明缺少：" + "、".join(gaps)
                        + "；请要求数据注明对应产品或规格、单位、检测方法和测试条件，"
                        "涉及批次、序列号、版本等可追溯单元的结果注明对应编号。")
    chapter2 = _section_text(paragraphs, "2. ", lambda text: True)
    if chapter2 is not None and not re.search(r"商业", chapter2):
        warnings.append("警告：第 2 章标题后缺少商业目录说明；请说明官网分类为商业目录，不一定代表科学、技术或法规分类，"
                        "产品如属于多个类别请说明对应关系、实际类别、供应形态和用途。")
    for number in ("5.1 ", "5.2 "):
        trend = _section_text(paragraphs, number, lambda text: True)
        if trend is None:
            continue
        missing = [name for name, pattern in (("近年变化", r"近年|近几年|最近|变化"),
                                              ("证据来源", r"来源|依据|出处"))
                   if not re.search(pattern, trend)]
        if missing:
            warnings.append(f"警告：{number.strip()} 趋势要点未询问" + "、".join(missing)
                            + "；请询问近年的变化、证据来源、时间和适用范围，而不只是基础概念。")
    return warnings


def _paragraph(p):
    kind, text = p["kind"], p["text"]
    if kind == "list":
        return ('<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
                '<w:spacing w:before="0" w:beforeAutospacing="1" w:after="0" w:afterAutospacing="1"/>'
                '<w:ind w:left="360" w:hanging="360"/></w:pPr>'
                f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p>')
    if kind == "title":
        style = "Heading1"
    elif kind == "heading":
        depth = len(HEADING.fullmatch(text).group(1).split("."))
        style = f"Heading{depth + 1}"
    elif kind in {"label", "text"}:
        style = "NormalWeb"
    else:
        style = None
    ppr = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style else ""
    if kind == "label":
        rpr = '<w:rPr><w:rStyle w:val="Strong"/></w:rPr>'
    elif kind == "blue":
        rpr = ('<w:rPr><w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体" w:cs="宋体"/>'
               '<w:b/><w:bCs/><w:color w:val="0000FF"/></w:rPr>')
    else:
        rpr = ""
    return f'<w:p>{ppr}<w:r>{rpr}<w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p>'


def render(data):
    """Validate the full manuscript, then build DOCX bytes; never skips validation."""
    return _render(validate(data))


def read_docx(path):
    """Rebuild a manuscript from a DOCX so an exported or edited file can be re-validated."""
    w = "{%s}" % W_NS
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("word/document.xml"))
    paragraphs = []
    for p in root.iter(w + "p"):
        text = "".join(t.text or "" for t in p.iter(w + "t")).strip()
        if not text:
            continue
        style = p.find(f"{w}pPr/{w}pStyle")
        style = style.get(w + "val") if style is not None else ""
        level = re.fullmatch(r"(?i)heading\s*(\d)", style)
        if p.find(f"{w}pPr/{w}numPr") is not None:
            kind = "list"
        elif level:
            kind = "title" if level.group(1) == "1" else "heading"
        elif any(c.get(w + "val", "").upper() == "0000FF" for c in p.iter(w + "color")):
            kind = "blue"
        elif any(s.get(w + "val") == "Strong" for s in p.iter(w + "rStyle")) or p.find(f".//{w}rPr/{w}b") is not None:
            kind = "label"
        else:
            kind = "text"
        paragraphs.append({"kind": kind, "text": text})
    categories, subs = [], []
    for p in paragraphs:
        if p["kind"] != "heading":
            continue
        match = HEADING.fullmatch(p["text"])
        if not match:
            continue
        parts = match.group(1).split(".")
        if len(parts) == 2 and parts[0] == "2":
            categories.append(re.sub(r"^产品大类\d+：", "", match.group(2)))
        elif len(parts) == 3 and parts[:2] == ["2", "1"]:
            subs.append(match.group(2))
    return {"product_categories": categories or ["（缺少产品大类）"],
            "first_category_subcategories": subs or ["（缺少第一大类小类）"],
            "paragraphs": paragraphs}


def _render(paragraphs):
    ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    document = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<w:document {ns}><w:body>'
                + "".join(_paragraph(p) for p in paragraphs)
                + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
                  '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/>'
                  '</w:sectPr></w:body></w:document>')
    heading_styles = "".join(
        f'<w:style w:type="paragraph" w:styleId="Heading{level}">'
        f'<w:name w:val="heading {level}"/>'
        '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>'
        '<w:pPr><w:keepNext/>'
        '<w:spacing w:before="0" w:beforeAutospacing="1" w:after="0" w:afterAutospacing="1"/>'
        '<w:jc w:val="left"/>'
        f'<w:outlineLvl w:val="{level - 1}"/></w:pPr>'
        '<w:rPr><w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体" w:cs="宋体"/>'
        '<w:b/><w:bCs/>'
        f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/></w:rPr></w:style>'
        for level, size in ((1, 48), (2, 36), (3, 27), (4, 24)))
    styles = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
              f'<w:styles {ns}>'
              '<w:docDefaults><w:rPrDefault><w:rPr>'
              '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:cs="Times New Roman"/>'
              '</w:rPr></w:rPrDefault></w:docDefaults>'
              '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>'
              '<w:pPr><w:jc w:val="both"/></w:pPr>'
              '<w:rPr><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr></w:style>'
              + heading_styles
              + '<w:style w:type="paragraph" w:styleId="NormalWeb"><w:name w:val="Normal (Web)"/>'
                '<w:basedOn w:val="Normal"/>'
                '<w:pPr><w:spacing w:before="0" w:beforeAutospacing="1" w:after="0" w:afterAutospacing="1"/>'
                '<w:jc w:val="left"/></w:pPr>'
                '<w:rPr><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>'
              + '<w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/>'
                '<w:rPr><w:b/><w:bCs/></w:rPr></w:style>'
              + '</w:styles>')
    numbering = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 f'<w:numbering {ns}>'
                 '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/>'
                 '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
                 '<w:lvlText w:val="%1."/><w:lvlJc w:val="left"/>'
                 '<w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr>'
                 '<w:rPr><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:lvl></w:abstractNum>'
                 '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>')
    content_types = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                     '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                     '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                     '<Default Extension="xml" ContentType="application/xml"/>'
                     '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                     '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
                     '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
                     '</Types>')
    root_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
                 '</Relationships>')
    doc_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
                '</Relationships>')
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as z:
        for name, content in (("[Content_Types].xml", content_types), ("_rels/.rels", root_rels),
                              ("word/document.xml", document), ("word/styles.xml", styles),
                              ("word/numbering.xml", numbering),
                              ("word/_rels/document.xml.rels", doc_rels)):
            z.writestr(name, content.encode("utf-8"))
    return buffer.getvalue()


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="UTF-8 JSON 稿件；配合 --verify 时为待检查的 DOCX")
    parser.add_argument("output", type=Path, nargs="?", help="新建 DOCX 文件")
    parser.add_argument("--verify", action="store_true",
                        help="只检查已有 DOCX（含导出后人工或 AI 修改过的版本）的结构，不生成文件")
    args = parser.parse_args(argv)
    if args.verify:
        try:
            if args.output is not None:
                raise ValueError("--verify 只接受一个 DOCX 路径。")
            paragraphs = validate(read_docx(args.input))
        except (OSError, ValueError, KeyError, zipfile.BadZipFile, ET.ParseError) as exc:
            print(f"检查未通过：{exc}", file=sys.stderr)
            return 1
        print(f"结构检查通过：{args.input}")
        print(f"近似字数（中文字符 + 英文单词，含标题和提示）：{word_count(paragraphs)}")
        for warning in style_warnings(paragraphs) + structure_warnings(paragraphs):
            print(warning)
        return 0
    if args.output is None:
        parser.error("需要输出 DOCX 路径。")
    try:
        if args.output.suffix.lower() != ".docx":
            raise ValueError("输出文件必须使用 .docx 后缀。")
        with args.input.open(encoding="utf-8-sig") as f:
            data = json.load(f)
        paragraphs = validate(data)
        document = _render(paragraphs)
        with args.output.open("xb") as f:
            f.write(document)
    except (OSError, ValueError, json.JSONDecodeError) as exc:
        print(f"导出失败：{exc}", file=sys.stderr)
        return 1
    count = word_count(paragraphs)
    print(f"已生成：{args.output}")
    print(f"近似字数（中文字符 + 英文单词，含标题和提示）：{count}")
    for warning in (style_warnings(paragraphs) + structure_warnings(paragraphs)
                    + profile_warnings(data, paragraphs)):
        print(warning)
    print("请人工复核行业准确性、英文、公司名、蓝色提示及页面排版。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
