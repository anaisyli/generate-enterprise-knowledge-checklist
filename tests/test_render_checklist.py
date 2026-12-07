import copy
import importlib.util
import io
import json
import os
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "render_checklist.py"
SUBPROCESS_ENV = {**os.environ, "PYTHONIOENCODING": "utf-8"}
spec = importlib.util.spec_from_file_location("render_checklist", SCRIPT)
renderer = importlib.util.module_from_spec(spec)
spec.loader.exec_module(renderer)


def fixture(sub_count=6):
    categories = ["分拣机 (Sorters)", "输送机 (Conveyors)", "测量设备 (Measurement Equipment)"]
    subs = [f"小类{i} (Type {i})" for i in range(1, sub_count + 1)]
    paragraphs = []

    def add(kind, text):
        paragraphs.append({"kind": kind, "text": text})

    def heading(text):
        add("heading", text)

    add("title", "物流设备行业知识库清单")
    add("blue", renderer.BLUE_INTRO)
    for text in ("1. 公司介绍 (Company Profile)", "1.1 公司简介 (Company Overview)",
                 "1.2 公司能力 (Company Capabilities)", "1.3 发展历程 (Company Milestones)",
                 "2. 产品信息 (Product Information)", f"2.1 产品大类1：{categories[0]}"):
        heading(text)
    for i, sub in enumerate(subs[:5], 1):
        heading(f"2.1.{i} {sub}")
        for label in renderer.PRODUCT_LABELS:
            add("label", label)
            add("text", "请提供产品资料。")
    add("blue", renderer.BLUE_FIRST)
    for i, category in enumerate(categories[1:], 2):
        heading(f"2.{i} 产品大类{i}：{category}")
        add("blue", renderer.BLUE_OTHER)
    for text in ("3. 解决方案 (Solutions)", "3.1 ODM/OEM解决方案 (ODM/OEM Solutions)",
                 "3.2 行业解决方案 (Industry Solutions)", "4. 客户成功案例 (Customer Success Stories)",
                 "4.1 行业案例 (Industry Cases)", "4.2 其他案例 (Other Cases)",
                 "5. 行业趋势与未来展望 (Industry Trends & Outlook)"):
        heading(text)
    add("blue", renderer.BLUE_TRENDS)
    for text in ("5.1 技术趋势 (Technology Trends)", "5.2 市场趋势 (Market Trends)",
                 "6. 常见问题 (FAQ)"):
        heading(text)
    add("text", "请提供真实客户常问问题及正式回答。")
    add("text", "【示例问题】")
    for i in range(1, 8):
        add("list", f"示例问题{i}？")
    heading("7. 其他相关文件 (Other Documents)")
    return {"product_categories": categories, "first_category_subcategories": subs,
            "paragraphs": paragraphs}


class ChecklistTests(unittest.TestCase):
    def test_reference_templates_are_anonymized_and_keep_blue_notes(self):
        skill_root = SCRIPT.parents[1]
        templates = list((skill_root / "assets" / "templates").glob("*.docx"))
        self.assertEqual(len(templates), 5)
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        for path in templates:
            with self.subTest(template=path.name), zipfile.ZipFile(path) as z:
                self.assertFalse(any(name.startswith("docProps/") for name in z.namelist()))
                xml = ET.fromstring(z.read("word/document.xml"))
                self.assertGreater(len(xml.findall(".//w:color[@w:val='0000FF']", ns)), 0)
                self.assertEqual(xml.findall(".//w:hyperlink", ns), [])
                body = "".join(t.text or "" for t in xml.findall(".//w:t", ns))
                self.assertNotRegex(body, r"https?://|www\.")
                if path.name.startswith("体外诊断"):
                    self.assertIn("示例型号甲", body)

    def test_documentation_does_not_contain_real_urls(self):
        skill_root = SCRIPT.parents[1]
        for path in (skill_root / "README.md", skill_root / "SKILL.md",
                     skill_root / "references" / "workflow.md"):
            with self.subTest(path=path.name):
                text = path.read_text(encoding="utf-8")
                self.assertNotRegex(text, r"https?://|www\.")
                self.assertNotRegex(text, r"(?i)(?:[A-Z]:\\|\\\\[^\\\s]+\\[^\\\s]+)")

    def test_documentation_keeps_key_rules_without_template_residue(self):
        skill_root = SCRIPT.parents[1]
        docs = {path.name: path.read_text(encoding="utf-8") for path in (
            skill_root / "README.md", skill_root / "SKILL.md",
            skill_root / "references" / "workflow.md")}
        for name, text in docs.items():
            with self.subTest(path=name):
                for phrase in ("403", "Cloudflare", "尝试绕过", "截图", "HTML", "PDF",
                               "复制", "商业目录分类", "行业知识画像",
                               "knowledge_profile", "系统化词语"):
                    self.assertIn(phrase, text)
                self.assertNotIn("技术参数与接口资料", text)
        for name in ("SKILL.md", "workflow.md"):
            with self.subTest(path=name):
                for phrase in ("INCI", "SDS", "不推断人体使用", "过度流程化", "模板残留",
                               "任意行业", "非受监管行业", "重叠", "如实际开展相关业务",
                               "不得删除", "序列号", "商业目录", "证据来源", "内部规划",
                               "中文 (English)", "筛选页顺序", "分工"):
                    self.assertIn(phrase, docs[name])

    def test_limit_to_five_and_handle_fewer(self):
        for count in (1, 5, 6):
            with self.subTest(count=count):
                paragraphs = renderer.validate(fixture(count))
                heads = [p for p in paragraphs if p["kind"] == "heading"
                         and p["text"].startswith("2.1.")]
                self.assertEqual(len(heads), min(count, 5))

    def test_rejects_missing_product_subcategories(self):
        data = fixture()
        data["first_category_subcategories"] = []
        with self.assertRaisesRegex(ValueError, "非空"):
            renderer.validate(data)

    def test_accepts_standard_solution_titles(self):
        for odm_title in ("ODM/OEM解决方案 (ODM/OEM Solutions)",
                          "ODM/OEM 解决方案 (ODM/OEM Solutions)"):
            data = fixture()
            next(p for p in data["paragraphs"] if p["text"].startswith("3.1 "))["text"] = (
                f"3.1 {odm_title}")
            with self.subTest(title=odm_title):
                self.assertEqual(renderer.validate(data), data["paragraphs"])

    def test_rejects_custom_solution_titles(self):
        for number, title in (
            ("3.1", "定制解决方案 (Custom Solutions)"),
            ("3.1", "ODM/OEM 技术支持 (ODM/OEM Solutions)"),
            ("3.1", "ODM/OEM 解决方案 (Custom Solutions)"),
            ("3.2", "应用解决方案 (Application Solutions)"),
            ("3.2", "行业解决方案 (Application Solutions)"),
        ):
            data = fixture()
            next(p for p in data["paragraphs"] if p["text"].startswith(number + " "))["text"] = (
                f"{number} {title}")
            with self.subTest(number=number, title=title), self.assertRaisesRegex(
                ValueError, f"标题 {number.replace('.', r'[.]')} 必须是"
            ):
                renderer.validate(data)

    def test_rejects_extra_peer_sections(self):
        for chapter, last_section, next_chapter in (
            (1, 4, 2), (3, 3, 4), (3, 4, 4),
            (4, 3, 5), (4, 4, 5), (5, 3, 6), (6, 1, 7), (7, 1, None),
        ):
            data = fixture()
            paragraphs = data["paragraphs"]
            index = next((i for i, p in enumerate(paragraphs)
                          if next_chapter is not None and p["text"].startswith(f"{next_chapter}. ")),
                         len(paragraphs))
            first_extra = 4 if chapter == 1 else 1 if chapter in (6, 7) else 3
            paragraphs[index:index] = [
                {"kind": "heading", "text": f"{chapter}.{n} 附加主题 (Extra Topic)"}
                for n in range(first_extra, last_section + 1)
            ]
            with self.subTest(chapter=chapter, last_section=last_section), self.assertRaisesRegex(
                ValueError, "模板不允许额外的二级标题"
            ):
                renderer.validate(data)

    def test_rejects_number_gap_and_wrong_product_name(self):
        data = fixture()
        for p in data["paragraphs"]:
            if p["text"].startswith("2.2 "):
                p["text"] = p["text"].replace("2.2 ", "2.4 ", 1)
                break
        with self.assertRaisesRegex(ValueError, "不连续"):
            renderer.validate(data)
        data = fixture()
        data["first_category_subcategories"][0] = "其他 (Other)"
        with self.assertRaisesRegex(ValueError, "名称或顺序"):
            renderer.validate(data)

    def test_rejects_missing_or_moved_blue_and_extra_product_prose(self):
        for mutation in ("intro", "first", "other", "trend"):
            data = fixture()
            text = {"intro": renderer.BLUE_INTRO, "first": renderer.BLUE_FIRST,
                    "other": renderer.BLUE_OTHER, "trend": renderer.BLUE_TRENDS}[mutation]
            i = next(i for i, p in enumerate(data["paragraphs"]) if p["text"] == text)
            data["paragraphs"].pop(i)
            with self.subTest(mutation=mutation), self.assertRaises(ValueError):
                renderer.validate(data)
        data = fixture()
        i = next(i for i, p in enumerate(data["paragraphs"]) if p["text"] == renderer.BLUE_OTHER)
        data["paragraphs"].insert(i + 1, {"kind": "text", "text": "不应展开。"})
        with self.assertRaisesRegex(ValueError, "只能包含"):
            renderer.validate(data)

    def test_rejects_missing_label_and_extra_subcategory(self):
        data = fixture()
        data["paragraphs"].remove({"kind": "label", "text": renderer.PRODUCT_LABELS[0]})
        with self.assertRaisesRegex(ValueError, "四个标准"):
            renderer.validate(data)
        data = fixture()
        i = next(i for i, p in enumerate(data["paragraphs"]) if p["text"] == renderer.BLUE_FIRST)
        data["paragraphs"].insert(i, {"kind": "heading", "text": "2.1.6 小类6 (Type 6)"})
        with self.assertRaisesRegex(ValueError, "前五个"):
            renderer.validate(data)

    def test_output_is_word_xml_with_blue_text_and_no_tables(self):
        data = fixture()
        paragraphs = renderer.validate(data)
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source, out = root / "input.json", root / "result.docx"
            source.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
            run = subprocess.run([sys.executable, str(SCRIPT), str(source), str(out)],
                                 capture_output=True, text=True, encoding="utf-8", env=SUBPROCESS_ENV)
            self.assertEqual(run.returncode, 0, run.stderr)
            with zipfile.ZipFile(out) as z:
                for name in z.namelist():
                    ET.fromstring(z.read(name))
                xml = ET.fromstring(z.read("word/document.xml"))
            ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
            self.assertEqual(xml.findall(".//w:tbl", ns), [])
            result = []
            blue = []
            for p in xml.findall(".//w:body/w:p", ns):
                text = "".join(t.text or "" for t in p.findall(".//w:t", ns))
                result.append(text)
                if p.find(".//w:color[@w:val='0000FF']", ns) is not None:
                    blue.append(text)
            self.assertEqual(result, [p["text"] for p in paragraphs])
            self.assertEqual(blue, [p["text"] for p in paragraphs if p["kind"] == "blue"])
            before = out.read_bytes()
            rerun = subprocess.run([sys.executable, str(SCRIPT), str(source), str(out)],
                                   capture_output=True, text=True, encoding="utf-8", env=SUBPROCESS_ENV)
            self.assertNotEqual(rerun.returncode, 0)
            self.assertEqual(out.read_bytes(), before)

    def test_invalid_input_creates_no_output(self):
        data = copy.deepcopy(fixture())
        data["paragraphs"][1]["text"] = "不正确的提示"
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source, out = root / "input.json", root / "result.docx"
            source.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
            run = subprocess.run([sys.executable, str(SCRIPT), str(source), str(out)],
                                 capture_output=True, text=True, encoding="utf-8", env=SUBPROCESS_ENV)
            self.assertNotEqual(run.returncode, 0)
            self.assertFalse(out.exists())

    def test_render_api_cannot_skip_validation(self):
        data = fixture()
        data["paragraphs"] = [p for p in data["paragraphs"] if not p["text"].startswith("3.1 ")]
        with self.assertRaisesRegex(ValueError, "3\\.[12]"):
            renderer.render(data)

    def test_verify_accepts_export_and_rejects_edited_or_freeform_docx(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            good = root / "good.docx"
            good.write_bytes(renderer.render(fixture()))
            run = subprocess.run([sys.executable, str(SCRIPT), "--verify", str(good)],
                                 capture_output=True, text=True, encoding="utf-8", env=SUBPROCESS_ENV)
            self.assertEqual(run.returncode, 0, run.stderr)

            freeform = root / "freeform.docx"
            freeform.write_bytes(renderer._render([
                {"kind": "title", "text": "多肽企业公开资料知识库清单"},
                {"kind": "blue", "text": renderer.BLUE_INTRO},
                {"kind": "heading", "text": "1. 公司与品牌 (Company and Brand)"},
                {"kind": "label", "text": "双站归属"},
                {"kind": "text", "text": "请确认每个域名的运营主体。"},
            ]))
            run = subprocess.run([sys.executable, str(SCRIPT), "--verify", str(freeform)],
                                 capture_output=True, text=True, encoding="utf-8", env=SUBPROCESS_ENV)
            self.assertNotEqual(run.returncode, 0)
            self.assertIn("检查未通过", run.stderr)

    def test_style_warnings_research_leak(self):
        for text, expected in (("截图已确认的产品，请核对其中文展示名。", True),
                               ("公开索引列有客户数，请确认应下架的数字。", True),
                               ("请提供产品用途、适用对象及储存条件。", False)):
            with self.subTest(text=text):
                joined = "\n".join(renderer.style_warnings([{"kind": "text", "text": text}]))
                self.assertEqual("研究记录" in joined, expected)

    def test_style_warnings_fixture_has_no_style_warnings(self):
        paragraphs = renderer.validate(fixture())
        joined = "\n".join(renderer.style_warnings(paragraphs))
        self.assertIn("篇幅明显少于", joined)
        self.assertNotIn("超过 6000", joined)
        self.assertNotIn("限制性表述", joined)
        self.assertNotIn("Title Case", joined)
        self.assertNotIn("模板残留", joined)
        self.assertNotIn("COA、批号", joined)
        self.assertNotIn("文件或证书查询", joined)
        self.assertNotIn("系统化措辞", joined)

    def domain_fixture(self, subs, profile, texts):
        """Build a valid manuscript for any industry: subcategory -> four product texts."""
        data = fixture(len(subs))
        data["first_category_subcategories"] = list(subs)
        data["knowledge_profile"] = profile
        paragraphs = data["paragraphs"]
        for n, sub in enumerate(subs, 1):
            i = next(i for i, p in enumerate(paragraphs) if p["text"].startswith(f"2.1.{n} "))
            paragraphs[i]["text"] = f"2.1.{n} {sub}"
            bodies = [j for j in range(i + 1, i + 9) if paragraphs[j]["kind"] == "text"]
            for j, body in zip(bodies, texts[sub]):
                paragraphs[j]["text"] = body
        return data

    DOMAINS = {
        "peptide": (
            ["冻干多肽 (Lyophilized Peptides)"],
            {"required_fields": [
                {"name": "产品身份", "keywords": ["序列", "CAS"]},
                {"name": "质量指标与检测方法", "keywords": ["纯度", "HPLC"]},
                {"name": "储存条件", "keywords": ["储存"]}],
             "subcategory_focus": {"冻干多肽 (Lyophilized Peptides)": ["冻干"]}},
            ["请提供序列、CAS 号、分子式和分子量。", "请说明纯度及 HPLC/MS 检测方法。",
             "请说明用途声明及适用范围。", "请提供冻干粉形态、溶解性、储存条件和包装规格。"]),
        "machinery": (
            ["双列角接触轴承 (Double Row Angular Contact Bearings)"],
            {"required_fields": [
                {"name": "材料与结构", "keywords": ["材质", "Material"]},
                {"name": "性能指标", "keywords": ["额定载荷", "转速"]},
                {"name": "使用条件", "keywords": ["润滑", "工作温度"]}],
             "subcategory_focus": {"双列角接触轴承 (Double Row Angular Contact Bearings)": ["双列", "接触角"]}},
            ["请提供材质、结构和接触角。", "请说明额定载荷、极限转速及寿命试验。",
             "请说明适用设备和工况。", "请提供尺寸公差、润滑方式及工作温度。"]),
        "lighting": (
            ["IP65 线形灯 (IP65 Linear Lights)"],
            {"required_fields": [
                {"name": "光学参数", "keywords": ["光通量", "色温"]},
                {"name": "认证与测试", "keywords": ["认证", "测试报告"]}],
             "subcategory_focus": {"IP65 线形灯 (IP65 Linear Lights)": ["IP65", "防护等级"]}},
            ["请介绍光源、驱动和散热结构。", "请说明光通量、光效、色温和显色指数。",
             "请说明安装方式和适用空间。", "请提供防护等级、适用认证及测试报告。"]),
    }

    def test_profile_coverage_is_generic_across_domains(self):
        for domain, (subs, profile, texts) in self.DOMAINS.items():
            with self.subTest(domain=domain):
                data = self.domain_fixture(subs, profile, {subs[0]: texts})
                paragraphs = renderer.validate(data)
                self.assertEqual(renderer.profile_warnings(data, paragraphs), [])

                missing = copy.deepcopy(data)
                field = profile["required_fields"][0]
                for p in (p for p in missing["paragraphs"] if p["kind"] == "text"):
                    for k in field["keywords"]:
                        p["text"] = p["text"].replace(k, "资料")
                    for k in profile["subcategory_focus"][subs[0]]:
                        p["text"] = p["text"].replace(k, "产品")
                joined = "\n".join(renderer.profile_warnings(missing, renderer.validate(missing)))
                self.assertIn(field["name"], joined)
                self.assertIn("分类名所指属性", joined)

    def test_profile_missing_or_malformed(self):
        data = fixture()
        joined = "\n".join(renderer.profile_warnings(data, renderer.validate(data)))
        self.assertIn("未提供 knowledge_profile", joined)
        for profile, message in (
            ({"required_fields": []}, "非空数组"),
            ({"required_fields": [{"name": "材质"}]}, "name 和 keywords"),
            ({"required_fields": [{"name": "材质", "keywords": ["材质"]}],
              "subcategory_focus": {"小类6 (Type 6)": ["结构"]}}, "不是已展开的小类"),
            ({"fields": []}, "required_fields"),
        ):
            bad = fixture()
            bad["knowledge_profile"] = profile
            with self.subTest(profile=profile), self.assertRaisesRegex(ValueError, message):
                renderer.validate(bad)

    def test_export_prints_profile_warnings(self):
        data = fixture()
        data["knowledge_profile"] = {"required_fields": [{"name": "使用条件", "keywords": ["工作温度"]}]}
        with tempfile.TemporaryDirectory() as tmp:
            source, out = Path(tmp) / "input.json", Path(tmp) / "result.docx"
            source.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
            run = subprocess.run([sys.executable, str(SCRIPT), str(source), str(out)],
                                 capture_output=True, text=True, encoding="utf-8", env=SUBPROCESS_ENV)
            self.assertEqual(run.returncode, 0, run.stderr)
            self.assertIn("未覆盖知识画像中的必收字段：使用条件", run.stdout)

    def test_structure_warnings_opening_product_note_and_trends(self):
        data = fixture()
        joined = "\n".join(renderer.structure_warnings(renderer.validate(data)))
        for expected in ("开头统一说明缺少", "商业目录说明", "5.1 趋势要点", "5.2 趋势要点"):
            self.assertIn(expected, joined)

        paragraphs = data["paragraphs"]
        paragraphs.insert(2, {"kind": "text", "text": (
            "数据请注明对应产品或规格、单位、检测方法和测试条件；涉及批次、序列号或版本的结果请注明对应编号。")})
        i = next(i for i, p in enumerate(paragraphs) if p["text"].startswith("2. "))
        paragraphs.insert(i + 1, {"kind": "text", "text": (
            "官网分类为商业目录，产品如属于多个类别，请说明对应关系、实际类别、供应形态和用途。")})
        for number in ("5.1 ", "5.2 "):
            i = next(i for i, p in enumerate(paragraphs) if p["text"].startswith(number))
            paragraphs.insert(i + 1, {"kind": "text", "text": (
                "请说明近年的主要变化、证据来源、时间和适用范围。")})
        self.assertEqual(renderer.structure_warnings(renderer.validate(data)), [])

        batch_only = copy.deepcopy(data)
        batch_only["paragraphs"][2]["text"] = "数据请注明对应产品、单位、检测方法、测试条件和批次。"
        joined = "\n".join(renderer.structure_warnings(renderer.validate(batch_only)))
        self.assertIn("可追溯编号", joined)

    def test_profile_condition_fields_are_kept(self):
        for domain, (subs, profile, texts) in self.DOMAINS.items():
            with self.subTest(domain=domain):
                profile = copy.deepcopy(profile)
                profile["required_fields"].append(
                    {"name": "产品开发能力", "keywords": ["定制开发"], "condition": "如适用"})
                data = self.domain_fixture(subs, profile, {subs[0]: texts})
                joined = "\n".join(renderer.profile_warnings(data, renderer.validate(data)))
                self.assertIn("产品开发能力（如适用）", joined)
                block = next(p for p in data["paragraphs"]
                             if p["kind"] == "text" and p["text"] == texts[0])
                block["text"] += "如适用，请说明定制开发能力。"
                self.assertEqual(renderer.profile_warnings(data, renderer.validate(data)), [])
        bad = fixture()
        bad["knowledge_profile"] = {"required_fields": [
            {"name": "材质", "keywords": ["材质"], "condition": ""}]}
        with self.assertRaisesRegex(ValueError, "condition"):
            renderer.validate(bad)

    def test_bilingual_title_format(self):
        for text in ("2.1.1 Sorter (分拣机)", "2.1.1 Circular Sorter", "2.1.1 分拣机",
                     "2.1.1 分拣机 (高效分拣)"):
            data = fixture()
            data["first_category_subcategories"][0] = text[6:]
            next(p for p in data["paragraphs"] if p["text"].startswith("2.1.1 "))["text"] = text
            with self.subTest(text=text), self.assertRaisesRegex(ValueError, "中文 \\(English\\)"):
                renderer.validate(data)
        for name in ("XJ-200", "IP65 线形灯 (IP65 Linear Lights)"):
            data = fixture()
            data["first_category_subcategories"][0] = name
            next(p for p in data["paragraphs"] if p["text"].startswith("2.1.1 "))["text"] = f"2.1.1 {name}"
            with self.subTest(name=name):
                renderer.validate(data)
        data = fixture()
        data["paragraphs"][next(i for i, p in enumerate(data["paragraphs"])
                                if p["kind"] == "label")]["text"] = "Product Overview (产品概述)："
        with self.assertRaisesRegex(ValueError, "中文 \\(English\\)"):
            renderer.validate(data)

    def test_profile_field_repeated_across_labels(self):
        for domain, (subs, profile, texts) in self.DOMAINS.items():
            with self.subTest(domain=domain):
                keyword = profile["required_fields"][0]["keywords"][0]
                repeated = list(texts)
                repeated[3] += f"请再次列出{keyword}。"
                data = self.domain_fixture(subs, profile, {subs[0]: repeated})
                joined = "\n".join(renderer.profile_warnings(data, renderer.validate(data)))
                self.assertIn("出现在多个产品要点", joined)
                self.assertIn(profile["required_fields"][0]["name"], joined)

    def test_style_warnings_system_wording(self):
        for count, expected in ((3, False), (4, True)):
            with self.subTest(count=count):
                paragraphs = [{"kind": "text", "text": "请提供该条目的资料。"}] * count
                joined = "\n".join(renderer.style_warnings(paragraphs))
                self.assertEqual("系统化措辞" in joined, expected)

    def test_style_warnings_template_residue(self):
        intro = [{"kind": "text", "text": "不提交密码、访问凭证等秘密信息。"},
                 {"kind": "heading", "text": "7. 其他相关文件 (Other Documents)"}]
        self.assertNotIn("模板残留", "\n".join(renderer.style_warnings(intro)))
        for text, expected in (("请提供技术参数与接口资料，不提交源代码或访问凭证。", True),
                               ("请提供数据接口说明及通信协议。", True),
                               ("请提供原料药（API）的纯度、HPLC 检测方法及储存条件。", False)):
            with self.subTest(text=text):
                paragraphs = intro + [{"kind": "text", "text": text}]
                joined = "\n".join(renderer.style_warnings(paragraphs))
                self.assertEqual("模板残留" in joined, expected)

    def test_style_warnings_quality_trace_repetition(self):
        for count, expected in ((5, False), (6, True)):
            with self.subTest(count=count):
                paragraphs = [{"kind": "text", "text": f"第{i}项请提供COA及批号示例。"}
                              for i in range(count)]
                joined = "\n".join(renderer.style_warnings(paragraphs))
                self.assertEqual("COA、批号" in joined, expected)

    def test_style_warnings_faq_file_queries(self):
        base = ["产品纯度如何检测？", "冻干粉如何储存？", "COA 中的纯度代表什么？",
                "如何获取SDS？", "最小起订量是多少？", "是否支持定制序列？", "售后如何处理？"]
        for extra, expected in ((None, False), ("批号查询方式是什么？", True)):
            questions = list(base)
            if extra:
                questions[0] = extra
            with self.subTest(extra=extra):
                joined = "\n".join(renderer.style_warnings(
                    [{"kind": "list", "text": q} for q in questions]))
                self.assertEqual("文件或证书查询" in joined, expected)

    def test_style_warnings_title_case(self):
        bad = [
            {"kind": "heading", "text": "2.1 产品大类1：分拣线 (Sorting line)"},
            {"kind": "label", "text": "产品概述 (product overview)："},
        ]
        warnings = "\n".join(renderer.style_warnings(bad))
        self.assertIn("Title Case", warnings)
        self.assertIn("Sorting line", warnings)
        self.assertIn("product overview", warnings)

        for english in (
            "Packaging, Logistics and After-Sales Documents",
            "R&D, Manufacturing and Integration Documents",
            "High-Efficiency Circular Sorting Line for Large-Capacity Package",
        ):
            with self.subTest(english=english):
                paragraphs = [{"kind": "heading", "text": f"4.1 案例 ({english})"}]
                self.assertNotIn("Title Case", "\n".join(renderer.style_warnings(paragraphs)))

        for english in ("High-efficiency Circular Sorting Line",
                        "the Best Practices"):
            with self.subTest(english=english):
                paragraphs = [{"kind": "heading", "text": f"4.1 案例 ({english})"}]
                self.assertIn("Title Case", "\n".join(renderer.style_warnings(paragraphs)))

    def test_style_warnings_restriction_density(self):
        for count, expected in ((6, False), (7, True)):
            with self.subTest(count=count):
                paragraphs = [{"kind": "text", "text": f"第{i}段包含脱敏处理说明。"}
                              for i in range(count)]
                joined = "\n".join(renderer.style_warnings(paragraphs))
                self.assertEqual("限制性表述" in joined, expected)

    def test_style_warnings_length_boundaries(self):
        for size, expected in ((6000, False), (6001, True)):
            with self.subTest(size=size):
                paragraphs = [{"kind": "text", "text": "汉" * size}]
                joined = "\n".join(renderer.style_warnings(paragraphs))
                self.assertEqual("超过 6000" in joined, expected)
                self.assertNotIn("篇幅明显少于", joined)

    def test_over_length_export_succeeds_with_warning(self):
        data = fixture()
        next(p for p in data["paragraphs"] if p["kind"] == "text")["text"] = (
            "请提供详细资料。" + "补充说明。" * 1400)
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source, out = root / "input.json", root / "result.docx"
            source.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
            run = subprocess.run([sys.executable, str(SCRIPT), str(source), str(out)],
                                 capture_output=True, text=True, encoding="utf-8", env=SUBPROCESS_ENV)
            self.assertEqual(run.returncode, 0, run.stderr)
            self.assertIn("超过 6000", run.stdout)
            self.assertTrue(out.exists())

    def test_render_uses_word_heading_levels(self):
        paragraphs = renderer.validate(fixture())
        with zipfile.ZipFile(io.BytesIO(renderer.render(fixture()))) as z:
            xml = ET.fromstring(z.read("word/document.xml"))
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        w = "{%s}" % ns["w"]
        body_ps = xml.findall(".//w:body/w:p", ns)
        self.assertEqual(len(body_ps), len(paragraphs))
        pstyles = {}
        for p_el, p in zip(body_ps, paragraphs):
            pstyle = p_el.find("w:pPr/w:pStyle", ns)
            actual = pstyle.get(w + "val") if pstyle is not None else None
            if p["kind"] == "title":
                expected = "Heading1"
            elif p["kind"] == "heading":
                depth = len(renderer.HEADING.fullmatch(p["text"]).group(1).split("."))
                expected = f"Heading{depth + 1}"
            elif p["kind"] in {"label", "text"}:
                expected = "NormalWeb"
            else:
                expected = None
            self.assertEqual(actual, expected)
            pstyles.setdefault(p["text"], actual)
            rpr = p_el.find("w:r/w:rPr", ns)
            if p["kind"] == "label":
                self.assertEqual(rpr.find("w:rStyle", ns).get(w + "val"), "Strong")
            elif p["kind"] == "blue":
                self.assertEqual(rpr.find("w:color", ns).get(w + "val"), "0000FF")
                self.assertIsNotNone(rpr.find("w:b", ns))
                self.assertEqual(rpr.find("w:rFonts", ns).get(w + "eastAsia"), "宋体")
            elif p["kind"] == "text":
                self.assertIsNone(rpr)
        for text, expected in {
            "物流设备行业知识库清单": "Heading1",
            "1. 公司介绍 (Company Profile)": "Heading2",
            "1.1 公司简介 (Company Overview)": "Heading3",
            "2.1 产品大类1：分拣机 (Sorters)": "Heading3",
            "2.1.1 小类1 (Type 1)": "Heading4",
        }.items():
            self.assertEqual(pstyles[text], expected)
        pgmar = xml.find(".//w:sectPr/w:pgMar", ns)
        self.assertEqual(pgmar.get(w + "right"), "1800")
        self.assertEqual(pgmar.get(w + "left"), "1800")

    def test_styles_xml_defines_word_heading_styles(self):
        paragraphs = renderer.validate(fixture())
        with zipfile.ZipFile(io.BytesIO(renderer.render(fixture()))) as z:
            styles_xml = ET.fromstring(z.read("word/styles.xml"))
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        w = "{%s}" % ns["w"]
        self.assertEqual(len(styles_xml.findall("w:style", ns)), 7)
        fonts = styles_xml.find("w:docDefaults/w:rPrDefault/w:rPr/w:rFonts", ns)
        for attr, expected in (("ascii", "Times New Roman"), ("hAnsi", "Times New Roman"),
                               ("eastAsia", "宋体"), ("cs", "Times New Roman")):
            self.assertEqual(fonts.get(w + attr), expected)
        styles = {s.get(w + "styleId"): s for s in styles_xml.findall("w:style", ns)}
        normal = styles["Normal"]
        self.assertEqual(normal.get(w + "default"), "1")
        self.assertEqual(normal.find("w:name", ns).get(w + "val"), "Normal")
        self.assertEqual(normal.find("w:pPr/w:jc", ns).get(w + "val"), "both")
        self.assertEqual(normal.find("w:rPr/w:sz", ns).get(w + "val"), "21")
        self.assertEqual(normal.find("w:rPr/w:szCs", ns).get(w + "val"), "21")
        for level, size in ((1, "48"), (2, "36"), (3, "27"), (4, "24")):
            style = styles[f"Heading{level}"]
            self.assertEqual(style.get(w + "type"), "paragraph")
            self.assertEqual(style.find("w:name", ns).get(w + "val"), f"heading {level}")
            self.assertEqual(style.find("w:basedOn", ns).get(w + "val"), "Normal")
            self.assertEqual(style.find("w:next", ns).get(w + "val"), "Normal")
            self.assertIsNotNone(style.find("w:qFormat", ns))
            self.assertIsNotNone(style.find("w:pPr/w:keepNext", ns))
            self.assertEqual(style.find("w:pPr/w:outlineLvl", ns).get(w + "val"),
                             str(level - 1))
            rfonts = style.find("w:rPr/w:rFonts", ns)
            for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
                self.assertEqual(rfonts.get(w + attr), "宋体")
            self.assertIsNotNone(style.find("w:rPr/w:b", ns))
            self.assertIsNotNone(style.find("w:rPr/w:bCs", ns))
            self.assertEqual(style.find("w:rPr/w:sz", ns).get(w + "val"), size)
            self.assertEqual(style.find("w:rPr/w:szCs", ns).get(w + "val"), size)
        normalweb = styles["NormalWeb"]
        self.assertEqual(normalweb.find("w:name", ns).get(w + "val"), "Normal (Web)")
        self.assertEqual(normalweb.find("w:rPr/w:sz", ns).get(w + "val"), "24")
        strong = styles["Strong"]
        self.assertEqual(strong.get(w + "type"), "character")
        self.assertEqual(strong.find("w:name", ns).get(w + "val"), "Strong")
        self.assertIsNotNone(strong.find("w:rPr/w:b", ns))
        for removed in ("Title", "Label"):
            self.assertNotIn(removed, styles)

    def test_rejects_list_outside_chapter_6(self):
        data = fixture()
        data["paragraphs"].append({"kind": "list", "text": "游离列表项？"})
        with self.assertRaisesRegex(ValueError, "编号列表只能用于第 6 章"):
            renderer.validate(data)

    def test_rejects_wrong_list_count_and_noncontiguous(self):
        data = fixture()
        self.assertEqual(sum(p["kind"] == "list" for p in data["paragraphs"]), 7)

        data6 = fixture()
        data6["paragraphs"].remove(next(
            p for p in data6["paragraphs"]
            if p["kind"] == "list" and p["text"] == "示例问题7？"))
        with self.assertRaisesRegex(ValueError, "7 个连续"):
            renderer.validate(data6)

        data8 = fixture()
        first = next(i for i, p in enumerate(data8["paragraphs"]) if p["kind"] == "list")
        data8["paragraphs"].insert(first, {"kind": "list", "text": "额外示例问题？"})
        with self.assertRaisesRegex(ValueError, "7 个连续"):
            renderer.validate(data8)

        datanc = fixture()
        items = [i for i, p in enumerate(datanc["paragraphs"]) if p["kind"] == "list"]
        datanc["paragraphs"].insert(items[3], {"kind": "text", "text": "插入的说明。"})
        with self.assertRaisesRegex(ValueError, "7 个连续"):
            renderer.validate(datanc)

    def test_rejects_label_and_manual_number_in_chapter_6(self):
        data = fixture()
        first = next(i for i, p in enumerate(data["paragraphs"]) if p["kind"] == "list")
        data["paragraphs"].insert(first, {"kind": "label", "text": "产品概述 (Product Overview)："})
        with self.assertRaisesRegex(ValueError, "不使用资料要点标题"):
            renderer.validate(data)

        data = fixture()
        next(p for p in data["paragraphs"] if p["kind"] == "list")["text"] = "1. 手写编号问题？"
        with self.assertRaisesRegex(ValueError, "不要手写编号"):
            renderer.validate(data)

    def test_render_list_items_use_word_numbering(self):
        paragraphs = renderer.validate(fixture())
        with zipfile.ZipFile(io.BytesIO(renderer.render(fixture()))) as z:
            xml = ET.fromstring(z.read("word/document.xml"))
            numbering = ET.fromstring(z.read("word/numbering.xml"))
            content_types = ET.fromstring(z.read("[Content_Types].xml"))
            doc_rels = ET.fromstring(z.read("word/_rels/document.xml.rels"))
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        w = "{%s}" % ns["w"]
        body_ps = xml.findall(".//w:body/w:p", ns)
        self.assertEqual(len(body_ps), len(paragraphs))
        seen = 0
        for p_el, p in zip(body_ps, paragraphs):
            if p["kind"] != "list":
                continue
            seen += 1
            self.assertIsNone(p_el.find("w:pPr/w:pStyle", ns))
            numpr = p_el.find("w:pPr/w:numPr", ns)
            self.assertIsNotNone(numpr)
            self.assertEqual(numpr.find("w:ilvl", ns).get(w + "val"), "0")
            self.assertEqual(numpr.find("w:numId", ns).get(w + "val"), "1")
        self.assertEqual(seen, 7)

        abstract = numbering.find("w:abstractNum", ns)
        self.assertEqual(abstract.get(w + "abstractNumId"), "0")
        self.assertEqual(abstract.find("w:multiLevelType", ns).get(w + "val"), "singleLevel")
        lvl = abstract.find("w:lvl", ns)
        self.assertEqual(lvl.find("w:start", ns).get(w + "val"), "1")
        self.assertEqual(lvl.find("w:numFmt", ns).get(w + "val"), "decimal")
        self.assertEqual(lvl.find("w:lvlText", ns).get(w + "val"), "%1.")
        num = numbering.find("w:num", ns)
        self.assertEqual(num.get(w + "numId"), "1")
        self.assertEqual(num.find("w:abstractNumId", ns).get(w + "val"), "0")

        ct_ns = "http://schemas.openxmlformats.org/package/2006/content-types"
        overrides = {o.get("PartName"): o.get("ContentType")
                     for o in content_types.findall(f"{{{ct_ns}}}Override")}
        self.assertEqual(overrides.get("/word/numbering.xml"),
                         "application/vnd.openxmlformats-officedocument."
                         "wordprocessingml.numbering+xml")
        rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
        rels = {r.get("Id"): r for r in doc_rels.findall(f"{{{rel_ns}}}Relationship")}
        self.assertTrue(rels["rId2"].get("Type").endswith("/relationships/numbering"))
        self.assertEqual(rels["rId2"].get("Target"), "numbering.xml")


if __name__ == "__main__":
    unittest.main()
