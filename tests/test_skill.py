#!/usr/bin/env python3
"""
诉序 ClaimFlow 自动化测试套件（结构、算账、五项避坑拦截、DOCX 生成与 XML 验收、隐私扫描）。
"""

from __future__ import annotations

import copy
import json
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SKILL_DIR = ROOT / "skills" / "claimflow-filing"
SCRIPTS_DIR = SKILL_DIR / "scripts"
SAMPLE_JSON = SCRIPTS_DIR / "sample_filing_content.json"

sys.path.insert(0, str(SCRIPTS_DIR))
import calc_claims  # noqa: E402
import sanitize_docx_fonts  # noqa: E402
import validate_filing_docx  # noqa: E402


class TestClaimFlowSkill(unittest.TestCase):
    def test_required_files_exist(self) -> None:
        required = [
            ROOT / "AGENT.md",
            ROOT / "README.md",
            ROOT / "package.json",
            SKILL_DIR / "SKILL.md",
            SKILL_DIR / "templates" / "case_intake_schema.json",
            SCRIPTS_DIR / "legal_style.json",
            SCRIPTS_DIR / "calc_claims.py",
            SCRIPTS_DIR / "create_filing_docx.js",
            SCRIPTS_DIR / "sanitize_docx_fonts.py",
            SCRIPTS_DIR / "validate_filing_docx.py",
            SCRIPTS_DIR / "sample_filing_content.json",
            ROOT / "evals" / "cases.json",
            ROOT / "examples" / "虚构示例_买卖合同起诉全套.md",
        ]
        core_refs = [
            "filing-checklist.md",
            "dual-complaint-format.md",
            "claim-and-evidence.md",
            "statement-and-trial.md",
            "drafting-quality.md",
            "law-verification.md",
            "appeal-cross-examination.md",
        ]
        statute_refs = [
            "00-civil-procedure.md",
            "01-contract-statutes.md",
            "02-tort-property-other.md",
            "03-family-labor-corporate-ip.md",
        ]
        domain_refs = [
            "01-contract.md",
            "02-tort.md",
            "03-property-realestate.md",
            "04-family-inheritance.md",
            "05-labor-personnel.md",
            "06-corporate-commercial.md",
            "07-ip-unfair-competition.md",
            "08-other-civil.md",
        ]
        for f in required:
            self.assertTrue(f.is_file(), f"缺少必需文件: {f}")
        for name in core_refs:
            self.assertTrue((SKILL_DIR / "references" / "core" / name).is_file(), f"缺少核心规范: {name}")
        for name in statute_refs:
            self.assertTrue((SKILL_DIR / "references" / "statutes" / name).is_file(), f"缺少本地法条锚点: {name}")
        for name in domain_refs:
            self.assertTrue((SKILL_DIR / "references" / "domains" / name).is_file(), f"缺少案由规则: {name}")

    def test_skill_frontmatter_and_routing(self) -> None:
        text = (SKILL_DIR / "SKILL.md").read_text(encoding="utf-8")
        self.assertTrue(text.startswith("---\n"), "SKILL.md 必须以 YAML frontmatter 开头")
        self.assertIn("name: claimflow-filing", text)
        self.assertIn("description:", text)
        for idx in range(1, 9):
            self.assertIn(f"references/domains/0{idx}-", text)

    def test_schema_and_evals_cover_all_eight_domains(self) -> None:
        schema = json.loads((SKILL_DIR / "templates" / "case_intake_schema.json").read_text(encoding="utf-8"))
        domains_in_schema = schema["properties"]["meta"]["properties"]["case_domain"]["enum"]
        self.assertEqual(len(domains_in_schema), 8)

        evals = json.loads((ROOT / "evals" / "cases.json").read_text(encoding="utf-8"))
        eval_domains = {c["domain"] for c in evals["cases"]}
        for d in domains_in_schema:
            self.assertIn(d, eval_domains, f"evals/cases.json 缺少大类 {d} 的用例")

    def test_calc_claims_passes_sample(self) -> None:
        data = json.loads(SAMPLE_JSON.read_text(encoding="utf-8"))
        report = calc_claims.validate_case(data)
        self.assertTrue(report["ok"], f"示例校验未通过: {report}")
        self.assertEqual(report["computed_total"], "79560.10")
        self.assertEqual(report["errors"], [])

    def test_pitfall_guard_catches_all_five_defects(self) -> None:
        base = json.loads(SAMPLE_JSON.read_text(encoding="utf-8"))

        # 1. 金额与总额不一致（类似月费取整凑数）
        d1 = copy.deepcopy(base)
        d1["claims"]["items"][0]["declared_amount"] = "76301.00"
        r1 = calc_claims.validate_case(d1)
        self.assertFalse(r1["ok"])
        self.assertTrue(any("金额不一致" in e for e in r1["errors"]))

        # 2. 互斥勾选冲突
        d2 = copy.deepcopy(base)
        d2["parties"]["agents"][0]["authority_type"] = "both"
        r2 = calc_claims.validate_case(d2)
        self.assertFalse(r2["ok"])
        self.assertTrue(any("互斥勾选冲突" in e for e in r2["errors"]))

        # 3. 时间线倒挂
        d3 = copy.deepcopy(base)
        d3["timeline"][2]["date"] = "2024-01-01"
        r3 = calc_claims.validate_case(d3)
        self.assertFalse(r3["ok"])
        self.assertTrue(any("时间线倒挂" in e for e in r3["errors"]))

        # 4. 主体称谓写反（催促原告）
        d4 = copy.deepcopy(base)
        d4["facts_and_reasons"]["narrative_sections"][1]["paragraphs"].append(
            "拖欠货款后，原告多次电话催促原告及时付款。"
        )
        r4 = calc_claims.validate_case(d4)
        self.assertFalse(r4["ok"])
        self.assertTrue(any("主体称谓写反" in e for e in r4["errors"]))

        # 5. 证据缺来源及形式列
        d5 = copy.deepcopy(base)
        d5["evidence_groups"][0]["items"][0]["source_form"] = ""
        r5 = calc_claims.validate_case(d5)
        self.assertFalse(r5["ok"])
        self.assertTrue(any("证据目录缺项" in e for e in r5["errors"]))

        # 6. 劳动争议未仲裁硬拦截
        d6 = copy.deepcopy(base)
        d6["meta"]["case_domain"] = "05-labor-personnel"
        d6["precheck"]["arbitration_precheck"] = "pending_arbitration"
        r6 = calc_claims.validate_case(d6)
        self.assertFalse(r6["ok"])
        self.assertTrue(any("程序门禁拦截" in e for e in r6["errors"]))

        # 7. 废止旧法拦截（允许《劳动合同法》，拦截《合同法》《侵权责任法》等旧法）
        d7 = copy.deepcopy(base)
        d7["claims"]["basis_law"] = "《中华人民共和国合同法》第一百零七条"
        r7 = calc_claims.validate_case(d7)
        self.assertFalse(r7["ok"])
        self.assertTrue(any("废止法条拦截" in e for e in r7["errors"]))

        d7_ok = copy.deepcopy(base)
        d7_ok["claims"]["basis_law"] = "《中华人民共和国劳动合同法》第三十条"
        r7_ok = calc_claims.validate_case(d7_ok)
        self.assertTrue(r7_ok["ok"])

        # 8. 法条要件横向比对 blocked 阻断拦截
        d8 = copy.deepcopy(base)
        d8["legal_comparison"]["statute_matrix"][0]["comparison_result"] = "blocked"
        r8 = calc_claims.validate_case(d8)
        self.assertFalse(r8["ok"])
        self.assertTrue(any("法条比对阻断" in e for e in r8["errors"]))

    def test_docx_generation_and_xml_validation_across_modes(self) -> None:
        base = json.loads(SAMPLE_JSON.read_text(encoding="utf-8"))
        style_cfg = json.loads((SCRIPTS_DIR / "legal_style.json").read_text(encoding="utf-8"))

        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)

            # A. 默认一审双版本 + 5列证据 + 补充事实说明
            case_a = copy.deepcopy(base)
            case_a["facts_and_reasons"]["need_separate_facts_supplement"] = True
            case_a_path = tmp_dir / "case_a.json"
            case_a_path.write_text(json.dumps(case_a, ensure_ascii=False), encoding="utf-8")
            out_a = tmp_dir / "out_a"

            res_a = subprocess.run(
                ["node", str(SCRIPTS_DIR / "create_filing_docx.js"), "--input", str(case_a_path), "--outdir", str(out_a)],
                capture_output=True,
                text=True,
                check=True,
            )
            payload_a = json.loads(res_a.stdout)
            self.assertTrue(payload_a["ok"])
            self.assertTrue((out_a / "民事起诉状_传统叙述式.docx").is_file())
            self.assertTrue((out_a / "民事起诉状_要素式表格版.docx").is_file())
            self.assertTrue((out_a / "原告证据目录.docx").is_file())
            self.assertTrue((out_a / "庭审陈述词与抗辩预判.docx").is_file())
            self.assertTrue((out_a / "事实与理由补充说明.docx").is_file())
            self.assertTrue((out_a / "法律适用与事实要件横向比对报告.docx").is_file())

            for f in sorted(out_a.glob("*.docx")):
                rep = validate_filing_docx.inspect_docx(f, style_cfg)
                self.assertTrue(rep["ok"], f"{f.name} XML 校验失败: {rep}")

            # B. 精简4列 + 空白页码 + 劳动仲裁模式
            case_b = copy.deepcopy(base)
            case_b["meta"]["document_mode"] = "labor_arbitration"
            case_b["meta"]["case_domain"] = "05-labor-personnel"
            case_b["precheck"]["arbitration_precheck"] = "pending_arbitration"
            case_b_path = tmp_dir / "case_b.json"
            case_b_path.write_text(json.dumps(case_b, ensure_ascii=False), encoding="utf-8")
            out_b = tmp_dir / "out_b"

            subprocess.run(
                [
                    "node",
                    str(SCRIPTS_DIR / "create_filing_docx.js"),
                    "--input",
                    str(case_b_path),
                    "--outdir",
                    str(out_b),
                    "--compact-evidence",
                    "--blank-pages",
                ],
                capture_output=True,
                text=True,
                check=True,
            )
            self.assertTrue((out_b / "劳动人事争议仲裁申请书.docx").is_file())
            self.assertTrue((out_b / "申请人证据目录.docx").is_file())
            for f in sorted(out_b.glob("*.docx")):
                rep = validate_filing_docx.inspect_docx(f, style_cfg)
                self.assertTrue(rep["ok"], f"{f.name} XML 校验失败: {rep}")

            # C. 二审民事上诉状模式
            case_c = copy.deepcopy(base)
            case_c["meta"]["document_mode"] = "second_instance_appeal"
            case_c_path = tmp_dir / "case_c.json"
            case_c_path.write_text(json.dumps(case_c, ensure_ascii=False), encoding="utf-8")
            out_c = tmp_dir / "out_c"

            subprocess.run(
                ["node", str(SCRIPTS_DIR / "create_filing_docx.js"), "--input", str(case_c_path), "--outdir", str(out_c)],
                capture_output=True,
                text=True,
                check=True,
            )
            self.assertTrue((out_c / "民事上诉状.docx").is_file())
            for f in sorted(out_c.glob("*.docx")):
                rep = validate_filing_docx.inspect_docx(f, style_cfg)
                self.assertTrue(rep["ok"], f"{f.name} XML 校验失败: {rep}")

    def test_second_instance_defense_and_cross_exam_audit(self) -> None:
        base = json.loads(SAMPLE_JSON.read_text(encoding="utf-8"))
        style_cfg = json.loads((SCRIPTS_DIR / "legal_style.json").read_text(encoding="utf-8"))

        case_d = copy.deepcopy(base)
        case_d["meta"]["document_mode"] = "second_instance_defense"
        case_d["meta"]["cause_of_action"] = "物业服务合同纠纷"
        case_d["precheck"]["court_name"] = "江川市中级人民法院"
        case_d["appeal_info"] = {
            "first_instance_court": "江川市青山区人民法院",
            "first_instance_case_no": "（2026）江0105民初9999号",
            "judgment_delivery_date": "2026-03-01",
            "appeal_deadline_date": "2026-03-16",
            "challenged_items": ["一审判项第一项", "一审判项第二项"],
        }
        case_d["claims"] = {
            "items": [
                {
                    "id": "D1",
                    "label": "维持原判驳回上诉",
                    "calc_type": "non_monetary",
                    "declared_amount": "0.00",
                    "request_text": "依法驳回被答辩人的全部上诉请求，维持一审判决；",
                    "formula_note": "二审答辩请求",
                }
            ],
            "claimed_total": "0.00",
            "litigation_cost_bearer": "被答辩人（上诉人）",
            "other_requests": [],
            "basis_contract": "前期物业服务约定按 4 元/月/平方米计收。",
            "basis_law": "《中华人民共和国民法典》第一百四十条第二款、第二百七十八条、第五百四十三条。",
        }
        case_d["cross_examination"] = {
            "opposing_evidence_audits": [
                {
                    "evidence_id": "上诉证据2",
                    "evidence_name": "2020年9月费用通知单（虚构示例）",
                    "doc_date": "2020-09-24",
                    "submitted_in_first_instance": False,
                    "has_signature": False,
                    "missing_fields": ["业主栏", "签收人栏"],
                    "meter_group": "ac_meter",
                    "meter_prev": "50000.00",
                    "meter_curr": "57725.12",
                    "usage_qty": "0.32",
                    "unit_price": "5.6",
                    "stated_amount": "2.00",
                    "trinity_stance": "逾期举证；对真实性、完整性及证明目的不认可",
                    "rebuttal_points": "业主栏与签收人栏均为空白，聊天记录未明示新单价。",
                },
                {
                    "evidence_id": "上诉证据4",
                    "evidence_name": "2022年12月费用通知单（虚构示例）",
                    "doc_date": "2022-12-07",
                    "submitted_in_first_instance": False,
                    "has_signature": False,
                    "missing_fields": ["签收人栏"],
                    "meter_group": "ac_meter",
                    "meter_prev": "57626.49",
                    "meter_curr": "59699.35",
                    "usage_qty": "2072.8571",
                    "unit_price": "5.6",
                    "stated_amount": "6609.00",
                    "trinity_stance": "逾期举证；强烈质疑真实性与形成时间",
                    "rebuttal_points": "上次读数倒退且用量乘单价不等于载明金额。",
                },
            ],
            "opposing_precedents": [
                {
                    "case_no": "（2025）江01民终8888号",
                    "court_name": "江川市中级人民法院",
                    "key_distinction": "另案业主亲笔签署进场确认表，本案无任何签字确认文件。",
                    "reverse_leverage_point": "另案明确认定业主非恶意拖欠并驳回全部LPR资金利息损失，依同案同判应驳回本案违约金诉求。",
                }
            ],
        }

        report = calc_claims.validate_case(case_d)
        self.assertTrue(report["ok"], f"二审答辩算账校验异常: {report}")
        cats = {f["category"] for f in report["cross_exam_findings"]}
        self.assertIn("逾期举证线索", cats)
        self.assertIn("形式/签收瑕疵", cats)
        self.assertIn("表读数倒退异常", cats)
        self.assertIn("单据算术错乱", cats)
        self.assertIn("另案判决反向反噬", cats)

        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            case_d_path = tmp_dir / "case_d.json"
            case_d_path.write_text(json.dumps(case_d, ensure_ascii=False), encoding="utf-8")
            out_d = tmp_dir / "out_d"

            subprocess.run(
                ["node", str(SCRIPTS_DIR / "create_filing_docx.js"), "--input", str(case_d_path), "--outdir", str(out_d)],
                capture_output=True,
                text=True,
                check=True,
            )
            self.assertTrue((out_d / "民事答辩状.docx").is_file())
            self.assertTrue((out_d / "被上诉人证据目录.docx").is_file())
            self.assertTrue((out_d / "二审质证意见与另案反向检索报告.docx").is_file())
            self.assertTrue((out_d / "庭审陈述词与抗辩预判.docx").is_file())
            for f in sorted(out_d.glob("*.docx")):
                rep = validate_filing_docx.inspect_docx(f, style_cfg)
                self.assertTrue(rep["ok"], f"{f.name} XML 校验失败: {rep}")

    def test_pure_songti_font_hygiene_and_sanitizer(self) -> None:
        style_cfg = json.loads((SCRIPTS_DIR / "legal_style.json").read_text(encoding="utf-8"))
        examples_dir = ROOT / "examples"
        example_files = sorted(examples_dir.glob("*.docx"))
        self.assertGreaterEqual(len(example_files), 5)
        for f in example_files:
            rep = validate_filing_docx.inspect_docx(f, style_cfg)
            self.assertTrue(rep["ok"], f"示例文档 {f.name} 未通过纯宋体校验: {rep}")

        with tempfile.TemporaryDirectory() as tmp:
            dirty = Path(tmp) / "dirty_pleading.docx"
            shutil.copy2(examples_dir / "民事起诉状_传统叙述式.docx", dirty)

            with zipfile.ZipFile(dirty, "r") as zf:
                orig_texts = sanitize_docx_fonts._extract_paragraphs_text(zf.read("word/document.xml"))
                parts = {item.filename: zf.read(item.filename) for item in zf.infolist()}

            parts["word/document.xml"] = (
                parts["word/document.xml"]
                .decode("utf-8")
                .replace('w:ascii="宋体"', 'w:ascii="Times New Roman Bold"', 1)
                .encode("utf-8")
            )
            parts["word/theme/theme1.xml"] = (
                parts["word/theme/theme1.xml"]
                .decode("utf-8")
                .replace('typeface="宋体"', 'typeface="Calibri"', 1)
                .encode("utf-8")
            )
            parts["word/fontTable.xml"] = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                '<w:font w:name="Kingsoft Sign"/></w:fonts>'
            ).encode("utf-8")

            with zipfile.ZipFile(dirty, "w", zipfile.ZIP_DEFLATED) as zout:
                for name, content in parts.items():
                    zout.writestr(name, content)

            bad_rep = validate_filing_docx.inspect_docx(dirty, style_cfg)
            self.assertFalse(bad_rep["ok"], "受污染文档应被校验脚本拦截")

            san_rep = sanitize_docx_fonts.sanitize_docx(dirty, style_cfg=style_cfg)
            self.assertTrue(san_rep["ok"])

            fixed_rep = validate_filing_docx.inspect_docx(dirty, style_cfg)
            self.assertTrue(fixed_rep["ok"], f"净化后仍未通过校验: {fixed_rep}")

            with zipfile.ZipFile(dirty, "r") as zf:
                new_texts = sanitize_docx_fonts._extract_paragraphs_text(zf.read("word/document.xml"))
            self.assertEqual(new_texts, orig_texts)

    def test_privacy_hygiene_no_real_case_leakage(self) -> None:
        forbidden_tokens = [
            "林资生",
            "水清木华",
            "运达国际广场",
            "湘0105民初8006号",
            "易凌",
            "91430105755849803C",
            "沙河城",
            "余玮",
            "段婉莹",
            "林晖",
            "9464号",
            "软神",
            "雅斯科技",
            "马红卫",
            "吴志辉",
        ]
        scan_files = [
            p
            for p in ROOT.rglob("*")
            if p.is_file()
            and "node_modules" not in p.parts
            and ".git" not in p.parts
            and p.suffix in {".md", ".json", ".py", ".js"}
            and p.name != "test_skill.py"
        ]
        for path in scan_files:
            content = path.read_text(encoding="utf-8", errors="ignore")
            for tok in forbidden_tokens:
                self.assertNotIn(tok, content, f"检测到隐私敏感词 {tok!r} 泄漏在文件 {path}")


if __name__ == "__main__":
    unittest.main()
