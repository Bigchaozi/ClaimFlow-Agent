#!/usr/bin/env python3
"""
诉序 ClaimFlow DOCX OOXML 版式与完整性自动化校验脚本。
不依赖外部 Python 包，仅使用标准库 zipfile + xml.etree.ElementTree。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}

FORBIDDEN_PLACEHOLDERS = ("TODO", "TBD", "{{", "}}")


def w_attr(el: ET.Element, name: str) -> str | None:
    return el.attrib.get(f"{{{W_NS}}}{name}")


def inspect_docx(docx_path: Path, style_cfg: Dict[str, Any]) -> Dict[str, Any]:
    errors: List[str] = []
    if not zipfile.is_zipfile(docx_path):
        return {"file": docx_path.name, "ok": False, "errors": ["不是有效的 ZIP/DOCX 文件"]}

    with zipfile.ZipFile(docx_path, "r") as zf:
        names = set(zf.namelist())
        for req in ("word/document.xml", "word/styles.xml", "[Content_Types].xml"):
            if req not in names:
                errors.append(f"缺少 OOXML 必需部件: {req}")

        if "word/document.xml" not in names:
            return {"file": docx_path.name, "ok": False, "errors": errors}

        doc_xml = zf.read("word/document.xml")
        root = ET.fromstring(doc_xml)

        # 1. 检查 A4 页面尺寸
        pg_sz = root.find(".//w:sectPr/w:pgSz", NS)
        if pg_sz is None:
            errors.append("缺少页面尺寸 w:pgSz")
        else:
            w_val = w_attr(pg_sz, "w")
            h_val = w_attr(pg_sz, "h")
            if w_val != str(style_cfg["page"]["width"]) or h_val != str(style_cfg["page"]["height"]):
                errors.append(f"页面尺寸非 A4 标准: w={w_val}, h={h_val}")

        # 2. 检查字体（宋体 + Times New Roman）
        rfonts_list = root.findall(".//w:rFonts", NS)
        has_song = any(w_attr(rf, "eastAsia") == "宋体" for rf in rfonts_list)
        has_tnr = any(w_attr(rf, "ascii") == "Times New Roman" for rf in rfonts_list)
        if not has_song or not has_tnr:
            errors.append(f"缺少标准双字体配置 (宋体={has_song}, Times New Roman={has_tnr})")

        # 3. 提取纯文本检查非空及占位符泄漏
        text_nodes = [t.text for t in root.findall(".//w:t", NS) if t.text]
        full_text = "".join(text_nodes)
        if len(full_text.strip()) < 20:
            errors.append("文档正文内容过短或为空")
        for tok in FORBIDDEN_PLACEHOLDERS:
            if tok in full_text:
                errors.append(f"检测到未替换占位符: {tok}")

        # 4. 检查页脚页码域
        footer_files = [n for n in names if re.match(r"word/footer\d+\.xml", n)]
        if not footer_files:
            errors.append("缺少页脚 XML")
        else:
            footer_xml = zf.read(footer_files[0]).decode("utf-8", errors="ignore")
            if "PAGE" not in footer_xml:
                errors.append("页脚中未检测到 PAGE 页码域")

        # 5. 针对表格式文档 vs 传统叙述文档的分轨检查
        is_tabular = (
            "要素式表格版" in docx_path.name
            or "证据目录" in docx_path.name
            or "横向比对报告" in docx_path.name
            or "二审质证意见" in docx_path.name
        )
        if is_tabular:
            tables = root.findall(".//w:tbl", NS)
            if not tables:
                errors.append("表格式文档中未检测到 w:tbl 表格")
            shadings = root.findall(".//w:shd", NS)
            has_banner_fill = any(
                (w_attr(s, "fill") or "").upper() == style_cfg["tabular"]["banner"]["fill"].upper()
                for s in shadings
            )
            if not has_banner_fill:
                errors.append("表格式文档缺少浅灰底纹 (#D9D9D9) 分区标题行")
            if "要素式表格版" in docx_path.name:
                if "□" not in full_text and "☑" not in full_text:
                    errors.append("要素式表格缺少勾选框符号 □/☑")
                if "★特别提示★" not in full_text:
                    errors.append("要素式表格缺少 ★特别提示★")
            if "证据目录" in docx_path.name or "横向比对报告" in docx_path.name or "二审质证意见" in docx_path.name:
                tbl_headers = root.findall(".//w:trPr/w:tblHeader", NS)
                if not tbl_headers:
                    errors.append(f"{docx_path.name} 缺少跨页重复表头 w:tblHeader")
        else:
            sz_vals = [w_attr(sz, "val") for sz in root.findall(".//w:sz", NS)]
            if str(style_cfg["narrative"]["title"]["size"]) not in sz_vals:
                errors.append("传统叙述文书缺少 22pt (sz=44) 主标题")
            if str(style_cfg["narrative"]["body"]["size"]) not in sz_vals:
                errors.append("传统叙述文书缺少 14pt (sz=28) 正文字号")
            spacings = root.findall(".//w:pPr/w:spacing", NS)
            has_line_spacing = any(
                w_attr(sp, "line") == str(style_cfg["narrative"]["body"]["lineSpacing"])
                for sp in spacings
            )
            if not has_line_spacing:
                errors.append("传统叙述文书缺少 1.75 倍标准行距 (line=420)")

    return {
        "file": docx_path.name,
        "ok": len(errors) == 0,
        "errors": errors,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="诉序 ClaimFlow DOCX OOXML 版式校验")
    parser.add_argument("target", help="待校验的 .docx 文件或目录")
    args = parser.parse_args()

    style_path = Path(__file__).resolve().parent / "legal_style.json"
    style_cfg = json.loads(style_path.read_text(encoding="utf-8"))

    target = Path(args.target)
    if target.is_file():
        files = [target]
    else:
        files = sorted(target.glob("*.docx"))

    if not files:
        print(json.dumps({"ok": False, "error": f"未在 {target} 找到任何 .docx 文件"}, ensure_ascii=False))
        return 1

    results = [inspect_docx(f, style_cfg) for f in files]
    all_ok = all(r["ok"] for r in results)
    print(json.dumps({"ok": all_ok, "results": results}, ensure_ascii=False, indent=2))
    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
