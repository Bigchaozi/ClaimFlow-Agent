#!/usr/bin/env python3
"""
诉序 ClaimFlow DOCX OOXML 版式与纯宋体打印防乱码自动化校验脚本。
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
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS = {"w": W_NS, "a": A_NS}

FORBIDDEN_PLACEHOLDERS = ("TODO", "TBD", "{{", "}}")
FONT_SLOTS = ("ascii", "hAnsi", "eastAsia", "cs")


def w_attr(el: ET.Element, name: str) -> str | None:
    return el.attrib.get(f"{{{W_NS}}}{name}")


def _check_xml_hygiene(part_name: str, raw_xml: str, root: ET.Element, errors: List[str]) -> None:
    if re.search(r"</?ns\d+:", raw_xml) or re.search(r"\bxmlns:ns\d+=", raw_xml):
        errors.append(f"{part_name} 存在未注册命名空间前缀 nsN:")
    ignorable = root.attrib.get(f"{{{MC_NS}}}Ignorable", "")
    for prefix in ignorable.split():
        if f"xmlns:{prefix}=" not in raw_xml:
            errors.append(f"{part_name} 的 mc:Ignorable 前缀 {prefix} 缺少 xmlns:{prefix} 声明")


def _check_pure_rfonts(part_name: str, root: ET.Element, expected_font: str, errors: List[str]) -> None:
    for rf in root.findall(".//w:rFonts", NS):
        for k, v in rf.attrib.items():
            local = k.split("}")[-1]
            if "Theme" in local:
                errors.append(f"{part_name} 存在主题字体回退属性 {local}={v!r}")
            elif local != "hint" and v != expected_font:
                errors.append(f"{part_name} 存在非{expected_font}字体: {local}={v!r}")
        for slot in FONT_SLOTS:
            if w_attr(rf, slot) != expected_font:
                errors.append(f"{part_name} 的 w:rFonts 缺少或未统一 {slot}={expected_font!r}")
                break


def inspect_docx(docx_path: Path, style_cfg: Dict[str, Any]) -> Dict[str, Any]:
    errors: List[str] = []
    if not zipfile.is_zipfile(docx_path):
        return {"file": docx_path.name, "ok": False, "errors": ["不是有效的 ZIP/DOCX 文件"]}

    fonts_cfg = style_cfg.get("fonts", {})
    expected_font = fonts_cfg.get("eastAsia", "宋体")
    expected_alt = fonts_cfg.get("altName", "SimSun")

    with zipfile.ZipFile(docx_path, "r") as zf:
        names = set(zf.namelist())
        for req in ("word/document.xml", "word/styles.xml", "[Content_Types].xml"):
            if req not in names:
                errors.append(f"缺少 OOXML 必需部件: {req}")

        if "word/document.xml" not in names:
            return {"file": docx_path.name, "ok": False, "errors": errors}

        doc_raw = zf.read("word/document.xml").decode("utf-8", errors="replace")
        root = ET.fromstring(doc_raw)
        _check_xml_hygiene("word/document.xml", doc_raw, root, errors)

        # 1. 检查 A4 页面尺寸
        pg_sz = root.find(".//w:sectPr/w:pgSz", NS)
        if pg_sz is None:
            errors.append("缺少页面尺寸 w:pgSz")
        else:
            w_val = w_attr(pg_sz, "w")
            h_val = w_attr(pg_sz, "h")
            if w_val != str(style_cfg["page"]["width"]) or h_val != str(style_cfg["page"]["height"]):
                errors.append(f"页面尺寸非 A4 标准: w={w_val}, h={h_val}")

        # 2. 全篇纯宋体 + 跨平台防乱码校验（正文、页眉/页脚、styles、theme1、fontTable）
        rfonts_list = root.findall(".//w:rFonts", NS)
        if not rfonts_list:
            errors.append("word/document.xml 缺少 w:rFonts 字体声明")
        _check_pure_rfonts("word/document.xml", root, expected_font, errors)

        extra_text_parts = sorted(
            n for n in names if re.match(r"^word/(footer|header)\d+\.xml$", n) or n == "word/numbering.xml"
        )
        all_texts: List[str] = [t.text for t in root.findall(".//w:t", NS) if t.text]
        for part in extra_text_parts:
            part_raw = zf.read(part).decode("utf-8", errors="replace")
            part_root = ET.fromstring(part_raw)
            _check_xml_hygiene(part, part_raw, part_root, errors)
            _check_pure_rfonts(part, part_root, expected_font, errors)
            if part != "word/numbering.xml":
                all_texts.extend(t.text for t in part_root.findall(".//w:t", NS) if t.text)

        if "word/styles.xml" in names:
            st_raw = zf.read("word/styles.xml").decode("utf-8", errors="replace")
            st_root = ET.fromstring(st_raw)
            _check_xml_hygiene("word/styles.xml", st_raw, st_root, errors)
            _check_pure_rfonts("word/styles.xml", st_root, expected_font, errors)
            default_rf = st_root.find("./w:docDefaults/w:rPrDefault/w:rPr/w:rFonts", NS)
            if default_rf is None or any(w_attr(default_rf, s) != expected_font for s in FONT_SLOTS):
                errors.append(f"word/styles.xml 的 docDefaults 缺少纯{expected_font}字体配置")

        if "word/theme/theme1.xml" in names:
            th_raw = zf.read("word/theme/theme1.xml").decode("utf-8", errors="replace")
            th_root = ET.fromstring(th_raw)
            _check_xml_hygiene("word/theme/theme1.xml", th_raw, th_root, errors)
            for tag_name in ("latin", "ea", "cs"):
                for el in th_root.findall(f".//a:{tag_name}", NS):
                    if "typeface" in el.attrib and el.attrib["typeface"] != expected_font:
                        errors.append(
                            f"word/theme/theme1.xml 中 a:{tag_name} 非{expected_font}: {el.attrib['typeface']!r}"
                        )
            for el in th_root.findall(".//a:font", NS):
                if el.attrib.get("script") == "Hans" and el.attrib.get("typeface") != expected_font:
                    errors.append(
                        f"word/theme/theme1.xml 中 a:font[Hans] 非{expected_font}: {el.attrib.get('typeface')!r}"
                    )

        if "word/fontTable.xml" in names:
            ft_raw = zf.read("word/fontTable.xml").decode("utf-8", errors="replace")
            ft_root = ET.fromstring(ft_raw)
            _check_xml_hygiene("word/fontTable.xml", ft_raw, ft_root, errors)
            font_els = ft_root.findall(".//w:font", NS)
            font_names = [w_attr(el, "name") for el in font_els]
            if font_names != [expected_font]:
                errors.append(f"word/fontTable.xml 仅允许单一 {expected_font!r}，实际为: {font_names}")
            else:
                alt_el = font_els[0].find("./w:altName", NS)
                if alt_el is None or w_attr(alt_el, "val") != expected_alt:
                    errors.append(f"word/fontTable.xml 缺少跨平台映射 altName={expected_alt!r}")

        # 3. 提取纯文本检查非空、占位符泄漏及异常乱码字符
        full_text = "".join(all_texts)
        if len(full_text.strip()) < 20:
            errors.append("文档正文内容过短或为空")
        for tok in FORBIDDEN_PLACEHOLDERS:
            if tok in full_text:
                errors.append(f"检测到未替换占位符: {tok}")
        for ch in full_text:
            code = ord(ch)
            if code == 0xFFFD or (0xE000 <= code <= 0xF8FF):
                errors.append(f"检测到异常编码/私用区字符: U+{code:04X}")
                break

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
    parser = argparse.ArgumentParser(description="诉序 ClaimFlow DOCX OOXML 版式与纯宋体打印校验")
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
