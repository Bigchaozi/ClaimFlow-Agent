#!/usr/bin/env python3
"""
诉序 ClaimFlow DOCX 纯宋体与跨平台打印防乱码净化脚本。
纯 Python 标准库实现（零外部依赖）：
- 将正文、页眉/页脚、编号、styles.xml、theme1.xml 全量统一为标准宋体（含西文/数字/符号）；
- 净化 fontTable.xml 为单一标准宋体定义（附 altName="SimSun" 映射），清除 WPS/macOS 私有及非法字体；
- 保留全部文字、加粗层级、字号与命名空间完整性，并在落盘前执行 100% 逐字无损校验。
"""

from __future__ import annotations

import argparse
import io
import json
import os
import re
import shutil
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _wtag(name: str) -> str:
    return f"{{{W_NS}}}{name}"


def _atag(name: str) -> str:
    return f"{{{A_NS}}}{name}"


def _load_default_style() -> Dict[str, Any]:
    style_path = Path(__file__).resolve().parent / "legal_style.json"
    return json.loads(style_path.read_text(encoding="utf-8"))


def _build_clean_font_table_xml(font_name: str, alt_name: str) -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">\n'
        f'  <w:font w:name="{font_name}">\n'
        f'    <w:altName w:val="{alt_name}"/>\n'
        '    <w:panose1 w:val="02010600030101010101"/>\n'
        '    <w:charset w:val="86"/>\n'
        '    <w:family w:val="auto"/>\n'
        '    <w:pitch w:val="variable"/>\n'
        '    <w:sig w:usb0="00000003" w:usb1="288F0000" w:usb2="00000016" w:usb3="00000000" w:csb0="00040001" w:csb1="00000000"/>\n'
        '  </w:font>\n'
        '</w:fonts>\n'
    ).encode("utf-8")


def _extract_root_xmlns(raw_bytes: bytes) -> Dict[str, str]:
    ns_map: Dict[str, str] = {}
    for _, (prefix, uri) in ET.iterparse(io.BytesIO(raw_bytes), events=["start-ns"]):
        if prefix not in ns_map:
            ns_map[prefix] = uri
    return ns_map


def _serialize_preserving_ns(root: ET.Element, orig_ns: Dict[str, str]) -> bytes:
    for prefix, uri in orig_ns.items():
        ET.register_namespace(prefix, uri)
    xml_str = ET.tostring(root, encoding="unicode")
    m = re.match(r"^<([^\s/>]+)([^>]*)>", xml_str)
    if m:
        tag_name, attrs_part = m.group(1), m.group(2)
        missing_decls: List[str] = []
        for prefix, uri in orig_ns.items():
            decl_key = f'xmlns:{prefix}="' if prefix else 'xmlns="'
            if decl_key not in attrs_part:
                attr = f'xmlns:{prefix}="{uri}"' if prefix else f'xmlns="{uri}"'
                missing_decls.append(attr)
        if missing_decls:
            rest = xml_str[m.end():]
            if attrs_part.endswith("/"):
                attrs_part = attrs_part[:-1]
                xml_str = f"<{tag_name}{attrs_part} {' '.join(missing_decls)}/>{rest}"
            else:
                xml_str = f"<{tag_name}{attrs_part} {' '.join(missing_decls)}>{rest}"
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + xml_str).encode("utf-8")


def _set_pure_font_rfonts(rf: ET.Element, font_name: str, hint: str) -> None:
    rf.attrib.clear()
    rf.attrib[_wtag("ascii")] = font_name
    rf.attrib[_wtag("hAnsi")] = font_name
    rf.attrib[_wtag("eastAsia")] = font_name
    rf.attrib[_wtag("cs")] = font_name
    rf.attrib[_wtag("hint")] = hint


def _normalize_rpr(rpr: ET.Element, font_name: str, hint: str, ensure_rfonts: bool = True) -> None:
    rf = rpr.find(_wtag("rFonts"))
    if rf is None and ensure_rfonts:
        rf = ET.Element(_wtag("rFonts"))
        rstyle = rpr.find(_wtag("rStyle"))
        insert_idx = list(rpr).index(rstyle) + 1 if rstyle is not None else 0
        rpr.insert(insert_idx, rf)
    if rf is not None:
        _set_pure_font_rfonts(rf, font_name, hint)

    b_el = rpr.find(_wtag("b"))
    if b_el is not None:
        b_val = b_el.attrib.get(_wtag("val"), "1").lower()
        if b_val not in ("0", "false"):
            if rpr.find(_wtag("bCs")) is None:
                bcs = ET.Element(_wtag("bCs"))
                rpr.insert(list(rpr).index(b_el) + 1, bcs)
        else:
            bcs = rpr.find(_wtag("bCs"))
            if bcs is not None:
                bcs.attrib[_wtag("val")] = "0"

    for col in list(rpr.findall(_wtag("color"))):
        if col.attrib.get(_wtag("val"), "").lower() == "auto":
            rpr.remove(col)

    sz_el = rpr.find(_wtag("sz"))
    if sz_el is not None:
        sz_val = sz_el.attrib.get(_wtag("val"))
        if sz_val:
            szcs = rpr.find(_wtag("szCs"))
            if szcs is None:
                szcs = ET.Element(_wtag("szCs"))
                rpr.insert(list(rpr).index(sz_el) + 1, szcs)
            szcs.attrib[_wtag("val")] = sz_val


def _process_content_xml(raw_bytes: bytes, font_name: str, hint: str) -> bytes:
    orig_ns = _extract_root_xmlns(raw_bytes)
    root = ET.fromstring(raw_bytes)

    for r in root.iter(_wtag("r")):
        rpr = r.find(_wtag("rPr"))
        if rpr is None:
            rpr = ET.Element(_wtag("rPr"))
            r.insert(0, rpr)
        _normalize_rpr(rpr, font_name, hint, ensure_rfonts=True)

    for ppr in root.iter(_wtag("pPr")):
        rpr = ppr.find(_wtag("rPr"))
        if rpr is not None:
            _normalize_rpr(rpr, font_name, hint, ensure_rfonts=True)

    for rf in root.iter(_wtag("rFonts")):
        _set_pure_font_rfonts(rf, font_name, hint)

    return _serialize_preserving_ns(root, orig_ns)


def _process_styles_xml(raw_bytes: bytes, font_name: str, hint: str) -> bytes:
    orig_ns = _extract_root_xmlns(raw_bytes)
    root = ET.fromstring(raw_bytes)

    doc_defaults = root.find(_wtag("docDefaults"))
    if doc_defaults is None:
        doc_defaults = ET.Element(_wtag("docDefaults"))
        root.insert(0, doc_defaults)
    rpr_def = doc_defaults.find(_wtag("rPrDefault"))
    if rpr_def is None:
        rpr_def = ET.Element(_wtag("rPrDefault"))
        doc_defaults.insert(0, rpr_def)
    rpr = rpr_def.find(_wtag("rPr"))
    if rpr is None:
        rpr = ET.Element(_wtag("rPr"))
        rpr_def.insert(0, rpr)
    _normalize_rpr(rpr, font_name, hint, ensure_rfonts=True)

    for style in root.iter(_wtag("style")):
        srpr = style.find(_wtag("rPr"))
        if srpr is not None:
            _normalize_rpr(srpr, font_name, hint, ensure_rfonts=False)

    for rf in root.iter(_wtag("rFonts")):
        _set_pure_font_rfonts(rf, font_name, hint)

    return _serialize_preserving_ns(root, orig_ns)


def _process_theme_xml(raw_bytes: bytes, font_name: str) -> bytes:
    orig_ns = _extract_root_xmlns(raw_bytes)
    root = ET.fromstring(raw_bytes)

    for tag_name in ("latin", "ea", "cs"):
        for el in root.iter(_atag(tag_name)):
            if "typeface" in el.attrib:
                el.attrib["typeface"] = font_name
    for el in root.iter(_atag("font")):
        if el.attrib.get("script") == "Hans" and "typeface" in el.attrib:
            el.attrib["typeface"] = font_name

    return _serialize_preserving_ns(root, orig_ns)


def _extract_paragraphs_text(raw_bytes: bytes) -> List[str]:
    root = ET.fromstring(raw_bytes)
    return ["".join(t.text or "" for t in p.iter(_wtag("t"))) for p in root.iter(_wtag("p"))]


def sanitize_docx(
    docx_path: Path,
    style_cfg: Dict[str, Any] | None = None,
    backup_dir: Path | None = None,
) -> Dict[str, Any]:
    docx_path = Path(docx_path)
    if not zipfile.is_zipfile(docx_path):
        raise ValueError(f"不是有效的 DOCX 文件: {docx_path}")

    cfg = style_cfg if style_cfg is not None else _load_default_style()
    fonts_cfg = cfg.get("fonts", {})
    font_name = fonts_cfg.get("eastAsia", "宋体")
    alt_name = fonts_cfg.get("altName", "SimSun")
    hint = fonts_cfg.get("hint", "eastAsia")

    if backup_dir is not None:
        backup_dir = Path(backup_dir)
        backup_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(docx_path, backup_dir / docx_path.name)

    orig_texts: Dict[str, List[str]] = {}
    new_texts: Dict[str, List[str]] = {}

    tmp_fd, tmp_path_str = tempfile.mkstemp(suffix=".docx", dir=str(docx_path.parent))
    os.close(tmp_fd)
    tmp_path = Path(tmp_path_str)
    try:
        with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                fn = item.filename
                is_text_part = fn == "word/document.xml" or bool(re.match(r"^word/(footer|header)\d+\.xml$", fn))
                if is_text_part:
                    orig_texts[fn] = _extract_paragraphs_text(data)

                if fn == "word/fontTable.xml":
                    data = _build_clean_font_table_xml(font_name, alt_name)
                elif fn == "word/styles.xml":
                    data = _process_styles_xml(data, font_name, hint)
                elif fn == "word/theme/theme1.xml":
                    data = _process_theme_xml(data, font_name)
                elif is_text_part or fn == "word/numbering.xml":
                    data = _process_content_xml(data, font_name, hint)

                if is_text_part:
                    new_texts[fn] = _extract_paragraphs_text(data)

                zout.writestr(item, data)

        for fn, before in orig_texts.items():
            if new_texts.get(fn) != before:
                raise RuntimeError(f"净化前后纯文本不一致，已中止写入: {docx_path.name} -> {fn}")

        shutil.move(str(tmp_path), str(docx_path))
    except Exception:
        if tmp_path.exists():
            tmp_path.unlink()
        raise

    return {
        "file": docx_path.name,
        "ok": True,
        "font": font_name,
        "altName": alt_name,
        "paragraphs_verified": sum(len(v) for v in new_texts.values()),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="诉序 ClaimFlow DOCX 纯宋体与打印防乱码净化工具")
    parser.add_argument("target", help="待净化的 .docx 文件或目录")
    parser.add_argument("--backup-dir", help="可选：净化前备份原文件的目录", default=None)
    args = parser.parse_args()

    target = Path(args.target)
    if target.is_file():
        files = [target]
    else:
        files = sorted(target.glob("*.docx"))

    if not files:
        print(json.dumps({"ok": False, "error": f"未在 {target} 找到任何 .docx 文件"}, ensure_ascii=False))
        return 1

    style_cfg = _load_default_style()
    backup_dir = Path(args.backup_dir) if args.backup_dir else None
    results = [sanitize_docx(f, style_cfg=style_cfg, backup_dir=backup_dir) for f in files]
    print(json.dumps({"ok": True, "results": results}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
