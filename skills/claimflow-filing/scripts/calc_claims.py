#!/usr/bin/env python3
"""
诉序 ClaimFlow 确定性金额复算与五项实务避坑校验工具。
使用 Decimal (ROUND_HALF_UP) 杜绝浮点误差与大模型心算偏差。
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Dict, List

CENT = Decimal("0.01")


def to_decimal(val: Any, field: str) -> Decimal:
    try:
        return Decimal(str(val))
    except (InvalidOperation, TypeError, ValueError) as exc:
        raise ValueError(f"字段 {field} 不是有效数值: {val!r}") from exc


def round_cent(val: Decimal) -> Decimal:
    return val.quantize(CENT, rounding=ROUND_HALF_UP)


def parse_iso_date(val: str) -> dt.date | None:
    if not isinstance(val, str):
        return None
    m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", val.strip())
    if not m:
        return None
    try:
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def compute_claim_item(item: Dict[str, Any]) -> Decimal:
    cid = item.get("id", "<unknown>")
    ctype = item.get("calc_type")
    if ctype == "non_monetary":
        return Decimal("0.00")
    if ctype == "fixed":
        return round_cent(to_decimal(item.get("fixed_amount"), f"claims.items[{cid}].fixed_amount"))
    if ctype == "unit_rate":
        unit_price = to_decimal(item.get("unit_price"), f"claims.items[{cid}].unit_price")
        quantity = to_decimal(item.get("quantity"), f"claims.items[{cid}].quantity")
        periods = to_decimal(item.get("periods", "1"), f"claims.items[{cid}].periods")
        deductions = to_decimal(item.get("deductions", "0"), f"claims.items[{cid}].deductions")
        return round_cent(unit_price * quantity * periods - deductions)
    if ctype == "daily_penalty":
        principal = to_decimal(item.get("principal"), f"claims.items[{cid}].principal")
        daily_rate = to_decimal(item.get("daily_rate"), f"claims.items[{cid}].daily_rate")
        days = to_decimal(item.get("days"), f"claims.items[{cid}].days")
        return round_cent(principal * daily_rate * days)
    if ctype == "annual_interest":
        principal = to_decimal(item.get("principal"), f"claims.items[{cid}].principal")
        annual_rate = to_decimal(item.get("annual_rate"), f"claims.items[{cid}].annual_rate")
        days = to_decimal(item.get("days"), f"claims.items[{cid}].days")
        return round_cent(principal * annual_rate * days / Decimal("365"))
    raise ValueError(f"不支持的 calc_type: {ctype!r}")


def collect_text_blobs(data: Dict[str, Any]) -> List[str]:
    blobs: List[str] = []
    fr = data.get("facts_and_reasons", {})
    if isinstance(fr, dict):
        if fr.get("intro_paragraph"):
            blobs.append(str(fr["intro_paragraph"]))
        if fr.get("summary_paragraph"):
            blobs.append(str(fr["summary_paragraph"]))
        if fr.get("additional_notes"):
            blobs.append(str(fr["additional_notes"]))
        for sec in fr.get("narrative_sections", []):
            blobs.extend(str(p) for p in sec.get("paragraphs", []))
            for sub in sec.get("subsections", []):
                blobs.extend(str(p) for p in sub.get("paragraphs", []))
        for row in fr.get("element_table_rows", []):
            blobs.append(str(row.get("value", "")))
    for ev in data.get("timeline", []):
        blobs.append(str(ev.get("event", "")))
    return blobs


def validate_case(data: Dict[str, Any]) -> Dict[str, Any]:
    errors: List[str] = []
    warnings: List[str] = []
    computed_items: List[Dict[str, str]] = []

    meta = data.get("meta", {})
    precheck = data.get("precheck", {})
    claims = data.get("claims", {})
    doc_mode = meta.get("document_mode", "first_instance_filing")

    # 1. 诉讼请求与金额复算校验
    total_computed = Decimal("0.00")
    for item in claims.get("items", []):
        cid = item.get("id", "?")
        try:
            computed = compute_claim_item(item)
            declared = round_cent(to_decimal(item.get("declared_amount", "0.00"), f"claims.items[{cid}].declared_amount"))
            computed_items.append(
                {
                    "id": str(cid),
                    "label": str(item.get("label", "")),
                    "computed": f"{computed:.2f}",
                    "declared": f"{declared:.2f}",
                }
            )
            if computed != declared:
                errors.append(
                    f"[金额不一致] 请求项 {cid}（{item.get('label', '')}）脚本复算为 {computed:.2f} 元，但声明为 {declared:.2f} 元。"
                )
            total_computed += computed
        except ValueError as exc:
            errors.append(f"[算式参数错误] {exc}")

    try:
        declared_total = round_cent(to_decimal(claims.get("claimed_total", "0.00"), "claims.claimed_total"))
        if total_computed != declared_total:
            errors.append(
                f"[总额不一致] 各分项复算合计为 {total_computed:.2f} 元，但 claims.claimed_total 为 {declared_total:.2f} 元。"
            )
    except ValueError as exc:
        errors.append(f"[总额参数错误] {exc}")

    # 2. 互斥勾选框 / 枚举校验
    for idx, agent in enumerate(data.get("parties", {}).get("agents", []), start=1):
        auth = agent.get("authority_type")
        if auth not in ("general", "special"):
            errors.append(
                f"[互斥勾选冲突] 第 {idx} 位代理人（{agent.get('name', '')}）authority_type={auth!r}，必须严格为 'general' 或 'special' 之一。"
            )
        id_type = agent.get("id_type")
        if id_type not in ("id_card", "lawyer_license"):
            errors.append(
                f"[互斥勾选冲突] 第 {idx} 位代理人（{agent.get('name', '')}）id_type={id_type!r}，必须为 'id_card' 或 'lawyer_license'。"
            )

    jp = data.get("jurisdiction_and_preservation", {})
    for bfield in ("has_arbitration_or_jurisdiction_clause", "pre_litigation_preservation", "litigation_preservation"):
        if not isinstance(jp.get(bfield), bool):
            errors.append(f"[布尔勾选异常] jurisdiction_and_preservation.{bfield} 必须为布尔值。")

    # 3. 时间线先后逻辑校验
    prev_date: dt.date | None = None
    prev_raw = ""
    filing_date = parse_iso_date(str(meta.get("filing_date", "")))
    for item in data.get("timeline", []):
        raw_d = str(item.get("date", ""))
        d = parse_iso_date(raw_d)
        if d is None:
            continue
        if prev_date is not None and d < prev_date:
            errors.append(f"[时间线倒挂] 事件日期 {raw_d} 早于上一事件日期 {prev_raw}（{item.get('event', '')}）。")
        if filing_date is not None and d > filing_date:
            errors.append(f"[时间线越界] 事件日期 {raw_d} 晚于起诉/提交日期 {filing_date.isoformat()}。")
        prev_date = d
        prev_raw = raw_d

    # 4. 主体称谓防写反启发式校验
    swap_patterns = [
        (r"催[促告]原告", "疑似将催告对象误写为“原告”（通常应为催告被告）"),
        (r"原告欠付原告", "原告称谓重复倒置"),
        (r"被告向被告", "被告称谓重复倒置"),
        (r"催[促告]上诉人.{0,12}按时交纳", "疑似将催告对象误写为上诉人自身"),
    ]
    if doc_mode in ("first_instance_filing", "labor_arbitration"):
        for blob in collect_text_blobs(data):
            for pat, msg in swap_patterns[:3]:
                if re.search(pat, blob):
                    errors.append(f"[主体称谓写反] {msg}，命中片段：{blob[:60]}...")
    else:
        for blob in collect_text_blobs(data):
            if re.search(swap_patterns[3][0], blob):
                errors.append(f"[主体称谓写反] {swap_patterns[3][1]}，命中片段：{blob[:60]}...")

    # 5. 劳动人事争议强制仲裁前置门禁
    if meta.get("case_domain") == "05-labor-personnel":
        arb = precheck.get("arbitration_precheck")
        if doc_mode == "first_instance_filing" and arb == "pending_arbitration":
            errors.append(
                "[程序门禁拦截] 劳动人事争议尚未经过劳动仲裁前置（arbitration_precheck='pending_arbitration'），禁止生成法院《民事起诉状》，请先切换 document_mode='labor_arbitration'。"
            )
        elif doc_mode == "first_instance_filing" and arb == "expired":
            warnings.append("[起诉期预警] 劳动仲裁裁决可能已超过 15 日起诉期间，请核查签收日期与终局裁决性质。")

    # 6. 明确被告与知产提示检查
    if not precheck.get("has_clear_defendant", False):
        warnings.append("[立案要件预警] has_clear_defendant=false，缺少明确被告身份信息将无法立案。")

    if meta.get("case_domain") == "07-ip-unfair-competition":
        if not precheck.get("special_jurisdiction_note"):
            warnings.append("[知产管辖提示] 知识产权及不正当竞争案件请明确核查专门知产法院/中院集中管辖规定。")

    # 7. 证据来源列完整性检查
    for grp in data.get("evidence_groups", []):
        for ev in grp.get("items", []):
            if not str(ev.get("source_form", "")).strip():
                errors.append(f"[证据目录缺项] {grp.get('group_no', '')}《{ev.get('name', '')}》缺少“来源及形式（source_form）”。")

    # 8. 废止旧法拦截（严禁引用民法典前已废止的旧法）
    repealed_statutes = [
        (r"《(?:中华人民共和国)?(?<!劳动)合同法》", "《合同法》已废止，请改用《中华人民共和国民法典》合同编"),
        (r"《(?:中华人民共和国)?侵权责任法》", "《侵权责任法》已废止，请改用《中华人民共和国民法典》侵权责任编"),
        (r"《(?:中华人民共和国)?物权法》", "《物权法》已废止，请改用《中华人民共和国民法典》物权编"),
        (r"《(?:中华人民共和国)?婚姻法》", "《婚姻法》已废止，请改用《中华人民共和国民法典》婚姻家庭编"),
        (r"《(?:中华人民共和国)?继承法》", "《继承法》已废止，请改用《中华人民共和国民法典》继承编"),
        (r"《(?:中华人民共和国)?担保法》", "《担保法》已废止，请改用《中华人民共和国民法典》及相关司法解释"),
        (r"《(?:中华人民共和国)?民法通则》", "《民法通则》已废止，请改用《中华人民共和国民法典》"),
        (r"《(?:中华人民共和国)?民法总则》", "《民法总则》已废止，请改用《中华人民共和国民法典》总则编"),
    ]
    law_texts: List[str] = list(collect_text_blobs(data))
    if claims.get("basis_law"):
        law_texts.append(str(claims["basis_law"]))
    lc = data.get("legal_comparison", {})
    if isinstance(lc, dict):
        for row in lc.get("statute_matrix", []):
            law_texts.append(str(row.get("statute_ref", "")))
            law_texts.append(str(row.get("judgment_and_advice", "")))
    for blob in law_texts:
        for pat, msg in repealed_statutes:
            if re.search(pat, blob):
                errors.append(f"[废止法条拦截] {msg}。")

    # 9. 法条要件横向比对拦截与预警
    comparison_summary = {"matched": 0, "partial": 0, "missing": 0, "blocked": 0}
    if isinstance(lc, dict):
        for row in lc.get("statute_matrix", []):
            res = row.get("comparison_result")
            cid_label = row.get("claim_id", "?")
            if res in comparison_summary:
                comparison_summary[res] += 1
            if res == "blocked":
                errors.append(
                    f"[法条比对阻断] {cid_label} 触碰程序或实体红线：{row.get('judgment_and_advice', '')}"
                )
            elif res == "missing":
                warnings.append(
                    f"[比对缺口提示] {cid_label} 核心要件存在证据断点：{row.get('judgment_and_advice', '')}"
                )
            if row.get("statute_status") == "pending_manual_check":
                warnings.append(
                    f"[法条待人工核验] {cid_label} 所涉条文或动态标准（{row.get('statute_ref', '')}）尚未联网核验，请人工复核。"
                )

    return {
        "ok": len(errors) == 0,
        "document_mode": doc_mode,
        "case_domain": meta.get("case_domain"),
        "computed_total": f"{total_computed:.2f}",
        "declared_total": claims.get("claimed_total", "0.00"),
        "items": computed_items,
        "legal_comparison_summary": comparison_summary,
        "errors": errors,
        "warnings": warnings,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="诉序 ClaimFlow 金额复算与五项避坑校验")
    parser.add_argument("input", help="案情 JSON 文件路径")
    parser.add_argument("--strict", action="store_true", help="存在错误时返回非零退出码")
    args = parser.parse_args()

    path = Path(args.input)
    data = json.loads(path.read_text(encoding="utf-8"))
    report = validate_case(data)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    if args.strict and not report["ok"]:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
