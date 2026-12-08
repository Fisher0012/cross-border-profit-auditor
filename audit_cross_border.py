#!/usr/bin/env python3
"""
Cross-Border E-Commerce Profit & IP/Compliance Auditor (v1.0.0)
100% Zero-dependency, 100% Zero-network deterministic Python engine (REFLEXION-008).
Supports native .xlsx, .csv, and JSON/key-value .txt product tables.
"""

from __future__ import annotations
import argparse
import csv
import io
import json
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

TRADEMARK_REDLINES = [
    ("Velcro", r"\bvelcro\b", "建议改为通用描述 hook and loop / self-adhesive strap"),
    ("Onesie / Onesies", r"\bonesies?\b", "Gerber 注册商标，建议改为 baby bodysuit / infant romper"),
    ("Tupperware", r"\btupperware\b", "注册商标，建议改为 airtight food storage container"),
    ("Hula Hoop", r"\bhula\s*hoops?\b", "Wham-O 注册商标，建议改为 fitness hoop / exercise hoop"),
    ("Frisbee", r"\bfrisbees?\b", "Wham-O 注册商标，建议改为 flying disc"),
    ("Band-Aid", r"\bband-?aid\b", "强生注册商标，建议改为 adhesive bandage"),
    ("PopSocket", r"\bpop\s*sockets?\b", "注册商标，建议改为 collapsible phone grip"),
    ("Thermos", r"\bthermos\b", "注册商标，建议改为 vacuum insulated bottle"),
    ("Jacuzzi", r"\bjacuzzi\b", "注册商标，建议改为 hot tub / whirlpool spa"),
    ("Post-it", r"\bpost-?it\b", "3M 注册商标，建议改为 sticky notes / self-stick notes"),
    ("Q-tip", r"\bq-?tips?\b", "联合利华注册商标，建议改为 cotton swabs"),
]

CLAIM_REDLINES = [
    ("FDA Approved 宣称红线", r"\bfda\s*(approved|certified)\b", "美国 FDA 不认证普通消费品/保健品；食品/膳食补充剂可标注 FDA Registered Facility，切勿写 FDA Approved"),
    ("医疗治愈违禁词", r"\b(cures?|treats?\s+(cancer|diabetes|disease)|100%\s+safe|clinically\s+proven\s+to\s+cure)\b", "触发 Amazon/TikTok 医疗宣称下架红线，改用功能性温和描述"),
    ("EPA 杀菌农药误触发词", r"(?:\bkills?\s*99\.9\s*%|\b(?:antibacterial|antimicrobial|disinfects?)\b)", "在美站易触发 EPA 农药设备审查导致全店下架，非 EPA 注册产品必须移除"),
]

CATEGORY_CERTS = [
    ("儿童/母婴玩具类目", r"(baby|infant|toddler|kids|children|toy|plush|儿童|婴儿|玩具)", "CPC 儿童产品证书 + ASTM F963 / CPSIA"),
    ("无线/蓝牙/带电类目", r"(bluetooth|wifi|wireless|charger|led|usb|electronic|蓝牙|无线|充电)", "FCC (SDoC/ID) + UL 2056/62368"),
    ("锂电池/移动电源", r"(lithium|li-ion|battery|power\s*bank|锂电池|充电宝)", "UN38.3 运输报告 + MSDS + 航空安全鉴定"),
    ("美妆护肤/接触皮肤", r"(serum|cream|lotion|cosmetic|skincare|mask|护肤|精华|面霜)", "FDA MoCRA 工厂/产品备案 + 成分合规表"),
]

NEGATION_RE = re.compile(r"(不含|禁用|非|avoid|without|no\s+|instead\s+of|replace\s+)", re.IGNORECASE)

COL_ALIASES = {
    "sku": ["sku", "id", "asin", "货号", "款号", "编号"],
    "title": ["title", "name", "product", "listing", "标题", "品名", "商品名称"],
    "category": ["category", "cat", "类目", "分类"],
    "price": ["price", "selling_price", "sale_price", "售价", "客单价"],
    "cogs": ["cogs", "cost", "unit_cost", "采购价", "采购成本", "拿货价", "成本"],
    "shipping_in": ["shipping_in", "head_freight", "freight", "头程", "头程运费"],
    "referral_pct": ["referral_pct", "commission_pct", "平台佣金率", "佣金率"],
    "fba_fee": ["fba_fee", "fulfillment", "tail_fee", "尾程", "fba", "配送费"],
    "return_rate_pct": ["return_rate_pct", "return_pct", "退货率"],
    "acos_pct": ["acos_pct", "ad_pct", "tacos_pct", "广告占比", "acos"],
    "fx_fee_pct": ["fx_fee_pct", "汇损", "提现费率"],
}


def _parse_num(val: object, default: float = 0.0) -> float:
    if val is None:
        return default
    s = str(val).strip().replace(",", "").replace("$", "").replace("￥", "").replace("¥", "")
    if not s:
        return default
    is_pct = s.endswith("%")
    if is_pct:
        s = s[:-1].strip()
    try:
        num = float(s)
        if is_pct:
            return num
        return num
    except ValueError:
        return default


def _normalize_pct(val: float, default_pct: float) -> float:
    if val < 0:
        return default_pct
    return val * 100.0 if 0 < val < 1.0 else val


def _map_headers(headers: list[str]) -> dict[str, int]:
    mapping: dict[str, int] = {}
    low_headers = [h.strip().lower() for h in headers]
    for key, aliases in COL_ALIASES.items():
        # Pass 1: exact match
        for idx, h in enumerate(low_headers):
            if h in aliases:
                mapping[key] = idx
                break
        if key in mapping:
            continue
        # Pass 2: substring match
        for idx, h in enumerate(low_headers):
            if any(a in h for a in aliases):
                mapping[key] = idx
                break
    return mapping


def _col_ref_to_idx(ref: str) -> int | None:
    m = re.match(r"^([A-Za-z]+)\d+$", ref.strip())
    if not m:
        return None
    idx = 0
    for ch in m.group(1).upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _read_xlsx_rows(path: Path) -> list[list[str]]:
    with zipfile.ZipFile(path, "r") as zf:
        shared: list[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in root.findall(".//{*}si"):
                shared.append("".join(t.text or "" for t in si.findall(".//{*}t")))
        sheet_names = sorted(n for n in zf.namelist() if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"))
        if not sheet_names:
            return []
        sroot = ET.fromstring(zf.read(sheet_names[0]))
        rows: list[list[str]] = []
        for row_el in sroot.findall(".//{*}row"):
            row_vals: list[str] = []
            for c in row_el.findall("{*}c"):
                ctype = c.attrib.get("t", "")
                val = ""
                if ctype == "s":
                    v = c.find("{*}v")
                    if v is not None and v.text and v.text.isdigit():
                        idx = int(v.text)
                        val = shared[idx] if idx < len(shared) else ""
                elif ctype == "inlineStr":
                    val = "".join(t.text or "" for t in c.findall(".//{*}t"))
                else:
                    v = c.find("{*}v")
                    val = (v.text or "") if v is not None else ""
                col_idx = _col_ref_to_idx(c.attrib.get("r", ""))
                if col_idx is None:
                    row_vals.append(val.strip())
                else:
                    if col_idx >= len(row_vals):
                        row_vals.extend([""] * (col_idx - len(row_vals) + 1))
                    row_vals[col_idx] = val.strip()
            if any(row_vals):
                rows.append(row_vals)
        return rows


def _load_records(file_path: Path | None, text: str | None) -> list[dict[str, str]]:
    if file_path is not None:
        suf = file_path.suffix.lower()
        if suf == ".xlsx":
            raw_rows = _read_xlsx_rows(file_path)
            if len(raw_rows) < 2:
                return []
            hmap = _map_headers(raw_rows[0])
            out = []
            for r in raw_rows[1:]:
                out.append({k: (r[i] if i < len(r) else "") for k, i in hmap.items()})
            return out
        content = file_path.read_text(encoding="utf-8-sig", errors="replace")
    else:
        content = text or ""

    content_stripped = content.strip()
    if content_stripped.startswith("[") or content_stripped.startswith("{"):
        parsed = json.loads(content_stripped)
        return parsed if isinstance(parsed, list) else [parsed]

    # Try CSV parsing if multiple comma/tab lines with header
    lines = [ln for ln in content_stripped.splitlines() if ln.strip()]
    if len(lines) >= 2 and ("," in lines[0] or "\t" in lines[0]):
        delim = "\t" if ("\t" in lines[0] and "," not in lines[0]) else ","
        reader = list(csv.reader(io.StringIO("\n".join(lines)), delimiter=delim))
        hmap = _map_headers(reader[0])
        if hmap:
            return [{k: (r[i] if i < len(r) else "") for k, i in hmap.items()} for r in reader[1:] if any(r)]

    # Fallback: single plain-text item
    return [{"title": content_stripped}]


def scan_compliance(title: str, category: str) -> tuple[list[dict], list[str]]:
    text = f"{title} {category}".strip()
    issues: list[dict] = []
    certs: list[str] = []

    for label, pattern, advice in TRADEMARK_REDLINES:
        for m in re.finditer(pattern, text, re.IGNORECASE):
            prefix = text[max(0, m.start() - 25) : m.start()]
            if NEGATION_RE.search(prefix):
                continue
            issues.append({"level": "HIGH", "type": "商标侵权红线", "term": m.group(0), "rule": label, "fix": advice})
            break

    for label, pattern, advice in CLAIM_REDLINES:
        for m in re.finditer(pattern, text, re.IGNORECASE):
            prefix = text[max(0, m.start() - 25) : m.start()]
            if NEGATION_RE.search(prefix):
                continue
            issues.append({"level": "HIGH", "type": "平台违禁宣称", "term": m.group(0), "rule": label, "fix": advice})
            break

    for cat_name, pattern, cert in CATEGORY_CERTS:
        if re.search(pattern, text, re.IGNORECASE):
            certs.append(f"{cat_name}: 需提前备齐 {cert}")

    return issues, certs


def audit_record(rec: dict[str, object], idx: int) -> dict:
    sku = str(rec.get("sku") or f"SKU-{idx:02d}")
    title = str(rec.get("title") or "")
    category = str(rec.get("category") or "")

    price = _parse_num(rec.get("price"), 0.0)
    cogs = _parse_num(rec.get("cogs"), 0.0)
    shipping_in = _parse_num(rec.get("shipping_in"), 0.0)
    fba_fee = _parse_num(rec.get("fba_fee"), 0.0)
    ref_pct = _normalize_pct(_parse_num(rec.get("referral_pct"), 15.0), 15.0)
    ret_pct = _normalize_pct(_parse_num(rec.get("return_rate_pct"), 5.0), 5.0) if rec.get("return_rate_pct") not in (None, "") else 5.0
    acos_pct = _normalize_pct(_parse_num(rec.get("acos_pct"), 15.0), 15.0) if rec.get("acos_pct") not in (None, "") else 15.0
    fx_pct = _normalize_pct(_parse_num(rec.get("fx_fee_pct"), 1.5), 1.5) if rec.get("fx_fee_pct") not in (None, "") else 1.5

    issues, certs = scan_compliance(title, category)

    fin = None
    verdict = "PASS"
    if price > 0:
        referral_fee = price * (ref_pct / 100.0)
        fx_fee = price * (fx_pct / 100.0)
        ad_spend = price * (acos_pct / 100.0)
        # Return loss: non-recoverable FBA + outbound freight + 50% damaged/unsellable COGS write-off
        return_loss_per_unit = (ret_pct / 100.0) * (fba_fee + shipping_in + 0.5 * cogs + 0.2 * referral_fee)
        gross_profit = price - cogs - shipping_in - referral_fee - fba_fee
        gross_margin_pct = (gross_profit / price) * 100.0
        net_profit = gross_profit - ad_spend - return_loss_per_unit - fx_fee
        net_margin_pct = (net_profit / price) * 100.0
        pre_ad_profit = gross_profit - return_loss_per_unit - fx_fee
        breakeven_acos_pct = max(0.0, (pre_ad_profit / price) * 100.0)
        breakeven_roas = round(100.0 / breakeven_acos_pct, 2) if breakeven_acos_pct > 0 else None

        fin = {
            "price": round(price, 2),
            "naive_gross_margin_pct": round(gross_margin_pct, 1),
            "net_profit_per_unit": round(net_profit, 2),
            "real_net_margin_pct": round(net_margin_pct, 1),
            "return_loss_per_unit": round(return_loss_per_unit, 2),
            "ad_spend_per_unit": round(ad_spend, 2),
            "breakeven_acos_pct": round(breakeven_acos_pct, 1),
            "breakeven_roas": breakeven_roas,
        }
        if net_profit <= 0:
            verdict = "REJECT_LOSS"
        elif net_margin_pct < 12.0:
            verdict = "WARN_THIN_MARGIN"

    if any(i["level"] == "HIGH" for i in issues):
        verdict = "BLOCK_IP_OR_COMPLIANCE" if verdict == "PASS" else f"{verdict}+IP_BLOCK"

    return {
        "sku": sku,
        "title": title,
        "verdict": verdict,
        "financials": fin,
        "compliance_issues": issues,
        "required_certs": certs,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Cross-border profit & IP auditor (zero-network)")
    parser.add_argument("--file", help="Path to .xlsx, .csv, or .json/.txt file")
    parser.add_argument("--text", help="Inline listing text or CSV/JSON snippet")
    parser.add_argument("--json", action="store_true", help="Output JSON")
    args = parser.parse_args()

    if not args.file and not args.text:
        print("Provide --file or --text", file=sys.stderr)
        sys.exit(2)

    records = _load_records(Path(args.file) if args.file else None, args.text)
    results = [audit_record(rec, idx) for idx, rec in enumerate(records, 1)]

    report = {
        "total_skus": len(results),
        "blocked_or_loss_count": sum(1 for r in results if r["verdict"] != "PASS"),
        "clean_pass_count": sum(1 for r in results if r["verdict"] == "PASS"),
        "items": results,
    }

    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return

    print(f"=== 跨境选品净利与侵权审计报告（共 {report['total_skus']} 款｜拦截/预警 {report['blocked_or_loss_count']} 款｜通过 {report['clean_pass_count']} 款） ===")
    for item in results:
        print(f"\n[{item['sku']}] {item['title'][:60]} -> 裁定: {item['verdict']}")
        if item["financials"]:
            f = item["financials"]
            print(
                f"  财务精算: 售价 {f['price']} | 表面毛利 {f['naive_gross_margin_pct']}% -> 真实净利 {f['net_profit_per_unit']} ({f['real_net_margin_pct']}%) | 盈亏平衡ACOS {f['breakeven_acos_pct']}% (ROAS {f['breakeven_roas']})"
            )
        for iss in item["compliance_issues"]:
            print(f"  [高危 {iss['type']}] 命中 '{iss['term']}' ({iss['rule']}) -> {iss['fix']}")
        for cert in item["required_certs"]:
            print(f"  [准入认证提醒] {cert}")


if __name__ == "__main__":
    main()
