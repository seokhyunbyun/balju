# Write an improved, CLI-friendly version of the script with robust header matching,
# style-preserving writes, optional brand filters, and clearer logs.

from pathlib import Path

code = r"""
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
code += r'''
import argparse
import re
from copy import copy
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Tuple

import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

# --------------------------
# Utilities
# --------------------------
def log(msg: str):
    print(f"[make_posheets] {msg}")

def normalize_phone(v: str) -> str:
    s = re.sub(r"[^0-9]", "", str(v or ""))
    if not s:
        return ""
    if len(s) == 11 and s.startswith("01"):
        return f"{s[:3]}-{s[3:7]}-{s[7:]}"
    if len(s) == 10:
        return f"{s[:3]}-{s[3:6]}-{s[6:]}"
    return s

def extract_color(opt: str) -> str:
    s = str(opt or "")
    m = re.search(r"(색상|color)[:\s]*([^,/|]+)", s, re.IGNORECASE)
    if m:
        return m.group(2).strip()
    tok = re.split(r"[()/|,／｜/]", s)
    return (tok[0] or "").strip()

def norm_header_text(s: str) -> str:
    """Normalize header text: collapse spaces, unify newlines, trim."""
    if s is None:
        return ""
    # keep \n significant but remove extra spaces around it
    s = str(s).replace("\r\n","\n").replace("\r","\n")
    # collapse multiple spaces
    s = re.sub(r"[ \t]+", " ", s)
    return s.strip()

def find_header_row(ws: Worksheet, target_headers: List[str], max_scan_rows=50, max_scan_cols=100) -> Tuple[int, Dict[str,int]]:
    """
    Find the header row and map header text -> column index.
    Strategy:
      1) Try exact contiguous match (all headers in order).
      2) Fallback: fuzzy per-cell match (best row with most matches).
    """
    targets = [norm_header_text(h) for h in target_headers]
    max_r = min(ws.max_row, max_scan_rows)
    max_c = min(ws.max_column, max_scan_cols)

    # 1) exact contiguous match
    for r in range(1, max_r+1):
        row_vals = [norm_header_text(ws.cell(r,c).value) for c in range(1, max_c+1)]
        for c in range(1, max_c - len(targets) + 2):
            seg = row_vals[c-1:c-1+len(targets)]
            if seg == targets:
                return r, {h: (c+i) for i, h in enumerate(targets)}

    # 2) fuzzy: same row containing as many of the target headers as possible
    best = (-1, None, {})
    for r in range(1, max_r+1):
        row_vals = [norm_header_text(ws.cell(r,c).value) for c in range(1, max_c+1)]
        col_map = {}
        match = 0
        for h in targets:
            if h in row_vals:
                idx = row_vals.index(h) + 1
                col_map[h] = idx
                match += 1
        if match > best[0]:
            best = (match, r, col_map)

    if best[1] is None or best[0] == 0:
        raise RuntimeError("템플릿 헤더를 찾을 수 없습니다. 템플릿의 헤더 텍스트가 target_headers와 일치하는지 확인하세요.")
    return best[1], best[2]

def copy_cell_style(src_cell, dst_cell):
    if src_cell.has_style:
        dst_cell.font = copy(src_cell.font)
        dst_cell.border = copy(src_cell.border)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.number_format = src_cell.number_format
        dst_cell.protection = copy(src_cell.protection)
        dst_cell.alignment = copy(src_cell.alignment)

def clear_old_rows(ws: Worksheet, header_row: int, col_map: Dict[str,int], max_clear_rows: int = 5000):
    """Clear previous data rows (values only) below header for the mapped columns."""
    start = header_row + 1
    end = min(ws.max_row, header_row + max_clear_rows)
    for r in range(start, end+1):
        for c in col_map.values():
            ws.cell(r, c).value = None

def write_rows_preserving_style(ws: Worksheet, header_row: int, col_map: Dict[str,int], data_rows: List[Dict]):
    """
    Use the header_row+1 as the "sample style row".
    Copy its style to each output row and set values accordingly.
    """
    style_row = header_row + 1
    start_row = header_row + 1
    style_row_height = ws.row_dimensions[style_row].height
    for i, row in enumerate(data_rows):
        r = start_row + i
        if style_row_height is not None:
            ws.row_dimensions[r].height = style_row_height
        for h, c in col_map.items():
            src = ws.cell(style_row, c)
            dst = ws.cell(r, c)
            copy_cell_style(src, dst)
            dst.value = row.get(h, "")

def build_rows(df_brand: pd.DataFrame, mapping: Dict[str, callable], target_headers: List[str]) -> List[Dict]:
    rows = []
    recs = df_brand.fillna("").astype(str).to_dict(orient="records")
    for i, rec in enumerate(recs):
        out = {}
        for h in target_headers:
            f = mapping.get(h, lambda _r,_i: "")
            out[h] = f(rec, i)
        rows.append(out)
    return rows

# --------------------------
# Brand templates (edit here to add more brands)
# --------------------------
BRAND_TEMPLATES = {
    "그래이불": {
        "template_file": "251022 디앤제이커머스_그래이불 발주서.xlsx",
        "sheet": None,  # or a specific sheet name
        "target_headers": ["순번","주문일자","상품명","색상","수량\n(ea)","주문자명","수취인명","전화번호","휴대폰번호","우편번호","수취인주소","배송메세지","송장번호"],
        "mapping": {
            "순번":            lambda r,i: i+1,
            "주문일자":        lambda r,i: r.get("주문일자",""),
            "상품명":          lambda r,i: r.get("상품명",""),
            "색상":            lambda r,i: extract_color(r.get("단품명","")),
            "수량\n(ea)":      lambda r,i: r.get("수량",""),
            "주문자명":        lambda r,i: r.get("주문자",""),
            "수취인명":        lambda r,i: r.get("수취인",""),
            "전화번호":        lambda r,i: normalize_phone(r.get("전화번호","")),
            "휴대폰번호":      lambda r,i: normalize_phone(r.get("휴대폰번호","")),
            "우편번호":        lambda r,i: r.get("우편번호",""),
            "수취인주소":      lambda r,i: r.get("주소",""),
            "배송메세지":      lambda r,i: r.get("고객배송요청사항","") or r.get("주문요청메시지",""),
            "송장번호":        lambda r,i: "",
        },
        "outfile_prefix": "그래이불_발주서",
    },
    "에이에스지": {
        "template_file": "251022_에이에스지발주서_디앤제이커머스.xlsx",
        "sheet": None,
        "target_headers": ["판매처명","상품명(상품코드+상품명)","옵션명","수량","수신인명","주소","우편번호","휴대폰번호","주문자전화번호","배송메세지","송장번호"],
        "mapping": {
            "판매처명":             lambda r,i: r.get("주문매체","") or r.get("업체명",""),
            "상품명(상품코드+상품명)": lambda r,i: f"{r.get('상품코드','')} {r.get('상품명','')}".strip(),
            "옵션명":               lambda r,i: r.get("단품명",""),
            "수량":                 lambda r,i: r.get("수량",""),
            "수신인명":             lambda r,i: r.get("수취인",""),
            "주소":                 lambda r,i: r.get("주소",""),
            "우편번호":             lambda r,i: r.get("우편번호",""),
            "휴대폰번호":           lambda r,i: normalize_phone(r.get("휴대폰번호","")),
            "주문자전화번호":       lambda r,i: normalize_phone(r.get("전화번호","")),
            "배송메세지":           lambda r,i: r.get("고객배송요청사항","") or r.get("주문요청메시지",""),
            "송장번호":             lambda r,i: "",
        },
        "outfile_prefix": "에이에스지_발주서",
    },
}

# --------------------------
# Processing
# --------------------------
def process_brand(df_src: pd.DataFrame, brand: str, cfg: dict, templates_dir: Path, out_dir: Path) -> Tuple[int, Path]:
    dfb = df_src[df_src["브랜드"] == brand].copy()
    if dfb.empty:
        return 0, None

    tmpl_path = templates_dir / cfg["template_file"]
    if not tmpl_path.exists():
        raise FileNotFoundError(f"템플릿 파일이 없습니다: {tmpl_path}")

    wb = load_workbook(tmpl_path)
    ws = wb[cfg["sheet"]] if cfg["sheet"] else wb.active

    header_row, col_map = find_header_row(ws, cfg["target_headers"])

    # Optional: clear previous data rows before writing
    clear_old_rows(ws, header_row, col_map)

    data_rows = build_rows(dfb, cfg["mapping"], cfg["target_headers"])
    write_rows_preserving_style(ws, header_row, col_map, data_rows)

    out_dir.mkdir(parents=True, exist_ok=True)
    today = datetime.now().strftime("%Y%m%d")
    out_path = out_dir / f"{cfg['outfile_prefix']}_{today}.xlsx"
    wb.save(out_path)
    return len(data_rows), out_path

def main():
    parser = argparse.ArgumentParser(description="브랜드별 엑셀 템플릿에 값만 덮어써서 발주서 생성")
    parser.add_argument("--input", "-i", default="input.xlsx", help="원본 엑셀 파일명 (default: input.xlsx)")
    parser.add_argument("--templates", "-t", default=".", help="템플릿 폴더 경로 (default: .)")
    parser.add_argument("--out", "-o", default="out", help="출력 폴더 (default: out)")
    parser.add_argument("--only-brands", nargs="*", help="이 브랜드만 처리 (예: --only-brands 그래이불 에이에스지)")
    args = parser.parse_args()

    in_path = Path(args.input)
    if not in_path.exists():
        raise FileNotFoundError(f"원본 엑셀을 찾을 수 없습니다: {in_path}")

    templates_dir = Path(args.templates)
    out_dir = Path(args.out)

    df = pd.read_excel(in_path, dtype=str).fillna("")
    if "브랜드" not in df.columns:
        raise SystemExit("원본 엑셀에 '브랜드' 컬럼이 없습니다. 컬럼명을 확인하세요.")

    brands_to_run = list(BRAND_TEMPLATES.keys())
    if args.only_brands:
        brands_to_run = [b for b in args.only_brands if b in BRAND_TEMPLATES]

    total_rows = 0
    for b in brands_to_run:
        cfg = BRAND_TEMPLATES[b]
        n, path = process_brand(df, b, cfg, templates_dir, out_dir)
        if n:
            log(f"OK - {b}: {n}건 -> {path}")
            total_rows += n
        else:
            log(f"SKIP - {b}: 데이터 없음")

    log(f"완료. 총 {total_rows}건 처리")

if __name__ == "__main__":
    main()
