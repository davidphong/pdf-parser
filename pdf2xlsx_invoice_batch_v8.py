#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""pdf2xlsx_invoice_batch_v8.py

Batch chuyển PDF hóa đơn -> XLSX.

Tập trung độ bền:
- Không phụ thuộc tuyệt đối vào "biên cột". Nếu bounds lệch, vẫn parse bằng regex/tokens.
- Xử lý trường hợp dòng hàng bị xuống dòng: dòng sau chỉ có "Đơn vị + SL + Đơn giá + Thành tiền".
- Header có thể bị tách 2 dòng (multi-row header).
- Luôn có file debug nếu parse ra 0 item để nhìn nhanh.

Usage:
  python pdf2xlsx_invoice_batch_v8.py a.pdf b.pdf out_dir/
  python pdf2xlsx_invoice_batch_v8.py invoices/ out_dir/ --recursive

Deps:
  pip install pdfplumber openpyxl
"""

from __future__ import annotations

import argparse
import glob
import re
import sys
import unicodedata
from statistics import median
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

__VERSION__ = "v8.0"

# -------------------------
# Normalization helpers
# -------------------------

VN_LETTERS = r"A-Za-zÀ-ỹđĐ"


def vn_key(s: str) -> str:
    s = (s or "").strip()
    s = re.sub(r"\s+", " ", s)
    s = "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")
    s = s.replace("đ", "d").replace("Đ", "D")
    return s.lower().strip()


def clean_token(s: str) -> str:
    s = vn_key(s)
    s = re.sub(r"[^\w]+", "", s)
    return s


def is_numberish(s: str) -> bool:
    s = (s or "").strip()
    return bool(re.fullmatch(r"[\d\.,]+", s))


def pretty_space(s: str) -> str:
    """Giữ nguyên token, chỉ dọn bớt khoảng trắng và thêm khoảng sau ':'. """
    if not s:
        return s
    s = re.sub(r"\s*:\s*", ": ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def tidy_meta_line(s: str) -> str:
    s = pretty_space(s)
    fixes = [
        (r"(Ngày)(\d)", r"\1 \2"),
        (r"(tháng)(\d)", r"\1 \2"),
        (r"(năm)(\d)", r"\1 \2"),
        (r"(\d)(tháng)", r"\1 tháng"),
        (r"(\d)(năm)", r"\1 năm"),
    ]
    for pat, repl in fixes:
        s = re.sub(pat, repl, s, flags=re.IGNORECASE)
    return s


def build_summary_line(meta_lines: List[str]) -> Optional[str]:
    ky = so = cqt = date = None
    for ln in meta_lines:
        ln_clean = ln.strip()
        key = vn_key(ln_clean)

        if ky is None:
            mc = re.search(r"Ký\s*hiệu\s*:?\s*([A-Za-z0-9]+)", ln_clean, flags=re.IGNORECASE)
            if mc:
                ky = mc.group(1)
            else:
                m = re.search(r"ky hieu\s*:?\s*([A-Za-z0-9]+)", key)
                if m:
                    ky = m.group(1)

        if so is None:
            m = re.search(r"so\s*:?\s*([0-9]{3,})", key)
            if m:
                so = m.group(1)

        if cqt is None:
            m = re.search(r"ma cqt\s*:?\s*([\w\-]+)", key)
            if m:
                mc = re.search(r"Mã\s*CQT\s*:?\s*([\w\-]+)", ln_clean, flags=re.IGNORECASE)
                cqt = mc.group(1) if mc else m.group(1)

        if date is None:
            m = re.search(r"ngay\s*([0-9]{1,2})\s*(?:/|thang)?\s*([0-9]{1,2})\s*(?:/|nam)?\s*([0-9]{2,4})", key)
            if m:
                d, mo, y = m.groups()
                date = f"{d.zfill(2)}/{mo.zfill(2)}/{y}"

    parts: List[str] = []
    if date:
        parts.append(f"Ngày {date}")
    if ky:
        parts.append(f"Ký hiệu: {ky}")
    if so:
        parts.append(f"Số: {so}")
    if cqt:
        parts.append(f"Mã CQT: {cqt}")

    if len(parts) >= 2:
        return "  |  ".join(parts)
    return None


def join_alnum_codes(s: str) -> str:
    """Hoàn tác một phần việc tách chữ-số cho các mã ngắn kiểu A0, B12..."""
    if not s:
        return s
    s = re.sub(r"\b([A-Za-z])\s+(\d{1,2})\b", r"\1\2", s)
    return s


TOTAL_TRIGGERS = [
    "cong tien", "tong cong", "so tien viet", "so tien bang chu", "thue suat",
    "tien thue", "tong tien", "cong tien ban hang", "da giam",
]

# Đơn vị tính thường gặp (chuẩn hóa)
UNIT_TOKENS = {
    "cai", "chiec", "bo", "hop", "con", "cuon", "lan", "kg", "g", "gam", "m", "m2", "m3",
    "lit", "lo", "chai", "goi", "set", "to", "doi", "thung", "cap", "phieu", "ban", "tui",
    "qua", "tam", "coc", "cay", "loc", "tai", "toi",
    # hoá đơn hay có "tờ" / "tấm" / "chiếc" dạng viết thường
    "to", "tam",
}


@dataclass
class Word:
    text: str
    x0: float
    x1: float
    top: float
    bottom: float

    @property
    def xc(self) -> float:
        return (self.x0 + self.x1) / 2.0


# -------------------------
# PDF extraction helpers
# -------------------------


def extract_words_safe(page) -> List[Word]:
    """Try multiple extraction modes for robustness."""
    words_raw = page.extract_words() or []
    if len(words_raw) < 30:
        try:
            words_raw = page.extract_words(use_text_flow=True) or words_raw
        except TypeError:
            pass

    out: List[Word] = []
    for w in words_raw:
        try:
            out.append(
                Word(
                    w.get("text", ""),
                    float(w.get("x0", 0.0)),
                    float(w.get("x1", 0.0)),
                    float(w.get("top", 0.0)),
                    float(w.get("bottom", 0.0)),
                )
            )
        except Exception:
            continue
    return out


def group_words_to_lines(words: List[Word], y_tol: float) -> List[List[Word]]:
    if not words:
        return []
    words = sorted(words, key=lambda w: (w.top, w.x0))
    lines: List[List[Word]] = []
    cur = [words[0]]
    cur_top = words[0].top
    for w in words[1:]:
        if abs(w.top - cur_top) <= y_tol:
            cur.append(w)
        else:
            lines.append(sorted(cur, key=lambda ww: ww.x0))
            cur = [w]
            cur_top = w.top
    lines.append(sorted(cur, key=lambda ww: ww.x0))
    return lines


def find_header_idx(lines: List[List[Word]]) -> Optional[int]:
    """Detect header; also support 2-row header by checking (line i + line i+1)."""
    def is_header_text(txt: str) -> bool:
        k = vn_key(txt)
        return ("stt" in k and "ten" in k and ("don" in k or "thanh" in k) and ("tien" in k or "gia" in k))

    for i, ln in enumerate(lines):
        if is_header_text(" ".join(w.text for w in ln)):
            return i

    # two-row header (combine adjacent lines)
    for i in range(len(lines) - 1):
        combo = " ".join(w.text for w in (lines[i] + lines[i + 1]))
        if is_header_text(combo):
            return i  # start row

    return None


def header_words(lines: List[List[Word]], header_idx: int) -> List[Word]:
    """Return words representing header row(s)."""
    if header_idx is None:
        return []
    # if two-row header, include both lines if needed
    ln = lines[header_idx]
    k = vn_key(" ".join(w.text for w in ln))
    if ("stt" in k and "ten" in k and ("don" in k or "thanh" in k) and ("tien" in k or "gia" in k)):
        return sorted(ln, key=lambda w: w.x0)

    if header_idx + 1 < len(lines):
        combo = lines[header_idx] + lines[header_idx + 1]
        return sorted(combo, key=lambda w: w.x0)
    return sorted(ln, key=lambda w: w.x0)


def bbox(words: Sequence[Word]) -> Tuple[float, float]:
    return (min(w.x0 for w in words), max(w.x1 for w in words))


# -------------------------
# Column bounds
# -------------------------


def column_bounds_from_header(header: List[Word], page_width: float) -> Optional[List[float]]:
    """Header-based bounds using phrase bbox. Fallback if header is abbreviated."""
    header = sorted(header, key=lambda w: w.x0)
    keys = [vn_key(w.text) for w in header]

    # Find STT
    stt_idx = next((i for i, k in enumerate(keys) if clean_token(k) == "stt"), None)
    ten_idx = next((i for i, k in enumerate(keys) if clean_token(k) == "ten"), None)
    if stt_idx is None or ten_idx is None:
        return None

    # Find "Đơn vị tính" (or abbreviated "ĐVT")
    unit_span: Optional[Tuple[int, int]] = None

    # Case: DVT token present
    dvt_idx = next((i for i, k in enumerate(keys) if clean_token(k) in {"dvt", "d v t", "dvtinh"}), None)
    if dvt_idx is not None:
        unit_span = (dvt_idx, dvt_idx)
    else:
        # Phrase "Đơn vị tính"
        unit_start = None
        for i, k in enumerate(keys):
            if clean_token(k) == "don":
                look = keys[i : min(len(keys), i + 10)]
                if any(clean_token(x) == "vi" for x in look) and any(clean_token(x) == "tinh" for x in look):
                    unit_start = i
                    break
        if unit_start is not None:
            unit_end = unit_start
            while unit_end < len(keys) and clean_token(keys[unit_end]) != "tinh":
                unit_end += 1
            if unit_end < len(keys):
                unit_span = (unit_start, unit_end)

    # Find "Số lượng" (or "SL")
    qty_span: Optional[Tuple[int, int]] = None
    sl_idx = next((i for i, k in enumerate(keys) if clean_token(k) in {"sl", "so luong", "soluong"}), None)
    if sl_idx is not None:
        qty_span = (sl_idx, sl_idx)
    else:
        qty_start = None
        for i, k in enumerate(keys):
            if clean_token(k) == "so" and i + 1 < len(keys) and clean_token(keys[i + 1]) == "luong":
                qty_start = i
                break
        if qty_start is not None:
            qty_span = (qty_start, qty_start + 1)

    # Find "Đơn giá" (or "ĐG")
    price_span: Optional[Tuple[int, int]] = None
    dg_idx = next((i for i, k in enumerate(keys) if clean_token(k) in {"dg", "dongia"}), None)
    if dg_idx is not None:
        price_span = (dg_idx, dg_idx)
    else:
        gia_idx = next((i for i, k in enumerate(keys) if clean_token(k) == "gia"), None)
        if gia_idx is not None:
            don_idx = None
            for j in range(gia_idx - 1, max(-1, gia_idx - 10), -1):
                if clean_token(keys[j]) == "don":
                    don_idx = j
                    break
            price_span = (don_idx if don_idx is not None else gia_idx, gia_idx)

    # Find "Thành tiền" (or "TT")
    amount_span: Optional[Tuple[int, int]] = None
    tt_idx = next((i for i, k in enumerate(keys) if clean_token(k) in {"tt", "thanhtien"}), None)
    if tt_idx is not None:
        amount_span = (tt_idx, tt_idx)
    else:
        thanh_idx = next((i for i, k in enumerate(keys) if clean_token(k) == "thanh"), None)
        if thanh_idx is not None:
            amount_span = (thanh_idx, thanh_idx + 1 if thanh_idx + 1 < len(keys) else thanh_idx)

    if unit_span is None or qty_span is None or price_span is None or amount_span is None:
        return None

    stt_words = [header[stt_idx]]
    unit_words = header[unit_span[0] : unit_span[1] + 1]
    qty_words = header[qty_span[0] : qty_span[1] + 1]
    price_words = header[price_span[0] : price_span[1] + 1]
    amount_words = header[amount_span[0] : amount_span[1] + 1]

    # Name is between 'Tên' and start of unit
    name_words = header[ten_idx : unit_span[0]]
    if not name_words:
        # if weird ordering, take between 'Tên' and 'SL' etc
        name_words = header[ten_idx : qty_span[0]]
    if not name_words:
        return None

    groups = [stt_words, name_words, unit_words, qty_words, price_words, amount_words]

    spans = [bbox(g) for g in groups]
    # IMPORTANT: do NOT set left/right by header; keep full page to avoid "lọt" STT
    left = 0.0
    right = float(page_width)

    bounds = [left]
    for i in range(5):
        bounds.append((spans[i][1] + spans[i + 1][0]) / 2.0)
    bounds.append(right)

    if any(bounds[i] >= bounds[i + 1] for i in range(len(bounds) - 1)):
        return None
    return bounds


def cluster_positions(xs: Sequence[float], tol: float = 1.5) -> List[float]:
    xs = sorted(float(x) for x in xs)
    if not xs:
        return []
    clusters = [[xs[0]]]
    for x in xs[1:]:
        if abs(x - clusters[-1][-1]) <= tol:
            clusters[-1].append(x)
        else:
            clusters.append([x])
    return [sum(c) / len(c) for c in clusters]


def column_bounds_from_table_rects(page, y_min: float, y_max: float, page_width: float) -> Optional[List[float]]:
    xs: List[float] = []
    for r in getattr(page, "rects", []) or []:
        w = abs(r.get("x1", 0.0) - r.get("x0", 0.0))
        h = abs(r.get("bottom", 0.0) - r.get("top", 0.0))
        top = float(r.get("top", 0.0))
        if not (y_min <= top <= y_max):
            continue
        if h < 2.0 and w > 30.0:
            xs.append(float(r.get("x0", 0.0)))
            xs.append(float(r.get("x1", 0.0)))

    clustered = cluster_positions(xs, tol=1.2)
    clustered = [x for x in clustered if 0.0 <= x <= page_width + 1]
    clustered = sorted(cluster_positions(clustered, tol=1.5))
    if len(clustered) < 7:
        return None

    interior = clustered[1:-1]
    if len(interior) > 5:
        # take percentiles instead of uniform sample (robust to extra rect noise)
        picks = [0.10, 0.32, 0.52, 0.72, 0.90]
        sel = []
        for p in picks:
            idx = int(round(p * (len(interior) - 1)))
            sel.append(interior[idx])
        interior = sel

    if len(interior) != 5:
        return None

    b1, b2, b3, b4, b5 = interior
    bounds = [0.0, b1, b2, b3, b4, b5, float(page_width)]
    if any(bounds[i] >= bounds[i + 1] for i in range(len(bounds) - 1)):
        return None
    return bounds


def infer_first_boundary_from_body(lines: List[List[Word]], header_idx: int, end_idx: int) -> Optional[float]:
    """Dựa trên vị trí STT và từ đầu tiên của tên hàng ở thân bảng."""
    vals: List[float] = []
    window = lines[header_idx + 1 : min(len(lines), header_idx + 1 + 40, end_idx)]
    for ln in window:
        ws = sorted(ln, key=lambda w: w.x0)
        if len(ws) < 2:
            continue
        first = ws[0]
        if not re.fullmatch(r"\d{1,3}", first.text.strip()):
            continue
        nxt = next((w for w in ws[1:] if w.text.strip()), None)
        if nxt is None:
            continue
        gap = nxt.x0 - first.x1
        if gap <= 1.0 or gap > 70.0:
            continue
        vals.append((first.x1 + nxt.x0) / 2.0)

    if not vals:
        return None

    vals = sorted(vals)
    med = median(vals)
    if len(vals) >= 5:
        lo = vals[len(vals) // 5]
        hi = vals[min(len(vals) - 1, int(len(vals) * 4 / 5))]
        filtered = [v for v in vals if lo <= v <= hi]
        if filtered:
            med = median(filtered)
    return med


def assign_line_to_cols(line: List[Word], bounds: List[float]) -> List[str]:
    cols = [[] for _ in range(6)]
    for w in line:
        idx = None
        for i in range(6):
            if bounds[i] <= w.xc < bounds[i + 1]:
                idx = i
                break
        if idx is None:
            idx = 0 if w.xc < bounds[0] else 5
        cols[idx].append(w)

    out: List[str] = []
    for cw in cols:
        cw_sorted = sorted(cw, key=lambda ww: ww.x0)
        out.append(pretty_space(re.sub(r"\s+", " ", " ".join(w.text for w in cw_sorted)).strip()))
    return out


def score_bounds(lines: List[List[Word]], bounds: List[float], header_idx: int, end_idx: int) -> Tuple[int, int]:
    """Return (new_item_count, stt_dirty_count) on a sample window."""
    new_items = 0
    dirty = 0
    probe = lines[header_idx + 1 : min(end_idx, header_idx + 1 + 40)]
    for ln in probe:
        cols = assign_line_to_cols(ln, bounds)
        stt = (cols[0] or "").strip()
        if re.fullmatch(r"\d+", stt):
            new_items += 1
        if stt and re.search(rf"[{VN_LETTERS}]", stt):
            dirty += 1
    return new_items, dirty


def choose_bounds(page, lines: List[List[Word]], header_idx: int, end_idx: int) -> List[float]:
    page_w = float(page.width)
    header = header_words(lines, header_idx)

    hb = column_bounds_from_header(header, page_w)

    header_top = min(w.top for w in header) if header else 0.0
    y_max = float(page.height)
    for ln in lines[header_idx + 1 :]:
        t = vn_key(" ".join(w.text for w in ln))
        if any(tr in t for tr in TOTAL_TRIGGERS):
            y_max = min(y_max, min(w.top for w in ln) + 5)
            break
    rb = column_bounds_from_table_rects(page, header_top - 5, y_max, page_w)

    body_b1 = infer_first_boundary_from_body(lines, header_idx, end_idx)

    candidates: List[List[float]] = []
    for b in [hb, rb]:
        if b is None:
            continue
        candidates.append(b)
        if body_b1 is not None:
            adj = b[:]
            limit = min(adj[1], adj[2] - 12.0)
            b1 = min(body_b1, limit)
            b1 = max(adj[0] + 5.0, b1)
            if b1 < adj[2] - 4.0:
                adj[1] = b1
                candidates.append(adj)

    if not candidates:
        return [0.0, 65.0, 280.0, 350.0, 405.0, 475.0, page_w]

    # pick the one that yields more new items and fewer dirty STT
    best = candidates[0]
    best_score = (-1, 10**9)
    for b in candidates:
        if any(b[i] >= b[i + 1] for i in range(len(b) - 1)):
            continue
        ni, dirty = score_bounds(lines, b, header_idx, end_idx)
        score = (ni, -dirty)
        if score > best_score:
            best_score = score
            best = b
    return best


# -------------------------
# Item heuristics
# -------------------------


def split_unit_from_name(name: str, unit: str) -> Tuple[str, str]:
    name = (name or "").strip()
    unit = (unit or "").strip()
    if unit:
        return name, unit
    toks = name.split()
    if not toks:
        return name, unit
    first = clean_token(toks[0])
    last = clean_token(toks[-1])
    if first in UNIT_TOKENS and len(toks) >= 2:
        return " ".join(toks[1:]).strip(), toks[0]
    if last in UNIT_TOKENS and len(toks) >= 2:
        return " ".join(toks[:-1]).strip(), toks[-1]
    return name, unit


def parse_tail_from_tokens(tokens: List[str]) -> Optional[Tuple[str, str, str, str, List[str]]]:
    """Parse tail pattern: <name...> <unit> <qty> <price> <amount>
    Returns (unit, qty, price, amount, name_tokens)
    """
    if len(tokens) < 4:
        return None

    # find last three numberish tokens
    num_idx = [i for i, t in enumerate(tokens) if is_numberish(t)]
    if len(num_idx) < 3:
        return None
    # take last 3
    i_qty, i_price, i_amount = num_idx[-3], num_idx[-2], num_idx[-1]
    if not (i_qty < i_price < i_amount):
        return None

    qty, price, amount = tokens[i_qty], tokens[i_price], tokens[i_amount]

    # unit should be just before qty, or within 2 tokens before qty
    unit_pos = None
    for j in range(max(0, i_qty - 3), i_qty):
        if clean_token(tokens[j]) in UNIT_TOKENS:
            unit_pos = j
    if unit_pos is None:
        return None
    unit = tokens[unit_pos]
    name_tokens = tokens[:unit_pos]

    # sanity: name shouldn't be empty
    if not name_tokens:
        return None

    return unit, qty, price, amount, name_tokens


def detect_stt_from_text(txt: str) -> Optional[Tuple[str, str]]:
    """Return (stt, rest_text) from a raw line."""
    if not txt:
        return None
    m = re.match(r"^\s*(\d{1,3})\s*[\.)-]?\s+(.*)$", txt)
    if not m:
        return None
    return m.group(1), m.group(2).strip()


def looks_like_tail_only(txt: str) -> bool:
    """A line that likely contains unit+qty+price+amount without STT."""
    parts = txt.split()
    if len(parts) < 4:
        return False
    # starts with unit token
    if clean_token(parts[0]) in UNIT_TOKENS:
        # and has >=2 numbers later
        return sum(1 for p in parts[1:] if is_numberish(p)) >= 2
    # or ends with 3 numbers
    num_count = sum(1 for p in parts if is_numberish(p))
    return num_count >= 3


def merge_into_last(items: List[List[str]], name: str, unit: str, qty: str, price: str, amount: str, raw_txt: str) -> None:
    if not items:
        return
    last = items[-1]

    numeric_cue = any(is_numberish(x) for x in [qty, price, amount])
    has_structured = bool(unit.strip()) or numeric_cue or looks_like_tail_only(raw_txt)

    if not has_structured:
        if raw_txt:
            last[1] = (last[1] + " " + raw_txt).strip() if last[1] else raw_txt
        return

    # If cols are messy, try token-parse on raw_txt
    if (not unit.strip() or not numeric_cue) and raw_txt:
        tokens = raw_txt.split()
        tail = parse_tail_from_tokens(tokens)
        if tail:
            unit, qty, price, amount, _ = tail

    # Split unit from name if unit col empty
    name, unit = split_unit_from_name(name, unit)

    if unit and not last[2]:
        last[2] = unit
    if qty and not last[3]:
        last[3] = qty
    if price and not last[4]:
        last[4] = price
    if amount and not last[5]:
        last[5] = amount

    if name:
        last[1] = (last[1] + " " + name).strip() if last[1] else name


# -------------------------
# Main PDF parse
# -------------------------


def parse_pdf(pdf_path: Path, debug_dir: Optional[Path] = None) -> Dict:
    data: Dict = {"meta_lines": [], "items": [], "totals": [], "debug": {"version": __VERSION__}}

    with pdfplumber.open(str(pdf_path)) as pdf:
        pages = pdf.pages
        if not pages:
            return data

        data["debug"]["pages"] = len(pages)
        data["debug"]["pdfplumber"] = getattr(pdfplumber, "__version__", "?")

        # Extract lines of first page for meta
        p0 = pages[0]
        words0 = extract_words_safe(p0)
        data["debug"]["page0_words"] = len(words0)

        lines0 = group_words_to_lines(words0, y_tol=2.6)
        text0 = [tidy_meta_line(re.sub(r"\s+", " ", " ".join(w.text for w in ln)).strip()) for ln in lines0]

        # Find header and bounds on any page (retry different y_tol)
        bounds = None
        header_page_idx = None
        header_idx = None

        for p_idx, p in enumerate(pages):
            words = extract_words_safe(p)
            data["debug"][f"page{p_idx}_words"] = len(words)
            if not words:
                continue

            found = False
            for y_tol in (2.2, 2.6, 3.0, 3.5):
                lines = group_words_to_lines(words, y_tol=y_tol)
                hidx = find_header_idx(lines)
                if hidx is None:
                    continue

                # determine end of table band (before totals)
                eidx = len(lines)
                for j in range(hidx + 1, len(lines)):
                    if any(tr in vn_key(" ".join(w.text for w in lines[j])) for tr in TOTAL_TRIGGERS):
                        eidx = j
                        break

                bounds = choose_bounds(p, lines, hidx, eidx)
                header_page_idx = p_idx
                header_idx = hidx
                data["debug"]["header_on_page"] = p_idx
                data["debug"]["y_tol"] = y_tol
                data["debug"]["bounds"] = bounds

                # meta lines: if header on page0, cut meta at header index
                if p_idx == 0:
                    # recompute lines0 with same y_tol for consistent index
                    lines0x = group_words_to_lines(words0, y_tol=y_tol)
                    h0 = find_header_idx(lines0x)
                    meta_cut = min(len(text0), 25)
                    if h0 is not None:
                        meta_cut = h0
                    data["meta_lines"] = [t for t in text0[:meta_cut] if t]
                else:
                    data["meta_lines"] = [t for t in text0[:25] if t]

                found = True
                break

            if found:
                break

        if bounds is None:
            # Can't find header -> output just meta
            data["meta_lines"] = [t for t in text0[:25] if t]
            if debug_dir:
                dbg = debug_dir / (pdf_path.stem + ".debug.txt")
                dbg.write_text("NO_HEADER_FOUND\n" + "\n".join(data["meta_lines"][:30]), encoding="utf-8")
            return data

        # Parse items across pages
        items: List[List[str]] = []

        for p_idx, p in enumerate(pages):
            words = extract_words_safe(p)
            if not words:
                continue

            # use the same y_tol we used for header
            y_tol = float(data["debug"].get("y_tol", 2.6))
            lines = group_words_to_lines(words, y_tol=y_tol)

            hidx = find_header_idx(lines)
            if hidx is None:
                continue

            eidx = len(lines)
            for j in range(hidx + 1, len(lines)):
                if any(tr in vn_key(" ".join(w.text for w in lines[j])) for tr in TOTAL_TRIGGERS):
                    eidx = j
                    break

            pending_prefix: List[str] = []

            for ln in lines[hidx + 1 : eidx]:
                raw_txt = pretty_space(re.sub(r"\s+", " ", " ".join(w.text for w in ln)).strip())
                if not raw_txt:
                    continue
                if re.search(r"\bTrang\s+\d+/\d+\b", raw_txt, flags=re.I):
                    continue

                cols = assign_line_to_cols(ln, bounds)
                cols = (cols + [""] * 6)[:6]
                stt_c, name_c, unit_c, qty_c, price_c, amount_c = [c.strip() for c in cols]

                # Detect STT robustly
                stt = stt_c if re.fullmatch(r"\d+", stt_c) else ""
                rest_text = raw_txt
                if not stt:
                    m = detect_stt_from_text(raw_txt)
                    if m:
                        stt, rest_text = m

                # Build a token list for fallback parsing (without STT)
                tokens = rest_text.split()

                # Determine if this line can start a new item
                if stt:
                    if pending_prefix:
                        prefix = " ".join(pending_prefix).strip()
                        if prefix:
                            name_c = (prefix + " " + name_c).strip()
                        pending_prefix.clear()
                    if tokens and tokens[0] == stt:
                        tokens = tokens[1:]
                    # Try to parse tail from either columns or tokens
                    name, unit = name_c, unit_c
                    qty, price, amount = qty_c, price_c, amount_c

                    # if name seems empty or columns messy, parse from tokens
                    tail = parse_tail_from_tokens(tokens)
                    if tail:
                        u2, q2, p2, a2, name_toks = tail
                        # If column parse failed to capture, fill them
                        if not unit:
                            unit = u2
                        if not qty:
                            qty = q2
                        if not price:
                            price = p2
                        if not amount:
                            amount = a2
                        if not name:
                            name = " ".join(name_toks).strip()

                    name, unit = split_unit_from_name(name, unit)
                    items.append([stt, name, unit, qty, price, amount])
                    continue

                # Not a new item -> merge cases
                numeric_cue = any(is_numberish(x) for x in [qty_c, price_c, amount_c])
                unit_cue = bool(clean_token(unit_c) in UNIT_TOKENS)

                if items and (numeric_cue or unit_cue or looks_like_tail_only(raw_txt)):
                    if pending_prefix:
                        raw_txt = " ".join(pending_prefix + [raw_txt]).strip()
                        pending_prefix.clear()
                    merge_into_last(items, name_c, unit_c, qty_c, price_c, amount_c, raw_txt)
                elif items:
                    # Dòng chữ lẻ, không số liệu -> nếu rất ngắn, coi là tiếp tục item trước
                    if len(raw_txt.split()) <= 4 and len(raw_txt) <= 40:
                        merge_into_last(items, "", "", "", "", "", raw_txt)
                    else:
                        pending_prefix.append(raw_txt)
                else:
                    pending_prefix.append(raw_txt)

            if pending_prefix and items:
                tail = " ".join(pending_prefix).strip()
                if tail:
                    merge_into_last(items, "", "", "", "", "", tail)

        data["items"] = items

        # Totals: scan all pages, prefer last
        totals: List[str] = []
        for p in pages[-2:] if len(pages) >= 2 else pages:
            w = extract_words_safe(p)
            for ln in group_words_to_lines(w, y_tol=2.6):
                txt = pretty_space(re.sub(r"\s+", " ", " ".join(x.text for x in ln)).strip())
                k = vn_key(txt)
                if any(tr in k for tr in TOTAL_TRIGGERS):
                    totals.append(txt)
        data["totals"] = totals

    # Debug file if needed
    if debug_dir:
        dbg = debug_dir / (pdf_path.stem + ".debug.txt")
        if len(data.get("items", [])) == 0:
            # write always when 0 item
            dbg.write_text(
                "\n".join([
                    f"version={__VERSION__}",
                    f"pdfplumber={data['debug'].get('pdfplumber')}",
                    f"pages={data['debug'].get('pages')}",
                    f"header_on_page={data['debug'].get('header_on_page')}",
                    f"y_tol={data['debug'].get('y_tol')}",
                    f"bounds={data['debug'].get('bounds')}",
                ]),
                encoding="utf-8",
            )
        else:
            # lightweight: only when user wants
            pass

    return data


# -------------------------
# Excel rendering
# -------------------------


def render_to_xlsx(data: Dict, out_path: Path, sheet_name: str = "HoaDon") -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name

    base_font = Font(name="Times New Roman", size=11)
    title_font = Font(name="Times New Roman", size=14, bold=True)
    italic_font = Font(name="Times New Roman", size=11, italic=True)

    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="top", wrap_text=True)
    align_right = Alignment(horizontal="right", vertical="top", wrap_text=True)

    thin = Side(style="thin", color="000000")
    thin_border = Border(left=thin, right=thin, top=thin, bottom=thin)

    header_fill = PatternFill(fill_type="solid", start_color="F2F2F2", end_color="F2F2F2")

    col_widths = {1: 6, 2: 42, 3: 10, 4: 10, 5: 14, 6: 16}
    for c, w in col_widths.items():
        ws.column_dimensions[chr(ord("A") + c - 1)].width = w

    meta_lines = data.get("meta_lines", [])
    summary_line = build_summary_line(meta_lines)

    # Title
    ws.merge_cells("A1:F1")
    c = ws["A1"]
    c.value = "HÓA ĐƠN BÁN HÀNG"
    c.font = title_font
    c.alignment = align_center

    # meta
    row = 2
    if summary_line:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        cell = ws.cell(row=row, column=1, value=summary_line)
        cell.font = base_font
        cell.alignment = align_left
        row += 2  # blank line after summary
    else:
        row = 3

    for line in meta_lines:
        if not line:
            continue
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        cell = ws.cell(row=row, column=1, value=line)
        cell.font = base_font
        cell.alignment = align_left
        row += 1

    row += 1

    headers = ["STT", "Tên hàng hóa, dịch vụ", "Đơn vị tính", "Số lượng", "Đơn giá", "Thành tiền"]
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=col, value=h)
        cell.font = Font(name="Times New Roman", size=11, bold=True)
        cell.alignment = align_center
        cell.fill = header_fill
        cell.border = thin_border
    row += 1

    for it in data.get("items", []):
        it = (it + [""] * 6)[:6]
        stt, name, unit, qty, price, amount = it
        vals = [stt, name, unit, qty, price, amount]
        for col, v in enumerate(vals, start=1):
            cell = ws.cell(row=row, column=col, value=v if v != "" else None)
            cell.font = base_font
            if col in (1, 3, 4):
                cell.alignment = align_center
            elif col in (5, 6):
                cell.alignment = align_right
            else:
                cell.alignment = align_left
            cell.border = thin_border
        row += 1

    row += 1
    for tline in data.get("totals", [])[:10]:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        cell = ws.cell(row=row, column=1, value=tline)
        cell.font = italic_font
        cell.alignment = align_left
        row += 1

    wb.save(out_path)


# -------------------------
# Batch CLI
# -------------------------


def expand_inputs(inputs: List[str], recursive: bool) -> List[Path]:
    pdfs: List[Path] = []
    for inp in inputs:
        p = Path(inp)
        if p.exists() and p.is_dir():
            pattern = "**/*.pdf" if recursive else "*.pdf"
            pdfs.extend(sorted(p.glob(pattern)))
        else:
            for g in glob.glob(inp):
                gp = Path(g)
                if gp.suffix.lower() == ".pdf":
                    pdfs.append(gp)

    seen = set()
    out: List[Path] = []
    for p in pdfs:
        rp = str(p.resolve())
        if rp not in seen:
            seen.add(rp)
            out.append(p)
    return out


def main(argv: Optional[List[str]] = None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("inputs", nargs="+", help="PDF files / directories / globs")
    ap.add_argument("output", help="Output directory")
    ap.add_argument("--recursive", action="store_true")
    ap.add_argument("--sheet", default="HoaDon")
    ap.add_argument("--skip-existing", action="store_true")
    ap.add_argument("--debug", action="store_true", help="Write debug files for 0-item PDFs")

    args = ap.parse_args(argv)

    out_dir = Path(args.output)
    out_dir.mkdir(parents=True, exist_ok=True)

    pdfs = expand_inputs(args.inputs, args.recursive)
    if not pdfs:
        print("No PDF inputs.", file=sys.stderr)
        return 2

    ok = 0
    for pdf in pdfs:
        out_xlsx = out_dir / (pdf.stem + ".xlsx")
        if args.skip_existing and out_xlsx.exists():
            continue
        try:
            debug_dir = out_dir if args.debug else None
            data = parse_pdf(pdf, debug_dir=debug_dir)
            render_to_xlsx(data, out_xlsx, sheet_name=args.sheet)
            ok += 1
        except Exception as e:
            err = out_dir / (pdf.stem + ".error.txt")
            err.write_text(f"ERROR: {e}\n", encoding="utf-8")
            print(f"ERROR {pdf}: {e}", file=sys.stderr)

    print(f"DONE: {ok} file(s) -> {out_dir} | tool={__VERSION__}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
