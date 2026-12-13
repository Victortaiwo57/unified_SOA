"""LedgerLens: consolidate and reconcile bank statements from many banks into one yearly statement.

    streamlit run app.py

Upload statements (PDF, CSV or Excel) from all your accounts. The app reads each layout, checks
every statement against its own totals and running balance, removes duplicates from overlapping
statements, matches money moved between your own accounts so it is not counted as income or
spending, categorises the rest, and produces a downloadable Excel workbook for the year.
"""
from __future__ import annotations

import io
import re
from collections import defaultdict
from dataclasses import dataclass, field

import numpy as np
import pandas as pd

# ============================================================================ text helpers
AMOUNT_RE = re.compile(r"^[+-]?\s*(?:₦|NGN|N)?\s*\(?[+-]?\d{1,3}(?:,\d{3})*(?:\.\d{1,2})?\)?$|^[+-]?\s*(?:₦|NGN)?\s*\d+(?:\.\d{1,2})$")
STRICT_AMOUNT_RE = re.compile(r"^[+-]?(?:₦|NGN)?\(?\d{1,3}(?:,\d{3})*\.\d{2}\)?$|^[+-]?(?:₦|NGN)?\d+\.\d{2}$")
DATE_TOKEN_RE = re.compile(
    r"^(\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}|\d{4}-\d{2}-\d{2}|\d{1,2}[-\s][A-Za-z]{3}[-\s]\d{2,4})")
LONG_REF_RE = re.compile(r"\d{15,}")
EMPTY_MARKERS = {"", "--", "-", "—", "nan", "none", "null", "n/a"}

BANK_SIGNATURES = [  # (bank, lowercase keywords that appear in the statement's own header/footer)
    ("ProvidusUnityBank", ["providusunitybank", "providus bank", "providus"]),
    ("OPay", ["opay digital", "owealth", "opay"]),
    ("PalmPay", ["palmpay", "cashbox"]),
    ("Sterling Bank", ["sterling bank plc", "onebank"]),
    ("Moniepoint", ["moniepoint"]),
    ("Kuda", ["kuda microfinance", "kuda bank"]),
    ("GTBank", ["guaranty trust", "gtbank", "gtco"]),
    ("Access Bank", ["access bank"]),
    ("Zenith Bank", ["zenith bank"]),
    ("First Bank", ["first bank of nigeria", "firstbank"]),
    ("UBA", ["united bank for africa", "uba plc"]),
    ("Wema Bank", ["wema bank", "alat"]),
    ("Fidelity Bank", ["fidelity bank"]),
    ("FCMB", ["first city monument", "fcmb"]),
    ("Union Bank", ["union bank"]),
    ("Stanbic IBTC", ["stanbic"]),
    ("Ecobank", ["ecobank"]),
    ("Polaris Bank", ["polaris bank"]),
    ("Keystone Bank", ["keystone bank"]),
]


def clean_text(x) -> str:
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return ""
    return re.sub(r"\s+", " ", str(x).replace("\n", " ")).strip()


def parse_amount(x) -> float | None:
    """'5,000.00', '₦1,356.83', '-198.00', '+8000.00', '(250.00)', '--' -> float (sign kept) or None."""
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return None
    if isinstance(x, (int, float, np.integer, np.floating)):
        return float(x)
    s = clean_text(x)
    if s.lower() in EMPTY_MARKERS:
        return None
    s = s.replace("₦", "").replace("NGN", "").replace(" ", "")
    neg = s.startswith("-") or (s.startswith("(") and s.endswith(")")) or s.endswith("DR")
    s = s.strip("+-()").replace("CR", "").replace("DR", "").replace(",", "")
    try:
        v = float(s)
    except ValueError:
        return None
    return -v if neg else v


def has_sign(x) -> bool:
    s = clean_text(x)
    return s.startswith("+") or s.startswith("-")


def infer_dayfirst(values) -> bool:
    """dd/mm vs mm/dd: decided from the data (a first part > 12 means day-first, a second part > 12 means
    month-first); Nigerian banks default to day-first."""
    firsts, seconds = [], []
    for v in values:
        m = re.match(r"^\s*(\d{1,2})[-/.](\d{1,2})[-/.]\d{2,4}", str(v))
        if m:
            firsts.append(int(m.group(1)))
            seconds.append(int(m.group(2)))
    if any(f > 12 for f in firsts):
        return True
    if any(s > 12 for s in seconds):
        return False
    return True


def parse_dates(values) -> pd.Series:
    s = pd.Series([clean_text(v) for v in values], dtype="object")
    dayfirst = infer_dayfirst(s)
    out = pd.to_datetime(s, dayfirst=dayfirst, errors="coerce", format="mixed")
    return out


def norm_header(h) -> str:
    h = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", clean_text(h)).lower()
    h = re.sub(r"\((?:₦|ngn|n)\)", "", h)
    h = re.sub(r"[^a-z ]", " ", h)
    return re.sub(r"\s+", " ", h).strip()


HEADER_SYNONYMS = {
    "date": ["trans date", "transaction date", "txn date", "tran date", "posting date", "post date", "date",
             "trans date time", "transaction time", "date time"],
    "value_date": ["value date", "val date", "value dt"],
    "description": ["description", "narration", "remarks", "transaction detail", "transaction details", "details",
                    "particulars", "narrative", "memo"],
    "debit": ["debit", "debits", "money out", "withdrawal", "withdrawals", "debit amount", "dr", "out", "paid out"],
    "credit": ["credit", "credits", "money in", "deposit", "deposits", "credit amount", "cr", "in", "paid in"],
    "amount": ["amount", "transaction amount", "amt"],
    "balance": ["balance", "balance after", "running balance", "available balance", "bal", "balance after transaction"],
    "reference": ["reference", "transaction reference", "transaction id", "ref", "ref no", "reference number",
                  "session id", "trans ref", "transaction ref", "ref number"],
}


def map_header(cells) -> dict[str, int]:
    """Column index for each known field, from a header row."""
    normed = [norm_header(c) for c in cells]
    mapping = {}
    for field_, words in HEADER_SYNONYMS.items():
        for w in words:  # synonyms are in priority order
            for i, h in enumerate(normed):
                if h and h == w and i not in mapping.values():
                    mapping.setdefault(field_, i)
            if field_ in mapping:
                break
        if field_ not in mapping:
            for i, h in enumerate(normed):
                if h and i not in mapping.values() and any(h.startswith(w + " ") for w in words):
                    mapping[field_] = i
                    break
    return mapping


def header_ok(m: dict) -> bool:
    return "date" in m and "description" in m and (("debit" in m and "credit" in m) or "amount" in m)


# ============================================================================ data model
@dataclass
class Statement:
    file_name: str
    bank: str
    account_number: str
    account_type: str
    account_name: str
    txns: pd.DataFrame
    meta: dict = field(default_factory=dict)  # opening/closing balance, totals, counts, period
    notes: list = field(default_factory=list)

    @property
    def key(self) -> str:
        return f"{self.bank}|{self.account_number}|{self.account_type}"


TXN_COLS = ["date", "description", "debit", "credit", "balance", "reference", "row"]


def rows_to_txns(rows: list[list], header_map: dict | None) -> pd.DataFrame:
    """Turn raw table rows into transactions. Uses the header mapping when the row has the header's
    width; otherwise infers each cell's role from its content (date, signed amount, text, reference)."""
    width = header_map.pop("_width") if header_map and "_width" in header_map else None
    recs = []
    for r in rows:
        cells = [c for c in r]
        rec = {"date_raw": None, "description": "", "debit": None, "credit": None, "balance": None,
               "reference": "", "signed": None}
        if header_map and (width is None or len(cells) == width):
            g = lambda k: cells[header_map[k]] if k in header_map and header_map[k] < len(cells) else None
            rec["date_raw"] = g("date")
            rec["description"] = clean_text(g("description"))
            rec["reference"] = re.sub(r"\s+", "", clean_text(g("reference")))
            if "debit" in header_map:
                d, c = parse_amount(g("debit")), parse_amount(g("credit"))
                rec["debit"] = abs(d) if d else None
                rec["credit"] = abs(c) if c else None
            else:
                a = parse_amount(g("amount"))
                if a is not None:
                    rec["signed"] = a
            rec["balance"] = parse_amount(g("balance"))
        else:
            texts = [clean_text(c) for c in cells]
            date_i = next((i for i, t in enumerate(texts) if DATE_TOKEN_RE.match(t)), None)
            if date_i is None:
                continue
            rec["date_raw"] = texts[date_i]
            amounts = [(i, t) for i, t in enumerate(texts) if i != date_i and STRICT_AMOUNT_RE.match(t.replace(" ", ""))]
            others = [(i, t) for i, t in enumerate(texts) if i != date_i and t and (i, t) not in amounts]
            if amounts:
                first = amounts[0][1]
                rec["signed"] = parse_amount(first) if has_sign(first) else None
                if rec["signed"] is None:
                    rec["debit"] = None
                    rec["_unsigned"] = abs(parse_amount(first))
                if len(amounts) > 1:
                    rec["balance"] = parse_amount(amounts[-1][1])
            refs = [re.sub(r"\s+", "", cells[i] or "") for i, t in others if re.fullmatch(r"[A-Za-z0-9_\-/ ]{6,}", t) and not re.search(r"[a-z]{3,} [a-z]{3,}", t.lower())]
            desc = max((t for _, t in others if re.search(r"[A-Za-z]{3,}", t)), key=len, default="")
            rec["description"] = desc
            rec["reference"] = next((x for x in refs if x != desc.replace(" ", "")), "")
        if rec["signed"] is not None:
            rec["debit"] = -rec["signed"] if rec["signed"] < 0 else None
            rec["credit"] = rec["signed"] if rec["signed"] > 0 else None
        if rec["debit"] is None and rec["credit"] is None and "_unsigned" not in rec:
            continue
        recs.append(rec)
    if not recs:
        return pd.DataFrame(columns=TXN_COLS)
    df = pd.DataFrame(recs)
    df["date"] = parse_dates(df["date_raw"])
    df = df[df["date"].notna()].copy()
    df["row"] = np.arange(len(df))
    if "_unsigned" not in df.columns:
        df["_unsigned"] = np.nan
    return df[TXN_COLS + ["_unsigned"]]


def resolve_directions(df: pd.DataFrame, opening: float | None) -> pd.DataFrame:
    """Rows whose direction is unknown (one unsigned amount) or inconsistent are fixed from the running
    balance: if the balance went up, it was a credit."""
    if df.empty:
        return df
    df = df.copy()
    order = df.sort_values("row")
    prev = opening
    for idx, r in order.iterrows():
        amt = r["debit"] if pd.notna(r["debit"]) else (r["credit"] if pd.notna(r["credit"]) else r.get("_unsigned"))
        if pd.notna(r["balance"]) and prev is not None and pd.notna(amt):
            delta = round(r["balance"] - prev, 2)
            if abs(abs(delta) - amt) < 0.011:
                if delta >= 0:
                    df.at[idx, "credit"], df.at[idx, "debit"] = amt, np.nan
                else:
                    df.at[idx, "debit"], df.at[idx, "credit"] = amt, np.nan
        elif pd.isna(r["debit"]) and pd.isna(r["credit"]) and pd.notna(r.get("_unsigned")):
            df.at[idx, "debit"] = r["_unsigned"]  # best guess, flagged by the balance check if wrong
        if pd.notna(r["balance"]):
            prev = r["balance"]
    return df.drop(columns=["_unsigned"], errors="ignore")


# ============================================================================ metadata
META_PATTERNS = {
    "opening_balance": r"opening\s*bal(?:ance)?\.?\s*[:\-]?\s*(?:₦|NGN)?\s*(-?[\d,]+\.\d{2})",
    "closing_balance": r"closing\s*bal(?:ance)?\.?\s*[:\-]?\s*(?:₦|NGN)?\s*(-?[\d,]+\.\d{2})",
    "total_debit": r"(?:total\s*debit|total\s*money\s*out|total\s*withdrawals?)\s*[:\-]?\s*(?:₦|NGN)?\s*([\d,]+\.\d{2})",
    "total_credit": r"(?:total\s*credit|total\s*money\s*in|total\s*deposits?)\s*[:\-]?\s*(?:₦|NGN)?\s*([\d,]+\.\d{2})",
    "debit_count": r"(?:deb(?:it)?\.?\s*count)\s*[:\-]?\s*(\d+)",
    "credit_count": r"(?:cred(?:it)?\.?\s*count)\s*[:\-]?\s*(\d+)",
    "account_number": r"(?:acc(?:ount)?\.?\s*(?:no|number|num)\.?)\s*[:\-]?\s*(\d[\d ]{8,14}\d)",
    "period": r"(?:period|statement period)\s*[:\-]?\s*([0-9A-Za-z/\- ]{8,30}?\d{4})\s*(?:-|to)\s*([0-9A-Za-z/\- ]{8,30}?\d{4})",
    "start_date": r"start\s*date\s*[:\-]?\s*(\d{1,2}[-/]\d{1,2}[-/]\d{4})",
    "end_date": r"end\s*date\s*[:\-]?\s*(\d{1,2}[-/]\d{1,2}[-/]\d{4})",
    "account_name": r"(?:cust(?:omer)?\.?\s*name|account\s*name)\s*[:\-]?\s*([A-Z][A-Z .'\-]{3,60}?)(?:\s{2,}|\s+(?:START|ADDRESS|ACCOUNT|PHONE|\n)|$)",
    "account_type": r"acc(?:ount)?\.?\s*type\s*[:\-]?\s*([A-Za-z /]{3,30}?)(?:\s{2,}|\s+CLOSING|\s+PERIOD|\n|$)",
}


def extract_meta(text: str) -> dict:
    meta = {}
    for k, pat in META_PATTERNS.items():
        m = re.search(pat, text, flags=re.IGNORECASE)
        if not m:
            continue
        if k in ("opening_balance", "closing_balance", "total_debit", "total_credit"):
            meta[k] = parse_amount(m.group(1))
        elif k in ("debit_count", "credit_count"):
            meta[k] = int(m.group(1))
        elif k == "account_number":
            meta[k] = re.sub(r"\D", "", m.group(1))
        elif k == "period":
            meta["period_start"], meta["period_end"] = m.group(1).strip(), m.group(2).strip()
        elif k == "start_date":
            meta["period_start"] = m.group(1)
        elif k == "end_date":
            meta["period_end"] = m.group(1)
        else:
            meta[k] = clean_text(m.group(1))
    return meta


def detect_bank(text: str, file_name: str = "") -> str:
    t = (text + " " + file_name).lower()
    for bank, words in BANK_SIGNATURES:
        if any(w in t for w in words):
            return bank
    return "Unknown bank"


def detect_bank_from_txns(df: pd.DataFrame) -> str | None:
    """Fallback when the file has no header text (e.g. a bare CSV): look at the outgoing narrations,
    which name the sending app ('OneBank Transfer from …' is Sterling's app)."""
    if df.empty:
        return None
    out = df[df.debit.notna()].description.str.lower()
    for bank, words in BANK_SIGNATURES:
        if len(out) and out.apply(lambda s: any(w in s for w in words)).mean() > 0.4:
            return bank
    return None


# ============================================================================ readers
def read_tabular(df_raw: pd.DataFrame) -> tuple[pd.DataFrame, dict, str]:
    """A sheet or CSV read with header=None: find the header row, parse rows below it; key/value pairs
    above the header (Account Number, Opening Balance, …) become metadata."""
    rows = df_raw.astype(object).where(pd.notna(df_raw), None).values.tolist()
    hdr_i, hmap = None, None
    for i, r in enumerate(rows[:60]):
        m = map_header(r)
        if header_ok(m):
            hdr_i, hmap = i, m
            break
    top_text = "\n".join("  ".join(clean_text(c) for c in r if clean_text(c)) for r in rows[: (hdr_i or 0)])
    meta = extract_meta(top_text)
    # key/value cells (Excel exports often put labels and values in neighbouring cells)
    for r in rows[: (hdr_i or 0)]:
        cells = [clean_text(c) for c in r]
        for j, c in enumerate(cells[:-1]):
            if not c:
                continue
            val = next((v for v in cells[j + 1:] if v), "")
            lk = c.lower().strip(": ")
            if lk in ("opening balance", "closing balance", "total debit", "total credit"):
                meta[lk.replace(" ", "_")] = parse_amount(val)
            elif lk in ("debit count", "credit count"):
                try:
                    meta[lk.replace(" ", "_")] = int(float(val))
                except ValueError:
                    pass
            elif lk == "account number":
                meta["account_number"] = re.sub(r"\D", "", val)
            elif lk == "account name":
                meta["account_name"] = val
            elif lk == "account type":
                meta["account_type"] = val
            elif lk == "period":
                parts = re.split(r"(?<=\d)\s*(?:-|to)\s*(?=\d)", val, maxsplit=1)
                if len(parts) == 2:
                    meta["period_start"], meta["period_end"] = parts[0].strip(), parts[1].strip()
    if hdr_i is None:
        return pd.DataFrame(columns=TXN_COLS), meta, top_text
    body = [r for r in rows[hdr_i + 1:] if any(clean_text(c) for c in r)]
    hmap["_width"] = None
    txns = rows_to_txns(body, hmap)
    return txns, meta, top_text


def read_pdf_tables(pdf) -> tuple[pd.DataFrame, bool]:
    """Statements with real tables (e.g. PalmPay): header on page 1, continuation tables after."""
    all_rows, hmap, width = [], None, None
    for p in pdf.pages:
        for t in p.extract_tables():
            for r in t:
                if hmap is None:
                    m = map_header(r)
                    if header_ok(m):
                        hmap, width = m, len(r)
                        continue
                    continue
                if header_ok(map_header(r)):
                    continue  # repeated header
                all_rows.append(r)
    if hmap is None or not all_rows:
        return pd.DataFrame(columns=TXN_COLS), False
    hmap["_width"] = width
    return rows_to_txns(all_rows, hmap), True


def read_pdf_text(pdf) -> pd.DataFrame:
    """Text-only statements (e.g. ProvidusUnityBank): rebuild rows from word positions. A row is anchored
    by a date at the left; description lines above and below it attach to the nearest anchor; amounts are
    assigned to the debit/credit/balance column whose header is closest."""
    cols, date_x, desc_x = None, None, None
    stream, y_base, line_gap = [], 0.0, 9.0
    stop = False
    for p in pdf.pages:
        if stop:
            break
        words = p.extract_words(x_tolerance=1.5, y_tolerance=2, keep_blank_chars=False)
        lines = []
        for w in sorted(words, key=lambda w: (round(w["top"]), w["x0"])):
            if lines and abs(lines[-1]["top"] - w["top"]) <= 3:
                lines[-1]["words"].append(w)
            else:
                lines.append({"top": w["top"], "words": [w]})
        page_lines = []
        for ln in lines:
            ws = sorted(ln["words"], key=lambda w: w["x0"])
            text = " ".join(w["text"] for w in ws)
            low = text.lower()
            is_header = ("date" in low and (("debit" in low and "credit" in low) or ("withdraw" in low and "deposit" in low)))
            if is_header:
                cols = {}
                for w in ws:
                    t = w["text"].lower()
                    cx = (w["x0"] + w["x1"]) / 2
                    if t.startswith("debit") or t.startswith("withdraw"):
                        cols["debit"] = cx
                    elif t.startswith("credit") or t.startswith("deposit") or t.startswith("lodgement"):
                        cols["credit"] = cx
                    elif t.startswith("balance"):
                        cols["balance"] = cx
                    elif t in ("remarks", "narration", "description", "details", "particulars"):
                        desc_x = w["x0"]
                date_x = ws[0]["x0"]
                page_lines = []  # everything above the header is the statement's title block
                continue
            if cols is None:
                continue
            if re.match(r"^(total (debit|credit)|deb\. count|disclaimer|closing balance|opening balance)", low):
                stop = True
                break
            if re.fullmatch(r"\d{1,3}", text.strip()) or re.match(r"^page \d+", low):
                continue  # page numbers
            page_lines.append({"top": ln["top"], "words": ws, "text": text})
        if page_lines:
            off = y_base - page_lines[0]["top"] + (line_gap if stream else 0)
            for ln in page_lines:
                ln["y"] = ln["top"] + off
            stream.extend(page_lines)
            y_base = stream[-1]["y"]
    if not cols or not stream:
        return pd.DataFrame(columns=TXN_COLS)

    anchors, frags = [], []
    for ln in stream:
        first = ln["words"][0]
        if DATE_TOKEN_RE.match(first["text"]) and first["x0"] <= (date_x or 0) + 25:
            anchors.append(ln)
        else:
            frags.append(ln)
    recs = []
    for a in anchors:
        ws = a["words"]
        date_tokens = [w for w in ws[:2] if DATE_TOKEN_RE.match(w["text"])]
        amounts = [w for w in ws if STRICT_AMOUNT_RE.match(w["text"]) and w["x0"] > (desc_x or 0) + 40]
        desc_words = [w for w in ws if w not in date_tokens and w not in amounts]
        rec = {"date_raw": date_tokens[0]["text"], "debit": None, "credit": None, "balance": None,
               "parts": [(a["y"], " ".join(w["text"] for w in desc_words))], "y": a["y"]}
        for w in amounts:
            cx = (w["x0"] + w["x1"]) / 2
            col = min(cols, key=lambda k: abs(cols[k] - cx))
            rec[col] = abs(parse_amount(w["text"]))
        recs.append(rec)
    for f in frags:
        best = min(range(len(recs)), key=lambda i: (abs(recs[i]["y"] - f["y"]), -recs[i]["y"]), default=None)
        if best is not None:
            recs[best]["parts"].append((f["y"], f["text"]))
    out = []
    for i, r in enumerate(recs):
        desc = " ".join(t for _, t in sorted(r["parts"]))
        ref_m = re.search(r"/(\d{15,})", desc) or LONG_REF_RE.search(desc)
        out.append({"date_raw": r["date_raw"], "description": clean_text(desc), "debit": r["debit"],
                    "credit": r["credit"], "balance": r["balance"], "reference": ref_m.group(1) if ref_m else "",
                    "row": i})
    df = pd.DataFrame(out)
    df["date"] = parse_dates(df["date_raw"])
    return df[df.date.notna()][TXN_COLS]


def read_statement(file_name: str, data: bytes) -> list[Statement]:
    """Parse one uploaded file into one or more account statements (an Excel file can hold several)."""
    name = file_name.lower()
    out: list[Statement] = []
    if name.endswith(".pdf"):
        import pdfplumber

        with pdfplumber.open(io.BytesIO(data)) as pdf:
            first = pdf.pages[0].extract_text() or ""
            last = pdf.pages[-1].extract_text() or "" if len(pdf.pages) > 1 else ""
            meta = extract_meta(first + "\n" + last)
            txns, _ = read_pdf_tables(pdf)
            if txns.empty:
                txns = read_pdf_text(pdf)
            bank = detect_bank(first + "\n" + last, file_name)
        txns = resolve_directions(txns, meta.get("opening_balance"))
        out.append(Statement(file_name, bank, meta.get("account_number", ""), meta.get("account_type", "") or "Account",
                             meta.get("account_name", "") or "", txns, meta))
    elif name.endswith((".xlsx", ".xls")):
        sheets = pd.read_excel(io.BytesIO(data), sheet_name=None, header=None, dtype=object)
        file_bank = "Unknown bank"
        for sheet, raw in sheets.items():
            txns, meta, top = read_tabular(raw)
            if txns.empty:
                continue
            txns = resolve_directions(txns, meta.get("opening_balance"))
            bank = detect_bank(top + " " + sheet, file_name)
            if bank == "Unknown bank":
                bank = detect_bank_from_txns(txns) or file_bank
            if bank == "Unknown bank":
                all_desc = " ".join(txns.description.astype(str)).lower()
                bank = detect_bank(all_desc, file_name)
            file_bank = bank if bank != "Unknown bank" else file_bank
            acct_type = meta.get("account_type") or str(sheet).replace("Transactions", "").strip()
            out.append(Statement(file_name, bank, meta.get("account_number", ""), acct_type,
                                 meta.get("account_name", ""), txns, meta))
        for st_ in out:
            if st_.bank == "Unknown bank" and file_bank != "Unknown bank":
                st_.bank = file_bank
    elif name.endswith((".csv", ".txt")):
        raw = pd.read_csv(io.BytesIO(data), header=None, dtype=object, sep=None, engine="python")
        txns, meta, top = read_tabular(raw)
        txns = resolve_directions(txns, meta.get("opening_balance"))
        bank = detect_bank(top, "")
        if bank == "Unknown bank":
            bank = detect_bank_from_txns(txns) or bank
        masked = re.search(r"\d{3,}[xX*]{2,}", file_name)
        acct = meta.get("account_number") or (masked.group(0) if masked else file_name.rsplit(".", 1)[0])
        out.append(Statement(file_name, bank, acct, meta.get("account_type", "") or "Account",
                             meta.get("account_name", ""), txns, meta))
    for s in out:
        if not s.txns.empty:
            s.txns["reference"] = s.txns["reference"].fillna("").astype(str)
            sess = s.txns["description"].str.extract(r"(\d{20,})", expand=False).fillna("")
            s.txns["session_id"] = np.where(s.txns["reference"].str.fullmatch(r"\d{20,}"), s.txns["reference"], sess)
            s.txns.loc[s.txns["reference"] == "", "reference"] = sess
        if s.txns.empty:
            s.notes.append("No transactions could be read from this file.")
        # opening balance from the first row when the file does not state it
        if "opening_balance" not in s.meta and not s.txns.empty and s.txns.balance.notna().any():
            first = s.txns.sort_values("row").iloc[0]
            if pd.notna(first.balance):
                s.meta["opening_balance_derived"] = round(
                    first.balance - (first.credit if pd.notna(first.credit) else 0) + (first.debit if pd.notna(first.debit) else 0), 2)
    return out


# ============================================================================ reconciliation engine
CHARGE_RE = re.compile(
    r"^\s*(commission|vat|stamp duty|misc\.? sms|sms)\b|stamp duty|sms (alert|notification)|notification charge|"
    r"alert charge|maintenance (fee|charge)|\bemtl\b|transfer (fee|charge)|\bcot\b|card (maintenance|issuance)|"
    r"\bcharges?\b|\bchg\b|\bcomm\b|electronic money transfer levy",
    re.IGNORECASE)
CATEGORY_RULES = [
    ("Interest income", re.compile(r"\binterest\b", re.I)),
    ("Airtime & data", re.compile(r"\b(airtime|data bundle|data purchase|top ?up|recharge|mtn|glo|airtel|9mobile)\b", re.I)),
    ("Bills & utilities", re.compile(r"\b(electricity|electric|prepaid|token|bill|bills|dstv|gotv|startimes|ikedc|ekedc|aedc|ibedc|phed|kwh|cable|water bill|internet|spectranet|showmax|netflix)\b", re.I)),
    ("Card & POS", re.compile(r"\b(pos|card purchase|web purchase|merchant|paystack|flutterwave)\b", re.I)),
    ("Cash withdrawal", re.compile(r"\b(atm|cash withdrawal)\b", re.I)),
    ("Loans & repayments", re.compile(r"\b(loan|repayment|debt)\b", re.I)),
]
POCKET_RE = re.compile(r"auto-?\s?save|spend\s*&\s*save|cashbox|owealth|safebox|target savings|fixed deposit|piggy|savings pocket", re.I)
TRANSFER_RE = re.compile(r"transfer|received from|send to|sent to|\bnip\b|\btrf\b|\bfrom\b|\bto\b", re.I)
INTERNAL_CATS = {"Internal transfer", "Own savings pocket", "Own account (other side not uploaded)"}
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def owner_tokens(names: list[str]) -> list[set]:
    return [set(t for t in re.findall(r"[a-z]{2,}", n.lower())) for n in names if n and n.strip()]


def counterparty_text(desc: str, is_debit: bool) -> str:
    """The part of a narration that names the other party: after the last 'to' for money out; between
    'from' and the next ' to ' for money in."""
    d = desc or ""
    if is_debit:
        parts = re.split(r"\b(?:to|send to|sent to)\b\s*:?", d, flags=re.I)
        return parts[-1] if len(parts) > 1 else d
    m = re.search(r"\b(?:from|received from)\b\s*:?(.*)", d, flags=re.I)
    if not m:
        return d
    return re.split(r"\s\bto\b\s", m.group(1), maxsplit=1, flags=re.I)[0]


def is_self(desc: str, is_debit: bool, owners: list[set]) -> bool:
    words = set(re.findall(r"[a-z]{2,}", counterparty_text(desc, is_debit).lower()))
    for toks in owners:
        need = min(2, len(toks))
        if need and len(toks & words) >= need:
            return True
    return False


BANK_WORDS_RE = re.compile(
    r"(?i)\b(gtbank|gtco|opay|palmpay|moniepoint|monie point|sterling bank|sterling|first bank of nigeria|first bank|"
    r"access bank|zenith bank|zenith|wema bank|wema|kuda|providus|uba|fidelity|fcmb|union bank|ecobank|polaris|keystone|"
    r"stanbic|digital services limited|digital services|plc|ltd|limited|mob|nip|transfer|outward|inward|mobile|trf|"
    r"\(n\)|\(h\))\b")


def counterparty_name(desc: str, is_debit: bool) -> str:
    """Best-effort name of the other party, for 'top payees' and the export."""
    t = counterparty_text(desc, is_debit)
    t = re.split(r"\./|/0\d{10,}|\d{10,}", t)[0]
    for part in re.split(r"[|/]", t):
        name = re.sub(r"[^A-Za-z .'-]", " ", BANK_WORDS_RE.sub(" ", part))
        name = re.sub(r"\s+", " ", name).strip(" .-'")
        if len(name) >= 3 and len(re.findall(r"[A-Za-z]{2,}", name)) >= 1:
            return name.title()[:40]
    return ""


def consolidate(statements: list[Statement], labels: dict[str, str]) -> tuple[pd.DataFrame, int]:
    """All statements in one table, with exact duplicates from overlapping statements of the same account
    removed (a row is a duplicate when the same account already has it from an earlier file)."""
    frames = []
    for s in statements:
        if s.txns.empty:
            continue
        t = s.txns.copy()
        t["account_key"] = s.key
        t["account"] = labels.get(s.key, s.key)
        t["bank"] = s.bank
        t["source_file"] = s.file_name
        frames.append(t)
    if not frames:
        return pd.DataFrame(), 0
    tx = pd.concat(frames, ignore_index=True)
    tx["debit"] = pd.to_numeric(tx["debit"], errors="coerce")
    tx["credit"] = pd.to_numeric(tx["credit"], errors="coerce")
    tx["balance"] = pd.to_numeric(tx["balance"], errors="coerce")
    tx["session_id"] = tx.get("session_id", "").fillna("")
    key = ["account_key", "date", "debit", "credit", "reference", "description"]
    first_file = tx.groupby(key, dropna=False)["source_file"].transform("first")
    dup = tx.duplicated(key, keep="first") & (tx["source_file"] != first_file)
    removed = int(dup.sum())
    tx = tx[~dup].copy()
    tx = tx.sort_values(["date", "account", "row"]).reset_index(drop=True)
    tx["uid"] = [f"T{i + 1:05d}" for i in range(len(tx))]
    return tx, removed


def match_transfers(tx: pd.DataFrame, owners: list[set], window_days: int = 3) -> pd.DataFrame:
    """Pair a debit in one of your accounts with a credit of the same amount in another, within the window.
    Evidence: a shared bank session ID or reference (High), or your own name as the counterparty / an in-app
    savings move on the same day (Medium). Each transaction is used at most once; best evidence wins."""
    if tx.empty:
        return pd.DataFrame()
    deb = tx[tx.debit.notna() & (tx.debit > 0)]
    cre = tx[tx.credit.notna() & (tx.credit > 0)]
    by_amt = defaultdict(list)
    for i, r in cre.iterrows():
        by_amt[round(r.credit, 2)].append(i)
    cands = []
    win = pd.Timedelta(days=window_days)
    for i, d in deb.iterrows():
        for j in by_amt.get(round(d.debit, 2), []):
            c = tx.loc[j]
            if c.account_key == d.account_key:
                continue
            gap = abs(c.date - d.date)
            if gap > win:
                continue
            score, ev = 0, []
            ds, cs = str(d.session_id or ""), str(c.session_id or "")
            if ds and ds == cs:
                score, ev = 100, ["same bank session ID"]
            elif d.reference and len(str(d.reference)) >= 8 and str(d.reference) == str(c.reference):
                score, ev = 100, ["same transaction reference"]
            elif (ds and ds in str(c.description)) or (cs and cs in str(d.description)):
                score, ev = 100, ["session ID appears in both narrations"]
            self_d, self_c = is_self(d.description, True, owners), is_self(c.description, False, owners)
            if self_d or self_c:
                score += 40
                ev.append("your name is the counterparty")
            if POCKET_RE.search(str(d.description)) and POCKET_RE.search(str(c.description)) and d.bank == c.bank:
                score += 40
                ev.append("in-app savings move")
            if CHARGE_RE.search(str(d.description)) or CHARGE_RE.search(str(c.description)):
                continue
            score -= gap / pd.Timedelta(days=1) * 5
            if score >= 30:
                cands.append((score, gap, i, j, ", ".join(ev)))
    cands.sort(key=lambda x: (-x[0], x[1]))
    used, pairs = set(), []
    for score, gap, i, j, ev in cands:
        if i in used or j in used:
            continue
        used |= {i, j}
        d, c = tx.loc[i], tx.loc[j]
        pairs.append({"match_id": f"M{len(pairs) + 1:04d}", "out_uid": d.uid, "in_uid": c.uid,
                      "date_out": d.date, "date_in": c.date, "from_account": d.account, "to_account": c.account,
                      "amount": d.debit, "confidence": "High" if score >= 95 else "Medium", "evidence": ev,
                      "days_apart": round(gap / pd.Timedelta(days=1), 2),
                      "out_description": d.description, "in_description": c.description})
    return pd.DataFrame(pairs)


def categorise(tx: pd.DataFrame, pairs: pd.DataFrame, owners: list[set], overrides: dict | None = None) -> pd.DataFrame:
    tx = tx.copy()
    tx["match_id"] = ""
    if not pairs.empty:
        mid = dict(zip(pairs.out_uid, pairs.match_id)) | dict(zip(pairs.in_uid, pairs.match_id))
        tx["match_id"] = tx.uid.map(mid).fillna("")
    cats, cps = [], []
    for r in tx.itertuples():
        is_debit = pd.notna(r.debit) and r.debit > 0
        desc = str(r.description)
        if r.match_id:
            cat = "Internal transfer"
        elif CHARGE_RE.search(desc):
            cat = "Bank charges"
        elif re.search(r"\binterest\b", desc, re.I):
            cat = "Interest income" if not is_debit else "Interest paid"
        elif POCKET_RE.search(desc):
            cat = "Own savings pocket"
        elif is_self(desc, is_debit, owners):
            cat = "Own account (other side not uploaded)"
        else:
            spend_only = {"Airtime & data", "Bills & utilities", "Card & POS", "Cash withdrawal"}
            cat = next((name for name, rx in CATEGORY_RULES if rx.search(desc)
                        and (is_debit or name not in spend_only)), None)
            if cat is None:
                if TRANSFER_RE.search(desc):
                    cat = "Transfer out" if is_debit else "Transfer in"
                else:
                    cat = "Other spending" if is_debit else "Other income"
        cats.append(cat)
        cps.append("" if cat in INTERNAL_CATS or cat == "Bank charges" else counterparty_name(desc, is_debit))
    tx["category"] = cats
    if overrides:
        tx["category"] = [overrides.get(u, c) for u, c in zip(tx.uid, tx.category)]
    tx["counterparty"] = cps
    tx["internal"] = tx.category.isin(INTERNAL_CATS)
    tx["money_in"] = tx.credit.fillna(0.0)
    tx["money_out"] = tx.debit.fillna(0.0)
    return tx


def statement_checks(s: Statement) -> dict:
    """Integrity of one statement: totals and counts against what the bank printed, opening + credits − debits
    = closing, and running-balance continuity row by row."""
    t, m = s.txns, s.meta
    res = {"file": s.file_name, "bank": s.bank, "account": s.key, "rows": len(t)}
    if t.empty:
        res["status"] = "Not read"
        return res
    deb, cre = round(t.debit.sum(), 2), round(t.credit.sum(), 2)
    res.update({"debits": deb, "credits": cre, "debit_count": int(t.debit.notna().sum()),
                "credit_count": int(t.credit.notna().sum()), "first_date": t.date.min(), "last_date": t.date.max()})
    checks = []
    if "total_debit" in m:
        checks.append(("Total debits match statement", abs(deb - m["total_debit"]) < 0.02, f"{deb:,.2f} vs {m['total_debit']:,.2f}"))
    if "total_credit" in m:
        checks.append(("Total credits match statement", abs(cre - m["total_credit"]) < 0.02, f"{cre:,.2f} vs {m['total_credit']:,.2f}"))
    if "debit_count" in m:
        checks.append(("Debit count matches", res["debit_count"] == m["debit_count"], f"{res['debit_count']} vs {m['debit_count']}"))
    if "credit_count" in m:
        checks.append(("Credit count matches", res["credit_count"] == m["credit_count"], f"{res['credit_count']} vs {m['credit_count']}"))
    if "opening_balance" in m and "closing_balance" in m:
        calc = round(m["opening_balance"] + cre - deb, 2)
        checks.append(("Opening + credits − debits = closing", abs(calc - m["closing_balance"]) < 0.02,
                       f"{calc:,.2f} vs {m['closing_balance']:,.2f}"))
    if t.balance.notna().sum() >= 2:
        best, swaps = None, 0
        for asc in (True, False):
            n_breaks, n_swaps = balance_breaks(t.sort_values("row", ascending=asc))
            if best is None or n_breaks < best:
                best, swaps = n_breaks, n_swaps
        note = f"{best} break(s)" + (f"; {swaps} instant sweep(s) printed out of order by the bank" if swaps else "")
        checks.append(("Running balance continuous", best == 0, note))
    res["checks"] = checks
    res["passed"] = sum(ok for _, ok, _ in checks)
    res["total_checks"] = len(checks)
    res["status"] = "Verified" if checks and all(ok for _, ok, _ in checks) else ("Unverified" if not checks else "Needs review")
    return res


def balance_breaks(o: pd.DataFrame) -> tuple[int, int]:
    """Walk the running balance. Where a row does not follow, try reordering a small block of up to 4 rows
    printed within 5 minutes of each other: if some order chains exactly, the bank printed an instant
    sweep (e.g. savings → wallet to fund a payment) out of order; count it as reordered, not as a break."""
    from itertools import permutations

    rows = [r for r in o.itertuples() if pd.notna(r.balance)]
    delta = lambda r: (r.credit if pd.notna(r.credit) else 0) - (r.debit if pd.notna(r.debit) else 0)

    def chains(start, seq):
        cur = start
        for r in seq:
            if abs(cur + delta(r) - r.balance) > 0.02:
                return None
            cur = r.balance
        return cur

    breaks = reorders = 0
    prev, i = None, 0
    while i < len(rows):
        r = rows[i]
        if prev is None or abs(prev + delta(r) - r.balance) <= 0.02:
            prev, i = r.balance, i + 1
            continue
        fixed = False
        for k in (2, 3, 4):
            block = rows[i:i + k]
            if len(block) < k or (block[-1].date - block[0].date).total_seconds() > 300:
                break
            for perm in permutations(block):
                end = chains(prev, perm)
                if end is not None:
                    reorders += 1
                    prev, i, fixed = end, i + k, True
                    break
            if fixed:
                break
        if not fixed:
            breaks += 1
            prev, i = r.balance, i + 1
    return breaks, reorders


def period_of(s: Statement) -> tuple[pd.Timestamp, pd.Timestamp]:
    a, b = s.meta.get("period_start"), s.meta.get("period_end")
    if a and b:
        d = parse_dates([a, b])
        if d.notna().all():
            return d.iloc[0], d.iloc[1]
    return s.txns.date.min(), s.txns.date.max()


def coverage(statements: list[Statement], labels: dict, year: int) -> pd.DataFrame:
    """Which months of the year each account's uploaded statements cover (a gap = statement missing)."""
    rows = {}
    for s in statements:
        if s.txns.empty:
            continue
        a, b = period_of(s)
        label = labels.get(s.key, s.key)
        row = rows.setdefault(label, {m: "" for m in MONTHS})
        for i, mname in enumerate(MONTHS):
            ms, me = pd.Timestamp(year, i + 1, 1), pd.Timestamp(year, i + 1, 1) + pd.offsets.MonthEnd(0)
            if a <= me and b >= ms:
                full = a <= ms and b >= me.normalize()
                row[mname] = "●" if full or row[mname] == "●" else "◐"
    return pd.DataFrame(rows).T.reindex(columns=MONTHS)


def year_summary(tx: pd.DataFrame, year: int) -> dict:
    y = tx[tx.date.dt.year == year]
    ext = y[~y.internal]
    charges = ext[ext.category == "Bank charges"].money_out.sum()
    interest = ext[ext.category == "Interest income"].money_in.sum()
    income = ext.money_in.sum()
    spending = ext.money_out.sum()
    monthly = (y.assign(m=y.date.dt.month)
                .groupby("m")
                .apply(lambda g: pd.Series({
                    "Money in": g.loc[~g.internal, "money_in"].sum(),
                    "Money out": g.loc[~g.internal, "money_out"].sum(),
                    "Bank charges": g.loc[g.category == "Bank charges", "money_out"].sum(),
                    "Moved between own accounts": g.loc[g.internal, "money_out"].sum()}), include_groups=False)
                .reindex(range(1, 13), fill_value=0.0))
    monthly.index = MONTHS
    monthly["Net"] = monthly["Money in"] - monthly["Money out"]
    per_acct = []
    for acc, g in y.groupby("account"):
        g = g.sort_values(["date", "row"])
        bal = g.balance.dropna()
        opening = closing = np.nan
        if len(bal):
            f = g[g.balance.notna()].iloc[0]
            opening = f.balance - f.money_in + f.money_out
            closing = g[g.balance.notna()].iloc[-1].balance
        per_acct.append({"account": acc, "bank": g.bank.iloc[0], "transactions": len(g), "first": g.date.min(),
                         "last": g.date.max(), "opening balance": opening,
                         "money in (external)": g.loc[~g.internal, "money_in"].sum(),
                         "money out (external)": g.loc[~g.internal, "money_out"].sum(),
                         "in from own accounts": g.loc[g.internal, "money_in"].sum(),
                         "out to own accounts": g.loc[g.internal, "money_out"].sum(),
                         "closing balance": closing})
    by_cat = (ext.groupby("category")[["money_in", "money_out"]].sum()
              .sort_values("money_out", ascending=False))
    payees = (ext[(ext.money_out > 0) & (ext.counterparty != "")].groupby("counterparty")
              .agg(total=("money_out", "sum"), count=("uid", "count")).sort_values("total", ascending=False).head(10))
    payers = (ext[(ext.money_in > 0) & (ext.counterparty != "")].groupby("counterparty")
              .agg(total=("money_in", "sum"), count=("uid", "count")).sort_values("total", ascending=False).head(10))
    return {"year_tx": y, "income": income, "spending": spending, "net": income - spending, "charges": charges,
            "interest": interest, "internal": y.loc[y.internal, "money_out"].sum(), "monthly": monthly,
            "accounts": pd.DataFrame(per_acct), "by_category": by_cat, "payees": payees, "payers": payers}


def exceptions(tx: pd.DataFrame, checks: list[dict], dup_removed: int) -> pd.DataFrame:
    rows = []
    for c in checks:
        for name, ok, detail in c.get("checks", []):
            if not ok:
                rows.append({"type": "Statement check failed", "account": c["account"], "date": None,
                             "amount": None, "detail": f"{c['file']}: {name} ({detail})"})
        if c.get("status") == "Not read":
            rows.append({"type": "File not read", "account": c["account"], "date": None, "amount": None,
                         "detail": c["file"]})
    if not tx.empty:
        un = tx[tx.category == "Own account (other side not uploaded)"]
        for r in un.itertuples():
            rows.append({"type": "Transfer to/from own account without its other side",
                         "account": r.account, "date": r.date, "amount": r.money_out or r.money_in,
                         "detail": f"{r.description[:120]}  → upload the other account's statement for this date"})
    if dup_removed:
        rows.append({"type": "Duplicates removed", "account": "", "date": None, "amount": None,
                     "detail": f"{dup_removed} transaction(s) appeared in more than one uploaded statement and were counted once"})
    return pd.DataFrame(rows, columns=["type", "account", "date", "amount", "detail"])


# ============================================================================ demo data (synthetic)
def demo_statements(year: int = 2026, seed: int = 11) -> list[Statement]:
    """A synthetic year for a fictional customer across three banks, including transfers between the
    accounts, bank charges, interest, a missing month and an overlapping statement. No real data."""
    rng = np.random.default_rng(seed)
    owner = "ADA NKEM OKAFOR"
    accts = {"gt": ("GTBank", "0123456789", "Current"), "kuda": ("Kuda", "2034567891", "Savings"),
             "opay": ("OPay", "8031234567", "Wallet")}
    rows = {k: [] for k in accts}
    sid = lambda: "0000" + "".join(str(x) for x in rng.integers(0, 10, 26))

    def add(acct, when, desc, debit=None, credit=None, ref=""):
        rows[acct].append({"date": when, "description": desc, "debit": debit, "credit": credit, "reference": ref})

    payees = ["CHIOMA EZE", "SHOPRITE LEKKI", "IKEJA ELECTRIC", "BOLT NIGERIA", "MUSA ABUBAKAR", "JUMIA FOODS"]
    for m in range(1, 13):
        base = pd.Timestamp(year, m, 1)
        add("gt", base + pd.Timedelta(days=24, hours=9), "NIP TRANSFER FROM BRIGHTPATH CONSULTING LTD SALARY",
            credit=450_000.0, ref=sid())
        # move savings to Kuda and spending money to OPay, with fees on the sending side
        for acct, amt, day in (("kuda", 120_000.0, 25), ("opay", float(rng.choice([40_000, 60_000, 80_000])), 26)):
            s = sid()
            bank = accts[acct][0].upper()
            t = base + pd.Timedelta(days=day, hours=11)
            add("gt", t, f"NIP TRANSFER TO {bank}|{owner} /{s}", debit=amt, ref=s)
            add("gt", t, f"NIP CHARGE TO {bank}|{owner} /{s}", debit=26.88, ref=s)
            add("gt", t, f"STAMP DUTY TO {bank}|{owner} /{s}", debit=50.0, ref=s)
            add(acct, t + pd.Timedelta(seconds=40), f"Transfer from {owner} | GTBank | {s}", credit=amt, ref=s)
        for _ in range(rng.integers(5, 9)):
            t = base + pd.Timedelta(days=int(rng.integers(0, 27)), hours=int(rng.integers(8, 21)))
            add("opay", t, f"Transfer to {rng.choice(payees)} | {rng.choice(['Food', 'Fuel', 'Groceries', 'Gift'])}",
                debit=float(rng.integers(2, 25) * 500))
        add("opay", base + pd.Timedelta(days=3, hours=19), "Airtime | 08031234567 | MTN", debit=2000.0)
        add("gt", base + pd.Timedelta(days=5, hours=10), "IKEJA ELECTRIC PREPAID TOKEN BILL", debit=15_000.0)
        add("gt", base + pd.Timedelta(days=27), "SMS ALERT CHARGES", debit=48.0)
        add("kuda", base + pd.Timedelta(days=27, hours=23), "Interest earned", credit=round(1_200 + m * 85.5, 2))
    add("kuda", pd.Timestamp(year, 8, 14, 9), f"Transfer to {owner} | Access Bank | rent top-up", debit=300_000.0,
        ref=sid())  # to an account that is not uploaded

    statements = []
    for k, (bank, num, typ) in accts.items():
        df = pd.DataFrame(rows[k]).sort_values("date").reset_index(drop=True)
        df["balance"] = (df.credit.fillna(0) - df.debit.fillna(0)).cumsum() + (250_000.0 if k == "gt" else 50_000.0)
        df["row"] = np.arange(len(df))
        if k == "opay":
            df = df[df.date >= pd.Timestamp(year, 3, 1)]  # wallet opened in March
        # Kuda: April statement not uploaded; GTBank: H1 and H2 statements overlap by two weeks
        if k == "kuda":
            parts = [(pd.Timestamp(year, 1, 1), pd.Timestamp(year, 3, 31)), (pd.Timestamp(year, 5, 1), pd.Timestamp(year, 12, 31))]
        elif k == "gt":
            parts = [(pd.Timestamp(year, 1, 1), pd.Timestamp(year, 7, 15)), (pd.Timestamp(year, 7, 1), pd.Timestamp(year, 12, 31))]
        else:
            parts = [(pd.Timestamp(year, 3, 1), pd.Timestamp(year, 12, 31))]
        for a, b in parts:
            part = df[(df.date >= a) & (df.date <= b + pd.Timedelta(days=1))].copy()
            part["row"] = np.arange(len(part))
            part["session_id"] = part.reference.where(part.reference.str.len() > 20, "")
            first = part.iloc[0]
            meta = {"opening_balance": round(first.balance - (first.credit or 0 if pd.notna(first.credit) else 0)
                                             + (first.debit if pd.notna(first.debit) else 0), 2),
                    "closing_balance": round(part.balance.iloc[-1], 2),
                    "total_debit": round(part.debit.sum(), 2), "total_credit": round(part.credit.sum(), 2),
                    "debit_count": int(part.debit.notna().sum()), "credit_count": int(part.credit.notna().sum()),
                    "period_start": a.strftime("%d-%m-%Y"), "period_end": b.strftime("%d-%m-%Y")}
            fname = f"Demo {bank} statement {a:%b}–{b:%b} {year}"
            statements.append(Statement(fname, bank, num, typ, owner, part[TXN_COLS + ["session_id"]], meta))
    return statements


# ============================================================================ Excel export
def build_workbook(year: int, ys: dict, pairs: pd.DataFrame, exc: pd.DataFrame, checks: list[dict],
                   cov: pd.DataFrame, owner: str) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter", datetime_format="dd mmm yyyy hh:mm", date_format="dd mmm yyyy") as xw:
        wb = xw.book
        title = wb.add_format({"bold": True, "font_size": 16, "font_color": "#14213D"})
        sub = wb.add_format({"font_color": "#5B6670", "italic": True})
        hdr = wb.add_format({"bold": True, "bg_color": "#14213D", "font_color": "white", "border": 1,
                             "border_color": "#D9DFDC", "text_wrap": True, "valign": "vcenter"})
        money = wb.add_format({"num_format": "#,##0.00;[Red]-#,##0.00"})
        label = wb.add_format({"bold": True})
        total = wb.add_format({"bold": True, "num_format": "#,##0.00", "top": 1, "bottom": 6})

        def table(df: pd.DataFrame, sheet: str, start_row: int = 0, money_cols=(), widths=None):
            df = df.copy()
            for c in df.columns:
                if pd.api.types.is_datetime64_any_dtype(df[c]):
                    df[c] = df[c].dt.tz_localize(None) if getattr(df[c].dt, "tz", None) else df[c]
            df.to_excel(xw, sheet_name=sheet, startrow=start_row, index=False)
            ws = xw.sheets[sheet]
            for j, c in enumerate(df.columns):
                ws.write(start_row, j, str(c)[:1].upper() + str(c)[1:].replace("_", " "), hdr)
                if pd.api.types.is_datetime64_any_dtype(df[c]):
                    w = 18
                else:
                    w = (widths or {}).get(c, max(12, min(60, int(df[c].astype(str).str.len().quantile(0.9)) + 2 if len(df) else 12, len(str(c)) + 2)))
                ws.set_column(j, j, w, money if c in money_cols else None)
            ws.freeze_panes(start_row + 1, 0)
            ws.set_landscape()
            ws.set_paper(9)  # A4
            ws.fit_to_pages(1, 0)
            ws.repeat_rows(start_row)
            if len(df):
                ws.autofilter(start_row, 0, start_row + len(df), len(df.columns) - 1)
            return ws

        # Summary
        ws = wb.add_worksheet("Summary")
        xw.sheets["Summary"] = ws
        ws.set_column(0, 0, 38)
        ws.set_column(1, 1, 20)
        ws.write(0, 0, f"Consolidated statement of account · {year}", title)
        ws.write(1, 0, f"{owner} · generated {pd.Timestamp.now():%d %b %Y %H:%M} · LedgerLens", sub)
        lines = [("Money in from others", ys["income"]), ("Money out to others", ys["spending"]),
                 ("of which bank charges", ys["charges"]), ("Interest earned", ys["interest"])]
        r = 3
        for k, v in lines:
            ws.write(r, 0, k, label)
            ws.write_number(r, 1, round(float(v), 2), money)
            r += 1
        ws.write(r, 0, "Net (money in − money out)", label)
        ws.write_number(r, 1, round(float(ys["net"]), 2), total)
        r += 2
        ws.write(r, 0, "Own-account moves (left out above)", label)
        ws.write_number(r, 1, round(float(ys["internal"]), 2), money)
        r += 1
        ws.write(r, 0, "Internal transfers matched", label)
        ws.write_number(r, 1, len(pairs))
        r += 1
        ws.write(r, 0, "Exceptions to review", label)
        ws.write_number(r, 1, len(exc))
        acc = ys["accounts"].copy()
        acc.columns = [c[:1].upper() + c[1:] for c in acc.columns]
        if len(acc):
            table(acc, "Summary", r + 3, money_cols=[c for c in acc.columns if "balance" in c or "oney" in c or "own accounts" in c],
                  widths={"Account": 46, "Bank": 18})
            ws.write(r + 2, 0, "Accounts", label)
        ws.freeze_panes(0, 0)

        m = ys["monthly"].reset_index().rename(columns={"index": "month"})
        table(m, "Monthly", money_cols=[c for c in m.columns if c != "month"])
        cats = ys["by_category"].reset_index().rename(columns={"money_in": "money in", "money_out": "money out"})
        table(cats, "By category", money_cols=["money in", "money out"])
        t = ys["year_tx"][["uid", "date", "bank", "account", "description", "money_in", "money_out", "balance",
                           "category", "counterparty", "internal", "match_id", "reference", "source_file"]].rename(
            columns={"money_in": "money in", "money_out": "money out", "match_id": "match"})
        table(t, "Transactions", money_cols=["money in", "money out", "balance"],
              widths={"description": 60, "account": 30, "source_file": 30})
        if len(pairs):
            p = pairs[["match_id", "date_out", "from_account", "date_in", "to_account", "amount", "confidence",
                       "evidence", "days_apart", "out_description", "in_description"]]
            table(p, "Internal transfers", money_cols=["amount"], widths={"out_description": 50, "in_description": 50})
        table(exc if len(exc) else pd.DataFrame({"result": ["No exceptions"]}), "Exceptions",
              money_cols=["amount"], widths={"detail": 90})
        ck = pd.DataFrame([{"file": c["file"], "account": c["account"], "status": c["status"], "check": n,
                            "passed": "yes" if ok else "no", "detail": d}
                           for c in checks for n, ok, d in c.get("checks", [])])
        table(ck if len(ck) else pd.DataFrame({"result": ["No checks available"]}), "Statement checks")
        table(cov.reset_index().rename(columns={"index": "account"}), "Coverage", widths={"account": 34})
    return buf.getvalue()


# ============================================================================ UI
CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600;700&display=swap');
:root { --ink:#14213D; --paper:#F4F6F5; --rule:#D9DFDC; --muted:#5B6670; --credit:#0B7A5C; --debit:#B4232F; --gold:#C9971C; }
html, body, [class*="css"], .stApp, .stMarkdown, input, textarea, button { font-family:'IBM Plex Sans', system-ui, sans-serif; }
.stApp { background: var(--paper); color: var(--ink); }
.block-container { padding-top: 2rem; max-width: 1240px; }
[data-testid="stSidebar"] { background: var(--ink); }
[data-testid="stSidebar"] * { color: #E7ECEF !important; }
[data-testid="stSidebar"] [data-baseweb="select"] *, [data-testid="stSidebar"] input,
[data-testid="stSidebar"] textarea { color: var(--ink) !important; -webkit-text-fill-color: var(--ink) !important; }
[data-testid="stSidebar"] textarea, [data-testid="stSidebar"] [data-baseweb="textarea"],
[data-testid="stSidebar"] [data-baseweb="select"] > div { background: #FFFFFF !important; }
[data-testid="stSidebar"] [data-testid="stTooltipIcon"] svg { stroke: #9FB0BF !important; }
[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p { font-size: .88rem; }
[data-testid="stSidebar"] [role="radiogroup"] label { padding: .35rem .5rem; border-radius: 6px; margin-bottom: 2px; }
[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) { background: rgba(255,255,255,.10); }
h1, h2, h3 { color: var(--ink); letter-spacing: -0.01em; }
h1 { font-weight: 700; font-size: 2rem; }
.num, [data-testid="stMetricValue"], [data-testid="stDataFrame"] { font-variant-numeric: tabular-nums; }
.lede { color: var(--muted); font-size: 1.02rem; max-width: 70ch; margin-top: -.4rem; }
/* the year as an accounting equation */
.eq { display:flex; flex-wrap:wrap; align-items:flex-end; gap: .4rem 1.4rem; margin: 1.2rem 0 .4rem; }
.eq .term { min-width: 11rem; }
.eq .term .lab { color: var(--muted); font-size: .85rem; }
.eq .term .val { font-size: 1.9rem; font-weight: 600; font-variant-numeric: tabular-nums; line-height: 1.15; }
.eq .op { font-size: 1.7rem; color: var(--muted); padding-bottom: .15rem; }
.eq .result .val { border-bottom: 4px double var(--ink); padding-bottom: 2px; }
.in { color: var(--credit); } .out { color: var(--debit); }
.aside { color: var(--muted); font-size: .9rem; margin-bottom: 1.4rem; }
.aside b { color: var(--ink); font-weight: 600; }
.chip { display:inline-block; padding: .1rem .55rem; border-radius: 999px; font-size: .78rem; font-weight: 600; }
.chip.ok { background:#DDF0E8; color: var(--credit); } .chip.warn { background:#FBEFD5; color:#8A5A00; }
.chip.bad { background:#F8DEE0; color: var(--debit); } .chip.gold { background:#F6EBCB; color:#7A5A06; }
.stmt { border-top: 1px solid var(--rule); padding: .9rem 0 .6rem; }
.stmt .t { font-weight: 600; } .stmt .m { color: var(--muted); font-size: .88rem; }
.stmt ul { list-style: none; padding-left: 0; margin: .4rem 0 0; font-size: .9rem; }
.stmt li { padding: .12rem 0; } .stmt li .d { color: var(--muted); }
.empty { border: 1px dashed #B9C3BE; border-radius: 10px; padding: 1.6rem 1.8rem; background: #FAFBFA; max-width: 760px; }
.privacy { color: var(--muted); font-size: .85rem; }
[data-testid="stFileUploaderDropzone"] { background: #FFFFFF; border: 1.5px dashed #9AA8A1; }
.stDownloadButton button, .stButton button[kind="primary"] { background: var(--ink); color: #fff; border: 0; }
:focus-visible { outline: 2px solid var(--gold) !important; outline-offset: 2px; }
</style>
"""


def ngn(x, signed=False) -> str:
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return "–"
    s = f"₦{abs(x):,.2f}"
    return ("−" + s if x < 0 else s) if signed or x < 0 else s


def parse_uploads(files: list[tuple[str, bytes]]) -> tuple[list[Statement], list[str]]:
    import streamlit as st

    @st.cache_data(show_spinner=False, max_entries=64)
    def _parse(name: str, data: bytes):
        return read_statement(name, data)

    sts, errors = [], []
    for name, data in files:
        try:
            got = _parse(name, data)
            sts.extend(got)
        except Exception as exc:  # a broken or password-protected file should not stop the others
            errors.append(f"{name}: could not be read ({type(exc).__name__}). If the PDF is password-protected, "
                          "remove the password and upload it again.")
    return sts, errors


def main() -> None:
    import altair as alt
    import streamlit as st

    for k, v in {"theme.primaryColor": "#0B7A5C", "theme.backgroundColor": "#F4F6F5",
                 "theme.secondaryBackgroundColor": "#E9EEEC", "theme.textColor": "#14213D"}.items():
        try:
            st._config.set_option(k, v)
        except Exception:
            pass
    st.set_page_config(page_title="LedgerLens · Yearly statement", page_icon="📒", layout="wide",
                       initial_sidebar_state="expanded")
    st.markdown(CSS, unsafe_allow_html=True)
    ss = st.session_state
    ss.setdefault("files", {})           # name -> bytes
    ss.setdefault("demo", False)
    ss.setdefault("labels", {})
    ss.setdefault("excluded", set())
    ss.setdefault("rejected", set())
    ss.setdefault("overrides", {})

    # ---------------------------------------------------------------- sidebar: menu and filters
    with st.sidebar:
        st.markdown("### 📒 LedgerLens")
        st.markdown("One reconciled statement for the year, from all your banks.")
        page = st.radio("Menu", ["Statements", "Year overview", "Statement checks", "Own-account transfers",
                                 "Transactions", "Download"], label_visibility="collapsed")
        st.divider()

    sts, errors = parse_uploads(list(ss.files.items()))
    if ss.demo:
        sts = demo_statements() + sts
    for s in sts:
        ss.labels.setdefault(s.key, f"{s.bank} · {s.account_type}" + (f" · {s.account_number[-4:]}" if s.account_number else ""))
    active = [s for s in sts if s.key not in ss.excluded]
    detected_names = sorted({s.account_name for s in sts if s.account_name})

    with st.sidebar:
        tx_all = pd.concat([s.txns for s in active], ignore_index=True) if active else pd.DataFrame()
        years = sorted(tx_all.date.dt.year.unique().tolist()) if len(tx_all) else [pd.Timestamp.now().year]
        year = st.selectbox("Year", years[::-1], index=0)
        names_txt = st.text_area("Your name(s) as banks write them", value="\n".join(detected_names), height=90,
                                 help="Used to recognise transfers to and from your own accounts. One name per line; "
                                      "word order does not matter.")
        window = st.slider("Days allowed between the two sides of a transfer", 0, 7, 3)
        st.markdown('<p class="privacy">Files are processed in memory for this session only and are not stored.</p>',
                    unsafe_allow_html=True)

    owners = owner_tokens(names_txt.splitlines())
    owner_label = (names_txt.splitlines() or ["Account holder"])[0] or "Account holder"

    # ---------------------------------------------------------------- reconcile (everything below uses this)
    tx, dup_removed = consolidate(active, ss.labels)
    pairs = match_transfers(tx, owners, window) if len(tx) else pd.DataFrame()
    if len(pairs) and ss.rejected:
        pairs = pairs[~pairs.apply(lambda p: (p.out_uid, p.in_uid) in ss.rejected, axis=1)].reset_index(drop=True)
    tx = categorise(tx, pairs, owners, ss.overrides) if len(tx) else tx
    checks = [statement_checks(s) for s in active]
    exc = exceptions(tx, checks, dup_removed)

    def need_data():
        st.markdown('<div class="empty"><b>No statements yet.</b><br>Add your bank statements on the '
                    '<b>Statements</b> page, or load the demo year to look around.</div>', unsafe_allow_html=True)

    # ================================================================ Statements
    if page == "Statements":
        st.title("Your statements")
        st.markdown('<p class="lede">Add statements from every bank and wallet you used this year: PDF, CSV or '
                    'Excel, as downloaded from the bank. Overlapping periods are fine; duplicates are counted once.</p>',
                    unsafe_allow_html=True)
        up = st.file_uploader("Bank statements", type=["pdf", "csv", "xlsx", "xls"], accept_multiple_files=True,
                              label_visibility="collapsed")
        if up:
            changed = False
            for f in up:
                if f.name not in ss.files:
                    ss.files[f.name] = f.getvalue()
                    changed = True
            if changed:
                st.rerun()
        c1, c2, _ = st.columns([1.2, 1, 3])
        if c1.button("Load demo year" if not ss.demo else "Remove demo year", type="secondary"):
            ss.demo = not ss.demo
            st.rerun()
        if ss.files and c2.button("Clear my files"):
            ss.files, ss.overrides, ss.rejected = {}, {}, set()
            st.rerun()
        for e in errors:
            st.error(e)
        if not sts:
            st.markdown('<div class="empty"><b>Start by adding statements.</b><br>Tested with ProvidusUnityBank and '
                        'PalmPay PDFs, an OPay Excel export (wallet and savings) and a Sterling CSV. Other banks work '
                        'when the statement has a date, a description and debit/credit (or amount) columns.<br><br>'
                        'Want to look around first? Load the demo year: a fictional customer with three banks.</div>',
                        unsafe_allow_html=True)
            return
        st.subheader("Accounts found")
        st.caption("Rename accounts as you want them to appear in the report. Untick an account to leave it out.")
        acc_rows = {}
        for s in sts:
            a = acc_rows.setdefault(s.key, {"key": s.key, "Include": s.key not in ss.excluded, "Account name in report": ss.labels[s.key],
                                            "Bank": s.bank, "Account no.": s.account_number, "Type": s.account_type,
                                            "Statements": 0, "Transactions": 0, "From": s.txns.date.min(), "To": s.txns.date.max()})
            a["Statements"] += 1
            a["Transactions"] += len(s.txns)
            a["From"] = min(a["From"], s.txns.date.min()) if len(s.txns) else a["From"]
            a["To"] = max(a["To"], s.txns.date.max()) if len(s.txns) else a["To"]
        acc_df = pd.DataFrame(acc_rows.values())
        edited = st.data_editor(
            acc_df, hide_index=True, width="stretch", key="acc_editor",
            disabled=["Bank", "Account no.", "Type", "Statements", "Transactions", "From", "To"],
            column_config={"key": None, "Include": st.column_config.CheckboxColumn(width="small"),
                           "From": st.column_config.DatetimeColumn(format="D MMM YYYY"),
                           "To": st.column_config.DatetimeColumn(format="D MMM YYYY")})
        new_labels = dict(zip(edited.key, edited["Account name in report"]))
        new_excl = set(edited.loc[~edited.Include, "key"])
        if new_labels != {k: ss.labels[k] for k in new_labels} or new_excl != ss.excluded:
            ss.labels.update(new_labels)
            ss.excluded = new_excl
            st.rerun()
        st.subheader("Files")
        for c in [statement_checks(s) for s in sts]:
            chip = {"Verified": "ok", "Needs review": "warn", "Unverified": "gold", "Not read": "bad"}[c["status"]]
            meta = (f"{c['rows']} transactions · {c['first_date']:%d %b %Y} – {c['last_date']:%d %b %Y}"
                    if c["rows"] else "no transactions read")
            st.markdown(f'<div class="stmt"><span class="t">{c["file"]}</span> &nbsp;<span class="chip {chip}">'
                        f'{c["status"]}</span><div class="m">{ss.labels.get(c["account"], c["account"])} · {meta}</div></div>',
                        unsafe_allow_html=True)
        return

    if tx.empty:
        st.title(page)
        need_data()
        return

    ys = year_summary(tx, year)
    ypairs = pairs[pairs.date_out.dt.year == year] if len(pairs) else pairs
    yexc = exc[(exc.date.isna()) | (pd.to_datetime(exc.date).dt.year == year)] if len(exc) else exc
    cov = coverage(active, ss.labels, year)

    # ================================================================ Year overview
    if page == "Year overview":
        st.title(f"{year} at a glance")
        n_acc = ys["year_tx"].account.nunique()
        st.markdown(f'<p class="lede">{owner_label.title()} · {n_acc} account{"s" if n_acc != 1 else ""} · '
                    f'{len(ys["year_tx"]):,} transactions. Money moved between your own accounts is left out, '
                    f'so nothing is counted twice.</p>', unsafe_allow_html=True)
        net_cls = "in" if ys["net"] >= 0 else "out"
        st.markdown(
            f'<div class="eq"><div class="term"><div class="lab">Money in from others</div><div class="val in">{ngn(ys["income"])}</div></div>'
            f'<div class="op">−</div><div class="term"><div class="lab">Money out to others</div><div class="val out">{ngn(ys["spending"])}</div></div>'
            f'<div class="op">=</div><div class="term result"><div class="lab">Net for the year</div><div class="val {net_cls}">{ngn(ys["net"], True)}</div></div></div>'
            f'<div class="aside">Bank charges <b>{ngn(ys["charges"])}</b> &nbsp;·&nbsp; Interest earned <b>{ngn(ys["interest"])}</b>'
            f' &nbsp;·&nbsp; Left out as moves between your own accounts and savings pockets <b>{ngn(ys["internal"])}</b>'
            f' &nbsp;·&nbsp; <b>{len(yexc)}</b> item{"s" if len(yexc) != 1 else ""} to review</div>',
            unsafe_allow_html=True)

        m = ys["monthly"].reset_index().rename(columns={"index": "Month"})
        long = m.melt("Month", ["Money in", "Money out"], var_name="Flow", value_name="Amount")
        bars = alt.Chart(long).mark_bar(size=14).encode(
            x=alt.X("Month:N", sort=MONTHS, title=None, axis=alt.Axis(labelAngle=0)),
            xOffset="Flow:N",
            y=alt.Y("Amount:Q", title="₦", axis=alt.Axis(format="~s")),
            color=alt.Color("Flow:N", scale=alt.Scale(domain=["Money in", "Money out"], range=["#0B7A5C", "#B4232F"]),
                            legend=alt.Legend(orient="top", title=None)),
            tooltip=["Month", "Flow", alt.Tooltip("Amount:Q", format=",.2f")])
        net = alt.Chart(m).mark_line(point=True, color="#14213D", strokeWidth=1.5).encode(
            x=alt.X("Month:N", sort=MONTHS), y="Net:Q", tooltip=["Month", alt.Tooltip("Net:Q", format=",.2f")])
        st.altair_chart((bars + net).properties(height=300).configure_view(strokeWidth=0)
                        .configure_axis(gridColor="#E3E8E5", labelFont="IBM Plex Sans, Helvetica, Arial, sans-serif",
                                        titleFont="IBM Plex Sans, Helvetica, Arial, sans-serif")
                        .configure_legend(labelFont="IBM Plex Sans, Helvetica, Arial, sans-serif"),
                        width="stretch")
        st.caption("Bars: money in and out per month (own-account transfers excluded). Line: net for the month.")

        st.subheader("Accounts")
        acc = ys["accounts"].rename(columns=str.capitalize)
        st.dataframe(acc, hide_index=True, width="stretch", column_config={
            c: st.column_config.NumberColumn(format="₦ %,.2f") for c in acc.columns
            if any(w in c.lower() for w in ("balance", "money", "own accounts"))} | {
            "First": st.column_config.DatetimeColumn(format="D MMM"), "Last": st.column_config.DatetimeColumn(format="D MMM")})

        a, b = st.columns(2)
        with a:
            st.subheader("Where the money went")
            cats = ys["by_category"].reset_index()
            cats = cats[cats.money_out > 0].sort_values("money_out", ascending=True)
            st.altair_chart(alt.Chart(cats).mark_bar(color="#B4232F").encode(
                x=alt.X("money_out:Q", title="₦", axis=alt.Axis(format="~s")), y=alt.Y("category:N", sort=None, title=None),
                tooltip=["category", alt.Tooltip("money_out:Q", format=",.2f", title="Money out")])
                .properties(height=max(160, 28 * len(cats))).configure_view(strokeWidth=0)
                .configure_axis(labelFont="IBM Plex Sans, Helvetica, Arial, sans-serif", titleFont="IBM Plex Sans, Helvetica, Arial, sans-serif"),
                width="stretch")
        with b:
            st.subheader("Where it came from")
            cats_in = ys["by_category"].reset_index()
            cats_in = cats_in[cats_in.money_in > 0].sort_values("money_in", ascending=True)
            st.altair_chart(alt.Chart(cats_in).mark_bar(color="#0B7A5C").encode(
                x=alt.X("money_in:Q", title="₦", axis=alt.Axis(format="~s")), y=alt.Y("category:N", sort=None, title=None),
                tooltip=["category", alt.Tooltip("money_in:Q", format=",.2f", title="Money in")])
                .properties(height=max(160, 28 * len(cats_in))).configure_view(strokeWidth=0)
                .configure_axis(labelFont="IBM Plex Sans, Helvetica, Arial, sans-serif", titleFont="IBM Plex Sans, Helvetica, Arial, sans-serif"),
                width="stretch")
        a, b = st.columns(2)
        money_cfg = {"total": st.column_config.NumberColumn("Total", format="₦ %,.2f"),
                     "count": st.column_config.NumberColumn("Times")}
        with a:
            st.subheader("Top people and businesses paid")
            st.dataframe(ys["payees"].reset_index().rename(columns={"counterparty": "Paid to"}), hide_index=True,
                         width="stretch", column_config=money_cfg)
        with b:
            st.subheader("Top senders")
            st.dataframe(ys["payers"].reset_index().rename(columns={"counterparty": "Received from"}), hide_index=True,
                         width="stretch", column_config=money_cfg)

    # ================================================================ Statement checks
    elif page == "Statement checks":
        st.title("Statement checks")
        st.markdown('<p class="lede">Every statement is checked against the bank\'s own figures before it is used: '
                    'totals and counts, opening balance + credits − debits = closing balance, and the running balance '
                    'row by row.</p>', unsafe_allow_html=True)
        ok = sum(c["status"] == "Verified" for c in checks)
        st.markdown(f'<div class="aside"><b>{ok} of {len(checks)}</b> statements verified · '
                    f'<b>{dup_removed}</b> duplicate transaction{"s" if dup_removed != 1 else ""} from overlapping statements counted once</div>',
                    unsafe_allow_html=True)
        for c in checks:
            chip = {"Verified": "ok", "Needs review": "warn", "Unverified": "gold", "Not read": "bad"}[c["status"]]
            items = "".join(
                f'<li>{"✓" if ok_ else "✕"} {n} <span class="d">· {d}</span></li>' for n, ok_, d in c.get("checks", []))
            if c["status"] == "Verified":
                names_ = [n.split(" match")[0].replace("Running balance continuous", "running balance")
                          .replace("Opening + credits − debits = closing", "opening to closing balance").lower()
                          for n, _, _ in c["checks"]]
                extra = [d for n, _, d in c["checks"] if "printed out of order" in d]
                items = (f'<li>✓ All {len(c["checks"])} checks passed <span class="d">· {", ".join(dict.fromkeys(names_))}'
                         f'{" · " + extra[0].split("; ")[1] if extra else ""}</span></li>')
            if c["status"] == "Unverified":
                items = '<li><span class="d">This file has no totals or running balance to check against.</span></li>'
            st.markdown(f'<div class="stmt"><span class="t">{ss.labels.get(c["account"], c["account"])}</span> &nbsp;'
                        f'<span class="chip {chip}">{c["status"]}</span><div class="m">{c["file"]} · {c["rows"]} transactions · '
                        f'debits {ngn(c.get("debits", 0))} · credits {ngn(c.get("credits", 0))}</div><ul>{items}</ul></div>',
                        unsafe_allow_html=True)
        st.subheader(f"Months covered in {year}")
        st.caption("● full month covered · ◐ part of the month · blank: no statement uploaded for that month")
        st.dataframe(cov.fillna(""), width="stretch")
        if len(yexc):
            st.subheader("Items to review")
            st.dataframe(yexc.fillna({"account": "", "detail": ""}), hide_index=True, width="stretch", column_config={
                "type": st.column_config.TextColumn("Item"), "account": "Account",
                "amount": st.column_config.NumberColumn("Amount", format="₦ %,.2f"),
                "date": st.column_config.DatetimeColumn("Date", format="D MMM YYYY"),
                "detail": st.column_config.TextColumn("Detail", width="large")})

    # ================================================================ transfers
    elif page == "Own-account transfers":
        st.title("Transfers between your accounts")
        st.markdown('<p class="lede">When money leaves one of your accounts and arrives in another, both sides are '
                    'matched and left out of income and spending. Untick a match if it is not really yours.</p>',
                    unsafe_allow_html=True)
        hi = int((ypairs.confidence == "High").sum()) if len(ypairs) else 0
        st.markdown(f'<div class="aside"><b>{len(ypairs)}</b> matched in {year} · <b>{hi}</b> by bank session ID or '
                    f'reference · <b>{len(ypairs) - hi}</b> by your name and amount · '
                    f'matched total <b>{ngn(ypairs.amount.sum() if len(ypairs) else 0)}</b></div>', unsafe_allow_html=True)
        if len(ypairs):
            view = ypairs[["match_id", "date_out", "from_account", "to_account", "amount", "confidence", "evidence",
                           "days_apart", "out_uid", "in_uid"]].copy()
            view.insert(0, "Keep", True)
            ed = st.data_editor(view, hide_index=True, width="stretch", key="pairs_editor",
                                disabled=[c for c in view.columns if c != "Keep"],
                                column_config={"out_uid": None, "in_uid": None, "match_id": "Match",
                                               "date_out": st.column_config.DatetimeColumn("Sent", format="D MMM YYYY HH:mm"),
                                               "from_account": "From", "to_account": "To",
                                               "amount": st.column_config.NumberColumn("Amount", format="₦ %,.2f"),
                                               "days_apart": st.column_config.NumberColumn("Days apart", format="%.2f"),
                                               "confidence": "Confidence",
                                               "evidence": st.column_config.TextColumn("Evidence", width="large")})
            drop = ed[~ed.Keep]
            if len(drop):
                ss.rejected |= set(zip(drop.out_uid, drop.in_uid))
                st.rerun()
            if ss.rejected and st.button(f"Restore {len(ss.rejected)} unticked match(es)"):
                ss.rejected = set()
                st.rerun()
        un = ys["year_tx"][ys["year_tx"].category == "Own account (other side not uploaded)"]
        st.subheader("Transfers to or from your own accounts with no other side")
        if len(un):
            st.caption("Your name is the counterparty, but the receiving or sending account's statement for that date "
                       "is not uploaded. They are kept out of income and spending; upload the missing statement to match them.")
            st.dataframe(un[["date", "account", "description", "money_in", "money_out"]], hide_index=True, width="stretch",
                         column_config={"money_in": st.column_config.NumberColumn("Money in", format="₦ %,.2f"),
                                        "money_out": st.column_config.NumberColumn("Money out", format="₦ %,.2f"),
                                        "date": st.column_config.DatetimeColumn("Date", format="D MMM YYYY"),
                                        "account": "Account", "description": st.column_config.TextColumn("Description", width="large")})
        else:
            st.markdown("None. Every transfer to or from your own name was matched.")

    # ================================================================ transactions
    elif page == "Transactions":
        st.title("Transactions")
        y = ys["year_tx"]
        c1, c2, c3, c4 = st.columns([2, 1.4, 1.4, 1])
        q = c1.text_input("Search description or counterparty", placeholder="e.g. airtime, rent, Chioma")
        accs = c2.multiselect("Accounts", sorted(y.account.unique()))
        cats_sel = c3.multiselect("Categories", sorted(y.category.unique()))
        flow = c4.selectbox("Direction", ["All", "Money in", "Money out"])
        v = y
        if q:
            v = v[v.description.str.contains(q, case=False, regex=False) | v.counterparty.str.contains(q, case=False, regex=False)]
        if accs:
            v = v[v.account.isin(accs)]
        if cats_sel:
            v = v[v.category.isin(cats_sel)]
        if flow != "All":
            v = v[v.money_in > 0] if flow == "Money in" else v[v.money_out > 0]
        st.markdown(f'<div class="aside"><b>{len(v):,}</b> transactions · in <b>{ngn(v.money_in.sum())}</b> · '
                    f'out <b>{ngn(v.money_out.sum())}</b> (including moves between your own accounts)</div>',
                    unsafe_allow_html=True)
        all_cats = sorted(set(tx.category) | {"Transfer in", "Transfer out", "Other income", "Other spending", "Bank charges",
                                              "Airtime & data", "Bills & utilities", "Card & POS", "Cash withdrawal",
                                              "Loans & repayments", "Interest income", "Own savings pocket",
                                              "Internal transfer", "Own account (other side not uploaded)",
                                              "Salary", "Rent", "Business income", "Business expense", "Family support"})
        show = v[["uid", "date", "category", "account", "description", "money_in", "money_out", "balance", "match_id"]]
        ed = st.data_editor(show, hide_index=True, width="stretch", height=560, key="tx_editor",
                            disabled=[c for c in show.columns if c != "category"],
                            column_config={"uid": None,
                                           "date": st.column_config.DatetimeColumn("Date", format="D MMM YYYY HH:mm"),
                                           "account": "Account", "description": st.column_config.TextColumn("Description", width="medium"),
                                           "money_in": st.column_config.NumberColumn("Money in", format="₦ %,.2f"),
                                           "money_out": st.column_config.NumberColumn("Money out", format="₦ %,.2f"),
                                           "balance": st.column_config.NumberColumn("Balance", format="₦ %,.2f"),
                                           "category": st.column_config.SelectboxColumn("Category", options=all_cats, required=True),
                                           "match_id": "Match"})
        changed = {u: c for u, c, old in zip(ed.uid, ed.category, show.category) if c != old}
        if changed:
            ss.overrides.update(changed)
            st.rerun()
        st.caption("Change a category to correct it; the report and the download update straight away. Choosing "
                   "'Internal transfer' or an 'Own …' category leaves that row out of income and spending.")

    # ================================================================ download
    elif page == "Download":
        st.title(f"Download the {year} statement")
        ok = sum(c["status"] == "Verified" for c in checks)
        st.markdown(f'<p class="lede">An Excel workbook with the summary, monthly totals, categories, every transaction, '
                    f'the matched transfers, items to review, the statement checks and month coverage.</p>'
                    f'<div class="aside"><b>{ok} of {len(checks)}</b> statements verified · <b>{len(ypairs)}</b> own-account '
                    f'transfers matched · <b>{len(yexc)}</b> item{"s" if len(yexc) != 1 else ""} to review</div>',
                    unsafe_allow_html=True)
        if len(yexc):
            st.warning(f"{len(yexc)} item(s) still need attention (see Statement checks). You can download now; they are "
                       "listed on the workbook's Exceptions sheet.")
        xlsx = build_workbook(year, ys, ypairs, yexc, checks, cov, owner_label.title())
        st.download_button("Download Excel workbook", xlsx, f"Reconciled_statement_{year}.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
        csv = ys["year_tx"].drop(columns=["row", "account_key"], errors="ignore").to_csv(index=False)
        st.download_button("Download transactions (CSV)", csv, f"Transactions_{year}.csv", "text/csv")
        st.subheader("What is in the workbook")
        st.dataframe(pd.DataFrame([
            ("Summary", "The year's totals, net position and each account's opening and closing balance", len(ys["accounts"])),
            ("Monthly", "Money in, money out, bank charges and net per month", 12),
            ("By category", "Totals per category", len(ys["by_category"])),
            ("Transactions", "Every transaction from every account, with category and match", len(ys["year_tx"])),
            ("Internal transfers", "Each matched pair: from, to, amount, evidence", len(ypairs)),
            ("Exceptions", "Items to review: failed checks, unmatched own-account transfers, duplicates", len(yexc)),
            ("Statement checks", "Every check run on every statement, with the figures compared",
             sum(len(c.get("checks", [])) for c in checks)),
            ("Coverage", "Which months of the year each account's statements cover", len(cov)),
        ], columns=["Sheet", "Contents", "Rows"]), hide_index=True, width="stretch",
            column_config={"Contents": st.column_config.TextColumn(width="large")})


if __name__ == "__main__":
    main()
