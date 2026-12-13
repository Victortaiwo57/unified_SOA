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

from xlsxwriter.utility import xl_col_to_name

import numpy as np
import pandas as pd

# ============================================================================ text helpers
CURRENCY_SYMBOLS = {
    "NGN": "₦", "USD": "$", "GBP": "£", "EUR": "€", "INR": "₹", "KES": "KSh ", "GHS": "GH₵", "ZAR": "R ",
    "CAD": "C$", "AUD": "A$", "NZD": "NZ$", "JPY": "¥", "CNY": "CN¥", "AED": "AED ", "SAR": "SAR ", "EGP": "E£",
    "XOF": "CFA ", "XAF": "FCFA ", "UGX": "USh ", "TZS": "TSh ", "RWF": "RF ", "MAD": "MAD ", "BRL": "R$",
    "MXN": "MX$", "CHF": "CHF ", "SEK": "kr ", "NOK": "kr ", "DKK": "kr ", "PLN": "zł ", "TRY": "₺", "SGD": "S$",
    "HKD": "HK$", "PHP": "₱", "IDR": "Rp ", "MYR": "RM ", "PKR": "Rs ", "BDT": "৳", "ZMW": "ZK ", "BWP": "P ",
}
CODES = "|".join(CURRENCY_SYMBOLS)
CURRENCY_TOKEN_RE = re.compile(rf"\b(?:{CODES})\b|KSh|GH₵|R\$|C\$|A\$|NZ\$|HK\$|S\$|MX\$|E£|[₦$£€₹¥₵₺₱৳]|\bRs\.?|\bRM(?=\s?\d)|\bRp(?=\s?\d)|zł")
_CUR = r"(?:[A-Z]{3}\s?|KSh\s?|GH₵|R\$|C\$|A\$|[₦$£€₹¥₵₺₱৳]|Rs\.?\s?|RM\s?|Rp\s?)?"
STRICT_AMOUNT_RE = re.compile(
    rf"^[+\-−]?\(?{_CUR}[+\-−]?\d{{1,3}}(?:[,.’'  ]\d{{3}})*[.,]\d{{2}}\)?(?:-|\s?(?:CR|DR|Cr|Dr))?$|"
    rf"^[+\-−]?\(?{_CUR}[+\-−]?\d+[.,]\d{{2}}\)?(?:-|\s?(?:CR|DR|Cr|Dr))?$")
MONTH_WORD = r"(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec|janv|févr|fevr|mars|avr|mai|juin|juil|août|aout|sept|déc|mär|okt|dez|ene|abr|ago|dic|set|out|fev)[a-zé]*\.?"
DATE_TOKEN_RE = re.compile(
    rf"^(\d{{1,2}}[-/.]\d{{1,2}}[-/.]\d{{2,4}}|\d{{4}}[-/.]\d{{1,2}}[-/.]\d{{1,2}}|\d{{1,2}}[-\s.]{MONTH_WORD}[-\s.,]*\d{{2,4}}"
    rf"|{MONTH_WORD}\s+\d{{1,2}},?\s+\d{{4}})", re.I)
LONG_REF_RE = re.compile(r"\d{15,}")
EMPTY_MARKERS = {"", "--", "-", "—", "nan", "none", "null", "n/a", "nat"}
MONTH_FIRST_CURRENCIES = {"USD", "PHP"}  # where an all-ambiguous dd/mm vs mm/dd defaults to month-first

# (bank, whole-word keywords that appear in the statement's own text, home currency or None if multinational)
BANK_SIGNATURES = [
    # Nigeria
    ("ProvidusUnityBank", ["providusunitybank", "providus bank", "providus"], "NGN"),
    ("OPay", ["opay digital", "owealth", "opay"], "NGN"),
    ("PalmPay", ["palmpay", "cashbox"], "NGN"),
    ("Sterling Bank", ["sterling bank plc", "onebank"], "NGN"),
    ("Moniepoint", ["moniepoint"], "NGN"),
    ("Kuda", ["kuda microfinance", "kuda bank", "kuda"], "NGN"),
    ("GTBank", ["guaranty trust", "gtbank", "gtco"], "NGN"),
    ("Access Bank", ["access bank plc", "access bank"], "NGN"),
    ("Zenith Bank", ["zenith bank"], "NGN"),
    ("First Bank", ["first bank of nigeria", "firstbank"], "NGN"),
    ("UBA", ["united bank for africa", "uba plc"], "NGN"),
    ("Wema Bank", ["wema bank", "alat by wema"], "NGN"),
    ("Fidelity Bank", ["fidelity bank plc"], "NGN"),
    ("FCMB", ["first city monument", "fcmb"], "NGN"),
    ("Union Bank", ["union bank of nigeria"], "NGN"),
    ("Stanbic IBTC", ["stanbic ibtc"], "NGN"),
    ("Polaris Bank", ["polaris bank"], "NGN"),
    ("Keystone Bank", ["keystone bank"], "NGN"),
    # Rest of Africa
    ("M-Pesa", ["m-pesa", "mpesa", "safaricom"], "KES"),
    ("Equity Bank", ["equity bank"], None),
    ("KCB", ["kcb bank"], "KES"),
    ("GCB Bank", ["gcb bank"], "GHS"),
    ("Absa", ["absa"], None),
    ("FNB", ["first national bank", "fnb"], "ZAR"),
    ("Capitec", ["capitec"], "ZAR"),
    ("Nedbank", ["nedbank"], "ZAR"),
    ("Standard Bank", ["standard bank"], None),
    ("Ecobank", ["ecobank"], None),
    ("MTN MoMo", ["mtn mobile money", "momo pay"], None),
    # UK and Europe
    ("Barclays", ["barclays"], "GBP"), ("HSBC", ["hsbc"], None), ("Lloyds", ["lloyds bank", "lloyds"], "GBP"),
    ("NatWest", ["natwest"], "GBP"), ("Santander", ["santander"], None), ("Nationwide", ["nationwide building society"], "GBP"),
    ("Monzo", ["monzo"], "GBP"), ("Starling", ["starling bank"], "GBP"), ("Revolut", ["revolut"], None),
    ("Wise", ["transferwise", "wise payments", "wise.com"], None), ("N26", ["n26"], "EUR"),
    ("ING", ["ing bank", "ing-diba", "ing.nl"], "EUR"), ("Deutsche Bank", ["deutsche bank"], "EUR"),
    ("Sparkasse", ["sparkasse"], "EUR"), ("Commerzbank", ["commerzbank"], "EUR"), ("DKB", ["deutsche kreditbank", "dkb"], "EUR"),
    ("BNP Paribas", ["bnp paribas"], "EUR"), ("Société Générale", ["société générale", "societe generale"], "EUR"),
    ("Crédit Agricole", ["crédit agricole", "credit agricole"], "EUR"), ("BBVA", ["bbva"], None),
    ("CaixaBank", ["caixabank"], "EUR"), ("Intesa Sanpaolo", ["intesa sanpaolo"], "EUR"), ("UniCredit", ["unicredit"], "EUR"),
    # Americas
    ("Chase", ["jpmorgan chase", "chase bank", "chase.com"], "USD"), ("Bank of America", ["bank of america"], "USD"),
    ("Wells Fargo", ["wells fargo"], "USD"), ("Citibank", ["citibank", "citi"], None), ("Capital One", ["capital one"], "USD"),
    ("Chime", ["chime"], "USD"), ("TD Bank", ["td bank", "td canada trust"], None), ("RBC", ["royal bank of canada", "rbc"], "CAD"),
    ("Scotiabank", ["scotiabank"], None), ("Nubank", ["nubank", "nu pagamentos"], "BRL"), ("Itaú", ["itaú", "itau"], "BRL"),
    ("Bradesco", ["bradesco"], "BRL"),
    # Asia-Pacific and Middle East
    ("HDFC Bank", ["hdfc bank"], "INR"), ("ICICI Bank", ["icici bank"], "INR"), ("State Bank of India", ["state bank of india"], "INR"),
    ("Axis Bank", ["axis bank"], "INR"), ("Kotak", ["kotak mahindra"], "INR"), ("Standard Chartered", ["standard chartered"], None),
    ("Commonwealth Bank", ["commonwealth bank", "commbank"], "AUD"), ("Westpac", ["westpac"], None), ("ANZ", ["anz bank"], None),
    ("DBS", ["dbs bank"], "SGD"), ("Emirates NBD", ["emirates nbd"], "AED"),
    # Global
    ("PayPal", ["paypal"], None), ("Payoneer", ["payoneer"], "USD"),
]


def clean_text(x) -> str:
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return ""
    return re.sub(r"\s+", " ", str(x).replace("\n", " ")).strip()


def parse_amount(x) -> float | None:
    """Amounts as banks around the world print them -> float (sign kept) or None.
    '5,000.00'  '₦1,356.83'  '-198.00'  '+8000.00'  '(250.00)'  '1.234,56'  '1 234,56 €'  "1'234.50"
    '123.45-'  '50.00 DR'  '£12.40'  'USD 1,000.00'  '−42,10'  '--'"""
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return None
    if isinstance(x, (int, float, np.integer, np.floating)):
        return float(x)
    s = clean_text(x)
    if s.lower() in EMPTY_MARKERS:
        return None
    s = CURRENCY_TOKEN_RE.sub("", s)
    s = s.replace("−", "-").replace("–", "-")
    neg = False
    m = re.search(r"\s*(CR|DR|Cr|Dr|DB)\.?$", s)
    if m:
        neg = m.group(1).upper() in ("DR", "DB")
        s = s[: m.start()]
    s = re.sub(r"[\s  '’]", "", s)
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    if s.endswith("-"):
        neg, s = True, s[:-1]
    if s.startswith("-"):
        neg, s = True, s[1:]
    s = s.lstrip("+")
    if not re.fullmatch(r"[\d.,]*\d[\d.,]*", s):
        return None
    if "," in s and "." in s:          # the later separator is the decimal one
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:                     # '12,50' decimal comma; '1,234' / '1,234,567' thousands
        s = s.replace(",", ".") if re.search(r",\d{1,2}$", s) and s.count(",") == 1 else s.replace(",", "")
    elif s.count(".") > 1 or re.fullmatch(r"\d{1,3}(\.\d{3})+", s):
        s = s.replace(".", "")         # '1.234.567' or '1.234' thousands (banks print 2 decimals)
    try:
        v = float(s)
    except ValueError:
        return None
    return -v if neg else v


def has_sign(x) -> bool:
    s = clean_text(x).replace("−", "-")
    return s.startswith(("+", "-")) or s.endswith("-") or bool(re.search(r"(CR|DR|Cr|Dr)\.?$", s)) \
        or (s.startswith("(") and s.endswith(")"))


def infer_dayfirst(values) -> bool | None:
    """dd/mm vs mm/dd decided from the data: a first part > 12 means day-first, a second part > 12 means
    month-first. None when every date is ambiguous."""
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
    return None


MONTH_TRANSLATE = {  # French, German, Spanish, Portuguese, Italian month words -> English
    "janv": "Jan", "févr": "Feb", "fevr": "Feb", "mars": "Mar", "avr": "Apr", "mai": "May", "juin": "Jun",
    "juil": "Jul", "août": "Aug", "aout": "Aug", "déc": "Dec", "mär": "Mar", "märz": "Mar", "okt": "Oct",
    "dez": "Dec", "ene": "Jan", "abr": "Apr", "ago": "Aug", "dic": "Dec", "set": "Sep", "out": "Oct", "fev": "Feb",
}


def parse_dates(values, dayfirst_default: bool = True) -> pd.Series:
    s = pd.Series([clean_text(v) for v in values], dtype="object")
    s = s.str.replace(r"(?i)\b(" + "|".join(sorted(MONTH_TRANSLATE, key=len, reverse=True)) + r")[a-zé]*\.?",
                      lambda m: MONTH_TRANSLATE.get(m.group(1).lower(), m.group(0)), regex=True)
    df = infer_dayfirst(s)
    dayfirst = dayfirst_default if df is None else df
    iso = s.str.match(r"^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}")
    out = pd.to_datetime(s.where(~iso), dayfirst=dayfirst, errors="coerce", format="mixed")
    if iso.any():
        out = out.where(~iso, pd.to_datetime(s.where(iso), errors="coerce", format="mixed", yearfirst=True))
    return out


def norm_header(h) -> str:
    import unicodedata

    h = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", clean_text(h))
    h = unicodedata.normalize("NFKD", h).encode("ascii", "ignore").decode().lower()
    h = re.sub(r"\((?:[^)]{1,5})\)", "", h)            # '(₦)', '(NGN)', '(EUR)', '(GBP)'
    h = re.sub(r"\b(?:" + CODES.lower() + r")\b", "", h)  # 'Amount GBP'
    h = re.sub(r"[^a-z ]", " ", h)
    return re.sub(r"\s+", " ", h).strip()


HEADER_SYNONYMS = {
    "date": ["trans date", "transaction date", "txn date", "tran date", "posting date", "posted date", "post date",
             "booking date", "completed date", "started date", "date", "trans date time", "transaction time",
             "date time", "buchungstag", "buchungsdatum", "datum", "date operation", "date de l operation", "fecha",
             "fecha operacion", "data", "data movimento", "data contabile", "data operazione"],
    "value_date": ["value date", "val date", "value dt", "valutadatum", "wertstellung", "date de valeur",
                   "fecha valor", "data valuta", "data valor"],
    "description": ["description", "transaction description", "narration", "remarks", "transaction detail",
                    "transaction details", "details", "payment type and details", "particulars", "narrative", "memo",
                    "verwendungszweck", "buchungstext", "libelle", "libelle operation", "concepto", "descripcion",
                    "descricao", "historico", "descrizione", "causale", "omschrijving"],
    "payee": ["name", "payee", "merchant", "counterparty", "counter party", "beneficiary", "payee name",
              "beguenstigter zahlungspflichtiger", "beguenstigter", "auftraggeber empfanger", "name zahlungsbeteiligter",
              "beneficiaire", "tiers", "beneficiario"],
    "debit": ["debit", "debits", "money out", "withdrawal", "withdrawals", "debit amount", "withdrawal amount", "dr",
              "out", "paid out", "outflow", "spent", "soll", "ausgang", "cargo", "cargos", "debito", "addebiti", "dare"],
    "credit": ["credit", "credits", "money in", "deposit", "deposits", "credit amount", "deposit amount", "cr", "in",
               "paid in", "inflow", "received", "haben", "eingang", "abono", "abonos", "credito", "accrediti", "avere"],
    "amount": ["amount", "transaction amount", "amt", "betrag", "umsatz", "montant", "importe", "valor", "importo",
               "bedrag", "local amount"],
    "balance": ["balance", "balance after", "running balance", "running bal", "available balance", "bal",
                "balance after transaction", "saldo", "kontostand", "solde", "saldo disponible", "saldo contabile"],
    "reference": ["reference", "transaction reference", "transaction id", "ref", "ref no", "reference number",
                  "session id", "trans ref", "transaction ref", "ref number", "payment reference", "referenz",
                  "fitid", "check or slip", "cheque number", "check number"],
    "currency": ["currency", "wahrung", "devise", "moneda", "divisa", "moeda", "valuta"],
    "fee": ["fee", "fees", "transaction fee"],
    "direction": ["dr cr", "cr dr", "debit credit", "credit debit", "d c", "af bij", "soll haben", "dc", "drcr", "credit or debit"],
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
        if field_ not in mapping and field_ not in ("payee", "fee", "currency", "direction"):
            for i, h in enumerate(normed):
                if h and i not in mapping.values() and any(h.startswith(w + " ") for w in words):
                    mapping[field_] = i
                    break
    return mapping


def header_ok(m: dict) -> bool:
    return "date" in m and ("description" in m or "payee" in m) and (("debit" in m and "credit" in m) or "amount" in m)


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
    currency: str = ""

    @property
    def key(self) -> str:
        return f"{self.bank}|{self.account_number}|{self.account_type}" + (f"|{self.currency}" if self.currency else "")


TXN_COLS = ["date", "description", "debit", "credit", "balance", "reference", "row", "currency", "date_raw"]
DEBIT_WORDS = {"dr", "debit", "d", "af", "withdrawal", "out", "soll", "s", "cargo", "debito", "db"}
CREDIT_WORDS = {"cr", "credit", "c", "bij", "deposit", "in", "haben", "h", "abono", "credito"}


def rows_to_txns(rows: list[list], header_map: dict | None) -> pd.DataFrame:
    """Turn raw table rows into transactions. Uses the header mapping when the row has the header's
    width; otherwise infers each cell's role from its content (date, signed amount, text, reference)."""
    width = header_map.pop("_width") if header_map and "_width" in header_map else None
    recs = []
    for r in rows:
        cells = [c for c in r]
        rec = {"date_raw": None, "description": "", "debit": None, "credit": None, "balance": None,
               "reference": "", "signed": None, "currency": "", "fee": None}
        if header_map and (width is None or len(cells) == width):
            g = lambda k: cells[header_map[k]] if k in header_map and header_map[k] < len(cells) else None
            rec["date_raw"] = g("date")
            payee, desc = clean_text(g("payee")), clean_text(g("description"))
            rec["description"] = (payee + " " + desc).strip() if payee and payee.lower() not in desc.lower() else (desc or payee)
            rec["reference"] = re.sub(r"\s+", "", clean_text(g("reference")))
            rec["currency"] = clean_text(g("currency")).upper()[:3] if "currency" in header_map else ""
            if "debit" in header_map:
                d, c = parse_amount(g("debit")), parse_amount(g("credit"))
                rec["debit"] = abs(d) if d else None
                rec["credit"] = abs(c) if c else None
                if rec["debit"] is None and rec["credit"] is None and "amount" in header_map:
                    a = parse_amount(g("amount"))
                    if a is not None:
                        rec["signed"] = a
            else:
                a = parse_amount(g("amount"))
                if a is not None:
                    rec["signed"] = a
                    if "direction" in header_map and a > 0 and not has_sign(g("amount")):
                        w = norm_header(g("direction"))
                        if w in DEBIT_WORDS:
                            rec["signed"] = -a
                        elif w not in CREDIT_WORDS:
                            rec["_unsigned"] = a
                            rec["signed"] = None
            rec["balance"] = parse_amount(g("balance"))
            fee = parse_amount(g("fee")) if "fee" in header_map else None
            rec["fee"] = abs(fee) if fee else None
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
        if rec["fee"]:  # fee shown in its own column (e.g. Revolut): becomes its own transaction
            fee_rec = dict(rec, debit=rec["fee"], credit=None, signed=None, description=f"Fee: {rec['description']}")
            fee_rec.pop("_unsigned", None)
            if rec["balance"] is not None:
                rec = dict(rec, balance=rec["balance"] + rec["fee"])
            recs.extend([rec, fee_rec])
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
_AMT = r"[:\-]?\s*(?:[A-Z]{3}|[₦$£€₹¥₵₺₱৳]|KSh|R\$|GH₵)?\s*(-?\(?[\d.,'’ ]*\d[.,]\d{2}\)?(?:\s?(?:CR|DR))?)"
OPEN_LBL = (r"(?:opening\s*bal(?:ance)?\.?|beginning\s*balance|starting\s*balance|start\s*balance|previous\s*balance|"
            r"balance\s*brought\s*forward|brought\s*forward|balance\s*b/f|solde\s*(?:initial|pr[ée]c[ée]dent|de\s*d[ée]but|ancien)|"
            r"anfangssaldo|alter\s*kontostand|saldo\s*(?:inicial|anterior|iniziale))")
CLOSE_LBL = (r"(?:closing\s*bal(?:ance)?\.?|ending\s*balance|end\s*balance|new\s*balance|balance\s*carried\s*forward|"
             r"carried\s*forward|balance\s*c/f|solde\s*(?:final|nouveau|de\s*fin)|endsaldo|neuer\s*kontostand|"
             r"saldo\s*(?:final|actual|finale))")
DEBIT_LBL = (r"(?:total\s*debits?|total\s*money\s*out|total\s*withdrawals?|total\s*paid\s*out|total\s*outgoings|"
             r"total\s*payments\s*out|payments\s*out|withdrawals\s*(?:and|&)\s*(?:other\s*)?(?:debits|subtractions)|total\s*des\s*d[ée]bits|"
             r"summe\s*soll|total\s*cargos)")
CREDIT_LBL = (r"(?:total\s*credits?|total\s*money\s*in|total\s*deposits?|total\s*paid\s*in|total\s*incomings|"
              r"total\s*payments\s*in|payments\s*in|deposits\s*(?:and|&)\s*(?:other\s*)?(?:additions|credits)|total\s*des\s*cr[ée]dits|"
              r"summe\s*haben|total\s*abonos)")
META_PATTERNS = {
    "opening_balance": OPEN_LBL + r"\s*" + _AMT,
    "closing_balance": CLOSE_LBL + r"\s*" + _AMT,
    "total_debit": DEBIT_LBL + r"\s*" + _AMT,
    "total_credit": CREDIT_LBL + r"\s*" + _AMT,
    "debit_count": r"(?:deb(?:it)?\.?\s*count|number\s*of\s*(?:debits|withdrawals))\s*[:\-]?\s*(\d+)",
    "credit_count": r"(?:cred(?:it)?\.?\s*count|number\s*of\s*(?:credits|deposits))\s*[:\-]?\s*(\d+)",
    "account_number": r"(?:acc(?:ount)?\.?\s*(?:no|number|num)\.?|a/c\s*no\.?|iban|kontonummer|num[ée]ro\s*de\s*compte)\s*[:\-]?\s*([A-Z]{0,2}\d[\d \-]{6,30}\d)",
    "period": r"(?:period|statement\s*period|for\s*the\s*period|zeitraum|p[ée]riode|periodo)\s*[:\-]?\s*(?:from\s*)?([0-9A-Za-zé/\-., ]{6,30}?\d{4})\s*(?:-|–|to|au|bis|al|a)\s*([0-9A-Za-zé/\-., ]{6,30}?\d{4})",
    "start_date": r"(?:start|from)\s*date\s*[:\-]?\s*(\d{1,2}[-/.]\d{1,2}[-/.]\d{4}|\d{4}-\d{2}-\d{2})",
    "end_date": r"(?:end|to)\s*date\s*[:\-]?\s*(\d{1,2}[-/.]\d{1,2}[-/.]\d{4}|\d{4}-\d{2}-\d{2})",
    "account_name": r"(?:cust(?:omer)?\.?\s*name|account\s*name|account\s*holder)\s*[:\-]?\s*([A-Z][A-Za-z .'\-]{3,60}?)(?:\s{2,}|\s+(?:START|ADDRESS|ACCOUNT|PHONE|\n)|$)",
    "account_type": r"acc(?:ount)?\.?\s*type\s*[:\-]?\s*([A-Za-z /]{3,30}?)(?:\s{2,}|\s+CLOSING|\s+PERIOD|\n|$)",
}


def extract_meta(text: str) -> dict:
    meta = {}
    for k, pat in META_PATTERNS.items():
        m = re.search(pat, text, flags=re.IGNORECASE)
        if not m:
            continue
        if k in ("opening_balance", "closing_balance", "total_debit", "total_credit"):
            v = parse_amount(m.group(1))
            if v is not None:
                meta[k] = v
        elif k in ("debit_count", "credit_count"):
            meta[k] = int(m.group(1))
        elif k == "account_number":
            meta[k] = re.sub(r"[\s\-]", "", m.group(1))
        elif k == "period":
            meta["period_start"], meta["period_end"] = m.group(1).strip(" ,."), m.group(2).strip(" ,.")
        elif k == "start_date":
            meta["period_start"] = m.group(1)
        elif k == "end_date":
            meta["period_end"] = m.group(1)
        else:
            meta[k] = clean_text(m.group(1))
    return meta


def _has_word(text: str, w: str) -> bool:
    return re.search(rf"(?<![a-z0-9]){re.escape(w)}(?![a-z0-9])", text) is not None


def detect_bank(text: str, file_name: str = "") -> str:
    t = (text + " " + file_name).lower()
    for bank, words, _ in BANK_SIGNATURES:
        if any(_has_word(t, w) for w in words):
            return bank
    return "Unknown bank"


def bank_currency(bank: str) -> str | None:
    return next((c for b, _, c in BANK_SIGNATURES if b == bank), None)


def detect_bank_from_txns(df: pd.DataFrame) -> str | None:
    """Fallback when the file has no header text (e.g. a bare CSV): look at the outgoing narrations,
    which often name the sending app ('OneBank Transfer from …' is Sterling's app)."""
    if df.empty:
        return None
    out = df[df.debit.notna()].description.str.lower()
    for bank, words, _ in BANK_SIGNATURES:
        if len(out) and out.apply(lambda s: any(_has_word(s, w) for w in words)).mean() > 0.4:
            return bank
    return None


SYMBOL_TO_CODE = {"₦": "NGN", "£": "GBP", "€": "EUR", "₹": "INR", "KSh": "KES", "GH₵": "GHS", "₵": "GHS", "R$": "BRL",
                  "C$": "CAD", "A$": "AUD", "NZ$": "NZD", "HK$": "HKD", "S$": "SGD", "MX$": "MXN", "₺": "TRY",
                  "₱": "PHP", "৳": "BDT", "E£": "EGP", "zł": "PLN", "$": "USD", "¥": "JPY"}


def detect_currency(text: str) -> str | None:
    """Most frequent currency code or symbol in the statement's text."""
    counts = defaultdict(int)
    for m in re.finditer(rf"\b({CODES})\b", text):
        counts[m.group(1)] += 3  # explicit codes are stronger evidence than symbols
    for sym, code in sorted(SYMBOL_TO_CODE.items(), key=lambda kv: -len(kv[0])):
        n = text.count(sym)
        if n:
            counts[code] += n
            text = text.replace(sym, " ")
    return max(counts, key=counts.get) if counts else None


# ============================================================================ readers
def read_ofx(data: bytes, file_name: str) -> list[Statement]:
    """OFX / QFX (Money, Quicken, most US/UK/Canadian banks' 'download for software' option)."""
    t = data.decode("utf-8", errors="ignore")
    tag = lambda name, s: (re.search(rf"<{name}>([^<\r\n]+)", s, re.I) or [None, ""])[1].strip()
    out = []
    blocks = re.split(r"<STMTRS>|<CCSTMTRS>", t, flags=re.I)[1:] or [t]
    for blk in blocks:
        recs = []
        for i, tr in enumerate(re.findall(r"<STMTTRN>(.*?)(?:</STMTTRN>|(?=<STMTTRN>)|</BANKTRANLIST>)", blk, re.I | re.S)):
            amt = parse_amount(tag("TRNAMT", tr))
            d = tag("DTPOSTED", tr)[:8]
            if amt is None or len(d) < 8:
                continue
            desc = " ".join(x for x in (tag("NAME", tr), tag("MEMO", tr)) if x)
            recs.append({"date": pd.Timestamp(f"{d[:4]}-{d[4:6]}-{d[6:8]}"), "description": desc,
                         "debit": -amt if amt < 0 else np.nan, "credit": amt if amt > 0 else np.nan, "balance": np.nan,
                         "reference": tag("FITID", tr) or tag("CHECKNUM", tr), "row": i, "currency": "", "date_raw": d})
        if not recs:
            continue
        cur = tag("CURDEF", blk).upper() or None
        acct = tag("ACCTID", blk) or file_name
        meta = {}
        bal = parse_amount(tag("BALAMT", (re.search(r"<LEDGERBAL>(.*?)(?:</LEDGERBAL>|<AVAILBAL>|$)", blk, re.I | re.S) or [None, ""])[1]))
        if bal is not None:
            meta["closing_balance_stated"] = bal
        s0, s1 = tag("DTSTART", blk)[:8], tag("DTEND", blk)[:8]
        if len(s0) == 8 and len(s1) == 8:
            meta["period_start"], meta["period_end"] = f"{s0[:4]}-{s0[4:6]}-{s0[6:8]}", f"{s1[:4]}-{s1[4:6]}-{s1[6:8]}"
        org = tag("ORG", t)
        bank = detect_bank(org + " " + t[:2000], file_name)
        if bank == "Unknown bank" and org:
            bank = org.title()
        typ = (tag("ACCTTYPE", blk) or ("Credit card" if "CCSTMTRS" in blk.upper() or "<CCACCTFROM>" in blk.upper() else "Account")).title()
        st = Statement(file_name, bank, acct, typ, "", pd.DataFrame(recs), meta, currency=cur or "")
        out.append(st)
    return out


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
    if hdr_i is not None:  # header names can identify the bank too (e.g. 'TransferWise ID')
        top_text += "\n" + "  ".join(clean_text(c) for c in rows[hdr_i] if clean_text(c))
    # key/value cells (Excel exports often put labels and values in neighbouring cells)
    for r in rows[: (hdr_i or 0)]:
        cells = [clean_text(c) for c in r]
        for j, c in enumerate(cells[:-1]):
            if not c:
                continue
            val = next((v for v in cells[j + 1:] if v), "")
            lk = c.lower().strip(": ")
            labelled = next((k for k, lbl in (("opening_balance", OPEN_LBL), ("closing_balance", CLOSE_LBL),
                                              ("total_debit", DEBIT_LBL), ("total_credit", CREDIT_LBL))
                             if re.fullmatch(lbl, lk)), None)
            if labelled and parse_amount(val) is not None:
                meta[labelled] = parse_amount(val)
            elif lk in ("debit count", "credit count"):
                try:
                    meta[lk.replace(" ", "_")] = int(float(val))
                except ValueError:
                    pass
            elif lk in ("account number", "account no", "account no.", "iban", "account"):
                meta["account_number"] = re.sub(r"[\s\-]", "", val)
            elif lk in ("currency", "account currency"):
                meta["currency"] = val.upper()[:3]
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


def leading_date(words: list[dict]) -> tuple[str, int] | None:
    """A date at the start of a line, spread over up to 3 words ('05 Jan 2026', 'Jan 5, 2026', '16-02-2026')."""
    for k in (3, 2, 1):
        if len(words) < k:
            continue
        s = " ".join(w["text"] for w in words[:k])
        m = DATE_TOKEN_RE.match(s)
        if m and m.end() == len(s):
            return s, k
    return None


HEADER_COLS = [  # (column, words or two-word phrases that name it in a statement's header row)
    ("debit", ("paid out", "money out", "withdrawals", "withdrawal", "debits", "debit", "debit amount", "soll", "débit",
               "débits", "cargo", "cargos", "debito", "dare", "out")),
    ("credit", ("paid in", "money in", "deposits", "deposit", "credits", "credit", "lodgement", "lodgements", "haben",
                "crédit", "crédits", "abono", "abonos", "credito", "avere", "in")),
    ("balance", ("balance", "solde", "saldo", "kontostand")),
]
DESC_WORDS = ("remarks", "narration", "description", "details", "particulars", "payment", "transaction", "libellé",
              "verwendungszweck", "concepto", "descrição", "descrizione", "narrative")


def read_pdf_text(pdf) -> pd.DataFrame:
    """Text-only statements: rebuild rows from word positions. A row is anchored by a date at the left (or, for
    statements that print the date once per day, by amounts on a line under the same date); description lines
    above and below attach to the nearest anchor; amounts go to the debit/credit/balance column whose header is
    closest; a direction left ambiguous is settled later from the running balance."""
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
            found = {}
            if re.search(r"\b(date|datum|fecha|data)\b", low):
                i = 0
                while i < len(ws):
                    one = ws[i]["text"].lower().strip(":")
                    two = (one + " " + ws[i + 1]["text"].lower()) if i + 1 < len(ws) else ""
                    hit = None
                    for col, names in HEADER_COLS:
                        if two in names:
                            hit, span = col, (ws[i]["x0"], ws[i + 1]["x1"])
                            i += 1
                            break
                        if one in names and len(one) > 3 or one in names and col == "balance":
                            hit, span = col, (ws[i]["x0"], ws[i]["x1"])
                            break
                    if hit and hit not in found:
                        found[hit] = (span[0] + span[1]) / 2
                    elif one in DESC_WORDS and "desc" not in found:
                        found["desc"] = ws[i]["x0"]
                    i += 1
            if "debit" in found and "credit" in found:
                cols = {k: v for k, v in found.items() if k in ("debit", "credit", "balance")}
                desc_x = found.get("desc")
                date_x = ws[0]["x0"]
                page_lines = []  # everything above the header is the statement's title block
                continue
            if cols is None:
                continue
            if re.match(r"^(total (debit|credit|money|paid|deposits|withdrawals)|deb\. count|disclaimer|closing balance|"
                        r"opening balance|balance carried forward|carried forward|ending balance|new balance)", low):
                stop = True
                break
            if re.match(r"^(balance brought forward|brought forward|beginning balance|start balance|previous balance)", low):
                continue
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

    amount_x = min(cols.values()) - 60
    anchors, frags, last_date = [], [], None
    for ln in stream:
        ld = leading_date(ln["words"])
        has_amt = any(STRICT_AMOUNT_RE.match(w["text"]) and w["x0"] > amount_x for w in ln["words"])
        if ld and ln["words"][0]["x0"] <= (date_x or 0) + 25:
            last_date = ld[0]
            ln["date"], ln["skip"] = ld
            anchors.append(ln)
        elif has_amt and last_date:  # same-day transaction printed without repeating the date
            ln["date"], ln["skip"] = last_date, 0
            anchors.append(ln)
        else:
            frags.append(ln)
    recs = []
    for a in anchors:
        ws = a["words"][a["skip"]:]
        if a["skip"] and len(ws) and DATE_TOKEN_RE.fullmatch(ws[0]["text"]):
            ws = ws[1:]  # value date column
        amounts = [w for w in ws if STRICT_AMOUNT_RE.match(w["text"]) and w["x0"] > max(amount_x, (desc_x or 0) + 40)]
        desc_words = [w for w in ws if w not in amounts]
        rec = {"date_raw": a["date"], "debit": None, "credit": None, "balance": None,
               "parts": [(a["y"], " ".join(w["text"] for w in desc_words))], "y": a["y"]}
        for w in amounts:
            cx = (w["x0"] + w["x1"]) / 2
            col = min(cols, key=lambda k: abs(cols[k] - cx))
            v = parse_amount(w["text"])
            if v is not None and rec[col] is None:
                rec[col] = abs(v)
        if rec["debit"] is None and rec["credit"] is None:
            continue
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
                    "row": i, "currency": ""})
    df = pd.DataFrame(out)
    df["date"] = parse_dates(df["date_raw"])
    return df[df.date.notna()][TXN_COLS]


def read_csv_any(data: bytes) -> pd.DataFrame:
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return pd.read_csv(io.BytesIO(data), header=None, dtype=object, sep=None, engine="python", encoding=enc,
                               on_bad_lines="skip")
        except UnicodeDecodeError:
            continue
    raise ValueError("unreadable text encoding")


def read_statement(file_name: str, data: bytes) -> list[Statement]:
    """Parse one uploaded file into one or more account statements (an Excel file or a multi-currency
    export can hold several)."""
    name = file_name.lower()
    out: list[Statement] = []
    texts: list[str] = []
    if name.endswith((".ofx", ".qfx")) or data[:200].lstrip().upper().startswith((b"OFXHEADER", b"<OFX", b"<?XML")) and b"<OFX" in data[:2000].upper():
        out = read_ofx(data, file_name)
        texts = [""] * len(out)
    elif name.endswith(".pdf"):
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
        texts.append(first + "\n" + last)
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
            generic = re.fullmatch(r"(?i)(sheet|feuil|tabelle|hoja|foglio|planilha|blad)\s*\d*", str(sheet).strip())
            acct_type = meta.get("account_type") or ("Account" if generic else str(sheet).replace("Transactions", "").strip())
            out.append(Statement(file_name, bank, meta.get("account_number", ""), acct_type,
                                 meta.get("account_name", ""), txns, meta))
            texts.append(top)
        for st_ in out:
            if st_.bank == "Unknown bank" and file_bank != "Unknown bank":
                st_.bank = file_bank
    elif name.endswith((".csv", ".txt", ".tsv")):
        raw = read_csv_any(data)
        txns, meta, top = read_tabular(raw)
        txns = resolve_directions(txns, meta.get("opening_balance"))
        bank = detect_bank(top, file_name)
        if bank == "Unknown bank":
            bank = detect_bank_from_txns(txns) or bank
        masked = re.search(r"\d{3,}[xX*]{2,}", file_name)
        acct = meta.get("account_number") or (masked.group(0) if masked else file_name.rsplit(".", 1)[0])
        out.append(Statement(file_name, bank, acct, meta.get("account_type", "") or "Account",
                             meta.get("account_name", ""), txns, meta))
        texts.append(top)

    final: list[Statement] = []
    for s, text in zip(out, texts or [""] * len(out)):
        t = s.txns
        # currency: per-row column > stated on the statement > most frequent symbol/code > the bank's home currency
        row_cur = t["currency"].fillna("").astype(str).str.upper().str.strip() if "currency" in t else pd.Series(dtype=str)
        row_cur = row_cur.where(row_cur.str.fullmatch(r"[A-Z]{3}"), "")
        fallback = (s.currency or s.meta.get("currency") or detect_currency(text) or bank_currency(s.bank) or "").upper()
        if not t.empty:
            t["currency"] = row_cur.where(row_cur != "", fallback) if len(row_cur) else fallback
            # dd/mm vs mm/dd: if every date was ambiguous, use the convention of the account's currency
            if "date_raw" in t and infer_dayfirst(t["date_raw"].astype(str)) is None:
                cur0 = t["currency"].mode().iloc[0] if len(t) else fallback
                if cur0 in MONTH_FIRST_CURRENCIES and t["date_raw"].astype(str).str.match(r"^\s*\d{1,2}[-/.]\d{1,2}[-/.]").any():
                    t["date"] = parse_dates(t["date_raw"], dayfirst_default=False)
        curs = sorted(c for c in t["currency"].unique() if c) if not t.empty else []
        if len(curs) > 1:  # a multi-currency export (e.g. Wise, Revolut): one account per currency
            for c in curs:
                part = t[t.currency == c].copy()
                part["row"] = np.arange(len(part))
                meta = {k: v for k, v in s.meta.items() if k.startswith("period")}
                final.append(Statement(s.file_name, s.bank, s.account_number, s.account_type, s.account_name,
                                       part, meta, list(s.notes), currency=c))
        else:
            s.currency = curs[0] if curs else fallback
            final.append(s)
    for s in final:
        if not s.txns.empty:
            s.txns["reference"] = s.txns["reference"].fillna("").astype(str)
            sess = s.txns["description"].astype(str).str.extract(r"(\d{20,})", expand=False).fillna("")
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
    return final


# ============================================================================ reconciliation engine
CHARGE_RE = re.compile(
    r"^\s*(commission|vat|stamp duty|misc\.? sms|sms)\b|stamp duty|sms (alert|notification)|notification charge|"
    r"alert charge|maintenance (fee|charge)|\bemtl\b|transfer (fee|charge)|\bcot\b|card (maintenance|issuance)|"
    r"^(nip |nibss |transfer |service |maintenance |bank |account |card )?charges?\b|\b(bank|nip|service|transfer|"
    r"maintenance|account|card|alert|sms) charges?\b|\bchg\b|\bcomm\b|electronic money transfer levy|^fee:|monthly (account )?fee|account fee|"
    r"service fee|overdraft (fee|interest)|foreign transaction fee|non-sterling|atm fee|bank fee|wire fee|"
    r"kontoführung|entgelt|frais|cotisation|comisi[oó]n|tarifa|commissione|tarifa banc[aá]ria",
    re.IGNORECASE)


def _rx(words: str) -> re.Pattern:
    return re.compile(r"(?<![a-z0-9])(?:" + words + r")(?![a-z0-9])", re.I)


# (category, regex, applies to: "out" money out only, "in" money in only, "both")
CATEGORY_RULES = [
    ("Salary & wages", _rx(r"salary|salaries|payroll|wages|stipend|pay ?slip|gehalt|lohn|salaire|n[oó]mina|sal[aá]rio|stipendio|bgc .{0,40}salary"), "in"),
    ("Business income", _rx(r"invoice|upwork|fiverr|toptal|stripe payout|stripe transfer|paystack settlement|flutterwave settlement|pos settlement|sales proceeds|payout from|shopify payout|etsy"), "in"),
    ("Refunds", _rx(r"refund|reversal|reversed|cashback|chargeback|r[uü]ckerstattung|remboursement|reembolso"), "in"),
    ("Rent & housing", _rx(r"rent|landlord|mortgage|estate dues?|hoa|housing|caretaker|agency fee|miete|loyer|alquiler|aluguel|affitto"), "out"),
    ("Groceries", _rx(r"grocery|groceries|supermarket|supermarkt|tesco|sainsbury'?s?|asda|aldi|lidl|morrisons|waitrose|co-?op food|walmart|kroger|costco|whole foods|trader joe'?s?|safeway|publix|carrefour|auchan|leclerc|intermarch[eé]|rewe|edeka|kaufland|penny|netto|spar|shoprite|justrite|ebeano|market square|foodco|food ?co|game stores|checkers|pick n pay|woolworths|coles|naivas|quickmart|carrefour|dmart|big bazaar|reliance (fresh|smart)|mercadona|continente|pingo doce|lulu|market"), "out"),
    ("Eating out & delivery", _rx(r"restaurant|restaurante|ristorante|cafe|caf[eé]|coffee|starbucks|costa|pret( a manger)?|mcdonald'?s?|kfc|burger king|subway|domino'?s?|pizza|chicken republic|mr biggs|tantali[sz]ers|kilimanjaro|cold stone|chowdeck|glovo|jumia food|deliveroo|uber ?eats|doordash|grubhub|just ?eat|bolt food|swiggy|zomato|nando'?s|debonairs|food concepts|bakery|eatery|bistro|bar|pub|suya|shawarma|takeaway"), "out"),
    ("Transport & fuel", _rx(r"uber(?! ?eats)|bolt(?! food)|lyft|taxi|indrive|fuel|petrol|gasoline|filling station|gas station|shell|chevron|exxon|mobil|bp|total ?energies|oando|conoil|ardova|nipco|tfl|metro|train|rail|bus fare|transport|toll|parking|brt|lagride|9jaride|gojek|grab|careem|ola cabs|blablacar|sncf|deutsche bahn|renfe"), "out"),
    ("Airtime & phone", _rx(r"airtime|data bundle|data purchase|mobile data|top ?up|recharge|mtn|glo|airtel|9mobile|vodafone|verizon|at&t|t-mobile|safaricom|jio|phone bill|mobile bill"), "out"),
    ("Utilities & bills", _rx(r"electricity|electric|prepaid meter|prepaid|token|bill|bills|water|gas bill|ikedc|ekedc|aedc|ibedc|phed|eedc|kwh|internet|broadband|wifi|spectranet|starlink|utility|utilities|british gas|octopus energy|thames water|edf|e\.on|pg&e|con edison|eskom|kplc|ecg"), "out"),
    ("Subscriptions & streaming", _rx(r"netflix|spotify|apple\.com|apple services|itunes|icloud|google (play|storage|one)|youtube|prime video|amazon prime|disney|showmax|dstv|gotv|startimes|hbo|hulu|deezer|audible|boomplay|chatgpt|openai|anthropic|claude\.ai|canva|adobe|microsoft 365|office 365|dropbox|linkedin|patreon|subscription|membership"), "out"),
    ("Betting & gambling", _rx(r"bet9ja|sportybet|betking|1xbet|bet365|betway|nairabet|merrybet|msport|bangbet|paddy ?power|william hill|ladbrokes|draftkings|fanduel|lottery|lotto|casino|betting|bet"), "out"),
    ("Shopping", _rx(r"amazon|jumia|konga|ebay|aliexpress|temu|shein|zara|h&m|primark|ikea|argos|john lewis|best buy|target|mall|boutique|store|shop|slot ltd|game"), "out"),
    ("Health", _rx(r"pharmacy|pharma|chemist|hospital|clinic|medical|doctor|dental|dentist|optician|health|hmo|boots|cvs|walgreens|medplus|diagnostic|apotheke|pharmacie|farmacia"), "out"),
    ("Education", _rx(r"school|schools|tuition|fees|university|college|course|udemy|coursera|exam|waec|jamb|neco|books?|bookshop|training|academy|lesson"), "out"),
    ("Fitness & personal care", _rx(r"gym|fitness|salon|barber|barbing|spa|beauty|cosmetics?|hair|nails"), "out"),
    ("Travel", _rx(r"airline|airlines|airways|flight|air peace|arik|ibom air|united nigeria|emirates|qatar airways|british airways|ryanair|easyjet|delta|lufthansa|hotel|airbnb|booking\.com|expedia|travel|vfs|visa fee"), "out"),
    ("Giving & donations", _rx(r"tithe|tithes|offering|church|mosque|donation|donate|charity|zakat|sadaqah|ministry|gofundme|crowdfund"), "out"),
    ("Insurance", _rx(r"insurance|assurance|axa|leadway|aiico|allianz|aviva|geico|prudential|metlife"), "out"),
    ("Taxes & government", _rx(r"tax|taxes|hmrc|irs|firs|lirs|council tax|government|licen[cs]e|vehicle registration|frsc|immigration|passport"), "out"),
    ("Family & support", _rx(r"upkeep|allowance|pocket money|family support|feeding money|mum|mom|dad|mother|father|wife|husband"), "out"),
    ("Cash withdrawal", _rx(r"atm|cash withdrawal|cash wdl|cash wd|withdrawal at|bargeldauszahlung|retrait"), "out"),
    ("Loans & debt", _rx(r"loan|repayment|debt|credit card payment|card repayment|klarna|afterpay|clearpay|affirm|carbon|fairmoney|palmcredit|branch|renmoney|easybuy|bnpl"), "both"),
    ("Card & POS", _rx(r"pos|card purchase|web purchase|online purchase|merchant|paystack|flutterwave|vis|visa purchase|mastercard|debit card|card payment|kartenzahlung|carte"), "out"),
]
POCKET_RE = re.compile(
    r"auto-?\s?save|spend\s*&\s*save|cashbox|owealth|safebox|target savings|fixed deposit|piggy|savings pocket|"
    r"savings pot|\bpot transfer|\bto pot\b|\bfrom pot\b|\bvault\b|round ?ups?|save the change|savings space|"
    r"save to|savings goal|goal deposit|moved to savings|transfer to savings|transfer from savings|from savings|"
    r"to savings|space transfer|piggyvest|cowrywise|risevest|bamboo|chaka|tagesgeld|livret|sparbuch", re.I)
TRANSFER_RE = re.compile(
    r"transfer|received from|send to|sent to|sent money|received money|\bnip\b|\btrf\b|\bfrom\b|\bto\b|virement|"
    r"[uü]berweisung|transferencia|transfer[eê]ncia|bonifico|faster payment|\bfps\b|\bbacs\b|zelle|venmo|cash app|"
    r"e-transfer|interac|\bsepa\b|\bwire\b|standing order|\bso\b|m-pesa|mpesa|momo", re.I)
INTERNAL_CATS = {"Internal transfer", "Own savings pocket", "Own account (other side not uploaded)"}
INCOME_CATS = ["Salary & wages", "Business income", "Refunds", "Interest income", "Transfer in", "Other income"]
BUDGET_GROUPS = {  # how each spending category is treated when planning a budget
    "Needs": ["Rent & housing", "Groceries", "Transport & fuel", "Utilities & bills", "Airtime & phone", "Health",
              "Education", "Insurance", "Taxes & government", "Family & support"],
    "Wants": ["Eating out & delivery", "Subscriptions & streaming", "Shopping", "Fitness & personal care", "Travel",
              "Betting & gambling"],
    "Giving": ["Giving & donations"],
    "Debt & fees": ["Loans & debt", "Bank charges", "Interest paid"],
    "Unsorted": ["Transfer out", "Card & POS", "Cash withdrawal", "Other spending"],
}
CATEGORY_GROUP = {c: g for g, cs in BUDGET_GROUPS.items() for c in cs}
ALL_CATEGORIES = INCOME_CATS + [c for cs in BUDGET_GROUPS.values() for c in cs] + sorted(INTERNAL_CATS)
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


def consolidate(statements: list[Statement], labels: dict[str, str], rates: dict[str, float] | None = None,
                base: str = "") -> tuple[pd.DataFrame, int]:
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
        cur = s.currency or base
        t["currency"] = cur
        t["fx"] = 1.0 if not cur or cur == base else float((rates or {}).get(cur, 1.0))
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
            if c.account_key == d.account_key or (d.currency and c.currency and d.currency != c.currency):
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
                      "amount": d.debit, "currency": d.currency, "confidence": "High" if score >= 95 else "Medium", "evidence": ev,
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
            cat = next((name for name, rx, side in CATEGORY_RULES if rx.search(desc)
                        and (side == "both" or (side == "out") == is_debit)), None)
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
    fx = tx["fx"] if "fx" in tx else 1.0
    tx["money_in"] = tx.credit.fillna(0.0) * fx      # in the reporting currency
    tx["money_out"] = tx.debit.fillna(0.0) * fx
    tx["group"] = [("Income" if mi > 0 else "") if c in INCOME_CATS else
                   ("Internal" if c in INTERNAL_CATS else CATEGORY_GROUP.get(c, "Unsorted"))
                   for c, mi in zip(tx.category, tx.money_in)]
    return tx


def statement_checks(s: Statement) -> dict:
    """Integrity of one statement: totals and counts against what the bank printed, opening + credits − debits
    = closing, and running-balance continuity row by row."""
    t, m = s.txns, s.meta
    res = {"file": s.file_name, "bank": s.bank, "account": s.key, "rows": len(t), "currency": s.currency}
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
        per_acct.append({"account": acc, "bank": g.bank.iloc[0], "currency": g.currency.iloc[0],
                         "transactions": len(g), "first": g.date.min(),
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


# ============================================================================ spend quality (good / watch / bad)
QUALITY_PRIOR = {  # starting point from what the money was for: +good, 0 discretionary, −avoidable
    **{c: 0.6 for c in ["Rent & housing", "Groceries", "Utilities & bills", "Health", "Education", "Insurance",
                        "Taxes & government", "Transport & fuel", "Airtime & phone", "Family & support",
                        "Giving & donations", "Loans & debt"]},
    **{c: 0.0 for c in ["Eating out & delivery", "Shopping", "Subscriptions & streaming", "Travel",
                        "Fitness & personal care", "Transfer out", "Card & POS", "Cash withdrawal", "Other spending"]},
    **{c: -0.8 for c in ["Betting & gambling", "Bank charges", "Interest paid"]},
}
PRIOR_REASON = {0.6: "essential or building your future", 0.0: "discretionary", -0.8: "avoidable cost"}
# Words that carry a money meaning in narrations and the notes people type on transfers (VADER scale −4..+4)
FINANCE_LEXICON = {
    # positive: essentials, the future, care for others
    "save": 2.0, "saving": 2.0, "savings": 2.0, "invest": 2.5, "investment": 2.5, "pension": 2.0, "retirement": 2.0,
    "emergency": 1.0, "tuition": 2.0, "school": 1.5, "schoolfees": 2.0, "books": 1.5, "course": 1.5, "training": 1.2,
    "exam": 1.2, "medical": 1.5, "hospital": 1.2, "clinic": 1.2, "pharmacy": 1.0, "drugs": 0.8, "medicine": 1.5,
    "insurance": 1.5, "rent": 1.0, "groceries": 1.2, "foodstuff": 1.2, "provisions": 1.0, "food": 0.6, "feeding": 1.0,
    "upkeep": 1.0, "family": 1.0, "mum": 1.0, "mom": 1.0, "dad": 1.0, "support": 1.2, "help": 1.0, "tithe": 1.5,
    "offering": 1.2, "donation": 1.5, "charity": 1.5, "repayment": 1.5, "repay": 1.5, "electricity": 0.8, "water": 0.6,
    "transport": 0.5, "fuel": 0.4, "salary": 0.5, "business": 0.8, "stock": 0.6, "inventory": 0.8, "tools": 1.0,
    # negative: gambling, penalties, waste, harm
    "bet": -3.0, "bets": -3.0, "betting": -3.0, "gamble": -3.0, "gambling": -3.0, "casino": -3.0, "lotto": -2.5,
    "lottery": -2.5, "jackpot": -2.0, "penalty": -2.5, "fine": -1.5, "late": -1.0, "overdraft": -2.0, "overdue": -2.0,
    "surcharge": -1.5, "charge": -0.8, "charges": -0.8, "fee": -0.8, "reversal": -0.5, "impulse": -2.0, "owambe": -1.0,
    "party": -0.6, "club": -1.2, "clubbing": -1.5, "lounge": -1.0, "bar": -0.8, "beer": -1.8, "alcohol": -2.0,
    "liquor": -2.0, "whisky": -1.8, "shisha": -2.5, "hookah": -2.5, "cigarette": -2.5, "cigarettes": -2.5,
    "tobacco": -2.5, "vape": -2.0, "weed": -3.0, "loan": -0.6, "borrow": -1.0, "borrowed": -1.0, "debt": -0.5,
    "interest": -0.4, "wasted": -2.5, "regret": -2.0,
}
UNJUDGED = {"Transfer out", "Card & POS", "Cash withdrawal", "Other spending"}
PLAIN = {"Salary & wages": "salary", "Transfer in": "transfers from others", "Business income": "business income",
         "Interest income": "interest", "Refunds": "refunds", "Other income": "other income",
         "Transfer out": "transfers to people", "Card & POS": "card and POS payments", "Cash withdrawal": "cash withdrawals",
         "Other spending": "other payments", "Betting & gambling": "betting", "Bank charges": "bank charges"}
plain = lambda c: PLAIN.get(c, c.lower())
SENT_NEG_HINTS = re.compile(r"\b(bet|betting|gambl\w*|casino|lott\w*|penalt\w*|overdraft|shisha|cigarette\w*|alcohol|beer|"
                            r"liquor|club\w*|late fee|fine)\b", re.I)


def _make_scorer():
    """Sentiment scorer: VADER (lexicon and rules for English) extended with money words; falls back to a plain
    lexicon score with VADER's normalisation if the package is not installed."""
    try:
        from vaderSentiment.vaderSentiment import SentimentIntensityAnalyzer

        sia = SentimentIntensityAnalyzer()
        sia.lexicon.update(FINANCE_LEXICON)
        return lambda text: sia.polarity_scores(text)["compound"]
    except Exception:  # pragma: no cover - fallback
        def score(text: str) -> float:
            s = sum(FINANCE_LEXICON.get(w, 0.0) for w in re.findall(r"[a-z]+", text.lower()))
            return s / np.sqrt(s * s + 15)
        return score


_SCORER = None


def sentiment(text: str) -> float:
    global _SCORER
    if _SCORER is None:
        _SCORER = _make_scorer()
    t = re.sub(r"[_|/]+", " ", str(text))
    t = re.sub(r"\b\d[\d*]{3,}\b", " ", t)          # account numbers and references carry no sentiment
    t = re.sub(r"school\s+fees?", "schoolfees", t, flags=re.I)
    return float(_SCORER(t.lower()))


def without_names(desc: str, counterparty: str) -> str:
    """Drop the payee's name before reading sentiment: names such as Peace, Joy, Blessing, Favour or Grace are
    common and must not make a payment look 'positive'. What is left is the payment's wording and the note."""
    text = str(desc)
    for w in re.findall(r"[A-Za-z']{2,}", str(counterparty or "")):
        text = re.sub(rf"(?i)\b{re.escape(w)}\b", " ", text)
    return text


def spend_quality(tx: pd.DataFrame, overrides: dict | None = None) -> pd.DataFrame:
    """Label every outgoing (non-internal) transaction Good / Watch / Bad, with the reason.

    score = category prior (+0.6 essentials & future, 0 discretionary, −0.8 avoidable)
          + 0.6 × sentiment of the narration and the note typed on the transfer (VADER + money words, −1..+1)
          − 0.3 for discretionary spending between midnight and 5 am
          − 0.2 for a burst of 4+ discretionary payments on the same day
    Good ≥ 0.3 · Bad ≤ −0.4 · otherwise Watch."""
    tx = tx.copy()
    out = (tx.money_out > 0) & (~tx.internal)
    tx["sentiment"] = np.nan
    tx["quality"] = ""
    tx["quality_reason"] = ""
    if not out.any():
        return tx
    o = tx[out]
    has_time = o.date.dt.time.astype(str).ne("00:00:00")
    late = has_time & (o.date.dt.hour < 5)
    disc = o.category.map(lambda c: QUALITY_PRIOR.get(c, 0.0) == 0.0)
    burst_key = o.date.dt.date.astype(str) + "|" + o.account + "|" + o.category
    burst = o.groupby(burst_key).uid.transform("count").ge(4) & disc
    labels, reasons, sents = [], [], []
    for (i, r), lt, bu in zip(o.iterrows(), late, burst):
        prior = QUALITY_PRIOR.get(r.category, 0.0)
        s = sentiment(without_names(r.description, r.counterparty))
        score = prior + 0.6 * s - (0.3 if lt and prior == 0.0 else 0) - (0.2 if bu else 0)
        why = [f"{r.category}: " + ("paid to a person or by card/cash; label it to judge it"
                                    if r.category in UNJUDGED else PRIOR_REASON[prior])]
        if abs(s) >= 0.3:
            hint = SENT_NEG_HINTS.search(str(r.description)) if s < 0 else None
            why.append(f"wording reads {'negative' if s < 0 else 'positive'}" + (f" ('{hint.group(0).lower()}')" if hint else ""))
        if lt and prior == 0.0:
            why.append("late-night spend")
        if bu:
            why.append("one of many similar payments that day")
        label = "Good" if score >= 0.3 else ("Bad" if score <= -0.4 else "Watch")
        labels.append(label)
        reasons.append("; ".join(why))
        sents.append(round(s, 3))
    tx.loc[out, "quality"] = labels
    tx.loc[out, "quality_reason"] = reasons
    tx.loc[out, "sentiment"] = sents
    if overrides:
        for uid, q in overrides.items():
            m = (tx.uid == uid) & out
            if m.any():
                tx.loc[m, "quality"] = q
                tx.loc[m, "quality_reason"] = "set by you"
    return tx


def monthly_summary(tx: pd.DataFrame, year: int) -> pd.DataFrame:
    """One row per month: what came in, what went out, and how the spending splits into good / watch / bad."""
    y = tx[(tx.date.dt.year == year) & (~tx.internal)].copy()
    rows = []
    for m in range(1, 13):
        g = y[y.date.dt.month == m]
        if g.empty:
            continue
        spent = g[g.money_out > 0]
        inc = g[g.money_in > 0]
        q = spent.groupby("quality").money_out.sum()
        bad = spent[spent.quality == "Bad"]
        top_bad = bad.groupby("category").money_out.sum().sort_values(ascending=False)
        top_in = inc.groupby("category").money_in.sum().sort_values(ascending=False)
        top_out = spent.groupby("category").money_out.sum().sort_values(ascending=False)
        top_good = spent[spent.quality == "Good"].groupby("category").money_out.sum().sort_values(ascending=False)
        top_watch = spent[spent.quality == "Watch"].groupby("category").money_out.sum().sort_values(ascending=False)
        money_in, money_out = float(inc.money_in.sum()), float(spent.money_out.sum())
        rows.append({
            "month": MONTHS[m - 1], "m": m, "money in": money_in, "money out": money_out,
            "net": money_in - money_out, "good": float(q.get("Good", 0.0)), "watch": float(q.get("Watch", 0.0)),
            "bad": float(q.get("Bad", 0.0)),
            "good %": 100 * float(q.get("Good", 0.0)) / money_out if money_out else 0.0,
            "bad %": 100 * float(q.get("Bad", 0.0)) / money_out if money_out else 0.0,
            "kept %": 100 * (money_in - money_out) / money_in if money_in else 0.0,
            "main income": top_in.index[0] if len(top_in) else "",
            "biggest spend": top_out.index[0] if len(top_out) else "",
            "biggest bad spend": top_bad.index[0] if len(top_bad) else "",
            "biggest good spend": top_good.index[0] if len(top_good) else "",
            "biggest watch spend": top_watch.index[0] if len(top_watch) else "",
            "transactions": len(g),
        })
    return pd.DataFrame(rows)


def month_story(row: pd.Series, prev: pd.Series | None, fmt) -> str:
    """A short, plain-language account of one month."""
    parts = [f"{fmt(row['money in'])} came in" + (f", mostly {plain(row['main income'])}" if row["main income"] else "")
             + f", and {fmt(row['money out'])} went out."]
    if row["money out"]:
        parts.append(f"Good spend was {fmt(row['good'])} ({row['good %']:.0f}%)"
                     + (f", led by {plain(row['biggest good spend'])}" if row["biggest good spend"] else "") + ".")
        if row["watch"] > 0:
            parts.append(f"{fmt(row['watch'])} is worth watching, mostly {plain(row['biggest watch spend'])}.")
    if row["bad"] > 0:
        parts.append(f"Bad spend was {fmt(row['bad'])} ({row['bad %']:.0f}%), mainly {plain(row['biggest bad spend'])}.")
    else:
        parts.append("No bad spend this month.")
    if row["net"] < 0:
        parts.append(f"You spent {fmt(-row['net'])} more than you received.")
    else:
        parts.append(f"You kept {fmt(row['net'])} ({row['kept %']:.0f}% of what came in).")
    if prev is not None and prev["money out"]:
        ch = (row["money out"] - prev["money out"]) / prev["money out"] * 100
        if abs(ch) >= 10:
            parts.append(f"Spending was {abs(ch):.0f}% {'higher' if ch > 0 else 'lower'} than in {prev['month']}.")
    return " ".join(parts)


# ============================================================================ budget planning
def nice_round(v: float) -> float:
    """Round a budget figure to something a person would write down."""
    if v <= 0:
        return 0.0
    step = 10 ** max(0, int(np.floor(np.log10(v))) - 1)
    return float(np.ceil(v / step) * step)


def spending_profile(tx: pd.DataFrame, year: int) -> dict:
    """What an average month looked like: income and spending per category, over the months with data."""
    y = tx[(tx.date.dt.year == year) & (~tx.internal)].copy()
    months = sorted(y.date.dt.month.unique().tolist())
    n = max(1, len(months))
    y["m"] = y.date.dt.month
    spend = y[y.money_out > 0]
    by_month = spend.pivot_table(index="category", columns="m", values="money_out", aggfunc="sum", fill_value=0.0)
    rows = []
    total_spend = float(by_month.values.sum()) or 1.0
    for cat, r in by_month.iterrows():
        active = int((r > 0).sum())
        # paid in a single month (yearly rent, school fees, insurance): set aside a twelfth each month
        once = (active == 1 and n > 1 and r.sum() >= 0.05 * total_spend
                and cat in ("Rent & housing", "Education", "Insurance", "Taxes & government", "Travel", "Loans & debt",
                            "Health", "Shopping", "Utilities & bills"))
        rows.append({"category": cat, "group": CATEGORY_GROUP.get(cat, "Unsorted"), "total": float(r.sum()),
                     "monthly average": float(r.sum()) / (12 if once else n), "months with spending": active,
                     "highest month": float(r.max()), "pattern": "paid once (set aside monthly)" if once else "regular"})
    prof = pd.DataFrame(rows, columns=["category", "group", "total", "monthly average", "months with spending",
                                       "highest month", "pattern"])
    prof = prof.sort_values(["group", "monthly average"], ascending=[True, False]).reset_index(drop=True)
    monthly = y.groupby("m").agg(money_in=("money_in", "sum"), money_out=("money_out", "sum")).reindex(months, fill_value=0.0)
    return {"months": months, "n_months": n, "profile": prof, "income_avg": float(y.money_in.sum()) / n,
            "spend_avg": float(y.money_out.sum()) / n, "monthly": monthly, "by_month": by_month,
            "income_by_cat": y[y.money_in > 0].groupby("category").money_in.sum().sort_values(ascending=False)}


def recurring_payments(tx: pd.DataFrame, year: int) -> pd.DataFrame:
    """Payments to the same payee in at least 3 different months with a steady amount: subscriptions, rent,
    standing orders, school fees, loan repayments. These are the first things to review when budgeting."""
    y = tx[(tx.date.dt.year == year) & (~tx.internal) & (tx.money_out > 0)].copy()
    if y.empty:
        return pd.DataFrame(columns=["payee", "category", "typical amount", "months", "last paid", "per year"])
    key = y.counterparty.where(y.counterparty.str.len() >= 3,
                               y.description.str.replace(r"[\d/\-.:*#|]+", " ", regex=True).str.strip().str[:30])
    y["payee"] = key.str.lower().str.strip()
    y = y[~y.description.str.contains(r"^(?:stamp duty|nip charge|commission|vat\b|electronic money|fee:)", case=False, regex=True)]
    out = []
    for p, g in y.groupby("payee"):
        months = g.date.dt.to_period("M").nunique()
        if months < 3 or not p:
            continue
        per_month = g.groupby(g.date.dt.to_period("M")).money_out.sum()
        cv = per_month.std() / per_month.mean() if per_month.mean() else 1
        if cv <= 0.3:
            out.append({"payee": (g.counterparty.iloc[0] or g.description.iloc[0][:30]).strip(),
                        "category": g.category.mode().iloc[0], "typical amount": float(per_month.median()),
                        "months": int(months), "last paid": g.date.max(), "per year": float(per_month.median()) * 12})
    return pd.DataFrame(out, columns=["payee", "category", "typical amount", "months", "last paid", "per year"]) \
        .sort_values("per year", ascending=False).reset_index(drop=True)


def suggest_budget(profile: pd.DataFrame, price_rise: float, cut_wants: float) -> pd.DataFrame:
    """Next year's monthly budget per category: needs, giving and obligations follow last year plus the
    expected price rise; wants are trimmed by cut_wants; unsorted spending is trimmed by half that."""
    rows = []
    for r in profile.itertuples():
        base = r._4 * (1 + price_rise)  # monthly average
        factor = {"Wants": 1 - cut_wants, "Unsorted": 1 - cut_wants / 2}.get(r.group, 1.0)
        if r.category == "Bank charges":
            factor = 1 - cut_wants / 2
        if r.category == "Betting & gambling":
            factor = min(factor, 0.5)
        rows.append({"category": r.category, "group": r.group, "last year (monthly avg)": r._4,
                     "suggested": nice_round(base * factor), "note": "yearly payment ÷ 12" if r.pattern != "regular" else ""})
    df = pd.DataFrame(rows, columns=["category", "group", "last year (monthly avg)", "suggested", "note"])
    df["your budget"] = df["suggested"]
    return df


def plan_split(plan: pd.DataFrame, income: float) -> dict:
    """The plan against the 50/30/20 guide: needs (incl. giving, debt and fees) / wants (incl. unsorted) / savings."""
    needs = plan.loc[plan.group.isin(["Needs", "Giving", "Debt & fees"]), "your budget"].sum()
    wants = plan.loc[plan.group.isin(["Wants", "Unsorted"]), "your budget"].sum()
    total = needs + wants
    save = income - total
    pct = lambda v: (100 * v / income) if income else 0.0
    return {"needs": needs, "wants": wants, "total": total, "savings": save,
            "needs_pct": pct(needs), "wants_pct": pct(wants), "savings_pct": pct(save)}


def budget_insights(sp: dict, rec: pd.DataFrame, plan: pd.DataFrame, fmt, year: int, cut_wants: float) -> list[str]:
    out = []
    prof = sp["profile"]
    over = [MONTHS[m - 1] for m, r in sp["monthly"].iterrows() if r.money_out > r.money_in]
    if over:
        out.append(f"You spent more than you received in {len(over)} of {sp['n_months']} months "
                   f"({', '.join(over)}). The plan below aims to close that gap.")
    wants = prof[prof.group == "Wants"].sort_values("monthly average", ascending=False)
    if len(wants):
        top = wants.iloc[0]
        out.append(f"Your biggest 'want' is {top.category.lower()}: about {fmt(top['monthly average'])} a month. "
                   f"Cutting it by {int(cut_wants * 100)}% frees {fmt(top['monthly average'] * cut_wants * 12)} a year.")
    bet = prof.loc[prof.category == "Betting & gambling", "total"].sum()
    if bet > 0:
        out.append(f"Betting and gambling took {fmt(bet)} in {year}. The plan caps it at half; setting it to zero "
                   f"is the quickest saving available.")
    fees = prof.loc[prof.category == "Bank charges", "total"].sum()
    if fees > 0:
        out.append(f"Bank charges cost {fmt(fees)} ({fmt(fees / sp['n_months'])} a month). Fewer, larger transfers "
                   f"and fee-free accounts or wallets reduce this.")
    subs = rec[rec.category == "Subscriptions & streaming"] if len(rec) else rec
    if len(subs):
        out.append(f"{len(subs)} subscription{'s' if len(subs) != 1 else ''} repeat every month, about "
                   f"{fmt(subs['per year'].sum())} a year. Cancel the ones you no longer use.")
    uns = prof.loc[prof.group == "Unsorted", "total"].sum()
    tot = prof.total.sum()
    if tot and uns / tot > 0.25:
        out.append(f"{uns / tot:.0%} of your spending went to transfers or card/cash payments that could not be "
                   f"classified automatically. Re-label the big ones on the Transactions page for a sharper plan.")
    if sp["n_months"] < 6:
        out.append(f"This plan is based on {sp['n_months']} month{'s' if sp['n_months'] != 1 else ''} of statements. "
                   f"Upload the whole year for a more reliable picture.")
    return out


def budget_vs_actual(budget: pd.DataFrame, tx: pd.DataFrame, year: int) -> pd.DataFrame:
    """Compare a saved budget (category, your budget) with actual spending in the chosen year, month by month."""
    y = tx[(tx.date.dt.year == year) & (~tx.internal) & (tx.money_out > 0)]
    months = sorted(y.date.dt.month.unique().tolist())
    n = max(1, len(months))
    act = y.groupby("category").money_out.sum()
    b = budget.copy()
    b["monthly budget"] = pd.to_numeric(b["your budget"], errors="coerce").fillna(0.0)
    yearly = b.get("note", pd.Series("", index=b.index)).fillna("").astype(str).str.contains("yearly")
    b["budget so far"] = np.where(yearly, b["monthly budget"] * 12, b["monthly budget"] * n)
    b["actual so far"] = b.category.map(act).fillna(0.0)
    b["left"] = b["budget so far"] - b["actual so far"]
    b["status"] = np.where(b["left"] >= 0, np.where(yearly, "On track (yearly)", "On track"), "Over budget")
    extra = act[~act.index.isin(b.category)]
    for cat, v in extra.items():
        b.loc[len(b)] = {"category": cat, "group": CATEGORY_GROUP.get(cat, "Unsorted"), "monthly budget": 0.0,
                         "budget so far": 0.0, "actual so far": v, "left": -v, "status": "Not in budget"}
    return b[["category", "group", "monthly budget", "budget so far", "actual so far", "left", "status"]]


def build_budget_workbook(next_year: int, plan: pd.DataFrame, income: float, currency: str, sp: dict,
                          rec: pd.DataFrame, insights: list[str], base_year: int) -> bytes:
    """A budget a person can live with: the plan by month, a tracker with formulas to fill in during the year,
    last year's actual spending by month, recurring payments and the insights."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as xw:
        wb = xw.book
        title = wb.add_format({"bold": True, "font_size": 16, "font_color": "#14213D"})
        sub = wb.add_format({"font_color": "#5B6670", "italic": True})
        hdr = wb.add_format({"bold": True, "bg_color": "#14213D", "font_color": "white", "border": 1, "text_wrap": True,
                             "valign": "vcenter", "border_color": "#D9DFDC"})
        money = wb.add_format({"num_format": "#,##0"})
        bold_money = wb.add_format({"num_format": "#,##0", "bold": True, "top": 1})
        net_fmt = wb.add_format({"num_format": "#,##0;[Red]-#,##0", "bold": True, "top": 1, "bottom": 6})
        input_fmt = wb.add_format({"num_format": "#,##0", "bg_color": "#FFF8E1", "border": 1, "border_color": "#E5D9A8"})
        grp_fmt = wb.add_format({"bold": True, "font_color": "#0B7A5C"})
        red = wb.add_format({"font_color": "#B4232F", "bold": True})
        green = wb.add_format({"font_color": "#0B7A5C"})
        months = MONTHS
        p = plan[plan["your budget"] > 0].sort_values(["group", "your budget"], ascending=[True, False])

        # --- plan
        ws = wb.add_worksheet(f"Budget {next_year}")
        ws.write(0, 0, f"Budget for {next_year}", title)
        ws.write(1, 0, f"Amounts in {currency} per month · built from your {base_year} statements with LedgerLens", sub)
        ws.write_row(3, 0, ["Category", "Group", "Monthly"] + months + ["Year"], hdr)
        ws.write(4, 0, "Income", grp_fmt)
        inc = round(income)
        ws.write_number(4, 2, inc, input_fmt)
        for j in range(12):
            ws.write_formula(4, 3 + j, "=$C$5", money, inc)
        ws.write_formula(4, 15, "=SUM(D5:O5)", money, inc * 12)
        r0 = 6
        for i, row in enumerate(p.itertuples()):
            r = r0 + i
            ws.write(r, 0, row.category + (" (yearly ÷ 12)" if getattr(row, "note", "") else ""))
            ws.write(r, 1, row.group)
            v = float(p.iloc[i]["your budget"])
            ws.write_number(r, 2, v, input_fmt)
            for j in range(12):
                ws.write_formula(r, 3 + j, f"=$C${r + 1}", money, v)
            ws.write_formula(r, 15, f"=SUM(D{r + 1}:O{r + 1})", money, v * 12)
        last = r0 + len(p)
        tot = float(p["your budget"].sum())
        ws.write(last, 0, "Total spending", grp_fmt)
        for j in range(14):
            col = chr(ord("C") + j)
            ws.write_formula(last, 2 + j, f"=SUM({col}{r0 + 1}:{col}{last})", bold_money, tot * (12 if j == 13 else 1))
        ws.write(last + 1, 0, "Left to save", grp_fmt)
        for j in range(14):
            col = chr(ord("C") + j)
            ws.write_formula(last + 1, 2 + j, f"={col}5-{col}{last + 1}", net_fmt, (inc - tot) * (12 if j == 13 else 1))
        ws.write(last + 3, 0, "Yellow cells are inputs: change them and every total updates.", sub)
        ws.set_column(0, 0, 30)
        ws.set_column(1, 1, 12)
        ws.set_column(2, 15, 11)
        ws.freeze_panes(4, 1)
        ws.set_landscape()
        ws.fit_to_pages(1, 0)

        # --- tracker
        tr = wb.add_worksheet(f"Tracker {next_year}")
        tr.write(0, 0, f"Track {next_year}: type what you actually spent each month", title)
        tr.write(1, 0, "Spent = the month's total for that category from your bank app or LedgerLens. "
                       "Left = budget so far − spent so far.", sub)
        tr.write_row(3, 0, ["Category", "Monthly budget"] + months + ["Spent so far", "Budget so far", "Left"], hdr)
        for i, row in enumerate(p.itertuples()):
            r = 4 + i
            tr.write(r, 0, row.category)
            tr.write_formula(r, 1, f"='Budget {next_year}'!C{r0 + 1 + i}", money, float(p.iloc[i]["your budget"]))
            for j in range(12):
                tr.write_blank(r, 2 + j, None, input_fmt)
            tr.write_formula(r, 14, f"=SUM(C{r + 1}:N{r + 1})", money, 0)
            tr.write_formula(r, 15, f"=B{r + 1}*COUNT(C{r + 1}:N{r + 1})", money, 0)
            tr.write_formula(r, 16, f"=P{r + 1}-O{r + 1}", money, 0)
        end = 4 + len(p)
        tr.conditional_format(4, 16, end - 1, 16, {"type": "cell", "criteria": "<", "value": 0, "format": red})
        tr.conditional_format(4, 16, end - 1, 16, {"type": "cell", "criteria": ">=", "value": 0, "format": green})
        tr.set_column(0, 0, 30)
        tr.set_column(1, 16, 11)
        tr.freeze_panes(4, 1)
        tr.set_landscape()
        tr.fit_to_pages(1, 0)

        # --- last year by month
        bm = sp["by_month"].copy()
        bm.columns = [MONTHS[m - 1] for m in bm.columns]
        bm = bm.reindex(columns=[m for m in MONTHS if m in bm.columns])
        bm["Total"] = bm.sum(axis=1)
        bm = bm.sort_values("Total", ascending=False).reset_index()
        bm.to_excel(xw, sheet_name=f"{base_year} actual", index=False, startrow=1)
        w2 = xw.sheets[f"{base_year} actual"]
        w2.write(0, 0, f"What you spent in {base_year}, by category and month ({currency})", sub)
        w2.write_row(1, 0, ["Category"] + list(bm.columns[1:]), hdr)
        w2.set_column(0, 0, 30)
        w2.set_column(1, 13, 11, money)
        # --- recurring + insights
        if len(rec):
            rr = rec.copy()
            rr["last paid"] = rr["last paid"].dt.strftime("%d %b %Y")
            rr.to_excel(xw, sheet_name="Recurring payments", index=False)
            w3 = xw.sheets["Recurring payments"]
            w3.write_row(0, 0, [c[:1].upper() + c[1:] for c in rr.columns], hdr)
            w3.set_column(0, 1, 28)
            w3.set_column(2, 5, 14, money)
        w4 = wb.add_worksheet("Insights")
        w4.write(0, 0, f"What your {base_year} statements say", title)
        for i, t in enumerate(insights):
            w4.write(2 + i, 0, f"• {t}")
        w4.set_column(0, 0, 120)
    return buf.getvalue()


# ============================================================================ demo data (synthetic)
DEMO_PROFILES = {
    "Lagos · NGN": {
        "owner": "ADA NKEM OKAFOR", "currency": "NGN",
        "accounts": {"main": ("GTBank", "0123456789", "Current", "NGN", 250_000.0),
                     "save": ("Kuda", "2034567891", "Savings", "NGN", 50_000.0),
                     "spend": ("OPay", "8031234567", "Wallet", "NGN", 20_000.0)},
        "salary": ("main", "NIP TRANSFER FROM BRIGHTPATH CONSULTING LTD SALARY", 450_000.0, 25),
        "moves": [("save", 100_000.0, 26), ("spend", (40_000, 60_000, 80_000), 26)],
        "fees": True, "out_word": "NIP TRANSFER TO {bank}|{owner} /{sid}", "in_word": "Transfer from {owner} | GTBank | {sid}",
        "fixed": [("main", "TRANSFER TO MR ADEYEMI LANDLORD HOUSE RENT", 120_000.0, 1),
                  ("main", "IKEJA ELECTRIC PREPAID TOKEN BILL", 18_000.0, 5),
                  ("main", "DSTV SUBSCRIPTION COMPACT", 15_700.0, 6),
                  ("spend", "Spotify Premium | card", 1_300.0, 9),
                  ("main", "SMS ALERT CHARGES", 48.0, 28),
                  ("main", "TRANSFER TO GRACE CHAPEL TITHE", 45_000.0, 27)],
        "variable": [("spend", "Transfer to SHOPRITE LEKKI | Groceries", (8_000, 30_000), 3),
                     ("spend", "Transfer to CHICKEN REPUBLIC | Food", (3_000, 9_000), 3),
                     ("spend", "Send to CHOWDECK FOOD DELIVERY", (4_000, 12_000), 2),
                     ("spend", "Transfer to BOLT NIGERIA | Ride", (2_500, 7_000), 5),
                     ("spend", "Airtime | 08031234567 | MTN", (1_000, 3_000), 2),
                     ("spend", "Transfer to SPORTYBET | Bet", (2_000, 10_000), 2),
                     ("spend", "Transfer to JUMIA ONLINE SHOP", (6_000, 40_000), 1),
                     ("spend", "Transfer to CHIOMA EZE | Gift", (5_000, 20_000), 1),
                     ("main", "POS PURCHASE FILLING STATION OANDO FUEL", (15_000, 30_000), 2)],
        "interest": ("save", "Interest earned", 900.0),
        "unmatched": ("save", "Transfer to {owner} | Access Bank | rent top-up", 300_000.0, (8, 14)),
        "missing_month": ("save", 4), "overlap": "main", "late_start": ("spend", 3),
    },
    "London · GBP (+ EUR)": {
        "owner": "JANE A DOE", "currency": "GBP",
        "accounts": {"main": ("Barclays", "20456712", "Current", "GBP", 1_850.0),
                     "spend": ("Monzo", "70123499", "Current", "GBP", 300.0),
                     "eur": ("Revolut", "LT601010012345678901", "EUR", "EUR", 420.0)},
        "salary": ("main", "BGC NORTHWIND ANALYTICS LTD SALARY", 3_150.0, 26),
        "moves": [("spend", (500, 650, 800), 27)],
        "fees": False, "out_word": "FASTER PAYMENT TO {owner} MONZO REF {sid}", "in_word": "Faster payment from {owner} {sid}",
        "fixed": [("main", "SO HARBOUR LETTINGS RENT", 1_150.0, 1),
                  ("main", "DD COUNCIL TAX LAMBETH", 142.0, 3),
                  ("main", "DD OCTOPUS ENERGY", 96.0, 8),
                  ("main", "DD THAMES WATER", 38.0, 10),
                  ("spend", "Netflix.com subscription", 10.99, 14),
                  ("spend", "Spotify", 11.99, 15),
                  ("spend", "PureGym membership", 24.99, 2),
                  ("main", "MONTHLY ACCOUNT FEE", 5.00, 28)],
        "variable": [("spend", "Tesco Stores", (18, 75), 5),
                     ("spend", "Pret A Manger", (6, 14), 4),
                     ("spend", "Deliveroo", (15, 38), 3),
                     ("spend", "TfL Travel Charge", (6, 18), 8),
                     ("spend", "Amazon UK Marketplace", (12, 90), 2),
                     ("spend", "Boots pharmacy", (5, 30), 1),
                     ("spend", "Uber trip", (9, 26), 2),
                     ("spend", "The Crown pub", (12, 45), 2)],
        "interest": ("main", "Interest paid on balance", 2.10),
        "eur": [("eur", "Invoice payment from Lumen GmbH", 900.0, 12, "in"),
                ("eur", "Pingo Doce Lisboa", (15, 60), 3, "out"),
                ("eur", "Restaurante Lisboa", (20, 55), 2, "out")],
        "unmatched": ("main", "FASTER PAYMENT TO {owner} CHASE UK SAVINGS", 600.0, (9, 3)),
        "missing_month": ("spend", 6), "overlap": "main", "late_start": None,
    },
}
DEMO_RATES = {"EUR": 0.86}  # demo only: 1 EUR = 0.86 GBP


def demo_statements(profile: str = "Lagos · NGN", year: int = 2026, seed: int = 11) -> list[Statement]:
    """A synthetic year for a fictional person across several accounts: salary, rent, bills, groceries, eating out,
    subscriptions, transfers between their own accounts, bank charges, interest, a missing month, an overlapping
    statement and a transfer to an account that is not uploaded. No real data."""
    P = DEMO_PROFILES[profile]
    rng = np.random.default_rng(seed)
    owner = P["owner"]
    rows = {k: [] for k in P["accounts"]}
    sid = lambda: "0000" + "".join(str(x) for x in rng.integers(0, 10, 26))
    add = lambda acct, when, desc, debit=None, credit=None, ref="": rows[acct].append(
        {"date": when, "description": desc, "debit": debit, "credit": credit, "reference": ref})
    pick = lambda v: float(rng.choice(v)) if isinstance(v, tuple) and len(v) == 3 and all(isinstance(x, int) for x in v) else v

    for m in range(1, 13):
        base = pd.Timestamp(year, m, 1)
        acct, desc, amt, day = P["salary"]
        add(acct, base + pd.Timedelta(days=day - 1, hours=9), desc, credit=amt, ref=sid())
        for acct2, amt2, day2 in P["moves"]:
            amt2 = pick(amt2)
            s = sid()
            bank = P["accounts"][acct2][0].upper()
            t = base + pd.Timedelta(days=day2 - 1, hours=11)
            add("main", t, P["out_word"].format(bank=bank, owner=owner, sid=s), debit=amt2, ref=s)
            if P["fees"]:
                add("main", t, f"NIP CHARGE TO {bank}|{owner} /{s}", debit=26.88, ref=s)
                add("main", t, f"STAMP DUTY TO {bank}|{owner} /{s}", debit=50.0, ref=s)
            add(acct2, t + pd.Timedelta(seconds=40), P["in_word"].format(owner=owner, sid=s), credit=amt2, ref=s)
        for acct, desc, amt, day in P["fixed"]:
            add(acct, base + pd.Timedelta(days=day - 1, hours=10), desc, debit=amt)
        for acct, desc, (lo, hi), per_month in P["variable"]:
            for _ in range(int(rng.poisson(per_month)) or (1 if rng.random() < 0.5 else 0)):
                t = base + pd.Timedelta(days=int(rng.integers(0, 27)), hours=int(rng.integers(8, 21)))
                step = 500 if lo >= 1_000 else 0.01
                add(acct, t, desc, debit=round(float(rng.uniform(lo, hi)) / step) * step)
        acct, desc, amt = P["interest"]
        add(acct, base + pd.Timedelta(days=27, hours=23), desc, credit=round(amt * (1 + m / 20), 2))
        for acct, desc, amt, day_or_n, side in P.get("eur", []):
            if side == "in" and m % 3 == 0:
                add(acct, base + pd.Timedelta(days=day_or_n), desc, credit=amt)
            elif side == "out" and m in (5, 6):  # a trip
                for _ in range(day_or_n):
                    add(acct, base + pd.Timedelta(days=int(rng.integers(0, 27)), hours=13), desc,
                        debit=round(float(rng.uniform(*amt)), 2))
    acct, desc, amt, (mm, dd) = P["unmatched"]
    add(acct, pd.Timestamp(year, mm, dd, 9), desc.format(owner=owner), debit=amt, ref=sid())

    statements = []
    for k, (bank, num, typ, cur, opening) in P["accounts"].items():
        df = pd.DataFrame(rows[k]).sort_values("date").reset_index(drop=True)
        df["balance"] = (df.credit.fillna(0) - df.debit.fillna(0)).cumsum() + opening
        if P["late_start"] and P["late_start"][0] == k:
            df = df[df.date >= pd.Timestamp(year, P["late_start"][1], 1)]
        if P["missing_month"][0] == k:  # that month's statement was not uploaded
            mm = P["missing_month"][1]
            parts = [(pd.Timestamp(year, 1, 1), pd.Timestamp(year, mm, 1) - pd.Timedelta(days=1)),
                     (pd.Timestamp(year, mm + 1, 1), pd.Timestamp(year, 12, 31))]
        elif P["overlap"] == k:  # two half-year statements that overlap by two weeks
            parts = [(pd.Timestamp(year, 1, 1), pd.Timestamp(year, 7, 15)), (pd.Timestamp(year, 7, 1), pd.Timestamp(year, 12, 31))]
        else:
            parts = [(df.date.min().normalize().replace(day=1), pd.Timestamp(year, 12, 31))]
        for a, b in parts:
            part = df[(df.date >= a) & (df.date < b + pd.Timedelta(days=1))].copy()
            if part.empty:
                continue
            part["row"] = np.arange(len(part))
            part["session_id"] = part.reference.where(part.reference.str.len() > 20, "")
            part["currency"] = cur
            part["date_raw"] = part.date.dt.strftime("%d-%m-%Y %H:%M")
            first = part.iloc[0]
            meta = {"opening_balance": round(first.balance - (first.credit if pd.notna(first.credit) else 0)
                                             + (first.debit if pd.notna(first.debit) else 0), 2),
                    "closing_balance": round(part.balance.iloc[-1], 2),
                    "total_debit": round(part.debit.sum(), 2), "total_credit": round(part.credit.sum(), 2),
                    "debit_count": int(part.debit.notna().sum()), "credit_count": int(part.credit.notna().sum()),
                    "period_start": a.strftime("%d-%m-%Y"), "period_end": b.strftime("%d-%m-%Y")}
            fname = f"Demo {bank} statement {a:%b}–{b:%b} {year}"
            statements.append(Statement(fname, bank, num, typ, owner, part[TXN_COLS + ["session_id"]], meta, currency=cur))
    return statements


# ============================================================================ Excel export
def build_workbook(year: int, ys: dict, pairs: pd.DataFrame, exc: pd.DataFrame, checks: list[dict],
                   cov: pd.DataFrame, owner: str, currency: str = "") -> bytes:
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
        ws.write(1, 0, f"{owner} · amounts in {currency or 'account currency'} · generated "
                       f"{pd.Timestamp.now():%d %b %Y %H:%M} · LedgerLens", sub)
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
        yt = ys["year_tx"]
        spent_all = float(yt[yt.quality != ""].money_out.sum()) if "quality" in yt else 0.0
        if spent_all:
            pct_fmt = wb.add_format({"num_format": "0%", "font_color": "#5B6670"})
            for name, lab in (("Good", "Good spend"), ("Watch", "Worth watching"), ("Bad", "Bad spend")):
                v = float(yt[yt.quality == name].money_out.sum())
                ws.write(r, 0, lab, label)
                ws.write_number(r, 1, round(v, 2), money)
                ws.write_number(r, 2, v / spent_all, pct_fmt)
                r += 1
            r += 1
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

        if "quality" in ys["year_tx"]:
            ms = monthly_summary(ys["year_tx"], year)
            if len(ms):
                prev, stories = None, []
                for _, row in ms.iterrows():
                    stories.append(month_story(row, prev, lambda v: f"{v:,.2f}"))
                    prev = row
                msx = ms.drop(columns=["m", "biggest spend"]).assign(summary=stories)
                for c in ("good %", "bad %", "kept %"):
                    msx[c] = (msx[c] / 100).round(4)
                ws2 = table(msx, "Monthly summary", start_row=2,
                            money_cols=["money in", "money out", "net", "good", "watch", "bad"],
                            widths={"summary": 90, "main income": 18, "biggest bad spend": 18,
                                    "biggest good spend": 18, "biggest watch spend": 18})
                pctf = wb.add_format({"num_format": "0%"})
                for c in ("good %", "bad %", "kept %"):
                    j = list(msx.columns).index(c)
                    ws2.set_column(j, j, 9, pctf)
                ws2.set_column(list(msx.columns).index("summary"), list(msx.columns).index("summary"), 90,
                               wb.add_format({"text_wrap": True, "valign": "top"}))
                ws2.write(0, 0, f"Monthly summary · {year} · good, watch and bad spend", title)
                ws2.write(1, 0, "Good: needs, family, giving, debt repaid. Watch: wants and transfers to people. "
                                "Bad: betting, charges, penalties, harmful buys. Judged on category, description "
                                "sentiment (VADER) and timing.", sub)
                tr = 3 + len(msx)
                ws2.write(tr, 0, "Year", label)
                for c in ("money in", "money out", "net", "good", "watch", "bad"):
                    j = list(msx.columns).index(c)
                    col = xl_col_to_name(j)
                    ws2.write_formula(tr, j, f"=SUM({col}4:{col}{tr})", total, round(float(msx[c].sum()), 2))
        m = ys["monthly"].reset_index().rename(columns={"index": "month"})
        table(m, "Monthly", money_cols=[c for c in m.columns if c != "month"])
        cats = ys["by_category"].reset_index().rename(columns={"money_in": "money in", "money_out": "money out"})
        table(cats, "By category", money_cols=["money in", "money out"])
        t = ys["year_tx"][["uid", "date", "bank", "account", "description", "money_in", "money_out", "balance",
                           "category", "quality", "quality_reason", "sentiment", "counterparty", "internal", "match_id",
                           "reference", "source_file"]].rename(
            columns={"money_in": "money in", "money_out": "money out", "match_id": "match"})
        table(t, "Transactions", money_cols=["money in", "money out", "balance"],
              widths={"description": 60, "account": 30, "source_file": 30, "quality_reason": 50})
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
QUALITY_COLORS = {"Good": "#0B7A5C", "Watch": "#C9971C", "Bad": "#B4232F"}


def quality_bars(rows: list[tuple[str, float, float, float]], fmt) -> str:
    """HTML split bars: one row per (label, good, watch, bad) amount, with a key."""
    out = '<div class="split">'
    for label, g, w, b in rows:
        tot = g + w + b
        segs = ""
        for name, v in (("Good", g), ("Watch", w), ("Bad", b)):
            pct = 100 * v / tot if tot else 0
            segs += (f'<div class="seg" style="width:{pct:.2f}%;background:{QUALITY_COLORS[name]}" '
                     f'title="{name}: {fmt(v)} ({pct:.0f}%)">{f"{pct:.0f}%" if pct >= 7 else ""}</div>')
        out += f'<div class="splitrow"><div class="splitlab">{label}</div><div class="splitbar">{segs}</div></div>'
    key = {"Good": "Good spend: needs, family, giving, debt repaid", "Watch": "Worth watching: wants and unlabelled transfers",
           "Bad": "Bad spend: betting, charges, penalties, harmful buys"}
    return out + '<div class="splitkey">' + "".join(
        f'<span><i style="background:{QUALITY_COLORS[k]}"></i>{v}</span>' for k, v in key.items()) + "</div></div>"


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
.split { margin: .6rem 0 .2rem; max-width: 900px; }
.splitrow { display:flex; align-items:center; gap: .9rem; margin: .35rem 0; }
.splitlab { width: 9.5rem; color: var(--muted); font-size: .9rem; flex: none; }
.splitbar { flex: 1; display:flex; height: 26px; border-radius: 4px; overflow: hidden; background: #E3E8E5; }
.splitbar .seg { color: #fff; font-size: .78rem; font-weight: 600; display:flex; align-items:center; justify-content:center;
  font-variant-numeric: tabular-nums; }
.splitkey { display:flex; gap: 1.2rem; margin: .5rem 0 0 10.4rem; color: var(--muted); font-size: .85rem; }
.splitkey i { display:inline-block; width: 10px; height: 10px; border-radius: 2px; margin-right: .4rem; }
.kpis { display:grid; grid-template-columns: repeat(5, minmax(0, 1fr)); gap: 0; margin: 1rem 0 .6rem;
  border-top: 1px solid var(--rule); border-bottom: 1px solid var(--rule); }
.kpi { padding: .8rem 1rem .75rem; border-left: 1px solid var(--rule); }
.kpi:first-child { border-left: 0; padding-left: 0; }
.kpi .lab { color: var(--muted); font-size: .85rem; }
.kpi .val { font-size: 1.45rem; font-weight: 600; font-variant-numeric: tabular-nums; line-height: 1.25; }
.kpi .val.in { color: var(--credit); } .kpi .val.out { color: var(--debit); } .kpi .val.gold { color:#8A5A00; }
.kpi .sub { color: var(--muted); font-size: .8rem; }
.kpi.good { box-shadow: inset 0 3px 0 var(--credit); } .kpi.bad { box-shadow: inset 0 3px 0 var(--debit); }
.story { font-size: 1.02rem; line-height: 1.6; max-width: 72ch; margin: .4rem 0 1rem; }
.q { font-weight: 600; } .q.Good { color: var(--credit); } .q.Watch { color: #8A5A00; } .q.Bad { color: var(--debit); }
@media (max-width: 900px) { .kpis { grid-template-columns: repeat(2, minmax(0, 1fr)); } .kpi { border-left: 0; padding-left: 0; } }
.empty { border: 1px dashed #B9C3BE; border-radius: 10px; padding: 1.6rem 1.8rem; background: #FAFBFA; max-width: 760px; }
.privacy { color: var(--muted); font-size: .85rem; }
[data-testid="stFileUploaderDropzone"] { background: #FFFFFF; border: 1.5px dashed #9AA8A1; }
.stDownloadButton button, .stButton button[kind="primary"] { background: var(--ink); color: #fff; border: 0; }
:focus-visible { outline: 2px solid var(--gold) !important; outline-offset: 2px; }
</style>
"""


def fmt_money(x, sym: str = "", signed: bool = False, decimals: int = 2) -> str:
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return "–"
    s = f"{sym}{abs(x):,.{decimals}f}"
    return ("−" + s if x < 0 else s) if signed or x < 0 else s


def sym_of(cur: str) -> str:
    return CURRENCY_SYMBOLS.get(cur, (cur + " ") if cur else "")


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
    ss.setdefault("demo", None)          # name of the loaded demo profile
    ss.setdefault("rates", {})           # 1 unit of currency X = rate units of the report currency
    ss.setdefault("budget_edits", {})
    ss.setdefault("labels", {})
    ss.setdefault("excluded", set())
    ss.setdefault("rejected", set())
    ss.setdefault("overrides", {})
    ss.setdefault("quality_overrides", {})

    # ---------------------------------------------------------------- sidebar: menu and filters
    with st.sidebar:
        st.markdown("### 📒 LedgerLens")
        st.markdown("One reconciled statement for the year, from all your banks.")
        page = st.radio("Menu", ["Statements", "Year overview", "Monthly summary", "Budget planner", "Statement checks",
                                 "Own-account transfers", "Transactions", "Download"], label_visibility="collapsed")
        st.divider()

    sts, errors = parse_uploads(list(ss.files.items()))
    if ss.demo:
        sts = demo_statements(ss.demo) + sts
        for c, r in DEMO_RATES.items():
            ss.rates.setdefault(c, r)
    for s in sts:
        ss.labels.setdefault(s.key, f"{s.bank} · {s.account_type}" + (f" · {s.account_number[-4:]}" if s.account_number else ""))
    active = [s for s in sts if s.key not in ss.excluded]
    detected_names = sorted({s.account_name for s in sts if s.account_name})

    with st.sidebar:
        tx_all = pd.concat([s.txns for s in active], ignore_index=True) if active else pd.DataFrame()
        years = sorted(tx_all.date.dt.year.unique().tolist()) if len(tx_all) else [pd.Timestamp.now().year]
        year = st.selectbox("Year", years[::-1], index=0)
        cur_counts = pd.Series([s.currency or "" for s in active for _ in range(len(s.txns))]).value_counts()
        found_curs = [c for c in cur_counts.index if c]
        options = found_curs + [c for c in CURRENCY_SYMBOLS if c not in found_curs]
        base = st.selectbox("Report currency", options, index=0,
                            help="All totals are shown in this currency. Accounts in other currencies are converted "
                                 "at the rates you set below.")
        others = [c for c in found_curs if c != base]
        if others:
            st.markdown(f"**Exchange rates** · value of 1 unit in {base}")
            rate_df = st.data_editor(
                pd.DataFrame({"Currency": others, "Rate": [float(ss.rates.get(c, 1.0)) for c in others]}),
                hide_index=True, disabled=["Currency"], key="rates_editor", width="stretch",
                column_config={"Rate": st.column_config.NumberColumn(min_value=0.000001, format="%.6g")})
            ss.rates.update(dict(zip(rate_df.Currency, rate_df.Rate)))
            if any(abs(ss.rates.get(c, 1.0) - 1.0) < 1e-12 for c in others):
                st.markdown('<p class="privacy">⚠ A rate is still 1.0. Enter the average rate for the year '
                            '(your bank app or a central bank website shows it).</p>', unsafe_allow_html=True)
        names_txt = st.text_area("Your name(s) as banks write them", value="\n".join(detected_names), height=90,
                                 help="Used to recognise transfers to and from your own accounts. One name per line; "
                                      "word order does not matter.")
        window = st.slider("Days allowed between the two sides of a transfer", 0, 7, 3)
        st.markdown('<p class="privacy">Files are processed in memory for this session only and are not stored.</p>',
                    unsafe_allow_html=True)

    owners = owner_tokens(names_txt.splitlines())
    owner_label = (names_txt.splitlines() or ["Account holder"])[0] or "Account holder"

    # ---------------------------------------------------------------- reconcile (everything below uses this)
    tx, dup_removed = consolidate(active, ss.labels, ss.rates, base)
    SYM = sym_of(base).strip() or base
    MF = f"{SYM} %,.2f"
    money = lambda x, signed=False: fmt_money(x, sym_of(base), signed)
    pairs = match_transfers(tx, owners, window) if len(tx) else pd.DataFrame()
    if len(pairs) and ss.rejected:
        pairs = pairs[~pairs.apply(lambda p: (p.out_uid, p.in_uid) in ss.rejected, axis=1)].reset_index(drop=True)
    tx = categorise(tx, pairs, owners, ss.overrides) if len(tx) else tx
    tx = spend_quality(tx, ss.quality_overrides) if len(tx) else tx
    checks = [statement_checks(s) for s in active]
    exc = exceptions(tx, checks, dup_removed)

    def need_data():
        st.markdown('<div class="empty"><b>No statements yet.</b><br>Add your bank statements on the '
                    '<b>Statements</b> page, or load a demo year to look around.</div>', unsafe_allow_html=True)

    # ================================================================ Statements
    if page == "Statements":
        st.title("Your statements")
        st.markdown('<p class="lede">Add statements from every bank and wallet you used this year: PDF, CSV, Excel '
                    'or OFX, as downloaded from the bank. Overlapping periods are fine; duplicates are counted once.</p>',
                    unsafe_allow_html=True)
        up = st.file_uploader("Bank statements", type=["pdf", "csv", "xlsx", "xls", "ofx", "qfx", "txt", "tsv"],
                              accept_multiple_files=True,
                              label_visibility="collapsed")
        if up:
            changed = False
            for f in up:
                if f.name not in ss.files:
                    ss.files[f.name] = f.getvalue()
                    changed = True
            if changed:
                st.rerun()
        c0, c1, c2, _ = st.columns([1.6, 1.1, 1, 1.6])
        if not ss.demo:
            prof = c0.selectbox("Demo year", list(DEMO_PROFILES), label_visibility="collapsed")
            if c1.button("Load demo year", type="secondary"):
                ss.demo = prof
                st.rerun()
        elif c1.button("Remove demo year", type="secondary"):
            ss.demo = None
            st.rerun()
        if ss.files and c2.button("Clear my files"):
            ss.files, ss.overrides, ss.rejected = {}, {}, set()
            st.rerun()
        for e in errors:
            st.error(e)
        if not sts:
            st.markdown('<div class="empty"><b>Start by adding statements.</b><br>Works with statements from banks and '
                        'wallets anywhere: PDF, CSV, Excel and OFX/QFX, in any currency, with dates and numbers written '
                        'the local way (1,234.56 or 1.234,56). The statement needs a date, a description and '
                        'debit/credit or amount columns.<br><br>Want to look around first? Pick a demo year (a '
                        'fictional person in Lagos or London) and load it.</div>', unsafe_allow_html=True)
            return
        st.subheader("Accounts found")
        st.caption("Rename accounts as you want them to appear in the report. Untick an account to leave it out.")
        acc_rows = {}
        for s in sts:
            a = acc_rows.setdefault(s.key, {"key": s.key, "Include": s.key not in ss.excluded, "Account name in report": ss.labels[s.key],
                                            "Bank": s.bank, "Account no.": s.account_number, "Type": s.account_type,
                                            "Currency": s.currency,
                                            "Statements": 0, "Transactions": 0, "From": s.txns.date.min(), "To": s.txns.date.max()})
            a["Statements"] += 1
            a["Transactions"] += len(s.txns)
            a["From"] = min(a["From"], s.txns.date.min()) if len(s.txns) else a["From"]
            a["To"] = max(a["To"], s.txns.date.max()) if len(s.txns) else a["To"]
        acc_df = pd.DataFrame(acc_rows.values())
        edited = st.data_editor(
            acc_df, hide_index=True, width="stretch", key="acc_editor",
            disabled=["Bank", "Account no.", "Type", "Currency", "Statements", "Transactions", "From", "To"],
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
        conv = [f"1 {c} = {ss.rates.get(c, 1.0):g} {base}" for c in sorted(set(ys["year_tx"].currency)) if c and c != base]
        if conv:
            st.caption(f"All amounts in {base}. Converted at: {', '.join(conv)} (change rates in the sidebar).")
        net_cls = "in" if ys["net"] >= 0 else "out"
        st.markdown(
            f'<div class="eq"><div class="term"><div class="lab">Money in from others</div><div class="val in">{money(ys["income"])}</div></div>'
            f'<div class="op">−</div><div class="term"><div class="lab">Money out to others</div><div class="val out">{money(ys["spending"])}</div></div>'
            f'<div class="op">=</div><div class="term result"><div class="lab">Net for the year</div><div class="val {net_cls}">{money(ys["net"], True)}</div></div></div>'
            f'<div class="aside">Bank charges <b>{money(ys["charges"])}</b> &nbsp;·&nbsp; Interest earned <b>{money(ys["interest"])}</b>'
            f' &nbsp;·&nbsp; Left out as moves between your own accounts and savings pockets <b>{money(ys["internal"])}</b>'
            f' &nbsp;·&nbsp; <b>{len(yexc)}</b> item{"s" if len(yexc) != 1 else ""} to review</div>',
            unsafe_allow_html=True)
        yq = ys["year_tx"][(ys["year_tx"].quality != "")].groupby("quality").money_out.sum()
        st.markdown(quality_bars([("Spending quality", yq.get("Good", 0.0), yq.get("Watch", 0.0), yq.get("Bad", 0.0))],
                                 money), unsafe_allow_html=True)
        st.caption("Each payment is judged on what it was for, the wording of its description and note "
                   "(sentiment analysis) and when it was made. See Monthly summary for the month-by-month story.")

        m = ys["monthly"].reset_index().rename(columns={"index": "Month"})
        long = m.melt("Month", ["Money in", "Money out"], var_name="Flow", value_name="Amount")
        bars = alt.Chart(long).mark_bar(size=14).encode(
            x=alt.X("Month:N", sort=MONTHS, title=None, axis=alt.Axis(labelAngle=0)),
            xOffset="Flow:N",
            y=alt.Y("Amount:Q", title=SYM, axis=alt.Axis(format="~s")),
            color=alt.Color("Flow:N", scale=alt.Scale(domain=["Money in", "Money out"], range=["#0B7A5C", "#B4232F"]),
                            legend=alt.Legend(orient="top", title=None)),
            tooltip=["Month", "Flow", alt.Tooltip("Amount:Q", format=",.2f")])
        net = alt.Chart(m).mark_line(point=alt.OverlayMarkDef(color="#14213D"), color="#14213D", strokeWidth=1.5).encode(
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
            c: st.column_config.NumberColumn(format="%,.2f" if "balance" in c.lower() else MF) for c in acc.columns
            if any(w in c.lower() for w in ("balance", "money", "own accounts"))} | {
            "First": st.column_config.DatetimeColumn(format="D MMM"), "Last": st.column_config.DatetimeColumn(format="D MMM")})

        a, b = st.columns(2)
        with a:
            st.subheader("Where the money went")
            cats = ys["by_category"].reset_index()
            cats = cats[cats.money_out > 0].sort_values("money_out", ascending=True)
            st.altair_chart(alt.Chart(cats).mark_bar(color="#B4232F").encode(
                x=alt.X("money_out:Q", title=SYM, axis=alt.Axis(format="~s")), y=alt.Y("category:N", sort=None, title=None, axis=alt.Axis(labelLimit=220)),
                tooltip=["category", alt.Tooltip("money_out:Q", format=",.2f", title="Money out")])
                .properties(height=max(160, 28 * len(cats))).configure_view(strokeWidth=0)
                .configure_axis(labelFont="IBM Plex Sans, Helvetica, Arial, sans-serif", titleFont="IBM Plex Sans, Helvetica, Arial, sans-serif"),
                width="stretch")
        with b:
            st.subheader("Where it came from")
            cats_in = ys["by_category"].reset_index()
            cats_in = cats_in[cats_in.money_in > 0].sort_values("money_in", ascending=True)
            st.altair_chart(alt.Chart(cats_in).mark_bar(color="#0B7A5C").encode(
                x=alt.X("money_in:Q", title=SYM, axis=alt.Axis(format="~s")), y=alt.Y("category:N", sort=None, title=None, axis=alt.Axis(labelLimit=220)),
                tooltip=["category", alt.Tooltip("money_in:Q", format=",.2f", title="Money in")])
                .properties(height=max(160, 28 * len(cats_in))).configure_view(strokeWidth=0)
                .configure_axis(labelFont="IBM Plex Sans, Helvetica, Arial, sans-serif", titleFont="IBM Plex Sans, Helvetica, Arial, sans-serif"),
                width="stretch")
        a, b = st.columns(2)
        money_cfg = {"total": st.column_config.NumberColumn("Total", format=MF),
                     "count": st.column_config.NumberColumn("Times")}
        with a:
            st.subheader("Top people and businesses paid")
            st.dataframe(ys["payees"].reset_index().rename(columns={"counterparty": "Paid to"}), hide_index=True,
                         width="stretch", column_config=money_cfg)
        with b:
            st.subheader("Top senders")
            st.dataframe(ys["payers"].reset_index().rename(columns={"counterparty": "Received from"}), hide_index=True,
                         width="stretch", column_config=money_cfg)

    # ================================================================ monthly summary
    elif page == "Monthly summary":
        ms = monthly_summary(tx, year)
        st.title("Monthly summary")
        if ms.empty:
            st.info(f"No transactions in {year}.")
            return
        months_ = list(ms.month)
        pick = st.segmented_control("Month", months_, default=months_[-1], key=f"ms_month_{year}",
                                    label_visibility="collapsed") or months_[-1]
        i = months_.index(pick)
        row, prev = ms.iloc[i], (ms.iloc[i - 1] if i > 0 else None)
        mname = pd.Timestamp(year=year, month=int(row.m), day=1).strftime("%B %Y")
        st.markdown(f'<p class="story"><b>{mname}.</b> {month_story(row, prev, money)}</p>', unsafe_allow_html=True)

        def delta(col, better_if_lower=False):
            if prev is None or not prev[col]:
                return "&nbsp;"
            ch = (row[col] - prev[col]) / abs(prev[col]) * 100
            if abs(ch) < 1:
                return f"about the same as {prev['month']}"
            return f"{'▲' if ch > 0 else '▼'} {abs(ch):.0f}% vs {prev['month']}"
        net_cls = "in" if row["net"] >= 0 else "out"
        st.markdown(
            '<div class="kpis">'
            f'<div class="kpi"><div class="lab">Came in</div><div class="val in">{money(row["money in"])}</div><div class="sub">{delta("money in")}</div></div>'
            f'<div class="kpi"><div class="lab">Went out</div><div class="val out">{money(row["money out"])}</div><div class="sub">{delta("money out")}</div></div>'
            f'<div class="kpi"><div class="lab">Kept</div><div class="val {net_cls}">{money(row["net"], True)}</div>'
            f'<div class="sub">{row["kept %"]:.0f}% of what came in</div></div>'
            f'<div class="kpi good"><div class="lab">Good spend</div><div class="val in">{money(row["good"])}</div>'
            f'<div class="sub">{row["good %"]:.0f}% of spending</div></div>'
            f'<div class="kpi bad"><div class="lab">Bad spend</div><div class="val out">{money(row["bad"])}</div>'
            f'<div class="sub">{row["bad %"]:.0f}% of spending · watch {money(row["watch"])}</div></div>'
            '</div>', unsafe_allow_html=True)
        yr = ms[["good", "watch", "bad"]].sum()
        st.markdown(quality_bars([(row["month"], row.good, row.watch, row.bad),
                                  (f"Year to {row['month']}" if i < len(ms) - 1 else str(year),
                                   *ms.iloc[: i + 1][["good", "watch", "bad"]].sum())] if i < len(ms) - 1 else
                                 [(row["month"], row.good, row.watch, row.bad), (str(year), yr.good, yr.watch, yr.bad)],
                                 money), unsafe_allow_html=True)

        mt = tx[(tx.date.dt.year == year) & (tx.date.dt.month == int(row.m)) & (~tx.internal)]
        MF0 = f"{SYM} %,.0f"
        a, b = st.columns([1, 1.45])
        with a:
            st.subheader("What came in")
            ci = mt[mt.money_in > 0].groupby("category").agg(amount=("money_in", "sum"), times=("uid", "count"))
            ci = ci.sort_values("amount", ascending=False).reset_index()
            st.dataframe(ci, hide_index=True, width="stretch", column_config={
                "category": "From", "amount": st.column_config.NumberColumn("Amount", format=MF0),
                "times": st.column_config.NumberColumn("Times")})
        with b:
            st.subheader("What went out")
            sp_ = mt[mt.money_out > 0]
            co = sp_.pivot_table(index="category", columns="quality", values="money_out", aggfunc="sum", fill_value=0.0)
            for q_ in ("Good", "Watch", "Bad"):
                if q_ not in co:
                    co[q_] = 0.0
            co["total"] = co[["Good", "Watch", "Bad"]].sum(axis=1)
            co = co.sort_values("total", ascending=False).reset_index()[["category", "total", "Good", "Watch", "Bad"]]
            st.dataframe(co, hide_index=True, width="stretch", column_config={
                "category": "Spent on", "total": st.column_config.NumberColumn("Total", format=MF0),
                **{q_: st.column_config.NumberColumn(q_, format=MF0) for q_ in ("Good", "Watch", "Bad")}})

        lst_cfg = {"date": st.column_config.DatetimeColumn("Date", format="D MMM, HH:mm"),
                   "description": st.column_config.TextColumn("Description", width="large"),
                   "money_out": st.column_config.NumberColumn("Amount", format=MF),
                   "quality_reason": st.column_config.TextColumn("Why", width="large")}
        st.subheader("Bad spend")
        bad = mt[mt.quality == "Bad"].sort_values("money_out", ascending=False)
        if bad.empty:
            st.success("No bad spend this month.")
        else:
            st.dataframe(bad[["date", "description", "money_out", "quality_reason"]], hide_index=True, width="stretch",
                         column_config=lst_cfg)
        with st.expander(f"Worth watching ({(mt.quality == 'Watch').sum()} payments)"):
            w_ = mt[mt.quality == "Watch"].sort_values("money_out", ascending=False)
            st.dataframe(w_[["date", "description", "money_out", "quality_reason"]], hide_index=True, width="stretch",
                         column_config=lst_cfg)
        st.caption("A label looks wrong? Change it in the Quality column on the Transactions page; the summary and the "
                   "download follow your choice.")

        st.subheader(f"Month by month, {year}")
        long = ms.melt("month", ["good", "watch", "bad"], var_name="quality", value_name="amount")
        long["quality"] = long.quality.str.capitalize()
        long["order"] = long.quality.map({"Good": 0, "Watch": 1, "Bad": 2})
        bars = alt.Chart(long).mark_bar(size=22).encode(
            x=alt.X("month:N", sort=MONTHS, title=None, axis=alt.Axis(labelAngle=0)),
            y=alt.Y("amount:Q", title=SYM, axis=alt.Axis(format="~s"), stack="zero"),
            color=alt.Color("quality:N", scale=alt.Scale(domain=list(QUALITY_COLORS), range=list(QUALITY_COLORS.values())),
                            legend=alt.Legend(orient="top", title=None)),
            order=alt.Order("order:Q"),
            tooltip=["month", "quality", alt.Tooltip("amount:Q", format=",.2f")])
        inc = alt.Chart(ms).mark_line(point=alt.OverlayMarkDef(color="#14213D"), color="#14213D", strokeWidth=1.5, strokeDash=[4, 3]).encode(
            x=alt.X("month:N", sort=MONTHS), y="money in:Q", tooltip=["month", alt.Tooltip("money in:Q", format=",.2f")])
        st.altair_chart((bars + inc).properties(height=300).configure_view(strokeWidth=0)
                        .configure_axis(gridColor="#E3E8E5", labelFont="IBM Plex Sans, Helvetica, Arial, sans-serif",
                                        titleFont="IBM Plex Sans, Helvetica, Arial, sans-serif")
                        .configure_legend(labelFont="IBM Plex Sans, Helvetica, Arial, sans-serif"), width="stretch")
        st.caption("Bars: spending per month split into good, watch and bad. Dashed line: money that came in.")
        tbl = ms[["month", "money in", "money out", "net", "good", "watch", "bad", "good %", "bad %", "biggest bad spend"]]
        st.dataframe(tbl, hide_index=True, width="stretch", column_config={
            **{c: st.column_config.NumberColumn(c.capitalize(), format=MF)
               for c in ("money in", "money out", "net", "good", "watch", "bad")},
            "good %": st.column_config.ProgressColumn("Good %", format="%.0f%%", min_value=0, max_value=100),
            "bad %": st.column_config.NumberColumn("Bad %", format="%.1f%%"),
            "month": "Month", "biggest bad spend": "Main bad spend"})
        with st.expander("How spending is judged"):
            st.markdown(
                "- **What it was for.** Needs (rent, food, bills, health, school, transport), family support, giving and "
                "debt repayment start as good. Wants (eating out, shopping, subscriptions, travel) and transfers to people "
                "start as worth watching. Betting, bank charges and interest paid start as bad.\n"
                "- **What the words say.** The description and the note typed on the transfer are read with VADER "
                "sentiment analysis, extended with money words: *school fees, savings, medicine, tithe* lean good; "
                "*bet, penalty, overdraft, shisha, alcohol, impulse* lean bad. Payee names are ignored, so a friend "
                "called Peace or Blessing does not make a payment look good.\n"
                "- **When it happened.** Wants paid between midnight and 5 am, or four or more similar payments on one "
                "day, lean bad.\n\n"
                "The score decides the label: good at 0.3 and above, bad at −0.4 and below, otherwise watch. "
                "Everything runs on this computer; nothing is sent to an online service.")

    # ================================================================ budget planner
    elif page == "Budget planner":
        ny = year + 1
        sp = spending_profile(tx, year)
        rec = recurring_payments(tx, year)
        st.title(f"Your {ny} budget")
        st.markdown(f'<p class="lede">Built from what you actually spent in {year}, across all your accounts '
                    f'({sp["n_months"]} month{"s" if sp["n_months"] != 1 else ""} of statements). Money moved between '
                    f'your own accounts is left out, so the plan reflects real spending.</p>', unsafe_allow_html=True)
        if sp["profile"].empty:
            st.markdown('<div class="empty">No spending found for this year yet.</div>', unsafe_allow_html=True)
            return
        net_avg = sp["income_avg"] - sp["spend_avg"]
        st.markdown(
            f'<div class="eq"><div class="term"><div class="lab">An average month in {year}: money in</div>'
            f'<div class="val in">{money(sp["income_avg"])}</div></div><div class="op">−</div>'
            f'<div class="term"><div class="lab">Money out</div><div class="val out">{money(sp["spend_avg"])}</div></div>'
            f'<div class="op">=</div><div class="term result"><div class="lab">Left each month</div>'
            f'<div class="val {"in" if net_avg >= 0 else "out"}">{money(net_avg, True)}</div></div></div>',
            unsafe_allow_html=True)

        st.subheader("Set your plan")
        c1, c2, c3, c4 = st.columns(4)
        income = c1.number_input(f"Monthly income in {ny} ({base})", min_value=0.0,
                                 value=float(nice_round(sp["income_avg"])), step=float(nice_round(sp["income_avg"] / 50) or 1))
        rise = c2.number_input("Expected price rise (%)", 0.0, 100.0, 10.0, 1.0,
                               help="How much more you expect the same things to cost next year (local inflation).")
        cut = c3.slider("Cut 'wants' by (%)", 0, 60, 20, 5,
                        help="Wants: eating out, shopping, subscriptions, travel, betting, personal care.")
        goal = c4.slider("Savings goal (% of income)", 0, 50, 20, 5)
        plan = suggest_budget(sp["profile"], rise / 100, cut / 100)
        key = f"{year}|{base}"
        edits = ss.budget_edits.get(key, {})
        plan["your budget"] = [float(edits.get(c, v)) for c, v in zip(plan.category, plan.suggested)]
        st.caption("Needs, giving and fees follow last year plus the price rise. Wants are trimmed by your cut. "
                   "Spending that could not be classified is trimmed by half that. Change any amount in the last column.")
        ed = st.data_editor(
            plan, hide_index=True, width="stretch", key=f"plan_editor_{key}",
            disabled=["category", "group", "last year (monthly avg)", "suggested", "note"],
            column_config={"category": "Category", "group": "Group",
                           "last year (monthly avg)": st.column_config.NumberColumn(f"{year} per month", format=MF),
                           "suggested": st.column_config.NumberColumn("Suggested", format=MF),
                           "note": st.column_config.TextColumn("Note"),
                           "your budget": st.column_config.NumberColumn(f"Your {ny} budget", format=MF, min_value=0.0)})
        changed = {c: v for c, v, s_ in zip(ed.category, ed["your budget"], plan.suggested) if v != s_}
        if changed != {k: v for k, v in edits.items() if k in set(plan.category)}:
            ss.budget_edits[key] = changed
            st.rerun()
        split = plan_split(ed, income)
        chip = "ok" if split["savings_pct"] >= goal else ("warn" if split["savings"] >= 0 else "bad")
        verdict = {"ok": "Meets your savings goal", "warn": "Below your savings goal", "bad": "Spends more than you earn"}[chip]
        st.markdown(
            f'<div class="aside">Planned spending <b>{money(split["total"])}</b> a month · left to save '
            f'<b>{money(split["savings"], True)}</b> ({split["savings_pct"]:.0f}% of income) &nbsp;'
            f'<span class="chip {chip}">{verdict}</span></div>', unsafe_allow_html=True)
        if chip != "ok" and income:
            gap = goal / 100 * income - split["savings"]
            st.markdown(f"To reach a {goal}% savings rate, trim another **{money(gap)}** a month, starting with the "
                        f"largest 'wants' and unsorted transfers in the table.")

        def bar(label, parts):
            total = max(100.0, sum(v for _, v, _ in parts))
            segs = "".join(
                f'<div class="seg" style="width:{100 * max(v, 0) / total:.2f}%;background:{c}" title="{n}: {v:.0f}%">'
                f'{f"{v:.0f}%" if v >= 7 else ""}</div>' for n, v, c in parts)
            return f'<div class="splitrow"><div class="splitlab">{label}</div><div class="splitbar">{segs}</div></div>'
        cols_ = [("Needs & obligations", "#14213D"), ("Wants", "#C9971C"), ("Savings", "#0B7A5C")]
        mine = [split["needs_pct"], split["wants_pct"], max(0.0, split["savings_pct"])]
        st.markdown(
            '<div class="split">' + bar("Your plan", [(n, v, c) for (n, c), v in zip(cols_, mine)])
            + bar("50/30/20 guide", [(n, v, c) for (n, c), v in zip(cols_, [50, 30, 20])])
            + '<div class="splitkey">' + "".join(f'<span><i style="background:{c}"></i>{n}</span>' for n, c in cols_)
            + "</div></div>", unsafe_allow_html=True)
        st.caption("The 50/30/20 guide: about half of income on needs, up to 30% on wants, at least 20% saved or used to "
                   "clear debt. It is a starting point; where rent is high, needs take more.")

        ins = budget_insights(sp, rec, ed, money, year, cut / 100)
        if ins:
            st.subheader(f"What your {year} statements say")
            st.markdown("\n".join(f"- {t}" for t in ins))
        st.subheader("Payments that repeat every month")
        if len(rec):
            st.dataframe(rec, hide_index=True, width="stretch", column_config={
                "payee": "Paid to", "category": "Category",
                "typical amount": st.column_config.NumberColumn("Usually", format=MF),
                "months": st.column_config.NumberColumn("Months seen"),
                "last paid": st.column_config.DatetimeColumn("Last paid", format="D MMM YYYY"),
                "per year": st.column_config.NumberColumn("Per year", format=MF)})
        else:
            st.markdown("None found yet. Repeating payments show up once three or more months of statements are uploaded.")

        st.subheader("Take it into the new year")
        wb_bytes = build_budget_workbook(ny, ed, income, base, sp, rec, ins, year)
        c1, c2 = st.columns(2)
        c1.download_button(f"Download {ny} budget and tracker (Excel)", wb_bytes, f"Budget_{ny}.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
        budget_csv = ed.assign(currency=base, made_from_year=year).to_csv(index=False)
        c2.download_button("Download budget file (CSV)", budget_csv, f"Budget_{ny}.csv", "text/csv")
        st.caption(f"The workbook has the plan month by month, a tracker to fill in during {ny} (it shows what is left "
                   f"in each category), your {year} spending by month, repeating payments and these insights. Keep the "
                   f"CSV: during {ny}, upload your new statements and this file below to see how you are doing.")
        with st.expander("Compare a saved budget with this year's spending"):
            bf = st.file_uploader("Budget file (CSV) downloaded from LedgerLens", type="csv", key="budget_upload")
            if bf is not None:
                try:
                    saved = pd.read_csv(bf)
                    if not {"category", "your budget"} <= set(saved.columns):
                        raise ValueError("missing columns")
                    bva = budget_vs_actual(saved, tx, year)
                    over = bva[bva.status == "Over budget"]
                    st.markdown(f"**{len(over)}** categor{'y is' if len(over) == 1 else 'ies are'} over budget so far in {year}.")
                    st.dataframe(bva, hide_index=True, width="stretch", column_config={
                        c: st.column_config.NumberColumn(c[:1].upper() + c[1:], format=MF)
                        for c in ("monthly budget", "budget so far", "actual so far", "left")})
                except Exception:
                    st.error("This file is not a LedgerLens budget file. Download one above, then upload it here.")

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
                        f'debits {fmt_money(c.get("debits", 0), sym_of(c.get("currency", "")))} · credits '
                        f'{fmt_money(c.get("credits", 0), sym_of(c.get("currency", "")))}</div><ul>{items}</ul></div>',
                        unsafe_allow_html=True)
        st.subheader(f"Months covered in {year}")
        st.caption("● full month covered · ◐ part of the month · blank: no statement uploaded for that month")
        st.dataframe(cov.fillna(""), width="stretch")
        if len(yexc):
            st.subheader("Items to review")
            st.dataframe(yexc.fillna({"account": "", "detail": ""}), hide_index=True, width="stretch", column_config={
                "type": st.column_config.TextColumn("Item"), "account": "Account",
                "amount": st.column_config.NumberColumn("Amount", format=MF),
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
                    f'matched total <b>{money(tx.set_index("uid").loc[ypairs.out_uid, "money_out"].sum() if len(ypairs) else 0)}</b></div>',
                    unsafe_allow_html=True)
        if len(ypairs):
            view = ypairs[["match_id", "date_out", "from_account", "to_account", "amount", "currency", "confidence",
                           "evidence", "days_apart", "out_uid", "in_uid"]].copy()
            view.insert(0, "Keep", True)
            ed = st.data_editor(view, hide_index=True, width="stretch", key="pairs_editor",
                                disabled=[c for c in view.columns if c != "Keep"],
                                column_config={"out_uid": None, "in_uid": None, "match_id": "Match",
                                               "date_out": st.column_config.DatetimeColumn("Sent", format="D MMM YYYY HH:mm"),
                                               "from_account": "From", "to_account": "To",
                                               "amount": st.column_config.NumberColumn("Amount", format="%,.2f"),
                                               "currency": "Currency",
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
                         column_config={"money_in": st.column_config.NumberColumn("Money in", format=MF),
                                        "money_out": st.column_config.NumberColumn("Money out", format=MF),
                                        "date": st.column_config.DatetimeColumn("Date", format="D MMM YYYY"),
                                        "account": "Account", "description": st.column_config.TextColumn("Description", width="large")})
        else:
            st.markdown("None. Every transfer to or from your own name was matched.")

    # ================================================================ transactions
    elif page == "Transactions":
        st.title("Transactions")
        y = ys["year_tx"]
        c1, c2, c3, c4, c5 = st.columns([2, 1.3, 1.3, 1, 1.1])
        q = c1.text_input("Search description or counterparty", placeholder="e.g. airtime, rent, Chioma")
        accs = c2.multiselect("Accounts", sorted(y.account.unique()))
        cats_sel = c3.multiselect("Categories", sorted(y.category.unique()))
        flow = c4.selectbox("Direction", ["All", "Money in", "Money out"])
        qual = c5.multiselect("Spend quality", ["Good", "Watch", "Bad"])
        v = y
        if q:
            v = v[v.description.str.contains(q, case=False, regex=False) | v.counterparty.str.contains(q, case=False, regex=False)]
        if accs:
            v = v[v.account.isin(accs)]
        if cats_sel:
            v = v[v.category.isin(cats_sel)]
        if flow != "All":
            v = v[v.money_in > 0] if flow == "Money in" else v[v.money_out > 0]
        if qual:
            v = v[v.quality.isin(qual)]
        st.markdown(f'<div class="aside"><b>{len(v):,}</b> transactions · in <b>{money(v.money_in.sum())}</b> · '
                    f'out <b>{money(v.money_out.sum())}</b> (including moves between your own accounts)</div>',
                    unsafe_allow_html=True)
        all_cats = list(dict.fromkeys(ALL_CATEGORIES + sorted(set(tx.category))))
        show = v[["uid", "date", "category", "quality", "account", "description", "money_in", "money_out", "balance",
                  "quality_reason", "match_id"]].copy()
        show["quality"] = show.quality.replace("", "—")
        ed = st.data_editor(show, hide_index=True, width="stretch", height=560, key="tx_editor",
                            disabled=[c for c in show.columns if c not in ("category", "quality")],
                            column_config={"uid": None,
                                           "date": st.column_config.DatetimeColumn("Date", format="D MMM YYYY HH:mm"),
                                           "account": "Account", "description": st.column_config.TextColumn("Description", width="medium"),
                                           "money_in": st.column_config.NumberColumn("Money in", format=MF),
                                           "money_out": st.column_config.NumberColumn("Money out", format=MF),
                                           "balance": st.column_config.NumberColumn("Balance", format=MF),
                                           "category": st.column_config.SelectboxColumn("Category", options=all_cats, required=True),
                                           "quality": st.column_config.SelectboxColumn("Quality", options=["Good", "Watch", "Bad"],
                                                                                       help="Good, worth watching, or bad spend. Change it if it looks wrong."),
                                           "quality_reason": st.column_config.TextColumn("Why", width="medium"),
                                           "match_id": "Match"})
        changed = {u: c for u, c, old in zip(ed.uid, ed.category, show.category) if c != old}
        q_changed = {u: c for u, c, old in zip(ed.uid, ed.quality, show.quality)
                     if old in QUALITY_COLORS and c in QUALITY_COLORS and c != old}
        if changed or q_changed:
            ss.overrides.update(changed)
            ss.quality_overrides.update(q_changed)
            st.rerun()
        st.caption("Change a category or a quality label to correct it; the report and the download update straight away. "
                   "Choosing 'Internal transfer' or an 'Own …' category leaves that row out of income and spending.")

    # ================================================================ download
    elif page == "Download":
        st.title(f"Download the {year} statement")
        ok = sum(c["status"] == "Verified" for c in checks)
        st.markdown(f'<p class="lede">An Excel workbook with the summary, the monthly summary of good and bad spend, monthly totals, categories, every transaction, '
                    f'the matched transfers, items to review, the statement checks and month coverage.</p>'
                    f'<div class="aside"><b>{ok} of {len(checks)}</b> statements verified · <b>{len(ypairs)}</b> own-account '
                    f'transfers matched · <b>{len(yexc)}</b> item{"s" if len(yexc) != 1 else ""} to review</div>',
                    unsafe_allow_html=True)
        if len(yexc):
            st.warning(f"{len(yexc)} item(s) still need attention (see Statement checks). You can download now; they are "
                       "listed on the workbook's Exceptions sheet.")
        xlsx = build_workbook(year, ys, ypairs, yexc, checks, cov, owner_label.title(), base)
        st.download_button("Download Excel workbook", xlsx, f"Reconciled_statement_{year}.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
        csv = ys["year_tx"].drop(columns=["row", "account_key"], errors="ignore").to_csv(index=False)
        st.download_button("Download transactions (CSV)", csv, f"Transactions_{year}.csv", "text/csv")
        st.subheader("What is in the workbook")
        st.dataframe(pd.DataFrame([
            ("Summary", "The year's totals, net position and each account's opening and closing balance", len(ys["accounts"])),
            ("Monthly summary", "Each month: what came in, what went out, good / watch / bad spend and a short story", 12),
            ("Monthly", "Money in, money out, bank charges and net per month", 12),
            ("By category", "Totals per category", len(ys["by_category"])),
            ("Transactions", "Every transaction from every account, with category, spend quality, reason and match",
             len(ys["year_tx"])),
            ("Internal transfers", "Each matched pair: from, to, amount, evidence", len(ypairs)),
            ("Exceptions", "Items to review: failed checks, unmatched own-account transfers, duplicates", len(yexc)),
            ("Statement checks", "Every check run on every statement, with the figures compared",
             sum(len(c.get("checks", [])) for c in checks)),
            ("Coverage", "Which months of the year each account's statements cover", len(cov)),
        ], columns=["Sheet", "Contents", "Rows"]), hide_index=True, width="stretch",
            column_config={"Contents": st.column_config.TextColumn(width="large")})


if __name__ == "__main__":
    main()
