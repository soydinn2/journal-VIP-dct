"""
D Capital Traders — FastAPI Backend Server (Vercel & Local Uvicorn Ready)
Handles:
- Universal Multi-Format File Parsing (PDF, Excel .xlsx/.xls/.csv, Word .docx/.doc, HTML, JSON, TXT)
- Automated Date, Session, Setup, R:R, Outcome & TradingView Snapshot Extraction
- Institutional Quantitative Metrics API (via quant.py)
- Cloud Firestore & Firebase Realtime Database Sync + Google OAuth Verification (via firebase_service.py)
"""

from __future__ import annotations

import csv
import io
import json
import os
import re
import zipfile
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional
from xml.etree import ElementTree as ET

from fastapi import FastAPI, File, Form, HTTPException, Query, Request, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
from pydantic import BaseModel, Field

from firebase_service import (
    FIREBASE_RTDB_URL,
    GOOGLE_CLIENT_ID,
    pull_workspace_from_cloud,
    push_workspace_to_cloud,
    verify_google_id_token,
)
from quant import compute_portfolio_metrics

# Optional binary document libraries (graceful fallback if unavailable)
try:
    import openpyxl  # type: ignore
except ImportError:
    openpyxl = None

try:
    import docx  # type: ignore
except ImportError:
    docx = None

try:
    from pypdf import PdfReader  # type: ignore
except ImportError:
    PdfReader = None


app = FastAPI(
    title="D Capital Traders — Performance Journal API",
    version="2.2.0",
    description="Institutional Trading Journal Parser, Quant Engine, and Firebase Cloud Vault API",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.exception_handler(Exception)
async def global_exception_handler(request: Request, exc: Exception) -> JSONResponse:
    """Prevent unhandled server crashes and return clean JSON diagnostics."""
    return JSONResponse(
        status_code=500,
        content={"status": "error", "detail": str(exc)},
    )


# ==============================================================================
# PYDANTIC REQUEST SCHEMAS
# ==============================================================================
class ParseTextRequest(BaseModel):
    raw_text: str = Field(default="", description="Journal text or extracted document content")
    default_date: Optional[str] = Field(default=None, description="Fallback ISO date YYYY-MM-DD")
    default_risk: float = Field(default=100.0, description="Default 1R risk per trade")
    account_id: str = Field(default="acc_dct_main", description="Target account ID")


class QuantMetricsRequest(BaseModel):
    trades: List[Dict[str, Any]] = Field(default_factory=list)
    starting_capital: float = Field(default=0.0)
    risk_pct: float = Field(default=1.0)


class CloudSyncPushRequest(BaseModel):
    workspace_key: str = Field(default="DCT-PRO-MASTER-VAULT")
    state: Dict[str, Any] = Field(default_factory=dict)


class GoogleAuthVerifyRequest(BaseModel):
    credential: str = Field(..., description="Google Identity Services JWT ID token")


# ==============================================================================
# UNIVERSAL DATE, SYMBOL, SETUP & TRADINGVIEW SNAPSHOT PARSER
# ==============================================================================
MONTH_MAP: Dict[str, int] = {
    "jan": 1, "januari": 1, "january": 1,
    "feb": 2, "februari": 2, "february": 2,
    "mar": 3, "maret": 3, "march": 3,
    "apr": 4, "april": 4,
    "mei": 5, "may": 5,
    "jun": 6, "juni": 6, "june": 6,
    "jul": 7, "juli": 7, "july": 7,
    "agu": 8, "ags": 8, "agustus": 8, "aug": 8, "august": 8,
    "sep": 9, "sept": 9, "september": 9,
    "okt": 10, "oktober": 10, "oct": 10, "october": 10,
    "nov": 11, "nop": 11, "november": 11, "nopember": 11,
    "des": 12, "desember": 12, "dec": 12, "december": 12,
}

FOREX_ALIASES = {
    "USTEC": "NAS100", "US100": "NAS100", "NDX": "NAS100", "NASDAQ": "NAS100",
    "DJ30": "US30", "DJI": "US30", "DOW": "US30",
    "US500": "SPX500", "SPX": "SPX500",
    "DE40": "GER40", "DAX": "GER40",
    "GOLD": "XAUUSD", "SILVER": "XAGUSD",
    "WTI": "USOIL", "BRENT": "UKOIL",
}

FOREX_SYMBOLS = {
    "NAS100", "USTEC", "US100", "NDX", "NASDAQ",
    "US30", "DJ30", "DJI", "SPX500", "US500", "SPX",
    "GER40", "DE40", "DAX", "UK100", "JP225", "DXY",
    "XAUUSD", "GOLD", "XAGUSD", "SILVER", "USOIL", "UKOIL", "WTI", "BRENT",
    "EURUSD", "GBPUSD", "USDJPY", "GBPJPY", "EURJPY",
    "AUDUSD", "NZDUSD", "USDCAD", "USDCHF", "EURGBP",
    "EURAUD", "EURCAD", "EURCHF", "GBPAUD", "GBPCAD",
    "GBPCHF", "AUDJPY", "AUDCAD", "AUDNZD", "CADJPY", "CHFJPY", "NZDJPY",
}

CRYPTO_ALIASES = {
    "BTC": "BTCUSDT", "ETH": "ETHUSDT", "SOL": "SOLUSDT", "XRP": "XRPUSDT",
    "BNB": "BNBUSDT", "DOGE": "DOGEUSDT", "SUI": "SUIUSDT", "LINK": "LINKUSDT",
    "ADA": "ADAUSDT", "AVAX": "AVAXUSDT", "TON": "TONUSDT",
}

CRYPTO_SYMBOLS = {
    "BTCUSDT", "ETHUSDT", "SOLUSDT", "XRPUSDT", "BNBUSDT",
    "DOGEUSDT", "SUIUSDT", "LINKUSDT", "ADAUSDT", "AVAXUSDT",
    "TONUSDT", "PEPEUSDT", "ARBUSDT", "OPUSDT", "NEARUSDT",
    "BTCUSD", "ETHUSD", "SOLUSD", "XRPUSD",
    "BTC", "ETH", "SOL", "XRP", "BNB", "DOGE", "SUI", "LINK", "ADA", "AVAX", "TON",
}

STOCK_SYMBOLS = {
    "NVDA", "AAPL", "TSLA", "MSFT", "AMZN", "META", "GOOGL", "GOOG",
    "AMD", "NFLX", "SPY", "QQQ", "IWM", "COIN", "PLTR", "SMCI",
    "ARM", "INTC", "DIS", "BA", "JPM",
    "BBCA", "BBRI", "BMRI", "BBNI", "TLKM", "ASII", "GOTO",
    "AMMN", "BREN", "ADRO", "UNTR", "ICBP", "INDF", "ANTM", "PTBA",
}


def build_valid_iso_date(year: int, month: int, day: int, context_year: Optional[int] = None) -> str:
    """Validate calendar components and return YYYY-MM-DD."""
    if 0 <= year < 100:
        year += 2000
    if context_year and abs(year - context_year) >= 5 and 2000 <= context_year <= 2099:
        year = context_year
    if not (2000 <= year <= 2100 and 1 <= month <= 12 and 1 <= day <= 31):
        return ""
    try:
        dt = datetime(year, month, day)
        return dt.strftime("%Y-%m-%d")
    except ValueError:
        return ""


def detect_flexible_date(text: str, context_year: Optional[int] = None) -> str:
    """Extract ISO date from formats like tgl 12/01/22, 18/1/22, 1/2/2022, 2022-01-12, 12 Jan 2022."""
    s = (text or "").strip()
    if not s:
        return ""

    # 1. YYYY-MM-DD or YYYY/MM/DD
    m = re.search(r"(?:^|[^\d])(20\d{2})[-/.](\d{1,2})[-/.](\d{1,2})(?:$|[^\d])", s)
    if m:
        iso = build_valid_iso_date(int(m.group(1)), int(m.group(2)), int(m.group(3)), context_year)
        if iso:
            return iso

    # 2. DD Month YYYY (e.g., 12 Jan 2022)
    m = re.search(r"(?:^|[^\d])(\d{1,2})[\s,./-]+([A-Za-z]{3,10})(?:[\s,./-]+(20\d{2}|\d{2}))?(?:$|[^A-Za-z\d])", s, re.I)
    if m:
        mon = MONTH_MAP.get(m.group(2).lower())
        if mon:
            yr = int(m.group(3)) if m.group(3) else (context_year or datetime.now().year)
            iso = build_valid_iso_date(yr, mon, int(m.group(1)), context_year)
            if iso:
                return iso

    # 3. DD/MM/YY or DD/MM/YYYY or MM/DD/YYYY
    m = re.search(r"(?:^|[^\d])(\d{1,2})[-/.](\d{1,2})[-/.](20\d{2}|\d{2})(?:$|[^\d])", s)
    if m:
        a, b, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if a > 12 >= b:
            return build_valid_iso_date(y, b, a, context_year)
        if b > 12 >= a:
            return build_valid_iso_date(y, a, b, context_year)
        return build_valid_iso_date(y, b, a, context_year) or build_valid_iso_date(y, a, b, context_year)

    return ""


def detect_symbol_and_market(text: str, fallback_symbol: str = "NAS100") -> tuple[str, str]:
    """Identify trading symbol and market class (Forex, Crypto, Stock Market)."""
    upper = (text or "").upper()
    tokens = re.findall(r"[A-Z0-9]{2,12}(?:\.JK)?", upper)
    for tok in tokens:
        if tok in FOREX_SYMBOLS:
            return FOREX_ALIASES.get(tok, tok), "Forex"
        if tok in CRYPTO_SYMBOLS:
            return CRYPTO_ALIASES.get(tok, tok), "Crypto"
        if tok in STOCK_SYMBOLS:
            return tok, "Stock Market"
        if tok.endswith(".JK"):
            return tok[:-3], "Stock Market"
    return fallback_symbol, "Forex"


def extract_tradingview_urls(text: str) -> List[str]:
    """Extract and clean TradingView snapshot URLs even when merged with adjacent words."""
    s = text or ""
    raw_matches = re.findall(r"https?://(?:[a-z0-9-]+\.)?tradingview\.com/x/([A-Za-z0-9_-]{8})", s, re.I)
    urls: List[str] = []
    for code in raw_matches:
        clean = f"https://www.tradingview.com/x/{code}/"
        if clean not in urls:
            urls.append(clean)

    other_urls = re.findall(r"https?://[^\s<>\"')]+", s, re.I)
    for u in other_urls:
        u_clean = u.rstrip(".,;")
        if "tradingview.com/x/" in u_clean.lower():
            continue
        if re.search(r"s3\.tradingview\.com|imgur\.com|ibb\.co|discordapp\.com|\.(png|jpg|jpeg|webp)(?:$|\?)", u_clean, re.I):
            if u_clean not in urls:
                urls.append(u_clean)
    return urls


def detect_setups(text: str) -> List[str]:
    """Detect ICT/SMC/Orderflow setup concepts from text."""
    s = text or ""
    rules = [
        (r"\bCISD\b", "CISD"),
        (r"\bIFVG\b", "IFVG"),
        (r"\bFVG\b", "FVG"),
        (r"\b(?:BB|BREAKER)\b", "BB"),
        (r"\b(?:OB|ORDER\s*BLOCK)\b", "OB"),
        (r"\bRJB\b", "RJB"),
        (r"\bSMT\b", "SMT"),
        (r"\bPDH\b", "PDH"),
        (r"\bPDL\b", "PDL"),
        (r"\bIRL\b", "IRL"),
        (r"\bLRLR\b", "LRLR"),
        (r"\bMSS\b", "MSS"),
        (r"\bBOS\b", "BOS"),
        (r"\bREVERSAL\b", "Reversal"),
        (r"\bCONTINU(?:E|ATION)\b", "Continuation"),
    ]
    found: List[str] = []
    for pat, label in rules:
        if re.search(pat, s, re.I) and label not in found:
            found.append(label)
    return found if found else ["Price Action"]


def detect_time_and_session(text: str) -> tuple[str, str]:
    """Extract session time (e.g., 2 am, 6 am, 8:30, 10 am) and trading session."""
    s = (text or "").lower()
    m = re.search(r"\b(1[0-2]|0?[1-9])(?::([0-5]\d))?\s*(am|pm)\b", s)
    if m:
        hr = int(m.group(1))
        mn = int(m.group(2) or 0)
        ampm = m.group(3)
        if ampm == "pm" and hr < 12:
            hr += 12
        if ampm == "am" and hr == 12:
            hr = 0
        time_str = f"{hr:02d}:{mn:02d}"
        if 1 <= hr <= 5:
            return time_str, "London"
        if 6 <= hr <= 11:
            return time_str, "New York AM"
        if 12 <= hr <= 16:
            return time_str, "New York PM"
        return time_str, "Asian"

    if "8:30" in s or "9:30" in s:
        return "08:30", "New York AM"
    return "09:30", "New York AM"


def parse_journal_text_to_trades(
    raw_text: str,
    default_date: Optional[str] = None,
    default_risk: float = 100.0,
    account_id: str = "acc_dct_main",
) -> List[Dict[str, Any]]:
    """
    Parse single-entry or multi-entry trading journal text into structured trade records.
    Handles dates, multiple setups per day, R:R ratios, WIN/LOSS (-1 / -1R), and Before/After links.
    """
    text = (raw_text or "").replace("\ufeff", "").replace("\u200b", "").strip()
    if not text:
        return []

    base_date = default_date or datetime.now().strftime("%Y-%m-%d")
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]

    global_symbol, global_market = detect_symbol_and_market(text[:300], "NAS100")
    current_date = base_date
    context_year: Optional[int] = None

    blocks: List[Dict[str, Any]] = []
    cur_lines: List[str] = []
    cur_urls: List[str] = []

    def flush_block() -> None:
        nonlocal cur_lines, cur_urls
        joined = " ".join(cur_lines).strip()
        if joined or cur_urls:
            blocks.append({
                "date": current_date,
                "text": joined,
                "urls": list(dict.fromkeys(cur_urls)),
            })
        cur_lines = []
        cur_urls = []

    for line in lines:
        detected_dt = detect_flexible_date(line, context_year)
        line_urls = extract_tradingview_urls(line)
        cleaned_line = re.sub(r"https?://[^\s<>\"')]+", "", line).strip()

        if re.fullmatch(r"[A-Za-z0-9._-]{2,12}", cleaned_line):
            sym, mkt = detect_symbol_and_market(cleaned_line, "")
            if sym:
                global_symbol, global_market = sym, mkt
                continue

        if detected_dt:
            if cur_lines or cur_urls:
                flush_block()
            current_date = detected_dt
            context_year = int(detected_dt[:4])
            remainder = re.sub(
                r"(?:tgl|tanggal|date)?\s*\d{1,2}[-/.]\d{1,2}[-/.](?:20\d{2}|\d{2})",
                "",
                cleaned_line,
                flags=re.I,
            ).strip()
            if remainder:
                cur_lines.append(remainder)
            if line_urls:
                cur_urls.extend(line_urls)
            continue

        is_setup_start = bool(
            re.search(r"\b(?:reversal|continue|continuation|2\s*am|6\s*am|8\s*am|9\s*am|10\s*am|8:30|fvg|ob|cisd|breaker|irl|pda)\b", cleaned_line, re.I)
        ) and not re.match(r"^(?:before|after)\b", cleaned_line, re.I)

        if is_setup_start and len(cur_urls) >= 2:
            flush_block()

        if cleaned_line:
            cur_lines.append(cleaned_line)
        if line_urls:
            cur_urls.extend(line_urls)

    flush_block()

    trades: List[Dict[str, Any]] = []
    for idx, blk in enumerate(blocks):
        txt = blk["text"]
        urls = blk["urls"]
        if not txt and not urls:
            continue
        if len(txt.split()) <= 2 and not urls and not re.search(r"(?:rr|1:|cisd|fvg|ob|buy|sell|long|short)", txt, re.I):
            continue

        sym, mkt = detect_symbol_and_market(txt, global_symbol)
        if not sym:
            sym, mkt = global_symbol, global_market

        time_str, session_str = detect_time_and_session(txt)
        setups = detect_setups(txt)

        rr_match = re.search(r"(?:rr\s*)?1\s*:\s*(\d+(?:\.\d+)?)", txt, re.I)
        rr_val = float(rr_match.group(1)) if rr_match else 2.0

        is_loss = bool(
            re.search(r"(?:^|[\s,])-\s*1(?:\s*r\b|\b)|(?:\bloss\b|\bsl\s*nya|\bstop\s*loss\b|\bcut\s*loss\b)", txt, re.I)
        )
        outcome = "LOSS" if is_loss else "WIN"
        pnl_val = round(-abs(default_risk), 2) if is_loss else round(abs(default_risk) * rr_val, 2)

        if re.search(r"\b(?:sell|short|bearish)\b", txt, re.I):
            direction = "SHORT"
        elif re.search(r"\b(?:buy|long|bullish|low\s*protect|protect\s*low)\b", txt, re.I):
            direction = "LONG"
        else:
            direction = "SHORT" if is_loss else "LONG"

        trades.append({
            "id": f"tr_srv_{int(datetime.now().timestamp())}_{idx}",
            "accountId": account_id,
            "marketClass": mkt,
            "date": blk["date"] or base_date,
            "time": time_str,
            "symbol": sym,
            "status": "Closed",
            "direction": direction,
            "session": session_str,
            "outcome": outcome,
            "plannedRisk": round(abs(default_risk), 2),
            "rr": rr_val,
            "fee": 0.0,
            "pnl": pnl_val,
            "setups": setups,
            "psychology": "Disciplined" if not is_loss else "Plan Followed (SL)",
            "disciplineNote": "",
            "snapshots": urls,
            "notes": txt,
        })

    return trades


def extract_text_from_docx_bytes(data: bytes) -> str:
    """Extract paragraphs, tables, and embedded hyperlink URLs from a .docx archive."""
    lines: List[str] = []
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            rels_map: Dict[str, str] = {}
            for name in zf.namelist():
                if name.startswith("word/_rels/") and name.endswith(".rels"):
                    rel_root = ET.fromstring(zf.read(name))
                    for rel in rel_root:
                        rid = rel.attrib.get("Id")
                        target = rel.attrib.get("Target")
                        if rid and target:
                            rels_map[rid] = target

            xml_targets = [
                n for n in zf.namelist()
                if re.match(r"^word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$", n)
            ]
            ns_w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
            ns_r = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

            for xml_name in xml_targets:
                root = ET.fromstring(zf.read(xml_name))
                for p in root.iter(f"{ns_w}p"):
                    buf: List[str] = []
                    for elem in p.iter():
                        if elem.tag == f"{ns_w}t" and elem.text:
                            buf.append(elem.text)
                        elif elem.tag in (f"{ns_w}br", f"{ns_w}cr"):
                            buf.append("\n")
                        elif elem.tag == f"{ns_w}tab":
                            buf.append("\t")
                        elif elem.tag == f"{ns_w}hyperlink":
                            rid = elem.attrib.get(f"{ns_r}id")
                            if rid and rid in rels_map:
                                buf.append(f" {rels_map[rid]} ")
                    para_str = "".join(buf).strip()
                    if para_str:
                        for sub in para_str.splitlines():
                            cleaned = re.sub(r"\s+", " ", sub).strip()
                            if cleaned:
                                lines.append(cleaned)
    except Exception:
        if docx is not None:
            document = docx.Document(io.BytesIO(data))
            lines = [p.text.strip() for p in document.paragraphs if p.text.strip()]
    return "\n".join(lines)


def extract_text_from_xlsx_bytes(data: bytes, filename: str) -> str:
    """Extract spreadsheet rows, formatted dates, and cell hyperlinks from .xlsx/.xls/.csv."""
    lower = filename.lower()
    if lower.endswith((".csv", ".tsv")):
        raw = data.decode("utf-8", errors="replace")
        reader = csv.reader(io.StringIO(raw))
        return "\n".join(" ".join(c.strip() for c in row if c.strip()) for row in reader if any(row))

    if openpyxl is None:
        return data.decode("utf-8", errors="ignore")

    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    out_lines: List[str] = []
    for sheet in wb.worksheets:
        for row in sheet.iter_rows():
            cells: List[str] = []
            for cell in row:
                raw_val = cell.value
                if isinstance(raw_val, datetime):
                    val = raw_val.strftime("%Y-%m-%d")
                else:
                    val = str(raw_val or "").strip()
                link = cell.hyperlink.target if cell.hyperlink and cell.hyperlink.target else ""
                if link and link not in val:
                    val = f"{val} {link}".strip()
                if val:
                    cells.append(val)
            if cells:
                out_lines.append(" ".join(cells))
    return "\n".join(out_lines)


def extract_text_from_pdf_bytes(data: bytes) -> str:
    """Extract page text and URI annotations from PDF documents."""
    if PdfReader is None:
        return data.decode("latin1", errors="ignore")

    reader = PdfReader(io.BytesIO(data))
    out_lines: List[str] = []
    for page in reader.pages:
        txt = page.extract_text() or ""
        if txt.strip():
            out_lines.append(txt.strip())
        if "/Annots" in page:
            for annot in page["/Annots"]:
                obj = annot.get_object()
                if "/A" in obj and "/URI" in obj["/A"]:
                    uri = str(obj["/A"]["/URI"])
                    if uri:
                        out_lines.append(uri)
    return "\n".join(out_lines)


# ==============================================================================
# API ROUTES
# ==============================================================================
@app.get("/")
def serve_frontend() -> FileResponse:
    """Serve the main single-page frontend application."""
    index_path = os.path.join(os.path.dirname(__file__), "index.html")
    if os.path.exists(index_path):
        return FileResponse(index_path, media_type="text/html")
    return JSONResponse({"status": "ok", "service": "D Capital Traders API"})


@app.get("/api/health")
def health_check() -> Dict[str, Any]:
    """Verify server readiness, Firebase RTDB target, and parser capabilities."""
    return {
        "status": "healthy",
        "timestamp_utc": datetime.now(timezone.utc).isoformat(),
        "firebase_rtdb_url": FIREBASE_RTDB_URL,
        "google_client_id_configured": bool(GOOGLE_CLIENT_ID),
        "parsers": {
            "docx": True,
            "xlsx": openpyxl is not None,
            "pdf": PdfReader is not None,
            "csv_txt_json": True,
        },
    }


@app.post("/api/parse-file")
async def parse_uploaded_file(
    file: UploadFile = File(...),
    default_date: Optional[str] = Form(default=None),
    default_risk: float = Form(default=100.0),
    account_id: str = Form(default="acc_dct_main"),
) -> Dict[str, Any]:
    """Parse uploaded PDF, Excel, Word (.docx), CSV, JSON, or TXT journal file."""
    content = await file.read()
    filename = file.filename or "journal.txt"
    lower = filename.lower()

    if lower.endswith((".docx", ".doc", ".odt")):
        extracted_text = extract_text_from_docx_bytes(content)
    elif lower.endswith((".xlsx", ".xls", ".csv", ".tsv")):
        extracted_text = extract_text_from_xlsx_bytes(content, filename)
    elif lower.endswith(".pdf"):
        extracted_text = extract_text_from_pdf_bytes(content)
    else:
        extracted_text = content.decode("utf-8", errors="replace")

    trades = parse_journal_text_to_trades(
        raw_text=extracted_text,
        default_date=default_date,
        default_risk=default_risk,
        account_id=account_id,
    )

    return {
        "status": "success",
        "filename": filename,
        "count": len(trades),
        "extracted_text": extracted_text,
        "trades": trades,
    }


@app.post("/api/parse-text")
def parse_manual_text(payload: ParseTextRequest) -> Dict[str, Any]:
    """Parse pasted journal text or manual notes into structured trade entries."""
    trades = parse_journal_text_to_trades(
        raw_text=payload.raw_text,
        default_date=payload.default_date,
        default_risk=payload.default_risk,
        account_id=payload.account_id,
    )
    return {
        "status": "success",
        "count": len(trades),
        "trades": trades,
    }


@app.post("/api/quant/metrics")
def calculate_quant_metrics(payload: QuantMetricsRequest) -> Dict[str, Any]:
    """Compute institutional portfolio metrics and attribution breakdowns."""
    metrics = compute_portfolio_metrics(
        trades=payload.trades,
        starting_capital=payload.starting_capital,
        risk_pct=payload.risk_pct,
    )
    return {
        "status": "success",
        "metrics": metrics,
    }


@app.post("/api/sync/push")
def api_push_cloud_workspace(payload: CloudSyncPushRequest) -> Dict[str, Any]:
    """Push workspace state to Firebase Realtime Database & Cloud Firestore."""
    result = push_workspace_to_cloud(payload.workspace_key, payload.state)
    return result


@app.get("/api/sync/pull")
def api_pull_cloud_workspace(
    workspace_key: str = Query(default="DCT-PRO-MASTER-VAULT"),
) -> Dict[str, Any]:
    """Pull workspace state from Firebase Realtime Database or Cloud Firestore."""
    result = pull_workspace_from_cloud(workspace_key)
    if not result.get("found"):
        raise HTTPException(status_code=404, detail="Workspace not found in cloud vault")
    return result


@app.post("/api/auth/google")
def api_verify_google_login(payload: GoogleAuthVerifyRequest) -> Dict[str, Any]:
    """Verify Google Sign-In ID token and return authenticated user workspace info."""
    profile = verify_google_id_token(payload.credential)
    if not profile:
        raise HTTPException(status_code=401, detail="Invalid Google Sign-In credential")
    return {
        "status": "authenticated",
        "profile": profile,
    }


if __name__ == "__main__":
    import uvicorn

    uvicorn.run("main:app", host="0.0.0.0", port=int(os.getenv("PORT", "8000")), reload=True)
