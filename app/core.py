"""Independent workbook calculations for the Foreign Assets & Income Tax Working Tool.

The engine intentionally reads source transaction and market/rate sheets, never copies
calculation tabs. It is a working-paper aid; it does not determine legal tax treatment.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Iterable
from concurrent.futures import ThreadPoolExecutor
from io import BytesIO
import re
from urllib.parse import quote, urlencode
from urllib.request import Request, urlopen

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter


@dataclass
class Issue:
    severity: str
    area: str
    message: str
    source: str = ""


def as_date(value: Any) -> date | None:
    if isinstance(value, datetime): return value.date()
    if isinstance(value, date): return value
    if isinstance(value, (int, float)):
        try:
            return (datetime(1899, 12, 30) + timedelta(days=value)).date()
        except (OverflowError, ValueError): return None
    if isinstance(value, str):
        value=value.strip()
        for fmt in ("%m/%d/%Y", "%m/%d/%y", "%d-%b-%Y", "%d-%b-%y", "%Y-%m-%d", "%d/%m/%Y"):
            try: return datetime.strptime(value, fmt).date()
            except ValueError: pass
    return None


def norm(s: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(s or "").lower())


def num(v: Any) -> float | None:
    if isinstance(v, bool) or v is None: return None
    if isinstance(v, (int,float)): return float(v)
    if isinstance(v, str):
        t=v.strip().replace(",","").replace("$","").replace("₹","")
        if t.startswith("(") and t.endswith(")"): t="-"+t[1:-1]
        try: return float(t)
        except ValueError: return None
    return None


def rows_from_sheet(ws):
    return [list(r) for r in ws.iter_rows(values_only=True)]


def find_header(rows, candidates: Iterable[str], limit=20):
    cands=[norm(x) for x in candidates]
    for i,row in enumerate(rows[:limit]):
        keys=[norm(x) for x in row]
        if any(k and any(k in x or x in k for x in keys if x) for k in cands): return i, keys
    return None, []


def load_rate_series(path: str, sheet: str, date_col: int, value_col: int):
    wb=load_workbook(path, data_only=True, read_only=True)
    ws=wb[sheet]
    out=[]
    for i,row in enumerate(ws.iter_rows(values_only=True),1):
        d=as_date(row[date_col-1] if len(row)>=date_col else None)
        v=num(row[value_col-1] if len(row)>=value_col else None)
        if d and v is not None and v>0: out.append((d,v,i))
    wb.close()
    return sorted(out)


def lookup_rate(series, target: date, mode="on_or_before"):
    qualifying=[x for x in series if x[0] <= target]
    return qualifying[-1] if qualifying else None


def normalize_data_root(path: str | Path | None):
    """Accept either the repository root or its `data/` directory."""
    if not path:return None
    candidate=Path(path).expanduser().resolve()
    if (candidate/"SBI-TT-rate").is_dir() or (candidate/"stock-history").is_dir():return candidate
    if (candidate/"data").is_dir():return candidate/"data"
    return candidate


FEED_REPOSITORY="naimesharena/RSU"
FEED_BRANCH="arena/d0bb8a22-rsu"
FEED_FILES=(
    "data/stock-history/US_Stock_History.xlsx",
    "data/SBI-TT-rate/USD.xlsx",
    "data/RBI-reference-rate/USD.xlsx",
    "final Calculation sheet-2025-26- DEEPAK.xlsx",
)


def fetch_live_feed_data(include_stock=True):
    """Fetch required feed blobs on demand into memory; never persist them locally."""
    requested_files=FEED_FILES if include_stock else tuple(path for path in FEED_FILES if "stock-history" not in path)
    def fetch_one(relative_path):
        api_url=(f"https://api.github.com/repos/{FEED_REPOSITORY}/contents/"
                 f"{quote(relative_path,safe='/')}?{urlencode({'ref':FEED_BRANCH})}")
        request=Request(api_url,headers={"Accept":"application/vnd.github.raw+json",
                                         "User-Agent":"RSU-tax-working-tool"})
        try:
            with urlopen(request,timeout=20) as response:payload=response.read(50*1024*1024+1)
            if len(payload)>50*1024*1024:raise ValueError("Feed file exceeded 50 MB safety limit")
            if not payload:raise ValueError("GitHub returned an empty feed file")
            return relative_path,payload,None
        except Exception as exc:
            return relative_path,None,Issue("Error","Daily Feed Fetch",
                f"Could not fetch {relative_path} from {FEED_BRANCH}: {exc}.",relative_path)
    blobs={};issues=[]
    with ThreadPoolExecutor(max_workers=len(requested_files)) as executor:
        for relative_path,payload,issue in executor.map(fetch_one,requested_files):
            if payload is not None:blobs[relative_path]=payload
            if issue:issues.append(issue)
    return blobs,issues


def _open_workbook_source(source):
    if isinstance(source,(bytes,bytearray,memoryview)):source=BytesIO(source)
    return load_workbook(source,data_only=True,read_only=True)


def find_legacy_exchange_workbook(data_root: str | Path):
    """Find the feed checkout's historical calculation workbook with an `exchangerate` tab."""
    root=Path(data_root)
    candidates=[]
    folders=(root,root.parent) if root.name.lower()=="data" else (root,)
    for folder in folders:
        if not folder.is_dir():continue
        candidates.extend(folder.glob("*.xlsx"))
    candidates=sorted(set(candidates),key=lambda p:(0 if "calculation" in p.name.lower() else 1,p.name.lower()))
    for path in candidates:
        try:
            wb=load_workbook(path,read_only=True,data_only=True)
            has_sheet=any(name.strip().lower()=="exchangerate" for name in wb.sheetnames)
            wb.close()
            if has_sheet:return path
        except Exception:continue
    return None


def read_legacy_exchange_rates(data_root: str | Path | None, currency="USD", workbook_blob=None):
    """Read historical SBI TT BUY data from a local or in-memory `exchangerate` tab."""
    if currency.upper()!="USD":return [],[]
    path=find_legacy_exchange_workbook(data_root) if data_root else None
    source=workbook_blob if workbook_blob is not None else path
    if source is None:return [],[]
    label="final Calculation sheet-2025-26- DEEPAK.xlsx | exchangerate" if workbook_blob is not None else f"{path.name} | exchangerate"
    points=[];issues=[]
    try:
        wb=_open_workbook_source(source)
        ws=next(ws for ws in wb.worksheets if ws.title.strip().lower()=="exchangerate")
        rows=rows_from_sheet(ws);header_i,headers=find_header(rows,["DATE","TT BUY"])
        di=next((i for i,h in enumerate(headers) if h=="date"),None)
        vi=next((i for i,h in enumerate(headers) if h=="ttbuy"),None)
        if header_i is None or di is None or vi is None:
            issues.append(Issue("Review","Historical SBI TT Feed",f"Could not find DATE and TT BUY columns in {label}."))
        else:
            for row_no,row in enumerate(rows[header_i+1:],header_i+2):
                raw_date=row[di] if di<len(row) else None
                d=as_date(raw_date);value=num(row[vi] if vi<len(row) else None)
                if not d or value is None or value<=0:continue
                stamp=raw_date.strftime("%H:%M:%S") if isinstance(raw_date,datetime) else str(raw_date or "")
                points.append((d,stamp,0,row_no,value,label))
        wb.close()
    except Exception as exc:issues.append(Issue("Error","Historical SBI TT Feed",str(exc),label))
    return points,issues


def load_repository_rates(data_root: str | Path | None, currency="USD", feed_files=None):
    """Load SBI TT BUY and RBI reference data from local files or live in-memory blobs.

    Returns (sbi, rbi, issues). SBI points are (date, INR per one FC unit, row, source).
    Historical USD rates are read from the legacy `exchangerate` sheet, then merged
    with per-currency daily SBI cards. RBI is a marked fallback only when no SBI quote
    exists on/before the lookup date; RBI reference is not equivalent to the tax TT rate.
    """
    root=normalize_data_root(data_root);feed_files=feed_files or {};currency=currency.upper()
    sbi=[];rbi=[];issues=[]
    if not root and not feed_files:
        return sbi,rbi,[Issue("Review","Daily Rate Feed","No local feed folder or live repository data was available.")]
    legacy_blob=feed_files.get("final Calculation sheet-2025-26- DEEPAK.xlsx")
    legacy_points,legacy_issues=read_legacy_exchange_rates(root,currency,legacy_blob)
    issues.extend(legacy_issues);sbi_points=list(legacy_points)
    sbi_relative=f"data/SBI-TT-rate/{currency}.xlsx"
    sbi_path=(root/"SBI-TT-rate"/f"{currency}.xlsx") if root else None
    sbi_source=feed_files.get(sbi_relative)
    if sbi_source is None and sbi_path and sbi_path.exists():sbi_source=sbi_path
    daily_sbi_found=sbi_source is not None
    if sbi_source is not None:
        source_label=(f"{sbi_relative} ({FEED_BRANCH})" if isinstance(sbi_source,(bytes,bytearray,memoryview)) else str(sbi_path))
        try:
            wb=_open_workbook_source(sbi_source)
            ws=next((ws for ws in wb.worksheets if ws.title.upper()==currency),wb[wb.sheetnames[0]])
            rows=rows_from_sheet(ws);header_i,headers=find_header(rows,["DATE","TT BUY"])
            di=next((i for i,h in enumerate(headers) if h=="date"),None)
            vi=next((i for i,h in enumerate(headers) if h=="ttbuy"),None)
            ti=next((i for i,h in enumerate(headers) if h=="cardtime"),None)
            if header_i is None or di is None or vi is None:
                issues.append(Issue("Review","SBI TT Feed",f"Could not find DATE and TT BUY columns in {source_label}."))
            else:
                for row_no,row in enumerate(rows[header_i+1:],header_i+2):
                    raw_date=row[di] if di<len(row) else None
                    d=as_date(raw_date);value=num(row[vi] if vi<len(row) else None)
                    if not d or value is None or value<=0:continue
                    stamp=str(row[ti] or "") if ti is not None and ti<len(row) else ""
                    sbi_points.append((d,stamp,1,row_no,value,f"{source_label} | {ws.title}"))
            wb.close()
        except Exception as exc:issues.append(Issue("Error","SBI TT Feed",str(exc),source_label))
    divisor=100 if currency in {"JPY","THB","KRW"} else 1
    sbi_points.sort(key=lambda point:(point[0],point[1],point[2],point[3]))
    sbi=[(d,value/divisor,row_no,source) for d,stamp,priority,row_no,value,source in sbi_points]
    if not daily_sbi_found and not legacy_points:
        issues.append(Issue("Review","SBI TT Feed",f"No SBI TT data for {currency} was found in the daily currency workbook or historical exchangerate sheet.",sbi_relative))
    elif not daily_sbi_found and legacy_points:
        issues.append(Issue("Review","SBI TT Feed",f"No per-currency SBI workbook for {currency}; only historical exchangerate data is available and may be stale.",sbi_relative))

    rbi_relative=f"data/RBI-reference-rate/{currency}.xlsx"
    rbi_path=(root/"RBI-reference-rate"/f"{currency}.xlsx") if root else None
    rbi_source=feed_files.get(rbi_relative)
    if rbi_source is None and rbi_path and rbi_path.exists():rbi_source=rbi_path
    if rbi_source is not None:
        source_label=(f"{rbi_relative} ({FEED_BRANCH})" if isinstance(rbi_source,(bytes,bytearray,memoryview)) else str(rbi_path))
        try:
            wb=_open_workbook_source(rbi_source)
            ws=next((ws for ws in wb.worksheets if ws.title.upper()==currency),wb[wb.sheetnames[0]])
            rows=rows_from_sheet(ws);header_i,headers=find_header(rows,["DATE","RATE PER 1 FC"])
            if header_i is None:header_i,headers=find_header(rows,["DATE","RBI REFERENCE RATE"])
            di=next((i for i,h in enumerate(headers) if h=="date"),None)
            vi=next((i for i,h in enumerate(headers) if h=="rateper1fc"),None)
            raw_i=next((i for i,h in enumerate(headers) if h=="rbireferencerate"),None)
            unit_i=next((i for i,h in enumerate(headers) if h=="unitfc"),None)
            if header_i is None or di is None or (vi is None and raw_i is None):
                issues.append(Issue("Review","RBI Reference Feed",f"Could not find a usable date/rate column in {source_label}."))
            else:
                for row_no,row in enumerate(rows[header_i+1:],header_i+2):
                    d=as_date(row[di] if di<len(row) else None)
                    value=num(row[vi] if vi is not None and vi<len(row) else None)
                    if value is None and raw_i is not None:
                        value=num(row[raw_i] if raw_i<len(row) else None)
                        unit=num(row[unit_i] if unit_i is not None and unit_i<len(row) else 1) or 1
                        value=value/unit if value is not None else None
                    if d and value and value>0:rbi.append((d,value,row_no))
            wb.close();rbi.sort()
        except Exception as exc:issues.append(Issue("Error","RBI Reference Feed",str(exc),source_label))
    else:issues.append(Issue("Review","RBI Reference Feed",f"No RBI reference workbook for {currency} was found.",rbi_relative))
    return sbi,rbi,issues


def lookup_repository_rate(sbi_rates, rbi_rates, target: date):
    """SBI TT BUY is primary; RBI is a marked fallback only if no prior SBI exists.

    When SBI has no quote on the target date, use the latest prior SBI business-day
    quote before consulting RBI. This respects the source repository's Rule 115 note
    and prevents a same-day RBI mid-rate from silently replacing an earlier SBI TT rate.
    """
    point=lookup_rate(sbi_rates,target)
    if point:return point,"SBI TT BUY"
    point=lookup_rate(rbi_rates,target)
    return (point,"RBI reference fallback") if point else (None,None)


def read_gl_files(paths: list[str]):
    records=[]; issues=[]
    # Expanded brokerage exports: data rows identified by Record Type=Sell and named columns.
    for path in paths:
        try:wb=load_workbook(path,data_only=True,read_only=True)
        except Exception as exc:
            issues.append(Issue("Error","G&L Import",str(exc),path));continue
        matched=False
        for ws in wb.worksheets:
            rows=rows_from_sheet(ws)
            header_i,headers=find_header(rows,["Record Type","Date Acquired","Adjusted Cost Basis","Total Proceeds"])
            if header_i is None: continue
            matched=True
            ix={h:i for i,h in enumerate(headers) if h}
            def col(*names):
                for name in names:
                    key=norm(name)
                    if key in ix:return ix[key]
                return None
            fields={"record":col("Record Type"),"symbol":col("Symbol"),"qty":col("Quantity"),"acq":col("Date Acquired"),"basis":col("Adjusted Cost Basis"),"sold":col("Date Sold"),"proceeds":col("Total Proceeds"),"plan":col("Plan Type")}
            required=["record","qty","acq","basis","sold","proceeds"]
            if any(fields[k] is None for k in required):
                issues.append(Issue("Review","G&L Import",f"Could not map required transaction columns in {ws.title}.",path)); continue
            for rn,row in enumerate(rows[header_i+1:],header_i+2):
                record=str(row[fields['record']] or "").strip().lower() if fields['record']<len(row) else ""
                if record not in ("sell","sale","sold"): continue
                get=lambda key: row[fields[key]] if fields[key] is not None and fields[key]<len(row) else None
                acq=as_date(get("acq")); sold=as_date(get("sold")); qty=num(get("qty")); basis=num(get("basis")); proceeds=num(get("proceeds"))
                if not acq or qty is None or basis is None:
                    issues.append(Issue("Review","G&L Import",f"Incomplete transaction at {ws.title}!row {rn}.",path)); continue
                records.append({"symbol":str(get("symbol") or "").strip().upper(),"plan":get("plan"),"quantity":qty,"acquired":acq,"basis_usd":basis,"sold":sold,"proceeds_usd":proceeds,"source":f"{Path(path).name} | {ws.title}!row {rn}"})
        wb.close()
        if not matched:issues.append(Issue("Review","G&L Import","No worksheet with supported G&L Expanded sale columns was found.",path))
    return records,issues


def read_holding_files(paths: list[str]):
    """Read currently sellable acquisition lots from ByStatus Expanded exports.

    These rows are treated as candidate unsold lots, not blindly trusted as-of balances.
    Each lot is subsequently reconstructed at reporting dates and compared with PDF
    statement position quantities.
    """
    records=[]; issues=[]
    for path in paths:
        try:
            wb=load_workbook(path,data_only=True,read_only=True)
            found=False
            for ws in wb.worksheets:
                if "sellable" not in norm(ws.title):
                    continue
                rows=rows_from_sheet(ws)
                header_i,headers=find_header(rows,["Sellable Qty.","Date Acquired","Record Type"])
                if header_i is None: continue
                ix={h:i for i,h in enumerate(headers) if h}
                def col(*names):
                    for name in names:
                        key=norm(name)
                        if key in ix:return ix[key]
                    return None
                fields={"record":col("Record Type"),"symbol":col("Symbol"),"plan":col("Plan Type"),"acq":col("Date Acquired"),"qty":col("Sellable Qty.")}
                if any(fields[k] is None for k in ("record","symbol","acq","qty")):
                    issues.append(Issue("Review","ByStatus Import",f"Could not map Record Type, Symbol, Date Acquired and Sellable Qty. in {ws.title}.",path));continue
                found=True
                for rn,row in enumerate(rows[header_i+1:],header_i+2):
                    record=str(row[fields["record"]] or "").strip().lower() if fields["record"]<len(row) else ""
                    if record not in ("grant","purchase"):continue
                    get=lambda key: row[fields[key]] if fields[key] is not None and fields[key]<len(row) else None
                    sym=str(get("symbol") or "").strip().upper();acq=as_date(get("acq"));qty=num(get("qty"))
                    if not sym or not acq or qty is None or qty<=0:
                        issues.append(Issue("Review","ByStatus Import",f"Invalid open holding at {ws.title}!row {rn}.",path));continue
                    records.append({"symbol":sym,"plan":get("plan"),"quantity":qty,"acquired":acq,"basis_usd":None,"sold":None,"proceeds_usd":None,"source":f"{Path(path).name} | {ws.title}!row {rn}","origin":"ByStatus candidate holding"})
            wb.close()
            if not found:issues.append(Issue("Review","ByStatus Import","No Sellable worksheet with recognizable holdings rows was found.",path))
        except Exception as exc:
            issues.append(Issue("Error","ByStatus Import",str(exc),path))
    return records,issues


def read_market_sheet(path, sheet: str):
    wb=_open_workbook_source(path); ws=wb[sheet]; rows=rows_from_sheet(ws); wb.close()
    header_i,headers=find_header(rows,["Date","Close/Last","High"])
    if header_i is None: return [], "No recognizable Date/Close/High headers"
    def ix(*names):
        for n in names:
            for j,h in enumerate(headers):
                if norm(n) in h:return j
        return None
    di=ix("Date"); ci=ix("Close/Last","Close","Last"); hi=ix("High")
    if di is None or ci is None:return [],"Date and Close columns are required"
    out=[]
    for rn,row in enumerate(rows[header_i+1:],header_i+2):
        d=as_date(row[di] if di<len(row) else None); close=num(row[ci] if ci<len(row) else None); high=num(row[hi] if hi is not None and hi<len(row) else None)
        if d and close is not None:out.append((d,close,high,rn))
    return sorted(out),None


def _statement_end_date(text: str) -> date | None:
    for line in text.splitlines()[:4]:
        if "for the period" not in line.lower():continue
        match=re.search(r"For the Period\s+([A-Za-z]+)\s+\d{1,2}\s*-\s*(?:([A-Za-z]+)\s*)?(\d{1,2}),?\s*(\d{4})",line,re.I)
        if match:
            month=match.group(2) or match.group(1)
            try:return datetime.strptime(f"{month} {match.group(3)} {match.group(4)}","%B %d %Y").date()
            except ValueError:
                try:return datetime.strptime(f"{month} {match.group(3)} {match.group(4)}","%b %d %Y").date()
                except ValueError:pass
    # Statement covers commonly contain the exact ending date as well.
    m=re.search(r"Ending Total Value\s*\(as of\s*(\d{1,2}/\d{1,2}/\d{2,4})",text,re.I)
    return as_date(m.group(1)) if m else None


def _extract_pdf_stock_positions(text: str, file_name: str, page_number: int, symbols=("AMD","QCOM")):
    report_date=_statement_end_date(text)
    if not report_date or "securitydescriptionquantityshareprice" not in norm(text):return []
    out=[]
    for symbol in symbols:
        # E*TRADE table row e.g. QUALCOMM INC (QCOM) 152.000 $171.050 ...
        match=re.search(rf"\({re.escape(symbol)}\)\s+([\d,]+\.\d+)",text,re.I)
        if not match:continue
        shares=num(match.group(1))
        if shares is not None:
            out.append({"symbol":symbol,"date":report_date,"shares":shares,"source":f"{file_name} | PDF page {page_number}"})
    return out


def _extract_pdf_cash_events(text: str, file_name: str, page_number: int, symbols=("AMD","QCOM")):
    """Extract simple cash-flow activity rows from selectable E*TRADE PDF text."""
    report_date=_statement_end_date(text)
    if not report_date:return []
    lines=text.splitlines()
    start=next((i for i,line in enumerate(lines) if "cash flow activity by date" in line.lower()),None)
    if start is None:return []
    events=[]
    row_re=re.compile(r"^(\d{1,2}/\d{1,2})(?:\s+\d{1,2}/\d{1,2})?\s+(.+)$")
    amount_re=re.compile(r"\(?\$?\s*-?[\d,]+\.\d{2}\)?")
    for line_no,line in enumerate(lines[start+1:],start+2):
        if any(key in line.upper() for key in ("NET CREDITS", "MONEY MARKET FUND", "TRANSFERS, CORPORATE ACTIONS")):break
        m=row_re.match(line.strip())
        if not m:continue
        date_token,detail=m.groups()
        category_match=re.match(r"(Qualified Dividend|Tax Withholding|Interest Income)\b(.*)",detail,re.I)
        if not category_match:continue
        kind=category_match.group(1).lower();description=category_match.group(2).strip()
        amounts=amount_re.findall(description)
        if not amounts:continue
        amount=num(amounts[-1])
        if amount is None:continue
        mm,dd=map(int,date_token.split("/"))
        year=report_date.year-1 if mm>report_date.month and report_date.month<=3 else report_date.year
        try:event_date=date(year,mm,dd)
        except ValueError:continue
        symbol=""
        upper=description.upper()
        if "QUALCOMM" in upper:symbol="QCOM"
        elif "ADVANCED MICRO DEVICES" in upper or re.search(r"\bAMD\b",upper):symbol="AMD"
        else:
            symbol=next((s for s in symbols if re.search(rf"\b{re.escape(s)}\b",upper)),"")
        event_kind="dividend" if kind=="qualified dividend" else ("withholding" if kind=="tax withholding" else "interest")
        events.append({"date":event_date,"kind":event_kind,"symbol":symbol,"description":description,
                       "amount":amount,"currency":"USD","source":f"{file_name} | PDF page {page_number} | line {line_no}"})
    return events


def pdf_extract(paths, symbols=("AMD","QCOM")):
    extracted=[]; issues=[]; stock_positions=[]; cash_events=[]
    for path in paths:
        try:
            import pdfplumber
            with pdfplumber.open(path) as pdf:
                for pageno,page in enumerate(pdf.pages,1):
                    text=(page.extract_text() or "").strip()
                    extracted.append((Path(path).name,pageno,text,"Text extraction" if text else "OCR needed"))
                    if not text: issues.append(Issue("Review","PDF Extraction",f"Page {pageno} has no selectable text; OCR/manual review required.",Path(path).name))
                    else:
                        stock_positions.extend(_extract_pdf_stock_positions(text,Path(path).name,pageno,symbols))
                        cash_events.extend(_extract_pdf_cash_events(text,Path(path).name,pageno,symbols))
        except ImportError:
            issues.append(Issue("Review","PDF Extraction","Install pdfplumber to extract PDF text; source file retained in audit list.",Path(path).name))
        except Exception as exc:
            issues.append(Issue("Error","PDF Extraction",str(exc),Path(path).name))
    return extracted,issues,stock_positions,cash_events


def make_output(*, fy_start: int, gl_paths: list[str] | None = None, holding_paths: list[str] | None = None,
                market_path: str | None = None, market_sheets: dict[str,str] | None = None,
                rate_path: str | None = None, rate_sheet: str = "", rate_date_col: int = 1,
                rate_value_col: int = 2, pdf_paths: list[str] | None = None, output_path: str,
                data_root: str | None = None, rate_currency: str = "USD", use_repo_rates: bool = False,
                rate_rule: str="preceding month-end"):
    fy_start_date=date(fy_start,4,1); fy_end=date(fy_start+1,3,31)
    cy_start=date(fy_start,1,1); cy_end=date(fy_start,12,31)
    issues=[];gl_paths=gl_paths or [];holding_paths=holding_paths or [];pdf_paths=pdf_paths or [];market_sheets=market_sheets or {}
    sale_lots,more=read_gl_files(gl_paths);issues.extend(more)
    open_lots,holding_issues=read_holding_files(holding_paths);issues.extend(holding_issues)
    lots=sale_lots+open_lots
    symbols=sorted({x['symbol'] for x in lots if x['symbol']})
    feed_files={};data_root=normalize_data_root(data_root)
    if use_repo_rates and not data_root and rate_currency.upper()=="USD":
        feed_files,feed_issues=fetch_live_feed_data(include_stock=bool(symbols and not market_path))
        issues.extend(feed_issues)
    if data_root and not market_path:
        bundled_market=data_root/"stock-history"/"US_Stock_History.xlsx"
        if bundled_market.exists():market_path=str(bundled_market)
    market_blob=feed_files.get("data/stock-history/US_Stock_History.xlsx")
    if not gl_paths:issues.append(Issue("Review","G&L Import","No G&L sale workbook supplied; Capital Gains will be empty unless another supported transaction source is provided."))
    if not holding_paths:
        issues.append(Issue("Review","FA Completeness","No ByStatus Sellable workbook supplied. FA/AL share lots may be incomplete; the report will still be generated."))
    if not pdf_paths:
        issues.append(Issue("Review","PDF Extraction","No PDF statements supplied. PDF income extraction and statement-date balance reconciliation will be empty."))
    issues.extend([
        Issue("Review","FA Completeness","ByStatus is a point-in-time source. Historical holdings are reconstructed from acquisition lots and G&L sales, then compared with dated PDF statement balances; investigate every mismatch and any sale/transfer missing from G&L."),
        Issue("Review","Other Income / FTC","Only identifiable E*TRADE cash-flow interest/dividend/withholding rows are automated. Review other foreign income, tax-credit evidence, DTAA/Form 67 and Schedule TR manually."),
        Issue("Review","Formula Audit","Source formula-by-formula validation is not connected. The source calculation sheet is not copied; compare its formulas and results manually."),
    ])
    rates=[];sbi_rates=[];rbi_rates=[]
    if use_repo_rates:
        if rate_currency.upper()!="USD":
            issues.append(Issue("Error","INR Working",f"This calculator's source amounts are USD, but {rate_currency.upper()} feed was selected. USD/INR conversions are left blank."))
        else:
            sbi_rates,rbi_rates,rate_issues=load_repository_rates(data_root,"USD",feed_files=feed_files)
            issues.extend(rate_issues)
        if not sbi_rates and not rbi_rates:
            issues.append(Issue("Error","INR Working","Repository rate feeds did not provide any usable rates; INR outputs will remain blank."))
    elif rate_path:
        try:rates=load_rate_series(rate_path,rate_sheet,rate_date_col,rate_value_col)
        except Exception as exc:issues.append(Issue("Error","INR Working",f"Cannot read selected rate workbook: {exc}",str(rate_path)))
        if not rates:issues.append(Issue("Error","INR Working","No valid date/rate rows were found; INR outputs will remain blank."))
    else:
        issues.append(Issue("Review","INR Working","No rate workbook or repository feed selected; INR outputs will remain blank."))
    pdf_rows,pdf_issues,pdf_positions,pdf_cash_events=pdf_extract(pdf_paths,symbols); issues.extend(pdf_issues)
    # Deduplicate identical activity rows if statements overlap, retaining a source reference.
    unique_cash={}
    for event in pdf_cash_events:
        key=(event["date"],event["kind"],event["symbol"],event["description"],round(event["amount"],2))
        if key in unique_cash:
            issues.append(Issue("Review","Duplicate PDF Activity",f"Duplicate activity row {event['kind']} {event['date']} {event['amount']:.2f} was ignored; compare sources.",event["source"]))
        else:unique_cash[key]=event
    pdf_cash_events=list(unique_cash.values())
    if pdf_paths and not pdf_positions:
        issues.append(Issue("Review","PDF / Holding Reconciliation","No dated stock position totals were parsed from the selected PDFs. Confirm statement layout/OCR and reconcile the holdings manually."))
    for sym in symbols:
        for required_date,label in ((cy_end,"Schedule FA calendar-year end"),(fy_end,"assets/liabilities FY-end")):
            if not any(x["symbol"]==sym and x["date"]==required_date for x in pdf_positions):
                issues.append(Issue("Review","PDF Coverage",f"No parsed {sym} PDF position balance exactly on {required_date} ({label}); obtain the dated statement or document a manual reconciliation."))
    price_data={}; price_sheets={}
    market_source=market_path or market_blob
    market_source_label=(str(market_path) if market_path else
                         f"{FEED_REPOSITORY} @ {FEED_BRANCH} | data/stock-history/US_Stock_History.xlsx" if market_blob else "")
    if market_source is not None and symbols:
        try:
            source_wb=_open_workbook_source(market_source)
            available_sheets=source_wb.sheetnames;source_wb.close()
            for sym in symbols:
                market_sheets.setdefault(sym,next((name for name in available_sheets if name.upper()==sym),""))
        except Exception as exc:
            issues.append(Issue("Error","Market Data",f"Could not read stock-history workbook: {exc}",market_source_label))
    for sym in symbols:
        sheet=market_sheets.get(sym,"")
        if not sheet:
            issues.append(Issue("Review","Market Data",f"No price-history worksheet is available for {sym}.",market_source_label)); continue
        if market_source is None:
            issues.append(Issue("Review","Market Data",f"No stock-history data were fetched for {sym}.",market_source_label));continue
        try:
            series,err=read_market_sheet(market_source,sheet)
            if err: issues.append(Issue("Review","Market Data",f"{sym}: {err}",f"{market_source_label} | {sheet}"))
            else:price_data[sym]=series;price_sheets[sym]=sheet
        except Exception as exc: issues.append(Issue("Error","Market Data",f"{sym}: {exc}",f"{market_source_label} | {sheet}"))

    rate_audit={};rbi_fallbacks={}
    def rate_for(d, preceding=False):
        if d is None:return None
        target=date(d.year,d.month,1)-timedelta(days=1) if preceding else d
        if use_repo_rates:
            point,feed_source=lookup_repository_rate(sbi_rates,rbi_rates,target)
            detail=f" | {point[3]}" if point is not None and len(point)>3 else ""
            source=f"{feed_source} ({rate_currency.upper()}){detail}" if feed_source else "No repository rate"
            if feed_source=="RBI reference fallback" and point is not None:rbi_fallbacks[target]=point[0]
        else:
            point=lookup_rate(rates,target)
            source=f"Custom workbook: {Path(rate_path).name} | {rate_sheet}" if rate_path else "No rate source"
        if point is None:return None
        result=(point[0],point[1],point[2],source)
        method=("SBI TT BUY; latest card on/before reference date" if source.startswith("SBI") else
                "RBI reference fallback; no SBI TT BUY rate on/before reference date" if source.startswith("RBI") else rate_rule)
        key=(d,target,result[0],result[1],source,result[2])
        rate_audit[key]=["Currency conversion lookup",d,result[0],result[1],source,result[2],method]
        return result
    def price_for(sym,d,field="close"):
        hits=[x for x in price_data.get(sym,[]) if x[0]<=d]
        return hits[-1] if hits else None

    # Build dividend and other-income rows from parsed E*TRADE cash-flow entries.
    # These values are source statement amounts; no withholding or tax rate is inferred.
    withholding_by_key={}
    withholding_events=[]
    for event in pdf_cash_events:
        if event["kind"]=="withholding":
            key=(event["date"],event["symbol"])
            withholding_by_key[key]=withholding_by_key.get(key,0)+abs(event["amount"])
            withholding_events.append(event)
    dividend_events=[e for e in pdf_cash_events if e["kind"]=="dividend" and fy_start_date<=e["date"]<=fy_end]
    interest_events=[e for e in pdf_cash_events if e["kind"]=="interest" and fy_start_date<=e["date"]<=fy_end]
    dividend_rows=[]; other_income_rows=[]; matched_withholding=set()
    for event in dividend_events:
        key=(event["date"],event["symbol"]); tax_fc=withholding_by_key.get(key,0); matched_withholding.add(key)
        fx=rate_for(event["date"],True)
        if not fx:issues.append(Issue("Review","Dividend FX",f"No supplied prior-month-end INR rate for dividend dated {event['date']}.",event["source"]))
        dividend_rows.append([event["symbol"] or event["description"],event["date"],event["amount"],tax_fc,event["amount"]-tax_fc,event["currency"],fx[1] if fx else None,fx[0] if fx else None,event["amount"]*fx[1] if fx else None,(event["amount"]-tax_fc)*fx[1] if fx else None,tax_fc*fx[1] if fx else None,event["source"]])
    for event in interest_events:
        key=(event["date"],event["symbol"]); tax_fc=withholding_by_key.get(key,0); matched_withholding.add(key)
        fx=rate_for(event["date"],True)
        if not fx:issues.append(Issue("Review","Other Income FX",f"No supplied prior-month-end INR rate for interest dated {event['date']}.",event["source"]))
        other_income_rows.append(["Interest income",event["date"],event["amount"],tax_fc,event["currency"],fx[1] if fx else None,fx[0] if fx else None,event["amount"]*fx[1] if fx else None,tax_fc*fx[1] if fx else None,"Foreign interest income — review Indian tax treatment",event["source"]])
    for event in withholding_events:
        key=(event["date"],event["symbol"])
        if fy_start_date<=event["date"]<=fy_end and key not in matched_withholding:
            issues.append(Issue("Review","Unmatched Tax Withholding",f"Withholding of {abs(event['amount']):.2f} USD has no dividend/interest row with the same date and symbol; review manually.",event["source"]))
            fx=rate_for(event["date"],True)
            other_income_rows.append(["Unmatched foreign tax withheld",event["date"],0,abs(event["amount"]),event["currency"],fx[1] if fx else None,fx[0] if fx else None,0,abs(event["amount"])*fx[1] if fx else None,"Do not claim without matching income/payment evidence",event["source"]])
    if pdf_paths and fy_start_date<=fy_end and not dividend_events:
        issues.append(Issue("Review","Dividend Extraction","No dividend activity rows were parsed within the selected financial year; verify PDF coverage and statement layout."))
    if pdf_paths and fy_start_date<=fy_end and not interest_events:
        issues.append(Issue("Review","Other Income Extraction","No interest-income activity rows were parsed within the selected financial year; verify PDF coverage and other income sources."))
    for event in pdf_cash_events:
        match=re.search(r"PDF page (\d+)",event["source"])
        pdf_rows.append((event["source"].split(" | PDF page")[0],int(match.group(1)) if match else None,
                         f"PARSED CASH ACTIVITY | {event['date']} | {event['kind']} | {event['symbol']} | {event['amount']:.2f} {event['currency']} | {event['description']} | {event['source']}","Parsed from statement text — verify"))

    fa=[]; cg=[]; reconciliation=[]; transactions=[]
    for lot in lots:
        sym=lot['symbol']; acq=lot['acquired']; sold=lot['sold']; qty=lot['quantity']
        if acq<=fy_end:
            opening_qty=qty if acq<cy_start else 0
            if sold and sold<cy_start: opening_qty=0
            closing_qty=qty if acq<=cy_end and (not sold or sold>cy_end) else 0
            p=price_for(sym,cy_end) if acq<=cy_end else None
            r=rate_for(cy_end) if acq<=cy_end else None
            acquisition_price=price_for(sym,acq)
            acquisition_fx=rate_for(acq,True)
            sale_fx=rate_for(sold,True) if sold else None
            sale_amount_inr=(lot['proceeds_usd']*sale_fx[1] if sold and sold<=cy_end and lot['proceeds_usd'] is not None and sale_fx else (0 if not sold or sold>cy_end else None))
            if not acquisition_price:
                issues.append(Issue("Review","FA Valuation",f"No acquisition-date/previous market price available for {sym} on {acq}.",price_sheets.get(sym,"")))
            if not acquisition_fx:
                issues.append(Issue("Review","INR Working",f"No preceding-month-end INR rate for {sym} acquisition on {acq}."))
            if sold and sold<=cy_end and not sale_fx:
                issues.append(Issue("Review","INR Working",f"No preceding-month-end INR rate for {sym} sale on {sold}."))
            if closing_qty:
                if not p: issues.append(Issue("Review","FA Valuation",f"No closing/previous price available for {sym} on {cy_end}.",price_sheets.get(sym,"")))
                if not r: issues.append(Issue("Review","FA Valuation",f"No INR rate available on/before {cy_end}."))
            fa.append({"symbol":sym,"acquired":acq,"opening_qty":opening_qty,"quantity":qty,"sold":sold,"sold_qty":qty if sold else 0,
                       "closing_qty":closing_qty,"market_price":p[1] if p else None,"market_date":p[0] if p else None,
                       "rate":r[1] if r else None,"rate_date":r[0] if r else None,
                       "closing_inr":closing_qty*p[1]*r[1] if closing_qty and p and r else (0 if closing_qty==0 else None),
                       "acquisition_price":acquisition_price[1] if acquisition_price else None,
                       "acquisition_price_date":acquisition_price[0] if acquisition_price else None,
                       "acquisition_fx":acquisition_fx[1] if acquisition_fx else None,
                       "acquisition_fx_date":acquisition_fx[0] if acquisition_fx else None,
                       "acquisition_cost_usd":qty*acquisition_price[1] if acquisition_price else None,
                       "acquisition_cost_inr":qty*acquisition_price[1]*acquisition_fx[1] if acquisition_price and acquisition_fx else None,
                       "sale_fx":sale_fx[1] if sale_fx else None,"sale_fx_date":sale_fx[0] if sale_fx else None,
                       "sale_proceeds_usd":lot['proceeds_usd'],"sale_amount_inr":sale_amount_inr,
                       "sale_shares":qty if sold and sold<=cy_end else 0,
                       "cost_usd":lot['basis_usd'],"source":lot['source']})
        if sold and fy_start_date<=sold<=fy_end:
            buy_rate=rate_for(acq,True); sell_rate=rate_for(sold,True)
            proceeds=lot['proceeds_usd']
            buy_inr=lot['basis_usd']*buy_rate[1] if buy_rate else None
            sale_inr=proceeds*sell_rate[1] if proceeds is not None and sell_rate else None
            gain=sale_inr-buy_inr if sale_inr is not None and buy_inr is not None else None
            hold=(sold-acq).days
            classification="Unclassified — confirm applicable AY holding-period rules"
            cg.append({"symbol":sym,"acquired":acq,"sold":sold,"quantity":qty,"cost_usd":lot['basis_usd'],"buy_rate":buy_rate[1] if buy_rate else None,"buy_rate_date":buy_rate[0] if buy_rate else None,"cost_inr":buy_inr,"proceeds_usd":proceeds,"sale_rate":sell_rate[1] if sell_rate else None,"sale_rate_date":sell_rate[0] if sell_rate else None,"sale_inr":sale_inr,"gain":gain,"holding_days":hold,"classification":classification,"source":lot['source']})
            if not buy_rate or not sell_rate: issues.append(Issue("Review","Capital Gains",f"Missing INR rate for {sym} acquisition or sale; no INR gain calculated.",lot['source']))
        transactions.append([sym,lot['plan'],acq,qty,lot['basis_usd'],sold,lot['proceeds_usd'],lot['source']])

    # User's high-value definition is closing-price based (not intraday High):
    # find the highest daily Close/Last while each lot existed in the calendar year.
    for item in fa:
        sym=item['symbol']; start=max(cy_start,item['acquired']); end=min(cy_end,item['sold'] or cy_end)
        candidates=[x for x in price_data.get(sym,[]) if start<=x[0]<=end]
        if candidates:
            peak=max(candidates,key=lambda x:x[1]); pr=rate_for(peak[0],preceding=True)
            item.update(peak_price=peak[1],peak_date=peak[0],peak_rate=pr[1] if pr else None,
                        peak_rate_date=pr[0] if pr else None,
                        peak_inr=item['quantity']*peak[1]*pr[1] if pr else None)
        # Reconciliation against imported source calculations: USD cost/proceeds are source data,
        # but no source worksheet calculation values are copied into generated schedules.
        reconciliation.append([sym,item['acquired'],item['source'],"FA closing value",None,item['closing_inr'],None,"Independent close × shares × supplied INR rate"])

    # PDF holdings are statement-date control totals. The acquisition lots are reconstructed
    # from ByStatus and later G&L sales, then cross-checked against these dated position totals.
    for position in pdf_positions:
        dt=position["date"]; sym=position["symbol"]
        reconstructed=sum(x["quantity"] for x in lots if x["symbol"]==sym and x["acquired"]<=dt and (not x["sold"] or x["sold"]>dt))
        diff=round(reconstructed-position["shares"],6)
        reconciliation.append([sym,dt,position["source"],"PDF statement shares",position["shares"],reconstructed,diff,"Reconstructed lot balance: ByStatus candidate lots + G&L sale dates"])
        if abs(diff)>0.001:
            issues.append(Issue("Review","PDF / Holding Reconciliation",f"{sym} share mismatch at {dt}: reconstructed {reconstructed:g}, PDF statement {position['shares']:g}, difference {diff:g}.",position["source"]))
    for target,used_date in sorted(rbi_fallbacks.items()):
        issues.append(Issue("Review","RBI Rate Fallback",f"No SBI TT BUY rate was available on/before {target}; RBI reference rate dated {used_date} was used as a clearly marked fallback. RBI reference is not the SBI TT tax rate; review/replace before filing."))

    wb=Workbook(); wb.remove(wb.active)
    navy="17365D"; blue="D9EAF7"; green="E2F0D9"; red="FCE4D6"; white="FFFFFF"
    def add_sheet(name,title,headers,records,subtitle=None,table=True):
        ws=wb.create_sheet(name); ws.sheet_view.showGridLines=False
        ws.append([title]); ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=max(1,len(headers)))
        ws["A1"].font=Font(name="Aptos Display",size=16,bold=True,color=white);ws["A1"].fill=PatternFill("solid",fgColor=navy);ws["A1"].alignment=Alignment(vertical="center")
        ws.row_dimensions[1].height=30
        if subtitle:
            ws.append([subtitle]);ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=max(1,len(headers)));ws["A2"].font=Font(italic=True,color="666666",size=10)
        headerrow=3 if subtitle else 2
        ws.append(headers)
        for c in ws[headerrow]: c.font=Font(bold=True,color=white);c.fill=PatternFill("solid",fgColor="4472C4");c.alignment=Alignment(wrap_text=True,vertical="center")
        for record in records: ws.append(list(record))
        ws.freeze_panes=f"A{headerrow+1}";ws.auto_filter.ref=f"A{headerrow}:{get_column_letter(len(headers))}{ws.max_row}"
        if table and records:
            ref=f"A{headerrow}:{get_column_letter(len(headers))}{ws.max_row}"
            t=Table(displayName="T"+re.sub('[^A-Za-z0-9]','',name)[:20],ref=ref);t.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True,showColumnStripes=False);ws.add_table(t)
        for col in range(1,len(headers)+1):
            vals=[str(ws.cell(r,col).value or "") for r in range(headerrow, min(ws.max_row,headerrow+100)+1)]
            ws.column_dimensions[get_column_letter(col)].width=min(42,max(12,max((len(v) for v in vals),default=10)+2))
        for row in ws.iter_rows(min_row=headerrow+1):
            for c in row:
                if isinstance(c.value,(float,int)):c.number_format='#,##0.00;[Red](#,##0.00);-'
        return ws
    add_sheet("Dashboard","FOREIGN ASSETS & INCOME TAX WORKING",["Period / Metric","Value","Basis / Status"],[
        ["Financial year",f"FY {fy_start}-{str(fy_start+1)[-2:]}","User-selected; editable next run"],
        ["Assessment year",f"AY {fy_start+1}-{str(fy_start+2)[-2:]}","FY immediately followed by AY; confirm against applicable notified forms"],
        ["Capital gains / income period",f"{fy_start_date} to {fy_end}","Financial year"],
        ["Schedule FA reporting period",f"{cy_start} to {cy_end}","Calendar year associated with FY start year"],
        ["Assets & liabilities date",str(fy_end),"FY-end date requested"],
        ["Imported G&L sale lots",len(sale_lots),"From selected G&L Expanded workbook(s)"],
        ["Imported ByStatus candidate open lots",len(open_lots),"Reconstructed by acquisition date and checked against dated PDF balances"],
        ["Parsed dated PDF share balances",len(pdf_positions),"Compared with reconstructed holdings in Reconciliation"],
        ["Dividend activity rows in FY",len(dividend_rows),"Extracted from selected PDF cash-flow statements"],
        ["Other-income activity rows in FY",len(interest_events),"Interest-income rows extracted from PDF cash flow"],
        ["Stocks with market sheets",len(price_data),"Matched to live feed ticker worksheets or manually mapped"],
        ["Open review/error items",len(issues),"See Error Report; do not file without review"],
        ["Calculation status","DRAFT — REVIEW REQUIRED","Not legal or tax advice; classification and statutory rates require professional validation"],
    ],"Values independently calculated from selected source sheets. The source calculation tabs are not copied.",False)
    fa_headers=["Symbol","Acquisition Date","Opening Shares (1 Jan)","Acquired Shares","Share Price USD at Acquisition","Price Date Used","Acquisition FX Rate","Acquisition FX Date","Cost of Acquisition USD","Cost of Acquisition INR","Adjusted Cost Basis USD","Sale Date","Shares Sold by 31 Dec","Sale Proceeds USD","Sale FX Rate","Sale FX Date","Total Sale Amount INR","Shares Remaining after Sale","MV Rate USD at 31 Dec","Market Price Date Used","INR Rate at 31 Dec","INR Rate Date Used","Closing Value INR","Sale Date or Closing Date","Share High Value USD (Close/Last basis)","Share High Value Date (Close/Last basis)","Exchange Rate INR at High","Peak Value INR","For AL: Shares at FY-end","For AL: Cost Basis USD","For AL: Cost Basis INR at acquisition FX","Source Reference"]
    fa_rows=[]
    for x in fa:
        fy_qty=x['quantity'] if not x['sold'] or x['sold']>fy_end else 0
        sale_or_close=x['sold'] if x['sold'] and x['sold']<=cy_end else (cy_end if x['closing_qty'] else None)
        fa_rows.append([x['symbol'],x['acquired'],x['opening_qty'],x['quantity'],x['acquisition_price'],x['acquisition_price_date'],x['acquisition_fx'],x['acquisition_fx_date'],x['acquisition_cost_usd'],x['acquisition_cost_inr'],x['cost_usd'],x['sold'],x['sale_shares'],x['sale_proceeds_usd'],x['sale_fx'],x['sale_fx_date'],x['sale_amount_inr'],x['closing_qty'],x['market_price'],x['market_date'],x['rate'],x['rate_date'],x['closing_inr'],sale_or_close,x['peak_price'],x['peak_date'],x['peak_rate'],x['peak_inr'],fy_qty,x['acquisition_cost_usd'] if fy_qty else 0,x['acquisition_cost_inr'] if fy_qty else 0,x['source']])
    add_sheet("FA Valuation","SCHEDULE FA — CALENDAR YEAR HOLDINGS",fa_headers,fa_rows,f"Reporting period {cy_start} to {cy_end}; peak is the highest daily closing price while held (not intraday High). Peak-date FX uses the prior-month-end supplied rate; PDF statement share totals are cross-matched in Reconciliation.")
    add_sheet("Capital Gains","CAPITAL GAINS — INDEPENDENT INR WORKING",["Symbol","Date Acquired","Date Sold","Quantity","Cost Basis USD","Acquisition FX","FX Date","Cost INR","Proceeds USD","Sale FX","FX Date","Sale INR","Gain / (Loss) INR","Holding Days","Indicative Holding Period","Source Reference"],[[x[k] for k in ["symbol","acquired","sold","quantity","cost_usd","buy_rate","buy_rate_date","cost_inr","proceeds_usd","sale_rate","sale_rate_date","sale_inr","gain","holding_days","classification","source"]] for x in cg],f"Financial year {fy_start_date} to {fy_end}. FX follows the source workbook's preceding-month-end rule; verify it against the applicable statutory conversion rule.")
    add_sheet("Dividend","DIVIDEND INCOME",["Issuer","Payment / Activity Date","Gross Dividend FC","Foreign Tax Withheld FC","Net Dividend FC","Currency","FX Rate","FX Reference Date","Gross Dividend INR","Net Dividend INR","Tax Withheld INR","PDF Source Reference"],dividend_rows,"PDF cash-flow rows are extracted as reported; FX uses the prior-month-end rate selected from the supplied workbook. No tax rate is assumed.")
    add_sheet("Other Income","OTHER FOREIGN INCOME",["Income Type","Date","Gross FC","Foreign Tax Withheld FC","Currency","FX Rate","FX Reference Date","Gross INR","Tax INR","Classification / Review","PDF Source Reference"],other_income_rows,"Interest Income and any unmatched withholding parsed from PDF cash-flow activity; confirm completeness, source and Indian tax treatment.")
    fx_rows=list(rate_audit.values())
    if use_repo_rates:
        feed_caption=(f"Live GitHub daily-feed branch {FEED_BRANCH}; fetched in memory." if feed_files else
                      f"Local repository feed folder: {data_root}" if data_root else "Live repository feed unavailable.")
        rate_caption=f"{feed_caption} | currency USD | SBI TT BUY primary, RBI reference fallback only if no prior SBI rate exists."
    elif rate_path:rate_caption=f"Custom rate workbook: {Path(rate_path).name} | sheet {rate_sheet}"
    else:rate_caption="No exchange-rate source selected; conversions with missing rates remain blank."
    add_sheet("INR Working","INR CONVERSION AUDIT",["Purpose","Date / Value Date","Reference Date Used","USD/INR","Rate Source","Rate Sheet Row","Method"],fx_rows,f"{rate_caption} Source-workbook conversion dates follow {rate_rule}; repository feeds use the latest SBI card on/before each reference date.")
    add_sheet("Stock Transactions","CONSOLIDATED STOCK TRANSACTIONS",["Symbol","Plan","Acquisition Date","Quantity","Adjusted Cost Basis FC","Sale Date","Sale Proceeds FC","Source Reference"],transactions,"Imported from selected transaction/G&L worksheets; original rows are traceable.")
    add_sheet("PDF Extraction","PDF TEXT & CASH-FLOW EXTRACTION",["PDF File","Page","Extracted Text / Parsed Activity","Status"],pdf_rows,"Statement page text is retained. Identified cash-flow activity rows are appended and used for Dividend/Other Income; verify all parsed rows. Scanned pages need OCR/manual review.")
    add_sheet("Reconciliation","SOURCE / CALCULATION RECONCILIATION",["Symbol","Date","Source Reference","Field","Original Value","Independent Value","Difference","Calculation / Review Note"],reconciliation,"The calculation sheet is not imported as a calculation source; supply it separately for a cell-by-cell formula audit.")
    cg_total=(sum(x['gain'] for x in cg) if gl_paths and all(x['gain'] is not None for x in cg) else None)
    gross_dividend_inr=(sum(r[8] for r in dividend_rows if r[8] is not None) if pdf_paths and all(r[8] is not None for r in dividend_rows) else None)
    gross_other_income_inr=(sum(r[7] for r in other_income_rows if r[7] is not None) if pdf_paths and all(r[7] is not None for r in other_income_rows) else None)
    foreign_tax_inr=(sum(r[10] or 0 for r in dividend_rows)+sum(r[8] or 0 for r in other_income_rows) if pdf_paths and all((r[10] is not None) for r in dividend_rows) and all((r[8] is not None) for r in other_income_rows) else None)
    add_sheet("Tax Summary","TAX SUMMARY — REVIEW BEFORE FILING",["Item","Amount INR","Basis / Limitation"],[["Capital gains (computed from available in-year sales)",cg_total,"Blank if G&L is missing or any in-year sale lacks conversion rates; verify source statement completeness"],["Gross dividend income",gross_dividend_inr,"Blank if PDFs are missing or any extracted dividend lacks FX; validate statement completeness"],["Gross other income (interest)",gross_other_income_inr,"Blank if PDFs are missing or any extracted income lacks FX; tax classification requires review"],["Foreign tax withheld in source PDFs",foreign_tax_inr,"Blank if PDFs are missing or any extracted withholding lacks FX; not a computed/approved FTC claim"],["Foreign tax credit claim",None,"Form 67 / Schedule TR reconciliation not calculated without DTAA and tax-payment review"],["Tax liability",None,"Not calculated; tax rates and taxpayer facts require professional review"]],"No Indian tax rate or FTC eligibility is assumed. Confirm statutory treatment, conversion rules, Form 67 and applicable AY instructions.",False)
    add_sheet("Error Report","VALIDATION & ERROR REPORT",["Severity","Area","Issue","Source Reference"],[[x.severity,x.area,x.message,x.source] for x in issues] or [["Info","Validation","No automatic validation issues detected; human review still required.",""]],"Missing values are flagged, never replaced with invented rates or rates/tax assumptions.")
    # Helpful numeric formatting across date / rate tabs and obvious status colors.
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value,(date,datetime)):cell.number_format="dd-mmm-yyyy"
        ws.sheet_properties.pageSetUpPr.fitToPage=True
    Path(output_path).parent.mkdir(parents=True,exist_ok=True);wb.save(output_path);wb.close()
    return {"output":output_path,"lots":len(lots),"capital_gains":len(cg),"fa_rows":len(fa),"issues":len(issues)}
