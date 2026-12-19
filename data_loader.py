"""Data loader for MLPR Monthly Report (MLPR_Template_กรอกข้อมูลง่าย.xlsx / Google Sheets)."""
from __future__ import annotations

import io
import math
import re
import urllib.request
from datetime import date, datetime
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

THAI_MONTHS_FULL = [
    "", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน",
    "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม",
]
THAI_MONTHS_SHORT = [
    "", "ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.",
    "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค.",
]
CATS_11 = ["T+7", "R1", "R2", "R3", "R4", "R5", "R6", "R7", "R8", "R9", "R10"]
PERM_TEAMS = ["ทีม 1", "ทีม 2", "ทีม 3", "ทีม 4", "ทีม 5"]


def extract_sheet_id(url_or_id: str) -> str:
    m = re.search(r"/d/([a-zA-Z0-9-_]+)", url_or_id)
    return m.group(1) if m else url_or_id.strip()


def fetch_google_sheet_bytes(url_or_id: str, timeout: int = 30) -> bytes:
    """Download a Google Sheet as .xlsx bytes via its export endpoint."""
    sheet_id = extract_sheet_id(url_or_id)
    export_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx"
    req = urllib.request.Request(export_url, headers={"User-Agent": "MLPRSlideSystem/1.0"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def ym_to_thai_label(ym: str, short: bool = False) -> str:
    """Convert 'YYYY-MM' to Thai Buddhist year label."""
    try:
        y, m = int(ym[:4]), int(ym[5:7])
        be = y + 543
        if short:
            return f"{THAI_MONTHS_SHORT[m]} {str(be)[-2:]}"
        return f"{THAI_MONTHS_FULL[m]} {be}"
    except Exception:
        return ym


def _to_ym(val: Any) -> Optional[str]:
    if isinstance(val, (datetime, date)):
        return f"{val.year:04d}-{val.month:02d}"
    if isinstance(val, str):
        s = val.strip()
        m = re.match(r"^(\d{4})-(\d{1,2})", s)
        if m:
            return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}"
    return None


def _to_date(val: Any) -> Optional[date]:
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    if isinstance(val, str):
        s = val.strip()[:10]
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y"):
            try:
                return datetime.strptime(s, fmt).date()
            except ValueError:
                continue
    return None


def _num(val: Any, default: float = 0.0) -> float:
    if val is None or val == "" or isinstance(val, bool):
        return default
    if isinstance(val, str) and val.strip() in ("-", "—", ""):
        return default
    try:
        f = float(val)
        return default if math.isnan(f) or math.isinf(f) else f
    except (ValueError, TypeError):
        return default


def _end_of_month(ym: str) -> date:
    y, m = int(ym[:4]), int(ym[5:7])
    if m == 12:
        return date(y, 12, 31)
    return date(y, m + 1, 1).fromordinal(date(y, m + 1, 1).toordinal() - 1)


def _format_day_ranges(days: List[int]) -> str:
    """Format list of day numbers like [11,12,13,14,15] -> '11–15 (5 วัน)'."""
    if not days:
        return "-"
    days = sorted(set(days))
    ranges: List[str] = []
    start = prev = days[0]
    for d in days[1:]:
        if d == prev + 1:
            prev = d
        else:
            ranges.append(f"{start}" if start == prev else f"{start}–{prev}")
            start = prev = d
    ranges.append(f"{start}" if start == prev else f"{start}–{prev}")
    if len(days) == 1:
        return f"วันที่ {days[0]}"
    return f"{', '.join(ranges)} ({len(days)} วัน)"


def _parse_t7_month_sheet(ws) -> Dict[str, Dict[str, Any]]:
    """Parse horizontal 1-31 matrix tab for T+7 and R1-R10."""
    max_days = min(max(ws.max_column - 3, 28), 31)
    out: Dict[str, Dict[str, Any]] = {}

    # Row offsets verified against MLPR_Template_กรอกข้อมูลง่าย.xlsx:
    # Section 1 (ยอดผิดไม่อนุโลม): rows 7..17
    # Section 2 (ยอดผิดอนุโลมต่อวัน): rows 23..33
    # Section 3 (ยอดตรวจสอบ QC): rows 39..49
    for idx, cat in enumerate(CATS_11):
        r_err = 7 + idx
        r_allow = 23 + idx
        r_qc = 39 + idx
        daily = []
        tot_err = tot_allow = tot_qc = 0.0
        for d in range(1, max_days + 1):
            col = 3 + d
            err = _num(ws.cell(r_err, col).value)
            allow = _num(ws.cell(r_allow, col).value)
            qc = _num(ws.cell(r_qc, col).value)
            tot_err += err
            tot_allow += allow
            tot_qc += qc
            acc = 100.0 if qc == 0 else (max(0.0, qc - err - allow) / qc) * 100.0
            daily.append({"day": d, "err": err, "allow": allow, "qc": qc, "acc": acc})

        overall_acc = 100.0 if tot_qc == 0 else (max(0.0, tot_qc - tot_err - tot_allow) / tot_qc) * 100.0
        valid_days = [x for x in daily if x["qc"] > 0]
        if valid_days:
            min_val = min(x["acc"] for x in valid_days)
            max_val = max(x["acc"] for x in valid_days)
            min_days = [x["day"] for x in valid_days if abs(x["acc"] - min_val) < 1e-6]
            max_days_list = [x["day"] for x in valid_days if abs(x["acc"] - max_val) < 1e-6]
        else:
            min_val = max_val = 100.0
            min_days = max_days_list = []

        out[cat] = {
            "cat": cat,
            "qc": tot_qc,
            "correct": max(0.0, tot_qc - tot_err - tot_allow),
            "correct_net": max(0.0, tot_qc - tot_err),
            "err": tot_err,
            "allow": tot_allow,
            "tot_err_allow": tot_err + tot_allow,
            "acc": overall_acc,
            "min_acc": min_val,
            "min_days_label": _format_day_ranges(min_days),
            "max_acc": max_val,
            "max_days_label": _format_day_ranges(max_days_list),
            "days_in_month": max_days,
            "daily": daily,
        }
    return out


def _get_status_as_of(history: List[Dict[str, Any]], nick: str, target_date: date) -> str:
    """Resolve employee's team/status as of target_date from 1B_ประวัติการย้ายทีม."""
    matches = [
        h for h in history
        if h["nick"] == nick and h["effective_date"] is not None and h["effective_date"] <= target_date
    ]
    if not matches:
        return ""
    matches.sort(key=lambda h: (h["effective_date"], h["row_idx"]))
    return matches[-1]["team"]


def load_mlpr_workbook(xlsx_bytes: bytes) -> Dict[str, Any]:
    """Load and structure all sheets from MLPR_Template_กรอกข้อมูลง่าย.xlsx."""
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    sheet_names = wb.sheetnames

    # 1. Master lists (1_ตั้งค่ารายชื่อ)
    t7r_desc: Dict[str, str] = {}
    name_by_nick: Dict[str, str] = {}
    nick_by_name: Dict[str, str] = {}
    if "1_ตั้งค่ารายชื่อ" in sheet_names:
        ws1 = wb["1_ตั้งค่ารายชื่อ"]
        for r in range(5, 60):
            nick = ws1.cell(r, 1).value
            fname = ws1.cell(r, 4).value
            if nick and fname:
                name_by_nick[str(nick).strip()] = str(fname).strip()
                nick_by_name[str(fname).strip()] = str(nick).strip()
            cat = ws1.cell(r, 7).value
            desc = ws1.cell(r, 8).value
            if cat:
                t7r_desc[str(cat).strip()] = str(desc).strip() if desc else ""
            qname = ws1.cell(r, 11).value
            qnick = ws1.cell(r, 12).value
            if qname and qnick:
                name_by_nick.setdefault(str(qnick).strip(), str(qname).strip())
                nick_by_name.setdefault(str(qname).strip(), str(qnick).strip())

    # 2. Team transfer history (1B_ประวัติการย้ายทีม)
    history: List[Dict[str, Any]] = []
    if "1B_ประวัติการย้ายทีม" in sheet_names:
        ws1b = wb["1B_ประวัติการย้ายทีม"]
        for r in range(5, ws1b.max_row + 1):
            nick = ws1b.cell(r, 3).value
            if not nick or str(nick).strip() == "":
                continue
            history.append({
                "row_idx": r,
                "assignment_id": str(ws1b.cell(r, 1).value or "").strip(),
                "effective_date": _to_date(ws1b.cell(r, 2).value),
                "nick": str(nick).strip(),
                "emp_id": str(ws1b.cell(r, 4).value or "").strip(),
                "full_name": str(ws1b.cell(r, 5).value or "").strip(),
                "team": str(ws1b.cell(r, 6).value or "").strip(),
                "note": str(ws1b.cell(r, 7).value or "").strip(),
            })

    # 3. Monthly T+7 / R1-R10 tabs matching YYYY-MM (skip T7_ต้นแบบ!)
    t7_by_month: Dict[str, Dict[str, Dict[str, Any]]] = {}
    for sn in sheet_names:
        if re.match(r"^\d{4}-\d{2}$", sn.strip()):
            t7_by_month[sn.strip()] = _parse_t7_month_sheet(wb[sn])

    # 4. Permanent staff monthly metrics (3_กรอก_พนักงานทีมหลัก)
    perm_by_month: Dict[str, List[Dict[str, Any]]] = {}
    if "3_กรอก_พนักงานทีมหลัก" in sheet_names:
        ws3 = wb["3_กรอก_พนักงานทีมหลัก"]
        for r in range(5, ws3.max_row + 1):
            ym = _to_ym(ws3.cell(r, 1).value)
            nick = ws3.cell(r, 2).value
            if not ym or not nick or str(nick).strip() == "":
                continue
            nick_s = str(nick).strip()
            eom = _end_of_month(ym)
            team = str(ws3.cell(r, 3).value or "").strip() or _get_status_as_of(history, nick_s, eom)
            fname = str(ws3.cell(r, 5).value or "").strip() or name_by_nick.get(nick_s, nick_s)
            mlpr = _num(ws3.cell(r, 6).value)
            mnpr = _num(ws3.cell(r, 7).value)
            rcf = _num(ws3.cell(r, 8).value)
            log_v = _num(ws3.cell(r, 9).value)
            txn = _num(ws3.cell(r, 10).value)
            cctv = _num(ws3.cell(r, 11).value)
            temp_q = _num(ws3.cell(r, 12).value)
            royal = _num(ws3.cell(r, 13).value)
            qc_err = _num(ws3.cell(r, 14).value)
            qc_allow = _num(ws3.cell(r, 15).value)
            total = mlpr + mnpr + rcf + log_v + txn + cctv + temp_q + royal
            work_days = _num(ws3.cell(r, 17).value)
            prod_day = total / work_days if work_days > 0 else 0.0
            perm_by_month.setdefault(ym, []).append({
                "ym": ym,
                "nick": nick_s,
                "full_name": fname,
                "team": team,
                "assignment_id": str(ws3.cell(r, 4).value or "").strip(),
                "mlpr": mlpr,
                "mnpr": mnpr,
                "reconfirm": rcf,
                "log": log_v,
                "txn_manual": txn,
                "cctv": cctv,
                "temp_ask": temp_q,
                "royal": royal,
                "other": log_v + txn + cctv + temp_q + royal,
                "qc_err": qc_err,
                "qc_allow": qc_allow,
                "total": total,
                "work_days": work_days,
                "prod_day": prod_day,
            })

    # 5. Temp staff monthly metrics (4_กรอก_พนักงาน_Temp)
    temp_by_month: Dict[str, List[Dict[str, Any]]] = {}
    if "4_กรอก_พนักงาน_Temp" in sheet_names:
        ws4 = wb["4_กรอก_พนักงาน_Temp"]
        for r in range(5, ws4.max_row + 1):
            ym = _to_ym(ws4.cell(r, 1).value)
            fname = ws4.cell(r, 2).value
            if not ym or not fname or str(fname).strip() == "":
                continue
            work_days = _num(ws4.cell(r, 5).value)
            total_app = _num(ws4.cell(r, 6).value)
            qc_err = _num(ws4.cell(r, 8).value)
            app_day = total_app / work_days if work_days > 0 else 0.0
            temp_by_month.setdefault(ym, []).append({
                "ym": ym,
                "full_name": str(fname).strip(),
                "nick": str(ws4.cell(r, 3).value or "").strip(),
                "user_code": str(ws4.cell(r, 4).value or "").strip(),
                "work_days": work_days,
                "total_approve": total_app,
                "approve_per_day": app_day,
                "qc_err": qc_err,
            })

    # 6. QC Team monthly metrics (5_กรอก_ทีม_QC)
    qc_by_month: Dict[str, List[Dict[str, Any]]] = {}
    if "5_กรอก_ทีม_QC" in sheet_names:
        ws5 = wb["5_กรอก_ทีม_QC"]
        for r in range(5, ws5.max_row + 1):
            ym = _to_ym(ws5.cell(r, 1).value)
            fname = ws5.cell(r, 2).value
            if not ym or not fname or str(fname).strip() == "":
                continue
            fname_s = str(fname).strip()
            nick_s = str(ws5.cell(r, 3).value or "").strip() or nick_by_name.get(fname_s, fname_s)
            eom = _end_of_month(ym)
            status = str(ws5.cell(r, 4).value or "").strip() or _get_status_as_of(history, nick_s, eom)
            t7_val = _num(ws5.cell(r, 5).value)
            r_val = _num(ws5.cell(r, 6).value)
            tot_val = t7_val + r_val
            found_err = _num(ws5.cell(r, 8).value)
            work_days = _num(ws5.cell(r, 9).value)
            prod_day = tot_val / work_days if work_days > 0 else 0.0
            qc_by_month.setdefault(ym, []).append({
                "ym": ym,
                "full_name": fname_s,
                "nick": nick_s,
                "status": status,
                "t7": t7_val,
                "r1_r10": r_val,
                "total": tot_val,
                "found_err": found_err,
                "work_days": work_days,
                "prod_day": prod_day,
            })

    # 7. QC Cost / Value Trend (6_กรอก_ค่าใช้จ่าย_QC)
    cost_rows: List[Dict[str, Any]] = []
    if "6_กรอก_ค่าใช้จ่าย_QC" in sheet_names:
        ws6 = wb["6_กรอก_ค่าใช้จ่าย_QC"]
        for r in range(5, ws6.max_row + 1):
            label = ws6.cell(r, 1).value
            if not label or str(label).strip() == "":
                continue
            cost_rows.append({
                "label": str(label).strip(),
                "t7": _num(ws6.cell(r, 2).value),
                "r1_r7": _num(ws6.cell(r, 3).value),
                "sla": _num(ws6.cell(r, 4).value),
                "cum_t7": _num(ws6.cell(r, 5).value),
                "cum_r1_r7": _num(ws6.cell(r, 6).value),
                "cum_sla": _num(ws6.cell(r, 7).value),
            })

    all_months = sorted(
        set(t7_by_month.keys())
        | set(perm_by_month.keys())
        | set(temp_by_month.keys())
        | set(qc_by_month.keys())
    )

    return {
        "months": all_months,
        "t7r_desc": t7r_desc,
        "history": history,
        "t7_by_month": t7_by_month,
        "perm_by_month": perm_by_month,
        "temp_by_month": temp_by_month,
        "qc_by_month": qc_by_month,
        "cost_rows": cost_rows,
        "sheet_names": sheet_names,
    }
