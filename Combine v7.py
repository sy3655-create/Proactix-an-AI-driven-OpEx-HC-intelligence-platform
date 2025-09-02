
# -*- coding: utf-8 -*-

# pip install reportlab
import os, re, sys, html, shutil, tempfile, traceback
from datetime import datetime, timedelta, date
from typing import Optional, Dict, Tuple, List

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pandas as pd
import numpy as np

from openpyxl import load_workbook, Workbook
from openpyxl.utils.dataframe import dataframe_to_rows

from email.message import EmailMessage

from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.utils.cell import column_index_from_string  # for HC_Extract value reading

import subprocess
import time
from pathlib import Path
from calendar import monthrange  # for HC_Extract date handling

# ========= GLOBAL CONFIG & PLACEHOLDERS (LEAVE THESE STRINGS AS-IS; EDIT VALUES OFFLINE) =========
# ======================= 配置（请按需修改） =======================
# RuleC:
# Layer 1 team_updated = IF(Country==input1, IF(Middle==input2, input3, Middle), input4)
RULE_C_INPUT1_COUNTRY = "CHN"
RULE_C_INPUT2_L1MIDDLE = "NSR"
RULE_C_INPUT3_THEN = "NSR_Non Haul"
RULE_C_INPUT4_ELSE = "RoA"


def get_rule_inputs() -> Dict[str, str]:
    return {
        "input1": RULE_C_INPUT1_COUNTRY,
        "input2": RULE_C_INPUT2_L1MIDDLE,
        "input3": RULE_C_INPUT3_THEN,
        "input4": RULE_C_INPUT4_ELSE,
    }
# BIS 工作表名（如不同请改）
BIS_SHEET_NAME = "sheet1"

# 文件名前缀（按你现有命名）
PAT_ROSTER_ASIA = "Roster raw data_Asia_"   # e.g. Roster raw data_Asia_0825.csv
PAT_BIS         = "Asia_GS_BIS_Report_"     # e.g. Asia_GS_BIS_Report_0825.xlsx

# Weekly HC 读取目标 sheet
WEEKLY_HC_SHEET = "Asia raw data"

# —— BIS 读取早停参数 ——（避免扫到 1048576 行）
BIS_EMPTY_BREAK_AFTER = 800     # 连续 800 行登录列为空则提前停止
BIS_HARD_ROW_CAP      = 250000  # 最多读取 25 万行

# —— 邮件配置 —— #
EMAIL_SUBJECT = "New employee team confirmation"   # 邮件标题（每个 team 一封）
OUTLOOK_DRAFT_SUBFOLDER = "iceMachineEmails"       # 草稿子文件夹（与 VBA 一致）

# team → 负责人（一个 team 可多位负责人；一个负责人可管多个 team）
# 每个负责人：{"name": "...", "email": "..."}
TEAM_OWNERS: Dict[str, List[Dict[str, str]]] = {
    "Paid Service Central": [
        {"name": "Connie Ding", "email": "conniedj@amazon.com"}
    ],
    "NSR": [
        {"name": "Carly", "email": "xiwn@amazon.com"},
        {"name": "Sisi", "email": "matianxi@amazon.com"}
    ],
    "AGS Central Operations": [
        {"name": "Carly", "email": "xiwn@amazon.com"},
        {"name": "Sisi", "email": "matianxi@amazon.com"}
    ],
    "Amazon Business": [
        {"name": "Carly", "email": "xiwn@amazon.com"},
        {"name": "Sisi", "email": "matianxi@amazon.com"}
    ],
    "Emerging & IN Mgt.": [
        {"name": "Denise", "email": "tunchun@amazon.com"},
        {"name": "Yanzhou", "email": "yanzhoud@amazon.com"}
    ],
    "ESM": [
        {"name": "Taylor", "email": "shunhaoy@amazon.com"}
    ],
    "ACE": [
        {"name": "Emma", "email": "lwenjun@amazon.com"}
    ],
    "Mkt and Mass Mgt.": [
        {"name": "Cathy", "email": "baocath@amazon.com"}
    ],
    "Management & Admin": [
        {"name": "Daisy Li", "email": "daisyli@amazon.com"}
    ],
    "PMO": [
        {"name": "Sijie Yu", "email": "sijieyu@amazon.com"}
    ]
}


# 若 team 未配置负责人，是否使用兜底收件人（None 则不设 To）
FALLBACK_OWNER_EMAILS: Optional[List[str]] = None
FALLBACK_OWNER_NAMES:  Optional[List[str]]  = None

# ---- Status grouping config ----
STATUS_MATCH_MODE = "exact"
STATUS_HEADER_OVERRIDE = ""
STATUS_ALIASES: Dict[str, str] = {}

BIS_STATUSES = [
    "Employee - unassigned",
    "Position - filled with employee",
    "Restricted-use position - filled with employee",
]
PENDING_STATUSES = [
    "Position - open with offer",
    "Pending start - unassigned",
    "Position - filled with pending start",
]
REQS_STATUSES = [
    "Open req - unassigned",
    "Position - open with req",
]

# ---- Desired date header override ----
DESIRED_DATE_HEADER_OVERRIDE = "Desired Start Date"


APP_TITLE = "Weekly HC Helper (Step1 + Step2 Combined)"

DATA_CANON_NAME = "weekly HC data_raw.xlsx"

# ---------------------- 日期 & 文件定位 ----------------------
def _this_monday(today: Optional[datetime] = None) -> datetime:
    today = today or datetime.now()
    return today - timedelta(days=today.weekday())

def  _iso_week(d: datetime) -> int:
    return d.isocalendar().week

def _fmt_mmdd(d: datetime) -> str:
    return d.strftime("%m%d")

def mmdd_prev_week(mmdd: str) -> str:
    try:
        m = int(mmdd[:2]); d = int(mmdd[2:])
        y = datetime.now().year
        base = datetime(y, m, d)
    except Exception:
        base = _this_monday()
    return base - timedelta(days=7)
    # 返回 datetime（内部只用上一周的 MMDD 时可 fmt_mmdd(mmdd_prev_week(...)))

def _human_mmdd(d: datetime) -> str:
    return d.strftime("%m/%d")

def find_file_by_pattern(folder: str, prefix: str, mmdd: str, exts=(".xlsx", ".xls", ".csv")) -> Optional[str]:
    if not folder or not os.path.isdir(folder):
        return None
    mmdd = (mmdd or "").lower()
    for name in sorted(os.listdir(folder)):
        low = name.lower()
        if not any(low.endswith(e) for e in [x.lower() for x in exts]):
            continue
        if low.startswith(prefix.lower()) and f"_{mmdd}" in low:
            return os.path.join(folder, name)
    return None

def ensure_sheet(wb: Workbook, sheet_name: str) -> Worksheet:
    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        ws.delete_rows(1, ws.max_row)
        return ws
    return wb.create_sheet(title=sheet_name)

def write_dataframe(ws: Worksheet, df: pd.DataFrame) -> None:
    cols = list(df.columns)
    for c_idx, col in enumerate(cols, start=1):
        ws.cell(row=1, column=c_idx, value=col)
    if not df.empty:
        for r_idx, (_, row) in enumerate(df.iterrows(), start=2):
            for c_idx, col in enumerate(cols, start=1):
                val = row.get(col)
                try:
                    if pd.isna(val):
                        val = None
                except Exception:
                    pass
                ws.cell(row=r_idx, column=c_idx, value=val)

def header_map(ws: Worksheet) -> Dict[str, int]:
    m: Dict[str, int] = {}
    if ws.max_row < 1:
        return m
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=c).value
        if isinstance(v, str) and v.strip():
            m[v.strip().lower()] = c
    return m

def col_letter_from_index(idx: int) -> str:
    from openpyxl.utils import get_column_letter
    return get_column_letter(idx)

def open_in_excel(path: str):
    try:
        if os.name == "nt":
            os.startfile(path)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception as e:
        print(f"[WARN] Auto-open Excel failed: {e}")
        
# ---------------------- 列探测 & 规范化 ----------------------
def detect_login_col(columns: List[str]) -> Optional[str]:
    candidates = [
        "Employee Login", "Employee login", "Employee_Login",
        "EmployeeLogin", "Login", "EmployeeID", "Employee Id", "Employee_ID"
    ]
    for c in candidates:
        if c in columns:
            return c
    lower_map = {c.lower(): c for c in columns}
    for c in candidates:
        if c.lower() in lower_map:
            return lower_map[c.lower()]
    return columns[0] if len(columns) else None

def detect_updated_col(columns: List[str]) -> Optional[str]:
    norm = {c: "".join(ch.lower() for ch in c if ch.isalnum()) for c in columns}
    targets = ["layer1teamupdated", "layer1teamupdate", "layer1updated", "layer1team_updated", "layer1_team_updated"]
    for col, key in norm.items():
        if key in targets:
            return col
    for c in columns:
        if c.strip().lower() == "layer 1 team_updated":
            return c
    return None

def detect_first_match(columns: List[str], variants: List[str]) -> Optional[str]:
    norm_cols = {c: "".join(ch.lower() for ch in c if ch.isalnum()) for c in columns}
    norm_vars = ["".join(ch.lower() for ch in v if ch.isalnum()) for v in variants]
    for c, nc in norm_cols.items():
        if nc in norm_vars:
            return c
    for v in variants:
        if v in columns:
            return v
    return None

def build_updated_by_rule(country: str, middle: str) -> str:
    c = (country or "").strip()
    m = (middle or "").strip()
    if c == RULE_C_INPUT1_COUNTRY:
        return RULE_C_INPUT3_THEN if m == RULE_C_INPUT2_L1MIDDLE else m
    return RULE_C_INPUT4_ELSE


# ---------------------- 读取 BIS：仅登录列 + AA（第27列） ----------------------
_BIS_CACHE: Dict[Tuple[str, float], Dict[str, str]] = {}

def read_bis_middle_map(bis_path: str, sheet_name: str = BIS_SHEET_NAME) -> Dict[str, str]:
    key = (os.path.abspath(bis_path), os.path.getmtime(bis_path))
    if key in _BIS_CACHE:
        return _BIS_CACHE[key]

    wb = load_workbook(bis_path, read_only=True, data_only=True)
    if sheet_name not in wb.sheetnames:
        wb.close()
        return {}
    ws = wb[sheet_name]

    header_cells = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
    headers = [h if h is not None else "" for h in header_cells]
    if len(headers) < 27:
        wb.close()
        return {}

    login_header = detect_login_col(headers) or headers[0]
    try:
        login_idx = headers.index(login_header) + 1
    except ValueError:
        login_idx = 1
    aa_idx = 27

    mapping: Dict[str, str] = {}
    empty_streak = 0
    rows_read = 0

    for row in ws.iter_rows(min_row=2, values_only=True):
        rows_read += 1
        if rows_read > BIS_HARD_ROW_CAP:
            break

        login_val = row[login_idx - 1] if len(row) >= login_idx else None
        aa_val    = row[aa_idx - 1]    if len(row) >= aa_idx    else None

        if login_val is None or str(login_val).strip() == "":
            empty_streak += 1
            if empty_streak >= BIS_EMPTY_BREAK_AFTER:
                break
            continue

        empty_streak = 0
        login_s = str(login_val).strip()
        mapping[login_s] = "" if aa_val is None else str(aa_val).strip()

    wb.close()
    _BIS_CACHE[key] = mapping
    return mapping


# ---------------------- Weekly HC（上周）：读两列 ----------------------
def read_weekly_hc_prev(path: str, sheet_name: str = WEEKLY_HC_SHEET) -> pd.DataFrame:
    head = pd.read_excel(path, sheet_name=sheet_name, nrows=0, engine="openpyxl")
    cols = list(head.columns)
    if not cols:
        raise ValueError(f"No header found in '{sheet_name}'.")

    login_col = detect_login_col(cols)
    updated_col = detect_updated_col(cols) or "Layer 1 team_updated"
    use = [c for c in [login_col, updated_col] if c in cols]
    if len(use) < 2:
        raise ValueError(f"Cannot find both 'Employee Login' and 'Layer 1 team_updated' in sheet '{sheet_name}'.")

    df = pd.read_excel(path, sheet_name=sheet_name, dtype=str, usecols=use, engine="openpyxl")
    df.rename(columns={login_col: "Employee Login", updated_col: "Layer 1 team_updated_prev"}, inplace=True)
    df["Employee Login"] = df["Employee Login"].astype(str).str.strip()
    df["Layer 1 team_updated_prev"] = df["Layer 1 team_updated_prev"].fillna("").astype(str).str.strip()
    return df


# ---------------------- 读 roster（本周）：拿展示列 ----------------------
WANTED_ROSTER_COLS = {
    "name": ["Name", "Employee Name", "Employee_Name", "Employee Full Name"],
    "emp_id": ["Employee ID", "EmployeeID", "Employee_Id"],
    "login": ["Employee Login", "Employee login", "Employee_Login", "EmployeeLogin", "Login", "EmployeeID"],
    "techflag": ["Tech/Non-Tech", "Tech - Non-Tech", "Tech Non-Tech", "TechNonTech", "Tech_NonTech"],
    "sup_name": ["Supervisor Name", "Manager Name", "Supervisor_Name"],
    "sup_alias": ["Supervisor Alias", "Manager Alias", "Supervisor_Alias", "Mgr Alias"],
    "country": ["Country"]
}

def detect_first_match(columns: List[str], variants: List[str]) -> Optional[str]:
    norm_cols = {c: "".join(ch.lower() for ch in c if ch.isalnum()) for c in columns}
    norm_vars = ["".join(ch.lower() for ch in v if ch.isalnum()) for v in variants]
    for c, nc in norm_cols.items():
        if nc in norm_vars:
            return c
    for v in variants:
        if v in columns:
            return v
    return None

def _read_csv_with_selected(path: str) -> pd.DataFrame:
    head = pd.read_csv(path, nrows=0)
    cols = list(head.columns)

    def pick(key: str) -> Optional[str]:
        return detect_first_match(cols, WANTED_ROSTER_COLS[key])

    col_name = pick("name")
    col_empid = pick("emp_id")
    col_login = pick("login") or cols[0]
    col_tech  = pick("techflag")
    col_supn  = pick("sup_name")
    col_supa  = pick("sup_alias")
    col_ctry  = pick("country")

    picks = [c for c in [col_name, col_empid, col_login, col_tech, col_supn, col_supa, col_ctry] if c is not None]

    try:
        df = pd.read_csv(path, dtype=str, engine="pyarrow", usecols=picks if picks else None)
    except Exception:
        try:
            df = pd.read_csv(path, dtype=str, encoding="utf-8-sig", usecols=picks if picks else None)
        except Exception:
            df = pd.read_csv(path, dtype=str, encoding="utf-8", usecols=picks if picks else None)

    # 归一列名
    rename_map = {}
    if col_name: rename_map[col_name] = "Name"
    if col_empid: rename_map[col_empid] = "Employee ID"
    rename_map[col_login] = "Employee Login"
    if col_tech:  rename_map[col_tech]  = "Tech/Non-Tech"
    if col_supn:  rename_map[col_supn]  = "Supervisor Name"
    if col_supa:  rename_map[col_supa]  = "Supervisor Alias"
    if col_ctry:  rename_map[col_ctry]  = "Country"

    df.rename(columns=rename_map, inplace=True)
    for c in ["Name", "Employee ID", "Employee Login", "Tech/Non-Tech", "Supervisor Name", "Supervisor Alias", "Country"]:
        if c not in df.columns:
            df[c] = ""

    # 标准化
    df["Employee Login"] = df["Employee Login"].astype(str).str.strip()
    df["Name"] = df["Name"].astype(str).str.strip()
    df["Employee ID"] = df["Employee ID"].astype(str).str.strip()
    df["Tech/Non-Tech"] = df["Tech/Non-Tech"].astype(str).str.strip()
    df["Supervisor Name"] = df["Supervisor Name"].astype(str).str.strip()
    df["Supervisor Alias"] = df["Supervisor Alias"].astype(str).str.strip()
    df["Country"] = df["Country"].astype(str).str.strip()
    return df


# ---------------------- 用 BIS 映射并构造“本周”两列 ----------------------
def apply_bis_mapping_this_week(roster_df: pd.DataFrame, bis_map: Dict[str, str]) -> pd.DataFrame:
    out = roster_df.copy()
    key = out["Employee Login"].astype(str).str.strip()
    middle = key.map(bis_map).fillna("")
    out["Layer 1 Team_middle step"] = middle
    out["Layer 1 team_updated_TW"] = [
        build_updated_by_rule(ctry, mid) for ctry, mid in zip(out["Country"], out["Layer 1 Team_middle step"])
    ]
    return out


# ---------------------- 核心：构建“Changed vs LW Weekly HC” ----------------------
def build_changed_vs_weekly_hc(folder1: str, mmdd: str, weekly_hc_path: str) -> Tuple[pd.DataFrame, str, str, str]:
    """
    返回：
      - changes_df: 仅包含 “Changed vs LW Weekly HC” 的行（指旧值非空 & 新值非空且不同）
      - hint: 健康提示（AA 空值比例高）
      - asia_roster_path: 本周 roster 路径
      - bis_source_path: 本周 BIS/overlay 路径
    """
    asia_this = find_file_by_pattern(folder1, PAT_ROSTER_ASIA, mmdd, exts=(".csv",))
    if not asia_this:
        raise FileNotFoundError(f"Asia roster not found for {mmdd} in Folder.")

    bis_source = find_file_by_pattern(folder1, PAT_BIS, mmdd, exts=(".xlsx", ".xls"))
    if not bis_source:
        raise FileNotFoundError(f"BIS overlay/BIS not found for {mmdd} in Folder.")

    roster_df = _read_csv_with_selected(asia_this)
    bis_map = read_bis_middle_map(bis_source, BIS_SHEET_NAME)
    this_en = apply_bis_mapping_this_week(roster_df, bis_map)

    prev_df = read_weekly_hc_prev(weekly_hc_path, WEEKLY_HC_SHEET)

    merged = this_en.merge(prev_df, on="Employee Login", how="left")

    this_upd = merged["Layer 1 team_updated_TW"].fillna("").astype(str).str.strip()
    prev_upd = merged["Layer 1 team_updated_prev"].fillna("").astype(str).str.strip()

    changed_mask = (prev_upd.ne("")) & (this_upd.ne("")) & (this_upd.ne(prev_upd))
    merged.loc[:, "Reason"] = np.where(changed_mask, "Changed vs LW Weekly HC", "")

    changes = merged.loc[
        changed_mask,
        ["Name", "Employee Login", "Employee ID", "Tech/Non-Tech", "Supervisor Name", "Supervisor Alias",
         "Layer 1 team_updated_TW", "Layer 1 team_updated_prev", "Reason"]
    ].copy()

    hint = ""
    if len(this_en) > 0 and (this_en["Layer 1 Team_middle step"] == "").mean() > 0.5:
        hint = "AA_MAY_BE_NOT_FILLED"

    if not changes.empty:
        changes.sort_values(by=["Layer 1 team_updated_TW", "Supervisor Name", "Name"], inplace=True, ignore_index=True)

    return changes, hint, asia_this, bis_source


# ---------------------- 保存 xlsx ----------------------
def save_xlsx(out_path: str, df: pd.DataFrame, sheet_name: str) -> None:
    if os.path.exists(out_path):
        try:
            os.remove(out_path)
        except Exception:
            pass
    try:
        import xlsxwriter  # noqa
        with pd.ExcelWriter(out_path, engine="xlsxwriter", options={"strings_to_urls": False}) as writer:
            df.to_excel(writer, index=False, sheet_name=sheet_name)
    except Exception:
        try:
            with pd.ExcelWriter(out_path, engine="openpyxl", mode="w") as writer:
                df.to_excel(writer, index=False, sheet_name=sheet_name)
                wb = writer.book
                ws = wb[sheet_name]
                ws.sheet_state = "visible"
                if not any(s.sheet_state == "visible" for s in wb.worksheets):
                    ws.sheet_state = "visible"
                try:
                    wb.active = wb.sheetnames.index(sheet_name)
                except Exception:
                    pass
        except Exception:
            wb = Workbook()
            ws = wb.active
            ws.title = sheet_name
            ws.sheet_state = "visible"
            for row in dataframe_to_rows(df, index=False, header=True):
                ws.append(row)
            wb.active = 0
            wb.save(out_path)


# ---------------------- 邮件构建（UTF-8，无乱码） ----------------------
def owners_for_team(team: str) -> Tuple[List[str], List[str]]:
    owners = TEAM_OWNERS.get(str(team).strip(), [])
    emails = [o.get("email","").strip() for o in owners if o.get("email")]
    names  = [o.get("name","").strip()  for o in owners if o.get("name")]
    if not emails and FALLBACK_OWNER_EMAILS:
        emails = FALLBACK_OWNER_EMAILS
    if not names and FALLBACK_OWNER_NAMES:
        names = FALLBACK_OWNER_NAMES
    return emails, names

def html_escape(s: str) -> str:
    return html.escape(str(s) if s is not None else "")

def build_email_html(team: str, names_line: str, df: pd.DataFrame) -> str:
    cols = ["Name", "Employee Login", "Employee ID", "Tech/Non-Tech", "Supervisor Name",
            "Supervisor Alias", "Layer 1 team_updated_TW", "Layer 1 team_updated_prev"]
    df2 = df[cols].copy()

    header_html = "".join(
        f"<th style='padding:6px 10px;border:1px solid #ddd;text-align:left;'>{html_escape(c)}</th>"
        for c in cols
    )
    row_html = []
    for _, r in df2.iterrows():
        tds = "".join(
            f"<td style='padding:6px 10px;border:1px solid #ddd;text-align:left;'>{html_escape(r[c])}</td>"
            for c in cols
        )
        row_html.append(f"<tr>{tds}</tr>")

    table_html = f"""
    <table style="border-collapse:collapse;font-family:'Microsoft YaHei','Segoe UI',Arial,sans-serif;font-size:12px;">
      <thead><tr style="background:#f5f5f5;">{header_html}</tr></thead>
      <tbody>{''.join(row_html)}</tbody>
    </table>
    """

    body = f"""<!doctype html>
<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8">
</head>
<body style="font-family:'Microsoft YaHei','Segoe UI',Arial,sans-serif;font-size:13px;color:#222;">
  <p>Hi {html_escape(names_line)},</p>
  <p>While preparing <b>this week's Weekly HC</b>, we noticed the following <b>Layer&nbsp;1</b> assignment changes for team <b>{html_escape(team)}</b> versus last week.</p>
  {table_html}
  <p>Please help confirm whether these assignments are correct and let us know if there are any specific considerations for the listed employees.</p>
  <p>Thanks.</p>
</body>
</html>"""
    return body

def save_eml(out_dir: str, filename: str, to_emails: List[str], subject: str, html_body: str) -> str:
    em = EmailMessage()
    em["Subject"] = subject
    if to_emails:
        em["To"] = ", ".join(to_emails)
    em.set_content("This is an HTML email. If you see this text, your client didn't render HTML.")
    em.add_alternative(html_body, subtype="html", charset="utf-8")  # 关键：UTF-8
    path = os.path.join(out_dir, filename)
    with open(path, "wb") as f:
        f.write(em.as_bytes())
    return path


# ---------------------- Outlook：草稿子文件夹/清空/创建/发送 ----------------------
def _get_outlook(log):
    try:
        import win32com.client as win32  # 需要安装 pywin32
        outlook = win32.Dispatch("Outlook.Application")
        ns = outlook.GetNamespace("MAPI")
        return outlook, ns
    except Exception as e:
        log(f"[Outlook] Not available: {e}")
        return None, None

def _ensure_drafts_subfolder(ns, sub_name: str):
    # 16 = olFolderDrafts
    drafts = ns.GetDefaultFolder(16)
    for f in drafts.Folders:
        if f.Name == sub_name:
            return drafts, f
    return drafts, drafts.Folders.Add(sub_name)

def _clear_folder(folder) -> bool:
    try:
        for i in range(folder.Items.Count, 0, -1):
            folder.Items(i).Delete()
        return True
    except Exception:
        return False

def create_outlook_draft(to_list: List[str], subject: str, html_body: str, attach_path: Optional[str],
                         subfolder_name: str, log) -> bool:
    outlook, ns = _get_outlook(log)
    if not outlook:
        return False
    drafts, sub = _ensure_drafts_subfolder(ns, subfolder_name)
    try:
        mail = outlook.CreateItem(0)  # olMailItem
        if to_list:
            mail.To = "; ".join(to_list)
        mail.Subject = subject
        mail.HTMLBody = html_body
        if attach_path and os.path.isfile(attach_path):
            mail.Attachments.Add(Source=os.path.abspath(attach_path))
        mail.Save()      # 保存到 Drafts
        mail.Move(sub)   # 挪到子文件夹
        return True
    except Exception as e:
        log(f"[Outlook] Create draft failed: {e}")
        return False

def send_all_drafts_in_subfolder(subfolder_name: str, log) -> bool:
    outlook, ns = _get_outlook(log)
    if not outlook:
        return False
    _, sub = _ensure_drafts_subfolder(ns, subfolder_name)
    try:
        # 从后往前发，避免集合变化
        count = sub.Items.Count
        if count == 0:
            log(f"[Step3] No emails in Drafts > {subfolder_name}.")
            return True
        for i in range(count, 0, -1):
            sub.Items(i).Send()
        log(f"[Step3] Sent {count} email(s) from Drafts > {subfolder_name}.")
        return True
    except Exception as e:
        log(f"[Step3] Send failed: {e}")
        return False        

# ------------------ 静默去宏另存：Core .xlsm -> Weekly HC tracking_MMDD.xlsx ------------------

def save_macro_free_copy_of_core(core_xlsm_path: str, mmdd: str, log: callable) -> Optional[str]:
    """
    使用独立隐藏的 Excel 实例（DispatchEx）将 .xlsm 静默另存为 .xlsx（FileFormat=51）。
    - 不弹窗（DisplayAlerts=False）
    - 仅移除VBA宏，保留公式/透视/格式
    """
    if not core_xlsm_path or not os.path.isfile(core_xlsm_path):
        log("[WARN] Core workbook path is invalid; skip macro-free copy.")
        return None

    try:
        import win32com.client as win32
        from win32com.client import constants as xl  # noqa
    except Exception:
        log("[WARN] 未安装 pywin32，已跳过去宏版另存步骤（pip install pywin32）。")
        return None

    out_dir  = os.path.dirname(os.path.abspath(core_xlsm_path))
    out_path = os.path.join(out_dir, f"Weekly HC tracking_{mmdd}.xlsx")

    try:
        if os.path.exists(out_path):
            os.remove(out_path)
    except Exception as e:
        log(f"[WARN] 目标文件存在但无法删除，将尝试覆盖：{e}")

    excel = None
    wb = None
    try:
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.ScreenUpdating = False
        excel.EnableEvents = False
        excel.DisplayAlerts = False
        try:
            excel.AskToUpdateLinks = False
        except Exception:
            pass
        try:
            excel.AlertBeforeOverwriting = False
        except Exception:
            pass

        wb = excel.Workbooks.Open(core_xlsm_path, UpdateLinks=0, ReadOnly=False)
        for attr, val in [("CheckCompatibility", False), ("DoNotPromptForConvert", True)]:
            try:
                setattr(wb, attr, val)
            except Exception:
                pass
        try:
            wb.AutoSaveOn = False
        except Exception:
            pass

        # 等待计算/刷新完成
        try:
            excel.CalculateUntilAsyncQueriesDone()
        except Exception:
            pass
        try:
            for _ in range(240):
                try:
                    if int(excel.CalculationState) == 0:  # xlDone
                        break
                except Exception:
                    break
                time.sleep(0.5)
        except Exception:
            pass

        try:
            wb.Save()
        except Exception:
            pass

        wb.SaveAs(
            out_path,
            FileFormat=51,      # xlOpenXMLWorkbook (no macros)
            AccessMode=1,       # xlNoChange
            ConflictResolution=2,
            AddToMru=False,
            Local=True
        )
        log(f"[OK] 已另存去宏版：{out_path}")
        return out_path

    except Exception as e:
        log(f"[WARN] 去宏版另存失败：{e}")
        return None
    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if excel is not None:
                excel.Quit()
        except Exception:
            pass

# ------------------ date + status utils ------------------

def _normalize_to_date(obj) -> Optional[date]:
    if obj is None or (isinstance(obj, float) and pd.isna(obj)):
        return None
    if isinstance(obj, datetime):
        return obj.date()
    if isinstance(obj, date):
        return obj
    s = obj
    if isinstance(s, str):
        s = s.replace("\u00A0", " ").replace("\u200B", "").strip()
    try:
        if isinstance(s, (int, float)) and not pd.isna(s):
            n = float(s)
            if 59 <= n < 60000:
                base = datetime(1899, 12, 30)
                return (base + timedelta(days=int(n))).date()
        if isinstance(s, str) and s.isdigit():
            n = float(s)
            if 59 <= n < 60000:
                base = datetime(1899, 12, 30)
                return (base + timedelta(days=int(n))).date()
    except Exception:
        pass
    try:
        ts = pd.to_datetime(s, errors="coerce", dayfirst=False)
        if pd.isna(ts):
            return None
        return ts.date()
    except Exception:
        return None

def _find_date_column(df: pd.DataFrame) -> Optional[str]:
    if df is None or df.empty:
        return None
    target = DESIRED_DATE_HEADER_OVERRIDE.lower()
    for c in df.columns:
        if str(c).lower().strip() == target:
            return c
    white = [
        "Desired Start Date", "Desired start date", "DesiredStartDate", "Desired_Start_Date",
        "Desired State Date", "Desired state date", "DesiredStateDate", "Desired_State_Date",
    ]
    lower_map = {str(c).lower().strip(): c for c in df.columns}
    for cand in white:
        if cand.lower().strip() in lower_map:
            return lower_map[cand.lower().strip()]
    return None

def _status_normalize(s: str) -> str:
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return ""
    raw = str(s).strip().lower()
    aliases = {k.lower(): v for k, v in STATUS_ALIASES.items() if isinstance(k, str)}
    if raw in aliases:
        return aliases[raw].strip().lower()
    return raw

def _status_bucket(s_norm: str) -> Tuple[str, str]:
    if not s_norm:
        return ("No", "")
    bis = [x.strip().lower() for x in BIS_STATUSES]
    pen = [x.strip().lower() for x in PENDING_STATUSES]
    req = [x.strip().lower() for x in REQS_STATUSES]
    if STATUS_MATCH_MODE.lower() == "contains":
        hit_bis = any(pat and (pat in s_norm) for pat in bis)
        hit_pen = any(pat and (pat in s_norm) for pat in pen)
        hit_req = any(pat and (pat in s_norm) for pat in req)
    else:
        hit_bis = s_norm in bis
        hit_pen = s_norm in pen
        hit_req = s_norm in req
    if hit_bis:
        return ("Yes", "BIS")
    if hit_pen:
        return ("Yes", "Pending Start")
    if hit_req:
        return ("Yes", "Reqs")
    return ("No", "")

# ------------------ *_calc formula writer ------------------

def add_appended_columns(ws: Worksheet, is_asia: bool, inputs: Dict[str, str], bis_filename: str) -> None:
    def find_col(name_variants, hdr_map):
        for nv in name_variants:
            idx = hdr_map.get(nv.lower())
            if idx:
                return idx
        return None

    hdr = header_map(ws)
    max_row = max(ws.max_row, 1)

    desired_start_date_idx = find_col(["Desired Start Date", "Desired start date", "DesiredStartDate", "Desired_Start_Date"], hdr)
    country_idx            = find_col(["Country"], hdr)
    l1_middle_idx          = find_col(["Layer 1 Team_middle step", "Layer 1 Team_middle_step", "Layer 1 Team middle step"], hdr)
    emp_login_idx          = find_col(["Employee Login", "Employee login", "Employee_Login", "EmployeeLogin"], hdr)

    if is_asia:
        if not l1_middle_idx:
            l1_middle_idx = ws.max_column + 1
            ws.cell(row=1, column=l1_middle_idx, value="Layer 1 Team_middle step")
            hdr = header_map(ws)
        if bis_filename and (os.path.sep in bis_filename or ":" in bis_filename):
            bis_dir = os.path.dirname(bis_filename)
            bis_base = os.path.basename(bis_filename)
            ext_ref = f"'{bis_dir}\\[{bis_base}]sheet1'!$A:$AA"
        else:
            ext_ref = f"[{bis_filename}]sheet1!$A:$AA"
        emp_login_col_letter = col_letter_from_index(emp_login_idx) if emp_login_idx else None
        for r in range(2, max_row + 1):
            fallback_cell = f"K{r}"
            if emp_login_col_letter:
                emp_cell = f"{emp_login_col_letter}{r}"
                formula = f"=IFERROR(VLOOKUP({emp_cell},{ext_ref},27,FALSE),VLOOKUP({fallback_cell},{ext_ref},27,FALSE))"
            else:
                formula = f"=VLOOKUP({fallback_cell},{ext_ref},27,FALSE)"
            ws.cell(row=r, column=l1_middle_idx).value = formula

    col_year  = ws.max_column + 1
    col_month = ws.max_column + 2
    col_upd   = ws.max_column + 3
    ws.cell(row=1, column=col_year,  value="Desired start year")
    ws.cell(row=1, column=col_month, value="Desired start month")
    ws.cell(row=1, column=col_upd,   value="Layer 1 team_updated")

    if is_asia and l1_middle_idx:
        dest = ws.max_column + 1
        ws.cell(row=1, column=dest, value="Layer 1 Team_middle step")
        for r in range(2, max_row + 1):
            ws.cell(row=r, column=dest).value = ws.cell(row=r, column=l1_middle_idx).value
        ws.delete_cols(l1_middle_idx, 1)
        l1_middle_idx = dest - 1 if l1_middle_idx < dest else dest

    hdr2 = header_map(ws)
    desired_start_date_idx = find_col(["Desired Start Date", "Desired start date", "DesiredStartDate", "Desired_Start_Date"], hdr2)
    country_idx            = find_col(["Country"], hdr2)
    l1_middle_idx          = find_col(["Layer 1 Team_middle step", "Layer 1 Team_middle_step", "Layer 1 Team middle step"], hdr2)
    col_year               = find_col(["Desired start year"], hdr2)
    col_month              = find_col(["Desired start month"], hdr2)
    col_upd                = find_col(["Layer 1 team_updated"], hdr2)

    desired_col_letter   = col_letter_from_index(desired_start_date_idx) if desired_start_date_idx else None
    country_col_letter   = col_letter_from_index(country_idx) if country_idx else None
    l1_middle_col_letter = col_letter_from_index(l1_middle_idx) if l1_middle_idx else None

    for r in range(2, max_row + 1):
        if desired_col_letter and col_year:
            ws.cell(row=r, column=col_year).value  = f"=IFERROR(YEAR({desired_col_letter}{r}),IFERROR(YEAR(DATEVALUE({desired_col_letter}{r})),\"\"))"
        if desired_col_letter and col_month:
            ws.cell(row=r, column=col_month).value = f"=IFERROR(MONTH({desired_col_letter}{r}),IFERROR(MONTH(DATEVALUE({desired_col_letter}{r})),\"\"))"
        if is_asia and country_col_letter and l1_middle_col_letter and col_upd:
            inp1 = inputs.get("input1", ""); inp2 = inputs.get("input2", ""); inp3 = inputs.get("input3", ""); inp4 = inputs.get("input4", "")
            f_updated = (
                f"=IF({country_col_letter}{r}=\"{inp1}\",IF({l1_middle_col_letter}{r}=\"{inp2}\",\"{inp3}\",{l1_middle_col_letter}{r}),\"{inp4}\")"
            ).replace("\" ", "\"")
            ws.cell(row=r, column=col_upd).value = f_updated

# ------------------ parameters ------------------

def _parse_mmdd_to_date(mmdd: str) -> date:
    mmdd = (mmdd or "").strip()
    m = int(mmdd[:2]) if len(mmdd) >= 2 and mmdd[:2].isdigit() else date.today().month
    d = int(mmdd[2:]) if len(mmdd) >= 4 and mmdd[2:].isdigit() else date.today().day
    y = date.today().year
    return date(y, m, d)

def _month_end(dt: date) -> date:
    first_next = date(dt.year + (1 if dt.month == 12 else 0), 1 if dt.month == 12 else dt.month + 1, 1)
    return first_next - timedelta(days=1)

def compute_param_dates(mmdd: str) -> Dict[str, date]:
    rep = _parse_mmdd_to_date(mmdd)
    mon_end = _month_end(rep)
    next_start = mon_end + timedelta(days=1)
    next_end = _month_end(next_start)
    return {"ReportDate": rep, "MonthEnd": mon_end, "NextMonthStart": next_start, "NextMonthEnd": next_end}

def ensure_parameters_sheet(wb, params: Dict[str, date]):
    ws_name = "Parameters"
    if ws_name in wb.sheetnames:
        ws = wb[ws_name]
        ws.delete_rows(1, ws.max_row)
    else:
        ws = wb.create_sheet(ws_name)
    ws["A1"].value = "ReportDate";      ws["B1"].value = params["ReportDate"]
    ws["A2"].value = "MonthEnd";        ws["B2"].value = params["MonthEnd"]
    ws["A3"].value = "NextMonthStart";  ws["B3"].value = params["NextMonthStart"]
    ws["A4"].value = "NextMonthEnd";    ws["B4"].value = params["NextMonthEnd"]

# ------------------ pandas enrichment (VALUES) ------------------

def compute_enriched_fields_pandas(asia_df: pd.DataFrame, bis_path: str, inputs: Dict[str, str], log: callable) -> pd.DataFrame:
    df = asia_df.copy()
    try:
        bis = pd.read_excel(bis_path, sheet_name=0, dtype=str, header=0)
    except Exception as e:
        log(f"[WARN] Failed to read BIS: {e}")
        bis = pd.DataFrame()
    bis_map = {}
    if not bis.empty and bis.shape[1] >= 27:
        key_series = bis.iloc[:, 0].astype(str).str.strip()
        val_series = bis.iloc[:, 26]
        bis_map = dict(zip(key_series, val_series))
    else:
        log("[WARN] BIS sheet doesn't have >=27 columns; lookup will be empty.")

    emp_col = next((c for c in ["Employee Login", "Employee login", "Employee_Login", "EmployeeLogin"] if c in df.columns), None)
    k_col = df.columns[10] if df.shape[1] >= 11 else None
    key1 = df[emp_col].astype(str).str.strip() if emp_col else pd.Series([None] * len(df))
    key2 = df[k_col].astype(str).str.strip() if k_col else pd.Series([None] * len(df))

    l1_middle = key1.map(bis_map)
    l1_middle = l1_middle.where(~l1_middle.isna(), key2.map(bis_map))
    df["Layer 1 Team_middle step"] = l1_middle

    dcol = DESIRED_DATE_HEADER_OVERRIDE if DESIRED_DATE_HEADER_OVERRIDE in df.columns else _find_date_column(df)
    log(f"[DATE] Asia values: using date column -> {dcol}")
    if dcol:
        s = df[dcol].astype(str).str.replace("\u00A0", " ", regex=False).str.replace("\u200B", "", regex=False).str.strip()
        dt = pd.to_datetime(s, format="%Y-%m-%d", errors="coerce")
        if dt.isna().mean() > 0.5:
            patt = r"(\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4})"
            s2 = s.str.extract(patt, expand=False).fillna(s)
            dt = pd.to_datetime(s2, errors="coerce", dayfirst=False)
        df["Desired start year"] = dt.dt.year
        df["Desired start month"] = dt.dt.month
    else:
        df["Desired start year"] = None
        df["Desired start month"] = None

    inp1 = inputs.get("input1", ""); inp2 = inputs.get("input2", ""); inp3 = inputs.get("input3", ""); inp4 = inputs.get("input4", "")
    country_col = "Country" if "Country" in df.columns else None

    def _upd(row):
        ctry = row.get(country_col) if country_col else None
        mid  = row.get("Layer 1 Team_middle step")
        if pd.notna(ctry) and str(ctry) == inp1:
            return inp3 if str(mid) == inp2 else mid
        return inp4

    df["Layer 1 team_updated"] = df.apply(_upd, axis=1)
    return df

def enrich_for_export(asia_df: pd.DataFrame, usin_df: pd.DataFrame, bis_path: str,
                      inputs: Dict[str, str], params: Dict[str, date], log: callable) -> Tuple[pd.DataFrame, pd.DataFrame]:
    try:
        asia_val = compute_enriched_fields_pandas(asia_df, bis_path, inputs, log)
    except Exception as e:
        log(f"[WARN] pandas enrichment failed for Asia: {e}")
        asia_val = asia_df.copy()

    def _add_common_cols(df: pd.DataFrame) -> pd.DataFrame:
        out = df.copy()
        dcol = DESIRED_DATE_HEADER_OVERRIDE if DESIRED_DATE_HEADER_OVERRIDE in out.columns else _find_date_column(out)
        log(f"[DATE] Common cols: using date column -> {dcol}")
        norm_dates, years, months = [], [], []
        src = out[dcol].tolist() if dcol else [None] * len(out)
        for v in src:
            dtv = _normalize_to_date(v)
            norm_dates.append(dtv)
            years.append(dtv.year if isinstance(dtv, date) else None)
            months.append(dtv.month if isinstance(dtv, date) else None)
        out["Desired Start Date_norm"] = norm_dates
        out["Desired start year"] = years
        out["Desired start month"] = months

        rep, mend, nstart, nend = params["ReportDate"], params["MonthEnd"], params["NextMonthStart"], params["NextMonthEnd"]
        out["InRepWindow"] = ["Yes" if (isinstance(d, date) and rep <= d <= mend) else "No" if isinstance(d, date) else "" for d in norm_dates]
        out["InNextMonthWindow"] = ["Yes" if (isinstance(d, date) and nstart <= d <= nend) else "No" if isinstance(d, date) else "" for d in norm_dates]

        status_col = STATUS_HEADER_OVERRIDE.strip() or None
        if not status_col:
            for cand in ["Status", "Candidate Status", "Application Status", "Hiring Status"]:
                if cand in out.columns:
                    status_col = cand
                    break
        if status_col and status_col in out.columns:
            norm_vals = out[status_col].map(_status_normalize)
            incls, buckets = zip(*[_status_bucket(s) for s in norm_vals]) if len(norm_vals) else ([], [])
            out["StatusIncluded"] = list(incls)
            out["StatusBucket"] = list(buckets)
        else:
            out["StatusIncluded"] = ""
            out["StatusBucket"] = ""
        return out

    asia_out = _add_common_cols(asia_val)
    usin_out = _add_common_cols(usin_df.copy())

    required = ["Desired start year", "Desired start month", "Layer 1 team_updated", "Layer 1 Team_middle step"]
    for col in required:
        if col not in asia_out.columns:
            asia_out[col] = None
        if col not in usin_out.columns:
            usin_out[col] = None
    return asia_out, usin_out

# ------------------ strong fill: year/month from exact text positions ------------------

def force_year_month_from_column(df: pd.DataFrame, header_name: str) -> pd.DataFrame:
    if not header_name or header_name not in df.columns:
        return df
    s = (
        df[header_name].astype(str)
        .str.replace("\u00A0", " ", regex=False)
        .str.replace("\u200B", "", regex=False)
        .str.strip()
    )
    dt = pd.to_datetime(s, format="%Y-%m-%d", errors="coerce")
    if dt.isna().any():
        patt = r"(\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4})"
        s2 = s.str.extract(patt, expand=False).fillna(s)
        dt2 = pd.to_datetime(s2, errors="coerce", dayfirst=False)
        dt = dt.fillna(dt2)
    missing = dt.isna()
    if missing.any():
        s3 = s.str.replace(r"[./]", "-", regex=True)
        y = pd.to_numeric(s3.str.slice(0, 4), errors="coerce")
        m = pd.to_numeric(s3.str.slice(5, 7), errors="coerce")
        year_series = dt.dt.year
        month_series = dt.dt.month
        year_series = year_series.where(~missing, y)
        month_series = month_series.where(~missing, m)
        df["Desired start year"] = year_series
        df["Desired start month"] = month_series
    else:
        df["Desired start year"] = dt.dt.year
        df["Desired start month"] = dt.dt.month
    return df

# ------------------ export workbook ------------------

def export_data_only(asia_df: pd.DataFrame, usin_df: pd.DataFrame, bis_path: str,
                      mmdd: str, out_dir: str, inputs: Dict[str, str], log: callable) -> str:
    from openpyxl import Workbook as XLWorkbook
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.utils import get_column_letter

    params = compute_param_dates(mmdd)
    asia_values, usin_values = enrich_for_export(asia_df, usin_df, bis_path, inputs, params, log)

    if DESIRED_DATE_HEADER_OVERRIDE in asia_values.columns:
        asia_values = force_year_month_from_column(asia_values, DESIRED_DATE_HEADER_OVERRIDE)
    if DESIRED_DATE_HEADER_OVERRIDE in usin_values.columns:
        usin_values = force_year_month_from_column(usin_values, DESIRED_DATE_HEADER_OVERRIDE)

    def reorder_four(df: pd.DataFrame) -> pd.DataFrame:
        req = ["Desired start year", "Desired start month", "Layer 1 team_updated", "Layer 1 Team_middle step"]
        out = df.copy()
        for col in req:
            if col not in out.columns:
                out[col] = None
        base = [c for c in out.columns if c not in req]
        return out[base + req]

    asia_values = reorder_four(asia_values)
    usin_values = reorder_four(usin_values)

    wb2 = XLWorkbook()
    if wb2.active:
        wb2.remove(wb2.active)

    ws_asia_val = wb2.create_sheet("Asia raw data")
    ws_usin_val = wb2.create_sheet("IN & US raw data")
    write_dataframe(ws_asia_val, asia_values)
    write_dataframe(ws_usin_val, usin_values)

    ws_asia_calc = wb2.create_sheet("Asia raw data_calc")
    ws_usin_calc = wb2.create_sheet("IN & US raw data_calc")
    write_dataframe(ws_asia_calc, asia_df)
    write_dataframe(ws_usin_calc, usin_df)
    add_appended_columns(ws_asia_calc, is_asia=True,  inputs=inputs, bis_filename=bis_path)
    add_appended_columns(ws_usin_calc, is_asia=False, inputs=inputs, bis_filename=bis_path)

    def _add_table(ws, name: str):
        max_row = max(ws.max_row, 1)
        max_col = max(ws.max_column, 1)
        ref = f"A1:{get_column_letter(max_col)}{max_row}"
        tbl = Table(displayName=name, ref=ref)
        tbl.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True, showColumnStripes=False)
        ws.add_table(tbl)

    _add_table(ws_asia_val, "tbl_asia")
    _add_table(ws_usin_val, "tbl_usin")

    ensure_parameters_sheet(wb2, params)

    canon_path   = os.path.join(out_dir, DATA_CANON_NAME)
    archive_path = os.path.join(out_dir, f"Archive HC raw data_{mmdd}.xlsx")
    wb2.save(canon_path)
    try:
        wb2.save(archive_path)
    except Exception as e:
        print(f"[WARN] Failed to save archive copy: {e}")
    return canon_path

# ------------------ 邮件与文档生成（基于 Weekly HC tracking_MMDD.xlsx） ------------------

def to_number(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.strip()
        if s.startswith("="):
            return None
        neg = s.startswith("(") and s.endswith(")")
        if neg:
            s = s[1:-1].strip()
        pct = s.endswith("%")
        if pct:
            s = s[:-1].strip()
        s = s.replace(",", "")
        if s in {"", "-", "—", "N/A", "NA", "n/a"}:
            return None
        try:
            val = float(s)
            if pct:
                val /= 100.0
            if neg:
                val = -val
            return val
        except ValueError:
            return None
    return None

def fmt_num_for_excel(v):
    if v is None:
        return "N/A"
    try:
        f = float(v)
        return str(int(round(f))) if f.is_integer() else str(v)
    except Exception:
        return "N/A"

from decimal import Decimal, ROUND_HALF_UP
def fmt_int_for_word(v):
    if v is None:
        return "N/A"
    try:
        q = Decimal(str(float(v))).quantize(Decimal("0"), rounding=ROUND_HALF_UP)
        return str(q)
    except Exception:
        return "N/A"

def format_mmm_d(dt_obj_or_str):
    if dt_obj_or_str is None:
        return "N/A"
    try:
        import datetime as _dt
        if isinstance(dt_obj_or_str, (_dt.datetime, _dt.date)):
            m = dt_obj_or_str.strftime('%b')
            d = str(dt_obj_or_str.day)
            return f"{m} {d}"
    except Exception:
        pass
    try:
        ts = pd.to_datetime(dt_obj_or_str, errors="coerce")
        if pd.notna(ts):
            m = ts.strftime('%b')
            d = str(int(ts.day))
            return f"{m} {d}"
    except Exception:
        pass
    return "N/A"

def text_to_html(text: str) -> str:
    from html import escape
    if "\n" in text:
        lines = []
        for line in text.splitlines():
            if any(tag in line for tag in ['<a href=', '</a>', '<b>', '</b>']):
                lines.append(line)
            else:
                lines.append(escape(line))
        return "<br>".join(lines)
    else:
        if any(tag in text for tag in ['<a href=', '</a>', '<b>', '</b>']):
            return text
        else:
            return escape(text)

def generate_outputs_from_src(src_path: Path, log: callable, recipient_email: str = "yezhehu@amazon.com"):
    """基于 Weekly HC tracking_MMDD.xlsx 生成：抽取xlsx、Word、MSG/EML。"""
    # 1) 需要抽取的单元格
    cell_map = {
        "HC Summary_Free": ["F8", "F9", "F123", "F131", "F132", "I8", "K8"],
        "HC Summary_Paid": ["F8", "F9", "F28", "F36", "F37", "I8", "K8"],
        "Req Summary": ["G7", "E7", "E8", "E116", "E123", "E124", "F7", "F8", "F116", "F123", "F124"],
        "HC_Summary_Free": ["D2"],  # 仅为提取日期
    }

    # 2) 读取显示值
    from openpyxl import load_workbook
    wb_vals = load_workbook(filename=str(src_path), data_only=True, read_only=True)

    rows = []
    for sheet_name, cells in cell_map.items():
        if sheet_name not in wb_vals.sheetnames:
            if sheet_name != "HC_Summary_Free":
                log(f"[WARN] 找不到工作表：{sheet_name}（已跳过该表的抽取）")
            continue
        ws_vals = wb_vals[sheet_name]
        for addr in cells:
            try:
                raw_val = ws_vals[addr].value
            except Exception:
                raw_val = None
            num_val = to_number(raw_val)
            rows.append({"Sheet": sheet_name, "Cell": addr, "Value": num_val})

    # 日期：HC_Summary_Free!D2 优先，其次 HC Summary_Free!D2
    asof_text = "N/A"
    try:
        if "HC_Summary_Free" in wb_vals.sheetnames:
            raw_dt = wb_vals["HC_Summary_Free"]["D2"].value
            asof_text = format_mmm_d(raw_dt)
        if asof_text == "N/A" and "HC Summary_Free" in wb_vals.sheetnames:
            raw_dt = wb_vals["HC Summary_Free"]["D2"].value
            asof_text = format_mmm_d(raw_dt)
    except Exception:
        pass

    wb_vals.close()

    # 3) 导出抽取明细 Excel
    df = pd.DataFrame(rows)
    wide = df.pivot_table(index="Sheet", columns="Cell", values="Value", aggfunc="first").reset_index()
    out_xlsx = src_path.parent / "Weekly_HC_Email_Extract.xlsx"
    def save_excel_safely(path: Path):
        try:
            with pd.ExcelWriter(path, engine="openpyxl") as writer:
                df_out = df.copy()
                df_out["Value"] = df_out["Value"].apply(fmt_num_for_excel)
                df_out.to_excel(writer, index=False, sheet_name="Combined")
                wide_out = wide.copy()
                for c in wide_out.columns:
                    if c != "Sheet":
                        wide_out[c] = wide_out[c].apply(fmt_num_for_excel)
                wide_out.to_excel(writer, index=False, sheet_name="BySheet")
                for sheet_name in sorted(set([r["Sheet"] for r in rows if r["Sheet"]])):
                    sub = df[df["Sheet"] == sheet_name][["Cell", "Value"]].copy()
                    sub["Value"] = sub["Value"].apply(fmt_num_for_excel)
                    sub.to_excel(writer, index=False, sheet_name=sheet_name[:31])
            return path
        except PermissionError:
            ts = time.strftime("%Y%m%d_%H%M%S")
            alt = path.with_name(f"{path.stem}_{ts}{path.suffix}")
            with pd.ExcelWriter(alt, engine="openpyxl") as writer:
                df_out = df.copy()
                df_out["Value"] = df_out["Value"].apply(fmt_num_for_excel)
                df_out.to_excel(writer, index=False, sheet_name="Combined")
                wide_out = wide.copy()
                for c in wide_out.columns:
                    if c != "Sheet":
                        wide_out[c] = wide_out[c].apply(fmt_num_for_excel)
                wide_out.to_excel(writer, index=False, sheet_name="BySheet")
                for sheet_name in sorted(set([r["Sheet"] for r in rows if r["Sheet"]])):
                    sub = df[df["Sheet"] == sheet_name][["Cell", "Value"]].copy()
                    sub["Value"] = sub["Value"].apply(fmt_num_for_excel)
                    sub.to_excel(writer, index=False, sheet_name=sheet_name[:31])
            return alt
    saved_xlsx = save_excel_safely(out_xlsx)
    log(f"[OK] 抽取Excel已保存：{saved_xlsx}")

    # 4) 构造占位符映射
    value_word_map = {f"{r['Sheet']}-{r['Cell']}": fmt_int_for_word(r["Value"]) for r in rows}
    value_word_map["HC_Summary_Free-D2"] = asof_text
    value_word_map["HC Summary_Free-D2"] = asof_text

    # 5) 邮件模板
    email_template = (
        "Hi Vicky, \n\n"
        "Please kindly find attached the Weekly HC & Req Tracking Report as of [HC_Summary_Free-D2] "
        "(also saved <a href='file:///" + str(src_path.parent) + "'>here</a>).\n\n"
        "Below is a summary of this week's HC tracking: \n\n"
        "<b>Free Var HC</b>: As of [HC_Summary_Free-D2], GS ISS Free Var BIS is <b>[HC Summary_Free-F8]</b> "
        "([HC Summary_Free-F9]/[HC Summary_Free-F123]/[HC Summary_Free-F131]/[HC Summary_Free-F132] for CN/RoA/US/IN). "
        "HC at end of Aug is estimated to be [HC Summary_Free-I8] , [HC Summary_Free-K8] vs Q3G Aug end estimate. \n\n"
        "<b>Paid Var HC</b>: GS ISS Paid Var BIS is <b>[HC Summary_Paid-F8]</b>"
        "([HC Summary_Paid-F9]/[HC Summary_Paid-F28]/[HC Summary_Paid-F36]/[HC Summary_Paid-F37] for CN/RoA/US/IN). "
        "HC at end of Aug is estimated to be [HC Summary_Paid-I8], [HC Summary_Paid-K8] vs Q3G Aug end Target. \n\n"
        "<b>Open reqs</b>: GS ISS Var has <b>[Req Summary-G7]</b> open reqs in total. "
        "Free has [Req Summary-E7] open reqs ([Req Summary-E8]/[Req Summary-E116]/[Req Summary-E123]/[Req Summary-E124] for CN/RoA/US/IN); "
        "Paid Service has [Req Summary-F7] open reqs ([Req Summary-F8]/[Req Summary-F116]/[Req Summary-F123]/[Req Summary-F124] for CN/RoA/US/IN). \n\n"
        "Any questions please let me know.\n\n"
        "Thanks,\n"
        "Yezhe\n"
    )

    # 6) 占位符替换
    pattern = re.compile(r"\[+\s*([^\[\]-]+(?:\s[^\[\]-]+)*)\s*-\s*([A-Z]+\d+)\s*\]+")
    def replace_token(m):
        sheet = m.group(1).strip()
        cell = m.group(2).strip()
        return value_word_map.get(f"{sheet}-{cell}", "N/A")
    email_filled = pattern.sub(replace_token, email_template)

    # 7) 保存 Word
    try:
        from docx import Document
        def save_docx_safely(doc_path: Path, text: str):
            doc = Document()
            doc.add_paragraph(text)
            try:
                doc.save(doc_path)
                return doc_path
            except PermissionError:
                ts = time.strftime("%Y%m%d_%H%M%S")
                alt = doc_path.with_name(f"{doc_path.stem}_{ts}{doc_path.suffix}")
                doc.save(alt)
                return alt
        out_docx = src_path.parent / "Weekly_HC_Email.docx"
        saved_docx = save_docx_safely(out_docx, email_filled)
        log(f"[OK] Word 已保存：{saved_docx}")
    except ModuleNotFoundError:
        saved_docx = None
        log("[WARN] 未安装 python-docx，已跳过 Word 导出（pip install python-docx）。")

    # 8) 保存 MSG（优先）或 EML，并尝试自动发送
    email_subject = f"Weekly HC & Req Tracking Report as of {asof_text}" if asof_text != "N/A" \
                    else "Weekly HC & Req Tracking Report"
    html_body = (
        "<html><head><meta http-equiv='Content-Type' content='text/html; charset=utf-8'></head>"
        "<body style='font-family:Calibri; font-size:11pt; line-height:1.4'>"
        f"{text_to_html(email_filled)}"
        "</body></html>"
    )
    msg_or_eml_path = None
    try:
        import win32com.client as win32
        outlook = win32.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)
        mail.Subject = email_subject
        mail.BodyFormat = 2
        mail.HTMLBody = html_body
        mail.Attachments.Add(str(src_path))
        olMSG = 3
        msg_path = src_path.parent / "Weekly_HC_Email.msg"
        if msg_path.exists():
            ts = time.strftime("%Y%m%d_%H%M%S")
            msg_path = src_path.parent / f"Weekly_HC_Email_{ts}.msg"
        mail.SaveAs(str(msg_path), olMSG)
        msg_or_eml_path = msg_path
        log(f"[OK] MSG 邮件已保存：{msg_path}")
        try:
            to_addr = (recipient_email or "yezhehu@amazon.com").replace(",", ";")
            mail.To = to_addr
            mail.Send()
            log(f"[OK] 邮件已自动发送到：{to_addr}")
        except Exception as send_error:
            log(f"[WARN] 邮件发送失败：{send_error}")
            log(f"[INFO] MSG文件已保存，可手动发送：{msg_path}")
    except Exception as e:
        from email.mime.multipart import MIMEMultipart
        from email.mime.text import MIMEText
        from email.header import Header
        from email.utils import formatdate
        eml_path = src_path.parent / "Weekly_HC_Email.eml"
        if eml_path.exists():
            ts = time.strftime("%Y%m%d_%H%M%S")
            eml_path = src_path.parent / f"Weekly_HC_Email_{ts}.eml"
        msg = MIMEMultipart('alternative')
        msg["Subject"] = Header(email_subject, "utf-8")
        msg["Date"] = formatdate(localtime=True)
        msg.attach(MIMEText(email_filled, "plain", "utf-8"))
        msg.attach(MIMEText(html_body, "html", "utf-8"))
        with open(eml_path, "wb") as f:
            f.write(msg.as_bytes())
        msg_or_eml_path = eml_path
        log(f"[OK] EML 邮件已保存：{eml_path}（未安装/未配置 Outlook 或 pywin32）")

    print("\n===== 邮件正文预览（整数化，含日期）=====\n")
    print(email_filled)
    print("\n主题：", email_subject)

    return saved_xlsx, saved_docx, msg_or_eml_path

# ------------------ HC_Extract（历史 Weekly HC 批量抽取 + 最新并入 + 参数化异常分析） ------------------

HC_FILE_PATTERN = re.compile(r"Weekly HC tracking[_\s-]?(\d{4})", re.IGNORECASE)

# 表头来源（读取文本作为列名；若空则用地址回退）
HEADER_COL = "C"
HEADER_ROWS = list(range(8, 28)) + list(range(123, 133))  # 20 + 10 = 30
HEADER_ADDRS = [f"{HEADER_COL}{r}" for r in HEADER_ROWS]

# 三个数据抽取计划（均产出 30 个位置）
PLAN = {
    "HC Summary_Free": [("K", 8, 27), ("K", 123, 132)],                 # 20 + 10
    "HC Summary_Paid": [("K", 8, 37)],                                  # 30
    "Req Summary":     [("G", 7, 25), ("EMPTY",), ("G", 116, 122), ("EMPTY",), ("G", 123, 124)],  # 19+1+7+1+2
}

def mmdd_to_current_year_date(mmdd: str) -> Optional[date]:
    """将 'MMDD' 转为本年日期（非闰年的 0229 自动夹到当月最后一天）。"""
    if not mmdd or len(mmdd) != 4 or not mmdd.isdigit():
        return None
    y = datetime.now().year
    m = int(mmdd[:2]); d = int(mmdd[2:])
    last_day = monthrange(y, m)[1] if 1 <= m <= 12 else 31
    d = max(1, min(d, last_day))
    try:
        return date(y, m, d)
    except Exception:
        return None

def _get_cell_value(ws, col_letter: str, row: int):
    """安全取值：不存在返回 None。"""
    try:
        col_idx = column_index_from_string(col_letter)
        return ws.cell(row=row, column=col_idx).value
    except Exception:
        return None

def _build_headers_from_free(ws) -> List[str]:
    """从 HC Summary_Free 的 C列指定行读取文本作为列名；为空则用地址回退；并确保唯一。"""
    raw_labels = []
    for r, addr in zip(HEADER_ROWS, HEADER_ADDRS):
        v = _get_cell_value(ws, HEADER_COL, r)
        label = str(v).strip() if v is not None else addr
        if label == "":
            label = addr
        raw_labels.append(label)
    seen = {}
    unique_labels = []
    for lab in raw_labels:
        if lab not in seen:
            seen[lab] = 0
            unique_labels.append(lab)
        else:
            seen[lab] += 1
            unique_labels.append(f"{lab}#{seen[lab]}")
    return unique_labels

def _extract_30(ws, plan_item) -> List:
    """按 plan_item 取 30 个位置的值；'EMPTY' 位置填 None。"""
    out: List = []
    for item in plan_item:
        if item[0] == "EMPTY":
            out.append(None)
            continue
        col, a, b = item
        step = 1 if b >= a else -1
        for r in range(a, b + step, step):
            out.append(_get_cell_value(ws, col, r))
    if len(out) > 30:
        out = out[:30]
    elif len(out) < 30:
        out.extend([None] * (30 - len(out)))
    return out

def _find_weekly_files(folder: Path) -> List[Tuple[Path, str]]:
    """查找形如 'Weekly HC tracking_MMDD' 的 xlsx/xlsm 文件（忽略 ~$ 临时文件），返回 [(path, mmdd)]。"""
    results: List[Tuple[Path, str]] = []
    for p in folder.iterdir():
        if not p.is_file():
            continue
        if p.name.startswith("~$"):
            continue
        if p.suffix.lower() not in (".xlsx", ".xlsm"):
            continue
        m = HC_FILE_PATTERN.search(p.stem)
        if m:
            results.append((p, m.group(1)))
    results.sort(key=lambda x: int(x[1]))  # 按 MMDD 升序
    return results

def generate_summary_text(abn_df: pd.DataFrame, ana_map: Dict, latest_date) -> str:
    """生成汇总的自然语言描述"""
    total_abnormal = len(abn_df) if abn_df is not None and not abn_df.empty else 0
    
    summary = f"Analysis Report for {latest_date}:\n\n"
    
    if total_abnormal == 0:
        summary += "All metrics are within normal ranges. No significant anomalies detected."
    else:
        summary += f"Detected {total_abnormal} abnormal metrics requiring attention:\n\n"
        
        # 按工作表分组统计
        if abn_df is not None and not abn_df.empty:
            for sheet_name, group in abn_df.groupby('Sheet'):
                count = len(group)
                summary += f"• {sheet_name}: {count} abnormal metric(s)\n"
    
    summary += "\nRecommendations:\n"
    if total_abnormal > 0:
        summary += "• Review highlighted metrics for potential data quality issues\n"
        summary += "• Investigate underlying business drivers for significant deviations\n"
        summary += "• Consider adjusting forecasts if anomalies represent new trends"
    else:
        summary += "• Continue monitoring trends for early detection of changes\n"
        summary += "• Current performance is stable and within expected ranges"
    
    return summary

def export_abnormal_list_pdf(abn_df: pd.DataFrame, out_dir: Path, latest_date, log: callable,
                             chart_pngs: Optional[List[Path]] = None, ana_map: Optional[Dict] = None) -> Optional[Path]:
    """把 3 张图表 + abnormal list 渲染为一个 PDF（图表在前，列表在后）。"""
    try:
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image
        from reportlab.lib import colors
        from reportlab.lib.styles import getSampleStyleSheet

        pdf_path = Path(out_dir) / f"HC_Abnormal_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
        doc = SimpleDocTemplate(
            str(pdf_path),
            pagesize=landscape(A4),
            leftMargin=18, rightMargin=18, topMargin=18, bottomMargin=18
        )
        styles = getSampleStyleSheet()
        elems = []

        # 标题
        title_dt = str(latest_date)
        elems.append(Paragraph(f"Weekly HC Charts & Abnormal List — {title_dt}", styles["Title"]))
        elems.append(Spacer(1, 10))
        
        # 添加汇总自然语言描述
        summary_text = generate_summary_text(abn_df, ana_map if 'ana_map' in locals() else {}, latest_date)
        elems.append(Paragraph("Executive Summary", styles["Heading1"]))
        elems.append(Paragraph(summary_text, styles["Normal"]))
        elems.append(Spacer(1, 15))

        # 先放图表
        if chart_pngs:
            for png in chart_pngs:
                try:
                    im = Image(str(png))
                    # 宽度撑满页面内容区，高度按比例
                    im._restrictSize(doc.width, doc.height - 100)
                    elems.append(im)
                    elems.append(Spacer(1, 12))
                except Exception as e:
                    log(f"[WARN] 无法加入图表到 PDF：{png} — {e}")
        else:
            elems.append(Paragraph("No chart images available.", styles["Normal"]))
            elems.append(Spacer(1, 12))

        # 再放 abnormal list
        elems.append(Paragraph("Abnormal List", styles["Heading1"]))
        elems.append(Spacer(1, 6))
        if abn_df is None or abn_df.empty:
            elems.append(Paragraph("No abnormal items.", styles["Normal"]))
        else:
            for sheet_name, g in abn_df.groupby("Sheet"):
                elems.append(Paragraph(f"Sheet: {sheet_name}", styles["Heading2"]))
                show_cols = ["Metric", "Actual", "Predicted", "Residual", "Z", "Sigma", "N_train", "IF_outlier"]
                header    = ["Metric", "Actual", "Predicted", "Residual", "Z", "Sigma", "N_train", "IF"]
                data = [header] + [[("" if pd.isna(row.get(c)) else str(row.get(c))) for c in show_cols]
                                   for _, row in g.iterrows()]
                from reportlab.platypus import Table
                tbl = Table(data, repeatRows=1)
                tbl.setStyle(TableStyle([
                    ("BACKGROUND", (0,0), (-1,0), colors.lightgrey),
                    ("FONTNAME",   (0,0), (-1,0), "Helvetica-Bold"),
                    ("ALIGN",      (1,1), (-1,-1), "RIGHT"),
                    ("VALIGN",     (0,0), (-1,-1), "MIDDLE"),
                    ("GRID",       (0,0), (-1,-1), 0.25, colors.grey),
                    ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.whitesmoke, colors.lightyellow]),
                ]))
                elems.append(tbl)
                elems.append(Spacer(1, 10))

        doc.build(elems)
        log(f"[OK] PDF 已生成：{pdf_path}")
        return pdf_path

    except Exception as e:
        log(f"[WARN] 无法生成 PDF（未安装 reportlab 或其他错误）：{e}")
        return None

def generate_hc_extract(hist_folder: str, out_dir: str, log: callable,
                        latest_path: Optional[str] = None,
                        params: Optional[dict] = None) -> Optional[Path]:
    """
    历史 Weekly HC 抽取 + 并入“本次新生成”的最新去宏版 + sklearn 回归预测 & 异常检测（参数化）
      - 来源：hist_folder 下 'Weekly HC tracking_MMDD' 的 .xlsx/.xlsm  + （可选）latest_path
      - 表头：HC Summary_Free!C8–C27, C123–C132 的文本（空回退地址，重复加#序号）
      - 值：依 PLAN 从 3 个表各取 30 个位置（Free:K, Paid:K, Req:G），全为纯值/文本
      - 左两列：MMDD（写为本年日期单元格）与 Sheet
      - 输出：out_dir/HC_Extract_YYYYMMDD_HHMMSS.xlsx
      - 新增工作表：
         * abnormal list            — 最新日期异常项清单
         * Analysis - <sheet>       — 每个 sheet 30 指标的预测/残差/Z分数
         * Abnormal_Charts          — 三张“Actual vs Predicted（最新）”对比图
    """
    # ---- 读取参数（带默认值）----
    params = params or {}
    poly_degree     = max(1, min(5, int(params.get("poly_degree", 2))))
    z_thresh        = float(params.get("z_thresh", 3.0))
    min_train       = int(params.get("min_train", 5))
    use_iforest     = bool(params.get("use_iforest", True))
    if_min_train    = int(params.get("if_min_train", 20))
    if_contam_raw   = params.get("if_contamination", "auto")
    model_name      = str(params.get("model", "RidgeCV")).strip()

    # ---- 历史目录校验 ----
    folder = Path(hist_folder) if hist_folder else None
    if (folder is None) or (not folder.exists()) or (not folder.is_dir()):
        log("[WARN] Historical Weekly HC Report 文件夹无效，已跳过 HC_Extract。")
        return None

    # ---- 组装文件列表：历史 + 最新（若提供）----
    hist_files = _find_weekly_files(folder)  # [(path, mmdd)]
    mmdd_to_path = {mmdd: path for path, mmdd in hist_files}

    if latest_path:
        lp = Path(latest_path)
        if lp.exists() and lp.is_file():
            m = HC_FILE_PATTERN.search(lp.stem)
            if m:
                mmdd_latest = m.group(1)
                mmdd_to_path[mmdd_latest] = lp  # 覆盖同日历史文件
                log(f"[HC_Extract] 已并入本次新生成文件：{lp.name}")
            else:
                log(f"[WARN] latest_path 不符合命名规则，未并入：{lp}")
        else:
            log(f"[WARN] latest_path 不存在或不可读：{latest_path}")

    files = [(p, k) for k, p in mmdd_to_path.items()]
    files.sort(key=lambda x: int(x[1]))  # 按 MMDD 升序
    if not files:
        log("[WARN] 未在历史目录找到 'Weekly HC tracking_MMDD' 文件，已跳过 HC_Extract。")
        return None

    from openpyxl import load_workbook
    all_rows: List[List] = []
    header_labels_global: Optional[List[str]] = None

    # ---- 抽取数据 ----
    for path, mmdd in files:
        try:
            wb = load_workbook(path, data_only=True, read_only=True)
        except Exception as e:
            log(f"[WARN] 打开失败（已跳过）：{path.name} — {e}")
            continue
        try:
            if header_labels_global is None and "HC Summary_Free" in wb.sheetnames:
                header_labels_global = _build_headers_from_free(wb["HC Summary_Free"])
            mmdd_date = mmdd_to_current_year_date(mmdd)
            for sheet_name, plan_item in PLAN.items():
                if sheet_name in wb.sheetnames:
                    ws = wb[sheet_name]
                    vals30 = _extract_30(ws, plan_item)
                else:
                    vals30 = [None] * 30
                all_rows.append([mmdd_date, sheet_name] + vals30)
        finally:
            wb.close()

    if header_labels_global is None:
        header_labels_global = HEADER_ADDRS[:]

    columns = ["MMDD", "Sheet"] + header_labels_global
    df = pd.DataFrame(all_rows, columns=columns)

    # ---- 写出基础 Extract（含最新数据）----
    out_path = Path(out_dir) / f"HC_Extract_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        # Base data
        df.to_excel(writer, index=False, sheet_name="Extracted")
        ws = writer.sheets["Extracted"]
        from openpyxl.styles import numbers, Font
        from openpyxl.utils import get_column_letter
        rows_count = len(df) + 1
        for r in range(2, rows_count + 1):
            ws.cell(row=r, column=1).number_format = numbers.FORMAT_DATE_YYYYMMDD2
        ws.freeze_panes = "C2"
        ws.auto_filter.ref = ws.dimensions
        for c in range(1, len(columns) + 1):
            ws.cell(row=1, column=c).font = Font(bold=True)
        for col_idx, col_name in enumerate(columns, start=1):
            col_values = [str(col_name)] + ["" if pd.isna(v) else str(v) for v in df.iloc[:, col_idx - 1].tolist()]
            width = min(max(10, max(len(s) for s in col_values) + 2), 50)
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        # ---- sklearn 回归预测 & 异常检测（逐 Sheet / 逐指标）----
        try:
            import numpy as np
            from sklearn.pipeline import make_pipeline
            from sklearn.preprocessing import PolynomialFeatures
            from sklearn.linear_model import RidgeCV, HuberRegressor, TheilSenRegressor, LinearRegression
            from sklearn.ensemble import IsolationForest

            from openpyxl.chart import BarChart, Reference
            from openpyxl.chart.axis import ChartLines
            from openpyxl.chart.label import DataLabelList

            # 解析 IF contamination
            contamination = "auto"
            if isinstance(if_contam_raw, str) and if_contam_raw.strip().lower() != "auto":
                try:
                    contamination = float(if_contam_raw)
                except:
                    contamination = "auto"
            elif isinstance(if_contam_raw, (int, float)):
                contamination = float(if_contam_raw)

            latest_date = df["MMDD"].max()

            # === 关键：初始化 abn_df，避免 NameError；以及缓存各 sheet 的分析表用于 PNG ===
            abn_df = pd.DataFrame(columns=["MMDD", "Sheet", "Metric", "Actual", "Predicted",
                                           "Residual", "Sigma", "Z", "IsAbnormal", "N_train", "IF_outlier"])
            abnormal_all: List[pd.DataFrame] = []
            ana_map: Dict[str, pd.DataFrame] = {}

            # 模型工厂
            def build_model():
                base = None
                if model_name.lower() == "huber":
                    base = HuberRegressor()
                elif model_name.lower() in ("theilsen", "theil-sen", "theil"):
                    base = TheilSenRegressor(random_state=42)
                elif model_name.lower() in ("linear", "ols"):
                    base = LinearRegression()
                else:
                    base = RidgeCV(alphas=np.logspace(-3, 3, 13))
                return make_pipeline(PolynomialFeatures(degree=poly_degree, include_bias=False), base)

            # 逐 sheet 训练 + 预测 + 分析页
            for sheet in PLAN.keys():
                sub = df[df["Sheet"] == sheet].sort_values("MMDD")
                if sub.empty:
                    ana_map[sheet] = pd.DataFrame(columns=[
                        "Metric", "Actual", "Predicted", "Residual", "Sigma", "Z", "IsAbnormal", "N_train", "IF_outlier"
                    ])
                    continue

                latest_row = sub[sub["MMDD"] == latest_date]
                if latest_row.empty:
                    ana_map[sheet] = pd.DataFrame(columns=[
                        "Metric", "Actual", "Predicted", "Residual", "Sigma", "Z", "IsAbnormal", "N_train", "IF_outlier"
                    ])
                    continue
                latest_row = latest_row.iloc[0]

                analysis_rows = []
                for metric in header_labels_global:
                    series = sub[["MMDD", metric]].dropna(subset=[metric]).sort_values("MMDD")
                    series_hist = series[series["MMDD"] < latest_date]
                    if series_hist.shape[0] < min_train or pd.isna(latest_row[metric]):
                        analysis_rows.append({
                            "Metric": metric, "Actual": latest_row.get(metric, np.nan),
                            "Predicted": np.nan, "Residual": np.nan, "Sigma": np.nan,
                            "Z": np.nan, "IsAbnormal": "", "N_train": series_hist.shape[0],
                            "IF_outlier": ""
                        })
                        continue

                    y_train = series_hist[metric].astype(float).values
                    X_train = np.arange(len(y_train)).reshape(-1, 1)

                    model = build_model()
                    model.fit(X_train, y_train)
                    y_pred_train = model.predict(X_train)
                    resid_train = y_train - y_pred_train

                    std = float(np.std(resid_train, ddof=1)) if len(resid_train) > 1 else 0.0
                    mad = float(np.median(np.abs(resid_train - np.median(resid_train)))) if len(
                        resid_train) > 0 else 0.0
                    sigma = max(std, 1.4826 * mad, 1e-6)

                    X_latest = np.array([[len(y_train)]])
                    y_pred = float(model.predict(X_latest)[0])
                    y_act = float(latest_row[metric])
                    resid = y_act - y_pred
                    z = resid / sigma if sigma > 0 else np.nan

                    if_flag = ""
                    if use_iforest and len(y_train) >= if_min_train:
                        try:
                            iso = IsolationForest(random_state=42, contamination=contamination)
                            iso.fit(y_train.reshape(-1, 1))
                            pred_if = int(iso.predict(np.array([[y_act]]))[0])  # 1 正常，-1 异常
                            if_flag = ("Abnormal" if pred_if == -1 else "")
                        except Exception:
                            if_flag = ""

                    is_abn = (abs(z) > z_thresh) or (if_flag == "Abnormal")

                    analysis_rows.append({
                        "Metric": metric,
                        "Actual": y_act,
                        "Predicted": y_pred,
                        "Residual": resid,
                        "Sigma": sigma,
                        "Z": z,
                        "IsAbnormal": "Abnormal" if is_abn else "",
                        "N_train": len(y_train),
                        "IF_outlier": if_flag
                    })

                ana_df = pd.DataFrame(analysis_rows)
                ana_map[sheet] = ana_df  # 缓存一份，后面画 PDF 图要用
                sheet_name = f"Analysis - {sheet}"
                ana_df.to_excel(writer, index=False, sheet_name=sheet_name)

                if not ana_df.empty:
                    abn = ana_df[ana_df["IsAbnormal"] == "Abnormal"].copy()
                    if not abn.empty:
                        abn.insert(0, "Sheet", sheet)
                        abn.insert(0, "MMDD", latest_date)
                        abnormal_all.append(abn)

            # abnormal list（这里统一定义 abn_df，保证后续可用）
            if abnormal_all:
                abn_df = pd.concat(abnormal_all, ignore_index=True)
            abn_df.to_excel(writer, index=False, sheet_name="abnormal list")

            # ---- Excel 图表（竖向柱状图）：最新 Actual vs Predicted（每个 Sheet 各一张）----
            chart_ws = writer.book.create_sheet("Abnormal_Charts")
            anchor_cells = ["A1", "A30", "A59"]  # 3 张图上下分布

            for i, sheet in enumerate(PLAN.keys()):
                ana_name = f"Analysis - {sheet}"
                if ana_name not in writer.book.sheetnames:
                    continue
                ws_ana = writer.book[ana_name]
                max_row = ws_ana.max_row
                if max_row < 2:
                    continue

                cats = Reference(ws_ana, min_col=1, min_row=2, max_row=max_row)  # Metric
                data_actual = Reference(ws_ana, min_col=2, min_row=1, max_row=max_row)  # 含表头
                data_pred = Reference(ws_ana, min_col=3, min_row=1, max_row=max_row)  # 含表头

                chart = BarChart()  # 竖向柱状
                chart.grouping = "clustered"
                chart.title = f"Latest Actual vs Predicted — {sheet}"
                chart.add_data(data_actual, titles_from_data=True)
                chart.add_data(data_pred, titles_from_data=True)
                chart.set_categories(cats)

                # 轴标题 & 网格
                chart.x_axis.title = "Metrics (30 categories)"  # 类目在底部
                chart.y_axis.title = "Value"
                chart.y_axis.majorGridlines = ChartLines()

                # 保留图例（默认显示）
                chart.style = 10
                chart.width = 45
                chart.height = 22
                try:
                    chart.x_axis.tickLblSkip = 1  # 尽量展示所有类目
                except Exception:
                    pass

                # 仅显示数值标签
                for s in chart.series:
                    s.dLbls = DataLabelList()
                    s.dLbls.showVal = True
                    s.dLbls.showSerName = False
                    s.dLbls.showCatName = False
                    s.dLbls.showLegendKey = False

                chart_ws.add_chart(chart, anchor_cells[i])

            # ---- 生成 PNG（用于 PDF 的“图在前”）——直接用 ana_map，避免从 writer 读回 ----
            chart_pngs: List[Path] = []

            def _save_sheet_chart_png(ana_df_sheet: pd.DataFrame, sheet: str, out_dir: Path) -> Optional[Path]:
                try:
                    import matplotlib
                    matplotlib.use("Agg")  # 无界面后端
                    import matplotlib.pyplot as plt
                    import numpy as np

                    dfp = ana_df_sheet[["Metric", "Actual", "Predicted"]].dropna(subset=["Actual", "Predicted"])
                    if dfp.empty:
                        return None

                    labels = dfp["Metric"].astype(str).tolist()
                    actual = dfp["Actual"].astype(float).values
                    pred = dfp["Predicted"].astype(float).values

                    n = len(labels)
                    x = np.arange(n)
                    width = 0.38

                    fig, ax = plt.subplots(figsize=(18, 6))  # 宽一些容纳 30 个类目
                    r1 = ax.bar(x - width / 2, actual, width, label="Actual")
                    r2 = ax.bar(x + width / 2, pred, width, label="Predicted")

                    # 只在柱上显示数值
                    def _annotate(bars):
                        for b in bars:
                            h = b.get_height()
                            ax.annotate(f"{h:.0f}" if abs(h) >= 1000 else f"{h:.2f}",
                                        xy=(b.get_x() + b.get_width() / 2, h),
                                        xytext=(0, 3),
                                        textcoords="offset points",
                                        ha="center", va="bottom", fontsize=8)

                    _annotate(r1);
                    _annotate(r2)

                    ax.set_title(f"Latest Actual vs Predicted — {sheet}")
                    ax.set_xlabel("Metrics (30 categories)")
                    ax.set_ylabel("Value")
                    ax.legend(loc="upper right")
                    ax.grid(True, axis="y", alpha=0.25)
                    ax.set_xticks(x)
                    ax.set_xticklabels(labels, rotation=60, ha="right", fontsize=8)
                    fig.tight_layout()

                    png_path = Path(
                        out_dir) / f"Chart_{sheet.replace(' ', '_')}_{datetime.now().strftime('%H%M%S')}.png"
                    fig.savefig(png_path, dpi=200)
                    plt.close(fig)
                    return png_path
                except Exception as e:
                    log(f"[WARN] 生成 {sheet} 图表 PNG 失败：{e}")
                    return None

            for sheet in PLAN.keys():
                if sheet in ana_map and not ana_map[sheet].empty:
                    png = _save_sheet_chart_png(ana_map[sheet], sheet, Path(out_dir))
                    if png:
                        chart_pngs.append(png)

            # === 生成 PDF：图表在前，abnormal list 在后 ===
            _ = export_abnormal_list_pdf(abn_df, Path(out_dir), latest_date, log, chart_pngs=chart_pngs, ana_map=ana_map)
            log(f"[OK] sklearn 回归与异常检测已完成，见工作簿：{out_path.name}")

        except Exception as e:
            log(f"[WARN] 回归/异常检测未执行（可能未安装 scikit-learn 或发生错误）：{e}")

    return out_path
# ------------------ pipeline + GUI ------------------


def run_pipeline(folder1: str, template_path: str, mmdd: str,
                 inputs: Dict[str, str], log: callable) -> Tuple[bool, str, Optional[str]]:
    """按 MMDD 在 folder1 查找 Asia/USIN rosters 与 BIS，导出数据到 template 同目录。
    mapping 相关已移除。
    """
    try:
        asia_roster = find_file_by_pattern(folder1, prefix="Roster raw data_Asia_", mmdd=mmdd, exts=(".csv",))  # type: ignore[name-defined]
        usin_roster = find_file_by_pattern(folder1, prefix="Roster raw data_USIN_", mmdd=mmdd, exts=(".csv",))  # type: ignore[name-defined]
        bis_file    = find_file_by_pattern(folder1, prefix="Asia_GS_BIS_Report_", mmdd=mmdd, exts=(".xlsx", ".xls"))  # type: ignore[name-defined]

        if not asia_roster:
            return False, f"Asia roster not found in folder for MMDD={mmdd}.", None
        if not usin_roster:
            return False, f"USIN roster not found in folder for MMDD={mmdd}.", None
        if not bis_file:
            return False, f"Asia BIS file not found in folder for MMDD={mmdd}.", None
        if not template_path or not os.path.isfile(template_path):
            return False, "Core workbook path is invalid.", None

        log(f"Found Asia roster: {asia_roster}")
        log(f"Found USIN roster: {usin_roster}")
        log(f"Found Asia BIS: {bis_file}")

        asia_df = pd.read_csv(asia_roster, dtype=str, encoding="utf-8-sig")
        usin_df = pd.read_csv(usin_roster, dtype=str, encoding="utf-8-sig")

        out_dir = os.path.dirname(os.path.abspath(template_path))
        out_data = export_data_only(asia_df, usin_df, bis_file, mmdd, out_dir, inputs, log)  # type: ignore[name-defined]
        return True, "Done (data-only)", out_data

    except Exception as e:
        return False, str(e), None

# ---------------------- GUI ----------------------

DEFAULT_APP_TITLE = "BIS Weekly Assistant"

class MergedGUI:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title(self._get_app_title())
        self._apply_style()
        self.root.minsize(1000, 720)
        
        import tkinter.font as tkfont
        tkfont.nametofont("TkDefaultFont").configure(family="Segoe UI", size=10)
        tkfont.nametofont("TkTextFont").configure(family="Consolas", size=10)

        mon = _this_monday()
        default_mmdd = _fmt_mmdd(mon)

        # shared log
        self.log_box: Optional[tk.Text] = None

        # Step1 state
        self.changes_df: Optional[pd.DataFrame] = None
        self.out_change_path: Optional[str] = None

        # ---- Step1 UI ----
        self._build_step1_ui(root, mon, default_mmdd)

        # ---- Step2 UI (无 Folder1、Mapping、MMDD) ----
        self._build_step2_ui(root)
        ttk.Separator(root, orient="horizontal").grid(row=2, column=0, columnspan=6, sticky="ew", padx=6)


        # ---- Log ----
        self._build_log(root)

        for i in range(6):
            root.grid_columnconfigure(i, weight=1)
            root.grid_rowconfigure(3, weight=1)


    def _apply_style(self):
        from tkinter import ttk
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")   # 兼容性最好的浅色主题
        except Exception:
            pass
        BG = "#F7F9FC"               # 柔和浅灰蓝背景
        self.root.configure(bg=BG)
        # 让 ttk 控件也用同一背景
        style.configure(".", background=BG)
        style.configure("TLabel", background=BG)
        style.configure("TLabelframe", background=BG)
        style.configure("TLabelframe.Label", background=BG, font=("Segoe UI", 10, "bold"))
        style.configure("TCheckbutton", background=BG)
        
    # ---------------------- UI: Step1 ----------------------
    def _build_step1_ui(self, root: tk.Tk, mon, default_mmdd: str):
        lf = ttk.LabelFrame(root, text="Step 1 · Weekly HC Changes → Drafts → Send", padding=(8,6))
        lf.grid(row=0, column=0, columnspan=6, sticky="we", padx=6, pady=(8,6))

        tk.Label(lf, text=f"This Monday: {mon:%Y-%m-%d}").grid(row=0, column=0, columnspan=6, sticky="w", pady=(2,6))

        tk.Label(lf, text="MMDD (this week):").grid(row=1, column=0, sticky="e")
        self.mmdd_var = tk.StringVar(value=default_mmdd)
        tk.Entry(lf, textvariable=self.mmdd_var, width=10).grid(row=1, column=1, sticky="w")

        tk.Label(lf, text="BIS + Rosters Folder:").grid(row=2, column=0, sticky="e")
        self.folder_var = tk.StringVar()
        tk.Entry(lf, textvariable=self.folder_var, width=60).grid(row=2, column=1, columnspan=4, sticky="we")
        tk.Button(lf, text="Browse", command=self.pick_folder).grid(row=2, column=5, sticky="w")

        tk.Label(lf, text="Weekly HC tracking (last week):").grid(row=3, column=0, sticky="e")
        self.weekly_hc_var = tk.StringVar()
        tk.Entry(lf, textvariable=self.weekly_hc_var, width=60).grid(row=3, column=1, columnspan=4, sticky="we")
        tk.Button(lf, text="Pick file", command=self.pick_weekly_hc).grid(row=3, column=5, sticky="w")

        tk.Label(lf, text="Output folder:").grid(row=4, column=0, sticky="e")
        self.out_var = tk.StringVar()
        tk.Entry(lf, textvariable=self.out_var, width=60).grid(row=4, column=1, columnspan=4, sticky="we")
        tk.Button(lf, text="Browse", command=self.pick_out).grid(row=4, column=5, sticky="w")

        self.auto_open_var  = tk.BooleanVar(value=False)
        self.to_outlook_var = tk.BooleanVar(value=True)
        self.clear_ice_var  = tk.BooleanVar(value=True)
        tk.Checkbutton(lf, text="Auto-open files", variable=self.auto_open_var).grid(row=5, column=1, sticky="w")
        tk.Checkbutton(lf, text="Create Outlook drafts (recommended)", variable=self.to_outlook_var).grid(row=5, column=2, sticky="w")
        tk.Checkbutton(lf, text="Clear existing drafts in 'iceMachineEmails'", variable=self.clear_ice_var).grid(row=5, column=3, sticky="w")

        tk.Button(lf, text="Step 1: Build Changes (Changed vs LW Weekly HC)", command=self.step1_build).grid(row=6, column=0, pady=(6,2), sticky="w")
        tk.Button(lf, text="Step 2: Generate Email Drafts", command=self.step1_generate).grid(row=6, column=1, pady=(6,2), sticky="w")
        tk.Button(lf, text="Step 3: Send via Outlook", command=self.step1_send).grid(row=6, column=2, pady=(6,2), sticky="w")
        #tk.Button(lf, text="Quit", command=self.root.quit).grid(row=6, column=5, pady=(6,2), sticky="e")
        lf.grid_columnconfigure(1, weight=1)
        lf.grid_columnconfigure(2, weight=1)
        lf.grid_columnconfigure(3, weight=1)
        lf.grid_columnconfigure(4, weight=1)


    # ---------------------- UI: Step2 （精简版） ----------------------
    def _build_step2_ui(self, root: tk.Tk):
        lf = ttk.LabelFrame(root, text="Step 2 · Data Pipeline, Macro-free copy & HC_Extract", padding=(8,6))
        lf.grid(row=1, column=0, columnspan=6, sticky="we", padx=6, pady=(0,6))

        # 只保留核心输入（默认复用 Step1 的 mmdd & folder）
        tk.Label(lf, text="Core workbook (only to choose output folder)").grid(row=0, column=0, sticky="e")
        self.template_var = tk.StringVar()
        tk.Entry(lf, textvariable=self.template_var, width=60).grid(row=0, column=1, columnspan=3, sticky="we")
        tk.Button(lf, text="Browse", command=self.pick_template).grid(row=0, column=4, sticky="w")

        tk.Label(lf, text="Historical Weekly HC Report (folder):").grid(row=1, column=0, sticky="e")
        self.hist_var = tk.StringVar()
        tk.Entry(lf, textvariable=self.hist_var, width=60).grid(row=1, column=1, columnspan=3, sticky="we")
        tk.Button(lf, text="Browse", command=self.pick_hist).grid(row=1, column=4, sticky="w")

        tk.Label(lf, text="Recipient email:").grid(row=2, column=0, sticky="e")
        self.email_var = tk.StringVar()
        tk.Entry(lf, textvariable=self.email_var, width=40).grid(row=2, column=1, columnspan=3, sticky="we")

        # 参数区（保留不变）
        frm = ttk.LabelFrame(lf, text="Trend Prediction & Anomaly Analysis", padding=(6,4))
        frm.grid(row=3, column=0, columnspan=6, sticky="we", padx=2, pady=(6, 4))

        tk.Label(frm, text="Model:").grid(row=0, column=0, sticky="e")
        self.model_var = tk.StringVar(value="RidgeCV")
        ttk.Combobox(frm, textvariable=self.model_var, values=["RidgeCV", "Huber", "TheilSen", "Linear"],
                     width=12, state="readonly").grid(row=0, column=1, sticky="w", padx=(0,12))

        tk.Label(frm, text="Degree:").grid(row=0, column=2, sticky="e")
        self.degree_var = tk.IntVar(value=2)
        ttk.Combobox(frm, textvariable=self.degree_var, values=[1,2,3,4,5,6],
                     width=6, state="readonly").grid(row=0, column=3, sticky="w", padx=(0,12))

        tk.Label(frm, text="Min train:").grid(row=0, column=4, sticky="e")
        self.min_hist_var = tk.IntVar(value=5)
        tk.Entry(frm, textvariable=self.min_hist_var, width=6).grid(row=0, column=5, sticky="w", padx=(0,12))

        tk.Label(frm, text="Z-threshold:").grid(row=0, column=6, sticky="e")
        self.z_var = tk.StringVar(value="3.0")
        tk.Entry(frm, textvariable=self.z_var, width=6).grid(row=0, column=7, sticky="w")

        self.use_if_var = tk.IntVar(value=1)
        tk.Checkbutton(frm, text="Use IsolationForest", variable=self.use_if_var).grid(row=1, column=0, columnspan=2, sticky="w", pady=(4,0))

        tk.Label(frm, text="IF min train:").grid(row=1, column=2, sticky="e")
        self.if_min_var = tk.IntVar(value=10)
        tk.Entry(frm, textvariable=self.if_min_var, width=6).grid(row=1, column=3, sticky="w", padx=(0,12))

        tk.Label(frm, text="IF contamination:").grid(row=1, column=4, sticky="e")
        self.if_contam_var = tk.StringVar(value="auto")
        tk.Entry(frm, textvariable=self.if_contam_var, width=10).grid(row=1, column=5, sticky="w")

        # Actions
        tk.Button(lf, text="Run", width=12, command=self.on_run).grid(row=4, column=0, pady=(10, 6))
        tk.Button(lf, text="Parameter Instruction", width=18, command=self.open_parameter_setting).grid(row=4, column=1, pady=(10, 6), sticky="w")
        tk.Button(lf, text="Quit", width=12, command=self.root.quit).grid(row=4, column=2, pady=(10, 6), sticky="w")
        lf.grid_columnconfigure(1, weight=1)
        lf.grid_columnconfigure(2, weight=1)
        lf.grid_columnconfigure(3, weight=1)


    # ---------------------- Log box ----------------------
    def _build_log(self, root: tk.Tk):
        from tkinter import ttk
        lf = ttk.LabelFrame(root, text="Log", padding=(6,6))
        lf.grid(row=3, column=0, columnspan=6, sticky="nsew", padx=6, pady=(0,8))
    
        self.log_box = tk.Text(
            lf, height=14, width=130, wrap="none",
            bg="#0f172a", fg="#e5e7eb", insertbackground="#e5e7eb",  # 深色背景，浅色字
            font=("Consolas", 10)
        )
        ys = ttk.Scrollbar(lf, orient="vertical", command=self.log_box.yview)
        xs = ttk.Scrollbar(lf, orient="horizontal", command=self.log_box.xview)
        self.log_box.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
    
        self.log_box.grid(row=0, column=0, sticky="nsew", padx=2, pady=2)
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
    
        lf.grid_columnconfigure(0, weight=1)
        lf.grid_rowconfigure(0, weight=1)
    
        # 彩色标签（INFO/WARN/ERR/OK）
        self.log_box.tag_config("INFO", foreground="#9cdcfe")
        self.log_box.tag_config("WARN", foreground="#ddb400")
        self.log_box.tag_config("ERR",  foreground="#ff6b6b")
        self.log_box.tag_config("OK",   foreground="#5bd682")


    # ---------------------- logging + pickers ----------------------
    def log(self, msg: str):
        if not self.log_box:
            return
        text = str(msg)
        if text.startswith("[WARN]") or "[WARN]" in text:
            tag = "WARN"
        elif "FAILED" in text or text.startswith("[ERR]") or "Error:" in text:
            tag = "ERR"
        elif text.startswith("[Auto-open]") or text.startswith("[Help]") or "Success" in text:
            tag = "OK"
        else:
            tag = "INFO"
        self.log_box.insert(tk.END, text + "\n", tag)
        self.log_box.see(tk.END)
        self.root.update_idletasks()


    def pick_folder(self):
        d = filedialog.askdirectory(title="Select Folder that contains BIS + Rosters reports")
        if d:
            self.folder_var.set(d)

    def pick_weekly_hc(self):
        f = filedialog.askopenfilename(title="Pick last week's Weekly HC tracking", filetypes=[("Excel files", "*.xlsx *.xls")])
        if f:
            self.weekly_hc_var.set(f)

    def pick_out(self):
        d = filedialog.askdirectory(title="Select Output folder")
        if d:
            self.out_var.set(d)

    def pick_template(self):
        f = filedialog.askopenfilename(title="Select Core Workbook (Excel)", filetypes=[("Excel", "*.xlsm"), ("All", "*.*")])
        if f:
            self.template_var.set(f)

    def pick_hist(self):
        d = filedialog.askdirectory(title="Select folder of Historical Weekly HC Reports (Weekly HC tracking_MMDD)")
        if d:
            self.hist_var.set(d)

    # ---------------------- Step1 handlers ----------------------
    def step1_build(self):
        mmdd   = self.mmdd_var.get().strip()
        folder = self.folder_var.get().strip()
        outdir = self.out_var.get().strip() or folder
        weekly = self.weekly_hc_var.get().strip()

        if not (mmdd and folder and weekly):
            self.log("[Step1] Please set MMDD, Folder and Weekly HC file.")
            return

        try:
            changes_df, hint, asia_roster_path, bis_source_path = build_changed_vs_weekly_hc(folder, mmdd, weekly)  # type: ignore[name-defined]
        except Exception as e:
            self.log(f"[Step1] Build failed: {e}")
            return

        self.changes_df = changes_df

        if changes_df.empty:
            self.log("[Step1] No 'Changed vs LW Weekly HC' rows found.")
            return

        out_name = f"Asia L1 Changed_vs_LWWeeklyHC_{mmdd}.xlsx"
        out_path = os.path.join(outdir, out_name)
        try:
            save_xlsx(out_path, changes_df, "Changed vs LW Weekly HC")  # type: ignore[name-defined]
            self.out_change_path_change = out_path
            self.log(f"[Step1] Changes saved: {out_path}")
            self.log(f"[Step1] Rows: {len(changes_df)}")
        except Exception as e:
            self.log(f"[Step1] Failed to save changes: {e}")
            return

        # Prefill Step 2 and enable it
        #self.mmdd2_var.set(mmdd)
        self.folder1_var.set(folder)
        self._set_step2_enabled(True)

        try:
            if hint == "AA_MAY_BE_NOT_FILLED":
                self.log("[Step1] Warning: 本周 BIS/overlay 的 AA（第27列）读到空值比例较高；请确认已在 Excel 计算并保存。")
        except Exception:
            pass

        if self.auto_open_var.get() and self.out_change_path and os.path.isfile(self.out_change_path_change):
              self.open_in_file(self.out_change_path_change)

    def step1_generate(self):
        if self.changes_df is None or self.changes_df.empty:
            self.log("[Step1] No changes to generate emails. Please run Step 1 first.")
            return

        outdir = self.out_var.get().strip() or self.folder_var.get().strip() or os.getcwd()
        mmdd   = self.mmdd_var.get().strip()
        drafts_dir = os.path.join(outdir, f"Email_Drafts_{mmdd}")
        os.makedirs(drafts_dir, exist_ok=True)

        if self.to_outlook_var.get():
            outlook, ns = _get_outlook(self.log)  # type: ignore[name-defined]
            if outlook:
                _, sub = _ensure_drafts_subfolder(ns, OUTLOOK_DRAFT_SUBFOLDER)  # type: ignore[name-defined]
                if self.clear_ice_var.get():
                    if _clear_folder(sub):  # type: ignore[name-defined]
                        self.log(f"[Step2] Cleared Drafts > {OUTLOOK_DRAFT_SUBFOLDER}.")
                    else:
                        self.log(f"[Step2] Failed to clear Drafts > {OUTLOOK_DRAFT_SUBFOLDER}.")

        created = 0
        for team, df_group in self.changes_df.groupby("Layer 1 team_updated_TW"):
            to_emails, names = owners_for_team(team)  # type: ignore[name-defined]
            names_line = " and ".join([n for n in names if n]) if names else "team owner"
            html_body  = build_email_html(team, names_line, df_group)  # type: ignore[name-defined]

            safe_team = "".join(ch if ch.isalnum() or ch in (" ","-","_") else "_" for ch in str(team))
            html_path = os.path.join(drafts_dir, f"{safe_team}.html")
            with open(html_path, "w", encoding="utf-8") as f:
                f.write(html_body)
            _ = save_eml(drafts_dir, f"{safe_team}.eml", to_emails, EMAIL_SUBJECT, html_body)  # type: ignore[name-defined]

            if self.to_outlook_var.get():
                ok = create_outlook_draft(  # type: ignore[name-defined]
                    to_list=to_emails,
                    subject=EMAIL_SUBJECT,  # type: ignore[name-defined]
                    html_body=html_body,
                    attach_path=self.out_change_path,
                    subfolder_name=OUTLOOK_DRAFT_SUBFOLDER,  # type: ignore[name-defined]
                    log=self.log
                )
                self.log(f"[Step2] Outlook draft for team '{team}': {'OK' if ok else 'FAILED'}; To={to_emails or ['(unset)']}")
                if ok:
                    created += 1

        self.log(f"[Step2] Generated drafts: {created} (Outlook) | local files in: {drafts_dir}")
        if self.auto_open_var.get():
            self.open_in_folder(drafts_dir)

    def step1_send(self):
        try:
            ok = send_all_drafts_in_subfolder(OUTLOOK_DRAFT_SUBFOLDER, log=self.log)  # type: ignore[name-defined]
        except Exception as e:
            ok = False
            self.log(f"[Step3] Error: {e}")
        if not ok:
            self.log("[Step3] Outlook not available or send failed. You can open .eml drafts and send manually.")

    # ---------------------- Step2 handler ----------------------
    def pick_folder1(self):
        d = filedialog.askdirectory(title="Select Folder that contains Rosters + BIS reports")
        if d:
            self.folder1_var.set(d)

    def pick_mapping(self):
        f = filedialog.askopenfilename(title="Select Mapping file (Excel)", filetypes=[("Excel", "*.xlsx *.xls"), ("All", "*.*")])
        if f:
            self.mapping_var.set(f)

    def pick_template(self):
        f = filedialog.askopenfilename(title="Select Core Workbook (Excel)", filetypes=[("Excel", "*.xlsm"), ("All", "*.*")])
        if f:
            self.template_var.set(f)

    def pick_hist(self):
        d = filedialog.askdirectory(title="Select folder of Historical Weekly HC Reports (Weekly HC tracking_MMDD)")
        if d:
            self.hist_var.set(d)

    def open_parameter_setting(self):
        import webbrowser
        webbrowser.open("https://quip-amazon.com/J0HZAs03Kazq/Parameter-Setting")
    def on_run(self):
        # 直接使用 Step1 的 mmdd & folder
        mmdd = self.mmdd_var.get().strip()
        folder1 = self.folder_var.get().strip()
        template = self.template_var.get().strip()
        hist_dir = self.hist_var.get().strip()
        try:
            inputs = get_rule_inputs()  # type: ignore[name-defined]
        except Exception:
            inputs = {}

        if not (mmdd and folder1 and template):
            messagebox.showwarning(self._get_app_title(), "Please fill in Step1.MMDD、Step1.Folder、以及 Step2.Core workbook path.")
            return

        self.log(f"[Step2] Running with MMDD={mmdd}; Folder1={folder1}")
        ok, msg, out = run_pipeline(folder1, template, mmdd, inputs, self.log)
        if ok:
            # 1) 去宏版 xlsx
            xlsx_copy = None
            try:
                xlsx_copy = save_macro_free_copy_of_core(template, mmdd, self.log)  # type: ignore[name-defined]
            except Exception as e:
                self.log(f"[WARN] Failed to save macro-free copy: {e}")

            # 2) 生成衍生物
            gen_paths = (None, None, None)
            if xlsx_copy and os.path.isfile(xlsx_copy):
                try:
                    gen_paths = generate_outputs_from_src(  # type: ignore[name-defined]
                        Path(xlsx_copy),
                        self.log,
                        recipient_email=self.email_var.get().strip()
                    )
                except Exception as e:
                    self.log(f"[WARN] generate_outputs_from_src failed: {e}")
            else:
                self.log("[INFO] 未生成去宏版 xlsx，跳过邮件/文档生成。")

            # 3) HC_Extract（可选）
            hc_extract_path = None
            if hist_dir:
                core_dir = os.path.dirname(os.path.abspath(template))
                analysis_params = {
                    "poly_degree": int(self.degree_var.get()),
                    "z_thresh": float(self.z_var.get()),
                    "min_train": int(self.min_hist_var.get()),
                    "use_iforest": bool(self.use_if_var.get()),
                    "if_min_train": int(self.if_min_var.get()),
                    "if_contamination": self.if_contam_var.get().strip(),
                    "model": self.model_var.get().strip(),
                }
                try:
                    hc_extract_path = generate_hc_extract(  # type: ignore[name-defined]
                        hist_dir, core_dir, self.log, latest_path=xlsx_copy, params=analysis_params
                    )
                except Exception as e:
                    self.log(f"[WARN] generate_hc_extract failed: {e}")
            else:
                self.log("[INFO] 未选择 Historical Weekly HC Report 文件夹，跳过 HC_Extract。")

            info_lines = [f"Success! Saved data-only: {out}"]
            if xlsx_copy: info_lines.append(f"Macro-free copy: {xlsx_copy}")
            if gen_paths and len(gen_paths) >= 1 and gen_paths[0]: info_lines.append(f"Email Extract: {gen_paths[0]}")
            if gen_paths and len(gen_paths) >= 2 and gen_paths[1]: info_lines.append(f"Word: {gen_paths[1]}")
            if gen_paths and len(gen_paths) >= 3 and gen_paths[2]: info_lines.append(f"Email file: {gen_paths[2]}")
            if 'hc_extract_path' in locals() and hc_extract_path: info_lines.append(f"HC_Extract: {hc_extract_path}")
            messagebox.showinfo(self._get_app_title(), "".join(info_lines))
        else:
            messagebox.showerror(self._get_app_title(), f"Failed: {msg}")

    # ---------------------- open helpers with logging ----------------------

    def open_in_file(self, path: str):
        import re, subprocess, sys
        # 1) 清理尾巴，比如 " (rows: 40)"
        p = str(path).strip().strip('"').strip("'")
        p = re.sub(r"\s*\(rows:\s*\d+\)\s*$", "", p, flags=re.I)
        p = os.path.normpath(p)
    
        try:
            if os.name == "nt":
                try:
                    os.startfile(p)  # type: ignore[attr-defined]
                except Exception:
                    # Windows 兜底：用 cmd /c start
                    subprocess.Popen(["cmd", "/c", "start", "", p], shell=True)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", p])
            else:
                subprocess.Popen(["xdg-open", p])
            self.log(f"[Auto-open] Opened: {p}")
        except Exception as e:
            self.log(f"[Auto-open] Failed to open {p}: {e}")

    def open_in_folder(self, path: str):
        try:
            if os.name == "nt":
                os.startfile(os.path.abspath(path))  # type: ignore
            elif sys.platform == "darwin":
                import subprocess; subprocess.Popen(["open", path])
            else:
                import subprocess; subprocess.Popen(["xdg-open", path])
            self.log(f"[Auto-open] Opened folder: {path}")
        except Exception as e:
            self.log(f"[Auto-open] Failed to open folder {path}: {e}")

    # ---------------------- misc ----------------------
    @staticmethod
    def _get_app_title() -> str:
        try:
            return APP_TITLE  # type: ignore[name-defined]
        except Exception:
            return DEFAULT_APP_TITLE


# ---------------------- main ----------------------
if __name__ == "__main__":
    root = tk.Tk()
    app = MergedGUI(root)
    root.mainloop()
