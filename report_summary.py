from datetime import date, datetime, timezone, timedelta
import csv
import io
import json
import os
import random
import re
import time

import dataframe_image as dfi
import gspread
import pandas as pd
import requests
from google.oauth2.service_account import Credentials
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from telethon.sessions import StringSession
from telethon.sync import TelegramClient

SPREADSHEET_ID = os.environ.get("SPREADSHEET_ID") or "1PmMSqfeBWhYJe5dMv3PrLOFKc2YmLYP8BdCvf9FyZX4"
MAIN_GROUP_ID = int(os.environ.get("NOTIFY_GROUP_ID") or "-1001853372580")

VALID_TEAMS = [f"CHA-T0{i}" for i in range(1, 8)]

TEAM_LEADERS = {
    "CHA-T01": "An Vanny",
    "CHA-T02": "Thoeung Chanthan",
    "CHA-T03": "Au Chhaira",
    "CHA-T04": "Chhorn Kim Chheang",
    "CHA-T05": "Mut Chanthy",
    "CHA-T06": "Rit Borin",
    "CHA-T07": "Sam Sophal",
}

NO_BONG_TEAMS = {"CHA-T05", "CHA-T06"}   # Mut Chanthy, Rit Borin អាយុប្រហែលគ្នា → មិនហៅ "បង"


def _bong(team):
    """"បង " (មានដកឃ្លា) ឬទទេ សម្រាប់ Leader ដែលមិនហៅបង"""
    return "" if team in NO_BONG_TEAMS else "បង "


# សារជូនដំណឹងប្រជុំ (កែអត្ថបទនៅទីនេះ) — ផ្ញើដោយ Run workflow ហើយវាយ meeting ក្នុងប្រអប់ announce
MEETING_NOTICE = ("Dear all bong Team leader and staff OM tomorrow have meeting with Vice chief on 08:00AM. "
                  "So please join Google meet bong @Vanny9 @Chanthan_team2 @Au_chhaira @CHHORN_KIMCHHEANG  "
                  "@Mutchanthy @Borin_Team06 @GISCHA_SAMSOPHAL")

TEAM_TELEGRAM_MENTIONS = {
    "CHA-T01": "@an_vanny9",
    "CHA-T02": "@Chanthan_team2",
    "CHA-T03": "@Au_chhaira",
    "CHA-T04": "@CHHORN_KIMCHHEANG",
    "CHA-T05": "@Mutchanthy",
    "CHA-T06": "@Borin_Team06",
    "CHA-T07": "@GIS_CHA_TEAMLEADER7",
}

def get_start_date(today):
    """ថ្ងៃច័ន្ទដំបូងនៃខែ តាមច្បាប់ "ថ្ងៃព្រហស្បតិ៍": សប្តាហ៍ (ច័ន្ទ–អាទិត្យ) ជារបស់ខែដែលមានថ្ងៃព្រហស្បតិ៍នៃសប្តាហ៍នោះ។
    ឧ. 30/11–6/12/2026 = សប្តាហ៍ទី 1 ខែធ្នូ។ START_DATE (env) ប្រើបានបើចង់បង្ខំ។"""
    override = (os.environ.get("START_DATE") or "").strip()
    if override:
        return datetime.strptime(override, "%Y-%m-%d").date()

    def month_start(y, m):
        d = date(y, m, 1)
        first_thu = d + timedelta(days=(3 - d.weekday()) % 7)
        return first_thu - timedelta(days=3)

    start = month_start(today.year, today.month)
    if today < start:
        y, m = (today.year - 1, 12) if today.month == 1 else (today.year, today.month - 1)
        start = month_start(y, m)
    else:
        ny, nm = (today.year + 1, 1) if today.month == 12 else (today.year, today.month + 1)
        nxt = month_start(ny, nm)
        if today >= nxt:          # ថ្ងៃចុងខែដែលសប្តាហ៍នោះជារបស់ខែក្រោយ
            start = nxt
    return start


def get_report_month(today):
    """លេខខែរបស់របាយការណ៍ (M11, M12…) = ខែនៃថ្ងៃព្រហស្បតិ៍ក្នុងសប្តាហ៍ទី 1"""
    return (get_start_date(today) + timedelta(days=3)).month

DEFAULT_WEEKS = 4
# Task ដែលមិនទាន់មាន Chat ID ក្នុង Sheet៖ ប្រើក្រុមរបស់ Task ផ្សេង ឬ Main Group បណ្តោះអាសន្ន
TASK_CHAT_OVERRIDE = {"B11": [-1003729578688]}   # B11 មាន 2 Chat ID ក្នុង Sheet → ប្រើតែមួយនេះ
TASK_SAME_GROUP_AS = {"E4": "B11"}
TASK_TO_MAIN_GROUP = ["E1", "B16"]
# Tab ក្នុង Sheet ដែលមិនទាន់មានក្នុង "Team chat IDs" (ត្រួតពិនិត្យថាមានការងារ Team ឬអត់)
UNMAPPED_TASK_TABS = ["B8", "B16", "C7", "C8", "C10", "E1", "E2", "E3", "E4", "E5", "E9", "E13", "E15"]
TASK_WEEKS = {"A2": 3}
REMINDER_THRESHOLD = 50    # Weekly reminder if team progress is below 50%
WARNING_THRESHOLD = 80     # Warning letter if team progress is below 80% for 3 consecutive weeks
WARNING_STATE_FILE = os.environ.get("WARNING_STATE_FILE", "weekly_warning_state.json")

COMMON_CAPTION_STYLE = {
    "selector": "caption",
    "props": [
        ("caption-side", "top"),
        ("font-size", "22px"),
        ("font-weight", "normal"),
        ("text-align", "center"),
        ("background-color", "#27AE60"),
        ("color", "black"),
        ("padding", "10px"),
        ("border", "1px solid black"),
        ("font-family", "serif"),
    ],
}


def task_weeks(task_code):
    return TASK_WEEKS.get(str(task_code).strip().upper(), DEFAULT_WEEKS)


def get_current_week(today):
    return (today - get_start_date(today)).days // 7 + 1


def normalize_team(name):
    match = re.search(r"(\d+)\s*$", str(name).strip())
    return f"CHA-T{int(match.group(1)):02d}" if match else None


_RAW_CSV = {}  # cache អត្ថបទ CSV ដើម្បីកុំទាញ Sheet ធំ (A2 មាន ~50,000 ជួរ) ពីរដង


def fetch_csv(sheet_name_or_gid, spreadsheet_id=None, _h0=False):
    url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id or SPREADSHEET_ID}/gviz/tq?tqx=out:csv&sheet={sheet_name_or_gid}" + ("&headers=0" if _h0 else "")
    headers = {"User-Agent": "Mozilla/5.0"}
    res = None
    # Sheet ធំ (A2 ~50,000 ជួរ) ត្រូវការពេលលើស 15 វិនាទី → timeout វែង + ព្យាយាមម្តងទៀត
    for attempt in range(1, 4):
        try:
            res = requests.get(url, headers=headers, timeout=120)
            if res.status_code == 200:
                break
            print(f"⚠️ Sheet '{sheet_name_or_gid}' HTTP {res.status_code} (attempt {attempt}/3)")
        except requests.RequestException as e:
            print(f"⚠️ Request failed for sheet '{sheet_name_or_gid}' (attempt {attempt}/3): {e}")
            res = None
        time.sleep(3 * attempt)
    if res is None:
        return None
    if res.status_code == 200:
        res.encoding = "utf-8"
        if not spreadsheet_id:
            _RAW_CSV[str(sheet_name_or_gid)] = res.text

    if res.status_code == 200:
        lines = res.text.splitlines()
        header_row_idx = 0
        header_keywords = {"site name", "team", "sheet", "chatid", "no", "no."}

        for idx, line in enumerate(lines[:15]):
            cells = [c.strip().strip('"').lower() for c in line.split(",")]
            if any(cell in header_keywords for cell in cells):
                header_row_idx = idx
                break

        try:
            df = pd.read_csv(io.StringIO(res.text), skiprows=header_row_idx, dtype=str).dropna(how="all")
        except (pd.errors.EmptyDataError, pd.errors.ParserError) as e:
            print(f"⚠️ Could not parse sheet '{sheet_name_or_gid}': {e}")
            return None

        df.columns = df.columns.astype(str).str.strip()
        # Google ពេលខ្លះបញ្ចូលជួរទិន្នន័យទី១-៣ ចូលក្នុងក្បាលតារាង (ឧ. "Team CHA-T02 CHA-T06") → អានម្តងទៀតដោយ headers=0
        if not _h0 and any(str(c).startswith(("Team ", "Site name ")) for c in df.columns):
            print(f"ℹ️ Sheet '{sheet_name_or_gid}': ក្បាលតារាងច្រឡំ → អានម្តងទៀត (headers=0)")
            return fetch_csv(sheet_name_or_gid, spreadsheet_id, _h0=True)

        rename_dict = {}
        for col in df.columns:
            c_lower = col.lower().strip()
            if "site name" in c_lower:
                rename_dict[col] = "Site name"
            elif c_lower in ["no", "no."]:
                rename_dict[col] = "No."
            elif c_lower == "team":
                rename_dict[col] = "Team"
            elif "group task" in c_lower:
                rename_dict[col] = "Group task"
            elif "result" in c_lower:
                rename_dict[col] = "Result"
            elif "serial" in c_lower:
                rename_dict[col] = "Serial"
            elif c_lower in ("name staff", "staff name", "staff"):
                rename_dict[col] = "Name staff"

        if rename_dict:
            df = df.rename(columns=rename_dict)

        if df.columns.duplicated().any():
            dup_cols = df.columns[df.columns.duplicated()].unique().tolist()
            print(f"⚠️ Duplicate columns found and removed: {dup_cols}")
            df = df.loc[:, ~df.columns.duplicated()]

        return df

    print(f"⚠️ Failed to fetch sheet '{sheet_name_or_gid}': HTTP {res.status_code}")
    return None


def get_task_title_from_sheet(sheet_name_or_gid):
    cached = _RAW_CSV.get(str(sheet_name_or_gid))
    if cached is not None:
        lines = cached.splitlines()
        if lines:
            first_line = lines[0].replace('"', "").strip()
            first_cell = first_line.split(",")[0].strip()
            if first_cell and not first_cell.isdigit():
                return first_cell
        return f"Task {sheet_name_or_gid}"

    url = f"https://docs.google.com/spreadsheets/d/{SPREADSHEET_ID}/gviz/tq?tqx=out:csv&sheet={sheet_name_or_gid}"
    headers = {"User-Agent": "Mozilla/5.0"}
    try:
        res = requests.get(url, headers=headers, timeout=120)
    except requests.RequestException as e:
        print(f"⚠️ Request failed for title lookup '{sheet_name_or_gid}': {e}")
        return f"Task {sheet_name_or_gid}"

    if res.status_code == 200:
        res.encoding = "utf-8"
        lines = res.text.splitlines()
        if lines:
            first_line = lines[0].replace('"', "").strip()
            first_cell = first_line.split(",")[0].strip()
            if first_cell and not first_cell.isdigit():
                return first_cell

    return f"Task {sheet_name_or_gid}"


def style_detail_table(df, title):
    styler = df.style.set_caption(title).set_table_styles([
        COMMON_CAPTION_STYLE,
        {"selector": "th", "props": [("background-color", "#369388"), ("color", "black"), ("font-weight", "bold"), ("text-align", "center"), ("border", "1px solid black"), ("padding", "6px")]},
        {"selector": "td", "props": [("text-align", "center"), ("border", "1px solid black"), ("padding", "5px")]},
    ])
    return styler


def style_pending_table(df, title):
    """តារាងការងារមិនទាន់ធ្វើ: ជួរពណ៌ខៀវស្រាលតាមគំរូ"""
    styler = style_detail_table(df, title)
    styler = styler.set_table_styles(
        [{"selector": "td", "props": [("background-color", "#BDD7EE"), ("white-space", "nowrap")]}], overwrite=False)
    # Remark / Last date record វែង → កាត់ជួរចុះបន្ទាត់ កុំឱ្យរូបទទឹងពេក (Telegram បង្រួមអក្សរតូច)
    long_cols = [c for c in df.columns if str(c).strip() in ("Remark", "Last date record")]
    if long_cols:
        styler = styler.set_properties(subset=long_cols, **{
            "white-space": "normal !important", "word-break": "break-word", "max-width": "260px", "min-width": "120px"})
    return styler


def build_task_summary_df(df_all):
    """តារាងសង្ខេបតាមធីម (Target Site / Approved / Not Approved / % / Remain) — ជួរទី 0 = សរុប (ក្រហម)"""
    d = df_all.copy()
    d["Team"] = d["Team"].astype(str).str.strip()
    res = d["Result"].fillna("").astype(str).str.replace(r"[\s_-]+", " ", regex=True).str.strip().str.casefold() if "Result" in d.columns else pd.Series([""] * len(d), index=d.index)
    rows, T = [], [0, 0, 0]
    for team in VALID_TEAMS:
        m = d["Team"] == team
        n = int(m.sum())
        if not n:
            continue
        ap = int((res[m] == "approved").sum())
        na = int((res[m] == "not approved").sum())
        rows.append([len(rows) + 1, team, n, ap, na, f"{round(ap * 100 / n)}%", n - ap, ""])
        T[0] += n; T[1] += ap; T[2] += na
    total = ["", "", T[0], T[1], T[2], f"{round(T[1] * 100 / T[0]) if T[0] else 0}%", T[0] - T[1], ""]
    cols = pd.MultiIndex.from_tuples([("", "No"), ("", "Team"), ("", "Target Site"), ("Result", "Approved"),
                                      ("Result", "Not Approved"), ("", "%"), ("", "Remain"), ("", "Remark")])
    return pd.DataFrame([total] + rows, columns=cols)


GEN_TAB = os.environ.get("GEN_TAB", "Generator")   # Tab ម៉ាស៊ីន + សម្ភារៈ (Team, Site, Vendor, Model, Serial, Power …) + allteam ជួរ F:I (Serial, Site, Team, Vendor_Model)
GEN_COLS = [("", "Team", "ធីម"), ("", "Site name", "ឈ្មោះសាយ"), ("", "Vendor", "ឈ្មោះម៉ាស៊ីន"), ("", "Model", "ម៉ូឌែលម៉ាស៊ីន"),
            ("", "Serial", "ស៊េរីលេខម៉ាស៊ីន"), ("", "Power (KVA)", "KVR"), ("", "Fuel type", "ប្រភេទឥន្ធនៈ"),
            ("", "Total Time run", "ម៉ោងសរុប"),
            ("Case A1/B1", "Change Oil (litre)", "ប្តូរប្រេងបាត"), ("Case A1/B1", "Clean Air filter (time)", "សំអាតម្រងខ្យល់"),
            ("Case A1/B1", "Clean generator (time)", "សំអាតម៉ាស៊ីន"), ("Case A1/B1", "Fabric (kg)", "ក្រណាត់"), ("Case A1/B1", "Soap (kg)", "សាប៊ូ"),
            ("Case A2/B2", "Change Oil filter (pcs)", "ប្តូរម្រងប្រេងបាត"), ("Case A2/B2", "Change Fuel filter (pcs)", "ប្តូរម្រងប្រេងឥន្ធនៈ"),
            ("Case A2/B2", "Change Carbon brush", "ប្តូរដុំផ្សែងម៉ាស៊ីន"),
            ("Case A3/B3", "Change Air filter (pcs)", "ប្តូរម្រងខ្យល់"), ("Case A3/B3", "Coolant (lit)", "ប្តូរទឹកត្រជាក់"),
            ("Other", "Gasoline/Diesel running test (Lit)", "ប្រេងសាំង/ម៉ាស៊ូត សម្រាប់តេសម៉ាស៊ីន")]
GEN_YELLOW = {"Change Oil (litre)", "Change Oil filter (pcs)", "Change Fuel filter (pcs)", "Change Carbon brush", "Change Air filter (pcs)", "Coolant (lit)"}
_GEN_CACHE = {}


def _gen_sources():
    """(Generator ទាំងអស់ {serial: [19 ជួរ]}, allteam F:I {serial: (site, team, vendor, model)}) — អានជួរដើម មិនពឹងលើក្បាលតារាង"""
    if "src" in _GEN_CACHE:
        return _GEN_CACHE["src"]
    gen, alt = {}, {}
    try:
        _RAW_CSV.pop(GEN_TAB, None)
        fetch_csv(GEN_TAB, _h0=True)          # headers=0 → ទទួលគ្រប់ជួរតាមលំដាប់ដើម (ក្បាលតារាងច្រើនជួរ/Merge)
        _raw = _RAW_CSV.get(GEN_TAB, "")
        for row in csv.reader(io.StringIO(_raw)):
            row = [c.strip() for c in row] + [""] * 19
            if row[0].upper().startswith("CHA") and row[4]:
                gen[row[4].upper()] = row[:19]
        print(f"[gen] tab '{GEN_TAB}': raw={len(_raw)} chars, machines={len(gen)}")
        if not gen and _raw:
            print("[gen] ជួរដំបូង:", _raw.splitlines()[:4])
    except Exception as e:
        print(f"⚠️ Generator tab: {e}")
    try:
        fetch_csv("allteam")
        for row in csv.reader(io.StringIO(_RAW_CSV.get("allteam", ""))):
            row = [c.strip() for c in row] + [""] * 9
            ser, site, team, vm = row[5], row[6], row[7], row[8]
            if ser and team.startswith("CHA-T") and not vm.lower().startswith("don"):
                ven, _, mod = vm.partition("_")
                alt[ser.upper()] = (site, team, ven, mod)
    except Exception as e:
        print(f"⚠️ allteam F:I: {e}")
    _GEN_CACHE["src"] = (gen, alt)
    return gen, alt


def style_generator_table(df_team, title, df_all=None):
    """តារាង A2 តាមគំរូសម្ភារៈម៉ាស៊ីន។ ផ្សំ Tab Generator + allteam F:I ដើម្បីចាប់ម៉ាស៊ីនគ្រប់ (រួមទាំងដែលមិនមានក្នុង Generator)។ None បើគ្មានទិន្នន័យ"""
    gen, alt = _gen_sources()
    sercol = next((c for c in df_team.columns if "Q'ty" in str(c)), None)
    if (not gen and not alt) or sercol is None:
        return None
    cols = [c for _, c, _k in GEN_COLS]
    team_code = str(df_team["Team"].iloc[0]).strip()
    team_us = team_code.replace("-", "_")
    rows, seen = [], set()
    for _, r in df_team.iterrows():
        ser = str(r[sercol]).strip()
        k = ser.upper()
        seen.add(k)
        g = gen.get(k)
        if g is None:                     # រកតាមឈ្មោះ Site បើ Serial មិនត្រូវ
            g = next((x for x in gen.values() if x[1].upper() == str(r.get("Site name", "")).strip().upper() and x[0].upper() == team_us.upper()), None)
        a = alt.get(k)
        vals = list(g[:19]) if g else [team_us, r.get("Site name", ""), (a[2] if a else ""), (a[3] if a else ""), ser] + [""] * 14
        vals[0], vals[1], vals[4] = team_us, r.get("Site name", "") or vals[1], ser
        rows.append(vals)
    if df_all is not None and sercol in df_all.columns:
        seen |= set(df_all[sercol].astype(str).str.strip().str.upper())   # ម៉ាស៊ីនដែល A2 ចាត់ឱ្យធីមផ្សេងរួចហើយ
    for k, g in gen.items():          # ម៉ាស៊ីនក្នុង Generator ដែលមិនមានក្នុង A2 (ធីមដូចគ្នា)
        if k not in seen and g[0].upper() == team_us.upper():
            rows.append(list(g[:19]))
    print(f"[gen] {team_code}: rows={len(rows)}, matched-in-Generator={sum(1 for x in rows if x[7] != '' or x[8] != '')}")
    out = pd.DataFrame(rows, columns=cols).fillna("")
    for c in cols:
        out[c] = out[c].map(lambda v: "" if str(v).strip().lower() in ("nan", "none", "0", "0.0") else v)
        if c not in ("Serial", "Site name"):
            out[c] = out[c].map(lambda v: (f"{float(v):g}" if str(v).replace(".", "", 1).isdigit() else v))
    kh = pd.DataFrame([[k for _, _c, k in GEN_COLS]], columns=cols)
    out = pd.concat([kh, out], ignore_index=True)
    out.columns = pd.MultiIndex.from_tuples([(grp, c) for grp, c, _k in GEN_COLS])

    def hl(data):
        st = pd.DataFrame("", index=data.index, columns=data.columns)
        st.iloc[0, :] = "background-color:#92D050;font-weight:bold;text-align:center"
        for (grp, c) in data.columns:
            if c in GEN_YELLOW:
                st.loc[data[(grp, c)].astype(str).str.strip() != "", (grp, c)] = "background-color:#FFFF00"
        st.loc[st.index[0], :] = "background-color:#92D050;font-weight:bold;text-align:center"
        return st
    sty = out.style.apply(hl, axis=None).set_caption(title).set_table_styles([
        COMMON_CAPTION_STYLE,
        {"selector": "th", "props": [("background-color", "#369388"), ("color", "white"), ("border", "1px solid black"), ("text-align", "center"), ("font-size", "11px")]},
        {"selector": "td", "props": [("border", "1px solid black"), ("padding", "4px 6px"), ("font-size", "12px"), ("text-align", "center")]},
        {"selector": "", "props": [("border-collapse", "collapse")]}])
    return sty


def style_task_summary(df, title):
    styler = df.style.set_caption(title).set_table_styles([
        COMMON_CAPTION_STYLE,
        {"selector": "th", "props": [("background-color", "#369388"), ("color", "black"), ("font-weight", "normal"), ("text-align", "center"), ("border", "1px solid black"), ("padding", "6px")]},
        {"selector": "td", "props": [("text-align", "center"), ("border", "1px solid black"), ("padding", "5px")]},
    ])
    def apply_row_styles(row):
        if row.name == 0:
            return ["color: red; font-style: italic; font-weight: bold;" for _ in row]
        styles = [""] * len(row)
        styles[5] = "background-color: #A2D9CE; font-weight: bold; font-style: italic;"
        return styles
    return styler.apply(apply_row_styles, axis=1)


def build_pending_list_text(df_single_team, team, task_title, show_serial=False):
    if "Site name" not in df_single_team.columns:
        return None
    has_serial = "Serial" in df_single_team.columns

    lines_data = []
    for _, row in df_single_team.iterrows():
        site = str(row.get("Site name", "")).strip()
        if not site:
            continue
        serial = ""
        if show_serial:
            # Sheet A2 មិនមានជួរ "Serial" ទេ: លេខ Serial ស្ថិតក្នុងជួរ "Q'ty task/Local task"
            serial = str(row.get("Serial", "") if has_serial else row.get("Q'ty task/Local task", "")).strip()
            if serial.endswith(".0"):
                serial = serial[:-2]
        if serial and serial.lower() not in ("nan", "none", "#n/a", "n/a"):
            lines_data.append(f"{team} {site} - {serial}")
        else:
            lines_data.append(f"{team} {site}")

    if not lines_data:
        return None
    return "\n".join(lines_data)


def load_team_chat_ids_from_mapping(mapping):
    """ទាញយក Chat ID ផ្ទាល់ខ្លួនរបស់ Team នីមួយៗ (Column A & B ពី Tab Team chat IDs)"""
    chats = {}
    if mapping is None or not {"Column A", "Column B"}.issubset(mapping.columns):
        return chats

    for _, row in mapping.dropna(subset=["Column A", "Column B"]).iterrows():
        team_raw = str(row["Column A"]).strip()
        team = normalize_team(team_raw)
        if team not in VALID_TEAMS:
            continue
        try:
            chats[team] = int(float(str(row["Column B"]).strip()))
        except (ValueError, TypeError):
            continue
    return chats


def split_sites_into_weeks(team_df, task_code):
    weeks_count = task_weeks(task_code)
    sites = team_df.copy()
    sites["_site_sort"] = sites["Site name"].fillna("").astype(str).str.strip().str.casefold()
    sites = sites[sites["_site_sort"] != ""].sort_values("_site_sort", kind="stable")
    sites = sites.drop(columns=["_site_sort"]).reset_index(drop=True)

    quotient, remainder = divmod(len(sites), weeks_count)
    result = {}
    start = 0
    for week in range(1, weeks_count + 1):
        size = quotient + (1 if week <= remainder else 0)
        result[week] = sites.iloc[start:start + size].copy()
        start += size
    return result


def approved_count(df):
    if df.empty or "Result" not in df:
        return 0
    return int(df["Result"].fillna("").astype(str).str.strip().str.casefold().eq("approved").sum())


def load_warning_state():
    try:
        with open(WARNING_STATE_FILE, encoding="utf-8") as handle:
            state = json.load(handle)
        return state if isinstance(state, dict) else {}
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return {}


def save_warning_state(state):
    temp_path = WARNING_STATE_FILE + ".tmp"
    with open(temp_path, "w", encoding="utf-8") as handle:
        json.dump(state, handle, ensure_ascii=False, indent=2)
    os.replace(temp_path, WARNING_STATE_FILE)


def pct(result, target):
    """ភាគរយ បង្គត់ធម្មតា (12.5 → 13) មិនមែន round() របស់ Python (12.5 → 12)"""
    return int(result * 100 / target + 0.5) if target else 0


def plan_weeks(store, week, total, cum, weeks_count, hist=None):
    """Target សប្តាហ៍: ចែកការងារដែលនៅសល់ (Total − អ្វីដែលធ្វើរួចមុនសប្តាហ៍នេះ) ស្មើៗលើសប្តាហ៍ដែលនៅសល់ (សល់ទុកសប្តាហ៍មុនៗ)
       Result សប្តាហ៍ = ចំនួន Approved កើនឡើងក្នុងសប្តាហ៍នេះ (មិនកាត់ត្រឹម Target — លើស > 100% បាន ហើយលើសនោះកាត់បន្ថយ Target សប្តាហ៍បន្ទាប់)
       store = {"b1":..,"t1":..,"b2":..} ត្រូវរក្សាក្នុង state ដើម្បីដឹងតម្លៃចាប់ផ្ដើមសប្តាហ៍។ ត្រឡប់ {week: (target, result)}"""
    plan = {}
    if hist and week > 1 and any(f"b{k}" not in store for k in range(1, week + 1)):
        # ដំណើរការដំបូង (ពាក់កណ្ដាលខែ) → សង់ប្រវត្តិសប្តាហ៍មុនៗពីការគណនាចាស់ (Result ពេញ Target សប្តាហ៍មុនមុន)
        for k in list(store):   # លុបតម្លៃចាស់/ខូច (ដូចជា Target សប្តាហ៍បច្ចុប្បន្ន) មុនសង់ឡើងវិញ
            store.pop(k, None)
        acc = 0
        for k in range(1, week):
            t, r = hist.get(k, (0, 0))
            store[f"b{k}"], store[f"t{k}"] = acc, t
            acc += r
        store[f"b{week}"] = acc
    for w in range(1, week + 1):
        if f"b{w}" not in store:
            if w == 1:
                store["b1"] = 0
            elif w == week:
                store[f"b{w}"] = cum   # ការរត់ដំបូងនៃសប្តាហ៍ថ្មី (ថ្ងៃច័ន្ទ) → កត់ចំនួន Approved ជាចំណុចចាប់ផ្ដើមសប្តាហ៍
            else:
                continue
        base = store[f"b{w}"]
        if f"t{w}" not in store or w == week:   # សប្តាហ៍បច្ចុប្បន្ន គណនាឡើងវិញរាល់ដង (ដើម្បីតាម Total ថ្មី)
            left = weeks_count - w + 1
            rem = max(total - base, 0)
            if left <= 0:
                store[f"t{w}"] = 0
            else:
                q, r = divmod(rem, left)
                store[f"t{w}"] = q + (1 if r else 0)
        nxt = store.get(f"b{w+1}") if w < week else None
        end = nxt if nxt is not None else cum
        plan[w] = (store[f"t{w}"], max(end - base, 0))
    return plan


def weekly_team_table(items, month=None, week_only=None):
    """តារាងងាយយល់: Task | Total Target | Done | Remaining | Week Target | Week Result | %"""
    w = min(max(int(week_only or 1), 1), DEFAULT_WEEKS)
    cm = f"Total Target M{month}" if month else "Total Target"
    rows, sT, sD, sW, sR = [], 0, 0, 0, 0
    for index, item in enumerate(items, start=1):
        tot, cum = int(item.get("Total", 0) or 0), int(item.get("Cum", 0) or 0)
        t, r = (item.get("Plan") or {}).get(w, (0, 0))
        rows.append({"No.": index, "Task": item["Task"], cm: tot, "Done": cum, "Remaining": max(tot - cum, 0),
                     f"Week {w} Target": t if t else "—", f"Week {w} Result": r if t else "—",
                     f"Week {w} %": f"{pct(r, t)}%" if t else "—"})
        sT += tot; sD += cum; sW += t; sR += r if t else 0
    rows.append({"No.": "", "Task": "TOTAL", cm: sT, "Done": sD, "Remaining": max(sT - sD, 0),
                 f"Week {w} Target": sW if sW else "—", f"Week {w} Result": sR if sW else "—",
                 f"Week {w} %": f"{pct(sR, sW)}%" if sW else "—"})
    return pd.DataFrame(rows).fillna("")


def current_week_team_progress(items, week_number):
    target = 0
    result = 0
    for item in items:
        plan = (item.get("Plan") or {}).get(min(week_number, DEFAULT_WEEKS))
        if plan:   # ប្រើលេខដូចក្នុងតារាង (Result មិនកាត់ត្រឹម Target)
            target += plan[0]
            result += plan[1]
            continue
        data = item["Stats"].get(week_number)
        if data:
            target += data["Target"]
            result += data["Result"]
    percent = pct(result, target)
    return target, result, percent


def tasks_without_result(items, week_number):
    """Task ដែលមាន Target សប្តាហ៍នេះ តែ Result = 0 → [(task, target)] (ដាក់ក្នុងកិច្ចប្រជុំ)"""
    out = []
    for item in items:
        plan = (item.get("Plan") or {}).get(min(week_number, DEFAULT_WEEKS))
        if plan:
            t, r = plan
        else:
            data = (item.get("Stats") or {}).get(week_number)
            t, r = (data["Target"], data["Result"]) if data else (0, 0)
        if t and not r:
            out.append((item["Task"], t))
    return out


WARNING_TEMPLATE = os.environ.get("WARNING_TEMPLATE", "warning_template.docx")


def _set_par(par, text):
    """ប្តូរអត្ថបទប្រយោគ ដោយរក្សាទម្រង់ (font/bold) របស់ run ទី 1 (ឬ run ដែលមិនមែន bold-label)"""
    runs = par.runs
    if not runs:
        par.add_run(text)
        return
    keep = runs[-1] if len(runs) > 1 and runs[0].bold and not runs[-1].bold else runs[0]
    keep.text = text
    for r in runs:
        if r is not keep:
            r.text = ""


def make_warning_letter_from_template(teams, progress, today, week_number, reasons, monthly=None):
    """monthly = ឈ្មោះខែ (ឧ. 'November 2026') → លិខិតប្រចាំខែ (ការងារមិនចប់ក្នុងខែ រុញទៅខែក្រោយ)"""
    from copy import deepcopy
    doc = Document(WARNING_TEMPLATE)
    names = ", ".join(teams)
    for par in doc.paragraphs:
        t = par.text
        if t.startswith("Subject:"):
            _set_par(par, (f"Subject: Warning letter for Team Leaders not finishing work within the month and carrying work over to the next month ({monthly})."
                           if monthly else
                           f"Subject: Warning letter for Team Leaders whose teams remained below {WARNING_THRESHOLD}% of the weekly target "
                           f"for 3 consecutive weeks, or had no result at all for the whole week (Week {week_number})."))
            par.runs[0].bold = True
        elif t.startswith("Based on the failure"):
            _set_par(par, (f"Based on the failure to finish work within the month and leaving work to carry over to the next month ({monthly})."
                           if monthly else f"Based on the weekly target progress of Week {week_number} ({today.strftime('%d/%m/%Y')})."))
        elif t.startswith("Kom Pong Cham Branch would like to issue"):
            _set_par(par, f"Kom Pong Cham Branch would like to issue a warning to the Team Leaders of: {names}.")
        elif t.startswith("1. Details of the warning"):
            _set_par(par, ("1. Details of the warning to Team Leaders who did not finish work within the month and carried work over."
                           if monthly else "1. Details of the warning to Team Leaders whose teams did not reach the weekly target."))
        elif t.startswith("Remind Team Leaders"):
            _set_par(par, f"Remind Team Leaders {names} for the first time, based on the root causes detailed above.")
    table = next(t for t in doc.tables if len(t.columns) == 6)
    proto = deepcopy(table.rows[1]._tr)
    for row in list(table.rows)[1:]:
        table._tbl.remove(row._tr)
    for i, team in enumerate(teams, start=1):
        target, result, percent = progress[team]
        table._tbl.append(deepcopy(proto))
        cells = table.rows[-1].cells
        reason = reasons.get(team) or (f"Remained below {WARNING_THRESHOLD}% for 3 consecutive weeks (Week {week_number}). "
                                       f"Total: {result}/{target} ({percent}%).")
        for cell, val in zip(cells, [str(i), team, TEAM_LEADERS[team], "Team Leader", reason, "Deduct 1KI"]):
            _set_par(cell.paragraphs[0], val)
    filename = (f"warning_letter_monthly_{today:%Y-%m}.docx" if monthly
                else f"warning_letter_draft_week_{week_number}_{today.isoformat()}.docx")
    doc.save(filename)
    return filename


def make_monthly_letter(team_left, today):
    """team_left = {team: {task: ចំនួន Site មិនទាន់ Approved}} → លិខិតប្រចាំខែ (ទម្រង់ដូចលិខិតខែតុលា)"""
    teams = [t for t in VALID_TEAMS if team_left.get(t)]
    reasons = {}
    for t in teams:
        tasks = ", ".join(f"{k} ({v} site{'s' if v > 1 else ''})" for k, v in sorted(team_left[t].items()))
        reasons[t] = f"Did not finish the work by the deadline, and left work {tasks} to carry over to the next month."
    month_label = today.strftime("%B %Y")
    if not os.path.exists(WARNING_TEMPLATE):
        return None
    return make_warning_letter_from_template(teams, {t: (0, 0, 0) for t in teams}, today, 0, reasons, monthly=month_label)


def make_warning_letter_docx(teams, progress, today, week_number, reasons=None):
    reasons = reasons or {}
    if os.path.exists(WARNING_TEMPLATE):
        try:
            return make_warning_letter_from_template(teams, progress, today, week_number, reasons)
        except Exception as e:
            print(f"⚠️ Template letter failed ({e}) — using plain layout")
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.55)
    section.bottom_margin = Inches(0.55)
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)

    doc.styles["Normal"].font.name = "Times New Roman"
    doc.styles["Normal"].font.size = Pt(10)

    header = doc.add_table(rows=1, cols=2)
    def set_cell_text(cell, text, bold=False, size=9):
        cell.text = ""
        paragraph = cell.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = paragraph.add_run(str(text))
        run.bold = bold
        run.font.name = "Times New Roman"
        run.font.size = Pt(size)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    set_cell_text(header.cell(0, 0), "G.I SERVICES (CAMBODIA) CO., LTD.\nKOM PONG CHAM BRANCH", True, 10)
    set_cell_text(header.cell(0, 1), "KINGDOM OF CAMBODIA\nNATION - RELIGION - KING", True, 9)
    header.cell(0, 0).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
    header.cell(0, 1).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

    approval = doc.add_paragraph()
    approval.paragraph_format.space_before = Pt(10)
    approval.add_run(f"APPROVAL\nDate: {today.strftime('%d/%m/%Y')}\nDIRECTOR").bold = True

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_before = Pt(14)
    title_run = title.add_run("DRAFT WARNING LETTER")
    title_run.bold = True
    title_run.font.size = Pt(16)

    subject = doc.add_paragraph(
        f"Subject: Draft Warning Letter for Team Leaders whose teams have remained "
        f"below {WARNING_THRESHOLD}% of the weekly target for 3 consecutive weeks, "
        f"or have no result at all for the whole week."
    )
    subject.runs[0].bold = True

    doc.add_paragraph("To: Board of Directors, Technical Center")
    
    table = doc.add_table(rows=1, cols=6)
    table.style = "Table Grid"
    headers = ["No.", "Team", "Team Leader", "Position", "Reason for Warning", "Proposed Action"]
    for cell, label in zip(table.rows[0].cells, headers):
        set_cell_text(cell, label, True, 10)

    for index, team in enumerate(teams, start=1):
        target, result, percent = progress[team]
        values = [
            str(index), team, TEAM_LEADERS[team], "Team Leader",
            reasons.get(team) or f"Remained below {WARNING_THRESHOLD}% for 3 consecutive weeks (Week {week_number}). Total: {result}/{target} ({percent}%).",
            "Proposed: Deduct 1 KI allowance (subject to Director approval)"
        ]
        for cell, value in zip(table.add_row().cells, values):
            set_cell_text(cell, value, size=9)

    filename = f"warning_letter_draft_week_{week_number}_{today.isoformat()}.docx"
    doc.save(filename)
    return filename


def send_with_caption(client, chat_id, path, caption):
    """Caption លើស 1024 តួអក្សរ → ផ្ញើ title ជា caption ហើយបញ្ជីនៅសល់ជាសារដាច់ដោយឡែក។
    មាន try/except ដូច្នេះមួយបរាជ័យមិនបញ្ឈប់ស្គ្រីបទាំងមូល។"""
    try:
        if len(caption) <= 1000:
            client.send_file(chat_id, path, caption=caption)
        else:
            head, _, body = caption.partition("\n\n")
            client.send_file(chat_id, path, caption=head[:1000])
            lines, chunk = body.split("\n"), ""
            for line in lines:
                if len(chunk) + len(line) + 1 > 3500:
                    client.send_message(chat_id, chunk, parse_mode=None)
                    chunk = ""
                chunk += line + "\n"
            if chunk.strip():
                client.send_message(chat_id, chunk, parse_mode=None)
        time.sleep(1)
        return True
    except Exception as e:
        print(f"⚠️ Send failed for chat {chat_id}: {e}")
        return False


def send_title_then_image(client, chat_id, path, title, gap=3, after=5):
    """ផ្ញើចំណងជើងអក្សរខ្មែរសិន → រង់ចាំ gap វិនាទី → ផ្ញើរូបភាព → រង់ចាំ after វិនាទី (កុំផ្ញើលឿនពេក)"""
    try:
        client.send_message(chat_id, title[:4000], parse_mode=None)
        time.sleep(gap)
        client.send_file(chat_id, path)
        time.sleep(after)
        return True
    except Exception as e:
        print(f"⚠️ Send failed for chat {chat_id}: {e}")
        return False


# ===== ម៉ោងម្តង: រកការងារ Not Approved → រកមូលហេតុ → បើគ្មាន Tag អ្នកកាន់ការងារសួរ → ផ្ញើចូលគ្រុប Team =====
# Telegram username របស់ staff (ឈ្មោះក្នុងជួរ "Name staff" → @username)។ បើគ្មាន សរសេរតែឈ្មោះ (Tag មិនបាន)។
STAFF_TELEGRAM = {
    "Oum Sopheaktra": "@sopheaktraoum",
    "Bou Soeu": "+855977689987",          # លេខទូរស័ព្ទ (គ្មាន @username)
    "Trol Kea": "@TROL_KEA",
    "Nhoeuk Pech": "@Nhoeuk_Pech",
    "Ing Sokkhemarak": "@khemarak9",
    "Chit Kanas": "@Kanasc1",
    # "Vo Hong Lam": "@username", "Oeun Samart": "@username", "Teth": "@username",
}
HOURLY_FROM, HOURLY_TO = 8, 17      # ម៉ោងកម្ពុជា (រួមទាំងម៉ោង 17)
# Sheet មេ (Master report power) មានមូលហេតុក្នុងជួរ Remark — ត្រូវចែករំលែក "Anyone with the link: Viewer"
# ម្ចាស់ Sheet មេមិនឱ្យចែករំលែក → ចម្លងទិន្នន័យចូល Sheet Report Power ខ្លួនឯងតាម IMPORTRANGE (អានតែមួយទិសដៅ មិនប៉ះពាល់ Sheet មេ)
#   Tab "MasterSUM" = IMPORTRANGE(Sheet មេ, "SUM!A1:N80") → ឈ្មោះអ្នកកាន់ការងារ
#   Tab "M_B3", "M_A1" ... (ជាជម្រើស) = IMPORTRANGE(Sheet មេ, "B3!A1:Z2000") → ជួរ Remark មូលហេតុ។ ដាក់ឈ្មោះ Task ក្នុង MASTER_REASON_TABS
MASTER_SPREADSHEET_ID = os.environ.get("MASTER_SPREADSHEET_ID") or SPREADSHEET_ID
MASTER_SUM_TAB = os.environ.get("MASTER_SUM_TAB") or ("SUM" if MASTER_SPREADSHEET_ID != SPREADSHEET_ID else "MasterSUM")
MASTER_REASON_TABS = [t.strip().upper() for t in (os.environ.get("MASTER_REASON_TABS") or "").split(",") if t.strip()]
REASON_COLUMNS = ["Remark", "Remark ELE", "History Task"]
# អ្នកកាន់ការងារដែលហៅ "អូន" (ក្រៅពីនេះហៅ "បង")។ ឧ. {"Teth"}
# អ្នកកាន់ការងារដែលមិនត្រូវសួរសោះ (ទាំងឆាតផ្ទាល់ និងក្នុងក្រុម)
ASK_FROM, ASK_TO = 9, 10
WO_TAB = os.environ.get("WO_TAB", "CHA")   # Tab បញ្ជី WO
WO_AM, WO_PM = 8 * 60 + 30, 17 * 60          # រំលឹក WO ព្រឹក 8:30 និងល្ងាច 17:00 (នាទីក្នុងថ្ងៃ)      # សួរអ្នកកាន់ការងារចន្លោះម៉ោង 9:00–10:00
NEVER_ASK = {"Vo Hong Lam", "Oeun Samart", "Teth"}
CALL_AS_ADIK = {"Trol Kea", "Ing Sokkhemarak", "Oum Sopheaktra"}
JUNK_REASONS = {"-", ",", "0", "#n/a", "new target", "ok"}
_EMPTY = ("", "nan", "none", "#n/a", "n/a")


def _clean(v):
    v = str(v).strip()
    return "" if v.lower() in _EMPTY else v


def staff_tag(name):
    name = _clean(name)
    if not name:
        return "(មិនមានឈ្មោះអ្នកកាន់ការងារ)"
    try:
        extra = json.loads(os.environ.get("STAFF_TELEGRAM_JSON") or "{}")
    except json.JSONDecodeError:
        extra = {}
    handles = {k.strip().casefold(): v for k, v in {**STAFF_TELEGRAM, **extra}.items()}
    handle = handles.get(name.casefold())
    return f"{handle} ({name})" if handle else name


def _reason_from(row, cols):
    for col in cols:
        v = _clean(row.get(col, "")) if col in row.index else ""
        v = v.lstrip(" ,;.")
        if v and v.lower() not in JUNK_REASONS:
            return v
    return ""


TASK_HOLDERS_DEFAULT = {'A1': 'Oum Sopheaktra', 'A2': 'Bou Soeu', 'A3': 'Bou Soeu', 'A4': 'Chit Kanas', 'A5': 'Trol Kea', 'A6': 'Trol Kea', 'A7': 'Chit Kanas', 'A8': 'Oum Sopheaktra', 'B1': 'Oum Sopheaktra', 'B2': 'Oum Sopheaktra', 'B3': 'Bou Soeu', 'B4': 'Trol Kea', 'B5': 'Trol Kea', 'B6': 'Trol Kea', 'B7': 'Nhoeuk Pech', 'B8': 'Oum Sopheaktra', 'B9': 'Trol Kea', 'B10': 'Ing Sokkhemarak', 'B11': 'Bou Soeu', 'B12': 'Nhoeuk Pech', 'B13': 'Oum Sopheaktra', 'B14': 'Nhoeuk Pech', 'B15': 'Nhoeuk Pech', 'B16': 'Chit Kanas', 'B17': 'Trol Kea', 'B18': 'Nhoeuk Pech', 'C1': 'Vo Hong Lam', 'C2': 'Trol Kea', 'C3': 'Trol Kea', 'C4': 'Nhoeuk Pech', 'C5': 'Vo Hong Lam', 'C6': 'Vo Hong Lam', 'C7': 'Vo Hong Lam', 'C8': 'Vo Hong Lam', 'C9': 'Nhoeuk Pech', 'C10': 'Oum Sopheaktra', 'C11': 'Vo Hong Lam', 'W1': 'Oeun Samart', 'W2': 'Chit Kanas', 'W3': 'Chit Kanas', 'W4': 'Nhoeuk Pech', 'E1': 'Oum Sopheaktra', 'E2': 'Bou Soeu', 'E3': 'Teth', 'E4': 'Bou Soeu', 'E5': 'Trol Kea', 'E16': 'Teth'}   # ពី Sheet មេ Tab SUM ជួរ J (ប្រើបើគ្មាន Tab MasterSUM)


def task_holders():
    """{Task → ឈ្មោះអ្នកកាន់ការងារ} ពី Sheet មេ Tab SUM (ជួរ "Annex sheet" និង "Staff 1")"""
    df = fetch_csv(MASTER_SUM_TAB, MASTER_SPREADSHEET_ID if MASTER_SPREADSHEET_ID != SPREADSHEET_ID else None)
    out = dict(TASK_HOLDERS_DEFAULT)
    if df is None or df.empty:
        return out
    annex = next((c for c in df.columns if str(c).strip().lower().startswith("annex")), None)
    staff = next((c for c in df.columns if str(c).strip().lower().startswith("staff 1")), None)
    if not annex or not staff:
        print(f"⚠️ SUM: រកជួរ Annex sheet / Staff 1 មិនឃើញ ({list(df.columns)[:12]})")
        return out
    for _, r in df.iterrows():
        code, name = _clean(r[annex]).upper(), _clean(r[staff])
        if code and name:
            out[code] = name
    return out


def master_reasons(code):
    """{(site, serial) / site → មូលហេតុ} ពី Tab ដូចគ្នាក្នុង Sheet មេ"""
    out = {}
    if MASTER_SPREADSHEET_ID == SPREADSHEET_ID:       # Sheet មេចម្លងចូល Sheet ខ្លួនឯង → Tab M_<Task> (បើបានបង្កើត)
        if str(code).strip().upper() not in MASTER_REASON_TABS:
            return out
        df = fetch_csv(f"M_{code}")
    else:
        df = fetch_csv(code, MASTER_SPREADSHEET_ID)
    if df is None or df.empty or "Site name" not in df.columns:
        return out
    for _, r in df.iterrows():
        site = _clean(r.get("Site name", "")).casefold()
        reason = _reason_from(r, REASON_COLUMNS)
        if not site or not reason:
            continue
        serial = _clean(r.get("Q'ty task/Local task", "")).casefold()
        out.setdefault((site, serial), reason)
        out.setdefault(site, reason)
    return out


def _norm_site_code(v):
    """CHA0198 = CHA198 (ដកលេខ 0 នៅមុខលេខ)"""
    m = re.match(r"^([A-Z_]+?)0*(\d+)$", str(v).strip().upper())
    return f"{m.group(1)}{int(m.group(2))}" if m else str(v).strip().upper()


class _SiteDict(dict):
    """{Site → អ្នកកាន់} ស្វែងរកបានទាំង CHA0198 និង CHA198"""
    def get(self, k, default=None):
        v = dict.get(self, k)
        if v is None:
            v = dict.get(self, _norm_site_code(k))
        return default if v is None else v


def site_staff_map():
    """{កូដ Site → ឈ្មោះអ្នកកាន់ Site} ពី Tab allteam ជួរ Q:U (Q=site name, R=Code, S=Mether, T=Staff, U=Team)"""
    url = f"https://docs.google.com/spreadsheets/d/{SPREADSHEET_ID}/gviz/tq?tqx=out:csv&sheet=allteam"
    out = _SiteDict()
    try:
        res = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=60)
        if res.status_code != 200:
            print(f"⚠️ allteam HTTP {res.status_code}")
            return out
        res.encoding = "utf-8"
        for row in csv.reader(io.StringIO(res.text)):
            if len(row) < 20:
                continue
            row = row + [""] * (21 - len(row))
            q, code, staff = row[16].strip(), row[17].strip(), row[19].strip()
            if staff and code and code.lower() != "code":
                out[code.upper()] = staff
                out.setdefault(_norm_site_code(code), staff)
                if q:
                    out.setdefault(q.upper(), staff)
                    out.setdefault(_norm_site_code(q), staff)
    except requests.RequestException as e:
        print(f"⚠️ allteam: {e}")
    return out


def collect_not_approved(task_codes):
    holders = task_holders()
    site_staff = site_staff_map()
    """ត្រឡប់ {team: [ {task, site, staff, reason} ]} សម្រាប់ជួរ Result ≠ Approved"""
    out = {t: [] for t in VALID_TEAMS}
    for code in task_codes:
        df = fetch_csv(code)
        if df is None or df.empty or "Team" not in df.columns or "Site name" not in df.columns:
            continue
        df["Team"] = df["Team"].astype(str).str.strip()
        df = df[df["Team"].isin(VALID_TEAMS)]
        if "Result" in df.columns:
            _res = df["Result"].fillna("").astype(str).str.strip().str.lower()
            # យកតែ Site ដែលមាន Result ហើយមិនមែន Approved (Not Approved) — មិនយក Site មិនទាន់ធ្វើ (Result ទទេ)
            df = df[_res.str.replace(r"[\s_-]+", " ", regex=True).eq("not approved")]   # ចាប់តែ "Not approved" មួយគត់
        mreasons = master_reasons(code)
        holder = holders.get(str(code).strip().upper(), "")
        for _, r in df.iterrows():
            site = _clean(r.get("Site name", ""))
            if not site:
                continue
            serial = _clean(r.get("Q'ty task/Local task", "")).casefold()
            reason = (mreasons.get((site.casefold(), serial)) or mreasons.get(site.casefold())
                      or _reason_from(r, REASON_COLUMNS))     # ១) Sheet មេ ២) Sheet Report ខ្លួនឯង
            out[r["Team"]].append({"task": code, "site": site,
                                   "staff": holder,
                                   "site_staff": site_staff.get(site.upper()) or (_clean(r.get("Name staff", "")) if "Name staff" in df.columns else ""),
                                   "reason": reason})
    return out


# ---------- ជំហានទី ១ និង ២ = collect_not_approved() (រក Site Not Approved + រកមូលហេតុក្នុង Sheet មេ) ----------

def _call(holder):
    return "អូន" if _clean(holder).casefold() in {x.casefold() for x in CALL_AS_ADIK} else "បង"


# ---------- ជំហានទី ៣: គ្មានមូលហេតុ → សួរអ្នកកាន់ការងារ (ម្តងក្នុងមួយ Site ក្នុងមួយថ្ងៃ) ----------
def build_question_message(team, rows, asked_today):
    """ត្រឡប់ (text ឬ None, keys ថ្មីដែលបានសួរ)"""
    by_holder, keys = {}, []
    for r in rows:
        if r["reason"]:
            continue
        key = f"{team}|{r['task']}|{r['site']}"
        if key in asked_today:
            continue
        by_holder.setdefault(_clean(r["staff"]), []).append(r)
        keys.append(key)
    if not by_holder:
        return None, []
    blocks = []
    for holder, rs in by_holder.items():
        lines = [f"សួស្តី{_call(holder)} {staff_tag(holder)}"]
        lines += [f"ការងារ {x['task']} site {x['site']} មានមូលហេតុអី ឬខុសអី បានមិន Approved?" for x in rs]
        blocks.append("\n".join(lines))
    return "\n\n".join(blocks), keys


# ---------- ជំហានទី ៤: បានមូលហេតុហើយ → ផ្ញើចូលក្រុម (Tag អ្នកកាន់ការងារ + Site + មូលហេតុ) ----------
def _tidy_reason(v):
    """លុបសញ្ញាក្បៀសស្ទួន/ទទេ ឧ. 'with ,,,,,Air Conditioner,,,Other' → 'with Air Conditioner, Other'"""
    v = re.sub(r"\b(with|of|for)\s*,[\s,]*", r"\1 ", str(v), flags=re.I)
    v = re.sub(r"\s*,[\s,]*", ", ", v)
    return v.strip(" ,;.")


def build_reason_message(team, rows, reported):
    """មូលហេតុដែលបានហើយ → ក្រុម Team: ប្រាប់មេធីម និងកូនចៅអ្នកកាន់ Site។ ត្រឡប់ (text ឬ None, {key: reason} ថ្មី/ប្តូរ)"""
    groups, fresh = {}, {}
    for r in rows:
        if not r["reason"]:
            continue
        key = f"{team}|{r['task']}|{r['site']}"
        if reported.get(key) == r["reason"]:
            continue
        groups.setdefault(r["reason"], []).append(r)
        fresh[key] = r["reason"]
    if not groups:
        return None, {}
    mention = TEAM_TELEGRAM_MENTIONS.get(team, TEAM_LEADERS.get(team, team))
    leader = TEAM_LEADERS.get(team, team)
    blocks = []
    for reason, rs in groups.items():
        staff = [n for n in dict.fromkeys(x["site_staff"] for x in rs if x.get("site_staff")) if n.casefold() != leader.casefold()]
        head = f"{_bong(team)}{mention} ({leader})" + (f" & {', '.join(staff)}" if staff else "")
        many = len(staff) > 1          # បុគ្គលិកច្រើននាក់ → ដាក់ឈ្មោះក្រោយ Site នីមួយៗ
        lines = [head, "ជួយឆែកការងារនេះដែលខុស មិនទាន់ Approved"]
        lines += [f"• {x['task']} {x['site']}" + (f" ({x['site_staff']})" if many and x.get("site_staff") else "") for x in rs]
        lines.append(f"មូលហេតុ: {_tidy_reason(reason)[:300]}")
        blocks.append("\n".join(lines))
    return "\n\n".join(blocks), fresh


def _send_long(client, chat, text):
    """ផ្ញើអត្ថបទវែងជាច្រើនសារ; ត្រឡប់សារចុងក្រោយ (ប្រើសម្រាប់កត់ត្រា id)"""
    chunk, last = "", None
    for line in text.split("\n"):
        if len(chunk) + len(line) + 1 > 3500:
            last = client.send_message(chat, chunk, parse_mode=None)
            chunk = ""
        chunk += line + "\n"
    if chunk.strip():
        last = client.send_message(chat, chunk, parse_mode=None)
    return last


def staff_handle(name):
    """@username របស់អ្នកកាន់ការងារ (ឬ None)"""
    try:
        extra = json.loads(os.environ.get("STAFF_TELEGRAM_JSON") or "{}")
    except json.JSONDecodeError:
        extra = {}
    handles = {k.strip().casefold(): v for k, v in {**STAFF_TELEGRAM, **extra}.items()}
    return handles.get(_clean(name).casefold())


def resolve_dm_target(client, handle):
    """@username ប្រើបានភ្លាម; លេខទូរស័ព្ទ (+855…) ត្រូវនាំចូលជា Contact ជាមុនទើបផ្ញើបាន"""
    if not str(handle).startswith("+"):
        return handle
    from telethon.tl.functions.contacts import ImportContactsRequest
    from telethon.tl.types import InputPhoneContact
    res = client(ImportContactsRequest([InputPhoneContact(client_id=0, phone=handle, first_name="Staff", last_name=handle[-4:])]))
    if not res.users:
        raise RuntimeError(f"លេខ {handle} មិនមានគណនី Telegram ឬបិទការស្វែងរក")
    return res.users[0]


def ocr_image(path):
    """អានអក្សរក្នុងរូប (Tesseract ខ្មែរ+អង់គ្លេស)។ បើមិនមាន Tesseract → ត្រឡប់ទទេ (នៅតែផ្ញើរូបទៅក្រុម)"""
    import shutil, subprocess
    exe = shutil.which("tesseract")
    if not exe:
        return ""
    for lang in ("khm+eng", "eng"):
        try:
            out = subprocess.run([exe, path, "stdout", "-l", lang], capture_output=True, text=True, timeout=90)
            txt = re.sub(r"\n{3,}", "\n\n", out.stdout).strip()
            if out.returncode == 0 and txt:
                return txt[:700]
        except Exception as e:
            print(f"⚠️ OCR {lang} failed: {e}")
    return ""


def _relay_to_teams(client, pend, team_chat_mapping, holder_name, text, image_path=None):
    """ផ្ញើចម្លើយរបស់អ្នកកាន់ការងារចូលក្រុម Team (ក្រុមតាម Site ដែលបានសួរ; បើអក្សរមានកូដ Site ជ្រើសតែ Site នោះ)"""
    items = pend["items"]
    codes = {m.upper() for m in re.findall(r"CHA[_A-Z0-9]*\d+|CHA_[A-Z0-9_]+", (text or "").upper())}
    chosen = [i for i in items if i["site"].upper() in codes] or items
    by_team = {}
    for it in chosen:
        by_team.setdefault(it["team"], []).append(it)
    for team, its in by_team.items():
        chat = team_chat_mapping.get(team)
        if not chat:
            continue
        mention = TEAM_TELEGRAM_MENTIONS.get(team, TEAM_LEADERS.get(team, team))
        leader = TEAM_LEADERS.get(team, team)
        staff = [n for n in dict.fromkeys(i.get("site_staff") for i in its if i.get("site_staff")) if n.casefold() != leader.casefold()]
        head = f"{_bong(team)}{mention} ({leader})" + (f" & {', '.join(staff)}" if staff else "")
        lines = [head, "ជួយឆែកការងារនេះដែលខុស មិនទាន់ Approved"]
        lines += [f"• {i['task']} {i['site']}" for i in its]
        lines.append(f"មូលហេតុ (ពី {holder_name}): {_tidy_reason(text)[:600] if text else 'សូមមើលរូបភាព'}")
        msg = "\n".join(lines)
        try:
            if image_path:
                send_with_caption(client, chat, image_path, msg)
            else:
                _send_long(client, chat, msg)
        except Exception as e:
            print(f"⚠️ Relay to {team} failed: {e}")


def process_dm_replies(client, team_chat_mapping, warning_state, today):
    """មើលចម្លើយក្នុងឆាតផ្ទាល់ពីអ្នកកាន់ការងារដែលបានសួរ (ក្នុង 3 ថ្ងៃ) រួចយកប្រាប់ក្នុងក្រុម Team
       អក្សរ → ផ្ញើអក្សរ | រូប (Screenshot) → អានអក្សរក្នុងរូប + ផ្ញើរូប | សំឡេង → សុំឱ្យសរសេរបញ្ជាក់"""
    pending = warning_state.get("_dm_pending", {})
    for handle, pend in list(pending.items()):
        try:
            age = (today - datetime.strptime(pend["date"], "%Y-%m-%d").date()).days
        except Exception:
            age = 99
        if age > 3:
            pending.pop(handle, None)
            continue
        try:
            target = resolve_dm_target(client, handle)
            msgs = client.get_messages(target, min_id=int(pend.get("last_id", 0)), limit=40)
        except Exception as e:
            print(f"⚠️ អានចម្លើយពី {handle} មិនបាន: {e}")
            continue
        for m in sorted(msgs, key=lambda x: x.id):
            pend["last_id"] = max(int(pend.get("last_id", 0)), m.id)
            if getattr(m, "out", False):
                if m.id not in pend.get("bot_ids", []):
                    pend["manual"] = True   # បងឆាតខ្លួនឯង → បតឈប់អានសារបន្ត (លើកលែងតែ Reply ទៅសំណួរបត)
                continue
            if pend.get("manual") and getattr(m, "reply_to_msg_id", None) != pend.get("ask_id"):
                continue
            text = (getattr(m, "message", "") or "").strip()
            is_voice = bool(getattr(m, "voice", None) or getattr(m, "audio", None))
            mime = getattr(getattr(m, "file", None), "mime_type", "") or ""
            is_image = bool(getattr(m, "photo", None)) or mime.startswith("image/")
            try:
                if is_voice:
                    _vs = client.send_message(target, "សូមសរសេរមូលហេតុជាអក្សរ ឬផ្ញើជារូប Screenshot ព្រោះមិនអាចស្តាប់សារសំឡេងបាន។", parse_mode=None)
                    pend.setdefault("bot_ids", []).append(getattr(_vs, "id", 0))
                elif is_image:
                    path = client.download_media(m, file=f"reply_{m.id}.jpg")
                    ocr = ocr_image(path) if path else ""
                    body = "\n".join(x for x in (text, ocr) if x)
                    _relay_to_teams(client, pend, team_chat_mapping, pend.get("name", handle), body, image_path=path)
                    if path and os.path.exists(path):
                        os.remove(path)
                elif text:
                    _relay_to_teams(client, pend, team_chat_mapping, pend.get("name", handle), text)
            except Exception as e:
                print(f"⚠️ ដំណើរការចម្លើយពី {handle} បរាជ័យ: {e}")
    warning_state["_dm_pending"] = pending


def task_from_wo_name(name):
    """ឈ្មោះ WO ដូច 'VTC-GIS-ELE-K1-2026_12: …' ឬ '… (K4.12) …' → 'K1' / 'K4'"""
    m = re.search(r"ELE-([A-Za-z]\d{1,2})-", str(name)) or re.search(r"\(([A-Za-z]\d{1,2})\.\d+\)", str(name))
    if m:
        return m.group(1).upper()
    m = re.search(r"ELE-KPI(\d{1,2})-", str(name))      # WO ជាក់លាក់តាម Site របស់ K4 ដាក់ឈ្មោះ "…ELE-KPI4-2026_12: Solve problem KPI DC disconnect at XXX0000_DC1"
    return f"K{m.group(1)}" if m else ""


def collect_wo_open(task_codes):
    """Site ដែល Approved ហើយ តែ WO (Tab CHA) មិនទាន់ Close → {team: [ {task, site, wo, status, ft, site_staff} ]}"""
    out = {t: [] for t in VALID_TEAMS}

    def _ns(v):   # CHA0198 = CHA198 (ជួរ Site ក្នុង Tab Task និង Tab WO សរសេរមិនដូចគ្នា)
        m = re.match(r"^([A-Z_]+?)0*(\d+)$", str(v).strip().upper())
        return f"{m.group(1)}{int(m.group(2))}" if m else str(v).strip().upper()

    wo = fetch_csv(WO_TAB)
    if wo is None or wo.empty or "7 Code" not in wo.columns or "Group task" not in wo.columns:
        print(f"⚠️ Tab {WO_TAB}: រកជួរ 'Group task' / '7 Code' មិនឃើញ")
        return out
    stcol = "Check status close WO" if "Check status close WO" in wo.columns else "WO Status"
    wo = wo.copy()
    wo["_task"] = wo["Group task"].astype(str).str.strip().str.upper()
    if "WO Name" in wo.columns:   # Group task ទទេ/មិនស្គាល់ (ឧ. K1, K4, K5) → ទាញកូដពីឈ្មោះ WO "VTC-GIS-ELE-K1-…" ឬ "(K1.12)"
        _bad = wo["_task"].isin(["", "NAN", "#N/A", "#REF!", "N/A", "-"])
        wo.loc[_bad, "_task"] = wo.loc[_bad, "WO Name"].astype(str).map(task_from_wo_name)
    wo["_site"] = wo["7 Code"].astype(str).map(_ns)
    wo["_st"] = wo[stcol].astype(str).str.strip().str.casefold()
    wo = wo[(wo["_site"] != "") & (wo["_site"] != "NAN") & ~wo["_st"].isin(["closed", "close", "close over", "closed over", "over", "nan", ""])]
    # "Close Over" = បានបិទហើយ (ហួសកំណត់) → មិនរំលឹក; Pending/FT assigned/FT completed... = មិនទាន់ Close
    if wo.empty:
        return out
    site_staff = site_staff_map()
    for code in task_codes:
        sub = wo[wo["_task"] == str(code).strip().upper()]
        if sub.empty:
            continue
        df = fetch_csv(code)
        if df is None or df.empty or "Team" not in df.columns or "Site name" not in df.columns or "Result" not in df.columns:
            continue
        df = df.copy()
        df["Team"] = df["Team"].astype(str).str.strip()
        df = df[df["Team"].isin(VALID_TEAMS)]
        isap = df["Result"].fillna("").astype(str).str.strip().str.casefold().eq("approved")
        # Site ត្រូវ Approved គ្រប់ជួរ (Site មានច្រើនជួរ ប្រសិនបើមានជួរណាមិនទាន់ Approved → WO នៅបើកត្រឹមត្រូវ មិនរំលឹក)
        df = df.assign(_ok=isap, _s=df["Site name"].astype(str).map(_ns))
        full = df.groupby("_s")["_ok"].all()
        info = {}
        for _, r in df[df["_ok"]].iterrows():
            site = _clean(r.get("Site name", ""))
            if site and full.get(_ns(site), False):
                info[_ns(site)] = (r["Team"], site_staff.get(site.upper()) or (_clean(r.get("Name staff", "")) if "Name staff" in df.columns else ""))
        # CHA_SOS_TEAMxx = Site ក្លែងសម្រាប់ម៉ាស៊ីនបម្រុង: WO ទាំងអស់ប្រើ 7 Code ដូចគ្នា → ផ្គូផ្គងតាម Serial ក្នុង WO Name "(A2.203) 21-254500355"
        # ជាមួយជួរ A2 (ជួរ "Q'ty task/Local task") ហើយត្រូវ Approved ជួរនោះផ្ទាល់ ទើបរំលឹក
        _qc = "Q'ty task/Local task"
        ser_map = {}
        if _qc in df.columns:
            for _, r in df.iterrows():
                _sv = str(r.get(_qc, "")).strip().upper()
                if _sv:
                    ser_map[_sv] = (r["Team"], bool(r["_ok"]), _clean(r.get("Name staff", "")) if "Name staff" in df.columns else "", _clean(r.get("Site name", "")).upper())
        for _, w in sub.iterrows():
            if str(w["_site"]).startswith("CHA_SOS"):
                _m = re.search(r"\([A-Za-z]\d+\.\d+\)\s*(\S+)", str(w.get("WO Name", "")))
                _sr = ser_map.get(_m.group(1).upper()) if _m else None
                if not _sr or not _sr[1]:
                    continue                     # ម៉ាស៊ីននេះមិនទាន់ Approved (ឬរកមិនឃើញ) → មិនរំលឹក
                hit = (_sr[0], site_staff.get(_sr[3]) or site_staff.get(w["_site"]) or _sr[2])
                real_site = _sr[3]               # ឈ្មោះ Site ពិតដែលបុគ្គលិកកាន់ (មិនមែនកូដក្លែង CHA_SOS_TEAMxx ក្នុង WO)
            else:
                hit = info.get(w["_site"])
                real_site = ""
            if not hit:
                continue
            out[hit[0]].append({"task": code, "site": real_site or _clean(w.get("7 Code", "")).upper(), "wo": _clean(w.get("WO code", "")),
                                "status": _clean(w.get(stcol, "")), "ft": _clean(w.get("FT", "")), "site_staff": hit[1],
                                "ft_done": _clean(w.get("WO Status", "")).casefold() == "ft completed"})   # FT ធ្វើរួច → ផ្ញើសរុបចូល Group មេ
    return out


def build_wo_message(team, rows):
    seen, items = set(), []
    for r in rows:
        k = (r["task"], r["site"], r["wo"])
        if k in seen:
            continue
        seen.add(k)
        items.append(r)
    if not items:
        return "", []
    mention = TEAM_TELEGRAM_MENTIONS.get(team, TEAM_LEADERS.get(team, team))
    leader = TEAM_LEADERS.get(team, team)
    staff = [n for n in dict.fromkeys(i.get("site_staff") for i in items if i.get("site_staff")) if n.casefold() != leader.casefold()]
    head = f"{_bong(team)}{mention} ({leader})" + (f" & {', '.join(staff)}" if staff else "")
    lines = [head, "ការងារទាំងនេះ Approved ហើយ តែ WO មិនទាន់ Close សូមជួយ Close WO ផង"]
    lines += [f"• {i['task']} {i['site']} — {i['wo']} ({i['status']})" for i in items]
    return "\n".join(lines), items


WO_CLOSE_HELPERS = "@sodarapheak @Kimsreynaa"   # អ្នកជួយ Close WO ក្នុង Group មេ (FT Completed)


def build_wo_close_message(by_team):
    """WO ដែល Approved ហើយ FT Completed → សរុបគ្រប់ធីមក្នុងសារតែមួយ ផ្ញើចូល Group មេ"""
    lines, n = [], 0
    for team in VALID_TEAMS:
        seen, items = set(), []
        for r in by_team.get(team) or []:
            k = (r["task"], r["site"], r["wo"])
            if k not in seen:
                seen.add(k); items.append(r)
        if items:
            n += len(items)
            lines.append(f"\n{team} ({TEAM_LEADERS.get(team, team)}) — {len(items)} WO")
            lines += [f"• {i['task']} {i['site']} — {i['wo']}" for i in items]
    if not n:
        return "", 0
    head = (f"Je {WO_CLOSE_HELPERS}\nការងារទាំងនេះ Approved ហើយ ធីមបាន Close WO ហើយ "
            f"ជួយ Close WO ផង ({n} WO)")
    return head + "\n" + "\n".join(lines), n


def run_wo_reminders(client, task_chat_ids, team_chat_mapping, warning_state, today, now):
    """រំលឹក WO មិនទាន់ Close ថ្ងៃច័ន្ទ–សៅរ៍ ២ ដងក្នុងមួយថ្ងៃ: ព្រឹកចាប់ពី 8:30 (រត់ម៉ោងដំបូងបន្ទាប់ 8:30) និងល្ងាចចាប់ពី 17:00"""
    day = today.isoformat()
    st = warning_state.get("_wo_reminded")
    if not isinstance(st, dict) or st.get("date") != day:
        st = {"date": day, "done": []}
    force = os.environ.get("FORCE_WO") == "1"
    minutes = (now.hour * 60 + now.minute) if now is not None else 12 * 60
    slot = "pm" if minutes >= WO_PM else ("am" if WO_AM <= minutes < 12 * 60 else None)
    if not force and (today.weekday() == 6 or slot is None or slot in st["done"]):
        warning_state["_wo_reminded"] = st
        return
    data = collect_wo_open(sorted(task_chat_ids))
    ft_done = {}
    for team in VALID_TEAMS:
        chat = team_chat_mapping.get(team)
        rows = data.get(team) or []
        ft_done[team] = [r for r in rows if r.get("ft_done")]                 # FT Completed → សរុបចូល Group មេ
        text, items = build_wo_message(team, [r for r in rows if not r.get("ft_done")])
        if not text or not chat:
            continue
        try:
            _send_long(client, chat, text)
            print(f"📌 WO reminder → {team}: {len(items)}")
            time.sleep(3)
        except Exception as e:
            print(f"⚠️ WO reminder to {team} failed: {e}")
    try:
        _ctext, _cn = build_wo_close_message(ft_done)
        if _ctext:
            _send_long(client, MAIN_GROUP_ID, _ctext)
            print(f"📌 WO FT-completed → Group មេ: {_cn}")
    except Exception as e:
        print(f"⚠️ WO FT-completed to main group failed: {e}")
    if slot:
        st["done"].append(slot)
    warning_state["_wo_reminded"] = st


LATE_FROM_DAY = 25                                    # ចាប់ពីថ្ងៃទី 25 ឡើងទៅ រំលឹកការងារមិនទាន់ធ្វើ
LATE_AM, LATE_PM = 10 * 60, 16 * 60                   # ២ ដងក្នុងមួយថ្ងៃ: 10:00 និង 16:00


def collect_pending(task_codes):
    """{team: {task: [site,...]}} សម្រាប់ Site ដែលមិនទាន់ Approved (Result ទទេ ឬ Not approved)"""
    out = {t: {} for t in VALID_TEAMS}
    for code in task_codes:
        df = fetch_csv(code)
        if df is None or df.empty or "Team" not in df.columns or "Site name" not in df.columns or "Result" not in df.columns:
            print(f"[late] {code}: អានមិនបាន/ខ្វះជួរ", None if df is None else list(df.columns)[:12])
            continue
        df = df.copy()
        df["Team"] = df["Team"].astype(str).str.strip()
        df = df[df["Team"].isin(VALID_TEAMS)]
        print(f"[late] {code}: rows={len(df)}")
        done = df["Result"].fillna("").astype(str).str.strip().str.casefold().eq("approved")
        for _, r in df[~done].iterrows():
            site = _clean(r.get("Site name", ""))
            if site:
                out[r["Team"]].setdefault(str(code).strip(), []).append(site)
    return out


def build_late_message(team, tasks, days_left):
    if not tasks:
        return ""
    mention = TEAM_TELEGRAM_MENTIONS.get(team, TEAM_LEADERS.get(team, team))
    total = sum(len(v) for v in tasks.values())
    lines = [f"{_bong(team)}{mention} ({TEAM_LEADERS.get(team, team)})",
             f"ជិតចុងខែហើយ (នៅសល់ {days_left} ថ្ងៃ) ការងារមិនទាន់ធ្វើ {total} Site៖"]
    for task in sorted(tasks):
        sites = list(dict.fromkeys(tasks[task]))
        shown = ", ".join(sites[:8]) + (f" ... +{len(sites) - 8}" if len(sites) > 8 else "")
        lines.append(f"• {task} — {len(sites)} Site ({shown})")
    lines.append("ជួយធ្វើការងារទាំងនេះអោយហើយផង")
    return "\n".join(lines)


def run_late_reminders(client, task_chat_ids, team_chat_mapping, warning_state, today, now):
    """ចាប់ពីថ្ងៃទី 25 ដល់ចុងខែ: ផ្ញើក្រុម Team ការងារមិនទាន់ធ្វើ ២ ដង/ថ្ងៃ (ច័ន្ទ–សៅរ៍)
       ក្នុងម៉ោងនីមួយៗ (ព្រឹក/រសៀល) ធីមមួយទទួលសារម្តង ហើយផ្ញើថែមតែពេលមាន Task ថ្មីបន្ថែម (ដូចជា Tab ដែលអានបានថ្មី)"""
    force = os.environ.get("FORCE_LATE") == "1"
    if not force and (today.day < LATE_FROM_DAY or today.weekday() == 6):
        return
    day = today.isoformat()
    st = warning_state.get("_late_reminded")
    if not isinstance(st, dict) or st.get("date") != day:
        st = {"date": day, "done": [], "sent": {}}
    minutes = (now.hour * 60 + now.minute) if now is not None else 12 * 60
    slot = "pm" if minutes >= LATE_PM else ("am" if LATE_AM <= minutes < 12 * 60 else None)
    if not force and slot is None:
        warning_state["_late_reminded"] = st
        return
    sent = st.setdefault("sent", {}).setdefault(slot or "force", {})     # {team: [task,...] ដែលបានផ្ញើរួច}
    last_day = (today.replace(day=28) + timedelta(days=4)).replace(day=1) - timedelta(days=1)
    days_left = (last_day - today).days + 1
    data = collect_pending(sorted(task_chat_ids))
    for team in VALID_TEAMS:
        chat = team_chat_mapping.get(team)
        tasks = data.get(team) or {}
        text = build_late_message(team, tasks, days_left)
        if not text or not chat:
            continue
        if not force and not (set(tasks) - set(sent.get(team, []))):
            continue                                   # ផ្ញើរួចក្នុងម៉ោងនេះ ហើយគ្មាន Task ថ្មី
        try:
            _send_long(client, chat, text)
            sent[team] = sorted(set(sent.get(team, [])) | set(tasks))
            print(f"⏰ Late reminder → {team}: {sorted(tasks)}")
        except Exception as e:
            print(f"⚠️ Late reminder to {team} failed: {e}")
    if slot and slot not in st["done"]:
        st["done"].append(slot)
    warning_state["_late_reminded"] = st


def run_hourly(client, task_chat_ids, team_chat_mapping, warning_state, today, now):
    day = today.isoformat()
    asked = warning_state.get("_asked", {})
    if asked.get("date") != day:
        asked = {"date": day, "keys": [], "round_done": False}
    asked_today = set(asked["keys"])
    rep = warning_state.get("_reported", {})
    if rep.get("date") != day:
        rep = {"date": day, "items": {}}          # រាល់ថ្ងៃថ្មី ផ្ញើមូលហេតុដែលនៅសល់ម្តងទៀតម្តង
    reported = rep["items"]

    process_dm_replies(client, team_chat_mapping, warning_state, today)    # ចម្លើយពីអ្នកកាន់ការងារ → ក្រុម Team
    data = collect_not_approved(sorted(task_chat_ids))                      # ១+២
    # ការសួរអ្នកកាន់ការងារ៖ ថ្ងៃច័ន្ទ–សៅរ៍ (មិនសួរថ្ងៃអាទិត្យ) ហើយម្តងក្នុងមួយថ្ងៃ (ជុំដំបូងនៃថ្ងៃ)
    # ម៉ោងសួរ៖ ចន្លោះ 9:00–10:00 (ម៉ោងកម្ពុជា) ប៉ុណ្ណោះ
    in_ask_hour = now is None or ASK_FROM <= now.hour < ASK_TO
    ask_today_allowed = (today.weekday() != 6 and in_ask_hour and not asked.get("round_done")) or os.environ.get("FORCE_ASK") == "1"
    # ៣. គ្មានមូលហេតុ → សួរអ្នកកាន់ការងារ។ មាន @username → ឆាតផ្ទាល់ (DM) ម្នាក់មួយសារ; គ្មាន → សួរក្នុងក្រុម Team
    dm = {}   # handle → {"name":..., "items":[(team,row,key)]}
    for team in VALID_TEAMS:
        rows, chat = data.get(team) or [], team_chat_mapping.get(team)
        if not rows:
            continue
        no_dm_rows = []
        for r in rows:
            if r["reason"] or not ask_today_allowed:
                continue
            key = f"{team}|{r['task']}|{r['site']}"
            if key in asked_today or _clean(r["staff"]).casefold() in {x.casefold() for x in NEVER_ASK}:
                continue
            h = staff_handle(r["staff"])
            if h:
                dm.setdefault(h, {"name": _clean(r["staff"]), "items": []})["items"].append((team, r, key))
            else:
                no_dm_rows.append(r)
        if no_dm_rows and chat:
            q_text, q_keys = build_question_message(team, no_dm_rows, asked_today)
            if q_text:
                try:
                    _send_long(client, chat, q_text)
                    asked_today.update(q_keys)
                except Exception as e:
                    print(f"⚠️ Question to {team} failed: {e}")
    for handle, info in dm.items():
        lines = [f"សួស្តី{_call(info['name'])} {info['name']}"]
        lines += [f"ការងារ {r['task']} site {r['site']} ({team}) មានមូលហេតុអី ឬខុសអី បានមិន Approved?" for team, r, _ in info["items"]]
        try:
            sent = _send_long(client, resolve_dm_target(client, handle), "\n".join(lines))
            asked_today.update(k for _, _, k in info["items"])
            warning_state.setdefault("_dm_pending", {})[handle] = {
                "date": day, "name": info["name"], "last_id": getattr(sent, "id", 0) or 0,
                "ask_id": getattr(sent, "id", 0) or 0, "bot_ids": [getattr(sent, "id", 0) or 0], "manual": False,
                "items": [{"team": t, "task": r["task"], "site": r["site"], "site_staff": r.get("site_staff", "")} for t, r, _ in info["items"]]}
            print(f"✉️ DM → {handle}: {len(info['items'])} Site")
        except Exception as e:
            print(f"⚠️ DM to {handle} failed: {e} — ទុកសួរក្នុងក្រុមវិញ")
            for team in {t for t, _, _ in info["items"]}:
                chat = team_chat_mapping.get(team)
                rows = [r for t, r, _ in info["items"] if t == team]
                q_text, q_keys = build_question_message(team, rows, asked_today)
                if q_text and chat:
                    try:
                        _send_long(client, chat, q_text); asked_today.update(q_keys)
                    except Exception as e2:
                        print(f"⚠️ Fallback question to {team} failed: {e2}")
    if ask_today_allowed:
        asked["round_done"] = True          # ជុំសួរនៃថ្ងៃនេះបានធ្វើរួច → ម៉ោងបន្ទាប់មិនសួរទៀត
    # ៤. បានមូលហេតុហើយ → ផ្ញើចូលក្រុម Team
    for team in VALID_TEAMS:
        rows, chat = data.get(team) or [], team_chat_mapping.get(team)
        if not rows or not chat:
            continue
        r_text, fresh = build_reason_message(team, rows, reported)
        if r_text:
            try:
                _send_long(client, chat, r_text)
                reported.update(fresh)
            except Exception as e:
                print(f"⚠️ Reason report to {team} failed: {e}")
    try:
        run_wo_reminders(client, task_chat_ids, team_chat_mapping, warning_state, today, now)   # ៥. Approved តែ WO មិនទាន់ Close
    except Exception as e:
        print(f"⚠️ WO reminder error: {e}")
    try:
        run_late_reminders(client, task_chat_ids, team_chat_mapping, warning_state, today, now)   # ៦. ចាប់ពីថ្ងៃទី 25 ការងារមិនទាន់ធ្វើ
    except Exception as e:
        print(f"⚠️ Late reminder error: {e}")
    try:
        run_topic_hourly(client, task_chat_ids, data, warning_state, today)   # ៧. Report តាម Topic (1 Tab ការងារ = 1 Topic)
    except Exception as e:
        print(f"⚠️ Topic hourly error: {e}")
    asked["keys"] = sorted(asked_today)
    warning_state["_asked"] = asked
    warning_state["_reported"] = rep


# ===== របាយការណ៍សរុបប្រចាំសប្តាហ៍ (ថ្ងៃសៅរ៍ព្រឹក) ជា PDF ៥ ទំព័រ =====
KH_DIGITS = str.maketrans("0123456789", "០១២៣៤៥៦៧៨៩")
KH_MONTHS = ["មករា", "កុម្ភៈ", "មីនា", "មេសា", "ឧសភា", "មិថុនា", "កក្កដា", "សីហា", "កញ្ញា", "តុលា", "វិច្ឆិកា", "ធ្នូ"]


def kh(n):
    return str(n).translate(KH_DIGITS)


def new_tally():
    return {"teams": {t: {"target": 0, "approved": 0, "notappr": 0, "pending": 0, "na_tasks": {}, "pe_tasks": {}} for t in VALID_TEAMS},
            "zero": []}


def tally_task(df, code, tally):
    """រាប់ Target / Approved / មិន Approved (មាន Result តែមិនមែន Approved) / មិនទាន់ធ្វើ (Result ទទេ) តាមធីម"""
    code = str(code).strip()
    if df is None or df.empty or "Team" not in df.columns or "Site name" not in df.columns:
        return
    d = df.copy()
    d["Team"] = d["Team"].astype(str).str.strip()
    d = d[d["Team"].isin(VALID_TEAMS) & d["Site name"].notna()
          & ~d["Site name"].astype(str).str.strip().str.lower().isin(_EMPTY)]
    if d.empty:
        tally["zero"].append(code)
        return
    res = d["Result"].fillna("").astype(str).str.strip() if "Result" in d.columns else pd.Series([""] * len(d), index=d.index)
    low = res.str.casefold()
    for team in VALID_TEAMS:
        m = d["Team"] == team
        n = int(m.sum())
        if not n:
            continue
        ap = int((low[m] == "approved").sum())
        blank = int((low[m].isin(_EMPTY)).sum())
        na = n - ap - blank
        t = tally["teams"][team]
        t["target"] += n; t["approved"] += ap; t["notappr"] += na; t["pending"] += blank
        if na:
            t["na_tasks"][code] = t["na_tasks"].get(code, 0) + na
        if blank:
            t["pe_tasks"][code] = t["pe_tasks"].get(code, 0) + blank


def weekly_records(today):
    """ចំនួនកិច្ចការ Approved ដែលបានកត់ត្រាក្នុងមួយសប្តាហ៍ (1–7, 8–14, 15–21 …) ពី Tab Daily_Count"""
    df = fetch_csv("Daily_Count")
    out = {t: [0] * ((today.day + 6) // 7) for t in VALID_TEAMS}
    if df is None or df.empty:
        return out
    dcol = df.columns[0]
    for _, r in df.iterrows():
        m = re.search(r"(\d{4})-(\d{2})-(\d{2})", str(r[dcol]))
        if not m:
            continue
        y, mo, da = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if (y, mo) != (today.year, today.month) or da > today.day:
            continue
        w = (da - 1) // 7
        for t in VALID_TEAMS:
            try:
                out[t][w] += int(float(r.get(t, 0) or 0))
            except (ValueError, TypeError):
                pass
    return out


def build_saturday_html(tally, weekly, today):
    T = tally["teams"]
    tot = {k: sum(T[t][k] for t in VALID_TEAMS) for k in ("target", "approved", "notappr", "pending")}
    pc = lambda a, b: int(a * 100 / b + 0.5) if b else 0
    weeks = (today.day + 6) // 7
    title_sub = f"សរុប {kh(weeks)}សប្ដាហ៍ ({kh(1)}–{kh(today.day)} {KH_MONTHS[today.month - 1]} {today.year}) តាមធីមនីមួយៗ"
    zero = ", ".join(sorted(set(tally["zero"])))
    css = """
@page{size:960px 540px;margin:0}
*{box-sizing:border-box}
body{margin:0;font-family:'Noto Sans Khmer','Noto Sans','Khmer OS',sans-serif;-webkit-print-color-adjust:exact}
.s{width:960px;height:540px;padding:56px 64px;page-break-after:always;overflow:hidden;position:relative}
.dark{background:#14213d;color:#f6f3ec}.light{background:#f6f1e8;color:#14213d}
h1{font-size:46px;margin:30px 0 10px}h2{font-size:28px;margin:0 0 18px}
.sub{font-size:17px;opacity:.9}.cards{display:flex;gap:18px;margin-top:34px}
.c{flex:1;background:#1f2f57;border-radius:10px;padding:18px 20px}.c b{display:block;font-size:46px}.c span{font-size:15px}
.note{font-size:12px;opacity:.8;margin-top:22px}
table{border-collapse:collapse;width:100%;font-size:15px}th{background:#14213d;color:#fff;padding:7px;border:1px solid #c9c4ba}
td{padding:6px 8px;border:1px solid #c9c4ba;text-align:center;background:#f6f1e8}tr.tot td{background:#14213d;color:#fff;font-weight:bold}
.g{color:#1f8a5b}.r{color:#c0394b}.o{color:#c98a14}
.bar{display:flex;align-items:center;margin:11px 0;font-size:14px}.bar .n{width:90px}.bar .b{display:flex;height:27px;width:560px}.bar .l{margin-left:14px}
.leg{display:flex;gap:40px;font-size:13px;margin:0 0 6px 90px}.leg i{display:inline-block;width:14px;height:14px;margin-right:6px;vertical-align:-2px}
.chart{display:flex;align-items:flex-end;gap:22px;height:300px;margin-top:10px;padding-left:10px;border-bottom:1px solid #14213d}
.grp{display:flex;align-items:flex-end;gap:5px;height:100%}.col{width:26px;text-align:center;font-size:12px}.col div{width:100%}
.lab{display:flex;gap:22px;padding-left:10px;font-size:13px}.lab div{width:88px;text-align:center}
"""
    slides = []
    slides.append(f"""<div class="s dark"><h1>របាយការណ៍ការងារ Power CHA</h1><div class="sub">{title_sub} · Sheet A1 ដល់ K5</div>
<div class="cards"><div class="c"><b>{kh(tot['target'])}</b><span>គោលដៅសរុប</span></div>
<div class="c"><b style="color:#5fd3a2">{kh(tot['approved'])}</b><span>Approved ({kh(pc(tot['approved'], tot['target']))}%)</span></div>
<div class="c"><b style="color:#ff7a90">{kh(tot['notappr'])}</b><span>មិន Approved</span></div>
<div class="c"><b style="color:#f6b94d">{kh(tot['pending'])}</b><span>មិនទាន់ធ្វើ</span></div></div>
<div class="note">ស្ថានភាព {kh(today.strftime('%d/%m/%Y'))}{(' · Sheet គ្មានគោលដៅ (០) មិនបានបង្ហាញ៖ ' + zero) if zero else ''}</div></div>""")
    bars = ""
    for t in VALID_TEAMS:
        x = T[t]; n = x["target"] or 1
        bars += (f'<div class="bar"><div class="n">{t}</div><div class="b">'
                 f'<div style="width:{x["approved"]*100/n:.1f}%;background:#1f8a5b"></div>'
                 f'<div style="width:{x["notappr"]*100/n:.1f}%;background:#c0394b"></div>'
                 f'<div style="width:{x["pending"]*100/n:.1f}%;background:#e5a11b"></div></div>'
                 f'<div class="l">{x["approved"]}/{x["target"]} · {pc(x["approved"], x["target"])}%</div></div>')
    slides.append(f"""<div class="s light"><h2>ស្ថានភាពតាមធីម៖ Approved · មិន Approved · មិនទាន់ធ្វើ</h2>
<div class="leg"><span><i style="background:#1f8a5b"></i>Approved</span><span><i style="background:#c0394b"></i>មិន Approved</span><span><i style="background:#e5a11b"></i>មិនទាន់ធ្វើ</span></div>{bars}</div>""")
    rows = "".join(f'<tr><td>{t}</td><td>{T[t]["target"]}</td><td class="g">{T[t]["approved"]}</td><td class="r">{T[t]["notappr"]}</td>'
                   f'<td class="o">{T[t]["pending"]}</td><td>{pc(T[t]["approved"], T[t]["target"])}%</td></tr>' for t in VALID_TEAMS)
    slides.append(f"""<div class="s light"><h2>តារាងសរុបតាមធីម</h2><table><tr><th>ធីម</th><th>គោលដៅ</th><th>Approved</th><th>មិន Approved</th><th>មិនទាន់ធ្វើ</th><th>%</th></tr>{rows}
<tr class="tot"><td>សរុប</td><td>{tot['target']}</td><td>{tot['approved']}</td><td>{tot['notappr']}</td><td>{tot['pending']}</td><td>{pc(tot['approved'], tot['target'])}%</td></tr></table></div>""")
    shades = ["#9fb6d6", "#4a77a8", "#14213d", "#6b8e9c", "#2c4a6b"]
    mx = max([v for t in VALID_TEAMS for v in weekly[t]] + [1])
    groups = labs = ""
    for t in VALID_TEAMS:
        cols = "".join(f'<div class="col"><span>{v}</span><div style="height:{v*250/mx:.0f}px;background:{shades[i % len(shades)]}"></div></div>' for i, v in enumerate(weekly[t]))
        groups += f'<div class="grp">{cols}</div>'
        labs += f'<div>{t[-3:]} · {sum(weekly[t])}</div>'
    legend = "".join(f'<span><i style="background:{shades[i % len(shades)]}"></i>សប្ដាហ៍ទី{kh(i+1)} ({kh(i*7+1)}–{kh(min((i+1)*7, today.day))})</span>' for i in range(weeks))
    slides.append(f"""<div class="s light"><h2>ចំនួនកិច្ចការកត់ត្រាក្នុងមួយសប្ដាហ៍</h2><div class="leg" style="margin-left:0">{legend}</div>
<div class="chart">{groups}</div><div class="lab">{labs}</div></div>""")
    fmt = lambda d: ", ".join(f"{k}:{v}" for k, v in sorted(d.items())) or "–"
    rows = "".join(f'<tr><td>{t}</td><td class="r">{fmt(T[t]["na_tasks"])}</td><td class="o">{fmt(T[t]["pe_tasks"])}</td><td>{T[t]["pending"]}</td></tr>' for t in VALID_TEAMS)
    slides.append(f"""<div class="s light"><h2>ការងារមិន Approved និងមិនទាន់ធ្វើ (ដាក់ដោយឡែក)</h2><table><tr><th>ធីម</th><th>មិន Approved</th><th>មិនទាន់ធ្វើ (Sheet : ចំនួន)</th><th>សរុប</th></tr>{rows}</table>
<div class="note" style="color:#14213d">មិនទាន់ធ្វើ = គោលដៅ − Approved − មិន Approved</div></div>""")
    return f"<!doctype html><html><head><meta charset='utf-8'><style>{css}</style></head><body>{''.join(slides)}</body></html>"


def render_pdf(html, pdf_path):
    import shutil, subprocess
    html_path = os.path.abspath(pdf_path + ".html")
    with open(html_path, "w", encoding="utf-8") as fh:
        fh.write(html)
    exe = shutil.which("google-chrome") or shutil.which("chromium") or shutil.which("chromium-browser") or os.environ.get("CHROME_BIN")
    if not exe:
        raise RuntimeError("រក Chrome មិនឃើញ")
    subprocess.run([exe, "--headless=new", "--no-sandbox", "--disable-gpu", "--no-pdf-header-footer",
                    f"--print-to-pdf={os.path.abspath(pdf_path)}", "file://" + html_path], check=True, timeout=120,
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    os.remove(html_path)
    return pdf_path



def clean_session(raw, name="TELEGRAM_SESSION"):
    """លុបចន្លោះ/បន្ទាត់ថ្មី/សញ្ញាអញ្ញប្រកាស ដែលជាប់មកពីការចម្លង Session; បង្ហាញតែប្រវែង (មិនបង្ហាញតម្លៃ)"""
    s = re.sub(r"[\s\"']+", "", raw or "")
    print(f"ℹ️ {name}: ប្រវែង {len(s)} តួអក្សរ (ត្រូវប្រហែល 353)")
    if len(s) < 300:
        raise ValueError(f"{name} ខ្លីពេក ({len(s)}) — ចម្លង Session មិនគ្រប់ សូមបង្កើតថ្មី ហើយបិទភ្ជាប់ឱ្យពេញ")
    return s


def build_month_report(team_rows, site_team, site_open, today):
    """Report សរុបខែ: ការងារ (Target/Approved/Remain) + WO Close តាមធីម → (រូប, caption)"""
    rows = []
    tot_t = tot_a = 0
    for team in VALID_TEAMS:
        t = sum(int(i.get("Total", 0) or 0) for i in team_rows.get(team, []))
        a = sum(int(i.get("Cum", 0) or 0) for i in team_rows.get(team, []))
        tot_t += t; tot_a += a
        rows.append({"Team": team, "Leader": TEAM_LEADERS.get(team, ""), "Work Target": t, "Approved": a,
                     "Remain": max(t - a, 0), "Work %": f"{pct(a, t)}%", "WO Total": 0, "WO Closed": 0, "WO Not close": 0})
    wo_pend = {t: [] for t in VALID_TEAMS + ["Other"]}
    wo = fetch_csv(WO_TAB)
    if wo is not None and not wo.empty and "Group task" in wo.columns and "7 Code" in wo.columns:
        stcol = "Check status close WO" if "Check status close WO" in wo.columns else "WO Status"
        idx = {r["Team"]: r for r in rows}
        other = {"Team": "Other", "Leader": "(មិនមានក្នុងបញ្ជីធីម)", "Work Target": 0, "Approved": 0, "Remain": 0, "Work %": "—",
                 "WO Total": 0, "WO Closed": 0, "WO Not close": 0}
        for _, w in wo.iterrows():
            task = str(w["Group task"]).strip().upper()
            m = re.search(r"(CHA\w*\d+)\s*$", str(w["7 Code"]).strip().upper())
            site = m.group(1) if m else str(w["7 Code"]).strip().upper()
            if not site or site == "NAN":
                continue
            team = site_team.get((task, site)) or next((t for (k, s_), t in site_team.items() if s_ == site), None)
            row = idx.get(team, other)
            closed = str(w[stcol]).strip().casefold() in ("closed", "close", "close over", "closed over", "over")
            row["WO Total"] += 1
            row["WO Closed" if closed else "WO Not close"] += 1
            if not closed:
                wo_pend[team if team in idx else "Other"].append(f"{task} {site}")
        rows.append(other)
    df = pd.DataFrame(rows)
    tot = {"Team": "TOTAL", "Leader": "", "Work Target": df["Work Target"].sum(), "Approved": df["Approved"].sum(),
           "Remain": df["Remain"].sum(), "Work %": f"{pct(tot_a, tot_t)}%", "WO Total": df["WO Total"].sum(),
           "WO Closed": df["WO Closed"].sum(), "WO Not close": df["WO Not close"].sum()}
    df = pd.concat([df, pd.DataFrame([tot])], ignore_index=True)
    img = f"month_report_{today:%Y-%m}.png"
    dfi.export(style_detail_table(df, f"Report {today:%m/%Y} — Work & WO Close").hide(axis="index"), img, max_rows=-1)
    cap = [f"📋 Report ខែ {today:%m/%Y} — ការងារ និង WO Close",
           f"ការងារ: Approved {tot['Approved']}/{tot['Work Target']} ({tot['Work %']}) នៅសល់ {tot['Remain']} Site",
           f"WO: Close {tot['WO Closed']}/{tot['WO Total']} នៅសល់ {tot['WO Not close']} WO"]
    if site_open:
        cap.append("ការងារនៅសល់៖")
        cap += [f"• {t} {k} {s_}" for t, k, s_ in site_open]
    if any(wo_pend.values()):
        cap.append("WO មិនទាន់ Close៖")
        cap += [f"• {t}: " + ", ".join(v) for t, v in wo_pend.items() if v]
    return img, "\n".join(cap)


# ===== Battery Request: ស្នើសុំ Starter/Charger Battery ចូលគ្រុប =====
BATTERY_GROUP_ID = int(os.environ.get("BATTERY_GROUP_ID") or "0")
BATTERY_SHEET_TAB = os.environ.get("BATTERY_SHEET_TAB", "Battery Request Log")
SEND_BATTERY_ANNOUNCEMENT = (os.environ.get("SEND_BATTERY_ANNOUNCEMENT") or "").strip().lower() in ("1", "true", "yes")
BATTERY_SCAN_LIMIT = int(os.environ.get("BATTERY_SCAN_LIMIT", "300"))

# ស្តុកអាគុយថ្មី (ពី Receipt Note PNKCHA_ASU/26/002583 ចុះថ្ងៃទី 30/11/26)
# កែបញ្ជីនេះពេលមានការទទួលស្តុកថ្មីជាបន្តបន្ទាប់
NEW_BATTERY_STOCK = [
    {"name": "Ắc quy CMF 75D31L N75L JP 12V-75Ah, Lead-Acid Starter Battery", "code": "300115", "qty": 15},
    {"name": "Ắc quy CMF 40B20L JP 12V-35Ah, Lead-Acid Starter Battery", "code": "300113", "qty": 14},
    {"name": "Acquy DIN 100 Amaron (Green) 100AH-12V, Patented Silven X Alloy", "code": "296587", "qty": 1},
    {"name": "Ắc quy JP CMF N50L PINACO 12V-50Ah", "code": "284211", "qty": 2},
    {"name": "Ắc quy ស្ងួត CMF105D31L PINACO JP 12V-90Ah, Dry Battery", "code": "283620", "qty": 8},
]

BATTERY_SHEET_HEADERS = ["Key (Msg:Site)", "Captured At", "Sender", "Date", "Site", "Generator", "Serial Generator",
                          "New Battery Name", "New Battery Serial", "Old Battery Name", "Old Battery Serial",
                          "Old Quality", "Note", "Plan Ah", "Entered Ah", "Result"]

# ===== Site → (Team, Capacity អាគុយថ្មីគិតជា Ah) — ពី battery_replacement_by_team_1.xlsx (Tab "Sites") =====
# ប្រើសម្រាប់ផ្គូផ្គងស្វ័យប្រវត្តិ៖ Site + Ah ដែល Technician បំពេញ ត្រូវតាមគម្រោង → Result = "Approved"
# CHA432: ប្រភព xlsx គ្មាន Ah (N/A) — បានកែតាមការបញ្ជាក់ពីអ្នកប្រើ (90Ah)
SITE_EXPECTED_BATTERY = {
    "CHA425": ("CHA-T04", 100), "CHA314": ("CHA-T06", 35), "CHA541": ("CHA-T06", 35),
    "CHA313": ("CHA-T06", 35), "CHA201": ("CHA-T06", 35), "CHA169": ("CHA-T06", 35),
    "CHA235": ("CHA-T05", 90), "CHA020": ("CHA-T04", 35), "CHA227": ("CHA-T05", 45),
    "CHA147": ("CHA-T05", 35), "CHA033": ("CHA-T05", 90), "CHA418": ("CHA-T05", 100),
    "CHA295": ("CHA-T05", 35), "CHA577": ("CHA-T05", 90), "CHA296": ("CHA-T05", 90),
    "CHA047": ("CHA-T05", 90), "CHA531": ("CHA-T01", 45), "CHA539": ("CHA-T01", 90),
    "CHA0579": ("CHA-T04", 45), "CHA048": ("CHA-T05", 90), "CHA240": ("CHA-T05", 90),
    "CHA461": ("CHA-T03", 45), "CHA515": ("CHA-T06", 90), "CHA568": ("CHA-T03", 35),
    "CHA192": ("CHA-T03", 35), "CHA145": ("CHA-T04", 90), "CHA189": ("CHA-T02", 35),
    "CHA186": ("CHA-T02", 72), "CHA437": ("CHA-T02", 35), "CHA173": ("CHA-T02", 90),
    "CHA142": ("CHA-T02", 45), "CHA212": ("CHA-T02", 45), "CHA004": ("CHA-T02", 72),
    "CHA213": ("CHA-T02", 35), "CHA430": ("CHA-T05", 35), "CHA037": ("CHA-T05", 90),
    "CHA022": ("CHA-T04", 45), "CHA051": ("CHA-T05", 90), "CHA439": ("CHA-T04", 45),
    "CHA205": ("CHA-T01", 90), "CHA030": ("CHA-T04", 90), "CHA056": ("CHA-T01", 90),
    "CHA120": ("CHA-T01", 45), "CHA492": ("CHA-T02", 35), "CHA286": ("CHA-T02", 35),
    "CHA187": ("CHA-T02", 90), "CHA416": ("CHA-T07", 35), "CHA423": ("CHA-T04", 90),
    "CHA223": ("CHA-T04", 90), "CHA446": ("CHA-T07", 35), "CHA261": ("CHA-T07", 72),
    "CHA184": ("CHA-T07", 35), "CHA103": ("CHA-T01", 100), "CHA253": ("CHA-T07", 45),
    "CHA250": ("CHA-T07", 45), "CHA182": ("CHA-T07", 72), "CHA565": ("CHA-T05", 35),
    "CHA550": ("CHA-T07", 35), "CHA432": ("CHA-T07", 90), "CHA251": ("CHA-T07", 45),
    "CHA011": ("CHA-T07", 90), "CHA254": ("CHA-T07", 45),
    "CHA246": ("CHA-T05", 90),   # ទទួលអាគុយ 90Ah ពី CHA418 (ម៉ាស៊ីនប្តូរកន្លែង); CHA442 ដកចេញ → អាគុយ 100Ah ទៅ CHA418
}


def _site_num(code):
    """ទាញចំនួន Site ចេញ (CHA425 / CHA0425 / cha-425 → 425) ដើម្បីផ្គូផ្គងទោះអក្សរសរសេរខុសគ្នាបន្តិច"""
    m = re.search(r"(\d+)", str(code).upper())
    return int(m.group(1)) if m else None


_SITE_EXPECTED_BY_NUM = {_site_num(k): v for k, v in SITE_EXPECTED_BATTERY.items()}


# ឈ្មោះ Site ក្នុង Form ដែលត្រូវកែ (ទទេ = មិនកែ) ឧ. {"CHA999": "CHA123"}
BATTERY_SITE_ALIAS = {"CHA103": "CHA007", "CHA004": "CHA287"}   # ធីមសរសេរក្នុង Form ខុស → Site ពិត (CHA0103→CHA0007, CHA0004→CHA0287)
_ALIAS_NUM = {}


def _done_num(code):
    """លេខ Site ដែលធីមរាយការណ៍ (អនុវត្តការកែឈ្មោះ Site ខុស ទោះជាជួរចាស់ក្នុង Sheet ក៏ដោយ)"""
    n = _site_num(code)
    if not _ALIAS_NUM:
        _ALIAS_NUM.update({_site_num(k): _site_num(v) for k, v in BATTERY_SITE_ALIAS.items()})
    return _ALIAS_NUM.get(n, n)


def norm_site(v):
    m = re.search(r"([A-Za-z]{2,5})\s*-?\s*0*(\d{1,4})", v or "")
    code = f"{m.group(1).upper()}{int(m.group(2)):03d}" if m else (v or "").strip().upper()
    return BATTERY_SITE_ALIAS.get(code, code)


_BAT_MODEL_KEYS = [  # (keyword → plan_amp) តាមឈ្មោះ Model ក្នុង Form
    (r"40B20|35\s*ah", 35), (r"50D26|n50|pinaco\s*50|50\s*ah", 45), (r"75D31|n75|75\s*ah", 72),
    (r"105D31|90\s*ah", 90), (r"din\s*100|amaron|100\s*ah", 100),
]


def battery_amp(name):
    low = (name or "").lower()
    for rx, a in _BAT_MODEL_KEYS:
        if re.search(rx, low, flags=re.I):
            return a
    return None


def parse_battery_msg(text, msg_date=None):
    """Form ធីម: 'របាយការណ៍ ដាក់អាគុយថ្មី' (Site/Generator/Serial Generator/Name battery/Serial battery)
    + 'របាយការណ៍ ដាក់អាគុយចាស់' (Name/Serial/Quality) + *Note → record មួយក្នុងមួយ Site"""
    recs, cur, sec = [], None, "new"
    for raw in (text or "").splitlines():
        line = raw.strip().lstrip("*•-–·🔹▪️ ").strip()
        if not line:
            continue
        low = line.lower()
        if "អាគុយថ្មី" in line and ":" not in line:
            sec = "new"
            continue
        if "អាគុយចាស់" in line and ":" not in line:
            sec = "old"
            continue
        m = re.match(r"^(.{1,40}?)\s*[:：]\s*(.*)$", line)
        if not m:
            continue
        key, val = m.group(1).strip().lower(), m.group(2).strip()
        if key.startswith("site"):
            cur = {"site": norm_site(val), "gen": "", "gen_sn": "", "new_name": "", "new_sn": "",
                   "old_name": "", "old_sn": "", "quality": "", "note": ""}
            recs.append(cur)
            sec = "new"
            continue
        if cur is None:
            continue
        if key.startswith("note") or key.startswith("កំណត់"):
            cur["note"] = val
        elif key.startswith("generator") or key == "gen":
            cur["gen"] = val
        elif key.startswith("serial generator") or key.startswith("serial gen"):
            cur["gen_sn"] = val
        elif key.startswith("name battery") or key.startswith("battery name"):
            cur["old_name" if sec == "old" else "new_name"] = val
        elif key.startswith("serial battery") or key.startswith("serial"):
            cur["old_sn" if sec == "old" else "new_sn"] = val
        elif key.startswith("quality") or key.startswith("ស្ថានភាព"):
            cur["quality"] = val
    out = []
    for r in recs:
        if not r["site"] or not r["new_name"]:
            continue
        nl = r["note"].lower()
        r["amp"] = battery_amp(r["new_name"])
        r["back"] = bool(re.search(r"recall|stock|return|ឃ្លាំង|ប្រគល់", nl))   # អាគុយចាស់ប្រគល់ចូលស្តុក
        r["date"] = msg_date.strftime("%d/%m/%Y") if msg_date else ""
        out.append(r)
    return out


def battery_auto_result(site, d):
    """Approved = ទិន្នន័យគ្រប់ (Generator, Serial Generator, Battery ថ្មី Name+Serial, Battery ចាស់ Name+Serial+Quality)
    ហើយ Ah ត្រូវតាមគម្រោង។ បើខ្វះ ឬខុស = Not Approved។ បើ Quality ចាស់ = Don't have មិនត្រូវការ Name/Serial ចាស់។"""
    expected = _SITE_EXPECTED_BY_NUM.get(_site_num(site))
    need = ["gen", "gen_sn", "new_name", "new_sn", "quality"]
    if not re.search(r"don.?t\s*have|គ្មាន|មិនមាន", d.get("quality", ""), flags=re.I):
        need += ["old_name", "old_sn"]
    if any(not str(d.get(k, "")).strip() for k in need):
        return "Not Approved"
    if not expected or expected[1] is None or battery_amp(d["new_name"]) != expected[1]:
        return "Not Approved"
    return "Approved"


def build_battery_announcement():
    lines = ["🔋 ស្តុកអាគុយថ្មីចូល — Starter & Charger Battery", ""]
    for i, item in enumerate(NEW_BATTERY_STOCK, start=1):
        lines.append(f"{i}. {item['name']} — លេខកូដ {item['code']} (នៅសល់ {item['qty']} ដុំ)")
    lines += ["", "📋 Technician ណាដាក់អាគុយរួច សូម Copy Form ខាងក្រោមទៅបំពេញ រួចផ្ញើមកក្រុមនេះវិញ (ម្ដង១ Site)៖", "",
              "របាយការណ៍ ដាក់អាគុយថ្មី", "- Site : CHA0000", "- Generator :", "- Serial Generator :",
              "- Name battery :", "- Serial battery :", "", "របាយការណ៍ ដាក់អាគុយចាស់", "- Name battery :",
              "- Serial battery :", "- Quality : Good / Broken", "", "*Note : Recall to Stock Metfone"]
    return "\n".join(lines)


def get_gspread_client():
    creds_json = os.environ.get("GCP_SA_KEY")
    if not creds_json:
        raise ValueError("GCP_SA_KEY secret is missing")
    info = json.loads(creds_json)
    creds = Credentials.from_service_account_info(info, scopes=["https://www.googleapis.com/auth/spreadsheets"])
    return gspread.authorize(creds)


def get_or_create_worksheet(sh, title, headers):
    try:
        ws = sh.worksheet(title)
    except gspread.exceptions.WorksheetNotFound:
        print(f"ℹ️ Tab '{title}' មិនទាន់មាន — កំពុងបង្កើតថ្មី")
        ws = sh.add_worksheet(title=title, rows=2000, cols=len(headers) + 2)
        ws.append_row(headers)
        return ws
    if not ws.row_values(1):
        ws.append_row(headers)
    return ws


def append_row_with_retry(ws, row, max_attempts=3):
    for attempt in range(1, max_attempts + 1):
        try:
            ws.append_row(row, value_input_option="USER_ENTERED")
            return True
        except Exception as e:
            print(f"⚠️ Sheet append failed (attempt {attempt}/{max_attempts}): {e}")
            time.sleep(10 * attempt)
    return False


# Ah ក្នុងផែនការ → (ឈ្មោះខ្លី, ចំនួនទទួលបាន) ពី NEW_BATTERY_STOCK
BATTERY_CLASS_STOCK = {35: ("CMF 40B20L 35Ah", 14), 45: ("N50L PINACO 50Ah", 2), 72: ("CMF 75D31L 75Ah", 15),
                       90: ("CMF105D31L 90Ah", 8), 100: ("DIN 100 Amaron 100Ah", 1)}


def send_battery_report(client, ws):
    """Report ស្តុក + វឌ្ឍនភាពតាមធីម (ដូច Report ផ្សេងៗ) ផ្ញើចូល Group Battery"""
    rows = ws.get_all_values()[1:]
    done = {}                                   # site_num -> (amp, quality, note) សារក្រោយឈ្នះ
    for r in rows:
        if len(r) < 13 or not r[4]:
            continue
        n = _done_num(r[4])
        done[n] = (int(float(r[14])) if len(r) > 14 and r[14] else None, r[11], r[12])
    plan = {_site_num(k): v for k, v in SITE_EXPECTED_BATTERY.items()}
    extra = sorted(f"CHA{n:03d}" for n in done if n not in plan)   # Site ក្រៅផែនការ
    done = {n: v for n, v in done.items() if n in plan}
    used = {a: 0 for a in BATTERY_CLASS_STOCK}
    for n, (amp, _, _) in done.items():
        a = amp or (plan.get(n) or (None, None))[1]
        if a in used:
            used[a] += 1
    srows = []
    for a, (nm, got) in BATTERY_CLASS_STOCK.items():
        need = sum(1 for v in plan.values() if v[1] == a)
        srows.append({"Model": nm, "ផែនការ": need, "ទទួលបាន": got, "បានដាក់": used[a],
                      "នៅសល់ស្តុក": got - used[a], "ខ្វះ": max(need - got, 0)})
    sdf = pd.DataFrame(srows)
    sdf.loc[len(sdf)] = ["សរុប"] + [int(sdf[c].sum()) for c in sdf.columns[1:]]
    trows, left = [], []
    for t in VALID_TEAMS:
        sites = [n for n, v in plan.items() if v[0] == t]
        d = [n for n in sites if n in done]
        back = [n for n in d if re.search(r"recall|stock|return|ឃ្លាំង", done[n][2], flags=re.I)]
        broken = [n for n in d if re.search(r"broken|ខូច", done[n][1], flags=re.I)]
        trows.append({"Team": t, "ផែនការ": len(sites), "បានដាក់": len(d), "នៅសល់": len(sites) - len(d),
                      "ចាស់ប្រគល់ស្តុក": len(back), "ចាស់ខូច": len(broken)})
        rest = sorted(f"CHA{n:03d}" for n in sites if n not in done)
        if rest:
            left.append(f"• {t} ({len(rest)}): " + ", ".join(rest))
    tdf = pd.DataFrame(trows)
    tdf.loc[len(tdf)] = ["សរុប"] + [int(tdf[c].sum()) for c in tdf.columns[1:]]
    today = datetime.now(timezone(timedelta(hours=7))).date()
    info = {}
    for r in rows:
        if len(r) >= 13 and r[4]:
            info[_done_num(r[4])] = r
    drows = []
    for t in VALID_TEAMS:
        for n, v in sorted((n, v) for n, v in plan.items() if v[0] == t):
            r = info.get(n)
            drows.append({"Team": t, "Site": f"CHA{n:03d}", "ស្ថានភាព": "✅ ដាក់រួច" if r else "⏳ មិនទាន់",
                          "ថ្ងៃទី": r[3] if r else "", "អាគុយថ្មី": r[7] if r else "",
                          "អាគុយចាស់": r[9] if r else "", "Quality ចាស់": r[11] if r else "",
                          "Result": (r[15] if r and len(r) > 15 else "")})
    ddf = pd.DataFrame(drows)
    paths = []
    for name, df, title in (("bat_stock.png", sdf, f"Battery Stock — {today:%d/%m/%Y}"),
                            ("bat_team.png", tdf, f"Battery Replacement by Team — {today:%d/%m/%Y}")):
        dfi.export(style_detail_table(df, title).hide(axis="index"), name, max_rows=-1)
        paths.append(name)
    for t in VALID_TEAMS:      # តារាងលម្អិតបំបែកធីមនីមួយៗ
        tdet = ddf[ddf["Team"] == t].drop(columns=["Team"]).reset_index(drop=True)
        if tdet.empty:
            continue
        ndone = int((tdet["ស្ថានភាព"].str.startswith("✅")).sum())
        name = f"bat_{t}.png"
        dfi.export(style_detail_table(tdet, f"{t} — Battery ថ្មី/ចាស់ ({ndone}/{len(tdet)}) — {today:%d/%m/%Y}").hide(axis="index"), name, max_rows=-1)
        paths.append(name)
    cap = f"🔋 របាយការណ៍ប្តូរអាគុយថ្មី {today:%d/%m/%Y}\nបានដាក់ {len(done)}/{len(plan)} Site"
    if extra:
        cap += "\n⚠️ Site ក្រៅផែនការ (មិនរាប់): " + ", ".join(extra)
    for i, p in enumerate(paths):           # ផ្ញើម្ដងមួយរូប តាមលំដាប់ (មិនប្រើ album)
        client.send_file(BATTERY_GROUP_ID, p, caption=cap if i == 0 else "")
        time.sleep(1)
    if left:
        msg = "📌 Site នៅសល់:\n" + "\n".join(left)
        for i in range(0, len(msg), 3500):
            client.send_message(BATTERY_GROUP_ID, msg[i:i + 3500], parse_mode=None)
    print("🔋 Battery report sent")


def battery_pending_by_team(ws):
    done = {_done_num(r[4]) for r in ws.get_all_values()[1:] if len(r) > 4 and r[4]}
    out = {}
    for t in VALID_TEAMS:
        left = sorted(n for n, v in _SITE_EXPECTED_BY_NUM.items() if v[0] == t and n not in done)
        if left:
            out[t] = [f"CHA{n:03d}" for n in left]
    return out


BATTERY_CRONS = ("35 4 * * *", "50 4 * * *", "35 9 * * *", "50 9 * * *")   # ត្រូវតាម main.yml (UTC)


def run_battery_reminders(client, team_chat_mapping, warning_state, today, now):
    """មិនសិនមេធីមក្នុងគ្រុបធីម ម៉ោង 11:35 និង 16:35 បើមាន Site មិនទាន់ដាក់អាគុយ (ដល់ 20/12/2026)"""
    if today > date(2026, 12, 20) or not BATTERY_GROUP_ID:
        return
    mins = now.hour * 60 + now.minute
    # 11:35–13:30 = ជុំព្រឹក, 16:35–18:30 = ជុំល្ងាច (GitHub cron អាចយឺត → ផ្ញើពេលរត់ដំបូងក្នុងចន្លោះនេះ ម្តងក្នុងមួយជុំ)
    slot = 11 if 11 * 60 + 35 <= mins < 13 * 60 + 30 else 16 if 16 * 60 + 35 <= mins < 18 * 60 + 30 else None
    if slot is None and os.environ.get("FORCE_RESEND") != "1":
        return
    slot = slot or 11
    key = f"_battery_remind_{today.isoformat()}_{slot}"
    if warning_state.get(key) and os.environ.get("FORCE_RESEND") != "1":
        return
    ws = get_or_create_worksheet(get_gspread_client().open_by_key(SPREADSHEET_ID), BATTERY_SHEET_TAB, BATTERY_SHEET_HEADERS)
    pending = battery_pending_by_team(ws)
    for team, sites in pending.items():
        chat = team_chat_mapping.get(team)
        if not chat:
            print(f"⚠️ Battery reminder: {team} គ្មាន Chat ID")
            continue
        msg = (f"🔋 {TEAM_TELEGRAM_MENTIONS.get(team, '')} {_bong(team)}{TEAM_LEADERS.get(team, '')} ({team})\n"
               f"ការដាក់អាគុយថ្មី នៅសល់ {len(sites)} Site មិនទាន់ធ្វើ៖ " + ", ".join(sites) +
               "\n\nសូមបញ្ចប់មុនថ្ងៃទី 20/12/2026 ហើយផ្ញើ Form ចូល Group \"CHA Request Starter Battery & Charger Battery\"")
        try:
            client.send_message(chat, msg, parse_mode=None)
            print(f"✅ Battery reminder → {team} ({len(sites)} Site)")
        except Exception as e:
            print(f"⚠️ Battery reminder {team} failed: {e}")
    warning_state[key] = True


def run_battery_request(client, report=True):
    """ហៅពី main() ដោយប្រើ Telegram client ដែលបើករួចហើយ"""
    if date.today() > date(2026, 12, 20) and os.environ.get("FORCE_BATTERY") != "1":
        return   # Battery Request ដំណើរការដល់ 20/12/2026
    if not BATTERY_GROUP_ID:
        print("⚠️ BATTERY_GROUP_ID មិនទាន់កំណត់ — រំលង Battery Request")
        return
    try:
        gc = get_gspread_client()
        sh = gc.open_by_key(SPREADSHEET_ID)
        ws = get_or_create_worksheet(sh, BATTERY_SHEET_TAB, BATTERY_SHEET_HEADERS)
    except Exception as e:
        print(f"❌ Battery Request: ចូល Google Sheet មិនបាន — {e}")
        return

    logged_ids = set(ws.col_values(1)[1:])
    cambodia_tz = timezone(timedelta(hours=7))

    if SEND_BATTERY_ANNOUNCEMENT and report:
        try:
            client.send_message(BATTERY_GROUP_ID, build_battery_announcement())
            print("✅ ផ្ញើសារជូនដំណឹងស្តុកអាគុយថ្មីរួចរាល់")
        except Exception as e:
            print(f"❌ ផ្ញើសារជូនដំណឹងបរាជ័យ — {e}")

    new_count = 0
    try:
        for msg in client.iter_messages(BATTERY_GROUP_ID, limit=BATTERY_SCAN_LIMIT):
            if not msg.text or "battery" not in msg.text.lower():
                continue
            sender = ""
            try:
                sd = msg.sender
                if sd:
                    sender = (getattr(sd, "username", None) and f"@{sd.username}") or \
                             " ".join(filter(None, [getattr(sd, "first_name", ""), getattr(sd, "last_name", "")])).strip()
            except Exception:
                pass
            for d in parse_battery_msg(msg.text, msg.date.astimezone(cambodia_tz)):
                key = f"{msg.id}:{d['site']}"
                if key in logged_ids:
                    continue
                exp = _SITE_EXPECTED_BY_NUM.get(_site_num(d["site"]))
                result = battery_auto_result(d["site"], d)
                row = [key, datetime.now(cambodia_tz).strftime("%Y-%m-%d %H:%M:%S"), sender, d["date"], d["site"],
                       d["gen"], d["gen_sn"], d["new_name"], d["new_sn"], d["old_name"], d["old_sn"],
                       d["quality"], d["note"], exp[1] if exp else "", d["amp"] or "", result]
                if append_row_with_retry(ws, row):
                    logged_ids.add(key)
                    new_count += 1
                    tag = "✅ Approved" if result == "Approved" else "❌ Not Approved"
                    print(f"✅ កត់ត្រា Battery — Site {d['site']} ({d['date']}) — {tag}")
    except Exception as e:
        print(f"❌ Battery Request: អានសារក្នុងគ្រុបបរាជ័យ — {e}")

    print(f"ℹ️ Battery Request: កត់ត្រាសរុប {new_count} ថ្មី")
    try:
        if report:
            send_battery_report(client, ws)
    except Exception as e:
        print(f"⚠️ Battery report failed: {e}")



# ===== Group មាន Topics: 1 Tab ការងារ (A1, A2 … K5) = 1 Topic =====
# បើក៖ ដាក់ Secret/Variable TOPIC_GROUP_ID = Chat ID Group (-100xxxxxxxxxx)។ គ្មាន → ដំណើរការដូចដើម។
# Bot រក Topic តាមឈ្មោះដែលចាប់ផ្តើមដោយកូដ Task ឧ. "A1.Implement big plan…" → A1 (មិនបាច់ដឹង Topic ID)
TOPIC_GROUP_ID = int(os.environ.get("TOPIC_GROUP_ID") or "0")
TOPIC_GROUP_NAME = os.environ.get("TOPIC_GROUP_NAME") or "Report Power CHA"   # គ្មាន ID → រក Group តាមឈ្មោះ
TOPIC_AUTO_CREATE = (os.environ.get("TOPIC_AUTO_CREATE") or "").strip().lower() in ("1", "true", "yes")   # បង្កើត Topic ដែលខ្វះ
TOPIC_CODE_RE = re.compile(r"^\s*([A-Za-z]\d{1,2})\s*[.\-:\s]")


class TopicDest(int):
    """Chat ID របស់ Group + Topic ID។ ប្រើជា int ធម្មតាបាន ហើយ send_message/send_file ចូល Topic ដោយស្វ័យប្រវត្តិ"""
    topic = None

    def __new__(cls, chat_id, topic_id):
        o = super().__new__(cls, chat_id)
        o.topic = topic_id
        return o


def _wrap_topic_sends(client):
    if getattr(client, "_topic_wrapped", False):
        return
    for name in ("send_message", "send_file"):
        def make(orig):
            def wrapped(entity, *a, **kw):
                t = getattr(entity, "topic", None)
                if t and t != 1 and "reply_to" not in kw:   # Topic 1 = General (មិនបាច់ reply_to)
                    kw["reply_to"] = t
                return orig(entity, *a, **kw)
            return wrapped
        setattr(client, name, make(getattr(client, name)))
    client._topic_wrapped = True


def _topic_code(title):
    m = TOPIC_CODE_RE.match(title or "")
    return m.group(1).upper() if m else None


# ឈ្មោះ Group ពិតរបស់ Task — បើ ID ក្នុង Sheet ចាស់/ខុស (ឧ. Group ក្លាយជា Supergroup ID ប្តូរ) Bot រក Group តាមឈ្មោះដោយខ្លួនឯង
CHAT_NAME_MAP = {"K1": "CHA_ KPI High temperature"}
try:
    CHAT_NAME_MAP.update(json.loads(os.environ.get("CHAT_NAME_MAP", "") or "{}"))
except Exception:
    pass


def _norm_chat_name(n):
    return re.sub(r"\s+", " ", str(n or "")).strip().casefold()


def resolve_chats_by_name(client, task_chat_ids):
    """Task ណាមានឈ្មោះក្នុង CHAT_NAME_MAP ហើយ ID ក្នុង Sheet ខុសពី Group ពិត → ប្តូរទៅ ID ពិត (រកតាមឈ្មោះ)"""
    if not CHAT_NAME_MAP:
        return
    try:
        by_name = {}
        for d in client.iter_dialogs():
            if getattr(d, "is_group", False) or getattr(d, "is_channel", False):
                by_name.setdefault(_norm_chat_name(d.name), d.id)
    except Exception as e:
        print(f"⚠️ chat-name lookup failed: {e}")
        return
    for code, name in CHAT_NAME_MAP.items():
        if code not in task_chat_ids:
            continue
        real = by_name.get(_norm_chat_name(name))
        if real is None:
            print(f"⚠️ រក Group '{name}' ({code}) មិនឃើញក្នុង Dialogs")
            continue
        cur = [int(x) for x in task_chat_ids[code]]
        if cur != [real]:
            print(f"🔁 {code}: ប្តូរ Chat ID {cur} → {real} (តាមឈ្មោះ '{name}')")
            task_chat_ids[code] = [real]


def prepare_topics(client, task_chat_ids):
    """ប្តូរគោលដៅ Task ដែលមាន Topic ក្នុង Group ថ្មី ទៅ Topic នោះ (កែ task_chat_ids ដោយផ្ទាល់)។ Task គ្មាន Topic រក្សាគោលដៅដើម"""
    _wrap_topic_sends(client)
    resolve_chats_by_name(client, task_chat_ids)
    gid = TOPIC_GROUP_ID
    if not gid and TOPIC_GROUP_NAME:
        try:
            for d in client.iter_dialogs():
                if getattr(d, "is_group", False) and (d.name or "").strip().casefold() == TOPIC_GROUP_NAME.strip().casefold():
                    gid = d.id
                    break
        except Exception as e:
            print(f"⚠️ Topic group lookup failed: {e}")
    if not gid:
        return {}
    try:
        from telethon.tl.functions.messages import GetForumTopicsRequest, CreateForumTopicRequest
        peer = client.get_input_entity(gid)
        res = client(GetForumTopicsRequest(peer=peer, offset_date=None, offset_id=0, offset_topic=0, limit=100))
        topics = {}
        for t in res.topics:
            code = _topic_code(getattr(t, "title", ""))
            if code and code not in topics:
                topics[code] = t.id
        if TOPIC_AUTO_CREATE:
            for code in sorted(task_chat_ids):
                key = str(code).strip().upper()
                if key in topics:
                    continue
                title = f"{key}.{get_task_title_from_sheet(code)}"[:120]
                try:
                    up = client(CreateForumTopicRequest(peer=peer, title=title, random_id=random.randrange(1, 2**62)))
                    tid = next((u.message.id for u in getattr(up, "updates", []) if getattr(getattr(u, "message", None), "id", None)), None)
                    if tid:
                        topics[key] = tid
                        print(f"🆕 Topic created: {title} → {tid}")
                    time.sleep(2)
                except Exception as e:
                    print(f"⚠️ Create topic {key} failed: {e}")
        moved = 0
        for code in list(task_chat_ids):
            tid = topics.get(str(code).strip().upper())
            if tid:
                task_chat_ids[code] = [TopicDest(gid, tid)]
                moved += 1
        print(f"🧵 Topics: {len(topics)} ក្នុង Group, ប្តូរគោលដៅ {moved} Task")
        return topics
    except Exception as e:
        print(f"⚠️ Topic setup failed ({e}) — ប្រើគោលដៅដើម")
        return {}


def run_topic_hourly(client, task_chat_ids, data, warning_state, today):
    """រាល់ម៉ោង: Site Not Approved + មូលហេតុ ក្នុង Topic របស់ការងារនោះ (ផ្ញើតែពេលមានការប្រែប្រួល ដើម្បីកុំស្ទួន)"""
    state = warning_state.get("_topic_hash", {})
    if state.get("date") != today.isoformat():
        state = {"date": today.isoformat()}
    for code, dests in sorted(task_chat_ids.items()):
        dest = [d for d in dests if isinstance(d, TopicDest)]
        if not dest:
            continue
        rows = [(t, r) for t in VALID_TEAMS for r in (data.get(t) or []) if r["task"] == code]
        sig = "|".join(sorted(f"{t}:{r['site']}:{r['reason']}" for t, r in rows))
        if sig == state.get(code, ""):
            continue
        if not rows:
            text = f"✅ {code}: គ្មាន Site Not Approved ទេ"
        else:
            lines = [f"⛔ {code}: Site មិនទាន់ Approved ({len(rows)})"]
            for t in VALID_TEAMS:
                trs = [r for tt, r in rows if tt == t]
                if not trs:
                    continue
                lines.append(f"\n{t} ({TEAM_LEADERS.get(t, t)})")
                for r in trs:
                    why = _tidy_reason(r["reason"])[:200] if r["reason"] else "មិនទាន់មានមូលហេតុ"
                    lines.append(f"• {r['site']} — {why}")
            text = "\n".join(lines)
        try:
            for d in dest:
                _send_long(client, d, text)
            state[code] = sig
        except Exception as e:
            print(f"⚠️ Topic report {code} failed: {e}")
    warning_state["_topic_hash"] = state


def main():
    api_id_raw = os.environ.get("TELEGRAM_API_ID")
    api_hash = os.environ.get("TELEGRAM_API_HASH")
    session_str = os.environ.get("TELEGRAM_SESSION")
    if session_str:
        session_str = clean_session(session_str)

    if not api_id_raw or not api_hash or not session_str:
        raise ValueError("Telegram API credentials are missing in environment/secrets")

    api_id = int(api_id_raw)

    df_mapping = fetch_csv("Team%20chat%20IDs")
    task_chat_ids = {}   # code -> [chat_id, ...]  (បើ Task មួយមានច្រើន Chat ID ផ្ញើទៅទាំងអស់)

    if df_mapping is not None and "Sheet" in df_mapping.columns:
        df_clean = df_mapping.dropna(subset=["Sheet", "ChatID"])
        for _, row in df_clean.iterrows():
            code = str(row["Sheet"]).strip()
            try:
                cid = int(float(str(row["ChatID"]).strip()))
            except ValueError:
                continue
            ids = task_chat_ids.setdefault(code, [])
            if cid not in ids:
                ids.append(cid)
        for code, ids in task_chat_ids.items():
            if len(ids) > 1:
                print(f"⚠️ Task {code} មាន Chat ID {len(ids)} ផ្សេងគ្នាក្នុង 'Team chat IDs' → ផ្ញើទៅទាំងអស់: {ids}")

    for code, ids in TASK_CHAT_OVERRIDE.items():          # បង្ខំ Chat ID (មានអាទិភាពលើ Sheet)
        task_chat_ids[code] = list(ids)

    # Task ដែលមិនទាន់មាន Chat ID ក្នុង Sheet (បើ Sheet មានជួរសម្រាប់ Task នោះ វាមានអាទិភាពជាង)
    for code, src in TASK_SAME_GROUP_AS.items():          # E4 → ក្រុមដូច B11
        if code not in task_chat_ids and src in task_chat_ids:
            task_chat_ids[code] = list(task_chat_ids[src])
    for code in TASK_TO_MAIN_GROUP:                       # E1, B16 → Main Group សិន
        if code not in task_chat_ids:
            task_chat_ids[code] = [MAIN_GROUP_ID]

    if not task_chat_ids:
        print("⚠️ WARNING: task_chat_ids is empty.")
        return

    # ទាញយក Chat ID សម្រាប់ Team នីមួយៗពី Column A និង Column B
    team_chat_mapping = load_team_chat_ids_from_mapping(df_mapping)

    cambodia_tz = timezone(timedelta(hours=7))
    now = datetime.now(cambodia_tz)
    today = now.date()
    shift_name = os.environ.get("SHIFT_NAME") or (
        "Morning Shift" if (os.environ.get("GITHUB_EVENT_NAME") == "schedule" or os.environ.get("RUN_SOURCE") == "cron")
        else "Afternoon Shift" if now.hour < 18 else "Evening Shift")
    current_week = get_current_week(today)
    abs_week = (today.toordinal() - 1) // 7  # លេខសប្តាហ៍ពិត (ប្រើរាប់ជាប់គ្នាឆ្លងខែ)
    warning_state = load_warning_state()
    _k = get_start_date(today).isoformat()
    if "_plan" in warning_state:
        warning_state["_plan"] = {k: v for k, v in warning_state["_plan"].items() if k == _k}

    announce = (os.environ.get("ANNOUNCE") or "").strip()
    if announce.lower() in ("meeting", "ប្រជុំ"):   # វាយ "meeting" ក្នុងប្រអប់ announce → ផ្ញើសារជូនដំណឹងប្រជុំខាងលើ
        announce = MEETING_NOTICE
    if announce:   # ចុច Run workflow ហើយបំពេញប្រអប់ "announce" → ផ្ញើតែសារនេះចូល Main Group រួចបញ្ចប់ (មិនផ្ញើរបាយការណ៍)
        with TelegramClient(StringSession(session_str), api_id, api_hash) as client:
            try:
                client.get_dialogs()
            except Exception as e:
                print(f"⚠️ get_dialogs failed: {e}")
            client.send_message(MAIN_GROUP_ID, announce, parse_mode=None)
            print("📣 Announcement sent to Main Group")
        return

    if SEND_BATTERY_ANNOUNCEMENT:   # Run workflow + battery_announce = 1 → ធ្វើតែ Battery (មិនរត់របាយការណ៍ផ្សេង)
        with TelegramClient(StringSession(session_str), api_id, api_hash) as client:
            try:
                client.get_dialogs()
            except Exception as e:
                print(f"⚠️ get_dialogs failed: {e}")
            run_battery_request(client)
        return

    if os.environ.get("SCHEDULE_CRON", "").strip() in BATTERY_CRONS:   # GitHub schedule 11:35 / 16:35 (ម៉ោងកម្ពុជា) = Battery តែប៉ុណ្ណោះ
        with TelegramClient(StringSession(session_str), api_id, api_hash) as client:
            try:
                client.get_dialogs()
            except Exception as e:
                print(f"⚠️ get_dialogs failed: {e}")
            try:
                run_battery_request(client, report=False)              # ចាប់ Form ចូល Sheet
                run_battery_reminders(client, team_chat_mapping, warning_state, today, now)
            except Exception as e:
                print(f"⚠️ Battery scheduled run failed: {e}")
        save_warning_state(warning_state)
        return

    if os.environ.get("FORCE_LATE") == "1":   # Run workflow ដោយដៃ + ដាក់ force_late = 1 → ផ្ញើរំលឹកចុងខែភ្លាម (មិនរត់របាយការណ៍)
        with TelegramClient(StringSession(session_str), api_id, api_hash) as client:
            try:
                client.get_dialogs()
            except Exception as e:
                print(f"⚠️ get_dialogs failed: {e}")
            prepare_topics(client, task_chat_ids)
            run_late_reminders(client, task_chat_ids, team_chat_mapping, warning_state, today, now)
        return

    if os.environ.get("EVENT_ACTION") == "daily-report-hourly":
        if not (HOURLY_FROM <= now.hour <= HOURLY_TO) and os.environ.get("FORCE_RESEND") != "1":
            print(f"ℹ️ Hourly: outside {HOURLY_FROM}-{HOURLY_TO}h (now {now:%H:%M}) — skip")
            return
        with TelegramClient(StringSession(session_str), api_id, api_hash) as client:
            try:
                client.get_dialogs()
            except Exception as e:
                print(f"⚠️ get_dialogs failed: {e}")
            prepare_topics(client, task_chat_ids)
            run_hourly(client, task_chat_ids, team_chat_mapping, warning_state, today, now)
            try:
                run_battery_request(client, report=False)   # ចាប់ Form Battery ចូល Sheet រាល់ម៉ោង (មិនផ្ញើ Report)
                run_battery_reminders(client, team_chat_mapping, warning_state, today, now)
            except Exception as e:
                print(f"⚠️ Battery hourly failed: {e}")
        save_warning_state(warning_state)
        return

    # ===== ផ្ញើតាមម៉ោងថេរ (GitHub Actions free ចាប់ផ្តើមយឺតមិនទៀង) =====
    # ស្វ័យប្រវត្តិ = schedule របស់ GitHub ឬ ហៅពី cron ខាងក្រៅ (RUN_SOURCE=cron)។ ដំណើរការដោយដៃ = មិនមែនទាំងពីរ។
    is_scheduled = (os.environ.get("GITHUB_EVENT_NAME") == "schedule"
                    or (os.environ.get("GITHUB_EVENT_NAME") == "repository_dispatch"
                        and os.environ.get("EVENT_ACTION") != "daily-report-evening")   # ល្ងាច = ទិន្នន័យទាំងអស់
                    or os.environ.get("RUN_SOURCE") == "cron")
    print(f"ℹ️ Run started {now:%Y-%m-%d %H:%M:%S} (Cambodia) | event={os.environ.get('GITHUB_EVENT_NAME')} "
          f"| source={os.environ.get('RUN_SOURCE') or '-'}")
    # Cron បម្រុង: បើថ្ងៃនេះផ្ញើរួចហើយ ឱ្យរំលង (កុំផ្ញើស្ទួន)
    if is_scheduled and warning_state.get("_last_run") == today.isoformat() and os.environ.get("FORCE_RESEND") != "1":
        print(f"ℹ️ Already sent today ({today}) — skipping duplicate scheduled run")
        return
    # ដំណើរការមុនម៉ោង រួចរង់ចាំដល់ SEND_AT (ឧ. 08:00)។ ដំណើរការដោយដៃ (workflow_dispatch) មិនរង់ចាំទេ។
    send_at = (os.environ.get("SEND_AT") or "").strip()
    if is_scheduled and send_at:
        hh, mm = (int(x) for x in send_at.split(":"))
        wait_s = (now.replace(hour=hh, minute=mm, second=0, microsecond=0) - now).total_seconds()
        if 0 < wait_s <= 90 * 60:
            print(f"ℹ️ Waiting {int(wait_s)}s until {send_at} (Cambodia time) before sending")
            time.sleep(wait_s)
        elif wait_s > 90 * 60 and os.environ.get("FORCE_RESEND") != "1":
            # ដំណើរការស្វ័យប្រវត្តិមុនម៉ោងពេក (ឧ. GitHub cron ពេលយប់) → រំលង កុំផ្ញើរំខានធីមពេលយប់
            print(f"ℹ️ Too early (now {now:%H:%M}, SEND_AT {send_at}) — skip, ផ្ញើនៅ run ក្រោយ")
            return
        else:
            print(f"ℹ️ Not waiting (now {now:%H:%M}, SEND_AT {send_at}) — sending immediately")

    team_rows = {team: [] for team in VALID_TEAMS}
    tally = new_tally()
    team_left = {team: {} for team in VALID_TEAMS}   # {team: {task: Site មិនទាន់ Approved}} សម្រាប់លិខិតប្រចាំខែ
    site_team = {}       # {(task, site): team} សម្រាប់ Report សរុបខែ (WO ក្នុងធីម)
    site_open = []       # [(team, task, site)] Site មិនទាន់ Approved

    # តារាងសង្ខេបល្ងាចតាម Task: ល្ងាចស្វ័យប្រវត្តិផ្ញើ 3 ថ្ងៃម្តង (ដំណើរការដោយដៃ ឬ FORCE_RESEND = ផ្ញើភ្លាម)
    auto_evening = os.environ.get("EVENT_ACTION") == "daily-report-evening"
    EVENING_EVERY_DAYS = int(os.environ.get("EVENING_EVERY_DAYS") or "3")
    _el = warning_state.get("_evening_last")
    evening_sum_due = (not auto_evening or os.environ.get("FORCE_RESEND") == "1" or not _el
                       or (today - date.fromisoformat(_el)).days >= EVENING_EVERY_DAYS)
    if auto_evening and not evening_sum_due:
        print(f"ℹ️ Evening per-task summary: last sent {_el} — ផ្ញើរៀងរាល់ {EVENING_EVERY_DAYS} ថ្ងៃ (រំលងថ្ងៃនេះ)")
    delivery = {}        # code -> {"groups": [...], "sent": n, "failed": n, "no_rows": bool, "fetch_failed": bool}
    unmapped_with_rows = []

    with TelegramClient(StringSession(session_str), api_id, api_hash) as client:
        # StringSession ថ្មីរាល់ដំណើរការ មិនស្គាល់ Group ណាទេ → ទាញបញ្ជី Dialogs ជាមុន ទើបផ្ញើចូល Group បាន
        try:
            client.get_dialogs()
        except Exception as e:
            print(f"⚠️ get_dialogs failed: {e}")
        prepare_topics(client, task_chat_ids)
        reachable = {}
        def can_reach(cid):
            if cid not in reachable:
                try:
                    client.get_input_entity(cid)
                    reachable[cid] = True
                except Exception as e:
                    print(f"❌ រក Group {cid} មិនឃើញ (Chat ID ខុស ឬគណនីនេះមិនមែនជាសមាជិក): {e}")
                    reachable[cid] = False
            return reachable[cid]

        # ១. ស្កេនទាញយកទិន្នន័យពី Sheet ការងារនីមួយៗ (A1, A2, ...)
        # A2 ធ្វើមុនគេ (sorted មានស្ថិរភាព: Task ផ្សេងរក្សាលំដាប់ដើម)
        for task_code, chat_ids in sorted(task_chat_ids.items(), key=lambda kv: kv[0].strip().upper() != "A2"):
            info = delivery.setdefault(task_code, {"groups": list(chat_ids), "sent": 0, "failed": 0,
                                                   "no_rows": False, "fetch_failed": False})
            df_task = fetch_csv(task_code)
            sheet_sub_title = get_task_title_from_sheet(task_code)
            task_title = f"{task_code}. {sheet_sub_title}"
            if df_task is None or df_task.empty:
                info["fetch_failed"] = df_task is None
                print(f"⚠️ Task {task_code}: មិនមានទិន្នន័យ / ទាញ Sheet មិនបាន")
                continue

            cols_to_show = ["Group task", "Branch", "Site name", "Q'ty task/Local task", "Result", "Remark", "Last date record", "History Task", "Team"]
            canon = {c.lower(): c for c in cols_to_show}
            df_task = df_task.rename(columns={c: canon[c.lower().strip()] for c in df_task.columns if c.lower().strip() in canon})
            available_cols = [c for c in cols_to_show if c in df_task.columns]
            tally_task(df_task, task_code, tally)

            if available_cols and "Team" in df_task.columns:
                df_detail = df_task[available_cols].copy()
                df_detail["Team"] = df_detail["Team"].astype(str).str.strip()
                df_detail = df_detail[df_detail["Team"].isin(VALID_TEAMS)]

                if "Site name" in df_detail.columns:
                    df_detail = df_detail[df_detail["Site name"].notna() & (~df_detail["Site name"].astype(str).str.strip().str.lower().isin(["", "nan", "none", "#n/a", "n/a"]))]

                # Run ស្វ័យប្រវត្តិ (ព្រឹក) = យកតែការងារមិនទាន់ Approved; Run ដោយដៃ = យកទិន្នន័យទាំងអស់ (រួមទាំង Approved)
                if is_scheduled and "Result" in df_detail.columns:
                    df_detail = df_detail[df_detail["Result"].astype(str).str.strip().str.lower() != "approved"]

                df_detail = df_detail.fillna("").replace(to_replace=r"^(?i:nan|none|#n/a|n/a)$", value="", regex=True)

                # ផ្ញើការងារមិនទាន់ Approved ទៅកាន់គ្រុប Task នីមួយៗ (Task Chat ID)
                _ad = warning_state.get("_all_done_sent")
                if not isinstance(_ad, dict) or _ad.get("month") != get_start_date(today).isoformat():
                    _ad = {"month": get_start_date(today).isoformat(), "keys": []}   # ខែថ្មី = ចាប់ផ្តើមកត់ត្រាថ្មី
                warning_state["_all_done_sent"] = _ad
                newly_done = []
                # ព្រឹក (ស្វ័យប្រវត្តិ)៖ ផ្ញើ 1 រូប + 1 សារ ក្នុងមួយ Task (គ្រប់ធីមក្នុងតារាងតែមួយ) ជំនួស 1 រូបម្នាក់ៗ
                # A2 ឬតារាងវែង (> COMBINE_MAX_ROWS ជួរ) នៅផ្ញើដាច់តាមធីមដូចដើម
                combined_done = False
                _is_a2 = str(task_code).strip().upper() == "A2"
                _max_rows = int(os.environ.get("COMBINE_MAX_ROWS") or "40")
                if is_scheduled and not _is_a2 and 0 < len(df_detail) <= _max_rows and chat_ids:
                    try:
                        _all_img = f"detail_{task_code}_all.png"
                        dfi.export(style_pending_table(df_detail.sort_values("Team", kind="stable").copy(), f"{task_title} — មិនទាន់ធ្វើ").hide(axis="index"), _all_img, max_rows=-1)
                        _parts, _body = [], []
                        for _t in VALID_TEAMS:
                            _dt = df_detail[df_detail["Team"] == _t]
                            if _dt.empty:
                                continue
                            _parts.append(f"{_t} ({len(_dt)})")
                            _txt = build_pending_list_text(_dt, _t, task_title, show_serial=False)
                            if _txt:
                                _body.append(_txt)
                        _cap = f"⛔ {task_title} — នៅសល់ {len(df_detail)} Site{(' - ' + shift_name) if shift_name else ''}\n" + ", ".join(_parts)
                        if _body:
                            _cap += "\n\n" + "\n".join(_body)
                        _ok_any = False
                        for chat_id in chat_ids:
                            if can_reach(chat_id) and send_with_caption(client, chat_id, _all_img, _cap):
                                info["sent"] += 1
                                _ok_any = True
                            else:
                                info["failed"] += 1
                        if os.path.exists(_all_img):
                            os.remove(_all_img)
                        combined_done = _ok_any
                    except Exception as e:
                        print(f"⚠️ Combined table {task_code} failed ({e}) — ប្រើផ្ញើតាមធីមវិញ")
                for team in VALID_TEAMS:
                    if combined_done:
                        break
                    df_single_team = df_detail[df_detail["Team"] == team].copy()
                    if not df_single_team.empty:
                        # ល្ងាច (All data)៖ អក្សរក្រោមរូបចាប់តែ Site មិនទាន់ Approved; ធីមដែល Approved គ្រប់ ផ្ញើតែម្តងគត់
                        df_pend, _all_done = df_single_team, False
                        if not is_scheduled and "Result" in df_single_team.columns:
                            _ok = df_single_team["Result"].astype(str).str.strip().str.lower() == "approved"
                            df_pend, _all_done = df_single_team[~_ok], bool(_ok.all())
                        _dkey = f"{task_code}|{team}"
                        if not is_scheduled:
                            if _all_done:
                                # Approved គ្រប់ → មិនផ្ញើតារាងលម្អិតទេ; ផ្ញើតារាងសង្ខេប (តាមធីម) ម្តងគត់ ក្រោយចប់ការវិល
                                if _dkey not in _ad["keys"] or os.environ.get("FORCE_RESEND") == "1":
                                    newly_done.append((team, _dkey))
                                continue
                            if _dkey in _ad["keys"]:
                                _ad["keys"].remove(_dkey)                   # មានការងារថ្មីមិនទាន់ធ្វើ → ចាប់ផ្តើមផ្ញើវិញ
                        if not is_scheduled:
                            continue      # ល្ងាច៖ មិនផ្ញើតារាងធីមម្នាក់ៗទេ ផ្ញើតែតារាងសង្ខេបសរុបធីម (ខាងក្រោម)
                        styled_detail = None
                        if styled_detail is None:
                            styled_detail = style_pending_table(df_single_team, f"{task_title} ({team})" + ("" if is_scheduled else " — All data"))
                        img_path = f"detail_{task_code}_{team}.png"
                        dfi.export(styled_detail.hide(axis="index"), img_path, max_rows=-1)

                        pending_text = build_pending_list_text(df_pend, team, task_title, show_serial=(str(task_code).strip().upper() == "A2")) if not df_pend.empty else ""
                        full_caption = (f"ការងារក្រុមមិនទាន់ធ្វើ {team} ({task_title}) - {shift_name}" if is_scheduled
                                        else f"ទិន្នន័យការងារទាំងអស់ {team} ({task_title}){(' - ' + shift_name) if shift_name else ''}")
                        if not is_scheduled:
                            full_caption = ""          # ល្ងាច (All data)៖ ផ្ញើតែរូបតារាង មិនមានអក្សរក្រោម
                        elif pending_text:
                            full_caption += f"\n\n{pending_text}"

                        for chat_id in chat_ids:
                            if can_reach(chat_id) and send_with_caption(client, chat_id, img_path, full_caption):
                                info["sent"] += 1
                                if not is_scheduled and _all_done and _dkey not in _ad["keys"]:
                                    _ad["keys"].append(_dkey)
                            else:
                                info["failed"] += 1
                        if os.path.exists(img_path):
                            os.remove(img_path)

                        # A2: បន្ថែមតារាងម៉ាស៊ីន (Generator) រួមជាមួយ A2 តែ 3 ថ្ងៃម្តងក្នុងមួយធីម — បង្ហាញតែម៉ាស៊ីនមិនទាន់ Approved
                        if str(task_code).strip().upper() == "A2":
                            try:
                                _gs = warning_state.setdefault("_gen_sent", {})
                                _last = _gs.get(team)
                                _due = (not _last) or (today - date.fromisoformat(_last)).days >= 3
                                _pend = df_single_team[~df_single_team["Result"].fillna("").astype(str).str.strip().str.casefold().eq("approved")]
                                if _due and not _pend.empty:
                                    _sty = style_generator_table(_pend, f"{task_title} ({team}) — Generator material", df_all=df_task)
                                    if _sty is not None:
                                        _gimg = f"generator_{team}.png"
                                        dfi.export(_sty.hide(axis="index"), _gimg, max_rows=-1)
                                        _gcap = f"🔧 សម្ភារៈម៉ាស៊ីន (Generator) {team} — នៅសល់ {len(_pend)} ម៉ាស៊ីនមិនទាន់ Approved"
                                        _gok = False
                                        for chat_id in chat_ids:
                                            if can_reach(chat_id) and send_with_caption(client, chat_id, _gimg, _gcap):
                                                _gok = True
                                        if _gok:
                                            _gs[team] = today.isoformat()
                                        if os.path.exists(_gimg):
                                            os.remove(_gimg)
                            except Exception as e:
                                print(f"⚠️ A2 generator table failed ({team}): {e}")

                _tasks_done = _ad.setdefault("tasks", [])    # Task ដែល Approved គ្រប់ ហើយបានប្រកាសម្តងរួច → ឈប់ផ្ញើ
                _task_all_ok = (not df_detail.empty and "Result" in df_detail.columns and
                                bool((df_detail["Result"].astype(str).str.strip().str.lower() == "approved").all()))
                if not _task_all_ok and task_code in _tasks_done:
                    _tasks_done.remove(task_code)                 # មានការងារថ្មីមិនទាន់ធ្វើ → ចាប់ផ្តើមផ្ញើវិញ
                _skip_done = _task_all_ok and task_code in _tasks_done and os.environ.get("FORCE_RESEND") != "1" and auto_evening
                if _skip_done:
                    print(f"ℹ️ {task_code}: Approved គ្រប់ហើយ (បានប្រកាសរួច) — ឈប់ផ្ញើ")
                if not is_scheduled and not df_detail.empty and evening_sum_due and not _skip_done:
                    # តារាងសង្ខេបតាមធីម (ដូចគំរូ B10) — ផ្ញើគ្រប់ការងារទាំងអស់រាល់ល្ងាច
                    try:
                        sum_img = f"summary_{task_code}.png"
                        sum_df = build_task_summary_df(df_detail)
                        dfi.export(style_task_summary(sum_df, task_title).hide(axis="index"), sum_img, max_rows=-1)
                        _rem = {}
                        for _t in VALID_TEAMS:
                            _m = df_detail["Team"] == _t
                            if _m.any() and "Result" in df_detail.columns:
                                _r = int((df_detail.loc[_m, "Result"].astype(str).str.strip().str.lower() != "approved").sum())
                                if _r:
                                    _rem[_t] = _r
                        done_names = ", ".join(t for t in VALID_TEAMS if (df_detail["Team"] == t).any() and t not in _rem)
                        if _rem:
                            cap = task_title + (f"\n✅ ធីមធ្វើរួចហើយ: {done_names}" if done_names else "") + \
                                  "\n⏳ ធីមនៅសល់: " + ", ".join(f"{t} ({n} Site)" for t, n in _rem.items())
                        else:
                            cap = f"{task_title} — ✅ Approved គ្រប់ទាំងអស់ហើយ (គ្រប់ធីម)"
                        ok_sent = False
                        for chat_id in chat_ids:
                            if can_reach(chat_id) and send_title_then_image(client, chat_id, sum_img, cap):
                                info["sent"] += 1; ok_sent = True
                            else:
                                info["failed"] += 1
                        if ok_sent and not _rem and task_code not in _tasks_done:
                            _tasks_done.append(task_code)        # ប្រកាស "Approved គ្រប់" ម្តងគត់ រួចឈប់
                        if ok_sent:
                            for _t, _k in newly_done:
                                if _k not in _ad["keys"]:
                                    _ad["keys"].append(_k)
                        if os.path.exists(sum_img):
                            os.remove(sum_img)
                    except Exception as e:
                        print(f"⚠️ Summary table {task_code} failed: {e}")

            # ប្រមូលទិន្នន័យដើម្បីគណនាសប្តាហ៍ (Weekly Split)
            for team in VALID_TEAMS:
                if "Team" in df_task.columns and "Result" in df_task.columns:
                    df_clean_task = df_task.dropna(subset=["Team"]).copy()
                    df_clean_task["Team"] = df_clean_task["Team"].astype(str).str.strip()
                    df_team = df_clean_task[df_clean_task["Team"] == team].copy()

                    if not df_team.empty and "Site name" in df_task.columns:
                        for _s, _r in zip(df_team["Site name"].astype(str).str.strip().str.upper(), df_team["Result"].fillna("").astype(str).str.strip().str.casefold()):
                            site_team[(str(task_code).strip().upper(), _s)] = team
                            if _r != "approved":
                                site_open.append((team, str(task_code).strip(), _s))
                        groups = split_sites_into_weeks(df_team, task_code)
                        _left = sum(len(w) for w in groups.values()) - sum(approved_count(w) for w in groups.values())
                        if _left > 0:
                            team_left[team][str(task_code).strip()] = _left
                        stats = {}
                        # Result បំពេញតាមលំដាប់សប្តាហ៍: Site ដែល Approved បំពេញ Target សប្តាហ៍ទី 1 មុន
                        # ទើបលើសទៅសប្តាហ៍ទី 2, 3... (មិនរាប់តាមទីតាំង Site ក្នុងបញ្ជីអក្សរក្រម)
                        remaining = sum(approved_count(wdf) for wdf in groups.values())
                        # ការងារសល់ពីសប្តាហ៍ចាស់ (សប្តាហ៍ដែលបានចប់ហើយ) រុញបូកបន្ថែមក្នុង Target សប្តាហ៍បន្ទាប់
                        shortfall = 0
                        for week, week_df in groups.items():
                            carry = shortfall if (week - 1) < current_week else 0
                            w_target = len(week_df) + carry
                            w_result = min(remaining, w_target)
                            remaining -= w_result
                            shortfall = w_target - w_result
                            w_percent = pct(w_result, w_target)
                            stats[week] = {"Target": w_target, "Result": w_result, "Percent": w_percent, "Carry": carry}
                        _total = sum(len(w) for w in groups.values())
                        _cum = sum(approved_count(wdf) for wdf in groups.values())
                        _store = warning_state.setdefault("_plan", {}).setdefault(get_start_date(today).isoformat(), {}).setdefault(team, {}).setdefault(str(task_code).strip(), {})
                        _hist = {k: (v["Target"], v["Result"]) for k, v in stats.items()}
                        _plan = plan_weeks(_store, min(current_week, DEFAULT_WEEKS), _total, _cum, task_weeks(task_code), _hist)
                        team_rows[team].append({"Task": task_code, "Weeks": task_weeks(task_code), "Stats": stats, "Total": _total, "Cum": _cum, "Plan": _plan})

        # ១.១ Task ដែលមានការងារ Team តែគ្មាន Chat ID ក្នុង 'Team chat IDs' (មិនដែលត្រូវបានផ្ញើ)
        extra = [c.strip() for c in (os.environ.get("CHECK_UNMAPPED_TASKS") or ",".join(UNMAPPED_TASK_TABS)).split(",") if c.strip()]
        for code in extra:
            if code in task_chat_ids:
                continue
            df_x = fetch_csv(code)
            tally_task(df_x, code, tally)
            if df_x is None or df_x.empty or "Team" not in df_x.columns or "Site name" not in df_x.columns:
                continue
            ok = df_x["Team"].astype(str).str.strip().isin(VALID_TEAMS) & df_x["Site name"].notna() \
                & ~df_x["Site name"].astype(str).str.strip().str.lower().isin(["", "nan", "none", "#n/a", "n/a"])
            if ok.sum():
                unmapped_with_rows.append((code, int(ok.sum())))

        problems = [f"❌ {c}: ផ្ញើបាន {d['sent']} / បរាជ័យ {d['failed']} (Group {d['groups']})"
                    for c, d in delivery.items() if d["failed"]]
        problems += [f"⚠️ {c}: ទាញ Sheet មិនបាន" for c, d in delivery.items() if d["fetch_failed"]]
        problems += [f"⚠️ {c}: មាន {n} ការងារ Team តែគ្មាន Chat ID ក្នុង 'Team chat IDs'" for c, n in unmapped_with_rows]
        print("===== Delivery summary =====")
        for c, d in delivery.items():
            print(f"  {c}: groups={d['groups']} sent={d['sent']} failed={d['failed']} fetch_failed={d['fetch_failed']}")
        if problems and os.environ.get("SEND_DELIVERY_REPORT", "1") != "0":
            try:
                client.send_message(MAIN_GROUP_ID, "📋 របាយការណ៍ផ្ញើ Task ទៅ Group — ចំណុចត្រូវពិនិត្យ\n" + "\n".join(problems), parse_mode=None)
            except Exception as e:
                print(f"⚠️ Could not send delivery summary: {e}")

        # ២. ផ្ញើតារាងលទ្ធផលសប្តាហ៍ និងរំលឹក (Loop ផ្ញើដាច់ដោយឡែកទៅកាន់គ្រុប Team នីមួយៗ ម្តងមួយធីម)
        for team in VALID_TEAMS:
            items = team_rows.get(team, [])
            team_chat_id = team_chat_mapping.get(team)  # យក Chat ID ផ្ទាល់ខ្លួនរបស់ Team ពី Column A & B

            if auto_evening and not evening_sum_due:
                continue                      # ល្ងាចស្វ័យប្រវត្តិ៖ Weekly Report ធីមក៏ផ្ញើ 3 ថ្ងៃម្តងដែរ
            if not items or not team_chat_id:
                print(f"⚠️ Missing data or chat ID for {team} — skipped weekly report.")
                continue

            # បង្កើតនិងផ្ញើរូបភាពតារាង Weekly Report
            title = f"Weekly Report {team} — Week {min(current_week, DEFAULT_WEEKS)}"
            image_path = f"team_summary_{team}.png"
            dfi.export(style_detail_table(weekly_team_table(items, get_report_month(today), current_week), title).hide(axis="index"), image_path, max_rows=-1)
            send_with_caption(client, team_chat_id, image_path, f"{title}")

            # ពិនិត្យភាគរយសប្តាហ៍បច្ចុប្បន្ន ប្រសិនបើក្រោម 50% ផ្ញើសារ Tag រំលឹក
            target, result, percent = current_week_team_progress(items, current_week)
            mention = TEAM_TELEGRAM_MENTIONS.get(team, TEAM_LEADERS[team])

            if target and percent < REMINDER_THRESHOLD:
                reminder_msg = (
                    f"⚠️ **រំលឹកប្រចាំសប្តាហ៍**\n"
                    f"Dear {'bong ' if _bong(team) else ''}{mention} ({team} — {TEAM_LEADERS[team]})\n"
                    f"លទ្ធផលសប្តាហ៍នេះ៖ {result}/{target} ({percent}%)\n"
                    f"🔻 ភាគរយនៅក្រោម {REMINDER_THRESHOLD}% សូម{'បង' if _bong(team) else ''}បញ្ជាក់ពីមូលហេតុ និងវិធានការកែលម្អជាបន្ទាន់។"
                )
                try:
                    client.send_message(team_chat_id, reminder_msg)
                except Exception as e:
                    print(f"⚠️ Reminder to {team} failed: {e}")

        # ៣. ពិនិត្យ Warning Letter ធ្លាក់ចុះក្រោម 80% ជាប់គ្នា 3 សប្តាហ៍ ផ្ញើចូល Main Group
        candidates = []
        cand_prog = {}
        for team in VALID_TEAMS:
            items = team_rows.get(team, [])
            target, result, percent = current_week_team_progress(items, current_week)
            state = warning_state.setdefault(team, {"low_weeks": 0, "last_counted_week": 0, "draft_sent": False})

            # រាប់ចាប់ពីថ្ងៃសុក្រ (ចៀសវាងថ្ងៃច័ន្ទដែលភាគរយទាបដោយធម្មជាតិ)
            if target and today.weekday() >= 4:
                if percent < WARNING_THRESHOLD:
                    last = int(state.get("last_counted_week", 0))
                    if last < abs_week:
                        # ជាប់គ្នាពិតប្រាកដ: បើរំលងសប្តាហ៍ → ចាប់ផ្តើមរាប់ពី 1 វិញ
                        state["low_weeks"] = state["low_weeks"] + 1 if last == abs_week - 1 else 1
                        state["last_counted_week"] = abs_week
                    if state["low_weeks"] >= 3 and not state.get("draft_sent", False):
                        candidates.append(team)
                        cand_prog[team] = (target, result, percent)
                else:
                    state["low_weeks"] = 0
                    state["draft_sent"] = False

        # ៣.១ ទាំងសប្តាហ៍គ្មានលទ្ធផលសោះ (0%) → ចេញលិខិតព្រមានមេធីមភ្លាម (ពិនិត្យចាប់ពីថ្ងៃសុក្រ ម្តងក្នុងមួយសប្តាហ៍)
        reasons = {}
        zero_teams = []
        for team in VALID_TEAMS:
            items = team_rows.get(team, [])
            target, result, percent = current_week_team_progress(items, current_week)
            state = warning_state.setdefault(team, {"low_weeks": 0, "last_counted_week": 0, "draft_sent": False})
            if target and result == 0 and today.weekday() >= 4 and state.get("zero_sent_week") != abs_week:
                zero_teams.append(team)
                reasons[team] = f"No result at all for the whole of Week {current_week} (0/{target}, 0%)."
                cand_prog[team] = (target, result, percent)

        letter_teams = list(dict.fromkeys(candidates + zero_teams))
        if letter_teams:
            for t in candidates:
                reasons.setdefault(t, None)
            path = make_warning_letter_docx(letter_teams, cand_prog, today, current_week, reasons)
            if send_with_caption(client, MAIN_GROUP_ID, path,
                                 f"⚠️ សេចក្តីព្រាងលិខិតព្រមាន (ក្រុមក្រោម {WARNING_THRESHOLD}% ជាប់គ្នា 3 សប្តាហ៍ ឬគ្មានលទ្ធផលទាំងសប្តាហ៍)"):
                for team in candidates:
                    warning_state[team]["draft_sent"] = True
                for team in zero_teams:
                    warning_state[team]["zero_sent_week"] = abs_week

    # ៥. របាយការណ៍សរុបប្រចាំសប្តាហ៍ (PDF) ថ្ងៃសៅរ៍ព្រឹក (Run ស្វ័យប្រវត្តិ) ផ្ញើចូល Main Group
        if ((today.weekday() == 5 and is_scheduled) or os.environ.get("FORCE_SAT_REPORT") == "1") \
                and warning_state.get("_sat_report") != today.isoformat():
            try:
                pdf = render_pdf(build_saturday_html(tally, weekly_records(today), today), f"report_summary_{today.isoformat()}.pdf")
                if send_with_caption(client, MAIN_GROUP_ID, pdf, f"📊 របាយការណ៍ការងារ Power CHA — សរុបតាមធីម ({today:%d/%m/%Y})"):
                    warning_state["_sat_report"] = today.isoformat()
            except Exception as e:
                print(f"⚠️ Saturday report failed: {e}")

        # ៥.១ ល្ងាចថ្ងៃអាទិត្យ: ធីមណាសប្តាហ៍នេះធ្វើក្រោម 80% ផ្ញើបញ្ជីចូល Main Group សម្រាប់ប្រជុំថ្ងៃច័ន្ទ
        if ((today.weekday() == 6 and os.environ.get("EVENT_ACTION") == "daily-report-evening") or os.environ.get("FORCE_SUN_REPORT") == "1") \
                and warning_state.get("_sun_report") != today.isoformat():
            low = []
            for team in VALID_TEAMS:
                target, result, percent = current_week_team_progress(team_rows.get(team, []), current_week)
                if target and percent < WARNING_THRESHOLD:
                    low.append((team, result, target, percent))
            try:
                if low:
                    lines = [f"📌 សរុបសប្តាហ៍ទី {min(current_week, DEFAULT_WEEKS)} — ធីមដែលធ្វើក្រោម {WARNING_THRESHOLD}%",
                             "សូមត្រៀមពន្យល់មូលហេតុ និងវិធានការកែលម្អ ក្នុងកិច្ចប្រជុំថ្ងៃច័ន្ទ៖"]
                    for team, result, target, percent in low:
                        lines.append(f"• {team} {_bong(team)}{TEAM_TELEGRAM_MENTIONS.get(team, '')} ({TEAM_LEADERS[team]}): {result}/{target} ({percent}%)")
                    _txt = "\n".join(lines)
                    client.send_message(MAIN_GROUP_ID, _txt, parse_mode=None)
                # របាយការណ៍ប្រជុំប្រចាំសប្តាហ៍ (តារាងរូបភាព + ការងារនៅសល់) — ផ្ញើរាល់សប្តាហ៍ចូល Main Group
                try:
                    wk = min(current_week, DEFAULT_WEEKS)
                    mrows, ranked = [], []
                    for team in VALID_TEAMS:
                        its = team_rows.get(team, [])
                        mt = sum(int(i.get("Total", 0) or 0) for i in its)
                        md = sum(int(i.get("Cum", 0) or 0) for i in its)
                        wt, wr, wp = current_week_team_progress(its, current_week)
                        ranked.append((pct(md, mt), team, mt, md, wt, wr, wp))
                    ranked.sort(reverse=True)
                    for n, (mp, team, mt, md, wt, wr, wp) in enumerate(ranked, 1):
                        mrows.append({"No.": n, "Team": team, "Leader": TEAM_LEADERS[team], "Month Target": mt, "Approved": md,
                                      "Remain": max(mt - md, 0), "Month %": f"{mp}%", f"Week {wk} Target": wt or "—",
                                      f"Week {wk} Result": wr if wt else "—", f"Week {wk} %": f"{wp}%" if wt else "—"})
                    mdf = pd.DataFrame(mrows)
                    mimg = f"meeting_{today.isoformat()}.png"
                    dfi.export(style_detail_table(mdf, f"Meeting Report — Week {wk} ({today:%d/%m/%Y})").hide(axis="index"), mimg, max_rows=-1)
                    cap = [f"📋 របាយការណ៍ប្រជុំប្រចាំសប្តាហ៍ទី {wk} ({today:%d/%m/%Y})", "ការងារនៅសល់តាមធីម៖"]
                    for team in VALID_TEAMS:
                        left = team_left.get(team) or {}
                        if left:
                            cap.append(f"• {team}: " + ", ".join(f"{k} ({v})" for k, v in sorted(left.items())))
                    send_title_then_image(client, MAIN_GROUP_ID, mimg, cap[0])
                    # ធីមដែលមាន Task គ្មាន Result សប្តាហ៍នេះ → ដាក់ក្នុងកិច្ចប្រជុំ
                    nores = []
                    for team in VALID_TEAMS:
                        _nr = tasks_without_result(team_rows.get(team, []), current_week)
                        if _nr:
                            nores.append(f"• {team} {_bong(team)}{TEAM_TELEGRAM_MENTIONS.get(team, '')} ({TEAM_LEADERS[team]}): " + ", ".join(f"{k} (Target {t})" for k, t in _nr))
                    if nores:
                        _send_long(client, MAIN_GROUP_ID, "\n".join([f"⛔ ការងារដែលគ្មាន Result សប្តាហ៍ទី {wk} — ត្រូវពន្យល់ក្នុងកិច្ចប្រជុំថ្ងៃច័ន្ទ៖"] + nores))
                    if len(cap) > 1:   # បញ្ជីការងារនៅសល់ វែងលើស 1000 តួអក្សរ (Caption កំណត់) → ផ្ញើជាសារអក្សរដាច់ដោយឡែក ឱ្យគ្រប់ទាំង ៧ ធីម
                        _send_long(client, MAIN_GROUP_ID, "\n".join(cap[1:]))
                except Exception as e:
                    print(f"⚠️ Meeting report failed: {e}")
                warning_state["_sun_report"] = today.isoformat()
            except Exception as e:
                print(f"⚠️ Sunday low-team report failed: {e}")

        # ៥.២ Battery Request (Starter/Charger Battery) — ផ្ញើសារជូនដំណឹង + ស្កេនចាប់ Form ឆ្លើយតបក្នុងគ្រុប
        try:
            run_battery_request(client)
        except Exception as e:
            print(f"⚠️ Battery Request failed: {e}")

    # ៤. លិខិតព្រមានប្រចាំខែ: ថ្ងៃចុងខែ ក្រុមណាមានការងារមិនទាន់ចប់ក្នុងខែ រុញទៅខែក្រោយ ម្តងក្នុងមួយខែ
        # ផ្ញើតែនៅ Run ល្ងាច (ទិន្នន័យចុងថ្ងៃ) ថ្ងៃចុងខែ
        month_end = (today + timedelta(days=1)).day == 1 and (os.environ.get("EVENT_ACTION") == "daily-report-evening" or os.environ.get("MONTHLY_ANYTIME") == "1")
        if month_end and warning_state.get("_monthly_sent") != today.strftime("%Y-%m") and any(team_left.values()):
            mpath = make_monthly_letter(team_left, today)
            if mpath and send_with_caption(client, MAIN_GROUP_ID, mpath,
                                           f"⚠️ សេចក្តីព្រាងលិខិតព្រមានប្រចាំខែ {today:%B %Y} (ការងារមិនចប់ក្នុងខែ រុញទៅខែក្រោយ)"):
                warning_state["_monthly_sent"] = today.strftime("%Y-%m")

    # ៥. Report សរុបខែ (ការងារ + WO Close) ចូល Main Group៖ ល្ងាចថ្ងៃចុងខែ ឬបង្ខំដោយ MONTH_REPORT=1
    try:
        _force_m = (os.environ.get("MONTH_REPORT") or "").strip() in ("1", "true", "True")
        _m_end = (today + timedelta(days=1)).day == 1 and os.environ.get("EVENT_ACTION") == "daily-report-evening"
        if (_force_m or _m_end) and (_force_m or warning_state.get("_month_report") != today.strftime("%Y-%m")):
            _img, _cap = build_month_report(team_rows, site_team, site_open, today)
            _head, _, _body = _cap.partition("\n\n")
            _lines = _cap.split("\n")
            _short = "\n".join(_lines[:3])
            _rest = "\n".join(_lines[3:])
            if send_with_caption(client, MAIN_GROUP_ID, _img, _short):
                if _rest:
                    for _i in range(0, len(_rest), 3500):
                        client.send_message(MAIN_GROUP_ID, _rest[_i:_i + 3500], parse_mode=None)
                if not _force_m:
                    warning_state["_month_report"] = today.strftime("%Y-%m")
    except Exception as e:
        print(f"⚠️ Month report failed: {e}")

    if auto_evening and evening_sum_due:
        warning_state["_evening_last"] = today.isoformat()      # ល្ងាចបានផ្ញើតារាងសង្ខេបតាម Task → ចាំ 3 ថ្ងៃទៀត
    if is_scheduled:
        warning_state["_last_run"] = today.isoformat()
    save_warning_state(warning_state)

if __name__ == "__main__":
    main()
