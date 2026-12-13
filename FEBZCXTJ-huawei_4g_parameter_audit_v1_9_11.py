# -*- coding: utf-8 -*-
"""
Huawei 4G parameter audit — identification only.
Version: v1.9.11 — v1.9.10 fixes kept; dynamic baseline format (Band + TxRxMode) unchanged. Correction file: the same CME parameter's bit columns now sit side by side (grouped by Parameter Name, then Parameter ID) in both the Existing and Target blocks.

Spyder: open this file and run (F5). Edit INPUT_DIR / OUTPUT_DIR if needed.

Inputs (inside INPUT_DIR)
  Standard Parameter Baseline.xlsx
  Required Site and Parameters.xlsx
  Dump\\  or Input\\ root : .xlsx / .csv  (one MO, many MO, or combined workbook)

Scope
  SiteList.Check Sanity = Yes
  Parameter List.Parameter Check = Yes
  Dump columns that are not in the baseline are ignored.
  Adding a baseline column or a Required "Yes" row does not need a script change.

Match
  Dump sheet is chosen by parameter-name overlap, not by MO sheet name
  (SCCFREQCFG <-> SCC Frequency Configuration).
  Dump header units "(dBm)" / "(%)" and a leading "*" are ignored.
  "*" columns are instance keys, not parameters.
  Bitmap parameters are BIT@PARENT. The dump column is the parent name.
"""

from __future__ import annotations

import os
import re
import time
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SCRIPT_VERSION = "v1.9.11"

# ---------------------------------------------------------------------------
# Paths. Spyder e ei dui line e nijer folder boshao.
# ---------------------------------------------------------------------------
INPUT_DIR = Path(os.environ.get(
    "AUDIT_INPUT",
    r"D:\Python Codes Files\Huawei Parameter Compariosn & Audit\4G\Input",
))
OUTPUT_DIR = Path(os.environ.get(
    "AUDIT_OUTPUT",
    r"D:\Python Codes Files\Huawei Parameter Compariosn & Audit\4G\Output",
))

BASELINE_NAME = "Standard Parameter Baseline.xlsx"
REQUIRED_NAME = "Required Site and Parameters.xlsx"
AIRPORT_NAME = "Airport Strategy.xlsx"
DUMP_SUBDIR = "Dump"

# True = only Parameter Check = Yes. False = every baseline parameter.
COMPARE_ONLY_REQUIRED = True

# Cell Downlink EARFCN -> layer. Used only if the cell name has no L09/L18/L21/L26 token.
# This sample: 1399 LA = L18, 426 L21 = L21, 3690 L09 = L09, 40742 L26 = L26.
EARFCN_LAYER = {
    1399: "L18",
    426: "L21",
    3690: "L09",
    40742: "L26",
    40940: "L26",
    41138: "L26",
    41336: "L26",
}
# Cell name token -> layer, used when EARFCN is missing.
NAME_LAYER = {"L09": "L09", "L9": "L09", "L18": "L18", "L21": "L21", "L26": "L26"}
# L26 carrier tag in baseline Band, not the cell name suffix.
# 40742 C1, 40940 C2, 41138 C3, 41336 C4. Change here if EARFCN moves.
L26_CARRIER = {"40742": "C1", "40940": "C2", "41138": "C3", "41336": "C4"}
MM_TOKENS = ("32T32R", "32R32T", "64T64R", "MASSIVE")
LAYERS = ["L18", "L21", "L26", "L09"]
MM_LAYERS = ["L18", "L21"]

# REMARKS removed: it must stay kind="remarks" for PA-branch baseline row selection.
SKIP_BASELINE_MML = {"MML PARA NAME", "CME NAME", "SCRIPT", "NE NAME"}

HEADER_ALIAS = {
    "QCI": "QOSCLASSIDENTIFIER",
    "RLCPDCPPARAGROUPID": "RLCPDCPPARAMETERGROUPID",
    "DLEARFCN": "DOWNLINKEARFCN",
}


def header_alias_keys(norm: str) -> list[str]:
    """Abbreviated and spelled-out forms of one header, e.g. DlSchSwitch <-> DL schedule switch."""
    keys = [norm]
    short = norm.replace("ALGORITHM", "ALGO").replace("SCHEDULE", "SCH").replace("EXTENSION", "EXT")
    if short != norm:
        keys.append(short)
    long = re.sub(r"ALGO(?!RITHM)", "ALGORITHM", norm)
    long = re.sub(r"SCH(?!EDULE)", "SCHEDULE", long)
    long = re.sub(r"EXT(?!ENSION)", "EXTENSION", long)
    if long != norm:
        keys.append(long)
    return keys


def build_norm_headers(headers: list[str]) -> dict:
    norm_headers = {}
    for header in headers:
        if not header:
            continue
        for key in header_alias_keys(norm_text(header)):
            norm_headers.setdefault(key, header)
    return norm_headers


def dump_header_for(token: str, dump_headers_norm: dict) -> str:
    header = dump_headers_norm.get(token)
    if header:
        return header
    alias = HEADER_ALIAS.get(token)
    return dump_headers_norm.get(alias, "") if alias else ""


def norm_text(value) -> str:
    text = "" if value is None else str(value)
    text = text.replace("\xa0", " ").replace("_x000D_", " ")
    text = re.sub(r"\([^)]*\)", " ", text)
    text = text.replace("*", " ")
    text = re.sub(r"[^A-Za-z0-9]+", "", text)
    return text.upper()


def norm_layer(value) -> str:
    token = norm_text(value)
    if token in {"L9", "L09"}:
        return "L09"
    if token in {"L18", "L21", "L26", "TDD"}:
        return token
    return token


def display_value(value) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = str(value).strip()
    if text.lower() in {"nan", "none"}:
        return ""
    if re.fullmatch(r"-?\d+\.0", text):
        return text[:-2]
    return text


def same_value(left, right) -> bool:
    a = display_value(left)
    b = display_value(right)
    if norm_text(a) == norm_text(b):
        return True
    try:
        return float(a) == float(b)
    except ValueError:
        return False


def bit_key(name: str) -> str:
    token = norm_text(name)
    return re.sub(r"0X0+", "0X", token)


def parse_bitmap(value) -> dict:
    """BLINDHO_DELNCELCTRL-1&UTRAN_DELERRORNCELL-0 -> {name: '1'}."""
    text = display_value(value)
    found = {}
    for part in re.split(r"[&,]", text):
        part = part.strip()
        match = re.fullmatch(r"([A-Za-z0-9_]+)\s*-\s*([01])", part)
        if match:
            found[bit_key(match.group(1))] = match.group(2)
    return found


def is_yes(value) -> bool:
    return display_value(value).lower() == "yes"


def find_input_file(folder: Path, name: str) -> Path:
    direct = folder / name
    if direct.exists():
        return direct
    matches = list(folder.rglob(name))
    if matches:
        return matches[0]
    raise FileNotFoundError(f"{name} not found under {folder}")


def dump_files(folder: Path) -> list[Path]:
    dump_root = folder / DUMP_SUBDIR
    roots = [dump_root] if dump_root.exists() else [folder]
    found = []
    seen = set()
    for root in roots:
        if not root.exists():
            continue
        for path in root.rglob("*"):
            if not path.is_file():
                continue
            if path.suffix.lower() not in {".xlsx", ".xls", ".csv"}:
                continue
            if path.name in {BASELINE_NAME, REQUIRED_NAME, AIRPORT_NAME}:
                continue
            if path.name.startswith("~$"):
                continue
            key = str(path.resolve()).lower()
            if key in seen:
                continue
            seen.add(key)
            found.append(path)
    return found


def table_from_frame(frame: pd.DataFrame) -> tuple[list[str], pd.DataFrame]:
    """Return headers and data. Supports Huawei 2-row CME exports."""
    preview = frame.head(2).fillna("")
    row0 = [display_value(v) for v in preview.iloc[0].tolist()] if len(preview) else []
    row1 = [display_value(v) for v in preview.iloc[1].tolist()] if len(preview) > 1 else []
    star_count = sum(1 for value in row1 if value.startswith("*"))
    named_count = sum(1 for value in row1 if value)
    if star_count or (named_count >= 3 and sum(1 for value in row0 if value) <= 3):
        headers = row1
        data = frame.iloc[2:].copy()
    else:
        headers = row0
        data = frame.iloc[1:].copy()
    headers = [display_value(h) for h in headers]
    # drop empty trailing headers
    while headers and not headers[-1]:
        headers.pop()
    data = data.iloc[:, : len(headers)]
    data.columns = headers
    data = data.dropna(how="all")
    return headers, data


def parameter_ids(frame: pd.DataFrame, headers: list[str]) -> dict:
    """Use a Parameter ID row when the dump has one. Empty until that row exists."""
    found = {}
    for _, raw in frame.head(4).iterrows():
        values = [display_value(v) for v in raw.tolist()]
        if not values or norm_text(values[0]) not in {"PARAMETERID", "PARAMETER ID"}:
            continue
        for index, header in enumerate(headers):
            if index < len(values) and values[index]:
                found[norm_text(header)] = values[index]
    return found


def read_table(path: Path, sheet: str | None = None) -> tuple[list[str], pd.DataFrame]:
    if path.suffix.lower() == ".csv":
        frame = pd.read_csv(path, header=None, dtype=str, keep_default_na=False)
    else:
        frame = pd.read_excel(path, sheet_name=sheet, header=None, dtype=str)
    return table_from_frame(frame)


def load_areas(path: Path) -> set[str]:
    book = pd.ExcelFile(path)
    sheet = next((name for name in book.sheet_names if norm_text(name) in {"AREA", "AREANAME"}), None)
    if not sheet:
        return {"DHAKA"}
    frame = pd.read_excel(path, sheet_name=sheet, dtype=str)
    if frame.empty:
        return {"DHAKA"}
    selected = set()
    for _, row in frame.iterrows():
        area = display_value(row.iloc[0])
        flag = display_value(row.iloc[1]) if len(row) > 1 else ""
        if area and is_yes(flag):
            selected.add(area.upper())
    return selected or {"DHAKA"}


def load_required(path: Path) -> tuple[list[str], pd.DataFrame]:
    sites = pd.read_excel(path, sheet_name="SiteList", dtype=str)
    params = pd.read_excel(path, sheet_name="Parameter List", dtype=str)
    site_col = sites.columns[0]
    flag_col = sites.columns[1]
    selected = [
        display_value(v)
        for v, flag in zip(sites[site_col], sites[flag_col])
        if is_yes(flag) and display_value(v)
    ]
    params = params.dropna(how="all")
    if COMPARE_ONLY_REQUIRED and "Parameter Check" in params.columns:
        params = params[params["Parameter Check"].map(is_yes)].copy()
    return selected, params.reset_index(drop=True)


def load_baseline(path: Path) -> tuple[pd.DataFrame, dict]:
    book = pd.ExcelFile(path)
    summary = pd.read_excel(book, "Summary", dtype=str)
    sheets = {}
    for sheet in book.sheet_names:
        if sheet in {"Summary", "Meaning", "Strategy"}:
            continue
        frame = pd.read_excel(book, sheet, header=None, dtype=str)
        if frame.empty or len(frame) < 2:
            continue
        cme = [display_value(v) for v in frame.iloc[0].tolist()]
        mml = [display_value(v) for v in frame.iloc[1].tolist()]
        width = max(len(cme), len(mml))
        cme += [""] * (width - len(cme))
        mml += [""] * (width - len(mml))
        data = frame.iloc[2:].copy()
        data = data.iloc[:, :width]
        data.columns = [f"c{i}" for i in range(width)]
        data = data.dropna(how="all")
        columns = []
        for index, (cme_name, mml_name) in enumerate(zip(cme, mml)):
            if norm_text(mml_name) in SKIP_BASELINE_MML and norm_text(cme_name) in {"", "CMENAME"}:
                kind = "skip"
            elif norm_text(mml_name) == "SCRIPT" or norm_text(cme_name) == "SCRIPT":
                kind = "script"
            elif "BAND" in norm_text(mml_name) and "TX" in norm_text(mml_name):
                kind = "layer_pa"
            elif norm_text(mml_name) in {"BAND", "SBAND", "SOURCEBAND", "CELLFREQBAND"} or norm_text(cme_name) in {"BAND", "SBAND"}:
                kind = "layer"
            elif norm_text(mml_name) in {"TXRXMODE", "CELLTXRXMODE"} or norm_text(cme_name) in {"TXRXMODE", "CELLTXRXMODE"}:
                kind = "txrx"
            elif norm_text(mml_name) == "AREA" or norm_text(cme_name) == "AREA":
                kind = "area"
            elif norm_text(mml_name) == "REMARKS" or norm_text(cme_name) == "REMARKS":
                kind = "remarks"
            elif norm_text(mml_name) in {"NENAME", "LOCALCELLID"}:
                kind = "key"
            elif cme_name or mml_name:
                kind = "value"
            else:
                kind = "skip"
            columns.append({
                "index": index,
                "cme": cme_name,
                "mml": mml_name,
                "kind": kind,
                "norm_cme": norm_text(cme_name),
                "norm_mml": norm_text(mml_name),
            })
        sheets[sheet] = {"columns": columns, "data": data, "norm": norm_text(sheet)}
    return summary, sheets


def load_dumps(paths: list[Path]) -> list[dict]:
    tables = []
    for path in paths:
        if path.suffix.lower() == ".csv":
            headers, data = read_table(path)
            tables.append({
                "source": path.name,
                "sheet": path.stem,
                "headers": headers,
                "data": data,
                "norm_headers": build_norm_headers(headers),
            })
            print(f"  dump {path.name}: {len(data)} rows, {len(headers)} cols")
            continue
        book = pd.ExcelFile(path)
        for sheet in book.sheet_names:
            if sheet.lower() in {"cover", "comments", "summaryres"}:
                continue
            frame = pd.read_excel(book, sheet, header=None, dtype=str)
            if frame.empty:
                continue
            headers, data = table_from_frame(frame)
            if not headers or data.empty:
                continue
            tables.append({
                "source": path.name,
                "sheet": sheet,
                "headers": headers,
                "data": data,
                "norm_headers": build_norm_headers(headers),
                "param_ids": parameter_ids(frame, headers),
            })
        print(f"  dump {path.name}: {len(book.sheet_names)} sheets")
    return tables


def site_column(headers: list[str]) -> str | None:
    for header in headers:
        token = norm_text(header)
        if token in {"ENODEBNAME", "NENAME", "SITENAME", "GNODEBNAME", "NODENAME"}:
            return header
    return None


def cell_column(headers: list[str]) -> str | None:
    for header in headers:
        token = norm_text(header)
        if token in {"LOCALCELLID", "LOCALCELL", "CELLID"} and "PHYSICAL" not in token:
            return header
    return None


def normalize_site_code(name) -> str:
    text = display_value(name).upper().split("_")[0].split("-")[0].split(" ")[0]
    match = re.match(r"^([A-Z]{2,5}\d{2,4})", text)
    if match:
        return match.group(1)
    return text[:7] if len(text) >= 7 else text


def layer_from_name(cell_name: str) -> str:
    """Band is after the site code. DHGUL09L18A is L18, not L09 from the site code."""
    text = display_value(cell_name).upper().split("_")[0]
    site = normalize_site_code(text)
    suffix = text[len(site):] if text.startswith(site) else text
    for token in ("L09", "L18", "L21", "L26"):
        if token in suffix:
            return token
    if re.search(r"^L?[A-Z]\d*$", suffix):
        return "L18"
    return ""


def build_cell_index(tables: list[dict]) -> dict:
    """(site, local cell id) -> layer, mm, cell name, earfcn."""
    index = {}
    for table in tables:
        headers = table["norm_headers"]
        name_col = headers.get("CELLNAME") or headers.get("ENODEBNAME")
        # Cell MO has both eNodeB Name and Cell Name
        site_col = None
        cell_name_col = None
        local_col = None
        earfcn_col = None
        band_col = None
        tx_col = None
        for header in table["headers"]:
            token = norm_text(header)
            if token == "ENODEBNAME":
                site_col = header
            elif token == "CELLNAME":
                cell_name_col = header
            elif token == "LOCALCELLID":
                local_col = header
            elif token in {"DOWNLINKEARFCN", "DLEARFCN"}:
                earfcn_col = header
            elif token == "FREQBAND":
                band_col = header
            elif "TRANSMISSIONANDRECEPTION" in token or token in {"TXRXMODE", "CELLTXRXMODE"}:
                tx_col = header
        if not (site_col and local_col and cell_name_col):
            continue
        for _, row in table["data"].iterrows():
            site = normalize_site_code(row.get(site_col))
            local_id = display_value(row.get(local_col))
            if not site or not local_id:
                continue
            cell_name = display_value(row.get(cell_name_col)) if cell_name_col else ""
            earfcn_text = display_value(row.get(earfcn_col)) if earfcn_col else ""
            layer = layer_from_name(cell_name)
            if not layer:
                try:
                    layer = EARFCN_LAYER.get(int(float(earfcn_text)), "")
                except ValueError:
                    layer = ""
            tx = display_value(row.get(tx_col)).upper() if tx_col else ""
            mm = any(token in tx for token in MM_TOKENS)
            index[(site.upper(), local_id)] = {
                "layer": layer or "UNMAPPED",
                "mm": mm,
                "cell_name": cell_name,
                "earfcn": earfcn_text,
                "freq_band": display_value(row.get(band_col)) if band_col else "",
                "txrx": tx,
            }
    return index



EARFCN_BAND = {"1399": "3", "426": "1", "3690": "8", "40742": "41", "40940": "41", "41138": "41", "41336": "41"}
BAND_LAYER = {"3": "L18", "1": "L21", "8": "L09", "41": "L26", "L18": "L18", "L21": "L21", "L09": "L09", "L9": "L09", "L26": "L26"}


def load_airport(folder: Path) -> dict:
    empty = {"sites": set(), "rows": {}, "path": ""}
    try:
        path = find_input_file(folder, AIRPORT_NAME)
    except FileNotFoundError:
        return empty
    book = pd.ExcelFile(path)
    sites = set()
    if "Airport Site List" in book.sheet_names:
        frame = pd.read_excel(path, sheet_name="Airport Site List")
        sites = {display_value(v).upper() for v in frame.iloc[:, 0] if display_value(v)}
    rows = {}
    for sheet in book.sheet_names:
        if sheet == "Airport Site List":
            continue
        frame = pd.read_excel(path, sheet_name=sheet, header=None, dtype=str)
        if frame.empty or len(frame) < 3:
            continue
        mml = [display_value(v) for v in frame.iloc[1].tolist()]
        parsed = []
        for _, raw in frame.iloc[2:].iterrows():
            values = [display_value(v) for v in raw.tolist()]
            if not any(values):
                continue
            item = {"layer": "", "remarks": "", "earfcn": "", "params": {}}
            for index, name in enumerate(mml):
                if index >= len(values) or not name:
                    continue
                token = norm_text(name)
                value = values[index]
                if token in {"CELLFREQBAND", "FREQBAND", "BAND", "SBAND"}:
                    item["layer"] = norm_layer(value)
                elif token == "REMARKS":
                    item["remarks"] = value
                elif token in {"DLEARFCN", "DOWNLINKEARFCN"}:
                    item["earfcn"] = value
                elif token not in {"CELLFDDTDDIND", "NENAME", "LOCALCELLID", "SCENARIO"}:
                    item["params"][token] = value
            if item["params"]:
                parsed.append(item)
        rows[norm_text(sheet)] = parsed
        print(f"  airport {sheet}: {len(parsed)} rows")
    return {"sites": sites, "rows": rows, "path": str(path)}


def airport_expected(airport: dict, mo: str, pid: str, cell_info: dict, dump_row, dump_headers) -> str:
    parsed = airport.get("rows", {}).get(norm_text(mo), [])
    if not parsed:
        return ""
    layer = norm_layer(cell_info.get("layer", ""))
    target = ""
    for token in ("DOWNLINKEARFCN", "DLEARFCN"):
        header = dump_headers.get(token)
        if header:
            target = display_value(dump_row.get(header))
            if target:
                break
    site_type = display_value(cell_info.get("site_type")).upper() or "OUTDOOR"
    candidates = parsed
    if any(row["layer"] for row in candidates) and layer:
        kept = [row for row in candidates if row["layer"] == layer]
        if kept:
            candidates = kept
    if any(row["earfcn"] for row in candidates) and target:
        kept = [row for row in candidates if row["earfcn"] == target]
        if kept:
            candidates = kept
    if any(row["remarks"] for row in candidates):
        kept = [row for row in candidates if site_type in row["remarks"].upper()]
        if kept:
            candidates = kept
        else:
            kept = [row for row in candidates if "OUTDOOR" in row["remarks"].upper() or not row["remarks"]]
            if kept:
                candidates = kept
    token = norm_text(pid.split("@")[-1])
    bit = pid.split("@")[0] if "@" in pid else ""
    for row in candidates:
        value = row["params"].get(token, "")
        if not value:
            continue
        if bit:
            bits = parse_bitmap(value)
            found = bits.get(bit_key(bit))
            if found is not None:
                return found
        return value
    return ""


def pick_dump_table(param_norms: set[str], tables: list[dict]) -> dict | None:
    best = None
    best_score = 0
    for table in tables:
        score = len(param_norms & set(table["norm_headers"]))
        if score > best_score:
            best = table
            best_score = score
    return best if best_score else None


def baseline_sheet_for(mo: str, sheets: dict, param_norms: set[str]) -> dict | None:
    direct = sheets.get(mo) or sheets.get(mo.upper())
    if direct:
        return direct
    target = norm_text(mo)
    for sheet, payload in sheets.items():
        if payload["norm"] == target:
            return payload
    best = None
    best_score = 0
    for payload in sheets.values():
        names = {col["norm_cme"] for col in payload["columns"]} | {col["norm_mml"] for col in payload["columns"]}
        score = len(param_norms & names)
        if score > best_score:
            best = payload
            best_score = score
    return best


def column_by_norm(table: dict, token: str) -> str | None:
    return table["norm_headers"].get(token)


def baseline_rows(payload: dict) -> list[dict]:
    rows = []
    columns = payload["columns"]
    for _, raw in payload["data"].iterrows():
        item = {}
        empty = True
        for col in columns:
            value = raw.iloc[col["index"]] if col["index"] < len(raw) else None
            text = display_value(value)
            item[col["index"]] = text
            if text and col["kind"] != "skip":
                empty = False
        if not empty:
            rows.append(item)
    return rows


def pa_branch(txrx: str) -> str:
    token = norm_text(txrx)
    if any(part in token for part in ("32T32R", "32R32T", "64T64R", "MASSIVE")):
        return "MM"
    if "4T4R" in token:
        return "4T4R"
    if any(part in token for part in ("2T2R", "2T4R", "1T1R", "2T1T")):
        return "2T1T"
    return ""


def carrier_tag(earfcn) -> str:
    return L26_CARRIER.get(display_value(earfcn), "")


def pa_token_match(text: str, branch: str) -> bool:
    """Baseline TxRxMode text compatible with the cell's PA branch."""
    token = norm_text(text)
    if branch == "MM":
        return any(part in token for part in ("32T32R", "32R32T", "64T64R", "MASSIVE"))
    if branch == "4T4R":
        return "4T4R" in token
    if branch == "2T1T":
        return any(part in token for part in ("2T2R", "2T4R", "1T1R", "2T1T"))
    return False


def carrier_tags(text: str) -> set[str]:
    """Carrier tags incl. the shorthand "(C1,2,3)" where C2/C3 are bare digits."""
    tags: set[str] = set()
    for group in re.findall(r"\(([^()]*)\)", text):
        prefix = False
        for token in group.split(","):
            token = token.strip().upper()
            if re.fullmatch(r"C[1-4]", token):
                prefix = True
                tags.add(token)
            elif prefix and re.fullmatch(r"[1-4]", token):
                tags.add(f"C{token}")
    if not tags:
        tags = set(re.findall(r"C[1-4]", text))
    return tags


def band_match(band_text: str, layer: str, carrier: str) -> bool:
    text = display_value(band_text).upper().replace("L9", "L09")
    if layer == "L09":
        layer_ok = "L09" in text or re.search(r"\bL9\b", display_value(band_text).upper())
    else:
        layer_ok = layer in text
    if not layer_ok:
        return False
    tags = carrier_tags(text)
    if not tags:
        return True
    return bool(carrier) and carrier in tags


INSTANCE_ID_NAMES = {
    "QCI", "QOSCLASSIDENTIFIER", "OPERATORID", "RATTYPE",
    "EARFCN", "DOWNLINKEARFCN", "DLEARFCN", "ULLEARFCN", "ARFCN",
    "LOCALCELLID", "CELLID", "NENAME", "GROUPID",
}


def is_instance_id_col(col: dict, sheet_norm: str = "") -> bool:
    """True only for genuine instance-identifier columns. Substring matches
    (UE Inactive Timer for QCI1 Switch, ServReselTrgDlEarfcn, InterFreqHoGroupId
    on CELLQCIPARA) are ordinary parameters and must never join-filter rows."""
    if col.get("kind") != "value":
        return False
    for token in (col.get("norm_cme", ""), col.get("norm_mml", "")):
        if token in INSTANCE_ID_NAMES:
            return True
        if token.endswith("GROUPID") and "GROUP" in sheet_norm:
            return True
    return False


def join_baseline(rows: list[dict], columns: list[dict], dump_row: dict, dump_headers_norm: dict, layer: str, areas: set[str] | None = None, txrx: str = "", site_type: str = "", sheet_norm: str = "", cell_earfcn: str = ""):
    """Return (baseline row or None, status)."""
    if not rows:
        return None, "NOT IN BASELINE"
    candidates = rows
    area_cols = [col for col in columns if col["kind"] == "area"]
    if area_cols and areas:
        kept = [row for row in candidates if any(display_value(row.get(col["index"])).upper() in areas for col in area_cols)]
        if kept:
            candidates = kept
    remark_cols = [col for col in columns if col["kind"] == "remarks"]
    branch = pa_branch(txrx)
    if remark_cols and any(display_value(row.get(col["index"])) for row in candidates for col in remark_cols):
        def remark_text(row):
            return " ".join(display_value(row.get(col["index"])) for col in remark_cols)
        if branch == "MM":
            kept = [row for row in candidates if "MM" in remark_text(row).upper()]
        elif branch == "4T4R":
            kept = [row for row in candidates if "4T4R" in norm_text(remark_text(row))]
        elif branch == "2T1T":
            kept = [row for row in candidates if "2T" in norm_text(remark_text(row)) or "1T" in norm_text(remark_text(row))]
        else:
            kept = [row for row in candidates if not remark_text(row)]
        if kept:
            # PA-branch rows of other layers must not hide this cell's own layer row
            # (e.g. L26 baseline rows have a blank remark, so any branch filter drops them).
            layer_cols_early = [col for col in columns if col["kind"] == "layer"]
            if layer_cols_early and layer and layer != "UNMAPPED":
                kept_layer = [row for row in kept if any(band_match(row.get(col["index"]), layer, "") for col in layer_cols_early)]
                if not kept_layer:
                    kept = [row for row in candidates if any(band_match(row.get(col["index"]), layer, "") for col in layer_cols_early)]
            candidates = kept
    if remark_cols:
        texts = [remark_text(row).upper() for row in candidates]
        if any("INDOOR" in text or "OUTDOOR" in text for text in texts):
            wanted = "INDOOR" if site_type == "INDOOR" else "OUTDOOR"
            kept = [row for row in candidates if wanted in remark_text(row).upper() or not remark_text(row)]
            if kept:
                candidates = kept
    layer_pa_cols = [col for col in columns if col["kind"] == "layer_pa"]
    if layer_pa_cols and layer and layer != "UNMAPPED":
        branch = pa_branch(txrx)
        def layer_pa_score(row):
            text = " ".join(display_value(row.get(col["index"])) for col in layer_pa_cols).upper().replace("L9", "L09")
            if layer not in text and layer.replace("L09", "L9") not in text:
                return -1
            if "32T32R" in text or "64T64R" in text:
                return 3 if branch == "MM" else -1
            if "4T4R" in text:
                return 2 if branch == "4T4R" else -1
            if "2T" in text or "1T" in text:
                return 2 if branch == "2T1T" else -1
            return 1
        scored = [(layer_pa_score(row), row) for row in candidates]
        best = max((score for score, _row in scored), default=-1)
        if best >= 0:
            candidates = [row for score, row in scored if score == best]
        else:
            return None, "LAYER NOT IN BASELINE"
    layer_cols = [col for col in columns if col["kind"] == "layer"]
    carrier = ""
    for token in ("DOWNLINKEARFCN", "DLEARFCN"):
        header = dump_headers_norm.get(token)
        if header:
            carrier = carrier_tag(dump_row.get(header))
            if carrier:
                break
    # MO sheets without an EARFCN column (CELLMLB, GERANNFREQGROUP): take the
    # carrier from the Cell sheet EARFCN so "L26 (C1,2,3)" / "L26 (C4)" rows join.
    if not carrier and cell_earfcn:
        carrier = carrier_tag(cell_earfcn)
    tx_gate = False
    txrx_cols = [col for col in columns if col["kind"] == "txrx"]
    if txrx_cols:
        # Dynamic baseline: Band + TxRxMode columns. Blank Band = any layer,
        # blank TxRxMode = any PA (default row); a row with a specific TxRxMode
        # overrides the default row for cells with that TxRxMode.
        # Band filters here; TxRxMode is applied as a preference AFTER the key
        # filter (see tx preference below) so EARFCN-keyed sheets (e.g. CELL,
        # no Band column, TxRxMode only describes the carrier row) keep matching
        # on their keys instead of losing rows to the PA gate.
        branch = pa_branch(txrx)
        def band_of(row):
            return " ".join(display_value(row.get(col["index"])) for col in layer_cols).strip()
        def tx_of(row):
            return " ".join(display_value(row.get(col["index"])) for col in txrx_cols).strip()
        layer_known = bool(layer) and layer != "UNMAPPED"
        qualified = []
        for row in candidates:
            band_text = band_of(row)
            if band_text and not (layer_known and band_match(band_text, layer, carrier)):
                continue
            qualified.append(row)
        if not qualified:
            return None, "LAYER NOT IN BASELINE"
        if layer_cols:
            # Band + TxRxMode format: PA-aware row pool first (a specific
            # TxRxMode row for this cell's PA wins; else the blank default
            # row), then band specificity inside that pool only, so the
            # blank-band / blank-TxRxMode default row survives for PAs that
            # have no specific row.
            branch = pa_branch(txrx)
            tx_matching = []
            if branch:
                tx_matching = [row for row in qualified if tx_of(row) and pa_token_match(tx_of(row), branch)]
            tx_blank = [row for row in qualified if not tx_of(row)]
            tx_pool = tx_matching or tx_blank
            if not tx_pool:
                return None, "LAYER NOT IN BASELINE"
            specific_band = [row for row in tx_pool if band_of(row)]
            if specific_band:
                tx_pool = specific_band
                tagged = [row for row in tx_pool if carrier_tags(band_of(row).upper())]
                if tagged:
                    tx_pool = tagged
            qualified = tx_pool
        candidates = qualified
        # Hard PA gate only for genuine Band + TxRxMode sheets; EARFCN-keyed
        # sheets fall back to whatever the keys select.
        tx_gate = bool(layer_cols)
    elif layer_cols and layer and layer != "UNMAPPED":
        kept = [row for row in candidates if any(band_match(row.get(col["index"]), layer, carrier) for col in layer_cols)]
        if kept:
            specific = [row for row in kept if re.search(r"C[1-4]", display_value(next(row.get(col["index"]) for col in layer_cols)).upper())]
            candidates = specific or kept
        else:
            return None, "LAYER NOT IN BASELINE"

    key_cols = []
    for col in columns:
        if col["kind"] in {"value", "script", "layer", "layer_pa", "txrx", "skip"}:
            continue
        header = dump_header_for(col["norm_cme"], dump_headers_norm) or dump_header_for(col["norm_mml"], dump_headers_norm)
        if not header:
            continue
        # Blank baseline key is not an instance id. CAMGTCFG Local Cell ID is empty; Band is the real key.
        if not any(display_value(row.get(col["index"])) for row in candidates):
            continue
        key_cols.append((col, header))
    # Instance keys only. A dump * on a normal parameter (Cell FDD TDD indication) is not a join key.
    for col in columns:
        if not is_instance_id_col(col, sheet_norm):
            continue
        header = dump_header_for(col["norm_cme"], dump_headers_norm) or dump_header_for(col["norm_mml"], dump_headers_norm)
        if header and any(display_value(row.get(col["index"])) for row in candidates):
            key_cols.append((col, header))
    unmatched = False
    for col, header in key_cols:
        dump_val = display_value(dump_row.get(header))
        if not dump_val:
            continue
        kept = [row for row in candidates if same_value(row.get(col["index"]), dump_val)]
        if kept:
            candidates = kept
        else:
            unmatched = True
            break
    if unmatched:
        return None, "KEY MISMATCH"
    # TxRxMode preference, applied after the key filter. Priority: a row whose
    # TxRxMode matches the cell's PA branch > a blank-TxRxMode default row >
    # whatever remains. For Band+TxRxMode sheets with no default row and no
    # matching PA row the cell has no applicable baseline row (skip).
    if txrx_cols:
        branch = pa_branch(txrx)
        def tx_of2(row):
            return " ".join(display_value(row.get(col["index"])) for col in txrx_cols).strip()
        tx_matching = []
        if branch:
            tx_matching = [row for row in candidates if tx_of2(row) and pa_token_match(tx_of2(row), branch)]
        if tx_matching:
            candidates = tx_matching
        else:
            tx_blank = [row for row in candidates if not tx_of2(row)]
            if tx_blank:
                candidates = tx_blank
            # Soft only: the hard PA gate already ran pre-key for Band +
            # TxRxMode sheets, so a key match is never lost to PA here.
    if len(candidates) == 1:
        return candidates[0], "OK"
    # Prefer PA branch when several layer rows remain
    branch = pa_branch(txrx)
    if branch and remark_cols:
        def remark_text(row):
            return " ".join(display_value(row.get(col["index"])) for col in remark_cols)
        if branch == "MM":
            preferred = [row for row in candidates if "MM" in remark_text(row).upper()]
        elif branch == "4T4R":
            preferred = [row for row in candidates if "4T4R" in norm_text(remark_text(row))]
        elif branch == "2T1T":
            preferred = [row for row in candidates if "2T" in norm_text(remark_text(row)) or "1T" in norm_text(remark_text(row))]
        else:
            preferred = []
        if preferred:
            candidates = preferred
    # PA written inside the Band cell (CELLMLB "L26 (C1,2,3)-32T32R", CELLBF
    # "L26-32T32R") separates rows the remark filter never sees.
    if len(candidates) > 1 and branch and layer_cols:
        def layer_pa_text(row):
            return norm_text(" ".join(display_value(row.get(col["index"])) for col in layer_cols))
        pa_tokens = ("32T32R", "64T64R", "4T4R", "2T2R", "2T4R", "1T1R")
        tagged = [row for row in candidates if any(token in layer_pa_text(row) for token in pa_tokens)]
        if branch == "MM":
            pa_preferred = [row for row in candidates if "32T32R" in layer_pa_text(row) or "64T64R" in layer_pa_text(row)]
        elif branch == "4T4R":
            pa_preferred = [row for row in candidates if "4T4R" in layer_pa_text(row)]
        else:
            pa_preferred = [row for row in candidates if any(token in layer_pa_text(row) for token in ("2T2R", "2T4R", "1T1R"))]
        if pa_preferred and len(pa_preferred) < len(candidates):
            candidates = pa_preferred
        elif tagged and len(tagged) == len(candidates) and not pa_preferred:
            return None, "LAYER NOT IN BASELINE"
    if len(candidates) == 1:
        return candidates[0], "OK"
    return candidates[0], "OK"


def expected_from_row(row: dict, col: dict, bit: str) -> tuple[str, str]:
    if not row or not col:
        return "", ""
    raw = row.get(col["index"], "")
    if not bit:
        return raw, raw
    bits = parse_bitmap(raw)
    key = bit_key(bit)
    if key in bits:
        return bits[key], raw
    return "", raw


def actual_from_dump(value: str, bit: str) -> tuple[str, str]:
    if not bit:
        return value, value
    bits = parse_bitmap(value)
    key = bit_key(bit)
    if key in bits:
        return bits[key], value
    return "", value


def next_output_path(folder: Path, stamp: str) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    base = folder / f"4G_HW_ParameterComparison_{stamp}.xlsx"
    if not base.exists():
        return base
    version = 2
    while True:
        candidate = folder / f"4G_HW_ParameterComparison_{stamp}_V{version}.xlsx"
        if not candidate.exists():
            return candidate
        version += 1


def style_sheet(ws):
    fill = PatternFill("solid", fgColor="1F4E79")
    font = Font(color="FFFFFF", bold=True, name="Calibri", size=10)
    thin = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )
    for cell in ws[1]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 30
    for column in ws.columns:
        letter = get_column_letter(column[0].column)
        width = 12
        for cell in column[:60]:
            if cell.value:
                width = max(width, min(len(str(cell.value)) + 2, 42))
            cell.border = thin
            if cell.row != 1:
                cell.font = Font(name="Calibri", size=10)
        ws.column_dimensions[letter].width = width


def write_output(path: Path, sheets_data):
    book = Workbook()
    first = True
    for title, rows in sheets_data:
        ws = book.active if first else book.create_sheet(title)
        first = False
        ws.title = title
        for row in rows:
            ws.append(row)
        if ws.max_row >= 1 and ws.max_column >= 1:
            style_sheet(ws)
    mismatch_fill = PatternFill("solid", fgColor="F8CBAD")
    if "Detail" in book.sheetnames:
        detail = book["Detail"]
        status_col = None
        for cell in detail[1]:
            if cell.value == "Status":
                status_col = cell.column
        if status_col:
            for row in detail.iter_rows(min_row=2):
                if row[status_col - 1].value == "MISMATCH":
                    for cell in row:
                        cell.fill = mismatch_fill
    book.save(path)


def write_correction(path: Path, work_items: list[dict]):
    book = Workbook()
    yellow = PatternFill("solid", fgColor="FFFF00")
    orange = PatternFill("solid", fgColor="F4B183")
    blue = PatternFill("solid", fgColor="9BC2E6")
    header_font = Font(bold=True, name="Calibri", size=10)
    thin = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )
    by_mo = defaultdict(list)
    for item in work_items:
        by_mo[item["mo"]].append(item)
    site_band = defaultdict(int)
    mo_stats = []
    for mo, items in sorted(by_mo.items()):
        sites = {item["site"] for item in items}
        cells = {(item["site"], item["local_id"]) for item in items if item["local_id"]}
        params = {item["pid"] for item in items}
        layers = Counter(item["layer"] for item in items)
        mo_stats.append([mo, len(params), len(items), len(sites), len(cells), layers.get("L18", 0), layers.get("L21", 0), layers.get("L26", 0), layers.get("L09", 0), layers.get("NODE", 0)])
        for item in items:
            site_band[(item["site"], item["layer"])] += 1
    summary = book.active
    summary.title = "Summary"
    sites = {item["site"] for item in work_items}
    cells = {(item["site"], item["local_id"]) for item in work_items if item["local_id"]}
    for row in [
        ["Item", "Value"],
        ["Sites to update", len(sites)],
        ["Cells to update", len(cells)],
        ["MO to update", len(by_mo)],
        ["Parameter updates", len(work_items)],
        ["L18 updates", sum(1 for item in work_items if item["layer"] == "L18")],
        ["L21 updates", sum(1 for item in work_items if item["layer"] == "L21")],
        ["L26 updates", sum(1 for item in work_items if item["layer"] == "L26")],
        ["L09 updates", sum(1 for item in work_items if item["layer"] == "L09")],
        ["Node updates", sum(1 for item in work_items if item["layer"] == "NODE")],
        ["Parameter ID row", "reference only, do not import that row to CME"],
        ["Existing", "dump value"],
        ["Target", "baseline value"],
    ]:
        summary.append(row)
    mo_ws = book.create_sheet("MO Summary")
    mo_ws.append(["MO", "Parameters", "Update rows", "Sites", "Cells", "L18", "L21", "L26", "L09", "NODE"])
    for row in mo_stats:
        mo_ws.append(row)
    site_ws = book.create_sheet("Site Band Summary")
    band_cols = ["L18", "L21", "L26", "L09", "NODE", "UNMAPPED"]
    site_ws.append(["Site", "Available Band"] + band_cols + ["Total"])
    sites = sorted({site for site, _layer in site_band})
    for site in sites:
        bands = sorted({layer for (s, layer), _n in site_band.items() if s == site and layer in {"L18", "L21", "L26", "L09"}}, key=lambda layer: ["L18", "L21", "L26", "L09"].index(layer))
        counts = [site_band.get((site, layer), 0) for layer in band_cols]
        site_ws.append([site, "+".join(bands)] + counts + [sum(counts)])
    used_names = {"Summary", "MO Summary", "Site Band Summary"}
    for mo, items in sorted(by_mo.items()):
        key_names = []
        for item in items:
            for name, _value in item["keys"]:
                if name not in key_names:
                    key_names.append(name)
        params = []
        for item in items:
            token = (item["pid"], item["pname"])
            if token not in params:
                params.append(token)
        # Same CME parameter's bit columns side by side: group by Parameter
        # Name (case-insensitive), then Parameter ID, in both the Existing and
        # Target blocks.
        params.sort(key=lambda token: (norm_text(token[1]), token[0]))
        sheet_name = mo[:31]
        suffix = 2
        while sheet_name in used_names:
            sheet_name = f"{mo[:28]}_{suffix}"
            suffix += 1
        used_names.add(sheet_name)
        ws = book.create_sheet(sheet_name)
        ws.append([mo] + [""] * (len(key_names) - 1) + ["Existing"] * len(params) + ["Target"] * len(params))
        ws.append([""] * len(key_names) + [pid for pid, _pname in params] + [pid for pid, _pname in params])
        ws.append(key_names + [pname for _pid, pname in params] + [pname for _pid, pname in params])
        grouped = defaultdict(dict)
        order = []
        for item in items:
            key = tuple(value for _name, value in item["keys"])
            if key not in grouped:
                order.append(key)
            grouped[key][item["pid"]] = item
        name_at = next((i for i, name in enumerate(key_names) if norm_text(name) == "CELLNAME"), None)
        order.sort(key=lambda key: (key[name_at] if name_at is not None and key[name_at] else key[0], key[0], key[1] if len(key) > 1 else ""))
        for key in order:
            row = list(key)
            found = grouped[key]
            row.extend(found[pid]["existing"] if pid in found else "" for pid, _pname in params)
            row.extend(found[pid]["target"] if pid in found else "" for pid, _pname in params)
            ws.append(row)
        if params:
            ws.merge_cells(start_row=1, start_column=len(key_names) + 1, end_row=1, end_column=len(key_names) + len(params))
            ws.merge_cells(start_row=1, start_column=len(key_names) + len(params) + 1, end_row=1, end_column=len(key_names) + 2 * len(params))
        for cell in ws[1]:
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")
            if cell.value == "Existing":
                cell.fill = orange
            elif cell.value == "Target":
                cell.fill = yellow
            elif cell.value:
                cell.fill = blue
        for cell in ws[2]:
            cell.font = Font(italic=True, size=9, color="595959")
        for cell in ws[3]:
            cell.font = header_font
            cell.fill = orange
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
            for cell in row:
                cell.border = thin
        ws.freeze_panes = "A4"
        ws.auto_filter.ref = f"A3:{get_column_letter(ws.max_column)}{ws.max_row}"
    for ws in (summary, mo_ws, site_ws):
        style_sheet(ws)
    book.save(path)



def site_band_rows(rows, cell_index=None):
    counts = defaultdict(int)
    available = defaultdict(set)
    for row in rows:
        if len(row) < 14 or row[13] != "MISMATCH":
            continue
        layer = row[3] if row[3] in {"L18", "L21", "L26", "L09", "NODE"} else "UNMAPPED"
        counts[(row[0], layer)] += 1
    if cell_index:
        for (site, _local), info in cell_index.items():
            layer = info.get("layer", "")
            if layer in {"L18", "L21", "L26", "L09"}:
                available[site].add(layer)
    header = ["Site", "Available Band", "L18", "L21", "L26", "L09", "NODE", "UNMAPPED", "Total"]
    out = [header]
    for site in sorted({site for site, _layer in counts}):
        bands = [layer for layer in ["L18", "L21", "L26", "L09"] if layer in available.get(site, set()) or counts.get((site, layer), 0)]
        values = [counts.get((site, layer), 0) for layer in header[2:-1]]
        out.append([site, "+".join(bands)] + values + [sum(values)])
    return out


def elapsed(seconds: float) -> str:
    minutes, seconds = divmod(int(round(seconds)), 60)
    return f"{minutes}m {seconds}s"


def load_arfcn(path: Path):
    """Required file ARFCNList: Baseline Band, Downlink EARFCN. Falls back to the hardcoded map."""
    book = pd.ExcelFile(path)
    sheet = next((name for name in book.sheet_names if norm_text(name) == "ARFCNLIST"), None)
    if not sheet:
        print("ARFCNList sheet missing, using hardcoded EARFCN map")
        return
    frame = pd.read_excel(path, sheet_name=sheet, dtype=str)
    if frame.empty:
        return
    EARFCN_LAYER.clear()
    L26_CARRIER.clear()
    for _, row in frame.iterrows():
        band = display_value(row.iloc[0])
        earfcn = display_value(row.iloc[1])
        if not band or not earfcn:
            continue
        layer = norm_layer(band.split("-")[0])
        try:
            EARFCN_LAYER[int(float(earfcn))] = layer
        except ValueError:
            continue
        tag = re.search(r"C[1-4]", band.upper())
        if tag:
            L26_CARRIER[earfcn] = tag.group(0)
    print(f"ARFCNList: {len(EARFCN_LAYER)} EARFCN, L26 carriers {L26_CARRIER}")


def sites_in_dump(tables: list[dict], cell_index: dict) -> list[str]:
    """Serving sites from the Cell sheet. Other MO names include neighbors and inflate the count."""
    return sorted({site for site, _local in cell_index if site})


def main():
    started = time.perf_counter()
    started_at = datetime.now()
    print(f"Huawei 4G parameter audit {SCRIPT_VERSION}")
    print(f"Start: {started_at.strftime('%Y-%m-%d %H:%M:%S')}")
    input_dir = INPUT_DIR
    if not input_dir.exists():
        fallback = Path(__file__).resolve().parent / "Input"
        if fallback.exists():
            input_dir = fallback
            print(f"INPUT_DIR missing, using {input_dir}")
        else:
            raise FileNotFoundError(f"Input folder not found: {INPUT_DIR}")
    output_dir = OUTPUT_DIR
    print(f"Input : {input_dir}")
    print(f"Output: {output_dir}")

    baseline_path = find_input_file(input_dir, BASELINE_NAME)
    required_path = find_input_file(input_dir, REQUIRED_NAME)
    sites, required = load_required(required_path)
    load_arfcn(required_path)
    areas = load_areas(required_path)
    print(f"Areas: {sorted(areas)}")
    summary, sheets = load_baseline(baseline_path)
    airport = load_airport(input_dir)
    print(f"Parameters to check: {len(required)}")

    files = dump_files(input_dir)
    if not files:
        raise FileNotFoundError(f"No dump xlsx/csv under {input_dir}")
    print("Reading dumps")
    tables = load_dumps(files)
    cell_index = build_cell_index(tables)
    print(f"Cell layer index: {len(cell_index)}")
    if not sites:
        sites = sites_in_dump(tables, cell_index)
        print(f"SiteList blank, using all dump sites: {len(sites)}")
    airport_sites = [site for site in sites if site.upper() in airport["sites"]]
    print(f"Airport sites in scope: {len(airport_sites)}")
    print(f"Sites to check: {len(sites)}")
    site_set = {site.upper() for site in sites}
    input_seconds = time.perf_counter() - started
    print(f"Input load: {elapsed(input_seconds)}")

    # parameter catalog from required, enriched by summary names
    summary_lookup = {}
    for _, row in summary.iterrows():
        summary_lookup[(norm_text(row.get("MO")), norm_text(row.get("Parameter ID")))] = row

    detail = []
    coverage = []
    bitmap = []
    mml = []
    work_items = []
    skipped = defaultdict(int)
    skipped_rows = []
    pivot_bucket = defaultdict(lambda: defaultdict(list))

    grouped = required.groupby(required["MO"].map(display_value))
    for mo, group in grouped:
        parent_norms = set()
        specs = []
        for _, row in group.iterrows():
            pid = display_value(row.get("Parameter ID"))
            pname = display_value(row.get("Parameter Name"))
            bit, parent = ("", pname)
            if "@" in pid:
                bit = pid.split("@", 1)[0]
            if "@" in pname:
                parent = pname.split("@", 1)[1]
            parent_norms.add(norm_text(parent))
            specs.append({"pid": pid, "pname": pname, "bit": bit, "parent": parent})
        dump_table = pick_dump_table(parent_norms, tables)
        base_payload = baseline_sheet_for(mo, sheets, parent_norms | {norm_text(s["pid"]) for s in specs})
        if dump_table is None:
            for spec in specs:
                coverage.append([mo, spec["pid"], spec["pname"], "", "NO DUMP SHEET", ""])
            continue
        if base_payload is None:
            for spec in specs:
                coverage.append([mo, spec["pid"], spec["pname"], dump_table["sheet"], "NO BASELINE SHEET", ""])
            continue
        base_rows = baseline_rows(base_payload)
        site_col = site_column(dump_table["headers"])
        local_col = cell_column(dump_table["headers"])
        dump_data = dump_table["data"]
        if site_col:
            dump_data = dump_data[dump_data[site_col].map(lambda v: normalize_site_code(v) in site_set)]
        if dump_data.empty:
            for spec in specs:
                coverage.append([mo, spec["pid"], spec["pname"], dump_table["sheet"], "SITE NOT IN DUMP", site_col or ""])
            continue
        script_col = next((col for col in base_payload["columns"] if col["kind"] == "script"), None)
        for spec in specs:
            parent_norm = norm_text(spec["parent"])
            dump_header = dump_table["norm_headers"].get(parent_norm)
            base_col = None
            for col in base_payload["columns"]:
                if col["kind"] not in {"value", "layer"}:
                    continue
                if col["norm_mml"] == norm_text(spec["pid"].split("@")[-1]) or col["norm_cme"] == parent_norm or col["norm_mml"] == parent_norm:
                    base_col = col
                    break
            if dump_header is None:
                coverage.append([mo, spec["pid"], spec["pname"], dump_table["sheet"], "NOT IN DUMP", spec["parent"]])
                continue
            if base_col is None:
                coverage.append([mo, spec["pid"], spec["pname"], dump_table["sheet"], "NOT IN BASELINE SHEET", spec["parent"]])
                continue
            instance_keys = []
            for col in base_payload["columns"]:
                if not is_instance_id_col(col, base_payload["norm"]):
                    continue
                header = dump_header_for(col["norm_cme"], dump_table["norm_headers"]) or dump_header_for(col["norm_mml"], dump_table["norm_headers"])
                if header and any(display_value(row.get(col["index"])) for row in base_rows):
                    instance_keys.append(header)
            node_level = not local_col and not instance_keys and not any(col["kind"] == "layer" for col in base_payload["columns"])
            scoped = dump_data
            if node_level and site_col:
                scoped = dump_data.drop_duplicates(subset=[site_col])
            for _, dump_row in scoped.iterrows():
                site = normalize_site_code(dump_row.get(site_col)) if site_col else ""
                local_id = display_value(dump_row.get(local_col)) if local_col else ""
                instance = " | ".join(f"{header}={display_value(dump_row.get(header))}" for header in instance_keys)
                cell_info = cell_index.get((site.upper(), local_id), {})
                if not cell_info and local_id:
                    for (s, lid), info in cell_index.items():
                        if s == site.upper() and display_value(lid) == display_value(local_id):
                            cell_info = info
                            break
                layer = cell_info.get("layer", "NODE" if not local_id else "UNMAPPED")
                mm = bool(cell_info.get("mm"))
                txrx = cell_info.get("txrx", "")
                base_row, join_status = join_baseline(
                    base_rows, base_payload["columns"], dump_row, dump_table["norm_headers"], layer, areas, txrx, cell_info.get("site_type", ""), base_payload["norm"], cell_info.get("earfcn", ""),
                )
                expected, expected_raw = expected_from_row(base_row, base_col, spec["bit"]) if base_row else ("", "")
                if site.upper() in airport["sites"]:
                    override = airport_expected(airport, mo, spec["pid"], cell_info, dump_row, dump_table["norm_headers"])
                    if override:
                        expected = override
                actual, actual_raw = actual_from_dump(display_value(dump_row.get(dump_header)), spec["bit"])
                # Huawei bitmap: a bit omitted from the dump string means 0, not "missing".
                if spec["bit"] and actual == "" and expected in {"0", "1"}:
                    actual = "0"
                if join_status != "OK":
                    status = join_status
                elif spec["bit"] and expected == "" and actual == "":
                    status = "BIT NOT FOUND"
                elif spec["bit"] and expected == "":
                    status = "BIT NOT IN BASELINE"
                elif spec["bit"] and actual == "" and not display_value(dump_row.get(dump_header)):
                    status = "BIT NOT IN DUMP"
                elif same_value(expected, actual):
                    status = "MATCH"
                else:
                    status = "MISMATCH"
                if status not in {"MATCH", "MISMATCH"}:
                    skipped[status] += 1
                    skipped_rows.append([
                        site, local_id, cell_info.get("cell_name", ""), layer, mo,
                        spec["pid"], spec["pname"], status, dump_table["sheet"],
                    ])
                    continue
                detail.append([
                    site, local_id, cell_info.get("cell_name", ""), layer, "Y" if mm else "N",
                    mo, spec["pid"], spec["pname"], spec["bit"], expected, actual,
                    expected_raw if spec["bit"] else "", actual_raw if spec["bit"] else "",
                    status, dump_table["sheet"], dump_header, instance,
                ])
                bucket_layer = layer if layer in LAYERS else "NODE"
                pivot_bucket[(mo, spec["pid"], spec["pname"])][("base", bucket_layer, mm)].append(expected)
                pivot_bucket[(mo, spec["pid"], spec["pname"])][("dump", bucket_layer, mm)].append(actual)
                pivot_bucket[(mo, spec["pid"], spec["pname"])][("status", bucket_layer, mm)].append(status)
                if spec["bit"] and status == "MISMATCH":
                    bitmap.append([site, local_id, layer, mo, spec["pid"], spec["bit"], expected, actual, expected_raw, actual_raw])
                if status == "MISMATCH" and script_col and base_row:
                    mml.append([site, local_id, mo, spec["pid"], expected, actual, base_row.get(script_col["index"], "")])
                if status == "MISMATCH" and expected and actual:
                    key_pairs = [(header, display_value(dump_row.get(header))) for header in dump_table["headers"] if header.startswith("*")]
                    cell_name = cell_info.get("cell_name", "")
                    if local_id and cell_name:
                        inserted = []
                        placed = False
                        for header, value in key_pairs:
                            inserted.append((header, value))
                            if not placed and norm_text(header) == "LOCALCELLID":
                                inserted.append(("Cell Name", cell_name))
                                placed = True
                        if not placed:
                            inserted.insert(1, ("Cell Name", cell_name))
                        key_pairs = inserted
                    work_items.append({
                        "mo": mo,
                        "site": site,
                        "local_id": local_id,
                        "layer": layer,
                        "keys": key_pairs,
                        "pid": spec["pid"],
                        "pname": dump_header,
                        "existing": f"{spec['bit']}-{actual}" if spec["bit"] else actual,
                        "target": f"{spec['bit']}-{expected}" if spec["bit"] else expected,
                    })

    pivot = [[
        "MO", "Parameter ID", "Parameter Name", "Baseline Value", "Dump Value",
        "Baseline L18", "Baseline L21", "Baseline L26", "Baseline L09",
        "Dump L18", "Dump L21", "Dump L26", "Dump L09",
        "Baseline L18 MM", "Baseline L21 MM", "Dump L18 MM", "Dump L21 MM",
        "Node Mismatch", "L18 Mismatch", "L21 Mismatch", "L26 Mismatch", "L09 Mismatch",
        "L18 MM Mismatch", "L21 MM Mismatch", "Total Mismatch",
    ]]

    def unique_text(values: list[str]) -> str:
        cleaned = [display_value(v) for v in values if display_value(v)]
        uniq = list(dict.fromkeys(cleaned))
        if not uniq:
            return ""
        if len(uniq) == 1:
            return uniq[0]
        return "MIXED(" + " | ".join(uniq[:4]) + ")"

    def mismatch_count(statuses: list[str]) -> int:
        return sum(1 for status in statuses if status == "MISMATCH")

    for key, bucket in pivot_bucket.items():
        mo, pid, pname = key
        row = [
            mo, pid, pname,
            unique_text(bucket.get(("base", "NODE", False), []) + bucket.get(("base", "NODE", True), [])),
            unique_text(bucket.get(("dump", "NODE", False), []) + bucket.get(("dump", "NODE", True), [])),
        ]
        for layer in LAYERS:
            row.append(unique_text(bucket.get(("base", layer, False), []) + bucket.get(("base", layer, True), [])))
        for layer in LAYERS:
            row.append(unique_text(bucket.get(("dump", layer, False), []) + bucket.get(("dump", layer, True), [])))
        for layer in MM_LAYERS:
            row.append(unique_text(bucket.get(("base", layer, True), [])))
        for layer in MM_LAYERS:
            row.append(unique_text(bucket.get(("dump", layer, True), [])))
        row.append(mismatch_count(bucket.get(("status", "NODE", False), []) + bucket.get(("status", "NODE", True), [])))
        for layer in LAYERS:
            row.append(mismatch_count(bucket.get(("status", layer, False), []) + bucket.get(("status", layer, True), [])))
        for layer in MM_LAYERS:
            row.append(mismatch_count(bucket.get(("status", layer, True), [])))
        row.append(sum(row[17:]))
        pivot.append(row)

    detail_header = [[
        "Site", "Local Cell ID", "Cell Name", "Layer", "MM", "MO", "Parameter ID", "Parameter Name",
        "Bit", "Baseline Value", "Dump Value", "Baseline Raw", "Dump Raw", "Status", "Dump Sheet", "Dump Column", "Instance Key",
    ]]
    bitmap_header = [["Site", "Local Cell ID", "Layer", "MO", "Parameter ID", "Bit", "Baseline Bit", "Dump Bit", "Baseline Raw", "Dump Raw"]]
    coverage_header = [["MO", "Parameter ID", "Parameter Name", "Dump Sheet", "Coverage Status", "Note"]]
    skipped_header = [["Site", "Local Cell ID", "Cell Name", "Layer", "MO", "Parameter ID", "Parameter Name", "Status", "Dump Sheet"]]
    mml_header = [["Site", "Local Cell ID", "MO", "Parameter ID", "Baseline Value", "Dump Value", "Baseline Script"]]

    status_count = defaultdict(int)
    site_mismatch = defaultdict(int)
    site_match = defaultdict(int)
    mo_mismatch = defaultdict(int)
    mo_match = defaultdict(int)
    cell_mismatch = set()
    for row in detail:
        status_count[row[13]] += 1
        if row[13] == "MISMATCH":
            site_mismatch[row[0]] += 1
            mo_mismatch[row[5]] += 1
            cell_mismatch.add((row[0], row[1]))
        elif row[13] == "MATCH":
            site_match[row[0]] += 1
            mo_match[row[5]] += 1
    summary_rows = [
        ["Item", "Value"],
        ["Run time", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
        ["Script version", SCRIPT_VERSION],
        ["Start", started_at.strftime("%Y-%m-%d %H:%M:%S")],
        ["Input load", elapsed(input_seconds)],
        ["Site count", len(sites)],
        ["Parameters in scope", len(required)],
        ["Parameters compared", len(pivot) - 1],
        ["Comparison rows", len(detail)],
        ["Mismatch rows", status_count.get("MISMATCH", 0)],
        ["Match rows", status_count.get("MATCH", 0)],
        ["Not in dump", sum(1 for row in coverage if len(row) > 4 and row[4] == "NOT IN DUMP")],
        ["Key mismatch, excluded from detail", skipped.get("KEY MISMATCH", 0)],
        ["Layer not in baseline, excluded", skipped.get("LAYER NOT IN BASELINE", 0)],
        ["Bit not in baseline, excluded", skipped.get("BIT NOT IN BASELINE", 0)],
        ["Sites with mismatch", len(site_mismatch)],
        ["Cells with mismatch", len(cell_mismatch)],
        ["Site list", "see Site Band Summary sheet"],
        ["MO list", "see MO Summary sheet"],
    ]
    site_rows = [["Site", "Mismatch rows", "Match rows"]]
    for site in sorted(set(site_mismatch) | set(site_match), key=lambda s: (-site_mismatch[s], s)):
        site_rows.append([site, site_mismatch[site], site_match[site]])
    mo_rows = [["MO", "Mismatch rows", "Match rows"]]
    for mo in sorted(set(mo_mismatch) | set(mo_match), key=lambda m: (-mo_mismatch[m], m)):
        mo_rows.append([mo, mo_mismatch[mo], mo_match[mo]])

    info = [
        ["Rule", "Value"],
        ["Compare only Required = Yes", str(COMPARE_ONLY_REQUIRED)],
        ["MO match", "parameter name overlap, not sheet name"],
        ["Key columns", "dump headers starting with *"],
        ["Bitmap", "Parameter ID before @ compared inside parent dump column"],
        ["Layer map", str(EARFCN_LAYER)],
        ["MM", "TxRxMode contains 32T32R / 64T64R"],
        ["Baseline", str(baseline_path)],
        ["Required", str(required_path)],
        ["Dumps", "; ".join(path.name for path in files)],
        ["Areas", ", ".join(sorted(areas))],
        ["Airport strategy", airport.get("path", "")],
        ["Airport sites in scope", ", ".join(airport_sites) or "(none)"],
        ["L26 carrier", str(L26_CARRIER)],
        ["Indoor outdoor", "Outdoor until cell tag site_type exists"],
        ["Detail match rows", "kept when sites <= 10, mismatch only when sites > 10"],
        ["Correction", "all mismatches, not affected by detail match filter"],
        ["Sort", "cell name, else eNodeB name"],
        ["Add file", "SPECTRUMCLOUD skipped, dump format, parameter ID row"],
        ["Blank SiteList", "Cell sheet serving sites only"],
        ["Band", "after site code, DHGUL09 is not L09"],
    ]
    def keep(rows, siteset, include):
        if not siteset:
            return [] if include else rows
        return [row for row in rows if (row[0].upper() in siteset) == include]

    airport_set = {site.upper() for site in airport_sites}
    standard_detail = keep(detail, airport_set, False)
    airport_detail = keep(detail, airport_set, True)
    detail = standard_detail
    stamp = datetime.now().strftime("%Y%m%d")
    day_folder = output_dir / datetime.now().strftime("%Y-%m-%d")
    day_folder.mkdir(parents=True, exist_ok=True)
    compare_seconds = time.perf_counter() - started - input_seconds
    standard_work = [item for item in work_items if item["site"].upper() not in airport_set]
    def detail_rows(rows):
        ordered = sorted(rows, key=lambda row: (row[2] or row[0], row[0], row[1], row[5]))
        if len(sites) > 10:
            return [row for row in ordered if row[13] == "MISMATCH"]
        return ordered

    if standard_detail or standard_work:
        out_path = next_output_path(day_folder, stamp)
        write_output(
            out_path,
            [
                ("Summary", summary_rows),
                ("MO Summary", mo_rows),
                ("Site Band Summary", site_band_rows(standard_detail, cell_index)),
                ("Parameter Comparison", pivot),
                ("Detail", detail_header + detail_rows(detail)),
                ("Bitmap Diff", bitmap_header + keep(bitmap, airport_set, False)),
                ("Coverage", coverage_header + coverage),
                ("Skipped", skipped_header + skipped_rows),
                ("Run Info", info),
            ],
        )
        print(f"Saved {out_path}")
        correction_path = day_folder / f"4G_Parameter_Correction_{stamp}.xlsx"
        version = 2
        while correction_path.exists():
            correction_path = day_folder / f"4G_Parameter_Correction_{stamp}_V{version}.xlsx"
            version += 1
        write_correction(correction_path, standard_work)
        print(f"Saved {correction_path}")
    else:
        print("No non-airport site, standard comparison and correction skipped")
    if airport_sites and airport_detail:
        airport_work = [item for item in work_items if item["site"].upper() in airport_set]
        airport_mismatch = [row for row in airport_detail if row[13] == "MISMATCH"]
        airport_summary = [
            ["Item", "Value"],
            ["Script version", SCRIPT_VERSION],
            ["Sites", ", ".join(sorted(airport_set))],
            ["Comparison rows", len(airport_detail)],
            ["Mismatch rows", len(airport_mismatch)],
            ["Match rows", len(airport_detail) - len(airport_mismatch)],
            ["Detail sheet", "mismatch only, match count is above"],
            ["Areas", ", ".join(sorted(areas))],
        ]
        airport_compare = day_folder / f"4G_HW_ParameterComparison_AirportSites_{stamp}.xlsx"
        airport_fix = day_folder / f"4G_Parameter_Correction_AirportSites_{stamp}.xlsx"
        version = 2
        while airport_compare.exists():
            airport_compare = day_folder / f"4G_HW_ParameterComparison_AirportSites_{stamp}_V{version}.xlsx"
            version += 1
        version = 2
        while airport_fix.exists():
            airport_fix = day_folder / f"4G_Parameter_Correction_AirportSites_{stamp}_V{version}.xlsx"
            version += 1
        write_output(airport_compare, [
            ("Summary", airport_summary),
            ("MO Summary", mo_rows),
            ("Site Band Summary", site_band_rows(airport_detail, cell_index)),
            ("Parameter Comparison", pivot),
            ("Detail", detail_header + detail_rows(airport_mismatch)),
            ("Bitmap Diff", bitmap_header + keep(bitmap, airport_set, True)),
            ("Coverage", coverage_header + coverage),
            ("Skipped", skipped_header + skipped_rows),
            ("Run Info", info),
        ])
        write_correction(airport_fix, airport_work)
        print(f"Saved {airport_compare}")
        print(f"Saved {airport_fix}")
    else:
        print("No airport site in scope, airport files skipped")
    skip_add = {"SPECTRUMCLOUD"}
    missing_index = [["Site", "Local Cell ID", "Cell Name", "Layer", "MO", "Proposal", "Note"]]
    add_sheets = {}
    checked = {site.upper() for site in sites}
    for mo, group in required.groupby(required["MO"].map(display_value)):
        if norm_text(mo) in skip_add:
            continue
        dump_table = pick_dump_table({norm_text(display_value(v)) for v in group.get("Parameter Name", [])}, tables)
        if not dump_table:
            continue
        local_col = cell_column(dump_table["headers"])
        site_col = site_column(dump_table["headers"])
        if not local_col or not site_col:
            continue
        present = set()
        layers_in_mo = set()
        templates = []
        for _, row in dump_table["data"].iterrows():
            key = (display_value(row.get(site_col)).upper(), display_value(row.get(local_col)))
            if key[0] and key[1]:
                present.add(key)
                info_known = cell_index.get(key, {})
                layers_in_mo.add(info_known.get("layer", ""))
                templates.append((key[0], info_known.get("layer", ""), row))
        layers_in_mo.discard("")
        known = [key for key in present if key in cell_index]
        if not present or len(known) < max(1, int(len(present) * 0.5)):
            continue
        base_payload = baseline_sheet_for(mo, sheets, {norm_text(display_value(v)) for v in group.get("Parameter Name", [])})
        headers = dump_table["headers"]
        dump_ids = dump_table.get("param_ids", {})
        pid_by_name = {norm_text(display_value(row.get("Parameter Name"))): display_value(row.get("Parameter ID")) for _, row in group.iterrows()}
        pid_row = []
        for header in headers:
            pid_row.append(dump_ids.get(norm_text(header)) or pid_by_name.get(norm_text(header), ""))
        rows_out = [headers, pid_row]
        for (site, local_id), info_cell in cell_index.items():
            layer = info_cell.get("layer", "")
            if site not in checked or (site, local_id) in present:
                continue
            if layers_in_mo and layer not in layers_in_mo:
                continue
            template = next((row for s, ly, row in templates if s == site and ly == layer), None)
            if template is None:
                template = next((row for _s, ly, row in templates if ly == layer), None)
            if template is None:
                template = templates[0][2]
            built = [display_value(template.get(header)) for header in headers]
            for index, header in enumerate(headers):
                token = norm_text(header)
                if token in {"ENODEBNAME", "NENAME"}:
                    built[index] = site
                elif token == "LOCALCELLID":
                    built[index] = local_id
                elif token == "CELLNAME":
                    built[index] = info_cell.get("cell_name", "")
            if base_payload:
                base_row, _status = join_baseline(baseline_rows(base_payload), base_payload["columns"], dict(zip(headers, built)), dump_table["norm_headers"], layer, areas, info_cell.get("txrx", ""), info_cell.get("site_type", ""), base_payload["norm"], info_cell.get("earfcn", ""))
                if base_row:
                    for col in base_payload["columns"]:
                        if col["kind"] != "value":
                            continue
                        header = dump_header_for(col["norm_cme"], dump_table["norm_headers"]) or dump_header_for(col["norm_mml"], dump_table["norm_headers"])
                        if not header or header not in headers:
                            continue
                        built[headers.index(header)] = display_value(base_row.get(col["index"]))
            rows_out.append(built)
            missing_index.append([site, local_id, info_cell.get("cell_name", ""), layer, mo, "ADD", "Dump format row, baseline parameters filled, other columns copied"])
        if len(rows_out) > 2:
            add_sheets[mo[:31]] = rows_out
    if len(missing_index) > 1:
        missing_path = day_folder / f"4G_Missing_Parameter_Add_{stamp}.xlsx"
        version = 2
        while missing_path.exists():
            missing_path = day_folder / f"4G_Missing_Parameter_Add_{stamp}_V{version}.xlsx"
            version += 1
        write_output(missing_path, [("Index", missing_index)] + [(name, rows) for name, rows in sorted(add_sheets.items())])
        print(f"Saved {missing_path}")
    total_seconds = time.perf_counter() - started
    output_seconds = total_seconds - input_seconds - compare_seconds
    print(f"Input load: {elapsed(input_seconds)}")
    print(f"Compare: {elapsed(compare_seconds)}")
    print(f"Output write: {elapsed(output_seconds)}")
    print(f"Total: {elapsed(total_seconds)}")
    print(f"Mismatch rows: {status_count.get('MISMATCH', 0)} / {len(detail) + len(airport_detail)}")


if __name__ == "__main__":
    main()
