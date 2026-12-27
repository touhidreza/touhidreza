import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import numpy as np
from datetime import datetime
from pathlib import Path
import re
import io
import time
import html as html_lib

from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.comments import Comment


st.set_page_config(
    page_title="RAN Physical Parameter Audit",
    page_icon="📡",
    layout="wide"
)

# =========================================================
# Styling - a bit more "catchy" look for the dashboard
# =========================================================
st.markdown("""
<style>
html, body, [class*="css"] {
    font-family: 'Inter', 'Segoe UI', Arial, sans-serif;
}
.stApp {
    background:
        radial-gradient(circle at 12% 8%, rgba(227, 6, 19, 0.10), transparent 32%),
        radial-gradient(circle at 88% 90%, rgba(146, 39, 143, 0.10), transparent 34%),
        linear-gradient(135deg, #FFF9F7 0%, #FFF3EC 55%, #F8F2FF 100%);
    background-attachment: fixed;
}
h1, h2, h3 { color: #3D0A12; }
h1 { border-bottom: 3px solid #E30613; padding-bottom: 8px; }

div[data-testid="stMetric"] {
    background: rgba(255, 255, 255, 0.88);
    border: 1px solid rgba(227, 6, 19, 0.25);
    border-radius: 16px;
    padding: 16px;
    box-shadow: 0 8px 24px rgba(61, 10, 18, 0.08);
    backdrop-filter: blur(10px);
}
div[data-testid="stMetricValue"] { color: #E30613; font-weight: 700; }

.stButton > button, .stDownloadButton > button {
    border-radius: 10px;
    font-weight: 600;
    transition: transform 0.15s ease, box-shadow 0.15s ease;
}
.stButton > button:hover, .stDownloadButton > button:hover {
    transform: translateY(-1px);
    box-shadow: 0 6px 16px rgba(227, 6, 19, 0.18);
}
.stButton > button[kind="primary"] {
    background: linear-gradient(135deg, #E30613, #F7941E);
    border: none;
    box-shadow: 0 6px 18px rgba(227, 6, 19, 0.25);
}

section[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #2B0A1A 0%, #5A0F24 60%, #3B0764 100%);
    border-right: 1px solid rgba(255, 255, 255, 0.12);
}
section[data-testid="stSidebar"] h1,
section[data-testid="stSidebar"] h2,
section[data-testid="stSidebar"] h3,
section[data-testid="stSidebar"] p,
section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] span {
    color: #F8E8EE;
}
section[data-testid="stSidebar"] [data-testid="stCaption"] { color: #E8C7D0; }
section[data-testid="stSidebar"] .stButton > button {
    background: rgba(255, 255, 255, 0.12);
    color: #FFFFFF;
    border: 1px solid rgba(255, 255, 255, 0.18);
}
section[data-testid="stSidebar"] .stButton > button[kind="primary"] {
    background: linear-gradient(135deg, #E30613, #F7941E);
    border: none;
}
section[data-testid="stSidebar"] div[data-testid="stFileUploader"] {
    background: rgba(255, 255, 255, 0.10);
    border: 1px solid rgba(255, 255, 255, 0.22);
    border-radius: 10px;
    padding: 6px 8px !important;
    margin-bottom: 4px !important;
}
section[data-testid="stSidebar"] div[data-testid*="FileUpload"] * {
    color: #FFFFFF !important;
    opacity: 1 !important;
}
section[data-testid="stSidebar"] div[data-testid*="FileUpload"] div {
    background-color: rgba(43, 10, 26, 0.35) !important;
}
section[data-testid="stSidebar"] div[data-testid="stFileUploaderDropzone"],
section[data-testid="stSidebar"] section[data-testid="stFileUploadDropzone"] {
    background: rgba(255, 255, 255, 0.08) !important;
    border: 1px dashed rgba(255, 255, 255, 0.45) !important;
    border-radius: 8px !important;
    padding: 6px 8px !important;
}
section[data-testid="stSidebar"] div[data-testid="stFileUploader"] button,
section[data-testid="stSidebar"] div[data-testid="stFileUploaderDropzone"] button,
section[data-testid="stSidebar"] section[data-testid="stFileUploadDropzone"] button {
    background: linear-gradient(135deg, #E30613, #F7941E) !important;
    color: #FFFFFF !important;
    border: none !important;
    border-radius: 6px !important;
    padding: 4px 8px !important;
    font-weight: 600 !important;
    font-size: 12px !important;
}
section[data-testid="stSidebar"] div[data-testid="stFileUploader"] button:hover {
    filter: brightness(1.08);
}
</style>
""", unsafe_allow_html=True)

logo_path = Path(globals().get("__file__", "Orientation_Dashboard.py")).resolve().parent / "assets" / "robi_logo.png"

logo_col, title_col = st.columns([1, 4])
with logo_col:
    if logo_path.exists():
        st.image(str(logo_path), width=180)
    else:
        st.warning("Robi logo file না পাওয়া গেছে: assets/robi_logo.png")
with title_col:
    st.title("📡 RAN Physical Parameter Orientation Audit")
    st.caption("2G / 4G / 5G Physical Dump → Sector-wise Matrix + Discrepancy + Antenna Inventory + Live-Cell Cross-Check")

# =========================================================
# 2G legacy sector-letter mapping
# ---------------------------------------------------------
# Some sites encode BOTH band and sector in one letter:
#   900  -> A, B, C, G, H
#   1800 -> D, E, F, I, J   (SAME physical sectors as A,B,C,G,H)
# So D/E/F/I/J must be folded onto their 900 parent sector letter
# when grouping into the matrix. NOTE: the explicit "Band" column in the
# source dump is always the authoritative source for which band a row is
# on -- this letter-map is only a FALLBACK for when the Band column is
# missing/blank. (Real dumps can reuse the exact same Cell Name across two
# Band rows, e.g. "D78AQ1C" appears for both 900 and 1800 -- in that case
# the Band column, not the letter, is what tells them apart.)
#
# Future naming will carry the band in the cell name itself, like 4G does
# (G09 / G18), with the sector letter staying the true parent sector -
# that format needs no letter-remapping and is handled separately below.
# =========================================================
_2G_LETTER_BAND_FALLBACK = {
    "A": "900", "B": "900", "C": "900", "G": "900", "H": "900",
    "D": "1800", "E": "1800", "F": "1800", "I": "1800", "J": "1800",
}
_2G_LETTER_TO_PARENT = {
    "D": "A", "E": "B", "F": "C", "I": "G", "J": "H",
}

METRIC_COL = {"Azimuth": "Antenna Azimuth", "Tilt": "Total Tilt", "Height": "AntennaMidHight_m"}

# Bump this whenever the shape of the `result` dict (built in run_pipeline)
# changes. If the app is hot-reloaded to a newer script version while a
# browser session is still open, st.session_state can be carrying a
# `result` dict saved by the OLD code -- which may be missing keys the new
# render code expects (this is exactly what caused the earlier
# `KeyError: 'downloads'`). get_current_result() below checks this tag and
# silently discards anything that doesn't match, instead of crashing.
RESULT_SCHEMA_VERSION = "v8.0"


def get_current_result():
    """
    Safe accessor for st.session_state["result"]: returns it only if present
    AND built by a matching schema version; otherwise clears the stale
    value and returns None so the UI falls back to the "please run" state
    instead of raising a KeyError on a field the old result doesn't have.
    """
    result = st.session_state.get("result")
    if result is not None and result.get("_schema_version") != RESULT_SCHEMA_VERSION:
        st.session_state["result"] = None
        return None
    return result


# =========================================================
# Helper Functions - parsing
# =========================================================

def circular_diff(a, b):
    """Smallest angle difference between two azimuths (0-180)"""
    if pd.isna(a) or pd.isna(b):
        return np.nan
    diff = abs(float(a) - float(b)) % 360
    return min(diff, 360 - diff)


def band_prefix_allowed(tech, prefix):
    if prefix == "N26":
        return tech == "5G"
    if prefix == "L26":
        return tech == "4G"
    return True


# =========================================================
# File loading
# =========================================================

class _NamedBytesIO(io.BytesIO):
    def __init__(self, name, data):
        super().__init__(data)
        self.name = name


def _read_csv_flexible(f, **kwargs):
    requested_encoding = kwargs.pop("encoding", None)
    encodings = [requested_encoding] if requested_encoding else ["utf-8-sig", "utf-8", "cp1252", "latin-1"]
    last_error = None
    for encoding in encodings:
        for delimiter in ["\t", ","]:
            f.seek(0)
            try:
                df = pd.read_csv(f, sep=delimiter, encoding=encoding, **kwargs)
                if delimiter == "\t" and df.shape[1] == 1:
                    continue
                return df
            except Exception as exc:
                last_error = exc
    f.seek(0)
    if last_error is not None:
        raise last_error
    return pd.read_csv(f, sep=",", **kwargs)


def _read_table(f):
    f.seek(0)
    if f.name.lower().endswith(".csv"):
        df = _read_csv_flexible(f)
    else:
        df = pd.read_excel(f)
    f.seek(0)
    return df


def _session_cache(name):
    if name not in st.session_state:
        st.session_state[name] = {}
    return st.session_state[name]


def _file_key(file_obj):
    size = getattr(file_obj, "size", None)
    if size is None:
        size = len(file_obj.getvalue())
    return file_obj.name, size


def get_cached_raw_dump(file_obj):
    cache = _session_cache("orientation_raw_dump_cache")
    key = _file_key(file_obj)
    if key not in cache:
        df = _read_table(_NamedBytesIO(file_obj.name, file_obj.getvalue()))
        df.columns = [str(c).strip() for c in df.columns]
        cache[key] = df
    return cache[key]


def normalize_dump(raw_df, tech):
    df = raw_df.copy()
    if "Last Updated Date" in df.columns:
        df["Last Updated Date"] = pd.to_datetime(df["Last Updated Date"], errors="coerce")
    else:
        df["Last Updated Date"] = pd.NaT
    df["Technology"] = tech
    if "Site Code" in df.columns:
        df["Site Code"] = df["Site Code"].astype(str).str.strip()
    return df


def get_cached_normalized_dump(file_obj, tech):
    cache = _session_cache("orientation_normalized_dump_cache")
    key = (*_file_key(file_obj), tech)
    if key not in cache:
        cache[key] = normalize_dump(get_cached_raw_dump(file_obj), tech)
    return cache[key]


def get_available_sites(*files):
    sites = set()
    for file_obj in files:
        if file_obj is not None:
            df = get_cached_raw_dump(file_obj)
            if "Site Code" in df.columns:
                sites.update(df["Site Code"].dropna().astype(str).str.strip().unique().tolist())
    return sorted(sites)


def load_and_normalize(file_obj, tech):
    """
    Raw load: just column-cleaning + date parsing + tagging Technology.
    Dismantled rows are KEPT here (needed for the live-cell cross-check).
    """
    return get_cached_normalized_dump(file_obj, tech)


def apply_site_filter(df, site_filter):
    if site_filter and "Site Code" in df.columns:
        return df[df["Site Code"].isin(site_filter)].copy()
    return df


def parse_dump(df, tech):
    if df.empty or "Cell Name" not in df.columns:
        return pd.DataFrame({col: pd.Series(dtype=object) for col in ["Sector", "Band_Clean", "Carrier"]})

    cell = df["Cell Name"].fillna("").astype(str).str.strip().str.upper()
    sector = pd.Series(np.nan, index=df.index, dtype=object)
    band = pd.Series(np.nan, index=df.index, dtype=object)
    carrier = pd.Series(np.nan, index=df.index, dtype=object)
    if "Band" in df.columns:
        band_text = df["Band"].fillna("").astype(str).str.upper()
    else:
        band_text = pd.Series("", index=df.index, dtype=object)

    extracted = cell.str.extract(r"([LN])26([A-C])([1-4])$")
    mask = extracted[0].notna() & extracted[0].map(lambda prefix: band_prefix_allowed(tech, prefix))
    sector.loc[mask] = extracted.loc[mask, 1]
    band.loc[mask] = "2600"
    carrier.loc[mask] = pd.to_numeric(extracted.loc[mask, 2], errors="coerce")

    extracted = cell.str.extract(r"(L09|L21|L26|L18|G09|G18|N26)([A-Z])$")
    mask = (
        extracted[0].notna() & sector.isna()
        & extracted[0].map(lambda prefix: band_prefix_allowed(tech, prefix))
    )
    sector.loc[mask] = extracted.loc[mask, 1]
    band.loc[mask] = extracted.loc[mask, 0].map({
        "L09": "900", "L21": "2100", "L26": "2600", "L18": "1800",
        "G09": "900", "G18": "1800", "N26": "2600",
    })

    extracted = cell.str.extract(r"(L[A-C])$")
    mask = extracted[0].notna() & sector.isna()
    sector.loc[mask] = cell.loc[mask].str[-1]
    band.loc[mask] = "1800"

    if tech == "2G":
        last_letter = cell.str.extract(r"([A-Z])$")[0]
        mask = last_letter.notna() & sector.isna()
        sector.loc[mask] = last_letter.loc[mask].map(_2G_LETTER_TO_PARENT).fillna(last_letter.loc[mask])
        band_900 = band_text.str.contains("900", regex=False)
        band_1800 = band_text.str.contains("1800", regex=False)
        mask_900 = mask & band.isna() & band_900
        band.loc[mask_900] = "900"
        mask_1800 = mask & band.isna() & band_1800
        band.loc[mask_1800] = "1800"
        fallback = last_letter.map(_2G_LETTER_BAND_FALLBACK)
        mask_fallback = mask & band.isna()
        band.loc[mask_fallback] = fallback.loc[mask_fallback]

    last_letter = cell.str.extract(r"([A-Z])$")[0]
    mask = last_letter.notna() & sector.isna()
    sector.loc[mask] = last_letter.loc[mask]
    for pattern, value in [
        (r"900|L09", "900"),
        (r"2100|L21", "2100"),
        (r"2600", "2600"),
        (r"L26", "2600"),
        (r"N26", "2600"),
        (r"1800|L18", "1800"),
    ]:
        if pattern == "L26" and tech != "4G":
            continue
        if pattern == "N26" and tech != "5G":
            continue
        band_mask = mask & band.isna() & band_text.str.contains(pattern, regex=True, na=False)
        band.loc[band_mask] = value

    if tech in {"4G", "5G"}:
        carrier_mask = (band == "2600") & carrier.notna()
        band.loc[carrier_mask] = (
            band.loc[carrier_mask] + "_C" + carrier.loc[carrier_mask].astype(int).astype(str)
        )

    return pd.DataFrame({
        "Sector": sector,
        "Band_Clean": band,
        "Carrier": carrier,
    }, index=df.index)


def clean_dump(raw_df, tech):
    """
    Takes an already-loaded raw dataframe (see load_and_normalize) and
    produces the matrix-ready, deduped, dismantled-free version.
    """
    df = raw_df.copy()
    if "Last Updated Date" not in df.columns:
        df["Last Updated Date"] = pd.NaT
    if "Technology" not in df.columns:
        df["Technology"] = tech
    if "Cell Name" not in df.columns or "Site Code" not in df.columns:
        st.warning(f"{tech} dump-এ 'Cell Name' বা 'Site Code' কলাম পাওয়া যায়নি—এই ফাইল স্কিপ করা হলো।")
        for col in ["Site Code", "Sector", "Band_Clean", "Carrier"]:
            if col not in df.columns:
                df[col] = pd.Series(dtype=object)
        return df.iloc[0:0].copy()

    # Remove dismantled cells
    if "Cell Dismantle Status" in df.columns:
        dismantled = df["Cell Dismantle Status"].fillna("").astype(str).str.upper().str.contains("DISMANTLE")
        df = df[~dismantled]

    # Parse sector / band / carrier
    parsed = parse_dump(df, tech)
    df["Sector"] = parsed["Sector"]
    df["Band_Clean"] = parsed["Band_Clean"]
    df["Carrier"] = parsed["Carrier"]

    # Keep only valid sector
    df = df[df["Sector"].notna()].copy()

    if tech == "4G" and not df.empty:
        carrier_2600 = df[
            df["Carrier"].notna() & df["Band_Clean"].astype(str).str.startswith("2600")
        ]
        if not carrier_2600.empty:
            carrier_sets = carrier_2600.groupby("Site Code")["Carrier"].apply(
                lambda values: set(values.astype(int))
            )
            discard_sites = {
                site for site, carriers in carrier_sets.items()
                if {1, 2, 3, 4}.issubset(carriers)
            }
            plain_2600 = (
                df["Site Code"].isin(discard_sites)
                & (df["Band_Clean"].astype(str) == "2600")
            )
            df = df[~plain_2600]

    # Keep latest record per (Cell Name, Band) -- NOT Cell Name alone:
    # the same raw Cell Name can legitimately appear once per Band (seen
    # in real 2G dumps), so deduping on Cell Name alone silently drops a
    # whole band's row.
    dedup_subset = ["Cell Name", "Band"] if "Band" in df.columns else ["Cell Name"]
    df = df.sort_values("Last Updated Date", ascending=False)
    df = df.drop_duplicates(subset=dedup_subset, keep="first")

    # Numeric conversion
    for col in ["Antenna Azimuth", "AntennaMidHight_m", "Total Tilt", "E tilt", "M tilt"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    # Total Tilt fallback
    if "Total Tilt" not in df.columns or df["Total Tilt"].isna().all():
        if "E tilt" in df.columns and "M tilt" in df.columns:
            df["Total Tilt"] = df["E tilt"].fillna(0) + df["M tilt"].fillna(0)

    return df


def get_cleaned_dump_cached(file_obj, raw_df, tech, site_filter):
    cache = _session_cache("orientation_clean_dump_cache")
    if not site_filter or "Site Code" not in raw_df.columns:
        key = (*_file_key(file_obj), tech, "__ALL__")
        if key not in cache:
            cache[key] = clean_dump(raw_df, tech)
        return cache[key]

    sites = list(site_filter)

    frames = []
    for site in sites:
        cache_site = None if pd.isna(site) else str(site)
        key = (*_file_key(file_obj), tech, cache_site)
        if key not in cache:
            if "Site Code" not in raw_df.columns:
                subset = raw_df.copy()
            elif cache_site is None:
                subset = raw_df[raw_df["Site Code"].isna()].copy()
            else:
                subset = raw_df[raw_df["Site Code"].astype(str).str.strip() == cache_site].copy()
            if subset.empty:
                continue
            cache[key] = clean_dump(subset, tech)
        frames.append(cache[key])

    if not frames:
        return clean_dump(raw_df.iloc[0:0], tech)
    return pd.concat(frames, ignore_index=True)


# =========================================================
# Matrix building
# =========================================================

def build_matrix(combined):
    if combined.empty:
        return pd.DataFrame(columns=["Site Code", "Sector"])

    records = []

    for (site, sector), grp in combined.groupby(["Site Code", "Sector"]):
        row = {"Site Code": site, "Sector": sector}

        for (tech, band), g in grp.groupby(["Technology", "Band_Clean"]):
            if pd.isna(band):
                continue
            key = f"{tech}_{band}"

            az = g["Antenna Azimuth"].dropna()
            tilt = g["Total Tilt"].dropna()
            height = g["AntennaMidHight_m"].dropna()
            model = g["Antenna Model"].dropna() if "Antenna Model" in g.columns else pd.Series(dtype=object)
            last = g["Last Updated Date"].max()

            row[f"{key}_Azimuth"] = az.iloc[0] if not az.empty else np.nan
            row[f"{key}_Tilt"] = tilt.iloc[0] if not tilt.empty else np.nan
            row[f"{key}_Height"] = height.iloc[0] if not height.empty else np.nan
            row[f"{key}_AntennaModel"] = model.iloc[0] if not model.empty else None
            row[f"{key}_LastUpdate"] = last

        records.append(row)

    matrix = pd.DataFrame(records)

    preferred = ["Site Code", "Sector"]
    metric_order = {name: index for index, name in enumerate(
        ["Azimuth", "Tilt", "Height", "AntennaModel", "LastUpdate"]
    )}
    for tech in ["2G", "4G", "5G"]:
        for band in ["900", "1800", "2100", "2600"]:
            band_columns = [c for c in matrix.columns if c.startswith(f"{tech}_{band}_")]
            band_columns.sort(key=lambda c: (metric_order.get(c.rsplit("_", 1)[-1], 99), c))
            preferred.extend(band_columns)

    other = [c for c in matrix.columns if c not in preferred]
    return matrix[preferred + other]


def filter_matrix_metrics(matrix, include_az, include_tilt, include_height):
    excluded = []
    if not include_az:
        excluded.append("Azimuth")
    if not include_tilt:
        excluded.append("Tilt")
    if not include_height:
        excluded.append("Height")
    if not excluded:
        return matrix
    columns = [
        col for col in matrix.columns
        if not any(col.endswith(f"_{metric}") for metric in excluded)
    ]
    return matrix[columns]


def extract_metric_matrix(matrix, metric):
    metric_columns = [c for c in matrix.columns if c.endswith(f"_{metric}")]
    if not metric_columns:
        return matrix.iloc[0:0]
    return matrix[["Site Code", "Sector"] + metric_columns]


# =========================================================
# Discrepancies (pairwise detail, used to drive highlighting)
# =========================================================

def find_discrepancies(combined, az_th=0.0, tilt_th=0.0, height_th=0.0,
                       include_azimuth=True, include_tilt=True, include_height=True):
    az_rows, tilt_rows, height_rows = [], [], []

    for (site, sector), group in combined.groupby(["Site Code", "Sector"]):
        items = list(group.groupby(["Technology", "Band_Clean"]))

        for i in range(len(items)):
            for j in range(i + 1, len(items)):
                (t1, b1), g1 = items[i]
                (t2, b2), g2 = items[j]

                if pd.isna(b1) or pd.isna(b2):
                    continue

                label1 = f"{t1}-{b1}"
                label2 = f"{t2}-{b2}"

                if include_azimuth:
                    az1 = g1["Antenna Azimuth"].dropna()
                    az2 = g2["Antenna Azimuth"].dropna()
                    if not az1.empty and not az2.empty:
                        diff = circular_diff(az1.iloc[0], az2.iloc[0])
                        if diff > az_th:
                            az_rows.append({
                                "Site Code": site, "Sector": sector,
                                "Band1": label1, "Azimuth1": az1.iloc[0],
                                "Band2": label2, "Azimuth2": az2.iloc[0],
                                "Difference_deg": round(diff, 1),
                                "Severity": "High" if diff >= 15 else "Medium"
                            })

                if include_tilt:
                    t1v = g1["Total Tilt"].dropna()
                    t2v = g2["Total Tilt"].dropna()
                    if not t1v.empty and not t2v.empty:
                        diff = abs(t1v.iloc[0] - t2v.iloc[0])
                        if diff > tilt_th:
                            tilt_rows.append({
                                "Site Code": site, "Sector": sector,
                                "Band1": label1, "Tilt1": t1v.iloc[0],
                                "Band2": label2, "Tilt2": t2v.iloc[0],
                                "Difference_deg": round(diff, 1),
                                "Severity": "Medium"
                            })

                if include_height:
                    h1 = g1["AntennaMidHight_m"].dropna()
                    h2 = g2["AntennaMidHight_m"].dropna()
                    if not h1.empty and not h2.empty:
                        diff = abs(h1.iloc[0] - h2.iloc[0])
                        if diff > height_th:
                            height_rows.append({
                                "Site Code": site, "Sector": sector,
                                "Band1": label1, "Height1_m": h1.iloc[0],
                                "Band2": label2, "Height2_m": h2.iloc[0],
                                "Difference_m": round(diff, 1),
                                "Severity": "Low"
                            })

    return pd.DataFrame(az_rows), pd.DataFrame(tilt_rows), pd.DataFrame(height_rows)


def build_2g_4g_azimuth_gap(combined):
    rows = []
    for (site, sector), group in combined.groupby(["Site Code", "Sector"]):
        group_2g = group[group["Technology"] == "2G"]
        group_4g = group[group["Technology"] == "4G"]
        if group_2g.empty or group_4g.empty:
            continue

        for (band_2g, data_2g) in group_2g.groupby("Band_Clean"):
            if pd.isna(band_2g):
                continue
            azimuths_2g = sorted(data_2g["Antenna Azimuth"].dropna().unique())
            for (band_4g, data_4g) in group_4g.groupby("Band_Clean"):
                if pd.isna(band_4g):
                    continue
                azimuths_4g = sorted(data_4g["Antenna Azimuth"].dropna().unique())
                for azimuth_2g in azimuths_2g:
                    for azimuth_4g in azimuths_4g:
                        signed_gap = ((float(azimuth_4g) - float(azimuth_2g) + 180) % 360) - 180
                        gap = abs(signed_gap)
                        if signed_gap > 0:
                            direction = "Clockwise"
                        elif signed_gap < 0:
                            direction = "Counter-clockwise"
                        else:
                            direction = "Same direction"
                        rows.append({
                            "Site Code": site,
                            "Sector": sector,
                            "2G Band": str(band_2g),
                            "2G Azimuth": float(azimuth_2g),
                            "4G Band": str(band_4g),
                            "4G Azimuth": float(azimuth_4g),
                            "Signed Gap_deg": round(signed_gap, 1),
                            "Gap_deg": round(gap, 1),
                            "Direction": direction,
                            "Same Band": str(band_2g) == str(band_4g),
                            "Comment": (
                                f"2G-{band_2g} {float(azimuth_2g):g}° vs 4G-{band_4g} "
                                f"{float(azimuth_4g):g}°; gap {gap:.1f}° ({direction})."
                            ),
                        })
    return pd.DataFrame(rows)


def summary_band_key(tech, band):
    band = str(band)
    if tech == "2G":
        if band.startswith("900"):
            return "G900"
        if band.startswith("1800"):
            return "G1800"
    elif tech == "4G":
        if band.startswith("900"):
            return "L900"
        if band.startswith("1800"):
            return "L1800"
        if band.startswith("2100"):
            return "L2100"
        if band.startswith("2600"):
            return "L2600"
    elif tech == "5G" and band.startswith("2600"):
        return "N2600"
    return None


def summary_pair_counts(diff_df):
    band_columns = ["G900", "G1800", "L900", "L1800", "L2100", "L2600", "N2600"]
    counts = {column: 0 for column in band_columns}
    if diff_df.empty:
        return counts
    for _, row in diff_df.iterrows():
        involved = set()
        for column in ["Band1", "Band2"]:
            tech, band = str(row[column]).split("-", 1)
            key = summary_band_key(tech, band)
            if key:
                involved.add(key)
        for key in involved:
            counts[key] += 1
    return counts


def summary_gap_counts(gap_df):
    band_columns = ["G900", "G1800", "L900", "L1800", "L2100", "L2600", "N2600"]
    counts = {column: 0 for column in band_columns}
    if gap_df.empty:
        return counts
    for _, row in gap_df.iterrows():
        involved = {
            summary_band_key("2G", row["2G Band"]),
            summary_band_key("4G", row["4G Band"]),
        }
        for key in involved:
            if key:
                counts[key] += 1
    return counts


def combined_band_mask(combined, band_column):
    tech = {"G": "2G", "L": "4G", "N": "5G"}[band_column[0]]
    band = band_column[1:]
    band_values = combined["Band_Clean"].astype(str)
    return (
        (combined["Technology"] == tech)
        & band_values.str.match(rf"^{re.escape(band)}(?:_|$)")
    )


def build_active_cell_breakdown(combined):
    rows = [
        {"Technology": "2G", "Active Cells": int((combined["Technology"] == "2G").sum())},
        {"Technology": "4G", "Active Cells": int((combined["Technology"] == "4G").sum())},
        {"Technology": "4G L18", "Active Cells": int(combined_band_mask(combined, "L1800").sum())},
        {"Technology": "4G L21", "Active Cells": int(combined_band_mask(combined, "L2100").sum())},
        {"Technology": "4G L26", "Active Cells": int(combined_band_mask(combined, "L2600").sum())},
        {"Technology": "4G L09", "Active Cells": int(combined_band_mask(combined, "L900").sum())},
        {"Technology": "5G", "Active Cells": int((combined["Technology"] == "5G").sum())},
    ]
    return pd.DataFrame(rows)


def build_band_summary(combined, matrix, az_df, tilt_df, height_df, gap_df,
                       include_az, include_tilt, include_height):
    band_columns = ["G900", "G1800", "L900", "L1800", "L2100", "L2600", "N2600"]
    rows = []

    def add_row(metric, count, band_counts):
        row = {"Metric": metric, "Count": int(count)}
        row.update({column: int(band_counts.get(column, 0)) for column in band_columns})
        rows.append(row)

    site_counts, sector_counts, cell_counts = {}, {}, {}
    for column in band_columns:
        mask = combined_band_mask(combined, column)
        site_counts[column] = combined.loc[mask, "Site Code"].nunique()
        sector_counts[column] = combined.loc[mask, ["Site Code", "Sector"]].drop_duplicates().shape[0]
        cell_counts[column] = int(mask.sum())

    add_row("Total Sites", matrix["Site Code"].nunique(), site_counts)
    add_row("Total Sectors", len(matrix), sector_counts)
    add_row("Active Cells", len(combined), cell_counts)
    if include_az:
        add_row("Azimuth Discrepancies", len(az_df), summary_pair_counts(az_df))
    if include_tilt:
        add_row("Tilt Discrepancies", len(tilt_df), summary_pair_counts(tilt_df))
    if include_height:
        add_row("Height Discrepancies", len(height_df), summary_pair_counts(height_df))
    if include_az:
        add_row("2G-4G Azimuth Gaps", len(gap_df), summary_gap_counts(gap_df))

    return pd.DataFrame(rows, columns=["Metric", "Count"] + band_columns)


def filter_matrix_to_mismatched(metric_matrix, diff_df):
    if diff_df.empty:
        return metric_matrix.iloc[0:0]
    keys = set(zip(diff_df["Site Code"], diff_df["Sector"]))
    mask = metric_matrix.apply(lambda r: (r["Site Code"], r["Sector"]) in keys, axis=1)
    return metric_matrix[mask]


# =========================================================
# Antenna inventory
# =========================================================

def build_antenna_summary(combined, active_live_cells=None):
    if "Antenna Model" not in combined.columns:
        return pd.DataFrame(), pd.DataFrame()

    valid = combined.copy()
    if active_live_cells:
        def is_live_active(row):
            tech = row.get("Technology")
            if tech not in active_live_cells:
                return True
            cell = str(row.get("Cell Name", "")).strip().upper()
            return cell in active_live_cells[tech]

        valid = valid[valid.apply(is_live_active, axis=1)]

    if "Cell Dismantle Status" in valid.columns:
        dismantled = valid["Cell Dismantle Status"].fillna("").astype(str).str.upper().str.contains("DISMANTLE")
        valid = valid[~dismantled]

    # NOTE: .astype(str) on an object column does NOT turn a real NaN into
    # the string "nan" (only numeric-dtype columns do that) -- it leaves an
    # actual missing value in place. fillna("") first avoids that trap.
    valid["Antenna Model"] = valid["Antenna Model"].fillna("").astype(str).str.strip()
    valid = valid[valid["Antenna Model"] != ""]

    if valid.empty:
        return pd.DataFrame(), pd.DataFrame()

    # One physical antenna = one (Site, Sector, Antenna Model) unit, shared
    # across whichever technologies/bands actually use it.
    units = valid.drop_duplicates(subset=["Site Code", "Sector", "Antenna Model"])

    sector_summary = (
        units.groupby(["Site Code", "Sector"])
        .agg(Unique_Antenna_Count=("Antenna Model", "nunique"),
             Antenna_Models=("Antenna Model", lambda x: ", ".join(sorted(set(x)))))
        .reset_index()
    )

    antenna_list = (
        units.groupby("Antenna Model")
        .size()
        .reset_index(name="Total_Count")
        .sort_values("Total_Count", ascending=False)
        .reset_index(drop=True)
    )
    return sector_summary, antenna_list


# =========================================================
# Live-cell vs Cell Dismantle Status cross-check
# =========================================================

def read_live_cell_file(f):
    f.seek(0)
    if f.name.lower().endswith(".csv"):
        raw = _read_csv_flexible(f, header=None, dtype=str)
    else:
        raw = pd.read_excel(f, header=None, dtype=str)
    f.seek(0)

    header_row_idx = 0
    for i in range(min(8, len(raw))):
        row_vals = raw.iloc[i].fillna("").astype(str)
        normalized = row_vals.str.upper().str.replace(r"[^A-Z0-9]", "", regex=True)
        if normalized.isin(["CELLNAME", "CELL", "CELLID"]).any() or \
                row_vals.str.contains("Cell Name", case=False, na=False).any():
            header_row_idx = i
            break

    header = raw.iloc[header_row_idx].fillna("").astype(str).str.strip().str.lstrip("*").str.strip()
    data = raw.iloc[header_row_idx + 1:].copy()
    data.columns = header
    data = data.reset_index(drop=True).dropna(how="all")
    data.columns = [str(c).strip() for c in data.columns]

    rename = {}
    for col in data.columns:
        key = re.sub(r"[^A-Z0-9]", "", col.upper())
        if key in {"BSCNAME", "BSC"}:
            rename[col] = "BSC Name"
        elif key in {"CELLNAME", "CELL", "CELLID"}:
            rename[col] = "Cell Name"
        elif key in {"BTSNAME", "BTS", "SITECODE", "SITE"}:
            rename[col] = "BTS Name"
        elif key.startswith("ACTIV") or key in {"ACTSTATUS", "STATUS", "LIVESTATUS"}:
            rename[col] = "Live Cell Status"
    data = data.rename(columns=rename)

    if data.columns.duplicated().any():
        consolidated = {}
        for col in dict.fromkeys(data.columns):
            matches = data.loc[:, data.columns == col]
            matches = matches.replace(r"^\s*$", np.nan, regex=True)
            consolidated[col] = matches.bfill(axis=1).iloc[:, 0]
        data = pd.DataFrame(consolidated, index=data.index)

    if "Cell Name" in data.columns:
        repeated_header = data["Cell Name"].fillna("").astype(str).str.strip().str.upper().isin(
            ["CELLNAME", "CELL NAME", "CELL"]
        )
        data = data[~repeated_header]
        data = data[data["Cell Name"].notna()]
    return data.reset_index(drop=True)


def get_cached_live_df(file_obj):
    cache = _session_cache("orientation_live_dump_cache")
    key = _file_key(file_obj)
    if key not in cache:
        cache[key] = read_live_cell_file(file_obj)
    return cache[key]


def _normalize_live_status(value):
    return re.sub(r"[\s\-]+", "_", str(value).strip().upper())


def _is_active_live_status(value):
    status = _normalize_live_status(value)
    return status in {
        "CELL_ACTIVE", "CELL_ACTIVATED", "ACTIVATED", "ACTIVE",
        "ACT_STATUS", "ACTIVE_STATUS", "ACTIVESTATUS", "A", "1", "TRUE", "YES", "ON",
    }


def _display_status(value):
    if _is_active_live_status(value):
        return "ACTIVE"
    return str(value).strip().upper()


def get_active_live_cells(live_files):
    active_cells = {}
    for tech, live_f in live_files.items():
        if live_f is None:
            continue
        live_df = get_cached_live_df(live_f)
        cell_col = _find_col(live_df, "Cell Name")
        status_col = _find_col(live_df, "Live Cell Status") or _find_col(live_df, "activ")
        if cell_col is None or status_col is None:
            active_cells[tech] = set()
            continue
        cells = live_df.loc[
            live_df[status_col].apply(_is_active_live_status), cell_col
        ].dropna().astype(str).str.strip().str.upper()
        active_cells[tech] = set(cells)
    return active_cells


def _find_col(df, keyword):
    keyword = str(keyword).strip().lower()
    for c in df.columns:
        if str(c).strip().lower() == keyword:
            return c
    for c in df.columns:
        if keyword in str(c).lower():
            return c
    return None


def live_cell_site_sector(cell_name):
    cell = str(cell_name).strip().upper()
    if not cell or cell == "NAN":
        return "", ""
    return cell[:7], cell[-1]


def build_live_mismatch(raw_dumps_full, live_files, site_filter=None):
    rows = []
    columns = [
        "Technology", "Site Code", "Sector", "BTS Name", "BSC Name", "Cell Name",
        "Live Cell Status", "Physical Database Status", "Comment"
    ]
    if site_filter:
        site_filter = {str(site).strip().upper() for site in site_filter}

    for tech, live_f in live_files.items():
        if live_f is None:
            continue

        live_df = get_cached_live_df(live_f)
        cell_col = _find_col(live_df, "Cell Name")
        status_col = _find_col(live_df, "Live Cell Status") or _find_col(live_df, "activ") or \
            _find_col(live_df, "status")
        if cell_col is None or status_col is None:
            continue

        bts_col = _find_col(live_df, "BTS Name") or _find_col(live_df, "BTS") or \
            _find_col(live_df, "Site")
        bsc_col = _find_col(live_df, "BSC Name") or _find_col(live_df, "BSC")

        if tech in raw_dumps_full:
            dump = raw_dumps_full[tech].copy()
        else:
            dump = pd.DataFrame(columns=["Cell Name", "Last Updated Date", "Cell Dismantle Status"])
        if "Cell Name" not in dump.columns:
            continue
        if "Last Updated Date" not in dump.columns:
            dump["Last Updated Date"] = pd.NaT
        dump["Cell Name"] = dump["Cell Name"].fillna("").astype(str).str.strip().str.upper()
        if "Site Code" not in dump.columns:
            dump["Site Code"] = dump["Cell Name"].str[:7]
        else:
            dump["Site Code"] = dump["Site Code"].fillna(dump["Cell Name"].str[:7])
        dump["Site Code"] = dump["Site Code"].astype(str).str.strip().str.upper()
        parsed = parse_dump(dump, tech)
        dump["Sector"] = parsed["Sector"]
        dump["Sector"] = dump["Sector"].fillna(dump["Cell Name"].str[-1]).fillna("")
        dump["Sector"] = dump["Sector"].astype(str).str.strip().str.upper()
        if "Cell Dismantle Status" not in dump.columns:
            dump["Cell Dismantle Status"] = ""
        dump["Physical Database Status"] = dump["Cell Dismantle Status"].fillna("").astype(str).str.strip().str.upper()
        dump["Physical Database Status"] = dump["Physical Database Status"].replace("", "NOT SPECIFIED").apply(_display_status)
        dump = dump.sort_values("Last Updated Date", ascending=False, na_position="last")

        dump_status = {}
        sector_status = {}
        status_rows = dump[["Cell Name", "Site Code", "Sector", "Physical Database Status"]]
        for cell, site, sector, status in status_rows.itertuples(index=False, name=None):
            dump_status.setdefault(cell, status)
            sector_status.setdefault((site, sector), status)

        for _, live_row in live_df.iterrows():
            cell = str(live_row[cell_col]).strip().upper()
            if not cell or cell == "NAN":
                continue
            if tech == "5G":
                site_code, sector = live_cell_site_sector(cell)
            else:
                site_code = str(live_row[bts_col]).strip().upper() if bts_col else ""
                if not site_code or site_code == "NAN":
                    site_code = cell[:7]
                if site_filter and site_code not in site_filter and cell[:7] in site_filter:
                    site_code = cell[:7]
                parsed_live = parse_dump(pd.DataFrame({"Cell Name": [cell]}), tech)
                sector = ""
                if not parsed_live.empty and pd.notna(parsed_live["Sector"].iloc[0]):
                    sector = str(parsed_live["Sector"].iloc[0]).strip().upper()
                if not sector:
                    sector = cell[-1]
            if site_filter and site_code not in site_filter:
                alternate_site = str(live_row[bts_col]).strip().upper() if bts_col else ""
                if alternate_site not in site_filter:
                    continue
                site_code = alternate_site
            raw_live_status = live_row[status_col]
            live_status = _display_status(raw_live_status)
            is_active = _is_active_live_status(raw_live_status)
            if not is_active:
                continue
            if tech == "5G":
                physical_status = sector_status.get((site_code, sector), dump_status.get(cell, "NOT FOUND IN PHYSICAL DUMP"))
            else:
                physical_status = dump_status.get(cell, sector_status.get((site_code, sector), "NOT FOUND IN PHYSICAL DUMP"))
            if physical_status == "NOT FOUND IN PHYSICAL DUMP":
                comment = "Live cell is active but is missing from physical dump."
            elif "DISMANTLE" in physical_status:
                comment = "Live cell is active but physical dump marks it dismantled."
            else:
                continue

            rows.append({
                "Technology": tech,
                "Site Code": site_code,
                "Sector": sector,
                "BTS Name": str(live_row[bts_col]).strip() if bts_col else "",
                "BSC Name": str(live_row[bsc_col]).strip() if bsc_col else "",
                "Cell Name": cell,
                "Live Cell Status": live_status,
                "Physical Database Status": physical_status,
                "Comment": comment,
            })

    return pd.DataFrame(rows, columns=columns)


# =========================================================
# Correction suggestion output (same shape as input + recommended cols)
# =========================================================

def select_sector_reference(grp):
    candidates = grp.copy()
    if "Cell Dismantle Status" in candidates.columns:
        dismantled = candidates["Cell Dismantle Status"].fillna("").astype(str).str.upper().str.contains("DISMANTLE")
        candidates = candidates[~dismantled]
    if "Last Updated Date" not in candidates.columns:
        return None
    candidates = candidates[candidates["Last Updated Date"].notna()]
    if candidates.empty:
        return None
    dedup_subset = ["Cell Name", "Band"] if "Band" in candidates.columns else ["Cell Name"]
    candidates = candidates.sort_values("Last Updated Date", ascending=False).drop_duplicates(
        subset=dedup_subset, keep="first"
    )
    candidates["_reference_priority"] = (
        (candidates["Technology"] == "2G")
        & (candidates["Band_Clean"].astype(str) == "1800")
    ).astype(int)
    candidates = candidates.sort_values(
        ["Last Updated Date", "_reference_priority"], ascending=[False, True]
    )
    return candidates.iloc[0]


def build_correction_output(combined, include_az, include_tilt, include_height,
                            az_th, tilt_th, height_th):
    metric_settings = []
    if include_az:
        metric_settings.append(("Azimuth", az_th, "°"))
    if include_tilt:
        metric_settings.append(("Tilt", tilt_th, "°"))
    if include_height:
        metric_settings.append(("Height", height_th, "m"))

    reference_rows = {}
    for (site, sector), grp in combined.groupby(["Site Code", "Sector"]):
        reference = select_sector_reference(grp)
        if reference is not None:
            reference_rows[(site, sector)] = reference

    def reference_value(row, metric):
        reference = reference_rows.get((row["Site Code"], row["Sector"]))
        if reference is None:
            return np.nan
        return reference.get(METRIC_COL[metric], np.nan)

    outputs = {}
    for tech in combined["Technology"].unique():
        out = combined[combined["Technology"] == tech].copy()
        if "Cell Dismantle Status" in out.columns:
            dismantled = out["Cell Dismantle Status"].fillna("").astype(str).str.upper().str.contains("DISMANTLE")
            out = out[~dismantled]
        for metric, _, _ in metric_settings:
            out[f"Recommended {metric}"] = out.apply(
                lambda row, metric=metric: reference_value(row, metric), axis=1
            )

        change_mask = pd.Series(False, index=out.index)
        for metric, threshold, _ in metric_settings:
            current_col = METRIC_COL[metric]
            if current_col not in out.columns:
                continue
            current = pd.to_numeric(out[current_col], errors="coerce")
            recommended = pd.to_numeric(out[f"Recommended {metric}"], errors="coerce")
            difference = (current - recommended).abs()
            if metric == "Azimuth":
                difference = difference % 360
                difference = np.minimum(difference, 360 - difference)
            change_mask = change_mask | (
                recommended.notna() & (current.isna() | (difference > threshold))
            )
        out = out[change_mask].copy()
        if out.empty:
            outputs[tech] = out
            continue

        def reference_label(row):
            reference = reference_rows.get((row["Site Code"], row["Sector"]))
            if reference is None:
                return ""
            updated = reference["Last Updated Date"]
            updated_text = updated.strftime("%Y-%m-%d") if pd.notna(updated) else ""
            return f"{reference['Technology']}-{reference['Band_Clean']} / {reference['Cell Name']} / {updated_text}"

        out["Recommendation Reference"] = out.apply(reference_label, axis=1)

        def make_comment(row):
            parts = []
            for metric, _, unit in metric_settings:
                recommended = row[f"Recommended {metric}"]
                if pd.notna(recommended):
                    current = row.get(METRIC_COL[metric], np.nan)
                    current_text = f"{float(current):g}{unit}" if pd.notna(current) else "missing"
                    parts.append(f"{metric} {float(recommended):g}{unit} (current {current_text})")
            reference = row["Recommendation Reference"] or "latest updated cell"
            return f"Reference: {reference}. " + "; ".join(parts)

        out["Recommendation Comment"] = out.apply(make_comment, axis=1)
        pair_columns = []
        for metric, _, _ in metric_settings:
            current_col = METRIC_COL[metric]
            recommended_col = f"Recommended {metric}"
            if current_col in out.columns and recommended_col in out.columns:
                pair_columns.extend([current_col, recommended_col])
        base_columns = [
            col for col in out.columns
            if col not in pair_columns
            and col not in {"Recommendation Reference", "Recommendation Comment"}
        ]
        out = out[base_columns + pair_columns + ["Recommendation Reference", "Recommendation Comment"]]
        out = out.drop(columns=["Band_Clean"], errors="ignore")
        outputs[tech] = out
    return outputs, reference_rows


def sector_from_sec(sec):
    value = str(sec).strip().upper()
    return value[-1] if value and value != "NAN" else ""


def sector_azimuth_value(grp):
    if grp is None or grp.empty:
        return np.nan
    reference = select_sector_reference(grp)
    if reference is not None and "Antenna Azimuth" in reference.index and has_scalar_value(reference["Antenna Azimuth"]):
        return reference["Antenna Azimuth"]
    if "Antenna Azimuth" not in grp.columns:
        return np.nan
    candidates = grp[grp["Antenna Azimuth"].notna()]
    if candidates.empty:
        return np.nan
    if "Last Updated Date" in candidates.columns:
        candidates = candidates.sort_values("Last Updated Date", ascending=False, na_position="last")
    return candidates.iloc[0]["Antenna Azimuth"]


def build_sector_azimuth_lookup(combined):
    lookup = {}
    if combined.empty or "Site Code" not in combined.columns or "Sector" not in combined.columns:
        return lookup
    for (site, sector), grp in combined.groupby(["Site Code", "Sector"]):
        lookup[(str(site).strip().upper(), str(sector).strip().upper())] = sector_azimuth_value(grp)
    return lookup


def site_tracker_coordinates(site_tracker_df):
    if site_tracker_df is None or site_tracker_df.empty:
        return {}
    site_col = _find_col(site_tracker_df, "Site Code") or _find_col(site_tracker_df, "Site")
    code_col = _find_col(site_tracker_df, "Code")
    lat_col = _find_col(site_tracker_df, "Latitude")
    lon_col = _find_col(site_tracker_df, "Longitude")
    if not site_col or not lat_col or not lon_col:
        return {}
    coordinates = {}
    for _, row in site_tracker_df.iterrows():
        for col in [site_col] + ([code_col] if code_col else []):
            site = str(row[col]).strip().upper()
            if site and site != "NAN":
                coordinates.setdefault(site, (row[lat_col], row[lon_col]))
    return coordinates


def has_scalar_value(value):
    return pd.notna(value) and (not isinstance(value, str) or bool(value.strip()))


def ret_value(row, column):
    if column not in row.index or not has_scalar_value(row[column]):
        return np.nan
    value = row[column]
    numeric = pd.to_numeric(value, errors="coerce")
    return numeric if pd.notna(numeric) else value


def tilt_value(row):
    if row is None:
        return np.nan
    for column in ["Total Tilt", "ET", "ET Value", "Electrical Tilt"]:
        if column in row.index and has_scalar_value(row[column]):
            return row[column]
    if "E tilt" in row.index and "M tilt" in row.index:
        e_tilt = pd.to_numeric(row["E tilt"], errors="coerce")
        m_tilt = pd.to_numeric(row["M tilt"], errors="coerce")
        if pd.notna(e_tilt) or pd.notna(m_tilt):
            return (0 if pd.isna(e_tilt) else e_tilt) + (0 if pd.isna(m_tilt) else m_tilt)
    return np.nan


def band_physical_row(group, tech, band, prefix):
    if group is None or group.empty:
        return None
    tech_mask = group["Technology"].astype(str).str.upper() == tech
    band_mask = pd.Series(False, index=group.index)
    if "Band_Clean" in group.columns:
        band_mask = group["Band_Clean"].astype(str).str.match(rf"^{re.escape(band)}(?:_|$)")
    mask = tech_mask & band_mask
    if not mask.any() and "Cell Name" in group.columns:
        mask = tech_mask & group["Cell Name"].astype(str).str.upper().str.contains(prefix, regex=False)
    candidates = group[mask]
    if candidates.empty:
        return None
    if "Last Updated Date" in candidates.columns:
        candidates = candidates.sort_values("Last Updated Date", ascending=False, na_position="last")
    return candidates.iloc[0]


def build_sector_azimuth_ret(combined, mapping_df, azimuth_lookup=None):
    if mapping_df is None or mapping_df.empty:
        return pd.DataFrame()
    site_col = _find_col(mapping_df, "Site")
    sec_col = _find_col(mapping_df, "Sec")
    if not site_col or not sec_col:
        return pd.DataFrame()
    if azimuth_lookup is None:
        azimuth_lookup = build_sector_azimuth_lookup(combined)
    specs = [
        ("L18", "4G", "1800", "L18", "L18/G18_RET"),
        ("G18", "2G", "1800", "G18", "L18/G18_RET"),
        ("L21", "4G", "2100", "L21", "L21_RET"),
        ("L26", "4G", "2600", "L26", "L26_RET"),
        ("N26", "5G", "2600", "N26", "N26_RET"),
        ("L09", "4G", "900", "L09", "L09/G9_RET"),
        ("G09", "2G", "900", "G09", "L09/G9_RET"),
    ]
    rows = []
    mapping = mapping_df.drop_duplicates(subset=[site_col, sec_col])
    for _, map_row in mapping.iterrows():
        if not has_scalar_value(map_row[site_col]) or not has_scalar_value(map_row[sec_col]):
            continue
        site = str(map_row[site_col]).strip().upper()
        sec = str(map_row[sec_col]).strip().upper()
        sector = sector_from_sec(sec)
        if combined.empty:
            group = combined
        else:
            group = combined[
                (combined["Site Code"].astype(str).str.strip().str.upper() == site)
                & (combined["Sector"].astype(str).str.strip().str.upper() == sector)
            ]
        row_out = {
            "Site": site,
            "Sec": sec,
            "Azimuth": azimuth_lookup.get((site, sector), np.nan),
        }
        for label, tech, band, prefix, ret_col in specs:
            physical = band_physical_row(group, tech, band, prefix)
            row_out[f"{label} Tilt"] = tilt_value(physical)
            row_out[f"{label} RET"] = ret_value(map_row, ret_col)
        rows.append(row_out)
    return pd.DataFrame(rows)


def enrich_ta_ret_mapping(mapping_df, site_tracker_df, azimuth_lookup=None):
    if mapping_df is None or mapping_df.empty:
        return pd.DataFrame()
    enriched = mapping_df.copy()
    site_col = _find_col(enriched, "Site")
    sec_col = _find_col(enriched, "Sec")
    if not site_col or not sec_col:
        return enriched
    if azimuth_lookup is None:
        azimuth_lookup = {}
    coordinates = site_tracker_coordinates(site_tracker_df)
    for col in ["Latitude", "Longitude", "Azimuth"]:
        if col in enriched.columns:
            enriched = enriched.drop(columns=[col])
    site_index = enriched.columns.get_loc(site_col)
    lat_values, lon_values, az_values = [], [], []
    for _, row in enriched.iterrows():
        site = str(row[site_col]).strip().upper()
        sec = str(row[sec_col]).strip().upper()
        lat, lon = coordinates.get(site, (np.nan, np.nan))
        lat_values.append(lat)
        lon_values.append(lon)
        az_values.append(azimuth_lookup.get((site, sector_from_sec(sec)), np.nan))
    enriched.insert(site_index + 1, "Latitude", lat_values)
    enriched.insert(site_index + 2, "Longitude", lon_values)
    sec_index = enriched.columns.get_loc(sec_col)
    enriched.insert(sec_index + 1, "Azimuth", az_values)
    return enriched


# =========================================================
# Excel highlighting helpers
# =========================================================

def build_highlight_map(diff_df, metric_name):
    """
    dict: (Site Code, Sector, column_name_in_metric_matrix) -> [comment lines]
    """
    hl = {}
    if diff_df.empty:
        return hl
    unit = "m" if metric_name == "Height" else "°"
    diff_col = "Difference_m" if metric_name == "Height" else "Difference_deg"

    for _, r in diff_df.iterrows():
        site, sector = r["Site Code"], r["Sector"]
        t1, b1 = r["Band1"].split("-", 1)
        t2, b2 = r["Band2"].split("-", 1)
        col1 = f"{t1}_{b1}_{metric_name}"
        col2 = f"{t2}_{b2}_{metric_name}"
        diff_val = r[diff_col]
        hl.setdefault((site, sector, col1), []).append(f"vs {t2}-{b2}: diff {diff_val}{unit}")
        hl.setdefault((site, sector, col2), []).append(f"vs {t1}-{b1}: diff {diff_val}{unit}")
    return hl


def style_header(ws, n_cols):
    fill = PatternFill(start_color="0B3D91", end_color="0B3D91", fill_type="solid")
    font = Font(color="FFFFFF", bold=True)
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center")


def apply_highlights(ws, df, highlight_map, fill_color="FFF59D"):
    if df.empty or not highlight_map:
        return
    fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
    col_index = {col: idx + 1 for idx, col in enumerate(df.columns)}
    for row_i, (_, row) in enumerate(df.iterrows(), start=2):
        site, sector = row.get("Site Code"), row.get("Sector")
        for col_name, col_idx in col_index.items():
            key = (site, sector, col_name)
            if key in highlight_map:
                cell = ws.cell(row=row_i, column=col_idx)
                cell.fill = fill
                cell.comment = Comment("\n".join(highlight_map[key]), "RAN Audit")


def apply_recommendation_styles(ws, df):
    if df.empty:
        return
    fills = {
        "Recommended Azimuth": "C6EFCE",
        "Recommended Tilt": "FFEB9C",
        "Recommended Height": "BDD7EE",
    }
    original_columns = {
        "Recommended Azimuth": "Antenna Azimuth",
        "Recommended Tilt": "Total Tilt",
        "Recommended Height": "AntennaMidHight_m",
    }
    units = {
        "Recommended Azimuth": "°",
        "Recommended Tilt": "°",
        "Recommended Height": "m",
    }
    col_index = {col: idx + 1 for idx, col in enumerate(df.columns)}
    for row_i, (_, row) in enumerate(df.iterrows(), start=2):
        for recommended_col, color in fills.items():
            if recommended_col not in col_index:
                continue
            recommended = row[recommended_col]
            if pd.isna(recommended):
                continue
            cell = ws.cell(row=row_i, column=col_index[recommended_col])
            cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
            original_col = original_columns[recommended_col]
            original = row.get(original_col, np.nan)
            original_text = f"{float(original):g}{units[recommended_col]}" if pd.notna(original) else "missing"
            cell.comment = Comment(
                f"Reference: {row.get('Recommendation Reference', 'latest updated band')}\n"
                f"Current: {original_text}\n"
                f"Recommended: {float(recommended):g}{units[recommended_col]}",
                "RAN Audit",
            )


def get_save_folder(base_path):
    today = datetime.now().strftime("%Y-%m-%d")
    base_name = f"Orientation_Audit_{today}"
    folder = Path(base_path) / base_name
    ver = 0
    while folder.exists():
        ver += 1
        folder = Path(base_path) / f"{base_name}_V{ver}"
    folder.mkdir(parents=True, exist_ok=True)
    tag = f"_V{ver}" if ver > 0 else ""
    return folder, today, tag


# =========================================================
# Main pipeline (runs ONLY on the "Run Processing" click)
# =========================================================

def run_pipeline(file_2g, file_4g, file_5g, live_2g, live_4g, live_5g,
                  site_filter, az_th, tilt_th, height_th,
                  include_az, include_tilt, include_height, output_dir,
                  ta_ret_file=None, site_tracker_file=None):

    raw_2g = load_and_normalize(file_2g, "2G")
    raw_4g = load_and_normalize(file_4g, "4G")
    raw_5g = load_and_normalize(file_5g, "5G") if file_5g is not None else None

    raw_dumps_full = {"2G": raw_2g, "4G": raw_4g}
    if raw_5g is not None:
        raw_dumps_full["5G"] = raw_5g

    live_files = {"2G": live_2g, "4G": live_4g, "5G": live_5g}
    live_mismatch_df = build_live_mismatch(raw_dumps_full, live_files, site_filter)
    active_live_cells = get_active_live_cells(live_files)
    has_live_files = any(file is not None for file in live_files.values())

    dfs = [
        get_cleaned_dump_cached(file_2g, raw_2g, "2G", site_filter),
        get_cleaned_dump_cached(file_4g, raw_4g, "4G", site_filter),
    ]
    if raw_5g is not None:
        dfs.append(get_cleaned_dump_cached(file_5g, raw_5g, "5G", site_filter))

    combined = pd.concat(dfs, ignore_index=True)
    matrix = build_matrix(combined)
    matrix = filter_matrix_metrics(matrix, include_az, include_tilt, include_height)

    az_df, tilt_df, height_df = find_discrepancies(
        combined, az_th=az_th, tilt_th=tilt_th, height_th=height_th,
        include_azimuth=include_az, include_tilt=include_tilt, include_height=include_height
    )

    az_matrix = extract_metric_matrix(matrix, "Azimuth")
    tilt_matrix = extract_metric_matrix(matrix, "Tilt")
    height_matrix = extract_metric_matrix(matrix, "Height")

    az_hl = build_highlight_map(az_df, "Azimuth")
    tilt_hl = build_highlight_map(tilt_df, "Tilt")
    height_hl = build_highlight_map(height_df, "Height")

    orientation_gap_df = build_2g_4g_azimuth_gap(combined) if include_az else pd.DataFrame()
    band_summary_df = build_band_summary(
        combined, matrix, az_df, tilt_df, height_df, orientation_gap_df,
        include_az, include_tilt, include_height
    )

    antenna_sector_summary, antenna_list = build_antenna_summary(combined, active_live_cells)
    correction_outputs, correction_ref_info = build_correction_output(
        combined, include_az, include_tilt, include_height, az_th, tilt_th, height_th
    )

    ta_ret_mapping_df = pd.DataFrame()
    sector_azimuth_ret_df = pd.DataFrame()
    if ta_ret_file is not None:
        mapping_raw = get_cached_raw_dump(ta_ret_file)
        tracker_raw = get_cached_raw_dump(site_tracker_file) if site_tracker_file is not None else pd.DataFrame()
        azimuth_lookup = build_sector_azimuth_lookup(combined)
        ta_ret_mapping_df = enrich_ta_ret_mapping(mapping_raw, tracker_raw, azimuth_lookup)
        sector_azimuth_ret_df = build_sector_azimuth_ret(combined, mapping_raw, azimuth_lookup)

    result = {
        "_schema_version": RESULT_SCHEMA_VERSION,
        "combined": combined, "matrix": matrix,
        "az_matrix": az_matrix, "tilt_matrix": tilt_matrix, "height_matrix": height_matrix,
        "az_df": az_df, "tilt_df": tilt_df, "height_df": height_df,
        "orientation_gap_df": orientation_gap_df, "band_summary_df": band_summary_df,
        "include_az": include_az, "include_tilt": include_tilt, "include_height": include_height,
        "antenna_sector_summary": antenna_sector_summary, "antenna_list": antenna_list,
        "live_mismatch_df": live_mismatch_df, "has_live_files": has_live_files,
        "ta_ret_mapping_df": ta_ret_mapping_df, "sector_azimuth_ret_df": sector_azimuth_ret_df,
        "downloads": [],
        "save_error": None, "save_folder": None,
    }

    try:
        save_folder, today_str, tag = get_save_folder(output_dir)
        date_tag = today_str.replace("-", "")

        # ---------- 1. Physical Parameter Matrix (full reference, highlighted) ----------
        matrix_path = save_folder / f"Physical_Parameter_Matrix_{date_tag}{tag}.xlsx"
        with pd.ExcelWriter(matrix_path, engine="openpyxl") as writer:
            matrix.to_excel(writer, sheet_name="Full Matrix", index=False)
            style_header(writer.sheets["Full Matrix"], len(matrix.columns))

            if include_az:
                az_matrix.to_excel(writer, sheet_name="Azimuth", index=False)
                style_header(writer.sheets["Azimuth"], len(az_matrix.columns))
                apply_highlights(writer.sheets["Azimuth"], az_matrix, az_hl)
            if include_tilt:
                tilt_matrix.to_excel(writer, sheet_name="Tilt", index=False)
                style_header(writer.sheets["Tilt"], len(tilt_matrix.columns))
                apply_highlights(writer.sheets["Tilt"], tilt_matrix, tilt_hl)
            if include_height:
                height_matrix.to_excel(writer, sheet_name="Height", index=False)
                style_header(writer.sheets["Height"], len(height_matrix.columns))
                apply_highlights(writer.sheets["Height"], height_matrix, height_hl)

            if not antenna_sector_summary.empty:
                antenna_sector_summary.to_excel(writer, sheet_name="Antenna Summary", index=False)
                style_header(writer.sheets["Antenna Summary"], len(antenna_sector_summary.columns))
            if not antenna_list.empty:
                antenna_list.to_excel(writer, sheet_name="Antenna List", index=False)
                style_header(writer.sheets["Antenna List"], len(antenna_list.columns))

        with open(matrix_path, "rb") as f:
            result["downloads"].append(("📥 Physical Parameter Matrix", matrix_path.name, f.read()))

        # ---------- 2. Discrepancy Report (column-wise, mismatched sectors only) ----------
        disc_path = save_folder / f"Discrepancy_Report_{date_tag}{tag}.xlsx"
        az_mis = filter_matrix_to_mismatched(az_matrix, az_df) if include_az else az_matrix.iloc[0:0]
        tilt_mis = filter_matrix_to_mismatched(tilt_matrix, tilt_df) if include_tilt else tilt_matrix.iloc[0:0]
        height_mis = filter_matrix_to_mismatched(height_matrix, height_df) if include_height else height_matrix.iloc[0:0]

        with pd.ExcelWriter(disc_path, engine="openpyxl") as writer:
            if include_az:
                az_mis.to_excel(writer, sheet_name="Azimuth", index=False)
                style_header(writer.sheets["Azimuth"], len(az_mis.columns))
                apply_highlights(writer.sheets["Azimuth"], az_mis, az_hl)
            if include_tilt:
                tilt_mis.to_excel(writer, sheet_name="Tilt", index=False)
                style_header(writer.sheets["Tilt"], len(tilt_mis.columns))
                apply_highlights(writer.sheets["Tilt"], tilt_mis, tilt_hl)
            if include_height:
                height_mis.to_excel(writer, sheet_name="Height", index=False)
                style_header(writer.sheets["Height"], len(height_mis.columns))
                apply_highlights(writer.sheets["Height"], height_mis, height_hl)

            band_summary_df.to_excel(writer, sheet_name="Summary", index=False)
            style_header(writer.sheets["Summary"], len(band_summary_df.columns))

        with open(disc_path, "rb") as f:
            result["downloads"].append(("📥 Discrepancy Report", disc_path.name, f.read()))

        # ---------- 3. Correction Suggestion Output (original format + recommended cols) ----------
        correction_path = save_folder / f"Discrepancy_Correction_{date_tag}{tag}.xlsx"
        with pd.ExcelWriter(correction_path, engine="openpyxl") as writer:
            wrote_sheet = False
            for tech, out_df in correction_outputs.items():
                if out_df.empty:
                    continue
                sheet = tech[:31]
                out_df.to_excel(writer, sheet_name=sheet, index=False)
                style_header(writer.sheets[sheet], len(out_df.columns))
                apply_recommendation_styles(writer.sheets[sheet], out_df)
                wrote_sheet = True
            if not wrote_sheet:
                pd.DataFrame({"Message": ["No cells require correction for the selected metrics."]}).to_excel(
                    writer, sheet_name="No Changes", index=False
                )
                style_header(writer.sheets["No Changes"], 1)

        with open(correction_path, "rb") as f:
            result["downloads"].append(("📥 Discrepancy Correction Suggestion", correction_path.name, f.read()))

        # ---------- 4. Live-Cell vs Physical-Dump Status, separate tech sheets ----------
        if has_live_files:
            live_path = save_folder / f"Cell_Status_Mismatch_{date_tag}{tag}.xlsx"
            with pd.ExcelWriter(live_path, engine="openpyxl") as writer:
                for tech in ["2G", "4G", "5G"]:
                    if live_files.get(tech) is None:
                        continue
                    tech_df = live_mismatch_df[live_mismatch_df["Technology"] == tech] \
                        if not live_mismatch_df.empty else pd.DataFrame(columns=live_mismatch_df.columns)
                    tech_df.to_excel(writer, sheet_name=tech, index=False)
                    style_header(writer.sheets[tech], len(tech_df.columns))
            with open(live_path, "rb") as f:
                result["downloads"].append(("📥 Cell Status Mismatch", live_path.name, f.read()))

        if ta_ret_file is not None:
            ta_ret_path = save_folder / f"TA_RET_Azimuth_Output_{date_tag}{tag}.xlsx"
            with pd.ExcelWriter(ta_ret_path, engine="openpyxl") as writer:
                wrote_sheet = False
                if not ta_ret_mapping_df.empty:
                    ta_ret_mapping_df.to_excel(writer, sheet_name="TA_and_RET_Mapping", index=False)
                    style_header(writer.sheets["TA_and_RET_Mapping"], len(ta_ret_mapping_df.columns))
                    wrote_sheet = True
                if not sector_azimuth_ret_df.empty:
                    sector_azimuth_ret_df.to_excel(writer, sheet_name="Sector_Azimuth_RET", index=False)
                    style_header(writer.sheets["Sector_Azimuth_RET"], len(sector_azimuth_ret_df.columns))
                    wrote_sheet = True
                if not wrote_sheet:
                    pd.DataFrame({"Message": ["No TA/RET mapping data found."]}).to_excel(
                        writer, sheet_name="No Data", index=False
                    )
                    style_header(writer.sheets["No Data"], 1)
            with open(ta_ret_path, "rb") as f:
                result["downloads"].append(("📥 TA & RET / Sector Azimuth Output", ta_ret_path.name, f.read()))

        result["save_folder"] = save_folder

    except Exception as e:
        result["save_error"] = str(e)

    return result


# =========================================================
# Rendering
# =========================================================

def render_styled_table(df, max_rows=150):
    if df is None or df.empty:
        st.info("No data to display.")
        return
    view = df.head(max_rows).copy()
    parts = [
        "<div style='overflow-x:auto;border:1px solid #F0D5D5;border-radius:14px;box-shadow:0 6px 18px rgba(61,10,18,.06);'>",
        "<table style='width:100%;border-collapse:collapse;font-family:Inter,Segoe UI,Arial,sans-serif;font-size:13px;'>",
        "<thead><tr style='background:linear-gradient(135deg,#E30613,#F7941E);color:#FFFFFF;'>",
    ]
    for col in view.columns:
        parts.append(
            f"<th style='padding:10px 12px;text-align:left;white-space:nowrap;'>{html_lib.escape(str(col))}</th>"
        )
    parts.append("</tr></thead><tbody>")
    for row_index, row in enumerate(view.itertuples(index=False, name=None)):
        background = "#FFF8F6" if row_index % 2 else "#FFFFFF"
        parts.append(f"<tr style='background:{background};'>")
        for value in row:
            if pd.isna(value):
                text = "—"
            elif isinstance(value, (pd.Timestamp, datetime)):
                text = value.strftime("%Y-%m-%d")
            elif isinstance(value, float) and value.is_integer():
                text = str(int(value))
            else:
                text = str(value)
            parts.append(
                f"<td style='padding:8px 12px;border-bottom:1px solid #F3E8E8;white-space:nowrap;color:#3D0A12;'>{html_lib.escape(text)}</td>"
            )
        parts.append("</tr>")
    parts.append("</tbody></table></div>")
    st.markdown("".join(parts), unsafe_allow_html=True)
    if len(df) > max_rows:
        st.caption(f"Showing first {max_rows} of {len(df):,} rows. Download Excel for full data.")


def render_result(result):
    matrix = result.get("matrix")
    combined = result.get("combined")
    if matrix is None or combined is None:
        st.warning("পুরনো/অসম্পূর্ণ result পাওয়া গেছে, আবার **Run Processing** চাপুন।")
        st.session_state["result"] = None
        return
    az_df = result.get("az_df", pd.DataFrame())
    tilt_df = result.get("tilt_df", pd.DataFrame())
    height_df = result.get("height_df", pd.DataFrame())
    include_az = result.get("include_az", False)
    include_tilt = result.get("include_tilt", False)
    include_height = result.get("include_height", False)

    st.subheader("📊 Summary Insights")
    run_seconds = st.session_state.get("last_run_seconds")
    run_time_text = "—" if run_seconds is None else f"{int(run_seconds // 60):02d}:{int(run_seconds % 60):02d}"
    metrics = [
        ("Sites", matrix["Site Code"].nunique()),
        ("Sectors", len(matrix)),
    ]
    if include_az:
        metrics.append(("Azimuth Issues", len(az_df)))
    if include_tilt:
        metrics.append(("Tilt Issues", len(tilt_df)))
    if include_height:
        metrics.append(("Height Issues", len(height_df)))
    metrics.append(("Run Time", run_time_text))
    columns = st.columns(len(metrics))
    for column, (label, value) in zip(columns, metrics):
        column.metric(label, value)

    st.markdown("#### Active Cells by Technology")
    render_styled_table(build_active_cell_breakdown(combined), max_rows=10)

    all_disc = []
    if not az_df.empty:
        all_disc.append(az_df[["Site Code", "Sector"]])
    if not tilt_df.empty:
        all_disc.append(tilt_df[["Site Code", "Sector"]])
    if not height_df.empty:
        all_disc.append(height_df[["Site Code", "Sector"]])
    if all_disc:
        top = (pd.concat(all_disc).groupby(["Site Code", "Sector"]).size()
               .reset_index(name="Discrepancy Count")
               .sort_values("Discrepancy Count", ascending=False).head(10))
        st.markdown("#### Top 10 Sectors by Discrepancy Count")
        render_styled_table(top, max_rows=10)

    st.subheader("Physical Parameter Matrix")
    matrix_tabs = ["Full Matrix"]
    matrix_data = [matrix]
    if include_az:
        matrix_tabs.append("Azimuth Only")
        matrix_data.append(result.get("az_matrix", pd.DataFrame()))
    if include_tilt:
        matrix_tabs.append("Tilt Only")
        matrix_data.append(result.get("tilt_matrix", pd.DataFrame()))
    if include_height:
        matrix_tabs.append("Height Only")
        matrix_data.append(result.get("height_matrix", pd.DataFrame()))
    tabs = st.tabs(matrix_tabs)
    for tab, data in zip(tabs, matrix_data):
        with tab:
            render_styled_table(data)
    st.caption("Highlighted cells in the downloaded Excel file show band mismatches with comments.")

    st.subheader("Discrepancy Details")
    detail_tabs = []
    detail_data = []
    if include_az:
        detail_tabs.append("Azimuth")
        detail_data.append(az_df)
    if include_tilt:
        detail_tabs.append("Tilt")
        detail_data.append(tilt_df)
    if include_height:
        detail_tabs.append("Height")
        detail_data.append(height_df)
    if detail_tabs:
        tabs = st.tabs(detail_tabs)
        for tab, data in zip(tabs, detail_data):
            with tab:
                if data.empty:
                    st.success("No discrepancies found.")
                else:
                    render_styled_table(data)

    band_summary_df = result.get("band_summary_df", pd.DataFrame())
    if not band_summary_df.empty:
        st.subheader("Band-wise Summary")
        render_styled_table(band_summary_df, max_rows=20)

    antenna_sector_summary = result.get("antenna_sector_summary", pd.DataFrame())
    antenna_list = result.get("antenna_list", pd.DataFrame())
    st.subheader("📶 Antenna Inventory")
    a1, a2 = st.tabs(["Sector-wise Unique Count", "Antenna Model List"])
    with a1:
        if antenna_sector_summary.empty:
            st.info("Antenna Model কলাম পাওয়া যায়নি অথবা কোনো valid antenna data নেই।")
        else:
            render_styled_table(antenna_sector_summary)
    with a2:
        if antenna_list.empty:
            st.info("Antenna Model কলাম পাওয়া যায়নি অথবা কোনো valid antenna data নেই।")
        else:
            render_styled_table(antenna_list)

    live_mismatch_df = result.get("live_mismatch_df", pd.DataFrame())
    show_live_status = result.get("has_live_files", False) or st.session_state.get("any_live_file_uploaded", False)
    if show_live_status:
        st.subheader("🚨 Live-Cell vs Physical Dump — Cell Status Mismatch")
        tab_2g, tab_4g, tab_5g = st.tabs(["2G", "4G", "5G"])
        for tab, tech in zip([tab_2g, tab_4g, tab_5g], ["2G", "4G", "5G"]):
            with tab:
                tech_df = live_mismatch_df[live_mismatch_df["Technology"] == tech] \
                    if not live_mismatch_df.empty else pd.DataFrame()
                if tech_df.empty:
                    st.success(f"{tech}: কোনো cell status mismatch পাওয়া যায়নি।")
                else:
                    render_styled_table(tech_df.drop(columns=["Technology"]))

    ta_ret_mapping_df = result.get("ta_ret_mapping_df", pd.DataFrame())
    sector_azimuth_ret_df = result.get("sector_azimuth_ret_df", pd.DataFrame())
    if not ta_ret_mapping_df.empty or not sector_azimuth_ret_df.empty:
        st.subheader("📡 TA & RET / Sector Azimuth Output")
        sector_tab, mapping_tab = st.tabs(["Sector Azimuth & RET", "Enriched Mapping"])
        with sector_tab:
            if sector_azimuth_ret_df.empty:
                st.info("Sector-wise Azimuth/RET data পাওয়া যায়নি।")
            else:
                render_styled_table(sector_azimuth_ret_df, max_rows=50)
        with mapping_tab:
            if ta_ret_mapping_df.empty:
                st.info("Enriched TA_and_RET_Mapping data পাওয়া যায়নি।")
            else:
                render_styled_table(ta_ret_mapping_df, max_rows=50)

    save_error = result.get("save_error")
    downloads = result.get("downloads", [])
    if save_error:
        st.error(f"ফোল্ডারে সেভ করতে সমস্যা হয়েছে: {save_error}")
        st.info("Output Folder Path সঠিক আছে কিনা এবং ফোল্ডারে লেখার পারমিশন আছে কিনা চেক করুন।")
    else:
        st.success("✅ ফাইল সফলভাবে সেভ হয়েছে")
        st.markdown(f"**ফোল্ডার:** `{result.get('save_folder')}`")
        for _, name, _ in downloads:
            st.markdown(f"- `{name}`")


# =========================================================
# Sidebar
# =========================================================
with st.sidebar:
    st.header("1. Upload Physical Dumps")
    upload_2g_col, upload_4g_col = st.columns(2)
    with upload_2g_col:
        file_2g = st.file_uploader("2G Dump", type=["xlsx", "xls", "csv"], key="f2g")
    with upload_4g_col:
        file_4g = st.file_uploader("4G Dump", type=["xlsx", "xls", "csv"], key="f4g")
    file_5g = st.file_uploader("5G Dump (Optional)", type=["xlsx", "xls", "csv"], key="f5g")

    with st.expander("1b. Live Cell Status Dumps (Optional) — for Dismantle-Status cross-check"):
        live_2g = st.file_uploader("2G Live Cell Status", type=["xlsx", "xls", "csv"], key="l2g")
        live_4g = st.file_uploader("4G Live Cell Status", type=["xlsx", "xls", "csv"], key="l4g")
        live_5g = st.file_uploader("5G Live Cell Status", type=["xlsx", "xls", "csv"], key="l5g")

    with st.expander("1c. TA & RET Mapping / Site Tracker (Optional)"):
        ta_ret_file = st.file_uploader("TA_and_RET_Mapping", type=["xlsx", "xls", "csv"], key="ta_ret")
        site_tracker_file = st.file_uploader("Site Tracker", type=["xlsx", "xls", "csv"], key="site_tracker")

    st.session_state["any_live_file_uploaded"] = any([live_2g, live_4g, live_5g])

    st.header("2. Site Filter")
    site_mode = st.radio("Site Selection", ["All Sites", "Select Specific Site(s)"], horizontal=True)
    site_filter = None
    if site_mode == "Select Specific Site(s)":
        available_sites = get_available_sites(file_2g, file_4g, file_5g, site_tracker_file)
        chosen = st.multiselect("Choose Site Code(s)", options=available_sites)
        site_filter = set(chosen) if chosen else None

    st.header("3. What to Compare")
    include_az = st.checkbox("Azimuth Discrepancies", value=True)
    include_tilt = st.checkbox("Tilt Discrepancies", value=False)
    include_height = st.checkbox("Height Discrepancies", value=False)

    st.header("4. Thresholds (0 = any difference)")
    az_th = st.number_input("Azimuth threshold (°)", 0.0, 30.0, 0.0, 0.5)
    tilt_th = st.number_input("Tilt threshold (°)", 0.0, 10.0, 0.0, 0.5)
    height_th = st.number_input("Height threshold (m)", 0.0, 10.0, 0.0, 0.5)

    st.header("5. Output Folder")
    output_dir = st.text_input(
        "Folder Path",
        value=str(Path.home() / "OrientationAuditOutput")
    )

    if st.button("🧹 Clear dump cache", key="clear_dump_cache", use_container_width=True):
        for cache_name in [
            "orientation_raw_dump_cache", "orientation_normalized_dump_cache",
            "orientation_clean_dump_cache", "orientation_live_dump_cache",
        ]:
            st.session_state[cache_name] = {}
        st.session_state["result"] = None
        st.rerun()
    st.caption("Dumps are cached in this browser session for faster repeat runs.")

    run_btn = st.button("▶ Run Processing", type="primary", use_container_width=True)
    _current_result = get_current_result()
    if _current_result is not None:
        if st.button("🔄 Clear result / New run", use_container_width=True):
            st.session_state["result"] = None
            st.rerun()

    st.header("6. Downloads")
    if _current_result is not None and not _current_result.get("save_error"):
        for i, (label, fname, fbytes) in enumerate(_current_result.get("downloads", [])):
            st.download_button(label, fbytes, file_name=fname, key=f"dl_{i}", use_container_width=True)
    else:
        st.caption("Run Processing সম্পন্ন হলে এখানে download বাটন দেখা যাবে।")


def show_live_timer():
    components.html(
        """
        <style>body { margin: 0; background: transparent; }</style>
        <div style="display:flex;align-items:center;gap:12px;padding:12px 16px;border-radius:16px;background:linear-gradient(135deg,#E30613,#F7941E);color:#FFFFFF;box-shadow:0 8px 24px rgba(15,23,42,.18);font-family:Inter,'Segoe UI',Arial,sans-serif;">
            <span style="font-size:26px;">⏱️</span>
            <div>
                <div style="font-size:11px;letter-spacing:.08em;opacity:.78;">PROCESSING AUDIT</div>
                <div id="audit-elapsed" style="font-size:23px;font-weight:700;line-height:1.1;">00:00</div>
            </div>
            <div style="margin-left:auto;font-size:12px;opacity:.72;">Live timer</div>
        </div>
        <script>
            const startedAt = Date.now();
            const elapsedNode = document.getElementById('audit-elapsed');
            function updateElapsed() {
                const totalSeconds = Math.floor((Date.now() - startedAt) / 1000);
                const minutes = String(Math.floor(totalSeconds / 60)).padStart(2, '0');
                const seconds = String(totalSeconds % 60).padStart(2, '0');
                elapsedNode.textContent = minutes + ':' + seconds;
            }
            updateElapsed();
            setInterval(updateElapsed, 1000);
        </script>
        """,
        height=82,
    )


# =========================================================
# Main Processing
# =========================================================
if run_btn:
    if not file_2g or not file_4g:
        st.error("কমপক্ষে 2G এবং 4G ডাম্প আপলোড করুন।")
        st.stop()
    if not (include_az or include_tilt or include_height):
        st.warning("কমপক্ষে একটি comparison (Azimuth / Tilt / Height) সিলেক্ট করুন।")
        st.stop()
    if site_mode == "Select Specific Site(s)" and site_filter is None:
        st.warning("অন্তত একটি Site সিলেক্ট করুন, অথবা 'All Sites' বেছে নিন।")
        st.stop()

    started_at = time.perf_counter()
    show_live_timer()
    try:
        with st.spinner("Processing dumps..."):
            st.session_state["result"] = run_pipeline(
                file_2g, file_4g, file_5g, live_2g, live_4g, live_5g,
                site_filter, az_th, tilt_th, height_th,
                include_az, include_tilt, include_height, output_dir,
                ta_ret_file, site_tracker_file
            )
    finally:
        st.session_state["last_run_seconds"] = time.perf_counter() - started_at
    st.rerun()

_current_result = get_current_result()
if _current_result is not None:
    render_result(_current_result)
else:
    st.info("← সাইডবার থেকে 2G + 4G ডাম্প আপলোড করুন, Site Filter ঠিক করুন, কোন কোন discrepancy দেখতে চান "
            "সিলেক্ট করুন, তারপর **Run Processing** চাপুন।")