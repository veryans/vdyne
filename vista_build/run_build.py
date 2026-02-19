from pathlib import Path
import re
import sys
from datetime import datetime, timezone
import hashlib
from copy import copy

import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

DEBUG_HALT = True
DEBUG_HALT_N = 15   # number of example patients to print



# ----------------------------
# Hardcoded folders
# ----------------------------
BASE_DIR = Path(__file__).parent
INPUT_DIR = BASE_DIR / "inputs"
OUTPUT_DIR = BASE_DIR / "outputs"

EU_RE = re.compile(r"Catchtrial_VISTA_(\d{8}).*\.xlsx$", re.IGNORECASE)
US_RE = re.compile(r"Catchtrial_VISTA-US_(\d{8}).*\.xlsx$", re.IGNORECASE)
MAP_RE = re.compile(r"VISTA_V6_.*_Mapping_EXACT_FROZEN.*\.xlsx$", re.IGNORECASE)

MAPPING_SHEET = "Mapping_EXACT"
SCOTT_SHEET = "Scott_Definition_Coverage"

CT_1M_SHEET = "Core lab cardiac ct - 1 month"
CT_3M_SHEET = "Core lab cardiac ct - 3 months"
CT_1Y_SHEET = "Core lab cardiac ct - 1 year f"


# ----------------------------
# Locked formatting
# ----------------------------
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
BOLD = Font(bold=True)


def style_header(ws):
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 24
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = HEADER_ALIGN


def autosize(ws, max_width=60, min_width=10, sample_rows=200):
    sr = min(ws.max_row, sample_rows)
    for c in range(1, ws.max_column + 1):
        ml = 0
        for r in range(1, sr + 1):
            v = ws.cell(row=r, column=c).value
            if v is None:
                continue
            ml = max(ml, len(str(v)))
        ws.column_dimensions[get_column_letter(c)].width = max(min_width, min(max_width, ml + 2))


# ----------------------------
# Utilities
# ----------------------------
def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def pick_latest(files, date_regex):
    dated = []
    for f in files:
        m = date_regex.search(f.name)
        if m:
            dated.append((m.group(1), f))
    if dated:
        return sorted(dated, key=lambda x: x[0])[-1][1]
    return max(files, key=lambda p: p.stat().st_mtime)


def parse_date_series(series: pd.Series) -> pd.Series:
    s = series.astype(str).str.strip()
    out = pd.to_datetime(s, errors="coerce", format="%d-%b-%Y")
    out = out.fillna(pd.to_datetime(s, errors="coerce", dayfirst=True))
    return out


def bool_attempted(x) -> bool:
    s = str(x).strip().lower()
    return s in ["yes", "attempted", "performed", "true", "1", "y"]


def yes_mask(series: pd.Series) -> pd.Series:
    return series.astype(str).str.strip().str.lower().eq("yes")


def copy_sheet_verbatim(src_ws, dst_wb, dst_name: str):
    dst = dst_wb.create_sheet(dst_name)

    for key, dim in src_ws.column_dimensions.items():
        dst.column_dimensions[key].width = dim.width
        dst.column_dimensions[key].hidden = dim.hidden
    for key, dim in src_ws.row_dimensions.items():
        dst.row_dimensions[key].height = dim.height
        dst.row_dimensions[key].hidden = dim.hidden

    for row in src_ws.iter_rows():
        for cell in row:
            nc = dst.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                nc.font = copy(cell.font)
                nc.border = copy(cell.border)
                nc.fill = copy(cell.fill)
                nc.number_format = cell.number_format
                nc.protection = copy(cell.protection)
                nc.alignment = copy(cell.alignment)

    for m in list(src_ws.merged_cells.ranges):
        dst.merge_cells(str(m))
    return dst


# ----------------------------
# Excel readers
# ----------------------------
def collect_patients_union(path: Path) -> set[str]:
    wb = openpyxl.load_workbook(path, data_only=True)
    pts = set()
    for sh in wb.sheetnames:
        ws = wb[sh]
        hdr = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
        if "Patient" in hdr:
            ci = hdr.index("Patient") + 1
            for r in range(2, ws.max_row + 1):
                v = ws.cell(row=r, column=ci).value
                if v is None:
                    continue
                s = str(v).strip()
                if s:
                    pts.add(s)
    return pts


def collapse_by_patient(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    keep = ["Patient"] + [c for c in cols if c in df.columns and c != "Patient"]
    d = df[keep].copy()
    if "Patient" not in d.columns:
        return pd.DataFrame()

    d["Patient"] = d["Patient"].astype(str).str.strip()

    def first_nonnull(s):
        for v in s:
            if pd.notna(v) and not (isinstance(v, str) and v.strip() == ""):
                return v
        return np.nan

    def max_date(s):
        vals = []
        for v in s:
            if pd.isna(v) or (isinstance(v, str) and v.strip() == ""):
                continue
            t = pd.to_datetime(v, errors="coerce", dayfirst=True)
            if pd.notna(t):
                vals.append(t)
        return max(vals) if vals else np.nan

    agg = {}
    for c in keep:
        if c == "Patient":
            continue
        agg[c] = max_date if str(c).strip().lower() == "date of ct" else first_nonnull

    return d.groupby("Patient", as_index=True).agg(agg)


# ----------------------------
# HALT as-recorded
# ----------------------------
HALT_BUCKETS = [
    "Minimal leaflet involvement (<25%)",
    "Moderate leaflet involvement (25–50%)",
    "Moderate–severe leaflet involvement (50–75%)",
    "Severe leaflet involvement (>75%)",
]
HALT_NONE = {"", "no", "none", "absent", "nm", "nan", "n/a", "na", "0", "false"}
HALT_RANK = {HALT_BUCKETS[0]: 1, HALT_BUCKETS[1]: 2, HALT_BUCKETS[2]: 3, HALT_BUCKETS[3]: 4}


def classify_halt(v):
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return None
    s = str(v).strip()
    if not s:
        return None
    sl = s.lower().strip()
    if sl in HALT_NONE:
        return None
    sl = sl.replace("→", "->").replace("–", "-").replace("—", "-").replace(" ", "")
    if sl in ["yes", "y", "true", "1"] or "<25%" in sl:
        return HALT_BUCKETS[0]
    if "25->50%" in sl or "25-50%" in sl or "25to50%" in sl:
        return HALT_BUCKETS[1]
    if "50-75%" in sl or "50to75%" in sl:
        return HALT_BUCKETS[2]
    if ">75%" in sl:
        return HALT_BUCKETS[3]
    m = re.match(r"^(\d{1,3})%$", sl)
    if m:
        p = int(m.group(1))
        if p < 25:
            return HALT_BUCKETS[0]
        if p < 50:
            return HALT_BUCKETS[1]
        if p < 75:
            return HALT_BUCKETS[2]
        return HALT_BUCKETS[3]
    return HALT_BUCKETS[0]


def max_sev(vals):
    vals = [v for v in vals if v is not None]
    if not vals:
        return None
    return max(vals, key=lambda x: HALT_RANK.get(x, 0))


def find_halt_cols(path: Path, sheet: str) -> list[str]:
    cols = list(pd.read_excel(path, sheet_name=sheet, nrows=0).columns)
    cols = [c for c in cols if c and "hypoatten" in str(c).lower()]
    ap = [c for c in cols if "anterior" in str(c).lower()]
    pp = [c for c in cols if "posterior" in str(c).lower()]
    chosen = []
    if ap:
        chosen.append(ap[0])
    if pp:
        chosen.append(pp[0])
    if not chosen:
        chosen = cols[:2]
    return chosen


def read_ct_sev(wb_ct, sheet: str, cols: list[str]) -> dict[str, str | None]:
    if sheet not in wb_ct.sheetnames:
        return {}
    ws = wb_ct[sheet]
    hdr = list(next(ws.iter_rows(min_row=1, max_row=1, values_only=True)))
    if "Patient" not in hdr:
        return {}
    pidx = hdr.index("Patient")
    idxs = [hdr.index(c) for c in cols if c in hdr]
    per = {}
    for rr in ws.iter_rows(min_row=2, values_only=True):
        pid = rr[pidx]
        if pid is None:
            continue
        pid = str(pid).strip()
        if not pid:
            continue
        cats = [classify_halt(rr[j]) for j in idxs]
        per.setdefault(pid, []).extend(cats)
    return {pid: max_sev(vs) for pid, vs in per.items()}

    if DEBUG_HALT:
        # 1) show which columns we picked
        print("\n--- HALT DEBUG ---")
        print("EU HALT cols 1m:", find_halt_cols(eu_path, CT_1M_SHEET))
        print("EU HALT cols 3m:", find_halt_cols(eu_path, CT_3M_SHEET))
        print("EU HALT cols 1y:", find_halt_cols(eu_path, CT_1Y_SHEET))
        print("US HALT cols 1m:", find_halt_cols(us_path, CT_1M_SHEET))
        print("US HALT cols 3m:", find_halt_cols(us_path, CT_3M_SHEET))
        print("US HALT cols 1y:", find_halt_cols(us_path, CT_1Y_SHEET))

        # 2) show denominators used for “early” and “1y”
        print("successful N:", int(successful_mask.sum()))
        print("early_ct_mask N:", int(early_ct_mask.sum()))
        print("y1_ct_mask N:", int(y1_ct_mask.sum()))

        # 3) print a few patient examples: early tp, early date, has halt sev, which sev
        examples = []
        for pid, tp, m, sev in zip(out["Patient"].astype(str), early_tp, early_ct_mask.tolist(), halt_sev_early):
            if m:
                examples.append((pid, tp, str(out.loc[out["Patient"]==pid, "Early_CT_date"].iloc[0]), sev))
        print("\nEarly examples (patient, tp, early_date, sev):")
        for row in examples[:DEBUG_HALT_N]:
            print("  ", row)

        examples = []
        for pid, m, sev in zip(out["Patient"].astype(str), y1_ct_mask.tolist(), halt_sev_1y):
            if m:
                examples.append((pid, str(out.loc[out["Patient"]==pid, "CT_1y_date"].iloc[0]) if "CT_1y_date" in out.columns else "", sev))
        print("\n1Y examples (patient, 1y_date, sev):")
        for row in examples[:DEBUG_HALT_N]:
            print("  ", row)

        print("\nHALT any early:", halt_any_early, "HALT any 1y:", halt_any_1y)
        print("HALT breakdown early:", bd_e)
        print("HALT breakdown 1y:", bd_y)
        print("--- END HALT DEBUG ---\n")



# ----------------------------
# PE TTE block rules
# ----------------------------
PE_BAD = {"nan", "not evaluable", "not-evaluable", "not_evaluable", "not evaluated", "not-evaluated"}
PE_NONE = {"", "no", "none", "absent", "nm", "nan", "n/a", "na", "0", "false"}


def norm_pe(v):
    if v is None:
        return "<blank>"
    s = str(v).strip()
    if not s:
        return "<blank>"
    sl = s.lower().strip()
    if sl in PE_BAD:
        return "<blank>"
    return s


def present_pe(v) -> bool:
    s = "" if v is None else str(v).strip().lower()
    return s not in PE_NONE


TTE_SHEETS = {
    "Screening": "Core lab tte - screening basel",
    "Pre-discharge": "Core lab tte - pre-discharge",
    "1 Month": "Core lab tte - 1 month",
    "3 Month": "Core lab tte - 3 month",
    "6 Month": "Core lab tte - 6 month",
    "1 Year": "Core lab tte - 1 year",
    "2 Year": "Core lab tte - 2 year",
}

TTE_COLS = {
    "Screening": "Pericardial_effusion_TTE_screening_detail",
    "Pre-discharge": "Pericardial_effusion_TTE_predischarge_detail",
    "1 Month": "Pericardial_effusion_TTE_1m_detail",
    "3 Month": "Pericardial_effusion_TTE_3m_detail",
    "6 Month": "Pericardial_effusion_TTE_6m_detail",
    "1 Year": "Pericardial_effusion_TTE_1y_detail",
    "2 Year": "Pericardial_effusion_TTE_2y_detail",
}


def patients_in_sheet(workbook, sheet: str) -> set[str]:
    if sheet not in workbook.sheetnames:
        return set()
    ws = workbook[sheet]
    hdr = list(next(ws.iter_rows(min_row=1, max_row=1, values_only=True)))
    if "Patient" not in hdr:
        return set()
    pidx = hdr.index("Patient")
    pts = set()
    for rr in ws.iter_rows(min_row=2, values_only=True):
        pid = rr[pidx]
        if pid is None:
            continue
        s = str(pid).strip()
        if s:
            pts.add(s)
    return pts


# ----------------------------
# MAIN
# ----------------------------
def main():
    if not INPUT_DIR.exists():
        print(f"ERROR: inputs folder not found: {INPUT_DIR}")
        sys.exit(1)

    xlsx = [f for f in INPUT_DIR.glob("*.xlsx") if not f.name.startswith("~$")]

    eu_files = [f for f in xlsx if f.name.lower().startswith("catchtrial_vista_") and "vista-us" not in f.name.lower()]
    us_files = [f for f in xlsx if "catchtrial_vista-us_" in f.name.lower()]
    map_files = [f for f in xlsx if MAP_RE.search(f.name)]

    if not eu_files or not us_files or not map_files:
        print("ERROR: Missing required EU/US/Mapping files in inputs/")
        sys.exit(1)

    eu_path = pick_latest(eu_files, EU_RE)
    us_path = pick_latest(us_files, US_RE)
    mapping_path = max(map_files, key=lambda p: p.stat().st_mtime)

    print("Vista build starting...")
    print("EU file:", eu_path.name)
    print("US file:", us_path.name)
    print("Mapping file:", mapping_path.name)

    # Load mapping
    map_df = pd.read_excel(mapping_path, sheet_name=MAPPING_SHEET)

    # Load mapping workbook for Scott copy
    wb_map = openpyxl.load_workbook(mapping_path)
    if SCOTT_SHEET not in wb_map.sheetnames:
        print(f"ERROR: mapping workbook missing sheet {SCOTT_SHEET}")
        sys.exit(1)

    # Cohort
    eu_pat = collect_patients_union(eu_path)
    us_pat = collect_patients_union(us_path)
    cohort = sorted(eu_pat | us_pat)

    # Determine required sheets/cols from mapping
    need_eu = {}
    need_us = {}
    for _, r in map_df.iterrows():
        es, ec = r.get("EU_sheet_exact"), r.get("EU_column_exact")
        uss, uc = r.get("US_sheet_exact"), r.get("US_column_exact")
        if isinstance(es, str) and isinstance(ec, str) and ec.strip():
            need_eu.setdefault(es, set()).add(ec)
        if isinstance(uss, str) and isinstance(uc, str) and uc.strip():
            need_us.setdefault(uss, set()).add(uc)

    # Always include Date of CT for early derivation
    need_eu.setdefault(CT_1M_SHEET, set()).add("Date of CT")
    need_eu.setdefault(CT_3M_SHEET, set()).add("Date of CT")
    need_us.setdefault(CT_1M_SHEET, set()).add("Date of CT")
    need_us.setdefault(CT_3M_SHEET, set()).add("Date of CT")

    # Load/collapse needed sheets
    eu_tables = {}
    for sh, cols in need_eu.items():
        df0 = pd.read_excel(eu_path, sheet_name=sh)
        if "Patient" in df0.columns:
            df0["Patient"] = df0["Patient"].astype(str).str.strip()
        eu_tables[sh] = collapse_by_patient(df0, list(cols))

    us_tables = {}
    for sh, cols in need_us.items():
        df0 = pd.read_excel(us_path, sheet_name=sh)
        if "Patient" in df0.columns:
            df0["Patient"] = df0["Patient"].astype(str).str.strip()
        us_tables[sh] = collapse_by_patient(df0, list(cols))

    # Build output dataframe
    out = pd.DataFrame({"Patient": cohort})
    out["_Region"] = np.where(out["Patient"].isin(eu_pat), "EU/AUS", "US")

    def lookup(pid: str, reg: str, sheet: str, col: str):
        table = eu_tables.get(sheet) if reg == "EU/AUS" else us_tables.get(sheet)
        if table is None or pid not in table.index:
            return np.nan
        return table.loc[pid].get(col, np.nan)

    # Extract mapped outputs
    for _, r in map_df.iterrows():
        out_col = str(r.get("Output_column", "")).strip()
        if not out_col:
            continue
        es, ec = r.get("EU_sheet_exact"), r.get("EU_column_exact")
        uss, uc = r.get("US_sheet_exact"), r.get("US_column_exact")
        has_eu = isinstance(es, str) and isinstance(ec, str) and ec.strip()
        has_us = isinstance(uss, str) and isinstance(uc, str) and uc.strip()
        if not (has_eu or has_us):
            continue

        vals = []
        for pid, reg in zip(out["Patient"], out["_Region"]):
            if reg == "EU/AUS" and has_eu:
                vals.append(lookup(pid, reg, es, ec))
            elif reg == "US" and has_us:
                vals.append(lookup(pid, reg, uss, uc))
            else:
                vals.append(np.nan)
        out[out_col] = vals

    # Derived core fields
    out["retrieval"] = out.get("Device_retrieval_attempted", pd.Series([""] * len(out))).astype(str).str.strip().str.lower().map(
        lambda s: "Yes" if s == "yes" else "No"
    )
    out["second_valve_implanted"] = out.get("second_valve_implanted", pd.Series([""] * len(out))).astype(str).str.strip().str.lower().map(
        lambda s: "Yes" if s == "yes" else "No"
    )
    attempted_mask = out.get("Procedure_attempted", pd.Series([""] * len(out))).apply(bool_attempted)
    out["procedure_successful"] = np.where(
        attempted_mask & ((out["retrieval"] == "No") | (out["second_valve_implanted"] == "Yes")),
        "Yes", "No"
    )

    # Early CT from Date of CT (1m else 3m)
    d1 = [lookup(pid, reg, CT_1M_SHEET, "Date of CT") for pid, reg in zip(out["Patient"], out["_Region"])]
    d3 = [lookup(pid, reg, CT_3M_SHEET, "Date of CT") for pid, reg in zip(out["Patient"], out["_Region"])]
    d1 = pd.to_datetime(pd.Series(d1), errors="coerce", dayfirst=True)
    d3 = pd.to_datetime(pd.Series(d3), errors="coerce", dayfirst=True)
    out["Early_CT_timepoint"] = np.where(d1.notna(), "1m", np.where(d3.notna(), "3m", ""))
    out["Early_CT_date"] = np.where(d1.notna(), d1, np.where(d3.notna(), d3, pd.NaT))

    # Strict fracture (literal Yes only)
    for col in ["Device_fracture_ct_early", "Device_fracture_ct_1y"]:
        if col in out.columns:
            out[col] = out[col].astype(str).str.strip().str.lower().map(lambda s: "Yes" if s == "yes" else "No")

    # Anchor delta
    anchor = "delta_min_from_femoral_access_anchor"
    delta_cols = [c for c in out.columns if str(c).startswith("delta_min_from_femoral_access_") and c != anchor]
    out[anchor] = np.where(out[delta_cols].notna().any(axis=1) if delta_cols else False, 0.0, np.nan)

    # Sort by Procedure_date
    if "Procedure_date" in out.columns:
        dtp = parse_date_series(out["Procedure_date"])
        out = out.assign(_proc_sort=dtp).sort_values(["_proc_sort", "Patient"], na_position="last").drop(columns=["_proc_sort"])

    # Completeness
    total = len(out)
    comp_rows = []
    for c in out.columns:
        nonnull = int((out[c].notna() & (out[c].astype(str).str.strip() != "")).sum())
        comp_rows.append([c, nonnull, total, (nonnull / total * 100 if total else None)])

    # Data dictionary aligned (mapping rows if present else placeholder)
    dd_cols = ["Output_group", "Output_column", "Source_type", "Timepoint_logic", "Notes", "Status"]
    dd_base = map_df[[c for c in dd_cols if c in map_df.columns]].copy() if any(c in map_df.columns for c in dd_cols) else pd.DataFrame()
    dd_rows = []
    for c in out.columns:
        if not dd_base.empty and "Output_column" in dd_base.columns:
            hits = dd_base.index[dd_base["Output_column"].astype(str).str.strip() == str(c)].tolist()
            if hits:
                row = dd_base.loc[hits[0]].to_dict()
                dd_rows.append([row.get(k, "") for k in dd_cols])
                continue
        dd_rows.append(["(Derived)", c, "Derived", "derived", "Derived in pipeline", "Derived"])

    # Summary counts masks
    successful_mask = attempted_mask & out["procedure_successful"].astype(str).str.strip().str.lower().eq("yes")
    early_ct_mask = successful_mask & pd.to_datetime(out["Early_CT_date"], errors="coerce").notna()
    y1_ct_mask = successful_mask & pd.to_datetime(out.get("CT_1y_date"), errors="coerce").notna() if "CT_1y_date" in out.columns else pd.Series(False, index=out.index)

    n_base = int(successful_mask.sum())
    n_early = int(early_ct_mask.sum())
    n_1y = int(y1_ct_mask.sum())

    # Thrombus derived (as per locked rule)
    early_tp = out["Early_CT_timepoint"].astype(str).str.strip().str.lower()
    ra1 = yes_mask(out.get("RA_thrombus_ct_1m", pd.Series([""] * len(out))))
    ra3 = yes_mask(out.get("RA_thrombus_ct_3m", pd.Series([""] * len(out))))
    ra1y = yes_mask(out.get("RA_thrombus_ct_1y", pd.Series([""] * len(out))))
    dev = yes_mask(out.get("Device_thrombosis_event", pd.Series([""] * len(out))))
    throm_early = np.where(early_tp.eq("1m"), ra1, np.where(early_tp.eq("3m"), ra3, False)) | dev
    throm_1y = ra1y | dev
    out["Thrombus_any_early"] = np.where(throm_early, "Yes", "No")
    out["Thrombus_any_1y"] = np.where(throm_1y, "Yes", "No")

    throm_early_n = int((early_ct_mask & yes_mask(out["Thrombus_any_early"])).sum())
    throm_1y_n = int((y1_ct_mask & yes_mask(out["Thrombus_any_1y"])).sum())

    # Fracture counts
    fract_early = int((early_ct_mask & yes_mask(out.get("Device_fracture_ct_early", pd.Series(["no"] * len(out))))).sum())
    fract_1y = int((y1_ct_mask & yes_mask(out.get("Device_fracture_ct_1y", pd.Series(["no"] * len(out))))).sum())

    # HALT compute for summary
    eu_wb_ct = openpyxl.load_workbook(eu_path, data_only=True, read_only=True)
    us_wb_ct = openpyxl.load_workbook(us_path, data_only=True, read_only=True)

    sev_eu = {
        "1m": read_ct_sev(eu_wb_ct, CT_1M_SHEET, find_halt_cols(eu_path, CT_1M_SHEET)),
        "3m": read_ct_sev(eu_wb_ct, CT_3M_SHEET, find_halt_cols(eu_path, CT_3M_SHEET)),
        "1y": read_ct_sev(eu_wb_ct, CT_1Y_SHEET, find_halt_cols(eu_path, CT_1Y_SHEET)),
    }
    sev_us = {
        "1m": read_ct_sev(us_wb_ct, CT_1M_SHEET, find_halt_cols(us_path, CT_1M_SHEET)),
        "3m": read_ct_sev(us_wb_ct, CT_3M_SHEET, find_halt_cols(us_path, CT_3M_SHEET)),
        "1y": read_ct_sev(us_wb_ct, CT_1Y_SHEET, find_halt_cols(us_path, CT_1Y_SHEET)),
    }
    eu_p = set(sev_eu["1m"]) | set(sev_eu["3m"]) | set(sev_eu["1y"])
    us_p = set(sev_us["1m"]) | set(sev_us["3m"]) | set(sev_us["1y"])

    def region(pid):
        return "US" if pid in us_p and pid not in eu_p else "EU"

    def halt_sev(pid, tp):
        if tp is None:
            return None
        src = sev_us if region(pid) == "US" else sev_eu
        return src.get(tp, {}).get(pid)

    halt_sev_early = []
    halt_sev_1y = []
    for pid, tp in zip(out["Patient"].astype(str), early_tp):
        tpn = "1m" if tp == "1m" else ("3m" if tp == "3m" else None)
        halt_sev_early.append(halt_sev(pid, tpn))
        halt_sev_1y.append(halt_sev(pid, "1y"))

    halt_any_early = sum(1 for m, v in zip(early_ct_mask.tolist(), halt_sev_early) if m and v is not None)
    halt_any_1y = sum(1 for m, v in zip(y1_ct_mask.tolist(), halt_sev_1y) if m and v is not None)

    def halt_breakdown(mask, vals):
        outc = {k: 0 for k in HALT_BUCKETS}
        for m, v in zip(mask, vals):
            if not m or v is None:
                continue
            outc[v] += 1
        return outc

    bd_e = halt_breakdown(early_ct_mask.tolist(), halt_sev_early)
    bd_y = halt_breakdown(y1_ct_mask.tolist(), halt_sev_1y)

    # PE (TTE) block
    pe_scr = out.get(TTE_COLS["Screening"], pd.Series([""] * len(out))).apply(present_pe)
    pe_1m = out.get(TTE_COLS["1 Month"], pd.Series([""] * len(out))).apply(present_pe)
    pe_3m = out.get(TTE_COLS["3 Month"], pd.Series([""] * len(out))).apply(present_pe)
    pe_1y = out.get(TTE_COLS["1 Year"], pd.Series([""] * len(out))).apply(present_pe)
    pe_early = np.where(pe_1m, True, pe_3m)
    pe_base_n = int((successful_mask & pe_scr).sum())
    pe_early_n = int((early_ct_mask & pd.Series(pe_early, index=out.index)).sum())
    pe_1y_n = int((y1_ct_mask & pe_1y).sum())

    succ_pat = set(out.loc[successful_mask, "Patient"].astype(str))
    n_with_study = {}
    for label, sheet in TTE_SHEETS.items():
        pts = patients_in_sheet(eu_wb_ct, sheet) | patients_in_sheet(us_wb_ct, sheet)
        n_with_study[label] = len(pts & succ_pat)

    cats = set()
    for tp, col in TTE_COLS.items():
        if col in out.columns:
            cats |= set(out.loc[successful_mask, col].apply(norm_pe).unique())
    cats = {c for c in cats if str(c).strip().lower() not in PE_BAD}
    pref = ["No","None","Absent","Trace","Trivial","Small","Mild","Moderate","Moderate/large","Large","Severe","NM","<blank>"]

    def cat_key(x):
        xl = str(x).lower()
        for i, p in enumerate(pref):
            if xl == p.lower():
                return (0, i)
        return (1, xl)

    cats_sorted = sorted(cats, key=cat_key)

    pe_counts_table = []
    for cat in cats_sorted:
        row = [cat]
        for tp, col in TTE_COLS.items():
            if col in out.columns:
                vals = out.loc[successful_mask, col].apply(norm_pe)
                row.append(int((vals == cat).sum()))
            else:
                row.append(0)
        pe_counts_table.append(row)

    # Valve usage + retrieval blocks
    ordered_codes = ["ES0366-01","ES0366-02","ES0366-03","ES0366-04","ES0366-05"]

    def counts_and_notrep(series, totaln):
        s = series.astype(str).str.strip()
        s = s[~s.isin(["", "nan"])]
        vc = s.value_counts().to_dict()
        rep = sum(vc.values())
        return vc, int(totaln - rep)

    prim_counts, prim_notrep = counts_and_notrep(out.loc[attempted_mask, "valve_size_used"], int(attempted_mask.sum())) if "valve_size_used" in out.columns else ({}, int(attempted_mask.sum()))
    succ_counts, succ_notrep = counts_and_notrep(out.loc[successful_mask, "valve_size_used"], int(successful_mask.sum())) if "valve_size_used" in out.columns else ({}, int(successful_mask.sum()))

    retrieval_mask = attempted_mask & yes_mask(out.get("retrieval", pd.Series(["no"] * len(out))))
    reimpl_mask = attempted_mask & yes_mask(out.get("second_valve_implanted", pd.Series(["no"] * len(out))))
    no_reimpl_mask = retrieval_mask & (~yes_mask(out.get("second_valve_implanted", pd.Series(["no"] * len(out)))))

    # ---- Write workbook ----
    OUTPUT_DIR.mkdir(exist_ok=True)
    ts = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    out_xlsx = OUTPUT_DIR / f"Vista_Export_SS_V6_7_5_{ts}.xlsx"

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    ws_v = wb.create_sheet("Vista_All_Patients_v6.7")
    ws_v.append(list(out.columns))
    for row in out.itertuples(index=False):
        ws_v.append(list(row))

    ws_c = wb.create_sheet("Completeness_Summary")
    ws_c.append(["Column", "Non-null", "Total", "Completeness_%"])
    for r in comp_rows:
        ws_c.append(r)

    ws_d = wb.create_sheet("Data_Dictionary")
    ws_d.append(dd_cols)
    for r in dd_rows:
        ws_d.append(r)

    copy_sheet_verbatim(wb_map[SCOTT_SHEET], wb, SCOTT_SHEET)

    # Summary sheet (locked)
    ws_s = wb.create_sheet("Summary")
    method = (
        "HALT was reported as recorded by the Core Lab. Binary derivation was not performed; "
        "minimal leaflet involvement includes ‘Yes’ and <25% categories, while NM and blank were treated as no HALT."
    )
    ws_s.cell(row=1, column=1, value=method)
    ws_s.merge_cells("A1:D1")
    ws_s.cell(row=1, column=1).font = Font(italic=True, size=10)
    ws_s.cell(row=1, column=1).alignment = Alignment(wrap_text=True)

    r = 3
    for c, h in enumerate(["Observations", "Baseline", "Early", "1 Year"], start=1):
        ws_s.cell(row=r, column=c, value=h).font = BOLD
    r += 1

    obs_rows = [
        ["Implanted patients (inc. retrieved and reimplanted)", n_base, n_early, n_1y],
        ["Patients with device fracture (CT)", "N/A", fract_early, fract_1y],
        ["Patients with any HALT observed", "N/A", halt_any_early, halt_any_1y],
        ["Patients with thrombus", "N/A", throm_early_n, throm_1y_n],
        ["Patients with pericardial effusion", pe_base_n, pe_early_n, pe_1y_n],
    ]
    for row in obs_rows:
        for c, v in enumerate(row, start=1):
            ws_s.cell(row=r, column=c, value=v)
        r += 1

    # Blank line then HALT severity block
    r += 1
    ws_s.cell(row=r, column=1, value="HALT severity breakdown (as recorded)").font = BOLD
    r += 1
    for lab in HALT_BUCKETS:
        ws_s.cell(row=r, column=1, value=lab)
        ws_s.cell(row=r, column=3, value=int(bd_e.get(lab, 0)))
        ws_s.cell(row=r, column=4, value=int(bd_y.get(lab, 0)))
        r += 1

    # Valve usage summary (primary)
    r += 1
    ws_s.cell(row=r, column=1, value="Valve usage summary (primary)").font = BOLD
    r += 1
    for code in ordered_codes:
        ws_s.cell(row=r, column=1, value=f"Valve size {code}")
        ws_s.cell(row=r, column=2, value=int(prim_counts.get(code, 0)))
        r += 1
    ws_s.cell(row=r, column=1, value="Valve size not reported")
    ws_s.cell(row=r, column=2, value=int(prim_notrep))
    r += 1
    ws_s.cell(row=r, column=1, value="Total implanted (check)").font = BOLD
    ws_s.cell(row=r, column=2, value=int(attempted_mask.sum())).font = BOLD
    r += 2

    # Valve usage summary (inc retrieval/reimplantation)
    ws_s.cell(row=r, column=1, value="Valve usage summary (inc. retrieval/reimplantation)").font = BOLD
    r += 1
    for code in ordered_codes:
        ws_s.cell(row=r, column=1, value=f"Valve size {code}")
        ws_s.cell(row=r, column=2, value=int(succ_counts.get(code, 0)))
        r += 1
    ws_s.cell(row=r, column=1, value="Valve size not reported")
    ws_s.cell(row=r, column=2, value=int(succ_notrep))
    r += 1
    ws_s.cell(row=r, column=1, value="Total implanted (check)").font = BOLD
    ws_s.cell(row=r, column=2, value=int(successful_mask.sum())).font = BOLD
    r += 2

    # Retrieval and Secondary Valves
    ws_s.cell(row=r, column=1, value="Retrieval and Secondary Valves").font = BOLD
    r += 1
    ws_s.cell(row=r, column=1, value="Total patients implanted")
    ws_s.cell(row=r, column=2, value=int(attempted_mask.sum()))
    r += 1
    ws_s.cell(row=r, column=1, value="Retrieval")
    ws_s.cell(row=r, column=2, value=int(retrieval_mask.sum()))
    r += 1
    ws_s.cell(row=r, column=1, value="Reimplantation")
    ws_s.cell(row=r, column=2, value=int(reimpl_mask.sum()))
    r += 1
    ws_s.cell(row=r, column=1, value="No reimplantation")
    ws_s.cell(row=r, column=2, value=int(no_reimpl_mask.sum()))
    r += 2

    # PE TTE block
    ws_s.cell(row=r, column=1, value="Pericardial effusion (TTE, as recorded)").font = BOLD
    r += 1
    ws_s.cell(row=r, column=1, value="Detail").font = BOLD
    tps = list(TTE_COLS.keys())
    for j, tp in enumerate(tps, start=2):
        ws_s.cell(row=r, column=j, value=tp).font = BOLD
    r += 1
    ws_s.cell(row=r, column=1, value="N with study").font = BOLD
    for j, tp in enumerate(tps, start=2):
        ws_s.cell(row=r, column=j, value=int(n_with_study.get(tp, 0)))
    r += 1
    for row in pe_counts_table:
        ws_s.cell(row=r, column=1, value=row[0])
        for j, v in enumerate(row[1:], start=2):
            ws_s.cell(row=r, column=j, value=int(v))
        r += 1

    ws_s.column_dimensions["A"].width = 65
    ws_s.freeze_panes = "A4"

    # Build fingerprint
    ws_f = wb.create_sheet("Build_Fingerprint")
    ws_f.append(["Key", "Value"])
    ws_f.append(["Build_timestamp_UTC", datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M (UTC)")])
    ws_f.append(["Build_version", "V6.7.5"])
    ws_f.append(["Mapping_file", mapping_path.name])
    ws_f.append(["Mapping_sha256", sha256_file(mapping_path)])
    ws_f.append(["EU_export", eu_path.name])
    ws_f.append(["EU_export_sha256", sha256_file(eu_path)])
    ws_f.append(["US_export", us_path.name])
    ws_f.append(["US_export_sha256", sha256_file(us_path)])
    ws_f.append(["Vista_All_Patients_rows", len(out)])
    ws_f.append(["Vista_All_Patients_cols", len(out.columns)])

    # Sheet order lock
    desired = ["Vista_All_Patients_v6.7", "Completeness_Summary", "Data_Dictionary", "Scott_Definition_Coverage", "Summary", "Build_Fingerprint"]
    wb._sheets = [wb[n] for n in desired if n in wb.sheetnames]

    # Apply formatting lock
    for name in ["Vista_All_Patients_v6.7", "Completeness_Summary", "Data_Dictionary", "Build_Fingerprint"]:
        wsx = wb[name]
        style_header(wsx)
        autosize(wsx, max_width=90 if name == "Vista_All_Patients_v6.7" else 60)

    wb.save(out_xlsx)
    print("Wrote output:", out_xlsx)


if __name__ == "__main__":
    main()
