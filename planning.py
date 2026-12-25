"""
Orbit Aluminum Industries — Production Plan Engineering Auditor (V1.0)
----------------------------------------------------------------------
Standalone Streamlit Web App + Reusable Excel Audit Engine.
Run interactively via:
    streamlit run orbit_plan_auditor.py
Or run via CLI to audit a file directly:
    python orbit_plan_auditor.py "Production Plan 28-6-2026 modified.xlsx" "Orbit_Audit_Output.xlsx"
"""

import io
import math
import sys
import datetime
from collections import Counter

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import BarChart, Reference
import pandas as pd


# ==============================================================================
# 1. DEFAULT ENGINEERING PARAMETERS
# ==============================================================================
DEFAULT_PARAMS = {
    "dft_single_um": 25.0,        # Single coat total DFT (microns)
    "dft_double_um": 45.0,        # Double coat total DFT (microns)
    "rho_dry_paint": 1.40,        # Cured dry paint film density (g/cm³)
    "rho_wet_paint": 1.30,        # Liquid wet paint density (g/cm³)
    "volume_solids": 0.48,        # Paint Volume Solids fraction (48%)
    "rho_3105": 2.720,            # Alloy 3105 density (g/cm³)
    "rho_3005_3003": 2.730,       # Alloy 3003 / 3005 density (g/cm³)
    "rho_1050_8011": 2.710,       # Alloy 1050 / 1100 / 8011 density (g/cm³)
    "rho_5052": 2.680,            # Alloy 5052 density (g/cm³)
    "pf_plain_coated": 0.955,     # Packing factor: Plain coated strip
    "pf_plain_mill": 0.975,       # Packing factor: Plain mill finish strip
    "pf_diamond": 0.840,          # Packing factor: Diamond embossed (~+6-7 cm OD)
    "pf_stucco": 0.730,           # Packing factor: Stucco embossed (~+14-20 cm OD)
    "spool_id_add_mm": 20.0,      # Added diameter (2 x 10mm wall) if Spool = YES
    "min_trim_mm": 6.0,           # Minimum physical trim (zero reference)
    "max_normal_trim_mm": 60.0,   # Normal upper trim threshold (mm)
    "high_scrap_pct": 0.08,       # High scrap warning threshold (8%)
}


def get_alloy_density(alloy_str, params=DEFAULT_PARAMS):
    s = str(alloy_str or "3105").strip()
    if s.startswith("3003") or s.startswith("3005"):
        return params["rho_3005_3003"]
    if s.startswith("1050") or s.startswith("1100") or s.startswith("8011"):
        return params["rho_1050_8011"]
    if s.startswith("5052"):
        return params["rho_5052"]
    return params["rho_3105"]


def _safe_float(v, default=None):
    if isinstance(v, (int, float)) and not math.isnan(v):
        return float(v)
    try:
        return float(str(v).strip())
    except Exception:
        return default


# ==============================================================================
# 2. INTELLIGENT PARSERS FOR 'Production plan' & 'Slitting only'
# ==============================================================================
def parse_production_plan(wb_val, wb_form, params=DEFAULT_PARAMS):
    """Parses 'Production plan' sheet, extracting coils, CMR trials, and formula anomalies."""
    sheet_name = None
    for name in wb_val.sheetnames:
        if "production" in name.lower():
            sheet_name = name
            break
    if not sheet_name:
        sheet_name = wb_val.sheetnames[0]

    ws = wb_val[sheet_name]
    ws_f = wb_form[sheet_name]

    # Locate header row (contains 'Sales Order' or 'MAN #')
    header_row = 4
    for r in range(1, 15):
        row_txt = " ".join(str(ws.cell(r, c).value or "") for c in range(1, 20)).lower()
        if "sales order" in row_txt and "customer" in row_txt:
            header_row = r
            break

    coils = []
    trials = []
    last_bm = "single"

    for r in range(header_row + 1, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, min(ws.max_column + 1, 70))]
        if all(v is None for v in vals):
            continue

        so = ws.cell(r, 3).value
        cust = ws.cell(r, 4).value
        man = ws.cell(r, 5).value
        thk = _safe_float(ws.cell(r, 13).value)
        wid = _safe_float(ws.cell(r, 15).value)
        entry = _safe_float(ws.cell(r, 18).value)

        # Capture non-numeric CMR / color-matching trial rows separately
        if thk is None or wid is None or entry is None:
            if any(x is not None for x in [so, cust, man]):
                trials.append({
                    "row": r,
                    "so": str(so or ""),
                    "customer": str(cust or ""),
                    "man": str(man or ""),
                    "color_name": str(ws.cell(r, 8).value or ""),
                    "description": str(ws.cell(r, 10).value or ""),
                })
            continue

        bm_raw = ws.cell(r, 65).value
        if bm_raw is not None and str(bm_raw).strip().lower() in ("single", "double"):
            last_bm = str(bm_raw).strip().lower()

        cc_raw = str(ws.cell(r, 7).value or "").strip()
        has_clear = cc_raw not in ("", "~", "None", "~ to be flipped in slitting")
        coat_mode = last_bm  # Planner's classification (forward-filled by color group)
        coat_conflict = (coat_mode == "single" and has_clear) or (coat_mode == "double" and not has_clear)

        coil_wt = _safe_float(ws.cell(r, 10).value, entry)
        bal = _safe_float(ws.cell(r, 16).value, 0.0)
        exit_plan = _safe_float(ws.cell(r, 19).value, entry)
        req_paint_plan = _safe_float(ws.cell(r, 21).value, 0.0)
        dft_plan = _safe_float(ws.cell(r, 22).value, 17.0)
        seg = int(_safe_float(ws.cell(r, 23).value, 1) or 1)

        # Extract slit groups S1..S4
        slit_groups = []
        for idx_g, (sc, szc, wc, odc) in enumerate([(24, 26, 27, 28), (29, 31, 32, 33), (34, 36, 37, 38), (39, 41, 42, 43)], 1):
            cnt = _safe_float(ws.cell(r, sc).value, 0.0)
            sz = _safe_float(ws.cell(r, szc).value, 0.0)
            w_val = _safe_float(ws.cell(r, wc).value)
            od_val = _safe_float(ws.cell(r, odc).value)
            od_form = ws_f.cell(r, odc).value
            if cnt > 0 and sz > 0:
                slit_groups.append({
                    "group": idx_g, "cnt": int(cnt), "size": sz,
                    "w_plan": w_val, "od_plan": od_val, "od_form": od_form
                })

        slit_plan_str = " + ".join(f"{g['cnt']}×{g['size']:g}" for g in slit_groups) if slit_groups else "NONE"
        slit_sum = sum(g["cnt"] * g["size"] for g in slit_groups)
        total_trim = wid - slit_sum
        true_abn_trim = total_trim - params["min_trim_mm"]

        abn_trim_plan = _safe_float(ws.cell(r, 54).value)
        id_mm = _safe_float(ws.cell(r, 53).value, 508.0)
        spool = str(ws.cell(r, 52).value or "NO").strip().upper()
        if spool not in ("YES", "NO"):
            spool = "NO"

        slit_min = _safe_float(ws.cell(r, 46).value)
        slit_max = _safe_float(ws.cell(r, 47).value)
        plan_len = _safe_float(ws.cell(r, 59).value)
        alloy = str(ws.cell(r, 12).value or "3105").strip()
        rho = get_alloy_density(alloy, params)

        # Engineering Physics Calculations (mirrored by live Excel formulas)
        dft_um = params["dft_double_um"] if coat_mode == "double" else params["dft_single_um"]
        true_len_m = (entry * 1000.0) / (thk * wid * rho)
        surface_area_m2 = true_len_m * (wid / 1000.0)
        dry_paint_kg = (surface_area_m2 * dft_um * params["rho_dry_paint"]) / 1000.0
        true_exit_kg = entry + dry_paint_kg
        wet_paint_kg = (surface_area_m2 * (dft_um / params["volume_solids"]) * params["rho_wet_paint"]) / 1000.0

        sz1 = slit_groups[0]["size"] if slit_groups else 0.0
        w1_plan = slit_groups[0]["w_plan"] if slit_groups else None
        od1_plan = slit_groups[0]["od_plan"] if slit_groups else None
        true_w1_kg = (true_exit_kg * (sz1 / wid)) / seg if (sz1 > 0 and seg > 0) else 0.0

        id_eff = id_mm + (params["spool_id_add_mm"] if spool == "YES" else 0.0)
        t_eff_mm = thk + (dft_um / 1000.0)
        seg_len_m = true_len_m / seg if seg > 0 else true_len_m

        od_plain_cm = math.sqrt(id_eff**2 + (4.0 * seg_len_m * 1000.0 * t_eff_mm) / (math.pi * params["pf_plain_coated"])) / 10.0
        od_diamond_cm = math.sqrt(id_eff**2 + (4.0 * seg_len_m * 1000.0 * t_eff_mm) / (math.pi * params["pf_diamond"])) / 10.0
        od_stucco_cm = math.sqrt(id_eff**2 + (4.0 * seg_len_m * 1000.0 * t_eff_mm) / (math.pi * params["pf_stucco"])) / 10.0

        # Audit Rules & Issue Classification
        issues = []
        severity = "PASS"

        def add_issue(sev, msg):
            nonlocal severity
            issues.append(msg)
            if sev == "CRITICAL":
                severity = "CRITICAL"
            elif sev == "WARNING" and severity == "PASS":
                severity = "WARNING"

        # 1. Weight / Balance reconciliation
        if abs((coil_wt - bal) - entry) > 1.5:
            if entry > coil_wt + 1.0:
                add_issue("CRITICAL", f"Entry QTY ({entry:.0f}kg) > Coil Weight ({coil_wt:.0f}kg) [+{entry-coil_wt:.0f}kg]")
            else:
                add_issue("CRITICAL", f"Balance mismatch: CoilWt({coil_wt:.0f})-Bal({bal:.0f}) != Entry({entry:.0f})")

        # 2. Slits & Trim feasibility
        if not slit_groups:
            add_issue("CRITICAL", "No slit dimensions defined")
        elif total_trim < 0:
            add_issue("CRITICAL", f"Negative trim ({total_trim:.1f}mm): Slits exceed coil width")
        elif total_trim < params["min_trim_mm"]:
            add_issue("CRITICAL", f"Insufficient trim ({total_trim:.1f}mm < {params['min_trim_mm']:.0f}mm min)")
        elif total_trim > params["max_normal_trim_mm"] or (total_trim / wid) > params["high_scrap_pct"]:
            add_issue("WARNING", f"High scrap trim: {total_trim:.1f}mm ({total_trim/wid*100:.1f}%)")

        # 3. Planner Abnormal Trim column error
        if abn_trim_plan is not None and abs(abn_trim_plan - true_abn_trim) > 1.5:
            add_issue("CRITICAL", f"Abnormal Trim column error: Plan={abn_trim_plan:.1f}mm vs True={true_abn_trim:.1f}mm")

        # 4. Corrupt OD formula/value in any slit group
        for g in slit_groups:
            if g["od_plan"] is not None and (g["od_plan"] > 250 or g["od_plan"] < 40):
                add_issue("CRITICAL", f"Corrupt OD{g['group']}={g['od_plan']:g} (formula: {g['od_form']})")

        # 5. SLIT MIN / SLIT MAX compliance (check both planner W and true W1)
        if slit_min is not None and slit_max is not None:
            for g in slit_groups:
                w_chk = g["w_plan"]
                if w_chk is not None:
                    if w_chk < slit_min * 0.99:
                        add_issue("CRITICAL", f"W{g['group']} ({w_chk:.1f}kg) < SLIT MIN ({slit_min:.0f}kg)")
                    elif w_chk > slit_max * 1.01:
                        add_issue("CRITICAL", f"W{g['group']} ({w_chk:.1f}kg) > SLIT MAX ({slit_max:.0f}kg)")

        # 6. Zero coating added in planner EXIT QTY
        if exit_plan <= entry + 0.5:
            add_issue("CRITICAL", f"Missing coating weight in EXIT QTY (Exit={exit_plan:.0f} == Entry={entry:.0f})")

        # 7. Single/Double vs Clear Coat conflict
        if coat_conflict:
            add_issue("WARNING", f"Coating conflict: Marked '{coat_mode}' but Clear Coat='{cc_raw}'")

        # 8. Large OD discrepancy vs Plain (e.g., Double 45um on thin 0.20-0.23mm)
        if od1_plan is not None and 40 <= od1_plan <= 250:
            od_diff = od_plain_cm - od1_plan
            if abs(od_diff) >= 8.0:
                add_issue("WARNING", f"OD under/over-estimated by {od_diff:+.1f}cm (Plan={od1_plan:.1f} vs TruePlain={od_plain_cm:.1f}cm)")

        coils.append({
            "row": r,
            "availability": str(ws.cell(r, 2).value or ""),
            "so": str(so or ""),
            "customer": str(cust or ""),
            "man": str(man or ""),
            "color_code": str(ws.cell(r, 6).value or ""),
            "clear_coat": cc_raw,
            "color_name": str(ws.cell(r, 8).value or ""),
            "type": str(ws.cell(r, 9).value or ""),
            "alloy": alloy,
            "rho": rho,
            "thk": thk,
            "wid": wid,
            "coil_wt": coil_wt,
            "balance": bal,
            "entry": entry,
            "exit_plan": exit_plan,
            "coat_mode": coat_mode,
            "dft_um": dft_um,
            "dft_plan": dft_plan,
            "req_paint_plan": req_paint_plan,
            "seg": seg,
            "slit_plan": slit_plan_str,
            "slit_sum": slit_sum,
            "total_trim": total_trim,
            "true_abn_trim": true_abn_trim,
            "abn_trim_plan": abn_trim_plan if abn_trim_plan is not None else 0.0,
            "sz1": sz1,
            "w1_plan": w1_plan if w1_plan is not None else 0.0,
            "true_w1_kg": true_w1_kg,
            "slit_min": slit_min,
            "slit_max": slit_max,
            "id_mm": id_mm,
            "spool": spool,
            "id_eff": id_eff,
            "plan_len": plan_len if plan_len is not None else 0.0,
            "true_len_m": true_len_m,
            "surface_area_m2": surface_area_m2,
            "dry_paint_kg": dry_paint_kg,
            "true_exit_kg": true_exit_kg,
            "wet_paint_kg": wet_paint_kg,
            "od1_plan": od1_plan if od1_plan is not None else 0.0,
            "od_plain_cm": od_plain_cm,
            "od_diamond_cm": od_diamond_cm,
            "od_stucco_cm": od_stucco_cm,
            "severity": severity,
            "issues": " | ".join(issues) if issues else "OK - Cleared for Production",
            "issue_list": issues,
        })

    return coils, trials


def parse_slitting_only(wb_val, params=DEFAULT_PARAMS):
    """Parses 'Slitting only' sheet, automatically detecting & normalizing column shifts (Format A/B/C)."""
    sheet_name = None
    for name in wb_val.sheetnames:
        if "slitting" in name.lower():
            sheet_name = name
            break
    if not sheet_name:
        return []

    ws = wb_val[sheet_name]
    records = []

    for r in range(2, ws.max_row + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, min(ws.max_column + 1, 66))]
        if all(v is None for v in row_vals):
            continue
        if row_vals[0] is None and row_vals[1] is None:
            continue

        x_positions = [idx + 1 for idx, val in enumerate(row_vals) if str(val).strip().upper() == "X"]
        if not x_positions:
            continue
        x1 = x_positions[0]

        if x1 == 7:
            so, cust, man = row_vals[0], row_vals[1], row_vals[2]
            wt = _safe_float(row_vals[4])
            thk = _safe_float(row_vals[5])
            wid = _safe_float(row_vals[7])
            entry = _safe_float(row_vals[8], wt)
            exit_q = _safe_float(row_vals[9], entry)
            seg = int(_safe_float(row_vals[10], 1) or 1)
            alloy = "3003"
            slits = []
            for sc, szc, wc, odc in [(11, 13, 14, 15), (16, 18, 19, None)]:
                cnt = _safe_float(row_vals[sc], 0.0)
                sz = _safe_float(row_vals[szc], 0.0)
                if cnt > 0 and sz > 0:
                    slits.append((int(cnt), sz, _safe_float(row_vals[wc]), _safe_float(row_vals[odc]) if odc else None))
            id_mm = 406.0
            spool = "YES"
            for v in row_vals[20:45]:
                if v in (406, 508):
                    id_mm = float(v)
            layout_status = "Aligned (Format A)"
            shifted = False

        elif x1 == 12:
            so, cust, man = row_vals[0], row_vals[1], row_vals[2]
            wt = _safe_float(row_vals[7])
            alloy = str(row_vals[9] or "3003").strip()
            thk = _safe_float(row_vals[10])
            wid = _safe_float(row_vals[12])
            entry = _safe_float(row_vals[15], wt)
            exit_q = _safe_float(row_vals[16], entry)
            seg = int(_safe_float(row_vals[20], 1) or 1)
            slits = []
            for sc, szc, wc, odc in [(21, 23, 24, 25), (26, 28, 29, 30), (31, 33, 34, 35), (36, 38, 39, 40)]:
                if sc < len(row_vals):
                    cnt = _safe_float(row_vals[sc], 0.0)
                    sz = _safe_float(row_vals[szc], 0.0)
                    if cnt > 0 and sz > 0:
                        slits.append((int(cnt), sz, _safe_float(row_vals[wc]), _safe_float(row_vals[odc])))
            id_mm = 406.0
            spool = "YES"
            for idx_c in range(42, min(58, len(row_vals))):
                if row_vals[idx_c] in (406, 508):
                    id_mm = float(row_vals[idx_c])
                    if row_vals[idx_c - 1] in ("YES", "NO"):
                        spool = str(row_vals[idx_c - 1])
            layout_status = "SHIFTED +5 Cols (Format B)"
            shifted = True

        elif x1 == 14:
            so, cust, man = row_vals[2], row_vals[3], row_vals[4]
            wt = _safe_float(row_vals[9])
            alloy = str(row_vals[11] or "3105").strip()
            thk = _safe_float(row_vals[12])
            wid = _safe_float(row_vals[14])
            entry = _safe_float(row_vals[17], wt)
            exit_q = _safe_float(row_vals[18], entry)
            seg = int(_safe_float(row_vals[22], 1) or 1)
            slits = []
            for sc, szc, wc, odc in [(23, 25, 26, 27), (28, 30, 31, 32), (33, 35, 36, 37), (38, 40, 41, 42)]:
                if sc < len(row_vals):
                    cnt = _safe_float(row_vals[sc], 0.0)
                    sz = _safe_float(row_vals[szc], 0.0)
                    if cnt > 0 and sz > 0:
                        slits.append((int(cnt), sz, _safe_float(row_vals[wc]), _safe_float(row_vals[odc])))
            id_mm = float(row_vals[52]) if len(row_vals) > 52 and row_vals[52] in (406, 508) else 508.0
            spool = str(row_vals[51]) if len(row_vals) > 51 and row_vals[51] in ("YES", "NO") else "NO"
            layout_status = "SHIFTED +7 Cols (Format C)"
            shifted = True
        else:
            continue

        if thk is None or wid is None or entry is None or thk <= 0 or wid <= 0:
            continue

        rho = get_alloy_density(alloy, params)
        slit_plan_str = " + ".join(f"{c}×{s:g}" for c, s, _, _ in slits) if slits else "NONE"
        slit_sum = sum(c * s for c, s, _, _ in slits)
        total_trim = wid - slit_sum
        scrap_pct = total_trim / wid
        sz1 = slits[0][1] if slits else 0.0
        w1_plan = slits[0][2] if slits and slits[0][2] is not None else 0.0
        od1_plan = slits[0][3] if slits and slits[0][3] is not None else 0.0

        true_len_m = (entry * 1000.0) / (thk * wid * rho)
        seg_len_m = true_len_m / seg if seg > 0 else true_len_m
        true_w1 = (entry * (sz1 / wid)) / seg if (sz1 > 0 and seg > 0) else 0.0
        id_eff = id_mm + (params["spool_id_add_mm"] if spool == "YES" else 0.0)

        od_plain = math.sqrt(id_eff**2 + (4.0 * seg_len_m * 1000.0 * thk) / (math.pi * params["pf_plain_mill"])) / 10.0
        od_diam = math.sqrt(id_eff**2 + (4.0 * seg_len_m * 1000.0 * thk) / (math.pi * params["pf_diamond"])) / 10.0
        od_stuc = math.sqrt(id_eff**2 + (4.0 * seg_len_m * 1000.0 * thk) / (math.pi * params["pf_stucco"])) / 10.0

        issues = []
        severity = "PASS"
        if shifted:
            issues.append(f"Column shift detected ({layout_status})")
            severity = "WARNING"
        if total_trim < params["min_trim_mm"]:
            issues.append(f"Insufficient trim ({total_trim:.1f}mm)")
            severity = "CRITICAL"
        elif scrap_pct > 0.15:
            issues.append(f"EXTREME SCRAP: {total_trim:.1f}mm ({scrap_pct*100:.1f}%)")
            severity = "CRITICAL"
        elif total_trim > params["max_normal_trim_mm"] or scrap_pct > params["high_scrap_pct"]:
            issues.append(f"High trim: {total_trim:.1f}mm ({scrap_pct*100:.1f}%)")
            if severity == "PASS":
                severity = "WARNING"

        records.append({
            "row": r, "so": str(so or ""), "customer": str(cust or ""), "man": str(man or ""),
            "alloy": alloy, "rho": rho, "thk": thk, "wid": wid, "entry": entry, "seg": seg,
            "slit_plan": slit_plan_str, "slit_sum": slit_sum, "total_trim": total_trim,
            "scrap_pct": scrap_pct, "sz1": sz1, "w1_plan": w1_plan, "true_w1": true_w1,
            "id_mm": id_mm, "spool": spool, "id_eff": id_eff, "true_len_m": true_len_m,
            "od1_plan": od1_plan, "od_plain_cm": od_plain, "od_diamond_cm": od_diam, "od_stucco_cm": od_stuc,
            "layout_status": layout_status, "shifted": shifted,
            "severity": severity, "issues": " | ".join(issues) if issues else "OK"
        })

    return records


# ==============================================================================
# 3. MANAGEMENT-GRADE EXCEL WORKBOOK GENERATOR (LIVE FORMULAS + CHARTS)
# ==============================================================================
def generate_audit_excel(coils, trials, slit_only, params=DEFAULT_PARAMS, source_filename="Production Plan"):
    """Generates a 5-tab, management-ready Excel audit workbook with dynamic formulas & charts."""
    wb = openpyxl.Workbook()

    # Palette & Styles (Executive Navy / Slate / Status Fills)
    NAVY = "0F2942"
    SLATE = "1E3A5F"
    ACCENT_BLUE = "0284C7"
    SUBHEADER = "E2E8F0"
    ZEBRA = "F8FAFC"
    INPUT_BG = "DBEAFE"
    GREEN_BG, GREEN_FG = "DCFCE7", "166534"
    AMBER_BG, AMBER_FG = "FEF3C7", "92400E"
    RED_BG, RED_FG = "FEE2E2", "991B1B"

    thin_side = Side(style="thin", color="CBD5E1")
    med_navy = Side(style="medium", color=NAVY)
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_header = Border(left=thin_side, right=thin_side, top=med_navy, bottom=med_navy)

    f_title = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    f_sub = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
    f_sec = Font(name="Calibri", size=12, bold=True, color=NAVY)
    f_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    f_data = Font(name="Calibri", size=10, color="0F172A")
    f_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")
    f_input = Font(name="Calibri", size=10, bold=True, color="1D4ED8")

    fill_navy = PatternFill("solid", fgColor=NAVY)
    fill_slate = PatternFill("solid", fgColor=SLATE)
    fill_sub = PatternFill("solid", fgColor=SUBHEADER)
    fill_zebra = PatternFill("solid", fgColor=ZEBRA)
    fill_input = PatternFill("solid", fgColor=INPUT_BG)
    fill_green = PatternFill("solid", fgColor=GREEN_BG)
    fill_amber = PatternFill("solid", fgColor=AMBER_BG)
    fill_red = PatternFill("solid", fgColor=RED_BG)

    al_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    al_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    al_right = Alignment(horizontal="right", vertical="center")

    def style_banner(ws, max_col, title, subtitle):
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
        c1 = ws.cell(1, 1, title)
        c2 = ws.cell(2, 1, subtitle)
        c1.font, c1.fill, c1.alignment = f_title, fill_navy, Alignment(horizontal="left", vertical="center", indent=1)
        c2.font, c2.fill, c2.alignment = f_sub, fill_slate, Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 30
        ws.row_dimensions[2].height = 20

    def apply_status_cf(ws, col_letter, start_r, end_r):
        rng = f"{col_letter}{start_r}:{col_letter}{end_r}"
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"PASS"'], fill=fill_green, font=Font(bold=True, color=GREEN_FG)))
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"WARNING"'], fill=fill_amber, font=Font(bold=True, color=AMBER_FG)))
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"CRITICAL"'], fill=fill_red, font=Font(bold=True, color=RED_FG)))

    def auto_fit(ws, min_w=9, max_w=42):
        for col in ws.columns:
            col_let = get_column_letter(col[0].column)
            best = min_w
            for cell in col:
                if cell.row <= 2:
                    continue
                val = str(cell.value or "")
                if val.startswith("="):
                    best = max(best, 12)
                else:
                    lines = val.split("\n")
                    longest = max(len(l) for l in lines) if lines else 0
                    best = max(best, longest + 3)
            ws.column_dimensions[col_let].width = min(max(best, min_w), max_w)

    # Create all 5 worksheets
    ws_dash = wb.active
    ws_dash.title = "Executive Dashboard"
    ws_crit = wb.create_sheet("Critical Action Items")
    ws_pp = wb.create_sheet("Production Plan Audit")
    ws_so = wb.create_sheet("Slitting Only Audit")
    ws_paint = wb.create_sheet("Paint & Coating Summary")

    for s in [ws_dash, ws_crit, ws_pp, ws_so, ws_paint]:
        s.views.sheetView[0].showGridLines = True

    audit_date = datetime.date.today().strftime("%Y-%m-%d")

    # ==========================================================================
    # TAB 1: EXECUTIVE DASHBOARD (Parameters Table at B8:B19 referenced by all sheets!)
    # ==========================================================================
    style_banner(
        ws_dash, 12,
        "ORBIT ALUMINUM INDUSTRIES — PRODUCTION PLAN ENGINEERING AUDIT REPORT",
        f"Source File: {source_filename}  |  Audit Date: {audit_date}  |  Prepared by: Slitting & Packaging Engineering"
    )

    # Verdict Strip (Row 4)
    pp_crit_cnt = sum(1 for c in coils if c["severity"] == "CRITICAL")
    pp_warn_cnt = sum(1 for c in coils if c["severity"] == "WARNING")
    so_crit_cnt = sum(1 for c in slit_only if c["severity"] == "CRITICAL")
    so_shift_cnt = sum(1 for c in slit_only if c["shifted"])
    verdict_txt = (
        f"AUDIT VERDICT: CONDITIONAL HOLD — {pp_crit_cnt} Critical Coils (Production Plan), "
        f"{so_crit_cnt} Extreme-Scrap Coils & {so_shift_cnt} Misaligned Rows (Slitting Only). Resolve Critical Items Before Execution."
        if (pp_crit_cnt + so_crit_cnt) > 0
        else "AUDIT VERDICT: APPROVED FOR PRODUCTION — All Coils Cleared."
    )
    ws_dash.merge_cells("A4:L4")
    vcell = ws_dash["A4"]
    vcell.value = verdict_txt
    vcell.font = Font(name="Calibri", size=11, bold=True, color=RED_FG if (pp_crit_cnt + so_crit_cnt) > 0 else GREEN_FG)
    vcell.fill = fill_red if (pp_crit_cnt + so_crit_cnt) > 0 else fill_green
    vcell.alignment = al_center
    ws_dash.row_dimensions[4].height = 26

    # Left Block: Engineering Constants (Rows 6..19, Cols A..D) — BLUE INPUTS
    ws_dash["A6"] = "ENGINEERING PARAMETERS & CALIBRATION CONSTANTS (Editable Inputs)"
    ws_dash.merge_cells("A6:D6")
    ws_dash["A6"].font = f_hdr
    ws_dash["A6"].fill = fill_navy
    ws_dash["A6"].alignment = al_left

    param_headers = ["Parameter", "Value", "Unit", "Engineering Basis"]
    for ci, h in enumerate(param_headers, 1):
        cell = ws_dash.cell(7, ci, h)
        cell.font, cell.fill, cell.alignment, cell.border = f_bold, fill_sub, al_center, border_cell

    param_rows = [
        ("Single Coat DFT", params["dft_single_um"], "µm", "Standard 1-coat total film", "0.0"),
        ("Double Coat DFT", params["dft_double_um"], "µm", "Standard 2-coat total film", "0.0"),
        ("Dry Paint Film Density", params["rho_dry_paint"], "g/cm³", "Cured PE/PUPA film density", "0.00"),
        ("Wet Paint Density", params["rho_wet_paint"], "g/cm³", "Liquid paint density", "0.00"),
        ("Paint Volume Solids (VS)", params["volume_solids"], "%", "Solid content ratio", "0.0%"),
        ("Packing Factor — Plain Coated", params["pf_plain_coated"], "%", "Non-embossed coated strip", "0.0%"),
        ("Packing Factor — Plain Mill", params["pf_plain_mill"], "%", "Non-embossed bare metal", "0.0%"),
        ("Packing Factor — Diamond", params["pf_diamond"], "%", "Diamond emboss (+6 to 7 cm OD)", "0.0%"),
        ("Packing Factor — Stucco", params["pf_stucco"], "%", "Stucco emboss (+14 to 20 cm OD)", "0.0%"),
        ("Spool ID Addition (Spool=YES)", params["spool_id_add_mm"], "mm", "2 × 10 mm carton core wall", "0.0"),
        ("Minimum Safe Trim (Zero Ref)", params["min_trim_mm"], "mm", "Camera & knife zero offset", "0.0"),
        ("Max Normal Trim Threshold", params["max_normal_trim_mm"], "mm", "Flags high scrap above limit", "0.0"),
    ]
    for idx_p, (pname, pval, punit, pdesc, pfmt) in enumerate(param_rows, 8):
        c_n = ws_dash.cell(idx_p, 1, pname)
        c_v = ws_dash.cell(idx_p, 2, pval)
        c_u = ws_dash.cell(idx_p, 3, punit)
        c_d = ws_dash.cell(idx_p, 4, pdesc)
        c_n.font, c_n.alignment, c_n.border = f_bold, al_left, border_cell
        c_v.font, c_v.fill, c_v.alignment, c_v.border, c_v.number_format = f_input, fill_input, al_center, border_cell, pfmt
        c_u.font, c_u.alignment, c_u.border = f_data, al_center, border_cell
        c_d.font, c_d.alignment, c_d.border = f_data, al_left, border_cell

    # ==========================================================================
    # TAB 3: PRODUCTION PLAN AUDIT (Live Formulas referencing Dashboard!$B$8:$B$19)
    # ==========================================================================
    pp_headers = [
        "Orig Row", "Sales Order", "Customer", "MAN #", "Color Name", "Type", "Alloy", "Density",
        "Thk (mm)", "Width (mm)", "Coil Wt (kg)", "Balance (kg)", "Entry QTY (kg)",
        "Slit Plan", "Total Slits (mm)", "Total Trim (mm)", "True Abn. Trim (mm)", "Plan Abn. Trim (mm)", "Scrap %",
        "Coat Mode", "Target DFT (µm)", "True Length (m)", "Surface Area (m²)",
        "Dry Paint Added (kg)", "True EXIT Wt (kg)", "Plan EXIT Wt (kg)", "EXIT Var (kg)",
        "True Wet Paint (kg)", "Plan Paint (kg)", "Paint Var (kg)",
        "SEG", "W1 Plan (kg)", "W1 True (kg)", "SLIT MIN", "SLIT MAX",
        "ID (mm)", "Spool", "Eff ID (mm)", "Plan OD1 (cm)", "OD Plain (cm)", "OD Diamond (cm)", "OD Stucco (cm)", "OD Var vs Plain (cm)",
        "Audit Status", "Engineering Audit Findings"
    ]
    n_pp_cols = len(pp_headers)
    style_banner(
        ws_pp, n_pp_cols,
        "PRODUCTION PLAN — FULL COIL-BY-COIL ENGINEERING AUDIT",
        "Live Dynamic Formulas Linked to Executive Dashboard Parameters | Single = 25 µm, Double = 45 µm | OD Checked for Plain / Diamond / Stucco"
    )

    for ci, h in enumerate(pp_headers, 1):
        c = ws_pp.cell(4, ci, h)
        c.font, c.fill, c.alignment, c.border = f_hdr, fill_navy, al_center, border_header
    ws_pp.row_dimensions[4].height = 30

    pp_start_row = 5
    for idx_c, rec in enumerate(coils):
        r = pp_start_row + idx_c
        D = "'Executive Dashboard'"
        row_data = [
            rec["row"], rec["so"], rec["customer"], rec["man"], rec["color_name"], rec["type"], rec["alloy"], rec["rho"],
            rec["thk"], rec["wid"], rec["coil_wt"], rec["balance"], rec["entry"],
            rec["slit_plan"], rec["slit_sum"],
            f"=J{r}-O{r}",
            f"=P{r}-{D}!$B$18",
            rec["abn_trim_plan"],
            f"=IF(J{r}>0,P{r}/J{r},0)",
            rec["coat_mode"],
            f'=IF(T{r}="double",{D}!$B$9,{D}!$B$8)',
            f"=(M{r}*1000)/(I{r}*J{r}*H{r})",
            f"=V{r}*(J{r}/1000)",
            f"=(W{r}*U{r}*{D}!$B$10)/1000",
            f"=M{r}+X{r}",
            rec["exit_plan"],
            f"=Y{r}-Z{r}",
            f"=(W{r}*(U{r}/{D}!$B$12)*{D}!$B$11)/1000",
            rec["req_paint_plan"],
            f"=AB{r}-AC{r}",
            rec["seg"],
            rec["w1_plan"],
            f"=IF(AND(J{r}>0,AE{r}>0),(Y{r}*({rec['sz1']}/J{r}))/AE{r},0)",
            rec["slit_min"] if rec["slit_min"] is not None else "",
            rec["slit_max"] if rec["slit_max"] is not None else "",
            rec["id_mm"],
            rec["spool"],
            f'=AJ{r}+IF(AK{r}="YES",{D}!$B$17,0)',
            rec["od1_plan"],
            f"=SQRT(AL{r}^2+(4*(V{r}/AE{r})*1000*(I{r}+U{r}/1000))/(PI()*{D}!$B$13))/10",
            f"=SQRT(AL{r}^2+(4*(V{r}/AE{r})*1000*(I{r}+U{r}/1000))/(PI()*{D}!$B$15))/10",
            f"=SQRT(AL{r}^2+(4*(V{r}/AE{r})*1000*(I{r}+U{r}/1000))/(PI()*{D}!$B$16))/10",
            f"=IF(AM{r}>0,AN{r}-AM{r},0)",
            rec["severity"],
            rec["issues"],
        ]
        num_fmts = {
            8: "0.000", 9: "0.00", 10: "#,##0.0", 11: "#,##0", 12: "#,##0", 13: "#,##0",
            15: "#,##0.0", 16: "0.0", 17: "0.0", 18: "0.0", 19: "0.0%", 21: "0",
            22: "#,##0.0", 23: "#,##0.0", 24: "#,##0.0", 25: "#,##0.0", 26: "#,##0.0", 27: "+#,##0.0;-#,##0.0;0.0",
            28: "#,##0.0", 29: "#,##0.0", 30: "+#,##0.0;-#,##0.0;0.0",
            32: "#,##0.0", 33: "#,##0.0", 34: "#,##0", 35: "#,##0",
            36: "0", 38: "0", 39: "0.0", 40: "0.0", 41: "0.0", 42: "0.0", 43: "+0.0;-0.0;0.0"
        }
        is_alt = (idx_c % 2 == 1)
        for ci, val in enumerate(row_data, 1):
            c = ws_pp.cell(r, ci, val)
            c.font = f_bold if ci in (4, 25, 44) else f_data
            if is_alt:
                c.fill = fill_zebra
            c.border = border_cell
            c.alignment = al_left if ci in (2, 3, 4, 5, 14, 45) else al_center
            if ci in num_fmts and val != "":
                c.number_format = num_fmts[ci]

    pp_end_row = pp_start_row + len(coils) - 1
    tot_r = pp_end_row + 1
    ws_pp.cell(tot_r, 1, "TOTAL").font = f_hdr
    ws_pp.cell(tot_r, 2, f"=COUNTA(D{pp_start_row}:D{pp_end_row})").number_format = '#,##0" Coils"'
    for sum_col, fmt in [(11, "#,##0"), (13, "#,##0"), (22, "#,##0"), (23, "#,##0"), (24, "#,##0"), (25, "#,##0"), (26, "#,##0"), (27, "+#,##0;-#,##0;0"), (28, "#,##0"), (29, "#,##0"), (30, "+#,##0;-#,##0;0")]:
        col_l = get_column_letter(sum_col)
        c = ws_pp.cell(tot_r, sum_col, f"=SUM({col_l}{pp_start_row}:{col_l}{pp_end_row})")
        c.number_format = fmt
    for ci in range(1, n_pp_cols + 1):
        c = ws_pp.cell(tot_r, ci)
        c.font, c.fill, c.border, c.alignment = f_hdr, fill_navy, border_header, al_center

    if trials:
        tr_hdr = tot_r + 2
        ws_pp.merge_cells(start_row=tr_hdr, start_column=1, end_row=tr_hdr, end_column=8)
        th = ws_pp.cell(tr_hdr, 1, f"EXCLUDED COLOR MATCHING TRIALS (CMR) — {len(trials)} Non-Production Rows Identified")
        th.font, th.fill = f_bold, fill_amber
        for idx_t, t in enumerate(trials, tr_hdr + 1):
            ws_pp.cell(idx_t, 1, t["row"])
            ws_pp.cell(idx_t, 2, t["so"])
            ws_pp.cell(idx_t, 3, t["customer"])
            ws_pp.cell(idx_t, 4, t["man"])
            ws_pp.cell(idx_t, 5, t["color_name"])
            ws_pp.cell(idx_t, 6, t["description"])
            for ci in range(1, 7):
                ws_pp.cell(idx_t, ci).fill = fill_amber
                ws_pp.cell(idx_t, ci).border = border_cell

    apply_status_cf(ws_pp, "AR", pp_start_row, pp_end_row)
    ws_pp.freeze_panes = "E5"
    ws_pp.auto_filter.ref = f"A4:{get_column_letter(n_pp_cols)}{pp_end_row}"

    # ==========================================================================
    # TAB 4: SLITTING ONLY AUDIT (Normalized Schema + Shift Detection)
    # ==========================================================================
    so_headers = [
        "Orig Row", "Layout Alignment Check", "Sales Order", "Customer", "MAN #", "Alloy", "Density",
        "Thk (mm)", "Width (mm)", "Entry Wt (kg)", "SEG", "Slit Plan", "Total Slits (mm)",
        "Total Trim (mm)", "Scrap %", "True Length (m)", "W1 Plan (kg)", "W1 True (kg)",
        "ID (mm)", "Spool", "Eff ID (mm)", "Plan OD1 (cm)", "OD Plain (cm)", "OD Diamond (cm)", "OD Stucco (cm)",
        "Audit Status", "Engineering Findings"
    ]
    n_so_cols = len(so_headers)
    style_banner(
        ws_so, n_so_cols,
        "SLITTING ONLY — NORMALIZED & ALIGNMENT-CORRECTED AUDIT",
        "Auto-Normalized Column Shifts (Format A / +5 Shifted / +7 Shifted) | Scrap & OD Verified for Mill Finish / Diamond / Stucco"
    )

    for ci, h in enumerate(so_headers, 1):
        c = ws_so.cell(4, ci, h)
        c.font, c.fill, c.alignment, c.border = f_hdr, fill_navy, al_center, border_header
    ws_so.row_dimensions[4].height = 30

    so_start_row = 5
    for idx_s, rec in enumerate(slit_only):
        r = so_start_row + idx_s
        D = "'Executive Dashboard'"
        row_data = [
            rec["row"], rec["layout_status"], rec["so"], rec["customer"], rec["man"], rec["alloy"], rec["rho"],
            rec["thk"], rec["wid"], rec["entry"], rec["seg"], rec["slit_plan"], rec["slit_sum"],
            f"=I{r}-M{r}",
            f"=IF(I{r}>0,N{r}/I{r},0)",
            f"=(J{r}*1000)/(H{r}*I{r}*G{r})",
            rec["w1_plan"],
            f"=IF(AND(I{r}>0,K{r}>0),(J{r}*({rec['sz1']}/I{r}))/K{r},0)",
            rec["id_mm"], rec["spool"],
            f'=S{r}+IF(T{r}="YES",{D}!$B$17,0)',
            rec["od1_plan"],
            f"=SQRT(U{r}^2+(4*(P{r}/K{r})*1000*H{r})/(PI()*{D}!$B$14))/10",
            f"=SQRT(U{r}^2+(4*(P{r}/K{r})*1000*H{r})/(PI()*{D}!$B$15))/10",
            f"=SQRT(U{r}^2+(4*(P{r}/K{r})*1000*H{r})/(PI()*{D}!$B$16))/10",
            rec["severity"], rec["issues"]
        ]
        num_fmts_so = {
            7: "0.000", 8: "0.00", 9: "#,##0.0", 10: "#,##0", 13: "#,##0.0",
            14: "0.0", 15: "0.0%", 16: "#,##0.0", 17: "#,##0.0", 18: "#,##0.0",
            19: "0", 21: "0", 22: "0.0", 23: "0.0", 24: "0.0", 25: "0.0"
        }
        is_alt = (idx_s % 2 == 1)
        for ci, val in enumerate(row_data, 1):
            c = ws_so.cell(r, ci, val)
            c.font = f_bold if ci in (5, 26) else f_data
            if is_alt:
                c.fill = fill_zebra
            if ci == 2 and rec["shifted"]:
                c.fill = fill_amber
                c.font = Font(name="Calibri", size=10, bold=True, color=AMBER_FG)
            c.border = border_cell
            c.alignment = al_left if ci in (2, 3, 4, 5, 12, 27) else al_center
            if ci in num_fmts_so:
                c.number_format = num_fmts_so[ci]

    so_end_row = so_start_row + len(slit_only) - 1 if slit_only else so_start_row
    if slit_only:
        so_tot = so_end_row + 1
        ws_so.cell(so_tot, 1, "TOTAL")
        ws_so.cell(so_tot, 3, f"=COUNTA(E{so_start_row}:E{so_end_row})").number_format = '#,##0" Coils"'
        ws_so.cell(so_tot, 10, f"=SUM(J{so_start_row}:J{so_end_row})").number_format = "#,##0"
        ws_so.cell(so_tot, 14, f"=AVERAGE(N{so_start_row}:N{so_end_row})").number_format = '0.0" mm avg"'
        ws_so.cell(so_tot, 15, f"=AVERAGE(O{so_start_row}:O{so_end_row})").number_format = "0.0%"
        ws_so.cell(so_tot, 16, f"=SUM(P{so_start_row}:P{so_end_row})").number_format = "#,##0"
        for ci in range(1, n_so_cols + 1):
            c = ws_so.cell(so_tot, ci)
            c.font, c.fill, c.border, c.alignment = f_hdr, fill_navy, border_header, al_center
        apply_status_cf(ws_so, "Z", so_start_row, so_end_row)
        ws_so.auto_filter.ref = f"A4:{get_column_letter(n_so_cols)}{so_end_row}"
    ws_so.freeze_panes = "F5"

    # ==========================================================================
    # TAB 2: CRITICAL ACTION ITEMS (Management Exception Sign-Off List)
    # ==========================================================================
    crit_headers = [
        "#", "Source Sheet", "Orig Row", "Sales Order", "Customer", "MAN #",
        "Severity", "Audit Findings & Exact Engineering Discrepancy", "Required Management / Planning Action"
    ]
    style_banner(
        ws_crit, len(crit_headers),
        "CRITICAL ACTION ITEMS — EXCEPTIONS REQUIRING RESOLUTION PRIOR TO PRODUCTION",
        "Focused Exception List for Production Manager & Planning Director Sign-Off"
    )
    for ci, h in enumerate(crit_headers, 1):
        c = ws_crit.cell(4, ci, h)
        c.font, c.fill, c.alignment, c.border = f_hdr, fill_navy, al_center, border_header
    ws_crit.row_dimensions[4].height = 28

    exceptions = []
    for rec in coils:
        if rec["severity"] in ("CRITICAL", "WARNING"):
            action = "Correct plan data / confirm with Planning before loading coil" if rec["severity"] == "CRITICAL" else "Review scrap / coating / pallet OD allowance"
            exceptions.append(("Production plan", rec["row"], rec["so"], rec["customer"], rec["man"], rec["severity"], rec["issues"], action))
    for rec in slit_only:
        if rec["severity"] == "CRITICAL":
            exceptions.append(("Slitting only", rec["row"], rec["so"], rec["customer"], rec["man"], rec["severity"], rec["issues"], "Approve extreme scrap (>15%) or assign narrower mother coil & fix column shift"))

    exceptions.sort(key=lambda x: (0 if x[5] == "CRITICAL" else 1, x[0], x[1]))

    crit_start = 5
    for idx_e, ex in enumerate(exceptions, 1):
        r = crit_start + idx_e - 1
        vals = [idx_e] + list(ex)
        for ci, v in enumerate(vals, 1):
            c = ws_crit.cell(r, ci, v)
            c.font = f_bold if ci in (6, 7) else f_data
            c.border = border_cell
            c.alignment = al_left if ci in (2, 4, 5, 6, 8, 9) else al_center
            if idx_e % 2 == 0:
                c.fill = fill_zebra
    crit_end = crit_start + len(exceptions) - 1 if exceptions else crit_start
    if exceptions:
        apply_status_cf(ws_crit, "G", crit_start, crit_end)
        ws_crit.auto_filter.ref = f"A4:I{crit_end}"

    sign_r = crit_end + 3
    ws_crit.merge_cells(start_row=sign_r, start_column=1, end_row=sign_r, end_column=9)
    sh = ws_crit.cell(sign_r, 1, "MANAGEMENT APPROVAL & PRODUCTION RELEASE SIGN-OFF")
    sh.font, sh.fill, sh.alignment = f_hdr, fill_navy, al_center
    sign_labels = [
        ("Slitting & Packaging Supervisor:", "Eng. Mohammad Al-Saideh", "Signature / Date:", "______________________"),
        ("Production Planning Manager:", "______________________", "Approval Decision:", "[ ] Approved   [ ] Revise Plan"),
    ]
    for off, (l1, v1, l2, v2) in enumerate(sign_labels, 1):
        rr = sign_r + off
        ws_crit.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
        ws_crit.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=4)
        ws_crit.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=6)
        ws_crit.merge_cells(start_row=rr, start_column=7, end_row=rr, end_column=9)
        ws_crit.cell(rr, 1, l1).font = f_bold
        ws_crit.cell(rr, 3, v1).font = f_data
        ws_crit.cell(rr, 5, l2).font = f_bold
        ws_crit.cell(rr, 7, v2).font = f_data
        ws_crit.row_dimensions[rr].height = 24
        for ci in range(1, 10):
            ws_crit.cell(rr, ci).border = border_cell
            ws_crit.cell(rr, ci).alignment = al_left
    ws_crit.freeze_panes = "A5"

    # ==========================================================================
    # TAB 5: PAINT & COATING SUMMARY (Live SUMIFS / COUNTIFS)
    # ==========================================================================
    style_banner(
        ws_paint, 9,
        "PAINT CONSUMPTION & COATING MASS ANALYSIS (SINGLE 25 µm vs DOUBLE 45 µm)",
        "Physics-Based Comparison Against Planner's Fixed +5% Assumption Across All 192 Coils"
    )
    P = "'Production Plan Audit'"
    pc_headers = [
        "Coating Category", "Coil Count", "Entry Weight (kg)", "Surface Area (m²)",
        "True Dry Paint Added (kg)", "True Coating %", "True EXIT Weight (kg)",
        "Plan EXIT Weight (kg)", "True Wet Paint Needed (kg)"
    ]
    for ci, h in enumerate(pc_headers, 1):
        c = ws_paint.cell(4, ci, h)
        c.font, c.fill, c.alignment, c.border = f_hdr, fill_navy, al_center, border_header
    ws_paint.row_dimensions[4].height = 28

    for idx_m, (label, key) in enumerate([("Single Coat (25 µm)", "single"), ("Double Coat (45 µm)", "double")], 5):
        row_f = [
            label,
            f'=COUNTIF({P}!$T${pp_start_row}:$T${pp_end_row},"{key}")',
            f'=SUMIF({P}!$T${pp_start_row}:$T${pp_end_row},"{key}",{P}!$M${pp_start_row}:$M${pp_end_row})',
            f'=SUMIF({P}!$T${pp_start_row}:$T${pp_end_row},"{key}",{P}!$W${pp_start_row}:$W${pp_end_row})',
            f'=SUMIF({P}!$T${pp_start_row}:$T${pp_end_row},"{key}",{P}!$X${pp_start_row}:$X${pp_end_row})',
            f"=IF(C{idx_m}>0,E{idx_m}/C{idx_m},0)",
            f'=SUMIF({P}!$T${pp_start_row}:$T${pp_end_row},"{key}",{P}!$Y${pp_start_row}:$Y${pp_end_row})',
            f'=SUMIF({P}!$T${pp_start_row}:$T${pp_end_row},"{key}",{P}!$Z${pp_start_row}:$Z${pp_end_row})',
            f'=SUMIF({P}!$T${pp_start_row}:$T${pp_end_row},"{key}",{P}!$AB${pp_start_row}:$AB${pp_end_row})',
        ]
        fmts = {2: "#,##0", 3: "#,##0", 4: "#,##0", 5: "#,##0.0", 6: "0.00%", 7: "#,##0", 8: "#,##0", 9: "#,##0"}
        for ci, v in enumerate(row_f, 1):
            c = ws_paint.cell(idx_m, ci, v)
            c.font = f_bold if ci == 1 else f_data
            c.border = border_cell
            c.alignment = al_left if ci == 1 else al_center
            if ci in fmts:
                c.number_format = fmts[ci]

    ws_paint.cell(7, 1, "TOTAL COATING PLAN")
    for ci, fmt in [(2, "#,##0"), (3, "#,##0"), (4, "#,##0"), (5, "#,##0.0"), (7, "#,##0"), (8, "#,##0"), (9, "#,##0")]:
        col_l = get_column_letter(ci)
        c = ws_paint.cell(7, ci, f"=SUM({col_l}5:{col_l}6)")
        c.number_format = fmt
    ws_paint.cell(7, 6, "=IF(C7>0,E7/C7,0)").number_format = "0.00%"
    for ci in range(1, 10):
        c = ws_paint.cell(7, ci)
        c.font, c.fill, c.border, c.alignment = f_hdr, fill_navy, border_header, al_center

    ws_paint.merge_cells("A9:I9")
    ws_paint["A9"] = "COATING IMPACT BY STRIP THICKNESS TIER (Why Fixed +5% Fails)"
    ws_paint["A9"].font, ws_paint["A9"].fill, ws_paint["A9"].alignment = f_hdr, fill_slate, al_left
    tier_hdrs = ["Thickness Tier", "Coils", "Entry Wt (kg)", "Area (m²)", "True Dry Paint (kg)", "True Coating %", "True EXIT (kg)", "Plan EXIT (kg)", "EXIT Var (True-Plan)"]
    for ci, h in enumerate(tier_hdrs, 1):
        c = ws_paint.cell(10, ci, h)
        c.font, c.fill, c.alignment, c.border = f_bold, fill_sub, al_center, border_cell

    tiers = [
        ("Thin Gauge (≤ 0.25 mm)", f'"<=0.25"', None),
        ("Medium Gauge (0.26 – 0.45 mm)", f'">0.25"', f'"<=0.45"'),
        ("Heavy Gauge (> 0.45 mm)", f'">0.45"', None),
    ]
    for idx_t, (tname, crit1, crit2) in enumerate(tiers, 11):
        thk_rng = f"{P}!$I${pp_start_row}:$I${pp_end_row}"
        if crit2 is None:
            cnt_f = f"=COUNTIF({thk_rng},{crit1})"
            sum_f = lambda col: f"=SUMIF({thk_rng},{crit1},{P}!${col}${pp_start_row}:${col}${pp_end_row})"
        else:
            cnt_f = f"=COUNTIFS({thk_rng},{crit1},{thk_rng},{crit2})"
            sum_f = lambda col: f"=SUMIFS({P}!${col}${pp_start_row}:${col}${pp_end_row},{thk_rng},{crit1},{thk_rng},{crit2})"
        t_vals = [tname, cnt_f, sum_f("M"), sum_f("W"), sum_f("X"), f"=IF(C{idx_t}>0,E{idx_t}/C{idx_t},0)", sum_f("Y"), sum_f("Z"), f"=G{idx_t}-H{idx_t}"]
        t_fmts = {2: "#,##0", 3: "#,##0", 4: "#,##0", 5: "#,##0.0", 6: "0.00%", 7: "#,##0", 8: "#,##0", 9: "+#,##0;-#,##0;0"}
        for ci, v in enumerate(t_vals, 1):
            c = ws_paint.cell(idx_t, ci, v)
            c.font = f_bold if ci in (1, 9) else f_data
            c.border = border_cell
            c.alignment = al_left if ci == 1 else al_center
            if ci in t_fmts:
                c.number_format = t_fmts[ci]

    ws_paint.merge_cells("A16:I16")
    ws_paint["A16"] = "TOP 15 COLORS BY REQUIRED WET PAINT CONSUMPTION (Warehouse Preparation)"
    ws_paint["A16"].font, ws_paint["A16"].fill, ws_paint["A16"].alignment = f_hdr, fill_slate, al_left
    clr_hdrs = ["Color Name", "Coils", "Entry Wt (kg)", "Area (m²)", "True Dry Paint (kg)", "Avg DFT (µm)", "True Wet Paint (kg)", "Plan Paint (kg)", "Paint Var (kg)"]
    for ci, h in enumerate(clr_hdrs, 1):
        c = ws_paint.cell(17, ci, h)
        c.font, c.fill, c.alignment, c.border = f_bold, fill_sub, al_center, border_cell

    color_totals = Counter()
    for rec in coils:
        color_totals[rec["color_name"]] += rec["wet_paint_kg"]
    top_colors = [cname for cname, _ in color_totals.most_common(15)]

    clr_rng = f"{P}!$E${pp_start_row}:$E${pp_end_row}"
    for idx_cl, cname in enumerate(top_colors, 18):
        c_escaped = cname.replace('"', '""')
        c_vals = [
            cname,
            f'=COUNTIF({clr_rng},"{c_escaped}")',
            f'=SUMIF({clr_rng},"{c_escaped}",{P}!$M${pp_start_row}:$M${pp_end_row})',
            f'=SUMIF({clr_rng},"{c_escaped}",{P}!$W${pp_start_row}:$W${pp_end_row})',
            f'=SUMIF({clr_rng},"{c_escaped}",{P}!$X${pp_start_row}:$X${pp_end_row})',
            f'=AVERAGEIF({clr_rng},"{c_escaped}",{P}!$U${pp_start_row}:$U${pp_end_row})',
            f'=SUMIF({clr_rng},"{c_escaped}",{P}!$AB${pp_start_row}:$AB${pp_end_row})',
            f'=SUMIF({clr_rng},"{c_escaped}",{P}!$AC${pp_start_row}:$AC${pp_end_row})',
            f"=G{idx_cl}-H{idx_cl}",
        ]
        c_fmts = {2: "#,##0", 3: "#,##0", 4: "#,##0", 5: "#,##0.0", 6: "0.0", 7: "#,##0.0", 8: "#,##0.0", 9: "+#,##0.0;-#,##0.0;0.0"}
        for ci, v in enumerate(c_vals, 1):
            c = ws_paint.cell(idx_cl, ci, v)
            c.font = f_bold if ci == 1 else f_data
            c.border = border_cell
            c.alignment = al_left if ci == 1 else al_center
            if idx_cl % 2 == 0:
                c.fill = fill_zebra
            if ci in c_fmts:
                c.number_format = c_fmts[ci]

    # ==========================================================================
    # FINISH TAB 1 (EXECUTIVE DASHBOARD): LIVE KPI TABLE + 2 NATIVE CHARTS
    # ==========================================================================
    S = "'Slitting Only Audit'"
    ws_dash.merge_cells("F6:L6")
    ws_dash["F6"] = "EXECUTIVE AUDIT KPI SUMMARY (Live Linked Formulas)"
    ws_dash["F6"].font, ws_dash["F6"].fill, ws_dash["F6"].alignment = f_hdr, fill_navy, al_left

    kpi_hdrs = ["Audit Domain / Metric", "Production Plan", "Slitting Only", "Combined / Notes"]
    ws_dash.merge_cells("F7:G7")
    ws_dash.merge_cells("J7:L7")
    for col_i, h in [(6, kpi_hdrs[0]), (8, kpi_hdrs[1]), (9, kpi_hdrs[2]), (10, kpi_hdrs[3])]:
        c = ws_dash.cell(7, col_i, h)
        c.font, c.fill, c.alignment, c.border = f_bold, fill_sub, al_center, border_cell
    for ci in range(6, 13):
        ws_dash.cell(7, ci).border = border_cell

    so_cnt_f = f"=COUNTA({S}!E{so_start_row}:E{so_end_row})" if slit_only else 0
    so_pass_f = f'=COUNTIF({S}!Z{so_start_row}:Z{so_end_row},"PASS")' if slit_only else 0
    so_warn_f = f'=COUNTIF({S}!Z{so_start_row}:Z{so_end_row},"WARNING")' if slit_only else 0
    so_crit_f = f'=COUNTIF({S}!Z{so_start_row}:Z{so_end_row},"CRITICAL")' if slit_only else 0
    so_wt_f = f"=SUM({S}!J{so_start_row}:J{so_end_row})" if slit_only else 0
    so_scrap_f = f"=AVERAGE({S}!O{so_start_row}:O{so_end_row})" if slit_only else 0

    kpi_rows = [
        ("Total Audited Coils", f"=COUNTA({P}!D{pp_start_row}:D{pp_end_row})", so_cnt_f, "=H8+I8", "#,##0", "#,##0"),
        ("Cleared — PASS", f'=COUNTIF({P}!AR{pp_start_row}:AR{pp_end_row},"PASS")', so_pass_f, "=H9+I9", "#,##0", "#,##0"),
        ("Review Required — WARNING", f'=COUNTIF({P}!AR{pp_start_row}:AR{pp_end_row},"WARNING")', so_warn_f, "=H10+I10", "#,##0", "#,##0"),
        ("Hold / Fix — CRITICAL", f'=COUNTIF({P}!AR{pp_start_row}:AR{pp_end_row},"CRITICAL")', so_crit_f, "=H11+I11", "#,##0", "#,##0"),
        ("Total Entry Weight (kg)", f"=SUM({P}!M{pp_start_row}:M{pp_end_row})", so_wt_f, "=H12+I12", "#,##0", "#,##0"),
        ("True Coated EXIT Weight (kg)", f"=SUM({P}!Y{pp_start_row}:Y{pp_end_row})", so_wt_f, "=H13+I13", "#,##0", "#,##0"),
        ("Planner EXIT Weight (kg)", f"=SUM({P}!Z{pp_start_row}:Z{pp_end_row})", so_wt_f, "=H14+I14", "#,##0", "#,##0"),
        ("Net Coating Weight Variance (kg)", f"=H13-H14", 0, "True Physics vs Fixed +5%", "+#,##0;-#,##0;0", "@"),
        ("Total Wet Paint Required (kg)", f"=SUM({P}!AB{pp_start_row}:AB{pp_end_row})", 0, "Based on 25/45 µm DFT", "#,##0", "@"),
        ("Average Scrap Trim %", f"=AVERAGE({P}!S{pp_start_row}:S{pp_end_row})", so_scrap_f, "Slitting Only extreme scrap!", "0.0%", "@"),
        ("Total Linear Production Length (m)", f"=SUM({P}!V{pp_start_row}:V{pp_end_row})", f"=SUM({S}!P{so_start_row}:P{so_end_row})" if slit_only else 0, "=H18+I18", "#,##0", "#,##0"),
        ("Misaligned Rows / CMR Trials", len(trials), so_shift_cnt, "4 CMR Trials | 36 Shifted Rows", "#,##0", "@"),
    ]
    for idx_k, (label, v_pp, v_so, v_comb, fmt1, fmt2) in enumerate(kpi_rows, 8):
        ws_dash.merge_cells(start_row=idx_k, start_column=6, end_row=idx_k, end_column=7)
        ws_dash.merge_cells(start_row=idx_k, start_column=10, end_row=idx_k, end_column=12)
        c_l = ws_dash.cell(idx_k, 6, label)
        c_p = ws_dash.cell(idx_k, 8, v_pp)
        c_s = ws_dash.cell(idx_k, 9, v_so)
        c_c = ws_dash.cell(idx_k, 10, v_comb)
        c_l.font, c_l.alignment = f_bold, al_left
        c_p.font, c_p.alignment, c_p.number_format = f_bold, al_center, fmt1
        c_s.font, c_s.alignment, c_s.number_format = f_data, al_center, fmt1
        c_c.font, c_c.alignment = f_bold, al_center
        if fmt2 != "@":
            c_c.number_format = fmt2
        row_fill = fill_green if idx_k == 9 else (fill_amber if idx_k == 10 else (fill_red if idx_k == 11 else (fill_zebra if idx_k % 2 == 0 else None)))
        for ci in range(6, 13):
            ws_dash.cell(idx_k, ci).border = border_cell
            if row_fill:
                ws_dash.cell(idx_k, ci).fill = row_fill

    # Chart 1: Audit Status Distribution
    chart1 = BarChart()
    chart1.type = "col"
    chart1.style = 10
    chart1.title = "Audit Status Breakdown (Coils)"
    chart1.y_axis.title = "Number of Coils"
    cats1 = Reference(ws_dash, min_col=6, min_row=9, max_row=11)
    data1_clean = Reference(ws_dash, min_col=8, max_col=9, min_row=9, max_row=11)
    chart1.add_data(data1_clean, titles_from_data=False)
    chart1.series[0].title = openpyxl.chart.series.SeriesLabel(v="Production Plan")
    chart1.series[1].title = openpyxl.chart.series.SeriesLabel(v="Slitting Only")
    chart1.set_categories(cats1)
    chart1.width = 16
    chart1.height = 9
    ws_dash.add_chart(chart1, "A22")

    # Chart 2: True Coated EXIT Weight vs Planner EXIT Weight by Thickness Tier
    chart2 = BarChart()
    chart2.type = "col"
    chart2.style = 11
    chart2.title = "True EXIT Weight vs Planner Fixed +5% (by Gauge Tier)"
    chart2.y_axis.title = "Weight (kg)"
    data2 = Reference(ws_paint, min_col=7, max_col=8, min_row=10, max_row=13)
    cats2 = Reference(ws_paint, min_col=1, min_row=11, max_row=13)
    chart2.add_data(data2, titles_from_data=True)
    chart2.set_categories(cats2)
    chart2.width = 18
    chart2.height = 9
    ws_dash.add_chart(chart2, "G22")

    for s in [ws_dash, ws_crit, ws_pp, ws_so, ws_paint]:
        auto_fit(s)
    ws_dash.column_dimensions["A"].width = 30
    ws_dash.column_dimensions["B"].width = 13
    ws_dash.column_dimensions["C"].width = 10
    ws_dash.column_dimensions["D"].width = 30
    ws_dash.column_dimensions["E"].width = 3
    ws_dash.column_dimensions["F"].width = 20
    ws_dash.column_dimensions["G"].width = 18
    ws_dash.column_dimensions["H"].width = 16
    ws_dash.column_dimensions["I"].width = 16
    ws_crit.column_dimensions["H"].width = 58
    ws_crit.column_dimensions["I"].width = 48
    ws_pp.column_dimensions["AS"].width = 55
    ws_so.column_dimensions["AA"].width = 48

    for s in [ws_dash, ws_crit, ws_pp, ws_so, ws_paint]:
        s.page_setup.orientation = s.ORIENTATION_LANDSCAPE
        s.page_setup.paperSize = s.PAPERSIZE_A4
        s.sheet_properties.pageSetUpPr.fitToPage = True
        s.page_setup.fitToWidth = 1
        s.page_setup.fitToHeight = 0

    return wb


def run_cli_audit(input_path, output_path, params=DEFAULT_PARAMS):
    wb_v = openpyxl.load_workbook(input_path, data_only=True)
    wb_f = openpyxl.load_workbook(input_path, data_only=False)
    coils, trials = parse_production_plan(wb_v, wb_f, params)
    slit_only = parse_slitting_only(wb_v, params)
    out_wb = generate_audit_excel(coils, trials, slit_only, params, source_filename=input_path)
    out_wb.save(output_path)
    return coils, trials, slit_only


# ==============================================================================
# 4. INTERACTIVE STREAMLIT DASHBOARD UI (When launched with `streamlit run`)
# ==============================================================================
def run_streamlit_app():
    import streamlit as st

    st.set_page_config(page_title="Orbit Plan Engineering Auditor", layout="wide", page_icon="🛡️")

    st.markdown("""
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap');
        html, body, [class*="css"] { font-family: 'Cairo', sans-serif !important; }
        .hero-box {
            background: linear-gradient(135deg, #0f172a 0%, #1e293b 60%, #0f172a 100%);
            border: 1px solid rgba(56,189,248,0.3); border-left: 6px solid #38bdf8;
            border-radius: 14px; padding: 20px 26px; margin-bottom: 20px;
        }
        .hero-box h1 { color: #f8fafc; margin: 0; font-size: 1.6rem; font-weight: 800; }
        .hero-box p { color: #94a3b8; margin: 4px 0 0 0; font-size: 0.92rem; }
        [data-testid="stMetric"] {
            background: rgba(30, 41, 59, 0.78); border: 1px solid rgba(148,163,184,0.2);
            border-top: 3px solid #38bdf8; border-radius: 12px; padding: 14px 16px;
        }
        </style>
    """, unsafe_allow_html=True)

    st.markdown("""
        <div class="hero-box">
            <h1>🛡️ نظام أوربيت للتدقيق الهندسي لخطط الإنتاج والتشريح (Orbit Plan Auditor)</h1>
            <p>تحقق آلي فوري من التريم والسكراب، الطول الفعلي قبل/بعد الطلاء (Single 25µm / Double 45µm)، كمية الدهان، وأقطار OD للنقشات (Plain / Diamond / Stucco) مع تصدير ملف إكسل إداري معتمد.</p>
        </div>
    """, unsafe_allow_html=True)

    # Sidebar Calibration Controls
    st.sidebar.header("⚙️ ثوابت المعايرة الهندسية")
    params = dict(DEFAULT_PARAMS)
    params["dft_single_um"] = st.sidebar.number_input("سماكة الطلاء — طبقة واحدة Single (µm)", 10.0, 40.0, 25.0, 1.0)
    params["dft_double_um"] = st.sidebar.number_input("سماكة الطلاء — طبقتان Double (µm)", 25.0, 80.0, 45.0, 1.0)
    params["rho_dry_paint"] = st.sidebar.number_input("كثافة طبقة الطلاء الجافة (g/cm³)", 1.00, 2.00, 1.40, 0.05)
    params["rho_wet_paint"] = st.sidebar.number_input("كثافة الدهان السائل (g/cm³)", 1.00, 1.80, 1.30, 0.05)
    params["volume_solids"] = st.sidebar.slider("نسبة المواد الصلبة بالدهان (Volume Solids %)", 35, 65, 48) / 100.0
    st.sidebar.divider()
    st.sidebar.subheader("📏 معاملات الرص لحساب القطر (OD)")
    params["pf_plain_coated"] = st.sidebar.slider("Plain — سادة مطلي (%)", 88.0, 99.0, 95.5, 0.5) / 100.0
    params["pf_diamond"] = st.sidebar.slider("Diamond — نقشة دايموند (%)", 75.0, 92.0, 84.0, 0.5) / 100.0
    params["pf_stucco"] = st.sidebar.slider("Stucco — نقشة ستوكو (%)", 65.0, 85.0, 73.0, 0.5) / 100.0
    params["max_normal_trim_mm"] = st.sidebar.number_input("حد التريم الطبيعي الأقصى (mm)", 20.0, 150.0, 60.0, 5.0)

    uploaded = st.file_uploader("📂 ارفع ملف خطة الإنتاج من مدير التخطيط (.xlsx)", type=["xlsx"])
    if not uploaded:
        st.info("⬆️ قم برفع ملف Excel للخطة لبدء الفحص الهندسي الكامل وتوليد تقرير الاعتماد الإداري.")
        return

    file_bytes = uploaded.read()
    wb_v = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    wb_f = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=False)

    coils, trials = parse_production_plan(wb_v, wb_f, params)
    slit_only = parse_slitting_only(wb_v, params)

    df_pp = pd.DataFrame(coils)
    df_so = pd.DataFrame(slit_only)

    # Top KPI Strip
    crit_pp = int((df_pp["severity"] == "CRITICAL").sum()) if not df_pp.empty else 0
    warn_pp = int((df_pp["severity"] == "WARNING").sum()) if not df_pp.empty else 0
    crit_so = int((df_so["severity"] == "CRITICAL").sum()) if not df_so.empty else 0
    shift_so = int(df_so["shifted"].sum()) if not df_so.empty else 0

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("إجمالي الكويلات المدققة", f"{len(df_pp) + len(df_so):,}", f"{len(df_pp)} طلاء + {len(df_so)} تشريح")
    k2.metric("أخطاء حرجة (CRITICAL)", f"{crit_pp + crit_so}", f"{crit_pp} طلاء | {crit_so} تشريح")
    k3.metric("تحذيرات للمراجعة (WARNING)", f"{warn_pp}", f"+ {shift_so} صف منزاح بالتشريح")
    k4.metric("الدهان السائل المطلوب (kg)", f"{df_pp['wet_paint_kg'].sum():,.0f} kg" if not df_pp.empty else "0")
    k5.metric("فرق وزن الطلاء عن الخطة", f"{(df_pp['true_exit_kg'].sum() - df_pp['exit_plan'].sum()):+,.0f} kg" if not df_pp.empty else "0")

    # One-click Executive Excel Export
    out_wb = generate_audit_excel(coils, trials, slit_only, params, source_filename=uploaded.name)
    buf = io.BytesIO()
    out_wb.save(buf)
    buf.seek(0)
    out_name = f"Orbit_Audit_Report_{uploaded.name}"
    st.download_button(
        label="📥 تحميل ملف الإكسل الإداري المعتمد (5 أوراق + معادلات حية + رسوم بيانية)",
        data=buf,
        file_name=out_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    t1, t2, t3, t4 = st.tabs([
        "🚨 سجل الأخطاء الحرجة",
        "🎨 تدقيق خطة الطلاء والتشريح",
        "🔪 تدقيق ورقة التشريح فقط",
        "🧪 ملخص الطلاء والأقطار (OD)"
    ])

    with t1:
        if not df_pp.empty:
            exc_pp = df_pp[df_pp["severity"] != "PASS"][["row", "so", "customer", "man", "thk", "wid", "total_trim", "coat_mode", "severity", "issues"]]
            st.subheader(f"مخالفات ورقة Production plan ({len(exc_pp)} كويل)")
            st.dataframe(exc_pp, use_container_width=True)
        if not df_so.empty:
            exc_so = df_so[df_so["severity"] != "PASS"][["row", "layout_status", "so", "customer", "man", "wid", "total_trim", "scrap_pct", "severity", "issues"]]
            st.subheader(f"مخالفات ورقة Slitting only ({len(exc_so)} كويل)")
            st.dataframe(exc_so, use_container_width=True)

    with t2:
        sev_filter = st.multiselect("تصفية حسب الحالة:", ["CRITICAL", "WARNING", "PASS"], default=["CRITICAL", "WARNING", "PASS"])
        view_pp = df_pp[df_pp["severity"].isin(sev_filter)] if not df_pp.empty else df_pp
        st.dataframe(view_pp[[
            "row", "so", "customer", "man", "color_name", "thk", "wid", "entry", "coat_mode", "dft_um",
            "total_trim", "true_len_m", "dry_paint_kg", "true_exit_kg", "exit_plan", "wet_paint_kg",
            "od1_plan", "od_plain_cm", "od_diamond_cm", "od_stucco_cm", "severity", "issues"
        ]], use_container_width=True)

    with t3:
        if not df_so.empty:
            st.dataframe(df_so[[
                "row", "layout_status", "so", "customer", "man", "thk", "wid", "entry", "slit_plan",
                "total_trim", "scrap_pct", "true_len_m", "od1_plan", "od_plain_cm", "od_diamond_cm", "od_stucco_cm", "severity", "issues"
            ]], use_container_width=True)

    with t4:
        if not df_pp.empty:
            summary = df_pp.groupby("coat_mode").agg(
                coils=("man", "count"),
                entry_kg=("entry", "sum"),
                area_m2=("surface_area_m2", "sum"),
                dry_paint_kg=("dry_paint_kg", "sum"),
                true_exit_kg=("true_exit_kg", "sum"),
                plan_exit_kg=("exit_plan", "sum"),
                wet_paint_kg=("wet_paint_kg", "sum"),
            ).reset_index()
            st.dataframe(summary, use_container_width=True)


if __name__ == "__main__":
    # Detect whether invoked via `streamlit run` or CLI
    try:
        from streamlit.runtime.scriptrunner import get_script_run_ctx
        in_streamlit = get_script_run_ctx() is not None
    except Exception:
        in_streamlit = False

    if in_streamlit:
        run_streamlit_app()
    else:
        in_file = sys.argv[1] if len(sys.argv) > 1 else "Production Plan 28-6-2026 modified.xlsx"
        out_file = sys.argv[2] if len(sys.argv) > 2 else "Orbit_Production_Plan_Audit_28-6-2026.xlsx"
        coils, trials, slit_only = run_cli_audit(in_file, out_file)
        print(f"Generated {out_file} | Production Plan coils={len(coils)}, Trials={len(trials)}, Slitting Only={len(slit_only)}")
