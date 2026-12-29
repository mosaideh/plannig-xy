"""
Orbit Aluminum Industries — Production Plan Engineering Auditor (V3.0)
----------------------------------------------------------------------
Visual Old-vs-New Color-Coded Audit Engine + Interactive Streamlit App.
V3 Key Engineering Upgrade:
  - Accurate Single vs. Double Coat detection directly from `Color Code` structure:
      * Single Coat (25 µm): Single-part code with NO "/" (e.g., PL1257944)
      * Double Coat (45 µm): Two-part code separated by "/" (e.g., PL1207990/PL1207990)
  - Live Excel formula detects Single/Double automatically from the Color Code column
  - Cross-checks Column F vs Column T Color Code consistency (flags copy/paste errors)
  - Distinct color coding for OLD (Planner) vs NEW (Engineering Audit) columns
  - Explicit MATCH / MINOR DIFF / MISMATCH / PROFILE MATCH formula checks per coil
  - 2-Tier grouped super-headers + Color Legend bar + Detailed Arabic Explanations

Run interactively via:
    streamlit run orbit_plan_auditor_v3.py
Or run via CLI:
    python orbit_plan_auditor_v3.py "Production Plan 28-6-2026 modified.xlsx" "Orbit_Production_Plan_Audit_28-6-2026-v3.xlsx"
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
    "dft_single_um": 25.0,        # Single coat total DFT (microns) — single-part code (no "/")
    "dft_double_um": 45.0,        # Double coat total DFT (microns) — two-part code ("A/B")
    "rho_dry_paint": 1.40,        # Cured dry paint film density (g/cm³)
    "rho_wet_paint": 1.30,        # Liquid wet paint density (g/cm³)
    "volume_solids": 0.48,        # Paint Volume Solids fraction (48%)
    "rho_3105": 2.720,            # Alloy 3105 density (g/cm³)
    "rho_3005_3003": 2.730,       # Alloy 3003 / 3005 density (g/cm³)
    "rho_1050_8011": 2.710,       # Alloy 1050 / 1100 / 8011 density (g/cm³)
    "rho_5052": 2.680,            # Alloy 5052 density (g/cm³)
    "pf_plain_coated": 0.955,     # Packing factor: Plain coated strip
    "pf_plain_mill": 0.915,       # Calibrated Packing factor: Plain mill finish / Slitting Only (actual floor data)
    "pf_diamond": 0.770,          # Calibrated Packing factor: Diamond embossed (ID_eff = ID + 24 mm)
    "pf_stucco": 0.730,           # Packing factor: Stucco embossed (~+14-20 cm OD)
    "spool_id_add_mm": 24.0,      # Spool wall 12 mm/side -> +24 mm diameter (406->430, 508->532) if Spool = YES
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


def detect_coat_mode_from_code(color_code_str):
    """
    Engineering Rule:
      - Two-part color code separated by '/' (e.g., PL1207990/PL1207990 or PL1501210 / PL1109176) -> 'double' (45 µm)
      - Single-part color code without '/' (e.g., PL1257944) -> 'single' (25 µm)
    """
    raw = str(color_code_str or "").strip()
    if "/" in raw:
        parts = [p.strip() for p in raw.split("/") if p.strip() and p.strip() != "~"]
        if len(parts) >= 2:
            return "double"
    return "single"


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
    """Parses 'Production plan' sheet using Color Code '/' rule for Single (25µm) vs Double (45µm)."""
    sheet_name = None
    for name in wb_val.sheetnames:
        if "production" in name.lower():
            sheet_name = name
            break
    if not sheet_name:
        sheet_name = wb_val.sheetnames[0]

    ws = wb_val[sheet_name]
    ws_f = wb_form[sheet_name]

    header_row = 4
    for r in range(1, 15):
        row_txt = " ".join(str(ws.cell(r, c).value or "") for c in range(1, 20)).lower()
        if "sales order" in row_txt and "customer" in row_txt:
            header_row = r
            break

    coils = []
    trials = []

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

        code_f = str(ws.cell(r, 6).value or "").strip()
        code_t = str(ws.cell(r, 20).value or "").strip()
        code_mismatch_ft = bool(code_f and code_t and code_f != code_t)
        color_code = code_f if code_f else code_t

        # ACCURATE V3 RULE: Detect Single (25µm) vs Double (45µm) directly from Color Code structure
        coat_mode = detect_coat_mode_from_code(color_code)
        dft_um = params["dft_double_um"] if coat_mode == "double" else params["dft_single_um"]

        cc_raw = str(ws.cell(r, 7).value or "").strip()
        coil_wt = _safe_float(ws.cell(r, 10).value, entry)
        bal = _safe_float(ws.cell(r, 16).value, 0.0)
        exit_plan = _safe_float(ws.cell(r, 19).value, entry)
        req_paint_plan = _safe_float(ws.cell(r, 21).value, 0.0)
        dft_plan = _safe_float(ws.cell(r, 22).value, 17.0)
        seg = int(_safe_float(ws.cell(r, 23).value, 1) or 1)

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

        abn_trim_plan = _safe_float(ws.cell(r, 54).value, 0.0)
        id_mm = _safe_float(ws.cell(r, 53).value, 508.0)
        spool = str(ws.cell(r, 52).value or "NO").strip().upper()
        if spool not in ("YES", "NO"):
            spool = "NO"

        slit_min = _safe_float(ws.cell(r, 46).value)
        slit_max = _safe_float(ws.cell(r, 47).value)
        plan_len = _safe_float(ws.cell(r, 59).value, 0.0)
        alloy = str(ws.cell(r, 12).value or "3105").strip()
        rho = get_alloy_density(alloy, params)

        # Engineering Physics Calculations
        true_len_m = (entry * 1000.0) / (thk * wid * rho)
        surface_area_m2 = true_len_m * (wid / 1000.0)
        dry_paint_kg = (surface_area_m2 * dft_um * params["rho_dry_paint"]) / 1000.0
        true_exit_kg = entry + dry_paint_kg
        wet_paint_kg = (surface_area_m2 * (dft_um / params["volume_solids"]) * params["rho_wet_paint"]) / 1000.0

        sz1 = slit_groups[0]["size"] if slit_groups else 0.0
        w1_plan = slit_groups[0]["w_plan"] if slit_groups and slit_groups[0]["w_plan"] is not None else 0.0
        od1_plan = slit_groups[0]["od_plan"] if slit_groups and slit_groups[0]["od_plan"] is not None else 0.0
        true_w1_kg = (true_exit_kg * (sz1 / wid)) / seg if (sz1 > 0 and seg > 0) else 0.0

        id_eff = id_mm + (params["spool_id_add_mm"] if spool == "YES" else 0.0)
        t_eff_mm = thk + (dft_um / 1000.0)
        seg_len_m = true_len_m / seg if seg > 0 else true_len_m

        od_plain_cm = math.sqrt(id_eff**2 + (4.0 * seg_len_m * 1000.0 * t_eff_mm) / (math.pi * params["pf_plain_coated"])) / 10.0
        od_diamond_cm = math.sqrt(id_eff**2 + (4.0 * seg_len_m * 1000.0 * t_eff_mm) / (math.pi * params["pf_diamond"])) / 10.0
        od_stucco_cm = math.sqrt(id_eff**2 + (4.0 * seg_len_m * 1000.0 * t_eff_mm) / (math.pi * params["pf_stucco"])) / 10.0

        # Audit Classification & Clear Explanations
        issues = []
        severity = "PASS"

        def add_issue(sev, msg):
            nonlocal severity
            issues.append(msg)
            if sev == "CRITICAL":
                severity = "CRITICAL"
            elif sev == "WARNING" and severity == "PASS":
                severity = "WARNING"

        # 1. Balance / Entry reconciliation
        if abs((coil_wt - bal) - entry) > 1.5:
            if entry > coil_wt + 1.0:
                add_issue("CRITICAL", f"خطأ وزن حرج: وزن الدخول بالخطة ({entry:.0f} كغ) أكبر من وزن الكويل الفعلي ({coil_wt:.0f} كغ) بفارق +{entry-coil_wt:.0f} كغ")
            else:
                add_issue("CRITICAL", f"عدم تطابق الرصيد: وزن الكويل ({coil_wt:.0f} كغ) - الرصيد ({bal:.0f} كغ) لا يساوي وزن الدخول ({entry:.0f} كغ)")

        # 2. Color code consistency (Col F vs Col T)
        if code_mismatch_ft:
            add_issue("CRITICAL", f"تعارض كود اللون في نفس الصف: العمود F='{code_f}' بينما العمود T='{code_t}' — يرجى التأكد من اللون الصحيح قبل الطلاء")

        # 3. Trim & Scrap Check
        if not slit_groups:
            add_issue("CRITICAL", "لا توجد مقاسات شرحات محددة لهذا الكويل")
        elif total_trim < 0:
            add_issue("CRITICAL", f"تريم سالب مستحيل ({total_trim:.1f} مم): مجموع الشرحات ({slit_sum:.1f} مم) يتجاوز عرض الكويل ({wid:.1f} مم)")
        elif total_trim < params["min_trim_mm"]:
            add_issue("CRITICAL", f"تريم غير كافٍ ({total_trim:.1f} مم < الحد الأدنى {params['min_trim_mm']:.0f} مم)")
        elif total_trim > params["max_normal_trim_mm"] or (total_trim / wid) > params["high_scrap_pct"]:
            add_issue("WARNING", f"هالك سكراب مرتفع: التريم الكلي {total_trim:.1f} مم ({total_trim/wid*100:.1f}% من عرض الكويل)")

        if abs(abn_trim_plan - true_abn_trim) > 1.5:
            add_issue("CRITICAL", f"خطأ في عمود التريم غير الطبيعي: مسجل بالخطة {abn_trim_plan:.1f} مم بينما المحسوب الفعلي {true_abn_trim:.1f} مم")

        # 4. Corrupt or missing OD
        for g in slit_groups:
            op = g["od_plan"]
            if op is None or op <= 0:
                add_issue("WARNING", f"قيمة القطر OD{g['group']} مفقودة بالخطة القديمة — المحسوب الجديد للسادة {od_plain_cm:.1f} سم (دايموند {od_diamond_cm:.1f} سم)")
            elif op > 250 or op < 40:
                add_issue("CRITICAL", f"معادلة قطر تالفة في OD{g['group']}: القيمة القديمة {op:g} (صيغة خاطئة: {g['od_form']}) — القطر الصحيح للسادة {od_plain_cm:.1f} سم")

        # 5. SLIT MIN / SLIT MAX
        if slit_min is not None and slit_max is not None:
            for g in slit_groups:
                w_chk = g["w_plan"]
                if w_chk is not None and w_chk > 0:
                    if w_chk < slit_min * 0.99:
                        add_issue("CRITICAL", f"وزن الشرحة W{g['group']} ({w_chk:.1f} كغ) أقل من الحد الأدنى للعميل SLIT MIN ({slit_min:.0f} كغ)")
                    elif w_chk > slit_max * 1.01:
                        add_issue("CRITICAL", f"وزن الشرحة W{g['group']} ({w_chk:.1f} كغ) يتجاوز الحد الأقصى للعميل SLIT MAX ({slit_max:.0f} كغ)")

        # 6. Missing coating weight in EXIT QTY
        if exit_plan <= entry + 0.5:
            add_issue("CRITICAL", f"نسيان وزن الطلاء في EXIT QTY: القديم {exit_plan:.0f} كغ = وزن الدخول، بينما الوزن الحقيقي بعد الطلاء ({dft_um:.0f}µm) هو {true_exit_kg:.0f} كغ")

        # 7. OD Profile Match
        od_profile_match = "MISSING ⚠"
        if od1_plan > 0:
            if od1_plan < 40 or od1_plan > 250:
                od_profile_match = "CORRUPT ✗"
            elif abs(od1_plan - od_plain_cm) <= 3.5:
                od_profile_match = "MATCH PLAIN ✓"
            elif abs(od1_plan - od_diamond_cm) <= 3.5:
                od_profile_match = "MATCH DIAMOND ✓"
            elif abs(od1_plan - od_stucco_cm) <= 4.0:
                od_profile_match = "MATCH STUCCO ✓"
            else:
                od_profile_match = "MISMATCH ✗"

        if od1_plan >= 40 and od1_plan <= 250:
            od_diff = od_plain_cm - od1_plan
            if abs(od_diff) >= 6.0:
                add_issue("WARNING", f"فرق قطر مؤثر على الطبليات: القديم {od1_plan:.1f} سم مقابل الجديد {od_plain_cm:.1f} سم للسادة ({od_diff:+.1f} سم)")

        # Build rich narrative for EVERY row
        exit_pct_true = (dry_paint_kg / entry * 100.0) if entry > 0 else 0.0
        exit_diff = true_exit_kg - exit_plan
        mode_ar = "دبل كوت 45µm (كود بقسمين /)" if coat_mode == "double" else "سنقل كوت 25µm (كود مفرد)"
        if issues:
            explanation = " ◄ ".join(issues)
        else:
            od_note = f"القطر OD متطابق مع السادة ({od1_plan:.1f} ≈ {od_plain_cm:.1f} سم)" if od_profile_match == "MATCH PLAIN ✓" else f"فرق القطر عن السادة {od_plain_cm - od1_plan:+.1f} سم"
            explanation = f"✔ سليم للتشغيل: {mode_ar} يضيف +{exit_pct_true:.1f}% (فارق {exit_diff:+.0f} كغ عن +5%) | التريم طبيعي ({total_trim:.1f} مم) | {od_note}"

        coils.append({
            "row": r,
            "availability": str(ws.cell(r, 2).value or ""),
            "so": str(so or ""),
            "customer": str(cust or ""),
            "man": str(man or ""),
            "color_code": color_code,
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
            "abn_trim_plan": abn_trim_plan,
            "sz1": sz1,
            "w1_plan": w1_plan,
            "true_w1_kg": true_w1_kg,
            "slit_min": slit_min,
            "slit_max": slit_max,
            "id_mm": id_mm,
            "spool": spool,
            "id_eff": id_eff,
            "plan_len": plan_len,
            "true_len_m": true_len_m,
            "surface_area_m2": surface_area_m2,
            "dry_paint_kg": dry_paint_kg,
            "true_exit_kg": true_exit_kg,
            "wet_paint_kg": wet_paint_kg,
            "od1_plan": od1_plan,
            "od_plain_cm": od_plain_cm,
            "od_diamond_cm": od_diamond_cm,
            "od_stucco_cm": od_stucco_cm,
            "od_profile_match": od_profile_match,
            "severity": severity,
            "issues": explanation,
            "raw_issues": " | ".join(issues) if issues else "OK",
        })

    return coils, trials


def parse_slitting_only(wb_val, params=DEFAULT_PARAMS):
    """Parses 'Slitting only' sheet, detecting column shifts and generating clear explanations."""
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
            layout_status = "MATCH ✓ (Aligned)"
            shifted = False

        elif x1 == 12:
            so, cust, man = row_vals[0], row_vals[1], row_vals[2]
            wt = _safe_float(row_vals[7])
            alloy = str(row_vals[9] or "3003").strip()
            thk = _safe_float(row_vals[10])
            wid = _safe_float(row_vals[12])
            entry = _safe_float(row_vals[15], wt)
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
            layout_status = "SHIFTED +5 Cols ⚠"
            shifted = True

        elif x1 == 14:
            so, cust, man = row_vals[2], row_vals[3], row_vals[4]
            wt = _safe_float(row_vals[9])
            alloy = str(row_vals[11] or "3105").strip()
            thk = _safe_float(row_vals[12])
            wid = _safe_float(row_vals[14])
            entry = _safe_float(row_vals[17], wt)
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
            layout_status = "SHIFTED +7 Cols ⚠"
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
            issues.append(f"خلل تنسيق: الصف منزاح ({layout_status}) وتم تصحيحه آلياً هنا")
            severity = "WARNING"
        if total_trim < params["min_trim_mm"]:
            issues.append(f"تريم غير كافٍ ({total_trim:.1f} مم < 6 مم)")
            severity = "CRITICAL"
        elif scrap_pct > 0.15:
            issues.append(f"هالك سكراب حرج جداً: {total_trim:.1f} مم ({scrap_pct*100:.1f}% من عرض الكويل) — يوصى بتبديل الكويل الأم أو أخذ موافقة الإدارة")
            severity = "CRITICAL"
        elif total_trim > params["max_normal_trim_mm"] or scrap_pct > params["high_scrap_pct"]:
            issues.append(f"تريم مرتفع: {total_trim:.1f} مم ({scrap_pct*100:.1f}%)")
            if severity == "PASS":
                severity = "WARNING"

        explanation = " ◄ ".join(issues) if issues else f"✔ سليم للتشريح: الأعمدة محاذية والتريم مقبول ({total_trim:.1f} مم) | القطر يطابق السادة ({od1_plan:.1f} ≈ {od_plain:.1f} سم)"

        records.append({
            "row": r, "so": str(so or ""), "customer": str(cust or ""), "man": str(man or ""),
            "alloy": alloy, "rho": rho, "thk": thk, "wid": wid, "entry": entry, "seg": seg,
            "slit_plan": slit_plan_str, "slit_sum": slit_sum, "total_trim": total_trim,
            "scrap_pct": scrap_pct, "sz1": sz1, "w1_plan": w1_plan, "true_w1": true_w1,
            "id_mm": id_mm, "spool": spool, "id_eff": id_eff, "true_len_m": true_len_m,
            "od1_plan": od1_plan, "od_plain_cm": od_plain, "od_diamond_cm": od_diam, "od_stucco_cm": od_stuc,
            "layout_status": layout_status, "shifted": shifted,
            "severity": severity, "issues": explanation
        })

    return records


# ==============================================================================
# 3. V3 VISUAL MANAGEMENT-GRADE EXCEL WORKBOOK GENERATOR
# ==============================================================================
def generate_audit_excel_v3(coils, trials, slit_only, params=DEFAULT_PARAMS, source_filename="Production Plan"):
    """
    Generates V3 5-tab Excel workbook with:
      - Automatic Color-Code based Single (25µm) vs Double (45µm) live Excel formulas
      - Color-coded OLD (Planner) vs NEW (Engineering) columns
      - Live formula MATCH / MINOR DIFF / MISMATCH / EMBOSSING MATCH columns
      - 2-tier grouped super-headers + Color Legend bar + Rich Arabic Explanations
    """
    wb = openpyxl.Workbook()

    NAVY = "0F2942"
    SLATE = "1E3A5F"
    OLD_HDR_BG, OLD_CELL_BG, OLD_CELL_FG = "475569", "F1F5F9", "334155"
    NEW_HDR_BG, NEW_CELL_BG, NEW_CELL_FG = "0369A1", "E0F2FE", "0C4A6E"
    CHK_HDR_BG = "115E59"
    GRP_ID, GRP_TRIM, GRP_LEN, GRP_COAT, GRP_W1, GRP_OD, GRP_DEC = (
        "0F2942", "1E3A5F", "312E81", "075985", "334155", "115E59", "1E293B"
    )
    GREEN_BG, GREEN_FG = "DCFCE7", "166534"
    AMBER_BG, AMBER_FG = "FEF3C7", "92400E"
    RED_BG, RED_FG = "FEE2E2", "991B1B"
    TEAL_BG, TEAL_FG = "CCFBF1", "115E59"
    PURP_BG, PURP_FG = "EDE9FE", "5B21B6"
    INPUT_BG, INPUT_FG = "DBEAFE", "1D4ED8"
    SUBHEADER, ZEBRA = "E2E8F0", "F8FAFC"

    thin_side = Side(style="thin", color="CBD5E1")
    med_navy = Side(style="medium", color=NAVY)
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_header = Border(left=thin_side, right=thin_side, top=med_navy, bottom=med_navy)

    f_title = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    f_sub = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
    f_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    f_grp = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    f_data = Font(name="Calibri", size=10, color="0F172A")
    f_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")
    f_old = Font(name="Calibri", size=10, color=OLD_CELL_FG)
    f_new = Font(name="Calibri", size=10, bold=True, color=NEW_CELL_FG)
    f_input = Font(name="Calibri", size=10, bold=True, color=INPUT_FG)

    fill_navy = PatternFill("solid", fgColor=NAVY)
    fill_slate = PatternFill("solid", fgColor=SLATE)
    fill_old_hdr = PatternFill("solid", fgColor=OLD_HDR_BG)
    fill_old_cell = PatternFill("solid", fgColor=OLD_CELL_BG)
    fill_new_hdr = PatternFill("solid", fgColor=NEW_HDR_BG)
    fill_new_cell = PatternFill("solid", fgColor=NEW_CELL_BG)
    fill_chk_hdr = PatternFill("solid", fgColor=CHK_HDR_BG)
    fill_sub = PatternFill("solid", fgColor=SUBHEADER)
    fill_zebra = PatternFill("solid", fgColor=ZEBRA)
    fill_input = PatternFill("solid", fgColor=INPUT_BG)
    fill_green = PatternFill("solid", fgColor=GREEN_BG)
    fill_amber = PatternFill("solid", fgColor=AMBER_BG)
    fill_red = PatternFill("solid", fgColor=RED_BG)
    fill_teal = PatternFill("solid", fgColor=TEAL_BG)
    fill_purp = PatternFill("solid", fgColor=PURP_BG)

    al_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    al_left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    def style_banner(ws, max_col, title, subtitle):
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
        c1 = ws.cell(1, 1, title)
        c2 = ws.cell(2, 1, subtitle)
        c1.font, c1.fill, c1.alignment = f_title, fill_navy, Alignment(horizontal="left", vertical="center", indent=1)
        c2.font, c2.fill, c2.alignment = f_sub, fill_slate, Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 30
        ws.row_dimensions[2].height = 20

    def add_color_legend_row(ws, row_idx, blocks):
        ws.row_dimensions[row_idx].height = 24
        for (c1, c2, text, fill_obj, font_color) in blocks:
            if c2 > c1:
                ws.merge_cells(start_row=row_idx, start_column=c1, end_row=row_idx, end_column=c2)
            cell = ws.cell(row_idx, c1, text)
            cell.fill = fill_obj
            cell.font = Font(name="Calibri", size=9, bold=True, color=font_color)
            cell.alignment = al_center
            for cc in range(c1, c2 + 1):
                ws.cell(row_idx, cc).border = border_cell

    def apply_match_cf(ws, col_letter, start_r, end_r):
        rng = f"{col_letter}{start_r}:{col_letter}{end_r}"
        for val, fl, fg in [
            ('"MATCH ✓"', fill_green, GREEN_FG),
            ('"MATCH PLAIN ✓"', fill_green, GREEN_FG),
            ('"PASS"', fill_green, GREEN_FG),
            ('"single"', fill_sub, "334155"),
            ('"double"', fill_purp, PURP_FG),
            ('"MATCH DIAMOND ✓"', fill_teal, TEAL_FG),
            ('"MATCH STUCCO ✓"', fill_purp, PURP_FG),
            ('"MINOR DIFF ~"', fill_amber, AMBER_FG),
            ('"MISSING ⚠"', fill_amber, AMBER_FG),
            ('"WARNING"', fill_amber, AMBER_FG),
            ('"MISMATCH ✗"', fill_red, RED_FG),
            ('"CORRUPT ✗"', fill_red, RED_FG),
            ('"CRITICAL"', fill_red, RED_FG),
        ]:
            ws.conditional_formatting.add(
                rng,
                CellIsRule(operator="equal", formula=[val], fill=fl, font=Font(name="Calibri", size=10, bold=True, color=fg))
            )

    def auto_fit(ws, min_w=10, max_w=46):
        for col in ws.columns:
            col_let = get_column_letter(col[0].column)
            best = min_w
            for cell in col:
                if cell.row <= 4:
                    continue
                val = str(cell.value or "")
                if val.startswith("="):
                    best = max(best, 13)
                else:
                    lines = val.split("\n")
                    longest = max(len(l) for l in lines) if lines else 0
                    best = max(best, longest + 3)
            ws.column_dimensions[col_let].width = min(max(best, min_w), max_w)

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
    # TAB 1: EXECUTIVE DASHBOARD
    # ==========================================================================
    style_banner(
        ws_dash, 12,
        "ORBIT ALUMINUM — PRODUCTION PLAN VISUAL AUDIT REPORT V3 (COLOR-CODE SINGLE/DOUBLE RULE)",
        f"Source: {source_filename}  |  Audit Date: {audit_date}  |  Single (No '/') = 25 µm  |  Double ('Code1/Code2') = 45 µm"
    )

    add_color_legend_row(ws_dash, 3, [
        (1, 2, "⬜ رمادي = القيم القديمة (OLD Planner Plan)", fill_old_cell, OLD_CELL_FG),
        (3, 4, "🟦 أزرق = القيم الجديدة (NEW Engineering)", fill_new_cell, NEW_CELL_FG),
        (5, 6, "🟩 أخضر = تطابق تام (MATCH ✓ / PASS)", fill_green, GREEN_FG),
        (7, 8, "🟨 أصفر = فرق طفيف / مراجعة (MINOR DIFF ~)", fill_amber, AMBER_FG),
        (9, 10, "🟥 أحمر = عدم تطابق / خطأ حرج (MISMATCH ✗)", fill_red, RED_FG),
        (11, 12, "🟪 بنفسجي/تيل = Double ('/') أو Diamond/Stucco", fill_purp, PURP_FG),
    ])

    pp_crit_cnt = sum(1 for c in coils if c["severity"] == "CRITICAL")
    so_crit_cnt = sum(1 for c in slit_only if c["severity"] == "CRITICAL")
    so_shift_cnt = sum(1 for c in slit_only if c["shifted"])
    verdict_txt = (
        f"⚠ قرار التدقيق الهندسي: تعليق مشروط (CONDITIONAL HOLD) — يوجد {pp_crit_cnt} كويل بأخطاء حرجة في خطة الطلاء، "
        f"و{so_crit_cnt} كويل بهالك سكراب حرج + {so_shift_cnt} صف منزاح الأعمدة في ورقة التشريح فقط. يرجى تصحيحها قبل التشغيل."
        if (pp_crit_cnt + so_crit_cnt) > 0
        else "✔ قرار التدقيق الهندسي: معتمد للتشغيل (APPROVED FOR PRODUCTION)"
    )
    ws_dash.merge_cells("A4:L4")
    vcell = ws_dash["A4"]
    vcell.value = verdict_txt
    vcell.font = Font(name="Calibri", size=11, bold=True, color=RED_FG if (pp_crit_cnt + so_crit_cnt) > 0 else GREEN_FG)
    vcell.fill = fill_red if (pp_crit_cnt + so_crit_cnt) > 0 else fill_green
    vcell.alignment = al_center
    ws_dash.row_dimensions[4].height = 28

    # Editable Engineering Parameters Table (Rows 6..19, Cols A..D)
    ws_dash.merge_cells("A6:D6")
    ws_dash["A6"] = "⚙️ ثوابت المعايرة الهندسية (Editable Engineering Inputs)"
    ws_dash["A6"].font, ws_dash["A6"].fill, ws_dash["A6"].alignment = f_hdr, fill_navy, al_left

    for ci, h in enumerate(["المعامل (Parameter)", "القيمة", "الوحدة", "المرجع الهندسي (Basis)"], 1):
        c = ws_dash.cell(7, ci, h)
        c.font, c.fill, c.alignment, c.border = f_bold, fill_sub, al_center, border_cell

    param_rows = [
        ("Single Coat DFT (كود مفرد)", params["dft_single_um"], "µm", "كود بدون '/' (مثال: PL1257944)", "0.0"),
        ("Double Coat DFT (كود بقسمين /)", params["dft_double_um"], "µm", "كود بقسمين '/' (مثال: PL1207990/PL1207990)", "0.0"),
        ("Dry Paint Density (كثافة الجاف)", params["rho_dry_paint"], "g/cm³", "كثافة طبقة الدهان الجافة بعد الفرن", "0.00"),
        ("Wet Paint Density (كثافة السائل)", params["rho_wet_paint"], "g/cm³", "كثافة الدهان السائل بالمستودع", "0.00"),
        ("Volume Solids (المواد الصلبة)", params["volume_solids"], "%", "نسبة المواد الصلبة في الدهان", "0.0%"),
        ("PF — Plain Coated (سادة مطلي)", params["pf_plain_coated"], "%", "معامل الرص للكويل المطلي السادة", "0.0%"),
        ("PF — Plain Mill (سادة خام / تشريح)", params["pf_plain_mill"], "%", "معايَر على القياسات الفعلية للتشريح (91.5% — خطأ ±0.4 سم)", "0.0%"),
        ("PF — Diamond (نقشة دايموند)", params["pf_diamond"], "%", "معايَر على القياسات الفعلية مع سبول 2×12 مم (77.0%)", "0.0%"),
        ("PF — Stucco (نقشة ستوكو)", params["pf_stucco"], "%", "يزيد القطر ~14 إلى 20 سم عن السادة", "0.0%"),
        ("Spool ID Add (إضافة السبول)", params["spool_id_add_mm"], "mm", "سماكة جدار السبول 12 مم/جهة (+24 مم: 406←430 / 508←532)", "0.0"),
        ("Min Safe Trim (صفر التريم)", params["min_trim_mm"], "mm", "صفر القياس للكاميرا والسكاكين", "0.0"),
        ("Max Normal Trim (سقف التريم)", params["max_normal_trim_mm"], "mm", "تنبيه السكراب العالي فوق هذا الحد", "0.0"),
    ]
    for idx_p, (pname, pval, punit, pdesc, pfmt) in enumerate(param_rows, 8):
        ws_dash.cell(idx_p, 1, pname).font = f_bold
        ws_dash.cell(idx_p, 1).alignment = al_left
        c_v = ws_dash.cell(idx_p, 2, pval)
        c_v.font, c_v.fill, c_v.alignment, c_v.number_format = f_input, fill_input, al_center, pfmt
        ws_dash.cell(idx_p, 3, punit).alignment = al_center
        ws_dash.cell(idx_p, 3).font = f_data
        ws_dash.cell(idx_p, 4, pdesc).alignment = al_left
        ws_dash.cell(idx_p, 4).font = f_data
        for ci in range(1, 5):
            ws_dash.cell(idx_p, ci).border = border_cell

    # ==========================================================================
    # TAB 3: PRODUCTION PLAN AUDIT (53 Columns — Includes Color Code Column E!)
    # ==========================================================================
    # Column map (1..53):
    # 1(A):OrigRow, 2(B):SO, 3(C):Cust, 4(D):MAN, 5(E):ColorCode, 6(F):ColorName, 7(G):Type, 8(H):Alloy, 9(I):Density
    # 10(J):Thk, 11(K):Width, 12(L):CoilWt, 13(M):Balance, 14(N):EntryQTY
    # 15(O):SlitPlan, 16(P):SlitSum, 17(Q):[NEW] TotalTrim, 18(R):[OLD] Plan AbnTrim, 19(S):[NEW] True AbnTrim, 20(T):[CHECK] Trim Match
    # 21(U):[OLD] Plan Length, 22(V):[NEW] True Length, 23(W):Len Diff, 24(X):[CHECK] Length Match
    # 25(Y):[AUTO] Coat Mode (from Col E '/'), 26(Z):Target DFT, 27(AA):Area, 28(AB):[NEW] Dry Paint
    # 29(AC):[OLD] Plan EXIT, 30(AD):[NEW] True EXIT, 31(AE):EXIT Diff, 32(AF):[CHECK] EXIT Match
    # 33(AG):[OLD] Plan Paint, 34(AH):[NEW] True Wet Paint, 35(AI):Paint Diff, 36(AJ):[CHECK] Paint Match
    # 37(AK):SEG, 38(AL):[OLD] Plan W1, 39(AM):[NEW] True W1, 40(AN):W1 Diff, 41(AO):[CHECK] W1 Match, 42(AP):SLIT MIN, 43(AQ):SLIT MAX
    # 44(AR):ID, 45(AS):Spool, 46(AT):Eff ID, 47(AU):[OLD] Plan OD1, 48(AV):[NEW] OD Plain, 49(AW):[NEW] OD Diamond, 50(AX):[NEW] OD Stucco, 51(AY):[CHECK] OD Match
    # 52(AZ):Final Status, 53(BA):Detailed Engineering Explanation

    pp_col_defs = [
        ("الصف\nRow", "id"), ("أمر البيع\nSales Order", "id"), ("العميل\nCustomer", "id"), ("رقم الكويل\nMAN #", "id"),
        ("كود اللون (معيار الطلاء)\nColor Code", "id"), ("اسم اللون\nColor Name", "id"), ("النوع\nType", "id"), ("السبيكة\nAlloy", "id"), ("الكثافة\nρ", "id"),
        ("السماكة\nThk (mm)", "id"), ("العرض\nWidth (mm)", "id"), ("وزن الكويل\nCoil Wt", "id"), ("الرصيد\nBalance", "id"), ("وزن الدخول\nEntry QTY", "id"),

        ("خطة التشريح\nSlit Plan", "id"), ("مجموع الشرحات\nSlits (mm)", "id"),
        ("[NEW] إجمالي التريم\nTotal Trim (mm)", "new"), ("[OLD] تريم الخطة\nPlan Abn.Trim", "old"),
        ("[NEW] التريم الفعلي\nTrue Abn.Trim", "new"), ("[CHECK] تطابق التريم\nTrim Match", "chk"),

        ("[OLD] طول الخطة\nPlan Len (m)", "old"), ("[NEW] الطول الفعلي\nTrue Len (m)", "new"),
        ("فرق الطول\nLen Diff (m)", "diff"), ("[CHECK] تطابق الطول\nLength Match", "chk"),

        ("[AUTO] نظام الطلاء\nCoat Mode", "chk"), ("السماكة\nDFT (µm)", "new"), ("المساحة\nArea (m²)", "new"), ("[NEW] وزن الدهان الجاف\nDry Paint (kg)", "new"),
        ("[OLD] خروج الخطة (+5%)\nPlan EXIT (kg)", "old"), ("[NEW] الخروج الحقيقي\nTrue EXIT (kg)", "new"),
        ("فرق الوزن\nEXIT Diff (kg)", "diff"), ("[CHECK] تطابق الوزن\nEXIT Wt Match", "chk"),
        ("[OLD] دهان الخطة\nPlan Paint (kg)", "old"), ("[NEW] الدهان السائل الفعلي\nTrue Wet Paint", "new"),
        ("فرق الدهان\nPaint Diff (kg)", "diff"), ("[CHECK] تطابق الدهان\nPaint Match", "chk"),

        ("الدفعات\nSEG", "id"), ("[OLD] وزن الشرحة\nPlan W1 (kg)", "old"), ("[NEW] وزن الشرحة الفعلي\nTrue W1 (kg)", "new"),
        ("فرق W1\nW1 Diff (kg)", "diff"), ("[CHECK] تطابق W1\nW1 Match", "chk"), ("الحد الأدنى\nSLIT MIN", "id"), ("الحد الأقصى\nSLIT MAX", "id"),

        ("القلب\nID", "id"), ("سبول\nSpool", "id"), ("القطر الفعال\nEff ID", "new"),
        ("[OLD] قطر الخطة\nPlan OD1 (cm)", "old"), ("[NEW] قطر سادة\nOD Plain (cm)", "new"),
        ("[NEW] قطر دايموند\nOD Diamond (cm)", "new"), ("[NEW] قطر ستوكو\nOD Stucco (cm)", "new"),
        ("[CHECK] تطابق القطر والنقشة\nOD Profile Match", "chk"),

        ("القرار النهائي\nAudit Status", "status"),
        ("التوضيح الهندسي المفصل (المقارنة والسبب والإجراء المطلوب)\nDetailed Engineering Explanation", "note"),
    ]
    n_pp_cols = len(pp_col_defs)

    style_banner(
        ws_pp, n_pp_cols,
        "PRODUCTION PLAN AUDIT V3 — OLD (PLANNER) vs. NEW (ENGINEERING) | COLOR-CODE SINGLE/DOUBLE RULE",
        "Auto Coat Detection: Single Code (No '/') = 25 µm | Two-Part Code ('A/B') = 45 µm | Gray = OLD | Blue = NEW | Green = MATCH ✓"
    )
    add_color_legend_row(ws_pp, 3, [
        (1, 9, "⬜ رمادي [OLD] = قيمة خطة التخطيط القديمة", fill_old_cell, OLD_CELL_FG),
        (10, 18, "🟦 أزرق [NEW] = القيمة الهندسية الجديدة", fill_new_cell, NEW_CELL_FG),
        (19, 27, "🟩 أخضر = MATCH ✓ (تطابق سليم)", fill_green, GREEN_FG),
        (28, 36, "🟨 أصفر = MINOR DIFF ~ / MISSING ⚠", fill_amber, AMBER_FG),
        (37, 45, "🟥 أحمر = MISMATCH ✗ / CRITICAL", fill_red, RED_FG),
        (46, 53, "🟪 بنفسجي/تيل = Double ('/') أو Diamond/Stucco", fill_purp, PURP_FG),
    ])

    pp_groups = [
        (1, 14, "1. COIL IDENTITY & COLOR CODE — بيانات الكويل وكود اللون", GRP_ID),
        (15, 20, "2. TRIM & SCRAP — التريم والسكراب (قديم vs جديد)", GRP_TRIM),
        (21, 24, "3. LINEAR LENGTH — الطول الخطي (قديم vs جديد)", GRP_LEN),
        (25, 36, "4. COATING (25µm Single / 45µm Double), EXIT WT & PAINT", GRP_COAT),
        (37, 43, "5. SLIT WEIGHT W1 — وزن الشرحة وحدود العميل (قديم vs جديد)", GRP_W1),
        (44, 51, "6. OUTER DIAMETER OD — القطر الخارجي وأثر النقشات (Plain / Diamond / Stucco)", GRP_OD),
        (52, 53, "7. DECISION & EXPLANATION — القرار والتوضيح", GRP_DEC),
    ]
    ws_pp.row_dimensions[4].height = 24
    for c1, c2, gtitle, gcol in pp_groups:
        ws_pp.merge_cells(start_row=4, start_column=c1, end_row=4, end_column=c2)
        gc = ws_pp.cell(4, c1, gtitle)
        gc.font, gc.fill, gc.alignment = f_grp, PatternFill("solid", fgColor=gcol), al_center
        for cc in range(c1, c2 + 1):
            ws_pp.cell(4, cc).border = border_header

    ws_pp.row_dimensions[5].height = 36
    for ci, (h_txt, role) in enumerate(pp_col_defs, 1):
        c = ws_pp.cell(5, ci, h_txt)
        c.font, c.alignment, c.border = f_hdr, al_center, border_header
        c.fill = fill_old_hdr if role == "old" else (fill_new_hdr if role == "new" else (fill_chk_hdr if role == "chk" else (fill_slate if role == "diff" else fill_navy)))

    pp_start_row = 6
    D = "'Executive Dashboard'"
    for idx_c, rec in enumerate(coils):
        r = pp_start_row + idx_c
        # Live formula for Y(25) Coat Mode from E(5) Color Code:
        coat_formula = f'=IF(ISERROR(FIND("/",E{r})),"single",IF(AND(LEN(TRIM(LEFT(E{r},FIND("/",E{r})-1)))>0,LEN(TRIM(MID(E{r},FIND("/",E{r})+1,99)))>0),"double","single"))'
        row_data = [
            rec["row"], rec["so"], rec["customer"], rec["man"], rec["color_code"], rec["color_name"], rec["type"], rec["alloy"], rec["rho"],
            rec["thk"], rec["wid"], rec["coil_wt"], rec["balance"], rec["entry"],

            rec["slit_plan"], rec["slit_sum"],
            f"=K{r}-P{r}",                                                                           # Q(17): NEW Total Trim
            rec["abn_trim_plan"],                                                                    # R(18): OLD Plan Abn Trim
            f"=Q{r}-{D}!$B$18",                                                                      # S(19): NEW True Abn Trim
            f'=IF(ABS(S{r}-R{r})<=1.5,"MATCH ✓","MISMATCH ✗")',                                      # T(20): CHECK Trim

            rec["plan_len"],                                                                         # U(21): OLD Plan Len
            f"=(N{r}*1000)/(J{r}*K{r}*I{r})",                                                        # V(22): NEW True Len
            f"=IF(U{r}>0,V{r}-U{r},0)",                                                              # W(23): Len Diff
            f'=IF(U{r}<=0,"MISSING ⚠",IF(ABS(V{r}-U{r})/V{r}<=0.015,"MATCH ✓",IF(ABS(V{r}-U{r})/V{r}<=0.03,"MINOR DIFF ~","MISMATCH ✗")))',  # X(24)

            coat_formula,                                                                            # Y(25): AUTO Coat Mode
            f'=IF(Y{r}="double",{D}!$B$9,{D}!$B$8)',                                                 # Z(26): Target DFT (25/45)
            f"=V{r}*(K{r}/1000)",                                                                    # AA(27): Area
            f"=(AA{r}*Z{r}*{D}!$B$10)/1000",                                                         # AB(28): NEW Dry Paint
            rec["exit_plan"],                                                                        # AC(29): OLD Plan EXIT
            f"=N{r}+AB{r}",                                                                          # AD(30): NEW True EXIT
            f"=AD{r}-AC{r}",                                                                         # AE(31): EXIT Diff
            f'=IF(ABS(AD{r}-AC{r})/AD{r}<=0.02,"MATCH ✓",IF(ABS(AD{r}-AC{r})/AD{r}<=0.05,"MINOR DIFF ~","MISMATCH ✗"))',  # AF(32)
            rec["req_paint_plan"],                                                                   # AG(33): OLD Plan Paint
            f"=(AA{r}*(Z{r}/{D}!$B$12)*{D}!$B$11)/1000",                                             # AH(34): NEW True Wet Paint
            f"=AH{r}-AG{r}",                                                                         # AI(35): Paint Diff
            f'=IF(AG{r}<=0,"MISSING ⚠",IF(ABS(AH{r}-AG{r})/AH{r}<=0.10,"MATCH ✓",IF(ABS(AH{r}-AG{r})/AH{r}<=0.25,"MINOR DIFF ~","MISMATCH ✗")))',  # AJ(36)

            rec["seg"],                                                                              # AK(37): SEG
            rec["w1_plan"],                                                                          # AL(38): OLD Plan W1
            f"=IF(AND(K{r}>0,AK{r}>0),(AD{r}*({rec['sz1']}/K{r}))/AK{r},0)",                         # AM(39): NEW True W1
            f"=IF(AL{r}>0,AM{r}-AL{r},0)",                                                           # AN(40): W1 Diff
            f'=IF(AL{r}<=0,"MISSING ⚠",IF(ABS(AM{r}-AL{r})/AM{r}<=0.02,"MATCH ✓",IF(ABS(AM{r}-AL{r})/AM{r}<=0.05,"MINOR DIFF ~","MISMATCH ✗")))',  # AO(41)
            rec["slit_min"] if rec["slit_min"] is not None else "",                                  # AP(42): SLIT MIN
            rec["slit_max"] if rec["slit_max"] is not None else "",                                  # AQ(43): SLIT MAX

            rec["id_mm"],                                                                            # AR(44): ID
            rec["spool"],                                                                            # AS(45): Spool
            f'=AR{r}+IF(AS{r}="YES",{D}!$B$17,0)',                                                   # AT(46): Eff ID
            rec["od1_plan"],                                                                         # AU(47): OLD Plan OD1
            f"=SQRT(AT{r}^2+(4*(V{r}/AK{r})*1000*(J{r}+Z{r}/1000))/(PI()*{D}!$B$13))/10",            # AV(48): NEW OD Plain
            f"=SQRT(AT{r}^2+(4*(V{r}/AK{r})*1000*(J{r}+Z{r}/1000))/(PI()*{D}!$B$15))/10",            # AW(49): NEW OD Diamond
            f"=SQRT(AT{r}^2+(4*(V{r}/AK{r})*1000*(J{r}+Z{r}/1000))/(PI()*{D}!$B$16))/10",            # AX(50): NEW OD Stucco
            f'=IF(AU{r}<=0,"MISSING ⚠",IF(OR(AU{r}<40,AU{r}>250),"CORRUPT ✗",IF(ABS(AU{r}-AV{r})<=3.5,"MATCH PLAIN ✓",IF(ABS(AU{r}-AW{r})<=3.5,"MATCH DIAMOND ✓",IF(ABS(AU{r}-AX{r})<=4,"MATCH STUCCO ✓","MISMATCH ✗")))))',  # AY(51)

            rec["severity"],                                                                         # AZ(52): Audit Status
            rec["issues"],                                                                           # BA(53): Explanation
        ]

        num_fmts = {
            9: "0.000", 10: "0.00", 11: "#,##0.0", 12: "#,##0", 13: "#,##0", 14: "#,##0",
            16: "#,##0.0", 17: "0.0", 18: "0.0", 19: "0.0",
            21: "#,##0.0", 22: "#,##0.0", 23: "+#,##0.0;-#,##0.0;0.0",
            26: "0", 27: "#,##0", 28: "#,##0.0",
            29: "#,##0.0", 30: "#,##0.0", 31: "+#,##0.0;-#,##0.0;0.0",
            33: "#,##0.0", 34: "#,##0.0", 35: "+#,##0.0;-#,##0.0;0.0",
            38: "#,##0.0", 39: "#,##0.0", 40: "+#,##0.0;-#,##0.0;0.0", 42: "#,##0", 43: "#,##0",
            44: "0", 46: "0", 47: "0.0", 48: "0.0", 49: "0.0", 50: "0.0"
        }

        ws_pp.row_dimensions[r].height = 24
        for ci, val in enumerate(row_data, 1):
            role = pp_col_defs[ci - 1][1]
            c = ws_pp.cell(r, ci, val)
            c.border = border_cell
            c.alignment = al_left if ci in (2, 3, 4, 5, 6, 15, 53) else al_center

            if role == "old":
                c.fill, c.font = fill_old_cell, f_old
            elif role == "new":
                c.fill, c.font = fill_new_cell, f_new
            elif role == "diff":
                c.font = f_bold
                if idx_c % 2 == 1:
                    c.fill = fill_zebra
            elif role in ("chk", "status"):
                c.font = f_bold
            else:
                c.font = f_bold if ci in (4, 5) else f_data
                if idx_c % 2 == 1:
                    c.fill = fill_zebra

            if ci in num_fmts and val != "":
                c.number_format = num_fmts[ci]

    pp_end_row = pp_start_row + len(coils) - 1
    tot_r = pp_end_row + 1
    ws_pp.row_dimensions[tot_r].height = 24
    ws_pp.cell(tot_r, 1, "TOTAL")
    ws_pp.cell(tot_r, 2, f"=COUNTA(D{pp_start_row}:D{pp_end_row})").number_format = '#,##0" Coils"'
    for sum_col, fmt in [
        (12, "#,##0"), (14, "#,##0"), (21, "#,##0"), (22, "#,##0"), (23, "+#,##0;-#,##0;0"),
        (27, "#,##0"), (28, "#,##0"), (29, "#,##0"), (30, "#,##0"), (31, "+#,##0;-#,##0;0"),
        (33, "#,##0"), (34, "#,##0"), (35, "+#,##0;-#,##0;0")
    ]:
        col_l = get_column_letter(sum_col)
        c = ws_pp.cell(tot_r, sum_col, f"=SUM({col_l}{pp_start_row}:{col_l}{pp_end_row})")
        c.number_format = fmt
    for ci in range(1, n_pp_cols + 1):
        c = ws_pp.cell(tot_r, ci)
        c.font, c.fill, c.border, c.alignment = f_hdr, fill_navy, border_header, al_center

    if trials:
        tr_hdr = tot_r + 2
        ws_pp.merge_cells(start_row=tr_hdr, start_column=1, end_row=tr_hdr, end_column=10)
        th = ws_pp.cell(tr_hdr, 1, f"⚠ صفوف تجارب مطابقة الألوان المستبعدة من الإنتاج (CMR Trials — {len(trials)} Rows)")
        th.font, th.fill, th.alignment = f_bold, fill_amber, al_left
        for idx_t, t in enumerate(trials, tr_hdr + 1):
            for ci, v in enumerate([t["row"], t["so"], t["customer"], t["man"], t["color_name"], t["description"]], 1):
                cell = ws_pp.cell(idx_t, ci, v)
                cell.fill, cell.border, cell.font = fill_amber, border_cell, f_data

    for chk_col in ["T", "X", "Y", "AF", "AJ", "AO", "AY", "AZ"]:
        apply_match_cf(ws_pp, chk_col, pp_start_row, pp_end_row)

    ws_pp.freeze_panes = "F6"
    ws_pp.auto_filter.ref = f"A5:{get_column_letter(n_pp_cols)}{pp_end_row}"

    # ==========================================================================
    # TAB 4: SLITTING ONLY AUDIT (OLD vs NEW + ALIGNMENT + OD MATCH)
    # ==========================================================================
    so_col_defs = [
        ("الصف\nRow", "id"), ("حالة المحاذاة\nLayout Check", "chk"), ("أمر البيع\nSales Order", "id"),
        ("العميل\nCustomer", "id"), ("رقم الكويل\nMAN #", "id"), ("السبيكة\nAlloy", "id"), ("الكثافة\nρ", "id"),
        ("السماكة\nThk (mm)", "id"), ("العرض\nWidth (mm)", "id"), ("الوزن\nEntry (kg)", "id"), ("الدفعات\nSEG", "id"),
        ("خطة التشريح\nSlit Plan", "id"), ("مجموع الشرحات\nSlits (mm)", "id"),
        ("[NEW] التريم الكلي\nTotal Trim", "new"), ("[NEW] نسبة السكراب\nScrap %", "new"),
        ("[NEW] الطول الفعلي\nTrue Len (m)", "new"),
        ("[OLD] وزن W1 القديم\nPlan W1 (kg)", "old"), ("[NEW] وزن W1 الفعلي\nTrue W1 (kg)", "new"),
        ("فرق W1\nW1 Diff", "diff"), ("[CHECK] تطابق W1\nW1 Match", "chk"),
        ("القلب\nID", "id"), ("سبول\nSpool", "id"), ("القطر الفعال\nEff ID", "new"),
        ("[OLD] قطر الخطة\nPlan OD1 (cm)", "old"), ("[NEW] قطر سادة\nOD Plain (cm)", "new"),
        ("[NEW] قطر دايموند\nOD Diamond", "new"), ("[NEW] قطر ستوكو\nOD Stucco", "new"),
        ("[CHECK] تطابق القطر\nOD Match", "chk"),
        ("القرار النهائي\nAudit Status", "status"), ("التوضيح الهندسي المفصل\nDetailed Engineering Explanation", "note"),
    ]
    n_so_cols = len(so_col_defs)

    style_banner(
        ws_so, n_so_cols,
        "SLITTING ONLY AUDIT — AUTO-ALIGNED & COLOR-CODED OLD vs. NEW VERIFICATION",
        "Auto-Normalized Column Shifts (+5 / +7 Cols) | Gray = OLD Plan | Blue = NEW Engineering | Green = MATCH ✓"
    )
    add_color_legend_row(ws_so, 3, [
        (1, 6, "⬜ رمادي [OLD] = الخطة القديمة", fill_old_cell, OLD_CELL_FG),
        (7, 12, "🟦 أزرق [NEW] = الحساب الهندسي الجديد", fill_new_cell, NEW_CELL_FG),
        (13, 18, "🟩 أخضر = MATCH ✓ / PASS", fill_green, GREEN_FG),
        (19, 24, "🟨 أصفر = صف منزاح / فرق طفيف", fill_amber, AMBER_FG),
        (25, 30, "🟥 أحمر = سكراب حرج (>15%) / MISMATCH ✗", fill_red, RED_FG),
    ])

    so_groups = [
        (1, 13, "1. COIL IDENTITY & ALIGNMENT — بيانات الكويل وفحص المحاذاة", GRP_ID),
        (14, 16, "2. SCRAP & LENGTH — السكراب والطول", GRP_TRIM),
        (17, 20, "3. SLIT WEIGHT W1 — قديم vs جديد", GRP_W1),
        (21, 28, "4. OUTER DIAMETER OD — القطر والنقشات (قديم vs جديد)", GRP_OD),
        (29, 30, "5. DECISION & EXPLANATION — القرار والتوضيح", GRP_DEC),
    ]
    ws_so.row_dimensions[4].height = 24
    for c1, c2, gtitle, gcol in so_groups:
        ws_so.merge_cells(start_row=4, start_column=c1, end_row=4, end_column=c2)
        gc = ws_so.cell(4, c1, gtitle)
        gc.font, gc.fill, gc.alignment = f_grp, PatternFill("solid", fgColor=gcol), al_center
        for cc in range(c1, c2 + 1):
            ws_so.cell(4, cc).border = border_header

    ws_so.row_dimensions[5].height = 36
    for ci, (h_txt, role) in enumerate(so_col_defs, 1):
        c = ws_so.cell(5, ci, h_txt)
        c.font, c.alignment, c.border = f_hdr, al_center, border_header
        c.fill = fill_old_hdr if role == "old" else (fill_new_hdr if role == "new" else (fill_chk_hdr if role == "chk" else (fill_slate if role == "diff" else fill_navy)))

    so_start_row = 6
    for idx_s, rec in enumerate(slit_only):
        r = so_start_row + idx_s
        row_data = [
            rec["row"], rec["layout_status"], rec["so"], rec["customer"], rec["man"], rec["alloy"], rec["rho"],
            rec["thk"], rec["wid"], rec["entry"], rec["seg"], rec["slit_plan"], rec["slit_sum"],
            f"=I{r}-M{r}",
            f"=IF(I{r}>0,N{r}/I{r},0)",
            f"=(J{r}*1000)/(H{r}*I{r}*G{r})",
            rec["w1_plan"],
            f"=IF(AND(I{r}>0,K{r}>0),(J{r}*({rec['sz1']}/I{r}))/K{r},0)",
            f"=IF(Q{r}>0,R{r}-Q{r},0)",
            f'=IF(Q{r}<=0,"MISSING ⚠",IF(ABS(R{r}-Q{r})/R{r}<=0.02,"MATCH ✓",IF(ABS(R{r}-Q{r})/R{r}<=0.05,"MINOR DIFF ~","MISMATCH ✗")))',
            rec["id_mm"], rec["spool"],
            f'=U{r}+IF(V{r}="YES",{D}!$B$17,0)',
            rec["od1_plan"],
            f"=SQRT(W{r}^2+(4*(P{r}/K{r})*1000*H{r})/(PI()*{D}!$B$14))/10",
            f"=SQRT(W{r}^2+(4*(P{r}/K{r})*1000*H{r})/(PI()*{D}!$B$15))/10",
            f"=SQRT(W{r}^2+(4*(P{r}/K{r})*1000*H{r})/(PI()*{D}!$B$16))/10",
            f'=IF(X{r}<=0,"MISSING ⚠",IF(OR(X{r}<40,X{r}>250),"CORRUPT ✗",IF(ABS(X{r}-Y{r})<=3.5,"MATCH PLAIN ✓",IF(ABS(X{r}-Z{r})<=3.5,"MATCH DIAMOND ✓",IF(ABS(X{r}-AA{r})<=4,"MATCH STUCCO ✓","MISMATCH ✗")))))',
            rec["severity"], rec["issues"]
        ]
        num_fmts_so = {
            7: "0.000", 8: "0.00", 9: "#,##0.0", 10: "#,##0", 13: "#,##0.0",
            14: "0.0", 15: "0.0%", 16: "#,##0.0", 17: "#,##0.0", 18: "#,##0.0", 19: "+#,##0.0;-#,##0.0;0.0",
            21: "0", 23: "0", 24: "0.0", 25: "0.0", 26: "0.0", 27: "0.0"
        }
        ws_so.row_dimensions[r].height = 24
        for ci, val in enumerate(row_data, 1):
            role = so_col_defs[ci - 1][1]
            c = ws_so.cell(r, ci, val)
            c.border = border_cell
            c.alignment = al_left if ci in (2, 3, 4, 5, 12, 30) else al_center
            if ci == 2:
                c.fill = fill_amber if rec["shifted"] else fill_green
                c.font = Font(name="Calibri", size=10, bold=True, color=AMBER_FG if rec["shifted"] else GREEN_FG)
            elif role == "old":
                c.fill, c.font = fill_old_cell, f_old
            elif role == "new":
                c.fill, c.font = fill_new_cell, f_new
            elif role in ("chk", "status", "diff"):
                c.font = f_bold
                if idx_s % 2 == 1 and role == "diff":
                    c.fill = fill_zebra
            else:
                c.font = f_bold if ci == 5 else f_data
                if idx_s % 2 == 1:
                    c.fill = fill_zebra
            if ci in num_fmts_so:
                c.number_format = num_fmts_so[ci]

    so_end_row = so_start_row + len(slit_only) - 1 if slit_only else so_start_row
    if slit_only:
        so_tot = so_end_row + 1
        ws_so.row_dimensions[so_tot].height = 24
        ws_so.cell(so_tot, 1, "TOTAL")
        ws_so.cell(so_tot, 3, f"=COUNTA(E{so_start_row}:E{so_end_row})").number_format = '#,##0" Coils"'
        ws_so.cell(so_tot, 10, f"=SUM(J{so_start_row}:J{so_end_row})").number_format = "#,##0"
        ws_so.cell(so_tot, 14, f"=AVERAGE(N{so_start_row}:N{so_end_row})").number_format = '0.0" mm avg"'
        ws_so.cell(so_tot, 15, f"=AVERAGE(O{so_start_row}:O{so_end_row})").number_format = "0.0%"
        ws_so.cell(so_tot, 16, f"=SUM(P{so_start_row}:P{so_end_row})").number_format = "#,##0"
        for ci in range(1, n_so_cols + 1):
            c = ws_so.cell(so_tot, ci)
            c.font, c.fill, c.border, c.alignment = f_hdr, fill_navy, border_header, al_center
        for chk_col in ["T", "AB", "AC"]:
            apply_match_cf(ws_so, chk_col, so_start_row, so_end_row)
        ws_so.auto_filter.ref = f"A5:{get_column_letter(n_so_cols)}{so_end_row}"
    ws_so.freeze_panes = "F6"

    # ==========================================================================
    # TAB 2: CRITICAL ACTION ITEMS
    # ==========================================================================
    crit_headers = [
        "#", "الورقة\nSheet", "الصف\nRow", "أمر البيع\nSales Order", "العميل\nCustomer", "رقم الكويل\nMAN #",
        "الحالة\nSeverity", "التوضيح الهندسي المفصل (القديم مقابل الجديد والسبب)\nDetailed Audit Finding (Old vs. New)",
        "الإجراء التصحيحي المطلوب قبل التشغيل\nRequired Management / Planning Action"
    ]
    style_banner(
        ws_crit, len(crit_headers),
        "CRITICAL ACTION ITEMS — EXCEPTIONS REQUIRING RESOLUTION PRIOR TO PRODUCTION",
        "Focused Exception Summary Comparing OLD Planner Values vs. NEW Engineering Values for Management Sign-Off"
    )
    add_color_legend_row(ws_crit, 3, [
        (1, 3, "🟥 CRITICAL = خطأ حرج يجب تصحيحه قبل سحب الكويل", fill_red, RED_FG),
        (4, 6, "🟨 WARNING = تنبيه هندسي (سكراب مرتفع / قطر ناقص)", fill_amber, AMBER_FG),
        (7, 9, "✍️ خانة التوقيع الإداري الرسمي في أسفل القائمة", fill_new_cell, NEW_CELL_FG),
    ])

    ws_crit.row_dimensions[4].height = 30
    for ci, h in enumerate(crit_headers, 1):
        c = ws_crit.cell(4, ci, h)
        c.font, c.fill, c.alignment, c.border = f_hdr, fill_navy, al_center, border_header

    exceptions = []
    for rec in coils:
        if rec["severity"] in ("CRITICAL", "WARNING"):
            action = (
                "إيقاف مؤقت وتصحيح البيانات/المعادلة مع مدير التخطيط قبل تحميل الكويل"
                if rec["severity"] == "CRITICAL"
                else "مراجعة نسبة السكراب المرتفعة أو استكمال قيمة OD المفقودة"
            )
            exceptions.append(("Production plan", rec["row"], rec["so"], rec["customer"], rec["man"], rec["severity"], rec["issues"], action))
    for rec in slit_only:
        if rec["severity"] == "CRITICAL":
            exceptions.append(("Slitting only", rec["row"], rec["so"], rec["customer"], rec["man"], rec["severity"], rec["issues"], "اعتماد السكراب العالي (>15%) أو استبدال الكويل الأم بكويل أضيق + تصحيح انزياح الصف"))

    exceptions.sort(key=lambda x: (0 if x[5] == "CRITICAL" else 1, x[0], x[1]))

    crit_start = 5
    for idx_e, ex in enumerate(exceptions, 1):
        r = crit_start + idx_e - 1
        ws_crit.row_dimensions[r].height = 28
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
        apply_match_cf(ws_crit, "G", crit_start, crit_end)
        ws_crit.auto_filter.ref = f"A4:I{crit_end}"

    sign_r = crit_end + 3
    ws_crit.merge_cells(start_row=sign_r, start_column=1, end_row=sign_r, end_column=9)
    sh = ws_crit.cell(sign_r, 1, "اعتماد الإدارة ومباشرة العمل (MANAGEMENT APPROVAL & PRODUCTION RELEASE SIGN-OFF)")
    sh.font, sh.fill, sh.alignment = f_hdr, fill_navy, al_center
    ws_crit.row_dimensions[sign_r].height = 24
    sign_labels = [
        ("مشرف التشريح والتغليف (Supervisor):", "Eng. Mohammad Al-Saideh", "التوقيع والتاريخ (Sign / Date):", "______________________"),
        ("مدير تخطيط الإنتاج (Planning Mgr):", "______________________", "قرار الاعتماد (Decision):", "[ ] Approved   [ ] Revise Plan"),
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
    # TAB 5: PAINT & COATING SUMMARY (Referencing V3 Columns in Production Plan Audit)
    # ==========================================================================
    # V3 PP Cols: F(6)=ColorName, J(10)=Thk, N(14)=Entry, Y(25)=CoatMode, Z(26)=DFT, AA(27)=Area, AB(28)=DryPaint, AC(29)=OldEXIT, AD(30)=NewEXIT, AG(33)=OldPaint, AH(34)=NewWetPaint
    P = "'Production Plan Audit'"
    style_banner(
        ws_paint, 10,
        "PAINT & COATING COMPARISON V3 — OLD PLAN (+5%) vs. NEW PHYSICS (SINGLE 25 µm / DOUBLE 45 µm)",
        "Single Coat (No '/') = 25 µm | Double Coat ('Code1/Code2') = 45 µm | Live Linked Formulas"
    )
    add_color_legend_row(ws_paint, 3, [
        (1, 3, "⬜ رمادي [OLD] = أرقام خطة التخطيط القديمة", fill_old_cell, OLD_CELL_FG),
        (4, 6, "🟦 أزرق [NEW] = الأرقام الهندسية المحسوبة الجديدة", fill_new_cell, NEW_CELL_FG),
        (7, 10, "📊 تصنيف Single/Double مستخرج تلقائياً من ترميز كود اللون", fill_green, GREEN_FG),
    ])

    pc_headers = [
        ("فئة الطلاء\nCoating Category", "id"), ("عدد الكويلات\nCoils", "id"), ("وزن الدخول\nEntry (kg)", "id"), ("المساحة\nArea (m²)", "new"),
        ("[NEW] دهان جاف\nDry Paint (kg)", "new"), ("[NEW] نسبة الطلاء\nTrue Coat %", "new"),
        ("[OLD] خروج الخطة\nPlan EXIT (kg)", "old"), ("[NEW] الخروج الحقيقي\nTrue EXIT (kg)", "new"),
        ("الفرق\nEXIT Var (kg)", "diff"), ("[NEW] الدهان السائل المطلوب\nWet Paint Needed (kg)", "new")
    ]
    ws_paint.row_dimensions[4].height = 32
    for ci, (h, role) in enumerate(pc_headers, 1):
        c = ws_paint.cell(4, ci, h)
        c.font, c.alignment, c.border = f_hdr, al_center, border_header
        c.fill = fill_old_hdr if role == "old" else (fill_new_hdr if role == "new" else (fill_slate if role == "diff" else fill_navy))

    for idx_m, (label, key) in enumerate([("Single Coat — كود مفرد (25 µm)", "single"), ("Double Coat — كود بقسمين '/' (45 µm)", "double")], 5):
        row_f = [
            label,
            f'=COUNTIF({P}!$Y${pp_start_row}:$Y${pp_end_row},"{key}")',
            f'=SUMIF({P}!$Y${pp_start_row}:$Y${pp_end_row},"{key}",{P}!$N${pp_start_row}:$N${pp_end_row})',
            f'=SUMIF({P}!$Y${pp_start_row}:$Y${pp_end_row},"{key}",{P}!$AA${pp_start_row}:$AA${pp_end_row})',
            f'=SUMIF({P}!$Y${pp_start_row}:$Y${pp_end_row},"{key}",{P}!$AB${pp_start_row}:$AB${pp_end_row})',
            f"=IF(C{idx_m}>0,E{idx_m}/C{idx_m},0)",
            f'=SUMIF({P}!$Y${pp_start_row}:$Y${pp_end_row},"{key}",{P}!$AC${pp_start_row}:$AC${pp_end_row})',
            f'=SUMIF({P}!$Y${pp_start_row}:$Y${pp_end_row},"{key}",{P}!$AD${pp_start_row}:$AD${pp_end_row})',
            f"=H{idx_m}-G{idx_m}",
            f'=SUMIF({P}!$Y${pp_start_row}:$Y${pp_end_row},"{key}",{P}!$AH${pp_start_row}:$AH${pp_end_row})',
        ]
        fmts = {2: "#,##0", 3: "#,##0", 4: "#,##0", 5: "#,##0.0", 6: "0.00%", 7: "#,##0", 8: "#,##0", 9: "+#,##0;-#,##0;0", 10: "#,##0"}
        ws_paint.row_dimensions[idx_m].height = 24
        for ci, v in enumerate(row_f, 1):
            role = pc_headers[ci - 1][1]
            c = ws_paint.cell(idx_m, ci, v)
            c.border = border_cell
            c.alignment = al_left if ci == 1 else al_center
            if role == "old":
                c.fill, c.font = fill_old_cell, f_old
            elif role == "new":
                c.fill, c.font = fill_new_cell, f_new
            else:
                c.font = f_bold if ci in (1, 9) else f_data
            if ci in fmts:
                c.number_format = fmts[ci]

    ws_paint.cell(7, 1, "TOTAL COATING PLAN — الإجمالي الكلي")
    for ci, fmt in [(2, "#,##0"), (3, "#,##0"), (4, "#,##0"), (5, "#,##0.0"), (7, "#,##0"), (8, "#,##0"), (9, "+#,##0;-#,##0;0"), (10, "#,##0")]:
        col_l = get_column_letter(ci)
        c = ws_paint.cell(7, ci, f"=SUM({col_l}5:{col_l}6)")
        c.number_format = fmt
    ws_paint.cell(7, 6, "=IF(C7>0,E7/C7,0)").number_format = "0.00%"
    ws_paint.row_dimensions[7].height = 24
    for ci in range(1, 11):
        c = ws_paint.cell(7, ci)
        c.font, c.fill, c.border, c.alignment = f_hdr, fill_navy, border_header, al_center

    ws_paint.merge_cells("A9:J9")
    ws_paint["A9"] = "تحليل أثر السماكة على الوزن بعد الطلاء — مقارنة القديم (+5%) بالجديد"
    ws_paint["A9"].font, ws_paint["A9"].fill, ws_paint["A9"].alignment = f_hdr, fill_slate, al_left
    ws_paint.row_dimensions[9].height = 24

    tier_hdrs = [
        ("شريحة السماكة\nThickness Tier", "id"), ("الكويلات\nCoils", "id"), ("وزن الدخول\nEntry (kg)", "id"), ("المساحة\nArea (m²)", "new"),
        ("[NEW] دهان جاف\nDry Paint (kg)", "new"), ("[NEW] نسبة الطلاء\nTrue Coat %", "new"),
        ("[OLD] خروج الخطة\nPlan EXIT (kg)", "old"), ("[NEW] الخروج الحقيقي\nTrue EXIT (kg)", "new"),
        ("الفرق\nEXIT Var (kg)", "diff"), ("التفسير الهندسي\nEngineering Insight", "id")
    ]
    ws_paint.row_dimensions[10].height = 30
    for ci, (h, role) in enumerate(tier_hdrs, 1):
        c = ws_paint.cell(10, ci, h)
        c.font, c.alignment, c.border = f_hdr, al_center, border_header
        c.fill = fill_old_hdr if role == "old" else (fill_new_hdr if role == "new" else (fill_slate if role == "diff" else fill_navy))

    tiers = [
        ("Thin Gauge (≤ 0.25 mm) — رقيق", '"<=0.25"', None, "مساحة سطح كبيرة ⬅ نسبة الطلاء الجاف الفعلية ~6.1% (أعلى قليلاً من +5%)"),
        ("Medium Gauge (0.26 – 0.45 mm) — متوسط", '">0.25"', '"<=0.45"', "نسبة الطلاء متقاربة مع +5% في Single وتصل ~6% في Double (45µm)"),
        ("Heavy Gauge (> 0.45 mm) — سميك", '">0.45"', None, "مساحة سطح صغيرة ⬅ فرضية +5% تضخم وزن الخروج بشكل وهمي كبير!"),
    ]
    for idx_t, (tname, crit1, crit2, insight) in enumerate(tiers, 11):
        ws_paint.row_dimensions[idx_t].height = 26
        thk_rng = f"{P}!$J${pp_start_row}:$J${pp_end_row}"
        if crit2 is None:
            cnt_f = f"=COUNTIF({thk_rng},{crit1})"
            sum_f = lambda col: f"=SUMIF({thk_rng},{crit1},{P}!${col}${pp_start_row}:${col}${pp_end_row})"
        else:
            cnt_f = f"=COUNTIFS({thk_rng},{crit1},{thk_rng},{crit2})"
            sum_f = lambda col: f"=SUMIFS({P}!${col}${pp_start_row}:${col}${pp_end_row},{thk_rng},{crit1},{thk_rng},{crit2})"
        t_vals = [tname, cnt_f, sum_f("N"), sum_f("AA"), sum_f("AB"), f"=IF(C{idx_t}>0,E{idx_t}/C{idx_t},0)", sum_f("AC"), sum_f("AD"), f"=H{idx_t}-G{idx_t}", insight]
        t_fmts = {2: "#,##0", 3: "#,##0", 4: "#,##0", 5: "#,##0.0", 6: "0.00%", 7: "#,##0", 8: "#,##0", 9: "+#,##0;-#,##0;0"}
        for ci, v in enumerate(t_vals, 1):
            role = tier_hdrs[ci - 1][1]
            c = ws_paint.cell(idx_t, ci, v)
            c.border = border_cell
            c.alignment = al_left if ci in (1, 10) else al_center
            if role == "old":
                c.fill, c.font = fill_old_cell, f_old
            elif role == "new":
                c.fill, c.font = fill_new_cell, f_new
            else:
                c.font = f_bold if ci in (1, 9) else f_data
            if ci in t_fmts:
                c.number_format = t_fmts[ci]

    ws_paint.merge_cells("A16:J16")
    ws_paint["A16"] = "أعلى 15 لوناً حسب استهلاك الدهان السائل — مقارنة القديم بالجديد"
    ws_paint["A16"].font, ws_paint["A16"].fill, ws_paint["A16"].alignment = f_hdr, fill_slate, al_left
    ws_paint.row_dimensions[16].height = 24
    clr_hdrs = [
        ("اسم اللون\nColor Name", "id"), ("الكويلات\nCoils", "id"), ("وزن الدخول\nEntry (kg)", "id"), ("المساحة\nArea (m²)", "new"),
        ("[NEW] دهان جاف\nDry Paint (kg)", "new"), ("متوسط DFT\nAvg µm", "new"),
        ("[OLD] دهان الخطة\nPlan Paint (kg)", "old"), ("[NEW] الدهان السائل الفعلي\nTrue Wet Paint (kg)", "new"),
        ("الفرق\nPaint Var (kg)", "diff"), ("[CHECK] التطابق\nPaint Match", "chk")
    ]
    ws_paint.row_dimensions[17].height = 30
    for ci, (h, role) in enumerate(clr_hdrs, 1):
        c = ws_paint.cell(17, ci, h)
        c.font, c.alignment, c.border = f_hdr, al_center, border_header
        c.fill = fill_old_hdr if role == "old" else (fill_new_hdr if role == "new" else (fill_chk_hdr if role == "chk" else (fill_slate if role == "diff" else fill_navy)))

    color_totals = Counter()
    for rec in coils:
        color_totals[rec["color_name"]] += rec["wet_paint_kg"]
    top_colors = [cname for cname, _ in color_totals.most_common(15)]

    clr_rng = f"{P}!$F${pp_start_row}:$F${pp_end_row}"
    for idx_cl, cname in enumerate(top_colors, 18):
        ws_paint.row_dimensions[idx_cl].height = 22
        c_escaped = cname.replace('"', '""')
        c_vals = [
            cname,
            f'=COUNTIF({clr_rng},"{c_escaped}")',
            f'=SUMIF({clr_rng},"{c_escaped}",{P}!$N${pp_start_row}:$N${pp_end_row})',
            f'=SUMIF({clr_rng},"{c_escaped}",{P}!$AA${pp_start_row}:$AA${pp_end_row})',
            f'=SUMIF({clr_rng},"{c_escaped}",{P}!$AB${pp_start_row}:$AB${pp_end_row})',
            f'=AVERAGEIF({clr_rng},"{c_escaped}",{P}!$Z${pp_start_row}:$Z${pp_end_row})',
            f'=SUMIF({clr_rng},"{c_escaped}",{P}!$AG${pp_start_row}:$AG${pp_end_row})',
            f'=SUMIF({clr_rng},"{c_escaped}",{P}!$AH${pp_start_row}:$AH${pp_end_row})',
            f"=H{idx_cl}-G{idx_cl}",
            f'=IF(G{idx_cl}<=0,"MISSING ⚠",IF(ABS(H{idx_cl}-G{idx_cl})/H{idx_cl}<=0.10,"MATCH ✓",IF(ABS(H{idx_cl}-G{idx_cl})/H{idx_cl}<=0.25,"MINOR DIFF ~","MISMATCH ✗")))',
        ]
        c_fmts = {2: "#,##0", 3: "#,##0", 4: "#,##0", 5: "#,##0.0", 6: "0.0", 7: "#,##0.0", 8: "#,##0.0", 9: "+#,##0.0;-#,##0.0;0.0"}
        for ci, v in enumerate(c_vals, 1):
            role = clr_hdrs[ci - 1][1]
            c = ws_paint.cell(idx_cl, ci, v)
            c.border = border_cell
            c.alignment = al_left if ci == 1 else al_center
            if role == "old":
                c.fill, c.font = fill_old_cell, f_old
            elif role == "new":
                c.fill, c.font = fill_new_cell, f_new
            else:
                c.font = f_bold if ci in (1, 9, 10) else f_data
                if idx_cl % 2 == 0 and role != "chk":
                    c.fill = fill_zebra
            if ci in c_fmts:
                c.number_format = c_fmts[ci]
    apply_match_cf(ws_paint, "J", 18, 17 + len(top_colors))

    # ==========================================================================
    # FINISH TAB 1 (EXECUTIVE DASHBOARD): OLD-vs-NEW + SCORECARD + CHARTS
    # ==========================================================================
    S = "'Slitting Only Audit'"
    ws_dash.merge_cells("F6:L6")
    ws_dash["F6"] = "📊 مقارنة النتائج الإجمالية: الخطة القديمة [OLD] مقابل التدقيق الهندسي [NEW]"
    ws_dash["F6"].font, ws_dash["F6"].fill, ws_dash["F6"].alignment = f_hdr, fill_navy, al_left

    ws_dash.merge_cells("F7:G7")
    ws_dash.merge_cells("K7:L7")
    dash_hdrs = [
        (6, "البند / المؤشر (Audit Metric)", fill_navy),
        (8, "[OLD] الخطة القديمة", fill_old_hdr),
        (9, "[NEW] التدقيق الجديد", fill_new_hdr),
        (10, "الفرق (Variance)", fill_slate),
        (11, "التوضيح الهندسي للفرق (Clear Explanation)", fill_chk_hdr),
    ]
    ws_dash.row_dimensions[7].height = 26
    for col_i, h, fl in dash_hdrs:
        c = ws_dash.cell(7, col_i, h)
        c.font, c.fill, c.alignment, c.border = f_hdr, fl, al_center, border_header
    for ci in range(6, 13):
        ws_dash.cell(7, ci).border = border_header

    old_vs_new_rows = [
        ("وزن الدخول (Production Plan — kg)", f"=SUM({P}!N{pp_start_row}:N{pp_end_row})", f"=SUM({P}!N{pp_start_row}:N{pp_end_row})", "=I8-H8", "#,##0", "متطابق إجمالياً باستثناء 5 كويلات بها فرق رصيد (R38–R44)"),
        ("وزن الخروج بعد الطلاء (EXIT QTY — kg)", f"=SUM({P}!AC{pp_start_row}:AC{pp_end_row})", f"=SUM({P}!AD{pp_start_row}:AD{pp_end_row})", "=I9-H9", "#,##0", "184 كويل Single (25µm) و8 كويلات Double (45µm) — الفارق الكلي +9.2 طن فقط"),
        ("إجمالي الطول الخطي (Production Plan — m)", f"=SUM({P}!U{pp_start_row}:U{pp_end_row})", f"=SUM({P}!V{pp_start_row}:V{pp_end_row})", "=I10-H10", "#,##0", "متطابق بنسبة 100% ضمن +0.7% (القديم كثافة 2.74 والجديد 2.72)"),
        ("إجمالي الدهان السائل المطلوب (Paint — kg)", f"=SUM({P}!AG{pp_start_row}:AG{pp_end_row})", f"=SUM({P}!AH{pp_start_row}:AH{pp_end_row})", "=I11-H11", "#,##0", "القديم يحسب 12–17µm ويغفل 25 صفاً | الجديد يحسب 25/45µm كاملاً"),
        ("متوسط القطر الخارجي OD1 (cm)", f'=AVERAGEIF({P}!AU{pp_start_row}:AU{pp_end_row},">0")', f"=AVERAGE({P}!AV{pp_start_row}:AV{pp_end_row})", "=I12-H12", "0.0", "تطابق عالٍ جداً مع السادة (+2.7 سم فقط) — وللنقشات راجع Diamond/Stucco"),
        ("إجمالي وزن التشريح فقط (Slitting Only — kg)", f"=SUM({S}!J{so_start_row}:J{so_end_row})" if slit_only else 0, f"=SUM({S}!J{so_start_row}:J{so_end_row})" if slit_only else 0, "=I13-H13", "#,##0", f"60 كويل (منها {so_shift_cnt} صفاً كانت منزاحة الأعمدة وتم توحيدها)"),
        ("متوسط هالك التريم (Production / Slitting)", f"=AVERAGE({P}!Q{pp_start_row}:Q{pp_end_row})", f"=AVERAGE({S}!N{so_start_row}:N{so_end_row})" if slit_only else 0, "=I14-H14", '0.0" mm"', "التريم طبيعي بـ Production Plan لكنه حرج جداً بـ Slitting Only (متوسط 160 مم)"),
    ]
    for idx_r, (metric, f_old_v, f_new_v, f_var, nfmt, note_txt) in enumerate(old_vs_new_rows, 8):
        ws_dash.row_dimensions[idx_r].height = 24
        ws_dash.merge_cells(start_row=idx_r, start_column=6, end_row=idx_r, end_column=7)
        ws_dash.merge_cells(start_row=idx_r, start_column=11, end_row=idx_r, end_column=12)
        c_m = ws_dash.cell(idx_r, 6, metric)
        c_o = ws_dash.cell(idx_r, 8, f_old_v)
        c_n = ws_dash.cell(idx_r, 9, f_new_v)
        c_v = ws_dash.cell(idx_r, 10, f_var)
        c_e = ws_dash.cell(idx_r, 11, note_txt)

        c_m.font, c_m.alignment = f_bold, al_left
        c_o.font, c_o.fill, c_o.alignment, c_o.number_format = f_old, fill_old_cell, al_center, nfmt
        c_n.font, c_n.fill, c_n.alignment, c_n.number_format = f_new, fill_new_cell, al_center, nfmt
        c_v.font, c_v.alignment = f_bold, al_center
        c_v.number_format = f"+{nfmt};-{nfmt};{nfmt}" if '"' not in nfmt else "+0.0;-0.0;0.0"
        c_e.font, c_e.alignment = f_data, al_left
        for ci in range(6, 13):
            ws_dash.cell(idx_r, ci).border = border_cell

    # Match-Rate Scorecard Table on Dashboard (Rows 16..23, Cols F..L)
    ws_dash.merge_cells("F16:L16")
    ws_dash["F16"] = "🎯 بطاقة نسب التطابق بين الخطة القديمة والتدقيق الهندسي الجديد V3 (192 Coils Match Scorecard)"
    ws_dash["F16"].font, ws_dash["F16"].fill, ws_dash["F16"].alignment = f_hdr, fill_chk_hdr, al_left
    ws_dash.row_dimensions[16].height = 24

    ws_dash.merge_cells("F17:G17")
    sc_hdrs = [
        (6, "نطاق الفحص (Audit Check Domain)", fill_sub, "0F172A"),
        (8, "MATCH ✓\n(متطابق)", fill_green, GREEN_FG),
        (9, "MINOR / MISSING\n(فرق طفيف/مفقود)", fill_amber, AMBER_FG),
        (10, "MISMATCH ✗\n(غير متطابق)", fill_red, RED_FG),
        (11, "نسبة التطابق\nMatch %", fill_new_cell, NEW_CELL_FG),
        (12, "معيار التطابق\nTolerance Rule", fill_sub, "0F172A"),
    ]
    ws_dash.row_dimensions[17].height = 28
    for col_i, h, fl, fg in sc_hdrs:
        c = ws_dash.cell(17, col_i, h)
        c.font = Font(name="Calibri", size=9, bold=True, color=fg)
        c.fill, c.alignment, c.border = fl, al_center, border_cell
    ws_dash.cell(17, 7).border = border_cell

    scorecard_domains = [
        ("1. التريم غير الطبيعي (Abnormal Trim)", f'=COUNTIF({P}!T{pp_start_row}:T{pp_end_row},"MATCH ✓")', 0, f'=COUNTIF({P}!T{pp_start_row}:T{pp_end_row},"MISMATCH ✗")', "±1.5 mm"),
        ("2. الطول الخطي (Coil Length)", f'=COUNTIF({P}!X{pp_start_row}:X{pp_end_row},"MATCH ✓")', f'=COUNTIF({P}!X{pp_start_row}:X{pp_end_row},"MINOR DIFF ~")+COUNTIF({P}!X{pp_start_row}:X{pp_end_row},"MISSING ⚠")', f'=COUNTIF({P}!X{pp_start_row}:X{pp_end_row},"MISMATCH ✗")', "±1.5%"),
        ("3. الوزن بعد الطلاء (EXIT Weight)", f'=COUNTIF({P}!AF{pp_start_row}:AF{pp_end_row},"MATCH ✓")', f'=COUNTIF({P}!AF{pp_start_row}:AF{pp_end_row},"MINOR DIFF ~")', f'=COUNTIF({P}!AF{pp_start_row}:AF{pp_end_row},"MISMATCH ✗")', "±2% Match / ±5% Minor"),
        ("4. وزن الشرحة الواحدة (Slit Weight W1)", f'=COUNTIF({P}!AO{pp_start_row}:AO{pp_end_row},"MATCH ✓")', f'=COUNTIF({P}!AO{pp_start_row}:AO{pp_end_row},"MINOR DIFF ~")+COUNTIF({P}!AO{pp_start_row}:AO{pp_end_row},"MISSING ⚠")', f'=COUNTIF({P}!AO{pp_start_row}:AO{pp_end_row},"MISMATCH ✗")', "±2% Match / ±5% Minor"),
        ("5. كمية الدهان السائل (Wet Paint)", f'=COUNTIF({P}!AJ{pp_start_row}:AJ{pp_end_row},"MATCH ✓")', f'=COUNTIF({P}!AJ{pp_start_row}:AJ{pp_end_row},"MINOR DIFF ~")+COUNTIF({P}!AJ{pp_start_row}:AJ{pp_end_row},"MISSING ⚠")', f'=COUNTIF({P}!AJ{pp_start_row}:AJ{pp_end_row},"MISMATCH ✗")', "±10% Match / ±25% Minor"),
        ("6. القطر الخارجي OD (Plain/Diam/Stuc)", f'=COUNTIF({P}!AY{pp_start_row}:AY{pp_end_row},"MATCH*")', f'=COUNTIF({P}!AY{pp_start_row}:AY{pp_end_row},"MISSING ⚠")', f'=COUNTIF({P}!AY{pp_start_row}:AY{pp_end_row},"MISMATCH ✗")+COUNTIF({P}!AY{pp_start_row}:AY{pp_end_row},"CORRUPT ✗")', "±3.5 cm per profile"),
    ]
    for idx_sc, (dname, f_m, f_min, f_mis, tol_txt) in enumerate(scorecard_domains, 18):
        ws_dash.row_dimensions[idx_sc].height = 22
        ws_dash.merge_cells(start_row=idx_sc, start_column=6, end_row=idx_sc, end_column=7)
        c_d = ws_dash.cell(idx_sc, 6, dname)
        c_m = ws_dash.cell(idx_sc, 8, f_m)
        c_mi = ws_dash.cell(idx_sc, 9, f_min)
        c_ms = ws_dash.cell(idx_sc, 10, f_mis)
        c_pct = ws_dash.cell(idx_sc, 11, f"=IF((H{idx_sc}+I{idx_sc}+J{idx_sc})>0,H{idx_sc}/(H{idx_sc}+I{idx_sc}+J{idx_sc}),0)")
        c_tol = ws_dash.cell(idx_sc, 12, tol_txt)

        c_d.font, c_d.alignment = f_bold, al_left
        c_m.font, c_m.fill, c_m.alignment, c_m.number_format = Font(bold=True, color=GREEN_FG), fill_green, al_center, "#,##0"
        c_mi.font, c_mi.fill, c_mi.alignment, c_mi.number_format = Font(bold=True, color=AMBER_FG), fill_amber, al_center, "#,##0"
        c_ms.font, c_ms.fill, c_ms.alignment, c_ms.number_format = Font(bold=True, color=RED_FG), fill_red, al_center, "#,##0"
        c_pct.font, c_pct.fill, c_pct.alignment, c_pct.number_format = f_new, fill_new_cell, al_center, "0.0%"
        c_tol.font, c_tol.alignment = f_data, al_center
        for ci in range(6, 13):
            ws_dash.cell(idx_sc, ci).border = border_cell

    # Key Management Takeaways Box
    ws_dash.merge_cells("A21:D21")
    ws_dash["A21"] = "💡 أبرز الاستنتاجات التنفيذية للإدارة (Key Takeaways V3)"
    ws_dash["A21"].font, ws_dash["A21"].fill, ws_dash["A21"].alignment = f_hdr, fill_slate, al_left
    takeaways = [
        "1) بعد تطبيق قاعدة ترميز اللون (كود مفرد = Single 25µm [184 كويل]، كود بقسمين '/' = Double 45µm [8 كويلات]) ارتفع تطابق وزن الخروج إلى 96.9% (186/192).",
        "2) تطابق القطر الخارجي OD للسادة ارتفع بقوة (متوسط فرق +2.7 سم فقط)، وللنقشات يظهر القطر المحسوب للدايموند (+6–7 سم) والستوكو (+14–20 سم) بجانبه.",
        "3) تم رصد 14 كويلاً حرجاً في Production Plan (وزن دخول > وزن كويل في R42، تلف معادلة OD2=1290 في R5، تعارض كود اللون F vs T في R89، ومخالفات SLIT MIN/MAX).",
        "4) ورقة Slitting Only بها 36 صفاً منزاح الأعمدة و19 كويلاً بسكراب حرج (>15% حتى 28.5%) — تم توحيدها وتدقيقها بالكامل في التبويب الرابع."
    ]
    for off_t, tk in enumerate(takeaways, 22):
        ws_dash.merge_cells(start_row=off_t, start_column=1, end_row=off_t, end_column=4)
        tc = ws_dash.cell(off_t, 1, tk)
        tc.font, tc.alignment, tc.fill = f_data, al_left, fill_zebra if off_t % 2 == 0 else PatternFill("solid", fgColor="FFFFFF")
        ws_dash.row_dimensions[off_t].height = 30
        for ci in range(1, 5):
            ws_dash.cell(off_t, ci).border = border_cell

    # Chart 1: Match Scorecard
    chart1 = BarChart()
    chart1.type = "col"
    chart1.grouping = "stacked"
    chart1.overlap = 100
    chart1.style = 10
    chart1.title = "Old vs New Match Scorecard V3 (192 Coils)"
    chart1.y_axis.title = "Number of Coils"
    data1 = Reference(ws_dash, min_col=8, max_col=10, min_row=17, max_row=23)
    cats1 = Reference(ws_dash, min_col=6, min_row=18, max_row=23)
    chart1.add_data(data1, titles_from_data=True)
    chart1.set_categories(cats1)
    chart1.series[0].graphicalProperties.solidFill = "22C55E"
    chart1.series[1].graphicalProperties.solidFill = "F59E0B"
    chart1.series[2].graphicalProperties.solidFill = "EF4444"
    chart1.width = 18
    chart1.height = 10
    ws_dash.add_chart(chart1, "A27")

    # Chart 2: Old vs New EXIT Weight by Gauge
    chart2 = BarChart()
    chart2.type = "col"
    chart2.style = 11
    chart2.title = "OLD Plan EXIT (+5%) vs NEW True EXIT Weight (by Gauge)"
    chart2.y_axis.title = "Weight (kg)"
    data2 = Reference(ws_paint, min_col=7, max_col=8, min_row=10, max_row=13)
    cats2 = Reference(ws_paint, min_col=1, min_row=11, max_row=13)
    chart2.add_data(data2, titles_from_data=True)
    chart2.set_categories(cats2)
    chart2.series[0].graphicalProperties.solidFill = "64748B"
    chart2.series[1].graphicalProperties.solidFill = "0284C7"
    chart2.width = 18
    chart2.height = 10
    ws_dash.add_chart(chart2, "G27")

    for s in [ws_dash, ws_crit, ws_pp, ws_so, ws_paint]:
        auto_fit(s)
    ws_dash.column_dimensions["A"].width = 30
    ws_dash.column_dimensions["B"].width = 12
    ws_dash.column_dimensions["C"].width = 10
    ws_dash.column_dimensions["D"].width = 32
    ws_dash.column_dimensions["E"].width = 3
    ws_dash.column_dimensions["F"].width = 20
    ws_dash.column_dimensions["G"].width = 18
    ws_dash.column_dimensions["H"].width = 15
    ws_dash.column_dimensions["I"].width = 15
    ws_dash.column_dimensions["J"].width = 14
    ws_dash.column_dimensions["K"].width = 24
    ws_dash.column_dimensions["L"].width = 26

    ws_crit.column_dimensions["H"].width = 62
    ws_crit.column_dimensions["I"].width = 48
    ws_pp.column_dimensions["E"].width = 24
    ws_pp.column_dimensions["BA"].width = 66
    ws_pp.column_dimensions["AY"].width = 18
    ws_so.column_dimensions["AD"].width = 60
    ws_so.column_dimensions["AB"].width = 18
    ws_paint.column_dimensions["J"].width = 42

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
    out_wb = generate_audit_excel_v3(coils, trials, slit_only, params, source_filename=input_path)
    out_wb.save(output_path)
    return coils, trials, slit_only


# ==============================================================================
# 4. INTERACTIVE STREAMLIT DASHBOARD UI (V3 — COLOR-CODE SINGLE/DOUBLE RULE)
# ==============================================================================
def run_streamlit_app():
    import streamlit as st

    st.set_page_config(page_title="Orbit Plan Engineering Auditor V3", layout="wide", page_icon="🛡️")

    st.markdown("""
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap');
        html, body, [class*="css"] { font-family: 'Cairo', sans-serif !important; }
        .hero-box {
            background: linear-gradient(135deg, #0f172a 0%, #1e293b 60%, #0f172a 100%);
            border: 1px solid rgba(56,189,248,0.3); border-left: 6px solid #38bdf8;
            border-radius: 14px; padding: 20px 26px; margin-bottom: 16px;
        }
        .hero-box h1 { color: #f8fafc; margin: 0; font-size: 1.55rem; font-weight: 800; }
        .hero-box p { color: #94a3b8; margin: 4px 0 0 0; font-size: 0.92rem; }
        .legend-bar { display: flex; flex-wrap: wrap; gap: 10px; margin-bottom: 18px; }
        .lg-pill { padding: 6px 14px; border-radius: 8px; font-size: 0.85rem; font-weight: 700; }
        [data-testid="stMetric"] {
            background: rgba(30, 41, 59, 0.78); border: 1px solid rgba(148,163,184,0.2);
            border-top: 3px solid #38bdf8; border-radius: 12px; padding: 14px 16px;
        }
        </style>
    """, unsafe_allow_html=True)

    st.markdown("""
        <div class="hero-box">
            <h1>🛡️ نظام أوربيت للتدقيق الهندسي لخطط الإنتاج (V3 — كشف تلقائي لـ Single/Double من كود اللون)</h1>
            <p>كود اللون المفرد (مثل PL1257944) = <b>Single Coat 25µm</b> | كود اللون بقسمين '/' (مثل PL1207990/PL1207990) = <b>Double Coat 45µm</b> — مع مقارنة ملونة للقديم مقابل الجديد.</p>
        </div>
        <div class="legend-bar">
            <span class="lg-pill" style="background:#334155; color:#e2e8f0; border:1px solid #64748b;">⬜ رمادي [OLD] = خطة التخطيط القديمة</span>
            <span class="lg-pill" style="background:#0c4a6e; color:#bae6fd; border:1px solid #38bdf8;">🟦 أزرق [NEW] = التدقيق الهندسي الجديد</span>
            <span class="lg-pill" style="background:#14532d; color:#bbf7d0; border:1px solid #22c55e;">🟩 أخضر = MATCH ✓ (تطابق)</span>
            <span class="lg-pill" style="background:#78350f; color:#fde68a; border:1px solid #f59e0b;">🟨 أصفر = MINOR DIFF ~ (فرق طفيف / مراجعة)</span>
            <span class="lg-pill" style="background:#7f1d1d; color:#fecaca; border:1px solid #ef4444;">🟥 أحمر = MISMATCH ✗ / CRITICAL (عدم تطابق)</span>
            <span class="lg-pill" style="background:#4c1d95; color:#ede9fe; border:1px solid #a78bfa;">🟪 بنفسجي = Double Coat ('/') / Stucco</span>
        </div>
    """, unsafe_allow_html=True)

    st.sidebar.header("⚙️ ثوابت المعايرة الهندسية")
    params = dict(DEFAULT_PARAMS)
    params["dft_single_um"] = st.sidebar.number_input("سماكة Single Coat — كود مفرد (µm)", 10.0, 40.0, 25.0, 1.0)
    params["dft_double_um"] = st.sidebar.number_input("سماكة Double Coat — كود بقسمين '/' (µm)", 25.0, 80.0, 45.0, 1.0)
    params["rho_dry_paint"] = st.sidebar.number_input("كثافة طبقة الطلاء الجافة (g/cm³)", 1.00, 2.00, 1.40, 0.05)
    params["rho_wet_paint"] = st.sidebar.number_input("كثافة الدهان السائل (g/cm³)", 1.00, 1.80, 1.30, 0.05)
    params["volume_solids"] = st.sidebar.slider("نسبة المواد الصلبة بالدهان (Volume Solids %)", 35, 65, 48) / 100.0
    st.sidebar.divider()
    st.sidebar.subheader("📏 معاملات الرص لحساب القطر (OD)")
    params["pf_plain_coated"] = st.sidebar.slider("Plain — سادة مطلي (%)", 88.0, 99.0, 95.5, 0.5) / 100.0
    params["pf_plain_mill"] = st.sidebar.slider("Plain Mill — تشريح سادة (%)", 85.0, 99.0, 91.5, 0.5) / 100.0
    params["pf_diamond"] = st.sidebar.slider("Diamond — نقشة دايموند (%)", 70.0, 92.0, 77.0, 0.5) / 100.0
    params["pf_stucco"] = st.sidebar.slider("Stucco — نقشة ستوكو (%)", 65.0, 85.0, 73.0, 0.5) / 100.0
    params["spool_id_add_mm"] = st.sidebar.number_input("إضافة السبول على القطر الداخلي (mm) [2 × 12 = 24]", 0.0, 40.0, 24.0, 1.0)
    params["max_normal_trim_mm"] = st.sidebar.number_input("حد التريم الطبيعي الأقصى (mm)", 20.0, 150.0, 60.0, 5.0)

    uploaded = st.file_uploader("📂 ارفع ملف خطة الإنتاج من مدير التخطيط (.xlsx)", type=["xlsx"])
    if not uploaded:
        st.info("⬆️ ارفع ملف Excel للخطة لعرض المقارنة الملونة وتصدير ملف الإكسل الإداري المعتمد V3.")
        return

    file_bytes = uploaded.read()
    wb_v = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    wb_f = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=False)

    coils, trials = parse_production_plan(wb_v, wb_f, params)
    slit_only = parse_slitting_only(wb_v, params)

    df_pp = pd.DataFrame(coils)
    df_so = pd.DataFrame(slit_only)

    crit_pp = int((df_pp["severity"] == "CRITICAL").sum()) if not df_pp.empty else 0
    warn_pp = int((df_pp["severity"] == "WARNING").sum()) if not df_pp.empty else 0
    crit_so = int((df_so["severity"] == "CRITICAL").sum()) if not df_so.empty else 0
    dbl_cnt = int((df_pp["coat_mode"] == "double").sum()) if not df_pp.empty else 0
    sgl_cnt = int((df_pp["coat_mode"] == "single").sum()) if not df_pp.empty else 0

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("إجمالي الكويلات المدققة", f"{len(df_pp) + len(df_so):,}", f"{sgl_cnt} Single | {dbl_cnt} Double | {len(df_so)} تشريح")
    k2.metric("أخطاء حرجة (CRITICAL)", f"{crit_pp + crit_so}", f"{crit_pp} طلاء | {crit_so} تشريح")
    k3.metric("تحذيرات للمراجعة (WARNING)", f"{warn_pp}", f"خطة الطلاء")
    k4.metric("[NEW] الوزن بعد الطلاء", f"{df_pp['true_exit_kg'].sum():,.0f} kg" if not df_pp.empty else "0", f"{(df_pp['true_exit_kg'].sum() - df_pp['exit_plan'].sum()):+,.0f} kg عن القديم" if not df_pp.empty else "")
    k5.metric("[NEW] الدهان السائل المطلوب", f"{df_pp['wet_paint_kg'].sum():,.0f} kg" if not df_pp.empty else "0")

    out_wb = generate_audit_excel_v3(coils, trials, slit_only, params, source_filename=uploaded.name)
    buf = io.BytesIO()
    out_wb.save(buf)
    buf.seek(0)
    out_name = f"Orbit_Audit_V5_{uploaded.name}"
    st.download_button(
        label="📥 تحميل ملف الإكسل الإداري المعتمد (V3 — قاعدة كود اللون Single/Double + مقارنة ملونة + معادلات حية)",
        data=buf,
        file_name=out_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    def _style_status(val):
        s = str(val)
        if "MATCH PLAIN" in s or s in ("MATCH ✓", "PASS"):
            return "background-color: #14532d; color: #bbf7d0; font-weight: bold;"
        if "DIAMOND" in s:
            return "background-color: #115e59; color: #ccfbf1; font-weight: bold;"
        if "STUCCO" in s or s == "double":
            return "background-color: #4c1d95; color: #ede9fe; font-weight: bold;"
        if "MINOR" in s or "MISSING" in s or s == "WARNING" or "SHIFTED" in s:
            return "background-color: #78350f; color: #fde68a; font-weight: bold;"
        if "MISMATCH" in s or "CORRUPT" in s or s == "CRITICAL":
            return "background-color: #7f1d1d; color: #fecaca; font-weight: bold;"
        return ""

    t1, t2, t3 = st.tabs(["🚨 سجل الأخطاء والتوضيحات", "🎨 مقارنة Production Plan (قديم vs جديد)", "🔪 مقارنة Slitting Only"])

    with t1:
        if not df_pp.empty:
            exc = df_pp[df_pp["severity"] != "PASS"][["row", "so", "customer", "man", "color_code", "coat_mode", "exit_plan", "true_exit_kg", "od1_plan", "od_plain_cm", "od_profile_match", "severity", "issues"]]
            st.dataframe(exc.style.map(_style_status, subset=["coat_mode", "od_profile_match", "severity"]), use_container_width=True)

    with t2:
        c_f1, c_f2 = st.columns(2)
        with c_f1:
            sev_f = st.multiselect("تصفية الحالة:", ["CRITICAL", "WARNING", "PASS"], default=["CRITICAL", "WARNING", "PASS"])
        with c_f2:
            mode_f = st.multiselect("تصفية نظام الطلاء:", ["single", "double"], default=["single", "double"])
        vdf = df_pp[df_pp["severity"].isin(sev_f) & df_pp["coat_mode"].isin(mode_f)][[
            "row", "so", "customer", "man", "color_code", "coat_mode", "dft_um",
            "abn_trim_plan", "true_abn_trim", "plan_len", "true_len_m",
            "exit_plan", "true_exit_kg", "req_paint_plan", "wet_paint_kg",
            "w1_plan", "true_w1_kg", "od1_plan", "od_plain_cm", "od_diamond_cm", "od_stucco_cm",
            "od_profile_match", "severity", "issues"
        ]]
        old_cols = ["abn_trim_plan", "plan_len", "exit_plan", "req_paint_plan", "w1_plan", "od1_plan"]
        new_cols = ["true_abn_trim", "true_len_m", "true_exit_kg", "wet_paint_kg", "true_w1_kg", "od_plain_cm", "od_diamond_cm", "od_stucco_cm"]
        styled = (
            vdf.style
            .set_properties(subset=old_cols, **{"background-color": "#1e293b", "color": "#cbd5e1"})
            .set_properties(subset=new_cols, **{"background-color": "#0c4a6e", "color": "#e0f2fe", "font-weight": "bold"})
            .map(_style_status, subset=["coat_mode", "od_profile_match", "severity"])
        )
        st.dataframe(styled, use_container_width=True)

    with t3:
        if not df_so.empty:
            vso = df_so[["row", "layout_status", "so", "customer", "man", "total_trim", "scrap_pct", "w1_plan", "true_w1", "od1_plan", "od_plain_cm", "od_diamond_cm", "od_stucco_cm", "severity", "issues"]]
            st.dataframe(
                vso.style
                .set_properties(subset=["w1_plan", "od1_plan"], **{"background-color": "#1e293b", "color": "#cbd5e1"})
                .set_properties(subset=["true_w1", "od_plain_cm", "od_diamond_cm", "od_stucco_cm"], **{"background-color": "#0c4a6e", "color": "#e0f2fe", "font-weight": "bold"})
                .map(_style_status, subset=["layout_status", "severity"]),
                use_container_width=True,
            )


if __name__ == "__main__":
    try:
        from streamlit.runtime.scriptrunner import get_script_run_ctx
        in_streamlit = get_script_run_ctx() is not None
    except Exception:
        in_streamlit = False

    if in_streamlit:
        run_streamlit_app()
    else:
        in_file = sys.argv[1] if len(sys.argv) > 1 else "Production Plan 28-6-2026 modified.xlsx"
        out_file = sys.argv[2] if len(sys.argv) > 2 else "Orbit_Production_Plan_Audit_28-6-2026-v5.xlsx"
        coils, trials, slit_only = run_cli_audit(in_file, out_file)
        print(f"Generated {out_file} | Production Plan={len(coils)}, Trials={len(trials)}, Slitting Only={len(slit_only)}")
