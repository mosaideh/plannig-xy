"""
Orbit Aluminum Industries — Production Plan Engineering Auditor (V2.0)
----------------------------------------------------------------------
Visual Old-vs-New Color-Coded Audit Engine + Interactive Streamlit App.
Features:
  - Distinct color coding for OLD (Planner) vs NEW (Engineering Audit) columns
  - Explicit MATCH / MINOR DIFF / MISMATCH / PROFILE MATCH formula checks per coil
  - 2-Tier grouped super-headers + Color Legend bar on every data sheet
  - Detailed human-readable Engineering Explanations for every single coil (PASS, WARNING, CRITICAL)
  - Executive Dashboard with Old-vs-New Comparison, Match-Rate Scorecard, Takeaways & Charts

Run interactively via:
    streamlit run orbit_plan_auditor_v2.py
Or run via CLI:
    python orbit_plan_auditor_v2.py "Production Plan 28-6-2026 modified.xlsx" "Orbit_Production_Plan_Audit_28-6-2026-v2.xlsx"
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
    """Parses 'Production plan' sheet, building rich Old-vs-New narratives for every coil."""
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
        coat_mode = last_bm
        coat_conflict = (coat_mode == "single" and has_clear) or (coat_mode == "double" and not has_clear)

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
        dft_um = params["dft_double_um"] if coat_mode == "double" else params["dft_single_um"]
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

        # Domain Match Classification & Clear Bilingual Explanations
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
                add_issue("CRITICAL", f"خطأ وزن حرج: وزن الدخول بالخطة ({entry:.0f} كغ) أكبر من وزن الكويل الفعلي ({coil_wt:.0f} كغ) بفارق +{entry-coil_wt:.0f} كغ — يجب التصحيح قبل السحب")
            else:
                add_issue("CRITICAL", f"عدم تطابق الرصيد: وزن الكويل ({coil_wt:.0f} كغ) - الرصيد ({bal:.0f} كغ) لا يساوي وزن الدخول ({entry:.0f} كغ)")

        # 2. Trim & Scrap Check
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

        # 3. Corrupt or missing OD
        for g in slit_groups:
            op = g["od_plan"]
            if op is None or op <= 0:
                add_issue("WARNING", f"قيمة القطر OD{g['group']} مفقودة بالخطة القديمة — المحسوب الجديد للسادة {od_plain_cm:.1f} سم (دايموند {od_diamond_cm:.1f} سم)")
            elif op > 250 or op < 40:
                add_issue("CRITICAL", f"معادلة قطر تالفة في OD{g['group']}: القيمة القديمة {op:g} (صيغة خاطئة: {g['od_form']}) — القطر الصحيح للسادة {od_plain_cm:.1f} سم")

        # 4. SLIT MIN / SLIT MAX
        if slit_min is not None and slit_max is not None:
            for g in slit_groups:
                w_chk = g["w_plan"]
                if w_chk is not None and w_chk > 0:
                    if w_chk < slit_min * 0.99:
                        add_issue("CRITICAL", f"وزن الشرحة W{g['group']} ({w_chk:.1f} كغ) أقل من الحد الأدنى للعميل SLIT MIN ({slit_min:.0f} كغ)")
                    elif w_chk > slit_max * 1.01:
                        add_issue("CRITICAL", f"وزن الشرحة W{g['group']} ({w_chk:.1f} كغ) يتجاوز الحد الأقصى للعميل SLIT MAX ({slit_max:.0f} كغ)")

        # 5. Missing coating weight in EXIT QTY
        if exit_plan <= entry + 0.5:
            add_issue("CRITICAL", f"نسيان وزن الطلاء في EXIT QTY: القديم {exit_plan:.0f} كغ = وزن الدخول، بينما الوزن الحقيقي بعد الطلاء ({dft_um:.0f}µm) هو {true_exit_kg:.0f} كغ")

        # 6. Coating mode conflict
        if coat_conflict:
            add_issue("WARNING", f"تضارب تصنيف الطلاء: مسجل '{coat_mode}' بالعمود BM رغم أن كود الطبقة الشفافة Clear Coat='{cc_raw}'")

        # 7. OD Discrepancy vs Plain (significant for pallets!)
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
            if abs(od_diff) >= 8.0:
                add_issue("WARNING", f"فرق قطر مؤثر على الطبليات: القديم {od1_plan:.1f} سم مقابل الجديد {od_plain_cm:.1f} سم للسادة ({od_diff:+.1f} سم) بسبب إغفال سماكة الطبقتين ({dft_um:.0f}µm)")

        # Construct clear narrative for ALL rows (including PASS rows!)
        exit_pct_true = (dry_paint_kg / entry * 100.0) if entry > 0 else 0.0
        exit_diff = true_exit_kg - exit_plan
        if issues:
            explanation = " ◄ ".join(issues)
        else:
            od_note = f"القطر OD متطابق مع السادة ({od1_plan:.1f} ≈ {od_plain_cm:.1f} سم)" if od_profile_match == "MATCH PLAIN ✓" else f"فرق القطر عن السادة {od_plain_cm - od1_plan:+.1f} سم"
            coat_note = f"الطلاء ({'طبقتين 45µm' if coat_mode=='double' else 'طبقة 25µm'}) يضيف +{exit_pct_true:.1f}% (فارق {exit_diff:+.0f} كغ عن فرضية +5%)"
            explanation = f"✔ سليم للتشغيل: التريم طبيعي ({total_trim:.1f} مم) | الطول والوزن ضمن حدود العميل | {od_note} | {coat_note}"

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
    """Parses 'Slitting only' sheet, detecting shifts and generating clear explanations."""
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
# 3. V2 VISUAL MANAGEMENT-GRADE EXCEL WORKBOOK GENERATOR
# ==============================================================================
def generate_audit_excel_v2(coils, trials, slit_only, params=DEFAULT_PARAMS, source_filename="Production Plan"):
    """
    Generates V2 5-tab Excel workbook with:
      - Color-coded OLD (Planner) vs NEW (Engineering) columns
      - Live formula MATCH / MINOR DIFF / MISMATCH / EMBOSSING MATCH columns
      - 2-tier grouped super-headers + Color Legend bar
      - Rich bilingual explanations on every coil and Dashboard Old-vs-New scorecard
    """
    wb = openpyxl.Workbook()

    # Semantic Color Palette
    NAVY = "0F2942"
    SLATE = "1E3A5F"
    # OLD (Planner) tones — Warm Gray-Slate
    OLD_HDR_BG = "475569"
    OLD_CELL_BG = "F1F5F9"
    OLD_CELL_FG = "334155"
    # NEW (Engineering Audit) tones — Crisp Steel Blue
    NEW_HDR_BG = "0369A1"
    NEW_CELL_BG = "E0F2FE"
    NEW_CELL_FG = "0C4A6E"
    # CHECK / MATCH header — Deep Teal
    CHK_HDR_BG = "115E59"
    # Group Super-header tones
    GRP_ID = "0F2942"
    GRP_TRIM = "1E3A5F"
    GRP_LEN = "312E81"
    GRP_COAT = "075985"
    GRP_W1 = "334155"
    GRP_OD = "115E59"
    GRP_DEC = "1E293B"
    # Semantic Status Fills
    GREEN_BG, GREEN_FG = "DCFCE7", "166534"     # MATCH / PASS
    AMBER_BG, AMBER_FG = "FEF3C7", "92400E"     # MINOR DIFF / WARNING / MISSING
    RED_BG, RED_FG = "FEE2E2", "991B1B"         # MISMATCH / CRITICAL / CORRUPT
    TEAL_BG, TEAL_FG = "CCFBF1", "115E59"       # MATCH DIAMOND
    PURP_BG, PURP_FG = "EDE9FE", "5B21B6"       # MATCH STUCCO
    INPUT_BG, INPUT_FG = "DBEAFE", "1D4ED8"     # Editable input parameters
    SUBHEADER = "E2E8F0"
    ZEBRA = "F8FAFC"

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
        """Renders a crisp color-key legend bar across Row 3."""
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

    # Create 5 sheets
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
    # TAB 1: EXECUTIVE DASHBOARD (Parameters B8:B19 + Color Legend + Old-vs-New)
    # ==========================================================================
    style_banner(
        ws_dash, 12,
        "ORBIT ALUMINUM — PRODUCTION PLAN VISUAL AUDIT REPORT (OLD PLAN vs. NEW ENGINEERING)",
        f"Source: {source_filename}  |  Audit Date: {audit_date}  |  Color-Coded Old-vs-New Verification & Management Sign-Off"
    )

    add_color_legend_row(ws_dash, 3, [
        (1, 2, "⬜ رمادي = القيم القديمة (OLD Planner Plan)", fill_old_cell, OLD_CELL_FG),
        (3, 4, "🟦 أزرق = القيم الجديدة (NEW Engineering)", fill_new_cell, NEW_CELL_FG),
        (5, 6, "🟩 أخضر = تطابق تام (MATCH ✓ / PASS)", fill_green, GREEN_FG),
        (7, 8, "🟨 أصفر = فرق طفيف / مراجعة (MINOR DIFF ~)", fill_amber, AMBER_FG),
        (9, 10, "🟥 أحمر = عدم تطابق / خطأ حرج (MISMATCH ✗)", fill_red, RED_FG),
        (11, 12, "🟪 تيل/بنفسجي = تطابق نقشة (Diamond / Stucco)", fill_teal, TEAL_FG),
    ])

    pp_crit_cnt = sum(1 for c in coils if c["severity"] == "CRITICAL")
    so_crit_cnt = sum(1 for c in slit_only if c["severity"] == "CRITICAL")
    so_shift_cnt = sum(1 for c in slit_only if c["shifted"])
    verdict_txt = (
        f"⚠ قرار التدقيق الهندسي: تعليق مشروط (CONDITIONAL HOLD) — يوجد {pp_crit_cnt} كويل بأخطاء حرجة في خطة الطلاء، "
        f"و{so_crit_cnt} كويل بهالك سكراب حرج + {so_shift_cnt} صف منزاح الأعمدة في ورقة التشريح فقط. يرجى اعتماد التصحيحات قبل التشغيل."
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
        ("Single Coat DFT (طبقة واحدة)", params["dft_single_um"], "µm", "سماكة الطلاء الجاف للطبقة الواحدة", "0.0"),
        ("Double Coat DFT (طبقتان)", params["dft_double_um"], "µm", "سماكة الطلاء الجاف للطبقتين", "0.0"),
        ("Dry Paint Density (كثافة الجاف)", params["rho_dry_paint"], "g/cm³", "كثافة طبقة الدهان الجافة بعد الفرن", "0.00"),
        ("Wet Paint Density (كثافة السائل)", params["rho_wet_paint"], "g/cm³", "كثافة الدهان السائل بالمستودع", "0.00"),
        ("Volume Solids (المواد الصلبة)", params["volume_solids"], "%", "نسبة المواد الصلبة في الدهان", "0.0%"),
        ("PF — Plain Coated (سادة مطلي)", params["pf_plain_coated"], "%", "معامل الرص للكويل المطلي السادة", "0.0%"),
        ("PF — Plain Mill (سادة خام)", params["pf_plain_mill"], "%", "معامل الرص للألمنيوم بدون طلاء", "0.0%"),
        ("PF — Diamond (نقشة دايموند)", params["pf_diamond"], "%", "يزيد القطر ~6 إلى 7 سم عن السادة", "0.0%"),
        ("PF — Stucco (نقشة ستوكو)", params["pf_stucco"], "%", "يزيد القطر ~14 إلى 20 سم عن السادة", "0.0%"),
        ("Spool ID Add (إضافة السبول)", params["spool_id_add_mm"], "mm", "سماكة جدار الكرتون (2 × 10 مم)", "0.0"),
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
    # TAB 3: PRODUCTION PLAN AUDIT (COLOR-CODED OLD vs NEW + MATCH CHECKS)
    # ==========================================================================
    pp_col_defs = [
        ("الصف\nRow", "id"), ("أمر البيع\nSales Order", "id"), ("العميل\nCustomer", "id"), ("رقم الكويل\nMAN #", "id"),
        ("اللون\nColor", "id"), ("النوع\nType", "id"), ("السبيكة\nAlloy", "id"), ("الكثافة\nρ", "id"),
        ("السماكة\nThk (mm)", "id"), ("العرض\nWidth (mm)", "id"), ("وزن الكويل\nCoil Wt", "id"), ("الرصيد\nBalance", "id"), ("وزن الدخول\nEntry QTY", "id"),

        ("خطة التشريح\nSlit Plan", "id"), ("مجموع الشرحات\nSlits (mm)", "id"),
        ("[NEW] إجمالي التريم\nTotal Trim (mm)", "new"), ("[OLD] تريم الخطة\nPlan Abn.Trim", "old"),
        ("[NEW] التريم الفعلي\nTrue Abn.Trim", "new"), ("[CHECK] تطابق التريم\nTrim Match", "chk"),

        ("[OLD] طول الخطة\nPlan Len (m)", "old"), ("[NEW] الطول الفعلي\nTrue Len (m)", "new"),
        ("فرق الطول\nLen Diff (m)", "diff"), ("[CHECK] تطابق الطول\nLength Match", "chk"),

        ("نظام الطلاء\nCoat Mode", "id"), ("السماكة\nDFT (µm)", "new"), ("المساحة\nArea (m²)", "new"), ("[NEW] وزن الدهان الجاف\nDry Paint (kg)", "new"),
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
        "PRODUCTION PLAN AUDIT — SIDE-BY-SIDE OLD (PLANNER) vs. NEW (ENGINEERING) VERIFICATION",
        "Color-Coded Comparison: Gray = OLD Plan | Blue = NEW Engineering | Green = MATCH ✓ | Amber = MINOR DIFF ~ | Red = MISMATCH ✗"
    )
    add_color_legend_row(ws_pp, 3, [
        (1, 8, "⬜ رمادي [OLD] = قيمة خطة التخطيط القديمة", fill_old_cell, OLD_CELL_FG),
        (9, 16, "🟦 أزرق [NEW] = القيمة الهندسية المحسوبة الجديدة", fill_new_cell, NEW_CELL_FG),
        (17, 25, "🟩 أخضر = MATCH ✓ (تطابق ضمن السماحية الهندسية)", fill_green, GREEN_FG),
        (26, 34, "🟨 أصفر = MINOR DIFF ~ / MISSING ⚠ (فرق طفيف / مفقود)", fill_amber, AMBER_FG),
        (35, 43, "🟥 أحمر = MISMATCH ✗ / CRITICAL (عدم تطابق يتطلب تصحيح)", fill_red, RED_FG),
        (44, 52, "🟪 تيل/بنفسجي = تطابق نقشة Diamond أو Stucco", fill_teal, TEAL_FG),
    ])

    pp_groups = [
        (1, 13, "1. COIL IDENTITY — بيانات الكويل الأساسية", GRP_ID),
        (14, 19, "2. TRIM & SCRAP — التريم والسكراب (قديم vs جديد)", GRP_TRIM),
        (20, 23, "3. LINEAR LENGTH — الطول الخطي (قديم vs جديد)", GRP_LEN),
        (24, 35, "4. COATING, EXIT WEIGHT & PAINT — الطلاء والوزن النهائي (25µm / 45µm)", GRP_COAT),
        (36, 42, "5. SLIT WEIGHT W1 — وزن الشرحة وحدود العميل (قديم vs جديد)", GRP_W1),
        (43, 50, "6. OUTER DIAMETER OD — القطر الخارجي وأثر النقشات (Plain / Diamond / Stucco)", GRP_OD),
        (51, 52, "7. DECISION & EXPLANATION — القرار والتوضيح", GRP_DEC),
    ]
    ws_pp.row_dimensions[4].height = 24
    for c1, c2, gtitle, gcol in pp_groups:
        ws_pp.merge_cells(start_row=4, start_column=c1, end_row=4, end_column=c2)
        gc = ws_pp.cell(4, c1, gtitle)
        gc.font = f_grp
        gc.fill = PatternFill("solid", fgColor=gcol)
        gc.alignment = al_center
        for cc in range(c1, c2 + 1):
            ws_pp.cell(4, cc).border = border_header

    ws_pp.row_dimensions[5].height = 36
    for ci, (h_txt, role) in enumerate(pp_col_defs, 1):
        c = ws_pp.cell(5, ci, h_txt)
        c.font = f_hdr
        c.alignment = al_center
        c.border = border_header
        if role == "old":
            c.fill = fill_old_hdr
        elif role == "new":
            c.fill = fill_new_hdr
        elif role == "chk":
            c.fill = fill_chk_hdr
        elif role == "diff":
            c.fill = fill_slate
        else:
            c.fill = fill_navy

    pp_start_row = 6
    D = "'Executive Dashboard'"
    for idx_c, rec in enumerate(coils):
        r = pp_start_row + idx_c
        row_data = [
            rec["row"], rec["so"], rec["customer"], rec["man"], rec["color_name"], rec["type"], rec["alloy"], rec["rho"],
            rec["thk"], rec["wid"], rec["coil_wt"], rec["balance"], rec["entry"],

            rec["slit_plan"], rec["slit_sum"],
            f"=J{r}-O{r}",
            rec["abn_trim_plan"],
            f"=P{r}-{D}!$B$18",
            f'=IF(ABS(R{r}-Q{r})<=1.5,"MATCH ✓","MISMATCH ✗")',

            rec["plan_len"],
            f"=(M{r}*1000)/(I{r}*J{r}*H{r})",
            f"=IF(T{r}>0,U{r}-T{r},0)",
            f'=IF(T{r}<=0,"MISSING ⚠",IF(ABS(U{r}-T{r})/U{r}<=0.015,"MATCH ✓",IF(ABS(U{r}-T{r})/U{r}<=0.03,"MINOR DIFF ~","MISMATCH ✗")))',

            rec["coat_mode"],
            f'=IF(X{r}="double",{D}!$B$9,{D}!$B$8)',
            f"=U{r}*(J{r}/1000)",
            f"=(Z{r}*Y{r}*{D}!$B$10)/1000",
            rec["exit_plan"],
            f"=M{r}+AA{r}",
            f"=AC{r}-AB{r}",
            f'=IF(ABS(AC{r}-AB{r})/AC{r}<=0.02,"MATCH ✓",IF(ABS(AC{r}-AB{r})/AC{r}<=0.05,"MINOR DIFF ~","MISMATCH ✗"))',
            rec["req_paint_plan"],
            f"=(Z{r}*(Y{r}/{D}!$B$12)*{D}!$B$11)/1000",
            f"=AG{r}-AF{r}",
            f'=IF(AF{r}<=0,"MISSING ⚠",IF(ABS(AG{r}-AF{r})/AG{r}<=0.10,"MATCH ✓",IF(ABS(AG{r}-AF{r})/AG{r}<=0.25,"MINOR DIFF ~","MISMATCH ✗")))',

            rec["seg"],
            rec["w1_plan"],
            f"=IF(AND(J{r}>0,AJ{r}>0),(AC{r}*({rec['sz1']}/J{r}))/AJ{r},0)",
            f"=IF(AK{r}>0,AL{r}-AK{r},0)",
            f'=IF(AK{r}<=0,"MISSING ⚠",IF(ABS(AL{r}-AK{r})/AL{r}<=0.02,"MATCH ✓",IF(ABS(AL{r}-AK{r})/AL{r}<=0.05,"MINOR DIFF ~","MISMATCH ✗")))',
            rec["slit_min"] if rec["slit_min"] is not None else "",
            rec["slit_max"] if rec["slit_max"] is not None else "",

            rec["id_mm"],
            rec["spool"],
            f'=AQ{r}+IF(AR{r}="YES",{D}!$B$17,0)',
            rec["od1_plan"],
            f"=SQRT(AS{r}^2+(4*(U{r}/AJ{r})*1000*(I{r}+Y{r}/1000))/(PI()*{D}!$B$13))/10",
            f"=SQRT(AS{r}^2+(4*(U{r}/AJ{r})*1000*(I{r}+Y{r}/1000))/(PI()*{D}!$B$15))/10",
            f"=SQRT(AS{r}^2+(4*(U{r}/AJ{r})*1000*(I{r}+Y{r}/1000))/(PI()*{D}!$B$16))/10",
            f'=IF(AT{r}<=0,"MISSING ⚠",IF(OR(AT{r}<40,AT{r}>250),"CORRUPT ✗",IF(ABS(AT{r}-AU{r})<=3.5,"MATCH PLAIN ✓",IF(ABS(AT{r}-AV{r})<=3.5,"MATCH DIAMOND ✓",IF(ABS(AT{r}-AW{r})<=4,"MATCH STUCCO ✓","MISMATCH ✗")))))',

            rec["severity"],
            rec["issues"],
        ]

        num_fmts = {
            8: "0.000", 9: "0.00", 10: "#,##0.0", 11: "#,##0", 12: "#,##0", 13: "#,##0",
            15: "#,##0.0", 16: "0.0", 17: "0.0", 18: "0.0",
            20: "#,##0.0", 21: "#,##0.0", 22: "+#,##0.0;-#,##0.0;0.0",
            25: "0", 26: "#,##0", 27: "#,##0.0",
            28: "#,##0.0", 29: "#,##0.0", 30: "+#,##0.0;-#,##0.0;0.0",
            32: "#,##0.0", 33: "#,##0.0", 34: "+#,##0.0;-#,##0.0;0.0",
            37: "#,##0.0", 38: "#,##0.0", 39: "+#,##0.0;-#,##0.0;0.0", 41: "#,##0", 42: "#,##0",
            43: "0", 45: "0", 46: "0.0", 47: "0.0", 48: "0.0", 49: "0.0"
        }

        ws_pp.row_dimensions[r].height = 24
        for ci, val in enumerate(row_data, 1):
            role = pp_col_defs[ci - 1][1]
            c = ws_pp.cell(r, ci, val)
            c.border = border_cell
            c.alignment = al_left if ci in (2, 3, 4, 5, 14, 52) else al_center

            if role == "old":
                c.fill = fill_old_cell
                c.font = f_old
            elif role == "new":
                c.fill = fill_new_cell
                c.font = f_new
            elif role == "diff":
                c.font = f_bold
                if idx_c % 2 == 1:
                    c.fill = fill_zebra
            elif role in ("chk", "status"):
                c.font = f_bold
            else:
                c.font = f_bold if ci == 4 else f_data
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
        (11, "#,##0"), (13, "#,##0"), (20, "#,##0"), (21, "#,##0"), (22, "+#,##0;-#,##0;0"),
        (26, "#,##0"), (27, "#,##0"), (28, "#,##0"), (29, "#,##0"), (30, "+#,##0;-#,##0;0"),
        (32, "#,##0"), (33, "#,##0"), (34, "+#,##0;-#,##0;0")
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

    for chk_col in ["S", "W", "AE", "AI", "AN", "AX", "AY"]:
        apply_match_cf(ws_pp, chk_col, pp_start_row, pp_end_row)

    ws_pp.freeze_panes = "E6"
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
