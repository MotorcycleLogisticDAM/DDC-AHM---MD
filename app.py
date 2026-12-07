"""
app.py - Aplikasi Web Python (Flask) Project Logistic DDC (Pure Python - Tanpa Pandas/C++)
==========================================================================================
Kompatibel penuh dengan Python 3.11, 3.12, 3.13, 3.14, dan 3.15+ di Windows, Mac, dan Linux.
"""

import os
import json
from flask import Flask, render_template, request, jsonify, send_file
from db_excel import ExcelDatabase, PLANTS, EXPEDITIONS, parse_date_str, format_date_d_mmm_yy
from engine_ddc import (
    calculate_monthly_quota,
    calculate_and_balance_daily_quota,
    calculate_summary_and_performance,
    auto_balance_plant_allocation,
    calculate_all_plants_daily_allocation,
    calculate_mtd_gap_monitoring,
)
from wa_gateway import dispatch_wa_headless

app = Flask(__name__)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_PATH = os.environ.get("DDC_EXCEL_PATH", os.path.join(BASE_DIR, "DDC.xlsx"))

# Integrasi Database: Prioritaskan Supabase Cloud Database (Real-time Multi-Device)
USE_SUPABASE = os.environ.get("USE_SUPABASE", "1") == "1"
if USE_SUPABASE:
    try:
        from db_supabase import SupabaseDatabase
        db = SupabaseDatabase(EXCEL_PATH)
        print("✓ Connected to Supabase Cloud Database (Real-time Multi-Device Active)!")
    except Exception as e:
        print(f"! Failed to connect to Supabase, fallback to Excel: {e}")
        db = ExcelDatabase(EXCEL_PATH)
else:
    db = ExcelDatabase(EXCEL_PATH)


def get_calendar_info():
    """Mengembalikan informasi penanggalan kalender sistem (WIB UTC+7) dan aturan operasional DO & SL."""
    from datetime import datetime, timezone, timedelta
    WIB = timezone(timedelta(hours=7))
    now_wib = datetime.now(WIB)
    
    h_date = now_wib.date()
    h_minus_1 = h_date - timedelta(days=1)
    h_plus_1 = h_date + timedelta(days=1)

    MONTH_NAMES_ID_FULL = {
        1: "Januari", 2: "Februari", 3: "Maret", 4: "April",
        5: "Mei", 6: "Juni", 7: "Juli", 8: "Agustus",
        9: "September", 10: "Oktober", 11: "November", 12: "Desember"
    }
    DAYS_ID = {
        0: "Senin", 1: "Selasa", 2: "Rabu", 3: "Kamis",
        4: "Jumat", 5: "Sabtu", 6: "Minggu"
    }
    
    h_str = h_date.strftime("%Y-%m-%d")
    h_m1_str = h_minus_1.strftime("%Y-%m-%d")
    h_p1_str = h_plus_1.strftime("%Y-%m-%d")

    return {
        "status": "ok",
        "calendar_date": h_str,
        "calendar_display": f"{DAYS_ID.get(now_wib.weekday(), '')}, {now_wib.day:02d} {MONTH_NAMES_ID_FULL.get(now_wib.month, '')} {now_wib.year}",
        "calendar_date_formatted": format_date_d_mmm_yy(h_str),
        "do_date_h_minus_1": h_m1_str,
        "do_date_formatted": format_date_d_mmm_yy(h_m1_str),
        "sl_date_h_plus_1": h_p1_str,
        "sl_date_formatted": format_date_d_mmm_yy(h_p1_str),
        "rules": [
            "DO akan di rilis H-1 dari tanggal kalender",
            "SL akan di upload H+1 dari tanggal kalender"
        ]
    }


BASE_DIR = os.path.dirname(os.path.abspath(EXCEL_PATH)) if os.path.isabs(EXCEL_PATH) else os.path.dirname(os.path.abspath(__file__))
STATE_FILE_PATH = os.path.join(BASE_DIR, "app_state.json")

def load_app_state():
    """Memuat snapshot state aplikasi terakhir dari app_state.json."""
    if os.path.exists(STATE_FILE_PATH):
        try:
            with open(STATE_FILE_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    data.pop("bal_draft", None)
                return data
        except Exception as e:
            print(f"Error loading app_state.json: {e}")
    return {}

def save_app_state(state):
    """Menyimpan snapshot state aplikasi ke app_state.json."""
    try:
        clean_state = {k: v for k, v in state.items() if k != "bal_draft"} if isinstance(state, dict) else state
        with open(STATE_FILE_PATH, "w", encoding="utf-8") as f:
            json.dump(clean_state, f, indent=2, ensure_ascii=False)
        return True
    except Exception as e:
        print(f"Error saving app_state.json: {e}")
        return False


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/init", methods=["GET"])
def api_init():
    sheets = db.get_sheet_names()
    do_records = db.get_do_data()
    do_dates = sorted(list({r["TANGGAL_STR"] for r in do_records}))
    cal_info = get_calendar_info()
    saved_state = load_app_state()
    return jsonify({
        "status": "ok",
        "excel_path": EXCEL_PATH,
        "sheets": sheets,
        "plants": PLANTS,
        "expeditions": EXPEDITIONS,
        "do_dates": do_dates,
        "default_date": do_dates[-1] if do_dates else "2026-10-30",
        "calendar": cal_info,
        "saved_state": saved_state,
    })


@app.route("/api/app_state", methods=["GET", "POST"])
def api_app_state():
    """Endpoint untuk menyimpan dan memulihkan state aplikasi terakhir."""
    if request.method == "POST":
        try:
            data = request.get_json(force=True)
            if not isinstance(data, dict):
                return jsonify({"status": "error", "message": "Payload harus berupa JSON object"}), 400
            save_app_state(data)
            return jsonify({"status": "ok", "message": "App state berhasil disimpan"})
        except Exception as e:
            return jsonify({"status": "error", "message": str(e)}), 500
    else:
        state = load_app_state()
        return jsonify({"status": "ok", "state": state})


@app.route("/api/wa_settings", methods=["GET", "POST"])
def api_wa_settings():
    """Endpoint untuk membaca dan menyimpan konfigurasi WhatsApp Gateway Headless API."""
    state = load_app_state()
    if request.method == "POST":
        try:
            payload = request.get_json(force=True) or {}
            provider = payload.get("provider", "fonnte").lower().strip()
            token = payload.get("token")
            target = payload.get("target_group", "").strip()
            endpoint = payload.get("endpoint", "").strip()

            state["wa_provider"] = provider
            state["wa_target"] = target
            state["wa_endpoint"] = endpoint
            if token is not None and token.strip() != "":
                state["wa_token"] = token.strip()

            save_app_state(state)
            return jsonify({
                "status": "ok",
                "message": "Konfigurasi WhatsApp Gateway berhasil disimpan!"
            })
        except Exception as e:
            return jsonify({"status": "error", "message": str(e)}), 500
    else:
        token = state.get("wa_token", "")
        masked_token = (token[:4] + "****" + token[-4:]) if len(token) >= 8 else ("****" if token else "")
        return jsonify({
            "status": "ok",
            "provider": state.get("wa_provider", "fonnte"),
            "target_group": state.get("wa_target", ""),
            "endpoint": state.get("wa_endpoint", ""),
            "has_token": bool(token),
            "masked_token": masked_token
        })


@app.route("/api/push_wa_quota_headless", methods=["POST"])
def api_push_wa_quota_headless():
    """Endpoint untuk mengirim pesan alokasi kuota harian & gambar snapshot tabel ke WhatsApp Group secara headless."""
    try:
        payload = request.get_json(force=True) or {}
        state = load_app_state()

        provider = payload.get("provider") or state.get("wa_provider", "fonnte")
        token = payload.get("token") or state.get("wa_token", "")
        target = payload.get("target_group") or state.get("wa_target", "")
        endpoint = payload.get("endpoint") or state.get("wa_endpoint", "")
        message = payload.get("message", "")
        image_b64 = payload.get("image_base64", None)

        if not target:
            return jsonify({
                "status": "error",
                "message": "Target WhatsApp Group belum ditentukan. Silakan atur Target Group ID terlebih dahulu di Pengaturan WA."
            }), 400

        if not token and provider in ["fonnte", "whacenter"]:
            return jsonify({
                "status": "error",
                "message": f"API Token untuk provider {provider.upper()} belum diisi. Silakan masukkan token API di Pengaturan WA."
            }), 400

        result = dispatch_wa_headless(
            provider=provider,
            token=token,
            target=target,
            message=message,
            image_base64=image_b64,
            endpoint=endpoint
        )

        status_code = 200 if result.get("status") == "success" else 400
        return jsonify(result), status_code

    except Exception as e:
        return jsonify({"status": "error", "message": f"Terjadi kesalahan saat memproses pengiriman WA: {str(e)}"}), 500


@app.route("/api/calendar", methods=["GET"])
def api_calendar():
    return jsonify(get_calendar_info())


@app.route("/api/monthly_quota", methods=["GET"])
def api_monthly_quota():
    target_month = int(request.args.get("month", 10))
    target_year = int(request.args.get("year", 2026))
    start_date = request.args.get("start_date", "").strip() or None
    end_date = request.args.get("end_date", "").strip() or request.args.get("cutoff_date", "").strip() or None
    gudang = request.args.get("gudang", "ALL").strip()

    sl_records = db.get_sl_data()
    res = calculate_monthly_quota(
        sl_records,
        target_month=target_month,
        target_year=target_year,
        cutoff_date=end_date,
        start_date=start_date,
        end_date=end_date,
        gudang_filter=gudang,
    )

    unit_rows = []
    for x in EXPEDITIONS:
        r = {"XPDC": x}
        for p in PLANTS:
            r[p] = int(res["unit_matrix"][x][p])
        r["GRAND_TOTAL"] = int(res["unit_matrix"][x]["GRAND_TOTAL"])
        r["PCT"] = round(float(res["unit_matrix"][x]["PCT_ALL_PLANT"]) * 100, 2)
        unit_rows.append(r)

    pct_rows = []
    for x in EXPEDITIONS:
        r = {"XPDC": x}
        for p in PLANTS:
            r[p] = round(float(res["pct_matrix"][x][p]) * 100, 2)
        r["TARGET_PCT"] = round(float(res["pct_matrix"][x]["TARGET_PCT"]) * 100, 2)
        pct_rows.append(r)

    return jsonify({
        "status": "ok",
        "target_month": res["target_month"],
        "target_month_name": res["target_month_name"],
        "target_year": res["target_year"],
        "periods": res["periods"],
        "start_date": res.get("start_date"),
        "end_date": res.get("end_date"),
        "cutoff_date": res["cutoff_date"],
        "date_range_display": res.get("date_range_display"),
        "total_3m_units": res["total_3m_units"],
        "plant_totals": {k: int(v) for k, v in res["plant_totals"].items()},
        "unit_rows": unit_rows,
        "pct_rows": pct_rows,
        "gudang_breakdown": res["gudang_breakdown"],
    })


@app.route("/api/daily_quota", methods=["POST"])
def api_daily_quota():
    payload = request.get_json(force=True)
    tanggal = parse_date_str(payload.get("tanggal", "2026-10-30")) or "2026-10-30"
    target_month = int(payload.get("month", int(tanggal[5:7])))
    target_year = int(payload.get("year", int(tanggal[:4])))
    cutoff_date = payload.get("cutoff_date", "2026-09-29") or None
    rolling_winner = payload.get("rolling_winner", "AUTO")
    mode = payload.get("mode", "operational_trailer")
    custom_do = payload.get("custom_do", None)

    sl_records = db.get_sl_data()
    do_records = db.get_do_data()

    do_dates = sorted(list({r["TANGGAL_STR"] for r in do_records}))
    if custom_do:
        do_dict = {p: int(custom_do.get(p, 0)) for p in PLANTS}
    else:
        do_dict = {p: 0 for p in PLANTS}
        for r in do_records:
            if r["TANGGAL_STR"] == tanggal and r["PLANT"] in do_dict:
                do_dict[r["PLANT"]] += int(r["QTY"])

    mq = calculate_monthly_quota(
        sl_records, target_month=target_month, target_year=target_year, cutoff_date=cutoff_date
    )

    # Ambil Target Bulanan % Share aktif untuk bulan dan tahun berjalan
    target_bulanan_plan = db.get_target_bulanan(tahun=target_year, bulan=target_month)
    target_pct_dict = None
    if target_bulanan_plan and target_bulanan_plan.get("TOTAL_TARGET"):
        tot_tb = float(target_bulanan_plan.get("TOTAL_TARGET"))
        if tot_tb > 0 and target_bulanan_plan.get("TARGETS"):
            target_pct_dict = {
                x: float(target_bulanan_plan["TARGETS"].get(x, 0)) / tot_tb
                for x in EXPEDITIONS
            }

    if rolling_winner == "AUTO":
        if tanggal in do_dates:
            idx = do_dates.index(tanggal)
            rolling_winner = "TUNAS MUDA" if (idx % 2 == 0) else "RJTM"
        else:
            rolling_winner = "TUNAS MUDA"
        # Hindari deadzone (<108 u) di FM7+FM8 jika DO FM1+FM2 besar jatuh ke RJTM
        if rolling_winner == "RJTM":
            eff_pct_check = target_pct_dict or {x: float(mq["pct_matrix"][x]["TARGET_PCT"]) for x in EXPEDITIONS}
            tot_do_chk = sum(do_dict.values())
            rj_tgt_est = eff_pct_check.get("RJTM", 0.25) * tot_do_chk
            rem_rj_if_win = rj_tgt_est - (do_dict.get("FM1", 0) + do_dict.get("FM2", 0) + do_dict.get("FM9", 0) * 0.5)
            tm_tgt_est = eff_pct_check.get("TUNAS MUDA", 0.30) * tot_do_chk
            rem_tm_if_lose = tm_tgt_est - (do_dict.get("FM9", 0) * 0.5)
            if 65 <= rem_rj_if_win < 108 or (rem_rj_if_win < 108 and rem_tm_if_lose >= 162):
                rolling_winner = "TUNAS MUDA"

    # Evaluasi Aturan FM8 PUNINAR (Minimal 1x per minggu 54-64 u, hari lain dialihkan ke FM6A/FM6)
    puninar_fm8_param = str(payload.get("puninar_fm8", "auto")).lower()
    if puninar_fm8_param == "yes":
        puninar_fm8_eligible = True
        puninar_fm8_reason = "Manual: Jatah 1 rit trailer PUNINAR di FM8 diaktifkan (54-64 u)"
    elif puninar_fm8_param == "no":
        puninar_fm8_eligible = False
        puninar_fm8_reason = "Manual: Jatah PUNINAR di FM8 dialihkan ke FM6A/FM6"
    else:  # "auto" (Rolling 7 Hari)
        from datetime import datetime, timedelta
        try:
            cur_dt = datetime.strptime(tanggal, "%Y-%m-%d")
            # Siklus 5 hari sekali: cek 4 hari kalender sebelumnya (H-1 s.d. H-4)
            past_4_dates = [(cur_dt - timedelta(days=i)).strftime("%Y-%m-%d") for i in range(1, 5)]
        except Exception:
            past_4_dates = []

        saved_allocs = db.get_saved_daily_allocations()
        had_fm8_recently = False
        last_fm8_date = None
        for r in saved_allocs:
            if r.get("XPDC") == "PUNINAR" and r.get("TANGGAL") in past_4_dates:
                try:
                    fm8_qty = int(r.get("FM8", 0))
                except Exception:
                    fm8_qty = 0
                if fm8_qty >= 54:
                    had_fm8_recently = True
                    last_fm8_date = r.get("TANGGAL")
                    break

        d8_val = do_dict.get("FM8", 0)
        tot_do_val = sum(int(v) for v in do_dict.values())
        if d8_val >= 650 and tot_do_val >= 5500:
            puninar_fm8_eligible = True
            puninar_fm8_reason = f"Otomatis DO Tinggi: FM8 ({d8_val} u) & Total DO ({tot_do_val} u) besar, PUNINAR aktif proporsional di FM8 sesuai % kuota"
        elif had_fm8_recently or d8_val < 54:
            puninar_fm8_eligible = False
            if had_fm8_recently:
                puninar_fm8_reason = f"Otomatis: PUNINAR sudah dapat FM8 pada {last_fm8_date} (< 5 hari), dialihkan ke FM6A/FM6"
            else:
                puninar_fm8_reason = "Otomatis: DO FM8 < 54 unit, dialihkan ke FM6A/FM6"
        else:
            puninar_fm8_eligible = True
            puninar_fm8_reason = "Otomatis: PUNINAR belum mendapat FM8 dalam 5 hari terakhir (Jatah 5 hari 1x aktif 54 u)"

    saved_all = db.get_saved_daily_allocations()
    clean_tgl = str(tanggal)[:10]
    start_of_month = f"{clean_tgl[:7]}-01"
    prior_mtd_actual = {x: 0 for x in EXPEDITIONS}
    for r in saved_all:
        rtgl = str(r.get("TANGGAL", r.get("tanggal", "")))[:10]
        rst = str(r.get("STATUS", r.get("status", "RELEASED"))).upper()
        if rtgl and (start_of_month <= rtgl < clean_tgl) and rst in ["RELEASED", "NORMAL", "SAVED"]:
            rx = r.get("XPDC", r.get("xpdc"))
            if rx in prior_mtd_actual:
                prior_mtd_actual[rx] += int(r.get("GRAND_TOTAL", r.get("final_allocated_qty", 0)))

    dq = calculate_and_balance_daily_quota(
        do_dict,
        mq["pct_matrix"],
        rolling_winner=rolling_winner,
        mode=mode,
        target_pct_override=target_pct_dict,
        puninar_fm8_eligible=puninar_fm8_eligible,
        prior_mtd_actual=prior_mtd_actual if sum(prior_mtd_actual.values()) > 0 else None,
    )

    saved_sub = [r for r in saved_all if r["TANGGAL"] == tanggal]
    saved_rows = []
    for x in EXPEDITIONS:
        sx = [r for r in saved_sub if r["XPDC"] == x]
        if sx:
            r_in = sx[0]
            r = {"XPDC": x}
            for p in PLANTS:
                r[p] = int(r_in[p])
            r["GRAND_TOTAL"] = int(r_in["GRAND_TOTAL"])
            r["PCT"] = round(float(r_in["PCT"]) * 100, 2)
            saved_rows.append(r)

    eff_target_pct = target_pct_dict if target_pct_dict else {x: float(mq["pct_matrix"][x]["TARGET_PCT"]) for x in EXPEDITIONS}

    # Filter HANYA distribusi bulan berjalan (tanggal DO)
    clean_tgl = str(tanggal)[:10]
    m_alloc_hist = [
        r for r in saved_all
        if str(r.get("TANGGAL", r.get("tanggal", "")))[:7] == clean_tgl[:7]
        or (int(r.get("TAHUN", 0)) == target_year and int(r.get("BULAN", 0)) == target_month)
    ]

    # Jika tanggal aktif belum ada di saved_all, sertakan alokasi seimbang hari ini agar MTD selalu terupdate langsung
    has_cur_date = any(str(r.get("TANGGAL", r.get("tanggal", "")))[:10] == clean_tgl for r in m_alloc_hist)
    if not has_cur_date and dq.get("balanced_rows"):
        for br in dq["balanced_rows"]:
            m_alloc_hist.append({
                "TANGGAL": clean_tgl,
                "XPDC": br["XPDC"],
                "GRAND_TOTAL": int(br["GRAND_TOTAL"]),
                "STATUS": "RELEASED",
                "BULAN": target_month,
                "TAHUN": target_year,
            })

    m_do_hist = [
        r for r in db.get_do_data()
        if str(r.get("TANGGAL_STR", r.get("tanggal", "")))[:7] == clean_tgl[:7]
        or (int(r.get("TAHUN", r.get("YEAR", 0))) == target_year and int(r.get("BULAN", 0)) == target_month)
    ]

    mtd_monitoring_data = calculate_mtd_gap_monitoring(
        expeditions=EXPEDITIONS,
        daily_allocations_history=m_alloc_hist,
        daily_do_history=m_do_hist,
        quota_pct_matrix=mq["pct_matrix"],
        monthly_target_quota_pct={x: round(eff_target_pct[x] * 100, 2) for x in EXPEDITIONS},
        cutoff_date=clean_tgl,
    )

    return jsonify({
        "status": "ok",
        "tanggal": tanggal,
        "rolling_winner": rolling_winner,
        "mode": mode,
        "do_per_plant": dq["do_per_plant"],
        "total_do": dq["total_do"],
        "all_within_tolerance_raw": dq["all_within_tolerance_raw"],
        "raw_rows": dq["raw_rows"],
        "balanced_rows": dq["balanced_rows"],
        "saved_rows": saved_rows,
        "trailer_checks": dq["trailer_checks"],
        "target_shares": {x: round(eff_target_pct[x] * 100, 2) for x in EXPEDITIONS},
        "puninar_fm8": {
            "eligible": puninar_fm8_eligible,
            "mode": puninar_fm8_param,
            "reason": puninar_fm8_reason,
        },
        "mtd_monitoring": mtd_monitoring_data,
    })



@app.route("/api/mtd_gap_monitoring", methods=["GET"])
def api_mtd_gap_monitoring():
    """
    Kalkulasi Monitoring MTD GAP (Pengganti Sheet DETAIL - MTD QUOTA PER DAY):
    Agregasi Month-to-Date (MTD) dari tanggal 1 s.d. tanggal cut-off terpilih:
    - Ekspedisi
    - MTD_Quota (Bilangan bulat tanpa desimal: DO Plant * % Quota Ekspedisi)
    - Quota_Pct (% target kuota bulanan)
    - MTD_Quota_Per_Day (Total akumulasi final_allocated_qty rilis)
    - Actual_Pct (MTD_Quota_Per_Day / Total MTD_Quota_Per_Day %)
    - GAP_UNIT (ROUND(MTD_Quota_Per_Day - MTD_Quota_Teoritis), Zero-Sum = 0)
    - GAP_PCT (Actual_Pct - Quota_Pct, 4 Desimal)
    """
    from datetime import date
    cutoff_param = request.args.get("cutoff_date", "").strip()
    if not cutoff_param:
        cutoff_param = date.today().isoformat()
    clean_cutoff = parse_date_str(cutoff_param) or date.today().isoformat()

    c_year = int(clean_cutoff[:4])
    c_month = int(clean_cutoff[5:7])

    # 1. Ambil Quota % Matrix
    mq = calculate_monthly_quota(db.get_sl_data(), target_month=c_month, target_year=c_year)
    pct_matrix = mq.get("pct_matrix", {})

    # 2. Ambil target bulanan % (konsisten dengan /api/daily_quota)
    target_bulanan_plan = db.get_target_bulanan(tahun=c_year, bulan=c_month)
    monthly_target_pct = {}
    if target_bulanan_plan and target_bulanan_plan.get("TOTAL_TARGET"):
        tot_tb = float(target_bulanan_plan.get("TOTAL_TARGET"))
        if tot_tb > 0 and target_bulanan_plan.get("TARGETS"):
            monthly_target_pct = {
                x: round(float(target_bulanan_plan["TARGETS"].get(x, 0)) / tot_tb * 100.0, 2)
                for x in EXPEDITIONS
            }
    if not monthly_target_pct and pct_matrix:
        monthly_target_pct = {
            x: round(float(pct_matrix[x]["TARGET_PCT"]) * 100.0, 2)
            for x in EXPEDITIONS if x in pct_matrix
        }
    if not monthly_target_pct:
        monthly_target_pct = {
            "TUNAS MUDA": 30.46,
            "RJTM": 25.30,
            "LBK": 14.83,
            "WSS": 17.60,
            "PUNINAR": 11.80,
        }

    # 3. Ambil data histori alokasi harian yang sudah dirilis & DO
    alloc_history = db.get_saved_daily_allocations()
    month_alloc_hist = [
        r for r in alloc_history
        if str(r.get("TANGGAL", r.get("tanggal", "")))[:7] == clean_cutoff[:7]
        or (int(r.get("TAHUN", 0)) == c_year and int(r.get("BULAN", 0)) == c_month)
    ]

    do_history = db.get_do_data()
    month_do_hist = [
        r for r in do_history
        if str(r.get("TANGGAL_STR", r.get("tanggal", "")))[:7] == clean_cutoff[:7]
        or (int(r.get("TAHUN", r.get("YEAR", 0))) == c_year and int(r.get("BULAN", 0)) == c_month)
    ]

    res = calculate_mtd_gap_monitoring(
        expeditions=EXPEDITIONS,
        daily_allocations_history=month_alloc_hist,
        daily_do_history=month_do_hist,
        quota_pct_matrix=pct_matrix,
        monthly_target_quota_pct=monthly_target_pct,
        cutoff_date=clean_cutoff,
    )

    return jsonify({
        "status": "ok",
        "cutoff_date": clean_cutoff,
        "cutoff_date_fmt": format_date_d_mmm_yy(parse_date_str(clean_cutoff)),
        "data": res,
    })


@app.route("/api/save_daily_quota", methods=["POST"])
def api_save_daily_quota():
    payload = request.get_json(force=True)
    tanggal = payload.get("tanggal")
    
    # Validasi residual_gap wajib == 0 sebelum data harian disimpan / dirilis
    residual_gaps = payload.get("residual_gaps", {})
    if residual_gaps:
        non_zero = {p: int(gap) for p, gap in residual_gaps.items() if int(gap) != 0}
        if non_zero:
            err_msg = ", ".join(f"{p}: {gap:+d}" for p, gap in non_zero.items())
            return jsonify({
                "status": "error",
                "message": f"Alokasi belum seimbang! Terdapat Residual Gap pada plant: {err_msg}. Harap seimbangkan alokasi hingga Residual Gap = 0 sebelum merilis.",
            }), 400
    do_per_plant = payload.get("do_per_plant", {})
    alloc_matrix = payload.get("alloc_matrix", {})

    db.create_backup()
    if do_per_plant:
        db.upsert_daily_do(tanggal, do_per_plant)
    db.save_daily_allocation(tanggal, alloc_matrix)

    return jsonify({
        "status": "ok",
        "message": f"Data DO & Alokasi Kuota Harian tanggal {tanggal} berhasil disimpan ke {EXCEL_PATH} (Sheet DO, PER DAY & ALOKASI_HARIAN)!",
    })



@app.route("/api/do_list", methods=["GET"])
def api_do_list():
    """Mengambil seluruh histori DO dari Sheet DO beserta kolom numerik BULAN."""
    sort_order = request.args.get("sort", "newest")  # 'newest' atau 'chronological'
    bulan_filter = request.args.get("bulan", "ALL").strip()
    tanggal_filter = request.args.get("tanggal", "").strip()

    do_records = db.get_do_data()
    if bulan_filter and bulan_filter != "ALL":
        try:
            b_int = int(bulan_filter)
            do_records = [r for r in do_records if int(r["BULAN"]) == b_int]
        except ValueError:
            pass

    if tanggal_filter:
        clean_t = parse_date_str(tanggal_filter)
        if clean_t:
            do_records = [r for r in do_records if r["TANGGAL_STR"] == clean_t]

    if sort_order == "chronological":
        do_records.sort(
            key=lambda r: (
                r["TANGGAL_STR"],
                PLANTS.index(r["PLANT"]) if r["PLANT"] in PLANTS else 99,
            )
        )
    else:
        # Terbaru di atas, namun urutan Plant per tanggal tetap FM1 s.d. FM9
        all_dates = sorted(list({r["TANGGAL_STR"] for r in do_records}), reverse=True)
        date_rank = {d: i for i, d in enumerate(all_dates)}
        do_records.sort(
            key=lambda r: (
                date_rank.get(r["TANGGAL_STR"], 9999),
                PLANTS.index(r["PLANT"]) if r["PLANT"] in PLANTS else 99,
            )
        )

    # Buat juga ringkasan per tanggal untuk kemudahan klik/pilih tanggal
    by_date = {}
    for r in db.get_do_data():
        d_str = r["TANGGAL_STR"]
        if d_str not in by_date:
            by_date[d_str] = {"TANGGAL": d_str, "BULAN": int(r["BULAN"]), "TOTAL_QTY": 0}
            for p in PLANTS:
                by_date[d_str][p] = 0
        by_date[d_str][r["PLANT"]] = int(r["QTY"])
        by_date[d_str]["TOTAL_QTY"] += int(r["QTY"])
        by_date[d_str]["BULAN"] = int(r["BULAN"])

    return jsonify({
        "status": "ok",
        "columns": ["TANGGAL", "PLANT", "QTY_AWAL", "ADJUSTMENT", "QTY_FINAL", "KETERANGAN", "BULAN"],
        "rows": [
            {
                "TANGGAL": r["TANGGAL_STR"],
                "PLANT": r["PLANT"],
                "QTY": int(r["QTY"]),
                "QTY_AWAL": int(r.get("QTY_AWAL", r["QTY"])),
                "ADJUSTMENT": int(r.get("ADJUSTMENT", 0)),
                "QTY_FINAL": int(r.get("QTY_FINAL", r["QTY"])),
                "KETERANGAN": str(r.get("KETERANGAN", "Normal")),
                "BULAN": int(r["BULAN"]),
            }
            for r in do_records
        ],
        "by_date": by_date,
        "total_rows": len(do_records),
        "total_dates": len(by_date),
    })


@app.route("/api/adjust_do", methods=["POST"])
def api_adjust_do():
    """
    Endpoint untuk adjustment Qty DO Harian per Plant:
    Mengakomodasi pembatalan, pengurangan, atau penambahan unit DO yang sudah disubmit.
    """
    payload = request.get_json(force=True)
    tanggal = parse_date_str(payload.get("tanggal"))
    if not tanggal:
        return jsonify({"status": "error", "message": "Tanggal DO tidak valid!"}), 400

    plant = str(payload.get("plant", "")).strip().upper()
    if plant not in PLANTS:
        return jsonify({"status": "error", "message": f"Plant '{plant}' tidak valid!"}), 400

    adjustment = payload.get("adjustment", None)
    qty_final = payload.get("qty_final", None)
    qty_awal = payload.get("qty_awal", None)
    keterangan = str(payload.get("keterangan", "")).strip()

    try:
        res = db.adjust_do(
            tanggal_str=tanggal,
            plant=plant,
            adjustment_val=adjustment,
            keterangan=keterangan,
            qty_final=qty_final,
            qty_awal=qty_awal,
        )
        return jsonify({
            "status": "ok",
            "message": f"Adjustment DO {plant} tanggal {tanggal} berhasil disimpan! (Awal: {res['qty_awal']:,}, Adj: {res['adjustment']:+d}, Akhir: {res['qty_final']:,} unit - {res['keterangan']})",
            "data": res,
        })
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/api/add_do", methods=["POST"])
def api_add_do():
    payload = request.get_json(force=True)
    tanggal = parse_date_str(payload.get("tanggal"))
    if not tanggal:
        return jsonify({"status": "error", "message": "Tanggal DO tidak valid!"}), 400
    bulan = payload.get("bulan", None)
    do_per_plant = payload.get("do_per_plant", {})

    try:
        db.create_backup()
        db.upsert_daily_do(tanggal, do_per_plant, bulan_override=bulan)
    except PermissionError as pe:
        return jsonify({"status": "error", "message": str(pe)}), 409
    except Exception as e:
        return jsonify({"status": "error", "message": f"Gagal push ke Sheet DO: {str(e)}"}), 500

    bulan_num = int(bulan) if (bulan is not None and str(bulan).strip() != "") else int(tanggal[5:7])
    tot_unit = sum(int(do_per_plant.get(p, 0)) for p in PLANTS)
    return jsonify({
        "status": "ok",
        "tanggal": tanggal,
        "bulan": bulan_num,
        "total_qty": tot_unit,
        "message": f"Data DO Harian tanggal {tanggal} (Bulan: {bulan_num}, Total: {tot_unit:,} unit) berhasil di-SUBMIT, otomatis tersimpan di sistem, dan tercatat di Sheet DO DDC.xlsx!",
    })


@app.route("/api/perday", methods=["GET"])
def api_perday():
    """
    Mengambil data Kuota Harian yang sudah disimpan untuk ditampilkan pada Menu Per Day
    sesuai format 2 blok/kolom di Sheet 'PER DAY' (H-1 & H, lengkap dengan tabel MTD dan tabel Harian).
    """
    cal_info = get_calendar_info()
    cal_date_str = cal_info.get("calendar_date", "2026-11-09")
    default_cal_year_str = cal_date_str[:4]
    default_cal_month_str = str(int(cal_date_str[5:7]))

    month_str = request.args.get("month", default_cal_month_str).strip()
    year_str = request.args.get("year", default_cal_year_str).strip()
    tanggal_filter = request.args.get("tanggal", "").strip()
    sort_order = request.args.get("sort", "newest").strip()

    all_allocs = db.get_saved_daily_allocations()
    available_dates = sorted(list({r["TANGGAL"] for r in all_allocs}))

    filtered = all_allocs
    if month_str and month_str != "ALL":
        try:
            m_int = int(month_str)
            filtered = [r for r in filtered if int(r["BULAN"]) == m_int]
        except ValueError:
            pass
    if year_str and year_str != "ALL":
        try:
            y_int = int(year_str)
            filtered = [r for r in filtered if int(r["TAHUN"]) == y_int]
        except ValueError:
            pass

    # Hitung Rekap MTD dari seluruh tanggal di bulan terpilih (sebelum filter 1 tanggal)
    mtd_map = {x: {p: 0 for p in PLANTS} for x in EXPEDITIONS}
    for r in filtered:
        x = r["XPDC"]
        if x in mtd_map:
            for p in PLANTS:
                mtd_map[x][p] += int(r[p])

    mtd_grand_all = sum(sum(mtd_map[x][p] for p in PLANTS) for x in EXPEDITIONS)
    mtd_rows = []
    for x in EXPEDITIONS:
        row_d = {"EKSPEDISI": x}
        gt = 0
        for p in PLANTS:
            v = int(mtd_map[x][p])
            row_d[p] = v
            gt += v
        row_d["GRAND_TOTAL"] = gt
        row_d["PCT"] = round((gt / mtd_grand_all * 100.0), 2) if mtd_grand_all > 0 else 0.0
        mtd_rows.append(row_d)

    mtd_totals = {"EKSPEDISI": "TOTAL"}
    for p in PLANTS:
        mtd_totals[p] = sum(int(mtd_map[x][p]) for x in EXPEDITIONS)
    mtd_totals["GRAND_TOTAL"] = mtd_grand_all
    mtd_totals["PCT"] = 100.0 if mtd_grand_all > 0 else 0.0

    # Filter per tanggal spesifik jika dipilih untuk tabel rincian harian
    daily_filtered = filtered
    if tanggal_filter:
        clean_t = parse_date_str(tanggal_filter)
        if clean_t:
            daily_filtered = [r for r in daily_filtered if r["TANGGAL"] == clean_t]

    dates_in_view = sorted(
        list({r["TANGGAL"] for r in daily_filtered}),
        reverse=(sort_order == "newest"),
    )

    daily_groups = []
    flat_rows = []
    for d_str in dates_in_view:
        d_sub = {r["XPDC"]: r for r in daily_filtered if r["TANGGAL"] == d_str}
        d_tot_all = sum(int(d_sub.get(x, {}).get("GRAND_TOTAL", 0)) for x in EXPEDITIONS)
        group_rows = []
        for x in EXPEDITIONS:
            r_in = d_sub.get(x, {})
            row_d = {"TANGGAL": d_str, "EKSPEDISI": x}
            gt = 0
            for p in PLANTS:
                v = int(r_in.get(p, 0))
                row_d[p] = v
                gt += v
            row_d["GRAND_TOTAL"] = gt
            row_d["PCT"] = round((gt / d_tot_all * 100.0), 2) if d_tot_all > 0 else 0.0
            row_d["TOTAL_AWAL"] = int(r_in.get("TOTAL_AWAL", gt))
            row_d["ADJUSTMENT"] = int(r_in.get("ADJUSTMENT", 0))
            row_d["KETERANGAN"] = str(r_in.get("KETERANGAN", "Normal"))
            row_d["DETAILS_JSON"] = str(r_in.get("DETAILS_JSON", "{}"))
            group_rows.append(row_d)
            flat_rows.append(row_d)

        d_totals = {"TANGGAL": d_str, "EKSPEDISI": "TOTAL"}
        for p in PLANTS:
            d_totals[p] = sum(int(r[p]) for r in group_rows)
        d_totals["GRAND_TOTAL"] = d_tot_all
        d_totals["TOTAL_AWAL"] = sum(int(r.get("TOTAL_AWAL", r["GRAND_TOTAL"])) for r in group_rows)
        d_totals["ADJUSTMENT"] = sum(int(r.get("ADJUSTMENT", 0)) for r in group_rows)
        d_totals["KETERANGAN"] = "-"
        d_totals["PCT"] = 100.0 if d_tot_all > 0 else 0.0

        daily_groups.append({
            "tanggal": d_str,
            "rows": group_rows,
            "totals": d_totals,
        })

    from engine_ddc import MONTH_NAMES_ID
    m_name = MONTH_NAMES_ID.get(int(month_str), "ALL") if (month_str and month_str.isdigit()) else "ALL"

    return jsonify({
        "status": "ok",
        "month": month_str,
        "month_name": m_name,
        "year": year_str,
        "available_dates": available_dates,
        "total_dates": len(dates_in_view),
        "total_rows": len(flat_rows),
        "mtd_rows": mtd_rows,
        "mtd_totals": mtd_totals,
        "daily_groups": daily_groups,
        "flat_rows": flat_rows,
    })


@app.route("/api/adjust_daily_quota", methods=["POST"])
def api_adjust_daily_quota():
    """Endpoint untuk menyesuaikan (batal, kurang, tambah, set, reset) kuota harian tersimpan per ekspedisi."""
    payload = request.get_json(force=True)
    tanggal = parse_date_str(payload.get("tanggal"))
    xpdc = payload.get("xpdc")
    plant_adjustments = payload.get("plant_adjustments", {})
    keterangan = payload.get("keterangan", "")
    adj_type = payload.get("type") or payload.get("adj_type")
    amount = payload.get("amount", 0)
    target_plant = payload.get("target_plant")

    if not tanggal or not xpdc:
        return jsonify({"status": "error", "message": "Tanggal dan Ekspedisi harus diisi!"}), 400

    try:
        db.create_backup()
        res = db.adjust_daily_allocation(
            tanggal,
            xpdc,
            plant_adjustments=plant_adjustments,
            keterangan=keterangan,
            adj_type=adj_type,
            amount=amount,
            target_plant=target_plant
        )
        return jsonify({
            "status": "ok",
            "message": f"Adjustment kuota {xpdc} tanggal {tanggal} berhasil disimpan! ({res['keterangan']})",
            "data": res
        })
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/api/summary", methods=["GET"])
def api_summary():
    cal_info = get_calendar_info()
    default_rep_date = cal_info.get("do_date_h_minus_1", "2026-11-08")
    report_date = parse_date_str(request.args.get("report_date", default_rep_date)) or default_rep_date
    cutoff_date = request.args.get("cutoff_date", "2026-09-29") or None
    try:
        unfilled_h_1 = int(request.args.get("unfilled_h_1") or 0)
    except ValueError:
        unfilled_h_1 = 0
    unfilled_mode = (request.args.get("unfilled_mode") or "auto").strip().lower()
    if unfilled_mode not in ("auto", "manual"):
        unfilled_mode = "auto"

    rep_year = int(report_date[:4])
    rep_month = int(report_date[5:7])

    sl_records = db.get_sl_data()
    do_records = db.get_do_data()
    alloc_records = db.get_saved_daily_allocations()

    mq = calculate_monthly_quota(
        sl_records, target_month=rep_month, target_year=rep_year, cutoff_date=cutoff_date
    )
    target_pct_dict = {x: mq["pct_matrix"][x]["TARGET_PCT"] for x in EXPEDITIONS}

    # Cek apakah ada Target Bulanan Perencanaan yang tersimpan di sistem
    planned = db.get_target_bulanan(tahun=rep_year, bulan=rep_month)
    planned_targets = planned.get("TARGETS") if planned else None

    summ = calculate_summary_and_performance(
        sl_records,
        do_records,
        alloc_records,
        target_pct_dict,
        report_date_str=report_date,
        unfilled_h_minus_1=unfilled_h_1,
        planned_monthly_target=planned_targets,
        unfilled_mode=unfilled_mode,
    )
    if planned:
        summ["planned_target_info"] = {
            "tahun": planned.get("TAHUN"),
            "bulan": planned.get("BULAN"),
            "total_target": planned.get("TOTAL_TARGET"),
            "updated_at": planned.get("UPDATED_AT"),
            "catatan": planned.get("CATATAN", ""),
        }
    return jsonify({"status": "ok", "data": summ})


@app.route("/api/target_bulanan", methods=["GET"])
def api_get_target_bulanan():
    cal_info = get_calendar_info()
    cal_date_str = cal_info.get("calendar_date", "2026-11-09")
    default_cal_year = int(cal_date_str[:4])
    default_cal_month = int(cal_date_str[5:7])

    year = int(request.args.get("year", default_cal_year))
    month = int(request.args.get("month", default_cal_month))
    total_target_param = request.args.get("total_target", None)

    planned = db.get_target_bulanan(tahun=year, bulan=month)
    all_targets = db.get_all_target_bulanan()

    sl_records = db.get_sl_data()
    mq = calculate_monthly_quota(sl_records, target_month=month, target_year=year)
    quota_pct = {x: mq["pct_matrix"][x]["TARGET_PCT"] for x in EXPEDITIONS}

    tot_target_val = 0
    if total_target_param and str(total_target_param).strip().isdigit():
        tot_target_val = int(total_target_param)
    elif planned and planned.get("TOTAL_TARGET"):
        tot_target_val = int(planned.get("TOTAL_TARGET"))
    else:
        tot_target_val = 85000

    from engine_ddc import _round_preserving_sum
    suggested = _round_preserving_sum(
        {x: quota_pct.get(x, 0.0) * tot_target_val for x in EXPEDITIONS},
        tot_target_val,
    )

    from engine_ddc import MONTH_NAMES_ID
    return jsonify({
        "status": "ok",
        "year": year,
        "month": month,
        "month_name": MONTH_NAMES_ID.get(month, str(month)),
        "current_target": planned,
        "all_targets": all_targets,
        "quota_3m_pct": {x: round(quota_pct.get(x, 0.0) * 100, 2) for x in EXPEDITIONS},
        "suggested_total": tot_target_val,
        "suggested_allocation": suggested,
    })


@app.route("/api/save_target_bulanan", methods=["POST"])
def api_save_target_bulanan():
    try:
        payload = request.get_json(silent=True) or {}
        year = int(payload.get("year", 2026))
        month = int(payload.get("month", 10))
        targets = payload.get("targets", {})
        total_target = payload.get("total_target", None)
        catatan = payload.get("catatan", "")

        saved = db.save_target_bulanan(
            tahun=year,
            bulan=month,
            target_per_xpdc_dict=targets,
            total_target=total_target,
            catatan=catatan,
        )
        return jsonify({
            "status": "ok",
            "message": f"Target Bulanan periode {month}/{year} berhasil di-submit dan diperbarui ke Supabase Cloud!",
            "data": saved,
        })
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({
            "status": "error",
            "message": f"Gagal menyimpan target bulanan: {str(e)}"
        }), 500


@app.route("/api/sheet/<sheet_name>", methods=["GET"])
def api_get_sheet(sheet_name):
    max_rows = int(request.args.get("max_rows", 200))
    cols, rows = db.read_any_sheet(sheet_name, max_rows=max_rows)
    total_rows = len(db.get_sl_data()) if sheet_name.upper() == "SL" else len(rows)
    return jsonify({
        "status": "ok",
        "sheet_name": sheet_name,
        "columns": cols,
        "rows": rows,
        "total_rows": total_rows
    })


@app.route("/api/add_sheet", methods=["POST"])
def api_add_sheet():
    payload = request.get_json(force=True)
    sheet_name = payload.get("sheet_name", "").strip()
    rows = payload.get("rows", [])
    if not sheet_name:
        return jsonify({"status": "error", "message": "Nama sheet tidak boleh kosong"}), 400

    db.create_backup()
    db.add_or_replace_sheet(sheet_name, rows)
    return jsonify({
        "status": "ok",
        "message": f"Sheet '{sheet_name}' berhasil ditambahkan/diupdate di {EXCEL_PATH}!",
        "sheets": db.get_sheet_names(),
    })


@app.route("/api/add_sl", methods=["POST"])
def api_add_sl():
    try:
        p = request.get_json(force=True)
        db.create_backup()
        row_num = db.append_sl_row(
            tanggal=p["tanggal"],
            nopol=p["nopol"],
            sopir=p["sopir"],
            xpdc=p["xpdc"],
            plant=p["plant"],
            gudang=p["gudang"],
            qty=int(p["qty"]),
        )
        total_sl = len(db.get_sl_data())
        return jsonify({
            "status": "ok",
            "row_num": row_num,
            "total_sl": total_sl,
            "message": f"Data aktual pengiriman berhasil di-update ke Sheet SL pada file DDC.xlsx (Baris ke-{row_num}, Total: {total_sl:,} baris)!",
        })
    except PermissionError as e:
        return jsonify({"status": "error", "message": str(e)}), 409
    except PermissionError as e:
        return jsonify({"status": "error", "message": str(e)}), 409
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500



@app.route("/api/upload_sl", methods=["POST"])
def api_upload_sl():
    if "file" not in request.files:
        return jsonify({"status": "error", "message": "Tidak ada file yang diunggah"}), 400
    
    file = request.files["file"]
    if file.filename == "":
        return jsonify({"status": "error", "message": "File kosong"}), 400
        
    try:
        import openpyxl
        wb = openpyxl.load_workbook(file, data_only=True)
        if "SL" in wb.sheetnames:
            ws = wb["SL"]
        elif "SL_UPLOAD" in wb.sheetnames:
            ws = wb["SL_UPLOAD"]
        else:
            ws = wb.active
        
        rows_list = []
        header = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i == 0:
                header = [str(c).strip().upper() if c is not None else "" for c in row]
                continue
            
            if not row or all(c is None or str(c).strip() == "" for c in row):
                continue
                
            raw_dict = {}
            for j, col_name in enumerate(header):
                if j < len(row) and col_name:
                    raw_dict[col_name] = row[j]
            
            # Normalisasi nama kolom jika ada variasi nama (misal Ekspedisi -> XPDC)
            norm_dict = {}
            for k, v in raw_dict.items():
                k_clean = str(k).strip().upper()
                if k_clean in ("TANGGAL", "DATE", "TGL", "TGL PENGIRIMAN"):
                    norm_dict["TANGGAL"] = v
                elif k_clean in ("NOPOL", "NO POLISI", "NO. POLISI", "PLAT", "NOPOL TRUK"):
                    norm_dict["NOPOL"] = v
                elif k_clean in ("SOPIR", "DRIVER", "SUPIR", "NAMA SOPIR"):
                    norm_dict["SOPIR"] = v
                elif k_clean in ("XPDC", "EKSPEDISI", "TRANSPORTER", "VENDOR"):
                    norm_dict["XPDC"] = v
                elif k_clean in ("PLANT", "PABRIK"):
                    norm_dict["PLANT"] = v
                elif k_clean in ("GUDANG", "GUDANG TUJUAN", "DESTINASI", "TUJUAN"):
                    norm_dict["GUDANG"] = v
                elif k_clean in ("QTY", "QTY (UNIT)", "JUMLAH", "UNIT", "QUANTITY"):
                    norm_dict["QTY"] = v
                else:
                    norm_dict[k_clean] = v
                    
            if "TANGGAL" in norm_dict and "XPDC" in norm_dict and "PLANT" in norm_dict:
                rows_list.append(norm_dict)
                
        wb.close()
        
        if not rows_list:
            return jsonify({
                "status": "error",
                "message": "Format file tidak sesuai atau data kosong. Pastikan kolom: TANGGAL (contoh: 31-Okt-26), NOPOL, SOPIR, XPDC, PLANT, GUDANG, QTY."
            }), 400
            
        db.create_backup()
        added = db.append_sl_bulk(rows_list)
        total_sl = len(db.get_sl_data())
        
        return jsonify({
            "status": "ok", 
            "added": added,
            "total_sl": total_sl,
            "message": f"Berhasil meng-upload {added} data pengiriman dan otomatis ter-push ke Sheet Lokal 'SL' pada file DDC.xlsx! Total data saat ini: {total_sl:,} baris."
        })
        
    except PermissionError as e:
        return jsonify({"status": "error", "message": str(e)}), 409
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route("/api/download_template_sl", methods=["GET"])
def api_download_template_sl():
    import openpyxl
    from io import BytesIO
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SL_UPLOAD"
    ws.append(["TANGGAL", "NOPOL", "SOPIR", "XPDC", "PLANT", "GUDANG", "QTY"])
    ws.append(["31-Okt-26", "B 1234 CD", "BUDI", "TUNAS MUDA", "FM6", "KARAWANG", 64])
    ws.append(["31-Okt-26", "B 9999 XX", "ANDI", "RJTM", "FM8", "BANDUNG", 54])
    
    ws.column_dimensions["A"].width = 15
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 10
    ws.column_dimensions["F"].width = 15
    ws.column_dimensions["G"].width = 10

    out = BytesIO()
    wb.save(out)
    out.seek(0)
    return send_file(out, as_attachment=True, download_name="Template_Upload_SL.xlsx")

@app.route("/api/download_excel", methods=["GET"])
def api_download_excel():
    """
    Men-download file Excel DDC yang selalu merujuk dan ter-update
    100% dari data live di Supabase Cloud Database secara real-time.
    """
    if hasattr(db, "export_to_excel_bytes"):
        try:
            buf = db.export_to_excel_bytes()
            return send_file(
                buf,
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                as_attachment=True,
                download_name="DDC.xlsx"
            )
        except Exception as e:
            print(f"Error generating real-time Excel from Supabase: {e}")
    target_path = getattr(db, "excel_path", EXCEL_PATH)
    return send_file(target_path, as_attachment=True, download_name="DDC.xlsx")


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True)
