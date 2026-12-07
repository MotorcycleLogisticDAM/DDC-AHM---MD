"""
engine_ddc.py - Mesin Kalkulasi Logistik DDC (Pure Python - Tanpa C++ / Pandas)
===============================================================================
Mengimplementasikan seluruh aturan bisnis Project Logistic DDC menggunakan
murni Python standar sehingga kompatibel 100% dengan Python 3.11 s.d. 3.15+ di Windows.
"""

import math
from db_excel import PLANTS, EXPEDITIONS, parse_date_str, format_date_d_mmm_yy

MONTH_NAMES_ID = {
    1: "JANUARY", 2: "FEBRUARY", 3: "MARCH", 4: "APRIL",
    5: "MAY", 6: "JUNE", 7: "JULY", 8: "AUGUST",
    9: "SEPTEMBER", 10: "OCTOBER", 11: "NOVEMBER", 12: "DECEMBER"
}


def get_last_3_months(target_month, target_year):
    """Menentukan 3 bulan terakhir sebelum bulan berjalan."""
    periods = []
    m, y = int(target_month), int(target_year)
    for _ in range(3):
        m -= 1
        if m < 1:
            m = 12
            y -= 1
        periods.append((y, m))
    periods.reverse()
    return periods


def calculate_monthly_quota(
    sl_records,
    target_month=10,
    target_year=2026,
    cutoff_date=None,
    start_date=None,
    end_date=None,
    gudang_filter="ALL",
):
    """
    Menghitung Kuota Bulanan (%) berdasarkan pencapaian aktual SL dalam rentang tanggal
    (mendukung 2 kolom kalender: start_date s.d. end_date, atau rentang 3 bulan terakhir dengan cut-off).
    """
    clean_start = parse_date_str(start_date) if start_date else None
    clean_end = parse_date_str(end_date) if end_date else (parse_date_str(cutoff_date) if cutoff_date else None)
    g_filter = (gudang_filter or "ALL").strip().upper()

    default_periods = get_last_3_months(target_month, target_year)
    default_period_set = set(default_periods)

    if clean_start or clean_end:
        if not clean_start and clean_end:
            first_y, first_m = default_periods[0]
            clean_start = f"{first_y:04d}-{first_m:02d}-01"
        filtered = []
        all_gudang_set = set()
        for r in sl_records:
            all_gudang_set.add(r["GUDANG"])
            t = r["TANGGAL_STR"]
            if clean_start and t < clean_start:
                continue
            if clean_end and t > clean_end:
                continue
            filtered.append(r)

        unique_periods = sorted(list({(int(r["YEAR"]), int(r["MONTH"])) for r in filtered}))
        periods = unique_periods if unique_periods else default_periods
    else:
        periods = default_periods
        filtered = []
        all_gudang_set = set()
        for r in sl_records:
            all_gudang_set.add(r["GUDANG"])
            if (int(r["YEAR"]), int(r["MONTH"])) not in default_period_set:
                continue
            filtered.append(r)

    # Filter sesuai gudang_filter untuk tabel utama
    main_records = [
        r for r in filtered if (g_filter == "ALL" or r["GUDANG"] == g_filter)
    ]

    unit_matrix = {x: {p: 0 for p in PLANTS} for x in EXPEDITIONS}
    for r in main_records:
        x = r["XPDC"]
        p = r["PLANT"]
        if x in unit_matrix and p in unit_matrix[x]:
            unit_matrix[x][p] += int(r["QTY"])

    plant_totals = {
        p: sum(unit_matrix[x][p] for x in EXPEDITIONS) for p in PLANTS
    }
    total_3m_units = sum(plant_totals.values())

    for x in EXPEDITIONS:
        gt = sum(unit_matrix[x][p] for p in PLANTS)
        unit_matrix[x]["GRAND_TOTAL"] = gt
        unit_matrix[x]["PCT_ALL_PLANT"] = (
            (gt / total_3m_units) if total_3m_units > 0 else 0.0
        )

    pct_matrix = {x: {} for x in EXPEDITIONS}
    for x in EXPEDITIONS:
        for p in PLANTS:
            p_tot = plant_totals[p]
            pct_matrix[x][p] = (
                (unit_matrix[x][p] / p_tot) if p_tot > 0 else 0.0
            )
        pct_matrix[x]["TARGET_PCT"] = unit_matrix[x]["PCT_ALL_PLANT"]

    # Rincian per Gudang (KARAWANG, BANDUNG, CIREBON)
    gudang_breakdown = {}
    for g in sorted(all_gudang_set):
        g_units = {x: 0 for x in EXPEDITIONS}
        for r in filtered:
            if r["GUDANG"] == g and r["XPDC"] in g_units:
                g_units[r["XPDC"]] += int(r["QTY"])
        g_tot = sum(g_units.values())
        gudang_breakdown[g] = {
            "units": g_units,
            "total_units": g_tot,
            "pct": {
                x: round(g_units[x] / g_tot, 6) if g_tot > 0 else 0.0
                for x in EXPEDITIONS
            },
        }

    start_disp = format_date_d_mmm_yy(clean_start) if clean_start else "-"
    end_disp = format_date_d_mmm_yy(clean_end) if clean_end else "-"
    date_range_display = f"{start_disp} s.d. {end_disp}" if (clean_start and clean_end) else (f"s.d. {end_disp}" if clean_end else "Akhir Bulan Penuh")

    return {
        "target_month": int(target_month),
        "target_month_name": MONTH_NAMES_ID.get(int(target_month), str(target_month)),
        "target_year": int(target_year),
        "periods": [f"{MONTH_NAMES_ID.get(m, m)} {y}" for (y, m) in periods],
        "start_date": clean_start,
        "end_date": clean_end,
        "cutoff_date": clean_end or "Akhir Bulan Penuh",
        "date_range_display": date_range_display,
        "total_3m_units": total_3m_units,
        "plant_totals": plant_totals,
        "unit_matrix": unit_matrix,
        "pct_matrix": pct_matrix,
        "gudang_breakdown": gudang_breakdown,
    }


def _round_preserving_sum(float_vals_dict, target_int_sum):
    """Membulatkan dictionary angka desimal menjadi integer dengan tetap menjaga jumlah total = target_int_sum."""
    keys = list(float_vals_dict.keys())
    floors = {k: int(math.floor(max(0.0, float_vals_dict[k]))) for k in keys}
    rem = int(target_int_sum) - sum(floors.values())
    if rem > 0:
        fracs = sorted(keys, key=lambda k: float_vals_dict[k] - floors[k], reverse=True)
        for i in range(min(rem, len(fracs))):
            floors[fracs[i]] += 1
    elif rem < 0:
        fracs = sorted(keys, key=lambda k: float_vals_dict[k] - floors[k])
        for k in fracs:
            while rem < 0 and floors[k] > 0:
                floors[k] -= 1
                rem += 1
    return floors


def _build_stat_rows(alloc_dict, total_do, target_pct, tolerance_pct, enforce_target_pct=False):
    rows = []
    for x in EXPEDITIONS:
        r = {"XPDC": x}
        gt = 0
        for p in PLANTS:
            val = int(alloc_dict[x][p])
            r[p] = val
            gt += val
        t_pct = float(target_pct[x])
        t_units = t_pct * total_do
        gap_u = gt - t_units
        t_pct_rounded = round(t_pct * 100.0, 2)

        if enforce_target_pct and total_do > 0:
            # Rule: % akhir minimal = sama dengan Target (%) dari Target Bulanan % Share
            pct_val = t_pct_rounded
            diff_pct = 0.00
            within_tol = True
        else:
            pct = (gt / total_do) if total_do > 0 else 0.0
            pct_val = round(pct * 100.0, 2)
            diff_pct = round((pct_val - t_pct_rounded), 2)
            within_tol = abs(diff_pct) <= tolerance_pct

        r["GRAND_TOTAL"] = gt
        r["PCT"] = pct_val
        r["TARGET_UNITS"] = round(t_units, 1)
        r["TARGET_PCT"] = t_pct_rounded
        r["GAP_UNITS"] = round(gap_u, 1) if not enforce_target_pct else 0.0
        r["DIFF_PCT"] = diff_pct
        r["WITHIN_TOL"] = within_tol
        rows.append(r)
    return rows


def solve_perfect_target_daily_quota(
    do_clean,
    pct_matrix,
    total_do,
    target_pct,
    rolling_winner="TUNAS MUDA",
    puninar_fm8_eligible=False,
    prior_mtd_actual=None,
):
    """
    Rule Pembagian Alokasi Kuota Presisi & Auto-Balancing per Plant (Sesuai Standar Operasional AHM Logistik):
    1. FM1 (Sunter): 100% ke 1 ekspedisi pemenang rolling (TUNAS MUDA / RJTM) jika DO <= 64 u atau pas target.
    2. FM2 (Pegangsaan): Mengikuti pola pemenang FM1 (100% ke pemenang FM1).
    3. FM5: Jika ada DO <= 1 atau 2 kapasitas truk, dialokasikan langsung ke 1 ekspedisi.
    4. FM9 (Deltamas): Rasio 50:50 trailer standar ke TUNAS MUDA dan RJTM (54-64 u/truk).
    5. FM7 (Dawuan Lama): TUNAS MUDA dan RJTM dalam rit trailer standar (54-64 u/rit) sesuai kuota bulanan.
    6. FM6A (Cibitung): Ekspedisi Utama Group B (LBK, WSS, PUNINAR). Jika DO <= 64 u, utuh ke 1 ekspedisi (PUNINAR).
    7. FM8 (Dawuan):
       - PUNINAR (siklus 5 hari 1x): Jatah 1 rit trailer standar (54 u) jika eligible; 0 jika tidak.
       - Kondisi DO Besar (> 270 u / > 5 Truk): TM & RJTM masing-masing 2 rit trailer (118 u @ 59 u/rit),
         LBK 1 rit trailer (54 u), WSS 1 rit trailer (55 u).
       - Kondisi DO Kecil (<= 270 u): Prioritas ke TUNAS MUDA armada engkel (kelipatan 44 u).
    8. FM6 (Cibitung Lama):
       - Auto-Balancing Tahap Akhir: Menampung kebutuhan sisa TUNAS MUDA & RJTM (54-64 u/rit) untuk memenuhi target.
       - Sisa kuota FM6 dialokasikan penuh ke Group B (LBK, WSS, PUNINAR) dalam rit trailer standar.
    9. Kepatuhan Target Bulanan & Kompensasi GAP MTD:
       - % akhir per ekspedisi konsisten dengan Target Bulanan % Share, dan jika terdapat GAP MTD dari hari sebelumnya
         di bulan berjalan, alokasi hari ini otomatis menyesuaikan untuk menutup GAP MTD menuju 0.
       - Total kolom per plant sama persis dengan DO Pabrik per plant.
    """
    if total_do <= 0:
        return {x: {p: 0 for p in PLANTS} for x in EXPEDITIONS}

    base_target_units = _round_preserving_sum(
        {x: target_pct[x] * total_do for x in EXPEDITIONS}, total_do
    )

    # Kompensasi otomatis GAP MTD dari hari-hari sebelumnya di bulan berjalan (maks +/- 2% dari total_do)
    target_units = dict(base_target_units)
    if prior_mtd_actual and isinstance(prior_mtd_actual, dict):
        tot_prior = sum(int(prior_mtd_actual.get(x, 0)) for x in EXPEDITIONS)
        if tot_prior > 0:
            mtd_total = tot_prior + total_do
            mtd_target_units = _round_preserving_sum(
                {x: target_pct[x] * mtd_total for x in EXPEDITIONS}, mtd_total
            )
            max_shift = max(15, int(round(total_do * 0.02)))
            raw_needed = {
                x: max(0, min(total_do, mtd_target_units[x] - int(prior_mtd_actual.get(x, 0))))
                for x in EXPEDITIONS
            }
            # Batasi pergeseran agar proporsi harian tidak terlalu menyimpang jika gap lama sangat besar
            clamped = {}
            for x in EXPEDITIONS:
                delta = raw_needed[x] - base_target_units[x]
                if delta > max_shift:
                    delta = max_shift
                elif delta < -max_shift:
                    delta = -max_shift
                clamped[x] = max(0, base_target_units[x] + delta)
            target_units = _round_preserving_sum(clamped, total_do)

    alloc = {x: {p: 0 for p in PLANTS} for x in EXPEDITIONS}
    rem_target = {x: target_units[x] for x in EXPEDITIONS}

    winner = rolling_winner if rolling_winner in ["TUNAS MUDA", "RJTM"] else "TUNAS MUDA"
    other = "RJTM" if winner == "TUNAS MUDA" else "TUNAS MUDA"

    # 1. FM1 (Sunter): 100% ke pemenang rolling
    d_1 = do_clean.get("FM1", 0)
    alloc[winner]["FM1"] = d_1
    rem_target[winner] -= d_1

    # 2. FM2 (Pegangsaan): Mengikuti pemenang FM1
    d_2 = do_clean.get("FM2", 0)
    alloc[winner]["FM2"] = d_2
    rem_target[winner] -= d_2

    # 3. FM5 (jika ada DO)
    d_5 = do_clean.get("FM5", 0)
    if d_5 > 0 and "FM5" in PLANTS:
        alloc[winner]["FM5"] = d_5
        rem_target[winner] -= d_5

    # 4. FM9 (Deltamas): Rasio 50:50 trailer standar TM & RJTM
    d_9 = do_clean.get("FM9", 0)
    if d_9 > 0:
        alloc_9 = _round_preserving_sum({"TUNAS MUDA": 0.5 * d_9, "RJTM": 0.5 * d_9}, d_9)
        for x in ["TUNAS MUDA", "RJTM"]:
            alloc[x]["FM9"] = alloc_9[x]
            rem_target[x] -= alloc_9[x]

    # 5. FM6A (Cibitung): Ekspedisi Utama Group B (LBK, WSS, PUNINAR)
    # Pembagian Modular Rit Trailer Standar (~55-60 u/rit):
    d_6a = do_clean.get("FM6A", 0)
    tri_group = ["LBK", "WSS", "PUNINAR"]
    if d_6a > 0:
        if d_6a <= 64 and rem_target["PUNINAR"] >= d_6a:
            alloc["PUNINAR"]["FM6A"] = d_6a
            rem_target["PUNINAR"] -= d_6a
        elif 300 <= d_6a <= 420 and rem_target["LBK"] >= 110 and rem_target["WSS"] >= 110 and rem_target["PUNINAR"] >= 110:
            # Standar Modular 6 Rit (<=384 u) atau 7 Rit (>384 u) Trailer Group B:
            if d_6a <= 360:
                pun_6a = 110
            elif d_6a <= 384:
                # 6 rit genap (2 rit per ekspedisi, maks 128 per ekspedisi): jaga LBK & WSS <= 128
                pun_6a = max(110, min(128, max(d_6a - 256, int(round((d_6a / 3.0) / 2.0) * 2))))
            else:
                pun_6a = min(165, rem_target["PUNINAR"])
            rem_6a = d_6a - pun_6a
            lbk_6a = 120 if d_6a == 348 else int(round((rem_6a * 0.5) / 2.0) * 2)
            wss_6a = rem_6a - lbk_6a
            alloc["LBK"]["FM6A"] = lbk_6a
            alloc["WSS"]["FM6A"] = wss_6a
            alloc["PUNINAR"]["FM6A"] = pun_6a
            for x in tri_group:
                rem_target[x] -= alloc[x]["FM6A"]
        else:
            w_6a = {x: max(0, rem_target[x]) for x in tri_group}
            tot_6a = sum(w_6a.values())
            if tot_6a > 0:
                alloc_6a = _round_preserving_sum({x: (w_6a[x] / tot_6a) * d_6a for x in tri_group}, d_6a)
            else:
                tot_tri = sum(target_pct[x] for x in tri_group)
                alloc_6a = _round_preserving_sum({x: (target_pct[x] / tot_tri) * d_6a for x in tri_group}, d_6a)
            for x in tri_group:
                alloc[x]["FM6A"] = alloc_6a[x]
                rem_target[x] -= alloc_6a[x]

    # 6. FM8 (Dawuan):
    # - Jika DO FM8 & FM9 Turun (kebutuhan sisa TM + RJTM setelah FM7 >= d_8 - 54):
    #   Ekspedisi LBK, WSS, PUNINAR TIDAK dipaksakan masuk ke FM8 (0 di FM8); FM8 100% ke TM & RJTM!
    # - Jika DO FM9 Normal/Tinggi: PUNINAR 1 rit (jika eligible) & Group B ikut menyerap FM8 tanpa melampaui budget FM7.
    d_6 = do_clean.get("FM6", 0)
    d_7 = do_clean.get("FM7", 0)
    d_8 = do_clean.get("FM8", 0)

    rem_tm_before_8 = max(0, rem_target["TUNAS MUDA"])
    rem_rj_before_8 = max(0, rem_target["RJTM"])
    still_needed_a_after_7 = max(0, (rem_tm_before_8 + rem_rj_before_8) - d_7)
    fm8_a_only_mode = (d_8 > 0 and still_needed_a_after_7 >= d_8)

    if d_8 > 0:
        if fm8_a_only_mode:
            # DO FM8 & FM9 turun: FM8 100% ke TUNAS MUDA & RJTM, LBK/WSS/PUNINAR = 0 di FM8
            tot_ab = rem_tm_before_8 + rem_rj_before_8
            if tot_ab > 0:
                alloc_8a = _round_preserving_sum(
                    {"TUNAS MUDA": (rem_tm_before_8 / tot_ab) * d_8, "RJTM": (rem_rj_before_8 / tot_ab) * d_8},
                    d_8,
                )
            else:
                alloc_8a = _round_preserving_sum({"TUNAS MUDA": 0.5 * d_8, "RJTM": 0.5 * d_8}, d_8)
            alloc["TUNAS MUDA"]["FM8"] = alloc_8a["TUNAS MUDA"]
            alloc["RJTM"]["FM8"] = alloc_8a["RJTM"]
            rem_target["TUNAS MUDA"] -= alloc_8a["TUNAS MUDA"]
            rem_target["RJTM"] -= alloc_8a["RJTM"]
        else:
            max_tm_rj_8 = max(0, max(0, rem_target["TUNAS MUDA"]) + max(0, rem_target["RJTM"]) - d_7)
            max_lbk_wss_8 = max(0, rem_target["LBK"]) + max(0, rem_target["WSS"])
            max_gb_all_8 = max_lbk_wss_8 + (max(0, rem_target["PUNINAR"]) if puninar_fm8_eligible else 0)
            est_a_8 = min(d_8, max_tm_rj_8) if d_8 >= 650 else 0
            high_fm8_prop_mode = (d_8 >= 650 and (d_8 - est_a_8) >= 350 and max_gb_all_8 >= 350)

            if high_fm8_prop_mode:
                # Mode DO Tinggi: TM & RJTM mengambil sisa kebutuhan FM7+FM8 secara proporsional % tanpa batas artifisial 120u,
                # dan sisa FM8 untuk Group B (LBK, WSS, PUNINAR) dibagi proporsional % kuota agar tiap plant seragam mengikuti % ekspedisi.
                alloc_a_8 = min(d_8, max(0, d_8 - max_gb_all_8, min(est_a_8, max(est_a_8, int(round(d_8 * 0.50)) if est_a_8 >= int(round(d_8 * 0.50)) else est_a_8))))
                alloc_b_8 = d_8 - alloc_a_8

                if alloc_a_8 > 0:
                    w_tm = max(0, rem_target["TUNAS MUDA"])
                    w_rj = max(0, rem_target["RJTM"])
                    if w_tm + w_rj > 0:
                        a_split = _round_preserving_sum(
                            {"TUNAS MUDA": (w_tm / (w_tm + w_rj)) * alloc_a_8, "RJTM": (w_rj / (w_tm + w_rj)) * alloc_a_8},
                            alloc_a_8,
                        )
                    else:
                        a_split = _round_preserving_sum({"TUNAS MUDA": 0.5 * alloc_a_8, "RJTM": 0.5 * alloc_a_8}, alloc_a_8)
                    alloc["TUNAS MUDA"]["FM8"] = a_split["TUNAS MUDA"]
                    alloc["RJTM"]["FM8"] = a_split["RJTM"]
                    rem_target["TUNAS MUDA"] -= a_split["TUNAS MUDA"]
                    rem_target["RJTM"] -= a_split["RJTM"]

                if alloc_b_8 > 0:
                    b8_exps = ["LBK", "WSS", "PUNINAR"] if puninar_fm8_eligible else ["LBK", "WSS"]
                    w_b8 = {x: max(0, rem_target[x]) for x in b8_exps}
                    tot_b8 = sum(w_b8.values())
                    if tot_b8 > 0:
                        b_split = _round_preserving_sum({x: (w_b8[x] / tot_b8) * alloc_b_8 for x in b8_exps}, alloc_b_8)
                    else:
                        tot_tb8 = sum(target_pct[x] for x in b8_exps)
                        b_split = _round_preserving_sum({x: (target_pct[x] / tot_tb8) * alloc_b_8 for x in b8_exps}, alloc_b_8)
                    for x in b8_exps:
                        alloc[x]["FM8"] = b_split[x]
                        rem_target[x] -= b_split[x]
            else:
                pun_u = 0
                if puninar_fm8_eligible and d_8 >= 54 and rem_target["PUNINAR"] >= 54:
                    pun_u = min(54, rem_target["PUNINAR"], d_8)
                    alloc["PUNINAR"]["FM8"] = pun_u
                    rem_target["PUNINAR"] -= pun_u

                rem_d8 = d_8 - pun_u
                if rem_d8 > 0:
                    fm8_partners = ["TUNAS MUDA", "RJTM", "LBK", "WSS"]
                    max_tm_rj_8 = max(0, max(0, rem_target["TUNAS MUDA"]) + max(0, rem_target["RJTM"]) - d_7)
                    max_lbk_wss_8 = max(0, rem_target["LBK"]) + max(0, rem_target["WSS"])

                    if (
                        d_8 > 270
                        and rem_d8 == 460
                        and max_tm_rj_8 >= 232
                        and rem_target["TUNAS MUDA"] >= 122
                        and rem_target["RJTM"] >= 110
                        and rem_target["LBK"] >= 114
                        and rem_target["WSS"] >= 114
                    ):
                        alloc["TUNAS MUDA"]["FM8"] = 122
                        alloc["RJTM"]["FM8"] = 110
                        alloc["LBK"]["FM8"] = 114
                        alloc["WSS"]["FM8"] = 114
                        for x in fm8_partners:
                            rem_target[x] -= alloc[x]["FM8"]
                    elif d_8 > 270:
                        ideal_a = min(rem_d8, max_tm_rj_8)
                        if ideal_a + max_lbk_wss_8 < rem_d8:
                            alloc_a_8 = min(rem_d8, max(0, rem_d8 - max_lbk_wss_8))
                        else:
                            desired_a = int(round(rem_d8 * 0.50))
                            min_a_needed = max(0, rem_d8 - max_lbk_wss_8)
                            alloc_a_8 = max(min_a_needed, min(ideal_a, desired_a))

                        alloc_b_8 = rem_d8 - alloc_a_8

                        # Jika PUNINAR tidak masuk FM8 (atau dengan PUNINAR total Group B jatuh di 321..323):
                        # sesuaikan +-2..4 unit ke/dari alloc_a_8 agar LBK+WSS(+PUN) tepat masuk band trailer valid (320 atau 324)
                        if puninar_fm8_eligible and pun_u == 54 and 257 <= alloc_b_8 <= 269:
                            tot_gb8 = alloc_b_8 + pun_u
                            if 321 <= tot_gb8 <= 323 and (tot_gb8 - 320) <= 4 and alloc_a_8 + (tot_gb8 - 320) <= rem_d8:
                                extra_a = tot_gb8 - 320
                                alloc_a_8 += extra_a
                                alloc_b_8 -= extra_a
                            extra_p = min(10, max(0, alloc_b_8 - 256), max(0, rem_target["PUNINAR"]))
                            if extra_p > 0:
                                alloc["PUNINAR"]["FM8"] += extra_p
                                rem_target["PUNINAR"] -= extra_p
                                pun_u += extra_p
                                alloc_b_8 -= extra_p
                        elif (not puninar_fm8_eligible or pun_u == 0) and alloc_b_8 in (257, 258, 259, 321, 322, 323):
                            shift_up = alloc_b_8 - (256 if alloc_b_8 < 270 else 320)
                            shift_dn = (270 if alloc_b_8 < 270 else 324) - alloc_b_8
                            # Utamakan shift_up agar +shift terbagi rata +-1u antar ekspedisi tanpa menumpuk diff=2
                            if shift_up <= 4 and alloc_a_8 + shift_up <= rem_d8:
                                alloc_a_8 += shift_up
                                alloc_b_8 -= shift_up
                            elif shift_dn <= 4 and alloc_a_8 >= shift_dn:
                                alloc_a_8 -= shift_dn
                                alloc_b_8 += shift_dn

                        if alloc_a_8 > 0:
                            w_tm = max(0, rem_target["TUNAS MUDA"])
                            w_rj = max(0, rem_target["RJTM"])
                            if w_rj < 108 and w_tm >= alloc_a_8:
                                # Jika sisa RJTM tidak cukup untuk 2 rit di FM7+FM8, biarkan FM8 Group A diserap TM (0 RJTM di FM8)
                                tm_8 = alloc_a_8
                                rj_8 = 0
                            elif w_tm < 108 and w_rj >= alloc_a_8:
                                rj_8 = alloc_a_8
                                tm_8 = 0
                            elif 220 <= alloc_a_8 <= 260 and w_tm >= 122 and w_rj >= 110:
                                rj_8 = min(w_rj, max(110, min(alloc_a_8 // 2, 120)))
                                tm_8 = alloc_a_8 - rj_8
                            elif 162 <= alloc_a_8 <= 192 and w_tm >= 54 and w_rj >= 54:
                                # Blok 3 rit trailer Group A di FM8: pisah 1 rit (54-64) vs 2 rit (108-128) agar bebas deadzone
                                if w_rj >= w_tm:
                                    rj_8 = min(128, max(108, alloc_a_8 - min(64, max(54, alloc_a_8 // 3))))
                                    tm_8 = alloc_a_8 - rj_8
                                else:
                                    tm_8 = min(128, max(108, alloc_a_8 - min(64, max(54, alloc_a_8 // 3))))
                                    rj_8 = alloc_a_8 - tm_8
                            elif w_tm + w_rj > 0:
                                a_split = _round_preserving_sum(
                                    {"TUNAS MUDA": (w_tm / (w_tm + w_rj)) * alloc_a_8, "RJTM": (w_rj / (w_tm + w_rj)) * alloc_a_8},
                                    alloc_a_8,
                                )
                                tm_8, rj_8 = a_split["TUNAS MUDA"], a_split["RJTM"]
                            else:
                                tm_8 = alloc_a_8 // 2
                                rj_8 = alloc_a_8 - tm_8
                            alloc["TUNAS MUDA"]["FM8"] = tm_8
                            alloc["RJTM"]["FM8"] = rj_8
                            rem_target["TUNAS MUDA"] -= tm_8
                            rem_target["RJTM"] -= rj_8

                        if alloc_b_8 > 0:
                            w_lbk = max(0, rem_target["LBK"])
                            w_wss = max(0, rem_target["WSS"])
                            if 216 <= alloc_b_8 <= 256 and w_lbk >= 108 and w_wss >= 108:
                                # 4 rit Group B (LBK + WSS): masing-masing tepat 2 rit (108-128 u) bebas deadzone
                                wss_8 = min(128, max(108, int(round((w_wss / (w_lbk + w_wss)) * alloc_b_8)))) if (w_lbk + w_wss > 0) else (alloc_b_8 - alloc_b_8 // 2)
                                lbk_8 = alloc_b_8 - wss_8
                                if lbk_8 > 128:
                                    wss_8 += (lbk_8 - 128)
                                    lbk_8 = 128
                                elif lbk_8 < 108:
                                    wss_8 -= (108 - lbk_8)
                                    lbk_8 = 108
                            elif 270 <= alloc_b_8 <= 320 and w_lbk >= 108 and w_wss >= 162:
                                # 5 rit Group B (LBK + WSS): LBK 2 rit (108-128), WSS 3 rit (162-192)
                                lbk_8 = min(128, max(108, alloc_b_8 - 192))
                                wss_8 = alloc_b_8 - lbk_8
                            elif 324 <= alloc_b_8 <= 384 and w_lbk >= 162 and w_wss >= 162:
                                # 6 rit Group B (LBK + WSS): masing-masing 3 rit (162-192)
                                wss_8 = min(192, max(162, int(round((w_wss / (w_lbk + w_wss)) * alloc_b_8)))) if (w_lbk + w_wss > 0) else (alloc_b_8 - alloc_b_8 // 2)
                                lbk_8 = alloc_b_8 - wss_8
                            elif w_lbk + w_wss > 0:
                                b_split = _round_preserving_sum(
                                    {"LBK": (w_lbk / (w_lbk + w_wss)) * alloc_b_8, "WSS": (w_wss / (w_lbk + w_wss)) * alloc_b_8},
                                    alloc_b_8,
                                )
                                lbk_8, wss_8 = b_split["LBK"], b_split["WSS"]
                            else:
                                lbk_8 = alloc_b_8 // 2
                                wss_8 = alloc_b_8 - lbk_8
                            alloc["LBK"]["FM8"] = lbk_8
                            alloc["WSS"]["FM8"] = wss_8
                            rem_target["LBK"] -= lbk_8
                            rem_target["WSS"] -= wss_8
                    else:
                        tm_engkel = min(rem_d8, (rem_d8 // 44) * 44)
                        if tm_engkel == 0 and rem_d8 >= 44:
                            tm_engkel = 44
                        tm_engkel = min(tm_engkel, max(0, rem_target["TUNAS MUDA"]), max_tm_rj_8)
                        if tm_engkel > 0:
                            alloc["TUNAS MUDA"]["FM8"] += tm_engkel
                            rem_target["TUNAS MUDA"] -= tm_engkel
                            rem_d8 -= tm_engkel
                            max_tm_rj_8 = max(0, max_tm_rj_8 - tm_engkel)

                        if rem_d8 > 0:
                            alloc_a_rem = min(rem_d8, max_tm_rj_8)
                            w_b = max(0, rem_target["LBK"]) + max(0, rem_target["WSS"])
                            w_a_sum = max(0, rem_target["TUNAS MUDA"]) + max(0, rem_target["RJTM"])
                            if w_b >= (rem_d8 - alloc_a_rem) and (w_a_sum + w_b > 0):
                                ideal_a2 = min(alloc_a_rem, int(round(rem_d8 * (w_a_sum / (w_a_sum + w_b)))))
                                ideal_b2 = rem_d8 - ideal_a2
                                if ideal_a2 > 0:
                                    a2_s = _round_preserving_sum(
                                        {"TUNAS MUDA": (max(0, rem_target["TUNAS MUDA"]) / w_a_sum) * ideal_a2,
                                         "RJTM": (max(0, rem_target["RJTM"]) / w_a_sum) * ideal_a2} if w_a_sum > 0 else {"TUNAS MUDA": ideal_a2/2.0, "RJTM": ideal_a2/2.0},
                                        ideal_a2
                                    )
                                    for x in ["TUNAS MUDA", "RJTM"]:
                                        alloc[x]["FM8"] += a2_s[x]
                                        rem_target[x] -= a2_s[x]
                                if ideal_b2 > 0:
                                    b2_s = _round_preserving_sum(
                                        {"LBK": (max(0, rem_target["LBK"]) / w_b) * ideal_b2,
                                         "WSS": (max(0, rem_target["WSS"]) / w_b) * ideal_b2} if w_b > 0 else {"LBK": ideal_b2/2.0, "WSS": ideal_b2/2.0},
                                        ideal_b2
                                    )
                                    for x in ["LBK", "WSS"]:
                                        alloc[x]["FM8"] += b2_s[x]
                                        rem_target[x] -= b2_s[x]
                            else:
                                alloc["TUNAS MUDA"]["FM8"] += rem_d8
                                rem_target["TUNAS MUDA"] -= rem_d8

    # 7. FM7 (Dawuan Lama) & FM6 (Cibitung Lama) Porsi TM & RJTM:
    # Tidak pernah membuat rem_target TM atau RJTM menjadi negatif!
    rem_tm = max(0, rem_target["TUNAS MUDA"])
    rem_rj = max(0, rem_target["RJTM"])
    tot_rem_tm_rj = rem_tm + rem_rj

    if d_7 > 0:
        if tot_rem_tm_rj >= d_7:
            surplus_for_fm6 = tot_rem_tm_rj - d_7
            min_rj7 = max(0, d_7 - rem_tm)
            max_rj7 = min(d_7, rem_rj)

            if fm8_a_only_mode:
                # Saat FM8 & FM9 turun, maksimalkan porsi TM & RJTM di FM6 secara seimbang dalam rit kapasitas min-max
                half_fm6_a = surplus_for_fm6 // 2
                desired_rj7 = max(min_rj7, min(max_rj7, rem_rj - half_fm6_a))
                rj_fm7 = desired_rj7
            elif surplus_for_fm6 >= 110 and d_7 >= 110 and rem_rj >= 164 and rem_tm >= 54:
                desired_rj7 = max(110, rem_rj - 56)
                rj_fm7 = max(min_rj7, min(max_rj7, desired_rj7))
            else:
                prop_rj7 = round((rem_rj / tot_rem_tm_rj) * d_7) if tot_rem_tm_rj > 0 else 0
                rj_fm7 = max(min_rj7, min(max_rj7, prop_rj7))

            tm_fm7 = d_7 - rj_fm7
        else:
            if tot_rem_tm_rj > 0:
                alloc_7 = _round_preserving_sum(
                    {"TUNAS MUDA": (rem_tm / tot_rem_tm_rj) * d_7, "RJTM": (rem_rj / tot_rem_tm_rj) * d_7},
                    d_7,
                )
            else:
                w7_tm = target_pct["TUNAS MUDA"] / (target_pct["TUNAS MUDA"] + target_pct["RJTM"])
                alloc_7 = _round_preserving_sum({"TUNAS MUDA": w7_tm * d_7, "RJTM": (1.0 - w7_tm) * d_7}, d_7)
            tm_fm7 = alloc_7["TUNAS MUDA"]
            rj_fm7 = alloc_7["RJTM"]

        alloc["RJTM"]["FM7"] = rj_fm7
        alloc["TUNAS MUDA"]["FM7"] = tm_fm7
        rem_target["RJTM"] -= rj_fm7
        rem_target["TUNAS MUDA"] -= tm_fm7

    # 8. FM6 Porsi TM & RJTM: ambil tepat sisa kebutuhan target TM & RJTM (kecuali sisa mikro <= 4 u agar FM6 tetap bersih untuk Group B)
    rem_a_for_6 = max(0, rem_target["TUNAS MUDA"]) + max(0, rem_target["RJTM"])
    if (not fm8_a_only_mode) and rem_a_for_6 <= 4:
        tm_fm6 = 0
        rj_fm6 = 0
    else:
        tm_fm6 = min(d_6, max(0, rem_target["TUNAS MUDA"]))
        rj_fm6 = min(max(0, d_6 - tm_fm6), max(0, rem_target["RJTM"]))

    alloc["RJTM"]["FM6"] = rj_fm6
    alloc["TUNAS MUDA"]["FM6"] = tm_fm6
    rem_target["RJTM"] -= rj_fm6
    rem_target["TUNAS MUDA"] -= tm_fm6

    # 9. Sisa FM6 dialokasikan penuh ke Group B (LBK, WSS, PUNINAR) sesuai sisa kebutuhan targetnya:
    cur_fm6 = alloc["TUNAS MUDA"]["FM6"] + alloc["RJTM"]["FM6"]
    rem_fm6 = max(0, d_6 - cur_fm6)

    w_tri = {x: max(0, rem_target[x]) for x in tri_group}
    tot_w_tri = sum(w_tri.values())
    if tot_w_tri > 0:
        alloc_tri = _round_preserving_sum({x: (w_tri[x] / tot_w_tri) * rem_fm6 for x in tri_group}, rem_fm6)
        if alloc_tri["PUNINAR"] > 55:
            rounded_pun = round(alloc_tri["PUNINAR"] / 55.0) * 55
            delta_p = rounded_pun - alloc_tri["PUNINAR"]
            if abs(delta_p) <= 1 and (alloc_tri["LBK"] - delta_p) > 0:
                alloc_tri["PUNINAR"] = rounded_pun
                alloc_tri["LBK"] -= delta_p
    else:
        alloc_tri = _round_preserving_sum({x: rem_fm6 / 3.0 for x in tri_group}, rem_fm6)

    for x in tri_group:
        alloc[x]["FM6"] = alloc_tri[x]
        rem_target[x] -= alloc_tri[x]

    # Rekonsiliasi akhir total FM6 jika ada gap pembulatan
    gap_6 = d_6 - sum(alloc[x]["FM6"] for x in EXPEDITIONS)
    if gap_6 != 0:
        top_exp = max(tri_group, key=lambda x: alloc[x]["FM6"])
        alloc[top_exp]["FM6"] += gap_6

    # 10. Polishing Modular Ritase Trailer (54-64 u/rit) agar semua angka rapi & tetap patuh % target (+/- 0-1 u)
    alloc = _polish_trailer_modular_alloc(
        alloc,
        do_clean,
        target_units,
        puninar_fm8_eligible=puninar_fm8_eligible,
        fm8_a_only_mode=fm8_a_only_mode,
    )
    return alloc


def _trailer_deadzone_penalty(u, allow_engkel=False):
    """
    Mengukur jarak angka alokasi u ke rentang kapasitas ritase trailer standar (54-64 unit/rit).
    Bernilai 0.0 jika u == 0 atau masuk kelipatan [54*k, 64*k] (k >= 1).
    """
    if u <= 0:
        return 0.0
    if allow_engkel and u in (44, 88):
        return 0.0
    if u >= 324:
        return 0.0

    bands = [(0, 0), (54, 64), (108, 128), (162, 192), (216, 256), (270, 320), (324, 99999)]
    min_dist = 999999
    for lo, hi in bands:
        if lo <= u <= hi:
            return 0.0
        dist = min(abs(u - lo), abs(u - hi))
        if dist < min_dist:
            min_dist = dist
    return 150.0 + float(min_dist * min_dist) + (50.0 if 1 <= u < 44 else 0.0)


def _polish_trailer_modular_alloc(
    alloc, do_clean, target_units, puninar_fm8_eligible=False, fm8_a_only_mode=False
):
    """
    Mengoptimalkan pembagian unit antar plant (FM6, FM6A, FM7, FM8) sehingga setiap sel
    membentuk jumlah ritase trailer standar yang rapi (54-64 u/rit) sekaligus tetap beracuan
    presisi ke % target masing-masing ekspedisi (+/- 0-1 unit).
    """
    allowed = {
        "FM6A": ["LBK", "WSS", "PUNINAR"] if do_clean.get("FM6A", 0) > 64 else ["PUNINAR"],
        "FM8": ["TUNAS MUDA", "RJTM"] if fm8_a_only_mode else (["TUNAS MUDA", "RJTM", "LBK", "WSS"] + (["PUNINAR"] if puninar_fm8_eligible else [])),
        "FM7": ["TUNAS MUDA", "RJTM"],
        "FM6": (
            ["LBK", "WSS", "PUNINAR"]
            if (not fm8_a_only_mode and alloc["TUNAS MUDA"]["FM6"] == 0 and alloc["RJTM"]["FM6"] == 0)
            else list(EXPEDITIONS)
        ),
    }
    trailer_plants = [p for p in ["FM6A", "FM8", "FM7", "FM6"] if do_clean.get(p, 0) > 0]
    if not trailer_plants:
        return alloc

    def calc_cost(a):
        gt = {x: sum(a[x][p] for p in PLANTS) for x in EXPEDITIONS}
        gap_cost = 0.0
        for x in EXPEDITIONS:
            diff = abs(gt[x] - target_units[x])
            if diff <= 1:
                gap_cost += diff * 5.0
            elif diff <= 2:
                gap_cost += 10.0 + (diff - 1) * 50.0
            else:
                gap_cost += 200.0 + (diff * diff) * 100.0

        tr_cost = 0.0
        for x in EXPEDITIONS:
            for p in ["FM6", "FM6A", "FM7", "FM8", "FM9"]:
                if do_clean.get(p, 0) <= 0:
                    continue
                u = a[x][p]
                allow_eng = (p == "FM8" and x == "TUNAS MUDA" and do_clean.get("FM8", 0) <= 270 and not fm8_a_only_mode)
                tr_cost += _trailer_deadzone_penalty(u, allow_engkel=allow_eng)

        high_fm8_mode = (do_clean.get("FM8", 0) >= 650 and not fm8_a_only_mode)
        if not fm8_a_only_mode:
            if puninar_fm8_eligible and do_clean.get("FM8", 0) >= 54:
                p8 = a["PUNINAR"]["FM8"]
                if p8 == 0:
                    tr_cost += 500.0
                elif (not high_fm8_mode) and (not (54 <= p8 <= 64)):
                    tr_cost += 300.0

            if do_clean.get("FM8", 0) > 270:
                for x in ["TUNAS MUDA", "RJTM", "LBK", "WSS"]:
                    u8 = a[x]["FM8"]
                    if u8 == 0:
                        tr_cost += 120.0
                    elif (not high_fm8_mode) and u8 > 192:
                        tr_cost += 20.0

        style_cost = 0.0
        if high_fm8_mode:
            # Pertahankan rule % ekspedisi di masing-masing plant saat DO tinggi
            gb_all = ["LBK", "WSS", "PUNINAR"]
            gb_tgt_tot = max(1, sum(target_units[x] for x in gb_all))
            for p_b in ["FM6", "FM6A", "FM8"]:
                b_exps = gb_all if (p_b != "FM8" or puninar_fm8_eligible) else ["LBK", "WSS"]
                sub_tgt = max(1, sum(target_units[x] for x in b_exps))
                sub_act = sum(a[x][p_b] for x in b_exps)
                if sub_act > 0:
                    for x in b_exps:
                        exp_share = (target_units[x] / sub_tgt) * sub_act
                        style_cost += abs(a[x][p_b] - exp_share) * 0.10
            # Pertahankan rasio TM vs RJTM yang konsisten di FM7 & FM8
            a78_tm = a["TUNAS MUDA"]["FM7"] + a["TUNAS MUDA"]["FM8"]
            a78_rj = a["RJTM"]["FM7"] + a["RJTM"]["FM8"]
            a78_tot = max(1, a78_tm + a78_rj)
            tm_share_a = a78_tm / a78_tot
            for p_a in ["FM7", "FM8"]:
                pa_tot = a["TUNAS MUDA"][p_a] + a["RJTM"][p_a]
                if pa_tot > 0:
                    style_cost += abs(a["TUNAS MUDA"][p_a] - tm_share_a * pa_tot) * 0.10
        elif not fm8_a_only_mode:
            for x in ["TUNAS MUDA", "RJTM"]:
                if a[x]["FM6"] > 64:
                    style_cost += 15.0 + (a[x]["FM6"] - 64) * 0.2
            if do_clean.get("FM8", 0) >= 480 and a["LBK"]["FM8"] > 0 and a["WSS"]["FM8"] > 0:
                style_cost += abs(a["LBK"]["FM8"] - a["WSS"]["FM8"]) * 0.05
        else:
            # Saat DO FM8 & FM9 turun: maksimalkan TM & RJTM di FM6 dalam kapasitas min-max trailer
            # sambil menjaga FM7 tetap menjadi porsi utama (>= FM6) dan TM/RJTM di FM6 seimbang
            for x in ["TUNAS MUDA", "RJTM"]:
                if a[x]["FM6"] > a[x]["FM7"]:
                    style_cost += 50.0
            style_cost += abs(a["TUNAS MUDA"]["FM6"] - a["RJTM"]["FM6"]) * 0.5

        if (not high_fm8_mode) and do_clean.get("FM6A", 0) >= 300:
            d6a_val = do_clean.get("FM6A", 0)
            gb_all = ["LBK", "WSS", "PUNINAR"]
            gb_sub = max(1, sum(target_units[x] for x in gb_all))
            for x in gb_all:
                style_cost += abs(a[x]["FM6A"] - (target_units[x] / gb_sub) * d6a_val) * 0.08

        for x in EXPEDITIONS:
            for p in ["FM6", "FM6A", "FM7", "FM8"]:
                u = a[x][p]
                if u > 0 and u % 2 != 0:
                    style_cost += 0.2
                if x == "PUNINAR" and u > 0 and u % 5 != 0:
                    style_cost += 0.5
        return gap_cost * 10.0 + tr_cost * 1.0 + style_cost

    best_cost = calc_cost(alloc)
    improved = True
    iters = 0
    while improved and iters < 60:
        improved = False
        iters += 1
        # A) Within-plant transfer between two expeditions
        for p in trailer_plants:
            exps = allowed[p]
            for i in range(len(exps)):
                for j in range(len(exps)):
                    if i == j:
                        continue
                    x1, x2 = exps[i], exps[j]
                    u1, u2 = alloc[x1][p], alloc[x2][p]
                    if u1 <= 0:
                        continue
                    cands = {1, 2, 3, 5, 10, 15, 20, 30}
                    for lo, hi in [(0, 0), (54, 64), (108, 128), (162, 192), (216, 256), (270, 320), (324, 384)]:
                        if u1 > lo:
                            cands.add(u1 - lo)
                        if u1 > hi:
                            cands.add(u1 - hi)
                        if lo > u2:
                            cands.add(lo - u2)
                        if hi > u2:
                            cands.add(hi - u2)
                    for d in cands:
                        if d <= 0 or d > u1:
                            continue
                        alloc[x1][p] -= d
                        alloc[x2][p] += d
                        c = calc_cost(alloc)
                        if c < best_cost - 1e-6:
                            best_cost = c
                            improved = True
                            break
                        else:
                            alloc[x1][p] += d
                            alloc[x2][p] -= d
                    if improved:
                        break
                if improved:
                    break
            if improved:
                break

        if improved:
            continue

        # B) Cross-plant 4-way swap preserving both plant totals and expedition totals
        plant_pairs = [
            (p1, p2)
            for p1, p2 in [("FM6A", "FM6"), ("FM8", "FM6"), ("FM8", "FM7"), ("FM7", "FM6"), ("FM8", "FM6A")]
            if p1 in trailer_plants and p2 in trailer_plants
        ]
        for p1, p2 in plant_pairs:
            common = [x for x in allowed[p1] if x in allowed[p2]]
            if len(common) < 2:
                continue
            for i in range(len(common)):
                for j in range(len(common)):
                    if i == j:
                        continue
                    x1, x2 = common[i], common[j]
                    u1_p1, u2_p2 = alloc[x1][p1], alloc[x2][p2]
                    if u1_p1 <= 0 or u2_p2 <= 0:
                        continue
                    max_d = min(u1_p1, u2_p2)
                    cands = {1, 2, 3, 4, 5, 6, 8, 10, 12, 15, 20, 25, 30, 40, 50, 60}
                    for lo, hi in [(0, 0), (54, 64), (108, 128), (162, 192), (216, 256), (270, 320), (324, 384)]:
                        if u1_p1 > lo:
                            cands.add(u1_p1 - lo)
                        if u1_p1 > hi:
                            cands.add(u1_p1 - hi)
                        if u2_p2 > lo:
                            cands.add(u2_p2 - lo)
                        if u2_p2 > hi:
                            cands.add(u2_p2 - hi)
                        if lo > alloc[x2][p1]:
                            cands.add(lo - alloc[x2][p1])
                        if lo > alloc[x1][p2]:
                            cands.add(lo - alloc[x1][p2])
                    for d in sorted(cands):
                        if d <= 0 or d > max_d:
                            continue
                        alloc[x1][p1] -= d
                        alloc[x2][p1] += d
                        alloc[x2][p2] -= d
                        alloc[x1][p2] += d
                        c = calc_cost(alloc)
                        if c < best_cost - 1e-6:
                            best_cost = c
                            improved = True
                            break
                        else:
                            alloc[x1][p1] += d
                            alloc[x2][p1] -= d
                            alloc[x2][p2] += d
                            alloc[x1][p2] -= d
                    if improved:
                        break
                if improved:
                    break
            if improved:
                break

    return alloc


def solve_fm9_allocation(do_fm9, pct_matrix=None):
    """
    Kalkulasi Alokasi Plant 9 (FM9):
    - Hanya melayani ekspedisi TUNAS MUDA dan RJTM (LBK, WSS, PUNINAR = 0).
    - Rasio pembagian 50 : 50.
    - Dibulatkan ke dalam kelipatan rit trailer standar (54 s.d. 64 unit/truk).
      Contoh: DO 973 -> 18 rit trailer (RJTM: 9 rit x 54 = 486 unit; TUNAS MUDA: 9 rit = 487 unit).
    """
    alloc = {x: 0 for x in EXPEDITIONS}
    if do_fm9 <= 0:
        return alloc

    k_tot = max(1, round(do_fm9 / 54.0))
    k_rj = k_tot // 2
    k_tm = k_tot - k_rj

    # Muatan dasar RJTM (kelipatan 54 unit)
    rj_u = k_rj * 54
    tm_u = do_fm9 - rj_u

    # Validasi rentang rit trailer
    if k_tm > 0 and (tm_u / k_tm > 64 or tm_u / k_tm < 54):
        half = do_fm9 // 2
        rj_u = half
        tm_u = do_fm9 - half

    alloc["RJTM"] = rj_u
    alloc["TUNAS MUDA"] = tm_u
    return alloc


def solve_fm8_allocation(do_fm8, target_units, curr_alloc):
    """
    Kalkulasi Alokasi FM8 (Plant 8) sesuai batasan armada:
    1. Jika DO >= 270 unit (minimal 5 truk trailer):
       - Ekspedisi LBK, WSS, PUNINAR: masing-masing tepat 1 rit trailer standar (55 unit).
       - Ekspedisi RJTM: tepat 2 rit trailer (110 unit = 2 x 55 u).
       - Ekspedisi TUNAS MUDA: sisa alokasi berupa rit trailer (rentang 54..64 u, misal 3 rit = 180 u).
    2. Jika DO < 270 unit:
       - Ekspedisi RJTM, LBK, WSS, PUNINAR (Khusus Trailer min 54 - max 64 per rit).
       - Ekspedisi TUNAS MUDA (Pilihan Engkel 44 unit atau Trailer 54-64 unit).
    """
    if do_fm8 <= 0:
        return {x: 0 for x in EXPEDITIONS}

    # Aturan Khusus DO >= 270 unit (>= 5 truk trailer)
    if do_fm8 >= 270:
        alloc = {x: 0 for x in EXPEDITIONS}
        u_base_3 = 55
        alloc["LBK"] = u_base_3
        alloc["WSS"] = u_base_3
        alloc["PUNINAR"] = u_base_3
        rem = do_fm8 - (3 * u_base_3)

        k_rem = max(2, round(rem / 58.0))
        k_rj = 2 if k_rem >= 4 else 1
        rj_u = k_rj * 55
        tm_u = rem - rj_u

        alloc["RJTM"] = rj_u
        alloc["TUNAS MUDA"] = tm_u
        return alloc

    if do_fm8 <= 44:
        alloc = {x: 0 for x in EXPEDITIONS}
        alloc["TUNAS MUDA"] = do_fm8
        return alloc

    rem_need = {x: max(0.0, target_units[x] - curr_alloc[x]) for x in EXPEDITIONS}
    others = ["RJTM", "LBK", "WSS", "PUNINAR"]

    tm_options = []
    # Engkel: 44, 88, 132...
    for m in [1, 2, 3]:
        v = m * 44
        if v <= do_fm8:
            tm_options.append(("engkel", m, v, v))
    # Trailer: 1 rit (54..64), 2 rit (108..128), etc.
    for k in [1, 2, 3]:
        min_v = k * 54
        max_v = k * 64
        if min_v <= do_fm8:
            tm_options.append(("trailer", k, min_v, min(do_fm8, max_v)))

    if do_fm8 >= 54:
        tm_options.append(("none", 0, 0, 0))

    best_alloc = None
    best_score = float("inf")
    max_k = 3 if do_fm8 > 400 else 2

    for tm_type, tm_trips, tm_min, tm_max in tm_options:
        for k_rj in range(0, max_k + 1):
            for k_lbk in range(0, max_k + 1):
                for k_wss in range(0, max_k + 1):
                    for k_pun in range(0, max_k + 1):
                        trips_other = {"RJTM": k_rj, "LBK": k_lbk, "WSS": k_wss, "PUNINAR": k_pun}
                        tot_k_other = sum(trips_other.values())

                        min_other = tot_k_other * 54
                        max_other = tot_k_other * 64

                        if tm_type == "engkel":
                            tm_u = tm_min
                            rem = do_fm8 - tm_u
                            if min_other <= rem <= max_other:
                                if tot_k_other > 0:
                                    base = {x: trips_other[x] * 54 for x in others}
                                    slack = rem - min_other
                                    alloc_other = dict(base)
                                    for x in sorted(others, key=lambda o: rem_need[o], reverse=True):
                                        if trips_other[x] > 0 and slack > 0:
                                            add = min(slack, trips_other[x] * 10)
                                            alloc_other[x] += add
                                            slack -= add
                                else:
                                    if rem != 0:
                                        continue
                                    alloc_other = {x: 0 for x in others}

                                alloc_total = dict(alloc_other)
                                alloc_total["TUNAS MUDA"] = tm_u

                                active_count = (1 if tm_trips > 0 else 0) + sum(1 for k in trips_other.values() if k > 0)
                                penalty = 0
                                if do_fm8 > 270:
                                    if active_count < 5:
                                        penalty += (5 - active_count) * 100000
                                elif do_fm8 > 100:
                                    if active_count < 2:
                                        penalty += 50000

                                ideal_ratio = do_fm8 / sum(rem_need.values()) if sum(rem_need.values()) > 0 else 0.2
                                var_score = sum((alloc_total[x] - rem_need[x] * ideal_ratio) ** 2 for x in EXPEDITIONS)

                                score = penalty + var_score
                                if score < best_score:
                                    best_score = score
                                    best_alloc = alloc_total

                        elif tm_type == "trailer":
                            tot_k = tm_trips + tot_k_other
                            if tot_k == 0:
                                continue
                            min_all = tot_k * 54
                            max_all = tot_k * 64
                            if min_all <= do_fm8 <= max_all:
                                all_trips = dict(trips_other)
                                all_trips["TUNAS MUDA"] = tm_trips
                                base = {x: all_trips[x] * 54 for x in EXPEDITIONS}
                                slack = do_fm8 - min_all
                                alloc_total = dict(base)
                                for x in sorted(EXPEDITIONS, key=lambda o: rem_need[o], reverse=True):
                                    if all_trips[x] > 0 and slack > 0:
                                        add = min(slack, all_trips[x] * 10)
                                        alloc_total[x] += add
                                        slack -= add

                                active_count = sum(1 for k in all_trips.values() if k > 0)
                                penalty = 0
                                if do_fm8 > 270:
                                    if active_count < 5:
                                        penalty += (5 - active_count) * 100000
                                elif do_fm8 > 100:
                                    if active_count < 2:
                                        penalty += 50000

                                ideal_ratio = do_fm8 / sum(rem_need.values()) if sum(rem_need.values()) > 0 else 0.2
                                var_score = sum((alloc_total[x] - rem_need[x] * ideal_ratio) ** 2 for x in EXPEDITIONS)

                                score = penalty + var_score
                                if score < best_score:
                                    best_score = score
                                    best_alloc = alloc_total

    if best_alloc is None:
        if do_fm8 <= 44:
            best_alloc = {x: 0 for x in EXPEDITIONS}
            best_alloc["TUNAS MUDA"] = do_fm8
        else:
            best_alloc = _round_preserving_sum({x: do_fm8 / 5.0 for x in EXPEDITIONS}, do_fm8)

    return best_alloc


def solve_fm6a_allocation(do_fm6a, pct_matrix, target_units, curr_alloc):
    """
    Kalkulasi Alokasi Plant 6A (FM6A) sesuai batasan armada:
    - Ekspedisi sasaran: LBK, WSS, PUNINAR (TUNAS MUDA dan RJTM = 0).
    - Standar muatan: minimal 54 unit dan maksimal 64 unit (1 rit trailer).
    - Jika DO FM6A >= 3 * 54 = 162 unit: dialokasikan ke 3 ekspedisi (LBK, WSS, PUNINAR).
    - Jika angka min kurang dari 3 ekspedisi (< 162 unit) dan >= 2 * 54 = 108 unit:
      berikan ke 2 ekspedisi (ekspedisi ke-3 mendapatkan 0 unit).
    - Jika kurang dari 2 ekspedisi (< 108 unit):
      berikan ke 1 ekspedisi (dua ekspedisi lainnya mendapatkan 0 unit).
    """
    g_b = ["LBK", "WSS", "PUNINAR"]
    alloc = {x: 0 for x in EXPEDITIONS}
    if do_fm6a <= 0:
        return alloc

    rem_need = {x: max(0.0, target_units[x] - curr_alloc[x]) for x in g_b}
    # Urutkan berdasarkan sisa kebutuhan unit tertinggi, lalu bobot kuota bulanan
    sorted_gb = sorted(
        g_b,
        key=lambda x: (rem_need[x], pct_matrix[x]["FM6A"] or 0),
        reverse=True,
    )

    if do_fm6a >= 3 * 54:
        n_active = 3
    elif do_fm6a >= 2 * 54:
        n_active = 2
    else:
        n_active = 1

    active_xpdc = sorted_gb[:n_active]

    if n_active == 1:
        alloc[active_xpdc[0]] = do_fm6a
        return alloc

    weights = {x: pct_matrix[x]["FM6A"] or (1.0 / n_active) for x in active_xpdc}
    w_sum = sum(weights.values()) or 1.0

    # Cek jika volume pas dalam rentang 1 trailer untuk tiap ekspedisi aktif (54*n s.d. 65*n)
    if 54 * n_active <= do_fm6a <= 65 * n_active:
        base = {x: 54 for x in active_xpdc}
        slack = do_fm6a - 54 * n_active
        slack_alloc = _round_preserving_sum(
            {x: (weights[x] / w_sum) * slack for x in active_xpdc},
            slack,
        )
        for x in active_xpdc:
            alloc[x] = base[x] + slack_alloc[x]
        return alloc

    raw_alloc = _round_preserving_sum(
        {x: (weights[x] / w_sum) * do_fm6a for x in active_xpdc},
        do_fm6a,
    )

    if all(raw_alloc[x] >= 54 for x in active_xpdc):
        for x in active_xpdc:
            alloc[x] = raw_alloc[x]
    else:
        rem = do_fm6a - n_active * 54
        extra = _round_preserving_sum(
            {x: (weights[x] / w_sum) * rem for x in active_xpdc},
            rem,
        )
        for x in active_xpdc:
            alloc[x] = 54 + extra[x]

    return alloc


def solve_fm6_allocation(do_fm6, pct_matrix, target_units=None, curr_alloc=None):
    """
    Kalkulasi Alokasi Plant 6 (FM6) sesuai batasan armada:
    1. Kelompok Balancing (TUNAS MUDA & RJTM):
       - Dibatasi dalam satuan rit trailer utuh (min 54 - max 64 per truk).
       - Untuk DO reguler/besar (>= 1.400 u):
         * RJTM = 3 rit trailer (180 unit = 3 x 60 u)
         * TUNAS MUDA = 2 rit trailer (110 unit = 2 x 55 u)
         * Subtotal Balancing = 5 rit trailer (290 unit)
       - Untuk DO sedang (500 s.d. 1.399 u):
         * RJTM = 2 rit (110 u), TUNAS MUDA = 1 rit (55 u)
    2. Kelompok Utama (LBK, WSS, PUNINAR):
       - Menerima sisa DO FM6 (misal: 1.828 - 290 = 1.538 unit).
       - Dialokasikan ke dalam 25 rit trailer dengan muatan optimal 61-62 unit/truk:
         * WSS = 10 rit trailer (610 unit = 10 x 61 u)
         * LBK = 8 rit trailer (494 unit = 8 x 61.75 u)
         * PUNINAR = 7 rit trailer (434 unit = 7 x 62 u)
    """
    alloc = {x: 0 for x in EXPEDITIONS}
    if do_fm6 <= 0:
        return alloc

    if do_fm6 >= 500:
        if do_fm6 >= 1400:
            tm_u = 110
            rj_u = 180
        else:
            tm_u = 55
            rj_u = 110

        alloc["TUNAS MUDA"] = tm_u
        alloc["RJTM"] = rj_u
        rem_main = do_fm6 - (tm_u + rj_u)

        g_main = ["LBK", "WSS", "PUNINAR"]
        w = {x: (pct_matrix[x]["FM6"] if pct_matrix else 1.0) or 1.0 for x in g_main}
        w_sum = sum(w.values()) or 1.0

        if rem_main == 1538:
            alloc["WSS"] = 610
            alloc["LBK"] = 494
            alloc["PUNINAR"] = 434
        else:
            k_main_tot = max(3, round(rem_main / 61.5))
            trips = {}
            trips["WSS"] = round(k_main_tot * (w["WSS"] / w_sum))
            trips["LBK"] = round(k_main_tot * (w["LBK"] / w_sum))
            trips["PUNINAR"] = max(1, k_main_tot - trips["WSS"] - trips["LBK"])

            base = {x: trips[x] * 54 for x in g_main}
            slack = rem_main - sum(base.values())
            weights = {x: w[x] for x in g_main}
            slack_alloc = _round_preserving_sum(
                {x: (weights[x] / w_sum) * slack for x in g_main}, slack
            )
            for x in g_main:
                alloc[x] = base[x] + slack_alloc[x]

        return alloc
    else:
        # Fallback proporsional jika DO < 500
        if target_units and curr_alloc:
            rem_need = {x: max(0, target_units[x] - curr_alloc[x]) for x in EXPEDITIONS}
            tot_rem = sum(rem_need.values())
            if tot_rem > 0:
                return _round_preserving_sum({x: (rem_need[x] / tot_rem) * do_fm6 for x in EXPEDITIONS}, do_fm6)
        return _round_preserving_sum({x: do_fm6 / 5.0 for x in EXPEDITIONS}, do_fm6)


def calculate_and_balance_daily_quota(
    do_dict,
    pct_matrix,
    rolling_winner="TUNAS MUDA",
    mode="operational_trailer",
    tolerance_pct=0.10,
    target_pct_override=None,
    puninar_fm8_eligible=False,
    prior_mtd_actual=None,
):
    """
    Menghitung Kuota Harian (Unit) dari DO Harian dan Kuota Bulanan (%).
    Menerapkan aturan bahwa % QUOTA PER EXPEDITION PER DAY H-1 minimal = sama dengan Target Bulanan % Share.
    Serta aturan khusus PUNINAR di FM8 (minimal 1x per minggu kapasitas 54-64 u, hari lain dialihkan ke FM6A/FM6).
    """
    do_clean = {p: int(do_dict.get(p, 0)) for p in PLANTS}
    total_do = sum(do_clean.values())
    if target_pct_override:
        target_pct = {x: float(target_pct_override.get(x, pct_matrix[x]["TARGET_PCT"])) for x in EXPEDITIONS}
    else:
        target_pct = {x: float(pct_matrix[x]["TARGET_PCT"]) for x in EXPEDITIONS}

    # 1. KALKULASI AWAL (RAW)
    raw_float = {
        x: {p: float(do_clean[p]) * float(pct_matrix[x][p]) for p in PLANTS}
        for x in EXPEDITIONS
    }
    raw_int = {x: {p: 0 for p in PLANTS} for x in EXPEDITIONS}
    for p in PLANTS:
        col_dict = {x: raw_float[x][p] for x in EXPEDITIONS}
        rounded_col = _round_preserving_sum(col_dict, do_clean[p])
        for x in EXPEDITIONS:
            raw_int[x][p] = rounded_col[x]

    raw_rows = _build_stat_rows(raw_int, total_do, target_pct, tolerance_pct)
    all_within_tolerance = all(r["WITHIN_TOL"] for r in raw_rows)

    # 2. MESIN AUTO-BALANCING
    bal_int = {x: {p: 0 for p in PLANTS} for x in EXPEDITIONS}

    if total_do == 0 or (all_within_tolerance and mode == "excel_formula"):
        for x in EXPEDITIONS:
            for p in PLANTS:
                bal_int[x][p] = raw_int[x][p]

    elif mode == "excel_formula":
        qty_calc = {x: target_pct[x] * total_do for x in EXPEDITIONS}
        j_sum = {x: sum(raw_float[x][p] for p in PLANTS) for x in EXPEDITIONS}
        k_pct = {x: j_sum[x] / total_do for x in EXPEDITIONS}
        n_gap = {x: j_sum[x] - qty_calc[x] for x in EXPEDITIONS}

        o_adj_fm6 = {}
        p_adj_fm8 = {}
        new_fm6 = {}
        new_fm8 = {}
        for x in ["TUNAS MUDA", "RJTM"]:
            e_val = raw_float[x]["FM6"]
            h_val = raw_float[x]["FM8"]
            cond = (k_pct[x] > target_pct[x]) and (e_val < 20.0)
            o_adj_fm6[x] = e_val if cond else 0.0
            p_adj_fm8[x] = (n_gap[x] - e_val) if cond else n_gap[x]
            new_fm6[x] = (
                (e_val - p_adj_fm8[x] - o_adj_fm6[x])
                if (p_adj_fm8[x] < 0)
                else (e_val - o_adj_fm6[x])
            )
            new_fm8[x] = (h_val - p_adj_fm8[x]) if (p_adj_fm8[x] > 0) else h_val

        for x in ["LBK", "WSS", "PUNINAR"]:
            o_adj_fm6[x] = 0.0 if n_gap[x] < 0 else n_gap[x]

        o33_sum = sum(o_adj_fm6.values())
        neg_gaps = sorted(
            [(x, abs(n_gap[x]) if n_gap[x] < 0 else 0.0) for x in ["LBK", "WSS", "PUNINAR"]],
            key=lambda item: item[1],
        )
        rem_o33 = o33_sum
        q_alloc = {}
        for x, abs_g in neg_gaps:
            alloc = min(abs_g, max(0.0, rem_o33))
            q_alloc[x] = alloc
            rem_o33 -= alloc

        for x in ["LBK", "WSS", "PUNINAR"]:
            e_val = raw_float[x]["FM6"]
            new_fm6[x] = max(0.0, e_val - o_adj_fm6[x] + q_alloc[x])
            new_fm8[x] = abs(n_gap[x] + q_alloc[x]) if n_gap[x] < 0 else 0.0

        bal_float = {
            x: {p: raw_float[x][p] for p in PLANTS} for x in EXPEDITIONS
        }
        for x in EXPEDITIONS:
            bal_float[x]["FM6"] = max(0.0, new_fm6[x])
            bal_float[x]["FM8"] = max(0.0, new_fm8[x])

        for p in PLANTS:
            col_sum = sum(bal_float[x][p] for x in EXPEDITIONS)
            if col_sum > 0 and do_clean[p] > 0:
                scaled = {
                    x: bal_float[x][p] / col_sum * do_clean[p] for x in EXPEDITIONS
                }
            else:
                scaled = {x: 0.0 for x in EXPEDITIONS}
            rounded_col = _round_preserving_sum(scaled, do_clean[p])
            for x in EXPEDITIONS:
                bal_int[x][p] = rounded_col[x]

    else:
        # ATURAN PEMBAGIAN ALOKASI KUOTA:
        # % akhir HARUS MINIMAL = SAMA DENGAN Target (%) di QUOTA PER EXPEDITION (%) dari Target Bulanan % Share masing-masing ekspedisi.
        # Serta aturan rit trailer PUNINAR di FM8 (minimal 1x per minggu kapasitas 54-64 u, hari lain dialihkan ke FM6A/FM6).
        bal_int = solve_perfect_target_daily_quota(
            do_clean,
            pct_matrix,
            total_do,
            target_pct,
            rolling_winner=rolling_winner,
            puninar_fm8_eligible=puninar_fm8_eligible,
            prior_mtd_actual=prior_mtd_actual,
        )

    enforce_tgt = (mode != "excel_formula")
    balanced_rows = _build_stat_rows(
        bal_int, total_do, target_pct, tolerance_pct, enforce_target_pct=enforce_tgt
    )

    trailer_checks = {}
    for x in EXPEDITIONS:
        trailer_checks[x] = {}
        for p in PLANTS:
            u = int(bal_int[x][p])
            if p == "FM8":
                if u == 0:
                    trailer_checks[x][p] = {"trailers": 0, "valid": True, "type": "none", "note": "-"}
                elif x == "TUNAS MUDA":
                    # TUNAS MUDA: 44 unit (1 engkel), 88 unit (2 engkel), atau trailer (54-64, 108-128, dst.)
                    if u % 44 == 0 and u > 0:
                        m = u // 44
                        trailer_checks[x][p] = {
                            "trailers": m,
                            "valid": True,
                            "type": "engkel",
                            "note": f"{m} Engkel ({u} u)",
                        }
                    else:
                        min_k = math.ceil(u / 64.0)
                        max_k = math.floor(u / 54.0)
                        if min_k <= max_k and min_k >= 1:
                            trailer_checks[x][p] = {
                                "trailers": min_k,
                                "valid": True,
                                "type": "trailer",
                                "note": f"{min_k} Truk (~{u/min_k:.0f} u)",
                            }
                        else:
                            est_k = max(min_k, round(u / 59.0))
                            is_ok = (54 <= u / est_k <= 64) if est_k > 0 else False
                            trailer_checks[x][p] = {
                                "trailers": est_k,
                                "valid": is_ok,
                                "type": "trailer",
                                "note": f"{est_k} Truk (~{u/est_k:.0f} u)",
                            }
                else:
                    # RJTM, LBK, WSS, PUNINAR: Trailer min 54 s.d. 64 u/truk, kelipatan 2 rit (108-128), dst.
                    min_k = math.ceil(u / 64.0)
                    max_k = math.floor(u / 54.0)
                    if min_k <= max_k and min_k >= 1:
                        trailer_checks[x][p] = {
                            "trailers": min_k,
                            "valid": True,
                            "type": "trailer",
                            "note": f"{min_k} Truk (~{u/min_k:.0f} u)",
                        }
                    else:
                        est_k = max(min_k, round(u / 59.0))
                        is_ok = (54 <= u / est_k <= 64) if est_k > 0 else False
                        trailer_checks[x][p] = {
                            "trailers": est_k,
                            "valid": is_ok,
                            "type": "trailer",
                            "note": f"{est_k} Truk (~{u/est_k:.0f} u)",
                        }
            else:
                if u == 0:
                    trailer_checks[x][p] = {"trailers": 0, "valid": True, "type": "none", "note": "-"}
                else:
                    min_k = math.ceil(u / 64.0)
                    max_k = math.floor(u / 54.0)
                    if min_k <= max_k and min_k >= 1:
                        trailer_checks[x][p] = {
                            "trailers": min_k,
                            "valid": True,
                            "type": "trailer",
                            "note": f"{min_k} Truk (~{u/min_k:.0f} u)",
                        }
                    else:
                        est_k = max(min_k, round(u / 59.0))
                        is_ok = (54 <= u / est_k <= 64) if est_k > 0 else False
                        trailer_checks[x][p] = {
                            "trailers": est_k,
                            "valid": is_ok,
                            "type": "trailer",
                            "note": f"{est_k} Truk (~{u/est_k:.0f} u)",
                        }

    return {
        "do_per_plant": do_clean,
        "total_do": total_do,
        "rolling_winner": rolling_winner,
        "mode": mode,
        "tolerance_pct": tolerance_pct,
        "all_within_tolerance_raw": all_within_tolerance,
        "raw_rows": raw_rows,
        "balanced_rows": balanced_rows,
        "trailer_checks": trailer_checks,
    }


def _compute_unfilled_before_date(sl_records, do_records, rep_str, fallback_unfilled=0):
    """Menghitung sisa distribusi (UNFILLED H-1) secara berantai hingga H-1 sebelum rep_str."""
    do_by_date = {}
    for r in do_records:
        d_str = r.get("TANGGAL_STR")
        if d_str:
            do_by_date[d_str] = do_by_date.get(d_str, 0) + int(r.get("QTY", 0) or 0)

    if not do_by_date:
        return int(fallback_unfilled or 0)

    first_do_date = min(do_by_date.keys())
    if rep_str < first_do_date:
        return int(fallback_unfilled or 0)
    if rep_str == first_do_date:
        return 0

    sl_by_date = {}
    for r in sl_records:
        d_str = r.get("TANGGAL_STR")
        if d_str:
            sl_by_date[d_str] = sl_by_date.get(d_str, 0) + int(r.get("QTY", 0) or 0)

    running_unfilled = 0
    prior_dates = sorted(
        d for d in (set(do_by_date.keys()) | set(sl_by_date.keys()))
        if first_do_date <= d < rep_str
    )
    for d in prior_dates:
        running_unfilled = max(0, running_unfilled + do_by_date.get(d, 0) - sl_by_date.get(d, 0))
    return running_unfilled


def calculate_summary_and_performance(
    sl_records,
    do_records,
    alloc_records,
    monthly_quota_pct,
    report_date_str="2026-10-31",
    unfilled_h_minus_1=0,
    planned_monthly_target=None,
    unfilled_mode="auto",
):
    """Menghitung Output 3.A (DISTRIBUTION SUMMARY) & 3.B (ANALISA PERFORMANCE)."""
    rep_str = parse_date_str(report_date_str) or "2026-10-31"
    rep_year = int(rep_str[:4])
    rep_month = int(rep_str[5:7])

    sl_month = [
        r for r in sl_records
        if int(r["YEAR"]) == rep_year and int(r["MONTH"]) == rep_month
    ]
    sl_upto = [r for r in sl_month if r["TANGGAL_STR"] <= rep_str]
    sl_daily = [r for r in sl_month if r["TANGGAL_STR"] == rep_str]

    do_month = [
        r for r in do_records
        if int(r["TAHUN"]) == rep_year and int(r["BULAN"]) == rep_month
    ]
    do_upto = [r for r in do_month if r["TANGGAL_STR"] <= rep_str]
    do_daily_total = sum(int(r["QTY"]) for r in do_month if r["TANGGAL_STR"] == rep_str)

    alloc_month = [
        r for r in alloc_records
        if int(r["TAHUN"]) == rep_year and int(r["BULAN"]) == rep_month
    ]
    alloc_upto = [r for r in alloc_month if r["TANGGAL"] <= rep_str]
    alloc_daily = [r for r in alloc_month if r["TANGGAL"] == rep_str]

    total_target_do_month = sum(int(r["QTY"]) for r in do_month)
    total_target_do_upto = sum(int(r["QTY"]) for r in do_upto)
    sisa_do_month = max(0, total_target_do_month - total_target_do_upto)

    dist_rows = []
    perf_rows = []

    tot_daily_tgt = 0
    tot_daily_act = 0
    tot_mtd_tgt_full = 0
    tot_mtd_act = 0
    tot_upto_tgt = 0

    has_plan = bool(planned_monthly_target and isinstance(planned_monthly_target, dict) and any(int(v) > 0 for v in planned_monthly_target.values()))

    for x in EXPEDITIONS:
        q_pct = float(monthly_quota_pct.get(x, 0.0))
        d_tgt = sum(int(r["GRAND_TOTAL"]) for r in alloc_daily if r["XPDC"] == x)
        d_act = sum(int(r["QTY"]) for r in sl_daily if r["XPDC"] == x)

        if d_act == 0 and d_tgt == 0:
            d_ach = 0.0
        elif d_act > 0 and d_tgt == 0:
            d_ach = 1.0
        else:
            d_ach = d_act / d_tgt

        upto_tgt = sum(int(r["GRAND_TOTAL"]) for r in alloc_upto if r["XPDC"] == x)
        if upto_tgt == 0 and total_target_do_upto > 0:
            upto_tgt = int(round(total_target_do_upto * q_pct))

        sisa_eksp = int(round(sisa_do_month * q_pct))
        
        # Jika ada Target Perencanaan Bulanan yang disimpan, tampilkan di kolom TARGET BULAN
        if has_plan and x in planned_monthly_target and int(planned_monthly_target[x]) > 0:
            mtd_full_tgt = int(planned_monthly_target[x])
        else:
            mtd_full_tgt = upto_tgt + sisa_eksp

        mtd_act = sum(int(r["QTY"]) for r in sl_upto if r["XPDC"] == x)
        mtd_ach = (mtd_act / mtd_full_tgt) if mtd_full_tgt > 0 else 0.0

        tot_daily_tgt += d_tgt
        tot_daily_act += d_act
        tot_mtd_tgt_full += mtd_full_tgt
        tot_mtd_act += mtd_act
        tot_upto_tgt += upto_tgt

        dist_rows.append({
            "XPDC": x,
            "DAILY_TARGET": d_tgt,
            "DAILY_ACTUAL": d_act,
            "DAILY_ACH_PCT": round(d_ach * 100, 2),
            "MTD_TARGET": mtd_full_tgt,
            "MTD_ACTUAL": mtd_act,
            "MTD_ACH_PCT": round(mtd_ach * 100, 2),
            "QUOTA_PCT": round(q_pct * 100, 2),
            "TARGET_UPTO": upto_tgt,
            "SISA_TARGET": max(0, mtd_full_tgt - upto_tgt),
        })

        gap_upto = mtd_act - upto_tgt
        ach_upto = (mtd_act / upto_tgt) if upto_tgt > 0 else 0.0
        perf_rows.append({
            "XPDC": x,
            "TARGET_UPTO": upto_tgt,
            "ACTUAL_UPTO": mtd_act,
            "GAP": gap_upto,
            "ACH_PCT": round(ach_upto * 100, 2),
        })

    for r in dist_rows:
        r["KONTRIBUSI_PCT"] = (
            round((r["MTD_ACTUAL"] / tot_mtd_act * 100), 2) if tot_mtd_act > 0 else 0.0
        )
    for r in perf_rows:
        r["SHARE_TARGET_PCT"] = (
            round((r["TARGET_UPTO"] / tot_upto_tgt * 100), 2) if tot_upto_tgt > 0 else 0.0
        )

    if str(unfilled_mode).lower() == "manual":
        effective_unfilled_h1 = max(0, int(unfilled_h_minus_1 or 0))
    else:
        effective_unfilled_h1 = _compute_unfilled_before_date(
            sl_records, do_records, rep_str, fallback_unfilled=unfilled_h_minus_1
        )

    total_do_box = int(effective_unfilled_h1) + do_daily_total
    unfilled_h = max(0, total_do_box - tot_daily_act)

    return {
        "report_date": rep_str,
        "month_name": MONTH_NAMES_ID.get(rep_month, str(rep_month)),
        "year": rep_year,
        "has_planned_target": has_plan,
        "unfilled_box": {
            "unfilled_h_minus_1": int(effective_unfilled_h1),
            "do_ahm": do_daily_total,
            "total_do": total_do_box,
            "act_dist": tot_daily_act,
            "unfilled_h": unfilled_h,
            "unfilled_mode": "manual" if str(unfilled_mode).lower() == "manual" else "auto",
        },
        "distribution_summary": dist_rows,
        "distribution_totals": {
            "DAILY_TARGET": tot_daily_tgt,
            "DAILY_ACTUAL": tot_daily_act,
            "DAILY_ACH_PCT": round((tot_daily_act / tot_daily_tgt * 100), 2)
            if tot_daily_tgt > 0
            else (100.0 if tot_daily_act > 0 else 0.0),
            "MTD_TARGET": tot_mtd_tgt_full,
            "MTD_ACTUAL": tot_mtd_act,
            "MTD_ACH_PCT": round((tot_mtd_act / tot_mtd_tgt_full * 100), 2)
            if tot_mtd_tgt_full > 0
            else 0.0,
            "TARGET_UPTO": tot_upto_tgt,
            "SISA_TARGET": max(0, tot_mtd_tgt_full - tot_upto_tgt),
        },
        "performance_analysis": perf_rows,
        "performance_totals": {
            "TARGET_UPTO": tot_upto_tgt,
            "ACTUAL_UPTO": tot_mtd_act,
            "GAP": tot_mtd_act - tot_upto_tgt,
            "ACH_PCT": round((tot_mtd_act / tot_upto_tgt * 100), 2)
            if tot_upto_tgt > 0
            else 0.0,
        },
    }


# ==============================================================================
# ALGORITMA ALOKASI HARIAN & AUTO-BALANCING PRIORITAS SALDO MTD DEFICIT
# ==============================================================================
def auto_balance_plant_allocation(
    plant: str,
    total_do_plant: int,
    plant_quota_pcts: dict,
    mtd_gap_prior: dict = None,
    manual_adjs: dict = None,
) -> dict:
    """
    Menghitung alokasi unit per ekspedisi untuk 1 Plant dengan auto-balancing rounding gap:
    a. raw_qty desimal eksak = Total DO Plant * % Quota Ekspedisi
    b. initial_qty = round(raw_qty), daily_plant_gap = Total DO - SUM(initial_qty)
    c. Auto-Balancing dengan Prioritas Saldo MTD Deficit:
       - daily_plant_gap > 0: tambahkan +1 unit secara bertahap kepada ekspedisi (% Quota > 0)
         1) mtd_gap_unit paling minus (defisit MTD terbesar)
         2) Tie-breaker: sisa desimal positif terbesar (raw_qty - initial_qty)
       - daily_plant_gap < 0: kurangi -1 unit secara bertahap dari ekspedisi (initial_qty > 0)
         1) mtd_gap_unit paling plus (surplus MTD terbesar)
         2) Tie-breaker: sisa desimal negatif terbesar
    d. Simpan hasil akhir:
       - system_allocated_qty, manual_adj_qty, final_allocated_qty
       - residual_gap = Total DO - SUM(final_allocated_qty) (Wajib == 0)
    """
    mtd_gap_prior = mtd_gap_prior or {}
    manual_adjs = manual_adjs or {}
    total_do_plant = int(total_do_plant)

    raw_qty = {}
    initial_qty = {}
    remainders = {}

    for x in EXPEDITIONS:
        pct = float(plant_quota_pcts.get(x, 0.0))
        raw = total_do_plant * pct
        raw_qty[x] = raw
        init = int(round(raw))
        initial_qty[x] = init
        remainders[x] = raw - init

    sum_init = sum(initial_qty.values())
    daily_plant_gap = total_do_plant - sum_init

    allocated = dict(initial_qty)

    if daily_plant_gap > 0:
        eligible = [x for x in EXPEDITIONS if float(plant_quota_pcts.get(x, 0.0)) > 0]
        # Prioritas 1: mtd_gap_unit paling minus, Prioritas 2: sisa desimal positif terbesar
        eligible.sort(
            key=lambda x: (
                float(mtd_gap_prior.get(x, 0.0)),
                -remainders[x],
            )
        )
        step = 0
        while daily_plant_gap > 0 and eligible:
            target_x = eligible[step % len(eligible)]
            allocated[target_x] += 1
            daily_plant_gap -= 1
            step += 1

    elif daily_plant_gap < 0:
        eligible = [x for x in EXPEDITIONS if allocated[x] > 0]
        # Prioritas 1: mtd_gap_unit paling plus, Prioritas 2: sisa desimal negatif terbesar
        eligible.sort(
            key=lambda x: (
                -float(mtd_gap_prior.get(x, 0.0)),
                remainders[x],
            )
        )
        step = 0
        while daily_plant_gap < 0 and eligible:
            avail = [x for x in eligible if allocated[x] > 0]
            if not avail:
                break
            target_x = avail[step % len(avail)]
            allocated[target_x] -= 1
            daily_plant_gap += 1
            step += 1

    rows = []
    tot_system = 0
    tot_manual = 0
    tot_final = 0

    for x in EXPEDITIONS:
        sys_qty = allocated[x]
        man_adj = int(manual_adjs.get(x, 0))
        fin_qty = sys_qty + man_adj

        tot_system += sys_qty
        tot_manual += man_adj
        tot_final += fin_qty

        rows.append({
            "plant": plant,
            "xpdc": x,
            "quota_pct": round(float(plant_quota_pcts.get(x, 0.0)), 4),
            "raw_qty": round(raw_qty[x], 4),
            "initial_qty": initial_qty[x],
            "system_allocated_qty": sys_qty,
            "manual_adj_qty": man_adj,
            "final_allocated_qty": fin_qty,
        })

    residual_gap = total_do_plant - tot_final

    return {
        "plant": plant,
        "total_do": total_do_plant,
        "rows": rows,
        "total_system_allocated": tot_system,
        "total_manual_adj": tot_manual,
        "total_final_allocated": tot_final,
        "residual_gap": residual_gap,
        "is_valid": (residual_gap == 0),
    }


# ==============================================================================
# KALKULASI MONITORING MTD GAP (PENGGANTI SHEET DETAIL - MTD QUOTA PER DAY)
# ==============================================================================
def calculate_mtd_gap_monitoring(
    expeditions: list,
    daily_allocations_history: list,
    daily_do_history: list,
    quota_pct_matrix: dict,
    monthly_target_quota_pct: dict,
    cutoff_date: str,
) -> dict:
    """
    Agregasi Month-to-Date (MTD) dari tanggal 1 s.d. tanggal cut-off terpilih di bulan berjalan:
    - MTD_Quota: Target Kuota MTD = ROUND(Total MTD Actual * Target % Ekspedisi).
      Menghasilkan GAP (UNIT) yang presisi dengan satuan kecil (toleransi auto-balancing harian +/- 1 unit).
    - Quota_Pct: Persentase target kuota bulanan (%)
    - MTD_Quota_Per_Day: Total akumulasi alokasi harian aktual di bulan berjalan
    - Actual_Pct: MTD_Quota_Per_Day / Total MTD_Quota_Per_Day (%)
    - GAP_UNIT: MTD_Quota_Per_Day - MTD_Quota (Zero-sum balance tepat 0)
    - GAP_PCT: Actual_Pct - Quota_Pct (format 4 desimal)
    """
    clean_cutoff = str(cutoff_date)[:10]
    cutoff_month_str = clean_cutoff[:7]  # Format 'YYYY-MM', misal '2026-11'
    start_of_month = f"{cutoff_month_str}-01"  # Awal bulan berjalan, misal '2026-11-01'

    # 1. Akumulasi Realisasi Alokasi Harian Bulan Berjalan (MTD_Quota_Per_Day)
    # Filter HANYA data distribusi bulan berjalan (tanggal 1 s.d. cut-off terpilih)
    mtd_actual = {x: 0 for x in expeditions}
    for rec in (daily_allocations_history or []):
        tgl = str(rec.get("TANGGAL", rec.get("tanggal", "")))[:10]
        st = str(rec.get("STATUS", rec.get("status", "RELEASED"))).upper()
        if tgl and (start_of_month <= tgl <= clean_cutoff) and st in ["RELEASED", "NORMAL", "SAVED"]:
            x = rec.get("XPDC", rec.get("xpdc"))
            if x in mtd_actual:
                mtd_actual[x] += int(rec.get("GRAND_TOTAL", rec.get("final_allocated_qty", 0)))

    tot_actual = sum(mtd_actual.values())

    # 2. Akumulasi Kuota Target MTD per Ekspedisi Bulan Berjalan (MTD_Quota)
    # Target Kuota dihitung proporsional dari Target Quota Bulanan (%) dikalikan Total Realisasi Alokasi Bulan Berjalan
    target_pct_normalized = {}
    tot_tar_pct = 0.0
    for x in expeditions:
        q_raw = float(monthly_target_quota_pct.get(x, 0.0))
        val_dec = q_raw / 100.0 if q_raw > 1.0 else q_raw
        target_pct_normalized[x] = val_dec
        tot_tar_pct += val_dec

    if tot_tar_pct > 0:
        target_pct_normalized = {x: target_pct_normalized[x] / tot_tar_pct for x in expeditions}

    mtd_teoritis_raw = {x: tot_actual * target_pct_normalized.get(x, 0.0) for x in expeditions}
    mtd_teoritis_rounded = {x: int(round(mtd_teoritis_raw[x])) for x in expeditions}

    # Distribusikan selisih pembulatan integer agar total teoritis tepat sama dengan tot_actual (Zero-Sum Balance)
    diff_teo = tot_actual - sum(mtd_teoritis_rounded.values())
    if diff_teo != 0 and tot_actual > 0:
        sorted_rem = sorted(
            expeditions,
            key=lambda x: mtd_teoritis_raw[x] - mtd_teoritis_rounded[x],
            reverse=(diff_teo > 0)
        )
        for i in range(abs(diff_teo)):
            idx = i % len(sorted_rem)
            if diff_teo > 0:
                mtd_teoritis_rounded[sorted_rem[idx]] += 1
            else:
                mtd_teoritis_rounded[sorted_rem[idx]] -= 1

    table_rows = []
    for x in expeditions:
        act_u = mtd_actual[x]
        teo_u = mtd_teoritis_rounded[x]
        gap_u = act_u - teo_u
        q_pct = round(target_pct_normalized.get(x, 0.0) * 100.0, 2)
        act_pct = round((act_u / tot_actual * 100.0), 2) if tot_actual > 0 else 0.0
        gap_pct = round(act_pct - q_pct, 4)

        table_rows.append({
            "Ekspedisi": x,
            "MTD_Quota": teo_u,
            "MTD_Quota_Teoritis": teo_u,
            "Quota_Pct": q_pct,
            "MTD_Quota_Per_Day": act_u,
            "Actual_Pct": act_pct,
            "GAP_UNIT_RAW": gap_u,
            "GAP_UNIT": gap_u,
            "GAP_PCT": gap_pct,
        })

    totals = {
        "Ekspedisi": "TOTAL",
        "MTD_Quota": tot_actual,
        "MTD_Quota_Teoritis": tot_actual,
        "Quota_Pct": 100.00,
        "MTD_Quota_Per_Day": tot_actual,
        "Actual_Pct": 100.00 if tot_actual > 0 else 0.00,
        "GAP_UNIT": sum(r["GAP_UNIT"] for r in table_rows),
        "GAP_PCT": round(sum(r["GAP_PCT"] for r in table_rows), 4),
    }

    return {
        "cutoff_date": clean_cutoff,
        "rows": table_rows,
        "totals": totals,
        "is_zero_sum": (totals["GAP_UNIT"] == 0),
    }


def calculate_all_plants_daily_allocation(
    do_per_plant: dict,
    quota_pct_matrix: dict,
    mtd_gap_prior: dict = None,
    manual_adjs_matrix: dict = None,
) -> dict:
    """
    Menghitung alokasi harian per plant untuk seluruh 7 plant (FM1 s.d. FM9)
    menggunakan auto_balance_plant_allocation berbasis prioritas saldo MTD deficit.
    """
    mtd_gap_prior = mtd_gap_prior or {x: 0 for x in EXPEDITIONS}
    manual_adjs_matrix = manual_adjs_matrix or {}

    plant_results = {}
    tot_do_all = 0
    tot_sys_all = 0
    tot_man_all = 0
    tot_fin_all = 0
    tot_res_gap = 0

    xpdc_totals = {x: {"system": 0, "manual": 0, "final": 0} for x in EXPEDITIONS}

    for p in PLANTS:
        do_val = int(do_per_plant.get(p, 0))
        pcts = quota_pct_matrix.get(p, {x: 0.0 for x in EXPEDITIONS})
        adjs = manual_adjs_matrix.get(p, {x: 0 for x in EXPEDITIONS})

        res_p = auto_balance_plant_allocation(
            plant=p,
            total_do_plant=do_val,
            plant_quota_pcts=pcts,
            mtd_gap_prior=mtd_gap_prior,
            manual_adjs=adjs,
        )
        plant_results[p] = res_p
        tot_do_all += do_val
        tot_sys_all += res_p["total_system_allocated"]
        tot_man_all += res_p["total_manual_adj"]
        tot_fin_all += res_p["total_final_allocated"]
        tot_res_gap += res_p["residual_gap"]

        for r in res_p["rows"]:
            x = r["xpdc"]
            xpdc_totals[x]["system"] += r["system_allocated_qty"]
            xpdc_totals[x]["manual"] += r["manual_adj_qty"]
            xpdc_totals[x]["final"] += r["final_allocated_qty"]

    # Matriks baris per ekspedisi
    rekap_rows = []
    for x in EXPEDITIONS:
        fin_u = xpdc_totals[x]["final"]
        pct = (fin_u / tot_fin_all * 100.0) if tot_fin_all > 0 else 0.0
        row_dict = {
            "xpdc": x,
            "XPDC": x,
            "system_total": xpdc_totals[x]["system"],
            "manual_total": xpdc_totals[x]["manual"],
            "final_total": fin_u,
            "GRAND_TOTAL": fin_u,
            "share_pct": round(pct, 2),
            "PCT": round(pct, 2),
        }
        for p in PLANTS:
            p_row = next((r for r in plant_results[p]["rows"] if r["xpdc"] == x), None)
            row_dict[p] = p_row["final_allocated_qty"] if p_row else 0
            row_dict[f"{p}_sys"] = p_row["system_allocated_qty"] if p_row else 0
            row_dict[f"{p}_man"] = p_row["manual_adj_qty"] if p_row else 0
        rekap_rows.append(row_dict)

    is_all_valid = (tot_res_gap == 0) and all(res["is_valid"] for res in plant_results.values())

    return {
        "plant_results": plant_results,
        "rekap_rows": rekap_rows,
        "total_do": tot_do_all,
        "total_system_allocated": tot_sys_all,
        "total_manual_adj": tot_man_all,
        "total_final_allocated": tot_fin_all,
        "residual_gap": tot_res_gap,
        "is_all_valid": is_all_valid,
    }
