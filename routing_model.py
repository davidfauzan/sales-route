"""
routing_model.py
Membaca workbook "Salesman routing" LANGSUNG dari Excel dan menghitung
omset per peran (SE, SMIX, HOA, SPV) per regional.

Tidak ada angka yang ditulis di sini. Semua diambil dari sheet saat dibuka.
Pembacaan memakai LABEL di sheet (mis. "CALL PLAN", "DISTI", "REGIONALS"),
bukan alamat sel, jadi kalau baris/kolom bergeser sedikit tetap terbaca.
"""
from __future__ import annotations

import datetime as dt
import io
from collections import Counter

import openpyxl

TYPES = ["A1", "A2", "B1", "B2", "C1", "C2", "C3"]
SHEETS = {"low": "low value", "high": "high value"}   # potongan nama sheet
NOT_ROLE = {"SE/MIX", "SE/SMIX", "SE", "SMIX", "SE+SMIX"}  # ditangani rute harian


class ModelError(Exception):
    """Dipakai untuk pesan error yang ramah (label tidak ketemu, dsb)."""


# ------------------------------------------------------------------ helpers
def to_minutes(v) -> float:
    """Durasi di sheet tersimpan aneh (ada sisa '10 hari'), jadi ambil jam:menit saja."""
    if v is None:
        return 0.0
    if isinstance(v, (dt.datetime, dt.time)):
        return round(v.hour * 60 + v.minute + v.second / 60, 4)
    if isinstance(v, dt.timedelta):
        return round((v.total_seconds() / 60) % 1440, 4)
    if isinstance(v, (int, float)):
        return round((v % 1) * 1440, 4)
    return 0.0


def _s(v) -> str:
    return str(v).strip() if v is not None else ""


def _num(v) -> float:
    return float(v) if isinstance(v, (int, float)) else 0.0


def _find_row(ws, col, text, start=1, exact=True):
    t = text.upper()
    for r in range(start, ws.max_row + 1):
        c = _s(ws.cell(r, col).value).upper()
        if (c == t) if exact else c.startswith(t):
            return r
    return None


def _need(r, label, sheet):
    if r is None:
        raise ModelError(f"Label '{label}' tidak ditemukan di sheet '{sheet}'. "
                         "Apakah ada baris/kolom yang dihapus atau diganti namanya?")
    return r


# ------------------------------------------------------------------ parsing
def _parse_sheet(ws) -> dict:
    name = ws.title
    G, E, F, H, I, K, L = 7, 5, 6, 8, 9, 11, 12

    # 1) tabel referensi tipe outlet
    hdr = _need(_find_row(ws, G, "TYPE OUTLET"), "TYPE OUTLET", name)
    otypes = {}
    r = hdr + 1
    while _s(ws.cell(r, G).value).upper() in TYPES:
        t = _s(ws.cell(r, G).value).upper()
        otypes[t] = dict(
            group=_s(ws.cell(r, 1).value),
            kategori=_s(ws.cell(r, 2).value),
            omset_min=_num(ws.cell(r, E).value),
            dwell=to_minutes(ws.cell(r, F).value),
            ipt=_num(ws.cell(r, H).value),
            focus=_s(ws.cell(r, I).value),
        )
        r += 1
    if not otypes:
        raise ModelError(f"Tabel tipe outlet kosong di sheet '{name}'.")

    # 2) call plan (rute harian)
    cp = _need(_find_row(ws, 1, "CALL PLAN"), "CALL PLAN", name)
    route, lunch, start_clock, end_clock = [], 0.0, None, None
    for r in range(cp + 1, ws.max_row + 1):
        a = _s(ws.cell(r, 1).value)
        if a.upper().startswith("OUTLET"):
            if start_clock is None:
                start_clock = to_minutes(ws.cell(r, 5).value)
            end_clock = to_minutes(ws.cell(r, 6).value)
            route.append(dict(
                type=_s(ws.cell(r, 2).value).upper(),
                dwell=to_minutes(ws.cell(r, 3).value),
                travel=to_minutes(ws.cell(r, 4).value),
                se=_num(ws.cell(r, H).value),
                smix=_num(ws.cell(r, I).value),
            ))
        elif a.upper().startswith("LUNCH"):
            lunch = to_minutes(ws.cell(r, 4).value)
    if not route:
        raise ModelError(f"Rute (baris 'Outlet n') kosong di sheet '{name}'.")
    route_total = sum(x["dwell"] + x["travel"] for x in route)
    budget = (end_clock - start_clock - lunch) if (end_clock is not None and end_clock > start_clock) else route_total
    if abs(budget - route_total) > 1:      # jaga-jaga kalau jam di sheet tidak konsisten
        budget = route_total

    # 3) regional: nama, distributor, rasio SE/SMIX per distributor
    regions = []
    c = 13
    while _s(ws.cell(1, c).value) and not _s(ws.cell(1, c).value).upper().startswith("TOTAL"):
        regions.append(_s(ws.cell(1, c).value))
        c += 1
    n = len(regions)
    if n == 0:
        raise ModelError(f"Nama regional (baris 1, kolom M dst) tidak ketemu di '{name}'.")
    rowvals = lambda r: [_num(ws.cell(r, 13 + i).value) for i in range(n)]
    disti = rowvals(_need(_find_row(ws, L, "DISTI"), "DISTI", name))
    smix_per = rowvals(_need(_find_row(ws, L, "SMIX"), "SMIX", name))
    se_per = rowvals(_need(_find_row(ws, L, "SE"), "SE", name))

    # 4) outlet A/B per distributor + siapa yang meng-cover
    q = _need(_find_row(ws, K, "Q Outlet"), "Q Outlet", name)
    cover = {}
    r = q + 1
    while _s(ws.cell(r, K).value).upper() in TYPES:
        cover[_s(ws.cell(r, K).value).upper()] = dict(
            by=_s(ws.cell(r, L).value), per_disti=rowvals(r))
        r += 1

    # 5) hari kerja, UMR
    hk = _need(_find_row(ws, L, "x HARI KERJA", exact=False), "x HARI KERJA", name)
    days = rowvals(hk)
    umr = None
    u = _find_row(ws, G, "SUPPORT UMR")
    if u:
        umr = _num(ws.cell(u, H).value) or None

    # 6) angka milik Excel sendiri (untuk dicocokkan)
    excel = {}
    rg = _find_row(ws, L, "REGIONALS", start=hk)
    if rg:
        r = rg + 1
        while r <= ws.max_row:
            lab = _s(ws.cell(r, L).value)
            if lab:
                excel[lab] = rowvals(r)
            if lab.upper() == "YEARLY":
                break
            r += 1

    return dict(
        name=name, otypes=otypes, route=route, lunch=lunch,
        start_clock=start_clock or 480.0, budget=budget,
        regions=regions, disti=disti, smix_per=smix_per, se_per=se_per,
        cover=cover, days=days, umr=umr, excel=excel,
    )


def load_model(source) -> dict:
    """source: path (str/Path) atau bytes dari file xlsx."""
    if isinstance(source, (bytes, bytearray)):
        source = io.BytesIO(source)
    wb = openpyxl.load_workbook(source, data_only=True)
    out = {}
    for key, frag in SHEETS.items():
        ws = next((s for s in wb.worksheets if frag in s.title.lower()
                   and "routing" in s.title.lower()), None)
        if ws is None:
            raise ModelError(f"Sheet routing '{frag}' tidak ditemukan. "
                             f"Sheet yang ada: {', '.join(s.title for s in wb.worksheets)}")
        out[key] = _parse_sheet(ws)
    return out


# ------------------------------------------------------------------ hitung
def route_summary(sc: dict) -> dict:
    """Ringkasan rute dari Excel: jumlah per tipe, omset per hari, menit."""
    cnt = Counter(x["type"] for x in sc["route"])
    se = sum(x["se"] for x in sc["route"])
    smix = sum(x["smix"] for x in sc["route"])
    minutes = sum(x["dwell"] + x["travel"] for x in sc["route"])
    travel = sum(x["travel"] for x in sc["route"])
    n = len(sc["route"])
    return dict(counts=dict(cnt), se_day=se, smix_day=smix, minutes=minutes,
                n=n, avg_travel=travel / n if n else 0.0,
                smix_ratio=(smix / se if se else 0.0))


def custom_route(sc: dict, counts: dict, travel: float, smix_ratio: float) -> dict:
    """Rute buatan: counts = {tipe: jumlah}. Omset = jumlah x omset minimal tipe itu."""
    rows, minutes, se = [], 0.0, 0.0
    for t, k in counts.items():
        if k <= 0 or t not in sc["otypes"]:
            continue
        o = sc["otypes"][t]
        m = k * (o["dwell"] + travel)
        v = k * o["omset_min"]
        rows.append(dict(type=t, n=k, minutes=m, omset=v,
                         per_min=(o["omset_min"] / (o["dwell"] + travel)) if (o["dwell"] + travel) else 0))
        minutes += m
        se += v
    n = sum(k for k in counts.values() if k > 0)
    return dict(rows=rows, minutes=minutes, se_day=se, smix_day=se * smix_ratio, n=n)


def default_travel(sc: dict, counts: dict) -> float:
    """Waktu tempuh rata-rata yang membuat rute Excel pas (dibulatkan ke bawah 0,1)."""
    n = sum(counts.values())
    dwell = sum(counts[t] * sc["otypes"][t]["dwell"] for t in counts if t in sc["otypes"])
    if n == 0:
        return 8.0
    t = (sc["budget"] - dwell) / n
    return max(0.0, int(t * 10) / 10)


def compute(sc: dict, se_day: float, smix_day: float, disti=None, days=None, ec: float = 1.0) -> dict:
    """
    Rantai perkalian (sama dengan sheet):
      SE   = distributor x SE/distributor   x omset SE/hari   x hari kerja
      SMIX = distributor x SMIX/distributor x omset SMIX/hari x hari kerja
      HOA/SPV = distributor x jumlah outlet A/B per distributor x omset minimal tipe (per BULAN)
    ec = persentase kunjungan yang jadi transaksi, hanya untuk SE dan SMIX.
    """
    regions = sc["regions"]
    disti = disti if disti is not None else sc["disti"]
    days = days if days is not None else sc["days"]
    if not isinstance(days, (list, tuple)):
        days = [days] * len(regions)

    role_labels = []
    for t in TYPES:
        if t in sc["cover"]:
            lab = sc["cover"][t]["by"]
            if lab.upper().replace(" ", "") not in NOT_ROLE and lab not in role_labels:
                role_labels.append(lab)

    per_region = []
    for i, reg in enumerate(regions):
        roles = {
            "SE": disti[i] * sc["se_per"][i] * se_day * days[i] * ec,
            "SMIX": disti[i] * sc["smix_per"][i] * smix_day * days[i] * ec,
        }
        for lab in role_labels:
            roles[lab] = 0.0
        for t, cv in sc["cover"].items():
            lab = cv["by"]
            if lab in roles and lab not in ("SE", "SMIX"):
                roles[lab] += disti[i] * cv["per_disti"][i] * sc["otypes"][t]["omset_min"]
        monthly = sum(roles.values())
        per_region.append(dict(region=reg, roles=roles, monthly=monthly, yearly=monthly * 12))
    return dict(regions=per_region, roles=["SE", "SMIX"] + role_labels,
                monthly=sum(r["monthly"] for r in per_region),
                yearly=sum(r["yearly"] for r in per_region))


def baseline(sc: dict) -> dict:
    """Hitungan dengan angka persis dari Excel (tanpa slider)."""
    s = route_summary(sc)
    return compute(sc, s["se_day"], s["smix_day"])


def excel_monthly(sc: dict):
    """Total MONTHLY per regional menurut Excel itu sendiri (nilai tersimpan)."""
    return sc["excel"].get("MONTHLY")


def check_against_excel(sc: dict) -> dict:
    mine = [r["monthly"] for r in baseline(sc)["regions"]]
    ex = excel_monthly(sc)
    if not ex:
        return dict(ok=None, max_diff=None, detail="Baris MONTHLY tidak ditemukan di Excel.")
    diff = max(abs(a - b) for a, b in zip(mine, ex))
    return dict(ok=diff < 1, max_diff=diff, detail="")
