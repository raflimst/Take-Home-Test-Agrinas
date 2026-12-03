from __future__ import annotations
import argparse
import sys
import time
from contextlib import contextmanager
from pathlib import Path
import numpy as np
import pandas as pd
from scipy import stats

R_BUMI = 6371.0088          
BLOK = 512                  
BANDS = [0, 10, 20, 30, 40, 60, 100, np.inf]
ALPHA = 0.01                
BIN_KM = 5                  
KATA_JARAK = ("jarak", "jauh", "transport")
LABEL_KELOMPOK = {1: "1. Perempuan menikah", 2: "2. Laki-laki menikah",
                  3: "3. Perempuan belum menikah", 4: "4. Laki-laki belum menikah"}
GALAT_LOKASI = {"koordinat": "tepat", "desa": "±1,4 km", "kecamatan": "±4 km",
                "kabupaten": "±15 km (P90 22 km)"}

ALASAN = {1: "Tidak ada koperasi butuh_manajer dalam radius",
          2: "Semua koperasi dalam radius sudah terisi kandidat berprioritas lebih tinggi",
          3: "Seluruh koperasi butuh_manajer di provinsi sudah terisi",
          4: "Provinsi tidak punya koperasi butuh_manajer",
          5: "Provinsi tidak pasti (nama kabupaten ada di lebih dari satu provinsi)",
          6: "Lokasi kandidat tidak diketahui"}

TANPA_PROV = "Tanpa provinsi (ambigu / tak diketahui)"
WAKTU: dict[str, float] = {}


def arr(s):
    """Series -> ndarray object (aman untuk dtype string pandas baru)."""
    return s.to_numpy(dtype=object)


@contextmanager
def tahap(nama):
    t = time.perf_counter()
    yield
    WAKTU[nama] = time.perf_counter() - t


# Geometri
def xyz(lat, lon):
    la, lo = np.radians(np.asarray(lat, float)), np.radians(np.asarray(lon, float))
    return np.column_stack([np.cos(la) * np.cos(lo), np.cos(la) * np.sin(lo), np.sin(la)])


def haversine_km(la1, lo1, la2, lo2):
    p = np.pi / 180.0
    a = (np.sin((la2 - la1) * p / 2) ** 2
         + np.cos(la1 * p) * np.cos(la2 * p) * np.sin((lo2 - lo1) * p / 2) ** 2)
    return 2 * R_BUMI * np.arcsin(np.sqrt(a))


def km_ke_dot(km):
    if not np.isfinite(km):
        return -2.0
    c = 2 * np.sin(km / (2 * R_BUMI))
    return 1 - c * c / 2


def dot_ke_km(v):
    c = np.sqrt(np.clip(2 - 2 * np.asarray(v, float), 0, 4))
    return 2 * R_BUMI * np.arcsin(np.clip(c / 2, 0, 1))


# Batas jarak dari riwayat penempatan
def km_peluang_keluar(t, e, at=1.0):
    """Kaplan-Meier: peluang keluar sampai waktu `at` tahun (aktif = tersensor)."""
    if len(t) == 0:
        return np.nan
    o = np.argsort(t)
    t, e = t[o], e[o]
    ev = t[(e == 1) & (t <= at)]
    if len(ev) == 0:
        return 0.0
    ut, cnt = np.unique(ev, return_counts=True)
    berisiko = len(t) - np.searchsorted(t, ut, side="left")
    return 1 - float(np.prod(1 - cnt / berisiko))


def _fit_titik_ubah(d, e, t, dmax=100, grid=np.arange(10, 60.5, 0.5)):
    """Laju keluar = l0 (d<tau); l0 + delta + beta (d-tau) (d>=tau). tau dipilih
    dengan kuadrat terkecil berbobot atas bin 1 km."""
    m = d < dmax
    b = np.floor(d[m]).astype(int)
    E = np.bincount(b, e[m], minlength=int(dmax))
    T = np.bincount(b, t[m], minlength=int(dmax))
    x = np.arange(int(dmax)) + 0.5
    ok = T > 0
    r = np.where(ok, E / np.maximum(T, 1e-9), 0.0)
    w = np.sqrt(T)
    terbaik = (np.nan, np.inf)
    for tau in grid:
        ind = (x >= tau).astype(float)
        X = np.column_stack([np.ones_like(x), ind, ind * (x - tau)])
        beta, *_ = np.linalg.lstsq(X[ok] * w[ok, None], r[ok] * w[ok], rcond=None)
        sse = float((((r - X @ beta) * w)[ok] ** 2).sum())
        if sse < terbaik[1]:
            terbaik = (float(tau), sse)
    return terbaik[0]


def analisis_batas_jarak(path_riwayat, wilayah, kop_semua, asof=None, boot=300, seed=42):
    riw = pd.read_csv(path_riwayat)
    n_awal = len(riw)
    for c in ("tanggal_mulai", "tanggal_keluar"):
        riw[c] = pd.to_datetime(riw[c], errors="coerce")
    n_dup = int(riw.duplicated().sum())
    riw = riw.drop_duplicates()
    n_dup_id = int(riw.manajer_id.duplicated().sum())
    riw = riw.drop_duplicates("manajer_id")
    if asof is None:
        asof = max(riw.tanggal_mulai.max(), riw.tanggal_keluar.max())
    asof = pd.Timestamp(asof)
    neg = riw.tanggal_keluar < riw.tanggal_mulai
    n_neg = int(neg.sum())
    riw = riw[~neg].copy()

    desa = wilayah[wilayah.level == "desa"].set_index("kode_wilayah")
    kop = kop_semua.set_index("koperasi_id")
    riw["d"] = haversine_km(riw.kode_desa_domisili.map(desa.lat_tengah).astype(float),
                            riw.kode_desa_domisili.map(desa.lon_tengah).astype(float),
                            riw.koperasi_id.map(kop.latitude).astype(float),
                            riw.koperasi_id.map(kop.longitude).astype(float))
    n_tanpa_jarak = int(riw.d.isna().sum())
    riw = riw[riw.d.notna()].copy()

    riw["e"] = riw.tanggal_keluar.notna().astype(int)
    riw["t"] = ((riw.tanggal_keluar.fillna(asof) - riw.tanggal_mulai).dt.days / 365.25).clip(lower=1 / 365.25)
    al = riw.alasan_keluar.fillna("").str.lower()
    riw["e_jarak"] = al.apply(lambda s: any(k in s for k in KATA_JARAK)).astype(int)
    d, e, t = riw.d.values, riw.e.values, riw.t.values

    
    baris = []
    for lo, hi in zip(BANDS[:-1], BANDS[1:]):
        m = (d >= lo) & (d < hi)
        baris.append(dict(
            label=(f"{lo:g}–{hi:g}" if np.isfinite(hi) else f"{lo:g} ke atas"), lo=lo, hi=hi,
            n=int(m.sum()), aktif=int((e[m] == 0).sum()), keluar=int(e[m].sum()),
            keluar_jarak=int(riw.e_jarak.values[m].sum()), tahun_orang=float(t[m].sum()),
            km12=km_peluang_keluar(t[m], e[m])))
    pita = pd.DataFrame(baris)
    pita["haz"] = pita.keluar / pita.tahun_orang

    
    rows = []
    for lo in range(10, 100, BIN_KM):
        b = d < lo
        w = (d >= lo) & (d < lo + BIN_KM)
        Eb, Tb, Ew, Tw = e[b].sum(), t[b].sum(), e[w].sum(), t[w].sum()
        if Tw <= 0 or Ew + Eb == 0:
            continue
        p = stats.binomtest(int(Ew), int(Ew + Eb), Tw / (Tw + Tb), alternative="greater").pvalue
        rows.append(dict(lo=lo, hi=lo + BIN_KM, haz_dasar=Eb / Tb, haz_bin=Ew / Tw, keluar=int(Ew),
                         harapan=float(Tw * Eb / Tb), p=float(p)))
    scan = pd.DataFrame(rows)
    scan["nyata"] = scan.p < ALPHA
    cap = None
    nyata = scan.nyata.values
    for i in range(len(scan) - 2):
        if nyata[i] and nyata[i + 1] and nyata[i + 2]:
            cap = float(scan.lo.iloc[i])
            break

    
    rng = np.random.default_rng(seed)
    taus = []
    for _ in range(boot):
        ix = rng.integers(0, len(d), len(d))
        taus.append(_fit_titik_ubah(d[ix], e[ix], t[ix]))
    taus = np.array(taus)
    knee = dict(median=float(np.median(taus)), q1=float(np.percentile(taus, 25)),
                q3=float(np.percentile(taus, 75)), p2_5=float(np.percentile(taus, 2.5)),
                p97_5=float(np.percentile(taus, 97.5)), B=boot)

    jarak_min = float(riw.d[riw.e_jarak == 1].min()) if riw.e_jarak.sum() else np.nan
    info = dict(n_awal=n_awal, n_dup=n_dup, n_dup_id=n_dup_id, n_neg=n_neg, n_tanpa_jarak=n_tanpa_jarak,
                n_pakai=len(riw), n_aktif=int((e == 0).sum()), n_keluar=int(e.sum()),
                asof=asof, jarak_min_alasan_jarak=jarak_min, tahun_orang=float(t.sum()))
    return dict(pita=pita, scan=scan, cap=cap, knee=knee, info=info)


def laju_per_jarak(d_km, pita):
    """Laju keluar per tahun (empiris per pita jarak) untuk perkiraan dampak batas."""
    idx = np.digitize(d_km, BANDS[1:-1])
    return pita.haz.values[idx]


# Muat data
KOLOM_KANDIDAT = ["id_kandidat", "jenis_kelamin", "status_pernikahan", "skor_kognitif", "kode_provinsi",
                  "lokasi_level", "lokasi_lat", "lokasi_lon", "kode_kab_alternatif"]


def muat_kandidat(path):
    p = Path(path)
    if p.suffix.lower() == ".csv":
        df = pd.read_csv(p, dtype={"kode_provinsi": str, "kode_kab_alternatif": str})
    else:
        xl = pd.ExcelFile(p)
        nama = "Kandidat Bersih" if "Kandidat Bersih" in xl.sheet_names else xl.sheet_names[0]
        df = xl.parse(nama, usecols=KOLOM_KANDIDAT, dtype={"kode_provinsi": str, "kode_kab_alternatif": str})
    hilang = [c for c in KOLOM_KANDIDAT if c not in df.columns]
    if hilang:
        sys.exit(f"Kolom wajib tidak ada di file kandidat: {hilang}")
    df = df[KOLOM_KANDIDAT].copy()
    if df.id_kandidat.isna().any() or df.id_kandidat.duplicated().any():
        sys.exit("id_kandidat harus terisi dan unik (jalankan pembersihan lebih dulu).")
    df["kode_provinsi"] = df.kode_provinsi.str.strip()
    return df.reset_index(drop=True)


def muat_koperasi(path):
    k = pd.read_csv(path, dtype={"kode_desa": str})
    if k.koperasi_id.duplicated().any():
        sys.exit("koperasi_id tidak unik.")
    k["prov"] = k.kode_desa.str[:2]
    return k


# Prioritas
def hitung_kelompok(df, cerai_mati="menikah"):
    jk = arr(df.jenis_kelamin)
    st = arr(df.status_pernikahan)
    menikah = (st == "Menikah") | ((st == "Cerai Mati") & (cerai_mati == "menikah"))
    perempuan = jk == "P"
    kel = np.where(perempuan & menikah, 1, np.where(~perempuan & menikah, 2, np.where(perempuan, 3, 4)))
    return kel.astype(np.int8)


def urutan_prioritas(df, kel):
    """Indeks baris dalam urutan prioritas: kelompok, skor desc (kosong terakhir), id."""
    skor_key = np.where(df.skor_kognitif.isna().values, np.inf, -df.skor_kognitif.fillna(0).values)
    id_rank = df.id_kandidat.rank(method="first").values
    return np.lexsort((id_rank, skor_key, kel))


# Inti: penempatan greedy per provinsi
def tempatkan_provinsi(q_lat, q_lon, k_lat, k_lon, cap_km, blok=BLOK):
    """Kandidat SUDAH urut prioritas. Kembalikan (indeks koperasi|-1, alasan, jarak_terdekat_kosong_km)."""
    N, M = len(q_lat), len(k_lat)
    res = np.full(N, -1, dtype=np.int64)
    alasan = np.zeros(N, dtype=np.int8)
    dekat = np.full(N, np.nan)
    if M == 0:
        alasan[:] = 4
        return res, alasan, dekat
    Q, K = xyz(q_lat, q_lon), xyz(k_lat, k_lon)
    cos_cap = km_ke_dot(cap_km)
    pen = np.zeros(M)
    nfree = M
    for s in range(0, N, blok):
        S = Q[s:s + blok] @ K.T                      
        maks_semua = S.max(axis=1)                   
        S += pen                                     
        for i in range(S.shape[0]):
            baris = S[i]
            j = int(baris.argmax())
            v = baris[j]
            if nfree > 0 and v >= cos_cap:
                res[s + i] = j
                pen[j] = -4.0
                S[i + 1:, j] -= 4.0                  
                nfree -= 1
            else:
                if nfree == 0:
                    alasan[s + i] = 3
                elif maks_semua[i] < cos_cap:
                    alasan[s + i] = 1
                    dekat[s + i] = dot_ke_km(maks_semua[i])
                else:
                    alasan[s + i] = 2
                    dekat[s + i] = dot_ke_km(v)
    return res, alasan, dekat


def jalankan_penempatan(df_urut, kop, cap_km):
    """df_urut: kandidat dalam urutan prioritas. Hasil sejajar dengan df_urut."""
    n = len(df_urut)
    kop_idx = np.full(n, -1, dtype=np.int64)       
    alasan = np.zeros(n, dtype=np.int8)
    dekat = np.full(n, np.nan)

    lok_ok = (df_urut.lokasi_lat.notna() & df_urut.lokasi_lon.notna() & df_urut.kode_provinsi.notna()).values
    tingkat = arr(df_urut.lokasi_level)
    alasan[~lok_ok & (tingkat == "kabupaten_ambigu")] = 5
    alasan[~lok_ok & (tingkat != "kabupaten_ambigu")] = 6

    kop_prov = arr(kop.prov)
    kop_pos = {p: np.flatnonzero(kop_prov == p) for p in np.unique(kop_prov)}
    prov_kand = arr(df_urut.kode_provinsi)
    lat, lon = df_urut.lokasi_lat.values, df_urut.lokasi_lon.values
    klat, klon = kop.latitude.values, kop.longitude.values
    for p in pd.unique(prov_kand[lok_ok]):
        pos = np.flatnonzero(lok_ok & (prov_kand == p))      
        kp = kop_pos.get(p, np.array([], dtype=int))
        r, a, dk = tempatkan_provinsi(lat[pos], lon[pos], klat[kp], klon[kp], cap_km)
        ok = r >= 0
        kop_idx[pos[ok]] = kp[r[ok]]
        alasan[pos] = np.where(ok, 0, a)
        dekat[pos] = dk
    jarak = np.full(n, np.nan)
    ok = kop_idx >= 0
    jarak[ok] = haversine_km(lat[ok], lon[ok], klat[kop_idx[ok]], klon[kop_idx[ok]])
    return kop_idx, alasan, dekat, jarak


def penempatan_naif(df_urut, kop, cap_km):
    """Pembanding independen (haversine, per kandidat). Hanya untuk --verifikasi."""
    n = len(df_urut)
    hasil = np.full(n, -1, dtype=np.int64)
    lok_ok = (df_urut.lokasi_lat.notna() & df_urut.kode_provinsi.notna()).values
    lat, lon, pv = df_urut.lokasi_lat.values, df_urut.lokasi_lon.values, arr(df_urut.kode_provinsi)
    kprov = arr(kop.prov)
    for p in np.unique(kprov):
        kp = np.flatnonzero(kprov == p)
        kl, ko = kop.latitude.values[kp], kop.longitude.values[kp]
        bebas = np.ones(len(kp), bool)
        for i in np.flatnonzero(lok_ok & (pv == p)):
            d = np.where(bebas, haversine_km(lat[i], lon[i], kl, ko), np.inf)
            j = int(d.argmin())
            if d[j] <= cap_km:
                hasil[i] = kp[j]
                bebas[j] = False
    return hasil


# Keluaran Excel
def tulis_excel(path, ctx):
    import xlsxwriter
    wb = xlsxwriter.Workbook(str(path), {"nan_inf_to_errors": True})
    F = lambda **k: wb.add_format({"font_name": "Arial", "font_size": 10, **k})
    f_judul = F(bold=True, font_size=14)
    f_cat = F(italic=True, font_size=9, font_color="#555555")
    f_head = F(bold=True, font_color="#FFFFFF", bg_color="#1F3864", border=1, text_wrap=True, valign="vcenter", align="center")
    f_txt = F(border=1, valign="top")
    f_wrap = F(border=1, valign="top", text_wrap=True)
    f_int = F(border=1, num_format="#,##0")
    f_dec = F(border=1, num_format="0.00")
    f_dec1 = F(border=1, num_format="0.0")
    f_pct = F(border=1, num_format="0.0%")
    f_bold = F(bold=True, border=1, bg_color="#D9E1F2")
    f_bint = F(bold=True, border=1, num_format="#,##0", bg_color="#D9E1F2")
    f_bpct = F(bold=True, border=1, num_format="0.0%", bg_color="#D9E1F2")
    f_bdec = F(bold=True, border=1, num_format="0.0", bg_color="#D9E1F2")
    f_hl = F(border=1, bg_color="#FFE699", num_format="0.000")
    f_hli = F(border=1, bg_color="#FFE699")
    f_in = F(border=1, font_color="#0000FF", num_format="0.0")
    f_plain = F()
    f_b = F(bold=True)

    pen, tdk, ringkas = ctx["pen"], ctx["tdk"], ctx["ringkas"]
    cap = ctx["cap"]

    
    ws = wb.add_worksheet("Ringkasan Provinsi")
    ws.write("A1", "Ringkasan penempatan per provinsi", f_judul)
    ws.write("A2", f"Batas jarak {cap:g} km. Sumber angka: sheet Penempatan dan Tidak Ditempatkan "
                   f"(kolom jumlah berupa rumus COUNTIF).", f_cat)
    kepala = ["Kode", "Provinsi", "Kandidat", "Koperasi butuh_manajer", "Ditempatkan", "Tidak ditempatkan",
              "% kandidat ditempatkan", "% koperasi terisi", "Koperasi masih kosong", "Jarak rata-rata (km)",
              "Jarak median (km)", "Jarak P90 (km)", "Jarak maks (km)",
              "Tak ditempatkan: radius penuh", "Tak ditempatkan: tak ada koperasi dlm radius",
              "Tak ditempatkan: koperasi provinsi habis", "Tak ditempatkan: provinsi/lokasi tak pasti"]
    ws.set_row(3, 48)
    for j, h in enumerate(kepala):
        ws.write(3, j, h, f_head)
    r0 = 4
    nP, nT = len(pen), len(tdk)
    for i, rw in enumerate(ringkas.itertuples(index=False)):
        r = r0 + i
        x = r + 1
        ws.write(r, 0, rw.kode, f_txt)
        ws.write(r, 1, rw.nama, f_txt)
        ws.write_formula(r, 2, f"=E{x}+F{x}", f_int, rw.kandidat)
        ws.write_number(r, 3, rw.koperasi, f_int)
        ws.write_formula(r, 4, f"=COUNTIF(Penempatan!$H:$H,B{x})", f_int, rw.ditempatkan)
        ws.write_formula(r, 5, f"=COUNTIF('Tidak Ditempatkan'!$H:$H,B{x})", f_int, rw.tidak)
        ws.write_formula(r, 6, f"=IF(C{x}=0,0,E{x}/C{x})", f_pct, rw.ditempatkan / max(rw.kandidat, 1))
        ws.write_formula(r, 7, f"=IF(D{x}=0,0,E{x}/D{x})", f_pct, rw.ditempatkan / max(rw.koperasi, 1))
        ws.write_formula(r, 8, f"=D{x}-E{x}", f_int, rw.koperasi - rw.ditempatkan)
        if rw.ditempatkan:
            ws.write_formula(r, 9, f"=AVERAGEIF(Penempatan!$H:$H,B{x},Penempatan!$M:$M)", f_dec1, rw.j_mean)
        else:
            ws.write_blank(r, 9, None, f_txt)
        ws.write(r, 10, rw.j_med, f_dec1)
        ws.write(r, 11, rw.j_p90, f_dec1)
        ws.write(r, 12, rw.j_max, f_dec1)
        kriteria = ["Semua koperasi dalam radius*", "Tidak ada koperasi*", "Seluruh koperasi*"]
        for c, (v, krit) in enumerate(zip([rw.a2, rw.a1, rw.a3], kriteria), start=13):
            ws.write_formula(r, c, f"=COUNTIFS('Tidak Ditempatkan'!$H:$H,B{x},'Tidak Ditempatkan'!$J:$J,\"{krit}\")", f_int, v)
        ws.write_number(r, 16, rw.a56, f_int)
    
    rT = r0 + len(ringkas)
    x = rT + 1
    ws.write(rT, 0, "-", f_txt)
    ws.write(rT, 1, TANPA_PROV, f_txt)
    a_amb = int(ctx["n_tanpa_prov"])
    ws.write_formula(rT, 2, f"=E{x}+F{x}", f_int, a_amb)
    ws.write_number(rT, 3, 0, f_int)
    ws.write_formula(rT, 4, f"=COUNTIF(Penempatan!$H:$H,B{x})", f_int, 0)
    ws.write_formula(rT, 5, f"=COUNTIF('Tidak Ditempatkan'!$H:$H,B{x})", f_int, a_amb)
    for c in range(6, 13):
        ws.write_blank(rT, c, None, f_txt)
    for c in (13, 14, 15):
        ws.write_number(rT, c, 0, f_int)
    ws.write_number(rT, 16, a_amb, f_int)
    rS = rT + 1
    a, b = r0 + 1, rS  
    ws.write(rS, 0, "", f_bold)
    ws.write(rS, 1, "Total", f_bold)
    for c, col in [(2, "C"), (3, "D"), (4, "E"), (5, "F"), (8, "I"), (13, "N"), (14, "O"), (15, "P"), (16, "Q")]:
        val = {2: ctx["n_total"], 3: ctx["n_kop"], 4: nP, 5: nT, 8: ctx["n_kop"] - nP,
               13: int(ringkas.a2.sum()), 14: int(ringkas.a1.sum()), 15: int(ringkas.a3.sum()),
               16: int(ringkas.a56.sum()) + a_amb}[c]
        ws.write_formula(rS, c, f"=SUM({col}{a}:{col}{b})", f_bint, val)
    x = rS + 1
    ws.write_formula(rS, 6, f"=E{x}/C{x}", f_bpct, nP / ctx["n_total"])
    ws.write_formula(rS, 7, f"=E{x}/D{x}", f_bpct, nP / ctx["n_kop"])
    ws.write_formula(rS, 9, "=AVERAGE(Penempatan!$M:$M)", f_bdec, float(pen.jarak_km.mean()))
    ws.write(rS, 10, float(pen.jarak_km.median()), f_bdec)
    ws.write(rS, 11, float(pen.jarak_km.quantile(.9)), f_bdec)
    ws.write(rS, 12, float(pen.jarak_km.max()), f_bdec)
    
    rp = rS + 3
    ws.write(rp - 1, 0, "Ditempatkan menurut ketelitian lokasi kandidat", f_b)
    for j, h in enumerate(["Tingkat lokasi", "", "Jumlah", "Jarak rata-rata (km)", "Galat titik lokasi"]):
        ws.write(rp, j, h, f_head)
    for i, lv in enumerate(["koordinat", "desa", "kecamatan", "kabupaten"]):
        sub = pen[pen.lokasi_level == lv]
        r = rp + 1 + i
        x = r + 1
        ws.write(r, 0, lv, f_txt)
        ws.write(r, 1, "", f_txt)
        ws.write_formula(r, 2, f"=COUNTIF(Penempatan!$I:$I,A{x})", f_int, len(sub))
        if len(sub):
            ws.write_formula(r, 3, f"=AVERAGEIF(Penempatan!$I:$I,A{x},Penempatan!$M:$M)", f_dec1, float(sub.jarak_km.mean()))
        else:
            ws.write_blank(r, 3, None, f_txt)
        ws.write(r, 4, GALAT_LOKASI[lv], f_txt)
    ws.set_column("A:A", 7)
    ws.set_column("B:B", 36)
    ws.set_column("C:Q", 14)
    ws.freeze_panes(4, 2)

    
    wp = wb.add_worksheet("Penempatan")
    kolP = ["Urutan prioritas", "ID kandidat", "Jenis kelamin", "Status pernikahan", "Skor kognitif",
            "Kelompok prioritas", "Kode provinsi", "Provinsi", "Tingkat lokasi", "ID koperasi", "Nama koperasi",
            "Kode desa koperasi", "Jarak (km)", "Catatan presisi"]
    wp.set_row(0, 32)
    for j, h in enumerate(kolP):
        wp.write(0, j, h, f_head)
    for i, row in enumerate(pen.itertuples(index=False), start=1):
        wp.write_row(i, 0, list(row))
    wp.set_column("A:A", 10)
    wp.set_column("B:E", 13)
    wp.set_column("F:F", 26)
    wp.set_column("G:G", 9)
    wp.set_column("H:H", 20)
    wp.set_column("I:I", 13)
    wp.set_column("J:J", 12)
    wp.set_column("K:K", 30)
    wp.set_column("L:L", 16)
    wp.set_column("M:M", 10, wb.add_format({"font_name": "Arial", "font_size": 10, "num_format": "0.00"}))
    wp.set_column("N:N", 30)
    wp.freeze_panes(1, 2)
    wp.autofilter(0, 0, max(nP, 1), len(kolP) - 1)

    
    wt = wb.add_worksheet("Tidak Ditempatkan")
    kolT = ["Urutan prioritas", "ID kandidat", "Jenis kelamin", "Status pernikahan", "Skor kognitif",
            "Kelompok prioritas", "Kode provinsi", "Provinsi", "Tingkat lokasi", "Alasan", "Keterangan",
            "Koperasi kosong terdekat (km)", "Kode kab. alternatif"]
    wt.set_row(0, 32)
    for j, h in enumerate(kolT):
        wt.write(0, j, h, f_head)
    for i, row in enumerate(tdk.itertuples(index=False), start=1):
        wt.write_row(i, 0, list(row))
    wt.set_column("A:E", 13)
    wt.set_column("F:F", 26)
    wt.set_column("G:G", 9)
    wt.set_column("H:H", 20)
    wt.set_column("I:I", 15)
    wt.set_column("J:J", 70)
    wt.set_column("K:K", 62)
    wt.set_column("L:L", 16)
    wt.set_column("M:M", 16)
    wt.freeze_panes(1, 2)
    wt.autofilter(0, 0, max(nT, 1), len(kolT) - 1)

    
    wj = wb.add_worksheet("Batas Jarak")
    A = ctx["analisis"]
    pita, scan, info, knee = A["pita"], A["scan"], A["info"], A["knee"]
    wj.write("A1", "Penentuan batas jarak dari riwayat penempatan", f_judul)
    wj.write("A2", "Manajer yang masih aktif TIDAK dihitung sebagai bertahan: mereka tersensor pada tanggal akhir pengamatan, "
                   "sehingga laju keluar = jumlah keluar ÷ tahun-orang. Jarak = titik tengah desa domisili ke koordinat koperasi.", f_cat)
    kep = ["Jarak (km)", "Manajer", "Aktif (tersensor)", "Keluar", "Keluar beralasan jarak", "Tahun-orang",
           "% keluar naif (keluar ÷ manajer)", "Laju keluar per tahun", "× laju dasar", "Peluang keluar 12 bln (Kaplan-Meier)"]
    wj.set_row(3, 60)
    for j, h in enumerate(kep):
        wj.write(3, j, h, f_head)
    base = (pita.keluar.iloc[0] + pita.keluar.iloc[1]) / (pita.tahun_orang.iloc[0] + pita.tahun_orang.iloc[1])
    for i, rw in enumerate(pita.itertuples(index=False)):
        r = 4 + i
        x = r + 1
        wj.write(r, 0, rw.label, f_txt)
        wj.write_number(r, 1, rw.n, f_int)
        wj.write_number(r, 2, rw.aktif, f_int)
        wj.write_number(r, 3, rw.keluar, f_int)
        wj.write_number(r, 4, rw.keluar_jarak, f_int)
        wj.write_number(r, 5, rw.tahun_orang, f_dec1)
        wj.write_formula(r, 6, f"=D{x}/B{x}", f_pct, rw.keluar / rw.n)
        wj.write_formula(r, 7, f"=D{x}/F{x}", f_dec, rw.haz)
        wj.write_formula(r, 8, f"=H{x}/$B$14", f_dec1, rw.haz / base)
        wj.write_number(r, 9, rw.km12, f_pct)
    wj.write_formula(13, 1, "=(D5+D6)/(F5+F6)", f_dec, base)
    wj.write(13, 0, "Laju dasar (0–20 km)", f_txt)
    
    r1 = 16
    wj.write(r1 - 1, 0, "Uji pindai: tiap bin 5 km dibanding laju dasar dari semua jarak yang lebih dekat (uji eksak satu sisi)", f_b)
    kp = ["Bin jarak (km)", "Laju dasar (< bin)", "Laju bin", "Keluar teramati", "Keluar diharapkan", "p (satu sisi)", f"Nyata (α = {ALPHA})"]
    wj.set_row(r1, 32)
    for j, h in enumerate(kp):
        wj.write(r1, j, h, f_head)
    for i, rw in enumerate(scan.itertuples(index=False)):
        r = r1 + 1 + i
        hl = (cap is not None) and rw.lo == cap
        wj.write(r, 0, f"{rw.lo}–{rw.hi}", f_hli if hl else f_txt)
        wj.write_number(r, 1, rw.haz_dasar, f_hl if hl else f_dec)
        wj.write_number(r, 2, rw.haz_bin, f_hl if hl else f_dec)
        wj.write_number(r, 3, rw.keluar, f_int)
        wj.write_number(r, 4, rw.harapan, f_dec1)
        wj.write_number(r, 5, rw.p, wb.add_format({"font_name": "Arial", "font_size": 10, "border": 1, "num_format": "0.0000"}))
        wj.write(r, 6, "ya" if rw.nyata else "tidak", f_txt)
    rE = r1 + len(scan) + 3
    wj.write(rE, 0, "Keputusan dan pendukung", f_b)
    teks = [
        (f"Batas jarak = {cap:g} km" if cap is not None else "Batas jarak tidak dapat ditentukan otomatis", True),
        (f"Aturan: bin pertama yang nyata (p < {ALPHA}) dan dua bin berikutnya juga nyata → batas = tepi bawah bin itu.", False),
        (f"Titik-ubah (bootstrap {knee['B']}×): median {knee['median']:.1f} km, antar-kuartil {knee['q1']:.1f}–{knee['q3']:.1f} km, "
         f"95% {knee['p2_5']:.1f}–{knee['p97_5']:.1f} km (lebar: dipakai sebagai pendukung, bukan penentu).", False),
        (f"Alasan keluar bertema jarak (jarak / jauh / transport) tidak pernah terjadi di bawah {info['jarak_min_alasan_jarak']:.1f} km.", False),
        (f"Data riwayat: {info['n_awal']:,} baris; {info['n_dup']} duplikat persis dibuang; {info['n_neg']} baris keluar-sebelum-mulai dikeluarkan; "
         f"dipakai {info['n_pakai']:,} (aktif/tersensor {info['n_aktif']:,}, keluar {info['n_keluar']:,}).", False),
        (f"Tanggal akhir pengamatan (penyensoran): {info['asof']:%d %b %Y}.", False),
    ]
    for i, (tx, bold) in enumerate(teks):
        wj.write(rE + 1 + i, 0, tx, f_b if bold else f_plain)
    
    ch = wb.add_chart({"type": "column"})
    ch.add_series({"name": "% keluar naif (aktif dianggap bertahan)", "categories": "='Batas Jarak'!$A$5:$A$11",
                   "values": "='Batas Jarak'!$G$5:$G$11", "fill": {"color": "#BFBFBF"}})
    ch.add_series({"name": "Peluang keluar 12 bln (Kaplan-Meier)", "categories": "='Batas Jarak'!$A$5:$A$11",
                   "values": "='Batas Jarak'!$J$5:$J$11", "fill": {"color": "#1F3864"}})
    ch.set_title({"name": "Tingkat keluar menurut jarak ke koperasi", "overlay": False})
    ch.set_x_axis({"name": "Jarak (km)"})
    ch.set_y_axis({"name": "Persen", "num_format": "0%"})
    ch.set_legend({"position": "bottom", "overlay": False})
    ch.set_size({"width": 620, "height": 330})
    wj.insert_chart("L4", ch)
    n_s = len(scan)
    c2 = wb.add_chart({"type": "column"})
    c2.add_series({"name": "Laju keluar per tahun (bin 5 km)", "categories": f"='Batas Jarak'!$A${r1 + 2}:$A${r1 + 1 + n_s}",
                   "values": f"='Batas Jarak'!$C${r1 + 2}:$C${r1 + 1 + n_s}", "fill": {"color": "#2E75B6"}})
    ln = wb.add_chart({"type": "line"})
    ln.add_series({"name": "Laju dasar (< bin)", "categories": f"='Batas Jarak'!$A${r1 + 2}:$A${r1 + 1 + n_s}",
                   "values": f"='Batas Jarak'!$B${r1 + 2}:$B${r1 + 1 + n_s}", "line": {"color": "#C00000", "width": 2}})
    c2.combine(ln)
    c2.set_title({"name": "Laju keluar per bin 5 km vs laju dasar", "overlay": False})
    c2.set_x_axis({"name": "Jarak (km)"})
    c2.set_y_axis({"name": "Keluar per tahun-orang", "num_format": "0.00"})
    c2.set_legend({"position": "bottom", "overlay": False})
    c2.set_size({"width": 620, "height": 330})
    wj.insert_chart("L22", c2)
    wj.set_column("A:A", 24)
    wj.set_column("B:J", 15)

    
    wsn = wb.add_worksheet("Sensitivitas")
    wsn.write("A1", "Sensitivitas terhadap batas jarak dan asumsi", f_judul)
    wsn.write("A2", "Perkiraan keluar memakai laju keluar empiris per pita jarak dari riwayat (sheet Batas Jarak) dikalikan jumlah ditempatkan.", f_cat)
    sens = ctx["sens"]
    if sens is not None:
        kh = ["Batas jarak (km)", "Ditempatkan", "Tidak ditempatkan", "% kandidat berlokasi ditempatkan", "Jarak rata-rata (km)",
              "Jarak P90 (km)", "Laju keluar rata-rata per tahun", "Perkiraan manajer keluar per tahun", "Koperasi kosong"]
        wsn.set_row(3, 48)
        for j, h in enumerate(kh):
            wsn.write(3, j, h, f_head)
        for i, rw in enumerate(sens.itertuples(index=False)):
            r = 4 + i
            x = r + 1
            terpilih = abs(rw.cap - cap) < 1e-9 if np.isfinite(rw.cap) else False
            fi = wb.add_format({"font_name": "Arial", "font_size": 10, "border": 1, "bg_color": "#FFE699" if terpilih else "#FFFFFF"})
            wsn.write(r, 0, f"{rw.cap:g}" if np.isfinite(rw.cap) else "tanpa batas", fi)
            wsn.write_number(r, 1, rw.ditempatkan, f_int)
            wsn.write_number(r, 2, rw.tidak, f_int)
            wsn.write_formula(r, 3, f"=B{x}/(B{x}+C{x})", f_pct, rw.ditempatkan / (rw.ditempatkan + rw.tidak))
            wsn.write_number(r, 4, rw.j_mean, f_dec1)
            wsn.write_number(r, 5, rw.j_p90, f_dec1)
            wsn.write_number(r, 6, rw.laju, f_dec)
            wsn.write_formula(r, 7, f"=B{x}*G{x}", f_int, rw.ditempatkan * rw.laju)
            wsn.write_formula(r, 8, f"={ctx['n_kop']}-B{x}", f_int, ctx["n_kop"] - rw.ditempatkan)
        rr = 4 + len(sens) + 1
        wsn.write(rr, 0, "Baris kuning = batas yang dipakai. 'Tidak ditempatkan' di sini hanya kandidat yang lokasi dan provinsinya diketahui.", f_cat)
    cm = ctx["cerai"]
    rc = 4 + (len(sens) if sens is not None else 0) + 4
    wsn.write(rc, 0, "Asumsi: status 'Cerai Mati'", f_b)
    wsn.write(rc + 1, 0, f"Dasar: Cerai Mati = kelompok {ctx['cerai_dasar']}. Pembanding: dihitung sebagai {cm['alt']}.", f_plain)
    for j, h in enumerate(["Ukuran", "Nilai"]):
        wsn.write(rc + 2, j, h, f_head)
    for i, (k_, v_) in enumerate([("Kandidat berstatus Cerai Mati", cm["n_cm"]),
                                  ("Ditempatkan (dasar)", cm["placed_base"]),
                                  ("Ditempatkan (pembanding)", cm["placed_alt"]),
                                  ("Kandidat yang statusnya (ditempatkan / tidak) berubah", cm["beda_status"]),
                                  ("Kandidat yang koperasinya berubah (di antara yang ditempatkan di keduanya)", cm["beda_koperasi"])]):
        wsn.write(rc + 3 + i, 0, k_, f_txt)
        wsn.write_number(rc + 3 + i, 1, v_, f_int)
    wsn.set_column("A:A", 62)
    wsn.set_column("B:I", 16)

    
    wa = wb.add_worksheet("Parameter & Asumsi")
    wa.write("A1", "Parameter, waktu eksekusi, dan asumsi", f_judul)
    wa.write("A3", "Parameter", f_b)
    prm = [("Batas jarak maksimum (km)", cap, f_in), ("Ukuran blok kandidat", BLOK, f_int),
           ("Cerai Mati dihitung sebagai", ctx["cerai_dasar"], f_txt), ("File kandidat", ctx["f_kand"], f_txt),
           ("Jumlah kandidat", ctx["n_total"], f_int), ("Koperasi butuh_manajer = ya", ctx["n_kop"], f_int),
           ("Pasangan kandidat × koperasi, semua provinsi", ctx["n_total"] * ctx["n_kop"], f_int),
           ("Pasangan yang benar-benar dihitung (per provinsi)", ctx["pasangan"], f_int)]
    for i, (k_, v_, fm) in enumerate(prm):
        wa.write(3 + i, 0, k_, f_txt)
        wa.write(3 + i, 1, v_, fm)
    r = 3 + len(prm) + 1
    wa.write(r, 0, "Waktu eksekusi (detik) — sebelum penyimpanan file", f_b)
    for i, (k_, v_) in enumerate(ctx["waktu"].items()):
        wa.write(r + 1 + i, 0, k_, f_txt)
        wa.write_number(r + 1 + i, 1, v_, f_dec)
    rr = r + 1 + len(ctx["waktu"])
    wa.write(rr, 0, "Jumlah (tanpa penyimpanan)", f_bold)
    wa.write_formula(rr, 1, f"=SUM(B{r + 2}:B{rr})", F(bold=True, border=1, num_format="0.00", bg_color="#D9E1F2"), sum(ctx["waktu"].values()))
    wa.write(rr + 1, 0, "Waktu penyimpanan dan total dinding dicatat pada log konsol saat dijalankan.", f_cat)
    ra = rr + 3
    wa.write(ra, 0, "Asumsi", f_b)
    for i, tx in enumerate(ctx["asumsi"]):
        wa.write(ra + 1 + i, 0, f"{i + 1}. {tx}", f_plain)
    wa.set_column("A:A", 70)
    wa.set_column("B:B", 30)
    wb.close()


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--kandidat", required=True)
    ap.add_argument("--koperasi", required=True)
    ap.add_argument("--riwayat", required=True)
    ap.add_argument("--wilayah", required=True)
    ap.add_argument("--out", default="hasil/penempatan_kandidat.xlsx")
    ap.add_argument("--maks-km", default="auto", help="'auto' (dari riwayat) atau angka km")
    ap.add_argument("--cerai-mati", choices=["menikah", "belum"], default="menikah")
    ap.add_argument("--asof", default=None, help="tanggal akhir pengamatan riwayat (default: tanggal terakhir di data)")
    ap.add_argument("--bootstrap", type=int, default=300)
    ap.add_argument("--tanpa-sensitivitas", action="store_true")
    ap.add_argument("--verifikasi", action="store_true", help="cocokkan hasil dengan penelusuran naif (+±3 detik)")
    args = ap.parse_args()
    t_awal = time.perf_counter()

    with tahap("1. Baca file kandidat (xlsx)"):
        cand = muat_kandidat(args.kandidat)
    with tahap("2. Baca koperasi, wilayah"):
        kop_semua = muat_koperasi(args.koperasi)
        wil = pd.read_csv(args.wilayah, dtype=str)
        for c in ("lat_tengah", "lon_tengah"):
            wil[c] = pd.to_numeric(wil[c])
        nama_prov = dict(zip(wil[wil.level == "provinsi"].kode_wilayah, wil[wil.level == "provinsi"].nama_wilayah))
        kop = kop_semua[kop_semua.butuh_manajer.str.strip().str.lower() == "ya"].sort_values("koperasi_id").reset_index(drop=True)
    with tahap("3. Analisis batas jarak (riwayat)"):
        analisis = analisis_batas_jarak(args.riwayat, wil, kop_semua, args.asof, args.bootstrap)
        if args.maks_km == "auto":
            if analisis["cap"] is None:
                sys.exit("Batas jarak tidak dapat ditentukan otomatis; berikan --maks-km.")
            cap = analisis["cap"]
        else:
            cap = float(args.maks_km)
    with tahap("4. Prioritas dan pengurutan"):
        tak_dikenal = (~cand.jenis_kelamin.isin(["L", "P"])) | (~cand.status_pernikahan.isin(["Menikah", "Belum Menikah", "Cerai Mati"]))
        if tak_dikenal.any():
            print(f"PERINGATAN: {int(tak_dikenal.sum())} kandidat berjenis kelamin/status tidak baku; dimasukkan ke kelompok prioritas terendah yang cocok.")
        kel = hitung_kelompok(cand, args.cerai_mati)
        urut = urutan_prioritas(cand, kel)
        cu = cand.iloc[urut].reset_index(drop=True)
        cu["kel"] = kel[urut]
        cu["urutan"] = np.arange(1, len(cu) + 1)
    with tahap("5. Penempatan (utama)"):
        kop_idx, alasan, dekat, jarak = jalankan_penempatan(cu, kop, cap)

    
    ok = kop_idx >= 0
    assert len(np.unique(kop_idx[ok])) == ok.sum(), "ada koperasi terisi lebih dari satu kandidat"
    assert (arr(kop.prov)[kop_idx[ok]] == arr(cu.kode_provinsi)[ok]).all(), "ada penempatan lintas provinsi"
    assert (jarak[ok] <= cap + 1e-6).all(), "ada penempatan melebihi batas jarak"
    assert ok.sum() + (~ok).sum() == len(cand) and cu.id_kandidat.is_unique
    verif = "tidak dijalankan"
    if args.verifikasi:
        with tahap("5b. Verifikasi vs penelusuran naif"):
            naif = penempatan_naif(cu, kop, cap)
            assert (naif == kop_idx).all(), "HASIL TIDAK IDENTIK dengan penelusuran naif"
            verif = "identik dengan penelusuran naif (semua kandidat)"

    
    sens, cerai = None, dict(alt="belum menikah" if args.cerai_mati == "menikah" else "menikah", n_cm=int((cand.status_pernikahan == "Cerai Mati").sum()),
                             placed_base=int(ok.sum()), placed_alt=0, beda_status=0, beda_koperasi=0)
    if not args.tanpa_sensitivitas:
        with tahap("6. Sensitivitas (batas jarak, Cerai Mati)"):
            rows = []
            for c in [20, 25, 30, 40, 50, 75, 100, np.inf]:
                ki, al, dk, jr = jalankan_penempatan(cu, kop, c)
                o = ki >= 0
                n_lok = int((cu.lokasi_lat.notna() & cu.kode_provinsi.notna()).sum())
                laju = laju_per_jarak(jr[o], analisis["pita"]).mean()
                rows.append(dict(cap=c, ditempatkan=int(o.sum()), tidak=n_lok - int(o.sum()), j_mean=float(jr[o].mean()),
                                 j_p90=float(np.percentile(jr[o], 90)), laju=float(laju)))
            sens = pd.DataFrame(rows)
            alt = "belum" if args.cerai_mati == "menikah" else "menikah"
            kel2 = hitung_kelompok(cand, alt)
            urut2 = urutan_prioritas(cand, kel2)
            cu2 = cand.iloc[urut2].reset_index(drop=True)
            ki2, _, _, _ = jalankan_penempatan(cu2, kop, cap)
            m1 = pd.Series(np.where(kop_idx >= 0, kop.koperasi_id.values[np.maximum(kop_idx, 0)], ""), index=cu.id_kandidat.values)
            m2 = pd.Series(np.where(ki2 >= 0, kop.koperasi_id.values[np.maximum(ki2, 0)], ""), index=cu2.id_kandidat.values).reindex(m1.index)
            cerai["placed_alt"] = int((m2 != "").sum())
            cerai["beda_status"] = int(((m1 != "") != (m2 != "")).sum())
            cerai["beda_koperasi"] = int(((m1 != "") & (m2 != "") & (m1 != m2)).sum())

    
    with tahap("7. Susun tabel keluaran"):
        nm = cu.kode_provinsi.map(nama_prov).fillna(TANPA_PROV)
        kelomp = cu.kel.map(LABEL_KELOMPOK)
        base = pd.DataFrame({"urutan": cu.urutan, "id": cu.id_kandidat, "jk": cu.jenis_kelamin, "st": cu.status_pernikahan,
                             "skor": cu.skor_kognitif, "kel": kelomp, "kp": cu.kode_provinsi.fillna("-"), "prov": nm,
                             "lv": cu.lokasi_level})
        pen = base[ok].copy()
        ki = kop_idx[ok]
        pen["id_k"] = kop.koperasi_id.values[ki]
        pen["nama_k"] = kop.nama_koperasi.values[ki]
        pen["desa_k"] = kop.kode_desa.values[ki]
        pen["jarak_km"] = jarak[ok]
        pen["cat"] = pen.lv.map(lambda v: "" if v == "koordinat" else f"Titik {v}, galat {GALAT_LOKASI.get(v, '')}")
        pen = pen.rename(columns={"jarak_km": "jarak_km"})
        pen_out = pen[["urutan", "id", "jk", "st", "skor", "kel", "kp", "prov", "lv", "id_k", "nama_k", "desa_k", "jarak_km", "cat"]]
        pen_out = pen_out.astype(object).where(pen_out.notna(), None)

        tdk = base[~ok].copy()
        al = alasan[~ok]
        tdk["alasan"] = [ALASAN[a] + (f" {cap:g} km" if a in (1, 2) else "") for a in al]
        def ket(a, dk, alt, prov):
            if a == 1:
                return f"Koperasi butuh_manajer terdekat berjarak {dk:.1f} km (di luar batas)."
            if a == 2:
                return f"Koperasi kosong terdekat berjarak {dk:.1f} km (di luar batas {cap:g} km)." if np.isfinite(dk) else ""
            if a == 3:
                return "Jumlah kandidat di provinsi melebihi jumlah koperasi; kandidat prioritas lebih rendah tidak kebagian."
            if a == 5:
                return f"Kode kabupaten alternatif: {alt}. Perlu klarifikasi domisili."
            if a == 6:
                return "Isi alamat/kode wilayah kandidat."
            return ""
        tdk["ket"] = [ket(a, d_, k_, p_) for a, d_, k_, p_ in zip(al, dekat[~ok], cu.kode_kab_alternatif.values[~ok], cu.kode_provinsi.values[~ok])]
        tdk["dekat"] = dekat[~ok]
        tdk["alt"] = cu.kode_kab_alternatif.values[~ok]
        tdk_out = tdk[["urutan", "id", "jk", "st", "skor", "kel", "kp", "prov", "lv", "alasan", "ket", "dekat", "alt"]]
        tdk_out = tdk_out.astype(object).where(tdk_out.notna(), None)

        
        rows = []
        for p, nama in sorted(nama_prov.items()):
            if p not in set(kop.prov.tolist()):
                continue
            mp = (arr(cu.kode_provinsi) == p)
            ditempatkan = int((ok & mp).sum())
            jp = jarak[ok & mp]
            a_p = alasan[(~ok) & mp]
            rows.append(dict(kode=p, nama=nama, kandidat=int(mp.sum()), koperasi=int((arr(kop.prov) == p).sum()), ditempatkan=ditempatkan,
                             tidak=int(mp.sum()) - ditempatkan, j_mean=float(jp.mean()) if len(jp) else np.nan,
                             j_med=float(np.median(jp)) if len(jp) else np.nan, j_p90=float(np.percentile(jp, 90)) if len(jp) else np.nan,
                             j_max=float(jp.max()) if len(jp) else np.nan, a1=int((a_p == 1).sum()), a2=int((a_p == 2).sum()),
                             a3=int((a_p == 3).sum()), a56=int(np.isin(a_p, [4, 5, 6]).sum())))
        ringkas = pd.DataFrame(rows)
        n_tanpa_prov = int(cu.kode_provinsi.isna().sum())
        pen_w = pen_out.copy()
        pen_w.columns = ["urutan", "id", "jk", "st", "skor", "kel", "kp", "prov", "lokasi_level", "id_k", "nama_k", "desa_k", "jarak_km", "cat"]
        pen_w["jarak_km"] = pen.jarak_km.values
        tdk_w = tdk_out.copy()

    asumsi = [
        f"Batas jarak {cap:g} km dari riwayat (aturan: bin 5 km pertama dengan laju keluar nyata di atas laju dasar, uji eksak α = {ALPHA}, tiga bin berturut).",
        "Manajer aktif diperlakukan sebagai data tersensor pada tanggal akhir pengamatan; baris ganda dan baris keluar-sebelum-mulai dikeluarkan dari estimasi.",
        f"Cerai Mati dihitung sebagai kelompok '{args.cerai_mati}'; dampak alternatifnya ada di sheet Sensitivitas.",
        "Skor kosong ditempatkan di urutan terakhir dalam kelompoknya; seri skor diselesaikan dengan ID kandidat terkecil; seri jarak dengan ID koperasi terkecil.",
        "Jarak = lingkaran besar dari titik lokasi kandidat (koordinat, titik tengah desa/kecamatan/kabupaten) ke koordinat koperasi; presisi titik beragam.",
        "Kandidat dengan provinsi ambigu atau lokasi tidak diketahui tidak ditempatkan (tidak boleh lintas provinsi) dan dicatat dengan alasan.",
        "Hanya koperasi butuh_manajer = ya yang dipakai; satu kali penempatan (tanpa penggantian atau relokasi).",
    ]
    kp_arr, cp_arr = arr(kop.prov), arr(cu.kode_provinsi)
    pasangan = int(sum(int(((cp_arr == p) & cu.lokasi_lat.notna().values).sum()) * int((kp_arr == p).sum()) for p in np.unique(kp_arr)))
    ctx = dict(pen=pen_w, tdk=tdk_w, ringkas=ringkas, cap=cap, n_total=len(cand), n_kop=len(kop), n_tanpa_prov=n_tanpa_prov,
               analisis=analisis, sens=sens, cerai=cerai, cerai_dasar=args.cerai_mati, f_kand=Path(args.kandidat).name,
               waktu=dict(WAKTU), asumsi=asumsi, pasangan=pasangan)
    Path(args.out).parent.mkdir(parents=True, exist_ok=True)
    t_w = time.perf_counter()
    tulis_excel(args.out, ctx)
    t_simpan = time.perf_counter() - t_w
    total = time.perf_counter() - t_awal

    try:
        import resource
        rss = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
        rss_mb = rss / (1024 * 1024) if sys.platform == "darwin" else rss / 1024
    except Exception:
        rss_mb = float("nan")
    print("=" * 64)
    print(f"Batas jarak        : {cap:g} km  (titik-ubah bootstrap median {analisis['knee']['median']:.1f} km)")
    print(f"Kandidat           : {len(cand):,}  | koperasi butuh_manajer: {len(kop):,}")
    print(f"Ditempatkan        : {int(ok.sum()):,}  | tidak ditempatkan: {int((~ok).sum()):,}")
    print(f"Alasan tidak       : { {ALASAN[k][:38]: int((alasan[~ok] == k).sum()) for k in sorted(set(alasan[~ok]))} }")
    print(f"Verifikasi         : {verif}")
    print("-" * 64)
    for k, v in WAKTU.items():
        print(f"{k:<48s}{v:7.2f} s")
    print(f"{'Simpan file Excel':<48s}{t_simpan:7.2f} s")
    print(f"{'TOTAL (dari mulai baca sampai file tersimpan)':<48s}{total:7.2f} s")
    print(f"Puncak memori (RSS): {rss_mb:,.0f} MB")
    print(f"Keluaran           : {args.out}")


if __name__ == "__main__":
    main()
