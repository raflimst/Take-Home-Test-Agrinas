from __future__ import annotations
import argparse
import datetime as _dt
import re
import sys
from collections import defaultdict
from pathlib import Path
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Konfigurasi (ubah di sini jika batch baru membawa variasi baru)
ALIAS_KOLOM = {
    "id":     {"id", "id kandidat"},
    "jk":     {"jenis kelamin", "jk"},
    "tgl":    {"tgl lahir", "tanggal lahir"},
    "nikah":  {"status pernikahan", "status kawin"},
    "anak":   {"jumlah anak", "jml anak"},
    "pend":   {"pendidikan terakhir", "pendidikan"},
    "skor":   {"skor tes kognitif", "nilai kognitif", "skor kognitif"},
    "alamat": {"alamat domisili", "alamat"},
    "kode":   {"kode wilayah domisili", "kode wil", "kode wilayah"},
    "lat":    {"latitude", "lat"},
    "lon":    {"longitude", "lon", "long", "lng"},
}

KOLOM_WAJIB = {"id"}

PETA_JK = {"L": "L", "LAKI-LAKI": "L", "LAKI LAKI": "L", "PRIA": "L",
           "P": "P", "PEREMPUAN": "P", "WANITA": "P"}

PETA_NIKAH = {"menikah": "Menikah", "kawin": "Menikah", "sudah menikah": "Menikah",
              "belum menikah": "Belum Menikah", "lajang": "Belum Menikah",
              "belum kawin": "Belum Menikah", "cerai mati": "Cerai Mati",
              "cerai hidup": "Cerai Hidup", "cerai": "Cerai Hidup"}

PETA_PEND = {"s1": "S1", "sarjana": "S1", "s2": "S2", "magister": "S2",
             "s3": "S3", "doktor": "S3", "d3": "D3", "diii": "D3", "diploma3": "D3",
             "d4": "D4", "div": "D4", "smasmk": "SMA/SMK", "sma": "SMA/SMK",
             "smk": "SMA/SMK", "smu": "SMA/SMK"}

BATAS_LAT = (-11.5, 6.5)      
BATAS_LON = (94.5, 141.5)
SKOR_MAKS = 100.0
SKOR_X10_MIN = 200.0             
JARAK_KOORDINAT_MAKS_KM = 25.0   
UMUR_WAJAR = (17, 70)
PORSI_PROVINSI_SHEET = 0.05      

FORMAT_TGL = [("iso", "%Y-%m-%d"), ("dmy-slash", "%d/%m/%Y"),
              ("dmy-dash", "%d-%m-%Y"), ("dmy-dot", "%d.%m.%Y")]

MASALAH = {
    "id_ganda": ("Duplikat", "ID kandidat muncul lebih dari sekali (lintas sheet)", "ID",
                 "Salinan digabung jadi satu baris per ID; nilai dibandingkan antar salinan. Tidak ada orang yang hilang.", True),
    "konflik_duplikat": ("Duplikat", "Salinan dengan ID sama punya nilai berbeda", "(beberapa)",
                         "Dipakai nilai dari salinan pertama; semua nilai dicatat di Log Perubahan.", True),
    "id_format_tidak_standar": ("ID", "Format ID tidak sesuai K+6 digit", "ID",
                                "Dipertahankan apa adanya.", True),
    "id_kosong": ("ID", "ID kosong", "ID", "Baris dipertahankan, tidak digabung dengan baris lain.", True),
    "jk_variasi": ("Variasi penulisan", "Jenis kelamin ditulis bukan L/P (mis. LAKI-LAKI, wanita)", "Jenis kelamin",
                   "Dipetakan ke L / P.", False),
    "jk_tidak_dikenal": ("Variasi penulisan", "Nilai jenis kelamin tidak dikenal", "Jenis kelamin",
                         "Dikosongkan, nilai asli di Log Perubahan.", True),
    "nikah_variasi": ("Variasi penulisan", "Status pernikahan bervariasi (Kawin, Lajang)", "Status pernikahan",
                      "Kawin -> Menikah; Lajang -> Belum Menikah.", False),
    "nikah_tidak_dikenal": ("Variasi penulisan", "Nilai status pernikahan tidak dikenal", "Status pernikahan",
                            "Dikosongkan, nilai asli di Log Perubahan.", True),
    "pend_variasi": ("Variasi penulisan", "Pendidikan bervariasi (Sarjana, D-III, SMK)", "Pendidikan",
                     "Sarjana -> S1; D-III -> D3; SMK -> SMA/SMK (asumsi: SMK bagian dari SMA/SMK).", False),
    "pend_tidak_dikenal": ("Variasi penulisan", "Nilai pendidikan tidak dikenal", "Pendidikan",
                           "Dikosongkan, nilai asli di Log Perubahan.", True),
    "tgl_teks": ("Format", "Tanggal lahir berupa teks (bukan tanggal Excel); 4 pola berbeda antar sheet", "Tanggal lahir",
                 "Diurai ke tanggal; pola dd/mm/yyyy dan dd-mm-yyyy dibaca hari-dulu (diverifikasi, lihat catatan).", False),
    "tgl_tidak_valid": ("Format", "Tanggal lahir tidak bisa dibaca", "Tanggal lahir",
                        "Dikosongkan, nilai asli di Log Perubahan.", True),
    "umur_tidak_wajar": ("Kewajaran", "Umur di luar rentang wajar", "Tanggal lahir",
                         "Dipertahankan, hanya ditandai.", True),
    "skor_koma": ("Format", "Skor kognitif berupa teks dengan koma desimal ('68,3')", "Skor kognitif",
                  "Diubah ke angka (koma -> titik).", False),
    "skor_skala_x10": ("Kewajaran", "Skor kognitif 3 digit (mis. 760), skala x10 dari 0-100", "Skor kognitif",
                       "Dibagi 10 (760 -> 76.0). Bukti: rata-rata kelompok ini ~70 setelah dibagi 10, sama dengan populasi.", True),
    "skor_kosong": ("Data kosong", "Skor kognitif kosong", "Skor kognitif",
                    "Dibiarkan kosong (tidak diisi/ditebak); kandidat tetap ada.", True),
    "skor_tidak_valid": ("Kewajaran", "Skor tidak numerik / di luar 0-100 setelah koreksi", "Skor kognitif",
                         "Dikosongkan, nilai asli di Log Perubahan.", True),
    "kode_tanpa_titik": ("Format", "Kode wilayah ditulis tanpa titik (3502052055, 121011, 3504)", "Kode wilayah",
                         "Diformat ke XX.XX.XX.XXXX.", False),
    "kode_kosong": ("Data kosong", "Kode wilayah kosong", "Kode wilayah",
                    "Lokasi dipulihkan dari alamat teks (nama kabupaten/kecamatan/desa) bila memungkinkan.", True),
    "kode_tidak_valid": ("Kode wilayah", "Kode tidak ada di referensi (placeholder ...2099 / ...99)", "Kode wilayah",
                         "Dipulihkan lewat nama desa/kecamatan/kabupaten di alamat; bila gagal naik ke induk valid.", True),
    "kode_dipulihkan": ("Kode wilayah", "Kode tidak valid berhasil dipulihkan dari nama di alamat", "Kode wilayah",
                        "Kode diganti kode yang cocok dengan nama (unik dalam induknya).", True),
    "kode_naik_induk": ("Kode wilayah", "Kode tidak valid tidak bisa dipulihkan; dipakai induk valid", "Kode wilayah",
                        "Tingkat lokasi diturunkan ke induk valid.", True),
    "kode_tidak_terbaca": ("Kode wilayah", "Kode tidak bisa diurai", "Kode wilayah",
                           "Diperlakukan kosong, lokasi dari alamat.", True),
    "kab_dari_alamat": ("Lokasi", "Kabupaten/kota diambil dari nama di alamat teks (kode kosong)", "Alamat",
                        "Nama dicocokkan ke referensi wilayah; level lokasi = kabupaten (atau lebih rinci bila alamat memuatnya).", True),
    "kab_dipilih_dgn_sheet": ("Lokasi", "Nama kabupaten ada di >1 provinsi; dipilih berdasarkan provinsi yang dicakup sheet", "Alamat",
                              "Dipilih satu provinsi (inferensi, bukti: sheet asal). Cek bila krusial.", True),
    "kab_ambigu": ("Lokasi", "Nama kabupaten ada di >1 provinsi dan tidak bisa dibedakan", "Alamat",
                   "TIDAK ditebak: titik lokasi dikosongkan, kandidat dipertahankan, kode kab alternatif dicatat.", True),
    "lokasi_tidak_diketahui": ("Lokasi", "Lokasi tidak bisa ditentukan sama sekali", "-",
                               "Dipertahankan tanpa titik lokasi.", True),
    "koordinat_tertukar": ("Koordinat", "Latitude dan longitude tertukar", "Latitude/Longitude",
                           "Ditukar kembali (terdeteksi: lat di luar rentang Indonesia, lon di rentang lat).", True),
    "koordinat_tidak_valid": ("Koordinat", "Koordinat tidak numerik / di luar Indonesia", "Latitude/Longitude",
                              "Koordinat dibuang; lokasi dari kode/alamat.", True),
    "koordinat_menyimpang": ("Koordinat", "Koordinat jauh dari titik tengah desa menurut kodenya", "Latitude/Longitude",
                             "Koordinat diabaikan, dipakai titik tengah desa.", True),
    "koordinat_kosong": ("Data kosong", "Koordinat kosong", "Latitude/Longitude",
                         "Dipakai titik tengah wilayah (desa/kec/kab) sesuai tingkat terbaik.", False),
    "alamat_dusun_rt": ("Info", "Alamat hanya 'Dsn. x RT y, <kabupaten>' (tanpa desa/kecamatan)", "Alamat",
                        "Ditangani sebagai alamat tingkat kabupaten.", False),
}

# Utilitas dasar
def haversine(lat1, lon1, lat2, lon2):
    p = np.pi / 180.0
    a = (np.sin((lat2 - lat1) * p / 2) ** 2
         + np.cos(lat1 * p) * np.cos(lat2 * p) * np.sin((lon2 - lon1) * p / 2) ** 2)
    return 12742.0 * np.arcsin(np.sqrt(a))


def _kosong(v) -> bool:
    if v is None:
        return True
    if isinstance(v, float) and np.isnan(v):
        return True
    if v is pd.NaT:
        return True
    if isinstance(v, str) and v.strip() == "":
        return True
    return False


def _teks(v):
    return None if _kosong(v) else str(v).strip()


def _norm_header(s) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(s).lower()).strip()


# Referensi wilayah
class Wilayah:
    def __init__(self, path):
        r = pd.read_csv(path, dtype=str)
        for c in ("lat_tengah", "lon_tengah"):
            r[c] = pd.to_numeric(r[c])
        self.df = r
        self.level = dict(zip(r.kode_wilayah, r.level))
        self.nama = dict(zip(r.kode_wilayah, r.nama_wilayah))
        self.lat = dict(zip(r.kode_wilayah, r.lat_tengah))
        self.lon = dict(zip(r.kode_wilayah, r.lon_tengah))
        self.kab_by_name = defaultdict(list)
        for _, x in r[r.level == "kabupaten"].iterrows():
            inti = re.sub(r"^(kabupaten|kab\.?|kota)\s+", "", x.nama_wilayah, flags=re.I).lower()
            self.kab_by_name[inti].append(x.kode_wilayah)
        self._anak = {}
        for _, x in r[r.level.isin(["kecamatan", "desa"])].iterrows():
            k = (x.kode_induk, x.nama_wilayah.lower())
            self._anak[k] = None if k in self._anak else x.kode_wilayah  

    def anak(self, induk, nama):
        return self._anak.get((induk, str(nama).strip().lower()))


def tingkat_kode(kode: str) -> str:
    return {2: "provinsi", 5: "kabupaten", 8: "kecamatan", 13: "desa"}.get(len(kode), "?")


# Membaca file kandidat (semua sheet, header terdeteksi otomatis)
def baca_kandidat(path, log_info):
    mentah = pd.read_excel(path, sheet_name=None, header=None, dtype=object)
    frames, info_sheet = [], []
    for nama_sheet, raw in mentah.items():
        hdr = None
        for i in range(min(25, len(raw))):
            cocok = {k for c in raw.iloc[i] if not _kosong(c)
                     for k, al in ALIAS_KOLOM.items() if _norm_header(c) in al}
            if len(cocok) >= 6 and KOLOM_WAJIB <= cocok:
                hdr = i
                break
        if hdr is None:
            log_info.append(f"Sheet '{nama_sheet}' dilewati: header tidak ditemukan.")
            continue
        peta = {}
        for j, c in enumerate(raw.iloc[hdr]):
            if _kosong(c):
                continue
            for k, al in ALIAS_KOLOM.items():
                if _norm_header(c) in al and k not in peta.values():
                    peta[j] = k
        d = raw.iloc[hdr + 1:, list(peta.keys())].copy()
        d.columns = [peta[j] for j in peta]
        for k in ALIAS_KOLOM:
            if k not in d.columns:
                d[k] = np.nan
                log_info.append(f"Sheet '{nama_sheet}': kolom '{k}' tidak ada (diisi kosong).")
        d["sheet"] = nama_sheet
        d["baris"] = d.index + 1                      
        n0 = len(d)
        d = d.dropna(how="all", subset=list(ALIAS_KOLOM)).reset_index(drop=True)
        info_sheet.append({"sheet": nama_sheet, "baris_header": hdr + 1,
                           "baris_data": len(d), "baris_kosong_dibuang": n0 - len(d)})
        frames.append(d)
    if not frames:
        sys.exit("Tidak ada sheet yang cocok.")
    return pd.concat(frames, ignore_index=True), pd.DataFrame(info_sheet)


# Pembersih per kolom (tingkat baris)
def parse_tanggal(v):
    """-> (Timestamp|NaT, jenis_format)"""
    if _kosong(v):
        return pd.NaT, "kosong"
    if isinstance(v, (pd.Timestamp, _dt.datetime, _dt.date)):
        return pd.Timestamp(v).normalize(), "excel"
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        try:
            return pd.Timestamp("1899-12-30") + pd.Timedelta(days=float(v)), "serial"
        except Exception:
            return pd.NaT, "tidak_valid"
    s = str(v).strip()
    if re.match(r"^\d{4}-\d{2}-\d{2}[ T]", s):
        s = s[:10]
    for nama, fmt in FORMAT_TGL:
        try:
            return pd.Timestamp(_dt.datetime.strptime(s, fmt)), nama
        except ValueError:
            continue
    return pd.NaT, "tidak_valid"


def parse_skor(v):
    """-> (float|nan, daftar_flag)"""
    if _kosong(v):
        return np.nan, ["skor_kosong"]
    flags = []
    if isinstance(v, str):
        s = v.strip()
        if "," in s:
            flags.append("skor_koma")
        s = s.replace(",", ".")
        try:
            x = float(s)
        except ValueError:
            return np.nan, ["skor_tidak_valid"]
    else:
        x = float(v)
    if SKOR_X10_MIN <= x <= 10 * SKOR_MAKS:
        x /= 10.0
        flags.append("skor_skala_x10")
    if not (0 <= x <= SKOR_MAKS):
        return np.nan, flags + ["skor_tidak_valid"]
    return round(x, 2), flags


def norm_kode(v):
    """-> (kode_berformat|None, flags)"""
    if _kosong(v):
        return None, ["kode_kosong"]
    if isinstance(v, float):
        if not v.is_integer():
            return None, ["kode_tidak_terbaca"]
        v = int(v)
    s = str(v).strip()
    if re.fullmatch(r"\d+", s):
        if len(s) in (2, 4, 6, 10):
            bagian = [s[:2], s[2:4], s[4:6], s[6:10]]
            return ".".join(b for b in bagian if b), ["kode_tanpa_titik"]
        return None, ["kode_tidak_terbaca"]
    if re.fullmatch(r"\d{2}(\.\d{2}(\.\d{2}(\.\d{4})?)?)?", s):
        return s, []
    return None, ["kode_tidak_terbaca"]


def parse_alamat(s):
    d = {"desa": None, "kec": None, "kab": None, "dsn": False}
    if _kosong(s):
        return d
    s = str(s).strip()
    m = re.search(r"(?:^|,\s*)Desa\s+([^,]+)", s, re.I)
    d["desa"] = m.group(1).strip() if m else None
    m = re.search(r"(?:^|,\s*)Kec\.?\s+([^,]+)", s, re.I)
    d["kec"] = m.group(1).strip() if m else None
    d["dsn"] = bool(re.match(r"^Dsn\.", s, re.I))
    seg = s.split(",")[-1].strip()
    ada_awalan = re.match(r"^(kab\.?|kabupaten|kota)\s+", seg, re.I)
    ada_akhiran = re.search(r"\s+kab\.?$", seg, re.I)
    if (ada_awalan or ada_akhiran) and not re.match(r"^(desa|kec\.?|dsn\.?)\b", seg, re.I):
        seg = re.sub(r"^(kab\.?|kabupaten|kota)\s+", "", seg, flags=re.I)
        seg = re.sub(r"\s+kab\.?$", "", seg, flags=re.I)
        d["kab"] = seg.strip()
    return d


def koordinat_baris(lat, lon):
    """-> (lat, lon, flags)"""
    if _kosong(lat) and _kosong(lon):
        return np.nan, np.nan, ["koordinat_kosong"]
    try:
        la = float(str(lat).replace(",", "."))
        lo = float(str(lon).replace(",", "."))
    except (ValueError, TypeError):
        return np.nan, np.nan, ["koordinat_tidak_valid"]
    if np.isnan(la) or np.isnan(lo):
        return np.nan, np.nan, ["koordinat_tidak_valid"]
    ok = lambda a, b: BATAS_LAT[0] <= a <= BATAS_LAT[1] and BATAS_LON[0] <= b <= BATAS_LON[1]
    if ok(la, lo):
        return la, lo, []
    if ok(lo, la):
        return lo, la, ["koordinat_tertukar"]
    return np.nan, np.nan, ["koordinat_tidak_valid"]


def peta_kategori(v, peta, kunci, flag_variasi, flag_tak_dikenal):
    """-> (nilai_baru, flags)"""
    t = _teks(v)
    if t is None:
        return None, []
    k = kunci(t)
    if k in peta:
        baru = peta[k]
        return baru, ([flag_variasi] if baru != t else [])
    return None, [flag_tak_dikenal]


# Penentuan lokasi (tingkat orang)
def tentukan_lokasi(kode, adr, W, prov_ok):
    """Kembalikan dict(kode, level, sumber, alt, flags)."""
    flags = []
    if kode and kode in W.level:
        return dict(kode=kode, level=W.level[kode], sumber="kode", alt=[], flags=flags)

    if kode:                                    
        flags.append("kode_tidak_valid")
        n = len(kode)
        if n == 13 and kode[:8] in W.level:
            hit = W.anak(kode[:8], adr["desa"]) if adr["desa"] else None
            if hit:
                return dict(kode=hit, level="desa", sumber="kode_dipulihkan_dari_nama_desa",
                            alt=[], flags=flags + ["kode_dipulihkan"])
            return dict(kode=kode[:8], level="kecamatan", sumber="kode_naik_ke_kecamatan",
                        alt=[], flags=flags + ["kode_naik_induk"])
        if n == 8 and kode[:5] in W.level:
            hit = W.anak(kode[:5], adr["kec"]) if adr["kec"] else None
            if hit:
                return dict(kode=hit, level="kecamatan", sumber="kode_dipulihkan_dari_nama_kecamatan",
                            alt=[], flags=flags + ["kode_dipulihkan"])
            return dict(kode=kode[:5], level="kabupaten", sumber="kode_naik_ke_kabupaten",
                        alt=[], flags=flags + ["kode_naik_induk"])


    if adr["kab"]:
        cands = list(W.kab_by_name.get(adr["kab"].lower(), []))
        sumber_tambah, f2 = "alamat", []
        if len(cands) > 1 and prov_ok:
            sisa = [c for c in cands if c[:2] in prov_ok]
            if len(sisa) == 1:
                cands, f2 = sisa, ["kab_dipilih_dgn_sheet"]
                sumber_tambah = "alamat+sheet"
        if len(cands) == 1:
            kab = cands[0]
            res_kode, res_lvl = kab, "kabupaten"
            if adr["kec"]:
                kc = W.anak(kab, adr["kec"])
                if kc:
                    res_kode, res_lvl = kc, "kecamatan"
                    if adr["desa"]:
                        ds = W.anak(kc, adr["desa"])
                        if ds:
                            res_kode, res_lvl = ds, "desa"
            if not kode or "kode_tidak_valid" in flags:
                flags = flags + ["kab_dari_alamat"]
            return dict(kode=res_kode, level=res_lvl, sumber=sumber_tambah, alt=[], flags=flags + f2)
        if len(cands) > 1:
            return dict(kode=None, level="kabupaten_ambigu", sumber="alamat_ambigu",
                        alt=cands, flags=flags + ["kab_ambigu"])
    return dict(kode=None, level="tidak_diketahui", sumber="-", alt=[],
                flags=flags + ["lokasi_tidak_diketahui"])


# Pipeline pembersihan
def bersihkan(path_kandidat, W, tanggal_acuan):
    info = []
    raw, info_sheet = baca_kandidat(path_kandidat, info)
    log = []                                    

    rows = []
    stat_tgl = defaultdict(int)
    slash_hari_gt12 = slash_bulan_gt12 = 0
    for r in raw.itertuples(index=False):
        fl = []
        idr = _teks(r.id)
        idn = idr.upper() if idr else None
        if idn is None:
            fl.append("id_kosong")
        elif not re.fullmatch(r"K\d{6}", idn):
            fl.append("id_format_tidak_standar")

        jk, f = peta_kategori(r.jk, PETA_JK, lambda t: t.upper(), "jk_variasi", "jk_tidak_dikenal"); fl += f
        nk, f = peta_kategori(r.nikah, PETA_NIKAH, lambda t: re.sub(r"\s+", " ", t.lower()),
                              "nikah_variasi", "nikah_tidak_dikenal"); fl += f
        pd_, f = peta_kategori(r.pend, PETA_PEND, lambda t: re.sub(r"[^a-z0-9]", "", t.lower()),
                               "pend_variasi", "pend_tidak_dikenal"); fl += f

        tgl, fmt = parse_tanggal(r.tgl)
        stat_tgl[(r.sheet, fmt)] += 1
        if fmt in ("dmy-slash", "dmy-dash", "dmy-dot", "iso"):
            fl.append("tgl_teks")
        if fmt == "dmy-slash":
            a, b = [int(x) for x in str(r.tgl).strip().split("/")[:2]]
            slash_hari_gt12 += a > 12
            slash_bulan_gt12 += b > 12
        if fmt == "tidak_valid":
            fl.append("tgl_tidak_valid")

        skor, f = parse_skor(r.skor); fl += f

        try:
            anak = int(float(r.anak)) if not _kosong(r.anak) else np.nan
        except (ValueError, TypeError):
            anak = np.nan

        kode, f = norm_kode(r.kode); fl += f
        la, lo, f = koordinat_baris(r.lat, r.lon); fl += f
        adr = parse_alamat(r.alamat)
        if adr["dsn"]:
            fl.append("alamat_dusun_rt")

        rows.append(dict(sheet=r.sheet, baris=r.baris, id=idn, jk=jk, tgl=tgl, nikah=nk, anak=anak,
                         pend=pd_, skor=skor, alamat=_teks(r.alamat), kode=kode, lat=la, lon=lo,
                         tgl_fmt=fmt, flags=fl, skor_asli=r.skor, jk_asli=r.jk,
                         nikah_asli=r.nikah, pend_asli=r.pend, tgl_asli=r.tgl,
                         kode_asli=r.kode, lat_asli=r.lat, lon_asli=r.lon))
    R = pd.DataFrame(rows)
    R["pid"] = np.where(R.id.notna(), R.id, "__noid_" + R.sheet + "_" + R.baris.astype(str))

    for rr in R.itertuples():
        if "skor_skala_x10" in rr.flags:
            log.append((rr.id, rr.sheet, rr.baris, "skor_kognitif", rr.skor_asli, rr.skor, "Skala x10 dibagi 10"))
        if "koordinat_tertukar" in rr.flags:
            log.append((rr.id, rr.sheet, rr.baris, "latitude/longitude",
                        f"{rr.lat_asli} / {rr.lon_asli}", f"{rr.lat} / {rr.lon}", "Lat & lon ditukar kembali"))
        for fl_, kol, asli in (("skor_tidak_valid", "skor_kognitif", rr.skor_asli),
                               ("tgl_tidak_valid", "tanggal_lahir", rr.tgl_asli),
                               ("jk_tidak_dikenal", "jenis_kelamin", rr.jk_asli),
                               ("nikah_tidak_dikenal", "status_pernikahan", rr.nikah_asli),
                               ("pend_tidak_dikenal", "pendidikan", rr.pend_asli),
                               ("koordinat_tidak_valid", "latitude/longitude", f"{rr.lat_asli} / {rr.lon_asli}")):
            if fl_ in rr.flags:
                log.append((rr.id, rr.sheet, rr.baris, kol, asli, "(kosong)", "Nilai tidak valid dikosongkan"))

    jml_sheet = R.groupby("pid").sheet.nunique()
    tunggal = R[R.pid.map(jml_sheet) == 1]
    tunggal = tunggal[tunggal.kode.notna() & tunggal.kode.isin(W.level)]
    prov_sheet = {}
    for sh, g in tunggal.groupby("sheet"):
        porsi = g.kode.str[:2].value_counts(normalize=True)
        prov_sheet[sh] = set(porsi[porsi >= PORSI_PROVINSI_SHEET].index)

    FIELD = ["jk", "tgl", "nikah", "anak", "pend", "skor", "kode", "alamat", "lat", "lon"]
    g = R.groupby("pid", sort=False)
    first = g[FIELD].first()
    nun = g[FIELD].nunique(dropna=True)
    ukuran = g.size()
    sheets = g.sheet.agg(lambda s: "; ".join(dict.fromkeys(s)))
    baris_asal = g.apply(lambda d: "; ".join(f"{a}:{b}" for a, b in zip(d.sheet, d.baris)), include_groups=False)
    n_sheet = g.sheet.nunique()
    P = first.copy()
    P["sheet_asal"], P["baris_asal"], P["n_salinan"], P["n_sheet"] = sheets, baris_asal, ukuran, n_sheet
    P["flags_baris"] = g.flags.agg(lambda L: sorted({x for f in L for x in f}))
    P["id"] = [None if p.startswith("__noid_") else p for p in P.index]

    konflik = {}
    for fld in FIELD:
        if fld == "alamat":
            continue
        for pid in nun.index[nun[fld] > 1]:
            konflik.setdefault(pid, []).append(fld)
    for pid, flds in konflik.items():
        d = R[R.pid == pid]
        for fld in flds:
            log.append((pid, "; ".join(d.sheet), "; ".join(map(str, d.baris)), fld,
                        " | ".join(map(str, d[fld])), str(P.at[pid, fld]),
                        "Konflik antar salinan: dipakai salinan pertama"))
    for pid in ukuran.index[ukuran > 1]:
        d = R[R.pid == pid]
        log.append((pid, "; ".join(d.sheet), "; ".join(map(str, d.baris)), "(baris)",
                    f"{len(d)} salinan", "1 baris",
                    "Salinan identik digabung" if pid not in konflik else "Salinan digabung (ada konflik)"))

    hasil = []
    for pid, p in P.iterrows():
        adr = parse_alamat(p.alamat)
        prov_ok = prov_sheet.get(p.sheet_asal) if p.n_sheet == 1 else None
        loc = tentukan_lokasi(p.kode if isinstance(p.kode, str) else None, adr, W, prov_ok)
        fl = set(p.flags_baris) | set(loc["flags"])
        if p.n_salinan > 1:
            fl.add("id_ganda")
        if pid in konflik:
            fl.add("konflik_duplikat")
        if loc["level"] not in ("desa",) and "kode_kosong" in fl and not loc["kode"]:
            pass
        lat, lon = p.lat, p.lon
        sumber_pt = None
        
        if not np.isnan(lat):
            if loc["level"] == "desa" and loc["sumber"].startswith("kode"):
                d = haversine(lat, lon, W.lat[loc["kode"]], W.lon[loc["kode"]])
                if d > JARAK_KOORDINAT_MAKS_KM:
                    fl.add("koordinat_menyimpang")
                    log.append((pid, p.sheet_asal, p.baris_asal, "latitude/longitude", f"{lat} / {lon}",
                                f"titik tengah desa {loc['kode']}", f"Koordinat {d:.1f} km dari desa kodenya"))
                    lat = lon = np.nan
        if not np.isnan(lat):
            level, sumber_pt, plat, plon = "koordinat", "koordinat_kandidat", lat, lon
        elif loc["level"] in ("desa", "kecamatan", "kabupaten"):
            level, sumber_pt = loc["level"], f"titik_tengah_{loc['level']}"
            plat, plon = W.lat[loc["kode"]], W.lon[loc["kode"]]
        else:
            level, sumber_pt, plat, plon = loc["level"], "-", np.nan, np.nan

        kode = loc["kode"]
        kolom_kode = {"kode_provinsi": kode[:2] if kode else None,
                      "kode_kabupaten": kode[:5] if kode and len(kode) >= 5 else None,
                      "kode_kecamatan": kode[:8] if kode and len(kode) >= 8 else None,
                      "kode_desa": kode if kode and len(kode) == 13 else None}
        if level == "koordinat" and not kode:
            pass
        hasil.append(dict(pid=pid, kode_wilayah=kode, lokasi_level=level,
                          lokasi_sumber=sumber_pt if level == "koordinat" else loc["sumber"] if loc["sumber"] != "kode" else sumber_pt,
                          lokasi_lat=plat, lokasi_lon=plon,
                          kode_kab_alternatif="|".join(loc["alt"]) if loc["alt"] else None,
                          flags_final=fl, **kolom_kode))
        if "kab_dari_alamat" in loc["flags"] or "kab_ambigu" in loc["flags"] or "kab_dipilih_dgn_sheet" in loc["flags"] \
                or "kode_dipulihkan" in loc["flags"] or "kode_naik_induk" in loc["flags"]:
            ket = ("Kabupaten ambigu: kandidat kab = " + "|".join(loc["alt"])) if loc["alt"] else f"Lokasi: {loc['sumber']}"
            log.append((pid, p.sheet_asal, p.baris_asal, "kode_wilayah", p.kode if isinstance(p.kode, str) else "(kosong)",
                        kode or "(kosong)", ket))
    H = pd.DataFrame(hasil).set_index("pid")
    P = P.join(H)

    P["umur_tahun"] = ((tanggal_acuan - P.tgl).dt.days // 365.25).astype("Int64")
    out_range = P.umur_tahun.notna() & ((P.umur_tahun < UMUR_WAJAR[0]) | (P.umur_tahun > UMUR_WAJAR[1]))
    for pid in P.index[out_range]:
        P.at[pid, "flags_final"] = set(P.at[pid, "flags_final"]) | {"umur_tidak_wajar"}

    P["nama_kabupaten"] = P.kode_kabupaten.map(W.nama)
    P = P.reset_index(drop=True)
    P["catatan_kualitas"] = P.flags_final.map(
        lambda s: "; ".join(sorted(f for f in s if MASALAH.get(f, ("", "", "", "", False))[4])))

    keluar = P.rename(columns={"id": "id_kandidat", "jk": "jenis_kelamin", "tgl": "tanggal_lahir",
                               "nikah": "status_pernikahan", "anak": "jumlah_anak", "pend": "pendidikan",
                               "skor": "skor_kognitif"})
    keluar["tanggal_lahir"] = keluar.tanggal_lahir.dt.date
    COLS = ["id_kandidat", "jenis_kelamin", "tanggal_lahir", "umur_tahun", "status_pernikahan", "jumlah_anak",
            "pendidikan", "skor_kognitif", "alamat", "kode_wilayah", "kode_provinsi", "kode_kabupaten",
            "kode_kecamatan", "kode_desa", "nama_kabupaten", "lokasi_level", "lokasi_sumber", "lokasi_lat",
            "lokasi_lon", "kode_kab_alternatif", "sheet_asal", "baris_asal", "catatan_kualitas"]
    bersih = keluar[COLS].sort_values("id_kandidat", na_position="last").reset_index(drop=True)

    P_flags = P.set_index(P.id.where(P.id.notna(), "__noid_" + P.sheet_asal))["flags_final"]
    long = []
    for rr in R.itertuples():
        pid = rr.pid
        fs = set(rr.flags)
        if pid in P_flags.index:
            fs |= set(P_flags[pid]) if not isinstance(P_flags[pid], pd.Series) else set()
        for f_ in fs:
            long.append((rr.pid, rr.sheet, rr.baris, f_))
    L = pd.DataFrame(long, columns=["pid", "sheet", "baris", "flag"])
    stat = (L.groupby("flag").agg(baris=("baris", "size"), unik=("pid", "nunique")))

    meta = dict(info=info, info_sheet=info_sheet, stat_masalah=stat, stat_tgl=dict(stat_tgl),
                slash_hari_gt12=int(slash_hari_gt12), slash_bulan_gt12=int(slash_bulan_gt12),
                baris_mentah=len(R), orang_unik=len(P), duplikat_digabung=int(len(R) - len(P)),
                konflik=len(konflik), prov_sheet=prov_sheet, log=log, long=L)
    return bersih, P, meta


# Penulisan Excel
FONT = "Arial"
HDR_FILL = PatternFill("solid", fgColor="1F3864")
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _hdr(ws, row, headers, col0=1):
    for j, h in enumerate(headers):
        c = ws.cell(row=row, column=col0 + j, value=h)
        c.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
        c.fill = HDR_FILL
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        c.border = BORDER


def _cell(ws, row, col, val, bold=False, fmt=None, wrap=False, fill=None, color=None, italic=False):
    if isinstance(val, (np.integer,)):
        val = int(val)
    if isinstance(val, (np.floating,)):
        val = None if np.isnan(val) else float(val)
    c = ws.cell(row=row, column=col, value=val)
    c.font = Font(name=FONT, size=10, bold=bold, color=color, italic=italic)
    c.alignment = Alignment(wrap_text=wrap, vertical="top")
    c.border = BORDER
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    return c


def _lebar(ws, lebar):
    for i, w in enumerate(lebar, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def tulis_df(ws, df, start=1, fmt=None, lebar=None, wrap_cols=()):
    fmt = fmt or {}
    _hdr(ws, start, list(df.columns))
    for i, row in enumerate(df.itertuples(index=False), start + 1):
        for j, v in enumerate(row, 1):
            if v is not None and not isinstance(v, (str, _dt.date)) and pd.isna(v):
                v = None
            if isinstance(v, (np.integer,)):
                v = int(v)
            if isinstance(v, (np.floating,)):
                v = float(v)
            c = ws.cell(row=i, column=j, value=v)
            c.font = Font(name=FONT, size=10)
            col = df.columns[j - 1]
            if col in fmt:
                c.number_format = fmt[col]
            if col in wrap_cols:
                c.alignment = Alignment(wrap_text=True, vertical="top")
    if lebar:
        _lebar(ws, lebar)
    ws.freeze_panes = ws.cell(row=start + 1, column=2)
    ws.auto_filter.ref = f"A{start}:{get_column_letter(len(df.columns))}{start + len(df)}"


def tulis_workbook_bersih(path, bersih, meta, args):
    wb = Workbook()
    ws = wb.active
    ws.title = "Kandidat Bersih"
    fmt = {"tanggal_lahir": "yyyy-mm-dd", "skor_kognitif": "0.0", "lokasi_lat": "0.00000", "lokasi_lon": "0.00000"}
    lebar = [11, 9, 12, 8, 15, 8, 10, 9, 52, 15, 9, 10, 11, 15, 22, 17, 26, 11, 11, 14, 18, 14, 50]
    tulis_df(ws, bersih, fmt=fmt, lebar=lebar)

    
    ss = wb.create_sheet("Ringkasan Masalah")
    ss.sheet_view.showGridLines = False
    ss["A1"] = "Ringkasan Masalah Data & Tindakan Pembersihan"
    ss["A1"].font = Font(name=FONT, size=14, bold=True)
    ss["A2"] = (f"Sumber: {Path(args.kandidat).name}  |  Dijalankan: {_dt.date.today():%d %b %Y}  |  "
                f"Prinsip: tidak ada kandidat dihapus; salinan ID ganda digabung; nilai tak pasti dikosongkan/ditandai, bukan ditebak.")
    ss["A2"].font = Font(name=FONT, size=9, italic=True)

    r = 4
    ss.cell(row=r, column=1, value="A. Rekonsiliasi jumlah baris").font = Font(name=FONT, bold=True, size=11)
    r += 1
    _hdr(ss, r, ["Item", "Jumlah", "Keterangan"])
    r += 1
    awal = r
    for _, x in meta["info_sheet"].iterrows():
        _cell(ss, r, 1, f"Baris data sheet '{x.sheet}'")
        _cell(ss, r, 2, int(x.baris_data), fmt="#,##0")
        _cell(ss, r, 3, f"Header di baris {x.baris_header}; baris kosong dibuang: {x.baris_kosong_dibuang}", wrap=True)
        r += 1
    akhir = r - 1
    r_tot = r
    _cell(ss, r, 1, "Total baris mentah", bold=True)
    _cell(ss, r, 2, f"=SUM(B{awal}:B{akhir})", bold=True, fmt="#,##0")
    _cell(ss, r, 3, "")
    r += 1
    r_dup = r
    _cell(ss, r, 1, "Salinan ID ganda yang digabung")
    _cell(ss, r, 2, int(meta["duplikat_digabung"]), fmt="#,##0")
    _cell(ss, r, 3, f"Semua salinan identik setelah normalisasi; konflik nilai: {meta['konflik']}. Orang tidak berkurang.", wrap=True)
    r += 1
    r_exp = r
    _cell(ss, r, 1, "Kandidat unik yang diharapkan", bold=True)
    _cell(ss, r, 2, f"=B{r_tot}-B{r_dup}", bold=True, fmt="#,##0")
    _cell(ss, r, 3, "Total mentah dikurangi salinan ganda")
    r += 1
    r_act = r
    _cell(ss, r, 1, "Baris pada sheet 'Kandidat Bersih'", bold=True)
    _cell(ss, r, 2, "=COUNTA('Kandidat Bersih'!A:A)-1", bold=True, fmt="#,##0")
    _cell(ss, r, 3, "Dihitung langsung dari sheet hasil")
    r += 1
    _cell(ss, r, 1, "Selisih (harus 0)", bold=True)
    _cell(ss, r, 2, f"=B{r_act}-B{r_exp}", bold=True, fmt="#,##0")
    _cell(ss, r, 3, "Bukan 0 berarti ada kandidat hilang/bertambah")
    r += 2

    ss.cell(row=r, column=1, value="B. Daftar masalah, jumlah terdampak, dan tindakan").font = Font(name=FONT, bold=True, size=11)
    r += 1
    _hdr(ss, r, ["Kategori", "Masalah", "Kolom", "Baris mentah terdampak", "Kandidat unik terdampak", "Tindakan", "Di catatan_kualitas?"])
    r += 1
    stat = meta["stat_masalah"]
    urut = sorted(MASALAH.items(), key=lambda kv: (kv[1][0], kv[0]))
    for kode_m, (kat, uraian, kol, tindakan, subst) in urut:
        if kode_m not in stat.index:
            continue
        s = stat.loc[kode_m]
        _cell(ss, r, 1, kat, wrap=True)
        _cell(ss, r, 2, uraian, wrap=True)
        _cell(ss, r, 3, kol, wrap=True)
        _cell(ss, r, 4, int(s.baris), fmt="#,##0")
        _cell(ss, r, 5, int(s.unik), fmt="#,##0")
        _cell(ss, r, 6, tindakan, wrap=True)
        _cell(ss, r, 7, "ya" if subst else "tidak (rutin)", wrap=True)
        r += 1
    r += 1
    ss.cell(row=r, column=1, value="Catatan metode").font = Font(name=FONT, bold=True, size=10)
    r += 1
    for t in [
        "'Baris mentah' menghitung salinan ganda; 'Kandidat unik' menghitung orang. Masalah level orang (mis. kabupaten ambigu) dihitung pada semua salinan barisnya.",
        f"Arah tanggal: dari {sum(v for (sh, f), v in meta['stat_tgl'].items() if f == 'dmy-slash'):,} tanggal berpola dd/mm/yyyy, "
        f"{meta['slash_hari_gt12']:,} punya angka pertama >12 dan {meta['slash_bulan_gt12']} punya angka kedua >12, sehingga dibaca hari-dulu (bukan bulan-dulu).",
        "Tiap sheet berformat berbeda: nama kolom, posisi baris header (sheet 'Timur' header di baris 4), format tanggal, skor, dan kode.",
        "Pengelompokan SMK ke 'SMA/SMK' adalah asumsi. Bila jenjang SMK perlu dibedakan, ubah PETA_PEND di script.",
        "Provinsi yang dicakup tiap sheet dihitung dari data (ID yang hanya ada di satu sheet), dipakai sebagai petunjuk memilih kabupaten bernama kembar: "
        + "; ".join(f"{k}: {', '.join(sorted(v))}" for k, v in meta["prov_sheet"].items()) + ".",
        "Angka pada tabel B adalah hasil pemindaian saat script dijalankan (snapshot); jalankan ulang untuk batch baru.",
    ]:
        c = ss.cell(row=r, column=1, value=t)
        c.font = Font(name=FONT, size=9)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ss.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
        ss.row_dimensions[r].height = 28
        r += 1
    r += 1
    ss.cell(row=r, column=1, value="C. Tingkat ketelitian lokasi pada tabel bersih").font = Font(name=FONT, bold=True, size=11)
    r += 1
    _hdr(ss, r, ["Tingkat lokasi", "Jumlah kandidat", "Persen"])
    r += 1
    idx = {c: i + 1 for i, c in enumerate(bersih.columns)}["lokasi_level"]
    kol = get_column_letter(idx)
    awal_l = r
    for lv in ["koordinat", "desa", "kecamatan", "kabupaten", "kabupaten_ambigu", "tidak_diketahui"]:
        _cell(ss, r, 1, lv)
        _cell(ss, r, 2, f"=COUNTIF('Kandidat Bersih'!{kol}:{kol},A{r})", fmt="#,##0")
        _cell(ss, r, 3, f"=B{r}/B{r_act}", fmt="0.0%")
        r += 1
    _cell(ss, r, 1, "Jumlah", bold=True)
    _cell(ss, r, 2, f"=SUM(B{awal_l}:B{r - 1})", bold=True, fmt="#,##0")
    _cell(ss, r, 3, f"=B{r}/B{r_act}", bold=True, fmt="0.0%")
    _lebar(ss, [26, 52, 18, 16, 16, 62, 16])
    for rr_ in range(1, r + 1):
        ss.row_dimensions[rr_].height = None

    lg = wb.create_sheet("Log Perubahan")
    dflog = pd.DataFrame(meta["log"], columns=["id_kandidat", "sheet", "baris_excel", "kolom", "nilai_asal", "nilai_baru", "alasan"])
    for c in ["nilai_asal", "nilai_baru", "baris_excel", "sheet"]:
        dflog[c] = dflog[c].astype(str)
    tulis_df(lg, dflog, lebar=[11, 18, 16, 20, 30, 30, 55])
    wb.save(path)


# Ukuran galat lokasi
def ringkas(x):
    x = np.asarray(x, dtype=float)
    x = x[~np.isnan(x)]
    if len(x) == 0:
        return dict(n=0, rata2=np.nan, median=np.nan, p90=np.nan, p95=np.nan, p99=np.nan, maks=np.nan)
    return dict(n=len(x), rata2=x.mean(), median=np.median(x), p90=np.percentile(x, 90),
                p95=np.percentile(x, 95), p99=np.percentile(x, 99), maks=x.max())


def ukur_galat(P, W, path_koperasi, path_riwayat, out_path, thresholds=(10, 25, 50, 100)):
    rng = np.random.default_rng(42)
    P = P.copy()
    cen = lambda col, kodes: (kodes.map(W.lat).astype(float), kodes.map(W.lon).astype(float))

    A = P[(P.lokasi_level == "koordinat") & P.kode_kabupaten.notna()].copy()
    B = P[P.kode_desa.notna()].copy()
    B["t_lat"] = B.lokasi_lat
    B["t_lon"] = B.lokasi_lon

    baris = []
    for nama, kol in [("Titik tengah desa", "kode_desa"), ("Titik tengah kecamatan", "kode_kecamatan"),
                      ("Titik tengah kabupaten/kota", "kode_kabupaten"), ("Titik tengah provinsi", "kode_provinsi")]:
        sub = A[A[kol].notna()]
        la, lo = cen(kol, sub[kol])
        d = haversine(sub.lokasi_lat.astype(float), sub.lokasi_lon.astype(float), la, lo)
        baris.append(dict(skenario=f"{nama} vs koordinat kandidat", **ringkas(d)))
    
    la, lo = cen("kode_kabupaten", B.kode_kabupaten)
    d_b = haversine(B.t_lat.astype(float), B.t_lon.astype(float), la, lo)
    baris.append(dict(skenario="Titik tengah kabupaten/kota vs lokasi desa (semua kandidat berkode desa)", **ringkas(d_b)))


    des = W.df[W.df.level == "desa"].copy()
    des["kec"] = des.kode_wilayah.str[:8]
    des["kab"] = des.kode_wilayah.str[:5]
    des["d_kab"] = haversine(des.lat_tengah, des.lon_tengah, des.kab.map(W.lat), des.kab.map(W.lon))
    des["d_kec"] = haversine(des.lat_tengah, des.lon_tengah, des.kec.map(W.lat), des.kec.map(W.lon))
    baris.append(dict(skenario="Referensi: semua desa vs titik tengah kabupatennya (harapan galat bagi kandidat level kabupaten)",
                      **ringkas(des.d_kab)))
    baris.append(dict(skenario="Referensi: semua desa vs titik tengah kecamatannya (harapan galat bagi kandidat level kecamatan)",
                      **ringkas(des.d_kec)))
    tbl_level = pd.DataFrame(baris)

    
    kab = W.df[W.df.level == "kabupaten"][["kode_wilayah", "nama_wilayah"]].rename(
        columns={"kode_wilayah": "kode_kab", "nama_wilayah": "nama"})
    la, lo = cen("kode_kabupaten", A.kode_kabupaten)
    A["g_kab"] = haversine(A.lokasi_lat.astype(float), A.lokasi_lon.astype(float), la, lo)
    ak = A.groupby("kode_kabupaten").g_kab.agg(n_koordinat="size", rata2_km="mean", median_km="median",
                                               p90_km=lambda s: np.percentile(s, 90), maks_km="max")
    rk = des.groupby("kab").d_kab.agg(jumlah_desa="size", ref_rata2_km="mean", ref_p90_km=lambda s: np.percentile(s, 90),
                                       ref_maks_km="max")
    cnt = P.groupby("kode_kabupaten").size().rename("kandidat_total")
    cnt_kab = P[P.lokasi_level == "kabupaten"].groupby("kode_kabupaten").size().rename("kandidat_hanya_level_kab")
    pk = (kab.set_index("kode_kab").join([ak, rk, cnt, cnt_kab]).fillna({"kandidat_hanya_level_kab": 0, "kandidat_total": 0}))
    pk = pk.reset_index().rename(columns={"kode_kab": "kode_kabupaten", "nama": "nama_wilayah"})
    pk = pk.sort_values("rata2_km", ascending=False)

    
    est = []
    for lv, kolkode, ser in [("kabupaten", "kode_kabupaten", des.groupby("kab").d_kab),
                             ("kecamatan", "kode_kecamatan", des.groupby("kec").d_kec)]:
        sub = P[P.lokasi_level == lv]
        if len(sub) == 0:
            continue
        rata = ser.mean()
        p90 = ser.quantile(0.9)
        gab = sub[[kolkode]].join(rata.rename("m"), on=kolkode).join(p90.rename("p"), on=kolkode)
        est.append(dict(tingkat=lv, n_kandidat=len(sub), perkiraan_galat_rata2_km=gab.m.mean(),
                        perkiraan_galat_p90_km=gab.p.mean(), galat_p90_terbesar_km=gab.p.max()))
    tbl_est = pd.DataFrame(est)

    
    tbl_pair, tbl_riw = pd.DataFrame(), pd.DataFrame()
    if path_koperasi:
        K = pd.read_csv(path_koperasi, dtype={"kode_desa": str})
        K = K[K.butuh_manajer.str.lower() == "ya"].copy()
        K["kab"], K["prov"] = K.kode_desa.str[:5], K.kode_desa.str[:2]
        hasil = []
        for cakupan, kc, kk in [("Dalam kabupaten yang sama", "kode_kabupaten", "kab"),
                                ("Dalam provinsi yang sama", "kode_provinsi", "prov")]:
            acc = dict(n_kandidat=0, n_pasang=0, sum_abs=0.0, nearest_beda=0, extra=[], tp={t: 0 for t in thresholds},
                       fn={t: 0 for t in thresholds}, fp={t: 0 for t in thresholds}, sampel=[])
            for kode, ga in A.groupby(kc):
                gk = K[K[kk] == kode]
                if len(gk) == 0:
                    continue
                klat, klon = gk.latitude.values[None, :], gk.longitude.values[None, :]
                for i in range(0, len(ga), 400):
                    ch = ga.iloc[i:i + 400]
                    tl, tn = ch.lokasi_lat.values[:, None].astype(float), ch.lokasi_lon.values[:, None].astype(float)
                    ca = ch.kode_kabupaten.map(W.lat).values[:, None].astype(float)
                    co = ch.kode_kabupaten.map(W.lon).values[:, None].astype(float)
                    dt_ = haversine(tl, tn, klat, klon)
                    dc_ = haversine(ca, co, klat, klon)
                    acc["n_kandidat"] += len(ch)
                    acc["n_pasang"] += dt_.size
                    diff = np.abs(dt_ - dc_)
                    acc["sum_abs"] += diff.sum()
                    flat = diff.ravel()
                    acc["sampel"].append(rng.choice(flat, size=min(20000, flat.size), replace=False))
                    nt, nc = dt_.argmin(1), dc_.argmin(1)
                    acc["nearest_beda"] += int((nt != nc).sum())
                    acc["extra"].append(dt_[np.arange(len(ch)), nc] - dt_[np.arange(len(ch)), nt])
                    for t in thresholds:
                        a_, b_ = dt_ <= t, dc_ <= t
                        acc["tp"][t] += int((a_ & b_).sum())
                        acc["fn"][t] += int((a_ & ~b_).sum())
                        acc["fp"][t] += int((~a_ & b_).sum())
            if acc["n_pasang"] == 0:
                continue
            sm = np.concatenate(acc["sampel"])
            ex = np.concatenate(acc["extra"])
            row = dict(cakupan=cakupan, n_kandidat=acc["n_kandidat"], n_pasang_kandidat_koperasi=acc["n_pasang"],
                       rata2_selisih_jarak_km=acc["sum_abs"] / acc["n_pasang"],
                       p95_selisih_jarak_km=np.percentile(sm, 95),
                       pct_koperasi_terdekat_berubah=acc["nearest_beda"] / acc["n_kandidat"],
                       rata2_tambahan_jarak_bila_ikut_pilihan_titik_kab_km=ex.mean(),
                       p90_tambahan_jarak_km=np.percentile(ex, 90))
            for t in thresholds:
                tp, fn, fp = acc["tp"][t], acc["fn"][t], acc["fp"][t]
                row[f"recall_dalam_{t}km"] = tp / (tp + fn) if tp + fn else np.nan
                row[f"presisi_dalam_{t}km"] = tp / (tp + fp) if tp + fp else np.nan
            hasil.append(row)
        tbl_pair = pd.DataFrame(hasil)

    if path_riwayat and path_koperasi:
        Kall = pd.read_csv(path_koperasi, dtype={"kode_desa": str}).set_index("koperasi_id")
        H = pd.read_csv(path_riwayat)
        H["jarak_km"] = haversine(H.kode_desa_domisili.map(W.lat).astype(float), H.kode_desa_domisili.map(W.lon).astype(float),
                                  H.koperasi_id.map(Kall.latitude).astype(float), H.koperasi_id.map(Kall.longitude).astype(float))

        def grp(x):
            if _kosong(x):
                return "Masih aktif"
            xl = str(x).lower()
            if "jarak" in xl or "jauh" in xl:
                return "Keluar: jarak / lokasi jauh"
            if "transport" in xl:
                return "Keluar: akses transport"
            return "Keluar: alasan lain"
        H["kelompok"] = H.alasan_keluar.map(grp)
        tbl_riw = (H.groupby("kelompok").jarak_km.agg(n="size", rata2_km="mean", median_km="median",
                                                      p25_km=lambda s: s.quantile(.25), p75_km=lambda s: s.quantile(.75),
                                                      p90_km=lambda s: s.quantile(.9)).reset_index())

    
    wb = Workbook()
    ws = wb.active
    ws.title = "Aturan Titik Lokasi"
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Titik lokasi yang dipakai per tingkat ketelitian"
    ws["A1"].font = Font(name=FONT, size=14, bold=True)
    ws["A2"] = "Kolom lokasi_lat / lokasi_lon pada tabel bersih diisi menurut aturan di bawah (urut dari yang paling teliti)."
    ws["A2"].font = Font(name=FONT, size=9, italic=True)
    _hdr(ws, 4, ["Tingkat (lokasi_level)", "Titik yang dipakai", "Syarat / sumber", "Jumlah kandidat", "Persen",
                 "Perkiraan galat jarak (km)"])
    aturan = [
        ("koordinat", "Koordinat kandidat apa adanya", "Lat/lon valid & di Indonesia; lat/lon tertukar dikoreksi; "
         f"diabaikan bila > {JARAK_KOORDINAT_MAKS_KM:.0f} km dari titik tengah desa menurut kodenya", None),
        ("desa", "Titik tengah desa (referensi_wilayah)", "Kode desa valid, atau dipulihkan dari nama desa di alamat", None),
        ("kecamatan", "Titik tengah kecamatan", "Kode berhenti di kecamatan, atau kode desa tak valid yang tak bisa dipulihkan", None),
        ("kabupaten", "Titik tengah kabupaten/kota", "Kode berhenti di kabupaten, atau nama kabupaten di alamat (kode kosong) yang unik", None),
        ("kabupaten_ambigu", "TIDAK ADA titik (kosong)", "Nama kabupaten ada di >1 provinsi dan tak bisa dibedakan; kode alternatif dicatat di kode_kab_alternatif", None),
        ("tidak_diketahui", "TIDAK ADA titik (kosong)", "Tidak ada kode/alamat yang bisa dicocokkan", None),
    ]
    hit = P.lokasi_level.value_counts()
    for i, (lv, titik, syarat, _) in enumerate(aturan, 5):
        _cell(ws, i, 1, lv)
        _cell(ws, i, 2, titik, wrap=True)
        _cell(ws, i, 3, syarat, wrap=True)
        _cell(ws, i, 4, int(hit.get(lv, 0)), fmt="#,##0")
        _cell(ws, i, 5, f"=D{i}/SUM($D$5:$D$10)", fmt="0.0%")
    
    g_desa = next(r_ for r_ in baris if r_["skenario"].startswith("Titik tengah desa vs"))
    g_kec_ref = next(r_ for r_ in baris if "semua desa vs titik tengah kecamatan" in r_["skenario"])
    g_kab_ref = next(r_ for r_ in baris if "semua desa vs titik tengah kabupaten" in r_["skenario"])
    ket = {5: "0 (dianggap benar)",
           6: f"rata-rata {g_desa['rata2']:.1f}, p95 {g_desa['p95']:.1f} (jitter koordinat vs pusat desa)",
           7: f"rata-rata {g_kec_ref['rata2']:.1f}, p90 {g_kec_ref['p90']:.1f}, maks {g_kec_ref['maks']:.1f}",
           8: f"rata-rata {g_kab_ref['rata2']:.1f}, p90 {g_kab_ref['p90']:.1f}, maks {g_kab_ref['maks']:.1f}",
           9: "tidak dapat diukur", 10: "tidak dapat diukur"}
    for i, t in ket.items():
        _cell(ws, i, 6, t, wrap=True)
    _cell(ws, 11, 1, "Jumlah", bold=True)
    _cell(ws, 11, 4, "=SUM(D5:D10)", bold=True, fmt="#,##0")
    _cell(ws, 11, 5, "=SUM(E5:E10)", bold=True, fmt="0.0%")
    _lebar(ws, [22, 36, 62, 16, 10, 50])

    def sheet_df(nama, df, fmt=None, lebar=None, judul=None, catatan=None):
        s = wb.create_sheet(nama)
        r0 = 1
        if judul:
            s["A1"] = judul
            s["A1"].font = Font(name=FONT, size=12, bold=True)
            r0 = 2
            if catatan:
                s["A2"] = catatan
                s["A2"].font = Font(name=FONT, size=9, italic=True)
                r0 = 3
            r0 += 1
        tulis_df(s, df, start=r0, fmt=fmt, lebar=lebar)
        return s

    km = "0.00"
    ren = dict(skenario="Skenario (titik pengganti vs titik acuan)", n="n", rata2="Rata-rata (km)", median="Median (km)",
               p90="P90 (km)", p95="P95 (km)", p99="P99 (km)", maks="Maks (km)")
    sheet_df("Galat Jarak per Tingkat", tbl_level.rename(columns=ren),
             fmt={v: km for k, v in ren.items() if k not in ("skenario", "n")} | {"n": "#,##0"},
             lebar=[78, 9, 14, 12, 10, 10, 10, 10],
             judul="Galat jarak bila kandidat diwakili titik tengah wilayah",
             catatan="Acuan = koordinat kandidat (n kecil di tiap level karena hanya sebagian punya koordinat). Baris 'Referensi' memakai seluruh desa pada referensi_wilayah.")
    sheet_df("Galat per Kabupaten", pk, fmt={c: km for c in pk.columns if c.endswith("_km")} | {"jumlah_desa": "#,##0"},
             lebar=[14, 24, 12, 11, 11, 11, 11, 11, 11, 11, 11, 15, 16],
             judul="Galat titik tengah kabupaten per kabupaten/kota",
             catatan="Kolom *_km awalan ref_ = jarak semua desa referensi ke titik tengah kabupaten; tanpa awalan = kandidat berkoordinat.")
    if len(tbl_est):
        sheet_df("Perkiraan Galat Kandidat", tbl_est, fmt={c: km for c in tbl_est.columns if "km" in c} | {"n_kandidat": "#,##0"},
                 lebar=[14, 12, 22, 22, 22],
                 judul="Perkiraan galat untuk kandidat yang HANYA punya lokasi level kab/kec",
                 catatan="Dihitung dari sebaran desa dalam wilayah masing-masing kandidat (referensi), karena posisi sebenarnya tidak diketahui.")
    if len(tbl_pair):
        fm = {c: "0.0%" for c in tbl_pair.columns if c.startswith(("pct_", "recall", "presisi"))}
        fm |= {c: km for c in tbl_pair.columns if c.endswith("_km")}
        fm |= {"n_kandidat": "#,##0", "n_pasang_kandidat_koperasi": "#,##0"}
        sheet_df("Dampak ke Penempatan", tbl_pair, fmt=fm, lebar=[26] + [16] * (len(tbl_pair.columns) - 1),
                 judul="Dampak bila kandidat berkoordinat diganti titik tengah kabupatennya (koperasi butuh_manajer = ya)",
                 catatan="recall = dari koperasi yang sebenarnya dalam radius R, berapa % tetap terdeteksi; presisi = dari yang terdeteksi dalam R, berapa % benar.")
    if len(tbl_riw):
        sheet_df("Pembanding Riwayat", tbl_riw, fmt={c: km for c in tbl_riw.columns if c.endswith("_km")} | {"n": "#,##0"},
                 lebar=[30, 9, 12, 12, 12, 12, 12],
                 judul="Jarak titik tengah desa domisili ke koperasi pada riwayat penempatan",
                 catatan="Skala pembanding: galat titik tengah kabupaten dibanding jarak yang membedakan manajer bertahan vs keluar.")
    wb.save(out_path)
    return dict(tbl_level=tbl_level, pk=pk, tbl_est=tbl_est, tbl_pair=tbl_pair, tbl_riw=tbl_riw, nA=len(A), nB=len(B))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--kandidat", required=True)
    ap.add_argument("--wilayah", required=True)
    ap.add_argument("--koperasi")
    ap.add_argument("--riwayat")
    ap.add_argument("--out-dir", default="hasil")
    ap.add_argument("--tanggal-acuan", default=None, help="YYYY-MM-DD untuk hitung umur (default: hari ini)")
    ap.add_argument("--lewati-galat", action="store_true", help="lewati bagian (b)")
    args = ap.parse_args()

    out = Path(args.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    acuan = pd.Timestamp(args.tanggal_acuan) if args.tanggal_acuan else pd.Timestamp(_dt.date.today())

    W = Wilayah(args.wilayah)
    bersih, P, meta = bersihkan(args.kandidat, W, acuan)
    bersih.to_csv(out / "kandidat_bersih.csv", index=False, encoding="utf-8")
    tulis_workbook_bersih(out / "kandidat_bersih.xlsx", bersih, meta, args)

    print(f"Baris mentah      : {meta['baris_mentah']:,}")
    print(f"Kandidat unik     : {meta['orang_unik']:,}  (salinan digabung: {meta['duplikat_digabung']:,}, konflik: {meta['konflik']})")
    print(f"Tabel bersih      : {len(bersih):,} baris -> {out / 'kandidat_bersih.csv'}")
    print("Tingkat lokasi    :", bersih.lokasi_level.value_counts().to_dict())
    for m in meta["info"]:
        print("PERINGATAN:", m)

    if args.koperasi and not args.lewati_galat:
        g = ukur_galat(P, W, args.koperasi, args.riwayat, out / "galat_lokasi.xlsx")
        print(f"Galat lokasi      : n koordinat={g['nA']:,}, n desa+={g['nB']:,} -> {out / 'galat_lokasi.xlsx'}")


if __name__ == "__main__":
    main()
