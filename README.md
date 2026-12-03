# Pembersihan dan Penempatan Kandidat Manajer

Dua script yang dijalankan berurutan:

```
data mentah → bersihkan_kandidat.py → kandidat_bersih.xlsx → tempatkan_kandidat.py → penempatan_kandidat.xlsx
```

**Kebutuhan:** Python 3.10+ dan `pip install pandas numpy scipy openpyxl xlsxwriter`

## 1. bersihkan_kandidat.py

Menyatukan semua sheet kandidat menjadi satu tabel bersih. Tidak ada kandidat yang dihapus; hanya salinan ID ganda yang digabung, dan nilai yang tidak pasti ditandai, bukan ditebak.

```
python bersihkan_kandidat.py --kandidat kandidat_manajer_batch_nov2026.xlsx \
    --wilayah referensi_wilayah.csv --koperasi koperasi.csv --out-dir hasil
```

Output: `kandidat_bersih.xlsx` (tabel bersih, ringkasan masalah, log perubahan), `kandidat_bersih.csv`, dan `galat_lokasi.xlsx`.

## 2. tempatkan_kandidat.py

Menempatkan kandidat ke koperasi `butuh_manajer = ya`.

```
python tempatkan_kandidat.py --kandidat kandidat_bersih.xlsx --koperasi koperasi.csv \
    --riwayat riwayat_penempatan.csv --wilayah referensi_wilayah.csv \
    --out hasil/penempatan_kandidat.xlsx
```

**Aturan:** satu koperasi satu manajer; tidak lintas provinsi; prioritas perempuan menikah, laki-laki menikah, perempuan belum menikah, laki-laki belum menikah (skor tertinggi dahulu); setiap kandidat mendapat koperasi kosong terdekat dalam batas jarak.

**Batas jarak** dihitung otomatis dari riwayat (hasil batch ini: 30 km), atau tetapkan sendiri dengan `--maks-km`.

**Opsi:** `--cerai-mati menikah|belum`, `--verifikasi`, `--tanpa-sensitivitas`.

Output: Excel berisi hasil penempatan, kandidat tidak ditempatkan beserta alasannya, dan ringkasan per provinsi.

## Hasil

24.000 kandidat: 19.628 ditempatkan, 4.372 tidak.

## Asumsi dan catatan

- Cerai Mati dihitung sebagai "menikah".
- Skor kosong diurutkan terakhir dalam kelompoknya.
