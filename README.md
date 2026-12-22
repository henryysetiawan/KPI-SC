# OPPO Service Center — KPI V8.6 Automation

Sistem Python (`pandas` & `openpyxl`) untuk menggabungkan, membersihkan,
memvalidasi, dan menghasilkan laporan KPI bulanan HR dan Technical Support.

## Struktur

```text
data_raw/
output/
src/process_kpi.py
requirements.txt
.gitignore
README.md
```

## Persiapan

```bash
pip install -r requirements.txt
```

Masukkan file bulanan ke `data_raw/`, lalu jalankan:

```bash
python src/process_kpi.py
```

Contoh dengan file/perioda eksplisit:

```bash
python src/process_kpi.py --month 2026-01 --hr "data_raw/Data Karyawan 2026-01.xlsx" --ts "data_raw/KPI TS - 2026-01.xlsx"
```

Script mencari `Employee Code HR` atau `Employee ID`, menormalkan ID menjadi
huruf kapital tanpa spasi, mendeteksi duplikasi pada HR dan TS, serta mencatat
baris yang tidak cocok pada sheet `Selisih Data`.

Aturan file input:

- HR: sheet `Data Karyawan`
- TS: sheet yang memuat nama `50 Monthly`, `40 SST`, dan `10 SIGN RATE GKM`
- Sheet `40 SST` dibaca dari baris header ke-4 (`header=3`)

Seluruh angka kosong atau bernilai `-`, `N/A`, `null`, dan `N/A` disimpan sebagai
sel kosong agar tidak menghasilkan error rumus Excel.
