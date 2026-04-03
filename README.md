# 📦 PO Order Management System

> Dashboard manajemen Purchase Order berbasis Excel — dibangun dengan Python xlsxwriter.  
> Mengelola 478 order dalam workflow manufaktur Jepang dengan multi-sheet dashboard.

![Status](https://img.shields.io/badge/status-done-brightgreen)
![Language](https://img.shields.io/badge/language-Python-blue)
![Output](https://img.shields.io/badge/output-Excel%20Dashboard-217346)
![Orders](https://img.shields.io/badge/orders-478-orange)

---

## 🎯 Latar Belakang

Lingkungan manufaktur dengan supplier Jepang membutuhkan sistem tracking PO yang:
- Bisa menampilkan status setiap order secara real-time
- Mengikuti format yang familiar dengan tim Jepang (tanggal, status, kode)
- Tidak memerlukan software khusus — cukup Excel
- Bisa di-generate ulang dari data mentah setiap kali ada update

**Sebelumnya:** tracking manual di Excel biasa — tidak ada formula, sering mismatch  
**Sesudahnya:** dashboard otomatis dengan formula, warna status, dan summary chart

---

## ✨ Fitur Dashboard

- 📊 **Summary Sheet** — ringkasan total PO, status breakdown, nilai total
- 📋 **Orders Sheet** — 478 baris data order dengan formatting kondisional
- 🔍 **Filter & Sort** — auto-filter di setiap kolom
- 🎨 **Color Coding** — status order dibedakan dengan warna (Open/In Progress/Closed/Overdue)
- 📈 **Chart** — chart sederhana status distribusi
- 🔢 **Formula otomatis** — kalkulasi lead time, aging, dan total nilai

---

## 📊 Struktur Sheet

```
PO_Management.xlsx
├── 📋 Summary          ← Ringkasan eksekutif + chart
├── 📦 Orders           ← Data 478 PO lengkap
├── 📅 Delivery Track   ← Tracking tanggal kirim vs jadwal
├── 📊 Reports          ← Analisis per supplier / part
└── ⚙️ Config           ← Lookup table: supplier, status codes
```

### Kolom Utama (Sheet: Orders)

| Kolom | Keterangan |
|-------|------------|
| PO Number | Nomor PO unik |
| Supplier | Nama supplier Jepang |
| Part Number | Kode part |
| Description | Deskripsi item |
| Qty Ordered | Jumlah order |
| Qty Received | Jumlah sudah diterima |
| Unit Price | Harga satuan (JPY) |
| Total Value | Total nilai PO |
| Order Date | Tanggal PO dibuat |
| Due Date | Tanggal jatuh tempo |
| Status | Open / In Progress / Closed / Overdue |
| Lead Time | Hari antara order & due date (formula) |
| Aging | Hari sejak order date (formula) |
| Remarks | Catatan tambahan |

---

## ⚙️ Instalasi

```bash
# Install dependencies
pip install xlsxwriter openpyxl

# Atau jika tidak ada admin rights:
pip install xlsxwriter openpyxl --user
```

---

## 🚀 Cara Penggunaan

### Generate dashboard baru dari data CSV/Excel mentah

```bash
python scripts/generate_dashboard.py \
  --input data/orders_raw.csv \
  --output PO_Management.xlsx
```

### Update dashboard yang sudah ada

```bash
python scripts/update_orders.py \
  --existing PO_Management.xlsx \
  --new-data data/new_orders.csv
```

### Jalankan langsung (hardcoded path)

```bash
python scripts/generate_dashboard.py
# Edit path di dalam script sesuai kebutuhan
```

---

## 🎨 Color Coding Status

| Status | Warna | Hex |
|--------|-------|-----|
| Open | Biru muda | `#DEEAF1` |
| In Progress | Kuning | `#FFF2CC` |
| Closed | Hijau | `#E2EFDA` |
| Overdue | Merah | `#FCE4D6` |

---

## 🔧 Troubleshooting

| Masalah | Penyebab | Solusi |
|---------|----------|--------|
| File Excel corrupt saat dibuka | openpyxl + xlsxwriter conflict | Gunakan **hanya xlsxwriter** untuk generate; openpyxl hanya untuk baca |
| Formula tidak kalkulasi | Excel setting "Manual Calculation" | File → Options → Formulas → Automatic |
| Tanggal tampil sebagai angka | Format cell salah | Script sudah set `num_format` = `'YYYY-MM-DD'` |
| Encoding nama Jepang rusak | Encoding file CSV | Simpan CSV dengan UTF-8 BOM: `encoding='utf-8-sig'` |

### Pelajaran Penting: openpyxl vs xlsxwriter

> Proyek ini awalnya pakai openpyxl untuk semuanya — generate DAN baca.
> Ini menyebabkan file corrupt karena openpyxl tidak sempurna menangani
> semua fitur Excel (chart, conditional formatting kompleks).
>
> **Solusi final:**
> - **xlsxwriter** → untuk GENERATE file Excel baru (lebih stabil, fitur lengkap)
> - **openpyxl** → untuk BACA data dari file Excel yang sudah ada

---

## 📁 Struktur Repo

```
06-po-order-management/
├── README.md
├── scripts/
│   ├── generate_dashboard.py  # Script utama generate dashboard
│   └── update_orders.py       # Update data order yang sudah ada
└── docs/
    └── column-reference.md    # Referensi kolom dan format data
```

> ⚠️ Data order asli (478 PO) tidak disertakan karena bersifat confidential.

---

*Part of [Budhi's AI Engineer Portfolio](https://github.com/budhi/ai-portfolio)*
