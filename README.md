# Buat Evidence

Tool untuk mengubah folder screenshot evidence testing menjadi satu file Excel (`.xlsx`). Setiap folder/kelompok foto menjadi satu sheet, lengkap dengan urutan dan tata letak gambar otomatis.

## Isi

| File | Fungsi |
|---|---|
| `buat_evidence.py` | Script utama (Python) |
| `buat-evidence.bat` | Launcher Windows: cek Python, pasang library, lalu jalankan script |

## Kebutuhan

- Windows
- Python 3 ([python.org/downloads](https://www.python.org/downloads/))
- Library `openpyxl` dan `pillow` (dipasang otomatis oleh `.bat` saat pertama kali dijalankan, perlu internet)

## Cara pakai

Simpan kedua file dalam satu folder (atau `buat_evidence.py` di folder induk `.bat`), lalu pilih salah satu:

1. **Klik dua kali** `buat-evidence.bat` yang diletakkan di dalam folder evidence.
2. **Seret** folder evidence ke atas `buat-evidence.bat`.
3. **Command line:**
   ```bat
   buat-evidence.bat "C:\path\ke\folder-evidence"
   buat-evidence.bat "C:\path\ke\folder-evidence" --out "D:\hasil\evidence.xlsx"
   ```

Hasil default: `<nama-folder>.xlsx` di folder induk dari folder evidence. Gunakan `--out` untuk lokasi lain.

## Struktur folder yang dikenali

```
folder-evidence/
├── Opening - OM/            # atau nama berawalan "opening" / "omo"
├── Email/                   # sheet "Email"
├── BRAPO/
│   ├── (foto referensi)
│   ├── EXECUTE/
│   └── INQUIRY/
├── ETP/
│   ├── SOF-1.png
│   ├── DOF-1.png
│   ├── forex before.png
│   ├── forex after.png
│   ├── staff profile.png
│   └── trds-meta.txt        # opsional, isi sheet TRDS Request
└── (folder lain berisi foto)  # tiap folder menjadi sheet sendiri
```

Format gambar: `.png`, `.jpg`, `.jpeg`, `.webp`, `.bmp`, `.gif`. Gambar diurutkan berdasarkan angka pertama di nama file (`1.png`, `2.png`, `10.png`).

### Aturan pemetaan ke sheet

| Sumber | Sheet |
|---|---|
| Folder `opening*` / `omo*`, atau foto lepas di root | `Opening - OM` |
| Foto lepas di root yang namanya mengandung `flag` | `Flag Riplay` |
| Foto lepas di root berawalan `email` + isi folder `Email` | `Email` |
| `BRAPO/` subfolder berisi `EXECUTE` | `BRAPO - EXECUTE` |
| `BRAPO/` subfolder berisi `INQUIRY` | `BRAPO INQUIRY` |
| `BRAPO/` subfolder lain | `BRAPO` |
| `ETP/` file berawalan `SOF-` / `DOF-` | `ETP - SOF` / `ETP - DOF` |
| `ETP/` nama mengandung `forex` + `before` / `after` | `ETP limit Forex Before` / `After` |
| `ETP/` nama mengandung `staff` / `profile` | `ETP Profile Staff` |
| `ETP/` file lainnya | Satu sheet per file (nama dari nama file) |
| Folder lain berisi foto | Satu sheet per folder |

Urutan sheet: `Opening - OM`, `Flag Riplay`, folder lain (alfabetis), lalu ETP, BRAPO, Email, dan seterusnya.

Catatan: nama sheet maksimal 31 karakter, karakter `[ ] : * ? / \` diganti spasi, dan nama kembar otomatis diberi akhiran angka (` 2`, ` 3`, ...).

## Tata letak gambar

- **Opening**: gambar disusun dalam grid 6 kolom per baris dengan lebar seragam, tinggi mengikuti rasio asli.
- **Portal**: gambar ditumpuk ke bawah dengan ukuran asli (piksel).
- Pemilihan otomatis berdasarkan nama sheet (mis. `Opening`, `promo`, `octopay`, `my account` → opening; `ETP`, `BRAPO`, `Email`, `forex` → portal). Untuk sheet lain: lebar median gambar ≤ 1400 px → opening, selain itu portal.
- Rasio gambar dikunci (tidak melar).

## Sheet TRDS Request (opsional)

Buat file `trds-meta.txt` di folder `ETP/` atau di root folder evidence, format `Kolom: nilai` per baris:

```
Date Opening Account: 2026-12-08
Transaction ID: 123456
Test Script: TS-001
RQID: ...
CCY: USD
Amount: 1000
FM Connect: ...
Deal Number: ...
Segmentasi: retail
SOF: ...
DOF: ...
CIF: ...
```

- Kolom yang valid: `Date Opening Account`, `Transaction ID`, `Test Script`, `RQID`, `CCY`, `Amount`, `FM Connect`, `Deal Number`, `Segmentasi`, `SOF`, `DOF`, `CIF`.
- Tanggal ditulis `YYYY-MM-DD` atau `YYYY/MM/DD`.
- `Segmentasi` otomatis diubah ke huruf kapital.
- Baris dengan kolom tidak dikenal atau nilai kosong diabaikan.

## Output di konsol

```
FOLDER=C:\...\folder-evidence
Opening - OM: 12 gambar
ETP - SOF: 3 gambar
...
EXCEL=C:\...\folder-evidence.xlsx
```

Jika ada file yang tidak dimasukkan, daftarnya muncul di bagian `Tidak dimasukkan:`.

## Pemecahan masalah

| Pesan | Penyebab / solusi |
|---|---|
| `File buat_evidence.py tidak ada...` | Letakkan `.py` satu folder dengan `.bat` atau di folder atasnya |
| `Python belum terpasang` | Install Python 3, centang "Add to PATH" |
| `Gagal memasang library` | Cek koneksi internet, atau jalankan `pip install openpyxl pillow` manual |
| `... bukan folder evidence` | Folder tidak berisi foto atau subfolder yang dikenali; jalankan di folder yang benar |
| `Tidak ada foto di ...` | Tidak ada gambar yang ditemukan |
| `Nama sheet bentrok` | Terlalu banyak sheet dengan nama sama (lebih dari 98) |
