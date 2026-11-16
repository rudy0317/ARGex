# ARGex — FTTH Acceptance Test Report Generator

Aplikasi web lokal berbasis Streamlit untuk mengautomasi penyusunan laporan Excel **Network Assurance Acceptance Test Form FTTH (`SPN-CMP-NA-P02-F02`)** beserta arsip foto yang sudah di-rename per lokasi Distribution Point (DP).

---

## Prasyarat

- **Python 3.12+** (saat instalasi di Windows, pastikan centang **"Add python.exe to PATH"**)
- Template Excel resmi di:
  `Template Reporting/SPN-CMP-NA-P02-F02 - Network Assurance Acceptence Test Form FTTH_ai.xlsx`
- Dependencies Python (tercantum di `requirements.txt`):
  - `streamlit==1.51.0`
  - `openpyxl==3.1.5`
  - `Pillow>=10.0.0,<12.0.0`

---

## Cara Menjalankan di Local

### 1. Cara Cepat (Rekomendasi)
Double-click file **`run.bat`** atau jalankan dari terminal:

```bat
run.bat
```

Script `run.bat` akan otomatis:
1. Mengecek instalasi Python.
2. Membuat virtual environment `.venv` jika belum ada.
3. Menginstall dependencies dari `requirements.txt` (hanya pada setup pertama, ditandai dengan `.venv\.deps_ok`).
4. Menjalankan aplikasi di `http://localhost:8501`.

Untuk menghentikan aplikasi, tutup jendela terminal `run.bat` atau tekan `Ctrl+C`.

---

### 2. Cara Manual (PowerShell)

```powershell
# 1. Buat virtual environment (jika belum ada)
python -m venv .venv

# 2. Aktifkan virtual environment
Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned
.\.venv\Scripts\Activate.ps1

# 3. Install dependencies (jika belum)
pip install -r requirements.txt

# 4. Jalankan web UI
streamlit run app.py --server.port 8501 --browser.gatherUsageStats false
```

Atau jalankan langsung tanpa aktivasi venv:

```powershell
.\.venv\Scripts\python.exe -m streamlit run app.py --server.port 8501 --browser.gatherUsageStats false
```

---

### 3. Mode CLI (Opsional, Tanpa Browser)

Untuk menjalankan batch scan langsung via terminal menggunakan konfigurasi di `rules.json`:

```powershell
.\.venv\Scripts\python.exe main.py
```

Opsi override input/target:

```powershell
.\.venv\Scripts\python.exe main.py --input "./Folder Aset" --target DP
```

---

## Cara Pakai Aplikasi (Web UI)

1. Buka browser ke `http://localhost:8501`.
2. Siapkan folder foto per kode DP (contoh: `LTS010504`) dengan **7 foto** yang sudah di-rename menjadi **`1` sampai `7`** (misal `1.jpg`–`7.jpg`).
   - File lain di dalam folder yang tidak bernama `1`–`7` (seperti `LINE_ALBUM_...`) akan otomatis diabaikan.
3. Pilih/upload folder DP langsung di UI (mendukung pemilihan folder langsung maupun file `.zip`).
4. Periksa tabel kelengkapan slot `1`–`7` per DP.
5. Download hasil laporan `.xlsx` atau bundle `.zip` (Excel + folder foto ter-rename).

### Mapping Slot Foto (`1`–`7`)

| Nomor | Kategori | Kolom di Sheet `Captured Devices 01` |
| :---: | :--- | :--- |
| `1` | Output RK | `J–M` |
| `2` | Input DP | `N–Q` |
| `3` | Output DP | `R–U` |
| `4` | Loop DP | `V–Y` |
| `5` | Basetray DP | `Z–AC` |
| `6` | DP | `AD–AG` |
| `7` | Structure | `AH–AK` |

---

## Struktur Project

```text
.
├── app.py                  # Web UI Streamlit
├── main.py                 # Entrypoint CLI batch scan
├── run.bat                 # Launcher otomatis Windows (venv + install + run)
├── rules.json              # Konfigurasi mapping slot, regex kode DP, dan path default
├── requirements.txt        # Daftar library Python
├── src/                    # Modul scanner & Excel exporter
└── Template Reporting/     # Master template Excel resmi (.xlsx)
```

---

## Troubleshooting

- **`Activate.ps1 cannot be loaded because running scripts is disabled`**:
  Jalankan `Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned` di PowerShell sebelum aktivasi `.venv`, atau pakai `run.bat`.
- **Update `requirements.txt` tidak terinstall oleh `run.bat`**:
  Hapus file `.venv\.deps_ok` lalu jalankan `run.bat` lagi agar pip menginstall ulang dependencies terbaru.
- **Port `8501` sudah dipakai**:
  Jalankan manual dengan port lain, misalnya `--server.port 8502`.
