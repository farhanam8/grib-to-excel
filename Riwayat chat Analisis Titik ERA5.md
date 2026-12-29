# Riwayat chat: Analisis Titik ERA5

Rangkuman percakapan pengembangan aplikasi pengolah data ERA5 (dulu "GRIB ke Excel"), urut sesuai waktu. Setiap bagian berisi permintaan dan jawaban atau perubahan yang dibuat.

Kode terakhir: `grib_ke_excel.py`, juga tersimpan di Project "Bikin Aplikasi" (`claude/era5-analisis-titik/`).

---

## 1. Membaca GRIB di Python

**Permintaan:** Unduhan ERA5 format NetCDF terlalu besar, ingin pakai GRIB tapi belum tahu cara membacanya.

**Jawaban:** Tetap pakai xarray, tambah engine cfgrib (berbasis ecCodes).

```bash
conda install -c conda-forge cfgrib
```

```python
import xarray as xr
ds = xr.open_dataset("era5.grib", engine="cfgrib")
```

Kalau file mencampur variabel instan dan akumulasi (error `multiple values for unique key`):

```python
ds = xr.open_dataset("era5.grib", engine="cfgrib",
                     backend_kwargs={"filter_by_keys": {"stepType": "instant"}})
# atau
import cfgrib
dss = cfgrib.open_datasets("era5.grib")
```

Catatan: file `.idx` boleh dihapus, variabel akumulasi bisa punya dimensi `time` + `step`, dan cara paling efektif memperkecil file adalah membatasi `area` saat request di CDS.

---

## 2. Membuat aplikasi GRIB ke Excel

**Permintaan:** Aplikasi yang menerjemahkan isi GRIB ke Excel. Kalau isinya u10 dan v10, keluarannya kecepatan dan arah angin. Pengguna memasukkan koordinat, lalu dipakai grid terdekat.

**Hasil:** Aplikasi Streamlit `grib_ke_excel.py`.
- Grid terdekat dihitung dengan haversine; opsi lewati grid kosong (misalnya gelombang di darat).
- Kamus terjemahan variabel: u/v jadi kecepatan dan arah (arah datang, konvensi meteorologi), K ke °C, Pa ke hPa, m ke mm, kelembapan relatif dari t2m + d2m, dan lainnya.
- Mode akumulasi ERA5 (per jam) dan ERA5-Land (sejak 00 UTC).
- Excel: sheet Data, Ringkasan (formula), Info, Data mentah (opsional). Gaya polos Century Gothic, tanpa freeze pane.

---

## 3. Cara menjalankan

**Permintaan:** Cara menjalankan `streamlit run`.

**Jawaban:** Diketik di terminal (Anaconda Prompt atau Command Prompt), bukan di Python.

```bash
cd /d D:\grib_app
pip install -r requirements.txt
streamlit run grib_ke_excel.py
```

Browser terbuka di `http://localhost:8501`. Hentikan dengan `Ctrl + C`. Kalau `pip` atau `streamlit` tidak dikenali, pakai `python -m pip ...` atau `python -m streamlit run ...`.

---

## 4. Jalan tanpa memasang library di laptop

**Permintaan:** Supaya library tidak memakan penyimpanan laptop, misalnya lewat GitHub.

**Jawaban:** Unggah `grib_ke_excel.py` dan `requirements.txt` ke repo GitHub, lalu:
- **Streamlit Community Cloud** (share.streamlit.io): deploy dari repo, dapat link `.streamlit.app`. Batas memori sekitar 690 MB s.d. 2,7 GB, harus pakai mode Unggah. Batas unggah bisa dinaikkan lewat `.streamlit/config.toml` (`[server] maxUploadSize = 1000`).
- **GitHub Codespaces:** mesin Linux di browser, gratis 120 core hours dan 15 GB per bulan. Cocok untuk file besar; matikan codespace setelah dipakai.

---

## 5. Proses GRIB lambat

**Permintaan:** File 11 MB (u10 + v10 per jam 2021 s.d. 2026) lama sekali diproses.

**Penyebab:** Lamanya ditentukan jumlah message (~95 ribu), bukan ukuran file. xarray/cfgrib membongkar seluruh peta di tiap message.

**Perbaikan:**
- Tahap 1: membaca lewat ecCodes, hanya mengambil satu nilai per message.
- Tahap 2: jalur cepat GRIB1 simple packing yang mengurai header sendiri. File serupa turun dari 29 detik ke 1,3 detik. Format lain tetap lewat ecCodes.
- Spinner diganti progress bar berpersentase.

---

## 6. Grafik otomatis dan windrose

**Permintaan:** Grafik per tahun kalau datanya banyak, otomatis per jam/hari/bulan kalau sedikit. Tambah arah angin dalam bentuk windrose.

**Hasil:**
- Resolusi otomatis: per jam (s.d. 7 hari), per hari (s.d. 4 bulan), per bulan (s.d. 3 tahun), per tahun.
- Garis rata-rata + pita persentil 10 s.d. 90; batang total untuk hujan; periode tidak lengkap ditandai.
- Windrose 16 atau 8 sektor, kelas kecepatan gaya WRPLOT, persen angin tenang, saring per musim/bulan/tahun.
- Sheet Windrose di Excel dengan formula COUNTIFS.

---

## 7. Unduh grafik dan pilih rentang

**Permintaan:** Grafik dan windrose bisa diunduh, dan bisa memilih rentang, misalnya September 2025 s.d. April 2026.

**Hasil:** Pemilih rentang per bulan atau per tanggal. Tombol unduh PNG (matplotlib, latar putih, judul, legenda, catatan sumber dan grid, label bulan Indonesia).

---

## 8. Windrose di atas peta

**Permintaan:** Windrose ditempel di peta supaya terlihat arah angin dari titik itu.

**Hasil:** Tab "Di atas peta" (interaktif dan PNG) dengan panah utara, skala jarak, atribusi peta. Pilihan arah tujuan angin, peta dasar, dan panjang kelopak.

**Revisi:** Windrose dipusatkan di **koordinat input** (bukan grid), grid asal nilai ditandai titik hitam. Ditambah slider kepekatan kelopak supaya peta di bawahnya terlihat, dan garis tepi kelopak dipertegas.

---

## 9. Ganti nama dan dukungan NetCDF

**Permintaan:** Judul jangan "GRIB ke Excel" karena aplikasi juga mengolah NC dan keluarannya tidak hanya Excel.

**Hasil:**
- Judul menjadi **Analisis Titik ERA5** (konstanta `JUDUL_APLIKASI`). Nama file tetap `grib_ke_excel.py` supaya link Streamlit Cloud tidak berubah.
- Mendukung NetCDF CDS baru (`valid_time`, `pressure_level`), ZIP CDS berisi file instant + accum, format lama dengan `expver`, data int16 terkemas.
- Tebakan akumulasi ERA5-Land untuk NetCDF dari pola data.
- `requirements.txt` bertambah `xarray` dan `netCDF4`.

---

## 10. Windrose berbeda dengan WRPLOT

**Pertanyaan:** Data sama, tapi windrose aplikasi berbeda dengan gambar WRPLOT (utara dan timur lebih dominan di WRPLOT).

**Penjelasan:**
- Gambar WRPLOT memakai **arah tujuan**, aplikasi memakai **arah datang**, jadi terbalik 180°. Polanya cocok setelah diputar.
- WRPLOT memakai 8 sektor, aplikasi 16 sektor, sehingga persentase per kelopak WRPLOT kira-kira dua kali lipat.
- Rumus Excel yang sering keliru: `=DEGREES(ATAN2(v,u))` menghasilkan arah tujuan. Arah datang yang benar: `=MOD(DEGREES(ATAN2(-v10,-u10)),360)`.
- Persentase tenang berbeda (3,7% dan 1,64%) kemungkinan karena periode atau interval data yang tidak persis sama.

**Perubahan:** Pilihan arah datang/tujuan berlaku untuk semua windrose, judul mencantumkan konvensinya, arah dominan ditulis "dari ..., ke ...", persen tenang di legenda, label persen lebih terbaca.

**Kesimpulan pengguna:** Data WRPLOT memang arah tujuan, jadi hasilnya konsisten.

---

## 11. Tulisan "API KEY REQUIRED" di peta

**Masalah:** PNG windrose di peta penuh tulisan "API KEY REQUIRED".

**Penyebab:** Tile CARTO sekarang mewajibkan API key dan mengirim gambar pengganti.

**Perbaikan:** Sumber peta diganti ke Esri Light Gray (bawaan), OpenStreetMap, dan citra satelit Esri dengan label. Ditambah deteksi tile pengganti dan sumber cadangan otomatis.

---

## 12. Citra satelit Google dengan label

**Permintaan:** Pilihan citra satelit Google Earth berlabel.

**Hasil:** Opsi "Google satelit + label" lewat **Google Map Tiles API resmi** (perlu API key sendiri, billing aktif, Map Tiles API di-enable). Key bisa disimpan di Secrets Streamlit Cloud sebagai `GOOGLE_MAPS_API_KEY`. Atribusi Google otomatis, tile Google tidak di-cache, fallback ke Esri kalau gagal. Key terlihat di browser, jadi wajib dibatasi ke Map Tiles API dan diberi kuota harian.

---

## 13. Tabel pratinjau berhalaman

**Permintaan:** Pratinjau data ikut rentang waktu, dengan pilihan 10, 100, 1000 baris, dan tombol ke halaman berikutnya.

**Hasil:**
- Pemilih rentang menjadi "Rentang data" dan berlaku untuk grafik, windrose, dan tabel.
- Baris per halaman 10 / 100 / 1.000 / 10.000 / Semua, isian nomor halaman, tombol Awal / Sebelumnya / Berikutnya / Akhir, kolom No. berlanjut, kolom "Waktu (WIB)".
- Kembali ke halaman 1 setiap rentang atau jumlah baris diganti.

---

## 14. Memindahkan konteks ke chat lain

Ringkasan, kode, dan requirements disimpan di Project "Bikin Aplikasi":
- `claude/era5-analisis-titik-README.md`
- `claude/era5-analisis-titik/grib_ke_excel.py`
- `claude/era5-analisis-titik/requirements.txt`

Untuk melanjutkan, buka chat baru di project itu dan minta Claude membaca README dan kodenya terlebih dahulu.

---

## requirements.txt terakhir

```
streamlit>=1.60
eccodes
xarray
netCDF4
pandas
numpy
openpyxl
plotly
matplotlib
```

## Belum diuji dengan data asli

Server peta asli (Esri, OpenStreetMap, Google) dan file NetCDF unduhan CDS asli baru diuji memakai data dan server tiruan.
