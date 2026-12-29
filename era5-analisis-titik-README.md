# Analisis Titik ERA5 (ringkasan pengembangan)

Aplikasi Streamlit untuk mengolah data ERA5 / ERA5-Land pada satu titik koordinat. Kode lengkap ada di `claude/era5-analisis-titik/grib_ke_excel.py`, daftar library di `claude/era5-analisis-titik/requirements.txt`.

Dokumen ini dipakai sebagai titik awal kalau pengembangan dilanjutkan di chat lain. Status terakhir: 14 Desember 2026.

---

## Deploy

- Di-deploy ke **Streamlit Cloud** dari repo GitHub pengguna. File utama `grib_ke_excel.py`. Nama file sengaja tidak diganti supaya link aplikasi tetap sama.
- Update = unggah ulang file yang berubah ke repo (Add file > Upload files), Streamlit Cloud deploy ulang otomatis.
- Opsional: Secrets Streamlit Cloud `GOOGLE_MAPS_API_KEY = "..."` untuk peta Google.
- Batas unggah bisa dinaikkan lewat `.streamlit/config.toml`: `[server] maxUploadSize = 1000`.
- Judul aplikasi: konstanta `JUDUL_APLIKASI = "Analisis Titik ERA5"`.

## requirements.txt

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

---

## Fitur saat ini

**Masukan.** GRIB, NetCDF (.nc), dan ZIP unduhan CDS, bisa dicampur. Format dikenali dari isi file (`jenis_file`). Mode unggah atau path di komputer.

**Pembacaan GRIB.** `baca_titik_grib`: jalur cepat untuk GRIB1 simple packing (format ERA5 CDS) yang mengurai header sendiri dan hanya mengambil satu nilai per message. ecCodes dipakai sekali per kombinasi variabel/level/grid, dan untuk GRIB2 atau packing lain. File u10+v10 per jam 2021 s.d. 2026 (~95 ribu message, 11 MB) turun dari 29 detik ke 1,3 detik.

**Pembacaan NetCDF.** `baca_titik_nc` lewat xarray. Mendukung format CDS baru (`valid_time`, `pressure_level`), ZIP berisi file instant + accum, format lama dengan dimensi `expver` (ERA5 + ERA5T digabung), dan data int16 terkemas.

**Pemilihan grid.** Grid terdekat dari koordinat input (haversine). Opsi "Lewati grid kosong" memakai grid berisi terdekat kalau grid terdekat bernilai kosong (contoh: gelombang di darat). Peringatan kalau input di luar cakupan data.

**Terjemahan variabel** (`terjemahkan`, kamus `KONVERSI`):
- u/v jadi kecepatan (m/s), arah (°, konvensi meteorologi = arah datang), dan 8 mata angin. Pasangan: u10/v10, u100/v100, u10n/v10n, u/v per level tekanan.
- K ke °C, Pa ke hPa, m ke mm (hujan), J/m² ke W/m², fraksi awan ke %, dll.
- Kelembapan relatif dari t2m + d2m (rumus Magnus).
- Akumulasi: mode Otomatis / Per jam (ERA5) / Sejak 00 UTC (ERA5-Land). GRIB ditebak dari step, NetCDF ditebak dari pola data (`tampak_kumulatif`).
- Zona waktu UTC/WIB/WITA/WIT.

**Rentang data.** Pilih per bulan atau per tanggal. Berlaku untuk grafik, windrose, dan tabel pratinjau. Excel tetap berisi seluruh data.

**Grafik deret waktu.** Resolusi otomatis: per jam (s.d. 7 hari), per hari (s.d. 4 bulan), per bulan (s.d. 3 tahun), per tahun. Garis rata-rata + pita persentil 10 s.d. 90; batang total untuk hujan. Periode kurang lengkap (<90%) ditandai segitiga / batang pucat. Unduh PNG (matplotlib, latar putih, label bulan Indonesia).

**Windrose.**
- 16 atau 8 sektor, 6 kelas kecepatan gaya WRPLOT (0,5 / 2,1 / 3,6 / 5,7 / 8,8 / 11,1 m/s), tenang < 0,5 m/s.
- Pilihan **Arah datang** (standar) atau **Arah tujuan** (diputar 180°). Judul selalu mencantumkan konvensinya.
- Saring tambahan per musim (DJF/MAM/JJA/SON) atau bulan.
- Tab **Diagram** dan **Di atas peta**. Windrose peta berpusat di **koordinat input** (titik merah), grid ERA5 asal nilai = titik hitam. Slider panjang kelopak (km) dan kepekatan kelopak (%).
- Peta dasar: Peta abu-abu (Esri, bawaan), Peta jalan (OpenStreetMap), Citra satelit (Esri + label), Google satelit + label (Google Map Tiles API resmi, perlu API key, fallback ke Esri kalau gagal).
- Unduh PNG diagram dan PNG peta (panah utara, skala, atribusi). PNG dibuat saat tombol diklik.

**Tabel pratinjau.** Baris per halaman 10 / 100 / 1.000 / 10.000 / Semua, nomor halaman, tombol Awal / Sebelumnya / Berikutnya / Akhir, kolom No. berlanjut antarhalaman.

**Excel** (gaya profil C "Data Kerja", Century Gothic 10, tanpa freeze pane):
- Data (AutoFilter), Ringkasan (formula COUNT/AVERAGE/MIN/MAX/SUM + frekuensi 8 arah), Windrose (tabel 16 arah x kelas kecepatan dengan COUNTIFS, arah datang), Info (grid terpilih, konversi tiap kolom, catatan), Data mentah (opsional).

---

**Excel untuk AERMET** (`tabel_aermet`, `buat_excel_aermet`, ditambahkan 29 Desember 2026). File terpisah, satu sheet, untuk impor Excel di AERMET View (diubah jadi SAMSON). Kolom: Tahun, Bulan, Hari, Jam, Tutupan Awan (tenth), Temperatur, Humidity, Tekanan permukaan (mb), Arah Angin, Kecepatan Angin, Ceiling Height (cbh), Precipitation, Radiasi Matahari (Wh/m²). Mengikuti rentang data terpilih, lengkap per hari, jam 0-23 atau 1-24. cbh kosong (tanpa awan) diisi 77777 (bisa dimatikan), nilai hilang lainnya dibiarkan kosong. cbh dikecualikan dari "Lewati grid kosong". Diuji dengan GRIB tiruan, belum diimpor ke AERMET View asli.

## Menjalankan di komputer sendiri

```powershell
python -m pip install -r requirements.txt
python -m streamlit run grib_ke_excel.py
```

---

## Keputusan penting dan alasannya

- **Arah angin.** Rumus: `arah = (270 - atan2(v, u)) mod 360` = arah datang. Windrose WRPLOT pengguna ternyata memakai arah tujuan, makanya terlihat terbalik 180°. Rumus Excel arah datang yang benar: `=MOD(DEGREES(ATAN2(-v10,-u10)),360)`. Persentase 8 sektor kira-kira dua kali 16 sektor.
- **CARTO tidak dipakai** karena sekarang mewajibkan API key (tile berisi tulisan "API KEY REQUIRED"). Ada deteksi tile pengganti: semua tile identik dan bergambar dianggap gagal, lalu pindah ke sumber cadangan. Tile laut polos tetap diterima.
- **Google** hanya lewat Map Tiles API resmi (createSession `mapType: satellite`, `layerTypes: [layerRoadmap]`, `overlay: false`). Tile Google tidak di-cache. Atribusi "Google Maps | <copyright dari viewport>". API key terlihat di browser pada peta interaktif, jadi harus dibatasi ke Map Tiles API + kuota harian.
- **Pita grafik** persentil 10 s.d. 90, karena rentang min-maks per tahun hampir selalu 0 s.d. puncak dan tidak informatif.
- Excel ditulis dengan formula sungguhan, diverifikasi `recalc.py` (0 error).

## Belum diuji dengan data asli

Peta asli (Esri, OSM, Google) dan NetCDF unduhan CDS asli hanya diuji dengan data/server tiruan dari lingkungan pengembangan. Kalau muncul error, minta pengguna kirim pesan error atau `print(ds)`.

## Lokasi uji pengguna

Koordinat yang sering dipakai: -0,0643 LS, 110,1409 BT (Kalimantan Barat), data u10+v10 per jam 2015/2016 s.d. 2026.
