# Project Costing Control Center

Project Costing Control Center adalah dashboard berbasis Streamlit untuk membaca, merangkum, dan menganalisis data costing project secara lebih cepat dan terstruktur. File Excel costing dapat langsung diproses menjadi ringkasan finansial, status biaya, tab analisis, dan insight tindak lanjut tanpa perlu menata ulang data secara manual di Excel.

## Fungsi Utama

- menampilkan total budget, total actual, harga jual, selisih budget, dan margin proyek
- menandai item penting seperti `Overbudget`, `Unplanned Cost`, `Budget Parkir`, `Saving Confirmed`, dan `STOP`
- mendukung dataset `package-based` dan `non-package`
- menyediakan workflow `Upload Workbook`, `Costing Worksheet`, dan `Project Archive`
- menyimpan histori project agar dashboard dan worksheet dapat dibuka kembali

## Menjalankan Aplikasi

Jalankan perintah berikut dari folder `Dashboard`:

```powershell
streamlit run streamlit_app.py
```

Setelah itu, Streamlit akan membuka aplikasi melalui browser.

## Alur Penggunaan

### 1. Upload Workbook

Gunakan alur ini jika data costing sudah tersedia dalam file Excel.

1. Buka aplikasi.
2. Pilih `Upload Workbook`.
3. Unggah file `.xlsx`.
4. Sistem akan membaca struktur data, menjalankan normalisasi, lalu menampilkan dashboard analisis secara otomatis.

### 2. Costing Worksheet

Gunakan alur ini jika data ingin diinput langsung ke dalam sistem.

1. Pilih `Costing Worksheet`.
2. Isi `Kode Project`, `Nama Project`, dan `Status`.
3. Lengkapi tabel costing.
4. Klik `Analyze` untuk memproses data dan membuka dashboard.

### 3. Project Archive

Gunakan alur ini untuk membuka kembali project yang sudah pernah diproses.

1. Pilih `Project Archive`.
2. Cari project berdasarkan nama atau kode.
3. Gunakan aksi yang tersedia, seperti `Open Dashboard`, `Open Table`, atau `Download Excel`.

## Tab Dashboard

- `Ringkasan Keuangan`: menjelaskan indikator utama dan posisi finansial project
- `Management Decision`: menampilkan area biaya yang perlu perhatian manajerial
- `Comparison Project`: membandingkan hasil antarproject
- `Insight & Tindak Lanjut`: menampilkan catatan analitis dan action board
- `Material vs Jasa`: menunjukkan komposisi biaya material dan jasa
- `PO & Dokumen`: menampilkan data pendukung pembelian dan dokumen
- `Data Lengkap`: menampilkan rincian hasil olahan sistem

Untuk dataset `package-based`, sistem juga menampilkan tab analisis paket agar hubungan antara item paket dan komponennya tetap terbaca tanpa double counting.

## Rumus Utama

Dashboard menggunakan beberapa rumus inti berikut:

- `Extended BP = Qty x BP`
- `Extended Actual = Qty Actual x Actual`
- `Extended Unit Price = Qty x Unit Price`
- `Selisih Budget = Total Budget - Total Actual`
- `Margin Proyek = Harga Jual - Total Actual`

Karena itu, hasil analisis sangat dipengaruhi oleh kualitas data sumber, terutama pada nilai `Qty`, `BP`, `Qty Actual`, `Actual`, dan `Unit Price`.

## File Utama

- `streamlit_app.py`: entry point aplikasi Streamlit
- `dashboard_frontend.py`: tampilan, layout, dan interaksi antarmuka
- `dashboard_backend.py`: logika pembacaan data, perhitungan, dan ringkasan analisis
- `costing_normalizer.py`: normalisasi dataset costing dan pembentukan workbook olahan
- `project_library_store.json`: penyimpanan library project
- `dashboard_action_tracker.json`: penyimpanan data insight dan tindak lanjut

## Dependensi

File `requirements.txt` pada folder ini disusun untuk kebutuhan aplikasi Streamlit utama. Jika ada workflow atau aplikasi lain di luar alur Streamlit ini, dependensinya dapat dikelola terpisah sesuai kebutuhan.

Install dependensi dengan:

```powershell
pip install -r requirements.txt
```

## Deployment

Untuk deployment melalui Streamlit Community Cloud, gunakan file utama berikut:

```text
streamlit_app.py
```

Pastikan hanya file dan data yang memang aman untuk dibagikan yang ikut dimasukkan ke repository atau lingkungan deployment.

## Catatan

- gunakan file Excel dengan struktur costing yang konsisten agar hasil analisis lebih akurat
- jangan unggah file rahasia ke lingkungan publik tanpa persetujuan internal
- jika tampilan belum berubah setelah update, jalankan ulang Streamlit dan refresh browser
