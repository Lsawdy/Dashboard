# Dashboard Costing Proyek

Dashboard ini dibuat untuk membantu melihat kondisi proyek dari sisi biaya dengan lebih cepat. File Excel proyek bisa langsung di-upload ke dashboard, lalu data akan dibaca dan disesuaikan agar bisa ditampilkan dalam bentuk ringkasan, grafik, dan insight tindak lanjut.

## Dashboard Ini Bisa Dipakai Untuk Apa

- melihat total budget, actual, harga jual, dan margin proyek
- melihat item yang overbudget, saving, unplanned cost, dan status `STOP`
- melihat ringkasan per kategori seperti `2 Unit Panel MVP 6,6KV`, `2 Unit Panel LVP 65kA, 4Pole`, `Pekerjaan Jasa`, dan `Others`
- melihat data material, jasa, PO, dan dokumen pendukung
- mencatat tindak lanjut di tab `Insight & Tindak Lanjut`

## Cara Menjalankan Dashboard

Jalankan perintah ini dari folder `Dashboard`:

```powershell
streamlit run streamlit_app.py
```

Setelah itu browser akan membuka dashboard secara otomatis.

## Cara Menggunakan

1. Buka dashboard.
2. Upload file Excel costing proyek.
3. Dashboard akan membaca file dan menyesuaikan data secara otomatis.
4. Setelah data berhasil dibaca, semua tab dashboard akan tampil.

Catatan:
- file mentah bisa langsung di-upload
- tidak perlu menjalankan file Python biasa seperti `python streamlit_app.py`
- yang benar adalah `streamlit run streamlit_app.py`

## Format Data Yang Paling Aman

Dashboard ini paling cocok untuk file costing yang strukturnya mirip dengan dataset proyek yang sudah dipakai sebelumnya, misalnya:

- ada kolom deskripsi item
- ada nilai budget
- ada nilai actual
- ada harga jual atau unit price
- ada kategori / jenis item
- ada status seperti `OK`, `PAS`, atau `STOP`

Kalau ada item paketan, dashboard akan mencoba membaca paket dan komponennya secara otomatis.

## Tab Di Dashboard

### Ringkasan Keuangan
Menampilkan angka utama proyek seperti total budget, total actual, harga jual, selisih budget, dan margin proyek.

### Management Decision
Menampilkan item prioritas yang perlu perhatian lebih cepat, terutama item yang berisiko pada biaya atau realisasi.

### Comparison Project
Menampilkan perbandingan data proyek bila diperlukan.

### Insight & Tindak Lanjut
Menampilkan tabel insight yang bisa di-edit langsung untuk memantau status tindak lanjut.

### Material vs Jasa
Menampilkan ringkasan item material dan jasa supaya lebih mudah dibaca dari sisi operasional dan biaya.

### PO & Dokumen
Menampilkan informasi pembelian, PO, dan dokumen yang berhasil terbaca dari file.

### Data Lengkap
Menampilkan data hasil olahan dashboard agar pengguna bisa melihat isi dataset secara lebih detail.

## File Penting Di Folder Ini

- `streamlit_app.py`
  file utama untuk menjalankan dashboard

- `dashboard_frontend.py`
  mengatur tampilan dashboard

- `dashboard_backend.py`
  mengatur proses baca file, pembersihan data, perhitungan, dan ringkasan

- `dashboard_action_tracker.json`
  menyimpan perubahan status tindak lanjut dari dashboard

- `dashboard_upload_history.sqlite`
  menyimpan riwayat upload file

## Catatan Penting

- jangan upload file proyek yang bersifat rahasia ke tempat publik
- kalau tampilan tidak berubah setelah ada update, jalankan ulang Streamlit
- kalau ada file baru dengan format mirip dataset sebelumnya, dashboard biasanya bisa langsung membaca tanpa perlu buat kode baru

## Jika Terjadi Error

Beberapa hal yang bisa dicek:

- pastikan menjalankan dengan `streamlit run streamlit_app.py`
- pastikan file Excel tidak rusak
- pastikan struktur kolom utama masih ada
- coba upload ulang file
- kalau perlu, tutup lalu jalankan ulang dashboard

## Ringkasnya

Dashboard ini dibuat supaya tim bisa lebih cepat memahami kondisi costing proyek tanpa harus membaca Excel secara manual satu per satu.
