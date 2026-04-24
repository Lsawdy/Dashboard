# Dashboard Sharing Notes

## Jalankan Dashboard

```powershell
streamlit run "Test (3).py"
```

Atau gunakan entrypoint yang lebih aman untuk deployment:

```powershell
streamlit run streamlit_app.py
```

## Jalankan Backend API

Backend ini berguna kalau hasil analisis mau di-share ke tim lain, dipanggil dari aplikasi internal, atau dihubungkan ke workflow lain.

```powershell
uvicorn dashboard_api:app --reload
```

Endpoint utama:

- `GET /health`
  untuk cek apakah backend aktif
- `POST /analyze`
  upload file `.xlsx` dan backend akan mengembalikan ringkasan project dalam format JSON

## Jalankan dengan Docker

Docker cocok kalau dashboard mau dipakai di komputer/server kantor tanpa user melihat atau menjalankan kode Python manual.

Build image:

```powershell
docker build -t ktt-project-costing-dashboard .
```

Jalankan container:

```powershell
docker run -d --name ktt-dashboard -p 8501:8501 ktt-project-costing-dashboard
```

Buka dashboard:

```text
http://localhost:8501
```

Jika dijalankan di server kantor, user lain bisa membuka:

```text
http://IP-SERVER-KANTOR:8501
```

Alternatif dengan Docker Compose:

```powershell
docker compose up -d
```

Catatan keamanan: file Excel proyek tidak dimasukkan ke image Docker. User tetap upload file melalui dashboard agar data project tidak ikut tersebar di image.

## Struktur File

- `dashboard_frontend.py`
  Frontend Streamlit dan tampilan dashboard.
- `dashboard_backend.py`
  Backend pengolahan data, normalisasi, metrics, insight, prioritas follow-up, dan data quality check.
- `dashboard_api.py`
  Backend API ringan untuk hasil analisis dalam format JSON.
- `streamlit_app.py`
  Entry point untuk deploy Streamlit.
- `Dockerfile`
  Konfigurasi container untuk menjalankan dashboard.
- `docker-compose.yml`
  Cara paling mudah menjalankan dashboard di server dengan Docker Compose.
- `.dockerignore`
  Menghindari file cache dan data Excel proyek masuk ke image Docker.
- `requirements.txt`
  Dependency local run dan deployment.

## Share ke Streamlit Cloud

1. Upload folder ini ke GitHub.
2. Pilih `streamlit_app.py` sebagai main file.
3. Streamlit Cloud akan membaca `requirements.txt` otomatis.

## Nilai Tambah untuk Finance / Accounting / Project Control

Dashboard ini sekarang tidak hanya menampilkan grafik, tetapi juga:

- ringkasan eksekutif yang bisa dibawa ke atasan,
- prioritas tindak lanjut per item,
- data quality check,
- insight spesifik dataset / proyek,
- export JSON untuk sharing lintas tim.
