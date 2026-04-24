# Deploy Dashboard dengan Docker

Panduan ini dipakai kalau dashboard ingin diberikan ke pihak kantor sebagai link web internal, tanpa membagikan folder atau kode ke user biasa.

## 1. File yang Dibutuhkan

Pastikan folder dashboard berisi file berikut:

```text
Dockerfile
docker-compose.yml
.dockerignore
requirements.txt
streamlit_app.py
dashboard_frontend.py
dashboard_backend.py
dashboard_api.py
Logo KTT.png
```

File Excel project tidak perlu dimasukkan ke image Docker. User akan upload file lewat dashboard.

## 2. Install Docker Desktop

Di komputer/server kantor:

1. Install Docker Desktop dari website Docker.
2. Buka Docker Desktop sampai statusnya `Running`.
3. Buka PowerShell.

Cek Docker:

```powershell
docker --version
docker compose version
```

## 3. Masuk ke Folder Dashboard

```powershell
cd "C:\Users\widya louisa\Downloads\Intern PT Kresna Karya Teknologi\Dashboard"
```

## 4. Ubah Password Dashboard

Buka `docker-compose.yml`, lalu ganti:

```yaml
KTT_DASHBOARD_PASSWORD: "ganti-password-kantor"
```

Contoh:

```yaml
KTT_DASHBOARD_PASSWORD: "KTT-Finance-2026"
```

## 5. Build Image Docker

```powershell
docker compose build
```

Proses ini akan membuat image:

```text
ktt-project-costing-dashboard:latest
```

## 6. Jalankan Dashboard

```powershell
docker compose up -d dashboard
```

Buka dashboard:

```text
http://localhost:8501
```

Kalau dijalankan di server kantor, user lain bisa akses:

```text
http://IP-SERVER:8501
```

Contoh:

```text
http://192.168.1.20:8501
```

## 7. Login dan Upload File

1. Buka link dashboard.
2. Masukkan nama user.
3. Masukkan password yang diset di `docker-compose.yml`.
4. Upload file Excel costing.
5. Dashboard akan menampilkan KPI, insight, PO, comparison, LVP, dan data quality check.

## 8. Riwayat Upload

Riwayat upload disimpan di:

```text
data/dashboard_upload_history.sqlite
```

Folder `data/` dibuat otomatis oleh Docker Compose melalui volume:

```yaml
./data:/app/data
```

Artinya, kalau container direstart, riwayat upload tetap tersimpan.

## 9. Jalankan API Backend Opsional

Kalau kantor ingin hasil analisis dalam format JSON:

```powershell
docker compose up -d api
```

Cek API:

```text
http://localhost:8000/health
```

Endpoint analisis:

```text
POST http://localhost:8000/analyze
```

Upload file `.xlsx`, API akan mengembalikan ringkasan project dalam format JSON.

## 10. Stop Dashboard

```powershell
docker compose down
```

Kalau ingin menjalankan lagi:

```powershell
docker compose up -d dashboard
```

## 11. Update Dashboard Setelah Ada Perubahan Kode

Jika kode dashboard diperbarui:

```powershell
docker compose down
docker compose build --no-cache
docker compose up -d dashboard
```

Jika API juga dipakai:

```powershell
docker compose up -d dashboard api
```

## 12. Cara Menjelaskan ke Kantor

Kalimat aman:

> Dashboard ini tidak perlu dibagikan sebagai folder kode ke user. Dashboard dijalankan di server kantor menggunakan Docker, lalu user cukup membuka link internal melalui browser, login, dan upload file Excel. Kode tetap berada di server, sedangkan user hanya memakai dashboard.

