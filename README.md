# DeckStudio — Excel to PowerPoint AI Generator

Web app untuk mengubah file Excel (`.xlsx` / `.xlsm`) format bebas & multi-sheet menjadi file PowerPoint (`.pptx`) 16:9 profesional dengan **Native PowerPoint Charts** yang tetap bisa diedit di PowerPoint.

## Fitur Utama
- **Smart Excel Parser**: Otomatis mendeteksi kop/judul di baris atas, *merged cells*, multi-sheet, dan mengabaikan baris *Total* ganda agar agregasi angka 100% akurat.
- **Alur 2-Tahap**:
  1. Upload Excel + **Prompt Box Opsional** (dengan preset cepat) + pilihan **5 Tema Profesional**, **Bahasa Output**, **Warna Aksen**, dan **Logo**.
  2. **Preview Outline & Revisi**: Tinjau mini preview slide 16:9, edit teks/tipe chart langsung, atau revisi lewat **Chat Revisi** sebelum download `.pptx`.
- **AI Engine (Akun Google Anda via Gemini API)**:
  - Menggunakan SDK resmi `google-genai` (Interactions API, default model `gemini-4-hydrogen`).
  - Jika `GEMINI_API_KEY` belum diisi, aplikasi tetap berjalan menggunakan **Smart Local Mode** agar langsung bisa dicoba.

---

## Cara Pasang Akun Google (Gemini API Key)

1. Buka [Google AI Studio — API Keys](https://aistudio.google.com/apikey) dan login dengan akun Google Anda.
2. Klik **Create API key**, lalu salin kuncinya.
3. Salin file `backend/.env.example` menjadi `backend/.env`:
   ```env
   GEMINI_API_KEY=masukkan_api_key_anda_di_sini
   GEMINI_MODEL=gemini-4-hydrogen
   ```
4. Restart server backend. Indikator di pojok kanan atas web akan berubah menjadi **Gemini Active**.

---

## Cara Menjalankan di Lokal

### 1. Backend (Python FastAPI)
```powershell
cd backend
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m uvicorn main:app --reload --port 8000
```

### 2. Frontend (React + Vite)
```powershell
cd frontend
npm.cmd install
npm.cmd run dev
```

Buka browser ke: `http://localhost:5173`

### File Excel Contoh untuk Uji Coba
File contoh multi-sheet tersedia di `sample_data/Laporan_Penjualan_2026.xlsx` (dibuat lewat `sample_data/generate_sample.py`).
