# Jalankan Backend FastAPI dan Frontend Vite sekaligus
$root = Split-Path -Parent $MyInvocation.MyCommand.Path

Write-Host "Menyalakan Backend FastAPI di http://127.0.0.1:8000 ..." -ForegroundColor Cyan
Start-Process powershell -ArgumentList "-NoExit", "-Command", "cd '$root\backend'; .\.venv\Scripts\python.exe -m uvicorn main:app --reload --port 8000"

Write-Host "Menyalakan Frontend Vite di http://localhost:5173 ..." -ForegroundColor Green
Start-Process powershell -ArgumentList "-NoExit", "-Command", "cd '$root\frontend'; npm.cmd run dev"
