#!/bin/sh
cd /app || exit 1
pip install --no-cache-dir -r requirements.txt
exec uvicorn app.main:app --host 0.0.0.0 --port 8000
