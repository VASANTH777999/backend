@echo off
title Backend API [port 8000]
cd /d "%~dp0"

echo.
echo  ── Backend API (Local Dev) ──────────────────────────────
echo.

set AWS_ENDPOINT_URL=http://localhost:4566
set AWS_ACCESS_KEY_ID=testing
set AWS_SECRET_ACCESS_KEY=testing
set AWS_DEFAULT_REGION=ap-south-1
set SQS_QUEUE_URL=http://localhost:4566/123456789012/DRL-DOCUMENT-AI-DEV
set S3_BUCKET_NAME=drl-document-ai-dev
set DB_CONNECTION_STRING=localhost
set DB_USERNAME=root
set DB_PASSWORD=
set DB_SCHEMA=document_processing

echo  AWS_ENDPOINT_URL  = %AWS_ENDPOINT_URL%
echo  SQS_QUEUE_URL     = %SQS_QUEUE_URL%
echo  S3_BUCKET_NAME    = %S3_BUCKET_NAME%
echo  DB (localhost)    = %DB_SCHEMA% [will start without DB if MySQL not running]
echo.
echo  Starting uvicorn on http://0.0.0.0:8000 ...
echo.

venv\Scripts\uvicorn main:app --host 0.0.0.0 --port 8000

pause
