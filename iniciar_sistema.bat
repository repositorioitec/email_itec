@echo off
title Sistema Outlook IMAP - Webmail (outlook.itec)
echo ========================================================
echo  Iniciando Sistema de Gerenciamento de Email (IMAP/SMTP)
echo  Endereco: http://outlook.itec
echo ========================================================
echo.

if not exist node_modules (
  echo Instalando dependencias necessarias...
  call npm install
)

echo Iniciando servidor Node.js...
start "" /B node server.js
timeout /t 2 /nobreak >nul

set TARGET_URL=http://localhost:4000
powershell -NoProfile -Command "try { Invoke-WebRequest -Uri 'http://outlook.itec/api/server-boot-id' -UseBasicParsing -TimeoutSec 2 | Out-Null; exit 0 } catch { exit 1 }"
if %ERRORLEVEL% EQU 0 (
  set TARGET_URL=http://outlook.itec
) else (
  powershell -NoProfile -Command "try { Invoke-WebRequest -Uri 'http://outlook.itec:4000/api/server-boot-id' -UseBasicParsing -TimeoutSec 2 | Out-Null; exit 0 } catch { exit 1 }"
  if %ERRORLEVEL% EQU 0 set TARGET_URL=http://outlook.itec:4000
)

echo Abrindo o navegador em %TARGET_URL% ...
start "" "%TARGET_URL%"
