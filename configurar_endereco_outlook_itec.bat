@echo off
title Configurar endereco http://outlook.itec
echo ========================================================
echo  Configurador de Endereco Local: http://outlook.itec
echo ========================================================
echo.
echo Este script adiciona "127.0.0.1 outlook.itec" no arquivo
echo hosts do Windows para abrir o webmail em http://outlook.itec.
echo.

net session >nul 2>&1
if %ERRORLEVEL% NEQ 0 (
  echo Solicitando permissao de Administrador...
  powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
  exit /b
)

powershell -NoProfile -Command "$hosts = \"$env:SystemRoot\System32\drivers\etc\hosts\"; $content = Get-Content -Path $hosts -Raw -ErrorAction SilentlyContinue; if ($content -notmatch '(?m)^\s*127\.0\.0\.1\s+outlook\.itec\b') { Add-Content -Path $hosts -Value \"`r`n127.0.0.1 outlook.itec\"; Write-Host 'Endereco http://outlook.itec configurado com sucesso!' } else { Write-Host 'Endereco http://outlook.itec ja estava configurado!' }"
ipconfig /flushdns >nul
echo.
echo Pronto! Agora voce pode acessar o sistema pelo endereco:
echo   http://outlook.itec
echo.
pause
