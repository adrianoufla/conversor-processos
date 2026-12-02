@echo off
title Instalador - Conversor de Processos para Markdown
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0arquivos\instalar.ps1"
if errorlevel 1 pause
