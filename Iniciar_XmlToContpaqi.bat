@echo off
title XmlToContpaqi
if exist "%~dp0bin\Actualizado\XmlToContpaqi.exe" (
    start "" "%~dp0bin\Actualizado\XmlToContpaqi.exe"
    exit /b
)
if exist "%~dp0bin\Release\net8.0-windows\XmlToContpaqi.exe" (
    start "" "%~dp0bin\Release\net8.0-windows\XmlToContpaqi.exe"
) else (
    start "" "%~dp0bin\Debug\net8.0-windows\XmlToContpaqi.exe"
)
