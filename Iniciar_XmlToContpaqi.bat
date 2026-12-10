@echo off
setlocal EnableDelayedExpansion
title XmlToContpaqi
set "ROOT=%~dp0"
set "PROJECT=%ROOT%XmlToContpaqi.csproj"
set "EXE="
set "DOTNET=%ROOT%.build-tools\dotnet\dotnet.exe"
if not exist "%DOTNET%" set "DOTNET=dotnet"
if exist "%ROOT%.build-tools\dotnet\dotnet.exe" (
    set "DOTNET_CLI_HOME=%ROOT%.build-tools\cli"
    set "NUGET_PACKAGES=%ROOT%.build-tools\packages"
    set "DOTNET_SKIP_FIRST_TIME_EXPERIENCE=1"
)

rem Iniciar la version actual tras las mejoras del Contabilizador, el control de contabilizacion por UUID, el visor XML y el importador de empresas de CONTPAQi.
rem Elegir la compilacion mas reciente, incluidas las hechas mientras otra version estaba abierta.
for /f "usebackq delims=" %%F in (`powershell -NoProfile -Command "$best = Get-ChildItem -LiteralPath '%ROOT%bin' -Filter XmlToContpaqi.exe -Recurse -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTimeUtc -Descending | Select-Object -First 1; if ($best) { $best.FullName }"`) do set "EXE=%%F"

set "BUILD_REQUIRED=1"
if defined EXE (
    rem El TXT y la interfaz deben salir del codigo actual, no de una version anterior.
    powershell -NoProfile -Command "$exe = Get-Item -LiteralPath '%EXE%'; $latest = [datetime]::MinValue; foreach ($pattern in @('*.cs', '*.csproj', 'UI\*.cs', 'Services\*.cs', 'Models\*.cs', 'tools\*.ps1', 'Iniciar_XmlToContpaqi.bat')) { foreach ($file in (Get-ChildItem -Path (Join-Path '%ROOT%' $pattern) -File -ErrorAction SilentlyContinue)) { if ($file.LastWriteTimeUtc -gt $latest) { $latest = $file.LastWriteTimeUtc } } }; if ($latest -le $exe.LastWriteTimeUtc) { exit 0 } else { exit 1 }"
    if not errorlevel 1 set "BUILD_REQUIRED="
)

if defined BUILD_REQUIRED (
    set "SDK="
    for /f "delims=" %%S in ('"%DOTNET%" --list-sdks 2^>nul') do set "SDK=1"
    if not defined SDK (
        echo Hay mejoras del proyecto sin compilar y no se encontro el SDK de .NET 8.
        echo Instala el SDK de .NET 8 o genera un ejecutable actualizado antes de iniciar.
        pause
        exit /b 1
    )
    pushd "%ROOT%"
    rem Cada compilacion usa una salida propia para evitar archivos bloqueados por una ventana abierta.
    set "BUILD_DIR=%ROOT%bin\Inicio-%RANDOM%%RANDOM%"
    "%DOTNET%" build "%PROJECT%" -c Debug --nologo -p:UseAppHost=true -o "!BUILD_DIR!"
    if errorlevel 1 (
        popd
        echo No se pudo compilar la version actual. Revisa los errores mostrados arriba.
        pause
        exit /b 1
    )
    popd
    set "EXE=!BUILD_DIR!\XmlToContpaqi.exe"
)

if not exist "%EXE%" (
    echo No se encontro el ejecutable de la version actual: "%EXE%".
    echo Revisa el resultado de la compilacion o instala el SDK de .NET 8.
    pause
    exit /b 1
)

echo Iniciando la version actual: "%EXE%"
start "" /D "%ROOT%" "%EXE%"
if errorlevel 1 (
    echo Windows no pudo iniciar XmlToContpaqi.
    pause
    exit /b 1
)
exit /b 0
