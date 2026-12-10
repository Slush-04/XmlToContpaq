<#
.SYNOPSIS
    Actualiza Referencia (ReferenceApp) y Observaciones (NotesApp) de XML ya cargados
    en el ADD de CONTPAQi, usando el Web Service oficial SACI.

.DESCRIPTION
    Dos modos de entrada:

      -Csv     Archivo con columnas UUID;Referencia;Observacion (opcional Rfc).
      -Carpeta Carpeta con XML. El script lee UUID, RFC receptor/emisor, serie y folio
               de cada XML y actualiza el ADD. Util para procesar un lote completo.

    Flujo (validado contra el servidor real):

      1. Lee la configuracion local del ADD (ConfiguradorADD) para obtener el
         servidor SACI y la cuenta tecnica application_user (clave cifrada).
      2. Inicia sesion en SACI con esa cuenta tecnica.
      3. Consulta las empresas (almacenes) del ADD y muestra un menu con las que
         tienen documentos. Puede elegir una o varias (ej. 1,3,5). La seleccion
         se usa para TODA la corrida: si un UUID no esta en esas empresas se
         reporta como no encontrado (no se busca en otras).
      4. Resuelve el UUID fiscal al GuidDocument interno del ADD con
         DigitalStorage.SearchDocument(indice, "UUID:<uuid>").
      5. Registra el ObSession de la empresa donde se encontro el documento.
      6. Escribe ReferenceApp y NotesApp con SetMetadataApp.
      7. Verifica leyendo de nuevo con GetMetadataApp.

    IMPORTANTE: ejecutar con Windows PowerShell 5.1 (powershell.exe), NO con PowerShell 7.

.PARAMETER Csv
    Archivo con los UUID (no requiere los XML). Dos formatos:
      - Lista simple: una linea por UUID, sin encabezado.
      - CSV con encabezados UUID;Referencia;Observacion (opcional Rfc).
        Delimitador ; o , (se detecta solo).

.PARAMETER Carpeta
    Carpeta con los XML (busca recursivamente). Alternativa a -Csv.

.PARAMETER RfcEmpresa
    RFC de la empresa del ADD. Limita la busqueda a sus indices.

.PARAMETER Empresa
    Nombre (alias) exacto de la empresa en el ADD.

.PARAMETER EmpresaGuid
    GUID del indice de la empresa. ES LA FORMA MAS SEGURA.

.PARAMETER Empresas
    Una o varias empresas sin usar el menu, separadas por coma. Acepta numeros
    del listado de -ListarEmpresas, GUIDs o alias exactos.
    Ej.: -Empresas "1,3"  /  -Empresas "<guid>,<guid>"

.PARAMETER BuscarEnTodas
    Ignora el RFC del XML y busca el UUID en todas las empresas con documentos.
    No tiene efecto si se eligieron empresas en el menu o con -Empresas.

.PARAMETER Menu
    Fuerza el menu interactivo de empresas aunque la entrada parezca redirigida
    (por ejemplo al ejecutar desde otra aplicacion).
    Con -NoInteractivo el menu nunca se muestra.

.PARAMETER ReferenciaFolio
    En modo -Carpeta, genera la referencia como Prefijo + Serie + Folio (ej. C1234).
    Si no se indica, se usa -ReferenciaPorDefecto o el Prefijo solo.

.PARAMETER JsonOut
    Uso desde la aplicacion XmlToContpaqi. Escribe el resultado en el archivo JSON
    indicado (en vez del CSV) con esta forma:
      { ok, resultados:[{UUID,GuidDocument,Empresa,EmpresaGuid,Referencia,
        Observacion,ReferenciaLeida,ObservacionLeida,Estatus,Estado,Mensaje}],
        resumen:{...} }
    Con -ListarEmpresas devuelve { ok, total, conDocumentos, empresas:[...] }.
    Si hay un error devuelve { ok:false, error:"..." } y sale con codigo 1.

.EJEMPLO CARPETA (menu interactivo de empresas)
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\ActualizarMetadatosADD.ps1 `
        -Carpeta .\XMLs -Modo Provision -PrefijoReferencia C -ReferenciaFolio

.EJEMPLO CSV
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\ActualizarMetadatosADD.ps1 `
        -Csv .\tools\ejemplo_metadatos.csv -EmpresaGuid <GUID> -Modo Provision -PrefijoReferencia C

.EJEMPLO LISTA DE UUID
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\ActualizarMetadatosADD.ps1 `
        -Csv .\uuids.txt -Empresas "1,3" -Modo Provision -PrefijoReferencia C

.EJEMPLO SIN MENU (varias empresas)
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\ActualizarMetadatosADD.ps1 `
        -Carpeta .\XMLs -Empresas "1,3" -Modo Transferencia -PrefijoReferencia C

.EJEMPLO EMPRESAS
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\ActualizarMetadatosADD.ps1 -ListarEmpresas
#>

[CmdletBinding()]
param(
    [string]$Csv = '',
    [string]$Carpeta = '',

    [string]$Servidor = '',
    [string]$Usuario = '',
    [string]$Clave = '',
    [string]$DllDir = 'C:\Program Files (x86)\Compac\Descarga de CFDI',
    [string]$ConfiguradorDir = 'C:\Program Files (x86)\Compac\ConfiguradorADD',

    [string]$Empresa = '',
    [string]$EmpresaGuid = '',
    [string]$Empresas = '',
    [string]$RfcEmpresa = '',
    [switch]$BuscarEnTodas,
    [switch]$NoInteractivo,
    [switch]$Menu,
    [switch]$ListarEmpresas,
    [switch]$IncluirVacias,
    [switch]$ListarDocumentos,
    [string]$Desde = '',
    [string]$Hasta = '',
    [int]$MaxRows = 2000,
    [int]$MaxPaginas = 12,
    [int]$TiempoMaxSeg = 180,
    [switch]$ObtenerXmls,
    [string]$GuidDocuments = '',

    [switch]$SoloDiagnostico,
    [switch]$WhatIf,

    [string]$PrefijoReferencia = '',
    [string]$ReferenciaPorDefecto = '',
    [string]$ObservacionPorDefecto = '',
    [switch]$ReferenciaFolio,

    [string]$ResultadoCsv = '',

    # Uso desde la aplicacion: escribe el resultado en un JSON y no genera el CSV.
    [string]$JsonOut = '',

    [ValidateSet('', 'Provision', 'Transferencia')]
    [string]$Modo = ''
)

$ErrorActionPreference = 'Stop'

function Write-JsonArchivo {
    param([object]$datos, [string]$ruta)

    if (-not $ruta) { return }
    $json = $datos | ConvertTo-Json -Depth 8
    $enc = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($ruta, $json, $enc)
}

# Si algo falla y la app pidio JSON, dejar un error legible en el archivo.
trap {
    $msg = if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { $_.Exception.Message }
    if ($JsonOut) {
        try { Write-JsonArchivo -datos ([pscustomobject]@{ ok = $false; error = "$msg" }) -ruta $JsonOut } catch { }
    }
    Write-Host "  X   $msg" -ForegroundColor Red
    exit 1
}

if ($PSVersionTable.PSVersion.Major -ge 7) {
    throw 'Este script requiere Windows PowerShell 5.1. Ejecutelo con: powershell.exe -File ...'
}

if (-not $ListarEmpresas -and -not $ListarDocumentos -and -not $ObtenerXmls) {
    # Error tipico: usar continuacion de linea de PowerShell (`) dentro de cmd.exe.
    if ($Csv -eq '`' -or $Carpeta -eq '`' -or $Csv -eq '"`"' -or $Carpeta -eq '"`"') {
        throw 'El caracter "`" al final de la linea es continuacion de PowerShell. En cmd.exe escriba TODO el comando en UNA sola linea.'
    }

    if ($Csv -and $Carpeta) { throw 'Use -Csv o -Carpeta, no ambos.' }
    if (-not $Csv -and -not $Carpeta) { throw 'Falta -Csv o -Carpeta (o use -ListarEmpresas).' }
    if ($Csv -and -not (Test-Path -Path $Csv -PathType Leaf)) { throw "No existe el archivo CSV: $Csv" }
    if ($Carpeta -and -not (Test-Path -Path $Carpeta -PathType Container)) { throw "No existe la carpeta: $Carpeta" }
}

Add-Type -AssemblyName System.ServiceModel

function Write-Paso($texto) { Write-Host "==> $texto" -ForegroundColor Cyan }
function Write-Ok($texto)   { Write-Host "  OK  $texto" -ForegroundColor Green }
function Write-Warn($texto) { Write-Host "  !   $texto" -ForegroundColor Yellow }
function Write-Err($texto)  { Write-Host "  X   $texto" -ForegroundColor Red }
function Write-Dim($texto)  { Write-Host "      $texto" -ForegroundColor DarkGray }

# ---------------------------------------------------------------------------
# 1. Configuracion local del ADD (servidor y cuenta tecnica)
# ---------------------------------------------------------------------------
function Get-ConfigAdd {
    param([string]$Dir)

    $resultado = [pscustomobject]@{
        Servidor = ''
        AppUser  = ''
        AppPass  = ''
    }

    $cfg = Join-Path $Dir 'ConfigurationClient.config'
    if (-not (Test-Path $cfg)) { return $resultado }

    try {
        [xml]$xml = Get-Content -Path $cfg -Raw -Encoding UTF8

        $saci = $xml.configuration.SaciClient.SaciClientSection
        if ($saci) {
            $nodo = $saci.add | Where-Object { $_.key -eq 'Saci' } | Select-Object -First 1
            if ($nodo) { $resultado.Servidor = "$($nodo.value)".Trim() }
        }

        $add = $xml.configuration.AddViewer.AddViewerSection
        if ($add) {
            $u = $add.add | Where-Object { $_.key -eq 'AppUser' } | Select-Object -First 1
            $p = $add.add | Where-Object { $_.key -eq 'AppUserPswd' } | Select-Object -First 1
            if ($u) { $resultado.AppUser = "$($u.value)".Trim() }
            if ($p) { $resultado.AppPass = "$($p.value)".Trim() }
        }
    } catch {
        Write-Warn "No se pudo leer $cfg : $($_.Exception.Message)"
    }

    return $resultado
}

function Get-ClaveDescifrada {
    param([string]$Cifrada, [string]$Dir)

    if (-not $Cifrada) { return '' }
    $dll = Join-Path $Dir 'UtilsCryptography.dll'
    if (-not (Test-Path $dll)) { return '' }

    try {
        [void][System.Reflection.Assembly]::LoadFrom($dll)
        return [UtilsCryptography.CryptoProvider]::Decrypt($Cifrada)
    } catch {
        return ''
    }
}

$configAdd = Get-ConfigAdd -Dir $ConfiguradorDir
if ($configAdd.AppPass) {
    $configAdd.AppPass = Get-ClaveDescifrada -Cifrada $configAdd.AppPass -Dir $ConfiguradorDir
}

# ---------------------------------------------------------------------------
# 2. Librerias cliente del SACI
# ---------------------------------------------------------------------------
$candidatosDll = @(
    $DllDir,
    'C:\Program Files (x86)\Compac\Descarga de CFDI',
    'C:\Program Files (x86)\Compac\Reconstruye Asociacion'
)

$carpetaDll = $null
foreach ($c in $candidatosDll) {
    if ($c -and (Test-Path (Join-Path $c 'SaciReferences.dll')) -and (Test-Path (Join-Path $c 'SaciEntities.dll'))) {
        $carpetaDll = $c
        break
    }
}
if (-not $carpetaDll) { throw 'No se encontraron SaciReferences.dll / SaciEntities.dll.' }

Write-Paso "Librerias SACI: $carpetaDll"
[void][System.Reflection.Assembly]::LoadFrom((Join-Path $carpetaDll 'SaciEntities.dll'))
[void][System.Reflection.Assembly]::LoadFrom((Join-Path $carpetaDll 'SaciReferences.dll'))

function New-Binding {
    $b = New-Object System.ServiceModel.BasicHttpBinding
    $b.MaxReceivedMessageSize = 20971520
    $b.OpenTimeout    = [TimeSpan]::FromSeconds(20)
    $b.SendTimeout    = [TimeSpan]::FromSeconds(90)
    $b.ReceiveTimeout = [TimeSpan]::FromSeconds(90)
    return $b
}

# ---------------------------------------------------------------------------
# 3. Detectar servidor SACI
# ---------------------------------------------------------------------------
function Test-Saci([string]$hostName) {
    if (-not $hostName) { return $false }
    $cli = $null
    try {
        $b = New-Binding
        $b.OpenTimeout    = [TimeSpan]::FromSeconds(6)
        $b.SendTimeout    = [TimeSpan]::FromSeconds(10)
        $b.ReceiveTimeout = [TimeSpan]::FromSeconds(10)
        $addr = New-Object System.ServiceModel.EndpointAddress("http://$hostName`:9080/saci/sessions")
        $cli = New-Object SaciReferences.SessionsServices.SessionServicesClient($b, $addr)
        $cli.Ping()
        $cli.Close()
        return $true
    } catch {
        try { if ($cli) { $cli.Abort() } } catch { }
        return $false
    }
}

$servidores = @()
if ($Servidor) { $servidores += $Servidor }
if ($configAdd.Servidor) { $servidores += $configAdd.Servidor }
foreach ($s in @('192.168.1.15', '192.168.0.15', '127.0.0.1')) {
    if ($servidores -notcontains $s) { $servidores += $s }
}

$hostSaci = $null
foreach ($s in $servidores) {
    Write-Host "    Probando SACI en $s ... " -NoNewline
    if (Test-Saci $s) {
        Write-Host 'RESPONDE' -ForegroundColor Green
        $hostSaci = $s
        break
    } else {
        Write-Host 'no responde' -ForegroundColor DarkGray
    }
}
if (-not $hostSaci) { throw 'No se encontro ningun servidor SACI respondiendo.' }
Write-Paso "Servidor SACI: $hostSaci"

# ---------------------------------------------------------------------------
# 4. Credenciales (cuenta tecnica del ADD, no la de Contabilidad)
# ---------------------------------------------------------------------------
if (-not $Usuario) {
    if ($env:CONTPAQI_USUARIO)  { $Usuario = $env:CONTPAQI_USUARIO }
    elseif ($configAdd.AppUser)  { $Usuario = $configAdd.AppUser }
    else                         { $Usuario = Read-Host 'Usuario de SACI (ADD)' }
}

if (-not $Clave) {
    if ($env:CONTPAQI_CLAVE) {
        $Clave = $env:CONTPAQI_CLAVE
        Write-Dim '(contrasena tomada de CONTPAQI_CLAVE)'
    } elseif ($configAdd.AppPass -and $Usuario -eq $configAdd.AppUser) {
        $Clave = $configAdd.AppPass
        Write-Dim '(contrasena descifrada de la configuracion del ADD)'
    } else {
        $secure = Read-Host 'Contrasena de SACI (ADD)' -AsSecureString
        $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure)
        try   { $Clave = [Runtime.InteropServices.Marshal]::PtrToStringAuto($bstr) }
        finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
    }
}

# ---------------------------------------------------------------------------
# 5. Login SACI
# ---------------------------------------------------------------------------
Write-Paso "Iniciando sesion como $Usuario"
$sec = $null
try {
    $addrSec = New-Object System.ServiceModel.EndpointAddress("http://$hostSaci`:9080/saci/sacisecurity")
    $sec = New-Object SaciReferences.SecurityService.SecurityServicesClient((New-Binding), $addrSec)

    $app = New-Object SaciEntities.Sessions.Aplication
    $app.name    = 'CONTPAQ i Contabilidad'
    $app.version = '18.3.1'
    $app.type    = [SaciEntities.Sessions.Type]::CONTABILIDAD

    $usr = New-Object SaciEntities.Sessions.User
    $usr.name     = $Usuario
    $usr.password = $Clave

    $ses = New-Object SaciEntities.Sessions.Session
    $ses.aplication = $app
    $ses.user       = $usr
    $ses.timeStamp  = [DateTime]::Now
    $ses.values     = New-Object 'System.Collections.Generic.Dictionary[string,string]'

    $res         = $sec.Login($ses)
    $sessionGuid = $res.guid
    Write-Ok "Sesion: $sessionGuid"
}
catch {
    $detalle = if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { $_.Exception.Message }
    Write-Err "No se pudo iniciar sesion: $detalle"
    throw
}
finally {
    try { $sec.Close() } catch { }
    $Clave = $null
}

# ---------------------------------------------------------------------------
# 6. Clientes SACI
# ---------------------------------------------------------------------------
$addrSes = New-Object System.ServiceModel.EndpointAddress("http://$hostSaci`:9080/saci/sessions")
$scl = New-Object SaciReferences.SessionsServices.SessionServicesClient((New-Binding), $addrSes)

$addrDs = New-Object System.ServiceModel.EndpointAddress("http://$hostSaci`:9080/saci/digitalStorageDocStyle")
$ds = New-Object SaciReferences.DigitalStorageDocStyleService.DigitalStorageDocStyleClient((New-Binding), $addrDs)

$addrDg = New-Object System.ServiceModel.EndpointAddress("http://$hostSaci`:9080/saci/digitalstorage")
$dg = New-Object SaciReferences.DigitalStorageServices.DigitalStorageClient((New-Binding), $addrDg)

$patronGuid = '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$'

# ---------------------------------------------------------------------------
# 7. Empresas (indices) del ADD
# ---------------------------------------------------------------------------
Write-Paso 'Consultando empresas del ADD'
$almacenes = @()
try {
    $docsPorGuid = @{}
    try {
        foreach ($ix in $dg.GetIndexInfos().ListIndexDirectory) {
            $docsPorGuid["$($ix.name)"] = [int]$ix.numDocs
        }
    } catch { }

    foreach ($e in $dg.GetListStorageInfo($sessionGuid)) {
        $g = "$($e.guidIndex)"
        $aliasAdd = "$($e.aliasIndex)"
        $almacenes += [pscustomobject]@{
            # Nombre va sin espacios extremos (algunos alias del ADD los traen).
            Nombre    = $aliasAdd.Trim()
            # NombreAdd conserva el alias tal cual, para el ObSession.
            NombreAdd = $aliasAdd
            Guid      = $g
            RFC       = "$($e.RFC)".Trim()
            Docs      = if ($docsPorGuid.ContainsKey($g)) { $docsPorGuid[$g] } else { 0 }
        }
    }
} catch {
    $detalle = if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { $_.Exception.Message }
    Write-Err "No se pudieron listar las empresas: $detalle"
    throw
}

Write-Ok "Empresas: $($almacenes.Count) (con documentos: $(@($almacenes | Where-Object { $_.Docs -gt 0 }).Count))"

if ($ListarEmpresas) {
    if ($JsonOut) {
        $lista = @()
        $k = 0
        foreach ($a in @($almacenes | Where-Object { $IncluirVacias -or $_.Docs -gt 0 } | Sort-Object Nombre, Guid)) {
            $k++
            $lista += [pscustomobject][ordered]@{
                numero = $k
                nombre = "$($a.Nombre)"
                rfc    = "$($a.RFC)"
                docs   = [int]$a.Docs
                guid   = "$($a.Guid)"
            }
        }

        Write-JsonArchivo -datos ([pscustomobject][ordered]@{
            ok            = $true
            total         = $almacenes.Count
            conDocumentos = @($almacenes | Where-Object { $_.Docs -gt 0 }).Count
            empresas      = $lista
        }) -ruta $JsonOut

        try { $ds.Close() } catch { $ds.Abort() }
        try { $dg.Close() } catch { $dg.Abort() }
        try { $scl.Close() } catch { $scl.Abort() }
        return
    }

    $k = 0
    $almacenes |
        Where-Object { $IncluirVacias -or $_.Docs -gt 0 } |
        Sort-Object Nombre, Guid |
        ForEach-Object {
            if ($IncluirVacias) {
                [pscustomobject][ordered]@{
                    Nombre = $_.Nombre
                    RFC    = $_.RFC
                    Docs   = $_.Docs
                    Guid   = $_.Guid
                }
            } else {
                $k++
                [pscustomobject][ordered]@{
                    '#'    = $k
                    Nombre = $_.Nombre
                    RFC    = $_.RFC
                    Docs   = $_.Docs
                    Guid   = $_.Guid
                }
            }
        } |
        Format-Table -AutoSize |
        Out-String -Width 250 |
        Write-Host

    if ($IncluirVacias) {
        Write-Dim 'Listado completo (incluye empresas sin documentos).'
    } else {
        Write-Dim "Solo empresas con documentos ($k). Los numeros coinciden con el menu interactivo."
        Write-Dim 'Use el numero, el GUID o el alias exacto en -Empresas "1,3"'
        Write-Dim 'Para ver tambien las vacias: -ListarEmpresas -IncluirVacias'
    }
    try { $ds.Close() } catch { $ds.Abort() }
    try { $dg.Close() } catch { $dg.Abort() }
    try { $scl.Close() } catch { $scl.Abort() }
    return
}

# ---------------------------------------------------------------------------
# 7b. Documentos de una empresa (para el Visor XML)
# ---------------------------------------------------------------------------
function Get-FilaDocumentoAdd {
    param($DigitalStorage, [string]$GuidEmpresa, [int]$Indice, $Cultura)

    $paging = New-Object SaciReferences.DigitalStorageServices.Paging
    $paging.beginRange = $Indice
    $paging.endRange = $Indice + 1

    $respuesta = $DigitalStorage.SearchDocumentMultipleValues(
        $GuidEmpresa, 'Status:active', 'Fecha', $true, $paging,
        [SaciReferences.DigitalStorageServices.SortFieldType]::STRING, $true)

    $filas = @($respuesta.rows)
    if ($filas.Count -eq 0) { return $null }

    $mapa = @{}
    try {
        foreach ($q in ($filas[0] | ConvertFrom-Json)) { $mapa["$($q.Name)"] = "$($q.Value)" }
    } catch { }

    $fecha = [datetime]::MinValue
    $fechaOk = [datetime]::TryParse(
        "$($mapa['Fecha'])", $Cultura, [System.Globalization.DateTimeStyles]::None, [ref]$fecha)

    return [pscustomobject]@{
        Fecha     = if ($fechaOk) { $fecha } else { $null }
        Mapa      = $mapa
        TotalHits = [int]$respuesta.totalHits
    }
}

function Get-InicioPorFecha {
    param(
        $DigitalStorage,
        [string]$GuidEmpresa,
        [int]$Total,
        $FechaNueva,
        $FechaVieja,
        [datetime]$Objetivo,
        $Cultura,
        $Deadline
    )

    if ($Total -le 0 -or -not $FechaNueva -or -not $FechaVieja) { return 0 }
    if ($Objetivo -ge $FechaNueva) { return 0 }
    if ($Objetivo -le $FechaVieja) { return $Total }

    $low = 0
    $high = $Total - 1
    $lowDate = $FechaNueva
    $highDate = $FechaVieja

    # Busqueda por interpolacion: el ADD solo ordena por Fecha, no filtra por
    # fecha, y cada consulta remota tarda ~14 s. Estimar el indice por la
    # proporcion de fechas ahorra decenas de consultas frente a la biseccion.
    for ($i = 0; $i -lt 7; $i++) {
        if ($low -gt $high) { break }
        if ($Deadline -and (Get-Date) -gt $Deadline) { break }

        $span = ($lowDate - $highDate).TotalSeconds
        if ($span -le 0) {
            $est = [int][Math]::Floor(($low + $high) / 2)
        } else {
            $ratio = ($lowDate - $Objetivo).TotalSeconds / $span
            if ($ratio -lt 0) { $ratio = 0 }
            if ($ratio -gt 1) { $ratio = 1 }
            $est = [int][Math]::Round($low + $ratio * ($high - $low))
        }

        if ($est -lt $low) { $est = $low }
        if ($est -gt $high) { $est = $high }

        $fila = Get-FilaDocumentoAdd -DigitalStorage $DigitalStorage -GuidEmpresa $GuidEmpresa -Indice $est -Cultura $Cultura
        if (-not $fila -or -not $fila.Fecha) { break }

        if ($fila.Fecha -ge $Objetivo) {
            $low = $est + 1
            $lowDate = $fila.Fecha
        } else {
            $high = $est - 1
            $highDate = $fila.Fecha
        }
    }

    return $low
}

if ($ListarDocumentos) {
    if (-not $EmpresaGuid) { throw 'Falta -EmpresaGuid para listar documentos.' }

    $emp = @($almacenes | Where-Object { "$($_.Guid)" -eq "$EmpresaGuid" } | Select-Object -First 1)
    if (-not $emp) { throw "No existe la empresa $EmpresaGuid en el ADD." }

    $cultura = [System.Globalization.CultureInfo]::GetCultureInfo('es-MX')
    $desdeDt = $null
    $hastaDt = $null

    if ($Desde) {
        $d = [datetime]::MinValue
        if (-not [datetime]::TryParse($Desde, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$d)) {
            throw "Fecha -Desde invalida: $Desde"
        }
        $desdeDt = $d.Date
    }
    if ($Hasta) {
        $d = [datetime]::MinValue
        if (-not [datetime]::TryParse($Hasta, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$d)) {
            throw "Fecha -Hasta invalida: $Hasta"
        }
        $hastaDt = $d.Date.AddDays(1)
    }

    $max = [Math]::Max(1, $MaxRows)
    $maxPaginas = [Math]::Max(1, $MaxPaginas)
    $tamanoPagina = 2000
    $inicio = 0
    $paginas = 0
    $documentos = New-Object System.Collections.ArrayList
    $truncado = $false
    $fin = $false
    $incompleto = $false
    $mensaje = ''
    $entroEnRango = $false
    $saltoHecho = $false
    $nuevaFecha = $null
    $totalDocs = 0
    $deadline = (Get-Date).AddSeconds([Math]::Max(30, $TiempoMaxSeg))

    # Primera sonda: fecha mas reciente y total de documentos.
    if ($hastaDt) {
        try {
            $sonda = Get-FilaDocumentoAdd -DigitalStorage $dg -GuidEmpresa "$($emp.Guid)" -Indice 0 -Cultura $cultura
            if ($sonda) {
                $nuevaFecha = $sonda.Fecha
                $totalDocs = $sonda.TotalHits
            }
        } catch {
            Write-Dim "No se pudo leer la fecha mas reciente: $($_.Exception.Message)"
        }
    }

    Write-Paso "Listando documentos de $($emp.Nombre)"

    while (-not $fin -and $documentos.Count -lt $max) {
        if ($paginas -ge $maxPaginas -or (Get-Date) -gt $deadline) {
            $incompleto = $true
            $mensaje = if ($entroEnRango) {
                'Se alcanzo el limite de consulta del ADD; se muestran los documentos mas recientes del periodo.'
            } else {
                'El periodo es muy antiguo para esta empresa: el ADD tiene demasiados documentos. Elige un periodo mas reciente.'
            }
            Write-Dim $mensaje
            break
        }

        $paging = New-Object SaciReferences.DigitalStorageServices.Paging
        $paging.beginRange = $inicio
        $paging.endRange = $inicio + $tamanoPagina

        $respuesta = $dg.SearchDocumentMultipleValues(
            "$($emp.Guid)", 'Status:active', 'Fecha', $true, $paging,
            [SaciReferences.DigitalStorageServices.SortFieldType]::STRING, $true)

        $filas = @($respuesta.rows)
        if ($filas.Count -eq 0) { break }
        $paginas++

        foreach ($fila in $filas) {
            $mapa = @{}
            try {
                foreach ($q in ($fila | ConvertFrom-Json)) { $mapa["$($q.Name)"] = "$($q.Value)" }
            } catch { }

            $fecha = [datetime]::MinValue
            $fechaOk = [datetime]::TryParse("$($mapa['Fecha'])", $cultura, [System.Globalization.DateTimeStyles]::None, [ref]$fecha)

            # Vienen ordenados del mas reciente al mas antiguo: al pasar el inicio ya no hay mas.
            if ($fechaOk -and $desdeDt -and $fecha -lt $desdeDt) { $fin = $true; break }
            if ($fechaOk -and $hastaDt -and $fecha -ge $hastaDt) { continue }
            $entroEnRango = $true

            [void]$documentos.Add([pscustomobject][ordered]@{
                uuid          = "$($mapa['UUID'])"
                guidDocument  = "$($mapa['GuidDocument'])"
                fecha         = if ($fechaOk) { $fecha.ToString('yyyy-MM-ddTHH:mm:ss') } else { '' }
                serie         = "$($mapa['Serie'])"
                folio         = "$($mapa['Folio'])"
                total         = "$($mapa['Total'])"
                tipo          = "$($mapa['TipoComprobante'])"
                rfcEmisor     = "$($mapa['RFCEmisor'])"
                nombreEmisor  = "$($mapa['NombreEmisor'])"
                rfcReceptor   = "$($mapa['RFCReceptor'])"
                nombreReceptor = "$($mapa['NombreReceptor'])"
                referencia    = "$($mapa['ReferenceApp'])"
                observacion   = "$($mapa['NotesApp'])"
            })

            if ($documentos.Count -ge $max) { $truncado = $true; $fin = $true; break }
        }

        if ($fin) { break }
        if ($filas.Count -lt $tamanoPagina) { break }
        $inicio += $tamanoPagina

        # Si las primeras paginas fueron solo de documentos mas nuevos que el
        # periodo, saltar cerca del indice estimado en vez de recorrer todo el
        # historial de una empresa con cientos de miles de documentos.
        if (-not $saltoHecho -and -not $entroEnRango -and
            $hastaDt -and $totalDocs -gt 0 -and $inicio -lt $totalDocs) {

            $saltoHecho = $true
            try {
                $vieja = Get-FilaDocumentoAdd -DigitalStorage $dg -GuidEmpresa "$($emp.Guid)" -Indice ($totalDocs - 1) -Cultura $cultura
                if ($nuevaFecha -and $vieja -and $vieja.Fecha) {
                    $estimado = Get-InicioPorFecha -DigitalStorage $dg -GuidEmpresa "$($emp.Guid)" `
                        -Total $totalDocs -FechaNueva $nuevaFecha -FechaVieja $vieja.Fecha `
                        -Objetivo $hastaDt -Cultura $cultura -Deadline $deadline

                    if ($estimado -gt $inicio) {
                        Write-Dim "Saltando al indice $estimado de $totalDocs para el periodo pedido."
                        $inicio = $estimado
                    }
                }
            } catch {
                Write-Dim "No se pudo estimar el inicio del periodo: $($_.Exception.Message)"
            }
        }
    }

    Write-Ok "Documentos: $($documentos.Count)$(if ($truncado) { ' (limitado a ' + $max + ')' } else { '' })"

    $salida = [pscustomobject][ordered]@{
        ok         = $true
        empresa    = [pscustomobject][ordered]@{
            guid   = "$($emp.Guid)"
            nombre = "$($emp.Nombre)"
            rfc    = "$($emp.RFC)"
        }
        desde      = $Desde
        hasta      = $Hasta
        total      = $documentos.Count
        truncado   = [bool]$truncado
        incompleto = [bool]$incompleto
        mensaje    = "$mensaje"
        documentos = @($documentos)
    }

    if ($JsonOut) {
        Write-JsonArchivo -datos $salida -ruta $JsonOut
    } else {
        $salida | ConvertTo-Json -Depth 8
    }

    try { $ds.Close() } catch { $ds.Abort() }
    try { $dg.Close() } catch { $dg.Abort() }
    try { $scl.Close() } catch { $scl.Abort() }
    return
}

# ---------------------------------------------------------------------------
# 7c. XML completo de documentos (para contabilizar desde el ADD)
# ---------------------------------------------------------------------------
if ($ObtenerXmls) {
    if (-not $EmpresaGuid) { throw 'Falta -EmpresaGuid para obtener XML.' }
    if (-not $GuidDocuments) { throw 'Falta -GuidDocuments para obtener XML.' }

    $emp = @($almacenes | Where-Object { "$($_.Guid)" -eq "$EmpresaGuid" } | Select-Object -First 1)
    if (-not $emp) { throw "No existe la empresa $EmpresaGuid en el ADD." }

    $lista = New-Object System.Collections.ArrayList
    foreach ($gd in @($GuidDocuments -split ',')) {
        $guidDoc = "$gd".Trim()
        if (-not $guidDoc) { continue }
        try {
            $xml = $dg.GetXMLString("$($emp.Guid)", $guidDoc)
            [void]$lista.Add([pscustomobject][ordered]@{
                guidDocument = $guidDoc
                xml          = "$xml"
            })
        } catch {
            [void]$lista.Add([pscustomobject][ordered]@{
                guidDocument = $guidDoc
                xml          = ''
                error        = "$($_.Exception.Message)"
            })
        }
    }

    $salida = [pscustomobject][ordered]@{
        ok         = $true
        documentos = @($lista)
    }

    if ($JsonOut) {
        Write-JsonArchivo -datos $salida -ruta $JsonOut
    } else {
        $salida | ConvertTo-Json -Depth 8
    }

    try { $ds.Close() } catch { $ds.Abort() }
    try { $dg.Close() } catch { $dg.Abort() }
    try { $scl.Close() } catch { $scl.Abort() }
    return
}

# ---------------------------------------------------------------------------
# 8. Seleccion de empresas (menu)
# ---------------------------------------------------------------------------
$script:empresaSesionGuid   = ''
$script:erroresIndice       = 0
$script:seleccionEmpresa    = @{}
$script:empresasElegidas    = @()
$script:busquedaRestringida = $false
$script:seleccionAmbigua    = $false
$puedePreguntar = (-not $NoInteractivo) -and ($Menu -or (-not [Console]::IsInputRedirected))

function Get-EmpresasConDocumentos {
    return @(
        $almacenes |
            Where-Object { $_.Docs -gt 0 } |
            Sort-Object Nombre, Guid |
            Group-Object Guid |
            ForEach-Object { $_.Group[0] }
    )
}

function Resolve-EmpresasSeleccion {
    param([string]$texto, $lista)

    $texto = "$texto".Trim()
    if (-not $texto) { return @() }

    # Aliases reales del ADD que contienen coma o espacios: si el texto completo
    # es un alias exacto, se toma tal cual (no se parte). Si el alias esta
    # repetido en varios indices, NO se adivina: se pide numero o GUID.
    $directo = @($lista | Where-Object { $_.Nombre -eq $texto })
    if ($directo.Count -eq 1) { return @($directo[0]) }
    if ($directo.Count -gt 1) {
        $script:seleccionAmbigua = $true
        Write-Warn "El alias '$texto' existe en $($directo.Count) indices distintos. Use el numero o el GUID."
        return @()
    }

    # Separar por coma o punto y coma. Cada bloque que no sea un alias exacto
    # se parte ademas por espacios (asi "1 3" tambien funciona).
    $partes = @()
    foreach ($bloque in @($texto -split '[,;]+')) {
        $b = "$bloque".Trim()
        if (-not $b) { continue }

        if (@($lista | Where-Object { $_.Nombre -eq $b }).Count -gt 0) {
            $partes += $b
        } else {
            foreach ($q in @($b -split '\s+')) { if ($q) { $partes += $q } }
        }
    }

    $sel = @()
    foreach ($p in $partes) {
        $t = "$p".Trim()

        $n = 0
        if ([int]::TryParse($t, [ref]$n) -and $n -ge 1 -and $n -le $lista.Count) {
            $sel += $lista[$n - 1]
            continue
        }

        $porGuid = @($lista | Where-Object { $_.Guid -eq $t })
        if ($porGuid.Count -gt 0) { $sel += $porGuid[0]; continue }

        $porNombre = @($lista | Where-Object { $_.Nombre -eq $t })
        if ($porNombre.Count -eq 1) { $sel += $porNombre[0]; continue }
        if ($porNombre.Count -gt 1) {
            $script:seleccionAmbigua = $true
            Write-Warn "El alias '$t' existe en $($porNombre.Count) indices distintos. Use el numero o el GUID."
            continue
        }

        Write-Warn "No reconozco la empresa '$t' (numero, GUID o alias exacto)"
    }

    return @($sel | Sort-Object Guid -Unique)
}

function Select-EmpresasMenu {
    param($lista)

    if ($lista.Count -eq 0) {
        Write-Warn 'No hay empresas con documentos en el ADD.'
        return @()
    }

    Write-Host ''
    Write-Paso 'Empresas con documentos en el ADD'
    Write-Host ("    {0,3}  {1,-42} {2,-16} {3,7}  {4}" -f '#', 'Empresa', 'RFC', 'Docs', 'GUID')
    for ($k = 0; $k -lt $lista.Count; $k++) {
        $e = $lista[$k]
        $nombre = if ("$($e.Nombre)".Length -gt 40) { "$($e.Nombre)".Substring(0, 40) } else { "$($e.Nombre)" }
        Write-Host ("    {0,3}  {1,-42} {2,-16} {3,7}  {4}" -f ($k + 1), $nombre, $e.RFC, $e.Docs, $e.Guid)
    }

    $repetidos = @($lista | Group-Object Nombre | Where-Object { $_.Count -gt 1 })
    if ($repetidos.Count -gt 0) {
        Write-Host ''
        Write-Warn "Hay $($repetidos.Count) nombre(s) de empresa repetidos: son indices DISTINTOS, no el mismo almacen."
        Write-Dim 'Fijese en Docs y GUID; un UUID suele existir solo en uno de ellos.'
        foreach ($g in $repetidos) {
            Write-Dim ("  {0}: {1} indices" -f $g.Name, $g.Count)
        }
    }

    Write-Host ''
    Write-Dim 'Escriba los numeros separados por coma (ej. 1,3,5). Tambien acepta GUID o alias.'
    Write-Dim 'Enter sin nada para cancelar.'

    while ($true) {
        $resp = Read-Host '  Empresas a usar'
        if (-not $resp) { return @() }

        $sel = @(Resolve-EmpresasSeleccion -texto $resp -lista $lista)
        if ($sel.Count -eq 0) {
            Write-Warn 'Seleccione al menos una empresa valida.'
            continue
        }

        return $sel
    }
}

$almacenesConDocs = @(Get-EmpresasConDocumentos)

if ($EmpresaGuid -or $Empresa -or $RfcEmpresa) {
    $script:busquedaRestringida = $true
} elseif ($Empresas) {
    $script:busquedaRestringida = $true
    $script:empresasElegidas = @(Resolve-EmpresasSeleccion -texto $Empresas -lista $almacenesConDocs)
    if ($script:empresasElegidas.Count -eq 0) {
        if ($script:seleccionAmbigua) {
            throw 'La seleccion contiene alias repetidos. Use los NUMEROS del listado (-ListarEmpresas) o los GUID.'
        }
        throw 'Ninguna empresa de -Empresas existe entre las que tienen documentos. Use -ListarEmpresas para ver las opciones.'
    }
} elseif (-not $BuscarEnTodas -and $puedePreguntar) {
    $script:empresasElegidas = @(Select-EmpresasMenu -lista $almacenesConDocs)
    if ($script:empresasElegidas.Count -eq 0) {
        throw 'No se selecciono ninguna empresa. Corrida cancelada.'
    }
    $script:busquedaRestringida = $true
}

if ($script:empresasElegidas.Count -gt 0) {
    Write-Host ''
    Write-Ok "Empresas seleccionadas: $($script:empresasElegidas.Count)"
    foreach ($e in $script:empresasElegidas) {
        Write-Dim ("{0}  RFC {1}  [{2}]" -f $e.Nombre, $e.RFC, $e.Guid)
    }
    Write-Dim 'Si un UUID no esta en estas empresas se reportara como NO ENCONTRADO.'
} elseif ($script:busquedaRestringida) {
    Write-Dim 'Busqueda limitada por -Empresa/-EmpresaGuid/-RfcEmpresa.'
} else {
    Write-Warn 'Sin seleccion de empresas: se buscara por RFC y, si falla, en todas.'
}

# ---------------------------------------------------------------------------
# 9. Utilidades SACI
# ---------------------------------------------------------------------------
function Set-SesionEmpresa {
    param($emp)

    if (-not $emp) { throw 'Empresa vacia.' }
    if ($script:empresaSesionGuid -eq $emp.Guid) { return }

    $ct = New-Object SaciEntities.Sessions.Etc.ControlTagSaci
    $ct.Rfc     = $emp.RFC
    $ct.GuidDSL = $emp.Guid
    $ct.version = '8.9.7.3'

    $ob = New-Object SaciEntities.Sessions.Etc.ObSession
    $ob.User           = $Usuario
    $ob.Company        = if ($emp.NombreAdd) { $emp.NombreAdd } else { $emp.Nombre }
    $ob.CompanyPath    = ''
    $ob.Guid           = $sessionGuid
    $ob.IdCompany      = ''
    $ob.CompanyGuid    = $emp.Guid
    $ob.ControlTagSaci = $ct

    $scl.SetValueObSession($res, 'ObSession', $ob)
    $script:empresaSesionGuid = $emp.Guid
}

function Get-EmpresasCandidatas {
    param([string[]]$rfcs)

    # 1. Empresas elegidas en el menu o con -Empresas: mandan sobre todo lo demas.
    if ($script:empresasElegidas.Count -gt 0) {
        return @($script:empresasElegidas)
    }

    # 2. Seleccion explicita por GUID o alias.
    if ($EmpresaGuid) {
        return @($almacenes | Where-Object { $_.Guid -eq $EmpresaGuid })
    }
    if ($Empresa) {
        return @($almacenes | Where-Object { $_.Nombre -eq $Empresa })
    }

    # 3. RFC del XML: solo entre empresas con documentos, salvo -BuscarEnTodas.
    if ($rfcs -and $rfcs.Count -gt 0 -and -not $BuscarEnTodas) {
        $porRfc = @($almacenes | Where-Object { $_.Docs -gt 0 -and $rfcs -contains $_.RFC })
        if ($porRfc.Count -gt 0) {
            return @($porRfc | Sort-Object { -$_.Docs } | Group-Object Guid | ForEach-Object { $_.Group[0] })
        }
    }

    # 4. Todas las empresas con documentos.
    return @(Get-EmpresasConDocumentos)
}

function ConvertFrom-FilaAdd {
    param([string]$json)

    $mapa = @{}
    try {
        foreach ($par in ($json | ConvertFrom-Json)) { $mapa["$($par.Name)"] = "$($par.Value)" }
    } catch { return $null }
    return $mapa
}

function Find-Documentos {
    param([string]$uuid, $candidatas)

    $encontrados = @()

    foreach ($emp in $candidatas) {
        try {
            $r = $dg.SearchDocument($emp.Guid, "UUID:$uuid")
            if ($null -eq $r) { continue }

            foreach ($fila in @($r.rows)) {
                if (-not $fila) { continue }
                $datos = ConvertFrom-FilaAdd -json $fila
                if (-not $datos) { continue }

                $gd = $datos['GuidDocument']
                if ($gd -and $gd -match $patronGuid) {
                    $encontrados += [pscustomobject]@{
                        GuidDocument = $gd
                        Empresa      = $emp
                        Datos        = $datos
                    }
                    break
                }
            }
        } catch {
            $script:erroresIndice++
            if ($SoloDiagnostico) {
                $msg = if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { $_.Exception.Message }
                Write-Dim "indice $($emp.Nombre): $msg"
            }
        }
    }

    return @($encontrados)
}

function Select-EmpresaInteractiva {
    param($hallados, [string]$clave)

    if ($hallados.Count -le 1) { return $hallados[0] }

    if ($script:seleccionEmpresa.ContainsKey($clave)) {
        $g = $script:seleccionEmpresa[$clave]
        $sel = $hallados | Where-Object { $_.Empresa.Guid -eq $g } | Select-Object -First 1
        if ($sel) { return $sel }
    }

    if (-not $puedePreguntar) { return $null }

    Write-Host ''
    Write-Warn "El UUID existe en $($hallados.Count) empresas del ADD:"
    for ($j = 0; $j -lt $hallados.Count; $j++) {
        $e = $hallados[$j].Empresa
        Write-Host ("      [{0}] {1}  RFC {2}  [{3}]" -f ($j + 1), $e.Nombre, $e.RFC, $e.Guid)
    }

    while ($true) {
        $resp = Read-Host "  Empresa a usar (1-$($hallados.Count), Enter para omitir)"
        if (-not $resp) { return $null }

        $n = 0
        if ([int]::TryParse("$resp".Trim(), [ref]$n) -and $n -ge 1 -and $n -le $hallados.Count) {
            $sel = $hallados[$n - 1]
            $script:seleccionEmpresa[$clave] = $sel.Empresa.Guid
            Write-Ok "Se usara $($sel.Empresa.Nombre) para el resto de este RFC"
            return $sel
        }
        Write-Warn 'Opcion invalida'
    }
}

# ---------------------------------------------------------------------------
# 9. Construir trabajos (CSV o carpeta de XML)
# ---------------------------------------------------------------------------
function Get-ObservacionTrabajo {
    param([string]$observacionCsv)

    # La observacion capturada por el usuario (CSV) manda sobre el valor del modo.
    if ($observacionCsv)           { return $observacionCsv }
    if ($Modo -eq 'Provision')     { return 'PROVISION' }
    if ($Modo -eq 'Transferencia') { return 'TRANSFERENCIA' }
    return $ObservacionPorDefecto
}

function Get-ReferenciaTrabajo {
    param([string]$referenciaCsv, [string]$serie, [string]$folio)

    $r = ''
    if ($referenciaCsv) {
        $r = $referenciaCsv
    } elseif ($ReferenciaFolio) {
        $r = "$serie$folio"
    } elseif ($ReferenciaPorDefecto) {
        $r = $ReferenciaPorDefecto
    }

    if (-not $r -and $PrefijoReferencia) { $r = $PrefijoReferencia }
    if ($PrefijoReferencia -and $r -and -not $r.StartsWith($PrefijoReferencia)) {
        $r = "$PrefijoReferencia$r"
    }
    return $r
}

function Get-DatosXml {
    param([string]$archivo)

    $doc = New-Object System.Xml.XmlDocument
    $doc.PreserveWhitespace = $false
    $doc.Load($archivo)

    $root = $doc.DocumentElement
    if (-not $root) { return $null }

    $uuid = ''
    $timbre = $doc.GetElementsByTagName('TimbreFiscalDigital') | Select-Object -First 1
    if ($timbre) { $uuid = "$($timbre.GetAttribute('UUID'))".Trim() }
    if (-not $uuid) { $uuid = "$($root.GetAttribute('UUID'))".Trim() }
    if (-not $uuid) {
        $txt = Get-Content -Path $archivo -Raw
        $m = [regex]::Match($txt, 'UUID\s*=\s*"([0-9a-fA-F-]{36})"')
        if ($m.Success) { $uuid = $m.Groups[1].Value }
    }

    $receptor = $doc.GetElementsByTagName('Receptor') | Select-Object -First 1
    $emisor   = $doc.GetElementsByTagName('Emisor')   | Select-Object -First 1

    return [pscustomobject]@{
        Archivo     = $archivo
        UUID        = $uuid
        RfcReceptor = if ($receptor) { "$($receptor.GetAttribute('Rfc'))".Trim() } else { '' }
        RfcEmisor   = if ($emisor)   { "$($emisor.GetAttribute('Rfc'))".Trim() }   else { '' }
        Serie       = "$($root.GetAttribute('Serie'))".Trim()
        Folio       = "$($root.GetAttribute('Folio'))".Trim()
        Total       = "$($root.GetAttribute('Total'))".Trim()
        Fecha       = "$($root.GetAttribute('Fecha'))".Trim()
    }
}

function Get-ValorColumna {
    param($fila, [string[]]$nombres)

    foreach ($n in $nombres) {
        $prop = @($fila.PSObject.Properties | Where-Object { $_.Name -eq $n } | Select-Object -First 1)
        if ($prop.Count -gt 0) {
            $v = "$($prop[0].Value)".Trim()
            if ($v) { return $v }
        }
    }
    return ''
}

function Read-LineasArchivo {
    param([string]$ruta)

    $bytes = [System.IO.File]::ReadAllBytes($ruta)
    $enc = New-Object System.Text.UTF8Encoding($false)

    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) {
        $enc = [System.Text.Encoding]::Unicode
    } elseif ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF) {
        $enc = [System.Text.Encoding]::BigEndianUnicode
    }

    $texto = $enc.GetString($bytes).TrimStart([char]0xFEFF)
    return @($texto -split "\r?\n" | Where-Object { "$_".Trim() })
}

function Get-TrabajosCsv {
    param([string]$ruta)

    Write-Paso "Leyendo $ruta"

    $lineas = @(Read-LineasArchivo -ruta $ruta)
    if ($lineas.Count -eq 0) { throw 'El archivo esta vacio.' }

    $primera = "$($lineas[0])".Trim()

    # Formato 1: lista simple, una linea por UUID (sin encabezado).
    if ($primera -match $patronGuid) {
        Write-Dim 'Formato: lista simple de UUID'

        $trabajos = @()
        $ignoradas = 0
        foreach ($linea in $lineas) {
            $uuid = "$linea".Trim()
            if ($uuid -notmatch $patronGuid) { $ignoradas++; continue }

            $trabajos += [pscustomobject]@{
                Archivo     = ''
                UUID        = $uuid
                Rfcs        = if ($RfcEmpresa) { @($RfcEmpresa) } else { @() }
                Referencia  = Get-ReferenciaTrabajo -referenciaCsv ''
                Observacion = Get-ObservacionTrabajo -observacionCsv ''
            }
        }
        if ($ignoradas -gt 0) { Write-Warn "Lineas ignoradas (no son UUID): $ignoradas" }
        return $trabajos
    }

    # Excel a veces escribe una primera linea "sep=;" que no es encabezado.
    $delim = ''
    if ($primera -match '^sep=(.)$') {
        $delim = $Matches[1]
        $lineas = @($lineas | Select-Object -Skip 1)
        if ($lineas.Count -eq 0) { throw 'El CSV solo tiene la linea sep= y ningun dato.' }
        $primera = "$($lineas[0])".Trim()
        Write-Dim "Excel sep= detectado: '$delim'"
    }

    # Detectar el delimitador en la linea de encabezados.
    if (-not $delim) {
        $delim = ';'
        $cuenta = @{
            ';'  = ($primera.Length - $primera.Replace(';', '').Length)
            ','  = ($primera.Length - $primera.Replace(',', '').Length)
            "`t" = ($primera.Length - $primera.Replace("`t", '').Length)
        }
        $mejor = $cuenta.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 1
        if ($mejor.Value -gt 0) { $delim = $mejor.Key }
        Write-Dim "Delimitador detectado: '$delim'"
    }

    $filas = @($lineas | ConvertFrom-Csv -Delimiter $delim)
    if (-not $filas -or $filas.Count -eq 0) { throw 'El CSV no tiene filas de datos.' }

    $nombresUuid = @('UUID', 'Uuid', 'FolioFiscal', 'Folio Fiscal', 'UuidFiscal', 'Timbre', 'Cfdi')
    $nombresRef  = @('Referencia', 'Ref', 'Reference')
    $nombresObs  = @('Observacion', 'Observaciones', 'Obs', 'Notes')
    $nombresRfc  = @('Rfc', 'RFC', 'RfcEmpresa')

    $trabajos = @()
    $sinUuid = 0

    foreach ($f in $filas) {
        $uuid = Get-ValorColumna -fila $f -nombres $nombresUuid

        # Si no hay columna reconocible y el CSV trae una sola columna, usarla.
        if (-not $uuid) {
            $props = @($f.PSObject.Properties)
            if ($props.Count -eq 1) { $uuid = "$($props[0].Value)".Trim() }
        }

        if (-not $uuid) { $sinUuid++; continue }

        $obs = Get-ValorColumna -fila $f -nombres $nombresObs
        $rfc = Get-ValorColumna -fila $f -nombres $nombresRfc
        if (-not $rfc) { $rfc = $RfcEmpresa }

        $trabajos += [pscustomobject]@{
            Archivo     = ''
            UUID        = $uuid
            Rfcs        = if ($rfc) { @($rfc) } else { @() }
            Referencia  = Get-ReferenciaTrabajo -referenciaCsv (Get-ValorColumna -fila $f -nombres $nombresRef)
            Observacion = Get-ObservacionTrabajo -observacionCsv $obs
        }
    }

    if ($sinUuid -gt 0) { Write-Warn "Filas sin UUID ignoradas: $sinUuid" }
    return $trabajos
}

function Get-TrabajosCarpeta {
    param([string]$ruta)

    if (-not (Test-Path $ruta)) { throw "No existe la carpeta: $ruta" }

    Write-Paso "Leyendo XML de $ruta"
    $archivos = @(Get-ChildItem -Path $ruta -Filter *.xml -File -Recurse -ErrorAction SilentlyContinue)
    Write-Ok "XML encontrados: $($archivos.Count)"

    $trabajos = @()
    $vistos = @{}
    $sinUuid = 0

    foreach ($a in $archivos) {
        try {
            $d = Get-DatosXml -archivo $a.FullName
            if (-not $d -or -not $d.UUID -or $d.UUID -notmatch $patronGuid) {
                $sinUuid++
                Write-Dim "sin UUID: $($a.Name)"
                continue
            }

            $claveUuid = $d.UUID.ToUpperInvariant()
            if ($vistos.ContainsKey($claveUuid)) { continue }
            $vistos[$claveUuid] = $true

            $rfcs = @($d.RfcReceptor, $d.RfcEmisor) | Where-Object { $_ } | Select-Object -Unique

            $trabajos += [pscustomobject]@{
                Archivo     = $a.FullName
                UUID        = $d.UUID
                Rfcs        = @($rfcs)
                Referencia  = Get-ReferenciaTrabajo -referenciaCsv '' -serie $d.Serie -folio $d.Folio
                Observacion = Get-ObservacionTrabajo -observacionCsv ''
            }
        } catch {
            Write-Dim "error leyendo $($a.Name): $($_.Exception.Message)"
        }
    }

    if ($sinUuid -gt 0) { Write-Warn "XML ignorados sin UUID: $sinUuid" }
    return $trabajos
}

if ($Csv) {
    $trabajos = @(Get-TrabajosCsv -ruta $Csv)
} else {
    $trabajos = @(Get-TrabajosCarpeta -ruta $Carpeta)
}
if ($trabajos.Count -eq 0) { throw 'No hay documentos por procesar.' }

Write-Ok "Documentos a procesar: $($trabajos.Count)"

# ---------------------------------------------------------------------------
# 10. Procesar
# ---------------------------------------------------------------------------
function New-ResultadoAdd {
    param(
        [string]$archivo = '',
        [string]$uuid = '',
        [string]$guid = '',
        $emp = $null,
        [string]$referencia = '',
        [string]$observacion = '',
        [string]$referenciaLeida = '',
        [string]$observacionLeida = '',
        [string]$estatus = '',
        [string]$estado = '',
        [string]$mensaje = ''
    )

    [pscustomobject][ordered]@{
        Archivo          = $archivo
        UUID             = $uuid
        GuidDocument     = $guid
        Empresa          = if ($emp) { "$($emp.Nombre)" } else { '' }
        EmpresaGuid      = if ($emp) { "$($emp.Guid)" } else { '' }
        Referencia       = $referencia
        Observacion      = $observacion
        ReferenciaLeida  = $referenciaLeida
        ObservacionLeida = $observacionLeida
        Estatus          = $estatus
        Estado           = $estado
        Mensaje          = $mensaje
    }
}

$resultados = @()
$i = 0

foreach ($t in $trabajos) {
    $i++
    $uuid = $t.UUID
    $ref  = $t.Referencia
    $obs  = $t.Observacion
    $rfcs = @($t.Rfcs)

    Write-Host ''
    Write-Paso "[$i/$($trabajos.Count)] UUID $uuid"
    if ($t.Archivo) { Write-Host "    Archivo: $(Split-Path $t.Archivo -Leaf)" }
    Write-Host "    Referencia: $ref"
    Write-Host "    Observacion: $obs"

    if (-not $uuid -or $uuid -notmatch $patronGuid) {
        Write-Err 'UUID invalido'
        $resultados += New-ResultadoAdd -archivo $t.Archivo -uuid $uuid -referencia $ref -observacion $obs -estado 'ERROR' -mensaje 'UUID invalido'
        continue
    }

    $candidatas = @(Get-EmpresasCandidatas -rfcs $rfcs)
    if ($SoloDiagnostico) { Write-Dim "indices a revisar: $($candidatas.Count)" }

    $hallados = @(Find-Documentos -uuid $uuid -candidatas $candidatas)

    # Si el RFC no coincidio con ninguna empresa, buscar en todas (y avisar).
    # Nunca se hace si el usuario eligio empresas: eso seria contradecir su seleccion.
    if ($hallados.Count -eq 0 -and -not $script:busquedaRestringida) {
        Write-Warn 'No se encontro con el RFC; buscando en todas las empresas...'
        $hallados = @(Find-Documentos -uuid $uuid -candidatas @(Get-EmpresasConDocumentos))
    }

    if ($hallados.Count -eq 0) {
        $motivo = if ($script:empresasElegidas.Count -gt 0) {
            "UUID no encontrado en las $($script:empresasElegidas.Count) empresas seleccionadas"
        } else {
            'UUID no encontrado en el ADD'
        }
        Write-Err $motivo
        $resultados += New-ResultadoAdd -archivo $t.Archivo -uuid $uuid -referencia $ref -observacion $obs -estado 'ERROR' -mensaje $motivo
        continue
    }

    $claveSeleccion = if ($rfcs.Count -gt 0) { ($rfcs -join ',') } else { 'GLOBAL' }
    $hallado = Select-EmpresaInteractiva -hallados $hallados -clave $claveSeleccion

    if (-not $hallado) {
        Write-Err "El UUID existe en $($hallados.Count) empresas y no se eligio ninguna"
        $resultados += New-ResultadoAdd -archivo $t.Archivo -uuid $uuid -referencia $ref -observacion $obs -estado 'AMBIGUO' -mensaje 'Existe en varias empresas'
        continue
    }

    $gd  = $hallado.GuidDocument
    $emp = $hallado.Empresa
    $refLeida = "$($hallado.Datos['ReferenceApp'])"
    $obsLeida = "$($hallado.Datos['NotesApp'])"
    $estatus  = "$($hallado.Datos['MetadataEstatusApp'])"

    Write-Ok "GuidDocument: $gd"
    Write-Dim "Empresa: $($emp.Nombre) [$($emp.Guid)]"

    if ($SoloDiagnostico) {
        Write-Host "    ReferenceApp actual: '$refLeida'"
        Write-Host "    NotesApp actual:     '$obsLeida'"
        Write-Host "    Estatus:             '$estatus'"
    }

    if (-not $ref -and -not $obs) {
        Write-Warn 'Sin referencia ni observacion: no hay nada que escribir'
        $resultados += New-ResultadoAdd -archivo $t.Archivo -uuid $uuid -guid $gd -emp $emp -referencia '' -observacion '' -referenciaLeida $refLeida -observacionLeida $obsLeida -estatus $estatus -estado 'SIN_CAMBIOS'
        continue
    }

    if ($SoloDiagnostico -or $WhatIf) {
        Write-Warn 'SIMULACION: no se escribe nada'
        $resultados += New-ResultadoAdd -archivo $t.Archivo -uuid $uuid -guid $gd -emp $emp -referencia $ref -observacion $obs -referenciaLeida $refLeida -observacionLeida $obsLeida -estatus $estatus -estado 'SIMULADO'
        continue
    }

    try {
        Set-SesionEmpresa -emp $emp

        if ($ref) {
            $ds.SetMetadataApp($sessionGuid, $gd, [SaciReferences.DigitalStorageDocStyleService.MetadataAppType]::ReferenceApp, $ref)
        }
        if ($obs) {
            $ds.SetMetadataApp($sessionGuid, $gd, [SaciReferences.DigitalStorageDocStyleService.MetadataAppType]::NotesApp, $obs)
        }

        $refLeida = $ds.GetMetadataApp($sessionGuid, $gd, [SaciReferences.DigitalStorageDocStyleService.MetadataAppType]::ReferenceApp)
        $obsLeida = $ds.GetMetadataApp($sessionGuid, $gd, [SaciReferences.DigitalStorageDocStyleService.MetadataAppType]::NotesApp)

        $okRef = (-not $ref) -or ($refLeida -eq $ref)
        $okObs = (-not $obs) -or ($obsLeida -eq $obs)

        if ($okRef -and $okObs) {
            Write-Ok "Metadatos actualizados (Ref='$refLeida' Obs='$obsLeida')"
            $resultados += New-ResultadoAdd -archivo $t.Archivo -uuid $uuid -guid $gd -emp $emp -referencia $ref -observacion $obs -referenciaLeida $refLeida -observacionLeida $obsLeida -estatus $estatus -estado 'OK'
        } else {
            Write-Err "Verificacion fallo (Ref='$refLeida' Obs='$obsLeida')"
            $resultados += New-ResultadoAdd -archivo $t.Archivo -uuid $uuid -guid $gd -emp $emp -referencia $ref -observacion $obs -referenciaLeida $refLeida -observacionLeida $obsLeida -estatus $estatus -estado 'VERIFICAR' -mensaje "Leido: Ref='$refLeida' Obs='$obsLeida'"
        }
    } catch {
        $msg = if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { $_.Exception.Message }
        Write-Err "Error: $msg"
        $resultados += New-ResultadoAdd -archivo $t.Archivo -uuid $uuid -guid $gd -emp $emp -referencia $ref -observacion $obs -referenciaLeida $refLeida -observacionLeida $obsLeida -estatus $estatus -estado 'ERROR' -mensaje $msg
    }
}

try { $ds.Close() } catch { $ds.Abort() }
try { $dg.Close() } catch { $dg.Abort() }
try { $scl.Close() } catch { $scl.Abort() }

# ---------------------------------------------------------------------------
# 11. Resultado
# ---------------------------------------------------------------------------
if ($JsonOut) {
    $resumen = [ordered]@{}
    foreach ($g in @($resultados | Group-Object Estado)) { $resumen[$g.Name] = [int]$g.Count }

    Write-JsonArchivo -datos ([pscustomobject][ordered]@{
        ok         = $true
        resultados = @($resultados)
        resumen    = $resumen
    }) -ruta $JsonOut

    if ($script:erroresIndice -gt 0) { Write-Warn "Indices con error de busqueda: $($script:erroresIndice)" }
    return
}

if (-not $ResultadoCsv) {
    if ($Csv) { $ResultadoCsv = [IO.Path]::ChangeExtension($Csv, '.resultado.csv') }
    else      { $ResultadoCsv = Join-Path $Carpeta 'resultado_add.csv' }
}

$resultados | Export-Csv -Path $ResultadoCsv -NoTypeInformation -Encoding UTF8 -Delimiter ';'

Write-Host ''
Write-Paso 'Resumen'
$resultados | Group-Object Estado | ForEach-Object { Write-Host "    $($_.Name): $($_.Count)" }
if ($script:erroresIndice -gt 0) { Write-Warn "Indices con error de busqueda: $($script:erroresIndice)" }
Write-Ok "Resultado guardado en $ResultadoCsv"
