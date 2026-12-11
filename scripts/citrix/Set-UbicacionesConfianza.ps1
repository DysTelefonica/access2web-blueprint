<#
.SYNOPSIS
  Configura las ubicaciones de confianza de Access para los usuarios del servidor (directiva de usuario por perfil).
.DESCRIPTION
  Office solo lee las ubicaciones de confianza en HKCU (ni HKLM\SOFTWARE\Policies ni HKLM\SOFTWARE\Microsoft
  tienen efecto; ver docs/07-migracion/citrix/uat-infraestructura-ensayo.md). Por eso se escribe la directiva
  HKCU\Software\Policies\Microsoft\Office\16.0\Access\Security\Trusted Locations\Location<N> (Path, AllowSubfolders=1)
  en el perfil de cada usuario y en el perfil por defecto (Default), que heredan los usuarios nuevos. Si el usuario
  no tiene la sesion abierta, su NTUSER.DAT se carga y se descarga en esta ejecucion.
  Idempotente: si ya existe una entrada con la misma ruta (leida sin expandir) la actualiza; una segunda ejecucion
  no cambia nada. Necesita administrador. -Simulacro solo informa.
  Salida: <OK|CAMBIO|SIMULACRO>|<usuario>|<ruta>|<clave>.
  Rutas por defecto (las que necesita produccion): la carpeta de datos del servidor (D:\Aplicaciones_dys\) y la de
  los fronts de cada usuario (%APPDATA%\Aplicaciones DYSN\), con subcarpetas. Con -Literal, la segunda se escribe
  con la ruta real del perfil (para el caso en que la directiva no expanda %APPDATA%). ASCII (PowerShell 5.1).
#>
[CmdletBinding()]
param(
    [string[]]$Usuarios = @('aroman', 'jfelix', 'svc_automatizacion'),
    [string[]]$Rutas = @('D:\Aplicaciones_dys\', '%APPDATA%\Aplicaciones DYSN\'),
    [switch]$Literal,
    [switch]$Simulacro
)

$ErrorActionPreference = 'Stop'
$sub = 'Software\Policies\Microsoft\Office\16.0\Access\Security\Trusted Locations'
if (-not $Simulacro) {
    $admin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    if (-not $admin) { throw 'hace falta administrador para cargar perfiles y escribir en HKU' }
}

function Set-EnPerfil([string]$Etiqueta, [string]$Raiz, [string]$Perfil) {
    $base = "Registry::$Raiz\$sub"
    foreach ($ruta in $Rutas) {
        $r = if ($Literal -and $Perfil -and $ruta -like '%APPDATA%*') { $ruta.Replace('%APPDATA%', "$Perfil\AppData\Roaming") } else { $ruta }
        if (-not $r.EndsWith('\')) { $r += '\' }
        $tipo = if ($r -like '*%*') { 'ExpandString' } else { 'String' }
        $entradas = @(); if (Test-Path -LiteralPath $base) {
            $entradas = @(Get-ChildItem -LiteralPath $base | ForEach-Object { [pscustomobject]@{ N = $_.PSChildName; P = $_.GetValue('Path', $null, 'DoNotExpandEnvironmentNames'); T = $_.GetValueKind('Path'); S = $_.GetValue('AllowSubfolders') } })
        }
        $e = $entradas | Where-Object { $_.P -ieq $r } | Select-Object -First 1
        if ($e -and $e.S -eq 1 -and "$($e.T)" -eq $tipo) { Write-Output "OK|$Etiqueta|$r|$($e.N)"; continue }
        $n = if ($e) { $e.N } else { $i = 1; while ($entradas.N -contains "Location$i") { $i++ }; "Location$i" }
        if ($Simulacro) { Write-Output "SIMULACRO|$Etiqueta|$r|$n"; continue }
        $k = "$base\$n"
        [void](New-Item -Path $k -Force)
        New-ItemProperty -Path $k -Name Path -Value $r -PropertyType $tipo -Force | Out-Null
        New-ItemProperty -Path $k -Name AllowSubfolders -Value 1 -PropertyType DWord -Force | Out-Null
        Write-Output "CAMBIO|$Etiqueta|$r|$n"
    }
}

foreach ($u in $Usuarios) {
    $cuenta = Get-LocalUser -Name $u -ErrorAction SilentlyContinue
    if (-not $cuenta) { Write-Output "OMITIDO|$u|la cuenta no existe|-"; continue }
    $sid = $cuenta.SID.Value
    $perf = Get-CimInstance Win32_UserProfile | Where-Object { $_.SID -eq $sid } | Select-Object -First 1
    if (-not $perf) { Write-Output "OMITIDO|$u|sin perfil todavia: se hereda del perfil por defecto|-"; continue }
    if (Test-Path "Registry::HKEY_USERS\$sid") { Set-EnPerfil $u "HKEY_USERS\$sid" $perf.LocalPath; continue }
    $tmp = "HKU\UatConfianza_$u"
    & reg.exe load $tmp "$($perf.LocalPath)\NTUSER.DAT" | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "no se pudo cargar el perfil de $u" }
    try { Set-EnPerfil $u "HKEY_USERS\UatConfianza_$u" $perf.LocalPath }
    finally { [GC]::Collect(); [GC]::WaitForPendingFinalizers(); & reg.exe unload $tmp | Out-Null }
}
# Perfil por defecto: lo heredan los usuarios que aun no han iniciado sesion
$def = "$env:SystemDrive\Users\Default\NTUSER.DAT"
if (Test-Path -LiteralPath $def) {
    & reg.exe load 'HKU\UatConfianza_Default' $def | Out-Null
    if ($LASTEXITCODE -ne 0) { throw 'no se pudo cargar el perfil por defecto' }
    try { Set-EnPerfil 'Default' 'HKEY_USERS\UatConfianza_Default' $null }
    finally { [GC]::Collect(); [GC]::WaitForPendingFinalizers(); & reg.exe unload 'HKU\UatConfianza_Default' | Out-Null }
}
