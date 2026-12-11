<#
.SYNOPSIS
  Crea un .accde desde un .accdb con el Access completo de desarrollo (equivale a "Crear ACCDE": SysCmd 603).
.DESCRIPTION
  Copia el origen a una carpeta temporal con ubicacion de confianza HKCU (se elimina al terminar), lo
  compila (RunCommand 126) en una instancia A y la cierra; una instancia B limpia, sin base abierta, llama
  a SysCmd 603. Variables de entorno opcionales (nunca se imprimen): UAT_SRC_PWD = clave del origen (la
  copia se abre por DAO con ella y se le quita antes de compilar); UAT_DST_PWD = clave que se pone al
  .accde final (el estado de produccion: el front del servidor lleva clave). Solo se cierran los PID
  lanzados aqui. Imprime BUILD|<version>|<build>|<PID-A>|<PID-B> y CLAVE|<estado>. ASCII (PowerShell 5.1).
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string]$Origen, [Parameter(Mandatory)][string]$Destino)

$ErrorActionPreference = 'Stop'
Add-Type -Namespace Uat -Name Win -MemberDefinition '[DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid);'
$base = if ($env:UAT_TRABAJO) { $env:UAT_TRABAJO } else { Join-Path $env:ProgramData 'a2w-uat' }   # NO %TEMP%: Office no confia en ubicaciones bajo Temp
if (-not (Test-Path -LiteralPath $base)) { [void](New-Item -ItemType Directory -Path $base) }
$tmp = Join-Path $base ('uat-accde-' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $tmp)
$key = 'HKCU:\Software\Microsoft\Office\16.0\Access\Security\Trusted Locations\Uat' + [guid]::NewGuid().ToString('N').Substring(0, 8)
$pids = New-Object System.Collections.Generic.List[int]
$src = Join-Path $tmp 'origen.accdb'
$dst = Join-Path $tmp 'origen.accde'
$pwdSrc = $env:UAT_SRC_PWD
$pwdDst = $env:UAT_DST_PWD

function New-Acc {
    $a = New-Object -ComObject Access.Application
    $a.Visible = $false
    $p = 0
    [void][Uat.Win]::GetWindowThreadProcessId([IntPtr]$a.hWndAccessApp(), [ref]$p)
    if ($p) { $pids.Add($p) }
    $a
}
function Close-Acc($a) { if ($a) { try { $a.Quit(2) } catch { Write-Verbose "quit: $_" }; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($a) } }
function Set-Clave($ruta, $vieja, $nueva) {
    $e = New-Object -ComObject DAO.DBEngine.120
    $cn = if ($vieja) { ';PWD=' + $vieja } else { '' }
    $db = $e.OpenDatabase($ruta, $true, $false, $cn)   # exclusivo, lectura/escritura
    $db.NewPassword($vieja, $nueva); $db.Close()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($db); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($e)
}
try {
    [void](New-Item -Path $key -Force)
    New-ItemProperty -Path $key -Name Path -Value ($tmp + '\') -PropertyType String | Out-Null
    New-ItemProperty -Path $key -Name AllowSubfolders -Value 1 -PropertyType DWord | Out-Null
    Copy-Item -LiteralPath $Origen -Destination $src
    if ($pwdSrc) { Set-Clave $src $pwdSrc '' }

    $a = New-Acc
    $bA = $pids[$pids.Count - 1]
    $ver = "{0}|{1}" -f $a.Version, $a.Build
    $a.OpenCurrentDatabase($src)
    try { $a.RunCommand(126) } catch { Write-Verbose "compilar: $_" }
    $a.CloseCurrentDatabase()
    Close-Acc $a; $a = $null
    Start-Sleep -Seconds 2
    if (Test-Path ([IO.Path]::ChangeExtension($src, 'laccdb'))) { Write-Verbose 'queda .laccdb del origen' }

    $b = New-Acc
    $bB = $pids[$pids.Count - 1]
    $rc = [System.__ComObject].InvokeMember('SysCmd', [Reflection.BindingFlags]::InvokeMethod, $null, $b, @([int]603, [string]$src, [string]$dst))
    for ($i = 0; $i -lt 40 -and -not (Test-Path -LiteralPath $dst); $i++) { Start-Sleep -Seconds 1 }
    Close-Acc $b; $b = $null
    for ($i = 0; $i -lt 10 -and -not (Test-Path -LiteralPath $dst); $i++) { Start-Sleep -Seconds 1 }
    if (-not (Test-Path -LiteralPath $dst)) { throw ("SysCmd 603 devolvio [{0}] y no genero el .accde; carpeta: {1}" -f $rc, ((Get-ChildItem $tmp -Force | ForEach-Object Name) -join ', ')) }
    Write-Output ("BUILD|{0}|{1}|{2}" -f $ver, $bA, $bB)
    if ($pwdDst) {
        Set-Clave $dst '' $pwdDst
        $sinClave = $true
        try { $e = New-Object -ComObject DAO.DBEngine.120; $d = $e.OpenDatabase($dst, $false, $true); $d.Close() } catch { $sinClave = $false }
        Write-Output ("CLAVE|conservada|{0}" -f $(if ($sinClave) { 'NO (abre sin clave)' } else { 'SI (no abre sin clave)' }))
    }
    Copy-Item -LiteralPath $dst -Destination $Destino -Force
}
finally {
    foreach ($o in 'a', 'b') { $v = Get-Variable $o -ValueOnly -ErrorAction SilentlyContinue; if ($v) { Close-Acc $v } }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers(); Start-Sleep -Seconds 1
    foreach ($id in $pids) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }   # solo los PID lanzados aqui
    if (Test-Path $key) { Remove-Item -Path $key -Recurse -Force }
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}
