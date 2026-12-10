<#
.SYNOPSIS
  Construye la sonda: un .accdb con un frmSplash de arranque (propiedad StartupForm, sin AutoExec) y datos
  moqueados, y lo compila a .accde con New-Accde.ps1.
.DESCRIPTION
  Replica el patron de Form_frmSplash de No Conformidades (00_NO_CONFORMIDADES/src/forms/Form_frmSplash.cls:14-40):
  Form_Open lee Command() (rama /dev), lee TbConfiguracionBackends con la misma consulta que
  LeeConfiguracionLocal (src/modules/VariablesGlobales.bas:686-720) y escribe el marcador con la version,
  el build y Command(). Tabla moqueada con las columnas del front real. El formulario de inicio no corre al abrir
  por COM; corre solo con MSACCESS.EXE. ASCII (PowerShell 5.1). Solo se cierran los PID lanzados aqui.
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string]$Destino, [string]$DestinoAccdb)

$ErrorActionPreference = 'Stop'
$aqui = Split-Path -Parent $MyInvocation.MyCommand.Path
Add-Type -Namespace Uat -Name Win -MemberDefinition '[DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid);'
$base = if ($env:UAT_TRABAJO) { $env:UAT_TRABAJO } else { Join-Path $env:ProgramData 'a2w-uat' }   # NO %TEMP%: Office no confia en ubicaciones bajo Temp
if (-not (Test-Path -LiteralPath $base)) { [void](New-Item -ItemType Directory -Path $base) }
$tmp = Join-Path $base ('uat-sonda-' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $tmp)
$key = 'HKCU:\Software\Microsoft\Office\16.0\Access\Security\Trusted Locations\Uat' + [guid]::NewGuid().ToString('N').Substring(0, 8)
$src = Join-Path $tmp 'Sonda.accdb'
$pids = New-Object System.Collections.Generic.List[int]

$codigo = @'
Private Sub Form_Open(Cancel As Integer)
    Dim rs As DAO.Recordset, f As Integer, d As String, m As String
    Open "C:\Users\adm1\AppData\Local\Temp\uat-trace.txt" For Output As #9: Print #9, "entra": Close #9
    If Len(Nz(Command(), "")) = 0 Then Exit Sub   ' sin /cmd (automatizacion al compilar): no hacer nada
    On Error GoTo Fin
    d = Environ$("APPDATA") & "\Aplicaciones DYSN\"
    If Dir(d, vbDirectory) = "" Then MkDir d
    d = d & "Sonda\"
    If Dir(d, vbDirectory) = "" Then MkDir d
    f = FreeFile
    Open d & "marcador.txt" For Output As #f
    Print #f, "AccessVer=" & SysCmd(7)
    Print #f, "Build=" & Application.Build
    Print #f, "Version=" & Application.Version
    Print #f, "EsRuntime=" & SysCmd(6)
    Print #f, "Command=" & Nz(Command(), "")
    Print #f, "ModoDev=" & CStr(InStr(1, Nz(Command(), ""), "/dev", vbTextCompare) <> 0)
    Set rs = CurrentDb.OpenRecordset("SELECT TOP 1 * FROM TbConfiguracionBackends;")
    Print #f, "BackendActivo=" & Nz(rs!backendActivo, "PROD")
    Print #f, "IDAplicacion=" & Nz(rs!IDAplicacion, "")
    Print #f, "RutaDirectorioAplicacion_PROD=" & Nz(rs!RutaDirectorioAplicacion_PROD, "")
    rs.Close
    Close #f
Fin:
    If Err.Number <> 0 Then
        m = Err.Number & " " & Err.Description
        On Error Resume Next
        Close
        f = FreeFile
        Open d & "error.txt" For Output As #f
        Print #f, m
        Close #f
    End If
    DoCmd.Quit acQuitSaveNone
End Sub
'@

function New-Acc {
    $a = New-Object -ComObject Access.Application
    $a.Visible = $false
    $p = 0
    [void][Uat.Win]::GetWindowThreadProcessId([IntPtr]$a.hWndAccessApp(), [ref]$p)
    if ($p) { $pids.Add($p) }
    $a
}
try {
    [void](New-Item -Path $key -Force)
    New-ItemProperty -Path $key -Name Path -Value ($tmp + '\') -PropertyType String | Out-Null
    New-ItemProperty -Path $key -Name AllowSubfolders -Value 1 -PropertyType DWord | Out-Null
    $a = New-Acc
    $a.NewCurrentDatabase($src)
    $db = $a.CurrentDb()
    # Datos moqueados: mismas columnas que TbConfiguracionBackends del front real (NoConformidades.accdb).
    [void]$db.Execute('CREATE TABLE TbConfiguracionBackends (ID LONG, IDAplicacion LONG, BackendActivo TEXT(50), BackendTest TEXT(255), BackendProduccion TEXT(255), BackendSandbox TEXT(255), PasswordBackend TEXT(255), RutaDirectorioAplicacion_PROD TEXT(255), RutaDirectorioAplicacion_LOCAL TEXT(255), DiasAvisoAnesDeCierrePrevisto LONG, EnPruebas TEXT(10), CarpetaDatosReales TEXT(255), CarpetaDatosPrueba TEXT(255), CarpetaDatosLocal TEXT(255))')
    [void]$db.Execute("INSERT INTO TbConfiguracionBackends (ID, IDAplicacion, BackendActivo, BackendProduccion, RutaDirectorioAplicacion_PROD, DiasAvisoAnesDeCierrePrevisto, EnPruebas) VALUES (1, 8, 'PROD', 'D:\Aplicaciones_dys\Aplicaciones PpD\Sonda\Sonda_Datos.accdb', 'D:\Aplicaciones_dys\Aplicaciones PpD\Sonda\', 15, 'No')")
    $f = $a.CreateForm(); $nm = $f.Name
    $f.HasModule = $true
    $f.Module.AddFromString($codigo)
    $f.OnOpen = '[Event Procedure]'
    $a.DoCmd.Close(2, $nm, 1)
    $a.DoCmd.Rename('frmSplash', 2, $nm)
    foreach ($p in @(@('StartupForm', 'frmSplash'), @('AppTitle', 'Sonda UAT'))) { $db.Properties.Append($db.CreateProperty($p[0], 10, $p[1])) }
    $db.Properties.Append($db.CreateProperty('StartUpShowDBWindow', 1, $false))
    $a.RunCommand(126)
    $a.CloseCurrentDatabase()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($db)
    try { $a.Quit(2) } catch { Write-Verbose "quit: $_" }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($a); $a = $null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers(); Start-Sleep -Seconds 2
    if ($DestinoAccdb) { Copy-Item -LiteralPath $src -Destination $DestinoAccdb -Force }
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $aqui 'New-Accde.ps1') -Origen $src -Destino $Destino
    if ($LASTEXITCODE -ne 0) { throw 'New-Accde.ps1 fallo' }
}
finally {
    if ($a) { try { $a.Quit(2) } catch { Write-Verbose "quit: $_" } }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers(); Start-Sleep -Seconds 1
    foreach ($id in $pids) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
    if (Test-Path $key) { Remove-Item -Path $key -Recurse -Force }
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}
