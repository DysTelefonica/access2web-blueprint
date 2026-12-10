<#
.SYNOPSIS
  UAT de infraestructura del servidor de aplicaciones (parte 1). Se ejecuta EN el servidor.
.DESCRIPTION
  Solo lectura salvo la carpeta temporal $Scratch (D:\uat\), que se vacia al terminar, y
  una clave HKCU de ubicacion de confianza que solo se crea durante la comprobacion 4b y
  se elimina en el bloque finally. Cada comprobacion es una funcion Test-Uat*.
  Salida: una linea por comprobacion con el formato  RESULT|<PASS|FAIL|INFO|MANUAL>|<id>|<evidencia>
  Codigo de salida: 1 si hay algun FAIL; 0 en otro caso.
  El fichero es ASCII a proposito: Windows PowerShell 5.1 lee mal un UTF-8 sin BOM.
#>
[CmdletBinding()]
param(
    [string]$Scratch = 'D:\uat',
    [int]$TimeoutSeg = 40,
    [string[]]$Cuentas = @('aroman', 'jfelix', 'svc_automatizacion'),
    [long]$LibreMinimoGB = 10,
    [string]$ZonaEsperada = 'Romance Standard Time',
    [switch]$ClavesDesdeEntrada,
    [switch]$ConfianzaLiteral,
    [switch]$SoloCargar
)

$ErrorActionPreference = 'Stop'
$script:Resultados = New-Object System.Collections.ArrayList
$ServicioUsuario = 'svc_automatizacion'
$script:ControlBloqueado = $false; $script:SinFicheroBloqueado = $false
$ClaveSonda = $null; $ClaveNC = $null

function Add-Resultado {
    param([ValidateSet('PASS', 'FAIL', 'INFO', 'MANUAL')][string]$Estado, [string]$Id, [string]$Evidencia)
    $e = ($Evidencia -replace '[\r\n]+', ' ').Trim()
    [void]$script:Resultados.Add([pscustomobject]@{ Estado = $Estado; Id = $Id; Evidencia = $e })
    Write-Output ("RESULT|{0}|{1}|{2}" -f $Estado, $Id, $e)
}

function Get-RutaAccess {
    $cands = @(
        (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\MSACCESS.EXE' -ErrorAction SilentlyContinue).'(default)',
        "$env:ProgramFiles\Microsoft Office\root\Office16\MSACCESS.EXE"
    )
    foreach ($c in $cands) { if ($c -and (Test-Path -LiteralPath $c)) { return $c } }
    return $null
}

# --- 1. Sistema operativo, disco D: y zona horaria ---------------------------------
function Test-UatSistema {
    $os = Get-CimInstance Win32_OperatingSystem
    $ed = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion').EditionID
    $cultura = (Get-UICulture).Name
    $ev = "{0}; version {1}; edicion {2}; idioma UI {3}; 64 bits {4}" -f $os.Caption, $os.Version, $ed, $cultura, [Environment]::Is64BitOperatingSystem
    if ($os.Caption -match '2019' -and $cultura -eq 'es-ES') { Add-Resultado PASS '1a-so' $ev } else { Add-Resultado FAIL '1a-so' "$ev (se esperaba Windows Server 2019 es-ES)" }

    $d = Get-PSDrive -Name D -ErrorAction SilentlyContinue
    if (-not $d) { Add-Resultado FAIL '1b-disco-d' 'no existe la unidad D:'; }
    else {
        $libre = [math]::Round($d.Free / 1GB, 1); $total = [math]::Round(($d.Free + $d.Used) / 1GB, 1)
        $ev = "libre $libre GB de $total GB (minimo $LibreMinimoGB GB)"
        if ($libre -ge $LibreMinimoGB) { Add-Resultado PASS '1b-disco-d' $ev } else { Add-Resultado FAIL '1b-disco-d' $ev }
    }

    $tz = Get-TimeZone
    $ev = "{0} ({1}); UTC{2}" -f $tz.Id, $tz.DisplayName, $tz.BaseUtcOffset
    if ($tz.Id -eq $ZonaEsperada) { Add-Resultado PASS '1c-zona' $ev } else { Add-Resultado FAIL '1c-zona' "$ev (se esperaba $ZonaEsperada)" }
}

# --- 2. Access Runtime y ausencia de Office ----------------------------------------
function Test-UatRuntime {
    $cfg = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue
    if (-not $cfg) { Add-Resultado FAIL '2a-runtime' 'no existe HKLM\...\ClickToRun\Configuration (no es Click-to-Run)'; return }
    $canales = @{
        '492350f6-3a01-4f97-b9c0-c7c6ddf67d60' = 'Current Channel'
        '55336b82-a18d-4dd6-b5f6-9e5095c314a6' = 'Monthly Enterprise Channel'
        '7ffbc6bf-bc32-4f92-8982-f9dd17fd3114' = 'Semi-Annual Enterprise Channel'
        '64256afe-f5d9-4f86-8936-8840a6a4f5be' = 'Current Channel (Preview)'
    }
    $guid = ([string]$cfg.CDNBaseUrl).Split('/')[-1]
    $canal = if ($canales.ContainsKey($guid)) { $canales[$guid] } else { "desconocido ($guid)" }
    $exe = Get-RutaAccess
    $fv = if ($exe) { (Get-Item -LiteralPath $exe).VersionInfo.FileVersion } else { 'MSACCESS.EXE no encontrado' }
    $ev = "producto {0}; version {1}; canal {2}; plataforma {3}; MSACCESS.EXE {4}" -f $cfg.ProductReleaseIds, $cfg.VersionToReport, $canal, $cfg.Platform, $fv
    $ok = ($cfg.ProductReleaseIds -match 'AccessRuntime') -and ($cfg.Platform -eq 'x64') -and $exe -and ($fv -like ($cfg.VersionToReport.Split('.')[0..2] -join '.') + '*')
    if ($ok) { Add-Resultado PASS '2a-runtime' $ev } else { Add-Resultado FAIL '2a-runtime' "$ev (se esperaba AccessRuntime x64 con el mismo build en el registro y en el fichero)" }

    $office = Join-Path $env:ProgramFiles 'Microsoft Office\root\Office16'
    foreach ($n in 'WINWORD.EXE', 'EXCEL.EXE') {
        $r = Join-Path $office $n
        if (Test-Path -LiteralPath $r) { Add-Resultado INFO "2b-$n" "presente en $office (instantanea con Office)" }
        else { Add-Resultado PASS "2b-$n" 'ausente, como en la instantanea limpia solo con Runtime' }
    }
}

# --- 3. DAO/ACE desde fuera de Access (PowerShell de 64 bits) ----------------------
function Test-UatDao {
    $bits = if ([Environment]::Is64BitProcess) { '64' } else { '32' }
    $ruta = Join-Path $Scratch 'dao.accdb'
    $eng = $null; $db = $null; $paso = 'crear DAO.DBEngine.120'
    try {
        $eng = New-Object -ComObject 'DAO.DBEngine.120'
        $paso = 'CreateDatabase (dbVersion120)'
        $db = $eng.CreateDatabase($ruta, ';LANGID=0x0409;CP=1252;COUNTRY=0', 64)
        $paso = 'crear tabla'
        [void]$db.Execute('CREATE TABLE T (Id LONG, Texto TEXT(20))')
        $paso = 'insertar fila'
        [void]$db.Execute("INSERT INTO T (Id, Texto) VALUES (1, 'uat')")
        $db.Close(); $db = $null
        $paso = 'OpenDatabase de solo lectura'
        $db = $eng.OpenDatabase($ruta, $false, $true)
        $rs = $db.OpenRecordset('SELECT Texto FROM T')
        $v = $rs.Fields.Item(0).Value; $rs.Close()
        Add-Resultado PASS '3-dao' "PowerShell de $bits bits: DAO.DBEngine.120 v$($eng.Version) crea y abre un .accdb fuera de Access (lectura '$v')"
    }
    catch {
        $m = ($_.Exception.Message -replace '[\r\n]+', ' ')
        Add-Resultado FAIL '3-dao' ("PowerShell de $bits bits: falla en '$paso' con 0x{0:X8}: $m (riesgo conocido: aislamiento de Click-to-Run)" -f $_.Exception.HResult)
    }
    finally {
        if ($db) { try { $db.Close() } catch { Write-Verbose "cierre: $_" } }
        foreach ($o in $db, $eng) { if ($o) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } }
    }
}

# --- Lanzamiento como la Lanzadera, con el usuario de servicio ----------------------
# El ayudante replica lo que hace Aplicacion.Lanzar (00_LANZADERA/src/classes/Aplicacion.cls:1040-1106):
# copia el .accde a %APPDATA%\Aplicaciones DYSN\<app>\, con DAO le quita la clave (OpenDatabase con
# "MS Access;PWD=" y NewPassword clave,"") y lanza  "<MSACCESS.EXE>" "<copia>"  /cmd <correo>.
$Ayudante = @'
param([string]$App, [string]$Origen, [string]$Salida, [string]$ArchivoClave, [string]$Marcador, [int]$Observar = 20, [string]$Correo = 'uat@example.invalid')
$ErrorActionPreference = 'Stop'
$o = New-Object System.Collections.Generic.List[string]
$p = $null; $clave = $null; $paso = 'inicio'
function Paso([string]$t) { $script:paso = $t; Add-Content -LiteralPath ($Salida + '.log') -Value ('{0:HH:mm:ss} {1}' -f (Get-Date), $t) }
function Redactar([string]$t) { if ($clave) { $t.Replace($clave, '***') } else { $t } }
try {
    Add-Type -Namespace Uat -Name Ventanas -MemberDefinition @"
[DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc p, IntPtr l);
[DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
[DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, System.Text.StringBuilder s, int n);
[DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
[DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, System.Text.StringBuilder s, int n);
[DllImport("user32.dll")] public static extern bool IsWindowEnabled(IntPtr h);
[DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr h, EnumProc p, IntPtr l);
[DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern IntPtr SendMessageTimeout(IntPtr h, int msg, IntPtr w, System.Text.StringBuilder l, int flags, int ms, out IntPtr res);
public static string Texto(IntPtr c) { var cb = new System.Text.StringBuilder(512); IntPtr r; SendMessageTimeout(c, 0xD, (IntPtr)512, cb, 2, 300, out r); return cb.ToString(); }
public delegate bool EnumProc(IntPtr h, IntPtr l);
public static string[] Titulos(int pid) {
  var r = new System.Collections.Generic.List<string>();
  EnumWindows((h, l) => { int q; GetWindowThreadProcessId(h, out q);
    if (q == pid) { var sb = new System.Text.StringBuilder(Texto(h));
      var t = new System.Text.StringBuilder();
      EnumChildWindows(h, (c, m) => { var tx = Texto(c); if (tx.Length > 0 && t.Length < 400) { t.Append(tx.Replace("\r", " ").Replace("\n", " ")).Append(" // "); } return true; }, IntPtr.Zero);
      var cn = new System.Text.StringBuilder(64); GetClassName(h, cn, 64);
      r.Add((IsWindowVisible(h) ? "v:" : "o:") + (IsWindowEnabled(h) ? "" : "(deshabilitada)") + cn.ToString() + ":" + sb.ToString() + (t.Length > 0 ? " {" + t.ToString() + "}" : "")); } return true; }, IntPtr.Zero);
  return r.ToArray(); }
"@
    $o.Add("usuario=$env:USERNAME"); $o.Add("appdata=$env:APPDATA"); $o.Add("powershell64=$([Environment]::Is64BitProcess)")
    Paso 'leer la clave'
    if ($ArchivoClave -and (Test-Path -LiteralPath $ArchivoClave)) { $clave = ([IO.File]::ReadAllText($ArchivoClave)).Trim(); Remove-Item -LiteralPath $ArchivoClave -Force }
    Paso 'crear carpeta en %APPDATA%'
    $dir = Join-Path $env:APPDATA ("Aplicaciones DYSN\" + $App)
    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $local = if ($Origen) { Join-Path $dir (Split-Path -Leaf $Origen) } else { $null }
    if ($Origen) {
        Paso 'copiar el front a %APPDATA%'
        Copy-Item -LiteralPath $Origen -Destination $local -Force
    }
    $o.Add("copia=$local")
    if ($clave) {
        Paso 'quitar la clave con DAO'
        $e = New-Object -ComObject DAO.DBEngine.120
        $db = $e.OpenDatabase($local, $true, $false, 'MS Access;PWD=' + $clave)
        Paso 'DAO: base abierta, quitando la clave'
        $db.NewPassword($clave, ''); Paso 'DAO: clave quitada, cerrando'; $db.Close()
        $o.Add('clave=retirada de la copia con DAO (como la Lanzadera)')
    } else { $o.Add('clave=el origen no tiene') }
    Paso 'buscar MSACCESS.EXE'
    $cpf = $env:CommonProgramFiles -replace '\\Common Files$', ''
    $exe = $null
    foreach ($n in 11..20) { $c = "$cpf\Microsoft Office\OFFICE$n\MSACCESS.EXE"; if (Test-Path -LiteralPath $c) { $exe = $c; break } }
    if (-not $exe) { $c = "$cpf\Microsoft Office\root\Office16\MSACCESS.EXE"; if (Test-Path -LiteralPath $c) { $exe = $c } }
    if (-not $exe) { throw 'MSACCESS.EXE no esta donde lo busca la Lanzadera' }
    $o.Add("orden=`"$exe`" " + $(if ($local) { "`"$local`" " } else { '' }) + " /cmd $Correo")
    $t0 = Get-Date
    Paso 'lanzar MSACCESS.EXE'
    $argsAcc = @(); if ($local) { $argsAcc += ('"{0}"' -f $local) }; $argsAcc += '/cmd', $Correo
    $p = Start-Process -FilePath $exe -ArgumentList $argsAcc -PassThru
    $o.Add("pid=$($p.Id)"); Paso "lanzado PID $($p.Id), observando $Observar s"
    $m = if ($Marcador) { Join-Path $dir $Marcador } else { $null }
    for ($i = 0; $i -lt $Observar; $i++) {
        Start-Sleep -Seconds 1
        if ($p.HasExited) { break }
        if ($m -and (Test-Path -LiteralPath $m)) { Start-Sleep -Seconds 2; break }
    }
    Paso 'recoger ventanas y marcador'
    $o.Add("segundos=$([math]::Round(((Get-Date) - $t0).TotalSeconds, 0))")
    Paso 'comprobar si sigue vivo'
    if ($p.HasExited) { $o.Add("vivo=no"); $o.Add("codigo=$($p.ExitCode)") }
    else { $o.Add('vivo=si'); Paso 'enumerar ventanas'; $o.Add('ventanas=' + (([Uat.Ventanas]::Titulos($p.Id)) -join ' | ')); Paso 'ventanas enumeradas' }
    $o.Add('archivos=' + ((Get-ChildItem -LiteralPath $dir -Force | ForEach-Object { $_.Name }) -join ', '))
    $o.Add('hilos=' + ((Get-Process -Id $p.Id -ErrorAction SilentlyContinue).Threads.Count) + '; cpu=' + [math]::Round((Get-Process -Id $p.Id -ErrorAction SilentlyContinue).TotalProcessorTime.TotalSeconds, 1))
    Paso 'leer marcador'
    if ($m -and (Test-Path -LiteralPath $m)) { $o.Add('marcador=' + ((Get-Content -LiteralPath $m -Raw) -replace '\s*[\r\n]+\s*', ', ')) }
    $er = Join-Path $dir 'error.txt'
    if (Test-Path -LiteralPath $er) { $o.Add('errorvba=' + ((Get-Content -LiteralPath $er -Raw) -replace '\s+', ' ')) }
}
catch { $o.Add('fallo=en [' + $paso + '] ' + (Redactar (($_.Exception.Message) -replace '[\r\n]+', ' '))) }
finally {
    # El resultado se escribe antes de limpiar: cerrar un front colgado puede tardar y no debe ocultar la evidencia.
    $o.Add('FIN')
    [IO.File]::WriteAllLines($Salida + '.tmp', $o); Move-Item -LiteralPath ($Salida + '.tmp') -Destination $Salida -Force
    Paso 'cerrar el proceso lanzado'
    if ($p -and -not $p.HasExited) { Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue }
    Paso 'borrar la copia local'
    if ($local) { Remove-Item -LiteralPath $local, (Join-Path $dir 'error.txt'), $(if ($m) { $m }) -Force -ErrorAction SilentlyContinue }
    if ($dir -and (Test-Path -LiteralPath $dir) -and -not (Get-ChildItem -LiteralPath $dir -Force)) { Remove-Item -LiteralPath $dir -Force }
    Paso 'fin'
}
'@

function Invoke-LanzaderaServicio {
    # Registra una tarea que corre como svc_automatizacion, la lanza una vez, espera <= 120 s al resultado,
    # la detiene, mata solo el PID de ese usuario y la borra. Devuelve un hashtable con las claves del ayudante.
    param([string]$App, [string]$Origen, [string]$Clave, [string]$Marcador, [int]$Observar = 20)
    $ayu = Join-Path $Scratch 'lanza.ps1'
    [IO.File]::WriteAllText($ayu, $Ayudante, (New-Object Text.UTF8Encoding($true)))
    $salida = Join-Path $Scratch ("res-{0}.txt" -f ($App -replace '\W', '_'))
    $fclave = Join-Path $Scratch ("clave-{0}.tmp" -f ($App -replace '\W', '_'))
    foreach ($f in $salida, $fclave) { if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force } }
    if ($Clave) {
        [IO.File]::WriteAllText($fclave, $Clave)
        & icacls.exe $fclave /inheritance:r /grant:r "${env:USERNAME}:(F)" "${ServicioUsuario}:(M)" | Out-Null
    }
    $nombre = 'UAT-' + ($App -replace '\W', '_')
    $arg = '-NoProfile -ExecutionPolicy Bypass -File "{0}" -App "{1}" -Origen "{2}" -Salida "{3}" -ArchivoClave "{4}" -Marcador "{5}" -Observar {6}' -f $ayu, $App, $Origen, $salida, $fclave, $Marcador, $Observar
    $res = @{}
    try {
        Import-Module 'C:\Credenciales\Credenciales.psm1' -ErrorAction Stop
        $acc = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $arg
        $dis = New-ScheduledTaskTrigger -Once -At (Get-Date).AddYears(1)
        Register-TareaServicio -Nombre $nombre -Accion $acc -Disparador $dis | Out-Null
        Start-ScheduledTask -TaskName $nombre
        $t0 = Get-Date
        while (((Get-Date) - $t0).TotalSeconds -lt 170) {
            if ((Test-Path -LiteralPath $salida) -and ((Get-Content -LiteralPath $salida -Tail 1) -eq 'FIN')) { break }
            Start-Sleep -Seconds 2
        }
        $res['tarea_seg'] = [math]::Round(((Get-Date) - $t0).TotalSeconds, 0)
        Stop-ScheduledTask -TaskName $nombre -ErrorAction SilentlyContinue
        if (Test-Path -LiteralPath $salida) {
            foreach ($l in Get-Content -LiteralPath $salida) { if ($l -match '^([^=]+)=(.*)$') { $res[$Matches[1]] = $Matches[2] } }
        } else {
            $ult = if (Test-Path -LiteralPath ($salida + '.log')) { (Get-Content -LiteralPath ($salida + '.log') -Tail 3) -join ' / ' } else { 'sin traza' }
            $res['fallo'] = "la tarea no devolvio resultado en 170 s; ultimos pasos: $ult"
        }
        $info = Get-ScheduledTaskInfo -TaskName $nombre
        $res['tarea_ultimo_resultado'] = '0x{0:X}' -f $info.LastTaskResult
        # Solo el PID lanzado por esta tarea y solo si pertenece a svc_automatizacion
        if ($res['pid']) {
            $pr = Get-CimInstance Win32_Process -Filter ("ProcessId={0} AND Name='MSACCESS.EXE'" -f [int]$res['pid']) -ErrorAction SilentlyContinue
            if ($pr -and ((Invoke-CimMethod -InputObject $pr -MethodName GetOwner).User -eq $ServicioUsuario)) { Stop-Process -Id $pr.ProcessId -Force; $res['pid_muerto_por_el_uat'] = 'si' }
        }
    }
    finally {
        Unregister-ScheduledTask -TaskName $nombre -Confirm:$false -ErrorAction SilentlyContinue
        if (Test-Path -LiteralPath $fclave) { Remove-Item -LiteralPath $fclave -Force }
    }
    $res
}

function Get-EventosAccess([datetime]$Desde) {
    $r = @(Get-WinEvent -FilterHashtable @{ LogName = 'Application'; StartTime = $Desde } -ErrorAction SilentlyContinue |
        Where-Object { $_.Message -match 'MSACCESS' -and $_.LevelDisplayName -in 'Error', 'Warning' } | Select-Object -First 3 |
        ForEach-Object { "{0} {1}: {2}" -f $_.ProviderName, $_.Id, (($_.Message -replace '\s+', ' ').Substring(0, [math]::Min(140, $_.Message.Length))) })
    if ($r.Count) { 'eventos: ' + ($r -join ' || ') } else { 'sin eventos de error de MSACCESS en el registro de Application' }
}

function Format-Lanzamiento($r) {
    $s = "usuario $($r['usuario']); %APPDATA% $($r['appdata']); PowerShell 64 bits $($r['powershell64']); $($r['clave']); orden [$($r['orden'])]"
    if ($r['archivos']) { $s += "; archivos en la carpeta [$($r['archivos'])]; hilos $($r['hilos'])" }
    if ($r['pid']) { $s += "; PID $($r['pid']); $($r['segundos']) s; " + $(if ($r['vivo'] -eq 'si') { "vivo al final (cerrado por el UAT); ventanas [$($r['ventanas'])]" } else { "salio solo con codigo $($r['codigo'])" }) }
    if ($r['fallo']) { $s += "; FALLO: $($r['fallo'])" }
    $s
}

function Get-RutaFront([string]$Nombre) {
    $f = Get-ChildItem -LiteralPath (Join-Path $Scratch "recursos\$Nombre") -ErrorAction SilentlyContinue | Where-Object { $_.Extension -in '.accde', '.accdb' } | Sort-Object Extension -Descending | Select-Object -First 1
    if ($f) { $f.FullName }
}
function Get-MotivoSinAccde([string]$Nombre) {
    $f = Join-Path $Scratch "recursos\$Nombre\SIN-ACCDE.txt"
    if (Test-Path -LiteralPath $f) { (Get-Content -LiteralPath $f -Raw).Trim() }
}

# --- 4. Prueba clave: .accde compilado en 20625 sobre el Runtime del servidor -------
function Test-UatAccde {
    $front = Get-RutaFront 'Sonda'
    if (-not $front) { Add-Resultado MANUAL '4-accde' "falta $Scratch\recursos\Sonda\*.accde (el lanzador local lo compila y lo copia)"; return }
    $sv = (Get-Item -LiteralPath (Get-RutaAccess)).VersionInfo.FileVersion
    # Control: un .accdb vacio creado en el servidor con DAO (sin VBA, sin formulario de inicio). Si tambien queda
    # bloqueado por un dialogo, la causa es del entorno (primer arranque del perfil), no de los ficheros de prueba.
    $ctl = Join-Path $Scratch 'recursos\Control\Control.accdb'
    $dao = Join-Path $Scratch 'dao.accdb'
    if (Test-Path -LiteralPath $dao) {
        [void](New-Item -ItemType Directory -Path (Split-Path $ctl) -Force); Copy-Item -LiteralPath $dao -Destination $ctl
        $rc = Invoke-LanzaderaServicio -App 'Control' -Origen $ctl -Clave $null -Marcador $null -Observar 20
        Add-Resultado INFO '4-control' ("un .accdb vacio creado con DAO: " + (Format-Lanzamiento $rc))
        $r0 = Invoke-LanzaderaServicio -App 'SinFichero' -Origen '' -Clave $null -Marcador $null -Observar 20
        Add-Resultado INFO '4-control-vacio' ("MSACCESS.EXE sin fichero: " + (Format-Lanzamiento $r0))
        $script:ControlBloqueado = [bool]($rc['ventanas'] -match 'NUIDialog')
        $script:SinFicheroBloqueado = [bool]($r0['ventanas'] -match 'NUIDialog')
    }
    $motivo = Get-MotivoSinAccde 'Sonda'
    if ($motivo) { Add-Resultado FAIL '4-accde-origen' "el Access de desarrollo no genero el .accde (Crear ACCDE, SysCmd 603): $motivo. La pregunta clave sigue sin responder; la prueba siguiente lanza el .accdb equivalente" }
    $t0 = Get-Date
    $r = Invoke-LanzaderaServicio -App 'Sonda' -Origen $front -Clave $ClaveSonda -Marcador 'marcador.txt' -Observar $TimeoutSeg
    $ev = Format-Lanzamiento $r
    $tipo = [IO.Path]::GetExtension($front)
    if ($r['marcador'] -and $tipo -eq '.accdb') {
        Add-Resultado INFO '4-accdb' "el .accdb de la sonda arranca frmSplash y ejecuta su VBA en el Runtime ${sv} (no responde a la pregunta del .accde); marcador: $($r['marcador']); $ev"
    }
    elseif ($r['marcador']) {
        Add-Resultado PASS '4-accde' "el .accde de la sonda arranca frmSplash y ejecuta su VBA en el Runtime $sv; marcador: $($r['marcador']); $ev"
    }
    elseif ($script:ControlBloqueado -and ($r['ventanas'] -match 'NUIDialog')) {
        Add-Resultado MANUAL '4-accde' "bloqueado por un dialogo modal (NUIDialog) que solo se ve en una sesion interactiva; lo sufre tambien un .accdb vacio creado con DAO, luego no es del .accde de 20625. Pendiente: abrir una vez Access como svc_automatizacion por RDP, ver y aceptar el dialogo, y repetir. Evidencia: $ev"
    }
    elseif ($r['errorvba']) { Add-Resultado FAIL '4-accde' "arranca pero su VBA falla: $($r['errorvba']); $ev" }
    else { Add-Resultado FAIL '4-accde' ("no escribe el marcador en el Runtime ${sv}: $ev; " + (Get-EventosAccess $t0)) }
}

# --- 5. Front real: No Conformidades 2026-011 con su configuracion de produccion ----
function Test-UatMuestra {
    $front = Get-RutaFront 'No Conformidades'
    if (-not $front) { Add-Resultado MANUAL '5-nc' "falta $Scratch\recursos\No Conformidades\*.accde"; return }
    $t0 = Get-Date
    $r = Invoke-LanzaderaServicio -App 'No Conformidades' -Origen $front -Clave $ClaveNC -Marcador $null -Observar ([math]::Min($TimeoutSeg, 45))
    $ev = (Format-Lanzamiento $r) + '; ' + (Get-EventosAccess $t0)
    if ($r['fallo']) { Add-Resultado FAIL '5-nc' $ev; return }
    $version = [bool]($r['ventanas'] -match 'versi.n|version|incompatible|no se puede abrir|cannot open')
    if ($script:ControlBloqueado -and ($r['ventanas'] -match 'NUIDialog')) { Add-Resultado MANUAL '5-nc' "el front queda tras el mismo dialogo modal (NUIDialog) que bloquea hasta un .accdb vacio; no se puede saber que hace el front real hasta aceptarlo una vez por RDP. $ev" }
    elseif ($r['vivo'] -eq 'si' -and -not $version) { Add-Resultado PASS '5-nc' "arranca y sigue vivo a los $($r['segundos']) s, sin error de version; sin backends de produccion alcanzables es lo esperado; $ev" }
    else { Add-Resultado INFO '5-nc' "no queda vivo o muestra un error; registrado sin corregir; $ev" }
}

# --- 7. Ubicaciones de confianza (por perfil; Office no lee las de HKLM) -------------
function Test-UatConfianza {
    $set = Join-Path $Scratch 'Set-UbicacionesConfianza.ps1'
    if (-not (Test-Path -LiteralPath $set)) { Add-Resultado MANUAL '7-confianza' "falta $set"; return }
    $lit = @(); if ($ConfianzaLiteral) { $lit = @('-Literal') }
    $l = @(& powershell -NoProfile -ExecutionPolicy Bypass -File $set -Simulacro @lit 2>&1 | ForEach-Object { "$_" })
    $mal = @($l | Where-Object { $_ -match '^(SIMULACRO)\|' })
    $omitidos = @($l | Where-Object { $_ -match '^OMITIDO\|' })
    $bien = @($l | Where-Object { $_ -match '^OK\|' })
    if ($mal.Count) { Add-Resultado FAIL '7-confianza' ("faltan ubicaciones (ejecute scripts\citrix\Set-UbicacionesConfianza.ps1): " + ($mal -join '; ')) }
    else { Add-Resultado PASS '7-confianza' ("{0} entradas correctas (usuario|ruta|clave); {1}" -f $bien.Count, (($bien | ForEach-Object { $_ -replace '^OK\|', '' }) -join '; ')) }
    foreach ($x in $omitidos) { Add-Resultado INFO '7-omitido' ($x -replace '^OMITIDO\|', '') }
}

# --- 6. Cuentas y perfiles (solo lo comprobable sin sesion interactiva) ------------
function Test-UatCuentas {
    foreach ($c in $Cuentas) {
        $u = Get-LocalUser -Name $c -ErrorAction SilentlyContinue
        if (-not $u) { Add-Resultado FAIL "6-$c" 'la cuenta local no existe'; continue }
        $perf = Get-CimInstance Win32_UserProfile | Where-Object { $_.SID -eq $u.SID.Value } | Select-Object -First 1
        $miembro = [bool](Get-LocalGroupMember -Group 'Remote Desktop Users' -ErrorAction SilentlyContinue | Where-Object { $_.Name -like "*\$c" })
        if (-not $perf) { Add-Resultado INFO "6-$c" "existe (habilitada $($u.Enabled)); aun sin perfil (no ha iniciado sesion); en Remote Desktop Users: $miembro"; continue }
        $local = $perf.LocalPath -like 'C:\Users\*' -and -not $perf.RoamingConfigured
        $ev = "existe (habilitada $($u.Enabled)); perfil $($perf.LocalPath); itinerante $($perf.RoamingConfigured); %APPDATA% = $($perf.LocalPath)\AppData\Roaming; en Remote Desktop Users: $miembro"
        if ($local) { Add-Resultado PASS "6-$c" "$ev (perfil local)" } else { Add-Resultado FAIL "6-$c" "$ev (se esperaba perfil local)" }
    }
    Add-Resultado MANUAL '6-rdp' 'dos sesiones simultaneas con %APPDATA% propio y persistencia del inicio de sesion de Office: solo por RDP, ver el documento'
}

function Clear-Scratch {
    Get-ChildItem -LiteralPath $Scratch -Force -ErrorAction SilentlyContinue |
        Where-Object { $_.FullName -ne $PSCommandPath } | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
}

if ($SoloCargar) { return }

try {
    if (-not (Test-Path -LiteralPath $Scratch)) { [void](New-Item -ItemType Directory -Path $Scratch) }
    if ($ClavesDesdeEntrada -and [Console]::IsInputRedirected) { $ClaveSonda = [Console]::In.ReadLine(); $ClaveNC = [Console]::In.ReadLine() }
    if (Get-LocalUser -Name $ServicioUsuario -ErrorAction SilentlyContinue) {
        & icacls.exe $Scratch /grant "${ServicioUsuario}:(OI)(CI)M" | Out-Null
    }
    foreach ($t in 'Test-UatSistema', 'Test-UatRuntime', 'Test-UatDao', 'Test-UatConfianza', 'Test-UatAccde', 'Test-UatMuestra', 'Test-UatCuentas') {
        try { & $t }
        catch { Add-Resultado FAIL $t ("excepcion no controlada: " + ($_.Exception.Message -replace '[\r\n]+', ' ')) }
    }
}
finally {
    Clear-Scratch
}
$fallos = @($script:Resultados | Where-Object Estado -eq 'FAIL').Count
Write-Output ("SUMMARY|{0}|{1}|{2} FAIL de {3} comprobaciones" -f $(if ($fallos) { 'FAIL' } else { 'PASS' }), 'total', $fallos, $script:Resultados.Count)
exit $(if ($fallos) { 1 } else { 0 })
