<#
.SYNOPSIS
  Lanzador local de la UAT de infraestructura: compila la sonda y No Conformidades a .accde con el Access de
  desarrollo, los copia por scp junto con los scripts, ejecuta las comprobaciones por ssh y escribe una linea por
  comprobacion.
.DESCRIPTION
  Uso (un solo comando):  powershell -NoProfile -File scripts\citrix\uat\Invoke-UatRemoto.ps1 [-AplicarConfianza]
  Usa solo el alias de ssh (por defecto citrix-ensayo). No lee claves ssh ni imprime credenciales. La clave del front
  real sale de TbAplicaciones.Pass (Lanzadera_Datos.accdb, copia temporal de solo lectura) y viaja solo por la entrada
  estandar de ssh hasta la memoria del servidor; nunca va en una linea de comandos ni se escribe en el registro.
  En el servidor solo toca D:\uat\ (se crea limpia y se borra) y, con -AplicarConfianza, la directiva de maquina de
  ubicaciones de confianza. Idempotente: una segunda ejecucion da los mismos resultados.
  -NoCompilar -SondaAccdbOrigen <ruta>: no intenta Crear ACCDE y lanza los .accdb (la sonda ya construida).
  -SondaAccde / -NCAccde: .accde ya hechos a mano con Archivo > Guardar como > Crear ACCDE (la sonda sin clave; NC con la
  clave de su front). Sin ellos se intenta Crear ACCDE por SysCmd 603 y, si no genera nada, se lanza el .accdb.
  Salida: PASS/FAIL/INFO/MANUAL por comprobacion; codigo de salida 1 si hay algun FAIL, 2 si el lanzador falla.
  ASCII a proposito (PowerShell 5.1).
#>
[CmdletBinding()]
param(
    [string]$Servidor = 'citrix-ensayo',
    [string]$RepoNC = 'C:\00repos\codigo\00_NO_CONFORMIDADES',
    [string]$TagNC = '2026-011',
    [string]$BackendLanzadera = 'C:\00repos\datos\Lanzadera_Datos.accdb',
    [int]$IdAplicacionNC = 8,
    [string]$Registro = (Join-Path ([IO.Path]::GetTempPath()) ('uat-servidor-aplicaciones-{0:yyyyMMdd-HHmmss}.log' -f (Get-Date))),
    [string]$Remoto = 'D:\uat',
    [string]$SondaAccde,
    [string]$NCAccde,
    [string]$SondaAccdbOrigen,
    [switch]$NoCompilar,
    [switch]$ConfianzaLiteral,
    [switch]$AplicarConfianza
)

$ErrorActionPreference = 'Stop'
$aqui = Split-Path -Parent $MyInvocation.MyCommand.Path
$sshOpts = @('-o', 'BatchMode=yes', '-o', 'ConnectTimeout=15')
$salida = New-Object System.Collections.Generic.List[string]
function Write-Linea([string]$t) { Write-Output $t; $salida.Add($t) }
function Invoke-Ssh([string]$cmd, [string[]]$entrada = @()) {
    if ($entrada.Count) { $entrada | & ssh @sshOpts $Servidor $cmd 2>&1 | ForEach-Object { "$_" } }
    else { & ssh @sshOpts $Servidor $cmd 2>&1 | ForEach-Object { "$_" } }
}
function Invoke-Hijo([string]$script, [string[]]$args2) {
    $ErrorActionPreference = 'Continue'   # stderr del hijo no debe abortar el lanzador
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $aqui $script) @args2 2>&1 | ForEach-Object { "$_" }
}
function New-ClaveEfimera { -join ((48..57) + (65..90) + (97..122) | Get-Random -Count 14 | ForEach-Object { [char]$_ }) }

$tmp = Join-Path ([IO.Path]::GetTempPath()) ('uat-driver-' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $tmp)
$codigo = 2
try {
    Write-Linea ("UAT servidor de aplicaciones: inicio {0:s}, servidor {1}" -f (Get-Date), $Servidor)

    # 1. Sonda: .accdb moqueado -> .accde, con una clave efimera (el front del servidor lleva clave)
    $claveSonda = New-ClaveEfimera
    $sonda = Join-Path $tmp 'Sonda.accde'
    $env:UAT_DST_PWD = $claveSonda; $env:UAT_SRC_PWD = ''
    $sondaAccdb = Join-Path $tmp 'Sonda.accdb'
    if ($SondaAccde) { $claveSonda = '' }
    $sinSonda = $null
    if ($NoCompilar -and $SondaAccdbOrigen) { Copy-Item -LiteralPath $SondaAccdbOrigen -Destination $sondaAccdb; $bld = @(); $LASTEXITCODE = 1 }
    elseif ($SondaAccde) { Copy-Item -LiteralPath $SondaAccde -Destination $sonda; $bld = @(); $LASTEXITCODE = 0 }
    else { $bld = Invoke-Hijo 'New-AccdePrueba.ps1' @('-Destino', $sonda, '-DestinoAccdb', $sondaAccdb) }
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $sonda)) {
        if (-not (Test-Path -LiteralPath $sondaAccdb)) { throw 'no se pudo construir la sonda' }
        $sinSonda = (($bld | Where-Object { $_ -match 'SysCmd 603|fallo' } | Select-Object -First 1) -as [string])
        if ($NoCompilar) { $sinSonda = 'SysCmd 603 no genera nada en este equipo (ver el documento); se uso -NoCompilar' }
        if (-not $sinSonda) { $sinSonda = 'SysCmd 603 sin detalle' }
        $claveSonda = ''
        Write-Linea ("FAIL   compilacion-sonda  no se genero el .accde de la sonda; se lanza el .accdb como alternativa: {0}" -f $sinSonda)
    }
    $bld | Where-Object { $_ -like 'BUILD|*' } | ForEach-Object { Write-Linea ("INFO   compilacion     sonda compilada con Access de desarrollo version/build {0}" -f (($_ -replace '^BUILD\|', '') -replace '\|', ' / ')) }

    # 2. No Conformidades: el .accdb de la etiqueta, solo lectura (git show), con la clave de TbAplicaciones.Pass
    $claveNC = ''; $sinNC = $null; $accdb = $null
    $nc = Join-Path $tmp 'NoConformidades.accde'
    try {
        $accdb = Join-Path $tmp 'NoConformidades.accdb'
        & cmd /c "git -C `"$RepoNC`" show ${TagNC}:NoConformidades.accdb > `"$accdb`""
        if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $accdb)) { throw "git show ${TagNC} fallo" }
        $copia = Join-Path $tmp 'lanzadera_datos.accdb'
        Copy-Item -LiteralPath $BackendLanzadera -Destination $copia
        $e = New-Object -ComObject DAO.DBEngine.120
        $d = $e.OpenDatabase($copia, $false, $true, ';PWD=' + $env:DYSFLOW_BACKEND_PASSWORD)
        $rs = $d.OpenRecordset("SELECT [Pass] FROM TbAplicaciones WHERE IDAplicacion=$IdAplicacionNC")
        if (-not $rs.EOF) { $claveNC = [string]$rs.Fields.Item(0).Value }
        $rs.Close(); $d.Close()
        $env:UAT_SRC_PWD = $claveNC; $env:UAT_DST_PWD = $claveNC
        if ($NoCompilar) { $bld = @(); $LASTEXITCODE = 1 }
        elseif ($NCAccde) { Copy-Item -LiteralPath $NCAccde -Destination $nc; $bld = @(); $LASTEXITCODE = 0 }
        else { $bld = Invoke-Hijo 'New-Accde.ps1' @('-Origen', $accdb, '-Destino', $nc) }
        if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $nc)) { $nc = $null; $sinNC = 'SysCmd 603 no genero el .accde de No Conformidades (o -NoCompilar)'; Write-Linea "FAIL   compilacion-nc  $sinNC; se lanza el .accdb como alternativa" }
        $bld | Where-Object { $_ -like 'BUILD|*' } | ForEach-Object { Write-Linea ("INFO   compilacion     NC {0} compilado con Access de desarrollo version/build {1}" -f $TagNC, (($_ -replace '^BUILD\|', '') -replace '\|', ' / ')) }
    }
    catch { Write-Linea ("FAIL   compilacion-nc  {0}" -f (($_.Exception.Message -replace '[\r\n]+', ' ').Replace($(if ($claveNC) { $claveNC } else { '#sin-clave#' }), '***'))); $nc = $null }
    finally { $env:UAT_SRC_PWD = ''; $env:UAT_DST_PWD = '' }

    # 3. Preparar D:\uat limpio y copiar entradas
    $r = $Remoto -replace '\\', '/'
    [void](Invoke-Ssh "if (Test-Path '$Remoto') { Remove-Item '$Remoto' -Recurse -Force }; New-Item -ItemType Directory -Path '$Remoto\recursos\Sonda','$Remoto\recursos\No Conformidades' | Out-Null")
    $copias = @(
        @{ L = (Join-Path $aqui 'Test-ServidorAplicaciones.ps1'); R = 'Test-ServidorAplicaciones.ps1' },
        @{ L = (Join-Path $aqui '..\Set-UbicacionesConfianza.ps1'); R = 'Set-UbicacionesConfianza.ps1' }
    )
    if (-not $sinSonda) { $copias += @{ L = $sonda; R = 'recursos/Sonda/Sonda.accde' } }
    if ($sinSonda) { $copias += @{ L = $sondaAccdb; R = 'recursos/Sonda/Sonda.accdb' } }
    if ($nc) { $copias += @{ L = $nc; R = 'recursos/No Conformidades/NoConformidades.accde' } }
    elseif ($accdb -and (Test-Path -LiteralPath $accdb)) { $copias += @{ L = $accdb; R = 'recursos/No Conformidades/NoConformidades.accdb' } }
    foreach ($c in $copias) {
        & scp @sshOpts $c.L ("{0}:`"{1}/{2}`"" -f $Servidor, $r, $c.R) 2>&1 | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "scp fallo copiando $($c.R)" }
    }

    foreach ($m in @(@('Sonda', $sinSonda), @('No Conformidades', $sinNC))) {
        if ($m[1]) { $txt = ($m[1] -replace '[\r\n|]+', ' '); [void](Invoke-Ssh ("Set-Content -LiteralPath '{0}\recursos\{1}\SIN-ACCDE.txt' -Value '{2}'" -f $Remoto, $m[0], ($txt -replace "'", ''))) }
    }

    # 4. Ubicaciones de confianza (opcional) y comprobaciones
    if ($AplicarConfianza) {
        $extra = if ($ConfianzaLiteral) { ' -Literal' } else { '' }
        Invoke-Ssh "powershell -NoProfile -ExecutionPolicy Bypass -File $Remoto\Set-UbicacionesConfianza.ps1$extra" | ForEach-Object { Write-Linea "CONFIANZA $_" }
    }
    $res = Invoke-Ssh "powershell -NoProfile -ExecutionPolicy Bypass -File $Remoto\Test-ServidorAplicaciones.ps1 -ClavesDesdeEntrada$(if ($ConfianzaLiteral) { ' -ConfianzaLiteral' })" @($claveSonda, $claveNC)
    $fallos = 0; $lineas = 0
    foreach ($l in $res) {
        if ($l -match '^RESULT\|(PASS|FAIL|INFO|MANUAL)\|([^|]+)\|(.*)$') {
            $lineas++
            if ($Matches[1] -eq 'FAIL') { $fallos++ }
            Write-Linea ("{0,-6} {1,-16} {2}" -f $Matches[1], $Matches[2], $(if ($claveSonda) { $Matches[3].Replace($claveSonda, '***') } else { $Matches[3] }))
        }
        elseif ($l -notmatch '^SUMMARY\|') { Write-Linea "OTRO   $l" }
    }
    if ($lineas -eq 0) { throw 'el servidor no devolvio ningun resultado' }
    Write-Linea ("RESUMEN {0} FAIL de {1} lineas de resultado" -f $fallos, $lineas)
    $codigo = if ($fallos) { 1 } else { 0 }
}
catch { Write-Linea ("FAIL   lanzador        {0}" -f ($_.Exception.Message -replace '[\r\n]+', ' ')); $codigo = 2 }
finally {
    try { [void](Invoke-Ssh "if (Test-Path '$Remoto') { Remove-Item '$Remoto' -Recurse -Force }") } catch { Write-Verbose "limpieza: $_" }
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
    [IO.File]::WriteAllLines($Registro, $salida)
    Write-Output "Registro: $Registro"
}
exit $codigo
