<#
================================================================================
 Migrar_Todo_2022_a_2017.ps1

 Copia TODO de la instancia SQL Server 2022 (BSNCP52DB) a la instancia
 SQL Server 2017 (BSNCP52DB\MSSQLSERVER17):
   - Logins (con el mismo SID y password), roles y permisos de servidor
   - Todas las bases de usuario (menos SSISDB): esquema, usuarios, roles,
     permisos, tablas, datos, identity, secuencias, triggers y opciones
   - Operadores y jobs del SQL Server Agent (se crean DESACTIVADOS)
   - Validacion final origen vs destino

 LA INSTANCIA 2022 SOLO SE LEE. EL SCRIPT NUNCA LA MODIFICA.
 Los datos y logs de las bases nuevas quedan en el disco D:
   D:\SQL2017\Data   y   D:\SQL2017\Log

 ------------------------------------------------------------------------------
 ANTES DE EMPEZAR
 ------------------------------------------------------------------------------
 1. Liberar el disco D: (la copia en la 2019 ocupa casi todo):
      En la instancia 2019 ejecutar  DROP DATABASE [BancoSantanderBiz];
      (asi se borran sus archivos) y despues desinstalar la 2019.
 2. Instancia 2017 (MSSQLSERVER17):
      - Collation de instancia igual a la 2022 (SQL_Latin1_General_CP1_CI_AS)
      - Modo de autenticacion MIXTO (SQL Server and Windows)
      - TCP/IP habilitado; cuando todo este listo, puerto 1433 (IPAll)
      - Ultimo Cumulative Update de SQL Server 2017
      - Recomendado: dar a la cuenta del servicio el permiso
        "Perform volume maintenance tasks" (crea los archivos en segundos)
 3. Detener Bizagi (sitio IIS y Scheduler) y lo que escriba en las bases.
    Recomendado: poner las bases de la 2022 en READ_ONLY.
 4. Generar el esquema de CADA base en SSMS, conectado a la 2022:
      Clic derecho en la base > Tasks > Generate Scripts
      - "Script entire database and all database objects"
      - Save as script file, Single file, Unicode text, nombre:
            D:\Migracion\<NombreBase>_esquema.sql
        por ejemplo D:\Migracion\BancoSantanderBiz_esquema.sql
                    D:\Migracion\Santander_MigracionAltair_esquema.sql
      - Advanced:
          Script for Server Version ........ SQL Server 2017
          Types of data to script .......... Schema only
          Script Indexes / Triggers / Full-Text Indexes ... True
          Script Object-Level Permissions .. True
          Script Extended Properties ....... True
          Script Logins .................... False
          Script USE DATABASE .............. True
          Continue scripting on Error ...... True
      Esperar a que termine con "Save to file  Success".
 5. PowerShell COMO ADMINISTRADOR en BSNCP52DB, usuario sysadmin en ambas:

   powershell -ExecutionPolicy Bypass -File .\Migrar_Todo_2022_a_2017.ps1 -Fase Todo

 MODO RAPIDO (la app vuelve antes y las tablas gigantes se terminan despues):
   -Fase Datos     -Diferir "dbo.ATTRIBCHARLOG,dbo.BAFILEUPLOG"
   -Fase Finalizar -Diferir "dbo.ATTRIBCHARLOG,dbo.BAFILEUPLOG"
   (conectar Bizagi a la 2017)
   -Fase Completar -Diferir "dbo.ATTRIBCHARLOG,dbo.BAFILEUPLOG"   <- con la app funcionando
   Con la app conectada a la 2017 NUNCA volver a ejecutar -Fase Datos (vacia tablas).

 Fases (en orden): Preparar, Esquema, Datos, Finalizar, Jobs, Validar.
 Si una falla, corrige y ejecuta desde esa fase con -Fase <nombre>.
 Para limitar a ciertas bases:  -BasesDatos "BancoSantanderBiz,OtraBase"
 Logs y reportes en D:\Migracion.
================================================================================
#>

[CmdletBinding()]
param(
    [ValidateSet('Preparar','Esquema','Datos','Finalizar','Jobs','Validar','Completar','Todo')]
    [string]$Fase = 'Todo',
    # Tablas grandes que se dejan para despues (fase Completar), separadas por coma:
    #   -Diferir "dbo.ATTRIBCHARLOG,dbo.BAFILEUPLOG,dbo.M_GD_Documentos"
    # Datos y Finalizar no las tocan; Completar las termina sin borrar lo que escriba la app.
    [string]$Diferir = '',
    # lpc: = memoria compartida; dentro del servidor siempre llega a la instancia por defecto (2022)
    [string]$Origen = 'lpc:BSNCP52DB',
    [string]$Destino = 'BSNCP52DB\MSSQLSERVER17',
    [int]$VersionDestino = 14,
    [string]$BasesDatos = '',
    [string]$RutaDatos = 'D:\SQL2017\Data',
    [string]$RutaLog = 'D:\SQL2017\Log',
    [string]$RutaTrabajo = 'D:\Migracion',
    [int]$TamanoLogMB = 10240,
    [int]$Paralelo = 6,
    [int]$BatchSize = 20000,
    [int]$UmbralRangosMB = 15000,
    [int]$RangosPorTabla = 16,
    [switch]$ConteoExacto,
    # Solo para -Fase Completar: Bizagi esta detenido, se pueden rehacer rangos de tablas sin identity
    [switch]$AppDetenida,
    [switch]$SinConfirmar
)

$ErrorActionPreference = 'Stop'
$null = New-Item -ItemType Directory -Force -Path $RutaTrabajo
$Marca = Get-Date -Format 'yyyyMMdd_HHmmss'
$LogFile = Join-Path $RutaTrabajo "migracion2017_$Marca.log"
$script:DatosOk = $true

# ------------------------------------------------------------------------------
# Utilidades
# ------------------------------------------------------------------------------
function Escribir {
    param([string]$Mensaje = '', [string]$Color = 'Gray')
    $linea = '{0}  {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Mensaje
    Write-Host $linea -ForegroundColor $Color
    Add-Content -Path $LogFile -Value $linea
}
function Titulo([string]$Texto) {
    Escribir ''
    Escribir ('=' * 72) 'Cyan'
    Escribir $Texto 'Cyan'
    Escribir ('=' * 72) 'Cyan'
}
function Cs([string]$Servidor, [string]$Base) {
    "Server=$Servidor;Database=$Base;Integrated Security=SSPI;Application Name=Migracion2017;Connect Timeout=30;Pooling=false"
}
$csOM = Cs $Origen 'master'
$csDM = Cs $Destino 'master'

function Sql-Tabla([string]$Cadena, [string]$Sql) {
    $cn = New-Object System.Data.SqlClient.SqlConnection $Cadena
    try {
        $cn.Open(); $cmd = $cn.CreateCommand(); $cmd.CommandText = $Sql; $cmd.CommandTimeout = 0
        $da = New-Object System.Data.SqlClient.SqlDataAdapter $cmd
        $dt = New-Object System.Data.DataTable
        [void]$da.Fill($dt)
        return ,$dt
    }
    finally { $cn.Dispose() }
}
function Sql-Ejecutar([string]$Cadena, [string]$Sql) {
    $cn = New-Object System.Data.SqlClient.SqlConnection $Cadena
    try { $cn.Open(); $cmd = $cn.CreateCommand(); $cmd.CommandText = $Sql; $cmd.CommandTimeout = 0; [void]$cmd.ExecuteNonQuery() }
    finally { $cn.Dispose() }
}
function Sql-Valor([string]$Cadena, [string]$Sql) {
    $cn = New-Object System.Data.SqlClient.SqlConnection $Cadena
    try {
        $cn.Open(); $cmd = $cn.CreateCommand(); $cmd.CommandText = $Sql; $cmd.CommandTimeout = 0
        $v = $cmd.ExecuteScalar()
        if ($v -is [DBNull]) { return $null }
        return $v
    }
    finally { $cn.Dispose() }
}
function Sql-Lote([string]$Cadena, [string[]]$Sentencias, [int]$Tamano = 200) {
    $errores = 0
    for ($i = 0; $i -lt $Sentencias.Count; $i += $Tamano) {
        $fin = [math]::Min($i + $Tamano, $Sentencias.Count) - 1
        $lote = $Sentencias[$i..$fin]
        try { Sql-Ejecutar $Cadena ($lote -join ";`r`n") }
        catch {
            foreach ($s in $lote) {
                try { Sql-Ejecutar $Cadena $s }
                catch { $errores++; Escribir "ERROR en: $s -> $($_.Exception.Message)" 'Red' }
            }
        }
    }
    return $errores
}
$script:Diferidas = New-Object 'System.Collections.Generic.List[string]'
foreach ($x in ($Diferir -split '[,;]')) {
    $x = $x.Trim().Replace('[', '').Replace(']', '')
    if (-not $x) { continue }
    if ($x -notmatch '\.') { $x = "dbo.$x" }
    [void]$script:Diferidas.Add($x)
}
function Es-Diferida([string]$Clave) {
    foreach ($d in $script:Diferidas) { if ($d -ieq $Clave) { return $true } }
    return $false
}
# Corta conexiones que hayan quedado vivas de una ejecucion anterior del script (Ctrl+C)
function Cortar-Sesiones-Previas {
    $n = Sql-Valor $csDM @"
DECLARE @s nvarchar(max) = N'', @n int = 0;
SELECT @s += N'KILL ' + CAST(session_id AS nvarchar(10)) + N'; ', @n += 1
FROM sys.dm_exec_sessions WHERE program_name = N'Migracion2017' AND session_id <> @@SPID;
EXEC (@s);
SELECT @n;
"@
    if ([int]$n -gt 0) { Escribir "Se cortaron $n conexiones de una ejecucion anterior del script." 'Yellow'; Start-Sleep -Seconds 5 }
}
function Nz($Valor) { if ($Valor -is [DBNull]) { return $null } return $Valor }
function Q([string]$Nombre) { '[' + $Nombre.Replace(']', ']]') + ']' }
function Lit([string]$Texto) { "N'" + $Texto.Replace("'", "''") + "'" }
function Hex([byte[]]$Bytes) { '0x' + (($Bytes | ForEach-Object { $_.ToString('X2') }) -join '') }
function OnOff($Valor) { if ($Valor) { 'ON' } else { 'OFF' } }
function Existe-BaseDestino([string]$Db) {
    [int](Sql-Valor $csDM "SELECT COUNT(*) FROM sys.databases WHERE name = $(Lit $Db)") -gt 0
}
function Filas-Por-Tabla([string]$Cadena) {
    $h = @{}
    $t = Sql-Tabla $Cadena @"
SELECT s.name + '.' + t.name AS k, ISNULL(SUM(ps.row_count), 0) AS filas
FROM sys.tables t JOIN sys.schemas s ON s.schema_id = t.schema_id
LEFT JOIN sys.dm_db_partition_stats ps ON ps.object_id = t.object_id AND ps.index_id IN (0, 1)
WHERE t.is_ms_shipped = 0 GROUP BY s.name, t.name
"@
    foreach ($r in $t.Rows) { $h[[string]$r.k] = [int64]$r.filas }
    return $h
}

function Invoke-EnParalelo {
    param([scriptblock]$Bloque, [object[]]$Tareas, [int]$Hilos, [string]$Titulo)
    $resultados = New-Object System.Collections.ArrayList
    if ($null -eq $Tareas -or $Tareas.Count -eq 0) { return ,$resultados }
    $pool = [runspacefactory]::CreateRunspacePool(1, $Hilos)
    $pool.Open()
    $enCurso = New-Object System.Collections.ArrayList
    $siguiente = 0; $total = $Tareas.Count; $hechas = 0; $ultimoAviso = Get-Date
    while ($enCurso.Count -gt 0 -or $siguiente -lt $total) {
        while ($siguiente -lt $total -and $enCurso.Count -lt ($Hilos * 2)) {
            $ps = [powershell]::Create()
            $ps.RunspacePool = $pool
            [void]$ps.AddScript($Bloque)
            foreach ($a in $Tareas[$siguiente]) { [void]$ps.AddArgument($a) }
            [void]$enCurso.Add([pscustomobject]@{ PS = $ps; H = $ps.BeginInvoke() })
            $siguiente++
        }
        foreach ($t in @($enCurso)) {
            if (-not $t.H.IsCompleted) { continue }
            try { $res = $t.PS.EndInvoke($t.H) | Select-Object -Last 1 }
            catch { $res = [pscustomobject]@{ Etiqueta = '?'; Ok = $false; Error = $_.Exception.Message; Detalle = '' } }
            if ($null -eq $res) { $res = [pscustomobject]@{ Etiqueta = '?'; Ok = $false; Error = 'sin resultado'; Detalle = '' } }
            $t.PS.Dispose(); [void]$enCurso.Remove($t); $hechas++
            [void]$resultados.Add($res)
            if ($res.Ok) { $estado = 'OK   '; $color = 'Green' } else { $estado = 'ERROR'; $color = 'Red' }
            $msg = '[{0}/{1}] {2} {3}' -f $hechas, $total, $estado, $res.Etiqueta
            if ($res.Detalle) { $msg += '  ' + $res.Detalle }
            if (-not $res.Ok) { $msg += '  -> ' + $res.Error }
            Escribir $msg $color
        }
        Write-Progress -Activity $Titulo -Status "$hechas de $total terminadas" -PercentComplete ([int](100 * $hechas / [math]::Max($total, 1)))
        if (((Get-Date) - $ultimoAviso).TotalMinutes -ge 5 -and $enCurso.Count -gt 0) {
            Escribir "   ...sigue trabajando: $hechas de $total terminadas"
            $ultimoAviso = Get-Date
        }
        Start-Sleep -Milliseconds 500
    }
    Write-Progress -Activity $Titulo -Completed
    $pool.Close(); $pool.Dispose()
    return ,$resultados
}

$BloqueSql = {
    param($Cadena, $Sql, $Etiqueta)
    $r = [ordered]@{ Etiqueta = $Etiqueta; Ok = $false; Error = $null; Detalle = '' }
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    for ($intento = 1; $intento -le 3; $intento++) {
        $cn = New-Object System.Data.SqlClient.SqlConnection $Cadena
        try {
            $cn.Open(); $cmd = $cn.CreateCommand(); $cmd.CommandText = $Sql; $cmd.CommandTimeout = 0
            [void]$cmd.ExecuteNonQuery()
            $r.Ok = $true; $r.Error = $null
            break
        }
        catch {
            $r.Error = $_.Exception.Message
            if ($r.Error -notmatch 'deadlock') { break }
            Start-Sleep -Seconds (5 * $intento)
        }
        finally { $cn.Dispose() }
    }
    $r.Detalle = '({0:N0} s)' -f $sw.Elapsed.TotalSeconds
    [pscustomobject]$r
}

# Copia una tabla completa o un rango de ella con SqlBulkCopy
$BloqueCopia = {
    param($Item, $CadenaOrigen, $CadenaDestino, $Lote)
    $r = [ordered]@{ Etiqueta = $Item.Etiqueta; Ok = $false; Error = $null; Detalle = '' }
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $src = $null; $lector = $null; $bc = $null
    try {
        $obj = '[' + $Item.Esquema.Replace(']', ']]') + '].[' + $Item.Tabla.Replace(']', ']]') + ']'
        $cols = ($Item.Columnas | ForEach-Object { '[' + $_.Replace(']', ']]') + ']' }) -join ', '
        $src = New-Object System.Data.SqlClient.SqlConnection $CadenaOrigen
        $src.Open()
        $cmd = $src.CreateCommand(); $cmd.CommandTimeout = 0
        if ($Item.Where) { $cmd.CommandText = "SELECT $cols FROM $obj WHERE $($Item.Where) OPTION (MAXDOP 1)" }
        else { $cmd.CommandText = "SELECT $cols FROM $obj" }
        $lector = $cmd.ExecuteReader([System.Data.CommandBehavior]::SequentialAccess)
        $opciones = [System.Data.SqlClient.SqlBulkCopyOptions]::KeepIdentity -bor
                    [System.Data.SqlClient.SqlBulkCopyOptions]::KeepNulls -bor
                    [System.Data.SqlClient.SqlBulkCopyOptions]::UseInternalTransaction
        if ($Item.TablaLock) { $opciones = $opciones -bor [System.Data.SqlClient.SqlBulkCopyOptions]::TableLock }
        $bc = [System.Data.SqlClient.SqlBulkCopy]::new($CadenaDestino, $opciones)
        $bc.DestinationTableName = $obj
        $bc.BatchSize = $Lote
        $bc.BulkCopyTimeout = 0
        $bc.EnableStreaming = $true
        foreach ($c in $Item.Columnas) { [void]$bc.ColumnMappings.Add($c, $c) }
        $bc.WriteToServer($lector)
        $r.Ok = $true
        $r.Detalle = '({0:N0} MB aprox, {1:N0} s)' -f $Item.MB, $sw.Elapsed.TotalSeconds
    }
    catch { $r.Error = $_.Exception.Message }
    finally {
        if ($bc) { $bc.Close() }
        if ($src) { $src.Dispose() }
        if ($lector) { $lector.Dispose() }
    }
    [pscustomobject]$r
}

$BloqueConteo = {
    param($Objeto, $CadenaOrigen, $CadenaDestino)
    $r = [ordered]@{ Etiqueta = $Objeto; Ok = $false; Error = $null; Detalle = '' }
    try {
        $n = @()
        foreach ($cad in @($CadenaOrigen, $CadenaDestino)) {
            $cn = New-Object System.Data.SqlClient.SqlConnection $cad
            try { $cn.Open(); $cmd = $cn.CreateCommand(); $cmd.CommandTimeout = 0; $cmd.CommandText = "SELECT COUNT_BIG(*) FROM $Objeto"; $n += [int64]$cmd.ExecuteScalar() }
            finally { $cn.Dispose() }
        }
        $r.Detalle = 'origen {0:N0} / destino {1:N0}' -f $n[0], $n[1]
        if ($n[0] -eq $n[1]) { $r.Ok = $true } else { $r.Error = 'cantidad de filas distinta' }
    }
    catch { $r.Error = $_.Exception.Message }
    [pscustomobject]$r
}

# ------------------------------------------------------------------------------
# Seguridad y lista de bases
# ------------------------------------------------------------------------------
function Verificar-Instancias {
    Titulo 'Verificando instancias'
    try { $vO = [int](Sql-Valor $csOM "SELECT CAST(SERVERPROPERTY('ProductMajorVersion') AS int)") }
    catch { throw "No me pude conectar al origen $Origen. Detalle: $($_.Exception.Message)" }
    try { $vD = [int](Sql-Valor $csDM "SELECT CAST(SERVERPROPERTY('ProductMajorVersion') AS int)") }
    catch { throw "No me pude conectar al destino $Destino. Revisa que la instancia y SQL Server Browser esten iniciados. Detalle: $($_.Exception.Message)" }
    $nO = Sql-Valor $csOM "SELECT CAST(SERVERPROPERTY('ServerName') AS nvarchar(256))"
    $nD = Sql-Valor $csDM "SELECT CAST(SERVERPROPERTY('ServerName') AS nvarchar(256))"
    Escribir "Origen : $nO (version $vO)"
    Escribir "Destino: $nD (version $vD)"
    if ($nO -eq $nD) { throw 'Origen y destino son la misma instancia. Se detiene por seguridad.' }
    if ($vD -ne $VersionDestino) { throw "El destino tiene version $vD y se esperaba $VersionDestino (SQL Server 2017). Se detiene por seguridad." }
    if ($vO -le $vD) { throw "El origen (version $vO) no es mas nuevo que el destino ($vD). Revisa -Origen y -Destino." }
}

function Obtener-Bases {
    if ($BasesDatos -and $BasesDatos.Trim()) {
        return @($BasesDatos -split '[,;]' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    }
    $t = Sql-Tabla $csOM "SELECT name FROM sys.databases WHERE database_id > 4 AND name NOT IN (N'SSISDB', N'distribution') AND state_desc = N'ONLINE' ORDER BY name"
    return @($t.Rows | ForEach-Object { [string]$_.name })
}

# ------------------------------------------------------------------------------
# FASE PREPARAR
# ------------------------------------------------------------------------------
function Fase-Preparar {
    Verificar-Instancias
    Titulo 'FASE PREPARAR: revisiones, bases vacias, logins'
    Escribir "Bases a migrar: $($Bases -join ', ')"
    if ([int](Sql-Valor $csOM "SELECT COUNT(*) FROM sys.databases WHERE name = N'SSISDB'") -gt 0) {
        Escribir 'SSISDB (catalogo de SSIS) NO se copia con este metodo: hay que crear el catalogo en la 2017 y volver a desplegar los proyectos. Queda en pendientes.' 'Yellow'
    }

    $colO = Sql-Valor $csOM "SELECT CAST(SERVERPROPERTY('Collation') AS nvarchar(128))"
    $colD = Sql-Valor $csDM "SELECT CAST(SERVERPROPERTY('Collation') AS nvarchar(128))"
    Escribir "Collation de instancia: origen $colO / destino $colD"
    if ($colO -ne $colD) { Escribir "AVISO: la collation de la instancia destino es distinta. Puede causar errores de collation con tablas temporales (tempdb). Lo ideal es reinstalar la 2017 con $colO." 'Yellow' }

    $soloWin = [int](Sql-Valor $csDM "SELECT CAST(SERVERPROPERTY('IsIntegratedSecurityOnly') AS int)")
    $loginsSql = [int](Sql-Valor $csOM "SELECT COUNT(*) FROM sys.sql_logins WHERE name NOT LIKE N'##%' AND principal_id > 1")
    if ($soloWin -eq 1 -and $loginsSql -gt 0) {
        throw "La 2017 acepta SOLO autenticacion de Windows y el origen tiene $loginsSql logins SQL (como el de Bizagi). Activa 'SQL Server and Windows Authentication mode' (Properties > Security), reinicia el servicio de la 2017 y vuelve a ejecutar."
    }

    try {
        $ifi = Sql-Valor $csDM "SELECT TOP 1 instant_file_initialization_enabled FROM sys.dm_server_services WHERE servicename LIKE N'SQL Server (%'"
        if ($ifi -ne 'Y') { Escribir 'AVISO: inicializacion instantanea de archivos desactivada: crear los archivos grandes puede tardar varios minutos.' 'Yellow' }
    } catch { }
    try {
        $tdb = Sql-Valor $csDM "SELECT TOP 1 physical_name FROM sys.master_files WHERE database_id = 2 AND type = 0"
        $uT = (Split-Path $tdb -Qualifier).ToUpper()
        $libreT = [int64]((New-Object System.IO.DriveInfo $uT).AvailableFreeSpace / 1MB)
        Escribir ("tempdb del destino en {0} con {1:N0} MB libres" -f $uT, $libreT)
    } catch { }

    # Recolectar archivos de cada base
    $infoBases = New-Object System.Collections.ArrayList
    $usadoTotal = [int64]0; $logTotal = [int64]0
    foreach ($db in $Bases) {
        if (Existe-BaseDestino $db) { Escribir "La base $db ya existe en el destino: se salta su creacion." 'Yellow'; continue }
        $i = Sql-Tabla $csOM "SELECT collation_name, compatibility_level, state_desc FROM sys.databases WHERE name = $(Lit $db)"
        if ($i.Rows.Count -eq 0) { throw "No existe la base $db en el origen." }
        if ($i.Rows[0].state_desc -ne 'ONLINE') { throw "La base $db esta en estado $($i.Rows[0].state_desc) en el origen." }
        $arch = Sql-Tabla (Cs $Origen $db) @"
SELECT df.file_id, df.name AS logico, df.type_desc AS tipo, ISNULL(fg.name, '') AS grupo,
       ISNULL(CAST(fg.is_default AS int), 0) AS grupo_default,
       CAST(FILEPROPERTY(df.name, 'SpaceUsed') AS bigint) * 8 / 1024 AS usado_mb
FROM sys.database_files df LEFT JOIN sys.filegroups fg ON fg.data_space_id = df.data_space_id
ORDER BY df.file_id
"@
        $raros = @($arch.Rows | Where-Object { $_.tipo -ne 'ROWS' -and $_.tipo -ne 'LOG' })
        if ($raros.Count -gt 0) { throw "La base $db tiene archivos FILESTREAM/FULLTEXT; este script no los maneja." }
        $usado = [int64]0
        foreach ($a in $arch.Rows) { if ($a.tipo -eq 'ROWS') { $usado += [int64]$a.usado_mb } }
        $logMB = [int64][math]::Min($TamanoLogMB, [math]::Max(512, [math]::Ceiling($usado / 10)))
        $usadoTotal += $usado; $logTotal += $logMB
        [void]$infoBases.Add([pscustomobject]@{ Db = $db; Collation = [string]$i.Rows[0].collation_name; Compat = [int]$i.Rows[0].compatibility_level; Archivos = $arch; Usado = $usado; LogMB = $logMB })
        Escribir ("Base {0}: datos usados {1:N0} MB, log inicial {2:N0} MB" -f $db, $usado, $logMB)
    }

    # Espacio en D:
    $uDatos = (Split-Path $RutaDatos -Qualifier).ToUpper()
    $uLog = (Split-Path $RutaLog -Qualifier).ToUpper()
    $libreDatos = [int64]((New-Object System.IO.DriveInfo $uDatos).AvailableFreeSpace / 1MB)
    $factor = 1.05
    if ($uDatos -eq $uLog) {
        $minimo = $usadoTotal + $logTotal + 2048
        Escribir ("Unidad {0}: necesario minimo {1:N0} MB, libre {2:N0} MB" -f $uDatos, $minimo, $libreDatos)
        if ($minimo -gt $libreDatos) { throw "No hay espacio suficiente en $uDatos. Borra la base de la 2019 (DROP DATABASE) o amplia el disco." }
        if ($usadoTotal * $factor + $logTotal + 2048 -gt $libreDatos) { $factor = 1.0 }
    }
    else {
        $libreLog = [int64]((New-Object System.IO.DriveInfo $uLog).AvailableFreeSpace / 1MB)
        if ($usadoTotal + 2048 -gt $libreDatos) { throw "No hay espacio suficiente en $uDatos para los datos." }
        if ($logTotal -gt $libreLog) { throw "No hay espacio suficiente en $uLog para los logs." }
        if ($usadoTotal * $factor + 2048 -gt $libreDatos) { $factor = 1.0 }
    }

    $null = New-Item -ItemType Directory -Force -Path $RutaDatos
    $null = New-Item -ItemType Directory -Force -Path $RutaLog
    $cuenta = Sql-Valor $csDM "SELECT TOP 1 service_account FROM sys.dm_server_services WHERE servicename LIKE N'SQL Server (%'"
    if ($cuenta) {
        foreach ($ruta in @($RutaDatos, $RutaLog) | Select-Object -Unique) {
            & icacls.exe $ruta /grant "$($cuenta):(OI)(CI)F" | Out-Null
            if ($LASTEXITCODE -eq 0) { Escribir "Permisos de control total para $cuenta en $ruta" }
            else { Escribir "AVISO: no pude dar permisos a $cuenta sobre $ruta" 'Yellow' }
        }
    }

    $sa = Sql-Valor $csDM 'SELECT SUSER_SNAME(0x01)'
    foreach ($ib in $infoBases) {
        $db = $ib.Db
        $asm = [int](Sql-Valor (Cs $Origen $db) 'SELECT COUNT(*) FROM sys.assemblies WHERE is_user_defined = 1')
        if ($asm -gt 0) {
            Sql-Ejecutar $csDM "EXEC sp_configure 'show advanced options', 1; RECONFIGURE; EXEC sp_configure 'clr enabled', 1; RECONFIGURE;"
            Escribir "La base $db tiene $asm ensamblados CLR: se activo 'clr enabled'."
            try {
                foreach ($t in (Sql-Tabla $csOM 'SELECT hash, description FROM sys.trusted_assemblies').Rows) {
                    $h = Hex $t.hash
                    if ([int](Sql-Valor $csDM "SELECT COUNT(*) FROM sys.trusted_assemblies WHERE hash = $h") -eq 0) {
                        Sql-Ejecutar $csDM ("EXEC sys.sp_add_trusted_assembly @hash = {0}, @description = {1}" -f $h, (Lit ([string](Nz $t.description))))
                    }
                }
            }
            catch { Escribir "AVISO ensamblados de confianza: $($_.Exception.Message)" 'Yellow' }
        }
        $grupos = [ordered]@{}; $specLog = New-Object System.Collections.ArrayList
        $grupoDefault = 'PRIMARY'; $primer = $true
        foreach ($a in $ib.Archivos.Rows) {
            $logico = [string]$a.logico
            $seguro = $logico -replace '[^\w\-]', '_'
            if ($a.tipo -eq 'ROWS') {
                $ext = if ($primer) { 'mdf' } else { 'ndf' }
                $primer = $false
                $mb = [int64][math]::Ceiling([double]$a.usado_mb * $factor)
                if ($mb -lt 256) { $mb = 256 }
                $fisico = Join-Path $RutaDatos ('{0}_{1}.{2}' -f $db, $seguro, $ext)
                $spec = '(NAME = {0}, FILENAME = {1}, SIZE = {2}MB, FILEGROWTH = 1024MB)' -f (Lit $logico), (Lit $fisico), $mb
                $g = [string]$a.grupo
                if (-not $grupos.Contains($g)) { $grupos[$g] = New-Object System.Collections.ArrayList }
                [void]$grupos[$g].Add($spec)
                if ([int]$a.grupo_default -eq 1) { $grupoDefault = $g }
            }
            else {
                $mb = if ($specLog.Count -eq 0) { $ib.LogMB } else { 512 }
                $fisico = Join-Path $RutaLog ('{0}_{1}.ldf' -f $db, $seguro)
                [void]$specLog.Add(('(NAME = {0}, FILENAME = {1}, SIZE = {2}MB, FILEGROWTH = 1024MB)' -f (Lit $logico), (Lit $fisico), $mb))
            }
        }
        $partes = New-Object System.Collections.ArrayList
        [void]$partes.Add('ON PRIMARY ' + ($grupos['PRIMARY'] -join ', '))
        foreach ($g in $grupos.Keys) { if ($g -ne 'PRIMARY') { [void]$partes.Add("FILEGROUP $(Q $g) " + ($grupos[$g] -join ', ')) } }
        $sqlCrear = "CREATE DATABASE $(Q $db) " + ($partes -join ', ') + ' LOG ON ' + ($specLog -join ', ') + " COLLATE $($ib.Collation)"
        Add-Content -Path $LogFile -Value $sqlCrear
        Escribir "Creando la base $db en $RutaDatos ..."
        Sql-Ejecutar $csDM $sqlCrear
        if ($grupoDefault -ne 'PRIMARY') { Sql-Ejecutar $csDM "ALTER DATABASE $(Q $db) MODIFY FILEGROUP $(Q $grupoDefault) DEFAULT" }
        $compat = [math]::Min($ib.Compat, 140)
        Sql-Ejecutar $csDM "ALTER DATABASE $(Q $db) SET RECOVERY SIMPLE; ALTER DATABASE $(Q $db) SET COMPATIBILITY_LEVEL = $compat;"
        try { Sql-Ejecutar $csDM "ALTER AUTHORIZATION ON DATABASE::$(Q $db) TO $(Q $sa)" } catch { }
        Escribir "Base $db creada (recovery SIMPLE durante la carga, compatibilidad $compat)." 'Green'
    }

    Copiar-Logins
    Listar-Pendientes
}

function Copiar-Logins {
    Titulo 'Copiando logins, roles y permisos de servidor'
    # Roles de servidor definidos por el usuario
    $rolesUsr = Sql-Tabla $csOM "SELECT name FROM sys.server_principals WHERE type = 'R' AND is_fixed_role = 0 AND name <> N'public'"
    foreach ($r in $rolesUsr.Rows) {
        if ($null -eq (Sql-Valor $csDM "SELECT SUSER_ID($(Lit $r.name))")) {
            try { Sql-Ejecutar $csDM "CREATE SERVER ROLE $(Q $r.name)"; Escribir "Rol de servidor creado: $($r.name)" }
            catch { Escribir "AVISO rol $($r.name): $($_.Exception.Message)" 'Yellow' }
        }
    }
    $logins = Sql-Tabla $csOM @"
SELECT sp.name, sp.type, sp.sid, sp.default_database_name, sp.default_language_name, sp.is_disabled,
       CAST(LOGINPROPERTY(sp.name, 'PasswordHash') AS varbinary(256)) AS hash,
       ISNULL(sl.is_policy_checked, 0) AS politica, ISNULL(sl.is_expiration_checked, 0) AS expiracion
FROM sys.server_principals sp
LEFT JOIN sys.sql_logins sl ON sl.principal_id = sp.principal_id
WHERE sp.type IN ('S', 'U', 'G') AND sp.principal_id > 1
  AND sp.name NOT LIKE N'##%' AND sp.name NOT LIKE N'NT SERVICE\%' AND sp.name NOT LIKE N'NT AUTHORITY\%' AND sp.name NOT LIKE N'BUILTIN\%'
ORDER BY sp.name
"@
    $copiados = New-Object System.Collections.ArrayList
    foreach ($r in $rolesUsr.Rows) { [void]$copiados.Add([string]$r.name) }
    foreach ($l in $logins.Rows) {
        $nombre = [string]$l.name
        $sidO = Hex $l.sid
        $sidD = Sql-Valor $csDM "SELECT CONVERT(varchar(200), sid, 1) FROM sys.server_principals WHERE name = $(Lit $nombre)"
        if ($sidD) {
            if ($sidD -ne $sidO) { Escribir "AVISO: el login $nombre ya existe en el destino con OTRO SID. Borralo y vuelve a ejecutar Preparar, o sus usuarios quedaran huerfanos." 'Yellow' }
            else { Escribir "Login $nombre ya existe (mismo SID)." }
            [void]$copiados.Add($nombre); continue
        }
        $defDb = [string](Nz $l.default_database_name)
        if (-not $defDb -or -not (Existe-BaseDestino $defDb)) { $defDb = 'master' }
        $idioma = [string](Nz $l.default_language_name); if (-not $idioma) { $idioma = 'us_english' }
        try {
            if ($l.type -eq 'S') {
                if ($l.hash -is [DBNull]) { Escribir "AVISO: no pude leer el password de $nombre; crealo a mano." 'Yellow'; continue }
                $sql = "CREATE LOGIN $(Q $nombre) WITH PASSWORD = $(Hex $l.hash) HASHED, SID = $sidO, DEFAULT_DATABASE = $(Q $defDb), DEFAULT_LANGUAGE = $(Q $idioma), CHECK_POLICY = $(OnOff ([bool]$l.politica)), CHECK_EXPIRATION = $(OnOff ([bool]$l.politica -and [bool]$l.expiracion))"
            }
            else { $sql = "CREATE LOGIN $(Q $nombre) FROM WINDOWS WITH DEFAULT_DATABASE = $(Q $defDb), DEFAULT_LANGUAGE = $(Q $idioma)" }
            Sql-Ejecutar $csDM $sql
            if ([bool]$l.is_disabled) { Sql-Ejecutar $csDM "ALTER LOGIN $(Q $nombre) DISABLE" }
            Escribir "Login creado: $nombre" 'Green'
            [void]$copiados.Add($nombre)
        }
        catch { Escribir "ERROR creando el login $nombre : $($_.Exception.Message)" 'Red' }
    }
    $miembros = Sql-Tabla $csOM @"
SELECT r.name AS rol, m.name AS miembro
FROM sys.server_role_members rm
JOIN sys.server_principals r ON r.principal_id = rm.role_principal_id
JOIN sys.server_principals m ON m.principal_id = rm.member_principal_id
"@
    foreach ($r in $miembros.Rows) {
        if ($copiados -notcontains $r.miembro) { continue }
        try { Sql-Ejecutar $csDM "ALTER SERVER ROLE $(Q $r.rol) ADD MEMBER $(Q $r.miembro)"; Escribir "   $($r.miembro) -> rol $($r.rol)" }
        catch { Escribir "AVISO rol $($r.rol) para $($r.miembro): $($_.Exception.Message)" 'Yellow' }
    }
    $perms = Sql-Tabla $csOM @"
SELECT p.state_desc, p.permission_name, sp.name
FROM sys.server_permissions p JOIN sys.server_principals sp ON sp.principal_id = p.grantee_principal_id
WHERE p.class = 100 AND NOT (p.type = 'COSQ' AND p.state IN ('G', 'W'))
"@
    foreach ($p in $perms.Rows) {
        if ($copiados -notcontains $p.name) { continue }
        $estado = [string]$p.state_desc; $extra = ''
        if ($estado -eq 'GRANT_WITH_GRANT_OPTION') { $estado = 'GRANT'; $extra = ' WITH GRANT OPTION' }
        try { Sql-Ejecutar $csDM "$estado $($p.permission_name) TO $(Q $p.name)$extra" }
        catch { Escribir "AVISO permiso $($p.permission_name) para $($p.name): $($_.Exception.Message)" 'Yellow' }
    }
    Escribir "Logins y roles listos: $($copiados.Count)" 'Green'
}

function Listar-Pendientes {
    $archivo = Join-Path $RutaTrabajo 'pendientes_manuales_2017.txt'
    $l = New-Object System.Collections.ArrayList
    [void]$l.Add("PENDIENTES MANUALES - $(Get-Date)")
    [void]$l.Add('')
    if ([int](Sql-Valor $csOM "SELECT COUNT(*) FROM sys.databases WHERE name = N'SSISDB'") -gt 0) {
        [void]$l.Add('SSISDB: en la 2017, Integration Services Catalogs > Create Catalog. Luego redesplegar los proyectos SSIS')
        [void]$l.Add('        compilados para SQL Server 2017 (TargetServerVersion = SQL Server 2017 en SSDT/Visual Studio).')
        [void]$l.Add('')
    }
    $ls = Sql-Tabla $csOM 'SELECT name, product, data_source FROM sys.servers WHERE is_linked = 1'
    [void]$l.Add("LINKED SERVERS ($($ls.Rows.Count)) - crearlos a mano (los passwords no se pueden copiar):")
    foreach ($s in $ls.Rows) { [void]$l.Add("   - $($s.name) ($($s.product) / $($s.data_source))") }
    $cr = Sql-Tabla $csOM 'SELECT name, credential_identity FROM sys.credentials'
    [void]$l.Add("CREDENCIALES ($($cr.Rows.Count)) - crearlas a mano:")
    foreach ($c in $cr.Rows) { [void]$l.Add("   - $($c.name) ($($c.credential_identity))") }
    $px = Sql-Tabla $csOM 'SELECT name FROM msdb.dbo.sysproxies'
    [void]$l.Add("PROXIES DEL AGENT ($($px.Rows.Count)) - crearlos a mano antes de activar los jobs que los usan:")
    foreach ($p in $px.Rows) { [void]$l.Add("   - $($p.name)") }
    [void]$l.Add('')
    [void]$l.Add('JOBS: se crean DESACTIVADOS en la 2017. Para activarlos usa D:\Migracion\activar_jobs_2017.sql')
    [void]$l.Add('      y desactiva los de la 2022 con D:\Migracion\desactivar_jobs_2022.sql (para que no corran dos veces).')
    [void]$l.Add('PUERTO: cuando todo este validado, dejar la 2017 en TCP 1433 (IPAll) y la 2022 en otro puerto.')
    [void]$l.Add('BIZAGI: Data Source = bsncp52db.cosan.corp llega por TCP 1433. Recycle del application pool y reiniciar Scheduler.')
    [void]$l.Add('BACKUP: hacer BACKUP FULL de cada base en la 2017 al terminar.')
    Set-Content -Path $archivo -Value $l
    Escribir "Pendientes manuales en $archivo" 'Yellow'
}

# ------------------------------------------------------------------------------
# FASE ESQUEMA
# ------------------------------------------------------------------------------
function Fase-Esquema {
    Verificar-Instancias
    $faltan = New-Object System.Collections.ArrayList
    foreach ($db in $Bases) {
        Titulo "FASE ESQUEMA: $db"
        $archivo = Join-Path $RutaTrabajo ('{0}_esquema.sql' -f $db)
        $csO = Cs $Origen $db; $csD = Cs $Destino $db
        if (-not (Existe-BaseDestino $db)) { Escribir "La base $db no existe en el destino. Ejecuta -Fase Preparar." 'Red'; [void]$faltan.Add($db); continue }
        if (-not (Test-Path $archivo)) { Escribir "No encuentro $archivo. Generalo con SSMS (ver instrucciones al inicio)." 'Red'; [void]$faltan.Add($db); continue }
        $n = [int](Sql-Valor $csD 'SELECT COUNT(*) FROM sys.tables WHERE is_ms_shipped = 0')
        if ($n -gt 0) { Escribir "La base $db ya tiene $n tablas en el destino: se salta (el esquema ya se ejecuto)." 'Yellow'; continue }

        $texto = [System.IO.File]::ReadAllText($archivo)
        if ($texto -match '(?im)^\s*CREATE\s+DATABASE\b') {
            $m = [regex]::Match($texto, '(?im)^\s*USE\s+\[' + [regex]::Escape($db) + '\]\s*$')
            if (-not $m.Success) { Escribir "El script de $db trae CREATE DATABASE pero no encuentro USE [$db]." 'Red'; [void]$faltan.Add($db); continue }
            $texto = $texto.Substring($m.Index)
        }
        $salida = Join-Path $RutaTrabajo ('esquema_errores_{0}_{1}.txt' -f $db, $Marca)
        $lotes = @([regex]::Split($texto, '(?im)^[ \t]*GO[ \t]*\r?$') | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        Escribir "Ejecutando $($lotes.Count) lotes del esquema de $db ..."
        $errores = New-Object System.Collections.ArrayList
        $cn = New-Object System.Data.SqlClient.SqlConnection $csD
        $cn.Open(); $num = 0
        try {
            foreach ($lote in $lotes) {
                $num++
                $cmd = $cn.CreateCommand(); $cmd.CommandText = $lote; $cmd.CommandTimeout = 0
                try { [void]$cmd.ExecuteNonQuery() }
                catch {
                    $ex = $_.Exception; while ($ex.InnerException) { $ex = $ex.InnerException }
                    $ini = (($lote.Trim() -split "`n" | Select-Object -First 3) -join ' ') -replace '\s+', ' '
                    if ($ini.Length -gt 200) { $ini = $ini.Substring(0, 200) }
                    [void]$errores.Add("LOTE $num : $($ex.Message -replace '\s+', ' ')  ||  $ini")
                    if ($cn.State -ne [System.Data.ConnectionState]::Open) { $cn.Dispose(); $cn = New-Object System.Data.SqlClient.SqlConnection $csD; $cn.Open() }
                }
                if ($num % 100 -eq 0) { Write-Progress -Activity "Esquema $db" -Status "$num de $($lotes.Count)" -PercentComplete ([int](100 * $num / $lotes.Count)) }
            }
        }
        finally { $cn.Dispose() }
        Write-Progress -Activity "Esquema $db" -Completed
        Set-Content -Path $salida -Value $errores
        Sql-Ejecutar $csDM "ALTER DATABASE $(Q $db) SET READ_WRITE WITH ROLLBACK IMMEDIATE"

        $tO = [int](Sql-Valor $csO 'SELECT COUNT(*) FROM sys.tables WHERE is_ms_shipped = 0')
        $tD = [int](Sql-Valor $csD 'SELECT COUNT(*) FROM sys.tables WHERE is_ms_shipped = 0')
        $oO = [int](Sql-Valor $csO 'SELECT COUNT(*) FROM sys.objects WHERE is_ms_shipped = 0')
        $oD = [int](Sql-Valor $csD 'SELECT COUNT(*) FROM sys.objects WHERE is_ms_shipped = 0')
        Escribir "$db -> Tablas: origen $tO / destino $tD.  Objetos: origen $oO / destino $oD"
        if ($errores.Count -gt 0) {
            Escribir "El esquema de $db dio $($errores.Count) errores. Detalle en $salida" 'Red'
            foreach ($e in ($errores | Select-Object -First 15)) { Escribir "   $e" 'Red' }
        }
        if ($tD -lt $tO) { Escribir "ERROR: el esquema de $db quedo incompleto ($tD de $tO tablas)." 'Red'; [void]$faltan.Add($db); continue }
        if ($errores.Count -gt 0) {
            $resp = Read-Host "Las tablas de $db estan todas. Escribe SI para seguir de todas formas"
            if ($resp -ne 'SI') { throw "Detenido por errores en el esquema de $db." }
        }
        else { Escribir "Esquema de $db creado sin errores." 'Green' }
    }
    if ($faltan.Count -gt 0) { throw "Faltan esquemas por completar: $($faltan -join ', ')" }
}

# ------------------------------------------------------------------------------
# FASE DATOS
# ------------------------------------------------------------------------------
function Limpiar-Tabla([string]$Cadena, [string]$Obj) {
    try { Sql-Ejecutar $Cadena "TRUNCATE TABLE $Obj" }
    catch { Sql-Ejecutar $Cadena "WHILE 1 = 1 BEGIN DELETE TOP (200000) FROM $Obj; IF @@ROWCOUNT = 0 BREAK; END" }
}

function Datos-Base([string]$db) {
    $csO = Cs $Origen $db; $csD = Cs $Destino $db
    Titulo "FASE DATOS: $db"
    if (-not (Existe-BaseDestino $db)) { Escribir "La base $db no existe en el destino." 'Red'; return $false }
    # Seguridad: la fase Datos vacia tablas incompletas; nunca con una aplicacion ya conectada a la 2017
    $apps = [int](Sql-Valor $csDM "SELECT COUNT(*) FROM sys.dm_exec_sessions WHERE database_id = DB_ID($(Lit $db)) AND is_user_process = 1 AND session_id <> @@SPID AND ISNULL(program_name, N'') <> N'Migracion2017' AND ISNULL(program_name, N'') NOT LIKE N'Microsoft SQL Server Management Studio%'")
    if ($apps -gt 0) { throw "Hay $apps conexiones de aplicaciones a $db en la 2017. Si Bizagi ya usa esta base, NO ejecutes -Fase Datos: usa -Fase Completar." }
    Sql-Ejecutar $csDM "ALTER DATABASE $(Q $db) SET READ_WRITE WITH ROLLBACK IMMEDIATE; ALTER DATABASE $(Q $db) SET RECOVERY SIMPLE;"
    # Sin estadisticas automaticas durante la carga: si se actualizan a mitad de un INSERT BULK
    # en paralelo, SQL Server corta la carga con "schema change of the target table".
    # La fase Finalizar las deja igual que en el origen y ejecuta sp_updatestats.
    Sql-Ejecutar $csDM "ALTER DATABASE $(Q $db) SET AUTO_UPDATE_STATISTICS_ASYNC OFF; ALTER DATABASE $(Q $db) SET AUTO_UPDATE_STATISTICS OFF; ALTER DATABASE $(Q $db) SET AUTO_CREATE_STATISTICS OFF;"
    Escribir "Estadisticas automaticas desactivadas en $db durante la carga (Finalizar las restaura)."

    $esp = Sql-Tabla $csO "SELECT s.name + '.' + t.name AS tabla FROM sys.tables t JOIN sys.schemas s ON s.schema_id = t.schema_id WHERE t.is_ms_shipped = 0 AND (t.temporal_type = 1 OR t.is_memory_optimized = 1 OR t.is_external = 1 OR t.is_filetable = 1)"
    foreach ($e in $esp.Rows) { Escribir "AVISO: $($e.tabla) es una tabla especial (temporal/memoria/externa/filetable) y no se copia." 'Yellow' }

    $tablasO = Sql-Tabla $csO @"
SELECT s.name AS esquema, t.name AS tabla, ISNULL(SUM(ps.row_count), 0) AS filas,
       ISNULL(SUM(ps.used_page_count), 0) * 8 / 1024 AS mb
FROM sys.tables t JOIN sys.schemas s ON s.schema_id = t.schema_id
LEFT JOIN sys.dm_db_partition_stats ps ON ps.object_id = t.object_id AND ps.index_id IN (0, 1)
WHERE t.is_ms_shipped = 0 AND t.temporal_type <> 1 AND t.is_memory_optimized = 0 AND t.is_external = 0 AND t.is_filetable = 0
GROUP BY s.name, t.name ORDER BY mb DESC
"@
    $filasD = Filas-Por-Tabla $csD
    $cols = Sql-Tabla $csD @"
SELECT s.name AS esquema, t.name AS tabla, c.name AS columna
FROM sys.columns c JOIN sys.tables t ON t.object_id = c.object_id JOIN sys.schemas s ON s.schema_id = t.schema_id
WHERE t.is_ms_shipped = 0 AND c.is_computed = 0 AND c.system_type_id <> 189 AND ISNULL(c.generated_always_type, 0) = 0
ORDER BY s.name, t.name, c.column_id
"@
    $colsD = @{}
    foreach ($c in $cols.Rows) {
        $k = "$($c.esquema).$($c.tabla)"
        if (-not $colsD.ContainsKey($k)) { $colsD[$k] = New-Object System.Collections.ArrayList }
        [void]$colsD[$k].Add([string]$c.columna)
    }

    $idx = Sql-Tabla $csD @"
SELECT QUOTENAME(s.name) + '.' + QUOTENAME(t.name) AS obj, QUOTENAME(i.name) AS idx
FROM sys.indexes i JOIN sys.tables t ON t.object_id = i.object_id JOIN sys.schemas s ON s.schema_id = t.schema_id
WHERE i.type = 2 AND i.is_disabled = 0 AND i.is_unique = 0 AND i.is_primary_key = 0 AND i.is_unique_constraint = 0 AND t.is_ms_shipped = 0
"@
    if ($idx.Rows.Count -gt 0) {
        $err = Sql-Lote $csD @($idx.Rows | ForEach-Object { "ALTER INDEX $($_.idx) ON $($_.obj) DISABLE" })
        Escribir "Indices no clusterizados desactivados para la carga: $($idx.Rows.Count - $err)"
    }

    $pendientes = New-Object System.Collections.ArrayList
    $tablasRango = New-Object System.Collections.ArrayList
    $faltantes = 0; $saltadas = 0; $mbTotal = [int64]0
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    foreach ($t in $tablasO.Rows) {
        $k = "$($t.esquema).$($t.tabla)"
        if (-not $colsD.ContainsKey($k)) { Escribir "ERROR: la tabla $k no existe en el destino." 'Red'; $faltantes++; continue }
        if (Es-Diferida $k) { Escribir ("{0}: {1:N0} MB, se deja para la fase Completar (no se toca)." -f $k, [int64]$t.mb) 'Yellow'; continue }
        $fo = [int64]$t.filas
        $fd = if ($filasD.ContainsKey($k)) { $filasD[$k] } else { [int64]0 }
        if ($fo -eq $fd) { $saltadas++; continue }
        $obj = (Q $t.esquema) + '.' + (Q $t.tabla)
        if ($fd -gt 0) { Escribir "Vaciando $k (copia anterior incompleta: $fd filas)..."; Limpiar-Tabla $csD $obj }
        $mb = [int64]$t.mb; $mbTotal += $mb
        $columnas = [string[]]$colsD[$k].ToArray()

        $rangos = $null
        if ($mb -ge $UmbralRangosMB) {
            $key = Sql-Tabla $csO @"
SELECT c.name AS col, ty.name AS tipo, c.is_nullable
FROM sys.indexes i
JOIN sys.index_columns ic ON ic.object_id = i.object_id AND ic.index_id = i.index_id AND ic.key_ordinal = 1
JOIN sys.columns c ON c.object_id = ic.object_id AND c.column_id = ic.column_id
JOIN sys.types ty ON ty.user_type_id = c.user_type_id
WHERE i.object_id = OBJECT_ID($(Lit $obj)) AND i.index_id = 1
"@
            if ($key.Rows.Count -gt 0 -and @('tinyint','smallint','int','bigint','numeric','decimal') -contains [string]$key.Rows[0].tipo) {
                $col = [string]$key.Rows[0].col
                $mm = (Sql-Tabla $csO "SELECT CONVERT(varchar(60), CAST(MIN($(Q $col)) AS decimal(38,0))) AS mn, CONVERT(varchar(60), CAST(MAX($(Q $col)) AS decimal(38,0))) AS mx FROM $obj").Rows[0]
                if (-not ($mm.mn -is [DBNull]) -and -not ($mm.mx -is [DBNull])) {
                    $mn = [decimal]::Parse([string]$mm.mn, $inv); $mx = [decimal]::Parse([string]$mm.mx, $inv)
                    if ($mx -gt $mn) {
                        $paso = [decimal]::Ceiling(($mx - $mn + 1) / $RangosPorTabla)
                        $rangos = New-Object System.Collections.ArrayList
                        for ($i = 0; $i -lt $RangosPorTabla; $i++) {
                            $lo = $mn + $i * $paso
                            if ($lo -gt $mx) { break }
                            [void]$rangos.Add("$(Q $col) >= $($lo.ToString($inv)) AND $(Q $col) < $(($lo + $paso).ToString($inv))")
                        }
                        if ([bool]$key.Rows[0].is_nullable) { [void]$rangos.Add("$(Q $col) IS NULL") }
                    }
                }
            }
        }
        if ($rangos) {
            # El valor original se toma del ORIGEN (en el destino puede haber quedado DISABLE por una ejecucion cortada)
            $esc = [string](Sql-Valor $csO "SELECT lock_escalation_desc FROM sys.tables WHERE object_id = OBJECT_ID($(Lit $obj))")
            if (-not $esc) { $esc = 'TABLE' }
            Sql-Ejecutar $csD "ALTER TABLE $obj SET (LOCK_ESCALATION = DISABLE)"
            [void]$tablasRango.Add([pscustomobject]@{ Obj = $obj; Esc = $esc })
            Escribir ("{0}: {1:N0} MB, se copia en {2} rangos en paralelo" -f $k, $mb, $rangos.Count)
            $n = 0
            foreach ($w in $rangos) {
                $n++
                $item = [pscustomobject]@{ Esquema = [string]$t.esquema; Tabla = [string]$t.tabla; Columnas = $columnas; Where = $w; TablaLock = $false; MB = [int64]($mb / $rangos.Count); Etiqueta = "$k (rango $n/$($rangos.Count))" }
                [void]$pendientes.Add([pscustomobject]@{ MB = $item.MB; Args = @($item, $csO, $csD, $BatchSize) })
            }
        }
        else {
            $item = [pscustomobject]@{ Esquema = [string]$t.esquema; Tabla = [string]$t.tabla; Columnas = $columnas; Where = ''; TablaLock = $true; MB = $mb; Etiqueta = $k }
            [void]$pendientes.Add([pscustomobject]@{ MB = $mb; Args = @($item, $csO, $csD, $BatchSize) })
        }
    }
    $tareas = New-Object System.Collections.ArrayList
    foreach ($p in ($pendientes | Sort-Object -Property MB -Descending)) { [void]$tareas.Add($p.Args) }
    Escribir ("{0}: {1} tablas, ya completas o vacias {2}, por copiar {3:N0} MB en {4} tareas, {5} a la vez" -f $db, $tablasO.Rows.Count, $saltadas, $mbTotal, $tareas.Count, $Paralelo)

    $inicio = Get-Date
    try { $res = Invoke-EnParalelo -Bloque $BloqueCopia -Tareas $tareas.ToArray() -Hilos $Paralelo -Titulo "Copiando $db" }
    finally {
        foreach ($tr in $tablasRango) {
            try { Sql-Ejecutar $csD "ALTER TABLE $($tr.Obj) SET (LOCK_ESCALATION = $($tr.Esc))" }
            catch { Escribir "AVISO: restaura a mano ALTER TABLE $($tr.Obj) SET (LOCK_ESCALATION = $($tr.Esc))" 'Yellow' }
        }
    }
    Escribir ("Copia de {0} terminada en {1:N1} horas. Verificando filas..." -f $db, ((Get-Date) - $inicio).TotalHours)

    $filasD2 = Filas-Por-Tabla $csD
    $malas = New-Object System.Collections.ArrayList
    foreach ($t in $tablasO.Rows) {
        $k = "$($t.esquema).$($t.tabla)"
        if (Es-Diferida $k) { continue }
        $fd = if ($filasD2.ContainsKey($k)) { $filasD2[$k] } else { [int64]-1 }
        if ($fd -ne [int64]$t.filas) { [void]$malas.Add("$k : origen $($t.filas) / destino $fd") }
    }
    if ($malas.Count -gt 0 -or $faltantes -gt 0) {
        $arch = Join-Path $RutaTrabajo ('tablas_incompletas_{0}_{1}.txt' -f $db, $Marca)
        Set-Content -Path $arch -Value $malas
        Escribir "$db : $($malas.Count) tablas incompletas (lista en $arch). Vuelve a ejecutar -Fase Datos: solo repite esas." 'Red'
        return $false
    }
    if ($script:Diferidas.Count -gt 0) { Escribir "$db : todas las tablas copiadas completas, menos las diferidas ($($script:Diferidas -join ', ')), que se terminan con -Fase Completar." 'Green' }
    else { Escribir "$db : todas las tablas copiadas completas." 'Green' }
    return $true
}

function Fase-Datos {
    Verificar-Instancias
    Cortar-Sesiones-Previas
    $script:DatosOk = $true
    foreach ($db in $Bases) {
        $ok = Datos-Base $db
        if (-not $ok) { $script:DatosOk = $false }
    }
}

# ------------------------------------------------------------------------------
# FASE FINALIZAR
# ------------------------------------------------------------------------------
# Reconstruye los indices desactivados de las tablas que acepta $Incluir (recibe "esquema.tabla").
# $EnLinea: con la app funcionando se usa ONLINE = ON (Enterprise); si no se puede, no se bloquea la tabla:
# el comando queda anotado para hacerlo fuera de horario.
function Reconstruir-Indices([string]$csO, [string]$csD, [scriptblock]$Incluir, [string]$db, [switch]$EnLinea) {
    $sqlIdx = "SELECT s.name + '.' + t.name AS tk, s.name + '.' + t.name + '.' + i.name AS clave, QUOTENAME(s.name) + '.' + QUOTENAME(t.name) AS obj, QUOTENAME(i.name) AS idx, i.is_disabled FROM sys.indexes i JOIN sys.tables t ON t.object_id = i.object_id JOIN sys.schemas s ON s.schema_id = t.schema_id WHERE i.type > 0 AND t.is_ms_shipped = 0 AND i.name IS NOT NULL"
    $desO = @{}
    foreach ($i in (Sql-Tabla $csO $sqlIdx).Rows) { if ([bool]$i.is_disabled) { $desO[[string]$i.clave] = $true } }
    $tareas = New-Object System.Collections.ArrayList; $aDes = New-Object System.Collections.ArrayList
    foreach ($i in (Sql-Tabla $csD $sqlIdx).Rows) {
        if (-not (& $Incluir ([string]$i.tk))) { continue }
        $od = $desO.ContainsKey([string]$i.clave)
        if ([bool]$i.is_disabled -and -not $od) {
            $sql = "ALTER INDEX $($i.idx) ON $($i.obj) REBUILD"
            if ($EnLinea) { $sql += ' WITH (ONLINE = ON)' }
            [void]$tareas.Add(@($csD, $sql, "indice $($i.clave)"))
        }
        elseif (-not [bool]$i.is_disabled -and $od) { [void]$aDes.Add("ALTER INDEX $($i.idx) ON $($i.obj) DISABLE") }
    }
    Escribir "Reconstruyendo $($tareas.Count) indices..."
    $res = Invoke-EnParalelo -Bloque $BloqueSql -Tareas $tareas.ToArray() -Hilos $Paralelo -Titulo "Indices $db"
    if ($aDes.Count -gt 0) { [void](Sql-Lote $csD $aDes.ToArray()) }
    return ,$res
}

# Deja las FKs/checks como en el origen. $Incluir recibe (tabla, tabla referenciada).
# $SinValidar: las activa sin revisar los datos existentes (no bloquea la tabla con la app en uso);
# la validacion completa queda en un archivo para hacerla fuera de horario.
function Reactivar-Restricciones([string]$csO, [string]$csD, [scriptblock]$Incluir, [string]$db, [switch]$SinValidar) {
    $sqlCons = "SELECT s.name AS esquema, OBJECT_NAME(c.parent_object_id) AS tabla, c.ref, c.name, c.is_disabled, c.is_not_trusted FROM (SELECT name, parent_object_id, schema_id, is_disabled, is_not_trusted, OBJECT_SCHEMA_NAME(referenced_object_id) + '.' + OBJECT_NAME(referenced_object_id) AS ref FROM sys.foreign_keys UNION ALL SELECT name, parent_object_id, schema_id, is_disabled, is_not_trusted, '' AS ref FROM sys.check_constraints) c JOIN sys.schemas s ON s.schema_id = c.schema_id"
    $consO = @{}
    foreach ($c in (Sql-Tabla $csO $sqlCons).Rows) { $consO["$($c.esquema).$($c.tabla).$($c.name)"] = @{ Dis = [bool]$c.is_disabled; NoConf = [bool]$c.is_not_trusted } }
    $tareas = New-Object System.Collections.ArrayList; $despues = New-Object System.Collections.ArrayList
    foreach ($c in (Sql-Tabla $csD $sqlCons).Rows) {
        if (-not (& $Incluir "$($c.esquema).$($c.tabla)" ([string](Nz $c.ref)))) { continue }
        $k = "$($c.esquema).$($c.tabla).$($c.name)"; $obj = (Q $c.esquema) + '.' + (Q $c.tabla)
        $dis = $false; $noConf = $false
        if ($consO.ContainsKey($k)) { $dis = $consO[$k].Dis; $noConf = $consO[$k].NoConf }
        $sql = $null
        if ($dis) { if (-not [bool]$c.is_disabled) { $sql = "ALTER TABLE $obj NOCHECK CONSTRAINT $(Q $c.name)" } }
        elseif ($noConf) { if ([bool]$c.is_disabled) { $sql = "ALTER TABLE $obj WITH NOCHECK CHECK CONSTRAINT $(Q $c.name)" } }
        elseif ([bool]$c.is_disabled -or [bool]$c.is_not_trusted) {
            if ($SinValidar) {
                if ([bool]$c.is_disabled) { $sql = "ALTER TABLE $obj WITH NOCHECK CHECK CONSTRAINT $(Q $c.name)" }
                [void]$despues.Add("ALTER TABLE $obj WITH CHECK CHECK CONSTRAINT $(Q $c.name);")
            }
            else { $sql = "ALTER TABLE $obj WITH CHECK CHECK CONSTRAINT $(Q $c.name)" }
        }
        if ($sql) { [void]$tareas.Add(@($csD, $sql, "restriccion $k")) }
    }
    Escribir "Reactivando $($tareas.Count) FKs/checks..."
    $res = Invoke-EnParalelo -Bloque $BloqueSql -Tareas $tareas.ToArray() -Hilos $Paralelo -Titulo "Restricciones $db"
    if ($despues.Count -gt 0) {
        $arch = Join-Path $RutaTrabajo ("validar_restricciones_fuera_de_horario_{0}_{1}.sql" -f $db, $Marca)
        Set-Content -Path $arch -Value (@("USE $(Q $db);", 'GO') + $despues.ToArray())
        Escribir "$($despues.Count) FKs/checks quedaron activas sin revisar los datos antiguos. Para revisarlas fuera de horario: $arch" 'Yellow'
    }
    return ,$res
}

function Finalizar-Base([string]$db) {
    $csO = Cs $Origen $db; $csD = Cs $Destino $db; $bd = Q $db
    Titulo "FASE FINALIZAR: $db"
    if (-not (Existe-BaseDestino $db)) { Escribir "La base $db no existe en el destino." 'Red'; return }
    if ($script:Diferidas.Count -gt 0) { Escribir "Tablas diferidas (sus indices y FKs se terminan en -Fase Completar): $($script:Diferidas -join ', ')" 'Yellow' }

    $r1 = Reconstruir-Indices $csO $csD { param($t) -not (Es-Diferida $t) } $db
    $r2 = Reactivar-Restricciones $csO $csD { param($t, $ref) -not (Es-Diferida $t) -and -not (Es-Diferida $ref) } $db

    $sqlTrg = "SELECT ISNULL(OBJECT_SCHEMA_NAME(tr.parent_id), '') AS esquema, ISNULL(OBJECT_NAME(tr.parent_id), '') AS tabla, tr.name, tr.parent_class, tr.is_disabled FROM sys.triggers tr WHERE tr.is_ms_shipped = 0"
    $trgO = @{}
    foreach ($t in (Sql-Tabla $csO $sqlTrg).Rows) { $trgO["$($t.esquema).$($t.tabla).$($t.name)"] = [bool]$t.is_disabled }
    foreach ($t in (Sql-Tabla $csD $sqlTrg).Rows) {
        $k = "$($t.esquema).$($t.tabla).$($t.name)"
        if (-not $trgO.ContainsKey($k) -or $trgO[$k] -eq [bool]$t.is_disabled) { continue }
        $acc = if ($trgO[$k]) { 'DISABLE' } else { 'ENABLE' }
        if ([int]$t.parent_class -eq 0) { $sql = "$acc TRIGGER $(Q $t.name) ON DATABASE" }
        else { $sql = "$acc TRIGGER $(Q $t.esquema).$(Q $t.name) ON $(Q $t.esquema).$(Q $t.tabla)" }
        try { Sql-Ejecutar $csD $sql } catch { Escribir "ERROR trigger $k : $($_.Exception.Message)" 'Red' }
    }

    $sqlId = "SELECT s.name AS esquema, t.name AS tabla, CONVERT(varchar(60), CAST(ic.last_value AS decimal(38,0))) AS ultimo, CONVERT(varchar(60), CAST(ic.increment_value AS decimal(38,0))) AS incremento, (SELECT ISNULL(SUM(ps.row_count), 0) FROM sys.dm_db_partition_stats ps WHERE ps.object_id = t.object_id AND ps.index_id IN (0, 1)) AS filas FROM sys.identity_columns ic JOIN sys.tables t ON t.object_id = ic.object_id JOIN sys.schemas s ON s.schema_id = t.schema_id WHERE t.is_ms_shipped = 0"
    $idD = @{}
    foreach ($x in (Sql-Tabla $csD $sqlId).Rows) { $idD["$($x.esquema).$($x.tabla)"] = $x }
    $aj = 0
    foreach ($x in (Sql-Tabla $csO $sqlId).Rows) {
        $k = "$($x.esquema).$($x.tabla)"; $u = Nz $x.ultimo
        if ($null -eq $u -or -not $idD.ContainsKey($k)) { continue }
        $d = $idD[$k]; $ud = Nz $d.ultimo
        if ($ud -eq $u) { continue }
        $v = [decimal]$u
        if ([int64]$d.filas -eq 0 -and $null -eq $ud) { $v = $v + [decimal]$x.incremento }
        try { Sql-Ejecutar $csD ("DBCC CHECKIDENT ({0}, RESEED, {1}) WITH NO_INFOMSGS" -f (Lit ((Q $x.esquema) + '.' + (Q $x.tabla))), $v.ToString([System.Globalization.CultureInfo]::InvariantCulture)); $aj++ }
        catch { Escribir "ERROR identity $k : $($_.Exception.Message)" 'Red' }
    }
    Escribir "Identity ajustados: $aj"

    $seqs = Sql-Tabla $csO "SELECT s.name AS esquema, sq.name, CONVERT(varchar(60), CAST(sq.last_used_value AS decimal(38,0))) AS ultimo, CONVERT(varchar(60), CAST(sq.increment AS decimal(38,0))) AS incremento FROM sys.sequences sq JOIN sys.schemas s ON s.schema_id = sq.schema_id"
    foreach ($q in $seqs.Rows) {
        $u = Nz $q.ultimo; if ($null -eq $u) { continue }
        $sig = ([decimal]$u + [decimal]$q.incremento).ToString([System.Globalization.CultureInfo]::InvariantCulture)
        try { Sql-Ejecutar $csD "ALTER SEQUENCE $(Q $q.esquema).$(Q $q.name) RESTART WITH $sig" } catch { Escribir "ERROR secuencia $($q.name): $($_.Exception.Message)" 'Red' }
    }

    $op = (Sql-Tabla $csOM "SELECT compatibility_level, is_read_committed_snapshot_on, snapshot_isolation_state, page_verify_option_desc, is_auto_create_stats_on, is_auto_update_stats_on, is_auto_update_stats_async_on, is_auto_close_on, is_auto_shrink_on, is_trustworthy_on, is_parameterization_forced, recovery_model_desc, SUSER_SNAME(owner_sid) AS duenio FROM sys.databases WHERE name = $(Lit $db)").Rows[0]
    $opciones = @(
        "ALTER DATABASE $bd SET COMPATIBILITY_LEVEL = $([math]::Min([int]$op.compatibility_level, 140))",
        "ALTER DATABASE $bd SET READ_COMMITTED_SNAPSHOT $(OnOff ([bool]$op.is_read_committed_snapshot_on)) WITH ROLLBACK IMMEDIATE",
        "ALTER DATABASE $bd SET ALLOW_SNAPSHOT_ISOLATION $(OnOff ([int]$op.snapshot_isolation_state -eq 1))",
        "ALTER DATABASE $bd SET PAGE_VERIFY $($op.page_verify_option_desc)",
        "ALTER DATABASE $bd SET AUTO_CREATE_STATISTICS $(OnOff ([bool]$op.is_auto_create_stats_on))",
        "ALTER DATABASE $bd SET AUTO_UPDATE_STATISTICS $(OnOff ([bool]$op.is_auto_update_stats_on))",
        "ALTER DATABASE $bd SET AUTO_UPDATE_STATISTICS_ASYNC $(OnOff ([bool]$op.is_auto_update_stats_async_on))",
        "ALTER DATABASE $bd SET AUTO_CLOSE $(OnOff ([bool]$op.is_auto_close_on))",
        "ALTER DATABASE $bd SET AUTO_SHRINK $(OnOff ([bool]$op.is_auto_shrink_on))",
        "ALTER DATABASE $bd SET TRUSTWORTHY $(OnOff ([bool]$op.is_trustworthy_on))",
        "ALTER DATABASE $bd SET PARAMETERIZATION $(if ([bool]$op.is_parameterization_forced) { 'FORCED' } else { 'SIMPLE' })"
    )
    foreach ($s in $opciones) { try { Sql-Ejecutar $csDM $s } catch { Escribir "AVISO: $s -> $($_.Exception.Message)" 'Yellow' } }
    $dsc = Sql-Tabla $csO "SELECT name, CAST(value AS nvarchar(50)) AS valor FROM sys.database_scoped_configurations WHERE name IN ('MAXDOP', 'LEGACY_CARDINALITY_ESTIMATION', 'PARAMETER_SNIFFING', 'QUERY_OPTIMIZER_HOTFIXES')"
    foreach ($c in $dsc.Rows) {
        $v = [string]$c.valor
        if ($c.name -ne 'MAXDOP') { $v = if ($v -eq '1') { 'ON' } else { 'OFF' } }
        try { Sql-Ejecutar $csD "ALTER DATABASE SCOPED CONFIGURATION SET $($c.name) = $v" } catch { }
    }
    $duenio = [string](Nz $op.duenio)
    if ($duenio -and (Sql-Valor $csDM "SELECT SUSER_ID($(Lit $duenio))")) {
        try { Sql-Ejecutar $csDM "ALTER AUTHORIZATION ON DATABASE::$bd TO $(Q $duenio)"; Escribir "Dueno de ${db}: $duenio" }
        catch { Escribir "AVISO: no pude poner a $duenio como dueno de $db (queda sa)." 'Yellow' }
    }
    else { Escribir "El dueno original de $db ($duenio) no existe en el destino: queda sa." 'Yellow' }

    Escribir "Actualizando estadisticas de $db..."
    try { Sql-Ejecutar $csD 'EXEC sp_updatestats' } catch { Escribir "AVISO sp_updatestats: $($_.Exception.Message)" 'Yellow' }
    try { Sql-Ejecutar $csDM "ALTER DATABASE $bd SET RECOVERY $($op.recovery_model_desc)" } catch { }

    $e1 = @($r1 | Where-Object { -not $_.Ok }).Count; $e2 = @($r2 | Where-Object { -not $_.Ok }).Count
    if ($e1 + $e2 -gt 0) { Escribir "$db : Finalizar con errores ($e1 indices, $e2 restricciones). Revisa el log." 'Red' }
    else { Escribir "$db : Finalizar completo." 'Green' }
}

function Fase-Finalizar {
    Verificar-Instancias
    foreach ($db in $Bases) { Finalizar-Base $db }
    Escribir 'IMPORTANTE: haz un BACKUP FULL de cada base en la 2017.' 'Yellow'
}

# ------------------------------------------------------------------------------
# FASE COMPLETAR (tablas diferidas; se puede correr con Bizagi funcionando)
# ------------------------------------------------------------------------------
# Cada rango de la clave: si ya coincide con el origen no se toca; si quedo a medias y lo copiado
# es un tramo inicial exacto, continua desde ahi; si no, borra solo las filas antiguas de ese rango
# y lo copia de nuevo. Las filas nuevas que escriba la app no se tocan nunca.
$BloqueCompletar = {
    param($Item, $CadenaOrigen, $CadenaDestino, $Lote)
    $r = [ordered]@{ Etiqueta = $Item.Etiqueta; Ok = $false; Error = $null; Detalle = '' }
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    function V([string]$Cad, [string]$Sql) {
        $cn = New-Object System.Data.SqlClient.SqlConnection $Cad
        try { $cn.Open(); $c = $cn.CreateCommand(); $c.CommandTimeout = 0; $c.CommandText = $Sql; $x = $c.ExecuteScalar(); if ($x -is [DBNull]) { return $null }; return $x }
        finally { $cn.Dispose() }
    }
    function E([string]$Cad, [string]$Sql) {
        $cn = New-Object System.Data.SqlClient.SqlConnection $Cad
        try { $cn.Open(); $c = $cn.CreateCommand(); $c.CommandTimeout = 0; $c.CommandText = $Sql; [void]$c.ExecuteNonQuery() }
        finally { $cn.Dispose() }
    }
    $obj = '[' + $Item.Esquema.Replace(']', ']]') + '].[' + $Item.Tabla.Replace(']', ']]') + ']'
    $cols = ($Item.Columnas | ForEach-Object { '[' + $_.Replace(']', ']]') + ']' }) -join ', '
    $kc = '[' + $Item.Col.Replace(']', ']]') + ']'
    if ($Item.EsNulo) { $rango = "$kc IS NULL" } else { $rango = "$kc >= $($Item.Lo) AND $kc < $($Item.Hi)" }
    $fa = $Item.FiltroApp
    $accion = ''
    for ($intento = 1; $intento -le 4; $intento++) {
        try {
            $nO = [int64](V $CadenaOrigen "SELECT COUNT_BIG(*) FROM $obj WHERE $rango")
            $nD = [int64](V $CadenaDestino "SELECT COUNT_BIG(*) FROM $obj WHERE $rango$fa")
            if ($nO -eq $nD) {
                $r.Ok = $true; $r.Error = $null
                if (-not $accion) { $accion = 'ya estaba completo' }
                $r.Detalle = '{0} ({1:N0} filas, {2:N0} s)' -f $accion, $nO, $sw.Elapsed.TotalSeconds
                break
            }
            if ($intento -eq 4) { $r.Error = "origen $nO / destino $nD filas despues de 3 intentos"; break }
            if ($nD -gt 0 -and -not $Item.Seguro) { $r.Error = "el rango tiene filas a medias y la tabla no tiene identity: deten Bizagi y ejecuta -Fase Completar con -AppDetenida"; break }
            $desde = $null
            if ($nD -gt 0 -and -not $Item.EsNulo) {
                $k = [string](V $CadenaDestino "SELECT CONVERT(varchar(60), CAST(MAX($kc) AS decimal(38,0))) FROM $obj WHERE $rango$fa")
                $pO = [int64](V $CadenaOrigen "SELECT COUNT_BIG(*) FROM $obj WHERE $kc >= $($Item.Lo) AND $kc < $k")
                $pD = [int64](V $CadenaDestino "SELECT COUNT_BIG(*) FROM $obj WHERE $kc >= $($Item.Lo) AND $kc < $k$fa")
                if ($pO -eq $pD) { $desde = $k }
            }
            if ($desde) {
                E $CadenaDestino "WHILE 1 = 1 BEGIN DELETE TOP (50000) FROM $obj WHERE $kc = $desde$fa; IF @@ROWCOUNT = 0 BREAK; END"
                $where = "$kc >= $desde AND $kc < $($Item.Hi)"
                $accion = "continuado desde $desde"
            }
            else {
                if ($nD -gt 0) { E $CadenaDestino "WHILE 1 = 1 BEGIN DELETE TOP (50000) FROM $obj WHERE $rango$fa; IF @@ROWCOUNT = 0 BREAK; END" }
                $where = $rango
                $accion = 'copiado completo'
            }
            $src = New-Object System.Data.SqlClient.SqlConnection $CadenaOrigen
            $bc = $null; $lector = $null
            try {
                $src.Open()
                $cmd = $src.CreateCommand(); $cmd.CommandTimeout = 0
                $cmd.CommandText = "SELECT $cols FROM $obj WHERE $where ORDER BY $kc OPTION (MAXDOP 1)"
                $lector = $cmd.ExecuteReader([System.Data.CommandBehavior]::SequentialAccess)
                $opciones = [System.Data.SqlClient.SqlBulkCopyOptions]::KeepIdentity -bor
                            [System.Data.SqlClient.SqlBulkCopyOptions]::KeepNulls -bor
                            [System.Data.SqlClient.SqlBulkCopyOptions]::UseInternalTransaction
                $bc = [System.Data.SqlClient.SqlBulkCopy]::new($CadenaDestino, $opciones)
                $bc.DestinationTableName = $obj
                $bc.BatchSize = $Lote
                $bc.BulkCopyTimeout = 0
                $bc.EnableStreaming = $true
                foreach ($c in $Item.Columnas) { [void]$bc.ColumnMappings.Add($c, $c) }
                $bc.WriteToServer($lector)
            }
            finally {
                if ($bc) { $bc.Close() }
                if ($lector) { $lector.Dispose() }
                $src.Dispose()
            }
        }
        catch { $r.Error = $_.Exception.Message; Start-Sleep -Seconds (15 * $intento) }
    }
    [pscustomobject]$r
}

function Completar-Base([string]$db) {
    $csO = Cs $Origen $db; $csD = Cs $Destino $db; $bd = Q $db
    Titulo "FASE COMPLETAR: $db"
    if (-not (Existe-BaseDestino $db)) { Escribir "La base $db no existe en el destino." 'Red'; return $true }
    $inv = [System.Globalization.CultureInfo]::InvariantCulture

    $tablasO = Sql-Tabla $csO @"
SELECT s.name AS esquema, t.name AS tabla, ISNULL(SUM(ps.used_page_count), 0) * 8 / 1024 AS mb
FROM sys.tables t JOIN sys.schemas s ON s.schema_id = t.schema_id
LEFT JOIN sys.dm_db_partition_stats ps ON ps.object_id = t.object_id AND ps.index_id IN (0, 1)
WHERE t.is_ms_shipped = 0 GROUP BY s.name, t.name
"@
    $lista = New-Object System.Collections.ArrayList
    foreach ($d in $script:Diferidas) {
        foreach ($t in $tablasO.Rows) { if ("$($t.esquema).$($t.tabla)" -ieq $d) { [void]$lista.Add($t) } }
    }
    if ($lista.Count -eq 0) { Escribir "$db no tiene tablas diferidas."; return $true }

    # Simple durante el relleno, para que el log no crezca sin control; al final vuelve al modelo del origen
    $recOrigen = [string](Sql-Valor $csOM "SELECT recovery_model_desc FROM sys.databases WHERE name = $(Lit $db)")
    Sql-Ejecutar $csDM "ALTER DATABASE $bd SET RECOVERY SIMPLE"
    $enterprise = [int](Sql-Valor $csDM "SELECT CAST(SERVERPROPERTY('EngineEdition') AS int)") -eq 3

    $tareas = New-Object System.Collections.ArrayList
    $info = New-Object System.Collections.ArrayList
    $okTablas = New-Object 'System.Collections.Generic.List[string]'
    $malTablas = New-Object 'System.Collections.Generic.List[string]'
    foreach ($t in $lista) {
        $k = "$($t.esquema).$($t.tabla)"; $obj = (Q $t.esquema) + '.' + (Q $t.tabla); $mb = [int64]$t.mb
        $columnas = @((Sql-Tabla $csD "SELECT c.name FROM sys.columns c WHERE c.object_id = OBJECT_ID($(Lit $obj)) AND c.is_computed = 0 AND c.system_type_id <> 189 AND ISNULL(c.generated_always_type, 0) = 0 ORDER BY c.column_id").Rows | ForEach-Object { [string]$_.name })
        $key = Sql-Tabla $csO @"
SELECT c.name AS col, ty.name AS tipo, c.is_nullable
FROM sys.indexes i
JOIN sys.index_columns ic ON ic.object_id = i.object_id AND ic.index_id = i.index_id AND ic.key_ordinal = 1
JOIN sys.columns c ON c.object_id = ic.object_id AND c.column_id = ic.column_id
JOIN sys.types ty ON ty.user_type_id = c.user_type_id
WHERE i.object_id = OBJECT_ID($(Lit $obj)) AND i.index_id = 1
"@
        if ($key.Rows.Count -eq 0 -or @('tinyint','smallint','int','bigint','numeric','decimal') -notcontains [string]$key.Rows[0].tipo) {
            Escribir "ERROR: $k no tiene una clave clusterizada numerica; no se puede completar por rangos con la app en uso." 'Red'
            [void]$malTablas.Add($k); continue
        }
        $col = [string]$key.Rows[0].col

        # Filas nuevas de la app: tienen identity mayor que el ultimo del origen
        $id = Sql-Tabla $csO "SELECT c.name, CONVERT(varchar(60), CAST(IDENT_CURRENT($(Lit $obj)) AS decimal(38,0))) AS ultimo FROM sys.identity_columns c WHERE c.object_id = OBJECT_ID($(Lit $obj))"
        $fa = ''
        if ($id.Rows.Count -gt 0) {
            $idCol = [string]$id.Rows[0].name; $idUlt = [string](Nz $id.Rows[0].ultimo)
            if ($idUlt) {
                $idD = [string](Sql-Valor $csD "SELECT CONVERT(varchar(60), CAST(IDENT_CURRENT($(Lit $obj)) AS decimal(38,0)))")
                if (-not $idD -or [decimal]::Parse($idD, $inv) -lt [decimal]::Parse($idUlt, $inv)) {
                    Sql-Ejecutar $csD "DBCC CHECKIDENT ($(Lit $obj), RESEED, $idUlt) WITH NO_INFOMSGS"
                }
                if ($idCol -ne $col) { $fa = " AND $(Q $idCol) <= $idUlt" }
            }
        }
        $seguro = ($id.Rows.Count -gt 0) -or $AppDetenida
        if (-not $seguro) { Escribir "AVISO: $k no tiene identity. Los rangos vacios se copian; los que tengan filas a medias quedan para cuando Bizagi este detenido (-AppDetenida)." 'Yellow' }

        $mm = (Sql-Tabla $csO "SELECT CONVERT(varchar(60), CAST(MIN($(Q $col)) AS decimal(38,0))) AS mn, CONVERT(varchar(60), CAST(MAX($(Q $col)) AS decimal(38,0))) AS mx FROM $obj").Rows[0]
        $rangos = New-Object System.Collections.ArrayList
        if (-not ($mm.mn -is [DBNull])) {
            $mn = [decimal]::Parse([string]$mm.mn, $inv); $mx = [decimal]::Parse([string]$mm.mx, $inv)
            # Mismos cortes que la fase Datos, para reconocer los rangos que ya quedaron completos
            $paso = [decimal]::Ceiling(($mx - $mn + 1) / $RangosPorTabla)
            if ($paso -lt 1) { $paso = 1 }
            for ($i = 0; $i -lt $RangosPorTabla; $i++) {
                $lo = $mn + $i * $paso
                if ($lo -gt $mx) { break }
                $hi = $lo + $paso; if ($hi -gt ($mx + 1)) { $hi = $mx + 1 }
                [void]$rangos.Add(@{ Lo = $lo.ToString($inv); Hi = $hi.ToString($inv); EsNulo = $false })
            }
        }
        if ([bool]$key.Rows[0].is_nullable) { [void]$rangos.Add(@{ Lo = ''; Hi = ''; EsNulo = $true }) }

        $esc = [string](Sql-Valor $csO "SELECT lock_escalation_desc FROM sys.tables WHERE object_id = OBJECT_ID($(Lit $obj))")
        if (-not $esc) { $esc = 'TABLE' }
        Sql-Ejecutar $csD "ALTER TABLE $obj SET (LOCK_ESCALATION = DISABLE)"
        try { Sql-Ejecutar $csD "EXEC sp_autostats $(Lit $obj), 'OFF'" } catch { }
        [void]$info.Add([pscustomobject]@{ K = $k; Obj = $obj; Esc = $esc })
        Escribir ("{0}: {1:N0} MB, se revisa en {2} rangos" -f $k, $mb, $rangos.Count)
        $n = 0
        foreach ($rg in $rangos) {
            $n++
            $item = [pscustomobject]@{ Esquema = [string]$t.esquema; Tabla = [string]$t.tabla; Columnas = $columnas; Col = $col; Lo = $rg.Lo; Hi = $rg.Hi; EsNulo = $rg.EsNulo; FiltroApp = $fa; Seguro = $seguro; Etiqueta = "$k (rango $n/$($rangos.Count))" }
            [void]$tareas.Add(@($item, $csO, $csD, $BatchSize))
        }
    }

    $inicio = Get-Date
    $res = $null
    try { $res = Invoke-EnParalelo -Bloque $BloqueCompletar -Tareas $tareas.ToArray() -Hilos $Paralelo -Titulo "Completando $db" }
    finally {
        foreach ($x in $info) {
            try { Sql-Ejecutar $csD "ALTER TABLE $($x.Obj) SET (LOCK_ESCALATION = $($x.Esc))" }
            catch { Escribir "AVISO: restaura a mano ALTER TABLE $($x.Obj) SET (LOCK_ESCALATION = $($x.Esc))" 'Yellow' }
        }
    }
    Escribir ("Relleno de {0} terminado en {1:N1} horas." -f $db, ((Get-Date) - $inicio).TotalHours)

    foreach ($x in $info) {
        $fallos = @($res | Where-Object { -not $_.Ok -and $_.Etiqueta -like "$($x.K) (rango*" }).Count
        if ($fallos -gt 0) { [void]$malTablas.Add($x.K); Escribir "$($x.K): $fallos rangos con error. Vuelve a ejecutar -Fase Completar (solo repite lo que falta)." 'Red' }
        else { [void]$okTablas.Add($x.K); Escribir "$($x.K): todas las filas del origen estan en el destino." 'Green' }
    }

    if ($okTablas.Count -gt 0) {
        $incl = { param($t) $okTablas.Contains($t) }.GetNewClosure()
        if ($enterprise) { [void](Reconstruir-Indices $csO $csD $incl $db -EnLinea) }
        else { Escribir 'La edicion no es Enterprise: los indices de estas tablas se reconstruyen fuera de horario con -Fase Finalizar (sin -Diferir).' 'Yellow' }
        $inclR = { param($t, $ref) ($okTablas.Contains($t) -or $okTablas.Contains($ref)) -and -not ($malTablas.Contains($t) -or $malTablas.Contains($ref)) }.GetNewClosure()
        [void](Reactivar-Restricciones $csO $csD $inclR $db -SinValidar)
        foreach ($x in ($info | Where-Object { $okTablas.Contains($_.K) })) {
            try { Sql-Ejecutar $csD "EXEC sp_autostats $(Lit $x.Obj), 'ON'"; Sql-Ejecutar $csD "UPDATE STATISTICS $($x.Obj)" }
            catch { Escribir "AVISO estadisticas $($x.K): $($_.Exception.Message)" 'Yellow' }
        }
    }
    if ($recOrigen -and $malTablas.Count -eq 0) { try { Sql-Ejecutar $csDM "ALTER DATABASE $bd SET RECOVERY $recOrigen" } catch { } }
    if ($malTablas.Count -gt 0) { Escribir "$db : faltan $($malTablas -join ', ')." 'Red'; return $false }
    Escribir "$db : tablas diferidas completas." 'Green'
    return $true
}

function Fase-Completar {
    if ($script:Diferidas.Count -eq 0) { throw 'Indica las tablas con -Diferir "dbo.Tabla1,dbo.Tabla2" (las mismas que en la fase Datos).' }
    Verificar-Instancias
    Cortar-Sesiones-Previas
    $script:DatosOk = $true
    foreach ($db in $Bases) { if (-not (Completar-Base $db)) { $script:DatosOk = $false } }
    Escribir 'Cuando todo este completo: BACKUP FULL de la base en la 2017.' 'Yellow'
}

# ------------------------------------------------------------------------------
# FASE JOBS (operadores, categorias y jobs del Agent; se crean DESACTIVADOS)
# ------------------------------------------------------------------------------
function Exec-Proc($Cn, [string]$Proc, [hashtable]$Params, [string]$OutGuid) {
    $cmd = $Cn.CreateCommand()
    $cmd.CommandType = [System.Data.CommandType]::StoredProcedure
    $cmd.CommandText = $Proc
    $cmd.CommandTimeout = 0
    foreach ($k in $Params.Keys) {
        $v = $Params[$k]
        if ($null -eq $v -or $v -is [DBNull]) { continue }
        [void]$cmd.Parameters.AddWithValue('@' + $k, $v)
    }
    if ($OutGuid) {
        $p = $cmd.Parameters.Add('@' + $OutGuid, [System.Data.SqlDbType]::UniqueIdentifier)
        $p.Direction = [System.Data.ParameterDirection]::Output
    }
    [void]$cmd.ExecuteNonQuery()
    if ($OutGuid) { return $cmd.Parameters['@' + $OutGuid].Value }
}

function Fase-Jobs {
    Verificar-Instancias
    Titulo 'FASE JOBS: operadores y jobs del SQL Server Agent'
    $sa = [string](Sql-Valor $csDM 'SELECT SUSER_SNAME(0x01)')
    $basesDestino = @((Sql-Tabla $csDM 'SELECT name FROM sys.databases').Rows | ForEach-Object { [string]$_.name })
    $proxiesD = @((Sql-Tabla $csDM 'SELECT name FROM msdb.dbo.sysproxies').Rows | ForEach-Object { [string]$_.name })
    $jobsD = @((Sql-Tabla $csDM 'SELECT name FROM msdb.dbo.sysjobs').Rows | ForEach-Object { [string]$_.name })
    $opsD = @((Sql-Tabla $csDM 'SELECT name FROM msdb.dbo.sysoperators').Rows | ForEach-Object { [string]$_.name })

    $cn = New-Object System.Data.SqlClient.SqlConnection $csDM
    $cn.Open()
    $activar = New-Object System.Collections.ArrayList
    $desactivar = New-Object System.Collections.ArrayList
    $creados = 0; $saltados = 0; $fallidos = 0
    try {
        foreach ($o in (Sql-Tabla $csOM 'SELECT name, enabled, email_address, pager_address FROM msdb.dbo.sysoperators').Rows) {
            if ($opsD -contains [string]$o.name) { continue }
            try {
                Exec-Proc $cn 'msdb.dbo.sp_add_operator' @{ name = [string]$o.name; enabled = [byte]$o.enabled; email_address = (Nz $o.email_address); pager_address = (Nz $o.pager_address) } $null
                $opsD += [string]$o.name
                Escribir "Operador creado: $($o.name)"
            }
            catch { Escribir "AVISO operador $($o.name): $($_.Exception.Message)" 'Yellow' }
        }

        $jobs = Sql-Tabla $csOM @"
SELECT j.job_id, j.name, j.enabled, j.description, c.name AS categoria, SUSER_SNAME(j.owner_sid) AS duenio,
       j.notify_level_eventlog, j.notify_level_email, j.notify_level_page, j.delete_level, j.start_step_id,
       oe.name AS op_email, op.name AS op_page
FROM msdb.dbo.sysjobs j
LEFT JOIN msdb.dbo.syscategories c ON c.category_id = j.category_id
LEFT JOIN msdb.dbo.sysoperators oe ON oe.id = j.notify_email_operator_id
LEFT JOIN msdb.dbo.sysoperators op ON op.id = j.notify_page_operator_id
ORDER BY j.name
"@
        foreach ($j in $jobs.Rows) {
            $nombre = [string]$j.name
            if ($jobsD -contains $nombre) { Escribir "Job ya existe en el destino, se salta: $nombre"; $saltados++; continue }
            $avisos = New-Object System.Collections.ArrayList
            $jid = [guid]$j.job_id
            $pasos = Sql-Tabla $csOM @"
SELECT s.step_id, s.step_name, s.subsystem, s.command, s.flags, s.additional_parameters, s.cmdexec_success_code,
       s.on_success_action, s.on_success_step_id, s.on_fail_action, s.on_fail_step_id, s.server, s.database_name,
       s.database_user_name, s.retry_attempts, s.retry_interval, s.os_run_priority, s.output_file_name, p.name AS proxy
FROM msdb.dbo.sysjobsteps s LEFT JOIN msdb.dbo.sysproxies p ON p.proxy_id = s.proxy_id
WHERE s.job_id = '$jid' ORDER BY s.step_id
"@
            $horarios = Sql-Tabla $csOM @"
SELECT sc.name, sc.enabled, sc.freq_type, sc.freq_interval, sc.freq_subday_type, sc.freq_subday_interval,
       sc.freq_relative_interval, sc.freq_recurrence_factor, sc.active_start_date, sc.active_end_date,
       sc.active_start_time, sc.active_end_time
FROM msdb.dbo.sysjobschedules js JOIN msdb.dbo.sysschedules sc ON sc.schedule_id = js.schedule_id
WHERE js.job_id = '$jid'
"@
            $nuevo = $null
            try {
                $cat = [string](Nz $j.categoria)
                if ($cat) {
                    $c = $cn.CreateCommand()
                    $c.CommandText = "IF NOT EXISTS (SELECT 1 FROM msdb.dbo.syscategories WHERE name = @n AND category_class = 1) EXEC msdb.dbo.sp_add_category @class = N'JOB', @type = N'LOCAL', @name = @n"
                    [void]$c.Parameters.AddWithValue('@n', $cat)
                    [void]$c.ExecuteNonQuery()
                }
                $duenio = [string](Nz $j.duenio)
                if (-not $duenio -or $null -eq (Sql-Valor $csDM "SELECT SUSER_ID($(Lit $duenio))")) { [void]$avisos.Add("dueno '$duenio' no existe, queda $sa"); $duenio = $sa }
                $opE = [string](Nz $j.op_email); if ($opE -and $opsD -notcontains $opE) { $opE = $null }
                $opP = [string](Nz $j.op_page); if ($opP -and $opsD -notcontains $opP) { $opP = $null }
                $nuevo = Exec-Proc $cn 'msdb.dbo.sp_add_job' @{
                    job_name = $nombre; enabled = [byte]0; description = (Nz $j.description); category_name = $(if ($cat) { $cat } else { $null })
                    owner_login_name = $duenio; notify_level_eventlog = [int]$j.notify_level_eventlog
                    notify_level_email = $(if ($opE) { [int]$j.notify_level_email } else { $null })
                    notify_level_page = $(if ($opP) { [int]$j.notify_level_page } else { $null })
                    notify_email_operator_name = $(if ($opE) { $opE } else { $null })
                    notify_page_operator_name = $(if ($opP) { $opP } else { $null })
                    delete_level = [int]$j.delete_level
                } 'job_id'
                foreach ($s in $pasos.Rows) {
                    $dbPaso = [string](Nz $s.database_name)
                    if ($dbPaso -and $basesDestino -notcontains $dbPaso) { throw "el paso $($s.step_id) usa la base '$dbPaso', que no existe en el destino" }
                    $proxy = [string](Nz $s.proxy)
                    if ($proxy -and $proxiesD -notcontains $proxy) { [void]$avisos.Add("proxy '$proxy' no existe: el paso $($s.step_id) quedo sin proxy (crealo antes de activar)"); $proxy = $null }
                    if ([string]$s.subsystem -eq 'SSIS') { [void]$avisos.Add("paso $($s.step_id) es SSIS: revisar paquete/catalogo") }
                    Exec-Proc $cn 'msdb.dbo.sp_add_jobstep' @{
                        job_id = $nuevo; step_id = [int]$s.step_id; step_name = [string]$s.step_name; subsystem = [string]$s.subsystem
                        command = (Nz $s.command); additional_parameters = (Nz $s.additional_parameters); cmdexec_success_code = [int]$s.cmdexec_success_code
                        on_success_action = [byte]$s.on_success_action; on_success_step_id = [int]$s.on_success_step_id
                        on_fail_action = [byte]$s.on_fail_action; on_fail_step_id = [int]$s.on_fail_step_id
                        server = $(if ([string](Nz $s.server)) { [string]$s.server } else { $null })
                        database_name = $(if ($dbPaso) { $dbPaso } else { $null }); database_user_name = (Nz $s.database_user_name)
                        retry_attempts = [int]$s.retry_attempts; retry_interval = [int]$s.retry_interval; os_run_priority = [int]$s.os_run_priority
                        output_file_name = (Nz $s.output_file_name); flags = [int]$s.flags; proxy_name = $(if ($proxy) { $proxy } else { $null })
                    } $null
                }
                Exec-Proc $cn 'msdb.dbo.sp_update_job' @{ job_id = $nuevo; start_step_id = [int]$j.start_step_id } $null
                foreach ($h in $horarios.Rows) {
                    Exec-Proc $cn 'msdb.dbo.sp_add_jobschedule' @{
                        job_id = $nuevo; name = [string]$h.name; enabled = [byte]$h.enabled; freq_type = [int]$h.freq_type
                        freq_interval = [int]$h.freq_interval; freq_subday_type = [int]$h.freq_subday_type; freq_subday_interval = [int]$h.freq_subday_interval
                        freq_relative_interval = [int]$h.freq_relative_interval; freq_recurrence_factor = [int]$h.freq_recurrence_factor
                        active_start_date = [int]$h.active_start_date; active_end_date = [int]$h.active_end_date
                        active_start_time = [int]$h.active_start_time; active_end_time = [int]$h.active_end_time
                    } $null
                }
                Exec-Proc $cn 'msdb.dbo.sp_add_jobserver' @{ job_id = $nuevo; server_name = '(local)' } $null
                $creados++
                Escribir "Job creado (desactivado): $nombre  [$($pasos.Rows.Count) pasos, $($horarios.Rows.Count) horarios]" 'Green'
                foreach ($a in $avisos) { Escribir "   AVISO: $a" 'Yellow' }
                if ([int]$j.enabled -eq 1) {
                    [void]$activar.Add("EXEC msdb.dbo.sp_update_job @job_name = $(Lit $nombre), @enabled = 1;")
                    [void]$desactivar.Add("EXEC msdb.dbo.sp_update_job @job_name = $(Lit $nombre), @enabled = 0;")
                }
            }
            catch {
                $fallidos++
                $msg = $_.Exception.Message
                $ex = $_.Exception; while ($ex.InnerException) { $ex = $ex.InnerException; $msg = $ex.Message }
                Escribir "ERROR job $nombre : $msg" 'Red'
                if ($nuevo) { try { Exec-Proc $cn 'msdb.dbo.sp_delete_job' @{ job_id = $nuevo } $null } catch { } }
            }
        }
    }
    finally { $cn.Dispose() }
    Set-Content -Path (Join-Path $RutaTrabajo 'activar_jobs_2017.sql') -Value (@('-- Ejecutar en la 2017 cuando todo este validado') + $activar)
    Set-Content -Path (Join-Path $RutaTrabajo 'desactivar_jobs_2022.sql') -Value (@('-- Ejecutar en la 2022 para que los jobs no corran dos veces') + $desactivar)
    Escribir "Jobs: creados $creados, ya existian $saltados, con error $fallidos." 'Cyan'
    Escribir "Para activarlos: D:\Migracion\activar_jobs_2017.sql (2017) y D:\Migracion\desactivar_jobs_2022.sql (2022)." 'Yellow'
}

# ------------------------------------------------------------------------------
# FASE VALIDAR
# ------------------------------------------------------------------------------
$script:Resumen = New-Object System.Collections.ArrayList
$script:Reporte = New-Object System.Collections.ArrayList

function Comparar {
    param([string]$Nombre, [string]$Sql, [string]$CadO, [string]$CadD)
    try { $o = Sql-Tabla $CadO $Sql; $d = Sql-Tabla $CadD $Sql }
    catch {
        Escribir ("{0,-48} ERROR al consultar: {1}" -f $Nombre, $_.Exception.Message) 'Red'
        [void]$script:Resumen.Add([pscustomobject]@{ Chequeo = $Nombre; Diferencias = -1 }); return
    }
    $setO = New-Object 'System.Collections.Generic.HashSet[string]'
    $setD = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($r in $o.Rows) { [void]$setO.Add((($r.ItemArray | ForEach-Object { if ($_ -is [DBNull]) { 'NULL' } else { [string]$_ } }) -join ' | ')) }
    foreach ($r in $d.Rows) { [void]$setD.Add((($r.ItemArray | ForEach-Object { if ($_ -is [DBNull]) { 'NULL' } else { [string]$_ } }) -join ' | ')) }
    $falta = @($setO | Where-Object { -not $setD.Contains($_) })
    $sobra = @($setD | Where-Object { -not $setO.Contains($_) })
    $dif = $falta.Count + $sobra.Count
    if ($dif -eq 0) { $txt = 'OK'; $color = 'Green' } else { $txt = "$dif diferencias"; $color = 'Red' }
    Escribir ("{0,-48} origen {1,7}  destino {2,7}  {3}" -f $Nombre, $o.Rows.Count, $d.Rows.Count, $txt) $color
    [void]$script:Reporte.Add("=== $Nombre : $txt")
    foreach ($x in $falta) { [void]$script:Reporte.Add("   SOLO EN ORIGEN  : $x") }
    foreach ($x in $sobra) { [void]$script:Reporte.Add("   SOLO EN DESTINO : $x") }
    [void]$script:Resumen.Add([pscustomobject]@{ Chequeo = $Nombre; Diferencias = $dif })
}

function Fase-Validar {
    Verificar-Instancias
    Titulo 'FASE VALIDAR'
    $script:Resumen.Clear(); $script:Reporte.Clear()

    Comparar '[servidor] Logins' "SELECT name, type_desc, CONVERT(varchar(200), sid, 1) AS sid, is_disabled FROM sys.server_principals WHERE type IN ('S','U','G','R') AND principal_id > 1 AND is_fixed_role = 0 AND name NOT LIKE N'##%' AND name NOT LIKE N'NT SERVICE\%' AND name NOT LIKE N'NT AUTHORITY\%' AND name NOT LIKE N'BUILTIN\%' AND name <> N'public'" $csOM $csDM
    Comparar '[servidor] Miembros de roles' "SELECT r.name, m.name FROM sys.server_role_members rm JOIN sys.server_principals r ON r.principal_id = rm.role_principal_id JOIN sys.server_principals m ON m.principal_id = rm.member_principal_id WHERE m.name NOT LIKE N'NT SERVICE\%' AND m.name NOT LIKE N'NT AUTHORITY\%' AND m.principal_id > 1" $csOM $csDM
    Comparar '[servidor] Jobs (pasos y horarios)' "SELECT j.name, (SELECT COUNT(*) FROM msdb.dbo.sysjobsteps s WHERE s.job_id = j.job_id) AS pasos, (SELECT COUNT(*) FROM msdb.dbo.sysjobschedules js WHERE js.job_id = j.job_id) AS horarios FROM msdb.dbo.sysjobs j" $csOM $csDM

    foreach ($db in $Bases) {
        if (-not (Existe-BaseDestino $db)) { Escribir "[$db] no existe en el destino." 'Red'; [void]$script:Resumen.Add([pscustomobject]@{ Chequeo = "[$db] existe"; Diferencias = 1 }); continue }
        $csO = Cs $Origen $db; $csD = Cs $Destino $db; $p = "[$db]"
        Comparar "$p Opciones" "SELECT compatibility_level, collation_name, is_read_committed_snapshot_on, snapshot_isolation_state_desc, recovery_model_desc, page_verify_option_desc FROM sys.databases WHERE name = $(Lit $db)" $csOM $csDM
        Comparar "$p Objetos por tipo" "SELECT type_desc, COUNT(*) FROM sys.objects WHERE is_ms_shipped = 0 AND type NOT IN ('IT','S') GROUP BY type_desc" $csO $csD
        Comparar "$p Objetos por nombre" "SELECT s.name + '.' + o.name, o.type_desc FROM sys.objects o JOIN sys.schemas s ON s.schema_id = o.schema_id WHERE o.is_ms_shipped = 0 AND o.type NOT IN ('IT','S') AND NOT EXISTS (SELECT 1 FROM sys.key_constraints k WHERE k.object_id = o.object_id AND k.is_system_named = 1) AND NOT EXISTS (SELECT 1 FROM sys.default_constraints d WHERE d.object_id = o.object_id AND d.is_system_named = 1) AND NOT EXISTS (SELECT 1 FROM sys.check_constraints c WHERE c.object_id = o.object_id AND c.is_system_named = 1) AND NOT EXISTS (SELECT 1 FROM sys.foreign_keys f WHERE f.object_id = o.object_id AND f.is_system_named = 1)" $csO $csD
        Comparar "$p Columnas" "SELECT s.name + '.' + t.name, c.name, ty.name, c.max_length, c.precision, c.scale, c.is_nullable, c.is_identity, c.is_computed, ISNULL(c.collation_name, '') FROM sys.columns c JOIN sys.tables t ON t.object_id = c.object_id JOIN sys.schemas s ON s.schema_id = t.schema_id JOIN sys.types ty ON ty.user_type_id = c.user_type_id WHERE t.is_ms_shipped = 0" $csO $csD
        Comparar "$p Indices" "SELECT s.name + '.' + t.name, CASE WHEN i.is_primary_key = 1 THEN 'PK' WHEN i.is_unique_constraint = 1 THEN 'UQ' ELSE i.name END, i.type_desc, i.is_unique, i.is_disabled, ISNULL(i.filter_definition, ''), STUFF((SELECT ',' + c.name + CASE WHEN ic.is_included_column = 1 THEN '(inc)' WHEN ic.is_descending_key = 1 THEN '(desc)' ELSE '' END FROM sys.index_columns ic JOIN sys.columns c ON c.object_id = ic.object_id AND c.column_id = ic.column_id WHERE ic.object_id = i.object_id AND ic.index_id = i.index_id ORDER BY ic.is_included_column, ic.key_ordinal, c.name FOR XML PATH('')), 1, 1, '') FROM sys.indexes i JOIN sys.tables t ON t.object_id = i.object_id JOIN sys.schemas s ON s.schema_id = t.schema_id WHERE t.is_ms_shipped = 0 AND i.type > 0" $csO $csD
        Comparar "$p FKs" "SELECT OBJECT_SCHEMA_NAME(f.parent_object_id) + '.' + OBJECT_NAME(f.parent_object_id), OBJECT_SCHEMA_NAME(f.referenced_object_id) + '.' + OBJECT_NAME(f.referenced_object_id), STUFF((SELECT ',' + pc.name + '=' + rc.name FROM sys.foreign_key_columns fc JOIN sys.columns pc ON pc.object_id = fc.parent_object_id AND pc.column_id = fc.parent_column_id JOIN sys.columns rc ON rc.object_id = fc.referenced_object_id AND rc.column_id = fc.referenced_column_id WHERE fc.constraint_object_id = f.object_id ORDER BY fc.constraint_column_id FOR XML PATH('')), 1, 1, ''), f.is_disabled, f.is_not_trusted FROM sys.foreign_keys f" $csO $csD
        Comparar "$p Usuarios y roles" "SELECT name, type_desc, ISNULL(default_schema_name, ''), CASE WHEN type IN ('S','U','G') AND authentication_type <> 0 THEN CONVERT(varchar(200), sid, 1) ELSE '' END FROM sys.database_principals WHERE principal_id > 4 AND is_fixed_role = 0 AND name NOT IN ('dbo','guest','INFORMATION_SCHEMA','sys','public')" $csO $csD
        Comparar "$p Miembros de roles" "SELECT r.name, m.name FROM sys.database_role_members rm JOIN sys.database_principals r ON r.principal_id = rm.role_principal_id JOIN sys.database_principals m ON m.principal_id = rm.member_principal_id" $csO $csD
        Comparar "$p Permisos" "SELECT p.class_desc, CASE p.class WHEN 0 THEN 'DATABASE' WHEN 1 THEN ISNULL(OBJECT_SCHEMA_NAME(p.major_id) + '.' + OBJECT_NAME(p.major_id), '?') + ISNULL('.' + COL_NAME(p.major_id, NULLIF(p.minor_id, 0)), '') WHEN 3 THEN ISNULL(SCHEMA_NAME(p.major_id), '?') ELSE CAST(p.major_id AS varchar(20)) END, p.permission_name, p.state_desc, USER_NAME(p.grantee_principal_id) FROM sys.database_permissions p WHERE p.major_id >= 0 AND NOT (p.class = 1 AND ISNULL(OBJECTPROPERTY(p.major_id, 'IsMSShipped'), 0) = 1)" $csO $csD
        Comparar "$p Usuarios huerfanos" "SELECT dp.name FROM sys.database_principals dp LEFT JOIN sys.server_principals sp ON sp.sid = dp.sid WHERE dp.type IN ('S','U','G') AND dp.authentication_type IN (1, 3) AND sp.sid IS NULL AND dp.principal_id > 4" $csO $csD
        Comparar "$p Identity (tablas con filas)" "SELECT s.name + '.' + t.name, CONVERT(varchar(60), CAST(ic.last_value AS decimal(38,0))) FROM sys.identity_columns ic JOIN sys.tables t ON t.object_id = ic.object_id JOIN sys.schemas s ON s.schema_id = t.schema_id WHERE t.is_ms_shipped = 0 AND (SELECT SUM(ps.row_count) FROM sys.dm_db_partition_stats ps WHERE ps.object_id = t.object_id AND ps.index_id IN (0, 1)) > 0" $csO $csD
        Comparar "$p Filas por tabla" "SELECT s.name + '.' + t.name, SUM(ps.row_count) FROM sys.tables t JOIN sys.schemas s ON s.schema_id = t.schema_id JOIN sys.dm_db_partition_stats ps ON ps.object_id = t.object_id AND ps.index_id IN (0, 1) WHERE t.is_ms_shipped = 0 GROUP BY s.name, t.name" $csO $csD
        if ($ConteoExacto) {
            $tabs = Sql-Tabla $csO "SELECT QUOTENAME(s.name) + '.' + QUOTENAME(t.name) AS obj FROM sys.tables t JOIN sys.schemas s ON s.schema_id = t.schema_id WHERE t.is_ms_shipped = 0"
            $tareas = New-Object System.Collections.ArrayList
            foreach ($t in $tabs.Rows) { [void]$tareas.Add(@([string]$t.obj, $csO, $csD)) }
            $rc = Invoke-EnParalelo -Bloque $BloqueConteo -Tareas $tareas.ToArray() -Hilos $Paralelo -Titulo "Conteo exacto $db"
            $mal = @($rc | Where-Object { -not $_.Ok })
            foreach ($m in $mal) { [void]$script:Reporte.Add("   CONTEO EXACTO DISTINTO $p : $($m.Etiqueta) $($m.Detalle) $($m.Error)") }
            [void]$script:Resumen.Add([pscustomobject]@{ Chequeo = "$p Conteo exacto"; Diferencias = $mal.Count })
        }
    }

    $archivo = Join-Path $RutaTrabajo "validacion2017_$Marca.txt"
    $cab = New-Object System.Collections.ArrayList
    [void]$cab.Add("VALIDACION 2022 -> 2017  $(Get-Date)"); [void]$cab.Add('')
    foreach ($r in $script:Resumen) { [void]$cab.Add(('{0,-50} {1}' -f $r.Chequeo, $(if ($r.Diferencias -eq 0) { 'OK' } elseif ($r.Diferencias -lt 0) { 'ERROR' } else { "$($r.Diferencias) diferencias" }))) }
    [void]$cab.Add('')
    Set-Content -Path $archivo -Value ($cab + $script:Reporte)
    $malos = @($script:Resumen | Where-Object { $_.Diferencias -ne 0 })
    if ($malos.Count -eq 0) { Escribir 'VALIDACION OK: todo quedo igual en la 2017.' 'Green' }
    else {
        Escribir "Diferencias en: $((@($malos | ForEach-Object { $_.Chequeo })) -join ', ')" 'Red'
        Escribir 'Esperables: logins de cuentas borradas del AD, dueno de la base, jobs que no se pudieron crear. Revisa el reporte.' 'Yellow'
    }
    Escribir "Reporte: $archivo"
}

# ------------------------------------------------------------------------------
# Principal
# ------------------------------------------------------------------------------
$inicioTotal = Get-Date
try {
    Escribir "Migracion 2022 -> 2017 : $Origen -> $Destino (fase: $Fase)" 'Cyan'
    Escribir "Log: $LogFile"
    $Bases = Obtener-Bases
    Escribir "Bases: $($Bases -join ', ')"
    if ($Fase -ne 'Validar' -and -not $SinConfirmar) {
        Write-Host ''
        Write-Host "Se van a CREAR/ESCRIBIR estas bases en $Destino (datos y logs en $RutaDatos y $RutaLog):" -ForegroundColor Yellow
        Write-Host "   $($Bases -join ', ')" -ForegroundColor Yellow
        Write-Host "La instancia $Origen solo se lee." -ForegroundColor Yellow
        $resp = Read-Host 'Escribe SI para continuar'
        if ($resp -ne 'SI') { Escribir 'Cancelado.' 'Yellow'; exit 0 }
    }
    switch ($Fase) {
        'Preparar'  { Fase-Preparar }
        'Esquema'   { Fase-Esquema }
        'Datos'     { Fase-Datos; if (-not $script:DatosOk) { throw 'Hay tablas incompletas. Vuelve a ejecutar -Fase Datos.' } }
        'Finalizar' { Fase-Finalizar }
        'Jobs'      { Fase-Jobs }
        'Validar'   { Fase-Validar }
        'Completar' { Fase-Completar; if (-not $script:DatosOk) { throw 'Quedan rangos sin completar. Vuelve a ejecutar -Fase Completar.' } }
        'Todo' {
            Fase-Preparar
            Fase-Esquema
            Fase-Datos
            if (-not $script:DatosOk) { throw 'Hay tablas incompletas. Ejecuta -Fase Datos otra vez y luego -Fase Finalizar, -Fase Jobs y -Fase Validar.' }
            Fase-Finalizar
            Fase-Jobs
            Fase-Validar
        }
    }
    Escribir ("Terminado. Tiempo total: {0:N1} horas" -f ((Get-Date) - $inicioTotal).TotalHours) 'Cyan'
}
catch {
    Escribir "SE DETUVO: $($_.Exception.Message)" 'Red'
    Escribir "Revisa el log: $LogFile" 'Red'
    exit 1
}
