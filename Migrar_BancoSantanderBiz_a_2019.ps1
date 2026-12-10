<#
================================================================================
 Migrar_BancoSantanderBiz_a_2019.ps1

 Copia la base BancoSantanderBiz de SQL Server 2022 (BSNCP52DB) a
 SQL Server 2019 (BSNCP52DB\MSSQLSERVER19): esquema, datos, logins, usuarios,
 roles, permisos, valores identity, secuencias y opciones de la base.
 Al final compara origen y destino y deja un reporte.

 LA BASE DE ORIGEN (2022) SOLO SE LEE. EL SCRIPT NUNCA LA MODIFICA.
 Los datos pasan directo de una instancia a la otra (SqlBulkCopy), sin
 archivos intermedios, asi que solo se necesita espacio para la base nueva.

 ------------------------------------------------------------------------------
 ANTES DE EMPEZAR
 ------------------------------------------------------------------------------
 1. Deten el sitio de Bizagi en IIS y el servicio Bizagi Scheduler.

 2. (Recomendado) Pon la base 2022 en solo lectura para que nada cambie
    durante la copia. Se revierte con SET READ_WRITE:
      ALTER DATABASE BancoSantanderBiz SET READ_ONLY WITH ROLLBACK IMMEDIATE;

 3. Genera el script del esquema en SSMS, conectado a la instancia 2022:
      Clic derecho en BancoSantanderBiz > Tasks > Generate Scripts
      - Choose Objects: "Script entire database and all database objects"
      - Set Scripting Options: Save as script file, One script file,
        Save as: Unicode text, ruta: D:\Migracion\01_esquema.sql
      - Boton Advanced:
          Script for Server Version ........ SQL Server 2019
          Types of data to script .......... Schema only
          Script Indexes ................... True
          Script Triggers .................. True
          Script Full-Text Indexes ......... True
          Script Object-Level Permissions .. True
          Script Extended Properties ....... True
          Script Logins .................... False
          Script USE DATABASE .............. True

 4. Abre PowerShell COMO ADMINISTRADOR en el servidor BSNCP52DB, con un
    usuario que sea sysadmin en las dos instancias, y ejecuta:

      powershell -ExecutionPolicy Bypass -File .\Migrar_BancoSantanderBiz_a_2019.ps1 -Fase Todo

    No cierres la sesion de Windows mientras corre (desconectar el RDP
    sin cerrar sesion si esta bien).

 ------------------------------------------------------------------------------
 FASES (con -Fase Todo se ejecutan todas en este orden)
 ------------------------------------------------------------------------------
   Preparar   Revisa versiones y espacio, crea la base vacia en 2019 y copia
              los logins que usa la base
   Esquema    Ejecuta 01_esquema.sql en la base nueva
   Datos      Copia los datos tabla por tabla, varias en paralelo.
              Se puede repetir: salta las tablas que ya quedaron completas
   Finalizar  Reconstruye indices, reactiva FKs y checks, ajusta identity,
              secuencias, triggers y opciones de la base
   Validar    Compara origen y destino y genera el reporte de validacion

 Si una fase falla, corrige el problema y ejecuta desde esa fase con
 -Fase <nombre>, y despues las que siguen.

 Logs y reportes quedan en D:\Migracion.
================================================================================
#>

[CmdletBinding()]
param(
    [ValidateSet('Preparar','Esquema','Datos','Finalizar','Validar','Todo')]
    [string]$Fase = 'Todo',
    [string]$Origen = 'BSNCP52DB',
    [string]$Destino = 'BSNCP52DB\MSSQLSERVER19',
    [string]$BaseDatos = 'BancoSantanderBiz',
    [string]$RutaDatos = 'D:\SQL2019\Data',
    [string]$RutaLog = 'D:\SQL2019\Log',
    [string]$RutaTrabajo = 'D:\Migracion',
    [string]$ArchivoEsquema = 'D:\Migracion\01_esquema.sql',
    [int]$TamanoLogMB = 10240,
    [int]$Paralelo = 4,
    [int]$BatchSize = 50000,
    [switch]$ConteoExacto,
    [switch]$SinConfirmar
)

$ErrorActionPreference = 'Stop'

$null = New-Item -ItemType Directory -Force -Path $RutaTrabajo
$Marca = Get-Date -Format 'yyyyMMdd_HHmmss'
$LogFile = Join-Path $RutaTrabajo "migracion_$Marca.log"
$script:DatosOk = $false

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
    "Server=$Servidor;Database=$Base;Integrated Security=SSPI;Application Name=MigracionBizagi2019;Connect Timeout=30;Pooling=false"
}

$csOrigenMaster  = Cs $Origen 'master'
$csOrigen        = Cs $Origen $BaseDatos
$csDestinoMaster = Cs $Destino 'master'
$csDestino       = Cs $Destino $BaseDatos

function Sql-Tabla([string]$Cadena, [string]$Sql) {
    $cn = New-Object System.Data.SqlClient.SqlConnection $Cadena
    try {
        $cn.Open()
        $cmd = $cn.CreateCommand()
        $cmd.CommandText = $Sql
        $cmd.CommandTimeout = 0
        $da = New-Object System.Data.SqlClient.SqlDataAdapter $cmd
        $dt = New-Object System.Data.DataTable
        [void]$da.Fill($dt)
        return ,$dt
    }
    finally { $cn.Dispose() }
}

function Sql-Ejecutar([string]$Cadena, [string]$Sql) {
    $cn = New-Object System.Data.SqlClient.SqlConnection $Cadena
    try {
        $cn.Open()
        $cmd = $cn.CreateCommand()
        $cmd.CommandText = $Sql
        $cmd.CommandTimeout = 0
        [void]$cmd.ExecuteNonQuery()
    }
    finally { $cn.Dispose() }
}

function Sql-Valor([string]$Cadena, [string]$Sql) {
    $cn = New-Object System.Data.SqlClient.SqlConnection $Cadena
    try {
        $cn.Open()
        $cmd = $cn.CreateCommand()
        $cmd.CommandText = $Sql
        $cmd.CommandTimeout = 0
        $v = $cmd.ExecuteScalar()
        if ($v -is [DBNull]) { return $null }
        return $v
    }
    finally { $cn.Dispose() }
}

# Ejecuta varias sentencias en lotes; si un lote falla, las repite una por una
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

function Nz($Valor) { if ($Valor -is [DBNull]) { return $null } return $Valor }
function Q([string]$Nombre) { '[' + $Nombre.Replace(']', ']]') + ']' }
function Lit([string]$Texto) { "N'" + $Texto.Replace("'", "''") + "'" }
function Hex([byte[]]$Bytes) { '0x' + (($Bytes | ForEach-Object { $_.ToString('X2') }) -join '') }
function OnOff($Valor) { if ($Valor) { 'ON' } else { 'OFF' } }

# Ejecuta un bloque en paralelo. Cada tarea es un arreglo de argumentos.
# El bloque debe devolver un objeto con Etiqueta, Ok, Error y (opcional) Detalle.
function Invoke-EnParalelo {
    param([scriptblock]$Bloque, [object[]]$Tareas, [int]$Hilos, [string]$Titulo)
    $resultados = New-Object System.Collections.ArrayList
    if ($null -eq $Tareas -or $Tareas.Count -eq 0) { return ,$resultados }

    $pool = [runspacefactory]::CreateRunspacePool(1, $Hilos)
    $pool.Open()
    $enCurso = New-Object System.Collections.ArrayList
    $siguiente = 0
    $total = $Tareas.Count
    $hechas = 0
    $ultimoAviso = Get-Date
    while ($enCurso.Count -gt 0 -or $siguiente -lt $total) {
        # Mantener en cola solo unas pocas tareas a la vez (en orden: las mas grandes primero)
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
            try {
                $salida = $t.PS.EndInvoke($t.H)
                $res = $salida | Select-Object -Last 1
                if ($null -eq $res) { $res = [pscustomobject]@{ Etiqueta = '?'; Ok = $false; Error = 'La tarea no devolvio resultado'; Detalle = '' } }
            }
            catch { $res = [pscustomobject]@{ Etiqueta = '?'; Ok = $false; Error = $_.Exception.Message; Detalle = '' } }
            $t.PS.Dispose()
            [void]$enCurso.Remove($t)
            $hechas++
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
    $pool.Close()
    $pool.Dispose()
    return ,$resultados
}

# Bloque que ejecuta una sentencia SQL (reintenta si hay deadlock)
$BloqueSql = {
    param($Cadena, $Sql, $Etiqueta)
    $r = [ordered]@{ Etiqueta = $Etiqueta; Ok = $false; Error = $null; Detalle = '' }
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    for ($intento = 1; $intento -le 3; $intento++) {
        $cn = New-Object System.Data.SqlClient.SqlConnection $Cadena
        try {
            $cn.Open()
            $cmd = $cn.CreateCommand()
            $cmd.CommandText = $Sql
            $cmd.CommandTimeout = 0
            [void]$cmd.ExecuteNonQuery()
            $r.Ok = $true
            $r.Error = $null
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

# Bloque que copia una tabla del origen al destino con SqlBulkCopy
$BloqueCopia = {
    param($Item, $CadenaOrigen, $CadenaDestino, $Lote)
    $r = [ordered]@{ Etiqueta = "$($Item.Esquema).$($Item.Tabla)"; Ok = $false; Error = $null; Detalle = '' }
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $src = $null; $dst = $null; $lector = $null; $bc = $null
    try {
        $obj = '[' + $Item.Esquema.Replace(']', ']]') + '].[' + $Item.Tabla.Replace(']', ']]') + ']'
        $columnas = ($Item.Columnas | ForEach-Object { '[' + $_.Replace(']', ']]') + ']' }) -join ', '

        $dst = New-Object System.Data.SqlClient.SqlConnection $CadenaDestino
        $dst.Open()
        if ($Item.LimpiarDestino) {
            $c = $dst.CreateCommand()
            $c.CommandTimeout = 0
            try { $c.CommandText = "TRUNCATE TABLE $obj"; [void]$c.ExecuteNonQuery() }
            catch { $c.CommandText = "DELETE FROM $obj"; [void]$c.ExecuteNonQuery() }
        }

        $src = New-Object System.Data.SqlClient.SqlConnection $CadenaOrigen
        $src.Open()
        $cmd = $src.CreateCommand()
        $cmd.CommandTimeout = 0
        $cmd.CommandText = "SELECT $columnas FROM $obj"
        $lector = $cmd.ExecuteReader([System.Data.CommandBehavior]::SequentialAccess)

        $opciones = [System.Data.SqlClient.SqlBulkCopyOptions]::KeepIdentity -bor
                    [System.Data.SqlClient.SqlBulkCopyOptions]::KeepNulls -bor
                    [System.Data.SqlClient.SqlBulkCopyOptions]::TableLock -bor
                    [System.Data.SqlClient.SqlBulkCopyOptions]::UseInternalTransaction
        $bc = [System.Data.SqlClient.SqlBulkCopy]::new($CadenaDestino, $opciones)
        $bc.DestinationTableName = $obj
        $bc.BatchSize = $Lote
        $bc.BulkCopyTimeout = 0
        $bc.EnableStreaming = $true
        foreach ($col in $Item.Columnas) { [void]$bc.ColumnMappings.Add($col, $col) }
        $bc.WriteToServer($lector)
        $lector.Close()

        $c2 = $dst.CreateCommand()
        $c2.CommandTimeout = 0
        $c2.CommandText = "SELECT ISNULL(SUM(row_count), 0) FROM sys.dm_db_partition_stats WHERE object_id = OBJECT_ID(N'" + $obj.Replace("'", "''") + "') AND index_id IN (0, 1)"
        $filasDestino = [int64]$c2.ExecuteScalar()

        $r.Detalle = '{0:N0} filas, {1:N0} MB, {2:N0} s' -f $filasDestino, $Item.MB, $sw.Elapsed.TotalSeconds
        if ($filasDestino -eq $Item.FilasOrigen) { $r.Ok = $true }
        else { $r.Error = "el destino tiene $filasDestino filas y el origen tenia $($Item.FilasOrigen)" }
    }
    catch { $r.Error = $_.Exception.Message }
    finally {
        if ($bc) { $bc.Close() }
        if ($lector) { $lector.Dispose() }
        if ($src) { $src.Dispose() }
        if ($dst) { $dst.Dispose() }
    }
    [pscustomobject]$r
}

# Bloque que cuenta filas exactas en origen y destino de una tabla
$BloqueConteo = {
    param($Objeto, $CadenaOrigen, $CadenaDestino)
    $r = [ordered]@{ Etiqueta = $Objeto; Ok = $false; Error = $null; Detalle = '' }
    try {
        $n = @()
        foreach ($cad in @($CadenaOrigen, $CadenaDestino)) {
            $cn = New-Object System.Data.SqlClient.SqlConnection $cad
            try {
                $cn.Open()
                $cmd = $cn.CreateCommand()
                $cmd.CommandTimeout = 0
                $cmd.CommandText = "SELECT COUNT_BIG(*) FROM $Objeto"
                $n += [int64]$cmd.ExecuteScalar()
            }
            finally { $cn.Dispose() }
        }
        $r.Detalle = 'origen {0:N0} / destino {1:N0}' -f $n[0], $n[1]
        if ($n[0] -eq $n[1]) { $r.Ok = $true } else { $r.Error = 'cantidad de filas distinta' }
    }
    catch { $r.Error = $_.Exception.Message }
    [pscustomobject]$r
}

# ------------------------------------------------------------------------------
# Revisiones de seguridad: nunca escribir en el origen
# ------------------------------------------------------------------------------
function Verificar-Instancias {
    Titulo 'Verificando instancias'
    try { $vO = [int](Sql-Valor $csOrigenMaster "SELECT CAST(SERVERPROPERTY('ProductMajorVersion') AS int)") }
    catch { throw "No me pude conectar al origen $Origen. Detalle: $($_.Exception.Message)" }
    try { $vD = [int](Sql-Valor $csDestinoMaster "SELECT CAST(SERVERPROPERTY('ProductMajorVersion') AS int)") }
    catch { throw "No me pude conectar al destino $Destino. Revisa que el servicio de la instancia y el servicio SQL Server Browser esten iniciados. Detalle: $($_.Exception.Message)" }
    $nO = Sql-Valor $csOrigenMaster "SELECT CAST(SERVERPROPERTY('ServerName') AS nvarchar(256))"
    $nD = Sql-Valor $csDestinoMaster "SELECT CAST(SERVERPROPERTY('ServerName') AS nvarchar(256))"
    Escribir "Origen : $nO (SQL Server version $vO)"
    Escribir "Destino: $nD (SQL Server version $vD)"
    if ($nO -eq $nD) { throw 'El origen y el destino son la misma instancia. Se detiene por seguridad.' }
    if ($vD -ne 15) { throw "El destino no es SQL Server 2019 (version $vD). Se detiene por seguridad." }
    if ($vO -le $vD) { throw "El origen (version $vO) no es mas nuevo que el destino (version $vD). Revisa los parametros -Origen y -Destino." }
}

function Existe-BaseDestino {
    [int](Sql-Valor $csDestinoMaster "SELECT COUNT(*) FROM sys.databases WHERE name = $(Lit $BaseDatos)") -gt 0
}

# ------------------------------------------------------------------------------
# FASE 1: PREPARAR
# ------------------------------------------------------------------------------
function Fase-Preparar {
    Verificar-Instancias
    Titulo 'FASE PREPARAR: revisiones, base vacia y logins'

    $servidorFisico = $Origen.Split('\')[0].Split('.')[0]
    if ($env:COMPUTERNAME -ne $servidorFisico) {
        Escribir "AVISO: este script deberia ejecutarse en el servidor $servidorFisico. Las revisiones de disco usan las unidades de este equipo ($env:COMPUTERNAME)." 'Yellow'
    }

    $info = Sql-Tabla $csOrigenMaster "SELECT collation_name, compatibility_level, recovery_model_desc, is_read_only, state_desc FROM sys.databases WHERE name = $(Lit $BaseDatos)"
    if ($info.Rows.Count -eq 0) { throw "No existe la base $BaseDatos en el origen." }
    $o = $info.Rows[0]
    if ($o.state_desc -ne 'ONLINE') { throw "La base origen esta en estado $($o.state_desc). Debe estar ONLINE." }
    $collation = $o.collation_name
    $compat = [int]$o.compatibility_level
    Escribir "Base origen: collation $collation, compatibilidad $compat, recovery $($o.recovery_model_desc), solo lectura: $($o.is_read_only)"
    if (-not $o.is_read_only) {
        Escribir 'AVISO: la base origen NO esta en solo lectura. Si algo escribe en ella durante la copia, los datos pueden quedar distintos.' 'Yellow'
    }

    $ses = Sql-Tabla $csOrigenMaster "SELECT session_id, login_name, host_name, program_name FROM sys.dm_exec_sessions WHERE database_id = DB_ID($(Lit $BaseDatos)) AND session_id <> @@SPID AND is_user_process = 1"
    if ($ses.Rows.Count -gt 0) {
        Escribir "AVISO: hay $($ses.Rows.Count) sesiones conectadas a la base origen:" 'Yellow'
        foreach ($s in $ses.Rows) { Escribir "   SPID $($s.session_id)  $($s.login_name)  $($s.host_name)  $($s.program_name)" 'Yellow' }
    }

    if (Existe-BaseDestino) {
        throw "La base $BaseDatos ya existe en $Destino. Si es de un intento anterior y quieres empezar de cero, borrala a mano en la instancia 2019 y vuelve a ejecutar. Si ya pasaste esta fase, sigue con -Fase Esquema."
    }

    # Archivos de la base origen y espacio usado
    $archivos = Sql-Tabla $csOrigen @"
SELECT df.file_id, df.name AS logico, df.type_desc AS tipo, ISNULL(fg.name, '') AS grupo,
       ISNULL(CAST(fg.is_default AS int), 0) AS grupo_default,
       CAST(FILEPROPERTY(df.name, 'SpaceUsed') AS bigint) * 8 / 1024 AS usado_mb,
       CAST(df.size AS bigint) * 8 / 1024 AS tamano_mb
FROM sys.database_files df
LEFT JOIN sys.filegroups fg ON fg.data_space_id = df.data_space_id
ORDER BY df.file_id
"@
    $raros = @($archivos.Rows | Where-Object { $_.tipo -ne 'ROWS' -and $_.tipo -ne 'LOG' })
    if ($raros.Count -gt 0) {
        throw "La base tiene archivos de tipo $((@($raros | ForEach-Object { $_.tipo }) | Select-Object -Unique) -join ', '). Este script solo maneja archivos de datos y de log normales."
    }

    $usadoTotal = 0
    foreach ($a in $archivos.Rows) {
        if ($a.tipo -eq 'ROWS') { $usadoTotal += [int64]$a.usado_mb }
        Escribir ("Archivo origen {0,-30} {1,-5} grupo {2,-12} tamano {3,10:N0} MB  usado {4,10:N0} MB" -f $a.logico, $a.tipo, $a.grupo, $a.tamano_mb, $a.usado_mb)
    }
    Escribir ("Datos usados en total: {0:N0} MB" -f $usadoTotal)

    # Espacio libre
    $uDatos = (Split-Path $RutaDatos -Qualifier).ToUpper()
    $uLog = (Split-Path $RutaLog -Qualifier).ToUpper()
    $nLogs = @($archivos.Rows | Where-Object { $_.tipo -eq 'LOG' }).Count
    $logTotal = $TamanoLogMB + [math]::Max(0, $nLogs - 1) * 1024
    $libreDatos = [int64]((New-Object System.IO.DriveInfo $uDatos).AvailableFreeSpace / 1MB)
    $libreLog = [int64]((New-Object System.IO.DriveInfo $uLog).AvailableFreeSpace / 1MB)
    $minimoDatos = $usadoTotal + 1024
    if ($uDatos -eq $uLog) {
        Escribir ("Unidad {0}: necesario minimo {1:N0} MB (datos + log), libre {2:N0} MB" -f $uDatos, ($minimoDatos + $logTotal), $libreDatos)
        if ($minimoDatos + $logTotal -gt $libreDatos) { throw "No hay espacio suficiente en $uDatos. Amplia el disco, usa otra ruta con -RutaDatos / -RutaLog o baja el log con -TamanoLogMB 4096." }
        $disponibleDatos = $libreDatos - $logTotal - 1024
    }
    else {
        Escribir ("Unidad {0}: necesario minimo {1:N0} MB para datos, libre {2:N0} MB" -f $uDatos, $minimoDatos, $libreDatos)
        Escribir ("Unidad {0}: necesario {1:N0} MB para log, libre {2:N0} MB" -f $uLog, $logTotal, $libreLog)
        if ($minimoDatos -gt $libreDatos) { throw "No hay espacio suficiente en $uDatos para los datos." }
        if ($logTotal -gt $libreLog) { throw "No hay espacio suficiente en $uLog para el log." }
        $disponibleDatos = $libreDatos - 1024
    }
    # Tamano inicial: usado + 5 %, sin pasarse del espacio disponible
    $factor = 1.05
    if ($usadoTotal * $factor -gt $disponibleDatos) { $factor = 1.0 }

    # tempdb del destino
    try {
        $tdb = Sql-Valor $csDestinoMaster "SELECT TOP 1 physical_name FROM sys.master_files WHERE database_id = 2 AND type = 0"
        $uT = (Split-Path $tdb -Qualifier).ToUpper()
        $libreT = [int64]((New-Object System.IO.DriveInfo $uT).AvailableFreeSpace / 1MB)
        Escribir ("tempdb del destino esta en {0} con {1:N0} MB libres" -f $uT, $libreT)
        if ($libreT -lt 10240) { Escribir 'AVISO: tempdb tiene menos de 10 GB libres. La reconstruccion de indices grandes podria fallar.' 'Yellow' }
    }
    catch { Escribir "No pude revisar tempdb: $($_.Exception.Message)" 'Yellow' }

    # Inicializacion instantanea de archivos
    try {
        $ifi = Sql-Valor $csDestinoMaster "SELECT TOP 1 instant_file_initialization_enabled FROM sys.dm_server_services WHERE servicename LIKE N'SQL Server (%'"
        if ($ifi -ne 'Y') { Escribir 'AVISO: la inicializacion instantanea de archivos esta desactivada en el destino. Crear el archivo de datos puede tardar varios minutos.' 'Yellow' }
    }
    catch { }

    # Carpetas y permisos para la cuenta del servicio SQL 2019
    $null = New-Item -ItemType Directory -Force -Path $RutaDatos
    $null = New-Item -ItemType Directory -Force -Path $RutaLog
    $cuenta = Sql-Valor $csDestinoMaster "SELECT TOP 1 service_account FROM sys.dm_server_services WHERE servicename LIKE N'SQL Server (%'"
    if ($cuenta) {
        foreach ($ruta in @($RutaDatos, $RutaLog) | Select-Object -Unique) {
            & icacls.exe $ruta /grant "$($cuenta):(OI)(CI)F" | Out-Null
            if ($LASTEXITCODE -ne 0) { Escribir "AVISO: no pude dar permisos a $cuenta sobre $ruta. Si falla la creacion de la base, dale control total a mano." 'Yellow' }
            else { Escribir "Permisos de control total para $cuenta en $ruta" }
        }
    }

    # CLR
    $asm = [int](Sql-Valor $csOrigen 'SELECT COUNT(*) FROM sys.assemblies WHERE is_user_defined = 1')
    if ($asm -gt 0) {
        Sql-Ejecutar $csDestinoMaster "EXEC sp_configure 'show advanced options', 1; RECONFIGURE; EXEC sp_configure 'clr enabled', 1; RECONFIGURE;"
        Escribir "La base tiene $asm ensamblados CLR: se activo 'clr enabled' en el destino."
        try {
            $ta = Sql-Tabla $csOrigenMaster 'SELECT hash, description FROM sys.trusted_assemblies'
            foreach ($t in $ta.Rows) {
                $h = Hex $t.hash
                if ([int](Sql-Valor $csDestinoMaster "SELECT COUNT(*) FROM sys.trusted_assemblies WHERE hash = $h") -eq 0) {
                    Sql-Ejecutar $csDestinoMaster ("EXEC sys.sp_add_trusted_assembly @hash = {0}, @description = {1}" -f $h, (Lit ([string](Nz $t.description))))
                    Escribir "Ensamblado de confianza copiado: $([string](Nz $t.description))"
                }
            }
        }
        catch { Escribir "AVISO copiando ensamblados de confianza: $($_.Exception.Message)" 'Yellow' }
    }

    # CREATE DATABASE con los mismos nombres logicos y filegroups
    $grupos = [ordered]@{}
    $specLog = New-Object System.Collections.ArrayList
    $grupoDefault = 'PRIMARY'
    $primerDatos = $true
    foreach ($a in $archivos.Rows) {
        $logico = [string]$a.logico
        $seguro = $logico -replace '[^\w\-]', '_'
        if ($a.tipo -eq 'ROWS') {
            $ext = if ($primerDatos) { 'mdf' } else { 'ndf' }
            $primerDatos = $false
            $mb = [int64][math]::Ceiling([double]$a.usado_mb * $factor)
            if ($mb -lt 512) { $mb = 512 }
            $fisico = Join-Path $RutaDatos ('{0}_{1}.{2}' -f $BaseDatos, $seguro, $ext)
            $spec = '(NAME = {0}, FILENAME = {1}, SIZE = {2}MB, FILEGROWTH = 1024MB)' -f (Lit $logico), (Lit $fisico), $mb
            $g = [string]$a.grupo
            if (-not $grupos.Contains($g)) { $grupos[$g] = New-Object System.Collections.ArrayList }
            [void]$grupos[$g].Add($spec)
            if ([int]$a.grupo_default -eq 1) { $grupoDefault = $g }
        }
        else {
            $mb = if ($specLog.Count -eq 0) { $TamanoLogMB } else { 1024 }
            $fisico = Join-Path $RutaLog ('{0}_{1}.ldf' -f $BaseDatos, $seguro)
            [void]$specLog.Add(('(NAME = {0}, FILENAME = {1}, SIZE = {2}MB, FILEGROWTH = 2048MB)' -f (Lit $logico), (Lit $fisico), $mb))
        }
    }
    $partes = New-Object System.Collections.ArrayList
    [void]$partes.Add('ON PRIMARY ' + ($grupos['PRIMARY'] -join ', '))
    foreach ($g in $grupos.Keys) {
        if ($g -ne 'PRIMARY') { [void]$partes.Add("FILEGROUP $(Q $g) " + ($grupos[$g] -join ', ')) }
    }
    $sqlCrear = "CREATE DATABASE $(Q $BaseDatos) " + ($partes -join ', ') + ' LOG ON ' + ($specLog -join ', ') + " COLLATE $collation"
    Add-Content -Path $LogFile -Value $sqlCrear
    Escribir 'Creando la base vacia en el destino (puede tardar si no hay inicializacion instantanea)...'
    Sql-Ejecutar $csDestinoMaster $sqlCrear
    if ($grupoDefault -ne 'PRIMARY') {
        Sql-Ejecutar $csDestinoMaster "ALTER DATABASE $(Q $BaseDatos) MODIFY FILEGROUP $(Q $grupoDefault) DEFAULT"
    }
    $compatDestino = [math]::Min($compat, 150)
    if ($compatDestino -ne $compat) { Escribir "AVISO: la compatibilidad $compat no existe en SQL 2019; se usa 150." 'Yellow' }
    Sql-Ejecutar $csDestinoMaster "ALTER DATABASE $(Q $BaseDatos) SET RECOVERY SIMPLE; ALTER DATABASE $(Q $BaseDatos) SET COMPATIBILITY_LEVEL = $compatDestino;"
    # Dueno temporal sa, para que el script del esquema pueda crear el usuario de quien ejecuta
    # (el dueno real del origen se pone en la fase Finalizar)
    $sa = Sql-Valor $csDestinoMaster 'SELECT SUSER_SNAME(0x01)'
    try { Sql-Ejecutar $csDestinoMaster "ALTER AUTHORIZATION ON DATABASE::$(Q $BaseDatos) TO $(Q $sa)" }
    catch { Escribir "AVISO: no pude poner $sa como dueno temporal: $($_.Exception.Message)" 'Yellow' }
    Escribir "Base $BaseDatos creada en $Destino (recovery SIMPLE durante la carga, compatibilidad $compatDestino)." 'Green'

    Copiar-Logins
    Listar-Pendientes
}

function Copiar-Logins {
    Titulo 'Copiando logins usados por la base (con el mismo SID y password)'
    $bd = Q $BaseDatos
    $logins = Sql-Tabla $csOrigenMaster @"
SELECT sp.name, sp.type, sp.sid, sp.default_database_name, sp.default_language_name, sp.is_disabled,
       CAST(LOGINPROPERTY(sp.name, 'PasswordHash') AS varbinary(256)) AS hash,
       ISNULL(sl.is_policy_checked, 0) AS politica, ISNULL(sl.is_expiration_checked, 0) AS expiracion
FROM sys.server_principals sp
LEFT JOIN sys.sql_logins sl ON sl.principal_id = sp.principal_id
WHERE sp.type IN ('S', 'U', 'G')
  AND sp.name NOT LIKE N'##%' AND sp.name NOT LIKE N'NT SERVICE\%' AND sp.name NOT LIKE N'NT AUTHORITY\%' AND sp.name <> N'sa'
  AND (sp.sid IN (SELECT sid FROM $bd.sys.database_principals WHERE sid IS NOT NULL)
       OR sp.sid = (SELECT owner_sid FROM sys.databases WHERE name = $(Lit $BaseDatos)))
"@
    $copiados = New-Object System.Collections.ArrayList
    foreach ($l in $logins.Rows) {
        $nombre = [string]$l.name
        $sidOrigen = Hex $l.sid
        $sidDestino = Sql-Valor $csDestinoMaster "SELECT CONVERT(varchar(200), sid, 1) FROM sys.server_principals WHERE name = $(Lit $nombre)"
        if ($sidDestino) {
            if ($sidDestino -ne $sidOrigen) { Escribir "AVISO: el login $nombre ya existe en el destino con otro SID. Su usuario en la base puede quedar huerfano." 'Yellow' }
            else { Escribir "Login $nombre ya existe en el destino (mismo SID)." }
            [void]$copiados.Add($nombre)
            continue
        }
        $defDb = [string](Nz $l.default_database_name)
        if ($defDb -ne $BaseDatos) { $defDb = 'master' }
        $idioma = [string](Nz $l.default_language_name)
        if (-not $idioma) { $idioma = 'us_english' }
        try {
            if ($l.type -eq 'S') {
                if ($l.hash -is [DBNull]) { Escribir "AVISO: no pude leer el password del login $nombre. Crealo a mano." 'Yellow'; continue }
                $pol = OnOff ([bool]$l.politica)
                $exp = OnOff ([bool]$l.politica -and [bool]$l.expiracion)
                $sql = "CREATE LOGIN $(Q $nombre) WITH PASSWORD = $(Hex $l.hash) HASHED, SID = $sidOrigen, DEFAULT_DATABASE = $(Q $defDb), DEFAULT_LANGUAGE = $(Q $idioma), CHECK_POLICY = $pol, CHECK_EXPIRATION = $exp"
            }
            else {
                $sql = "CREATE LOGIN $(Q $nombre) FROM WINDOWS WITH DEFAULT_DATABASE = $(Q $defDb), DEFAULT_LANGUAGE = $(Q $idioma)"
            }
            Sql-Ejecutar $csDestinoMaster $sql
            if ([bool]$l.is_disabled) { Sql-Ejecutar $csDestinoMaster "ALTER LOGIN $(Q $nombre) DISABLE" }
            Escribir "Login creado: $nombre" 'Green'
            [void]$copiados.Add($nombre)
        }
        catch { Escribir "ERROR creando el login $nombre : $($_.Exception.Message)" 'Red' }
    }

    $roles = Sql-Tabla $csOrigenMaster @"
SELECT r.name AS rol, m.name AS miembro
FROM sys.server_role_members rm
JOIN sys.server_principals r ON r.principal_id = rm.role_principal_id
JOIN sys.server_principals m ON m.principal_id = rm.member_principal_id
"@
    foreach ($r in $roles.Rows) {
        if ($copiados -notcontains $r.miembro) { continue }
        try {
            Sql-Ejecutar $csDestinoMaster "ALTER SERVER ROLE $(Q $r.rol) ADD MEMBER $(Q $r.miembro)"
            Escribir "   $($r.miembro) agregado al rol de servidor $($r.rol)"
        }
        catch { Escribir "AVISO rol de servidor $($r.rol) para $($r.miembro): $($_.Exception.Message)" 'Yellow' }
    }

    $permisos = Sql-Tabla $csOrigenMaster @"
SELECT p.state_desc, p.permission_name, sp.name
FROM sys.server_permissions p
JOIN sys.server_principals sp ON sp.principal_id = p.grantee_principal_id
WHERE p.class = 100 AND NOT (p.type = 'COSQ' AND p.state IN ('G', 'W'))
"@
    foreach ($p in $permisos.Rows) {
        if ($copiados -notcontains $p.name) { continue }
        $estado = [string]$p.state_desc
        $extra = ''
        if ($estado -eq 'GRANT_WITH_GRANT_OPTION') { $estado = 'GRANT'; $extra = ' WITH GRANT OPTION' }
        try {
            Sql-Ejecutar $csDestinoMaster "$estado $($p.permission_name) TO $(Q $p.name)$extra"
            Escribir "   $estado $($p.permission_name) a $($p.name)"
        }
        catch { Escribir "AVISO permiso de servidor $($p.permission_name) para $($p.name): $($_.Exception.Message)" 'Yellow' }
    }
    Escribir "Logins listos: $($copiados.Count)" 'Green'
}

function Listar-Pendientes {
    $archivo = Join-Path $RutaTrabajo 'pendientes_manuales.txt'
    $lineas = New-Object System.Collections.ArrayList
    [void]$lineas.Add("PENDIENTES MANUALES - generado $(Get-Date)")
    [void]$lineas.Add('')
    $jobs = Sql-Tabla $csOrigenMaster @"
SELECT DISTINCT j.name, j.enabled
FROM msdb.dbo.sysjobs j
JOIN msdb.dbo.sysjobsteps s ON s.job_id = j.job_id
WHERE s.database_name = $(Lit $BaseDatos) OR s.command LIKE $(Lit ('%' + $BaseDatos + '%'))
ORDER BY j.name
"@
    [void]$lineas.Add("JOBS DEL SQL SERVER AGENT QUE USAN $BaseDatos ($($jobs.Rows.Count)):")
    [void]$lineas.Add('  En SSMS (instancia 2022): SQL Server Agent > Jobs > F7, selecciona estos jobs,')
    [void]$lineas.Add('  clic derecho > Script Job as > CREATE To > New Query Editor Window,')
    [void]$lineas.Add("  cambia la conexion a $Destino y ejecuta. Despues DESACTIVA estos jobs en la 2022.")
    foreach ($j in $jobs.Rows) { [void]$lineas.Add("   - $($j.name)  (activo: $($j.enabled))") }
    [void]$lineas.Add('')
    $ls = Sql-Tabla $csOrigenMaster 'SELECT name, product, data_source FROM sys.servers WHERE is_linked = 1'
    [void]$lineas.Add("LINKED SERVERS EN LA 2022 ($($ls.Rows.Count)) - revisa si Bizagi o sus procedimientos los usan:")
    foreach ($s in $ls.Rows) { [void]$lineas.Add("   - $($s.name)  ($($s.product) / $($s.data_source))") }
    [void]$lineas.Add('')
    [void]$lineas.Add('BIZAGI:')
    [void]$lineas.Add("  Cambia la conexion del motor de Bizagi (Management Console / web.config del sitio y del Scheduler) a $Destino")
    [void]$lineas.Add('')
    [void]$lineas.Add('BACKUP:')
    [void]$lineas.Add("  Al terminar, haz un BACKUP FULL de $BaseDatos en $Destino (WITH CHECKSUM, COMPRESSION).")
    Set-Content -Path $archivo -Value $lineas
    Escribir "Lista de pendientes manuales (jobs, linked servers, Bizagi) guardada en $archivo" 'Yellow'
    foreach ($j in $jobs.Rows) { Escribir "   Job a migrar a mano: $($j.name)" 'Yellow' }
}

# ------------------------------------------------------------------------------
# FASE 2: ESQUEMA
# ------------------------------------------------------------------------------
function Fase-Esquema {
    Verificar-Instancias
    Titulo 'FASE ESQUEMA: tablas, vistas, procedimientos, usuarios y permisos'
    if (-not (Test-Path $ArchivoEsquema)) { throw "No encuentro $ArchivoEsquema. Generalo primero en SSMS (instrucciones al inicio del script)." }
    if (-not (Existe-BaseDestino)) { throw 'La base no existe en el destino. Ejecuta primero -Fase Preparar.' }
    $n = [int](Sql-Valor $csDestino 'SELECT COUNT(*) FROM sys.tables WHERE is_ms_shipped = 0')
    if ($n -gt 0) { throw "La base destino ya tiene $n tablas: parece que el esquema ya se ejecuto. Si quieres repetirlo, borra la base en la 2019 y empieza desde -Fase Preparar. Si no, sigue con -Fase Datos." }

    $texto = [System.IO.File]::ReadAllText($ArchivoEsquema)
    if ($texto -match '(?im)^\s*CREATE\s+DATABASE\b') {
        $patron = '(?im)^\s*USE\s+\[' + [regex]::Escape($BaseDatos) + '\]\s*$'
        $m = [regex]::Match($texto, $patron)
        if (-not $m.Success) { throw "El script trae CREATE DATABASE pero no encuentro la linea USE [$BaseDatos]. Revisa el archivo." }
        $texto = $texto.Substring($m.Index)
        Escribir 'Se quito del script el bloque CREATE DATABASE del inicio (la base ya la creo la fase Preparar).'
    }
    $limpio = Join-Path $RutaTrabajo '01_esquema_destino.sql'
    [System.IO.File]::WriteAllText($limpio, $texto, [System.Text.Encoding]::Unicode)

    # Se ejecuta con .NET (sin sqlcmd), separando por GO y en una sola conexion,
    # igual que lo haria SSMS
    $salida = Join-Path $RutaTrabajo "esquema_salida_$Marca.txt"
    $lotes = @([regex]::Split($texto, '(?im)^[ \t]*GO[ \t]*\r?$') | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    Escribir "Ejecutando el esquema: $($lotes.Count) lotes. Los errores quedan en $salida"
    $erroresEsq = New-Object System.Collections.ArrayList
    $cn = New-Object System.Data.SqlClient.SqlConnection $csDestino
    $cn.Open()
    $num = 0
    try {
        foreach ($lote in $lotes) {
            $num++
            $cmd = $cn.CreateCommand()
            $cmd.CommandText = $lote
            $cmd.CommandTimeout = 0
            try { [void]$cmd.ExecuteNonQuery() }
            catch {
                $ex = $_.Exception
                while ($ex.InnerException) { $ex = $ex.InnerException }
                $inicio = (($lote.Trim() -split "`n" | Select-Object -First 3) -join ' ') -replace '\s+', ' '
                if ($inicio.Length -gt 200) { $inicio = $inicio.Substring(0, 200) }
                [void]$erroresEsq.Add("LOTE $num : $($ex.Message -replace '\s+', ' ')  ||  $inicio")
                if ($cn.State -ne [System.Data.ConnectionState]::Open) {
                    $cn.Dispose()
                    $cn = New-Object System.Data.SqlClient.SqlConnection $csDestino
                    $cn.Open()
                }
            }
            if ($num % 100 -eq 0) {
                Write-Progress -Activity 'Creando esquema' -Status "$num de $($lotes.Count) lotes" -PercentComplete ([int](100 * $num / $lotes.Count))
            }
        }
    }
    finally { $cn.Dispose() }
    Write-Progress -Activity 'Creando esquema' -Completed
    Set-Content -Path $salida -Value $erroresEsq

    # Si el origen estaba en solo lectura, el script lo copia; la base nueva debe quedar escribible
    Sql-Ejecutar $csDestinoMaster "ALTER DATABASE $(Q $BaseDatos) SET READ_WRITE WITH ROLLBACK IMMEDIATE"

    $tO = [int](Sql-Valor $csOrigen 'SELECT COUNT(*) FROM sys.tables WHERE is_ms_shipped = 0')
    $tD = [int](Sql-Valor $csDestino 'SELECT COUNT(*) FROM sys.tables WHERE is_ms_shipped = 0')
    $oO = [int](Sql-Valor $csOrigen 'SELECT COUNT(*) FROM sys.objects WHERE is_ms_shipped = 0')
    $oD = [int](Sql-Valor $csDestino 'SELECT COUNT(*) FROM sys.objects WHERE is_ms_shipped = 0')
    Escribir "Tablas: origen $tO / destino $tD.  Objetos: origen $oO / destino $oD"

    if ($erroresEsq.Count -gt 0) {
        Escribir "El script del esquema dio $($erroresEsq.Count) errores. Detalle completo en $salida" 'Red'
        foreach ($e in ($erroresEsq | Select-Object -First 15)) { Escribir "   $e" 'Red' }
    }
    if ($tD -lt $tO) {
        throw "El esquema no se creo completo (tablas en destino: $tD de $tO). Revisa los errores de arriba y el archivo $salida."
    }
    if ($erroresEsq.Count -gt 0) {
        $resp = Read-Host 'Las tablas estan todas. Escribe SI para continuar de todas formas, o cualquier otra cosa para detener'
        if ($resp -ne 'SI') { throw 'Detenido por errores en el esquema.' }
    }
    else { Escribir 'Esquema creado sin errores.' 'Green' }
}

# ------------------------------------------------------------------------------
# FASE 3: DATOS
# ------------------------------------------------------------------------------
function Fase-Datos {
    Verificar-Instancias
    Titulo 'FASE DATOS: copiando tablas'
    if (-not (Existe-BaseDestino)) { throw 'La base no existe en el destino. Ejecuta primero -Fase Preparar y -Fase Esquema.' }
    Sql-Ejecutar $csDestinoMaster "ALTER DATABASE $(Q $BaseDatos) SET READ_WRITE WITH ROLLBACK IMMEDIATE; ALTER DATABASE $(Q $BaseDatos) SET RECOVERY SIMPLE;"

    $especiales = Sql-Tabla $csOrigen @"
SELECT s.name + '.' + t.name AS tabla, t.temporal_type_desc, t.is_memory_optimized, t.is_external, t.is_filetable
FROM sys.tables t JOIN sys.schemas s ON s.schema_id = t.schema_id
WHERE t.is_ms_shipped = 0 AND (t.temporal_type = 1 OR t.is_memory_optimized = 1 OR t.is_external = 1 OR t.is_filetable = 1)
"@
    foreach ($e in $especiales.Rows) { Escribir "AVISO: la tabla $($e.tabla) es especial (temporal/memoria/externa/filetable) y no se copia. Revisala a mano." 'Yellow' }

    $sqlTablas = @"
SELECT s.name AS esquema, t.name AS tabla,
       ISNULL(SUM(ps.row_count), 0) AS filas,
       ISNULL(SUM(ps.used_page_count), 0) * 8 / 1024 AS mb
FROM sys.tables t
JOIN sys.schemas s ON s.schema_id = t.schema_id
LEFT JOIN sys.dm_db_partition_stats ps ON ps.object_id = t.object_id AND ps.index_id IN (0, 1)
WHERE t.is_ms_shipped = 0 AND t.temporal_type <> 1 AND t.is_memory_optimized = 0 AND t.is_external = 0 AND t.is_filetable = 0
GROUP BY s.name, t.name
ORDER BY mb DESC, filas DESC
"@
    $tablasO = Sql-Tabla $csOrigen $sqlTablas
    $tablasD = Sql-Tabla $csDestino $sqlTablas
    $filasD = @{}
    foreach ($t in $tablasD.Rows) { $filasD["$($t.esquema).$($t.tabla)"] = [int64]$t.filas }

    $cols = Sql-Tabla $csDestino @"
SELECT s.name AS esquema, t.name AS tabla, c.name AS columna
FROM sys.columns c
JOIN sys.tables t ON t.object_id = c.object_id
JOIN sys.schemas s ON s.schema_id = t.schema_id
WHERE t.is_ms_shipped = 0 AND c.is_computed = 0 AND c.system_type_id <> 189 AND ISNULL(c.generated_always_type, 0) = 0
ORDER BY s.name, t.name, c.column_id
"@
    $colsD = @{}
    foreach ($c in $cols.Rows) {
        $k = "$($c.esquema).$($c.tabla)"
        if (-not $colsD.ContainsKey($k)) { $colsD[$k] = New-Object System.Collections.ArrayList }
        [void]$colsD[$k].Add([string]$c.columna)
    }

    # Desactivar indices no clusterizados (no unicos) para cargar mas rapido
    $idx = Sql-Tabla $csDestino @"
SELECT QUOTENAME(s.name) + '.' + QUOTENAME(t.name) AS obj, QUOTENAME(i.name) AS idx
FROM sys.indexes i
JOIN sys.tables t ON t.object_id = i.object_id
JOIN sys.schemas s ON s.schema_id = t.schema_id
WHERE i.type = 2 AND i.is_disabled = 0 AND i.is_unique = 0 AND i.is_primary_key = 0
  AND i.is_unique_constraint = 0 AND t.is_ms_shipped = 0
"@
    if ($idx.Rows.Count -gt 0) {
        $sent = @($idx.Rows | ForEach-Object { "ALTER INDEX $($_.idx) ON $($_.obj) DISABLE" })
        $err = Sql-Lote $csDestino $sent
        Escribir "Indices no clusterizados desactivados para la carga: $($idx.Rows.Count - $err) (se reconstruyen en la fase Finalizar)"
    }

    $tareas = New-Object System.Collections.ArrayList
    $saltadas = 0
    $faltantes = 0
    $mbTotal = 0
    foreach ($t in $tablasO.Rows) {
        $k = "$($t.esquema).$($t.tabla)"
        if (-not $colsD.ContainsKey($k)) { Escribir "ERROR: la tabla $k no existe en el destino (revisa la fase Esquema)." 'Red'; $faltantes++; continue }
        $fo = [int64]$t.filas
        $fd = if ($filasD.ContainsKey($k)) { $filasD[$k] } else { [int64]0 }
        if ($fo -eq $fd) { $saltadas++; continue }
        $item = [pscustomobject]@{
            Esquema        = [string]$t.esquema
            Tabla          = [string]$t.tabla
            Columnas       = [string[]]$colsD[$k].ToArray()
            FilasOrigen    = $fo
            MB             = [int64]$t.mb
            LimpiarDestino = ($fd -gt 0)
        }
        $mbTotal += [int64]$t.mb
        [void]$tareas.Add(@($item, $csOrigen, $csDestino, $BatchSize))
    }
    Escribir ("Tablas en origen: {0}. Ya completas o vacias: {1}. Por copiar: {2} ({3:N0} MB). Copias en paralelo: {4}" -f $tablasO.Rows.Count, $saltadas, $tareas.Count, $mbTotal, $Paralelo)

    $inicio = Get-Date
    $res = Invoke-EnParalelo -Bloque $BloqueCopia -Tareas $tareas.ToArray() -Hilos $Paralelo -Titulo 'Copiando tablas'
    $fallas = @($res | Where-Object { -not $_.Ok })
    Escribir ("Copia terminada en {0:N1} horas." -f ((Get-Date) - $inicio).TotalHours)
    if ($fallas.Count -gt 0 -or $faltantes -gt 0) {
        $archivo = Join-Path $RutaTrabajo "tablas_con_error_$Marca.txt"
        Set-Content -Path $archivo -Value (@($fallas | ForEach-Object { "$($_.Etiqueta) -> $($_.Error)" }))
        Escribir "Hubo $($fallas.Count) tablas con error y $faltantes tablas que faltan en el destino. Lista en $archivo" 'Red'
        Escribir 'Corrige y vuelve a ejecutar -Fase Datos: solo repite las tablas que no quedaron completas.' 'Red'
        $script:DatosOk = $false
    }
    else {
        Escribir 'Todas las tablas se copiaron completas.' 'Green'
        $script:DatosOk = $true
    }
}

# ------------------------------------------------------------------------------
# FASE 4: FINALIZAR
# ------------------------------------------------------------------------------
function Fase-Finalizar {
    Verificar-Instancias
    Titulo 'FASE FINALIZAR: indices, restricciones, identity, secuencias y opciones'
    if (-not (Existe-BaseDestino)) { throw 'La base no existe en el destino.' }

    # 1. Indices: reconstruir los desactivados que estan activos en el origen
    $sqlIdx = @"
SELECT s.name + '.' + t.name + '.' + i.name AS clave, QUOTENAME(s.name) + '.' + QUOTENAME(t.name) AS obj,
       QUOTENAME(i.name) AS idx, i.is_disabled
FROM sys.indexes i
JOIN sys.tables t ON t.object_id = i.object_id
JOIN sys.schemas s ON s.schema_id = t.schema_id
WHERE i.type > 0 AND t.is_ms_shipped = 0 AND i.name IS NOT NULL
"@
    $idxO = Sql-Tabla $csOrigen $sqlIdx
    $idxD = Sql-Tabla $csDestino $sqlIdx
    $desactivadosO = @{}
    foreach ($i in $idxO.Rows) { if ([bool]$i.is_disabled) { $desactivadosO[[string]$i.clave] = $true } }
    $tareas = New-Object System.Collections.ArrayList
    $aDesactivar = New-Object System.Collections.ArrayList
    foreach ($i in $idxD.Rows) {
        $origenDesactivado = $desactivadosO.ContainsKey([string]$i.clave)
        if ([bool]$i.is_disabled -and -not $origenDesactivado) {
            [void]$tareas.Add(@($csDestino, "ALTER INDEX $($i.idx) ON $($i.obj) REBUILD", "indice $($i.clave)"))
        }
        elseif (-not [bool]$i.is_disabled -and $origenDesactivado) {
            [void]$aDesactivar.Add("ALTER INDEX $($i.idx) ON $($i.obj) DISABLE")
        }
    }
    Escribir "Reconstruyendo $($tareas.Count) indices ($Paralelo en paralelo)..."
    $r1 = Invoke-EnParalelo -Bloque $BloqueSql -Tareas $tareas.ToArray() -Hilos $Paralelo -Titulo 'Reconstruyendo indices'
    if ($aDesactivar.Count -gt 0) { [void](Sql-Lote $csDestino $aDesactivar.ToArray()); Escribir "Indices desactivados igual que en el origen: $($aDesactivar.Count)" }

    # 2. FKs y checks: dejar el mismo estado que en el origen (activas y confiables)
    $sqlCons = @"
SELECT s.name AS esquema, OBJECT_NAME(c.parent_object_id) AS tabla, c.name, c.is_disabled, c.is_not_trusted
FROM (SELECT name, parent_object_id, schema_id, is_disabled, is_not_trusted FROM sys.foreign_keys
      UNION ALL
      SELECT name, parent_object_id, schema_id, is_disabled, is_not_trusted FROM sys.check_constraints) c
JOIN sys.schemas s ON s.schema_id = c.schema_id
"@
    $consO = @{}
    foreach ($c in (Sql-Tabla $csOrigen $sqlCons).Rows) {
        $consO["$($c.esquema).$($c.tabla).$($c.name)"] = @{ Dis = [bool]$c.is_disabled; NoConf = [bool]$c.is_not_trusted }
    }
    $tareas = New-Object System.Collections.ArrayList
    $sinPar = 0
    foreach ($c in (Sql-Tabla $csDestino $sqlCons).Rows) {
        $k = "$($c.esquema).$($c.tabla).$($c.name)"
        $obj = (Q $c.esquema) + '.' + (Q $c.tabla)
        $dis = $false; $noConf = $false
        if ($consO.ContainsKey($k)) { $dis = $consO[$k].Dis; $noConf = $consO[$k].NoConf } else { $sinPar++ }
        $sql = $null
        if ($dis) { if (-not [bool]$c.is_disabled) { $sql = "ALTER TABLE $obj NOCHECK CONSTRAINT $(Q $c.name)" } }
        elseif ($noConf) { if ([bool]$c.is_disabled) { $sql = "ALTER TABLE $obj WITH NOCHECK CHECK CONSTRAINT $(Q $c.name)" } }
        else { if ([bool]$c.is_disabled -or [bool]$c.is_not_trusted) { $sql = "ALTER TABLE $obj WITH CHECK CHECK CONSTRAINT $(Q $c.name)" } }
        if ($sql) { [void]$tareas.Add(@($csDestino, $sql, "restriccion $k")) }
    }
    if ($sinPar -gt 0) { Escribir "$sinPar restricciones tienen nombre automatico distinto al origen: se dejan activas y verificadas." }
    Escribir "Verificando y reactivando $($tareas.Count) FKs/checks ($Paralelo en paralelo)..."
    $r2 = Invoke-EnParalelo -Bloque $BloqueSql -Tareas $tareas.ToArray() -Hilos $Paralelo -Titulo 'Reactivando restricciones'

    # 3. Triggers: mismo estado que en el origen
    $sqlTrg = @"
SELECT ISNULL(OBJECT_SCHEMA_NAME(tr.parent_id), '') AS esquema, ISNULL(OBJECT_NAME(tr.parent_id), '') AS tabla,
       tr.name, tr.parent_class, tr.is_disabled
FROM sys.triggers tr WHERE tr.is_ms_shipped = 0
"@
    $trgO = @{}
    foreach ($t in (Sql-Tabla $csOrigen $sqlTrg).Rows) { $trgO["$($t.esquema).$($t.tabla).$($t.name)"] = [bool]$t.is_disabled }
    foreach ($t in (Sql-Tabla $csDestino $sqlTrg).Rows) {
        $k = "$($t.esquema).$($t.tabla).$($t.name)"
        if (-not $trgO.ContainsKey($k) -or $trgO[$k] -eq [bool]$t.is_disabled) { continue }
        $accion = if ($trgO[$k]) { 'DISABLE' } else { 'ENABLE' }
        if ([int]$t.parent_class -eq 0) { $sql = "$accion TRIGGER $(Q $t.name) ON DATABASE" }
        else { $sql = "$accion TRIGGER $(Q $t.esquema).$(Q $t.name) ON $(Q $t.esquema).$(Q $t.tabla)" }
        try { Sql-Ejecutar $csDestino $sql; Escribir "Trigger $k -> $accion" }
        catch { Escribir "ERROR trigger $k : $($_.Exception.Message)" 'Red' }
    }

    # 4. Identity: el siguiente valor debe ser el mismo que en el origen
    $sqlId = @"
SELECT s.name AS esquema, t.name AS tabla,
       CONVERT(varchar(60), CAST(ic.last_value AS decimal(38, 0))) AS ultimo,
       CONVERT(varchar(60), CAST(ic.increment_value AS decimal(38, 0))) AS incremento,
       (SELECT ISNULL(SUM(ps.row_count), 0) FROM sys.dm_db_partition_stats ps WHERE ps.object_id = t.object_id AND ps.index_id IN (0, 1)) AS filas
FROM sys.identity_columns ic
JOIN sys.tables t ON t.object_id = ic.object_id
JOIN sys.schemas s ON s.schema_id = t.schema_id
WHERE t.is_ms_shipped = 0
"@
    $idD = @{}
    foreach ($x in (Sql-Tabla $csDestino $sqlId).Rows) { $idD["$($x.esquema).$($x.tabla)"] = $x }
    $ajustados = 0
    foreach ($x in (Sql-Tabla $csOrigen $sqlId).Rows) {
        $k = "$($x.esquema).$($x.tabla)"
        $ultO = Nz $x.ultimo
        if ($null -eq $ultO -or -not $idD.ContainsKey($k)) { continue }
        $d = $idD[$k]
        $ultD = Nz $d.ultimo
        if ($ultD -eq $ultO) { continue }
        $valor = [decimal]$ultO
        # En una tabla vacia que nunca tuvo filas, el primer insert usa el valor exacto del RESEED
        if ([int64]$d.filas -eq 0 -and $null -eq $ultD) { $valor = $valor + [decimal]$x.incremento }
        $obj = (Q $x.esquema) + '.' + (Q $x.tabla)
        try {
            Sql-Ejecutar $csDestino ("DBCC CHECKIDENT ({0}, RESEED, {1}) WITH NO_INFOMSGS" -f (Lit $obj), $valor.ToString([System.Globalization.CultureInfo]::InvariantCulture))
            $ajustados++
        }
        catch { Escribir "ERROR identity $k : $($_.Exception.Message)" 'Red' }
    }
    Escribir "Valores identity ajustados: $ajustados"

    # 5. Secuencias
    $seqs = Sql-Tabla $csOrigen @"
SELECT s.name AS esquema, sq.name,
       CONVERT(varchar(60), CAST(sq.last_used_value AS decimal(38, 0))) AS ultimo,
       CONVERT(varchar(60), CAST(sq.increment AS decimal(38, 0))) AS incremento
FROM sys.sequences sq JOIN sys.schemas s ON s.schema_id = sq.schema_id
"@
    foreach ($q in $seqs.Rows) {
        $ult = Nz $q.ultimo
        if ($null -eq $ult) { continue }
        $sig = ([decimal]$ult + [decimal]$q.incremento).ToString([System.Globalization.CultureInfo]::InvariantCulture)
        try { Sql-Ejecutar $csDestino "ALTER SEQUENCE $(Q $q.esquema).$(Q $q.name) RESTART WITH $sig"; Escribir "Secuencia $($q.esquema).$($q.name) reinicia en $sig" }
        catch { Escribir "ERROR secuencia $($q.esquema).$($q.name): $($_.Exception.Message)" 'Red' }
    }

    # 6. Opciones de la base, configuraciones y dueno
    $op = (Sql-Tabla $csOrigenMaster @"
SELECT compatibility_level, is_read_committed_snapshot_on, snapshot_isolation_state, page_verify_option_desc,
       is_auto_create_stats_on, is_auto_update_stats_on, is_auto_update_stats_async_on, is_auto_close_on,
       is_auto_shrink_on, is_trustworthy_on, is_parameterization_forced, recovery_model_desc,
       SUSER_SNAME(owner_sid) AS duenio
FROM sys.databases WHERE name = $(Lit $BaseDatos)
"@).Rows[0]
    $bd = Q $BaseDatos
    $opciones = @(
        "ALTER DATABASE $bd SET COMPATIBILITY_LEVEL = $([math]::Min([int]$op.compatibility_level, 150))",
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
    foreach ($s in $opciones) {
        try { Sql-Ejecutar $csDestinoMaster $s; Escribir $s }
        catch { Escribir "AVISO: $s -> $($_.Exception.Message)" 'Yellow' }
    }

    $dsc = Sql-Tabla $csOrigen "SELECT name, CAST(value AS nvarchar(50)) AS valor FROM sys.database_scoped_configurations WHERE name IN ('MAXDOP', 'LEGACY_CARDINALITY_ESTIMATION', 'PARAMETER_SNIFFING', 'QUERY_OPTIMIZER_HOTFIXES')"
    foreach ($c in $dsc.Rows) {
        $v = [string]$c.valor
        if ($c.name -ne 'MAXDOP') { $v = if ($v -eq '1') { 'ON' } else { 'OFF' } }
        $s = "ALTER DATABASE SCOPED CONFIGURATION SET $($c.name) = $v"
        try { Sql-Ejecutar $csDestino $s; Escribir $s }
        catch { Escribir "AVISO: $s -> $($_.Exception.Message)" 'Yellow' }
    }

    $duenio = [string](Nz $op.duenio)
    if ($duenio) {
        try { Sql-Ejecutar $csDestinoMaster "ALTER AUTHORIZATION ON DATABASE::$bd TO $(Q $duenio)"; Escribir "Dueno de la base: $duenio" }
        catch { Escribir "AVISO: no pude poner a $duenio como dueno de la base: $($_.Exception.Message)" 'Yellow' }
    }

    # 7. Estadisticas
    Escribir 'Actualizando estadisticas (sp_updatestats)...'
    try { Sql-Ejecutar $csDestino 'EXEC sp_updatestats'; Escribir 'Estadisticas actualizadas.' }
    catch { Escribir "AVISO sp_updatestats: $($_.Exception.Message)" 'Yellow' }

    # 8. Modelo de recuperacion como el origen
    try {
        Sql-Ejecutar $csDestinoMaster "ALTER DATABASE $bd SET RECOVERY $($op.recovery_model_desc)"
        Escribir "Recovery model: $($op.recovery_model_desc)"
    }
    catch { Escribir "AVISO recovery: $($_.Exception.Message)" 'Yellow' }

    $e1 = @($r1 | Where-Object { -not $_.Ok }).Count
    $e2 = @($r2 | Where-Object { -not $_.Ok }).Count
    if ($e1 + $e2 -gt 0) { Escribir "Fase Finalizar con errores: $e1 indices y $e2 restricciones. Revisa el log." 'Red' }
    else { Escribir 'Fase Finalizar completa.' 'Green' }
    Escribir "IMPORTANTE: haz ahora un BACKUP FULL de la base en $Destino (WITH CHECKSUM, COMPRESSION)." 'Yellow'
}

# ------------------------------------------------------------------------------
# FASE 5: VALIDAR
# ------------------------------------------------------------------------------
$script:Resumen = New-Object System.Collections.ArrayList
$script:Reporte = New-Object System.Collections.ArrayList

function Comparar {
    param([string]$Nombre, [string]$Sql, [string]$CadO = $csOrigen, [string]$CadD = $csDestino)
    try {
        $o = Sql-Tabla $CadO $Sql
        $d = Sql-Tabla $CadD $Sql
    }
    catch {
        Escribir ("{0,-34} ERROR al consultar: {1}" -f $Nombre, $_.Exception.Message) 'Red'
        [void]$script:Resumen.Add([pscustomobject]@{ Chequeo = $Nombre; Diferencias = -1 })
        return
    }
    $setO = New-Object 'System.Collections.Generic.HashSet[string]'
    $setD = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($r in $o.Rows) { [void]$setO.Add((($r.ItemArray | ForEach-Object { if ($_ -is [DBNull]) { 'NULL' } else { [string]$_ } }) -join ' | ')) }
    foreach ($r in $d.Rows) { [void]$setD.Add((($r.ItemArray | ForEach-Object { if ($_ -is [DBNull]) { 'NULL' } else { [string]$_ } }) -join ' | ')) }
    $falta = @($setO | Where-Object { -not $setD.Contains($_) })
    $sobra = @($setD | Where-Object { -not $setO.Contains($_) })
    $dif = $falta.Count + $sobra.Count
    if ($dif -eq 0) { $txt = 'OK'; $color = 'Green' } else { $txt = "$dif diferencias"; $color = 'Red' }
    Escribir ("{0,-34} origen {1,8}  destino {2,8}  {3}" -f $Nombre, $o.Rows.Count, $d.Rows.Count, $txt) $color
    [void]$script:Reporte.Add("=== $Nombre : $txt (origen $($o.Rows.Count) filas, destino $($d.Rows.Count) filas)")
    foreach ($x in $falta) { [void]$script:Reporte.Add("   SOLO EN ORIGEN  : $x") }
    foreach ($x in $sobra) { [void]$script:Reporte.Add("   SOLO EN DESTINO : $x") }
    [void]$script:Resumen.Add([pscustomobject]@{ Chequeo = $Nombre; Diferencias = $dif })
}

function Fase-Validar {
    Verificar-Instancias
    Titulo 'FASE VALIDAR: comparando origen (2022) y destino (2019)'
    if (-not (Existe-BaseDestino)) { throw 'La base no existe en el destino.' }
    $script:Resumen.Clear()
    $script:Reporte.Clear()
    $bd = Q $BaseDatos

    Comparar 'Opciones de la base' @"
SELECT compatibility_level, collation_name, is_read_committed_snapshot_on, snapshot_isolation_state_desc,
       recovery_model_desc, page_verify_option_desc, is_auto_create_stats_on, is_auto_update_stats_on,
       is_trustworthy_on, SUSER_SNAME(owner_sid) AS duenio
FROM sys.databases WHERE name = $(Lit $BaseDatos)
"@ $csOrigenMaster $csDestinoMaster

    Comparar 'Logins de la base' @"
SELECT sp.name, sp.type_desc, CONVERT(varchar(200), sp.sid, 1) AS sid, sp.is_disabled
FROM sys.server_principals sp
WHERE sp.sid IN (SELECT sid FROM $bd.sys.database_principals WHERE sid IS NOT NULL AND type IN ('S', 'U', 'G'))
"@ $csOrigenMaster $csDestinoMaster

    Comparar 'Objetos por tipo (cantidad)' @"
SELECT type_desc, COUNT(*) AS cantidad FROM sys.objects
WHERE is_ms_shipped = 0 AND type NOT IN ('IT', 'S') GROUP BY type_desc
"@

    Comparar 'Objetos por nombre' @"
SELECT s.name + '.' + o.name AS objeto, o.type_desc
FROM sys.objects o JOIN sys.schemas s ON s.schema_id = o.schema_id
WHERE o.is_ms_shipped = 0 AND o.type NOT IN ('IT', 'S')
  AND NOT EXISTS (SELECT 1 FROM sys.key_constraints k WHERE k.object_id = o.object_id AND k.is_system_named = 1)
  AND NOT EXISTS (SELECT 1 FROM sys.default_constraints d WHERE d.object_id = o.object_id AND d.is_system_named = 1)
  AND NOT EXISTS (SELECT 1 FROM sys.check_constraints c WHERE c.object_id = o.object_id AND c.is_system_named = 1)
  AND NOT EXISTS (SELECT 1 FROM sys.foreign_keys f WHERE f.object_id = o.object_id AND f.is_system_named = 1)
"@

    Comparar 'Columnas' @"
SELECT s.name + '.' + t.name AS tabla, c.name AS columna, ty.name AS tipo, c.max_length, c.precision, c.scale,
       c.is_nullable, c.is_identity, c.is_computed, ISNULL(c.collation_name, '') AS collation
FROM sys.columns c
JOIN sys.tables t ON t.object_id = c.object_id
JOIN sys.schemas s ON s.schema_id = t.schema_id
JOIN sys.types ty ON ty.user_type_id = c.user_type_id
WHERE t.is_ms_shipped = 0
"@

    Comparar 'Indices' @"
SELECT s.name + '.' + t.name AS tabla,
       CASE WHEN i.is_primary_key = 1 THEN 'PK' WHEN i.is_unique_constraint = 1 THEN 'UQ' ELSE i.name END AS indice,
       i.type_desc, i.is_unique, i.is_disabled, ISNULL(i.filter_definition, '') AS filtro,
       STUFF((SELECT ',' + c.name + CASE WHEN ic.is_included_column = 1 THEN '(inc)' WHEN ic.is_descending_key = 1 THEN '(desc)' ELSE '' END
              FROM sys.index_columns ic
              JOIN sys.columns c ON c.object_id = ic.object_id AND c.column_id = ic.column_id
              WHERE ic.object_id = i.object_id AND ic.index_id = i.index_id
              ORDER BY ic.is_included_column, ic.key_ordinal, c.name
              FOR XML PATH('')), 1, 1, '') AS columnas
FROM sys.indexes i
JOIN sys.tables t ON t.object_id = i.object_id
JOIN sys.schemas s ON s.schema_id = t.schema_id
WHERE t.is_ms_shipped = 0 AND i.type > 0
"@

    Comparar 'Llaves foraneas (FK)' @"
SELECT OBJECT_SCHEMA_NAME(f.parent_object_id) + '.' + OBJECT_NAME(f.parent_object_id) AS tabla,
       OBJECT_SCHEMA_NAME(f.referenced_object_id) + '.' + OBJECT_NAME(f.referenced_object_id) AS referencia,
       STUFF((SELECT ',' + pc.name + '=' + rc.name
              FROM sys.foreign_key_columns fc
              JOIN sys.columns pc ON pc.object_id = fc.parent_object_id AND pc.column_id = fc.parent_column_id
              JOIN sys.columns rc ON rc.object_id = fc.referenced_object_id AND rc.column_id = fc.referenced_column_id
              WHERE fc.constraint_object_id = f.object_id
              ORDER BY fc.constraint_column_id
              FOR XML PATH('')), 1, 1, '') AS columnas,
       CASE WHEN f.is_system_named = 1 THEN '(auto)' ELSE f.name END AS nombre,
       f.is_disabled, f.is_not_trusted, f.delete_referential_action_desc, f.update_referential_action_desc
FROM sys.foreign_keys f
"@

    Comparar 'Restricciones CHECK' @"
SELECT OBJECT_SCHEMA_NAME(c.parent_object_id) + '.' + OBJECT_NAME(c.parent_object_id) AS tabla,
       CASE WHEN c.is_system_named = 1 THEN '(auto)' ELSE c.name END AS nombre,
       c.definition, c.is_disabled, c.is_not_trusted
FROM sys.check_constraints c
"@

    Comparar 'Valores por defecto' @"
SELECT OBJECT_SCHEMA_NAME(d.parent_object_id) + '.' + OBJECT_NAME(d.parent_object_id) AS tabla, col.name AS columna,
       CASE WHEN d.is_system_named = 1 THEN '(auto)' ELSE d.name END AS nombre, d.definition
FROM sys.default_constraints d
JOIN sys.columns col ON col.object_id = d.parent_object_id AND col.column_id = d.parent_column_id
"@

    Comparar 'Triggers' @"
SELECT ISNULL(OBJECT_SCHEMA_NAME(tr.parent_id) + '.' + OBJECT_NAME(tr.parent_id), 'DATABASE') AS padre,
       tr.name, tr.is_disabled, tr.is_instead_of_trigger
FROM sys.triggers tr WHERE tr.is_ms_shipped = 0
"@

    Comparar 'Codigo (procs, vistas, funciones)' @"
SELECT ISNULL(OBJECT_SCHEMA_NAME(m.object_id) + '.', '') + ISNULL(OBJECT_NAME(m.object_id), '') AS objeto, o.type_desc,
       CONVERT(varchar(70), HASHBYTES('SHA2_256', m.definition), 1) AS huella
FROM sys.sql_modules m JOIN sys.objects o ON o.object_id = m.object_id
WHERE o.is_ms_shipped = 0
"@

    Comparar 'Usuarios y roles de la base' @"
SELECT name, type_desc, ISNULL(default_schema_name, '') AS esquema_default, authentication_type_desc,
       CASE WHEN type IN ('S', 'U', 'G') AND authentication_type <> 0 THEN CONVERT(varchar(200), sid, 1) ELSE '' END AS sid
FROM sys.database_principals
WHERE principal_id > 4 AND is_fixed_role = 0 AND name NOT IN ('dbo', 'guest', 'INFORMATION_SCHEMA', 'sys', 'public')
"@

    Comparar 'Miembros de roles' @"
SELECT r.name AS rol, m.name AS miembro
FROM sys.database_role_members rm
JOIN sys.database_principals r ON r.principal_id = rm.role_principal_id
JOIN sys.database_principals m ON m.principal_id = rm.member_principal_id
"@

    Comparar 'Permisos' @"
SELECT p.class_desc,
       CASE p.class
            WHEN 0 THEN 'DATABASE'
            WHEN 1 THEN ISNULL(OBJECT_SCHEMA_NAME(p.major_id) + '.' + OBJECT_NAME(p.major_id), '?') + ISNULL('.' + COL_NAME(p.major_id, NULLIF(p.minor_id, 0)), '')
            WHEN 3 THEN ISNULL(SCHEMA_NAME(p.major_id), '?')
            WHEN 4 THEN ISNULL(USER_NAME(p.major_id), '?')
            WHEN 6 THEN ISNULL(TYPE_NAME(p.major_id), '?')
            ELSE CAST(p.major_id AS varchar(20)) END AS objeto,
       p.permission_name, p.state_desc, USER_NAME(p.grantee_principal_id) AS a_quien
FROM sys.database_permissions p
WHERE p.major_id >= 0 AND NOT (p.class = 1 AND ISNULL(OBJECTPROPERTY(p.major_id, 'IsMSShipped'), 0) = 1)
"@

    Comparar 'Usuarios sin login (huerfanos)' @"
SELECT dp.name, dp.type_desc
FROM sys.database_principals dp
LEFT JOIN sys.server_principals sp ON sp.sid = dp.sid
WHERE dp.type IN ('S', 'U', 'G') AND dp.authentication_type IN (1, 3) AND sp.sid IS NULL AND dp.principal_id > 4
"@

    Comparar 'Ultimo identity (tablas con filas)' @"
SELECT s.name + '.' + t.name AS tabla, CONVERT(varchar(60), CAST(ic.last_value AS decimal(38, 0))) AS ultimo
FROM sys.identity_columns ic
JOIN sys.tables t ON t.object_id = ic.object_id
JOIN sys.schemas s ON s.schema_id = t.schema_id
WHERE t.is_ms_shipped = 0
  AND (SELECT SUM(ps.row_count) FROM sys.dm_db_partition_stats ps WHERE ps.object_id = t.object_id AND ps.index_id IN (0, 1)) > 0
"@

    Comparar 'Filas por tabla' @"
SELECT s.name + '.' + t.name AS tabla, SUM(ps.row_count) AS filas
FROM sys.tables t
JOIN sys.schemas s ON s.schema_id = t.schema_id
JOIN sys.dm_db_partition_stats ps ON ps.object_id = t.object_id AND ps.index_id IN (0, 1)
WHERE t.is_ms_shipped = 0
GROUP BY s.name, t.name
"@

    if ($ConteoExacto) {
        Escribir 'Conteo exacto de filas (COUNT_BIG en las dos bases, puede tardar)...'
        $tabs = Sql-Tabla $csOrigen "SELECT QUOTENAME(s.name) + '.' + QUOTENAME(t.name) AS obj FROM sys.tables t JOIN sys.schemas s ON s.schema_id = t.schema_id WHERE t.is_ms_shipped = 0"
        $tareas = New-Object System.Collections.ArrayList
        foreach ($t in $tabs.Rows) { [void]$tareas.Add(@([string]$t.obj, $csOrigen, $csDestino)) }
        $rc = Invoke-EnParalelo -Bloque $BloqueConteo -Tareas $tareas.ToArray() -Hilos $Paralelo -Titulo 'Conteo exacto'
        $mal = @($rc | Where-Object { -not $_.Ok })
        foreach ($m in $mal) { [void]$script:Reporte.Add("   CONTEO EXACTO DISTINTO: $($m.Etiqueta) $($m.Detalle) $($m.Error)") }
        [void]$script:Resumen.Add([pscustomobject]@{ Chequeo = 'Conteo exacto de filas'; Diferencias = $mal.Count })
    }

    $archivo = Join-Path $RutaTrabajo "validacion_$Marca.txt"
    $cab = New-Object System.Collections.ArrayList
    [void]$cab.Add("VALIDACION $BaseDatos  origen $Origen  destino $Destino  $(Get-Date)")
    [void]$cab.Add('')
    foreach ($r in $script:Resumen) { [void]$cab.Add(('{0,-36} {1}' -f $r.Chequeo, $(if ($r.Diferencias -eq 0) { 'OK' } elseif ($r.Diferencias -lt 0) { 'ERROR' } else { "$($r.Diferencias) diferencias" }))) }
    [void]$cab.Add('')
    Set-Content -Path $archivo -Value ($cab + $script:Reporte)

    $malos = @($script:Resumen | Where-Object { $_.Diferencias -ne 0 })
    Escribir ''
    if ($malos.Count -eq 0) {
        Escribir 'VALIDACION OK: la base en SQL Server 2019 quedo igual a la de 2022.' 'Green'
    }
    else {
        Escribir "HAY DIFERENCIAS en $($malos.Count) chequeos: $((@($malos | ForEach-Object { $_.Chequeo })) -join ', ')" 'Red'
        Escribir 'Revisa el detalle en el reporte. Algunas diferencias en "Codigo" o nombres pueden ser solo de formato.' 'Yellow'
    }
    Escribir "Reporte completo: $archivo"
    Escribir "Pendientes manuales (jobs, linked servers, conexion de Bizagi): $(Join-Path $RutaTrabajo 'pendientes_manuales.txt')" 'Yellow'
}

# ------------------------------------------------------------------------------
# Principal
# ------------------------------------------------------------------------------
$inicioTotal = Get-Date
try {
    Escribir "Migracion $BaseDatos : $Origen  ->  $Destino   (fase: $Fase)" 'Cyan'
    Escribir "Log: $LogFile"
    if ($Fase -ne 'Validar' -and -not $SinConfirmar) {
        Write-Host ''
        Write-Host "Se va a CREAR/ESCRIBIR la base $BaseDatos en $Destino." -ForegroundColor Yellow
        Write-Host "La base de $Origen solo se lee." -ForegroundColor Yellow
        $resp = Read-Host 'Escribe SI para continuar'
        if ($resp -ne 'SI') { Escribir 'Cancelado por el usuario.' 'Yellow'; exit 0 }
    }

    switch ($Fase) {
        'Preparar'  { Fase-Preparar }
        'Esquema'   { Fase-Esquema }
        'Datos'     { Fase-Datos }
        'Finalizar' { Fase-Finalizar }
        'Validar'   { Fase-Validar }
        'Todo' {
            Fase-Preparar
            Fase-Esquema
            Fase-Datos
            if (-not $script:DatosOk) { throw 'Hubo tablas con error. Corrige, ejecuta -Fase Datos otra vez y despues -Fase Finalizar y -Fase Validar.' }
            Fase-Finalizar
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
