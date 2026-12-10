<#
================================================================================
 Acelerar_Tabla_Rangos.ps1

 Copia UNA tabla grande (por defecto dbo.ATTRIBCHARLOG) del origen 2022 al
 destino 2019 partida en rangos de su clave, varios rangos a la vez.
 Se usa mientras la fase Datos del script principal sigue corriendo con las
 demas tablas.

 Que hace:
   1. Revisa la clave clusterizada de la tabla en el origen (debe ser numerica).
   2. Detiene SOLO la copia de esa tabla que esta haciendo el script principal
      (mata las sesiones "MigracionBizagi2019" que leen/escriben esa tabla).
      Las demas tablas siguen copiandose.
   3. Vacia la tabla en el destino 2019 (el origen 2022 solo se lee).
   4. Copia la tabla en N rangos, varios en paralelo.
   5. Compara la cantidad de filas origen / destino.

 USO (en una ventana NUEVA de PowerShell como administrador; NO cierres la
 ventana donde corre la fase Datos):

   powershell -ExecutionPolicy Bypass -File .\Acelerar_Tabla_Rangos.ps1

 Si algun rango falla, repite solo esos rangos:
   powershell -ExecutionPolicy Bypass -File .\Acelerar_Tabla_Rangos.ps1 -SoloRangos 3,17
================================================================================
#>

[CmdletBinding()]
param(
    [string]$Origen = 'BSNCP52DB',
    [string]$Destino = 'BSNCP52DB\MSSQLSERVER19',
    [string]$BaseDatos = 'BancoSantanderBiz',
    [string]$Esquema = 'dbo',
    [string]$Tabla = 'ATTRIBCHARLOG',
    [int]$Rangos = 32,
    [int]$Paralelo = 6,
    [int]$BatchSize = 20000,
    [string]$SoloRangos = '',
    [string]$RutaTrabajo = 'D:\Migracion'
)

$ErrorActionPreference = 'Stop'
$listaSolo = @($SoloRangos -split '[,; ]+' | Where-Object { $_ -match '^\d+$' } | ForEach-Object { [int]$_ })
$null = New-Item -ItemType Directory -Force -Path $RutaTrabajo
$Marca = Get-Date -Format 'yyyyMMdd_HHmmss'
$LogFile = Join-Path $RutaTrabajo "rangos_$($Tabla)_$Marca.log"

function Escribir {
    param([string]$Mensaje = '', [string]$Color = 'Gray')
    $linea = '{0}  {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Mensaje
    Write-Host $linea -ForegroundColor $Color
    Add-Content -Path $LogFile -Value $linea
}
function Cs([string]$Servidor, [string]$Base) {
    "Server=$Servidor;Database=$Base;Integrated Security=SSPI;Application Name=MigracionBizagi2019-Rangos;Connect Timeout=30;Pooling=false"
}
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
function Q([string]$Nombre) { '[' + $Nombre.Replace(']', ']]') + ']' }
function Lit([string]$Texto) { "N'" + $Texto.Replace("'", "''") + "'" }

$csOrigenMaster  = Cs $Origen 'master'
$csOrigen        = Cs $Origen $BaseDatos
$csDestinoMaster = Cs $Destino 'master'
$csDestino       = Cs $Destino $BaseDatos
$obj = (Q $Esquema) + '.' + (Q $Tabla)
$objLit = Lit $obj
$inv = [System.Globalization.CultureInfo]::InvariantCulture

# Bloque que copia un rango
$BloqueRango = {
    param($Num, $Obj, $Where, $Columnas, $CadenaOrigen, $CadenaDestino, $Lote, $BorrarAntes)
    $r = [ordered]@{ Etiqueta = "rango $Num"; Ok = $false; Error = $null; Detalle = '' }
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $src = $null; $lector = $null; $bc = $null
    try {
        $cols = ($Columnas | ForEach-Object { '[' + $_.Replace(']', ']]') + ']' }) -join ', '
        if ($BorrarAntes) {
            $d = New-Object System.Data.SqlClient.SqlConnection $CadenaDestino
            try {
                $d.Open()
                $c = $d.CreateCommand(); $c.CommandTimeout = 0
                $c.CommandText = "WHILE 1 = 1 BEGIN DELETE TOP (200000) FROM $Obj WHERE $Where; IF @@ROWCOUNT = 0 BREAK; END"
                [void]$c.ExecuteNonQuery()
            }
            finally { $d.Dispose() }
        }
        $src = New-Object System.Data.SqlClient.SqlConnection $CadenaOrigen
        $src.Open()
        $cmd = $src.CreateCommand(); $cmd.CommandTimeout = 0
        $cmd.CommandText = "SELECT $cols FROM $Obj WHERE $Where OPTION (MAXDOP 1)"
        $lector = $cmd.ExecuteReader([System.Data.CommandBehavior]::SequentialAccess)
        $opciones = [System.Data.SqlClient.SqlBulkCopyOptions]::KeepIdentity -bor
                    [System.Data.SqlClient.SqlBulkCopyOptions]::KeepNulls -bor
                    [System.Data.SqlClient.SqlBulkCopyOptions]::UseInternalTransaction
        $bc = [System.Data.SqlClient.SqlBulkCopy]::new($CadenaDestino, $opciones)
        $bc.DestinationTableName = $Obj
        $bc.BatchSize = $Lote
        $bc.BulkCopyTimeout = 0
        $bc.EnableStreaming = $true
        foreach ($col in $Columnas) { [void]$bc.ColumnMappings.Add($col, $col) }
        $bc.WriteToServer($lector)
        $r.Ok = $true
        $r.Detalle = '({0:N0} s)' -f $sw.Elapsed.TotalSeconds
    }
    catch { $r.Error = $_.Exception.Message }
    finally {
        if ($bc) { $bc.Close() }
        if ($src) { $src.Dispose() }
        if ($lector) { $lector.Dispose() }
    }
    [pscustomobject]$r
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
        while ($siguiente -lt $total -and $enCurso.Count -lt $Hilos) {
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
            if ($res.Ok) { Escribir ("[{0}/{1}] OK    {2} {3}" -f $hechas, $total, $res.Etiqueta, $res.Detalle) 'Green' }
            else { Escribir ("[{0}/{1}] ERROR {2} -> {3}" -f $hechas, $total, $res.Etiqueta, $res.Error) 'Red' }
        }
        if (((Get-Date) - $ultimoAviso).TotalMinutes -ge 5) {
            $filas = Sql-Valor $csDestino "SELECT ISNULL(SUM(row_count), 0) FROM sys.dm_db_partition_stats WHERE object_id = OBJECT_ID($objLit) AND index_id IN (0, 1)"
            Escribir ("   ...sigue trabajando: {0} de {1} rangos terminados, {2:N0} filas en destino" -f $hechas, $total, [int64]$filas)
            $ultimoAviso = Get-Date
        }
        Write-Progress -Activity $Titulo -Status "$hechas de $total rangos" -PercentComplete ([int](100 * $hechas / [math]::Max($total, 1)))
        Start-Sleep -Milliseconds 500
    }
    Write-Progress -Activity $Titulo -Completed
    $pool.Close(); $pool.Dispose()
    return ,$resultados
}

$inicio = Get-Date
try {
    Escribir "Copia por rangos de $obj : $Origen -> $Destino" 'Cyan'
    Escribir "Log: $LogFile"

    # Seguridad: nunca escribir en el origen
    $vO = [int](Sql-Valor $csOrigenMaster "SELECT CAST(SERVERPROPERTY('ProductMajorVersion') AS int)")
    $vD = [int](Sql-Valor $csDestinoMaster "SELECT CAST(SERVERPROPERTY('ProductMajorVersion') AS int)")
    if ($vD -ne 15 -or $vO -le $vD) { throw "Versiones inesperadas (origen $vO, destino $vD). Se detiene por seguridad." }

    # Clave clusterizada en el origen
    $k = Sql-Tabla $csOrigen @"
SELECT c.name AS col, ty.name AS tipo, c.is_nullable
FROM sys.indexes i
JOIN sys.index_columns ic ON ic.object_id = i.object_id AND ic.index_id = i.index_id AND ic.key_ordinal = 1
JOIN sys.columns c ON c.object_id = ic.object_id AND c.column_id = ic.column_id
JOIN sys.types ty ON ty.user_type_id = c.user_type_id
WHERE i.object_id = OBJECT_ID($objLit) AND i.index_id = 1
"@
    if ($k.Rows.Count -eq 0) { throw "La tabla $obj no tiene indice clusterizado. Este script necesita una clave clusterizada numerica." }
    $col = [string]$k.Rows[0].col
    $tipo = [string]$k.Rows[0].tipo
    $nullable = [bool]$k.Rows[0].is_nullable
    if (@('tinyint', 'smallint', 'int', 'bigint', 'numeric', 'decimal') -notcontains $tipo) {
        throw "La primera columna de la clave clusterizada ($col) es de tipo $tipo, no numerica. No se puede partir en rangos con este script."
    }
    $mm = (Sql-Tabla $csOrigen "SELECT CONVERT(varchar(60), CAST(MIN($(Q $col)) AS decimal(38,0))) AS mn, CONVERT(varchar(60), CAST(MAX($(Q $col)) AS decimal(38,0))) AS mx FROM $obj").Rows[0]
    $mn = [decimal]::Parse([string]$mm.mn, $inv)
    $mx = [decimal]::Parse([string]$mm.mx, $inv)
    $filasO = [int64](Sql-Valor $csOrigen "SELECT ISNULL(SUM(row_count), 0) FROM sys.dm_db_partition_stats WHERE object_id = OBJECT_ID($objLit) AND index_id IN (0, 1)")
    Escribir ("Clave: {0} ({1}), desde {2} hasta {3}. Filas en origen: {4:N0}" -f $col, $tipo, $mn, $mx, $filasO)
    if ($mx -le $mn) { throw 'La clave tiene un solo valor; no se puede partir en rangos.' }

    # Rangos
    $paso = [decimal]::Ceiling(($mx - $mn + 1) / $Rangos)
    $listaRangos = New-Object System.Collections.ArrayList
    for ($i = 0; $i -lt $Rangos; $i++) {
        $lo = $mn + $i * $paso
        if ($lo -gt $mx) { break }
        $hi = $lo + $paso
        $w = "$(Q $col) >= $($lo.ToString($inv)) AND $(Q $col) < $($hi.ToString($inv))"
        [void]$listaRangos.Add([pscustomobject]@{ Num = $i + 1; Where = $w })
    }
    if ($nullable) { [void]$listaRangos.Add([pscustomobject]@{ Num = $listaRangos.Count + 1; Where = "$(Q $col) IS NULL" }) }
    if ($listaSolo.Count -gt 0) { $listaRangos = @($listaRangos | Where-Object { $listaSolo -contains $_.Num }) }
    Escribir "Rangos a copiar: $(@($listaRangos).Count), $Paralelo a la vez, lotes de $BatchSize filas."

    Write-Host ''
    if ($listaSolo.Count -eq 0) {
        Write-Host "Se va a DETENER la copia actual de $obj del script principal (las demas tablas siguen)," -ForegroundColor Yellow
        Write-Host "VACIAR $obj en $Destino y copiarla de nuevo por rangos. El origen solo se lee." -ForegroundColor Yellow
    }
    else {
        Write-Host "Se van a borrar y copiar de nuevo los rangos $($listaSolo -join ', ') de $obj en $Destino." -ForegroundColor Yellow
    }
    $resp = Read-Host 'Escribe SI para continuar'
    if ($resp -ne 'SI') { Escribir 'Cancelado.' 'Yellow'; exit 0 }

    if ($listaSolo.Count -eq 0) {
        # Detener la copia que hace el script principal (solo esta tabla)
        $buscar = @"
SELECT r.session_id
FROM sys.dm_exec_requests r
JOIN sys.dm_exec_sessions s ON s.session_id = r.session_id
CROSS APPLY sys.dm_exec_sql_text(r.sql_handle) t
WHERE s.program_name = N'MigracionBizagi2019' AND r.session_id <> @@SPID
  AND CHARINDEX($(Lit ('[' + $Tabla + ']')), t.text) > 0
"@
        foreach ($par in @(@('origen', $csOrigenMaster), @('destino', $csDestinoMaster))) {
            $ses = Sql-Tabla $par[1] $buscar
            foreach ($s in $ses.Rows) {
                Escribir "Deteniendo la sesion $($s.session_id) en el $($par[0]) (copia anterior de $Tabla)"
                try { Sql-Ejecutar $par[1] "KILL $([int]$s.session_id)" } catch { Escribir "AVISO: $($_.Exception.Message)" 'Yellow' }
            }
        }
        # Esperar a que termine el rollback en el destino
        for ($i = 0; $i -lt 60; $i++) {
            $quedan = (Sql-Tabla $csDestinoMaster $buscar).Rows.Count
            if ($quedan -eq 0) { break }
            Start-Sleep -Seconds 5
        }

        # Vaciar la tabla en el destino
        $refs = [int](Sql-Valor $csDestino "SELECT COUNT(*) FROM sys.foreign_keys WHERE referenced_object_id = OBJECT_ID($objLit)")
        if ($refs -eq 0) {
            Escribir "Vaciando $obj en el destino (TRUNCATE)..."
            Sql-Ejecutar $csDestino "TRUNCATE TABLE $obj"
            $borrarAntes = $false
        }
        else {
            Escribir "La tabla tiene $refs FKs que la referencian: cada rango se borra antes de copiarse." 'Yellow'
            $borrarAntes = $true
        }
    }
    else { $borrarAntes = $true }

    # Desactivar el escalamiento de bloqueos para que los rangos no se bloqueen entre si
    $escOriginal = [string](Sql-Valor $csDestino "SELECT lock_escalation_desc FROM sys.tables WHERE object_id = OBJECT_ID($objLit)")
    Sql-Ejecutar $csDestino "ALTER TABLE $obj SET (LOCK_ESCALATION = DISABLE)"
    Escribir "Lock escalation temporalmente en DISABLE (original: $escOriginal)"

    # Columnas (como el script principal)
    $cols = Sql-Tabla $csDestino @"
SELECT c.name FROM sys.columns c
WHERE c.object_id = OBJECT_ID($objLit) AND c.is_computed = 0 AND c.system_type_id <> 189 AND ISNULL(c.generated_always_type, 0) = 0
ORDER BY c.column_id
"@
    $columnas = [string[]]@($cols.Rows | ForEach-Object { [string]$_.name })

    $tareas = New-Object System.Collections.ArrayList
    foreach ($rg in $listaRangos) {
        [void]$tareas.Add(@($rg.Num, $obj, $rg.Where, $columnas, $csOrigen, $csDestino, $BatchSize, $borrarAntes))
    }
    try {
        $res = Invoke-EnParalelo -Bloque $BloqueRango -Tareas $tareas.ToArray() -Hilos $Paralelo -Titulo "Copiando $Tabla por rangos"
    }
    finally {
        try {
            Sql-Ejecutar $csDestino "ALTER TABLE $obj SET (LOCK_ESCALATION = $escOriginal)"
            Escribir "Lock escalation restaurado a $escOriginal"
        }
        catch { Escribir "AVISO: restaura a mano: ALTER TABLE $obj SET (LOCK_ESCALATION = $escOriginal) -> $($_.Exception.Message)" 'Yellow' }
    }

    $filasD = [int64](Sql-Valor $csDestino "SELECT ISNULL(SUM(row_count), 0) FROM sys.dm_db_partition_stats WHERE object_id = OBJECT_ID($objLit) AND index_id IN (0, 1)")
    $fallas = @($res | Where-Object { -not $_.Ok })
    Escribir ("Filas: origen {0:N0} / destino {1:N0}" -f $filasO, $filasD)
    Escribir ("Tiempo: {0:N1} horas" -f ((Get-Date) - $inicio).TotalHours)
    if ($fallas.Count -gt 0) {
        $nums = @($fallas | ForEach-Object { ($_.Etiqueta -replace '\D', '') }) -join ','
        Escribir "Fallaron $($fallas.Count) rangos. Repitelos con: -SoloRangos $nums" 'Red'
    }
    elseif ($filasD -eq $filasO) {
        Escribir "LISTO: $obj copiada completa." 'Green'
        Escribir 'Cuando termine la fase Datos en la otra ventana, ejecuta -Fase Datos otra vez para confirmar (debe saltar todas las tablas) y despues -Fase Finalizar.' 'Green'
    }
    else {
        Escribir 'La cantidad de filas no coincide. Avisame antes de seguir.' 'Red'
    }
}
catch {
    Escribir "SE DETUVO: $($_.Exception.Message)" 'Red'
    exit 1
}
