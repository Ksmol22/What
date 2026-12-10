<#
 Comparar_Codigo.ps1
 Compara el codigo de procedimientos, vistas, funciones y triggers entre la
 base 2022 y la 2019, objeto por objeto. Solo LEE las dos bases.

 Clasifica cada objeto en:
   IGUAL          - texto identico
   FORMATO        - igual si se ignoran espacios, saltos de linea y mayusculas
   ENCABEZADO     - solo cambia el inicio (CREATE ... nombre), el cuerpo es igual
   DISTINTO       - el cuerpo cambia: hay que revisarlo

 Uso:
   powershell -ExecutionPolicy Bypass -File .\Comparar_Codigo.ps1
#>
param(
    [string]$Origen = 'BSNCP52DB',
    [string]$Destino = 'BSNCP52DB\MSSQLSERVER19',
    [string]$BaseDatos = 'BancoSantanderBiz',
    [string]$Salida = 'D:\Migracion\comparacion_codigo.txt'
)
$ErrorActionPreference = 'Stop'

function Leer([string]$Servidor) {
    $cs = "Server=$Servidor;Database=$BaseDatos;Integrated Security=SSPI;Application Name=ComparaCodigo;Pooling=false"
    $cn = New-Object System.Data.SqlClient.SqlConnection $cs
    $h = @{}
    try {
        $cn.Open()
        $cmd = $cn.CreateCommand()
        $cmd.CommandTimeout = 0
        $cmd.CommandText = @"
SELECT ISNULL(OBJECT_SCHEMA_NAME(m.object_id) + '.', '') + OBJECT_NAME(m.object_id) AS n, m.definition
FROM sys.sql_modules m JOIN sys.objects o ON o.object_id = m.object_id
WHERE o.is_ms_shipped = 0
"@
        $r = $cmd.ExecuteReader()
        while ($r.Read()) {
            $def = if ($r.IsDBNull(1)) { '' } else { $r.GetString(1) }
            $h[$r.GetString(0)] = $def
        }
        $r.Close()
    }
    finally { $cn.Dispose() }
    return $h
}

function Normalizar([string]$t) { ($t -replace '\s+', '').ToLowerInvariant() }

$o = Leer $Origen
$d = Leer $Destino
$lineas = New-Object System.Collections.ArrayList
$cuenta = @{ IGUAL = 0; FORMATO = 0; ENCABEZADO = 0; DISTINTO = 0; FALTA = 0 }

foreach ($n in ($o.Keys | Sort-Object)) {
    if (-not $d.ContainsKey($n)) { $cuenta.FALTA++; [void]$lineas.Add("FALTA EN 2019: $n"); continue }
    $a = $o[$n]; $b = $d[$n]
    if ($a -ceq $b) { $cuenta.IGUAL++; continue }
    $na = Normalizar $a; $nb = Normalizar $b
    if ($na -eq $nb) { $cuenta.FORMATO++; continue }
    # prefijo y sufijo comunes
    $p = 0; $max = [math]::Min($na.Length, $nb.Length)
    while ($p -lt $max -and $na[$p] -eq $nb[$p]) { $p++ }
    $s = 0
    while ($s -lt ($max - $p) -and $na[$na.Length - 1 - $s] -eq $nb[$nb.Length - 1 - $s]) { $s++ }
    $finO = $na.Length - $s
    $finD = $nb.Length - $s
    if ($finO -le 300 -and $finD -le 300) {
        $cuenta.ENCABEZADO++
        [void]$lineas.Add("ENCABEZADO: $n")
        [void]$lineas.Add("   2022: " + $na.Substring(0, [math]::Min(120, $na.Length)))
        [void]$lineas.Add("   2019: " + $nb.Substring(0, [math]::Min(120, $nb.Length)))
    }
    else {
        $cuenta.DISTINTO++
        $ini = [math]::Max(0, $p - 40)
        [void]$lineas.Add("DISTINTO: $n  (primera diferencia en el caracter $p, sin espacios)")
        [void]$lineas.Add("   2022: ..." + $na.Substring($ini, [math]::Min(160, $na.Length - $ini)))
        [void]$lineas.Add("   2019: ..." + $nb.Substring($ini, [math]::Min(160, $nb.Length - $ini)))
    }
}
foreach ($n in $d.Keys) { if (-not $o.ContainsKey($n)) { [void]$lineas.Add("SOBRA EN 2019: $n") } }

$resumen = "Objetos: {0}.  IGUAL {1} | FORMATO {2} | ENCABEZADO {3} | DISTINTO {4} | FALTA {5}" -f $o.Count, $cuenta.IGUAL, $cuenta.FORMATO, $cuenta.ENCABEZADO, $cuenta.DISTINTO, $cuenta.FALTA
Set-Content -Path $Salida -Value (@($resumen, '') + $lineas)
Write-Host $resumen -ForegroundColor Cyan
if ($cuenta.DISTINTO -eq 0 -and $cuenta.FALTA -eq 0) {
    Write-Host 'El cuerpo del codigo es igual en todos los objetos.' -ForegroundColor Green
}
else {
    Write-Host "Hay objetos con cuerpo distinto. Detalle en $Salida" -ForegroundColor Red
    $lineas | Where-Object { $_ -like 'DISTINTO*' -or $_ -like '   20*' } | Select-Object -First 12 | ForEach-Object { Write-Host $_ }
}
Write-Host "Detalle completo: $Salida"
