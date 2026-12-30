# Estima el tiempo restante de la ejecucion mas reciente de convocatorias.py.
# Uso: powershell -ExecutionPolicy Bypass -File .\estimar_tiempo.ps1

$ultimos = 4   # bloques recientes que se usan para mostrar el ritmo reciente

$log = Get-ChildItem (Join-Path $PSScriptRoot "log") -Filter "ejecucion_*.log" |
    Sort-Object LastWriteTime -Descending | Select-Object -First 1
if (-not $log) { Write-Output "No hay archivos de ejecucion en la carpeta log."; return }

$lineas = Get-Content $log.FullName -Encoding UTF8
Write-Output "Log: $($log.FullName)"

if ($lineas -match "^\[.*\] Listo\.|^Incompletas \(") {
    Write-Output "La ejecucion ya termino."
    return
}

# Fecha de inicio tomada del nombre del archivo: ejecucion_AAAAMMDD_HHMMSS.log
$inicio = [datetime]::ParseExact(($log.BaseName -replace "^ejecucion_", ""), "yyyyMMdd_HHmmss", $null)

$avances = @()
$total = $null
$ultimaHora = $inicio
foreach ($l in $lineas) {
    if ($l -match "^\[(\d{2}):(\d{2}):(\d{2})\]\s+procesadas (\d+)/(\d+)") {
        # Hora completa de la linea: si retrocede respecto a la anterior, cruzo medianoche.
        $hora = $inicio.Date.AddHours([int]$matches[1]).AddMinutes([int]$matches[2]).AddSeconds([int]$matches[3])
        while ($hora -lt $ultimaHora) { $hora = $hora.AddDays(1) }
        $ultimaHora = $hora
        $avances += [pscustomobject]@{
            Hora = $hora
            N = [int]$matches[4]
            Total = [int]$matches[5]
        }
    }
    elseif ($l -match "Por procesar: (\d+)") {
        $total = [int]$matches[1]
    }
}

if ($avances.Count -eq 0) {
    Write-Output "Todavia no hay avance registrado (se escribe cada 25 ofertas)."
    if ($total) { Write-Output "Ofertas por procesar: $total" }
    return
}

$ultimo = $avances[-1]
$total = $ultimo.Total   # el total puede crecer si aparecen puestos hijos

if ($avances.Count -lt 2) {
    Write-Output "Avance: $($ultimo.N)/$total. Se necesitan al menos dos bloques para calcular el ritmo."
    return
}

# Ritmo promedio desde el inicio del procesamiento: mas estable que un tramo corto.
$primero = $avances[0]
$ofertasTotal = $ultimo.N - $primero.N
$segTotal = ($ultimo.Hora - $primero.Hora).TotalSeconds
if ($ofertasTotal -le 0 -or $segTotal -le 0) {
    Write-Output "Avance: $($ultimo.N)/$total. Sin ritmo medible todavia."
    return
}
$porOferta = $segTotal / $ofertasTotal

# Ritmo reciente, solo para comparar.
$muestra = $avances | Select-Object -Last $ultimos
$ofertasReciente = $ultimo.N - $muestra[0].N
$segReciente = ($ultimo.Hora - $muestra[0].Hora).TotalSeconds
$porOfertaReciente = if ($ofertasReciente -gt 0 -and $segReciente -gt 0) { $segReciente / $ofertasReciente } else { $porOferta }

# Termino absoluto: se calcula desde la hora del ultimo avance, no desde la hora de consulta,
# asi el resultado no se corre cada vez que se consulta.
$ahora = Get-Date
$faltan = $total - $ultimo.N
$finAbs = $ultimo.Hora.AddSeconds($faltan * $porOferta)
# Si esa hora ya pasó, el proceso va más lento que el promedio: se recalcula desde ahora.
if ($finAbs -lt $ahora) { $finAbs = $ahora.AddSeconds($faltan * $porOferta) }
$restante = [math]::Max(0, [math]::Round(($finAbs - $ahora).TotalSeconds))
$horas = [math]::Floor($restante / 3600)
$minutos = [math]::Floor(($restante % 3600) / 60)

Write-Output ("Avance: {0}/{1} ({2:P0})" -f $ultimo.N, $total, ($ultimo.N / $total))
Write-Output ("Ritmo promedio: {0:N1} s por oferta (desde el inicio del procesamiento)" -f $porOferta)
Write-Output ("Ritmo reciente: {0:N1} s por oferta (ultimos {1} bloques)" -f $porOfertaReciente, ($muestra.Count - 1))
Write-Output ("Ofertas restantes: {0}" -f $faltan)
Write-Output ("Tiempo restante aproximado: {0} h {1} min" -f $horas, $minutos)
Write-Output ("Terminaria alrededor del: {0:dd/MM/yyyy HH:mm}" -f $finAbs)
