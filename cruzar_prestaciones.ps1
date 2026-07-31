$ErrorActionPreference = 'Stop'

$inputFile = (Resolve-Path (Join-Path $PSScriptRoot 'PRESTACIONES PRODUCCION vs SANEADAS.xlsx')).ProviderPath
$outputFile = Join-Path $PSScriptRoot 'PRESTACIONES PRODUCCION CRUZADAS.xlsx'

function Normalize-Text([object]$text) {
    if ($null -eq $text) { return '' }
    $s = [string]$text
    if ([string]::IsNullOrWhiteSpace($s)) { return '' }

    $d = $s.Normalize([Text.NormalizationForm]::FormD)
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $d.ToCharArray()) {
        if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch) -ne [Globalization.UnicodeCategory]::NonSpacingMark) {
            [void]$sb.Append($ch)
        }
    }

    return (($sb.ToString().ToLowerInvariant()) -replace '[^a-z0-9]', '')
}

function Find-CodigoOdiColumn($ws) {
    $xlToLeft = -4159
    $lastCol = $ws.Cells(1, $ws.Columns.Count).End($xlToLeft).Column

    for ($c = 1; $c -le $lastCol; $c++) {
        $headerNorm = Normalize-Text $ws.Cells(1, $c).Value2
        if ($headerNorm -eq 'codigoodi') { return $c }
    }

    for ($c = 1; $c -le $lastCol; $c++) {
        $headerNorm = Normalize-Text $ws.Cells(1, $c).Value2
        if ($headerNorm -like '*codigo*odi*') { return $c }
    }

    throw "No se encontro la columna codigo ODI en la hoja '$($ws.Name)'."
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $wb = $excel.Workbooks.Open($inputFile)

    $wsSaneadas = $wb.Worksheets.Item('PRESTACIONES NUAVAS SANEADAS')
    $wsProd = $wb.Worksheets.Item('PRESTACIONES PRODUCCION')

    $colSaneadas = Find-CodigoOdiColumn $wsSaneadas
    $colProd = Find-CodigoOdiColumn $wsProd

    $xlUp = -4162
    $lastRowS = $wsSaneadas.Cells($wsSaneadas.Rows.Count, $colSaneadas).End($xlUp).Row
    $lastRowP = $wsProd.Cells($wsProd.Rows.Count, $colProd).End($xlUp).Row

    $codesSaneadas = New-Object 'System.Collections.Generic.HashSet[string]'
    for ($r = 2; $r -le $lastRowS; $r++) {
        $code = ([string]$wsSaneadas.Cells($r, $colSaneadas).Value2).Trim()
        if (-not [string]::IsNullOrWhiteSpace($code)) {
            [void]$codesSaneadas.Add($code)
        }
    }

    $countProd = @{}
    for ($r = 2; $r -le $lastRowP; $r++) {
        $code = ([string]$wsProd.Cells($r, $colProd).Value2).Trim()
        if (-not [string]::IsNullOrWhiteSpace($code)) {
            if ($countProd.ContainsKey($code)) {
                $countProd[$code]++
            }
            else {
                $countProd[$code] = 1
            }
        }
    }

    $wsProd.Copy() | Out-Null
    $outWb = $excel.ActiveWorkbook
    $outWs = $outWb.Worksheets.Item(1)

    $xlToLeft = -4159
    $lastColOut = $outWs.Cells(1, $outWs.Columns.Count).End($xlToLeft).Column
    $colExiste = $lastColOut + 1
    $colRepetida = $lastColOut + 2

    $outWs.Cells(1, $colExiste).Value2 = 'EXISTE_EN_SANEADAS'
    $outWs.Cells(1, $colRepetida).Value2 = 'REPETIDA_EN_PRODUCCION'

    for ($r = 2; $r -le $lastRowP; $r++) {
        $code = ([string]$outWs.Cells($r, $colProd).Value2).Trim()
        if (-not [string]::IsNullOrWhiteSpace($code)) {
            if ($codesSaneadas.Contains($code)) {
                $outWs.Cells($r, $colExiste).Value2 = 'X'
            }
            if ($countProd.ContainsKey($code) -and $countProd[$code] -gt 1) {
                $outWs.Cells($r, $colRepetida).Value2 = 'X'
            }
        }
    }

    if (Test-Path $outputFile) {
        Remove-Item $outputFile -Force
    }

    $outWb.SaveAs($outputFile)
    $outWb.Close($true)
    $wb.Close($false)

    Write-Output "Archivo generado: $outputFile"
    Write-Output "Filas analizadas en PRODUCCION: $($lastRowP - 1)"
    Write-Output "Codigos en SANEADAS: $($codesSaneadas.Count)"
}
catch {
    Write-Output "Error: $($_.Exception.Message)"
    throw
}
finally {
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
