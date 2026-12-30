# Oeffnet die Mappe in Excel, rechnet neu, meldet Fehlerwerte und ungueltige Namen.
# -Speichern legt die berechneten Werte in der Datei ab (noetig fuer Vorschau und Geschuetzte Ansicht).
param([string]$Path = "$PSScriptRoot\SolvII_SF_Modell.xlsx", [switch]$Speichern)
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open((Resolve-Path $Path).Path, 0, (-not $Speichern))
    $xl.CalculateFullRebuild()
    $errors = @(); $formulas = 0
    foreach ($ws in $wb.Worksheets) {
        # SpecialCells statt Zelle fuer Zelle: -4123 = Formeln, 16 = nur Fehlerwerte
        try { $formulas += $ws.UsedRange.SpecialCells(-4123).Count } catch {}
        try { foreach ($c in $ws.UsedRange.SpecialCells(-4123, 16).Cells) { $errors += "$($ws.Name)!$($c.Address(0,0)) $($c.Text) $($c.Formula)" } } catch {}
    }
    $bad = @($wb.Names | Where-Object { $_.RefersTo -like '*#REF*' } | ForEach-Object Name)
    "Blaetter: $($wb.Worksheets.Count)  Namen: $($wb.Names.Count)  Formeln: $formulas"
    "Fehlerwerte: $($errors.Count)"; $errors | Select-Object -First 30
    "Namen mit #BEZUG: $($bad.Count)"
    "Checks Gesamtstatus: $($wb.Worksheets.Item('Checks').Range('B3').Text)"
    $wb.Worksheets.Item('Checks').Range('chk_Status').Offset(0,-1).Resize($wb.Names.Item('chk_Status').RefersToRange.Rows.Count,2).Rows | ForEach-Object { "  $($_.Cells.Item(1,1).Text): $($_.Cells.Item(1,2).Text)" }
    if ($Speichern) { $wb.Worksheets.Item(1).Activate(); $wb.Save() }
    $wb.Close($false)
}
finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
