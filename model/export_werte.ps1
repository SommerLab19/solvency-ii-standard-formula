# Rechnet Mappen in Excel neu und schreibt die Werte ausgewaehlter Namen als JSON.
param([string]$Manifest, [string]$Out)
$m = Get-Content $Manifest -Raw | ConvertFrom-Json
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$result = @{}
try {
    foreach ($file in $m.files) {
        $wb = $xl.Workbooks.Open($file, 0, $true)
        $xl.CalculateFullRebuild()
        $vals = @{}
        foreach ($n in $m.names) {
            $vals[$n] = @(foreach ($c in $wb.Names.Item($n).RefersToRange.Cells) { $c.Value2 })
        }
        $result[$file] = $vals
        $wb.Close($false)
    }
}
finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
$result | ConvertTo-Json -Depth 5 | Set-Content $Out -Encoding utf8
