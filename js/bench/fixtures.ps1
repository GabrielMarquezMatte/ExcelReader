# Has Excel itself save the workbooks to read, so that no library reads its own output.
$ErrorActionPreference = 'Stop'
$fixtures = Join-Path $PSScriptRoot 'fixtures'
New-Item -ItemType Directory -Force $fixtures | Out-Null
$seed = Join-Path $fixtures 'seed.xlsx'
node (Join-Path $PSScriptRoot 'seed.mjs') $seed
if ($LASTEXITCODE -ne 0) {
    throw 'Writing the seed workbook failed.'
}

$excel = New-Object -ComObject Excel.Application
try {
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Open($seed)
    $formats = [ordered]@{ xlsx = 51; xlsb = 50; xls = 56 }
    foreach ($format in $formats.Keys) {
        $workbook.SaveAs((Join-Path $fixtures "bench.$format"), $formats[$format])
    }
    $workbook.Close($false)
}
finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
