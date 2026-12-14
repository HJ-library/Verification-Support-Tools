param([Parameter(Mandatory)][string]$Directory)
$ErrorActionPreference = 'Stop'
$folder = (Resolve-Path -LiteralPath $Directory).Path
$manifest = Get-Content -LiteralPath (Join-Path $folder 'build.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$script:passed = 0

function Assert-ExcelValue($Cell, $Expected) {
    $excel.CalculateFull()
    $actual = $sheet.Range($Cell).Value2
    if ([string]$actual -cne [string]$Expected) {
        throw "$($sheet.Name) $Cell expected [$Expected], got [$actual]"
    }
    $script:passed++
}

function Test-FlashCalculator {
    Assert-ExcelValue G11 '복사 가능'
    Assert-ExcelValue F23 "ModbusTCP_Write:`n1,100,6,0x503 4 0x1 0xE018 0 64;"
    Assert-ExcelValue F24 "ModbusTCP_Write:`n1,100,6,0x503 4 0x1 0xE200 0 12;"
    $sheet.Range('B11').Value2 = 32
    Assert-ExcelValue F23 "ModbusTCP_Write:`n1,100,6,0x503 4 0x2 0x0018 0 64;"
    $sheet.Range('C11').Value2 = 3
    Assert-ExcelValue C24 '0x020A00'
    $sheet.Range('B11').Value2 = 39
    Assert-ExcelValue E11 'Area1'
    $sheet.Range('B11').Value2 = 40
    Assert-ExcelValue E11 'Area2'
    $sheet.Range('B11').Value2 = 60
    Assert-ExcelValue F23 ''
    $sheet.Range('B11').Value2 = 30
    $sheet.Range('C11').Value2 = 0
    Assert-ExcelValue F23 ''
    $sheet.Range('C11').Value2 = 1
    $sheet.Range('C16').Value2 = 'N'
    Assert-ExcelValue F24 ''
    $sheet.Range('C17').Value2 = 'Y'
    Assert-ExcelValue F23 ''
    $sheet.Range('E17').Value2 = '0x01E300'
    $sheet.Range('F17').Value2 = 2
    Assert-ExcelValue F25 "ModbusTCP_Write:`n1,100,6,0x503 4 0x1 0xE300 0 2;"
    $sheet.Range('E17').Value2 = '0x01E3FF'
    Assert-ExcelValue F25 ''
    $sheet.Range('C17').Value2 = 'N'
    $sheet.Range('B7').ClearContents() | Out-Null
    Assert-ExcelValue F23 ''
    $sheet.Range('B7').Value2 = 0
    Assert-ExcelValue F23 "ModbusTCP_Write:`n0,100,6,0x503 4 0x1 0xE018 0 64;"
    $sheet.Range('E15').Value2 = '0xFFFF'
    Assert-ExcelValue F23 ''
    $sheet.Range('E15').Value2 = '0x00000000'
    $sheet.Range('B11').Value2 = 0
    Assert-ExcelValue C23 '0x000000'
    $sheet.Range('E15').Value2 = '0xFFFFF018'
    $sheet.Range('B11').Value2 = 1048575
    Assert-ExcelValue G11 '영역 범위 초과'
    $sheet.Range('E15').Value2 = '0xFFF00018'
    $sheet.Range('B11').Value2 = 1048320
    Assert-ExcelValue F23 "ModbusTCP_Write:`n0,100,6,0x503 4 0xFFF0 0x0018 0 64;"
    $sheet.Range('C15').Value2 = 'N'
    Assert-ExcelValue F23 ''
    $sheet.Range('C15').Value2 = 'Y'
    $sheet.Range('E15').Value2 = '0x020018'
    $sheet.Range('B11').Value2 = 32
    $sheet.Range('D7').Value2 = 1536
    Assert-ExcelValue G11 'Sector 용량 초과'
    $sheet.Range('E7').Value2 = 2
    $sheet.Range('C11').Value2 = 2
    Assert-ExcelValue C23 '0x020618'
    $sheet.Range('C19').Value2 = 'Y'
    $sheet.Range('E19').Value2 = '0x020088'
    $sheet.Range('F19').Value2 = 8
    Assert-ExcelValue F27 "ModbusTCP_Write:`n0,100,6,0x503 4 0x2 0x0688 0 8;"
}

function Test-WriteGenerator {
    Assert-ExcelValue G7 '복사 가능'
    Assert-ExcelValue B10 "ModbusTCP_Write:`n1,100,6,0x503 4 0x1 0xE018 0 64;"
    $sheet.Range('D18').ClearContents() | Out-Null
    Assert-ExcelValue B10 ''
    Assert-ExcelValue G18 '오류  누락'
    $sheet.Range('D18').Value2 = '0'
    $sheet.Range('D19').ClearContents() | Out-Null
    Assert-ExcelValue B10 "ModbusTCP_Write:`n1,100,5,0x503 4 0x1 0xE018 0;"
    foreach ($bad in @('0x10000','65536','-1','1.5','0x','1E3','1 2','+1',' 1','1;')) {
        $sheet.Range('D18').Value2 = $bad
        Assert-ExcelValue B10 ''
    }
    $sheet.Range('D14:D133').ClearContents() | Out-Null
    Assert-ExcelValue B10 ''
    $sheet.Range('D14').Value2 = '0xFFFF'
    $sheet.Range('C7').Value2 = 65535
    Assert-ExcelValue B10 "ModbusTCP_Write:`n1,65535,1,0xFFFF;"
    $sheet.Range('D15').Value2 = '0'
    Assert-ExcelValue B10 ''
    $sheet.Range('C7').Value2 = 0
    $sheet.Range('D14:D133').Value2 = '0xFFFF'
    Assert-ExcelValue D7 120
    Assert-ExcelValue B10 ("ModbusTCP_Write:`n1,0,120," + ((@('0xFFFF') * 120) -join ' ') + ';')
    if (!$sheet.ProtectContents -or !$sheet.Range('D134').Locked -or $sheet.Range('D133').Locked) {
        throw 'Invalid input boundary'
    }
    $script:passed++
}

$excel = New-Object -ComObject Excel.Application
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    foreach ($key in @('efst','mtst')) {
        $file = $manifest.files.$key
        if (!$file) { continue }
        $path = Join-Path $folder $file.name
        if ((Get-FileHash -LiteralPath $path).Hash -ne $file.sha256) { throw 'SHA-256 mismatch' }
        $book = $excel.Workbooks.Open($path, 0, $true)
        try {
            $sheet = $book.Worksheets.Item('History')
            Assert-ExcelValue B7 $file.version
            $sheet = $book.Worksheets.Item(1)
            if ($key -eq 'efst') { Test-FlashCalculator } else { Test-WriteGenerator }
        } finally {
            $book.Close($false)
        }
    }
    if (!$script:passed) { throw 'No workbooks tested' }
    Write-Output "Excel $($excel.Version) build $($excel.Build) PASS $script:passed"
} finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}
