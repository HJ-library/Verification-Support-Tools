param([Parameter(Mandatory)][string]$Directory)
$ErrorActionPreference = 'Stop'
$folder = (Resolve-Path -LiteralPath $Directory).Path
$manifest = Get-Content -LiteralPath (Join-Path $folder 'build.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$script:passed = 0

function Assert-ExcelValue($Cell, $Expected) {
    $excel.Calculate()
    $actual = $sheet.Range($Cell).Value2
    if ([string]$actual -cne [string]$Expected) {
        throw "$($sheet.Name) $Cell expected [$Expected], got [$actual]"
    }
    $script:passed++
}

function Test-SavedCopy {
    $copy = Join-Path ([IO.Path]::GetTempPath()) ("vst-" + [guid]::NewGuid() + ".xlsx")
    if (Test-Path -LiteralPath $copy) { throw 'Temporary file collision' }
    try {
        $book.SaveCopyAs($copy)
        $reopened = $excel.Workbooks.Open($copy, 0, $true)
        try {
            $excel.CalculateFull()
            foreach ($sheet in $reopened.Worksheets) {
                $address = $sheet.UsedRange.Address()
                if ($sheet.Evaluate("SUMPRODUCT(--ISERROR($address))") -ne 0) {
                    throw "Formula error in $($sheet.Name)"
                }
                $script:passed++
            }
            if ($key -eq 'efst') {
                $sheet = $reopened.Worksheets.Item('Batch Generator')
                Assert-ExcelValue I23 "ModbusTCP_Read:`nDemo_B_Flag,1,==;"
                $reopened.Worksheets.Item('Batch Setup').Range('D14').Value2 = 7
                Assert-ExcelValue K23 "ModbusTCP_Read:`nTotal_Alarm_Count,8,==;"
                $sheet = $reopened.Worksheets.Item('TC Generator')
                Assert-ExcelValue K17 "ModbusTCP_Read:`nTotal_Alarm_Count,1,==;"
            } else {
                $sheet = $reopened.Worksheets.Item('Write Generator')
                Assert-ExcelValue B10 "ModbusTCP_Write:`n1,100,6,0x503 4 0x1 0xE018 0 64;"
                $sheet.Range('D19').Value2 = '0'
                Assert-ExcelValue B10 "ModbusTCP_Write:`n1,100,6,0x503 4 0x1 0xE018 0 0;"
            }
        } finally {
            $reopened.Close($false)
        }
    } finally {
        if (Test-Path -LiteralPath $copy) { Remove-Item -LiteralPath $copy }
    }
}

function Test-Batch {
    $sheet = $book.Worksheets.Item('Batch Generator')
    $setup = $book.Worksheets.Item('Batch Setup')
    $grid = $book.Worksheets.Item('Batch Signals')
    $signals = $book.Worksheets.Item('Signals')
    $config = $book.Worksheets.Item('Configuration')
    Assert-ExcelValue B5 'Alarm    20행    복사 가능'
    Assert-ExcelValue B9 -4
    Assert-ExcelValue G12 "External Flash - Defect Alarm Area1`n -  Diagnostics : None`n -  Total Alarm Count  : 0"
    Assert-ExcelValue G13 "External Flash - Defect Alarm Area1`n -  Diagnostics : Demo A`n -  Total Alarm Count  : 1"
    Assert-ExcelValue I13 "ModbusTCP_Read:`nDemo_A_Flag,1,==;"
    Assert-ExcelValue D19 33
    Assert-ExcelValue E19 2
    Assert-ExcelValue I19 "ModbusTCP_Read:`nDemo_B_Flag,0,==;"
    Assert-ExcelValue K23 "ModbusTCP_Read:`nTotal_Alarm_Count,2,==;"
    Assert-ExcelValue B28 5
    Assert-ExcelValue B29 ''
    $setup.Range('D14').Value2 = 99
    Assert-ExcelValue K23 "ModbusTCP_Read:`nTotal_Alarm_Count,100,==;"
    Assert-ExcelValue D19 33
    $signals.Range('B9').Value2 = 'Y'
    $signals.Range('C9').Value2 = 2
    $signals.Range('D9').Value2 = 'Extra_Count'
    $signals.Range('E9').Value2 = 5
    $signals.Range('F9').Value2 = 6
    $grid.Range('E30').Value2 = 'Other_Count'
    $grid.Range('F30').Value2 = 0
    $grid.Range('G30').Value2 = 1
    Assert-ExcelValue K13 "ModbusTCP_Read:`nTotal_Alarm_Count,1,==;`nExtra_Count,6,==;"
    Assert-ExcelValue K19 "ModbusTCP_Read:`nTotal_Alarm_Count,99,==;`nOther_Count,0,==;"
    Assert-ExcelValue K23 "ModbusTCP_Read:`nTotal_Alarm_Count,100,==;`nOther_Count,1,==;"
    $grid.Range('E30').Value2 = 'Total_Alarm_Count'
    Assert-ExcelValue F9 ''
    $grid.Range('E30:G30').ClearContents() | Out-Null
    Assert-ExcelValue K19 "ModbusTCP_Read:`nTotal_Alarm_Count,99,==;`nExtra_Count,5,==;"
    $config.Range('E19').Value2 = 'N'
    Assert-ExcelValue K23 ''
    Assert-ExcelValue J23 ''
    Assert-ExcelValue B28 5
    $config.Range('E19').Value2 = 'Y'
    $setup.Range('G7').Value2 = 3
    Assert-ExcelValue I13 ''
    $setup.Range('G7').Value2 = 1
    Assert-ExcelValue B18 5
    Assert-ExcelValue F19 ''
    $setup.Range('B7').Value2 = 'Dataset 범위'
    $setup.Range('C7').Value2 = 31
    $setup.Range('D7').Value2 = 3
    $setup.Range('E7').Value2 = 32
    $setup.Range('F7').Value2 = 1
    $setup.Range('H7').Value2 = -1
    Assert-ExcelValue B9 -1
    Assert-ExcelValue B10 0
    Assert-ExcelValue H10 "ModbusTCP_Write:`n1,100,6,0x503 4 0x2 0x0018 0 64;"
    Assert-ExcelValue K10 "ModbusTCP_Read:`nTotal_Alarm_Count,1,==;`nExtra_Count,6,==;"
    Assert-ExcelValue D11 ''
    $setup.Range('E7').Value2 = 31
    Assert-ExcelValue H9 ''
    $setup.Range('B7').Value2 = 'Sector 범위'
    $setup.Range('E7').Value2 = 32
    Assert-ExcelValue E9 1
    Assert-ExcelValue E14 3
    Assert-ExcelValue B15 ''
    $setup.Range('H7').Value2 = 5
    Assert-ExcelValue B10 -4
    Assert-ExcelValue I10 "ModbusTCP_Read:`nDemo_B_Flag,0,==;"
    $setup.Range('B7').Value2 = '진단 여러 건'
    $setup.Range('C7').Value2 = 59
    Assert-ExcelValue D9 59
    Assert-ExcelValue D10 40
    Assert-ExcelValue E10 1
    $config.Range('F11').Value2 = 19
    $setup.Range('C7').Value2 = 58
    Assert-ExcelValue F9 ''
    $config.Range('F11').Value2 = 20
    $setup.Range('C7').Value2 = 30
    $setup.Range('D7').Value2 = 1
    $setup.Range('C15:C76').Value2 = 'Demo C'
    $setup.Range('D15:D76').Value2 = 2
    $setup.Range('E15:E76').Value2 = 'Demo_C_Flag'
    $setup.Range('G7').Value2 = 64
    Assert-ExcelValue C38 'Area1'
    Assert-ExcelValue C39 'Area2'
    Assert-ExcelValue D98 59
    Assert-ExcelValue E98 3
    Assert-ExcelValue D99 40
    Assert-ExcelValue E99 1
    Assert-ExcelValue D648 43
    Assert-ExcelValue E648 1
    Assert-ExcelValue I648 "ModbusTCP_Read:`nDemo_C_Flag,1,==;"
    $setup.Range('G7').Value2 = 65
    Assert-ExcelValue I648 ''
    Assert-ExcelValue F9 ''
}

function Test-FlashCalculator {
    $config = $book.Worksheets.Item('Configuration')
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
    $config.Range('E19').Value2 = 'N'
    Assert-ExcelValue F24 ''
    $config.Range('E20').Value2 = 'Y'
    Assert-ExcelValue F23 ''
    $config.Range('F20').Value2 = '0x01E300'
    $config.Range('G20').Value2 = 2
    Assert-ExcelValue F25 "ModbusTCP_Write:`n1,100,6,0x503 4 0x1 0xE300 0 2;"
    $config.Range('F20').Value2 = '0x01E3FF'
    Assert-ExcelValue F25 ''
    $config.Range('E20').Value2 = 'N'
    $config.Range('B7').ClearContents() | Out-Null
    Assert-ExcelValue F23 ''
    $config.Range('B7').Value2 = 0
    Assert-ExcelValue F23 "ModbusTCP_Write:`n0,100,6,0x503 4 0x1 0xE018 0 64;"
    $config.Range('F18').Value2 = '0xFFFF'
    Assert-ExcelValue F23 ''
    $config.Range('F18').Value2 = '0x00000000'
    $sheet.Range('B11').Value2 = 0
    Assert-ExcelValue C23 '0x000000'
    $config.Range('F18').Value2 = '0xFFFFF018'
    $sheet.Range('B11').Value2 = 1048575
    Assert-ExcelValue G11 '영역 범위 초과'
    $config.Range('F18').Value2 = '0xFFF00018'
    $sheet.Range('B11').Value2 = 1048320
    Assert-ExcelValue F23 "ModbusTCP_Write:`n0,100,6,0x503 4 0xFFF0 0x0018 0 64;"
    $config.Range('E18').Value2 = 'N'
    Assert-ExcelValue F23 ''
    $config.Range('E18').Value2 = 'Y'
    $config.Range('F18').Value2 = '0x020018'
    $sheet.Range('B11').Value2 = 32
    $config.Range('C11').Value2 = 1536
    Assert-ExcelValue G11 'Sector 용량 초과'
    $config.Range('D11').Value2 = 2
    $sheet.Range('C11').Value2 = 2
    Assert-ExcelValue C23 '0x020618'
    $config.Range('E22').Value2 = 'Y'
    $config.Range('F22').Value2 = '0x020088'
    $config.Range('G22').Value2 = 8
    Assert-ExcelValue F27 "ModbusTCP_Write:`n0,100,6,0x503 4 0x2 0x0688 0 8;"
}

function Test-FlashTC {
    $sheet = $book.Worksheets.Item('TC Generator')
    $calc = $book.Worksheets.Item('Address Calculator')
    $signals = $book.Worksheets.Item('Signals')
    Assert-ExcelValue B9 '복사 가능'
    Assert-ExcelValue B13 '-4'
    Assert-ExcelValue B22 '5'
    Assert-ExcelValue F13 "Request Read External Flash - Defect Alarm Area1`n -  Sector  : 30`n -  Dataset : 1"
    Assert-ExcelValue G16 "External Flash - Defect Alarm Area1`n -  Diagnostics : None`n -  Total Alarm Count  : 0"
    Assert-ExcelValue G17 "External Flash - Defect Alarm Area1`n -  Diagnostics : Demo`n -  Total Alarm Count  : 1"
    Assert-ExcelValue I16 "ModbusTCP_Read:`nDemo_Flag,0,==;"
    Assert-ExcelValue I17 "ModbusTCP_Read:`nDemo_Flag,1,==;"
    Assert-ExcelValue H17 "ModbusTCP_Write:`n1,100,6,0x503 4 0x1 0xF418 0 64;"
    Assert-ExcelValue J19 "ModbusTCP_Write:`n1,100,6,0x503 4 0x2 0x0200 0 12;"
    Assert-ExcelValue H22 "ModbusTCP_Write:`n1,100,6,0x503 4 0x2 0x1018 0 64;"
    Assert-ExcelValue L17 ''
    $sheet.Range('B7').Value2 = 'Fault2'
    Assert-ExcelValue F13 ''
    $config = $book.Worksheets.Item('Configuration')
    $config.Range('C14').Value2 = 1024
    $config.Range('D14').Value2 = 3
    $config.Range('E14').Value2 = 10
    $config.Range('F14').Value2 = 20
    $config.Range('E33:E34').Value2 = 'Y'
    $config.Range('F33').Value2 = '0x01E018'
    $config.Range('F34').Value2 = '0x01E200'
    $sheet.Range('F7').Value2 = 'DiagX'
    $sheet.Range('G7').Value2 = 12
    Assert-ExcelValue K16 "ModbusTCP_Read:`nTotal_Fault2_Count,12,==;"
    Assert-ExcelValue K17 "ModbusTCP_Read:`nTotal_Fault2_Count,13,==;"
    Assert-ExcelValue G17 "External Flash - Defect Fault2 Area1`n -  Diagnostics : DiagX`n -  Total Fault2 Count  : 13"
    $signals.Range('B9').Value2 = 'Y'
    Assert-ExcelValue H17 ''
    $signals.Range('C9').Value2 = 1
    $signals.Range('D9').Value2 = 'Other_Flag'
    $signals.Range('E9:F9').Value2 = 0
    Assert-ExcelValue I17 "ModbusTCP_Read:`nDemo_Flag,1,==;`nOther_Flag,0,==;"
    $signals.Range('D9').Value2 = 'Demo_Flag'
    Assert-ExcelValue F13 ''
    $signals.Range('D9').Value2 = 'Bad,0,==;'
    Assert-ExcelValue F22 ''
    $signals.Range('D9').Value2 = 'Other_Flag'
    $signals.Range('F9').ClearContents() | Out-Null
    Assert-ExcelValue I17 ''
    $signals.Range('F9').Value2 = 0
    $signals.Range('C9').Value2 = 2
    Assert-ExcelValue K17 "ModbusTCP_Read:`nTotal_Fault2_Count,13,==;`nOther_Flag,0,==;"
    $config.Range('E37').Value2 = 'Y'
    $config.Range('F37').Value2 = '0x01E100'
    $config.Range('G37').Value2 = 2
    Assert-ExcelValue B9 'Signals에서 활성 단계에 검증 신호를 연결하세요.'
    $signals.Range('B26').Value2 = 'Y'
    $signals.Range('C26').Value2 = 5
    $signals.Range('D26').Value2 = 'Individual_Count'
    $signals.Range('E26').Value2 = 4
    $signals.Range('F26').Value2 = 5
    Assert-ExcelValue P17 "ModbusTCP_Write:`n1,100,6,0x503 4 0x1 0xF500 0 2;"
    Assert-ExcelValue Q17 "ModbusTCP_Read:`nIndividual_Count,5,==;"
    $config.Range('E37').Value2 = 'N'
    Assert-ExcelValue P17 ''
    Assert-ExcelValue Q17 ''
    $calc.Range('B11').Value2 = 39
    $calc.Range('C11').Value2 = 3
    Assert-ExcelValue C13 'Area1'
    Assert-ExcelValue C14 'Area2'
    Assert-ExcelValue D14 40
    Assert-ExcelValue E14 1
    $calc.Range('B11').Value2 = 59
    Assert-ExcelValue D13 59
    Assert-ExcelValue D14 40
    Assert-ExcelValue H14 "ModbusTCP_Write:`n1,100,6,0x503 4 0x2 0x8018 0 64;"
    $config.Range('F14').Value2 = 19
    $calc.Range('B11').Value2 = 58
    Assert-ExcelValue H14 ''
    $calc.Range('B11').Value2 = 45
    Assert-ExcelValue B9 '복사 가능'
    $sheet.Range('G7').ClearContents() | Out-Null
    Assert-ExcelValue J17 ''
    $sheet.Range('G7').Value2 = 0
    $sheet.Range('F7').ClearContents() | Out-Null
    Assert-ExcelValue G17 ''
    $sheet.Range('F7').Value2 = 'DiagX'
    Assert-ExcelValue B9 '복사 가능'
    $config.Range('C14').Value2 = 1536
    $config.Range('D14').Value2 = 2
    $calc.Range('C11').Value2 = 1
    Assert-ExcelValue H14 "ModbusTCP_Write:`n1,100,6,0x503 4 0x2 0xD618 0 64;"
    $expected = @('ModbusTCP_Read:', 'Demo_Flag,1,==;')
    foreach ($row in 9..27) {
        $signals.Range("B$row").Value2 = 'Y'
        $signals.Range("C$row").Value2 = 1
        $signals.Range("D$row").Value2 = "Flag_$row"
        $signals.Range("E$row").Value2 = 0
        $signals.Range("F$row").Value2 = 1
        $expected += "Flag_$row,1,==;"
    }
    Assert-ExcelValue B9 'Signals에서 활성 신호 수를 20개 이하로 줄이세요.'
    Assert-ExcelValue I17 ''
    $config.Range('E34').Value2 = 'N'
    Assert-ExcelValue I17 ($expected -join "`n")
    Assert-ExcelValue K17 ''
    $signals.Range('B9:B27').Value2 = 'N'
    Assert-ExcelValue I17 "ModbusTCP_Read:`nDemo_Flag,1,==;"
}

function Test-Configuration {
    $config = $book.Worksheets.Item('Configuration')
    $tc = $book.Worksheets.Item('TC Generator')
    $sheet = $book.Worksheets.Item('Address Calculator')
    $tc.Range('B7').Value2 = 'Warning'
    Assert-ExcelValue F23 ''
    $config.Range('C12').Value2 = 2048
    $config.Range('D12').Value2 = 2
    $config.Range('E12').Value2 = 5
    $config.Range('F12').Value2 = 15
    $config.Range('E23').Value2 = 'Y'
    $config.Range('F23').Value2 = '0x028010'
    $config.Range('G23').Value2 = 16
    Assert-ExcelValue D11 40
    Assert-ExcelValue G11 'Sector 확인'
    $sheet.Range('B11').Value2 = 40
    Assert-ExcelValue F23 "ModbusTCP_Write:`n1,100,6,0x503 4 0x2 0x8010 0 16;"
    Assert-ExcelValue F24 ''
    $sheet = $config
    Assert-ExcelValue D42 59
    Assert-ExcelValue C42 45
    Assert-ExcelValue E42 30
    Assert-ExcelValue F42 3
    $sheet = $book.Worksheets.Item('Address Calculator')
    $tc.Range('B7').Value2 = 'Fault1'
    Assert-ExcelValue F23 ''
    $tc.Range('B7').Value2 = 'Alarm'
    Assert-ExcelValue F23 "ModbusTCP_Write:`n1,100,6,0x503 4 0x2 0x8018 0 64;"
    $tc.Range('B7').Value2 = 'Warning'
    Assert-ExcelValue F23 "ModbusTCP_Write:`n1,100,6,0x503 4 0x2 0x8010 0 16;"
    $config.Range('C12').ClearContents() | Out-Null
    Assert-ExcelValue D7 ''
    Assert-ExcelValue F23 ''
    $config.Range('C12').Value2 = 2048
    $tc.Range('B7').Value2 = '*'
    Assert-ExcelValue F23 ''
    $tc.Range('B7').Value2 = 'Alarm'
    $sheet.Range('B11').Value2 = 30
}

function Test-AddressMap {
    $sheet = $book.Worksheets.Item('Address Map')
    $config = $book.Worksheets.Item('Configuration')
    $tc = $book.Worksheets.Item('TC Generator')
    $calc = $book.Worksheets.Item('Address Calculator')
    Assert-ExcelValue J7 '복사 가능'
    Assert-ExcelValue D7 90
    Assert-ExcelValue E7 120
    Assert-ExcelValue K13 "ModbusTCP_Write:`n1,100,6,0x503 4 0x1 0xE018 0 64;"
    Assert-ExcelValue L19 "ModbusTCP_Write:`n1,100,6,0x503 4 0x2 0x0200 0 12;"
    Assert-ExcelValue C42 'Area1'
    Assert-ExcelValue C43 'Area2'
    Assert-ExcelValue F102 '0x03B818'
    Assert-ExcelValue F103 ''
    Assert-ExcelValue O13 ''
    if (!$sheet.AutoFilterMode -or !$sheet.Protection.AllowFiltering) { throw 'Filter unavailable' }
    $script:passed++
    $calc.Range('B11').Value2 = 0
    Assert-ExcelValue F13 '0x01E018'
    $config.Range('C11').Value2 = 1464
    $config.Range('D11').Value2 = 2
    $config.Range('E11').Value2 = 20
    $config.Range('F11').Value2 = 70
    Assert-ExcelValue D7 180
    Assert-ExcelValue E7 360
    Assert-ExcelValue F14 '0x01E5D0'
    Assert-ExcelValue D43 45
    Assert-ExcelValue D192 119
    Assert-ExcelValue F192 '0x0775D0'
    Assert-ExcelValue L192 "ModbusTCP_Write:`n1,100,6,0x503 4 0x7 0x77B8 0 12;"
    Assert-ExcelValue B193 ''
    $config.Range('E22').Value2 = 'Y'
    $config.Range('F22').Value2 = '0x01E080'
    $config.Range('G22').Value2 = 8
    Assert-ExcelValue O14 "ModbusTCP_Write:`n1,100,6,0x503 4 0x1 0xE638 0 8;"
    $config.Range('E22').Value2 = 'N'
    Assert-ExcelValue O14 ''
    $config.Range('C11').Value2 = 1024
    $config.Range('D11').Value2 = 3
    $config.Range('E11').Value2 = 10
    $config.Range('F11').Value2 = 190
    Assert-ExcelValue G7 2
    Assert-ExcelValue B524 512
    $sheet.Range('F7').Value2 = 2
    Assert-ExcelValue B13 513
    Assert-ExcelValue F13 '0x0C8818'
    Assert-ExcelValue B100 600
    Assert-ExcelValue K100 "ModbusTCP_Write:`n1,100,6,0x503 4 0xE 0x5818 0 64;"
    Assert-ExcelValue K101 ''
    $config.Range('F11').Value2 = 20
    Assert-ExcelValue J7 '페이지 확인'
    Assert-ExcelValue B13 ''
    Assert-ExcelValue K13 ''
    $sheet.Range('F7').Value2 = 1
    $tc.Range('B7').Value2 = 'Fault1'
    Assert-ExcelValue J7 '설정 확인'
    Assert-ExcelValue K13 ''
    $tc.Range('B7').Value2 = 'Warning'
    Assert-ExcelValue K13 "ModbusTCP_Write:`n1,100,6,0x503 4 0x2 0x8010 0 16;"
    Assert-ExcelValue L13 ''
    $tc.Range('B7').Value2 = 'Alarm'
    $calc.Range('B11').Value2 = 30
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
            $excel.CalculateFull()
            $sheet = $book.Worksheets.Item('History')
            Assert-ExcelValue B7 $file.version
            Test-SavedCopy
            $sheet = $book.Worksheets.Item(1)
            if ($key -eq 'efst') {
                Test-Batch
                $book.Close($false)
                $book = $excel.Workbooks.Open($path, 0, $true)
                $excel.CalculateFull()
                $sheet = $book.Worksheets.Item(1)
                Test-FlashCalculator
                $book.Close($false)
                $book = $excel.Workbooks.Open($path, 0, $true)
                $excel.CalculateFull()
                Test-Configuration
                Test-AddressMap
                Test-FlashTC
            } else { Test-WriteGenerator }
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
