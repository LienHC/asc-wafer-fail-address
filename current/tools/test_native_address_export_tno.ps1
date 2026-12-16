param(
    [string]$Workbook = (Join-Path $PSScriptRoot '../templates/Address Data Auto output_v1.10.xlsm')
)
$ErrorActionPreference = 'Stop'
$app = $null
$book = $null
$result = $null
$temp = Join-Path ([IO.Path]::GetTempPath()) ('address-' + [guid]::NewGuid().ToString('N').Substring(0, 8))

function Check($ok, [string]$message) {
    if (-not $ok) { throw $message }
}

function FbcRecord([string]$TNO, [int]$Count) {
    "Tno=$TNO X=1 Y=2 FBC BY BLK=$Count " + ('0 ' * 255)
}

function Write-ASC([string]$Path, [int]$Step, [string[]]$Records) {
    $text = (@('LOT=TEST01', 'WNO=1', "STEP=$Step", 'Program=VER_AB') + $Records) -join [Environment]::NewLine
    [IO.File]::WriteAllText($Path, $text, [Text.Encoding]::ASCII)
}

try {
    $null = New-Item -ItemType Directory -Path $temp
    $wt1 = Join-Path $temp 'TEST01_WT1.asc'
    $wt2 = Join-Path $temp 'TEST01_WT2.asc'
    $longA = '12345678901234567'
    $longB = '12345678901234568'
    Write-ASC $wt1 1 @(
        'Tno=0001000 X=1 Y=2 CATLST: 00100',
        'Tno=1000 > [2,+1000,1,2,0,3,0,0,]',
        (FbcRecord '999' 1),
        'Tno=999 > [2,999,1,2,0,3,0,0,]',
        (FbcRecord '2147483648' 1),
        'Tno=2147483648 > [2,2147483648,1,2,0,3,0,0,]',
        (FbcRecord '2000' 0),
        'Tno=2000 > [2,2000,1,2,0,3,0,0,]',
        (FbcRecord $longA 2),
        "Tno=$longA > [2,$longA,1,2,0,3,0,0,]"
    )
    Write-ASC $wt2 2 @(
        'Tno=1000 X=1 Y=2 CATLST: 00010',
        (FbcRecord $longB 1),
        "Tno=$longB > [2,$longB,1,2,0,3,0,0,]"
    )

    $app = New-Object -ComObject Excel.Application
    $app.Visible = $false
    $app.DisplayAlerts = $false
    $book = $app.Workbooks.Open((Resolve-Path $Workbook).Path, 0, $false)
    $cfg = $book.Worksheets.Item('Config')
    $cfg.Range('A2:G' + $cfg.Rows.Count).ClearContents()
    $cfg.Range('K12').Value2 = 'First Fail Cat'
    $cfg.Range('A2').Value2 = [double]999
    $cfg.Range('A3').Value2 = [double]2147483648
    $functions = (1000..2000) + @($longA, $longB)
    $values = New-Object 'object[,]' $functions.Count,4
    for ($i = 0; $i -lt $functions.Count; $i++) {
        $values[$i,0] = if ($functions[$i] -is [string]) { $functions[$i] } else { [double]$functions[$i] }
    }
    $values[1001,1] = 'Long function'
    $values[1001,2] = [double]1.2
    $values[1001,3] = [double]9
    $cfg.Range('D1003:D1004').NumberFormat = '@'
    $cfg.Range('D2:G1004').Value2 = $values

    $code = $book.VBProject.VBComponents.Item('ImportFailAddresses').CodeModule
    $fixture = @'
Public Function TestExportTNOs(ByVal first As String, ByVal second As String) As String
    Dim paths As New Collection
    paths.Add first
    paths.Add second
    TestExportTNOs = RunASCBatchFiles(paths)
End Function
'@
    $code.InsertLines($code.CountOfLines + 1, [Environment]::NewLine + $fixture)
    $status = $app.Run("'" + $book.Name + "'!TestExportTNOs", $wt1, $wt2)
    Check ($status -like 'Exported files: 1*') "Batch export failed. $status $($cfg.Range('O5').Value2)"
    $exports = @(Get-ChildItem -Path $temp -Recurse -Filter '*.xlsm' -File)
    Check ($exports.Count -eq 1) 'Expected one wafer workbook'
    $result = $app.Workbooks.Open($exports[0].FullName, 0, $true)
    $address = $result.Worksheets.Item('Fail Address')
    $fbc = $result.Worksheets.Item('Fail BLK')
    $map = $result.Worksheets.Item('Cat Wafer Map')
    Check ($address.Cells.Item(2,9).Value2 -eq 1 -and $address.Cells.Item(2,11).Value2 -eq 1) 'TNO 999 or 1000 was not imported'
    Check ($address.Cells.Item(2,10).Value2 -eq 1 -and $address.Cells.Item(2,1011).Value2 -eq 1) 'TNO above Long or a late Config row was lost'
    Check ($address.Cells.Item(1,1012).Comment.Text() -like "*TNO=$longA" -and $address.Cells.Item(2,1012).Value2 -eq 1) 'WT1 long TNO fail or metadata lost'
    Check ($address.Cells.Item(1,1012).Value2 -like '*Long function*' -and $address.Cells.Item(2,8).Value2 -eq 9) 'Long Function TNO label or BL=0 classification lost'
    Check ($null -eq $address.Cells.Item(2,1013).Value2 -and $address.Cells.Item(2,2018).Value2 -eq 1) 'WT2 long TNO was mixed with WT1'
    Check ($fbc.Cells.Item(2,1009).Comment.Text() -like "*TNO=$longA" -and $fbc.Cells.Item(3,1009).Value2 -eq 2) 'WT1 long TNO FBC failed'
    Check ($fbc.Cells.Item(2,2013).Comment.Text() -like "*TNO=$longB" -and $fbc.Cells.Item(2,2013).Value2 -is [string] -and $fbc.Cells.Item(2,2013).Value2 -ceq $longB -and $fbc.Cells.Item(3,2013).Value2 -eq 1) 'WT2 long TNO FBC failed'

    # Run the copied Cat Map document module's own drilldown against the reopened result.
    $mapCode = $result.VBProject.VBComponents.Item($map.CodeName).CodeModule
    $testChip = @'
Public Sub TestOpenChip()
    OpenChip 1, 2, "B5"
End Sub
'@
    $mapCode.InsertLines($mapCode.CountOfLines + 1, [Environment]::NewLine + $testChip)
    $bridge = $result.VBProject.VBComponents.Add(1)
    $bridge.CodeModule.AddFromString("Public Sub TestWaferDetails()" + [Environment]::NewLine +
        "    " + $map.CodeName + ".TestOpenChip" + [Environment]::NewLine + "End Sub")
    $null = $app.Run("'" + $result.Name + "'!TestWaferDetails")
    $detail = $result.Worksheets.Item('Chip Fail Details')
    $matches = @{}
    $last = $detail.Cells.Item($detail.Rows.Count, 10).End(-4162).Row
    for ($row = 5; $row -le $last; $row++) {
        $tno = $detail.Cells.Item($row, 11).Value2
        if ($tno -is [string]) {
            $key = [string]$detail.Cells.Item($row, 10).Value2 + '|' + $tno
            $matches[$key] = $detail.Cells.Item($row, 17).Value2
        }
    }
    Check ($matches["WT1|$longA"] -eq 'Partial Address' -and $matches["WT2|$longB"] -eq 'Match') 'Drilldown lost the exact TNO or its coverage status'
    Write-Output 'PASS native v1.10 export and drilldown with more than 1,000 TNOs, four-digit and text IDs, and WT-specific FBC.'
} finally {
    if ($null -ne $result) { $result.Close($false) }
    if ($null -ne $book) { $book.Close($false) }
    if ($null -ne $app) { $app.Quit() }
    if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Recurse -Force }
}
