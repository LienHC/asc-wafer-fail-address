param(
    [string]$Workbook = (Join-Path $PSScriptRoot '../templates/Address Data Auto output - TNO by WT_v1.5.xlsm')
)
$ErrorActionPreference = 'Stop'
$app = $null
$book = $null
$result = $null
$temp = Join-Path ([IO.Path]::GetTempPath()) ('tno-' + [guid]::NewGuid().ToString('N').Substring(0, 8))

function Check($ok, [string]$message) {
    if (-not $ok) { throw $message }
}

function New-ASC([string]$path, [string[]]$records) {
    $text = (@('LOT=TEST01', 'WNO=1', 'STEP=1', 'Program=VER_AB') + $records) -join [Environment]::NewLine
    [IO.File]::WriteAllText($path, $text, [Text.Encoding]::ASCII)
}

try {
    $null = New-Item -ItemType Directory -Path $temp
    $wt1 = Join-Path $temp 'TEST01_WT1.asc'
    $wt2 = Join-Path $temp 'TEST01_WT2.asc'
    $longA = '12345678901234567'
    $longB = '12345678901234568'
    $splitTNO = '31415926535897932384' * 9
    $wt1Records = @(
        'Tno=999 > [2,999,1,2,0,3,0,0,]',
        'Tno=0001000 > [2,+1000,1,2,0,3,0,0,]',
        'Tno=1990 > [2,1990,1,2,0,3,0,0,]',
        'Tno=2147483648 > [2,2147483648,1,2,0,3,0,0,]',
        "Tno=$longA > [2,$longA,1,2,0,3,0,0,]",
        "Tno=$longA > [2,$longB,1,2,0,3,0,0,]",
        'Tno=0001000 X=1 Y=2 CATLST: 00100',
        "Tno=$longA X=1 Y=2 CATLST: 10000"
    )
    New-ASC $wt1 $wt1Records
    # Start the 180-digit header 160 bytes before the reader's chunk boundary.
    $lineBreak = [Environment]::NewLine
    $prefix = [IO.File]::ReadAllText($wt1, [Text.Encoding]::ASCII) + $lineBreak
    $padding = 262144 - 160 - $prefix.Length
    $record = $lineBreak + (' ' * ($padding - $lineBreak.Length)) + $lineBreak + "Tno=$splitTNO > [2,$splitTNO,1,2,0,3,0,0,]"
    [IO.File]::AppendAllText($wt1, $record + [Environment]::NewLine, [Text.Encoding]::ASCII)
    New-ASC $wt2 @(
        'Tno=1000 > [2,1000,1,2,0,3,0,0,]',
        "Tno=$longB > [2,$longB,1,2,0,3,0,0,]",
        'Tno=1000 X=1 Y=2 CATLST: 00010'
    )

    $app = New-Object -ComObject Excel.Application
    $app.Visible = $false
    $app.DisplayAlerts = $false
    $book = $app.Workbooks.Open((Resolve-Path $Workbook).Path, 0, $false)
    $cfg = $book.Worksheets.Item('Config')
    $cfg.UsedRange.Columns.Item(1).ClearContents()
    $cfg.Range('A1').Value2 = 'TNO'
    $tnos = (990..1990) + @([double]2147483648, $longA, $longB, $splitTNO)
    $values = New-Object 'object[,]' $tnos.Count,2
    for ($i = 0; $i -lt $tnos.Count; $i++) {
        $values[$i,0] = if ($tnos[$i] -is [string]) { $tnos[$i] } else { [double]$tnos[$i] }
    }
    $values[1002,1] = 'Exact long TNO label'
    $cfg.Range('B2:B1006').ClearContents()
    $cfg.Range('A1004:A1006').NumberFormat = '@'
    $cfg.Range('A2:B1006').Value2 = $values
    $importer = $book.VBProject.VBComponents.Item('ImportFailAddresses').CodeModule
    $fixtureSource = @'
Public Function TestExportTNOs(ByVal first As String, ByVal second As String) As String
    Dim paths As New Collection
    paths.Add first
    paths.Add second
    TestExportTNOs = RunASCBatchFiles(paths)
End Function
'@
    $importer.InsertLines($importer.CountOfLines + 1, [Environment]::NewLine + $fixtureSource)
    $status = $app.Run("'" + $book.Name + "'!TestExportTNOs", $wt1, $wt2)
    Check ($status -like 'Exported files: 1*') "Batch export failed. $status"
    $out = @(Get-ChildItem -Path $temp -Recurse -Filter '*.xlsm' -File)
    Check ($out.Count -eq 1) 'Expected one wafer workbook'
    $result = $app.Workbooks.Open($out[0].FullName, 0, $true)
    Check ($result.Worksheets.Count -eq 2) 'Expected only WT1 and WT2 tabs'
    $one = $result.Worksheets.Item('#01WT1')
    $two = $result.Worksheets.Item('#01WT2')
    Check ($one.Cells.Item(1,16).Value2 -eq 999 -and $one.Cells.Item(2,16).Value2 -eq 1) 'Legacy TNO 999 failed'
    Check ($one.Cells.Item(1,17).Value2 -eq 1000 -and $one.Cells.Item(2,17).Value2 -eq 1) 'TNO 1000 normalization failed'
    Check ($one.Cells.Item(1,1007).Value2 -eq 1990 -and $one.Cells.Item(2,1007).Value2 -eq 1) 'Config rows past row 901 were omitted'
    Check ($one.Cells.Item(1,1008).Value2 -eq [double]2147483648 -and $one.Cells.Item(2,1008).Value2 -eq 1) 'TNO beyond VBA Long failed'
    Check ($one.Cells.Item(1,1009).Value2 -is [string] -and $one.Cells.Item(1,1009).Value2 -ceq $longA) 'Long TNO header lost digits'
    Check ($one.Cells.Item(1,1009).Comment.Text() -eq 'Exact long TNO label') 'Long TNO item label missing'
    Check ($one.Cells.Item(2,1009).Value2 -eq 1 -and $null -eq $one.Cells.Item(2,1010).Value2) 'The mismatched address mapped to the wrong TNO'
    Check ($one.Cells.Item(1,1011).Value2 -ceq $splitTNO -and $one.Cells.Item(2,1011).Value2 -eq 1) 'Split ASC header lost the long TNO'
    Check ($two.Cells.Item(1,1010).Value2 -ceq $longB -and $two.Cells.Item(2,1010).Value2 -eq 1 -and $null -eq $two.Cells.Item(2,1009).Value2) 'WT2 long TNO did not stay separate'
    Check ($one.Cells.Item(2,1012).Value2 -eq 3 -and $two.Cells.Item(2,1012).Value2 -eq 4) 'WT-specific BL=1 Cat changed'
    Write-Output 'PASS native Excel export of 1005 configured TNOs, including 16+ digit text IDs, split ASC headers and WT-specific fail flags.'
} finally {
    if ($null -ne $result) { $result.Close($false) }
    if ($null -ne $book) { $book.Close($false) }
    if ($null -ne $app) { $app.Quit() }
    if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Recurse -Force }
}
