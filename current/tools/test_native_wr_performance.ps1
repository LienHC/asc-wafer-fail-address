param(
 [string]$Workbook=(Join-Path $PSScriptRoot '../templates/SRAM Extra BLK Failure  Analysis_v13.9.xlsm'),
 [string]$Output=(Join-Path ([IO.Path]::GetTempPath()) 'Native_WR_Performance_Test.xlsm')
)
$ErrorActionPreference='Stop';$app=$null;$book=$null
function Check($ok,$message){if(-not $ok){throw $message}}
function Check-ReportTabs {
 $names=@($book.Worksheets | ForEach-Object {$_.Name})
 Check ($names -contains 'Fail Type Summary') 'Fail Type Summary is missing'
 Check ($names -notcontains 'W&R Performance' -and $names -notcontains 'Scan W-R Performance') 'A legacy W/R report tab remains'
}
function Run-Report {
 try{$app.Run("'"+$book.Name+"'!WRTestHarness.BuildReport",$book) | Out-Null}
 catch [System.ArgumentNullException]{if($_.Exception.ParamName -ne 'ptr'){throw}}
}
function Add-Map($wt,$pattern,$x,$category,$value=1) {
 $script:rows.Add(@('Wafer Maps',1,1,$wt,$pattern,[double]$x,[double]0,'Monitor Address Count',$category,'598',[double]$value,'Recorded matches'))
}
function Add-Gray($wt,$pattern,$x) {
 $script:rows.Add(@('Wafer Maps',1,1,$wt,$pattern,[double]$x,[double]0,'Unavailable','','598',$null,'Excluded by Cat'))
}
function Write-Map {
 $index.Range('AG:AR').ClearContents()
 $map=New-Object 'object[,]' $rows.Count,12
 for($r=0;$r -lt $rows.Count;$r++){for($c=0;$c -lt 12;$c++){$map[$r,$c]=$rows[$r][$c]}}
 $index.Cells.Item(2,33).Resize($rows.Count,12).Value2=$map
}
try{
 $app=New-Object -ComObject Excel.Application;$app.Visible=$false;$app.DisplayAlerts=$false;$app.EnableEvents=$false
 $book=$app.Workbooks.Open($Workbook,0,$false)
 # Option Private Module cannot be called through Application.Run after a native
 # Excel save. Use a public bridge in this unsaved test instance only.
 $bridge=$book.VBProject.VBComponents.Add(1)
 $bridge.Name='WRTestHarness'
 $bridge.CodeModule.AddFromString(@'
Public Sub BuildReport(ByVal wb As Workbook)
    WRPerformance.BuildReport wb
End Sub
Public Sub Invalidate(ByVal wb As Workbook)
    WRPerformance.Invalidate wb
End Sub
'@)
 # Exercise migration from the names found in an older saved report.
 $legacy=$book.Worksheets.Item('Fail Type Summary')
 $summaryCodeName=$legacy.CodeName
 $legacy.Name='W&R Performance'
 $legacyScan=$book.Worksheets.Add()
 $legacyScan.Name='Scan W-R Performance'
 $index=$book.Worksheets.Item('Import Index');$loc=$book.Worksheets.Item('Chip Locations')
 $loc.UsedRange.ClearContents()
 for($i=1;$i -le 36;$i++){$loc.Cells.Item($i+1,1).Value2=[double]$i;$loc.Cells.Item($i+1,2).Value2=[double]0}
 for($i=1;$i -le 3;$i++){$loc.Cells.Item($i+1,5).Value2='OK'}
 $index.Range('AA:AD').ClearContents()
 $cats=@(10,11,14,15,16,17)
 for($i=1;$i -le 36;$i++){
   $index.Cells.Item($i+1,27).Value2='WT1'
   $index.Cells.Item($i+1,28).Value2=[double]$i
   $index.Cells.Item($i+1,29).Value2=[double]0
   $index.Cells.Item($i+1,30).Value2=[double]$(if($i -le 6){$cats[$i-1]}elseif($i -eq 36){20}else{1})
 }
 $row=38
 foreach($i in ((1..31)+@(35,36))){
   $index.Cells.Item($row,27).Value2='WT2'
   $index.Cells.Item($row,28).Value2=[double]$i
   $index.Cells.Item($row,29).Value2=[double]0
   $index.Cells.Item($row,30).Value2=[double]$(if($i -eq 1){14}elseif($i -eq 35){16}elseif($i -eq 36){20}else{1})
   $row++
 }
 foreach($i in 5..24){
   $index.Cells.Item($row,27).Value2='WT3'
   $index.Cells.Item($row,28).Value2=[double]$i
   $index.Cells.Item($row,29).Value2=[double]0
   $index.Cells.Item($row,30).Value2=[double]$(if($i -eq 5){11}else{1})
   $row++
 }
 $fbc=$book.Worksheets.Item('FBC by BLK')
 $fbc.Range('A2:D'+$fbc.Rows.Count).ClearContents()
 # WT2 X33 has FBC with no CATLST, WT2 X35 has FBC but fails DC.
 $fbcRows=New-Object 'object[,]' 3,4
 for($r=0;$r -lt 3;$r++){
   $fbcRows[$r,0]='WT2';$fbcRows[$r,1]=[double](598+$r)
   $fbcRows[$r,2]=[double]$(if($r -eq 2){35}else{33});$fbcRows[$r,3]=[double]0
 }
 $fbc.Range('A2:D4').Value2=$fbcRows
 $index.Cells.Item(5,10).Value2='FAX7680T0';$index.Cells.Item(5,11).Value2=[double]1
 $index.Range('AT:BA').ClearContents()
 $panels=New-Object 'System.Collections.Generic.List[object]'
 foreach($pattern in @('Scan','March')){
  foreach($phase in 1..3){$panels.Add(@('Wafer Maps','QUAD',('WT'+$phase),$pattern,1,1,1,1))}
 }
 $panel=New-Object 'object[,]' $panels.Count,8
 for($r=0;$r -lt $panels.Count;$r++){for($c=0;$c -lt 8;$c++){$panel[$r,$c]=$panels[$r][$c]}}
 $index.Cells.Item(2,46).Resize($panels.Count,8).Value2=$panel
 $script:rows=New-Object 'System.Collections.Generic.List[object]'
 foreach($x in 7..21){Add-Map 'WT1' 'Scan' $x 'Write Fail' 99}
 foreach($x in 18..32){Add-Map 'WT1' 'Scan' $x 'Read Fail'}
 foreach($x in 20..22){Add-Map 'WT1' 'Scan' $x 'Write&Read Fail'}
 Add-Map 'WT1' 'Scan' 7 'Write Fail' 1000
 Add-Map 'WT1' 'Scan' 33 'Write Fail' 0
 foreach($x in 1..6){Add-Map 'WT1' 'Scan' $x 'Write Fail' 500}
 foreach($x in 1..6){Add-Gray 'WT1' 'Scan' $x}
 Add-Gray 'WT1' 'Scan' 36
 foreach($x in @(1,35,36)){Add-Gray 'WT2' 'Scan' $x}
 Add-Gray 'WT2' 'Scan' 35
 Add-Map 'WT2' 'Scan' 7 'No monitor item Fail'
 foreach($mode in @('Write Fail','Read Fail','Write&Read Fail')){
  Add-Map 'WT2' 'Scan' 7 $mode
  Add-Map 'WT2' 'Scan' 35 $mode
 }
 Add-Map 'WT2' 'Scan' 2 'Write Fail'
 Add-Map 'WT2' 'Scan' 9 'Write Fail'
 Add-Map 'WT2' 'Scan' 9 'Read Fail'
 Add-Map 'WT2' 'Scan' 10 'Write Fail'
 Add-Map 'WT2' 'Scan' 10 'Write&Read Fail'
 Add-Map 'WT2' 'Scan' 11 'Read Fail'
 Add-Map 'WT2' 'Scan' 11 'Write&Read Fail'
 Add-Map 'WT2' 'Scan' 32 'Write Fail'
 Add-Map 'WT3' 'Scan' 8 'Read Fail'
 Add-Map 'WT3' 'March' 8 'Read Fail'
 # One eligible Chip for each exact combination in this panel.
 $modes=@('Write Fail','Read Fail','Write&Read Fail','No monitor item Fail')
 foreach($mask in 1..15){
  for($bit=0;$bit -lt $modes.Count;$bit++){
   if($mask -band (1 -shl $bit)){Add-Map 'WT2' 'March' ($mask+6) $modes[$bit] (2+$bit)}
  }
 }
 Add-Map 'WT2' 'March' 21 'Write Fail' 999
 Add-Map 'WT2' 'March' 22 'Write Fail' 2
 Add-Map 'WT2' 'March' 22 'Read Fail' 5
 Add-Map 'WT2' 'March' 1 'Read Fail' 500
 Write-Map
 Run-Report
 Check-ReportTabs
 $ws=$book.Worksheets.Item('Fail Type Summary')
 Check ($ws.CodeName -eq $summaryCodeName) 'Refresh created a new worksheet instead of renaming the summary'
 Check ($ws.Range('A1').Value2 -eq 'Pattern' -and $ws.Range('B1').Value2 -eq 'Lot ID' -and $ws.Range('C1').Value2 -eq 'Wafer') 'Integrated table identity headers'
 Check ($ws.Range('D1').Value2 -eq 'WT1' -and $ws.Range('I1').Value2 -eq 'WT2' -and $ws.Range('N1').Value2 -eq 'WT3') 'Integrated WT group headers'
 Check ($ws.Range('D2').Value2 -eq 'DC Pass Chips' -and $ws.Range('I2').Value2 -eq 'DC Pass Chips' -and $ws.Range('N2').Value2 -eq 'DC Pass Chips') 'DC Pass Chips column missing'
 Check ($ws.Range('A3').Value2 -eq 'Scan' -and $ws.Range('A4').Value2 -eq 'March' -and $ws.Range('A6').Value2 -like 'Excluded Cat*') 'Scan and March must occupy consecutive rows in a single table'
 for($r=3;$r -le 4;$r++){
  Check ($ws.Cells.Item($r,2).Value2 -eq 'FAX768' -and $ws.Cells.Item($r,3).Value2 -eq '#01') "Lot or wafer identity wrong on row $r"
  Check ($ws.Cells.Item($r,4).Value2 -eq 29 -and $ws.Cells.Item($r,9).Value2 -eq 31 -and $ws.Cells.Item($r,14).Value2 -eq 19) "Summary reused a WT denominator on row $r"
 }
 Check ($ws.Range('E3').Value2 -eq (15.0/29) -and $ws.Range('F3').Value2 -eq (15.0/29) -and $ws.Range('G3').Value2 -eq (3.0/29) -and $ws.Range('H3').Value2 -eq 0) 'Deduplication, exclusion or matching counts wrong'
 Check ($ws.Range('J3').Value2 -eq (4.0/31) -and $ws.Range('K3').Value2 -eq (3.0/31) -and $ws.Range('L3').Value2 -eq (3.0/31) -and $ws.Range('M3').Value2 -eq (1.0/31)) 'WT2 Scan per-mode numerators'
 Check ($ws.Range('J4').Value2 -eq (9.0/31) -and $ws.Range('K4').Value2 -eq (9.0/31) -and $ws.Range('Q4').Value2 -eq 0 -and $ws.Range('P4').Value2 -eq (1.0/19)) 'WT or Pattern mixed'
 Check ($ws.Range('E3:H4').NumberFormat -eq '0.00%' -and $ws.Range('J3:M4').NumberFormat -eq '0.00%' -and $ws.Range('O3:R4').NumberFormat -eq '0.00%') 'Percentage format'
 Check ($ws.Range('E3').Text -eq '51.72%') 'Unexpected percentage display'
 foreach($address in @('A1:R4','A105:D126')){
  $table=$ws.Range($address)
  Check ($table.Font.Name -eq 'Calibri' -and $table.Font.Size -eq 11) "Font for $address"
  Check ($table.HorizontalAlignment -eq -4108 -and $table.VerticalAlignment -eq -4108) "Center alignment for $address"
 }
 Check ($ws.Range('P3').Value2 -eq (1.0/19) -and $ws.ChartObjects().Count -eq 6) 'WT3 Scan denominator or chart count'
 Check ($ws.Range('A105').Value2 -eq 'March / WT2 | Fail Count Detail') 'Detailed WT/Pattern title'
 Check ($ws.Range('B106').Value2 -eq 'Fail Count' -and $ws.Range('C106').Value2 -eq 'DC Pass Chips') 'Detail headers'
 Check ($ws.Range('A115').Value2 -eq 'W + R') 'W + R must be distinct from RW'
 Check ($ws.Range('A125').Value2 -eq 'W + R + RW + X') 'Four-mode combination label'
 for($r=107;$r -le 126;$r++){
  $expected=if($r -le 108){9}elseif($r -le 110){8}elseif($r -eq 115){2}elseif($r -eq 126){15}else{1}
  Check ($ws.Cells.Item($r,2).Value2 -eq $expected) "Incorrect numerator on detail row $r"
  Check ($ws.Cells.Item($r,3).Value2 -eq 31) "Incorrect denominator on detail row $r"
  Check ($ws.Cells.Item($r,4).Value2 -eq ($expected / 31.0)) "Incorrect share on detail row $r"
 }
 Check ($ws.Range('D125').Text -eq '3.23%') 'Permutation percentage format'
 Check ($ws.ChartObjects(5).Chart.ChartTitle.Text -like 'March / WT2*31 DC Pass Chips') 'Chart uses the matching panel and denominator'
 Check ($ws.ChartObjects(5).Chart.SeriesCollection(1).Points().Count -eq 19) 'Chart must show four independent metrics and 15 combinations'
 $book.SaveCopyAs($Output)
 # An unavailable Pattern/WT panel keeps the WT denominator and shows dashes.
 $index.Cells.Item(7,46).Resize(1,8).ClearContents()
 Run-Report
 Check ($ws.Range('N4').Value2 -eq 19 -and $ws.Range('P4').Value2 -eq '-' -and $ws.ChartObjects().Count -eq 5) 'Missing Pattern/WT panel'
 # Rerunning with one WT must remove WT2/3.
 $loc.Range('E3:E4').ClearContents()
 $index.Cells.Item(3,46).Resize($panels.Count-1,8).ClearContents()
 Run-Report
 Check ($ws.Range('I1').Value2 -eq $null -and $ws.Range('A4').Value2 -ne 'March') 'Stale WT or Pattern'
 Check ($ws.ChartObjects().Count -eq 1) 'Rerun retained stale charts'
 Check-ReportTabs
 # Zero denominator must display a dash.
 for($i=1;$i -le 36;$i++){
  $index.Cells.Item($i+1,30).Value2=[double]10
  Add-Gray 'WT1' 'Scan' $i
 }
 Write-Map
 Run-Report
 Check ($ws.Range('D3').Value2 -eq 0 -and $ws.Range('E3').Value2 -eq '-') 'Division by zero'
 Check ($ws.Range('B10').Value2 -eq 0 -and $ws.Range('C10').Value2 -eq 0 -and $ws.Range('D10').Value2 -eq '-') 'Zero denominator detail'
 # A duplicate old summary and Scan tab must also be removed on invalidation.
 $legacy=$book.Worksheets.Add()
 $legacy.Name='W&R Performance'
 $legacyScan=$book.Worksheets.Add()
 $legacyScan.Name='Scan W-R Performance'
 try{$app.Run("'"+$book.Name+"'!WRTestHarness.Invalidate",$book) | Out-Null}catch [System.ArgumentNullException]{if($_.Exception.ParamName -ne 'ptr'){throw}}
 Check ($ws.Range('A1').Value2 -like 'Source updated.*' -and $ws.Range('D3').Value2 -eq $null) 'Stale report invalidation'
 Check ($ws.ChartObjects().Count -eq 0) 'Invalidation retained stale charts'
 Check-ReportTabs
 $book.Close($false);$book=$null
 $book=$app.Workbooks.Open($Output,0,$true)
 Check-ReportTabs
 $ws=$book.Worksheets.Item('Fail Type Summary')
 Check ($ws.Range('E3').Value2 -eq (15.0/29) -and $ws.Range('A4').Value2 -eq 'March' -and $ws.ChartObjects().Count -eq 6) 'Saved report did not survive reopen'
 Write-Output 'PASS one table for Scan and March, 3 WT percentages, per-WT DC pass cohorts, per-chip/category deduplication, zero counts, overlap, all 15 combinations, detail counts and charts, Scan pattern counts, legacy tab migration, rerun, zero denominator and stale invalidation.'
 Write-Output 'PASS saved report reopened in native Excel with counts and charts intact.'
}finally{if($book){$book.Close($false)};if($app){$app.Quit()}}
