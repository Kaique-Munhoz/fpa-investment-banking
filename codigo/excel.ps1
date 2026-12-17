# Executar no PowerShell 7 com Excel instalado, na pasta de trabalho.
$ErrorActionPreference="Stop"
$dir=$PSScriptRoot
function CorExcel([string]$rgb){
 return [Convert]::ToInt32(($rgb.Substring(4,2)+$rgb.Substring(2,2)+$rgb.Substring(0,2)),16)
}
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
$x.ScreenUpdating=$false


$x.PrintCommunication=$false
try{
$w=$x.Workbooks.Open("$dir\modelo.xlsx",0,$false)
$h=$w.Sheets.Item(2);$v=$w.Sheets.Item(3);$t=$w.Sheets.Item(6);$b=$w.Sheets.Item(5)
$x.CalculateFullRebuild()
Write-Output @($v.Range("D13").Text,$h.ChartObjects().Count,$h.Range("C4").Validation.Formula1)
$w.RemovePersonalInformation=$true

foreach($i in 1..7){
 Write-Output "Aba $i";$s=$w.Sheets.Item($i);$s.Activate()
 $win=$w.Windows.Item(1);$win.DisplayGridlines=$false;$win.Zoom=@(95,80,80,80,80,85,90)[$i-1]
 if($i -in 3,4,5,6){
 $win.FreezePanes=$false;$win.SplitRow=if($i -eq 6){5}else{4};$win.SplitColumn=if($i -eq 6){5}else{0};$win.FreezePanes=$true
 }
 $s.Range("A1").Select()|Out-Null
 $ps=$s.PageSetup;$ps.Orientation=2;$ps.Zoom=$false;$ps.FitToPagesWide=1;$ps.FitToPagesTall=1
 $ps.LeftMargin=12;$ps.RightMargin=12;$ps.TopMargin=12;$ps.BottomMargin=12;$ps.CenterHorizontally=$true
 $ps.PrintArea=@('B2:G22','B2:Y34','B2:K60','B2:M43','B2:M42','B2:S41','B2:G36')[$i-1]
}
$w.Sheets.Item(3).PageSetup.Orientation=1
$w.Sheets.Item(1).Range("B11:B21").NumberFormat='00'
$t.Range('C6:E41').HorizontalAlignment=-4108
$t.Range("B5:S5").Font.Color=16777215
$t.Range("B5:S5").Interior.Color=CorExcel '102B47'
$h.Range("B4").Font.Size=9
$h.Range("B4").ShrinkToFit=$true
$h.Range("H22").Value2="  Como os desvios afetaram o resultado"
$h.Range("B10").Value2="  Receita mensal em 2025"
$h.Range("N10").Value2="  Resultado operacional mensal em 2025"
$h.Range('B7:Y7').RowHeight=30
$h.Range('B11:Y20').RowHeight=18
$h.Range('B23:Y32').RowHeight=17.5
foreach($addr in 'C4','I4'){
 $valid=$h.Range($addr).Validation;$valid.InCellDropdown=$true;$valid.ShowError=$true;$valid.IgnoreBlank=$false
}
Write-Output "Tabela dinâmica"
$pc=$w.PivotCaches().Create(1,'BaseIB')
$pt=$pc.CreatePivotTable($b.Range("B31"),"ReceitaIB")
$pt.ManualUpdate=$true
$pt.PivotFields("Área").Orientation=1
$pt.PivotFields("Trimestre").Orientation=1
$pt.PivotFields("Mês").Orientation=3
foreach($l in 'Receita orç.','Receita real'){
 $nm=if($l -eq 'Receita real'){'Realizado'}else{'Orçado'}
 $fld=$pt.AddDataField($pt.PivotFields($l),$nm,-4157)
 $fld.NumberFormat='#.##0'
}
$pt.TableStyle2='PivotStyleLight16'
$pt.ManualUpdate=$false
$pt.RefreshTable()|Out-Null
$pt.HasAutoFormat=$false
$b.Range('C32:D47').NumberFormatLocal='#.##0'
$pt.TableRange2.Address()
$b.Range("B1").ColumnWidth=23;$b.Range("C1:D1").ColumnWidth=16
$b.PageSetup.PrintArea="B2:M"+[Math]::Max(43,($pt.TableRange2.Row+$pt.TableRange2.Rows.Count))
$h.Activate()
$x.PrintCommunication=$true
$navy=CorExcel '102B47';$orange=CorExcel 'ED782D';$steel=CorExcel '2B628C'
foreach($j in 1..4){
 $o=$h.ChartObjects($j);$ch=$o.Chart
 $g=$h.Range(@('B11:M20','N11:Y20','B23:G32','T23:Y32')[$j-1])
 $o.Left=$g.Left+1;$o.Top=$g.Top+1;$o.Width=$g.Width-2;$o.Height=$g.Height-2
 $ch.ChartType=@(51,4,51,51)[$j-1]
 $ch.HasTitle=$false;$ch.HasLegend=($j -le 2)
 $ch.ChartArea.Format.Line.Visible=0
 if($j -le 2){$ch.Legend.Position=-4107;$ch.Legend.Font.Size=10}
 $ch.ChartArea.Font.Name='Arial'
 foreach($ax in 1,2){
 $axis=$ch.Axes($ax);$axis.TickLabels.Font.Size=9;$axis.TickLabels.Font.Color=CorExcel '394F65'
 $axis.Format.Line.Visible=0
 }
 $ch.Axes(1).TickLabelPosition=-4134
 $ch.Axes(2).HasMajorGridlines=$true
 $ch.Axes(2).MajorGridlines.Format.Line.ForeColor.RGB=CorExcel 'DFE8EE'
 $ch.Axes(1).HasMajorGridlines=$false
 $ch.Axes(2).TickLabels.NumberFormatLocal='0,0'
 if($j -eq 3){$ch.Axes(1).TickLabels.Font.Size=8}
 for($i=1;$i -le $ch.SeriesCollection().Count;$i++){
 $ser=$ch.SeriesCollection($i)
 $col=if($j -gt 2){$steel}elseif($i -eq 1){$orange}else{$navy}
 if($j -eq 2){$ser.Format.Line.ForeColor.RGB=$col;$ser.Format.Line.Weight=2.5;$ser.Smooth=$false}
 else{$ser.Format.Fill.Solid();$ser.Format.Fill.ForeColor.RGB=$col;$ser.Format.Line.Visible=0;$ch.ChartGroups(1).GapWidth=65}
 if($j -gt 2){
 $ser.ApplyDataLabels()|Out-Null
 $ser.DataLabels().NumberFormatLocal='0,00';$ser.DataLabels().Font.Size=10;$ser.DataLabels().Font.Color=$navy
 $ch.Axes(2).TickLabelPosition=-4142;$ch.Axes(2).HasMajorGridlines=$false
 }
 Write-Output $ser.Formula
 }
}
Write-Output 'Cascata'
$g=$h.Range('H23:S32')
$h.Range("B39:C46").ShrinkToFit=$true
$h.Range("B39:C46").FormulaR1C1="='Análise de Desvios'!R[-2]C"
$h.Range("C40:C46").NumberFormatLocal='0,000;-0,000;0,000'
$h.Range("B39:C39").Font.Bold=$true
$h.Range("B39:C46").Select()|Out-Null
$wf=$h.Shapes.AddChart2(-1,119,$g.Left+1,$g.Top+1,$g.Width-2,$g.Height-2)
$wf.Name="Cascata"
$ch=$wf.Chart
$ch.ChartType
$ch.HasLegend=$false;$ch.HasTitle=$false
$ser=$ch.FullSeriesCollection(1)
Write-Output $ser.Points().Count
$ser.Points(1).IsTotal=$true
$ser.Points(7).IsTotal=$true
$ch.ChartArea.Format.Line.Visible=0
$ser.Points(1).Format.Fill.ForeColor.RGB=$navy
$ser.Points(7).Format.Fill.ForeColor.RGB=$navy
$h.Range('A1').Select()|Out-Null
$w.Windows.Item(1).ScrollRow=1
$w.Windows.Item(1).ScrollColumn=1
$w.Sheets.Item(1).Activate()
$x.CalculateFull()
$win.ScrollRow=1
$w.SaveAs("$dir\FPA_2025.xlsx",51)
$h.ExportAsFixedFormat(0,"$dir\painel.pdf")
$b.ExportAsFixedFormat(0,"$dir\orc.pdf")
}finally{if($w){$w.Close($false)};$x.Quit()}






