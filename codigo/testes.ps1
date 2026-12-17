# Teste independente a partir do CSV. Abre o modelo somente para leitura e descarta as edições.
$ErrorActionPreference='Stop'
function Confere($atual,$previsto,$nome) {
 if($null -eq $atual -or [math]::Abs([double]$atual-[double]$previsto) -gt 0.00001){throw "$nome recebeu $atual e esperava $previsto"}
}
function SomarCampo($L,$campo){
 return [double](($L|ForEach-Object {[double]$_.$campo})|Measure-Object -Sum).Sum
}
$csv=Import-Csv -LiteralPath "$PSScriptRoot\Base_2025.csv" -Delimiter ';'
Confere $csv.Count 36 'CSV'
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
try{
 $w=$x.Workbooks.Open("$PSScriptRoot\FPA_2025.xlsx",0,$true)
 $h=$w.Worksheets.Item(2);$v=$w.Worksheets.Item(3);$d=$w.Worksheets.Item(4);$b=$w.Worksheets.Item(5);$t=$w.Worksheets.Item(6)
 $x.CalculateFullRebuild()
 Confere $w.Worksheets.Count 7 'Abas'
 Confere $h.ChartObjects().Count 5 'Gráficos'
 foreach($a in 'C4','I4'){Confere $h.Range($a).Validation.Type 3 'Lista'}
 $wf=$h.Shapes.Item('Cascata').Chart.FullSeriesCollection(1)
 if(!$wf.Points(7).IsTotal){throw 'Falta o total'}
 foreach($area in 'Todas','M&A','ECM','DCM'){
 $h.Range('I4').Value2=$area
 $L=@($csv|Where-Object {$area -eq 'Todas' -or $_.Área -eq $area})
 $ytd=0;$ant=0
 foreach($i in 0..11){
 $mes=$csv[3*$i].Mês;$ls=@($L|Where-Object Mês -eq $mes)
 foreach($s in $d,$b){
 $su=if($s.Name -eq 'Orçamento'){'orç.'}else{'real'}
 $r=SomarCampo $ls "Receita $su";$g=0
 $j=0
 foreach($a in 'Op.','Receita','Pessoal','Adm.','Tecnol.','Outras'){
 $col=if($a -eq 'Outras' -and $su -eq 'real'){'Outras reais'}else{"$a $su"}
 $n=SomarCampo $ls $col
 Confere $s.Cells.Item(7+$i,4+$j).Value2 $n "$area $mes $col"
 if($j -ge 2){$g+=$n}
 $j++
 }
 Confere $s.Range('K'+(7+$i)).Value2 ($r-$g) 'Resultado mensal'
 if($su -eq 'real'){
 $ytd+=($r-$g);Confere $d.Range('L'+(30+$i)).Value2 $ytd 'YTD'
 if($ant -gt 0){Confere $d.Range('D'+(30+$i)).Value2 ($r/$ant-1) 'MoM'}
 elseif($d.Range('D'+(30+$i)).Value2 -ne 'n.d.'){throw 'MoM sem base'}
 $ant=$r
 }
 }
 }
 foreach($p in '1T','2T','3T','4T','Ano'){
 $h.Range('C4').Value2=$p
 $x.Calculate()
 $ls=@($L|Where-Object {$p -eq 'Ano' -or $_.Trimestre -eq $p})
 foreach($su in 'orç.','real'){
 $col=if($su -eq 'real'){'D'}else{'C'}
 $r=SomarCampo $ls "Receita $su";$g=0
 Confere $v.Range($col+7).Value2 $r 'Receita'
 Confere $v.Range($col+15).Value2 (SomarCampo $ls "Op. $su") 'Operações'
 foreach($a in 'Pessoal','Adm.','Tecnol.','Outras'){
 $nm=if($a -eq 'Outras' -and $su -eq 'real'){'Outras reais'}else{"$a $su"}
 $g+=SomarCampo $ls $nm
 }
 Confere $v.Range($col+12).Value2 $g 'Despesa'
 Confere $v.Range($col+13).Value2 ($r-$g) 'Resultado'
 Confere $v.Range($col+14).Value2 (($r-$g)/$r) 'Margem'
 }
 Confere $h.Range('N7').Value2 (($r-$g)/1e6) 'Cartão'
 Confere $h.Range('C46').Value2 (($r-$g)/1e6) 'Cascata'
 Confere $v.Range('C45').Value2 0 'Ponte'
 Confere $v.Range('K32').Value2 0 'Volume e honorários'
 Confere $v.Range('E24').Value2 1 'Participação'
 foreach($j in 1..4){
 $ch=$h.ChartObjects($j).Chart
 foreach($idx in 1..($ch.SeriesCollection().Count)){
 $vetor=@($ch.SeriesCollection($idx).Values)
 $cel=@(@('C','D'),@('E','F'),@('F'),@('I'))[$j-1][$idx-1]
 $inicio=if($j -le 2){49}else{38}
 Confere $vetor.Count @(12,12,4,3)[$j-1] 'Pontos'
 $vals=$v.Range("$cel$inicio"+':'+$cel+($inicio+$vetor.Count-1)).Value2
 for($m=0;$m -lt $vetor.Count;$m++){Confere $vetor[$m] $vals[($m+1),1] 'Série'}
 }
 }
 if($p -eq '2T' -and $area -eq 'ECM'){$h.ExportAsFixedFormat(0,"$PSScriptRoot\critico.pdf")}
 Write-Output "$area $p OK"
 }
 }
 $h.Range("I4").Value2="Todas"
 $pt=$b.PivotTables(1)
 $pt.RefreshTable()|Out-Null
 Confere $b.Range('D47').Value2 181050000 'Dinâmica anual'
 $pt.PivotFields("Mês").CurrentPage="Mai"
 $g=$pt.TableRange1
 Confere $g.Cells.Item($g.Rows.Count,3).Value2 7215000 'Dinâmica de maio'
 $pt.ClearAllFilters()
 $t.ListObjects(1).Range.AutoFilter(4,'DCM')|Out-Null
 Confere $x.WorksheetFunction.Subtotal(9,$t.Range("I6:I41")) 67610000 'Filtro da base'
 $t.ListObjects(1).AutoFilter.ShowAllData()
 $t.Range('I41').Value2=[double]($t.Range('I41').Value2+100000)
 Confere $v.Range('D13').Value2 79416000 'Edição no fim do ano'
 $t.Range('I41').ClearContents()|Out-Null
 if($t.Range('S41').Value2 -ne 'Revisar'){throw 'Valor vazio'}
 $t.Range('E41').Value2='ECM'
 if($t.Range('S40').Value2 -ne 'Revisar'){throw 'Duplicidade'}
 Write-Output 'Filtros, alteração, lacuna e duplicidade OK'
}finally{if($w){$w.Close($false)};$x.Quit()}

