param([string]$arquivo="pronto/resumo2.pptx")
$ErrorActionPreference='Stop'
$app=New-Object -ComObject PowerPoint.Application
$local=(Resolve-Path -LiteralPath $arquivo).Path
$p=$app.Presentations.Open($local,0,0,0)
try{
if($p.Slides.Count -ne 5){throw 'Contagem de slides'}
foreach($i in 1..5){
 $s=$p.Slides.Item($i)
 $s.Export("$PSScriptRoot\slide$i.png","PNG",1280,720)
 foreach($o in $s.Shapes){
 if($o.HasChart -eq -1){
 Write-Output "Gráfico $i"
 $o.Width=500
 $o.Chart.HasLegend=$false
 }
 }
}
$p.SaveCopyAs("$PSScriptRoot\teste.pptx",24)
}finally{$p.Saved=-1;$p.Close()}
$q=$app.Presentations.Open("$PSScriptRoot\teste.pptx",-1,0,0)
try{
foreach($i in 2..4){foreach($o in $q.Slides.Item($i).Shapes){if($o.HasChart -eq -1){if($o.Chart.HasLegend -or [Math]::Abs($o.Width-500) -gt 1){throw "Teste de edição $i"};Write-Output "Edição do gráfico $i OK"}}}
}finally{$q.Close()}

