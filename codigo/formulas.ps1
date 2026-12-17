# Inventário das fórmulas em português, sem executar expressões no Markdown.
$ErrorActionPreference='Stop'
$x=New-Object -ComObject Excel.Application
$x.DisplayAlerts=$false
try{
 $w=$x.Workbooks.Open("$PSScriptRoot\FPA_2025.xlsx",0,$true)
 $texto=[System.Collections.Generic.List[string]]::new()
 $texto.Add("# Fórmulas por célula")
 $texto.Add("")
 $texto.Add("Dados simulados de 2025. Consulte a explicação de cada família de fórmulas no [guia de estudos](Guia_de_Estudos.md). Este inventário usa a sintaxe local do Excel para Windows em português brasileiro.")
 foreach($i in 2..6){
 $s=$w.Sheets.Item($i)
 $texto.Add("")
 $texto.Add("## "+$s.Name)
 $texto.Add("")
 $texto.Add('~~~excel')
 $grid=$s.Range("A1:Y61").FormulaLocal
 foreach($r in 1..61){foreach($c in 1..25){
 $f=$grid[$r,$c]
 if($f -is [string] -and $f.StartsWith('=')){
 $texto.Add(("{0,-5} {1}" -f (([char](64+$c)).ToString()+$r),$f))
 }
 }}
 $texto.Add('~~~')
 }
 $texto|Set-Content -LiteralPath "$PSScriptRoot\Formulas.md" -Encoding utf8
}finally{if($w){$w.Close($false)};$x.Quit()}
