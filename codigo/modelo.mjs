import fs from 'node:fs/promises'
import {Workbook,SpreadsheetFile} from '@oai/artifact-tool'
import {linhas,meses,areas,colunas,resumo} from './dados.mjs'
const wb=Workbook.create(), nomes=['Capa','Dashboard','Análise de Desvios','DRE Gerencial Simplificada','Orçamento','Base de Dados','Dicionário de Dados']
const [c,h,v,d,b,t,k]=nomes.map(x=>wb.worksheets.add(x))
const navy='#102B47',steel='#24567A',muted='#45627B',soft='#ECF2F7',white='#FFFFFF',orange='#EB762C',blue='#0953CC',link='#057050',ink='#101E2B',pale='#FAE7D4'
const num='#,##0;(#,##0);"–"',pct='0.0%;(0.0%);"–"',money='"R$ "#,##0;("R$ "#,##0);"–"',mm='0.000;(0.000);"–"',pp='+0.00" p.p.";-0.00" p.p.";"–"'
const C=i=>String.fromCharCode(i+65),R=(s,a)=>s.getRange(a),V=(s,a,x)=>R(s,a).values=[[x]],F=(s,a,x,f)=>{R(s,a).formulas=[['='+x]];if(f)fmt(s,a,f)},fmt=(s,a,x)=>R(s,a).setNumberFormat(x)
function paint(s,a,bg,fg=navy,size=10,bold=false,horiz){
 let g=R(s,a);if(bg) g.format.fill=bg
 g.format.font={name:'Arial',color:fg,size,bold};if(horiz)g.format.horizontalAlignment=horiz
}
function block(s,a,x,bg,fg=navy,sz=10,bold=false,align='left'){
 if(a.includes(':')) R(s,a).merge();paint(s,a,bg,fg,sz,bold,align)
 if(x!==null)V(s,a.split(':')[0],x)
}
function init(s,widths,n,title,note,last){
 s.showGridLines=false;s.tabColor=s===t?'#DFC6A2':s===k?'#788B9C':s===h?orange:navy
 let end=C(widths.length),rg=R(s,'A1:'+end+n)
 rg.format.rowHeight=19;rg.format.verticalAlignment='center';paint(s,('A1:'+end+n),white,ink)
 ;[2.6,...widths].forEach((w,i)=>R(s,C(i)+'1').format.columnWidth=w)
 R(s,'A1').format.rowHeight=9;R(s,'A2').format.rowHeight=29
 if(title){
 block(s,'B2:'+(last||end)+'2',title,null,navy,16,true)
 R(s,'B2:'+end+'2').format.borders={bottom:{style:'medium',color:orange}}
 block(s,'B3:'+(last||end)+'3',note,null,muted)
 }
}
function hdr(s,row,labels,start=1){
 let a=C(start)+row+':'+C(start+labels.length-1)+row
 R(s,a).values=[labels];paint(s,a,navy,white,10,true,'center');R(s,a).format.rowHeight=24
}
function band(s,a,x){block(s,a,'  '+x,steel,white,10,true)}
function stripe(s,l,r,i){if(i%2===0) R(s,l+i+':'+r+i).format.fill='#F2F6FA'}
function cf(s,a,rev=false){
 for(let pos of [true,false]){
 let good=pos!==rev
 R(s,a).conditionalFormats.add('cellIs',{operator:pos?'greaterThan':'lessThan',formula:0,format:{fill:good?'#D9F2EA':'#FDE7DE',font:{bold:true,color:good?'#00634D':'#A13619'}}})
 }}
function total(s,a){paint(s,a,'#DCE8F3',navy,10,true)}
const div=(x,y)=>`IF(${y}=0,"n.d.",${x}/${y})`,varp=(x,y)=>`IF(${y}<=0,"n.d.",(${x}-${y})/${y})`
const ref=(s,a)=>"'"+s.name+"'!"+a
init(c,[6,25,23,25,25,23],23)
block(c,'B2:G2','   INVESTMENT BANKING                                         EXERCÍCIO DE 2025',navy,'#FFAB71',11,true)
block(c,'B3:G5','  Financial Planning & Analysis',navy,white,27,true)
block(c,'B6:G7','   Budget vs. Actual',navy,white,18)
block(c,'B8:G8','   Projeto acadêmico com dados simulados. Nenhum valor representa uma instituição real.',soft,navy,11)
R(c,'B9:G9').format.rowHeight=11
let nav=['Filtre o período e a área para comparar as metas com o realizado.','Veja o efeito de volume, honorários e gastos no resultado.','Acompanhe a margem, a variação mensal e o acumulado do ano.','Consulte o plano mensal e explore as receitas na tabela dinâmica.','Edite em azul os volumes e valores de cada área, em reais.','Confira as definições, os sinais e as regras dos filtros.']
for(let i=0;i<6;i++){
 let j=11+i*2
 block(c,'B'+j,('0'+(i+1)),null,'#BC5216',11,true,'center')
 block(c,`C${j}:D${j}`,nomes[i+1],soft,navy,11,true)
 block(c,`E${j}:G${j}`,nav[i],null,muted,10)
 R(c,'B'+j).format.rowHeight=29;R(c,`E${j}:G${j}`).format.wrapText=true;R(c,'B'+(j+1)).format.rowHeight=7
}
init(t,[15,11,15,11,14,14,18,18,18,18,16,16,17,17,17,17,15,20],42,'Operações e honorários mensais','Dados simulados de 2025. Uma linha por área e mês. Valores em R$. Use zero para ausência de operação.','J')
hdr(t,5,[...colunas,'Conferência'])
R(t,'B6:R41').values=linhas
fmt(t,'B6:B41','dd/mm/yyyy');fmt(t,'F6:Q41',num);paint(t,'F6:Q41',null,blue)
let tab=t.tables.add('B5:S41',true,'BaseIB');tab.style='TableStyleLight1';tab.showFilterButton=true
for(let i=6;i<=41;i++){
 F(t,'C'+i,`VLOOKUP(MONTH(B${i}),'Dicionário de Dados'!$B$25:$D$36,2,FALSE)`)
 F(t,'D'+i,`VLOOKUP(MONTH(B${i}),'Dicionário de Dados'!$B$25:$D$36,3,FALSE)`)
 F(t,'S'+i,`IF(OR(YEAR(B${i})<>2025,COUNT(F${i}:Q${i})<>12,COUNTIFS(C$6:C$41,C${i},E$6:E$41,E${i})<>1,AND(G${i}=0,I${i}<>0),AND(F${i}=0,H${i}<>0)),"Revisar","OK")`)
}
R(t,'S6:S41').conditionalFormats.addCustom('S6="Revisar"',{fill:'#FED9C8',font:{bold:true,color:'#A22B14'}})
block(t,'B4:G4',null,soft,navy,10,true);F(t,'B4','IF(COUNTIFS(S6:S41,"Revisar")>0,"Revisar registros antes de analisar","Conferência de dados concluída")')
init(k,[21,16,18,24,27,24],37,'Dicionário de dados','Dados simulados de 2025. Os sufixos “orç.” e “real” indicam orçamento e realização.')
band(k,'B5:G5','Campos, unidades e convenções')
let defs=[
['Data, mês e trimestre','O primeiro dia representa a competência. O mês e o trimestre vêm do calendário abaixo.'],
['Área','M&A assessora fusões e aquisições. ECM estrutura ofertas de ações e DCM, emissões de dívida.'],
['Operações','Quantidade de transações com honorários no mês. Cada operação pertence a uma única área.'],
['Receita','Honorários em reais reconhecidos no fechamento. O valor das transações fica fora da receita.'],
['Pessoal','Remuneração fixa, encargos e parcela variável da equipe.'],
['Administrativas','Custos de escritório e serviços administrativos alocados às áreas.'],
['Tecnologia','Licenças, plataformas de dados e infraestrutura.'],
['Outras','Viagens e demais gastos operacionais. As quatro categorias entram na base com sinal positivo.'],
['Resultado e margem','Receita menos despesas operacionais. A margem divide o resultado pela receita do mesmo recorte.'],
['Desvio e efeito','Desvio = realizado menos orçado. Uma despesa acima da meta reduz o resultado.'],
['Percentuais','Desvio relativo = desvio ÷ orçamento positivo. Atingimento = realizado ÷ meta positiva.'],
['MoM e YTD','MoM compara receitas consecutivas. O YTD soma o resultado desde janeiro até o mês indicado.'],
['Participação e média','Participação = receita da área ÷ receita total. Honorário médio = receita ÷ operações.'],
['Sem base','“n.d.” indica cálculo sem base válida. Um traço representa zero. A variação de margem usa p.p.'],
['Filtros do painel','O período vale para os cartões e a cascata. As séries mensais mostram o ano inteiro da área.'],
['Comparação entre áreas','O gráfico de áreas e as tabelas por negócio incluem todas as áreas no período selecionado.'],
['Origem e conferência','Dados fictícios. Revise duplicidades, ano, valores ausentes e honorários sem operações.']]
defs.forEach(([l,x],j)=>{let i=6+j;stripe(k,'B','G',i);block(k,`B${i}:C${i}`,l,null,navy,10,true);block(k,`D${i}:G${i}`,x,null,ink);R(k,`D${i}:G${i}`).format.wrapText=true;R(k,'B'+i).format.rowHeight=28})
hdr(k,24,['Número','Mês','Trimestre']);R(k,'B25:D36').values=meses.map((x,i)=>[i+1,x,Math.floor(i/3)+1+'T'])
band(k,'E24:G24','Seletores do Dashboard')
for(let [i,l] of [[25,'C4 define o ano completo ou um trimestre.'],[26,'I4 define o consolidado ou uma área.'],[28,'As séries e os cartões usam milhões de reais.'],[29,'A DRE e o orçamento usam reais inteiros.'],[31,'Os dados azuis na base são editáveis.'],[32,'Os filtros da tabela dinâmica são independentes.'],[33,'Após editar a base, use Dados > Atualizar Tudo.']])block(k,`E${i}:G${i}`,l,null,muted)

init(h,Array(24).fill(7.3),35)
R(h,'A1:Y35').format.rowHeight=17;R(h,'A1').format.rowHeight=6;R(h,'A2').format.rowHeight=27
block(h,'B2:N2','Desempenho de Investment Banking',null,navy,17,true)
block(h,'O2:Y2','Dados simulados de 2025 em R$ milhões',null,muted,11,false,'right')
R(h,'B2:Y2').format.borders={bottom:{style:'medium',color:orange}}
R(h,'A3').format.rowHeight=6;R(h,'A4').format.rowHeight=22;R(h,'A5').format.rowHeight=6
for(let [a,lst,lab] of [['C4:F4',['Ano','1T','2T','3T','4T'],'Período'],['I4:L4',['Todas',...areas],'Área']]){
 block(h,a,lst[0],pale,blue,11,true,'center')
 R(h,a.split(':')[0]).dataValidation={rule:{type:'list',values:lst}}
}
block(h,'B4','Período',null,muted,9,true);block(h,'H4','Área',null,muted,10,true)
block(h,'N4:Y4',null,null,navy,10,true,'right')
F(h,'N4',`IF(COUNTIFS('Base de Dados'!S6:S41,"Revisar")>0,"Atenção! Revise os registros da base.","Desvios em relação ao orçamento do período")`)
const src=q=>`'Base de Dados'!$${q}$6:$${q}$41`
const filtro=`IF('Dashboard'!$I$4="Todas","*",'Dashboard'!$I$4)`
const tri=`IF('Dashboard'!$C$4="Ano","*",'Dashboard'!$C$4)`
for(let [s,act] of [[b,0],[d,1]]){
 init(s,[12,9,10,17,16,14,14,14,17,17,13,15],act?43:43,act?'DRE gerencial simplificada':'Orçamento operacional','Dados simulados de 2025 em R$. A seleção de área no Dashboard vale para os doze meses.')
 block(s,'B4:C4','Área selecionada',soft,navy,10,true);block(s,'D4:E4',null,soft,link,10,true,'center');F(s,'D4',"'Dashboard'!I4")
 const headers=['Mês','Trim.','Oper.','Receita','Pessoal','Admin.','Tecnologia','Outras','Despesas','Resultado','Margem','R$ / oper.']
 hdr(s,6,headers);hdr(s,21,['Período','',...headers.slice(2)])
 for(let i of [7,8,9,10,11,12,13,14,15,16,17,18,22,23,24,25,26]){
 stripe(s,'B','M',i);fmt(s,'D'+i+':K'+i,num)
 if(i<=18){
 F(s,'B'+i,ref(k,'C'+(i+18)));F(s,'C'+i,ref(k,'D'+(i+18)))
 let a=[5,7,9,11,13,15].map(j=>`=SUMIFS(${src(C(j+act))},${src('C')},$B${i},${src('E')},${filtro})`)
 R(s,`D${i}:I${i}`).formulas=[a];paint(s,`B${i}:I${i}`,null,link)
 }else{
 V(s,'B'+i,i===26?'Ano':(i-21)+'T')
 for(let l of 'DEFGHI')F(s,l+i,i===26?`SUM(${l}7:${l}18)`:`SUMIFS(${l}$7:${l}$18,$C$7:$C$18,$B${i})`)
 }
 F(s,'J'+i,`SUM(F${i}:I${i})`);F(s,'K'+i,`E${i}-J${i}`);F(s,'L'+i,div('K'+i,'E'+i),pct);F(s,'M'+i,`IFERROR(E${i}/D${i},"n.d.")`,num)
 }
 total(s,'B26:M26');cf(s,'K7:K18');cf(s,'K22:K25')
 for(let l of 'EJK')fmt(s,l+26,money)
 if(!act)band(b,'B28:M28','Tabela dinâmica de receita por área e trimestre em R$. Use Dados > Atualizar Tudo após editar a base.')
}
band(d,'B28:M28','Evolução mensal e resultado acumulado em R$')
hdr(d,29,['Mês','Trim.','MoM¹','Rec. orç.','Rec. real','Meta rec.','Res. orç.','Res. real','Desvio','YTD orç.','YTD real','Meta YTD'])
for(let i=30;i<=41;i++){
 let j=i-23;stripe(d,'B','M',i);let a=ref(b,'E'+j),z=ref(b,'K'+j)
 let f=['B'+j,'C'+j,j===7?'"n.d."':varp('E'+j,'E'+(j-1)),a,'E'+j,div('F'+i,'E'+i),z,'K'+j,`I${i}-H${i}`,`SUM(H$30:H${i})`,`SUM(I$30:I${i})`,`IF(K${i}<=0,"n.d.",L${i}/K${i})`]
 R(d,`B${i}:M${i}`).formulas=[f.map(x=>'='+x)];fmt(d,`D${i}:M${i}`,num);for(let l of 'DGM')fmt(d,l+i,pct)
}
cf(d,'J30:J41')
block(d,'B43:M43','¹ MoM compara a receita realizada com o mês anterior. A meta YTD compara o resultado acumulado com o orçamento acumulado.',null,muted)
init(v,[20,17,17,16,15,17,19,17,17,17],61,'Análise de desvios','Dados simulados em R$. O efeito mostra quanto cada desvio acrescenta ao resultado ou retira dele.')
block(v,'B4','Período',soft,navy,10,true);F(v,'C4',ref(h,'C4'));V(v,'D4','Área');F(v,'E4',ref(h,'I4'))
hdr(v,6,['Indicador','Orçado','Realizado','Desvio','Variação','Efeito (R$)','Avaliação','Atingimento'])
const itens=['Receita','Pessoal','Administrativas','Tecnologia','Outras','Despesas','Resultado','Margem','Operações','R$ / operação']
for(let i=7;i<=16;i++){
 let l='EFGHIJKLDM'[i-7];stripe(v,'B','I',i);V(v,'B'+i,itens[i-7])
 for(let [u,s] of [['C',b],['D',d]])F(v,u+i,`VLOOKUP($C$4,${ref(s,'$B$22:$M$26')},${l.charCodeAt(0)-65},FALSE)`,i===14?pct:num)
 if(i===14)F(v,'E14','IF(OR(C7=0,D7=0),"n.d.",(D14-C14)*100)',pp)
 else{
 F(v,'E'+i,i===16?'IF(OR(C15=0,D15=0),"n.d.",D16-C16)':`D${i}-C${i}`,num)
 F(v,'F'+i,i===16?'IF(OR(C15=0,D15=0,C16=0),"n.d.",E16/C16)':varp('D'+i,'C'+i),pct)
 }
 if(i<=13)F(v,'G'+i,(i>=8&&i<=12?'-':'')+'E'+i,num)
 if(i<=15){let z=(i<=13?'G':'E')+i;F(v,'H'+i,`IF(${z}="n.d.","n.d.",IF(${z}>0,"Favorável",IF(${z}<0,"Desfavorável","Em linha")))`)}
 if([7,13,15].includes(i))F(v,'I'+i,`IF(C${i}<=0,"n.d.",D${i}/C${i})`,pct)
}
total(v,'B13:I13');cf(v,'G7:G13')
block(v,'B17:K17','Margem em pontos percentuais. A linha Despesas reúne os quatro gastos acima. Na cascata, cada gasto entra apenas uma vez.',null,muted)
band(v,'B19:K19','Desempenho de todas as áreas no período selecionado')
hdr(v,20,['Área','Rec. orç.','Rec. real','Part. real','Desp. orç.','Desp. real','Res. orç.','Res. real','Desvio res.','Margem real'])
band(v,'B27:K27','Variação da receita por área em R$. O efeito de volume usa o honorário médio orçado de cada área.')
hdr(v,28,['Área','Op. orç.','Op. reais','Média orç.','Média real','Volume','Honorário','Desvio rec.','Meta rec.','Diferença'])
const porArea=(l,i)=>`SUMIFS(${src(l)},${src('E')},$B${i},${src('D')},${tri})`
for(let i=21;i<=24;i++){
 let j=i+8;stripe(v,'B','K',i);stripe(v,'B','K',j)
 V(v,'B'+i,areas[i-21]||'Total');F(v,'B'+j,'B'+i)
 const soma=(a,z)=>`SUM(${a}${z-3}:${a}${z-1})`
 for(let [a,ls] of [['C','H'],['D','I'],['F','JLNP'],['G','KMOQ']]) F(v,a+i,i===24?soma(a,i):[...ls].map(l=>porArea(l,i)).join('+'),num)
 for(let [a,l] of [['C','F'],['D','G']])F(v,a+j,i===24?soma(a,j):porArea(l,j),num)
 F(v,'E'+i,div('D'+i,'$D$24'),pct)
 for(let [a,x] of [['H','C@-F@'],['I','D@-G@'],['J','I@-H@']])F(v,a+i,x.replaceAll('@',i),num)
 F(v,'K'+i,div('I'+i,'D'+i),pct)
 F(v,'E'+j,div('C'+i,'C'+j),num);F(v,'F'+j,div('D'+i,'D'+j),num)
 F(v,'G'+j,i===24?'SUM(G29:G31)':`IF(C${j}=0,"n.d.",(D${j}-C${j})*E${j})`,num)
 F(v,'H'+j,i===24?'SUM(H29:H31)':`IF(C${j}=0,"n.d.",D${i}-D${j}*E${j})`,num)
 F(v,'I'+j,`D${i}-C${i}`,num);F(v,'J'+j,div('D'+i,'C'+i),pct)
 F(v,'K'+j,`IF(C${j}=0,"n.d.",ROUND(I${j}-G${j}-H${j},2))`,'0.00')
}
total(v,'B24:K24');total(v,'B32:K32');cf(v,'J21:J24');cf(v,'I29:I32')
block(v,'B34:K34','A diferença deve ser zero. O total de volume inclui mudanças na distribuição de operações entre áreas.',null,muted)
band(v,'B36:K36','Dados dos gráficos em R$ milhões')
hdr(v,37,['Etapa','Resultado']);hdr(v,37,['Categoria','Despesa'],4);hdr(v,37,['Área','Receita'],7)
;['Orçado','Receita','Pessoal','Admin.','Tecnol.','Outras','Realizado'].forEach((x,m)=>{
 V(v,'B'+(38+m),x);F(v,'C'+(38+m),['C13','G7','G8','G9','G10','G11','D13'][m]+'/1000000',mm)
 if(m<4){V(v,'E'+(38+m),['Pessoal','Admin.','Tecnol.','Outras'][m]);F(v,'F'+(38+m),'D'+(m+8)+'/1000000',mm)}
 if(m<3){F(v,'H'+(38+m),'B'+(m+21));F(v,'I'+(38+m),'D'+(m+21)+'/1000000',mm)}
})
V(v,'B45','Diferença (R$)');F(v,'C45','ROUND((SUM(C38:C43)-C44)*1000000,2)','0.00')
hdr(v,48,['Mês','Orçado','Realizado','Res. orç.','Res. real'])
for(let i=49;i<=60;i++){
 stripe(v,'B','F',i);R(v,`B${i}:F${i}`).formulas=[[...'BEFHI'].map(l=>'='+ref(d,l+(i-19))+(l==='B'?'':'/1000000'))];fmt(v,`C${i}:F${i}`,mm)
}

for(let [i,label,n] of [[1,'Receita',7],[7,'Despesas operacionais',12],[13,'Resultado operacional',13],[19,'Margem operacional',14]]){
 let a=C(i),z=C(i+5),rg=j=>a+j+':'+z+j
 block(h,rg(6),label,navy,white,10,true,'center')
 block(h,rg(7),null,soft,navy,18,true,'center')
 F(h,a+7,ref(v,'D'+n)+(n===14?'':'/1000000'),n===14?pct:'"R$ "0.000;("R$ "0.000);"–"')
 block(h,rg(8),null,soft,navy,10,true,'center')
 F(h,a+8,ref(v,'E'+n)+(n===14?'':'/1000000'),n===14?pp:'+"R$ "0.000;-"R$ "0.000;"Em linha"')
 cf(h,a+8,n===12)
}
R(h,'A7').format.rowHeight=29;R(h,'A8').format.rowHeight=20
for(let j of [9,21,33])R(h,'A'+j).format.rowHeight=7
band(h,'B10:M10','Receita mensal da área em 2025')
band(h,'N10:Y10','Resultado operacional mensal da área em 2025')
band(h,'B22:G22','Despesas no período')
band(h,'H22:S22','Orçado x realizado por efeito no resultado')
band(h,'T22:Y22','Receita por área no período')
block(h,'B34:Y34','  Os gráficos mensais cobrem todo o ano. A comparação por área inclui a divisão inteira. Os demais indicadores seguem os dois filtros.',soft,muted,10)
const charts=[['bar','B11','M20','B49:B60',['C49:C60','D49:D60']],['line','N11','Y20','B49:B60',['E49:E60','F49:F60']],['bar','B23','G32','E38:E41',['F38:F41']],['bar','T23','Y32','H38:H40',['I38:I40']]]
for(let [type,p,q,cat,series] of charts){
 const ch=h.charts.add(type);ch.setPosition(p,q);ch.hasLegend=series.length===2
 series.forEach((r,i)=>{
 let ser=ch.series.add(series.length===1?(p==='T23'?'Receita':'Despesas'):['Orçado','Realizado'][i])
 let color=series.length===1?steel:i?navy:orange
 ser.categoryFormula=ref(v,cat);ser.formula=ref(v,r);ser.fill=color
 if(type==='line')ser.line={fill:color,style:'solid',width:3}
 })
}
wb.recalculate()
console.log((await wb.inspect({kind:'table',range:'Análise de Desvios!B12:I15',include:'values,formulas',tableMaxRows:4,tableMaxCols:8,maxChars:750})).ndjson)
console.log((await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME[?]|#N/A|#NUM!|#NULL!',options:{useRegex:true,maxResults:4},maxChars:500})).ndjson)
console.log('Resultado:',R(v,'D13').values, 'Esperado:',resumo().a.l)
await (await SpreadsheetFile.exportXlsx(wb)).save('modelo.xlsx')
if(process.env.PREVIA)for(let [i,s] of [c,h,v,d,b,t,k].entries()){
 const p=await wb.render({sheetName:s.name,range:['A1:G22','A1:Y34','A1:K32','A1:M26','A1:M26','A1:S10','A1:G36'][i],scale:.8,format:'png'})
 await fs.writeFile('aba'+i+'.png',new Uint8Array(await p.arrayBuffer()))
}
