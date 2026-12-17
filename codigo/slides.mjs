import fs from 'node:fs/promises'
import path from 'node:path'
import {pathToFileURL} from 'node:url'
import {Presentation,PresentationFile} from '@oai/artifact-tool'
import {resumo,areas} from './dados.mjs'
const navy='#102B47',ink='#264561',grey='#526B81',orange='#EE782E',light='#FFAB68',white='#FFFFFF',font='Arial'
const presentation=Presentation.create({slideSize:{width:1280,height:720}})
const fontPolicy={basis:'design',families:[font]}
function txt(s,str,x,y,w,h,size,bold=false,color=navy){
 let o=s.shapes.add({geometry:'textbox',position:{left:x,top:y,width:w,height:h},fill:'none',line:{fill:'none',width:0,style:'solid'}})
 o.text=str;o.text.style={typeface:font,fontSize:size,bold,color,verticalAlignment:'top',alignment:'left',autoFit:'none',wrap:'square',insets:{left:0,top:0,right:0,bottom:0}}
}
function pagina(n,titulo,notes,escuro=false){
 let s=presentation.slides.add();s.background.fill=escuro?navy:white
 if(titulo)txt(s,titulo,65,55,1160,100,43,true,escuro?white:navy)
 txt(s,'Investment Banking     /     Dados simulados de 2025',66,664,940,28,17,false,escuro?'#B3CBDF':grey)
 txt(s,'0'+n+' / 05',1140,664,95,28,17,true,escuro?light:ink)
 s.speakerNotes.text=notes
 return s
}
const m=x=>x/1000000
function graf(s,titulo,cats,orc,real,hi){
 let style={typeface:font,fontSize:18,fill:grey}
 s.charts.add('bar',{position:{left:58,top:172,width:713,height:427},title:titulo,titleTextStyle:{typeface:font,fontSize:23,fill:ink,bold:true},categories:cats,
 series:[{name:'Orçado',values:orc.map(m),fill:orange},{name:'Realizado',values:real.map(m),fill:navy}],
 hasLegend:true,legend:{position:'bottom',textStyle:style},barOptions:{direction:'column',grouping:'clustered',gapWidth:65},
 xAxis:{textStyle:style,majorGridlines:null},yAxis:{min:0,max:hi,numberFormatCode:'0',textStyle:style,majorGridlines:{style:'solid',fill:'#DCE5EC',width:1}},
 dataLabels:{showValue:true,position:'outEnd',numberFormatCode:'0.00',numberFormatSourceLinked:false,textStyle:{typeface:font,fontSize:17,bold:true,fill:navy}}})
}
let s=pagina(1,null,'O caso simula uma divisão com três áreas. A receita representa os honorários de operações concluídas. O objetivo é avaliar o cumprimento das metas e decidir quais desvios investigar primeiro.',true)
txt(s,'Financial Planning & Analysis',68,110,1150,65,39,true,light)
txt(s,'Budget vs. Actual',64,205,1150,122,96,true,white)
txt(s,'Investment Banking',68,327,1150,84,53,false,white)
txt(s,'O que explica a diferença entre o resultado previsto e o realizado em M&A, ECM e DCM?',70,490,975,110,31,false,'#D6E4F0')
let {b,a}=resumo()
s=pagina(2,'O resultado ficou R$ 5,628 milhões abaixo da meta','Fonte simulada na aba Análise de Desvios, linhas 7 a 16. A receita atingiu 98,1% do orçamento. As despesas superaram o previsto em 2,2%. A margem consolidada usa os totais anuais. Os gráficos arredondam para duas casas.')
graf(s,'Desempenho anual em R$ milhões',['Receita','Despesas','Resultado'],[b.r,b.o,b.l],[a.r,a.o,a.l],215)
txt(s,'93,4%',823,172,385,95,75,true,navy)
txt(s,'da meta de resultado operacional',825,268,380,72,26,true,ink)
txt(s,'A receita ficou R$ 3,420 milhões abaixo do plano e as despesas excederam o orçamento em R$ 2,208 milhões.',825,360,393,156,24,false,ink)
txt(s,'A margem atingiu 43,81%, ante 46,05% no orçamento.',825,531,395,92,24,true,ink)
const tr=['1T','2T','3T','4T'],q=tr.map(x=>resumo('Todas',x))
s=pagina(3,'A recuperação do 4º trimestre cobriu parte da perda','Fonte simulada nas abas DRE e Orçamento, linhas 22 a 26. Os desvios trimestrais foram +0,401, −16,608, +0,188 e +10,391 em R$ milhões. Em maio, as despesas somaram R$ 7,898 milhões, acima da receita de R$ 7,215 milhões.')
graf(s,'Resultado operacional em R$ milhões',tr,q.map(x=>x.b.l),q.map(x=>x.a.l),50)
txt(s,'2º trimestre',818,175,390,47,31,true,'#B34B12')
txt(s,'O resultado ficou R$ 16,608 milhões abaixo da meta. Maio teve o único prejuízo mensal da divisão, de R$ 683 mil.',818,231,391,164,24,false,ink)
txt(s,'4º trimestre',818,409,390,47,31,true,navy)
txt(s,'Com 53 operações ante 47 previstas, a divisão superou o resultado orçado em R$ 10,391 milhões.',818,465,397,147,24,false,ink)
let aa=areas.map(z=>resumo(z))
s=pagina(4,'ECM teve o maior desvio e DCM superou o orçamento','Fonte simulada na aba Análise de Desvios, linhas 21 a 32. No 2T, ECM concluiu duas das sete operações previstas. A perda de receita de R$ 8,090 milhões e a economia de R$ 516 mil levaram o resultado de R$ 4,858 milhões orçados para prejuízo de R$ 2,716 milhões. Os dados não identificam as causas dos atrasos ou perdas de negócios.')
graf(s,'Resultado anual por área em R$ milhões',areas,aa.map(x=>x.b.l),aa.map(x=>x.a.l),51)
txt(s,'ECM',810,162,402,42,29,true,'#B34B12')
txt(s,'A área concluiu 19 das 24 operações previstas. O resultado anual ficou R$ 8,084 milhões abaixo da meta.',810,211,407,133,23,false,ink)
txt(s,'No 2º trimestre, a economia de R$ 516 mil em despesas limitou o prejuízo a R$ 2,716 milhões.',810,350,410,108,23,false,ink)
txt(s,'DCM',810,481,400,42,29,true,navy)
txt(s,'Seis operações adicionais ajudaram a superar a meta de resultado em R$ 4,269 milhões.',810,528,405,109,23,false,ink)
s=pagina(5,'Prioridades para o próximo ciclo de planejamento','Recomendações para o caso simulado. A equipe deve confirmar se houve adiamentos ou perda definitiva de mandatos antes de alterar metas. A base mensal não contém motivos, fornecedores nem contratos.',true)
txt(s,'A divisão concluiu as 149 operações previstas. A combinação de negócios reduziu a receita em R$ 5,740 milhões, e os honorários médios por área compensaram R$ 2,320 milhões.',67,163,1137,156,29,false,white)
for(let [j,a,b] of [[0,'Carteira de ECM','Revisar semanalmente os mandatos com a equipe comercial. Separar adiamentos de cancelamentos e atualizar os honorários esperados por mês.'],[1,'Pessoal e tecnologia','Investigar os excessos de R$ 1,408 milhão em pessoal e R$ 1,100 milhão em tecnologia. Comparar provisões de bônus e contratos com o plano antes de propor cortes.']]){
 let y=350+j*150
 txt(s,a,67,y,332,92,28,true,light)
 txt(s,b,421,y,778,132,23,false,'#E3EDF6')
}
const base=process.cwd(),dest=path.resolve(process.argv[2]||'Resumo_2025.pptx')
const dir=process.env.PPT_SKILL,pythonExecutable=process.env.PYTHON_EXE
await fs.mkdir(path.dirname(dest),{recursive:true})
const draft=path.resolve('rascunho.pptx')
await (await PresentationFile.exportPptx(presentation)).save(draft)
if(dir && pythonExecutable){
 const util=path.join(dir,'container_tools')
 const {finalizePresentation}=await import(pathToFileURL(path.join(util,'artifact_tool_utils.mjs')).href)
 await finalizePresentation({workspaceDir:base,candidatePath:draft,finalPath:dest,pythonExecutable,explicitTotalSlideCount:5,requiredNativeChartOwnerSlides:[2,3,4],requiredNativeTableOwnerSlides:[],materializeLiteralChartWorkbooks:true,fontPolicy,verifyArtifactToolImport:true,integrityValidatorPath:path.join(util,'inspect_presentation_package_integrity.py'),layoutValidatorPath:path.join(util,'inspect_presentation_layout_geometry.py'),layoutArgs:['--expected-slide-size-emu','12192000,6858000','--validate-heading-fit'],receiptPath:path.resolve(path.basename(dest)+'.validacao.json')})
}else console.log('Rascunho salvo. Para criar as pastas de dados internas dos gráficos, execute a finalização indicada na documentação.')



