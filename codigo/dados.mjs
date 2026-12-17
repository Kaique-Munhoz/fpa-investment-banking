import fs from 'node:fs'
export const meses='Jan Fev Mar Abr Mai Jun Jul Ago Set Out Nov Dez'.split(' '), areas=['M&A','ECM','DCM']
export const colunas=['Data','Mês','Trimestre','Área','Op. orç.','Op. real','Receita orç.','Receita real','Pessoal orç.','Pessoal real','Adm. orç.','Adm. real','Tecnol. orç.','Tecnol. real','Outras orç.','Outras reais','Origem']
// Cada linha reúne operações orçadas e realizadas e os honorários médios realizados (R$ mil).
const cenarios=[
[[2,2,3,3,3,4,2,3,4,3,4,5],[2,2,3,2,2,3,2,3,4,4,4,6],[2130,2180,2300,2150,1970,2220,2240,2200,2320,2330,2410,2480]],
[[1,1,2,2,2,3,1,2,2,2,3,3],[1,1,2,1,0,1,1,1,2,2,3,4],[1420,1390,1540,1310,0,1450,1360,1470,1450,1570,1620,1610]],
[[5,6,7,6,7,8,6,7,8,8,9,10],[6,6,8,6,5,8,7,8,9,9,10,11],[680,710,720,695,655,740,705,730,755,740,750,765]]]
export const linhas=[]
for(let m=0;m<12;m++) for(let i=0;i<3;i++){
 const [b,a,t]=cenarios[i],rb=b[m]*[2250,1550,710][i],ra=a[m]*t[m]
 const pb=[1820,990,1430][i]+Math.round(.12*rb)
 const pa=pb+[42,12,35][i]+Math.round(.08*(ra-rb))+(m>=9?[90,40,75][i]:0)
 const ad=[390,245,320][i]+10*(m%3), ti=[260,190,270][i],ou=[145,105,130][i]+10*b[m]
 const nums=[rb,ra,pb,pa,ad,ad-10+(m%4===0?20:0),ti,ti+(m>=3&&m<=6?[65,55,95][i]:[10,5,15][i]),ou,ou+10*(a[m]-b[m])-(m%3===2?10:0)]
 linhas.push([new Date(Date.UTC(2025,m,1)),meses[m],(1+Math.floor(m/3))+'T',areas[i],b[m],a[m],...nums.map(x=>x*1000),'Simulado'])
}
export function resumo(area='Todas',periodo='Ano'){
 const L=linhas.filter(r=>(area==='Todas'||r[3]===area)&&(periodo==='Ano'||r[2]===periodo||r[1]===periodo))
 const sum=j=>L.reduce((a,r)=>a+r[j],0)
 const [b,a]=[0,1].map(i=>{
 const n=sum(4+i),r=sum(6+i),d=[8,10,12,14].map(j=>sum(j+i)),o=d.reduce((x,y)=>x+y),l=r-o
 return {n,r,d,o,l,m:r?l/r:null,t:n?r/n:null}})
 return {b,a,dr:a.r-b.r,dl:a.l-b.l,dd:a.d.map((x,i)=>x-b.d[i]),volume:(a.n-b.n)*b.t,ticket:a.r-a.n*b.t}
}
if(process.argv[1]?.endsWith('dados.mjs')){
 fs.writeFileSync('Base_2025.csv','\ufeff'+[colunas,...linhas.map(([dt,...r])=>[dt.toISOString().slice(0,10),...r])].map(r=>r.join(';')).join('\r\n')+'\r\n')
 for(let a of ['Todas',...areas]) console.log(a,resumo(a))
 for(let p of ['1T','2T','3T','4T',...meses]){let {b,a,dl}=resumo('Todas',p);console.log(p,b.r,a.r,b.l,a.l,dl,areas.map(x=>resumo(x,p).a.l))}
}

