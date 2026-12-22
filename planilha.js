/* Monta a planilha do botão "Baixar Excel" com ExcelJS (exceljs.min.js). */
function gerarPlanilha(ExcelJS,S,opt={}){
const T={bg:'FFFFFF',alt:'F1F5FA',hd:'132036',hi:'FFFFFF',ln:'D3DCEA',ink:'0E1726',mut:'52627D',ac:'0B7F71',tot:'DDF3EF',warn:'9A5B00',bad:'C8283A',bl:'2563EB',bar:'8FD8CC',tab:'0B9C8A'};
const c=x=>({argb:'FF'+x}),fill=x=>({type:'pattern',pattern:'solid',fgColor:c(x)});
const F=(size=10,color=T.ink,bold=false,o={})=>({name:'Arial',size,color:c(color),bold,...o});
S={...S,procs:S.procs.map((p,i)=>({...p,nome:String(p.nome||'').trim()||'Processo '+(i+1),sis:p.sis||'',crit:p.crit||'',acts:p.acts||[],ativ:p.ativ||[]}))};
const nh=v=>{const x=Number(String(v??'').replace(',','.'));return isFinite(x)?x:0},temH=S.procs.some(p=>p.modo==='horas');
const FN=['Levantamento de requisitos','Homologação','Lançamento em produção','Operação assistida'],FC=['Alto','Médio','Baixo'];
const ACC=['Web','Desktop','OCR / pixel','Sem tela'],P=S.params;
const LVL=/ (baixa|média|alta)$/,LN={baixa:'Simples','média':'Intermediário',alta:'Complexo'};
const quebra=n=>{const m=n.match(LVL);return m?[n.replace(LVL,''),LN[m[1]]]:[n.replace(/ \(requisito\)$/,''),'Valor fixo']};
const LC={'Simples':T.mut,'Intermediário':T.ink,'Complexo':T.warn,'Valor fixo':T.bl};
const AC={'OCR / pixel':T.warn,'Desktop':T.bl,'Web':T.ink,'Sem tela':T.mut};
const CC=v=>/^1/.test(v)?T.bad:/^2/.test(v)?T.warn:/^3/.test(v)?T.ink:T.mut;
const wb=new ExcelJS.Workbook();wb.creator=opt.autor||'';wb.created=new Date();wb.calcProperties.fullCalcOnLoad=true;
const W=Object.fromEntries(S.acoes.map(a=>[a.n,a]));
const pts=a=>{if(!a[2])return null;const x=W[a[2]];return x&&x.a.includes(a[3])?x.w*S.peso[a[3]]:'Rever'};
const calc=p=>{if(p.modo==='horas'){const f=S.fases[p.cx]||[0,0,0,0],dev=p.ativ.reduce((s,a)=>s+nh(a[1]),0);return{horas:true,n:p.ativ.length,t:0,f,dev,setup:0,tes:0,hom:f[1],dep:f[2],oa:0,tot:dev+f.reduce((s,v)=>s+v,0)}}
 const ps=p.acts.map(pts),ok=ps.filter(v=>typeof v==='number'),t=ok.reduce((s,v)=>s+v,0),dev=t*P.hpp;
 const r={ps,n:ok.length,t,max:Math.max(0,...ok),dev,setup:P.setup,tes:dev*P.testes,hom:dev*P.hom,dep:dev*P.deploy,oa:dev*P.oa};r.tot=dev+r.setup+r.tes+r.hom+r.dep;return r};
/* nomes curtos de aba: o código do processo, quando existe */
const used=new Set(['resumo','referência']);
const abas=S.procs.map((p,i)=>{const m=p.nome.match(/^[A-Za-z]{1,6}-?\d+/);let n=(m?m[0]:(i+1)+' '+p.nome).replace(/[\\/?*[\]:'"]/g,'').slice(0,28).trim(),b=n,k=2;while(used.has(n.toLowerCase()))n=b+' '+k++;used.add(n.toLowerCase());return n});
const q=n=>`'${n}'!`;
const linhas=(t,w)=>String(t||'').split('\n').reduce((s,l)=>{let n=1,x=0;for(const p of l.split(' ')){const k=p.length+(x?1:0);if(x+k>w){n+=Math.max(1,Math.ceil(p.length/w));x=p.length%w}else x+=k}return s+n},0);
const alt=(pares,min=21)=>Math.max(min,...pares.map(([t,w])=>linhas(t,w-1)*13.5+8));
function folha(nome,larg,o={}){const ws=wb.addWorksheet(nome,{properties:{tabColor:c(o.tab||T.hd),defaultRowHeight:18},
  views:[{state:'frozen',xSplit:o.x||0,ySplit:o.y||0,showGridLines:false,zoomScale:100}],
  pageSetup:{paperSize:9,orientation:'landscape',fitToPage:true,fitToWidth:1,fitToHeight:0,horizontalCentered:true,margins:{left:.4,right:.4,top:.5,bottom:.6,header:.3,footer:.3}},
  headerFooter:{oddFooter:'&L&8&A&R&8Página &P de &N'}});
 ws.columns=larg.map(w=>({width:w,style:{fill:fill(T.bg),font:F()}}));return ws}
const put=(ws,ref,v,o={})=>{const x=ws.getCell(ref);x.value=v;x.font=o.font||F();x.fill=fill(o.bg||T.bg);x.alignment={vertical:'middle',...o.al};if(o.nf)x.numFmt=o.nf;if(o.bd)x.border=o.bd;return x};
const fx=(formula,result)=>({formula,result});
const base={bottom:{style:'thin',color:c(T.ln)}},R={horizontal:'right',indent:1},C={horizontal:'center'},Q={wrapText:true},I={horizontal:'left',indent:1};
const cab=(ws,row,ts,al={})=>{ts.forEach((t,i)=>{put(ws,ws.getCell(row,i+1).address,t,{font:F(9,T.hi,true),bg:T.hd,al:{wrapText:true,...(al[i]||{})}})})};
const link=(ws,ref,text,aba,o={})=>put(ws,ref,fx(`HYPERLINK("#${q(aba)}A1","${text.slice(0,120).replace(/"/g,'""')}")`,text),{...o,font:o.font||F(10,T.ac,true)});
const H='#,##0.0',N='#,##0';
/* endereços fixos da aba Referência */
const RA=6,RZ=RA+S.acoes.length-1,RP=RZ+4,ref=q('Referência');
const PK=[['hpp','Horas por ponto','0.0'],['setup','Arquitetura e setup (horas)','0.0'],['testes','Testes (% das horas de desenvolvimento)','0%'],['hom','Homologação (% das horas de desenvolvimento)','0%'],['deploy','Deploy (% das horas de desenvolvimento)','0%'],['oa','Operação assistida (% do desenvolvimento, fora do total)','0%']];
const RF=RP+PK.length+2;
const par=Object.fromEntries(PK.map(([k],i)=>[k,`${ref}$C$${RP+i}`]));

/* ---------- Resumo ---------- */
const CS=S.procs.map(calc),soma=k=>CS.reduce((s,x)=>s+x[k],0),n=CS.length;
const HR=9,A0=HR+1,AZ=HR+n,TR=AZ+1;
const rs=folha('Resumo',[5,42,48,13,9,9,11,9,10,11,9,17],{x:2,y:HR,tab:T.tab});
const proj=[S.projeto.cliente,S.projeto.nome].filter(Boolean).join(' · ');
rs.getRow(1).height=8;rs.getRow(2).height=30;rs.getRow(3).height=20;rs.getRow(4).height=10;rs.getRow(5).height=18;rs.getRow(6).height=32;rs.getRow(7).height=18;rs.getRow(8).height=12;
put(rs,'B2','Estimativa de automação RPA',{font:F(20,T.ink,true)});
put(rs,'B3',[proj,opt.autor,opt.data].filter(Boolean).join('   |   '),{font:F(11,T.mut)});
[['B','B','Total estimado',fx(`SUM(L${A0}:L${AZ})`,soma('tot')),'#,##0" h"','Desenvolvimento, setup, testes, homologação e deploy',T.ac],
 ['C','C','Processos',fx(`COUNTA(B${A0}:B${AZ})`,n),N,'Clique no nome para abrir o detalhe'],
 ['D','F','Ações',fx(`SUM(E${A0}:E${AZ})`,soma('n')),N,'Passos do robô'],
 ['G','I','Pontos',fx(`SUM(F${A0}:F${AZ})`,soma('t')),N,'Soma da complexidade'],
 ['J','L','Operação assistida',fx(`G${TR+2}`,soma('oa')),'#,##0" h"','Fora do total estimado']].forEach(([a,b,t,v,nf,s,cor])=>{
  [[5,t,F(9,T.mut,true)],[6,v,F(20,cor||T.ink,true)],[7,s,F(8,T.mut)]].forEach(([r,val,font])=>{
   if(a!==b)rs.mergeCells(`${a}${r}:${b}${r}`);
   put(rs,a+r,val,{font,bg:T.alt,nf:r===6?nf:undefined,al:{horizontal:'left',indent:1}})})});
rs.getRow(HR).height=32;
cab(rs,HR,['Nº','Processo','Sistemas que acessa','Criticidade','Ações','Pontos','Desenv. (h)','Setup (h)','Testes (h)','Homolog. (h)','Deploy (h)','Total (h)'],{0:C,3:I,...Object.fromEntries([4,5,6,7,8,9,10,11].map(i=>[i,R]))});
/* linhas das fases na aba do processo */
const FL={dev:7,setup:8,tes:9,hom:10,dep:11,tot:12,oa:13};
S.procs.forEach((p,i)=>{const r=A0+i,x=CS[i],s=q(abas[i]),bg=i%2?T.alt:T.bg,o={bg,bd:base};
 rs.getRow(r).height=alt([[p.sis,53],[p.nome,41]],24);
 put(rs,'A'+r,i+1,{...o,font:F(9,T.mut),al:C});
 link(rs,'B'+r,p.nome,abas[i],{...o,al:Q});
 put(rs,'C'+r,p.sis,{...o,font:F(9,T.mut),al:Q});
 put(rs,'D'+r,p.crit||'–',{...o,font:F(9,CC(p.crit||''),/^[12]/.test(p.crit||'')),al:I});
 put(rs,'E'+r,fx(s+'$F$8',x.n),{...o,al:R,nf:N});put(rs,'F'+r,x.horas?'–':fx(s+'$F$7',x.t),{...o,al:R,nf:N});
 [['G','dev'],['H','setup'],['I','tes'],['J','hom'],['K','dep']].forEach(([cl,k])=>put(rs,cl+r,x.horas&&(k==='setup'||k==='tes')?'–':fx(`${s}$D$${x.horas?{dev:7,hom:9,dep:10}[k]:FL[k]}`,x[k]),{...o,al:R,nf:H}));
 put(rs,'L'+r,fx(`${s}$D$${FL.tot}`,x.tot),{...o,font:F(11,T.ink,true),al:R,nf:H})});
rs.getRow(TR).height=28;const to={bg:T.tot,font:F(11,T.ink,true)};
['A','B','C','D'].forEach(k=>put(rs,k+TR,k==='B'?'Total':null,to));
[['E','n',N],['F','t',N],['G','dev',H],['H','setup',H],['I','tes',H],['J','hom',H],['K','dep',H],['L','tot',H]].forEach(([k,f,nf])=>put(rs,k+TR,fx(`SUBTOTAL(109,${k}${A0}:${k}${AZ})`,soma(f)),{...to,font:F(k==='L'?12:10,k==='L'?T.ac:T.ink,true),al:R,nf}));
put(rs,'B'+(TR+2),'Operação assistida (fora do total)',{font:F(10,T.mut)});
put(rs,'C'+(TR+2),fx(`ROUND(${par.oa}*100,1)&"% das horas de desenvolvimento, em paralelo com outras atividades"`,`${P.oa*100}% das horas de desenvolvimento, em paralelo com outras atividades`),{font:F(9,T.mut),al:Q});rs.getRow(TR+2).height=30;
put(rs,'G'+(TR+2),fx(`SUMIF(F${A0}:F${AZ},">0",G${A0}:G${AZ})*${par.oa}`,soma('oa')),{font:F(10,T.mut),al:R,nf:H});
if(temH){rs.getRow(TR+3).height=30;put(rs,'B'+(TR+3),'Processos estimados por horas',{font:F(10,T.mut)});put(rs,'C'+(TR+3),'Aparecem com "–" em Pontos. O total deles inclui também o levantamento de requisitos e a operação assistida.',{font:F(9,T.mut),al:Q})}
rs.autoFilter=`A${HR}:L${AZ}`;
rs.addConditionalFormatting({ref:`L${A0}:L${AZ}`,rules:[{type:'dataBar',priority:1,gradient:false,minLength:0,maxLength:100,cfvo:[{type:'num',value:0},{type:'max'}],color:c(T.bar)}]});
rs.pageSetup.printTitlesRow=`${HR}:${HR}`;rs.pageSetup.printArea=`A1:L${TR+(temH?3:2)}`;

/* ---------- um processo por aba ---------- */
S.procs.forEach((p,i)=>{const x=CS[i],ws=folha(abas[i],[6,46,34,14,13,9,48],{y:3}),nA=p.acts.length;
 ws.getRow(1).height=20;ws.getRow(2).height=30;ws.getRow(3).height=alt([[p.sis,155]],20);ws.getRow(4).height=10;
 link(ws,'A1','← Resumo','Resumo');
 if(i>0)link(ws,'F1','← '+abas[i-1],abas[i-1],{al:R,font:F(9,T.mut)});
 if(i<n-1)link(ws,'G1',abas[i+1]+' →',abas[i+1],{al:{horizontal:'left',indent:1},font:F(9,T.mut)});
 put(ws,'A2',p.nome,{font:F(16,T.ink,true)});
 ws.mergeCells('A3:G3');put(ws,'A3','Sistemas: '+p.sis,{font:F(10,T.mut),al:{wrapText:true}});
 if(x.horas){abaHoras(ws,p,x);return}
 /* fases */
 ws.getRow(5).height=20;ws.getRow(6).height=22;
 put(ws,'A5','Horas por fase',{font:F(11,T.ink,true)});put(ws,'F5','Complexidade',{font:F(11,T.ink,true),al:I});
 ['A','B','C','D'].forEach((k,j)=>put(ws,k+6,['Fase',null,'Como é calculado','Horas'][j],{font:F(9,T.hi,true),bg:T.hd,al:j>2?R:j?{}:I}));
 ['F','G'].forEach((k,j)=>put(ws,k+6,['Valor','Medida'][j],{font:F(9,T.hi,true),bg:T.hd,al:j?I:R}));
 const pc=k=>`ROUND(${par[k]}*100,1)&"% do desenvolvimento"`,pr=k=>`${Math.round(P[k]*1000)/10}% do desenvolvimento`;
 [['dev','Desenvolvimento',fx(`F7&" pontos x "&${par.hpp}&" h por ponto"`,`${x.t} pontos x ${String(P.hpp).replace('.',',')} h por ponto`),`F7*${par.hpp}`],
  ['setup','Arquitetura e setup','Valor fixo',par.setup],
  ['tes','Testes',fx(pc('testes'),pr('testes')),`D7*${par.testes}`],['hom','Homologação',fx(pc('hom'),pr('hom')),`D7*${par.hom}`],['dep','Deploy',fx(pc('deploy'),pr('deploy')),`D7*${par.deploy}`],
  ['tot','Total estimado','Soma das fases acima','SUM(D7:D11)'],
  ['oa','Operação assistida (fora do total)',fx(pc('oa'),pr('oa')),`D7*${par.oa}`]].forEach(([k,nome,como,f])=>{const r=FL[k],t=k==='tot',m=k==='oa',o={bg:t?T.tot:T.bg,bd:base};
   ws.getRow(r).height=t?26:21;const cor=m?T.mut:T.ink;
   put(ws,'A'+r,nome,{...o,font:F(t?11:10,cor,t),al:I});put(ws,'B'+r,null,o);
   put(ws,'C'+r,como,{...o,font:F(9,t?T.ink:T.mut)});
   put(ws,'D'+r,fx(f,x[k]),{...o,font:F(t?13:10,t?T.ac:cor,t),al:R,nf:H});});
 const h=16,a0=h+1;let r=a0,ant=null;const grupos=[];
 p.acts.forEach((a,j)=>{if(a[0]!==ant){grupos.push({nome:a[0],it:[]});ant=a[0]}grupos[grupos.length-1].it.push([a,j])});
 const fim=a0+nA+grupos.length-1,E=`F${a0}:F${fim}`,crit=p.crit||'Não informada';
 [[7,fx(`SUM(${E})`,x.t),'pontos no total',N],[8,fx(`COUNT(${E})`,x.n),'ações na conta',N],[9,fx('IF(F8=0,0,F7/F8)',x.n?x.t/x.n:0),'pontos por ação, em média',H],[10,fx(`MAX(${E})`,x.max),'pontos na ação mais pesada',N]]
  .forEach(([rr,v,t,nf])=>{put(ws,'F'+rr,v,{font:F(11,T.ink,true),al:R,nf,bd:base});put(ws,'G'+rr,t,{font:F(10,T.mut),al:I,bd:base})});
 put(ws,'F11',null,{bd:base});put(ws,'G11','Criticidade: '+crit,{font:F(10,p.crit?CC(p.crit):T.mut,/^[12]/.test(crit)),al:I,bd:base});
 /* ações */
 put(ws,'A15','Ações do robô',{font:F(11,T.ink,true)});ws.getRow(15).height=22;ws.getRow(h).height=22;
 cab(ws,h,['Nº','Ação no fluxo','Ação-padrão','Nível','Acesso','Pontos','Observação'],{0:C,5:R,6:I});
 grupos.forEach(g=>{const ini=r+1,z=r+g.it.length,gp=g.it.reduce((s,[,j])=>s+(typeof x.ps[j]==='number'?x.ps[j]:0),0),fora=g.it.every(([,j])=>x.ps[j]===null);
  ws.getRow(r).height=22;['A','B','C','D','E','F','G'].forEach(k=>put(ws,k+r,null,{bg:T.alt,bd:base}));
  put(ws,'A'+r,g.nome,{bg:T.alt,font:F(10,fora?T.mut:T.ac,true),al:I,bd:base});
  if(!fora){const hh=Math.round(gp*P.hpp*10)/10;put(ws,'G'+r,fx(`SUM(F${ini}:F${z})&" pontos  ·  "&ROUND(SUM(F${ini}:F${z})*${par.hpp},1)&" h de desenvolvimento"`,`${gp} pontos  ·  ${String(hh).replace('.',',')} h de desenvolvimento`),{bg:T.alt,font:F(9,T.mut,true),al:I,bd:base})}
  r++;
  g.it.forEach(([a,j])=>{const v=x.ps[j],[ac,nv]=a[2]?quebra(a[2]):['Não entra na estimativa',''],o={bd:base};
   ws.getRow(r).height=alt([[a[1],48],[ac,37],[a[4],52]]);
   put(ws,'A'+r,j+1,{...o,font:F(9,T.mut),al:C});put(ws,'B'+r,a[1],{...o,al:Q});
   put(ws,'C'+r,ac,{...o,font:F(9,T.mut),al:Q});put(ws,'D'+r,nv||null,{...o,font:F(9,LC[nv]||T.mut)});
   put(ws,'E'+r,a[3]||null,{...o,font:F(9,AC[a[3]]||T.mut)});
   const sf=`SUMIFS(INDEX(${ref}$E$${RA}:$H$${RZ},0,MATCH(E${r},${ref}$E$4:$H$4,0)),${ref}$A$${RA}:$A$${RZ},C${r},${ref}$B$${RA}:$B$${RZ},D${r})`;
   put(ws,'F'+r,v===null?'–':fx(`IFERROR(IF(${sf}=0,"Rever",${sf}),"Rever")`,v),{...o,font:F(10,v==='Rever'?T.bad:v===null?T.mut:T.ink,v!==null),al:R,nf:N});
   put(ws,'G'+r,a[4]||null,{...o,font:F(9,T.mut),al:{wrapText:true,...I}});r++})});
 ws.pageSetup.printTitlesRow=`${h}:${h}`;ws.pageSetup.printArea=`A1:G${fim}`});

/* ---------- processo estimado por horas ---------- */
function abaHoras(ws,p,x){const k0=FC.indexOf(p.cx),h=15,a0=h+1,z=h+Math.max(1,x.n);
 ws.getRow(5).height=20;ws.getRow(6).height=22;
 put(ws,'A5','Horas por fase',{font:F(11,T.ink,true)});put(ws,'F5','Complexidade',{font:F(11,T.ink,true),al:I});
 ['A','B','C','D'].forEach((k,j)=>put(ws,k+6,['Fase',null,'Como é calculado','Horas'][j],{font:F(9,T.hi,true),bg:T.hd,al:j>2?R:j?{}:I}));
 ['F','G'].forEach((k,j)=>put(ws,k+6,['Valor','Medida'][j],{font:F(9,T.hi,true),bg:T.hd,al:j?I:R}));
 const fixo=i=>k0<0?x.f[i]:fx(`${ref}$${'BCD'[k0]}$${RF+i}`,x.f[i]);
 [['Desenvolvimento','Soma das atividades',fx(`SUM(F${a0}:F${z})`,x.dev)],...FN.map((t,i)=>[t,'Valor fixo da complexidade',fixo(i)]),['Total estimado','Soma das fases acima',fx('SUM(D7:D11)',x.tot)]].forEach(([nome,como,v],i)=>{const r=7+i,t=i===5,o={bg:t?T.tot:T.bg,bd:base};
  ws.getRow(r).height=t?26:21;put(ws,'A'+r,nome,{...o,font:F(t?11:10,T.ink,t),al:I});put(ws,'B'+r,null,o);
  put(ws,'C'+r,como,{...o,font:F(9,t?T.ink:T.mut)});put(ws,'D'+r,v,{...o,font:F(t?13:10,t?T.ac:T.ink,t),al:R,nf:H})});
 put(ws,'F7',null,{bd:base});put(ws,'G7','Complexidade: '+(p.cx||'Não informada'),{font:F(10,T.mut),al:I,bd:base});
 put(ws,'F8',fx(`COUNT(F${a0}:F${z})`,x.n),{font:F(11,T.ink,true),al:R,nf:N,bd:base});put(ws,'G8','atividades',{font:F(10,T.mut),al:I,bd:base});
 put(ws,'F9',null,{bd:base});put(ws,'G9','Criticidade: '+(p.crit||'Não informada'),{font:F(10,p.crit?CC(p.crit):T.mut),al:I,bd:base});
 put(ws,'A14','Atividades',{font:F(11,T.ink,true)});ws.getRow(14).height=22;ws.getRow(h).height=22;
 cab(ws,h,['Nº','Atividade',null,null,null,'Horas','Observação'],{0:C,5:R,6:I});
 p.ativ.forEach((a,j)=>{const r=a0+j,o={bd:base};ws.getRow(r).height=alt([[a[0],80],[a[2],52]]);
  ws.mergeCells(`B${r}:D${r}`);put(ws,'A'+r,j+1,{...o,font:F(9,T.mut),al:C});put(ws,'B'+r,a[0]||null,{...o,al:Q});put(ws,'E'+r,null,o);
  put(ws,'F'+r,nh(a[1]),{...o,font:F(10,T.ink,true),al:R,nf:H});put(ws,'G'+r,a[2]||null,{...o,font:F(9,T.mut),al:{wrapText:true,...I}})});
 ws.pageSetup.printTitlesRow=`${h}:${h}`;ws.pageSetup.printArea=`A1:G${z}`}

/* ---------- Referência ---------- */
const rf=folha('Referência',[44,14,66,14,11,12,14,12],{y:5,tab:T.bl});
rf.getRow(1).height=20;rf.getRow(2).height=30;rf.getRow(3).height=20;rf.getRow(4).height=24;rf.getRow(5).height=22;
link(rf,'A1','← Resumo','Resumo');put(rf,'A2','Como os pontos são calculados',{font:F(16,T.ink,true)});
put(rf,'A3','Pontos da ação = peso do nível x peso do acesso. As células em azul podem ser alteradas: a planilha inteira recalcula.',{font:F(10,T.mut)});
cab(rf,4,['Ação-padrão','Nível','Como identificar','Peso do nível',...ACC],{3:R,4:R,5:R,6:R,7:R});
['A','B','C','D'].forEach(k=>put(rf,k+5,k==='A'?'Peso do acesso':null,{bg:T.tot,font:F(10,T.ink,true)}));
const inp={font:F(10,T.bl,true),al:R};
ACC.forEach((a,j)=>put(rf,'EFGH'[j]+5,S.peso[a],{...inp,bg:T.tot,nf:'0'}));
let pa='',z=0;S.acoes.forEach((a,i)=>{const r=RA+i,[nm,nv]=quebra(a.n);if(nm!==pa){z++;pa=nm}const o={bg:z%2?T.bg:T.alt,bd:base};
 rf.getRow(r).height=alt([[a.d,72]],20);
 put(rf,'A'+r,nm,o);put(rf,'B'+r,nv,{...o,font:F(9,LC[nv])});put(rf,'C'+r,a.d,{...o,font:F(9,T.mut),al:Q});put(rf,'D'+r,a.w,{...o,...inp,nf:N});
 ACC.forEach((k,j)=>{const cl='EFGH'[j],ok=a.a.includes(k);put(rf,cl+r,ok?fx(`$D${r}*${cl}$5`,a.w*S.peso[k]):'–',{...o,font:F(10,ok?T.ink:T.mut),al:R,nf:N})})});
rf.getRow(RP-1).height=22;['A','B','C'].forEach((k,j)=>put(rf,k+(RP-1),['Parâmetros de cálculo',null,'Valor'][j],{font:F(9,T.hi,true),bg:T.hd,al:j===2?{horizontal:'left'}:{}}));
PK.forEach(([k,l,nf],i)=>{const r=RP+i;rf.getRow(r).height=20;put(rf,'A'+r,l,{bd:base});put(rf,'B'+r,null,{bd:base});put(rf,'C'+r,P[k],{...inp,al:{horizontal:'left'},nf,bd:base})});
if(temH){['A','B','C','D'].forEach((k,j)=>put(rf,k+(RF-1),['Fase fixa em horas (processos por horas)',...FC][j],{font:F(9,T.hi,true),bg:T.hd,al:j===2?{horizontal:'left'}:j?R:{}}));
 FN.forEach((t,i)=>{const r=RF+i;rf.getRow(r).height=20;put(rf,'A'+r,t,{bd:base});FC.forEach((k,j)=>put(rf,'BCD'[j]+r,S.fases[k][i],{...inp,...(j===1?{al:{horizontal:'left'}}:{}),nf:H,bd:base}))})}
rf.pageSetup.printTitlesRow='4:4';rf.pageSetup.printArea=`A1:H${temH?RF+3:RP+PK.length-1}`;
return wb}
if(typeof module!=='undefined')module.exports=gerarPlanilha;
