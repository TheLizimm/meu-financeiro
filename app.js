
//PARSE-START
const MN=['jan','fev','mar','abr','mai','jun','jul','ago','set','out','nov','dez'];
const isDate=v=>Object.prototype.toString.call(v)==='[object Date]';
const pad=n=>String(n).padStart(2,'0');
const norm=h=>String(h==null?'':h).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'').trim();
const isoD=d=>{d=new Date(d.getTime()+43200000);return d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate())};
function num(v){if(typeof v==='number')return v;if(v==null)return NaN;let s=String(v).replace(/[R$\s]/g,'');if(!s)return NaN;const neg=/^\(.*\)$|^-/.test(s);s=s.replace(/[()\-]/g,'');if(s.includes(','))s=s.replace(/\./g,'').replace(',','.');const n=parseFloat(s);return isNaN(n)?NaN:neg?-n:n}
function toDate(v,fy){
  if(isDate(v))return isoD(v);
  const s=norm(v);if(!s)return null;
  let m=s.match(/(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})/);
  if(m){let y=+m[3];if(y<100)y+=2000;return y+'-'+pad(+m[2])+'-'+pad(+m[1])}
  m=s.match(/(\d{4})-(\d{2})(?:-(\d{2}))?/);
  if(m)return m[1]+'-'+m[2]+'-'+(m[3]||'01');
  const i=MN.findIndex(x=>s.startsWith(x));
  if(i>=0){const y=(s.match(/\d{4}/)||[fy||new Date().getFullYear()])[0];return y+'-'+pad(i+1)+'-01'}
  return null;
}
const KN={bebida:'Bebida',emprestimo:'Empréstimo',trampo:'Trampo',casa:'Casa',comer:'Comida',celular:'Celular',conta:'Conta',medico:'Saúde',dentista:'Saúde',farmacia:'Saúde',faculdade:'Faculdade'};
const HD=[[/uber|taxi/,'Transporte'],[/ifood|99 food|esfiha|milkshake|lanche/,'Comida'],[/adega|b&b/,'Bebida'],[/farmacia/,'Saúde'],[/faculdade/,'Faculdade'],[/mercad/,'Mercado'],[/recarga/,'Celular']];
const cap=s=>s.charAt(0).toUpperCase()+s.slice(1);
const clean=s=>String(s||'').replace(/\*/g,'').trim();
function split(raw){const k=norm(raw).replace(/\*/g,'').trim();const m=k.match(/^(.*?)\s*\((.*)\)\s*$/);return m?{k:m[1].trim(),x:clean(raw).replace(/^.*?\(/,'').replace(/\)\s*$/,'').trim()}:{k,x:''}}
const txt=v=>String(v==null?'':v).trim();

// Formato da planilha: blocos lado a lado [DIA | tipo | valor | descrição | categoria | observação]
function parseBlocks(rows){
  const out=[],bl=[];
  for(let r=0;r<Math.min(rows.length,10);r++)(rows[r]||[]).forEach((v,c)=>{if(typeof v==='string'&&norm(v)==='dia')bl.push({c,r,inv:false})});
  if(!bl.length)return null;
  for(let r=0;r<rows.length;r++){
    const row=rows[r];if(!row)continue;
    bl.forEach(b=>{
      if(r<=b.r)return;
      const d=row[b.c];
      if(typeof d==='string'&&/investiment/.test(norm(d))){b.inv=true;return}
      const t=norm(row[b.c+1]),type=/^receb/.test(t)?'in':/^gast/.test(t)?'out':null;
      if(!type)return;
      const v=num(row[b.c+2]);if(!(v>0))return;
      const date=isDate(d)?isoD(d):toDate(d);if(!date)return;
      out.push({date,type,value:v,desc:txt(row[b.c+3]),raw:txt(row[b.c+4]),nota:txt(row[b.c+5]),inv:b.inv});
    });
  }
  return out;
}
// Planilha simples: colunas com títulos (data, descrição, valor, tipo, recebido, gasto…)
function parseGeneric(rows,name){
  const out=[],hi=rows.findIndex(r=>r&&r.filter(c=>typeof c==='string'&&c.trim()).length>=2);
  if(hi<0)return out;
  const H=rows[hi].map(norm),f=re=>H.findIndex(h=>re.test(h));
  const cD=f(/data|mes|dia|periodo/),cX=f(/desc|item|nome|origem|detalhe/),cK=f(/categ/),cV=f(/^valor|^total/),cT=f(/tipo|natureza/),cIn=f(/receb|receit|entrad|ganho|renda/),cOut=f(/gast|despes|saida|custo|pago/);
  const fy=(name.match(/\d{4}/)||[])[0];
  const push=(date,type,value,r)=>{if(value>0)out.push({date,type,value,desc:cX>=0?txt(r[cX]):'',raw:cK>=0?txt(r[cK]):'',nota:'',inv:false})};
  for(let i=hi+1;i<rows.length;i++){
    const r=rows[i];if(!r||r.every(c=>c==null||c===''))continue;
    if(/^(total|sobr|saldo)/.test(norm(r[0]))||(cX>=0&&/^(total|sobr|saldo)/.test(norm(r[cX]))))continue;
    const date=(cD>=0&&toDate(r[cD],fy))||toDate(name,fy)||(new Date().getFullYear()+'-01-01');
    if(cIn>=0||cOut>=0){push(date,'in',cIn>=0?num(r[cIn]):NaN,r);push(date,'out',cOut>=0?num(r[cOut]):NaN,r)}
    else if(cV>=0){const v=num(r[cV]);if(isNaN(v))continue;const t=cT>=0?(/rec|ent|ganho|renda|^in/.test(norm(r[cT]))?'in':'out'):(v<0?'out':'in');push(date,t,Math.abs(v),r)}
  }
  return out;
}
function parseWb(wb){
  let raw=[];
  wb.SheetNames.forEach(name=>{
    const rows=XLSX.utils.sheet_to_json(wb.Sheets[name],{header:1,raw:true,defval:null,cellDates:true});
    raw=raw.concat(parseBlocks(rows)||parseGeneric(rows,name));
  });
  const fr={};raw.forEach(e=>{if(!e.inv){const k=split(e.raw).k;if(k)fr[k]=(fr[k]||0)+1}});
  return raw.map(e=>{
    let cat,extra='';
    if(e.inv)cat='Investimento';
    else{
      const s=split(e.raw),hk=norm(e.desc);
      if(s.k&&KN[s.k]){cat=KN[s.k];extra=s.x||(cat==='Saúde'&&s.k!=='farmacia'?clean(e.raw):'')}
      else if(s.k&&s.k.length<=2&&fr[s.k]>=3){cat=cap(s.k).toUpperCase();extra=s.x}
      else{if(s.k)extra=clean(e.raw);const h=HD.find(x=>x[0].test(hk));cat=h?h[1]:'Outros'}
    }
    return {id:Math.random().toString(36).slice(2,10)+Date.now().toString(36),date:e.date,desc:e.desc,type:e.type,value:e.value,cat,nota:[extra,e.nota].filter(Boolean).join(' · '),inv:e.inv,src:'planilha'};
  });
}
//PARSE-END

const $=s=>document.querySelector(s);
// ---------- Segurança: tudo que entra é validado e limitado
const ID_RE=/^[A-Za-z0-9_-]{1,40}$/,AV_RE=/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+\/=]{1,250000}$/;
const _s=(v,n)=>typeof v==='string'?v.slice(0,n):'';
const _n=v=>{v=Number(v);return isFinite(v)&&v>0&&v<1e12?Math.round(v*100)/100:0};
const _d=v=>typeof v==='string'&&/^\d{4}-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])$/.test(v);
const _m=v=>typeof v==='string'&&/^\d{4}-(0[1-9]|1[0-2])$/.test(v);
const _id=v=>ID_RE.test(String(v))?String(v):Math.random().toString(36).slice(2,10)+Date.now().toString(36);
function cleanState(d){
  d=d&&typeof d==='object'?d:{};
  const A=x=>Array.isArray(x)?x:[],o={entries:[],goals:[],bills:[],profile:{}};
  A(d.entries).slice(0,20000).forEach(e=>{
    if(!e||typeof e!=='object')return;
    const v=_n(e.value);if(!v||!_d(e.date))return;
    const r={id:_id(e.id),date:e.date,desc:_s(e.desc,120),type:e.type==='in'?'in':'out',value:v,cat:_s(e.cat,40)||'Outros',nota:_s(e.nota,200),inv:!!e.inv,src:['planilha','manual','conta'].includes(e.src)?e.src:'manual'};
    if(ID_RE.test(String(e.billId||'')))r.billId=String(e.billId);
    if(_m(e.bm))r.bm=e.bm;
    o.entries.push(r);
  });
  A(d.goals).slice(0,200).forEach(g=>{
    if(!g||typeof g!=='object')return;const t=_n(g.target);if(!t)return;
    o.goals.push({id:_id(g.id),name:_s(g.name,60),target:t,saved:_n(g.saved),useBal:!!g.useBal});
  });
  A(d.bills).slice(0,500).forEach(b=>{
    if(!b||typeof b!=='object')return;const v=_n(b.value),day=parseInt(b.day);
    if(!v||!(day>=1&&day<=31))return;
    const paid={};if(b.paid&&typeof b.paid==='object')Object.keys(b.paid).forEach(k=>{if(_m(k)&&b.paid[k])paid[k]=true});
    o.bills.push({id:_id(b.id),name:_s(b.name,60),value:v,day,rec:!!b.rec,from:_m(b.from)?b.from:new Date().toISOString().slice(0,7),nota:_s(b.nota,200),lanc:!!b.lanc,paid});
  });
  const p=d.profile&&typeof d.profile==='object'?d.profile:{};
  o.profile={name:_s(p.name,40)};
  if(typeof p.avatar==='string'&&AV_RE.test(p.avatar))o.profile.avatar=p.avatar;
  return o;
}
let S={entries:[],goals:[]},sel='all',tab='r',charts={};
try{const r=localStorage.getItem('fin_v1');if(r)S=cleanState(JSON.parse(r))}catch(e){S=cleanState(null)}
S.entries=S.entries||[];S.goals=S.goals||[];S.bills=S.bills||[];S.profile=S.profile||{};
const LK='fin_v1';
const save=()=>{try{localStorage.setItem(LK,JSON.stringify(S))}catch(e){}};
const R=v=>v.toLocaleString('pt-BR',{style:'currency',currency:'BRL'});
const N=v=>v.toLocaleString('pt-BR',{minimumFractionDigits:2,maximumFractionDigits:2});
const lab=ym=>MN[+ym.slice(5,7)-1]+'/'+ym.slice(2,4);
const uid=()=>Date.now().toString(36)+Math.random().toString(36).slice(2,6);
const esc=s=>String(s==null?'':s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const sums=l=>{const r={i:0,o:0,ii:0,io:0};l.forEach(e=>{if(e.inv){e.type==='in'?r.ii+=e.value:r.io+=e.value}else{e.type==='in'?r.i+=e.value:r.o+=e.value}});return r};
const isLoan=e=>!e.inv&&norm(e.cat)==='emprestimo';

function loans(){
  const m={};
  S.entries.filter(isLoan).forEach(e=>{
    const k=norm(e.desc)||'-',o=m[k]||(m[k]={nome:e.desc||'Sem nome',out:0,in:0,last:'',nota:''});
    e.type==='out'?o.out+=e.value:o.in+=e.value;
    if(e.date>=o.last){o.last=e.date;o.nota=e.nota}
  });
  return Object.values(m).map(o=>(o.saldo=Math.round((o.out-o.in)*100)/100,o)).sort((a,b)=>b.saldo-a.saldo);
}

function doImport(wb){
  const list=parseWb(wb);
  S.entries=S.entries.filter(e=>e.src!=='planilha').concat(list);S=cleanState(S);
  reconcileBills();save();render();
  const nd=dupList().length;
  const ms=[...new Set(list.map(e=>e.date.slice(0,7)))].sort().map(lab).join(', ');
  $('#msg').textContent=list.length?list.length+' lançamentos importados ('+ms+'). Importar de novo substitui os da planilha anterior; os que você lançou aqui ficam.'+(nd?' Atenção: '+nd+' lançamento(s) seu(s) parecem repetidos da planilha. Veja em Perfil → Duplicados.':''):'Não reconheci as colunas dessa planilha. Me diga como ela está organizada e eu ajusto.';
}
$('#imp').onclick=()=>$('#file').click();
$('#file').onchange=e=>{
  const f=e.target.files[0];if(!f)return;
  const rd=new FileReader();
  rd.onload=ev=>{try{doImport(XLSX.read(ev.target.result,{type:'array',cellDates:true}))}catch(err){$('#msg').textContent='Não consegui ler esse arquivo.'}};
  rd.readAsArrayBuffer(f);e.target.value='';
};
let cc=0;
$('#clr').onclick=function(){
  if(!cc){cc=1;this.textContent='Toque de novo para confirmar';setTimeout(()=>{cc=0;this.textContent='Apagar meus dados'},3000);return}
  S={entries:[],goals:[],bills:[],profile:S.profile||{}};save();render();cc=0;this.textContent='Apagar meus dados';flash('Dados apagados');
};

function setTab(t){
  tab=t;
  document.querySelectorAll('#nav button').forEach(b=>b.classList.toggle('on',b.dataset.t===t));
  ['r','l','i','e','m','p'].forEach(x=>$('#'+x).classList.toggle('hid',x!==t));
  $('#mbar').classList.toggle('hid',t!=='r'&&t!=='l');
  window.scrollTo(0,0);render();
}
$('#nav').onclick=e=>{const b=e.target.closest('button');if(b)setTab(b.dataset.t)};
$('#kl').onclick=()=>setTab('e');
$('#eseg').onclick=e=>{const b=e.target.closest('button');if(!b)return;eview=b.dataset.v;render()};
$('#kb2').onclick=()=>{lmode='c';setTab('l')};
$('#sel').onchange=e=>{sel=e.target.value;render()};
$('#fq').oninput=render;$('#fcat').onchange=render;
const BASE=['Bebida','Comida','Transporte','Conta','Empréstimo','Trampo','Casa','Saúde','Outros'];
let ty='out',ity='in',lmode='l';
const today=()=>isoD(new Date(Date.now()-43200000));
const curYM=()=>today().slice(0,7);
const bmonth=()=>sel==='all'?curYM():sel;
const flash=t=>{const x=$('#toast');x.textContent=t;x.classList.add('on');setTimeout(()=>x.classList.remove('on'),1800)};
const showHint=()=>{$('#hint').style.display=norm($('#fc').value)==='emprestimo'?'block':'none'};
const syncChips=()=>document.querySelectorAll('#chips button').forEach(b=>b.classList.toggle('on',norm(b.textContent)===norm($('#fc').value)));
const tg=(box,cb)=>{$(box).onclick=e=>{const b=e.target.closest('button');if(!b)return;document.querySelectorAll(box+' button').forEach(x=>x.classList.remove('on'));b.classList.add('on');cb(b.dataset.ty)}};
tg('#ftg',v=>ty=v);tg('#itg',v=>ity=v);
$('#chips').innerHTML=BASE.map(c=>'<button type="button">'+c+'</button>').join('');
$('#chips').onclick=e=>{const b=e.target.closest('button');if(!b)return;$('#fc').value=b.textContent;showHint();syncChips()};
$('#fc').oninput=()=>{showHint();syncChips()};
$('#lseg').onclick=e=>{const b=e.target.closest('button');if(!b)return;lmode=b.dataset.m;render()};
$('#fd').value=today();$('#idt').value=today();

const billsOf=m=>S.bills.filter(b=>b.rec?b.from<=m:b.from===m).sort((a,b)=>a.day-b.day);
const dueDate=(m,d)=>{const last=new Date(+m.slice(0,4),+m.slice(5,7),0).getDate();return m+'-'+pad(Math.min(d,last))};
const openM={};
const shiftM=(m,k)=>{const dt=new Date(+m.slice(0,4),+m.slice(5,7)-1+k,1);return dt.getFullYear()+'-'+pad(dt.getMonth()+1)};
const dayLab=d=>new Date(+d.slice(0,4),+d.slice(5,7)-1,+d.slice(8)).toLocaleDateString('pt-BR',{weekday:'short'})+' · '+d.slice(8)+'/'+d.slice(5,7);
const late=(b,m)=>!b.paid[m]&&dueDate(m,b.day)<today();
function togglePaid(id,m){
  const b=S.bills.find(x=>x.id===id);if(!b)return;
  if(b.paid[m]){delete b.paid[m];S.entries=S.entries.filter(e=>!(e.billId===id&&e.bm===m))}
  else{b.paid[m]=true;if(b.lanc)S.entries.push({id:uid(),date:m===curYM()?today():dueDate(m,b.day),desc:b.name,type:'out',value:b.value,cat:'Conta',nota:'Conta paga'+(b.nota?' · '+b.nota:''),inv:false,src:'conta',billId:id,bm:m})}
}
const hfIO=t=>'<span class="in">+'+N(t.i)+'</span> <span class="out">−'+N(t.o)+'</span>';
const hfInv=t=>'<span class="in">+'+N(t.ii)+'</span> <span class="out">−'+N(t.io)+'</span>';
const hfLoan=t=>'<span class="out">−'+N(t.o)+'</span> <span class="in">+'+N(t.i)+'</span>';
function groupHTML(list,pfx,fn,force,hf){
  const gm={};list.forEach(e=>{const k=e.date.slice(0,7);(gm[k]=gm[k]||[]).push(e)});
  return Object.keys(gm).sort().reverse().map(k=>{
    const g=gm[k],t=sums(g),key=pfx+k,op=force?true:(openM[key]===undefined?(pfx==='e'||k===bmonth()):openM[key]);
    let body='';
    if(op){let ld='';g.forEach(e=>{if(e.date!==ld){ld=e.date;body+='<div class="dh">'+dayLab(e.date)+'</div>'}body+=fn(e)})}
    return '<button class="mh" data-mg="'+esc(key)+'"><span>'+(op?'▾ ':'▸ ')+lab(k)+'<span class="chip">'+g.length+'</span></span><span style="font-size:12px">'+(hf||hfIO)(t)+'</span></button>'+body;
  }).join('');
}
const loanItem=e=>'<div class="c it"><div class="ico '+e.type+'">'+(e.type==='in'?'↑':'↓')+'</div><div><b>'+esc(e.desc||'(sem nome)')+'</b><div class="m"><span class="chip">'+(e.type==='in'?'Devolveu':'Emprestou')+'</span>'+(e.nota?' · '+esc(e.nota):'')+'</div></div><div class="v '+e.type+'">'+(e.type==='in'?'+':'−')+N(e.value)+'</div><button class="x" data-del="'+esc(e.id)+'">✕</button></div>';
let eview='d';
function reconcileBills(){
  let n=0,tot=0;const t=today();
  S.bills.forEach(b=>{if(!b.lanc)return;Object.keys(b.paid).forEach(m=>{
    if(!b.paid[m]||S.entries.some(e=>e.billId===b.id&&e.bm===m))return;
    const due=dueDate(m,b.day),date=(m===curYM()&&due>t)?t:due;
    S.entries.push({id:uid(),date,desc:b.name,type:'out',value:b.value,cat:'Conta',nota:'Conta paga'+(b.nota?' · '+b.nota:''),inv:false,src:'conta',billId:b.id,bm:m});n++;tot+=b.value})});
  if(n)save();
  return {n,tot};
}
function dupList(){
  const key=e=>[e.date,e.type,e.value,e.inv?1:0].join('|'),pl={};
  S.entries.filter(e=>e.src==='planilha').forEach(e=>{pl[key(e)]=(pl[key(e)]||0)+1});
  return S.entries.filter(e=>e.src==='manual').filter(e=>{const k=key(e);if(pl[k]>0){pl[k]--;return true}return false});
}
const itemHTML=e=>'<div class="c it"><div class="ico '+(e.inv?'inv':e.type)+'">'+(e.type==='in'?'↑':'↓')+'</div><div><b>'+esc(e.desc||'(sem descrição)')+'</b><div class="m">'+e.date.slice(8)+'/'+e.date.slice(5,7)+' · <span class="chip">'+(e.inv?(e.type==='in'?'Investi':'Tirei'):esc(e.cat||'Outros'))+'</span>'+(e.nota?' · '+esc(e.nota):'')+'</div></div><div class="v '+(e.inv?'':e.type)+'" style="'+(e.inv?'color:var(--p2)':'')+'">'+(e.type==='in'?'+':'−')+N(e.value)+'</div><button class="x" data-del="'+esc(e.id)+'">✕</button></div>';

$('#add').onclick=()=>{
  const v=parseFloat($('#fv').value),d=$('#fd').value;
  if(!(v>0)||!d){flash('Informe o valor');return}
  S.entries.push({id:uid(),date:d,desc:$('#fx').value.trim(),type:ty,value:v,cat:$('#fc').value.trim()||'Outros',nota:$('#fn').value.trim(),inv:false,src:'manual'});
  ['#fx','#fv','#fn'].forEach(q=>$(q).value='');
  save();render();flash('✓ Lançamento adicionado');
};
$('#iadd').onclick=()=>{
  const v=parseFloat($('#iv').value),d=$('#idt').value;
  if(!(v>0)||!d){flash('Informe o valor');return}
  S.entries.push({id:uid(),date:d,desc:$('#ix').value.trim()||'Investimento',type:ity,value:v,cat:'Investimento',nota:'',inv:true,src:'manual'});
  $('#iv').value='';$('#ix').value='';save();render();flash('✓ Adicionado aos investimentos');
};
$('#badd').onclick=()=>{
  const v=parseFloat($('#bv').value),n=$('#bn').value.trim(),dd=parseInt($('#bd').value);
  if(!(v>0)||!n||!(dd>=1&&dd<=31)){flash('Preencha nome, valor e dia (1 a 31)');return}
  S.bills.push({id:uid(),name:n,value:v,day:dd,rec:$('#br').checked,from:bmonth(),nota:$('#bo').value.trim(),lanc:$('#bl').checked,paid:{}});
  ['#bn','#bv','#bd','#bo'].forEach(q=>$(q).value='');save();render();flash('✓ Conta adicionada');
};
$('#gadd').onclick=()=>{
  const v=parseFloat($('#gv').value),n=$('#gn').value.trim();
  if(!(v>0)||!n)return;
  S.goals.push({id:uid(),name:n,target:v,saved:0,useBal:false});
  $('#gn').value='';$('#gv').value='';save();render();
};

function drawChart(id,cfg){if(charts[id])charts[id].destroy();charts[id]=new Chart($('#'+id),cfg)}

function render(){
  const E=S.entries,months=[...new Set(E.map(e=>e.date.slice(0,7)))].sort();
  const selM=[...new Set(months.concat(curYM(),sel!=='all'?[sel]:[]))].sort();
  if(sel!=='all'&&!selM.includes(sel))sel='all';
  $('#sel').innerHTML='<option value="all">📅 Todos os meses</option>'+selM.map(m=>'<option value="'+esc(m)+'"'+(m===sel?' selected':'')+'>'+lab(m)+'</option>').join('');
  const cur=sel==='all'?E:E.filter(e=>e.date.startsWith(sel)),s=sums(cur);

  $('#kin').textContent=R(s.i);$('#kout').textContent=R(s.o);
  const kb=$('#kbal');kb.textContent=R(s.i-s.o);kb.className=s.i-s.o>=0?'in':'out';
  const prev=sel==='all'?0:E.filter(e=>!e.inv&&e.date.slice(0,7)<sel).reduce((a,e)=>a+(e.type==='in'?e.value:-e.value),0),fin=prev+(s.i-s.o);
  $('#kcar').classList.toggle('hid',sel==='all');
  $('#kprev').textContent=R(prev);$('#kprev').className=prev>=0?'in':'out';
  $('#kfin').textContent=R(fin);$('#kfin').className=fin>=0?'in':'out';
  const bm=bmonth(),bb=billsOf(bm),bp=bb.filter(b=>!b.paid[bm]).reduce((a,b)=>a+b.value,0);
  $('#kb2').innerHTML='<small>🧾 Contas ('+lab(bm)+')</small><b class="'+(bp>0?'out':'in')+'">'+(bb.length?(bp>0?R(bp)+' a pagar':'Tudo pago ✅'):'Nenhuma')+'</b>';
  const L=loans(),rec=L.filter(o=>o.saldo>0).reduce((a,o)=>a+o.saldo,0);
  $('#kl').innerHTML='<small>🤝 Empréstimos a receber</small><b class="'+(rec>0?'out':'in')+'">'+R(rec)+'</b>';

  if(tab==='r'){
    const mi=months.map(m=>sums(E.filter(e=>e.date.startsWith(m))));
    let run=0;const runs=mi.map(x=>(run+=x.i-x.o));
    $('#mt').innerHTML='<div class="h"><span>Mês</span><span>Recebido</span><span>Gasto</span><span>Sobrou</span><span>Saldo</span></div>'+
      (months.map((m,i)=>'<div><span>'+lab(m)+'</span><span>'+N(mi[i].i)+'</span><span>'+N(mi[i].o)+'</span><span class="'+(mi[i].i-mi[i].o>=0?'in':'out')+'">'+N(mi[i].i-mi[i].o)+'</span><span class="'+(runs[i]>=0?'in':'out')+'">'+N(runs[i])+'</span></div>').join('')||'<div><span style="text-align:left;color:var(--mut)">Sem dados ainda</span></div>');
    if(window.Chart){
      Chart.defaults.color='#c4b5fd';Chart.defaults.borderColor='#2a1647';
      drawChart('c1',{type:'bar',data:{labels:months.map(lab),datasets:[
        {label:'Recebido',data:mi.map(x=>x.i),backgroundColor:'#8b5cf6',borderRadius:5},
        {label:'Gasto',data:mi.map(x=>x.o),backgroundColor:'#f472b6',borderRadius:5}]},
        options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{position:'bottom',labels:{boxWidth:12}},tooltip:{callbacks:{label:c=>c.dataset.label+': '+R(c.parsed.y)}}},scales:{x:{grid:{display:false}},y:{beginAtZero:true,ticks:{maxTicksLimit:6,callback:v=>'R$ '+v.toLocaleString('pt-BR')}}}}});
      const by={};cur.filter(e=>!e.inv&&e.type==='out').forEach(e=>{const k=e.cat||'Outros';by[k]=(by[k]||0)+e.value});
      const top=Object.entries(by).sort((a,b)=>b[1]-a[1]).slice(0,8);
      $('#b2').style.height=Math.max(140,top.length*36+30)+'px';
      drawChart('c2',{type:'bar',data:{labels:top.map(t=>t[0]),datasets:[{data:top.map(t=>t[1]),backgroundColor:'#8b5cf6',borderRadius:5}]},
        options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{legend:{display:false},tooltip:{callbacks:{label:c=>R(c.parsed.x)}}},scales:{y:{grid:{display:false}},x:{beginAtZero:true,ticks:{maxTicksLimit:4,callback:v=>'R$ '+v.toLocaleString('pt-BR')}}}}});
    }
  }

  if(tab==='l'){
    document.querySelectorAll('#lseg button').forEach(b=>b.classList.toggle('on',b.dataset.m===lmode));
    $('#pl').classList.toggle('hid',lmode!=='l');$('#pc').classList.toggle('hid',lmode!=='c');
    if(lmode==='l'){
      const cats=[...new Set(E.filter(e=>!e.inv).map(e=>e.cat||'Outros'))].sort();
      $('#cl').innerHTML=[...new Set(BASE.concat(cats))].map(c=>'<option value="'+esc(c)+'">').join('');
      syncChips();
      const fc=$('#fcat'),pv=fc.value;
      fc.innerHTML='<option value="">Todas as categorias</option>'+cats.map(c=>'<option>'+esc(c)+'</option>').join('');fc.value=cats.includes(pv)?pv:'';
      const q=norm($('#fq').value);
      const list=cur.filter(e=>!e.inv&&(!fc.value||(e.cat||'Outros')===fc.value)&&(!q||norm(e.desc+' '+e.nota+' '+e.cat).includes(q))).sort((a,b)=>b.date.localeCompare(a.date));
      $('#cnt').textContent=list.length+' lançamento(s)';
      $('#lst').innerHTML=groupHTML(list,'',itemHTML,!!(q||fc.value))||'<p class="msg">Nada por aqui ainda.</p>';
    }else{
      const m=bmonth(),bl=billsOf(m),pend=bl.filter(b=>!b.paid[m]).reduce((a,b)=>a+b.value,0),npaid=bl.filter(b=>b.paid[m]).length;
      $('#bh').innerHTML='<button class="g" data-bm="-1">◀</button><span>🧾 Contas de '+lab(m)+'</span><button class="g" data-bm="1">▶</button>';
      $('#bs').innerHTML=bl.length?'<small>'+npaid+' de '+bl.length+' pagas</small><b class="'+(pend>0?'out':'in')+'">'+(pend>0?'Falta pagar '+R(pend):'Tudo pago ✅')+'</b>':'<small>Nenhuma conta neste mês. Adicione acima.</small>';
      $('#blst').innerHTML=bl.map(b=>{const p=b.paid[m];return '<div class="c it" style="grid-template-columns:1fr auto auto"><div><b>'+esc(b.name)+'</b><div class="m">Vence dia '+b.day+(b.rec?' · 🔁 todo mês':' · só este mês')+(late(b,m)?' · <span class="chip late">atrasada</span>':'')+(b.nota?' · '+esc(b.nota):'')+'</div></div><div style="text-align:right"><div class="v">'+R(b.value)+'</div><button class="pay'+(p?' on':'')+'" data-pay="'+esc(b.id)+'" data-pm="'+esc(m)+'">'+(p?'✓ Paga':'Marcar paga')+'</button></div><button class="x" data-bdel="'+esc(b.id)+'">✕</button></div>'}).join('');
    }
  }

  if(tab==='i'){
    const iv=E.filter(e=>e.inv),a=sums(iv);
    $('#ki').textContent=R(a.ii);$('#kt').textContent=R(a.io);
    const kh=$('#kh');kh.textContent=R(a.ii-a.io);kh.className=a.ii-a.io>=0?'in':'out';
    const ims=[...new Set(iv.map(e=>e.date.slice(0,7)))].sort(),ia=ims.map(m=>sums(iv.filter(e=>e.date.startsWith(m))));
    $('#imt').innerHTML='<div class="h"><span>Mês</span><span>Investi</span><span>Tirei</span><span>Saldo</span></div>'+(ims.map((m,k)=>'<div><span>'+lab(m)+'</span><span>'+N(ia[k].ii)+'</span><span>'+N(ia[k].io)+'</span><span class="'+(ia[k].ii-ia[k].io>=0?'in':'out')+'">'+N(ia[k].ii-ia[k].io)+'</span></div>').join('')||'<div><span style="text-align:left;color:var(--mut)">Sem movimentações</span></div>');
    if(window.Chart){
      Chart.defaults.color='#c4b5fd';Chart.defaults.borderColor='#2a1647';
      drawChart('c3',{type:'bar',data:{labels:ims.map(lab),datasets:[{label:'Investi',data:ia.map(x=>x.ii),backgroundColor:'#8b5cf6',borderRadius:5},{label:'Tirei',data:ia.map(x=>x.io),backgroundColor:'#f472b6',borderRadius:5}]},
        options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{position:'bottom',labels:{boxWidth:12}},tooltip:{callbacks:{label:c=>c.dataset.label+': '+R(c.parsed.y)}}},scales:{x:{grid:{display:false}},y:{beginAtZero:true,ticks:{maxTicksLimit:5,callback:v=>'R$ '+v.toLocaleString('pt-BR')}}}}});
    }
    $('#ilst').innerHTML=groupHTML(iv.slice().sort((a,b)=>b.date.localeCompare(a.date)),'i',itemHTML,false,hfInv)||'<p class="msg">Nenhuma movimentação ainda.</p>';
  }

  if(tab==='e'){
    $('#eres').innerHTML='<small>A receber no total</small><b class="'+(rec>0?'out':'in')+'">'+R(rec)+'</b>';
    document.querySelectorAll('#eseg button').forEach(b=>b.classList.toggle('on',b.dataset.v===eview));
    if(eview==='p')$('#elst').innerHTML=L.map(o=>'<div class="c it" style="grid-template-columns:1fr auto"><div><b>'+esc(o.nome)+'</b><div class="m">Emprestou '+R(o.out)+' · Voltou '+R(o.in)+(o.nota?' · '+esc(o.nota):'')+'</div></div><div class="v '+(o.saldo>0?'out':'in')+'">'+(o.saldo>0?'Falta '+R(o.saldo):'Quitado'+(o.saldo<0?' (+'+R(-o.saldo)+')':''))+'</div></div>').join('')||'<p class="msg">Nenhum empréstimo. Lance com a categoria “Empréstimo”.</p>';
    else $('#elst').innerHTML=groupHTML(E.filter(isLoan).sort((a,b)=>b.date.localeCompare(a.date)),'e',loanItem,false,hfLoan)||'<p class="msg">Nenhum empréstimo. Lance com a categoria “Empréstimo”.</p>';
  }

  if(tab==='m'){
    const bal=s2=>s2.i-s2.o,tot=bal(sums(E));
    $('#gl').innerHTML=S.goals.map(g=>{
      const base=g.useBal?tot:g.saved,pct=Math.max(0,Math.min(100,base/g.target*100)),falta=g.target-base;
      return '<div class="c"><div style="display:flex;justify-content:space-between;gap:8px;align-items:center"><b>'+esc(g.name)+'</b><button class="x" data-gdel="'+esc(g.id)+'">✕</button></div><div class="bar"><i style="width:'+pct+'%"></i></div><div>'+R(base)+' de '+R(g.target)+' ('+pct.toFixed(0)+'%)</div>'+
      (falta<=0?'<div class="ok">✅ Meta batida!</div>':'<div style="color:var(--p2)">Faltam '+R(falta)+'</div>')+
      '<label style="display:flex;gap:8px;align-items:center;color:var(--mut);margin-top:10px"><input type="checkbox" data-bal="'+esc(g.id)+'" style="width:auto"'+(g.useBal?' checked':'')+'> usar o que sobrou (saldo total)</label>'+
      (g.useBal?'':'<div class="fg" style="margin-top:8px"><input type="number" inputmode="decimal" step="0.01" min="0" placeholder="Guardar valor" data-sv="'+esc(g.id)+'"><button data-sadd="'+esc(g.id)+'">Guardar</button></div>')+'</div>';
    }).join('')||'<p class="msg">Crie sua primeira meta acima.</p>';
  }
}

document.addEventListener('click',e=>{
  const d=e.target.dataset;
  if(d.del){const x=S.entries.find(e=>e.id===d.del);if(x&&x.billId){const b=S.bills.find(y=>y.id===x.billId);if(b&&b.paid)delete b.paid[x.bm]}S.entries=S.entries.filter(e=>e.id!==d.del)}
  else if(d.gdel)S.goals=S.goals.filter(x=>x.id!==d.gdel);
  else if(d.sadd){const g=S.goals.find(x=>x.id===d.sadd),v=parseFloat(document.querySelector('[data-sv="'+CSS.escape(d.sadd)+'"]').value);if(g&&v>0)g.saved+=v;else return}
  else if(d.mg){openM[d.mg]=!(openM[d.mg]===undefined?(d.mg[0]==='e'||d.mg.slice(-7)===bmonth()):openM[d.mg])}
  else if(d.bm)sel=shiftM(bmonth(),+d.bm);
  else if(d.pay)togglePaid(d.pay,d.pm);
  else if(d.bdel)S.bills=S.bills.filter(x=>x.id!==d.bdel);
  else return;
  save();render();
});
document.addEventListener('change',e=>{
  const id=e.target.dataset.bal;if(!id)return;
  const g=S.goals.find(x=>x.id===id);if(g){g.useBal=e.target.checked;save();render()}
});
if(!S.entries.length)$('#msg').textContent='Toque em 📥 para importar sua planilha (.xlsx) ou vá em Lançar para adicionar valores.';
render();

// ---------- Perfil, boas-vindas e backup
const initial=()=>((S.profile&&S.profile.name)||'?').trim().charAt(0).toUpperCase();
const setAv=el=>{el.innerHTML=(S.profile&&S.profile.avatar)?'<img alt="" src="'+esc(S.profile.avatar)+'">':esc(initial())};
function renderProfile(){
  S.profile=S.profile||{};
  ['#avbi','#pav','#spav'].forEach(q=>setAv($(q)));
  $('#spn').textContent=S.profile.name||'';
  if(document.activeElement!==$('#pname'))$('#pname').value=S.profile.name||'';
  renderLock();renderDup();
  $('#pacc').innerHTML='<small>Seus dados</small><div style="font-size:14px">Ficam salvos neste aparelho. Se limpar o cache ou trocar de celular, use o backup abaixo para não perder nada.</div>';
}
function showSplash(){
  document.body.classList.remove('locked');
  renderProfile();setTab('r');
  const sp=$('#splash');sp.classList.remove('hid','out');
  setTimeout(()=>{sp.classList.add('out');setTimeout(()=>sp.classList.add('hid'),600)},2200);
}
$('#avb').onclick=()=>setTab('p');
$('#psave').onclick=()=>{S.profile=S.profile||{};S.profile.name=$('#pname').value.trim();save();renderProfile();flash('✓ Nome salvo')};
$('#pfoto').onclick=()=>$('#pfile').click();
$('#pfile').onchange=e=>{
  const f=e.target.files[0];e.target.value='';if(!f)return;
  const img=new Image(),u=URL.createObjectURL(f);
  img.onload=()=>{const n=192,c=document.createElement('canvas');c.width=c.height=n;const m=Math.min(img.width,img.height);
    c.getContext('2d').drawImage(img,(img.width-m)/2,(img.height-m)/2,m,m,0,0,n,n);URL.revokeObjectURL(u);
    S.profile=S.profile||{};S.profile.avatar=c.toDataURL('image/jpeg',.8);save();renderProfile();flash('✓ Foto atualizada')};
  img.onerror=()=>flash('Não consegui ler essa imagem');img.src=u;
};
$('#bexp').onclick=()=>{
  const a=document.createElement('a');
  a.href=URL.createObjectURL(new Blob([JSON.stringify(S)],{type:'application/json'}));
  a.download='meu-financeiro-backup-'+today()+'.json';
  document.body.appendChild(a);a.click();a.remove();flash('✓ Backup gerado');
};
$('#bimp').onclick=()=>$('#bfile').click();
$('#bfile').onchange=e=>{
  const f=e.target.files[0];e.target.value='';if(!f)return;
  const rd=new FileReader();
  rd.onload=ev=>{
    try{
      const d=JSON.parse(ev.target.result);
      if(!d||!Array.isArray(d.entries))throw 0;
      if(String(ev.target.result).length>8e6)throw 0;S=cleanState(d);
      reconcileBills();save();render();renderProfile();flash('✓ Backup restaurado');
    }catch(err){flash('Esse arquivo não é um backup válido')}
  };
  rd.readAsText(f);
};

// ---------- Bloqueio do app (senha + digital/rosto)
const LKEY='fin_lock',FKEY='fin_lock_f',RELOCK_MS=60000;
let BIO=false,lui='idle',lockCb=null,hiddenAt=0;
const getLock=()=>{try{const o=JSON.parse(localStorage.getItem(LKEY)||'null');return o&&o.salt&&o.hash?o:null}catch(e){return null}};
const putLock=o=>localStorage.setItem(LKEY,JSON.stringify(o));
const b64=a=>btoa(String.fromCharCode(...new Uint8Array(a)));
const unb64=s=>Uint8Array.from(atob(s),c=>c.charCodeAt(0));
const rnd=n=>crypto.getRandomValues(new Uint8Array(n));
async function hashPw(pw,salt,iter){
  const k=await crypto.subtle.importKey('raw',new TextEncoder().encode(pw),'PBKDF2',false,['deriveBits']);
  return b64(await crypto.subtle.deriveBits({name:'PBKDF2',hash:'SHA-256',salt,iterations:iter},k,256));
}
async function setPw(pw,keepCred){
  const old=getLock(),salt=rnd(16),iter=150000;
  putLock({salt:b64(salt),iter,hash:await hashPw(pw,salt,iter),cred:keepCred&&old?old.cred||'':''});
}
async function checkPw(pw){const l=getLock();if(!l)return true;return (await hashPw(pw,unb64(l.salt),l.iter))===l.hash}
const getF=()=>{try{return JSON.parse(localStorage.getItem(FKEY)||'{}')}catch(e){return{}}};
const waitSec=()=>{const f=getF();if((f.n||0)<5)return 0;const w=Math.min(300,15*Math.pow(2,f.n-5));return Math.max(0,Math.ceil((f.t+w*1000-Date.now())/1000))};
async function bioUnlock(){
  const l=getLock();if(!l||!l.cred)return false;
  try{await navigator.credentials.get({publicKey:{challenge:rnd(32),allowCredentials:[{type:'public-key',id:unb64(l.cred)}],userVerification:'required',timeout:60000}});return true}catch(e){return false}
}
async function bioEnroll(){
  try{
    const c=await navigator.credentials.create({publicKey:{challenge:rnd(32),rp:{name:'Meu Financeiro'},user:{id:rnd(16),name:'usuario',displayName:'Você'},
      pubKeyCredParams:[{type:'public-key',alg:-7},{type:'public-key',alg:-257}],
      authenticatorSelection:{authenticatorAttachment:'platform',userVerification:'required',residentKey:'discouraged'},timeout:60000,attestation:'none'}});
    const l=getLock();if(!l||!c)return false;l.cred=b64(c.rawId);putLock(l);return true;
  }catch(e){return false}
}
function showLock(cb){
  lockCb=cb||null;$('#lock').classList.remove('hid');$('#lpw').value='';$('#lmsg').textContent='';
  const l=getLock();$('#lbio').classList.toggle('hid',!(BIO&&l&&l.cred));
  setTimeout(()=>{try{$('#lpw').focus()}catch(e){}},50);
}
function openApp(){
  $('#lock').classList.add('hid');try{localStorage.removeItem(FKEY)}catch(e){}
  const c=lockCb;lockCb=null;if(c)c();
}
async function tryPw(){
  const w=waitSec();if(w>0){$('#lmsg').textContent='Muitas tentativas. Aguarde '+w+'s.';return}
  if(await checkPw($('#lpw').value)){openApp();return}
  const f=getF();f.n=(f.n||0)+1;f.t=Date.now();localStorage.setItem(FKEY,JSON.stringify(f));
  $('#lpw').value='';$('#lmsg').textContent=waitSec()>0?'Senha incorreta. Aguarde '+waitSec()+'s.':'Senha incorreta.';
}
$('#lgo').onclick=tryPw;
$('#lpw').onkeydown=e=>{if(e.key==='Enter')tryPw()};
$('#lbio').onclick=async()=>{if(await bioUnlock())openApp();else $('#lmsg').textContent='Não reconheci. Use a senha.'};
document.addEventListener('visibilitychange',()=>{
  if(document.hidden){hiddenAt=Date.now();return}
  if(getLock()&&hiddenAt&&Date.now()-hiddenAt>RELOCK_MS&&$('#lock').classList.contains('hid'))showLock();
});
function renderLock(){
  const el=$('#plock');if(!el)return;const l=getLock();let h='<small>🔒 Bloqueio do app</small>';
  if(lui==='idle'){
    if(!l)h+='<div style="font-size:14px;margin:4px 0 10px">Peça senha toda vez que abrir o app. Se esquecer a senha, só dá para entrar apagando os dados do site, então faça um backup antes.</div><button data-act="set" style="width:100%">Criar senha</button>';
    else h+='<b class="in" style="font-size:15px">Bloqueio ativo</b><div style="display:grid;gap:8px;margin-top:10px"><button class="g" data-act="change">Alterar senha</button>'+(BIO?(l.cred?'<button class="g" data-act="bioff">👆 Desativar digital / rosto</button>':'<button class="g" data-act="bion">👆 Ativar digital / rosto</button>'):'')+'<button class="g" data-act="remove" style="color:var(--bad)">Remover bloqueio</button></div>';
  }else{
    h+='<div style="display:grid;gap:8px;margin-top:8px">'+(lui!=='set'?'<input type="password" id="lp0" placeholder="Senha atual" autocomplete="current-password">':'')+(lui!=='remove'?'<input type="password" id="lp1" placeholder="Nova senha (mín. 4 caracteres)" autocomplete="new-password"><input type="password" id="lp2" placeholder="Repita a nova senha" autocomplete="new-password">':'')+'<button data-act="save">'+(lui==='remove'?'Remover bloqueio':'Salvar senha')+'</button><button class="g" data-act="cancel">Cancelar</button></div>';
  }
  el.innerHTML=h;
}
$('#plock').onclick=async e=>{
  const b=e.target.closest('button');if(!b)return;const a=b.dataset.act;
  if(a==='set'||a==='change'||a==='remove'){lui=a;renderLock();return}
  if(a==='cancel'){lui='idle';renderLock();return}
  if(a==='bion'){flash(await bioEnroll()?'✓ Digital / rosto ativado':'Não consegui ativar neste aparelho');renderLock();return}
  if(a==='bioff'){const l=getLock();if(l){l.cred='';putLock(l)}renderLock();flash('Digital / rosto desativado');return}
  if(a==='save'){
    const v=q=>($(q)?$(q).value:'');
    if(lui!=='set'&&!(await checkPw(v('#lp0')))){flash('Senha atual incorreta');return}
    if(lui==='remove'){localStorage.removeItem(LKEY);localStorage.removeItem(FKEY);lui='idle';renderLock();flash('Bloqueio removido');return}
    if(v('#lp1').length<4){flash('A senha precisa ter pelo menos 4 caracteres');return}
    if(v('#lp1')!==v('#lp2')){flash('As senhas não são iguais');return}
    await setPw(v('#lp1'),lui==='change');lui='idle';renderLock();flash('✓ Senha salva');
  }
};
(async()=>{
  try{BIO=!!(window.PublicKeyCredential&&await PublicKeyCredential.isUserVerifyingPlatformAuthenticatorAvailable())}catch(e){}
  renderLock();const l=getLock();
  if(!$('#lock').classList.contains('hid'))$('#lbio').classList.toggle('hid',!(BIO&&l&&l.cred));
})();

let dupSel=null;
function renderDup(){
  const el=$('#pdup');if(!el)return;let h='<small>🧹 Lançamentos duplicados</small>';
  if(!dupSel)h+='<div style="font-size:14px;margin:4px 0 10px">Procura lançamentos seus iguais aos que vieram da planilha (mesma data, valor e tipo).</div><button class="g" data-d="find" style="width:100%">Procurar duplicados</button>';
  else if(!dupSel.length)h+='<div style="font-size:14px;margin:6px 0">✅ Nenhum duplicado encontrado.</div><button class="g" data-d="cancel" style="width:100%">OK</button>';
  else h+='<div style="font-size:14px;margin:6px 0">Encontrei '+dupSel.length+' lançamento(s) seu(s) iguais aos da planilha. Vou remover estes e manter os da planilha:</div>'+dupSel.map(e=>'<div class="m" style="margin:4px 0;color:var(--mut);font-size:13px">'+e.date.slice(8)+'/'+e.date.slice(5,7)+' · '+esc(e.desc||'(sem descrição)')+' · '+(e.inv?'invest. ':'')+(e.type==='in'?'+':'−')+N(e.value)+'</div>').join('')+'<div class="fg" style="margin-top:10px"><button data-d="rm">Remover</button><button class="g" data-d="cancel">Cancelar</button></div>';
  el.innerHTML=h;
}
$('#pdup').onclick=e=>{
  const b=e.target.closest('button');if(!b)return;const a=b.dataset.d;
  if(a==='find')dupSel=dupList();
  else if(a==='rm'){const ids=new Set(dupSel.map(x=>x.id));S.entries=S.entries.filter(x=>!ids.has(x.id));save();render();flash('✓ '+ids.size+' duplicado(s) removido(s)');dupSel=null}
  else dupSel=null;
  renderDup();
};

S.profile=S.profile||{};
[['#fx',120],['#fn',200],['#fc',40],['#bn',60],['#bo',200],['#gn',60],['#ix',120],['#fq',60],['#pname',40]].forEach(([q,n])=>{const e=$(q);if(e)e.maxLength=n});
if(window.top!==window.self){document.body.innerHTML=''}
const rc=reconcileBills();
if(rc.n)$('#msg').textContent='Encontrei '+rc.n+' conta(s) paga(s) sem gasto lançado e lancei por você ('+R(rc.tot)+').';
if(getLock())showLock(showSplash);else showSplash();
if("serviceWorker" in navigator){navigator.serviceWorker.register("sw.js").catch(()=>{})}
