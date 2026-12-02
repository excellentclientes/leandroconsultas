import { cloud } from "./firebase-sync.js";
const $=id=>document.getElementById(id);
const LS={get(k,d){try{const v=localStorage.getItem(k);return v?JSON.parse(v):d}catch(e){return d}},set(k,v){try{localStorage.setItem(k,JSON.stringify(v))}catch(e){}}};
const DEF={key:'',url:'https://apicpf.com/api/consulta?cpf={doc}',hdr:'X-API-KEY',delay:600,limit:500,used:0};
let cfg=Object.assign({},DEF,LS.get('sp_cfg',{}));
let results=LS.get('sp_results',[]);          // histórico de consultas
let rows=[],cols=[],view=[],page=0,sortCol=null,sortDir=1,running=false,stopFlag=false,consulted=new Set(results.map(r=>r.doc));

/* ---------- utilidades ---------- */
const norm=s=>String(s??'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().trim();
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const fmt=n=>n.toLocaleString('pt-BR');
const sleep=ms=>new Promise(r=>setTimeout(r,ms));
function cpfOk(c){
  if(c.length!==11||/^(\d)\1+$/.test(c))return false;
  for(let t=9;t<11;t++){let s=0;for(let i=0;i<t;i++)s+=+c[i]*(t+1-i);s=(s*10)%11%10;if(s!==+c[t])return false}
  return true;
}
const FEM=new Set('RAQUEL RUTH ISABEL BEATRIZ INES CARMEN IRIS ELIANE VIVIANE ADRIANE SIMONE JOICE ALICE LUCIANE SUELI SUELEN KELLY KARINE MICHELE MICHELLE DENISE ELISABETE JANETE SOLANGE NILCE LILIAN LILIANE MARILENE IVONE IVANE ROSANGELA ROSANE ROSELI ROSE AMANDA JOSEFINA NAIR ESTER ESTHER LIS LUZ SABRINE CAROL MABEL DEBORAH GISELE GISELLE JAQUELINE JACKELINE CRISTIANE CRISLAINE CLEIDE ELAINE ZENAIDE MADALENA HELOISE EDNEIA'.split(' '));
const MASC_A=new Set('LUCA JOSHUA NICOLA COSTA GUSTAVA'.split(' ').filter(n=>n!=='GUSTAVA'));
function guess(nome){
  const p=norm(nome).split(/\s+/)[0]||'';if(!p)return '?';
  if(FEM.has(p))return 'F';
  if(p.endsWith('A'))return MASC_A.has(p)?'M':'F';
  if(/(O|R|S|L|N|M|D|K|T|U|Z|C|H|B|G|P)$/.test(p))return 'M';
  return '?';
}
function parseDate(v){
  if(!v)return null;v=String(v).trim();let m;
  if(m=v.match(/^(\d{2})\/(\d{2})\/(\d{4})/))return new Date(+m[3],+m[2]-1,+m[1]);
  if(m=v.match(/^(\d{4})-(\d{2})-(\d{2})/))return new Date(+m[1],+m[2]-1,+m[3]);
  if(m=v.match(/^(\d{2})-(\d{2})-(\d{4})/))return new Date(+m[3],+m[2]-1,+m[1]);
  return null;
}
function age(d){const n=new Date();let a=n.getFullYear()-d.getFullYear();const m=n.getMonth()-d.getMonth();if(m<0||(m===0&&n.getDate()<d.getDate()))a--;return a}
function normSex(s){s=norm(s);if(!s)return '';if(/^(M|MASC|MASCULINO|MALE|H|HOMEM)/.test(s))return 'M';if(/^(F|FEM|FEMININO|FEMALE|MULHER)/.test(s))return 'F';return ''}

/* ---------- navegação ---------- */
document.querySelectorAll('#nav button').forEach(b=>b.onclick=()=>{
  document.querySelectorAll('#nav button').forEach(x=>x.classList.toggle('on',x===b));
  document.querySelectorAll('.tab').forEach(t=>t.classList.toggle('on',t.id==='t-'+b.dataset.t));
  if(b.dataset.t==='res')renderResults();
});
function goTab(t){document.querySelector(`#nav [data-t=${t}]`).click()}

/* ---------- cota ---------- */
function renderQuota(){
  const left=cfg.limit-cfg.used,c=$('quotaChip');
  c.textContent=`Consultas: ${fmt(cfg.used)} / ${fmt(cfg.limit)}`;
  c.className='chip'+(left<=0?' out':left<=50?' low':'');
}

/* ---------- importação ---------- */
const drop=$('drop');
drop.onclick=()=>$('file').click();
drop.ondragover=e=>{e.preventDefault();drop.classList.add('over')};
drop.ondragleave=()=>drop.classList.remove('over');
drop.ondrop=e=>{e.preventDefault();drop.classList.remove('over');if(e.dataTransfer.files[0])load(e.dataTransfer.files[0])};
$('file').onchange=e=>{if(e.target.files[0])load(e.target.files[0])};

async function load(f){
  $('dropTitle').textContent='Lendo '+f.name+'…';$('dropSub').textContent='Aguarde, arquivos grandes levam alguns segundos';
  await sleep(50);
  try{
    const buf=await f.arrayBuffer();
    const wb=XLSX.read(buf,{type:'array',cellDates:false});
    const ws=wb.Sheets[wb.SheetNames[0]];
    const json=XLSX.utils.sheet_to_json(ws,{defval:'',raw:false});
    if(!json.length)throw new Error('A planilha está vazia.');
    cols=Object.keys(json[0]);
    const kDoc=cols.find(c=>/^(DOCUMENTO|CPF|DOC)$/.test(norm(c)))||cols.find(c=>/DOC|CPF/.test(norm(c)));
    const kNome=cols.find(c=>/^NOME/.test(norm(c)))||cols.find(c=>/NOME/.test(norm(c)));
    const kSex=cols.find(c=>/^(SEXO|GENERO)$/.test(norm(c)));
    if(!kDoc)throw new Error('Coluna de documento não encontrada (esperado: DOCUMENTO ou CPF).');
    const seen=new Set();let inv=0;
    rows=json.map((r,i)=>{
      let d=String(r[kDoc]).replace(/\D/g,'');
      if(d.length>0&&d.length<11)d=d.padStart(11,'0');
      const nome=kNome?String(r[kNome]):'';
      let status='ok';
      if(!cpfOk(d))status='inv';else if(seen.has(d))status='dup';else seen.add(d);
      if(status!=='ok')inv++;
      const sx=kSex?normSex(r[kSex]):'';
      return{i,doc:d,nome,raw:r,status,pred:sx||guess(nome),predSrc:sx?'planilha':'nome'};
    });
    showData(f.name);
    if(inv)log(`${fmt(inv)} linhas com documento inválido ou duplicado (não serão consultadas).`,'y');
    DB.save({name:f.name,cols,rows}).then(ok=>{if(!ok)log('Não foi possível guardar a planilha neste navegador (ela sumirá ao recarregar).','y')});
  }catch(err){
    $('dropTitle').textContent='Erro ao ler o arquivo';$('dropSub').textContent=err.message;
  }
}
function fillUF(){
  const k=cols.find(c=>norm(c)==='UF');const s=$('fUF');s.innerHTML='<option value="">Todas as UF</option>';
  if(!k)return;[...new Set(rows.map(r=>r.raw[k]).filter(Boolean))].sort().forEach(u=>s.insertAdjacentHTML('beforeend',`<option>${esc(u)}</option>`));
}
function stats(){
  const ok=rows.filter(r=>r.status==='ok');
  $('sTot').textContent=fmt(rows.length);$('sVal').textContent=fmt(ok.length);$('sInv').textContent=fmt(rows.length-ok.length);
  $('sPM').textContent=fmt(ok.filter(r=>r.pred==='M').length);$('sPF').textContent=fmt(ok.filter(r=>r.pred==='F').length);
  $('sCons').textContent=fmt(rows.filter(r=>consulted.has(r.doc)).length);
}

/* ---------- tabela ---------- */
['q','fSex','fUF','fSt'].forEach(id=>$(id).oninput=()=>{page=0;applyFilters()});
function applyFilters(){
  const q=norm($('q').value),sx=$('fSex').value,uf=$('fUF').value,st=$('fSt').value;
  const kUF=cols.find(c=>norm(c)==='UF');
  view=rows.filter(r=>{
    if(sx&&r.pred!==sx)return false;
    if(uf&&r.raw[kUF]!==uf)return false;
    if(st==='n'&&consulted.has(r.doc))return false;
    if(st==='c'&&!consulted.has(r.doc))return false;
    if(q&&!norm(Object.values(r.raw).join(' ')).includes(q))return false;
    return true;
  });
  if(sortCol!==null)view.sort((a,b)=>String(a.raw[sortCol]).localeCompare(String(b.raw[sortCol]),'pt-BR',{numeric:true})*sortDir);
  renderTable();
}
function renderTable(){
  const PS=50,tot=Math.max(1,Math.ceil(view.length/PS));page=Math.min(page,tot-1);
  $('tbl').tHead.innerHTML='<tr>'+cols.map(c=>`<th data-c="${esc(c)}">${esc(c)}${sortCol===c?(sortDir>0?' ↑':' ↓'):''}</th>`).join('')+'<th>SEXO (nome)</th><th>STATUS</th></tr>';
  $('tbl').tHead.querySelectorAll('th[data-c]').forEach(th=>th.onclick=()=>{const c=th.dataset.c;if(sortCol===c)sortDir*=-1;else{sortCol=c;sortDir=1}applyFilters()});
  $('tbl').tBodies[0].innerHTML=view.slice(page*PS,page*PS+PS).map(r=>{
    const s=r.status==='inv'?'<span class="tag er">inválido</span>':r.status==='dup'?'<span class="tag wn">duplicado</span>':consulted.has(r.doc)?'<span class="tag ok">consultado</span>':'<span class="tag q">pendente</span>';
    const p=r.pred==='?'?'<span class="tag q">?</span>':`<span class="tag ${r.pred}">${r.pred==='M'?'Masc.':'Fem.'}</span>`;
    return'<tr>'+cols.map(c=>`<td>${esc(r.raw[c])}</td>`).join('')+`<td>${p}</td><td>${s}</td></tr>`;
  }).join('')||`<tr><td class="empty" colspan="${cols.length+2}">Nada encontrado</td></tr>`;
  $('pgInfo').textContent=`${fmt(view.length)} registros · página ${page+1} de ${tot}`;
  $('pgPrev').disabled=page===0;$('pgNext').disabled=page>=tot-1;
}
$('pgPrev').onclick=()=>{page--;renderTable()};$('pgNext').onclick=()=>{page++;renderTable()};

/* ---------- objetivo ---------- */
const goal=()=>({M:{qty:+$('mQty').value||0,min:+$('mMin').value||0,max:+$('mMax').value||0},F:{qty:+$('fQty').value||0,min:+$('fMin').value||0,max:+$('fMax').value||0}});
const listOf=s=>results.filter(r=>r.lista===s);
function renderGoals(){
  const g=goal();
  for(const s of ['M','F']){
    const n=listOf(s).length,q=g[s].qty,p=q?Math.min(100,n/q*100):100,k=s.toLowerCase();
    $(k+'Bar').style.width=p+'%';$(k+'Txt').textContent=`${n} de ${q} encontrados`+(n>=q&&q>0?' ✓':'');
  }
  $('bgRes').style.display=results.some(r=>r.lista)?'inline':'none';$('bgRes').textContent=results.filter(r=>r.lista).length;
}
['mQty','mMin','mMax','fQty','fMin','fMax'].forEach(id=>$(id).oninput=()=>{renderGoals();syncState()});

/* ---------- log ---------- */
function log(t,c=''){const l=$('log'),d=document.createElement('div');d.className=c;d.textContent=new Date().toLocaleTimeString('pt-BR')+'  '+t;l.appendChild(d);l.scrollTop=l.scrollHeight}

/* ---------- consulta ---------- */
function pickNext(){
  const g=goal(),needM=g.M.qty-listOf('M').length,needF=g.F.qty-listOf('F').length;
  const opt=$('optSex').checked,rand=$('optRand').checked;
  let pool=rows.filter(r=>r.status==='ok'&&!consulted.has(r.doc));
  if(!$('optSkip').checked)pool=rows.filter(r=>!consulted.has(r.doc)&&r.doc);
  if(opt)pool=pool.filter(r=>r.pred==='?'||(r.pred==='M'&&needM>0)||(r.pred==='F'&&needF>0));
  if(!pool.length)return null;
  return rand?pool[Math.floor(Math.random()*pool.length)]:pool[0];
}
function extract(j){
  const d=(j&&(j.data||j.result||j.dados))||j||{};
  const pick=(o,ks)=>{for(const k of ks){if(o[k]!=null&&o[k]!=='')return o[k]}return ''};
  return{nome:pick(d,['nome','name','nome_completo']),nasc:pick(d,['data_nascimento','dataNascimento','nascimento','birth_date','birthDate','data_nasc']),sexo:normSex(pick(d,['genero','sexo','gender','sex']))};
}
async function consult(r){
  const url=cfg.url.replace('{doc}',encodeURIComponent(r.doc));
  const headers={Accept:'application/json'};if(cfg.hdr&&cfg.key)headers[cfg.hdr]=cfg.key;
  let res;
  try{res=await fetch(url,{headers})}
  catch(e){throw{fatal:true,msg:'Falha de rede ou bloqueio do navegador (CORS). Se a API não permitir chamadas diretas do navegador, será preciso um pequeno servidor intermediário. Consulta não contabilizada.'}}
  cfg.used++;LS.set('sp_cfg',cfg);renderQuota();syncState();
  if(res.status===401||res.status===403)throw{fatal:true,msg:`API recusou a chave (HTTP ${res.status}). Verifique nas configurações (engrenagem).`};
  if(res.status===429)throw{fatal:true,msg:'Limite de requisições da API atingido (HTTP 429). Aguarde e tente de novo.'};
  const entry={doc:r.doc,nome:r.nome,nasc:'',idade:'',sexo:'',lista:'',status:'ok',obs:''};
  let j=null;try{j=await res.json()}catch(e){}
  if(!res.ok){entry.status=res.status===404?'nao_encontrado':'erro';entry.obs='HTTP '+res.status;return entry}
  const x=extract(j);
  const dt=parseDate(x.nasc);
  if(x.nome)entry.nome=entry.nome||x.nome;
  if(!dt){entry.status='sem_data';entry.obs='API não retornou data de nascimento';return entry}
  entry.nasc=dt.toLocaleDateString('pt-BR');entry.idade=age(dt);
  entry.sexo=x.sexo||(r.pred!=='?'?r.pred:'');
  entry.sexoFonte=x.sexo?'api':'nome';
  if(!entry.sexo){entry.obs='sexo indefinido';return entry}
  const g=goal()[entry.sexo];
  if(listOf(entry.sexo).length>=g.qty){entry.obs='quantidade deste sexo já completa';return entry}
  if(entry.idade<g.min||entry.idade>g.max){entry.obs=`idade ${entry.idade} fora da faixa`;return entry}
  entry.lista=entry.sexo;return entry;
}
async function run(){
  if(!rows.length){alert('Importe a planilha primeiro.');goTab('dados');return}
  if(!cfg.key){alert('Cadastre a chave da API na engrenagem (canto superior direito).');openCfg();return}
  const g=goal();if(g.M.qty+g.F.qty===0){alert('Defina a quantidade desejada.');return}
  running=true;stopFlag=false;$('btnRun').disabled=true;$('btnStop').disabled=false;
  let n=0,startM=listOf('M').length,startF=listOf('F').length,reason='';
  log('Consulta iniciada.','g');
  while(!stopFlag){
    const g=goal();
    if(listOf('M').length>=g.M.qty&&listOf('F').length>=g.F.qty){reason='Objetivo concluído! 🎉';break}
    if(cfg.used>=cfg.limit){reason='Limite de consultas da API atingido.';break}
    const r=pickNext();
    if(!r){reason='Fila esgotada para o que ainda falta. Desmarque "consultar só nomes do sexo que falta" ou revise as faixas.';break}
    try{
      const e=await consult(r);n++;
      results.push(e);consulted.add(r.doc);LS.set('sp_results',results);cloud.saveResult(e);
      const lbl=`${r.doc.slice(0,3)}.***.***-${r.doc.slice(-2)} ${e.nome||''}`;
      if(e.lista)log(`✔ ${lbl} · ${e.idade} anos · ${e.lista==='M'?'homem':'mulher'} → adicionado à lista`,'g');
      else log(`✖ ${lbl} · ${e.obs||e.status}`,e.status==='erro'?'r':'');
      renderGoals();stats();
      $('runTxt').textContent=`Consultas desta rodada: ${n} · restantes na cota: ${cfg.limit-cfg.used}`;
      $('runBar').style.width=Math.min(100,cfg.used/cfg.limit*100)+'%';
      $('runInfo').textContent='Consultando…';
      if(cfg.delay)await sleep(cfg.delay);
    }catch(err){
      if(err&&err.fatal){reason=err.msg;log(reason,'r');break}
      reason='Erro inesperado: '+(err&&err.message||err);log(reason,'r');break;
    }
  }
  if(stopFlag&&!reason)reason='Interrompido por você.';
  running=false;$('btnRun').disabled=false;$('btnStop').disabled=true;$('runInfo').textContent=reason;
  log(reason,reason.startsWith('Objetivo')?'g':'y');
  log(`Nesta rodada: +${listOf('M').length-startM} homens, +${listOf('F').length-startF} mulheres.`);
  applyFilters();renderGoals();
}
$('btnRun').onclick=run;$('btnStop').onclick=()=>{stopFlag=true};

/* ---------- resultados ---------- */
function listTable(el,arr,withSex){
  el.innerHTML=arr.length?'<thead><tr><th>Documento</th><th>Nome</th><th>Nasc.</th><th>Idade</th>'+(withSex?'<th>Resultado</th>':'')+'</tr></thead><tbody>'+arr.map(r=>
    `<tr><td>${esc(r.doc)}</td><td>${esc(r.nome)}</td><td>${esc(r.nasc)}</td><td>${esc(r.idade)}</td>`+(withSex?`<td>${esc(r.obs||r.status)}</td>`:'')+'</tr>').join('')+'</tbody>'
    :'<tbody><tr><td class="empty">Nenhum ainda</td></tr></tbody>';
}
function renderResults(){
  const M=listOf('M'),F=listOf('F');
  $('cM').textContent=M.length;$('cF').textContent=F.length;
  listTable($('tM'),M,false);listTable($('tF'),F,false);
  listTable($('tH'),results.filter(r=>!r.lista).slice().reverse(),true);
}
const EXP_COLS=['DOCUMENTO','NOME','LOGRADOURO','NUMERO','CEP','CIDADE','DDD','TELEFONE','UF'];
function expRow(r){
  const row=rows.find(x=>x.doc===r.doc),o={};
  const get=c=>{if(row){const k=Object.keys(row.raw).find(k=>norm(k)===c);if(k&&row.raw[k]!=='')return row.raw[k]}return ''};
  for(const c of EXP_COLS){
    let v=get(c);
    if(!v&&c==='DOCUMENTO')v=r.doc;
    if(!v&&c==='NOME')v=r.nome;
    o[c]=v;
    if(c==='NOME')o['SEXO']=r.lista==='M'?'Masculino':r.lista==='F'?'Feminino':'';
  }
  o['DATA NASCIMENTO']=r.nasc;o['IDADE']=r.idade;
  return o;
}
function dataset(){
  const M=listOf('M').map(expRow),F=listOf('F').map(expRow);
  return{M,F,ALL:[...M,...F],H:results.filter(r=>!r.lista).map(r=>({DOCUMENTO:r.doc,NOME:r.nome,NASCIMENTO:r.nasc,IDADE:r.idade,RESULTADO:r.obs||r.status}))};
}
$('btnXlsx').onclick=()=>{
  const d=dataset();if(!d.ALL.length&&!d.H.length){alert('Ainda não há resultados.');return}
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(d.ALL),'Lista');
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(d.M),'Homens');
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(d.F),'Mulheres');
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(d.H),'Historico');
  XLSX.writeFile(wb,'listas-selecionadas.xlsx');
};
$('btnCsv').onclick=()=>{
  const d=dataset();if(!d.ALL.length){alert('Ainda não há resultados.');return}
  const csv='\ufeff'+XLSX.utils.sheet_to_csv(XLSX.utils.json_to_sheet(d.ALL),{FS:';'});
  const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([csv],{type:'text/csv;charset=utf-8'}));a.download='listas-selecionadas.csv';a.click();
};

/* ---------- configurações ---------- */
function openCfg(){
  $('cKey').value=cfg.key;$('cUrl').value=cfg.url;$('cHdr').value=cfg.hdr;$('cDelay').value=cfg.delay;$('cLimit').value=cfg.limit;$('cUsed').value=cfg.used;
  $('modal').classList.add('on');
}
$('btnCfg').onclick=openCfg;$('cCancel').onclick=()=>$('modal').classList.remove('on');
$('modal').onclick=e=>{if(e.target.id==='modal')$('modal').classList.remove('on')};
$('cSave').onclick=()=>{
  cfg={key:$('cKey').value.trim(),url:$('cUrl').value.trim()||DEF.url,hdr:$('cHdr').value.trim(),delay:Math.max(0,+$('cDelay').value||0),limit:Math.max(1,+$('cLimit').value||500),used:Math.max(0,+$('cUsed').value||0)};
  LS.set('sp_cfg',cfg);renderQuota();syncState();$('modal').classList.remove('on');
};
$('btnClear').onclick=()=>{
  if(!confirm('Apagar o histórico de consultas e as listas salvas neste navegador? (O contador de consultas usadas não muda.)'))return;
  results=[];consulted=new Set();LS.set('sp_results',results);cloud.clear();renderGoals();stats();applyFilters();renderResults();$('modal').classList.remove('on');
};


/* ---------- planilha persistente (IndexedDB) ---------- */
const DB={
  open(){return new Promise((res,rej)=>{const q=indexedDB.open('leandro_consultas',1);q.onupgradeneeded=()=>q.result.createObjectStore('kv');q.onsuccess=()=>res(q.result);q.onerror=()=>rej(q.error)})},
  async save(v){try{const db=await this.open();return await new Promise(res=>{const t=db.transaction('kv','readwrite');t.objectStore('kv').put(v,'planilha');t.oncomplete=()=>res(true);t.onerror=()=>res(false);t.onabort=()=>res(false)})}catch(e){return false}},
  async get(){try{const db=await this.open();return await new Promise(res=>{const q=db.transaction('kv').objectStore('kv').get('planilha');q.onsuccess=()=>res(q.result||null);q.onerror=()=>res(null)})}catch(e){return null}}
};
function showData(name,restored){
  $('dropTitle').textContent=name;
  $('dropSub').textContent=fmt(rows.length)+(restored?' linhas recuperadas deste navegador · clique para trocar o arquivo':' linhas carregadas · clique para trocar o arquivo');
  fillUF();$('dataArea').style.display='block';
  $('bgRows').style.display='inline';$('bgRows').textContent=fmt(rows.length);
  page=0;applyFilters();stats();
}
async function restoreData(){
  const d=await DB.get();if(!d||!d.rows||!d.rows.length)return;
  rows=d.rows;cols=d.cols;
  showData(d.name,true);
  log(`Planilha "${d.name}" recuperada (${fmt(rows.length)} linhas). Quem já foi consultado continua marcado e não será consultado de novo.`,'y');
}

renderQuota();renderGoals();
if(results.length)log(`${results.length} consultas anteriores recuperadas deste navegador.`,'y');

restoreData();

/* ---------- nuvem (Firebase) ---------- */
let syncT=null;
function syncState(){clearTimeout(syncT);syncT=setTimeout(()=>cloud.saveState({used:cfg.used,limit:cfg.limit,goal:goal()}),400)}
cloud.onStatus((k,t)=>{const c=$('cloudChip');c.textContent=t;c.className='chip cloud '+k});
(async()=>{
  const d=await cloud.load();if(!d)return;
  const inCloud=new Set(d.results.map(r=>r.doc));
  d.results.forEach(r=>{if(!consulted.has(r.doc)){results.push(r);consulted.add(r.doc)}});
  results.filter(r=>!inCloud.has(r.doc)).forEach(r=>cloud.saveResult(r));
  LS.set('sp_results',results);
  if(d.state){
    if(d.state.used>cfg.used)cfg.used=d.state.used;
    if(d.state.limit)cfg.limit=d.state.limit;
    LS.set('sp_cfg',cfg);
    const g=d.state.goal;
    if(g)for(const [s,p] of [['M','m'],['F','f']])if(g[s]){$(p+'Qty').value=g[s].qty;$(p+'Min').value=g[s].min;$(p+'Max').value=g[s].max}
  }
  renderQuota();renderGoals();stats();if(rows.length)applyFilters();
  if(results.length)log(`${results.length} consultas sincronizadas com a nuvem.`,'y');
})();
