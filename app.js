const ALL_ESSENCES = ["Chêne","Hêtre","Frêne","Châtaignier","Tilleul","Peuplier","Érable sycomore","Érable champêtre","Tremble","Merisier","Érable plane","Bouleau","Charme","Douglas","Épicéa commun","Épicéa de Sitka","Sapin pectiné","Sapin de Vancouver","Pin sylvestre","Pin Laricio","Pin maritime"];
const DEFAULT_PROJECT_ESSENCES = ["Chêne","Châtaignier","Frêne"];
const DEFAULT_QUALITES = ["déclassé","sec","chauffage","câblage","chablis volis","bordure","Gélif"];
const DEFAULT_VISIBLE_QUALITES = ["déclassé","sec","chauffage"];
const DIAMETRES = [15,20,25,30,35,40,45,50,55,60,65,70,75,80,85,90,95,100,105,110,115,120,125];
const HAUTEURS = [2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,18,20,22,24,26,28];
const SUP_HAUTEURS = [2,3,4,5,6,7,8,9,10,12];
const TEMPLATE_FILE = 'modele-cubage-feuillus.xlsx';
const XLSX_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const SESSIONS_KEY='cubonsSessionsV5';
const ACTIVE_SESSION_KEY='cubonsActiveSessionV5';
const GLOVE_MODE_KEY='cubonsRainMode';
const BIG_FINGERS_MODE_KEY='cubonsBigFingersMode';
function uid(){return 's_'+Date.now().toString(36)+'_'+Math.random().toString(36).slice(2,7);}
function blankSession(name='Nouvelle session'){
  const now=new Date().toISOString();
  return {id:uid(), name, chantier:name, martelage:'', observations:'', libre:'', parcelles:[], trees:[], locked:false, exportHistory:[], projectEssences:[...DEFAULT_PROJECT_ESSENCES], customQualites:[], createdAt:now, updatedAt:now};
}
function normalizeSession(st){
  st ||= blankSession();
  // Nettoyage V15 propre : l'application ne gère aucun prix ni tarif interne.
  if('settings' in st) delete st.settings;
  st.trees ||= [];
  st.projectEssences ||= [...DEFAULT_PROJECT_ESSENCES];
  st.customQualites ||= [];
  st.parcelles ||= [];
  st.locked = !!st.locked;
  st.exportHistory ||= [];
  st.martelage ||= '';
  st.observations ||= '';
  st.libre ||= '';
  st.chantier ||= st.name || '';
  st.name ||= st.chantier || 'Session sans nom';
  st.trees.forEach((t,i)=>{ if(!t.numero) t.numero=i+1; });
  return st;
}
function loadSessions(){
  let list=[];
  try{list=JSON.parse(localStorage.getItem(SESSIONS_KEY)||'[]')||[];}catch(e){list=[];}
  if(!list.length){
    let old=null;
    try{old=JSON.parse(localStorage.getItem('cubageV12') || localStorage.getItem('cubageV11') || localStorage.getItem('cubageV10') || localStorage.getItem('cubageV9') || '{}');}catch(e){old=null;}
    if(old && (old.trees?.length || old.chantier)){old.id=uid(); old.name=old.chantier||'Ancienne session'; old.createdAt=old.createdAt||new Date().toISOString(); old.updatedAt=new Date().toISOString(); list=[normalizeSession(old)];}
    else list=[blankSession('Nouvelle session')];
  }
  return list.map(normalizeSession);
}
let sessions=loadSessions();
let activeSessionId=localStorage.getItem(ACTIVE_SESSION_KEY) || sessions[0].id;
let state=sessions.find(s=>s.id===activeSessionId) || sessions[0];
activeSessionId=state.id;
let current = {parcelle:null, essence:null, diametre:null, hauteur:null, qualite:[], hasSup:false, supHauteur:null};
let editIndex = null;
function save(){state.updatedAt=new Date().toISOString(); state.name=state.chantier||state.name||'Session sans nom'; sessions=sessions.map(s=>s.id===state.id?state:s); localStorage.setItem(SESSIONS_KEY,JSON.stringify(sessions)); localStorage.setItem(ACTIVE_SESSION_KEY,state.id);}
function isLocked(){return !!state.locked;}
function guardLocked(action='modifier cette session'){if(isLocked()){alert('Session verrouillée : déverrouillez-la pour '+action+'.'); return true;} return false;}
function setInputsDisabled(){const locked=isLocked(); document.querySelectorAll('#parametrages input,#parametrages textarea,#saisie button,#saisie input,#saisie select').forEach(el=>{ if(el.id==='exportModele'||el.id==='exportCsv'||el.id==='printPdf'||el.id==='gloveToggle'||el.id==='bigFingerToggle') return; el.disabled=locked; }); const badge=document.getElementById('lockStatus'); if(badge){badge.textContent=sessionStatusText(state); badge.className=locked?'status locked':'status open';} const btn=document.getElementById('toggleLock'); if(btn) btn.textContent=locked?'Déverrouiller la session':'Verrouiller la session';}
function toggleGloveMode(){document.body.classList.toggle('glove-mode'); localStorage.setItem(GLOVE_MODE_KEY, document.body.classList.contains('glove-mode')?'1':'0'); const b=document.getElementById('gloveToggle'); if(b)b.textContent=document.body.classList.contains('glove-mode')?'🌧️ Pluie activée':'🌧️ Pluie';}
function toggleBigFingersMode(){document.body.classList.toggle('big-fingers-mode'); localStorage.setItem(BIG_FINGERS_MODE_KEY, document.body.classList.contains('big-fingers-mode')?'1':'0'); const b=document.getElementById('bigFingerToggle'); if(b)b.textContent=document.body.classList.contains('big-fingers-mode')?'🖐️ Gros doigts activé':'🖐️ Gros doigts';}
function showFeedback(message){const el=document.getElementById('feedbackToast'); if(!el)return; el.textContent=message; el.classList.remove('hidden'); clearTimeout(window.__cubonsFeedbackTimer); window.__cubonsFeedbackTimer=setTimeout(()=>el.classList.add('hidden'),1400);}
function renderSessionBadge(){const el=document.getElementById('sessionBadge'); if(!el)return; const nb=(state?.trees||[]).length; el.textContent=`${sessionStatusText(state)} — ${state?.name||state?.chantier||'Session'} — ${nb} arbre${nb>1?'s':''}`;}
function adrianII(d,h){const a=97,b=1,k=0; return Math.pow((a-b*h-k*d)/100,2)*Math.PI*d*d/40000*h;}
function adrianI(d,h){return Math.PI*d*d/40000*h;}
function euro(n){return (n||0).toLocaleString('fr-FR',{maximumFractionDigits:0});}
function m3(n){return (n||0).toLocaleString('fr-FR',{minimumFractionDigits:2,maximumFractionDigits:2});}
function scrollToParcelle(){const el=document.getElementById('parcelleCard'); if(el) el.scrollIntoView({behavior:'smooth',block:'start'});}
function scrollToEssence(){const el=document.getElementById('essenceCard'); if(el) el.scrollIntoView({behavior:'smooth',block:'start'});}
function xmlEscape(s){return String(s ?? '').replace(/[<>&"']/g,m=>({'<':'&lt;','>':'&gt;','&':'&amp;','"':'&quot;',"'":'&apos;'}[m]));}
function normalizeQualites(q){
  if(Array.isArray(q)) return q.filter(Boolean);
  if(!q) return [];
  return String(q).split(' + ').map(x=>x.trim()).filter(Boolean);
}
function qualiteLabel(q){return normalizeQualites(q).join(' + ');}
function currentQualites(){current.qualite=normalizeQualites(current.qualite); return current.qualite;}
function hasQualite(q){return currentQualites().some(x=>x.toLowerCase()===String(q).toLowerCase());}
function toggleQualite(q){
  const arr=currentQualites();
  const found=arr.find(x=>x.toLowerCase()===String(q).toLowerCase());
  current.qualite = found ? arr.filter(x=>x!==found) : [...arr, q];
}
function validateSupHeight(show=true){
  if(current.essence==='Chêne' && current.supHauteur && current.hauteur && Number(current.supHauteur)>Number(current.hauteur)){
    if(show) alert('⚠️ La hauteur supérieure ne peut pas dépasser la hauteur totale');
    return false;
  }
  return true;
}
function sessionStatusText(s=state){
  if(s?.locked) return '🔒 Verrouillée';
  if((s?.exportHistory||[]).length) return '📤 Exportée';
  return '🟢 En cours';
}

function renderButtons(id, arr, key){const el=document.getElementById(id);el.innerHTML='';arr.forEach(v=>{const b=document.createElement('button');b.textContent=v;b.className=current[key]===v?'selected':'';b.onclick=()=>{const wasSelected=current[key]===v; if(key==='supHauteur' && !wasSelected && current.hauteur && Number(v)>Number(current.hauteur)){alert('⚠️ La hauteur supérieure ne peut pas dépasser la hauteur totale'); return;} current[key]=wasSelected?null:v; if(key==='essence'&&v!=='Chêne'){current.hasSup=false;current.supHauteur=null;} if(key==='supHauteur'){current.hasSup=!!current.supHauteur;} render();};el.appendChild(b);});}
function renderEssences(){const el=document.getElementById('essences'); el.innerHTML=''; state.projectEssences.forEach(e=>{const b=document.createElement('button');b.textContent=e;b.className=current.essence===e?'selected':'';b.onclick=()=>{current.essence=current.essence===e?null:e;if(e!=='Chêne'){current.hasSup=false;current.supHauteur=null;}render();};el.appendChild(b);}); const blank=document.createElement('button'); blank.textContent='+'; blank.title='Ajouter une essence'; blank.className='blank'; blank.onclick=()=>toggleEssencePicker(true); el.appendChild(blank); fillEssenceSelect();}
function fillEssenceSelect(){const s=document.getElementById('essenceSelect'); if(!s)return; const available=ALL_ESSENCES.filter(e=>!state.projectEssences.includes(e)); s.innerHTML=available.map(e=>`<option value="${xmlEscape(e)}">${xmlEscape(e)}</option>`).join('') || '<option value="">Toutes les essences sont déjà affichées</option>';}
function toggleEssencePicker(show){document.getElementById('essencePicker').className=show?'picker':'picker hidden';}
function confirmEssence(){if(guardLocked('ajouter une essence'))return; const e=document.getElementById('essenceSelect').value; if(!e)return; if(!state.projectEssences.includes(e)) state.projectEssences.push(e); current.essence=e; toggleEssencePicker(false); save(); render();}
function allQualites(){return [...DEFAULT_QUALITES, ...(state.customQualites||[]).filter(q=>!DEFAULT_QUALITES.includes(q))];}
function visibleQualites(){const extras=(state.customQualites||[]).filter(q=>!DEFAULT_VISIBLE_QUALITES.includes(q)); return [...DEFAULT_VISIBLE_QUALITES, ...extras];}
function renderQualites(){const el=document.getElementById('qualites');el.innerHTML='';visibleQualites().forEach(q=>{const b=document.createElement('button');b.textContent=q;b.className=hasQualite(q)?'selected':'';b.onclick=()=>{toggleQualite(q);render();};el.appendChild(b);}); const add=document.createElement('button'); add.textContent='+'; add.title='Ajouter un état / une qualité'; add.className='blank'; add.onclick=()=>toggleQualitePicker(true); el.appendChild(add); fillQualiteSelect(); const label=document.getElementById('qualiteResume'); if(label) label.textContent=qualiteLabel(current.qualite)||'sain';}
function fillQualiteSelect(){const s=document.getElementById('qualiteSelect'); if(!s)return; const available=allQualites().filter(q=>!visibleQualites().some(v=>v.toLowerCase()===q.toLowerCase())); s.innerHTML='<option value="">Choisir dans la liste…</option>'+available.map(q=>`<option value="${xmlEscape(q)}">${xmlEscape(q)}</option>`).join('');}
function toggleQualitePicker(show){const p=document.getElementById('qualitePicker'); if(p)p.className=show?'picker':'picker hidden';}
function confirmQualite(){if(guardLocked('ajouter une qualité'))return; const sel=(document.getElementById('qualiteSelect')?.value||'').trim(); const typed=(document.getElementById('qualiteInput')?.value||'').trim(); const q=typed||sel; if(!q)return; state.customQualites ||= []; const exists=visibleQualites().some(x=>x.toLowerCase()===q.toLowerCase()); if(!exists && !DEFAULT_VISIBLE_QUALITES.some(x=>x.toLowerCase()===q.toLowerCase())) state.customQualites.push(q); if(!hasQualite(q)) current.qualite=[...currentQualites(), q]; if(document.getElementById('qualiteInput'))document.getElementById('qualiteInput').value=''; toggleQualitePicker(false); save(); render();}
function calcCurrent(showAlert=false){if(!current.essence||!current.diametre||!current.hauteur)return null; if(!validateSupHeight(showAlert)) return null; let sup=0, sciage=0; if(current.essence==='Chêne'&&current.hasSup&&current.supHauteur){const hs=current.supHauteur;sup=adrianI(current.diametre,hs);sciage=adrianII(current.diametre,Math.max(0,current.hauteur-hs));}else{sciage=adrianII(current.diametre,current.hauteur);} return {sup,sciage,totalBO:sup+sciage};}
function renderPreview(){const p=document.getElementById('preview'); const c=calcCurrent(); if(!c){p.textContent='Sélectionnez une essence, un diamètre et une hauteur.';return;} p.innerHTML=`<div>Qualité supérieure : <strong>${m3(c.sup)} m³</strong></div><div>Sciage courant : <strong>${m3(c.sciage)} m³</strong></div><div>Total bois d’œuvre : <strong>${m3(c.totalBO)} m³</strong></div><p class="muted">Le modèle Excel recevra seulement les quantités par diamètre et hauteur.</p>`;}
function nextTreeNumber(){return state.trees.reduce((max,t)=>Math.max(max, Number(t.numero)||0),0)+1;}
function resetAfterSave(){current.diametre=null; current.hauteur=null; current.hasSup=false; current.supHauteur=null; current.qualite=[]; editIndex=null;}
function addTree(){if(guardLocked('ajouter un arbre'))return; const c=calcCurrent(true); if(!c)return alert('Essence, diamètre et hauteur sont nécessaires.'); readParamFields(); const previousNumero=editIndex!==null ? state.trees[editIndex]?.numero : null; const tree={...current, qualite:qualiteLabel(current.qualite)||null, ...c,numero:previousNumero||nextTreeNumber(),date:new Date().toISOString()}; const wasEdit=editIndex!==null; if(editIndex!==null){state.trees[editIndex]=tree;}else{state.trees.push(tree);} save(); resetAfterSave(); render(); showFeedback(wasEdit?`✅ Arbre #${tree.numero} modifié`:`✅ Arbre #${tree.numero} ajouté`); scrollToParcelle();}
function editTree(i){if(guardLocked('modifier un arbre'))return; const t=state.trees[i]; if(!t)return; if(t.parcelle && !state.parcelles.includes(t.parcelle)) state.parcelles.push(t.parcelle); if(!state.projectEssences.includes(t.essence))state.projectEssences.push(t.essence); current={parcelle:t.parcelle||null, essence:t.essence, diametre:t.diametre, hauteur:t.hauteur, qualite:normalizeQualites(t.qualite), hasSup:!!t.hasSup, supHauteur:t.supHauteur||null}; editIndex=i; render(); scrollToParcelle();}
function deleteTree(i){if(guardLocked('supprimer un arbre'))return; if(confirm('Confirmer la suppression de cet arbre ?')){state.trees.splice(i,1); if(editIndex===i)editIndex=null; save(); render();}}
function undoLastTree(){if(guardLocked('annuler le dernier arbre'))return; if(!state.trees.length){showFeedback('Aucun arbre à annuler'); return;} const t=state.trees.pop(); editIndex=null; save(); render(); showFeedback(`↩️ Arbre #${t.numero||''} annulé`); scrollToParcelle();}

function cancelEdit(){resetAfterSave(); render();}
function renderLast(){const el=document.getElementById('lastTrees'); const last=state.trees.map((t,i)=>({...t,i})).slice(-10).reverse(); el.innerHTML=last.map(t=>`<div class="tree"><span><strong>#${t.numero||t.i+1} — ${t.parcelle?xmlEscape(t.parcelle)+' — ':''}${t.essence}</strong> ${t.diametre} cm × ${t.hauteur} m ${qualiteLabel(t.qualite)?'— '+xmlEscape(qualiteLabel(t.qualite)):''}<br><span class="muted">BO ${m3(t.totalBO)} m³${t.sup?` — Sup. ${m3(t.sup)} m³`:''}</span></span><span class="tree-actions"><button class="mini" onclick="editTree(${t.i})">Modifier</button><button class="mini danger" onclick="deleteTree(${t.i})">×</button></span></div>`).join('')||'<p class="muted">Aucun arbre saisi.</p>';}
function displayEssence(t){return t.parcelle ? `${t.essence} ${t.parcelle}` : t.essence;}
function groupedEssence(){const g={}; state.trees.forEach(t=>{const label=displayEssence(t); g[label] ||= {nb:0,sup:0,sciage:0,totalBO:0}; g[label].nb++; g[label].sup+=t.sup; g[label].sciage+=t.sciage; g[label].totalBO+=t.totalBO;}); return g;}
function exportGroups(){const byEssence={}; state.trees.forEach(t=>{const q=qualiteLabel(t.qualite)||'sain'; const h=saisieHeightForTree(t); if(!h || h<=0) return; const label=displayEssence(t); const vol=isCheneSupTree(t)?t.sciage:t.totalBO; byEssence[label] ||= {total:0, qualities:{}}; byEssence[label].total+=vol; byEssence[label].qualities[q] ||= {essence:label, qualite:q, nb:0, sup:0, sciage:0, totalBO:0, trees:[]}; const g=byEssence[label].qualities[q]; g.nb++; g.sciage+=vol; g.totalBO+=vol; g.trees.push(t);}); return Object.values(byEssence).sort((a,b)=>b.total-a.total).flatMap(e=>Object.values(e.qualities).sort((a,b)=>b.totalBO-a.totalBO));}
function groupLabel(g){return g.qualite==='sain'?g.essence:`${g.essence} - ${g.qualite}`;}
function exportSheetName(index){return index===0?'Saisie ligne 1':String(index+1);}

function isCheneSupTree(t){return t.essence==='Chêne' && !!t.hasSup && !!t.supHauteur;}
function saisieHeightForTree(t){return isCheneSupTree(t) ? Math.max(0, t.hauteur - t.supHauteur) : t.hauteur;}
function countsForTreesWithHeight(trees, heightFn){const counts={}; trees.forEach(t=>{const h=heightFn(t); if(!h || h<=0) return; const key=`${t.diametre}|${h}`; counts[key]=(counts[key]||0)+1;}); return counts;}
function getSheetByName(entries, name){return entries.find(e=>(e.name||'')===name) || null;}
function plusValueTrees(){return state.trees.filter(isCheneSupTree);}
function renderSummary(){
  const g=groupedEssence();
  const rows=Object.entries(g)
    .sort((a,b)=>b[1].totalBO-a[1].totalBO)
    .map(([e,v])=>`<tr><td>${e}</td><td>${v.nb}</td><td>${m3(v.sup)}</td><td>${m3(v.sciage)}</td><td>${m3(v.totalBO)}</td></tr>`)
    .join('');
  document.getElementById('summary').innerHTML=`<p><strong>Chantier :</strong> ${state.chantier||''}</p><table><thead><tr><th>Essence</th><th>Nb</th><th>Sup.</th><th>Sciage</th><th>Total BO</th></tr></thead><tbody>${rows}</tbody></table>`;
}
function renderExportPlan(){const el=document.getElementById('exportPlan'); const groups=exportGroups(); const pv=plusValueTrees(); const rows=groups.map((g,i)=>`<div class="export-sheet"><strong>${exportSheetName(i)} — ${xmlEscape(groupLabel(g))}</strong><br><span class="muted">${g.nb} arbre(s) — ${m3(g.totalBO)} m³ BO courant</span></div>`); if(pv.length){rows.push(`<div class="export-sheet"><strong>Plus-value qualité 1 — Chêne - Qualité supérieure</strong><br><span class="muted">${pv.length} bille(s) de qualité supérieure</span></div>`);} el.innerHTML=rows.join('')||'<p class="muted">Aucune donnée à exporter.</p>';}

function resetProject(){if(guardLocked('réinitialiser la session'))return; state.trees=[]; state.parcelles=[]; state.projectEssences=[...DEFAULT_PROJECT_ESSENCES]; current={parcelle:null,essence:null,diametre:null,hauteur:null,qualite:[],hasSup:false,supHauteur:null}; editIndex=null; save(); render(); scrollToParcelle();}
function confirmReset(){if(confirm('⚠️ Réinitialiser le projet ? Tous les arbres saisis seront supprimés.')) resetProject();}
function recordExport(type, fileName){state.exportHistory ||= []; state.exportHistory.unshift({type, fileName, trees:(state.trees||[]).length, date:new Date().toISOString()}); save();}
function afterExport(type='Export', fileName=''){recordExport(type,fileName); render(); setTimeout(()=>{ if(confirm('Export lancé et enregistré dans l’historique. Voulez-vous verrouiller cette session ?')){state.locked=true; save(); render(); alert('Session verrouillée. Vous pourrez la déverrouiller depuis l’onglet Synthèse.');} else {alert('La session reste modifiable et conservée par sécurité.');}},300);}
function toggleLock(){state.locked=!state.locked; save(); render(); alert(state.locked?'Session verrouillée.':'Session déverrouillée.');}
function colToNum(col){return col.split('').reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);}
function colFromNum(n){let s=''; while(n>0){let m=(n-1)%26; s=String.fromCharCode(65+m)+s; n=Math.floor((n-1)/26);} return s;}
function cellRef(col,row){return `${col}${row}`;}
function cellRow(ref){return parseInt(ref.match(/\d+/)?.[0] || '0',10);}
function cellColNum(ref){return colToNum(ref.match(/[A-Z]+/)?.[0] || 'A');}
function getChildrenByTag(parent, tag){return Array.from(parent.getElementsByTagName(tag));}
function findSheetEntries(zip, workbookXml, relsXml){
  const parser=new DOMParser();
  const wb=parser.parseFromString(workbookXml,'application/xml');
  const rels=parser.parseFromString(relsXml,'application/xml');
  const relMap={};
  Array.from(rels.getElementsByTagName('Relationship')).forEach(r=>{relMap[r.getAttribute('Id')]=r.getAttribute('Target');});
  return Array.from(wb.getElementsByTagName('sheet')).map(s=>{const rid=s.getAttribute('r:id') || s.getAttribute('id'); let target=relMap[rid] || ''; if(target && !target.startsWith('xl/')) target='xl/'+target.replace(/^\.\.\//,''); return {name:s.getAttribute('name'), path:target};});
}
function getSaisieSheets(entries){const wanted=['Saisie ligne 1',...Array.from({length:11},(_,i)=>String(i+2))]; return wanted.map((name,idx)=>{const found=entries.find(e=>(e.name||'')===name); return found?{...found,num:idx+1}:null;}).filter(Boolean);}
function ensureRow(doc, sheetData, rowNum){let row=Array.from(sheetData.getElementsByTagName('row')).find(r=>parseInt(r.getAttribute('r'),10)===rowNum); if(row) return row; row=doc.createElementNS(XLSX_NS,'row'); row.setAttribute('r',String(rowNum)); const rows=Array.from(sheetData.getElementsByTagName('row')); const next=rows.find(r=>parseInt(r.getAttribute('r'),10)>rowNum); sheetData.insertBefore(row,next||null); return row;}
function removeCell(row, addr){Array.from(row.getElementsByTagName('c')).forEach(c=>{if(c.getAttribute('r')===addr) row.removeChild(c);});}
function setCellNumber(doc, sheetData, addr, value){const rowNum=cellRow(addr); const row=ensureRow(doc,sheetData,rowNum); removeCell(row,addr); const c=doc.createElementNS(XLSX_NS,'c'); c.setAttribute('r',addr); const v=doc.createElementNS(XLSX_NS,'v'); v.textContent=String(value); c.appendChild(v); const cells=Array.from(row.getElementsByTagName('c')); const n=cellColNum(addr); const next=cells.find(x=>cellColNum(x.getAttribute('r'))>n); row.insertBefore(c,next||null);}
function setCellText(doc, sheetData, addr, text){const rowNum=cellRow(addr); const row=ensureRow(doc,sheetData,rowNum); removeCell(row,addr); const c=doc.createElementNS(XLSX_NS,'c'); c.setAttribute('r',addr); c.setAttribute('t','inlineStr'); const is=doc.createElementNS(XLSX_NS,'is'); const t=doc.createElementNS(XLSX_NS,'t'); t.textContent=text; is.appendChild(t); c.appendChild(is); const cells=Array.from(row.getElementsByTagName('c')); const n=cellColNum(addr); const next=cells.find(x=>cellColNum(x.getAttribute('r'))>n); row.insertBefore(c,next||null);}
function clearRange(doc, sheetData, startCol, endCol, startRow, endRow){for(let r=startRow;r<=endRow;r++){const row=Array.from(sheetData.getElementsByTagName('row')).find(x=>parseInt(x.getAttribute('r'),10)===r); if(!row) continue; Array.from(row.getElementsByTagName('c')).forEach(c=>{const ref=c.getAttribute('r'); const cn=cellColNum(ref); if(cn>=colToNum(startCol)&&cn<=colToNum(endCol)) row.removeChild(c);});}}
function countsForGroup(g){return countsForTreesWithHeight(g.trees, saisieHeightForTree);}
function excelAddressFor(diametre, hauteur){const row = 5 + ((diametre - 15) / 5); const hIndex = HAUTEURS.indexOf(hauteur); if(!Number.isInteger(row) || row<5 || row>27 || hIndex<0) return null; const col = colFromNum(colToNum('D') + hIndex); return `${col}${row}`;}
async function forceWorkbookRecalculation(zip){
  const parser=new DOMParser(); const serializer=new XMLSerializer();
  const workbookXml=await zip.file('xl/workbook.xml').async('string');
  const doc=parser.parseFromString(workbookXml,'application/xml');
  const wb=doc.documentElement;
  let calcPr=doc.getElementsByTagName('calcPr')[0];
  if(!calcPr){calcPr=doc.createElementNS(XLSX_NS,'calcPr'); wb.appendChild(calcPr);}
  calcPr.setAttribute('calcMode','auto');
  calcPr.setAttribute('fullCalcOnLoad','1');
  calcPr.setAttribute('forceFullCalc','1');
  calcPr.setAttribute('calcOnSave','1');
  calcPr.setAttribute('iterate','0');
  zip.file('xl/workbook.xml', serializer.serializeToString(doc));
}

async function exportToTemplate(){
  if(!state.trees.length)return alert('Aucune donnée à exporter.');
  if(typeof JSZip==='undefined')return alert('Le module Excel n’est pas chargé. Rechargez la page.');
  const groups=exportGroups();
  const pvTrees=plusValueTrees();
  const res=await fetch(TEMPLATE_FILE);
  if(!res.ok)return alert('Modèle Excel introuvable dans l’application.');
  const buffer=await res.arrayBuffer();
  const zip=await JSZip.loadAsync(buffer);
  const workbookXml=await zip.file('xl/workbook.xml').async('string');
  const relsXml=await zip.file('xl/_rels/workbook.xml.rels').async('string');
  const entries=findSheetEntries(zip,workbookXml,relsXml);
  const sheets=getSaisieSheets(entries);
  const pvSheet=getSheetByName(entries,'Plus-value qualité 1');
  if(groups.length>sheets.length){alert(`Export impossible : ${groups.length} groupes essence/qualité, mais seulement ${sheets.length} feuilles prévues (Saisie ligne 1, puis 2 à 12) disponibles dans le modèle.`);return;}
  if(pvTrees.length && !pvSheet){alert('Export impossible : la feuille "Plus-value qualité 1" est introuvable dans le modèle Excel.');return;}
  const parser=new DOMParser(); const serializer=new XMLSerializer();
  for(let i=0;i<sheets.length;i++){
    const sheet=sheets[i]; const xml=await zip.file(sheet.path).async('string'); const doc=parser.parseFromString(xml,'application/xml'); const sheetData=doc.getElementsByTagName('sheetData')[0];
    clearRange(doc,sheetData,'D','X',5,27);
    if(i<groups.length){
      const g=groups[i]; setCellText(doc,sheetData,'B2',groupLabel(g));
      const counts=countsForGroup(g);
      for(const [key, count] of Object.entries(counts)){const [d,h]=key.split('|').map(Number); const addr=excelAddressFor(d,h); if(!addr){alert(`Arbre non exporté : diamètre ${d} cm, hauteur ${h} m hors grille Excel.`); continue;} setCellNumber(doc,sheetData,addr,count);}
    } else {
      setCellText(doc,sheetData,'B2','');
    }
    zip.file(sheet.path,serializer.serializeToString(doc));
  }
  if(pvSheet){
    const xml=await zip.file(pvSheet.path).async('string'); const doc=parser.parseFromString(xml,'application/xml'); const sheetData=doc.getElementsByTagName('sheetData')[0];
    clearRange(doc,sheetData,'D','X',5,27);
    if(pvTrees.length){
      setCellText(doc,sheetData,'B2','Chêne - Qualité supérieure');
      const counts=countsForTreesWithHeight(pvTrees, t=>t.supHauteur);
      for(const [key, count] of Object.entries(counts)){const [d,h]=key.split('|').map(Number); const addr=excelAddressFor(d,h); if(!addr){alert(`Qualité supérieure non exportée : diamètre ${d} cm, hauteur ${h} m hors grille Excel.`); continue;} setCellNumber(doc,sheetData,addr,count);}
    } else {
      setCellText(doc,sheetData,'B2','');
    }
    zip.file(pvSheet.path,serializer.serializeToString(doc));
  }
  if(zip.file('xl/calcChain.xml')) zip.remove('xl/calcChain.xml');
  await writeParametragesSheet(zip);
  await forceWorkbookRecalculation(zip);
  const blob=await zip.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  const a=document.createElement('a'); a.href=URL.createObjectURL(blob); const safe=(state.chantier||'cubage').replace(/[^a-z0-9àâçéèêëîïôûùüÿñæœ -]/gi,'').replace(/\s+/g,'_'); a.download=`Cubons_${safe}.xlsx`; a.click(); afterExport('Excel',a.download);
}
function exportCsv(){if(!state.trees.length)return alert('Aucune donnée à exporter.'); const groups=exportGroups(); let lines=[]; groups.forEach((g,i)=>{lines.push(`${exportSheetName(i)};${groupLabel(g)}`); lines.push('Essence;Qualite;Diametre;Hauteur;Nombre'); const counts=countsForGroup(g); Object.entries(counts).sort().forEach(([key,n])=>{const [d,h]=key.split('|'); lines.push(`${g.essence};${g.qualite};${d};${h};${n}`);}); lines.push('');}); const pv=plusValueTrees(); if(pv.length){lines.push('Plus-value qualité 1;Chêne - Qualité supérieure'); lines.push('Essence;Qualite;Diametre;Hauteur;Nombre'); const counts=countsForTreesWithHeight(pv,t=>t.supHauteur); Object.entries(counts).sort().forEach(([key,n])=>{const [d,h]=key.split('|'); lines.push(`Chêne;Qualité supérieure;${d};${h};${n}`);}); lines.push('');} const blob=new Blob([lines.join('\n')],{type:'text/csv;charset=utf-8'}); const a=document.createElement('a'); a.href=URL.createObjectURL(blob); a.download=`Cubons_${(state.chantier||'cubage').replace(/[^a-z0-9àâçéèêëîïôûùüÿñæœ -]/gi,'').replace(/\s+/g,'_')}.csv`; a.click(); afterExport('CSV',a.download);}
function buildPrintArea(){const groups=exportGroups(); const rows=groups.map((g,i)=>`<div class="print-page"><h1>${exportSheetName(i)} — ${xmlEscape(groupLabel(g))}</h1><p><strong>Chantier :</strong> ${xmlEscape(state.chantier||'')}</p><table><thead><tr><th>Diamètre</th><th>Hauteur</th><th>Nombre</th></tr></thead><tbody>${Object.entries(countsForGroup(g)).sort().map(([key,n])=>{const [d,h]=key.split('|'); return `<tr><td>${d}</td><td>${h}</td><td>${n}</td></tr>`}).join('')}</tbody></table><div class="totals">${g.nb} arbre(s) — ${m3(g.totalBO)} m³ BO courant</div></div>`); const pv=plusValueTrees(); if(pv.length){const counts=countsForTreesWithHeight(pv,t=>t.supHauteur); rows.push(`<div class="print-page"><h1>Plus-value qualité 1 — Chêne - Qualité supérieure</h1><p><strong>Chantier :</strong> ${xmlEscape(state.chantier||'')}</p><table><thead><tr><th>Diamètre</th><th>Hauteur</th><th>Nombre</th></tr></thead><tbody>${Object.entries(counts).sort().map(([key,n])=>{const [d,h]=key.split('|'); return `<tr><td>${d}</td><td>${h}</td><td>${n}</td></tr>`}).join('')}</tbody></table></div>`);} document.getElementById('printArea').innerHTML=rows.join('');}
function printPdf(){if(!state.trees.length)return alert('Aucune donnée à exporter.'); buildPrintArea(); window.print(); afterExport('PDF','Impression PDF');}

function fmtDate(iso){try{return new Date(iso).toLocaleString('fr-FR',{day:'2-digit',month:'2-digit',hour:'2-digit',minute:'2-digit'});}catch(e){return ''}}
function setActiveTab(id){document.querySelectorAll('nav button,.tab').forEach(x=>x.classList.remove('active')); const b=document.querySelector(`nav button[data-tab="${id}"]`); if(b)b.classList.add('active'); const t=document.getElementById(id); if(t)t.classList.add('active'); render();}
function readParamFields(){
  const c=document.getElementById('chantier'); const m=document.getElementById('martelage'); const o=document.getElementById('observations'); const l=document.getElementById('libre');
  if(c) state.chantier=c.value.trim(); if(m) state.martelage=m.value.trim(); if(o) state.observations=o.value; if(l) state.libre=l.value;
  state.name=state.chantier||state.name||'Session sans nom';
}
function renderParamFields(){
  const c=document.getElementById('chantier'); const m=document.getElementById('martelage'); const o=document.getElementById('observations'); const l=document.getElementById('libre');
  if(c && c.value!==state.chantier)c.value=state.chantier||''; if(m && m.value!==state.martelage)m.value=state.martelage||''; if(o && o.value!==state.observations)o.value=state.observations||''; if(l && l.value!==state.libre)l.value=state.libre||'';
}
function createSession(){const name=(prompt('Nom du chantier / session ?','Forêt + parcelle')||'').trim(); if(!name)return; readParamFields(); save(); const s=normalizeSession(blankSession(name)); sessions.unshift(s); state=s; activeSessionId=s.id; current={parcelle:null,essence:null,diametre:null,hauteur:null,qualite:[],hasSup:false,supHauteur:null}; editIndex=null; save(); setActiveTab('parametrages');}
function resumeSession(id){readParamFields(); save(); const s=sessions.find(x=>x.id===id); if(!s)return; state=normalizeSession(s); activeSessionId=state.id; current={parcelle:null,essence:null,diametre:null,hauteur:null,qualite:[],hasSup:false,supHauteur:null}; editIndex=null; save(); setActiveTab('saisie');}
function deleteSession(id){if(sessions.length<=1)return alert('Il faut conserver au moins une session.'); const s=sessions.find(x=>x.id===id); if(!confirm(`Supprimer la session “${s?.name||''}” ?`))return; sessions=sessions.filter(x=>x.id!==id); if(state.id===id){state=sessions[0]; activeSessionId=state.id;} save(); render();}
function exportSession(id){resumeSession(id); setActiveTab('synthese');}
function renderSessions(){const el=document.getElementById('sessionsList'); if(!el)return; el.innerHTML=sessions.map(s=>`<div class="tree"><span><strong>${xmlEscape(s.name||s.chantier||'Session sans nom')}</strong>${s.locked?' <span class="status locked">Verrouillée</span>':' <span class="status open">En cours</span>'}${s.id===state.id?' <span class="muted">(active)</span>':''}<br><span class="muted">${(s.trees||[]).length} arbre(s) — ${((s.exportHistory||[]).length)} export(s) — dernière modification : ${fmtDate(s.updatedAt)}</span></span><span class="tree-actions"><button class="mini" onclick="resumeSession('${s.id}')">Reprendre</button><button class="mini" onclick="exportSession('${s.id}')">Exporter</button><button class="mini danger" onclick="deleteSession('${s.id}')">×</button></span></div>`).join('');}
function renderExportHistory(){const el=document.getElementById('exportHistory'); if(!el)return; const hist=state.exportHistory||[]; if(!hist.length){el.innerHTML='<p class="muted">Aucun export enregistré pour cette session.</p>';return;} el.innerHTML=hist.map(x=>`<div class="export-sheet"><strong>${xmlEscape(x.type||'Export')} — ${fmtDate(x.date)}</strong><br><span class="muted">${xmlEscape(x.fileName||'')} — ${x.trees||0} arbre(s)</span></div>`).join('');}
function renderParcelles(){const el=document.getElementById('parcelles'); if(!el)return; el.innerHTML=''; (state.parcelles||[]).forEach((parc,idx)=>{const wrap=document.createElement('div'); wrap.className='parcel-wrap'; const b=document.createElement('button'); b.textContent=parc; b.className=current.parcelle===parc?'selected':''; b.onclick=()=>{current.parcelle=current.parcelle===parc?null:parc; render();}; const edit=document.createElement('button'); edit.textContent='✎'; edit.className='mini'; edit.onclick=()=>{const nv=(prompt('Modifier la parcelle',parc)||'').trim(); if(!nv)return; state.parcelles[idx]=nv; state.trees.forEach(t=>{if(t.parcelle===parc)t.parcelle=nv;}); if(current.parcelle===parc)current.parcelle=nv; save(); render();}; const del=document.createElement('button'); del.textContent='×'; del.className='mini danger'; del.onclick=()=>{if(confirm(`Supprimer la parcelle “${parc}” ? Les arbres déjà saisis conserveront leur libellé.`)){state.parcelles.splice(idx,1); if(current.parcelle===parc)current.parcelle=null; save(); render();}}; wrap.appendChild(b); wrap.appendChild(edit); wrap.appendChild(del); el.appendChild(wrap);}); if(!state.parcelles.length) el.innerHTML='<p class="muted one-line">Aucune parcelle ajoutée. La saisie peut rester sans parcelle.</p>';}
function addParcelle(){if(guardLocked('ajouter une parcelle'))return; const input=document.getElementById('newParcelleName'); let name=(input?.value||'').trim(); if(!name) name=(prompt('Ajouter une parcelle forestière','PF ')||'').trim(); if(!name)return; if(!state.parcelles.includes(name))state.parcelles.push(name); current.parcelle=name; if(input)input.value=''; save(); render();}
function sheetXmlTemplate(){return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="${XLSX_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/></worksheet>`;}
async function writeParametragesSheet(zip){
  const parser=new DOMParser(); const serializer=new XMLSerializer();
  let workbookXml=await zip.file('xl/workbook.xml').async('string');
  let relsXml=await zip.file('xl/_rels/workbook.xml.rels').async('string');
  const wb=parser.parseFromString(workbookXml,'application/xml');
  const rels=parser.parseFromString(relsXml,'application/xml');
  const entries=findSheetEntries(zip,workbookXml,relsXml);
  let entry=entries.find(e=>e.name==='Paramétrages');
  if(!entry){
    const relNodes=Array.from(rels.getElementsByTagName('Relationship'));
    const maxRid=Math.max(0,...relNodes.map(r=>parseInt((r.getAttribute('Id')||'').replace('rId',''),10)).filter(Number.isFinite));
    const rid='rId'+(maxRid+1);
    const wsNums=entries.map(e=>parseInt((e.path||'').match(/sheet(\d+)\.xml/)?.[1]||'0',10)).filter(Boolean);
    const sheetNum=Math.max(0,...wsNums)+1;
    const target=`worksheets/sheet${sheetNum}.xml`;
    const path=`xl/${target}`;
    const rel=rels.createElementNS('http://schemas.openxmlformats.org/package/2006/relationships','Relationship');
    rel.setAttribute('Id',rid); rel.setAttribute('Type','http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'); rel.setAttribute('Target',target); rels.documentElement.appendChild(rel);
    const sheets=wb.getElementsByTagName('sheets')[0];
    const maxSheetId=Math.max(0,...Array.from(wb.getElementsByTagName('sheet')).map(sh=>parseInt(sh.getAttribute('sheetId'),10)).filter(Number.isFinite));
    const sh=wb.createElementNS(XLSX_NS,'sheet'); sh.setAttribute('name','Paramétrages'); sh.setAttribute('sheetId',String(maxSheetId+1)); sh.setAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','r:id',rid); sheets.insertBefore(sh,sheets.firstChild);
    zip.file('xl/workbook.xml',serializer.serializeToString(wb));
    zip.file('xl/_rels/workbook.xml.rels',serializer.serializeToString(rels));
    const ct=parser.parseFromString(await zip.file('[Content_Types].xml').async('string'),'application/xml');
    const ov=ct.createElementNS('http://schemas.openxmlformats.org/package/2006/content-types','Override'); ov.setAttribute('PartName',`/${path}`); ov.setAttribute('ContentType','application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'); ct.documentElement.appendChild(ov); zip.file('[Content_Types].xml',serializer.serializeToString(ct));
    zip.file(path,sheetXmlTemplate()); entry={name:'Paramétrages',path};
  }
  const xml=await zip.file(entry.path).async('string'); const doc=parser.parseFromString(xml,'application/xml'); const sheetData=doc.getElementsByTagName('sheetData')[0];
  ['A1','A3','B3','A5','B5','A7','B7','A9','B9','T25','A82','A83','A84'].forEach(addr=>{const row=Array.from(sheetData.getElementsByTagName('row')).find(r=>parseInt(r.getAttribute('r'),10)===cellRow(addr)); if(row) removeCell(row,addr);});
  setCellText(doc,sheetData,'A1','Paramétrages');
  setCellText(doc,sheetData,'A3','Chantier / parcelle'); setCellText(doc,sheetData,'B3',state.chantier||'');
  setCellText(doc,sheetData,'A5','Martelage / estimation'); setCellText(doc,sheetData,'B5',state.martelage||'');
  setCellText(doc,sheetData,'A7','Observations / points importants'); setCellText(doc,sheetData,'B7',state.observations||'');
  setCellText(doc,sheetData,'A9','Entrée libre'); setCellText(doc,sheetData,'B9',state.libre||'');
  setCellText(doc,sheetData,'T25',state.martelage||'');
  setCellText(doc,sheetData,'A82',state.martelage||'');
  setCellText(doc,sheetData,'A83',state.observations||'');
  setCellText(doc,sheetData,'A84',state.libre||'');
  zip.file(entry.path,serializer.serializeToString(doc));
}

function duplicateLastTree(){
  if(guardLocked('dupliquer un arbre'))return;
  const t=(state.trees||[])[state.trees.length-1];
  if(!t){showFeedback('Aucun arbre à dupliquer'); return;}
  if(t.parcelle && !state.parcelles.includes(t.parcelle)) state.parcelles.push(t.parcelle);
  if(!state.projectEssences.includes(t.essence)) state.projectEssences.push(t.essence);
  current={parcelle:t.parcelle||null, essence:t.essence, diametre:t.diametre, hauteur:t.hauteur, qualite:normalizeQualites(t.qualite), hasSup:!!t.hasSup, supHauteur:t.supHauteur||null};
  editIndex=null;
  render();
  showFeedback('🔁 Dernier arbre repris');
  scrollToParcelle();
}
function render(){readParamFields(); renderSessionBadge(); renderParamFields(); renderSessions(); renderParcelles(); renderEssences(); renderButtons('diametres',DIAMETRES,'diametre'); renderButtons('hauteurs',HAUTEURS,'hauteur'); renderButtons('supHauteurs',SUP_HAUTEURS,'supHauteur'); renderQualites(); document.getElementById('diametreValue').textContent=current.diametre||'—'; document.getElementById('hauteurValue').textContent=current.hauteur||'—'; document.getElementById('supHauteurValue').textContent=current.supHauteur||'—'; document.getElementById('cheneSupCard').style.display=current.essence==='Chêne'?'block':'none'; document.getElementById('supOptions').className=''; renderPreview(); renderLast(); renderSummary(); renderExportPlan(); renderExportHistory(); setInputsDisabled(); document.getElementById('addTree').textContent=editIndex!==null?'Enregistrer la modification':'Ajouter l’arbre'; document.getElementById('cancelEdit').className=editIndex!==null?'secondary':'secondary hidden'; save();}
document.querySelectorAll('nav button').forEach(b=>b.onclick=()=>setActiveTab(b.dataset.tab));
document.getElementById('newSession').onclick=createSession;
document.getElementById('confirmEssence').onclick=confirmEssence; document.getElementById('confirmQualite').onclick=confirmQualite;
document.getElementById('addParcelle').onclick=addParcelle;
['chantier','martelage','observations','libre'].forEach(id=>{const el=document.getElementById(id); if(el) el.oninput=()=>{readParamFields(); save(); renderSessions(); renderSummary(); renderExportPlan();};});
document.getElementById('addTree').onclick=addTree; const undoBtn=document.getElementById('undoLastTree'); if(undoBtn) undoBtn.onclick=undoLastTree; document.getElementById('cancelEdit').onclick=cancelEdit; document.getElementById('exportModele').onclick=exportToTemplate; document.getElementById('exportCsv').onclick=exportCsv; document.getElementById('printPdf').onclick=printPdf; document.getElementById('clearAll').onclick=confirmReset; document.getElementById('toggleLock').onclick=toggleLock; document.getElementById('gloveToggle').onclick=toggleGloveMode; const bigBtn=document.getElementById('bigFingerToggle'); if(bigBtn)bigBtn.onclick=toggleBigFingersMode; const dupBtn=document.getElementById('duplicateTree'); if(dupBtn)dupBtn.onclick=duplicateLastTree;
if(localStorage.getItem(GLOVE_MODE_KEY)==='1'){document.body.classList.add('glove-mode');} if(localStorage.getItem(BIG_FINGERS_MODE_KEY)==='1'){document.body.classList.add('big-fingers-mode');}  const __rainBtn=document.getElementById('gloveToggle'); if(__rainBtn)__rainBtn.textContent=document.body.classList.contains('glove-mode')?'🌧️ Pluie activée':'🌧️ Pluie'; const __bigBtn=document.getElementById('bigFingerToggle'); if(__bigBtn)__bigBtn.textContent=document.body.classList.contains('big-fingers-mode')?'🖐️ Gros doigts activé':'🖐️ Gros doigts';
if('serviceWorker' in navigator){navigator.serviceWorker.register('service-worker.js');}
render();
