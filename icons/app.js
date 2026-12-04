import { initializeApp } from "https://www.gstatic.com/firebasejs/13.4.0/firebase-app.js";
import { getAuth, onAuthStateChanged, signInWithEmailAndPassword, signOut } from "https://www.gstatic.com/firebasejs/13.4.0/firebase-auth.js";
import { getFirestore, collection, doc, getDocs, onSnapshot, setDoc, deleteDoc, writeBatch, runTransaction, serverTimestamp, addDoc } from "https://www.gstatic.com/firebasejs/13.4.0/firebase-firestore.js";

const $ = id => document.getElementById(id);

// Se conserva Firebase Authentication. Esta versión inicial no consulta ni modifica
// las colecciones de producción existentes.
const firebaseConfig = {
  apiKey: "AIzaSyCPFKeVPFpsFSdvnK6fjjhWfo8H949lon0",
  authDomain: "krokicol-gestor-produccion.firebaseapp.com",
  projectId: "krokicol-gestor-produccion",
  storageBucket: "krokicol-gestor-produccion.firebasestorage.app",
  messagingSenderId: "1076212200191",
  appId: "1:1076212200191:web:6c0b0b1ef071af136f52ca"
};

const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);

const sections = {
  programacion: {
    title: "Programación",
    description: "Planificación de producción, referencia, lote y formatos asociados."
  },
  areas: {
    title: "Áreas de Producción",
    description: "Seguimiento de la información de cada área y etapa del proceso."
  },
  operarios: {
    title: "Registro de Operarios",
    description: "Administración del registro y la información de los operarios."
  },
  inventario: {
    title: "Inventario",
    description: "Control y consulta de inventario."
  },
  formatos: {
    title: "Formatos Guía",
    description: "Biblioteca de los formatos base que utilizará el gestor."
  }
};

$("loginForm").addEventListener("submit", async event => {
  event.preventDefault();
  const button = $("loginButton");
  $("loginMessage").textContent = "";
  button.disabled = true;
  button.textContent = "Ingresando…";
  try {
    await signInWithEmailAndPassword(auth, $("loginEmail").value.trim(), $("loginPassword").value);
  } catch (error) {
    const messages = {
      "auth/invalid-credential": "El correo o la contraseña no son correctos.",
      "auth/user-not-found": "No existe un usuario con ese correo.",
      "auth/wrong-password": "La contraseña no es correcta.",
      "auth/too-many-requests": "Demasiados intentos. Espera un momento y vuelve a intentarlo."
    };
    $("loginMessage").textContent = messages[error.code] || "No se pudo iniciar sesión. Verifica los datos y tu conexión.";
  } finally {
    button.disabled = false;
    button.textContent = "Ingresar";
  }
});

$("logoutButton").addEventListener("click", async () => {
  if (confirm("¿Quieres cerrar tu sesión?")) await signOut(auth);
});

function showHome() {
  $("operariosView").hidden = true;
  $("homeScreen").hidden = false;
  $("sectionView").hidden = true;
  $("formatsView").hidden = true;
  $("programacionView").hidden = true;
  $("inventoryView").hidden = true;
  $("blankFormatsView").hidden = true;
}
function hideMainViews(){["homeScreen","sectionView","formatsView","programacionView","inventoryView","blankFormatsView","operariosView"].forEach(id=>{const el=$(id);if(el)el.hidden=true;});}
function openSection(key) {
  if (key === "operarios") { hideMainViews(); $("operariosView").hidden = false; renderOperariosLots(); return; }
  if (key === "formatos") { hideMainViews(); $("formatsView").hidden = false; renderFormats(); return; }
  if (key === "formatos-blanco") { hideMainViews(); $("blankFormatsView").hidden = false; resetBlankFormats(); return; }
  if (key === "programacion") { $("homeScreen").hidden = true; $("sectionView").hidden = true; $("formatsView").hidden = true; $("programacionView").hidden = false; $("inventoryView").hidden = true; showLotList(); return; }
  if (key === "inventario") { $("homeScreen").hidden = true; $("sectionView").hidden = true; $("formatsView").hidden = true; $("programacionView").hidden = true; $("inventoryView").hidden = false; startInventory(); return; }
  const section = sections[key]; if (!section) return;
  $("sectionTitle").textContent = section.title; $("sectionDescription").textContent = section.description;
  $("homeScreen").hidden = true; $("sectionView").hidden = false; $("formatsView").hidden = true; $("programacionView").hidden = true;
}
document.querySelectorAll("[data-section]").forEach(button => {
  button.addEventListener("click", () => openSection(button.dataset.section));
});
$("backHome").addEventListener("click", showHome);
$("formatsBack").addEventListener("click", showHome);

onAuthStateChanged(auth, user => {
  $("authScreen").hidden = !!user;
  $("homeScreen").hidden = !user;
  $("sectionView").hidden = true;
  $("formatsView").hidden = true;
  $("programacionView").hidden = true;
  $("inventoryView").hidden = true;
  $("blankFormatsView").hidden = true;
  $("operariosView").hidden = true;
});



// PROGRAMACIÓN: registros locales en esta primera etapa; no modifica Firestore.
const PROGRAM_KEY="kroki_programaciones_v1";
const FORMAT_OPTIONS=[["capellada","Capellada"],["correas","Correas"],["planta","Planta"],["pegue","Pegue 1"],["linea","Línea"],["empaque","Empaque"]];
let currentProgramId=null, draftSelectedFormats=[];
function getPrograms(){try{return JSON.parse(localStorage.getItem(PROGRAM_KEY)||"[]")}catch{return []}}
function savePrograms(x){localStorage.setItem(PROGRAM_KEY,JSON.stringify(x))}
function makeId(){return "lot_"+Date.now()+"_"+Math.random().toString(36).slice(2,8)}
function showLotList(){$("programListView").hidden=false;$("programEditorView").hidden=true;renderLotList()}
function renderLotList(){const lots=getPrograms().sort((a,b)=>(b.updatedAt||"").localeCompare(a.updatedAt||""));$("lotList").innerHTML=lots.length?lots.map(x=>`<article class="lot-row"><div class="lot-name">${escapeHtml(x.reference||"Sin referencia")} - ${escapeHtml(x.lot||"Sin lote")}</div><div class="lot-row-actions"><span class="lot-status ${x.status==="finished"?"finished":"in-progress"}">${x.status==="finished"?"Terminado":"En proceso"}</span><button class="button small-button" data-edit-lot="${escapeHtml(x.id)}">${x.status==="finished"?"Ver":"Editar"}</button></div></article>`).join(""):'<div class="empty-lots"><strong>Aún no hay lotes registrados</strong><span>Selecciona “Añadir programación” para crear el primero.</span></div>';document.querySelectorAll("[data-edit-lot]").forEach(b=>b.addEventListener("click",()=>openProgram(b.dataset.editLot)))}
function openProgram(id=null){
  currentProgramId=id;
  const old=id?getPrograms().find(x=>x.id===id):null;
  if(id&&!old)return;
  $("programListView").hidden=true;$("programEditorView").hidden=false;
  $("editorTitle").textContent=old?`${old.reference} - ${old.lot}`:"Nueva programación";
  const locked=old?.status==="finished";
  $("editorMessage").textContent=locked?"Lote terminado: consulta de solo lectura.":"";
  const now=new Date(),today=`${now.getFullYear()}-${String(now.getMonth()+1).padStart(2,"0")}-${String(now.getDate()).padStart(2,"0")}`;
  const data=old||{reference:"",lot:"",startDate:"",endDate:"",sizes:"",programDate:today,colors:Array.from({length:4},(_,i)=>({name:`COLOR ${i+1}`})),formats:[],capellada:Array(4).fill(""),correas:Array(4).fill("")};
  ["pReference","pLot","pStartDate","pEndDate","pSizes","pProgramDate","pMixSLabel","pMixLLabel"].forEach(k=>$(k).disabled=!!locked);
  $("saveProgramButton").hidden=!!locked;$("finishProgramButton").hidden=!!locked;$("openFormatPicker").disabled=!!locked;
  $("pReference").value=data.reference||"";$("pStartDate").value=data.startDate||"";$("pEndDate").value=data.endDate||"";$("pSizes").value=data.sizes||"";$("pProgramDate").value=data.programDate||today;
  $("pLot").value=data.lot||"";
  $("pMixSLabel").value=data.mixSLabel??"S";$("pMixLLabel").value=data.mixLLabel??"L";
  draftSelectedFormats=[...(data.formats||[])];
  renderColorRows(data.colors||[]);
  renderAreaRows("capelladaRows",data.capellada||[],locked);renderAreaRows("correasRows",data.correas||[],locked);
  document.querySelectorAll("#programEditorView input,#programEditorView textarea").forEach(el=>{if(locked)el.disabled=true});
  $("addColorRow").disabled=!!locked;document.querySelectorAll("[data-remove-color]").forEach(btn=>btn.disabled=!!locked);
  renderSelectedFormatChips();updateReferenceSuggestions();
}
function renderColorRows(colors){
  const rows = colors?.length ? colors : [{name:"COLOR 1"},{name:"COLOR 2"},{name:"COLOR 3"},{name:"COLOR 4"}];
  $("mainColorRows").innerHTML=rows.map((c,i)=>`<tr>
    <td><div class="color-cell"><input data-color="${i}" data-field="name" aria-label="Color ${i+1}" value="${escapeHtml(c.name||"")}" placeholder="Color ${i+1}"><button class="remove-color" type="button" data-remove-color="${i}" aria-label="Eliminar color ${i+1}" title="Eliminar color">×</button></div></td>
    <td><input data-color="${i}" data-field="rfe" value="${escapeHtml(c.rfe||"")}" aria-label="RFE color ${i+1}"></td>
    <td><input type="text" inputmode="decimal" autocomplete="off" class="mix-entry numeric-right" data-color="${i}" data-field="mixS" value="${escapeHtml(c.mixS??"")}" placeholder="0.00" aria-label="Valor de mezcla S para color ${i+1}"></td>
    <td><input type="text" inputmode="decimal" autocomplete="off" class="mix-entry numeric-right" data-color="${i}" data-field="mixL" value="${escapeHtml(c.mixL??"")}" placeholder="0.00" aria-label="Valor de mezcla L para color ${i+1}"></td>
    <td><input data-color="${i}" data-field="programming" value="${escapeHtml(c.programming||"")}" aria-label="Programación color ${i+1}"></td>
    <td><textarea data-color="${i}" data-field="observations" aria-label="Observaciones color ${i+1}">${escapeHtml(c.observations||"")}</textarea></td>
  </tr>`).join("");
  renderAreaRows("capelladaRows", collectAreaValues("capelladaRows"), $("capelladaProgramCard").hidden===false);
  renderAreaRows("correasRows", collectAreaValues("correasRows"), $("correasProgramCard").hidden===false);
}
function collectAreaValues(target){return [...document.querySelectorAll(`[data-area="${target}"]`)].map(el=>el.value)}
function renderAreaRows(target,values,locked=false){
  const colors=[...document.querySelectorAll('#mainColorRows [data-field="name"]')].map((el,i)=>el.value||`COLOR ${i+1}`);
  $(target).innerHTML=colors.map((color,i)=>`<tr><td class="area-color-label" data-area-color="${i}">${escapeHtml(color)}</td><td><input data-area="${target}" data-index="${i}" class="numeric-right" type="number" min="0" step="1" inputmode="numeric" value="${escapeHtml(values[i]??"")}" aria-label="Programación ${escapeHtml(color)}" ${locked?"disabled":""}></td></tr>`).join("");
}
function addColorRow(){
  const data=collectProgram();
  data.colors.push({name:`COLOR ${data.colors.length+1}`,rfe:"",mixS:"",mixL:"",programming:"",observations:""});
  data.capellada.push("");data.correas.push("");
  renderColorRows(data.colors);
  renderAreaRows("capelladaRows",data.capellada);renderAreaRows("correasRows",data.correas);
}
function removeColorRow(index){
  const data=collectProgram();
  if(data.colors.length<=1){alert("Debe quedar al menos un color.");return;}
  data.colors.splice(index,1);data.capellada.splice(index,1);data.correas.splice(index,1);
  renderColorRows(data.colors);renderAreaRows("capelladaRows",data.capellada);renderAreaRows("correasRows",data.correas);
}
function renderSelectedFormatChips(){$("selectedFormatChips").innerHTML=draftSelectedFormats.length?draftSelectedFormats.map(id=>`<span class="format-chip">${escapeHtml(FORMAT_OPTIONS.find(x=>x[0]===id)?.[1]||id)}</span>`).join(""):'<span class="muted">No has seleccionado formatos.</span>';$('capelladaProgramCard').hidden=!draftSelectedFormats.includes("capellada");$('correasProgramCard').hidden=!draftSelectedFormats.includes("correas");["capelladaRows","correasRows"].forEach(id=>document.querySelectorAll(`#${id} [data-index]`).forEach((el,i)=>{const color=document.querySelector(`[data-color="${i}"][data-field="name"]`)?.value||`COLOR ${i+1}`;const label=document.querySelector(`#${id} [data-area-color="${i}"]`);if(label)label.textContent=color||`COLOR ${i+1}`}))}
function openFormatModal(){const chosen=new Set(draftSelectedFormats);$("formatChoiceGrid").innerHTML=FORMAT_OPTIONS.map(([id,name])=>`<label class="format-choice"><input type="checkbox" value="${id}" ${chosen.has(id)?"checked":""}><span>${name}</span></label>`).join("");$("formatModal").hidden=false}
function updateReferenceSuggestions(){const refs=[...new Set(getPrograms().map(x=>x.reference).filter(Boolean))];$("referenceSuggestions").innerHTML=refs.map(x=>`<option value="${escapeHtml(x)}"></option>`).join("")}
function collectProgram(){
  const colors=[...document.querySelectorAll('#mainColorRows tr')].map((row,i)=>{
    const g=f=>row.querySelector(`[data-color="${i}"][data-field="${f}"]`)?.value||"";
    return{name:g("name"),rfe:g("rfe"),mixS:g("mixS").replace(",", "."),mixL:g("mixL").replace(",", "."),programming:g("programming"),observations:g("observations")};
  });
  const area=id=>[...document.querySelectorAll(`[data-area="${id}"]`)].map(el=>el.value||"");
  return{id:currentProgramId||makeId(),reference:$('pReference').value.trim(),lot:($('pLot').value||'').trim(),startDate:$('pStartDate').value,endDate:$('pEndDate').value,sizes:$('pSizes').value.trim(),programDate:$('pProgramDate').value,mixSLabel:$('pMixSLabel').value.trim()||'S',mixLLabel:$('pMixLLabel').value.trim()||'L',colors,formats:[...draftSelectedFormats],capellada:area("capelladaRows"),correas:area("correasRows"),status:"in-progress",updatedAt:new Date().toISOString()};
}
function validateProgram(d){if(!d.reference||!d.lot){alert("Completa la referencia y el número de lote.");return false}const duplicate=getPrograms().find(x=>x.id!==d.id&&x.lot.trim().toLowerCase()===d.lot.toLowerCase());if(duplicate){alert(`El lote ${d.lot} ya está registrado para ${duplicate.reference}.`);return false}return true}
function persistProgram(d){const all=getPrograms(),i=all.findIndex(x=>x.id===d.id);if(i<0)all.push(d);else all[i]=d;savePrograms(all);ensureOperariosLot(d)}
function saveCurrentProgram(){const d=collectProgram();if(!validateProgram(d))return;persistProgram(d);currentProgramId=d.id;$('editorTitle').textContent=`${d.reference} - ${d.lot}`;$('editorMessage').textContent="Programación guardada correctamente.";updateReferenceSuggestions()}
async function finishCurrentProgram(){const d=collectProgram();if(!validateProgram(d))return;if(!confirm("¿Terminar este lote? Quedará cerrado y se descargará su programación en Excel."))return;d.status="finished";d.endDate=d.endDate||new Date().toISOString().slice(0,10);persistProgram(d);try{await downloadProgramExcel(d)}catch(e){console.error(e);alert("El lote quedó terminado, pero no se pudo generar el Excel. Comprueba la conexión.")}showLotList()}
async function downloadProgramExcel(d){if(!window.XLSX)throw Error("No está disponible la herramienta Excel");const res=await fetch("templates/01_PROGRAMACI_N.xlsx");if(!res.ok)throw Error("No se encontró la plantilla oficial");const wb=XLSX.read(await res.arrayBuffer(),{type:"array",cellStyles:true}),ws=wb.Sheets["PROGRAMACIÓN"]||wb.Sheets[wb.SheetNames[0]];const put=(cell,v)=>{if(v!==undefined&&v!==null&&v!=="")ws[cell]={...(ws[cell]||{}),t:"s",v:String(v)}};put("A1",`PROGRAMACIÓN - ${d.reference} - LOTE ${d.lot}`);put("A2",`FECHA DE INICIO: ${d.startDate||""}`);put("D2",`FECHA DE FINALIZACIÓN: ${d.endDate||""}`);put("A3",`TALLAS: ${d.sizes||""}`);put("D3",`FECHA DE PROGRAMACIÓN: ${d.programDate||""}`);d.colors.forEach((c,i)=>{let n=i+6;put(`A${n}`,c.name);put(`B${n}`,c.rfe);put(`C${n}`,c.mixS);put(`D${n}`,c.mixL);put(`E${n}`,c.programming);put(`F${n}`,c.observations)});if(d.formats.includes("capellada"))d.capellada.forEach((v,i)=>{put(`A${15+i}`,d.colors[i]?.name||`COLOR ${i+1}`);put(`B${15+i}`,v)});else for(let n=11;n<=18;n++){if(ws[`A${n}`])ws[`A${n}`].v="";if(ws[`B${n}`])ws[`B${n}`].v=""}if(d.formats.includes("correas"))d.correas.forEach((v,i)=>{put(`D${15+i}`,d.colors[i]?.name||`COLOR ${i+1}`);put(`E${15+i}`,v)});else for(let n=11;n<=18;n++){if(ws[`D${n}`])ws[`D${n}`].v="";if(ws[`E${n}`])ws[`E${n}`].v=""}XLSX.writeFile(wb,formatDownloadName(d.reference,d.lot,"Programación"),{cellStyles:true})}
function safeName(x){return String(x||"").replace(/[\\/:*?"<>|]+/g,"_").replace(/\s+/g,"_")}
function formatDownloadName(reference, lot, format){const clean=v=>String(v||"").replace(/[\\/:*?"<>|]+/g,"-").replace(/\s+/g," ").trim();return `${clean(reference)} - ${clean(lot)} - ${clean(format)}.xlsx`;}
$('addColorRow').addEventListener('click',addColorRow);
$('mainColorRows').addEventListener('click',e=>{const btn=e.target.closest('[data-remove-color]');if(btn)removeColorRow(Number(btn.dataset.removeColor))});
$('mainColorRows').addEventListener('input',e=>{const t=e.target;if(t.matches('[data-field="name"]')){const i=t.dataset.color;document.querySelectorAll(`[data-area-color="${i}"]`).forEach(el=>el.textContent=t.value||`COLOR ${Number(i)+1}`)}});
$('newProgramButton').addEventListener('click',()=>openProgram());$('backToLots').addEventListener('click',showLotList);$('programBack').addEventListener('click',showHome);$('openFormatPicker').addEventListener('click',openFormatModal);$('closeFormatModal').addEventListener('click',()=>$('formatModal').hidden=true);$('cancelFormatSelection').addEventListener('click',()=>$('formatModal').hidden=true);$('confirmFormatSelection').addEventListener('click',()=>{draftSelectedFormats=[...$('formatChoiceGrid').querySelectorAll('input:checked')].map(x=>x.value);$('formatModal').hidden=true;renderSelectedFormatChips()});$('saveProgramButton').addEventListener('click',saveCurrentProgram);$('finishProgramButton').addEventListener('click',finishCurrentProgram);
$('pReference').addEventListener('change',()=>{const ref=$('pReference').value.trim().toLowerCase();if(currentProgramId)return;const prev=getPrograms().filter(x=>x.reference.trim().toLowerCase()===ref).sort((a,b)=>(b.updatedAt||"").localeCompare(a.updatedAt||""))[0];if(prev&&confirm(`¿Usar como sugerencia los colores, tallas y formatos de ${prev.reference}?`)){$('pSizes').value=prev.sizes||"";renderColorRows(prev.colors||[]);draftSelectedFormats=[...(prev.formats||[])];renderAreaRows("capelladaRows",prev.capellada||[]);renderAreaRows("correasRows",prev.correas||[]);renderSelectedFormatChips()}});

// Biblioteca local de plantillas: las plantillas originales se incluyen en /templates.
const baseFormats = [
  ["programacion","Programación","Plantilla de referencia, lote, colores, tallas y programación","templates/01_PROGRAMACI_N.xlsx"],
  ["capellada","1. Capellada","Control de producción de TPU capellada","templates/02_1-CAPELLADA.xlsx"],
  ["correas","2. Correas","Control de producción de TPU correas","templates/03_2_CORREAS.xlsx"],
  ["planta","3. Planta","Control de estaciones y tallas de planta","templates/04_3_PLANTA.xlsx"],
  ["pegue","4. Pegue 1","Control de inyectadas, averiados y buenos","templates/05_4_PEGUE_1.xlsx"],
  ["linea","5. Línea","Control de producción en línea","templates/06_5_L_NEA.xlsx"],
  ["empaque","6. Empaque","Control de cantidades y empaque","templates/07_6_EMPAQUE.xlsx"],
  ["operarios","Registro de Operarios","Registro por fecha, turno, color y operario","templates/08_REGISTROS_OPERARIOS.xlsx"],
  ["inventario","Inventario","Plantilla de control de inventario","templates/09_INVENTARIO.xlsx"]
];
const BLANK_FORMATS = [
  ["capellada","1. Capellada","templates/02_1-CAPELLADA.xlsx"],
  ["correas","2. Correas","templates/03_2_CORREAS.xlsx"],
  ["planta","3. Planta","templates/04_3_PLANTA.xlsx"],
  ["pegue","4. Pegue 1","templates/05_4_PEGUE_1.xlsx"],
  ["linea","5. Línea","templates/06_5_L_NEA.xlsx"],
  ["empaque","6. Empaque","templates/07_6_EMPAQUE.xlsx"]
];
const libraryKey = "kroki_format_library_v1";
const customKey = "kroki_custom_formats_v1";
function getRemoved(){try{return JSON.parse(localStorage.getItem(libraryKey)||"[]")}catch{return []}}
function getCustom(){try{return JSON.parse(localStorage.getItem(customKey)||"[]")}catch{return []}}
function renderFormats(){
  const removed=getRemoved(), custom=getCustom();
  const items=baseFormats.filter(x=>!removed.includes(x[0])).map(x=>({id:x[0],name:x[1],desc:x[2],url:x[3],builtin:true})).concat(custom);
  $("formatCount").textContent=`${items.length} formato${items.length===1?"":"s"} disponible${items.length===1?"":"s"}`;
  $("formatGrid").innerHTML=items.map(item=>`
    <article class="format-item">
      <div class="format-file-icon">▤</div>
      <div class="format-meta"><strong>${escapeHtml(item.name)}</strong><small>${escapeHtml(item.desc||"Plantilla agregada a la biblioteca")}</small></div>
      <div class="format-actions">
        <a href="${item.url}" ${item.builtin?'download':`download="${escapeHtml(item.fileName||"formato.xlsx")}"`}>Descargar</a>
        <button class="remove-format" data-remove="${escapeHtml(item.id)}">Retirar</button>
      </div>
    </article>`).join("") || '<p class="muted">No hay formatos en la biblioteca. Agrega una plantilla para comenzar.</p>';
  document.querySelectorAll("[data-remove]").forEach(btn=>btn.addEventListener("click",()=>{
    const id=btn.dataset.remove;
    if(!confirm("¿Retirar este formato de la biblioteca? Esto no elimina la plantilla original del proyecto ni los archivos ya descargados."))return;
    if(baseFormats.some(x=>x[0]===id)){const r=getRemoved();if(!r.includes(id))r.push(id);localStorage.setItem(libraryKey,JSON.stringify(r));}
    else {localStorage.setItem(customKey,JSON.stringify(getCustom().filter(x=>x.id!==id)));}
    renderFormats();
  }));
}
function resetBlankFormats(){const input=$("blankLotSearch");input.value="";$("blankLotMessage").textContent="Escribe el lote para consultar su programación.";$("blankFormatGrid").innerHTML='<p class="muted">Los formatos aparecerán cuando selecciones un lote.</p>';}
function findProgramByLot(value){const q=String(value||"").trim().toLocaleLowerCase("es");if(!q)return null;return getPrograms().find(p=>String(p.lot||"").trim().toLocaleLowerCase("es")===q)||null;}
function renderBlankFormats(){
  const lot=$("blankLotSearch").value.trim();
  const program=findProgramByLot(lot);
  const grid=$("blankFormatGrid");
  if(!lot){$("blankLotMessage").textContent="Escribe el lote para consultar su programación.";grid.innerHTML='<p class="muted">Los formatos aparecerán cuando selecciones un lote.</p>';return;}
  if(!program){$("blankLotMessage").textContent="No encontramos ese lote. Verifica el número o guarda primero su programación en este navegador.";grid.innerHTML="";return;}
  const chosen=BLANK_FORMATS.filter(([id])=>(program.formats||[]).includes(id));
  $("blankLotMessage").textContent=`Lote ${program.lot} · ${program.reference} · ${chosen.length} formato(s) seleccionado(s)`;
  grid.innerHTML=chosen.length?chosen.map(([id,name])=>`<article class="format-item blank-format-item" data-blank-preview="${id}" tabindex="0" role="button" aria-label="Ver vista previa de ${escapeHtml(name)}"><div class="format-file-icon">▤</div><div class="format-meta"><strong>${escapeHtml(name)}</strong><small>${escapeHtml(program.reference)} · Lote ${escapeHtml(program.lot)} · Producción en blanco</small></div><div class="format-actions"><button class="button outline small-button" type="button" data-blank-preview-button="${id}">Ver formato</button><button class="button primary small-button" type="button" data-blank-download="${id}">Descargar Excel</button></div></article>`).join(""):'<p class="muted">Este lote no tiene áreas seleccionadas en su programación.</p>';
  grid.querySelectorAll("[data-blank-preview-button]").forEach(btn=>btn.addEventListener("click",e=>{e.stopPropagation();openBlankPreview(program,btn.dataset.blankPreviewButton).catch(err=>{console.error(err);alert("No se pudo preparar la vista previa de este formato.");});}));
  grid.querySelectorAll("[data-blank-preview]").forEach(card=>{card.addEventListener("click",e=>{if(e.target.closest("button"))return;openBlankPreview(program,card.dataset.blankPreview).catch(err=>{console.error(err);alert("No se pudo preparar la vista previa de este formato.");});});card.addEventListener("keydown",e=>{if(e.key==="Enter"||e.key===" "){e.preventDefault();openBlankPreview(program,card.dataset.blankPreview).catch(err=>{console.error(err);alert("No se pudo preparar la vista previa de este formato.");});}});});
  grid.querySelectorAll("[data-blank-download]").forEach(btn=>btn.addEventListener("click",e=>{e.stopPropagation();downloadBlankAreaExcel(program,btn.dataset.blankDownload).catch(err=>{console.error(err);alert("No se pudo generar el formato. Comprueba que la plantilla esté disponible.");});}));
}
function setCell(ws,cell,value){const old=ws[cell]||{};ws[cell]={...old,t:typeof value==="number"?"n":"s",v:value};}
async function buildBlankAreaWorkbook(d,area){
  if(!window.XLSX)throw Error("No está disponible la herramienta Excel");
  const meta=BLANK_FORMATS.find(x=>x[0]===area);if(!meta)throw Error("Formato no válido");
  const response=await fetch(meta[2]);if(!response.ok)throw Error("Plantilla no encontrada");
  const wb=XLSX.read(await response.arrayBuffer(),{type:"array",cellStyles:true});
  const ws=wb.Sheets[wb.SheetNames[0]];
  // Al reemplazar el valor se conserva el estilo original de cada celda.
  const put=(cell,val)=>setCell(ws,cell,val);
  const blank=cell=>setCell(ws,cell,"");
  const title=meta[1].replace(/^\d+\.\s*/,"").toUpperCase();
  put("A1",`${title} - ${d.reference} - LOTE ${d.lot}`);
  put("A2",`FECHA DE INICIO: ${d.startDate||""}`);
  put("G2",`FECHA DE FINALIZACIÓN: ${d.endDate||""}`);

  const colors=(d.colors||[]).slice(0,5);
  const isPlanta=area==="planta";
  const isCapellada=area==="capellada";
  const isCorreas=area==="correas";
  const isEmpaque=area==="empaque";
  const isPegue=area==="pegue";
  const isLinea=area==="linea";
  const isFourRow=isPegue||isLinea;
  const colorRow=i=>isPlanta?6+i*2:5+i*(isFourRow?4:2);
  const programRow=i=>isPlanta?5+i*2:5+i*(isFourRow?4:2);
  const programCol=isPlanta?"B":"C";
  // Los encabezados de estaciones y tallas se dejan vacíos para que el operario los diligencie a mano.
  if(isPlanta){
    for(const cell of ["B3","D3","F3","H3","J3","L3",...Array.from({length:12},(_,i)=>`${XLSX.utils.encode_col(i+1)}4`)])blank(cell);
  }else{
    for(const cell of ["C3","E3","G3","I3","K3","M3"])blank(cell);
  }
  const programValues=isCapellada?(d.capellada||[]):isCorreas?(d.correas||[]):null;
  const totalCol=isPlanta?"N":"O";

  for(let i=0;i<5;i++){
    const cr=colorRow(i),pr=programRow(i);
    if(i<colors.length){
      const color=colors[i];
      put(`A${cr}`,color.name||`COLOR ${i+1}`);
      // Solo se imprime el valor de programación en la primera casilla de cantidad.
      const value=programValues?programValues[i]:color.programming;
      if(value!==undefined&&value!==null&&String(value).trim()!=="")put(`${programCol}${pr}`,Number.isFinite(Number(value))?Number(value):String(value));
      else blank(`${programCol}${pr}`);
    }else{
      blank(`A${cr}`);
      if(!isPlanta)blank(`B${pr}`);
      blank(`${programCol}${pr}`);
    }
    // Los totales se diligencian manualmente en planta y en las demás áreas.
    blank(`${totalCol}${pr}`);
    if(isCapellada||isCorreas||isEmpaque)blank(`O${pr+1}`);
    if(isPegue||isLinea){
      // Inyectadas, averiados y buenos quedan completamente vacíos.
      for(let r=pr+1;r<=pr+3;r++){
        for(const col of ["B","C","E","G","I","K","M","O"])blank(`${col}${r}`);
      }
    }
  }

  // Dejar vacías las celdas de totales generales, sin tocar bordes, rellenos ni encabezados.
  if(isPlanta){for(let c=2;c<=14;c++)blank(`${XLSX.utils.encode_col(c-1)}15`);}
  else{
    for(let c=3;c<=15;c++)blank(`${XLSX.utils.encode_col(c-1)}15`);
  }
  return wb;
}
async function downloadBlankAreaExcel(d,area){const wb=await buildBlankAreaWorkbook(d,area);const meta=BLANK_FORMATS.find(x=>x[0]===area);const formatName=meta[1].replace(/^\d+\.\s*/,"");XLSX.writeFile(wb,formatDownloadName(d.reference,d.lot,formatName),{cellStyles:true});}
let blankPreviewProgram=null,blankPreviewArea=null;
async function openBlankPreview(program,area){
  const meta=BLANK_FORMATS.find(x=>x[0]===area);if(!meta)throw Error("Formato no válido");
  $("blankPreviewTitle").textContent=meta[1];
  $("blankPreviewSubtitle").textContent=`${program.reference} · Lote ${program.lot}`;
  $("blankPreviewContent").innerHTML='<p class="muted">Preparando vista previa…</p>';
  blankPreviewProgram=program;blankPreviewArea=area;
  $("blankPreviewModal").hidden=false;document.body.classList.add("modal-open");
  const wb=await buildBlankAreaWorkbook(program,area);const ws=wb.Sheets[wb.SheetNames[0]];
  const html=XLSX.utils.sheet_to_html(ws,{header:"",footer:"",editable:false});
  $("blankPreviewContent").innerHTML=html;
  const table=$("blankPreviewContent").querySelector("table");if(table)table.classList.add("preview-sheet-table");
}
function closeBlankPreview(){$("blankPreviewModal").hidden=true;document.body.classList.remove("modal-open");$("blankPreviewContent").innerHTML="";blankPreviewProgram=null;blankPreviewArea=null;}
$("closeBlankPreview").addEventListener("click",closeBlankPreview);
$("blankPreviewModal").addEventListener("click",e=>{if(e.target.id==="blankPreviewModal")closeBlankPreview();});
document.addEventListener("keydown",e=>{if(e.key==="Escape"&&!$("blankPreviewModal").hidden)closeBlankPreview();});
$("downloadFromPreview").addEventListener("click",()=>{if(blankPreviewProgram&&blankPreviewArea)downloadBlankAreaExcel(blankPreviewProgram,blankPreviewArea).catch(err=>{console.error(err);alert("No se pudo generar el formato.");});});
$("blankLotSearch").addEventListener("input",renderBlankFormats);
$("blankFormatsBack").addEventListener("click",showHome);

// REGISTRO DE OPERARIOS: cada programación tiene su propio registro local.
const OPERARIOS_KEY="kroki_registros_operarios_v1";
let activeOperariosProgramId=null;
function getOperariosData(){try{return JSON.parse(localStorage.getItem(OPERARIOS_KEY)||"{}")}catch{return {}}}
function saveOperariosData(data){localStorage.setItem(OPERARIOS_KEY,JSON.stringify(data))}
function programSizes(p){return String(p.sizes||"").split(/[,;\s]+/).map(x=>x.trim()).filter(Boolean)}
function ensureOperariosLot(p){const data=getOperariosData();if(!data[p.id])data[p.id]={reference:p.reference,lot:p.lot,entries:[]};else{data[p.id].reference=p.reference;data[p.id].lot=p.lot;}saveOperariosData(data)}
function renderOperariosLots(){const lots=getPrograms().sort((a,b)=>(b.updatedAt||"").localeCompare(a.updatedAt||""));const data=getOperariosData();$("operariosLotList").innerHTML=lots.length?lots.map(p=>{const count=(data[p.id]?.entries||[]).length;return `<button class="operarios-lot-row" type="button" data-operarios-lot="${escapeHtml(p.id)}"><span><strong>${escapeHtml(p.reference)} - ${escapeHtml(p.lot)}</strong><small>${escapeHtml(programSizes(p).join(", ")||"Sin tallas") } · ${(p.colors||[]).length} colores · ${count} registro(s)</small></span><span class="button small-button">Abrir registro →</span></button>`}).join(""):'<div class="empty-lots"><strong>Aún no hay programaciones</strong><span>Primero crea y guarda un lote en Programación.</span></div>';$("operariosLotList").querySelectorAll("[data-operarios-lot]").forEach(b=>b.addEventListener("click",()=>openOperariosLot(b.dataset.operariosLot)));}
function openOperariosLot(id){const p=getPrograms().find(x=>x.id===id);if(!p)return;ensureOperariosLot(p);activeOperariosProgramId=id;const detail=$("operariosDetail");detail.hidden=false;const sizes=programSizes(p),colors=(p.colors||[]).map(c=>c.name).filter(Boolean);detail.innerHTML=`<div class="operarios-detail-head"><div><p class="eyebrow">${escapeHtml(p.reference)}</p><h2>LOTE ${escapeHtml(p.lot)}</h2><p class="muted">Tallas: ${escapeHtml(sizes.join(", ")||"No definidas")} · Colores: ${escapeHtml(colors.join(", ")||"No definidos")}</p></div><button class="button secondary small-button" id="closeOperariosLot">Cerrar</button></div>
<div class="operarios-form"><h3>Agregar operario a la tabla</h3><div class="operarios-fields"><label>Fecha<input type="date" id="opDate" value="${new Date().toISOString().slice(0,10)}"></label><label>Turno<select id="opShift"><option>MAÑANA</option><option>TARDE</option><option>NOCHE</option></select></label><label>Color<select id="opColor">${colors.map(c=>`<option>${escapeHtml(c)}</option>`).join("")}</select></label><label class="operator-name-field">Nombre del operario<input id="opName" type="text" placeholder="Nombre y apellido" autocomplete="off"></label></div>
<div class="table-scroll"><table class="operarios-input-table"><thead><tr><th>Talla</th><th>Inyectadas (INT)</th><th>Malas</th><th>Buenas (auto.)</th></tr></thead><tbody id="operariosSizeInputs">${sizes.map((z,i)=>`<tr data-size-row="${escapeHtml(z)}"><th>${escapeHtml(z)}</th><td><input type="number" min="0" step="1" value="0" data-size="${escapeHtml(z)}" data-kind="injected"></td><td><input type="number" min="0" step="1" value="0" data-size="${escapeHtml(z)}" data-kind="bad"></td><td class="good-value" data-good="${escapeHtml(z)}">0</td></tr>`).join("")}</tbody></table></div>
<div class="operarios-form-actions"><button class="button primary" id="addOperarioEntry" type="button">＋ Agregar operario a la tabla</button><button class="button secondary" id="clearOperarioForm" type="button">Limpiar campos</button></div><p class="library-footnote">Las buenas se calculan automáticamente: inyectadas menos malas. Las cantidades malas no pueden superar las inyectadas.</p></div>
<div class="operarios-accumulated"><div class="operarios-detail-head"><h3>Registros acumulados</h3><button class="text-danger" id="clearOperariosEntries" type="button">Eliminar todos</button></div><div class="table-scroll" id="operariosAccumulated"></div><div class="operarios-export"><span>Un solo archivo para toda la producción del lote</span><button class="button primary" id="downloadOperariosExcel" type="button">↓ Descargar Excel (.xlsx)</button></div></div>`;
$("closeOperariosLot").addEventListener("click",()=>{detail.hidden=true;activeOperariosProgramId=null;});
$("operariosSizeInputs").addEventListener("input",e=>{const el=e.target;if(!el.matches("input"))return;const size=el.dataset.size;const row=el.closest("tr");const iny=Number(row.querySelector('[data-kind="injected"]').value)||0;const bad=Number(row.querySelector('[data-kind="bad"]').value)||0;row.querySelector(`[data-good="${CSS.escape(size)}"]`).textContent=Math.max(0,iny-bad);});
$("addOperarioEntry").addEventListener("click",addOperarioEntry);$("clearOperarioForm").addEventListener("click",clearOperarioForm);$("clearOperariosEntries").addEventListener("click",clearOperariosEntries);$("downloadOperariosExcel").addEventListener("click",()=>downloadOperariosExcel(p).catch(e=>{console.error(e);alert("No se pudo generar el Excel. Revisa la plantilla y vuelve a intentar.")}));renderOperariosEntries(p);
}
function clearOperarioForm(){[...document.querySelectorAll("#operariosSizeInputs input")].forEach(x=>x.value=0);document.querySelectorAll("#operariosSizeInputs .good-value").forEach(x=>x.textContent="0");$("opName").value="";$("opName").focus();}
function addOperarioEntry(){const p=getPrograms().find(x=>x.id===activeOperariosProgramId);if(!p)return;const name=$("opName").value.trim();if(!name){alert("Escribe el nombre del operario.");$("opName").focus();return;}const sizes=programSizes(p),quantities={};for(const size of sizes){const row=[...document.querySelectorAll("#operariosSizeInputs tr")].find(x=>x.dataset.sizeRow===size);const injected=Number(row.querySelector('[data-kind="injected"]').value)||0,bad=Number(row.querySelector('[data-kind="bad"]').value)||0;if(!Number.isInteger(injected)||!Number.isInteger(bad)||injected<0||bad<0||bad>injected){alert(`Revisa la talla ${size}: las malas no pueden superar las inyectadas.`);return;}quantities[size]={injected,bad,good:injected-bad};}const entry={id:makeId(),date:$("opDate").value,shift:$("opShift").value,color:$("opColor").value,operator:name,quantities,createdAt:new Date().toISOString()};const data=getOperariosData();data[p.id]??={reference:p.reference,lot:p.lot,entries:[]};data[p.id].entries.push(entry);saveOperariosData(data);clearOperarioForm();renderOperariosEntries(p);renderOperariosLots();}
function renderOperariosEntries(p){const entries=getOperariosData()[p.id]?.entries||[],sizes=programSizes(p);const host=$("operariosAccumulated");if(!host)return;host.innerHTML=entries.length?`<table class="operarios-output-table"><thead><tr><th>N.º</th><th>Fecha</th><th>Turno</th><th>Color</th><th>Operario</th>${sizes.map(z=>`<th>${escapeHtml(z)} INY</th><th>${escapeHtml(z)} BUENO</th><th>${escapeHtml(z)} MALO</th>`).join("")}<th>Acción</th></tr></thead><tbody>${entries.map((e,i)=>`<tr><td>${i+1}</td><td>${escapeHtml(e.date)}</td><td>${escapeHtml(e.shift)}</td><td>${escapeHtml(e.color)}</td><td>${escapeHtml(e.operator)}</td>${sizes.map(z=>`<td>${e.quantities[z]?.injected??0}</td><td>${e.quantities[z]?.good??0}</td><td>${e.quantities[z]?.bad??0}</td>`).join("")}<td><button type="button" class="text-danger" data-delete-operario="${e.id}">Eliminar</button></td></tr>`).join("")}</tbody></table>`:'<p class="muted">Todavía no hay operarios registrados en este lote.</p>';host.querySelectorAll("[data-delete-operario]").forEach(b=>b.addEventListener("click",()=>{const d=getOperariosData();d[p.id].entries=d[p.id].entries.filter(e=>e.id!==b.dataset.deleteOperario);saveOperariosData(d);renderOperariosEntries(p);renderOperariosLots();}));}
function clearOperariosEntries(){if(!confirm("¿Eliminar todos los registros de operarios de este lote? Esta acción no se puede deshacer."))return;const d=getOperariosData();d[activeOperariosProgramId].entries=[];saveOperariosData(d);const p=getPrograms().find(x=>x.id===activeOperariosProgramId);renderOperariosEntries(p);renderOperariosLots();}
function excelCol(n){let s="";while(n>0){let r=(n-1)%26;s=String.fromCharCode(65+r)+s;n=Math.floor((n-1)/26);}return s;}
async function downloadOperariosExcel(p){
  if(!window.XLSX)throw Error("XLSX no disponible");
  const res=await fetch("templates/08_REGISTROS_OPERARIOS.xlsx");if(!res.ok)throw Error("Plantilla no encontrada");
  const wb=XLSX.read(await res.arrayBuffer(),{type:"array",cellStyles:true}),ws=wb.Sheets[wb.SheetNames[0]];
  const entries=getOperariosData()[p.id]?.entries||[],sizes=programSizes(p);
  const sizeStart0=5,totalStart0=sizeStart0+sizes.length*3,lastCol0=totalStart0+2;
  const col=n=>excelCol(n+1),put=(r,c,v,style)=>{const a={t:typeof v==="number"?"n":"s",v};if(style)a.s=style;ws[col(c)+(r+1)]=a;};
  const border={top:{style:"thin",color:{rgb:"202020"}},bottom:{style:"thin",color:{rgb:"202020"}},left:{style:"thin",color:{rgb:"202020"}},right:{style:"thin",color:{rgb:"202020"}}};
  const base={font:{name:"Arial",sz:10,color:{rgb:"172321"}},alignment:{vertical:"center",horizontal:"center",wrapText:true},border};
  const titleStyle={...base,font:{name:"Arial",sz:16,bold:true,color:{rgb:"102E49"}},fill:{patternType:"solid",fgColor:{rgb:"C9DFF2"}},alignment:{horizontal:"center",vertical:"center"},border:{...border,bottom:{style:"medium",color:{rgb:"172321"}}}};
  const metaStyle={...base,font:{name:"Arial",sz:10,bold:true},fill:{patternType:"solid",fgColor:{rgb:"FFFFFF"}},alignment:{horizontal:"left",vertical:"center"}};
  const headerStyle={...base,font:{name:"Arial",sz:10,bold:true,color:{rgb:"FFFFFF"}},fill:{patternType:"solid",fgColor:{rgb:"168EB4"}},border:{top:{style:"medium",color:{rgb:"172321"}},bottom:{style:"medium",color:{rgb:"172321"}},left:{style:"thin",color:{rgb:"172321"}},right:{style:"thin",color:{rgb:"172321"}}}};
  const totalHeaderStyle={...headerStyle,fill:{patternType:"solid",fgColor:{rgb:"126D86"}}};
  const totalStyle={...base,font:{name:"Arial",sz:10,bold:true,color:{rgb:"102E24"}},fill:{patternType:"solid",fgColor:{rgb:"D9EAD3"}},border:{top:{style:"medium",color:{rgb:"172321"}},bottom:{style:"medium",color:{rgb:"172321"}},left:{style:"thin",color:{rgb:"172321"}},right:{style:"thin",color:{rgb:"172321"}}}};
  const rowFill={MAÑANA:"FFF2CC",TARDE:"EAD1DC",NOCHE:"C9DAF8"};
  const rowStyle=(shift)=>({...base,fill:{patternType:"solid",fgColor:{rgb:rowFill[shift]||"FFFFFF"}},font:{name:"Arial",sz:10,color:{rgb:"172321"}},border});
  const merges=[
    {s:{r:0,c:0},e:{r:1,c:lastCol0}},
    {s:{r:2,c:0},e:{r:2,c:2}},
    {s:{r:2,c:3},e:{r:2,c:5}},
    {s:{r:3,c:0},e:{r:4,c:0}},{s:{r:3,c:1},e:{r:4,c:1}},{s:{r:3,c:2},e:{r:4,c:2}},{s:{r:3,c:3},e:{r:4,c:3}},{s:{r:3,c:4},e:{r:4,c:4}}
  ];
  sizes.forEach((z,i)=>{const c=sizeStart0+i*3;merges.push({s:{r:3,c},e:{r:3,c:c+2}});});
  merges.push({s:{r:3,c:totalStart0},e:{r:3,c:lastCol0}});
  ws["!merges"]=merges;
  // Título, fechas y encabezados de dos niveles.
  put(0,0,`REGISTRO OPERARIOS - ${p.reference} - LOTE ${p.lot}`,titleStyle);
  put(2,0,`FECHA DE INICIO: ${p.startDate||""}`,metaStyle);put(2,3,`FECHA DE FINALIZACIÓN: ${p.endDate||""}`,metaStyle);
  ["N.º","FECHA","TURNO","COLOR","OPERARIO"].forEach((v,i)=>put(3,i,v,headerStyle));
  sizes.forEach((z,i)=>{const c=sizeStart0+i*3;put(3,c,String(z),headerStyle);["INY","BUENO","MALO"].forEach((v,j)=>put(4,c+j,v,headerStyle));});
  put(3,totalStart0,"TOTAL",totalHeaderStyle);["INY","BUENO","MALO"].forEach((v,j)=>put(4,totalStart0+j,v,totalHeaderStyle));
  const firstDataRow=5,totalRow=firstDataRow+entries.length;
  entries.forEach((e,i)=>{
    const r=firstDataRow+i,sty=rowStyle(e.shift);
    [i+1,e.date||"",e.shift||"",e.color||"",e.operator||""].forEach((v,c)=>put(r,c,v,sty));
    sizes.forEach((z,j)=>{const c=sizeStart0+j*3,q=e.quantities?.[z]||{};put(r,c,Number(q.injected)||0,sty);put(r,c+1,Number(q.good)||0,sty);put(r,c+2,Number(q.bad)||0,sty);});
    const sums=sizes.reduce((a,z)=>{const q=e.quantities?.[z]||{};a[0]+=Number(q.injected)||0;a[1]+=Number(q.good)||0;a[2]+=Number(q.bad)||0;return a;},[0,0,0]);sums.forEach((v,j)=>put(r,totalStart0+j,v,totalStyle));
  });
  // Fila de totales: cada columna suma exactamente su propia talla y tipo.
  put(totalRow,0,"TOTAL",totalStyle);
  for(let c=1;c<5;c++)put(totalRow,c,"",totalStyle);
  sizes.forEach((z,j)=>["injected","good","bad"].forEach((k,t)=>put(totalRow,sizeStart0+j*3+t,entries.reduce((sum,e)=>sum+(Number(e.quantities?.[z]?.[k])||0),0),totalStyle)));
  ["injected","good","bad"].forEach((k,j)=>put(totalRow,totalStart0+j,entries.reduce((sum,e)=>sum+sizes.reduce((a,z)=>a+(Number(e.quantities?.[z]?.[k])||0),0),0),totalStyle));
  ws["!ref"]=`A1:${col(lastCol0)}${totalRow+1}`;
  ws["!cols"]=[{wch:7},{wch:13},{wch:12},{wch:18},{wch:22},...Array(sizes.length*3+3).fill({wch:11})];
  ws["!rows"]=[{hpt:26},{hpt:12},{hpt:24},{hpt:23},{hpt:21},...Array(entries.length).fill({hpt:22}),{hpt:24}];
  XLSX.writeFile(wb,formatDownloadName(p.reference,p.lot,"Registro de Operarios"),{cellStyles:true});
}
$("operariosBack").addEventListener("click",showHome);

function escapeHtml(value){return String(value).replace(/[&<>"']/g,ch=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[ch]));}
$("addFormatInput").addEventListener("change",event=>{
  const file=event.target.files?.[0]; if(!file)return;
  if(!/\.(xlsx|xls)$/i.test(file.name)){alert("Selecciona un archivo Excel (.xlsx o .xls).");return;}
  const custom=getCustom();
  const id="custom_"+Date.now();
  const reader=new FileReader();
  reader.onload=()=>{
    custom.push({id,name:file.name.replace(/\.(xlsx|xls)$/i,""),desc:"Formato personalizado · "+file.name,fileName:file.name,url:reader.result,builtin:false});
    try { localStorage.setItem(customKey,JSON.stringify(custom)); renderFormats(); }
    catch { alert("El archivo es demasiado grande para guardarlo en el almacenamiento local del navegador."); }
    event.target.value="";
  };
  reader.readAsDataURL(file);
});


// INVENTARIO DE CAJAS: módulo independiente y compartido mediante Firestore.
const INVENTORY_SEED = [{"id":"base_0_0","reference":"B15 GA.CC","category":"BABY","sort":0,"quantity":0},{"id":"base_0_1","reference":"B15 PG.CO","category":"BABY","sort":1,"quantity":0},{"id":"base_0_2","reference":"B32 CC","category":"BABY","sort":2,"quantity":0},{"id":"base_0_3","reference":"B32 CO","category":"BABY","sort":3,"quantity":0},{"id":"base_1_0","reference":"N15 GA.CC","category":"NIÑO","sort":1000,"quantity":0},{"id":"base_1_1","reference":"N15 PG.CO","category":"NIÑO","sort":1001,"quantity":0},{"id":"base_1_2","reference":"N21 CC","category":"NIÑO","sort":1002,"quantity":0},{"id":"base_1_3","reference":"N32 CC","category":"NIÑO","sort":1003,"quantity":0},{"id":"base_1_4","reference":"N32 CO","category":"NIÑO","sort":1004,"quantity":0},{"id":"base_1_5","reference":"N33-E.CC","category":"NIÑO","sort":1005,"quantity":0},{"id":"base_1_6","reference":"N33-E.CO","category":"NIÑO","sort":1006,"quantity":0},{"id":"base_2_0","reference":"J15 GA.CC","category":"JUVENIL","sort":2000,"quantity":0},{"id":"base_2_1","reference":"J15 PG.CO","category":"JUVENIL","sort":2001,"quantity":0},{"id":"base_2_2","reference":"J24 BL","category":"JUVENIL","sort":2002,"quantity":0},{"id":"base_2_3","reference":"J24 NE","category":"JUVENIL","sort":2003,"quantity":0},{"id":"base_2_4","reference":"J32 CC","category":"JUVENIL","sort":2004,"quantity":0},{"id":"base_2_5","reference":"J32 CO","category":"JUVENIL","sort":2005,"quantity":0},{"id":"base_2_6","reference":"J32 HK1","category":"JUVENIL","sort":2006,"quantity":0},{"id":"base_2_7","reference":"J33-E.CC1","category":"JUVENIL","sort":2007,"quantity":0},{"id":"base_2_8","reference":"J33-E.CO","category":"JUVENIL","sort":2008,"quantity":0},{"id":"base_3_0","reference":"W01-A","category":"DAMA","sort":3000,"quantity":0},{"id":"base_3_1","reference":"W02 CC","category":"DAMA","sort":3001,"quantity":0},{"id":"base_3_2","reference":"W04 HK1","category":"DAMA","sort":3002,"quantity":0},{"id":"base_3_3","reference":"W04 P1.CC","category":"DAMA","sort":3003,"quantity":0},{"id":"base_3_4","reference":"W04 P2A.CC","category":"DAMA","sort":3004,"quantity":0},{"id":"base_3_5","reference":"W04 P2L.CC","category":"DAMA","sort":3005,"quantity":0},{"id":"base_3_6","reference":"W06 CC","category":"DAMA","sort":3006,"quantity":0},{"id":"base_3_7","reference":"W08 BL N","category":"DAMA","sort":3007,"quantity":0},{"id":"base_3_8","reference":"W08 CC N","category":"DAMA","sort":3008,"quantity":0},{"id":"base_3_9","reference":"W11-P1.CC","category":"DAMA","sort":3009,"quantity":0},{"id":"base_3_10","reference":"W11-P2.CC","category":"DAMA","sort":3010,"quantity":0},{"id":"base_3_11","reference":"W12","category":"DAMA","sort":3011,"quantity":0},{"id":"base_3_12","reference":"W13 CC","category":"DAMA","sort":3012,"quantity":0},{"id":"base_3_13","reference":"W14 CC","category":"DAMA","sort":3013,"quantity":0},{"id":"base_3_14","reference":"W15 HK1","category":"DAMA","sort":3014,"quantity":0},{"id":"base_3_15","reference":"W15 L.CC","category":"DAMA","sort":3015,"quantity":0},{"id":"base_3_16","reference":"W15-TE.L.CC","category":"DAMA","sort":3016,"quantity":0},{"id":"base_3_17","reference":"W15 L.CCO","category":"DAMA","sort":3017,"quantity":0},{"id":"base_3_18","reference":"W15 PG.CO","category":"DAMA","sort":3018,"quantity":0},{"id":"base_3_19","reference":"W15-TE.PG.CO","category":"DAMA","sort":3019,"quantity":0},{"id":"base_3_20","reference":"W16 CC","category":"DAMA","sort":3020,"quantity":0},{"id":"base_3_21","reference":"W24 BL","category":"DAMA","sort":3021,"quantity":0},{"id":"base_3_22","reference":"W24 NE","category":"DAMA","sort":3022,"quantity":0},{"id":"base_3_23","reference":"W28 HK1","category":"DAMA","sort":3023,"quantity":0},{"id":"base_3_24","reference":"W29 CC","category":"DAMA","sort":3024,"quantity":0},{"id":"base_3_25","reference":"W29 CO","category":"DAMA","sort":3025,"quantity":0},{"id":"base_3_26","reference":"W30","category":"DAMA","sort":3026,"quantity":0},{"id":"base_3_27","reference":"W32 BL","category":"DAMA","sort":3027,"quantity":0},{"id":"base_3_28","reference":"W32 CC","category":"DAMA","sort":3028,"quantity":0},{"id":"base_3_29","reference":"W32-TE.CC","category":"DAMA","sort":3029,"quantity":0},{"id":"base_3_30","reference":"W32 CO","category":"DAMA","sort":3030,"quantity":0},{"id":"base_3_31","reference":"W32-TE.CO","category":"DAMA","sort":3031,"quantity":0},{"id":"base_3_32","reference":"W32 HK1","category":"DAMA","sort":3032,"quantity":0},{"id":"base_3_33","reference":"W33-E.CC","category":"DAMA","sort":3033,"quantity":0},{"id":"base_3_34","reference":"W33-E.CO","category":"DAMA","sort":3034,"quantity":0},{"id":"base_3_35","reference":"W33E-1","category":"DAMA","sort":3035,"quantity":0},{"id":"base_4_0","reference":"M03","category":"HOMBRE","sort":4000,"quantity":0},{"id":"base_4_1","reference":"M09","category":"HOMBRE","sort":4001,"quantity":0},{"id":"base_4_2","reference":"M10","category":"HOMBRE","sort":4002,"quantity":0},{"id":"base_4_3","reference":"M12","category":"HOMBRE","sort":4003,"quantity":0},{"id":"base_4_4","reference":"M14","category":"HOMBRE","sort":4004,"quantity":0},{"id":"base_4_5","reference":"M15 PG","category":"HOMBRE","sort":4005,"quantity":0},{"id":"base_4_6","reference":"M15-TE.PG","category":"HOMBRE","sort":4006,"quantity":0},{"id":"base_4_7","reference":"M16","category":"HOMBRE","sort":4007,"quantity":0},{"id":"base_4_8","reference":"M17","category":"HOMBRE","sort":4008,"quantity":0},{"id":"base_4_9","reference":"M20","category":"HOMBRE","sort":4009,"quantity":0},{"id":"base_4_10","reference":"M22 N","category":"HOMBRE","sort":4010,"quantity":0},{"id":"base_4_11","reference":"M24 BL","category":"HOMBRE","sort":4011,"quantity":0},{"id":"base_4_12","reference":"M24 NE","category":"HOMBRE","sort":4012,"quantity":0},{"id":"base_4_13","reference":"M26","category":"HOMBRE","sort":4013,"quantity":0},{"id":"base_4_14","reference":"M29","category":"HOMBRE","sort":4014,"quantity":0},{"id":"base_4_15","reference":"M32","category":"HOMBRE","sort":4015,"quantity":0},{"id":"base_4_16","reference":"M32-TE","category":"HOMBRE","sort":4016,"quantity":0},{"id":"base_4_17","reference":"M33-E","category":"HOMBRE","sort":4017,"quantity":0},{"id":"base_4_18","reference":"M33E-1","category":"HOMBRE","sort":4018,"quantity":0},{"id":"base_4_19","reference":"I18 A","category":"HOMBRE","sort":4019,"quantity":0},{"id":"base_4_20","reference":"I18 A 34","category":"HOMBRE","sort":4020,"quantity":0},{"id":"base_4_21","reference":"I18 A 35","category":"HOMBRE","sort":4021,"quantity":0},{"id":"base_4_22","reference":"I18 A 36","category":"HOMBRE","sort":4022,"quantity":0},{"id":"base_4_23","reference":"I18 A 37","category":"HOMBRE","sort":4023,"quantity":0},{"id":"base_4_24","reference":"I18 A 38","category":"HOMBRE","sort":4024,"quantity":0},{"id":"base_4_25","reference":"I18 A 39","category":"HOMBRE","sort":4025,"quantity":0},{"id":"base_4_26","reference":"I18 A 40","category":"HOMBRE","sort":4026,"quantity":0},{"id":"base_4_27","reference":"I18 A 41","category":"HOMBRE","sort":4027,"quantity":0},{"id":"base_4_28","reference":"I18 A 42","category":"HOMBRE","sort":4028,"quantity":0},{"id":"base_4_29","reference":"I18 A 43","category":"HOMBRE","sort":4029,"quantity":0},{"id":"base_4_30","reference":"I18 A 44","category":"HOMBRE","sort":4030,"quantity":0},{"id":"base_4_31","reference":"I18 BL","category":"HOMBRE","sort":4031,"quantity":0},{"id":"base_4_32","reference":"I18 BL 34","category":"HOMBRE","sort":4032,"quantity":0},{"id":"base_4_33","reference":"I18 BL 35","category":"HOMBRE","sort":4033,"quantity":0},{"id":"base_4_34","reference":"I18 BL 36","category":"HOMBRE","sort":4034,"quantity":0},{"id":"base_4_35","reference":"I18 BL 37","category":"HOMBRE","sort":4035,"quantity":0},{"id":"base_4_36","reference":"I18 BL 38","category":"HOMBRE","sort":4036,"quantity":0},{"id":"base_4_37","reference":"I18 BL 39","category":"HOMBRE","sort":4037,"quantity":0},{"id":"base_4_38","reference":"I18 BL 40","category":"HOMBRE","sort":4038,"quantity":0},{"id":"base_4_39","reference":"I18 BL 41","category":"HOMBRE","sort":4039,"quantity":0},{"id":"base_4_40","reference":"I18 BL 42","category":"HOMBRE","sort":4040,"quantity":0},{"id":"base_4_41","reference":"I18 BL 43","category":"HOMBRE","sort":4041,"quantity":0},{"id":"base_4_42","reference":"I18 BL 44","category":"HOMBRE","sort":4042,"quantity":0},{"id":"base_4_43","reference":"I18 NE","category":"HOMBRE","sort":4043,"quantity":0},{"id":"base_4_44","reference":"I18 NE 34","category":"HOMBRE","sort":4044,"quantity":0},{"id":"base_4_45","reference":"I18 NE 35","category":"HOMBRE","sort":4045,"quantity":0},{"id":"base_4_46","reference":"I18 NE 36","category":"HOMBRE","sort":4046,"quantity":0},{"id":"base_4_47","reference":"I18 NE 37","category":"HOMBRE","sort":4047,"quantity":0},{"id":"base_4_48","reference":"I18 NE 38","category":"HOMBRE","sort":4048,"quantity":0},{"id":"base_4_49","reference":"I18 NE 39","category":"HOMBRE","sort":4049,"quantity":0},{"id":"base_4_50","reference":"I18 NE 40","category":"HOMBRE","sort":4050,"quantity":0},{"id":"base_4_51","reference":"I18 NE 41","category":"HOMBRE","sort":4051,"quantity":0},{"id":"base_4_52","reference":"I18 NE 42","category":"HOMBRE","sort":4052,"quantity":0},{"id":"base_4_53","reference":"I18 NE 43","category":"HOMBRE","sort":4053,"quantity":0},{"id":"base_4_54","reference":"I18 NE 44","category":"HOMBRE","sort":4054,"quantity":0},{"id":"base_4_55","reference":"I19 BL","category":"HOMBRE","sort":4055,"quantity":0},{"id":"base_4_56","reference":"I19 BL 35","category":"HOMBRE","sort":4056,"quantity":0},{"id":"base_4_57","reference":"I19 BL 36","category":"HOMBRE","sort":4057,"quantity":0},{"id":"base_4_58","reference":"I19 BL 37","category":"HOMBRE","sort":4058,"quantity":0},{"id":"base_4_59","reference":"I19 BL 38","category":"HOMBRE","sort":4059,"quantity":0},{"id":"base_4_60","reference":"I19 BL 39","category":"HOMBRE","sort":4060,"quantity":0},{"id":"base_4_61","reference":"I19 BL 40","category":"HOMBRE","sort":4061,"quantity":0},{"id":"base_4_62","reference":"I19 BL 41","category":"HOMBRE","sort":4062,"quantity":0},{"id":"base_4_63","reference":"I19 BL 42","category":"HOMBRE","sort":4063,"quantity":0},{"id":"base_4_64","reference":"I19 BL 43","category":"HOMBRE","sort":4064,"quantity":0},{"id":"base_4_65","reference":"I19 BL 44","category":"HOMBRE","sort":4065,"quantity":0},{"id":"base_4_66","reference":"I19 NE","category":"HOMBRE","sort":4066,"quantity":0},{"id":"base_4_67","reference":"I19 NE 34","category":"HOMBRE","sort":4067,"quantity":0},{"id":"base_4_68","reference":"I19 NE 35","category":"HOMBRE","sort":4068,"quantity":0},{"id":"base_4_69","reference":"I19 NE 36","category":"HOMBRE","sort":4069,"quantity":0},{"id":"base_4_70","reference":"I19 NE 37","category":"HOMBRE","sort":4070,"quantity":0},{"id":"base_4_71","reference":"I19 NE 38","category":"HOMBRE","sort":4071,"quantity":0},{"id":"base_4_72","reference":"I19 NE 39","category":"HOMBRE","sort":4072,"quantity":0},{"id":"base_4_73","reference":"I19 NE 40","category":"HOMBRE","sort":4073,"quantity":0},{"id":"base_4_74","reference":"I19 NE 41","category":"HOMBRE","sort":4074,"quantity":0},{"id":"base_4_75","reference":"I19 NE 42","category":"HOMBRE","sort":4075,"quantity":0},{"id":"base_4_76","reference":"I19 NE 43","category":"HOMBRE","sort":4076,"quantity":0},{"id":"base_4_77","reference":"I19 NE 44","category":"HOMBRE","sort":4077,"quantity":0}];
const INVENTORY_COLLECTION = "inventario_cajas";
const INVENTORY_MOVEMENTS = "inventario_cajas_movimientos";
const INVENTORY_META_COLLECTION = "inventario_cajas_meta";
const INVENTORY_META_ID = "estado";
const INVENTORY_GROUPS = ["BABY", "NIÑO", "JUVENIL", "DAMA", "HOMBRE"];
// Referencias que representan el encabezado de un producto, no una existencia por talla.
const INVENTORY_PRODUCT_HEADERS = new Set(["I18 A", "I18 BL", "I18 NE", "I19 BL", "I19 NE"]);
let inventoryItems = [];
let inventoryUnsubscribe = null;
let inventoryReady = false;
let inventoryBusy = false;

function inventoryId(category, reference) {
  const normalized = `${category}_${reference}`.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/[^a-z0-9]+/g, "_").replace(/^_|_$/g, "");
  return `ref_${normalized}`.slice(0, 140);
}
function inventoryReferenceCompare(a, b) {
  // Orden alfanumérico natural: B16 queda entre B15 y B32.
  return String(a.reference || "").localeCompare(String(b.reference || ""), "es", { numeric: true, sensitivity: "base", ignorePunctuation: false });
}
function inventoryEscape(value) { return String(value ?? "").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c])); }
function inventoryDate(value) {
  if (!value) return "—";
  const date = value.toDate ? value.toDate() : new Date(value);
  return Number.isNaN(date.getTime()) ? "—" : new Intl.DateTimeFormat("es-CO", {dateStyle:"short", timeStyle:"short"}).format(date);
}
function setInventoryStatus(message, state="info") {
  const el = $("inventorySyncStatus");
  if (!el) return;
  el.innerHTML = `<span class="sync-dot ${state}"></span>${inventoryEscape(message)}`;
}
function renderInventoryTable() {
  const body = $("inventoryTableBody");
  let number = 0, total = 0;
  const html = INVENTORY_GROUPS.map(group => {
    const rows = inventoryItems.filter(item => item.category === group && item.active !== false).sort(inventoryReferenceCompare);
    if (!rows.length) return "";
    const groupRows = rows.map(item => {
      if (INVENTORY_PRODUCT_HEADERS.has(item.reference.trim().toLocaleUpperCase("es"))) {
        return `<tr class="inventory-group-row inventory-product-header"><th colspan="3">${inventoryEscape(item.reference)}</th></tr>`;
      }
      number++;
      const quantity = Number(item.quantity || 0);
      total += quantity;
      return `<tr><td>${number}</td><td>${inventoryEscape(item.reference)}</td><td class="inventory-quantity">${quantity.toLocaleString("es-CO")}</td></tr>`;
    }).join("");
    return `<tr class="inventory-group-row"><th colspan="3">${inventoryEscape(group)}</th></tr>${groupRows}`;
  }).join("");
  body.innerHTML = html || '<tr><td colspan="3" class="inventory-empty">No hay referencias registradas.</td></tr>';
  $("inventoryGrandTotal").textContent = total.toLocaleString("es-CO");
  renderInventoryReferenceManager();
  refreshInventoryReferenceSelect();
}
async function downloadInventoryExcel() {
  const button = $("downloadInventoryExcelButton");
  if (!inventoryReady || inventoryBusy) {
    alert("Espera a que el inventario termine de sincronizarse antes de descargarlo.");
    return;
  }
  if (!window.XLSX) {
    alert("No está disponible la herramienta para generar Excel. Verifica tu conexión y vuelve a intentarlo.");
    return;
  }
  const originalLabel = button.textContent;
  button.disabled = true;
  button.textContent = "Preparando Excel…";
  try {
    const rows = [["INVENTARIO DE CAJAS"], ["Última actualización", $("inventoryLastUser").textContent, "Fecha", $("inventoryLastDate").textContent], [], ["N.º", "REFERENCIA", "CANTIDAD"]];
    let number = 0;
    let total = 0;
    INVENTORY_GROUPS.forEach(group => {
      const items = inventoryItems
        .filter(item => item.category === group && item.active !== false)
        .sort(inventoryReferenceCompare);
      if (!items.length) return;
      rows.push([group]);
      items.forEach(item => {
        const reference = String(item.reference || "").trim();
        if (INVENTORY_PRODUCT_HEADERS.has(reference.toLocaleUpperCase("es"))) {
          rows.push([reference]);
          return;
        }
        number += 1;
        const quantity = Number(item.quantity || 0);
        total += quantity;
        rows.push([number, reference, quantity]);
      });
    });
    rows.push(["TOTAL DE CAJAS", "", total]);

    const ws = XLSX.utils.aoa_to_sheet(rows);
    const lastRow = rows.length;
    ws["!merges"] = [{s:{r:0,c:0},e:{r:0,c:2}}];
    // Combinar las filas de categoría y los encabezados de producto.
    for (let r = 4; r < lastRow - 1; r++) {
      if (rows[r].length === 1) ws["!merges"].push({s:{r,c:0},e:{r,c:2}});
    }
    ws["!cols"] = [{wch:10},{wch:30},{wch:18}];
    ws["!rows"] = rows.map((_,i)=>({hpt:i===0?26:(i===2?8:21)}));
    const border = {top:{style:"thin",color:{rgb:"18201E"}},bottom:{style:"thin",color:{rgb:"18201E"}},left:{style:"thin",color:{rgb:"18201E"}},right:{style:"thin",color:{rgb:"18201E"}}};
    const setStyle = (r,c,style) => { const addr=XLSX.utils.encode_cell({r,c}); ws[addr] ||= {t:"s",v:""}; ws[addr].s={...(ws[addr].s||{}),...style,border}; };
    for (let c=0;c<3;c++) setStyle(0,c,{fill:{fgColor:{rgb:"173D35"}},font:{bold:true,color:{rgb:"FFFFFF"},sz:16},alignment:{horizontal:"center",vertical:"center"}});
    [0,1,2,3].forEach(c=>{ if(c<3) setStyle(1,c,{font:{bold:c===0||c===2,color:{rgb:"46534F"}},alignment:{vertical:"center"}}); });
    for (let c=0;c<3;c++) setStyle(3,c,{fill:{fgColor:{rgb:"EAF1ED"}},font:{bold:true,color:{rgb:"173D35"}},alignment:{horizontal:"center",vertical:"center"}});
    for (let r=4;r<lastRow-1;r++) {
      if (rows[r].length===1) {
        for(let c=0;c<3;c++) setStyle(r,c,{fill:{fgColor:{rgb:"D8E8F2"}},font:{bold:true,color:{rgb:"152C3C"}},alignment:{horizontal:"center",vertical:"center"}});
      } else {
        const fill = ((r-4)%2===0)?"FFFFFF":"F5F6F5";
        for(let c=0;c<3;c++) setStyle(r,c,{fill:{fgColor:{rgb:fill}},font:{color:{rgb:"18201E"},bold:c===2},alignment:{horizontal:"center",vertical:"center"},numFmt:c===2?'#,##0':'General'});
      }
    }
    for(let c=0;c<3;c++) setStyle(lastRow-1,c,{fill:{fgColor:{rgb:"FFF2D2"}},font:{bold:true,color:{rgb:"18201E"}},alignment:{horizontal:"center",vertical:"center"},numFmt:c===2?'#,##0':'General'});
    ws["!autofilter"] = {ref:`A4:C${lastRow-1}`};
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb,ws,"Inventario");
    const date = new Date().toISOString().slice(0,10);
    XLSX.writeFile(wb,`Inventario_Cajas_${date}.xlsx`);
  } catch (error) {
    console.error("Error al exportar inventario:",error);
    alert("No se pudo generar el Excel del inventario. Inténtalo nuevamente.");
  } finally {
    button.disabled = false;
    button.textContent = originalLabel;
  }
}

function renderInventoryReferenceManager() {
  const box = $("inventoryReferenceManager");
  if (!box) return;
  const active = inventoryItems.filter(x => x.active !== false && !INVENTORY_PRODUCT_HEADERS.has(x.reference.trim().toLocaleUpperCase("es"))).sort((a,b)=>INVENTORY_GROUPS.indexOf(a.category)-INVENTORY_GROUPS.indexOf(b.category) || inventoryReferenceCompare(a,b));
  $("inventoryReferenceCount").textContent = `${active.length} referencias`;
  box.innerHTML = INVENTORY_GROUPS.map(group => {
    const rows = active.filter(x=>x.category===group);
    if (!rows.length) return "";
    return `<div class="inventory-manager-group"><strong>${inventoryEscape(group)}</strong>${rows.map(item=>`<div class="inventory-manager-row"><span>${inventoryEscape(item.reference)}</span><button type="button" class="inventory-remove-reference" data-remove-inventory="${inventoryEscape(item.id)}" aria-label="Retirar ${inventoryEscape(item.reference)}">Retirar</button></div>`).join("")}</div>`;
  }).join("") || '<p class="inventory-empty">No hay referencias activas.</p>';
  box.querySelectorAll("[data-remove-inventory]").forEach(button => button.addEventListener("click", () => removeInventoryReference(button.dataset.removeInventory)));
}
function refreshInventoryReferenceSelect() {
  const select = $("inventoryReferenceSelect");
  if (!select) return;
  const current = select.value;
  const active = inventoryItems.filter(x=>x.active !== false && !INVENTORY_PRODUCT_HEADERS.has(x.reference.trim().toLocaleUpperCase("es"))).sort((a,b)=>INVENTORY_GROUPS.indexOf(a.category)-INVENTORY_GROUPS.indexOf(b.category) || inventoryReferenceCompare(a,b));
  select.innerHTML = '<option value="">Selecciona una referencia</option>' + active.map(item=>`<option value="${inventoryEscape(item.id)}">${inventoryEscape(item.category)} · ${inventoryEscape(item.reference)}</option>`).join("");
  if (active.some(x=>x.id===current)) select.value=current;
  updateInventoryCalculation();
}
function selectedInventoryItem() { return inventoryItems.find(x=>x.id===$("inventoryReferenceSelect").value && x.active!==false); }
function updateInventoryCalculation() {
  const item = selectedInventoryItem();
  const current = item ? Number(item.quantity||0) : null;
  const deltaText = $("inventoryDelta").value.trim();
  const delta = deltaText === "" ? null : Number(deltaText);
  $("inventoryCurrentQuantity").textContent = current === null ? "—" : current.toLocaleString("es-CO");
  const result = current !== null && delta !== null && Number.isFinite(delta) ? current + delta : null;
  $("inventoryNewQuantity").textContent = result === null ? "—" : result.toLocaleString("es-CO");
  const valid = !!item && delta !== null && Number.isInteger(delta) && delta !== 0 && result >= 0 && !inventoryBusy;
  $("saveInventoryQuantity").disabled = !valid;
  $("inventoryQuantityMessage").textContent = !item ? "Selecciona una referencia." :
    deltaText === "" ? "Escribe una cantidad positiva para sumar o negativa para restar." :
    !Number.isInteger(delta) || delta === 0 ? "La modificación debe ser un número entero distinto de cero." :
    result < 0 ? "La cantidad final no puede ser negativa." : "Revisa el resultado y pulsa Actualizar inventario.";
  $("inventoryQuantityMessage").classList.toggle("error", !!item && result !== null && result < 0);
}
function openInventoryModal(id) { $(id).hidden = false; }
function closeInventoryModal(id) { $(id).hidden = true; }
function renderInventoryMeta(data={}) {
  $("inventoryLastUser").textContent = data.lastUser || "Sin movimientos registrados";
  $("inventoryLastDate").textContent = inventoryDate(data.updatedAt);
}
async function seedInventoryIfEmpty() {
  const refs = await getDocs(collection(db, INVENTORY_COLLECTION));
  if (!refs.empty) return;
  setInventoryStatus("Preparando referencias iniciales…");
  const batch = writeBatch(db);
  INVENTORY_SEED.forEach(item => {
    batch.set(doc(db, INVENTORY_COLLECTION, item.id), {...item, active:true, quantity:0, createdAt:serverTimestamp(), updatedAt:serverTimestamp()});
  });
  await batch.commit();
}
function startInventory() {
  if (inventoryUnsubscribe) inventoryUnsubscribe();
  inventoryReady = false;
  setInventoryStatus("Conectando inventario compartido…");
  $("inventoryTableBody").innerHTML = '<tr><td colspan="3" class="inventory-empty">Conectando con Firebase…</td></tr>';
  seedInventoryIfEmpty().then(() => {
    inventoryUnsubscribe = onSnapshot(collection(db, INVENTORY_COLLECTION), snapshot => {
      inventoryItems = snapshot.docs.map(d=>({id:d.id,...d.data()})).filter(x=>x.active!==false);
      inventoryReady = true;
      renderInventoryTable();
      setInventoryStatus("Sincronizado en tiempo real", "success");
    }, error => {
      console.error(error);
      setInventoryStatus("No se pudo sincronizar. Revisa permisos de Firebase.", "error");
      $("inventoryTableBody").innerHTML = '<tr><td colspan="3" class="inventory-empty">No se pudo cargar el inventario. Verifica la conexión y los permisos de Firestore.</td></tr>';
    });
    onSnapshot(doc(db, INVENTORY_META_COLLECTION, INVENTORY_META_ID), snap => renderInventoryMeta(snap.exists()?snap.data():{}), error=>console.error(error));
  }).catch(error => {
    console.error(error);
    setInventoryStatus("Error al inicializar. Revisa permisos de Firebase.", "error");
    $("inventoryTableBody").innerHTML = '<tr><td colspan="3" class="inventory-empty">Firebase no permitió inicializar el inventario. Es posible que deban ajustarse las reglas de Firestore.</td></tr>';
  });
}
async function removeInventoryReference(id) {
  const item = inventoryItems.find(x=>x.id===id);
  if (!item) return;
  if (!confirm(`¿Retirar "${item.reference}" del grupo ${item.category}? Su historial de movimientos se conservará.`)) return;
  try {
    await setDoc(doc(db, INVENTORY_COLLECTION, id), {active:false, updatedAt:serverTimestamp()}, {merge:true});
    await addDoc(collection(db, INVENTORY_MOVEMENTS), {referenceId:id, reference:item.reference, category:item.category, type:"retirar_referencia", user:auth.currentUser?.email||"Usuario", createdAt:serverTimestamp()});
    await setDoc(doc(db, INVENTORY_META_COLLECTION,INVENTORY_META_ID), {lastUser:auth.currentUser?.email||"Usuario", updatedAt:serverTimestamp()}, {merge:true});
  } catch(error) {
    console.error(error); alert("No se pudo retirar la referencia. Verifica los permisos de Firestore.");
  }
}
$("openReferencesButton").addEventListener("click", () => { $("newInventoryCategory").innerHTML=INVENTORY_GROUPS.map(x=>`<option value="${inventoryEscape(x)}">${inventoryEscape(x)}</option>`).join(""); renderInventoryReferenceManager(); openInventoryModal("referencesModal"); });
$("openQuantityButton").addEventListener("click", () => { $("inventoryQuantityForm").reset(); refreshInventoryReferenceSelect(); updateInventoryCalculation(); openInventoryModal("quantityModal"); });
$("downloadInventoryExcelButton").addEventListener("click", downloadInventoryExcel);
document.querySelectorAll("[data-close-inventory-modal]").forEach(button=>button.addEventListener("click",()=>closeInventoryModal(button.dataset.closeInventoryModal)));
document.querySelectorAll(".inventory-modal-backdrop").forEach(backdrop=>backdrop.addEventListener("click",event=>{if(event.target===backdrop)closeInventoryModal(backdrop.id)}));
$("addInventoryReferenceForm").addEventListener("submit", async event => {
  event.preventDefault();
  const category=$("newInventoryCategory").value;
  const reference=$("newInventoryReference").value.trim().replace(/\s+/g," ");
  if(!reference) return;
  if(inventoryItems.some(x=>x.active!==false && x.category===category && x.reference.toLocaleLowerCase("es")===reference.toLocaleLowerCase("es"))) { alert("Esa referencia ya existe en el grupo seleccionado."); return; }
  const id=inventoryId(category,reference);
  try {
    await setDoc(doc(db,INVENTORY_COLLECTION,id),{reference,category,quantity:0,sort:Date.now(),active:true,createdAt:serverTimestamp(),updatedAt:serverTimestamp(),createdBy:auth.currentUser?.email||"Usuario"});
    await addDoc(collection(db,INVENTORY_MOVEMENTS),{referenceId:id,reference,category,type:"agregar_referencia",user:auth.currentUser?.email||"Usuario",createdAt:serverTimestamp()});
    await setDoc(doc(db,INVENTORY_META_COLLECTION,INVENTORY_META_ID),{lastUser:auth.currentUser?.email||"Usuario",updatedAt:serverTimestamp()},{merge:true});
    $("newInventoryReference").value="";
  } catch(error) { console.error(error); alert("No se pudo agregar la referencia. Verifica los permisos de Firestore."); }
});
$("inventoryReferenceSelect").addEventListener("change",updateInventoryCalculation);
$("inventoryDelta").addEventListener("input",updateInventoryCalculation);
$("inventoryQuantityForm").addEventListener("submit",async event=>{
  event.preventDefault();
  const item=selectedInventoryItem();
  const delta=Number($("inventoryDelta").value);
  if(!item || !Number.isInteger(delta) || delta===0) return;
  inventoryBusy=true; updateInventoryCalculation();
  const movementRef=doc(collection(db,INVENTORY_MOVEMENTS));
  const ref=doc(db,INVENTORY_COLLECTION,item.id);
  const meta=doc(db,INVENTORY_META_COLLECTION,INVENTORY_META_ID);
  try {
    await runTransaction(db,async transaction=>{
      const snap=await transaction.get(ref);
      if(!snap.exists() || snap.data().active===false) throw new Error("La referencia ya no está disponible.");
      const previous=Number(snap.data().quantity||0);
      const next=previous+delta;
      if(next<0) throw new Error("La cantidad no puede quedar negativa. Actualiza la pantalla y vuelve a intentar.");
      transaction.update(ref,{quantity:next,updatedAt:serverTimestamp(),updatedBy:auth.currentUser?.email||"Usuario"});
      transaction.set(movementRef,{referenceId:item.id,reference:item.reference,category:item.category,previous,delta,result:next,type:delta>0?"entrada":"salida",user:auth.currentUser?.email||"Usuario",createdAt:serverTimestamp()});
      transaction.set(meta,{lastUser:auth.currentUser?.email||"Usuario",updatedAt:serverTimestamp()},{merge:true});
    });
    closeInventoryModal("quantityModal");
    $("inventoryQuantityForm").reset();
  } catch(error) {
    console.error(error); alert(error.message||"No se pudo actualizar la cantidad. Verifica los permisos de Firestore.");
  } finally {
    inventoryBusy=false; updateInventoryCalculation();
  }
});
$("inventoryBack").addEventListener("click",showHome);
