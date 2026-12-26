import { initializeApp } from "https://www.gstatic.com/firebasejs/13.4.0/firebase-app.js";
import { getAuth, onAuthStateChanged, signInWithEmailAndPassword, signOut } from "https://www.gstatic.com/firebasejs/13.4.0/firebase-auth.js";
import { getFirestore, collection, doc, getDocs, onSnapshot, setDoc, deleteDoc, writeBatch, runTransaction, serverTimestamp, addDoc } from "https://www.gstatic.com/firebasejs/13.4.0/firebase-firestore.js";

const $ = id => document.getElementById(id);

// Convierte a mayúsculas todo texto que ingrese un usuario en la aplicación.
// No altera credenciales, correos, contraseñas, números ni campos de fecha/hora.
function normalizeUserTextField(field) {
  if (!field || !(field instanceof HTMLElement)) return;
  const tag = field.tagName;
  if (tag === "TEXTAREA" || (tag === "INPUT" && ["text", "search", "tel"].includes((field.type || "text").toLowerCase()))) {
    const start = typeof field.selectionStart === "number" ? field.selectionStart : null;
    const end = typeof field.selectionEnd === "number" ? field.selectionEnd : null;
    const upper = field.value.toLocaleUpperCase("es-CO");
    if (field.value !== upper) {
      field.value = upper;
      if (start !== null && end !== null) {
        try { field.setSelectionRange(start, end); } catch (_) {}
      }
    }
  } else if (field.isContentEditable) {
    const upper = field.textContent.toLocaleUpperCase("es-CO");
    if (field.textContent !== upper) field.textContent = upper;
  }
}
document.addEventListener("input", event => normalizeUserTextField(event.target), true);
document.addEventListener("change", event => normalizeUserTextField(event.target), true);
document.addEventListener("paste", event => {
  const field = event.target;
  if (field instanceof HTMLElement && (field.tagName === "TEXTAREA" || (field.tagName === "INPUT" && ["text", "search", "tel"].includes((field.type || "text").toLowerCase())))) {
    setTimeout(() => normalizeUserTextField(field), 0);
  }
}, true);


// Firebase Authentication y Firestore para inventario y sincronización de producción.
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

// Roles cerrados por UID: solo Creaciones KROKI administra la aplicación.
const ADMIN_UID = "K8NqFswOi2dxfovzQnZ4t7fKosL2";
const SUPERVISOR_UID = "6ScLcSUflCa00BB99FLeRnMoBVl1";
const INVENTORY_ONLY_UID = "JjDizJok57dmq1aMhJKiHt5lax72";
const INVENTORY_VIEWER_EMAIL = "creacioneskrokicol+consultarinventario@gmail.com";
const SUPPLY_MANAGER_UID = "ACn0npkVxaRArmt0UEVuS55Vhtx2";
const SUPPLY_MANAGER_EMAIL = "creacioneskrokicol+insumos@gmail.com";
function isSupplyManagerUser(user = auth.currentUser) { return !!user && user.uid === SUPPLY_MANAGER_UID; }
function isInventoryViewer(user = auth.currentUser) { return !!user && String(user.email || "").toLowerCase() === INVENTORY_VIEWER_EMAIL; }
function isAdminUser(user = auth.currentUser) { return !!user && user.uid === ADMIN_UID; }
function isSupervisorUser(user = auth.currentUser) { return !!user && user.uid === SUPERVISOR_UID; }
function isInventoryOnlyUser(user = auth.currentUser) { return !!user && user.uid === INVENTORY_ONLY_UID; }
function canOperateProduction(user = auth.currentUser) { return isAdminUser(user) || isSupervisorUser(user); }
function isAuthorizedUser(user = auth.currentUser) { return canOperateProduction(user) || isInventoryOnlyUser(user) || isInventoryViewer(user) || isSupplyManagerUser(user); }
function getSessionRoleLabel(user = auth.currentUser) {
  if (isAdminUser(user)) return "Administrador";
  if (isSupervisorUser(user)) return "Supervisor";
  if (isInventoryOnlyUser(user)) return "Inventario";
  if (isInventoryViewer(user)) return "Supervisor";
  if (isSupplyManagerUser(user)) return "INSUMOS";
  return "Sin sesión";
}
function updateSessionIndicators(user = auth.currentUser) {
  const role = getSessionRoleLabel(user);
  const active = !!user && isAuthorizedUser(user);
  const homeBadge = $("activeSessionBadge");
  if (homeBadge) {
    homeBadge.textContent = active ? `Sesión: ${role}` : "";
    homeBadge.hidden = !active;
    homeBadge.dataset.role = role.toLowerCase();
  }
  document.querySelectorAll(".topbar").forEach(header => {
    let badge = header.querySelector(":scope > .session-badge");
    if (!badge) {
      badge = document.createElement("span");
      badge.className = "session-badge topbar-session-badge";
      const backButton = Array.from(header.children).find(el => el.matches("button"));
      header.insertBefore(badge, backButton || null);
    }
    badge.textContent = active ? `Sesión: ${role}` : "";
    badge.hidden = !active;
    badge.dataset.role = role.toLowerCase();
  });
}
function writeProductionExcel(...args) { if (isSupplyManagerUser()) { alert("Tu perfil solo tiene acceso al Inventario de Insumos."); return; } if (isInventoryViewer()) { alert("Tu perfil solo puede consultar los inventarios; no puede descargar Excel."); return; } if (isInventoryOnlyUser()) { alert("Tu perfil solo puede descargar el Excel de Inventario."); return; } return XLSX.writeFile(...args); }
function applyUserPermissions(user) {
  const inventoryOnly = isInventoryOnlyUser(user);
  const inventoryViewer = isInventoryViewer(user);
  const supplyManager = isSupplyManagerUser(user);
  const admin = isAdminUser(user);
  document.body.classList.toggle("inventory-readonly", inventoryOnly);
  document.body.classList.toggle("inventory-viewer", inventoryViewer);
  document.body.classList.toggle("supply-manager", supplyManager);
  document.querySelectorAll("[data-section]").forEach(button => {
    const key = button.dataset.section;
    button.hidden = supplyManager
      ? key !== "inventario-insumos"
      : inventoryViewer && !["inventario", "inventario-material", "inventario-insumos"].includes(key);
  });
  // Todos pueden consultar la biblioteca maestra; solo el administrador la modifica.
  document.querySelectorAll(".formats-guide-section").forEach(section => { section.hidden = false; });
  document.querySelectorAll(".backup-panel").forEach(section => { section.hidden = false; });
  const referencesButton = $("openReferencesButton");
  if (referencesButton) referencesButton.hidden = inventoryOnly;
  const materialReferencesButton = $("openMaterialReferencesButton");
  if (materialReferencesButton) materialReferencesButton.hidden = inventoryOnly;
  if (inventoryViewer || supplyManager) { document.querySelectorAll(".formats-guide-section, .backup-panel").forEach(el => el.hidden = true); document.querySelectorAll(".lots-quick-access").forEach(el => el.hidden = true); }
  const intro = document.querySelector(".home-intro .muted");
  if (intro) intro.textContent = supplyManager
    ? "Acceso exclusivo: puedes administrar el Inventario de Insumos."
    : inventoryViewer
    ? "Acceso de consulta: puedes visualizar Inventario Cajas e Inventario de Material."
    : inventoryOnly
    ? "Puedes consultar todas las secciones. Solo puedes actualizar las existencias del inventario."
    : admin ? "Acceso de administrador: puedes gestionar toda la aplicación."
    : "Acceso de supervisor: puedes gestionar la operación y los registros.";
  applyInventoryReadOnlyUI();
  applyInventoryViewerUI();
  applySupplyManagerUI();
}

// Refuerza la vista de solo lectura del usuario de inventarios en pantallas
// dinámicas (formatos, tablas y registros que se dibujan después de iniciar sesión).
function applyInventoryReadOnlyUI() {
  if (!isInventoryOnlyUser()) return;
  const hide = selector => document.querySelectorAll(selector).forEach(el => { el.hidden = true; });
  // Inventarios puede navegar y consultar, pero no ejecutar acciones de producción.
  hide("#newProgramButton, #saveProgramButton, #openFormatPicker, #addColorRow, #importProductionBackup, #exportProductionBackup, #addFormatInput, .upload-button, .remove-format, #openReferencesButton, #openMaterialReferencesButton, #clearOperariosEntries, #addOperarioEntry, #clearOperarioForm, #downloadOperariosExcel, #addTpuEntry, #clearTpuForm, #manageTpuOperators, #saveTpuOperators, #downloadFromPreview, [data-delete-tpu], [data-delete-lot], [data-delete-operario], [data-remove-color], [data-remove-inventory], .backup-panel");

  const readOnlyRoots = ["#programacionView", "#operariosView", "#operariosTpuView", "#areasView", "#sectionView", "#formatsView", "#blankFormatsView"];
  readOnlyRoots.forEach(rootSelector => {
    const root = document.querySelector(rootSelector);
    if (!root) return;
    // Todos los campos de estos módulos son de consulta para el usuario de inventarios.
    root.querySelectorAll("input, textarea, select").forEach(el => {
      el.disabled = true;
      el.readOnly = true;
    });
    // Bloquea cualquier descarga de plantillas, formatos por lote o respaldos.
    root.querySelectorAll('a[download], button[id*="download" i], button[class*="download" i]').forEach(el => { el.hidden = true; el.disabled = true; });
    root.querySelectorAll("a[download]").forEach(el => { el.removeAttribute("download"); el.setAttribute("aria-disabled", "true"); });
    // Oculta botones operativos; conserva navegación, consulta y vista previa.
    const actionLabel = /descargar|exportar|guardar|limpiar|agregar operario|añadir operario|eliminar|retirar|actualizar datos|terminar lote|añadir programación|agregar programación|agregar color|elegir formatos|importar respaldo|confirmar selección|subir formato|modificar/i;
    root.querySelectorAll("button").forEach(button => {
      const label = (button.textContent || "").trim().replace(/[＋↓×]/g, "").trim();
      if (actionLabel.test(label) || button.matches("[data-remove], [data-remove-color], [data-delete-operario], [data-delete-lot]")) {
        button.hidden = true;
        button.disabled = true;
      }
    });
  });
  // La biblioteca guía se puede consultar, pero no descargar sus archivos.
  document.querySelectorAll("#formatsView a[download], #formatGrid a, .format-toolbar a").forEach(link => {
    link.hidden = true;
    link.setAttribute("aria-disabled", "true");
    link.removeAttribute("download");
    link.addEventListener("click", event => { event.preventDefault(); event.stopImmediatePropagation(); }, true);
  });
  // El usuario puede abrir un lote y sus vistas previas, pero nunca editarlo.
  document.querySelectorAll("[data-edit-lot]").forEach(button => { if (button.textContent !== "Consultar") button.textContent = "Consultar"; });
}

// Segunda barrera: impide las acciones de escritura/descarga aunque se invoquen
// desde consola o desde un control que se haya renderizado después.
document.addEventListener("click", event => {
  if (isInventoryViewer()) {
    const blocked = event.target.closest("#downloadInventoryExcelButton, #downloadMaterialExcelButton, #downloadSupplyExcelButton, #openReferencesButton, #openMaterialReferencesButton, #openSupplyReferencesButton, [data-remove-inventory], [id*='download' i]");
    if (blocked) { event.preventDefault(); event.stopImmediatePropagation(); alert("Tu perfil solo puede consultar los inventarios."); return; }
  }
  if (!isInventoryOnlyUser()) return;
  const target = event.target.closest("a[download], #exportProductionBackup, #importProductionBackup, #addOperarioEntry, #clearOperarioForm, #clearOperariosEntries, #downloadOperariosExcel, #downloadFromPreview, [id^='download-'], [id^='downloadCapellada'], [id^='downloadCorreas'], [id^='downloadPlanta']");
  if (target && !target.closest("#inventoryView, #materialInventoryView")) {
    event.preventDefault();
    event.stopImmediatePropagation();
    alert("Tu perfil solo puede descargar el Excel de Inventario.");
  }
}, true);



function applyInventoryViewerUI() {
  if (!isInventoryViewer()) return;
  const allowedRoots = ["#inventoryView", "#materialInventoryView", "#supplyInventoryView"];
  document.querySelectorAll("[data-section]").forEach(button => {
    if (!["inventario", "inventario-material", "inventario-insumos"].includes(button.dataset.section)) button.hidden = true;
  });
  document.querySelectorAll(".backup-panel, .formats-guide-section, .session-actions").forEach(el => el.hidden = true);
  document.querySelectorAll("#inventoryView button, #materialInventoryView button").forEach(button => {
    const label = (button.textContent || "").trim();
    if (/descargar|exportar|agregar|añadir|eliminar|retirar|modificar|guardar|actualizar|entrada|salida|\+|−|-/i.test(label) || /download|add|remove|edit|save|update|quantity/i.test(button.id)) {
      button.hidden = true; button.disabled = true;
    }
  });
  document.querySelectorAll("#inventoryView input, #materialInventoryView input, #inventoryView select, #materialInventoryView select, #inventoryView textarea, #materialInventoryView textarea").forEach(el => { el.disabled = true; el.readOnly = true; });
  document.querySelectorAll('a[download], button[id*="download" i], button[class*="download" i]').forEach(el => { el.hidden = true; el.disabled = true; });
}
function applySupplyManagerUI() {
  if (!isSupplyManagerUser()) return;
  document.querySelectorAll("[data-section]").forEach(button => { button.hidden = button.dataset.section !== "inventario-insumos"; });
  document.querySelectorAll(".formats-guide-section, .backup-panel, .lots-quick-access").forEach(el => { el.hidden = true; });
  const intro = document.querySelector(".home-intro .muted");
  const message = "Acceso exclusivo: puedes administrar el Inventario de Insumos.";
  // Evita que el MutationObserver se dispare a sí mismo indefinidamente.
  if (intro && intro.textContent !== message) intro.textContent = message;
  // El acceso al módulo se mantiene; las demás vistas se bloquean también al navegar por historial.
}
const supplyManagerObserver = new MutationObserver(() => applySupplyManagerUI());
supplyManagerObserver.observe(document.documentElement, { childList: true, subtree: true });

const inventoryViewerObserver = new MutationObserver(() => applyInventoryViewerUI());
inventoryViewerObserver.observe(document.documentElement, { childList: true, subtree: true });

const inventoryReadOnlyObserver = new MutationObserver(() => applyInventoryReadOnlyUI());
inventoryReadOnlyObserver.observe(document.documentElement, { childList: true, subtree: true });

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
    title: "Registro de Operarios Planta",
    description: "Administración del registro y la información de los operarios de Planta."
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

const passwordToggle = $("togglePassword");
passwordToggle.addEventListener("click", () => {
  const passwordInput = $("loginPassword");
  const showPassword = passwordInput.type === "password";
  passwordInput.type = showPassword ? "text" : "password";
  passwordToggle.setAttribute("aria-label", showPassword ? "Ocultar contraseña" : "Mostrar contraseña");
  passwordToggle.setAttribute("title", showPassword ? "Ocultar contraseña" : "Mostrar contraseña");
  passwordToggle.setAttribute("aria-pressed", String(showPassword));
  passwordToggle.innerHTML = showPassword
    ? '<svg class="password-eye" viewBox="0 0 24 24" aria-hidden="true"><path d="M3 3l18 18M10.6 10.6a2 2 0 002.8 2.8"/><path d="M9.9 5.2A10.8 10.8 0 0112 5c6.4 0 10 7 10 7a16 16 0 01-3.1 3.9M6.2 6.2C3.5 8 2 12 2 12s3.6 7 10 7a10 10 0 004-.8"/></svg>'
    : '<svg class="password-eye" viewBox="0 0 24 24" aria-hidden="true"><path d="M2 12s3.6-7 10-7 10 7 10 7-3.6 7-10 7S2 12 2 12Z"/><circle cx="12" cy="12" r="3"/></svg>';
});

$("loginForm").addEventListener("submit", async event => {
  event.preventDefault();
  const button = $("loginButton");
  $("loginMessage").textContent = "";
  button.disabled = true;
  button.textContent = "Ingresando…";
  try {
    const loginValue = $("loginEmail").value.trim();
    // Alias visible para el usuario restringido; Firebase sigue autenticando con correo/contraseña.
    const normalizedLogin = loginValue.toLocaleLowerCase("es").trim();
    const authEmail = normalizedLogin === "inventarios.kroki"
      ? "inventarios.kroki@gmail.com"
      : normalizedLogin === "consultar inventario"
        ? INVENTORY_VIEWER_EMAIL
        : normalizedLogin === "insumos"
          ? SUPPLY_MANAGER_EMAIL
          : loginValue;
    await signInWithEmailAndPassword(auth, authEmail, $("loginPassword").value);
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
  if (confirm("¿Quieres cerrar tu sesión?")) {
    try { sessionStorage.removeItem(KROKI_LAST_VIEW_KEY); sessionStorage.removeItem(KROKI_LAST_SCROLL_KEY); } catch (_) {}
    await signOut(auth);
  }
});

// Mantiene la sección actual y la posición de pantalla después de una recarga.
const KROKI_LAST_VIEW_KEY = "kroki_last_view_v1";
const KROKI_LAST_SCROLL_KEY = "kroki_last_scroll_v1";
let krokiScrollSavePending = false;
function saveKrokiPosition() {
  try {
    const view = history.state?.krokiApp ? history.state.krokiView : (sessionStorage.getItem(KROKI_LAST_VIEW_KEY) || "home");
    sessionStorage.setItem(KROKI_LAST_VIEW_KEY, view || "home");
    sessionStorage.setItem(KROKI_LAST_SCROLL_KEY, String(window.scrollY || 0));
  } catch (error) { console.warn("No se pudo guardar la posición actual.", error); }
}
function restoreKrokiPosition() {
  let savedScroll = 0;
  try { savedScroll = Math.max(0, Number(sessionStorage.getItem(KROKI_LAST_SCROLL_KEY)) || 0); } catch (_) {}
  requestAnimationFrame(() => requestAnimationFrame(() => window.scrollTo({ top: savedScroll, left: 0, behavior: "auto" })));
}
window.addEventListener("scroll", () => {
  if (krokiScrollSavePending) return;
  krokiScrollSavePending = true;
  requestAnimationFrame(() => { krokiScrollSavePending = false; saveKrokiPosition(); });
}, { passive: true });
window.addEventListener("pagehide", saveKrokiPosition);
try { if ("scrollRestoration" in history) history.scrollRestoration = "manual"; } catch (_) {}

function showHome() {
  try { sessionStorage.setItem(KROKI_LAST_VIEW_KEY, "home"); sessionStorage.setItem(KROKI_LAST_SCROLL_KEY, "0"); } catch (_) {}
  if (signatureUnsubscribe) { signatureUnsubscribe(); signatureUnsubscribe = null; }
  const signatureView = $("signatureView"); if (signatureView) signatureView.hidden = true;
  if (history.state?.krokiApp && history.state.krokiView !== "home") {
    history.replaceState({ krokiApp: true, krokiView: "home" }, "", location.href);
  }
  $("operariosView").hidden = true;
  $("operariosTpuView").hidden = true;
  $("areasView").hidden = true;
  $("lotsView").hidden = true;
  $("homeScreen").hidden = false;
  $("sectionView").hidden = true;
  $("formatsView").hidden = true;
  $("programacionView").hidden = true;
  $("inventoryView").hidden = true;
  $("materialInventoryView").hidden = true;
  $("supplyInventoryView").hidden = true;
  $("blankFormatsView").hidden = true;
}
function hideMainViews(){["homeScreen","sectionView","formatsView","programacionView","inventoryView","materialInventoryView","supplyInventoryView","blankFormatsView","operariosView","operariosTpuView","areasView","lotsView","signatureView"].forEach(id=>{const el=$(id);if(el)el.hidden=true;});}
function openSection(key, addHistory = true) {
  try { sessionStorage.setItem(KROKI_LAST_VIEW_KEY, key); if (addHistory) sessionStorage.setItem(KROKI_LAST_SCROLL_KEY, "0"); } catch (_) {}
  if (addHistory && history.state?.krokiApp) {
    history.pushState({ krokiApp: true, krokiView: key }, "", location.href);
  }
  if (isSupplyManagerUser() && key !== "inventario-insumos") { alert("Tu usuario solo tiene acceso al Inventario de Insumos."); return; }
  if (isInventoryViewer() && !["inventario", "inventario-material", "inventario-insumos"].includes(key)) { alert("Tu usuario solo tiene acceso de consulta a los inventarios."); return; }
  if (key === "firma-digital") { hideMainViews(); $("signatureView").hidden = false; openSignatureView(); return; }
  if (key === "lotes") { hideMainViews(); $("lotsView").hidden = false; renderLotsDashboard(false); return; }
  if (key === "operarios") { hideMainViews(); $("operariosView").hidden = false; renderOperariosLots(); return; }
  if (key === "operarios-tpu") { hideMainViews(); $("operariosTpuView").hidden = false; renderTpuEntries(); return; }
  if (key === "areas") { hideMainViews(); $("areasView").hidden = false; renderProductionAreaLots(); return; }
  if (key === "formatos") { hideMainViews(); $("formatsView").hidden = false; renderFormats(); return; }
  if (key === "formatos-blanco") { hideMainViews(); $("blankFormatsView").hidden = false; resetMaterialPlantFormat(); return; }
  if (key === "programacion") { $("homeScreen").hidden = true; $("sectionView").hidden = true; $("formatsView").hidden = true; $("programacionView").hidden = false; $("inventoryView").hidden = true; showLotList(); return; }
  if (key === "inventario") { hideMainViews(); $("inventoryView").hidden = false; startInventory(); return; }
  if (key === "inventario-material") { hideMainViews(); $("materialInventoryView").hidden = false; startMaterialInventory(); return; }
  if (key === "inventario-insumos") { hideMainViews(); $("supplyInventoryView").hidden = false; startSupplyInventory(); return; }
  const section = sections[key]; if (!section) return;
  $("sectionTitle").textContent = section.title; $("sectionDescription").textContent = section.description;
  $("homeScreen").hidden = true; $("sectionView").hidden = false; $("formatsView").hidden = true; $("programacionView").hidden = true;
}
document.querySelectorAll("[data-section]").forEach(button => {
  button.addEventListener("click", () => openSection(button.dataset.section));
});
window.addEventListener("popstate", event => {
  if (event.state?.krokiApp && event.state.krokiView && event.state.krokiView !== "home") {
    openSection(event.state.krokiView, false);
  } else {
    showHome();
  }
});
$("backHome").addEventListener("click", showHome);
$("formatsBack").addEventListener("click", showHome);

// FIRMA DIGITAL COMPARTIDA EN FIRESTORE.
const SIGNATURE_REF = doc(db, "firmas_digitales", "firma_principal");
let signatureUnsubscribe = null;
let signatureHasInk = false;
let signatureEditing = false;
let signatureDrawing = false;
let signatureLastPoint = null;
let signatureSavedImage = null;
let signatureRenderToken = 0;
const signatureCanvas = $("signatureCanvas");
const signatureContext = signatureCanvas?.getContext("2d");
const signatureCanvasWrap = signatureCanvas?.closest(".signature-canvas-wrap");
function setSignatureStatus(message, isError = false) {
  const status = $("signatureStatus");
  if (status) { status.textContent = message; status.style.color = isError ? "#b04438" : ""; }
}
function updateSignatureControls() {
  if ($("saveSignatureButton")) $("saveSignatureButton").disabled = !signatureHasInk;
  signatureCanvasWrap?.classList.toggle("has-ink", signatureHasInk || !!signatureSavedImage);
}
function drawSignatureImage(dataUrl) {
  if (!signatureContext || !dataUrl) return;
  const renderToken = signatureRenderToken;
  const image = new Image();
  image.onload = () => {
    if (renderToken !== signatureRenderToken) return;
    const rect = signatureCanvas.getBoundingClientRect();
    const ratio = window.devicePixelRatio || 1;
    signatureCanvas.width = Math.max(1, Math.round(rect.width * ratio));
    signatureCanvas.height = Math.max(1, Math.round(rect.height * ratio));
    signatureContext.setTransform(ratio, 0, 0, ratio, 0, 0);
    signatureContext.clearRect(0, 0, rect.width, rect.height);
    const scale = Math.min((rect.width - 36) / image.width, (rect.height - 36) / image.height);
    const width = image.width * scale, height = image.height * scale;
    signatureContext.drawImage(image, (rect.width - width) / 2, (rect.height - height) / 2, width, height);
    updateSignatureControls();
  };
  image.src = dataUrl;
}
function resizeSignatureCanvas() {
  if (!signatureCanvas || !signatureContext) return;
  const rect = signatureCanvas.getBoundingClientRect();
  if (!rect.width || !rect.height) return;
  const current = signatureHasInk ? signatureCanvas.toDataURL("image/png") : signatureSavedImage;
  const ratio = window.devicePixelRatio || 1;
  signatureCanvas.width = Math.max(1, Math.round(rect.width * ratio));
  signatureCanvas.height = Math.max(1, Math.round(rect.height * ratio));
  signatureContext.setTransform(ratio, 0, 0, ratio, 0, 0);
  signatureContext.lineCap = "round";
  signatureContext.lineJoin = "round";
  signatureContext.strokeStyle = "#123b36";
  signatureContext.lineWidth = 2.6;
  if (current) drawSignatureImage(current);
  else { signatureContext.clearRect(0, 0, rect.width, rect.height); updateSignatureControls(); }
}
function openSignatureView() {
  signatureRenderToken++;
  signatureHasInk = false; signatureEditing = false; signatureSavedImage = null;
  resizeSignatureCanvas();
  updateSignatureControls();
  setSignatureStatus("Consultando firma guardada…");
  if (signatureUnsubscribe) signatureUnsubscribe();
  signatureUnsubscribe = onSnapshot(SIGNATURE_REF, snap => {
    if (signatureEditing || signatureHasInk) return;
    if (snap.exists() && snap.data().imageData) {
      signatureSavedImage = snap.data().imageData;
      drawSignatureImage(signatureSavedImage);
      setSignatureStatus(`Firma guardada${snap.data().updatedBy ? ` por ${snap.data().updatedBy}` : ""}. Puedes actualizarla para realizar una nueva.`);
    } else {
      signatureSavedImage = null;
      resizeSignatureCanvas();
      setSignatureStatus("Aún no hay una firma guardada. Puedes firmar en el recuadro.");
    }
    updateSignatureControls();
  }, error => { console.error("No se pudo cargar la firma:", error); setSignatureStatus("No se pudo consultar la firma. Verifica la conexión y los permisos de Firebase.", true); });
}
function signaturePoint(event) {
  const rect = signatureCanvas.getBoundingClientRect();
  return { x: event.clientX - rect.left, y: event.clientY - rect.top };
}
signatureCanvas?.addEventListener("pointerdown", event => {
  if (!signatureContext) return;
  event.preventDefault();
  signatureRenderToken++; signatureEditing = true; signatureSavedImage = null; signatureDrawing = true;
  signatureLastPoint = signaturePoint(event);
  signatureCanvas.setPointerCapture?.(event.pointerId);
  signatureContext.beginPath(); signatureContext.moveTo(signatureLastPoint.x, signatureLastPoint.y);
  signatureContext.lineTo(signatureLastPoint.x + 0.1, signatureLastPoint.y + 0.1); signatureContext.stroke();
  signatureHasInk = true; updateSignatureControls();
  setSignatureStatus("Firma en edición. Pulsa Guardar firma para conservarla.");
});
signatureCanvas?.addEventListener("pointermove", event => {
  if (!signatureDrawing || !signatureContext) return;
  event.preventDefault();
  const point = signaturePoint(event);
  signatureContext.beginPath(); signatureContext.moveTo(signatureLastPoint.x, signatureLastPoint.y); signatureContext.lineTo(point.x, point.y); signatureContext.stroke();
  signatureLastPoint = point;
});
function finishSignatureStroke() { signatureDrawing = false; signatureLastPoint = null; }
signatureCanvas?.addEventListener("pointerup", finishSignatureStroke);
signatureCanvas?.addEventListener("pointercancel", finishSignatureStroke);
signatureCanvas?.addEventListener("lostpointercapture", finishSignatureStroke);
$("clearSignatureButton")?.addEventListener("click", () => {
  if (!signatureContext || !signatureCanvas) return;
  const rect = signatureCanvas.getBoundingClientRect();
  signatureContext.clearRect(0, 0, rect.width, rect.height);
  signatureRenderToken++; signatureHasInk = false; signatureEditing = true; signatureSavedImage = null;
  updateSignatureControls();
  setSignatureStatus("Cuadro limpio. Puedes realizar una nueva firma y guardarla.");
});
$("saveSignatureButton")?.addEventListener("click", async () => {
  if (!signatureHasInk || !signatureCanvas || !auth.currentUser) return;
  const button = $("saveSignatureButton"); button.disabled = true; button.textContent = "Guardando…";
  try {
    const imageData = signatureCanvas.toDataURL("image/png");
    await setDoc(SIGNATURE_REF, { imageData, updatedAt: serverTimestamp(), updatedBy: auth.currentUser.email || "Usuario" });
    signatureSavedImage = imageData; signatureHasInk = false; signatureEditing = false;
    updateSignatureControls();
    setSignatureStatus("Firma guardada correctamente. Estará disponible en los dispositivos autorizados.");
  } catch (error) {
    console.error("No se pudo guardar la firma:", error);
    setSignatureStatus("No se pudo guardar la firma. Verifica los permisos de Firebase.", true);
    button.disabled = false;
  } finally { button.textContent = "Guardar firma"; updateSignatureControls(); }
});
$("signatureBack")?.addEventListener("click", showHome);
window.addEventListener("resize", () => { if ($("signatureView") && !$("signatureView").hidden) resizeSignatureCanvas(); });



// SINCRONIZACIÓN COMPARTIDA DE PRODUCCIÓN EN FIRESTORE.
// Cada grupo de datos se guarda como un documento independiente para mantener
// compatibilidad con las estructuras locales actuales de la aplicación.
const PRODUCTION_KEYS = [
  "kroki_programaciones_v1",
  "kroki_produccion_capellada_v1",
  "kroki_produccion_correas_v1",
  "kroki_produccion_planta_v1",
  "kroki_produccion_pegue_v1",
  "kroki_produccion_linea_v1",
  "kroki_registros_operarios_v1",
  "kroki_registros_operarios_drafts_v1",
  "kroki_registros_operarios_tpu_v1"
];
const PRODUCTION_COLLECTION = "produccion_compartida";
const nativeSetItem = Storage.prototype.setItem;
let productionSyncReady = false;
let productionUnsubscribe = null;
let applyingCloudData = false;
const productionWriteQueues = new Map();

function setProductionSyncStatus(message, state = "") {
  const el = document.getElementById("productionSyncStatus");
  if (el) {
    el.textContent = message;
    el.dataset.state = state;
  }
}

// Intercepta únicamente las claves de producción; las preferencias y la
// biblioteca de formatos siguen siendo locales, igual que antes.
Storage.prototype.setItem = function(key, value) {
  // Inventarios puede consultar la información de producción, pero nunca guardarla.
  // Los datos recibidos desde Firestore se aplican mediante nativeSetItem y sí se permiten.
  if (this === localStorage && PRODUCTION_KEYS.includes(String(key)) && isInventoryOnlyUser() && !applyingCloudData) return;
  nativeSetItem.call(this, key, value);
  if (this !== localStorage || !PRODUCTION_KEYS.includes(String(key)) || applyingCloudData || !productionSyncReady || !auth.currentUser) return;
  const uid = auth.currentUser.uid;
  const previous = productionWriteQueues.get(key) || Promise.resolve();
  const next = previous.catch(() => {}).then(() => runTransaction(db, async transaction => {
    const ref = doc(db, PRODUCTION_COLLECTION, key);
    const programRef = doc(db, PRODUCTION_COLLECTION, "kroki_programaciones_v1");
    const current = await transaction.get(ref);
    const programSnap = key === "kroki_programaciones_v1" ? current : await transaction.get(programRef);
    const tombstones = new Set(programSnap.exists() && Array.isArray(programSnap.data()?.deletedLotIds) ? programSnap.data().deletedLotIds : []);
    let mergedValue;
    if (key === "kroki_programaciones_v1") {
      const cloud = safeJsonArray(current.exists() ? current.data()?.value : null);
      const local = safeJsonArray(String(value));
      const localIds = new Set(local.map(item => item?.id).filter(Boolean));
      // Una ausencia en el listado local se convierte en una marca de eliminación
      // persistente para que otros dispositivos no restauren ese lote.
      cloud.forEach(item => { if (item?.id && !localIds.has(item.id)) tombstones.add(item.id); });
      const byId = new Map(cloud.filter(item => item?.id && !tombstones.has(item.id)).map(item => [item.id, item]));
      local.forEach(item => { if (item?.id && !tombstones.has(item.id)) byId.set(item.id, item); });
      mergedValue = JSON.stringify([...byId.values()]);
    } else {
      mergedValue = filterDeletedLots(mergeProductionPayloads(key, current.exists() ? current.data()?.value : null, String(value)), tombstones);
    }
    transaction.set(ref, { value: mergedValue, ...(key === "kroki_programaciones_v1" ? { deletedLotIds: [...tombstones] } : {}), updatedAt: serverTimestamp(), updatedBy: auth.currentUser?.email || uid });
  }));
  productionWriteQueues.set(key, next);
  next.then(() => setProductionSyncStatus("Sincronizado en todos los dispositivos", "success"))
    .catch(error => {
      console.error("Error sincronizando producción:", error);
      setProductionSyncStatus("No se pudo guardar en la nube. Revisa conexión y reglas de Firestore.", "error");
    });
};

function safeJsonArray(raw) { try { const value = JSON.parse(raw || "[]"); return Array.isArray(value) ? value : []; } catch { return []; } }
function filterDeletedLots(raw, tombstones) {
  if (!tombstones?.size) return raw;
  try {
    const value = JSON.parse(raw);
    if (value && typeof value === "object" && !Array.isArray(value)) {
      tombstones.forEach(id => { if (Object.prototype.hasOwnProperty.call(value, id)) delete value[id]; });
      return JSON.stringify(value);
    }
  } catch (error) { console.warn("No se pudieron filtrar registros de lotes eliminados", error); }
  return raw;
}

async function deleteLotFromCloud(lotId) {
  const refs = PRODUCTION_KEYS.map(key => [key, doc(db, PRODUCTION_COLLECTION, key)]);
  const programRef = doc(db, PRODUCTION_COLLECTION, "kroki_programaciones_v1");
  await runTransaction(db, async transaction => {
    const snapshots = new Map();
    for (const [key, ref] of refs) snapshots.set(key, await transaction.get(ref));
    const programSnap = snapshots.get("kroki_programaciones_v1");
    const tombstones = new Set(programSnap?.exists() && Array.isArray(programSnap.data()?.deletedLotIds) ? programSnap.data().deletedLotIds : []);
    tombstones.add(lotId);
    for (const [key, ref] of refs) {
      const snap = snapshots.get(key);
      let value = snap?.exists() ? snap.data()?.value : null;
      if (key === "kroki_programaciones_v1") {
        value = JSON.stringify(safeJsonArray(value).filter(item => item?.id !== lotId));
      } else if (typeof value === "string") {
        value = filterDeletedLots(value, tombstones);
      }
      if (typeof value === "string") transaction.set(ref, { value, ...(key === "kroki_programaciones_v1" ? { deletedLotIds: [...tombstones] } : {}), updatedAt: serverTimestamp(), updatedBy: auth.currentUser?.email || "Usuario" });
    }
  });
}

function mergeProductionPayloads(key, cloudRaw, localRaw) {
  if (!cloudRaw) return localRaw;
  try {
    const cloud = JSON.parse(cloudRaw), local = JSON.parse(localRaw);
    // TPU usa IDs de registro y marcas de eliminación para sincronizar altas y bajas entre equipos.
    if (key === "kroki_registros_operarios_tpu_v1" && cloud && local && typeof cloud === "object" && typeof local === "object" && !Array.isArray(cloud) && !Array.isArray(local)) {
      const deleted = new Set([...(Array.isArray(cloud._deletedIds) ? cloud._deletedIds : []), ...(Array.isArray(local._deletedIds) ? local._deletedIds : [])]);
      const merged = {...cloud, ...local};
      deleted.forEach(id => { delete merged[id]; });
      merged._deletedIds = [...deleted];
      return JSON.stringify(merged);
    }
    // Programaciones: combina por ID de lote para que cambios en lotes distintos
    // no se borren entre sí cuando dos dispositivos guardan casi al mismo tiempo.
    if (key === "kroki_programaciones_v1" && Array.isArray(cloud) && Array.isArray(local)) {
      const byId = new Map(cloud.map(item => [item.id, item]));
      local.forEach(item => {
        const previous = byId.get(item.id);
        if (!previous || String(item.updatedAt || "") >= String(previous.updatedAt || "")) byId.set(item.id, item);
      });
      return JSON.stringify([...byId.values()]);
    }
    // Las demás áreas están indexadas por ID de lote. Conserva los otros lotes.
    if (cloud && local && typeof cloud === "object" && typeof local === "object" && !Array.isArray(cloud) && !Array.isArray(local)) {
      const merged = {...cloud};
      Object.entries(local).forEach(([lotId, record]) => {
        const old = merged[lotId];
        const oldDate = String(old?.savedAt || old?.updatedAt || "");
        const newDate = String(record?.savedAt || record?.updatedAt || "");
        if (!old || !oldDate || !newDate || newDate >= oldDate) merged[lotId] = record;
      });
      return JSON.stringify(merged);
    }
  } catch (error) { console.warn("No se pudo combinar el dato compartido; se conserva el último valor local.", error); }
  return localRaw;
}

function startProductionSync(user) {
  if (productionUnsubscribe) productionUnsubscribe();
  productionSyncReady = false;
  setProductionSyncStatus("Conectando datos de producción con Firebase…");
  productionUnsubscribe = onSnapshot(collection(db, PRODUCTION_COLLECTION), snapshot => {
    applyingCloudData = true;
    try {
      snapshot.docs.forEach(item => {
        if (PRODUCTION_KEYS.includes(item.id)) {
          const value = item.data()?.value;
          if (typeof value === "string") nativeSetItem.call(localStorage, item.id, value);
        }
      });
    } finally {
      applyingCloudData = false;
    }
    productionSyncReady = true;
    setProductionSyncStatus("Conectado · cambios compartidos en tiempo real", "success");
    // Solo reconstruye una lista cuando cambia el grupo de datos que la alimenta.
    // Los cambios de cantidades de un formato NO deben volver a dibujar el listado
    // de áreas, porque eso cerraba el formato y quitaba el foco del campo mientras se escribía.
    const changedIds = new Set(snapshot.docChanges().map(change => change.doc.id));
    if (changedIds.has("kroki_programaciones_v1")) {
      if (typeof renderLotList === "function" && !$("programacionView").hidden) renderLotList();
      if (typeof renderLotsDashboard === "function" && $("lotsView") && !$("lotsView").hidden) renderLotsDashboard(true);
      if (typeof renderProductionAreaLots === "function" && !$("areasView").hidden) renderProductionAreaLots();
      if (typeof renderOperariosLots === "function" && !$("operariosView").hidden) renderOperariosLots();
    } else if (
      (changedIds.has("kroki_registros_operarios_v1") || changedIds.has("kroki_registros_operarios_drafts_v1")) &&
      typeof renderOperariosLots === "function" && !$("operariosView").hidden
    ) {
      renderOperariosLots();
    }
    if (changedIds.has("kroki_registros_operarios_tpu_v1") && $("operariosTpuView") && !$("operariosTpuView").hidden) renderTpuEntries();
  }, error => {
    productionSyncReady = false;
    console.error("No se pudo escuchar la colección de producción:", error);
    setProductionSyncStatus("Error de sincronización. Revisa las reglas de Firestore para usuarios autenticados.", "error");
  });
}

async function importProductionBackup(file) {
  if (isInventoryOnlyUser()) { alert("Tu usuario no tiene permisos para importar respaldos de producción."); return; }
  if (!file || !auth.currentUser) return;
  let backup;
  try { backup = JSON.parse(await file.text()); }
  catch { alert("El archivo no es un respaldo JSON válido."); return; }
  if (!backup || backup.app !== "KROKICOL Gestor de Producción" || !backup.data || typeof backup.data !== "object") {
    alert("El archivo no corresponde a un respaldo del Gestor de Producción."); return;
  }
  const entries = Object.entries(backup.data).filter(([key, value]) => PRODUCTION_KEYS.includes(key) && typeof value === "string");
  if (!entries.length) { alert("El respaldo no contiene datos de producción reconocidos."); return; }
  const proceed = confirm(`Se encontraron ${entries.length} grupos de datos en el respaldo.\n\nSe importarán únicamente los grupos que todavía no existan en Firebase. Los documentos que ya estén en la nube no se reemplazarán. ¿Continuar?`);
  if (!proceed) return;
  const button = document.getElementById("importProductionBackup");
  if (button) { button.disabled = true; button.textContent = "Importando…"; }
  try {
    let imported = 0, skipped = 0;
    for (const [key, value] of entries) {
      const ref = doc(db, PRODUCTION_COLLECTION, key);
      const result = await runTransaction(db, async transaction => {
        const existing = await transaction.get(ref);
        if (existing.exists()) return false;
        transaction.set(ref, { value, updatedAt: serverTimestamp(), updatedBy: auth.currentUser?.email || "Importación de respaldo", importedAt: serverTimestamp() });
        return true;
      });
      if (result) imported++; else skipped++;
    }
    alert(`Respaldo procesado.\nGrupos importados: ${imported}\nGrupos que ya existían y se conservaron: ${skipped}\n\nEspera a que aparezcan los datos sincronizados antes de continuar.`);
  } catch (error) {
    console.error(error);
    alert("No se pudo importar el respaldo. Revisa la conexión y las reglas de Firestore. No se eliminaron los datos del archivo.");
  } finally {
    if (button) { button.disabled = false; button.textContent = "Importar respaldo del supervisor"; }
    const input = document.getElementById("productionBackupFile");
    if (input) input.value = "";
  }
}

const importProductionButton = document.getElementById("importProductionBackup");
if (importProductionButton) importProductionButton.addEventListener("click", () => document.getElementById("productionBackupFile")?.click());
const productionBackupInput = document.getElementById("productionBackupFile");
if (productionBackupInput) productionBackupInput.addEventListener("change", event => importProductionBackup(event.target.files?.[0]));

onAuthStateChanged(auth, user => {
  if (user && !isAuthorizedUser(user)) {
    console.warn("Inicio de sesión rechazado: UID no autorizado.", user.uid);
    signOut(auth).finally(() => {
      alert("Esta cuenta no está autorizada para utilizar el Gestor KROKI. Contacta al administrador.");
    });
    return;
  }
  if (user && !isInventoryViewer(user) && !isSupplyManagerUser(user)) startProductionSync(user);
  else {
    if (productionUnsubscribe) productionUnsubscribe();
    productionUnsubscribe = null;
    productionSyncReady = false;
    if (productionUnsubscribe) productionUnsubscribe();
    productionUnsubscribe = null;
    setProductionSyncStatus("Inicia sesión para sincronizar la producción.");
  }
  updateSessionIndicators(user);
  applyUserPermissions(user);
  let savedView = "home";
  if (user) {
    try { savedView = sessionStorage.getItem(KROKI_LAST_VIEW_KEY) || history.state?.krokiView || "home"; } catch (_) {}
    if (!history.state?.krokiApp || history.state.krokiView !== savedView) {
      history.replaceState({ krokiApp: true, krokiView: savedView }, "", location.href);
    }
  }
  $("authScreen").hidden = !!user;
  $("homeScreen").hidden = !user;
  $("sectionView").hidden = true;
  $("formatsView").hidden = true;
  $("programacionView").hidden = true;
  $("inventoryView").hidden = true;
  $("materialInventoryView").hidden = true;
  $("supplyInventoryView").hidden = true;
  $("blankFormatsView").hidden = true;
  $("operariosView").hidden = true;
  $("operariosTpuView").hidden = true;
  $("areasView").hidden = true;
  $("lotsView").hidden = true;
  if (user && savedView && savedView !== "home") {
    openSection(savedView, false);
    restoreKrokiPosition();
  } else if (user) {
    showHome();
  }
});



// PROGRAMACIÓN: registros locales en esta primera etapa; no modifica Firestore.
const PROGRAM_KEY="kroki_programaciones_v1";
const FORMAT_OPTIONS=[["capellada","Capellada"],["correas","Correas"],["correasPlastisol","Correas Plastisol"],["planta","Planta"],["pegue","Pegue"],["linea","Línea"],["empaque","Empaque"]];
let currentProgramId=null, draftSelectedFormats=[];
function getPrograms(){try{return JSON.parse(localStorage.getItem(PROGRAM_KEY)||"[]")}catch{return []}}
function savePrograms(x){localStorage.setItem(PROGRAM_KEY,JSON.stringify(x))}
function makeId(){return "lot_"+Date.now()+"_"+Math.random().toString(36).slice(2,8)}
let inlineProgramId=null;
function returnProgramEditorHome(){const slot=$("programEditorHomeSlot");if(slot&&$("programEditorView").parentElement!==slot)slot.appendChild($("programEditorView"));}
function showLotList(){inlineProgramId=null;returnProgramEditorHome();$("programListView").hidden=false;$("programEditorView").hidden=true;renderLotList()}
function renderLotList(){
  const lots=getPrograms().sort((a,b)=>(b.updatedAt||"").localeCompare(a.updatedAt||""));
  const readOnly=isInventoryOnlyUser();
  const editor=$("programEditorView");
  // Si una sincronización vuelve a dibujar el listado, conserva el formulario abierto
  // para que Guardar no cierre ni reinicie la programación que se está editando.
  const keepInlineEditor=!!(inlineProgramId && editor && !editor.hidden &&
    editor.parentElement?.classList.contains("lot-inline-details"));
  $("newProgramButton").hidden=readOnly;
  $("lotList").innerHTML=lots.length?lots.map(x=>`<article class="lot-row ${inlineProgramId===x.id?"lot-row-open":""}" data-lot-row="${escapeHtml(x.id)}">
    <div class="lot-row-main lot-row-toggle" data-toggle-lot="${escapeHtml(x.id)}" tabindex="0" role="button" aria-expanded="${inlineProgramId===x.id}" aria-controls="lot-details-${escapeHtml(x.id)}">
      <div class="lot-name">${escapeHtml(x.reference||"Sin referencia")} - ${escapeHtml(x.lot||"Sin lote")}</div>
      <div class="lot-row-actions">
        <span class="lot-status ${x.status==="finished"?"finished":"in-progress"}">${x.status==="finished"?"Terminado":"En proceso"}</span>
        ${readOnly?"":`<button class="button small-button danger-button" type="button" data-delete-lot="${escapeHtml(x.id)}">Eliminar</button>`}
      </div>
    </div>
    <div class="lot-inline-details" id="lot-details-${escapeHtml(x.id)}" data-lot-details="${escapeHtml(x.id)}" ${inlineProgramId===x.id?"":"hidden"}></div>
  </article>`).join(""):'<div class="empty-lots"><strong>Aún no hay lotes registrados</strong><span>Los lotes aparecerán cuando estén registrados.</span></div>';

  if(keepInlineEditor){
    const target=document.querySelector(`[data-lot-details="${CSS.escape(inlineProgramId)}"]`);
    if(target) target.appendChild(editor);
  }

  document.querySelectorAll("[data-toggle-lot]").forEach(header=>{
    const toggle=()=>{
      const id=header.dataset.toggleLot;
      if(inlineProgramId===id){showLotList();return;}
      inlineProgramId=id;
      renderLotList();
      openProgram(id,true);
    };
    header.addEventListener("click",event=>{
      if(event.target.closest("[data-delete-lot]"))return;
      toggle();
    });
    header.addEventListener("keydown",event=>{
      if(event.key==="Enter"||event.key===" "){
        event.preventDefault();
        toggle();
      }
    });
  });
  document.querySelectorAll("[data-delete-lot]").forEach(b=>b.addEventListener("click",event=>{
    event.stopPropagation();
    deleteFinishedProgram(b.dataset.deleteLot);
  }));
  applyInventoryReadOnlyUI();
}

// PANEL DE LOTES: listado anual ordenado por consecutivo del número de lote.
function getLotTrackingMeta(program) {
  const raw = String(program?.lot || "").trim();
  const digits = raw.replace(/\D/g, "");
  let year = "";
  let month = 0;
  let sequence = 0;
  if (digits.length >= 5) {
    year = `20${digits.slice(0, 2)}`;
    month = Number(digits.slice(2, 4)) || 0;
    sequence = Number(digits.slice(4)) || 0;
  }
  if (!year) {
    const date = String(program?.programDate || program?.startDate || "");
    year = date.match(/^\d{4}/)?.[0] || "Sin año";
    sequence = Number(digits.slice(-3)) || 0;
  }
  return { year, month, sequence, raw };
}
function getTrackedLots() {
  return getPrograms().map(program => ({ program, ...getLotTrackingMeta(program) }));
}
function renderLotsDashboard(preserveYear = true) {
  const select = $("lotsYearFilter");
  if (!select) return;
  const previous = preserveYear ? select.value : "";
  const rows = getTrackedLots();
  const years = [...new Set(rows.map(row => row.year).filter(year => year !== "Sin año"))].sort((a,b) => Number(b)-Number(a));
  const preferred = years[0] || String(new Date().getFullYear());
  select.innerHTML = `<option value="all">Todos los años</option>${years.map(year => `<option value="${escapeHtml(year)}">${escapeHtml(year)}</option>`).join("")}`;
  select.value = previous === "all" || years.includes(previous) ? previous : preferred;
  const selectedYear = select.value;
  const filtered = rows.filter(row => selectedYear === "all" || row.year === selectedYear)
    .sort((a,b) => a.sequence-b.sequence || a.month-b.month || String(a.program.lot).localeCompare(String(b.program.lot), "es", {numeric:true}));
  $("lotsAnnualCount").textContent = String(filtered.length);
  $("lotsAnnualLabel").textContent = selectedYear === "all" ? "Lotes programados en todos los años" : `Lotes programados en ${selectedYear}`;
  const body = $("lotsTableBody");
  body.innerHTML = filtered.length ? filtered.map((row,index) => {
    const p = row.program;
    const date = p.programDate || p.startDate || "—";
    const status = p.status === "finished" ? "Terminado" : "En proceso";
    return `<tr><td>${row.sequence || index+1}</td><td><strong>${escapeHtml(p.lot || "—")}</strong></td><td>${escapeHtml(p.reference || "Sin referencia")}</td><td>${escapeHtml(date)}</td><td><div class="lot-status-actions"><span class="lot-status ${p.status === "finished" ? "finished" : "in-progress"}">${status}</span>${p.status === "finished" ? `<button class="button small-button secondary" type="button" data-reopen-lot="${escapeHtml(p.id)}">Reabrir lote</button>` : ""}</div></td></tr>`;
  }).join("") : '<tr><td colspan="5" class="lots-empty-cell">No hay lotes programados para este año.</td></tr>';
  body.querySelectorAll("[data-reopen-lot]").forEach(button => button.addEventListener("click", () => {
    const id = button.dataset.reopenLot;
    if (!canOperateProduction()) { alert("Tu usuario no tiene permisos para reabrir lotes."); return; }
    const program = getPrograms().find(item => item.id === id);
    if (!program || program.status !== "finished") return;
    const label = `${program.reference || "Sin referencia"} - ${program.lot || "Sin lote"}`;
    if (!confirm(`¿Deseas reabrir el lote ${label} y devolverlo al estado EN PROCESO? Podrás continuar editándolo y sus registros actuales se conservarán.`)) return;
    const programs = getPrograms();
    const index = programs.findIndex(item => item.id === id);
    if (index < 0) return;
    const updated = { ...programs[index], status: "in-progress" };
    delete updated.finishedAt;
    programs[index] = updated;
    savePrograms(programs);
    renderLotsDashboard();
    if (typeof renderLotList === "function") renderLotList();
    if (typeof renderProductionAreaLots === "function") renderProductionAreaLots();
  }));
}
function downloadLotsListExcel() {
  if (!window.XLSX) { alert("No está disponible la herramienta para generar Excel."); return; }
  const selectedYear = $("lotsYearFilter").value;
  const rows = getTrackedLots().filter(row => selectedYear === "all" || row.year === selectedYear)
    .sort((a,b) => a.sequence-b.sequence || a.month-b.month || String(a.program.lot).localeCompare(String(b.program.lot), "es", {numeric:true}));
  const yearLabel = selectedYear === "all" ? "Todos los años" : selectedYear;
  const data = [["CONTROL DE LOTES PROGRAMADOS"],["Año",yearLabel],["Total de lotes",rows.length],[],["CONSECUTIVO","NÚMERO DE LOTE","REFERENCIA","FECHA DE PROGRAMACIÓN","FECHA DE INICIO","FECHA DE FINALIZACIÓN","ESTADO"]];
  rows.forEach((row,index) => data.push([row.sequence || index+1,row.program.lot || "",row.program.reference || "",row.program.programDate || "",row.program.startDate || "",row.program.endDate || "",row.program.status === "finished" ? "Terminado" : "En proceso"]));
  const ws = XLSX.utils.aoa_to_sheet(data);
  ws["!cols"] = [{wch:14},{wch:18},{wch:24},{wch:22},{wch:18},{wch:22},{wch:16}];
  ws["!merges"] = [{s:{r:0,c:0},e:{r:0,c:6}}];
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb,ws,"Lotes");
  const fileYear = selectedYear === "all" ? "Todos_los_anos" : selectedYear;
  XLSX.writeFile(wb,`Listado_de_lotes_${fileYear}.xlsx`);
}

async function deleteFinishedProgram(id){
  if (!canOperateProduction()) { alert("Tu usuario no tiene permisos para eliminar lotes."); return; }
  const program=getPrograms().find(x=>x.id===id);
  if(!program)return;
  const label=`${program.reference||"Sin referencia"} - ${program.lot||"Sin lote"}`;
  if(!confirm(`¿Eliminar definitivamente el lote ${label}?\n\nSe borrarán su programación, los registros de producción de todos sus formatos y los registros de operarios asociados. Esta acción no se puede deshacer.`))return;
  const button=document.querySelector(`[data-delete-lot="${CSS.escape(id)}"]`);
  if(button){button.disabled=true;button.textContent="Eliminando…";}
  try {
    if(!auth.currentUser) throw new Error("Debes iniciar sesión para eliminar un lote compartido.");
    await deleteLotFromCloud(id);
    applyingCloudData=true;
    try {
      const remaining=getPrograms().filter(x=>x.id!==id);
      nativeSetItem.call(localStorage,PROGRAM_KEY,JSON.stringify(remaining));
      const dataKeys=["kroki_produccion_capellada_v1","kroki_produccion_correas_v1","kroki_produccion_planta_v1","kroki_produccion_pegue_v1","kroki_produccion_linea_v1","kroki_registros_operarios_v1","kroki_registros_operarios_drafts_v1"];
      dataKeys.forEach(key=>{try{const data=JSON.parse(localStorage.getItem(key)||"{}");if(data&&typeof data==="object"&&!Array.isArray(data)&&Object.prototype.hasOwnProperty.call(data,id)){delete data[id];nativeSetItem.call(localStorage,key,JSON.stringify(data));}}catch(error){console.warn(`No se pudo limpiar ${key}`,error)}});
    } finally { applyingCloudData=false; }
    if(currentProgramId===id)currentProgramId=null;
    if(typeof activeOperariosProgramId!=="undefined"&&activeOperariosProgramId===id){activeOperariosProgramId=null;if($("operariosDetail"))$("operariosDetail").hidden=true;}
    if(typeof expandedProductionLotId!=="undefined"&&expandedProductionLotId===id)expandedProductionLotId=null;
    renderLotList();
    if(typeof renderProductionAreaLots==="function")renderProductionAreaLots();
    if(typeof renderOperariosLots==="function")renderOperariosLots();
    setProductionSyncStatus("Lote eliminado y sincronizado en todos los dispositivos", "success");
  } catch(error) {
    console.error("No se pudo eliminar el lote en Firebase:",error);
    alert(`No se pudo eliminar el lote en Firebase. ${error?.code||error?.message||"Verifica la conexión e inténtalo de nuevo."}`);
    if(button){button.disabled=false;button.textContent="Eliminar";}
  }
}
function openProgram(id=null,inline=false){
  currentProgramId=id;
  const old=id?getPrograms().find(x=>x.id===id):null;
  if(id&&!old)return;
  if(inline){
    const target=document.querySelector(`[data-lot-details="${CSS.escape(id)}"]`);
    if(!target)return;
    target.hidden=false;target.appendChild($("programEditorView"));
    $("programListView").hidden=false;
    inlineProgramId=id;
  }else{
    returnProgramEditorHome();
    $("programListView").hidden=true;
  }
  $("programEditorView").hidden=false;
  $("editorMessage").textContent="";
  $("editorMessage").classList.remove("saved-notice");
  $("editorTitle").textContent=old?`${old.reference} - ${old.lot}`:"Nueva programación";
  const locked=isInventoryOnlyUser(); // Inventarios consulta los lotes sin poder modificarlos.
  $("editorMessage").textContent=locked?"Lote terminado: consulta de solo lectura.":"";
  const now=new Date(),today=`${now.getFullYear()}-${String(now.getMonth()+1).padStart(2,"0")}-${String(now.getDate()).padStart(2,"0")}`;
  const data=old||{reference:"",lot:"",startDate:"",endDate:"",sizes:"",programDate:today,colors:Array.from({length:4},(_,i)=>({name:`COLOR ${i+1}`})),formats:[],capellada:Array(4).fill(""),correas:Array(4).fill(""),capelladaColors:null,correasColors:null,correasPlastisol:Array(4).fill(""),correasPlastisolColors:null};
  ["pReference","pLot","pStartDate","pEndDate","pSizes","pProgramDate","pMixSLabel","pMixLLabel"].forEach(k=>$(k).disabled=!!locked);
  $("saveProgramButton").hidden=!!locked;$("openFormatPicker").disabled=!!locked;
  $("pReference").value=data.reference||"";$("pStartDate").value=data.startDate||"";$("pEndDate").value=data.endDate||"";$("pSizes").value=data.sizes||"";$("pProgramDate").value=data.programDate||today;
  $("pLot").value=data.lot||"";
  $("pMixSLabel").value=data.mixSLabel??"S";$("pMixLLabel").value=data.mixLLabel??"L";
  draftSelectedFormats=[...(data.formats||[])];
  renderColorRows(data.colors||[]);
  renderAreaRows("capellada",data.capelladaColors,data.capellada||[],locked);renderAreaRows("correas",data.correasColors,data.correas||[],locked);renderAreaRows("correasPlastisol",data.correasPlastisolColors,data.correasPlastisol||[],locked);
  document.querySelectorAll("#programEditorView input,#programEditorView textarea").forEach(el=>{if(locked)el.disabled=true});
  $("addColorRow").disabled=!!locked;document.querySelectorAll("[data-remove-color]").forEach(btn=>btn.disabled=!!locked);
  renderSelectedFormatChips();updateReferenceSuggestions();
}
function collectMainColorRows(){
  return [...document.querySelectorAll('#mainColorRows tr')].map((row,i)=>{
    const value=field=>row.querySelector(`[data-color="${i}"][data-field="${field}"]`)?.value||"";
    return {name:value("name"),rfe:value("rfe"),mixS:value("mixS"),mixL:value("mixL"),programming:value("programming"),observations:value("observations")};
  });
}
function addColorRow(){
  const colors=collectMainColorRows();
  const nextIndex=colors.length+1;
  const newName=`COLOR ${nextIndex}`;
  colors.push({name:newName,rfe:"",mixS:"",mixL:"",programming:"",observations:""});
  // Mantiene alineados los colores de las tablas específicas de cada formato.
  ["capellada","correas","correasPlastisol"].forEach(area=>{
    const names=collectAreaColors(area),values=collectAreaValues(area);
    if(names.length){names.push(newName);values.push("");renderAreaRows(area,names,values);}
  });
  renderColorRows(colors);
}
function removeColorRow(index){
  const colors=collectMainColorRows();
  if(!Number.isInteger(index)||index<0||index>=colors.length)return;
  if(colors.length<=1){alert("Debe quedar al menos un color.");return;}
  colors.splice(index,1);
  // Retira la misma posición en las tablas de Capellada, Correas y Correas Plastisol.
  ["capellada","correas","correasPlastisol"].forEach(area=>{
    const names=collectAreaColors(area),values=collectAreaValues(area);
    if(names.length>index){names.splice(index,1);values.splice(index,1);renderAreaRows(area,names,values);}
  });
  renderColorRows(colors);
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
  // Las tablas por formato tienen sus propios colores; no dependen de la tabla general.
  ["capellada","correas","correasPlastisol"].forEach(area=>{
    const card=$(area+"ProgramCard");
    if(card) renderAreaRows(area, collectAreaColors(area), collectAreaValues(area), card.hidden===false);
  });
}
function collectAreaValues(area){return [...document.querySelectorAll(`[data-area="${area}"]`)].map(el=>el.value)}
function collectAreaColors(area){return [...document.querySelectorAll(`[data-area-color-name="${area}"]`)].map(el=>el.value)}
function renderAreaRows(area,savedColors,values=[],locked=false){
  const legacyNames=[...document.querySelectorAll('#mainColorRows [data-field="name"]')].map((el,i)=>el.value||`COLOR ${i+1}`);
  const names=Array.isArray(savedColors)&&savedColors.length?savedColors:legacyNames;
  const vals=Array.isArray(values)?values:[];
  const target=$(area+"Rows"); if(!target)return;
  target.innerHTML=names.map((color,i)=>`<tr><td><input class="area-color-input" data-area-color-name="${area}" data-index="${i}" value="${escapeHtml(color||"")}" aria-label="Color ${i+1}" ${locked?"disabled":""}></td><td><input data-area="${area}" data-index="${i}" class="numeric-right" type="number" min="0" step="1" inputmode="numeric" value="${escapeHtml(vals[i]??"")}" aria-label="Programación ${escapeHtml(color)}" ${locked?"disabled":""}></td><td class="area-remove-cell"><button type="button" class="remove-color" data-remove-area-color="${area}" data-index="${i}" title="Eliminar color" ${locked?"disabled":""}>×</button></td></tr>`).join("");
}
function refreshAreaTables(){["capellada","correas","correasPlastisol"].forEach(area=>{const card=$(area+"ProgramCard");if(card&&!card.hidden)renderAreaRows(area,collectAreaColors(area),collectAreaValues(area));});}
function addAreaColor(area){const names=collectAreaColors(area),values=collectAreaValues(area);names.push(`COLOR ${names.length+1}`);values.push("");renderAreaRows(area,names,values);}
function removeAreaColor(area,index){const names=collectAreaColors(area),values=collectAreaValues(area);if(names.length<=1){alert("Debe quedar al menos un color.");return;}names.splice(index,1);values.splice(index,1);renderAreaRows(area,names,values);}
function renderSelectedFormatChips(){
  $("selectedFormatChips").innerHTML=draftSelectedFormats.length?draftSelectedFormats.map(id=>`<span class="format-chip">${escapeHtml(FORMAT_OPTIONS.find(x=>x[0]===id)?.[1]||id)}</span>`).join(""):'<span class="muted">No has seleccionado formatos.</span>';
  ["capellada","correas","correasPlastisol"].forEach(area=>{const card=$(area+"ProgramCard");if(card)card.hidden=!draftSelectedFormats.includes(area);});
  refreshAreaTables();
}

function openFormatModal(){const chosen=new Set(draftSelectedFormats);$("formatChoiceGrid").innerHTML=FORMAT_OPTIONS.map(([id,name])=>`<label class="format-choice"><input type="checkbox" value="${id}" ${chosen.has(id)?"checked":""}><span>${name}</span></label>`).join("");$("formatModal").hidden=false}
function updateReferenceSuggestions(){const refs=[...new Set(getPrograms().map(x=>x.reference).filter(Boolean))];$("referenceSuggestions").innerHTML=refs.map(x=>`<option value="${escapeHtml(x)}"></option>`).join("")}
function collectProgram(){
  const colors=[...document.querySelectorAll('#mainColorRows tr')].map((row,i)=>{
    const g=f=>row.querySelector(`[data-color="${i}"][data-field="${f}"]`)?.value||"";
    return{name:g("name"),rfe:g("rfe"),mixS:g("mixS").replace(",", "."),mixL:g("mixL").replace(",", "."),programming:g("programming"),observations:g("observations")};
  });
  const area=id=>[...document.querySelectorAll(`[data-area="${id}"]`)].map(el=>el.value||"");
  const previous=currentProgramId?getPrograms().find(x=>x.id===currentProgramId):null;
  return{id:currentProgramId||makeId(),reference:$('pReference').value.trim(),lot:($('pLot').value||'').trim(),startDate:$('pStartDate').value,endDate:$('pEndDate').value,sizes:$('pSizes').value.trim(),programDate:$('pProgramDate').value,mixSLabel:$('pMixSLabel').value.trim()||'S',mixLLabel:$('pMixLLabel').value.trim()||'L',colors,formats:[...draftSelectedFormats],capellada:area("capellada"),correas:area("correas"),correasPlastisol:area("correasPlastisol"),capelladaColors:collectAreaColors("capellada"),correasColors:collectAreaColors("correas"),correasPlastisolColors:collectAreaColors("correasPlastisol"),status:previous?.status||"in-progress",updatedAt:new Date().toISOString()};
}
function validateProgram(d){if(!d.reference||!d.lot){alert("Completa la referencia y el número de lote.");return false}const duplicate=getPrograms().find(x=>x.id!==d.id&&x.lot.trim().toLowerCase()===d.lot.toLowerCase());if(duplicate){alert(`El lote ${d.lot} ya está registrado para ${duplicate.reference}.`);return false}return true}
function persistProgram(d){const all=getPrograms(),i=all.findIndex(x=>x.id===d.id);if(i<0)all.push(d);else all[i]=d;savePrograms(all);ensureOperariosLot(d)}
function saveCurrentProgram(){
  const d=collectProgram();
  if(!validateProgram(d))return;
  persistProgram(d);
  currentProgramId=d.id;
  $("editorTitle").textContent=`${d.reference} - ${d.lot}`;
  const message=$("editorMessage");
  message.textContent="✓ Guardado correctamente";
  message.classList.add("saved-notice");
  // No se llama showLotList ni se vuelve a abrir el formulario:
  // la tarjeta permanece desplegada y los campos conservan su contenido.
  updateReferenceSuggestions();
}
function safeName(x){return String(x||"").replace(/[\\/:*?"<>|]+/g,"_").replace(/\s+/g,"_")}
function formatDownloadName(reference, lot, format){const clean=v=>String(v||"").replace(/[\\/:*?"<>|]+/g,"-").replace(/\s+/g," ").trim();return `${clean(reference)} - ${clean(lot)} - ${clean(format)}.xlsx`;}
["capellada","correas","correasPlastisol"].forEach(area=>{
  const add=$(area+"AddColor"); if(add)add.addEventListener("click",()=>addAreaColor(area));
  const body=$(area+"Rows"); if(body)body.addEventListener("click",e=>{const b=e.target.closest("[data-remove-area-color]");if(b)removeAreaColor(area,Number(b.dataset.index));});
});
$('addColorRow').addEventListener('click',addColorRow);
$('mainColorRows').addEventListener('click',e=>{const btn=e.target.closest('[data-remove-color]');if(btn)removeColorRow(Number(btn.dataset.removeColor))});
$('mainColorRows').addEventListener('input',e=>{const t=e.target;if(t.matches('[data-field="name"]')){const i=t.dataset.color;document.querySelectorAll(`[data-area-color="${i}"]`).forEach(el=>el.textContent=t.value||`COLOR ${Number(i)+1}`)}});
$('newProgramButton').addEventListener('click',()=>openProgram());$('backToLots').addEventListener('click',showLotList);$('programBack').addEventListener('click',showHome);
$('lotsBack').addEventListener('click',showHome);
$('lotsYearFilter').addEventListener('change',()=>renderLotsDashboard(true));
$('downloadLotsExcel').addEventListener('click',downloadLotsListExcel);$('openFormatPicker').addEventListener('click',openFormatModal);$('closeFormatModal').addEventListener('click',()=>$('formatModal').hidden=true);$('cancelFormatSelection').addEventListener('click',()=>$('formatModal').hidden=true);$('confirmFormatSelection').addEventListener('click',()=>{draftSelectedFormats=[...$('formatChoiceGrid').querySelectorAll('input:checked')].map(x=>x.value);$('formatModal').hidden=true;renderSelectedFormatChips()});$('saveProgramButton').addEventListener('click',saveCurrentProgram);
$('pReference').addEventListener('change',()=>{const ref=$('pReference').value.trim().toLowerCase();if(currentProgramId)return;const prev=getPrograms().filter(x=>x.reference.trim().toLowerCase()===ref).sort((a,b)=>(b.updatedAt||"").localeCompare(a.updatedAt||""))[0];if(prev&&confirm(`¿Usar como sugerencia los colores, tallas y formatos de ${prev.reference}?`)){$('pSizes').value=prev.sizes||"";renderColorRows(prev.colors||[]);draftSelectedFormats=[...(prev.formats||[])];renderAreaRows("capellada",prev.capelladaColors,prev.capellada||[]);renderAreaRows("correas",prev.correasColors,prev.correas||[]);renderAreaRows("correasPlastisol",prev.correasPlastisolColors,prev.correasPlastisol||[]);renderSelectedFormatChips()}});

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
  const upload=$("addFormatInput")?.closest(".upload-button");
  if(upload) upload.hidden=!isAdminUser();
  const removed=getRemoved(), custom=getCustom();
  const items=baseFormats.filter(x=>!removed.includes(x[0])).map(x=>({id:x[0],name:x[1],desc:x[2],url:x[3],builtin:true})).concat(custom);
  $("formatCount").textContent=`${items.length} formato${items.length===1?"":"s"} disponible${items.length===1?"":"s"}`;
  $("formatGrid").innerHTML=items.map(item=>`
    <article class="format-item">
      <div class="format-file-icon">▤</div>
      <div class="format-meta"><strong>${escapeHtml(item.name)}</strong><small>${escapeHtml(item.desc||"Plantilla agregada a la biblioteca")}</small></div>
      <div class="format-actions">
        <a href="${item.url}" ${item.builtin?'download':`download="${escapeHtml(item.fileName||"formato.xlsx")}"`}>Descargar</a>
        ${isAdminUser()?`<button class="remove-format" data-remove="${escapeHtml(item.id)}">Retirar</button>`:""}
      </div>
    </article>`).join("") || '<p class="muted">No hay formatos en la biblioteca. Agrega una plantilla para comenzar.</p>';
  document.querySelectorAll("[data-remove]").forEach(btn=>btn.addEventListener("click",()=>{
    if (!isAdminUser()) { alert("Solo el administrador puede retirar Formatos Guía App."); return; }
    const id=btn.dataset.remove;
    if(!confirm("¿Retirar este formato de la biblioteca? Esto no elimina la plantilla original del proyecto ni los archivos ya descargados."))return;
    if(baseFormats.some(x=>x[0]===id)){const r=getRemoved();if(!r.includes(id))r.push(id);localStorage.setItem(libraryKey,JSON.stringify(r));}
    else {localStorage.setItem(customKey,JSON.stringify(getCustom().filter(x=>x.id!==id)));}
    renderFormats();
  }));
  applyInventoryReadOnlyUI();
}
// FORMATO MATERIAL - PLANTA: independiente de lotes e inventarios.
const materialPlantFormatTrigger = $("toggleMaterialPlantFormat");
materialPlantFormatTrigger.addEventListener("click", () => {
  const details = $("materialPlantFormatDetails");
  const expanded = materialPlantFormatTrigger.getAttribute("aria-expanded") === "true";
  materialPlantFormatTrigger.setAttribute("aria-expanded", String(!expanded));
  details.hidden = expanded;
  materialPlantFormatTrigger.classList.toggle("is-expanded", !expanded);
});
let materialPlantBlockSequence = 0;
function createMaterialPlantColorBlock(){
  const id=++materialPlantBlockSequence;
  const host=$("materialPlantColorBlocks");
  const block=document.createElement("section");
  block.className="material-plant-color-card";
  block.dataset.colorBlock=id;
  block.innerHTML=`
    <div class="material-plant-card-heading"><div><span class="material-plant-number">${host.children.length+1}</span><strong>Color</strong></div>
      <button class="text-danger" type="button" data-remove-material-color="${id}" ${host.children.length===0?'hidden':''}>Quitar color</button></div>
    <div class="material-plant-fields">
      <label>Color<input type="text" data-material-color placeholder="Ej. NEGRO" maxlength="40" autocomplete="off"></label>
      <label>Número de referencias<select data-material-ref-count aria-label="Número de referencias">${[1,2,3,4].map(n=>`<option value="${n}" ${n===1?'selected':''}>${n} ${n===1?'referencia':'referencias'}</option>`).join('')}</select></label>
    </div>
    <div class="material-plant-reference-fields" data-material-reference-fields>${materialPlantReferenceInputs(1,[])}</div>`;
  host.appendChild(block);
  refreshMaterialPlantBlockControls();
  renderMaterialPlantPreview();
}
function materialPlantReferenceInputs(count,values){
  return Array.from({length:count},(_,i)=>`<label>Referencia ${i+1}<input type="text" data-material-reference="${i}" value="${escapeHtml(values[i]||'')}" placeholder="Ej. L 1.75" maxlength="40" autocomplete="off"></label>`).join('');
}
function refreshMaterialPlantBlockControls(){
  const blocks=Array.from($("materialPlantColorBlocks").children);
  blocks.forEach((block,index)=>{
    const number=block.querySelector('.material-plant-number');if(number)number.textContent=String(index+1);
    const remove=block.querySelector('[data-remove-material-color]');if(remove)remove.hidden=blocks.length===1;
  });
}
function resetMaterialPlantFormat(){
  $("materialPlantColorBlocks").innerHTML='';materialPlantBlockSequence=0;createMaterialPlantColorBlock();
  renderMaterialPlantPreview();
}
$("materialPlantColorBlocks").addEventListener("change",event=>{
  const select=event.target.closest('[data-material-ref-count]');if(!select)return;
  const block=select.closest('[data-color-block]');
  const values=Array.from(block.querySelectorAll('[data-material-reference]')).map(input=>input.value);
  block.querySelector('[data-material-reference-fields]').innerHTML=materialPlantReferenceInputs(Number(select.value),values);
  renderMaterialPlantPreview();
});
$("materialPlantColorBlocks").addEventListener("click",event=>{
  const remove=event.target.closest('[data-remove-material-color]');if(!remove)return;
  remove.closest('[data-color-block]').remove();refreshMaterialPlantBlockControls();renderMaterialPlantPreview();
});
$("materialPlantColorBlocks").addEventListener("input",event=>{
  if(event.target.matches('[data-material-color],[data-material-reference]'))renderMaterialPlantPreview();
});
$("addMaterialPlantColor").addEventListener("click",createMaterialPlantColorBlock);
function collectMaterialPlantData(){
  const blocks=Array.from($("materialPlantColorBlocks").querySelectorAll('[data-color-block]'));
  if(!blocks.length)throw Error('Agrega al menos un color.');
  return blocks.map((block,index)=>{
    const color=block.querySelector('[data-material-color]').value.trim();
    if(!color)throw Error(`Escribe el color del bloque ${index+1}.`);
    const refs=Array.from(block.querySelectorAll('[data-material-reference]')).map(input=>input.value.trim());
    if(refs.some(value=>!value))throw Error(`Completa todas las referencias del color ${color}.`);
    if(refs.length<1||refs.length>4)throw Error(`El color ${color} debe tener entre 1 y 4 referencias.`);
    return {color,references:refs};
  });
}

function renderMaterialPlantPreview(){
  const preview=$("materialPlantExcelPreview");if(!preview)return;
  const blocks=Array.from($("materialPlantColorBlocks")?.querySelectorAll('[data-color-block]')||[]);
  const groups=blocks.map(block=>({
    color:block.querySelector('[data-material-color]')?.value.trim()||'',
    references:Array.from(block.querySelectorAll('[data-material-reference]')).map(input=>input.value.trim())
  }));
  let rows='';
  groups.forEach(group=>{
    const refs=group.references.length?group.references:[''];
    refs.forEach((reference,index)=>{
      rows+=`<tr>${index===0?`<th class="preview-color-cell" rowspan="${refs.length}">${escapeHtml(group.color||'')}</th>`:''}<td class="preview-reference-cell">${escapeHtml(reference)}</td><td class="preview-quantity-cell" colspan="4"></td></tr>`;
    });
  });
  preview.innerHTML=`
    <table class="material-preview-meta"><tbody><tr><th colspan="2">ULTIMA ACTUALIZACIÓN</th><th colspan="2">FECHA</th></tr><tr><td colspan="2"></td><td colspan="2"></td></tr></tbody></table>
    <table class="material-preview-table"><colgroup><col class="preview-col-color"><col class="preview-col-reference"><col span="4"></colgroup><thead><tr><th class="preview-title" colspan="6">MATERIAL</th></tr><tr><th>COLOR</th><th>REFERENCIA</th><th colspan="4">CANTIDAD</th></tr></thead><tbody>${rows}</tbody></table>`;
}

function materialPlantCell(ws,address,value,style){ws[address]={t:'s',v:value??'',s:style};}
function buildMaterialPlantWorkbook(groups){
  if(!window.XLSX)throw Error('No está disponible la herramienta Excel.');
  const wb=XLSX.utils.book_new();
  const ws={};
  const black='000000',white='FFFFFF',cream='FFF0C9';
  const border=(weight='medium')=>({top:{style:weight,color:{rgb:black}},bottom:{style:weight,color:{rgb:black}},left:{style:weight,color:{rgb:black}},right:{style:weight,color:{rgb:black}}});
  const baseFont={name:'Arial',sz:11,color:{rgb:black}};
  const centered={horizontal:'center',vertical:'center',wrapText:true};
  const titleStyle={font:{...baseFont,sz:16,bold:true},fill:{patternType:'solid',fgColor:{rgb:cream}},alignment:centered,border:border('medium')};
  const headerStyle={font:{...baseFont,bold:true},alignment:centered,border:border('medium'),fill:{patternType:'solid',fgColor:{rgb:white}}};
  const labelStyle={font:{...baseFont,bold:true},alignment:centered,border:border('medium')};
  const colorStyle={font:{...baseFont,bold:true},alignment:centered,border:border('medium')};
  const refStyle={font:{...baseFont,bold:true},alignment:centered,border:border('medium')};
  const quantityStyle={font:baseFont,alignment:centered,border:border('medium')};
  // Encabezado superior y título.
  materialPlantCell(ws,'A1','ULTIMA ACTUALIZACIÓN',labelStyle);
  materialPlantCell(ws,'B1','',labelStyle);
  materialPlantCell(ws,'C1','FECHA',labelStyle);
  materialPlantCell(ws,'D1','',labelStyle);
  for(let c=0;c<6;c++)materialPlantCell(ws,`${XLSX.utils.encode_col(c)}3`,'',titleStyle);
  materialPlantCell(ws,'A3','MATERIAL',titleStyle);
  ['A4','B4','C4','D4','E4','F4'].forEach(cell=>materialPlantCell(ws,cell,'',headerStyle));
  materialPlantCell(ws,'A4','COLOR',headerStyle);materialPlantCell(ws,'B4','REFERENCIA',headerStyle);materialPlantCell(ws,'C4','CANTIDAD',headerStyle);
  const merges=[{s:{r:0,c:0},e:{r:0,c:1}},{s:{r:0,c:2},e:{r:0,c:3}},{s:{r:2,c:0},e:{r:2,c:5}},{s:{r:3,c:2},e:{r:3,c:5}}];
  let row=4;
  groups.forEach(group=>{
    const start=row;
    group.references.forEach(reference=>{
      const r=row+1;
      materialPlantCell(ws,`A${r}`,'',colorStyle);
      materialPlantCell(ws,`B${r}`,reference,refStyle);
      for(let c=2;c<=5;c++)materialPlantCell(ws,`${XLSX.utils.encode_col(c)}${r}`,'',quantityStyle);
      merges.push({s:{r:row,c:2},e:{r:row,c:5}});
      row++;
    });
    // La celda COLOR se combina exactamente sobre las filas de las referencias seleccionadas.
    if(group.references.length>1)merges.push({s:{r:start,c:0},e:{r:row-1,c:0}});
    materialPlantCell(ws,`A${start+1}`,group.color,colorStyle);
  });
  ws['!merges']=merges;
  ws['!ref']=`A1:F${row}`;
  ws['!cols']=[{wch:18},{wch:18},{wch:15},{wch:15},{wch:15},{wch:15}];
  ws['!rows']=[{hpt:25},{hpt:10},{hpt:36},{hpt:25},...Array.from({length:row-4},()=>({hpt:31}))];
  ws['!pageSetup']={orientation:'portrait',paperSize:9,fitToWidth:1,fitToHeight:0};
  ws['!margins']={left:0.3,right:0.3,top:0.45,bottom:0.45,header:0.2,footer:0.2};
  ws['!printOptions']={horizontalCentered:true};
  XLSX.utils.book_append_sheet(wb,ws,'MATERIAL - PLANTA');
  return wb;
}
$("downloadMaterialPlantExcel").addEventListener("click",()=>{
  const button=$("downloadMaterialPlantExcel"),original=button.textContent;
  try{
    const groups=collectMaterialPlantData();button.disabled=true;button.textContent='Preparando Excel…';
    const wb=buildMaterialPlantWorkbook(groups);
    writeProductionExcel(wb,`Formato Material - Planta - ${new Date().toISOString().slice(0,10)}.xlsx`,{cellStyles:true});
  }catch(error){alert(error.message||'No se pudo generar el formato Material - Planta.');}
  finally{button.disabled=false;button.textContent=original;}
}
);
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

  // Diseño de salida exclusivo para CAPELLADA: conserva datos y estructura de la plantilla.
  if(isCapellada){
    const rgb=v=>({rgb:v});
    const border=(color="D7E0EA",weight="thin")=>({
      top:{style:"thin",color:rgb(color)},
      bottom:{style:weight,color:rgb(color)},
      left:{style:"thin",color:rgb(color)},
      right:{style:"thin",color:rgb(color)}
    });
    const paint=(range,style)=>{
      const m=range.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
      const c1=XLSX.utils.decode_col(m[1]),r1=Number(m[2]),c2=XLSX.utils.decode_col(m[3]),r2=Number(m[4]);
      for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++){
        const ref=`${XLSX.utils.encode_col(c)}${r}`;
        ws[ref]={...(ws[ref]||{t:"s",v:""}),s:style};
      }
    };
    const navy={patternType:"solid",fgColor:rgb("17365D")};
    const blue={patternType:"solid",fgColor:rgb("244A70")};
    const pale={patternType:"solid",fgColor:rgb("EAF1F8")};
    const soft={patternType:"solid",fgColor:rgb("F5F8FC")};
    const total={patternType:"solid",fgColor:rgb("DCE6F1")};
    paint("A1:P1",{fill:navy,font:{name:"Aptos",sz:16,bold:true,color:rgb("FFFFFF")},alignment:{horizontal:"left",vertical:"center"},border:border("17365D","medium")});
    paint("A2:P2",{fill:soft,font:{name:"Aptos",sz:10,bold:true,color:rgb("243B53")},alignment:{horizontal:"left",vertical:"center",wrapText:true},border:border()});
    paint("A3:P4",{fill:blue,font:{name:"Aptos",sz:10,bold:true,color:rgb("FFFFFF")},alignment:{horizontal:"center",vertical:"center",wrapText:true},border:border("FFFFFF","medium")});
    for(const r of [5,7,9,11,13]){
      paint(`A${r}:P${r}`,{fill:pale,font:{name:"Aptos",sz:10,color:rgb("243B53")},alignment:{horizontal:"center",vertical:"center"},border:border("C8D5E3")});
      paint(`A${r}:B${r}`,{fill:{patternType:"solid",fgColor:rgb("DCE8F4")},font:{name:"Aptos",sz:10,bold:true,color:rgb("17365D")},alignment:{horizontal:"left",vertical:"center"},border:border("B8C9DA")});
      paint(`O${r}:P${r}`,{fill:soft,font:{name:"Aptos",sz:9,italic:true,color:rgb("64748B")},alignment:{horizontal:"center",vertical:"center"},border:border()});
    }
    for(const r of [6,8,10,12,14]){
      paint(`A${r}:P${r}`,{fill:{patternType:"solid",fgColor:rgb("FFFFFF")},font:{name:"Aptos",sz:10,color:rgb("243B53")},alignment:{horizontal:"center",vertical:"center"},border:border("D7E0EA","medium")});
      paint(`B${r}:B${r}`,{fill:soft,font:{name:"Aptos",sz:10,bold:true,color:rgb("334E68")},alignment:{horizontal:"left",vertical:"center"},border:border("C8D5E3","medium")});
    }
    paint("A15:P15",{fill:total,font:{name:"Aptos",sz:10,bold:true,color:rgb("17365D")},alignment:{horizontal:"center",vertical:"center"},border:border("8FA9C4","medium")});
    paint("A15:B15",{fill:total,font:{name:"Aptos",sz:10,bold:true,color:rgb("17365D")},alignment:{horizontal:"left",vertical:"center"},border:border("8FA9C4","medium")});
    ws["!cols"]=[{wch:18},{wch:20},...Array.from({length:14},()=>({wch:12}))];
    ws["!rows"]=Array.from({length:15},(_,i)=>({hpt:i===0?32:i===1?27:i===2||i===3?22:i===14?28:26}));
    ws["!pageSetup"]={orientation:"landscape",paperSize:9,fitToWidth:1,fitToHeight:1};
    ws["!margins"]={left:0.25,right:0.25,top:0.45,bottom:0.45,header:0.2,footer:0.2};
    ws["!printOptions"]={horizontalCentered:true};
  }
  return wb;
}
async function downloadBlankAreaExcel(d,area){const wb=await buildBlankAreaWorkbook(d,area);const meta=BLANK_FORMATS.find(x=>x[0]===area);const formatName=meta[1].replace(/^\d+\.\s*/,"");writeProductionExcel(wb,formatDownloadName(d.reference,d.lot,formatName),{cellStyles:true});}
$("blankFormatsBack").addEventListener("click",showHome);
resetMaterialPlantFormat();

// ÁREAS DE PRODUCCIÓN: primera etapa de navegación por lote y despliegue de formatos.
const AREA_FORMAT_NAMES = Object.fromEntries(FORMAT_OPTIONS);
let expandedProductionLotId = null;
function renderProductionAreaLots(){
  const host=$("areasLotList");
  if(!host)return;
  const lots=getPrograms().sort((a,b)=>(b.updatedAt||"").localeCompare(a.updatedAt||""));
  if(!lots.length){
    host.innerHTML='<div class="empty-lots"><strong>Aún no hay lotes registrados</strong><span>Primero crea y guarda un lote en Programación.</span></div>';
    return;
  }
  host.innerHTML=lots.map(p=>{
    const formats=Array.isArray(p.formats)?p.formats:[];
    const expanded=expandedProductionLotId===p.id;
    const sizes=programSizes(p);
    const colors=(p.colors||[]).length;
    return `<article class="production-lot-card ${expanded?'is-expanded':''}">
      <button class="production-lot-trigger" type="button" data-production-lot="${escapeHtml(p.id)}" aria-expanded="${expanded}">
        <span class="production-lot-main"><strong>${escapeHtml(p.reference||'Sin referencia')} - ${escapeHtml(p.lot||'Sin lote')}</strong><small>${escapeHtml(sizes.join(', ')||'Sin tallas')} · ${colors} color(es) · ${formats.length} formato(s)</small></span>
        <span class="production-lot-action">${expanded?'Cerrar ↑':'Ver áreas →'}</span>
      </button>
      ${expanded?renderProductionAreaFormatList(p):''}
    </article>`;
  }).join('');
  host.querySelectorAll('[data-production-lot]').forEach(button=>button.addEventListener('click',()=>{
    const id=button.dataset.productionLot;
    expandedProductionLotId=expandedProductionLotId===id?null:id;
    renderProductionAreaLots();
  }));
  if(expandedProductionLotId){const active=getPrograms().find(x=>x.id===expandedProductionLotId);if(active)attachProductionFormatHandlers(active);}
}
function productionAreaFormats(program){
  const selected=Array.isArray(program.formats)?program.formats:[],hasPegue=selected.includes('pegue'),hasLinea=selected.includes('linea');
  return selected.flatMap(id=>id==='empaque'?(hasPegue&&hasLinea?['empaque_pegue','empaque_linea']:hasPegue?['empaque_pegue']:hasLinea?['empaque_linea']:['empaque']):[id]);
}
function renderProductionAreaFormatList(program){
  const formats=productionAreaFormats(program);
  if(!formats.length)return '<div class="production-area-empty">Este lote no tiene formatos seleccionados en Programación.</div>';
  return `<div class="production-area-formats"><div class="production-area-formats-heading"><strong>Formatos programados</strong><span>Orden de Programación</span></div>${formats.map((id,index)=>{const names={empaque_pegue:'Empaque de Pegue',empaque_linea:'Empaque de Línea'};const name=names[id]||AREA_FORMAT_NAMES[id]||id,configured=['capellada','correas','correasPlastisol','planta','pegue','linea','empaque_pegue','empaque_linea'].includes(id);return `<div class="production-area-format-row ${configured?'is-clickable':''}" ${configured?`role="button" tabindex="0" data-production-format="${id}" data-program-id="${escapeHtml(program.id)}"`:''}><span class="production-area-format-number">${index+1}</span><span class="production-area-format-name">${escapeHtml(name)}</span><span class="production-area-format-status">${configured?'Abrir formato →':'Pendiente de configurar'}</span></div>${configured?`<section class="production-format-detail" id="productionFormatDetail-${escapeHtml(program.id)}-${id}" hidden></section>`:''}`}).join('')}<div class="production-area-bulk-actions"><button class="button primary" type="button" data-download-all-formats="${escapeHtml(program.id)}">↓ Descargar todo (.xlsx)</button>${program.status==="finished"?'<span class="lot-status finished">Lote terminado</span>':`<button class="button secondary" type="button" data-finish-production-lot="${escapeHtml(program.id)}">Terminar lote</button>`}<span>Un solo Excel con todos los formatos seleccionados del lote</span></div></div>`;
}
function attachProductionFormatHandlers(program){
  productionAreaFormats(program).forEach(format=>{
    const card=$('areasLotList')?.querySelector(`[data-program-id="${CSS.escape(program.id)}"][data-production-format="${format}"]`);if(!card)return;
    const toggle=()=>{const detail=$(`productionFormatDetail-${program.id}-${format}`),opening=detail.hidden;detail.hidden=!opening;card.classList.toggle('is-active',opening);if(opening&&!detail.dataset.ready){if(format==='capellada')renderCapelladaEditor(program,detail);else if(format==='correas')renderCorreasEditor(program,detail);else if(format==='correasPlastisol')renderCorreasPlastisolEditor(program,detail);else if(format==='planta')renderPlantaEditor(program,detail);else if(format==='pegue'||format==='linea')renderPegueLineaEditor(program,detail,format);else if(format==='empaque_pegue')renderEmpaqueEditor(program,detail,'pegue');else if(format==='empaque_linea')renderEmpaqueEditor(program,detail,'linea');else detail.innerHTML='<p class="capellada-warning">Selecciona Pegue o Línea en Programación para definir el origen de Empaque.</p>';detail.dataset.ready=format}};
    card.addEventListener('click',toggle);card.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();toggle()}});
  });
  const bulkButton=$('areasLotList')?.querySelector(`[data-download-all-formats="${CSS.escape(program.id)}"]`);
  if(bulkButton)bulkButton.addEventListener('click',()=>downloadAllProductionFormats(program,bulkButton));
  const finishButton=$('areasLotList')?.querySelector(`[data-finish-production-lot="${CSS.escape(program.id)}"]`);
  if(finishButton)finishButton.addEventListener('click',()=>{
    if(!canOperateProduction()){alert("Tu usuario no tiene permisos para terminar lotes.");return;}
    const label=`${program.reference||"Sin referencia"} - ${program.lot||"Sin lote"}`;
    if(!confirm(`¿Confirmas que deseas terminar el lote ${label}?`))return;
    const programs=getPrograms();
    const index=programs.findIndex(item=>item.id===program.id);
    if(index<0)return;
    programs[index]={...programs[index],status:"finished",finishedAt:new Date().toISOString()};
    savePrograms(programs);
    renderProductionAreaLots();
    renderLotList();
    if(typeof renderLotsDashboard==="function")renderLotsDashboard();
  });
}
$("areasBack").addEventListener("click",showHome);

// Guarda cada cambio de los formularios de producción en el almacenamiento local del dispositivo.
// Así no dependemos de que la persona recuerde pulsar "Guardar registro".
function bindProductionAutosave(host, save, badgeId){
  let saveTimer = null;
  const persist=(event, immediate=false)=>{
    if(event?.target?.matches?.('.cap-size-select')) return; // Este selector ya guarda y reconstruye el formato por su cuenta.
    const badge=document.getElementById(badgeId);
    if(badge) badge.textContent='Guardando…';
    if(saveTimer) clearTimeout(saveTimer);
    const runSave=()=>{
      saveTimer=null;
      try{
        save();
        if(badge) badge.textContent='Guardado automáticamente';
      }catch(error){
        console.error('No se pudo guardar automáticamente el registro:',error);
        if(badge) badge.textContent='Error al guardar';
      }
    };
    // Espera a que la persona termine de escribir el número completo.
    // El evento change guarda inmediatamente al salir del campo.
    if(immediate) runSave();
    else saveTimer=setTimeout(runSave,700);
  };
  host.addEventListener('input',event=>persist(event,false));
  host.addEventListener('change',event=>persist(event,true));
}

// CAPELLADA: captura local por lote, visor y descarga individual desde la plantilla oficial.
const CAPELLADA_KEY="kroki_produccion_capellada_v1";
function getCapelladaData(){try{return JSON.parse(localStorage.getItem(CAPELLADA_KEY)||"{}")}catch{return {}}}
function saveCapelladaData(data){localStorage.setItem(CAPELLADA_KEY,JSON.stringify(data))}
function capelladaDefaults(program){
  const saved=getCapelladaData()[program.id]||{};
  // Capellada consolida tallas repetidas conservando el orden en que fueron programadas.
  const baseSizes=[...new Set(programSizes(program).map(String))].slice(0,6);
  const oldOrder=Array.isArray(saved.sizeOrder)?saved.sizeOrder.map(String):[];
  const sizeOrder=oldOrder.length
    ? [...new Set(oldOrder.filter(x=>baseSizes.includes(x)))].slice(0,6)
    : [...baseSizes];
  baseSizes.forEach(x=>{if(!sizeOrder.includes(x))sizeOrder.push(x)});
  const colors=(Array.isArray(program.capelladaColors)&&program.capelladaColors.length?program.capelladaColors:(program.colors||[]).map(c=>c.name)).slice(0,5).map(name=>typeof name==="string"?{name}:name);
  // Si había columnas duplicadas guardadas, suma sus cantidades en la talla consolidada.
  const totals=colors.map((_,i)=>sizeOrder.map(size=>{
    if(!oldOrder.length)return saved.totals?.[i]?.[sizeOrder.indexOf(size)]??"";
    const values=oldOrder.map((oldSize,j)=>oldSize===size?saved.totals?.[i]?.[j]:"").filter(v=>v!==""&&v!==null&&v!==undefined);
    if(!values.length)return "";
    return values.reduce((sum,v)=>sum+(Number(v)||0),0);
  }));
  return {startDate:saved.startDate??program.startDate??"",startShift:saved.startShift??"",endDate:saved.endDate??program.endDate??"",endShift:saved.endShift??"",sizeOrder,totals,bottom:saved.bottom||Array.from({length:3},(_,i)=>({masterColor:`MASTER COLOR ${i+1}`,kind:"Copa",copaTapa:"",transparentName:"TRANSPARENTE",bultos:""})),savedAt:saved.savedAt||null};
}
function renderCapelladaEditor(program,host){
  const colors=(Array.isArray(program.capelladaColors)&&program.capelladaColors.length?program.capelladaColors:(program.colors||[]).map(c=>c.name)).slice(0,5).map(name=>typeof name==="string"?{name}:name),state=capelladaDefaults(program),sizes=state.sizeOrder;
  const overflow=colors.length>5||new Set(programSizes(program).map(String)).size>6;
  host.innerHTML=`<div class="capellada-editor">
    <div class="capellada-editor-heading"><div><p class="eyebrow">FORMATO DE PRODUCCIÓN</p><h3>TPU CAPELLADA</h3><p class="muted">${escapeHtml(program.reference)} · Lote ${escapeHtml(program.lot)}</p></div><span class="capellada-save-state" id="capelladaSaveState-${escapeHtml(program.id)}">${state.savedAt?'Guardado':'Sin guardar'}</span></div>
    ${overflow?'<p class="capellada-warning">La plantilla guía admite hasta 5 colores y 6 tallas. Se mostrarán los primeros espacios disponibles.</p>':''}
    <div class="capellada-meta-grid"><label>Fecha de inicio<input type="date" id="cap-start-date" value="${escapeHtml(state.startDate)}"></label><label>Turno de inicio<input id="cap-start-shift" type="text" placeholder="Ej. Mañana" value="${escapeHtml(state.startShift)}"></label><label>Fecha de finalización<input type="date" id="cap-end-date" value="${escapeHtml(state.endDate)}"></label><label>Turno de finalización<input id="cap-end-shift" type="text" placeholder="Ej. Tarde" value="${escapeHtml(state.endShift)}"></label></div>
    <div class="capellada-table-title"><div><strong>Registro por color y talla</strong><span>La programación se carga automáticamente; los totales por talla se escriben manualmente. Puedes cambiar el orden de las tallas desde sus encabezados.</span></div></div>
    <div class="table-scroll capellada-table-scroll"><table class="capellada-entry-table"><thead><tr><th>COLOR</th><th>CONCEPTO</th>${sizes.map((z,j)=>`<th><select class="cap-size-select" data-cap-size-index="${j}" aria-label="Cambiar talla ${escapeHtml(z)}">${[...new Set(programSizes(program).map(String))].slice(0,6).map(opt=>`<option value="${escapeHtml(opt)}" ${String(opt)===String(z)?'selected':''}>${escapeHtml(opt)}</option>`).join('')}</select></th>`).join('')}<th>TOTAL</th></tr></thead><tbody>${colors.map((color,i)=>`<tr class="cap-program-row"><th rowspan="2">${escapeHtml(color.name||`COLOR ${i+1}`)}</th><th>PROGRAMACIÓN</th>${sizes.map(()=>`<td class="cap-program-value">${escapeHtml(program.capellada?.[i]??color.programming??'')}</td>`).join('')}<td class="cap-na">N/A</td></tr><tr class="cap-total-row"><th>TOTAL</th>${sizes.map((z,j)=>`<td><input type="number" min="0" step="1" inputmode="numeric" data-cap-total-color="${i}" data-cap-total-size="${j}" aria-label="Total ${escapeHtml(color.name||`color ${i+1}`)} talla ${escapeHtml(z)}" value="${escapeHtml(state.totals[i]?.[j]??'')}"></td>`).join('')}<td class="cap-color-total" data-cap-color-total="${i}">0</td></tr>`).join('')}</tbody><tfoot><tr><th colspan="2">TOTAL POR TALLAS</th>${sizes.map((z,j)=>`<td data-cap-size-total="${j}">0</td>`).join('')}<td data-cap-grand-total>0</td></tr></tfoot></table></div>
    <div class="capellada-bottom-title"><strong>CONTROL DE MASTER COLOR, COPA/TAPA Y BULTOS</strong><span>Agrega los master color que necesites.</span></div>
    <div class="capellada-bottom-grid">${state.bottom.map((item,i)=>`<section class="capellada-bottom-card"><div class="cap-master-card-heading"><strong>Master color ${i+1}</strong>${i>=3?`<button type="button" class="button small secondary" data-cap-remove-master="${i}">Quitar</button>`:''}</div><label>Nombre del master color<input type="text" data-cap-bottom="${i}" data-field="masterColor" value="${escapeHtml(item.masterColor||'')}" placeholder="Nombre del master color"></label><label>Tipo<select data-cap-bottom="${i}" data-field="kind"><option value="Copa" ${item.kind==='Copa'?'selected':''}>Copa</option><option value="Tapa" ${item.kind==='Tapa'?'selected':''}>Tapa</option></select></label><label>Cantidad de Copa/Tapa<input type="number" min="0" step="1" data-cap-bottom="${i}" data-field="copaTapa" value="${escapeHtml(item.copaTapa??'')}"></label><label>Nombre de transparente<input type="text" data-cap-bottom="${i}" data-field="transparentName" value="${escapeHtml(item.transparentName??'TRANSPARENTE')}"></label><label>Cantidad de bultos transparentes<input type="number" min="0" step="1" data-cap-bottom="${i}" data-field="bultos" value="${escapeHtml(item.bultos??'')}"></label></section>`).join('')}</div>
    <button class="button secondary cap-add-master" type="button" id="addCapMaster-${escapeHtml(program.id)}">+ Agregar master color</button>
    <div class="capellada-actions"><button class="button primary" type="button" id="saveCapellada-${escapeHtml(program.id)}">Guardar registro</button><button class="button secondary" type="button" id="previewCapellada-${escapeHtml(program.id)}">Ver Excel</button><button class="button secondary" type="button" id="downloadCapellada-${escapeHtml(program.id)}">↓ Descargar Capellada (.xlsx)</button></div>
    <div class="capellada-preview" id="capelladaPreview-${escapeHtml(program.id)}" hidden><div class="capellada-preview-heading"><strong>Visor del formato Excel</strong><span>Vista previa del registro actual</span></div><div class="preview-sheet-wrap" id="capelladaPreviewContent-${escapeHtml(program.id)}"></div></div>
  </div>`;
  const updateTotals=()=>{const totals=colors.map((_,i)=>sizes.map((_,j)=>Number(host.querySelector(`[data-cap-total-color="${i}"][data-cap-total-size="${j}"]`)?.value)||0));totals.forEach((row,i)=>{const cell=host.querySelector(`[data-cap-color-total="${i}"]`);if(cell)cell.textContent=row.reduce((a,b)=>a+b,0).toLocaleString('es-CO')});sizes.forEach((_,j)=>{const cell=host.querySelector(`[data-cap-size-total="${j}"]`);if(cell)cell.textContent=totals.reduce((sum,row)=>sum+(row[j]||0),0).toLocaleString('es-CO')});const grand=totals.flat().reduce((a,b)=>a+b,0);const cell=host.querySelector('[data-cap-grand-total]');if(cell)cell.textContent=grand.toLocaleString('es-CO')};
  host.querySelectorAll('[data-cap-total-color]').forEach(el=>el.addEventListener('input',updateTotals));updateTotals();
  const collect=()=>({startDate:$('cap-start-date').value,startShift:$('cap-start-shift').value.trim(),endDate:$('cap-end-date').value,endShift:$('cap-end-shift').value.trim(),sizeOrder:[...sizes],totals:colors.map((_,i)=>sizes.map((_,j)=>host.querySelector(`[data-cap-total-color="${i}"][data-cap-total-size="${j}"]`)?.value??'')),bottom:Array.from(host.querySelectorAll('.capellada-bottom-card')).map((card,i)=>{const get=field=>card.querySelector(`[data-field="${field}"]`)?.value??'';return{masterColor:get('masterColor'),kind:get('kind'),copaTapa:get('copaTapa'),transparentName:get('transparentName'),bultos:get('bultos')}}),savedAt:new Date().toISOString()});
  const save=()=>{const all=getCapelladaData(),value=collect();all[program.id]=value;saveCapelladaData(all);const badge=$(`capelladaSaveState-${program.id}`);if(badge)badge.textContent='Guardado automáticamente';return value};
  bindProductionAutosave(host,save,`capelladaSaveState-${program.id}`);
  host.querySelectorAll('.cap-size-select').forEach(select=>select.addEventListener('change',()=>{const next=select.value,from=Number(select.dataset.capSizeIndex),to=sizes.indexOf(next);if(to<0||to===from)return;const value=collect();[value.sizeOrder[from],value.sizeOrder[to]]=[value.sizeOrder[to],value.sizeOrder[from]];value.totals.forEach(row=>{[row[from],row[to]]=[row[to],row[from]]});const all=getCapelladaData();all[program.id]=value;saveCapelladaData(all);renderCapelladaEditor(program,host)}));
  host.querySelectorAll('[data-cap-bottom]').forEach(el=>el.addEventListener('input',()=>{const badge=$(`capelladaSaveState-${program.id}`);if(badge)badge.textContent='Sin guardar'}));
  host.querySelectorAll('[data-cap-remove-master]').forEach(btn=>btn.addEventListener('click',()=>{const value=collect();value.bottom.splice(Number(btn.dataset.capRemoveMaster),1);const all=getCapelladaData();all[program.id]=value;saveCapelladaData(all);renderCapelladaEditor(program,host)}));
  $(`addCapMaster-${program.id}`).addEventListener('click',()=>{const value=collect();value.bottom.push({masterColor:`MASTER COLOR ${value.bottom.length+1}`,kind:'Copa',copaTapa:'',transparentName:'TRANSPARENTE',bultos:''});const all=getCapelladaData();all[program.id]=value;saveCapelladaData(all);renderCapelladaEditor(program,host)});
  const pane=$(`capelladaPreview-${program.id}`),previewButton=$(`previewCapellada-${program.id}`);
  const refreshPreview=async(value=collect())=>{$(`capelladaPreviewContent-${program.id}`).innerHTML=renderCapelladaPreview(getPrograms().find(x=>x.id===program.id)||program,value);};
  $(`saveCapellada-${program.id}`).addEventListener('click',async()=>{const value=save();if(!pane.hidden){try{await refreshPreview(value)}catch(err){console.error(err);alert('El registro se guardó, pero no se pudo actualizar el visor.')}}alert('Registro de Capellada guardado para este lote.')});
  previewButton.addEventListener('click',async()=>{if(!pane.hidden){pane.hidden=true;previewButton.textContent='Ver Excel';return}try{const value=save();await refreshPreview(value);pane.hidden=false;previewButton.textContent='Ocultar Excel'}catch(err){console.error(err);alert('No se pudo generar el visor de Capellada. Revisa que la plantilla esté disponible.')}});
  $(`downloadCapellada-${program.id}`).addEventListener('click',async()=>{const value=save();try{const wb=await buildCapelladaWorkbook(program,value);writeProductionExcel(wb,formatDownloadName(program.reference,program.lot,'Capellada'),{cellStyles:true})}catch(err){console.error(err);alert('No se pudo descargar el formato Capellada. Revisa la plantilla y vuelve a intentarlo.')}});
}
function renderCapelladaPreview(program,data){
  const colors=getCorreasProgramColors(program),sizes=[...new Set((data.sizeOrder||programSizes(program)).map(String))].slice(0,6);
  const esc=escapeHtml,fmt=v=>v===undefined||v===null||v===''?'':Number(v).toLocaleString('es-CO');
  const colRows=colors.map((c,i)=>{const qty=program.capellada?.[i]??'';const row=data.totals?.[i]||[];const total=row.slice(0,sizes.length).reduce((a,b)=>a+(Number(b)||0),0);return `<tr class="cap-prev-program"><th rowspan="2">${esc(c.name||`COLOR ${i+1}`)}</th><th>PROGRAMACIÓN</th>${sizes.map(()=>`<td>${esc(qty)}</td>`).join('')}<td class="na">N/A</td></tr><tr class="cap-prev-total"><th>TOTAL</th>${sizes.map((_,j)=>`<td>${esc(fmt(row[j]))}</td>`).join('')}<td class="sum">${fmt(total)}</td></tr>`}).join('');
  const sizeTotals=sizes.map((_,j)=>colors.reduce((sum,_,i)=>sum+(Number(data.totals?.[i]?.[j])||0),0));
  const bottom=(data.bottom||[]).map((b,i)=>`<section class="cap-prev-master"><div><strong>${esc(b.masterColor||`MASTER COLOR ${i+1}`)}</strong><span>${esc(b.kind||'Copa')}: ${esc(fmt(b.copaTapa)||'0')}</span></div><div><strong>${esc(b.transparentName||'TRANSPARENTE')}</strong><span>BULTOS: ${esc(fmt(b.bultos)||'0')}</span></div></section>`).join('');
  return `<div class="cap-prev-sheet"><h3>TPU CAPELLADA - ${esc(program.reference||'')} - ${esc(program.lot||'')}</h3><div class="cap-prev-meta"><span>FECHA DE INICIO: ${esc(data.startDate||'')}</span><span>TURNO: ${esc(data.startShift||'')}</span><span>FECHA DE FINALIZACIÓN: ${esc(data.endDate||'')}</span><span>TURNO: ${esc(data.endShift||'')}</span></div><table><thead><tr><th>COLOR</th><th>CONCEPTO</th>${sizes.map(z=>`<th>${esc(z)}</th>`).join('')}<th>TOTAL</th></tr></thead><tbody>${colRows}</tbody><tfoot><tr><th colspan="2">TOTAL POR TALLAS</th>${sizeTotals.map(v=>`<td>${fmt(v)}</td>`).join('')}<td>${fmt(sizeTotals.reduce((a,b)=>a+b,0))}</td></tr></tfoot></table><div class="cap-prev-bottom">${bottom}</div></div>`;
}
async function buildCapelladaWorkbook(program,data){
  program=getPrograms().find(x=>x.id===program.id)||program;
  if(!window.XLSX)throw Error('No está disponible la herramienta Excel');const response=await fetch('templates/02_1-CAPELLADA.xlsx');if(!response.ok)throw Error('No se encontró la plantilla Capellada');
  const wb=XLSX.read(await response.arrayBuffer(),{type:'array',cellStyles:true}),ws=wb.Sheets[wb.SheetNames[0]],put=(cell,value)=>setCell(ws,cell,value),clear=cell=>put(cell,'');
  put('A1',`TPU CAPELLADA - ${program.reference} - ${program.lot}`);put('A2',`FECHA DE INICIO: ${data.startDate||''}`);put('D2',`TURNO: ${data.startShift||''}`);put('G2',`FECHA DE FINALIZACIÓN: ${data.endDate||''}`);put('J2',`TURNO: ${data.endShift||''}`);
  const colors=(Array.isArray(program.capelladaColors)&&program.capelladaColors.length?program.capelladaColors:(program.colors||[]).map(c=>c.name)).slice(0,5).map(name=>typeof name==='string'?{name}:name),sizes=[...new Set((data.sizeOrder||programSizes(program)).map(String))].slice(0,6),cols=['C','E','G','I','K','M'];cols.forEach((col,j)=>j<sizes.length?put(`${col}3`,String(sizes[j])):clear(`${col}3`));
  for(let i=0;i<5;i++){const pr=5+i*2,tr=pr+1;if(i<colors.length){put(`A${pr}`,colors[i].name||`COLOR ${i+1}`);put(`B${pr}`,'PROGRAMACIÓN');put(`B${tr}`,'TOTAL');const qty=program.capellada?.[i]??colors[i].programming??'';cols.forEach((col,j)=>{if(j<sizes.length&&qty!==''&&qty!==null)put(`${col}${pr}`,Number.isFinite(Number(qty))?Number(qty):String(qty));else clear(`${col}${pr}`);const v=data.totals?.[i]?.[j]??'';if(j<sizes.length&&v!=='')put(`${col}${tr}`,Number(v));else clear(`${col}${tr}`)});put(`O${pr}`,'N/A');put(`O${tr}`,(data.totals?.[i]||[]).slice(0,sizes.length).reduce((a,b)=>a+(Number(b)||0),0))}else{for(const col of ['A','B','C','E','G','I','K','M','O']){clear(`${col}${pr}`);clear(`${col}${tr}`)}}}
  sizes.forEach((_,j)=>put(`${cols[j]}15`,colors.reduce((sum,_,i)=>sum+(Number(data.totals?.[i]?.[j])||0),0)));for(let j=sizes.length;j<6;j++)clear(`${cols[j]}15`);put('O15',colors.reduce((sum,_,i)=>sum+(data.totals?.[i]||[]).slice(0,sizes.length).reduce((a,b)=>a+(Number(b)||0),0),0));
  const anchors=[['A18','C18','A21','C21'],['E18','G18','E21','G21'],['I18','K18','I21','K21']];(data.bottom||[]).forEach((item,i)=>{if(i<3){const [master,type,transparent,bulto]=anchors[i];put(master,item.masterColor||`MASTER COLOR ${i+1}`);put(type,`${item.kind||'Copa'}: ${item.copaTapa||0}`);put(transparent,item.transparentName||'TRANSPARENTE');put(bulto,Number(item.bultos)||0)}else{const row=25+(i-3)*6,copyStyle=(from,to)=>{if(ws[from])ws[to]={...ws[from],s:ws[from].s?{...ws[from].s}:undefined};};[['A18',`A${row}`],['C18',`C${row}`],['A21',`A${row+2}`],['C21',`C${row+2}`]].forEach(([from,to])=>copyStyle(from,to));[['A18',`A${row}:B${row+2}`],['C18',`C${row}:D${row+2}`],['A21',`A${row+3}:B${row+5}`],['C21',`C${row+3}:D${row+5}`]].forEach(([from,range])=>{if(!ws['!merges'].some(m=>XLSX.utils.encode_range(m)===range))ws['!merges'].push(XLSX.utils.decode_range(range))});put(`A${row}`,item.masterColor||`MASTER COLOR ${i+1}`);put(`C${row}`,`${item.kind||'Copa'}: ${item.copaTapa||0}`);put(`A${row+3}`,item.transparentName||'TRANSPARENTE');put(`C${row+3}`,Number(item.bultos)||0);ws['!ref']=`A1:P${Math.max(ws['!ref']?XLSX.utils.decode_range(ws['!ref']).e.r+1:23,row+5)}`;}});
  // Aplicar el diseño al libro que realmente se descarga desde el registro de CAPELLADA.
  applyCapelladaStyles(ws, colors.length, (data.bottom||[]).length||3);
  // Configuración de impresión para una hoja legible en una sola página horizontal.
  ws['!pageSetup']={orientation:'landscape',paperSize:9,fitToWidth:1,fitToHeight:1};
  ws['!margins']={left:0.25,right:0.25,top:0.4,bottom:0.4,header:0.2,footer:0.2};
  ws['!printOptions']={horizontalCentered:true};
  return wb;
}
function applyCapelladaStyles(ws,colorCount=5,masterCount=3){
  const edge={style:'thin',color:{rgb:'1B1B1B'}},medium={style:'medium',color:{rgb:'1B1B1B'}};
  const border={top:edge,bottom:edge,left:edge,right:edge};
  const fill=rgb=>({patternType:'solid',fgColor:{rgb}});
  const base={font:{name:'Arial',sz:10,color:{rgb:'111111'}},alignment:{horizontal:'center',vertical:'center',wrapText:true},border};
  const set=(addr,extra={})=>{const old=ws[addr]||{t:'s',v:''};ws[addr]={...old,s:{...base,...extra,border:extra.border||border}}};
  const range=(r1,c1,r2,c2,extra={})=>{for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++)set(XLSX.utils.encode_cell({r:r-1,c:c-1}),extra)};
  range(1,1,23,16,{});
  range(1,1,1,16,{fill:fill('FCE5CD'),font:{name:'Arial',sz:15,bold:true,color:{rgb:'1F4E79'}},alignment:{horizontal:'center',vertical:'center'},border:{top:medium,bottom:medium,left:medium,right:medium}});
  range(2,1,2,12,{font:{name:'Arial',sz:10,bold:true,color:{rgb:'111111'}},alignment:{horizontal:'left',vertical:'center'}});
  // Encabezados de color, concepto, tallas y total: se colorea toda la celda combinada.
  range(3,1,4,1,{fill:fill('FFF2CC'),font:{name:'Arial',sz:10,bold:true},border:{top:medium,bottom:medium,left:medium,right:medium}});
  range(3,2,4,2,{fill:fill('C9DAF8'),font:{name:'Arial',sz:10,bold:true},border:{top:medium,bottom:medium,left:medium,right:medium}});
  for(let c=3;c<=14;c+=2){const idx=(c-3)/2;range(3,c,4,c+1,{fill:fill(idx%2===0?'FFF2CC':'CFE2F3'),font:{name:'Arial',sz:10,bold:true},border:{top:medium,bottom:medium,left:medium,right:medium}})}
  range(3,15,4,16,{fill:fill('D9EAD3'),font:{name:'Arial',sz:10,bold:true},border:{top:medium,bottom:medium,left:medium,right:medium}});
  for(let i=0;i<5;i++){const r=5+i*2,shade=i%2===1?'FCE5CD':'FFFFFF';range(r,1,r+1,16,{fill:fill(shade)});range(r,2,r,2,{font:{name:'Arial',sz:10,bold:true,color:{rgb:'0563C1'}}});range(r,15,r,16,{fill:fill('E2F0D9'),font:{name:'Arial',sz:10,bold:true,color:{rgb:'0563C1'}}});range(r+1,15,r+1,16,{fill:fill('E2F0D9'),font:{name:'Arial',sz:10,bold:true}});range(r,1,r+1,1,{font:{name:'Arial',sz:10,bold:true}});range(r,2,r+1,2,{font:{name:'Arial',sz:10,bold:true}})}
  range(15,1,15,16,{fill:fill('D9EAD3'),font:{name:'Arial',sz:10,bold:true},border:{top:medium,bottom:medium,left:edge,right:edge}});
  // Tres bloques inferiores y sus separaciones; las celdas combinadas conservan su estructura.
  for(const [c1,c2] of [[1,2],[5,6],[9,10]]){range(18,c1,20,c2,{fill:fill('FCE5CD'),font:{name:'Arial',sz:10,bold:true}});range(21,c1,23,c2,{fill:fill('FCE5CD'),font:{name:'Arial',sz:10,bold:true}})}
  for(const [c1,c2] of [[3,4],[7,8],[11,12]]){range(18,c1,20,c2,{fill:fill('FFFFFF'),font:{name:'Arial',sz:10,bold:true}});range(21,c1,23,c2,{fill:fill('FFFFFF'),font:{name:'Arial',sz:10,bold:true}})}
  if(masterCount>3){for(let i=3;i<masterCount;i++){const row=25+(i-3)*6;range(row,1,row+5,4,{});range(row,1,row+2,2,{fill:fill('FCE5CD'),font:{name:'Arial',sz:10,bold:true}});range(row,3,row+2,4,{fill:fill('FFFFFF'),font:{name:'Arial',sz:10,bold:true}});range(row+3,1,row+5,2,{fill:fill('FCE5CD'),font:{name:'Arial',sz:10,bold:true}});range(row+3,3,row+5,4,{fill:fill('FFFFFF'),font:{name:'Arial',sz:10,bold:true}})}}
  // Cada talla ocupa dos columnas combinadas; ambas deben tener ancho real para evitar separadores estrechos en Excel.
  ws['!cols']=[{wch:16},{wch:20.25},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5}];
  ws['!rows']=[{hpt:28},{hpt:24},{hpt:25},{hpt:10},...Array(10).fill({hpt:24}),{hpt:22},{hpt:12},{hpt:12},...Array(6).fill({hpt:24})];
}
function capelladaStyledPreview(ws){
  const html=XLSX.utils.sheet_to_html(ws,{header:'',footer:'',editable:false});
  const css=addr=>{const c=ws[addr],s=c?.s||{},parts=[];if(s.fill?.fgColor?.rgb)parts.push(`background-color:#${s.fill.fgColor.rgb.slice(-6)}`);if(s.font?.bold)parts.push('font-weight:700');if(s.font?.color?.rgb)parts.push(`color:#${s.font.color.rgb.slice(-6)}`);if(s.font?.sz)parts.push(`font-size:${s.font.sz}px`);if(s.alignment?.horizontal)parts.push(`text-align:${s.alignment.horizontal}`);if(s.alignment?.vertical)parts.push(`vertical-align:${s.alignment.vertical==='center'?'middle':s.alignment.vertical}`);parts.push('border:1px solid #222','padding:6px','white-space:normal');return parts.join(';')};
  return html.replace(/id="sjs-([A-Z]+[0-9]+)"/g,(match,addr)=>`id="sjs-${addr}" style="${css(addr)}"`);
}


// CORREAS: mismo flujo, tabla y controles que Capellada, con plantilla independiente.
// CORREAS: captura local por lote, visor y descarga individual desde la plantilla oficial.
function getCorreasProgramColors(program){const names=Array.isArray(program.correasColors)&&program.correasColors.length?program.correasColors:(program.colors||[]).map(c=>c.name);return names.slice(0,5).map((name,i)=>({name:name||`COLOR ${i+1}`}));}
const CORREAS_KEY="kroki_produccion_correas_v1";
function getCorreasData(){try{return JSON.parse(localStorage.getItem(CORREAS_KEY)||"{}")}catch{return {}}}
function saveCorreasData(data){localStorage.setItem(CORREAS_KEY,JSON.stringify(data))}
function correasDefaults(program){
  const saved=getCorreasData()[program.id]||{};
  // En Correas cada talla se muestra una sola vez, conservando el orden original.
  const baseSizes=[...new Set(programSizes(program).map(String))].slice(0,6);
  const previousOrder=Array.isArray(saved.sizeOrder)?saved.sizeOrder.map(String):baseSizes;
  const sizeOrder=[...new Set(previousOrder.filter(x=>baseSizes.includes(x)))];
  baseSizes.forEach(x=>{if(!sizeOrder.includes(x))sizeOrder.push(x)});
  const colors=getCorreasProgramColors(program);
  // Si una versión anterior guardó columnas duplicadas, se acumulan en la talla única correspondiente.
  const totals=colors.map((_,i)=>sizeOrder.map(size=>{
    const indexes=previousOrder.map((value,j)=>value===size?j:-1).filter(j=>j>=0);
    const values=indexes.map(j=>saved.totals?.[i]?.[j]).filter(v=>v!==undefined&&v!==null&&v!=="");
    return values.length?String(values.reduce((sum,v)=>sum+(Number(v)||0),0)):"";
  }));
  return {startDate:saved.startDate??program.startDate??"",startShift:saved.startShift??"",endDate:saved.endDate??program.endDate??"",endShift:saved.endShift??"",sizeOrder,totals,bottom:saved.bottom||Array.from({length:3},(_,i)=>({masterColor:`MASTER COLOR ${i+1}`,kind:"Copa",copaTapa:"",transparentName:"TRANSPARENTE",bultos:""})),savedAt:saved.savedAt||null};
}
function renderCorreasEditor(program,host){
  const colors=getCorreasProgramColors(program),state=correasDefaults(program),sizes=state.sizeOrder;
  const overflow=getCorreasProgramColors(program).length>5||new Set(programSizes(program).map(String)).size>6;
  host.innerHTML=`<div class="capellada-editor">
    <div class="capellada-editor-heading"><div><p class="eyebrow">FORMATO DE PRODUCCIÓN</p><h3>TPU CORREAS</h3><p class="muted">${escapeHtml(program.reference)} · Lote ${escapeHtml(program.lot)}</p></div><span class="capellada-save-state" id="correasSaveState-${escapeHtml(program.id)}">${state.savedAt?'Guardado':'Sin guardar'}</span></div>
    ${overflow?'<p class="capellada-warning">La plantilla guía admite hasta 5 colores y 6 tallas. Se mostrarán los primeros espacios disponibles.</p>':''}
    <div class="capellada-meta-grid"><label>Fecha de inicio<input type="date" id="cap-start-date" value="${escapeHtml(state.startDate)}"></label><label>Turno de inicio<input id="cap-start-shift" type="text" placeholder="Ej. Mañana" value="${escapeHtml(state.startShift)}"></label><label>Fecha de finalización<input type="date" id="cap-end-date" value="${escapeHtml(state.endDate)}"></label><label>Turno de finalización<input id="cap-end-shift" type="text" placeholder="Ej. Tarde" value="${escapeHtml(state.endShift)}"></label></div>
    <div class="capellada-table-title"><div><strong>Registro por color y talla</strong><span>La programación se carga automáticamente; los totales por talla se escriben manualmente. Puedes cambiar el orden de las tallas desde sus encabezados.</span></div></div>
    <div class="table-scroll capellada-table-scroll"><table class="capellada-entry-table"><thead><tr><th>COLOR</th><th>CONCEPTO</th>${sizes.map((z,j)=>`<th><select class="cap-size-select" data-cap-size-index="${j}" aria-label="Cambiar talla ${escapeHtml(z)}">${[...new Set(programSizes(program).map(String))].slice(0,6).map(opt=>`<option value="${escapeHtml(opt)}" ${String(opt)===String(z)?'selected':''}>${escapeHtml(opt)}</option>`).join('')}</select></th>`).join('')}<th>TOTAL</th></tr></thead><tbody>${colors.map((color,i)=>`<tr class="cap-program-row"><th rowspan="2">${escapeHtml(color.name||`COLOR ${i+1}`)}</th><th>PROGRAMACIÓN</th>${sizes.map(()=>`<td class="cap-program-value">${escapeHtml(program.correas?.[i]??color.programming??'')}</td>`).join('')}<td class="cap-na">N/A</td></tr><tr class="cap-total-row"><th>TOTAL</th>${sizes.map((z,j)=>`<td><input type="number" min="0" step="1" inputmode="numeric" data-cap-total-color="${i}" data-cap-total-size="${j}" aria-label="Total ${escapeHtml(color.name||`color ${i+1}`)} talla ${escapeHtml(z)}" value="${escapeHtml(state.totals[i]?.[j]??'')}"></td>`).join('')}<td class="cap-color-total" data-cap-color-total="${i}">0</td></tr>`).join('')}</tbody><tfoot><tr><th colspan="2">TOTAL POR TALLAS</th>${sizes.map((z,j)=>`<td data-cap-size-total="${j}">0</td>`).join('')}<td data-cap-grand-total>0</td></tr></tfoot></table></div>
    <div class="capellada-bottom-title"><strong>CONTROL DE MASTER COLOR, COPA/TAPA Y BULTOS</strong><span>Agrega los master color que necesites.</span></div>
    <div class="capellada-bottom-grid">${state.bottom.map((item,i)=>`<section class="capellada-bottom-card"><div class="cap-master-card-heading"><strong>Master color ${i+1}</strong>${i>=3?`<button type="button" class="button small secondary" data-cap-remove-master="${i}">Quitar</button>`:''}</div><label>Nombre del master color<input type="text" data-cap-bottom="${i}" data-field="masterColor" value="${escapeHtml(item.masterColor||'')}" placeholder="Nombre del master color"></label><label>Tipo<select data-cap-bottom="${i}" data-field="kind"><option value="Copa" ${item.kind==='Copa'?'selected':''}>Copa</option><option value="Tapa" ${item.kind==='Tapa'?'selected':''}>Tapa</option></select></label><label>Cantidad de Copa/Tapa<input type="number" min="0" step="1" data-cap-bottom="${i}" data-field="copaTapa" value="${escapeHtml(item.copaTapa??'')}"></label><label>Nombre de transparente<input type="text" data-cap-bottom="${i}" data-field="transparentName" value="${escapeHtml(item.transparentName??'TRANSPARENTE')}"></label><label>Cantidad de bultos transparentes<input type="number" min="0" step="1" data-cap-bottom="${i}" data-field="bultos" value="${escapeHtml(item.bultos??'')}"></label></section>`).join('')}</div>
    <button class="button secondary cap-add-master" type="button" id="addCapMaster-${escapeHtml(program.id)}">+ Agregar master color</button>
    <div class="capellada-actions"><button class="button primary" type="button" id="saveCorreas-${escapeHtml(program.id)}">Guardar registro</button><button class="button secondary" type="button" id="previewCorreas-${escapeHtml(program.id)}">Ver Excel</button><button class="button secondary" type="button" id="downloadCorreas-${escapeHtml(program.id)}">↓ Descargar Correas (.xlsx)</button></div>
    <div class="capellada-preview" id="correasPreview-${escapeHtml(program.id)}" hidden><div class="capellada-preview-heading"><strong>Visor del formato Excel</strong><span>Vista previa del registro actual</span></div><div class="preview-sheet-wrap" id="correasPreviewContent-${escapeHtml(program.id)}"></div></div>
  </div>`;
  const updateTotals=()=>{const totals=colors.map((_,i)=>sizes.map((_,j)=>Number(host.querySelector(`[data-cap-total-color="${i}"][data-cap-total-size="${j}"]`)?.value)||0));totals.forEach((row,i)=>{const cell=host.querySelector(`[data-cap-color-total="${i}"]`);if(cell)cell.textContent=row.reduce((a,b)=>a+b,0).toLocaleString('es-CO')});sizes.forEach((_,j)=>{const cell=host.querySelector(`[data-cap-size-total="${j}"]`);if(cell)cell.textContent=totals.reduce((sum,row)=>sum+(row[j]||0),0).toLocaleString('es-CO')});const grand=totals.flat().reduce((a,b)=>a+b,0);const cell=host.querySelector('[data-cap-grand-total]');if(cell)cell.textContent=grand.toLocaleString('es-CO')};
  host.querySelectorAll('[data-cap-total-color]').forEach(el=>el.addEventListener('input',updateTotals));updateTotals();
  const collect=()=>({startDate:$('cap-start-date').value,startShift:$('cap-start-shift').value.trim(),endDate:$('cap-end-date').value,endShift:$('cap-end-shift').value.trim(),sizeOrder:[...sizes],totals:colors.map((_,i)=>sizes.map((_,j)=>host.querySelector(`[data-cap-total-color="${i}"][data-cap-total-size="${j}"]`)?.value??'')),bottom:Array.from(host.querySelectorAll('.capellada-bottom-card')).map((card,i)=>{const get=field=>card.querySelector(`[data-field="${field}"]`)?.value??'';return{masterColor:get('masterColor'),kind:get('kind'),copaTapa:get('copaTapa'),transparentName:get('transparentName'),bultos:get('bultos')}}),savedAt:new Date().toISOString()});
  const save=()=>{const all=getCorreasData(),value=collect();all[program.id]=value;saveCorreasData(all);const badge=$(`correasSaveState-${program.id}`);if(badge)badge.textContent='Guardado automáticamente';return value};
  bindProductionAutosave(host,save,`correasSaveState-${program.id}`);
  host.querySelectorAll('.cap-size-select').forEach(select=>select.addEventListener('change',()=>{const next=select.value,from=Number(select.dataset.capSizeIndex),to=sizes.indexOf(next);if(to<0||to===from)return;const value=collect();[value.sizeOrder[from],value.sizeOrder[to]]=[value.sizeOrder[to],value.sizeOrder[from]];value.totals.forEach(row=>{[row[from],row[to]]=[row[to],row[from]]});const all=getCorreasData();all[program.id]=value;saveCorreasData(all);renderCorreasEditor(program,host)}));
  host.querySelectorAll('[data-cap-bottom]').forEach(el=>el.addEventListener('input',()=>{const badge=$(`correasSaveState-${program.id}`);if(badge)badge.textContent='Sin guardar'}));
  host.querySelectorAll('[data-cap-remove-master]').forEach(btn=>btn.addEventListener('click',()=>{const value=collect();value.bottom.splice(Number(btn.dataset.capRemoveMaster),1);const all=getCorreasData();all[program.id]=value;saveCorreasData(all);renderCorreasEditor(program,host)}));
  $(`addCapMaster-${program.id}`).addEventListener('click',()=>{const value=collect();value.bottom.push({masterColor:`MASTER COLOR ${value.bottom.length+1}`,kind:'Copa',copaTapa:'',transparentName:'TRANSPARENTE',bultos:''});const all=getCorreasData();all[program.id]=value;saveCorreasData(all);renderCorreasEditor(program,host)});
  const pane=$(`correasPreview-${program.id}`),previewButton=$(`previewCorreas-${program.id}`);
  const refreshPreview=async(value=collect())=>{$(`correasPreviewContent-${program.id}`).innerHTML=renderCorreasPreview(getPrograms().find(x=>x.id===program.id)||program,value);};
  $(`saveCorreas-${program.id}`).addEventListener('click',async()=>{const value=save();if(!pane.hidden){try{await refreshPreview(value)}catch(err){console.error(err);alert('El registro se guardó, pero no se pudo actualizar el visor.')}}alert('Registro de Correas guardado para este lote.')});
  previewButton.addEventListener('click',async()=>{if(!pane.hidden){pane.hidden=true;previewButton.textContent='Ver Excel';return}try{const value=save();await refreshPreview(value);pane.hidden=false;previewButton.textContent='Ocultar Excel'}catch(err){console.error(err);alert('No se pudo generar el visor de Correas. Revisa que la plantilla esté disponible.')}});
  $(`downloadCorreas-${program.id}`).addEventListener('click',async()=>{const value=save();try{const wb=await buildCorreasWorkbook(program,value);writeProductionExcel(wb,formatDownloadName(program.reference,program.lot,'Correas'),{cellStyles:true})}catch(err){console.error(err);alert('No se pudo descargar el formato Correas. Revisa la plantilla y vuelve a intentarlo.')}});
}
// CORREAS PLASTISOL: tabla independiente; toma color y programación de su propia sección en PROGRAMACIÓN.
const CORREAS_PLASTISOL_KEY="kroki_produccion_correas_plastisol_v1";
function getCorreasPlastisolData(){try{return JSON.parse(localStorage.getItem(CORREAS_PLASTISOL_KEY)||"{}")}catch{return {}}}
function saveCorreasPlastisolData(data){localStorage.setItem(CORREAS_PLASTISOL_KEY,JSON.stringify(data))}
function getCorreasPlastisolProgramColors(program){
  // Plastisol usa exclusivamente los colores definidos en su propia sección de PROGRAMACIÓN.
  // Para lotes antiguos sin esa sección, conserva compatibilidad heredando Correas.
  const hasDedicated=Array.isArray(program.correasPlastisolColors)&&program.correasPlastisolColors.length>0;
  const names=hasDedicated?program.correasPlastisolColors:(program.colors||[]).map(c=>c.name);
  return names.slice(0,5).map((name,i)=>({name:name||`COLOR ${i+1}`,programming:program.correasPlastisol?.[i]??(hasDedicated?"":program.correas?.[i]??"")}));
}
function plastisolDefaults(program){
  const saved=getCorreasPlastisolData()[program.id]||{},colors=getCorreasPlastisolProgramColors(program);
  const rows=colors.map((_,i)=>({sizes:Array.from({length:6},(_,j)=>saved.rows?.[i]?.sizes?.[j]??""),total:saved.rows?.[i]?.total??""}));
  return {sizeLabels:Array.from({length:6},(_,j)=>saved.sizeLabels?.[j]??""),rows,savedAt:saved.savedAt||null};
}
function renderCorreasPlastisolEditor(program,host){
  const colors=getCorreasPlastisolProgramColors(program),state=plastisolDefaults(program),id=escapeHtml(program.id);
  host.innerHTML=`<div class="capellada-editor pl-editor">
    <div class="capellada-editor-heading"><div><p class="eyebrow">FORMATO DE PRODUCCIÓN</p><h3>CORREAS PLASTISOL</h3><p class="muted">${escapeHtml(program.reference)} · Lote ${escapeHtml(program.lot)}</p></div><span class="capellada-save-state" id="plastisolSaveState-${id}">${state.savedAt?'Guardado':'Sin guardar'}</span></div>
    <div class="capellada-table-title"><div><strong>Registro por color y talla</strong><span>Los colores y la programación vienen de la sección Correas Plastisol de PROGRAMACIÓN. Escribe las tallas y los totales manualmente.</span></div></div>
    <div class="table-scroll capellada-table-scroll"><table class="capellada-entry-table pl-entry-table"><thead><tr><th>COLOR</th><th>CONCEPTO</th>${state.sizeLabels.map((z,j)=>`<th><input class="plastisol-size-label" data-pl-size="${j}" type="text" placeholder="Talla ${j+1}" aria-label="Talla ${j+1}" value="${escapeHtml(z)}"></th>`).join('')}<th>TOTAL</th></tr></thead><tbody>${colors.map((color,i)=>`<tr class="cap-program-row"><th rowspan="2">${escapeHtml(color.name||`COLOR ${i+1}`)}</th><th>PROGRAMACIÓN</th>${state.sizeLabels.map(()=>`<td class="pl-program">${escapeHtml(colors[i].programming??'')}</td>`).join('')}<td class="pl-na">N/A</td></tr><tr class="cap-total-row"><th>TOTAL</th>${state.rows[i].sizes.map((v,j)=>`<td><input type="number" min="0" step="1" inputmode="numeric" data-pl-row="${i}" data-pl-size-value="${j}" aria-label="${escapeHtml(color.name||`Color ${i+1}`)} talla ${j+1}" value="${escapeHtml(v)}"></td>`).join('')}<td><input type="number" min="0" step="1" inputmode="numeric" data-pl-total="${i}" aria-label="Total ${escapeHtml(color.name||`Color ${i+1}`)}" value="${escapeHtml(state.rows[i].total)}"></td></tr>`).join('')}</tbody></table></div>
    <div class="capellada-actions"><button class="button primary" type="button" id="savePlastisol-${id}">Guardar registro</button><button class="button secondary" type="button" id="downloadPlastisol-${id}">↓ Descargar Correas Plastisol (.xlsx)</button></div>
  </div>`;
  const collect=()=>({sizeLabels:Array.from({length:6},(_,j)=>host.querySelector(`[data-pl-size="${j}"]`)?.value??''),rows:colors.map((_,i)=>({sizes:Array.from({length:6},(_,j)=>host.querySelector(`[data-pl-row="${i}"][data-pl-size-value="${j}"]`)?.value??''),total:host.querySelector(`[data-pl-total="${i}"]`)?.value??''})),savedAt:new Date().toISOString()});
  const save=()=>{const all=getCorreasPlastisolData(),value=collect();all[program.id]=value;saveCorreasPlastisolData(all);const badge=$(`plastisolSaveState-${program.id}`);if(badge)badge.textContent='Guardado automáticamente';return value};
  bindProductionAutosave(host,save,`plastisolSaveState-${program.id}`);
  host.querySelectorAll('input').forEach(el=>el.addEventListener('input',()=>{const badge=$(`plastisolSaveState-${program.id}`);if(badge)badge.textContent='Sin guardar'}));
  $(`savePlastisol-${program.id}`).addEventListener('click',()=>{save();alert('Registro de Correas Plastisol guardado para este lote.')});
  $(`downloadPlastisol-${program.id}`).addEventListener('click',()=>{const value=save();try{const wb=buildCorreasPlastisolWorkbook(program,value);writeProductionExcel(wb,formatDownloadName(program.reference,program.lot,'Correas Plastisol'),{cellStyles:true})}catch(err){console.error(err);alert('No se pudo generar el Excel de Correas Plastisol.')}});
}

// Libro legible para Plastisol: conserva el orden de colores/programación y deja libres los campos manuales.
function buildCorreasPlastisolWorkbook(program,data){
  const colors=getCorreasPlastisolProgramColors(program),sizeLabels=data.sizeLabels||Array(6).fill('');
  const rows=[['CORREAS PLASTISOL'],[`REFERENCIA: ${program.reference||''}`, '', `LOTE: ${program.lot||''}`],[],['COLOR','CONCEPTO',...sizeLabels,'TOTAL']];
  colors.forEach((color,i)=>{
    rows.push([color.name||`COLOR ${i+1}`,'PROGRAMACIÓN',...Array(6).fill(color.programming??''),'N/A']);
    rows.push(['','TOTAL',...(data.rows?.[i]?.sizes||Array(6).fill('')) ,data.rows?.[i]?.total??'']);
  });
  const ws=XLSX.utils.aoa_to_sheet(rows),lastCol=8,lastRow=rows.length;
  const thin={style:'thin',color:{rgb:'AEBFBA'}},medium={style:'medium',color:{rgb:'174C43'}};
  const border={top:thin,bottom:thin,left:thin,right:thin};
  const fill=rgb=>({patternType:'solid',fgColor:{rgb}});
  const style=(r,c,extra={})=>{const a=XLSX.utils.encode_cell({r,c});ws[a]||={t:'s',v:''};ws[a].s={font:{name:'Aptos',sz:11,color:{rgb:'172B27'}},alignment:{vertical:'center',horizontal:'center',wrapText:true},border,...extra};};
  // Título y datos del lote.
  ws['!merges']=[{s:{r:0,c:0},e:{r:0,c:lastCol}},{s:{r:1,c:0},e:{r:1,c:1}},{s:{r:1,c:2},e:{r:1,c:3}}];
  for(let c=0;c<=lastCol;c++)style(0,c,{fill:fill('123F38'),font:{name:'Aptos Display',sz:16,bold:true,color:{rgb:'FFFFFF'}},alignment:{horizontal:'center',vertical:'center'}});
  for(let c=0;c<=lastCol;c++)style(1,c,{fill:fill('EAF2EF'),font:{name:'Aptos',sz:10,bold:true,color:{rgb:'31564F'}},alignment:{horizontal:c===0?'left':'center',vertical:'center'}});
  // Encabezados de tabla.
  for(let c=0;c<=lastCol;c++)style(3,c,{fill:fill(c===0?'DCEAD8':c===1?'DCE7F1':c===lastCol?'DCEAD8':'DCE7F1'),font:{name:'Aptos',sz:10,bold:true,color:{rgb:'173B35'}},border:{top:medium,bottom:medium,left:thin,right:thin}});
  colors.forEach((color,i)=>{
    const programRow=4+i*2,totalRow=programRow+1;
    for(let c=0;c<=lastCol;c++){
      style(programRow,c,{fill:fill(c===0?'E4EFDF':c===1?'F1F5F3':'EAF1F8'),font:{name:'Aptos',sz:10,bold:c<2||c===lastCol,color:{rgb:c>=2&&c<8?'1456A0':'172B27'}},border:{...border,top:i===0?medium:thin}});
      style(totalRow,c,{fill:fill(c===0?'F5F7F6':c===1?'F5F7F6':c===lastCol?'EAF2E8':'FFFFFF'),font:{name:'Aptos',sz:10,bold:c<2||c===lastCol,color:{rgb:'172B27'}},border:{...border,bottom:i===colors.length-1?medium:thin}});
    }
    // Unir la celda del color en las dos filas del mismo bloque.
    ws['!merges'].push({s:{r:programRow,c:0},e:{r:totalRow,c:0}});
  });
  ws['!cols']=[{wch:23},{wch:19},...Array(6).fill({wch:13}),{wch:14}];
  ws['!rows']=[{hpt:30},{hpt:23},{hpt:9},{hpt:26},...Array(colors.length*2).fill({hpt:25})];
  ws['!ref']=`A1:I${lastRow}`;
  ws['!pageSetup']={orientation:'landscape',paperSize:9,fitToWidth:1,fitToHeight:1};
  ws['!sheetPr']={pageSetUpPr:{fitToPage:true}};
  ws['!margins']={left:0.25,right:0.25,top:0.5,bottom:0.5,header:0.2,footer:0.2};
  ws['!printOptions']={horizontalCentered:true};
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Correas Plastisol');return wb;
}

function renderCorreasPreview(program,data){
  const colors=getCorreasProgramColors(program),sizes=[...new Set((data.sizeOrder||programSizes(program)).map(String))].slice(0,6);
  const esc=escapeHtml,fmt=v=>v===undefined||v===null||v===''?'':Number(v).toLocaleString('es-CO');
  const colRows=colors.map((c,i)=>{const qty=program.correas?.[i]??'';const row=data.totals?.[i]||[];const total=row.slice(0,sizes.length).reduce((a,b)=>a+(Number(b)||0),0);return `<tr class="cap-prev-program"><th rowspan="2">${esc(c.name||`COLOR ${i+1}`)}</th><th>PROGRAMACIÓN</th>${sizes.map(()=>`<td>${esc(qty)}</td>`).join('')}<td class="na">N/A</td></tr><tr class="cap-prev-total"><th>TOTAL</th>${sizes.map((_,j)=>`<td>${esc(fmt(row[j]))}</td>`).join('')}<td class="sum">${fmt(total)}</td></tr>`}).join('');
  const sizeTotals=sizes.map((_,j)=>colors.reduce((sum,_,i)=>sum+(Number(data.totals?.[i]?.[j])||0),0));
  const bottom=(data.bottom||[]).map((b,i)=>`<section class="cap-prev-master"><div><strong>${esc(b.masterColor||`MASTER COLOR ${i+1}`)}</strong><span>${esc(b.kind||'Copa')}: ${esc(fmt(b.copaTapa)||'0')}</span></div><div><strong>${esc(b.transparentName||'TRANSPARENTE')}</strong><span>BULTOS: ${esc(fmt(b.bultos)||'0')}</span></div></section>`).join('');
  return `<div class="cap-prev-sheet"><h3>TPU CORREAS - ${esc(program.reference||'')} - ${esc(program.lot||'')}</h3><div class="cap-prev-meta"><span>FECHA DE INICIO: ${esc(data.startDate||'')}</span><span>TURNO: ${esc(data.startShift||'')}</span><span>FECHA DE FINALIZACIÓN: ${esc(data.endDate||'')}</span><span>TURNO: ${esc(data.endShift||'')}</span></div><table><thead><tr><th>COLOR</th><th>CONCEPTO</th>${sizes.map(z=>`<th>${esc(z)}</th>`).join('')}<th>TOTAL</th></tr></thead><tbody>${colRows}</tbody><tfoot><tr><th colspan="2">TOTAL POR TALLAS</th>${sizeTotals.map(v=>`<td>${fmt(v)}</td>`).join('')}<td>${fmt(sizeTotals.reduce((a,b)=>a+b,0))}</td></tr></tfoot></table><div class="cap-prev-bottom">${bottom}</div></div>`;
}
async function buildCorreasWorkbook(program,data){
  program=getPrograms().find(x=>x.id===program.id)||program;
  if(!window.XLSX)throw Error('No está disponible la herramienta Excel');const response=await fetch('templates/03_2_CORREAS.xlsx');if(!response.ok)throw Error('No se encontró la plantilla Correas');
  const wb=XLSX.read(await response.arrayBuffer(),{type:'array',cellStyles:true}),ws=wb.Sheets[wb.SheetNames[0]],put=(cell,value)=>setCell(ws,cell,value),clear=cell=>put(cell,'');
  put('A1',`TPU CORREAS - ${program.reference} - ${program.lot}`);put('A2',`FECHA DE INICIO: ${data.startDate||''}`);put('D2',`TURNO: ${data.startShift||''}`);put('G2',`FECHA DE FINALIZACIÓN: ${data.endDate||''}`);put('J2',`TURNO: ${data.endShift||''}`);
  const colors=(program.colors||[]).slice(0,5),sizes=[...new Set((data.sizeOrder||programSizes(program)).map(String))].slice(0,6),cols=['C','E','G','I','K','M'];cols.forEach((col,j)=>j<sizes.length?put(`${col}3`,String(sizes[j])):clear(`${col}3`));
  for(let i=0;i<5;i++){const pr=5+i*2,tr=pr+1;if(i<colors.length){put(`A${pr}`,colors[i].name||`COLOR ${i+1}`);put(`B${pr}`,'PROGRAMACIÓN');put(`B${tr}`,'TOTAL');const qty=program.correas?.[i]??colors[i].programming??'';cols.forEach((col,j)=>{if(j<sizes.length&&qty!==''&&qty!==null)put(`${col}${pr}`,Number.isFinite(Number(qty))?Number(qty):String(qty));else clear(`${col}${pr}`);const v=data.totals?.[i]?.[j]??'';if(j<sizes.length&&v!=='')put(`${col}${tr}`,Number(v));else clear(`${col}${tr}`)});put(`O${pr}`,'N/A');put(`O${tr}`,(data.totals?.[i]||[]).slice(0,sizes.length).reduce((a,b)=>a+(Number(b)||0),0))}else{for(const col of ['A','B','C','E','G','I','K','M','O']){clear(`${col}${pr}`);clear(`${col}${tr}`)}}}
  sizes.forEach((_,j)=>put(`${cols[j]}15`,colors.reduce((sum,_,i)=>sum+(Number(data.totals?.[i]?.[j])||0),0)));for(let j=sizes.length;j<6;j++)clear(`${cols[j]}15`);put('O15',colors.reduce((sum,_,i)=>sum+(data.totals?.[i]||[]).slice(0,sizes.length).reduce((a,b)=>a+(Number(b)||0),0),0));
  const anchors=[['A18','C18','A21','C21'],['E18','G18','E21','G21'],['I18','K18','I21','K21']];(data.bottom||[]).forEach((item,i)=>{if(i<3){const [master,type,transparent,bulto]=anchors[i];put(master,item.masterColor||`MASTER COLOR ${i+1}`);put(type,`${item.kind||'Copa'}: ${item.copaTapa||0}`);put(transparent,item.transparentName||'TRANSPARENTE');put(bulto,Number(item.bultos)||0)}else{const row=25+(i-3)*6,copyStyle=(from,to)=>{if(ws[from])ws[to]={...ws[from],s:ws[from].s?{...ws[from].s}:undefined};};[['A18',`A${row}`],['C18',`C${row}`],['A21',`A${row+2}`],['C21',`C${row+2}`]].forEach(([from,to])=>copyStyle(from,to));[['A18',`A${row}:B${row+2}`],['C18',`C${row}:D${row+2}`],['A21',`A${row+3}:B${row+5}`],['C21',`C${row+3}:D${row+5}`]].forEach(([from,range])=>{if(!ws['!merges'].some(m=>XLSX.utils.encode_range(m)===range))ws['!merges'].push(XLSX.utils.decode_range(range))});put(`A${row}`,item.masterColor||`MASTER COLOR ${i+1}`);put(`C${row}`,`${item.kind||'Copa'}: ${item.copaTapa||0}`);put(`A${row+3}`,item.transparentName||'TRANSPARENTE');put(`C${row+3}`,Number(item.bultos)||0);ws['!ref']=`A1:P${Math.max(ws['!ref']?XLSX.utils.decode_range(ws['!ref']).e.r+1:23,row+5)}`;}});
  // Aplicar al archivo descargado el mismo diseño visual de Capellada.
  applyCorreasStyles(ws, colors.length, (data.bottom||[]).length);
  return wb;
}
function applyCorreasStyles(ws,colorCount=5,masterCount=3){
  const edge={style:'thin',color:{rgb:'1B1B1B'}},medium={style:'medium',color:{rgb:'1B1B1B'}};
  const border={top:edge,bottom:edge,left:edge,right:edge};
  const fill=rgb=>({patternType:'solid',fgColor:{rgb}});
  const base={font:{name:'Arial',sz:10,color:{rgb:'111111'}},alignment:{horizontal:'center',vertical:'center',wrapText:true},border};
  const set=(addr,extra={})=>{const old=ws[addr]||{t:'s',v:''};ws[addr]={...old,s:{...base,...extra,border:extra.border||border}}};
  const range=(r1,c1,r2,c2,extra={})=>{for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++)set(XLSX.utils.encode_cell({r:r-1,c:c-1}),extra)};
  range(1,1,23,16,{});
  range(1,1,1,16,{fill:fill('FCE5CD'),font:{name:'Arial',sz:15,bold:true,color:{rgb:'1F4E79'}},alignment:{horizontal:'center',vertical:'center'},border:{top:medium,bottom:medium,left:medium,right:medium}});
  range(2,1,2,12,{font:{name:'Arial',sz:10,bold:true,color:{rgb:'111111'}},alignment:{horizontal:'left',vertical:'center'}});
  // Encabezados de color, concepto, tallas y total: se colorea toda la celda combinada.
  range(3,1,4,1,{fill:fill('FFF2CC'),font:{name:'Arial',sz:10,bold:true},border:{top:medium,bottom:medium,left:medium,right:medium}});
  range(3,2,4,2,{fill:fill('C9DAF8'),font:{name:'Arial',sz:10,bold:true},border:{top:medium,bottom:medium,left:medium,right:medium}});
  for(let c=3;c<=14;c+=2){const idx=(c-3)/2;range(3,c,4,c+1,{fill:fill(idx%2===0?'FFF2CC':'CFE2F3'),font:{name:'Arial',sz:10,bold:true},border:{top:medium,bottom:medium,left:medium,right:medium}})}
  range(3,15,4,16,{fill:fill('D9EAD3'),font:{name:'Arial',sz:10,bold:true},border:{top:medium,bottom:medium,left:medium,right:medium}});
  for(let i=0;i<5;i++){const r=5+i*2,shade=i%2===1?'FCE5CD':'FFFFFF';range(r,1,r+1,16,{fill:fill(shade)});range(r,2,r,2,{font:{name:'Arial',sz:10,bold:true,color:{rgb:'0563C1'}}});range(r,15,r,16,{fill:fill('E2F0D9'),font:{name:'Arial',sz:10,bold:true,color:{rgb:'0563C1'}}});range(r+1,15,r+1,16,{fill:fill('E2F0D9'),font:{name:'Arial',sz:10,bold:true}});range(r,1,r+1,1,{font:{name:'Arial',sz:10,bold:true}});range(r,2,r+1,2,{font:{name:'Arial',sz:10,bold:true}})}
  range(15,1,15,16,{fill:fill('D9EAD3'),font:{name:'Arial',sz:10,bold:true},border:{top:medium,bottom:medium,left:edge,right:edge}});
  // Tres bloques inferiores y sus separaciones; las celdas combinadas conservan su estructura.
  for(const [c1,c2] of [[1,2],[5,6],[9,10]]){range(18,c1,20,c2,{fill:fill('FCE5CD'),font:{name:'Arial',sz:10,bold:true}});range(21,c1,23,c2,{fill:fill('FCE5CD'),font:{name:'Arial',sz:10,bold:true}})}
  for(const [c1,c2] of [[3,4],[7,8],[11,12]]){range(18,c1,20,c2,{fill:fill('FFFFFF'),font:{name:'Arial',sz:10,bold:true}});range(21,c1,23,c2,{fill:fill('FFFFFF'),font:{name:'Arial',sz:10,bold:true}})}
  if(masterCount>3){for(let i=3;i<masterCount;i++){const row=25+(i-3)*6;range(row,1,row+5,4,{});range(row,1,row+2,2,{fill:fill('FCE5CD'),font:{name:'Arial',sz:10,bold:true}});range(row,3,row+2,4,{fill:fill('FFFFFF'),font:{name:'Arial',sz:10,bold:true}});range(row+3,1,row+5,2,{fill:fill('FCE5CD'),font:{name:'Arial',sz:10,bold:true}});range(row+3,3,row+5,4,{fill:fill('FFFFFF'),font:{name:'Arial',sz:10,bold:true}})}}
  // Cada talla ocupa dos columnas combinadas; ambas deben tener ancho real para evitar separadores estrechos en Excel.
  ws['!cols']=[{wch:16},{wch:20.25},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5},{wch:9.5}];
  ws['!rows']=[{hpt:28},{hpt:24},{hpt:25},{hpt:10},...Array(10).fill({hpt:24}),{hpt:22},{hpt:12},{hpt:12},...Array(6).fill({hpt:24})];
}
function correasStyledPreview(ws){
  const html=XLSX.utils.sheet_to_html(ws,{header:'',footer:'',editable:false});
  const css=addr=>{const c=ws[addr],s=c?.s||{},parts=[];if(s.fill?.fgColor?.rgb)parts.push(`background-color:#${s.fill.fgColor.rgb.slice(-6)}`);if(s.font?.bold)parts.push('font-weight:700');if(s.font?.color?.rgb)parts.push(`color:#${s.font.color.rgb.slice(-6)}`);if(s.font?.sz)parts.push(`font-size:${s.font.sz}px`);if(s.alignment?.horizontal)parts.push(`text-align:${s.alignment.horizontal}`);if(s.alignment?.vertical)parts.push(`vertical-align:${s.alignment.vertical==='center'?'middle':s.alignment.vertical}`);parts.push('border:1px solid #222','padding:6px','white-space:normal');return parts.join(';')};
  return html.replace(/id="sjs-([A-Z]+[0-9]+)"/g,(match,addr)=>`id="sjs-${addr}" style="${css(addr)}"`);
}



// PLANTA: formato de 6 estaciones, 12 tallas seleccionables y cantidades manuales.
const PLANTA_KEY="kroki_produccion_planta_v1";
function getPlantaData(){try{return JSON.parse(localStorage.getItem(PLANTA_KEY)||"{}")}catch{return {}}}
function savePlantaData(data){localStorage.setItem(PLANTA_KEY,JSON.stringify(data))}
function plantaDefaults(program){
  const saved=getPlantaData()[program.id]||{},options=programSizes(program);
  const selections=Array.isArray(saved.sizeSelections)?saved.sizeSelections.slice(0,12):Array(12).fill("");
  while(selections.length<12)selections.push("");
  const colors=(program.colors||[]).slice(0,5);
  const totals=colors.map((_,i)=>Array.from({length:12},(_,j)=>saved.totals?.[i]?.[j]??""));
  return {startDate:saved.startDate??program.startDate??"",startShift:saved.startShift??"",endDate:saved.endDate??program.endDate??"",endShift:saved.endShift??"",sizeSelections:selections,totals,savedAt:saved.savedAt||null};
}
function renderPlantaEditor(program,host){
  const colors=(program.colors||[]).slice(0,5),state=plantaDefaults(program),options=programSizes(program);
  const esc=escapeHtml, fmt=v=>v===undefined||v===null||v===""?"":Number(v).toLocaleString("es-CO");
  const stationHeaders=Array.from({length:6},(_,i)=>`<th colspan="2" class="planta-station planta-station-${i+1}">ESTACIÓN ${i+1}</th>`).join("");
  const sizeHeaders=state.sizeSelections.map((z,j)=>`<th class="planta-size-head"><label class="planta-size-label">Talla ${j+1}<select data-planta-size="${j}" aria-label="Seleccionar talla ${j+1}"><option value="">Elegir</option>${options.map(o=>`<option value="${esc(o)}" ${String(o)===String(z)?"selected":""}>${esc(o)}</option>`).join("")}</select></label></th>`).join("");
  const rows=colors.map((c,i)=>`<tr class="planta-program-row"><th>PROGRAMACIÓN</th>${state.sizeSelections.map(()=>`<td class="planta-program-value">${esc(c.programming??"")}</td>`).join("")}<td class="planta-na">N/A</td></tr><tr class="planta-total-row"><th>${esc(c.name||`COLOR ${i+1}`)}</th>${state.sizeSelections.map((_,j)=>`<td><input type="number" min="0" step="1" inputmode="numeric" data-planta-color="${i}" data-planta-size="${j}" value="${esc(state.totals[i]?.[j]??"")}" aria-label="${esc(c.name||`Color ${i+1}`)} talla ${j+1}"></td>`).join("")}<td class="planta-color-total" data-planta-color-total="${i}">0</td></tr>`).join("");
  host.innerHTML=`<div class="capellada-editor planta-editor">
    <div class="capellada-editor-heading"><div><p class="eyebrow">FORMATO DE PRODUCCIÓN</p><h3>PLANTA</h3><p class="muted">${esc(program.reference)} · Lote ${esc(program.lot)}</p></div><span class="capellada-save-state" id="plantaSaveState-${esc(program.id)}">${state.savedAt?"Guardado":"Sin guardar"}</span></div>
    ${(program.colors||[]).length>5?'<p class="capellada-warning">La plantilla de Planta admite hasta 5 colores; se mostrarán los primeros cinco.</p>':""}
    <div class="capellada-meta-grid"><label>Fecha de inicio<input type="date" id="planta-start-date-${esc(program.id)}" value="${esc(state.startDate)}"></label><label>Turno<input type="text" id="planta-start-shift-${esc(program.id)}" placeholder="Ej. Mañana" value="${esc(state.startShift)}"></label><label>Fecha de finalización<input type="date" id="planta-end-date-${esc(program.id)}" value="${esc(state.endDate)}"></label><label>Turno<input type="text" id="planta-end-shift-${esc(program.id)}" placeholder="Ej. Tarde" value="${esc(state.endShift)}"></label></div>
    <div class="capellada-table-title"><div><strong>Registro de Planta por color y estación</strong><span>Las seis estaciones son fijas. Selecciona una talla en cada espacio; la programación del color se repetirá en todas las tallas.</span></div></div>
    <div class="table-scroll planta-table-scroll"><table class="capellada-entry-table planta-entry-table"><thead><tr><th rowspan="2">COLOR</th>${stationHeaders}<th rowspan="2">TOTAL</th></tr><tr>${sizeHeaders}</tr></thead><tbody>${rows}</tbody><tfoot><tr><th colspan="1">TOTAL POR TALLAS</th>${Array.from({length:12},(_,j)=>`<td data-planta-size-total="${j}">0</td>`).join("")}<td data-planta-grand-total>0</td></tr></tfoot></table></div>
    <div class="capellada-actions"><button class="button primary" type="button" id="savePlanta-${esc(program.id)}">Guardar registro</button><button class="button secondary" type="button" id="previewPlanta-${esc(program.id)}">Ver Excel</button><button class="button secondary" type="button" id="downloadPlanta-${esc(program.id)}">↓ Descargar Planta (.xlsx)</button><button class="button secondary" type="button" id="downloadPlantaSizes-${esc(program.id)}">↓ Descargar resumen por tallas (.xlsx)</button></div>
    <div class="capellada-preview" id="plantaPreview-${esc(program.id)}" hidden><div class="capellada-preview-heading"><strong>Visor del formato Excel</strong><span>Vista previa del registro actual</span></div><div class="preview-sheet-wrap" id="plantaPreviewContent-${esc(program.id)}"></div></div>
  </div>`;
  const collect=()=>({startDate:$(`planta-start-date-${program.id}`).value,startShift:$(`planta-start-shift-${program.id}`).value.trim(),endDate:$(`planta-end-date-${program.id}`).value,endShift:$(`planta-end-shift-${program.id}`).value.trim(),sizeSelections:[...host.querySelectorAll("select[data-planta-size]")].map(x=>x.value),totals:colors.map((_,i)=>Array.from({length:12},(_,j)=>host.querySelector(`[data-planta-color="${i}"][data-planta-size="${j}"]`)?.value??"")),savedAt:new Date().toISOString()});
  const updateTotals=()=>{const totals=colors.map((_,i)=>Array.from({length:12},(_,j)=>Number(host.querySelector(`[data-planta-color="${i}"][data-planta-size="${j}"]`)?.value)||0));totals.forEach((row,i)=>{const el=host.querySelector(`[data-planta-color-total="${i}"]`);if(el)el.textContent=row.reduce((a,b)=>a+b,0).toLocaleString("es-CO")});Array.from({length:12},(_,j)=>{const el=host.querySelector(`[data-planta-size-total="${j}"]`);if(el)el.textContent=totals.reduce((a,row)=>a+(row[j]||0),0).toLocaleString("es-CO")});const grand=totals.flat().reduce((a,b)=>a+b,0);host.querySelector("[data-planta-grand-total]").textContent=grand.toLocaleString("es-CO")};
  host.querySelectorAll("[data-planta-color]").forEach(el=>el.addEventListener("input",()=>{updateTotals();const badge=$(`plantaSaveState-${program.id}`);if(badge)badge.textContent="Sin guardar"}));
  host.querySelectorAll("[data-planta-size]").forEach(el=>el.addEventListener("change",()=>{const badge=$(`plantaSaveState-${program.id}`);if(badge)badge.textContent="Sin guardar"}));
  updateTotals();
  const save=()=>{const all=getPlantaData(),value=collect();all[program.id]=value;savePlantaData(all);const badge=$(`plantaSaveState-${program.id}`);if(badge)badge.textContent="Guardado automáticamente";return value};
  bindProductionAutosave(host,save,`plantaSaveState-${program.id}`);
  const pane=$(`plantaPreview-${program.id}`),previewButton=$(`previewPlanta-${program.id}`);
  const refreshPreview=async(value=collect())=>{$(`plantaPreviewContent-${program.id}`).innerHTML=renderPlantaPreview(getPrograms().find(x=>x.id===program.id)||program,value)};
  $(`savePlanta-${program.id}`).addEventListener("click",()=>{save();alert("Registro de Planta guardado para este lote.")});
  previewButton.addEventListener("click",async()=>{if(!pane.hidden){pane.hidden=true;previewButton.textContent="Ver Excel";return}try{const value=save();await refreshPreview(value);pane.hidden=false;previewButton.textContent="Ocultar Excel"}catch(err){console.error(err);alert("No se pudo generar el visor de Planta.")}});
  $(`downloadPlanta-${program.id}`).addEventListener("click",async()=>{const value=save();try{const wb=await buildPlantaWorkbook(program,value);writeProductionExcel(wb,formatDownloadName(program.reference,program.lot,"Planta"),{cellStyles:true})}catch(err){console.error(err);alert("No se pudo descargar el formato Planta. Revisa que la plantilla esté disponible.")}});
  $(`downloadPlantaSizes-${program.id}`).addEventListener("click",()=>{const value=save();try{const wb=buildPlantaSizesWorkbook(program,value);if(!wb) return;writeProductionExcel(wb,formatDownloadName(program.reference,program.lot,"Planta_por_tallas"),{cellStyles:true})}catch(err){console.error(err);alert("No se pudo descargar el resumen de Planta por tallas.")}});
}
function renderPlantaPreview(program,data){
  const esc=escapeHtml,colors=(program.colors||[]).slice(0,5),sizes=data.sizeSelections||Array(12).fill("");
  const fmt=v=>v===undefined||v===null||v===""?"":Number(v).toLocaleString("es-CO");
  const top=`<tr><th rowspan="2">COLOR</th>${Array.from({length:6},(_,i)=>`<th colspan="2">ESTACIÓN ${i+1}</th>`).join("")}<th rowspan="2">TOTAL</th></tr><tr>${sizes.map((s,i)=>`<th>${esc(s||"Sin elegir")}</th>`).join("")}</tr>`;
  const body=colors.map((c,i)=>{const vals=data.totals?.[i]||[];const total=vals.reduce((a,b)=>a+(Number(b)||0),0);return `<tr class="planta-program-row"><th>PROGRAMACIÓN</th>${sizes.map(()=>`<td>${esc(c.programming??"")}</td>`).join("")}<td class="na">N/A</td></tr><tr class="planta-total-row"><th>${esc(c.name||`COLOR ${i+1}`)}</th>${sizes.map((_,j)=>`<td>${esc(fmt(vals[j]))}</td>`).join("")}<td class="sum">${fmt(total)}</td></tr>`}).join("");
  const totals=sizes.map((_,j)=>colors.reduce((sum,_,i)=>sum+(Number(data.totals?.[i]?.[j])||0),0));
  return `<div class="cap-prev-sheet planta-preview-sheet"><h3>PLANTA - ${esc(program.reference||"")} - ${esc(program.lot||"")}</h3><div class="cap-prev-meta"><span>FECHA DE INICIO: ${esc(data.startDate||"")}</span><span>TURNO: ${esc(data.startShift||"")}</span><span>FECHA DE FINALIZACIÓN: ${esc(data.endDate||"")}</span><span>TURNO: ${esc(data.endShift||"")}</span></div><table><thead>${top}</thead><tbody>${body}</tbody><tfoot><tr><th>TOTAL POR TALLAS</th>${totals.map(v=>`<td>${fmt(v)}</td>`).join("")}<td>${fmt(totals.reduce((a,b)=>a+b,0))}</td></tr></tfoot></table></div>`;
}
async function buildPlantaWorkbook(program,data){
  program=getPrograms().find(x=>x.id===program.id)||program;
  if(!window.XLSX)throw Error("No está disponible la herramienta Excel");
  const response=await fetch("templates/04_3_PLANTA.xlsx");if(!response.ok)throw Error("No se encontró la plantilla Planta");
  const wb=XLSX.read(await response.arrayBuffer(),{type:"array",cellStyles:true}),ws=wb.Sheets[wb.SheetNames[0]],put=(cell,value)=>setCell(ws,cell,value),clear=cell=>put(cell,"");
  put("A1",`PLANTA - ${program.reference} - ${program.lot}`);
  put("A2",`FECHA DE INICIO: ${data.startDate||""}`);put("D2",`TURNO: ${data.startShift||""}`);put("G2",`FECHA DE FINALIZACIÓN: ${data.endDate||""}`);put("J2",`TURNO: ${data.endShift||""}`);
  const colors=(program.colors||[]).slice(0,5),selections=data.sizeSelections||Array(12).fill("");
  for(let j=0;j<12;j++){const col=XLSX.utils.encode_col(j+1);put(`${col}4`,selections[j]||`Talla ${j+1}`)}
  for(let i=0;i<5;i++){
    const programRow=5+i*2,actualRow=programRow+1;
    if(i<colors.length){
      put(`A${programRow}`,"PROGRAMACIÓN");put(`A${actualRow}`,colors[i].name||`COLOR ${i+1}`);
      const qty=colors[i].programming??"";
      for(let j=0;j<12;j++){const col=XLSX.utils.encode_col(j+1);if(qty!==""&&qty!==null)put(`${col}${programRow}`,Number.isFinite(Number(qty))?Number(qty):String(qty));else clear(`${col}${programRow}`);const v=data.totals?.[i]?.[j]??"";if(v!=="")put(`${col}${actualRow}`,Number(v));else clear(`${col}${actualRow}`)}
      put(`N${programRow}`,"N/A");put(`N${actualRow}`,(data.totals?.[i]||[]).reduce((a,b)=>a+(Number(b)||0),0));
    }else{
      for(let r of [programRow,actualRow])for(let c=1;c<=14;c++)clear(`${XLSX.utils.encode_col(c-1)}${r}`);
    }
  }
  for(let j=0;j<12;j++){const col=XLSX.utils.encode_col(j+1);put(`${col}15`,colors.reduce((sum,_,i)=>sum+(Number(data.totals?.[i]?.[j])||0),0))}
  put("N15",colors.reduce((sum,_,i)=>sum+(data.totals?.[i]||[]).reduce((a,b)=>a+(Number(b)||0),0),0));
  applyPlantaStyles(ws, colors.length);
  ws["!ref"]="A1:N15";
  ws["!cols"]=[{wch:22},{wch:11},{wch:11},{wch:11},{wch:11},{wch:11},{wch:11},{wch:11},{wch:11},{wch:11},{wch:11},{wch:11},{wch:11},{wch:12}];
  ws["!rows"]=[{hpt:30},{hpt:26},{hpt:25},{hpt:23},...Array(10).fill({hpt:23}),{hpt:25}];
  return wb;
}

// Exportación adicional de PLANTA: consolida las estaciones que comparten talla.
// No modifica el registro original ni la exportación tradicional por estaciones.
function buildPlantaSizesWorkbook(program,data){
  if(!window.XLSX)throw Error("No está disponible la herramienta Excel");
  const colors=(program.colors||[]).slice(0,5);
  const selections=(data.sizeSelections||[]).filter(v=>v!==""&&v!==null&&v!==undefined).map(String);
  const sizes=[...new Set(selections)].sort((a,b)=>{
    const n=v=>{const m=String(v).match(/^(\d+)(?:\/(\d+))?$/);return m?Number(m[1])+(m[2]?Number(m[2])/10:0):Number.POSITIVE_INFINITY};
    return n(a)-n(b)||a.localeCompare(b,"es",{numeric:true});
  });
  if(!sizes.length){alert("Selecciona al menos una talla en PLANTA para generar el resumen.");return null}
  const values=colors.map((_,i)=>sizes.map(size=>{
    let sum=0;
    (data.sizeSelections||[]).forEach((selected,j)=>{if(String(selected)===size)sum+=Number(data.totals?.[i]?.[j])||0});
    return sum;
  }));
  const lastCol=sizes.length+1, totalCol=lastCol+1;
  const aoa=[];
  aoa[0]=[`PLANTA POR TALLAS - ${program.reference||""} - LOTE ${program.lot||""}`];
  aoa[1]=[`FECHA DE INICIO: ${data.startDate||""}`,`TURNO: ${data.startShift||""}`,`FECHA DE FINALIZACIÓN: ${data.endDate||""}`,`TURNO: ${data.endShift||""}`];
  aoa[2]=[];
  aoa[3]=["COLOR",...sizes,"TOTAL"];
  colors.forEach((color,i)=>{
    const row=4+i*2;
    aoa[row]=["PROGRAMACIÓN",...sizes.map(()=>color.programming??""),"N/A"];
    aoa[row+1]=[color.name||`COLOR ${i+1}`,...values[i],values[i].reduce((a,b)=>a+b,0)];
  });
  const totals=sizes.map((_,j)=>values.reduce((sum,row)=>sum+(Number(row[j])||0),0));
  const footerRow=4+colors.length*2;
  aoa[footerRow]=["TOTAL POR TALLAS",...totals,totals.reduce((a,b)=>a+b,0)];
  const ws=XLSX.utils.aoa_to_sheet(aoa);
  const thin={style:"thin",color:{rgb:"B7C9C1"}},medium={style:"medium",color:{rgb:"52756B"}};
  const fill=rgb=>({patternType:"solid",fgColor:{rgb}});
  const base={font:{name:"Arial",sz:10,color:{rgb:"1F2933"}},alignment:{horizontal:"center",vertical:"center",wrapText:true},border:{top:thin,bottom:thin,left:thin,right:thin}};
  const set=(r,c,extra={})=>{const addr=XLSX.utils.encode_cell({r:r-1,c:c-1}),old=ws[addr]||{t:"s",v:""};ws[addr]={...old,s:{...base,...extra,border:extra.border||base.border}}};
  const range=(r1,c1,r2,c2,extra={})=>{for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++)set(r,c,extra)};
  range(1,1,footerRow+1,totalCol,{});
  range(1,1,1,totalCol,{fill:fill("E2F0EB"),font:{name:"Arial",sz:15,bold:true,color:{rgb:"145C50"}},border:{top:medium,bottom:medium,left:medium,right:medium}});
  range(2,1,2,totalCol,{font:{name:"Arial",sz:10,bold:true,color:{rgb:"40534D"}},alignment:{horizontal:"left",vertical:"center",wrapText:true}});
  range(4,1,4,totalCol,{fill:fill("D9EAD3"),font:{name:"Arial",sz:10,bold:true,color:{rgb:"20352F"}},border:{top:medium,bottom:medium,left:thin,right:thin}});
  for(let i=0;i<colors.length;i++){
    const pr=5+i*2,ar=pr+1,shade=i%2?"FCE5CD":"FFF2CC";
    range(pr,1,pr,totalCol,{fill:fill(shade),font:{name:"Arial",sz:9,bold:true,color:{rgb:"0563C1"}}});
    range(ar,1,ar,totalCol,{fill:fill("FFFFFF")});
    set(pr,1,{font:{name:"Arial",sz:9,bold:true,color:{rgb:"263B35"}}});
    set(ar,1,{font:{name:"Arial",sz:10,bold:true,color:{rgb:"263B35"}}});
    set(pr,totalCol,{fill:fill("EAF2E7"),font:{name:"Arial",sz:10,bold:true,color:{rgb:"0563C1"}}});
    set(ar,totalCol,{fill:fill("EAF2E7"),font:{name:"Arial",sz:10,bold:true}});
  }
  range(footerRow+1,1,footerRow+1,totalCol,{fill:fill("D9EAD3"),font:{name:"Arial",sz:10,bold:true},border:{top:medium,bottom:medium,left:thin,right:thin}});
  ws["!merges"]=[{s:{r:0,c:0},e:{r:0,c:totalCol-1}}];
  ws["!cols"]=[{wch:23},...sizes.map(()=>({wch:12})),{wch:14}];
  ws["!rows"]=[{hpt:30},{hpt:26},{hpt:8},{hpt:26},...Array(colors.length*2).fill({hpt:24}),{hpt:26}];
  ws["!ref"]=`A1:${XLSX.utils.encode_col(totalCol-1)}${footerRow+1}`;
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,"PLANTA POR TALLAS");return wb;
}

function applyPlantaStyles(ws,colorCount=5){
  const thin={style:"thin",color:{rgb:"1B1B1B"}},medium={style:"medium",color:{rgb:"1B1B1B"}};
  const fill=rgb=>({patternType:"solid",fgColor:{rgb}});
  const base={font:{name:"Arial",sz:10,color:{rgb:"111111"}},alignment:{horizontal:"center",vertical:"center",wrapText:true},border:{top:thin,bottom:thin,left:thin,right:thin}};
  const set=(addr,extra={})=>{const old=ws[addr]||{t:"s",v:""};ws[addr]={...old,s:{...base,...extra,border:extra.border||base.border}}};
  const range=(r1,c1,r2,c2,extra={})=>{for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++)set(XLSX.utils.encode_cell({r:r-1,c:c-1}),extra)};
  range(1,1,15,14,{});
  range(1,1,1,14,{fill:fill("FCE5CD"),font:{name:"Arial",sz:15,bold:true,color:{rgb:"1F4E79"}},alignment:{horizontal:"center",vertical:"center"},border:{top:medium,bottom:medium,left:medium,right:medium}});
  range(2,1,2,14,{font:{name:"Arial",sz:10,bold:true},alignment:{horizontal:"left",vertical:"center"},border:{top:thin,bottom:thin,left:thin,right:thin}});
  range(3,1,4,1,{fill:fill("CFE2F3"),font:{name:"Arial",sz:10,bold:true},border:{top:medium,bottom:medium,left:medium,right:medium}});
  for(let c=2;c<=13;c+=2){const station=(c-2)/2;range(3,c,3,c+1,{fill:fill(station%2===0?"FFF2CC":"CFE2F3"),font:{name:"Arial",sz:10,bold:true},border:{top:medium,bottom:medium,left:medium,right:medium}});range(4,c,4,c+1,{fill:fill(station%2===0?"FFF2CC":"CFE2F3"),font:{name:"Arial",sz:9,bold:true},border:{top:thin,bottom:medium,left:thin,right:thin}})}
  range(3,14,4,14,{fill:fill("D9EAD3"),font:{name:"Arial",sz:10,bold:true},border:{top:medium,bottom:medium,left:medium,right:medium}});
  for(let i=0;i<5;i++){const r=5+i*2,shade=i%2===1?"FCE5CD":"FFFFFF";range(r,1,r,14,{fill:fill(shade)});range(r+1,1,r+1,14,{fill:fill("FFFFFF")});range(r,1,r,1,{font:{name:"Arial",sz:9,bold:true,color:{rgb:"0563C1"}},alignment:{horizontal:"center",vertical:"center",wrapText:true}});range(r,2,r,13,{font:{name:"Arial",sz:10,bold:true,color:{rgb:"0563C1"}}});range(r,14,r,14,{fill:fill("E2F0D9"),font:{name:"Arial",sz:10,bold:true,color:{rgb:"0563C1"}}});range(r+1,1,r+1,1,{font:{name:"Arial",sz:10,bold:true}});range(r+1,14,r+1,14,{fill:fill("E2F0D9"),font:{name:"Arial",sz:10,bold:true}})}
  range(15,1,15,14,{fill:fill("D9EAD3"),font:{name:"Arial",sz:10,bold:true},border:{top:medium,bottom:medium,left:thin,right:thin}});
  for(let c=1;c<=14;c++){set(XLSX.utils.encode_cell({r:14,c:c-1}),{fill:fill("D9EAD3"),font:{name:"Arial",sz:10,bold:true},border:{top:medium,bottom:medium,left:thin,right:thin}})}
}



function applyPegueLineaStyles(ws){
  const thin={style:"thin",color:{rgb:"1B1B1B"}},medium={style:"medium",color:{rgb:"1B1B1B"}};
  const fill=rgb=>({patternType:"solid",fgColor:{rgb}});
  const base={font:{name:"Arial",sz:10,color:{rgb:"17212B"}},alignment:{horizontal:"center",vertical:"center",wrapText:true},border:{top:thin,bottom:thin,left:thin,right:thin}};
  const set=(r,c,extra={})=>{const addr=XLSX.utils.encode_cell({r:r-1,c:c-1}),old=ws[addr]||{t:"s",v:""};ws[addr]={...old,s:{...base,...extra,border:extra.border||base.border}}};
  const range=(r1,c1,r2,c2,extra={})=>{for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++)set(r,c,extra)};
  range(1,1,25,16,{});
  range(1,1,1,16,{fill:fill("FCE5CD"),font:{name:"Arial",sz:15,bold:true,color:{rgb:"1F4E79"}},alignment:{horizontal:"center",vertical:"center"},border:{top:medium,bottom:medium,left:medium,right:medium}});
  range(2,1,2,16,{fill:fill("FFFFFF"),font:{name:"Arial",sz:10,bold:true},alignment:{horizontal:"left",vertical:"center"},border:{top:thin,bottom:thin,left:thin,right:thin}});
  range(3,1,3,2,{fill:fill("CFE2F3"),font:{name:"Arial",sz:10,bold:true},border:{top:medium,bottom:medium,left:medium,right:medium}});
  for(let j=0;j<6;j++){const c=3+j*2,shade=j%2===0?"FFF2CC":"CFE2F3";range(3,c,3,c+1,{fill:fill(shade),font:{name:"Arial",sz:10,bold:true},border:{top:medium,bottom:medium,left:medium,right:medium}});}
  range(3,15,3,16,{fill:fill("D9EAD3"),font:{name:"Arial",sz:10,bold:true},border:{top:medium,bottom:medium,left:medium,right:medium}});
  for(let i=0;i<5;i++){
    const r=5+i*4,shade=i%2===1?"FCE5CD":"FFFFFF";
    range(r,1,r+3,16,{fill:fill(shade)});
    range(r,1,r+3,1,{fill:fill(shade),font:{name:"Arial",sz:10,bold:true},alignment:{horizontal:"center",vertical:"center",wrapText:true}});
    range(r,2,r+3,2,{font:{name:"Arial",sz:10,bold:true}});
    range(r,3,r,14,{fill:fill("EEEEEE"),font:{name:"Arial",sz:10,bold:true,color:{rgb:"0563C1"}}});
    range(r,15,r+3,16,{fill:fill("E2F0D9"),font:{name:"Arial",sz:10,bold:true},border:{top:thin,bottom:thin,left:thin,right:thin}});
    range(r+2,2,r+2,2,{font:{name:"Arial",sz:10,bold:true,color:{rgb:"C00000"}}});
    range(r+3,2,r+3,2,{font:{name:"Arial",sz:10,bold:true,color:{rgb:"38761D"}}});
    for(let c=1;c<=16;c++)set(r+3,c,{fill:fill(shade),border:{top:thin,bottom:medium,left:thin,right:thin}});
    for(let c=1;c<=16;c++)set(r,c,{fill:fill(shade),border:{top:medium,bottom:thin,left:thin,right:thin}});
  }
  range(25,1,25,16,{fill:fill("D9EAD3"),font:{name:"Arial",sz:10,bold:true},border:{top:medium,bottom:medium,left:thin,right:thin}});
  ws["!cols"]=[{wch:19},{wch:17},...Array(12).fill({wch:12}),{wch:12},{wch:12}];
  ws["!rows"]=[{hpt:32},{hpt:27},{hpt:27},{hpt:8},...Array(20).fill({hpt:24} )];
}

// PEGUE Y LINEA: las inyectadas se consolidan automáticamente desde Planta;
// averiados y buenos se capturan manualmente, de forma independiente.
const PEGUE_LINEA_KEYS={pegue:"kroki_produccion_pegue_v1",linea:"kroki_produccion_linea_v1"};
function getPegueLineaData(format){try{return JSON.parse(localStorage.getItem(PEGUE_LINEA_KEYS[format])||"{}")}catch{return {}}}
function savePegueLineaData(format,data){localStorage.setItem(PEGUE_LINEA_KEYS[format],JSON.stringify(data))}
function pegueLineaSource(program){
  const names=(program.colors||[]).slice(0,5);
  const unique=[...new Set(programSizes(program).map(String).filter(Boolean))];
  unique.sort((a,b)=>{const na=parseFloat(a),nb=parseFloat(b);return Number.isFinite(na)&&Number.isFinite(nb)?na-nb:a.localeCompare(b,"es",{numeric:true})});
  return {sizes:unique.slice(0,6),names};
}
// Planta permite seleccionar la misma talla en varias estaciones. Aquí se suman
// todas sus cantidades por color y talla, mostrando cada talla una sola vez.
function pegueLineaInjectedFromPlanta(program,source=pegueLineaSource(program)){
  const plant=getPlantaData()[program.id]||{},selections=plant.sizeSelections||[],totals=plant.totals||[];
  return source.names.map((_,i)=>source.sizes.map(size=>selections.reduce((sum,selected,slot)=>{
    if(String(selected)===String(size)) return sum+(Number(totals[i]?.[slot])||0);
    return sum;
  },0)));
}
function pegueLineaDefaults(program,format){
  const saved=getPegueLineaData(format)[program.id]||{},source=pegueLineaSource(program);
  const matrix=key=>source.names.map((_,i)=>source.sizes.map((_,j)=>saved[key]?.[i]?.[j]??""));
  return {startDate:saved.startDate??"",startShift:saved.startShift??"",endDate:saved.endDate??"",endShift:saved.endShift??"",injected:pegueLineaInjectedFromPlanta(program,source),defects:matrix("defects"),goods:matrix("goods"),savedAt:saved.savedAt||null};
}
function renderPegueLineaEditor(program,host,format){
  const title=format==="pegue"?"PEGUE":"LÍNEA",source=pegueLineaSource(program),state=pegueLineaDefaults(program,format),esc=escapeHtml;
  const colorRows=source.names.map((c,i)=>{
    const inj=state.injected[i]||[],def=state.defects[i]||[],good=state.goods[i]||[];
    const sum=row=>row.reduce((a,b)=>a+(Number(b)||0),0);
    return `<tr class="pl-row pl-program-row"><th rowspan="4">${esc(c.name||`COLOR ${i+1}`)}</th><th>PROGRAMACIÓN</th>${source.sizes.map(()=>`<td class="pl-program">${esc(c.programming??"")}</td>`).join("")}<td class="pl-na">N/A</td></tr>
    <tr class="pl-injected-row"><th>Inyectadas</th>${source.sizes.map((_,j)=>`<td data-pl-injected="${i}" data-pl-size="${j}">${(Number(inj[j])||0).toLocaleString("es-CO")}</td>`).join("")}<td data-pl-injected-total="${i}">${sum(inj).toLocaleString("es-CO")}</td></tr>
    <tr class="pl-defect-row"><th>Averiados</th>${source.sizes.map((_,j)=>`<td><input type="number" min="0" step="1" inputmode="numeric" data-pl-defect="${i}" data-pl-size="${j}" value="${esc(def[j]??"")}"></td>`).join("")}<td data-pl-defect-total="${i}">${sum(def).toLocaleString("es-CO")}</td></tr>
    <tr class="pl-good-row"><th>BUENOS</th>${source.sizes.map((_,j)=>`<td><input type="number" min="0" step="1" inputmode="numeric" data-pl-good="${i}" data-pl-size="${j}" value="${esc(good[j]??"")}"></td>`).join("")}<td data-pl-good-total="${i}">${sum(good).toLocaleString("es-CO")}</td></tr>`;
  }).join("");
  host.innerHTML=`<div class="capellada-editor pl-editor">
    <div class="capellada-editor-heading"><div><p class="eyebrow">FORMATO DE PRODUCCIÓN</p><h3>${title}</h3><p class="muted">${esc(program.reference)} · Lote ${esc(program.lot)}</p></div><span class="capellada-save-state" id="${format}SaveState-${esc(program.id)}">${state.savedAt?"Guardado":"Sin guardar"}</span></div>
    ${source.names.length>5||source.sizes.length>6?'<p class="capellada-warning">La plantilla admite hasta 5 colores y 6 tallas; se mostrarán los primeros espacios disponibles.</p>':""}
    <div class="capellada-meta-grid"><label>Fecha de inicio<input type="date" id="${format}-start-date-${esc(program.id)}" value="${esc(state.startDate)}"></label><label>Turno<input type="text" id="${format}-start-shift-${esc(program.id)}" value="${esc(state.startShift)}" placeholder="Ej. Mañana"></label><label>Fecha de finalización<input type="date" id="${format}-end-date-${esc(program.id)}" value="${esc(state.endDate)}"></label><label>Turno<input type="text" id="${format}-end-shift-${esc(program.id)}" value="${esc(state.endShift)}" placeholder="Ej. Tarde"></label></div>
    <div class="capellada-table-title"><div><strong>Registro por color y talla</strong><span>Las inyectadas se recuperan automáticamente de Planta. Averiados y buenos se registran manualmente y de forma independiente.</span></div></div>
    <div class="table-scroll capellada-table-scroll"><table class="capellada-entry-table pl-entry-table"><thead><tr><th>COLOR</th><th>CONCEPTO</th>${source.sizes.map(s=>`<th>${esc(s)}</th>`).join("")}<th>TOTAL</th></tr></thead><tbody>${colorRows}</tbody><tfoot><tr><th colspan="2">TOTAL POR TALLAS</th>${source.sizes.map((_,j)=>`<td data-pl-size-total="${j}">0</td>`).join("")}<td data-pl-grand-total>0</td></tr></tfoot></table></div>
    <div class="capellada-actions"><button class="button primary" type="button" id="save-${format}-${esc(program.id)}">Guardar registro</button><button class="button secondary" type="button" id="preview-${format}-${esc(program.id)}">Ver Excel</button><button class="button secondary" type="button" id="download-${format}-${esc(program.id)}">↓ Descargar ${title} (.xlsx)</button></div>
    <div class="capellada-preview" id="previewPane-${format}-${esc(program.id)}" hidden><div class="capellada-preview-heading"><strong>Visor del formato Excel</strong><span>Vista previa del registro actual</span></div><div class="preview-sheet-wrap" id="previewContent-${format}-${esc(program.id)}"></div></div>
  </div>`;
  const readMatrix=key=>source.names.map((_,i)=>source.sizes.map((_,j)=>host.querySelector(`[data-pl-${key}="${i}"][data-pl-size="${j}"]`)?.value??""));
  const collect=()=>({startDate:$(`${format}-start-date-${program.id}`).value,startShift:$(`${format}-start-shift-${program.id}`).value.trim(),endDate:$(`${format}-end-date-${program.id}`).value,endShift:$(`${format}-end-shift-${program.id}`).value.trim(),injected:pegueLineaInjectedFromPlanta(program,source),defects:readMatrix("defect"),goods:readMatrix("good"),savedAt:new Date().toISOString()});
  const update=()=>{
    const injected=pegueLineaInjectedFromPlanta(program,source).map(row=>row.map(v=>Number(v)||0));
    const defects=readMatrix("defect").map(row=>row.map(v=>Number(v)||0));
    const goods=readMatrix("good").map(row=>row.map(v=>Number(v)||0));
    source.names.forEach((_,i)=>{
      const total=row=>row.reduce((a,b)=>a+b,0);
      host.querySelector(`[data-pl-injected-total="${i}"]`).textContent=total(injected[i]).toLocaleString("es-CO");
      host.querySelector(`[data-pl-defect-total="${i}"]`).textContent=total(defects[i]).toLocaleString("es-CO");
      host.querySelector(`[data-pl-good-total="${i}"]`).textContent=total(goods[i]).toLocaleString("es-CO");
    });
    source.sizes.forEach((_,j)=>host.querySelector(`[data-pl-size-total="${j}"]`).textContent=goods.reduce((a,row)=>a+(row[j]||0),0).toLocaleString("es-CO"));
    host.querySelector("[data-pl-grand-total]").textContent=goods.flat().reduce((a,b)=>a+b,0).toLocaleString("es-CO");
  };
  host.querySelectorAll("[data-pl-defect],[data-pl-good]").forEach(el=>el.addEventListener("input",()=>{update();const b=$(`${format}SaveState-${program.id}`);if(b)b.textContent="Sin guardar"}));update();
  const save=()=>{const all=getPegueLineaData(format),v=collect();all[program.id]=v;savePegueLineaData(format,all);const b=$(`${format}SaveState-${program.id}`);if(b)b.textContent="Guardado automáticamente";return v};
  bindProductionAutosave(host,save,`${format}SaveState-${program.id}`);
  const pane=$(`previewPane-${format}-${program.id}`),pb=$(`preview-${format}-${program.id}`);
  $(`save-${format}-${program.id}`).addEventListener("click",()=>{save();alert(`Registro de ${title} guardado para este lote.`)});
  pb.addEventListener("click",async()=>{if(!pane.hidden){pane.hidden=true;pb.textContent="Ver Excel";return}try{const v=save();$(`previewContent-${format}-${program.id}`).innerHTML=renderPegueLineaPreview(program,v,format);pane.hidden=false;pb.textContent="Ocultar Excel"}catch(e){console.error(e);alert(`No se pudo generar el visor de ${title}.`)}});
  $(`download-${format}-${program.id}`).addEventListener("click",async()=>{const v=save();try{const wb=await buildPegueLineaWorkbook(program,v,format);writeProductionExcel(wb,formatDownloadName(program.reference,program.lot,title),{cellStyles:true})}catch(e){console.error(e);alert(`No se pudo descargar el formato ${title}.`)}});
}
function renderPegueLineaPreview(program,data,format){
  const title=format==="pegue"?"PEGUE":"LÍNEA",source=pegueLineaSource(program),esc=escapeHtml,defs=data.defects||[],injected=data.injected||[],goods=data.goods||[];
  const rows=source.names.map((c,i)=>{const inj=source.sizes.map((_,j)=>Number(injected[i]?.[j])||0),bad=source.sizes.map((_,j)=>Number(defs[i]?.[j])||0),good=source.sizes.map((_,j)=>Number(goods[i]?.[j])||0),sum=a=>a.reduce((x,y)=>x+(Number(y)||0),0);return `<tr class="pl-preview-program"><th rowspan="4">${esc(c.name||`COLOR ${i+1}`)}</th><th>PROGRAMACIÓN</th>${source.sizes.map(()=>`<td>${esc(c.programming??"")}</td>`).join("")}<td class="na">N/A</td></tr><tr><th>Inyectadas</th>${inj.map(v=>`<td>${v}</td>`).join("")}<td>${sum(inj)}</td></tr><tr><th>Averiados</th>${bad.map(v=>`<td>${v||""}</td>`).join("")}<td>${sum(bad)}</td></tr><tr><th>BUENOS</th>${good.map(v=>`<td>${v}</td>`).join("")}<td class="sum">${sum(good)}</td></tr>`}).join("");
  const bySize=source.sizes.map((_,j)=>source.names.reduce((sum,_,i)=>sum+(Number(goods[i]?.[j])||0),0));
  return `<div class="cap-prev-sheet pl-preview-sheet"><h3>${title} - ${esc(program.reference)} - ${esc(program.lot)}</h3><div class="cap-prev-meta"><span>FECHA DE INICIO: ${esc(data.startDate||"")}</span><span>TURNO: ${esc(data.startShift||"")}</span><span>FECHA DE FINALIZACIÓN: ${esc(data.endDate||"")}</span><span>TURNO: ${esc(data.endShift||"")}</span></div><table><thead><tr><th>COLOR</th><th>CONCEPTO</th>${source.sizes.map(s=>`<th>${esc(s)}</th>`).join("")}<th>TOTAL</th></tr></thead><tbody>${rows}</tbody><tfoot><tr><th colspan="2">TOTAL POR TALLAS</th>${bySize.map(v=>`<td>${v}</td>`).join("")}<td>${bySize.reduce((a,b)=>a+b,0)}</td></tr></tfoot></table></div>`;
}
async function buildPegueLineaWorkbook(program,data,format){
  const title=format==="pegue"?"PEGUE":"LÍNEA",path=format==="pegue"?"templates/05_4_PEGUE_1.xlsx":"templates/06_5_L_NEA.xlsx";
  const response=await fetch(path);if(!response.ok)throw Error("No se encontró la plantilla");
  const wb=XLSX.read(await response.arrayBuffer(),{type:"array",cellStyles:true}),ws=wb.Sheets[wb.SheetNames[0]],put=(cell,value)=>setCell(ws,cell,value),clear=cell=>put(cell,"");
  const source=pegueLineaSource(program),defs=data.defects||[],injected=data.injected||[],goods=data.goods||[],cols=["C","E","G","I","K","M"];
  put("A1",`${title} - ${program.reference} - ${program.lot}`);put("A2",`FECHA DE INICIO: ${data.startDate||""}`);put("D2",`TURNO: ${data.startShift||""}`);put("G2",`FECHA DE FINALIZACIÓN: ${data.endDate||""}`);put("J2",`TURNO: ${data.endShift||""}`);
  for(let j=0;j<6;j++)put(`${cols[j]}3`,source.sizes[j]||`TALLA ${j+1}`);
  for(let i=0;i<5;i++){
    const r=5+i*4,c=source.names[i],inj=source.sizes.map((_,j)=>Number(injected[i]?.[j])||0),bad=source.sizes.map((_,j)=>Number(defs[i]?.[j])||0),good=source.sizes.map((_,j)=>Number(goods[i]?.[j])||0);
    if(c){put(`A${r}`,c.name||`COLOR ${i+1}`);put(`B${r}`,"PROGRAMACIÓN");put(`O${r}`,"N/A");put(`B${r+1}`,"Inyectadas");put(`B${r+2}`,"Averiados");put(`B${r+3}`,"BUENOS");
      for(let j=0;j<6;j++){const col=cols[j];[inj[j],bad[j],good[j]].forEach((v,k)=>{if(j<source.sizes.length)put(`${col}${r+1+k}`,v);else clear(`${col}${r+1+k}`)});if(j<source.sizes.length)put(`${col}${r}`,Number(c.programming)||0);else clear(`${col}${r}`)}
      put(`O${r+1}`,inj.reduce((a,b)=>a+b,0));put(`O${r+2}`,bad.reduce((a,b)=>a+b,0));put(`O${r+3}`,good.reduce((a,b)=>a+b,0));
    }else{for(let rr=r;rr<r+4;rr++)for(const col of ["A","B",...cols,"O"])clear(`${col}${rr}`)}
  }
  for(let j=0;j<6;j++){const col=cols[j];put(`${col}25`,source.names.reduce((sum,_,i)=>sum+(Number(goods[i]?.[j])||0),0))}
  put("O25",source.names.reduce((sum,_,i)=>sum+source.sizes.reduce((subtotal,_,j)=>subtotal+(Number(goods[i]?.[j])||0),0),0));
  applyPegueLineaStyles(ws);ws["!ref"]="A1:P25";ws["!printArea"]="A1:P25";return wb;
}

// Descarga conjunta: reúne en un único libro Excel todos los formatos seleccionados del lote.
async function downloadAllProductionFormats(program,button){
  const originalText=button.textContent;
  button.disabled=true;button.textContent="Preparando Excel…";
  try{
    const latest=getPrograms().find(x=>x.id===program.id)||program;
    const selected=productionAreaFormats(latest);
    const jobs=[];
    for(const format of selected){
      if(format==="capellada"){
        const data=getCapelladaData()[latest.id]||capelladaDefaults(latest);
        jobs.push({name:"Capellada",build:()=>buildCapelladaWorkbook(latest,data)});
      }else if(format==="correas"){
        const data=getCorreasData()[latest.id]||correasDefaults(latest);
        jobs.push({name:"Correas",build:()=>buildCorreasWorkbook(latest,data)});
      }else if(format==="correasPlastisol"){
        const data=getCorreasPlastisolData()[latest.id]||plastisolDefaults(latest);
        jobs.push({name:"Correas Plastisol",build:()=>buildCorreasPlastisolWorkbook(latest,data)});
      }else if(format==="planta"){
        const data=getPlantaData()[latest.id]||plantaDefaults(latest);
        jobs.push({name:"Planta",build:()=>buildPlantaWorkbook(latest,data)});
      }else if(format==="pegue"||format==="linea"){
        const data=getPegueLineaData(format)[latest.id]||{};
        const name=format==="pegue"?"Pegue":"Linea";
        jobs.push({name,build:()=>buildPegueLineaWorkbook(latest,data,format)});
      }else if(format==="empaque_pegue"){
        jobs.push({name:"Empaque Pegue",build:()=>buildEmpaqueWorkbook(latest,"pegue")});
      }else if(format==="empaque_linea"){
        jobs.push({name:"Empaque Linea",build:()=>buildEmpaqueWorkbook(latest,"linea")});
      }
    }
    if(!jobs.length)throw Error("Este lote no tiene formatos compatibles para descargar.");
    const combined=XLSX.utils.book_new();
    for(const job of jobs){
      const sourceBook=await job.build();
      for(const sourceSheetName of sourceBook.SheetNames){
        const sourceSheet=sourceBook.Sheets[sourceSheetName];
        const desired=job.name;
        let sheetName=desired.slice(0,31),suffix=2;
        while(combined.SheetNames.includes(sheetName)){
          const ending=` (${suffix++})`;
          sheetName=desired.slice(0,31-ending.length)+ending;
        }
        XLSX.utils.book_append_sheet(combined,sourceSheet,sheetName);
      }
    }
    writeProductionExcel(combined,formatDownloadName(latest.reference,latest.lot,"Todos los formatos"),{cellStyles:true});
  }catch(error){
    console.error("Error al descargar todos los formatos:",error);
    alert(`No se pudo generar el Excel completo. ${error.message||"Verifica que los formatos y sus plantillas estén disponibles."}`);
  }finally{
    button.disabled=false;button.textContent=originalText;
  }
}

// EMPAQUE: recibe exclusivamente los BUENOS del formato de Pegue o Línea seleccionado.
function empaqueSource(program,sourceFormat){
  const source=pegueLineaSource(program),saved=getPegueLineaData(sourceFormat)[program.id]||{};
  const goods=source.names.map((_,i)=>source.sizes.map((_,j)=>Number(saved.goods?.[i]?.[j])||0));
  return {...source,goods,sourceSaved:!!saved.savedAt};
}
function empaqueTitle(sourceFormat){return sourceFormat==='pegue'?'EMPAQUE DE PEGUE':'EMPAQUE DE LÍNEA'}
function empaquePreviewHtml(program,sourceFormat){
  const src=empaqueSource(program,sourceFormat),title=empaqueTitle(sourceFormat),esc=escapeHtml;
  const rows=src.names.slice(0,5).map((c,i)=>{
    const goods=src.goods[i]||[],sum=goods.reduce((a,b)=>a+(Number(b)||0),0);
    return `<tr><th rowspan="2">${esc(c.name||`COLOR ${i+1}`)}</th><th>PROGRAMACIÓN</th>${src.sizes.slice(0,6).map(()=>`<td class="program">${esc(c.programming??'')}</td>`).join('')}<td class="na">N/A</td></tr><tr><th>TOTAL</th>${src.sizes.slice(0,6).map((_,j)=>`<td>${Number(goods[j])||0}</td>`).join('')}<td class="sum">${sum}</td></tr>`;
  }).join('');
  const bySize=src.sizes.slice(0,6).map((_,j)=>src.goods.reduce((sum,row)=>sum+(Number(row[j])||0),0));
  return `<div class="cap-prev-sheet pl-preview-sheet"><h3>${title} - ${esc(program.reference)} - ${esc(program.lot)}</h3><table><thead><tr><th>COLOR</th><th>CONCEPTO</th>${src.sizes.slice(0,6).map(z=>`<th>${esc(z)}</th>`).join('')}<th>TOTAL</th></tr></thead><tbody>${rows}</tbody><tfoot><tr><th colspan="2">TOTAL POR TALLAS</th>${bySize.map(v=>`<td>${v}</td>`).join('')}<td>${bySize.reduce((a,b)=>a+b,0)}</td></tr></tfoot></table></div>`;
}
function renderEmpaqueEditor(program,host,sourceFormat){
  const title=empaqueTitle(sourceFormat),src=empaqueSource(program,sourceFormat),esc=escapeHtml,id=`${sourceFormat}-${program.id}`;
  const total=src.goods.flat().reduce((a,b)=>a+(Number(b)||0),0);
  host.innerHTML=`<div class="capellada-editor pl-editor"><div class="capellada-editor-heading"><div><p class="eyebrow">FORMATO DE PRODUCCIÓN</p><h3>${title}</h3><p class="muted">${esc(program.reference)} · Lote ${esc(program.lot)}</p></div><span class="capellada-save-state">Automático</span></div>
  <p class="capellada-table-title"><strong>Información recibida de ${sourceFormat==='pegue'?'Pegue':'Línea'}</strong><span>Solo se trasladan los BUENOS. Colores, programación y tallas se recuperan automáticamente; no hay campos manuales.</span></p>
  ${!src.sourceSaved?'<p class="capellada-warning">Aún no hay un registro guardado de '+(sourceFormat==='pegue'?'Pegue':'Línea')+'. Se muestran los Buenos calculados con los datos disponibles.</p>':''}
  <div class="table-scroll capellada-table-scroll"><table class="capellada-entry-table pl-entry-table"><thead><tr><th>COLOR</th><th>CONCEPTO</th>${src.sizes.slice(0,6).map(z=>`<th>${esc(z)}</th>`).join('')}<th>TOTAL</th></tr></thead><tbody>${src.names.slice(0,5).map((c,i)=>`<tr><th rowspan="2">${esc(c.name||`COLOR ${i+1}`)}</th><th>PROGRAMACIÓN</th>${src.sizes.slice(0,6).map(()=>`<td class="pl-program">${esc(c.programming??'')}</td>`).join('')}<td class="pl-na">N/A</td></tr><tr><th>TOTAL</th>${src.sizes.slice(0,6).map((_,j)=>`<td>${Number(src.goods[i]?.[j])||0}</td>`).join('')}<td>${src.goods[i].reduce((a,b)=>a+(Number(b)||0),0)}</td></tr>`).join('')}</tbody><tfoot><tr><th colspan="2">TOTAL POR TALLAS</th>${src.sizes.slice(0,6).map((_,j)=>`<td>${src.goods.reduce((sum,row)=>sum+(Number(row[j])||0),0)}</td>`).join('')}<td>${total}</td></tr></tfoot></table></div>
  <div class="capellada-actions"><button class="button secondary" type="button" id="refresh-empaque-${id}">↻ Actualizar datos</button><button class="button secondary" type="button" id="preview-empaque-${id}">Ver Excel</button><button class="button primary" type="button" id="download-empaque-${id}">↓ Descargar ${title} (.xlsx)</button></div>
  <div class="capellada-preview" id="preview-empaque-pane-${id}" hidden><div class="capellada-preview-heading"><strong>Visor del formato Excel</strong><span>Vista previa de los Buenos actuales</span></div><div class="preview-sheet-wrap" id="preview-empaque-content-${id}">${empaquePreviewHtml(program,sourceFormat)}</div></div></div>`;
  $(`refresh-empaque-${id}`).addEventListener('click',()=>renderEmpaqueEditor(program,host,sourceFormat));
  const pane=$(`preview-empaque-pane-${id}`),previewButton=$(`preview-empaque-${id}`);
  previewButton.addEventListener('click',()=>{pane.hidden=!pane.hidden;previewButton.textContent=pane.hidden?'Ver Excel':'Ocultar Excel';if(!pane.hidden)$(`preview-empaque-content-${id}`).innerHTML=empaquePreviewHtml(program,sourceFormat)});
  $(`download-empaque-${id}`).addEventListener('click',async()=>{try{const wb=await buildEmpaqueWorkbook(program,sourceFormat);writeProductionExcel(wb,formatDownloadName(program.reference,program.lot,title),{cellStyles:true})}catch(e){console.error(e);alert('No se pudo descargar el formato de Empaque. Comprueba la plantilla.') }});
}
async function buildEmpaqueWorkbook(program,sourceFormat){
  const response=await fetch('templates/07_6_EMPAQUE.xlsx');if(!response.ok)throw Error('No se encontró la plantilla de Empaque');
  const wb=XLSX.read(await response.arrayBuffer(),{type:'array',cellStyles:true}),ws=wb.Sheets[wb.SheetNames[0]],src=empaqueSource(program,sourceFormat),title=empaqueTitle(sourceFormat),cols=['C','E','G','I','K','M'];
  const put=(cell,value)=>setCell(ws,cell,value),clear=cell=>{if(ws[cell]){ws[cell].v='';ws[cell].w='';ws[cell].t='s'}};
  put('A1',`${title} - ${program.reference} - ${program.lot}`);
  for(let j=0;j<6;j++)put(`${cols[j]}3`,src.sizes[j]||`TALLA ${j+1}`);
  for(let i=0;i<5;i++){
    const row=5+i*2,color=src.names[i],goods=src.goods[i]||[];
    if(color){put(`A${row}`,color.name||`COLOR ${i+1}`);put(`B${row}`,'PROGRAMACIÓN');put(`O${row}`,'N/A');put(`B${row+1}`,'TOTAL');
      for(let j=0;j<6;j++){const col=cols[j];if(j<src.sizes.length){put(`${col}${row}`,Number(color.programming)||0);put(`${col}${row+1}`,Number(goods[j])||0)}else{clear(`${col}${row}`);clear(`${col}${row+1}`)}}
      put(`O${row+1}`,goods.reduce((a,b)=>a+(Number(b)||0),0));
    }else{for(let rr=row;rr<=row+1;rr++)for(const col of ['A','B',...cols,'O'])clear(`${col}${rr}`)}
  }
  for(let j=0;j<6;j++)put(`${cols[j]}15`,src.names.reduce((sum,_,i)=>sum+(Number(src.goods[i]?.[j])||0),0));
  put('O15',src.goods.flat().reduce((sum,v)=>sum+(Number(v)||0),0));

  // Presentación del Excel de Empaque: limpia, legible y consistente
  // con el formato original. No modifica los valores ni los cálculos.
  const styleCell=(address,style)=>{
    if(!ws[address]) ws[address]={t:'s',v:''};
    ws[address].s={...(ws[address].s||{}),...style};
  };
  const navy='1F4E78', peach='FCE5CD', white='FFFFFF', line='7F9DB9';
  const border=(color=line,weight='thin')=>({style:weight,color:{rgb:color}});
  for(let r=1;r<=15;r++){
    for(let c=0;c<16;c++){
      const address=XLSX.utils.encode_cell({r:r-1,c});
      styleCell(address,{alignment:{vertical:'center',wrapText:true}});
    }
  }
  // Título principal
  for(let c=0;c<16;c++){
    styleCell(XLSX.utils.encode_cell({r:0,c}),{
      fill:{patternType:'solid',fgColor:{rgb:peach}},
      font:{name:'Arial',sz:13,bold:true,color:{rgb:navy}},
      alignment:{horizontal:'center',vertical:'center'},
      border:{bottom:border(navy,'medium')}
    });
  }
  // Encabezados de tallas y total
  for(let c=0;c<16;c++){
    styleCell(XLSX.utils.encode_cell({r:2,c}),{
      fill:{patternType:'solid',fgColor:{rgb:navy}},
      font:{name:'Arial',sz:10,bold:true,color:{rgb:white}},
      alignment:{horizontal:'center',vertical:'center',wrapText:true},
      border:{top:border(navy,'medium'),bottom:border(navy,'medium')}
    });
  }
  // Secciones por color: fondo blanco y divisiones claras
  for(let r=5;r<=14;r++){
    for(let c=0;c<16;c++){
      styleCell(XLSX.utils.encode_cell({r:r-1,c}),{
        font:{name:'Arial',sz:10,color:{rgb:'222222'}},
        alignment:{horizontal:c===0||c===1?'left':'center',vertical:'center'},
        border:{bottom:border('D9E2F3','thin')}
      });
    }
  }
  for(let r=5;r<=13;r+=2){
    for(let c=0;c<16;c++){
      styleCell(XLSX.utils.encode_cell({r:r-1,c}),{
        border:{top:border(navy,'medium')}
      });
    }
    styleCell(`A${r}`,{font:{name:'Arial',sz:10,bold:true,color:{rgb:navy}}});
    styleCell(`B${r}`,{font:{name:'Arial',sz:10,bold:true,color:{rgb:navy}}});
    styleCell(`B${r+1}`,{font:{name:'Arial',sz:10,bold:true,color:{rgb:navy}}});
  }
  // Totales por color destacados sin cambiar el fondo blanco
  for(let r=6;r<=14;r+=2){
    for(let c=0;c<16;c++){
      styleCell(XLSX.utils.encode_cell({r:r-1,c}),{
        font:{name:'Arial',sz:10,bold:true,color:{rgb:'222222'}},
        border:{bottom:border(navy,'medium')}
      });
    }
  }
  // Total general
  for(let c=0;c<16;c++){
    styleCell(XLSX.utils.encode_cell({r:14,c}),{
      fill:{patternType:'solid',fgColor:{rgb:white}},
      font:{name:'Arial',sz:10,bold:true,color:{rgb:navy}},
      alignment:{horizontal:'center',vertical:'center'},
      border:{top:border(navy,'medium'),bottom:border(navy,'medium')}
    });
  }
  styleCell('A15',{alignment:{horizontal:'left',vertical:'center'}});
  ws['!rows']=ws['!rows']||[];
  ws['!rows'][0]={...(ws['!rows'][0]||{}),hpt:30};
  ws['!rows'][2]={...(ws['!rows'][2]||{}),hpt:28};
  for(let r=4;r<=13;r++)ws['!rows'][r]={...(ws['!rows'][r]||{}),hpt:24};
  ws['!rows'][14]={...(ws['!rows'][14]||{}),hpt:27};
  ws['!ref']='A1:P15';ws['!printArea']='A1:P15';
  ws['!pageSetup']={...(ws['!pageSetup']||{}),orientation:'landscape',fitToWidth:1,fitToHeight:1};
  ws['!margins']={left:0.25,right:0.25,top:0.5,bottom:0.5,header:0.2,footer:0.2};
  return wb;
}

// REGISTRO DE OPERARIOS: cada programación tiene su propio registro local.
const OPERARIOS_KEY="kroki_registros_operarios_v1";
const OPERARIOS_DRAFT_KEY="kroki_registros_operarios_drafts_v1";
let activeOperariosProgramId=null;
function getOperariosDrafts(){try{return JSON.parse(localStorage.getItem(OPERARIOS_DRAFT_KEY)||"{}")}catch{return {}}}
function saveOperariosDrafts(data){localStorage.setItem(OPERARIOS_DRAFT_KEY,JSON.stringify(data))}
function getOperariosData(){try{return JSON.parse(localStorage.getItem(OPERARIOS_KEY)||"{}")}catch{return {}}}
function saveOperariosData(data){localStorage.setItem(OPERARIOS_KEY,JSON.stringify(data))}
function programSizes(p){return String(p.sizes||"").split(/[,;\s]+/).map(x=>x.trim()).filter(Boolean)}
function ensureOperariosLot(p){const data=getOperariosData();if(!data[p.id])data[p.id]={reference:p.reference,lot:p.lot,entries:[]};else{data[p.id].reference=p.reference;data[p.id].lot=p.lot;}saveOperariosData(data)}
function renderOperariosLots(){
  const list=$("operariosLotList");
  const detail=$("operariosDetail");
  const lots=getPrograms().sort((a,b)=>(b.updatedAt||"").localeCompare(a.updatedAt||""));
  const data=getOperariosData();
  list.innerHTML=lots.length?lots.map(p=>{const count=(data[p.id]?.entries||[]).length;const isOpen=activeOperariosProgramId===p.id;return `<div class="operarios-lot-row ${isOpen?"operarios-lot-row-open":""}" role="button" tabindex="0" aria-expanded="${isOpen}" data-operarios-lot="${escapeHtml(p.id)}"><span><strong>${escapeHtml(p.reference)} - ${escapeHtml(p.lot)}</strong><small>${escapeHtml(programSizes(p).join(", ")||"Sin tallas") } · ${(p.colors||[]).length} colores · ${count} registro(s)</small></span><span class="operarios-lot-hint">${isOpen?"Cerrar registro ↑":"Abrir registro →"}</span></div>`}).join(""):'<div class="empty-lots"><strong>Aún no hay programaciones</strong><span>Primero crea y guarda un lote en Programación.</span></div>';
  list.querySelectorAll("[data-operarios-lot]").forEach(card=>{
    const toggle=()=>{const id=card.dataset.operariosLot;if(activeOperariosProgramId===id){activeOperariosProgramId=null;const detail=$("operariosDetail");detail.hidden=true;renderOperariosLots();}else{openOperariosLot(id);}};
    card.addEventListener("click",toggle);
    card.addEventListener("keydown",event=>{if(event.key==="Enter"||event.key===" "){event.preventDefault();toggle();}});
  });
  if(activeOperariosProgramId){
    const activeButton=[...list.querySelectorAll("[data-operarios-lot]")].find(b=>b.dataset.operariosLot===activeOperariosProgramId);
    if(activeButton){activeButton.insertAdjacentElement("afterend",detail);}
    else{activeOperariosProgramId=null;list.insertAdjacentElement("afterend",detail);detail.hidden=true;}
  }else{
    list.insertAdjacentElement("afterend",detail);
  }
}
function openOperariosLot(id){const p=getPrograms().find(x=>x.id===id);if(!p)return;ensureOperariosLot(p);activeOperariosProgramId=id;renderOperariosLots();const detail=$("operariosDetail");detail.hidden=false;const sizes=programSizes(p),colors=(p.colors||[]).map(c=>c.name).filter(Boolean);detail.innerHTML=`<div class="operarios-detail-head"><div><p class="eyebrow">${escapeHtml(p.reference)}</p><h2>LOTE ${escapeHtml(p.lot)}</h2><p class="muted">Tallas: ${escapeHtml(sizes.join(", ")||"No definidas")} · Colores: ${escapeHtml(colors.join(", ")||"No definidos")}</p></div></div>
<div class="operarios-form"><h3>Agregar operario a la tabla</h3><div class="operarios-fields"><label>Fecha<input type="date" id="opDate" value="${new Date().toISOString().slice(0,10)}"></label><label>Turno<select id="opShift"><option>MAÑANA</option><option>TARDE</option><option>NOCHE</option></select></label><label>Color<select id="opColor">${colors.map(c=>`<option>${escapeHtml(c)}</option>`).join("")}</select></label><label class="operator-name-field">Nombre del operario<input id="opName" type="text" placeholder="Nombre y apellido" autocomplete="off"></label></div>
<div class="table-scroll"><table class="operarios-input-table"><thead><tr><th>Talla</th><th>Inyectadas (INT)</th><th>Malas</th><th>Buenas (auto.)</th></tr></thead><tbody id="operariosSizeInputs">${sizes.map((z,i)=>`<tr data-size-row="${escapeHtml(z)}"><th>${escapeHtml(z)}</th><td><input type="number" min="0" step="1" value="0" data-size="${escapeHtml(z)}" data-kind="injected"></td><td><input type="number" min="0" step="1" value="0" data-size="${escapeHtml(z)}" data-kind="bad"></td><td class="good-value" data-good="${escapeHtml(z)}">0</td></tr>`).join("")}</tbody></table></div>
<div class="operarios-form-actions"><button class="button primary" id="addOperarioEntry" type="button">＋ Agregar operario a la tabla</button><button class="button secondary" id="clearOperarioForm" type="button">Limpiar campos</button></div><p class="library-footnote">Las buenas se calculan automáticamente: inyectadas menos malas. Las cantidades malas no pueden superar las inyectadas.</p></div>
<div class="operarios-accumulated"><div class="operarios-detail-head"><h3>Registros acumulados</h3><button class="text-danger" id="clearOperariosEntries" type="button">Eliminar todos</button></div><div class="table-scroll" id="operariosAccumulated"></div><div class="operarios-export"><span>Un solo archivo para toda la producción del lote</span><button class="button primary" id="downloadOperariosExcel" type="button">↓ Descargar Excel (.xlsx)</button></div></div>`;
const savedDraft=getOperariosDrafts()[id];
if(savedDraft){
  $("opDate").value=savedDraft.date||$("opDate").value;
  $("opShift").value=savedDraft.shift||$("opShift").value;
  $("opColor").value=savedDraft.color||$("opColor").value;
  $("opName").value=savedDraft.operator||"";
  sizes.forEach(size=>{const row=[...$("operariosSizeInputs").querySelectorAll("tr")].find(x=>x.dataset.sizeRow===size);if(!row)return;row.querySelector('[data-kind="injected"]').value=savedDraft.quantities?.[size]?.injected??0;row.querySelector('[data-kind="bad"]').value=savedDraft.quantities?.[size]?.bad??0;const injected=Number(row.querySelector('[data-kind="injected"]').value)||0,bad=Number(row.querySelector('[data-kind="bad"]').value)||0;row.querySelector(`[data-good="${CSS.escape(size)}"]`).textContent=Math.max(0,injected-bad);});
}
const persistOperariosDraft=()=>{const quantities={};sizes.forEach(size=>{const row=[...$("operariosSizeInputs").querySelectorAll("tr")].find(x=>x.dataset.sizeRow===size);if(row)quantities[size]={injected:row.querySelector('[data-kind="injected"]').value,bad:row.querySelector('[data-kind="bad"]').value};});const drafts=getOperariosDrafts();drafts[id]={date:$("opDate").value,shift:$("opShift").value,color:$("opColor").value,operator:$("opName").value,quantities};saveOperariosDrafts(drafts);};
["opDate","opShift","opColor","opName"].forEach(fieldId=>$(fieldId).addEventListener("input",persistOperariosDraft));
["opDate","opShift","opColor"].forEach(fieldId=>$(fieldId).addEventListener("change",persistOperariosDraft));
$("operariosSizeInputs").addEventListener("input",persistOperariosDraft);

$("operariosSizeInputs").addEventListener("input",e=>{const el=e.target;if(!el.matches("input"))return;const size=el.dataset.size;const row=el.closest("tr");const iny=Number(row.querySelector('[data-kind="injected"]').value)||0;const bad=Number(row.querySelector('[data-kind="bad"]').value)||0;row.querySelector(`[data-good="${CSS.escape(size)}"]`).textContent=Math.max(0,iny-bad);});
$("addOperarioEntry").addEventListener("click",addOperarioEntry);$("clearOperarioForm").addEventListener("click",clearOperarioForm);$("clearOperariosEntries").addEventListener("click",clearOperariosEntries);$("downloadOperariosExcel").addEventListener("click",()=>downloadOperariosExcel(p).catch(e=>{console.error(e);alert("No se pudo generar el Excel. Revisa la plantilla y vuelve a intentar.")}));renderOperariosEntries(p);
}
function clearOperarioForm(){[...document.querySelectorAll("#operariosSizeInputs input")].forEach(x=>x.value=0);document.querySelectorAll("#operariosSizeInputs .good-value").forEach(x=>x.textContent="0");$("opName").value="";if(activeOperariosProgramId){const drafts=getOperariosDrafts();delete drafts[activeOperariosProgramId];saveOperariosDrafts(drafts);}$("opName").focus();}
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
  writeProductionExcel(wb,formatDownloadName(p.reference,p.lot,"Registro de Operarios"),{cellStyles:true});
}
$("operariosBack").addEventListener("click",showHome);

// REGISTRO DE OPERARIOS TPU: módulo informativo independiente del registro por lote de Planta.
const TPU_OPERARIOS_KEY = "kroki_registros_operarios_tpu_v1";
function getTpuData(){try{const value=JSON.parse(localStorage.getItem(TPU_OPERARIOS_KEY)||"{}");return value&&typeof value==="object"&&!Array.isArray(value)?value:{};}catch{return {};}}
function saveTpuData(data){localStorage.setItem(TPU_OPERARIOS_KEY,JSON.stringify(data));}
function tpuDisplayNumber(value){const number=Number(value)||0;return number===0?"-":number;}
function getTpuOperators(){const data=getTpuData(),saved=data._operators;let names=[];if(Array.isArray(saved))names=[...saved];else if(saved&&typeof saved==="object")Object.values(saved).forEach(list=>{if(Array.isArray(list))names.push(...list);});if(!Array.isArray(saved))Object.values(data).forEach(item=>{if(item&&item.id&&Array.isArray(item.sizes)&&item.operator)names.push(item.operator);});const seen=new Set();return names.map(name=>String(name||"").trim()).filter(name=>{const key=name.toLocaleLowerCase("es");if(!key||seen.has(key))return false;seen.add(key);return true;});}
function renderTpuOperatorOptions(){const select=$("tpuOperator"),names=getTpuOperators(),selected=select.value;select.disabled=false;select.innerHTML='<option value="">Seleccionar operario</option>'+names.map(name=>`<option value="${escapeHtml(name)}">${escapeHtml(name)}</option>`).join("");if(names.includes(selected))select.value=selected;if(!names.length){select.innerHTML='<option value="">Agrega primero un operario</option>';select.disabled=true;}}
function renderTpuOperatorList(){const host=$("tpuOperatorList");if(!host)return;const names=getTpuOperators();host.innerHTML=names.length?names.map((name,index)=>`<div class="tpu-operator-list-item"><span><b>${index+1}.</b> ${escapeHtml(name)}</span><button type="button" class="text-danger" data-remove-tpu-operator="${escapeHtml(name)}">Quitar</button></div>`).join(""):'<p class="muted">Todavía no hay operarios agregados.</p>';host.querySelectorAll("[data-remove-tpu-operator]").forEach(button=>button.addEventListener("click",()=>{const target=button.dataset.removeTpuOperator;const data=getTpuData();data._operators=getTpuOperators().filter(name=>name.toLocaleLowerCase("es")!==target.toLocaleLowerCase("es"));saveTpuData(data);renderTpuOperatorList();renderTpuOperatorOptions();}));}
function openTpuOperatorsManager(){renderTpuOperatorList();$("newTpuOperatorName").value="";$("tpuOperatorsManager").hidden=false;}
function addTpuOperator(){const input=$("newTpuOperatorName"),name=input.value.trim();if(!name){alert("Escribe el nombre del operario.");input.focus();return;}const names=getTpuOperators();if(names.some(item=>item.toLocaleLowerCase("es")===name.toLocaleLowerCase("es"))){alert("Ese operario ya está registrado.");input.focus();return;}const data=getTpuData();data._operators=[...names,name];saveTpuData(data);input.value="";renderTpuOperatorList();renderTpuOperatorOptions();input.focus();}
function clearTpuForm(){["tpuReference","tpuColor","tpuOperator","tpuShift"].forEach(id=>$(id).value="");renderTpuOperatorOptions();$("tpuDate").value=new Date().toISOString().slice(0,10);$("tpuSizeRows").querySelectorAll("tr").forEach((row,i)=>{row.querySelector('[data-tpu-field="size"]').value="";row.querySelector('[data-tpu-field="injected"]').value="0";row.querySelector('[data-tpu-field="bad"]').value="0";row.querySelector(`[data-tpu-good="${i}"]`).textContent="-";});$("tpuReference").focus();}
function renderTpuEntries(){
  const host=$("tpuAccumulated");if(!host)return;
  const shiftOrder={"MAÑANA":0,"MANANA":0,"TARDE":1,"NOCHE":2};
  const entries=Object.values(getTpuData()).filter(item=>item&&item.id&&Array.isArray(item.sizes)).sort((a,b)=>{
    const dateCompare=String(a.date||"").localeCompare(String(b.date||""));
    if(dateCompare!==0)return dateCompare;
    const shiftA=shiftOrder[String(a.shift||"").trim().toLocaleUpperCase("es")]??99;
    const shiftB=shiftOrder[String(b.shift||"").trim().toLocaleUpperCase("es")]??99;
    if(shiftA!==shiftB)return shiftA-shiftB;
    return String(a.createdAt||"").localeCompare(String(b.createdAt||""));
  });
  if(!entries.length){host.innerHTML='<p class="muted">Todavía no hay registros TPU.</p>';return;}
  const sizes=[];entries.forEach(entry=>(entry.sizes||[]).forEach(item=>{const size=String(item.size||"").trim();if(size&&!sizes.includes(size))sizes.push(size);}));
  sizes.sort((a,b)=>a.localeCompare(b,"es",{numeric:true,sensitivity:"base"}));
  const sizeHeaders=sizes.map(size=>`<th class="tpu-size-group" colspan="3">${escapeHtml(size)}</th>`).join("");
  const subHeaders=sizes.map(()=>'<th class="tpu-subhead">INY</th><th class="tpu-subhead">BUENO</th><th class="tpu-subhead">MALO</th>').join("");
  const mainTable=`<div class="tpu-general-export"><span>Descarga todos los registros y el rendimiento individual de cada operario.</span><button type="button" class="button primary" id="downloadTpuGeneralExcel">↓ Descargar Excel general (.xlsx)</button></div><div class="tpu-table-scroll"><table class="operarios-output-table tpu-output-table"><thead><tr><th class="tpu-meta-group" colspan="6">DATOS DEL REGISTRO</th>${sizeHeaders}<th class="tpu-action-head" rowspan="2">Acción</th></tr><tr><th>N.º</th><th>Fecha</th><th>Turno</th><th>Operario</th><th>Referencia</th><th>Color</th>${subHeaders}</tr></thead><tbody>${entries.map((entry,index)=>{const bySize={};(entry.sizes||[]).forEach(item=>{bySize[item.size]={injected:item.injected,good:item.good,bad:item.bad};});return `<tr><td>${index+1}</td><td>${escapeHtml(entry.date||"")}</td><td>${escapeHtml(entry.shift||"")}</td><td>${escapeHtml(entry.operator||"")}</td><td>${escapeHtml(entry.reference||"")}</td><td>${escapeHtml(entry.color||"")}</td>${sizes.map(size=>{const q=bySize[size]||{};return `<td>${tpuDisplayNumber(q.injected)}</td><td>${tpuDisplayNumber(q.good)}</td><td class="tpu-size-end">${tpuDisplayNumber(q.bad)}</td>`;}).join("")}<td><button type="button" class="text-danger" data-delete-tpu="${escapeHtml(entry.id)}">Eliminar</button></td></tr>`;}).join("")}</tbody></table></div>`;

  // Resumen por operario: conserva cada registro individual para mostrar N.º, fecha y turno.
  const operatorGroups=new Map();
  entries.forEach(entry=>{
    const operator=String(entry.operator||"Sin nombre").trim()||"Sin nombre";
    const key=operator.toLocaleLowerCase("es");
    if(!operatorGroups.has(key))operatorGroups.set(key,{name:operator,entries:[]});
    operatorGroups.get(key).entries.push(entry);
  });
  const summaries=[...operatorGroups.values()].map(group=>{
    const sizeTotals={};sizes.forEach(size=>sizeTotals[size]={injected:0,good:0,bad:0});
    const grand={injected:0,good:0,bad:0};
    group.entries.forEach(entry=>(entry.sizes||[]).forEach(item=>{
      const size=String(item.size||"").trim();if(!size)return;
      if(!sizeTotals[size])sizeTotals[size]={injected:0,good:0,bad:0};
      sizeTotals[size].injected+=Number(item.injected)||0;
      sizeTotals[size].good+=Number(item.good)||0;
      sizeTotals[size].bad+=Number(item.bad)||0;
      grand.injected+=Number(item.injected)||0;
      grand.good+=Number(item.good)||0;
      grand.bad+=Number(item.bad)||0;
    }));
    const refs=new Set(group.entries.map(entry=>`${String(entry.reference||"").trim().toLocaleLowerCase("es")}||${String(entry.color||"").trim().toLocaleLowerCase("es")}`));
    return {name:group.name,entries:group.entries,sizeTotals,grand,referenceCount:refs.size};
  }).sort((a,b)=>a.name.localeCompare(b.name,"es",{sensitivity:"base"}));
  const operatorPanels=summaries.map((summary,index)=>{
    const operatorSizes=sizes.filter(size=>summary.entries.some(entry=>(entry.sizes||[]).some(item=>String(item.size||"").trim()===size&&((Number(item.injected)||0)!==0||(Number(item.good)||0)!==0||(Number(item.bad)||0)!==0))));
    const operatorSizeHeaders=operatorSizes.map(size=>`<th class="tpu-size-group tpu-summary-size-group" colspan="3">${escapeHtml(size)}</th>`).join("");
    const operatorSubHeaders=operatorSizes.map(()=>'<th class="tpu-subhead">INY</th><th class="tpu-subhead">BUENO</th><th class="tpu-subhead tpu-size-end">MALO</th>').join("");
    const sizeTotalCells=operatorSizes.map(size=>{const q=summary.sizeTotals[size]||{injected:0,good:0,bad:0};return `<td>${tpuDisplayNumber(q.injected)}</td><td>${tpuDisplayNumber(q.good)}</td><td class="tpu-size-end">${tpuDisplayNumber(q.bad)}</td>`;}).join("");
    const refRows=summary.entries.map((entry,entryIndex)=>{
      const bySize={};(entry.sizes||[]).forEach(item=>{bySize[String(item.size||"").trim()]={injected:Number(item.injected)||0,good:Number(item.good)||0,bad:Number(item.bad)||0};});
      let rowTotal={injected:0,good:0,bad:0};
      const cells=operatorSizes.map(size=>{const q=bySize[size]||{injected:0,good:0,bad:0};rowTotal.injected+=q.injected;rowTotal.good+=q.good;rowTotal.bad+=q.bad;return `<td>${tpuDisplayNumber(q.injected)}</td><td>${tpuDisplayNumber(q.good)}</td><td class="tpu-size-end">${tpuDisplayNumber(q.bad)}</td>`;}).join("");
      return `<tr><td>${entryIndex+1}</td><td>${escapeHtml(entry.date||"")}</td><td>${escapeHtml(entry.shift||"")}</td><td class="tpu-summary-ref">${escapeHtml(entry.reference||"")}</td><td>${escapeHtml(entry.color||"")}</td>${cells}<td class="tpu-summary-total">${tpuDisplayNumber(rowTotal.injected)}</td><td class="tpu-summary-total">${tpuDisplayNumber(rowTotal.good)}</td><td class="tpu-summary-total">${tpuDisplayNumber(rowTotal.bad)}</td></tr>`;
    }).join("");
    return `<details class="tpu-operator-card" ${index===0?'open':''}><summary><span class="tpu-operator-name">${escapeHtml(summary.name)}</span><span class="tpu-operator-meta">${summary.referenceCount} referencia(s)</span><span class="tpu-operator-kpis"><span>INY <b>${summary.grand.injected}</b></span><span>BUENAS <b>${summary.grand.good}</b></span><span>MALAS <b>${summary.grand.bad}</b></span></span></summary><div class="tpu-operator-content"><div class="tpu-operator-export"><span>Detalle y rendimiento de ${escapeHtml(summary.name)}</span><button type="button" class="button secondary" data-download-tpu-operator="${escapeHtml(summary.name)}">↓ Descargar Excel individual</button></div><div class="tpu-table-scroll tpu-summary-scroll"><table class="tpu-summary-table"><thead><tr><th rowspan="2">N.º</th><th rowspan="2">Fecha</th><th rowspan="2">Turno</th><th rowspan="2">Referencia</th><th rowspan="2">Color</th>${operatorSizeHeaders}<th class="tpu-summary-total-head" colspan="3">TOTAL POR REGISTRO</th></tr><tr>${operatorSubHeaders}<th>INY</th><th>BUENO</th><th>MALO</th></tr></thead><tbody>${refRows}</tbody><tfoot><tr><th colspan="5">TOTAL POR TALLA</th>${sizeTotalCells}<th colspan="3" class="tpu-summary-grand-label"></th></tr></tfoot></table></div></div></details>`;
  }).join("");
  host.innerHTML=`${mainTable}<section class="tpu-operator-summaries"><div class="tpu-summary-heading"><h3>Rendimiento por operario</h3><p class="muted">Resumen automático de referencias, colores, tallas y cantidades acumuladas.</p></div>${operatorPanels}</section>`;
  $("downloadTpuGeneralExcel")?.addEventListener("click",()=>downloadTpuExcel(entries,null).catch(error=>{console.error(error);alert("No se pudo generar el Excel general de TPU.");}));
  host.querySelectorAll("[data-download-tpu-operator]").forEach(button=>button.addEventListener("click",()=>{const name=button.dataset.downloadTpuOperator;const selected=entries.filter(entry=>String(entry.operator||"").trim().toLocaleLowerCase("es")===name.trim().toLocaleLowerCase("es"));downloadTpuExcel(selected,name).catch(error=>{console.error(error);alert("No se pudo generar el Excel individual de TPU.");});}));
  host.querySelectorAll("[data-delete-tpu]").forEach(button=>button.addEventListener("click",()=>{if(!confirm("¿Eliminar este registro TPU?"))return;const data=getTpuData();delete data[button.dataset.deleteTpu];data._deletedIds=Array.isArray(data._deletedIds)?data._deletedIds:[];if(!data._deletedIds.includes(button.dataset.deleteTpu))data._deletedIds.push(button.dataset.deleteTpu);saveTpuData(data);renderTpuEntries();}));
}
function downloadTpuExcel(entries,operatorName=null){
  if(!window.XLSX)throw Error("No está disponible la herramienta Excel.");
  if(!entries.length){alert("No hay registros para descargar.");return Promise.resolve();}
  const sorted=[...entries].sort((a,b)=>String(a.date||"").localeCompare(String(b.date||""))||String(a.shift||"").localeCompare(String(b.shift||""))||String(a.createdAt||"").localeCompare(String(b.createdAt||"")));
  const sizes=[];sorted.forEach(entry=>(entry.sizes||[]).forEach(item=>{const size=String(item.size||"").trim();if(size&&!sizes.includes(size))sizes.push(size);}));
  sizes.sort((a,b)=>a.localeCompare(b,"es",{numeric:true,sensitivity:"base"}));
  const title=operatorName?`RENDIMIENTO TPU - ${operatorName}`:"REGISTRO GENERAL DE OPERARIOS TPU";
  const totalCols=6+sizes.length*3;
  const top=[title,...Array(Math.max(0,totalCols-1)).fill("")];
  const subtitle=[`Registros: ${sorted.length}`,`Operario(s): ${operatorName||"Todos"}`,`Generado: ${new Date().toLocaleString("es-CO")}`];
  const header1=["N.º","Fecha","Turno","Operario","Referencia","Color"];
  sizes.forEach(size=>header1.push(size,"",""));
  const header2=["","","","","",""];
  sizes.forEach(()=>header2.push("INY","BUENO","MALO"));
  const rows=[top,subtitle,[],header1,header2];
  const totals={};sizes.forEach(size=>totals[size]={injected:0,good:0,bad:0});
  sorted.forEach((entry,index)=>{
    const bySize={};(entry.sizes||[]).forEach(item=>bySize[String(item.size||"").trim()]=item);
    const row=[index+1,entry.date||"",entry.shift||"",entry.operator||"",entry.reference||"",entry.color||""];
    sizes.forEach(size=>{const q=bySize[size]||{};const injected=Number(q.injected)||0,good=Number(q.good)||0,bad=Number(q.bad)||0;row.push(injected,good,bad);totals[size].injected+=injected;totals[size].good+=good;totals[size].bad+=bad;});
    rows.push(row);
  });
  const totalRow=["","","","","TOTALES",""];
  sizes.forEach(size=>totalRow.push(totals[size].injected,totals[size].good,totals[size].bad));
  rows.push(totalRow);
  const ws=XLSX.utils.aoa_to_sheet(rows);
  ws["!cols"]=[{wch:7},{wch:14},{wch:13},{wch:24},{wch:18},{wch:18},...sizes.flatMap(()=>[{wch:11},{wch:11},{wch:11}])];
  ws["!merges"]=[{s:{r:0,c:0},e:{r:0,c:totalCols-1}},...Array.from({length:6},(_,c)=>({s:{r:3,c},e:{r:4,c}}))];
  sizes.forEach((size,index)=>ws["!merges"].push({s:{r:3,c:6+index*3},e:{r:3,c:8+index*3}}));
  ws["!freeze"]={xSplit:6,ySplit:5};
  ws["!autofilter"]={ref:`A5:${XLSX.utils.encode_col(totalCols-1)}${5+sorted.length}`};
  const setStyle=(r,c,style)=>{const cell=ws[XLSX.utils.encode_cell({r,c})];if(cell)cell.s=style;};
  const titleStyle={font:{bold:true,color:{rgb:"FFFFFF"},sz:16},fill:{fgColor:{rgb:"12443B"}},alignment:{horizontal:"center",vertical:"center"}};
  const metaStyle={font:{bold:true,color:{rgb:"31564A"}},fill:{fgColor:{rgb:"EAF2ED"}},alignment:{vertical:"center"}};
  const headStyle={font:{bold:true,color:{rgb:"FFFFFF"}},fill:{fgColor:{rgb:"1C5A4D"}},alignment:{horizontal:"center",vertical:"center",wrapText:true},border:{bottom:{style:"medium",color:{rgb:"AFC7BA"}}}};
  const sizeStyle={font:{bold:true,color:{rgb:"25485B"}},fill:{fgColor:{rgb:"DCE9F3"}},alignment:{horizontal:"center",vertical:"center"},border:{left:{style:"thin",color:{rgb:"9AB0C0"}},right:{style:"thin",color:{rgb:"9AB0C0"}}}};
  const totalStyle={font:{bold:true,color:{rgb:"244B3C"}},fill:{fgColor:{rgb:"DDECE3"}},alignment:{horizontal:"center"},border:{top:{style:"medium",color:{rgb:"8BAE9A"}}}};
  for(let c=0;c<totalCols;c++){setStyle(0,c,titleStyle);setStyle(1,c,metaStyle);setStyle(3,c,c>=6?sizeStyle:headStyle);setStyle(4,c,headStyle);setStyle(5+sorted.length,c,totalStyle);}
  for(let r=5;r<5+sorted.length;r++)for(let c=0;c<totalCols;c++)setStyle(r,c,{font:{color:{rgb:"24342E"},bold:c===0},fill:{fgColor:{rgb:(r-5)%2===0?"FFFFFF":"F2F7F4"}},alignment:{horizontal:c===3||c===4||c===5?"left":"center"},border:{bottom:{style:"thin",color:{rgb:"DCE7E0"}}}});
  ws["!rows"]=[{hpt:30},{hpt:22},{hpt:8},{hpt:25},{hpt:22}];
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,operatorName?String(operatorName).replace(/[\\/?*\[\]:]/g," ").slice(0,31)||"Operario":"Registros TPU");
  const date=new Date().toISOString().slice(0,10);const safeName=(operatorName||"General").normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/[^a-zA-Z0-9_-]+/g,"_");
  writeProductionExcel(wb,`Registro_TPU_${safeName}_${date}.xlsx`,{cellStyles:true});
  return Promise.resolve();
}

function addTpuEntry(){
  const date=$("tpuDate").value,shift=$("tpuShift").value,reference=$("tpuReference").value.trim(),color=$("tpuColor").value.trim(),operator=$("tpuOperator").value.trim();
  if(!date||!shift||!reference||!color||!operator){alert("Completa la fecha, turno, referencia, color y nombre del operario.");return;}
  const sizes=[],seen=new Set();
  for(const [index,row] of [...$("tpuSizeRows").querySelectorAll("tr")].entries()){
    const size=row.querySelector('[data-tpu-field="size"]').value.trim();
    const injected=Number(row.querySelector('[data-tpu-field="injected"]').value)||0;
    const bad=Number(row.querySelector('[data-tpu-field="bad"]').value)||0;
    if(!size){if(injected||bad){alert(`Completa la talla de la fila ${index+1}.`);return;}continue;}
    if(seen.has(size.toLocaleUpperCase("es"))){alert(`La talla ${size} está repetida. Usa una sola fila por talla.`);return;}
    if(!Number.isInteger(injected)||!Number.isInteger(bad)||injected<0||bad<0||bad>injected){alert(`Revisa la fila ${index+1}: las malas no pueden superar las inyectadas.`);return;}
    seen.add(size.toLocaleUpperCase("es"));sizes.push({size,injected,bad,good:injected-bad});
  }
  if(!sizes.length){alert("Ingresa al menos una talla.");return;}
  const id=makeId(),data=getTpuData();data[id]={id,date,shift,reference,color,operator,sizes,createdAt:new Date().toISOString()};saveTpuData(data);clearTpuForm();renderTpuEntries();
}
$("tpuDate").value=new Date().toISOString().slice(0,10);
$("tpuShift").addEventListener("change",renderTpuOperatorOptions);
$("manageTpuOperators").addEventListener("click",openTpuOperatorsManager);
$("closeTpuOperatorsManager").addEventListener("click",()=>{$("tpuOperatorsManager").hidden=true;});
$("addTpuOperator").addEventListener("click",addTpuOperator);
$("newTpuOperatorName").addEventListener("keydown",event=>{if(event.key==="Enter"){event.preventDefault();addTpuOperator();}});
renderTpuOperatorOptions();
$("tpuSizeRows").addEventListener("input",event=>{const row=event.target.closest("tr");if(!row||!event.target.matches("input"))return;const injected=Number(row.querySelector('[data-tpu-field="injected"]').value)||0,bad=Number(row.querySelector('[data-tpu-field="bad"]').value)||0;row.querySelector("[data-tpu-good]").textContent=tpuDisplayNumber(Math.max(0,injected-bad));});
$("addTpuEntry").addEventListener("click",addTpuEntry);
$("clearTpuForm").addEventListener("click",clearTpuForm);
$("operariosTpuBack").addEventListener("click",showHome);

function escapeHtml(value){return String(value).replace(/[&<>"']/g,ch=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[ch]));}
$("addFormatInput").addEventListener("change",event=>{
  if (!isAdminUser()) { event.target.value=""; alert("Solo el administrador puede agregar o modificar Formatos Guía App."); return; }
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
// Grupos usados únicamente para administrar referencias. Los subgrupos I18/I19
// conservan category="HOMBRE" para no alterar la tabla principal del inventario.
const INVENTORY_REFERENCE_GROUPS = [
  ...INVENTORY_GROUPS,
  "I18 AZUL", "I18 BLANCO", "I18 NEGRO", "I19 BLANCO", "I19 NEGRO"
];
const INVENTORY_SUBGROUPS = new Set([
  "I18 AZUL", "I18 BLANCO", "I18 NEGRO", "I19 BLANCO", "I19 NEGRO"
]);
// Referencias que representan el encabezado de un producto, no una existencia por talla.
const INVENTORY_PRODUCT_HEADERS = new Set(["I18 A", "I18 BL", "I18 NE", "I19 BL", "I19 NE"]);

function inventoryReferenceGroup(item) {
  if (INVENTORY_SUBGROUPS.has(item.referenceGroup)) return item.referenceGroup;
  // Compatibilidad con referencias antiguas que todavía no tengan referenceGroup.
  return inventorySubgroupForReference(item.reference) || item.category;
}

function inventorySubgroupForReference(reference) {
  const value = String(reference || "").trim().toLocaleUpperCase("es");
  if (/^I18 A(?:\s|$)/.test(value)) return "I18 AZUL";
  if (/^I18 BL(?:\s|$)/.test(value)) return "I18 BLANCO";
  if (/^I18 NE(?:\s|$)/.test(value)) return "I18 NEGRO";
  if (/^I19 BL(?:\s|$)/.test(value)) return "I19 BLANCO";
  if (/^I19 NE(?:\s|$)/.test(value)) return "I19 NEGRO";
  return null;
}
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
function inventoryGroupReferenceCompare(a, b, group) {
  // En HOMBRE, mostrar primero todas las referencias M y después las demás (I18/I19).
  if (group === "HOMBRE") {
    const aIsM = /^M/i.test(String(a.reference || "").trim());
    const bIsM = /^M/i.test(String(b.reference || "").trim());
    if (aIsM !== bIsM) return aIsM ? -1 : 1;
  }
  return inventoryReferenceCompare(a, b);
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
  const mainParts = [];
  INVENTORY_REFERENCE_GROUPS.forEach(group => {
    const rows = inventoryItems
      .filter(item => inventoryReferenceGroup(item) === group && item.active !== false)
      .sort((a, b) => inventoryReferenceCompare(a, b));
    if (!rows.length) return;
    const mainRows = [];
    rows.forEach(item => {
      // Las referencias base (I18 A, I18 BL, etc.) son encabezados técnicos.
      if (INVENTORY_PRODUCT_HEADERS.has(item.reference.trim().toLocaleUpperCase("es"))) return;
      number++;
      const quantity = Number(item.quantity || 0);
      total += quantity;
      mainRows.push(`<tr class="inventory-data-row ${number % 2 === 0 ? "inventory-stripe" : ""}">
        <td>${number}</td>
        <td>${inventoryEscape(item.reference)}</td>
        <td class="inventory-quantity-cell">
          <div class="material-quantity-cell" aria-label="Modificar cantidad de ${inventoryEscape(item.reference)}">
            <button type="button" class="material-cell-adjust material-cell-minus" data-inventory-item="${inventoryEscape(item.id)}" data-inventory-sign="-1" aria-label="Restar cantidad de ${inventoryEscape(item.reference)}" ${inventoryBusy ? "disabled" : ""}>−</button>
            <strong class="inventory-quantity">${quantity.toLocaleString("es-CO")}</strong>
            <button type="button" class="material-cell-adjust material-cell-plus" data-inventory-item="${inventoryEscape(item.id)}" data-inventory-sign="1" aria-label="Agregar cantidad a ${inventoryEscape(item.reference)}" ${inventoryBusy ? "disabled" : ""}>+</button>
          </div>
        </td>
      </tr>`);
    });
    if (!mainRows.length) return;
    mainParts.push(`<tr class="inventory-group-row"><th colspan="3">${inventoryEscape(group)}</th></tr>${mainRows.join("")}`);
  });
  body.innerHTML = mainParts.join("") || '<tr><td colspan="3" class="inventory-empty">No hay referencias registradas.</td></tr>';
  $("inventoryGrandTotal").textContent = total.toLocaleString("es-CO");
  renderInventoryReferenceManager();
}

function downloadInventoryExcel() {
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
    INVENTORY_REFERENCE_GROUPS.forEach(group => {
      const items = inventoryItems
        .filter(item => inventoryReferenceGroup(item) === group && item.active !== false)
        .sort((a, b) => inventoryReferenceCompare(a, b));
      const details = items.filter(item => !INVENTORY_PRODUCT_HEADERS.has(String(item.reference || "").trim().toLocaleUpperCase("es")));
      if (!details.length) return;
      rows.push([group]);
      details.forEach(item => {
        const reference = String(item.reference || "").trim();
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
  const active = inventoryItems
    .filter(x => x.active !== false && !INVENTORY_PRODUCT_HEADERS.has(x.reference.trim().toLocaleUpperCase("es")))
    .sort((a,b) => INVENTORY_REFERENCE_GROUPS.indexOf(inventoryReferenceGroup(a)) - INVENTORY_REFERENCE_GROUPS.indexOf(inventoryReferenceGroup(b)) || inventoryReferenceCompare(a,b));
  $("inventoryReferenceCount").textContent = `${active.length} referencias`;
  box.innerHTML = INVENTORY_REFERENCE_GROUPS.map(group => {
    const rows = active.filter(x => inventoryReferenceGroup(x) === group);
    if (!rows.length) return "";
    return `<div class="inventory-manager-group"><strong>${inventoryEscape(group)}</strong>${rows.map(item=>`<div class="inventory-manager-row"><span>${inventoryEscape(item.reference)}</span><button type="button" class="inventory-remove-reference" data-remove-inventory="${inventoryEscape(item.id)}" aria-label="Retirar ${inventoryEscape(item.reference)}">Retirar</button></div>`).join("")}</div>`;
  }).join("") || '<p class="inventory-empty">No hay referencias activas.</p>';
  box.querySelectorAll("[data-remove-inventory]").forEach(button => {
    if (isInventoryOnlyUser()) button.hidden = true;
    button.addEventListener("click", () => removeInventoryReference(button.dataset.removeInventory));
  });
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

async function migrateInventoryReferenceGroups() {
  // Solo administrador/supervisor pueden cambiar metadatos de las referencias.
  if (!canOperateProduction()) return;
  const snapshot = await getDocs(collection(db, INVENTORY_COLLECTION));
  const changes = snapshot.docs
    .map(snapshotDoc => ({snapshotDoc, subgroup: inventorySubgroupForReference(snapshotDoc.data().reference)}))
    .filter(({snapshotDoc, subgroup}) => subgroup && snapshotDoc.data().category === "HOMBRE" && snapshotDoc.data().referenceGroup !== subgroup);
  if (!changes.length) return;

  const batch = writeBatch(db);
  changes.forEach(({snapshotDoc, subgroup}) => {
    batch.set(snapshotDoc.ref, {referenceGroup: subgroup}, {merge: true});
  });
  await batch.commit();
}
function startInventory() {
  if (inventoryUnsubscribe) inventoryUnsubscribe();
  inventoryReady = false;
  setInventoryStatus("Conectando inventario compartido…");
  $("inventoryTableBody").innerHTML = '<tr><td colspan="4" class="inventory-empty">Conectando con Firebase…</td></tr>';
  // La cuenta de inventario nunca inicializa ni crea referencias; solo consulta las existentes.
  const prepareInventory = isInventoryOnlyUser() ? Promise.resolve() : seedInventoryIfEmpty();
  prepareInventory.then(async () => {
    await migrateInventoryReferenceGroups();
    inventoryUnsubscribe = onSnapshot(collection(db, INVENTORY_COLLECTION), snapshot => {
      inventoryItems = snapshot.docs.map(d=>({id:d.id,...d.data()})).filter(x=>x.active!==false);
      inventoryReady = true;
      renderInventoryTable();
      setInventoryStatus("Sincronizado en tiempo real", "success");
    }, error => {
      console.error(error);
      setInventoryStatus("No se pudo sincronizar. Revisa permisos de Firebase.", "error");
      $("inventoryTableBody").innerHTML = '<tr><td colspan="4" class="inventory-empty">No se pudo cargar el inventario. Verifica la conexión y los permisos de Firestore.</td></tr>';
    });
    onSnapshot(doc(db, INVENTORY_META_COLLECTION, INVENTORY_META_ID), snap => renderInventoryMeta(snap.exists()?snap.data():{}), error=>console.error(error));
  }).catch(error => {
    console.error(error);
    setInventoryStatus("Error al inicializar. Revisa permisos de Firebase.", "error");
    $("inventoryTableBody").innerHTML = '<tr><td colspan="4" class="inventory-empty">Firebase no permitió inicializar el inventario. Es posible que deban ajustarse las reglas de Firestore.</td></tr>';
  });
}
async function removeInventoryReference(id) {
  if (isInventoryOnlyUser()) { alert("Tu usuario no puede agregar, retirar ni administrar referencias."); return; }
  const item = inventoryItems.find(x=>x.id===id);
  if (!item) return;
  if (!confirm(`¿Retirar "${item.reference}" del grupo ${inventoryReferenceGroup(item)}? Su historial de movimientos se conservará.`)) return;
  try {
    await setDoc(doc(db, INVENTORY_COLLECTION, id), {active:false, updatedAt:serverTimestamp()}, {merge:true});
    await addDoc(collection(db, INVENTORY_MOVEMENTS), {referenceId:id, reference:item.reference, category:item.category, type:"retirar_referencia", user:auth.currentUser?.email||"Usuario", createdAt:serverTimestamp()});
    await setDoc(doc(db, INVENTORY_META_COLLECTION,INVENTORY_META_ID), {lastUser:auth.currentUser?.email||"Usuario", updatedAt:serverTimestamp()}, {merge:true});
  } catch(error) {
    console.error(error); alert("No se pudo retirar la referencia. Verifica los permisos de Firestore.");
  }
}
$("openReferencesButton").addEventListener("click", () => { if (isInventoryOnlyUser()) return; $("newInventoryCategory").innerHTML=INVENTORY_REFERENCE_GROUPS.map(x=>`<option value="${inventoryEscape(x)}">${inventoryEscape(x)}</option>`).join(""); renderInventoryReferenceManager(); openInventoryModal("referencesModal"); });
$("downloadInventoryExcelButton").addEventListener("click", downloadInventoryExcel);
document.querySelectorAll("[data-close-inventory-modal]").forEach(button=>button.addEventListener("click",()=>closeInventoryModal(button.dataset.closeInventoryModal)));
document.querySelectorAll(".inventory-modal-backdrop").forEach(backdrop=>backdrop.addEventListener("click",event=>{if(event.target===backdrop)closeInventoryModal(backdrop.id)}));
$("addInventoryReferenceForm").addEventListener("submit", async event => {
  event.preventDefault();
  if (isInventoryOnlyUser()) { alert("Tu usuario no puede agregar ni administrar referencias."); return; }
  const selectedGroup=$("newInventoryCategory").value;
  const category=INVENTORY_SUBGROUPS.has(selectedGroup) ? "HOMBRE" : selectedGroup;
  const referenceGroup=selectedGroup;
  const reference=$("newInventoryReference").value.trim().replace(/\s+/g," ");
  if(!reference) return;
  if(inventoryItems.some(x=>x.active!==false && inventoryReferenceGroup(x)===referenceGroup && x.reference.toLocaleLowerCase("es")===reference.toLocaleLowerCase("es"))) { alert("Esa referencia ya existe en el grupo seleccionado."); return; }
  const id=inventoryId(category,reference);
  try {
    await setDoc(doc(db,INVENTORY_COLLECTION,id),{reference,category,referenceGroup,quantity:0,sort:Date.now(),active:true,createdAt:serverTimestamp(),updatedAt:serverTimestamp(),createdBy:auth.currentUser?.email||"Usuario"});
    await addDoc(collection(db,INVENTORY_MOVEMENTS),{referenceId:id,reference,category,type:"agregar_referencia",user:auth.currentUser?.email||"Usuario",createdAt:serverTimestamp()});
    await setDoc(doc(db,INVENTORY_META_COLLECTION,INVENTORY_META_ID),{lastUser:auth.currentUser?.email||"Usuario",updatedAt:serverTimestamp()},{merge:true});
    $("newInventoryReference").value="";
  } catch(error) { console.error(error); alert("No se pudo agregar la referencia. Verifica los permisos de Firestore."); }
});
async function commitInlineInventoryAdjustment(itemId, sign, amount, input) {
  const item = inventoryItems.find(x => x.id === itemId && x.active !== false);
  if (!item || !inventoryReady || inventoryBusy) return;
  if (!Number.isInteger(amount) || amount <= 0) {
    alert("Escribe una cantidad entera mayor que cero.");
    input?.focus();
    return;
  }
  const delta = amount * sign;
  const current = Number(item.quantity || 0);
  const preview = current + delta;
  if (preview < 0) {
    alert("La cantidad no puede quedar negativa. Revisa el valor que deseas retirar.");
    input?.focus();
    return;
  }
  // El botón Actualizar aplica el movimiento directamente, sin confirmación adicional.
  inventoryBusy = true;
  document.querySelectorAll(".inventory-inline-sign,.inventory-inline-amount,.inventory-inline-update").forEach(control => control.disabled = true);
  const movementRef = doc(collection(db, INVENTORY_MOVEMENTS));
  const ref = doc(db, INVENTORY_COLLECTION, item.id);
  const meta = doc(db, INVENTORY_META_COLLECTION, INVENTORY_META_ID);
  try {
    await runTransaction(db, async transaction => {
      const snap = await transaction.get(ref);
      if (!snap.exists() || snap.data().active === false) throw new Error("La referencia ya no está disponible.");
      const previous = Number(snap.data().quantity || 0);
      if (previous !== current) throw new Error("La existencia cambió mientras confirmabas. Revisa la nueva cantidad e inténtalo otra vez.");
      const next = previous + delta;
      if (next < 0) throw new Error("La cantidad no puede quedar negativa. Actualiza la pantalla y vuelve a intentar.");
      transaction.update(ref, {quantity: next, updatedAt: serverTimestamp(), updatedBy: auth.currentUser?.email || "Usuario"});
      transaction.set(movementRef, {referenceId: item.id, reference: item.reference, category: item.category, previous, delta, result: next, type: delta > 0 ? "entrada" : "salida", user: auth.currentUser?.email || "Usuario", createdAt: serverTimestamp()});
      transaction.set(meta, {lastUser: auth.currentUser?.email || "Usuario", updatedAt: serverTimestamp()}, {merge: true});
    });
    setInventoryStatus(`Movimiento guardado: ${item.reference}`, "success");
    return true;
  } catch (error) {
    console.error(error);
    alert(error.message || "No se pudo actualizar la cantidad. Verifica los permisos de Firestore.");
    return false;
  } finally {
    inventoryBusy = false;
    renderInventoryTable();
  }
}

// Ajustes de Inventario Cajas mediante cuadro de cantidad, igual que los demás inventarios.
let activeInventoryCellAdjustment = null;
$("inventoryTableBody").addEventListener("click",event=>{
  const button=event.target.closest("[data-inventory-item][data-inventory-sign]");
  if(!button||!inventoryReady||inventoryBusy)return;
  const item=inventoryItems.find(x=>x.id===button.dataset.inventoryItem&&x.active!==false);
  const sign=Number(button.dataset.inventorySign);
  if(!item||![-1,1].includes(sign))return;
  activeInventoryCellAdjustment={itemId:item.id,sign};
  $("inventoryCellAdjustmentTitle").textContent=sign>0?"Agregar existencias":"Restar existencias";
  $("inventoryCellAdjustmentDescription").textContent=`${item.reference}. Existencia actual: ${Number(item.quantity||0).toLocaleString("es-CO")}.`;
  $("inventoryCellAdjustmentAmount").value="";
  $("inventoryCellAdjustmentMessage").textContent=sign>0?"Escribe cuántas unidades deseas agregar.":"Escribe cuántas unidades deseas restar.";
  $("confirmInventoryCellAdjustment").disabled=false;
  openInventoryModal("inventoryCellAdjustmentModal");
  $("inventoryCellAdjustmentAmount").focus();
});
function closeInventoryCellAdjustmentModal(){
  closeInventoryModal("inventoryCellAdjustmentModal");
  activeInventoryCellAdjustment=null;
}
$("closeInventoryCellAdjustment").addEventListener("click",closeInventoryCellAdjustmentModal);
$("cancelInventoryCellAdjustment").addEventListener("click",closeInventoryCellAdjustmentModal);
$("inventoryCellAdjustmentModal").addEventListener("click",event=>{
  if(event.target.id==="inventoryCellAdjustmentModal")closeInventoryCellAdjustmentModal();
});
$("inventoryCellAdjustmentForm").addEventListener("submit",async event=>{
  event.preventDefault();
  if(!activeInventoryCellAdjustment||!inventoryReady||inventoryBusy)return;
  const amount=Number($("inventoryCellAdjustmentAmount").value);
  if(!Number.isInteger(amount)||amount<1){
    $("inventoryCellAdjustmentMessage").textContent="Ingresa un número entero mayor que cero.";
    return;
  }
  const {itemId,sign}=activeInventoryCellAdjustment;
  const item=inventoryItems.find(x=>x.id===itemId&&x.active!==false);
  if(!item){closeInventoryCellAdjustmentModal();return;}
  if(sign<0&&amount>Number(item.quantity||0)){
    $("inventoryCellAdjustmentMessage").textContent="No puedes restar más unidades de las existencias disponibles.";
    return;
  }
  const button=$("confirmInventoryCellAdjustment");
  button.disabled=true;button.textContent="Actualizando…";
  try{
    const saved=await commitInlineInventoryAdjustment(itemId,sign,amount,$("inventoryCellAdjustmentAmount"));
    if(saved)closeInventoryCellAdjustmentModal();
  }catch(error){
    console.error(error);
    $("inventoryCellAdjustmentMessage").textContent=error.message||"No se pudo actualizar la existencia.";
  }finally{
    button.disabled=false;button.textContent="OK";
  }
});

$("inventoryBack").addEventListener("click",showHome);



// INVENTARIO DE INSUMOS: inventario independiente con una sola columna de cantidad.
const SUPPLY_COLLECTION = "inventario_insumos";
const SUPPLY_MOVEMENTS = "inventario_insumos_movimientos";
const SUPPLY_META_COLLECTION = "inventario_insumos_meta";
const SUPPLY_META_ID = "estado";
let supplyItems = [];
let supplyUnsubscribe = null;
let supplyMetaUnsubscribe = null;
let supplyReady = false;
let activeSupplyCellAdjustment = null;
function supplyDate(value) {
  if (!value) return "—";
  const date = value.toDate ? value.toDate() : new Date(value);
  return Number.isNaN(date.getTime()) ? "—" : date.toLocaleString("es-CO", {dateStyle:"short",timeStyle:"short"});
}
function setSupplyStatus(message, type="") {
  const el=$("supplySyncStatus"); if(!el)return;
  el.innerHTML=`<span class="sync-dot"></span> ${inventoryEscape(message)}`;
  el.className=`inventory-sync ${type}`;
}
function sortedSupplyItems() {
  return supplyItems.filter(x=>x.active!==false).sort((a,b)=>(a.color||"").localeCompare(b.color||"","es") || (a.reference||"").localeCompare(b.reference||"","es"));
}
function renderSupplyMeta(data={}) {
  $("supplyLastUser").textContent=data.lastUser||"Sin movimientos registrados";
  $("supplyLastDate").textContent=supplyDate(data.updatedAt);
}
function renderSupplyTable() {
  const items=sortedSupplyItems(),body=$("supplyTableBody");
  if(!items.length) body.innerHTML='<tr><td colspan="4" class="inventory-empty">Aún no hay referencias registradas. Usa “Modificar referencias” para agregar la primera.</td></tr>';
  else body.innerHTML=items.map((item,index)=>`<tr><td>${index+1}</td><td>${inventoryEscape(item.color||"")}</td><td>${inventoryEscape(item.reference||"")}</td><td class="inventory-quantity"><div class="material-quantity-cell"><button type="button" class="material-cell-adjust material-cell-minus" data-supply-item="${inventoryEscape(item.id)}" data-supply-sign="-1" aria-label="Restar cantidad de ${inventoryEscape(item.reference)}">−</button><strong>${Number(item.quantity||0).toLocaleString("es-CO")}</strong><button type="button" class="material-cell-adjust material-cell-plus" data-supply-item="${inventoryEscape(item.id)}" data-supply-sign="1" aria-label="Agregar cantidad a ${inventoryEscape(item.reference)}">+</button></div></td></tr>`).join("");
  $("supplyGrandTotal").textContent=items.reduce((sum,item)=>sum+Number(item.quantity||0),0).toLocaleString("es-CO");
}
function renderSupplyReferenceManager() {
  const active=sortedSupplyItems();
  $("supplyReferenceCount").textContent=`${active.length} referencias`;
  const groups=[...new Set(active.map(x=>x.color||""))];
  $("supplyReferenceManager").innerHTML=groups.map(color=>`<div class="inventory-manager-group"><strong>${inventoryEscape(color)}</strong>${active.filter(x=>(x.color||"")===color).map(item=>`<div class="inventory-manager-row"><span>${inventoryEscape(item.reference||"")}</span><button type="button" class="inventory-remove-reference" data-remove-supply="${inventoryEscape(item.id)}">Retirar</button></div>`).join("")}</div>`).join("")||'<p class="inventory-empty">No hay referencias activas.</p>';
  $("supplyReferenceManager").querySelectorAll("[data-remove-supply]").forEach(button=>{
    if(isInventoryOnlyUser())button.hidden=true;
    button.addEventListener("click",()=>removeSupplyReference(button.dataset.removeSupply));
  });
}
async function removeSupplyReference(id) {
  if(isInventoryOnlyUser()){alert("Tu usuario no puede administrar referencias.");return;}
  const item=supplyItems.find(x=>x.id===id);if(!item)return;
  if(!confirm(`¿Retirar “${item.reference}” del insumo ${item.color}? Su historial se conservará.`))return;
  try{
    await setDoc(doc(db,SUPPLY_COLLECTION,id),{active:false,updatedAt:serverTimestamp()},{merge:true});
    await addDoc(collection(db,SUPPLY_MOVEMENTS),{referenceId:id,color:item.color,reference:item.reference,type:"retirar_referencia",user:auth.currentUser?.email||"Usuario",createdAt:serverTimestamp()});
    await setDoc(doc(db,SUPPLY_META_COLLECTION,SUPPLY_META_ID),{lastUser:auth.currentUser?.email||"Usuario",updatedAt:serverTimestamp()},{merge:true});
  }catch(error){console.error(error);alert("No se pudo retirar la referencia. Verifica los permisos de Firebase.");}
}
function startSupplyInventory() {
  if(supplyUnsubscribe)supplyUnsubscribe();
  if(supplyMetaUnsubscribe)supplyMetaUnsubscribe();
  supplyReady=false;setSupplyStatus("Conectando inventario compartido…");
  $("supplyTableBody").innerHTML='<tr><td colspan="4" class="inventory-empty">Conectando con Firebase…</td></tr>';
  supplyUnsubscribe=onSnapshot(collection(db,SUPPLY_COLLECTION),snapshot=>{
    supplyItems=snapshot.docs.map(d=>({id:d.id,...d.data()})).filter(x=>x.active!==false);
    supplyReady=true;renderSupplyTable();setSupplyStatus("Sincronizado en tiempo real","success");
    if(!$("supplyReferencesModal").hidden)renderSupplyReferenceManager();
  },error=>{
    console.error(error);setSupplyStatus("No se pudo sincronizar. Revisa permisos de Firebase.","error");
    $("supplyTableBody").innerHTML='<tr><td colspan="4" class="inventory-empty">No se pudo cargar el inventario. Verifica la conexión y los permisos de Firestore.</td></tr>';
  });
  supplyMetaUnsubscribe=onSnapshot(doc(db,SUPPLY_META_COLLECTION,SUPPLY_META_ID),snap=>renderSupplyMeta(snap.exists()?snap.data():{}),error=>console.error(error));
}
async function applySupplyAdjustment(itemId,sign,amount) {
  const item=supplyItems.find(x=>x.id===itemId&&x.active!==false);
  if(!item)throw new Error("La referencia ya no está disponible.");
  const movementRef=doc(collection(db,SUPPLY_MOVEMENTS));
  const ref=doc(db,SUPPLY_COLLECTION,item.id);
  const meta=doc(db,SUPPLY_META_COLLECTION,SUPPLY_META_ID);
  await runTransaction(db,async transaction=>{
    const snap=await transaction.get(ref);
    if(!snap.exists()||snap.data().active===false)throw new Error("La referencia ya no está disponible.");
    const previous=Number(snap.data().quantity||0),delta=sign*amount,next=previous+delta;
    if(next<0)throw new Error("No hay existencias suficientes para realizar ese descuento.");
    transaction.update(ref,{quantity:next,updatedAt:serverTimestamp(),updatedBy:auth.currentUser?.email||"Usuario"});
    transaction.set(movementRef,{referenceId:item.id,color:item.color,reference:item.reference,measure:"quantity",measureLabel:"Cantidad",previous,delta,result:next,type:delta>0?"entrada":"salida",user:auth.currentUser?.email||"Usuario",createdAt:serverTimestamp(),units:Math.abs(delta)});
    transaction.set(meta,{lastUser:auth.currentUser?.email||"Usuario",updatedAt:serverTimestamp()},{merge:true});
  });
}
$("supplyTableBody").addEventListener("click",event=>{
  const button=event.target.closest("[data-supply-item][data-supply-sign]");
  if(!button||!supplyReady)return;
  const item=supplyItems.find(x=>x.id===button.dataset.supplyItem&&x.active!==false);
  const sign=Number(button.dataset.supplySign);
  if(!item||![-1,1].includes(sign))return;
  activeSupplyCellAdjustment={itemId:item.id,sign};
  $("supplyCellAdjustmentTitle").textContent=sign>0?"Agregar existencias":"Restar existencias";
  $("supplyCellAdjustmentDescription").textContent=`${item.color} · ${item.reference}. Existencia actual: ${Number(item.quantity||0).toLocaleString("es-CO")}.`;
  $("supplyCellAdjustmentAmount").value="";
  $("supplyCellAdjustmentMessage").textContent=sign>0?"Escribe cuántas unidades deseas agregar.":"Escribe cuántas unidades deseas restar.";
  $("confirmSupplyCellAdjustment").disabled=false;
  openInventoryModal("supplyCellAdjustmentModal");
  $("supplyCellAdjustmentAmount").focus();
});
function closeSupplyCellAdjustmentModal(){closeInventoryModal("supplyCellAdjustmentModal");activeSupplyCellAdjustment=null;}
$("closeSupplyCellAdjustment").addEventListener("click",closeSupplyCellAdjustmentModal);
$("cancelSupplyCellAdjustment").addEventListener("click",closeSupplyCellAdjustmentModal);
$("supplyCellAdjustmentModal").addEventListener("click",event=>{if(event.target.id==="supplyCellAdjustmentModal")closeSupplyCellAdjustmentModal();});
$("supplyCellAdjustmentForm").addEventListener("submit",async event=>{
  event.preventDefault();
  if(!activeSupplyCellAdjustment||!supplyReady)return;
  const amount=Number($("supplyCellAdjustmentAmount").value);
  if(!Number.isInteger(amount)||amount<1){$("supplyCellAdjustmentMessage").textContent="Ingresa un número entero mayor que cero.";return;}
  const {itemId,sign}=activeSupplyCellAdjustment;
  const item=supplyItems.find(x=>x.id===itemId&&x.active!==false);
  if(!item){closeSupplyCellAdjustmentModal();return;}
  if(sign<0&&amount>Number(item.quantity||0)){$("supplyCellAdjustmentMessage").textContent="No puedes restar más unidades de las existencias disponibles.";return;}
  const button=$("confirmSupplyCellAdjustment");button.disabled=true;button.textContent="Actualizando…";
  try{await applySupplyAdjustment(itemId,sign,amount);closeSupplyCellAdjustmentModal();}
  catch(error){console.error(error);$("supplyCellAdjustmentMessage").textContent=error.message||"No se pudo actualizar la existencia. Verifica la conexión y los permisos de Firebase.";}
  finally{button.disabled=false;button.textContent="OK";renderSupplyTable();}
});
$("openSupplyReferencesButton").addEventListener("click",()=>{if(isInventoryOnlyUser())return;renderSupplyReferenceManager();openInventoryModal("supplyReferencesModal");});
$("supplyInventoryBack").addEventListener("click",showHome);
$("addSupplyReferenceForm").addEventListener("submit",async event=>{
  event.preventDefault();if(isInventoryOnlyUser()){alert("Tu usuario no puede agregar referencias.");return;}
  const color=$("newSupplyColor").value.trim().replace(/\s+/g," ").toLocaleUpperCase("es");
  const reference=$("newSupplyReference").value.trim().replace(/\s+/g," ");
  const quantity=Number($("newSupplyQuantity").value);
  if(!color||!reference||!Number.isInteger(quantity)||quantity<0)return;
  if(supplyItems.some(x=>x.active!==false&&(x.color||"").toLocaleLowerCase("es")===color.toLocaleLowerCase("es")&&(x.reference||"").toLocaleLowerCase("es")===reference.toLocaleLowerCase("es"))){alert("Esa referencia ya está registrada para ese insumo.");return;}
  try{
    const ref=doc(collection(db,SUPPLY_COLLECTION));
    await setDoc(ref,{color,reference,quantity,active:true,createdAt:serverTimestamp(),updatedAt:serverTimestamp(),createdBy:auth.currentUser?.email||"Usuario"});
    await addDoc(collection(db,SUPPLY_MOVEMENTS),{referenceId:ref.id,color,reference,measure:"quantity",measureLabel:"Cantidad",previous:0,delta:quantity,result:quantity,type:"agregar_referencia",user:auth.currentUser?.email||"Usuario",createdAt:serverTimestamp(),units:quantity});
    await setDoc(doc(db,SUPPLY_META_COLLECTION,SUPPLY_META_ID),{lastUser:auth.currentUser?.email||"Usuario",updatedAt:serverTimestamp()},{merge:true});
    event.target.reset();$("newSupplyQuantity").value="0";
  }catch(error){console.error(error);alert("No se pudo agregar la referencia. Verifica los permisos de Firestore.");}
});
$("downloadSupplyExcelButton").addEventListener("click",()=>{
  const button=$("downloadSupplyExcelButton"),original=button.textContent;
  if(!supplyReady){alert("Espera a que el inventario termine de sincronizarse antes de descargarlo.");return;}
  button.disabled=true;button.textContent="Preparando Excel…";
  try{
    const items=sortedSupplyItems();
    const rows=[["INVENTARIO DE INSUMOS"],["Última actualización",$("supplyLastUser").textContent,"Fecha",$("supplyLastDate").textContent],[],["N.º","INSUMO","REFERENCIA","CANTIDAD"]];
    items.forEach((item,index)=>rows.push([index+1,item.color,item.reference,Number(item.quantity||0)]));
    rows.push(["","","TOTAL",items.reduce((sum,item)=>sum+Number(item.quantity||0),0)]);
    const ws=XLSX.utils.aoa_to_sheet(rows);ws["!cols"]=[{wch:8},{wch:18},{wch:24},{wch:16}];
    const border={top:{style:"thin",color:{rgb:"18201E"}},bottom:{style:"thin",color:{rgb:"18201E"}},left:{style:"thin",color:{rgb:"18201E"}},right:{style:"thin",color:{rgb:"18201E"}}};
    const style=(r,c,extra)=>{const a=XLSX.utils.encode_cell({r,c});ws[a]||={t:"s",v:""};ws[a].s={...(ws[a].s||{}),...extra,border};};
    for(let c=0;c<4;c++)style(0,c,{fill:{fgColor:{rgb:"173D35"}},font:{bold:true,color:{rgb:"FFFFFF"},sz:16},alignment:{horizontal:"center"}});
    for(let c=0;c<4;c++)style(3,c,{fill:{fgColor:{rgb:"EAF1ED"}},font:{bold:true,color:{rgb:"173D35"}},alignment:{horizontal:"center"}});
    for(let r=4;r<rows.length-1;r++)for(let c=0;c<4;c++)style(r,c,{fill:{fgColor:{rgb:r%2?"FFFFFF":"F5F6F5"}},font:{bold:c===3},alignment:{horizontal:"center"},numFmt:c===3?'#,##0':'General'});
    for(let c=0;c<4;c++)style(rows.length-1,c,{fill:{fgColor:{rgb:"FFF2D2"}},font:{bold:true},alignment:{horizontal:"center"},numFmt:c===3?'#,##0':'General'});
    const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,"Inventario Insumos");
    XLSX.writeFile(wb,`Inventario_Insumos_${new Date().toISOString().slice(0,10)}.xlsx`);
  }catch(error){console.error(error);alert("No se pudo generar el Excel del inventario de insumos.");}
  finally{button.disabled=false;button.textContent=original;}
});

// INVENTARIO DE MATERIAL: colección y movimientos independientes del inventario de cajas.
const MATERIAL_COLLECTION = "inventario_material";
const MATERIAL_MOVEMENTS = "inventario_material_movimientos";
const MATERIAL_META_COLLECTION = "inventario_material_meta";
const MATERIAL_META_ID = "estado";
const MATERIAL_MEASURES = [
  {key:"l175",label:"L 1.75"}, {key:"s145",label:"S 1.45"},
  {key:"l19",label:"L 1.9"}, {key:"s15",label:"S 1.5"}
];
let materialItems = [];
let materialUnsubscribe = null;
let materialMetaUnsubscribe = null;
let materialReady = false;
let materialBusy = false;
// Agrupa toques rápidos sobre la misma celda para enviar una sola actualización a Firebase.
const materialPendingAdjustments = new Map();
const materialAdjustmentTimers = new Map();
const MATERIAL_ADJUSTMENT_DEBOUNCE_MS = 6 * 1000; // 6 segundos de inactividad
function materialDate(value) {
  if (!value) return "—";
  const date = value.toDate ? value.toDate() : new Date(value);
  return Number.isNaN(date.getTime()) ? "—" : date.toLocaleString("es-CO", {dateStyle:"short",timeStyle:"short"});
}
function setMaterialStatus(message, type="") {
  const el = $("materialSyncStatus"); if (!el) return;
  el.innerHTML = `<span class="sync-dot"></span> ${inventoryEscape(message)}`;
  el.className = `inventory-sync ${type}`;
}
function renderMaterialMeta(data={}) {
  $("materialLastUser").textContent = data.lastUser || "Sin movimientos registrados";
  $("materialLastDate").textContent = materialDate(data.updatedAt);
}
function sortedMaterialItems() {
  return materialItems.filter(x=>x.active!==false).sort((a,b)=>a.color.localeCompare(b.color,"es") || a.reference.localeCompare(b.reference,"es"));
}
function materialPendingKey(itemId, measureKey) { return `${itemId}::${measureKey}`; }
function materialDisplayedValue(item, measureKey) {
  return Number(item[measureKey] || 0) + Number(materialPendingAdjustments.get(materialPendingKey(item.id, measureKey)) || 0);
}
function renderMaterialTable() {
  const items=sortedMaterialItems(), body=$("materialTableBody");
  if (!items.length) body.innerHTML='<tr><td colspan="7" class="inventory-empty">Aún no hay referencias registradas. Usa “Modificar referencias” para agregar la primera.</td></tr>';
  else body.innerHTML=items.map((item,index)=>`<tr><td>${index+1}</td><td>${inventoryEscape(item.color)}</td><td>${inventoryEscape(item.reference)}</td>${MATERIAL_MEASURES.map(m=>`<td class="inventory-quantity"><div class="material-quantity-cell"><button type="button" class="material-cell-adjust material-cell-minus" data-material-item="${inventoryEscape(item.id)}" data-material-measure="${m.key}" data-material-sign="-1" aria-label="Restar una unidad de ${m.label} en ${inventoryEscape(item.reference)}">−</button><strong>${materialDisplayedValue(item,m.key).toLocaleString("es-CO")}</strong><button type="button" class="material-cell-adjust material-cell-plus" data-material-item="${inventoryEscape(item.id)}" data-material-measure="${m.key}" data-material-sign="1" aria-label="Agregar una unidad de ${m.label} a ${inventoryEscape(item.reference)}">+</button></div></td>`).join("")}</tr>`).join("");
  MATERIAL_MEASURES.forEach(m=>{
    const total=items.reduce((sum,item)=>sum+materialDisplayedValue(item,m.key),0);
    $(`materialTotal${m.key.toUpperCase()}`).textContent=total.toLocaleString("es-CO");
  });
}
function renderMaterialReferenceManager() {
  const active=sortedMaterialItems();
  $("materialReferenceCount").textContent=`${active.length} referencias`;
  const groups=[...new Set(active.map(x=>x.color))];
  $("materialReferenceManager").innerHTML=groups.map(color=>`<div class="inventory-manager-group"><strong>${inventoryEscape(color)}</strong>${active.filter(x=>x.color===color).map(item=>`<div class="inventory-manager-row"><span>${inventoryEscape(item.reference)}</span><div class="inventory-manager-actions"><button type="button" class="inventory-edit-reference" data-edit-material="${inventoryEscape(item.id)}">Editar</button><button type="button" class="inventory-remove-reference" data-remove-material="${inventoryEscape(item.id)}">Retirar</button></div></div>`).join("")}</div>`).join("") || '<p class="inventory-empty">No hay referencias activas.</p>';
  $("materialReferenceManager").querySelectorAll("[data-remove-material]").forEach(button=>{
    if(isInventoryOnlyUser()) button.hidden=true;
    button.addEventListener("click",()=>removeMaterialReference(button.dataset.removeMaterial));
  });
  $("materialReferenceManager").querySelectorAll("[data-edit-material]").forEach(button=>{
    if(isInventoryOnlyUser()) button.hidden=true;
    button.addEventListener("click",()=>editMaterialReference(button.dataset.editMaterial));
  });
}
let editingMaterialReferenceId=null;
function editMaterialReference(id){
  if(isInventoryOnlyUser()){alert("Tu usuario no puede administrar referencias.");return;}
  const item=materialItems.find(x=>x.id===id&&x.active!==false);if(!item)return;
  editingMaterialReferenceId=id;
  $("editMaterialColor").value=item.color||"";
  $("editMaterialReference").value=item.reference||"";
  $("editMaterialReferenceMessage").textContent="Modifica los campos y guarda los cambios. Las existencias de las cuatro medidas se conservarán.";
  $("saveEditMaterialReference").disabled=false;
  $("saveEditMaterialReference").textContent="Guardar cambios";
  $("editMaterialReferenceForm").hidden=false;
  $("editMaterialColor").focus();
  $("editMaterialReferenceForm").scrollIntoView({behavior:"smooth",block:"nearest"});
}
function cancelEditMaterialReference(){
  editingMaterialReferenceId=null;
  $("editMaterialReferenceForm").reset();
  $("editMaterialReferenceForm").hidden=true;
  $("editMaterialReferenceMessage").textContent="";
}
$("cancelEditMaterialReference").addEventListener("click",cancelEditMaterialReference);
$("editMaterialReferenceForm").addEventListener("submit",async event=>{
  event.preventDefault();
  if(isInventoryOnlyUser()){alert("Tu usuario no puede administrar referencias.");return;}
  const id=editingMaterialReferenceId;
  const item=materialItems.find(x=>x.id===id&&x.active!==false);
  if(!item){cancelEditMaterialReference();return;}
  const color=$("editMaterialColor").value.trim().replace(/\s+/g," ").toLocaleUpperCase("es");
  const reference=$("editMaterialReference").value.trim().replace(/\s+/g," ");
  if(!color||!reference){$("editMaterialReferenceMessage").textContent="El color y la referencia no pueden quedar vacíos.";return;}
  const duplicate=materialItems.some(x=>x.id!==id&&x.active!==false&&(x.color||"").toLocaleLowerCase("es")===color.toLocaleLowerCase("es")&&(x.reference||"").toLocaleLowerCase("es")===reference.toLocaleLowerCase("es"));
  if(duplicate){$("editMaterialReferenceMessage").textContent="Ya existe esa referencia para ese color.";return;}
  if(color===item.color&&reference===item.reference){cancelEditMaterialReference();return;}
  const button=$("saveEditMaterialReference");button.disabled=true;button.textContent="Guardando…";
  try{
    await setDoc(doc(db,MATERIAL_COLLECTION,id),{color,reference,updatedAt:serverTimestamp(),updatedBy:auth.currentUser?.email||"Usuario"},{merge:true});
    await addDoc(collection(db,MATERIAL_MOVEMENTS),{referenceId:id,previousColor:item.color||"",previousReference:item.reference||"",color,reference,type:"editar_referencia",user:auth.currentUser?.email||"Usuario",createdAt:serverTimestamp()});
    await setDoc(doc(db,MATERIAL_META_COLLECTION,MATERIAL_META_ID),{lastUser:auth.currentUser?.email||"Usuario",updatedAt:serverTimestamp()},{merge:true});
    cancelEditMaterialReference();
  }catch(error){console.error(error);$("editMaterialReferenceMessage").textContent="No se pudieron guardar los cambios. Verifica los permisos de Firebase.";}
  finally{button.disabled=false;button.textContent="Guardar cambios";}
});
function refreshMaterialReferenceSelect() {
  const select=$("materialReferenceSelect"), current=select.value;
  const active=sortedMaterialItems();
  select.innerHTML='<option value="">Selecciona una referencia</option>'+active.map(item=>`<option value="${inventoryEscape(item.id)}">${inventoryEscape(item.color)} · ${inventoryEscape(item.reference)}</option>`).join("");
  if(active.some(x=>x.id===current)) select.value=current;
  updateMaterialCalculation();
}
function selectedMaterialItem() { return materialItems.find(x=>x.id===$("materialReferenceSelect").value && x.active!==false); }
function updateMaterialCalculation() {
  const item=selectedMaterialItem(), measure=$("materialMeasureSelect").value;
  $("materialReferenceField").hidden=true;
  $("materialMeasureLabel").hidden=true;
  const showCalculation=!!item && !!measure;
  $("materialCalculation").hidden=!showCalculation;
  const current=showCalculation?Number(item[measure]||0):null;
  const amountText=$("materialDelta").value.trim(), amount=amountText===""?null:Number(amountText);
  const sign=Number($("materialDeltaSign").value || 1), delta=amount===null?null:Math.abs(amount)*sign;
  $("materialCurrentQuantity").textContent=current===null?"—":current.toLocaleString("es-CO");
  const result=current!==null && delta!==null && Number.isFinite(delta)?current+delta:null;
  $("materialNewQuantity").textContent=result===null?"—":result.toLocaleString("es-CO");
  const valid=showCalculation && amount!==null && Number.isInteger(amount) && amount>0 && result>=0 && !materialBusy && materialReady;
  $("saveMaterialQuantity").disabled=!valid;
  $("materialQuantityMessage").textContent=!item?"Selecciona una referencia.":!measure?"Selecciona la medida que deseas modificar.":amountText===""?"Elige sumar o restar e indica la cantidad.":!Number.isInteger(amount)||amount<=0?"La cantidad debe ser un número entero mayor que cero.":result<0?"La cantidad final no puede ser negativa.":"Revisa el resultado y pulsa Actualizar inventario.";
  $("materialQuantityMessage").classList.toggle("error",!!showCalculation && result!==null && result<0);
}
async function removeMaterialReference(id) {
  if(isInventoryOnlyUser()){alert("Tu usuario no puede administrar referencias.");return;}
  const item=materialItems.find(x=>x.id===id); if(!item)return;
  if(!confirm(`¿Retirar “${item.reference}” del color ${item.color}? Su historial se conservará.`))return;
  try {
    await setDoc(doc(db,MATERIAL_COLLECTION,id),{active:false,updatedAt:serverTimestamp()},{merge:true});
    await addDoc(collection(db,MATERIAL_MOVEMENTS),{referenceId:id,color:item.color,reference:item.reference,type:"retirar_referencia",user:auth.currentUser?.email||"Usuario",createdAt:serverTimestamp()});
    await setDoc(doc(db,MATERIAL_META_COLLECTION,MATERIAL_META_ID),{lastUser:auth.currentUser?.email||"Usuario",updatedAt:serverTimestamp()},{merge:true});
  } catch(error){console.error(error);alert("No se pudo retirar la referencia. Verifica los permisos de Firestore.");}
}
function downloadMaterialExcel() {
  const button=$("downloadMaterialExcelButton"), original=button.textContent;
  if(!materialReady){alert("Espera a que el inventario termine de sincronizarse antes de descargarlo.");return;}
  button.disabled=true;button.textContent="Preparando Excel…";
  try {
    const items=sortedMaterialItems();
    const rows=[["INVENTARIO DE MATERIAL"],["Última actualización",$("materialLastUser").textContent,"Fecha",$("materialLastDate").textContent],[],["N.º","COLOR","REFERENCIA",...MATERIAL_MEASURES.map(m=>m.label)]];
    items.forEach((item,index)=>rows.push([index+1,item.color,item.reference,...MATERIAL_MEASURES.map(m=>Number(item[m.key]||0))]));
    rows.push(["","","TOTALES",...MATERIAL_MEASURES.map(m=>items.reduce((sum,item)=>sum+Number(item[m.key]||0),0))]);
    const ws=XLSX.utils.aoa_to_sheet(rows);ws["!cols"]=[{wch:8},{wch:18},{wch:22},{wch:13},{wch:13},{wch:13},{wch:13}];
    const border={top:{style:"thin",color:{rgb:"18201E"}},bottom:{style:"thin",color:{rgb:"18201E"}},left:{style:"thin",color:{rgb:"18201E"}},right:{style:"thin",color:{rgb:"18201E"}}};
    const style=(r,c,extra)=>{const a=XLSX.utils.encode_cell({r,c});ws[a]||={t:"s",v:""};ws[a].s={...(ws[a].s||{}),...extra,border};};
    for(let c=0;c<7;c++)style(0,c,{fill:{fgColor:{rgb:"173D35"}},font:{bold:true,color:{rgb:"FFFFFF"},sz:16},alignment:{horizontal:"center"}});
    for(let c=0;c<7;c++)style(3,c,{fill:{fgColor:{rgb:"EAF1ED"}},font:{bold:true,color:{rgb:"173D35"}},alignment:{horizontal:"center"}});
    for(let r=4;r<rows.length-1;r++)for(let c=0;c<7;c++)style(r,c,{fill:{fgColor:{rgb:r%2?"FFFFFF":"F5F6F5"}},font:{bold:c>=3},alignment:{horizontal:"center"},numFmt:c>=3?'#,##0':'General'});
    for(let c=0;c<7;c++)style(rows.length-1,c,{fill:{fgColor:{rgb:"FFF2D2"}},font:{bold:true},alignment:{horizontal:"center"},numFmt:c>=3?'#,##0':'General'});
    const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,"Inventario Material");
    XLSX.writeFile(wb,`Inventario_Material_${new Date().toISOString().slice(0,10)}.xlsx`);
  } catch(error){console.error(error);alert("No se pudo generar el Excel del inventario de material.");}
  finally{button.disabled=false;button.textContent=original;}
}
function startMaterialInventory() {
  if(materialUnsubscribe)materialUnsubscribe();
  if(materialMetaUnsubscribe)materialMetaUnsubscribe();
  materialReady=false;setMaterialStatus("Conectando inventario compartido…");
  $("materialTableBody").innerHTML='<tr><td colspan="7" class="inventory-empty">Conectando con Firebase…</td></tr>';
  materialUnsubscribe=onSnapshot(collection(db,MATERIAL_COLLECTION),snapshot=>{
    materialItems=snapshot.docs.map(d=>({id:d.id,...d.data()})).filter(x=>x.active!==false);
    materialReady=true;renderMaterialTable();setMaterialStatus("Sincronizado en tiempo real","success");
    if(!$("materialReferencesModal").hidden)renderMaterialReferenceManager();
    refreshMaterialReferenceSelect();
  },error=>{
    console.error(error);setMaterialStatus("No se pudo sincronizar. Revisa permisos de Firebase.","error");
    $("materialTableBody").innerHTML='<tr><td colspan="7" class="inventory-empty">No se pudo cargar el inventario. Verifica la conexión y los permisos de Firestore.</td></tr>';
  });
  materialMetaUnsubscribe=onSnapshot(doc(db,MATERIAL_META_COLLECTION,MATERIAL_META_ID),snap=>renderMaterialMeta(snap.exists()?snap.data():{}),error=>console.error(error));
}
// Ajustes rápidos: los toques seguidos se agrupan y se envían juntos a Firebase.
async function flushMaterialAdjustment(key) {
  materialAdjustmentTimers.delete(key);
  const delta=Number(materialPendingAdjustments.get(key)||0);
  if (!delta) return;
  materialPendingAdjustments.delete(key);
  const [itemId,measureKey]=key.split("::");
  const item=materialItems.find(x=>x.id===itemId&&x.active!==false);
  const measure=MATERIAL_MEASURES.find(x=>x.key===measureKey);
  if (!item||!measure) { renderMaterialTable(); return; }
  const movementRef=doc(collection(db,MATERIAL_MOVEMENTS));
  const ref=doc(db,MATERIAL_COLLECTION,item.id);
  const meta=doc(db,MATERIAL_META_COLLECTION,MATERIAL_META_ID);
  try {
    await runTransaction(db,async transaction=>{
      const snap=await transaction.get(ref);
      if(!snap.exists()||snap.data().active===false)throw new Error("La referencia ya no está disponible.");
      const previous=Number(snap.data()[measure.key]||0),next=previous+delta;
      if(next<0)throw new Error("No hay existencias suficientes para realizar ese descuento.");
      transaction.update(ref,{[measure.key]:next,updatedAt:serverTimestamp(),updatedBy:auth.currentUser?.email||"Usuario"});
      transaction.set(movementRef,{
        referenceId:item.id,color:item.color,reference:item.reference,
        measure:measure.key,measureLabel:measure.label,previous,delta,result:next,
        type:delta>0?"entrada":"salida",user:auth.currentUser?.email||"Usuario",
        createdAt:serverTimestamp(),units:Math.abs(delta)
      });
      transaction.set(meta,{lastUser:auth.currentUser?.email||"Usuario",updatedAt:serverTimestamp()},{merge:true});
    });
  } catch(error) {
    console.error("No se pudo actualizar el inventario de material:",error);
    alert(error.message||"No se pudo actualizar la existencia. Verifica la conexión y los permisos de Firebase.");
  } finally {
    renderMaterialTable();
    if(materialPendingAdjustments.has(key)) scheduleMaterialAdjustment(key);
  }
}
function scheduleMaterialAdjustment(key) {
  const previousTimer=materialAdjustmentTimers.get(key);
  if(previousTimer)clearTimeout(previousTimer);
  materialAdjustmentTimers.set(key,setTimeout(()=>flushMaterialAdjustment(key),MATERIAL_ADJUSTMENT_DEBOUNCE_MS));
}
let activeMaterialCellAdjustment = null;
$("materialTableBody").addEventListener("click",event=>{
  const button=event.target.closest("[data-material-item][data-material-measure][data-material-sign]");
  if(!button||!materialReady)return;
  const item=materialItems.find(x=>x.id===button.dataset.materialItem&&x.active!==false);
  const measure=MATERIAL_MEASURES.find(x=>x.key===button.dataset.materialMeasure);
  const sign=Number(button.dataset.materialSign);
  if(!item||!measure||![-1,1].includes(sign))return;
  activeMaterialCellAdjustment={itemId:item.id,measureKey:measure.key,sign};
  $("materialCellAdjustmentTitle").textContent=sign>0?"Agregar existencias":"Restar existencias";
  $("materialCellAdjustmentDescription").textContent=`${item.color} · ${item.reference} · ${measure.label}. Existencia actual: ${materialDisplayedValue(item,measure.key).toLocaleString("es-CO")}.`;
  $("materialCellAdjustmentAmount").value="";
  $("materialCellAdjustmentMessage").textContent=sign>0?"Escribe cuántas unidades deseas agregar.":"Escribe cuántas unidades deseas restar.";
  $("confirmMaterialCellAdjustment").disabled=false;
  openInventoryModal("materialCellAdjustmentModal");
  $("materialCellAdjustmentAmount").focus();
});
function closeMaterialCellAdjustmentModal(){
  closeInventoryModal("materialCellAdjustmentModal");
  activeMaterialCellAdjustment=null;
}
$("closeMaterialCellAdjustment").addEventListener("click",closeMaterialCellAdjustmentModal);
$("cancelMaterialCellAdjustment").addEventListener("click",closeMaterialCellAdjustmentModal);
$("materialCellAdjustmentModal").addEventListener("click",event=>{
  if(event.target.id==="materialCellAdjustmentModal")closeMaterialCellAdjustmentModal();
});
$("materialCellAdjustmentForm").addEventListener("submit",async event=>{
  event.preventDefault();
  if(!activeMaterialCellAdjustment||!materialReady)return;
  const amount=Number($("materialCellAdjustmentAmount").value);
  if(!Number.isInteger(amount)||amount<1){$("materialCellAdjustmentMessage").textContent="Ingresa un número entero mayor que cero.";return;}
  const {itemId,measureKey,sign}=activeMaterialCellAdjustment;
  const item=materialItems.find(x=>x.id===itemId&&x.active!==false);
  const measure=MATERIAL_MEASURES.find(x=>x.key===measureKey);
  if(!item||!measure){closeMaterialCellAdjustmentModal();return;}
  if(sign<0&&amount>materialDisplayedValue(item,measureKey)){
    $("materialCellAdjustmentMessage").textContent="No puedes restar más unidades de las existencias disponibles.";
    return;
  }
  const key=materialPendingKey(itemId,measureKey);
  const confirmButton=$("confirmMaterialCellAdjustment");
  confirmButton.disabled=true;confirmButton.textContent="Actualizando…";
  try{
    const pendingTimer=materialAdjustmentTimers.get(key);
    if(pendingTimer){clearTimeout(pendingTimer);materialAdjustmentTimers.delete(key);}
    const pending=Number(materialPendingAdjustments.get(key)||0);
    if(pending){await flushMaterialAdjustment(key);}
    materialPendingAdjustments.set(key,sign*amount);
    await flushMaterialAdjustment(key);
    closeMaterialCellAdjustmentModal();
  }catch(error){
    console.error("No se pudo actualizar la cantidad:",error);
    $("materialCellAdjustmentMessage").textContent=error.message||"No se pudo actualizar la existencia. Inténtalo de nuevo.";
  }finally{
    confirmButton.disabled=false;confirmButton.textContent="OK";
    renderMaterialTable();
  }
});

$("openMaterialReferencesButton").addEventListener("click",()=>{if(isInventoryOnlyUser())return;renderMaterialReferenceManager();openInventoryModal("materialReferencesModal");});
$("downloadMaterialExcelButton").addEventListener("click",downloadMaterialExcel);
$("materialInventoryBack").addEventListener("click",showHome);
$("addMaterialReferenceForm").addEventListener("submit",async event=>{
  event.preventDefault();if(isInventoryOnlyUser()){alert("Tu usuario no puede agregar referencias.");return;}
  const color=$("newMaterialColor").value.trim().replace(/\s+/g," ").toLocaleUpperCase("es"), reference=$("newMaterialReference").value.trim().replace(/\s+/g," ");
  const values={l175:Number($("newMaterialL175").value),s145:Number($("newMaterialS145").value),l19:Number($("newMaterialL19").value),s15:Number($("newMaterialS15").value)};
  if(!color||!reference||Object.values(values).some(v=>!Number.isInteger(v)||v<0))return;
  if(materialItems.some(x=>x.active!==false&&x.color.toLocaleLowerCase("es")===color.toLocaleLowerCase("es")&&x.reference.toLocaleLowerCase("es")===reference.toLocaleLowerCase("es"))){alert("Esa referencia ya está registrada para ese color.");return;}
  try{
    const ref=doc(collection(db,MATERIAL_COLLECTION));
    await setDoc(ref,{color,reference,...values,active:true,createdAt:serverTimestamp(),updatedAt:serverTimestamp(),createdBy:auth.currentUser?.email||"Usuario"});
    await addDoc(collection(db,MATERIAL_MOVEMENTS),{referenceId:ref.id,color,reference,type:"agregar_referencia",user:auth.currentUser?.email||"Usuario",createdAt:serverTimestamp()});
    await setDoc(doc(db,MATERIAL_META_COLLECTION,MATERIAL_META_ID),{lastUser:auth.currentUser?.email||"Usuario",updatedAt:serverTimestamp()},{merge:true});
    event.target.reset();["newMaterialL175","newMaterialS145","newMaterialL19","newMaterialS15"].forEach(id=>$(id).value="0");
  }catch(error){console.error(error);alert("No se pudo agregar la referencia. Verifica los permisos de Firestore.");}
});
function setMaterialAdjustmentSign(sign) {
  $("materialDeltaSign").value=String(sign);
  document.querySelectorAll("[data-material-sign]").forEach(button=>{
    const active=Number(button.dataset.materialSign)===Number(sign);
    button.classList.toggle("is-active",active);
    button.setAttribute("aria-pressed",String(active));
  });
  updateMaterialCalculation();
}
document.querySelectorAll("[data-material-sign]").forEach(button=>button.addEventListener("click",()=>setMaterialAdjustmentSign(button.dataset.materialSign)));
$("materialReferenceSelect").addEventListener("change",()=>{$("materialMeasureSelect").value="";$("materialDelta").value="";setMaterialAdjustmentSign(1);});
$("materialMeasureSelect").addEventListener("change",()=>{$("materialDelta").value="";setMaterialAdjustmentSign(1);});
$("materialDelta").addEventListener("input",updateMaterialCalculation);
$("materialQuantityForm").addEventListener("submit",async event=>{
  event.preventDefault();const item=selectedMaterialItem(),measure=$("materialMeasureSelect").value,amount=Number($("materialDelta").value),delta=amount*Number($("materialDeltaSign").value||1);
  if(!item||!MATERIAL_MEASURES.some(m=>m.key===measure)||!Number.isInteger(amount)||amount<=0)return;
  materialBusy=true;updateMaterialCalculation();
  const movementRef=doc(collection(db,MATERIAL_MOVEMENTS)),ref=doc(db,MATERIAL_COLLECTION,item.id),meta=doc(db,MATERIAL_META_COLLECTION,MATERIAL_META_ID);
  try{
    await runTransaction(db,async transaction=>{
      const snap=await transaction.get(ref);if(!snap.exists()||snap.data().active===false)throw new Error("La referencia ya no está disponible.");
      const previous=Number(snap.data()[measure]||0),next=previous+delta;if(next<0)throw new Error("La cantidad final no puede ser negativa. Actualiza la pantalla y vuelve a intentar.");
      transaction.update(ref,{[measure]:next,updatedAt:serverTimestamp(),updatedBy:auth.currentUser?.email||"Usuario"});
      transaction.set(movementRef,{referenceId:item.id,color:item.color,reference:item.reference,measure,measureLabel:MATERIAL_MEASURES.find(m=>m.key===measure).label,previous,delta,result:next,type:delta>0?"entrada":"salida",user:auth.currentUser?.email||"Usuario",createdAt:serverTimestamp()});
      transaction.set(meta,{lastUser:auth.currentUser?.email||"Usuario",updatedAt:serverTimestamp()},{merge:true});
    });
    closeInventoryModal("materialQuantityModal");$("materialQuantityForm").reset();$("materialQuickContext").textContent="";setMaterialAdjustmentSign(1);
  }catch(error){console.error(error);alert(error.message||"No se pudo actualizar la cantidad. Verifica los permisos de Firestore.");}
  finally{materialBusy=false;updateMaterialCalculation();}
});

// Respaldo local temporal para recuperar datos de producción de cada dispositivo.
(function setupProductionBackupExport(){
  const button = document.getElementById("exportProductionBackup");
  if (!button) return;
  button.addEventListener("click", () => {
    const keys = [
      "kroki_programaciones_v1",
      "kroki_produccion_capellada_v1",
      "kroki_produccion_correas_v1",
      "kroki_produccion_planta_v1",
      "kroki_produccion_pegue_v1",
      "kroki_produccion_linea_v1",
      "kroki_registros_operarios_v1",
      "kroki_registros_operarios_drafts_v1"
    ];
    const entries = {};
    keys.forEach(key => { const value = localStorage.getItem(key); if (value !== null) entries[key] = value; });
    const backup = { app: "KROKICOL Gestor de Producción", exportedAt: new Date().toISOString(), origin: location.origin, data: entries };
    const blob = new Blob([JSON.stringify(backup, null, 2)], {type:"application/json"});
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `respaldo-produccion-kroki-${new Date().toISOString().slice(0,10)}.json`;
    document.body.appendChild(link); link.click(); link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
    const status = document.getElementById("backupStatus");
    if (status) status.textContent = `Respaldo descargado. Se incluyeron ${Object.keys(entries).length} grupos de datos.`;
  });
})();



/* UX: los campos numéricos que comienzan en cero quedan vacíos al enfocarlos,
   para que el usuario pueda escribir directamente sin tener que borrar el 0. */
document.addEventListener("focusin", (event) => {
  const field = event.target;
  if (!(field instanceof HTMLInputElement) || field.type !== "number") return;
  if (field.value.trim() === "0") {
    field.value = "";
    field.dispatchEvent(new Event("input", { bubbles: true }));
  }
});
