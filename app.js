"use strict";
// App de Simona — versión 2.6 (pareja al Excel 2.6).
// Frase del día (con estrellas), agenda (con «Hoy», «Próximos días», filtros y «+ Apuntar»), pasar lista, cobros,
// gastos (con foto del ticket) y Deporte (deporte.js).
// Lee datos_app.json (lo escribe el Excel) y deja cada acción como un archivo en Entrada/.

const CFG = window.APP_CONFIG || {};
const DEMO = !CFG.clientId;
const GRAPH = "https://graph.microsoft.com/v1.0/me/drive/root:/";
const MSAL_URL = "https://cdn.jsdelivr.net/npm/@azure/msal-browser@3/lib/msal-browser.min.js";
const SCOPES = ["Files.ReadWrite", "User.Read"];
const CODIGOS = ["C", "A", "C2", "A2", "X"];

// ---------- Textos ----------
const T = {
  es: {
    inicio: "Inicio", gasto: "Gasto", cobros: "Cobros", agenda: "Agenda", ajustes: "Ajustes",
    hola: "Hola, {n}", fraseDia: "Frase del día", ayer: "Ayer", hoy: "Hoy", nadaHoy: "Hoy no hay nada en la agenda.",
    apuntar: "Apuntar gasto", sinc: "Sincronizado con OneDrive · {h}", sincNunca: "Aún sin sincronizar",
    sinConex: "Sin internet: todo se envía cuando vuelva", pendientes: "{n} por enviar",
    nuevoGasto: "Nuevo gasto", categoria: "Categoría", subcategoria: "Subcategoría", fecha: "Fecha",
    importe: "Importe", moneda: "Moneda", nota: "Nota (opcional)", guardar: "Guardar",
    foto: "Foto del ticket", hacerFoto: "Hacer foto del ticket", quitarFoto: "Quitar foto",
    errCat: "Elige una categoría", errSub: "Elige una subcategoría", errImp: "Escribe un importe mayor que 0",
    errFecha: "Elige la fecha", guardado: "Guardado. Se envía a OneDrive.", guardadoDemo: "Guardado (modo ejemplo: no se envía).",
    ultimos: "Últimos envíos", pend: "por enviar", env: "enviado", enExcel: "en el Excel", quitar: "Quitar",
    quitarQ: "¿Quitar esto? Todavía no se ha enviado.", errEspacio: "No queda espacio en el teléfono para la foto.",
    sinCats: "Todavía no hay categorías. Abre el Excel en el ordenador para que las mande.",
    actualizada: "Agenda del Excel del {f}", cancelada: "cancelada", tocaLista: "Toca una clase para pasar lista.",
    pasarLista: "Pasar lista", listaPasada: "lista ✓", noVino: "No vino", anadirAlumno: "Añadir alumno a esta clase",
    elegirAlumno: "Elige un alumno…", errLista: "Marca al menos un alumno", listaGuardada: "Lista guardada.",
    futura: "Se puede pasar lista desde el día de la clase.", volver: "Volver", sinAlumnosClase: "Esta clase no tiene alumnos. Añade los que vinieron.",
    leyenda: "C cobrada · A pendiente · C2 / A2 dos horas",
    cobrosTit: "Clases por cobrar", nadieDebe: "Nadie tiene clases pendientes de cobro.", clases: "{n} clases", clase1: "1 clase",
    delTelefono: "apuntada en el teléfono", fechaCobro: "Fecha del cobro", total: "Total", guardarCobro: "Guardar cobro",
    errCobro: "Marca al menos una clase", cobroGuardado: "Cobro guardado.", marcaPaga: "Marca las clases que paga:",
    notaGuardada: "Gracias, guardado.",
    idioma: "Idioma", monedaDef: "Moneda por defecto", carpeta: "Carpeta de OneDrive",
    comprobar: "Comprobar", guardarCarpeta: "Guardar carpeta", carpetaOk: "Encontrados los datos del Excel ✓",
    carpetaNo: "No encuentro datos_app.json en esa carpeta.", cuenta: "Cuenta", salir: "Cerrar sesión",
    actualizar: "Actualizar ahora", version: "Versión", instalar: "Instalar la app",
    entrarTit: "Bienvenida", entrarTxt: "Entra con tu cuenta de Microsoft (la misma de OneDrive). Solo hace falta la primera vez.",
    entrar: "Entrar con Microsoft", reentrar: "Hay que volver a entrar en la cuenta de Microsoft.",
    demo: "Modo ejemplo: datos de prueba, no se envía nada a OneDrive.",
    errRed: "No se pudo sincronizar. Se volverá a intentar.", nodatos: "Aún no hay datos del Excel en esa carpeta. Abre el Excel en el ordenador.",
    sinfrase: "La frase llegará cuando se abra el Excel en el ordenador.", nada: "Nada",
    semanaAnt: "Semana anterior", semanaSig: "Semana siguiente", lei: "Lei", eur: "€",
    tGasto: "Gasto", tLista: "Lista", tCobro: "Cobro", tNota: "Frase",
    disponible: "Disponible", facturado: "Facturado {m}", gastado: "Gastado {m}",
    cobradoPend: "Cobrado {c} ({p} %) · Pendiente {f}", delPresu: "{p} % del presupuesto ({t})", cifrasDe: "Cifras del Excel del {f}",
    jBoton: "Palabra del día", jTitulo: "Palabra del día", jRacha: "Racha: {n}", jIntento: "Intento {n}/6", jEnviar: "ENVIAR",
    jCorta: "Faltan letras", jNoExiste: "Esa palabra no está en la lista", jBien: "¡Muy bien! Acertada en {n}/6", jEra: "La palabra era",
    jSignificado: "Ver el significado", jJugadas: "jugadas", jGanadas: "acertadas", jRachaC: "racha", jMejor: "mejor racha",
    jOtra: "Otra palabra", jHecha: "hecha ✓",
    jAyuda: "Adivina la palabra de 5 letras en 6 intentos. Verde: la letra está en su sitio. Naranja: está, pero en otro sitio. Gris: no está.",
    datosViejos: "Los datos del Excel son del {f} (hace {d} días). Abre el Excel en el ordenador para ponerlos al día.",
    masDeUnMes: "En naranja, las clases de hace más de un mes.", claseSuelta: "Clase suelta", fechaClase: "Día de la clase",
    sueltaAyuda: "Para una clase que no está en la agenda. Añade el alumno y marca C o A.", errFechaFutura: "La clase no puede ser de un día futuro.",
    cumpleTit: "¡Feliz cumpleaños, {n}!", cumpleTxt: "Toca las velas para apagarlas, o sopla.", soplar: "Soplar 🎤",
    cumpleFin: "¡Que se cumplan todos tus deseos! 🎉", sinMicro: "Sin micrófono: toca las velas.",
    proximos: "Próximos días", verTodo: "Todo", verClases: "Clases", verMio: "Lo mío", apuntarAg: "Apuntar",
    apTit: "Apuntar", apQue: "¿Qué?", apQuePh: "Por ejemplo: Cena con Ioana", apTipo: "Tipo (opcional)", apCuando: "¿Cuándo?",
    apManana: "Mañana", apOtroDia: "Otro día", apVarios: "Varios días", apHasta: "Hasta", apHora: "¿A qué hora?", apTodoDia: "Todo el día",
    apAUnaHora: "A una hora", apDura: "Dura", apRepetir: "Repetir", apNo: "No", apSemana: "Cada semana", apSemana2: "Cada 2 semanas", apLV: "De lunes a viernes",
    apMes: "Cada mes", apAnio: "Cada año", apAvisar: "Avisarme (en el Excel)", apMismoDia: "El mismo día", apDiaAntes: "El día antes",
    apSemanaAntes: "Una semana antes", apImportante: "★ Importante", apErrQue: "Escribe qué es", apErrHasta: "El último día tiene que ser después del primero",
    apErrHora: "Elige la hora", apGuardado: "Apuntado. Llega al Excel al abrirlo.", apUltimos: "Últimos apuntes", porRecoger: "por recoger",
    deshacer: "Deshacer", deshecho: "↩ deshecho", faltaExcel: "falta el Excel", tAnular: "Deshacer",
    deshacerQ: "¿Deshacer esto?", deshacerEnv: "Ya se envió a OneDrive. El Excel lo quitará la próxima vez que se abra.",
    deshacerHecho: "Deshecho.", noAnular: "El Excel ya lo ha recogido: corrígelo en el Excel.", deshacerAyuda: "«Deshacer» solo en lo apuntado desde que abriste la app (como mucho los 5 últimos). Lo de antes se corrige en el Excel.",
    tApunte: "Apunte", diasN: "{n} días", apSale: "Sale (primer día)", apLlega: "Llega (último día, opcional)", sale: "sale {h}", llega: "llega {h}",
    tipos: { "Casa y familia": "Casa y familia", "Médico y citas": "Médico y citas", "Viajes": "Viajes", "Ocio y amigos": "Ocio y amigos",
      "Recados y papeles": "Recados y papeles", "Compromisos": "Compromisos" }
  },
  ro: {
    inicio: "Acasă", gasto: "Cheltuială", cobros: "Încasări", agenda: "Agenda", ajustes: "Setări",
    hola: "Bună, {n}", fraseDia: "Fraza zilei", ayer: "Ieri", hoy: "Azi", nadaHoy: "Azi nu e nimic în agendă.",
    apuntar: "Notează o cheltuială", sinc: "Sincronizat cu OneDrive · {h}", sincNunca: "Încă nesincronizat",
    sinConex: "Fără internet: totul se trimite când revine", pendientes: "{n} de trimis",
    nuevoGasto: "Cheltuială nouă", categoria: "Categorie", subcategoria: "Subcategorie", fecha: "Data",
    importe: "Suma", moneda: "Moneda", nota: "Notă (opțional)", guardar: "Salvează",
    foto: "Poza bonului", hacerFoto: "Fă o poză la bon", quitarFoto: "Șterge poza",
    errCat: "Alege o categorie", errSub: "Alege o subcategorie", errImp: "Scrie o sumă mai mare ca 0",
    errFecha: "Alege data", guardado: "Salvat. Se trimite la OneDrive.", guardadoDemo: "Salvat (mod exemplu: nu se trimite).",
    ultimos: "Ultimele trimiteri", pend: "de trimis", env: "trimis", enExcel: "în Excel", quitar: "Șterge",
    quitarQ: "Ștergi asta? Încă nu a fost trimisă.", errEspacio: "Nu mai e loc în telefon pentru poză.",
    sinCats: "Încă nu sunt categorii. Deschide Excelul pe calculator ca să le trimită.",
    actualizada: "Agenda din Excel de la {f}", cancelada: "anulată", tocaLista: "Atinge o oră ca să faci prezența.",
    pasarLista: "Prezența", listaPasada: "prezență ✓", noVino: "Absent", anadirAlumno: "Adaugă un elev la această oră",
    elegirAlumno: "Alege un elev…", errLista: "Marchează cel puțin un elev", listaGuardada: "Prezența a fost salvată.",
    futura: "Prezența se poate face din ziua orei.", volver: "Înapoi", sinAlumnosClase: "Ora nu are elevi. Adaugă-i pe cei care au venit.",
    leyenda: "C plătită · A de plată · C2 / A2 două ore",
    cobrosTit: "Ore de încasat", nadieDebe: "Nimeni nu are ore de plată.", clases: "{n} ore", clase1: "1 oră",
    delTelefono: "notată în telefon", fechaCobro: "Data încasării", total: "Total", guardarCobro: "Salvează încasarea",
    errCobro: "Marchează cel puțin o oră", cobroGuardado: "Încasarea a fost salvată.", marcaPaga: "Marchează orele pe care le plătește:",
    notaGuardada: "Mulțumesc, salvat.",
    idioma: "Limba", monedaDef: "Moneda implicită", carpeta: "Dosarul din OneDrive",
    comprobar: "Verifică", guardarCarpeta: "Salvează dosarul", carpetaOk: "Am găsit datele din Excel ✓",
    carpetaNo: "Nu găsesc datos_app.json în acest dosar.", cuenta: "Cont", salir: "Ieși din cont",
    jBoton: "Cuvântul zilei", jTitulo: "Cuvântul zilei", jRacha: "Serie: {n}", jIntento: "Încercarea {n}/6", jEnviar: "TRIMITE",
    jCorta: "Lipsesc litere", jNoExiste: "Cuvântul nu e în listă", jBien: "Foarte bine! Ghicit din {n}/6", jEra: "Cuvântul era",
    jSignificado: "Vezi definiția", jJugadas: "jucate", jGanadas: "ghicite", jRachaC: "serie", jMejor: "cea mai bună serie",
    jOtra: "Alt cuvânt", jHecha: "gata ✓",
    jAyuda: "Ghicește cuvântul de 5 litere din 6 încercări. Verde: litera e la locul ei. Portocaliu: există, dar în alt loc. Gri: nu există.",
    actualizar: "Actualizează acum", version: "Versiunea", instalar: "Instalează aplicația",
    entrarTit: "Bun venit", entrarTxt: "Intră cu contul tău Microsoft (același de la OneDrive). E nevoie doar prima dată.",
    entrar: "Intră cu Microsoft", reentrar: "Trebuie să intri din nou în contul Microsoft.",
    demo: "Mod exemplu: date de probă, nu se trimite nimic la OneDrive.",
    errRed: "Nu s-a putut sincroniza. Se încearcă din nou.", nodatos: "Încă nu sunt date din Excel în acest dosar. Deschide Excelul pe calculator.",
    sinfrase: "Fraza vine când se deschide Excelul pe calculator.", nada: "Nimic",
    semanaAnt: "Săptămâna trecută", semanaSig: "Săptămâna următoare", lei: "Lei", eur: "€",
    tGasto: "Cheltuială", tLista: "Prezență", tCobro: "Încasare", tNota: "Frază",
    disponible: "Disponibil", facturado: "Facturat {m}", gastado: "Cheltuit {m}",
    cobradoPend: "Încasat {c} ({p} %) · De încasat {f}", delPresu: "{p} % din buget ({t})", cifrasDe: "Cifre din Excel de la {f}",
    datosViejos: "Datele din Excel sunt din {f} (acum {d} zile). Deschide Excelul pe calculator ca să le actualizezi.",
    masDeUnMes: "Cu portocaliu, orele de acum mai mult de o lună.", claseSuelta: "Oră în plus", fechaClase: "Ziua orei",
    sueltaAyuda: "Pentru o oră care nu e în agendă. Adaugă elevul și marchează C sau A.", errFechaFutura: "Ora nu poate fi într-o zi viitoare.",
    cumpleTit: "La mulți ani, {n}!", cumpleTxt: "Atinge lumânările ca să le stingi, sau suflă.", soplar: "Suflă 🎤",
    cumpleFin: "Să ți se împlinească toate dorințele! 🎉", sinMicro: "Fără microfon: atinge lumânările.",
    proximos: "Zilele următoare", verTodo: "Tot", verClases: "Ore", verMio: "Ale mele", apuntarAg: "Notează",
    apTit: "Notează", apQue: "Ce?", apQuePh: "De exemplu: Cină cu Ioana", apTipo: "Tip (opțional)", apCuando: "Când?",
    apManana: "Mâine", apOtroDia: "Altă zi", apVarios: "Mai multe zile", apHasta: "Până la", apHora: "La ce oră?", apTodoDia: "Toată ziua",
    apAUnaHora: "La o oră", apDura: "Durează", apRepetir: "Repetă", apNo: "Nu", apSemana: "În fiecare săptămână", apSemana2: "La 2 săptămâni", apLV: "De luni până vineri",
    apMes: "În fiecare lună", apAnio: "În fiecare an", apAvisar: "Amintește-mi (în Excel)", apMismoDia: "În aceeași zi", apDiaAntes: "Cu o zi înainte",
    apSemanaAntes: "Cu o săptămână înainte", apImportante: "★ Important", apErrQue: "Scrie ce este", apErrHasta: "Ultima zi trebuie să fie după prima",
    apErrHora: "Alege ora", apGuardado: "Notat. Ajunge în Excel când îl deschizi.", apUltimos: "Ultimele notițe", porRecoger: "de preluat",
    deshacer: "Anulează", deshecho: "↩ anulat", faltaExcel: "lipsește Excelul", tAnular: "Anulare",
    deshacerQ: "Anulezi asta?", deshacerEnv: "A fost deja trimisă la OneDrive. Excelul o va șterge data viitoare când se deschide.",
    deshacerHecho: "Anulat.", noAnular: "Excelul l-a preluat deja: corectează în Excel.", deshacerAyuda: "«Anulează» doar la ce ai notat de când ai deschis aplicația (cel mult ultimele 5). Ce e mai vechi se corectează în Excel.",
    tApunte: "Notiță", diasN: "{n} zile", apSale: "Plecare (prima zi)", apLlega: "Sosire (ultima zi, opțional)", sale: "pleacă {h}", llega: "sosește {h}",
    tipos: { "Casa y familia": "Casă și familie", "Médico y citas": "Medic și programări", "Viajes": "Călătorii", "Ocio y amigos": "Timp liber și prieteni",
      "Recados y papeles": "Cumpărături și acte", "Compromisos": "Angajamente" }
  }
};

// ---------- Estado guardado en el teléfono ----------
function lee(k, def) { try { const v = localStorage.getItem("simona." + k); return v ? JSON.parse(v) : def; } catch (e) { return def; } }
function guarda(k, v) { try { localStorage.setItem("simona." + k, JSON.stringify(v)); return true; } catch (e) { return false; } }

const ajustes = Object.assign({ idioma: "es", moneda: "RON", carpeta: CFG.carpeta || "Control clases/App" }, lee("ajustes", {}));
let datos = lee("datos", null);           // último datos_app.json
let ultimaSinc = lee("ultimaSinc", null);
let cola = lee("cola", []);               // acciones: {id, tipo, archivo, texto, estado, resumen, foto?}
// Lo hecho en el teléfono que el Excel aún no ha recogido (se borra cuando datos_app.json lo trae en «importados»):
let marcas = lee("marcas", {});           // {idClase: {acc, l: {idAlumno: código}}}
let cobrados = lee("cobrados", {});       // {"idAlumno|fecha": acc}
let notas = lee("notas", {});             // {idFrase: {n, acc}}
// 2.6: apuntes de la agenda y entrenos hechos en el teléfono que el Excel aún no ha recogido (clave = id de la acción)
let apuntesTel = lee("apuntes", {});      // {acc: {f0, f1, h, d, que, tipo, rep, imp}}
let entrenosTel = lee("entrenos", {});    // {acc: {f, ini, fin, min, act}}
let vista = "Inicio", semana = 0, aviso = "", sincronizando = false, ultimoIntento = 0;
let pca = null, cuenta = null, instalable = null, listo = DEMO;
let volverDe = "Inicio";
let claseAbierta = null, listaTmp = {}, extrasTmp = [], alumnoCobro = null, cobroSel = {}, fechaCobro = "";
const form = { cat: "", sub: "", fecha: "", importe: "", moneda: ajustes.moneda, nota: "", error: "", foto: null };

function t(k, v) { let s = (T[ajustes.idioma] || T.es)[k] || T.es[k] || k; if (v) for (const x in v) s = s.replace("{" + x + "}", v[x]); return s; }
function loc() { return ajustes.idioma === "ro" ? "ro-RO" : "es-ES"; }
function esc(s) { return String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c])); }
function iso(d) { return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); }
function deIso(s) { const p = s.split("-"); return new Date(+p[0], +p[1] - 1, +p[2]); }
function hoyIso() { return iso(new Date()); }
function lunes(d) { const x = new Date(d.getFullYear(), d.getMonth(), d.getDate()); x.setDate(x.getDate() - (x.getDay() + 6) % 7); return x; }
function sumaDias(d, n) { const x = new Date(d); x.setDate(x.getDate() + n); return x; }
function dinero(n, m) { return Number(n).toLocaleString(loc(), { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + (m === "EUR" ? " €" : " lei"); }
function fechaCorta(s) { const d = deIso(s); return String(d.getDate()).padStart(2, "0") + "/" + String(d.getMonth() + 1).padStart(2, "0"); }
function fechaLarga(s) { const x = deIso(s).toLocaleDateString(loc(), { weekday: "long", day: "numeric", month: "long" }); return x.charAt(0).toUpperCase() + x.slice(1); }
function hora(d) { return d.toLocaleTimeString(loc(), { hour: "2-digit", minute: "2-digit" }); }
function toast(m) { const e = document.getElementById("toast"); e.textContent = m; e.classList.add("ver"); clearTimeout(toast.t); toast.t = setTimeout(() => e.classList.remove("ver"), 2600); }
// 1.3: al guardar, vibración corta y un ✓ grande que se va solo (más el aviso de siempre abajo).
function exito(m) {
  try { if (navigator.vibrate) navigator.vibrate(60); } catch (e) { /* sin vibración */ }
  const e = document.getElementById("ok");
  e.classList.remove("ver"); void e.offsetWidth; e.classList.add("ver");
  clearTimeout(exito.t); exito.t = setTimeout(() => e.classList.remove("ver"), 1100);
  if (m) toast(m);
}
function alumno(id) { return ((datos && datos.alumnos) || []).find(a => String(a.id) === String(id)); }
function nombreAlumno(id) { const a = alumno(id); return a ? a.n : "#" + id; }
function nuevoId() { return (crypto.randomUUID ? crypto.randomUUID() : String(Date.now()) + Math.random().toString(16).slice(2)).replace(/-/g, ""); }
function sello(d) { return iso(d).replace(/-/g, "") + "-" + [d.getHours(), d.getMinutes(), d.getSeconds()].map(n => String(n).padStart(2, "0")).join(""); }
function ahoraTexto(d) { const s = sello(d); return iso(d) + "T" + s.slice(9, 11) + ":" + s.slice(11, 13) + ":" + s.slice(13, 15); }
function limpio(s) { return String(s == null ? "" : s).replace(/[\r\n=;]/g, " ").trim(); }

// ---------- Acciones (lo que se manda al Excel) ----------
// Cada acción es un archivo de texto «clave=valor» en Entrada/. Prefijos: gasto_, asist_, cobro_, nota_, entreno_, apunte_ (2.6).
function creaAccion(tipo, lineas, resumen, extra) {
  const ahora = new Date(), id = nuevoId();
  const a = Object.assign({
    id: id, tipo: tipo, archivo: tipo + "_" + sello(ahora) + "_" + id.slice(0, 6) + ".txt", estado: DEMO ? "env" : "pend",
    creado: ahora.toISOString(), resumen: resumen,
    texto: ["formato=1", "id=" + id, "creado=" + ahoraTexto(ahora)].concat(lineas, ["origen=telefono"]).join("\r\n") + "\r\n"
  }, extra || {});
  cola.push(a);
  const viejos = cola.filter(x => x.estado !== "pend");   // se guardan como mucho 40 ya enviados
  if (viejos.length > 40) { const fuera = new Set(viejos.slice(0, viejos.length - 40).map(x => x.id)); cola = cola.filter(x => !fuera.has(x.id)); }
  if (!guarda("cola", cola)) { cola.pop(); return null; }
  if (!DEMO) sincroniza(true);
  return a;
}

// ---------- Microsoft (inicio de sesión y OneDrive) ----------
function cargaScript(src) { return new Promise((ok, mal) => { const s = document.createElement("script"); s.src = src; s.onload = ok; s.onerror = mal; document.head.appendChild(s); }); }

async function iniciaCuenta() {
  await cargaScript(MSAL_URL);
  pca = new msal.PublicClientApplication({
    auth: { clientId: CFG.clientId, authority: "https://login.microsoftonline.com/consumers", redirectUri: location.origin + location.pathname },
    cache: { cacheLocation: "localStorage" }
  });
  await pca.initialize();
  const r = await pca.handleRedirectPromise();
  if (r && r.account) pca.setActiveAccount(r.account);
  cuenta = pca.getActiveAccount() || pca.getAllAccounts()[0] || null;
  if (cuenta) pca.setActiveAccount(cuenta);
}

async function token() {
  try { return (await pca.acquireTokenSilent({ scopes: SCOPES, account: cuenta })).accessToken; }
  catch (e) { if (e instanceof msal.InteractionRequiredAuthError) aviso = "reentrar"; throw e; }
}

function ruta(p) { return p.split("/").filter(Boolean).map(encodeURIComponent).join("/"); }

async function leeDatosOneDrive(carpeta) {
  const tk = await token();
  const r = await fetch(GRAPH + ruta(carpeta + "/datos_app.json") + ":/content", { headers: { Authorization: "Bearer " + tk }, cache: "no-store" });
  if (r.status === 404) { const e = new Error("nodatos"); e.nodatos = true; throw e; }
  if (!r.ok) throw new Error("HTTP " + r.status);
  return JSON.parse((await r.text()).replace(/^﻿/, ""));
}

async function subeArchivo(sub, nombre, cuerpo, tipo) {
  const tk = await token();
  const url = GRAPH + ruta(ajustes.carpeta + "/" + sub + "/" + nombre) + ":/content";
  const put = () => fetch(url, { method: "PUT", headers: { Authorization: "Bearer " + tk, "Content-Type": tipo }, body: cuerpo });
  let r = await put();
  if (r.status === 404) {   // falta la subcarpeta: se crea y se reintenta
    await fetch(GRAPH + ruta(ajustes.carpeta) + ":/children", {
      method: "POST", headers: { Authorization: "Bearer " + tk, "Content-Type": "application/json" },
      body: JSON.stringify({ name: sub, folder: {}, "@microsoft.graph.conflictBehavior": "replace" })
    });
    r = await put();
  }
  if (!r.ok) throw new Error("HTTP " + r.status);
}

async function envia(a) {
  if (a.foto && a.foto.data) {
    const blob = await (await fetch(a.foto.data)).blob();
    await subeArchivo("Tickets", a.foto.nombre, blob, "image/jpeg");
    delete a.foto.data; guarda("cola", cola);
  }
  await subeArchivo("Entrada", a.archivo, a.texto, "text/plain; charset=utf-8");
}

// ---------- Datos de ejemplo (sin clientId) ----------
const EJEMPLO_URL = "datos_app_ejemplo.json";
async function datosEjemplo() {
  const j = await (await fetch(EJEMPLO_URL, { cache: "no-store" })).json();
  const base = deIso(j.generado.slice(0, 10));
  const delta = Math.round((lunes(new Date()) - lunes(base)) / 86400000);
  const mueve = f => iso(sumaDias(deIso(f), delta));
  j.agenda.forEach(a => { a.f = mueve(a.f); if (a.id) a.id = a.f + a.id.slice(10); });
  j.pendientes.forEach(p => { p.f = mueve(p.f); });
  if (j.deporte && j.deporte.entrenos) j.deporte.entrenos.forEach(e => { e.f = mueve(e.f); });
  const dHoy = Math.round((deIso(hoyIso()) - base) / 86400000);
  j.frases.forEach(f => { f.f = iso(sumaDias(deIso(f.f), dHoy)); });
  j.generado = hoyIso() + "T08:40:00";
  j.importados = [];
  if (j.resumen) j.resumen.mes = hoyIso().slice(0, 7);
  return j;
}

// ---------- Sincronizar ----------
function limpiaRecogidos() {
  const hechos = new Set(((datos && datos.importados) || []).map(String));
  if (!hechos.size) return;
  for (const k in marcas) if (hechos.has(marcas[k].acc)) delete marcas[k];
  for (const k in cobrados) if (hechos.has(cobrados[k])) delete cobrados[k];
  for (const k in notas) if (hechos.has(notas[k].acc)) delete notas[k];
  for (const k in apuntesTel) if (hechos.has(k)) delete apuntesTel[k];
  for (const k in entrenosTel) if (hechos.has(k)) delete entrenosTel[k];
  guarda("apuntes", apuntesTel); guarda("entrenos", entrenosTel);
  cola.forEach(a => { if (a.estado === "env" && hechos.has(a.id)) a.estado = "excel"; });
  guarda("marcas", marcas); guarda("cobrados", cobrados); guarda("notas", notas); guarda("cola", cola);
}

async function sincroniza(forzar) {
  if (sincronizando) return;
  if (!forzar && Date.now() - ultimoIntento < 60000) return;
  sincronizando = true; ultimoIntento = Date.now();
  try {
    if (DEMO) {
      if (!datos || !datos.alumnos || (datos.generado || "").slice(0, 10) !== hoyIso()) { datos = await datosEjemplo(); guarda("datos", datos); }
    } else if (cuenta && navigator.onLine) {
      aviso = "";
      for (const a of cola.filter(x => x.estado === "pend")) {
        await envia(a); a.estado = "env"; a.enviado = new Date().toISOString(); guarda("cola", cola);
      }
      try { datos = await leeDatosOneDrive(ajustes.carpeta); guarda("datos", datos); limpiaRecogidos(); }
      catch (e) { if (e.nodatos) aviso = "nodatos"; else throw e; }
      if (typeof basculaOneDrive === "function") await basculaOneDrive();   // 2.7.2: pesadas de FitDays directas de OneDrive
      ultimaSinc = new Date().toISOString(); guarda("ultimaSinc", ultimaSinc);
    }
  } catch (e) {
    console.warn(e);
    if (!aviso) aviso = "errRed";
  } finally {
    sincronizando = false;
    const viejos = cola.filter(x => x.estado !== "pend");   // se guardan como mucho 40 ya enviados
    if (viejos.length > 40) { const fuera = new Set(viejos.slice(0, viejos.length - 40).map(x => x.id)); cola = cola.filter(x => !fuera.has(x.id)); guarda("cola", cola); }
    pinta();
  }
}

// ---------- Ayudas de datos ----------
function eventosDe(f) { return ((datos && datos.agenda) || []).filter(a => a.f === f).concat(apuntesLocalesDe(f)).sort((a, b) => (a.h || "").localeCompare(b.h || "")); }

// ----- 2.6: apuntes de la agenda (tipos, colores y dibujos como en el Excel, modApuntar) -----
const TIPOS_AP = { "Casa y familia": ["🏠", "#D4537E"], "Médico y citas": ["🏥", "#E24B4A"], "Viajes": ["✈", "#0F6E62"],
  "Ocio y amigos": ["🎉", "#EF9F27"], "Recados y papeles": ["📌", "#5F5E5A"], "Compromisos": ["📅", "#534AB7"] };
const COLOR_PERSONAL = "#7F77DD";
function mezcla(hex, k, conBlanco) {   // aclarar (hacia blanco) u oscurecer, como Aclarar/Oscurecer del Excel
  const n = parseInt(hex.slice(1), 16), c = [n >> 16, (n >> 8) & 255, n & 255].map(x => Math.round(conBlanco ? x + (255 - x) * k : x * (1 - k)));
  return "#" + c.map(x => x.toString(16).padStart(2, "0")).join("").toUpperCase();
}
function apuntaEnDia(p, f) {
  if (f < p.f0) return false;
  const d0 = deIso(p.f0), d = deIso(f), dif = Math.round((d - d0) / 86400000);
  switch (p.rep) {
    case "S1": return dif % 7 === 0;
    case "S2": return dif % 14 === 0;
    case "LV": return d.getDay() >= 1 && d.getDay() <= 5;
    case "MD": return d.getDate() === d0.getDate();
    case "AN": return d.getDate() === d0.getDate() && d.getMonth() === d0.getMonth();
    default: return f <= (p.f1 || p.f0);
  }
}
function apuntesLocalesDe(f) {
  const r = [];
  for (const acc in apuntesTel) {
    const p = apuntesTel[acc];
    if (!apuntaEnDia(p, f)) continue;
    const tp = TIPOS_AP[p.tipo] || ["", COLOR_PERSONAL];
    const multi = p.f1 && p.f1 > p.f0 && !p.rep;
    let varios = multi ? " (" + fechaCorta(p.f0) + " - " + fechaCorta(p.f1) + ")" : "";
    // Varios días con hora: como en el Excel, va en «todo el día» de cada día, con la salida el primero y la llegada el último
    if (multi && p.h && f === p.f0) varios += " · " + t("sale", { h: p.h });
    if (multi && p.llega && f === p.f1) varios += " · " + t("llega", { h: p.llega });
    const conHora = p.h && !multi;
    r.push({ f: f, h: conHora ? p.h : "", d: conHora ? p.d || 0 : 0, t: "📱 " + (tp[0] ? tp[0] + " " : "") + (p.imp ? "★ " : "") + p.que + varios, n: "", k: conHora ? "PERSONAL" : "DIA",
      bg: mezcla(tp[1], 0.75, true), fg: mezcla(tp[1], 0.45, false), x: "", tel: true });
  }
  return r;
}
function esMio(a) { return a.k === "PERSONAL" || a.k === "DIA"; }
function pasaFiltro(a) { const v = ajustes.agVer || "todo"; return v === "todo" || a.k === "FESTIVO" || (v === "clases" ? !esMio(a) : esMio(a)); }
function esClase(a) { return a.id && (a.k === "GRUPO" || a.k === "ALUMNO") && a.x !== "cancelada"; }
function listaDe(a) { return (marcas[a.id] && marcas[a.id].l) || a.lista || {}; }
function precioClase(idAl, cod) { const al = alumno(idAl); return al && al.p ? al.p * (cod === "A2" ? 2 : 1) : 0; }

// Clases A por cobrar: las del Excel, más las A marcadas en el teléfono, menos las ya cobradas en el teléfono.
function porCobrar() {
  const m = new Map();
  ((datos && datos.pendientes) || []).forEach(p => m.set(p.id + "|" + p.f, Object.assign({ tel: false }, p)));
  for (const idc in marcas) {
    const f = idc.slice(0, 10);
    for (const idAl in marcas[idc].l) {
      const c = marcas[idc].l[idAl], k = idAl + "|" + f;
      if (c === "A" || c === "A2") { if (!m.has(k)) m.set(k, { id: +idAl, f: f, c: c, imp: precioClase(idAl, c), mon: (alumno(idAl) || {}).mon || "RON", tel: true }); }
      else m.delete(k);
    }
  }
  for (const k in cobrados) m.delete(k);
  return [...m.values()].sort((a, b) => a.f.localeCompare(b.f));
}

// 1.3: una clase es «vieja» si es de hace más de un mes (mismo día del mes anterior).
function haceUnMes() { const d = new Date(); return iso(new Date(d.getFullYear(), d.getMonth() - 1, d.getDate())); }
// Para ordenar a quién cobrar primero: todo en lei (el euro, aproximado; solo sirve para el orden).
function enLei(lista) { return lista.reduce((s, p) => s + Number(p.imp || 0) * (p.mon === "EUR" ? 5 : 1), 0); }
function totales(lista) {
  const s = {}; lista.forEach(p => { s[p.mon] = (s[p.mon] || 0) + Number(p.imp || 0); });
  return Object.keys(s).map(m => dinero(s[m], m)).join(" + ") || dinero(0, "RON");
}

// ---------- Pantallas ----------
function lineaEvento(a, tocable) {
  const marcasTxt = (a.x === "movida" ? " ↪" : "") + (a.imp ? " ★" : "");
  const extra = a.x === "cancelada" ? " · " + t("cancelada") : (a.n ? " · " + esc(a.n) : "");
  const h = a.k === "FESTIVO" ? "" : esc(a.h || "");
  const hecha = esClase(a) && Object.keys(listaDe(a)).length ? '<span class="ok">' + t("listaPasada") + "</span>" : "";
  // 2.6: lo personal, en blanco con la raya del color de su tipo (como en el Excel); las clases, rellenas como siempre
  const estilo = esMio(a) ? "border-left:4px solid " + esc(a.fg || COLOR_PERSONAL) : "background:" + esc(a.bg || "#F1EFE8") + ";color:" + esc(a.fg || "#444441");
  return "<div class=\"ev" + (esMio(a) ? " mio" : "") + (a.x === "cancelada" ? " cancelada" : "") + (tocable && esClase(a) ? " toca" : "") + "\"" +
    (tocable && esClase(a) ? ' data-clase="' + esc(a.id) + '"' : "") + ' style="' + estilo + '">' +
    (a.k === "DIA" ? "" : '<span class="h">' + h + "</span>") + "<span style=\"flex:1\">" + esc(a.t) + marcasTxt + extra + "</span>" + hecha +
    (a.tel ? '<span class="ok" title="' + esc(t("porRecoger")) + '">⏳</span>' : "") + "</div>";
}
function activaClases(raiz) {
  raiz.querySelectorAll("[data-clase]").forEach(e => e.onclick = () => {
    const ev = ((datos && datos.agenda) || []).find(a => a.id === e.dataset.clase);
    if (!ev) return;
    if (ev.f > hoyIso()) { toast(t("futura")); return; }
    abreLista(ev);
  });
}

// 1.3: aviso naranja si los datos del Excel tienen más de 2 días
function htmlDatosViejos() {
  if (DEMO || !datos || !datos.generado) return "";
  const g = new Date(datos.generado);
  if (isNaN(g)) return "";
  const d = Math.round((deIso(hoyIso()) - deIso(datos.generado.slice(0, 10))) / 86400000);   // días de calendario
  if (d <= 2) return "";
  return '<div class="aviso viejo">' + esc(t("datosViejos", { f: g.toLocaleDateString(loc(), { day: "numeric", month: "short" }), d: d })) + "</div>";
}
function htmlAviso() {
  let s = htmlDatosViejos();
  if (DEMO) s += '<div class="aviso">' + t("demo") + "</div>";
  if (aviso === "reentrar") s += '<div class="aviso">' + t("reentrar") + ' <button id="bReentrar" style="margin-top:8px;width:100%">' + t("entrar") + "</button></div>";
  else if (aviso) s += '<div class="aviso">' + t(aviso) + "</div>";
  return s;
}

function estrellas(fr) {
  const n = (notas[fr.id] && notas[fr.id].n) || fr.nota || 0;
  let s = '<div class="estrellas" role="group">';
  for (let i = 1; i <= 5; i++) s += '<button class="est' + (i <= n ? " on" : "") + '" data-frase="' + esc(fr.id) + '" data-n="' + i + '" aria-label="' + i + '">' + (i <= n ? "★" : "☆") + "</button>";
  return s + "</div>";
}

function puntua(idFrase, n) {
  const fr = ((datos && datos.frases) || []).find(f => String(f.id) === String(idFrase));
  if (!fr) return;
  // Si ya había una nota de esa frase sin enviar, se sustituye.
  cola = cola.filter(a => !(a.estado === "pend" && a.tipo === "nota" && a.frase === String(fr.id)));
  const a = creaAccion("nota", ["tipo=Nota", "frase=" + fr.id, "fechafrase=" + fr.f, "estrellas=" + n],
    "«" + fr.t.slice(0, 30) + (fr.t.length > 30 ? "…" : "") + "» " + "★".repeat(n), { frase: String(fr.id) });
  if (!a) { toast(t("errEspacio")); return; }
  notas[fr.id] = { n: n, acc: a.id }; guarda("notas", notas);
  toast(t("notaGuardada")); pinta();
}

// ----- Resumen del mes (Inicio): cifras del Excel más los gastos del teléfono que el Excel aún no ha recogido -----
function campo(texto, k) { const m = new RegExp("(?:^|\\n)" + k + "=([^\\r\\n]*)").exec(texto || ""); return m ? m[1] : ""; }
function entero(n) { return Math.round(Number(n) || 0).toLocaleString(loc(), { useGrouping: "always" }); }
// 2.7.1: el disponible y las cifras del mes cambian al momento con lo hecho en el teléfono que el Excel aún no ha recogido:
// gastos (restan), cobros (suman al disponible y a lo cobrado del mes) y listas de clase (C suma al disponible y a lo
// cobrado; A y C, a lo facturado). Lo deshecho después de recogido se descuenta hasta que el Excel recoge el «anular».
// Es una cuenta aproximada: al sincronizar manda otra vez la cifra del Excel.
function valorClase(idAl, cod) {
  const al = alumno(idAl);
  if (!al || !al.p || !/^[AC]/.test(cod || "")) return 0;
  return al.p * (/2$/.test(cod) ? 2 : 1);
}
function efectoAccion(a, r, signo) {
  const mon = m => (m === "EUR" ? "dispEur" : "disp");
  if (a.tipo === "gasto") {
    const f = campo(a.texto, "fecha"), imp = parseFloat(campo(a.texto, "importe")) || 0, m = campo(a.texto, "moneda");
    r[mon(m)] -= signo * imp;
    if (m !== "EUR" && f.slice(0, 7) === r.mes) r.gas += signo * imp;
  } else if (a.tipo === "cobro") {
    (a.texto || "").split(/\r?\n/).forEach(l => {
      if (l.slice(0, 6) !== "clase=") return;
      const p = l.slice(6).split(";"), imp = parseFloat(p[2]) || 0;
      r[mon(p[3])] += signo * imp;
      if ((p[0] || "").slice(0, 7) === r.mes) r.cob += signo * imp;
    });
  } else if (a.tipo === "asist" && signo > 0) {
    // Solo la última lista de cada clase (la que está en «marcas»), comparada con la que ya tenía el Excel.
    const idc = Object.keys(marcas).find(k => marcas[k].acc === a.id);
    if (!idc) return;
    const f = idc.slice(0, 10), nueva = marcas[idc].l || {};
    const ev = ((datos && datos.agenda) || []).find(x => x.id === idc), vieja = (ev && ev.lista) || {};
    new Set(Object.keys(nueva).concat(Object.keys(vieja))).forEach(idAl => {
      const vN = valorClase(idAl, nueva[idAl]), vV = valorClase(idAl, vieja[idAl]);
      const cN = /^C/.test(nueva[idAl] || "") ? vN : 0, cV = /^C/.test(vieja[idAl] || "") ? vV : 0;
      r[mon((alumno(idAl) || {}).mon)] += cN - cV;
      if (f.slice(0, 7) === r.mes) { r.fact += vN - vV; r.cob += cN - cV; }
    });
  }
}
function resumenMes() {
  const r0 = datos && datos.resumen;
  if (!r0 || typeof r0 !== "object") return null;
  const r = Object.assign({ fact: 0, cob: 0, pend: 0, gas: 0, presu: 0, disp: 0, dispEur: 0 }, r0);
  const anularPend = new Set(cola.filter(x => x.tipo === "anular" && x.estado !== "excel").map(x => x.de));
  cola.forEach(a => {
    if (a.estado !== "excel" && !a.anulada) efectoAccion(a, r, 1);                       // aún no está en el Excel
    else if (a.estado === "excel" && a.anulada && anularPend.has(a.id)) efectoAccion(a, r, -1);  // deshecho, falta que el Excel lo quite
  });
  return r;
}
function barra(pc, color, fondo) {
  const w = Math.max(0, Math.min(100, Math.round(pc)));
  return '<div class="barra" style="background:' + fondo + '"><div style="width:' + w + "%;background:" + color + '"></div></div>';
}
function htmlResumen() {
  const r = resumenMes();
  if (!r) return "";
  const p = (r.mes || "").split("-");
  const mes = p.length === 2 ? new Date(+p[0], +p[1] - 1, 1).toLocaleDateString(loc(), { month: "short" }).replace(".", "") : "";
  const pcCob = r.fact > 0 ? r.cob / r.fact * 100 : 0;
  const gen = (datos.generado || "").slice(0, 16);
  const genTxt = gen ? fechaCorta(gen.slice(0, 10)) + " " + gen.slice(11, 16) : "";
  let s = '<div class="tarjeta resumen"><div class="peq">' + t("disponible") + "</div>" +
    '<div class="disp' + (r.disp < 0 ? " neg" : "") + '">' + entero(r.disp) + " lei</div>" +
    (Math.abs(r.dispEur) >= 0.5 ? '<div class="peq" style="text-align:center">+ ' + entero(r.dispEur) + " €</div>" : "") +
    '<div class="linea sep"><span>' + esc(t("facturado", { m: mes })) + '</span><b style="color:var(--az)">' + entero(r.fact) + " lei</b></div>";
  if (r.fact > 0) s += barra(pcCob, "var(--az)", "#B5D4F4") +
    '<div class="peq">' + t("cobradoPend", { c: entero(r.cob), p: Math.round(pcCob), f: entero(r.fact - r.cob) }) + "</div>";
  s += '<div class="linea"><span>' + esc(t("gastado", { m: mes })) + '</span><b style="color:var(--c)">' + entero(r.gas) + " lei</b></div>";
  if (r.presu > 0) {
    const pc = r.gas / r.presu * 100;
    s += barra(pc, pc > 100 ? "var(--mal)" : (pc >= 80 ? "#EF9F27" : "var(--c)"), "#eeeeee") +
      '<div class="peq">' + t("delPresu", { p: Math.round(pc), t: entero(r.presu) }) + "</div>";
  }
  if (genTxt) s += '<div class="peq" style="text-align:right;margin-top:8px;font-size:11px">' + esc(t("cifrasDe", { f: genTxt })) + "</div>";
  return s + "</div>";
}

function pintaInicio() {
  const fecha = new Date().toLocaleDateString(loc(), { weekday: "long", day: "numeric", month: "long" });
  const frases = (datos && datos.frases) || [];
  const fr = frases.find(f => f.f === hoyIso()), frAyer = frases.find(f => f.f === iso(sumaDias(new Date(), -1)));
  const evs = eventosDe(hoyIso());
  const pend = cola.filter(x => x.estado === "pend").length;
  let estado = !navigator.onLine && !DEMO ? t("sinConex") : (ultimaSinc ? t("sinc", { h: hora(new Date(ultimaSinc)) }) : t("sincNunca"));
  if (pend) estado += " · " + t("pendientes", { n: pend });
  const v = document.getElementById("vInicio");
  v.innerHTML =
    '<div class="peq">' + esc(fecha.charAt(0).toUpperCase() + fecha.slice(1)) + "</div>" +
    "<h1>" + esc(t("hola", { n: (datos && datos.nombre) || "Simona" })) + "</h1>" + htmlAviso() +
    htmlResumen() +
    '<div class="tarjeta frase"><div class="peq" style="color:var(--v)">' + t("fraseDia") + "</div>" +
    (fr ? '<div class="t">' + esc(fr.t) + "</div>" + (fr.tr ? '<div class="tr">' + esc(fr.tr) + "</div>" : "") + (fr.a ? '<div class="a">— ' + esc(fr.a) + "</div>" : "") + estrellas(fr)
        : '<div class="tr">' + t("sinfrase") + "</div>") +
    (frAyer ? '<div class="ayer"><span class="peq" style="color:var(--v)">' + t("ayer") + ": «" + esc(frAyer.t.length > 40 ? frAyer.t.slice(0, 40) + "…" : frAyer.t) + "»</span>" + estrellas(frAyer) + "</div>" : "") + "</div>" +
    '<div class="tarjeta"><div class="peq">' + t("hoy") + (evs.some(esClase) ? " · " + t("tocaLista") : "") + "</div>" +
    (evs.length ? evs.map(a => lineaEvento(a, true)).join("") : '<div class="vacio">' + t("nadaHoy") + "</div>") + botonSuelta() + "</div>" +
    htmlProximos() +
    '<button class="principal" style="margin-top:16px" id="bApuntar">+ ' + t("apuntar") + "</button>" +
    '<button class="j-entrada" id="bJuego"><span class="j-mini">' + (ajustes.idioma === "ro" ? "Ș" : "Ñ") + "</span>" + t("jBoton") +
    (typeof juegoHechoHoy === "function" && juegoHechoHoy() ? ' <span class="peq">· ' + t("jHecha") + "</span>" : "") + "</button>" +
    (instalable ? '<button style="margin-top:10px;width:100%" class="bInstalar">' + t("instalar") + "</button>" : "") +
    '<div class="peq" style="text-align:center;margin-top:12px">' + esc(estado) + "</div>" + botonFab();
  v.querySelector("#bApuntar").onclick = () => irA("Gasto");
  activaFab(v);
  v.querySelector("#bJuego").onclick = () => irA("Juego");
  v.querySelectorAll("[data-frase]").forEach(b => b.onclick = () => puntua(b.dataset.frase, +b.dataset.n));
  activaClases(v); activaSuelta(v);
  if (esCumple()) pintaCumple(v);
}

// 2.6: «Próximos días» en Inicio: lo de todo el día y lo personal de la próxima semana (sin clases).
// Un viaje de varios días sale una sola vez (el Excel ya pone las fechas en el texto).
function htmlProximos() {
  const vistos = new Set(); let s = "";
  for (let i = 1; i <= 7; i++) {
    const d = sumaDias(new Date(), i), f = iso(d);
    eventosDe(f).filter(a => esMio(a) || a.k === "FESTIVO" || (a.imp && a.x !== "cancelada")).forEach(a => {
      const k = a.k === "DIA" ? "DIA|" + a.t : f + "|" + a.h + "|" + a.t;
      if (vistos.has(k)) return; vistos.add(k);
      const dia = d.toLocaleDateString(loc(), { weekday: "short", day: "numeric" }).replace(".", "");
      s += '<div class="prox"><span class="pd">' + esc(dia) + "</span>" + lineaEvento(a, false) + "</div>";
    });
  }
  return s ? '<div class="tarjeta"><div class="peq">' + t("proximos") + "</div>" + s + "</div>" : "";
}
// Deporte y «+ Apuntar» solo con un Excel 2.6 (su datos_app.json trae «deporte»). Con un Excel anterior se ocultan:
// ese Excel no sabe leer entreno_/apunte_, los apartaría como «tipo desconocido» y ya no se podrían recoger.
function excel26() { return !!datos && Object.prototype.hasOwnProperty.call(datos, "deporte"); }
function botonFab() { if (!excel26()) return ""; return '<button class="fab" data-fab="1">+ ' + t("apuntarAg") + "</button>"; }
function activaFab(raiz) { raiz.querySelectorAll("[data-fab]").forEach(b => b.onclick = () => abreApuntar()); }

// ----- Cumpleaños de Simona (1 de junio) -----
function esCumple() { const d = new Date(); return (d.getMonth() === 5 && d.getDate() === 1) || /[?&]cumple\b/.test(location.search); }
function pintaCumple(v) {
  const hueco = document.createElement("div"); hueco.id = "cumple";
  v.insertBefore(hueco, v.children[2] || null);
  if (window.pintaTarta) { window.pintaTarta(hueco); return; }
  if (!pintaCumple.carga) pintaCumple.carga = cargaScript("tarta.js").catch(e => { pintaCumple.carga = null; throw e; });
  pintaCumple.carga.then(() => { const h = document.getElementById("cumple"); if (h) window.pintaTarta(h); }).catch(() => hueco.remove());
}

// ----- Pasar lista -----
// 1.3: «Clase suelta» = pasar lista a alumnos un día sin clase en la agenda.
// El Excel (AplicarLista) solo usa la fecha y los alumnos, así que entra igual que una lista normal.
function abreSuelta() {
  abreLista({ id: "", f: hoyIso(), h: "", t: t("claseSuelta"), k: "SUELTA", al: [], bg: "#E6F1FB", fg: "#0C447C", suelta: true });
}
function botonSuelta() { return '<button class="b-suelta" data-suelta="1">+ ' + t("claseSuelta") + "</button>"; }
function activaSuelta(raiz) { raiz.querySelectorAll("[data-suelta]").forEach(b => b.onclick = abreSuelta); }

function abreLista(ev) {
  volverDe = vista === "Lista" ? volverDe : vista;
  claseAbierta = ev; listaTmp = Object.assign({}, listaDe(ev));
  extrasTmp = Object.keys(listaTmp).filter(id => !(ev.al || []).map(String).includes(id));
  vista = "Lista"; pinta(); window.scrollTo(0, 0);
}

function pintaLista() {
  const ev = claseAbierta, v = document.getElementById("vLista");
  const ids = (ev.al || []).map(String).concat(extrasTmp);
  const otros = ((datos && datos.alumnos) || []).filter(a => !ids.includes(String(a.id))).sort((a, b) => a.n.localeCompare(b.n));
  let h = '<button class="volver" id="bVolver">‹ ' + t("volver") + "</button>" +
    "<h2>" + t("pasarLista") + "</h2>" +
    '<div class="ev" style="background:' + esc(ev.bg) + ";color:" + esc(ev.fg) + '"><span class="h">' + esc(ev.h) + "</span><span>" + esc(ev.t) + "</span></div>" +
    (ev.suelta ? '<div class="peq" style="margin-top:8px">' + t("sueltaAyuda") + '</div><label for="iFechaSuelta">' + t("fechaClase") + "</label>" +
      '<input id="iFechaSuelta" type="date" max="' + hoyIso() + '" value="' + esc(ev.f) + '"><div class="peq" style="margin:6px 0 4px">' + t("leyenda") + "</div>"
      : '<div class="peq" style="margin:6px 0 4px">' + esc(fechaLarga(ev.f)) + " · " + t("leyenda") + "</div>");
  if (!ids.length && !ev.suelta) h += '<div class="aviso">' + t("sinAlumnosClase") + "</div>";
  h += ids.map(id => {
    const al = alumno(id) || { n: "#" + id, cat: "" };
    return '<div class="alumno"><div><b>' + esc(al.n) + '</b><div class="peq">' + esc(al.cat || "") + "</div></div>" +
      '<div class="codigos">' + CODIGOS.map(c => '<button class="cod' + (listaTmp[id] === c ? " on cod" + c : "") + '" data-al="' + esc(id) + '" data-c="' + c + '">' + (c === "X" ? "✕" : c) + "</button>").join("") + "</div></div>";
  }).join("");
  if (otros.length) h += '<label for="sExtra">' + t("anadirAlumno") + '</label><select id="sExtra"><option value="">' + t("elegirAlumno") + "</option>" +
    otros.map(a => '<option value="' + esc(a.id) + '">' + esc(a.n) + (a.g ? " (" + esc(a.g) + ")" : "") + "</option>").join("") + "</select>";
  h += '<div class="error" id="eLista"></div><button class="principal" id="bGuardaLista">' + t("guardar") + "</button>" +
    '<div class="peq" style="margin-top:8px">✕ = ' + t("noVino") + "</div>";
  v.innerHTML = h;
  v.querySelector("#bVolver").onclick = () => irA(volverDe);
  const fs = v.querySelector("#iFechaSuelta"); if (fs) fs.onchange = () => { ev.f = fs.value; };
  v.querySelectorAll("[data-al]").forEach(b => b.onclick = () => {
    listaTmp[b.dataset.al] = listaTmp[b.dataset.al] === b.dataset.c ? undefined : b.dataset.c;
    if (!listaTmp[b.dataset.al]) delete listaTmp[b.dataset.al];
    pintaLista();
  });
  const se = v.querySelector("#sExtra"); if (se) se.onchange = () => { if (se.value) { extrasTmp.push(se.value); pintaLista(); } };
  v.querySelector("#bGuardaLista").onclick = () => {
    const ids2 = Object.keys(listaTmp);
    if (!ids2.length) { v.querySelector("#eLista").textContent = t("errLista"); return; }
    if (ev.suelta) {
      if (!/^\d{4}-\d{2}-\d{2}$/.test(ev.f)) { v.querySelector("#eLista").textContent = t("errFecha"); return; }
      if (ev.f > hoyIso()) { v.querySelector("#eLista").textContent = t("errFechaFutura"); return; }
      ev.id = ev.f + "|S|" + nuevoId().slice(0, 8);   // la fecha delante: así «Cobros» sabe el día
    }
    const resumen = ev.t + " · " + fechaCorta(ev.f) + " · " + ids2.map(id => nombreAlumno(id).split(" ")[0] + " " + (listaTmp[id] === "X" ? "✕" : listaTmp[id])).join(", ");
    const a = creaAccion("asist", ["tipo=Asistencia", "clase=" + limpio(ev.id), "fecha=" + ev.f, "hora=" + limpio(ev.h), "grupo=" + limpio(ev.k === "GRUPO" ? ev.t : "")]
      .concat(ids2.map(id => "alumno=" + id + ";" + listaTmp[id])), resumen);
    if (!a) { toast(t("errEspacio")); return; }
    marcas[ev.id] = { acc: a.id, l: Object.assign({}, listaTmp) }; guarda("marcas", marcas);
    exito(t("listaGuardada")); irA(volverDe);
  };
}

// ----- Cobros -----
function pintaCobros() {
  const v = document.getElementById("vCobros"), todos = porCobrar();
  if (alumnoCobro !== null) { pintaCobroAlumno(v, todos.filter(p => String(p.id) === String(alumnoCobro))); return; }
  const porAl = {};
  todos.forEach(p => { (porAl[p.id] = porAl[p.id] || []).push(p); });
  const orden = Object.keys(porAl).sort((a, b) => enLei(porAl[b]) - enLei(porAl[a]) || nombreAlumno(a).localeCompare(nombreAlumno(b)));
  const lim = haceUnMes(), hayViejas = todos.some(p => p.f < lim);
  v.innerHTML = "<h2>" + t("cobrosTit") + "</h2>" + htmlAviso() +
    (hayViejas ? '<div class="peq leyenda-vieja">' + t("masDeUnMes") + "</div>" : "") +
    (orden.length ? orden.map(id => '<div class="tarjeta toca fila-al' + (porAl[id].some(p => p.f < lim) ? " debe-viejo" : "") + '" data-cobro="' + esc(id) + '"><div><b>' + esc(nombreAlumno(id)) + '</b><div class="peq">' +
      (porAl[id].length === 1 ? t("clase1") : t("clases", { n: porAl[id].length })) + " · " +
      porAl[id].map(p => (p.f < lim ? '<span class="vieja">' : "<span>") + fechaCorta(p.f) + (p.c === "A2" ? "×2" : "") + "</span>").join(", ") + "</div></div>" +
      '<div class="importe">' + totales(porAl[id]) + " ›</div></div>").join("")
      : '<div class="tarjeta vacio">' + t("nadieDebe") + "</div>");
  v.querySelectorAll("[data-cobro]").forEach(e => e.onclick = () => {
    alumnoCobro = e.dataset.cobro; cobroSel = {}; fechaCobro = hoyIso();
    porCobrar().filter(p => String(p.id) === alumnoCobro).forEach(p => { cobroSel[p.f] = true; });
    pintaCobros(); window.scrollTo(0, 0);
  });
}

function pintaCobroAlumno(v, lista) {
  const sel = lista.filter(p => cobroSel[p.f]), lim = haceUnMes();
  v.innerHTML = '<button class="volver" id="bVolver">‹ ' + t("volver") + "</button><h2>" + esc(nombreAlumno(alumnoCobro)) + "</h2>" +
    '<div class="peq">' + t("marcaPaga") + "</div>" +
    lista.map(p => '<label class="check"><input type="checkbox" data-f="' + p.f + '"' + (cobroSel[p.f] ? " checked" : "") + "><span" + (p.f < lim ? ' class="vieja"' : "") + ">" + esc(fechaLarga(p.f)) +
      (p.c === "A2" ? " · ×2" : "") + (p.tel ? ' <span class="peq">(' + t("delTelefono") + ")</span>" : "") + "</span><b>" + dinero(p.imp, p.mon) + "</b></label>").join("") +
    '<label for="iFechaCobro">' + t("fechaCobro") + '</label><input id="iFechaCobro" type="date" value="' + esc(fechaCobro) + '">' +
    '<div class="total">' + t("total") + ": <b>" + (sel.length ? totales(sel) : "—") + "</b></div>" +
    '<div class="error" id="eCobro"></div><button class="principal" id="bGuardaCobro">' + t("guardarCobro") + "</button>";
  v.querySelector("#bVolver").onclick = () => { alumnoCobro = null; pintaCobros(); };
  v.querySelector("#iFechaCobro").onchange = e => { fechaCobro = e.target.value; };
  v.querySelectorAll("[data-f]").forEach(c => c.onchange = () => { cobroSel[c.dataset.f] = c.checked; pintaCobroAlumno(v, lista); });
  v.querySelector("#bGuardaCobro").onclick = () => {
    if (!sel.length) { v.querySelector("#eCobro").textContent = t("errCobro"); return; }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(fechaCobro)) { v.querySelector("#eCobro").textContent = t("errFecha"); return; }
    const a = creaAccion("cobro", ["tipo=Cobro", "alumno=" + alumnoCobro, "fechacobro=" + fechaCobro]
      .concat(sel.map(p => "clase=" + p.f + ";" + p.c + ";" + Number(p.imp).toFixed(2) + ";" + p.mon)),
      nombreAlumno(alumnoCobro) + " · " + totales(sel));
    if (!a) { toast(t("errEspacio")); return; }
    sel.forEach(p => { cobrados[p.id + "|" + p.f] = a.id; }); guarda("cobrados", cobrados);
    exito(t("cobroGuardado")); alumnoCobro = null; pintaCobros();
  };
}

// ----- Gasto -----
function reduceFoto(file) {
  return new Promise((ok, mal) => {
    const img = new Image(), url = URL.createObjectURL(file);
    img.onload = () => {
      const max = 1280, k = Math.min(1, max / Math.max(img.width, img.height));
      const c = document.createElement("canvas"); c.width = Math.round(img.width * k); c.height = Math.round(img.height * k);
      c.getContext("2d").drawImage(img, 0, 0, c.width, c.height); URL.revokeObjectURL(url);
      ok(c.toDataURL("image/jpeg", 0.7));
    };
    img.onerror = mal; img.src = url;
  });
}

function pintaGasto() {
  const cats = (datos && datos.categorias) || [];
  if (!form.fecha) form.fecha = hoyIso();
  const c = cats.find(x => x.cat === form.cat), subs = c ? c.subs || [] : [];
  let h = "<h2>" + t("nuevoGasto") + "</h2>" + htmlAviso();
  if (!cats.length) h += '<div class="aviso">' + t("sinCats") + "</div>";
  h += "<label>" + t("categoria") + '</label><div class="chips">' +
    cats.map(x => '<span class="chip' + (x.cat === form.cat ? " on" : "") + '" data-cat="' + esc(x.cat) + '">' + esc(x.cat) + "</span>").join("") + "</div>";
  if (subs.length) h += "<label>" + t("subcategoria") + '</label><div class="chips">' +
    subs.map(s => '<span class="chip' + (s === form.sub ? " on" : "") + '" data-sub="' + esc(s) + '">' + esc(s) + "</span>").join("") + "</div>";
  h += '<div class="fila"><div><label for="iFecha">' + t("fecha") + '</label><input id="iFecha" type="date" value="' + esc(form.fecha) + '"></div>' +
    '<div><label for="iImporte">' + t("importe") + '</label><input id="iImporte" inputmode="decimal" placeholder="0,00" value="' + esc(form.importe) + '"></div></div>' +
    "<label>" + t("moneda") + '</label><div class="seg">' +
    '<span class="chip mon' + (form.moneda === "RON" ? " on" : "") + '" data-mon="RON">' + t("lei") + "</span>" +
    '<span class="chip mon' + (form.moneda === "EUR" ? " on" : "") + '" data-mon="EUR">' + t("eur") + "</span></div>" +
    '<label for="iNota">' + t("nota") + '</label><input id="iNota" maxlength="80" value="' + esc(form.nota) + '">' +
    "<label>" + t("foto") + "</label>" +
    (form.foto ? '<div class="foto"><img src="' + form.foto + '" alt=""><button id="bQuitaFoto">' + t("quitarFoto") + "</button></div>"
      : '<label class="boton camara">📷 ' + t("hacerFoto") + '<input id="iFoto" type="file" accept="image/*" capture="environment" hidden></label>') +
    '<div class="error" id="eForm">' + esc(form.error) + "</div>" +
    '<button class="principal" id="bGuardar">' + t("guardar") + "</button>";
  h += htmlUltimos();
  const v = document.getElementById("vGasto"); v.innerHTML = h;
  activaDeshacer(v);

  const campos = () => { form.fecha = v.querySelector("#iFecha").value; form.importe = v.querySelector("#iImporte").value; form.nota = v.querySelector("#iNota").value; };
  v.querySelectorAll("[data-cat]").forEach(e => e.onclick = () => { campos(); form.cat = e.dataset.cat; form.sub = ""; form.error = ""; pintaGasto(); });
  v.querySelectorAll("[data-sub]").forEach(e => e.onclick = () => { campos(); form.sub = e.dataset.sub; form.error = ""; pintaGasto(); });
  v.querySelectorAll("[data-mon]").forEach(e => e.onclick = () => { campos(); form.moneda = e.dataset.mon; pintaGasto(); });
  v.querySelector("#iImporte").oninput = () => { v.querySelector("#eForm").textContent = ""; form.error = ""; };
  const fi = v.querySelector("#iFoto");
  if (fi) fi.onchange = async () => { if (!fi.files[0]) return; campos(); try { form.foto = await reduceFoto(fi.files[0]); } catch (e) { form.foto = null; } pintaGasto(); };
  const qf = v.querySelector("#bQuitaFoto"); if (qf) qf.onclick = () => { campos(); form.foto = null; pintaGasto(); };
  v.querySelector("#bGuardar").onclick = () => { campos(); guardaGasto(subs.length > 0); };
}

// ----- 2.6: «Últimos envíos» con «Deshacer» -----
// Sin enviar: se quita de la cola. Enviado pero aún en Entrada: se borra de OneDrive. Ya recogido por el Excel:
// se manda «anular_….txt» (tipo=Anular, de=<id>, que=<tipo>) y el Excel lo deshace al importar (solo si el Excel
// dice que sabe hacerlo: «anular» en datos_app.json).
const QUE_ANULAR = { gasto: "gasto", asist: "asistencia", cobro: "cobro", nota: "nota", entreno: "entreno", apunte: "apunte" };
function excelAnula() { return !!(datos && datos.anular); }
// Como en el Excel: solo lo hecho desde que se abrió la app (al volver a abrirla, empieza sin nada), y como mucho los 5 últimos.
const INICIO_SESION = Date.now();
function sePuedeDeshacer(a, i) {
  if (i >= 5 || a.anulada || !QUE_ANULAR[a.tipo]) return false;
  if (new Date(a.creado).getTime() < INICIO_SESION) return false;
  return a.estado === "pend" || DEMO || a.estado === "env" || excelAnula();
}
function htmlUltimos() {
  const ult = cola.filter(a => a.tipo !== "anular").slice(-15).reverse();
  if (!ult.length) return "";
  const tipoTxt = { gasto: t("tGasto"), asist: t("tLista"), cobro: t("tCobro"), nota: t("tNota"), entreno: t("tEntreno"), apunte: t("tApunte") };
  const anuladaEnExcel = a => { const x = cola.find(y => y.tipo === "anular" && y.de === a.id); return !x || x.estado === "excel"; };
  const vivos = ult.filter(a => !a.anulada);
  return '<div class="tarjeta"><div class="peq">' + t("ultimos") + '</div><div class="lista">' +
    ult.map(a => '<div><span' + (a.anulada ? ' class="anul"' : "") + '><span class="peq">' + esc(tipoTxt[a.tipo] || a.tipo) + "</span><br>" + esc(a.resumen || "") + (a.foto ? " 📷" : "") + "</span>" +
      '<span class="estado ' + (a.anulada ? "" : a.estado) + '">' +
      (a.anulada ? t("deshecho") + (anuladaEnExcel(a) ? "" : '<br><span class="peq">⏳ ' + t("faltaExcel") + "</span>")
        : (a.estado === "pend" ? "⏳ " + t("pend") : a.estado === "excel" ? "✓✓ " + t("enExcel") : "✓ " + t("env")) +
          (sePuedeDeshacer(a, vivos.indexOf(a)) ? '<br><a href="#" class="des" data-deshacer="' + a.id + '">' + t("deshacer") + "</a>" : "")) +
      "</span></div>").join("") + '</div><div class="peq" style="margin-top:6px">' + t("deshacerAyuda") + "</div></div>";
}
function activaDeshacer(raiz) {
  raiz.querySelectorAll("[data-deshacer]").forEach(e => e.onclick = ev => { ev.preventDefault(); deshacer(e.dataset.deshacer); });
}
async function borraDeEntrada(a) {   // true si se borró de OneDrive antes de que el Excel lo recogiera
  try {
    const tk = await token(), h = { Authorization: "Bearer " + tk };
    const r = await fetch(GRAPH + ruta(ajustes.carpeta + "/Entrada/" + a.archivo), { method: "DELETE", headers: h });
    if (r.status !== 204 && r.status !== 200) return false;
    if (a.foto && a.foto.nombre) await fetch(GRAPH + ruta(ajustes.carpeta + "/Tickets/" + a.foto.nombre), { method: "DELETE", headers: h }).catch(() => null);
    return true;
  } catch (e) { return false; }
}
async function deshacer(id) {
  const a = cola.find(x => x.id === id);
  if (!a || a.anulada) return;
  if (!confirm(a.estado === "pend" ? t("deshacerQ") + "\n\n" + (a.resumen || "") : t("deshacerQ") + "\n\n" + (a.resumen || "") + "\n\n" + t("deshacerEnv"))) return;
  if (a.estado === "pend" || DEMO) {
    deshaz(a);                 // aún en el teléfono (o modo ejemplo): se quita sin más
    if (a.estado === "pend") cola = cola.filter(x => x !== a); else a.anulada = true;
    guarda("cola", cola); exito(t("deshacerHecho")); pinta(); return;
  }
  a.anulada = true; guarda("cola", cola); pinta();
  if (a.estado === "env" && navigator.onLine && cuenta && await borraDeEntrada(a)) { deshaz(a); guarda("cola", cola); exito(t("deshacerHecho")); pinta(); return; }
  if (!excelAnula() && a.estado !== "excel") {
    // Excel sin «anular» y no se pudo borrar: se deja como estaba para no mandar algo que no sabe leer
    a.anulada = false; guarda("cola", cola); toast(t("noAnular")); pinta(); return;
  }
  const x = creaAccion("anular", ["tipo=Anular", "de=" + a.id, "que=" + QUE_ANULAR[a.tipo]], (a.resumen || ""), { de: a.id });
  if (!x) { a.anulada = false; guarda("cola", cola); toast(t("errEspacio")); pinta(); return; }
  deshaz(a); exito(t("deshacerHecho")); pinta();
}

// Al quitar una acción no enviada, se quita también su efecto en pantalla.
function deshaz(a) {
  for (const k in marcas) if (marcas[k].acc === a.id) delete marcas[k];
  for (const k in cobrados) if (cobrados[k] === a.id) delete cobrados[k];
  for (const k in notas) if (notas[k].acc === a.id) delete notas[k];
  delete apuntesTel[a.id]; delete entrenosTel[a.id];
  guarda("marcas", marcas); guarda("cobrados", cobrados); guarda("notas", notas); guarda("apuntes", apuntesTel); guarda("entrenos", entrenosTel);
}

function guardaGasto(haySubs) {
  const imp = parseFloat(String(form.importe).replace(/\s/g, "").replace(",", "."));
  form.error = !form.cat ? t("errCat") : (haySubs && !form.sub) ? t("errSub") : !(imp > 0) ? t("errImp") : !/^\d{4}-\d{2}-\d{2}$/.test(form.fecha) ? t("errFecha") : "";
  if (form.error) { pintaGasto(); return; }
  const importe = Math.round(imp * 100) / 100, ahora = new Date();
  const foto = form.foto ? { nombre: "ticket_" + sello(ahora) + "_" + nuevoId().slice(0, 6) + ".jpg", data: form.foto } : null;
  const a = creaAccion("gasto", ["fecha=" + form.fecha, "tipo=Gasto", "categoria=" + limpio(form.cat), "subcategoria=" + limpio(form.sub),
    "importe=" + importe.toFixed(2), "moneda=" + form.moneda, "nota=" + limpio(form.nota), "foto=" + (foto ? foto.nombre : "")],
    fechaCorta(form.fecha) + " · " + form.cat + (form.sub ? " › " + form.sub : "") + " · " + dinero(importe, form.moneda), foto ? { foto: foto } : null);
  if (!a) { form.error = t("errEspacio"); pintaGasto(); return; }
  if (DEMO && a.foto) delete a.foto.data;
  form.sub = ""; form.importe = ""; form.nota = ""; form.error = ""; form.fecha = hoyIso(); form.foto = null;
  exito(DEMO ? t("guardadoDemo") : t("guardado"));
  pintaGasto();
}

function pintaAgenda() {
  const lun = sumaDias(lunes(new Date()), semana * 7), dom = sumaDias(lun, 6);
  const f1 = lun.toLocaleDateString(loc(), { day: "numeric", month: "short" }), f2 = dom.toLocaleDateString(loc(), { day: "numeric", month: "short" });
  let h = '<div class="cab"><div class="flechas"><button id="bAnt" aria-label="' + t("semanaAnt") + '">‹</button></div><h2 style="margin:0">' + esc(f1 + " – " + f2) +
    '</h2><div class="flechas"><button id="bSig" aria-label="' + t("semanaSig") + '">›</button></div></div>' + htmlAviso() +
    '<div class="seg ver" style="margin-top:10px">' + [["todo", "verTodo"], ["clases", "verClases"], ["mio", "verMio"]].map(x =>
      '<span class="chip mon' + ((ajustes.agVer || "todo") === x[0] ? " on" : "") + '" data-ver="' + x[0] + '">' + t(x[1]) + "</span>").join("") + "</div>" +
    ((ajustes.agVer || "todo") !== "mio" ? botonSuelta() : "");
  for (let i = 0; i < 7; i++) {
    const d = sumaDias(lun, i), f = iso(d), evs = eventosDe(f).filter(pasaFiltro), esHoy = f === hoyIso();
    const nom = d.toLocaleDateString(loc(), { weekday: "long", day: "numeric" });
    h += '<div class="dia' + (esHoy ? " hoy" : "") + '">' + esc(nom.charAt(0).toUpperCase() + nom.slice(1)) + (esHoy ? " · " + t("hoy").toLowerCase() : "") + "</div>" +
      (evs.length ? evs.map(a => lineaEvento(a, f <= hoyIso())).join("") : '<div class="vacio">' + t("nada") + "</div>");
  }
  const g = datos && datos.generado ? new Date(datos.generado) : null;
  if (g && !isNaN(g)) {
    h += '<div class="peq" style="text-align:center;margin-top:16px">' + esc(t("actualizada", { f: g.toLocaleDateString(loc(), { day: "numeric", month: "short" }) + " " + hora(g) })) + "</div>";
  }
  h += botonFab();
  const v = document.getElementById("vAgenda"); v.innerHTML = h;
  activaFab(v);
  v.querySelectorAll("[data-ver]").forEach(e => e.onclick = () => { ajustes.agVer = e.dataset.ver; guarda("ajustes", ajustes); pintaAgenda(); });
  v.querySelector("#bAnt").onclick = () => { semana--; pintaAgenda(); };
  v.querySelector("#bSig").onclick = () => { semana++; pintaAgenda(); };
  activaClases(v); activaSuelta(v);
}

// ----- 2.6: «+ Apuntar» desde el móvil (llega al Excel como «apunte_….txt», modApuntar.AplicarApunteApp) -----
let apForm = null;
function abreApuntar() {
  apForm = { que: "", tipo: "", desde: hoyIso(), hasta: "", varios: false, otro: false, todo: true, hora: "", llega: "", dur: "60", rep: "", aviso: "", imp: false, nota: "", error: "" };
  volverDe = vista === "Apuntar" ? volverDe : vista;
  vista = "Apuntar"; pinta(); window.scrollTo(0, 0);
}
function pintaApuntar() {
  const F = apForm, v = document.getElementById("vApuntar"), nombres = (T[ajustes.idioma] || T.es).tipos || T.es.tipos;
  const chip = (attr, val, txt, on) => '<span class="chip mon' + (on ? " on" : "") + '" ' + attr + '="' + esc(val) + '">' + txt + "</span>";
  const manana = iso(sumaDias(new Date(), 1));
  const otro = F.otro || (F.desde !== hoyIso() && F.desde !== manana);
  const DUR = [["30", "30 min"], ["60", "1 h"], ["90", "1 h 30"], ["120", "2 h"], ["180", "3 h"], ["240", "4 h"]];
  let h = '<button class="volver" id="bVolverAp">‹ ' + t("volver") + "</button><h2>" + t("apTit") + "</h2>" +
    '<label for="aQue">' + t("apQue") + '</label><input id="aQue" maxlength="60" placeholder="' + esc(t("apQuePh")) + '" value="' + esc(F.que) + '">' +
    "<label>" + t("apTipo") + '</label><div class="chips">' +
    Object.keys(TIPOS_AP).map(k => chip("data-tipo", k, TIPOS_AP[k][0] + " " + esc(nombres[k] || k), F.tipo === k)).join("") + "</div>" +
    "<label>" + t("apCuando") + '</label><div class="chips">' + chip("data-dia", "hoy", t("hoy"), !otro && F.desde === hoyIso()) +
    chip("data-dia", "manana", t("apManana"), !otro && F.desde === manana) + chip("data-dia", "otro", t("apOtroDia"), otro) +
    chip("data-varios", "1", t("apVarios"), F.varios) + "</div>";
  if (otro || F.varios) h += '<div class="fila">' + '<div><label for="aDesde">' + t("fecha") + '</label><input id="aDesde" type="date" value="' + esc(F.desde) + '"></div>' +
    (F.varios ? '<div><label for="aHasta">' + t("apHasta") + '</label><input id="aHasta" type="date" min="' + esc(F.desde) + '" value="' + esc(F.hasta) + '"></div>' : "") + "</div>";
  h += "<label>" + t("apHora") + '</label><div class="seg">' + chip("data-todo", "1", t("apTodoDia"), F.todo) + chip("data-todo", "0", t("apAUnaHora"), !F.todo) + "</div>";
  if (!F.todo && F.varios) h += '<div class="fila"><div><label for="aHora">' + t("apSale") + '</label><input id="aHora" type="time" value="' + esc(F.hora) + '"></div>' +
    '<div><label for="aLlega">' + t("apLlega") + '</label><input id="aLlega" type="time" value="' + esc(F.llega) + '"></div></div>';
  else if (!F.todo) h += '<div class="fila"><div><label for="aHora">' + t("apHora").replace(/[¿?]/g, "") + '</label><input id="aHora" type="time" value="' + esc(F.hora) + '"></div>' +
    '<div><label for="aDur">' + t("apDura") + '</label><select id="aDur">' + DUR.map(d => '<option value="' + d[0] + '"' + (F.dur === d[0] ? " selected" : "") + ">" + d[1] + "</option>").join("") + "</select></div></div>";
  h += "<label>" + t("apRepetir") + '</label><div class="chips">' +
    [["", "apNo"], ["S1", "apSemana"], ["S2", "apSemana2"], ["LV", "apLV"], ["MD", "apMes"], ["AN", "apAnio"]].map(x => chip("data-rep", x[0], t(x[1]), F.rep === x[0])).join("") + "</div>" +
    "<label>" + t("apAvisar") + '</label><div class="chips">' +
    [["", "apNo"], ["DIA", "apMismoDia"], ["ANTES", "apDiaAntes"], ["SEMANA", "apSemanaAntes"]].map(x => chip("data-aviso", x[0], t(x[1]), F.aviso === x[0])).join("") +
    chip("data-imp", "1", t("apImportante"), F.imp) + "</div>" +
    '<label for="aNota">' + t("nota") + '</label><input id="aNota" maxlength="80" value="' + esc(F.nota) + '">' +
    '<div class="error" id="eAp">' + esc(F.error) + '</div><button class="principal" id="bGuardaAp">' + t("guardar") + "</button>";
  const ult = cola.filter(a => a.tipo === "apunte").slice(-6).reverse();
  if (ult.length) h += '<div class="tarjeta"><div class="peq">' + t("apUltimos") + '</div><div class="lista">' + ult.map(a => "<div><span>" + esc(a.resumen || "") + "</span>" +
    '<span class="estado ' + a.estado + '">' + (a.estado === "pend" ? "⏳ " + t("pend") : a.estado === "excel" ? "✓✓ " + t("enExcel") : "⏳ " + t("porRecoger")) + "</span></div>").join("") + "</div></div>";
  v.innerHTML = h;
  const lee2 = () => {
    F.que = v.querySelector("#aQue").value; F.nota = v.querySelector("#aNota").value;
    const d = v.querySelector("#aDesde"); if (d) F.desde = d.value;
    const ha = v.querySelector("#aHasta"); if (ha) F.hasta = ha.value;
    const ho = v.querySelector("#aHora"); if (ho) F.hora = ho.value;
    const ll = v.querySelector("#aLlega"); if (ll) F.llega = ll.value;
    const du = v.querySelector("#aDur"); if (du) F.dur = du.value;
  };
  const re = fn => e => { lee2(); fn(e.currentTarget.dataset); F.error = ""; pintaApuntar(); };
  v.querySelectorAll("[data-tipo]").forEach(e => e.onclick = re(d => { F.tipo = F.tipo === d.tipo ? "" : d.tipo; }));
  v.querySelectorAll("[data-dia]").forEach(e => e.onclick = re(d => {
    F.otro = d.dia === "otro"; if (d.dia === "hoy") F.desde = hoyIso(); if (d.dia === "manana") F.desde = manana;
  }));
  v.querySelectorAll("[data-varios]").forEach(e => e.onclick = re(() => { F.varios = !F.varios; if (!F.varios) F.hasta = ""; }));
  v.querySelectorAll("[data-todo]").forEach(e => e.onclick = re(d => { F.todo = d.todo === "1"; }));
  v.querySelectorAll("[data-rep]").forEach(e => e.onclick = re(d => { F.rep = d.rep; }));
  v.querySelectorAll("[data-aviso]").forEach(e => e.onclick = re(d => { F.aviso = d.aviso; }));
  v.querySelectorAll("[data-imp]").forEach(e => e.onclick = re(() => { F.imp = !F.imp; }));
  const ad = v.querySelector("#aDesde"); if (ad) ad.onchange = () => { lee2(); pintaApuntar(); };
  v.querySelector("#bVolverAp").onclick = () => { apForm = null; irA(volverDe); };
  v.querySelector("#bGuardaAp").onclick = () => { lee2(); guardaApunte(); };
}
function guardaApunte() {
  const F = apForm, que = limpio(F.que);
  const hasta = F.varios && F.hasta > F.desde ? F.hasta : "";
  F.error = !que ? t("apErrQue") : !/^\d{4}-\d{2}-\d{2}$/.test(F.desde) ? t("errFecha") : (F.varios && F.hasta && F.hasta <= F.desde) ? t("apErrHasta")
    : (!F.todo && !/^\d{1,2}:\d{2}/.test(F.hora)) ? t("apErrHora") : "";
  if (F.error) { pintaApuntar(); return; }
  const hora = F.todo ? "" : F.hora.slice(0, 5), multi = !!hasta;
  const dur = F.todo || multi ? "" : F.dur;
  const llega = !F.todo && multi && /^\d{1,2}:\d{2}/.test(F.llega) ? F.llega.slice(0, 5) : "";   // llegada: solo con varios días y hora de salida
  const tp = TIPOS_AP[F.tipo] ? TIPOS_AP[F.tipo][0] + " " : "";
  const resumen = tp + (F.imp ? "★ " : "") + que + " · " + fechaCorta(F.desde) + (hora ? " " + hora : "") + (hasta ? " – " + fechaCorta(hasta) + (llega ? " " + llega : "") : "");
  // «tipo» ya lo usa el Excel para saber qué archivo es (Apunte); el tipo de apunte va en «tipoap».
  const a = creaAccion("apunte", ["tipo=Apunte", "que=" + que, "tipoap=" + F.tipo, "desde=" + F.desde, "hasta=" + hasta, "hora=" + hora, "llega=" + llega, "dur=" + dur,
    "repite=" + F.rep, "aviso=" + F.aviso, "importante=" + (F.imp ? "1" : ""), "nota=" + limpio(F.nota)], resumen);
  if (!a) { F.error = t("errEspacio"); pintaApuntar(); return; }
  apuntesTel[a.id] = { f0: F.desde, f1: hasta, h: hora, llega: llega, d: +dur || 0, que: que, tipo: F.tipo, rep: F.rep, imp: F.imp }; guarda("apuntes", apuntesTel);
  apForm = null;
  exito(t("apGuardado")); irA(volverDe === "Apuntar" ? "Agenda" : volverDe);
}

function pintaAjustes() {
  const v = document.getElementById("vAjustes");
  v.innerHTML = "<h2>" + t("ajustes") + "</h2>" + htmlAviso() +
    "<label>" + t("idioma") + '</label><div class="seg"><span class="chip mon' + (ajustes.idioma === "es" ? " on" : "") + '" data-idioma="es">Español</span>' +
    '<span class="chip mon' + (ajustes.idioma === "ro" ? " on" : "") + '" data-idioma="ro">Română</span></div>' +
    "<label>" + t("monedaDef") + '</label><div class="seg"><span class="chip mon' + (ajustes.moneda === "RON" ? " on" : "") + '" data-moneda="RON">' + t("lei") + "</span>" +
    '<span class="chip mon' + (ajustes.moneda === "EUR" ? " on" : "") + '" data-moneda="EUR">' + t("eur") + "</span></div>" +
    '<label for="iCarpeta">' + t("carpeta") + '</label><input id="iCarpeta" value="' + esc(ajustes.carpeta) + '">' +
    '<div class="fila" style="margin-top:8px"><button id="bCarpeta">' + t("guardarCarpeta") + '</button><button id="bComprobar">' + t("comprobar") + "</button></div>" +
    '<div class="peq" id="rCarpeta" style="margin-top:8px"></div>' +
    '<button class="principal" style="margin-top:16px" id="bActualizar">' + t("actualizar") + "</button>" +
    (instalable ? '<button style="margin-top:10px;width:100%" class="bInstalar">' + t("instalar") + "</button>" : "") +
    (cuenta ? '<div class="tarjeta"><div class="peq">' + t("cuenta") + '</div><div style="margin:6px 0 10px">' + esc(cuenta.username || cuenta.name || "") + '</div><button id="bSalir">' + t("salir") + "</button></div>" : "") +
    '<div class="peq" style="text-align:center;margin-top:16px">' + t("version") + " " + esc(CFG.version || "1") + (DEMO ? " · demo" : "") + "</div>";
  v.querySelectorAll("[data-idioma]").forEach(e => e.onclick = () => { ajustes.idioma = e.dataset.idioma; guarda("ajustes", ajustes); document.documentElement.lang = ajustes.idioma; pinta(); });
  v.querySelectorAll("[data-moneda]").forEach(e => e.onclick = () => { ajustes.moneda = e.dataset.moneda; form.moneda = ajustes.moneda; guarda("ajustes", ajustes); pinta(); });
  v.querySelector("#bCarpeta").onclick = () => { ajustes.carpeta = v.querySelector("#iCarpeta").value.trim().replace(/^\/+|\/+$/g, ""); guarda("ajustes", ajustes); toast("✓"); };
  v.querySelector("#bComprobar").onclick = async () => {
    const r = v.querySelector("#rCarpeta"); r.textContent = "…";
    if (DEMO) { r.textContent = t("demo"); return; }
    try { await leeDatosOneDrive(v.querySelector("#iCarpeta").value.trim()); r.textContent = t("carpetaOk"); }
    catch (e) { r.textContent = e.nodatos ? t("carpetaNo") : t("errRed"); }
  };
  v.querySelector("#bActualizar").onclick = () => { aviso = ""; sincroniza(true); toast("…"); };
  const bs = v.querySelector("#bSalir"); if (bs) bs.onclick = () => pca.logoutRedirect({ account: cuenta });
}

function pintaEntrar() {
  document.getElementById("vEntrar").innerHTML = '<div style="text-align:center;padding-top:40px"><img src="icon-192.png" width="96" height="96" alt="" style="border-radius:22px">' +
    '<h1 style="margin-top:18px">' + t("entrarTit") + '</h1><p class="peq" style="font-size:15px;line-height:1.5">' + t("entrarTxt") + "</p>" +
    '<button class="principal" id="bEntrar">' + t("entrar") + "</button>" +
    '<div class="seg" style="margin-top:20px"><span class="chip mon' + (ajustes.idioma === "es" ? " on" : "") + '" data-idioma="es">Español</span><span class="chip mon' + (ajustes.idioma === "ro" ? " on" : "") + '" data-idioma="ro">Română</span></div></div>';
  document.getElementById("bEntrar").onclick = () => { if (pca) pca.loginRedirect({ scopes: SCOPES }); else location.reload(); };
  document.querySelectorAll("#vEntrar [data-idioma]").forEach(e => e.onclick = () => { ajustes.idioma = e.dataset.idioma; guarda("ajustes", ajustes); pinta(); });
}

// 1.3: color de cada sección, como en el Excel (Agenda violeta, Clases azul, Gastos coral).
const SECCION = { Inicio: "agenda", Agenda: "agenda", Apuntar: "agenda", Juego: "agenda", Ajustes: "agenda", Cobros: "clases", Lista: "clases", Gasto: "gastos", Deporte: "bienestar" };
const VISTAS = { Inicio: pintaInicio, Gasto: pintaGasto, Cobros: pintaCobros, Agenda: pintaAgenda, Ajustes: pintaAjustes, Lista: pintaLista, Juego: () => pintaJuego(),
  Apuntar: pintaApuntar, Deporte: () => { if (window.pintaDeporte) window.pintaDeporte(); } };
function pinta() {
  document.querySelectorAll("nav [data-i]").forEach(e => e.textContent = t(e.dataset.i));
  const sinCuenta = !DEMO && listo && !cuenta;
  if (vista === "Lista" && !claseAbierta) vista = "Inicio";
  if (vista === "Apuntar" && !apForm) vista = "Agenda";
  if ((vista === "Deporte" || vista === "Apuntar") && !excel26()) vista = "Inicio";
  const bDep = document.querySelector('nav [data-v="Deporte"]'); if (bDep) bDep.classList.toggle("oculto", !excel26());
  document.getElementById("nav").classList.toggle("oculto", sinCuenta);
  Object.keys(VISTAS).concat("Entrar").forEach(n => document.getElementById("v" + n).classList.toggle("oculto", sinCuenta ? n !== "Entrar" : n !== vista));
  document.querySelectorAll("nav button").forEach(b => b.classList.toggle("on", b.dataset.v === vista || (vista === "Apuntar" && b.dataset.v === "Agenda")));
  if (sinCuenta) { pintaEntrar(); return; }
  document.body.classList.toggle("en-juego", vista === "Juego");
  document.body.dataset.sec = SECCION[vista] || "agenda";
  VISTAS[vista]();
  document.querySelectorAll(".bInstalar").forEach(b => b.onclick = async () => { if (!instalable) return; instalable.prompt(); await instalable.userChoice; instalable = null; pinta(); });
  const br = document.getElementById("bReentrar"); if (br) br.onclick = () => pca.acquireTokenRedirect({ scopes: SCOPES, account: cuenta });
}

function irA(v) { if (window.paraTarta) window.paraTarta(); vista = v; if (v === "Agenda") semana = 0; if (v === "Cobros") alumnoCobro = null; if (v !== "Lista") claseAbierta = null; if (v !== "Apuntar") apForm = null; pinta(); window.scrollTo(0, 0); }

// ---------- Arranque ----------
document.querySelectorAll("nav button").forEach(b => b.onclick = () => irA(b.dataset.v));
window.addEventListener("online", () => sincroniza(true));
window.addEventListener("offline", pinta);
document.addEventListener("visibilitychange", () => { if (document.visibilityState === "visible") sincroniza(false); });
window.addEventListener("beforeinstallprompt", e => { e.preventDefault(); instalable = e; pinta(); });
if ("serviceWorker" in navigator && location.protocol === "https:") navigator.serviceWorker.register("sw.js").catch(() => null);
document.documentElement.lang = ajustes.idioma;

(async function arranca() {
  pinta();
  if (!DEMO) {
    try { await iniciaCuenta(); } catch (e) { console.warn(e); aviso = "errRed"; }
    listo = true;
  }
  pinta();
  if (DEMO || cuenta) sincroniza(true);
})();
