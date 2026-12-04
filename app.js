"use strict";
// App de Simona: frase del día, agenda (solo ver) y apuntar gastos.
// Lee datos_app.json (lo escribe el Excel) y deja cada gasto como un archivo en Entrada/.

const CFG = window.APP_CONFIG || {};
const DEMO = !CFG.clientId;
const GRAPH = "https://graph.microsoft.com/v1.0/me/drive/root:/";
const MSAL_URL = "https://cdn.jsdelivr.net/npm/@azure/msal-browser@3/lib/msal-browser.min.js";
const SCOPES = ["Files.ReadWrite", "User.Read"];

// ---------- Textos ----------
const T = {
  es: {
    inicio: "Inicio", gasto: "Gasto", agenda: "Agenda", ajustes: "Ajustes",
    hola: "Hola, {n}", fraseDia: "Frase del día", hoy: "Hoy", nadaHoy: "Hoy no hay nada en la agenda.",
    apuntar: "Apuntar gasto", sinc: "Sincronizado con OneDrive · {h}", sincNunca: "Aún sin sincronizar",
    sinConex: "Sin internet: los gastos se envían cuando vuelva", pendientes: "{n} gasto(s) por enviar",
    nuevoGasto: "Nuevo gasto", categoria: "Categoría", subcategoria: "Subcategoría", fecha: "Fecha",
    importe: "Importe", moneda: "Moneda", nota: "Nota (opcional)", guardar: "Guardar",
    errCat: "Elige una categoría", errSub: "Elige una subcategoría", errImp: "Escribe un importe mayor que 0",
    errFecha: "Elige la fecha", guardado: "Guardado. Se envía a OneDrive.", guardadoDemo: "Guardado (modo ejemplo: no se envía).",
    ultimos: "Últimos gastos", pend: "por enviar", env: "enviado", quitar: "Quitar",
    quitarQ: "¿Quitar este gasto? Todavía no se ha enviado.",
    sinCats: "Todavía no hay categorías. Abre el Excel en el ordenador para que las mande.",
    actualizada: "Agenda del Excel del {f}", cancelada: "cancelada",
    idioma: "Idioma", monedaDef: "Moneda por defecto", carpeta: "Carpeta de OneDrive",
    comprobar: "Comprobar", guardarCarpeta: "Guardar carpeta", carpetaOk: "Encontrados los datos del Excel ✓",
    carpetaNo: "No encuentro datos_app.json en esa carpeta.", cuenta: "Cuenta", salir: "Cerrar sesión",
    actualizar: "Actualizar ahora", version: "Versión", instalar: "Instalar la app",
    entrarTit: "Bienvenida", entrarTxt: "Entra con tu cuenta de Microsoft (la misma de OneDrive). Solo hace falta la primera vez.",
    entrar: "Entrar con Microsoft", reentrar: "Hay que volver a entrar en la cuenta de Microsoft.",
    demo: "Modo ejemplo: datos de prueba, no se envía nada a OneDrive.",
    errRed: "No se pudo sincronizar. Se volverá a intentar.", nodatos: "Aún no hay datos del Excel en esa carpeta. Abre el Excel en el ordenador.",
    sinfrase: "La frase llegará cuando se abra el Excel en el ordenador.", nada: "Nada",
    semanaAnt: "Semana anterior", semanaSig: "Semana siguiente", lei: "Lei", eur: "€"
  },
  ro: {
    inicio: "Acasă", gasto: "Cheltuială", agenda: "Agenda", ajustes: "Setări",
    hola: "Bună, {n}", fraseDia: "Fraza zilei", hoy: "Azi", nadaHoy: "Azi nu e nimic în agendă.",
    apuntar: "Notează o cheltuială", sinc: "Sincronizat cu OneDrive · {h}", sincNunca: "Încă nesincronizat",
    sinConex: "Fără internet: cheltuielile se trimit când revine", pendientes: "{n} cheltuieli de trimis",
    nuevoGasto: "Cheltuială nouă", categoria: "Categorie", subcategoria: "Subcategorie", fecha: "Data",
    importe: "Suma", moneda: "Moneda", nota: "Notă (opțional)", guardar: "Salvează",
    errCat: "Alege o categorie", errSub: "Alege o subcategorie", errImp: "Scrie o sumă mai mare ca 0",
    errFecha: "Alege data", guardado: "Salvat. Se trimite la OneDrive.", guardadoDemo: "Salvat (mod exemplu: nu se trimite).",
    ultimos: "Ultimele cheltuieli", pend: "de trimis", env: "trimis", quitar: "Șterge",
    quitarQ: "Ștergi această cheltuială? Încă nu a fost trimisă.",
    sinCats: "Încă nu sunt categorii. Deschide Excelul pe calculator ca să le trimită.",
    actualizada: "Agenda din Excel de la {f}", cancelada: "anulată",
    idioma: "Limba", monedaDef: "Moneda implicită", carpeta: "Dosarul din OneDrive",
    comprobar: "Verifică", guardarCarpeta: "Salvează dosarul", carpetaOk: "Am găsit datele din Excel ✓",
    carpetaNo: "Nu găsesc datos_app.json în acest dosar.", cuenta: "Cont", salir: "Ieși din cont",
    actualizar: "Actualizează acum", version: "Versiunea", instalar: "Instalează aplicația",
    entrarTit: "Bun venit", entrarTxt: "Intră cu contul tău Microsoft (același de la OneDrive). E nevoie doar prima dată.",
    entrar: "Intră cu Microsoft", reentrar: "Trebuie să intri din nou în contul Microsoft.",
    demo: "Mod exemplu: date de probă, nu se trimite nimic la OneDrive.",
    errRed: "Nu s-a putut sincroniza. Se încearcă din nou.", nodatos: "Încă nu sunt date din Excel în acest dosar. Deschide Excelul pe calculator.",
    sinfrase: "Fraza vine când se deschide Excelul pe calculator.", nada: "Nimic",
    semanaAnt: "Săptămâna trecută", semanaSig: "Săptămâna următoare", lei: "Lei", eur: "€"
  }
};

// ---------- Estado guardado en el teléfono ----------
function lee(k, def) { try { const v = localStorage.getItem("simona." + k); return v ? JSON.parse(v) : def; } catch (e) { return def; } }
function guarda(k, v) { try { localStorage.setItem("simona." + k, JSON.stringify(v)); } catch (e) { /* sin espacio */ } }

const ajustes = Object.assign({ idioma: "es", moneda: "RON", carpeta: CFG.carpeta || "Control clases/App" }, lee("ajustes", {}));
let datos = lee("datos", null);          // último datos_app.json
let ultimaSinc = lee("ultimaSinc", null); // ISO
let cola = lee("cola", []);              // gastos: {id, archivo, texto, resumen..., estado}
let vista = "Inicio", semana = 0, aviso = "", sincronizando = false, ultimoIntento = 0;
let pca = null, cuenta = null, instalable = null, listo = DEMO;
const form = { cat: "", sub: "", fecha: "", importe: "", moneda: ajustes.moneda, nota: "", error: "" };

function t(k, v) { let s = (T[ajustes.idioma] || T.es)[k] || T.es[k] || k; if (v) for (const x in v) s = s.replace("{" + x + "}", v[x]); return s; }
function loc() { return ajustes.idioma === "ro" ? "ro-RO" : "es-ES"; }
function esc(s) { return String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c])); }
function iso(d) { return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); }
function deIso(s) { const p = s.split("-"); return new Date(+p[0], +p[1] - 1, +p[2]); }
function hoyIso() { return iso(new Date()); }
function lunes(d) { const x = new Date(d.getFullYear(), d.getMonth(), d.getDate()); const w = (x.getDay() + 6) % 7; x.setDate(x.getDate() - w); return x; }
function sumaDias(d, n) { const x = new Date(d); x.setDate(x.getDate() + n); return x; }
function dinero(n, m) { return Number(n).toLocaleString(loc(), { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + (m === "EUR" ? " €" : " lei"); }
function fechaCorta(s) { const d = deIso(s); return String(d.getDate()).padStart(2, "0") + "/" + String(d.getMonth() + 1).padStart(2, "0"); }
function hora(d) { return d.toLocaleTimeString(loc(), { hour: "2-digit", minute: "2-digit" }); }
function toast(m) { const e = document.getElementById("toast"); e.textContent = m; e.classList.add("ver"); clearTimeout(toast.t); toast.t = setTimeout(() => e.classList.remove("ver"), 2600); }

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
  try {
    const r = await pca.acquireTokenSilent({ scopes: SCOPES, account: cuenta });
    return r.accessToken;
  } catch (e) {
    if (e instanceof msal.InteractionRequiredAuthError) { aviso = "reentrar"; }
    throw e;
  }
}

function ruta(p) { return p.split("/").filter(Boolean).map(encodeURIComponent).join("/"); }

async function leeDatosOneDrive(carpeta) {
  const tk = await token();
  const r = await fetch(GRAPH + ruta(carpeta + "/datos_app.json") + ":/content", { headers: { Authorization: "Bearer " + tk }, cache: "no-store" });
  if (r.status === 404) { const e = new Error("nodatos"); e.nodatos = true; throw e; }
  if (!r.ok) throw new Error("HTTP " + r.status);
  return JSON.parse((await r.text()).replace(/^﻿/, ""));
}

async function subeGasto(g) {
  const tk = await token();
  const url = GRAPH + ruta(ajustes.carpeta + "/Entrada/" + g.archivo) + ":/content";
  const put = () => fetch(url, { method: "PUT", headers: { Authorization: "Bearer " + tk, "Content-Type": "text/plain; charset=utf-8" }, body: g.texto });
  let r = await put();
  if (r.status === 404) {
    // Falta la subcarpeta Entrada: se crea y se reintenta.
    await fetch(GRAPH + ruta(ajustes.carpeta) + ":/children", {
      method: "POST", headers: { Authorization: "Bearer " + tk, "Content-Type": "application/json" },
      body: JSON.stringify({ name: "Entrada", folder: {}, "@microsoft.graph.conflictBehavior": "replace" })
    });
    r = await put();
  }
  if (!r.ok) throw new Error("HTTP " + r.status);
}

// ---------- Datos de ejemplo (sin clientId) ----------
async function datosEjemplo() {
  const j = await (await fetch("ejemplo/datos_app.json")).json();
  const delta = Math.round((lunes(new Date()) - lunes(deIso(j.generado.slice(0, 10)))) / 86400000);
  j.agenda.forEach(a => { a.f = iso(sumaDias(deIso(a.f), delta)); });
  j.frases.forEach((f, i) => { f.f = iso(sumaDias(new Date(), i)); });
  j.generado = iso(new Date()) + "T08:40:00";
  return j;
}

// ---------- Sincronizar ----------
async function sincroniza(forzar) {
  if (sincronizando) return;
  if (!forzar && Date.now() - ultimoIntento < 60000) return;
  sincronizando = true; ultimoIntento = Date.now();
  try {
    if (DEMO) {
      datos = await datosEjemplo(); guarda("datos", datos);
    } else if (cuenta && navigator.onLine) {
      aviso = "";
      for (const g of cola.filter(x => x.estado === "pend")) {
        await subeGasto(g); g.estado = "env"; g.enviado = new Date().toISOString(); guarda("cola", cola);
      }
      try { datos = await leeDatosOneDrive(ajustes.carpeta); guarda("datos", datos); }
      catch (e) { if (e.nodatos) aviso = "nodatos"; else throw e; }
      ultimaSinc = new Date().toISOString(); guarda("ultimaSinc", ultimaSinc);
    }
  } catch (e) {
    console.warn(e);
    if (!aviso) aviso = "errRed";
  } finally {
    sincronizando = false;
    // Se guardan como mucho los 40 últimos gastos ya enviados.
    const env = cola.filter(x => x.estado === "env");
    if (env.length > 40) { const fuera = new Set(env.slice(0, env.length - 40).map(x => x.id)); cola = cola.filter(x => !fuera.has(x.id)); guarda("cola", cola); }
    pinta();
  }
}

// ---------- Pantallas ----------
function lineaEvento(a) {
  const marcas = (a.x === "movida" ? " ↪" : "") + (a.imp ? " ★" : "");
  const extra = a.x === "cancelada" ? " · " + t("cancelada") : (a.n ? " · " + esc(a.n) : "");
  const h = a.k === "FESTIVO" ? "" : esc(a.h || "");
  return '<div class="ev' + (a.x === "cancelada" ? " cancelada" : "") + '" style="background:' + esc(a.bg || "#F1EFE8") + ";color:" + esc(a.fg || "#444441") + '">' +
    '<span class="h">' + h + "</span><span>" + esc(a.t) + marcas + extra + "</span></div>";
}
function eventosDe(f) { return ((datos && datos.agenda) || []).filter(a => a.f === f).sort((a, b) => (a.h || "").localeCompare(b.h || "")); }

function htmlAviso() {
  let s = "";
  if (DEMO) s += '<div class="aviso">' + t("demo") + "</div>";
  if (aviso === "reentrar") s += '<div class="aviso">' + t("reentrar") + ' <button id="bReentrar" style="margin-top:8px;width:100%">' + t("entrar") + "</button></div>";
  else if (aviso) s += '<div class="aviso">' + t(aviso) + "</div>";
  return s;
}

function pintaInicio() {
  const hoy = new Date();
  const fecha = hoy.toLocaleDateString(loc(), { weekday: "long", day: "numeric", month: "long" });
  const fr = ((datos && datos.frases) || []).find(f => f.f === hoyIso());
  const evs = eventosDe(hoyIso());
  const pend = cola.filter(x => x.estado === "pend").length;
  let estado = !navigator.onLine && !DEMO ? t("sinConex") : (ultimaSinc ? t("sinc", { h: hora(new Date(ultimaSinc)) }) : t("sincNunca"));
  if (pend) estado += " · " + t("pendientes", { n: pend });
  document.getElementById("vInicio").innerHTML =
    '<div class="peq">' + esc(fecha.charAt(0).toUpperCase() + fecha.slice(1)) + "</div>" +
    "<h1>" + esc(t("hola", { n: (datos && datos.nombre) || "Simona" })) + "</h1>" + htmlAviso() +
    '<div class="tarjeta frase"><div class="peq" style="color:var(--v)">' + t("fraseDia") + "</div>" +
    (fr ? '<div class="t">' + esc(fr.t) + "</div>" + (fr.tr ? '<div class="tr">' + esc(fr.tr) + "</div>" : "") + (fr.a ? '<div class="a">— ' + esc(fr.a) + "</div>" : "")
        : '<div class="tr">' + t("sinfrase") + "</div>") + "</div>" +
    '<div class="tarjeta"><div class="peq">' + t("hoy") + "</div>" +
    (evs.length ? evs.map(lineaEvento).join("") : '<div class="vacio">' + t("nadaHoy") + "</div>") + "</div>" +
    '<button class="principal" style="margin-top:16px" id="bApuntar">+ ' + t("apuntar") + "</button>" +
    (instalable ? '<button style="margin-top:10px;width:100%" class="bInstalar">' + t("instalar") + "</button>" : "") +
    '<div class="peq" style="text-align:center;margin-top:12px">' + esc(estado) + "</div>";
  document.getElementById("bApuntar").onclick = () => irA("Gasto");
}

function pintaGasto() {
  const cats = (datos && datos.categorias) || [];
  if (!form.fecha) form.fecha = hoyIso();
  const c = cats.find(x => x.cat === form.cat);
  const subs = c ? c.subs || [] : [];
  const ult = cola.slice(-15).reverse();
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
    '<div class="error" id="eForm">' + esc(form.error) + "</div>" +
    '<button class="principal" id="bGuardar">' + t("guardar") + "</button>";
  if (ult.length) h += '<div class="tarjeta"><div class="peq">' + t("ultimos") + '</div><div class="lista">' +
    ult.map(g => "<div><span>" + fechaCorta(g.fecha) + " · " + esc(g.cat) + (g.sub ? " › " + esc(g.sub) : "") + "<br><b>" + dinero(g.importe, g.moneda) + "</b></span>" +
      '<span class="estado ' + g.estado + '">' + (g.estado === "pend" ? "⏳ " + t("pend") + '<br><a href="#" data-quitar="' + g.id + '">' + t("quitar") + "</a>" : "✓ " + t("env")) + "</span></div>").join("") + "</div></div>";
  const v = document.getElementById("vGasto"); v.innerHTML = h;

  const guardaCampos = () => { form.fecha = v.querySelector("#iFecha").value; form.importe = v.querySelector("#iImporte").value; form.nota = v.querySelector("#iNota").value; };
  v.querySelectorAll("[data-cat]").forEach(e => e.onclick = () => { guardaCampos(); form.cat = e.dataset.cat; form.sub = ""; form.error = ""; pintaGasto(); });
  v.querySelectorAll("[data-sub]").forEach(e => e.onclick = () => { guardaCampos(); form.sub = e.dataset.sub; form.error = ""; pintaGasto(); });
  v.querySelectorAll("[data-mon]").forEach(e => e.onclick = () => { guardaCampos(); form.moneda = e.dataset.mon; pintaGasto(); });
  v.querySelector("#iImporte").oninput = () => { v.querySelector("#eForm").textContent = ""; form.error = ""; };
  v.querySelectorAll("[data-quitar]").forEach(e => e.onclick = ev => {
    ev.preventDefault(); if (!confirm(t("quitarQ"))) return;
    cola = cola.filter(x => !(x.id === e.dataset.quitar && x.estado === "pend")); guarda("cola", cola); pinta();
  });
  v.querySelector("#bGuardar").onclick = () => { guardaCampos(); guardaGasto(subs.length > 0); };
}

function guardaGasto(haySubs) {
  const imp = parseFloat(String(form.importe).replace(/\s/g, "").replace(",", "."));
  form.error = !form.cat ? t("errCat") : (haySubs && !form.sub) ? t("errSub") : !(imp > 0) ? t("errImp") : !/^\d{4}-\d{2}-\d{2}$/.test(form.fecha) ? t("errFecha") : "";
  if (form.error) { pintaGasto(); return; }
  const ahora = new Date();
  const id = (crypto.randomUUID ? crypto.randomUUID() : String(Date.now()) + Math.random().toString(16).slice(2)).replace(/-/g, "");
  const sello = iso(ahora).replace(/-/g, "") + "-" + [ahora.getHours(), ahora.getMinutes(), ahora.getSeconds()].map(n => String(n).padStart(2, "0")).join("");
  const limpio = s => String(s || "").replace(/[\r\n=]/g, " ").trim();
  const g = {
    id: id, archivo: "gasto_" + sello + "_" + id.slice(0, 6) + ".txt", fecha: form.fecha, cat: form.cat, sub: form.sub,
    importe: Math.round(imp * 100) / 100, moneda: form.moneda, nota: limpio(form.nota), estado: "pend", creado: ahora.toISOString()
  };
  g.texto = ["formato=1", "id=" + g.id, "creado=" + iso(ahora) + "T" + sello.slice(9, 11) + ":" + sello.slice(11, 13) + ":" + sello.slice(13, 15),
    "fecha=" + g.fecha, "tipo=Gasto", "categoria=" + limpio(g.cat), "subcategoria=" + limpio(g.sub),
    "importe=" + g.importe.toFixed(2), "moneda=" + g.moneda, "nota=" + g.nota, "origen=telefono"].join("\r\n") + "\r\n";
  if (DEMO) g.estado = "env";
  cola.push(g); guarda("cola", cola);
  form.sub = ""; form.importe = ""; form.nota = ""; form.error = ""; form.fecha = hoyIso();
  toast(DEMO ? t("guardadoDemo") : t("guardado"));
  pintaGasto();
  if (!DEMO) sincroniza(true);
}

function pintaAgenda() {
  const lun = sumaDias(lunes(new Date()), semana * 7), dom = sumaDias(lun, 6);
  const f1 = lun.toLocaleDateString(loc(), { day: "numeric", month: "short" }), f2 = dom.toLocaleDateString(loc(), { day: "numeric", month: "short" });
  let h = '<div class="cab"><div class="flechas"><button id="bAnt" aria-label="' + t("semanaAnt") + '">‹</button></div><h2 style="margin:0">' + esc(f1 + " – " + f2) +
    '</h2><div class="flechas"><button id="bSig" aria-label="' + t("semanaSig") + '">›</button></div></div>' + htmlAviso();
  for (let i = 0; i < 7; i++) {
    const d = sumaDias(lun, i), f = iso(d), evs = eventosDe(f), esHoy = f === hoyIso();
    const nom = d.toLocaleDateString(loc(), { weekday: "long", day: "numeric" });
    h += '<div class="dia' + (esHoy ? " hoy" : "") + '">' + esc(nom.charAt(0).toUpperCase() + nom.slice(1)) + (esHoy ? " · " + t("hoy").toLowerCase() : "") + "</div>" +
      (evs.length ? evs.map(lineaEvento).join("") : '<div class="vacio">' + t("nada") + "</div>");
  }
  if (datos && datos.generado) {
    const g = new Date(datos.generado);
    h += '<div class="peq" style="text-align:center;margin-top:16px">' + esc(t("actualizada", { f: g.toLocaleDateString(loc(), { day: "numeric", month: "short" }) + " " + hora(g) })) + "</div>";
  }
  const v = document.getElementById("vAgenda"); v.innerHTML = h;
  v.querySelector("#bAnt").onclick = () => { semana--; pintaAgenda(); };
  v.querySelector("#bSig").onclick = () => { semana++; pintaAgenda(); };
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
    (cuenta ? '<div class="tarjeta"><div class="peq">' + t("cuenta") + "</div><div style=\"margin:6px 0 10px\">" + esc(cuenta.username || cuenta.name || "") + '</div><button id="bSalir">' + t("salir") + "</button></div>" : "") +
    '<div class="peq" style="text-align:center;margin-top:16px">' + t("version") + " " + esc(CFG.version || "1.0") + (DEMO ? " · demo" : "") + "</div>";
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
    "<h1 style=\"margin-top:18px\">" + t("entrarTit") + '</h1><p class="peq" style="font-size:15px;line-height:1.5">' + t("entrarTxt") + "</p>" +
    '<button class="principal" id="bEntrar">' + t("entrar") + "</button>" +
    '<div class="seg" style="margin-top:20px"><span class="chip mon' + (ajustes.idioma === "es" ? " on" : "") + '" data-idioma="es">Español</span><span class="chip mon' + (ajustes.idioma === "ro" ? " on" : "") + '" data-idioma="ro">Română</span></div></div>';
  document.getElementById("bEntrar").onclick = () => { if (pca) pca.loginRedirect({ scopes: SCOPES }); else location.reload(); };
  document.querySelectorAll("#vEntrar [data-idioma]").forEach(e => e.onclick = () => { ajustes.idioma = e.dataset.idioma; guarda("ajustes", ajustes); pinta(); });
}

function pinta() {
  document.querySelectorAll("nav [data-i]").forEach(e => e.textContent = t(e.dataset.i));
  const sinCuenta = !DEMO && listo && !cuenta;
  document.getElementById("nav").classList.toggle("oculto", sinCuenta);
  ["Inicio", "Gasto", "Agenda", "Ajustes", "Entrar"].forEach(n => document.getElementById("v" + n).classList.toggle("oculto", sinCuenta ? n !== "Entrar" : n !== vista));
  document.querySelectorAll("nav button").forEach(b => b.classList.toggle("on", b.dataset.v === vista));
  if (sinCuenta) { pintaEntrar(); return; }
  ({ Inicio: pintaInicio, Gasto: pintaGasto, Agenda: pintaAgenda, Ajustes: pintaAjustes })[vista]();
  document.querySelectorAll(".bInstalar").forEach(b => b.onclick = async () => { if (!instalable) return; instalable.prompt(); await instalable.userChoice; instalable = null; pinta(); });
  const br = document.getElementById("bReentrar"); if (br) br.onclick = () => pca.acquireTokenRedirect({ scopes: SCOPES, account: cuenta });
}

function irA(v) { vista = v; if (v === "Agenda") semana = 0; pinta(); window.scrollTo(0, 0); }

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
