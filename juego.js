"use strict";
// Juego «Palabra del día»: adivinar una palabra de 5 letras en 6 intentos, en rumano o en español.
// Todo funciona sin internet: las palabras están en palabras.js (se carga al abrir el juego).
// Primero sale la palabra del día; al acabar, «Otra palabra» da una nueva al azar (tantas como quiera).
// Lo único que guarda es «simona.juego» (partida de hoy, racha y cuentas); no toca nada más de la app.

const JUEGO_INICIO = new Date(2026, 11, 14);   // día 0 de la lista de palabras del día
const JUEGO_ALFABETO = { es: "abcdefghijklmnñopqrstuvwxyz", ro: "abcdefghijklmnopqrstuvwxyzăâîșț" };
const JUEGO_TECLADO = {
  es: ["qwertyuiop", "asdfghjklñ", "<zxcvbnm>"],
  ro: ["qwertyuiop", "asdfghjkl", "<zxcvbnm>", "ăâîșț"]
};
const JUEGO_DICC = { es: "https://dle.rae.es/", ro: "https://dexonline.ro/definitie/" };

let juego = lee("juego", {});
let juegoFila = "", juegoMovida = false, juegoCargando = null;
const juegoSets = {};

function juegoIdioma() { return juego.idioma || (ajustes.idioma === "ro" ? "ro" : "es"); }
function juegoGuarda() { guarda("juego", juego); }

// Quita tildes en español (menos la ñ). En rumano, pasa ş ţ (con cedilla) a ș ț (con coma).
function juegoNormal(l, s) {
  s = String(s || "").toLowerCase().normalize("NFC");
  if (l === "ro") return s.replace(/ş/g, "ș").replace(/ţ/g, "ț");
  return s.replace(/ñ/g, "\u0000").normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/\u0000/g, "ñ");
}

function juegoCarga() {
  if (window.PALABRAS) return Promise.resolve();
  if (!juegoCargando) juegoCargando = cargaScript("palabras.js").catch(e => { juegoCargando = null; throw e; });
  return juegoCargando;
}

function juegoValidas(l) {
  if (!juegoSets[l]) {
    const v = window.PALABRAS[l].v, s = new Set();
    for (let i = 0; i < v.length; i += 5) s.add(v.slice(i, i + 5));
    juegoSets[l] = s;
  }
  return juegoSets[l];
}

function juegoDiaN(d) { return Math.round((new Date(d.getFullYear(), d.getMonth(), d.getDate()) - JUEGO_INICIO) / 86400000); }
function juegoPalabraDia(l) {
  const d = window.PALABRAS[l].d, n = d.length / 5, i = ((juegoDiaN(new Date()) % n) + n) % n;
  return d.slice(i * 5, i * 5 + 5);   // tal como se enseña (en español, con tilde)
}

// Estado de la partida de hoy en un idioma (si es de otro día, empieza una nueva).
function juegoEstado(l) {
  const e = juego[l] = Object.assign({ dia: "", pal: "", filas: [], fin: false, gano: false, racha: 0, ultima: "", mejor: 0, jugadas: 0, ganadas: 0 }, juego[l] || {});
  if (e.dia !== hoyIso() || !e.pal) { e.dia = hoyIso(); e.pal = juegoPalabraDia(l); e.filas = []; e.fin = false; e.gano = false; }
  const ayer = iso(sumaDias(new Date(), -1));
  if (e.ultima !== hoyIso() && e.ultima !== ayer) e.racha = 0;   // se rompió la racha
  return e;
}
// «Otra palabra»: una al azar de la lista de comunes (distinta de la que se acaba de jugar).
function juegoOtra() {
  const l = juegoIdioma(), e = juegoEstado(l), d = window.PALABRAS[l].d, n = d.length / 5;
  let p = e.pal;
  while (p === e.pal) { const i = Math.floor(Math.random() * n); p = d.slice(i * 5, i * 5 + 5); }
  e.pal = p; e.filas = []; e.fin = false; e.gano = false; juegoFila = "";
  juegoGuarda(); pintaJuego(); window.scrollTo(0, 0);
}
function juegoHechoHoy() {
  return ["es", "ro"].some(l => juego[l] && juego[l].ultima === hoyIso());   // ha acertado alguna hoy
}

// Colores de un intento: v = verde (en su sitio), n = naranja (en otro sitio), g = gris (no está).
function juegoColores(intento, sol) {
  const r = Array(5).fill("g"), resto = {};
  for (let i = 0; i < 5; i++) { if (intento[i] === sol[i]) r[i] = "v"; else resto[sol[i]] = (resto[sol[i]] || 0) + 1; }
  for (let i = 0; i < 5; i++) if (r[i] !== "v" && resto[intento[i]]) { r[i] = "n"; resto[intento[i]]--; }
  return r;
}

function juegoTecla(k) {
  if (!window.PALABRAS) return;
  const l = juegoIdioma(), e = juegoEstado(l);
  if (e.fin) return;
  if (k === "<") { juegoFila = juegoFila.slice(0, -1); pintaJuego(); return; }
  if (k === ">") { juegoEnvia(l, e); return; }
  if (juegoFila.length < 5 && JUEGO_ALFABETO[l].includes(k)) { juegoFila += k; pintaJuego(); }
}

function juegoEnvia(l, e) {
  if (juegoFila.length < 5) { toast(t("jCorta")); juegoMovida = true; pintaJuego(); return; }
  if (!juegoValidas(l).has(juegoFila)) { toast(t("jNoExiste")); juegoMovida = true; pintaJuego(); return; }
  const sol = juegoNormal(l, e.pal), intento = juegoFila;
  e.filas.push(intento); juegoFila = "";
  // Racha = días seguidos en los que ha acertado al menos una palabra (se puede jugar varias veces al día).
  if (intento === sol) {
    e.fin = true; e.gano = true; e.jugadas++; e.ganadas++;
    if (e.ultima !== hoyIso()) e.racha = e.ultima === iso(sumaDias(new Date(), -1)) ? e.racha + 1 : 1;
    e.ultima = hoyIso(); e.mejor = Math.max(e.mejor, e.racha);
  } else if (e.filas.length >= 6) {
    e.fin = true; e.gano = false; e.jugadas++;
  }
  juegoGuarda(); pintaJuego();
}

function pintaJuego() {
  const v = document.getElementById("vJuego"), l = juegoIdioma();
  const cab = '<div class="j-cab"><button class="volver" id="jVolver">‹ ' + t("inicio") + "</button>" +
    '<b class="j-tit">' + t("jTitulo") + "</b>" +
    '<div class="j-idi"><span class="chip mon' + (l === "ro" ? " on" : "") + '" data-jidi="ro">RO</span><span class="chip mon' + (l === "es" ? " on" : "") + '" data-jidi="es">ES</span></div></div>';
  if (!window.PALABRAS) {
    v.innerHTML = cab + '<div class="vacio" style="text-align:center;padding:40px 0">…</div>';
    juegoActiva(v);
    juegoCarga().then(() => { if (vista === "Juego") pintaJuego(); }).catch(() => { v.querySelector(".vacio").textContent = t("errRed"); });
    return;
  }
  const e = juegoEstado(l), sol = e.pal, solN = juegoNormal(l, sol);
  const teclas = {}, orden = { g: 1, n: 2, v: 3 };
  let rej = "";
  for (let f = 0; f < 6; f++) {
    const pal = f < e.filas.length ? e.filas[f] : (f === e.filas.length && !e.fin ? juegoFila : "");
    const col = f < e.filas.length ? juegoColores(pal, solN) : null;
    if (col) for (let i = 0; i < 5; i++) if (!teclas[pal[i]] || orden[col[i]] > orden[teclas[pal[i]]]) teclas[pal[i]] = col[i];
    const actual = f === e.filas.length && !e.fin;
    rej += '<div class="j-fila' + (actual && juegoMovida ? " j-mueve" : "") + '">';
    for (let i = 0; i < 5; i++) {
      const c = pal[i] || "";
      rej += '<div class="j-casa' + (col ? " j-" + col[i] : c ? " j-llena" : "") + '">' + esc(c.toLocaleUpperCase(l)) + "</div>";
    }
    rej += "</div>";
  }
  juegoMovida = false;
  let tec = '<div class="j-teclado">';
  for (const fila of JUEGO_TECLADO[l]) {
    tec += '<div class="j-tfila">';
    for (const k of fila) {
      const txt = k === "<" ? "⌫" : k === ">" ? t("jEnviar") : k.toLocaleUpperCase(l);
      tec += '<button class="j-tecla' + (k === "<" || k === ">" ? " j-ancha" : "") + (teclas[k] ? " j-" + teclas[k] : "") + '" data-k="' + esc(k) + '">' + esc(txt) + "</button>";
    }
    tec += "</div>";
  }
  tec += "</div>";
  const intento = Math.min(e.filas.length + (e.fin ? 0 : 1), 6);
  let fin = "";
  if (e.fin) {
    fin = '<div class="tarjeta j-fin"><div class="j-res">' + (e.gano ? t("jBien", { n: e.filas.length }) : t("jEra")) + "</div>" +
      '<div class="j-sol">' + esc(sol.toLocaleUpperCase(l)) + "</div>" +
      '<a class="j-dic" href="' + JUEGO_DICC[l] + encodeURIComponent(sol) + '" target="_blank" rel="noopener">' + t("jSignificado") + " ↗</a>" +
      '<div class="j-stats"><div><b>' + e.jugadas + "</b>" + t("jJugadas") + "</div><div><b>" + (e.jugadas ? Math.round(100 * e.ganadas / e.jugadas) : 0) + " %</b>" + t("jGanadas") +
      "</div><div><b>" + e.racha + "</b>" + t("jRachaC") + "</div><div><b>" + e.mejor + "</b>" + t("jMejor") + "</div></div>" +
      '<button class="principal" style="margin-top:14px" id="jOtra">' + t("jOtra") + "</button></div>";
  }
  v.innerHTML = cab +
    '<div class="j-info"><span>🔥 ' + t("jRacha", { n: e.racha }) + "</span><span>" + t("jIntento", { n: intento }) + "</span></div>" +
    '<div class="j-rejilla">' + rej + "</div>" +
    (!e.filas.length && !e.fin ? '<div class="peq j-ayuda">' + t("jAyuda") + "</div>" : "") +
    fin + (e.fin ? "" : tec);
  juegoActiva(v);
  v.querySelectorAll("[data-k]").forEach(b => b.onclick = () => juegoTecla(b.dataset.k));
  const bo = v.querySelector("#jOtra"); if (bo) bo.onclick = juegoOtra;
}

function juegoActiva(v) {
  v.querySelector("#jVolver").onclick = () => irA("Inicio");
  v.querySelectorAll("[data-jidi]").forEach(b => b.onclick = () => {
    if (juego.idioma === b.dataset.jidi) return;
    juego.idioma = b.dataset.jidi; juegoFila = ""; juegoGuarda(); pintaJuego();
  });
}

// Teclado del ordenador (por si se abre en el navegador).
document.addEventListener("keydown", ev => {
  if (vista !== "Juego" || ev.ctrlKey || ev.metaKey || ev.altKey) return;
  if (ev.key === "Enter") { ev.preventDefault(); juegoTecla(">"); }
  else if (ev.key === "Backspace") { ev.preventDefault(); juegoTecla("<"); }
  else if (ev.key && ev.key.length === 1) juegoTecla(juegoNormal("ro", ev.key));
});
