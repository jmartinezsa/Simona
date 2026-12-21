"use strict";
// App de Simona — 2.6: Bienestar › Deporte.
// Cronómetro que sigue contando aunque se cierre la app, zonas trabajadas (+ Otra), esfuerzo, pulsaciones y kcal a mano,
// nota y «Apuntar a mano». Objetivo semanal (días) marcado al cumplirlo.
// Un entreno puede tener tramos (Pierna 18:00–18:40, luego Cardio 18:40–19:05): sigue siendo UN entreno, con el tiempo de cada actividad.
// Cada entreno va a Entrada/ como «entreno_….txt» (lo lee modBienestar.AplicarEntrenoApp del Excel P2.6).
// Tramos: una línea «tramo=<actividad>;<inicio hh:mm>;<fin hh:mm>;<minutos>» por tramo (el resto de claves, igual que antes).
// Lo que manda el Excel está en datos_app.json › deporte: {actividades, objetivo, semana, entrenos[{id,f,ini,fin,min,act}]}.
// Los entrenos NO van a la agenda.
// 2.7: rutinas (datos_app.json › deporte.rutinas {"Full body":[{e,s,r,p,n}]}, se escriben en el Excel). Con el crono en marcha,
// la rutina de la actividad de ahora sale debajo: un círculo por serie, el peso se puede cambiar (pasa a ser el de la rutina)
// y, al marcar una serie, cuenta atrás de descanso que vibra al terminar. Al guardar, una línea por ejercicio:
// «ej=<actividad>;<ejercicio>;<series hechas>;<series>;<peso>». Última pesada de la báscula: deporte.bascula.

Object.assign(T.es, {
  deporte: "Deporte", depTit: "Deporte", depSemana: "Esta semana", depObjetivo: "{n} de {o} días",
  depCumplido: "¡Objetivo de la semana cumplido! ✓", depFaltan: "Faltan {n} para el objetivo",
  depEmpezar: "▶ Empezar entreno", depTerminar: "■ Terminar", depCancelar: "Cancelar el entreno",
  depCancelarQ: "¿Cancelar este entreno? No se guarda nada.", depEnMarcha: "Entrenando desde las {h}",
  depMano: "Apuntar a mano", depQue: "¿Qué has trabajado?", depOtra: "+ Otra", depOtraNombre: "Nombre (por ejemplo: Natación)",
  depAnadir: "Añadir", depEsfuerzo: "Esfuerzo (opcional)", depSuave: "Suave", depNormal: "Normal", depFuerte: "Fuerte",
  depEmpezo: "Empezó", depTermino: "Terminó", depDuracion: "Duración (min)", depReloj: "Del reloj (opcional)",
  depPulso: "Pulso medio", depPulsoMax: "Pulso máx.", depKcal: "Kcal", depAlTerminar: "Al terminar", depNuevo: "Apuntar entreno",
  depErrVacio: "Pon la duración (o la hora de empezar y terminar) o qué has trabajado.", depErrFutura: "El día no puede ser futuro.",
  depGuardado: "Entreno guardado.", depUltimos: "Últimos entrenos", depNinguno: "Todavía no hay entrenos apuntados.",
  depDescartar: "Descartar", depMarcaHint: "Toca lo que vas a hacer. Al cambiar de actividad, toca la siguiente: el tiempo de cada una se apunta solo.",
  tEntreno: "Entreno", depAhora: "Ahora: {a}", depElige: "¿Qué estás haciendo?", depTramos: "Tramos de este entreno", depMas: "¿Algo más, sin tiempo?",
  depRutina: "Rutina {a}", depSeries: "{n} de {t} series", depDescanso: "Descanso", depSaltar: "Saltar", depDescFin: "¡A por la siguiente serie!",
  depDescNo: "No", depRutinas: "Rutinas", depVerRut: "Toca una para ver sus ejercicios.", depPesoHoy: "Peso cambiado hoy: {l}",
  depRutHint: "Toca un círculo al acabar cada serie. Toca el peso para cambiarlo.", depUltPesada: "Última pesada · {f}",
  depDesdeAnt: "{d} kg desde la anterior", depSinPesar: "Hace {n} días que no te pesas", depGrasa: "Grasa", depMusculo: "Músculo",
  depHueso: "Hueso", depAgua: "Agua", depVisceral: "Visceral", depListo: "Listo"
});
Object.assign(T.ro, {
  deporte: "Sport", depTit: "Sport", depSemana: "Săptămâna aceasta", depObjetivo: "{n} din {o} zile",
  depCumplido: "Obiectivul săptămânii e atins! ✓", depFaltan: "Mai ai {n} până la obiectiv",
  depEmpezar: "▶ Începe antrenamentul", depTerminar: "■ Termină", depCancelar: "Anulează antrenamentul",
  depCancelarQ: "Anulezi antrenamentul? Nu se salvează nimic.", depEnMarcha: "Antrenament început la {h}",
  depMano: "Notează de mână", depQue: "Ce ai lucrat?", depOtra: "+ Alta", depOtraNombre: "Nume (de exemplu: Înot)",
  depAnadir: "Adaugă", depEsfuerzo: "Efort (opțional)", depSuave: "Ușor", depNormal: "Normal", depFuerte: "Intens",
  depEmpezo: "Început", depTermino: "Terminat", depDuracion: "Durata (min)", depReloj: "De la ceas (opțional)",
  depPulso: "Puls mediu", depPulsoMax: "Puls max.", depKcal: "Kcal", depAlTerminar: "La final", depNuevo: "Notează antrenament",
  depErrVacio: "Pune durata (sau ora de început și de sfârșit) sau ce ai lucrat.", depErrFutura: "Ziua nu poate fi în viitor.",
  depGuardado: "Antrenament salvat.", depUltimos: "Ultimele antrenamente", depNinguno: "Încă nu sunt antrenamente notate.",
  depDescartar: "Renunță", depMarcaHint: "Atinge ce urmează să faci. Când schimbi, atinge următoarea: timpul fiecăreia se notează singur.",
  tEntreno: "Antrenament", depAhora: "Acum: {a}", depElige: "Ce faci acum?", depTramos: "Părțile antrenamentului", depMas: "Altceva, fără timp?",
  depRutina: "Rutina {a}", depSeries: "{n} din {t} serii", depDescanso: "Pauză", depSaltar: "Sari peste", depDescFin: "Următoarea serie!",
  depDescNo: "Nu", depRutinas: "Rutine", depVerRut: "Atinge una ca să-i vezi exercițiile.", depPesoHoy: "Greutate schimbată azi: {l}",
  depRutHint: "Atinge un cerc când termini fiecare serie. Atinge greutatea ca s-o schimbi.", depUltPesada: "Ultima cântărire · {f}",
  depDesdeAnt: "{d} kg față de cea anterioară", depSinPesar: "Nu te-ai cântărit de {n} zile", depGrasa: "Grăsime", depMusculo: "Mușchi",
  depHueso: "Oase", depAgua: "Apă", depVisceral: "Viscerală", depListo: "Gata"
});

const DEP_BASICAS = ["Pierna", "Brazo", "Torso", "Glúteo", "Abdomen", "Cardio", "Andar", "Estiramientos", "Clase dirigida"];
const DEP_RO = { "Pierna": "Picioare", "Brazo": "Brațe", "Torso": "Trunchi", "Glúteo": "Fesieri", "Abdomen": "Abdomen", "Cardio": "Cardio",
  "Andar": "Mers", "Estiramientos": "Stretching", "Clase dirigida": "Clasă de grup" };
const DEP_ESF = ["Suave", "Normal", "Fuerte"];   // así los guarda el Excel (en español)

let crono = lee("crono", null);             // {ini: ms, tramos: [{act, ini: ms}]} mientras se entrena (sobrevive al cierre)
let depOtras = lee("depOtras", []);         // actividades nuevas apuntadas en el teléfono
let depForm = null;                          // formulario abierto («Al terminar» o «a mano»)
let depTic = null;
let rutEst = lee("rutEst", null);           // series marcadas del entreno en marcha: {ini: crono.ini, h: {"act|i": n}}
let depPesos = lee("depPesos", {});         // pesos cambiados en el teléfono: {"act|ejercicio" (minúsculas): {p, t}}
let descanso = lee("descanso", null);       // {fin: ms} cuenta atrás entre series
let depDesc = lee("depDesc", 60);           // segundos de descanso (0 = sin cuenta atrás)
let depEditP = null;                        // ejercicio cuyo peso se está cambiando ("act|i")
let depVerRut = null;                       // rutina abierta sin entrenar

function depNombre(a) { return ajustes.idioma === "ro" && DEP_RO[a] ? DEP_RO[a] : a; }
function depDatos() { return (datos && datos.deporte && typeof datos.deporte === "object") ? datos.deporte : {}; }
function depActividades() {
  const l = (depDatos().actividades || DEP_BASICAS).slice();
  depOtras.forEach(o => { if (!l.some(x => x.toLowerCase() === o.toLowerCase())) l.push(o); });
  return l;
}
function depMin(h) { const m = /^(\d{1,2}):(\d{2})/.exec(h || ""); return m ? (+m[1]) * 60 + (+m[2]) : -1; }
function depHora(d) { return String(d.getHours()).padStart(2, "0") + ":" + String(d.getMinutes()).padStart(2, "0"); }
function reloj(ms) { const s = Math.max(0, Math.floor(ms / 1000)); return (s >= 3600 ? Math.floor(s / 3600) + ":" : "") + [Math.floor(s / 60) % 60, s % 60].map(x => String(x).padStart(2, "0")).join(":"); }
// Cambiar de actividad con el crono en marcha: se cierra el tramo anterior ahora y empieza el nuevo.
// Si el tramo actual lleva menos de un minuto (toque equivocado), solo se cambia su actividad.
function depCambiaTramo(a) {
  const l = crono.tramos || (crono.tramos = []), ult = l[l.length - 1], ahora = Date.now();
  if (ult && ult.act === a) return;
  if (!ult) l.push({ act: a, ini: crono.ini });
  else if (ahora - ult.ini < 60000) { ult.act = a; const ant = l[l.length - 2]; if (ant && ant.act === a) l.pop(); }
  else l.push({ act: a, ini: ahora });
  guarda("crono", crono);
}
// Tramos cerrados (al terminar): [{act, ini: "hh:mm", fin: "hh:mm", min}]
function depTramosFin(fin) {
  const l = crono.tramos || [], r = [];
  l.forEach((x, i) => {
    const f = i + 1 < l.length ? l[i + 1].ini : fin, min = Math.round((f - x.ini) / 60000);
    const ant = r[r.length - 1];
    if (ant && ant.act === x.act) { ant.fin = depHora(new Date(f)); ant.min += min; return; }
    r.push({ act: x.act, ini: depHora(new Date(x.ini)), fin: depHora(new Date(f)), min: min });
  });
  return r.filter(x => x.min > 0);
}
function depTramosHtml(tr, conQuitar) {
  return '<div class="lista dep-tramos">' + tr.map((x, i) => "<div><span><b>" + esc(depNombre(x.act)) + '</b> <span class="peq">' + esc(x.ini + "–" + x.fin) + "</span></span><span>" +
    depDur(x.min) + (conQuitar ? ' <a href="#" data-qtramo="' + i + '">✕</a>' : "") + "</span></div>").join("") + "</div>";
}
function depDur(min) { min = Math.round(min || 0); const h = Math.floor(min / 60), m = min % 60; return h ? h + " h" + (m ? " " + m + " min" : "") : m + " min"; }

// ---- 2.7: rutinas y báscula -------------------------------------------------------------------------------
function fmtKg(p) { return String(Math.round(p * 10) / 10).replace(".", ","); }
function depRutinas() { const r = depDatos().rutinas; return r && typeof r === "object" ? r : {}; }
function rutDe(act) {
  const R = depRutinas(), k = Object.keys(R).find(x => x.toLowerCase() === String(act || "").toLowerCase());
  return k && Array.isArray(R[k]) && R[k].length ? R[k] : null;
}
function rutClave(act, e) { return (act + "|" + e.e).toLowerCase(); }
// Peso de un ejercicio: el cambiado en el teléfono mientras el Excel no mande datos más nuevos; si no, el del Excel
function pesoDe(act, e) {
  const o = depPesos[rutClave(act, e)], gen = Date.parse((datos && datos.generado) || "") || 0;
  if (o && o.t > gen) return o.p;
  return e.p != null && e.p !== "" ? +e.p : null;
}
function pasoKg(p) { return p < 10 ? 0.5 : p < 40 ? 1 : 2.5; }
function rutEstado() {
  if (!crono) return null;
  if (!rutEst || rutEst.ini !== crono.ini) { rutEst = { ini: crono.ini, h: {} }; guarda("rutEst", rutEst); }
  return rutEst;
}
function rutHechas(act, i) { const st = rutEstado(); return st ? Math.max(0, +st.h[(act + "|" + i).toLowerCase()] || 0) : 0; }
function rutCuenta(act) {
  const R = rutDe(act); let n = 0, tot = 0;
  (R || []).forEach((e, i) => { const s = Math.max(1, +e.s || 1); tot += s; n += Math.min(s, rutHechas(act, i)); });
  return { n: n, t: tot };
}
function rutHtml(act, conMarcas) {
  const R = rutDe(act);
  if (!R) return "";
  const c = rutCuenta(act);
  let h = '<div class="tarjeta dep-rut"><div class="cab"><b>' + esc(t("depRutina", { a: depNombre(act) })) + "</b>" +
    (conMarcas ? '<span class="peq">' + t("depSeries", { n: c.n, t: c.t }) + "</span>" : "") + "</div>";
  if (conMarcas && descanso && descanso.fin > Date.now())
    h += '<div class="dep-desc"><span>' + t("depDescanso") + ' <b id="dDescT">' + reloj(descanso.fin - Date.now()) + "</b></span>" +
      '<span><button data-d15="1">+15 s</button> <button data-dsk="1">' + t("depSaltar") + "</button></span></div>";
  R.forEach((e, i) => {
    const s = Math.max(1, +e.s || 1), hh = conMarcas ? rutHechas(act, i) : 0, p = pesoDe(act, e), k = (act + "|" + i).toLowerCase();
    let kg = "";
    if (depEditP === k) kg = '<span class="dep-kged"><button data-kgm="' + i + '">−</button><input id="iKg" inputmode="decimal" value="' + esc(fmtKg(p || 0)) + '">' +
      '<button data-kgp="' + i + '">+</button><button class="principal" data-kgok="' + i + '">✓</button></span>';
    else if (p != null) kg = '<span class="dep-kg" data-kg="' + i + '">' + esc(fmtKg(p)) + " kg ✎</span>";
    h += '<div class="dep-ej' + (conMarcas && hh >= s ? " ok" : "") + '"><div class="dep-ej1"><span><b>' + esc(e.e) + '</b> <span class="peq">' +
      esc((s > 1 ? s + " × " : "") + (e.r || "")) + "</span></span>" + kg + "</div>" + (e.n ? '<div class="peq">' + esc(e.n) + "</div>" : "");
    if (conMarcas) {
      h += '<div class="dep-series">';
      for (let j = 0; j < s; j++) h += '<span class="dep-s' + (j < hh ? " on" : "") + '" data-s="' + i + ":" + j + '">' + (j < hh ? "✓" : j + 1) + "</span>";
      h += "</div>";
    }
    h += "</div>";
  });
  if (conMarcas) h += '<div class="peq dep-rhint">' + t("depRutHint") + '</div><div class="dep-dsel"><span class="peq">' + t("depDescanso") + ":</span>" +
    [0, 30, 60, 90].map(x => '<span class="chip mon' + (depDesc === x ? " on" : "") + '" data-dd="' + x + '">' + (x ? x + " s" : t("depDescNo")) + "</span>").join("") + "</div>";
  return h + "</div>";
}
function rutActiva(v, act, conMarcas, repinta) {
  v.querySelectorAll("[data-s]").forEach(c => c.onclick = () => {
    const [i, j] = c.dataset.s.split(":").map(Number), st = rutEstado(), k = (act + "|" + i).toLowerCase(), h = +st.h[k] || 0;
    const nuevo = j < h ? j : j + 1;
    st.h[k] = nuevo; guarda("rutEst", st);
    try { navigator.vibrate && navigator.vibrate(30); } catch (e) { /* */ }
    const c2 = rutCuenta(act);
    if (nuevo > h && depDesc > 0 && c2.n < c2.t) { descanso = { fin: Date.now() + depDesc * 1000 }; guarda("descanso", descanso); }
    repinta();
  });
  v.querySelectorAll("[data-kg]").forEach(c => c.onclick = () => { depEditP = (act + "|" + c.dataset.kg).toLowerCase(); repinta(); });
  const R = rutDe(act), inp = v.querySelector("#iKg");
  const val = () => parseFloat(String(inp.value).replace(",", ".")) || 0;
  v.querySelectorAll("[data-kgm],[data-kgp]").forEach(b => b.onclick = () => {
    const x = val(), d = pasoKg(x) * (b.dataset.kgm != null ? -1 : 1); inp.value = fmtKg(Math.max(0, Math.round((x + d) * 10) / 10));
  });
  v.querySelectorAll("[data-kgok]").forEach(b => b.onclick = () => {
    const x = val(), e = R && R[+b.dataset.kgok];
    if (e && x > 0) { depPesos[rutClave(act, e)] = { p: Math.round(x * 10) / 10, t: Date.now() }; guarda("depPesos", depPesos); }
    depEditP = null; repinta();
  });
  if (!conMarcas) return;
  v.querySelectorAll("[data-dd]").forEach(c => c.onclick = () => { depDesc = +c.dataset.dd; guarda("depDesc", depDesc); if (!depDesc) { descanso = null; guarda("descanso", null); } repinta(); });
  const sk = v.querySelector("[data-dsk]"); if (sk) sk.onclick = () => { descanso = null; guarda("descanso", null); repinta(); };
  const m15 = v.querySelector("[data-d15]"); if (m15) m15.onclick = () => { descanso.fin += 15000; guarda("descanso", descanso); repinta(); };
}
// Al terminar: lo hecho de cada rutina usada (actividades de los tramos o con series marcadas)
function rutResumen(tramos) {
  const acts = [];
  tramos.map(x => x.act).forEach(a => { if (rutDe(a) && !acts.some(x => x.toLowerCase() === a.toLowerCase())) acts.push(a); });
  if (rutEst && crono && rutEst.ini === crono.ini) Object.keys(rutEst.h).forEach(k => {
    const a = depActividades().concat(Object.keys(depRutinas())).find(x => x.toLowerCase() === k.slice(0, k.lastIndexOf("|")));
    if (a && rutDe(a) && rutEst.h[k] > 0 && !acts.some(x => x.toLowerCase() === a.toLowerCase())) acts.push(a);
  });
  return acts.map(a => ({ act: a, ej: rutDe(a).map((e, i) => ({ e: e.e, s: Math.max(1, +e.s || 1), h: Math.min(Math.max(1, +e.s || 1), rutHechas(a, i)), p: pesoDe(a, e), p0: e.p != null && e.p !== "" ? +e.p : null })) }));
}
function basculaHtml() {
  const b = typeof basculaActual === "function" ? basculaActual() : depDatos().bascula;
  if (!b || !b.f || b.peso == null) return "";
  const dias = Math.round((deIso(hoyIso()) - deIso(b.f)) / 86400000), d = b.pesoAnt != null ? b.peso - b.pesoAnt : null;
  const it = (k, v, u) => v == null ? "" : "<div><small>" + t(k) + "</small>" + fmtKg(v) + (u ? " " + u : "") + "</div>";
  return '<div class="tarjeta dep-bas"><div class="peq">' + t("depUltPesada", { f: fechaCorta(b.f) }) + (b.od ? " ⏳" : "") + "</div>" +
    '<div><b class="dep-kgbig">' + fmtKg(b.peso) + " kg</b>" + (d != null && Math.abs(d) >= 0.05 ? ' <span class="peq">' + t("depDesdeAnt", { d: (d > 0 ? "+" : "") + fmtKg(d) }) + "</span>" : "") + "</div>" +
    '<div class="dep-basg">' + it("depGrasa", b.grasa, "%") + it("depMusculo", b.musculo, "kg") + it("depHueso", b.hueso, "kg") + it("depAgua", b.agua, "%") + "</div>" +
    (dias > (+b.aviso || 10) ? '<div class="dep-aviso">' + t("depSinPesar", { n: dias }) + "</div>" : "") + "</div>";
}

// Entrenos del Excel más los del teléfono que el Excel aún no ha recogido.
function depEntrenos() {
  const ex = (depDatos().entrenos || []).map(e => Object.assign({ tel: false }, e));
  const ids = new Set(ex.map(e => String(e.id)));
  for (const acc in entrenosTel) {
    if (ids.has("APP|" + acc)) continue;
    ex.push(Object.assign({ tel: true, id: "APP|" + acc }, entrenosTel[acc]));
  }
  return ex.sort((a, b) => (b.f + (b.ini || "")).localeCompare(a.f + (a.ini || "")));
}

function depSemanaHtml(todos) {
  const lun = lunes(new Date()), obj = Math.max(1, +depDatos().objetivo || 3);
  const dias = new Set(todos.map(e => e.f));
  let n = 0, s = '<div class="dep-dias">';
  for (let i = 0; i < 7; i++) {
    const f = iso(sumaDias(lun, i)), hecho = dias.has(f);
    if (hecho) n++;
    const letra = sumaDias(lun, i).toLocaleDateString(loc(), { weekday: "narrow" }).toUpperCase();
    s += '<div class="dep-dia' + (hecho ? " on" : "") + (f === hoyIso() ? " hoy" : "") + '"><span>' + esc(letra) + "</span><b>" + (hecho ? "✓" : "") + "</b></div>";
  }
  s += "</div>";
  const ok = n >= obj;
  return '<div class="tarjeta dep-sem' + (ok ? " cumplido" : "") + '"><div class="cab"><span class="peq">' + t("depSemana") + "</span><b>" +
    t("depObjetivo", { n: n, o: obj }) + "</b></div>" + s + barra(n / obj * 100, "var(--sec)", "var(--sec0)") +
    '<div class="peq dep-meta">' + (ok ? "<b>" + t("depCumplido") + "</b>" : t("depFaltan", { n: obj - n })) + "</div></div>";
}

function depChipsAct(sel, attr) {
  return '<div class="chips">' + depActividades().map(a => '<span class="chip' + (sel.includes(a) ? " on" : "") + '" ' + attr + '="' + esc(a) + '">' + esc(depNombre(a)) + "</span>").join("") +
    '<span class="chip dep-otra" data-otra="1">' + t("depOtra") + "</span></div>" +
    '<div class="dep-nueva oculto"><input id="iOtra" maxlength="30" placeholder="' + esc(t("depOtraNombre")) + '"><button id="bOtra">' + t("depAnadir") + "</button></div>";
}
function depActivaOtra(v, alAnadir) {
  const b = v.querySelector("[data-otra]"), caja = v.querySelector(".dep-nueva");
  if (!b) return;
  b.onclick = () => { caja.classList.remove("oculto"); v.querySelector("#iOtra").focus(); };
  v.querySelector("#bOtra").onclick = () => {
    const n = limpio(v.querySelector("#iOtra").value).replace(/\|/g, " ").replace(/\s+/g, " ").trim();
    if (!n) return;
    const ya = depActividades().find(x => x.toLowerCase() === n.toLowerCase());
    if (!ya) { depOtras.push(n); guarda("depOtras", depOtras); }
    alAnadir(ya || n);
  };
}

function pintaDeporte() {
  const v = document.getElementById("vDeporte");
  clearInterval(depTic); depTic = null;
  if (depForm) { pintaDepForm(v); return; }
  const todos = depEntrenos();
  let h = "<h2>" + t("depTit") + "</h2>" + htmlAviso() + depSemanaHtml(todos);
  if (crono) {
    const tr = crono.tramos || [], act = tr.length ? tr[tr.length - 1].act : "";
    const hechos = tr.length > 1 ? depTramosFin(tr[tr.length - 1].ini) : [];
    h += '<div class="tarjeta dep-crono"><div class="peq">' + t("depEnMarcha", { h: depHora(new Date(crono.ini)) }) + '</div><div class="dep-reloj" id="dReloj"></div>' +
      '<div class="dep-ahora">' + (act ? esc(t("depAhora", { a: depNombre(act) })) + ' · <span id="dTramo"></span>' : t("depElige")) + "</div>" +
      (hechos.length ? depTramosHtml(hechos, false) : "") +
      '<div class="peq" style="margin:8px 0">' + t("depMarcaHint") + "</div>" + depChipsAct(act ? [act] : [], "data-cact") +
      '<button class="principal" id="bTerminar" style="margin-top:14px">' + t("depTerminar") + "</button>" +
      '<button class="dep-link" id="bCancelaCrono">' + t("depCancelar") + "</button></div>";
    if (act) h += rutHtml(act, true);
  } else {
    h += '<button class="principal dep-grande" id="bEmpezar">' + t("depEmpezar") + "</button>" +
      '<button class="b-suelta dep-mano" id="bMano">+ ' + t("depMano") + "</button>";
    const conR = depActividades().concat(Object.keys(depRutinas())).filter((a, i, l) => rutDe(a) && l.findIndex(x => x.toLowerCase() === a.toLowerCase()) === i);
    if (conR.length) {
      h += '<div class="tarjeta"><div class="peq">' + t("depRutinas") + " · " + t("depVerRut") + '</div><div class="chips">' +
        conR.map(a => '<span class="chip' + (depVerRut && depVerRut.toLowerCase() === a.toLowerCase() ? " on" : "") + '" data-vrut="' + esc(a) + '">' + esc(depNombre(a)) + "</span>").join("") + "</div></div>";
      if (depVerRut && rutDe(depVerRut)) h += rutHtml(depVerRut, false);
    }
  }
  h += basculaHtml();
  h += '<div class="tarjeta"><div class="peq">' + t("depUltimos") + "</div>" +
    (todos.length ? '<div class="lista">' + todos.slice(0, 12).map(e => "<div><span><b>" + esc(fechaCorta(e.f)) + "</b> " +
      esc(e.tramos ? String(e.tramos).split("|").map(x => { const p = x.split(";"); return depNombre(p[0]) + " " + (p[3] || "") + "′"; }).join(", ")
        : (String(e.act || "").split("|").filter(Boolean).map(depNombre).join(", ") || "—")) + "</span><span class=\"peq\">" +
      [e.rut ? esc(String(e.rut).split("|").map(x => { const p = x.split(";"); return "✓" + p[1] + "/" + p[2]; }).join(" ")) : "", e.min ? depDur(e.min) : ""].filter(Boolean).join(" · ") +
      (e.tel ? " ⏳" : "") + "</span></div>").join("") + "</div>"
      : '<div class="vacio">' + t("depNinguno") + "</div>") + "</div>";
  v.innerHTML = h;
  if (crono) {
    const r = v.querySelector("#dReloj"), rt = v.querySelector("#dTramo"), tr = crono.tramos || [];
    const tic = () => {
      const s = Math.max(0, Math.floor((Date.now() - crono.ini) / 1000)); r.textContent = [Math.floor(s / 3600), Math.floor(s / 60) % 60, s % 60].map(x => String(x).padStart(2, "0")).join(":");
      if (rt && tr.length) rt.textContent = reloj(Date.now() - tr[tr.length - 1].ini);
      if (descanso) {   // descanso entre series: al llegar a 0, vibra y avisa
        const dt = v.querySelector("#dDescT"), q = descanso.fin - Date.now();
        if (q <= 0) {
          descanso = null; guarda("descanso", null);
          try { navigator.vibrate && navigator.vibrate([300, 150, 300, 150, 300]); } catch (e) { /* */ }
          toast(t("depDescFin")); pintaDeporte();
        } else if (dt) dt.textContent = reloj(q);
      }
    };
    tic(); depTic = setInterval(() => { if (vista !== "Deporte" || !crono) { clearInterval(depTic); return; } tic(); }, 1000);
    v.querySelectorAll("[data-cact]").forEach(c => c.onclick = () => { depCambiaTramo(c.dataset.cact); depEditP = null; try { navigator.vibrate && navigator.vibrate(30); } catch (e) { /* */ } pintaDeporte(); });
    const actA = tr.length ? tr[tr.length - 1].act : "";
    if (actA) rutActiva(v, actA, true, pintaDeporte);
    depActivaOtra(v, a => { depCambiaTramo(a); pintaDeporte(); });
    v.querySelector("#bTerminar").onclick = () => {
      const ini = new Date(crono.ini), fin = new Date(), tramos = depTramosFin(fin.getTime());
      depForm = { fecha: iso(ini), ini: depHora(ini), fin: depHora(fin), min: String(Math.max(1, Math.round((fin - ini) / 60000))), act: [], tramos: tramos,
        esf: "", pulso: "", pulsomax: "", kcal: "", nota: "", deCrono: true, error: "", rut: rutResumen(tramos) };
      descanso = null; guarda("descanso", null);
      pintaDeporte(); window.scrollTo(0, 0);
    };
    v.querySelector("#bCancelaCrono").onclick = () => {
      if (!confirm(t("depCancelarQ"))) return;
      crono = null; guarda("crono", null); rutEst = null; guarda("rutEst", null); descanso = null; guarda("descanso", null); pintaDeporte();
    };
  } else {
    v.querySelector("#bEmpezar").onclick = () => { crono = { ini: Date.now(), act: [] }; guarda("crono", crono); exito(); pintaDeporte(); };
    v.querySelector("#bMano").onclick = () => {
      depForm = { fecha: hoyIso(), ini: "", fin: "", min: "", act: [], tramos: [], esf: "", pulso: "", pulsomax: "", kcal: "", nota: "", deCrono: false, error: "" };
      pintaDeporte(); window.scrollTo(0, 0);
    };
    v.querySelectorAll("[data-vrut]").forEach(c => c.onclick = () => {
      depVerRut = depVerRut && depVerRut.toLowerCase() === c.dataset.vrut.toLowerCase() ? null : c.dataset.vrut; depEditP = null; pintaDeporte();
    });
    if (depVerRut && rutDe(depVerRut)) rutActiva(v, depVerRut, false, pintaDeporte);
  }
}

function pintaDepForm(v) {
  const F = depForm;
  const num = (id, k, ph) => '<div><label for="' + id + '">' + ph + '</label><input id="' + id + '" inputmode="numeric" value="' + esc(F[k]) + '"></div>';
  v.innerHTML = '<button class="volver" id="bVolverDep">‹ ' + t("volver") + "</button><h2>" + (F.deCrono ? t("depAlTerminar") : t("depNuevo")) + "</h2>" +
    '<label for="dFecha">' + t("fecha") + '</label><input id="dFecha" type="date" max="' + hoyIso() + '" value="' + esc(F.fecha) + '">' +
    '<div class="fila3"><div><label for="dIni">' + t("depEmpezo") + '</label><input id="dIni" type="time" value="' + esc(F.ini) + '"></div>' +
    '<div><label for="dFin">' + t("depTermino") + '</label><input id="dFin" type="time" value="' + esc(F.fin) + '"></div>' +
    num("dMin", "min", t("depDuracion")) + "</div>" +
    (F.tramos.length ? "<label>" + t("depTramos") + "</label>" + depTramosHtml(F.tramos, true) + "<label>" + t("depMas") + "</label>" : "<label>" + t("depQue") + "</label>") +
    depChipsAct(F.act, "data-fact") + rutFormHtml(F) +
    "<label>" + t("depEsfuerzo") + '</label><div class="seg">' + DEP_ESF.map(e => '<span class="chip mon' + (F.esf === e ? " on" : "") + '" data-esf="' + e + '">' + t("dep" + e) + "</span>").join("") + "</div>" +
    "<label>" + t("depReloj") + '</label><div class="fila3">' + num("dPulso", "pulso", t("depPulso")) + num("dPulsoMax", "pulsomax", t("depPulsoMax")) + num("dKcal", "kcal", t("depKcal")) + "</div>" +
    '<label for="dNota">' + t("nota") + '</label><input id="dNota" maxlength="80" value="' + esc(F.nota) + '">' +
    '<div class="error" id="eDep">' + esc(F.error) + '</div><button class="principal" id="bGuardaDep">' + t("guardar") + "</button>" +
    (F.deCrono ? "" : '<button class="dep-link" id="bDescartaDep">' + t("depDescartar") + "</button>");
  const lee2 = () => {
    F.fecha = v.querySelector("#dFecha").value; F.ini = v.querySelector("#dIni").value; F.fin = v.querySelector("#dFin").value;
    F.min = v.querySelector("#dMin").value; F.pulso = v.querySelector("#dPulso").value; F.pulsomax = v.querySelector("#dPulsoMax").value;
    F.kcal = v.querySelector("#dKcal").value; F.nota = v.querySelector("#dNota").value;
  };
  const recalcula = () => {   // con las dos horas, la duración sale sola
    lee2(); const a = depMin(F.ini), b = depMin(F.fin);
    if (a >= 0 && b >= 0) { let d = b - a; if (d <= 0) d += 1440; F.min = String(d); v.querySelector("#dMin").value = F.min; }
  };
  v.querySelector("#dIni").onchange = recalcula; v.querySelector("#dFin").onchange = recalcula;
  v.querySelectorAll("[data-fact]").forEach(c => c.onclick = () => {
    lee2(); const a = c.dataset.fact; F.act = F.act.includes(a) ? F.act.filter(x => x !== a) : F.act.concat(a); pintaDepForm(v);
  });
  depActivaOtra(v, a => { lee2(); if (!F.act.includes(a)) F.act.push(a); pintaDepForm(v); });
  v.querySelectorAll("[data-qtramo]").forEach(e => e.onclick = ev => {   // quitar un tramo: se resta su tiempo
    ev.preventDefault(); lee2(); const x = F.tramos.splice(+e.dataset.qtramo, 1)[0];
    if (x) F.min = String(Math.max(0, (parseInt(F.min, 10) || 0) - x.min));
    pintaDepForm(v);
  });
  v.querySelectorAll("[data-esf]").forEach(c => c.onclick = () => { lee2(); F.esf = F.esf === c.dataset.esf ? "" : c.dataset.esf; pintaDepForm(v); });
  v.querySelector("#bVolverDep").onclick = () => { lee2(); depForm = null; pintaDeporte(); };   // con el crono en marcha, sigue contando
  const bd = v.querySelector("#bDescartaDep"); if (bd) bd.onclick = () => { depForm = null; pintaDeporte(); };
  v.querySelector("#bGuardaDep").onclick = () => { lee2(); guardaEntreno(v); };
}

function rutFormHtml(F) {
  if (!F.rut || !F.rut.length) return "";
  return '<div class="tarjeta dep-rutfin">' + F.rut.map(r => {
    const n = r.ej.reduce((a, e) => a + e.h, 0), tot = r.ej.reduce((a, e) => a + e.s, 0);
    const camb = r.ej.filter(e => e.h > 0 && e.p != null && e.p !== e.p0).map(e => e.e + " " + fmtKg(e.p) + " kg");
    return "<div><b>" + esc(t("depRutina", { a: depNombre(r.act) })) + ":</b> " + t("depSeries", { n: n, t: tot }) + (n >= tot ? " ✓" : "") + "</div>" +
      (camb.length ? '<div class="peq">' + esc(t("depPesoHoy", { l: camb.join(", ") })) + "</div>" : "");
  }).join("") + "</div>";
}

function guardaEntreno(v) {
  const F = depForm, min = Math.round(parseFloat(String(F.min).replace(",", ".")) || 0);
  const n = x => { const k = Math.round(parseFloat(String(x).replace(",", ".")) || 0); return k > 0 ? String(k) : ""; };
  const todas = [];   // actividades sin repetir: las de los tramos y las marcadas sin tiempo
  F.tramos.map(x => x.act).concat(F.act).concat((F.rut || []).filter(r => r.ej.some(e => e.h > 0)).map(r => r.act)).forEach(a => { if (!todas.includes(a)) todas.push(a); });
  F.error = !/^\d{4}-\d{2}-\d{2}$/.test(F.fecha) ? t("errFecha") : F.fecha > hoyIso() ? t("depErrFutura") : (min <= 0 && !todas.length) ? t("depErrVacio") : "";
  if (F.error) { pintaDepForm(v); return; }
  const lim = a => limpio(a).replace(/\|/g, " ");
  const act = todas.map(lim).join("|");
  const tramos = F.tramos.map(x => lim(x.act) + ";" + x.ini + ";" + x.fin + ";" + x.min).join("|");
  const lim2 = x => lim(x).replace(/;/g, ",");
  const ejLineas = [], rutPartes = [];
  (F.rut || []).forEach(r => {
    let nh = 0, nt = 0;
    r.ej.forEach(e => { nh += e.h; nt += e.s; ejLineas.push("ej=" + lim2(r.act) + ";" + lim2(e.e) + ";" + e.h + ";" + e.s + ";" + (e.p != null ? String(e.p) : "")); });
    rutPartes.push(lim2(r.act) + ";" + nh + ";" + nt);
  });
  const rutTxt = rutPartes.length ? " · " + rutPartes.map(x => { const p = x.split(";"); return p[1] + "/" + p[2]; }).join(" ") : "";
  const resumen = fechaCorta(F.fecha) + " · " + (F.tramos.length ? F.tramos.map(x => depNombre(x.act) + " " + x.min + "′").join(", ") : (todas.map(depNombre).join(", ") || "—")) +
    (min > 0 ? " · " + depDur(min) : "");
  const a = creaAccion("entreno", ["tipo=Entreno", "fecha=" + F.fecha, "inicio=" + limpio(F.ini), "fin=" + limpio(F.fin), "minutos=" + (min > 0 ? min : ""),
    "actividades=" + act, "esfuerzo=" + F.esf, "pulso=" + n(F.pulso), "pulsomax=" + n(F.pulsomax), "kcal=" + n(F.kcal), "nota=" + limpio(F.nota)].concat(F.tramos.map(x => "tramo=" + lim(x.act) + ";" + x.ini + ";" + x.fin + ";" + x.min))
    .concat(ejLineas), resumen + rutTxt);
  if (!a) { F.error = t("errEspacio"); pintaDepForm(v); return; }
  entrenosTel[a.id] = { acc: a.id, f: F.fecha, ini: F.ini, fin: F.fin, min: min, act: act, tramos: tramos, rut: rutPartes.join("|") }; guarda("entrenos", entrenosTel);
  if (F.deCrono) { crono = null; guarda("crono", null); rutEst = null; guarda("rutEst", null); descanso = null; guarda("descanso", null); }
  depForm = null;
  exito(t("depGuardado")); pintaDeporte(); window.scrollTo(0, 0);
}

window.pintaDeporte = pintaDeporte;
if (vista === "Deporte") pinta();
