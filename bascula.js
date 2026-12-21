"use strict";
// App de Simona — 2.7.2: la báscula se lee también directamente de OneDrive.
// Simona exporta el historial de FitDays (Fitdays-….xlsx, a veces .csv) a App\Bascula. El Excel lo recoge y lo mueve a
// App\Importados, así que la app busca en las dos carpetas y lee el archivo más nuevo (lleva todo el historial).
// Cabeceras en rumano (Timp, Greutate, Grăsimea corporală…), cifras con unidad («67.4kg», «35.6%»), vacío «--» o «- -»,
// fecha «dd/mm/yyyy hh:mm». Como en modBascula del Excel: una pesada por día (si hay varias, la más completa).
// Lo leído se guarda en localStorage simona.basOD y solo se vuelve a descargar si cambia el archivo.
// Mezcla con datos_app.json › deporte.bascula (lo del Excel): la misma fecha y hora nunca sale dos veces; si es del mismo
// día manda la más completa (a igualdad, la del Excel); si la de OneDrive es más nueva, sale esa con «⏳».

let basOD = lee("basOD", null);   // {id, mod, ult:{f,h,peso,…,n}, ant:{f,peso}}

// Letras sin tildes ni espacios, en minúsculas (como Esqueleto del Excel): «Grăsimea corporală» -> «grasimeacorporala»
function basEsqueleto(t) {
  return String(t == null ? "" : t).toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^a-z]/g, "");
}
// Columna -> número de campo del Excel (0 fecha, 1 peso, 3 grasa %, 6 masa muscular, 8 masa ósea, 11 agua %, 14 visceral)
const BAS_TIT = {
  0: ["timp", "data", "tiempo", "fecha", "fechayhora", "time", "date", "datetime"],
  1: ["greutate", "greutatea", "peso", "weight"],
  3: ["grasimeacorporala", "grasacorporal", "bodyfat", "bodyfatrate", "porcentajedegrasa"],
  6: ["masamusculara", "masamuscular", "musclemass"],
  8: ["masaosoasa", "masaosea", "bonemass"],
  11: ["apadecorp", "aguacorporal", "bodywater", "water", "agua"],
  14: ["grasimeaviscerala", "grasavisceral", "visceralfat"]
};
const BAS_CAMPOS = { 1: "peso", 3: "grasa", 6: "musculo", 11: "agua", 14: "visceral", 8: "hueso" };
function basCampo(tit) { const e = basEsqueleto(tit); for (const k in BAS_TIT) if (BAS_TIT[k].includes(e)) return +k; return -1; }

// «67.4kg», «35,6%», «--» -> número o null
function basCifra(v) {
  if (v == null) return null;
  if (typeof v === "number") return v >= 0 ? v : null;
  const m = /-?\d+(?:[.,]\d+)?/.exec(String(v));
  if (!m) return null;
  const x = parseFloat(m[0].replace(",", "."));
  return isFinite(x) && x >= 0 ? x : null;
}
// «14/12/2026 07:16», «2026-12-14 07:16» o número de fecha de Excel -> {f:"2026-12-14", h:"07:16"} o null
function basFecha(v) {
  if (v == null || v === "") return null;
  const n = typeof v === "number" ? v : (/^\d+(\.\d+)?$/.test(String(v).trim()) ? +v : null);
  if (n != null) {
    if (n < 30000) return null;
    const d = new Date(Math.round((n - 25569) * 86400000)), hh = d.getUTCHours(), mm = d.getUTCMinutes();
    return { f: d.toISOString().slice(0, 10), h: String(hh).padStart(2, "0") + ":" + String(mm).padStart(2, "0") };
  }
  const p = String(v).trim().replace("T", " ").split(/\s+/);
  const q = p[0].replace(/[-.]/g, "/").split("/");
  let a, m, d;
  if (q[0].length === 4) { a = +q[0]; m = +q[1]; d = +q[2]; } else { d = +q[0]; m = +q[1]; a = +q[2]; if (a > 0 && a < 100) a += 2000; }
  if (!(a >= 2000 && m >= 1 && m <= 12 && d >= 1 && d <= 31)) return null;
  const h = (p[1] || "").split(":");
  return { f: a + "-" + String(m).padStart(2, "0") + "-" + String(d).padStart(2, "0"), h: p[1] ? String(+h[0] || 0).padStart(2, "0") + ":" + String(+h[1] || 0).padStart(2, "0") : "" };
}

// Tabla (filas de celdas) -> {ult, ant}: la última pesada (una por día, la más completa) y la del día anterior con peso
function basDeTabla(filas) {
  let fil = -1, col = {};
  for (let r = 0; r < Math.min(5, filas.length) && fil < 0; r++) {
    const c = {};
    (filas[r] || []).forEach((v, i) => { const k = basCampo(v); if (k >= 0 && c[k] == null) c[k] = i; });
    if (c[0] != null && c[1] != null) { fil = r; col = c; }
  }
  if (fil < 0) {   // sin títulos conocidos: el orden de FitDays (fecha, peso, IMC, grasa…) si hay 20 columnas o más
    if (!filas[1] || filas[1].length < 20 || !basFecha(filas[1][0])) return null;
    fil = 0; [0, 1, 3, 6, 8, 11, 14].forEach(k => { col[k] = k; });
  }
  const porDia = {};
  for (let r = fil + 1; r < filas.length; r++) {
    const fila = filas[r] || [], fh = basFecha(fila[col[0]]);
    if (!fh) continue;
    const p = { f: fh.f, h: fh.h, n: 0 };
    for (const k in BAS_CAMPOS) if (col[k] != null) { const x = basCifra(fila[col[k]]); if (x != null) p[BAS_CAMPOS[k]] = x; }
    if (p.peso == null) continue;
    p.n = fila.filter((x, i) => i !== col[0] && basCifra(x) != null).length;   // cuántas cifras trae (la más completa gana)
    const y = porDia[p.f];
    if (!y || p.n > y.n) porDia[p.f] = p;
  }
  const dias = Object.keys(porDia).sort();
  if (!dias.length) return null;
  const ult = porDia[dias[dias.length - 1]], ant = dias.length > 1 ? porDia[dias[dias.length - 2]] : null;
  return { ult: ult, ant: ant ? { f: ant.f, peso: ant.peso } : null };
}

// ----- Leer un .xlsx sin librerías (zip + XML) -----
async function basUnzip(buf) {
  const dv = new DataView(buf), u8 = new Uint8Array(buf), sal = {};
  let e = -1;
  for (let i = buf.byteLength - 22; i >= Math.max(0, buf.byteLength - 70000); i--) if (dv.getUint32(i, true) === 0x06054b50) { e = i; break; }
  if (e < 0) throw new Error("zip");
  let p = dv.getUint32(e + 16, true);
  const n = dv.getUint16(e + 10, true), dec = new TextDecoder();
  for (let k = 0; k < n; k++) {
    if (dv.getUint32(p, true) !== 0x02014b50) break;
    const met = dv.getUint16(p + 10, true), tam = dv.getUint32(p + 20, true);
    const ln = dv.getUint16(p + 28, true), lx = dv.getUint16(p + 30, true), lc = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
    const nombre = dec.decode(u8.subarray(p + 46, p + 46 + ln));
    p += 46 + ln + lx + lc;
    if (!/^xl\/(sharedStrings\.xml|worksheets\/sheet\d+\.xml)$/.test(nombre)) continue;
    const ini = off + 30 + dv.getUint16(off + 26, true) + dv.getUint16(off + 28, true), datos = u8.slice(ini, ini + tam);
    if (met === 0) sal[nombre] = dec.decode(datos);
    else if (met === 8) sal[nombre] = await new Response(new Blob([datos]).stream().pipeThrough(new DecompressionStream("deflate-raw"))).text();
  }
  return sal;
}
function basColNum(ref) { let n = 0; for (const c of ref.replace(/\d+/g, "")) n = n * 26 + c.charCodeAt(0) - 64; return n - 1; }
async function basXlsx(buf) {
  const z = await basUnzip(buf), dp = new DOMParser();
  const hoja = z["xl/worksheets/sheet1.xml"] || z[Object.keys(z).filter(k => k.includes("worksheets/")).sort()[0]];
  if (!hoja) return [];
  const textos = [];
  if (z["xl/sharedStrings.xml"]) {
    const ss = dp.parseFromString(z["xl/sharedStrings.xml"], "application/xml");
    for (const si of ss.getElementsByTagName("si")) textos.push(Array.from(si.getElementsByTagName("t")).map(x => x.textContent).join(""));
  }
  const doc = dp.parseFromString(hoja, "application/xml"), filas = [];
  for (const row of doc.getElementsByTagName("row")) {
    const f = [];
    let i = 0;
    for (const c of row.getElementsByTagName("c")) {
      const r = c.getAttribute("r"), tipo = c.getAttribute("t"), vEl = c.getElementsByTagName("v")[0];
      if (r) i = basColNum(r);
      let v = vEl ? vEl.textContent : null;
      if (tipo === "s") v = textos[+v];
      else if (tipo === "inlineStr") v = Array.from(c.getElementsByTagName("t")).map(x => x.textContent).join("");
      else if (tipo !== "str" && v != null && v !== "" && isFinite(+v)) v = +v;
      f[i++] = v;
    }
    filas.push(f);
  }
  return filas;
}
function basCsv(txt) {
  txt = txt.replace(/^\uFEFF/, "");
  const pri = txt.split(/\r?\n/)[0] || "", sep = [";", "\t", ","].sort((a, b) => pri.split(b).length - pri.split(a).length)[0];
  const filas = []; let f = [], v = "", q = false;
  for (let i = 0; i < txt.length; i++) {
    const c = txt[i];
    if (q) { if (c === '"') { if (txt[i + 1] === '"') { v += '"'; i++; } else q = false; } else v += c; }
    else if (c === '"') q = true;
    else if (c === sep) { f.push(v); v = ""; }
    else if (c === "\n" || c === "\r") { if (c === "\r" && txt[i + 1] === "\n") i++; f.push(v); filas.push(f); f = []; v = ""; }
    else v += c;
  }
  if (v || f.length) { f.push(v); filas.push(f); }
  return filas;
}

// ----- OneDrive: buscar el archivo más nuevo en App/Bascula y App/Importados -----
async function basLista(sub, tk) {
  const r = await fetch(GRAPH + ruta(ajustes.carpeta + "/" + sub) + ":/children?$select=id,name,lastModifiedDateTime,file&$top=999", { headers: { Authorization: "Bearer " + tk }, cache: "no-store" });
  if (!r.ok) return [];
  return ((await r.json()).value || []).filter(x => x.file && /\.(xlsx|csv)$/i.test(x.name) && (sub === "Bascula" || /fitdays/i.test(x.name)));
}
async function basculaOneDrive() {
  if (DEMO || !cuenta || !navigator.onLine) return;
  try {
    const tk = await token();
    const todos = (await basLista("Bascula", tk)).concat(await basLista("Importados", tk));
    if (!todos.length) return;
    const nuevo = todos.sort((a, b) => String(b.lastModifiedDateTime).localeCompare(String(a.lastModifiedDateTime)))[0];
    if (basOD && basOD.nombre === nuevo.name && basOD.mod === nuevo.lastModifiedDateTime) return;   // ya leído
    const r = await fetch("https://graph.microsoft.com/v1.0/me/drive/items/" + encodeURIComponent(nuevo.id) + "/content", { headers: { Authorization: "Bearer " + tk }, cache: "no-store" });
    if (!r.ok) return;
    const buf = await r.arrayBuffer(), u = new Uint8Array(buf);
    const filas = (u[0] === 0x50 && u[1] === 0x4b) ? await basXlsx(buf) : basCsv(new TextDecoder().decode(buf));   // «PK» = Excel por dentro
    const res = basDeTabla(filas);
    if (!res) return;
    basOD = Object.assign({ nombre: nuevo.name, mod: nuevo.lastModifiedDateTime }, res);
    guarda("basOD", basOD);
  } catch (e) { console.warn("báscula OneDrive", e); }
}

// La pesada a enseñar: la del Excel o la de OneDrive (más nueva, o del mismo día y más completa)
function basculaActual() {
  const ex = depDatos().bascula, od = basOD && basOD.ult;
  const exOk = ex && ex.f && ex.peso != null;
  if (!od) return exOk ? ex : null;
  const nCifras = b => ["peso", "grasa", "musculo", "agua", "visceral", "hueso"].filter(k => b[k] != null).length;
  if (exOk) {
    if (ex.f > od.f) return ex;                                                   // la del Excel es de un día más nuevo
    if (ex.f === od.f && ((ex.h || "") === (od.h || "") || nCifras(od) <= nCifras(ex))) return ex;   // misma pesada o igual de completa
  }
  const b = { f: od.f, h: od.h, od: true, aviso: exOk ? ex.aviso : 10 };
  ["peso", "grasa", "musculo", "agua", "visceral", "hueso"].forEach(k => { if (od[k] != null) b[k] = od[k]; });
  const ant = basOD.ant && basOD.ant.f < od.f ? basOD.ant : (exOk && ex.f < od.f ? { f: ex.f, peso: ex.peso } : (exOk && ex.fAnt && ex.fAnt < od.f ? { f: ex.fAnt, peso: ex.pesoAnt } : null));
  if (ant) { b.pesoAnt = ant.peso; b.fAnt = ant.f; }
  return b;
}
