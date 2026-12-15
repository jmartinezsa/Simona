"use strict";
// Tarta del cumpleaños de Simona (1 de junio). Solo se carga ese día (app.js → pintaCumple).
// Las velas se apagan tocándolas o soplando al micrófono. El micrófono solo se pide si ella
// pulsa «Soplar», nunca solo. Lo único que guarda es «simona.tarta» (qué velas están apagadas este año).

(function () {
  const VELAS = 5;
  const anio = new Date().getFullYear();
  let est = lee("tarta", {});
  if (est.anio !== anio || !Array.isArray(est.off)) est = { anio: anio, off: [] };
  let micro = null;   // {stream, ctx, fin} mientras escucha

  function apagadas() { return est.off.length >= VELAS; }
  function apaga(i) {
    if (est.off.includes(i)) return;
    est.off.push(i); guarda("tarta", est);
    if (apagadas()) { para(); exito(); }
    repinta();
  }
  function repinta() { const h = document.getElementById("cumple"); if (h) window.pintaTarta(h); }

  function para() {
    if (!micro) return;
    micro.fin = true;
    try { micro.stream.getTracks().forEach(x => x.stop()); } catch (e) { /* nada */ }
    try { micro.ctx.close(); } catch (e) { /* nada */ }
    micro = null;
  }

  // Soplar: ruido fuerte y seguido. Mientras dura, se apaga una vela cada 0,3 s. Escucha como mucho 30 s.
  async function soplar() {
    if (micro) return;
    let stream;
    try { stream = await navigator.mediaDevices.getUserMedia({ audio: true }); }
    catch (e) { toast(t("sinMicro")); return; }
    const ctx = new (window.AudioContext || window.webkitAudioContext)();
    const an = ctx.createAnalyser(); an.fftSize = 1024;
    ctx.createMediaStreamSource(stream).connect(an);
    const buf = new Float32Array(an.fftSize);
    micro = { stream: stream, ctx: ctx, fin: false };
    const m = micro, inicio = Date.now();
    let fuerteDesde = 0, ultima = 0;
    repinta();
    (function escucha() {
      if (m.fin) return;
      if (Date.now() - inicio > 30000) { para(); repinta(); return; }
      an.getFloatTimeDomainData(buf);
      let s = 0; for (let i = 0; i < buf.length; i++) s += buf[i] * buf[i];
      const rms = Math.sqrt(s / buf.length), ahora = Date.now();
      if (rms > 0.12) {
        if (!fuerteDesde) fuerteDesde = ahora;
        if (ahora - fuerteDesde > 150 && ahora - ultima > 300) {
          const i = [...Array(VELAS).keys()].find(k => !est.off.includes(k));
          if (i !== undefined) { ultima = ahora; apaga(i); }
        }
      } else fuerteDesde = 0;
      requestAnimationFrame(escucha);
    })();
  }

  window.pintaTarta = function (h) {
    const nombre = (datos && datos.nombre) || "Simona";
    let velas = "";
    for (let i = 0; i < VELAS; i++) {
      const off = est.off.includes(i);
      velas += '<button class="vela' + (off ? " off" : "") + '" data-vela="' + i + '" aria-label="' + (i + 1) + '"><span class="llama"></span><span class="humo"></span></button>';
    }
    h.innerHTML = '<div class="tarjeta cumple"><div class="cumple-tit">' + esc(t("cumpleTit", { n: nombre })) + "</div>" +
      '<div class="tarta"><div class="velas">' + velas + '</div><div class="piso p1"></div><div class="piso p2"></div><div class="plato"></div></div>' +
      (apagadas() ? '<div class="cumple-txt fin">' + t("cumpleFin") + "</div>"
        : '<div class="cumple-txt">' + t("cumpleTxt") + "</div>" +
          (navigator.mediaDevices && navigator.mediaDevices.getUserMedia && !micro ? '<button class="b-soplar" id="bSoplar">' + t("soplar") + "</button>" : "") +
          (micro ? '<div class="cumple-txt escucha">🎤 …</div>' : "")) + "</div>";
    h.querySelectorAll("[data-vela]").forEach(b => b.onclick = () => apaga(+b.dataset.vela));
    const bs = h.querySelector("#bSoplar"); if (bs) bs.onclick = soplar;
  };

  window.paraTarta = para;
  // Si sale de Inicio o cierra la app, se deja de escuchar.
  document.addEventListener("visibilitychange", () => { if (document.visibilityState !== "visible") { para(); repinta(); } });
})();
