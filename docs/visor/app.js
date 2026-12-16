"use strict";
const $ = s => document.querySelector(s);
const TELEFONO_MAX = 700;           // ancho (px) bajo el cual se usa la vista iPhone (resumen)
let datos = null, actual = null;
const ICONO = {resumen: "▦", leyes: "≋", rec: "↗", filt: "▥"};
function menu(abrir) {
  document.body.classList.toggle("abierto", abrir); $("#menu").setAttribute("aria-expanded", abrir);
  if (abrir) { const b = document.querySelector('#tabs button[aria-selected="true"]'); if (b) b.scrollIntoView({block: "center"}); }
}
$("#menu").onclick = () => menu(!document.body.classList.contains("abierto"));
$("#velo").onclick = () => menu(false);
document.addEventListener("keydown", e => { if (e.key === "Escape") menu(false); });
function ir(delta) {
  const vis = tabsVisibles(), i = vis.findIndex(t => t.id === actual), j = i + delta;
  if (i < 0 || j < 0 || j >= vis.length) return;
  actual = vis[j].id; pestanas(); dibujar(); window.scrollTo(0, 0);
}

const esTelefono = () => window.innerWidth < TELEFONO_MAX;
const tabsVisibles = () => datos.tabs.filter(t => !esTelefono() || t.telefono);

function svgSeguro(txt) {
  const doc = new DOMParser().parseFromString(txt, "image/svg+xml");
  if (doc.querySelector("parsererror")) return null;
  doc.querySelectorAll("script,foreignObject").forEach(n => n.remove());
  doc.querySelectorAll("*").forEach(n => [...n.attributes].forEach(a => { if (/^on/i.test(a.name)) n.removeAttribute(a.name); }));
  return doc.documentElement;
}

function tabla(t) {
  const caja = document.createElement("div"); caja.className = "tab";
  const tb = document.createElement("table");
  const th = tb.createTHead().insertRow();
  t.cab.forEach(c => { const e = document.createElement("th"); e.textContent = c; th.appendChild(e); });
  const cuerpo = tb.createTBody();
  t.filas.forEach((f, i) => {
    const tr = cuerpo.insertRow();
    if (t.colores[i]) { tr.className = "c"; tr.style.setProperty("--cc", t.colores[i]); }
    f.forEach((v, j) => {
      const td = tr.insertCell(); td.textContent = v;
      if (j > 0 && v && isNaN(parseFloat(v.replace(",", ".").replace(/[%\s]/g, ""))) ) td.className = "txt";
    });
  });
  caja.appendChild(tb); return caja;
}

// iPhone: la tabla de indicadores se ve como tarjetas (sin desplazarse hacia el lado)
function tarjetas(t) {
  const caja = document.createElement("div"); caja.className = "cards";
  t.filas.forEach(f => {
    const c = document.createElement("div"); c.className = "card";
    const n = document.createElement("div"); n.className = "n"; n.textContent = f[0]; c.appendChild(n);
    const g = document.createElement("div"); g.className = "g";
    for (let j = 1; j < t.cab.length - 1; j++) if (f[j]) {
      const d = document.createElement("div"); d.innerHTML = "<small></small><b></b>";
      d.firstChild.textContent = t.cab[j]; d.lastChild.textContent = f[j]; g.appendChild(d);
    }
    if (g.children.length) c.appendChild(g);
    const nota = f[t.cab.length - 1]; if (nota) { const p = document.createElement("div"); p.className = "nota"; p.textContent = nota; c.appendChild(p); }
    caja.appendChild(c);
  });
  return caja;
}

function dibujar() {
  const v = $("#vista"); v.replaceChildren();
  if (!datos) return;
  const vis = tabsVisibles();
  if (!vis.some(t => t.id === actual)) actual = vis[0] && vis[0].id;
  const t = vis.find(x => x.id === actual); if (!t) return;
  const tel = esTelefono();
  const txt = tel ? (t.fig_tel || t.fig) : t.fig;
  if (txt) {
    const nodo = svgSeguro(txt);
    if (nodo) {
      const f = document.createElement("div"); f.className = "fig" + (tel ? "" : " ancho");
      nodo.removeAttribute("width"); nodo.removeAttribute("height");
      f.appendChild(document.importNode(nodo, true)); v.appendChild(f);
    }
  }
  t.tablas.forEach((tb, i) => {
    if (t.tablas.length > 1) { const h = document.createElement("h3"); h.textContent = i === 0 ? "Resumen" : "Detalle"; v.appendChild(h); }
    v.appendChild(tel && t.id === "resumen" && i === 0 && tb.cab.length >= 3 ? tarjetas(tb) : tabla(tb));
  });
  if (!tel) {   // anterior / siguiente al pie (iPad)
    const vis2 = tabsVisibles(), k = vis2.findIndex(x => x.id === actual), p = document.createElement("div"); p.className = "pie";
    [[-1], [1]].forEach(([d]) => { const b = document.createElement("button"), o = vis2[k + d];
      if (o) { b.textContent = d < 0 ? "‹ " + o.titulo : o.titulo + " ›"; b.onclick = () => ir(d); } else b.style.visibility = "hidden"; p.appendChild(b); });
    v.appendChild(p);
  }
  if (!txt && !t.tablas.length) v.innerHTML = '<p class="aviso">Sin contenido en esta pestaña.</p>';
}

function pestanas() {
  const nav = $("#tabs"); nav.replaceChildren();
  if (!datos) return;
  const h = document.createElement("h4"); h.textContent = esTelefono() ? "Resumen (iPhone)" : "Pestañas"; nav.appendChild(h);
  const ac = tabsVisibles().find(t => t.id === actual); const sec = $("#sec"); sec.replaceChildren(document.createTextNode(ac ? ac.titulo : ""));
  if (datos.mes) { const m = document.createElement("small"); m.textContent = datos.mes; sec.appendChild(m); }
  tabsVisibles().forEach(t => {
    const b = document.createElement("button"); b.dataset.id = t.id;
    b.textContent = t.titulo;
    b.setAttribute("role", "tab"); b.setAttribute("aria-selected", t.id === actual);
    b.onclick = () => { actual = t.id; menu(false); pestanas(); dibujar(); window.scrollTo(0, 0); };
    nav.appendChild(b);
  });
}

function cargar(d, guardar) {
  if (!d || d.formato !== 1 || !Array.isArray(d.tabs)) throw new Error("El archivo no es un archivo del visor PSD.");
  datos = d; actual = (tabsVisibles()[0] || {}).id;
  $("#mes").textContent = d.mes || "Visor";
  $("#gen").textContent = "Generado " + (d.generado || "") + (d.programa && /^\d/.test(d.programa) ? " · v" + d.programa : "");
  pestanas(); dibujar();
  if (guardar) bd("put", d);
}

// último archivo en IndexedDB (solo en este dispositivo)
function bd(op, val) {
  return new Promise(res => {
    try {
      const rq = indexedDB.open("psd-visor", 1);
      rq.onupgradeneeded = () => rq.result.createObjectStore("k");
      rq.onerror = () => res(null);
      rq.onsuccess = () => {
        const s = rq.result.transaction("k", op === "put" ? "readwrite" : "readonly").objectStore("k");
        const r = op === "put" ? s.put(val, "ultimo") : s.get("ultimo");
        r.onsuccess = () => res(r.result); r.onerror = () => res(null);
      };
    } catch (e) { res(null); }
  });
}

$("#arch").addEventListener("change", async e => {
  const f = e.target.files[0]; if (!f) return;
  try { cargar(JSON.parse(await f.text()), true); } catch (err) { alert("No se pudo abrir: " + err.message); }
  e.target.value = "";
});
// deslizar con el dedo hacia los lados cambia de pestaña (solo en zonas sin desplazamiento propio: no sobre gráficos ni tablas)
let tx = null, ty = null;
document.addEventListener("touchstart", e => {
  tx = e.target.closest(".tab,.fig") ? null : e.touches[0].clientX; ty = e.touches[0].clientY; }, {passive: true});
document.addEventListener("touchend", e => {
  if (tx === null) return;
  const dx = e.changedTouches[0].clientX - tx, dy = e.changedTouches[0].clientY - ty; tx = null;
  if (Math.abs(dx) > 70 && Math.abs(dx) > 2 * Math.abs(dy)) ir(dx < 0 ? 1 : -1); }, {passive: true});
let ancho = window.innerWidth;
window.addEventListener("resize", () => { if (Math.abs(window.innerWidth - ancho) > 40) { ancho = window.innerWidth; pestanas(); dibujar(); } });
bd("get").then(d => { if (d) { try { cargar(d, false); } catch (e) { /* archivo guardado inválido */ } } });
if ("serviceWorker" in navigator && location.protocol.startsWith("http")) navigator.serviceWorker.register("sw.js").catch(() => {});
