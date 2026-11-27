// SGAMI – CMMS Andina · Backend en Google Apps Script. Base de datos: pestañas de esta Hoja de cálculo. Evidencias: carpeta de Drive.
const SALT = "andina|", ROLES = { snapshot: null, solCrear: ["Producción"], otCrear: ["Supervisor"], abrir: ["Técnico"], addRep: ["Técnico"], cerrar: ["Técnico"], sync: ["Técnico"] };
const H = p => Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, SALT + p));
const tab = n => SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n);
const hdr = s => s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0];
const now = () => new Date().toISOString();

function doGet() {
  return HtmlService.createHtmlOutputFromFile("index").setTitle("SGAMI – CMMS Andina")
    .addMetaTag("viewport", "width=device-width, initial-scale=1").setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function rows(n) { const v = tab(n).getDataRange().getValues(), h = v.shift(); return v.map((r, i) => { const o = { _r: i + 2 }; h.forEach((k, j) => o[k] = r[j]); return o; }).filter(o => o[h[0]] !== ""); }
function put(n, o) { const s = tab(n); s.appendRow(hdr(s).map(k => o[k] === undefined ? "" : o[k])); }
function set(n, o, f) { const s = tab(n), h = hdr(s); Object.keys(f).forEach(k => s.getRange(o._r, h.indexOf(k) + 1).setValue(f[k])); }
const done = id => id && rows("Sync").some(x => x.id === id);
const mark = id => id && put("Sync", { id, fecha: now() });
const carpeta = () => { const f = DriveApp.getFoldersByName("SGAMI_evidencias"); return f.hasNext() ? f.next() : DriveApp.createFolder("SGAMI_evidencias"); };

// Punto de entrada único llamado desde la página (google.script.run.handle)
function handle(json) { try { return JSON.stringify(route(JSON.parse(json))); } catch (e) { return JSON.stringify({ error: String(e.message || e) }); } }

function route(r) {
  if (r.a === "login") return login(r.p);
  const email = CacheService.getScriptCache().get(r.t);
  if (!email) throw new Error("Sesión expirada. Inicia sesión nuevamente.");
  const u = rows("Usuarios").find(x => x.correo === email), ok = ROLES[r.a];
  if (ok === undefined) throw new Error("Acción desconocida.");
  if (ok && !ok.includes(u.rol)) throw new Error("No autorizado para esta acción.");
  if (r.a === "snapshot") return snapshot(u);
  const L = LockService.getScriptLock(); L.waitLock(20000);
  try { return r.a === "sync" ? sync(u, r.p.items) : M[r.a](u, r.p); } finally { L.releaseLock(); }
}
function login(p) {
  let e = String(p.e || "").trim().toLowerCase(); if (e === "supervisor@andina.cl") e = "supervicior@andina.cl";
  const u = rows("Usuarios").find(x => x.correo === e);
  if (!u || u.hash !== H(String(p.p || ""))) throw new Error("Correo o contraseña incorrectos.");
  const t = Utilities.getUuid(); CacheService.getScriptCache().put(t, e, 21600);
  return { t, u: { n: u.nombre, e: u.correo, r: u.rol, tn: u.tn, tag: u.tag } };
}
// Cada rol recibe solo los datos que le corresponden
function snapshot(u) {
  const assets = rows("Activos").map(a => ({ id: a.id, nom: a.nom, zona: a.zona, crit: a.crit, costo: Number(a.costo) }));
  const stock = {}; rows("Repuestos").forEach(r => stock[r.nombre] = { q: Number(r.stock), p: Number(r.precio) });
  const ots = u.rol === "Producción" ? [] : rows("OTs").map(o => ({ id: o.id, cod: o.cod, a: o.activo, s: o.sintoma, d: o.desc, pr: o.prioridad, st: o.estado, tecs: String(o.tecnicos).split(",").filter(Boolean), det: Number(o.horas) || 0, causa: o.causa, rep: JSON.parse(o.rep || "[]") }));
  const sol = (u.rol === "Supervisor" || u.rol === "Producción") ? rows("Solicitudes").filter(s => u.rol === "Supervisor" || s.origen === u.tag).map(s => ({ id: s.id, a: s.activo, s: s.sintoma, d: s.desc, ok: s.ot || 0, by: s.origen })) : [];
  return { assets, stock, ots, sol, tecs: rows("Usuarios").filter(x => x.rol === "Técnico").map(x => x.tn) };
}
function otDe(u, id) {
  const o = rows("OTs").find(x => x.id === id);
  if (!o) throw new Error("La OT no existe.");
  if (!String(o.tecnicos).split(",").includes(u.tn)) throw new Error("No participas en esta OT.");
  return o;
}
// Sincronización offline: cada operación trae un id; si ya se procesó no se duplica
function sync(u, items) {
  let n = 0; const fail = [];
  items.forEach(i => { try { M[i.a](u, Object.assign({}, i.p, { id: i.id })); n++; } catch (e) { fail.push(i.a + ": " + e.message); } });
  return { n, fail };
}
const M = {
  solCrear(u, p) {
    if (done(p.id)) return { ok: 1 };
    if (!rows("Activos").some(a => a.id === p.a)) throw new Error("Equipo no encontrado.");
    if (String(p.s).startsWith("Otros") && (String(p.s).length < 8 || !String(p.d || "").trim())) throw new Error("Con «Otros» debes indicar el síntoma específico y la descripción detallada.");
    const n = Math.max(0, ...rows("Solicitudes").map(s => +String(s.id).slice(2))) + 1;
    put("Solicitudes", { id: "S-" + n, activo: p.a, sintoma: p.s, desc: p.d || "", origen: u.tag || u.correo, ot: "", fecha: now() }); mark(p.id); return { ok: 1 };
  },
  otCrear(u, p) {
    const tecs = [...new Set(p.tecs || [])], valid = rows("Usuarios").filter(x => x.rol === "Técnico").map(x => x.tn);
    if (tecs.length < 1 || tecs.length > 5) throw new Error("La cuadrilla debe tener entre 1 y 5 técnicos.");
    if (tecs.some(t => !valid.includes(t)) || !["Baja", "Media", "Alta", "Crítica"].includes(p.pr)) throw new Error("Datos inválidos.");
    const s = rows("Solicitudes").find(x => x.id === p.sol); if (!s || s.ot) throw new Error("Solicitud inexistente o ya atendida.");
    const n = Math.max(0, ...rows("OTs").map(o => +String(o.id).slice(3))) + 1, num = String(n).padStart(3, "0"), id = "OT-" + num;
    const cod = s.activo + "-" + num; // código de acceso único de la OT (equipo + número)
    put("OTs", { id, cod, activo: s.activo, sintoma: s.sintoma, desc: s.desc, prioridad: p.pr, estado: "Asignada", tecnicos: tecs.join(","), horas: 0, causa: "", rep: "[]", creada: now() });
    set("Solicitudes", s, { ot: id }); return { id, cod, n: tecs.length };
  },
  abrir(u, p) {
    const o = otDe(u, p.ot);
    if (String(p.cod).trim().toUpperCase() !== String(o.cod).toUpperCase()) throw new Error("Código incorrecto.");
    if (o.estado === "Asignada") set("OTs", o, { estado: "En ejecución" }); return { ok: 1 };
  },
  addRep(u, p) {
    if (done(p.id)) return { ok: 1 };
    const o = otDe(u, p.ot), q = Math.floor(+p.cant), r = rows("Repuestos").find(x => x.nombre === p.rep);
    if (o.estado === "Cerrada") throw new Error("La OT ya está cerrada.");
    if (!r || !(q >= 1)) throw new Error("Repuesto o cantidad inválidos.");
    if (r.stock < q) throw new Error("Stock insuficiente en bodega: quedan " + r.stock + ".");
    set("Repuestos", r, { stock: r.stock - q });
    const a = rows("Activos").find(x => x.id === o.activo); set("Activos", a, { costo: Number(a.costo) + r.precio * q });
    const rep = JSON.parse(o.rep || "[]"); rep.push([p.rep, q]);
    set("OTs", o, { rep: JSON.stringify(rep), estado: o.estado === "Asignada" ? "En ejecución" : o.estado }); mark(p.id); return { ok: 1 };
  },
  cerrar(u, p) {
    if (done(p.id)) return { ok: 1 };
    const o = otDe(u, p.ot); if (o.estado === "Cerrada") return { ok: 1 };
    const f = [];
    if (!String(p.causa || "").trim()) f.push("causa raíz");
    if (p.det === "" || p.det === null || !(+p.det >= 0)) f.push("tiempo de detención");
    if (!p.f1) f.push("foto antes"); if (!p.f2) f.push("foto después"); if (!p.firma) f.push("firma");
    if (f.length) throw new Error("Falta: " + f.join(", ") + ".");
    const g = (d, n) => { const b = Utilities.base64Decode(String(d).split(",")[1]); if (b.length > 1048576) throw new Error("La imagen supera 1 MB."); return carpeta().createFile(Utilities.newBlob(b, String(d).slice(5, String(d).indexOf(";")), o.id + "_" + n)).getUrl(); };
    set("OTs", o, { estado: "Cerrada", horas: +p.det, causa: p.causa, fotoAntes: g(p.f1, "antes"), fotoDespues: g(p.f2, "despues"), firma: g(p.firma, "firma"), cerrada: now() });
    mark(p.id); return { ok: 1 };
  }
};

// Ejecutar UNA vez desde el editor: crea las pestañas (base de datos) y los datos iniciales.
function setup() {
  if (tab("Usuarios") && tab("Usuarios").getLastRow() > 1) throw new Error("Ya está inicializado.");
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const defs = { Usuarios: ["correo", "nombre", "tn", "rol", "tag", "hash"], Activos: ["id", "nom", "zona", "crit", "costo"], Repuestos: ["nombre", "stock", "precio"], Solicitudes: ["id", "activo", "sintoma", "desc", "origen", "ot", "fecha"], OTs: ["id", "cod", "activo", "sintoma", "desc", "prioridad", "estado", "tecnicos", "horas", "causa", "rep", "fotoAntes", "fotoDespues", "firma", "creada", "cerrada"], Sync: ["id", "fecha"] };
  Object.keys(defs).forEach(n => { const s = tab(n) || ss.insertSheet(n); s.getRange(1, 1, 1, defs[n].length).setValues([defs[n]]); s.setFrozenRows(1); });
  const h = H("andina2026"), add = (n, a) => a.forEach(r => tab(n).appendRow(r));
  add("Usuarios", [["gerente@andina.cl", "Gerencia de Planta", "", "Gerencia", "", h], ["supervicior@andina.cl", "Supervisor Mantenimiento", "", "Supervisor", "", h], ["tecnico@andina.cl", "M. Rojas · Técnico Terreno", "M. Rojas", "Técnico", "", h], ["produccion1@andina.cl", "Operador Línea A", "", "Producción", "Línea A - produccion1@andina.cl", h], ["produccion2@andina.cl", "Operador Línea B", "", "Producción", "Línea B - produccion2@andina.cl", h]]);
  ["P. Soto", "L. Vera", "C. Muñoz", "A. Díaz", "R. Paredes", "J. Castro"].forEach((n, i) => add("Usuarios", [["tecnico" + (i + 2) + "@andina.cl", n, n, "Técnico", "", h]]));
  add("Activos", [["EXT-01", "Extrusora 1", "Línea A", "Alta", 18500], ["INY-03", "Inyectora 3", "Línea B", "Alta", 8600], ["COM-02", "Compresor 2", "Sala aire", "Crítica", 34200], ["CIN-05", "Cinta transportadora 5", "Línea B", "Media", 0], ["CAL-01", "Caldera 1", "Sala térmica", "Crítica", 0], ["MON-02", "Montacargas 2", "Bodega", "Baja", 0]]);
  add("Repuestos", [["Rodamiento", 12, 18500], ["Correa", 20, 9200], ["Sello", 30, 4300], ["Filtro", 8, 15800], ["Lubricante", 15, 7600]]);
  const t = now(), ot = (id, a, s, d, p, e, tc, hr, c, rp) => ["OT-" + id, a + "-" + id, a, s, d, p, e, tc, hr, c, rp, "", "", "", t, e === "Cerrada" ? t : ""];
  add("OTs", [ot("098", "EXT-01", "Sobrecalentamiento", "", "Alta", "Cerrada", "P. Soto", 3, "Falla de sensor", '[["Rodamiento",1]]'), ot("099", "COM-02", "Pérdida de presión", "", "Crítica", "Cerrada", "P. Soto,L. Vera", 4, "Falta de lubricación", '[["Filtro",1],["Correa",2]]'), ot("100", "INY-03", "Fuga", "Fuga de aceite en el cilindro.", "Media", "Cerrada", "M. Rojas", 1.5, "Desgaste mecánico", '[["Sello",2]]'), ot("101", "INY-03", "Ruido anormal", "Ruido metálico al cerrar el molde; se intensifica tras 2 h de operación.", "Alta", "Asignada", "M. Rojas,P. Soto", 0, "", "[]"), ot("102", "CIN-05", "Vibración", "Vibra al arrancar con carga completa.", "Media", "Asignada", "L. Vera,C. Muñoz,A. Díaz", 0, "", "[]")]);
  add("Solicitudes", [["S-1", "CAL-01", "Fuga", "Gotea vapor en la válvula lateral.", "Línea A - produccion1@andina.cl", "", t]]);
}
