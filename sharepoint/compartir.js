// Compartir un documento con un cliente: copia en un sitio aparte, sólo lectura, con vencimiento.
//
// Cómo queda protegido:
//   - Se comparte una COPIA en el sitio de /config/compartidos.js; el original y su sitio no se abren a nadie.
//   - El enlace es de «personas específicas» (scope "users"): Microsoft pide iniciar sesión, o un código enviado
//     a ese correo. Reenviado a otra persona no abre. Nunca se crean enlaces anónimos ni de toda la organización.
//   - El vencimiento lo aplica SharePoint (expirationDateTime del enlace), no la plataforma. Máximo 21 días.
//   - Después de crear el enlace se leen los permisos reales de la copia. Si algo no es exactamente lo pedido
//     (sólo ver, personas específicas, con vencimiento), se borra la copia y no se entrega ningún enlace.
//   - El enlace no se guarda: cuando hace falta copiarlo otra vez se le pide a SharePoint.
//
// Parte pura (node --test sharepoint/tests/compartir.test.mjs): validarCorreos, fechaVence, revisarPermisos,
// motivoBloqueo, compartidoVigente, textoCorreo. Parte SharePoint: Compartidos. Demo: MockCompartidos.
import { SpList, normEmail, sharedRolesConfig, adminSiteConfig } from "./roles.js";
import { folderRules } from "./iso.js";

export const MAX_DIAS = 21; // tope pedido por Fabian: 3 semanas
export const MAX_CORREOS = 10;
export const LISTA_COMPARTIDOS = "DocumentosCompartidos";
export const COLS = ["Proyecto", "BibliotecaId", "ElementoId", "CopiaBibliotecaId", "CopiaCarpetaId", "CopiaId", "Correos",
  "Vence", "CompartidoPor", "CompartidoNombre", "Estado", "FechaTermino", "TerminadoPor"];
export const MULTILINEA = ["Correos"];
export const ESTADO = { PREPARANDO: "Preparando", ACTIVO: "Activo", RETIRADO: "Retirado", VENCIDO: "Vencido", FALLIDO: "Fallido" };

const DIA = 86400000;
const HOLGURA = 5 * 60000; // diferencia de reloj entre el equipo y SharePoint

export function compartidosConfig(w = typeof window !== "undefined" ? window : {}) {
  const c = w.ABSOLUTE_COMPARTIDOS || {};
  const dias = (c.dias || [3, 7, 14, 21]).filter((d) => Number.isInteger(d) && d >= 1 && d <= MAX_DIAS);
  return { hostname: c.hostname || "abscontrolcl.sharepoint.com", sitio: c.sitio || "/sites/DocumentosClientes",
    lista: c.lista || LISTA_COMPARTIDOS, dias: dias.length ? dias : [7],
    diasPorDefecto: dias.includes(c.diasPorDefecto) ? c.diasPorDefecto : dias[0] || 7 };
}

// "a@x.cl; b@y.cl" → ["a@x.cl", "b@y.cl"]. Lanza un error que se puede mostrar si algo no es un correo.
export function validarCorreos(texto) {
  const lista = [...new Set(String(texto || "").split(/[\s;,]+/).map(normEmail).filter(Boolean))];
  if (!lista.length) throw new Error("Escribe el correo del cliente.");
  const malo = lista.find((c) => !/^[a-z0-9._%+'-]+@[a-z0-9-]+(\.[a-z0-9-]+)+$/.test(c));
  if (malo) throw new Error(`"${malo}" no es un correo válido.`);
  if (lista.length > MAX_CORREOS) throw new Error(`Máximo ${MAX_CORREOS} personas por documento.`);
  return lista;
}

// Fecha de vencimiento en el formato de Graph (sin milisegundos). Rechaza más de 21 días.
export function fechaVence(dias, ahora = new Date()) {
  const d = Number(dias);
  if (!Number.isInteger(d) || d < 1 || d > MAX_DIAS) throw new Error(`El plazo debe ser de 1 a ${MAX_DIAS} días.`);
  return new Date(ahora.getTime() + d * DIA).toISOString().replace(/\.\d+Z$/, "Z");
}

// Revisa los permisos reales de la copia. Devuelve "" si son exactamente los pedidos, o qué está mal.
export function revisarPermisos(permisos, { vence, correos = [] }) {
  const enlaces = (permisos || []).filter((p) => p.link);
  const abierto = enlaces.find((p) => p.link.scope !== "users");
  if (abierto) return `hay un enlace de tipo "${abierto.link.scope || "desconocido"}"`;
  if (enlaces.length !== 1) return enlaces.length ? "hay más de un enlace" : "SharePoint no devolvió el enlace";
  const [p] = enlaces;
  if (p.link.type !== "view" || !p.roles?.length || p.roles.some((r) => r !== "read")) return "el enlace permite más que ver";
  const t = Date.parse(p.expirationDateTime || "");
  // Sin vencimiento, SharePoint puede devolver el año 1: también es "no vence".
  if (!Number.isFinite(t) || t < Date.parse("2000-01-01")) return "el enlace quedó sin fecha de vencimiento";
  if (t > Date.parse(vence) + HOLGURA) return "el enlace vence después de lo pedido";
  // Un permiso directo a la persona no vence: tampoco se acepta.
  const personas = (x) => [x.grantedToV2, x.grantedTo].flatMap((g) => [g?.user?.email, g?.siteUser?.email]).map(normEmail).filter(Boolean);
  if (permisos.some((x) => !x.link && !x.inheritedFrom && personas(x).some((c) => correos.includes(c)))) return "el cliente quedó con un permiso directo, sin vencimiento";
  return "";
}

// Por qué este documento no se puede compartir ("" = se puede). ruta = carpeta relativa al proyecto.
export function motivoBloqueo(it, ruta, isoCfg) {
  if (!it || it.isFolder) return "Sólo se comparten documentos, no carpetas.";
  if (it.queued) return "El documento todavía no se sube a SharePoint.";
  if (folderRules(isoCfg, ruta).acceso === "restringida") return "Está en una carpeta restringida del proyecto (gestión interna). No se comparte con clientes.";
  if (/^(obsoleto|anulado|rechazado)$/i.test(String(it.status || "").trim())) return `Está "${it.status}". No se comparte con clientes.`;
  return "";
}

export const compartidoVigente = (r, ahora = new Date()) => r.estado === ESTADO.ACTIVO && Date.parse(r.vence) > ahora.getTime();

export function textoCorreo({ nombre, vence, enlace }, fecha) {
  return { asunto: `Documento compartido: ${nombre}`,
    cuerpo: `Hola,\n\nTe compartimos el documento "${nombre}". Puedes verlo y descargarlo hasta el ${fecha(vence)}.\n\n${enlace}\n\n`
      + "El enlace es personal: sólo abre con este correo. Al entrar, Microsoft te pedirá iniciar sesión o un código que llegará a este mismo correo.\n\nSaludos," };
}

const deItem = (it) => {
  const f = it.fields || {};
  return { id: it.id, nombre: f.Title || "", proyecto: f.Proyecto || "", driveId: f.BibliotecaId || "", itemId: f.ElementoId || "",
    copiaDrive: f.CopiaBibliotecaId || "", copiaCarpeta: f.CopiaCarpetaId || "", copiaId: f.CopiaId || "",
    correos: String(f.Correos || "").split(/[;\s]+/).filter(Boolean), vence: f.Vence || "", por: f.CompartidoPor || "", porNombre: f.CompartidoNombre || f.CompartidoPor || "",
    estado: f.Estado || "", termino: f.FechaTermino || "", terminadoPor: f.TerminadoPor || "", creado: it.createdDateTime || "" };
};
const json = (method, body) => ({ method, headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) });
const codificarEnlace = (url) => "u!" + btoa(url).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");

export class Compartidos {
  // lib: GraphLibrary (api, fresco, blobFresco, uploadTo, replaceIn).
  // purgar(copiaId): borra las versiones anteriores de una copia (API REST de SharePoint); opcional.
  constructor(lib, { cfg = compartidosConfig(), purgar = null } = {}) {
    const roles = sharedRolesConfig();
    this.lib = lib; this.cfg = cfg; this.purgar = purgar;
    this.lista = new SpList((u, o) => lib.api(u, o), roles.hostname, roles.sitio, cfg.lista, COLS, MULTILINEA);
    this.drive = null;
  }

  // Biblioteca de las copias. Nunca un sitio de la plataforma, aunque la configuración se cambie por error.
  async biblioteca() {
    if (this.drive) return this.drive;
    const admin = adminSiteConfig(), igual = (a) => String(a || "").toLowerCase() === this.cfg.sitio.toLowerCase();
    if (igual(admin.sitio) || igual(admin.sitioAnterior)) throw new Error("El sitio de documentos para clientes no puede ser Tovaku ni Administración (/config/compartidos.js).");
    try {
      const s = await this.lib.fresco(`/sites/${this.cfg.hostname}:${this.cfg.sitio}?$select=id`);
      this.drive = (await this.lib.fresco(`/sites/${s.id}/drive?$select=id`)).id;
    } catch (e) {
      if (e.status === 404 || e.status === 403) throw new Error(`No se pudo entrar al sitio ${this.cfg.sitio}. Un administrador debe crearlo en SharePoint y darte acceso como miembro.`);
      throw e;
    }
    return this.drive;
  }

  async filas() { return (await this.lista.items(deItem)).sort((a, b) => String(b.creado).localeCompare(String(a.creado))); }

  async _permisos(drive, id) { return (await this.lib.fresco(`/drives/${drive}/items/${id}/permissions`)).value || []; }

  // Borra una copia. Sólo toca la biblioteca de las copias: nunca un documento de un proyecto.
  async _borrarCopia(r) {
    const drive = await this.biblioteca();
    if (r.copiaDrive !== drive || !r.copiaCarpeta) throw new Error("La copia registrada no está en el sitio de documentos para clientes; no se borró nada.");
    // Primero los enlaces: si alguien restaura la copia desde la papelera, vuelve sin acceso.
    if (r.copiaId) {
      let permisos = [];
      try { permisos = await this._permisos(drive, r.copiaId); } catch (e) { if (e.status !== 404) throw e; }
      for (const p of permisos.filter((x) => x.link)) {
        try { await this.lib.api(`/drives/${drive}/items/${r.copiaId}/permissions/${encodeURIComponent(p.id)}`, { method: "DELETE" }); }
        catch (e) { if (e.status !== 404) throw e; }
      }
    }
    try { await this.lib.api(`/drives/${drive}/items/${r.copiaCarpeta}`, { method: "DELETE" }); }
    catch (e) { if (e.status !== 404) throw e; }
  }

  // Baja el original y lo deja en la copia. subir(blob) recibe el contenido. Repite si cambió mientras se copiaba.
  async _copiar(driveId, itemId, subir) {
    let r, meta = await this.lib.fresco(`/drives/${driveId}/items/${itemId}?$select=id,name,file,lastModifiedDateTime`);
    for (let k = 0; k < 3; k++) {
      r = await subir(await this.lib.blobFresco(driveId, itemId), meta);
      const ahora = await this.lib.fresco(`/drives/${driveId}/items/${itemId}?$select=id,name,file,lastModifiedDateTime`);
      if (ahora.lastModifiedDateTime === meta.lastModifiedDateTime) return r;
      meta = ahora;
    }
    return r;
  }

  // doc = { driveId, itemId, nombre, proyecto }. Devuelve { fila, enlace }.
  async compartir(doc, correosTexto, dias, usuario) {
    const correos = validarCorreos(correosTexto);
    const drive = await this.biblioteca();
    if (drive === doc.driveId) throw new Error("Este documento ya está en el sitio para clientes.");
    if (!(await this.lista.list())) throw new Error(`Falta la lista "${this.cfg.lista}". Un administrador puede crearla en Gestión de usuarios › Sitio de administración.`);
    const azar = [...crypto.getRandomValues(new Uint8Array(8))].map((b) => b.toString(16).padStart(2, "0")).join("");
    const carpeta = await this.lib.createFolderIn(drive, null, `${doc.proyecto || "DOC"}-${azar}`);
    const r = { nombre: doc.nombre, proyecto: doc.proyecto || "", driveId: doc.driveId, itemId: doc.itemId, copiaDrive: drive,
      copiaCarpeta: carpeta.id, copiaId: "", correos, por: usuario.email, porNombre: usuario.name || usuario.email, estado: ESTADO.PREPARANDO };
    try {
      await this._copiar(doc.driveId, doc.itemId, async (blob, meta) => {
        if (r.copiaId) return this.lib.replaceIn(drive, r.copiaId, blob);
        const c = await this.lib.uploadTo(drive, carpeta.id, new File([blob], meta.name || doc.nombre, { type: meta.file?.mimeType || blob.type }));
        r.copiaId = c.id;
        return c;
      });
      r.vence = fechaVence(dias);
      // Primero el registro: si el navegador se cierra a medio camino, queda constancia y se puede retirar.
      const alta = await this.lista.add({ Title: r.nombre, Proyecto: r.proyecto, BibliotecaId: r.driveId, ElementoId: r.itemId,
        CopiaBibliotecaId: drive, CopiaCarpetaId: r.copiaCarpeta, CopiaId: r.copiaId, Correos: correos.join("; "), Vence: r.vence,
        CompartidoPor: r.por, CompartidoNombre: r.porNombre, Estado: ESTADO.PREPARANDO });
      r.id = alta.id; r.creado = new Date().toISOString();
      // El enlace nace sin personas: hasta el paso siguiente no le abre a nadie de fuera.
      const nuevo = await this.lib.api(`/drives/${drive}/items/${r.copiaId}/createLink`, json("POST", { type: "view", scope: "users", expirationDateTime: r.vence }));
      this._exigir([nuevo], r);
      await this.lib.api(`/shares/${codificarEnlace(nuevo.link.webUrl)}/permission/grant`, json("POST", { recipients: correos.map((email) => ({ email })), roles: ["read"] }));
      const enlace = await this._enlaceSeguro(r);
      await this.lista.patch(r.id, { Estado: ESTADO.ACTIVO });
      r.estado = ESTADO.ACTIVO;
      return { fila: r, enlace };
    } catch (e) {
      let limpio = true;
      try { await this._borrarCopia(r); } catch { limpio = false; }
      if (r.id) await this.lista.patch(r.id, { Estado: limpio ? ESTADO.FALLIDO : ESTADO.ACTIVO }).catch(() => {});
      const err = new Error(limpio ? e.message : `${e.message}. Además no se pudo borrar la copia: revisa «Compartidos» y usa «Dejar de compartir».`);
      err.status = e.status;
      throw err;
    }
  }

  _exigir(permisos, r) {
    const mal = revisarPermisos(permisos, r);
    if (mal) throw new Error(`SharePoint no aplicó la protección pedida (${mal}). No se compartió nada`);
  }

  // Enlace de una copia, sólo si sus permisos siguen siendo los correctos.
  async _enlaceSeguro(r) {
    const permisos = await this._permisos(r.copiaDrive, r.copiaId);
    this._exigir(permisos, r);
    return permisos.find((p) => p.link).link.webUrl;
  }
  async enlace(r) {
    if (!compartidoVigente(r) || r.copiaDrive !== (await this.biblioteca())) throw new Error("Este documento ya no está compartido.");
    return this._enlaceSeguro(r);
  }

  // Corta el acceso ahora: borra el enlace y la copia, y lo deja anotado.
  async retirar(r, usuario, estado = ESTADO.RETIRADO) {
    await this._borrarCopia(r);
    const cambios = { Estado: estado, FechaTermino: new Date().toISOString(), TerminadoPor: estado === ESTADO.VENCIDO ? "" : usuario.email };
    await this.lista.patch(r.id, cambios);
    return { ...r, estado, termino: cambios.FechaTermino, terminadoPor: cambios.TerminadoPor };
  }

  // Borra las copias vencidas (el enlace ya lo cortó SharePoint). Devuelve cuántas.
  async limpiarVencidos(filas, usuario) {
    let n = 0;
    for (const r of filas) {
      if (![ESTADO.ACTIVO, ESTADO.PREPARANDO].includes(r.estado) || !(Date.parse(r.vence) <= Date.now())) continue;
      try { await this.retirar(r, usuario, ESTADO.VENCIDO); n++; } catch (e) { console.warn("No se pudo borrar una copia vencida", e); }
    }
    return n;
  }

  // Pone al día la copia si el original cambió. Devuelve true si la actualizó.
  async actualizar(r) {
    if (!compartidoVigente(r) || r.copiaDrive !== (await this.biblioteca())) return false;
    const sel = "?$select=id,lastModifiedDateTime";
    const [orig, copia] = await Promise.all([this.lib.fresco(`/drives/${r.driveId}/items/${r.itemId}${sel}`), this.lib.fresco(`/drives/${r.copiaDrive}/items/${r.copiaId}${sel}`)]);
    if (Date.parse(orig.lastModifiedDateTime) <= Date.parse(copia.lastModifiedDateTime)) return false;
    await this._copiar(r.driveId, r.itemId, (blob) => this.lib.replaceIn(r.copiaDrive, r.copiaId, blob));
    // El cliente sólo debe ver la última: se borran las versiones anteriores de la copia.
    if (this.purgar) await this.purgar(r.copiaDrive, r.copiaId);
    return true;
  }
}

// Demo (?demo=1): lo mismo en memoria, sin SharePoint.
export class MockCompartidos {
  constructor() { this.cfg = compartidosConfig(); this.datos = []; this.lista = { status: "ok", name: this.cfg.lista }; }
  async filas() { return this.datos.map((r) => ({ ...r })); }
  async compartir(doc, correosTexto, dias, usuario) {
    const correos = validarCorreos(correosTexto), vence = fechaVence(dias);
    await new Promise((r) => setTimeout(r, 300));
    const fila = { ...doc, id: "c" + (this.datos.length + 1), correos, vence, por: usuario.email, porNombre: usuario.name, estado: ESTADO.ACTIVO, termino: "", terminadoPor: "", creado: new Date().toISOString() };
    this.datos.unshift(fila);
    return { fila: { ...fila }, enlace: await this.enlace(fila) };
  }
  async enlace(r) { return `https://ejemplo.invalid/documento-demo-${r.id}`; }
  async retirar(r, usuario) {
    const f = this.datos.find((x) => x.id === r.id);
    Object.assign(f, { estado: ESTADO.RETIRADO, termino: new Date().toISOString(), terminadoPor: usuario.email });
    return { ...f };
  }
  async limpiarVencidos() { return 0; }
  async actualizar() { return false; }
}
