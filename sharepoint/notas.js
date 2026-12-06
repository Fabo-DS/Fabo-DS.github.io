// Notas del proyecto, dentro de Gestión documental (botón "Notas" de la barra del explorador).
//
// Dónde se guardan: lista de SharePoint "NotasProyecto" en el MISMO sitio del proyecto abierto
// (el de su biblioteca, hoy /sites/Tovaku), igual que ComentariosPDF e HistorialDocumental: son
// datos que necesita la gente de cada proyecto. Cada nota lleva el código del proyecto en la columna
// Proyecto, así cada proyecto ve sólo las suyas. Las notas NO son para datos de dinero (CLAUDE.md:
// presupuestos, costos y precios van en /sites/Administracion); el editor lo recuerda.
//
// Columnas (texto): Title (título), Contenido (texto largo), Proyecto (código), Autor (correo),
// AutorNombre, Fecha (ISO de creación), Modificado (ISO), ModificadoPor (correo).
// Preparadas para "grabar reunión" (todavía sin uso en la pantalla, se crean desde ya para no tener
// que cambiar la lista después): Tipo ("Nota" | "Reunión"), Transcripcion (texto largo),
// AudioUrl (enlace al audio guardado en la biblioteca del proyecto), DuracionSeg.
//
// Parte pura (se prueba con `node --test sharepoint/tests/notas.test.mjs`):
//   TIPOS, validarNota, permisosNota, ordenarNotas, filtrarNotas, resumen.
// Parte SharePoint: NotesStore (lee/escribe la lista) y MockNotes (datos simulados de ?demo=1).

import { SpList, normEmail } from "./roles.js";

export const LISTA_NOTAS = "NotasProyecto";
export const TIPOS = { NOTA: "Nota", REUNION: "Reunión" };
export const COLS = ["Contenido", "Proyecto", "Autor", "AutorNombre", "Fecha", "Modificado", "ModificadoPor",
  "Tipo", "Transcripcion", "AudioUrl", "DuracionSeg"];
export const MULTILINEA = ["Contenido", "Transcripcion"];
export const MAX_TITULO = 255;

// Normaliza y valida lo que viene del formulario. Lanza Error con un texto para el usuario.
export function validarNota(data) {
  const titulo = String(data?.titulo ?? "").replace(/\s+/g, " ").trim();
  const contenido = String(data?.contenido ?? "").replace(/\r\n/g, "\n").replace(/\s+$/, "");
  if (!titulo && !contenido.trim()) throw new Error("La nota está vacía: escribe un título o algo de contenido.");
  // Sin título se usa la primera línea del contenido (como en las notas del celular).
  const t = titulo || contenido.trim().split("\n")[0].trim();
  return { titulo: t.slice(0, MAX_TITULO), contenido };
}

// Qué puede hacer el usuario con las notas del proyecto. perm = permissions(user, proyecto) de roles.js.
// Visita sólo lee. Ingeniero crea y edita/borra las suyas. Jefe de proyecto y administrador, todas.
export function permisosNota(perm, correo, nota = null) {
  const leer = !!perm?.read;
  const crear = !!perm?.upload;
  const jefe = perm?.delete === "direct";
  const propia = !!nota && !!correo && normEmail(nota.autor) === normEmail(correo);
  const editar = !!nota && crear && (propia || jefe);
  return { leer, crear, editar, borrar: editar };
}

// La más reciente (por modificación) primero.
export function ordenarNotas(notas) {
  const t = (n) => new Date(n.modificado || n.fecha || 0).getTime() || 0;
  return [...(notas || [])].sort((a, b) => t(b) - t(a));
}

const norm = (s) => String(s || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
// Busca en título, contenido, transcripción y autor (sin tildes ni mayúsculas).
export function filtrarNotas(notas, texto) {
  const q = norm(texto).trim();
  if (!q) return notas || [];
  const ws = q.split(/\s+/);
  return (notas || []).filter((n) => {
    const h = norm([n.titulo, n.contenido, n.transcripcion, n.autorNombre, n.autor].join(" "));
    return ws.every((w) => h.includes(w));
  });
}

// Primeras palabras del contenido para la lista.
export function resumen(contenido, max = 140) {
  const s = String(contenido || "").replace(/\s+/g, " ").trim();
  return s.length > max ? s.slice(0, max - 1).replace(/\s+\S*$/, "") + "…" : s;
}

export const deItem = (it) => {
  const f = it.fields || {};
  return {
    id: it.id, titulo: f.Title || "", contenido: f.Contenido || "", proyecto: f.Proyecto || "",
    autor: normEmail(f.Autor), autorNombre: f.AutorNombre || f.Autor || "",
    fecha: f.Fecha || it.createdDateTime || "", modificado: f.Modificado || f.Fecha || it.lastModifiedDateTime || "",
    modificadoPor: normEmail(f.ModificadoPor), tipo: f.Tipo || TIPOS.NOTA,
    transcripcion: f.Transcripcion || "", audioUrl: f.AudioUrl || "", duracionSeg: Number(f.DuracionSeg) || 0,
  };
};

const sameCode = (a, b) => String(a || "").toLowerCase() === String(b || "").toLowerCase();

export class NotesStore {
  // graph(url, opts) llama a Microsoft Graph y devuelve el JSON. siteId = id del sitio del proyecto.
  constructor(graph, siteId) {
    this.list = new SpList(graph, null, null, LISTA_NOTAS, COLS, MULTILINEA);
    this.list.siteId = siteId; // el sitio ya lo conoce el explorador (state.lib.site.id)
  }
  get status() { return this.list.status; }

  async notas(proyecto) {
    const todas = await this.list.items(deItem);
    return ordenarNotas(todas.filter((n) => sameCode(n.proyecto, proyecto)));
  }

  // Crea la lista la primera vez que alguien guarda una nota (necesita permiso de edición en el sitio).
  async asegurarLista() {
    if (await this.list.list()) return;
    try { await this.list.create(); }
    catch (e) {
      const err = new Error(`No existe la lista "${LISTA_NOTAS}" en el sitio del proyecto y tu usuario no pudo crearla (${e.message}). Pídele al propietario del sitio que guarde la primera nota.`);
      err.cause = e; throw err;
    }
  }

  async crear({ titulo, contenido, proyecto, autor, autorNombre }) {
    await this.asegurarLista();
    const ahora = new Date().toISOString();
    const r = await this.list.add({ Title: titulo, Contenido: contenido, Proyecto: proyecto, Autor: normEmail(autor),
      AutorNombre: autorNombre || "", Fecha: ahora, Modificado: ahora, ModificadoPor: normEmail(autor), Tipo: TIPOS.NOTA });
    return deItem(r);
  }

  async guardar(id, { titulo, contenido }, por) {
    const ahora = new Date().toISOString();
    await this.list.patch(id, { Title: titulo, Contenido: contenido, Modificado: ahora, ModificadoPor: normEmail(por) });
    return { titulo, contenido, modificado: ahora, modificadoPor: normEmail(por) };
  }

  async borrar(id) { await this.list.remove(id); }
}

// Modo demo: notas de ejemplo en memoria (se pierden al recargar).
export class MockNotes {
  constructor(ahora = new Date()) {
    const h = (d) => new Date(ahora.getTime() - d * 3600000).toISOString();
    this.status = "ok"; this.seq = 3;
    this.lista = [
      { id: "n1", titulo: "Visita a terreno: sala de bombas", proyecto: "PRY01", autor: "ana.perez@absolute.example", autorNombre: "Ana Pérez",
        contenido: "Revisar el anclaje de la bomba B-02.\nFalta la placa de identificación en el tablero TDF-1.\nPedir al contratista los protocolos de prueba hidrostática.",
        fecha: h(30), modificado: h(5), tipo: TIPOS.NOTA, transcripcion: "", audioUrl: "", duracionSeg: 0 },
      { id: "n2", titulo: "Acuerdos reunión de coordinación", proyecto: "PRY01", autor: "jorge.diaz@absolute.example", autorNombre: "Jorge Díaz",
        contenido: "1. El cliente aprueba la revisión B de los planos eléctricos.\n2. Próxima reunión el lunes a las 10:00.\n3. Enviar el listado de documentos pendientes.",
        fecha: h(50), modificado: h(50), tipo: TIPOS.NOTA, transcripcion: "", audioUrl: "", duracionSeg: 0 },
      { id: "n3", titulo: "Pendientes subestación", proyecto: "PRY02", autor: "carlos.ruiz@absolute.example", autorNombre: "Carlos Ruiz",
        contenido: "Confirmar fecha de energización.", fecha: h(80), modificado: h(80), tipo: TIPOS.NOTA, transcripcion: "", audioUrl: "", duracionSeg: 0 },
    ];
  }
  async notas(proyecto) { return ordenarNotas(this.lista.filter((n) => sameCode(n.proyecto, proyecto)).map((n) => ({ ...n }))); }
  async crear({ titulo, contenido, proyecto, autor, autorNombre }) {
    const ahora = new Date().toISOString();
    const n = { id: `n${++this.seq}`, titulo, contenido, proyecto, autor: normEmail(autor), autorNombre, fecha: ahora, modificado: ahora,
      modificadoPor: normEmail(autor), tipo: TIPOS.NOTA, transcripcion: "", audioUrl: "", duracionSeg: 0 };
    this.lista.push(n);
    return { ...n };
  }
  async guardar(id, { titulo, contenido }, por) {
    const n = this.lista.find((x) => x.id === id);
    const cambios = { titulo, contenido, modificado: new Date().toISOString(), modificadoPor: normEmail(por) };
    if (n) Object.assign(n, cambios);
    return cambios;
  }
  async borrar(id) { this.lista = this.lista.filter((n) => n.id !== id); }
}
