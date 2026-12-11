// Datos simulados para /cotizaciones/?demo=1 (y para las pruebas). Fechas relativas a hoy,
// para que el resumen siempre muestre alertas. Personas y montos son ficticios.
import { ESTADOS, plantillaVacia, nuevaDesdePlantilla, sumarDias, hoyISO, uid, TEXTOS_BASE, asignarNumero, centroDesdeCot } from "./datos.js?v=14";

// Logo de ejemplo (monograma) en SVG; los logos reales se suben desde la ficha del cliente.
const logo = (txt, color) => "data:image/svg+xml;base64," + btoa(`<svg xmlns="http://www.w3.org/2000/svg" width="240" height="120" viewBox="0 0 240 120"><rect width="240" height="120" rx="14" fill="${color}"/><text x="120" y="76" font-family="Arial" font-size="46" font-weight="700" fill="#fff" text-anchor="middle">${txt}</text></svg>`);

export function datosDemo(hoy = hoyISO()) {
  const d = (n) => sumarDias(hoy, n);
  const equipo = [
    { id: "e1", nombre: "Jorge Díaz", correo: "jorge.diaz@absolute.example", clientes: [], telefono: "+56 9 1111 1111" },
    { id: "e2", nombre: "Ana Pérez", correo: "ana.perez@absolute.example", clientes: ["c1"], telefono: "+56 9 2222 2222" },
    { id: "e3", nombre: "Carlos Ruiz", correo: "carlos.ruiz@absolute.example", clientes: ["c2"], telefono: "" },
  ];
  const clientes = [
    { id: "c1", nombre: "Pucobre", iniciales: "PU", rut: "96.561.560-1", giro: "Minería", direccion: "Av. Copayapu 2601", ciudad: "Copiapó", web: "", logo: logo("PU", "#8a8170"), notas: "",
      contactos: [{ nombre: "Andrés Rojas", cargo: "Jefe de Mantención Eléctrica", telefono: "+56 9 3333 3333", correo: "arojas@cliente.example", principal: true },
        { nombre: "María Soto", cargo: "Abastecimiento", telefono: "", correo: "msoto@cliente.example" }] },
    { id: "c2", nombre: "Tovaku", iniciales: "TO", rut: "", giro: "Ingeniería", direccion: "", ciudad: "Santiago", web: "", logo: logo("TO", "#0f4c81"), notas: "",
      contactos: [{ nombre: "Paula Rivas", cargo: "Gerente de Proyectos", telefono: "+56 9 4444 4444", correo: "privas@cliente.example", principal: true }] },
    { id: "c3", nombre: "Oxiquim", iniciales: "OX", rut: "", giro: "Química", direccion: "", ciudad: "Quintero", web: "", logo: "", notas: "",
      contactos: [{ nombre: "Luis Fuentes", cargo: "Superintendente de Planta", telefono: "", correo: "lfuentes@cliente.example", principal: true }] },
  ];
  const base = { ...plantillaVacia(), id: "p1", nombre: "Oferta técnico-económica (automatización)", descripcion: "Formato estándar de Absolute: introducción, antecedentes, alcances, responsabilidades, exclusiones, detalle y vista general de pago." };
  base.items = [
    { id: uid("i"), descripcion: "Ingeniería y revisión documental", detalle: "", categoria: "Servicios", unidad: "HH", cantidad: 80, precio: 1.3, opcional: false },
    { id: uid("i"), descripcion: "Programación de PLC y pantallas HMI", detalle: "", categoria: "Servicios", unidad: "gl", cantidad: 1, precio: 155, opcional: false },
    { id: uid("i"), descripcion: "Suministro de tablero RIO", detalle: "Incluye hardware, diagramas y pruebas FAT", categoria: "Equipos", unidad: "un", cantidad: 1, precio: 434.03, opcional: false },
    { id: uid("i"), descripcion: "Puesta en marcha en terreno", detalle: "", categoria: "Servicios", unidad: "gl", cantidad: 1, precio: 120, opcional: true },
  ];
  base.hitos = [
    { id: uid("h"), nombre: "Revisión de ingeniería", inicio: 1, duracion: 3, pago: 20, obligatorio: true },
    { id: uid("h"), nombre: "Suministro y fabricación", inicio: 2, duracion: 6, pago: 40, obligatorio: true },
    { id: uid("h"), nombre: "Programación y pruebas CAT", inicio: 6, duracion: 4, pago: 20, obligatorio: false },
    { id: uid("h"), nombre: "Pruebas SAT y entrega", inicio: 10, duracion: 2, pago: 20, obligatorio: true },
  ];
  const mant = { ...plantillaVacia(), id: "p2", nombre: "Servicio de mantención (HH)", descripcion: "Horas hombre de mantención eléctrica e instrumentación.", moneda: "CLP", validezDias: 15 };
  mant.items = [{ id: uid("i"), descripcion: "Técnico eléctrico", detalle: "", categoria: "Servicios", unidad: "HH", cantidad: 40, precio: 28000, opcional: false }];
  mant.hitos = [];

  const resp = { email: equipo[1].correo, name: equipo[1].nombre };
  // n: correlativo del año de emisión; tipos: letras V, P, M, E (el N° queda como 6126VP).
  const cot = (n, tipos, extra, pl = base) => {
    const c = nuevaDesdePlantilla(pl, { responsable: extra.resp || resp, hoy: extra.fechaEmision || hoy });
    delete extra.resp;
    return asignarNumero({ ...c, id: `q${n}`, creado: (extra.fechaEmision || hoy) + "T12:00:00Z", ...extra, correlativo: n, tipos });
  };
  const pu = clientes[0], to = clientes[1], ox = clientes[2];
  const conCliente = (c) => ({ clienteId: c.id, clienteNombre: c.nombre, contacto: { ...c.contactos[0] } });
  const cotizaciones = [
    cot(61, "PM", { ...conCliente(pu), titulo: "Integración de filtros línea B", estado: ESTADOS.NEGOCIACION, fechaEmision: d(-35), fechaEnvio: d(-35), validezDias: 40, fechaSeguimiento: d(0),
      aprobador: equipo[0].correo, aprobadorNombre: equipo[0].nombre,
      secciones: [...base.secciones.map((s) => ({ ...s, incluida: true, texto: s.titulo === "Antecedentes" ? "El cliente incorporará nuevos filtros que deben integrarse al sistema de control existente de la planta." : s.texto })),
        { id: "s-demo-tabla", titulo: "Equipos considerados", tipo: "tabla", texto: "La oferta considera los siguientes equipos para {proyecto}:", obligatoria: false, incluida: true,
          tabla: { numerar: true, columnas: ["Equipo", "Marca / modelo", "Cantidad"], filas: [["PLC", "Siemens S7-1500", "1"], ["Pantalla HMI", "Siemens TP1200", "1"], ["Módulo de E/S remotas", "ET 200SP", "2"]] } }] }),
    cot(62, "P", { ...conCliente(to), titulo: "Migración de PLC planta de bombeo", estado: ESTADOS.ENVIADA, privada: true, fechaEmision: d(-12), fechaEnvio: d(-12), resp: { email: equipo[0].correo, name: equipo[0].nombre } }),
    cot(63, "VM", { ...conCliente(ox), titulo: "Instrumentación línea de ácido", estado: ESTADOS.ENVIADA, fechaEmision: d(-27), fechaEnvio: d(-27), validezDias: 30, fechaSeguimiento: d(3), resp: { email: equipo[0].correo, name: equipo[0].nombre } }),
    cot(64, "M", { ...conCliente(pu), titulo: "Mantención CCM sala eléctrica", estado: ESTADOS.BORRADOR, fechaEmision: d(-18), creado: d(-18) + "T12:00:00Z", moneda: "CLP",
      items: mant.items.map((i) => ({ ...i, incluido: true })), hitos: [] }, mant),
    cot(65, "P", { ...conCliente(to), titulo: "Ampliación sistema SCADA", estado: ESTADOS.GANADA, fechaEmision: d(-60), fechaEnvio: d(-60), fechaCierre: d(-20), resp: { email: equipo[0].correo, name: equipo[0].nombre } }),
    cot(66, "E", { ...conCliente(ox), titulo: "Estudio de coordinación de protecciones", estado: ESTADOS.PERDIDA, fechaEmision: d(-75), fechaEnvio: d(-74), fechaCierre: d(-40), motivoCierre: "Precio", resp: { email: equipo[0].correo, name: equipo[0].nombre } }),
    cot(67, "VP", { ...conCliente(pu), titulo: "Reemplazo de variadores bombas", estado: ESTADOS.GANADA, fechaEmision: d(-45), fechaEnvio: d(-44), fechaCierre: d(-10), resp: { email: equipo[2].correo, name: equipo[2].nombre } }),
    cot(68, "E", { ...conCliente(to), titulo: "Levantamiento de lazos de control", estado: ESTADOS.BORRADOR, fechaEmision: d(-1), resp: { email: equipo[2].correo, name: equipo[2].nombre },
      alertas: [{ id: "a1", fecha: d(2), nota: "Confirmar precios de tableros con proveedor", hecha: false }] }),
  ];
  // La oferta ganada 65 ya tiene su centro de costo.
  const ganada = cotizaciones.find((c) => c.id === "q65");
  const cc = { ...centroDesdeCot(ganada, { hoy: sumarDias(hoy, -20) }), id: "cc1", oc: "OC 4500123987" };
  ganada.centroCosto = { id: cc.id, codigo: cc.codigo };
  // Proyectos ya registrados en Control documental (para vincular una oferta ganada a su carpeta).
  const carpeta = (n) => `https://demo.sharepoint.com/sites/Tovaku/Documentos%20compartidos/${encodeURIComponent(n)}`;
  const proyectos = [
    { id: "pr1", origen: "lista", codigo: "PU-6801", nombre: "PU-6801 · Planta de chancado", url: carpeta("PU-6801"), cliente: "Pucobre", iniciales: "PU" },
    { id: "pr2", origen: "lista", codigo: "TO-6712", nombre: "TO-6712 · Sala eléctrica", url: carpeta("TO-6712"), cliente: "Tovaku", iniciales: "TO" },
    { id: "pr3", origen: "lista", codigo: "OX-6650", nombre: "OX-6650 · Control de calderas", url: carpeta("OX-6650"), cliente: "Oxiquim", iniciales: "OX" },
  ];
  return { equipo, clientes, plantillas: [base, mant], cotizaciones, centros: [cc], proyectos };
}

export { TEXTOS_BASE };
