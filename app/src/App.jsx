import { useEffect, useState } from "react";
import {
  borrarDatosSinConexion,
  espacioUsado,
  formatoBytes,
  pedirAlmacenamientoPersistente,
  quitarDocumento,
  sinConexion,
  useActualizacion,
  useDocumentosGuardados,
  useEnLinea,
  useInstalacion,
} from "./pwa.js";
import {
  useAccount,
  useIsAuthenticated,
  useMsal,
} from "@azure/msal-react";
import { InteractionStatus } from "@azure/msal-browser";
import { isConfigured, loginRequest } from "./auth/config.js";
import { getMyProfile } from "./graph.js";
import { APLICACIONES, ICONOS_APP } from "./aplicaciones.js";

const VISTAS = ["inicio", "sin-conexion", "cuenta"];

function vistaDeUrl() {
  const v = new URLSearchParams(window.location.search).get("vista");
  return VISTAS.includes(v) ? v : "inicio";
}

/** Vista actual guardada en ?vista= para que funcione el botón Atrás del celular. */
function useVista() {
  const [vista, setVista] = useState(vistaDeUrl);
  useEffect(() => {
    const alVolver = () => setVista(vistaDeUrl());
    window.addEventListener("popstate", alVolver);
    return () => window.removeEventListener("popstate", alVolver);
  }, []);
  const ir = (v) => {
    if (v === vista) return;
    const url = new URL(window.location.href);
    if (v === "inicio") url.searchParams.delete("vista");
    else url.searchParams.set("vista", v);
    url.searchParams.delete("origen");
    window.history.pushState({}, "", url);
    setVista(v);
    window.scrollTo(0, 0);
  };
  return [vista, ir];
}

export default function App() {
  const [vista, ir] = useVista();
  const enLinea = useEnLinea();
  const autenticado = useIsAuthenticated();
  const { inProgress } = useMsal();

  // Sin sesión no se muestra nada del portal (ni pestañas, ni aplicaciones, ni la vista Cuenta):
  // sólo el inicio de sesión. Mientras MSAL revisa la sesión guardada, la página queda en blanco.
  if (!autenticado) {
    const revisando = inProgress === InteractionStatus.Startup || inProgress === InteractionStatus.HandleRedirect;
    return (
      <div className="layout">
        <Encabezado ir={ir} />
        <main className="contenido">
          {!isConfigured && <AvisoConfiguracion />}
          {!revisando && <Bienvenida />}
        </main>
        <footer className="pie">Absolute Control · Portal de aplicaciones</footer>
      </div>
    );
  }

  return (
    <div className="layout">
      <Encabezado ir={ir} />
      {!enLinea && (
        <div className="banda sin-red" role="status">
          Sin conexión. Puedes abrir los documentos guardados en este dispositivo.
        </div>
      )}
      <AvisoActualizacion />
      <Navegacion vista={vista} ir={ir} />
      <main className="contenido">
        {vista === "inicio" && (
          <>
            {!isConfigured && <AvisoConfiguracion />}
            <Inicio />
          </>
        )}
        {vista === "sin-conexion" && <DocumentosSinConexion />}
        {vista === "cuenta" && <Cuenta />}
      </main>
      <footer className="pie">Absolute Control · Portal de aplicaciones</footer>
    </div>
  );
}

const PESTANAS = [
  { id: "inicio", texto: "Inicio", icono: "M3 10.5 12 3l9 7.5V21h-6v-6H9v6H3z" },
  {
    id: "documentos",
    texto: "Documentos",
    href: "/sharepoint/explorador.html",
    icono: "M3 6h7l2 2h9v12H3z",
  },
  {
    id: "sin-conexion",
    texto: "Sin conexión",
    icono: "M12 3v12m0 0-4-4m4 4 4-4M5 19h14",
  },
  {
    id: "cuenta",
    texto: "Cuenta",
    icono: "M12 12a4 4 0 1 0 0-8 4 4 0 0 0 0 8zm-8 9a8 8 0 0 1 16 0",
  },
];

/** Pestañas: barra inferior en el celular, pestañas bajo el encabezado en escritorio. */
function Navegacion({ vista, ir }) {
  return (
    <nav className="navegacion" aria-label="Secciones">
      {PESTANAS.map((p) => {
        const contenido = (
          <>
            <svg viewBox="0 0 24 24" aria-hidden="true">
              <path d={p.icono} />
            </svg>
            <span>{p.texto}</span>
          </>
        );
        return p.href ? (
          <a key={p.id} href={p.href} className="pestana">
            {contenido}
          </a>
        ) : (
          <button
            key={p.id}
            type="button"
            className="pestana"
            aria-current={vista === p.id ? "page" : undefined}
            onClick={() => ir(p.id)}
          >
            {contenido}
          </button>
        );
      })}
    </nav>
  );
}

function AvisoActualizacion() {
  const { disponible, aplicar } = useActualizacion();
  if (!disponible) return null;
  return (
    <div className="banda actualizacion" role="status">
      Hay una versión nueva de la plataforma.
      <button className="boton" onClick={aplicar}>
        Actualizar
      </button>
    </div>
  );
}

// Dentro de la app (Android/iOS en /app-nativa/, Windows en /app-windows/) ya está instalada.
const EN_APP_NATIVA = !!window.AbsoluteNativo?.enApp;
const ANDROID = /Android/i.test(navigator.userAgent);
const WINDOWS = !ANDROID && /Windows/i.test(navigator.userAgent);
const CELULAR = ANDROID || /iP(hone|ad|od)/.test(navigator.userAgent) || (navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1);

function TarjetaInstalar({ compacta = false }) {
  const { modo, instalar } = useInstalacion();
  if (EN_APP_NATIVA) {
    return compacta ? null : (
      <section className="tarjeta instalar">
        <h2>App instalada</h2>
        <p className="nota">Estás usando la app Absolute. Las novedades de la plataforma llegan solas.</p>
      </section>
    );
  }
  if (modo === "instalada") {
    return compacta ? null : (
      <section className="tarjeta instalar">
        <h2>App instalada</h2>
        <p className="nota">Estás usando la plataforma como app en este dispositivo.</p>
      </section>
    );
  }
  if (compacta && modo === "no-disponible") return null;
  return (
    <section className="tarjeta instalar">
      <img src="/plataforma/icons/icon-192.png" alt="" width="48" height="48" />
      <div>
        <h2>{CELULAR ? "Instala la app en tu celular" : "Instala la app en tu computador"}</h2>
        {modo === "boton" && (
          <>
            <p className="nota">
              Ábrela desde la pantalla de inicio, a pantalla completa, y consulta los documentos
              recientes aunque no tengas señal.
            </p>
            <button className="boton" onClick={instalar}>
              Instalar app
            </button>
          </>
        )}
        {modo === "ios" && (
          <p className="nota">
            En iPhone o iPad: abre esta página en Safari, toca <strong>Compartir</strong> y luego{" "}
            <strong>Agregar a inicio</strong>.
          </p>
        )}
        {modo === "no-disponible" && !WINDOWS && (
          <p className="nota">
            Abre esta página en el celular con Chrome o Edge (Android) o Safari (iPhone) y elige{" "}
            <strong>Instalar app</strong> o <strong>Agregar a inicio</strong> en el menú del
            navegador.
          </p>
        )}
        {!compacta && ANDROID && (
          <p className="nota">
            También puedes bajar la <a href="/descargar-app/">app Absolute para Android</a>, que
            además abre PDF desde WhatsApp, Gmail o Archivos.
          </p>
        )}
        {!compacta && WINDOWS && (
          <p className="nota">
            {modo === "boton" ? "O baja" : "Baja"} la{" "}
            <a href="/descargar-app/">app Absolute para Windows</a>: se abre en su propia ventana y
            abre los PDF del computador con "Abrir con".
          </p>
        )}
      </div>
    </section>
  );
}

function DocumentosSinConexion() {
  const { cargando, lista, obra, pendientes, recargar } = useDocumentosGuardados();
  const enLinea = useEnLinea();
  const quitar = async (clave) => {
    await quitarDocumento(clave);
    recargar();
  };
  const quitarDeObra = async (d) => {
    const m = await sinConexion();
    await m.quitar(d.driveId, d.itemId);
    recargar();
  };
  const abrirGuardado = async (d) => {
    const m = await sinConexion();
    const blob = await m.abrirGuardado(d.driveId, d.itemId);
    if (!blob) return;
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new File([blob], d.nombre, { type: blob.type }));
    a.download = d.nombre;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 60000);
  };
  // Agrupa lo guardado para obra por carpeta.
  const grupos = obra.reduce((g, d) => {
    (g[d.ruta || "Sin carpeta"] ||= []).push(d);
    return g;
  }, {});
  const fila = (d, alQuitar, abrir) => (
    <li key={d.clave} className="tarjeta documento">
      {abrir ? (
        <a href={abrir}>
          <IconoTipo d={d} />
          <DatosDoc d={d} />
        </a>
      ) : (
        <button type="button" className="abrir" onClick={() => abrirGuardado(d)}>
          <IconoTipo d={d} />
          <DatosDoc d={d} />
        </button>
      )}
      <button className="boton secundario quitar" onClick={alQuitar} aria-label={`Quitar ${d.nombre} del dispositivo`}>
        Quitar
      </button>
    </li>
  );
  return (
    <>
      <h1 className="titulo-vista">Documentos sin conexión</h1>
      {pendientes > 0 && (
        <p className="aviso">
          <Icono d={ICONOS.reloj} /> {pendientes} comentario{pendientes === 1 ? "" : "s"} hecho{pendientes === 1 ? "" : "s"} sin conexión{" "}
          {enLinea ? "se están enviando a SharePoint." : "se enviarán solos al volver la señal."}
        </p>
      )}
      {cargando && <p className="nota">Buscando documentos guardados…</p>}

      <h2 className="seccion">Guardados para obra</h2>
      <p className="nota">
        Lo que marcaste como «Disponible sin conexión» en la Biblioteca. Se actualiza solo cuando hay señal.
      </p>
      {!cargando && obra.length === 0 && (
        <section className="tarjeta vacio">
          <h2>Aún no guardaste nada para obra</h2>
          <p className="nota">
            En la Biblioteca, activa «Disponible sin conexión» en un archivo o «Guardar carpeta» en una
            carpeta completa. Quedará marcado como «En el equipo».
          </p>
          <a className="boton" href="/sharepoint/explorador.html">
            Ir a la Biblioteca
          </a>
        </section>
      )}
      {Object.entries(grupos).map(([ruta, docs]) => (
        <section key={ruta} className="grupo-obra">
          <h3 className="ruta">
            <Icono d={ICONOS.carpeta} /> {ruta}
          </h3>
          <ul className="lista-documentos">{docs.map((d) => fila(d, () => quitarDeObra(d), d.url))}</ul>
        </section>
      ))}

      {lista.length > 0 && (
        <>
          <h2 className="seccion">Abiertos recientemente</h2>
          <p className="nota">
            Los últimos documentos que abriste en el visor quedan en el equipo (hasta 30).
          </p>
          <ul className="lista-documentos">{lista.map((d) => fila(d, () => quitar(d.clave), d.url))}</ul>
        </>
      )}
      <p className="nota">Todo lo guardado se borra del equipo al cerrar sesión.</p>
    </>
  );
}

/** Icono de línea monocromático (hereda el color del texto), mismo trazo que /compartido/iconos.js. */
const ICONOS = {
  reloj: "M12 3a9 9 0 1 0 0 18 9 9 0 0 0 0-18zm0 4v5l3.2 2",
  carpeta: "M3 7.5A1.5 1.5 0 0 1 4.5 6h4.3l2 2h8.7A1.5 1.5 0 0 1 21 9.5v8a1.5 1.5 0 0 1-1.5 1.5h-15A1.5 1.5 0 0 1 3 17.5z",
};
function Icono({ d }) {
  return (
    <svg className="icono" viewBox="0 0 24 24" aria-hidden="true">
      <path d={d} />
    </svg>
  );
}

function IconoTipo({ d }) {
  const ext = (d.nombre.match(/\.([^.]+)$/)?.[1] || "doc").slice(0, 4).toUpperCase();
  return (
    <span className={`tipo ${ext === "PDF" ? "" : "otro"}`} aria-hidden="true">
      {ext}
    </span>
  );
}

function DatosDoc({ d }) {
  return (
    <span className="datos">
      <strong>{d.nombre}</strong>
      <small>
        {[
          formatoBytes(d.bytes),
          d.guardado && `guardado ${new Date(d.guardado).toLocaleString("es")}`,
        ]
          .filter(Boolean)
          .join(" · ")}
      </small>
    </span>
  );
}

function Cuenta() {
  const { instance, accounts } = useMsal();
  const autenticado = useIsAuthenticated();
  const account = instance.getActiveAccount() || accounts[0];
  const [espacio, setEspacio] = useState(null);
  const [borrado, setBorrado] = useState(false);

  useEffect(() => {
    espacioUsado().then(setEspacio);
  }, [borrado]);

  const borrar = async () => {
    await borrarDatosSinConexion();
    setBorrado(true);
  };

  return (
    <>
      <h1 className="titulo-vista">Cuenta y app</h1>
      {autenticado && <TarjetaPerfil />}
      <TarjetaInstalar />
      <TarjetaTema />
      <section className="tarjeta">
        <h2>Datos en este dispositivo</h2>
        {espacio && (
          <p className="nota">
            Espacio usado por la plataforma: {formatoBytes(espacio.usado) || "0 B"}
          </p>
        )}
        <button className="boton secundario" onClick={borrar} disabled={borrado}>
          {borrado ? "Documentos borrados" : "Borrar documentos guardados"}
        </button>
      </section>
      <section className="tarjeta">
        <h2>Sesión</h2>
        {autenticado ? (
          <>
            <p className="nota">{account?.username}</p>
            <button className="boton secundario" onClick={() => window.AbsoluteAuth.logout()}>
              Cerrar sesión
            </button>
          </>
        ) : (
          <BotonLogin />
        )}
      </section>
    </>
  );
}

function iniciales(nombre = "") {
  const p = nombre.replace(/\(.*?\)/g, "").trim().split(/\s+/).filter(Boolean);
  return ((p[0]?.[0] || "") + (p.length > 1 ? p[p.length - 1][0] : "")).toUpperCase() || "?";
}

function Encabezado({ ir }) {
  const { instance, accounts, inProgress } = useMsal();
  const account = useAccount(instance.getActiveAccount() || accounts[0] || {});
  const autenticado = useIsAuthenticated();
  const ocupado = inProgress !== InteractionStatus.None;

  return (
    <header className="encabezado">
      <div className="marca">
        <LogoMarca />
        <span>
          <strong>Absolute</strong>
          <small>Portal de aplicaciones</small>
        </span>
      </div>
      <div className="sesion">
        {autenticado ? (
          <>
            <button
              type="button"
              className="perfil-boton"
              title={account?.username}
              aria-label={`Cuenta de ${account?.name || account?.username}`}
              onClick={() => ir("cuenta")}
            >
              <span className="avatar" aria-hidden="true">
                {iniciales(account?.name || account?.username)}
              </span>
              <span className="usuario">{account?.name || account?.username}</span>
            </button>
            <button
              className="boton texto cerrar-sesion"
              disabled={ocupado}
              onClick={() => window.AbsoluteAuth.logout()}
            >
              Cerrar sesión
            </button>
          </>
        ) : (
          <BotonLogin compacto />
        )}
      </div>
    </header>
  );
}

const OPCIONES_TEMA = [
  { valor: "light", texto: "Claro" },
  { valor: "dark", texto: "Oscuro" },
  { valor: "sistema", texto: "Automático" },
];

// Tema claro/oscuro con /config/tema.js: la elección vale para todos los módulos
// (explorador, visor, control documental) en este dispositivo.
function TarjetaTema() {
  const tema = typeof window !== "undefined" ? window.AbsoluteTema : null;
  const [elegido, setElegido] = useState(() => tema?.elegido?.() || "sistema");
  useEffect(() => (tema ? tema.alCambiar(() => setElegido(tema.elegido())) : undefined), [tema]);
  if (!tema) return null;
  return (
    <section className="tarjeta">
      <h2>Apariencia</h2>
      <p className="nota">Se aplica en toda la plataforma en este dispositivo. Automático sigue el modo claro u oscuro del equipo.</p>
      <div className="opciones-tema" role="radiogroup" aria-label="Tema">
        {OPCIONES_TEMA.map((o) => (
          <button
            key={o.valor}
            type="button"
            role="radio"
            aria-checked={elegido === o.valor}
            className="opcion-tema"
            onClick={() => tema.fijar(o.valor)}
          >
            {o.texto}
          </button>
        ))}
      </div>
    </section>
  );
}

function BotonLogin({ compacto = false }) {
  const { instance, inProgress } = useMsal();
  const ocupado = inProgress !== InteractionStatus.None;
  return (
    <button
      className={compacto ? "boton" : "boton grande"}
      disabled={!isConfigured || ocupado}
      onClick={() => instance.loginRedirect(loginRequest)}
    >
      <MicrosoftLogo />
      {ocupado ? "Conectando…" : compacto ? "Iniciar sesión" : "Iniciar sesión con Microsoft 365"}
    </button>
  );
}

function Bienvenida() {
  return (
    <section className="bienvenida">
      <LogoMarca grande />
      <p className="sobretitulo">Absolute Control</p>
      <h1>Portal de aplicaciones</h1>
      <p>Inicia sesión con tu cuenta corporativa de Microsoft 365 para acceder a las aplicaciones de la empresa.</p>
      <BotonLogin />
      <p className="nota">Solo cuentas de la organización. Tu contraseña la valida Microsoft, no este sitio.</p>
    </section>
  );
}

function saludo(hora = new Date().getHours()) {
  if (hora >= 6 && hora < 12) return "Buenos días";
  if (hora >= 12 && hora < 20) return "Buenas tardes";
  return "Buenas noches";
}

// Qué aplicaciones puede abrir quien entra: rol en la plataforma (lista UsuariosPlataforma), acceso a
// Cotizaciones (lista CotizacionesEquipo) y a Finanzas (lista ConfigFinanzas).
//   centros   Centros de costo: sólo jefes de proyecto y administradores (pedido de Fabian, 2026-12-03).
//   clientes  Carteras de clientes y de proveedores: jefes de proyecto y administradores (pedido de Fabian, 2026-12-06).
// La consulta tarda unos segundos: al abrir se muestra de inmediato lo último que se supo en este equipo para esa
// cuenta y se corrige cuando responde SharePoint. La primera vez (nada guardado) se ve Gestión documental con
// espacios de carga. Si no se puede leer (sin señal, sesión caducada) queda lo guardado; si nunca se supo, sólo
// Gestión documental. Cada aplicación vuelve a revisar al abrirse.
const CLAVE_ACCESO = "portal.acceso";
//   mantenciones  todos: la app muestra sólo los contratos que SharePoint deja leer a cada uno.
//   externo   quien entra y no está en Gestión de usuarios (cliente invitado): ve sólo las apps con "clientes: true".
const SIN_ACCESO = { admin: false, centros: false, clientes: false, proveedores: false, cotizaciones: false, finanzas: false, mantenciones: true, externo: false };

function accesoGuardado(correo) {
  try {
    const g = JSON.parse(localStorage.getItem(CLAVE_ACCESO) || "null");
    return g && g.correo === correo ? { ...SIN_ACCESO, ...g.acceso } : null;
  } catch {
    return null;
  }
}

// Falla pasajera (red, límite de Graph, servidor): no dice nada sobre los permisos de la persona.
const esPasajero = (e) => e instanceof TypeError || e?.status === 429 || e?.status >= 500;

// Devuelve null mientras no se sabe nada de la cuenta (primera vez en este equipo).
function useAcceso() {
  const { instance } = useMsal();
  const [acceso, setAcceso] = useState(() => {
    const account = instance.getActiveAccount() || instance.getAllAccounts()[0];
    return accesoGuardado((account?.username || "").toLowerCase());
  });
  useEffect(() => {
    let vigente = true;
    const account = instance.getActiveAccount() || instance.getAllAccounts()[0];
    if (!account) return undefined;
    const correo = (account.username || "").toLowerCase();
    const previo = accesoGuardado(correo);
    (async () => {
      try {
        const { RoleRegistry, ROLES, puedeCentrosCosto, puedeCartera } = await import(/* @vite-ignore */ "/sharepoint/roles.js");
        const { accessToken } = await instance.acquireTokenSilent({
          scopes: ["https://graph.microsoft.com/Sites.ReadWrite.All"],
          account,
        });
        const graph = async (url, opts = {}) => {
          const r = await fetch(url.startsWith("http") ? url : `https://graph.microsoft.com/v1.0${url}`, {
            ...opts,
            headers: { ...(opts.headers || {}), Authorization: `Bearer ${accessToken}` },
          });
          if (!r.ok) throw Object.assign(new Error(`Graph ${r.status}`), { status: r.status });
          return r.json();
        };
        const registro = new RoleRegistry(graph);
        const { user } = await registro.whoAmI({ email: account.username, name: account.name });
        // Cliente invitado: no está en la lista de usuarios, o no tiene permiso para leerla (401, 403 o 404 del sitio). Un error de red
        // no cuenta: ahí se sigue mostrando lo de siempre.
        const registrado = !!(user && (user.registered || user.provisional || user.source === "config"));
        const externo = !registrado && (registro.users.status === "ok" || /\b40[134]\b/.test(registro.users.error || ""));
        // Falla de red al leer la lista: no es "sin permisos", así que no se guarda ni reemplaza lo que ya se sabía.
        if (!registrado && !externo && registro.users.status === "error") throw new Error(registro.users.error);
        const admin = user?.role === ROLES.ADMIN;
        const centros = puedeCentrosCosto(user);
        // Mismo criterio que Centros de costo (jefes y administradores); el respaldo cubre un roles.js antiguo en caché.
        const proveedores = (puedeCartera || puedeCentrosCosto)(user);
        let cotizaciones = admin;
        if (!admin) {
          try {
            const { CotStore, permisosCot } = await import(/* @vite-ignore */ "/cotizaciones/datos.js");
            const equipo = await new CotStore(graph).equipo();
            cotizaciones = permisosCot(user, equipo).acceso;
          } catch (e) {
            // sin lista o sin permiso en el sitio: no puede cotizar
            cotizaciones = esPasajero(e) && !!previo?.cotizaciones;
          }
        }
        // Cartera de clientes: jefes y administradores, y también los ingenieros con acceso a Cotizaciones
        // (pedido de Fabian, 2026-12-11), que ahí agregan clientes y contactos.
        const clientes = proveedores || (cotizaciones && user?.role === ROLES.INGENIERO);
        // Finanzas: administradores y quienes estén en el acceso de la lista ConfigFinanzas (sitio de administración).
        let finanzas = admin;
        if (!admin) {
          try {
            const { FinanzasStore, puedeFinanzas } = await import(/* @vite-ignore */ "/finanzas/datos.js");
            const fin = new FinanzasStore(graph);
            finanzas = puedeFinanzas({ email: account.username, role: user?.role }, await fin.config());
          } catch (e) {
            // sin lista o sin permiso en el sitio de administración
            finanzas = esPasajero(e) && !!previo?.finanzas;
          }
        }
        const nuevo = { admin, centros, clientes, proveedores, cotizaciones, finanzas, mantenciones: true, externo };
        try {
          localStorage.setItem(CLAVE_ACCESO, JSON.stringify({ correo, acceso: nuevo }));
        } catch {}
        if (vigente) setAcceso(nuevo);
      } catch {
        if (vigente) setAcceso(previo || SIN_ACCESO);
      }
    })();
    return () => {
      vigente = false;
    };
  }, [instance]);
  return acceso;
}

function IconoApp({ nombre }) {
  return (
    <svg viewBox="0 0 24 24" aria-hidden="true">
      <path d={ICONOS_APP[nombre] || ICONOS_APP.carpetas} />
    </svg>
  );
}

function Inicio() {
  const { instance, accounts } = useMsal();
  const account = instance.getActiveAccount() || accounts[0];
  const nombre = (account?.name || "").split(" ")[0];
  const accesoSabido = useAcceso();
  const cargando = !accesoSabido;
  const acceso = accesoSabido || { ...SIN_ACCESO, mantenciones: false };
  const apps = acceso.externo
    ? APLICACIONES.filter((a) => a.clientes)
    : APLICACIONES.filter((a) => (!a.soloAdmin || acceso.admin) && (!a.requiere || acceso[a.requiere]));
  const fecha = new Date().toLocaleDateString("es-CL", { weekday: "long", day: "numeric", month: "long" });

  useEffect(() => {
    pedirAlmacenamientoPersistente();
  }, []);

  return (
    <>
      <header className="portada">
        <p className="sobretitulo">{fecha}</p>
        <h1>
          {saludo()}
          {nombre ? `, ${nombre}` : ""}
        </h1>
        <p className="bajada">Selecciona una aplicación para comenzar.</p>
      </header>

      <section aria-labelledby="titulo-apps">
        <h2 id="titulo-apps" className="encabezado-seccion">
          Aplicaciones
        </h2>
        <ul className="apps" aria-busy={cargando}>
          {apps.map((a) => (
            <li key={a.id}>
              <a className="app" href={a.href}>
                <span className="app-icono">
                  <IconoApp nombre={a.icono} />
                </span>
                <span className="app-texto">
                  <span className="app-titulo">
                    {a.titulo}
                    {a.etiqueta && <span className="etiqueta">{a.etiqueta}</span>}
                  </span>
                  <span className="app-descripcion">{a.descripcion}</span>
                </span>
                <svg className="app-flecha" viewBox="0 0 24 24" aria-hidden="true">
                  <path d={ICONOS_APP.flecha} />
                </svg>
              </a>
            </li>
          ))}
          {cargando &&
            [1, 2, 3].map((n) => (
              <li key={`carga-${n}`} aria-hidden="true">
                <div className="app app-carga">
                  <span className="app-icono" />
                  <span className="app-texto">
                    <span className="linea-carga corta" />
                    <span className="linea-carga" />
                  </span>
                </div>
              </li>
            ))}
        </ul>
        {cargando && (
          <p className="nota" role="status">
            Cargando tus aplicaciones…
          </p>
        )}
      </section>

      <TarjetaInstalar compacta />
    </>
  );
}

/** Datos de Microsoft 365 del usuario (antes en el inicio, ahora en Cuenta). */
function TarjetaPerfil() {
  const { instance } = useMsal();
  const [perfil, setPerfil] = useState(null);
  const [error, setError] = useState(null);
  useEffect(() => {
    const account = instance.getActiveAccount() || instance.getAllAccounts()[0];
    if (!account) return;
    getMyProfile(instance, account)
      .then(setPerfil)
      .catch((e) => setError(navigator.onLine ? e.message : "sin conexión; se mostrará al volver la señal."));
  }, [instance]);
  return (
    <section className="tarjeta perfil">
      <h2>Perfil</h2>
      {error && <p className="error">No se pudo leer tu perfil: {error}</p>}
      {!perfil && !error && <p className="nota">Cargando tu perfil de Microsoft 365…</p>}
      {perfil && (
        <dl>
          <dt>Nombre</dt>
          <dd>{perfil.displayName}</dd>
          <dt>Correo</dt>
          <dd>{perfil.mail || perfil.userPrincipalName}</dd>
          {perfil.jobTitle && (
            <>
              <dt>Cargo</dt>
              <dd>{perfil.jobTitle}</dd>
            </>
          )}
          {perfil.officeLocation && (
            <>
              <dt>Oficina</dt>
              <dd>{perfil.officeLocation}</dd>
            </>
          )}
        </dl>
      )}
    </section>
  );
}

function AvisoConfiguracion() {
  return (
    <section className="aviso">
      <strong>Falta configurar el inicio de sesión.</strong> Registra la aplicación en
      Microsoft Entra ID y escribe el <code>clientId</code> y el <code>tenantId</code> en{" "}
      <code>config/auth.js</code>. Los pasos están en <code>docs/REGISTRO-ENTRA-ID.md</code>.
    </section>
  );
}

function MicrosoftLogo() {
  return (
    <svg width="18" height="18" viewBox="0 0 21 21" aria-hidden="true">
      <rect x="1" y="1" width="9" height="9" fill="#f25022" />
      <rect x="11" y="1" width="9" height="9" fill="#7fba00" />
      <rect x="1" y="11" width="9" height="9" fill="#00a4ef" />
      <rect x="11" y="11" width="9" height="9" fill="#ffb900" />
    </svg>
  );
}

// Logo de la empresa desde /config/marca.js; si no carga, la "A" de siempre.
function LogoMarca({ grande = false }) {
  const marca = typeof window !== "undefined" ? window.ABSOLUTE_MARCA : null;
  const [fallo, setFallo] = useState(!marca?.logo);
  const clase = grande ? "logo grande" : "logo";
  if (fallo) return <span className={clase} aria-hidden="true">A</span>;
  return <img className={`${clase} logo-img`} src={marca.logo} alt={marca.nombre || "Absolute"} width="36" height="36" onError={() => setFallo(true)} />;
}
