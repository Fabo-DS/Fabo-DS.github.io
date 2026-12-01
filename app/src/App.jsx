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
  AuthenticatedTemplate,
  UnauthenticatedTemplate,
  useAccount,
  useIsAuthenticated,
  useMsal,
} from "@azure/msal-react";
import { InteractionStatus } from "@azure/msal-browser";
import { isConfigured, loginRequest } from "./auth/config.js";
import { getMyProfile } from "./graph.js";

const MODULOS = [
  {
    titulo: "Biblioteca SharePoint",
    texto: "Explora, sube y descarga documentos de las bibliotecas del sitio.",
    href: "/sharepoint/explorador.html",
    estado: "Disponible",
  },
  {
    titulo: "Control documental",
    texto: "Revisiones, estados de aprobación y transmittals.",
    href: "/control-documental/",
    estado: "Disponible",
  },
  {
    titulo: "Usuarios y roles",
    texto: "Visita, Ingeniero, Jefe de proyecto y Administrador: quién ve, sube y aprueba borrados en cada proyecto.",
    href: "/sharepoint/explorador.html?usuarios=1",
    estado: "Administración",
  },
];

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

  return (
    <div className="layout">
      <Encabezado />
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
            <UnauthenticatedTemplate>
              <Bienvenida />
            </UnauthenticatedTemplate>
            <AuthenticatedTemplate>
              <Inicio ir={ir} />
            </AuthenticatedTemplate>
          </>
        )}
        {vista === "sin-conexion" && <DocumentosSinConexion />}
        {vista === "cuenta" && <Cuenta />}
      </main>
      <footer className="pie">Absolute · Plataforma documental · v0.2</footer>
    </div>
  );
}

const PESTANAS = [
  { id: "inicio", texto: "Inicio", icono: "M3 10.5 12 3l9 7.5V21h-6v-6H9v6H3z" },
  {
    id: "biblioteca",
    texto: "Biblioteca",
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

function TarjetaInstalar({ compacta = false }) {
  const { modo, instalar } = useInstalacion();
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
        <h2>Instala la app en tu celular</h2>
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
        {modo === "no-disponible" && (
          <p className="nota">
            Abre esta página en el celular con Chrome o Edge (Android) o Safari (iPhone) y elige{" "}
            <strong>Instalar app</strong> o <strong>Agregar a inicio</strong> en el menú del
            navegador.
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

function Encabezado() {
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
          <small>Plataforma documental</small>
        </span>
      </div>
      <div className="sesion">
        {autenticado ? (
          <>
            <span className="usuario" title={account?.username}>
              {account?.name || account?.username}
            </span>
            <button
              className="boton secundario cerrar-sesion"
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
    <section className="tarjeta bienvenida">
      <h1>Bienvenido a la plataforma documental</h1>
      <p>
        Accede con tu cuenta corporativa de Microsoft 365 para consultar los documentos
        almacenados en SharePoint, revisar PDF y gestionar el control documental.
      </p>
      <BotonLogin />
      <p className="nota">Solo cuentas de la organización. No guardamos tu contraseña.</p>
    </section>
  );
}

function Inicio({ ir }) {
  const { instance } = useMsal();
  const [perfil, setPerfil] = useState(null);
  const [error, setError] = useState(null);

  useEffect(() => {
    pedirAlmacenamientoPersistente();
    const account = instance.getActiveAccount() || instance.getAllAccounts()[0];
    if (!account) return;
    getMyProfile(instance, account)
      .then(setPerfil)
      .catch((e) =>
        setError(navigator.onLine ? e.message : "sin conexión; se mostrará al volver la señal.")
      );
  }, [instance]);

  return (
    <>
      <section className="tarjeta perfil">
        <h1>Hola{perfil?.givenName ? `, ${perfil.givenName}` : ""}</h1>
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

      <TarjetaInstalar compacta />

      <h2 className="seccion">Módulos</h2>
      <section className="modulos">
        {MODULOS.map((m) => {
          const Contenido = (
            <>
              <span className="estado">{m.estado}</span>
              <h3>{m.titulo}</h3>
              <p>{m.texto}</p>
            </>
          );
          if (m.href?.startsWith("?vista=")) {
            return (
              <button
                key={m.titulo}
                type="button"
                className="tarjeta modulo"
                onClick={() => ir(m.href.slice(7))}
              >
                {Contenido}
              </button>
            );
          }
          return m.href ? (
            <a key={m.titulo} className="tarjeta modulo" href={m.href}>
              {Contenido}
            </a>
          ) : (
            <div key={m.titulo} className="tarjeta modulo deshabilitado">
              {Contenido}
            </div>
          );
        })}
      </section>
    </>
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
function LogoMarca() {
  const marca = typeof window !== "undefined" ? window.ABSOLUTE_MARCA : null;
  const [fallo, setFallo] = useState(!marca?.logo);
  if (fallo) return <span className="logo" aria-hidden="true">A</span>;
  return <img className="logo logo-img" src={marca.logo} alt={marca.nombre || "Absolute"} width="36" height="36" onError={() => setFallo(true)} />;
}
