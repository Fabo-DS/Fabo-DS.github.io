import { useEffect, useState } from "react";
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
    estado: "En construcción",
  },
  {
    titulo: "Visor PDF con comentarios",
    texto: "Abre planos y documentos PDF y deja comentarios sobre ellos.",
    estado: "Próximamente",
  },
  {
    titulo: "Control documental",
    texto: "Revisiones, estados de aprobación y transmittals.",
    estado: "Próximamente",
  },
  {
    titulo: "App móvil",
    texto: "Acceso a los documentos desde el celular, también en obra.",
    estado: "Próximamente",
  },
];

export default function App() {
  return (
    <div className="layout">
      <Encabezado />
      <main className="contenido">
        {!isConfigured && <AvisoConfiguracion />}
        <UnauthenticatedTemplate>
          <Bienvenida />
        </UnauthenticatedTemplate>
        <AuthenticatedTemplate>
          <Inicio />
        </AuthenticatedTemplate>
      </main>
      <footer className="pie">Absolute · Plataforma documental · v0.1</footer>
    </div>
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
        <span className="logo" aria-hidden="true">A</span>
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
              className="boton secundario"
              disabled={ocupado}
              onClick={() => instance.logoutRedirect({ account })}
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

function Inicio() {
  const { instance } = useMsal();
  const [perfil, setPerfil] = useState(null);
  const [error, setError] = useState(null);

  useEffect(() => {
    const account = instance.getActiveAccount() || instance.getAllAccounts()[0];
    if (!account) return;
    getMyProfile(instance, account).then(setPerfil).catch((e) => setError(e.message));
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
