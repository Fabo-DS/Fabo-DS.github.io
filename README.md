# Plataforma de documentación Absolute

Plataforma web (https://documentos.abscontrol.cl) integrada con SharePoint: explorador de documentos, visor PDF
con comentarios, control documental, cotizaciones, centros de costo y app móvil (PWA).

## Dónde se guardan los datos

| Datos | Sitio SharePoint |
|---|---|
| Presupuesto, dinero, costos, precios y finanzas | Sitio de Finanzas (`config/sitio-finanzas.js`) |
| Usuarios, roles y métricas | `/sites/Administracion` (`config/sitio-admin.js`) |
| Documentos de proyectos | `/sites/Tovaku` (`config/proyectos.js`) |

**Regla:** ninguna lista nueva con datos de dinero se crea en Tovaku ni en Administracion. Ver
[CONTRIBUTING.md](CONTRIBUTING.md) y [CLAUDE.md](CLAUDE.md).
