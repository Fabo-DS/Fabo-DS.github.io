// Datos simulados para /mantenciones/?demo=1 (y para las pruebas). Contratos, clientes y trabajos ficticios.
export function datosDemo() {
  const contratos = [
    { id: "c1", sitio: "/sites/Mantenciones", codigo: "CNT-DEMO-001", cliente: "Minera Demo", servicio: "Servicio de mantención mensual sistemas de control Siemens",
      planta: "Planta Norte · Chancado · Filtros", notas: "",
      plantilla: { driveId: "demo", itemId: "plantilla-demo", nombre: "100_INFMAN_003 REV.1 (plantilla demo).docx" } },
    // Otro cliente, en su propio sitio (así se prueba la ventana para elegir cliente).
    { id: "c2", sitio: "/sites/MantencionesDemo2", codigo: "CNT-DEMO-002", cliente: "Cementos del Valle (demo)", servicio: "Asistencia técnica PLC y SCADA",
      planta: "Planta Molienda", notas: "" },
  ];
  const t = (area, descripcion) => ({ area, descripcion });
  const r = (id, contrato, periodo, n, palabras, trabajos, conPdf = true, enlaces = [], temas = []) => ({
    id, temas, sitio: contrato === "CNT-DEMO-002" ? "/sites/MantencionesDemo2" : "/sites/Mantenciones", contrato, periodo, informe: n ? `${contrato === "CNT-DEMO-001" ? "100" : "200"}_INFMAN_${String(n).padStart(3, "0")} REV.1` : "",
    palabras, trabajos, enlaces, archivo: conPdf && n ? { driveId: "demo", itemId: `pdf-${id}`, nombre: `INFMAN_${n}.pdf`, webUrl: "", tamano: 1800000 } : null,
    modificado: `${periodo}-20T12:00:00Z`, modificadoPor: "Equipo Absolute",
  });
  const registros = [
    r("r1", "CNT-DEMO-001", "2025-01", 1, ["Reconocimiento de arquitectura de control", "S7-1500", "Respaldo de proyectos TIA Portal"],
      [t("CHANCADO", "Levantamiento de la arquitectura de control: PLC S7-1500, estaciones de operación WinCC y switches de la red de planta."),
        t("CHANCADO", "Respaldo de los proyectos TIA Portal V16 y de las imágenes de las estaciones de operación.")]),
    r("r2", "CNT-DEMO-001", "2025-02", 2, ["Comunicación Modbus TCP", "Gateway Moxa", "Cortador de muestras"],
      [t("FILTROS", "Pruebas de comunicación entre el PLC S7-1200 del cortador de muestras y el DCS por medio de un gateway Moxa (Modbus RTU / Modbus TCP)."),
        t("FILTROS", "Se agrega un módulo de comunicación al PLC y se actualiza el hardware en el proyecto TIA Portal.")]),
    r("r3", "CNT-DEMO-001", "2025-03", 3, ["Interlocks de bombas", "Válvulas de descarga", "Mensajes en HMI"],
      [t("FILTROS", "Lógica para bloquear la válvula de descarga cuando el nivel del estanque baja de 85 %, con mensaje de interlock en la HMI."),
        t("CHANCADO", "Revisión del modo automático de las bombas de agua de proceso.")]),
    r("r4", "CNT-DEMO-001", "2025-04", 4, ["Nueva estación de operación", "WinCC Runtime", "Automation License Manager"],
      [t("CHANCADO", "Instalación de una estación de operación nueva: WinCC Runtime, traslado de licencias con Automation License Manager y cambio de IP."),
        t("CHANCADO/FILTROS", "Revisión de la lógica de apertura de válvulas según comandos; se sugiere revisión mecánica.")]),
    r("r5", "CNT-DEMO-001", "2025-05", 5, ["Escalamiento de señales en SCL", "Vibradores", "Optimización de memoria"],
      [t("CHANCADO", "Bloque de escalamiento en lenguaje SCL para las señales analógicas de los PLC de la línea."),
        t("CHANCADO", "Cálculo de la aceleración de los vibradores a partir de la señal de vibración.")], false),
    r("r6", "CNT-DEMO-001", "2025-06", 6, ["Horómetros de motores", "OPC UA", "PUT/GET entre PLC"],
      [t("CHANCADO", "Lógica en SCL para guardar las horas de funcionamiento de los motores; horómetros visibles por OPC UA."),
        t("CHANCADO", "Enlace de datos entre el PLC cabecera y los PLC de extensión con bloques PUT/GET.")]),
    r("r7", "CNT-DEMO-001", "2025-08", 7, ["OPC UA Server WinCC", "Matrikon", "Certificados"],
      [t("FILTROS", "Instalación de WinCC OPC UA Server y habilitación del servicio en la estación servidor."),
        t("FILTROS", "Conexión desde Matrikon UA Tunneller del cliente: descarga y aceptación de certificados y prueba de lectura de tags.")],
      true, ["https://support.industry.siemens.com/"],
      ["Instalación de WinCC OPC UA Server en la estación servidor", "Servicio OPC UA en Windows", "Conexión desde Matrikon UA Tunneller", "Prueba de lectura de tags con Matrikon Explorer"]),
    r("r8", "CNT-DEMO-001", "2025-09", 8, ["Librería de procesos", "Iconos desconectados en SCADA"],
      [t("FILTROS", "Iconos de la librería básica de procesos aparecían desconectados en el SCADA: se vuelven a enlazar desde la librería global.")]),
    r("r9", "CNT-DEMO-001", "2025-10", 9, ["ET200SP", "Integración de nuevos PLC", "Lubricación"],
      [t("CHANCADO", "Integración de nuevos ET200SP en la arquitectura y definición de direcciones IP."),
        t("CHANCADO", "Lectura de datos del PLC del sistema de lubricación desde el PLC cabecera.")]),
    r("r10", "CNT-DEMO-001", "2025-11", 10, ["Señal cableada de correa", "Detención de filtros", "Corrientes S7-300"],
      [t("FILTROS", "Se cablea la señal de funcionamiento de la correa desde el DCS al PLC de filtros para detenerlos sin confirmación."),
        t("FILTROS", "Lectura de corrientes desde el PLC S7-300 de filtros y traspaso al S7-1500 con GET.")], true, [],
      ["Señal de funcionamiento de correa hacia PLC de filtros", "Detención automática de filtros", "Lectura de corrientes S7-300 desde S7-1500"]),
    r("r11", "CNT-DEMO-001", "2025-12", 11, ["Respaldo anual", "Actualización de firmware"],
      [t("CHANCADO", "Respaldo anual de proyectos y actualización de firmware de los switches de la red de control.")], false),
    r("r20", "CNT-DEMO-002", "2025-09", 1, ["Profibus DP", "Variador de molino"],
      [t("MOLIENDA", "Diagnóstico de la red Profibus DP del variador del molino; se reemplaza un conector con terminación dañada.")]),
    r("r21", "CNT-DEMO-002", "2025-10", 2, ["HMI Comfort Panel", "Recetas"],
      [t("MOLIENDA", "Se agregan recetas de producción en la HMI Comfort Panel y se valida la carga en el PLC.")]),
  ];
  return { contratos, registros };
}
