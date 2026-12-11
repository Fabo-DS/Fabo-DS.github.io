# Avisos diarios de finanzas con Power Automate

La plataforma es una página estática: sólo hace cosas cuando alguien la tiene abierta. Para que el aviso de
"se venció el plazo" salga aunque nadie entre ese día, lo manda un **flujo programado de Power Automate** que lee
las listas de SharePoint una vez al día y envía un solo correo resumen.

Acordado con Ignacio (2026-12-02): el correo sale **desde la cuenta de finanzas** y los destinatarios se eligen en
Finanzas > Avisos y acceso (lista `ConfigFinanzas`), no en el código.

Usa sólo conectores estándar (SharePoint y Office 365 Outlook), incluidos en Microsoft 365. Se arma una sola vez
(unos 20 minutos).

## Reglas (las mismas que muestra la app en "Correo de hoy")

| Qué | Cuándo se avisa |
| --- | --- |
| Factura emitida con saldo, vencida | El día siguiente al vencimiento y luego cada `RepetirCadaDias` días (1, 8, 15… con 7) hasta que se pague |
| Factura emitida con saldo, por vencer | Cuando faltan exactamente `DiasAntes` días |
| Oferta Enviada o En negociación con la validez vencida | Igual que una factura vencida (día 1, luego cada `RepetirCadaDias`) |

No se guarda qué se avisó: la regla de días hace que cada cosa salga sólo los días que corresponde.
Si un día no hay nada, no se envía correo. La regla está en `tocaAviso` y `avisosDelDia` de `finanzas/datos.js`
(con pruebas); si se cambia ahí, hay que cambiar también las expresiones de abajo.

## Antes de empezar

1. En Finanzas, un administrador crea las listas (botón **Crear listas**) y en **Avisos y acceso** escribe los
   destinatarios y guarda. Eso crea la fila de `ConfigFinanzas`.
2. **Cuenta que envía.** Lo más simple es crear el flujo entrando a Power Automate con la cuenta de finanzas: el
   conector de Outlook queda con su buzón. Si lo crea otra persona, hay dos caminos:
   - en el flujo, cambiar la conexión de "Office 365 Outlook" por una iniciada con la cuenta de finanzas, o
   - usar la acción **Enviar un correo electrónico desde un buzón compartido (V2)** con el buzón de finanzas en
     "Dirección del buzón original". Para eso un administrador de Microsoft 365 debe darle a quien crea el flujo el
     permiso **Enviar como** sobre ese buzón (Centro de administración de Microsoft 365 > Usuarios > buzón > Permisos).
3. Esa cuenta necesita leer las listas `FacturasCC` y `ConfigFinanzas` del sitio `/sites/Administracion` y la lista
   `Cotizaciones` del sitio `/sites/Cotizaciones`.

## Pasos

Entrar a <https://make.powerautomate.com> > **Crear** > **Flujo de nube programado**.

1. **Desencadenador: Periodicidad.** Cada 1 día. En "Mostrar opciones avanzadas": zona horaria
   `(UTC-04:00) Santiago`, a estas horas `8`, a estos minutos `0`.

2. **Inicializar variable** `hoy` (Cadena):
   ```
   formatDateTime(convertFromUtc(utcNow(), 'Pacific SA Standard Time'), 'yyyy-MM-dd')
   ```

3. **SharePoint > Obtener elementos**, renombrada `Config`: sitio Administracion, lista `ConfigFinanzas`, Recuento
   superior `1`. Luego tres **Redactar** (Compose):
   - `Destinatarios`: `first(outputs('Config')?['body/value'])?['Destinatarios']`
   - `DiasAntes`: `int(first(outputs('Config')?['body/value'])?['DiasAntes'])`
   - `Repetir`: `int(first(outputs('Config')?['body/value'])?['RepetirCadaDias'])`

4. **SharePoint > Obtener elementos**, renombrada `Facturas`: sitio Administracion, lista `FacturasCC`.
   Consulta de filtro: `Estado ne 'Pagada' and Estado ne 'Anulada' and Estado ne 'Por emitir' and Avisar ne 'No'`.
   (`Avisar = No` son las facturas «por revisar» del histórico: vencidas antes de 2026 cuyo pago se está buscando.
   Si el flujo ya existía, agrega esa condición.)
   En Configuración de la acción, activar **Paginación** con umbral 5000.

5. **Operación de datos > Filtrar matriz**, renombrada `Vencidas`. Desde: `outputs('Facturas')?['body/value']`.
   Modo avanzado:
   ```
   @and(
     not(empty(item()?['FechaVencimiento'])),
     greater(float(item()?['Saldo']), 0),
     greater(div(sub(ticks(variables('hoy')), ticks(item()?['FechaVencimiento'])), 864000000000), 0),
     equals(mod(sub(div(sub(ticks(variables('hoy')), ticks(item()?['FechaVencimiento'])), 864000000000), 1), outputs('Repetir')), 0)
   )
   ```

6. **Filtrar matriz**, renombrada `PorVencer`. Desde: `outputs('Facturas')?['body/value']`. Modo avanzado:
   ```
   @and(
     not(empty(item()?['FechaVencimiento'])),
     greater(float(item()?['Saldo']), 0),
     equals(div(sub(ticks(item()?['FechaVencimiento']), ticks(variables('hoy'))), 864000000000), outputs('DiasAntes'))
   )
   ```

7. **SharePoint > Obtener elementos**, renombrada `Cotizaciones`: sitio Cotizaciones, lista `Cotizaciones`.
   Consulta de filtro: `Estado eq 'Enviada' or Estado eq 'En negociación'`. Luego **Filtrar matriz**
   `OfertasVencidas` con la misma expresión del paso 5 pero sin la línea de `Saldo`.
   (Si en Avisos y acceso se desmarcó "Ofertas…", se puede omitir este paso.)

8. Tres **Seleccionar** (Select), para las filas del correo:
   - De `body('Vencidas')`: `Qué` = `Factura vencida`, `Detalle` =
     `concat('Factura ', item()?['Folio'], ' · ', item()?['Centro'], ' · ', item()?['Cliente'], ' · ', item()?['EstadoPago'], ' · venció el ', item()?['FechaVencimiento'])`,
     `Saldo` = `formatNumber(float(item()?['Saldo']), 'C0', 'es-CL')`
   - De `body('PorVencer')`: igual, con `Qué` = `Por vencer` y `' · vence el '`.
   - De `body('OfertasVencidas')`: `Qué` = `Oferta vencida`, `Detalle` =
     `concat('Oferta ', item()?['Numero'], ' · ', item()?['Cliente'], ' · ', item()?['Title'], ' · validez hasta ', item()?['FechaVencimiento'], ' · ', item()?['Estado'])`,
     `Saldo` = `concat(item()?['Moneda'], ' ', item()?['Total'])`

9. **Crear tabla HTML** desde `union(body('Seleccionar_vencidas'), body('Seleccionar_por_vencer'), body('Seleccionar_ofertas'))`.

10. **Condición**: `length(union(body('Seleccionar_vencidas'), body('Seleccionar_por_vencer'), body('Seleccionar_ofertas')))`
    es mayor que `0`. En **Sí**:

    **Office 365 Outlook > Enviar un correo electrónico (V2)** (o desde un buzón compartido, ver arriba):
    - Para: `outputs('Destinatarios')` (los correos van separados por `;`, como los guarda la app)
    - Asunto: `concat('Absolute · ', length(body('Vencidas')), ' facturas vencidas, ', length(body('PorVencer')), ' por vencer, ', length(body('OfertasVencidas')), ' ofertas vencidas')`
    - Cuerpo: `Resumen del ` + variable `hoy` + la salida de **Crear tabla HTML** + el enlace
      `https://documentos.abscontrol.cl/finanzas/`
    - Opcional, "Copiar al jefe de proyecto": en CC,
      `join(union(body('Jefes'), body('Jefes')), ';')`, con un **Seleccionar** `Jefes` (modo texto) de
      `union(body('Vencidas'), body('PorVencer'))` que devuelva `item()?['JefeProyecto']`.

11. Guardar y usar **Probar > Manualmente** para ver el correo. Comparar con Finanzas > Avisos y acceso > "Correo de hoy":
    deben salir las mismas filas.

## Si algo no cuadra

- **No llega nada:** revisar en el historial del flujo si las matrices filtradas vienen vacías. La app guarda
  `Estado`, `Saldo` y `FechaVencimiento` al emitir una factura o registrar un pago; una factura que venció sola se
  marca "Vencida" en la lista la próxima vez que alguien abre Finanzas (el flujo no depende de eso: usa las fechas).
- **Llega desde otra cuenta:** la conexión de Outlook del flujo no es la de finanzas (ver "Cuenta que envía").
- **Botón "Enviar ahora desde mi correo"** de la app: usa Microsoft Graph con el permiso `Mail.Send` de la app de
  Entra ID (ver `docs/REGISTRO-ENTRA-ID.md`). Es un respaldo manual; los avisos diarios no lo necesitan.
