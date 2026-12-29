# Contexto del proyecto (leer esto primero; no hace falta releer todo el código)

EPEC S.A.U. – Depto. Servicios de Telecomunicaciones. Estandarizar las **Solicitudes de Servicio**
(Internet Dedicado, Internet Dinámico, Transporte de Datos): un formulario único → un `.json` + `.pdf`
por solicitud en la carpeta de Teams → base en Excel (Power Query) con historial por N° Persona + N° Suministro.
Objetivo a futuro: comparar contra facturación ("neto"). El usuario escribe en español rioplatense.

## Archivos

| Archivo | Qué es |
|---|---|
| `formulario.html` | Formulario autocontenido (HTML+CSS+JS). Se abre con Edge desde la carpeta sincronizada. Usa `logo_epecnet.png` (arriba a la izquierda) y `logo.png` (EPEC, a la derecha). |
| `excel/consultas/*.pq` | Consultas M: `SolicitudesBase` (lee los .json), `fnNombresVisibles` (nombres de columnas), `EstadoVigente`, `Personas`, `Historial`, `SinSuministro`. |
| `excel/crear_base.ps1` | Arma `Base_Solicitudes.xlsx` por COM a partir de los .pq. Debe quedar en UTF-8 **con BOM**. |
| `docs/guia/guia.html` + `cap_*.png` | Guía de uso; el PDF (`docs/Guía de uso - Solicitudes de Servicio.pdf`, 10 páginas) se imprime desde acá con Edge. |
| `README.md` | Documentación de uso. |

## Formulario: comportamiento clave (versión de formato JSON = 3)

- JSON: `{tipo_registro:'solicitud_servicio', version_formato, id_solicitud 'SOL-AAAAMMDD-HHMMSS-XXX', solicitud_origen, guardado (UTC ISO), datos, calculado}`.
- Nombre de archivo: `Solicitud de Servicio <servicio> - <tipo solicitud> - <RAZÓN SOCIAL> - <Mbps> Mbps - <MMAAAA>` (ej. `122026`). El prefijo "Solicitud de Servicio" **es convención de la empresa: no sacarlo**. Máximo `largoMaximoNombre()` (103, o menos si la carpeta del usuario es más larga; se recorta la razón social). **No alargarlo**: la carpeta de Teams ya ocupa ~145 caracteres, Edge suma `.crswap` al guardar y Windows corta en 259 (daba NotFoundError y dejaba un .json de 0 bytes).
- Guardar/abrir con File System Access API (`id:'solicitudes'`), con descarga como alternativa. PDF = `window.print()` con `document.title` = nombre.
- Impresión: `@page { margin: 0 }` para que Edge no pueda imprimir fecha, título ni ruta (márgenes: `.contenedor` a los costados, `thead`/`tfoot` de `.tabla-impresion` arriba y abajo de cada hoja); `#formularioEpec { zoom: 0.86 }`. No volver a ponerle margen a `@page`. El N° interno de solicitud se ve en pantalla pero **no se imprime**.
- **Cortes de hoja** (pedido del jefe: sin espacios en blanco grandes): las secciones pueden seguir en la hoja siguiente; se corta solo entre renglones y el recuadro se cierra en cada hoja (`box-decoration-break: clone`). No volver a poner `break-inside: avoid` en `fieldset` ni en `.bloque-sitio`. Los márgenes compactos están medidos: con 1 sitio y 95% Percentil entran las secciones 1-2 en la hoja 1, 3-5 en la 2 y 6 + firmas en la 3; con 2 sitios también son 3 hojas. Si se agrega un campo, revisar los PDF con 1, 2 y 5 sitios.
- **Realizar renovación**: copia la solicitud abierta en una nueva (`solicitud_origen` = la original), con fecha de hoy, tipo sin elegir e instalación 0,00.
- Opcionales: Relev. Técnico, Instalación, Persona N°, Suministro N°, Domicilio (`domicilio_instalacion`) y Equipamiento U.M. de la sección 6, coordenadas, emails del referente técnico y comercial (solo el Domicilio Electrónico Especial es obligatorio), nombre del contacto de los 3 emails (`contacto_domicilio/tecnico/comercial_nombre`, "de quién es el correo") y sus teléfonos de contacto (`contacto_domicilio/tecnico/comercial`, mismo formato que el teléfono: característica + número = 10 dígitos). Cuenta N° y Contrato N° **se eliminaron**.
- Importes (`precio_mb` hasta 4 decimales, `imp_21`): `type=text`, `parsearNumero` (formato es-AR) y se muestran con centavos (`1` → `1,00`); se guardan como número. Moneda por defecto: u$s.
- 3.1: cuotas 0–3; con 0 cuotas el importe pasa a 0,00 y se bloquea. 3.3 se calcula sola desde 3.1 y 3.2. Instalación siempre en u$s; el abono en la moneda elegida.
- Localidad/provincia de instalación: se copian de la cuenta hasta que se cambian a mano (`dataset.manual`). No se recopia mientras el campo tiene el foco; si queda vacío, al salir vuelve la de la cuenta.
- Clase `.mayusculas` (razón social, domicilio, dirección de instalación, extremos A/B, detalle del sitio): se pasa a mayúsculas al escribir y al guardar.
- **Condiciones Comerciales** (`#condiciones_comerciales`, contenteditable): texto estándar generado por `textoCondicionesEstandar(op)` según:
  - la moneda (textos de Precios/Facturación distintos para USD y ARS);
  - **Cargo de Habilitación**: solo en Nuevo Cliente / Nuevo Producto;
  - **Condición de pago**: 3 cuotas = seña 30% + saldo 70% en 2 cuotas con los dos primeros abonos; 2 cuotas = seña 30% + saldo 70% en 1 cuota con el primer abono;
  - **95% Percentil**: agrega en Facturación el ítem del Cargo Mensual con el ancho de banda contratado. Va junto con el ítem de "mes adelantado" (confirmado por el usuario).
  - Si se edita a mano queda `dataset.manual`, ya no se regenera y se guarda sanitizado en `datos.condiciones_comerciales` (`null` = estándar). "Restaurar texto estándar" lo vuelve atrás.
- **95% Percentil** (`percentil_95` Sí/No, obligatorio; `actualizarPercentil`, `admitePercentil()`): solo en Internet Dedicado, con cualquier tipo de solicitud. Sí → pide `techo_mbps`, cambia la descripción 3.2 y muestra el importe unitario del Mbps en 3.2 (`#caja_unitario_22`, solo lectura; con varios sitios ya figura el precio de cada uno); No → "Abono mensual Servicio Internet X Mbps". El cálculo del abono no cambia. Un JSON sin `percentil_95` queda sin responder y conserva el techo hasta que se elija.
- Descripciones 3.1/3.2 automáticas según servicio + tipo (`generarDescripciones(n)`, por sitio). Con más de un sitio, la de 3.1 agrega las coordenadas si están cargadas. Antes del nombre de la localidad va la palabra "localidad" (también en los extremos A/B).
  - La de **3.1 es editable** por sitio: `dataset.manual` = texto particular (no se regenera; botón `restaurarDescripcion`; vacía al salir = vuelve la estándar). En el JSON los sitios editados van en `descripciones_particulares: [n]`, en la raíz y **no en `datos`** (el Excel hace una columna con cada campo de `datos`). "Realizar renovación" la vuelve a la estándar. La de 3.2 es solo lectura.
- Alineación: `.fila-3` y `.fila-4` usan **subgrid** (etiquetas en un renglón, casilleros en el siguiente); cada celda tiene que ser `label` + **un solo** elemento (si hay más, envolverlos en un div).
- **Varios sitios** (v3, `MAX_SITIOS = 20` = el primero + 19; botón "+ Agregar sitio de instalación" en 3.1 y al final de la sección 6):
  - Sitio 1 = los campos estáticos de siempre (ids/names viejos). Los sitios extra se generan por JS (`htmlSuministroSitio`, `htmlFila21`, `htmlFila22`) o se clonan (`clonarBloqueSitio`, bloque de la sección 6) sin id/name.
  - Cada parte está dentro de un contenedor `[data-sitio="n"]` y cada campo lleva `data-campo` (lista en `CAMPOS_SITIO`). Acceso: `campoSitio(n, campo)`, `valorSitio`, `ponerValorSitio`, `cantidadSitios()`.
  - `#formularioEpec.multisitio` muestra `.solo-multisitio` (Mbps/precio por sitio, filas de totales) y `.etiqueta-sitio-inline`.
  - Por sitio: suministro, desc/imp 3.1, Mbps y precio del Mb (sigue al general salvo que se edite: `dataset.manual`), desc 3.2, dirección/localidad/provincia o extremos A/B, coordenadas, equipamiento, IPs. Comunes: cuotas, meses, 95% Percentil, techo, plan, moneda.
  - `validarSumaMbps()`: la suma de Mbps de los sitios tiene que ser igual a `#ancho_banda` (setCustomValidity).
  - JSON: el sitio 1 también queda en los campos planos (compatibilidad). `datos.sitios[]` = datos por sitio; `calculado.sitios[]` = `{sitio_n, cargos_unica_vez_usd, cuota_cargo_unico_usd, abono_mensual, abonos_total}`; `calculado.cantidad_sitios`. Los campos de `calculado` sin sufijo son los totales de la solicitud. Un JSON v2 se abre como un solo sitio.
  - `cargarRegistro` crea primero los sitios extra y después carga los valores.

- **Unidades: siempre Mbps, nunca Gbps** (es parte de la estandarización), con separador de miles (`6.000 Mbps`).

## Excel

- Lee la carpeta sincronizada con ruta **relativa** a `C:\Users\<usuario>` (celda `RutaCarpeta`, Inicio!B4), así funciona en cualquier PC. La opción SharePoint (B5/B6) **no funciona en Excel 2016** (error AADSTS50011).
- Solo se actualiza desde Excel de escritorio (no web).
- `SolicitudesBase` arma **una fila por sitio** (`Record.Combine` de generales + `sitio_n` + `datos.sitios{i}` + `calculado.sitios{i}`), deduplica por (`id_solicitud`, `sitio_n`) y agrega los totales de la solicitud en columnas aparte (`cantidad_sitios`, `ancho_banda_total`, `abono_mensual_total`, `abonos_total_contrato`, `cargos_unica_vez_total_usd`; `valor_total_contrato_usd` es de la solicitud). Estado vigente / Historial / Sin suministro trabajan por sitio; Personas cuenta solicitudes distintas.
- `SolicitudesBase` oculta las columnas auxiliares (`tel_caracteristica`, `*_car`, `*_num`, `cuenta_n`, `contrato_n`) y muestra `condiciones_comerciales` como Estándar/Particulares.
- Regenerar la plantilla: `powershell -ExecutionPolicy Bypass -File excel\crear_base.ps1`.
- Versión para Teams: `-RutaPrueba '<ruta relativa SOLICITUDES>' -SitioFinal 'https://epeccba.sharepoint.com/sites/TELECOMUNICACIONES' -CarpetaFinal 'SOLICITUDES' -Salida <temp>`, y después copiar.
- Después de usar COM, matar los Excel huérfanos (`EXCEL.EXE` con `/automation -Embedding`), porque si no OneDrive genera conflictos.

## Despliegue (carpeta de Teams sincronizada)

`C:\Users\<usuario>\Empresa Provincial de Energia de la Provincia de Cordoba - EPEC-\TELECOMUNICACIONES - Servicios Telecomunicaciones\`
contiene `formulario.html`, `logo.png`, `logo_epecnet.png`, `Base_Solicitudes.xlsx`, la guía en PDF y `SOLICITUDES\` (los .json y .pdf reales).

- **Antes de sobrescribir**, comparar el hash del archivo de Teams con la última versión commiteada. Si alguien lo cambió, preguntar.
- No tocar `SOLICITUDES\` salvo los archivos de prueba propios.
- El Excel de Teams tiene que estar cerrado.
- Después de copiar, verificar que OneDrive lo suba: columna del Explorador "Estado de disponibilidad" (Shell.Application, `GetDetailsOf(item, 311)`) distinta de "Sincronización pendiente" y atributo `ReparsePoint`. Si se traba: reiniciar OneDrive (`OneDrive.exe /shutdown` + `/background`).
- La PC del usuario tiene Office 2016 sin actualizar (16.0.4266): con la opción de OneDrive "Usar aplicaciones de Office para sincronizar archivos de Office" el Excel quedó sin subir del 17/12 al 29/12 (OneDrive dejó de seguirlo). Esta versión de OneDrive ya no muestra la opción: se desactivó el 29/12 con `CoAuthEnabledUserSetting = false` en `%LOCALAPPDATA%\Microsoft\OneDrive\settings\Business1\global.ini` (UTF-16 sin BOM, editar con OneDrive cerrado; respaldo `global.ini.respaldo-20261229`). Si vuelve a pasar: respaldar el archivo, sacarlo de la carpeta, esperar a que OneDrive baje el de Teams y copiar encima la versión buena.

## Pruebas

- Edge headless:
  - `--dump-dom` para inyectar un `<script>` de prueba que escribe resultados en un `<pre>`;
  - `--screenshot` / `--print-to-pdf` para ver cómo se ve (el formulario, sin `--no-pdf-header-footer`, para controlar que no salgan la fecha ni la ruta; la guía, con esa opción).
- Usar `Start-Process ... -RedirectStandardOutput` y una carpeta en `%TEMP%`.
- En el HTML de prueba, sobrescribir `confirm`/`alert`.
- Contar las páginas del PDF con la regex `/Type\s*/Page[^s]`. Para ver las páginas: renderizarlas a PNG con WinRT `Windows.Data.Pdf.PdfDocument` desde PowerShell (no hay pdftoppm).
- Guía: si pasa de 10 páginas, revisar los cortes (`section` = página nueva, `section.seguida` = a continuación) y el ancho de `cap_facturacion_recorte.png`.
- No hay Python instalado.

## Convenciones

- Repositorio: worktree en la rama `Solicitudes-de-Servicio`. `main` se actualiza con `git push origin Solicitudes-de-Servicio:main` (fast-forward) solo cuando se pida.
- Mensajes de commit en español, escritos a un archivo UTF-8 **sin BOM** y commit con `git commit -F`.
- Si cambian los campos del formulario: actualizar también los `.pq` (ColumnasBase, tipos, fnNombresVisibles), la guía (y sus capturas) y el README, y volver a desplegar.

## Pendiente

- Validar el texto legal de pesos (el usuario lo está consultando).
- Control contra facturación: falta un Excel de facturación de ejemplo.
- Validación opcional del formato de coordenadas.
