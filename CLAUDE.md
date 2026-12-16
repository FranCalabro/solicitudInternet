# Contexto del proyecto (leer esto primero; no hace falta releer todo el código)

EPEC S.A.U. – Depto. Servicios de Telecomunicaciones. Estandarizar las **Solicitudes de Servicio**
(Internet Dedicado, Internet Dinámico, Transporte de Datos): un formulario único → un `.json` + `.pdf`
por solicitud en la carpeta de Teams → base en Excel (Power Query) con historial por N° Persona + N° Suministro.
Objetivo a futuro: comparar contra facturación ("neto"). El usuario escribe en español rioplatense.

## Archivos

| Archivo | Qué es |
|---|---|
| `formulario.html` | Formulario autocontenido (HTML+CSS+JS). Se abre con Edge desde la carpeta sincronizada. Usa `logo.png`. |
| `excel/consultas/*.pq` | Consultas M: `SolicitudesBase` (lee los .json), `fnNombresVisibles` (nombres de columnas), `EstadoVigente`, `Personas`, `Historial`, `SinSuministro`. |
| `excel/crear_base.ps1` | Arma `Base_Solicitudes.xlsx` por COM a partir de los .pq. Debe quedar en UTF-8 **con BOM**. |
| `docs/guia/guia.html` + `cap_*.png` | Guía de uso; el PDF (`docs/Guía de uso - Solicitudes de Servicio.pdf`, 10 páginas) se imprime desde acá con Edge. |
| `README.md` | Documentación de uso. |

## Formulario: comportamiento clave (versión de formato JSON = 2)

- JSON: `{tipo_registro:'solicitud_servicio', version_formato, id_solicitud 'SOL-AAAAMMDD-HHMMSS-XXX', solicitud_origen, guardado (UTC ISO), datos, calculado}`.
- Nombre de archivo: `Solicitud de Servicio <servicio> - <tipo solicitud> - <RAZÓN SOCIAL> - <Mbps> Mbps - <Mes Año>`.
- Guardar/abrir con File System Access API (`id:'solicitudes'`), con descarga como alternativa. PDF = `window.print()` con `document.title` = nombre.
- **Realizar renovación**: copia la solicitud abierta en una nueva (`solicitud_origen` = la original), con fecha de hoy, tipo sin elegir e instalación 0,00.
- Opcionales: Relev. Técnico, Instalación, Persona N°, Suministro N°, coordenadas, teléfonos de contacto de los 3 emails (`contacto_domicilio/tecnico/comercial`, mismo formato que el teléfono: característica + número = 10 dígitos). Cuenta N° y Contrato N° **se eliminaron**.
- Importes (`precio_mb` hasta 4 decimales, `imp_21`): `type=text`, `parsearNumero` (formato es-AR) y se muestran con centavos (`1` → `1,00`); se guardan como número. Moneda por defecto: u$s.
- 3.1: cuotas 0–3; con 0 cuotas el importe pasa a 0,00 y se bloquea. 3.3 se calcula sola desde 3.1 y 3.2. Instalación siempre en u$s; el abono en la moneda elegida.
- Clase `.mayusculas` (razón social, domicilio, dirección de instalación, extremos A/B, detalle del sitio): se pasa a mayúsculas al escribir y al guardar.
- **Condiciones Comerciales** (`#condiciones_comerciales`, contenteditable): texto estándar generado por `textoCondicionesEstandar(op)` según:
  - la moneda (textos de Precios/Facturación distintos para USD y ARS);
  - **Cargo de Habilitación**: solo en Nuevo Cliente / Nuevo Producto;
  - **Condición de pago**: 3 cuotas = seña 30% + saldo 70% en 2 cuotas con los dos primeros abonos; 2 cuotas = seña 30% + saldo 70% en 1 cuota con el primer abono.
  - Si se edita a mano queda `dataset.manual`, ya no se regenera y se guarda sanitizado en `datos.condiciones_comerciales` (`null` = estándar). "Restaurar texto estándar" lo vuelve atrás.
- Descripciones 3.1/3.2 automáticas según servicio + tipo (`generarDescripciones`).

## Excel

- Lee la carpeta sincronizada con ruta **relativa** a `C:\Users\<usuario>` (celda `RutaCarpeta`, Inicio!B4), así funciona en cualquier PC. La opción SharePoint (B5/B6) **no funciona en Excel 2016** (error AADSTS50011).
- Solo se actualiza desde Excel de escritorio (no web).
- `SolicitudesBase` oculta las columnas auxiliares (`tel_caracteristica`, `*_car`, `*_num`, `cuenta_n`, `contrato_n`) y muestra `condiciones_comerciales` como Estándar/Particulares.
- Regenerar la plantilla: `powershell -ExecutionPolicy Bypass -File excel\crear_base.ps1`.
- Versión para Teams: `-RutaPrueba '<ruta relativa SOLICITUDES>' -SitioFinal 'https://epeccba.sharepoint.com/sites/TELECOMUNICACIONES' -CarpetaFinal 'SOLICITUDES' -Salida <temp>`, y después copiar.
- Después de usar COM, matar los Excel huérfanos (`EXCEL.EXE` con `/automation -Embedding`), porque si no OneDrive genera conflictos.

## Despliegue (carpeta de Teams sincronizada)

`C:\Users\<usuario>\Empresa Provincial de Energia de la Provincia de Cordoba - EPEC-\TELECOMUNICACIONES - Servicios Telecomunicaciones\`
contiene `formulario.html`, `logo.png`, `Base_Solicitudes.xlsx`, la guía en PDF y `SOLICITUDES\` (los .json y .pdf reales).

- **Antes de sobrescribir**, comparar el hash del archivo de Teams con la última versión commiteada. Si alguien lo cambió, preguntar.
- No tocar `SOLICITUDES\` salvo los archivos de prueba propios.
- El Excel de Teams tiene que estar cerrado.

## Pruebas

- Edge headless:
  - `--dump-dom` para inyectar un `<script>` de prueba que escribe resultados en un `<pre>`;
  - `--screenshot` / `--print-to-pdf --no-pdf-header-footer` para ver cómo se ve.
- Usar `Start-Process ... -RedirectStandardOutput` y una carpeta en `%TEMP%`.
- En el HTML de prueba, sobrescribir `confirm`/`alert`.
- Contar las páginas del PDF con la regex `/Type\s*/Page[^s]`.
- No hay Python instalado.

## Convenciones

- Repositorio: worktree en la rama `Solicitudes-de-Servicio`. `main` se actualiza con `git push origin Solicitudes-de-Servicio:main` (fast-forward) solo cuando se pida.
- Mensajes de commit en español, escritos a un archivo UTF-8 **sin BOM** y commit con `git commit -F`.
- Si cambian los campos del formulario: actualizar también los `.pq` (ColumnasBase, tipos, fnNombresVisibles), la guía (y sus capturas) y el README, y volver a desplegar.

## Pendiente

- Validar el texto legal de pesos (el usuario lo está consultando).
- Control contra facturación: falta un Excel de facturación de ejemplo.
- Validación opcional del formato de coordenadas.
