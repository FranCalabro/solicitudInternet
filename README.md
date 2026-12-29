# Solicitudes de Servicio

Estandarización de las solicitudes de servicio (Internet Dedicado, Internet Dinámico y Transporte de Datos) y base de datos para su seguimiento.

## Formulario (`formulario.html`)

Se abre con Edge o Chrome. Cada solicitud se guarda como un archivo `.json` en la carpeta de Teams (sincronizada con OneDrive) y se puede exportar a PDF para las firmas.

- **Guardar solicitud**: valida los campos y guarda el `.json`. Luego ofrece exportar el PDF con el mismo nombre. El nombre sugerido es `Solicitud de Servicio <servicio> - <tipo de solicitud> - <razón social> - <Mbps> Mbps - <MMAAAA>` (mes y año de la fecha de contrato, ej. `122026`). Por el límite de largo de ruta de Windows, si el nombre no entra se recorta la razón social.
- Persona N° y Suministro N° son opcionales: se completan después, cuando se asigna el suministro. Relev. Técnico, Instalación, Domicilio y Equipamiento U.M. (sección 6), coordenadas, los emails del referente técnico y del comercial, y el nombre y el teléfono de contacto de cada email también son opcionales.
- Importes (precio del Mb, instalación) siempre con centavos (`1` → `1,00`); la moneda predeterminada del abono es u$s. Con 0 cuotas o importe 0, el cargo por única vez queda en 0,00. La sección 3.3 se completa sola con 3.1 y 3.2.
- Razón social y domicilios se guardan en mayúsculas.
- **Condiciones comerciales**: texto estándar según la moneda (el Cargo de Habilitación solo en Nuevo Cliente / Nuevo Producto; con 2 o 3 cuotas se agrega la condición de pago con seña del 30%; con 95% Percentil, cómo se calcula el Cargo Mensual); se puede editar para casos particulares (se guarda en `datos.condiciones_comerciales`, `null` = estándar; en el Excel figura como Estándar/Particulares). "Restaurar texto estándar" lo vuelve al original.
- **Descripción de 3.1**: texto estándar según servicio y tipo de solicitud; se puede editar para casos particulares, por sitio (desde ahí no se actualiza sola). "Restaurar texto estándar" la vuelve al original. La de 3.2 no se edita.
- **95% Percentil**: en Internet Dedicado (cualquier tipo de solicitud) se pregunta si lo admite. Con Sí se pide el techo en Mbps, cambian la descripción de 3.2 y las condiciones comerciales, y en 3.2 se muestra el importe unitario del Mbps; con No, la descripción es "Abono mensual Servicio Internet <Mbps> Mbps".
- **Varios sitios de instalación**: el botón "+ Agregar sitio de instalación" (en 3.1 y al final de la sección 6) suma hasta 20 sitios por solicitud (el primero + 19). Cada sitio tiene su N° de Suministro, su fila en 3.1 (descripción e importe de instalación), su fila en 3.2 (Mbps y precio del Mb, que viene del general y se puede cambiar) y su dirección (o extremos A/B en Transporte de Datos), equipamiento e IPs. Las cuotas y los meses son comunes. La suma de los Mbps de los sitios tiene que ser igual al Ancho de Banda Contratado. Los totales de 3.1, 3.2 y 3.3 suman todos los sitios.
- **Abrir solicitud…**: carga un `.json` guardado (por ejemplo, para completar el N° de Suministro).
- **Realizar renovación**: con una solicitud abierta, crea una nueva (Renovación, Up Grade o Down Grade) con los mismos datos, la fecha de hoy y la instalación en 0, vinculada a la solicitud original.

## Base de datos (`excel/Base_Solicitudes.xlsx`)

Lee con Power Query todos los `.json` de la carpeta y arma estas hojas:

| Hoja | Contenido |
|---|---|
| Estado vigente | Un renglón por suministro con su último movimiento y su vencimiento |
| Personas | Datos de cada N° de Persona y cantidad de suministros |
| Historial solicitudes | Todas las solicitudes de cada suministro (una fila por sitio de instalación, con los totales de la solicitud en columnas aparte) |
| Sin suministro | Sitios de instalación a los que falta cargar el N° de Suministro |

Guía de uso para el equipo (instalación, carga, edición, renovaciones y base): `docs/Guía de uso - Solicitudes de Servicio.pdf`. Se genera desde `docs/guia/guia.html` imprimiendo a PDF con Edge.

Uso: **Datos > Actualizar todo** desde Excel de escritorio (en Excel Online / Teams no se puede actualizar).

- **Opción A (la que se usa):** la carpeta `SOLICITUDES` sincronizada con OneDrive. En la hoja **Inicio** se escribe la ruta desde la carpeta del usuario (`Empresa Provincial de Energia de la Provincia de Cordoba - EPEC-\TELECOMUNICACIONES - Servicios Telecomunicaciones\SOLICITUDES`) y el Excel la busca sola en `C:\Users\<usuario>`, así funciona en cualquier PC del equipo sin cambiar nada. También acepta una ruta completa.
- **Opción B:** leer directo del sitio de SharePoint (solo si la celda de la opción A está vacía). Necesita Excel 2019/365: en Excel 2016 el inicio de sesión con cuenta de organización falla (error `AADSTS50011`).

Las consultas están en `excel/consultas/*.pq`. Para regenerar el libro después de modificarlas:

```
powershell -ExecutionPolicy Bypass -File excel\crear_base.ps1
```
