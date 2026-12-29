// SolicitudesBase (solo conexión)
// Lee todos los .json de solicitudes desde:
//   A) la carpeta sincronizada con OneDrive (celda RutaCarpeta). Puede ser una ruta completa
//      (C:\... o \\servidor\...) o la ruta desde la carpeta del usuario: en ese caso se busca
//      sola en C:\Users\<usuario>\, así el mismo libro funciona en la PC de cualquiera del equipo.
//   B) un sitio de SharePoint (celdas SitioSharePoint + CarpetaSharePoint), si la carpeta está vacía.
//      Necesita Excel 2019/365 (en Excel 2016 falla el inicio de sesión con cuenta de organización).
// Una fila por SITIO de instalación de cada solicitud (las solicitudes anteriores a la v3 tienen un solo sitio),
// con los datos generales del formulario, los del sitio y los valores calculados.
// Columnas *_total / *_contrato / valor_total_contrato_usd: totales de la solicitud (no sumar entre sitios).
let
    // Valor de una celda con nombre de la hoja Inicio ("" si está vacía o no existe)
    Celda = (nombre as text) as text =>
        let
            valor = try Excel.CurrentWorkbook(){[Name = nombre]}[Content]{0}[Column1] otherwise null
        in
            if valor = null then "" else Text.Trim(Text.From(valor)),
    Sitio = Text.TrimEnd(Celda("SitioSharePoint"), "/"),
    CarpetaSP = Text.Trim(Celda("CarpetaSharePoint"), "/"),
    Ruta = Celda("RutaCarpeta"),

    // Columnas que siempre existen, aunque la carpeta esté vacía o un archivo no las tenga
    ColumnasBase = {
        "id_solicitud", "solicitud_origen", "guardado",
        "persona_n", "suministro_n", "sitio_n", "cantidad_sitios", "relev_tecnico", "instalacion", "razon_social", "cuit",
        "tipo_servicio", "tipo_solicitud", "plan_dinamico", "ancho_banda", "ancho_banda_total", "percentil_95", "techo_mbps",
        "fecha_contrato", "vigencia_desde", "vencimiento", "plazo_meses",
        "moneda_abono", "precio_mb", "abono_mensual", "abonos_total", "abono_mensual_total", "abonos_total_contrato",
        "cargos_unica_vez_usd", "cuotas_cargo_unico", "cuota_cargo_unico_usd", "cargos_unica_vez_total_usd", "valor_total_contrato_usd",
        "responsable_cuenta", "delegacion", "clasificacion_cliente",
        "iva", "domicilio", "localidad", "provincia", "codigo_postal", "telefonos",
        "correo_domicilio", "contacto_domicilio_nombre", "contacto_domicilio",
        "correo_tecnico", "contacto_tecnico_nombre", "contacto_tecnico",
        "correo_comercial", "contacto_comercial_nombre", "contacto_comercial",
        "domicilio_instalacion", "detalle_domicilio", "direccion_instalacion", "localidad_instalacion", "provincia_instalacion",
        "extremo_a_lugar", "extremo_a_localidad", "extremo_b_lugar", "extremo_b_localidad",
        "desc_21", "desc_22", "condiciones_comerciales", "archivo"
    },

    // Campos auxiliares del formulario que no se muestran (el teléfono completo ya está en su columna)
    // y campos de versiones anteriores del formulario que ya no se usan (N° Cuenta / N° Contrato)
    ColumnasOcultas = {
        "tel_caracteristica", "tel_numero",
        "contacto_domicilio_car", "contacto_domicilio_num",
        "contacto_tecnico_car", "contacto_tecnico_num",
        "contacto_comercial_car", "contacto_comercial_num",
        "cuenta_n", "contrato_n"
    },

    // Orden de columnas en el resultado
    ColumnasPrincipales = List.InsertRange(ColumnasBase, List.PositionOf(ColumnasBase, "vencimiento") + 1, {"estado_vigencia", "dias_para_vencer"}),

    ComoRegistro = (valor) => if valor is record then valor else [],

    // Arma una tabla con columnas fijas; a los registros que no tienen un campo se les pone null
    // (compatible con versiones de Excel cuyo Table.FromRecords no acepta MissingField)
    ATabla = (registros as list, columnas as list) as table =>
        #table(columnas, List.Transform(registros, each Record.FieldValues(Record.SelectFields(_, columnas, MissingField.UseNull)))),

    EsRutaCompleta = Text.StartsWith(Ruta, "\\") or Text.Middle(Ruta, 1, 1) = ":",
    Existe = (carpeta as text) as logical => try Table.RowCount(Folder.Contents(carpeta)) >= 0 otherwise false,

    // Ruta desde la carpeta del usuario: se prueba en cada perfil de C:\Users y se usa el que la tiene
    // (los perfiles de otros usuarios no se pueden leer, así que queda el de quien usa la PC)
    RutaResuelta =
        if EsRutaCompleta then Ruta
        else
            let
                Perfiles = try Table.SelectRows(Folder.Contents("C:\Users"),
                    each Record.FieldOrDefault([Attributes], "Directory", false))[Name] otherwise {},
                Encontradas = List.Select(List.Transform(Perfiles, each "C:\Users\" & _ & "\" & Text.Trim(Ruta, "\")), Existe)
            in
                if List.IsEmpty(Encontradas) then
                    error ("No se encontró la carpeta """ & Ruta & """ dentro de C:\Users\<tu usuario>. " &
                           "Verificá que la carpeta del equipo esté sincronizada con OneDrive (en Teams: Archivos > Sincronizar).")
                else Encontradas{0},

    Archivos =
        if Ruta <> "" then
            Folder.Files(RutaResuelta)
        else if Sitio <> "" then
            let
                Todos = SharePoint.Files(Sitio, [ApiVersion = 15]),
                Buscado = "/" & Text.Lower(CarpetaSP) & "/"
            in
                // Solo la carpeta indicada (y sus subcarpetas); si no se indica carpeta, todo el sitio
                Table.SelectRows(Todos, each CarpetaSP = "" or Text.Contains(Text.Lower([Folder Path]), Buscado))
        else
            error "Completá en la hoja Inicio la carpeta sincronizada (opción A) o el sitio de SharePoint (opción B).",
    SoloJson = Table.SelectRows(Archivos, each Text.Lower([Extension]) = ".json"),
    ConRegistro = Table.AddColumn(SoloJson, "Registro", each try Json.Document([Content], 65001) otherwise null),
    Validos = Table.SelectRows(ConRegistro, each [Registro] is record and Record.FieldOrDefault([Registro], "tipo_registro", "") = "solicitud_servicio"),

    ComoLista = (valor) => if valor is list then List.Transform(valor, ComoRegistro) else {},

    // Cada archivo da una fila por sitio: datos generales + datos del sitio + cálculos del sitio
    Filas = Table.AddColumn(Validos, "Filas", each
        let
            reg = [Registro],
            datos = ComoRegistro(Record.FieldOrDefault(reg, "datos", null)),
            calc = ComoRegistro(Record.FieldOrDefault(reg, "calculado", null)),
            sitiosDatos = ComoLista(Record.FieldOrDefault(datos, "sitios", null)),
            sitiosCalc = ComoLista(Record.FieldOrDefault(calc, "sitios", null)),
            cantidad = List.Max({1, List.Count(sitiosDatos)}),
            generales = Record.Combine({
                [
                    id_solicitud = Record.FieldOrDefault(reg, "id_solicitud", null),
                    solicitud_origen = Record.FieldOrDefault(reg, "solicitud_origen", null),
                    guardado = Record.FieldOrDefault(reg, "guardado", null),
                    archivo = [Name]
                ],
                Record.RemoveFields(datos, {"sitios"}, MissingField.Ignore),
                Record.RemoveFields(calc, {"sitios"}, MissingField.Ignore),
                // Totales de la solicitud (en cada fila, las columnas sin "_total" son las del sitio)
                [
                    cantidad_sitios = cantidad,
                    ancho_banda_total = Record.FieldOrDefault(datos, "ancho_banda", null),
                    abono_mensual_total = Record.FieldOrDefault(calc, "abono_mensual", null),
                    abonos_total_contrato = Record.FieldOrDefault(calc, "abonos_total", null),
                    cargos_unica_vez_total_usd = Record.FieldOrDefault(calc, "cargos_unica_vez_usd", null)
                ]
            })
        in
            List.Transform({0 .. cantidad - 1}, (i) => Record.Combine({
                generales,
                [sitio_n = i + 1],
                if i < List.Count(sitiosDatos) then sitiosDatos{i} else [],
                if i < List.Count(sitiosCalc) then sitiosCalc{i} else []
            }))
    ),
    ListaFilas = List.Combine(Filas[Filas]),
    Columnas = List.RemoveItems(List.Distinct(ColumnasBase & List.Combine(List.Transform(ListaFilas, Record.FieldNames))), ColumnasOcultas),
    Tabla = ATabla(ListaFilas, Columnas),

    // Si el mismo N° de solicitud está en más de un archivo (ej. una copia descargada dos veces),
    // se queda la versión guardada más recientemente
    Agrupado = Table.Group(Tabla, {"id_solicitud", "sitio_n"}, {{"Ultima", each Table.Max(_, "guardado"), type record}}),
    SinDuplicados = ATabla(Agrupado[Ultima], Columnas),

    ConTipos = Table.TransformColumnTypes(SinDuplicados, {
        {"id_solicitud", type text}, {"solicitud_origen", type text},
        {"persona_n", type text}, {"suministro_n", type text}, {"sitio_n", Int64.Type}, {"cantidad_sitios", Int64.Type}, {"ancho_banda_total", Int64.Type}, {"relev_tecnico", type text}, {"instalacion", type text},
        {"ancho_banda", Int64.Type}, {"percentil_95", type text}, {"techo_mbps", Int64.Type}, {"plazo_meses", Int64.Type}, {"cuotas_cargo_unico", Int64.Type},
        {"precio_mb", type number}, {"abono_mensual", type number}, {"abonos_total", type number},
        {"cargos_unica_vez_usd", type number}, {"cuota_cargo_unico_usd", type number}, {"valor_total_contrato_usd", type number},
        {"abono_mensual_total", type number}, {"abonos_total_contrato", type number}, {"cargos_unica_vez_total_usd", type number},
        {"fecha_contrato", type date}, {"vigencia_desde", type date}, {"vencimiento", type date}
    }, "en-US"),

    // "guardado" viene en hora UTC: se pasa a hora local
    GuardadoLocal = Table.TransformColumns(ConTipos, {{"guardado",
        each if _ = null then null else DateTime.From(DateTimeZone.ToLocal(DateTimeZone.FromText(_))), type datetime},
        // Las condiciones editadas se guardan como HTML: en la base solo se indica si son las estándar
        {"condiciones_comerciales", each if _ = null or _ = "" then "Estándar" else "Particulares", type text}}),

    Hoy = Date.From(DateTime.LocalNow()),
    ConEstado = Table.AddColumn(GuardadoLocal, "estado_vigencia",
        each if [vencimiento] = null then null else if [vencimiento] < Hoy then "Vencido" else "Vigente", type text),
    ConDias = Table.AddColumn(ConEstado, "dias_para_vencer",
        each if [vencimiento] = null then null else Duration.Days([vencimiento] - Hoy), Int64.Type),

    Ordenada = Table.ReorderColumns(ConDias, List.Distinct(ColumnasPrincipales & Table.ColumnNames(ConDias))),
    Resultado = Table.Sort(Ordenada, {
        {"persona_n", Order.Ascending}, {"suministro_n", Order.Ascending}, {"sitio_n", Order.Ascending},
        {"fecha_contrato", Order.Ascending}, {"guardado", Order.Ascending}
    })
in
    Resultado
