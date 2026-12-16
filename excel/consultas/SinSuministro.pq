// SinSuministro (hoja "Sin suministro")
// Sitios de instalación a los que todavía no se les cargó el N° de Suministro (una fila por sitio).
// Para completarlo: abrir el .json con el formulario, cargar el N° y guardar.
let
    Fuente = SolicitudesBase,
    Filtrado = Table.SelectRows(Fuente, each [suministro_n] = null or Text.Trim([suministro_n]) = ""),
    Columnas = Table.SelectColumns(Filtrado, {
        "id_solicitud", "sitio_n", "fecha_contrato", "persona_n", "razon_social", "direccion_instalacion", "extremo_a_lugar",
        "tipo_servicio", "tipo_solicitud", "responsable_cuenta", "archivo"
    }),
    Resultado = Table.Sort(Columnas, {{"fecha_contrato", Order.Ascending}})
in
    fnNombresVisibles(Resultado)
