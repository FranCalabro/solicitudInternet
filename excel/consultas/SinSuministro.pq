// SinSuministro (hoja "Sin suministro")
// Solicitudes a las que todavía no se les cargó el N° de Suministro.
// Para completarlo: abrir el .json con el formulario, cargar el N° y guardar.
let
    Fuente = SolicitudesBase,
    Filtrado = Table.SelectRows(Fuente, each [suministro_n] = null or Text.Trim([suministro_n]) = ""),
    Columnas = Table.SelectColumns(Filtrado, {
        "id_solicitud", "fecha_contrato", "persona_n", "razon_social",
        "tipo_servicio", "tipo_solicitud", "responsable_cuenta", "archivo"
    }),
    Resultado = Table.Sort(Columnas, {{"fecha_contrato", Order.Ascending}})
in
    fnNombresVisibles(Resultado)
