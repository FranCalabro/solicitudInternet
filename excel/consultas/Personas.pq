// Personas (hoja "Personas")
// Una fila por N° de Persona con los datos de la última solicitud guardada.
let
    Fuente = SolicitudesBase,
    ConPersona = Table.SelectRows(Fuente, each [persona_n] <> null and Text.Trim([persona_n]) <> ""),

    Agrupado = Table.Group(ConPersona, {"persona_n"}, {
        {"Ultima", each Table.Last(Table.Sort(_, {{"guardado", Order.Ascending}})), type record},
        {"cantidad_suministros", each List.Count(List.Distinct(List.RemoveNulls([suministro_n]))), Int64.Type},
        {"cantidad_solicitudes", each List.Count(List.Distinct([id_solicitud])), Int64.Type}   // una solicitud puede tener varios sitios (filas)
    }),

    Campos = {
        "razon_social", "cuit", "clasificacion_cliente", "iva",
        "domicilio", "localidad", "provincia", "telefonos",
        "correo_domicilio", "contacto_domicilio_nombre", "contacto_domicilio",
        "correo_tecnico", "contacto_tecnico_nombre", "contacto_tecnico",
        "correo_comercial", "contacto_comercial_nombre", "contacto_comercial", "responsable_cuenta"
    },
    Expandido = Table.ExpandRecordColumn(Agrupado, "Ultima", Campos),
    ConTipos = Table.TransformColumnTypes(Expandido,
        List.Transform(Campos, each {_, Type.TableColumn(Value.Type(Fuente), _)})),

    Ordenada = Table.ReorderColumns(ConTipos, {"persona_n"} & Campos & {"cantidad_suministros", "cantidad_solicitudes"}),
    Resultado = Table.Sort(Ordenada, {{"razon_social", Order.Ascending}})
in
    fnNombresVisibles(Resultado)
