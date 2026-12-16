// EstadoVigente (hoja "Estado vigente")
// Una fila por suministro con su último movimiento (alta, renovación, up grade o down grade).
// Los más próximos a vencer aparecen primero.
let
    Fuente = SolicitudesBase,
    ConSuministro = Table.SelectRows(Fuente, each [suministro_n] <> null and Text.Trim([suministro_n]) <> ""),

    Agrupado = Table.Group(ConSuministro, {"suministro_n"}, {
        {"Ultima", each Table.Last(Table.Sort(_, {{"fecha_contrato", Order.Ascending}, {"guardado", Order.Ascending}})), type record},
        {"cantidad_movimientos", each Table.RowCount(_), Int64.Type}
    }),

    Campos = {
        "persona_n", "razon_social", "tipo_servicio", "tipo_solicitud", "plan_dinamico",
        "ancho_banda", "percentil_95", "techo_mbps", "moneda_abono", "abono_mensual",
        "cuotas_cargo_unico", "cuota_cargo_unico_usd",
        "vigencia_desde", "vencimiento", "estado_vigencia", "dias_para_vencer",
        "direccion_instalacion", "localidad_instalacion", "responsable_cuenta", "id_solicitud", "sitio_n"
    },
    Expandido = Table.ExpandRecordColumn(Agrupado, "Ultima", Campos),

    // Recuperar los tipos de dato originales (fechas, números)
    ConTipos = Table.TransformColumnTypes(Expandido,
        List.Transform(Campos, each {_, Type.TableColumn(Value.Type(Fuente), _)})),

    Ordenada = Table.ReorderColumns(ConTipos, {"persona_n", "suministro_n"} & List.RemoveItems(Campos, {"persona_n"}) & {"cantidad_movimientos"}),
    Resultado = Table.Sort(Ordenada, {{"dias_para_vencer", Order.Ascending}, {"persona_n", Order.Ascending}})
in
    fnNombresVisibles(Resultado)
