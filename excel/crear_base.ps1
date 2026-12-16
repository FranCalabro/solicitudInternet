<#
  Crea Base_Solicitudes.xlsx con las consultas de Power Query de la carpeta "consultas".
  Necesita Excel instalado (2016 o posterior).

  Uso (desde la carpeta del proyecto):
    powershell -ExecutionPolicy Bypass -File excel\crear_base.ps1
    powershell -ExecutionPolicy Bypass -File excel\crear_base.ps1 -RutaPrueba "C:\carpeta\con\json" -Salida "C:\temp\prueba.xlsx"
#>
param(
    [string]$Salida = (Join-Path $PSScriptRoot 'Base_Solicitudes.xlsx'),
    # Carpeta con .json para la primera actualización (vacío = una carpeta vacía temporal)
    [string]$RutaPrueba = '',
    # Valor que queda en la celda de la carpeta sincronizada (opción A) al guardar el libro.
    # Ruta desde la carpeta del usuario (se busca sola en C:\Users\<usuario>) o ruta completa.
    [string]$RutaFinal = 'Empresa Provincial de Energia de la Provincia de Cordoba - EPEC-\TELECOMUNICACIONES - Servicios Telecomunicaciones\SOLICITUDES',
    # Sitio y carpeta de SharePoint (opción B) que quedan cargados al guardar el libro
    [string]$SitioFinal = '',
    [string]$CarpetaFinal = '',
    # Si se indica, al terminar muestra las primeras filas de cada hoja (para pruebas)
    [switch]$MostrarResultado
)
$ErrorActionPreference = 'Stop'
$carpetaConsultas = Join-Path $PSScriptRoot 'consultas'

# Orden de creación: primero las que usan las demás. Sin hoja = solo conexión.
$definiciones = @(
    @{ Nombre = 'fnNombresVisibles'; Hoja = '' },
    @{ Nombre = 'SolicitudesBase';   Hoja = '' },
    @{ Nombre = 'EstadoVigente';     Hoja = 'Estado vigente'; Tabla = 'tblEstadoVigente' },
    @{ Nombre = 'Personas';          Hoja = 'Personas';       Tabla = 'tblPersonas' },
    @{ Nombre = 'Historial';         Hoja = 'Historial solicitudes'; Tabla = 'tblHistorial' },   # "Historial" solo es un nombre reservado en Excel
    @{ Nombre = 'SinSuministro';     Hoja = 'Sin suministro'; Tabla = 'tblSinSuministro' }
)

# Colores (Excel usa BGR)
$rojoFondo = 13551615;  $rojoLetra = 393372
$amarilloFondo = 10284031; $amarilloLetra = 22428
$verdeFondo = 13561798; $verdeLetra = 24832

function Get-LetraColumna([int]$n) {
    $s = ''
    while ($n -gt 0) { $r = ($n - 1) % 26; $s = [char](65 + $r) + $s; $n = [math]::Floor(($n - 1) / 26) }
    return $s
}

# Formatos en el idioma de Excel instalado (desde PowerShell, NumberFormat se interpreta con la
# configuración regional, así que se arman con los separadores y códigos que informa Excel)
function Get-Formatos($xl) {
    $dec = $xl.International(3);  $mil = $xl.International(4)          # separador decimal / de miles
    $a = $xl.International(19); $m = $xl.International(20); $d = $xl.International(21)
    $h = $xl.International(22); $mi = $xl.International(23)
    $fecha = "$d$d/$m$m/$a$a$a$a"
    return @{
        Fecha     = $fecha
        FechaHora = "$fecha $h$h`:$mi$mi"
        Moneda    = "#$($mil)##0$($dec)00"
        Entero    = "#$($mil)##0"
    }
}

function Set-FormatoHoja($xl, $ws, $lo, $fmt) {
    $anchosMinimos = @{}
    $i = 0
    foreach ($col in $lo.ListColumns) {
        $i++
        $n = $col.Name
        # Columna entera: cubre las filas actuales y las que se agreguen al actualizar
        $celdas = $ws.Columns.Item($i)
        if ($n -in @('Fecha contrato', 'Vigencia desde', 'Vencimiento')) { $celdas.NumberFormatLocal = $fmt.Fecha; $anchosMinimos[$i] = 12 }
        elseif ($n -eq 'Guardado') { $celdas.NumberFormatLocal = $fmt.FechaHora; $anchosMinimos[$i] = 17 }
        elseif ($n -match 'Abono mensual|Total abonos|Instalación \(u\$s\)|Instalación total|Cuota instalación|Valor total|Precio Mb|Importe') { $celdas.NumberFormatLocal = $fmt.Moneda; $anchosMinimos[$i] = 14 }
        elseif ($n -match 'Ancho de banda|Techo') { $celdas.NumberFormatLocal = $fmt.Entero }

        # Ancho para columnas de texto (el libro se arma vacío, así que no se puede ajustar al contenido)
        $anchoTexto = 0
        if ($n -match '^Descripción|^Archivo') { $anchoTexto = 45 }
        elseif ($n -match 'Razón social|Email|Domicilio electrónico') { $anchoTexto = 32 }
        elseif ($n -match 'N° Solicitud|Solicitud de origen|Dirección|Extremo|Domicilio|Autorizado') { $anchoTexto = 27 }
        elseif ($n -match 'Responsable|Servicio|Detalle|Coordenadas') { $anchoTexto = 22 }
        elseif ($n -match 'Localidad|Tipo de solicitud|Tipo de sitio|Teléfono|Equipamiento|Clasificación') { $anchoTexto = 18 }
        elseif ($n -match 'CUIT|Provincia') { $anchoTexto = 15 }
        if ($anchoTexto -gt 0) { $anchosMinimos[$i] = $anchoTexto }

        $letra = Get-LetraColumna $i
        $rango = $ws.Range("$($letra)2:$($letra)20000")
        if ($n -eq 'Estado') {
            $fc = $rango.FormatConditions.Add(1, 3, '="Vencido"'); $fc.Interior.Color = $rojoFondo; $fc.Font.Color = $rojoLetra
            $fc = $rango.FormatConditions.Add(1, 3, '="Vigente"'); $fc.Interior.Color = $verdeFondo; $fc.Font.Color = $verdeLetra
        }
        elseif ($n -eq 'Días para vencer') {
            $fc = $rango.FormatConditions.Add(1, 1, '=0', '=60'); $fc.Interior.Color = $amarilloFondo; $fc.Font.Color = $amarilloLetra
        }
    }
    $ws.Columns.AutoFit() | Out-Null
    for ($c = 1; $c -le $lo.ListColumns.Count; $c++) {
        $columna = $ws.Columns.Item($c)
        $minimo = 10
        if ($anchosMinimos.ContainsKey($c)) { $minimo = $anchosMinimos[$c] }
        if ($columna.ColumnWidth -gt 45) { $columna.ColumnWidth = 45 }
        if ($columna.ColumnWidth -lt $minimo) { $columna.ColumnWidth = $minimo }
    }
    $ws.Activate()
    $xl.ActiveWindow.SplitRow = 1
    $xl.ActiveWindow.SplitColumn = 0
    $xl.ActiveWindow.FreezePanes = $true
}

function Write-HojaInicio($ini) {
    $ini.Name = 'Inicio'
    $ini.Range('A1').Value2 = 'Base de Solicitudes de Servicio'
    $ini.Range('A1').Font.Size = 16
    $ini.Range('A1').Font.Bold = $true
    $ini.Range('A1').Font.Color = 3297551   # verde #0f5132
    $ini.Range('A2').Value2 = 'Departamento Servicios de Telecomunicaciones'

    # Celdas de configuración (amarillas): B4 carpeta sincronizada, B5 sitio de SharePoint, B6 carpeta del sitio
    $ini.Range('A4').Value2 = 'A) Carpeta sincronizada:'
    $ini.Range('A5').Value2 = 'B) Sitio de SharePoint:'
    $ini.Range('A6').Value2 = '     Carpeta del sitio:'
    $ini.Range('A4:A6').Font.Bold = $true
    $ini.Range('B4:B6').Interior.Color = 10092543   # amarillo claro
    $ini.Range('B4:B6').Borders.LineStyle = 1
    $ini.Range('B4:B6').NumberFormat = '@'          # texto
    $ini.Range('A7').Value2 = ''
    $ini.Range('B7').Value2 = 'Se usa la opción A. La opción B (SharePoint) solo se usa si la carpeta de la opción A está vacía, y necesita Excel 2019 o 365.'
    $ini.Range('B7').Font.Italic = $true
    $ini.Range('B7').Font.Color = 8421504          # gris

    $filas = @(
        @('Cómo usar', ''),
        @("'1.", 'Tené sincronizada en tu PC la carpeta del equipo (en Teams: Archivos > Sincronizar). Es la misma desde donde se abre el formulario.'),
        @("'2.", 'Abrí este Excel con Excel de escritorio (el de la PC). Excel en el navegador o en Teams no puede actualizar los datos.'),
        @("'3.", 'Datos > Actualizar todo. Repetilo cada vez que quieras ver las solicitudes nuevas.'),
        @('', 'La carpeta de la opción A se escribe desde la carpeta del usuario: el Excel la busca sola en C:\Users\<usuario>, así funciona en la PC de cualquiera del equipo sin cambiar nada. También acepta una ruta completa (C:\... o \\servidor\...).'),
        @('', ''),
        @('Cargar solicitudes', ''),
        @('', 'Guardá el .json desde el formulario en la carpeta SOLICITUDES. Si una solicitud se corrige, guardala sobre el mismo archivo.'),
        @('', ''),
        @('Hojas', ''),
        @('Estado vigente', 'Un renglón por suministro con su último movimiento. Los más próximos a vencer aparecen arriba (amarillo: vence en 60 días o menos).'),
        @('Personas', 'Datos de cada N° de Persona (de su última solicitud) y cuántos suministros tiene.'),
        @('Historial solicitudes', 'Todas las solicitudes: altas, renovaciones, up grades y down grades de cada suministro.'),
        @('Sin suministro', 'Solicitudes a las que falta cargar el N° de Suministro. Se completa abriendo el .json con el formulario y guardando.'),
        @('', ''),
        @('Importante', 'No escribas a mano en las hojas de datos: se reescriben al actualizar. Para corregir algo, abrí la solicitud con el formulario y guardala de nuevo.')
    )
    $fila = 9
    foreach ($f in $filas) {
        $ini.Range("A$fila").Value2 = $f[0]
        $ini.Range("B$fila").Value2 = $f[1]
        if ($f[1] -eq '' -or $f[0] -in @('Importante')) { $ini.Range("A$fila").Font.Bold = $true }
        $fila++
    }
    $ini.Columns.Item(1).ColumnWidth = 26
    $ini.Columns.Item(2).ColumnWidth = 110
    $ini.Range('B9:B40').WrapText = $true
    $ini.Range('A9:B40').VerticalAlignment = -4160   # arriba
}

$carpetaTemporal = $null
if (-not $RutaPrueba) {
    $carpetaTemporal = Join-Path ([IO.Path]::GetTempPath()) ('solicitudes_vacia_' + [guid]::NewGuid())
    New-Item -ItemType Directory $carpetaTemporal | Out-Null
    $RutaPrueba = $carpetaTemporal
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $null
try {
    $wb = $xl.Workbooks.Add()
    while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }

    $ini = $wb.Worksheets.Item(1)
    Write-HojaInicio $ini
    $wb.Names.Add('RutaCarpeta', '=Inicio!$B$4') | Out-Null
    $wb.Names.Add('SitioSharePoint', '=Inicio!$B$5') | Out-Null
    $wb.Names.Add('CarpetaSharePoint', '=Inicio!$B$6') | Out-Null
    $ini.Range('B4').Value2 = $RutaPrueba

    # Equivale a "Ignorar niveles de privacidad": la ruta sale de una celda y se usa para leer la carpeta
    $wb.Queries.FastCombine = $true

    foreach ($d in $definiciones) {
        $m = Get-Content -Raw -Encoding UTF8 (Join-Path $carpetaConsultas ($d.Nombre + '.pq'))
        $wb.Queries.Add($d.Nombre, $m) | Out-Null
    }

    $formatos = Get-Formatos $xl
    $falta = [Type]::Missing
    foreach ($d in ($definiciones | Where-Object { $_.Hoja })) {
        $ws = $wb.Worksheets.Add($falta, $wb.Worksheets.Item($wb.Worksheets.Count))
        $ws.Name = $d.Hoja
        $conexion = "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=`$Workbook`$;Location=$($d.Nombre);Extended Properties=`"`""
        $lo = $ws.ListObjects.Add(0, $conexion, $falta, $falta, $ws.Range('A1'))
        $lo.Name = $d.Tabla
        $lo.TableStyle = 'TableStyleMedium7'
        $qt = $lo.QueryTable
        $qt.CommandType = 2   # xlCmdSql
        $qt.CommandText = "SELECT * FROM [$($d.Nombre)]"
        $qt.BackgroundQuery = $false
        $qt.PreserveFormatting = $true    # al actualizar, mantener los formatos de número y fecha
        $qt.AdjustColumnWidth = $false    # no cambiar el ancho de las columnas en cada actualización
        $qt.Refresh($false) | Out-Null
        Write-Host ("{0,-16} {1,4} filas, {2,3} columnas" -f $d.Hoja, $lo.ListRows.Count, $lo.ListColumns.Count)

        if ($MostrarResultado) {
            $valores = $lo.Range.Value2
            $filas = [math]::Min($valores.GetLength(0), 8)
            for ($r = 1; $r -le $filas; $r++) {
                $celdas = for ($c = 1; $c -le [math]::Min($valores.GetLength(1), 14); $c++) { [string]$valores[$r, $c] }
                Write-Host ('   ' + ($celdas -join ' | '))
            }
        }
    }

    # Formatos al final, con todas las tablas ya cargadas
    foreach ($d in ($definiciones | Where-Object { $_.Hoja })) {
        $ws = $wb.Worksheets.Item($d.Hoja)
        Set-FormatoHoja $xl $ws $ws.ListObjects.Item($d.Tabla) $formatos
    }

    $ini.Range('B4').Value2 = $RutaFinal
    $ini.Range('B5').Value2 = $SitioFinal
    $ini.Range('B6').Value2 = $CarpetaFinal
    $ini.Activate()
    $ini.Range('B4').Select() | Out-Null

    if (Test-Path $Salida) { Remove-Item $Salida -Force }
    $wb.SaveAs($Salida, 51)   # .xlsx
    Write-Host "Guardado: $Salida"
}
finally {
    if ($wb) { $wb.Close($false) }
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if ($carpetaTemporal) { Remove-Item $carpetaTemporal -Recurse -Force -ErrorAction SilentlyContinue }
}
