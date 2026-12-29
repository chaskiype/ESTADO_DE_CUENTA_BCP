
Option Explicit

'====================================================================
' Modulo      : mod_ImportadorEstadosCuenta
' Proposito   : Importar estados de cuenta en PDF y verificar saldos.
' Dependencias: Excel para Windows 365/2021+ (Power Query),
'               VBScript.RegExp y Scripting.Dictionary (enlace tardio).
' Autor/Fecha : [chaskiy.pe] - 29/12/2026
'====================================================================
Private Const c_CONSULTA As String = "tmpEECC"
Private Const c_MARCA_PAGINA As String = "@@PAG"
Private Const c_TOTAL_COLUMNAS As Long = 12
Private Const c_IMPORTES_RESUMEN As Long = 9
Private Const c_LARGO_MAXIMO_HOJA As Long = 31
Private Const c_PATRON_MOVIMIENTO As String = _
    "^\s*(\d\d-\d\d)\s+(\d\d-\d\d\s+)?(.+?)\s+(VEN|CAJ|POS|TLC|INT|BPT|BPI)\s+" & _
    "(.*?)\s*(\d{3}-\d{3}|-)\s+(.*?)\s*\b(\d{4})\s+([\d,]*\.\d\d-?)\s+([\d,]*\.\d\d-?)\s*$"

'====================================================================
' INTERFAZ
'====================================================================
' Proposito: punto de entrada. Parametros y retorno: ninguno.
Public Sub pr_ImportarEstadosDeCuenta()
    Dim v_archivos As Variant, v_indice As Long, v_informe As String
    Dim v_nombresUsados As Object
    Dim v_calculoPrevio As XlCalculation
    Dim v_pantallaPrevia As Boolean, v_eventosPrevios As Boolean
    Dim v_alertasPrevias As Boolean, v_estaOptimizado As Boolean

    On Error GoTo ManejarError
    v_archivos = Application.GetOpenFilename("PDF (*.pdf),*.pdf", , _
                 "Seleccione los estados de cuenta", , True)
    If Not IsArray(v_archivos) Then Exit Sub

    With Application
        v_calculoPrevio = .Calculation
        v_pantallaPrevia = .ScreenUpdating
        v_eventosPrevios = .EnableEvents
        v_alertasPrevias = .DisplayAlerts
        .DisplayStatusBar = True
        v_estaOptimizado = True
        .ScreenUpdating = False
        .EnableEvents = False
        .DisplayAlerts = False
        .Calculation = xlCalculationManual
    End With

    Set v_nombresUsados = CreateObject("Scripting.Dictionary")
    v_nombresUsados.CompareMode = vbTextCompare

    For v_indice = LBound(v_archivos) To UBound(v_archivos)
        Application.StatusBar = "Archivo " & v_indice & " de " & UBound(v_archivos) & ": procesando, espere..."
        DoEvents
        v_informe = v_informe & fn_ImportarArchivo(CStr(v_archivos(v_indice)), v_nombresUsados) & vbCrLf
    Next v_indice

SalidaSegura:
    On Error Resume Next
    If v_estaOptimizado Then
        With Application
            .Calculation = v_calculoPrevio
            .EnableEvents = v_eventosPrevios
            .DisplayAlerts = v_alertasPrevias
            .StatusBar = False
            .ScreenUpdating = v_pantallaPrevia
        End With
    End If
    Set v_nombresUsados = Nothing
    If Len(v_informe) > 0 Then MsgBox v_informe, vbInformation, "Resultado"
    Exit Sub

ManejarError:
    v_informe = v_informe & "Error " & Err.Number & " en pr_ImportarEstadosDeCuenta: " & Err.Description
    Debug.Print v_informe
    Resume SalidaSegura
End Sub

'====================================================================
' COORDINACION
'====================================================================
' Proposito : importar un PDF sin detener los demas si falla.
' Parametros: p_ruta (String), p_nombresUsados (Dictionary).
' Retorno   : String con la linea del informe.
Private Function fn_ImportarArchivo(ByVal p_ruta As String, ByVal p_nombresUsados As Object) As String
    Dim v_nombreArchivo As String, v_nombreHoja As String, v_control As String
    Dim v_movimientos As Variant, v_filasDescuadradas As Collection

    On Error GoTo ManejarError
    v_nombreArchivo = Mid$(p_ruta, InStrRev(p_ruta, "\") + 1)
    Set v_filasDescuadradas = New Collection
    v_movimientos = fn_AnalizarLineas(fn_LeerLineas(p_ruta), v_filasDescuadradas, v_control, v_nombreArchivo)

    If IsEmpty(v_movimientos) Then
        fn_ImportarArchivo = v_nombreArchivo & ": REVISAR, no se reconocieron movimientos."
    Else
        v_nombreHoja = fn_GenerarNombre(v_nombreArchivo, p_nombresUsados)
        pr_EscribirHoja v_nombreHoja, v_movimientos, v_filasDescuadradas
        p_nombresUsados.Add v_nombreHoja, True
        fn_ImportarArchivo = v_nombreHoja & ": " & UBound(v_movimientos, 1) & " movimientos. " & v_control
    End If

SalidaSegura:
    Set v_filasDescuadradas = Nothing
    Exit Function

ManejarError:
    fn_ImportarArchivo = v_nombreArchivo & ": ERROR " & Err.Number & " (" & Err.Source & "): " & Err.Description
    Debug.Print Now, fn_ImportarArchivo
    Resume SalidaSegura
End Function

'====================================================================
' ACCESO A DATOS
'====================================================================
'--------------------------------------------------------------------
' Proposito : Obtener el texto del PDF, una linea por fila.
' Parametros: p_ruta (String): ruta completa del PDF.
' Retorno   : Variant con matriz (1 To n, 1 To 1). "@@PAG" marca pagina.
'--------------------------------------------------------------------
Private Function fn_LeerLineas(ByVal p_ruta As String) As Variant
    Dim v_hojaTemporal As Worksheet, v_tabla As ListObject
    Dim v_numeroError As Long, v_descripcionError As String

    On Error GoTo ManejarError
    pr_EliminarConsulta
    ThisWorkbook.Queries.Add Name:=c_CONSULTA, Formula:=fn_ConstruirFormula(p_ruta)

    Set v_hojaTemporal = ThisWorkbook.Worksheets.Add
    Set v_tabla = v_hojaTemporal.ListObjects.Add(SourceType:=0, Source:= _
        "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=" & c_CONSULTA, _
        Destination:=v_hojaTemporal.Range("A1"))
    With v_tabla.QueryTable
        .CommandType = xlCmdSql
        .CommandText = Array("SELECT * FROM [" & c_CONSULTA & "]")
        .Refresh BackgroundQuery:=False
    End With

    If v_tabla.ListRows.Count < 2 Then
        Err.Raise vbObjectError + 513, , "El PDF no contiene texto legible (puede ser una imagen escaneada)."
    End If
    fn_LeerLineas = v_tabla.DataBodyRange.Value2

SalidaSegura:
    On Error Resume Next
    If Not v_tabla Is Nothing Then v_tabla.QueryTable.WorkbookConnection.Delete
    If Not v_hojaTemporal Is Nothing Then v_hojaTemporal.Delete
    pr_EliminarConsulta
    Set v_tabla = Nothing
    Set v_hojaTemporal = Nothing
    On Error GoTo 0
    If v_numeroError <> 0 Then Err.Raise v_numeroError, "fn_LeerLineas", v_descripcionError
    Exit Function

ManejarError:
    v_numeroError = Err.Number
    v_descripcionError = Err.Description
    Resume SalidaSegura
End Function

'--------------------------------------------------------------------
' Proposito : Construir la consulta M.
' Parametros: p_ruta (String). Retorno: String.
'--------------------------------------------------------------------
Private Function fn_ConstruirFormula(ByVal p_ruta As String) As String
    fn_ConstruirFormula = "let" & vbLf & _
        " Origen = Pdf.Tables(File.Contents(""" & p_ruta & """), [Implementation=""1.3""])," & vbLf & _
        " Paginas = Table.SelectRows(Origen, each [Kind] = ""Page"")," & vbLf & _
        " Lineas = List.Combine(List.Transform(Paginas[Data], (t) => {""@@PAG""} & List.Transform(Table.ToRows(t)," & vbLf & _
        "   (f) => Text.Combine(List.Transform(List.RemoveNulls(f), each Text.From(_)), "" ""))))," & vbLf & _
        " Tabla = Table.FromList(Lineas, Splitter.SplitByNothing(), {""Linea""})," & vbLf & _
        " Salida = Table.TransformColumnTypes(Tabla, {{""Linea"", type text}})" & vbLf & _
        "in Salida"
End Function

' Borra la consulta temporal; que no exista es un caso normal.
Private Sub pr_EliminarConsulta()
    On Error Resume Next
    ThisWorkbook.Queries(c_CONSULTA).Delete
    On Error GoTo 0
End Sub

'====================================================================
' LOGICA DE NEGOCIO
'====================================================================
' Proposito : extraer movimientos y verificar saldos, todo en memoria.
' Parametros: p_lineas (Variant n x 1); p_filasDescuadradas (Collection,
'             salida); p_control (String, salida); p_titulo (String).
' Retorno   : Variant (n x 12), o Empty si no hay movimientos.
Private Function fn_AnalizarLineas(ByVal p_lineas As Variant, ByVal p_filasDescuadradas As Collection, _
                                   ByRef p_control As String, ByVal p_titulo As String) As Variant
    Dim v_expresionMovimiento As Object, v_expresionImporte As Object, v_importes As Object
    Dim v_matriz As Variant, v_linea As String
    Dim v_indice As Long, v_fila As Long, v_total As Long
    Dim v_inicioPeriodo As Date, v_tieneResumen As Boolean
    Dim v_saldo As Currency, v_saldoFinal As Currency

    Set v_expresionMovimiento = fn_CrearExpresion(c_PATRON_MOVIMIENTO)
    Set v_expresionImporte = fn_CrearExpresion("[\d,]*\.\d\d-?")
    v_inicioPeriodo = fn_ObtenerInicioPeriodo(p_lineas)

    For v_indice = 1 To UBound(p_lineas, 1)
        If v_expresionMovimiento.Test(CStr(p_lineas(v_indice, 1))) Then v_total = v_total + 1
    Next v_indice
    If v_total = 0 Then Exit Function
    ReDim v_matriz(1 To v_total, 1 To c_TOTAL_COLUMNAS)

    For v_indice = 1 To UBound(p_lineas, 1)
        v_linea = CStr(p_lineas(v_indice, 1))
        If v_linea = c_MARCA_PAGINA Then
            ' Las marcas de pagina no contienen datos.
        ElseIf v_expresionMovimiento.Test(v_linea) Then
            v_fila = v_fila + 1
            pr_CargarMovimiento v_expresionMovimiento.Execute(v_linea)(0), v_matriz, v_fila, v_inicioPeriodo
            pr_MostrarProgreso p_titulo, v_fila, v_total
        ElseIf Not v_tieneResumen Then
            ' La linea del RESUMEN DEL MES es la que trae 9 importes.
            Set v_importes = v_expresionImporte.Execute(v_linea)
            If v_importes.Count = c_IMPORTES_RESUMEN Then
                v_saldo = fn_ConvertirImporte(v_importes(0).Value)
                v_saldoFinal = fn_ConvertirImporte(v_importes(7).Value)
                v_tieneResumen = True
            End If
        End If
    Next v_indice

    ' Saldo anterior + movimiento debe dar el saldo de cada fila.
    For v_fila = 1 To v_total
        v_saldo = v_saldo + v_matriz(v_fila, 11)
        If v_saldo <> v_matriz(v_fila, 12) Then
            If v_tieneResumen Or v_fila > 1 Then p_filasDescuadradas.Add v_fila
            v_saldo = v_matriz(v_fila, 12)
        End If
    Next v_fila

    If Not v_tieneResumen Then
        p_control = "REVISAR: no se encontro el RESUMEN DEL MES."
    ElseIf p_filasDescuadradas.Count = 0 And v_saldo = v_saldoFinal Then
        p_control = "CUADRA (saldo final " & Format$(v_saldoFinal, "#,##0.00") & ")."
    Else
        p_control = "REVISAR: no cuadra (" & p_filasDescuadradas.Count & " filas marcadas en amarillo)."
    End If
    fn_AnalizarLineas = v_matriz
End Function

' Proposito : barra simple en la barra de estado, cada 10 movimientos.
' Parametros: p_titulo (String), p_actual (Long), p_total (Long).
Private Sub pr_MostrarProgreso(ByVal p_titulo As String, ByVal p_actual As Long, ByVal p_total As Long)
    Dim v_llenos As Long
    If p_actual Mod 10 <> 0 And p_actual <> p_total Then Exit Sub
    v_llenos = Int(20 * p_actual / p_total)
    Application.StatusBar = p_titulo & "  " & String$(v_llenos, ChrW$(9608)) & _
        String$(20 - v_llenos, ChrW$(9617)) & "  " & Format$(p_actual / p_total, "0%")
    DoEvents
End Sub

' Pasa una coincidencia a la fila indicada de la matriz.
Private Sub pr_CargarMovimiento(ByVal p_coincidencia As Object, ByRef p_matriz As Variant, _
                                ByVal p_fila As Long, ByVal p_inicioPeriodo As Date)
    Dim v_fragmento As Variant, v_numeroOperacion As String, v_hora As String, v_origen As String

    With p_coincidencia
        p_matriz(p_fila, 1) = fn_ConvertirFecha(.SubMatches(0), p_inicioPeriodo)
        If Len(Trim$(.SubMatches(1) & "")) > 0 Then
            p_matriz(p_fila, 2) = fn_ConvertirFecha(Trim$(.SubMatches(1)), p_inicioPeriodo)
        End If
        p_matriz(p_fila, 3) = Trim$(.SubMatches(2))
        p_matriz(p_fila, 4) = .SubMatches(3)
        p_matriz(p_fila, 5) = Trim$(.SubMatches(4) & "")
        p_matriz(p_fila, 6) = .SubMatches(5)

        ' Numero de operacion, hora y origen son opcionales: se distinguen por forma y orden.
        For Each v_fragmento In Split(Application.WorksheetFunction.Trim(.SubMatches(6) & ""), " ")
            If v_fragmento Like "##:##" Then
                v_hora = v_fragmento
            ElseIf Len(v_numeroOperacion) = 0 Then
                v_numeroOperacion = v_fragmento
            Else
                v_origen = v_fragmento
            End If
        Next v_fragmento

        p_matriz(p_fila, 7) = v_numeroOperacion
        p_matriz(p_fila, 8) = v_hora
        p_matriz(p_fila, 9) = v_origen
        p_matriz(p_fila, 10) = .SubMatches(7)
        p_matriz(p_fila, 11) = fn_ConvertirImporte(.SubMatches(8))
        p_matriz(p_fila, 12) = fn_ConvertirImporte(.SubMatches(9))
    End With
End Sub

' Fecha inicial del periodo "DEL dd/mm/aaaa"; si no aparece, hoy.
Private Function fn_ObtenerInicioPeriodo(ByVal p_lineas As Variant) As Date
    Dim v_expresionPeriodo As Object, v_indice As Long
    Set v_expresionPeriodo = fn_CrearExpresion("DEL\s*(\d\d)/(\d\d)/(\d{4})")
    fn_ObtenerInicioPeriodo = Date
    For v_indice = 1 To UBound(p_lineas, 1)
        If v_expresionPeriodo.Test(CStr(p_lineas(v_indice, 1))) Then
            With v_expresionPeriodo.Execute(CStr(p_lineas(v_indice, 1)))(0)
                fn_ObtenerInicioPeriodo = DateSerial(CLng(.SubMatches(2)), CLng(.SubMatches(1)), CLng(.SubMatches(0)))
            End With
            Exit For
        End If
    Next v_indice
    Set v_expresionPeriodo = Nothing
End Function

' El PDF trae "dd-mm": se elige el anio que deja la fecha mas cerca del periodo
' (cubre los cortes entre diciembre y enero).
Private Function fn_ConvertirFecha(ByVal p_diaMes As String, ByVal p_inicioPeriodo As Date) As Date
    Dim v_anio As Long, v_candidata As Date, v_mejor As Date
    For v_anio = Year(p_inicioPeriodo) - 1 To Year(p_inicioPeriodo) + 1
        v_candidata = DateSerial(v_anio, CLng(Right$(p_diaMes, 2)), CLng(Left$(p_diaMes, 2)))
        If v_mejor = 0 Or Abs(v_candidata - p_inicioPeriodo) < Abs(v_mejor - p_inicioPeriodo) Then v_mejor = v_candidata
    Next v_anio
    fn_ConvertirFecha = v_mejor
End Function

' "1,500.00-" -> -1500. Val no depende de la configuracion regional.
Private Function fn_ConvertirImporte(ByVal p_texto As String) As Currency
    Dim v_limpio As String
    v_limpio = Replace(Trim$(p_texto), ",", "")
    If Right$(v_limpio, 1) = "-" Then
        fn_ConvertirImporte = -CCur(Val(Left$(v_limpio, Len(v_limpio) - 1)))
    Else
        fn_ConvertirImporte = CCur(Val(v_limpio))
    End If
End Function

Private Function fn_CrearExpresion(ByVal p_patron As String) As Object
    Set fn_CrearExpresion = CreateObject("VBScript.RegExp")
    fn_CrearExpresion.Pattern = p_patron
    fn_CrearExpresion.Global = True
End Function

'====================================================================
' PRESENTACION
'====================================================================
' Proposito : crear o reemplazar la hoja de un estado de cuenta.
' Parametros: p_nombreHoja (String), p_movimientos (Variant n x 12),
'             p_filasDescuadradas (Collection). Retorno: ninguno.
Private Sub pr_EscribirHoja(ByVal p_nombreHoja As String, ByVal p_movimientos As Variant, _
                            ByVal p_filasDescuadradas As Collection)
    Dim v_hojaNueva As Worksheet, v_hojaAnterior As Worksheet, v_fila As Variant
    Dim v_numeroError As Long, v_descripcionError As String

    On Error GoTo ManejarError
    Set v_hojaNueva = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    With v_hojaNueva
        .Range("A1:L1").Value = Array("FECHA PROC.", "FECHA VALOR", "DESCRIPCION", "MED AT", "LUGAR", _
                "SUC-AGE", "NUM OP", "HORA", "ORIGEN", "TIPO", "CARGO / ABONO", "SALDO CONTABLE")
        ' El formato va antes de los datos para conservar ceros a la izquierda.
        .Range("C:J").NumberFormat = "@"
        .Range("A:B").NumberFormat = "dd-mm"
        .Range("K:L").NumberFormat = "#,##0.00;-#,##0.00"
        .Range("A2").Resize(UBound(p_movimientos, 1), UBound(p_movimientos, 2)).Value = p_movimientos
        For Each v_fila In p_filasDescuadradas
            .Cells(v_fila + 1, 12).Interior.Color = vbYellow
        Next v_fila
        .Rows(1).Font.Bold = True
        .Range("A1").Resize(UBound(p_movimientos, 1) + 1, UBound(p_movimientos, 2)).AutoFilter
        .Columns("A:L").AutoFit
    End With

    ' La hoja anterior se borra solo cuando la nueva ya esta completa.
    On Error Resume Next
    Set v_hojaAnterior = ThisWorkbook.Worksheets(p_nombreHoja)
    On Error GoTo ManejarError
    If Not v_hojaAnterior Is Nothing Then v_hojaAnterior.Delete
    v_hojaNueva.Name = p_nombreHoja
    pr_InmovilizarEncabezados v_hojaNueva

SalidaSegura:
    Set v_hojaAnterior = Nothing
    Set v_hojaNueva = Nothing
    If v_numeroError <> 0 Then Err.Raise v_numeroError, "pr_EscribirHoja", v_descripcionError
    Exit Sub

ManejarError:
    v_numeroError = Err.Number
    v_descripcionError = Err.Description
    On Error Resume Next
    If Not v_hojaNueva Is Nothing Then v_hojaNueva.Delete
    On Error GoTo 0
    Resume SalidaSegura
End Sub

' Nombre valido para Excel y no repetido dentro de la misma importacion.
Private Function fn_GenerarNombre(ByVal p_nombreArchivo As String, ByVal p_nombresUsados As Object) As String
    Dim v_base As String, v_candidato As String, v_caracter As Variant, v_correlativo As Long

    v_base = p_nombreArchivo
    If InStrRev(v_base, ".") > 1 Then v_base = Left$(v_base, InStrRev(v_base, ".") - 1)
    For Each v_caracter In Array("[", "]", ":", "\", "/", "?", "*", "'")
        v_base = Replace(v_base, v_caracter, "_")
    Next v_caracter

    v_candidato = Left$(v_base, c_LARGO_MAXIMO_HOJA)
    v_correlativo = 1
    Do While p_nombresUsados.Exists(v_candidato)
        v_correlativo = v_correlativo + 1
        v_candidato = Left$(v_base, c_LARGO_MAXIMO_HOJA - 5) & " (" & v_correlativo & ")"
    Loop
    fn_GenerarNombre = v_candidato
End Function

' Proposito : dejar fija la fila 1 al desplazarse.
' Parametros: p_hoja (Worksheet). Retorno: ninguno.
' Nota      : Excel solo permite inmovilizar en la ventana con la hoja activa,
'             por eso aqui se usa Activate. Un fallo no anula la importacion.
Private Sub pr_InmovilizarEncabezados(ByVal p_hoja As Worksheet)
    Dim v_pantallaPrevia As Boolean

    On Error GoTo ManejarError
    v_pantallaPrevia = Application.ScreenUpdating
    Application.ScreenUpdating = True
    ThisWorkbook.Activate
    p_hoja.Activate
    With ThisWorkbook.Windows(1)
        .FreezePanes = False
        .ScrollRow = 1
        .ScrollColumn = 1
        .SplitColumn = 0
        .SplitRow = 1
        .FreezePanes = True
    End With

SalidaSegura:
    Application.ScreenUpdating = v_pantallaPrevia
    Exit Sub

ManejarError:
    Debug.Print Now, "pr_InmovilizarEncabezados", Err.Number, Err.Description
    Resume SalidaSegura
End Sub

