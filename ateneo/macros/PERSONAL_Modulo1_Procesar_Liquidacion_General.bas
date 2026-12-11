Attribute VB_Name = "M�dulo1"
Sub Procesar_Liquidacion_General()
Attribute Procesar_Liquidacion_General.VB_ProcData.VB_Invoke_Func = "R\n14"

    '=== CONFIGURACIÓN BÁSICA ===
    Const NOMBRE_HOJA_DESTINO    As String = "PROCESADO"
    Const NOMBRE_HOJA_BAPRO      As String = "PROCESADOBAPRO"
    Const FILAS_BUSQUEDA_HEADER  As Long = 10
    Const FILA_SALIDA_INICIO     As Long = 6
    '=== FIN CONFIGURACIÓN ===

    Dim wsOrigen         As Worksheet
    Dim wsDestino        As Worksheet
    Dim wsDestBapro      As Worksheet
    Dim wb               As Workbook
    Dim filaDestino      As Long
    Dim filaDestBapro    As Long
    Dim lastCol          As Long
    Dim colIsbn          As Long
    Dim colCant          As Long
    Dim colCant2         As Long
    Dim colCant2EsBapro  As Boolean
    Dim headerTxt        As String
    Dim header2Txt       As String
    Dim isbnValor        As Variant
    Dim cantValor        As Variant
    Dim cant2Valor       As Variant
    Dim cantNum          As Double
    Dim cant2Num         As Double
    Dim isbnNum          As Double
    Dim isbnLimpio       As String
    Dim mesTexto         As String
    Dim conceptoTexto    As String
    Dim conceptoBapro    As String
    Dim fec              As Date
    Dim c                As Long
    Dim filaEnc          As Long
    Dim foundHeaders     As Boolean
    Dim filasOmitidas    As Long
    Dim primeraFila      As Long
    Dim tieneAutoFilter  As Boolean
    Dim modoActual       As String
    Dim hayBaproEnHoja   As Boolean
    Dim hayBaproEnLibro  As Boolean

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False

    On Error GoTo ErrHandler

    Set wsOrigen = ActiveSheet
    Set wb = wsOrigen.Parent

    If UCase(wsOrigen.Name) = UCase(NOMBRE_HOJA_DESTINO) Or _
       UCase(wsOrigen.Name) = UCase(NOMBRE_HOJA_BAPRO) Then
        MsgBox "La hoja activa es una hoja de resultados." & vbCrLf & _
               "Posicionáte en la hoja del cliente antes de ejecutar.", _
               vbExclamation, "Hoja incorrecta"
        GoTo Salida
    End If

    fec = DateAdd("m", -1, Date)
    mesTexto = UCase(MonthName(Month(fec), False))
    conceptoTexto = "LIQUIDACION" & mesTexto
    conceptoBapro = "LIQPROMOBAPRO" & mesTexto

    tieneAutoFilter = False
    If wsOrigen.AutoFilterMode Then
        If wsOrigen.AutoFilter.FilterMode Then
            tieneAutoFilter = True
        End If
    End If

    hayBaproEnLibro = False
    Dim wsBaproOrigen As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If InStr(UCase(ws.Name), "BAPRO") > 0 And _
           UCase(ws.Name) <> UCase(wsOrigen.Name) And _
           UCase(ws.Name) <> UCase(NOMBRE_HOJA_BAPRO) Then
            hayBaproEnLibro = True
            Set wsBaproOrigen = ws
        End If
    Next ws

    ' === KEYWORDS ISBN ===
    Dim kwIsbn(3) As String
    kwIsbn(0) = "ISBN"
    kwIsbn(1) = "EAN"
    kwIsbn(2) = "CODIGO"
    kwIsbn(3) = "C" & Chr(211) & "DIGO"

    ' === KEYWORDS CANTIDAD (genéricas, sin PROMO para no contaminar lógica BAPRO) ===
    Dim kwCant(8) As String
    kwCant(0) = "VENTAS"
    kwCant(1) = "CANTIDAD"
    kwCant(2) = "VENTA"
    kwCant(3) = "CANT"
    kwCant(4) = "LIQUIDAR"
    kwCant(5) = "LIQUID"
    kwCant(6) = "UNIDADES"
    kwCant(7) = "UNIDAD"
    kwCant(8) = "EJEMPLARES"

    ' === KEYWORDS BAPRO ===
    Dim kwBapro(3) As String
    kwBapro(0) = "BAPRO"
    kwBapro(1) = "PROVINCIA"
    kwBapro(2) = "PROMO"
    kwBapro(3) = "VENTA PROMO BAPRO"

    Set wsDestino = CrearOLimpiarHoja(wb, NOMBRE_HOJA_DESTINO)
    filaDestino = FILA_SALIDA_INICIO
    filasOmitidas = 0

    Set wsDestBapro = Nothing
    filaDestBapro = FILA_SALIDA_INICIO
    hayBaproEnHoja = False
    colCant2EsBapro = False

    colIsbn = 0
    colCant = 0
    colCant2 = 0
    foundHeaders = False
    primeraFila = 2

    Dim ki As Integer, kc As Integer, kb As Integer

    For filaEnc = 1 To FILAS_BUSQUEDA_HEADER
        lastCol = wsOrigen.Cells(filaEnc, wsOrigen.Columns.Count).End(xlToLeft).Column
        For c = 1 To lastCol
            headerTxt = UCase(Trim(wsOrigen.Cells(filaEnc, c).Value))

            ' --- Detectar ISBN ---
            If colIsbn = 0 Then
                For ki = 0 To 3
                    If InStr(headerTxt, kwIsbn(ki)) > 0 Then
                        colIsbn = c
                        Exit For
                    End If
                Next ki
            End If

            ' --- Detectar columna BAPRO directamente (antes que kwCant) ---
            ' FIX v2: BAPRO se detecta por sus propias keywords y se asigna a colCant2
            ' sin pasar por kwCant, evitando que "PROMO" contamine la detección general
            If colCant2 = 0 And c <> colCant And c <> colIsbn Then
                For kb = 0 To 3
                    If InStr(headerTxt, kwBapro(kb)) > 0 Then
                        colCant2 = c
                        header2Txt = headerTxt
                        colCant2EsBapro = True
                        hayBaproEnHoja = True
                        If wsDestBapro Is Nothing Then
                            Set wsDestBapro = CrearOLimpiarHoja(wb, NOMBRE_HOJA_BAPRO)
                        End If
                        Exit For
                    End If
                Next kb
            End If

            ' --- Detectar columna cantidad genérica ---
            If InStr(headerTxt, kwBapro(0)) = 0 And _
               InStr(headerTxt, kwBapro(1)) = 0 And _
               InStr(headerTxt, kwBapro(2)) = 0 And _
               InStr(headerTxt, kwBapro(3)) = 0 Then
                For kc = 0 To 8
                    If InStr(headerTxt, kwCant(kc)) > 0 Then
                        If colCant = 0 Then
                            colCant = c
                        ElseIf c <> colCant And colCant2 = 0 Then
                            colCant2 = c
                            header2Txt = headerTxt
                        End If
                        Exit For
                    End If
                Next kc
            End If

        Next c

        If colIsbn > 0 And colCant > 0 Then
            foundHeaders = True
            primeraFila = filaEnc + 1
            Exit For
        End If
    Next filaEnc

    ' Fallback: ultima columna
    If colIsbn > 0 And colCant = 0 Then
        Dim filaHdr As Long
        filaHdr = primeraFila - 1
        If filaHdr < 1 Then filaHdr = 1
        lastCol = wsOrigen.Cells(filaHdr, wsOrigen.Columns.Count).End(xlToLeft).Column
        If lastCol > colIsbn Then
            colCant = lastCol
            foundHeaders = True
        End If
    End If

    If Not foundHeaders Or colIsbn = 0 Or colCant = 0 Then
        MsgBox "No se encontró columna ISBN y/o cantidad en las primeras " & _
               FILAS_BUSQUEDA_HEADER & " filas de '" & wsOrigen.Name & "'.", _
               vbExclamation, "Encabezados no encontrados"
        GoTo Salida
    End If

    Dim ultimaFila As Long
    ultimaFila = wsOrigen.Cells(wsOrigen.Rows.Count, colIsbn).End(xlUp).Row

    modoActual = "NORMAL"

    Dim i As Long
    For i = primeraFila To ultimaFila

        If tieneAutoFilter Then
            If wsOrigen.Rows(i).Hidden Then GoTo SiguienteFila
        End If

        isbnValor = wsOrigen.Cells(i, colIsbn).Value
        cantValor = wsOrigen.Cells(i, colCant).Value

        ' Detectar separador BAPRO en misma hoja (caso BOREAN)
        If isbnValor = "" Or IsNull(isbnValor) Then
            Dim celdaTexto As String
            celdaTexto = UCase(wsOrigen.Cells(i, 1).Value & _
                               wsOrigen.Cells(i, 2).Value & _
                               wsOrigen.Cells(i, 3).Value & _
                               wsOrigen.Cells(i, 4).Value)
            If InStr(celdaTexto, "BAPRO") > 0 Then
                modoActual = "BAPRO"
                If wsDestBapro Is Nothing Then
                    Set wsDestBapro = CrearOLimpiarHoja(wb, NOMBRE_HOJA_BAPRO)
                End If
            End If
            GoTo SiguienteFila
        End If

        ' Limpiar ISBN
        isbnLimpio = CStr(isbnValor)
        isbnLimpio = Replace(isbnLimpio, "-", "")
        isbnLimpio = Replace(isbnLimpio, " ", "")
        isbnLimpio = Replace(isbnLimpio, ".", "")

        If Not IsNumeric(isbnLimpio) Then
            filasOmitidas = filasOmitidas + 1
            GoTo SiguienteFila
        End If

        On Error Resume Next
        isbnNum = CDbl(isbnLimpio)
        If Err.Number <> 0 Then
            Err.Clear
            filasOmitidas = filasOmitidas + 1
            On Error GoTo ErrHandler
            GoTo SiguienteFila
        End If
        On Error GoTo ErrHandler

        ' Cantidad columna 1
        cantNum = 0
        If cantValor <> "" And cantValor <> "." And IsNumeric(cantValor) Then
            cantNum = CDbl(cantValor)
        End If

        ' Cantidad columna 2
        cant2Num = 0
        If colCant2 > 0 Then
            cant2Valor = wsOrigen.Cells(i, colCant2).Value
            If cant2Valor <> "" And cant2Valor <> "." And IsNumeric(cant2Valor) Then
                cant2Num = CDbl(cant2Valor)
            End If
        End If

        ' Escribir ventas normales
        If modoActual = "NORMAL" Then
            If cantNum > 0 Then
                If colCant2EsBapro Then
                    Call EscribirFila(wsDestino, filaDestino, isbnNum, cantNum, conceptoTexto)
                    filaDestino = filaDestino + 1
                Else
                    Dim totalCant As Double
                    totalCant = cantNum + cant2Num
                    If totalCant > 0 Then
                        Call EscribirFila(wsDestino, filaDestino, isbnNum, totalCant, conceptoTexto)
                        filaDestino = filaDestino + 1
                    End If
                End If
            ElseIf Not colCant2EsBapro And cant2Num > 0 Then
                Call EscribirFila(wsDestino, filaDestino, isbnNum, cant2Num, conceptoTexto)
                filaDestino = filaDestino + 1
            End If
        Else
            If cantNum > 0 Then
                Call EscribirFila(wsDestBapro, filaDestBapro, isbnNum, cantNum, conceptoBapro)
                filaDestBapro = filaDestBapro + 1
            End If
        End If

        ' Escribir BAPRO de col2 si corresponde
        If colCant2EsBapro And cant2Num > 0 And modoActual = "NORMAL" Then
            Call EscribirFila(wsDestBapro, filaDestBapro, isbnNum, cant2Num, conceptoBapro)
            filaDestBapro = filaDestBapro + 1
        End If

SiguienteFila:
    Next i

    ' Caso: hoja BAPRO separada en el mismo libro
    If hayBaproEnLibro And Not hayBaproEnHoja And Not colCant2EsBapro Then
        If wsDestBapro Is Nothing Then
            Set wsDestBapro = CrearOLimpiarHoja(wb, NOMBRE_HOJA_BAPRO)
        End If
        Call ProcesarHojaEnDestino(wsBaproOrigen, wsDestBapro, filaDestBapro, _
                                   filasOmitidas, conceptoBapro, _
                                   FILAS_BUSQUEDA_HEADER, kwIsbn, kwCant)
    End If

    wsDestino.Columns("A:C").AutoFit
    If Not wsDestBapro Is Nothing Then wsDestBapro.Columns("A:C").AutoFit

    wsDestino.Activate
    wsDestino.Cells(FILA_SALIDA_INICIO, 1).Select

    Dim msgResultado As String
    msgResultado = "Liquidación procesada correctamente." & vbCrLf & vbCrLf & _
                   "  Hoja origen:     " & wsOrigen.Name & vbCrLf & _
                   "  Concepto:        " & conceptoTexto & vbCrLf & _
                   "  Filas generadas: " & (filaDestino - FILA_SALIDA_INICIO) & vbCrLf & _
                   "  Filas omitidas:  " & filasOmitidas

    If Not wsDestBapro Is Nothing Then
        msgResultado = msgResultado & vbCrLf & vbCrLf & _
                       "  BAPRO concepto:  " & conceptoBapro & vbCrLf & _
                       "  BAPRO filas:     " & (filaDestBapro - FILA_SALIDA_INICIO)
    End If

    MsgBox msgResultado, vbInformation, "Proceso finalizado"

Salida:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, _
           vbCritical, "Error en macro"
    Resume Salida

End Sub

Private Function CrearOLimpiarHoja(wb As Workbook, nombre As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If UCase(ws.Name) = UCase(nombre) Then
            ws.Cells.Clear
            Set CrearOLimpiarHoja = ws
            Exit Function
        End If
    Next ws
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = nombre
    Set CrearOLimpiarHoja = ws
End Function

Private Sub EscribirFila(wsD As Worksheet, fila As Long, isbn As Double, cant As Double, concepto As String)
    With wsD.Cells(fila, 1)
        .NumberFormat = "0"
        .Value = isbn
    End With
    With wsD.Cells(fila, 2)
        .NumberFormat = "0"
        .Value = cant
    End With
    wsD.Cells(fila, 3).Value = concepto
End Sub

Private Sub ProcesarHojaEnDestino(wsOrig As Worksheet, wsDest As Worksheet, _
                                   ByRef filaD As Long, ByRef omitidas As Long, _
                                   concepto As String, maxHeader As Long, _
                                   kwIsbn() As String, kwCant() As String)
    Dim colI As Long, colC As Long, lastCol As Long
    Dim filaEnc As Long, c As Long, ki As Integer, kc As Integer
    Dim primeraF As Long, headerTxt As String, foundH As Boolean

    colI = 0: colC = 0: foundH = False: primeraF = 2

    For filaEnc = 1 To maxHeader
        lastCol = wsOrig.Cells(filaEnc, wsOrig.Columns.Count).End(xlToLeft).Column
        For c = 1 To lastCol
            headerTxt = UCase(Trim(wsOrig.Cells(filaEnc, c).Value))
            If colI = 0 Then
                For ki = 0 To 3
                    If InStr(headerTxt, kwIsbn(ki)) > 0 Then colI = c: Exit For
                Next ki
            End If
            For kc = 0 To 8
                If InStr(headerTxt, kwCant(kc)) > 0 Then
                    If colC = 0 Then colC = c
                    Exit For
                End If
            Next kc
        Next c
        If colI > 0 And colC > 0 Then
            foundH = True
            primeraF = filaEnc + 1
            Exit For
        End If
    Next filaEnc

    If Not foundH Or colI = 0 Or colC = 0 Then Exit Sub

    Dim ultimaF As Long
    ultimaF = wsOrig.Cells(wsOrig.Rows.Count, colI).End(xlUp).Row

    Dim i As Long
    For i = primeraF To ultimaF
        Dim isbnV As Variant, cantV As Variant
        isbnV = wsOrig.Cells(i, colI).Value
        cantV = wsOrig.Cells(i, colC).Value

        If isbnV = "" Or IsNull(isbnV) Then GoTo SigFila

        Dim isbnL As String
        isbnL = Replace(Replace(Replace(CStr(isbnV), "-", ""), " ", ""), ".", "")
        If Not IsNumeric(isbnL) Then omitidas = omitidas + 1: GoTo SigFila

        Dim isbnN As Double, cantN As Double
        On Error Resume Next
        isbnN = CDbl(isbnL)
        If Err.Number <> 0 Then
            Err.Clear: omitidas = omitidas + 1
            On Error GoTo 0
            GoTo SigFila
        End If
        On Error GoTo 0

        cantN = 0
        If cantV <> "" And cantV <> "." And IsNumeric(cantV) Then cantN = CDbl(cantV)
        If cantN <= 0 Then omitidas = omitidas + 1: GoTo SigFila

        Call EscribirFila(wsDest, filaD, isbnN, cantN, concepto)
        filaD = filaD + 1

SigFila:
    Next i
End Sub
