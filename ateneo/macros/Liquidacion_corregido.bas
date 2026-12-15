Attribute VB_Name = "Liquidacion"
Option Explicit

'=== CONFIGURACIÓN ===
Private Const NOMBRE_HOJA_DESTINO   As String = "PROCESADO"
Private Const NOMBRE_HOJA_BAPRO     As String = "PROCESADOBAPRO"
Private Const FILAS_BUSQUEDA_HEADER As Long = 15
Private Const FILA_SALIDA_INICIO    As Long = 6
Private Const MAX_LOG               As Long = 10
'=== FIN CONFIGURACIÓN ===

Private Type Encabezado
    fila         As Long
    colIsbn      As Long
    colCant      As Long
    colBapro     As Long
    porUltimaCol As Boolean
End Type

Private mWb        As Workbook
Private mDestN     As Worksheet
Private mDestB     As Worksheet
Private mFilaN     As Long
Private mFilaB     As Long
Private mUnidN     As Double
Private mUnidB     As Double
Private mOmit      As Long
Private mLogOmit   As String
Private mCorr      As Long
Private mLogCorr   As String
Private mConcepto  As String
Private mConceptoB As String

Sub Procesar_Liquidacion_General()
Attribute Procesar_Liquidacion_General.VB_ProcData.VB_Invoke_Func = "R\n14"

    Dim wsOrigen      As Worksheet
    Dim ws            As Worksheet
    Dim wsBaproOrigen As Worksheet
    Dim enc           As Encabezado
    Dim encB          As Encabezado
    Dim calcPrevio    As XlCalculation
    Dim fec           As Date
    Dim mesTexto      As String
    Dim msg           As String
    Dim usoSeparador  As Boolean
    Dim icono         As VbMsgBoxStyle

    Set wsOrigen = ActiveSheet
    If UCase(wsOrigen.Name) = NOMBRE_HOJA_DESTINO Or UCase(wsOrigen.Name) = NOMBRE_HOJA_BAPRO Then
        MsgBox "La hoja activa es una hoja de resultados." & vbCrLf & _
               "Posicionate en la hoja del cliente antes de ejecutar.", _
               vbExclamation, "Hoja incorrecta"
        Exit Sub
    End If
    Set mWb = wsOrigen.Parent

    calcPrevio = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    On Error GoTo ErrHandler

    ' Mes vencido: lo que se factura en diciembre es LIQUIDACIONNOVIEMBRE
    fec = DateAdd("m", -1, Date)
    mesTexto = UCase(MonthName(Month(fec), False))
    mConcepto = "LIQUIDACION" & mesTexto
    mConceptoB = "LIQPROMOBAPRO" & mesTexto

    Set mDestN = Nothing
    Set mDestB = Nothing
    mFilaN = FILA_SALIDA_INICIO
    mFilaB = FILA_SALIDA_INICIO
    mUnidN = 0: mUnidB = 0
    mOmit = 0: mLogOmit = ""
    mCorr = 0: mLogCorr = ""

    ' Primero se detectan los encabezados: si no se encuentran, PROCESADO queda como estaba
    If Not DetectarEncabezado(wsOrigen, enc) Then GoTo Salida

    ' Hoja BAPRO separada en el mismo libro (la última que tenga BAPRO en el nombre)
    For Each ws In mWb.Worksheets
        If InStr(UCase(ws.Name), "BAPRO") > 0 And ws.Name <> wsOrigen.Name And _
           UCase(ws.Name) <> NOMBRE_HOJA_BAPRO Then
            Set wsBaproOrigen = ws
        End If
    Next ws

    Set mDestN = CrearOLimpiarHoja(mWb, NOMBRE_HOJA_DESTINO)
    ' Un PROCESADOBAPRO de una corrida anterior se vacía para que no queden datos viejos
    If HojaExiste(NOMBRE_HOJA_BAPRO) Then Set mDestB = CrearOLimpiarHoja(mWb, NOMBRE_HOJA_BAPRO)

    usoSeparador = ProcesarFilas(wsOrigen, enc, False)

    If Not wsBaproOrigen Is Nothing And enc.colBapro = 0 And Not usoSeparador Then
        If DetectarEncabezado(wsBaproOrigen, encB) Then
            Call ProcesarFilas(wsBaproOrigen, encB, True)
        End If
    End If

    mDestN.Columns("A:C").AutoFit
    If Not mDestB Is Nothing Then mDestB.Columns("A:C").AutoFit
    If mFilaN = FILA_SALIDA_INICIO And Not mDestB Is Nothing Then
        mDestB.Activate
        mDestB.Cells(FILA_SALIDA_INICIO, 1).Select
    Else
        mDestN.Activate
        mDestN.Cells(FILA_SALIDA_INICIO, 1).Select
    End If

    msg = "Liquidación procesada." & vbCrLf & vbCrLf & _
          "  Hoja origen:     " & wsOrigen.Name & vbCrLf & _
          "  Encabezado:      fila " & enc.fila & " (ISBN en " & ColLetra(enc.colIsbn) & _
          DescCantidad(enc) & ")" & vbCrLf & _
          "  Concepto:        " & mConcepto & vbCrLf & _
          "  Filas generadas: " & (mFilaN - FILA_SALIDA_INICIO) & vbCrLf & _
          "  Unidades:        " & Format(mUnidN, "#,##0")
    If enc.porUltimaCol Then
        msg = msg & vbCrLf & vbCrLf & "  OJO: no encontré el encabezado de la cantidad;" & vbCrLf & _
                    "  usé la última columna (" & ColLetra(enc.colCant) & "). Revisá que sea la correcta."
    End If

    If Not mDestB Is Nothing Then
        msg = msg & vbCrLf & vbCrLf & _
              "  BAPRO concepto:  " & mConceptoB & vbCrLf & _
              "  BAPRO filas:     " & (mFilaB - FILA_SALIDA_INICIO) & vbCrLf & _
              "  BAPRO unidades:  " & Format(mUnidB, "#,##0")
    End If

    If mCorr > 0 Then
        msg = msg & vbCrLf & vbCrLf & "  ISBN corregidos: " & mCorr & mLogCorr
        If mCorr > MAX_LOG Then msg = msg & vbCrLf & "  ... y " & (mCorr - MAX_LOG) & " más"
    End If

    If mOmit > 0 Then
        msg = msg & vbCrLf & vbCrLf & "  Filas omitidas:  " & mOmit & mLogOmit
        If mOmit > MAX_LOG Then msg = msg & vbCrLf & "  ... y " & (mOmit - MAX_LOG) & " más"
    End If

    icono = vbInformation
    If mOmit > 0 Or enc.porUltimaCol Then icono = vbExclamation
    MsgBox msg, icono, "Proceso finalizado"

Salida:
    Application.ScreenUpdating = True
    Application.Calculation = calcPrevio
    Application.EnableEvents = True
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Error en macro"
    Resume Salida

End Sub

'--------------------------------------------------------------------------------------------
' Recorre las filas de datos. Devuelve True si encontró una fila separadora "BAPRO" (caso BOREAN).
'--------------------------------------------------------------------------------------------
Private Function ProcesarFilas(ws As Worksheet, enc As Encabezado, todoBapro As Boolean) As Boolean
    Dim i          As Long
    Dim ultima     As Long
    Dim filtro     As Boolean
    Dim modoBapro  As Boolean
    Dim vIsbn      As Variant
    Dim isbnTxt    As String
    Dim cambiado   As Boolean
    Dim cant       As Double
    Dim cant2      As Double
    Dim errCant    As Boolean
    Dim errCant2   As Boolean

    filtro = False
    If ws.AutoFilterMode Then
        If ws.AutoFilter.FilterMode Then filtro = True
    End If

    modoBapro = todoBapro
    ultima = ws.Cells(ws.Rows.Count, enc.colIsbn).End(xlUp).Row

    For i = enc.fila + 1 To ultima

        If filtro Then
            If ws.Rows(i).Hidden Then GoTo SigFila
        End If

        vIsbn = ws.Cells(i, enc.colIsbn).Value

        If IsError(vIsbn) Then
            Omitir ws, i, "error en la celda del ISBN"
            GoTo SigFila
        End If

        If Trim(CStr(vIsbn)) = "" Then
            ' Fila separadora: a partir de acá todo es BAPRO
            If Not modoBapro Then
                If InStr(TextoFila(ws, i), "BAPRO") > 0 Then
                    modoBapro = True
                    ProcesarFilas = True
                End If
            End If
            GoTo SigFila
        End If

        isbnTxt = NormalizarISBN(vIsbn, cambiado)
        If isbnTxt = "" Then
            Omitir ws, i, "ISBN no válido: " & CStr(vIsbn)
            GoTo SigFila
        End If

        cant = 0
        errCant = False
        If enc.colCant > 0 Then cant = LeerCantidad(ws.Cells(i, enc.colCant).Value, errCant)
        cant2 = 0
        errCant2 = False
        If enc.colBapro > 0 Then cant2 = LeerCantidad(ws.Cells(i, enc.colBapro).Value, errCant2)

        If errCant Or errCant2 Then
            Omitir ws, i, "error en la celda de la cantidad"
            GoTo SigFila
        End If

        If cambiado And (cant > 0 Or cant2 > 0) Then
            mCorr = mCorr + 1
            If mCorr <= MAX_LOG Then
                mLogCorr = mLogCorr & vbCrLf & "    fila " & i & ": " & CStr(vIsbn) & " -> " & isbnTxt
            End If
        End If

        If cant > 0 Then Escribir modoBapro, isbnTxt, cant
        If cant2 > 0 Then Escribir True, isbnTxt, cant2
        If cant < 0 Or cant2 < 0 Then Omitir ws, i, "cantidad negativa (el sistema no la lee)"

SigFila:
    Next i
End Function

'--------------------------------------------------------------------------------------------
' Busca la fila de encabezados: la primera que tenga columna ISBN y columna cantidad JUNTAS.
' ISBN/EAN tiene prioridad sobre CODIGO. Si hay más de una columna de cantidad, pregunta.
'--------------------------------------------------------------------------------------------
Private Function DetectarEncabezado(ws As Worksheet, ByRef enc As Encabezado) As Boolean
    Dim f       As Long
    Dim c       As Long
    Dim lastCol As Long
    Dim h       As String
    Dim cIsbn   As Long
    Dim cCod    As Long
    Dim cB      As Long
    Dim nCand   As Long
    Dim cands() As Long
    Dim fbFila  As Long
    Dim fbIsbn  As Long
    Dim fbB     As Long

    For f = 1 To FILAS_BUSQUEDA_HEADER
        lastCol = ws.Cells(f, ws.Columns.Count).End(xlToLeft).Column
        cIsbn = 0: cCod = 0: cB = 0: nCand = 0
        ReDim cands(1 To lastCol)

        For c = 1 To lastCol
            h = Norm(ws.Cells(f, c).Value)
            If h <> "" Then
                If EsIsbn(h) Then
                    If cIsbn = 0 Then cIsbn = c
                ElseIf EsCodigo(h) Then
                    If cCod = 0 Then cCod = c
                ElseIf EsBapro(h) Then
                    If cB = 0 Then cB = c
                ElseIf EsCantidad(h) Then
                    nCand = nCand + 1
                    cands(nCand) = c
                End If
            End If
        Next c

        If cIsbn = 0 Then cIsbn = cCod

        If cIsbn > 0 Then
            If nCand = 0 And cB > 0 Then
                ' Solo hay columna BAPRO (ej. "VENTAS BAPRO"): toda la planilla va a PROCESADOBAPRO
                enc.fila = f
                enc.colIsbn = cIsbn
                enc.colCant = 0
                enc.colBapro = cB
                enc.porUltimaCol = False
                DetectarEncabezado = True
                Exit Function
            ElseIf nCand > 0 Then
                enc.fila = f
                enc.colIsbn = cIsbn
                enc.colBapro = cB
                enc.porUltimaCol = False
                If nCand = 1 Then
                    enc.colCant = cands(1)
                Else
                    enc.colCant = ElegirColumna(ws, f, cands, nCand)
                    If enc.colCant = 0 Then
                        DetectarEncabezado = False
                        Exit Function
                    End If
                End If
                DetectarEncabezado = True
                Exit Function
            ElseIf fbFila = 0 Then
                fbFila = f: fbIsbn = cIsbn: fbB = cB
            End If
        End If
    Next f

    ' Fallback: fila con ISBN pero sin encabezado de cantidad -> última columna (avisa al final)
    If fbFila > 0 Then
        lastCol = ws.Cells(fbFila, ws.Columns.Count).End(xlToLeft).Column
        If lastCol > fbIsbn And lastCol <> fbB Then
            enc.fila = fbFila
            enc.colIsbn = fbIsbn
            enc.colCant = lastCol
            enc.colBapro = fbB
            enc.porUltimaCol = True
            DetectarEncabezado = True
            Exit Function
        End If
    End If

    MsgBox "No encontré en una misma fila la columna ISBN y la de cantidad" & vbCrLf & _
           "(primeras " & FILAS_BUSQUEDA_HEADER & " filas de '" & ws.Name & "').", _
           vbExclamation, "Encabezados no encontrados"
    DetectarEncabezado = False
End Function

Private Function DescCantidad(enc As Encabezado) As String
    If enc.colCant > 0 Then DescCantidad = ", cantidad en " & ColLetra(enc.colCant)
    If enc.colBapro > 0 Then DescCantidad = DescCantidad & ", BAPRO en " & ColLetra(enc.colBapro)
End Function

Private Function ElegirColumna(ws As Worksheet, f As Long, cands() As Long, n As Long) As Long
    Dim txt As String
    Dim k   As Long
    Dim r   As String

    txt = "Hay más de una columna de cantidad en la fila " & f & ":" & vbCrLf
    For k = 1 To n
        txt = txt & vbCrLf & k & ")  " & Norm(ws.Cells(f, cands(k)).Value) & "   (columna " & ColLetra(cands(k)) & ")"
    Next k
    txt = txt & vbCrLf & vbCrLf & "¿Cuál uso? Escribí el número."

    r = InputBox(txt, "Columna de cantidad", "1")
    If Trim(r) = "" Then Exit Function
    If IsNumeric(r) Then
        k = CLng(r)
        If k >= 1 And k <= n Then ElegirColumna = cands(k)
    End If
    If ElegirColumna = 0 Then MsgBox "Opción no válida. No se procesó nada.", vbExclamation
End Function

'--------------------------------------------------------------------------------------------
' Reconocimiento de encabezados (sobre texto en mayúsculas y sin acentos)
'--------------------------------------------------------------------------------------------
Private Function EsIsbn(h As String) As Boolean
    EsIsbn = InStr(h, "ISBN") > 0 Or h = "EAN" Or Left(h, 4) = "EAN " Or InStr(h, "EAN13") > 0
End Function

Private Function EsCodigo(h As String) As Boolean
    ' "Codigo  :" de un bloque de reporte no es encabezado de columna
    EsCodigo = InStr(h, "CODIGO") > 0 And InStr(h, ":") = 0
End Function

Private Function EsExcluida(h As String) As Boolean
    ' Columnas que contienen VENTA/CANT/BAJA pero no son la cantidad a liquidar
    Dim p As Variant
    For Each p In Array("PRECIO", "IMPORTE", "PVP", "P.V.P", "COSTO", "MONTO", "$", "NETO", "BRUTO", _
                        "DESCUENTO", "%", "FECHA", "STOCK", "SALDO", "ENTREG", "DEVOL", "PEDID")
        If InStr(h, p) > 0 Then
            EsExcluida = True
            Exit Function
        End If
    Next p
End Function

Private Function TieneClaveCantidad(h As String) As Boolean
    Dim p As Variant
    For Each p In Array("VENTA", "CANT", "LIQUID", "UNIDAD", "EJEMPLAR", "BAJA")
        If InStr(h, p) > 0 Then
            TieneClaveCantidad = True
            Exit Function
        End If
    Next p
End Function

Private Function EsCantidad(h As String) As Boolean
    EsCantidad = Not EsExcluida(h) And TieneClaveCantidad(h)
End Function

Private Function EsBapro(h As String) As Boolean
    If EsExcluida(h) Then Exit Function
    EsBapro = InStr(h, "BAPRO") > 0 Or InStr(h, "PROMO") > 0 Or _
              (InStr(h, "PROVINCIA") > 0 And TieneClaveCantidad(h))
End Function

'--------------------------------------------------------------------------------------------
' ISBN: limpia, pasa ISBN-10 a 13 y corrige el dígito verificador de los 978/979.
' Devuelve "" si no es un código de 10 o 13 dígitos.
'--------------------------------------------------------------------------------------------
Private Function NormalizarISBN(v As Variant, ByRef cambiado As Boolean) As String
    Dim s As String
    Dim d As String

    cambiado = False
    If VarType(v) = vbString Then
        s = v
    ElseIf IsNumeric(v) Then
        s = Format(v, "0")
    Else
        s = CStr(v)
    End If

    s = UCase(s)
    s = Replace(s, "-", "")
    s = Replace(s, " ", "")
    s = Replace(s, ".", "")
    s = Replace(s, "'", "")
    s = Replace(s, Chr(160), "")

    Select Case Len(s)
        Case 10
            ' ISBN-10 viejo o ISBN-13 sin el 978: en los dos casos el resultado es 978 + 9 dígitos + verificador nuevo
            If SoloDigitos(Left(s, 9)) And (SoloDigitos(Right(s, 1)) Or Right(s, 1) = "X") Then
                s = "978" & Left(s, 9)
                s = s & DigitoISBN13(s)
                cambiado = True
                NormalizarISBN = s
            End If
        Case 13
            If SoloDigitos(s) Then
                If Left(s, 3) = "978" Or Left(s, 3) = "979" Then
                    d = DigitoISBN13(Left(s, 12))
                    If d <> Right(s, 1) Then
                        s = Left(s, 12) & d
                        cambiado = True
                    End If
                End If
                NormalizarISBN = s
            End If
    End Select
End Function

Private Function DigitoISBN13(d12 As String) As String
    Dim k    As Long
    Dim suma As Long
    For k = 1 To 12
        If k Mod 2 = 0 Then
            suma = suma + CLng(Mid(d12, k, 1)) * 3
        Else
            suma = suma + CLng(Mid(d12, k, 1))
        End If
    Next k
    DigitoISBN13 = CStr((10 - (suma Mod 10)) Mod 10)
End Function

Private Function SoloDigitos(s As String) As Boolean
    Dim k As Long
    If Len(s) = 0 Then Exit Function
    For k = 1 To Len(s)
        If Mid(s, k, 1) < "0" Or Mid(s, k, 1) > "9" Then Exit Function
    Next k
    SoloDigitos = True
End Function

'--------------------------------------------------------------------------------------------
' Auxiliares
'--------------------------------------------------------------------------------------------
Private Function LeerCantidad(v As Variant, ByRef huboError As Boolean) As Double
    Dim s As String
    huboError = False
    If IsError(v) Then
        huboError = True
        Exit Function
    End If
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then
        s = Trim(Replace(v, Chr(160), ""))
        If s = "" Or s = "." Or s = "-" Then Exit Function
        If IsNumeric(s) Then LeerCantidad = CDbl(s)
    ElseIf IsNumeric(v) Then
        LeerCantidad = CDbl(v)
    End If
End Function

Private Sub Escribir(bapro As Boolean, isbnTxt As String, cant As Double)
    If bapro Then
        If mDestB Is Nothing Then Set mDestB = CrearOLimpiarHoja(mWb, NOMBRE_HOJA_BAPRO)
        EscribirFila mDestB, mFilaB, CDbl(isbnTxt), cant, mConceptoB
        mFilaB = mFilaB + 1
        mUnidB = mUnidB + cant
    Else
        EscribirFila mDestN, mFilaN, CDbl(isbnTxt), cant, mConcepto
        mFilaN = mFilaN + 1
        mUnidN = mUnidN + cant
    End If
End Sub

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

Private Sub Omitir(ws As Worksheet, fila As Long, motivo As String)
    mOmit = mOmit + 1
    If mOmit <= MAX_LOG Then mLogOmit = mLogOmit & vbCrLf & "    " & ws.Name & " fila " & fila & ": " & motivo
End Sub

Private Function Norm(v As Variant) As String
    Dim s As String
    If IsError(v) Then Exit Function
    s = UCase(Trim(Replace(CStr(v), Chr(160), " ")))
    s = Replace(s, ChrW(193), "A")
    s = Replace(s, ChrW(201), "E")
    s = Replace(s, ChrW(205), "I")
    s = Replace(s, ChrW(211), "O")
    s = Replace(s, ChrW(218), "U")
    s = Replace(s, ChrW(220), "U")
    Norm = s
End Function

Private Function TextoFila(ws As Worksheet, fila As Long) As String
    Dim c As Long
    For c = 1 To 4
        TextoFila = TextoFila & " " & Norm(ws.Cells(fila, c).Value)
    Next c
End Function

Private Function ColLetra(col As Long) As String
    ColLetra = Split(ActiveSheet.Cells(1, col).Address(True, False), "$")(0)
End Function

Private Function HojaExiste(nombre As String) As Boolean
    Dim ws As Worksheet
    For Each ws In mWb.Worksheets
        If UCase(ws.Name) = UCase(nombre) Then
            HojaExiste = True
            Exit Function
        End If
    Next ws
End Function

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
