Sub GenerarResumen()
    Dim ws As Worksheet, wsRes As Worksheet
    Dim i As Long, n As Long
    Const COL_REP  As Integer = 9
    Const COL_TIPO As Integer = 8
    Const COL_CP   As Integer = 16
    Const COL_DIR  As Integer = 17
    Const COL_AE   As Integer = 31

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Set ws = ThisWorkbook.Sheets("Datos")
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Sheets("Resumen").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
    Set wsRes = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsRes.Name = "Resumen"

    n = ws.Cells(ws.Rows.Count, COL_REP).End(xlUp).Row - 1
    If n < 1 Then
        MsgBox "Sin datos en hoja Datos.", vbExclamation
        GoTo Cleanup
    End If

    Dim arrRep(60000)   As String
    Dim arrFecha(60000) As String
    Dim arrCP(60000)    As String
    Dim arrDir(60000)   As String
    Dim arrTipo(60000)  As String
    Dim arrRank(60000)  As Integer
    Dim aeVal As Variant

    For i = 1 To n
        arrRep(i)  = Trim(CStr(ws.Cells(i + 1, COL_REP).Value))
        arrCP(i)   = Trim(CStr(ws.Cells(i + 1, COL_CP).Value))
        arrDir(i)  = Trim(CStr(ws.Cells(i + 1, COL_DIR).Value))
        arrTipo(i) = Trim(CStr(ws.Cells(i + 1, COL_TIPO).Value))
        aeVal = ws.Cells(i + 1, COL_AE).Value
        If IsDate(aeVal) Then
            arrFecha(i) = Format(Int(CDbl(CDate(aeVal))), "YYYY-MM-DD")
        Else
            arrFecha(i) = Format(aeVal, "YYYY-MM-DD")
        End If
    Next i

    ' PUDO ranking
    Dim pudoKeys(20000)   As String
    Dim pudoCounts(20000) As Long
    Dim pudoTotal         As Long
    pudoTotal = 0

    Dim pudoKey As String
    Dim found   As Boolean
    Dim fIdx    As Long

    For i = 1 To n
        If arrTipo(i) = "PUDO" Then
            pudoKey = arrRep(i) & "|" & arrFecha(i) & "|" & arrCP(i) & "|" & arrDir(i)
            found = False
            For fIdx = 1 To pudoTotal
                If pudoKeys(fIdx) = pudoKey Then
                    pudoCounts(fIdx) = pudoCounts(fIdx) + 1
                    arrRank(i) = pudoCounts(fIdx)
                    found = True
                    Exit For
                End If
            Next fIdx
            If Not found Then
                pudoTotal = pudoTotal + 1
                pudoKeys(pudoTotal)   = pudoKey
                pudoCounts(pudoTotal) = 1
                arrRank(i) = 1
            End If
        End If
    Next i

    ' Agregado por Repartidor + CP
    Dim aggKeys(5000)   As String
    Dim aggPuerta(5000) As Long
    Dim aggPudo1(5000)  As Long
    Dim aggPudo2(5000)  As Long
    Dim aggTotal        As Long
    aggTotal = 0

    Dim aggKey As String

    For i = 1 To n
        aggKey = arrRep(i) & "|" & arrCP(i)
        found = False
        For fIdx = 1 To aggTotal
            If aggKeys(fIdx) = aggKey Then
                If arrTipo(i) = "TO_DOOR" Then
                    aggPuerta(fIdx) = aggPuerta(fIdx) + 1
                ElseIf arrTipo(i) = "PUDO" Then
                    If arrRank(i) = 1 Then
                        aggPudo1(fIdx) = aggPudo1(fIdx) + 1
                    Else
                        aggPudo2(fIdx) = aggPudo2(fIdx) + 1
                    End If
                End If
                found = True
                Exit For
            End If
        Next fIdx
        If Not found Then
            aggTotal = aggTotal + 1
            aggKeys(aggTotal) = aggKey
            If arrTipo(i) = "TO_DOOR" Then
                aggPuerta(aggTotal) = 1
            ElseIf arrTipo(i) = "PUDO" Then
                If arrRank(i) = 1 Then
                    aggPudo1(aggTotal) = 1
                Else
                    aggPudo2(aggTotal) = 1
                End If
            End If
        End If
    Next i

    ' Ordenar
    Dim tmpStr As String
    Dim tmpL   As Long
    For i = 1 To aggTotal - 1
        For fIdx = 1 To aggTotal - i
            If aggKeys(fIdx) > aggKeys(fIdx + 1) Then
                tmpStr = aggKeys(fIdx)
                aggKeys(fIdx) = aggKeys(fIdx + 1)
                aggKeys(fIdx + 1) = tmpStr
                tmpL = aggPuerta(fIdx)
                aggPuerta(fIdx) = aggPuerta(fIdx + 1)
                aggPuerta(fIdx + 1) = tmpL
                tmpL = aggPudo1(fIdx)
                aggPudo1(fIdx) = aggPudo1(fIdx + 1)
                aggPudo1(fIdx + 1) = tmpL
                tmpL = aggPudo2(fIdx)
                aggPudo2(fIdx) = aggPudo2(fIdx + 1)
                aggPudo2(fIdx + 1) = tmpL
            End If
        Next fIdx
    Next i

    ' Colores
    Dim cBD As Long: cBD = RGB(31, 78, 121)
    Dim cGD As Long: cGD = RGB(55, 86, 35)
    Dim cOD As Long: cOD = RGB(132, 60, 12)
    Dim cBL As Long: cBL = RGB(214, 228, 240)
    Dim cGL As Long: cGL = RGB(226, 239, 218)
    Dim cOL As Long: cOL = RGB(252, 228, 214)
    Dim cST As Long: cST = RGB(189, 215, 238)
    Dim cGR As Long: cGR = RGB(242, 242, 242)
    Dim cWH As Long: cWH = RGB(255, 255, 255)

    ' ============================================================
    ' HOJA RESUMEN GENERAL
    ' ============================================================
    wsRes.Range("A1:B1").Merge
    wsRes.Range("A1").Value = "REPARTIDOR / CP"
    Call FmtHdr(wsRes.Range("A1"), cBD)
    wsRes.Range("C1:F1").Merge
    wsRes.Range("C1").Value = "ENTREGA ORDINARIA"
    Call FmtHdr(wsRes.Range("C1"), cGD)
    wsRes.Range("G1:I1").Merge
    wsRes.Range("G1").Value = "ENTREGA PUDO"
    Call FmtHdr(wsRes.Range("G1"), cOD)

    Dim hdrs(8) As String
    hdrs(0) = "Repartidor"
    hdrs(1) = "Cod. Postal"
    hdrs(2) = "Entregas en puerta"
    hdrs(3) = "PUDO 1a entrega/dia/CP/dir"
    hdrs(4) = "Total Ordinaria"
    hdrs(5) = "% Ordinaria"
    hdrs(6) = "PUDO 2a entrega en adelante"
    hdrs(7) = "Total PUDO"
    hdrs(8) = "TOTAL ENTREGADO"

    Dim hBgs(8) As Long
    hBgs(0) = cBD: hBgs(1) = cBD: hBgs(2) = cGD: hBgs(3) = cGD
    hBgs(4) = cGD: hBgs(5) = cGD: hBgs(6) = cOD: hBgs(7) = cOD: hBgs(8) = cBD

    For i = 1 To 9
        With wsRes.Cells(2, i)
            .Value = hdrs(i - 1)
            .Interior.Color = hBgs(i - 1)
            .Font.Color = cWH
            .Font.Bold = True
            .Font.Name = "Arial"
            .Font.Size = 9
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .WrapText = True
        End With
    Next i

    Dim curRow   As Long:   curRow   = 3
    Dim curRep   As String: curRep   = ""
    Dim repStart As Long:   repStart = 3
    Dim tog      As Boolean: tog     = True
    Dim bg       As Long
    Dim tP As Long: tP = 0
    Dim t1 As Long: t1 = 0
    Dim t2 As Long: t2 = 0
    Dim parts() As String
    Dim rr  As String
    Dim rcp As String
    Dim pu  As Long
    Dim p1  As Long
    Dim p2  As Long
    Dim tot As Long

    For i = 1 To aggTotal
        parts = Split(aggKeys(i), "|")
        rr  = parts(0)
        rcp = parts(1)
        pu  = aggPuerta(i)
        p1  = aggPudo1(i)
        p2  = aggPudo2(i)
        tot = pu + p1 + p2

        If rr <> curRep And curRep <> "" Then
            Call WriteSubtotal(wsRes, curRow, curRep, repStart, curRow - 1, cST, cBD)
            curRow   = curRow + 1
            tog      = Not tog
            repStart = curRow
        End If

        If rr <> curRep Then
            curRep   = rr
            repStart = curRow
        End If

        If tog Then
            bg = cGR
        Else
            bg = cWH
        End If

        wsRes.Cells(curRow, 1).Value               = rr
        wsRes.Cells(curRow, 1).Interior.Color      = bg
        wsRes.Cells(curRow, 1).HorizontalAlignment = xlLeft
        wsRes.Cells(curRow, 1).Font.Name           = "Arial"
        wsRes.Cells(curRow, 1).Font.Size           = 10

        wsRes.Cells(curRow, 2).Value               = rcp
        wsRes.Cells(curRow, 2).Interior.Color      = bg
        wsRes.Cells(curRow, 2).HorizontalAlignment = xlCenter
        wsRes.Cells(curRow, 2).Font.Name           = "Arial"
        wsRes.Cells(curRow, 2).Font.Size           = 10

        Call FmtNum(wsRes.Cells(curRow, 3), pu,      bg,  False)
        Call FmtNum(wsRes.Cells(curRow, 4), p1,      bg,  False)
        Call FmtNum(wsRes.Cells(curRow, 5), pu + p1, cGL, True)

        wsRes.Cells(curRow, 6).Interior.Color      = bg
        wsRes.Cells(curRow, 6).HorizontalAlignment = xlCenter
        wsRes.Cells(curRow, 6).Font.Name           = "Arial"
        wsRes.Cells(curRow, 6).Font.Size           = 10
        wsRes.Cells(curRow, 6).NumberFormat        = "0.0%"
        If tot > 0 Then
            wsRes.Cells(curRow, 6).Value = (pu + p1) / tot
        Else
            wsRes.Cells(curRow, 6).Value = 0
        End If

        Call FmtNum(wsRes.Cells(curRow, 7), p2,  bg,  False)
        Call FmtNum(wsRes.Cells(curRow, 8), p2,  cOL, True)
        Call FmtNum(wsRes.Cells(curRow, 9), tot, cBL, True)

        tP = tP + pu
        t1 = t1 + p1
        t2 = t2 + p2
        curRow = curRow + 1
    Next i

    If curRep <> "" Then
        Call WriteSubtotal(wsRes, curRow, curRep, repStart, curRow - 1, cST, cBD)
        curRow = curRow + 1
    End If

    Dim gtRow As Long
    gtRow = curRow
    With wsRes.Range(wsRes.Cells(gtRow, 1), wsRes.Cells(gtRow, 9))
        .Interior.Color      = cBD
        .Font.Color          = cWH
        .Font.Bold           = True
        .Font.Name           = "Arial"
        .HorizontalAlignment = xlCenter
    End With
    wsRes.Range(wsRes.Cells(gtRow, 1), wsRes.Cells(gtRow, 2)).Merge
    wsRes.Cells(gtRow, 1).Value               = "TOTAL GENERAL"
    wsRes.Cells(gtRow, 1).HorizontalAlignment = xlLeft
    wsRes.Cells(gtRow, 3).Value = tP
    wsRes.Cells(gtRow, 4).Value = t1
    wsRes.Cells(gtRow, 5).Value = tP + t1
    wsRes.Cells(gtRow, 7).Value = t2
    wsRes.Cells(gtRow, 8).Value = t2
    wsRes.Cells(gtRow, 9).Value = tP + t1 + t2
    wsRes.Cells(gtRow, 6).NumberFormat = "0.0%"
    If tP + t1 + t2 > 0 Then
        wsRes.Cells(gtRow, 6).Value = (tP + t1) / (tP + t1 + t2)
    Else
        wsRes.Cells(gtRow, 6).Value = 0
    End If

    With wsRes.Range(wsRes.Cells(1, 1), wsRes.Cells(gtRow, 9)).Borders
        .LineStyle = xlContinuous
        .Weight    = xlThin
        .Color     = RGB(180, 180, 180)
    End With

    wsRes.Columns("A").ColumnWidth = 32
    wsRes.Columns("B").ColumnWidth = 12
    wsRes.Columns("C").ColumnWidth = 16
    wsRes.Columns("D").ColumnWidth = 30
    wsRes.Columns("E").ColumnWidth = 15
    wsRes.Columns("F").ColumnWidth = 12
    wsRes.Columns("G").ColumnWidth = 28
    wsRes.Columns("H").ColumnWidth = 12
    wsRes.Columns("I").ColumnWidth = 15
    wsRes.Rows(1).RowHeight = 28
    wsRes.Rows(2).RowHeight = 42

    wsRes.Activate
    wsRes.Cells(3, 1).Select
    ActiveWindow.FreezePanes = True

    ' ============================================================
    ' HOJAS INDIVIDUALES POR REPARTIDOR
    ' ============================================================
    Dim wsRep     As Worksheet
    Dim sheetName As String
    Dim wRow      As Long
    Dim subOrd    As Long
    Dim subPudo   As Long

    ' Recorrer repartidores (los aggKeys ya están ordenados por rep|cp)
    Dim repActual  As String: repActual = ""
    Dim repAnterior As String: repAnterior = ""

    ' Primera pasada: obtener lista de repartidores únicos en orden
    Dim repList(200)  As String
    Dim repCount      As Long: repCount = 0

    For i = 1 To aggTotal
        parts = Split(aggKeys(i), "|")
        rr = parts(0)
        If rr <> repActual Then
            repActual = rr
            repCount = repCount + 1
            repList(repCount) = rr
        End If
    Next i

    ' Crear hoja para cada repartidor
    Dim idxRep As Long
    For idxRep = 1 To repCount
        repActual = repList(idxRep)

        ' Nombre de hoja válido (máx 31 chars, sin caracteres inválidos)
        sheetName = Left(repActual, 31)
        sheetName = Replace(sheetName, "/", "-")
        sheetName = Replace(sheetName, "\", "-")
        sheetName = Replace(sheetName, ":", "-")
        sheetName = Replace(sheetName, "*", "-")
        sheetName = Replace(sheetName, "?", "-")
        sheetName = Replace(sheetName, "[", "-")
        sheetName = Replace(sheetName, "]", "-")

        Application.DisplayAlerts = False
        On Error Resume Next
        ThisWorkbook.Sheets(sheetName).Delete
        On Error GoTo 0
        Application.DisplayAlerts = True

        Set wsRep = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        wsRep.Name = sheetName
        wsRep.Tab.Color = cBD

        ' --- Cabecera ---
        wsRep.Range("A1:D1").Merge
        With wsRep.Range("A1")
            .Value = repActual
            .Interior.Color      = cBD
            .Font.Color          = cWH
            .Font.Bold           = True
            .Font.Name           = "Arial"
            .Font.Size           = 14
            .HorizontalAlignment = xlLeft
            .VerticalAlignment   = xlCenter
        End With
        wsRep.Rows(1).RowHeight = 36

        wsRep.Range("A2:D2").Merge
        With wsRep.Range("A2")
            .Value = "RESUMEN DE FACTURACION"
            .Interior.Color      = RGB(70, 130, 180)
            .Font.Color          = cWH
            .Font.Bold           = True
            .Font.Name           = "Arial"
            .Font.Size           = 10
            .HorizontalAlignment = xlLeft
            .VerticalAlignment   = xlCenter
        End With
        wsRep.Rows(2).RowHeight = 22

        ' --- Cabecera de tabla ---
        Dim tHdrs(3) As String
        tHdrs(0) = "CONCEPTO"
        tHdrs(1) = "CANTIDAD"
        tHdrs(2) = "TARIFA"
        tHdrs(3) = "IMPORTE"

        For i = 0 To 3
            With wsRep.Cells(4, i + 1)
                .Value = tHdrs(i)
                .Interior.Color      = cBD
                .Font.Color          = cWH
                .Font.Bold           = True
                .Font.Name           = "Arial"
                .Font.Size           = 10
                If i = 0 Then
                    .HorizontalAlignment = xlLeft
                Else
                    .HorizontalAlignment = xlCenter
                End If
                .VerticalAlignment = xlCenter
            End With
        Next i
        wsRep.Rows(4).RowHeight = 22

        wRow = 5

        ' --- Sección ENTREGAS ORDINARIAS ---
        wsRep.Range(wsRep.Cells(wRow, 1), wsRep.Cells(wRow, 4)).Merge
        With wsRep.Cells(wRow, 1)
            .Value = "ENTREGAS ORDINARIAS"
            .Interior.Color      = cGD
            .Font.Color          = cWH
            .Font.Bold           = True
            .Font.Name           = "Arial"
            .Font.Size           = 10
            .HorizontalAlignment = xlLeft
            .VerticalAlignment   = xlCenter
        End With
        wsRep.Rows(wRow).RowHeight = 20
        wRow = wRow + 1

        subOrd = 0

        For i = 1 To aggTotal
            parts = Split(aggKeys(i), "|")
            rr  = parts(0)
            rcp = parts(1)
            If rr = repActual Then
                pu = aggPuerta(i)
                p1 = aggPudo1(i)
                Dim ordCP As Long
                ordCP = pu + p1
                If ordCP > 0 Then
                    ' Concepto
                    wsRep.Cells(wRow, 1).Value               = Chr(8212) & " " & rcp
                    wsRep.Cells(wRow, 1).Interior.Color      = cGR
                    wsRep.Cells(wRow, 1).Font.Name           = "Arial"
                    wsRep.Cells(wRow, 1).Font.Size           = 11
                    wsRep.Cells(wRow, 1).HorizontalAlignment = xlLeft
                    ' Cantidad
                    wsRep.Cells(wRow, 2).Value               = ordCP
                    wsRep.Cells(wRow, 2).Interior.Color      = cGL
                    wsRep.Cells(wRow, 2).Font.Bold           = True
                    wsRep.Cells(wRow, 2).Font.Name           = "Arial"
                    wsRep.Cells(wRow, 2).Font.Size           = 11
                    wsRep.Cells(wRow, 2).HorizontalAlignment = xlCenter
                    ' Tarifa
                    wsRep.Cells(wRow, 3).Value               = ""
                    wsRep.Cells(wRow, 3).Interior.Color      = cGR
                    wsRep.Cells(wRow, 3).NumberFormat        = "#,##0.00 €"
                    wsRep.Cells(wRow, 3).HorizontalAlignment = xlCenter
                    wsRep.Cells(wRow, 3).Font.Name           = "Arial"
                    wsRep.Cells(wRow, 3).Font.Size           = 11
                    ' Importe (fórmula B*C)
                    wsRep.Cells(wRow, 4).Formula             = "=IF(C" & wRow & "="""","""",B" & wRow & "*C" & wRow & ")"
                    wsRep.Cells(wRow, 4).Interior.Color      = cGL
                    wsRep.Cells(wRow, 4).NumberFormat        = "#,##0.00 €"
                    wsRep.Cells(wRow, 4).HorizontalAlignment = xlCenter
                    wsRep.Cells(wRow, 4).Font.Bold           = True
                    wsRep.Cells(wRow, 4).Font.Name           = "Arial"
                    wsRep.Cells(wRow, 4).Font.Size           = 11
                    wsRep.Rows(wRow).RowHeight               = 22
                    subOrd = subOrd + ordCP
                    wRow = wRow + 1
                End If
            End If
        Next i

        ' Subtotal ordinarias
        With wsRep.Cells(wRow, 1)
            .Value = "SUBTOTAL ORDINARIAS"
            .Interior.Color      = cGD
            .Font.Color          = cWH
            .Font.Bold           = True
            .Font.Name           = "Arial"
            .Font.Size           = 10
            .HorizontalAlignment = xlLeft
        End With
        wsRep.Cells(wRow, 2).Value               = subOrd
        wsRep.Cells(wRow, 2).Interior.Color      = cGD
        wsRep.Cells(wRow, 2).Font.Color          = cWH
        wsRep.Cells(wRow, 2).Font.Bold           = True
        wsRep.Cells(wRow, 2).Font.Name           = "Arial"
        wsRep.Cells(wRow, 2).Font.Size           = 10
        wsRep.Cells(wRow, 2).HorizontalAlignment = xlCenter
        wsRep.Cells(wRow, 3).Interior.Color      = cGD
        wsRep.Cells(wRow, 4).Interior.Color      = cGD
        wsRep.Rows(wRow).RowHeight               = 22
        wRow = wRow + 1

        ' Separador
        wsRep.Rows(wRow).RowHeight = 8
        wRow = wRow + 1

        ' --- Sección ENTREGAS PUDO ---
        wsRep.Range(wsRep.Cells(wRow, 1), wsRep.Cells(wRow, 4)).Merge
        With wsRep.Cells(wRow, 1)
            .Value = "ENTREGAS PUDO"
            .Interior.Color      = cOD
            .Font.Color          = cWH
            .Font.Bold           = True
            .Font.Name           = "Arial"
            .Font.Size           = 10
            .HorizontalAlignment = xlLeft
            .VerticalAlignment   = xlCenter
        End With
        wsRep.Rows(wRow).RowHeight = 20
        wRow = wRow + 1

        subPudo = 0

        For i = 1 To aggTotal
            parts = Split(aggKeys(i), "|")
            rr  = parts(0)
            rcp = parts(1)
            If rr = repActual Then
                p2 = aggPudo2(i)
                If p2 > 0 Then
                    wsRep.Cells(wRow, 1).Value               = Chr(8212) & " " & rcp
                    wsRep.Cells(wRow, 1).Interior.Color      = cGR
                    wsRep.Cells(wRow, 1).Font.Name           = "Arial"
                    wsRep.Cells(wRow, 1).Font.Size           = 11
                    wsRep.Cells(wRow, 1).HorizontalAlignment = xlLeft
                    wsRep.Cells(wRow, 2).Value               = p2
                    wsRep.Cells(wRow, 2).Interior.Color      = cOL
                    wsRep.Cells(wRow, 2).Font.Bold           = True
                    wsRep.Cells(wRow, 2).Font.Name           = "Arial"
                    wsRep.Cells(wRow, 2).Font.Size           = 11
                    wsRep.Cells(wRow, 2).HorizontalAlignment = xlCenter
                    wsRep.Cells(wRow, 3).Value               = ""
                    wsRep.Cells(wRow, 3).Interior.Color      = cGR
                    wsRep.Cells(wRow, 3).NumberFormat        = "#,##0.00 €"
                    wsRep.Cells(wRow, 3).HorizontalAlignment = xlCenter
                    wsRep.Cells(wRow, 3).Font.Name           = "Arial"
                    wsRep.Cells(wRow, 3).Font.Size           = 11
                    wsRep.Cells(wRow, 4).Formula             = "=IF(C" & wRow & "="""","""",B" & wRow & "*C" & wRow & ")"
                    wsRep.Cells(wRow, 4).Interior.Color      = cOL
                    wsRep.Cells(wRow, 4).NumberFormat        = "#,##0.00 €"
                    wsRep.Cells(wRow, 4).HorizontalAlignment = xlCenter
                    wsRep.Cells(wRow, 4).Font.Bold           = True
                    wsRep.Cells(wRow, 4).Font.Name           = "Arial"
                    wsRep.Cells(wRow, 4).Font.Size           = 11
                    wsRep.Rows(wRow).RowHeight               = 22
                    subPudo = subPudo + p2
                    wRow = wRow + 1
                End If
            End If
        Next i

        ' Subtotal PUDO
        With wsRep.Cells(wRow, 1)
            .Value = "SUBTOTAL PUDO"
            .Interior.Color      = cOD
            .Font.Color          = cWH
            .Font.Bold           = True
            .Font.Name           = "Arial"
            .Font.Size           = 10
            .HorizontalAlignment = xlLeft
        End With
        wsRep.Cells(wRow, 2).Value               = subPudo
        wsRep.Cells(wRow, 2).Interior.Color      = cOD
        wsRep.Cells(wRow, 2).Font.Color          = cWH
        wsRep.Cells(wRow, 2).Font.Bold           = True
        wsRep.Cells(wRow, 2).Font.Name           = "Arial"
        wsRep.Cells(wRow, 2).Font.Size           = 10
        wsRep.Cells(wRow, 2).HorizontalAlignment = xlCenter
        wsRep.Cells(wRow, 3).Interior.Color      = cOD
        wsRep.Cells(wRow, 4).Interior.Color      = cOD
        wsRep.Rows(wRow).RowHeight               = 22
        wRow = wRow + 1

        ' Separador
        wsRep.Rows(wRow).RowHeight = 10
        wRow = wRow + 1

        ' --- TOTAL ENTREGADO ---
        With wsRep.Cells(wRow, 1)
            .Value = "TOTAL ENTREGADO"
            .Interior.Color      = cBD
            .Font.Color          = cWH
            .Font.Bold           = True
            .Font.Name           = "Arial"
            .Font.Size           = 12
            .HorizontalAlignment = xlLeft
        End With
        wsRep.Cells(wRow, 2).Value               = subOrd + subPudo
        wsRep.Cells(wRow, 2).Interior.Color      = cBD
        wsRep.Cells(wRow, 2).Font.Color          = cWH
        wsRep.Cells(wRow, 2).Font.Bold           = True
        wsRep.Cells(wRow, 2).Font.Name           = "Arial"
        wsRep.Cells(wRow, 2).Font.Size           = 12
        wsRep.Cells(wRow, 2).HorizontalAlignment = xlCenter
        wsRep.Cells(wRow, 3).Interior.Color      = cBD
        wsRep.Cells(wRow, 4).Interior.Color      = cBD
        wsRep.Rows(wRow).RowHeight               = 28

        ' Bordes de toda la tabla
        With wsRep.Range(wsRep.Cells(4, 1), wsRep.Cells(wRow, 4)).Borders
            .LineStyle = xlContinuous
            .Weight    = xlThin
            .Color     = RGB(180, 180, 180)
        End With

        ' Nota
        wRow = wRow + 2
        wsRep.Cells(wRow, 1).Value       = "* Rellena la columna TARIFA para calcular el importe automaticamente."
        wsRep.Cells(wRow, 1).Font.Italic = True
        wsRep.Cells(wRow, 1).Font.Color  = RGB(130, 130, 130)
        wsRep.Cells(wRow, 1).Font.Name   = "Arial"
        wsRep.Cells(wRow, 1).Font.Size   = 9

        ' Anchos de columna
        wsRep.Columns("A").ColumnWidth = 28
        wsRep.Columns("B").ColumnWidth = 12
        wsRep.Columns("C").ColumnWidth = 14
        wsRep.Columns("D").ColumnWidth = 16

    Next idxRep

    wsRes.Activate
    wsRes.Cells(1, 1).Select

    MsgBox "Proceso completado." & vbCrLf & vbCrLf & _
           "Registros procesados: " & n & vbCrLf & _
           "TO_DOOR: " & tP & "   PUDO ordinario: " & t1 & "   PUDO tarifa: " & t2 & vbCrLf & _
           "TOTAL ENTREGADO: " & (tP + t1 + t2) & vbCrLf & vbCrLf & _
           "Hojas individuales creadas: " & repCount, vbInformation, "OK"

Cleanup:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
End Sub

Private Sub FmtHdr(cell As Range, bgColor As Long)
    cell.Interior.Color      = bgColor
    cell.Font.Color          = RGB(255, 255, 255)
    cell.Font.Bold           = True
    cell.Font.Name           = "Arial"
    cell.Font.Size           = 10
    cell.HorizontalAlignment = xlCenter
    cell.VerticalAlignment   = xlCenter
End Sub

Private Sub FmtNum(cell As Range, val As Long, bgColor As Long, bold As Boolean)
    cell.Value               = val
    cell.Interior.Color      = bgColor
    cell.Font.Bold           = bold
    cell.Font.Name           = "Arial"
    cell.Font.Size           = 10
    cell.HorizontalAlignment = xlCenter
    cell.VerticalAlignment   = xlCenter
End Sub

Private Sub WriteSubtotal(wsRes As Worksheet, r As Long, repName As String, _
                           sRow As Long, eRow As Long, bgColor As Long, fontColor As Long)
    wsRes.Range(wsRes.Cells(r, 1), wsRes.Cells(r, 2)).Merge
    wsRes.Cells(r, 1).Value = repName & "  -  SUBTOTAL"
    With wsRes.Range(wsRes.Cells(r, 1), wsRes.Cells(r, 9))
        .Interior.Color = bgColor
        .Font.Color     = fontColor
        .Font.Bold      = True
        .Font.Name      = "Arial"
    End With
    wsRes.Cells(r, 1).HorizontalAlignment = xlLeft

    Dim col As Integer
    Dim tot As Long
    Dim ri  As Long

    For col = 3 To 9
        If col <> 6 Then
            tot = 0
            For ri = sRow To eRow
                tot = tot + CLng(wsRes.Cells(ri, col).Value)
            Next ri
            wsRes.Cells(r, col).Value               = tot
            wsRes.Cells(r, col).HorizontalAlignment = xlCenter
        End If
    Next col

    Dim oOrd As Long
    Dim oTot As Long
    oOrd = CLng(wsRes.Cells(r, 5).Value)
    oTot = CLng(wsRes.Cells(r, 9).Value)
    wsRes.Cells(r, 6).NumberFormat        = "0.0%"
    wsRes.Cells(r, 6).HorizontalAlignment = xlCenter
    If oTot > 0 Then
        wsRes.Cells(r, 6).Value = oOrd / oTot
    Else
        wsRes.Cells(r, 6).Value = 0
    End If
End Sub
