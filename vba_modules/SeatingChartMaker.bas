Attribute VB_Name = "SeatingChartMaker"
' 座席表の描画ロジックと設定シートの入力制御
Option Explicit
Option Private Module

' ---- 入力UI切替 -------------------------------------------------
Public Sub ToggleLayoutInputs()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("設定")
    Dim lt As String: lt = ws.Range("C13").Value

    Application.ScreenUpdating = False

    ws.Range("A17:A20").ClearContents
    ws.Range("C17:C20").Validation.Delete

    Dim r As Range
    For Each r In ws.Range("C17:C20")
        With r
            .Interior.Color = RGB(242, 242, 242)
            .Font.Color = RGB(128, 128, 128)
            .Locked = True
            .Borders.LineStyle = xlContinuous
            .ClearContents
        End With
    Next

    Select Case lt
        Case "スクール形式"
            SetLabel ws, 17, "机の列数（左右方向）"
            SetLabel ws, 18, "机の行数（前後方向）"
            SetLabel ws, 19, "１机あたりの席数"
            EnableCell ws.Range("C17"), ws.Range("C18"), ws.Range("C19")

        Case "シアター形式"
            SetLabel ws, 17, "椅子の列数（左右方向）"
            SetLabel ws, 18, "椅子の行数（前後方向）"
            EnableCell ws.Range("C17"), ws.Range("C18")

        Case "ロの字形式", "コの字形式"
            SetLabel ws, 17, "奥の辺の机数"
            SetLabel ws, 18, "脇の辺の机数"
            SetLabel ws, 19, "１机あたりの席数"
            SetLabel ws, 20, "席の向き"
            EnableCell ws.Range("C17"), ws.Range("C18"), ws.Range("C19"), ws.Range("C20")
            With ws.Range("C20").Validation
                .Delete: .Add Type:=xlValidateList, Formula1:="外側向き,内側向き"
            End With
            If ws.Range("C20").Value = "" Then ws.Range("C20").Value = "外側向き"

        Case "島型形式"
            SetLabel ws, 17, "島の列数（左右方向）"
            SetLabel ws, 18, "島の行数（前後方向）"
            SetLabel ws, 19, "１島の机構成"
            SetLabel ws, 20, "１机あたりの席数"
            EnableCell ws.Range("C17"), ws.Range("C18"), ws.Range("C19"), ws.Range("C20")
            With ws.Range("C19").Validation
                .Delete: .Add Type:=xlValidateList, Formula1:="2x1 (2台),2x2 (4台),2x3 (6台)"
            End With
            If ws.Range("C19").Value = "" Then ws.Range("C19").Value = "2x2 (4台)"
            If ws.Range("C20").Value = "" Then ws.Range("C20").Value = 2

        Case "対面形式"
            SetLabel ws, 17, "列数（左右方向）"
            SetLabel ws, 18, "行数（前後方向）"
            SetLabel ws, 19, "１机片側あたりの席数"
            SetLabel ws, 20, "机の向き"
            EnableCell ws.Range("C17"), ws.Range("C18"), ws.Range("C19"), ws.Range("C20")
            With ws.Range("C20").Validation
                .Delete: .Add Type:=xlValidateList, Formula1:="横置き,縦置き"
            End With
            If ws.Range("C20").Value = "" Then ws.Range("C20").Value = "横置き"
    End Select

    Application.ScreenUpdating = True
End Sub

Private Sub SetLabel(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal txt As String)
    ws.Range("A" & rowNum).Value = txt
End Sub

Private Sub EnableCell(ParamArray arr())
    Dim v
    For Each v In arr
        With v
            .Interior.Color = RGB(255, 242, 204)
            .Font.Color = vbBlack
            .Locked = False
            .Borders.LineStyle = xlContinuous
        End With
    Next
End Sub

' ---- 実行本体 ---------------------------------------------------
Public Sub CreateSeatingChart_Click()
    Dim wsS As Worksheet, wsC As Worksheet
    Dim mName$, mPlace$, lt$, orient$, opt$
    Dim mDate As Date
    Dim p1&, p2&, p3&, total&, pCount&

    On Error GoTo EH
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set wsS = ThisWorkbook.Sheets("設定")
    Set wsC = ThisWorkbook.Sheets("座席表")

    If Not ValidateBasics(wsS) Then GoTo Bye

    With wsS
        mName = .Range("C6").Value
        mDate = CDate(.Range("C7").Value)
        mPlace = .Range("C8").Value
        pCount = Val(.Range("C9").Value)
        lt = .Range("C13").Value
        orient = .Range("C26").Value  ' 出力設定の位置を上へ（C32→C26）
    End With

    If Not ValidateLayoutInputs(wsS, lt) Then GoTo Bye

    ResetChartSheet wsC
    PrepareChartSheet wsC, orient
    DrawHeader wsC, mName, mDate, mPlace

    Select Case lt
        Case "スクール形式"
            p1 = Val(wsS.Range("C17").Value)
            p2 = Val(wsS.Range("C18").Value)
            p3 = Val(wsS.Range("C19").Value)
            total = DrawLayout_School(wsC, p1, p2, p3)

        Case "シアター形式"
            p1 = Val(wsS.Range("C17").Value)
            p2 = Val(wsS.Range("C18").Value)
            total = DrawLayout_Theater(wsC, p1, p2)

        Case "ロの字形式", "コの字形式"
            p1 = Val(wsS.Range("C17").Value)
            p2 = Val(wsS.Range("C18").Value)
            p3 = Val(wsS.Range("C19").Value)
            opt = wsS.Range("C20").Value
            total = DrawLayout_Square(wsC, p1, p2, p3, opt, (lt = "コの字形式"))

        Case "島型形式"
            p1 = Val(wsS.Range("C17").Value)
            p2 = Val(wsS.Range("C18").Value)
            p3 = ParseIslandConfig(wsS.Range("C19").Value)
            total = DrawLayout_Island(wsC, p1, p2, p3, Val(wsS.Range("C20").Value))

        Case "対面形式"
            p1 = Val(wsS.Range("C17").Value)
            p2 = Val(wsS.Range("C18").Value)
            p3 = Val(wsS.Range("C19").Value)
            opt = wsS.Range("C20").Value
            total = DrawLayout_Opposed(wsC, p1, p2, p3, opt)
    End Select

    UpdateStatus wsS, total, pCount
    wsC.Activate
    MsgBox "座席表が作成されました！", vbInformation, "作成完了"

Bye:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Exit Sub

EH:
    MsgBox "エラー: " & Err.Description, vbCritical
    Resume Bye
End Sub

Private Function ValidateBasics(ByVal ws As Worksheet) As Boolean
    If Trim(ws.Range("C6").Value) = "" Then MsgBox "会議名を入力してください。", vbExclamation: Exit Function
    If Not IsDate(ws.Range("C7").Value) Then MsgBox "日時は正しい形式で入力してください。", vbExclamation: Exit Function
    If Trim(ws.Range("C8").Value) = "" Then MsgBox "場所を入力してください。", vbExclamation: Exit Function
    ValidateBasics = True
End Function

Private Function ValidateLayoutInputs(ByVal ws As Worksheet, ByVal lt As String) As Boolean
    Dim miss$
    Select Case lt
        Case "スクール形式"
            If Val(ws.Range("C17").Value) < 1 Then miss = "机の列数"
            If miss = "" And Val(ws.Range("C18").Value) < 1 Then miss = "机の行数"
            If miss = "" And Val(ws.Range("C19").Value) < 1 Then miss = "１机あたりの席数"

        Case "シアター形式"
            If Val(ws.Range("C17").Value) < 1 Then miss = "椅子の列数"
            If miss = "" And Val(ws.Range("C18").Value) < 1 Then miss = "椅子の行数"

        Case "ロの字形式", "コの字形式"
            If Val(ws.Range("C17").Value) < 1 Then miss = "奥の辺の机数"
            If miss = "" And Val(ws.Range("C18").Value) < 1 Then miss = "脇の辺の机数"
            If miss = "" And Val(ws.Range("C19").Value) < 1 Then miss = "１机あたりの席数"
            If miss = "" And (ws.Range("C20").Value <> "内側向き" And ws.Range("C20").Value <> "外側向き") Then miss = "席の向き"

        Case "島型形式"
            If Val(ws.Range("C17").Value) < 1 Then miss = "島の列数"
            If miss = "" And Val(ws.Range("C18").Value) < 1 Then miss = "島の行数"
            If miss = "" And ParseIslandConfig(ws.Range("C19").Value) = 0 Then miss = "１島の机構成"
            If miss = "" And Val(ws.Range("C20").Value) < 1 Then miss = "１机あたりの席数"

        Case "対面形式"
            If Val(ws.Range("C17").Value) < 1 Then miss = "列数"
            If miss = "" And Val(ws.Range("C18").Value) < 1 Then miss = "行数"
            If miss = "" And Val(ws.Range("C19").Value) < 1 Then miss = "１机片側あたりの席数"
            If miss = "" And (ws.Range("C20").Value <> "横置き" And ws.Range("C20").Value <> "縦置き") Then miss = "机の向き"
    End Select

    If miss <> "" Then
        MsgBox "「" & miss & "」を入力（または選択）してください。", vbExclamation
    Else
        ValidateLayoutInputs = True
    End If
End Function

' ---- 共通ユーティリティ ---------------------------------------
Private Sub ResetChartSheet(ByVal ws As Worksheet)
    Dim i As Long
    Application.DisplayAlerts = False
    ws.Cells.Clear
    For i = ws.Shapes.Count To 1 Step -1
        ws.Shapes(i).Delete
    Next
    Application.DisplayAlerts = True
End Sub

Private Sub UpdateStatus(ByVal ws As Worksheet, ByVal totalSeats As Long, ByVal pCount As Long)
    Dim s$: s = "【作成完了】総席数: " & totalSeats & "席"
    If pCount > 0 And totalSeats < pCount Then s = s & "（注意: 参加者 " & pCount & " 名に対し " & (pCount - totalSeats) & " 席不足）"
    ws.Range("B32").Value = s  ' B39→B32
End Sub

Private Sub PrepareChartSheet(ByVal ws As Worksheet, ByVal orientation As String)
    With ws.PageSetup
        .orientation = IIf(orientation = ORIENT_LANDSCAPE, xlLandscape, xlPortrait)
        .PaperSize = xlPaperA4
        .LeftMargin = cm2pt(LEFT_RIGHT_MARGIN_CM)
        .RightMargin = cm2pt(LEFT_RIGHT_MARGIN_CM)
        .TopMargin = cm2pt(TOP_BOTTOM_MARGIN_CM)
        .BottomMargin = cm2pt(TOP_BOTTOM_MARGIN_CM)
        .HeaderMargin = cm2pt(0.5)
        .FooterMargin = cm2pt(0.5)
        .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = 1
    End With
End Sub

Private Sub DrawHeader(ByVal ws As Worksheet, ByVal mName As String, ByVal mDate As Date, ByVal mPlace As String)
    With ws.Range("C2"): .Value = "■ 会議名：": .HorizontalAlignment = xlRight: End With
    With ws.Range("D2:K2"): .Merge: .Value = mName: End With
    With ws.Range("C3"): .Value = "■ 日　時：": .HorizontalAlignment = xlRight: End With
    With ws.Range("D3:K3"): .Merge: .Value = Format(mDate, "yyyy年m月d日"): End With
    With ws.Range("C4"): .Value = "■ 場　所：": .HorizontalAlignment = xlRight: End With
    With ws.Range("D4:K4"): .Merge: .Value = mPlace: End With
    With ws.Range("C2:K4"): .Font.Bold = True: .Font.Size = 12: .VerticalAlignment = xlCenter: End With
    With ws.Range("A6:P6"): .Merge: .Value = "（ 前 方 ）": .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter: .Font.Bold = True: .Font.Size = 14: End With
End Sub

Private Sub CalcLayoutRect(ByVal ws As Worksheet, ByRef pL As Double, ByRef pT As Double, ByRef pW As Double, ByRef pH As Double)
    Dim pageW As Double, pageH As Double
    Dim headerBottom As Double
    headerBottom = ws.Range("A6").top + ws.Range("A6").Height + cm2pt(HEADER_EXTRA_GAP_CM)

    If ws.PageSetup.orientation = xlLandscape Then
        pageW = cm2pt(29.7): pageH = cm2pt(21)
    Else
        pageW = cm2pt(21): pageH = cm2pt(29.7)
    End If

    pL = ws.PageSetup.LeftMargin
    pT = headerBottom
    pW = pageW - ws.PageSetup.LeftMargin - ws.PageSetup.RightMargin
    pH = pageH - ws.PageSetup.BottomMargin - headerBottom
End Sub

Private Function AutoFontSize(ByVal labelText As String, ByVal W As Double, ByVal H As Double) As Double
    Dim n As Long: n = Len(labelText)
    If n = 0 Then AutoFontSize = 8: Exit Function
    AutoFontSize = MaxD(6, MinD(H * 0.65, (W * 0.95) / n * 2.2))
End Function

Private Sub SafeSoftEdge(ByVal shp As Shape, ByVal radius As Double)
    On Error Resume Next: shp.SoftEdge.radius = radius: On Error GoTo 0
End Sub

Private Sub SafeShadow(ByVal shp As Shape, Optional ByVal visible As Boolean = True)
    On Error Resume Next
    shp.Shadow.visible = visible
    shp.Shadow.Type = msoShadow21
    On Error GoTo 0
End Sub

Private Sub ZeroTextMargins(ByVal shp As Shape)
    On Error Resume Next
    shp.TextFrame2.MarginLeft = 0
    shp.TextFrame2.MarginRight = 0
    shp.TextFrame2.MarginTop = 0
    shp.TextFrame2.MarginBottom = 0
    On Error GoTo 0
End Sub

Private Sub AddTable(ByVal ws As Worksheet, ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal H As Double)
    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(msoShapeRectangle, L, T, W, H)
    With shp
        .Fill.visible = msoTrue: .Fill.ForeColor.RGB = TableColor()
        .Line.visible = msoTrue: .Line.ForeColor.RGB = BorderColor(): .Line.Weight = 1
    End With
End Sub

Private Sub AddChair(ByVal ws As Worksheet, ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal H As Double, ByVal num As Long)
    Dim seat As Shape, back As Shape

    Set seat = ws.Shapes.AddShape(msoShapeRoundedRectangle, L, T, W, H)
    With seat
        .Fill.visible = msoTrue: .Fill.ForeColor.RGB = SeatColor()
        .Line.visible = msoFalse
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame.HorizontalAlignment = xlHAlignCenter
        ZeroTextMargins seat
        With .TextFrame2.TextRange
            .Text = CStr(num)
            .Font.name = "Yu Gothic UI"
            .Font.Size = AutoFontSize(CStr(num), W, H)
            .Font.Fill.ForeColor.RGB = vbBlack
        End With
        SafeShadow seat, True
        SafeSoftEdge seat, 0.5
    End With

    Dim backH As Double: backH = H * BACKREST_RATIO
    Set back = ws.Shapes.AddShape(msoShapeRectangle, L + W * 0.15, T - backH * 0.75, W * 0.7, backH)
    With back
        .Fill.ForeColor.RGB = BackColor()
        .Line.visible = msoFalse
        SafeSoftEdge back, 0.5
    End With

    On Error Resume Next
    ws.Shapes.Range(Array(seat.name, back.name)).Group
    On Error GoTo 0
End Sub

' ---- 各レイアウト描画 -----------------------------------------
Private Function DrawLayout_School(ByVal ws As Worksheet, ByVal cols As Long, ByVal rows As Long, ByVal seats As Long) As Long
    Dim pL As Double, pT As Double, pW As Double, pH As Double
    Dim uW As Double, uH As Double, padX As Double, padY As Double
    Dim tblW As Double, tblH As Double, chrW As Double, chrH As Double
    Dim r As Long, c As Long, s As Long, n As Long, gap As Double

    CalcLayoutRect ws, pL, pT, pW, pH
    uW = pW / cols: uH = pH / rows
    padX = uW * PADDING_RATIO_SCHOOL: padY = uH * PADDING_RATIO_SCHOOL

    Dim blockH As Double: blockH = uH - 2 * padY
    tblH = blockH * 0.35
    chrH = blockH - tblH
    tblW = uW - 2 * padX
    chrW = tblW / seats
    gap = cm2pt(CHAIR_TABLE_GAP_CM)

    n = 1
    For r = 1 To rows
        For c = 1 To cols
            Dim uL As Double: uL = pL + (c - 1) * uW
            Dim uT As Double: uT = pT + (r - 1) * uH

            Dim tblL As Double: tblL = uL + padX
            Dim tblT As Double: tblT = uT + padY
            AddTable ws, tblL, tblT, tblW, tblH

            Dim chrT As Double: chrT = tblT + tblH + gap
            For s = 1 To seats
                Dim chrL As Double: chrL = tblL + (s - 1) * chrW
                AddChair ws, chrL, chrT, chrW, chrH - gap, n
                n = n + 1
            Next
        Next
    Next
    DrawLayout_School = n - 1
End Function

Private Function DrawLayout_Theater(ByVal ws As Worksheet, ByVal cols As Long, ByVal rows As Long) As Long
    Dim pL As Double, pT As Double, pW As Double, pH As Double
    Dim uW As Double, uH As Double, chrW As Double, chrH As Double
    Dim r As Long, c As Long, n As Long

    CalcLayoutRect ws, pL, pT, pW, pH
    uW = pW / cols: uH = pH / rows
    chrW = uW * (1 - PADDING_RATIO_THEATER)
    chrH = uH * (1 - PADDING_RATIO_THEATER)

    n = 1
    For r = 1 To rows
        For c = 1 To cols
            Dim chrL As Double: chrL = pL + (c - 1) * uW + (uW - chrW) / 2
            Dim chrT As Double: chrT = pT + (r - 1) * uH + (uH - chrH) / 2
            AddChair ws, chrL, chrT, chrW, chrH, n
            n = n + 1
        Next
    Next
    DrawLayout_Theater = n - 1
End Function

Private Function DrawLayout_Square(ByVal ws As Worksheet, ByVal okuSide As Long, ByVal wakiSide As Long, _
                                   ByVal seatsPerTable As Long, ByVal direction As String, ByVal isUshape As Boolean) As Long
    Dim pL As Double, pT As Double, pW As Double, pH As Double
    Dim ringT As Double, gap As Double, n As Long

    CalcLayoutRect ws, pL, pT, pW, pH
    gap = cm2pt(CHAIR_TABLE_GAP_CM)

    If direction = "外側向き" And Not isUshape Then
        Dim tmpCs As Double
        tmpCs = MinD((pW / okuSide) * 0.9 / seatsPerTable, MinD(pH, pW) * RING_THICK_RATIO) * CHAIR_FACE_RATIO
        pT = pT + (tmpCs + gap): pH = pH - (tmpCs + gap)
    End If

    ringT = MinD(pW, pH) * RING_THICK_RATIO
    n = 1

    Dim i As Long, s As Long

    ' 上辺（U字でない場合のみ）
    If Not isUshape Then
        Dim cellWTop As Double: cellWTop = pW / okuSide
        Dim tblWTop As Double: tblWTop = cellWTop * 0.9
        For i = 1 To okuSide
            Dim lTop As Double: lTop = pL + (i - 1) * cellWTop + (cellWTop - tblWTop) / 2
            AddTable ws, lTop, pT, tblWTop, ringT
            Dim csTop As Double: csTop = MinD(tblWTop / seatsPerTable, ringT) * CHAIR_FACE_RATIO
            If direction = "内側向き" Then
                For s = 1 To seatsPerTable
                    AddChair ws, lTop + (s - 0.5) * (tblWTop / seatsPerTable) - csTop / 2, pT + ringT + gap, csTop, csTop, n: n = n + 1
                Next
            Else
                For s = 1 To seatsPerTable
                    AddChair ws, lTop + (s - 0.5) * (tblWTop / seatsPerTable) - csTop / 2, pT - csTop - gap, csTop, csTop, n: n = n + 1
                Next
            End If
        Next
    End If

    ' 右辺（上→下）
    Dim cellHR As Double: cellHR = pH / wakiSide
    For i = 1 To wakiSide
        Dim lR As Double: lR = pL + pW - ringT
        Dim tR As Double: tR = pT + (i - 1) * cellHR + (cellHR - cellHR * 0.9) / 2
        AddTable ws, lR, tR, ringT, cellHR * 0.9
        Dim csR As Double: csR = MinD((cellHR * 0.9) / seatsPerTable, ringT) * CHAIR_FACE_RATIO
        If direction = "内側向き" Then
            For s = 1 To seatsPerTable
                AddChair ws, lR - csR - gap, tR + (s - 0.5) * ((cellHR * 0.9) / seatsPerTable) - csR / 2, csR, csR, n: n = n + 1
            Next
        Else
            For s = 1 To seatsPerTable
                AddChair ws, lR + ringT + gap, tR + (s - 0.5) * ((cellHR * 0.9) / seatsPerTable) - csR / 2, csR, csR, n: n = n + 1
            Next
        End If
    Next

    ' 下辺（右→左）
    Dim cellWBot As Double: cellWBot = pW / okuSide
    Dim tblWBot As Double: tblWBot = cellWBot * 0.9
    For i = okuSide To 1 Step -1
        Dim lBot As Double: lBot = pL + (i - 1) * cellWBot + (cellWBot - tblWBot) / 2
        Dim tBot As Double: tBot = pT + pH - ringT
        AddTable ws, lBot, tBot, tblWBot, ringT
        Dim csB As Double: csB = MinD(tblWBot / seatsPerTable, ringT) * CHAIR_FACE_RATIO
        If direction = "内側向き" Then
            For s = 1 To seatsPerTable
                AddChair ws, lBot + (seatsPerTable - s + 0.5) * (tblWBot / seatsPerTable) - csB / 2, tBot - csB - gap, csB, csB, n: n = n + 1
            Next
        Else
            For s = 1 To seatsPerTable
                AddChair ws, lBot + (seatsPerTable - s + 0.5) * (tblWBot / seatsPerTable) - csB / 2, tBot + ringT + gap, csB, csB, n: n = n + 1
            Next
        End If
    Next

    ' 左辺（下→上）
    Dim cellHL As Double: cellHL = pH / wakiSide
    For i = wakiSide To 1 Step -1
        Dim lL As Double: lL = pL
        Dim tl As Double: tl = pT + (i - 1) * cellHL + (cellHL - cellHL * 0.9) / 2
        AddTable ws, lL, tl, ringT, cellHL * 0.9
        Dim csL As Double: csL = MinD((cellHL * 0.9) / seatsPerTable, ringT) * CHAIR_FACE_RATIO
        If direction = "内側向き" Then
            For s = 1 To seatsPerTable
                AddChair ws, lL + ringT + gap, tl + (seatsPerTable - s + 0.5) * ((cellHL * 0.9) / seatsPerTable) - csL / 2, csL, csL, n: n = n + 1
            Next
        Else
            For s = 1 To seatsPerTable
                AddChair ws, lL - csL - gap, tl + (seatsPerTable - s + 0.5) * ((cellHL * 0.9) / seatsPerTable) - csL / 2, csL, csL, n: n = n + 1
            Next
        End If
    Next

    DrawLayout_Square = n - 1
End Function

' 島型：椅子はセル境界でクランプ（隣島と重ならない）
Private Function DrawLayout_Island(ByVal ws As Worksheet, ByVal islandCols As Long, ByVal islandRows As Long, _
                                   ByVal config As Long, ByVal seatsPerTable As Long) As Long
    Dim pL As Double, pT As Double, pW As Double, pH As Double
    CalcLayoutRect ws, pL, pT, pW, pH

    Dim uW As Double: uW = pW / islandCols
    Dim uH As Double: uH = pH / islandRows
    Dim padX As Double: padX = uW * 0.08
    Dim padY As Double: padY = uH * 0.08
    Dim gap As Double: gap = cm2pt(CHAIR_TABLE_GAP_CM)
    Dim SAFE As Double: SAFE = gap * 0.6

    Dim tCols As Long, tRows As Long
    Select Case config
        Case 21: tCols = 2: tRows = 1
        Case 22: tCols = 2: tRows = 2
        Case 23: tCols = 2: tRows = 3
        Case Else: DrawLayout_Island = 0: Exit Function
    End Select

    Dim order As Collection: Set order = SpiralOrder(islandCols, islandRows)
    Dim pos As Variant, n As Long: n = 1

    For Each pos In order
        Dim rr As Long: rr = pos(0)
        Dim cc As Long: cc = pos(1)

        Dim cellL As Double: cellL = pL + (cc - 1) * uW
        Dim cellT As Double: cellT = pT + (rr - 1) * uH
        Dim cellW As Double: cellW = uW
        Dim cellH As Double: cellH = uH

        Dim iL As Double: iL = cellL + padX
        Dim iT As Double: iT = cellT + padY
        Dim iW As Double: iW = cellW - 2 * padX
        Dim iH As Double: iH = cellH - 2 * padY

        Dim cellWIn As Double: cellWIn = iW / tCols
        Dim cellHIn As Double: cellHIn = iH / tRows
        Dim jr As Long, ic As Long
        For jr = 1 To tRows
            For ic = 1 To tCols
                AddTable ws, iL + (ic - 1) * cellWIn + cellWIn * 0.05, _
                           iT + (jr - 1) * cellHIn + cellHIn * 0.05, _
                           cellWIn * 0.9, cellHIn * 0.9
            Next ic
        Next jr

        Dim spanTop As Long:  spanTop = tCols * seatsPerTable
        Dim spanSide As Long: spanSide = tRows * seatsPerTable
        Dim pitchTop As Double:  pitchTop = iW / spanTop
        Dim pitchSide As Double: pitchSide = iH / spanSide

        Dim cs As Double
        cs = MinD(MinD(pitchTop * 0.8, pitchSide * 0.8), MinD((cellW - iW) / 2, (cellH - iH) / 2) * 0.9)
        If cs <= 0 Then cs = MinD(pitchTop, pitchSide) * 0.6

        Dim k As Long, x As Double, y As Double

        ' 上辺
        y = cellT + SAFE
        For k = 1 To spanTop
            x = iL + (k - 0.5) * pitchTop - cs / 2
            AddChair ws, x, y, cs, cs, n: n = n + 1
        Next

        ' 右辺
        x = cellL + cellW - SAFE - cs
        For k = 1 To spanSide
            y = iT + (k - 0.5) * pitchSide - cs / 2
            AddChair ws, x, y, cs, cs, n: n = n + 1
        Next

        ' 下辺
        y = cellT + cellH - SAFE - cs
        For k = spanTop To 1 Step -1
            x = iL + (k - 0.5) * pitchTop - cs / 2
            AddChair ws, x, y, cs, cs, n: n = n + 1
        Next

        ' 左辺
        x = cellL + SAFE
        For k = spanSide To 1 Step -1
            y = iT + (k - 0.5) * pitchSide - cs / 2
            AddChair ws, x, y, cs, cs, n: n = n + 1
        Next
    Next pos

    DrawLayout_Island = n - 1
End Function

Private Function DrawLayout_Opposed(ByVal ws As Worksheet, ByVal cols As Long, ByVal totalRows As Long, _
                                    ByVal seatsPerSide As Long, ByVal tableOrientation As String) As Long
    Dim pL As Double, pT As Double, pW As Double, pH As Double
    Dim bandGap As Double: bandGap = cm2pt(1.6)
    Dim topRows As Long, botRows As Long
    Dim bandH As Double, unitW As Double, unitHT As Double, unitHB As Double
    Dim tblW As Double, tblH As Double, n As Long
    Dim r As Long, c As Long, s As Long
    Dim gap As Double: gap = cm2pt(CHAIR_TABLE_GAP_CM)

    CalcLayoutRect ws, pL, pT, pW, pH

    topRows = (totalRows + 1) \ 2
    botRows = totalRows \ 2

    bandH = (pH - bandGap) / 2
    unitW = pW / cols

    ' IIf だと 0 除算の恐れがあるため通常の If で計算
    If topRows > 0 Then unitHT = bandH / topRows Else unitHT = 0
    If botRows > 0 Then unitHB = bandH / botRows Else unitHB = 0

    Dim effUnit As Double
    If topRows > 0 And botRows > 0 Then
        effUnit = MinD(unitHT, unitHB)
    Else
        effUnit = MaxD(unitHT, unitHB)
    End If

    If tableOrientation = "横置き" Then
        tblW = unitW * 0.9:  tblH = effUnit * 0.44
    Else
        tblW = unitW * 0.44: tblH = effUnit * 0.9
    End If

    Dim csH As Double, csV As Double
    If tableOrientation = "横置き" Then
        csH = MinD(tblW / seatsPerSide, effUnit * 0.28) * CHAIR_FACE_RATIO
    Else
        csV = MinD(tblH / seatsPerSide, unitW * 0.28) * CHAIR_FACE_RATIO
    End If

    n = 1

    ' 上帯
    If topRows > 0 Then
        For r = 1 To topRows
            For c = 1 To cols
                Dim tl As Double: tl = pL + (c - 1) * unitW + (unitW - tblW) / 2
                Dim tt As Double: tt = pT + (r - 1) * unitHT + (unitHT - tblH) / 2
                AddTable ws, tl, tt, tblW, tblH
                If tableOrientation = "横置き" Then
                    For s = 1 To seatsPerSide
                        Dim x As Double: x = tl + (s - 0.5) * (tblW / seatsPerSide) - csH / 2
                        AddChair ws, x, tt - csH - gap, csH, csH, n: n = n + 1  ' 外側
                        AddChair ws, x, tt + tblH + gap, csH, csH, n: n = n + 1  ' 内側
                    Next
                Else
                    For s = 1 To seatsPerSide
                        Dim y As Double: y = tt + (s - 0.5) * (tblH / seatsPerSide) - csV / 2
                        AddChair ws, tl - csV - gap, y, csV, csV, n: n = n + 1  ' 外側
                        AddChair ws, tl + tblW + gap, y, csV, csV, n: n = n + 1  ' 内側
                    Next
                End If
            Next c
        Next r
    End If

    ' 下帯
    If botRows > 0 Then
        Dim baseT As Double: baseT = pT + bandH + bandGap
        For r = 1 To botRows
            For c = 1 To cols
                Dim tl2 As Double: tl2 = pL + (c - 1) * unitW + (unitW - tblW) / 2
                Dim tt2 As Double: tt2 = baseT + (r - 1) * unitHB + (unitHB - tblH) / 2
                AddTable ws, tl2, tt2, tblW, tblH
                If tableOrientation = "横置き" Then
                    For s = 1 To seatsPerSide
                        Dim x2 As Double: x2 = tl2 + (s - 0.5) * (tblW / seatsPerSide) - csH / 2
                        AddChair ws, x2, tt2 - csH - gap, csH, csH, n: n = n + 1  ' 内側
                        AddChair ws, x2, tt2 + tblH + gap, csH, csH, n: n = n + 1  ' 外側
                    Next
                Else
                    For s = 1 To seatsPerSide
                        Dim y2 As Double: y2 = tt2 + (s - 0.5) * (tblH / seatsPerSide) - csV / 2
                        AddChair ws, tl2 + tblW + gap, y2, csV, csV, n: n = n + 1  ' 外側
                        AddChair ws, tl2 - csV - gap, y2, csV, csV, n: n = n + 1  ' 内側
                    Next
                End If
            Next c
        Next r
    End If

    DrawLayout_Opposed = n - 1
End Function

Private Function ParseIslandConfig(ByVal s As String) As Long
    s = Replace(s, " ", "")
    If InStr(1, s, "2x1") > 0 Then ParseIslandConfig = 21: Exit Function
    If InStr(1, s, "2x2") > 0 Then ParseIslandConfig = 22: Exit Function
    If InStr(1, s, "2x3") > 0 Then ParseIslandConfig = 23: Exit Function
    ParseIslandConfig = 0
End Function

Private Function SpiralOrder(ByVal cols As Long, ByVal rows As Long) As Collection
    Dim res As New Collection
    Dim top As Long: top = 1
    Dim left As Long: left = 1
    Dim bottom As Long: bottom = rows
    Dim right As Long: right = cols
    Dim c As Long, r As Long

    Do While left <= right And top <= bottom
        For c = left To right: res.Add Array(top, c): Next c
        For r = top + 1 To bottom: res.Add Array(r, right): Next r
        If top < bottom Then
            For c = right - 1 To left Step -1: res.Add Array(bottom, c): Next c
        End If
        If left < right Then
            For r = bottom - 1 To top + 1 Step -1: res.Add Array(r, left): Next r
        End If
        top = top + 1: left = left + 1: bottom = bottom - 1: right = right - 1
    Loop
    Set SpiralOrder = res
End Function


