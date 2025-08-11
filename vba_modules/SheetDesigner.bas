Attribute VB_Name = "SheetDesigner"
' シート生成・UI配置
Option Explicit

Public Sub DesignSheets()
    On Error GoTo EH
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    PrepareWorksheets
    DesignSettingsSheet
    DesignAssetsSheet
    AddCreateButton
    SeatingChartMaker.ToggleLayoutInputs

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    ThisWorkbook.Sheets("設定").Activate
    MsgBox "シートの設計が完了しました。『座席表を作成！』を押してください。", vbInformation, "設定完了"
    Exit Sub
EH:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "設計中にエラー: " & Err.Description, vbCritical
End Sub

Private Sub PrepareWorksheets()
    Dim ws As Worksheet, i As Long, nm

    ' 不要シート削除（必須3シート以外）
    For i = ThisWorkbook.Worksheets.Count To 1 Step -1
        Set ws = ThisWorkbook.Worksheets(i)
        If ws.name <> "設定" And ws.name <> "座席表" And ws.name <> "資材置き場" Then
            If ThisWorkbook.Worksheets.Count > 1 Then ws.Delete
        End If
    Next

    ' 必須3シートの用意と初期化
    For Each nm In Array("設定", "座席表", "資材置き場")
        On Error Resume Next: Set ws = ThisWorkbook.Sheets(nm): On Error GoTo 0
        If ws Is Nothing Then
            Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
            ws.name = nm
        Else
            Application.DisplayAlerts = False: ws.Cells.Clear: Application.DisplayAlerts = True
            If ws.Shapes.Count > 0 Then
                Dim j As Long
                For j = ws.Shapes.Count To 1 Step -1: ws.Shapes(j).Delete: Next
            End If
        End If
        Set ws = Nothing
    Next nm

    ' 並び順
    ThisWorkbook.Sheets("資材置き場").Move Before:=ThisWorkbook.Sheets(1)
    ThisWorkbook.Sheets("座席表").Move Before:=ThisWorkbook.Sheets(1)
    ThisWorkbook.Sheets("設定").Move Before:=ThisWorkbook.Sheets(1)
End Sub

' ④ 出力設定ブロック・完了メッセージ・用紙向きの位置を上に再配置
Private Sub DesignSettingsSheet()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("設定")
    Dim sectionTitles, cell, adr

    ws.Activate: ActiveWindow.DisplayGridlines = True
    ws.Columns("A").ColumnWidth = 30: ws.Columns("C").ColumnWidth = 30

    With ws.Range("B2:D2")
        .Merge: .Value = "会議座席表 自動作成ツール"
        .HorizontalAlignment = xlCenter: .Font.Bold = True
        .Font.Color = vbWhite: .Font.Size = 16: .Interior.Color = RGB(0, 51, 102)
    End With

    sectionTitles = Array("B4", "B11", "B15", "B24")
    For Each cell In sectionTitles
        With ws.Range(cell & ":" & "D" & Mid(cell, 2))
            .Merge: .Font.Bold = True: .Interior.Color = RGB(221, 235, 247)
        End With
    Next

    ws.Range("B4").Value = " ① 基本情報を入力"
    ws.Range("A6").Value = "会議名"
    ws.Range("A7").Value = "日時"
    ws.Range("A8").Value = "場所"
    ws.Range("A9").Value = "総参加者数（目安）": ws.Range("E9").Value = "名"

    ws.Range("B11").Value = " ② レイアウトを選択": ws.Range("A13").Value = "会議レイアウト"
    ws.Range("B15").Value = " ③ レイアウト詳細設定"

    ws.Range("B24").Value = " ④ 出力設定": ws.Range("A26").Value = "用紙の向き"

    ws.Range("A6:A9, A13, A17:A20, A26").HorizontalAlignment = xlRight
    With ws.Range("B32:E33"): .Merge: .Font.Color = vbRed: End With

    For Each adr In Array("C6", "C7", "C8", "C9", "C13", "C17", "C18", "C19", "C20", "C26")
        With ws.Range(adr)
            .Interior.Color = RGB(255, 242, 204)
            .Borders.LineStyle = xlContinuous
        End With
    Next

    With ws.Range("C13").Validation
        .Delete: .Add Type:=xlValidateList, Formula1:="スクール形式,シアター形式,ロの字形式,コの字形式,島型形式,対面形式"
    End With
    ws.Range("C13").Value = "スクール形式"

    With ws.Range("C26").Validation
        .Delete: .Add Type:=xlValidateList, Formula1:=ORIENT_LANDSCAPE & "," & ORIENT_PORTRAIT
    End With
    ws.Range("C26").Value = ORIENT_LANDSCAPE

    ws.Range("C19").Validation.Delete: ws.Range("C20").Validation.Delete

    With ws.PageSetup
        .orientation = xlPortrait
        .PaperSize = xlPaperA4
        .LeftMargin = cm2pt(1.3): .RightMargin = cm2pt(1.3)
        .TopMargin = cm2pt(1.2): .BottomMargin = cm2pt(1.2)
        .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = 1
        .PrintArea = ws.Range("A1:E34").Address
    End With
End Sub

Private Sub DesignAssetsSheet()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("資材置き場")
    Dim shp As Shape, lbl As Shape, frame As Shape, surface As Shape
    Dim rowH As Double: rowH = ws.rows(1).Height

    ws.Activate: ActiveWindow.DisplayGridlines = False

    With ws.Range("A1:I2")
        .Merge
        .Value = "【使い方】以下のパーツをコピーし『座席表』へ貼り付けて自由に配置してください。"
        .Font.Bold = True
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With

    ' 演台
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, 80, 70, 140, 55)
    With shp
        .Fill.ForeColor.RGB = SeatColor()
        .Line.ForeColor.RGB = RGB(0, 51, 102)
        .Line.Weight = 1.5
        With .TextFrame2.TextRange: .Font.Bold = True: .Font.Size = 11: .Text = "演台": .Font.Fill.ForeColor.RGB = vbBlack: End With
        .TextFrame2.VerticalAnchor = msoAnchorMiddle: .TextFrame.HorizontalAlignment = xlHAlignCenter
        .Shadow.Type = msoShadow21
    End With

    ' 司会席
    Set shp = ws.Shapes.AddShape(msoShapeRectangle, 95, 140, 110, 45)
    With shp
        .Fill.ForeColor.RGB = TableColor()
        .Line.ForeColor.RGB = RGB(0, 51, 102)
        .Line.Weight = 1.5
        With .TextFrame2.TextRange: .Font.Bold = True: .Font.Size = 11: .Text = "司会席": .Font.Fill.ForeColor.RGB = vbBlack: End With
        .TextFrame2.VerticalAnchor = msoAnchorMiddle: .TextFrame.HorizontalAlignment = xlHAlignCenter
    End With

    ' スクリーン
    Set frame = ws.Shapes.AddShape(msoShapeRectangle, 80, 210, 300, 150): frame.name = "ScreenFrame"
    frame.Fill.ForeColor.RGB = RGB(40, 40, 40): frame.Line.visible = msoFalse
    Set surface = ws.Shapes.AddShape(msoShapeRectangle, 86, 216, 288, 138): surface.name = "ScreenSurface"
    surface.Fill.ForeColor.RGB = vbWhite: surface.Line.visible = msoFalse
    Set lbl = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, 86, 216, 288, 20): lbl.name = "ScreenLabel"
    With lbl
        .top = surface.top + surface.Height - (rowH * 3)
        .Fill.visible = msoFalse: .Line.visible = msoFalse
        With .TextFrame2.TextRange: .Text = "スクリーン": .Font.Fill.ForeColor.RGB = RGB(80, 80, 80): .Font.Size = 11: .Font.Bold = True: End With
        .TextFrame.HorizontalAlignment = xlHAlignCenter
    End With
    ws.Shapes.Range(Array("ScreenFrame", "ScreenSurface", "ScreenLabel")).Group

    ' 入口
    Set shp = ws.Shapes.AddShape(msoShapeRightArrow, 80, 400, 120, 50)
    With shp
        .Fill.ForeColor.RGB = SeatColor()
        .Line.ForeColor.RGB = RGB(0, 51, 102)
        .Line.Weight = 1.5
        With .TextFrame2.TextRange: .Font.Bold = True: .Font.Size = 11: .Text = "入口": .Font.Fill.ForeColor.RGB = vbBlack: End With
        .TextFrame2.VerticalAnchor = msoAnchorMiddle: .TextFrame.HorizontalAlignment = xlHAlignCenter
    End With

    ' パーテーション
    Dim yLine As Double
    yLine = ws.Range("B27").top + ws.rows(27).Height / 2
    Set shp = ws.Shapes.AddLine(ws.Range("B27").left, yLine, ws.Range("H27").left + ws.Range("H27").Width, yLine)
    With shp.Line: .Weight = 2.5: .DashStyle = msoLineDash: .ForeColor.RGB = RGB(100, 100, 100): End With

    With ws.Range("B26:H26")
        .Merge: .Value = "パーテーション"
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlBottom
        .Font.Color = RGB(80, 80, 80)
    End With

    ws.Range("J1").Select
End Sub

' 作成ボタンを上側に配置（B28:D30）
Private Sub AddCreateButton()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("設定")
    Dim tgt As Range:     Set tgt = ws.Range("B28:D30")
    Dim btn As Button

    SafeDeleteControl ws, "btnCreateChart"

    Set btn = ws.Buttons.Add(tgt.left, tgt.top, tgt.Width, tgt.Height)
    With btn
        .name = "btnCreateChart"
        .OnAction = "SeatingChartMaker.CreateSeatingChart_Click"
        .Caption = "座席表を作成！"
        .Font.name = "Yu Gothic UI"
        .Font.Size = 16
        .Font.Bold = True
    End With
End Sub

' 既存ボタン安全削除（フォームボタンも Shape として削除）
Private Sub SafeDeleteControl(ByVal ws As Worksheet, ByVal ctrlName As String)
    Dim i As Long
    On Error Resume Next
    For i = ws.Shapes.Count To 1 Step -1
        If LCase$(ws.Shapes(i).name) = LCase$(ctrlName) Then ws.Shapes(i).Delete
    Next
    On Error GoTo 0
End Sub

