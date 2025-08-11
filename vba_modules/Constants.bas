Attribute VB_Name = "Constants"
Option Explicit

Public Const ORIENT_LANDSCAPE As String = "A4 横向き"
Public Const ORIENT_PORTRAIT  As String = "A4 縦向き"

' 余白・安全帯
Public Const LEFT_RIGHT_MARGIN_CM As Double = 1#
Public Const TOP_BOTTOM_MARGIN_CM As Double = 0.8
Public Const HEADER_EXTRA_GAP_CM  As Double = 0.5
Public Const CHAIR_TABLE_GAP_CM   As Double = 0.18

' レイアウト比率
Public Const PADDING_RATIO_SCHOOL  As Double = 0.15
Public Const PADDING_RATIO_THEATER As Double = 0.2

' イス形状比
Public Const BACKREST_RATIO     As Double = 0.35
Public Const CHAIR_FACE_RATIO   As Double = 0.55

' ロ／コの字の帯厚（紙面短辺基準）
Public Const RING_THICK_RATIO   As Double = 0.11

' 島の中央通路
Public Const AISLE_ISLAND_CM     As Double = 1.6
Public Const AISLE_ISLAND_MAX_CM As Double = 2#

' 色
Public Function SeatColor() As Long: SeatColor = RGB(221, 235, 247): End Function
Public Function BackColor() As Long: BackColor = RGB(201, 221, 242): End Function
Public Function TableColor() As Long: TableColor = RGB(249, 249, 249): End Function
Public Function BorderColor() As Long: BorderColor = RGB(102, 102, 102): End Function

Public Function cm2pt(ByVal cm As Double) As Double
    cm2pt = Application.CentimetersToPoints(cm)
End Function

Public Function MinD(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then MinD = a Else MinD = b
End Function

Public Function MaxD(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then MaxD = a Else MaxD = b
End Function
