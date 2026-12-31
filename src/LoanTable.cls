VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LoanTable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'Loanシートを検索し、結果シートに表示するクラス。結果のクリアも行う
Private Const RESULT_SHEET As String = "結果シート"
Private Const HEADER_ROW As Long = 3    '1行目はボタンの場所

'「計算」メソッド。当てはまるデータを結果シートに表示し、件数を返す
Public Function Calculate(ByVal cust As Customer) As Long
    Dim sql As ExecuteSQL
    Dim rs As Object

    Set sql = New ExecuteSQL
    sql.OpenBook ThisWorkbook

    'SQL の ? は、1つ目が年齢、2つ目が年収
    Set rs = sql.SelectRows(LoanSql(), cust.Age, cust.Income)
    Calculate = rs.RecordCount
    WriteResult rs, ThisWorkbook.Worksheets(RESULT_SHEET)
    rs.Close
End Function

'結果シートのデータを消す。見出しの行は残す。データがなくても問題ない
Public Sub ClearResult()
    With ThisWorkbook.Worksheets(RESULT_SHEET)
        .Rows((HEADER_ROW + 1) & ":" & .Rows.Count).Clear
    End With
End Sub

'Loanシートの年齢と年収は文字列なので、CCur で数値にしてから比べる
Private Function LoanSql() As String
    LoanSql = _
        "SELECT * " & _
        "FROM ([Loanシート$] AS Lt " & _
        "INNER JOIN [銀行シート$] AS Bk ON Lt.[銀行コード] = Bk.[銀行コード]) " & _
        "INNER JOIN [地域シート$] AS Rg ON Lt.[地域コード] = Rg.[地域コード] " & _
        "WHERE IIf(IsNumeric(Lt.[年齢]), CCur(Lt.[年齢]), NULL) < ? " & _
        "AND IIf(IsNumeric(Lt.[年収]), CCur(Lt.[年収]), NULL) > ?"
End Function

'見出し(SQL の列名)とデータを配列にまとめ、一括で書く
Private Sub WriteResult(ByVal rs As Object, ByVal ws As Worksheet)
    Dim data() As Variant
    Dim r As Long
    Dim c As Long

    ReDim data(0 To rs.RecordCount, 1 To rs.Fields.Count)
    For c = 1 To rs.Fields.Count
        data(0, c) = rs.Fields(c - 1).Name
    Next c

    Do Until rs.EOF
        r = r + 1
        For c = 1 To rs.Fields.Count
            data(r, c) = rs.Fields(c - 1).Value & ""    '空セルの Null を "" にする
        Next c
        rs.MoveNext
    Loop

    ClearResult    '前の結果を残さない
    With ws.Cells(HEADER_ROW, 1).Resize(rs.RecordCount + 1, rs.Fields.Count)
        .NumberFormat = "@"    'コードの先頭の 0 を残す
        .Value = data
        .Rows(1).Font.Bold = True
        .Columns.AutoFit
    End With
End Sub
