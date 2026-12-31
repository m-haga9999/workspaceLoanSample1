VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ExecuteSQL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'ブックの一時コピーに ADO で接続し、SELECT を実行するクラス
Private Const AD_USE_CLIENT As Long = 3
Private Const AD_OPEN_STATIC As Long = 3
Private Const AD_LOCK_READ_ONLY As Long = 1
Private Const AD_PARAM_INPUT As Long = 1
Private Const AD_INTEGER As Long = 3
Private Const AD_CURRENCY As Long = 6
Private Const AD_VAR_WCHAR As Long = 202

Private mConn As Object
Private mTempPath As String

Public Sub OpenBook(ByVal wb As Workbook)
    CloseBook

    '開いているブックに直接つながず、コピーを読む。未保存の変更も反映される
    mTempPath = Environ$("TEMP") & "\LoanSample_" & Format$(Now, "yyyymmddhhnnss") & ".xlsm"
    wb.SaveCopyAs mTempPath

    Set mConn = CreateObject("ADODB.Connection")
    mConn.Open "Provider=Microsoft.ACE.OLEDB.12.0;" & _
               "Data Source=" & mTempPath & ";" & _
               "Extended Properties=""Excel 12.0 Macro;HDR=YES;IMEX=1"";"
End Sub

'SQL の ? に values を順番に入れて実行する。結果を読み終わるまで接続を閉じないこと
Public Function SelectRows(ByVal sqlText As String, ParamArray values() As Variant) As Object
    Dim cmd As Object
    Dim rs As Object
    Dim i As Long

    Set cmd = CreateObject("ADODB.Command")
    Set cmd.ActiveConnection = mConn
    cmd.CommandText = sqlText
    For i = LBound(values) To UBound(values)
        AddParameter cmd, values(i)
    Next i

    Set rs = CreateObject("ADODB.Recordset")
    rs.CursorLocation = AD_USE_CLIENT
    rs.Open cmd, , AD_OPEN_STATIC, AD_LOCK_READ_ONLY

    Set SelectRows = rs
End Function

Private Sub AddParameter(ByVal cmd As Object, ByVal value As Variant)
    Select Case VarType(value)
        Case vbInteger, vbLong
            cmd.Parameters.Append cmd.CreateParameter("", AD_INTEGER, AD_PARAM_INPUT, , value)
        Case vbCurrency
            cmd.Parameters.Append cmd.CreateParameter("", AD_CURRENCY, AD_PARAM_INPUT, , value)
        Case Else
            cmd.Parameters.Append cmd.CreateParameter("", AD_VAR_WCHAR, AD_PARAM_INPUT, 255, CStr(value))
    End Select
End Sub

Public Sub CloseBook()
    On Error Resume Next    '後始末なので、失敗しても続ける
    If Not mConn Is Nothing Then mConn.Close
    Set mConn = Nothing
    If Len(mTempPath) > 0 Then Kill mTempPath
    mTempPath = ""
End Sub

Private Sub Class_Terminate()
    CloseBook
End Sub
