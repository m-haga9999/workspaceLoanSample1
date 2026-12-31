VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Bank"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'銀行シートの1行分(スケルトン。今は使っていない)
Public BankCode As String       'キー
Public BankName As String

Public Sub LoadFrom(ByVal rs As Object)
    'TODO: Recordset の現在行を各項目に入れる
End Sub
