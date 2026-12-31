VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Bukken"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'物件シートの1行分(スケルトン。今は使っていない)
Public BukkenId As Long         'キー。1ずつ増える番号
Public BukkenName As String
Public RegionCode As String
Public Price As Currency

Public Sub LoadFrom(ByVal rs As Object)
    'TODO: Recordset の現在行を各項目に入れる
End Sub
