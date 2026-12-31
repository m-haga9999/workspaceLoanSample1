VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Customer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'フォームで入力されたお客様1人分
Public CustomerName As String
Public Age As Integer
Public Income As Currency
Public IsCivilServant As Boolean    '公務員フラグ。今の SQL では使っていない
