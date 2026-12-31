VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Utility"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const LCID_JAPANESE As Long = 1041

'全角を半角にそろえ、前後の空白を取る
Public Function ToNarrow(ByVal text As String) As String
    ToNarrow = Trim$(StrConv(text, vbNarrow, LCID_JAPANESE))
End Function

'空白だけの入力も「未入力」とみなす
Public Function IsBlankText(ByVal text As String) As Boolean
    IsBlankText = (Len(ToNarrow(text)) = 0)
End Function

'数字かどうか。IsNumeric は "1e3" や "&H10" も通すので使わない
Public Function IsNumberText(ByVal text As String) As Boolean
    Dim s As String

    s = Replace(ToNarrow(text), ",", "")
    If Left$(s, 1) = "-" Or Left$(s, 1) = "+" Then s = Mid$(s, 2)
    If Len(s) - Len(Replace(s, ".", "")) > 1 Then Exit Function
    s = Replace(s, ".", "")

    IsNumberText = (Len(s) > 0) And Not (s Like "*[!0-9]*")
End Function

'0 以上 maxValue 以下の整数なら result に入れて True。小数とマイナスは False
Public Function TryParseWhole(ByVal text As String, _
                              ByVal maxValue As Currency, _
                              ByRef result As Currency) As Boolean
    Dim s As String
    Dim value As Currency

    s = Replace(ToNarrow(text), ",", "")
    If Left$(s, 1) = "+" Then s = Mid$(s, 2)
    If Len(s) = 0 Or Len(s) > 14 Then Exit Function    '桁あふれを防ぐ
    If s Like "*[!0-9]*" Then Exit Function

    value = CCur(s)
    If value > maxValue Then Exit Function

    result = value
    TryParseWhole = True
End Function
