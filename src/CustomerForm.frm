VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} CustomerForm 
   Caption         =   "お客様情報"
   ClientHeight    =   3300
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4800
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "CustomerForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const AGE_MAX As Currency = 150
Private Const INCOME_MAX As Currency = 999999999999@

'部品はデザイナーで置かず、UserForm_Initialize で作る
Private WithEvents cmdCalc As MSForms.CommandButton
Private WithEvents cmdClear As MSForms.CommandButton
Private txtName As Object
Private txtAge As Object
Private txtIncome As Object
Private chkCivilServant As Object

Private mUtil As Utility

Private Sub UserForm_Initialize()
    Set mUtil = New Utility

    Me.Caption = "お客様情報"
    Me.Width = 260
    Me.Height = 195

    Set txtName = AddTextBox("txtName", "お名前", 12)
    Set txtAge = AddTextBox("txtAge", "年齢", 38)
    Set txtIncome = AddTextBox("txtIncome", "年収(円)", 64)

    Set chkCivilServant = Me.Controls.Add("Forms.CheckBox.1", "chkCivilServant")
    PlaceControl chkCivilServant, 80, 90, 150
    chkCivilServant.Caption = "公務員"
    chkCivilServant.Value = False

    'WithEvents の変数に入れると、クリックのイベントを受け取れる
    Set cmdCalc = AddButton("cmdCalc", "計算", 80)
    Set cmdClear = AddButton("cmdClear", "結果クリア", 158)
End Sub

Private Function AddButton(ByVal controlName As String, ByVal caption As String, _
                           ByVal leftPos As Single) As Object
    Dim button As Object

    Set button = Me.Controls.Add("Forms.CommandButton.1", controlName)
    PlaceControl button, leftPos, 118, 72
    button.Height = 26
    button.Caption = caption

    Set AddButton = button
End Function

Private Function AddTextBox(ByVal controlName As String, ByVal caption As String, _
                            ByVal topPos As Single) As Object
    Dim label As Object
    Dim box As Object

    Set label = Me.Controls.Add("Forms.Label.1", "lbl" & controlName)
    PlaceControl label, 12, topPos + 3, 64
    label.Caption = caption

    Set box = Me.Controls.Add("Forms.TextBox.1", controlName)
    PlaceControl box, 80, topPos, 150

    Set AddTextBox = box
End Function

Private Sub PlaceControl(ByVal target As Object, ByVal leftPos As Single, _
                         ByVal topPos As Single, ByVal widthSize As Single)
    target.Left = leftPos
    target.Top = topPos
    target.Width = widthSize
    target.Height = 18
End Sub

'「計算」ボタン
Private Sub cmdCalc_Click()
    Dim cust As Customer
    Dim table As LoanTable
    Dim foundCount As Long

    On Error GoTo ErrHandler

    If Not HasAllInput() Then Exit Sub
    If Not HasNumbers() Then Exit Sub

    Set cust = New Customer
    If Not TryReadCustomer(cust) Then Exit Sub

    Set table = New LoanTable
    foundCount = table.Calculate(cust)

    ThisWorkbook.Worksheets("結果シート").Activate
    If foundCount = 0 Then
        MsgBox "当てはまるデータはありません", vbInformation
    Else
        Unload Me    'フォームを閉じて結果シートを見せる
    End If
    Exit Sub

ErrHandler:
    MsgBox "エラー " & Err.Number & ": " & Err.Description, vbCritical
    Stop      'ここで止まる。F8 を2回押すと、エラーになった行に戻る
    Resume
End Sub

'「結果クリア」ボタン。入力チェックはしない。入力した値はそのまま残す
Private Sub cmdClear_Click()
    Dim table As LoanTable

    On Error GoTo ErrHandler

    Set table = New LoanTable
    table.ClearResult
    ThisWorkbook.Worksheets("結果シート").Activate
    Exit Sub

ErrHandler:
    MsgBox "エラー " & Err.Number & ": " & Err.Description, vbCritical
    Stop      'ここで止まる。F8 を2回押すと、エラーになった行に戻る
    Resume
End Sub

'必須入力チェック。漏れをまとめて表示する
Private Function HasAllInput() As Boolean
    Dim msg As String
    Dim firstBox As Object

    CheckRequired txtName, "お名前", msg, firstBox
    CheckRequired txtAge, "年齢", msg, firstBox
    CheckRequired txtIncome, "年収", msg, firstBox
    HasAllInput = ShowResult(msg, firstBox)
End Function

'データ型チェック。半角と全角のどちらでもよい
Private Function HasNumbers() As Boolean
    Dim msg As String
    Dim firstBox As Object

    CheckNumber txtAge, "年齢", msg, firstBox
    CheckNumber txtIncome, "年収", msg, firstBox
    HasNumbers = ShowResult(msg, firstBox)
End Function

'範囲を確かめ、Integer と Currency に変換して cust に入れる
Private Function TryReadCustomer(ByVal cust As Customer) As Boolean
    Dim value As Currency

    If Not mUtil.TryParseWhole(txtAge.Text, AGE_MAX, value) Then
        TryReadCustomer = ShowResult(RangeMessage("年齢", AGE_MAX), txtAge)
        Exit Function
    End If
    cust.Age = CInt(value)

    If Not mUtil.TryParseWhole(txtIncome.Text, INCOME_MAX, value) Then
        TryReadCustomer = ShowResult(RangeMessage("年収", INCOME_MAX), txtIncome)
        Exit Function
    End If
    cust.Income = value

    cust.CustomerName = Trim$(txtName.Text)
    cust.IsCivilServant = CBool(chkCivilServant.Value)
    TryReadCustomer = True
End Function

Private Function RangeMessage(ByVal label As String, ByVal maxValue As Currency) As String
    RangeMessage = label & "は0から" & Format$(maxValue, "#,##0") & _
                   "までの整数を入力してください"
End Function

Private Sub CheckRequired(ByVal box As Object, ByVal label As String, _
                          ByRef msg As String, ByRef firstBox As Object)
    If mUtil.IsBlankText(box.Text) Then
        msg = msg & label & "を入力してください" & vbCrLf
        If firstBox Is Nothing Then Set firstBox = box
    End If
End Sub

Private Sub CheckNumber(ByVal box As Object, ByVal label As String, _
                        ByRef msg As String, ByRef firstBox As Object)
    If Not mUtil.IsNumberText(box.Text) Then
        msg = msg & label & "は数字を入力してください" & vbCrLf
        If firstBox Is Nothing Then Set firstBox = box
    End If
End Sub

'メッセージがなければ True。あれば表示し、最初の項目にカーソルを移して False
Private Function ShowResult(ByVal msg As String, ByVal firstBox As Object) As Boolean
    If Len(msg) = 0 Then
        ShowResult = True
    Else
        MsgBox msg, vbExclamation
        firstBox.SetFocus
    End If
End Function
