# VBAサンプル 設計書

| 項目 | 内容 |
|---|---|
| 版 | 1.0 |
| 作成日 | 2027-01-01 |
| 対象 | 修正No3(`LoanSample3.xlsm` と `src` フォルダー) |
| 環境 | Windows 版 Excel 2019 / VBA |
| 目的 | VBA の学習(クラス、フォーム、ADO と SQL) |

データはすべて架空です。お客様の個人情報や実際の契約情報は入力しないでください。

`ローン計算アプリ_設計書.md` は、返済額を計算する別のプログラムの設計書です。取り込み方、動作テスト、エラーの調べ方は `手順書.md` にあります。

---

## 第1部 業務フロー

### 01.

---

## 第2部 仕様

### 21.住宅ローンの年数


---

## 第3部 プログラムの仕様

### 31. できること

お客様の年齢と年収を入力し、条件に当てはまる Loanシートのデータを、銀行名と地域名を付けて結果シートに表示する。

| No | 機能 | 内容 |
|---|---|---|
| F1 | フォームを開く | 結果シートの「お客様情報を入力」ボタンで開く |
| F2 | 計算 | 入力をチェックし、検索結果を結果シートに表示する |
| F3 | 結果クリア | 結果シートのデータを消す。見出しは残す |

「計算」という名前だが、返済額や金利は計算しない。

### 32. 入力(Customerフォーム)

| 項目 | 部品 | 型 | 必須 | 入力できる値 |
|---|---|---|---|---|
| お名前 | テキストボックス | String | ○ | 文字 |
| 年齢 | テキストボックス | Integer | ○ | 0~150 の整数 |
| 年収(円) | テキストボックス | Currency | ○ | 0~999,999,999,999 の整数 |
| 公務員 | チェックボックス | Boolean | - | 初期値はオフ |

- 数字は半角と全角のどちらでもよい。桁区切りのカンマも使える。
- お名前と公務員は `Customer` に入れるだけで、検索には使わない。

### 33. 入力チェック

次の順で確かめ、問題があれば検索しない。前の結果は残る。

| 順番 | チェック | 対象 | メッセージ |
|---|---|---|---|
| 1 | 必須 | お名前、年齢、年収 | 〇〇を入力してください |
| 2 | 数字 | 年齢、年収 | 〇〇は数字を入力してください |
| 3 | 範囲 | 年齢、年収 | 〇〇は0から△△までの整数を入力してください |

- 1と2は、問題のある項目をまとめて1回で表示する。3は最初の1項目だけを表示する。
- メッセージの後、問題のある最初の項目にカーソルを移す。
- 空白だけの入力は、未入力とみなす。
- マイナスと小数は2を通り、3で止まる。

### 34. 検索条件

次の両方に当てはまる行を表示する。**同じ値は含まない。**

- Loanシートの年齢が、入力した年齢より**小さい**
- Loanシートの年収が、入力した年収より**大きい**

銀行コードが銀行シートにない行と、地域コードが地域シートにない行は表示しない。Loanシートの年齢か年収が空欄や文字の行も表示しない。並び順は指定していない。

### 35. 結果の表示

| 場合 | 動き |
|---|---|
| 1件以上 | 結果を表示し、フォームを閉じる |
| 0件 | 見出しだけを表示し、「当てはまるデータはありません」と知らせる。フォームは開いたまま |
| 結果クリア | 4行目以降を消す。入力チェックと確認メッセージはない。フォームと入力した値は残る |

---

## 第4部 EXCEL、プログラムの構造

### 41. シート

| シート | 列(太字はキー) | 型 |
|---|---|---|
| Loanシート | **銀行コード**、**地域コード**、年齢、年収 | すべて文字列 |
| 銀行シート | **銀行コード**、銀行名 | すべて文字列 |
| 地域シート | **地域コード**、地域名 | すべて文字列 |
| 物件シート(未使用) | **物件ID**、物件名、地域コード、価格 | 物件IDと価格は数値、ほかは文字列 |
| 結果シート | SQL の結果の8列 | すべて文字列 |

Loanシートのキーは、銀行コードと地域コードの組み合わせ。

```text
銀行シート ──(銀行コード)── Loanシート ──(地域コード)── 地域シート
```

**結果シートの配置**: 1行目の付近にボタン、3行目に見出し、4行目からデータ。

### 42. モジュール

| モジュール | 種類 | 役割 |
|---|---|---|
| modMain | 標準モジュール | フォームを開く入口 |
| CustomerForm | フォーム | 入力、入力チェック、エラー処理 |
| Customer | クラス | お客様1人分のデータ |
| LoanTable | クラス | 検索、結果の表示、結果のクリア |
| ExecuteSQL | クラス | ADO での接続と SELECT の実行 |
| Utility | クラス | 半角への変換、数字の判定 |
| Bukken | クラス | 物件1件分(スケルトン、未使用) |
| Bank | クラス | 銀行1件分(スケルトン、未使用) |

```text
[お客様情報を入力] ボタン
        │
     modMain
        │
   CustomerForm ──── Utility      入力チェック
        │      └──── Customer     入力値をまとめる
        │
    LoanTable                     SQL を用意し、結果を書く
        │
    ExecuteSQL                    ブックのコピーに接続し、SQL を実行する
```

### 43. 主なプロシージャ

| モジュール | プロシージャ | 役割 |
|---|---|---|
| modMain | `ShowCustomerForm` | フォームを開く |
| CustomerForm | `UserForm_Initialize` | 部品を作って並べる |
| CustomerForm | `cmdCalc_Click` | 「計算」の処理 |
| CustomerForm | `cmdClear_Click` | 「結果クリア」の処理 |
| CustomerForm | `HasAllInput` | 必須チェック |
| CustomerForm | `HasNumbers` | 数字チェック |
| CustomerForm | `TryReadCustomer` | 範囲チェックと `Customer` への格納 |
| LoanTable | `Calculate` | 検索して結果を書き、件数を返す |
| LoanTable | `ClearResult` | 4行目以降を消す |
| LoanTable | `LoanSql` | SQL の文を返す |
| LoanTable | `WriteResult` | 見出しとデータを一括で書く |
| ExecuteSQL | `OpenBook` | 一時コピーを作って接続する |
| ExecuteSQL | `SelectRows` | `?` に値を入れて SELECT を実行する |
| ExecuteSQL | `CloseBook` | 接続を閉じ、一時コピーを消す |
| Utility | `ToNarrow` | 半角にそろえ、前後の空白を取る |
| Utility | `IsBlankText` | 未入力かどうか |
| Utility | `IsNumberText` | 数字かどうか |
| Utility | `TryParseWhole` | 範囲内の整数に変換する。成功なら True |

### 44. 処理の流れ

#### 計算(`cmdCalc_Click`)

1. `HasAllInput`、`HasNumbers`、`TryReadCustomer` の順でチェックする。問題があれば終了する。
2. `LoanTable.Calculate` に `Customer` を渡す。
3. `ExecuteSQL.OpenBook` が、ブックの一時コピーを作って接続する。
4. `ExecuteSQL.SelectRows` が、年齢、年収の順で値を渡して SQL を実行する。
5. `WriteResult` が `ClearResult` で前の結果を消し、見出しとデータを書く。
6. 結果シートを表示する。1件以上ならフォームを閉じ、0件ならメッセージを出す。

#### 結果クリア(`cmdClear_Click`)

1. `LoanTable.ClearResult` で4行目以降を消す。
2. 結果シートを表示する。

#### エラーが起きたとき

1. 番号と内容をメッセージで表示する。
2. `Stop` で止まり、VBE が開く。
3. F8 を2回押すと、`Resume` でエラーが起きた行に戻る。

### 45. 設計の理由

| 決めたこと | 理由 |
|---|---|
| 開いているブックではなく、一時コピーに接続する | 保存していない変更も検索に反映するため |
| 値を SQL の文につなげず、`?` で渡す | 入力した値で SQL が壊れるのを防ぐため |
| ADO を `CreateObject` で使う | 参照設定をしなくても動くようにするため |
| 年齢と年収を `CCur` で変換する | 文字列のまま比べると、"9" が "10" より大きくなるため |
| 数字の判定に `IsNumeric` を使わない | "1e3" なども数字とみなすため |
| 結果の表示形式を文字列にする | "001" の先頭の 0 を残すため |
| フォームの部品をコードで作る | 空のフォームにコードを貼るだけで使えるようにするため |

---

## 第5部 コード例

`src` フォルダーのコードからの抜粋。

### 51. SQL(LoanTable の `LoanSql`)

読みやすいように改行した形。

```sql
SELECT *
FROM ([Loanシート$] AS Lt
  INNER JOIN [銀行シート$] AS Bk ON Lt.[銀行コード] = Bk.[銀行コード])
  INNER JOIN [地域シート$] AS Rg ON Lt.[地域コード] = Rg.[地域コード]
WHERE IIf(IsNumeric(Lt.[年齢]), CCur(Lt.[年齢]), NULL) < ?
  AND IIf(IsNumeric(Lt.[年収]), CCur(Lt.[年収]), NULL) > ?
```

- シートは `[シート名$]` と書くと、表として扱える。
- INNER JOIN を2つ続けるときは、1つ目を括弧で囲む。
- `?` は、1つ目が年齢、2つ目が年収。

### 52. 検索(LoanTable の `Calculate`)

```vba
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
```

`sql` はこの関数が終わると破棄され、`Class_Terminate` から `CloseBook` が呼ばれる。そのため、途中でエラーになっても一時コピーを消す処理が動く。

### 53. 結果クリア(LoanTable の `ClearResult`)

```vba
Public Sub ClearResult()
    With ThisWorkbook.Worksheets(RESULT_SHEET)
        .Rows((HEADER_ROW + 1) & ":" & .Rows.Count).Clear
    End With
End Sub
```

`HEADER_ROW` は 3。見出しの位置を変えるときは、この定数を直す。

### 54. 計算ボタン(CustomerForm の `cmdCalc_Click`)

```vba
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
```

---

## 第6部 テストと今後

### 61. テスト

項目と期待する結果は、`手順書.md` の6章(S1~S11)を使う。

### 62. 未使用の部分と拡張候補

- `Bukken`、`Bank`、物件シートは用意だけしてある。`LoadFrom` の中身は未作成。
- 公務員フラグを検索条件に加える。
- 結果の並び順を指定する(`ORDER BY`)。
