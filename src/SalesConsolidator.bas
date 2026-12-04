Attribute VB_Name = "Module1"
Option Explicit

Private 一括実行中 As Boolean   ' ボタンから「全部実行」で動いている間だけTrue
Private 統合成功 As Boolean     ' 統合が最後まで成功したか
Private 結果メモ As String      ' 統合の結果(最後にまとめて表示する)
' フォルダ内の売上CSVを全て読み込み、「統合データ」シートに1つにまとめる
Sub 売上CSVを統合()
    Dim フォルダ As String
    Dim ファイル名 As String
    Dim ファイル一覧 As New Collection
    Dim 取込済み As New Collection
    Dim 結果 As Worksheet
    Dim wb As Workbook
    Dim 範囲 As Range
    Dim 行数 As Long
    Dim 次の行 As Long
    Dim 読込数 As Long
    Dim 合計行数 As Long
    Dim スキップ一覧 As String
    Dim キー As String
    Dim 先のファイル As String
    Dim f As Variant

    On Error GoTo エラー処理
    統合成功 = False

    フォルダ = Trim(ThisWorkbook.Worksheets("操作").Range("C3").Value)
    If フォルダ = "" Then
        MsgBox "「操作」シートのC3に、CSVフォルダのパスを入力してください。", vbExclamation
        Exit Sub
    End If
    If Right(フォルダ, 1) <> Application.PathSeparator Then フォルダ = フォルダ & Application.PathSeparator

    ' 1. フォルダ内のCSV名を先に全部集める
    ファイル名 = Dir(フォルダ & "*.csv")
    Do While ファイル名 <> ""
        ファイル一覧.Add ファイル名
        ファイル名 = Dir()
    Loop

    If ファイル一覧.Count = 0 Then
        MsgBox "フォルダにCSVファイルがありません。" & vbCrLf & フォルダ, vbExclamation
        Exit Sub
    End If

    ' 2. 結果シートを用意
    Set 結果 = 結果シート取得("統合データ")
    結果.Cells.Clear
    結果.Range("A1:G1").Value = Array("日付", "店舗名", "商品カテゴリ", "商品名", "数量", "単価", "売上金額")
    次の行 = 2

    Application.ScreenUpdating = False

    ' 3. 1ファイルずつ開いて転記(問題のあるファイルは理由を記録してスキップ)
    For Each f In ファイル一覧
        Set wb = Workbooks.Open(フォルダ & f, ReadOnly:=True)
        行数 = wb.Sheets(1).UsedRange.Rows.Count - 1   ' 見出し分を引く

        If wb.Sheets(1).Range("A1").Value <> "日付" Or wb.Sheets(1).UsedRange.Columns.Count <> 7 Then
            スキップ一覧 = スキップ一覧 & "・" & f & "(列の並びが想定と違います)" & vbCrLf
        ElseIf 行数 < 1 Then
            スキップ一覧 = スキップ一覧 & "・" & f & "(データがありません)" & vbCrLf
        Else
            ' 目印 = 店舗名 + 最初の日付の年月(同じ店舗・同じ月のファイルは1つだけ取り込む)
            キー = CStr(wb.Sheets(1).Range("B2").Value) & "|" & Format(wb.Sheets(1).Range("A2").Value, "yyyy-mm")
            先のファイル = 取込済みファイル名(取込済み, キー)

            If 先のファイル <> "" Then
                スキップ一覧 = スキップ一覧 & "・" & f & "(同じ店舗・同じ月のデータを「" & 先のファイル & "」で取り込み済みです)" & vbCrLf
            Else
                取込済み.Add f, キー
                Set 範囲 = wb.Sheets(1).Range("A2").Resize(行数, 7)
                結果.Cells(次の行, 1).Resize(行数, 7).Value = 範囲.Value
                次の行 = 次の行 + 行数
                読込数 = 読込数 + 1
                合計行数 = 合計行数 + 行数
            End If
        End If

        wb.Close SaveChanges:=False
        Set wb = Nothing
    Next f

    ' 4. 見た目を整える
    結果.Columns("A").NumberFormat = "yyyy/mm/dd"
    結果.Rows(1).Font.Bold = True
    結果.Columns("A:G").AutoFit

    Application.ScreenUpdating = True

    ' 5. 結果メッセージを作る
    結果メモ = 読込数 & " ファイル、" & 合計行数 & " 行を統合しました。"
    If スキップ一覧 <> "" Then
        結果メモ = 結果メモ & vbCrLf & vbCrLf & "【スキップしたファイル】" & vbCrLf & スキップ一覧
    End If

    統合成功 = True
    If Not 一括実行中 Then MsgBox 結果メモ, vbInformation
    Exit Sub

エラー処理:
    Application.ScreenUpdating = True
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    If Err.Number = 52 Or Err.Number = 76 Then
        MsgBox "フォルダが見つかりません。「操作」シートのC3のパスを確認してください。" & vbCrLf & フォルダ, vbExclamation
    Else
        MsgBox "エラーが発生しました。" & vbCrLf & Err.Number & ": " & Err.Description, vbCritical
    End If
End Sub

' 目印に対応する取り込み済みファイル名を返す(なければ空文字)
Private Function 取込済みファイル名(一覧 As Collection, キー As String) As String
    Dim r As String

    On Error Resume Next   ' 存在しないキーを引くとエラーになる性質を利用して、有無を判定する
    r = 一覧(キー)
    On Error GoTo 0

    取込済みファイル名 = r
End Function

' 指定名のシートを返す(なければ作る)
Private Function 結果シート取得(シート名 As String) As Worksheet
    Dim ws As Worksheet
    Dim 見つかった As Worksheet

    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = シート名 Then Set 見つかった = ws
    Next ws

    If 見つかった Is Nothing Then
        Set 見つかった = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        見つかった.Name = シート名
    End If

    Set 結果シート取得 = 見つかった
End Function
' 「統合データ」から、店舗×カテゴリの売上表と商品別売上表を「集計」シートに作る
Sub 売上を集計()
    Dim データ As Worksheet
    Dim 集計 As Worksheet
    Dim 店舗一覧 As Collection
    Dim カテゴリ一覧 As Collection
    Dim 商品一覧 As Collection
    Dim 最終行 As Long
    Dim i As Long
    Dim j As Long
    Dim 開始行 As Long
    Dim 合計行 As Long
    Dim 合計列 As Long
    Dim 表2見出し行 As Long
    Dim v As Variant

    On Error GoTo エラー処理

    If Not シート存在("統合データ") Then
        MsgBox "先に「売上CSVを統合」を実行してください。", vbExclamation
        Exit Sub
    End If

    Set データ = ThisWorkbook.Worksheets("統合データ")
    最終行 = データ.Cells(データ.Rows.Count, 1).End(xlUp).Row
    If 最終行 < 2 Then
        MsgBox "「統合データ」にデータがありません。", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    Set 集計 = 結果シート取得("集計")
    集計.Cells.Clear

    Set 店舗一覧 = ユニーク一覧(データ, 2, 最終行)
    Set カテゴリ一覧 = ユニーク一覧(データ, 3, 最終行)
    Set 商品一覧 = ユニーク一覧(データ, 4, 最終行)

    ' ---------- 表1: 店舗 × カテゴリ の売上 ----------
    集計.Range("A1").Value = "店舗別・カテゴリ別 売上集計"
    集計.Range("A1").Font.Bold = True
    集計.Range("A1").Font.Size = 14

    開始行 = 3
    合計列 = カテゴリ一覧.Count + 2
    合計行 = 開始行 + 店舗一覧.Count + 1

    集計.Cells(開始行, 1).Value = "店舗"
    j = 2
    For Each v In カテゴリ一覧
        集計.Cells(開始行, j).Value = v
        j = j + 1
    Next v
    集計.Cells(開始行, 合計列).Value = "合計"

    i = 1
    For Each v In 店舗一覧
        集計.Cells(開始行 + i, 1).Value = v
        For j = 2 To カテゴリ一覧.Count + 1
            集計.Cells(開始行 + i, j).Formula = _
                "=SUMIFS(統合データ!$G:$G,統合データ!$B:$B,$A" & (開始行 + i) & _
                ",統合データ!$C:$C," & 集計.Cells(開始行, j).Address(True, False) & ")"
        Next j
        集計.Cells(開始行 + i, 合計列).Formula = _
            "=SUM(" & 集計.Cells(開始行 + i, 2).Address(False, False) & ":" & _
            集計.Cells(開始行 + i, 合計列 - 1).Address(False, False) & ")"
        i = i + 1
    Next v

    集計.Cells(合計行, 1).Value = "合計"
    For j = 2 To 合計列
        集計.Cells(合計行, j).Formula = _
            "=SUM(" & 集計.Cells(開始行 + 1, j).Address(False, False) & ":" & _
            集計.Cells(合計行 - 1, j).Address(False, False) & ")"
    Next j

    表の体裁を整える 集計.Range(集計.Cells(開始行, 1), 集計.Cells(合計行, 合計列))

    ' ---------- 表2: 商品別の売上 ----------
    表2見出し行 = 合計行 + 3
    集計.Cells(表2見出し行 - 1, 1).Value = "商品別 売上集計"
    集計.Cells(表2見出し行 - 1, 1).Font.Bold = True
    集計.Cells(表2見出し行 - 1, 1).Font.Size = 14

    集計.Cells(表2見出し行, 1).Value = "商品名"
    集計.Cells(表2見出し行, 2).Value = "数量合計"
    集計.Cells(表2見出し行, 3).Value = "売上合計"

    i = 1
    For Each v In 商品一覧
        集計.Cells(表2見出し行 + i, 1).Value = v
        集計.Cells(表2見出し行 + i, 2).Formula = _
            "=SUMIFS(統合データ!$E:$E,統合データ!$D:$D,$A" & (表2見出し行 + i) & ")"
        集計.Cells(表2見出し行 + i, 3).Formula = _
            "=SUMIFS(統合データ!$G:$G,統合データ!$D:$D,$A" & (表2見出し行 + i) & ")"
        i = i + 1
    Next v

    表の体裁を整える 集計.Range(集計.Cells(表2見出し行, 1), 集計.Cells(表2見出し行 + 商品一覧.Count, 3))

    集計.Columns("A:H").AutoFit
    集計.Activate
    Application.ScreenUpdating = True
    If Not 一括実行中 Then MsgBox "集計シートを作成しました。(店舗 " & 店舗一覧.Count & "、カテゴリ " & カテゴリ一覧.Count & "、商品 " & 商品一覧.Count & ")", vbInformation
    Exit Sub

エラー処理:
    Application.ScreenUpdating = True
    MsgBox "エラーが発生しました。" & vbCrLf & Err.Number & ": " & Err.Description, vbCritical
End Sub

' 指定列の重複しない値の一覧を、出てきた順に返す
Private Function ユニーク一覧(ws As Worksheet, 列 As Long, 最終行 As Long) As Collection
    Dim c As New Collection
    Dim i As Long
    Dim v As String

    On Error Resume Next   ' Collectionは同じキーを追加するとエラーになる性質を利用して重複を除く
    For i = 2 To 最終行
        v = CStr(ws.Cells(i, 列).Value)
        If v <> "" Then c.Add v, v
    Next i
    On Error GoTo 0

    Set ユニーク一覧 = c
End Function

' 指定名のシートがあるか調べる
Private Function シート存在(シート名 As String) As Boolean
    Dim ws As Worksheet
    Dim 結果 As Boolean

    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = シート名 Then 結果 = True
    Next ws

    シート存在 = 結果
End Function

' 表の見出し・罫線・数値の書式を整える
Private Sub 表の体裁を整える(表 As Range)
    表.Borders.LineStyle = xlContinuous
    表.Rows(1).Font.Bold = True
    表.Rows(1).Interior.Color = RGB(221, 235, 247)
    表.Offset(1, 1).Resize(表.Rows.Count - 1, 表.Columns.Count - 1).NumberFormat = "#,##0"
End Sub
' ボタンに割り当てる本体: 統合 → 集計 → グラフ を続けて実行し、結果は最後に1回だけ表示
Sub 全部実行()
    Dim 開始時刻 As Single

    On Error GoTo エラー処理
    一括実行中 = True
    結果メモ = ""
    開始時刻 = Timer

    売上CSVを統合
    If 統合成功 Then
        売上を集計
        集計グラフを作成
        MsgBox 結果メモ & vbCrLf & "集計表とグラフを作成しました。" & vbCrLf & _
               "処理時間: " & Format(Timer - 開始時刻, "0.0") & " 秒", vbInformation
    End If

    一括実行中 = False
    Exit Sub

エラー処理:
    一括実行中 = False
    MsgBox "エラーが発生しました。" & vbCrLf & Err.Number & ": " & Err.Description, vbCritical
End Sub

' 「集計」シートの店舗×カテゴリ表から積み上げ棒グラフを作る
Sub 集計グラフを作成()
    Dim 集計 As Worksheet
    Dim co As ChartObject
    Dim 合計行 As Long
    Dim 合計列 As Long

    If Not シート存在("集計") Then Exit Sub
    Set 集計 = ThisWorkbook.Worksheets("集計")

    ' 表1の「合計」行を探す
    合計行 = 4
    Do While 集計.Cells(合計行, 1).Value <> "合計" And 合計行 < 100
        合計行 = 合計行 + 1
    Loop
    合計列 = 集計.Cells(3, Columns.Count).End(xlToLeft).Column

    ' 古いグラフを消してから作り直す
    For Each co In 集計.ChartObjects
        co.Delete
    Next co

    Set co = 集計.ChartObjects.Add( _
        Left:=集計.Range("G3").Left, Top:=集計.Range("G3").Top, Width:=420, Height:=260)
    With co.Chart
        .ChartType = xlColumnStacked
        .SetSourceData Source:=集計.Range(集計.Cells(3, 1), 集計.Cells(合計行 - 1, 合計列 - 1)), PlotBy:=xlColumns
        .HasTitle = True
        .ChartTitle.Text = "店舗別・カテゴリ別 売上"
    End With
End Sub
