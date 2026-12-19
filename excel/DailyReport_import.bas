Attribute VB_Name = "DailyReport"
Option Explicit

' =============================================================
' 日報集計マクロ（移行元）
' 架空の前任者が書いた想定のサンプルです。データもすべて架空です。
'
' シート構成
'   設定   : B1 = 集計する月（例 2026/12/1）、B2 = メールの宛先
'   佐藤 / 鈴木 / 高橋 : 日報（A 日付, B 取引先, C 作業内容, D 時間, E 件数）
'   集計   : 当月分の明細（このマクロが毎回作り直す）
'   担当者別 : 担当者ごとの合計（このマクロが毎回作り直す）
' =============================================================

Private Const STAFF_SHEETS As String = "佐藤,鈴木,高橋"

Public Sub 日報集計()
    Dim targetMonth As Date
    Dim mailTo As String
    targetMonth = ThisWorkbook.Sheets("設定").Range("B1").Value
    mailTo = ThisWorkbook.Sheets("設定").Range("B2").Value

    Application.ScreenUpdating = False

    ' --- 1. 集計シートを空にして見出しを書く ---
    Dim wsOut As Worksheet
    Set wsOut = ThisWorkbook.Sheets("集計")
    wsOut.Cells.Clear
    wsOut.Range("A1:G1").Value = Array("日付", "担当No", "担当者", "取引先", "作業内容", "時間", "件数")

    ' --- 2. 担当者のシートから当月分を転記 ---
    Dim names() As String
    names = Split(STAFF_SHEETS, ",")

    Dim ws As Worksheet
    Dim i As Long, r As Long, outRow As Long
    outRow = 2
    For i = 0 To UBound(names)
        Set ws = ThisWorkbook.Sheets(names(i))
        r = 2
        Do While ws.Cells(r, 1).Value <> ""          ' 日付が空の行で止まる
            If Year(ws.Cells(r, 1).Value) = Year(targetMonth) _
               And Month(ws.Cells(r, 1).Value) = Month(targetMonth) Then
                wsOut.Cells(outRow, 1).Value = ws.Cells(r, 1).Value
                wsOut.Cells(outRow, 2).Value = i + 1
                wsOut.Cells(outRow, 3).Value = names(i)
                wsOut.Cells(outRow, 4).Value = ws.Cells(r, 2).Value
                wsOut.Cells(outRow, 5).Value = ws.Cells(r, 3).Value
                wsOut.Cells(outRow, 6).Value = ws.Cells(r, 4).Value
                wsOut.Cells(outRow, 7).Value = ws.Cells(r, 5).Value
                outRow = outRow + 1
            End If
            r = r + 1
        Loop
    Next i

    ' --- 3. 日付、担当Noの順に並べ替え ---
    If outRow > 2 Then
        wsOut.Range("A1:G" & outRow - 1).Sort _
            Key1:=wsOut.Range("A1"), Order1:=xlAscending, _
            Key2:=wsOut.Range("B1"), Order2:=xlAscending, _
            Header:=xlYes
    End If
    wsOut.Columns("A").NumberFormat = "yyyy/mm/dd"

    ' --- 4. 担当者ごとに合計 ---
    Dim wsSum As Worksheet
    Set wsSum = ThisWorkbook.Sheets("担当者別")
    wsSum.Cells.Clear
    wsSum.Range("A1:E1").Value = Array("担当者", "日数", "合計時間", "合計件数", "平均時間")

    Dim days As Long
    Dim hours As Double, cnt As Double
    For i = 0 To UBound(names)
        days = 0: hours = 0: cnt = 0
        For r = 2 To outRow - 1
            If wsOut.Cells(r, 3).Value = names(i) Then
                days = days + 1
                hours = hours + wsOut.Cells(r, 6).Value
                cnt = cnt + wsOut.Cells(r, 7).Value     ' 空のセルは 0 として足される
            End If
        Next r
        wsSum.Cells(i + 2, 1).Value = names(i)
        wsSum.Cells(i + 2, 2).Value = days
        wsSum.Cells(i + 2, 3).Value = hours
        wsSum.Cells(i + 2, 4).Value = cnt
        If days > 0 Then
            wsSum.Cells(i + 2, 5).Value = Round(hours / days, 1)   ' VBAの Round は偶数への丸め
        Else
            wsSum.Cells(i + 2, 5).Value = 0
        End If
    Next i

    ' --- 5. 合計時間の多い順に並べ替え ---
    wsSum.Range("A1:E" & UBound(names) + 2).Sort _
        Key1:=wsSum.Range("C1"), Order1:=xlDescending, Header:=xlYes

    Application.ScreenUpdating = True

    ' --- 6. Outlookでメールを作る ---
    Dim body As String
    body = Year(targetMonth) & "年" & Month(targetMonth) & "月の日報集計です。" & vbCrLf & vbCrLf
    For r = 2 To UBound(names) + 2
        body = body & wsSum.Cells(r, 1).Value & "：" & wsSum.Cells(r, 2).Value & "日、" _
             & wsSum.Cells(r, 3).Value & "時間、" & wsSum.Cells(r, 4).Value & "件（1日平均 " _
             & wsSum.Cells(r, 5).Value & "時間）" & vbCrLf
    Next r

    Dim ol As Object, mail As Object
    Set ol = CreateObject("Outlook.Application")
    Set mail = ol.CreateItem(0)
    mail.To = mailTo
    mail.Subject = Year(targetMonth) & "年" & Month(targetMonth) & "月の日報集計"
    mail.Body = body
    mail.Display    ' 前任者の運用では .Send（すぐ送信）だった想定。サンプルでは画面に出すだけ

    MsgBox "集計しました（" & outRow - 2 & "件）", vbInformation
End Sub
