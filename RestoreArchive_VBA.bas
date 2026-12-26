Attribute VB_Name = "ArchiveUpgrade"
Option Explicit

' راهنما: در اکسل ویندوز Alt+F11 بزنید، روی Module1 کلیک کنید یا این ماژول را Import کنید
' تا شماره ثبت سفارش (B6)، مبلغ حواله (E6)، نوع ارز (F6) و ستون‌های M:T کامل ذخیره و بازیابی شوند.

Public Sub SaveToArchiveFull()
    Dim ws As Worksheet, wa As Worksheet
    Dim nr As Long
    Dim refNo As String
    Set ws = ThisWorkbook.Worksheets(1)
    Set wa = ThisWorkbook.Worksheets(8)
    refNo = Trim(ws.Range("B6").Text)
    If refNo = "" Then
        refNo = InputBox("شماره پرونده / ثبت سفارش:", "ذخیره کامل در بایگانی", "")
    End If
    nr = wa.Cells(wa.Rows.Count, 1).End(xlUp).Row + 1
    If nr < 3 Then nr = 3
    wa.Cells(nr, 1).Value = nr - 2
    wa.Cells(nr, 2).Value = ws.Range("F1").Text
    wa.Cells(nr, 3).Value = refNo
    wa.Cells(nr, 4).Value = ws.Range("B5").Text
    wa.Cells(nr, 5).Value = ws.Range("B12").Text
    wa.Cells(nr, 6).Value = ws.Range("E12").Text
    wa.Cells(nr, 7).Value = ws.Range("B18").Text
    wa.Cells(nr, 8).Value = ws.Range("B13").Text
    wa.Cells(nr, 9).Value = ws.Range("E13").Text
    wa.Cells(nr, 10).Value = ws.Range("B31").Text
    wa.Cells(nr, 11).Value = ws.Range("E31").Text
    wa.Cells(nr, 12).Value = ws.Range("B38").Text
    ' فیلدهای تکمیلی M:T
    wa.Cells(nr, 13).Value = ws.Range("B14").Text
    wa.Cells(nr, 14).Value = ws.Range("B15").Text
    wa.Cells(nr, 15).Value = ws.Range("E15").Text
    wa.Cells(nr, 16).Value = ws.Range("E14").Text
    wa.Cells(nr, 17).Value = ws.Range("B16").Text
    wa.Cells(nr, 18).Value = ws.Range("B19").Text
    wa.Cells(nr, 19).Value = ws.Range("E6").Value
    wa.Cells(nr, 19).NumberFormat = "#,##0.00"
    wa.Cells(nr, 20).Value = ws.Range("F6").Text
    MsgBox "پرونده با تمام فیلدها در ردیف " & (nr - 2) & " ذخیره شد.", vbInformation, "بایگانی کامل"
End Sub

Public Sub RestoreFromArchive()
    Dim ws As Worksheet, wa As Worksheet
    Dim rowNo As String, found As Range
    Set ws = ThisWorkbook.Worksheets(1)
    Set wa = ThisWorkbook.Worksheets(8)
    rowNo = InputBox("شماره ردیف بایگانی (ستون A شیت بایگانی_پرونده‌ها):", "بازگردانی به محاسبه‌گر", "")
    If Trim(rowNo) = "" Or Not IsNumeric(rowNo) Then Exit Sub
    Set found = wa.Range("A3:A1000").Find(What:=CLng(rowNo), LookIn:=xlValues, LookAt:=xlWhole)
    If found Is Nothing Then
        MsgBox "ردیف " & rowNo & " در بایگانی پیدا نشد.", vbExclamation, "بازگردانی"
        Exit Sub
    End If
    Dim r As Long
    r = found.Row
    Call ClearCalculatorForm
    If wa.Cells(r, 3).Text <> "" Then ws.Range("B6").Value = wa.Cells(r, 3).Text
    If wa.Cells(r, 4).Text <> "" Then ws.Range("B5").Value = wa.Cells(r, 4).Text
    If wa.Cells(r, 5).Text <> "" Then ws.Range("B12").Value = wa.Cells(r, 5).Text
    If wa.Cells(r, 6).Text <> "" Then ws.Range("E12").Value = wa.Cells(r, 6).Text
    If wa.Cells(r, 7).Text <> "" Then ws.Range("B18").Value = wa.Cells(r, 7).Text
    If wa.Cells(r, 8).Text <> "" Then ws.Range("B13").Value = wa.Cells(r, 8).Text
    If wa.Cells(r, 9).Text <> "" Then ws.Range("E13").Value = wa.Cells(r, 9).Text
    If wa.Cells(r, 13).Text <> "" Then ws.Range("B14").Value = wa.Cells(r, 13).Text
    If wa.Cells(r, 14).Text <> "" Then ws.Range("B15").Value = wa.Cells(r, 14).Text
    If wa.Cells(r, 15).Text <> "" Then ws.Range("E15").Value = wa.Cells(r, 15).Text
    If wa.Cells(r, 16).Text <> "" Then ws.Range("E14").Value = wa.Cells(r, 16).Text
    If wa.Cells(r, 17).Text <> "" Then ws.Range("B16").Value = wa.Cells(r, 17).Text
    If wa.Cells(r, 18).Text <> "" Then ws.Range("B19").Value = wa.Cells(r, 18).Text
    If wa.Cells(r, 19).Value <> "" Then
        ws.Range("E6").Value = wa.Cells(r, 19).Value
        ws.Range("E6").NumberFormat = "#,##0.00"
    End If
    If wa.Cells(r, 20).Text <> "" Then ws.Range("F6").Value = wa.Cells(r, 20).Text
    ws.Activate
    ws.Calculate
    MsgBox "ردیف " & rowNo & " به محاسبه‌گر بازگردانده شد — آماده چاپ A4.", vbInformation, "بازگردانی"
End Sub
