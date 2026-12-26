Attribute VB_Name = "ArchiveUpgrade"
Option Explicit

' =============================================================================
' راهنمای فعال‌سازی در اکسل ویندوز (یک بار، حدود ۲۰ ثانیه):
' 1) کلیدهای Alt + F11 را بزنید.
' 2) از منوی File گزینه Import File... را انتخاب کرده و همین فایل (.bas) را وارد کنید.
' 3) در شیت «محاسبه‌گر» روی دکمه «ذخیره در بایگانی» راست‌کلیک کرده و
'    Assign Macro -> SaveToArchiveFull را انتخاب کنید.
'
' امکانات این ماژول:
' - ذخیره خودکار شماره ثبت سفارش (B6)، مبلغ حواله (E6 با قالب #,##0.00)، نوع ارز (F6) و M:R
' - امکان اصلاح/جایگزینی ردیف قبلی (جلوگیری از ثبت تکراری) هنگام اشتباه
' - بازگردانی و ویرایش کامل پرونده (RestoreFromArchive و EditArchiveRow)
' =============================================================================

Private EditingArchiveRow As Long

Public Sub SaveToArchiveFull()
    Dim ws As Worksheet, wa As Worksheet
    Dim nr As Long, existingRow As Long
    Dim refNo As String
    Dim ans As VbMsgBoxResult

    Set ws = ThisWorkbook.Worksheets(1)
    Set wa = ThisWorkbook.Worksheets(8)

    refNo = Trim(ws.Range("B6").Text)
    If refNo = "" Then
        refNo = InputBox("شماره پرونده / ثبت سفارش:", "ذخیره کامل در بایگانی", "")
    End If

    existingRow = 0
    If EditingArchiveRow >= 3 Then
        existingRow = EditingArchiveRow
    ElseIf refNo <> "" Then
        Dim f As Range
        Set f = wa.Range("C3:C1000").Find(What:=refNo, LookIn:=xlValues, LookAt:=xlWhole)
        If Not f Is Nothing Then existingRow = f.Row
    End If

    If existingRow >= 3 Then
        ans = MsgBox( _
            "این پرونده قبلاً در ردیف " & wa.Cells(existingRow, 1).Text & " بایگانی ثبت شده است." & vbCrLf & vbCrLf & _
            "• بله (Yes): اصلاح و جایگزینی همان ردیف" & vbCrLf & _
            "• خیر (No): ثبت به‌عنوان ردیف جدید" & vbCrLf & _
            "• انصراف (Cancel): توقف", _
            vbYesNoCancel + vbQuestion, "ذخیره یا اصلاح بایگانی")
        If ans = vbCancel Then Exit Sub
        If ans = vbYes Then
            nr = existingRow
        Else
            nr = NextArchiveRow(wa)
        End If
    Else
        nr = NextArchiveRow(wa)
    End If

    WriteArchiveRow ws, wa, nr, refNo
    EditingArchiveRow = 0
    MsgBox "پرونده در ردیف " & wa.Cells(nr, 1).Text & " ذخیره/اصلاح شد (شامل شماره ثبت سفارش، مبلغ دو رقم اعشار و نوع ارز).", vbInformation, "بایگانی کامل"
End Sub

Private Function NextArchiveRow(ByVal wa As Worksheet) As Long
    Dim nr As Long
    nr = wa.Cells(wa.Rows.Count, 1).End(xlUp).Row + 1
    If nr < 3 Then nr = 3
    NextArchiveRow = nr
End Function

Private Sub WriteArchiveRow(ByVal ws As Worksheet, ByVal wa As Worksheet, ByVal nr As Long, ByVal refNo As String)
    If wa.Cells(nr, 1).Value = "" Then wa.Cells(nr, 1).Value = nr - 2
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
    If IsNumeric(ws.Range("E6").Value) And Trim(ws.Range("E6").Text) <> "" Then
        wa.Cells(nr, 19).Value = CDbl(ws.Range("E6").Value)
        wa.Cells(nr, 19).NumberFormat = "#,##0.00"
    Else
        wa.Cells(nr, 19).ClearContents
    End If
    wa.Cells(nr, 20).Value = ws.Range("F6").Text
End Sub

Public Sub EditArchiveRow()
    Dim wa As Worksheet
    Dim rowNo As String, found As Range
    Dim modeAns As VbMsgBoxResult
    Dim newRef As String, newAmt As String, newCurr As String

    Set wa = ThisWorkbook.Worksheets(8)
    rowNo = InputBox("شماره ردیف بایگانی برای اصلاح (ستون A شیت بایگانی_پرونده‌ها):", "ویرایش ردیف بایگانی", "")
    If Trim(rowNo) = "" Or Not IsNumeric(rowNo) Then Exit Sub
    Set found = wa.Range("A3:A1000").Find(What:=CLng(rowNo), LookIn:=xlValues, LookAt:=xlWhole)
    If found Is Nothing Then
        MsgBox "ردیف " & rowNo & " در بایگانی پیدا نشد.", vbExclamation, "ویرایش بایگانی"
        Exit Sub
    End If

    Dim r As Long
    r = found.Row
    modeAns = MsgBox( _
        "روش اصلاح ردیف " & rowNo & ":" & vbCrLf & vbCrLf & _
        "• بله (Yes): بازگردانی کامل به محاسبه‌گر برای اصلاح همه فیلدها و جایگزینی" & vbCrLf & _
        "• خیر (No): اصلاح سریع فقط شماره ثبت سفارش / مبلغ / ارز", _
        vbYesNoCancel + vbQuestion, "ویرایش بایگانی")
    If modeAns = vbCancel Then Exit Sub

    If modeAns = vbYes Then
        LoadArchiveRowToCalculator r
        EditingArchiveRow = r
        MsgBox "ردیف " & rowNo & " به محاسبه‌گر منتقل شد. پس از اصلاح، «SaveToArchiveFull» را بزنید و گزینه جایگزینی همین ردیف را انتخاب کنید.", vbInformation, "حالت ویرایش"
    Else
        newRef = InputBox("شماره ثبت سفارش:", "ویرایش سریع ردیف " & rowNo, wa.Cells(r, 3).Text)
        If StrPtr(newRef) <> 0 Then wa.Cells(r, 3).Value = Trim(newRef)
        newAmt = InputBox("مبلغ حواله (فقط عدد):", "ویرایش سریع ردیف " & rowNo, wa.Cells(r, 19).Text)
        If StrPtr(newAmt) <> 0 Then
            newAmt = Replace(Trim(newAmt), ",", "")
            If newAmt = "" Then
                wa.Cells(r, 19).ClearContents
            ElseIf IsNumeric(newAmt) Then
                wa.Cells(r, 19).Value = CDbl(newAmt)
                wa.Cells(r, 19).NumberFormat = "#,##0.00"
            Else
                MsgBox "مبلغ واردشده عددی نیست؛ تغییر اعمال نشد.", vbExclamation
            End If
        End If
        newCurr = InputBox("نوع ارز (مثلاً EUR یا USD):", "ویرایش سریع ردیف " & rowNo, wa.Cells(r, 20).Text)
        If StrPtr(newCurr) <> 0 Then wa.Cells(r, 20).Value = Trim(newCurr)
        MsgBox "ردیف " & rowNo & " اصلاح شد.", vbInformation, "ویرایش سریع"
    End If
End Sub

Public Sub RestoreFromArchive()
    Dim wa As Worksheet
    Dim rowNo As String, found As Range
    Set wa = ThisWorkbook.Worksheets(8)
    rowNo = InputBox("شماره ردیف بایگانی (ستون A شیت بایگانی_پرونده‌ها):", "بازگردانی به محاسبه‌گر", "")
    If Trim(rowNo) = "" Or Not IsNumeric(rowNo) Then Exit Sub
    Set found = wa.Range("A3:A1000").Find(What:=CLng(rowNo), LookIn:=xlValues, LookAt:=xlWhole)
    If found Is Nothing Then
        MsgBox "ردیف " & rowNo & " در بایگانی پیدا نشد.", vbExclamation, "بازگردانی"
        Exit Sub
    End If
    LoadArchiveRowToCalculator found.Row
    EditingArchiveRow = found.Row
    MsgBox "ردیف " & rowNo & " به محاسبه‌گر بازگردانده شد — آماده چاپ A4 یا اصلاح و ذخیره مجدد در همین ردیف.", vbInformation, "بازگردانی"
End Sub

Private Sub LoadArchiveRowToCalculator(ByVal r As Long)
    Dim ws As Worksheet, wa As Worksheet
    Set ws = ThisWorkbook.Worksheets(1)
    Set wa = ThisWorkbook.Worksheets(8)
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
    If wa.Cells(r, 19).Value <> "" And IsNumeric(wa.Cells(r, 19).Value) Then
        ws.Range("E6").Value = CDbl(wa.Cells(r, 19).Value)
        ws.Range("E6").NumberFormat = "#,##0.00"
    End If
    If wa.Cells(r, 20).Text <> "" Then ws.Range("F6").Value = wa.Cells(r, 20).Text
    ws.Activate
    ws.Calculate
End Sub
