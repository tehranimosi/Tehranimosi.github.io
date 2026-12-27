Attribute VB_Name = "ArchiveUpgrade"
Option Explicit

' =============================================================================
' نسخه v17 — ماژول کامل و ایمن بایگانی (۲۷ ستون A:AA)، اصلاح، پاک‌سازی و PDF
' راهنمای فعال‌سازی یک‌باره در اکسل ویندوز (حدود ۲۰ ثانیه):
' 1) کلیدهای Alt + F11 را بزنید.
' 2) ماژول قدیمی ArchiveUpgrade (اگر وجود دارد) را حذف یا جایگزین کنید.
' 3) از منوی File گزینه Import File... را انتخاب کرده و همین فایل (.bas) را وارد کنید.
' 4) دکمه‌های شیت‌ها را به رویه‌های زیر وصل کنید (راست‌کلیک -> Assign Macro):
'    - ذخیره در بایگانی     -> SaveToArchiveFull
'    - ویرایش ردیف بایگانی   -> EditArchiveRow
'    - بازیابی به محاسبه‌گر  -> RestoreFromArchive
'    - پاک کردن محاسبه‌گر    -> ClearCalculatorFormFull
'    - پاک کردن محاسبه گروهی -> ClearBatchForm
'    - پاک کردن واردات طلا   -> ClearGoldFormFull
'    - چاپ / PDF امن         -> ExportCalculatorPDF
' =============================================================================

Private EditingArchiveRow As Long

Private Const SH_CALC As String = "محاسبه‌گر"
Private Const SH_BATCH As String = "محاسبه_گروهی"
Private Const SH_GOLD As String = "واردات_طلا"
Private Const SH_ARCH As String = "بایگانی_پرونده‌ها"
Private Const ARCH_FIRST_ROW As Long = 3
Private Const ARCH_MAX_ROW As Long = 1000

Public Sub SaveToArchiveFull()
    On Error GoTo ErrHandler
    Dim ws As Worksheet, wa As Worksheet
    Dim nr As Long, existingRow As Long
    Dim refNo As String
    Dim ans As VbMsgBoxResult

    Set ws = ThisWorkbook.Worksheets(SH_CALC)
    Set wa = ThisWorkbook.Worksheets(SH_ARCH)

    If ws.ProtectContents Or wa.ProtectContents Then
        MsgBox "شیت محاسبه‌گر یا بایگانی محافظت‌شده است. ابتدا Unprotect کنید.", vbExclamation, "ذخیره بایگانی"
        Exit Sub
    End If

    Application.Calculate
    refNo = Trim(ws.Range("B6").Text)
    If refNo = "" Then
        MsgBox "شماره ثبت سفارش (سلول B6) خالی است. لطفاً ابتدا شماره را در B6 وارد کنید.", vbExclamation, "ثبت بایگانی متوقف شد"
        Exit Sub
    End If
    If Left(refNo, 1) = "=" Or Left(refNo, 1) = "+" Or Left(refNo, 1) = "-" Or Left(refNo, 1) = "@" Then
        MsgBox "شماره ثبت سفارش نباید با = یا + یا - یا @ شروع شود.", vbExclamation, "ورودی ناامن"
        Exit Sub
    End If

    existingRow = 0
    If EditingArchiveRow >= ARCH_FIRST_ROW And EditingArchiveRow <= ARCH_MAX_ROW Then
        existingRow = EditingArchiveRow
    Else
        Dim f As Range
        Set f = wa.Range("C" & ARCH_FIRST_ROW & ":C" & ARCH_MAX_ROW).Find(What:=refNo, LookIn:=xlValues, LookAt:=xlWhole)
        If Not f Is Nothing Then existingRow = f.Row
    End If

    If existingRow >= ARCH_FIRST_ROW Then
        ans = MsgBox( _
            "پرونده «" & refNo & "» قبلاً در ردیف " & wa.Cells(existingRow, 1).Text & " بایگانی ثبت شده است." & vbCrLf & vbCrLf & _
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
        If MsgBox("پرونده «" & refNo & "» با تأمین «" & ws.Range("B13").Text & "» و صدور «" & ws.Range("E13").Text & "» در بایگانی (۲۷ ستون) ثبت و فایل ذخیره شود؟", vbYesNo + vbQuestion, "تأیید ثبت بایگانی") <> vbYes Then Exit Sub
        nr = NextArchiveRow(wa)
    End If

    If nr > ARCH_MAX_ROW Then
        MsgBox "ظرفیت بایگانی (" & (ARCH_MAX_ROW - ARCH_FIRST_ROW + 1) & " ردیف) پر شده است!", vbCritical, "ظرفیت پر"
        Exit Sub
    End If

    WriteArchiveRow ws, wa, nr, refNo
    EditingArchiveRow = 0
    ThisWorkbook.Save
    MsgBox "پرونده در ردیف " & wa.Cells(nr, 1).Text & " (هر ۲۷ ستون A:AA) ثبت و فایل ذخیره شد.", vbInformation, "بایگانی کامل"
    Exit Sub

ErrHandler:
    MsgBox "خطا در ثبت بایگانی: " & Err.Description, vbCritical, "خطای VBA"
End Sub

Private Function NextArchiveRow(ByVal wa As Worksheet) As Long
    Dim lastC As Long, lastA As Long, lastR As Long
    lastA = wa.Cells(wa.Rows.Count, 1).End(xlUp).Row
    lastC = wa.Cells(wa.Rows.Count, 3).End(xlUp).Row
    lastR = IIf(lastA > lastC, lastA, lastC)
    If lastR < ARCH_FIRST_ROW - 1 Then lastR = ARCH_FIRST_ROW - 1
    NextArchiveRow = lastR + 1
End Function

Private Function NextSeqNumber(ByVal wa As Worksheet) As Long
    Dim mx As Variant
    mx = Application.WorksheetFunction.Max(wa.Range("A" & ARCH_FIRST_ROW & ":A" & ARCH_MAX_ROW))
    If IsNumeric(mx) Then NextSeqNumber = CLng(mx) + 1 Else NextSeqNumber = 1
End Function

Private Sub WriteArchiveRow(ByVal ws As Worksheet, ByVal wa As Worksheet, ByVal nr As Long, ByVal refNo As String)
    If Trim(wa.Cells(nr, 1).Text) = "" Then wa.Cells(nr, 1).Value = NextSeqNumber(wa)
    wa.Cells(nr, 2).Value = ws.Range("F1").Text
    wa.Cells(nr, 3).Value = "'" & refNo
    wa.Cells(nr, 4).Value = "'" & Trim(ws.Range("B5").Text)
    wa.Cells(nr, 5).Value = ws.Range("B12").Text
    wa.Cells(nr, 6).Value = ws.Range("E12").Text
    wa.Cells(nr, 7).Value = ws.Range("B18").Text
    wa.Cells(nr, 8).Value = ws.Range("B13").Text
    wa.Cells(nr, 9).Value = ws.Range("E13").Text
    wa.Cells(nr, 10).Value = ws.Range("B31").Text
    wa.Cells(nr, 11).Value = ws.Range("E31").Text
    wa.Cells(nr, 12).Value = ws.Range("B38").Text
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
    ' ستون‌های تکمیلی کنترل ریسک v17 (U:AA)
    wa.Cells(nr, 21).Value = ws.Range("J35").Text
    wa.Cells(nr, 22).Value = ws.Range("M35").Value
    wa.Cells(nr, 23).Value = ws.Range("J36").Text
    wa.Cells(nr, 24).Value = ws.Range("M36").Value
    wa.Cells(nr, 25).Value = ws.Range("J37").Text
    wa.Cells(nr, 26).Value = ws.Range("M37").Text
    wa.Cells(nr, 27).Value = ws.Range("J38").Value
End Sub

Public Sub ClearCalculatorFormFull()
    On Error GoTo ErrHandler
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SH_CALC)
    If MsgBox("آیا تمام فیلدهای محاسبه‌گر (شامل شماره سفارش، مبلغ، جدول چندکدی و بلوک تکمیلی H35:M38) پاک شوند؟", vbYesNo + vbQuestion, "تأیید پاک‌سازی") <> vbYes Then Exit Sub

    ws.Range("B5,B6,E6,B14,B15,E15,B17,H6:H17,M35,M36,J38").ClearContents
    ws.Range("F6").Value = "EUR"
    ws.Range("B8").Value = "مرکز مبادله (مستقیم) | بانک یا صرافی"
    ws.Range("B12").Value = "حواله ارزی"
    ws.Range("E12").Value = "غیرتولیدی (تجاری)"
    ws.Range("B13").Value = "xxxx/xx/xx"
    ws.Range("E13").Value = "xxxx/xx/xx"
    ws.Range("E14").Value = "خیر"
    ws.Range("B16").Value = "بله"
    ws.Range("E16").Value = "خیر"
    ws.Range("B18").Value = "کالاهای اساسی و سایر کالاها"
    ws.Range("B19").Value = "هیچ‌کدام (حالت عادی)"
    ws.Range("J35").Value = "xxxx/xx/xx"
    ws.Range("J36").Value = "xxxx/xx/xx"
    ws.Range("J37").Value = "در انتظار مصوبه"
    ws.Range("M37").Value = "خیر"
    EditingArchiveRow = 0
    ws.Calculate
    MsgBox "فرم محاسبه‌گر به‌طور کامل پاک‌سازی شد.", vbInformation, "پاک‌سازی کامل"
    Exit Sub

ErrHandler:
    MsgBox "خطا در پاک‌سازی محاسبه‌گر: " & Err.Description, vbCritical, "خطای VBA"
End Sub

Public Sub ClearBatchForm()
    On Error GoTo ErrHandler
    Dim wb As Worksheet
    Set wb = ThisWorkbook.Worksheets(SH_BATCH)
    If MsgBox("آیا تمام ردیف‌های ورودی در شیت «محاسبه_گروهی» پاک شوند؟", vbYesNo + vbQuestion, "تأیید پاک‌سازی گروهی") <> vbYes Then Exit Sub
    wb.Range("A6:A55,M6:O55,R6:S55").ClearContents
    wb.Calculate
    MsgBox "ورودی‌های محاسبه گروهی پاک شد.", vbInformation, "پاک‌سازی گروهی"
    Exit Sub

ErrHandler:
    MsgBox "خطا در پاک‌سازی گروهی: " & Err.Description, vbCritical, "خطای VBA"
End Sub

Public Sub ClearGoldFormFull()
    On Error GoTo ErrHandler
    Dim wg As Worksheet
    Set wg = ThisWorkbook.Worksheets(SH_GOLD)
    If MsgBox("آیا تمام تاریخ‌ها و ورودی‌های شیت «واردات_طلا» (از جمله B10) پاک شوند؟", vbYesNo + vbQuestion, "تأیید پاک‌سازی طلا") <> vbYes Then Exit Sub
    wg.Range("B6").Value = "xxxx/xx/xx"
    wg.Range("E6").Value = "xxxx/xx/xx"
    wg.Range("B7").Value = "xxxx/xx/xx"
    wg.Range("E7").Value = "xxxx/xx/xx"
    wg.Range("B10").Value = "xxxx/xx/xx"
    wg.Range("E10").Value = "طلا (شمش استاندارد)"
    wg.Range("B5").Value = "حواله ارزی"
    wg.Range("E5").Value = "بله"
    wg.Calculate
    MsgBox "فرم واردات طلا به‌طور کامل پاک‌سازی شد.", vbInformation, "پاک‌سازی طلا"
    Exit Sub

ErrHandler:
    MsgBox "خطا در پاک‌سازی واردات طلا: " & Err.Description, vbCritical, "خطای VBA"
End Sub

Public Sub EditArchiveRow()
    On Error GoTo ErrHandler
    Dim wa As Worksheet
    Dim rowNo As String, found As Range
    Dim modeAns As VbMsgBoxResult
    Dim newRef As String, newAmt As String, newCurr As String

    Set wa = ThisWorkbook.Worksheets(SH_ARCH)
    rowNo = InputBox("شماره ردیف بایگانی برای اصلاح (ستون A شیت بایگانی_پرونده‌ها):", "ویرایش ردیف بایگانی", "")
    If Trim(rowNo) = "" Or Not IsNumeric(rowNo) Then Exit Sub
    Set found = wa.Range("A" & ARCH_FIRST_ROW & ":A" & ARCH_MAX_ROW).Find(What:=CLng(rowNo), LookIn:=xlValues, LookAt:=xlWhole)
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
        MsgBox "ردیف " & rowNo & " (همراه فیلدهای تکمیلی U:AA) به محاسبه‌گر منتقل شد. پس از اصلاح، «SaveToArchiveFull» را بزنید.", vbInformation, "حالت ویرایش"
    Else
        newRef = InputBox("شماره ثبت سفارش:", "ویرایش سریع ردیف " & rowNo, wa.Cells(r, 3).Text)
        If StrPtr(newRef) <> 0 Then
            newRef = Trim(newRef)
            If Left(newRef, 1) = "=" Then newRef = "'" & newRef
            wa.Cells(r, 3).Value = "'" & newRef
        End If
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
        ThisWorkbook.Save
        MsgBox "ردیف " & rowNo & " اصلاح و فایل ذخیره شد.", vbInformation, "ویرایش سریع"
    End If
    Exit Sub

ErrHandler:
    MsgBox "خطا در ویرایش بایگانی: " & Err.Description, vbCritical, "خطای VBA"
End Sub

Public Sub RestoreFromArchive()
    On Error GoTo ErrHandler
    Dim wa As Worksheet
    Dim rowNo As String, found As Range
    Set wa = ThisWorkbook.Worksheets(SH_ARCH)
    rowNo = InputBox("شماره ردیف بایگانی (ستون A):", "بازگردانی به محاسبه‌گر", "")
    If Trim(rowNo) = "" Or Not IsNumeric(rowNo) Then Exit Sub
    Set found = wa.Range("A" & ARCH_FIRST_ROW & ":A" & ARCH_MAX_ROW).Find(What:=CLng(rowNo), LookIn:=xlValues, LookAt:=xlWhole)
    If found Is Nothing Then
        MsgBox "ردیف " & rowNo & " در بایگانی پیدا نشد.", vbExclamation, "بازگردانی"
        Exit Sub
    End If
    LoadArchiveRowToCalculator found.Row
    EditingArchiveRow = found.Row
    MsgBox "ردیف " & rowNo & " به محاسبه‌گر بازگردانده شد.", vbInformation, "بازگردانی"
    Exit Sub

ErrHandler:
    MsgBox "خطا در بازگردانی: " & Err.Description, vbCritical, "خطای VBA"
End Sub

Private Sub LoadArchiveRowToCalculator(ByVal r As Long)
    Dim ws As Worksheet, wa As Worksheet
    Set ws = ThisWorkbook.Worksheets(SH_CALC)
    Set wa = ThisWorkbook.Worksheets(SH_ARCH)
    ws.Range("B5,B6,E6,B14,B15,E15,B17,H6:H17,M35,M36,J38").ClearContents
    ws.Range("J35").Value = "xxxx/xx/xx"
    ws.Range("J36").Value = "xxxx/xx/xx"
    ws.Range("J37").Value = "در انتظار مصوبه"
    ws.Range("M37").Value = "خیر"
    If wa.Cells(r, 3).Text <> "" Then ws.Range("B6").Value = "'" & wa.Cells(r, 3).Text
    If wa.Cells(r, 4).Text <> "" Then ws.Range("B5").Value = "'" & wa.Cells(r, 4).Text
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
    ' بازیابی ستون‌های تکمیلی U:AA
    If wa.Cells(r, 21).Text <> "" Then ws.Range("J35").Value = wa.Cells(r, 21).Text
    If wa.Cells(r, 22).Value <> "" Then ws.Range("M35").Value = wa.Cells(r, 22).Value
    If wa.Cells(r, 23).Text <> "" Then ws.Range("J36").Value = wa.Cells(r, 23).Text
    If wa.Cells(r, 24).Value <> "" Then ws.Range("M36").Value = wa.Cells(r, 24).Value
    If wa.Cells(r, 25).Text <> "" Then ws.Range("J37").Value = wa.Cells(r, 25).Text
    If wa.Cells(r, 26).Text <> "" Then ws.Range("M37").Value = wa.Cells(r, 26).Text
    If wa.Cells(r, 27).Value <> "" Then ws.Range("J38").Value = wa.Cells(r, 27).Value
    ws.Activate
    ws.Calculate
End Sub

Public Sub ExportCalculatorPDF()
    On Error GoTo ErrHandler
    Dim ws As Worksheet
    Dim outDir As String, outFile As String
    Set ws = ThisWorkbook.Worksheets(SH_CALC)
    Application.Calculate
    outDir = ThisWorkbook.Path
    If outDir = "" Then
        MsgBox "ابتدا فایل اکسل را روی سیستم ذخیره کنید تا مسیر خروجی PDF مشخص باشد.", vbExclamation, "خروجی PDF"
        Exit Sub
    End If
    outFile = outDir & Application.PathSeparator & "Report_" & Format(Now, "yyyy-mm-dd_HH-MM-SS") & ".pdf"
    If Dir(outFile) <> "" Then
        outFile = outDir & Application.PathSeparator & "Report_" & Format(Now, "yyyy-mm-dd_HH-MM-SS") & "_" & Int(Rnd() * 900 + 100) & ".pdf"
    End If
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=outFile, Quality:=xlQualityStandard, IgnorePrintAreas:=False, OpenAfterPublish:=True
    MsgBox "فایل PDF ذخیره شد:" & vbCrLf & outFile, vbInformation, "خروجی PDF"
    Exit Sub

ErrHandler:
    MsgBox "خطا در خروجی PDF: " & Err.Description, vbCritical, "خطای VBA"
End Sub
