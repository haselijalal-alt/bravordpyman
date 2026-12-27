Attribute VB_Name = "modAllMaterialRoutes"
Option Explicit

' نقشه جامع مسیرهای مصالح - داده ها از DATA!B8 و FRM!B2:B15 خوانده می شوند.
Private Function AMR_MaterialName(ByVal r As Long) As String
    Select Case r
        Case 2: AMR_MaterialName = "سیمان"
        Case 3: AMR_MaterialName = "شن و ماسه"
        Case 4: AMR_MaterialName = "سنگ لاشه و سنگ معدن"
        Case 5: AMR_MaterialName = "آجر و سرامیک"
        Case 6: AMR_MaterialName = "بلوک و قطعات پیش‌ساخته"
        Case 7: AMR_MaterialName = "میلگرد"
        Case 8: AMR_MaterialName = "کارهای فولادی سبک"
        Case 9: AMR_MaterialName = "کارهای فولادی سنگین"
        Case 10: AMR_MaterialName = "کابل و مفتول"
        Case 11: AMR_MaterialName = "اساس و زیراساس"
        Case 12: AMR_MaterialName = "آهک"
        Case 13: AMR_MaterialName = "پوکه"
        Case 14: AMR_MaterialName = "آسفالت"
        Case 15: AMR_MaterialName = "حمل خاک و نخاله"
    End Select
End Function

Private Function AMR_JsonEscape(ByVal s As String) As String
    s = Replace(s, "\\", "\\\\")
    s = Replace(s, """", "\"""")
    s = Replace(s, vbCr, "\\r")
    s = Replace(s, vbLf, "\\n")
    AMR_JsonEscape = s
End Function

Private Function AMR_ParsePoint(ByVal raw As String, ByRef lat As Double, ByRef lon As Double) As Boolean
    Dim p As Variant, a As String, b As String
    raw = Trim$(raw)
    p = Split(raw, ",")
    If UBound(p) <> 1 Then Exit Function
    a = Trim$(CStr(p(0))): b = Trim$(CStr(p(1)))
    If Not IsNumeric(Replace(a, ".", Application.DecimalSeparator)) Then
        If Not IsNumeric(a) Then Exit Function
    End If
    If Not IsNumeric(Replace(b, ".", Application.DecimalSeparator)) Then
        If Not IsNumeric(b) Then Exit Function
    End If
    lat = Val(Replace(a, ",", ".")): lon = Val(Replace(b, ",", "."))
    If lat < -90 Or lat > 90 Or lon < -180 Or lon > 180 Then Exit Function
    AMR_ParsePoint = True
End Function

Private Function AMR_Number(ByVal n As Double) As String
    AMR_Number = Replace(Format$(n, "0.000000"), Application.DecimalSeparator, ".")
End Function

Public Sub ShowAllMaterialRoutes()
    Dim wsD As Worksheet, wsF As Worksheet, baseRaw As String
    Dim baseLat As Double, baseLon As Double, pLat As Double, pLon As Double
    Dim r As Long, n As Long, raw As String, json As String, template As String
    Dim fso As Object, ts As Object, html As String, outPath As String, templatePath As String
    Dim nm As String, errMsg As String

    On Error GoTo Fail
    Set wsD = ThisWorkbook.Worksheets("DATA")
    Set wsF = ThisWorkbook.Worksheets("FRM")

    ' فرم UserForm8 فعلی پروژه، مبدأ را در DATA!B8 ذخیره می‌کند.
    baseRaw = Trim$(CStr(wsD.Range("B8").Value2))
    If Not AMR_ParsePoint(baseRaw, baseLat, baseLon) Then
        MsgBox "مختصات مبدأ در DATA!B8 معتبر نیست. ابتدا نقطه پروژه را تعیین کنید.", vbExclamation, "نقشه جامع مسیرها"
        Exit Sub
    End If

    json = "[": n = 0
    For r = 2 To 15
        raw = Trim$(CStr(wsF.Cells(r, "B").Value2))
        If Len(raw) > 0 Then
            If AMR_ParsePoint(raw, pLat, pLon) Then
                If n > 0 Then json = json & ","
                nm = AMR_MaterialName(r)
                json = json & "{""row"":" & CStr(r) & ",""name"":""" & AMR_JsonEscape(nm) & """,""point"":""" & AMR_Number(pLat) & "," & AMR_Number(pLon) & """}"
                n = n + 1
            End If
        End If
    Next r
    json = json & "]"

    If n = 0 Then
        MsgBox "هیچ مقصد معتبر و ذخیره‌شده‌ای در FRM!B2:B15 پیدا نشد.", vbInformation, "نقشه جامع مسیرها"
        Exit Sub
    End If

    templatePath = ThisWorkbook.Path & "\AllMaterialRoutesTemplate.html"
    outPath = ThisWorkbook.Path & "\AllMaterialRoutes.html"
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(templatePath) Then
        MsgBox "فایل AllMaterialRoutesTemplate.html کنار فایل اکسل پیدا نشد.", vbCritical, "نقشه جامع مسیرها"
        Exit Sub
    End If

    Set ts = fso.OpenTextFile(templatePath, 1, False, -1)
    template = ts.ReadAll: ts.Close
    html = Replace(template, "__BASEPOINT__", "{""lat"":" & AMR_Number(baseLat) & ",""lon"":" & AMR_Number(baseLon) & "}")
    html = Replace(html, "__ROUTES__", json)

    Set ts = fso.CreateTextFile(outPath, True, True)
    ts.Write html: ts.Close
    ThisWorkbook.FollowHyperlink outPath
    Exit Sub

Fail:
    errMsg = "خطا در ساخت نقشه جامع مسیرها:" & vbCrLf & Err.Number & " - " & Err.Description
    On Error Resume Next
    If Not ts Is Nothing Then ts.Close
    MsgBox errMsg, vbCritical, "نقشه جامع مسیرها"
End Sub
