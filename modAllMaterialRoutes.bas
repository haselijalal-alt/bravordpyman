Attribute VB_Name = "modAllMaterialRoutes"
Option Explicit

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

Private Function AMR_JsonString(ByVal value As String) As String
    value = Replace(value, "\\", "\\\\")
    value = Replace(value, """", "\""")
    value = Replace(value, vbCr, " ")
    value = Replace(value, vbLf, " ")
    AMR_JsonString = """" & value & """"
End Function

Public Sub ShowAllMaterialRoutes()
    Dim wsD As Worksheet, wsF As Worksheet, baseRaw As String
    Dim baseLat As Double, baseLon As Double, pLat As Double, pLon As Double
    Dim r As Long, n As Long, raw As String, json As String, template As String
    Dim fso As Object, stm As Object, html As String, outPath As String, templatePath As String
    Dim errMsg As String

    On Error GoTo Fail
    Set wsD = ThisWorkbook.Worksheets("DATA")
    Set wsF = ThisWorkbook.Worksheets("FRM")

    baseRaw = Trim$(CStr(wsD.Range("B8").Value2))
    If Not AMR_ParsePoint(baseRaw, baseLat, baseLon) Then
        MsgBox "Invalid project coordinates in DATA!B8. Set the project point first.", vbExclamation, "All material routes"
        Exit Sub
    End If

    json = "[": n = 0
    For r = 2 To 15
        raw = Trim$(CStr(wsF.Cells(r, "B").Value2))
        If Len(raw) > 0 Then
            If AMR_ParsePoint(raw, pLat, pLon) Then
                If n > 0 Then json = json & ","
                json = json & "{""row"":" & CStr(r) & ",""point"":""" & AMR_Number(pLat) & "," & AMR_Number(pLon) & """,""targetName"":" & AMR_JsonString(Trim$(CStr(wsF.Cells(r, "D").Value2))) & "}"
                n = n + 1
            End If
        End If
    Next r
    json = json & "]"

    If n = 0 Then
        MsgBox "No valid saved destinations were found in FRM!B2:B15.", vbInformation, "All material routes"
        Exit Sub
    End If

    templatePath = ThisWorkbook.Path & "\AllMaterialRoutesTemplate.html"
    outPath = ThisWorkbook.Path & "\AllMaterialRoutes.html"
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(templatePath) Then
        MsgBox "AllMaterialRoutesTemplate.html was not found beside the workbook.", vbCritical, "All material routes"
        Exit Sub
    End If

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2: stm.Charset = "utf-8": stm.Open
    stm.LoadFromFile templatePath
    template = stm.ReadText(-1): stm.Close
    html = Replace(template, "__BASEPOINT__", "{""lat"":" & AMR_Number(baseLat) & ",""lon"":" & AMR_Number(baseLon) & "}")
    html = Replace(html, "__ROUTES__", json)

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2: stm.Charset = "utf-8": stm.Open
    stm.WriteText html
    stm.SaveToFile outPath, 2
    stm.Close
    ThisWorkbook.FollowHyperlink outPath
    Exit Sub

Fail:
    errMsg = "Error creating the combined route map:" & vbCrLf & Err.Number & " - " & Err.Description
    On Error Resume Next
    If Not stm Is Nothing Then If stm.State = 1 Then stm.Close
    MsgBox errMsg, vbCritical, "All material routes"
End Sub
