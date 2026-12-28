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
    value = Replace(value, "\", "-")
    value = Replace(value, """", "'")
    value = Replace(value, vbCr, " ")
    value = Replace(value, vbLf, " ")
    AMR_JsonString = """" & value & """"
End Function

Private Function AMR_NewToken() As String
    Randomize
    AMR_NewToken = Replace(Format$(Now, "yyyymmddhhnnss") & Hex$(CLng(Rnd() * 2147483000#)), " ", "")
End Function

Private Function AMR_Quote(ByVal value As String) As String
    AMR_Quote = Chr$(34) & value & Chr$(34)
End Function

Private Function AMR_StartBridge(ByVal htmlPath As String, ByVal token As String) As Long
    Dim psPath As String, cmd As String, sh As Object, http As Object
    Dim port As Long, waitTry As Long, logPath As String
    Dim lastErr As String

    On Error GoTo Failed
    psPath = ThisWorkbook.Path & "\RouteBridgeServer.ps1"
    logPath = ThisWorkbook.Path & "\RouteBridgeLog.txt"

    If Dir$(psPath) = vbNullString Then
        MsgBox "فایل RouteBridgeServer.ps1 کنار فایل اکسل پیدا نشد:" & vbCrLf & psPath, vbCritical, "ارتباط با نقشه"
        Exit Function
    End If
    If Dir$(htmlPath) = vbNullString Then
        MsgBox "فایل HTML نقشه ساخته نشده است:" & vbCrLf & htmlPath, vbCritical, "ارتباط با نقشه"
        Exit Function
    End If

    Randomize
    port = 48000 + Int(Rnd() * 12000)
    Set sh = CreateObject("WScript.Shell")

    ' Capture PowerShell startup/parser errors in the same log instead of hiding them.
    cmd = "cmd.exe /d /c " & Chr$(34) & _
          "powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File " & _
          AMR_Quote(psPath) & " -WorkbookPath " & AMR_Quote(ThisWorkbook.FullName) & _
          " -HtmlPath " & AMR_Quote(htmlPath) & " -Token " & AMR_Quote(token) & _
          " -Port " & CStr(port) & " >> " & AMR_Quote(logPath) & " 2>&1" & Chr$(34)

    sh.Run cmd, 0, False

    ' Short bounded health check: never leave Excel in a long retry loop.
    For waitTry = 1 To 8
        DoEvents
        On Error Resume Next
        Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
        http.setTimeouts 300, 300, 500, 500
        http.Open "GET", "http://127.0.0.1:" & CStr(port) & "/health?token=" & token, False
        http.Send
        If Err.Number = 0 Then
            If http.Status = 200 And Trim$(CStr(http.responseText)) = "OK" Then
                AMR_StartBridge = port
                On Error GoTo 0
                Exit Function
            Else
                lastErr = "HTTP " & CStr(http.Status) & ": " & CStr(http.responseText)
            End If
        Else
            lastErr = CStr(Err.Number) & " - " & Err.Description
        End If
        Err.Clear
        Set http = Nothing
        On Error GoTo Failed
        Application.Wait Now + TimeSerial(0, 0, 1)
    Next waitTry

    On Error Resume Next
    Open logPath For Append As #1
    Print #1, Format$(Now, "yyyy-mm-dd hh:nn:ss") & "  VBA: سرور در مهلت کوتاه آماده نشد؛ " & lastErr
    Close #1
    On Error GoTo 0

    MsgBox "سرور نقشه در زمان کوتاه آماده نشد." & vbCrLf & _
           "لطفاً فایل RouteBridgeLog.txt کنار اکسل را برای بررسی ارسال کنید." & vbCrLf & _
           "آخرین خطا: " & lastErr, vbExclamation, "ارتباط با نقشه"
    Exit Function

Failed:
    MsgBox "خطا در راه‌اندازی ارتباط نقشه:" & vbCrLf & Err.Number & " - " & Err.Description, vbCritical, "ارتباط با نقشه"
End Function

Public Sub ShowAllMaterialRoutes()
    Dim wsD As Worksheet, wsF As Worksheet, baseRaw As String
    Dim baseLat As Double, baseLon As Double, pLat As Double, pLon As Double
    Dim r As Long, n As Long, raw As String, json As String, template As String
    Dim fso As Object, stm As Object, html As String, outPath As String, templatePath As String
    Dim errMsg As String, bridgeToken As String, bridgePort As Long, baseReady As Boolean

    On Error GoTo Fail
    Set wsD = ThisWorkbook.Worksheets("DATA")
    Set wsF = ThisWorkbook.Worksheets("FRM")

    baseRaw = Trim$(CStr(wsD.Range("B8").Value2))
    If Not AMR_ParsePoint(baseRaw, baseLat, baseLon) Then
        ' A neutral initial view is used only to let the user set the project point.
        baseLat = 35.6892
        baseLon = 51.3890
    End If
    baseReady = AMR_ParsePoint(baseRaw, pLat, pLon)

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
    html = Replace(html, "__BASEPOINT_VALID__", LCase$(CStr(baseReady)))
    html = Replace(html, "__ROUTES__", json)
    bridgeToken = AMR_NewToken()
    html = Replace(html, "__BRIDGE_TOKEN__", bridgeToken)

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2: stm.Charset = "utf-8": stm.Open
    stm.WriteText html
    stm.SaveToFile outPath, 2
    stm.Close

    bridgePort = AMR_StartBridge(outPath, bridgeToken)
    If bridgePort = 0 Then Exit Sub

    Dim mapUrl As String
    mapUrl = "http://127.0.0.1:" & CStr(bridgePort) & "/"
    CreateObject("WScript.Shell").Run """" & mapUrl & """", 1, False
    Exit Sub

Fail:
    errMsg = "Error creating the combined route map:" & vbCrLf & Err.Number & " - " & Err.Description
    On Error Resume Next
    If Not stm Is Nothing Then If stm.State = 1 Then stm.Close
    MsgBox errMsg & vbCrLf & vbCrLf & "گزارش ارتباط: " & ThisWorkbook.Path & "\RouteBridgeLog.txt", vbCritical, "نقشه جامع مسیرها"
End Sub
