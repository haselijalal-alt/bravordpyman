VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Function UniChar(str As String) As String
    Dim i As Integer
    Dim result As String
    result = ""
    For i = 1 To Len(str)
        result = result & ChrW(Val("&H" & Mid(str, i, 2)))
    Next i
    UniChar = result
End Function

Private Sub Workbook_Open()
    On Error GoTo StartupError

    ' نمايش فرم تبليغاتي بدون متوقف کردن روند راه اندازي اکسل
    UserForm6.Show vbModeless
    StartStartupAdTimer

    ' آماده سازي شيت ها و حفاظت اطلاعات
    ThisWorkbook.Worksheets("Items").Visible = xlSheetVeryHidden
    ThisWorkbook.Sheets("DATA").Activate

    With ThisWorkbook.Worksheets("DATA")
        .Protect Password:="1234", _
            DrawingObjects:=True, _
            Contents:=True, _
            Scenarios:=True, _
            UserInterfaceOnly:=True
    End With

    Exit Sub

StartupError:
    ' در صورت خطا، زمان بندي تبليغ لغو و فرم بسته شود تا برنامه معطل نماند
    Dim startupErrorText As String
    startupErrorText = Err.Description
    CancelStartupAdTimer
    CloseStartupAd
    MsgBox "خطا در آماده سازي برنامه: " & startupErrorText, vbExclamation, "BIM Calculator"
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    CancelStartupAdTimer
    CloseStartupAd
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    BIM_HandleAdjustmentChange Sh, Target
End Sub
