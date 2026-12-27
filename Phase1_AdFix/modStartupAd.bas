Attribute VB_Name = "modStartupAd"
Option Explicit

' زمان بسته شدن فرم تبليغاتي و وضعيت زمان بندي
Private gStartupAdCloseAt As Date
Private gStartupAdIsScheduled As Boolean

' فرم تبليغاتي به مدت تعيين شده نمايش داده مي شود؛ بدون حلقه انتظار و DoEvents
Public Sub StartStartupAdTimer(Optional ByVal DisplaySeconds As Long = 5)
    If DisplaySeconds < 1 Then DisplaySeconds = 1

    CancelStartupAdTimer

    gStartupAdCloseAt = DateAdd("s", DisplaySeconds, Now)
    Application.OnTime EarliestTime:=gStartupAdCloseAt, _
        Procedure:="'" & ThisWorkbook.Name & "'!CloseStartupAd", _
        Schedule:=True
    gStartupAdIsScheduled = True
End Sub

' توسط Application.OnTime فراخواني مي شود
Public Sub CloseStartupAd()
    Dim frm As Object

    gStartupAdIsScheduled = False
    For Each frm In VBA.UserForms
        If StrComp(frm.Name, "UserForm6", vbTextCompare) = 0 Then
            Unload frm
            Exit For
        End If
    Next frm
End Sub

' هنگام بستن فايل يا بروز خطا، فراخواني زمان بندي شده لغو مي شود
Public Sub CancelStartupAdTimer()
    If Not gStartupAdIsScheduled Then Exit Sub

    On Error Resume Next
    Application.OnTime EarliestTime:=gStartupAdCloseAt, _
        Procedure:="'" & ThisWorkbook.Name & "'!CloseStartupAd", _
        Schedule:=False
    On Error GoTo 0

    gStartupAdIsScheduled = False
End Sub
