Attribute VB_Name = "J4301LLOfflineHive"
' @GITHUB_EXPORT

Option Explicit

Public Sub J4301LLOfflineHive( _
    Optional ByVal ipntStr As String = "3", _
    Optional ByVal hivePath As String = "E:\hkcu_dump.hiv", _
    Optional ByVal mountRoot As String = "HKCU", _
    Optional ByVal targetDbms As String = "ACCDB")

    On Error Resume Next: Reset: On Error GoTo 0
    On Error GoTo Err_Job

    Dim dd As Object: Set dd = CreateObject("Scripting.Dictionary")
    dd("PNTS") = "EXCEL"
    dd("DWH") = UCase$(Trim$(targetDbms))

    Call WinRegPgm.LLCore.LLtoDWH( _
        CLng(Val(ipntStr)), hivePath, mountRoot, dd, "LL Offline Hive: " & hivePath)
    Call J4304VerifyIntegrity.J4304VerifyIntegrity(ipntStr, "1")
    Exit Sub

Err_Job:
    Debug.Print "[JOB CRIT] J4301LLOfflineHive failed: " _
        & Err.Number & " - " & Err.Description
    Reset
    Err.Raise vbObjectError + 802, "J4301LLOfflineHive", Err.Description
End Sub

