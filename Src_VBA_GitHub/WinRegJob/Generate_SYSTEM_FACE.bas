Attribute VB_Name = "Generate_SYSTEM_FACE"
' @GITHUB_EXPORT

Option Explicit

Public Sub Generate_SYSTEM_FACE()
    On Error GoTo Err_Job

    Dim srcDir As String
    Dim outMdFile As String

    srcDir = "E:\ASPy\WinReg_ver3\GitHub\Src"
    outMdFile = "E:\ASPy\WinReg_ver3\GitHub\SYSTEM_FACE.md"

    Call WinRegPgm.DocExtractor.GenerateSystemFaceDoc(srcDir, outMdFile)

    MsgBox "Документ 'Лицо системы' успешно сформирован:" & vbCrLf & outMdFile, vbInformation, "WinReg GitHub Release"
    Exit Sub

Err_Job:
    Debug.Print "[JOB КРИТ] Сбой Generate_SYSTEM_FACE: " & Err.Number & " - " & Err.Description
    MsgBox "Ошибка генерации SYSTEM_FACE.md:" & vbCrLf & Err.Description, vbCritical, "WinReg GitHub Release"
End Sub

