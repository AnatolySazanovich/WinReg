Attribute VB_Name = "ExportGitHubWinReg"
' @GITHUB_EXPORT
' НАДСТРОЙКА: WinRegJob
' МОДУЛЬ: ExportGitHubWinReg
Option Explicit

Public Sub ExportGitHubWinReg()
    Dim baseArchiveDir As String
    baseArchiveDir = "E:\ASPy\WinReg_ver3\Archive\" & Format$(Now, "yyyymmdd")

    Dim srcGithubDir As String
    srcGithubDir = baseArchiveDir & "\Src_VBA_GitHub"

    ' 1. Выгружаем чистый релиз для GitHub (только модули/классы с меткой '@GITHUB_EXPORT во всех проектах)
    Call WinRegPgm.ModuleCodeFormatter.FormatAndExportProjects( _
        exportBaseDir:=srcGithubDir, _
        cleanCommentYears:="2026,2027", _
        githubOnly:=True _
        )

    ' 2. Сразу формируем паспорт комментариев и диагностики "Лицо системы" (SYSTEM_FACE.md)
    Call WinRegPgm.DocExtractor.GenerateSystemFaceDoc( _
        srcRootDir:=srcGithubDir, _
        outMdPath:=baseArchiveDir & "\SYSTEM_FACE.md" _
        )

    MsgBox "Релиз-пакет и SYSTEM_FACE.md успешно сформированы в:" & vbCrLf & baseArchiveDir, vbInformation, "WinReg GitHub Release"
End Sub


