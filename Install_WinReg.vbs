' ============================================================================
' AUTOMATED BUILD AND REGISTRATION SCRIPT FOR WINREG & WINLOCK ADD-INS (.xlam)
' ============================================================================
Option Explicit

Dim fso, rootDir, srcDir, xlApp
Set fso = CreateObject("Scripting.FileSystemObject")
rootDir = fso.GetParentFolderName(WScript.ScriptFullName) & "\"
srcDir = rootDir & "Src_VBA_GitHub\"

If Not fso.FolderExists(srcDir) Then
    WScript.StdOut.WriteLine "[ERROR] Source folder not found: " & srcDir
    WScript.Quit 1
End If

WScript.StdOut.WriteLine Now & " | [INSTALLER] Starting Excel instance..."
Set xlApp = CreateObject("Excel.Application")
xlApp.Visible = False
xlApp.DisplayAlerts = False

On Error Resume Next
Dim testAccess
testAccess = xlApp.Workbooks.Add().VBProject.Name
If Err.Number <> 0 Then
    xlApp.Quit
    WScript.StdOut.WriteLine "[ERROR] Enable in Excel: File -> Options -> Trust Center -> Trust Center Settings -> Macro Settings -> 'Trust access to the VBA project object model'."
    WScript.Quit 1
End If
xlApp.ActiveWorkbook.Close False
On Error GoTo 0

' Create a temporary workbook so xlApp.AddIns.Add works properly
Dim dummyWb
Set dummyWb = xlApp.Workbooks.Add(1)

Dim ai
For Each ai In xlApp.AddIns
    If Left(LCase(ai.Name), 6) = "winreg" Or Left(LCase(ai.Name), 7) = "winlock" Or Left(LCase(ai.Name), 9) = "winkernel" Then
        On Error Resume Next
        ai.Installed = False
        On Error GoTo 0
    End If
Next

' Build order strictly from base layers to top layers (Ini -> API -> Pgm -> Job)
BuildAddIn "WinLockIni", Array()
BuildAddIn "WinLockAPI", Array()
BuildAddIn "WinKernelAPI", Array()
BuildAddIn "WinLockPgm", Array("WinLockIni", "WinLockAPI", "WinKernelAPI")
BuildAddIn "WinRegIni", Array()
BuildAddIn "WinRegAPI", Array("WinKernelAPI")
BuildAddIn "WinRegPgm", Array("WinRegIni", "WinRegAPI", "WinKernelAPI", "WinLockIni", "WinLockPgm")
BuildAddIn "WinRegJob", Array("WinRegIni", "WinRegAPI", "WinRegPgm", "WinLockIni", "WinLockPgm")

dummyWb.Close False
xlApp.Quit

Set xlApp = Nothing
Set fso = Nothing

WScript.StdOut.WriteLine Now & " | [INSTALLER] All WinReg and WinLock add-ins built and registered in: " & rootDir

Sub BuildAddIn(projName, refList)
    Dim projSrcPath, outXlamPath, wb, vbProj, fld, fl, ext, refName, addInObj
    projSrcPath = srcDir & projName
    outXlamPath = rootDir & projName & ".xlam"

    If Not fso.FolderExists(projSrcPath) Then Exit Sub
    If fso.FileExists(outXlamPath) Then fso.DeleteFile outXlamPath, True

    WScript.StdOut.WriteLine Now & " | [BUILD] Compiling " & projName & ".xlam..."

    Set wb = xlApp.Workbooks.Add(1)
    Set vbProj = wb.VBProject
    vbProj.Name = projName

    ' Attach required references to previously built local add-ins
    For Each refName In refList
        If fso.FileExists(rootDir & refName & ".xlam") Then
            vbProj.References.AddFromFile rootDir & refName & ".xlam"
        End If
    Next

    ' Attach ADODB (Microsoft ActiveX Data Objects) library for WinRegPgm
    If LCase(projName) = "winregpgm" Then
        On Error Resume Next
        vbProj.References.AddFromGuid "{B691E011-1797-432E-907A-4D8C69339129}", 6, 1
        If Err.Number <> 0 Then
            Err.Clear
            vbProj.References.AddFromGuid "{B691E011-1797-432E-907A-4D8C69339129}", 6, 0
        End If
        If Err.Number <> 0 Then
            Err.Clear
            vbProj.References.AddFromGuid "{2A75196C-D9EB-4129-B803-931327F72D5C}", 2, 8
        End If
        If Err.Number <> 0 Then
            Err.Clear
            vbProj.References.AddFromFile "C:\Program Files\Common Files\System\ado\msado15.dll"
        End If
        On Error GoTo 0
    End If

    ' Import all .bas and .cls modules of the project
    Set fld = fso.GetFolder(projSrcPath)
    For Each fl In fld.Files
        ext = LCase(fso.GetExtensionName(fl.Name))
        If ext = "bas" Or ext = "cls" Then
            vbProj.VBComponents.Import fl.Path
        End If
    Next

    wb.IsAddin = True
    wb.SaveAs outXlamPath, 55 ' 55 = xlOpenXMLAddIn (.xlam)
    wb.Close False

    ' Register only the top-level WinRegJob add-in in Excel Add-Ins Manager
    If LCase(projName) = "winregjob" Then
        On Error Resume Next
        xlApp.AddIns(projName).Installed = False
        Set addInObj = xlApp.AddIns.Add(outXlamPath, False)
        addInObj.Installed = True
        On Error GoTo 0
    End If
End Sub
