Attribute VB_Name = "ModuleWinLockIni"
' @GITHUB_EXPORT

Option Explicit

Public Const WINLOCK_VERSION As String = "1.0.0"

Public ShowKillHint As Boolean

Public Const MSG_LOCK_FILE_HELD As String = "[WLK-RM-001]"
Public Const MSG_LOCK_REG_DENIED As String = "[WLK-REG-005]"
Public Const MSG_LOCK_REG_SHARING As String = "[WLK-REG-032]"
Public Const MSG_LOCK_REG_DELETED As String = "[WLK-REG-018]"
Public Const MSG_LOCK_REG_OTHER As String = "[WLK-REG-099]"

Public Const delimiter As String = ","
Public Const sep As String = delimiter
Public Const repository As String = "G:\box"

Public Const LockReportPrefix As String = "Win_Locks"

Public Property Get DefaultObjectTypeName() As String
    DefaultObjectTypeName = "Key"
End Property

Public Property Get FileBlacklist() As Variant
    FileBlacklist = Array("registry")
End Property
Public Sub InitWinLockDefaults()
    ShowKillHint = True
End Sub

