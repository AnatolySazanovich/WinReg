Attribute VB_Name = "HashSHA256"
' @GITHUB_EXPORT

Option Explicit

Private m_Sha As Object

Private Function GetShaObject() As Object
    If m_Sha Is Nothing Then
        Set m_Sha = CreateObject("System.Security.Cryptography.SHA256Managed")
    End If
    Set GetShaObject = m_Sha
End Function

Public Function Sha256Bytes(ByRef bArr() As Byte) As String
    Dim lb As Long, ub As Long
    On Error GoTo emptyArr
    lb = LBound(bArr)
    ub = UBound(bArr)
    On Error GoTo 0
    If ub < lb Then GoTo emptyArr

    Dim norm() As Byte
    If lb = 0 Then
        norm = bArr
    Else
        Dim n As Long: n = ub - lb + 1
        ReDim norm(0 To n - 1)
        Dim k As Long
        For k = 0 To n - 1
            norm(k) = bArr(lb + k)
        Next k
    End If

    Dim digest() As Byte
    digest = GetShaObject().ComputeHash_2((norm))
    Sha256Bytes = DigestToHex64(digest)
    Exit Function

emptyArr:
    Sha256Bytes = "E3B0C44298FC1C149AFBF4C8996FB924" _
        & "27AE41E4649B934CA495991B7852B855"
End Function

Public Function Sha256Utf8String(ByVal text As String) As String
    If Len(text) = 0 Then
        Sha256Utf8String = "E3B0C44298FC1C149AFBF4C8996FB924" _
            & "27AE41E4649B934CA495991B7852B855"
        Exit Function
    End If

    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    stm.WriteText text
    stm.Position = 0
    stm.Type = 1

    If stm.Size > 3 Then
        stm.Position = 3
        Dim raw() As Byte
        raw = stm.Read
        stm.Close
        Set stm = Nothing
        Sha256Utf8String = Sha256Bytes(raw)
    Else
        stm.Close
        Set stm = Nothing
        Sha256Utf8String = "E3B0C44298FC1C149AFBF4C8996FB924" _
            & "27AE41E4649B934CA495991B7852B855"
    End If
End Function

Public Function Sha256File(ByVal filePath As String) As String
    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1
    stm.Open
    stm.LoadFromFile filePath

    Dim digest() As Byte
    digest = GetShaObject().ComputeHash_2(stm.Read)
    stm.Close
    Set stm = Nothing

    Sha256File = DigestToHex64(digest)
End Function

Private Function DigestToHex64(ByRef d() As Byte) As String
    Const HEX_CHARS As String = "0123456789ABCDEF"
    Dim res As String: res = Space$(64)
    Dim i As Long, b As Long, pos As Long
    pos = 1
    For i = LBound(d) To UBound(d)
        b = CLng(d(i))
        Mid$(res, pos, 1) = Mid$(HEX_CHARS, (b \ 16) + 1, 1)
        Mid$(res, pos + 1, 1) = Mid$(HEX_CHARS, (b And 15) + 1, 1)
        pos = pos + 2
    Next i
    DigestToHex64 = res
End Function

