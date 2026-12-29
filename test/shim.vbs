' What VB6 has and VBScript does not, for the file that to_vbscript.py writes.
' VbsHelper asks extra_server.py for what VBScript cannot do alone: a UUID and an HMAC.

Class VbsMissingValue
End Class

Dim VbsMissing
Set VbsMissing = New VbsMissingValue

Function VbsIsMissing(ByVal value)
    VbsIsMissing = (TypeName(value) = "VbsMissingValue")
End Function

Class VbsCollection
    Private items
    Private used

    Private Sub Class_Initialize()
        ReDim items(0)
        used = 0
    End Sub

    Public Sub Add(ByVal value)
        used = used + 1
        ReDim Preserve items(used)
        If IsObject(value) Then
            Set items(used) = value
        Else
            items(used) = value
        End If
    End Sub

    Public Default Property Get Item(ByVal index)
        If index < 1 Or index > used Then Err.Raise 9
        If IsObject(items(index)) Then
            Set Item = items(index)
        Else
            Item = items(index)
        End If
    End Property

    Public Property Get Count()
        Count = CLng(used)
    End Property

    Public Sub Remove(ByVal index)
        Dim i
        If index < 1 Or index > used Then Err.Raise 9
        For i = index To used - 1
            If IsObject(items(i + 1)) Then
                Set items(i) = items(i + 1)
            Else
                items(i) = items(i + 1)
            End If
        Next
        used = used - 1
    End Sub
End Class

Function IIf(ByVal condition, ByVal yes, ByVal no)
    If condition Then
        IIf = yes
    Else
        IIf = no
    End If
End Function

' Str$ writes like CStr with a decimal point, a space for the sign and no zero before the point
Function VbsStr(ByVal value)
    Dim before, text
    before = SetLocale("en-us")
    text = CStr(value)
    SetLocale before
    If Left(text, 2) = "0." Then text = Mid(text, 2)
    If Left(text, 3) = "-0." Then text = "-" & Mid(text, 3)
    If Left(text, 1) <> "-" Then text = " " & text
    VbsStr = text
End Function

Function VbsVal(ByVal text)
    Dim before, number, reason
    before = SetLocale("en-us")
    On Error Resume Next
    number = CDbl(text)
    reason = Err.Number
    On Error GoTo 0
    SetLocale before
    If reason <> 0 Then Err.Raise reason
    VbsVal = number
End Function

' A real Decimal: VBScript has no CDec, and a field of ADO gives one
Function VbsDec(ByVal value)
    Dim row, before
    Set row = CreateObject("ADODB.Recordset")
    row.Fields.Append "d", 14
    row.Fields("d").Precision = 28
    row.Fields("d").NumericScale = CInt(IIf(VarType(value) = vbString, 0, 4))
    row.Open
    row.AddNew
    before = SetLocale("en-us")
    row("d") = value
    SetLocale before
    VbsDec = row("d").Value
End Function

Function VbsFormat(ByVal value, ByVal pattern)
    If pattern <> "yyyymmdd" Then Err.Raise 5
    VbsFormat = Right("000" & Year(value), 4) & Right("0" & Month(value), 2) & Right("0" & Day(value), 2)
End Function

Function VbsEnviron(ByVal name)
    VbsEnviron = CreateObject("WScript.Shell").Environment("PROCESS")(name)
End Function

Sub VbsMid(ByRef text, ByVal start, ByVal length, ByVal piece)
    text = Left(text, start - 1) & piece & Mid(text, start + length)
End Sub

' Windows gives bytes in an array that VBScript can only read through MidB
Function VbsBytes(ByVal value)
    Dim result, i
    If VarType(value) <> vbArray + vbByte Then
        If Not IsArray(value) Then Err.Raise 13
        VbsBytes = value
        Exit Function
    End If
    If LenB(value) = 0 Then
        VbsBytes = Array()
        Exit Function
    End If
    ReDim result(LenB(value) - 1)
    For i = 0 To UBound(result)
        result(i) = CByte(AscB(MidB(value, i + 1, 1)))
    Next
    VbsBytes = result
End Function

Function VbsHex(ByVal bytes, ByVal size)
    Dim parts, i
    ReDim parts(size - 1)
    For i = 0 To size - 1
        parts(i) = Right("0" & Hex(bytes(i)), 2)
    Next
    VbsHex = Join(parts, "")
End Function

Function VbsRaw(ByVal bytes)
    Dim node
    Set node = CreateObject("MSXML2.DOMDocument.6.0").createElement("b")
    node.dataType = "bin.hex"
    node.text = VbsHex(bytes, UBound(bytes) + 1)
    VbsRaw = node.nodeTypedValue
End Function

' ---------------------------------------------------------------------------
' In place of the Declares, which declares.py tests for real
' ---------------------------------------------------------------------------

Dim VbsHashed

Sub Sleep(ByVal milliseconds)
    WScript.Sleep milliseconds
End Sub

Function GetTickCount()
    GetTickCount = CLng(Int(Timer * 1000) + (CLng(Date) Mod 20) * 86400000)
End Function

Sub GetSystemTime(ByRef t)
    Dim clock, utc
    Set clock = CreateObject("WbemScripting.SWbemDateTime")
    clock.SetVarDate Now, True
    utc = clock.GetVarDate(False)
    t.wYear = Year(utc)
    t.wMonth = Month(utc)
    t.wDay = Day(utc)
    t.wHour = Hour(utc)
    t.wMinute = Minute(utc)
    t.wSecond = Second(utc)
End Sub

Function CoCreateGuid(ByRef id)
    Dim digits, tail(7), i
    digits = Replace(VbsHelper("/uuid", ""), "-", "")
    id.Data1 = CLng("&H" & Mid(digits, 1, 8))
    id.Data2 = CInt("&H" & Mid(digits, 9, 4))
    id.Data3 = CInt("&H" & Mid(digits, 13, 4))
    For i = 0 To 7
        tail(i) = CByte("&H" & Mid(digits, 17 + i * 2, 2))
    Next
    id.Data4 = tail
    CoCreateGuid = 0
End Function

Function VbsPointer(ByVal value)
    VbsPointer = value
End Function

Function BCryptOpenAlgorithmProvider(ByRef algorithm, ByVal name, ByVal provider, ByVal flags)
    algorithm = 1
    BCryptOpenAlgorithmProvider = 0
    If name <> "SHA256" Or flags <> 8 Then BCryptOpenAlgorithmProvider = 1
End Function

Function BCryptCreateHash(ByVal algorithm, ByRef hash, ByVal memory, ByVal memorySize, ByVal secret, ByVal size, ByVal flags)
    hash = 2
    VbsHashed = VbsHex(secret, size) & "."
    BCryptCreateHash = 0
End Function

Function BCryptHashData(ByVal hash, ByVal bytes, ByVal size, ByVal flags)
    VbsHashed = VbsHashed & VbsHex(bytes, size)
    BCryptHashData = 0
End Function

Function BCryptFinishHash(ByVal hash, ByRef digest, ByVal size, ByVal flags)
    Dim digits, i
    digits = VbsHelper("/hmac", VbsHashed)
    For i = 0 To size - 1
        digest(i) = CByte("&H" & Mid(digits, i * 2 + 1, 2))
    Next
    BCryptFinishHash = 0
End Function

Function BCryptDestroyHash(ByVal hash)
    BCryptDestroyHash = 0
End Function

Function BCryptCloseAlgorithmProvider(ByVal algorithm, ByVal flags)
    BCryptCloseAlgorithmProvider = 0
End Function

Function VbsHelper(ByVal path, ByVal body)
    Dim http
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.Open "POST", "http://127.0.0.1:8766" & path, False
    http.Send body
    VbsHelper = http.ResponseText
End Function
