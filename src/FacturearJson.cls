VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FacturearJson"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Un objeto o una lista de JSON. Los campos tienen los nombres de la API:
'     factura("impTotal") = 15000
'     Debug.Print factura("voucherNumber")
' Las listas se numeran desde 1, como las Collection:
'     Debug.Print lote("items")(1)("status")

Private Const MAX_DEPTH As Long = 100

Private mIsList As Boolean
Private mCount As Long
Private mKeys() As String
Private mValues() As Variant

' El valor de un campo, o de una posicion si es una lista. Un campo que no esta devuelve Empty.
' Acepta texto, numeros, Boolean, Null, arrays, otros FacturearJson y Date (sale como AAAAMMDD).
' Un campo en Empty no se manda.
Public Property Get Value(ByVal Key As Variant) As Variant
Attribute Value.VB_UserMemId = 0
    Dim i As Long
    i = IndexOf(Key)
    If i < 0 Then
        If mIsList Then Err.Raise 9
        Exit Property
    End If
    If IsObject(mValues(i)) Then
        Set Value = mValues(i)
    Else
        Value = mValues(i)
    End If
End Property

Public Property Let Value(ByVal Key As Variant, ByVal NewValue As Variant)
    Store SlotFor(Key), NewValue
End Property

Public Property Set Value(ByVal Key As Variant, ByVal NewValue As Variant)
    Store SlotFor(Key), NewValue
End Property

' Cuantos campos o elementos tiene.
Public Property Get Count() As Long
    Count = mCount
End Property

Public Property Get IsList() As Boolean
    IsList = mIsList
End Property

' Agrega un elemento a la lista. Un FacturearJson recien creado pasa a ser una lista.
Public Sub Add(ByVal NewValue As Variant)
    If Not mIsList Then
        If mCount > 0 Then Err.Raise FacturearGeneralError, "facturear", "Add es para listas y este FacturearJson ya tiene campos"
        mIsList = True
    End If
    Grow
    mCount = mCount + 1
    Store mCount - 1, NewValue
End Sub

Public Function Exists(ByVal Key As Variant) As Boolean
    Exists = (IndexOf(Key) >= 0)
End Function

' Los nombres de los campos, en orden.
Public Function Keys() As Variant
    Dim names() As Variant
    Dim i As Long
    If mIsList Or mCount = 0 Then
        Keys = Array()
        Exit Function
    End If
    ReDim names(0 To mCount - 1)
    For i = 0 To mCount - 1
        names(i) = mKeys(i)
    Next i
    Keys = names
End Function

' El valor como texto. Un campo que no esta, o que vino en null, es "".
Public Function Text(ByVal Key As Variant) As String
    Dim i As Long
    i = IndexOf(Key)
    If i < 0 Then Exit Function
    Text = FacturearText(mValues(i))
End Function

' El objeto o la lista de ese campo, o Nothing si no hay uno.
Public Function Child(ByVal Key As Variant) As FacturearJson
    Dim i As Long
    i = IndexOf(Key)
    If i < 0 Then Exit Function
    If IsObject(mValues(i)) Then Set Child = mValues(i)
End Function

Public Function ToJson() As String
    Dim parts() As String
    Dim used As Long
    ReDim parts(0 To 31)
    WriteTo parts, used, 1
    ReDim Preserve parts(0 To used - 1)
    ToJson = Join(parts, "")
End Function

Friend Sub MakeList()
    mIsList = True
End Sub

Friend Sub WriteTo(ByRef Parts() As String, ByRef Used As Long, ByVal Depth As Long)
    Dim i As Long
    Dim written As Long
    Dim nested As FacturearJson
    If Depth > MAX_DEPTH Then Err.Raise FacturearGeneralError, "facturear", "El JSON tiene demasiados niveles"
    Append Parts, Used, IIf(mIsList, "[", "{")
    For i = 0 To mCount - 1
        If mIsList Or Not IsUnset(i) Then
            If written > 0 Then Append Parts, Used, ","
            written = written + 1
            If Not mIsList Then Append Parts, Used, FacturearQuote(mKeys(i)) & ":"
            If IsObject(mValues(i)) Then
                Set nested = mValues(i)
                nested.WriteTo Parts, Used, Depth + 1
            Else
                Append Parts, Used, ScalarJson(mValues(i))
            End If
        End If
    Next i
    Append Parts, Used, IIf(mIsList, "]", "}")
End Sub

Private Sub Append(ByRef Parts() As String, ByRef Used As Long, ByVal Piece As String)
    If Used > UBound(Parts) Then ReDim Preserve Parts(0 To Used * 2)
    Parts(Used) = Piece
    Used = Used + 1
End Sub

Private Function ScalarJson(ByVal Dato As Variant) As String
    Select Case VarType(Dato)
        Case vbString
            ScalarJson = FacturearQuote(CStr(Dato))
        Case vbNull, vbEmpty
            ScalarJson = "null"
        Case Else
            ScalarJson = FacturearText(Dato)
    End Select
End Function

Private Function IsUnset(ByVal Index As Long) As Boolean
    If Not IsObject(mValues(Index)) Then IsUnset = IsEmpty(mValues(Index))
End Function

' Donde esta el campo (o el elemento), o -1.
Private Function IndexOf(ByVal Key As Variant) As Long
    Dim i As Long
    Dim wanted As String
    IndexOf = -1
    If mIsList Then
        i = CLng(Key)
        If i >= 1 And i <= mCount Then IndexOf = i - 1
        Exit Function
    End If
    wanted = CStr(Key)
    For i = 0 To mCount - 1
        If StrComp(mKeys(i), wanted, vbBinaryCompare) = 0 Then
            IndexOf = i
            Exit Function
        End If
    Next i
End Function

Private Function SlotFor(ByVal Key As Variant) As Long
    Dim i As Long
    i = IndexOf(Key)
    If i < 0 Then
        If mIsList Then Err.Raise 9
        Grow
        i = mCount
        mKeys(i) = CStr(Key)
        mCount = mCount + 1
    End If
    SlotFor = i
End Function

Private Sub Grow()
    If mCount = 0 Then
        ReDim mKeys(0 To 7)
        ReDim mValues(0 To 7)
    ElseIf mCount > UBound(mValues) Then
        ReDim Preserve mKeys(0 To mCount * 2 - 1)
        ReDim Preserve mValues(0 To mCount * 2 - 1)
    End If
End Sub

Private Sub Store(ByVal Index As Long, ByVal Dato As Variant)
    Dim plain As Variant
    Dim list As FacturearJson
    Dim i As Long
    If IsObject(Dato) Then
        If Dato Is Nothing Then
            mValues(Index) = Null
            Exit Sub
        End If
        If TypeOf Dato Is FacturearJson Then
            Set mValues(Index) = Dato
            Exit Sub
        End If
    End If
    ' De otro objeto, por ejemplo un campo de ADO o DAO, queda su valor
    plain = Dato
    If IsArray(plain) Then
        Set list = New FacturearJson
        list.MakeList
        For i = LBound(plain) To UBound(plain)
            list.Add plain(i)
        Next i
        Set mValues(Index) = list
        Exit Sub
    End If
    Select Case VarType(plain)
        Case vbDate
            mValues(Index) = Format$(plain, "yyyymmdd")
        Case vbError
            Err.Raise 13
        Case Else
            mValues(Index) = plain
    End Select
End Sub
