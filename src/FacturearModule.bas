Attribute VB_Name = "FacturearModule"
Option Explicit

' Constantes y funciones sueltas del SDK de facture.ar. El cliente es la clase Facturear.

Public Const FACTUREAR_VERSION As String = "0.1.0"

' Err.Number de los errores del SDK. El detalle queda en api.LastError.
Public Enum FacturearErrorKind
    ' Falta la API key, un dato no se puede mandar o algo inesperado
    FacturearGeneralError = vbObjectError + 4200
    ' La API respondio con un error
    FacturearApiError = vbObjectError + 4201
    ' No hubo respuesta: se corto la conexion o se acabo el tiempo
    FacturearConnectionError = vbObjectError + 4202
    ' ARCA rechazo la factura, o no paso la validacion
    FacturearInvoiceRejectedError = vbObjectError + 4203
    ' El lote no termino en el tiempo pedido: la factura todavia puede salir autorizada
    FacturearBatchTimeoutError = vbObjectError + 4204
    ' El aviso no lo firmo facture.ar, o es viejo
    FacturearWebhookSignatureError = vbObjectError + 4205
End Enum

' Codigos de ARCA para invoiceType.
Public Enum FacturearInvoiceType
    FacturearFacturaA = 1
    FacturearNotaDebitoA = 2
    FacturearNotaCreditoA = 3
    FacturearFacturaB = 6
    FacturearNotaDebitoB = 7
    FacturearNotaCreditoB = 8
    FacturearFacturaC = 11
    FacturearNotaDebitoC = 12
    FacturearNotaCreditoC = 13
    FacturearFacturaE = 19
    FacturearNotaDebitoE = 20
    FacturearNotaCreditoE = 21
End Enum

' Codigos de ARCA para docTipo.
Public Enum FacturearDocType
    FacturearCUIT = 80
    FacturearCUIL = 86
    FacturearDNI = 96
    FacturearConsumidorFinal = 99
End Enum

' Codigos de ARCA para el id de cada alicuota de iva.
Public Enum FacturearIvaRate
    FacturearIVA0 = 3
    FacturearIVA10_5 = 4
    FacturearIVA21 = 5
    FacturearIVA27 = 6
    FacturearIVA5 = 8
    FacturearIVA2_5 = 9
End Enum

Private Type FacturearGuid
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Private Type FacturearSystemTime
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

' VBA7 es Office 2010 en adelante, de 32 o 64 bits. VB6 usa la otra rama.
#If VBA7 Then
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
Private Declare PtrSafe Sub GetSystemTime Lib "kernel32" (ByRef lpSystemTime As FacturearSystemTime)
Private Declare PtrSafe Function CoCreateGuid Lib "ole32" (ByRef pguid As FacturearGuid) As Long
Private Declare PtrSafe Function BCryptOpenAlgorithmProvider Lib "bcrypt" (ByRef phAlgorithm As LongPtr, ByVal pszAlgId As LongPtr, ByVal pszImplementation As LongPtr, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function BCryptCloseAlgorithmProvider Lib "bcrypt" (ByVal hAlgorithm As LongPtr, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function BCryptCreateHash Lib "bcrypt" (ByVal hAlgorithm As LongPtr, ByRef phHash As LongPtr, ByVal pbHashObject As LongPtr, ByVal cbHashObject As Long, ByVal pbSecret As LongPtr, ByVal cbSecret As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function BCryptHashData Lib "bcrypt" (ByVal hHash As LongPtr, ByVal pbInput As LongPtr, ByVal cbInput As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function BCryptFinishHash Lib "bcrypt" (ByVal hHash As LongPtr, ByVal pbOutput As LongPtr, ByVal cbOutput As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function BCryptDestroyHash Lib "bcrypt" (ByVal hHash As LongPtr) As Long
#Else
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Sub GetSystemTime Lib "kernel32" (ByRef lpSystemTime As FacturearSystemTime)
Private Declare Function CoCreateGuid Lib "ole32" (ByRef pguid As FacturearGuid) As Long
Private Declare Function BCryptOpenAlgorithmProvider Lib "bcrypt" (ByRef phAlgorithm As Long, ByVal pszAlgId As Long, ByVal pszImplementation As Long, ByVal dwFlags As Long) As Long
Private Declare Function BCryptCloseAlgorithmProvider Lib "bcrypt" (ByVal hAlgorithm As Long, ByVal dwFlags As Long) As Long
Private Declare Function BCryptCreateHash Lib "bcrypt" (ByVal hAlgorithm As Long, ByRef phHash As Long, ByVal pbHashObject As Long, ByVal cbHashObject As Long, ByVal pbSecret As Long, ByVal cbSecret As Long, ByVal dwFlags As Long) As Long
Private Declare Function BCryptHashData Lib "bcrypt" (ByVal hHash As Long, ByVal pbInput As Long, ByVal cbInput As Long, ByVal dwFlags As Long) As Long
Private Declare Function BCryptFinishHash Lib "bcrypt" (ByVal hHash As Long, ByVal pbOutput As Long, ByVal cbOutput As Long, ByVal dwFlags As Long) As Long
Private Declare Function BCryptDestroyHash Lib "bcrypt" (ByVal hHash As Long) As Long
#End If

Private Const BCRYPT_ALG_HANDLE_HMAC_FLAG As Long = 8
Private Const MAX_DEPTH As Long = 100
Private Const SLEEP_SLICE_MS As Long = 50

' ---------------------------------------------------------------------------
' Para armar pedidos y leer respuestas
' ---------------------------------------------------------------------------

' Un objeto a partir de nombres y valores: FacturearObject("id", 5, "baseImp", 10000)
Public Function FacturearObject(ParamArray Pairs() As Variant) As FacturearJson
    Dim result As FacturearJson
    Dim i As Long
    Set result = New FacturearJson
    If (UBound(Pairs) - LBound(Pairs) + 1) Mod 2 <> 0 Then Err.Raise FacturearGeneralError, "facturear", "FacturearObject recibe pares: nombre, valor, nombre, valor"
    For i = LBound(Pairs) To UBound(Pairs) Step 2
        If IsObject(Pairs(i + 1)) Then
            Set result.Value(Pairs(i)) = Pairs(i + 1)
        Else
            result.Value(Pairs(i)) = Pairs(i + 1)
        End If
    Next i
    Set FacturearObject = result
End Function

' Una lista: FacturearList(factura1, factura2)
Public Function FacturearList(ParamArray Items() As Variant) As FacturearJson
    Dim result As FacturearJson
    Dim i As Long
    Set result = New FacturearJson
    result.MakeList
    For i = LBound(Items) To UBound(Items)
        result.Add Items(i)
    Next i
    Set FacturearList = result
End Function

' El CAE y su vencimiento (AAAAMMDD) en los campos "cae" y "expiresAt", o Nothing si ARCA no la autorizo.
Public Function CaeOf(ByVal Invoice As FacturearJson) As FacturearJson
    Dim node As FacturearJson
    If Invoice Is Nothing Then Exit Function
    Set node = Invoice.Child("feCabResp")
    If node Is Nothing Then Exit Function
    Set node = node.Child("FeDetResp")
    If node Is Nothing Then Exit Function
    Set node = node.Child("FECAEDetResponse")
    If node Is Nothing Then Exit Function
    If node.IsList Then
        If node.Count = 0 Then Exit Function
        Set node = node.Child(1)
        If node Is Nothing Then Exit Function
    End If
    If Len(node.Text("CAE")) = 0 Then Exit Function
    Set CaeOf = FacturearObject("cae", node.Text("CAE"), "expiresAt", node.Text("CAEFchVto"))
End Function

' Por que fallo un item de un lote: una lista de textos.
Public Function ErrorMessagesOf(ByVal Item As FacturearJson) As FacturearJson
    Dim result As FacturearJson
    Dim answer As FacturearJson
    Set result = FacturearList()
    Set ErrorMessagesOf = result
    If Item Is Nothing Then Exit Function
    Set answer = Item.Child("responseBody")
    If answer Is Nothing Then Exit Function
    CollectMessages answer, "errorMessages", result
    If result.Count = 0 Then CollectMessages answer, "error", result
End Function

Private Sub CollectMessages(ByVal Answer As FacturearJson, ByVal Field As String, ByVal Result As FacturearJson)
    Dim several As FacturearJson
    Dim i As Long
    Set several = Answer.Child(Field)
    If several Is Nothing Then
        If Len(Answer.Text(Field)) > 0 Then Result.Add Answer.Text(Field)
    ElseIf several.IsList Then
        For i = 1 To several.Count
            Result.Add several.Text(i)
        Next i
    Else
        Result.Add several.ToJson()
    End If
End Sub

' ---------------------------------------------------------------------------
' Webhooks
' ---------------------------------------------------------------------------

' Verifica el header Facturear-Signature y devuelve el aviso.
' RawBody es el cuerpo tal como llego, en un array de Byte (o en un String, que se pasa a UTF-8).
' ToleranceSeconds es la antiguedad maxima del aviso; 0 la ignora.
' NowSeconds es la hora actual en segundos desde 1970, para pruebas.
Public Function VerifyWebhook(ByVal RawBody As Variant, ByVal Signature As Variant, ByVal Secret As String, _
        Optional ByVal ToleranceSeconds As Long = 300, Optional ByVal NowSeconds As Variant) As FacturearJson
    Dim parts() As String
    Dim received() As String
    Dim receivedCount As Long
    Dim stamp As String
    Dim piece As String
    Dim cut As Long
    Dim i As Long
    Dim expected As String
    Dim matches As Boolean
    Dim current As Double
    Dim payload As FacturearJson

    If Len(Secret) = 0 Then FailWebhook "Falta el secreto de firma (whsec_...)"
    parts = Split(FacturearText(Signature), ",")
    ReDim received(0 To UBound(parts) + 1)
    For i = 0 To UBound(parts)
        piece = Trim$(parts(i))
        cut = InStr(1, piece, "=", vbBinaryCompare)
        If cut > 0 And cut < Len(piece) Then
            Select Case Left$(piece, cut - 1)
                Case "t"
                    If IsDigits(Mid$(piece, cut + 1)) Then stamp = Mid$(piece, cut + 1)
                Case "v1"
                    received(receivedCount) = Mid$(piece, cut + 1)
                    receivedCount = receivedCount + 1
            End Select
        End If
    Next i
    If Len(stamp) = 0 Or receivedCount = 0 Then FailWebhook FacturearAccents("El header Facturear-Signature falta o est~a mal formado")

    expected = HmacSha256(Secret, stamp & ".", RawBody)
    For i = 0 To receivedCount - 1
        If SameHex(received(i), expected) Then matches = True
    Next i
    If Not matches Then FailWebhook "La firma no coincide"

    If ToleranceSeconds > 0 Then
        If IsMissing(NowSeconds) Then current = UnixNow() Else current = CDbl(NowSeconds)
        If Abs(current - Val(stamp)) > ToleranceSeconds Then FailWebhook "El aviso es demasiado viejo"
    End If

    If VarType(RawBody) = vbString Then
        Set payload = FacturearParse(CStr(RawBody))
    Else
        Set payload = FacturearParse(FacturearFromUtf8(RawBody))
    End If
    If payload Is Nothing Then FailWebhook "El aviso no es JSON"
    Set VerifyWebhook = payload
End Function

Private Sub FailWebhook(ByVal Message As String)
    Err.Raise FacturearWebhookSignatureError, "facturear", Message
End Sub

Private Function IsDigits(ByVal Source As String) As Boolean
    IsDigits = (Len(Source) > 0 And SkipDigits(Source, 1) > Len(Source))
End Function

' Compara sin cortar en la primera diferencia, para no dar pistas por el tiempo que tarda.
Private Function SameHex(ByVal Received As String, ByVal Expected As String) As Boolean
    Dim difference As Long
    Dim i As Long
    If Len(Received) <> Len(Expected) Then Exit Function
    Received = LCase$(Received)
    For i = 1 To Len(Expected)
        difference = difference Or (CodeAt(Received, i) Xor CodeAt(Expected, i))
    Next i
    SameHex = (difference = 0)
End Function

' HMAC-SHA256 de Prefix seguido de Body, en hexadecimal.
Private Function HmacSha256(ByVal Secret As String, ByVal Prefix As String, ByVal Body As Variant) As String
    Dim algorithmName As String
    Dim secretBytes() As Byte
    Dim prefixBytes() As Byte
    Dim bodyBytes() As Byte
    Dim bodySize As Long
    Dim digest(0 To 31) As Byte
    Dim failed As Boolean
    Dim result As String
    Dim i As Long
#If VBA7 Then
    Dim algorithm As LongPtr
    Dim hash As LongPtr
#Else
    Dim algorithm As Long
    Dim hash As Long
#End If

    secretBytes = FacturearToUtf8(Secret)
    prefixBytes = FacturearToUtf8(Prefix)
    If VarType(Body) = vbString Then Body = FacturearToUtf8(CStr(Body))
    If Not IsEmpty(Body) Then
        bodyBytes = Body
        bodySize = UBound(bodyBytes) - LBound(bodyBytes) + 1
    End If

    algorithmName = "SHA256"
    If BCryptOpenAlgorithmProvider(algorithm, StrPtr(algorithmName), 0, BCRYPT_ALG_HANDLE_HMAC_FLAG) <> 0 Then
        Err.Raise FacturearGeneralError, "facturear", "Windows no pudo calcular la firma"
    End If
    failed = (BCryptCreateHash(algorithm, hash, 0, 0, VarPtr(secretBytes(0)), UBound(secretBytes) + 1, 0) <> 0)
    If Not failed Then
        failed = (BCryptHashData(hash, VarPtr(prefixBytes(0)), UBound(prefixBytes) + 1, 0) <> 0)
        If Not failed And bodySize > 0 Then failed = (BCryptHashData(hash, VarPtr(bodyBytes(LBound(bodyBytes))), bodySize, 0) <> 0)
        If Not failed Then failed = (BCryptFinishHash(hash, VarPtr(digest(0)), 32, 0) <> 0)
        BCryptDestroyHash hash
    End If
    BCryptCloseAlgorithmProvider algorithm, 0
    If failed Then Err.Raise FacturearGeneralError, "facturear", "Windows no pudo calcular la firma"

    For i = 0 To 31
        result = result & Right$("0" & Hex$(digest(i)), 2)
    Next i
    HmacSha256 = LCase$(result)
End Function

' Segundos desde 1970, en UTC.
Private Function UnixNow() As Double
    Dim t As FacturearSystemTime
    GetSystemTime t
    UnixNow = (DateSerial(t.wYear, t.wMonth, t.wDay) - DateSerial(1970, 1, 1)) * 86400# + t.wHour * 3600# + t.wMinute * 60# + t.wSecond
End Function

' ---------------------------------------------------------------------------
' JSON
' ---------------------------------------------------------------------------

' Lee un texto JSON. Devuelve Nothing si no es un objeto o una lista bien formados.
Public Function FacturearParse(ByVal Source As String) As FacturearJson
    Dim position As Long
    Dim found As Variant
    position = 1
    If Not ReadValue(Source, position, 1, found) Then Exit Function
    SkipSpaces Source, position
    If position <= Len(Source) Then Exit Function
    If IsObject(found) Then Set FacturearParse = found
End Function

Private Function ReadValue(ByRef Source As String, ByRef Position As Long, ByVal Depth As Long, ByRef Found As Variant) As Boolean
    Dim piece As String
    SkipSpaces Source, Position
    Select Case Mid$(Source, Position, 1)
        Case "{", "["
            ReadValue = ReadContainer(Source, Position, Depth, Found)
        Case """"
            ReadValue = ReadString(Source, Position, piece)
            Found = piece
        Case "t"
            ReadValue = ReadWord(Source, Position, "true")
            Found = True
        Case "f"
            ReadValue = ReadWord(Source, Position, "false")
            Found = False
        Case "n"
            ReadValue = ReadWord(Source, Position, "null")
            Found = Null
        Case Else
            ReadValue = ReadNumber(Source, Position, Found)
    End Select
End Function

Private Function ReadContainer(ByRef Source As String, ByRef Position As Long, ByVal Depth As Long, ByRef Found As Variant) As Boolean
    Dim result As FacturearJson
    Dim closing As String
    Dim field As String
    Dim element As Variant
    If Depth > MAX_DEPTH Then Exit Function
    Set result = New FacturearJson
    closing = "}"
    If Mid$(Source, Position, 1) = "[" Then
        closing = "]"
        result.MakeList
    End If
    Position = Position + 1
    SkipSpaces Source, Position
    If Mid$(Source, Position, 1) = closing Then
        Position = Position + 1
        Set Found = result
        ReadContainer = True
        Exit Function
    End If
    Do
        If Not result.IsList Then
            SkipSpaces Source, Position
            If Not ReadString(Source, Position, field) Then Exit Function
            SkipSpaces Source, Position
            If Mid$(Source, Position, 1) <> ":" Then Exit Function
            Position = Position + 1
        End If
        If Not ReadValue(Source, Position, Depth + 1, element) Then Exit Function
        If result.IsList Then
            result.Add element
        ElseIf IsObject(element) Then
            Set result.Value(field) = element
        Else
            result.Value(field) = element
        End If
        SkipSpaces Source, Position
        Select Case Mid$(Source, Position, 1)
            Case ","
                Position = Position + 1
            Case closing
                Position = Position + 1
                Exit Do
            Case Else
                Exit Function
        End Select
    Loop
    Set Found = result
    ReadContainer = True
End Function

Private Function ReadString(ByRef Source As String, ByRef Position As Long, ByRef Found As String) As Boolean
    Dim result As String
    Dim first As Long
    Dim i As Long
    If Mid$(Source, Position, 1) <> """" Then Exit Function
    first = Position + 1
    i = first
    Do While i <= Len(Source)
        Select Case CodeAt(Source, i)
            Case 34
                Found = result & Mid$(Source, first, i - first)
                Position = i + 1
                ReadString = True
                Exit Function
            Case 92
                result = result & Mid$(Source, first, i - first)
                If Not ReadEscape(Source, i, result) Then Exit Function
                first = i
            Case Is < 32
                Exit Function
            Case Else
                i = i + 1
        End Select
    Loop
End Function

Private Function ReadEscape(ByRef Source As String, ByRef Position As Long, ByRef Result As String) As Boolean
    Dim digit As Long
    Dim code As Long
    Dim i As Long
    Select Case Mid$(Source, Position + 1, 1)
        Case """", "\", "/"
            Result = Result & Mid$(Source, Position + 1, 1)
        Case "b"
            Result = Result & ChrW$(8)
        Case "f"
            Result = Result & ChrW$(12)
        Case "n"
            Result = Result & ChrW$(10)
        Case "r"
            Result = Result & ChrW$(13)
        Case "t"
            Result = Result & ChrW$(9)
        Case "u"
            If Position + 5 > Len(Source) Then Exit Function
            For i = 2 To 5
                digit = InStr(1, "0123456789abcdef", LCase$(Mid$(Source, Position + i, 1)), vbBinaryCompare)
                If digit = 0 Then Exit Function
                code = code * 16 + digit - 1
            Next i
            Result = Result & ChrW$(code)
            Position = Position + 4
        Case Else
            Exit Function
    End Select
    Position = Position + 2
    ReadEscape = True
End Function

Private Function ReadWord(ByRef Source As String, ByRef Position As Long, ByVal Word As String) As Boolean
    If Mid$(Source, Position, Len(Word)) <> Word Then Exit Function
    Position = Position + Len(Word)
    ReadWord = True
End Function

' Los enteros que entran quedan en Long; los mas largos, como un CUIT, en Double; los de mas de 15 cifras, en Decimal.
Private Function ReadNumber(ByRef Source As String, ByRef Position As Long, ByRef Found As Variant) As Boolean
    Dim first As Long
    Dim i As Long
    Dim whole As Long
    Dim isReal As Boolean
    Dim literal As String
    i = Position
    If Mid$(Source, i, 1) = "-" Then i = i + 1
    first = i
    i = SkipDigits(Source, i)
    whole = i - first
    If whole = 0 Then Exit Function
    If whole > 1 And Mid$(Source, first, 1) = "0" Then Exit Function
    If Mid$(Source, i, 1) = "." Then
        isReal = True
        first = i + 1
        i = SkipDigits(Source, first)
        If i = first Then Exit Function
    End If
    If Mid$(Source, i, 1) = "e" Or Mid$(Source, i, 1) = "E" Then
        isReal = True
        i = i + 1
        If Mid$(Source, i, 1) = "+" Or Mid$(Source, i, 1) = "-" Then i = i + 1
        first = i
        i = SkipDigits(Source, first)
        If i = first Then Exit Function
    End If
    literal = Mid$(Source, Position, i - Position)
    On Error GoTo OutOfRange
    If Not isReal And whole < 10 Then
        Found = CLng(literal)
    ElseIf Not isReal And whole > 15 And whole < 29 Then
        Found = CDec(literal)
    Else
        ' Val no depende de la configuracion regional: el decimal es siempre el punto
        Found = Val(literal)
    End If
    Position = i
    ReadNumber = True
OutOfRange:
End Function

Private Function SkipDigits(ByRef Source As String, ByVal Position As Long) As Long
    Do While Position <= Len(Source)
        Select Case CodeAt(Source, Position)
            Case 48 To 57
                Position = Position + 1
            Case Else
                Exit Do
        End Select
    Loop
    SkipDigits = Position
End Function

Private Sub SkipSpaces(ByRef Source As String, ByRef Position As Long)
    Do While Position <= Len(Source)
        Select Case CodeAt(Source, Position)
            Case 32, 9, 10, 13
                Position = Position + 1
            Case Else
                Exit Do
        End Select
    Loop
End Sub

' El texto entre comillas, con lo que JSON pide escapar.
Public Function FacturearQuote(ByVal Source As String) As String
    Dim result As String
    Dim piece As String
    Dim first As Long
    Dim code As Long
    Dim i As Long
    first = 1
    For i = 1 To Len(Source)
        code = CodeAt(Source, i)
        If code < 32 Or code = 34 Or code = 92 Then
            If code < 32 Then
                piece = "\u" & Right$("000" & LCase$(Hex$(code)), 4)
            Else
                piece = "\" & ChrW$(code)
            End If
            result = result & Mid$(Source, first, i - first) & piece
            first = i + 1
        End If
    Next i
    FacturearQuote = """" & result & Mid$(Source, first) & """"
End Function

' Un valor como texto, igual en cualquier configuracion regional: 1210.5, true, 20261231.
Public Function FacturearText(ByVal Dato As Variant) As String
    Dim nested As FacturearJson
    Dim result As String
    If IsObject(Dato) Then
        If Dato Is Nothing Then Exit Function
        If TypeOf Dato Is FacturearJson Then
            Set nested = Dato
            FacturearText = nested.ToJson()
            Exit Function
        End If
    End If
    Select Case VarType(Dato)
        Case vbEmpty, vbNull
            Exit Function
        Case vbString
            result = Dato
        Case vbBoolean
            If Dato Then result = "true" Else result = "false"
        Case vbDate
            result = Format$(Dato, "yyyymmdd")
        Case Else
            ' Str$ usa siempre el punto y redondea a 15 cifras: 0.1 + 0.2 sale 0.3
            result = Trim$(Str$(Dato))
            If Left$(result, 1) = "." Then result = "0" & result
            If Left$(result, 2) = "-." Then result = "-0" & Mid$(result, 2)
            If InStr(1, result, "#", vbBinaryCompare) > 0 Then Err.Raise 6
    End Select
    FacturearText = result
End Function

' ---------------------------------------------------------------------------
' UTF-8
' ---------------------------------------------------------------------------

' El texto en un array de Byte, o Empty si no hay texto.
Public Function FacturearToUtf8(ByVal Source As String) As Variant
    Dim bytes() As Byte
    Dim used As Long
    Dim code As Long
    Dim nextCode As Long
    Dim i As Long
    If Len(Source) = 0 Then Exit Function
    ReDim bytes(0 To Len(Source) * 3 - 1)
    i = 1
    Do While i <= Len(Source)
        code = CodeAt(Source, i)
        If code >= &HD800& And code <= &HDFFF& Then
            ' Dos unidades de UTF-16 forman un solo caracter; una suelta no es ninguno
            nextCode = 0
            If code < &HDC00& And i < Len(Source) Then nextCode = CodeAt(Source, i + 1)
            If nextCode >= &HDC00& And nextCode <= &HDFFF& Then
                code = &H10000 + (code - &HD800&) * &H400& + (nextCode - &HDC00&)
                i = i + 1
            Else
                code = &HFFFD&
            End If
        End If
        If code < &H80& Then
            bytes(used) = code
            used = used + 1
        ElseIf code < &H800& Then
            bytes(used) = &HC0& Or (code \ &H40&)
            bytes(used + 1) = &H80& Or (code And &H3F&)
            used = used + 2
        ElseIf code < &H10000 Then
            bytes(used) = &HE0& Or (code \ &H1000&)
            bytes(used + 1) = &H80& Or ((code \ &H40&) And &H3F&)
            bytes(used + 2) = &H80& Or (code And &H3F&)
            used = used + 3
        Else
            bytes(used) = &HF0& Or (code \ &H40000)
            bytes(used + 1) = &H80& Or ((code \ &H1000&) And &H3F&)
            bytes(used + 2) = &H80& Or ((code \ &H40&) And &H3F&)
            bytes(used + 3) = &H80& Or (code And &H3F&)
            used = used + 4
        End If
        i = i + 1
    Loop
    ReDim Preserve bytes(0 To used - 1)
    FacturearToUtf8 = bytes
End Function

' El texto de un array de Byte en UTF-8. Lo que no es UTF-8 valido sale como U+FFFD.
Public Function FacturearFromUtf8(ByVal Source As Variant) As String
    Dim bytes() As Byte
    Dim result As String
    Dim used As Long
    Dim last As Long
    Dim code As Long
    Dim smallest As Long
    Dim extra As Long
    Dim i As Long
    If Not IsArray(Source) Then Exit Function
    bytes = Source
    last = UBound(bytes)
    i = LBound(bytes)
    If last < i Then Exit Function
    result = String$(last - i + 1, " ")
    Do While i <= last
        code = bytes(i)
        smallest = 0
        extra = 0
        If code >= &HF0& Then
            extra = 3
            smallest = &H10000
            code = code And &H7&
            If bytes(i) > &HF4 Then extra = -1
        ElseIf code >= &HE0& Then
            extra = 2
            smallest = &H800&
            code = code And &HF&
        ElseIf code >= &HC0& Then
            extra = 1
            smallest = &H80&
            code = code And &H1F&
        ElseIf code >= &H80& Then
            extra = -1
        End If
        i = i + 1
        Do While extra > 0
            If i > last Then Exit Do
            If (bytes(i) And &HC0) <> &H80 Then Exit Do
            code = code * &H40& + (bytes(i) And &H3F)
            extra = extra - 1
            i = i + 1
        Loop
        If extra <> 0 Or code < smallest Or code > &H10FFFF Or (code >= &HD800& And code <= &HDFFF&) Then code = &HFFFD&
        used = used + 1
        If code >= &H10000 Then
            code = code - &H10000
            Mid$(result, used, 1) = ChrW$(&HD800& + code \ &H400&)
            used = used + 1
            code = &HDC00& + (code And &H3FF&)
        End If
        Mid$(result, used, 1) = ChrW$(code)
    Loop
    If CodeAt(result, 1) = &HFEFF& Then
        FacturearFromUtf8 = Mid$(result, 2, used - 1)
    Else
        FacturearFromUtf8 = Left$(result, used)
    End If
End Function

' AscW devuelve un Integer con signo; esto, de 0 a 65535.
Private Function CodeAt(ByRef Source As String, ByVal Position As Long) As Long
    CodeAt = AscW(Mid$(Source, Position, 1)) And &HFFFF&
End Function

' Los fuentes son ASCII, para que se lean igual en cualquier editor: ~a es una a con acento.
Public Function FacturearAccents(ByVal Source As String) As String
    Source = Replace(Source, "~a", ChrW$(225))
    Source = Replace(Source, "~e", ChrW$(233))
    Source = Replace(Source, "~i", ChrW$(237))
    Source = Replace(Source, "~o", ChrW$(243))
    FacturearAccents = Replace(Source, "~u", ChrW$(250))
End Function

' ---------------------------------------------------------------------------
' Windows
' ---------------------------------------------------------------------------

' Un UUID version 4 nuevo.
Public Function FacturearNewUuid() As String
    Dim id As FacturearGuid
    Dim result As String
    Dim i As Long
    If CoCreateGuid(id) <> 0 Then Err.Raise FacturearGeneralError, "facturear", "Windows no pudo generar un UUID"
    result = Right$("0000000" & Hex$(id.Data1), 8) & "-" & Right$("000" & Hex$(id.Data2), 4) & "-" & Right$("000" & Hex$(id.Data3), 4) & "-"
    For i = 0 To 7
        If i = 2 Then result = result & "-"
        result = result & Right$("0" & Hex$(id.Data4(i)), 2)
    Next i
    FacturearNewUuid = LCase$(result)
End Function

Public Function FacturearTicks() As Long
    FacturearTicks = GetTickCount()
End Function

' Milisegundos desde Started. El contador de Windows da la vuelta cada 49 dias.
Public Function FacturearElapsed(ByVal Started As Long) As Long
    Dim difference As Double
    difference = CDbl(GetTickCount()) - CDbl(Started)
    If difference < 0 Then difference = difference + 4294967296#
    If difference > 2147483647# Then difference = 2147483647#
    FacturearElapsed = CLng(difference)
End Function

' Espera de a tramos cortos. Con KeepAlive la ventana sigue respondiendo (DoEvents).
Public Sub FacturearPause(ByVal Milliseconds As Long, ByVal KeepAlive As Boolean)
    Dim started As Long
    Dim remaining As Long
    started = GetTickCount()
    Do
        remaining = Milliseconds - FacturearElapsed(started)
        If remaining <= 0 Then Exit Do
        If remaining > SLEEP_SLICE_MS Then remaining = SLEEP_SLICE_MS
        Sleep remaining
        If KeepAlive Then DoEvents
    Loop
End Sub
