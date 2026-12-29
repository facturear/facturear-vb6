VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Facturear"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Cliente de la API de facture.ar. La clave define el entorno: test_sk_ prueba, prod_sk_ emite de verdad.
'     Dim api As New Facturear        ' lee la variable de entorno FACTUREAR_API_KEY
'     api.ApiKey = "test_sk_..."      ' o la clave que guarda tu programa

Private Const KEYS_URL As String = "https://www.facture.ar/app/api-keys"
Private Const MAX_WAIT_MS As Long = 60000

' Opciones de WinHttpRequest
Private Const ENABLE_REDIRECTS As Long = 6
Private Const SECURE_PROTOCOLS As Long = 9
Private Const TLS_1_2 As Long = 2048

Private Const ANY_JSON As Long = 0
Private Const OBJECT_JSON As Long = 1
Private Const LIST_JSON As Long = 2

Private mApiKey As String
Private mBaseUrl As String
Private mTimeoutMs As Long
Private mMaxRetries As Long
Private mUseDoEvents As Boolean
Private mTransport As Object
Private mReplayed As Boolean
Private mLastError As FacturearError

Private Sub Class_Initialize()
    mBaseUrl = "https://www.facture.ar"
    mTimeoutMs = 30000
    mMaxRetries = 3
End Sub

' La clave de la API. No se puede leer, para que no termine en un registro.
Public Property Let ApiKey(ByVal NewValue As String)
    mApiKey = CheckedApiKey(NewValue)
End Property

Public Property Get BaseUrl() As String
    BaseUrl = mBaseUrl
End Property

Public Property Let BaseUrl(ByVal NewValue As String)
    Do While Right$(NewValue, 1) = "/"
        NewValue = Left$(NewValue, Len(NewValue) - 1)
    Loop
    mBaseUrl = NewValue
End Property

' Tiempo maximo para conectar, para mandar y para recibir, en milisegundos. Por defecto, 30000.
' Windows lo controla cada 4 segundos, asi que puede esperar hasta 4 de mas.
Public Property Get TimeoutMs() As Long
    TimeoutMs = mTimeoutMs
End Property

Public Property Let TimeoutMs(ByVal NewValue As Long)
    mTimeoutMs = NewValue
End Property

' Reintentos ante cortes, 5xx y 429. Por defecto, 3.
Public Property Get MaxRetries() As Long
    MaxRetries = mMaxRetries
End Property

Public Property Let MaxRetries(ByVal NewValue As Long)
    mMaxRetries = NewValue
End Property

' True para que la ventana siga respondiendo mientras se espera a ARCA (llama a DoEvents).
' Deshabilita antes el boton de facturar: si no, se puede apretar dos veces.
Public Property Get UseDoEvents() As Boolean
    UseDoEvents = mUseDoEvents
End Property

Public Property Let UseDoEvents(ByVal NewValue As Boolean)
    mUseDoEvents = NewValue
End Property

' Reemplaza a WinHttp, para pruebas. Es un objeto con un metodo
'     Send(Method, Url, Headers, Body, TimeoutMs) As Variant
' que devuelve Array(estado, headers en un texto, cuerpo) o da un error si no hubo respuesta.
Public Property Set Transport(ByVal NewValue As Object)
    Set mTransport = NewValue
End Property

' El detalle del ultimo error, o Nothing si la ultima llamada salio bien. Dura hasta la llamada siguiente.
Public Property Get LastError() As FacturearError
    Set LastError = mLastError
End Property

Public Property Get Invoices() As FacturearInvoices
    Dim group As FacturearInvoices
    Set group = New FacturearInvoices
    group.Attach Me
    Set Invoices = group
End Property

Public Property Get Batches() As FacturearBatches
    Dim group As FacturearBatches
    Set group = New FacturearBatches
    group.Attach Me
    Set Batches = group
End Property

Public Property Get Webhooks() As FacturearWebhooks
    Dim group As FacturearWebhooks
    Set group = New FacturearWebhooks
    group.Attach Me
    Set Webhooks = group
End Property

' Un pedido a la API, con reintentos. Sirve para operaciones que el SDK todavia no cubre.
' Devuelve el cuerpo de la respuesta en un array de Byte, o Empty si vino vacia.
Public Function Request(ByVal Method As String, ByVal Path As String, _
        Optional ByVal Query As FacturearJson, Optional ByVal Body As FacturearJson, _
        Optional ByVal IdempotencyKey As Variant, Optional ByVal Accept As String = "application/json") As Variant
    Dim status As Long
    Set mLastError = Nothing
    If IsMissing(IdempotencyKey) Then
        Request = SendWithRetries(Method, Path, Query, Body, "", Accept, status)
    Else
        Request = SendWithRetries(Method, Path, Query, Body, CheckedIdempotencyKey(IdempotencyKey), Accept, status)
    End If
End Function

' Igual que Request, con la respuesta JSON ya leida.
Public Function RequestJson(ByVal Method As String, ByVal Path As String, _
        Optional ByVal Query As FacturearJson, Optional ByVal Body As FacturearJson, _
        Optional ByVal IdempotencyKey As Variant) As FacturearJson
    Set mLastError = Nothing
    If IsMissing(IdempotencyKey) Then
        Set RequestJson = Fetch(Method, Path, Query, Body, "", ANY_JSON)
    Else
        Set RequestJson = Fetch(Method, Path, Query, Body, CheckedIdempotencyKey(IdempotencyKey), ANY_JSON)
    End If
End Function

' ---------------------------------------------------------------------------
' De uso interno, para las otras clases del SDK
' ---------------------------------------------------------------------------

Friend Function FetchObject(ByVal Method As String, ByVal Path As String, ByVal Query As FacturearJson, ByVal Body As FacturearJson) As FacturearJson
    Set mLastError = Nothing
    Set FetchObject = Fetch(Method, Path, Query, Body, "", OBJECT_JSON)
End Function

Friend Function FetchList(ByVal Method As String, ByVal Path As String) As FacturearJson
    Set mLastError = Nothing
    Set FetchList = Fetch(Method, Path, Nothing, Nothing, "", LIST_JSON)
End Function

' Los pedidos que no se pueden repetir llevan siempre una clave: la de quien llama o un UUID nuevo.
Friend Function Queue(ByVal Method As String, ByVal Path As String, ByVal Body As FacturearJson, Optional ByVal IdempotencyKey As Variant) As FacturearJson
    Dim key As String
    Dim result As FacturearJson
    Set mLastError = Nothing
    If IsMissing(IdempotencyKey) Then
        key = FacturearNewUuid()
    Else
        key = CheckedIdempotencyKey(IdempotencyKey)
    End If
    Set result = Fetch(Method, Path, Nothing, Body, key, OBJECT_JSON)
    result("idempotencyKey") = key
    result("replayed") = mReplayed
    Set Queue = result
End Function

Friend Sub Fail(ByVal Problem As FacturearError)
    Set mLastError = Problem
    Err.Raise Problem.Kind, "facturear", Problem.Message
End Sub

' La factura ya esta encolada: el error sale con la clave y el lote, cualquiera sea su origen.
Friend Sub FailQueued(ByVal Number As Long, ByVal Description As String, ByVal Queued As FacturearJson)
    Dim problem As FacturearError
    Set problem = mLastError
    If problem Is Nothing Then
        Set problem = NewError(FacturearGeneralError, Description)
        problem.Cause = "Error " & CStr(Number)
    End If
    problem.IdempotencyKey = Queued.Text("idempotencyKey")
    problem.BatchId = Queued.Text("batchId")
    Fail problem
End Sub

Friend Function NewError(ByVal Kind As FacturearErrorKind, ByVal Message As String) As FacturearError
    Dim problem As FacturearError
    Set problem = New FacturearError
    problem.Kind = Kind
    problem.Message = Message
    Set NewError = problem
End Function

Friend Function Encode(ByVal Source As String) As String
    Dim bytes As Variant
    Dim result As String
    Dim i As Long
    bytes = FacturearToUtf8(Source)
    If IsEmpty(bytes) Then Exit Function
    For i = 0 To UBound(bytes)
        Select Case bytes(i)
            Case 48 To 57, 65 To 90, 97 To 122, 45, 46, 95, 126
                result = result & ChrW$(bytes(i))
            Case Else
                result = result & "%" & Right$("0" & Hex$(bytes(i)), 2)
        End Select
    Next i
    Encode = result
End Function

' ---------------------------------------------------------------------------

Private Function Fetch(ByVal Method As String, ByVal Path As String, ByVal Query As FacturearJson, ByVal Body As FacturearJson, ByVal Key As String, ByVal Expected As Long) As FacturearJson
    Dim status As Long
    Dim data As Variant
    Dim result As FacturearJson
    Dim problem As FacturearError
    data = SendWithRetries(Method, Path, Query, Body, Key, "application/json", status)
    Set result = FacturearParse(FacturearFromUtf8(data))
    If Not result Is Nothing Then
        If Expected = OBJECT_JSON And result.IsList Then Set result = Nothing
    End If
    If Not result Is Nothing Then
        If Expected = LIST_JSON And Not result.IsList Then Set result = Nothing
    End If
    If result Is Nothing Then
        Set problem = NewError(FacturearApiError, "La respuesta no es el JSON esperado")
        problem.Status = status
        problem.Code = "http_" & CStr(status)
        problem.IdempotencyKey = Key
        Fail problem
    End If
    Set Fetch = result
End Function

Private Function SendWithRetries(ByVal Method As String, ByVal Path As String, ByVal Query As FacturearJson, ByVal Body As FacturearJson, ByVal Key As String, ByVal Accept As String, ByRef Status As Long) As Variant
    Dim url As String
    Dim headers As FacturearJson
    Dim payload As Variant
    Dim repeatable As Boolean
    Dim attempt As Long
    Dim last As Boolean
    Dim answered As Boolean
    Dim answerHeaders As String
    Dim data As Variant
    Dim cause As String
    Dim problem As FacturearError
    Dim retryAfter As Double
    Dim retry As Boolean

    If Len(mApiKey) = 0 Then mApiKey = CheckedApiKey(Environ$("FACTUREAR_API_KEY"))
    Method = UCase$(Method)
    url = mBaseUrl & Path & QueryString(Query)
    Set headers = New FacturearJson
    headers("x-api-key") = mApiKey
    headers("Accept") = Accept
    headers("User-Agent") = "facturear-vb6/" & FACTUREAR_VERSION
    If Not Body Is Nothing Then
        headers("Content-Type") = "application/json"
        payload = FacturearToUtf8(Body.ToJson())
    End If
    If Len(Key) > 0 Then headers("Idempotency-Key") = Key
    ' Un POST sin clave podria repetir la operacion: ese no se reintenta ante un corte o un 5xx
    repeatable = (Method <> "POST" Or Len(Key) > 0)

    Do
        last = (attempt >= mMaxRetries)
        answered = SendOnce(Method, url, headers, payload, Status, answerHeaders, data, cause)
        If answered Then
            If Status >= 200 And Status < 300 Then Exit Do
            Set problem = ApiProblem(Status, data, Key)
            retryAfter = RetryAfterMs(answerHeaders)
            retry = (Status = 429 And retryAfter >= 0) Or (Status = 409 And problem.Code = "IDEMPOTENCY_KEY_IN_PROGRESS") Or (Status >= 500 And repeatable)
        Else
            Set problem = NewError(FacturearConnectionError, "No hubo respuesta de " & HostOf(mBaseUrl))
            problem.IdempotencyKey = Key
            problem.Cause = Replace(cause, mApiKey, "***")
            retryAfter = -1
            retry = repeatable
        End If
        If last Or Not retry Then Fail problem
        If retryAfter < 0 Then retryAfter = BackoffMs(attempt)
        FacturearPause CLng(retryAfter), mUseDoEvents
        attempt = attempt + 1
    Loop
    mReplayed = (LCase$(HeaderValue(answerHeaders, "Idempotent-Replayed")) = "true")
    SendWithRetries = data
End Function

' Un intento. Devuelve False si no hubo respuesta: cualquier error de WinHttp es un corte.
Private Function SendOnce(ByVal Method As String, ByVal Url As String, ByVal Headers As FacturearJson, ByVal Payload As Variant, ByRef Status As Long, ByRef AnswerHeaders As String, ByRef Data As Variant, ByRef Cause As String) As Boolean
    Dim http As Object
    Dim names As Variant
    Dim bytes() As Byte
    Dim answer As Variant
    Dim i As Long
    On Error GoTo Dropped
    Data = Empty
    If Not mTransport Is Nothing Then
        answer = mTransport.Send(Method, Url, Headers, Payload, mTimeoutMs)
        Status = answer(0)
        AnswerHeaders = answer(1)
        Data = answer(2)
    Else
        Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
        http.Open Method, Url, False
        http.Option(ENABLE_REDIRECTS) = False
        http.Option(SECURE_PROTOCOLS) = TLS_1_2
        http.SetTimeouts mTimeoutMs, mTimeoutMs, mTimeoutMs, mTimeoutMs
        names = Headers.Keys
        For i = 0 To UBound(names)
            http.SetRequestHeader CStr(names(i)), Headers.Text(names(i))
        Next i
        If IsEmpty(Payload) Then
            http.Send
        Else
            ' En bytes: un String lo volveria a codificar WinHttp
            bytes = Payload
            http.Send bytes
        End If
        Status = http.Status
        AnswerHeaders = http.GetAllResponseHeaders
        Data = http.ResponseBody
    End If
    SendOnce = True
    Exit Function
Dropped:
    Cause = Err.Description
    If Len(Cause) = 0 Then Cause = "Error " & CStr(Err.Number)
End Function

Private Function ApiProblem(ByVal Status As Long, ByVal Data As Variant, ByVal Key As String) As FacturearError
    Dim body As FacturearJson
    Dim problem As FacturearError
    Dim message As String
    Set body = FacturearParse(FacturearFromUtf8(Data))
    If body Is Nothing Then
        Set body = New FacturearJson
    ElseIf body.IsList Then
        Set body = New FacturearJson
    End If
    message = body.Text("detail")
    If Len(message) = 0 Then message = body.Text("message")
    If Len(message) = 0 Then message = body.Text("error")
    If Len(message) = 0 Then message = "HTTP " & CStr(Status)
    Set problem = NewError(FacturearApiError, message)
    problem.Status = Status
    problem.Code = body.Text("code")
    If Len(problem.Code) = 0 Then problem.Code = "http_" & CStr(Status)
    problem.Resolution = body.Text("resolution")
    Set problem.Body = body
    problem.IdempotencyKey = Key
    Set ApiProblem = problem
End Function

Private Function QueryString(ByVal Query As FacturearJson) As String
    Dim names As Variant
    Dim result As String
    Dim i As Long
    If Query Is Nothing Then Exit Function
    names = Query.Keys
    For i = 0 To UBound(names)
        If Len(Query.Text(names(i))) > 0 Then
            If Len(result) > 0 Then result = result & "&"
            result = result & Encode(CStr(names(i))) & "=" & Encode(Query.Text(names(i)))
        End If
    Next i
    If Len(result) > 0 Then QueryString = "?" & result
End Function

' Lo que pide Retry-After, en milisegundos y con tope de un minuto, o -1 si no vino.
Private Function RetryAfterMs(ByVal Headers As String) As Double
    Dim seconds As String
    Dim i As Long
    RetryAfterMs = -1
    seconds = HeaderValue(Headers, "Retry-After")
    If Len(seconds) = 0 Then Exit Function
    For i = 1 To Len(seconds)
        If InStr(1, "0123456789.", Mid$(seconds, i, 1), vbBinaryCompare) = 0 Then Exit Function
    Next i
    RetryAfterMs = Val(seconds) * 1000
    If RetryAfterMs > MAX_WAIT_MS Then RetryAfterMs = MAX_WAIT_MS
End Function

' 0,5 s, 1 s, 2 s... hasta 8 s, con 25% de variacion para que no vuelvan todos juntos.
' El reloj alcanza como azar, y no toca la secuencia de Rnd de tu programa.
Private Function BackoffMs(ByVal Attempt As Long) As Double
    Dim wait As Double
    wait = 8000
    If Attempt < 4 Then wait = 500 * 2 ^ Attempt
    BackoffMs = wait * (0.75 + Abs(FacturearTicks() Mod 1000) / 2000)
End Function

Private Function HeaderValue(ByVal Headers As String, ByVal Wanted As String) As String
    Dim lines() As String
    Dim cut As Long
    Dim i As Long
    lines = Split(Replace(Headers, vbCr, ""), vbLf)
    For i = 0 To UBound(lines)
        cut = InStr(1, lines(i), ":", vbBinaryCompare)
        If cut > 1 Then
            If LCase$(Trim$(Left$(lines(i), cut - 1))) = LCase$(Wanted) Then HeaderValue = Trim$(Mid$(lines(i), cut + 1))
        End If
    Next i
End Function

Private Function HostOf(ByVal Url As String) As String
    Dim cut As Long
    HostOf = Url
    cut = InStr(1, HostOf, "://", vbBinaryCompare)
    If cut > 0 Then HostOf = Mid$(HostOf, cut + 3)
    cut = InStr(1, HostOf, "/", vbBinaryCompare)
    If cut > 0 Then HostOf = Left$(HostOf, cut - 1)
End Function

Private Function CheckedApiKey(ByVal NewValue As String) As String
    Dim first As Long
    Dim last As Long
    first = 1
    last = Len(NewValue)
    Do While first <= last
        If Not IsBlank(Mid$(NewValue, first, 1)) Then Exit Do
        first = first + 1
    Loop
    Do While last >= first
        If Not IsBlank(Mid$(NewValue, last, 1)) Then Exit Do
        last = last - 1
    Loop
    NewValue = Mid$(NewValue, first, last - first + 1)
    If Len(NewValue) = 0 Then Fail NewError(FacturearGeneralError, "Falta la API key. Creala en " & KEYS_URL & " y pasala en ApiKey o en la variable de entorno FACTUREAR_API_KEY")
    If Not IsPrintable(NewValue) Then Fail NewError(FacturearGeneralError, FacturearAccents("La API key tiene caracteres inv~alidos. Copiala de nuevo desde ") & KEYS_URL)
    CheckedApiKey = NewValue
End Function

' Una clave vacia o en Null es un error, nunca "sin clave": con una nueva saldria una segunda factura.
Private Function CheckedIdempotencyKey(ByVal NewValue As Variant) As String
    Dim key As String
    key = FacturearText(NewValue)
    If Len(key) = 0 Or Len(key) > 255 Or Not IsPrintable(key) Then
        Fail NewError(FacturearGeneralError, "IdempotencyKey tiene que tener entre 1 y 255 caracteres ASCII imprimibles")
    End If
    CheckedIdempotencyKey = key
End Function

Private Function IsBlank(ByVal Character As String) As Boolean
    Select Case AscW(Character)
        Case 9 To 13, 32, 160
            IsBlank = True
    End Select
End Function

Private Function IsPrintable(ByVal Source As String) As Boolean
    Dim i As Long
    For i = 1 To Len(Source)
        Select Case AscW(Mid$(Source, i, 1))
            Case 32 To 126
            Case Else
                Exit Function
        End Select
    Next i
    IsPrintable = True
End Function
