Attribute VB_Name = "Tests"
Option Explicit

' Las pruebas del SDK, contra test/mock_server.py o la URL de FACTUREAR_TEST_BASE_URL.
' Corren igual en VB6, en Access o Excel: agrega los archivos de src, examples y test, y ejecuta Main.
' El resultado sale en la ventana Inmediato y en el archivo de FACTUREAR_TEST_LOG, si esta definida.

Private Const CASES As Long = 28
' Con On Error Resume Next una comprobacion que falla al evaluarse se saltea sin avisar: por eso se cuentan
Private Const EXPECTED_CHECKS As Long = 315
Private Const VECTOR_SIGNATURE As String = "t=1700000000,v1=2f31fa4796029b784fe9935a545ef51042e48ecc01c8635cd97ccb195532bbfa"
Private Const QUEUED_JSON As String = "{""status"":""processing"",""batchId"":""bat_1""}"

Private mCase As String
Private mChecks As Long
Private mFailures As Long

Public Sub Main()
    Dim i As Long
    mChecks = 0
    mFailures = 0
    For i = 1 To CASES
        RunCase i
    Next i
    If mChecks <> EXPECTED_CHECKS Then
        mFailures = mFailures + 1
        Report "FALLA: tenian que correr " & CStr(EXPECTED_CHECKS) & " comprobaciones"
    End If
    Report "RESULTADO: " & CStr(CASES) & " casos, " & CStr(mChecks) & " comprobaciones, " & CStr(mFailures) & " fallas"
    If mFailures > 0 Then Err.Raise vbObjectError + 1, "Tests", CStr(mFailures) & " fallas"
End Sub

Private Sub RunCase(ByVal Index As Long)
    Dim before As Long
    Dim done As Long
    before = mFailures
    done = mChecks
    On Error GoTo Broken
    Select Case Index
        Case 1: CreaYEsperaElCae
        Case 2: LaMismaClaveNoDuplica
        Case 3: ReintentaSinDuplicar
        Case 4: UnCorteAvisaConLaClave
        Case 5: UnRechazoTraeElMotivo
        Case 6: SiElLoteNoTerminaAvisaCual
        Case 7: ErroresDeLaApi
        Case 8: Lotes
        Case 9: ListarPdfXmlMailYAnular
        Case 10: AdministrarWebhooks
        Case 11: VerificarLaFirma
        Case 12: ElErrorConservaLaClave
        Case 13: ClaveDeIdempotenciaInvalida
        Case 14: LaApiKeyNoAparece
        Case 15: RespuestasRaras
        Case 16: UnPostSinClaveNoSeRepite
        Case 17: Un409EnCursoSeReintenta
        Case 18: MotivosDeUnItem
        Case 19: LosNumerosNoDependenDeWindows
        Case 20: ElTextoViajaEnUtf8
        Case 21: LeeJson
        Case 22: RechazaJsonMalFormado
        Case 23: ObjetosYListas
        Case 24: UnErrorNoDejaMediaFactura
        Case 25: EsperasEntreReintentos
        Case 26: UuidVersion4
        Case 27: LosEjemplosAndan
        Case 28: WinHttpSinRedireccionesYConLimite
    End Select
    If mFailures = before Then Report "ok    " & mCase & " (" & CStr(mChecks - done) & ")"
    Exit Sub
Broken:
    mFailures = mFailures + 1
    Report "FALLA " & mCase & ": error " & CStr(Err.Number) & " " & Err.Description
End Sub

' ---------------------------------------------------------------------------
' Contra la API de mentira
' ---------------------------------------------------------------------------

Private Sub CreaYEsperaElCae()
    Dim api As Facturear
    Dim factura As FacturearJson
    Dim cae As FacturearJson
    mCase = "emite y espera el CAE"
    Set api = Client()
    Set factura = api.Invoices.CreateAndWait(FacturearObject("impTotal", 15000, "description", "Clase de guitarra"), , , 10)
    Same factura("status"), "success", "status"
    Check api.LastError Is Nothing, "LastError queda en Nothing"
    Set cae = CaeOf(factura)
    Same cae.ToJson(), "{""cae"":""75123456789012"",""expiresAt"":""20270110""}", "CaeOf"
    Same api.Invoices.GetById(factura("id")).ToJson(), factura.ToJson(), "GetById"
    Same CaeOf(factura)("cae"), "75123456789012", "CaeOf en una linea"
    Check CaeOf(FacturearObject("feCabResp", Null)) Is Nothing, "sin CAE es Nothing"
End Sub

Private Sub LaMismaClaveNoDuplica()
    Dim api As Facturear
    Dim first As FacturearJson
    Dim second As FacturearJson
    Dim key As String
    mCase = "la misma clave no duplica la factura"
    Set api = Client()
    key = FacturearNewUuid()
    Set first = api.Invoices.Create(FacturearObject("impTotal", 100), key)
    Set second = api.Invoices.Create(FacturearObject("impTotal", 100), key)
    Same second("batchId"), first("batchId"), "batchId"
    Same first("replayed"), False, "la primera no es repetida"
    Same second("replayed"), True, "la segunda es repetida"
    Same second("idempotencyKey"), key, "devuelve la clave"
    On Error Resume Next
    Set first = api.Invoices.Create(FacturearObject("impTotal", 200), key)
    Same Err.Number, FacturearApiError, "otro cuerpo con la misma clave"
    Same api.LastError.Status, 422, "status"
    Same api.LastError.Code, "IDEMPOTENCY_KEY_REUSED", "code"
End Sub

Private Sub ReintentaSinDuplicar()
    Dim api As Facturear
    mCase = "reintenta un 503, un 429 y un corte sin duplicar"
    Set api = Client()
    Same api.Invoices.Create(FacturearObject("impTotal", 1, "description", "flaky"))("replayed"), False, "503"
    Same api.Invoices.Create(FacturearObject("impTotal", 1, "description", "rate"))("replayed"), False, "429"
    ' La primera vez se encolo y se corto la conexion: el reintento recibe esa misma respuesta
    Same api.Invoices.Create(FacturearObject("impTotal", 1, "description", "drop"))("replayed"), True, "corte"
End Sub

Private Sub UnCorteAvisaConLaClave()
    Dim api As Facturear
    Dim respuesta As FacturearJson
    mCase = "sin reintentos, un corte avisa con la clave usada"
    Set api = Client()
    api.MaxRetries = 0
    On Error Resume Next
    Set respuesta = api.Invoices.Create(FacturearObject("impTotal", 1, "description", "drop"), "corte-1")
    Same Err.Number, FacturearConnectionError, "Err.Number"
    Same Err.Description, "No hubo respuesta de " & Mid$(BaseUrl(), 8), "Err.Description"
    Check respuesta Is Nothing, "no devuelve nada"
    Same api.LastError.IdempotencyKey, "corte-1", "conserva la clave"
    Same api.LastError.KindName, "ConnectionError", "KindName"
    Check Len(api.LastError.Cause) > 0, "trae la causa"
    Err.Clear
    Set respuesta = api.Invoices.Create(FacturearObject("impTotal", 1, "description", "drop"))
    Same Err.Number, FacturearConnectionError, "con clave generada"
    Same Len(api.LastError.IdempotencyKey), 36, "la clave generada tambien queda"
End Sub

Private Sub UnRechazoTraeElMotivo()
    Dim api As Facturear
    Dim factura As FacturearJson
    mCase = "un rechazo de ARCA trae el motivo"
    Set api = Client()
    On Error Resume Next
    Set factura = api.Invoices.CreateAndWait(FacturearObject("impTotal", 1, "description", "reject"), "pedido-8", , 10)
    Same Err.Number, FacturearInvoiceRejectedError, "Err.Number"
    Same Left$(Err.Description, 5), "10016", "Err.Description"
    Same Left$(api.LastError.Messages(1), 5), "10016", "Messages"
    Same api.LastError.Item("status"), "error", "Item"
    Same Left$(api.LastError.BatchId, 4), "bat_", "BatchId"
    Same api.LastError.IdempotencyKey, "pedido-8", "conserva la clave"
    Check factura Is Nothing, "no devuelve factura"
End Sub

Private Sub SiElLoteNoTerminaAvisaCual()
    Dim api As Facturear
    Dim factura As FacturearJson
    mCase = "si el lote no termina, avisa cual es"
    Set api = Client()
    On Error Resume Next
    Set factura = api.Invoices.CreateAndWait(FacturearObject("impTotal", 1, "description", "stuck"), "pedido-9", 30, 10)
    Same Err.Number, FacturearBatchTimeoutError, "Err.Number"
    Check InStr(Err.Description, "no emitas la factura de nuevo") > 0, "avisa que no hay que emitirla de nuevo"
    Check InStr(Err.Description, "puede salir autorizada") > 0, "avisa que puede salir autorizada"
    Same Left$(api.LastError.BatchId, 4), "bat_", "BatchId"
    Same api.LastError.IdempotencyKey, "pedido-9", "conserva la clave"
    Check factura Is Nothing, "no devuelve factura"
    Err.Clear
    Set factura = api.Batches.Wait(api.LastError.BatchId, 0, 10)
    Same Err.Number, FacturearBatchTimeoutError, "Batches.Wait"
End Sub

Private Sub ErroresDeLaApi()
    Dim api As Facturear
    Dim respuesta As FacturearJson
    mCase = "los errores de la API traen codigo y que hacer"
    Set api = Client()
    On Error Resume Next
    Set respuesta = api.Invoices.Create(FacturearObject("impTotal", 1, "description", "plan"))
    Same Err.Number, FacturearApiError, "Err.Number"
    Same Err.Description, FacturearAccents("Tu plan no incluye la API en producci~on"), "Err.Description"
    Same api.LastError.Status, 403, "Status"
    Same api.LastError.Code, "PLAN_REQUIRED", "Code"
    Same api.LastError.Body("upgradeUrl"), "https://www.facture.ar/app/planes", "Body"
    Check Len(api.LastError.Resolution) > 0, "Resolution"
    Check api.LastError.Details Is Nothing, "sin Details"
    Err.Clear
    Set respuesta = api.Invoices.Create(FacturearObject("impTotal", 0))
    Same api.LastError.Status, 400, "total en cero"
    Same api.LastError.Details.Count, 1, "Details"
    api.ApiKey = "mala"
    Set respuesta = api.Invoices.List()
    Same api.LastError.Status, 401, "clave desconocida"
    Same api.LastError.Code, "unauthorized", "code"
End Sub

Private Sub Lotes()
    Dim api As Facturear
    Dim lote As FacturearJson
    Dim fallada As FacturearJson
    Dim id As String
    Dim i As Long
    mCase = "lotes: crear, agregar, esperar y reintentar"
    Set api = Client()
    id = api.Invoices.CreateBatch(FacturearList(FacturearObject("impTotal", 10), FacturearObject("impTotal", 20, "description", "reject")))("batchId")
    Same api.Batches.Add(id, FacturearList(FacturearObject("impTotal", 30)))("replayed"), False, "Add"
    Set lote = api.Batches.Wait(id, , 10)
    Same lote("status"), "completed_with_errors", "status"
    Same lote("successfulItems"), 2, "successfulItems"
    Same lote("failedItems"), 1, "failedItems"
    For i = 1 To lote("items").Count
        If lote("items")(i)("status") = "error" Then Set fallada = lote("items")(i)
    Next i
    Same Left$(ErrorMessagesOf(fallada)(1), 5), "10016", "ErrorMessagesOf"
    Same api.Batches.RetryItem(id, fallada("id"))("newStatus"), "pending", "RetryItem"
    Same api.Batches.Wait(id, , 10)("status"), "completed", "termina bien"
    Same api.Batches.List(FacturearObject("limit", 1))("batches").Count, 1, "List"
End Sub

Private Sub ListarPdfXmlMailYAnular()
    Dim api As Facturear
    Dim factura As FacturearJson
    Dim pagina As FacturearJson
    Dim pdf() As Byte
    mCase = "listar, PDF, XML, mail y anular"
    Set api = Client()
    Set factura = api.Invoices.CreateAndWait(FacturearObject("impTotal", 500, "clientName", AnaNandu()), , , 10)
    Set pagina = api.Invoices.List(FacturearObject("receptor", ChrW$(209) & "and" & ChrW$(250), "limit", 5, "status", "success", "search", ""))
    Same pagina("invoices")(1)("id"), factura("id"), "List con acentos en la URL"
    Same pagina("invoices")(1)("feCAEReq")("clientName"), AnaNandu(), "el nombre vuelve igual"
    Same pagina("pagination")("limit"), 5, "limit"
    pdf = api.Invoices.Pdf(factura("id"))
    Same ChrW$(pdf(0)) & ChrW$(pdf(1)) & ChrW$(pdf(2)) & ChrW$(pdf(3)) & ChrW$(pdf(4)), "%PDF-", "Pdf"
    Check InStr(api.Invoices.Xml(factura("id")), "FECAESolicitarResponse") > 0, "Xml"
    Same api.Invoices.Email(factura("id"), Array("ana@example.com"))("to").ToJson(), "[""ana@example.com""]", "Email"
    Same api.Invoices.VoidAndWait(factura("id"), , , 10)("invoiceType"), 13, "VoidAndWait"
    On Error Resume Next
    Set pagina = api.Invoices.Void(factura("id"))
    Same api.LastError.Status, 409, "anular dos veces"
    Check Len(api.LastError.Body("creditNoteId")) > 0, "creditNoteId"
End Sub

Private Sub AdministrarWebhooks()
    Dim api As Facturear
    Dim aviso As FacturearJson
    Dim creado As FacturearJson
    Dim todos As FacturearJson
    Dim i As Long
    Dim esta As Boolean
    mCase = "webhooks: administrar"
    Set api = Client()
    Set aviso = FacturearObject("url", "https://example.com/facturear", "events", Array("invoice.completed"))
    On Error Resume Next
    Set creado = api.Webhooks.Create(aviso)
    Same api.LastError.Code, "TEST_KEY_READ_ONLY", "clave de prueba"
    On Error GoTo 0
    api.ApiKey = "prod_sk_mock"
    Set creado = api.Webhooks.Create(aviso)
    Same creado("secret"), "whsec_mock", "secret"
    Same api.Webhooks.Update(creado("id"), FacturearObject("isActive", False))("isActive"), False, "Update"
    Set todos = api.Webhooks.List()
    For i = 1 To todos.Count
        If todos(i)("id") = creado("id") Then esta = True
    Next i
    Check esta, "List"
    Same api.Webhooks.Delete(creado("id")).ToJson(), "{""success"":true}", "Delete"
End Sub

' WinHttp sigue las redirecciones por defecto, con la clave incluida: contra test/extra_server.py
Private Sub WinHttpSinRedireccionesYConLimite()
    Dim api As Facturear
    Dim respuesta As FacturearJson
    Dim started As Long
    mCase = "WinHttp no sigue redirecciones y respeta el tiempo maximo"
    Set api = Client()
    api.BaseUrl = Environ$("FACTUREAR_TEST_REDIRECT_URL")
    If Len(api.BaseUrl) = 0 Then api.BaseUrl = "http://127.0.0.1:8766"
    On Error Resume Next
    Set respuesta = api.Invoices.GetById("redirect")
    Same Err.Number, FacturearApiError, "redireccion"
    Same api.LastError.Code, "http_302", "code"
    Err.Clear
    api.MaxRetries = 0
    api.TimeoutMs = 300
    started = FacturearTicks()
    Set respuesta = api.Invoices.GetById("slow")
    Same Err.Number, FacturearConnectionError, "sin respuesta a tiempo"
    ' WinHttp controla el tiempo cada 4 segundos, y la respuesta tarda 12
    Check FacturearElapsed(started) < 9000, "no espera de mas"
    Err.Clear
    Set respuesta = api.Invoices.GetById("a/b ?" & ChrW$(241))
    Same respuesta("path"), "/api/invoices/a%2Fb%20%3F%C3%B1", "el id va codificado en la URL"
End Sub

' ---------------------------------------------------------------------------
' Sin red
' ---------------------------------------------------------------------------

Private Sub VerificarLaFirma()
    Dim texto As String
    Dim malas As Variant
    Dim i As Long
    mCase = "webhooks: verificar la firma"
    texto = "{""id"":""evt_1"",""event"":""invoice.completed"",""nota"":""" & ChrW$(241) & """}"
    Same VerifyWebhook(texto, VECTOR_SIGNATURE, "whsec_test", , 1700000100)("id"), "evt_1", "cuerpo en texto"
    Same VerifyWebhook(FacturearToUtf8(texto), VECTOR_SIGNATURE, "whsec_test", , 1700000100)("nota"), ChrW$(241), "cuerpo en bytes"
    Same VerifyWebhook(texto, "t=1700000000,v1=00,v1=" & UCase$(Mid$(VECTOR_SIGNATURE, 17)), "whsec_test", , 1700000300)("id"), "evt_1", "varias firmas"
    Same VerifyWebhook(texto, VECTOR_SIGNATURE, "whsec_test", 0)("id"), "evt_1", "sin tolerancia"
    BadSignature texto & " ", VECTOR_SIGNATURE, "whsec_test", 1700000100, "La firma no coincide"
    BadSignature texto, VECTOR_SIGNATURE, "whsec_otro", 1700000100, "La firma no coincide"
    BadSignature texto, VECTOR_SIGNATURE, "", 1700000100, "Falta el secreto de firma (whsec_...)"
    BadSignature texto, VECTOR_SIGNATURE, "whsec_test", 1700000301, "El aviso es demasiado viejo"
    BadSignature texto, VECTOR_SIGNATURE, "whsec_test", 1699999699, "El aviso es demasiado viejo"
    ' La firma se mira antes que la fecha
    BadSignature texto, VECTOR_SIGNATURE, "whsec_otro", 1700009999, "La firma no coincide"
    BadSignature texto, VECTOR_SIGNATURE, "whsec_test", Empty, "El aviso es demasiado viejo"
    malas = Array(Null, "", "t=1700000000", "v1=00", "t=x,v1=zz")
    For i = 0 To UBound(malas)
        BadSignature texto, malas(i), "whsec_test", 1700000100, FacturearAccents("El header Facturear-Signature falta o est~a mal formado")
    Next i
End Sub

Private Sub BadSignature(ByVal Body As String, ByVal Signature As Variant, ByVal Secret As String, ByVal NowSeconds As Variant, ByVal Expected As String)
    Dim aviso As FacturearJson
    On Error Resume Next
    If IsEmpty(NowSeconds) Then
        Set aviso = VerifyWebhook(Body, Signature, Secret)
    Else
        Set aviso = VerifyWebhook(Body, Signature, Secret, , NowSeconds)
    End If
    Same Err.Number, FacturearWebhookSignatureError, "firma mala: " & Expected
    Same Err.Description, Expected, "mensaje"
    Check aviso Is Nothing, "no devuelve el aviso"
End Sub

Private Sub ElErrorConservaLaClave()
    Dim i As Long
    mCase = "si falla el seguimiento, el error conserva la clave con la que se encolo"
    For i = 1 To 6
        LosesTheKey i
    Next i
End Sub

Private Sub LosesTheKey(ByVal Failure As Long)
    Dim fake As FakeTransport
    Dim api As Facturear
    Dim factura As FacturearJson
    Set fake = New FakeTransport
    Set api = Isolated(fake)
    On Error Resume Next
    fake.Reply 200, QUEUED_JSON
    ReplyFailure fake, Failure
    Set factura = api.Invoices.CreateAndWait(FacturearObject("impTotal", 1), "pedido-7", 0)
    Check Err.Number <> 0, "da un error " & CStr(Failure)
    Same api.LastError.IdempotencyKey, "pedido-7", "clave propia " & CStr(Failure)
    Same api.LastError.BatchId, "bat_1", "lote " & CStr(Failure)
    Same api.LastError.Message, Err.Description, "el detalle es el de este error " & CStr(Failure)
    Check factura Is Nothing, "no devuelve factura " & CStr(Failure)

    Set fake = New FakeTransport
    Set api = Isolated(fake)
    Err.Clear
    fake.Reply 200, QUEUED_JSON
    ReplyFailure fake, Failure
    Set factura = api.Invoices.VoidAndWait("inv_1", , 0)
    Check Err.Number <> 0, "anular da un error " & CStr(Failure)
    Same Len(api.LastError.IdempotencyKey), 36, "clave generada " & CStr(Failure)
    Same api.LastError.IdempotencyKey, fake.Request(1)("headers")("Idempotency-Key"), "es la que se mando " & CStr(Failure)
End Sub

Private Sub ReplyFailure(ByVal Fake As FakeTransport, ByVal Failure As Long)
    Select Case Failure
        Case 1
            Fake.Drop
        Case 2
            Fake.Reply 500, ""
        Case 3
            Fake.Reply 200, "<html>"
        Case 4
            Fake.Reply 200, "{""status"":""completed"",""items"":[]}"
        Case 5
            Fake.Reply 200, QUEUED_JSON
        Case 6
            ' El lote termino bien y se corta al pedir la factura
            Fake.Reply 200, "{""status"":""completed"",""items"":[{""status"":""completed"",""responseBody"":{""invoiceId"":""inv_9""}}]}"
            Fake.Drop
    End Select
End Sub

Private Sub ClaveDeIdempotenciaInvalida()
    Dim fake As FakeTransport
    Dim api As Facturear
    Dim respuesta As FacturearJson
    Dim malas As Variant
    Dim i As Long
    mCase = "una clave de idempotencia invalida no llega a mandarse"
    Set fake = New FakeTransport
    Set api = Isolated(fake)
    malas = Array("", ChrW$(241), "a" & vbLf & "b", String$(256, "x"), Null, Empty)
    On Error Resume Next
    For i = 0 To UBound(malas)
        Err.Clear
        Set respuesta = api.Invoices.Create(FacturearObject("impTotal", 1), malas(i))
        Same Err.Number, FacturearGeneralError, "clave mala " & CStr(i)
        Check InStr(Err.Description, "IdempotencyKey") > 0, "lo dice el mensaje " & CStr(i)
    Next i
    Err.Clear
    Set respuesta = api.Invoices.CreateAndWait(FacturearObject("impTotal", 1), "")
    Same Err.Number, FacturearGeneralError, "CreateAndWait"
    Err.Clear
    Set respuesta = api.Invoices.VoidAndWait("inv_1", "")
    Same Err.Number, FacturearGeneralError, "VoidAndWait"
    Err.Clear
    Set respuesta = api.Batches.Add("bat_1", FacturearList(), "")
    Same Err.Number, FacturearGeneralError, "Batches.Add"
    Same fake.CallCount, 0, "no se mando nada"
    On Error GoTo 0
    fake.Reply 200, QUEUED_JSON
    fake.Reply 200, QUEUED_JSON
    Set respuesta = api.Invoices.Create(FacturearObject("impTotal", 1), String$(255, "x"))
    Same fake.Request(1)("headers")("Idempotency-Key"), String$(255, "x"), "255 caracteres entran"
    Set respuesta = api.Invoices.Create(FacturearObject("impTotal", 1), 1234)
    Same fake.Request(2)("headers")("Idempotency-Key"), "1234", "un numero de pedido sirve"
End Sub

Private Sub LaApiKeyNoAparece()
    Dim fake As FakeTransport
    Dim api As Facturear
    Dim respuesta As FacturearJson
    mCase = "la API key no aparece en los errores"
    Set api = New Facturear
    On Error Resume Next
    api.ApiKey = "test_sk_se" & vbLf & "creta"
    Same Err.Number, FacturearGeneralError, "clave con un salto de linea"
    Check InStr(Err.Description & api.LastError.Message & api.LastError.Cause, "creta") = 0, "no la muestra"
    Err.Clear
    api.ApiKey = " "
    Same Left$(Err.Description, 17), "Falta la API key.", "clave vacia"
    Check InStr(Err.Description, "https://www.facture.ar/app/api-keys") > 0, "dice donde crearla"
    Err.Clear
    Set fake = New FakeTransport
    Set api = Isolated(fake)
    fake.Drop
    Set respuesta = api.Webhooks.List()
    Same api.LastError.Cause, "corte con ***", "tapa la clave en la causa"
    On Error GoTo 0
    fake.Reply 200, "[]"
    api.ApiKey = " test_sk_mock" & vbCrLf
    Set respuesta = api.Webhooks.List()
    Same fake.Request(2)("headers")("x-api-key"), "test_sk_mock", "saca los espacios"
    Same fake.Request(2)("headers")("User-Agent"), "facturear-vb6/0.1.0", "User-Agent"
    Same fake.Request(2)("headers").Exists("Content-Type"), False, "sin cuerpo no hay Content-Type"
    Same fake.Request(2)("url"), "https://www.facture.ar/api/webhooks", "URL por defecto"
    ' Sin ApiKey, sale de la variable de entorno
    If Len(Environ$("FACTUREAR_API_KEY")) > 0 Then
        Set api = New Facturear
        fake.Reply 200, "[]"
        Set api.Transport = fake
        Set respuesta = api.Webhooks.List()
        Same fake.Request(3)("headers")("x-api-key"), Environ$("FACTUREAR_API_KEY"), "variable de entorno"
    Else
        Check True, "sin la variable de entorno no se puede probar"
    End If
End Sub

Private Sub RespuestasRaras()
    Dim fake As FakeTransport
    Dim api As Facturear
    Dim respuesta As FacturearJson
    mCase = "respuestas raras: 2xx sin JSON, redirecciones y 5xx sin cuerpo"
    Set fake = New FakeTransport
    Set api = Isolated(fake)
    On Error Resume Next
    fake.Reply 200, "<html>"
    Set respuesta = api.Invoices.Create(FacturearObject("impTotal", 1), "k")
    Same Err.Number, FacturearApiError, "2xx sin JSON"
    Same api.LastError.Code, "http_200", "code"
    Same api.LastError.IdempotencyKey, "k", "conserva la clave"
    Err.Clear
    fake.Reply 200, "[]"
    Set respuesta = api.Invoices.Create(FacturearObject("impTotal", 1), "k")
    Same Err.Number, FacturearApiError, "una lista donde va un objeto"
    Same api.LastError.IdempotencyKey, "k", "conserva la clave"
    Err.Clear
    fake.Reply 200, "{}"
    Set respuesta = api.Webhooks.List()
    Same Err.Number, FacturearApiError, "un objeto donde va una lista"
    Err.Clear
    fake.Reply 200, """texto"""
    Set respuesta = api.Invoices.List()
    Same Err.Number, FacturearApiError, "un texto suelto"
    Err.Clear
    fake.Reply 502, ""
    Set respuesta = api.Invoices.List()
    Same api.LastError.Code, "http_502", "5xx sin cuerpo"
    Same Err.Description, "HTTP 502", "mensaje"
    Same api.LastError.Body("detail"), Empty, "Body se puede leer igual"

    Set fake = New FakeTransport
    Set api = Isolated(fake)
    api.MaxRetries = 3
    Err.Clear
    fake.Reply 302, "", "Location: https://example.com"
    Set respuesta = api.Invoices.List()
    Same Err.Number, FacturearApiError, "redireccion"
    Same api.LastError.Code, "http_302", "code"
    Same fake.CallCount, 1, "no se sigue ni se reintenta"
End Sub

Private Sub UnPostSinClaveNoSeRepite()
    Dim fake As FakeTransport
    Dim api As Facturear
    Dim respuesta As FacturearJson
    Dim bytes As Variant
    mCase = "un POST sin clave no se repite ante un 5xx ni un corte"
    Set fake = New FakeTransport
    Set api = Isolated(fake)
    api.MaxRetries = 3
    On Error Resume Next
    fake.Reply 503, ""
    Set respuesta = api.Invoices.Email("inv_1", "ana@example.com")
    Same api.LastError.Status, 503, "Email"
    fake.Reply 503, ""
    bytes = api.Request("post", "/api/invoices/inv_1/email")
    Same api.LastError.Status, 503, "Request en minusculas"
    fake.Drop
    Set respuesta = api.RequestJson("post", "/api/invoices/inv_1/email")
    Same Err.Number, FacturearConnectionError, "corte"
    fake.Reply 429, ""
    Set respuesta = api.Invoices.List()
    Same api.LastError.Status, 429, "un 429 sin Retry-After"
    Same fake.CallCount, 4, "una vez cada uno"
    Same fake.Request(1)("body"), "{""to"":""ana@example.com""}", "el mensaje sin poner no se manda"
    Same fake.Request(2)("method"), "POST", "metodo"
End Sub

Private Sub Un409EnCursoSeReintenta()
    Dim fake As FakeTransport
    Dim api As Facturear
    mCase = "un 409 en curso se reintenta con la misma clave"
    Set fake = New FakeTransport
    Set api = Isolated(fake)
    api.MaxRetries = 1
    fake.Reply 409, "{""code"":""IDEMPOTENCY_KEY_IN_PROGRESS""}", "Date: hoy" & vbCrLf & "retry-after: 0" & vbCrLf
    fake.Reply 200, QUEUED_JSON
    Same api.Invoices.Create(FacturearObject("impTotal", 1))("batchId"), "bat_1", "batchId"
    Same fake.Request(1)("headers")("Idempotency-Key"), fake.Request(2)("headers")("Idempotency-Key"), "misma clave"
    Same fake.Request(1)("body"), fake.Request(2)("body"), "mismo cuerpo"
End Sub

Private Sub MotivosDeUnItem()
    mCase = "motivos de un item con error"
    Same MessagesIn("{""errorMessages"":[""a"",""b""]}"), "[""a"",""b""]", "lista"
    Same MessagesIn("{""errorMessages"":""a""}"), "[""a""]", "texto"
    Same MessagesIn("{""errorMessages"":[],""error"":""b""}"), "[""b""]", "lista vacia"
    Same MessagesIn("{""errorMessages"":[{""code"":1}]}"), "[""{\""code\"":1}""]", "objeto"
    Same MessagesIn("null"), "[]", "sin respuesta"
End Sub

Private Function MessagesIn(ByVal ResponseBody As String) As String
    MessagesIn = ErrorMessagesOf(FacturearParse("{""responseBody"":" & ResponseBody & "}")).ToJson()
End Function

Private Sub LosNumerosNoDependenDeWindows()
    Dim factura As FacturearJson
    Dim leida As FacturearJson
    mCase = "los numeros no dependen de la configuracion regional"
    ' CI corre con la configuracion regional de Argentina
    If Len(Environ$("FACTUREAR_TEST_COMMA")) > 0 Then
        Same CStr(1.5), "1,5", "Windows esta con coma decimal"
    Else
        Check True, "con la configuracion regional que haya"
    End If
    Set factura = New FacturearJson
    factura("suma") = 0.1 + 0.2
    factura("total") = 1210.5
    factura("moneda") = CCur(1210.5)
    factura("decimal") = CDec(1210.5)
    factura("chico") = 0.05
    factura("negativo") = -0.5
    factura("entero") = 12100
    factura("doble") = 12100#
    factura("docNro") = 20111111112#
    factura("docDecimal") = CDec("20111111112")
    factura("simple") = CSng(0.1)
    factura("si") = True
    factura("no") = False
    Same factura.ToJson(), "{""suma"":0.3,""total"":1210.5,""moneda"":1210.5,""decimal"":1210.5,""chico"":0.05,""negativo"":-0.5,""entero"":12100,""doble"":12100,""docNro"":20111111112,""docDecimal"":20111111112,""simple"":0.1,""si"":true,""no"":false}", "salen con punto"
    Set leida = FacturearParse("{""a"":1210.5,""b"":-0.05,""c"":1.5e3,""d"":20111111112,""e"":12100,""f"":12345678901234567890}")
    Same leida("a"), 1210.5, "decimal"
    Same leida("b"), -0.05, "negativo"
    Same leida("c"), 1500, "exponente"
    Same leida("d"), 20111111112#, "CUIT"
    Same VarType(leida("e")), vbLong, "los enteros son Long"
    Same leida.ToJson(), "{""a"":1210.5,""b"":-0.05,""c"":1500,""d"":20111111112,""e"":12100,""f"":12345678901234567890}", "vuelven igual"
End Sub

Private Sub ElTextoViajaEnUtf8()
    Dim bytes() As Byte
    Dim cara As String
    Dim texto As String
    mCase = "el texto viaja en UTF-8"
    bytes = FacturearToUtf8(AnaNandu())
    Same HexOf(bytes), "416E6120C391616E64C3BA", "Ana Nandu en bytes"
    Same FacturearFromUtf8(bytes), AnaNandu(), "y de vuelta"
    cara = ChrW$(&HD83D&) & ChrW$(&HDE00&)
    texto = ChrW$(8364) & cara
    bytes = FacturearToUtf8(texto)
    Same HexOf(bytes), "E282ACF09F9880", "euro y emoji"
    Same FacturearFromUtf8(bytes), texto, "y de vuelta"
    bytes = FacturearToUtf8(ChrW$(&HD83D&) & "a")
    Same HexOf(bytes), "EFBFBD61", "medio caracter"
    bytes = BytesOf("61FFC0AFE28262")
    Same FacturearFromUtf8(bytes), "a" & ChrW$(&HFFFD&) & ChrW$(&HFFFD&) & ChrW$(&HFFFD&) & "b", "bytes que no son UTF-8"
    bytes = BytesOf("EFBBBF7B7D")
    Same FacturearFromUtf8(bytes), "{}", "sin la marca de orden de bytes"
    Check IsEmpty(FacturearToUtf8("")), "un texto vacio"
    Same FacturearFromUtf8(Empty), "", "sin bytes"
End Sub

Private Sub LeeJson()
    Dim dato As FacturearJson
    mCase = "lee JSON"
    Set dato = FacturearParse(" { ""a"" : [ 1 , { ""b"" : null } , [ ] ] , ""c"" : ""\u00d1and\u00FA \ud83d\ude00 \""\\\/\b\f\n\r\t"" , ""d"" : true , ""e"" : false } ")
    Same dato("a")(1), 1, "elemento de una lista"
    Check IsNull(dato("a")(2)("b")), "null"
    Same dato("a")(3).Count, 0, "lista vacia"
    Same dato("c"), ChrW$(209) & "and" & ChrW$(250) & " " & ChrW$(&HD83D&) & ChrW$(&HDE00&) & " ""\/" & ChrW$(8) & ChrW$(12) & vbLf & vbCr & vbTab, "escapes"
    Same dato("d"), True, "true"
    Same dato("e"), False, "false"
    Check IsEmpty(dato("no esta")), "un campo que no esta"
    Same dato.Text("no esta"), "", "Text de un campo que no esta"
    Same dato("a")(2).Text("b"), "", "Text de null"
    Check dato.Child("c") Is Nothing, "Child de un texto"
    Same FacturearParse("[]").IsList, True, "lista suelta"
    Same FacturearQuote("a""\" & vbCrLf & ChrW$(1) & ChrW$(241)), """a\""\\\u000d\u000a\u0001" & ChrW$(241) & """", "escribe los escapes"
End Sub

Private Sub RechazaJsonMalFormado()
    Dim malos As Variant
    Dim i As Long
    mCase = "rechaza JSON mal formado"
    malos = Array("", " ", "<html>", "{", "}", "[1,]", "[1 2]", "{""a""}", "{""a"":}", "{""a"":1,}", "{a:1}", "[01]", "[1.]", "[.5]", "[+1]", "[1e]", "[-]", _
        "[""a]", "[""\x""]", "[""\u12g4""]", "[""\u12", "[""a" & vbLf & "b""]", "[tru]", "[nulo]", "[1]x", "[1e999]", "'a'", "{""a"":1")
    For i = 0 To UBound(malos)
        Check FacturearParse(malos(i)) Is Nothing, "acepto: " & malos(i)
    Next i
    Check FacturearParse(String$(5000, "[") & String$(5000, "]")) Is Nothing, "demasiados niveles"
    Check Not FacturearParse(String$(50, "[") & String$(50, "]")) Is Nothing, "50 niveles si"
End Sub

Private Sub ObjetosYListas()
    Dim factura As FacturearJson
    Dim lineas As FacturearJson
    Dim indice As Long
    mCase = "objetos y listas"
    Set factura = New FacturearJson
    factura("impTotal") = 1
    factura("IMPTOTAL") = 2
    factura("impTotal") = 3
    factura("cbteFch") = DateSerial(2026, 12, 9)
    factura("nada") = Null
    factura("sinPoner") = Empty
    factura("emailTo") = Array("a@example.com", "b@example.com")
    Set factura("iva") = FacturearList(FacturearObject("id", FacturearIVA21, "baseImp", 10000, "importe", 2100))
    Set lineas = New FacturearJson
    lineas.Add FacturearObject("quantity", 1)
    lineas.Add FacturearObject("quantity", 2)
    Set factura("items") = lineas
    Same factura.ToJson(), "{""impTotal"":3,""IMPTOTAL"":2,""cbteFch"":""20261209"",""nada"":null,""emailTo"":[""a@example.com"",""b@example.com""],""iva"":[{""id"":5,""baseImp"":10000,""importe"":2100}],""items"":[{""quantity"":1},{""quantity"":2}]}", "orden, mayusculas y anidados"
    Same factura.Count, 8, "Count"
    Same Join(factura.Keys, ","), "impTotal,IMPTOTAL,cbteFch,nada,sinPoner,emailTo,iva,items", "Keys"
    Same factura("items")(2)("quantity"), 2, "las listas empiezan en 1"
    Same factura.Exists("iva"), True, "Exists"
    Same factura.Exists("Iva"), False, "distingue mayusculas"
    Same FacturearList().ToJson(), "[]", "lista vacia"
    For indice = 1 To 40
        lineas.Add indice
    Next indice
    Same lineas(42), 40, "crece"
    On Error Resume Next
    indice = lineas(43)
    Same Err.Number, 9, "fuera de la lista"
    Err.Clear
    factura.Add 1
    Same Err.Number, FacturearGeneralError, "Add es para listas"
    Err.Clear
    Set factura = FacturearObject("impar")
    Same Err.Number, FacturearGeneralError, "pares incompletos"
End Sub

' Con On Error Resume Next el programa sigue de largo: tiene que quedarse sin factura, no con media.
Private Sub UnErrorNoDejaMediaFactura()
    Dim fake As FakeTransport
    Dim api As Facturear
    Dim factura As FacturearJson
    Dim falla As FacturearError
    mCase = "un error no deja media factura"
    Set fake = New FakeTransport
    Set api = Isolated(fake)
    fake.Reply 200, QUEUED_JSON
    fake.Reply 200, "{""status"":""completed"",""items"":[{""status"":""completed"",""responseBody"":{""invoiceId"":""inv_9""}}]}"
    fake.Reply 200, "{""id"":""inv_9"""
    On Error Resume Next
    Set factura = api.Invoices.CreateAndWait(FacturearObject("impTotal", 1), "pedido-10")
    Check factura Is Nothing, "queda en Nothing"
    Same api.LastError.Kind, FacturearApiError, "Kind es Err.Number"
    Same Err.Number, FacturearApiError, "Err.Number"
    ' El detalle dura hasta la llamada siguiente, y el que se guardo sigue entero
    Set falla = api.LastError
    Err.Clear
    fake.Reply 200, "[]"
    Set factura = api.Webhooks.List()
    Same Err.Number, 0, "la siguiente sale bien"
    Check api.LastError Is Nothing, "LastError se limpia"
    Same falla.IdempotencyKey, "pedido-10", "el guardado conserva la clave"
End Sub

Private Sub EsperasEntreReintentos()
    Dim fake As FakeTransport
    Dim api As Facturear
    Dim respuesta As FacturearJson
    Dim started As Long
    Dim elapsed As Long
    mCase = "espera entre reintentos"
    Set fake = New FakeTransport
    Set api = Isolated(fake)
    api.MaxRetries = 1
    api.UseDoEvents = True
    fake.Reply 503, ""
    fake.Reply 200, "[]"
    started = FacturearTicks()
    Set respuesta = api.Webhooks.List()
    elapsed = FacturearElapsed(started)
    Check elapsed >= 350 And elapsed < 5000, "medio segundo, con variacion: " & CStr(elapsed)
    fake.Reply 503, "", "Retry-After: 1"
    fake.Reply 200, "[]"
    started = FacturearTicks()
    Set respuesta = api.Webhooks.List()
    elapsed = FacturearElapsed(started)
    Check elapsed >= 950 And elapsed < 6000, "lo que pide Retry-After: " & CStr(elapsed)
    On Error Resume Next
    fake.Drop
    fake.Drop
    Set respuesta = api.Webhooks.List()
    Same Err.Number, FacturearConnectionError, "se rinde"
    ' Si el reintento sale bien, Err.Number queda en 0: quien lo mira podria emitir otra factura
    Err.Clear
    fake.Drop
    fake.Reply 200, "[]"
    Set respuesta = api.Webhooks.List()
    Same Err.Number, 0, "un corte que se resolvio no deja rastro"
    Same respuesta.Count, 0, "y devuelve la respuesta"
    Same fake.CallCount, 8, "un reintento por pedido"
End Sub

Private Sub UuidVersion4()
    Dim id As String
    mCase = "la clave generada es un UUID version 4"
    id = FacturearNewUuid()
    Same Len(id), 36, "largo"
    Same Mid$(id, 9, 1) & Mid$(id, 14, 2) & Mid$(id, 19, 1) & Mid$(id, 24, 1), "--4--", "guiones y version: " & id
    Check InStr("89ab", Mid$(id, 20, 1)) > 0, "variante: " & id
    Same LCase$(id), id, "en minusculas"
    Check FacturearNewUuid() <> id, "cambia cada vez"
End Sub

Private Sub LosEjemplosAndan()
    Dim api As Facturear
    Dim archivo As String
    Dim disco As Object
    Dim aviso() As Byte
    mCase = "los ejemplos andan"
    Set api = Client()
    Check Len(EmitirFactura(api)) > 0, "EmitirFactura"
    Check Len(EmitirFacturaB(api)) > 0, "EmitirFacturaB"
    Check EmitirPedido(api, 7001, 1500) = "Autorizada", "EmitirPedido"
    Check EmitirPedido(api, 7002, 0) = "La API no la acepto: invalid_request", "EmitirPedido con error"
    Check EmitirSinCortar(api, FacturearObject("impTotal", 1500), "pedido-7003"), "EmitirSinCortar"
    Check Not EmitirSinCortar(api, FacturearObject("impTotal", 0), "pedido-7004"), "EmitirSinCortar con error"
    archivo = Environ$("TEMP") & "\facturear-" & FacturearNewUuid() & ".pdf"
    GuardarPdf api, api.Invoices.CreateAndWait(FacturearObject("impTotal", 1), , , 10)("id"), archivo
    Set disco = CreateObject("Scripting.FileSystemObject")
    Same disco.OpenTextFile(archivo).Read(5), "%PDF-", "GuardarPdf"
    aviso = FacturearToUtf8("{}")
    On Error Resume Next
    RecibirAviso aviso, VECTOR_SIGNATURE
    Same Err.Number, FacturearWebhookSignatureError, "RecibirAviso con una firma vieja"
    disco.DeleteFile archivo
End Sub

' ---------------------------------------------------------------------------
' Ayudas
' ---------------------------------------------------------------------------

Private Function BaseUrl() As String
    BaseUrl = Environ$("FACTUREAR_TEST_BASE_URL")
    If Len(BaseUrl) = 0 Then BaseUrl = "http://127.0.0.1:8765"
End Function

Private Function Client() As Facturear
    Dim api As Facturear
    Set api = New Facturear
    api.ApiKey = "test_sk_mock"
    api.BaseUrl = BaseUrl() & "/"
    Set Client = api
End Function

Private Function Isolated(ByVal Fake As FakeTransport) As Facturear
    Dim api As Facturear
    Set api = New Facturear
    api.ApiKey = "test_sk_mock"
    api.MaxRetries = 0
    Set api.Transport = Fake
    Set Isolated = api
End Function

Private Function AnaNandu() As String
    AnaNandu = "Ana " & ChrW$(209) & "and" & ChrW$(250)
End Function

Private Function HexOf(ByRef Bytes() As Byte) As String
    Dim i As Long
    For i = LBound(Bytes) To UBound(Bytes)
        HexOf = HexOf & Right$("0" & Hex$(Bytes(i)), 2)
    Next i
End Function

Private Function BytesOf(ByVal Digits As String) As Byte()
    Dim bytes() As Byte
    Dim i As Long
    ReDim bytes(0 To Len(Digits) \ 2 - 1)
    For i = 0 To UBound(bytes)
        bytes(i) = CByte("&H" & Mid$(Digits, i * 2 + 1, 2))
    Next i
    BytesOf = bytes
End Function

Private Sub Check(ByVal Condition As Boolean, ByVal What As String)
    mChecks = mChecks + 1
    If Condition Then Exit Sub
    mFailures = mFailures + 1
    Report "FALLA " & mCase & ": " & What
End Sub

Private Sub Same(ByVal Actual As Variant, ByVal Expected As Variant, ByVal What As String)
    Dim equal As Boolean
    If IsEmpty(Actual) Or IsEmpty(Expected) Then
        equal = (IsEmpty(Actual) And IsEmpty(Expected))
    ElseIf IsNull(Actual) Or IsNull(Expected) Then
        equal = (IsNull(Actual) And IsNull(Expected))
    ElseIf VarType(Expected) = vbString Then
        If VarType(Actual) = vbString Then equal = (StrComp(Actual, Expected, vbBinaryCompare) = 0)
    ElseIf VarType(Expected) = vbBoolean Then
        If VarType(Actual) = vbBoolean Then equal = (Actual = Expected)
    ElseIf VarType(Actual) <> vbString Then
        equal = (Actual = Expected)
    End If
    Check equal, What & ": esperaba " & FacturearText(Expected) & " y vino " & FacturearText(Actual)
End Sub

Private Sub Report(ByVal Message As String)
    Dim files As Object
    Dim log As Object
    Debug.Print Message
    If Len(Environ$("FACTUREAR_TEST_LOG")) = 0 Then Exit Sub
    Set files = CreateObject("Scripting.FileSystemObject")
    Set log = files.OpenTextFile(Environ$("FACTUREAR_TEST_LOG"), 8, True)
    log.WriteLine Message
    log.Close
End Sub
