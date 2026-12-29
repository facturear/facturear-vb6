VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FacturearBatches"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Los lotes, en api.Batches.

Private mClient As Facturear

Friend Sub Attach(ByVal Client As Facturear)
    Set mClient = Client
End Sub

Public Function GetById(ByVal Id As String) As FacturearJson
    Set GetById = mClient.FetchObject("GET", PathOf(Id), Nothing, Nothing)
End Function

' Params acepta page y limit.
Public Function List(Optional ByVal Params As FacturearJson) As FacturearJson
    Set List = mClient.FetchObject("GET", "/api/invoices/batches", Params, Nothing)
End Function

' Agrega facturas a un lote que todavia no termino.
Public Function Add(ByVal Id As String, ByVal Invoices As FacturearJson, Optional ByVal IdempotencyKey As Variant) As FacturearJson
    Set Add = mClient.Queue("PATCH", PathOf(Id), Invoices, IdempotencyKey)
End Function

' Vuelve a encolar un item en error, con los mismos datos. Hasta 5 veces por item.
Public Function RetryItem(ByVal BatchId As String, ByVal ItemId As String) As FacturearJson
    Set RetryItem = mClient.FetchObject("POST", PathOf(BatchId) & "/items/" & mClient.Encode(ItemId) & "/retry", Nothing, Nothing)
End Function

' Espera a que el lote termine, con o sin errores. WaitMs es cuanto esperar y PollMs cada cuanto consultar.
Public Function Wait(ByVal Id As String, Optional ByVal WaitMs As Long = 60000, Optional ByVal PollMs As Long = 1000) As FacturearJson
    Dim batch As FacturearJson
    Dim problem As FacturearError
    Dim started As Long
    Dim remaining As Long
    started = FacturearTicks()
    Do
        Set batch = GetById(Id)
        Select Case batch.Text("status")
            Case "pending", "processing"
            Case Else
                Set Wait = batch
                Exit Function
        End Select
        remaining = WaitMs - FacturearElapsed(started)
        If remaining <= 0 Then
            Set problem = mClient.NewError(FacturearBatchTimeoutError, "El lote " & Id & FacturearAccents(" no termin~o a tiempo. Seguilo con Batches.Wait y no emitas la factura de nuevo: todav~ia puede salir autorizada."))
            problem.BatchId = Id
            mClient.Fail problem
        End If
        If remaining > PollMs Then remaining = PollMs
        FacturearPause remaining, mClient.UseDoEvents
    Loop
End Function

' De uso interno: la factura de un lote de una sola, ya autorizada.
Friend Function FirstInvoice(ByVal Queued As FacturearJson, ByVal WaitMs As Long, ByVal PollMs As Long) As FacturearJson
    Dim batch As FacturearJson
    Dim item As FacturearJson
    Dim answer As FacturearJson
    Dim invoiceId As String
    Dim number As Long
    Dim description As String
    On Error GoTo Failed
    If Len(Queued.Text("batchId")) = 0 Then mClient.Fail mClient.NewError(FacturearApiError, "La respuesta no trae el lote")
    Set batch = Wait(Queued.Text("batchId"), WaitMs, PollMs)
    If Not batch.Child("items") Is Nothing Then
        If batch.Child("items").Count > 0 Then Set item = batch.Child("items").Child(1)
    End If
    If item Is Nothing Then mClient.Fail mClient.NewError(FacturearApiError, "El lote " & Queued.Text("batchId") & " no tiene facturas")
    Set answer = item.Child("responseBody")
    If Not answer Is Nothing Then invoiceId = answer.Text("invoiceId")
    If item.Text("status") <> "completed" Or Len(invoiceId) = 0 Then mClient.Fail Rejected(item)
    Set FirstInvoice = mClient.Invoices.GetById(invoiceId)
    Exit Function
Failed:
    ' Quien reintente tiene que hacerlo con la misma clave
    number = Err.Number
    description = Err.Description
    Set FirstInvoice = Nothing
    mClient.FailQueued number, description, Queued
End Function

Private Function Rejected(ByVal Item As FacturearJson) As FacturearError
    Dim problem As FacturearError
    Dim messages As FacturearJson
    Dim description As String
    Dim i As Long
    Set messages = ErrorMessagesOf(Item)
    For i = 1 To messages.Count
        If i > 1 Then description = description & "; "
        description = description & messages.Text(i)
    Next i
    If Len(description) = 0 Then description = "La factura fue rechazada"
    Set problem = mClient.NewError(FacturearInvoiceRejectedError, description)
    Set problem.Messages = messages
    Set problem.Item = Item
    Set Rejected = problem
End Function

Private Function PathOf(ByVal Id As String) As String
    PathOf = "/api/invoices/batches/" & mClient.Encode(Id)
End Function
