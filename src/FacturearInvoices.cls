VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FacturearInvoices"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Las facturas, en api.Invoices.

Private mClient As Facturear

Friend Sub Attach(ByVal Client As Facturear)
    Set mClient = Client
End Sub

' Encola una factura. Responde enseguida, antes que ARCA: el resultado llega al lote o por webhook.
' La respuesta trae batchId, idempotencyKey y replayed (True si es la respuesta guardada de un pedido anterior).
' IdempotencyKey es una clave por factura: si no la mandas, el SDK genera un UUID.
Public Function Create(ByVal Invoice As FacturearJson, Optional ByVal IdempotencyKey As Variant) As FacturearJson
    Set Create = mClient.Queue("POST", "/api/invoices", Invoice, IdempotencyKey)
End Function

' Encola de 1 a 500 facturas en un lote: FacturearList(factura1, factura2). La clave vale para el lote entero.
Public Function CreateBatch(ByVal Invoices As FacturearJson, Optional ByVal IdempotencyKey As Variant) As FacturearJson
    Set CreateBatch = mClient.Queue("POST", "/api/invoices", Invoices, IdempotencyKey)
End Function

' Emite una factura y espera a ARCA. Devuelve la factura autorizada, o da el error
' FacturearInvoiceRejectedError si la rechazo y FacturearBatchTimeoutError si tarda mas de WaitMs.
Public Function CreateAndWait(ByVal Invoice As FacturearJson, Optional ByVal IdempotencyKey As Variant, Optional ByVal WaitMs As Long = 60000, Optional ByVal PollMs As Long = 1000) As FacturearJson
    Set CreateAndWait = mClient.Batches.FirstInvoice(Create(Invoice, IdempotencyKey), WaitMs, PollMs)
End Function

' Params acepta page, limit (de 1 a 100), status, cuit, cuitId, comprobante, tipo, receptor y search.
' La respuesta trae la lista "invoices" y el objeto "pagination".
Public Function List(Optional ByVal Params As FacturearJson) As FacturearJson
    Set List = mClient.FetchObject("GET", "/api/invoices", Params, Nothing)
End Function

Public Function GetById(ByVal Id As String) As FacturearJson
    Set GetById = mClient.FetchObject("GET", PathOf(Id, ""), Nothing, Nothing)
End Function

' El PDF del comprobante, en un array de Byte.
Public Function Pdf(ByVal Id As String) As Byte()
    Dim data As Variant
    Dim bytes() As Byte
    data = mClient.Request("GET", PathOf(Id, "/pdf"), FacturearObject("download", True), , , "application/pdf")
    If IsArray(data) Then bytes = data
    Pdf = bytes
End Function

' La respuesta de ARCA en XML.
Public Function Xml(ByVal Id As String) As String
    Xml = FacturearFromUtf8(mClient.Request("GET", PathOf(Id, "/xml"), , , , "application/xml"))
End Function

' Manda el PDF por mail, a entre 1 y 5 direcciones: un texto o un Array de textos.
Public Function Email(ByVal Id As String, ByVal Recipients As Variant, Optional ByVal Message As String) As FacturearJson
    Dim body As FacturearJson
    Set body = FacturearObject("to", Recipients)
    If Len(Message) > 0 Then body("message") = Message
    Set Email = mClient.FetchObject("POST", PathOf(Id, "/email"), Nothing, body)
End Function

' Anula la factura entera con una nota de credito. En produccion no se puede deshacer.
Public Function Void(ByVal Id As String, Optional ByVal IdempotencyKey As Variant) As FacturearJson
    Set Void = mClient.Queue("POST", PathOf(Id, "/credit-note"), Nothing, IdempotencyKey)
End Function

' Anula la factura y espera la nota de credito autorizada.
Public Function VoidAndWait(ByVal Id As String, Optional ByVal IdempotencyKey As Variant, Optional ByVal WaitMs As Long = 60000, Optional ByVal PollMs As Long = 1000) As FacturearJson
    Set VoidAndWait = mClient.Batches.FirstInvoice(Void(Id, IdempotencyKey), WaitMs, PollMs)
End Function

Private Function PathOf(ByVal Id As String, ByVal Action As String) As String
    PathOf = "/api/invoices/" & mClient.Encode(Id) & Action
End Function
