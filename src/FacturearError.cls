VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FacturearError"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' El detalle del ultimo error, en api.LastError.

' Lo mismo que Err.Number: FacturearApiError, FacturearConnectionError, etc.
Public Kind As FacturearErrorKind
Public Message As String

' La clave del pedido, si llevaba una. Reintenta con la misma: con otra saldria una segunda factura.
Public IdempotencyKey As String

' El lote en el que quedo la factura, si llego a encolarse.
Public BatchId As String

' FacturearApiError: el estado HTTP, el codigo (estable, usalo para decidir) y que conviene hacer.
Public Status As Long
Public Code As String
Public Resolution As String

' La respuesta completa de la API. Si no era JSON, un FacturearJson sin campos.
Public Body As FacturearJson

' FacturearInvoiceRejectedError: los motivos, y el item del lote.
Public Messages As FacturearJson
Public Item As FacturearJson

' Lo que dijo Windows cuando no hubo respuesta.
Public Cause As String

Private Sub Class_Initialize()
    Set Body = New FacturearJson
    Set Messages = FacturearList()
End Sub

' Errores de validacion, o Nothing si no los hay.
Public Property Get Details() As FacturearJson
    Set Details = Body.Child("details")
End Property

' El nombre del error, para un registro.
Public Property Get KindName() As String
    Select Case Kind
        Case FacturearApiError
            KindName = "ApiError"
        Case FacturearConnectionError
            KindName = "ConnectionError"
        Case FacturearInvoiceRejectedError
            KindName = "InvoiceRejectedError"
        Case FacturearBatchTimeoutError
            KindName = "BatchTimeoutError"
        Case FacturearWebhookSignatureError
            KindName = "WebhookSignatureError"
        Case Else
            KindName = "FacturearError"
    End Select
End Property
