Attribute VB_Name = "Ejemplos"
Option Explicit

' Los ejemplos del README. Andan igual en VB6, Access y Excel.

Public Sub Ejemplo()
    Dim api As New Facturear        ' lee la variable de entorno FACTUREAR_API_KEY
    Debug.Print EmitirFactura(api)
End Sub

Public Function EmitirFactura(ByVal api As Facturear) As String
    Dim datos As New FacturearJson
    Dim factura As FacturearJson

    datos("impTotal") = 15000
    datos("description") = "Clase de guitarra"
    Set factura = api.Invoices.CreateAndWait(datos)

    EmitirFactura = factura("voucherNumber") & " " & CaeOf(factura)("cae")
End Function

' Una Factura B a un DNI, con el IVA discriminado y envio por mail.
Public Function EmitirFacturaB(ByVal api As Facturear) As String
    Dim datos As New FacturearJson
    Dim factura As FacturearJson

    datos("invoiceType") = FacturearFacturaB
    datos("docTipo") = FacturearDNI
    datos("docNro") = 30111222
    datos("condicionIVAReceptorId") = 5
    datos("clientName") = "Juan P" & ChrW$(233) & "rez"
    datos("impNeto") = 10000
    datos("impIVA") = 2100
    datos("impTotal") = 12100
    Set datos("iva") = FacturearList(FacturearObject("id", FacturearIVA21, "baseImp", 10000, "importe", 2100))
    datos("emailTo") = Array("cliente@example.com")
    Set factura = api.Invoices.CreateAndWait(datos)

    EmitirFacturaB = factura("voucherNumber") & " " & CaeOf(factura)("cae")
End Function

' Con una clave propia, por ejemplo el numero de pedido, y cada error con lo que conviene hacer.
Public Function EmitirPedido(ByVal api As Facturear, ByVal NumeroDePedido As Long, ByVal Total As Currency) As String
    Dim factura As FacturearJson
    Dim clave As String

    On Error GoTo Fallo
    clave = "pedido-" & NumeroDePedido
    Set factura = api.Invoices.CreateAndWait(FacturearObject("impTotal", Total), clave)
    EmitirPedido = "Autorizada"
    Exit Function

Fallo:
    ' Guarda la clave con la venta: para reintentar tiene que ser la misma. Con otra saldria una segunda factura.
    If Not api.LastError Is Nothing Then
        If Len(api.LastError.IdempotencyKey) > 0 Then clave = api.LastError.IdempotencyKey
        Debug.Print "Clave para reintentar: " & clave
    End If
    Select Case Err.Number
        Case FacturearInvoiceRejectedError
            ' ARCA la rechazo: corregila y mandala con una clave nueva
            EmitirPedido = "Rechazada: " & Err.Description
        Case FacturearBatchTimeoutError
            ' Todavia puede salir autorizada: segui el lote, no la emitas de nuevo
            EmitirPedido = "Pendiente en el lote " & api.LastError.BatchId
        Case FacturearConnectionError
            ' No hubo respuesta: reintenta con la misma clave
            EmitirPedido = "Sin respuesta, reintentar con " & clave
        Case FacturearApiError
            EmitirPedido = "La API no la acepto: " & api.LastError.Code
        Case Else
            EmitirPedido = "Error " & Err.Number & ": " & Err.Description
    End Select
End Function

' Con On Error Resume Next hay que mirar el resultado: si algo salio mal, queda en Nothing.
Public Function EmitirSinCortar(ByVal api As Facturear, ByVal datos As FacturearJson, ByVal clave As String) As Boolean
    Dim factura As FacturearJson
    On Error Resume Next
    Set factura = Nothing
    Set factura = api.Invoices.CreateAndWait(datos, clave)
    EmitirSinCortar = Not (factura Is Nothing)
End Function

Public Sub GuardarPdf(ByVal api As Facturear, ByVal Id As String, ByVal Archivo As String)
    Dim pdf() As Byte
    Dim flujo As Object
    pdf = api.Invoices.Pdf(Id)
    Set flujo = CreateObject("ADODB.Stream")
    flujo.Type = 1
    flujo.Open
    flujo.Write pdf
    flujo.SaveToFile Archivo, 2
    flujo.Close
End Sub

' RawBody es el cuerpo tal como llego, en un array de Byte, y Firma el header Facturear-Signature.
Public Sub RecibirAviso(ByRef RawBody() As Byte, ByVal Firma As String)
    Dim aviso As FacturearJson
    Set aviso = VerifyWebhook(RawBody, Firma, Environ$("FACTUREAR_WEBHOOK_SECRET"))
    If aviso("event") = "invoice.completed" Then Debug.Print aviso("invoice").ToJson()
End Sub
