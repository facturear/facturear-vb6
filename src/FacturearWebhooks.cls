VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FacturearWebhooks"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Los avisos, en api.Webhooks. Para cambiarlos hace falta una clave de produccion.

Private mClient As Facturear

Friend Sub Attach(ByVal Client As Facturear)
    Set mClient = Client
End Sub

Public Function List() As FacturearJson
    Set List = mClient.FetchList("GET", "/api/webhooks")
End Function

' Webhook lleva url, events y, si hace falta, headers. En la respuesta, secret viene una sola vez: guardalo.
' Eventos: invoice.completed, invoice.failed, batch.completed, draft.review_required, dfe.message.received y tax_account.updated.
Public Function Create(ByVal Webhook As FacturearJson) As FacturearJson
    Set Create = mClient.FetchObject("POST", "/api/webhooks", Nothing, Webhook)
End Function

' Changes lleva solo lo que cambia: url, events, headers o isActive.
Public Function Update(ByVal Id As String, ByVal Changes As FacturearJson) As FacturearJson
    Set Update = mClient.FetchObject("PUT", "/api/webhooks/" & mClient.Encode(Id), Nothing, Changes)
End Function

Public Function Delete(ByVal Id As String) As FacturearJson
    Set Delete = mClient.FetchObject("DELETE", "/api/webhooks/" & mClient.Encode(Id), Nothing, Nothing)
End Function
