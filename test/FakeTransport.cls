VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FakeTransport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Contesta una lista de respuestas en orden y guarda los pedidos. Reemplaza a WinHttp en las pruebas.

Private mAnswers As Collection
Private mCalls As Collection

Private Sub Class_Initialize()
    Set mAnswers = New Collection
    Set mCalls = New Collection
End Sub

Public Sub Reply(ByVal Status As Long, ByVal Body As String, Optional ByVal Headers As String)
    mAnswers.Add Array(Status, Headers, FacturearToUtf8(Body))
End Sub

' Una conexion cortada.
Public Sub Drop()
    mAnswers.Add Array(0, "", Empty)
End Sub

Public Property Get CallCount() As Long
    CallCount = mCalls.Count
End Property

' El pedido numero Index: method, url, headers y body (como texto).
Public Property Get Request(ByVal Index As Long) As FacturearJson
    Set Request = mCalls(Index)
End Property

Public Function Send(ByVal Method As String, ByVal Url As String, ByVal Headers As Object, ByVal Body As Variant, ByVal TimeoutMs As Long) As Variant
    Dim answer As Variant
    mCalls.Add FacturearObject("method", Method, "url", Url, "headers", Headers, "body", FacturearFromUtf8(Body))
    answer = mAnswers(1)
    mAnswers.Remove 1
    If answer(0) = 0 Then Err.Raise vbObjectError + 12030, "FakeTransport", "corte con test_sk_mock"
    Send = answer
End Function
