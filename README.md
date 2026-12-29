# facturear-vb6

SDK de [facture.ar](https://www.facture.ar) para Visual Basic 6 y VBA (Access y Excel). Emite facturas electrónicas de ARCA (ex AFIP) con CAE: A, B, C, E y M, con sus notas de crédito y débito.

- Sin certificados ni WSAA en tu código: el CUIT se configura una vez en facture.ar.
- No duplica facturas: cada pedido lleva una `Idempotency-Key` y los reintentos usan la misma.
- Siete archivos de código, sin DLL, OCX, referencias ni nada para registrar.
- Las pruebas en homologación son gratis y no tienen límite.

*In English: [below](#in-english).*

## Instalación

Necesita Visual Basic 6, u Office 2010 o más nuevo, y Windows 7 SP1 o más nuevo.

1. Bajá [el zip de la versión 0.1.0](https://github.com/facturear/facturear-vb6/archive/refs/tags/v0.1.0.zip) y descomprimilo.
2. Copiá la carpeta `src` a tu proyecto.
3. En Visual Basic, agregá los siete archivos con Proyecto > Agregar archivo.

En Access o Excel, abrí el editor con Alt+F11 y agregalos con Archivo > Importar archivo. No copies y pegues el texto: se pierden atributos que el editor no muestra, y sin ellos `factura("impTotal")` no anda.

Creá una API key en [facture.ar/app/api-keys](https://www.facture.ar/app/api-keys) y guardala en la variable de entorno `FACTUREAR_API_KEY`, o pasala con `api.ApiKey = clave`. La clave define el entorno: con `test_sk_` las facturas son de prueba, sin valor fiscal; con `prod_sk_` son comprobantes reales. Emitir en producción por API necesita un [plan pago](https://www.facture.ar/precios).

## Emitir una factura

```vb
Dim api As New Facturear        ' lee FACTUREAR_API_KEY
Dim datos As New FacturearJson
Dim factura As FacturearJson

datos("impTotal") = 15000
datos("description") = "Clase de guitarra"
Set factura = api.Invoices.CreateAndWait(datos)

Debug.Print factura("voucherNumber"), CaeOf(factura)("cae")
```

Solo `impTotal` es obligatorio: el tipo de comprobante, el punto de venta y el concepto salen de la configuración de tu CUIT. Los campos tienen los nombres de ARCA, con las mismas mayúsculas, y están todos en la [referencia de la API](https://docs.facture.ar/es/api-reference/index). Las fechas pueden ir como `Date` y los importes como `Currency`.

Una Factura B a un DNI, con el IVA discriminado y envío por mail:

```vb
Set datos = New FacturearJson
datos("invoiceType") = FacturearFacturaB
datos("docTipo") = FacturearDNI
datos("docNro") = 30111222
datos("condicionIVAReceptorId") = 5
datos("clientName") = "Juan Pérez"
datos("impNeto") = 10000
datos("impIVA") = 2100
datos("impTotal") = 12100
Set datos("iva") = FacturearList(FacturearObject("id", FacturearIVA21, "baseImp", 10000, "importe", 2100))
datos("emailTo") = Array("cliente@example.com")
Set factura = api.Invoices.CreateAndWait(datos)
```

Los objetos y las listas se asignan con `Set`. Las listas se numeran desde 1: `factura("items")(1)`. Un campo que no vino devuelve `Empty`.

`CreateAndWait` espera a ARCA hasta 60 segundos y mientras tanto la ventana no responde. Con `api.UseDoEvents = True` sigue respondiendo: en ese caso deshabilitá antes el botón de facturar, para que no se pueda apretar dos veces.

## Reintentar sin duplicar

El SDK reintenta solo los cortes, los `5xx` y los `429`, siempre con la misma clave. Si tu proceso se puede caer en el medio, usá una clave propia, por ejemplo el número de pedido, y repetí el mismo pedido con ella:

```vb
Set factura = api.Invoices.CreateAndWait(datos, "pedido-" & NumeroDePedido)
```

## Errores

Los errores salen con `Err.Raise`. El detalle queda en `api.LastError` hasta la llamada siguiente:

```vb
    On Error GoTo Fallo
    Set factura = api.Invoices.CreateAndWait(datos, clave)
    Exit Sub

Fallo:
    MsgBox Err.Description
    If Not api.LastError Is Nothing Then
        ' Guardala con la venta: si reintentás, usá esa misma clave
        GuardarClave api.LastError.IdempotencyKey
    End If
```

| `Err.Number` | Qué pasó | Qué hacer |
| --- | --- | --- |
| `FacturearInvoiceRejectedError` | ARCA la rechazó. El motivo está en `Messages` | Corregila y mandala con una clave nueva |
| `FacturearBatchTimeoutError` | ARCA todavía no respondió | Seguí el lote con `api.Batches.Wait(api.LastError.BatchId)`. No la emitas de nuevo: puede salir autorizada |
| `FacturearApiError` | La API no aceptó el pedido: `Status`, `Code`, `Message`, `Resolution` | Decidí según `Code` |
| `FacturearConnectionError` | No hubo respuesta | Reintentá con `api.LastError.IdempotencyKey` |

Todos traen `IdempotencyKey` si el pedido llevaba una. Si `CreateAndWait` falla después de encolar la factura, reintentá con esa clave: con otra saldría una segunda.

Con `On Error Resume Next` el programa sigue de largo y `factura` conserva lo que tenía. Ponela en `Nothing` antes de emitir y revisala después, como en `EmitirSinCortar` de [examples/Ejemplos.bas](examples/Ejemplos.bas).

## Todo lo que hace

| Método | Para qué |
| --- | --- |
| `Invoices.Create`, `CreateAndWait`, `CreateBatch` | Emitir una factura o hasta 500 juntas |
| `Invoices.List`, `GetById`, `Pdf`, `Xml` | Buscar facturas y bajar el PDF o la respuesta de ARCA |
| `Invoices.Email` | Mandar el PDF por mail |
| `Invoices.Void`, `VoidAndWait` | Anular con una nota de crédito por el total |
| `Batches.GetById`, `List`, `Add`, `Wait`, `RetryItem` | Seguir y completar lotes |
| `Webhooks.List`, `Create`, `Update`, `Delete` | Administrar avisos (con clave de producción) |
| `VerifyWebhook` | Comprobar la firma de un aviso |

Los filtros van en un `FacturearObject`, que recibe nombres y valores:

```vb
Dim pagina As FacturearJson
Dim i As Long
Set pagina = api.Invoices.List(FacturearObject("receptor", "Juan", "limit", 5))
For i = 1 To pagina("invoices").Count
    Debug.Print pagina("invoices")(i)("voucherNumber")
Next i
```

`Pdf` devuelve un array de `Byte`. En [examples/Ejemplos.bas](examples/Ejemplos.bas) está cómo guardarlo en un archivo.

## Webhooks

Un sistema de escritorio normalmente no recibe webhooks: seguí el lote con `Batches.Wait`. Si el tuyo los recibe, `VerifyWebhook` comprueba la firma. Necesita el cuerpo tal como llegó, en un array de `Byte` y antes de convertirlo de JSON:

```vb
Dim aviso As FacturearJson
Set aviso = VerifyWebhook(cuerpo, firma, Environ$("FACTUREAR_WEBHOOK_SECRET"))
If aviso("event") = "invoice.completed" Then Debug.Print aviso("invoice").ToJson()
```

`firma` es el header `Facturear-Signature`.

## In English

Visual Basic 6 and VBA (Access, Excel) SDK for [facture.ar](https://www.facture.ar): issue Argentine electronic invoices (ARCA, formerly AFIP) and get the CAE, without handling WSAA certificates. Seven source files to add to your project, nothing to register. Create a free test key at [facture.ar/app/api-keys](https://www.facture.ar/app/api-keys), set `FACTUREAR_API_KEY` and call `api.Invoices.CreateAndWait(datos)`. Retries reuse the same `Idempotency-Key`, so a network failure never issues the same invoice twice. Test keys run in ARCA homologation, free and without limits; production keys issue real vouchers.

## Más

- [Otros lenguajes](https://github.com/facturear)
- [Facturar desde Claude, ChatGPT o Cursor (MCP)](https://github.com/facturear/facturear-mcp)
- [Documentación](https://docs.facture.ar) y [OpenAPI](https://www.facture.ar/openapi.json)
- Ayuda: [facture.ar/soporte](https://www.facture.ar/soporte)

## Desarrollo

```bash
python test/run.py    # en Windows, con Python 3; no emite nada
```

**El SDK todavía no se compiló ni se probó en Visual Basic 6, Access o Excel.** Lo que corre en GitHub Actions, en 32 y en 64 bits y con coma decimal, es esto:

- `test/to_vbscript.py` traduce los fuentes, los ejemplos y las pruebas a VBScript, y Windows los ejecuta contra un servidor que imita la API. VBScript comparte con Visual Basic 6 buena parte de la sintaxis y los objetos COM, pero no tiene tipos: la traducción convierte cada valor al tipo declarado.
- `test/declares.py` llama a las funciones de Windows con los tipos que dicen los `Declare`, porque VBScript no puede usarlos. Las dos ramas de `#If VBA7` se prueban en 32 bits, y la de VBA7 también en 64.
- `test/check_source.py` busca en los fuentes cosas que Visual Basic 6 no acepta.

Si tenés Visual Basic 6 u Office, agregá los archivos de `src`, `examples` y `test`, levantá `test/mock_server.py` y `test/extra_server.py` y ejecutá `Main` del módulo `Tests`. Si algo falla, [avisanos](https://github.com/facturear/facturear-vb6/issues).

Los fuentes son ASCII con fin de línea de Windows. Los acentos de los mensajes se arman con `ChrW$()`.

Licencia MIT.
