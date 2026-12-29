#!/usr/bin/env python3
"""Local stand-in for the Facturear REST API, used by the SDK tests. Standard library only.

    python3 mock_server.py [port]      # default 8765

It follows https://www.facture.ar/openapi.json: API key, Idempotency-Key replay, queued batches,
problem+json errors. An invoice's `description` picks the scenario:

    flaky   the first attempt answers 503, the next one works
    drop    the first attempt is queued but the connection is cut before the answer
    rate    the first attempt answers 429 with Retry-After
    plan    403 PLAN_REQUIRED
    reject  ARCA rejects the invoice
    stuck   the batch never finishes
"""
import json
import re
import sys
import threading
import uuid
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

TEST_KEY, PROD_KEY = "test_sk_mock", "prod_sk_mock"
INVOICE_FIELDS = set(
    "cuit cuitId impTotal description docTipo docNro condicionIVAReceptorId clientName clientAddress "
    "condicionVenta emailTo invoiceType ptoVta concepto cbteFch fchServDesde fchServHasta fchVtoPago monId "
    "monCotiz export impNeto impIVA impTrib impTotConc impOpEx iva tributos opcionales compradores "
    "periodoAsoc actividades items cbtesAsoc".split()
)
PDF = b"%PDF-1.4\n% factura de prueba\n%%EOF\n"

lock = threading.Lock()
idempotent = {}  # (key, path) -> (body, status, answer)
attempts = {}  # scenario attempts by Idempotency-Key
batches = {}
invoices = {}
voided = {}
webhooks = {}
pdf_calls = {}


def problem(status, code, message, **extra):
    return status, {"type": f"https://www.facture.ar/problems/{code.lower()}", "title": code, "status": status,
                    "detail": message, "error": message, "code": code, "message": message,
                    "resolution": "Revisá el pedido.", **extra}


def new_id(prefix):
    return f"{prefix}_{uuid.uuid4().hex[:12]}"


def queue(items):
    batch_id = new_id("bat")
    batches[batch_id] = {"polls": 0, "items": [{"id": new_id("job"), "order": i, "requestBody": x} for i, x in enumerate(items)]}
    return batch_id


def view_batch(batch_id):
    batch = batches[batch_id]
    batch["polls"] += 1
    items, done = [], batch["polls"] > 1
    for item in batch["items"]:
        body, scenario = item["requestBody"], item["requestBody"].get("description")
        out = {"id": item["id"], "order": item["order"], "requestBody": body, "status": "processing", "responseBody": None}
        if done and scenario == "reject" and not item.get("retried"):
            out.update(status="error", responseBody={"success": False, "errorMessages": ["10016: El numero o fecha del comprobante no se corresponde"]})
        elif done and scenario != "stuck":
            if "invoiceId" not in item:
                item["invoiceId"] = new_id("inv")
                number = len(invoices) + 1
                invoices[item["invoiceId"]] = {
                    "id": item["invoiceId"], "environment": "homologation", "status": "success", "amount": body["impTotal"],
                    "voucherNumber": number, "ptoVta": body.get("ptoVta", 3), "invoiceType": body.get("invoiceType", 11),
                    "description": body.get("description", "Venta de servicios"), "feCAEReq": body,
                    "feCabResp": {"FeDetResp": {"FECAEDetResponse": [{"Resultado": "A", "CAE": "75123456789012", "CAEFchVto": "20270110"}]}},
                    "cuit": {"number": "20111111112"}, "createdAt": "2026-12-28T12:00:00.000Z", "updatedAt": "2026-12-28T12:00:05.000Z",
                }
            out.update(status="completed", responseBody={"success": True, "invoiceId": item["invoiceId"]})
        items.append(out)
    failed = sum(i["status"] == "error" for i in items)
    ok = sum(i["status"] == "completed" for i in items)
    status = "processing" if failed + ok < len(items) else "error" if ok == 0 else "completed_with_errors" if failed else "completed"
    return {"id": batch_id, "status": status, "totalItems": len(items), "processedItems": failed + ok, "successfulItems": ok,
            "failedItems": failed, "environment": "homologation", "createdAt": "2026-12-28T12:00:00.000Z",
            "updatedAt": "2026-12-28T12:00:05.000Z", "items": items}


def page(name, rows, query):
    n, limit = int(query.get("page", 1)), int(query.get("limit", 10))
    return {name: rows[(n - 1) * limit:n * limit], "pagination": {"page": n, "limit": limit, "totalCount": len(rows),
            "totalPages": max(1, -(-len(rows) // limit)), "hasNextPage": n * limit < len(rows), "hasPrevPage": n > 1}}


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, *args):
        pass

    def reply(self, status, body, headers=None, content_type=None):
        raw = body if isinstance(body, bytes) else json.dumps(body, ensure_ascii=False).encode()
        self.send_response(status)
        self.send_header("Content-Type", content_type or ("application/problem+json" if status >= 400 else "application/json"))
        self.send_header("Content-Length", str(len(raw)))
        for name, value in (headers or {}).items():
            self.send_header(name, value)
        self.end_headers()
        self.wfile.write(raw)

    def handle_any(self):
        length = int(self.headers.get("Content-Length") or 0)
        raw = self.rfile.read(length) if length else b""
        url = urlparse(self.path)
        query = {k: v[0] for k, v in parse_qs(url.query).items()}
        with lock:
            self.route(self.command, url.path, query, raw)

    do_GET = do_POST = do_PUT = do_PATCH = do_DELETE = handle_any

    def route(self, method, path, query, raw):
        if path == "/__health":
            return self.reply(200, {"ok": True})
        if path == "/api/v1/sandbox":
            return self.reply(200, {"environment": "homologation", "createTestKey": "https://www.facture.ar/app/api-keys", "freeTier": {}})
        key = self.headers.get("x-api-key")
        if key not in (TEST_KEY, PROD_KEY):
            return self.reply(*problem(401, "unauthorized", "Authentication is required to call the Facturear API."))
        if not (self.headers.get("User-Agent") or "").startswith("facturear-"):
            return self.reply(*problem(400, "invalid_request", "SDK requests must identify themselves in User-Agent"))
        try:
            body = json.loads(raw) if raw else None
        except ValueError:
            return self.reply(*problem(400, "invalid_request", "JSON inválido"))
        if body is not None and "application/json" not in (self.headers.get("Content-Type") or ""):
            return self.reply(*problem(400, "invalid_request", "Content-Type no soportado"))

        if (method, path) == ("POST", "/api/invoices"):
            return self.create(path, raw, body)
        if (method, path) == ("GET", "/api/invoices"):
            if query.get("status") not in (None, "success", "error", "processing"):
                return self.reply(*problem(400, "invalid_request", "status inválido"))
            rows = [i for i in reversed(list(invoices.values())) if query.get("receptor", "") in i["feCAEReq"].get("clientName", "")]
            return self.reply(200, page("invoices", rows, query))
        if (method, path) == ("GET", "/api/invoices/batches"):
            return self.reply(200, page("batches", [{"id": b, "jobs": []} for b in reversed(list(batches))], query))
        found = re.fullmatch(r"/api/invoices/batches/([^/]+)(?:/items/([^/]+)/retry)?", path)
        if found:
            return self.batch(method, path, raw, body, *found.groups())
        found = re.fullmatch(r"/api/invoices/([^/]+)(?:/(pdf|xml|email|credit-note))?", path)
        if found:
            return self.invoice(method, path, raw, query, body, *found.groups())
        found = re.fullmatch(r"/api/webhooks(?:/([^/]+))?", path)
        if found:
            return self.webhook(method, body, key, found.group(1))
        self.reply(*problem(404, "not_found", f"No existe {method} {path}"))

    def replayed(self, path, raw):
        """Answers a repeated or missing Idempotency-Key. True when the request is already handled."""
        key = self.headers.get("Idempotency-Key")
        if not key or len(key) > 255:
            self.reply(*problem(400, "IDEMPOTENCY_KEY_INVALID", "Falta el header Idempotency-Key (el SDK siempre lo manda)"))
            return True
        stored = idempotent.get((key, path))
        if stored and stored[0] != raw:
            self.reply(*problem(422, "IDEMPOTENCY_KEY_REUSED", "Esta clave ya se usó con otro cuerpo"))
            return True
        if stored:
            self.reply(stored[1], stored[2], {"Idempotent-Replayed": "true"})
            return True
        return False

    def remember(self, path, raw, status, answer):
        idempotent[(self.headers["Idempotency-Key"], path)] = (raw, status, answer)

    def create(self, path, raw, body):
        if self.replayed(path, raw):
            return
        items = body if isinstance(body, list) else [body]
        details = []
        for item in items:
            if not isinstance(item, dict):
                return self.reply(*problem(400, "invalid_request", "Cada factura tiene que ser un objeto"))
            details += [{"path": [f], "message": "Campo desconocido"} for f in item if f not in INVOICE_FIELDS]
            total = item.get("impTotal")
            if not isinstance(total, (int, float)) or isinstance(total, bool) or total <= 0:
                details.append({"path": ["impTotal"], "message": "Tiene que ser mayor a 0"})
        if details or not items:
            return self.reply(*problem(400, "invalid_request", "Datos inválidos", details=details))
        scenario, key = items[0].get("description"), self.headers["Idempotency-Key"]
        attempts[key] = attempts.get(key, 0) + 1
        if scenario == "plan":
            return self.reply(*problem(403, "PLAN_REQUIRED", "Tu plan no incluye la API en producción", upgradeUrl="https://www.facture.ar/app/planes"))
        if scenario == "flaky" and attempts[key] == 1:
            return self.reply(*problem(503, "unavailable", "Probá de nuevo"))
        if scenario == "rate" and attempts[key] == 1:
            return self.reply(*problem(429, "rate_limited", "Demasiados pedidos"), {"Retry-After": "1"})
        answer = {"status": "processing", "batchId": queue(items), "batch": len(items) > 1, "count": len(items),
                  "message": "Factura encolada para procesamiento", "queueIdentifiers": []}
        self.remember(path, raw, 200, answer)
        if scenario == "drop":
            self.close_connection = True
            return self.connection.close()
        self.reply(200, answer)

    def batch(self, method, path, raw, body, batch_id, item_id):
        if batch_id not in batches:
            return self.reply(*problem(404, "not_found", "No existe ese lote"))
        if item_id:
            for item in batches[batch_id]["items"]:
                if item["id"] == item_id:
                    item["retried"] = True
                    return self.reply(200, {"success": True, "message": "Reencolado", "itemId": item_id, "newStatus": "pending", "manualRetryCount": 1})
            return self.reply(*problem(404, "not_found", "No existe ese ítem"))
        if method == "PATCH":
            if self.replayed(path, raw):
                return
            if not isinstance(body, list) or not body:
                return self.reply(*problem(400, "invalid_request", "Se espera una lista"))
            rows = batches[batch_id]["items"]
            rows += [{"id": new_id("job"), "order": len(rows) + i, "requestBody": x} for i, x in enumerate(body)]
            answer = {"status": "processing", "batchId": batch_id, "batch": True, "count": len(body), "addedToExistingBatch": True, "message": "Agregadas"}
            self.remember(path, raw, 200, answer)
            return self.reply(200, answer)
        self.reply(200, view_batch(batch_id))

    def invoice(self, method, path, raw, query, body, invoice_id, action):
        if invoice_id not in invoices:
            return self.reply(*problem(404, "not_found", "No existe esa factura"))
        if action is None:
            return self.reply(200, invoices[invoice_id])
        if action == "pdf":
            pdf_calls[invoice_id] = pdf_calls.get(invoice_id, 0) + 1
            if query.get("download") != "true":
                return self.reply(200, {"download_url": f"https://www.facture.ar/pdf/{invoice_id}", "invoice_id": invoice_id,
                                        "invoice_number": "0003-00000001", "environment": "homologation"})
            if pdf_calls[invoice_id] == 1:
                return self.reply(503, {"error": "PDF generation is busy, try again shortly"}, {"Retry-After": "1"})
            return self.reply(200, PDF, content_type="application/pdf")
        if action == "xml":
            return self.reply(200, b"<FECAESolicitarResponse/>", content_type="application/xml")
        if action == "email":
            to = body.get("to")
            return self.reply(200, {"sent": True, "to": to if isinstance(to, list) else [to]})
        if self.replayed(path, raw):
            return
        if invoice_id in voided:
            return self.reply(*problem(409, "conflict", "La factura ya está anulada", creditNoteId=voided[invoice_id]))
        voided[invoice_id] = new_id("inv")
        answer = {"status": "processing", "batchId": queue([{"impTotal": invoices[invoice_id]["amount"], "invoiceType": 13}]), "voids": "Factura C 0003-00000001"}
        self.remember(path, raw, 202, answer)
        self.reply(202, answer)

    def webhook(self, method, body, key, webhook_id):
        if method == "GET":
            return self.reply(200, list(webhooks.values()))
        if key == TEST_KEY:
            return self.reply(*problem(403, "TEST_KEY_READ_ONLY", "Una clave de testing no cambia la configuración"))
        if method == "POST":
            hook = {"id": new_id("wh"), "isActive": True, "headers": None, **body}
            webhooks[hook["id"]] = hook
            return self.reply(201, {**hook, "secret": "whsec_mock"})
        if webhook_id not in webhooks:
            return self.reply(*problem(404, "not_found", "No existe ese webhook"))
        if method == "PUT":
            webhooks[webhook_id].update(body)
            return self.reply(200, webhooks[webhook_id])
        del webhooks[webhook_id]
        self.reply(200, {"success": True})


if __name__ == "__main__":
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8765
    print(f"http://127.0.0.1:{port}", flush=True)
    ThreadingHTTPServer(("0.0.0.0" if "--public" in sys.argv else "127.0.0.1", port), Handler).serve_forever()
