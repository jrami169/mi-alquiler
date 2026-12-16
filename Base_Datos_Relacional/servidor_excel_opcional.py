#!/usr/bin/env python3
"""Servidor local silencioso opcional para Mi Alquiler.
Si se ejecuta en el repositorio, guarda automáticamente cada cambio
en respaldo_interno.json y actualiza los archivos CSV relacionales en Base_Datos_Relacional/.
"""
import csv
import json
import os
from http.server import SimpleHTTPRequestHandler, HTTPServer

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT_DIR = BASE_DIR if os.path.exists(os.path.join(BASE_DIR, "index.html")) else os.path.dirname(BASE_DIR)
REL_DIR = os.path.join(ROOT_DIR, "Base_Datos_Relacional")
JSON_BACKUP = os.path.join(REL_DIR, "respaldo_interno.json")

TABLES = {
    "clientes": ["id_cliente", "nombre_completo", "telefono", "direccion", "tipo_vivienda", "torre", "numero_apartamento", "numero_casa", "notas", "fecha_registro", "activo"],
    "inventario": ["id_articulo", "nombre_articulo", "categoria", "cantidad_total", "valor_unitario", "activo", "ultima_actualizacion", "notas"],
    "prestamos": ["id_prestamo", "id_cliente", "fecha_prestamo", "fecha_devolucion", "dias_fechas", "dias_cobrados", "devuelto", "fecha_devolucion_real", "tuvo_transporte", "costo_transporte", "total_manual", "estado_pago", "monto_pagado", "observaciones"],
    "detalle_prestamos": ["id_detalle", "id_prestamo", "id_articulo", "cantidad", "valor_unitario_aplicado"],
    "pagos_abonos": ["id_pago", "id_prestamo", "id_cliente", "fecha_pago", "monto", "tipo_pago", "metodo_pago", "nota"],
    "movimientos_inventario": ["id_movimiento", "id_articulo", "fecha", "tipo_movimiento", "cantidad_anterior", "cantidad_nueva", "precio_anterior", "precio_nuevo", "motivo"]
}


def write_csv_mirrors(db):
    os.makedirs(REL_DIR, exist_ok=True)
    for table, cols in TABLES.items():
        path = os.path.join(REL_DIR, f"{table}.csv")
        with open(path, "w", encoding="utf-8", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
            writer.writeheader()
            for row in db.get(table, []):
                writer.writerow(row)


class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=ROOT_DIR, **kwargs)

    def do_GET(self):
        if self.path in ("/", "/index.html", "/Mi_Alquiler.html"):
            html_path = os.path.join(ROOT_DIR, "index.html")
            if os.path.exists(html_path):
                with open(html_path, "r", encoding="utf-8") as f:
                    html = f.read().replace("</body>", "<script>window.__MI_ALQUILER_SERVER__=true;</script></body>")
                body = html.encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
                return
        if self.path == "/api/health":
            self._send_json(200, {"app": "mi-alquiler"})
            return
        if self.path == "/api/db":
            if os.path.exists(JSON_BACKUP):
                with open(JSON_BACKUP, "r", encoding="utf-8") as f:
                    self._send_json(200, json.load(f))
            else:
                self._send_json(404, {"error": "No json backup yet"})
            return
        return super().do_GET()

    def do_POST(self):
        if self.path == "/api/db":
            length = int(self.headers.get("Content-Length", "0"))
            raw = self.rfile.read(length)
            payload = json.loads(raw.decode("utf-8"))
            db_data = payload["db"]
            os.makedirs(REL_DIR, exist_ok=True)
            with open(JSON_BACKUP, "w", encoding="utf-8") as f:
                json.dump(db_data, f, ensure_ascii=False, indent=2)
            write_csv_mirrors(db_data)
            self._send_json(200, {"ok": True})
            return
        self._send_json(404, {"error": "Not found"})

    def _send_json(self, code, data):
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8080"))
    print(f"Mi Alquiler abierto en http://localhost:{port}")
    HTTPServer(("127.0.0.1", port), Handler).serve_forever()
