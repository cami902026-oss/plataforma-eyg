"""
ENERGY — Respaldo diario de Supabase
====================================
Descarga las tablas de Supabase (inventario, kardex, remisiones, conteos)
y las guarda como JSON en la carpeta backups/. Como se sobrescriben los
mismos archivos cada día, el historial de Git guarda automáticamente una
copia de cada día (se puede recuperar cualquier fecha anterior).

Lo ejecuta GitHub Actions (.github/workflows/backup-supabase.yml) una vez al día.
"""
import json
import os
import datetime
import urllib.request

BASE = "https://juprjevxkcitqpsnemto.supabase.co/rest/v1"
# Clave pública (anon) — la misma que ya usa la plataforma en el navegador (solo lectura aquí)
KEY = "sb_publishable_zZrmpmvqbz4AJCGHRHQ8Xw_8tnf5ObM"
TABLES = [
    # Inventario / comercial (respaldadas desde el inicio)
    "productos", "kardex", "familias", "conteos", "conteo_items", "remisiones",
    "cotizaciones", "cotizacion_items",
    # Cartera (agregadas 9-ago-2026: llevaban desde julio SIN respaldo)
    "cartera_facturas", "cartera_clientes", "cartera_notas", "cartera_config",
    # Abastecimiento / compras (agregadas 9-ago-2026, tampoco se respaldaban)
    "plan_compras", "oc_compras", "proveedores",
    # Órdenes de Pedido (agregadas 8-dic-2026: en uso real desde agosto y SIN respaldo)
    "ops", "op_items", "op_eventos", "op_certificados", "op_reservas",
]

os.makedirs("backups", exist_ok=True)


def fetch(table):
    # Supabase topa cada request a 1000 filas -> paginar de a 1000 (cotizacion_items
    # tiene ~7k, kardex puede crecer). Sin paginar el respaldo saldria truncado.
    out = []
    offset = 0
    page = 1000
    while True:
        req = urllib.request.Request(f"{BASE}/{table}?select=*&limit={page}&offset={offset}")
        req.add_header("apikey", KEY)
        req.add_header("Authorization", "Bearer " + KEY)
        with urllib.request.urlopen(req, timeout=180) as r:
            chunk = json.loads(r.read().decode("utf-8"))
        if not isinstance(chunk, list) or not chunk:
            break
        out.extend(chunk)
        if len(chunk) < page:
            break
        offset += page
    return out


summary = {}
for t in TABLES:
    try:
        data = fetch(t)
        # 21-dic-2026: la copia de Siigo (cartera_config/siigo_facturas) NO se respalda: se regenera sola y este repo es publico.
        if t == "cartera_config":
            data = [r for r in data if r.get("clave") != "siigo_facturas"]
        with open(f"backups/{t}.json", "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=1)
        summary[t] = len(data)
        print(f"  {t}: {len(data)} registros")
    except Exception as e:
        summary[t] = f"ERROR: {e}"
        print(f"  {t}: ERROR {e}")

with open("backups/_resumen.json", "w", encoding="utf-8") as f:
    json.dump(
        {"actualizado": datetime.datetime.utcnow().isoformat() + "Z", "registros": summary},
        f, ensure_ascii=False, indent=1,
    )
print("Respaldo completado:", summary)
