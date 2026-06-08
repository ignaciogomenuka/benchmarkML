"""
Benchmark de precios ML para catálogo de perfumes.
Usa la API oficial de ML — no scraping.

Flujo:
  1. Lee catalogo.csv (exportado del Google Sheet)
  2. Para cada producto activo:
     a. Si tiene LINK ML → extrae el catalog product ID directamente
     b. Si no tiene → busca vía /products/search?site_id=MLA&q=...
  3. Para cada catalog product ID → /products/{id}/items para obtener precios reales de competencia
  4. Genera Excel con COMPETENCIA ML_nuevo, DIFERENCIA vs ML_nuevo, estadísticas

Uso:
  python run_benchmark.py          # todos los activos
  python run_benchmark.py 5        # test con 5 primero
"""

import sys, os, re, time, json, csv
import requests
import pandas as pd
from datetime import datetime
from dotenv import load_dotenv

load_dotenv()

TOKEN     = os.getenv("ML_ACCESS_TOKEN", "")
CSV_PATH  = os.getenv("CATALOGO_CSV", "/tmp/catalogo.csv")
DELAY     = float(os.getenv("SCRAPE_DELAY", "0.5"))
SITE      = "MLA"


# ── ML API helpers ────────────────────────────────────────────────────────────

def ml_get(url, params=None):
    headers = {"Authorization": f"Bearer {TOKEN}"}
    r = requests.get(url, headers=headers, params=params, timeout=12)
    return r


def find_catalog_id(query: str, link_ml: str = "") -> str | None:
    """Devuelve el catalog product ID (MLAxxxxxxx) para un producto."""
    # 1. Extraer de link si existe
    if link_ml:
        m = re.search(r"/p/(MLA\d+)", link_ml)
        if m:
            return m.group(1)

    # 2. Buscar en /products/search
    r = ml_get("https://api.mercadolibre.com/products/search",
               params={"site_id": SITE, "q": query, "limit": 5})
    if r.status_code != 200:
        return None
    results = r.json().get("results", [])
    if not results:
        return None

    # Elegir el mejor match por similitud de nombre
    query_words = set(query.lower().split())
    best_id, best_score = None, -1
    for item in results:
        name = (item.get("name") or "").lower()
        score = sum(1 for w in query_words if w in name)
        if score > best_score:
            best_score = score
            best_id = item.get("id") or item.get("catalog_product_id")
    return best_id


def get_competition_prices(catalog_id: str, limit: int = 20) -> list[dict]:
    """Devuelve los listings activos bajo un catalog product con sus precios."""
    r = ml_get(f"https://api.mercadolibre.com/products/{catalog_id}/items",
               params={"limit": limit})
    if r.status_code != 200:
        return []
    return [
        {
            "item_id":   item.get("item_id", ""),
            "precio":    item.get("price", 0),
            "seller_id": item.get("seller_id", ""),
            "link":      f"https://www.mercadolibre.com.ar/p/{catalog_id}",
        }
        for item in r.json().get("results", [])
        if item.get("price", 0) > 0
    ]


# ── Helpers ──────────────────────────────────────────────────────────────────

def limpiar_precio(val) -> int:
    """Parsea formato ARS: $231.103,25 → 231103"""
    try:
        s = str(val).strip().replace("$", "").replace(" ", "")
        # Formato argentino: punto=miles, coma=decimal → quitar punto, reemplazar coma
        s = s.replace(".", "").replace(",", ".")
        return int(float(s))
    except Exception:
        return 0


def construir_query(row: dict) -> str:
    marca  = row.get("Marca", "").strip()
    nombre = row.get("Nombre / Tipo", "").strip()
    tam    = ""
    for k in row:
        if "tama" in k.lower():
            tam = str(row[k]).strip()
            break
    if tam and not tam.lower().endswith("ml"):
        tam += "ml"
    return " ".join(p for p in [marca, nombre, tam] if p)


def autofit(ws, df: pd.DataFrame):
    from openpyxl.utils import get_column_letter
    for idx, col in enumerate(df.columns, 1):
        w = min(max(df[col].fillna("").astype(str).map(len).max(), len(str(col))) + 2, 55)
        ws.column_dimensions[get_column_letter(idx)].width = w


# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    max_prod = int(sys.argv[1]) if len(sys.argv) > 1 else 0

    if not TOKEN:
        print("❌ ML_ACCESS_TOKEN no configurado en .env")
        sys.exit(1)

    with open(CSV_PATH, encoding="utf-8") as f:
        all_rows = list(csv.DictReader(f))

    activos = [r for r in all_rows if r.get("Activo", "").upper() == "SI"]
    if max_prod > 0:
        activos = activos[:max_prod]

    total = len(activos)
    print(f"\n{'='*70}")
    print(f"🧴 BENCHMARK ML — {total} productos activos")
    print(f"{'='*70}\n")

    resultados     = []
    todos_listings = []

    for i, row in enumerate(activos, 1):
        query   = construir_query(row)
        link_ml = row.get("LINK ML", "").strip()
        print(f"[{i:02d}/{total}] {query}")

        # Paso 1: encontrar catalog ID
        catalog_id = find_catalog_id(query, link_ml)
        if not catalog_id:
            print(f"       ⚠️  No se encontró catalog ID en ML")
            resultados.append({**row, "_query": query, "_catalog_id": None, "_total_ml": 0})
            time.sleep(DELAY)
            continue

        print(f"       🔍 Catalog ID: {catalog_id}")
        time.sleep(DELAY)

        # Paso 2: obtener precios de competencia
        listings = get_competition_prices(catalog_id)
        time.sleep(DELAY)

        if not listings:
            print(f"       ⚠️  Sin listings con precio")
            resultados.append({**row, "_query": query, "_catalog_id": catalog_id, "_total_ml": 0})
            continue

        precios = [l["precio"] for l in listings]
        precio_min  = min(precios)
        precio_prom = round(sum(precios) / len(precios))
        precio_max  = max(precios)
        precio_med  = int(pd.Series(precios).median())

        # Link al listing más barato
        listing_min = min(listings, key=lambda x: x["precio"])
        link_min    = listing_min["link"]

        # Diferencia vs precio de venta
        precio_venta = limpiar_precio(row.get("PRECIO VENTA", 0))
        diff = round(precio_min - precio_venta) if precio_venta > 0 else None
        emoji = "🟢" if (diff or 0) < 0 else "🔴"

        fila = {
            **row,
            "_query":                   query,
            "_catalog_id":              catalog_id,
            "_total_ml":                len(listings),
            "COMPETENCIA ML_nuevo":     precio_min,
            "DIFERENCIA vs ML_nuevo":   diff,
            "LINK ML_nuevo":            link_min,
            "precio_prom_ml":           precio_prom,
            "precio_max_ml":            precio_max,
            "precio_mediana_ml":        precio_med,
        }
        resultados.append(fila)

        for l in listings:
            todos_listings.append({**l, "_query": query, "_catalog_id": catalog_id})

        diff_str = f"${diff:+,}" if diff is not None else "N/A"
        print(f"       💰 Mínimo ML: ${precio_min:,.0f}  |  Promedio: ${precio_prom:,.0f}  |  Tu precio vs ML: {emoji} {diff_str}")
        print(f"          ({len(listings)} vendedores en catálogo)")

    # Guardar outputs
    os.makedirs("productos", exist_ok=True)
    ts         = datetime.now().strftime("%Y%m%d_%H%M%S")
    json_path  = f"productos/benchmark_{ts}.json"
    excel_path = f"benchmark_{ts}.xlsx"

    with open(json_path, "w", encoding="utf-8") as f:
        json.dump({"fecha": ts, "resultados": resultados, "listings": todos_listings},
                  f, indent=2, ensure_ascii=False)

    df_res = pd.DataFrame(resultados)
    df_lst = pd.DataFrame(todos_listings) if todos_listings else pd.DataFrame()

    with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
        df_res.to_excel(writer, sheet_name="Catalogo_Benchmark", index=False)
        autofit(writer.sheets["Catalogo_Benchmark"], df_res)
        if not df_lst.empty:
            df_lst.to_excel(writer, sheet_name="Detalle_Listings_ML", index=False)
            autofit(writer.sheets["Detalle_Listings_ML"], df_lst)

    # Resumen consola
    con_precio  = sum(1 for r in resultados if r.get("COMPETENCIA ML_nuevo"))
    mas_baratos = sum(1 for r in resultados if (r.get("DIFERENCIA vs ML_nuevo") or 0) < 0)
    mas_caros   = sum(1 for r in resultados if (r.get("DIFERENCIA vs ML_nuevo") or 0) > 0)

    print(f"\n{'='*70}")
    print(f"📊 RESUMEN FINAL")
    print(f"   Con precio de competencia: {con_precio}/{total}")
    print(f"   🟢 Tu precio < mínimo ML (podés subir precio): {mas_baratos}")
    print(f"   🔴 Tu precio > mínimo ML (riesgo vs competencia): {mas_caros}")
    print(f"\n   JSON:  {json_path}")
    print(f"   Excel: {excel_path}")
    print(f"{'='*70}\n")

    # Tabla resumen por consola
    print(f"{'Producto':<40} {'Tu Precio':>12} {'Min ML':>12} {'Diferencia':>12}")
    print("-" * 78)
    for r in resultados:
        if r.get("COMPETENCIA ML_nuevo"):
            nombre = f"{r.get('Marca','')} {r.get('Nombre / Tipo','')}"[:38]
            tv     = limpiar_precio(r.get("PRECIO VENTA", 0))
            ml     = int(r["COMPETENCIA ML_nuevo"])
            diff   = r.get("DIFERENCIA vs ML_nuevo")
            e      = "🟢" if (diff or 0) < 0 else "🔴"
            diff_s = f"{e} ${diff:+,}" if diff is not None else "N/A"
            print(f"{nombre:<40} ${tv:>10,} ${ml:>10,} {diff_s:>12}")


if __name__ == "__main__":
    main()
