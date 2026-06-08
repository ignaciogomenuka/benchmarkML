"""
Benchmark automático de precios en Mercado Libre para catálogo de perfumes.

Lee el Google Spreadsheet con productos, scrappea ML por cada perfume y
genera un Excel con COMPETENCIA ML / DIFERENCIA vs ML actualizados.

Setup:
  1. Google Cloud Console → crear proyecto → habilitar Google Sheets API
  2. Crear Service Account → descargar JSON → guardar como credentials.json
  3. Compartir el sheet con el email del service account (viewer)
  4. Copiar env.example → .env y completar SPREADSHEET_ID
"""

import os
import sys
import re
import time
import json
import pandas as pd
from datetime import datetime
from dotenv import load_dotenv

load_dotenv()

SPREADSHEET_ID = os.getenv("SPREADSHEET_ID", "1I29QTKdaJayj87Fvhv79xneU02B7ImndeepAJ0YfwwI")
SHEET_NAME     = os.getenv("SHEET_NAME")           # None = primera hoja
SCRAPE_DELAY   = float(os.getenv("SCRAPE_DELAY", "2.5"))
MAX_PRODUCTOS  = int(os.getenv("MAX_PRODUCTOS", "0"))   # 0 = todos
CREDS_PATH     = os.getenv("GOOGLE_CREDENTIALS_PATH", "credentials.json")


# ── Google Sheets ────────────────────────────────────────────────────────────

def leer_sheet(spreadsheet_id: str, hoja: str | None) -> pd.DataFrame:
    try:
        import gspread
        from google.oauth2.service_account import Credentials
    except ImportError:
        print("❌ pip install gspread google-auth")
        sys.exit(1)

    if not os.path.exists(CREDS_PATH):
        print(f"❌ No encontré {CREDS_PATH}. Descargá el JSON del service account.")
        sys.exit(1)

    scopes = ["https://www.googleapis.com/auth/spreadsheets.readonly"]
    creds  = Credentials.from_service_account_file(CREDS_PATH, scopes=scopes)
    gc     = gspread.authorize(creds)

    try:
        sh = gc.open_by_key(spreadsheet_id)
    except Exception as e:
        print(f"❌ No se pudo abrir el spreadsheet: {e}")
        print("   Compartí el sheet con el email del service account.")
        sys.exit(1)

    ws   = sh.worksheet(hoja) if hoja else sh.get_worksheet(0)
    rows = ws.get_all_records(expected_headers=[])
    df   = pd.DataFrame(rows)
    print(f"✅ {len(df)} filas leídas | Columnas: {list(df.columns)}")
    return df


# ── Construcción de query de búsqueda ────────────────────────────────────────

def construir_query(row: pd.Series) -> str:
    """Arma la query de ML a partir de marca + nombre/tipo + tamaño."""
    partes = []

    for col in ["Marca", "marca"]:
        if col in row.index and str(row[col]).strip():
            partes.append(str(row[col]).strip())
            break

    for col in ["Nombre / Tipo", "Nombre/Tipo", "nombre", "Nombre", "Tipo"]:
        if col in row.index and str(row[col]).strip():
            partes.append(str(row[col]).strip())
            break

    for col in ["Tamaño_ML", "Tamaño", "tamano_ml", "ml"]:
        if col in row.index and str(row[col]).strip() not in ("", "0"):
            val = str(row[col]).strip()
            partes.append(f"{val}ml" if not val.lower().endswith("ml") else val)
            break

    return " ".join(partes)


# ── Scraping ML ──────────────────────────────────────────────────────────────

def limpiar_precio(precio_str) -> int:
    try:
        return int(str(precio_str).replace("$", "").replace(".", "").replace(",", "").strip())
    except Exception:
        return 0


def match_score(query: str, titulo: str) -> int:
    """Cuántas palabras clave del query aparecen en el título (score 0-100)."""
    palabras = [p.lower() for p in re.split(r'\s+', query) if len(p) > 2]
    if not palabras:
        return 0
    hits = sum(1 for p in palabras if p in titulo.lower())
    return round(hits / len(palabras) * 100)


def scrape_producto(query: str) -> list[dict]:
    from parse_html.get_html import obtener_html_mercadolibre
    from buscar_productos_ml import extraer_productos_con_id

    _, seccion = obtener_html_mercadolibre(query, solo_resultados=True)
    if not seccion:
        return []
    productos = extraer_productos_con_id(seccion)
    time.sleep(SCRAPE_DELAY)
    return productos


def mejor_match(query: str, productos: list[dict]) -> dict | None:
    """Devuelve el producto con mayor match_score (y precio válido)."""
    candidatos = [
        {**p, "_score": match_score(query, p.get("titulo", "")), "_precio_num": limpiar_precio(p.get("precio_actual", ""))}
        for p in productos
        if limpiar_precio(p.get("precio_actual", "")) > 0
    ]
    if not candidatos:
        return None
    return max(candidatos, key=lambda x: (x["_score"], -x["_precio_num"]))


# ── Benchmark ────────────────────────────────────────────────────────────────

def calcular_stats(precios: list[int]) -> dict:
    s = pd.Series(precios)
    return {
        "precio_minimo":   int(s.min()),
        "precio_maximo":   int(s.max()),
        "precio_promedio": int(s.mean()),
        "precio_mediana":  int(s.median()),
        "precio_p25":      int(s.quantile(0.25)),
        "precio_p75":      int(s.quantile(0.75)),
    }


# ── Export ───────────────────────────────────────────────────────────────────

def autofit(ws, df: pd.DataFrame):
    for idx, col in enumerate(df.columns, 1):
        w = min(max(df[col].astype(str).map(len).max(), len(str(col))) + 2, 60)
        ws.column_dimensions[chr(64 + idx)].width = w


def exportar_excel(df_original: pd.DataFrame, resultados: list[dict], output_path: str):
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:

        # Hoja 1: Catálogo original + columnas actualizadas de benchmark
        df_original.to_excel(writer, sheet_name="Catalogo_Actualizado", index=False)
        autofit(writer.sheets["Catalogo_Actualizado"], df_original)

        # Hoja 2: Detalle de todos los listings scrapeados
        if resultados:
            df_detalle = pd.DataFrame(resultados)
            df_detalle.to_excel(writer, sheet_name="Detalle_ML", index=False)
            autofit(writer.sheets["Detalle_ML"], df_detalle)

        # Hoja 3: Resumen estadístico por producto
        resumen_rows = []
        for _, row in df_original.iterrows():
            if "precio_minimo_ml" in df_original.columns and pd.notna(row.get("precio_minimo_ml")):
                resumen_rows.append({
                    "query":            row.get("_query", ""),
                    "precio_venta":     row.get("PRECIO VENTA", ""),
                    "comp_ml_anterior": row.get("COMPETENCIA  ML", ""),
                    "comp_ml_nuevo":    row.get("COMPETENCIA ML_nuevo", ""),
                    "diferencia_nuevo": row.get("DIFERENCIA vs ML_nuevo", ""),
                    "precio_minimo":    row.get("precio_minimo_ml", ""),
                    "precio_promedio":  row.get("precio_promedio_ml", ""),
                    "precio_maximo":    row.get("precio_maximo_ml", ""),
                    "total_resultados": row.get("total_resultados_ml", ""),
                    "match_score":      row.get("match_score_ml", ""),
                    "link_ml_nuevo":    row.get("LINK ML_nuevo", ""),
                })
        if resumen_rows:
            df_resumen = pd.DataFrame(resumen_rows)
            df_resumen.to_excel(writer, sheet_name="Resumen_Benchmark", index=False)
            autofit(writer.sheets["Resumen_Benchmark"], df_resumen)

    print(f"✅ Excel guardado: {output_path}")


# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    print("\n" + "=" * 80)
    print("🧴 BENCHMARK ML — Perfumes")
    print("=" * 80)

    # 1. Leer sheet
    df = leer_sheet(SPREADSHEET_ID, SHEET_NAME)

    # Filtrar solo activos (columna "Activo" == "SI")
    if "Activo" in df.columns:
        df_activos = df[df["Activo"].astype(str).str.upper() == "SI"].copy()
        print(f"   Activos: {len(df_activos)} de {len(df)} filas")
    else:
        df_activos = df.copy()

    if MAX_PRODUCTOS > 0:
        df_activos = df_activos.head(MAX_PRODUCTOS)
        print(f"   Limitado a {MAX_PRODUCTOS} productos (MAX_PRODUCTOS)")

    # Inicializar columnas nuevas
    for col in ["_query", "COMPETENCIA ML_nuevo", "DIFERENCIA vs ML_nuevo",
                "LINK ML_nuevo", "match_score_ml",
                "precio_minimo_ml", "precio_promedio_ml", "precio_maximo_ml", "total_resultados_ml"]:
        df_activos[col] = None

    todos_listings = []

    # 2. Scrape por producto
    total = len(df_activos)
    for i, (idx, row) in enumerate(df_activos.iterrows(), 1):
        query = construir_query(row)
        if not query.strip():
            print(f"  [{i}/{total}] ⚠️ Sin query para fila {idx}, skip")
            continue

        df_activos.at[idx, "_query"] = query
        print(f"\n  [{i}/{total}] 🔍 {query}")

        try:
            productos = scrape_producto(query)
        except Exception as e:
            print(f"         ❌ Error: {e}")
            continue

        if not productos:
            print(f"         ⚠️ Sin resultados")
            continue

        # Agregar metadata a cada listing
        for p in productos:
            p["_query"]   = query
            p["_fila_idx"] = idx
            todos_listings.append(p)

        # Stats
        precios = [limpiar_precio(p["precio_actual"]) for p in productos if limpiar_precio(p["precio_actual"]) > 0]
        if precios:
            stats = calcular_stats(precios)
            df_activos.at[idx, "precio_minimo_ml"]   = stats["precio_minimo"]
            df_activos.at[idx, "precio_promedio_ml"] = stats["precio_promedio"]
            df_activos.at[idx, "precio_maximo_ml"]   = stats["precio_maximo"]
            df_activos.at[idx, "total_resultados_ml"] = len(productos)

        # Mejor match → COMPETENCIA ML
        ganador = mejor_match(query, productos)
        if ganador:
            precio_ganador = ganador["_precio_num"]
            df_activos.at[idx, "COMPETENCIA ML_nuevo"] = precio_ganador
            df_activos.at[idx, "LINK ML_nuevo"]        = ganador.get("link", "")
            df_activos.at[idx, "match_score_ml"]       = ganador["_score"]

            # Calcular DIFERENCIA vs ML
            precio_venta = limpiar_precio(row.get("PRECIO VENTA", 0))
            if precio_venta > 0:
                diferencia = precio_ganador - precio_venta
                df_activos.at[idx, "DIFERENCIA vs ML_nuevo"] = diferencia

            print(f"         💰 Mejor match: {ganador['titulo'][:60]}")
            print(f"            Precio: ${precio_ganador:,} | Score: {ganador['_score']}%")

    # 3. Guardar JSON raw
    os.makedirs("productos", exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    json_path = f"productos/benchmark_{ts}.json"
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump({"fecha": ts, "listings": todos_listings}, f, indent=2, ensure_ascii=False)
    print(f"\n💾 JSON guardado: {json_path}")

    # 4. Exportar Excel
    excel_path = f"benchmark_{ts}.xlsx"
    exportar_excel(df_activos, todos_listings, excel_path)

    # 5. Resumen consola
    scraped     = df_activos["COMPETENCIA ML_nuevo"].notna().sum()
    competitivos = (
        (df_activos["DIFERENCIA vs ML_nuevo"].fillna(0) > 0).sum()
        if "DIFERENCIA vs ML_nuevo" in df_activos.columns else 0
    )
    print("\n" + "=" * 80)
    print(f"📊 RESUMEN FINAL")
    print(f"   Productos scrapeados:   {scraped} / {total}")
    print(f"   Precio venta > comp ML: {competitivos} productos")
    print(f"   Excel: {excel_path}")
    print("=" * 80 + "\n")


if __name__ == "__main__":
    main()
