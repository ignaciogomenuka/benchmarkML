# BenchmarkML — Análisis de Precios en Mercado Libre Argentina

Sistema para extraer, comparar y visualizar precios de productos en Mercado Libre, con chatbot de IA integrado y soporte para exportación a Excel.

---

## Requisitos previos

- Python 3.10+
- pip
- (Opcional) Docker y Docker Compose
- (Opcional) Cuenta en [Mercado Libre Developers](https://developers.mercadolibre.com.ar/)
- (Opcional) Cuenta en [Groq](https://console.groq.com/) para el chatbot IA
- (Opcional) Cuenta en [Google Cloud](https://console.cloud.google.com/) para leer desde Google Sheets

---

## Variables de entorno

Copiá el archivo de ejemplo y completá los valores:

```bash
cp env.example .env
```

### Variables disponibles

| Variable | Obligatoria | Descripción | Dónde obtenerla |
|---|---|---|---|
| `ML_ACCESS_TOKEN` | Sí (para benchmark) | Token OAuth2 de la API de Mercado Libre | Ver paso 1 abajo |
| `CATALOGO_CSV` | Sí (para benchmark) | Ruta al CSV del catálogo exportado | Generado localmente |
| `SCRAPE_DELAY` | No | Segundos entre requests a ML (default: `0.5`) | — |
| `GROQ_API_KEY` | No | API key para el chatbot IA con Groq | Ver paso 2 abajo |
| `OLLAMA_BASE_URL` | No | URL de Ollama si lo corrés local (default: `http://localhost:11434`) | Ver paso 3 abajo |
| `SPREADSHEET_ID` | Solo para `benchmark_ml.py` | ID del Google Sheet con el catálogo | URL del sheet |
| `GOOGLE_CREDENTIALS_PATH` | Solo para `benchmark_ml.py` | Ruta al JSON de credenciales de Google Cloud | Ver paso 4 abajo |
| `SHEET_NAME` | No | Nombre de la hoja (default: primera hoja) | — |

---

## Cómo obtener cada variable

### Paso 1 — ML_ACCESS_TOKEN (API de Mercado Libre)

1. Entrá a [developers.mercadolibre.com.ar](https://developers.mercadolibre.com.ar/) e iniciá sesión con tu cuenta de ML.
2. Hacé clic en **Crear aplicación**.
3. Completá el nombre y dejá la URL de redirect como `https://localhost`.
4. Una vez creada la app, andá a la sección **Credenciales**.
5. Copiá el **Access Token** de prueba (dura 6 horas) o configurá OAuth2 para un token de larga duración.
6. Pegalo en `.env`:

```env
ML_ACCESS_TOKEN=APP_USR-xxxxxxxxxxxxxxxxxx
```

> El token de prueba se regenera automáticamente en el panel cada vez que expira. Para producción, implementá el flujo OAuth2.

---

### Paso 2 — GROQ_API_KEY (chatbot IA, opcional)

1. Entrá a [console.groq.com](https://console.groq.com/) y creá una cuenta gratuita.
2. En el menú izquierdo andá a **API Keys**.
3. Hacé clic en **Create API Key**, dale un nombre y copiá el valor generado.
4. Pegalo en `.env`:

```env
GROQ_API_KEY=gsk_xxxxxxxxxxxxxxxxxxxxxxxxxxxx
```

> Sin esta key el chatbot no funciona con Groq, pero podés usar Ollama local como alternativa (ver paso 3).

---

### Paso 3 — OLLAMA_BASE_URL (IA local, opcional)

Si preferís correr el modelo de IA localmente sin API key:

1. Descargá e instalá Ollama desde [ollama.ai](https://ollama.ai).
2. Bajá un modelo:

```bash
ollama pull llama3.2:8b
```

3. Ollama queda corriendo en `http://localhost:11434` por default. Confirmalo con:

```bash
ollama list
```

4. Agregá en `.env`:

```env
OLLAMA_BASE_URL=http://localhost:11434
```

---

### Paso 4 — GOOGLE_CREDENTIALS_PATH y SPREADSHEET_ID (solo para benchmark_ml.py)

Solo necesitás esto si usás `benchmark_ml.py`, que lee el catálogo directamente desde Google Sheets.

**Crear credenciales de Google Cloud:**

1. Entrá a [console.cloud.google.com](https://console.cloud.google.com/) y creá un proyecto nuevo.
2. Andá a **APIs y Servicios → Biblioteca** y habilitá **Google Sheets API**.
3. Andá a **APIs y Servicios → Credenciales**.
4. Hacé clic en **Crear credenciales → Cuenta de servicio**.
5. Completá el nombre y hacé clic en **Crear y continuar**.
6. En el paso de roles, asignale **Viewer** y guardá.
7. Hacé clic en la cuenta de servicio creada → pestaña **Claves** → **Agregar clave → JSON**.
8. Descargá el archivo JSON y guardalo en la raíz del proyecto como `credentials.json`.

**Compartir el sheet:**

1. Abrí el Google Sheet con el catálogo.
2. Hacé clic en **Compartir**.
3. Pegá el email de la cuenta de servicio (está dentro del JSON que descargaste, campo `client_email`).
4. Asignale rol **Lector** y guardá.

**Obtener el SPREADSHEET_ID:**

El ID está en la URL del sheet:

```
https://docs.google.com/spreadsheets/d/SPREADSHEET_ID/edit
```

5. Agregá en `.env`:

```env
SPREADSHEET_ID=1I29QTKdaJayj87Fvhv79xneU02B7ImndeepAJ0YfwwI
GOOGLE_CREDENTIALS_PATH=credentials.json
```

---

## Instalación

```bash
# Clonar el repo
git clone https://github.com/ignaciogomenuka/benchmarkML.git
cd benchmarkML

# Instalar dependencias
pip install -r requirements.txt

# Configurar variables de entorno
cp env.example .env
# Editar .env con tus valores
```

---

## Uso

### Opción A — Benchmark de precios (flujo principal)

Lee un catálogo CSV y compara precios contra la competencia en ML:

```bash
# Exportá el catálogo desde Google Sheets a CSV y guardalo en /tmp/catalogo.csv
# Luego ejecutá:
python run_benchmark.py

# Para probar solo con 5 productos:
python run_benchmark.py 5
```

Genera un archivo `benchmark_YYYYMMDD_HHMMSS.xlsx` con precios, diferencias y estadísticas.

### Opción B — Benchmark vía Google Sheets (sin CSV manual)

Lee el catálogo directamente desde el sheet (requiere credenciales de Google Cloud):

```bash
python benchmark_ml.py
```

### Opción C — Buscar productos y ver dashboard

```bash
# 1. Buscar productos y guardar en JSON
python buscar_productos_ml.py "perfume carolina herrera"

# 2. (Opcional) Analizar reseñas con IA
python analizar_resenias_ia.py productos_perfume_*.json

# 3. Levantar dashboard interactivo
streamlit run dashboard_productos_v4.py
# Abrí http://localhost:8501
```

### Opción D — Docker (todo en uno)

```bash
# Levantar app + Ollama
docker-compose up -d

# Descargar modelo
docker exec -it analisis-productos-ollama ollama pull llama3.2:8b

# Abrí http://localhost:8501
```

---

## Estructura del proyecto

```
benchmarkML/
├── run_benchmark.py          # Benchmark principal (lee CSV + API ML)
├── benchmark_ml.py           # Benchmark vía Google Sheets
├── buscar_productos_ml.py    # Scraper de productos ML
├── analizar_resenias_ia.py   # Análisis de reseñas con IA
├── dashboard_productos_v4.py # Dashboard Streamlit con chatbot IA
├── export_to_excel.py        # Exportación JSON → Excel
├── llm_config.py             # Config de proveedores IA (Groq/Ollama)
├── parse_html/
│   └── get_html.py           # Función base para obtener HTML de ML
├── productos/                # JSONs generados de productos
├── env.example               # Plantilla de variables de entorno
├── requirements.txt          # Dependencias Python
├── Dockerfile
├── docker-compose.yml
└── DOCKER_SETUP.md
```

---

## Troubleshooting

**`ML_ACCESS_TOKEN` inválido o expirado**
El token de prueba dura 6 horas. Regeneralo desde el panel de developers de ML.

**No se obtienen resultados en el scraper**
Verificá tu conexión y que el producto exista en ML Argentina. Si hiciste muchas requests seguidas, aumentá `SCRAPE_DELAY` en `.env`.

**Groq no funciona**
Verificá que `GROQ_API_KEY` esté bien copiada en `.env` (sin espacios ni comillas extra). Alternativamente, usá Ollama local.

**Error de credenciales de Google**
Verificá que el archivo `credentials.json` esté en la raíz del proyecto y que el email del service account tenga acceso al sheet.

**Timeout en requests**
El timeout está configurado en 12 segundos. Si tu conexión es lenta, editá el valor en `run_benchmark.py` → función `ml_get`.

---

## Consideraciones

- Usá `SCRAPE_DELAY` para no saturar la API de ML con requests consecutivas.
- El token de ML de prueba expira cada 6 horas — para uso continuo configurá OAuth2.
- Nunca commitees el archivo `.env` ni `credentials.json` (ya están en `.gitignore`).
- Revisá los [Términos de Uso de Mercado Libre](https://www.mercadolibre.com.ar/ayuda/terminos-y-condiciones_194) antes de usar este proyecto en producción.
