# AGENTS.md — Contexto del proyecto `auto-idealista`

## Objetivo general
Herramienta local en Windows para procesar páginas HTML de **Idealista** (principalmente fichas de vivienda y promociones de obra nueva) guardadas manualmente en `html_entrada/`.

El desarrollo se está realizando **por partes**, manteniendo el código simple, modular y fácil de verificar en cada paso.

---

## Estructura actual del proyecto

- `procesar_html.bat` — Lanzador principal en Windows. Activa el entorno virtual `.venv`, ejecuta `python -u procesar_html.py` y muestra una pausa al finalizar.
- `procesar_html.py` — Script principal interactivo. Permite elegir un `.html`/`.htm` de `html_entrada/`, crea la subcarpeta de salida, genera/actualiza `<nombre>.txt`, descarga los planos de piso, ejecuta `extraer_planos_glm.py`, llama a `estructurar_vivienda_gemini.py` y vuelca los datos extraídos en `obra_nueva.xlsx`.
- `extraer_planos_glm.py` — Pipeline local 100 % CPU de OCR sobre planos inmobiliarios (`.webp`, `.png`, `.jpg`) usando `rapidocr-onnxruntime` (recortes espaciales) y `GLM-OCR` cuantizado (`Q8_0` GGUF vía Ollama o `llama_cpp_bin/llama-server.exe`), generando `salida_ocr/<codigo>_superficies.png`, `salida_ocr/<codigo>_portal.png` y `salida_ocr/<codigo>_datos.json` dentro de la carpeta de la vivienda.
- `estructurar_vivienda_gemini.py` — Envía cada `*_datos.json` (OCR) junto con el `.txt` de la vivienda a Google AI Studio (`thinking_level="low"`, `response_schema`), leyendo `GEMINI_API_KEY` desde `.env` mediante `python-dotenv` y guardando `salida_gemini/<codigo>_gemini.json`.
- `procesar_plano_solo.py` — Pipeline dedicado para viviendas con **solo plano** (sin HTML ni precio) ubicadas en `html_entrada/<ZONA>/<PROMOCIÓN>/plano-solo/`. Ejecuta `extraer_planos_glm.py`, llama a Gemini con un prompt y `response_schema` paralelos específicos de solo-plano (sin precio y dejando vacíos los campos ausentes) y vuelca los resultados en `APT INFO` sin escribir en `HISTORIAL PRECIOS`.
- `.env` / `.env.example` / `.gitignore` — Gestión segura de la clave `GEMINI_API_KEY` (excluida de Git).
- `models/` — Pesos cuantizados oficiales de `GLM-OCR` (`GLM-OCR-Q8_0.gguf` y `mmproj-GLM-OCR-Q8_0.gguf` de `ggml-org/GLM-OCR-GGUF`).
- `llama_cpp_bin/` — Binarios oficiales de `llama.cpp` para Windows CPU x64 (`llama-server.exe` y DLLs con selección dinámica de CPU/AVX2).
- `html_entrada/` — Carpeta donde el usuario deposita manualmente los archivos `.html` descargados de Idealista (p. ej. `morelia.html`, `cavidel.html`) y donde se crean las subcarpetas de salida (`html_entrada/<nombre_sin_extension>/`).
- `logs/procesar_html.log` — Registro de ejecución del script.
- `.venv/` — Entorno virtual de Python en Windows.
- `obra_nueva.xlsx` — Excel de salida (hoja `APT INFO`) donde `procesar_html.py` añade una fila por vivienda rellenando únicamente las columnas con datos del JSON de Gemini (`PORTAL`, `ALTURA`, `LETRA`, `HAB`, `GARAJES`, `SUP_CONST`, `SUP_ÚTIL_VIV`, `SUP_ÚTIL_TERR_JARD`, `PRECIO BRUTO`, `DUPLEX`) y dejando el resto vacías.
- `PLURIFAMILIARES - ESTUDIO DE MERCADO 2025.xlsx` — Archivo Excel modelo de referencia.

---

## Cómo funcionan los planos en el HTML de Idealista

En las páginas guardadas de Idealista:
1. El contenedor DOM `<div class="plans-container">` aparece **vacío**, porque la galería se renderiza dinámicamente con JavaScript.
2. Los datos reales de imágenes y planos están embebidos en el objeto JavaScript `var adMultimediasInfo = { ... }`, repartidos en listas como:
   - `plans: [...]` (resolución completa `WEB_DETAIL`, **fuente prioritaria**)
   - `fullScreenGalleryPics: [...]`
   - `verticalGalleryPics: [...]`
   - `mainPic: {...}` (suele usar `WEB_DETAIL_TOP`, versión cabecera)
3. Cada objeto multimedia tiene campos como:
   - `isPlan`: `true` / `false`
   - `multimediaId`: identificador numérico único de la imagen
   - `imageDataService`: URL de la imagen `.jpg` en el CDN (`https://img4.idealista.com/...`)
   - `imageDataServiceWebp`: URL equivalente en `.webp`
   - `title`: descripción generada por Idealista.
4. **Regla de filtrado actual:**
   - Solo se descargan los planos cuyo campo `title` contiene **`"Imagen Plano de piso"`** (se descartan los planos generales de edificio/promoción con `"Imagen Plano de promoción"`).
   - Puede haber **más de un plano de piso** en un mismo HTML; se descargan todos.
   - Se deduplica por `multimediaId` (o nombre de archivo en la URL) para evitar descargar la misma imagen repetida por aparecer en varios arrays de `adMultimediasInfo`.

---

## Comportamiento actual de `procesar_html.py`

1. Al arrancar, revisa automáticamente la hoja `PROMOCIONES` del Excel (`obra_nueva.xlsx` o `PLURIFAMILIARES - ESTUDIO DE MERCADO 2025.xlsx`) y crea dentro de `html_entrada/` cualquier carpeta de `ZONA`, subcarpeta de `PROMOCIÓN` y su subcarpeta `plano-solo/` nueva que falte. Al procesar promociones seleccionadas, procesa tanto los `.html`/`.htm` de cada promoción como las imágenes de su carpeta `plano-solo/` (delegando estas últimas en `procesar_plano_solo.py`).
2. Lista todos los archivos `.html` y `.htm` de `html_entrada/` y muestra un menú numerado en consola (con opción `0` para salir).
   - También admite ejecución no interactiva para pruebas: `python procesar_html.py --file morelia.html`.
2. Al elegir un archivo (por ejemplo `morelia.html`):
   - Crea la carpeta `html_entrada/morelia/` si no existe. Si ya existe, revisa su contenido para actualizar solo si hay novedades.
   - Genera o actualiza `html_entrada/<nombre>/<nombre>.txt` en UTF-8 con dos bloques:
     - **Cabecera resumen:** texto plano desde `<p class="sticky-bar-detail-heading txt-body ">` hasta el primer `<div class="close-fullbox-layer">` posterior, cambiando de fila cuando aparecen `</span>` y `<span>` seguidos (y en saltos de párrafo).
     - **Descripción del anuncio:** texto plano dentro de `<div class="adCommentsLanguage expandable is-expandable" data-compressed-max-length="1650"><p>...</p>`, convirtiendo `<br/>` a saltos de línea y decodificando entidades HTML (`html.unescape`) para mostrar correctamente los acentos.
     - Si el `.txt` ya existe y su contenido no ha cambiado, se omite la escritura; si hay diferencias, se actualiza.
   - Extrae todas las URLs únicas de `imageDataService` cuyos objetos tengan `"Imagen Plano de piso"` en `title`.
   - Comprueba si cada plano (por `multimediaId`) ya está descargado en la carpeta; si ya existe y no está vacío lo omite, y solo descarga los planos nuevos con `urllib.request` (`User-Agent` y `Referer: https://www.idealista.com/`) como `plano_01_<multimediaId>.jpg`, `plano_02_<multimediaId>.jpg`, etc.
   - Llama a `extraer_planos_glm.procesar_planos_carpeta(...)` para ejecutar OCR 100 % en CPU sobre cada plano pendiente, guardando los recortes (`*_superficies.png`, `*_portal.png`) y los datos estructurados (`*_datos.json`) en `html_entrada/<nombre>/salida_ocr/`. Si el `*_datos.json` ya existe, lo omite para evitar repetir inferencia.
   - Al finalizar el OCR de cada plano, renombra la imagen original, los recortes y el `_datos.json` usando el código `<portal>-<planta><vivienda>` (ej. `3-1A.jpg`, `3-1A_datos.json`, `7-2E.jpg`), normalizando ordinales (`PRIMERA/O` -> `1`, `SEGUNDA/O` -> `2`, etc.), conservando `BAJO` y formateando áticos con altura como `ÁTICO(4)`. Mantiene `salida_ocr/.planos_manifest.json` para mapear cada `multimediaId` al archivo renombrado y evitar re-descargas en futuras ejecuciones.
   - Llama a `estructurar_vivienda_gemini.procesar_carpeta_gemini(...)` para enviar cada `*_datos.json` junto con `<nombre>.txt` a `gemini-4-hydrogen` (`thinking_level="low"`, `response_schema`), guardando `salida_gemini/<codigo>_gemini.json` (omitiendo llamadas si el JSON ya existe).
   - Vuelca los JSON de `salida_gemini/` en `obra_nueva.xlsx` (hoja `APT INFO`), rellenando únicamente las columnas correspondientes a los datos presentes en el JSON (`PORTAL`, `ALTURA`, `LETRA`, `HAB`, `GARAJES`, `SUP_CONST`, `SUP_ÚTIL_VIV`, `SUP_ÚTIL_TERR_JARD`, `DUPLEX`), dejando el resto de columnas vacías y evitando duplicar filas ya existentes.

---

## Convenciones y entorno técnico

- **Sistema operativo:** Windows (lanzamiento mediante `.bat` con `chcp 65001`).
- **Python:** Usar `.venv\Scripts\python.exe` (100 % CPU, sin PyTorch, TensorFlow, PaddlePaddle ni CUDA). Paquetes clave: `pillow`, `numpy`, `requests`, `rapidocr-onnxruntime`, `huggingface-hub`.
- **Motor GLM-OCR:** Si Ollama está instalado y tiene `glm-ocr`, se usa automáticamente; si no, se levanta `llama_cpp_bin/llama-server.exe` en CPU (AVX2) con los GGUF locales en `models/`.
- **Codificación:** Leer archivos HTML con `encoding="utf-8", errors="replace"` y escribir `.txt`/`.json` en UTF-8.
- **Integridad de datos:** Nunca inventar datos que no figuren explícitamente en el HTML o en los planos.

---

## Flujo obligatorio tras cada cambio (Git + Instalador)

Cada vez que se realice y verifique un cambio en el proyecto, se deben completar **siempre** estos dos pasos:

1. **Actualizar el instalador offline (`installer/output/Setup_AutoIdealista.exe`):**
   - Incrementar `#define MyAppVersion` en `installer/AutoIdealista.iss` y comprobar que cualquier archivo nuevo necesario esté incluido en `[Files]`.
   - Si cambió `requirements.txt` o no existe `build/portable_python/`, regenerar primero el runtime portable con `.venv\Scripts\python.exe build_portable_runtime.py`.
   - Compilar `installer/AutoIdealista.iss` con Inno Setup 6 (`ISCC.exe "installer\AutoIdealista.iss"`, por ejemplo en `%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe`).
   - Si `PLURIFAMILIARES - ESTUDIO DE MERCADO 2025.xlsx` está abierto en Excel/LibreOffice y bloquea la compilación, avisar al usuario para cerrarlo y reintentar.
2. **Commit y push en Git (`origin main`):**
   - Revisar `git status` y añadir los archivos del cambio (respetando `.gitignore`; nunca incluir `.env`, `config.json`, archivos `.xlsx`, `installer/output/` ni temporales/locks).
   - Hacer `git commit -m "<mensaje descriptivo>"` y `git push origin main` para que las instalaciones en otros equipos reciban la actualización inmediatamente al usar el actualizador integrado (`actualizador_git.py`).
