# Guía de Instalación y Uso — Auto-Idealista

**Manual completo paso a paso (sin conocimientos previos de informática)**

---

## ¿Qué es Auto-Idealista y qué hace por ti?

**Auto-Idealista** es una herramienta para Windows que te ahorra copiar datos a mano desde los anuncios de obra nueva de **Idealista** a tu hoja de Excel de Estudio de Mercado.

Con solo guardar la página web del anuncio y pulsar un botón, el programa:

1. Extrae la descripción y los datos del anuncio de Idealista.
2. Descarga y lee automáticamente los **planos de vivienda** (superficies, portal, planta, letra, dormitorios, terrazas, garajes, dúplex, etc.).
3. Ordena los datos con ayuda de la inteligencia artificial de **Google Gemini**.
4. Rellena automáticamente las pestañas **`APT INFO`** e **`HISTORIAL PRECIOS`** de tu archivo Excel, **sin borrar ni estropear** tus gráficos, fórmulas ni el Dashboard.

> **¿Qué necesitas antes de empezar?**
> - Un ordenador con **Windows 10 o Windows 11**.
> - **Conexión a internet** (para descargar los anuncios de Idealista, consultar Google Gemini y actualizar el programa).
> - Una **cuenta gratuita de Google (Gmail)** para obtener tu clave personal de Google Gemini.

---

## Paso 1: Cómo obtener tu clave API de Google Gemini

Para que Auto-Idealista pueda interpretar y ordenar los datos de cada vivienda necesita una **clave API** de Google. Piensa en ella como una **llave personal gratuita** que identifica tu cuenta ante Google.

Solo tienes que sacarla **una vez** siguiendo estos pasos:

1. Abre tu navegador de internet (**Google Chrome** o **Microsoft Edge**).
2. Escribe en la barra de direcciones (o haz clic aquí):
   **`https://aistudio.google.com/apikey`**
3. Inicia sesión con tu cuenta de **Google (Gmail)** y tu contraseña habitual.
4. Si es la primera vez que entras en Google AI Studio, te pedirá aceptar las condiciones de uso: marca las casillas y pulsa **Continuar / Aceptar**.
5. Pulsa el botón azul **`Crear clave de API`** (*Create API key*).
   - Si te pregunta en qué proyecto crearla, elige la opción por defecto (o pulsa *Crear clave de API en un proyecto nuevo*).
6. Aparecerá un código largo de letras y números que empieza por **`AIza...`** (por ejemplo: `AIzaSyB...`).
7. Pulsa el botón **Copiar** que aparece al lado del código.

> **Consejo de seguridad:** Tu clave API es personal. No la envíes por correo ni la compartas públicamente. Auto-Idealista la guarda únicamente en un archivo privado (`.env`) dentro de tu propio ordenador.

---

## Paso 2: Cómo instalar Auto-Idealista

El archivo instalador se llama **`Setup_AutoIdealista.exe`**. Ya incluye todo lo necesario (Python y los modelos locales de lectura de planos), así que no tendrás que instalar ningún otro programa adicional.

### 2.1. Abrir el instalador

1. Haz **doble clic** sobre **`Setup_AutoIdealista.exe`**.
2. **¿Te aparece una ventana azul de Windows diciendo *"Windows protegió su PC"*?**
   Es completamente normal en programas internos que no se descargan desde la tienda de Microsoft. Para continuar:
   - Haz clic en el texto subrayado **`Más información`**.
   - Después pulsa el botón **`Ejecutar de todas formas`**.
3. **Acceso rápido a esta guía desde el instalador:** en la parte inferior izquierda del asistente verás siempre el botón **`Abrir Guía (PDF)`**. Puedes pulsarlo en cualquier momento (incluso antes de instalar) para consultar estos pasos.

### 2.2. Recorrer las pantallas del asistente

Sigue los pasos pulsando **`Siguiente`**:

| Pantalla del instalador | Qué debes hacer |
| :--- | :--- |
| **1. Bienvenida y carpeta de instalación** | Deja la carpeta que aparece por defecto y pulsa **Siguiente**. *(No necesita permisos de administrador).* |
| **2. Accesos directos** | Deja marcada la casilla **"Crear un acceso directo en el Escritorio"** para encontrar el programa fácilmente. |
| **3. Configuración de Google Gemini API** | Haz clic en el recuadro **`GEMINI_API_KEY:`** y pega la clave `AIza...` del Paso 1 pulsando **`Ctrl + V`** (o clic derecho → *Pegar*).<br>*Si ya tenías el programa instalado y solo estás actualizándolo, déjalo vacío para conservar tu clave actual.* |
| **4. Archivo Excel de Estudio de Mercado** | **• Si ya tienes tu propio archivo Excel** (`PLURIFAMILIARES - ESTUDIO DE MERCADO 2025.xlsx`): pulsa **`Examinar...`**, búscalo en tu ordenador y selecciónalo.<br>**• Si no tienes ninguno todavía:** déjalo vacío; el instalador creará una copia lista para usar automáticamente. |
| **5. Carpeta de promociones** | Elige dónde quieres guardar las carpetas de zonas, promociones y los archivos `.html` descargados *(por defecto en tu Escritorio: `promociones auto-idealista`)*. Podrás cambiar esta ubicación en cualquier momento desde la app. |
| **6. Instalar** | Pulsa **`Instalar`** y espera unos momentos mientras se copian los archivos. |
| **7. Finalizar** | Al terminar verás dos opciones: abrir **Auto-Idealista** y/o abrir esta **Guía de uso (PDF)**. Pulsa **`Finalizar`**. |

### 2.3. ¿Qué carpeta crea el instalador en tu Escritorio?

Al finalizar la instalación, Auto-Idealista crea automáticamente en tu **Escritorio** una carpeta llamada:

**`promociones auto-idealista`**

Dentro de esa carpeta encontrarás creadas automáticamente **todas las carpetas de Zonas** y, dentro de cada zona, **las subcarpetas de cada Promoción** que figuren en tu Excel. Ahí es donde guardarás los anuncios descargados de Idealista.

---

## Paso 3: Cómo descargar los HTML de Idealista y dónde guardarlos

Auto-Idealista trabaja con las páginas web de Idealista que tú guardas en tu ordenador (archivos `.html`). No necesitas instalar extensiones ni usar programas raros: se hace directamente desde Chrome o Edge.

### 3.1. Qué página debes abrir en Idealista

1. Entra en **Idealista** con tu navegador (**Chrome** o **Edge**).
2. Abre la **ficha concreta del anuncio** de la vivienda o promoción de obra nueva que quieres analizar.
3. Espera un par de segundos a que la página termine de cargar por completo (verás el precio, la descripción y la galería de fotos/planos).

> **Importante:** Guarda la página de **cada anuncio concreto** (no la lista general de resultados de búsqueda). Si una promoción tiene varios anuncios distintos en Idealista, repite el proceso para cada uno y guarda todos sus `.html` dentro de la misma carpeta de la promoción.

### 3.2. Con qué comando se guarda el archivo HTML

Con la página del anuncio abierta en tu navegador:

- **Atajo de teclado (el método más rápido):** pulsa a la vez **`Ctrl + S`**
  *(Mantén pulsada la tecla **`Ctrl`** —esquina inferior izquierda del teclado— y sin soltarla pulsa la tecla **`S`**).*
- **Alternativa con el ratón:** haz **clic derecho** sobre cualquier zona blanca de la página (fuera de una foto) y elige **`Guardar como...`**.

### 3.3. Dónde guardarlo y con qué opciones

Se abrirá la ventana de Windows **"Guardar como"**. Haz exactamente estos 3 pasos:

1. **Elige la carpeta correcta:**
   Navega hasta tu **Escritorio** → abre **`promociones auto-idealista`** → abre la carpeta de la **ZONA** → abre la carpeta de la **PROMOCIÓN**.

   ```text
   Escritorio
    └── promociones auto-idealista
         └── <ZONA>                (por ejemplo: MADRID, VALENCIA, MÁLAGA...)
              └── <PROMOCIÓN>      (por ejemplo: RESIDENCIAL MORELIA)
                   ├── anuncio_1.html   <-- Anuncios HTML completos de Idealista
                   └── plano-solo/      <-- Imágenes de planos sueltos (sin HTML ni precio)
   ```

   > **Truco para no equivocarte de carpeta:** si tienes Auto-Idealista abierto, al lado de cada promoción verás el icono de carpeta **`📂`**. Si haces clic en él, Windows te abre directamente la carpeta exacta de esa promoción.

2. **Pon un nombre sencillo al archivo:**
   En el campo **Nombre**, escribe un nombre corto y fácil de identificar (por ejemplo: `morelia_piso1.html` o `vivienda_a.html`). Evita símbolos raros como `/ \ : * ? " < > |`.
3. **Comprueba el campo "Tipo":**
   Deja seleccionada **`Página web, completa`** (o **`Página web, solo HTML`**; ambas funcionan perfectamente).
   - *Nota:* si guardas como *"Página web, completa"*, Windows creará también una carpetita acabada en `_archivos` o `_files` junto al `.html`. No hace falta tocarla ni borrarla.
4. Pulsa **`Guardar`**.

> **¿Cómo sabe el programa la fecha del precio?**
> Auto-Idealista lee automáticamente la **fecha en la que guardaste el archivo HTML** y la anota en la pestaña **`HISTORIAL PRECIOS`** de tu Excel. Por eso conviene guardar los HTML el mismo día en que revisas los precios.

> **¿Tienes viviendas de las que solo dispones del plano (sin anuncio HTML ni precio)?**
> Dentro de cada carpeta de promoción encontrarás una subcarpeta llamada **`plano-solo`**. Copia ahí las imágenes de los planos (`.jpg`, `.png` o `.webp`). Al procesar la promoción, Auto-Idealista analizará esos planos mediante OCR + Gemini (sin precio), rellenará en **`APT INFO`** los datos que figuren en el plano (portal, planta, letra, dormitorios, superficies, etc.), dejará vacíos los campos que falten y **no añadirá ningún registro en `HISTORIAL PRECIOS`**.

---

## Paso 4: Cómo usar Auto-Idealista paso a paso

> **REGLA DE ORO ANTES DE EMPEZAR:**
> **Cierra el archivo Excel** (tanto si usas Microsoft Excel como LibreOffice Calc) antes de pulsar *Procesar seleccionadas* o *+ Añadir promoción*. Si el Excel está abierto en pantalla, Windows impide que el programa escriba los datos nuevos.

### 4.1. Abrir el programa y entender la pantalla principal

Haz doble clic en el acceso directo **`Auto-Idealista`** de tu Escritorio (o búscalo en el Menú Inicio). Verás una ventana dividida en tres partes:

#### Barra superior (botones de herramientas)
- **`📖 Guía (PDF)`** — Abre este manual en cualquier momento.
- **`⬇ Actualizar app`** — Busca e instala mejoras nuevas del programa con un solo clic.
- **`⚙ Configuración`** — Muestra **`✓`** en verde cuando el Excel y la clave API están listos, o **`(!)`** en naranja si falta configurar algo.
- **`↻ Actualizar`** — Vuelve a leer tus carpetas por si acabas de guardar nuevos archivos HTML mientras el programa estaba abierto.
- **`+ Añadir promoción`** — Crea una promoción nueva en tu Excel y su carpeta correspondiente automáticamente.

#### Panel izquierdo: `1. ZONAS`
- Muestra todas las zonas de tu Excel.
- Marca con un clic las zonas en las que quieres trabajar.
- Las zonas que ya tienen archivos `.html` listos muestran una **etiqueta verde** (por ejemplo: `2 prom. · 3 HTML`).
- Puedes usar los botones rápidos **`Todas`** y **`Ninguna`**, y en la barra de ubicación de la carpeta los botones **`📂 Abrir`** (abre la carpeta en Windows) y **`Cambiar ubicación...`** (para mover o cambiar en un clic dónde se guardan las carpetas de promociones en tu equipo).

#### Panel derecho: `2. PROMOCIONES`
- Muestra las promociones de las zonas que hayas marcado a la izquierda.
- Usa el cuadro **`Filtrar:`** para escribir parte del nombre y encontrar una promoción al instante.
- Pulsa **`Solo con archivos`** para marcar automáticamente todas las promociones que tienen archivos HTML o imágenes en `plano-solo` listos para procesar.
- El icono **`📂`** al lado de cada promoción abre su carpeta en Windows para ver o guardar sus HTML.

### 4.2. Procesar los anuncios y rellenar el Excel

1. Marca una o varias **zonas** (izquierda).
2. Marca una o varias **promociones** que tengan archivos HTML (derecha).
3. Pulsa el botón azul de abajo a la derecha: **`Procesar seleccionadas ▶`**.
4. Se abrirá la ventana **Progreso de ejecución** con una barra de avance y un registro en tiempo real:
   - Descarga los planos de piso incluidos en cada anuncio.
   - Lee las superficies y datos de cada plano con OCR local *(es normal que cada plano tarde entre 15 y 60 segundos según el ordenador)*.
   - Envía la información a Google Gemini para estructurarla.
   - Revisa promoción, portal, altura, letra y código de cada vivienda para **no repetir nunca viviendas ya existentes en `APT INFO`**. Si una vivienda ya existía y su **precio ha cambiado**, añade únicamente el nuevo precio en **`HISTORIAL PRECIOS`** (sin duplicarla en `APT INFO` ni repetir precios sin cambios).
5. Cuando el mensaje superior muestre **"Procesamiento completado correctamente"**, pulsa **`Abrir Excel`** para revisar el resultado.

### 4.3. Cómo añadir una promoción nueva que no está en el Excel

Si encuentras en Idealista una promoción nueva que todavía no aparece en la lista:

1. Asegúrate de tener el **Excel cerrado**.
2. Pulsa el botón verde **`+ Añadir promoción`** (arriba a la derecha).
3. Selecciona la **Zona** en el desplegable.
4. Escribe el **Nombre de la promoción**.
5. Verás una vista previa del código que se le asignará (por ejemplo `Z01.15`) y de la carpeta que se creará.
6. Pulsa **`Guardar en Excel y crear carpeta`**.
7. El programa añadirá la fila en la pestaña `PROMOCIONES` del Excel, creará la carpeta en tu Escritorio y te preguntará si quieres abrirla en ese mismo momento para guardar sus archivos `.html`.

---

## Paso 5: Configuración — Excel, Carpeta de promociones, Clave API y Modelo de Google

Desde el botón **`⚙ Configuración`** (en la barra superior del programa) puedes cambiar en cualquier momento los 4 ajustes principales:

### 5.1. Cambiar el archivo Excel de trabajo
En la **Sección 1 (Archivo Excel de Estudio de Mercado)**:
- Pulsa **`Buscar Excel...`** para elegir otro archivo `.xlsx` de tu ordenador (debe contener las pestañas `PROMOCIONES`, `APT INFO` e `HISTORIAL PRECIOS`).
- O pulsa **`Crear copia por defecto aquí`** si quieres generar una copia nueva y limpia desde la plantilla.

### 5.2. Cambiar la ubicación de las carpetas de promociones en tu equipo
Puedes mover o cambiar la carpeta donde se guardan todas las zonas, promociones y archivos `.html` de dos formas muy rápidas:
- **Desde la pantalla principal (1 clic):** en el panel izquierdo (`1. ZONAS`), pulsa el botón **`Cambiar ubicación...`**, elige la nueva carpeta en tu ordenador y decide si quieres **mover automáticamente** tus carpetas/HTML actuales a esa ubicación o empezar con carpetas vacías en la nueva ruta.
- **Desde `⚙ Configuración`:** en la **Sección 2 (Carpeta de promociones en este equipo)**, pulsa **`Cambiar carpeta...`**, deja marcada la casilla *"Mover las carpetas y HTML actuales a la nueva ubicación"* si quieres trasladar tus archivos, y pulsa **`Guardar configuración`**.

### 5.3. Cambiar o actualizar tu clave API de Google Gemini
En la **Sección 3 (Clave API de Google Gemini)**:
- Haz clic en el enlace azul de Google AI Studio si necesitas crear una clave nueva.
- Borra la clave anterior, pega la nueva con **`Ctrl + V`** (puedes marcar **`Mostrar clave`** para comprobar que se pegó bien) y pulsa **`Guardar configuración`**.

### 5.4. Cómo actualizar el nombre del modelo de Google Gemini

De vez en cuando, Google publica versiones nuevas de su inteligencia artificial Gemini y retira los modelos antiguos (por ejemplo, cambia un modelo antiguo por uno más reciente). Si eso ocurre, **no necesitas reinstalar el programa ni tocar archivos técnicos**: puedes actualizar el nombre del modelo de dos formas muy sencillas.

#### Forma A — Automáticamente cuando aparece un aviso al procesar
Si estás procesando promociones y Google indica que el modelo configurado ya no existe, Auto-Idealista se pausará y te mostrará una ventana de alerta titulada **"Modelo de Google Gemini no disponible"**:

1. Haz clic en el **enlace azul** que aparece en la ventana:
   **`https://ai.google.dev/gemini-api/docs/models`**
2. Se abrirá la página oficial de Google en tu navegador. Busca uno de los modelos Gemini vigentes y fíjate en su **código técnico de modelo** (siempre está escrito en minúsculas y con guiones, **sin espacios**):
   - *Ejemplos de códigos válidos:* `gemini-2.5-flash`, `gemini-2.5-pro`, `gemini-3-flash-preview`
   - *Importante:* copia el código con guiones (por ejemplo `gemini-2.5-flash`), **no** el título bonito con espacios (*"Gemini 2.5 Flash"*).
3. Copia ese código, vuelve a la ventana de Auto-Idealista y pégalo en el recuadro del punto 2.
4. Pulsa **`Cambiar modelo y reintentar`**.
5. El programa guardará el nuevo nombre automáticamente y continuará el trabajo donde lo dejó.

#### Forma B — Manualmente en cualquier momento
1. Abre Auto-Idealista y pulsa **`⚙ Configuración`** (arriba a la derecha).
2. Ve a la **Sección 4: Modelo de Google Gemini**.
3. Si no sabes qué nombre poner, haz clic en el enlace azul **`Ver modelos oficiales disponibles`** para consultar el listado oficial de Google.
4. Borra el nombre antiguo en el recuadro y escribe o pega el nuevo código de modelo (en minúsculas y con guiones).
5. Pulsa **`Guardar configuración`**.

---

## Paso 6: Cómo mantener Auto-Idealista siempre actualizado

Cuando se publiquen mejoras, correcciones o novedades del programa, **no necesitas volver a descargar el instalador grande**. Puedes actualizar el programa en pocos segundos:

1. Abre **Auto-Idealista**.
2. Pulsa el botón **`⬇ Actualizar app`** (arriba a la derecha).
3. El programa comprobará automáticamente en internet si existe una versión más nueva:
   - Si ya tienes la última versión, te avisará de que está al día.
   - Si hay una actualización disponible, te mostrará un resumen de los cambios y te preguntará si deseas instalarla.
4. Pulsa **`Sí`**. En unos segundos descargará solo los archivos actualizados (incluida esta guía).
5. Cuando termine, pulsa **`Sí`** para reiniciar Auto-Idealista y aplicar los cambios.

> **Tu información está siempre a salvo:** al usar **`⬇ Actualizar app`** nunca se borra ni se modifica tu archivo Excel, tu clave API, ni las carpetas con tus anuncios HTML.

---

## Solución rápida de problemas frecuentes

| Problema o mensaje | Causa habitual | Cómo solucionarlo |
| :--- | :--- | :--- |
| **"No se puede escribir en el Excel porque está abierto en otro programa"** | Tienes abierto el archivo `.xlsx` en Excel o LibreOffice. | Guarda tus cambios, **cierra completamente Excel/LibreOffice** y vuelve a intentarlo. |
| **"Sin archivos HTML"** al pulsar Procesar | La carpeta de la promoción está vacía o guardaste el HTML en otra carpeta. | Pulsa el icono **`📂`** de la promoción, guarda ahí el archivo `.html` con **`Ctrl + S`** y pulsa **`↻ Actualizar`**. |
| **El proceso parece lento o tarda un rato en un plano** | El programa lee las imágenes de los planos localmente en tu PC sin enviar imágenes pesadas. | Es completamente normal (15–60 segundos por plano). Espera a que termine la barra de progreso sin cerrar la ventana. |
| **Un anuncio no ha descargado ningún plano** | El anuncio de Idealista no tenía un plano de vivienda (`Imagen Plano de piso`), solo fotos o plano del edificio completo. | Comprueba en Idealista si esa vivienda incluye realmente un plano de piso. |
| **Error de clave API o cuota agotada** | La clave `GEMINI_API_KEY` tiene un espacio extra, está mal copiada o ha alcanzado el límite gratuito por minuto. | Abre **`⚙ Configuración`**, comprueba la clave (marcando *Mostrar clave*) o espera 1–2 minutos si has procesado muchos pisos seguidos. |
| **Error de modelo no disponible** | Google ha cambiado o retirado el nombre del modelo Gemini configurado. | Sigue el **Paso 5.3** para consultar el nuevo código en Google y actualizar el nombre del modelo. |

---

## ¿Dónde volver a encontrar esta guía?

Siempre tendrás acceso a este manual desde cualquiera de estos sitios:

1. **Antes o durante la instalación:** botón **`Abrir Guía (PDF)`** en la esquina inferior izquierda del instalador `Setup_AutoIdealista.exe`.
2. **Dentro del programa:** botón **`📖 Guía (PDF)`** en la barra superior de Auto-Idealista.
3. **Menú Inicio de Windows:** carpeta **Auto-Idealista → Guía de uso de Auto-Idealista (PDF)**.
