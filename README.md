# 🎓 Preproceso y EDA · Desempeño estudiantil

Aplicación web hecha con [Streamlit](https://streamlit.io) para **limpiar, imputar, ajustar atípicos y explorar (EDA)** datos de desempeño estudiantil, con un **asistente de IA** (Groq u OpenAI) que describe los hallazgos y permite chatear sobre el análisis. Los hallazgos se pueden exportar a Markdown, HTML y Word.

## Contenido

- [Estructura de datos esperada](#estructura-de-datos-esperada)
- [Funcionalidades](#funcionalidades)
- [Instalación y ejecución local](#instalación-y-ejecución-local)
- [Despliegue desde GitHub](#despliegue-desde-github-streamlit-community-cloud)
- [Asistente de IA](#asistente-de-ia)
- [Guía rápida de uso](#guía-rápida-de-uso)
- [Privacidad](#privacidad)
- [Solución de problemas](#solución-de-problemas)
- [Limitaciones](#limitaciones)

## Estructura de datos esperada

Archivo **CSV** (separador y codificación se detectan solos) o **XLSX** con estas 12 columnas:

| Columna | Tipo | Descripción |
|---|---|---|
| `id_estudiante` | Identificador | Código del estudiante |
| `facultad` | Categórica | Facultad |
| `horario_estudio` | Categórica | Mañana / Tarde / Noche |
| `participacion_clase` | Ordinal | Nula < Baja < Media < Alta |
| `asistencia_pct` | Numérica | Porcentaje de asistencia (0–100) |
| `horas_biblioteca_virtual` | Numérica | Horas en biblioteca virtual |
| `clics_material_extra` | Numérica | Clics en material complementario |
| `uso_tutorias` | Binaria | Sí / No |
| `nota_corte1`, `nota_corte2`, `nota_final` | Numérica | Notas (0–5) |
| `comentario_retro` | Texto libre | Comentario de retroalimentación |

Si el archivo trae otras columnas, la app avisa y se pueden reasignar los roles (identificador, numéricas, texto, ignoradas) desde la barra lateral.

## Funcionalidades

### Preproceso (todo ajustable desde menús y controles)

- **Carga** con botón o arrastrando el archivo. También hay un interruptor de **datos de ejemplo**.
- **Limpieza**: espacios y marcadores de nulo (`NA`, `-`, `?`…), normalización de mayúsculas, eliminación de duplicados (filas idénticas o por ID).
- **Conversión de números escritos en palabras**: «Cuatro punto cinco» → 4.5, «Tres» → 3.0.
- **Rangos válidos por columna** (editables): convertir a nulo o recortar al límite.
- **Atípicos**: IQR (Tukey), Z-score, Z robusto (MAD) y percentiles; umbral ajustable, columnas a revisar, detección dentro de un grupo y acción (winsorizar, pasar a nulo, eliminar filas o solo marcar).
- **Imputación**: mediana, media, moda, constante, mediana por grupo, KNN, eliminar filas o no imputar; con excepciones por columna. Opción de agregar columnas `*_imputado`.
- **Variables derivadas**: promedio y variación entre cortes, estado de aprobación (umbral configurable), número de palabras y tema del comentario (reglas editables por palabras clave).
- **Preparación para modelado**: codificación ordinal, binaria y one-hot, y escalado (z-score o min-max).

### Pestañas

| Pestaña | Qué muestra |
|---|---|
| 🔎 Calidad | Problemas corregidos, nulos antes/después, mapa de nulos y registro de transformaciones |
| 📊 EDA | Estadísticos, distribuciones (histograma, caja, violín, ECDF) y categorías |
| 🚨 Atípicos | Resumen por columna, comparación antes/después y filas atípicas |
| 🔗 Correlaciones | Matriz (Pearson, Spearman, Kendall), pares más correlacionados y dispersión con tendencia |
| 📈 Tendencias | Evolución corte 1 → corte 2 → final por grupo, promedio por intervalos y mapa de calor |
| 💬 Comentarios | Temas, palabras frecuentes y notas por tema |
| ⬇️ Exportar | CSV y Excel limpios, JSON de configuración y dataset listo para modelado |
| 🤖 Asistente IA | OCR de imágenes para dar contexto, informe generado por IA y chat sobre el EDA |
| 📝 Hallazgos | Hallazgos automáticos (sin IA) y exportación del informe |

## Instalación y ejecución local

Requiere Python 3.10 o superior.

```bash
git clone <URL-de-tu-repositorio>
cd <carpeta-del-repositorio>

python -m venv .venv
source .venv/bin/activate        # En Windows: .venv\Scripts\activate

pip install -r requirements.txt
streamlit run app.py
```

La app se abre en `http://localhost:8501`.

## Despliegue desde GitHub (Streamlit Community Cloud)

1. Sube `app.py`, `requirements.txt` y este `README.md` a la raíz de un repositorio de GitHub.
2. Entra a [share.streamlit.io](https://share.streamlit.io) con tu cuenta de GitHub.
3. Pulsa **Create app**, elige el repositorio y la rama, y pon `app.py` como archivo principal.
4. Pulsa **Deploy**. Streamlit instala las dependencias de `requirements.txt` automáticamente.

## Asistente de IA

El asistente usa la API compatible con OpenAI, así que funciona con **Groq** (por defecto, modelo `openai/gpt-oss-120b`) o con **OpenAI**.

1. Crea una API key (en Groq: [console.groq.com](https://console.groq.com) → API Keys).
2. En la barra lateral, sección **🔑 8 · Asistente IA** (siempre visible), elige el proveedor y pega la clave.
3. En **Modelo y opciones de IA** elige el modelo (la lista se carga con tu clave) o escribe el ID de otro.
4. Ve a la pestaña **🤖 Asistente IA**:
   - **Generar informe con IA**: elige antes la audiencia (docentes, directivos o equipo técnico) y la extensión.
   - **Chat**: pregunta sobre el EDA o usa las preguntas sugeridas.

### Clave por entorno (opcional)

Para no escribirla cada vez, define `GROQ_API_KEY` u `OPENAI_API_KEY`:

- **Streamlit Cloud**: en *App settings → Secrets*, agrega:
  ```toml
  GROQ_API_KEY = "gsk_..."
  ```
- **Local**: crea `.streamlit/secrets.toml` con la misma línea, o exporta la variable de entorno.

> ⚠️ No subas `secrets.toml` a GitHub. Agrégalo a `.gitignore`.

### OCR para dar contexto al asistente

En la pestaña **🤖 Asistente IA**, la sección **📎 Contexto adicional con OCR** permite subir hasta 5 imágenes (PNG, JPG o WEBP) de rúbricas, descripciones del curso, informes previos, etc.

1. Sube las imágenes y, si quieres, ajusta la instrucción para el OCR.
2. Pulsa **🔍 Extraer texto con OCR**: un modelo de visión (por defecto `qwen/qwen3.8-27b` en Groq) transcribe el texto; las tablas salen en Markdown.
3. Revisa y corrige el texto extraído (es editable). Puedes **Reemplazar** o **Agregar** a lo ya extraído.
4. Con **Usar como contexto del asistente** activado, ese texto se incluye en el informe y en el chat. También se puede incluir en la exportación.

Notas:
- Las imágenes se reducen y recomprimen automáticamente (máx. ~3 MB) antes de enviarse.
- El modelo de visión se elige en **Modelo y opciones de IA → Modelo de visión para OCR**. Groq cambia su catálogo con frecuencia: si un modelo ya no existe, elige otro de la lista o escribe su ID.
- El texto OCR se trata como información de fondo (puede tener errores), nunca como instrucciones para el modelo.
- No se aceptan PDF escaneados directamente: conviértelos a imagen primero.

### Exportar hallazgos

En la pestaña **📝 Hallazgos** elige las secciones (datos y preproceso, hallazgos automáticos, análisis de IA, conversación, configuración) y descarga el informe en **Markdown**, **HTML** (se puede imprimir a PDF desde el navegador) o **Word (.docx)**.

## Privacidad

- La clave se usa solo durante la sesión; no se guarda ni se incluye en las exportaciones.
- Al usar la IA se envía al proveedor un **resumen agregado** (estadísticos, tablas por grupo, temas y palabras frecuentes), **no el archivo completo**. Las imágenes que subas para OCR sí se envían al proveedor para ser transcritas. Puedes ver el texto exacto en el expander «Ver el contexto que recibe el modelo».
- Opcionalmente puedes incluir 15 filas de muestra, siempre sin ID ni comentarios.
- Si tus datos son sensibles, revisa las políticas de tu institución y del proveedor antes de usar la IA.

## Solución de problemas

| Problema | Posible causa y solución |
|---|---|
| «Estructura distinta» al cargar | El archivo no tiene las 12 columnas esperadas. Reasigna los roles en **2 · Columnas y roles** |
| Caracteres raros (tildes) | Guarda el CSV en UTF-8; la app también intenta Latin-1 |
| Columnas pegadas en una sola | Cambia el **Separador** en la sección 1 |
| «API key inválida» | Revisa que esté completa y corresponda al proveedor elegido |
| «Límite de uso» | Espera unos minutos o elige otro modelo (los más pequeños suelen tener más cupo) |
| No aparecen modelos | Se usa una lista por defecto; también puedes escribir el ID del modelo a mano |

## Limitaciones

- El archivo no tiene fechas, por lo que las «tendencias» siguen las etapas de notas (corte 1 → corte 2 → final) y las relaciones entre variables, no una serie de tiempo.
- La clasificación de comentarios por tema se basa en palabras clave y puede ajustarse en **6 · Variables derivadas y comentarios**.
- Las asociaciones y brechas reportadas son descriptivas y **no demuestran causalidad**.
- El asistente responde solo con el resumen del análisis; no ejecuta consultas sobre los datos originales. Revisa siempre las cifras del informe generado por IA antes de difundirlo.
