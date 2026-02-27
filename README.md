# txt2latex.py — Generador de reportes PDF de evaluaciones de agentes

Convierte un archivo Excel/CSV de evaluaciones junto con `instrucciones` e `informacion` en un documento LaTeX y lo compila a PDF.

---

## Requisitos

- **Python 3.10+**
- **requests** — para compilación remota del PDF
- **openpyxl** — para leer archivos Excel (.xlsx, .xls)

```bash
pip install requests openpyxl
```

---

## Estructura del proyecto

La carpeta del proyecto debe contener uno o más folders de entrada con formato `input_BOTNAME`.

Cada `input_BOTNAME` debe contener:

| Archivo | Descripción |
|---------|-------------|
| `instrucciones_BOTNAME.txt` | Instrucciones o contexto del sistema del agente evaluado |
| `informacion_BOTNAME.txt` | Metadatos del reporte (evaluador, agente, modelo, etc.) |
| `evaluacionesCS_BOTNAME.csv` | CSV crudo de entrada (con posible texto corrupto) |
| `evaluaciones_BOTNAME.csv` | CSV corregido (se genera con `corrector.py`) |

Ejemplo:

- `input_LSAR_Carbot/instrucciones_LSAR_Carbot.txt`
- `input_LSAR_Carbot/informacion_LSAR_Carbot.txt`
- `input_LSAR_Carbot/evaluacionesCS_LSAR_Carbot.csv`

---

## Uso

```bash
python txt2latex.py [carpeta_proyecto] [input_folder]
```

- `carpeta_proyecto` — ruta al directorio del proyecto. Si se omite, se usa el directorio actual.
- `input_folder` — folder `input_BOTNAME` específico. Si se omite, se usa automáticamente si solo existe uno.

## Pipeline recomendado (corrector + reporte)

Para procesar un bot específico (`input_BOTNAME`) en dos pasos:

```bash
python convert.py [carpeta_proyecto] [input_folder]
```

Este comando:
- ejecuta `corrector.py` con `evaluacionesCS_BOTNAME.csv` como entrada
- genera `evaluaciones_BOTNAME.csv` como salida corregida
- ejecuta `txt2latex.py` usando el `input_folder` indicado

**Salida:** el script crea la carpeta `output/` y genera:

- `output/{Agente}_{Evaluador}_evaluaciones.tex`
- `output/{Agente}_{Evaluador}_evaluaciones.pdf`

Ejemplo: `output/LSAR_Carbot_Alejandro_Morera_Alvarez_evaluaciones.pdf`

### Ejemplo real (LSAR Carbot)

```bash
python convert.py . input_LSAR_Carbot
```

---

## Referencia de informacion.txt

Formato: `Clave: Valor` por línea. Las claves se reconocen sin importar mayúsculas ni acentos.

| Campo | Obligatorio | Descripción |
|-------|-------------|-------------|
| Evaluador | Sí | Nombre del evaluador |
| Agente | Sí | Nombre del agente evaluado |
| Modelo | Sí | Modelo de lenguaje utilizado |
| Conocimiento | Sí | Base de conocimiento o documentos usados |
| Búsqueda Web | Sí | `sí` o `no` — indica si la búsqueda web está habilitada |
| Conocimiento General | Sí | `sí` o `no` — indica si el conocimiento general está habilitado |
| Orquestación | No | Descripción de la orquestación (si aplica) |
| Herramientas | No | Herramientas configuradas (si aplica) |
| Fase de Prueba | No | Subtítulo en la portada. Valores típicos: Unitarias, SIT, UAT |
| Criterios de Aprobación | No | Lista separada por comas; se renderiza como lista con viñetas después de Parámetros adicionales |
| Pruebas | No | Lista separada por comas; genera la sección "Pruebas Aplicadas" |
| KPIs | No | Lista separada por comas; genera la sección "KPIs de Calidad y Reporteo" |

**Aliases aceptados** (ejemplos): `Fase`, `Criterios`, `Criterios de Aprovación`, `KPI` (para KPIs).

---

## Referencia del archivo Excel/CSV

Las columnas se reconocen por **aliases** en español e inglés. El script normaliza encabezados (minúsculas, sin acentos, espacios) y los mapea a nombres internos.

| Nombre interno | Ejemplos de alias aceptados |
|---------------|-----------------------------|
| question | `question`, `pregunta` |
| expectedResult | `expected response`, `expected_response`, `expected result`, `respuesta esperada` |
| retrievedContext | `retrieved context`, `retrieved_context`, `contexto recuperado` |
| generatorModel | `generator model`, `generator_model`, `modelo generador` |
| testMethodType | `testing method`, `test method`, `testing_method`, `test method type`, `método de prueba` |
| passingScore | `passing score`, `passing_score`, `puntuación de aprobación`, `puntuacion de aprobacion` |
| actualResponse | `the agent's response`, `agent's response`, `agent response`, `actual_response`, `respuesta del agente` |
| result | `result`, `resultado` |
| explanation | `analysis`, `explanation`, `análisis`, `analisis`, `explicación`, `explicacion` |

La columna **question** es obligatoria. Las demás son opcionales.

---

## Compilación del PDF

El script sigue este flujo:

1. **ytotech API** — envía el LaTeX a `https://latex.ytotech.com/builds/sync` y descarga el PDF.
2. **pdflatex local** — si la API falla, intenta compilar con `pdflatex` instalado en el sistema.
3. **Solo .tex** — si ambos fallan, se deja únicamente el archivo `.tex` para compilación manual.

Para compilación local sin internet, instala TeX Live, MiKTeX o MacTeX.

---

## Ejemplo mínimo de informacion.txt

```
Evaluador: Alejandro Morera Alvarez

Agente: LSAR (Carbot)

Modelo: GPT-4.1

Conocimiento: Ley de SAR

Búsqueda Web: no

Conocimiento General: no

Orquestación: no

Herramientas: no

Fase de Prueba: Unitarias

Criterios de Aprobación: Al menos 95% de casos pasaron, Cero defectos S1/S2 abiertos

Pruebas: Robustez conversacional, Alucinación, Contención y guardrails

KPIs: Tasa de ejecución, Tasa de éxito, Densidad de defectos
```

---

## Notas

- Los campos opcionales (**Fase de Prueba**, **Criterios de Aprobación**, **Pruebas**, **KPIs**) se omiten del PDF si se dejan vacíos. El script es retrocompatible con archivos `informacion.txt` antiguos que no incluyen estos campos.
- Si hay varios `input_*`, debes indicar el `input_folder` explícitamente en el comando.
- Si hay varios archivos `.csv/.xlsx/.xls` dentro del mismo `input_*`, se usa el primero encontrado (se muestra una advertencia).
- El archivo CSV se intenta leer con codificaciones UTF-8, UTF-8-sig, CP1252 y Latin-1.
