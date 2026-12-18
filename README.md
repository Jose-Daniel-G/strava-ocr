
# strava-ocr

Pasa capturas de pantalla de Strava a tu Excel de entrenamientos, con OCR 100 % local.

Le das una o varias capturas de una carrera (iPhone, Strava en inglés) y `strava_a_excel.py` lee los datos y actualiza tu libro `Strava_actividades.xlsx`: agrega la actividad y, si batiste una marca, actualiza tus mejores marcas.

## Qué hace

- **Hoja `Running`:** inserta la actividad en su lugar por fecha (la más nueva queda en la fila 2) y ajusta los hipervínculos.
- **Hoja `Best Marks`:** si un mejor esfuerzo (5K, 2 mile, etc.) supera la marca guardada, actualiza la fila de esa distancia con la fecha, el tiempo, la mejora y el mensaje de Strava.
- **No toca el resto del libro:** gráficos, imágenes, fórmulas y formatos quedan intactos, porque el script edita el XML del `.xlsx` en lugar de regrabarlo con openpyxl.
- **Respaldo automático:** antes de escribir crea `<archivo>_respaldo.xlsx`.
- **Todo local:** el OCR corre en tu computador con Tesseract; las capturas no se envían a ningún servicio.

## Qué datos extrae

| Captura de Strava                                | Datos                                                                                                                                   |
| ------------------------------------------------ | --------------------------------------------------------------------------------------------------------------------------------------- |
| Pantalla principal de la actividad               | Nombre, fecha, hora, ubicación, distancia, ritmo promedio, tiempo en movimiento, desnivel, calorías, elevación máxima y PR del mapa |
| Pantalla de resultados (desplazando hacia abajo) | Mejores esfuerzos con tiempo, ritmo y ranking, conteo de logros y parciales (splits) por km                                             |

Con solo la primera captura el script funciona, pero quedan vacíos los mejores esfuerzos, los logros y los parciales. Para una fila completa usa las dos.

> La pantalla "Statistics" (marcas de todos los tiempos) se ignora: no es necesaria.

## Requisitos

- Python 3.9 o superior
- [Tesseract OCR](https://github.com/tesseract-ocr/tesseract) (con el idioma inglés, que viene por defecto)
- Paquetes de Python: `pytesseract`, `opencv-python-headless`, `lxml`
- Tu libro `Strava_actividades.xlsx` con las hojas `Running` y `Best Marks`

## Instalación

### Linux / WSL (Ubuntu/Debian)

```bash
sudo apt update
sudo apt install -y tesseract-ocr python3-venv

python3 -m venv .venv
source .venv/bin/activate
pip install pytesseract opencv-python-headless lxml
```

Cada vez que abras una terminal nueva, activa el entorno con `source .venv/bin/activate`.

### macOS

```bash
brew install tesseract

python3 -m venv .venv
source .venv/bin/activate
pip install pytesseract opencv-python-headless lxml
```

### Windows (nativo)

1. Instala Tesseract con el instalador de [UB-Mannheim](https://github.com/UB-Mannheim/tesseract/wiki).
2. En PowerShell:

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install pytesseract opencv-python-headless lxml
```

Si Tesseract no está en el `PATH`, usa la opción `--tesseract` (ver más abajo).

## Uso

Cierra el Excel antes de ejecutar y deja `Strava_actividades.xlsx` en la carpeta (o indica su ruta con `--xlsx`).

```bash
# Una carrera con sus dos capturas (recomendado)
python3 strava_a_excel.py 12-17-2026.png 12-17-2026-1.png

# Solo la pantalla principal
python3 strava_a_excel.py 12-17-2026.png

# Una carpeta con capturas de varias carreras: una actividad por imagen
python3 strava_a_excel.py capturas/ --una-por-imagen

# Excel en otra ruta
python3 strava_a_excel.py 12-17-2026.png 12-17-2026-1.png --xlsx ~/Documentos/Strava_actividades.xlsx
```

### Opciones

| Opción                | Descripción                                                                                         |
| ---------------------- | ---------------------------------------------------------------------------------------------------- |
| `--xlsx RUTA`        | Libro a actualizar (por defecto `Strava_actividades.xlsx`)                                         |
| `--una-por-imagen`   | Trata cada imagen como una actividad distinta (por defecto todas las imágenes son una sola carrera) |
| `--fecha AAAA-MM-DD` | Fecha real, útil si la captura dice "Today" o "Yesterday" y no la procesas el mismo día            |
| `--tesseract RUTA`   | Ruta a `tesseract.exe` si no está en el `PATH` (Windows)                                        |
| `--sin-respaldo`     | No crear la copia `_respaldo.xlsx`                                                                 |

Formatos de imagen aceptados: `.png`, `.jpg`, `.jpeg`, `.webp`.

## Cómo funciona

1. Lee cada captura con Tesseract y reconoce las etiquetas de Strava (`Distance`, `Avg Pace`, `Moving Time`, `Best Efforts`, `Splits`...).
2. Combina los datos de todas las capturas de la misma carrera.
3. Inserta la fila en `Running` y, si hay un mejor esfuerzo que mejora la marca guardada, actualiza `Best Marks`.
4. Guarda el libro (después de crear el respaldo).

Para que una actividad se registre, el script necesita como mínimo **distancia, fecha y hora**. Si no las puede leer, la omite y lo avisa.

### Sobre `Best Marks`

La fila de cada distancia se busca en la columna C (en kilómetros, desde la fila 3). Solo se reescribe si el tiempo nuevo es menor que el de la columna D. Si no existe la fila de esa distancia, el script no la crea y lo indica en pantalla.

## Solución de problemas

| Mensaje                                                | Causa y solución                                                                             |
| ------------------------------------------------------ | --------------------------------------------------------------------------------------------- |
| `ModuleNotFoundError: No module named 'cv2'`         | Falta `opencv-python-headless`. Instala las dependencias dentro del entorno virtual.        |
| `error: externally-managed-environment`              | Ubuntu 24.04 no deja usar `pip` global. Usa el entorno virtual (`python3 -m venv .venv`). |
| `No encuentro Tesseract...`                          | Instala el programa Tesseract (no basta con `pytesseract`) o usa `--tesseract RUTA`.      |
| `No existe Strava_actividades.xlsx`                  | Copia el libro a la carpeta o usa `--xlsx`.                                                 |
| `No pude escribir el archivo: ciérralo en Excel...` | El libro está abierto en Excel. Ciérralo y vuelve a ejecutar.                               |
| `No pude leer fecha/hora/distancia`                  | La captura no es de la pantalla principal de Strava o no está en inglés.                    |
| Aparece `ImportError ... libGL`                      | Usa `opencv-python-headless` en lugar de `opencv-python`.                                 |

## Limitaciones

- Solo capturas de Strava en **inglés** tomadas en iPhone.
- El script solo agrega actividades; si lo ejecutas dos veces con la misma captura, la actividad se duplica. Para deshacerlo, restaura el `_respaldo.xlsx`.
- El libro debe tener la estructura que el script espera (hojas `Running` y `Best Marks`).

## Privacidad

Todo el procesamiento es local. Las capturas y tu libro de Excel nunca salen de tu computador. Antes de subir el repositorio, evita incluir capturas personales ni tu archivo `.xlsx`.
