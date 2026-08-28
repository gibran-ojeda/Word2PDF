# Word2PDF

Convierte a PDF todos los documentos de Word de una carpeta **sin degradar las
imágenes**.

## Por qué existe

Los ajustes por omisión de cualquier conversor —LibreOffice, "Guardar como PDF",
los servicios en línea— hacen dos cosas con cada imagen: la **remuestrean** a
300 ppp o menos y la **recomprimen a JPEG**. Con capturas de pantalla el
resultado se ve borroso al hacer zoom, que es justo lo que no sirve en un
documento que alguien va a revisar o auditar.

Medido sobre un documento real de 6 capturas de 3847x2165 px:

| | Tamaño de las imágenes en el PDF | Compresión | Peso del PDF |
|---|---|---|---|
| LibreOffice por omisión | 1588x894 px | JPEG | 1.3 MB |
| **Este script** | **3847x2165 px** | **sin pérdida** | **17.8 MB** |

El PDF pesa mucho más. Ese es el precio, y es intencional.

Y medido sobre un documento de 127 MB con 304 capturas de pantalla, que es el
caso al que más duele:

| | Imágenes de 1920x1080 | Compresión | Peso del PDF |
|---|---|---|---|
| Word tal cual | 1210x680 px | JPEG (213 de 306) | 32.4 MB |
| **Este script con motor Word** | **1920x1080 px** | **sin pérdida (306 de 306)** | **119.4 MB** |

## El ejecutable (Windows)

`dist\word2pdf.exe` es el script empaquetado: **no necesita Python ni instalar
nada** en la máquina donde se use. Lleva dentro `pikepdf`, `pillow`, `numpy` y
`pywin32`, así que `--verificar`, `--engine word` y la restauración de imágenes
funcionan tal cual, en cualquier Windows.

El binario no se versiona aquí (pesa ~38 MB): se genera con `construir_exe.bat`,
o se descarga de la sección *Releases*.

Va sin firmar, así que la primera vez Windows SmartScreen avisa
("Windows protegió tu PC"): *Más información* → *Ejecutar de todas formas*. Es
lo normal con cualquier ejecutable de PyInstaller sin certificado de firma.

**Doble clic** → abre una consola, pregunta la carpeta con el explorador de
Windows, pregunta si incluir subcarpetas y si verificar la calidad, va
informando documento por documento (con los segundos que lleva cada uno) y la
ventana **se cierra sola 3 segundos** después de terminar. Si algo falló, la
ventana se queda abierta hasta que presiones Enter, para que alcances a leerlo.

También acepta que le **arrastres una carpeta encima**, y desde una terminal se
comporta como el script de siempre (ahí no espera los 3 segundos: la ventana no
es suya):

```bat
dist\word2pdf.exe "C:\ruta\a\la\carpeta" --recursive --verificar
```

Para reconstruirlo después de tocar `word2pdf.py`:

```bat
construir_exe.bat
```

## Instalación

Para *usar* el `.exe` no hay nada que instalar. Esto es para correr el `.py` o
reconstruir el binario.

Hace falta **uno de los dos motores de conversión**: [LibreOffice](https://www.libreoffice.org)
(multiplataforma, no necesita Word) o **Microsoft Word** (solo Windows). Si están
los dos, se usa LibreOffice, que exporta sin pérdida de entrada.

Y **Python 3.10 o más nuevo** (probado en 3.14). En un entorno virtual:

```bat
git clone https://github.com/gibran-ojeda/Word2PDF.git
cd Word2PDF
py -3 -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

En Linux o macOS, las dos últimas líneas son
`python3 -m venv .venv && source .venv/bin/activate` y el mismo `pip install`.

Con eso ya corre:

```bat
python word2pdf.py "C:\ruta\a\la\carpeta" --verificar
```

Para construir el `.exe` no hace falta preparar nada a mano: `construir_exe.bat`
crea el venv si no existe, instala `requirements-dev.txt` dentro y compila.

### Qué habilita cada dependencia

El script en su forma más simple —motor LibreOffice, sin banderas— corre **solo
con la biblioteca estándar**. Lo demás es opcional en el sentido estricto, pero
en Windows con Word lo vas a querer todo:

| Paquete | Habilita | Si falta |
|---|---|---|
| `pikepdf` + `pillow` | `--verificar` y la restauración de imágenes | se omiten, avisando en la salida |
| `numpy` | el emparejamiento por contenido al restaurar | hay respaldo en Python puro, mucho más lento |
| `pywin32` | el motor Word (`--engine word`) | solo queda LibreOffice |
| `pyinstaller` (dev) | construir `dist\word2pdf.exe` | — |

## Archivos del repo

| Archivo | Qué es |
|---|---|
| `word2pdf.py` | el programa: recorre la carpeta, llama al motor y reporta |
| `restaurar_imagenes.py` | devuelve al PDF las imágenes que Word degradó (ver más abajo) |
| `construir_exe.bat` | crea el venv si falta y compila `dist\word2pdf.exe` |
| `requirements.txt` | dependencias de ejecución |
| `requirements-dev.txt` | lo anterior más PyInstaller, para construir |

## Uso

```bat
:: convierte los .docx de la carpeta, deja los PDF ahí mismo
python word2pdf.py "C:\ruta\a\la\carpeta"

:: salida aparte e incluyendo subcarpetas
python word2pdf.py "C:\ruta\entrada" -o "C:\ruta\salida" --recursive

:: además revisa el PDF y avisa si alguna imagen perdió calidad
python word2pdf.py "C:\ruta\entrada" --verificar
```

### Opciones

| Opción | Para qué |
|---|---|
| `-o, --salida` | carpeta destino (por omisión, la misma de entrada) |
| `-r, --recursive` | incluir subcarpetas, replicando la estructura |
| `--engine word` | usar Word en vez de LibreOffice (Windows, fidelidad exacta) |
| `--verificar` | inspeccionar el PDF: avisa si hay imágenes recomprimidas o reducidas |
| `--sin-restaurar` | no devolver al PDF las imágenes originales del `.docx` (ver más abajo) |
| `--sobrescribir` | rehacer PDFs que ya existan y estén al día |
| `--timeout N` | segundos máximos por documento (por omisión 1800) |

Procesa `.docx`, `.doc`, `.docm`, `.dotx`, `.rtf` y `.odt`, e ignora los
temporales `~$...` que deja Word abierto.

## Qué reporta `--verificar`

```
OK Evidencia.docx  ->  Evidencia.pdf  (293.0 MB)
     sin perdida, 167 imagen(es), la mayor 3847x2165 px, 1 ya venia(n) en JPEG desde el Word
```

Distingue entre una imagen que **el script** recomprimió (eso sería un fallo) y
una que **ya venía en JPEG dentro del Word** —el logo del encabezado, por
ejemplo—, donde volverla PNG no recuperaría nada.

## Cómo se salvan las imágenes con el motor Word

Sin LibreOffice instalado, tanto el script como el `.exe` usan Word. Y Word, al
exportar a PDF, **siempre** remuestrea las imágenes a 220 ppp y las recomprime a
JPEG: no hay forma de impedirlo, su modelo de objetos no expone ni una opción de
compresión de imágenes (solo `PictureEditor` y `PictureWrapType`). El
`OptimizeFor:=wdExportOptimizeForPrint` que usa el script ayuda, pero no evita
el remuestreo.

Así que el daño se repara después. Terminada la exportación, `restaurar_imagenes.py`
abre el PDF, empareja cada imagen con la del `.docx` que le corresponde y
reescribe el flujo con los píxeles originales. La imagen se dibuja en el mismo
rectángulo de la página, así que cambiarle el tamaño en píxeles no mueve nada
del documento: solo sube la resolución.

Dos decisiones que lo hacen confiable:

- **El emparejamiento es por contenido, no por orden.** Una huella de 32x32
  preselecciona candidatos y una comparación de 256x256 confirma. En el
  documento de prueba, la pareja correcta quedó a distancia 0.20 de mediana
  (máximo 3.57) contra 7.16 de la segunda opción. Poner una captura donde no va
  sería peor que dejarla pixeleada: **ante la duda no se reemplaza** y se
  reporta en la línea de resultado.
- **Cuando el original es un PNG sin entrelazar, sus bytes se copian tal cual.**
  El IDAT de un PNG ya es exactamente lo que el PDF llama Flate con predictor 15,
  así que no se decodifica ni se recomprime: los píxeles del PDF son bit a bit
  los del Word. Verificado con `--verificar`, que reporta distancia 0.000 contra
  el `.docx`.

Cuesta alrededor de medio minuto por cada 300 imágenes. Con `--sin-restaurar` se
omite, y con LibreOffice instalado ni siquiera corre: ese motor ya exporta sin
pérdida de entrada.

## Publicar una versión

El `.exe` no se versiona en el repo: se publica como adjunto de un *release*.
Basta con empujar una etiqueta —
[`.github/workflows/release.yml`](.github/workflows/release.yml) construye el
binario en un Windows limpio a partir del código etiquetado y lo adjunta solo:

```bat
git tag -a v1.0.0 -m "Primera version publica"
git push origin v1.0.0
```

El avance se sigue en la pestaña *Actions*; al terminar, el release queda en
*Releases* con `word2pdf.exe` listo para descargar.

Se construye en el runner y no en la máquina de quien publica por una razón:
así lo que la gente descarga corresponde exactamente a ese tag, sin depender de
qué tenía instalado nadie en su laptop. El flujo reutiliza `construir_exe.bat`,
de modo que la receta de compilación es la misma en local y en CI.

A mano, con un binario ya construido, es esto:

```bat
gh auth login
gh release create v1.0.0 dist\word2pdf.exe --title v1.0.0 --generate-notes
```

## Notas

- **Motor LibreOffice vs. Word.** LibreOffice no siempre pagina idéntico a Word;
  puede mover un salto de página. Si el PDF tiene que coincidir renglón por
  renglón con lo que ves en Word, usa `--engine word` en Windows.
- **Documentos muy pesados.** Un .docx de varios cientos de MB puede tardar
  minutos y consumir bastante RAM. El `--timeout` por omisión (30 min) da
  margen de sobra.
- **Ejecuta el script con LibreOffice cerrado** o, si lo tienes abierto, no pasa
  nada: usa un perfil temporal propio para no chocar con tu sesión.

## Licencia

MIT. Ver [LICENSE](LICENSE).
