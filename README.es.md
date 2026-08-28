# Word2PDF

Convierte a PDF todos los documentos de Word de una carpeta **sin degradar las
imágenes**.

*[Read in English](README.md)*

[![Última versión](https://img.shields.io/github/v/release/gibran-ojeda/Word2PDF?label=release)](https://github.com/gibran-ojeda/Word2PDF/releases/latest)

**[Descargar `word2pdf.exe`](https://github.com/gibran-ojeda/Word2PDF/releases/latest/download/word2pdf.exe)** — un solo archivo, sin Python y sin instalar nada.

## De dónde salió

De entregar bitácoras de evidencia: documentos con decenas de capturas de
pantalla donde el PDF tiene que verse igual que el Word. Las capturas salían
borrosas al hacer zoom, y no era cuestión de ajustar bien la exportación: Word
**siempre** remuestrea las imágenes a 220 ppp y las recomprime a JPEG, y su
automatización no expone ninguna opción para desactivarlo.

## Qué hace

Deja que Word arme el PDF —así la paginación es exactamente la que ves en
Word— y después le devuelve las imágenes originales del `.docx`.

![La misma tabla, antes y después](docs/comparacion-tabla.png)

Los bytes se copian tal cual siempre que se puede: el IDAT de un PNG ya está en
el formato que el PDF llama Flate con predictor 15, y un JPEG de línea base
entra directo como DCTDecode. La imagen del PDF queda bit a bit igual a la del
Word, sin decodificar ni recomprimir.

![La misma consola, antes y después](docs/comparacion-consola.png)

Sobre fondo oscuro es donde más se notan los artefactos del JPEG, como halos
alrededor de las letras.

Cada imagen se empareja con su original **por contenido, no por orden**: una
huella de 32x32 preselecciona candidatos y una comparación de 256x256 confirma.
En un documento de evidencias hay muchas capturas casi iguales, y poner una
donde no va sería peor que dejarla pixeleada, así que ante la duda no se
reemplaza y se reporta.

Medido sobre `word-test/documento-de-prueba.docx`, que viene en el repo:

| | Imágenes en el PDF | Compresión | Peso |
|---|---|---|---|
| Word tal cual | 1210x680 px | JPEG | 738 KB |
| **Word2PDF** | **1920x1080 px** | **sin pérdida** | **781 KB** |

Sobre un caso real de 127 MB con 304 capturas: 32.4 MB degradado contra
119.4 MB intacto. El PDF pesa más, y es intencional.

Si tienes **LibreOffice** instalado se usa como motor y nada de esto hace falta:
exporta sin pérdida de entrada. Word es el respaldo cuando no está.

## Cómo se ejecuta

### Con el ejecutable

Se descarga de [Releases](https://github.com/gibran-ojeda/Word2PDF/releases/latest)
o se construye con `construir_exe.bat`.

**Doble clic** → abre una consola, pregunta la carpeta con el explorador,
pregunta si incluir subcarpetas y si verificar la calidad, informa documento por
documento y la ventana se cierra sola a los 3 segundos. Si algo falló, espera a
que presiones Enter. También acepta que le arrastres una carpeta encima.

Desde una terminal se comporta como cualquier programa de línea de comandos:

```bat
word2pdf.exe "C:\ruta\a\la\carpeta" --recursive --verificar
```

Va sin firmar, así que la primera vez Windows SmartScreen avisa: *Más
información* → *Ejecutar de todas formas*.

### Desde el código

Hace falta **Python 3.10 o más nuevo** y **LibreOffice o Word**:

```bat
py -3 -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python word2pdf.py "C:\ruta\a\la\carpeta" --verificar
```

En Linux o macOS, `python3 -m venv .venv && source .venv/bin/activate`.

### Opciones

| Opción | Para qué |
|---|---|
| `-o, --salida` | carpeta destino (por omisión, la misma de entrada) |
| `-r, --recursive` | incluir subcarpetas, replicando la estructura |
| `--verificar` | revisar el PDF y avisar si alguna imagen perdió calidad |
| `--engine word` | forzar Word aunque haya LibreOffice |
| `--sin-restaurar` | no devolver las imágenes originales al PDF |
| `--sobrescribir` | rehacer PDFs que ya existan y estén al día |
| `--timeout N` | segundos máximos por documento (por omisión 1800) |

Procesa `.docx`, `.doc`, `.docm`, `.dotx`, `.rtf` y `.odt`, e ignora los
temporales `~$...` que deja Word abierto.

## Publicar una versión

Empujar una etiqueta basta: `.github/workflows/release.yml` construye el
binario en un Windows limpio, a partir del código etiquetado, y lo adjunta al
release.

```bat
git tag -a v1.0.0 -m "Primera version publica"
git push origin v1.0.0
```

## Licencia

MIT. Ver [LICENSE](LICENSE).
