#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
restaurar_imagenes.py — Devuelve al PDF las imágenes originales del .docx.

Word, al exportar a PDF, remuestrea las imágenes a 220 ppp y recomprime a JPEG.
No hay forma de desactivarlo: su modelo de objetos no expone ni una opción de
compresión de imágenes. Medido sobre una bitácora real de 127 MB: 304 capturas
PNG, de las cuales 152 de 1920x1080 salieron como 1210x680, y 213 de las 306
imágenes del PDF terminaron en JPEG.

Este módulo repara ese daño después. Abre el PDF que hizo Word, empareja cada
imagen con la del .docx que le corresponde y reescribe el flujo con los píxeles
originales, sin pérdida. La imagen se dibuja en el mismo rectángulo de la
página, así que cambiar su tamaño en píxeles no mueve absolutamente nada del
documento: solo sube la resolución.

Dos detalles que hacen esto confiable:

1. El emparejamiento es **por contenido, no por orden**. Primero una huella de
   32x32 preselecciona candidatos y luego una comparación de 256x256 confirma.
   En un documento de evidencias hay muchas capturas casi iguales; poner una
   imagen donde no va sería peor que dejarla pixeleada, así que ante la duda
   NO se reemplaza y se reporta.

2. **Los bytes del original se copian tal cual siempre que se puede.** El IDAT
   de un PNG sin entrelazar ya está en el formato que el PDF llama Flate con
   predictor 15, y un JPEG de línea base entra directo como DCTDecode. En
   ambos casos la imagen del PDF es bit a bit la del .docx, sin decodificar ni
   recomprimir. Solo se pasa por Pillow lo que no encaja (PNG entrelazado, con
   transparencia, JPEG progresivo o CMYK).

   Importa sobre todo con los JPEG: si la imagen ya venía comprimida con
   pérdida dentro del Word, volverla PNG no recupera nada —el daño ocurrió
   antes— y solo infla el PDF. Medido sobre un documento de 8 fotos y 36.7 MB:
   59 MB al recodificar contra 36 MB copiando los bytes, con la misma imagen.
"""

from __future__ import annotations

import io
import warnings
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

LADO_HUELLA_GRUESA = 32
LADO_HUELLA_FINA = 256

# Diferencia media por píxel (escala 0-255) que se tolera al emparejar.
# Bajar a 220 ppp y pasar por JPEG mueve la imagen unas pocas unidades; dos
# capturas distintas de la misma pantalla se van muy por encima de esto.
UMBRAL_GRUESO = 30.0
UMBRAL_FINO = 9.0
CANDIDATOS = 4

# Tipos de color de PNG que el PDF entiende sin tocar los bytes.
PNG_GRIS, PNG_RGB, PNG_PALETA = 0, 2, 3


@dataclass
class Informe:
    imagenes_pdf: int = 0
    imagenes_docx: int = 0
    reemplazadas: int = 0
    ya_estaban_bien: int = 0
    sin_original: int = 0
    sin_pareja: int = 0
    ilegibles: int = 0
    pixeles_recuperados: int = 0
    peor_distancia: float = 0.0
    dudosas: list[str] = field(default_factory=list)

    def resumen(self) -> str:
        partes = [f"{self.reemplazadas} imagen(es) restaurada(s) del Word"]
        if self.pixeles_recuperados:
            partes.append(f"+{self.pixeles_recuperados / 1e6:.1f} Mpx")
        if self.ya_estaban_bien:
            partes.append(f"{self.ya_estaban_bien} ya estaban intacta(s)")
        if self.sin_original:
            partes.append(f"{self.sin_original} no venia(n) del Word")
        if self.sin_pareja:
            partes.append(f"{self.sin_pareja} sin pareja segura, sin tocar")
        if self.ilegibles:
            partes.append(f"{self.ilegibles} ilegible(s)")
        return "; ".join(partes)


@dataclass
class _Flujo:
    """Datos listos para escribirse como imagen de PDF."""
    datos: bytes
    ancho: int
    alto: int
    bits: int
    colores: int              # componentes por píxel (1 gris/paleta, 3 RGB)
    espacio: object           # Name o Array de pikepdf
    alfa: bytes | None = None  # IDAT del canal alfa, si lo hay
    jpeg: bool = False        # los datos ya son un JPEG: entran como DCTDecode


# --- huellas de contenido ---------------------------------------------------

try:
    import numpy as _np
except ImportError:                                      # noqa: BLE001
    _np = None


def _huella(im, lado: int):
    """Miniatura en gris; sirve para comparar dos imágenes por su contenido."""
    from PIL import Image
    chica = im.convert("L").resize((lado, lado), Image.BILINEAR)
    crudo = chica.tobytes()
    return _np.frombuffer(crudo, dtype=_np.uint8).astype(_np.int16) if _np else crudo


def _distancia(a, b) -> float:
    """Diferencia media por píxel entre dos huellas (0 = idénticas)."""
    if _np is not None:
        return float(abs(a - b).mean())
    return sum(abs(x - y) for x, y in zip(a, b)) / len(a)


# --- lectura del .docx ------------------------------------------------------

@dataclass
class _Original:
    nombre: str
    ancho: int
    alto: int
    gruesa: object
    fina: object


def _originales(docx: Path, avisar: Callable[[str], None] | None) -> list[_Original]:
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = None
    salida: list[_Original] = []
    with zipfile.ZipFile(docx) as z:
        medios = sorted(n for n in z.namelist() if n.startswith("word/media/"))
        for i, nombre in enumerate(medios, 1):
            if avisar and (i == 1 or i % 20 == 0):
                avisar(f"leyendo imagenes del Word {i}/{len(medios)}")
            try:
                with Image.open(io.BytesIO(z.read(nombre))) as im:
                    im.load()
                    salida.append(_Original(nombre, im.width, im.height,
                                            _huella(im, LADO_HUELLA_GRUESA),
                                            _huella(im, LADO_HUELLA_FINA)))
            except Exception:                            # noqa: BLE001
                continue
    return salida


# --- lectura del PDF --------------------------------------------------------

def _imagenes_del_pdf(doc) -> list:
    """Todos los XObject de imagen, incluidos los que cuelgan de formularios."""
    import pikepdf
    encontradas, vistos = [], set()

    def recorrer(recursos, profundidad: int = 0) -> None:
        if profundidad > 8 or recursos is None:
            return
        xobjects = recursos.get("/XObject")
        if xobjects is None:
            return
        for obj in xobjects.values():
            if obj.objgen in vistos:
                continue
            vistos.add(obj.objgen)
            subtipo = obj.get("/Subtype")
            if subtipo == "/Image":
                encontradas.append(obj)
            elif subtipo == "/Form":
                recorrer(obj.get("/Resources"), profundidad + 1)

    for pagina in doc.pages:
        recorrer(pagina.get("/Resources"))
    return encontradas


def _es_con_perdida(obj) -> bool:
    import pikepdf
    filtros = obj.get("/Filter")
    if filtros is None:
        return False
    nombres = ([str(f) for f in filtros] if isinstance(filtros, pikepdf.Array)
               else [str(filtros)])
    return any(n in {"/DCTDecode", "/JPXDecode"} for n in nombres)


# --- PNG -> flujo de PDF ----------------------------------------------------

def _trozos_png(datos: bytes):
    """Recorre los chunks de un PNG: (tipo, contenido)."""
    i = 8
    while i + 8 <= len(datos):
        largo = int.from_bytes(datos[i:i + 4], "big")
        tipo = datos[i + 4:i + 8]
        yield tipo, datos[i + 8:i + 8 + largo]
        i += 12 + largo


def _flujo_desde_png(datos: bytes) -> _Flujo | None:
    """Reusa los bytes del PNG tal cual, si el PDF los admite sin traducir.

    El IDAT de un PNG es exactamente lo que el PDF llama Flate con Predictor 15,
    así que en el caso común no hay que decodificar ni recomprimir nada.
    """
    import pikepdf
    if not datos.startswith(b"\x89PNG\r\n\x1a\n"):
        return None
    ancho = alto = bits = tipo_color = entrelazado = None
    paleta = None
    idat = bytearray()
    transparencia = False
    for tipo, cuerpo in _trozos_png(datos):
        if tipo == b"IHDR":
            ancho = int.from_bytes(cuerpo[0:4], "big")
            alto = int.from_bytes(cuerpo[4:8], "big")
            bits = cuerpo[8]
            tipo_color = cuerpo[9]
            entrelazado = cuerpo[12]
        elif tipo == b"PLTE":
            paleta = bytes(cuerpo)
        elif tipo == b"tRNS":
            transparencia = True
        elif tipo == b"IDAT":
            idat += cuerpo
        elif tipo == b"IEND":
            break
    if ancho is None or entrelazado != 0 or not idat or transparencia:
        return None                       # entrelazado o con transparencia: ruta lenta
    if bits not in (1, 2, 4, 8, 16):
        return None
    if tipo_color == PNG_GRIS:
        return _Flujo(bytes(idat), ancho, alto, bits, 1, pikepdf.Name.DeviceGray)
    if tipo_color == PNG_RGB:
        return _Flujo(bytes(idat), ancho, alto, bits, 3, pikepdf.Name.DeviceRGB)
    if tipo_color == PNG_PALETA and paleta:
        espacio = pikepdf.Array([pikepdf.Name.Indexed, pikepdf.Name.DeviceRGB,
                                 len(paleta) // 3 - 1, pikepdf.String(paleta)])
        return _Flujo(bytes(idat), ancho, alto, bits, 1, espacio)
    return None


def _flujo_desde_jpeg(datos: bytes) -> _Flujo | None:
    """Reusa los bytes del JPEG tal cual: el PDF los admite como DCTDecode.

    Cuando la imagen ya venía en JPEG dentro del Word, volverla PNG no recupera
    nada —la pérdida ocurrió antes— y multiplica el peso del PDF. Copiar los
    bytes originales deja en el PDF exactamente la misma imagen que hay en el
    .docx, sin recomprimir y sin inflar el archivo.
    """
    import pikepdf
    if not datos.startswith(b"\xff\xd8"):
        return None
    SOF_ADMITIDOS = {0xC0, 0xC1}                  # línea base y secuencial extendido
    # Los demás SOFn son progresivo, sin pérdida, diferencial o aritmético: en
    # esos casos no todos los lectores de PDF los muestran, así que ruta lenta.
    SOF_TODOS = set(range(0xC0, 0xD0)) - {0xC4, 0xC8, 0xCC}
    i, n = 2, len(datos)
    while i + 3 < n:
        if datos[i] != 0xFF:
            return None
        marca = datos[i + 1]
        if marca == 0xFF:                          # relleno entre marcadores
            i += 1
            continue
        if marca == 0xDA:                          # empiezan los datos comprimidos
            return None                            # y no vimos ningún SOF
        largo = int.from_bytes(datos[i + 2:i + 4], "big")
        if largo < 2:
            return None
        if marca in SOF_TODOS:
            if marca not in SOF_ADMITIDOS:
                return None
            cuerpo = datos[i + 4:i + 2 + largo]
            if len(cuerpo) < 6:
                return None
            precision = cuerpo[0]
            alto = int.from_bytes(cuerpo[1:3], "big")
            ancho = int.from_bytes(cuerpo[3:5], "big")
            componentes = cuerpo[5]
            if precision != 8 or componentes not in (1, 3):
                return None                        # CMYK y 12 bits: ruta lenta
            espacio = (pikepdf.Name.DeviceGray if componentes == 1
                       else pikepdf.Name.DeviceRGB)
            return _Flujo(datos, ancho, alto, 8, componentes, espacio, jpeg=True)
        i += 2 + largo
    return None


def _idat_de(im) -> bytes:
    """Codifica una imagen de PIL a PNG y devuelve su IDAT."""
    buf = io.BytesIO()
    im.save(buf, format="PNG", compress_level=6, optimize=False)
    return b"".join(c for t, c in _trozos_png(buf.getvalue()) if t == b"IDAT")


def _flujo_desde_pil(datos: bytes) -> _Flujo | None:
    """Ruta lenta: decodifica con PIL y vuelve a codificar sin pérdida."""
    import pikepdf
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = None
    try:
        with Image.open(io.BytesIO(datos)) as im:
            im.load()
            modo = im.mode
            if modo in ("P", "PA"):
                im = im.convert("RGBA" if "transparency" in im.info or modo == "PA" else "RGB")
                modo = im.mode
            if modo in ("1", "I", "I;16", "F"):
                im = im.convert("L")
                modo = "L"
            if modo == "CMYK":
                im = im.convert("RGB")
                modo = "RGB"
            alfa = None
            if modo in ("RGBA", "LA"):
                canal = im.getchannel("A")
                alfa = _idat_de(canal)
                im = im.convert("RGB" if modo == "RGBA" else "L")
                modo = im.mode
            if modo == "L":
                espacio, colores = pikepdf.Name.DeviceGray, 1
            elif modo == "RGB":
                espacio, colores = pikepdf.Name.DeviceRGB, 3
            else:
                return None
            return _Flujo(_idat_de(im), im.width, im.height, 8, colores, espacio, alfa)
    except Exception:                                    # noqa: BLE001
        return None


def _flujo_de(datos: bytes) -> _Flujo | None:
    return (_flujo_desde_png(datos) or _flujo_desde_jpeg(datos)
            or _flujo_desde_pil(datos))


# --- escritura en el PDF ----------------------------------------------------

def _escribir(doc, obj, flujo: _Flujo) -> None:
    import pikepdf
    if flujo.jpeg:
        obj.write(flujo.datos, filter=pikepdf.Name.DCTDecode)
    else:
        parms = pikepdf.Dictionary(Predictor=15, Colors=flujo.colores,
                                   BitsPerComponent=flujo.bits, Columns=flujo.ancho)
        obj.write(flujo.datos, filter=pikepdf.Name.FlateDecode, decode_parms=parms)
    obj.Width = flujo.ancho
    obj.Height = flujo.alto
    obj.BitsPerComponent = flujo.bits
    obj.ColorSpace = flujo.espacio
    # Restos de la imagen anterior que ya no aplican, o que estorban:
    # Interpolate le pide al lector que suavice, justo lo contrario de lo que
    # se busca aquí.
    for clave in ("/Decode", "/Interpolate", "/Mask", "/SMask",
                  "/ColorKeyMask", "/Intent"):
        if clave in obj:
            del obj[clave]
    if flujo.alfa is not None:
        mascara = pikepdf.Stream(doc, b"")
        mascara.write(flujo.alfa, filter=pikepdf.Name.FlateDecode,
                      decode_parms=pikepdf.Dictionary(
                          Predictor=15, Colors=1, BitsPerComponent=8,
                          Columns=flujo.ancho))
        mascara.Type = pikepdf.Name.XObject
        mascara.Subtype = pikepdf.Name.Image
        mascara.Width = flujo.ancho
        mascara.Height = flujo.alto
        mascara.ColorSpace = pikepdf.Name.DeviceGray
        mascara.BitsPerComponent = 8
        obj.SMask = doc.make_indirect(mascara)


# --- lo que se usa desde fuera ----------------------------------------------

def restaurar(pdf: Path, docx: Path,
              avisar: Callable[[str], None] | None = None) -> Informe:
    """Sustituye en el PDF las imágenes degradadas por las del .docx."""
    import pikepdf

    # pikepdf avisa de detalles al decodificar (alfa premultiplicado, etc.);
    # aquí solo se usa para comparar contenido y ensuciaría la consola.
    warnings.filterwarnings("ignore", module="pikepdf")

    informe = Informe()
    originales = _originales(docx, avisar)
    informe.imagenes_docx = len(originales)
    if not originales:
        return informe

    with pikepdf.open(pdf, allow_overwriting_input=True) as doc:
        imagenes = _imagenes_del_pdf(doc)
        informe.imagenes_pdf = len(imagenes)
        crudos: dict[str, bytes] = {}
        with zipfile.ZipFile(docx) as z:
            for i, obj in enumerate(imagenes, 1):
                if avisar and (i == 1 or i % 10 == 0):
                    avisar(f"restaurando imagenes {i}/{len(imagenes)}")
                try:
                    con_pil = pikepdf.PdfImage(obj).as_pil_image()
                except Exception:                        # noqa: BLE001
                    informe.ilegibles += 1
                    continue
                with con_pil:
                    ancho, alto = con_pil.size
                    gruesa = _huella(con_pil, LADO_HUELLA_GRUESA)
                    fina = _huella(con_pil, LADO_HUELLA_FINA)

                # Solo interesan los originales que no empeoren lo que ya hay.
                proporcion = ancho / alto if alto else 0
                posibles = [o for o in originales
                            if o.ancho >= ancho and o.alto >= alto
                            and o.alto and abs(o.ancho / o.alto - proporcion) < 0.03]
                if not posibles:
                    informe.sin_original += 1
                    continue

                puntuados = sorted((_distancia(gruesa, o.gruesa), n)
                                   for n, o in enumerate(posibles))
                cercanos = [posibles[n] for d, n in puntuados[:CANDIDATOS]
                            if d <= UMBRAL_GRUESO]
                mejor, mejor_dist = None, UMBRAL_FINO
                for candidato in cercanos:
                    d = _distancia(fina, candidato.fina)
                    if d < mejor_dist:
                        mejor, mejor_dist = candidato, d
                if mejor is None:
                    informe.sin_pareja += 1
                    if len(informe.dudosas) < 5:
                        informe.dudosas.append(f"{ancho}x{alto}")
                    continue

                if mejor.ancho == ancho and mejor.alto == alto and not _es_con_perdida(obj):
                    informe.ya_estaban_bien += 1
                    continue

                if mejor.nombre not in crudos:
                    crudos[mejor.nombre] = z.read(mejor.nombre)
                flujo = _flujo_de(crudos[mejor.nombre])
                if flujo is None:
                    informe.sin_pareja += 1
                    continue
                _escribir(doc, obj, flujo)
                informe.reemplazadas += 1
                informe.pixeles_recuperados += flujo.ancho * flujo.alto - ancho * alto
                informe.peor_distancia = max(informe.peor_distancia, mejor_dist)
                if len(crudos) > 8:                      # no acumular el .docx en RAM
                    crudos.clear()

        if informe.reemplazadas:
            if avisar:
                avisar("guardando el PDF")
            doc.save(pdf, linearize=False)
    return informe
