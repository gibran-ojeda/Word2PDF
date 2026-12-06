#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
word2pdf.py — Convierte documentos de Word a PDF SIN degradar las imágenes.

El problema que resuelve: casi todos los conversores (y el propio "Guardar como
PDF" con ajustes por omisión) recomprimen las imágenes a JPEG y las reducen a
150/220 ppp. Este script fuerza compresión sin pérdida y prohíbe el remuestreo,
así que un PNG de 3847x2165 dentro del Word sale en el PDF como 3847x2165 sin
pérdida. El PDF pesa mucho más; ese es el precio de no perder calidad.

Uso básico
    python word2pdf.py CARPETA
    python word2pdf.py CARPETA -o CARPETA_SALIDA --recursive
    python word2pdf.py CARPETA --verificar

Sin argumentos —o al hacer doble clic en word2pdf.exe— pregunta la carpeta con
el explorador de Windows, muestra el avance en la consola y la cierra sola unos
segundos después de terminar.

Motores
    libreoffice  (por omisión)  multiplataforma, no necesita Word instalado
    word         solo Windows, vía COM; pagina exactamente como Word, pero
                 degrada las imágenes al exportar (ver abajo)

Restauración de imágenes
    Word remuestrea a 220 ppp y recomprime a JPEG, y no hay forma de impedirlo
    desde automatización. Por eso, con ese motor, al terminar cada documento
    restaurar_imagenes.py le devuelve al PDF los píxeles originales del .docx.
    Se desactiva con --sin-restaurar.

Verificación
    --verificar  revisa el PDF resultante y avisa si alguna imagen quedó en
                 JPEG o con menos píxeles de los que tenía en el .docx.

Dependencias
    pip install -r requirements.txt     (pikepdf, pillow, numpy, pywin32)
    Sin ellas el motor LibreOffice sigue funcionando con la biblioteca
    estándar; lo que no corre es --verificar, la restauración y el motor Word.
    Ver README.md.
"""

from __future__ import annotations

import argparse
import ctypes
import itertools
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import zipfile
from pathlib import Path
from typing import Callable, Iterator

EXTENSIONES = {".docx", ".doc", ".docm", ".dotx", ".rtf", ".odt"}

# Segundos que la ventana se queda abierta al terminar bien, antes de cerrarse
# sola. Solo aplica cuando el .exe abrió su propia consola (doble clic).
SEGUNDOS_ANTES_DE_CERRAR = 3

# --- Opciones del exportador PDF de LibreOffice -----------------------------
# UseLosslessCompression : PNG/Flate en vez de JPEG  -> sin pérdida
# ReduceImageResolution  : False -> NO remuestrea (conserva los píxeles)
# Quality                : solo aplica si hubiera compresión con pérdida
FILTRO_PDF = {
    "UseLosslessCompression": {"type": "boolean", "value": True},
    "ReduceImageResolution": {"type": "boolean", "value": False},
    "Quality": {"type": "long", "value": 100},
    "ExportBookmarks": {"type": "boolean", "value": True},
}

RUTAS_SOFFICE = [
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    "/usr/bin/soffice",
    "/usr/local/bin/soffice",
]


class ErrorDeMotor(Exception):
    """El motor de conversión no arrancó (falta Word, falta pywin32, etc.)."""


def buscar_soffice() -> str | None:
    for nombre in ("soffice", "libreoffice"):
        ruta = shutil.which(nombre)
        if ruta:
            return ruta
    for ruta in RUTAS_SOFFICE:
        if os.path.exists(ruta):
            return ruta
    return None


def documentos(carpeta: Path, recursivo: bool) -> list[Path]:
    patron = "**/*" if recursivo else "*"
    return sorted(
        p for p in carpeta.glob(patron)
        if p.is_file()
        and p.suffix.lower() in EXTENSIONES
        and not p.name.startswith("~$")      # temporales de Word
    )


# --- Avance visible en la consola -------------------------------------------

class Progreso:
    """Una línea que se refresca sola con los segundos que lleva el documento.

    Convertir un .docx con capturas grandes tarda minutos; sin esto la consola
    parece congelada y no se sabe si el proceso sigue vivo.
    """

    def __init__(self) -> None:
        self.animado = bool(getattr(sys.stdout, "isatty", lambda: False)())
        self._hilo: threading.Thread | None = None
        self._fin = threading.Event()
        self._prefijo = ""
        self._accion = ""
        self._ancho = 0

    def iniciar(self, prefijo: str, accion: str) -> None:
        self._prefijo, self._accion, self._ancho = prefijo, accion, 0
        if not self.animado:
            print(f"{prefijo} ... {accion}", flush=True)
            return
        self._pintar(0.0)
        self._fin.clear()
        self._hilo = threading.Thread(target=self._latir, daemon=True)
        self._hilo.start()

    def accion(self, accion: str) -> None:
        self._accion = accion
        if not self.animado:
            print(f"{self._prefijo} ... {accion}", flush=True)

    def terminar(self, linea_final: str) -> None:
        self._detener()
        print(linea_final, flush=True)

    def cancelar(self) -> None:
        self._detener()

    def _detener(self) -> None:
        if not self.animado:
            return
        self._fin.set()
        if self._hilo is not None:
            self._hilo.join(timeout=1.5)
            self._hilo = None
        sys.stdout.write("\r" + " " * self._ancho + "\r")
        sys.stdout.flush()

    def _latir(self) -> None:
        t0 = time.time()
        while not self._fin.wait(0.5):
            self._pintar(time.time() - t0)

    def _pintar(self, segundos: float) -> None:
        linea = f"{self._prefijo} ... {self._accion} {segundos:.0f}s"
        self._ancho = max(self._ancho, len(linea))
        sys.stdout.write("\r" + linea.ljust(self._ancho))
        sys.stdout.flush()


# --- Motor LibreOffice ------------------------------------------------------

def convertir_libreoffice(archivos: list[Path], entrada: Path, salida: Path,
                          soffice: str, timeout: int,
                          al_iniciar: Callable[[Path], None] | None = None,
                          ) -> Iterator[tuple[Path, Path | str]]:
    filtro = "pdf:writer_pdf_Export:" + json.dumps(FILTRO_PDF, separators=(",", ":"))
    with tempfile.TemporaryDirectory(prefix="w2p_perfil_") as perfil:
        perfil_uri = Path(perfil).resolve().as_uri()
        for archivo in archivos:
            if al_iniciar is not None:
                al_iniciar(archivo)
            destino_dir = salida / archivo.parent.relative_to(entrada)
            destino_dir.mkdir(parents=True, exist_ok=True)
            destino = destino_dir / (archivo.stem + ".pdf")
            cmd = [
                soffice, f"-env:UserInstallation={perfil_uri}",
                "--headless", "--norestore", "--nolockcheck", "--nodefault",
                "--convert-to", filtro, "--outdir", str(destino_dir), str(archivo),
            ]
            try:
                proc = subprocess.run(cmd, capture_output=True, text=True,
                                      timeout=timeout)
            except subprocess.TimeoutExpired:
                yield archivo, f"tiempo agotado (> {timeout}s)"
                continue
            if destino.exists():
                yield archivo, destino
            else:
                detalle = (proc.stderr or proc.stdout or "").strip().splitlines()
                yield archivo, (detalle[-1] if detalle else "LibreOffice no generó el PDF")


# --- Motor Word (Windows) ---------------------------------------------------

def convertir_word(archivos: list[Path], entrada: Path, salida: Path,
                   al_iniciar: Callable[[Path], None] | None = None,
                   ) -> Iterator[tuple[Path, Path | str]]:
    try:
        import win32com.client as com
        import pythoncom
        import pywintypes
    except ImportError:
        raise ErrorDeMotor("El motor 'word' necesita pywin32:  pip install pywin32")

    WD_PDF = 17
    WD_PARA_IMPRESION = 0          # wdExportOptimizeForPrint: no reduce imágenes
    WD_EXPORT_CREATE_HEADING_BOOKMARKS = 1  # wdExportCreateHeadingBookmarks
    pythoncom.CoInitialize()
    try:
        app = com.DispatchEx("Word.Application")
    except Exception as exc:                             # noqa: BLE001
        pythoncom.CoUninitialize()
        raise ErrorDeMotor(
            f"No pude abrir Word ({exc}). Instala Word, o instala LibreOffice "
            "(https://www.libreoffice.org) para no depender de él.")
    app.Visible = False
    app.DisplayAlerts = 0
    try:
        for archivo in archivos:
            if al_iniciar is not None:
                al_iniciar(archivo)
            destino_dir = salida / archivo.parent.relative_to(entrada)
            destino_dir.mkdir(parents=True, exist_ok=True)
            destino = destino_dir / (archivo.stem + ".pdf")
            doc = None
            try:
                doc = app.Documents.Open(str(archivo.resolve()), ReadOnly=True,
                                         AddToRecentFiles=False)
                doc.ExportAsFixedFormat(
                    OutputFileName=str(destino.resolve()),
                    ExportFormat=WD_PDF,
                    OptimizeFor=WD_PARA_IMPRESION,
                    BitmapMissingFonts=False,
                    CreateBookmarks=WD_EXPORT_CREATE_HEADING_BOOKMARKS,
                )
                resultado: Path | str = destino if destino.exists() else "Word no generó el PDF"
            except Exception as exc:                     # noqa: BLE001
                resultado = f"Word: {exc}"
            finally:
                if doc is not None:
                    try:
                        doc.Close(SaveChanges=0)
                    except pywintypes.com_error as exc:
                        print(
                            f"Advertencia: Word desconectó el documento antes de "
                            f"cerrarlo ({exc}).",
                            file=sys.stderr,
                        )
            yield archivo, resultado
    finally:
        try:
            app.Quit()
        except pywintypes.com_error as exc:
            print(f"Advertencia: no pude cerrar la instancia de Word ({exc}).",
                  file=sys.stderr)
        finally:
            pythoncom.CoUninitialize()


# --- Verificación de calidad ------------------------------------------------

def medios_del_docx(docx: Path) -> tuple[list[tuple[int, int]], int]:
    """Dimensiones de las imágenes del .docx y cuántas ya venían en JPEG."""
    try:
        from PIL import Image
        Image.MAX_IMAGE_PIXELS = None
    except ImportError:
        return [], -1
    import io
    dims, jpegs = [], 0
    try:
        with zipfile.ZipFile(docx) as z:
            for nombre in z.namelist():
                if not nombre.startswith("word/media/"):
                    continue
                try:
                    with Image.open(io.BytesIO(z.read(nombre))) as im:
                        dims.append(im.size)
                        if im.format == "JPEG":
                            jpegs += 1
                except Exception:                        # noqa: BLE001
                    pass
    except zipfile.BadZipFile:
        return [], -1
    return dims, jpegs


def verificar(pdf: Path, origen: Path | None) -> list[str]:
    try:
        import pikepdf
    except ImportError:
        return ["no verificado (falta pikepdf: pip install pikepdf)"]

    LOSSY = {"/DCTDecode", "/JPXDecode"}
    lossy = 0
    dims: list[tuple[int, int]] = []
    vistos: set = set()
    with pikepdf.open(pdf) as doc:
        for pagina in doc.pages:
            xobjects = pagina.get("/Resources", {}).get("/XObject", {})
            for obj in xobjects.values():
                if obj.get("/Subtype") != "/Image":
                    continue
                if obj.objgen in vistos:
                    continue
                vistos.add(obj.objgen)
                filtros = obj.get("/Filter")
                if filtros is None:
                    nombres = []
                elif isinstance(filtros, pikepdf.Array):
                    nombres = [str(f) for f in filtros]
                else:
                    nombres = [str(filtros)]
                if any(n in LOSSY for n in nombres):
                    lossy += 1
                dims.append((int(obj.Width), int(obj.Height)))

    del_docx, jpegs_origen = ([], -1)
    if origen is not None and origen.suffix.lower() == ".docx":
        del_docx, jpegs_origen = medios_del_docx(origen)

    avisos = []
    if jpegs_origen >= 0 and lossy > jpegs_origen:
        avisos.append(f"{lossy - jpegs_origen} imagen(es) se recomprimieron a JPEG")
    elif jpegs_origen < 0 and lossy:
        avisos.append(f"{lossy} imagen(es) en JPEG (instala pillow para saber si ya venían así)")
    if del_docx:
        faltan = sorted(set(del_docx) - set(dims))
        grandes = [d for d in faltan if d[0] * d[1] > 250_000]
        if grandes:
            avisos.append(
                f"{len(grandes)} imagen(es) no conservan su tamano original "
                f"(p. ej. {grandes[0][0]}x{grandes[0][1]} px)"
            )
    if not avisos:
        pix = max(dims, default=(0, 0))
        extra = f", {jpegs_origen} ya venia(n) en JPEG desde el Word" if jpegs_origen > 0 else ""
        avisos.append(f"sin perdida, {len(dims)} imagen(es), la mayor {pix[0]}x{pix[1]} px{extra}")
    return avisos


# --- Consola: modo interactivo y cierre diferido ----------------------------

BANNER = r"""
+---------------------------------------------------------------+
|  word-2-pdf                                                   |
|  Convierte los Word de una carpeta a PDF sin degradar las     |
|  imagenes: sin remuestreo y sin recompresion a JPEG.          |
+---------------------------------------------------------------+
"""


def _ruta_de_proceso(pid: int) -> str | None:
    """Ruta del ejecutable de un proceso; None si no se pudo consultar."""
    k32 = ctypes.windll.kernel32
    k32.OpenProcess.argtypes = [ctypes.c_uint, ctypes.c_int, ctypes.c_uint]
    k32.OpenProcess.restype = ctypes.c_void_p
    k32.QueryFullProcessImageNameW.argtypes = [
        ctypes.c_void_p, ctypes.c_uint, ctypes.c_wchar_p,
        ctypes.POINTER(ctypes.c_uint)]
    k32.QueryFullProcessImageNameW.restype = ctypes.c_int
    k32.CloseHandle.argtypes = [ctypes.c_void_p]
    PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
    manija = k32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, 0, pid)
    if not manija:
        return None
    try:
        buf = ctypes.create_unicode_buffer(32768)
        largo = ctypes.c_uint(len(buf))
        if not k32.QueryFullProcessImageNameW(manija, 0, buf, ctypes.byref(largo)):
            return None
        return buf.value
    finally:
        k32.CloseHandle(manija)


def consola_propia() -> bool:
    """True si esta ventana de consola es nuestra (doble clic en el .exe).

    Si el programa se lanzó desde una terminal que ya existía, no tiene sentido
    entretenerla al final: esa ventana no se va a cerrar de todos modos.

    No basta con contar los procesos de la consola: el .exe de PyInstaller en
    modo onefile corre como dos procesos (el arranque y el programa), así que
    una consola recién creada tiene 2, no 1. Lo que sí distingue el caso es que
    todos los procesos de la consola sean este mismo ejecutable; en cuanto hay
    una shell colgada de ella (cmd, PowerShell, bash), la ventana no es nuestra.
    """
    if os.name != "nt":
        return False
    try:
        lista = (ctypes.c_uint * 32)()
        cuantos = ctypes.windll.kernel32.GetConsoleProcessList(lista, len(lista))
        if cuantos < 1 or cuantos > len(lista):
            return False                       # sin consola, o llena de gente
        mia = (_ruta_de_proceso(os.getpid()) or "?").lower()
        for pid in list(lista)[:cuantos]:
            if pid == os.getpid():
                continue
            ajena = _ruta_de_proceso(pid)
            if ajena is not None and ajena.lower() != mia:
                return False
        return True
    except Exception:                                    # noqa: BLE001
        return bool(getattr(sys, "frozen", False))


def titulo_consola(texto: str) -> None:
    if os.name == "nt":
        try:
            ctypes.windll.kernel32.SetConsoleTitleW(texto)
        except Exception:                                # noqa: BLE001
            pass


def elegir_carpeta() -> Path | None:
    """Pide la carpeta con el explorador; si no se puede, la pide escrita."""
    try:
        import tkinter as tk
        from tkinter import filedialog
        raiz = tk.Tk()
        raiz.withdraw()
        raiz.attributes("-topmost", True)
        print("Se abrio el explorador: elige la carpeta con los documentos...\n")
        elegida = filedialog.askdirectory(
            title="Elige la carpeta con los documentos de Word")
        raiz.destroy()
        return Path(elegida) if elegida else None
    except Exception:                                    # noqa: BLE001
        pass
    try:
        escrita = input("Ruta de la carpeta: ").strip().strip('"')
    except EOFError:
        return None
    return Path(escrita) if escrita else None


def preguntar_si(pregunta: str, por_omision: bool) -> bool:
    sufijo = "[S/n]" if por_omision else "[s/N]"
    try:
        respuesta = input(f"{pregunta} {sufijo}: ").strip().lower()
    except EOFError:
        return por_omision
    if not respuesta:
        return por_omision
    return respuesta[0] in "sy"


def modo_interactivo() -> list[str] | None:
    """Arma los argumentos preguntándoselos al usuario. None = canceló."""
    print(BANNER)
    carpeta = elegir_carpeta()
    if carpeta is None:
        print("No elegiste ninguna carpeta.")
        return None
    print(f"Carpeta: {carpeta}\n")
    argv = [str(carpeta)]
    if preguntar_si("Incluir subcarpetas?", False):
        argv.append("--recursive")
    if preguntar_si("Verificar la calidad de las imagenes al terminar?", True):
        argv.append("--verificar")
    print()
    return argv


def esperar_antes_de_cerrar(hubo_errores: bool) -> None:
    """Deja leer el resultado antes de que la ventana desaparezca."""
    if not consola_propia():
        return
    if hubo_errores:
        try:
            input("\nHubo errores (el detalle esta arriba). Enter para cerrar...")
        except EOFError:
            pass
        return
    for quedan in range(SEGUNDOS_ANTES_DE_CERRAR, 0, -1):
        sys.stdout.write(f"\rEsta ventana se cierra en {quedan}...")
        sys.stdout.flush()
        time.sleep(1)
    sys.stdout.write("\r" + " " * 34 + "\r")
    sys.stdout.flush()


# --- CLI --------------------------------------------------------------------

def mb(ruta: Path) -> str:
    return f"{ruta.stat().st_size / 1048576:.1f} MB"


def main() -> int:
    titulo_consola("word-2-pdf")
    try:
        sys.stdout.reconfigure(errors="replace")
        sys.stderr.reconfigure(errors="replace")
    except Exception:                                    # noqa: BLE001
        pass

    ap = argparse.ArgumentParser(
        description="Convierte los Word de una carpeta a PDF sin degradar las imágenes.")
    ap.add_argument("carpeta", type=Path, help="carpeta con los documentos")
    ap.add_argument("-o", "--salida", type=Path,
                    help="carpeta de salida (por omisión, la misma)")
    ap.add_argument("-r", "--recursive", action="store_true",
                    help="incluir subcarpetas")
    ap.add_argument("--engine", choices=("auto", "libreoffice", "word"), default="auto",
                    help="motor de conversión (auto = LibreOffice si está instalado)")
    ap.add_argument("--verificar", action="store_true",
                    help="revisar el PDF resultante y avisar si perdió calidad")
    ap.add_argument("--sin-restaurar", dest="restaurar", action="store_false",
                    help="no devolver al PDF las imágenes originales del .docx "
                         "(solo aplica al motor Word, que las degrada)")
    ap.add_argument("--sobrescribir", action="store_true",
                    help="rehacer PDFs que ya existan y estén al día")
    ap.add_argument("--timeout", type=int, default=1800,
                    help="segundos máximos por documento (por omisión 1800)")

    argv = sys.argv[1:]
    if not argv:                    # doble clic en el .exe, o `python word2pdf.py`
        argv = modo_interactivo()
        if argv is None:
            return 0
    args = ap.parse_args(argv)

    entrada = args.carpeta.expanduser().resolve()
    if not entrada.is_dir():
        print(f"No es una carpeta: {entrada}", file=sys.stderr)
        return 2
    salida = (args.salida.expanduser().resolve() if args.salida else entrada)
    salida.mkdir(parents=True, exist_ok=True)

    archivos = documentos(entrada, args.recursive)
    if not archivos:
        print(f"No encontré documentos de Word en {entrada}")
        return 0

    if not args.sobrescribir:
        pendientes = []
        for a in archivos:
            pdf = salida / a.parent.relative_to(entrada) / (a.stem + ".pdf")
            if pdf.exists() and pdf.stat().st_mtime >= a.stat().st_mtime:
                print(f"  = {a.name}  (el PDF ya está al día, se omite)")
            else:
                pendientes.append(a)
        if not pendientes:
            print(f"\nNada que hacer: los {len(archivos)} PDF ya están al día.")
            return 0
        archivos = pendientes

    motor = args.engine
    soffice = buscar_soffice()
    if motor == "auto":
        motor = "libreoffice" if soffice else ("word" if os.name == "nt" else "")
    if not motor:
        print("No encontré LibreOffice ni Word. Instala LibreOffice "
              "(https://www.libreoffice.org) o usa --engine word en Windows.",
              file=sys.stderr)
        return 3
    if motor == "libreoffice" and not soffice:
        print("No encontré el ejecutable soffice.", file=sys.stderr)
        return 3

    print(f"Motor: {motor}   Documentos: {len(archivos)}   Salida: {salida}\n")
    t0 = time.time()

    barra = Progreso()
    total = len(archivos)
    contador = itertools.count(1)

    def al_iniciar(archivo: Path) -> None:
        indice = next(contador)
        titulo_consola(f"word-2-pdf  [{indice}/{total}]  {archivo.name}")
        barra.iniciar(f"  [{indice}/{total}] {archivo.name}", "convirtiendo")

    if motor == "libreoffice":
        flujo = convertir_libreoffice(archivos, entrada, salida, soffice,
                                      args.timeout, al_iniciar)
    else:
        flujo = convertir_word(archivos, entrada, salida, al_iniciar)

    # Word remuestrea a 220 ppp y recomprime a JPEG sin forma de impedirlo, así
    # que al terminar se le devuelven al PDF las imágenes originales del .docx.
    # LibreOffice ya exporta sin pérdida y no lo necesita.
    reparar = args.restaurar and motor == "word"

    ok = fallos = 0
    try:
        for archivo, r in flujo:
            if isinstance(r, Path):
                ok += 1
                notas = []
                if reparar and archivo.suffix.lower() == ".docx":
                    barra.accion("restaurando imagenes")
                    try:
                        import restaurar_imagenes
                        notas.append(restaurar_imagenes.restaurar(
                            r, archivo, barra.accion).resumen())
                    except Exception as exc:             # noqa: BLE001
                        notas.append(f"no pude restaurar las imagenes: {exc}")
                if args.verificar:
                    barra.accion("verificando")
                    notas.extend(verificar(r, archivo))
                linea = f"  OK {archivo.name}  ->  {r.name}  ({mb(r)})"
                for nota in notas:
                    linea += "\n       " + nota
                barra.terminar(linea)
            else:
                fallos += 1
                barra.terminar(f"  !! {archivo.name}  ->  {r}")
    except ErrorDeMotor as exc:
        barra.cancelar()
        print(f"\n{exc}", file=sys.stderr)
        return 3
    except BaseException:
        barra.cancelar()
        flujo.close()
        raise

    titulo_consola("word-2-pdf")
    print(f"\n{ok} convertido(s), {fallos} con error, en {time.time() - t0:.0f}s")
    return 0 if fallos == 0 else 1


if __name__ == "__main__":
    try:
        codigo = main()
    except KeyboardInterrupt:
        print("\nCancelado.")
        codigo = 130
    except Exception:                                    # noqa: BLE001
        import traceback
        traceback.print_exc()
        codigo = 1
    esperar_antes_de_cerrar(codigo not in (0, 130))
    raise SystemExit(codigo)
