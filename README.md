# Word2PDF

Convert every Word document in a folder to PDF **without degrading the images**.

*[Leer en español](README.es.md)*

[![Latest release](https://img.shields.io/github/v/release/gibran-ojeda/Word2PDF?label=release)](https://github.com/gibran-ojeda/Word2PDF/releases/latest)

**[Download `word2pdf.exe`](https://github.com/gibran-ojeda/Word2PDF/releases/latest/download/word2pdf.exe)** — one file, no Python, nothing to install.

## Where it came from

From delivering evidence logbooks: documents with dozens of screenshots where
the PDF has to look exactly like the Word file. The screenshots came out blurry
when zoomed in, and it was not a matter of picking better export settings —
Word **always** downsamples images to 220 dpi and recompresses them to JPEG,
and its automation API exposes no option to turn that off.

## What it does

It lets Word build the PDF — so the pagination is exactly the one you see in
Word — and then puts the original images from the `.docx` back into it.

![Same table, before and after](docs/comparison-table.png)

The bytes are copied verbatim whenever possible: a PNG's IDAT is already in the
format PDF calls Flate with predictor 15, and a baseline JPEG goes straight in
as DCTDecode. The image in the PDF ends up bit-for-bit identical to the one
inside the Word file, never decoded and never recompressed.

![Same console output, before and after](docs/comparison-console.png)

On a dark background the JPEG artifacts are the most visible, as halos around
the letters.

Each image is matched to its original **by content, not by position**: a 32x32
fingerprint shortlists candidates and a 256x256 comparison confirms the winner.
An evidence document contains many nearly identical screenshots, and putting one
where it does not belong would be worse than leaving it pixelated — so when in
doubt it is left alone and reported.

Measured on `word-test/documento-de-prueba.docx`, included in this repo:

| | Images in the PDF | Compression | Size |
|---|---|---|---|
| Word as-is | 1210x680 px | JPEG | 738 KB |
| **Word2PDF** | **1920x1080 px** | **lossless** | **781 KB** |

On a real 127 MB document with 304 screenshots: 32.4 MB degraded against
119.4 MB intact. The PDF is much heavier, and that is the whole point.

If **LibreOffice** is installed it is used as the engine and none of the above
is needed: it exports losslessly to begin with. Word is the fallback when
LibreOffice is not there.

## How to run it

> The command line and the prompts are in Spanish, since that is the language
> this tool was written for. The table below translates every option.

### With the executable

Download it from [Releases](https://github.com/gibran-ojeda/Word2PDF/releases/latest)
or build it with `construir_exe.bat`.

**Double-click** it and a console opens: it asks for the folder through the
Windows file picker, asks whether to include subfolders and whether to verify
image quality, reports document by document, and closes itself 3 seconds after
finishing. If something failed it waits for you to press Enter instead. You can
also drop a folder onto it.

From a terminal it behaves like any command line program:

```bat
word2pdf.exe "C:\path\to\the\folder" --recursive --verificar
```

It is unsigned, so the first time Windows SmartScreen will warn you:
*More info* → *Run anyway*.

### From source

You need **Python 3.10 or newer** and **LibreOffice or Word**:

```bat
py -3 -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python word2pdf.py "C:\path\to\the\folder" --verificar
```

On Linux or macOS, `python3 -m venv .venv && source .venv/bin/activate`.

### Options

| Option | What it does |
|---|---|
| `-o, --salida` | output folder (defaults to the input one) |
| `-r, --recursive` | include subfolders, mirroring the structure |
| `--verificar` | inspect the PDF and report any image that lost quality |
| `--engine word` | force Word even if LibreOffice is installed |
| `--sin-restaurar` | do not put the original images back into the PDF |
| `--sobrescribir` | redo PDFs that already exist and are up to date |
| `--timeout N` | seconds allowed per document (1800 by default) |

It processes `.docx`, `.doc`, `.docm`, `.dotx`, `.rtf` and `.odt`, and skips the
`~$...` temporary files Word leaves behind while a document is open.

## Publishing a release

Pushing a tag is enough: `.github/workflows/release.yml` builds the binary on a
clean Windows runner, from the tagged source, and attaches it to the release.

```bat
git tag -a v1.0.0 -m "First public version"
git push origin v1.0.0
```

## License

MIT. See [LICENSE](LICENSE).
