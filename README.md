# Word Embedded Extractor

**English** | [Español](README.es.md)

A Python utility for recovering attachments, OLE objects and images embedded in Microsoft Word documents. It is designed for cases where Word cannot open an embedded file or where saving each object individually is impractical.

Extraction runs locally. Microsoft Word, Adobe Acrobat and Microsoft Visio are not required, and the original document is not modified.

The graphical interface, program messages and output folder names are currently in Spanish.

## Compatibility

| Item | How it is handled |
|---|---|
| Input documents | Unencrypted DOCX, DOCM, DOTX and DOTM |
| OLE attachments (Ole10Native) | Recovers the original file bytes and the stored filename, when available |
| Acrobat PDFs | Extracts the PDF from the CONTENTS stream or a compatible package |
| Legacy Visio, Word, Excel and PowerPoint | Identifies native OLE containers and preserves the complete container |
| VSDX, DOCX, XLSX, PPTX and related formats | Identifies embedded Office Open XML packages |
| Other attachments | Recovers packaged files, including TXT, ZIP and other formats |
| Images | Extracts files from word/media, including possible object previews |
| Unrecognized objects | Preserves the original objects and available OLE streams |
| Links to external files | Lists them in the report without accessing their targets |

Not every OLE object contains a standalone file. Linked, encrypted, damaged or unrecognized objects may not be recoverable.

## Requirements

- Python 3.10 or later.
- The dependencies listed in `requirements.txt`.
- Tkinter, usually included with Python on Windows, for the graphical file picker. Tkinter is not required for command-line operation.

## Installation

Clone or download the repository and open a terminal in its root directory.

### Windows (PowerShell)

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

There is no need to activate the virtual environment or change the PowerShell execution policy.

### Linux and macOS

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
```

## Usage

### Graphical file picker

Run the program without arguments. Select one or more Word documents and choose an output directory. If no destination is specified, an output folder is created alongside each document.

```powershell
.\.venv\Scripts\python.exe extractor.py
```

### Extract a single document

```powershell
.\.venv\Scripts\python.exe extractor.py "C:\Documentos\informe.docx"
```

### Extract all Word documents in a directory

```powershell
.\.venv\Scripts\python.exe extractor.py "C:\Documentos" --recursive
```

Directory scanning includes the supported file extensions, excludes temporary Word files and skips previous extraction folders.

### Specify an output directory

```powershell
.\.venv\Scripts\python.exe extractor.py "C:\Documentos\informe.docx" -o "C:\Salida"
```

### Save all OLE streams

```powershell
.\.venv\Scripts\python.exe extractor.py "C:\Documentos\informe.docx" --dump-streams
```

### Available options

| Argument | Description |
|---|---|
| `-o, --output` | Parent directory for the extraction folders |
| `-r, --recursive` | Searches for Word documents in subdirectories |
| `--no-media` | Skips images and previews |
| `--dump-streams` | Exports all OLE streams; by default, streams are saved when an object cannot be identified |
| `--max-mib N` | Maximum size per part or stream. Default: 256 MiB; 0 disables the limit |
| `--version` | Shows the program version |
| `-h, --help` | Shows command-line help |

On Unix systems, use `python3 extractor.py` with the appropriate file paths instead of the Windows examples. If you have created a virtual environment, use its Python interpreter.

## Output files

For a document named `informe.docx`, the tool creates the following directory structure:

```text
informe_EXTRAIDO/
├── Archivos_recuperados/
├── Objetos_originales/
├── Imagenes_y_previsualizaciones/
├── Flujos_OLE/
├── Informe_extraccion.json
└── Inventario_archivos.csv
```

Directories for extracted content are created as needed.

- **Archivos_recuperados:** identified and extracted files, retaining their original names when available in object metadata.
- **Objetos_originales:** a copy of each embedded part read from the Word document, even when it cannot be interpreted.
- **Imagenes_y_previsualizaciones:** graphics stored within the Word document.
- **Flujos_OLE:** binary streams for manual examination of unrecognized objects, or all streams when requested.
- **Informe_extraccion.json:** a summary of extraction results, relationships, external links, recovered objects and warnings.
- **Inventario_archivos.csv:** an inventory of written files, including their extraction method, size and SHA-256 hash.

Existing results are never overwritten. Repeated runs create numbered output directories, and a suffix is added to duplicate filenames to preserve both files.

The exit code is 0 when no unrecovered objects or document errors are detected, and 1 if any objects remain unrecovered or errors occur. External links and other warnings are recorded in the report.

## How it works

1. Opens the Word document as an Office Open XML ZIP package.
2. Examines the parts under `word/embeddings/` and the relationships associated with embedded objects and packages.
3. Identifies file formats from their bytes rather than relying solely on file extensions.
4. For OLE objects, reads their streams using `olefile`. Uses `oletools` to interpret files packaged in Ole10Native streams.
5. Recovers identified files, preserves original objects and records extraction results and SHA-256 hashes.

The extraction process does not activate OLE objects, run macros or launch recovered files. It does not resolve or download external links.

## Tests

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

The tests generate their own temporary files without using real documents. They cover PDF extraction, OLE packages, identification and preservation of legacy Visio and Office containers, modern Office packages, duplicate filenames, unknown objects, inventory records, size limits and batch processing.

Synthetic binary containers verify extraction and byte preservation, not how the diagrams render in Visio or Office.

The GitHub Actions workflow runs the same tests on Windows and Ubuntu with Python 3.10 and 3.12.

## Security considerations

- Documents do not need to be sent to any external service.
- Do not automatically open or execute attachments recovered from untrusted documents.
- Hashes allow you to verify whether inventoried files have changed; they do not establish that the contents are safe.
- Reports may include filenames and internal link paths. Do not publish analyzed documents, extracted files or their reports in public repositories.
- The size limit offers protection against excessively large files but does not provide complete isolation. Use an isolated environment when working with untrusted documents.

## Limitations

- Only modern, unencrypted Word documents are supported as input. Convert legacy DOC files to DOCX before using the tool.
- A file linked from Word may not be stored within the document. Links are listed in the inventory but are not downloaded or accessed.
- The original filename may not be stored in the container. In this case, the internal part name and an identified extension are used.
- Recovery of a native OLE object preserves its container, but does not guarantee that an application can render a damaged or incompatible file.
- Some proprietary formats or unrecognized variants require manual analysis. The available original objects are retained for further examination.
- Signature-based format identification is not a full integrity check or malware scan.

## Versions

**2.0.0**

Multi-document extraction, improved format and relationship detection, JSON and CSV inventories with SHA-256 hashes, duplicate filename handling, an option to save all OLE streams, configurable size limits and automated tests.

## Dependencies

- [olefile](https://github.com/decalage2/olefile): reading OLE/CFB containers.
- [oletools](https://github.com/decalage2/oletools): interpreting embedded OLE objects and packages.
