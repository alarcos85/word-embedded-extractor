#!/usr/bin/env python3
"""Extract embedded files and media from Word Open XML documents."""

from __future__ import annotations

import argparse
import csv
import hashlib
import io
import json
import os
import posixpath
import re
import sys
import zipfile
from pathlib import Path, PurePosixPath
from typing import Any
from urllib.parse import unquote
from xml.etree import ElementTree as ET

import olefile
from oletools.oleobj import OleNativeStream

__version__ = "2.0.0"

WORD_EXTENSIONS = {".docx", ".docm", ".dotx", ".dotm"}
CFB_SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")
DEFAULT_MAX_MIB = 256
RESERVED = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}
RECORD_FIELDS = ("category", "source_part", "stream", "path", "bytes", "sha256", "method")


def clean_filename(value: str | None, fallback: str = "file") -> str:
    name = str(value or "").replace("\\", "/").split("/")[-1]
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip(" .")
    if not name or name in (".", ".."):
        name = fallback
    if name.split(".")[0].upper() in RESERVED:
        name = "_" + name
    if len(name) > 140:
        suffix = Path(name).suffix[:20]
        name = name[:140 - len(suffix)] + suffix
    return name


def write_unique(directory: Path, name: str, data: bytes) -> Path:
    directory.mkdir(parents=True, exist_ok=True)
    name = clean_filename(name)
    target = directory / name
    suffix = Path(name).suffix
    stem = Path(name).stem
    counter = 2
    while True:
        try:
            with target.open("xb") as handle:
                handle.write(data)
            return target
        except FileExistsError:
            target = directory / f"{stem}_{counter}{suffix}"


def new_output_directory(source: Path, destination: Path | None) -> Path:
    parent = destination.resolve() if destination else source.parent
    parent.mkdir(parents=True, exist_ok=True)
    base = clean_filename(source.stem) + "_EXTRAIDO"
    counter = 1
    while True:
        folder = parent / (base if counter == 1 else f"{base}_{counter}")
        try:
            folder.mkdir()
            return folder
        except FileExistsError:
            counter += 1


def pdf_payload(data: bytes) -> bytes | None:
    start = data.find(b"%PDF-", 0, 1024)
    if start < 0:
        return None
    end = data.rfind(b"%%EOF", start)
    if end < 0:
        return None
    if start == 0:
        return data
    # A wrapper may add bytes before the PDF. Keep every incremental revision.
    return data[start:end + 5] + b"\n"


def zip_extension(data: bytes) -> str | None:
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            members = set(archive.namelist())
            if "word/document.xml" in members:
                return ".docm" if "word/vbaProject.bin" in members else ".docx"
            if "xl/workbook.bin" in members:
                return ".xlsb"
            if "xl/workbook.xml" in members:
                return ".xlsm" if "xl/vbaProject.bin" in members else ".xlsx"
            if "ppt/presentation.xml" in members:
                return ".pptm" if "ppt/vbaProject.bin" in members else ".pptx"
            if "visio/document.xml" in members:
                return ".vsdm" if "visio/vbaProject.bin" in members else ".vsdx"
            if "mimetype" in members:
                with archive.open("mimetype") as handle:
                    mime = handle.read(128).strip()
                odf = {
                    b"application/vnd.oasis.opendocument.text": ".odt",
                    b"application/vnd.oasis.opendocument.spreadsheet": ".ods",
                    b"application/vnd.oasis.opendocument.presentation": ".odp",
                    b"application/vnd.oasis.opendocument.graphics": ".odg",
                }
                if mime in odf:
                    return odf[mime]
            return ".zip"
    except (zipfile.BadZipFile, RuntimeError, OSError):
        return None


def native_ole_extension(ole: olefile.OleFileIO) -> str | None:
    root = {entry[0].casefold() for entry in ole.listdir() if len(entry) == 1}
    if "visiodocument" in root:
        return ".vsd"
    if "worddocument" in root:
        return ".doc"
    if "workbook" in root or "book" in root:
        return ".xls"
    if "powerpoint document" in root:
        return ".ppt"
    return None


def identify(data: bytes) -> str | None:
    if data.startswith(CFB_SIGNATURE):
        try:
            with olefile.OleFileIO(io.BytesIO(data)) as ole:
                return native_ole_extension(ole)
        except (OSError, ValueError):
            return None
    if data.startswith(b"PK"):
        return zip_extension(data)
    if data.startswith(b"%PDF-"):
        return ".pdf" if pdf_payload(data) is not None else None
    signatures = (
        (b"\x89PNG\r\n\x1a\n", ".png"), (b"\xff\xd8\xff", ".jpg"),
        (b"GIF87a", ".gif"), (b"GIF89a", ".gif"), (b"BM", ".bmp"),
        (b"II*\x00", ".tif"), (b"MM\x00*", ".tif"),
        (b"{\\rtf", ".rtf"), (b"7z\xbc\xaf\x27\x1c", ".7z"),
        (b"Rar!\x1a\x07", ".rar"), (b"\x1f\x8b", ".gz"),
        (b"MSCF", ".cab"), (b"SQLite format 3\x00", ".sqlite"),
    )
    for signature, extension in signatures:
        if data.startswith(signature):
            return extension
    return None


def safe_csv_cell(value: Any) -> str:
    # Opening an inventory in Excel should not evaluate a file name as a formula.
    text = str(value if value is not None else "")
    if text.lstrip().startswith(("=", "+", "-", "@")) or text.startswith(("\t", "\r", "\n")):
        return "'" + text
    return text


def add_record(
    report: dict, out: Path, category: str, part: str, name: str,
    data: bytes, method: str, stream: str = "", subfolder: str = "",
) -> dict:
    folders = {
        "recovered": "Archivos_recuperados",
        "original": "Objetos_originales",
        "media": "Imagenes_y_previsualizaciones",
        "stream": "Flujos_OLE",
    }
    directory = out / folders[category]
    if subfolder:
        directory /= clean_filename(subfolder)
    path = write_unique(directory, name, data)
    record = {
        "category": category,
        "source_part": part,
        "stream": stream,
        "path": path.relative_to(out).as_posix(),
        "bytes": len(data),
        "sha256": hashlib.sha256(data).hexdigest(),
        "method": method,
    }
    report["files"].append(record)
    return record


def check_limit(size: int, maximum: int, item: str) -> None:
    if maximum and size > maximum:
        raise ValueError(f"{item}: {size} bytes supera el límite configurado de {maximum} bytes")


def relationship_source(name: str) -> str:
    # word/_rels/document.xml.rels -> word/document.xml
    path = PurePosixPath(name)
    return (path.parent.parent / path.name.removesuffix(".rels")).as_posix()


def inventory_relationships(archive: zipfile.ZipFile, report: dict) -> set[str]:
    parts = set()
    for name in archive.namelist():
        if not (name.startswith("word/") and name.endswith(".rels")):
            continue
        try:
            check_limit(archive.getinfo(name).file_size, 4 * 1024 * 1024, name)
            root = ET.fromstring(archive.read(name))
            source = relationship_source(name)
            for rel in root:
                type_name = rel.get("Type", "").rsplit("/", 1)[-1]
                if type_name not in {"oleObject", "package"}:
                    continue
                target = rel.get("Target", "")
                info = {
                    "source": source, "id": rel.get("Id", ""), "type": type_name,
                    "target": target,
                }
                if rel.get("TargetMode", "").casefold() == "external":
                    report["external_links"].append(info)
                    continue
                target = unquote(target).replace("\\", "/")
                if target.startswith("/"):
                    resolved = posixpath.normpath(target.lstrip("/"))
                else:
                    resolved = posixpath.normpath(posixpath.join(posixpath.dirname(source), target))
                if resolved.startswith("../") or resolved == "..":
                    report["warnings"].append(f"Relación fuera del paquete ignorada: {name}")
                    continue
                info["part"] = resolved
                report["relationships"].append(info)
                if resolved in archive.namelist() and not resolved.endswith("/"):
                    parts.add(resolved)
                else:
                    report["warnings"].append(f"Objeto relacionado no encontrado: {resolved}")
        except (ET.ParseError, OSError, ValueError, RuntimeError) as exc:
            report["warnings"].append(f"{name}: {exc}")
    return parts


def read_stream(ole: olefile.OleFileIO, entry: list[str], maximum: int) -> bytes:
    check_limit(ole.get_size(entry), maximum, "/".join(entry))
    return ole.openstream(entry).read()


def recover_ole(
    raw: bytes, original_name: str, report: dict, obj: dict, out: Path,
    maximum: int, dump_streams: bool,
) -> None:
    part = obj["part"]
    stem = Path(original_name).stem
    start_count = len(report["files"])
    extracted: set[str] = set()

    def keep(name: str, data: bytes, method: str, stream: str = "") -> None:
        digest = hashlib.sha256(data).hexdigest()
        if digest in extracted:
            return
        extracted.add(digest)
        rec = add_record(report, out, "recovered", part, name, data, method, stream)
        obj["recovered"].append(rec["path"])

    with olefile.OleFileIO(io.BytesIO(raw)) as ole:
        entries = ole.listdir(streams=True, storages=False)
        native = native_ole_extension(ole)
        obj["ole_class_id"] = str(ole.root.clsid)
        if native:
            # Visio/Office clásicos son archivos CFB completos, no un solo flujo.
            keep(stem + native, raw, "native_ole")

        for entry in entries:
            label = "/".join(entry)
            leaf = entry[-1].casefold()
            try:
                if leaf in ("\x01ole10native", "ole10native"):
                    data = read_stream(ole, entry, maximum)
                    package = OleNativeStream(data)
                    if package.is_link:
                        obj["warnings"].append(f"Vínculo OLE sin datos: {label}")
                        continue
                    payload = package.data
                    if payload is None or len(payload) != package.actual_size:
                        raise ValueError("Tamaño del fichero Ole10Native inconsistente")
                    name = clean_filename(package.filename, stem + "_adjunto")
                    kind = identify(payload)
                    if not Path(name).suffix and kind:
                        name += kind
                    keep(name, payload, "ole10native", label)
                elif leaf in ("contents", "package"):
                    data = read_stream(ole, entry, maximum)
                    kind = identify(data)
                    if kind:
                        keep(stem + kind, data, "ole_stream", label)
                    else:
                        # Acrobat puede almacenar un PDF con un pequeño prefijo.
                        payload = pdf_payload(data) if not data.startswith((CFB_SIGNATURE, b"PK")) else None
                        if payload is not None:
                            keep(stem + ".pdf", payload, "pdf_stream", label)
                        else:
                            obj["warnings"].append(f"Flujo sin formato reconocido: {label}")
            except Exception as exc:
                obj["warnings"].append(f"{label}: {exc}")

        # El original CFB siempre se conserva. Los flujos no reconocidos
        # se guardan automáticamente; --dump-streams conserva todos.
        if dump_streams or len(report["files"]) == start_count:
            for index, entry in enumerate(entries, 1):
                label = "/".join(entry)
                try:
                    data = read_stream(ole, entry, maximum)
                    rec = add_record(report, out, "stream", part,
                                     f"{index:03d}_{clean_filename('_'.join(entry))}.bin",
                                     data, "raw_ole_stream", label, subfolder=stem)
                    obj["streams"].append(rec["path"])
                except Exception as exc:
                    obj["warnings"].append(f"{label}: {exc}")


def write_reports(out: Path, report: dict) -> None:
    (out / "Informe_extraccion.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    with (out / "Inventario_archivos.csv").open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=RECORD_FIELDS, delimiter=";")
        writer.writeheader()
        for row in report["files"]:
            writer.writerow({key: safe_csv_cell(row.get(key)) for key in RECORD_FIELDS})


def extract_document(
    source: str | Path, destination: str | Path | None = None,
    *, include_media: bool = True, dump_streams: bool = False,
    max_mib: int = DEFAULT_MAX_MIB, quiet: bool = False,
) -> tuple[Path, dict]:
    source = Path(source).expanduser().resolve()
    if not source.is_file():
        raise ValueError(f"No existe el documento: {source}")
    if max_mib < 0:
        raise ValueError("El límite debe ser mayor o igual que cero.")
    maximum = max_mib * 1024 * 1024
    if not zipfile.is_zipfile(source):
        raise ValueError("Se necesita un documento Word moderno y no cifrado: DOCX, DOCM, DOTX o DOTM.")
    report: dict = {
        "version": __version__,
        "document": source.name,
        "objects": [],
        "files": [],
        "relationships": [],
        "external_links": [],
        "warnings": [],
    }

    with zipfile.ZipFile(source) as archive:
        if "word/document.xml" not in archive.namelist():
            raise ValueError("El archivo ZIP no contiene la estructura de un documento Word.")
        out = new_output_directory(source, Path(destination).expanduser() if destination else None)
        related = inventory_relationships(archive, report)
        # Iterar entradas, no extraer el ZIP de forma directa al disco.
        seen = set()
        for info in archive.infolist():
            part = info.filename
            if info.is_dir():
                continue
            is_object = part.startswith("word/embeddings/") or part in related
            is_media = part.startswith("word/media/") and include_media
            if not (is_object or is_media):
                continue
            if part in seen:
                report["warnings"].append(f"Entrada duplicada en el ZIP: {part}")
            seen.add(part)
            name = clean_filename(PurePosixPath(part).name)
            obj: dict = {"part": part, "status": "not_recovered", "original": None,
                         "recovered": [], "streams": [], "warnings": []}
            if is_object:
                report["objects"].append(obj)
            try:
                check_limit(info.file_size, maximum, part)
                raw = archive.read(info)
                if is_media and not is_object:
                    add_record(report, out, "media", part, name, raw, "ooxml_media")
                    continue
                original = add_record(report, out, "original", part, name, raw, "ooxml_part")
                obj["original"] = original["path"]
                original_name = Path(original["path"]).name
                if raw.startswith(CFB_SIGNATURE):
                    recover_ole(raw, original_name, report, obj, out, maximum, dump_streams)
                else:
                    kind = identify(raw)
                    suffix = Path(name).suffix.lower()
                    if kind:
                        recovered_name = (Path(original_name).stem + kind
                                          if suffix in ("", ".bin", ".ole") else name)
                    elif suffix not in ("", ".bin", ".ole"):
                        recovered_name = name
                        obj["warnings"].append("Extensión conservada sin verificar internamente el formato.")
                    else:
                        recovered_name = ""
                        obj["warnings"].append("Formato no identificado; original conservado.")
                    if recovered_name:
                        rec = add_record(report, out, "recovered", part, recovered_name, raw, "ooxml_direct")
                        obj["recovered"].append(rec["path"])
                obj["status"] = "recovered" if obj["recovered"] else "not_recovered"
                if not quiet:
                    status = obj["status"]
                    print(f"[{status}] {part}")
                    for item in obj["recovered"]:
                        print(f"  {item}")
            except Exception as exc:
                if is_object:
                    obj["warnings"].append(str(exc))
                    obj["status"] = "error"
                else:
                    report["warnings"].append(f"{part}: {exc}")
                if not quiet:
                    print(f"[error] {part}: {exc}", file=sys.stderr)

    report["summary"] = {
        "objects": len(report["objects"]),
        "objects_recovered": sum(bool(obj["recovered"]) for obj in report["objects"]),
        "objects_without_recovery": sum(not obj["recovered"] for obj in report["objects"]),
        "files_recovered": sum(rec["category"] == "recovered" for rec in report["files"]),
        "media": sum(rec["category"] == "media" for rec in report["files"]),
        "originals": sum(rec["category"] == "original" for rec in report["files"]),
        "raw_streams": sum(rec["category"] == "stream" for rec in report["files"]),
        "external_links": len(report["external_links"]),
        "warnings": len(report["warnings"]) + sum(len(obj["warnings"]) for obj in report["objects"]),
    }
    write_reports(out, report)
    return out, report


def select_sources(paths: list[str], recursive: bool) -> list[Path]:
    result = []
    seen = set()
    for item in paths:
        path = Path(item).expanduser()
        if path.is_dir():
            candidates = path.rglob("*") if recursive else path.glob("*")
            candidates = sorted(p for p in candidates if p.is_file() and p.suffix.lower() in WORD_EXTENSIONS
                                and not p.name.startswith("~$")
                                and not any(re.search(r"_EXTRAIDO(?:_\d+)?$", x, re.I)
                                            or x in {".git", ".venv", "__pycache__"}
                                            for x in p.relative_to(path).parts[:-1]))
        else:
            candidates = [path]
        for candidate in candidates:
            normalized = candidate.resolve()
            if normalized not in seen:
                result.append(normalized)
                seen.add(normalized)
    return result


def display_summary(out: Path, report: dict) -> str:
    summary = report["summary"]
    return (
        f"{out}\n"
        f"  Objetos: {summary['objects']} | Recuperados: {summary['objects_recovered']} | "
        f"Sin recuperar: {summary['objects_without_recovery']}\n"
        f"  Archivos: {summary['files_recovered']} | Imágenes: {summary['media']} | "
        f"Vínculos externos: {summary['external_links']} | Avisos: {summary['warnings']}"
    )


def run_gui(options: argparse.Namespace) -> int:
    import tkinter as tk
    from tkinter import filedialog, messagebox

    root = tk.Tk()
    root.withdraw()
    try:
        sources = filedialog.askopenfilenames(
            title="Seleccionar documentos Word",
            filetypes=[("Word moderno", "*.docx *.docm *.dotx *.dotm"), ("Todos", "*.*")],
        )
        if not sources:
            return 0
        destination = options.output
        if not destination and messagebox.askyesno(
            "Destino", "¿Elegir una carpeta de destino?\nSi eliges No, se guardará junto a cada Word."
        ):
            destination = filedialog.askdirectory(title="Carpeta de destino") or None
        summaries, failures = [], []
        partial = False
        for source in sources:
            try:
                out, report = extract_document(
                    source, destination, include_media=not options.no_media,
                    dump_streams=options.dump_streams, max_mib=options.max_mib,
                )
                summaries.append(display_summary(out, report))
                partial = partial or bool(report["summary"]["objects_without_recovery"])
            except Exception as exc:
                failures.append(f"{Path(source).name}: {exc}")
        message = "\n\n".join(summaries + failures)
        if failures or partial:
            messagebox.showwarning("Extracción finalizada con elementos pendientes", message)
        else:
            messagebox.showinfo("Extracción finalizada", message)
        return 1 if failures or partial else 0
    finally:
        root.destroy()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Extrae objetos y archivos incrustados en documentos Word modernos."
    )
    parser.add_argument("paths", nargs="*", help="Documentos o carpetas con documentos Word.")
    parser.add_argument("-o", "--output", help="Directorio padre de las carpetas de extracción.")
    parser.add_argument("-r", "--recursive", action="store_true", help="Buscar Word en subcarpetas.")
    parser.add_argument("--no-media", action="store_true", help="No extraer imágenes ni vistas previas.")
    parser.add_argument("--dump-streams", action="store_true", help="Guardar todos los flujos OLE.")
    parser.add_argument("--max-mib", type=int, default=DEFAULT_MAX_MIB,
                        help="Límite por parte/flujo en MiB (256 por defecto; 0 sin límite).")
    parser.add_argument("--version", action="version", version=__version__)
    options = parser.parse_args(argv)
    if options.max_mib < 0:
        parser.error("--max-mib debe ser mayor o igual que cero")
    if not options.paths:
        try:
            return run_gui(options)
        except Exception as exc:
            print(f"No se pudo iniciar el selector: {exc}\n"
                  "Usa python extractor.py archivo.docx", file=sys.stderr)
            return 1
    sources = select_sources(options.paths, options.recursive)
    if not sources:
        print("No se encontraron documentos Word compatibles.", file=sys.stderr)
        return 1
    errors = 0
    for source in sources:
        try:
            out, report = extract_document(
                source, options.output, include_media=not options.no_media,
                dump_streams=options.dump_streams, max_mib=options.max_mib,
            )
            print(display_summary(out, report))
            if report["summary"]["objects_without_recovery"]:
                errors += 1
        except Exception as exc:
            print(f"[error] {source}: {exc}", file=sys.stderr)
            errors += 1
    return 1 if errors else 0


if __name__ == "__main__":
    raise SystemExit(main())
