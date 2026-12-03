#!/usr/bin/env python3
"""Remove a marked, generated-only work directory while preserving the final PPTX
(and companion source PDF for literature-sharing deliveries).

Dry-run by default. Work-directory ownership must be established by the caller;
the marker is created when the isolated work directory is first set up.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
from pathlib import Path
import posixpath
import re
import stat
from urllib.parse import unquote
import xml.etree.ElementTree as ET
from zipfile import BadZipFile, ZipFile

MARKER = ".ppt-consultant-work.json"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
EMBEDDED_TYPES = {"image", "audio", "video", "media", "oleObject", "package", "externalLinkPath"}
CLOSING_RE = re.compile(r"谢谢|感谢|致谢|thank\s*you|thanks|q\s*&\s*a|提问|交流", re.IGNORECASE)
CONCLUSION_RE = re.compile(r"结论|作者结论|研究结论|总结|小结|conclusion|take[- ]?home|summary", re.IGNORECASE)


def absolute_without_symlinks(value):
    path = Path(os.path.abspath(Path(value).expanduser()))
    # macOS exposes its system temporary directories through these aliases.
    system_aliases = {Path("/var"), Path("/tmp"), Path("/etc")}
    if any(p.is_symlink() and p not in system_aliases for p in (path, *path.parents)):
        raise ValueError(f"Work/final path must not contain symlinks: {path}")
    return path.resolve(strict=True)


def digest(path):
    result = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            result.update(chunk)
    return result.hexdigest()


def validate_final(path):
    if not path.is_file() or path.suffix.lower() != ".pptx":
        raise ValueError("Final must be an existing .pptx file")
    with ZipFile(path) as package:
        if package.testzip():
            raise ValueError("Final PPTX failed its ZIP integrity check")
        names = set(package.namelist())
        if not {"[Content_Types].xml", "ppt/presentation.xml"} <= names:
            raise ValueError("Final is not a PowerPoint OOXML package")
        presentation = ET.fromstring(package.read("ppt/presentation.xml"))
        pages = presentation.findall(f"{{{P}}}sldIdLst/{{{P}}}sldId")
        if not pages:
            raise ValueError("Final PPTX contains no slides")
        for name in names:
            if not name.endswith((".xml", ".rels")):
                continue
            xml = ET.fromstring(package.read(name))
            if not name.endswith(".rels"):
                continue
            parent = "" if name == "_rels/.rels" else posixpath.dirname(posixpath.dirname(name))
            for rel in xml:
                kind = rel.get("Type", "").rsplit("/", 1)[-1]
                if rel.get("TargetMode") == "External":
                    if kind in EMBEDDED_TYPES:
                        raise ValueError(f"Embed linked media/data before cleanup: {name}")
                    continue
                target = unquote(rel.get("Target", "").split("#", 1)[0])
                part = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(parent, target))
                if part not in names:
                    raise ValueError(f"Final PPTX has a missing relationship target: {part}")

        # Inspect slide order texts for literature-sharing conclusion check.
        pres_rels = ET.fromstring(package.read("ppt/_rels/presentation.xml.rels"))
        rid_to_part = {}
        for rel in pres_rels:
            target = unquote(rel.get("Target", "").split("#", 1)[0])
            part = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("ppt", target))
            rid_to_part[rel.get("Id")] = part
        slide_texts = []
        for sld in pages:
            part = rid_to_part.get(sld.get(f"{{{R}}}id"))
            if part and part in names:
                sxml = ET.fromstring(package.read(part))
                text = " ".join((t.text or "") for t in sxml.findall(f".//{{{A}}}t")).strip()
                slide_texts.append(text)
    return len(pages), slide_texts


def validate_companion_pdf(pdf_path, final_pptx, work_dir):
    pdf = absolute_without_symlinks(pdf_path)
    if not pdf.is_file() or pdf.suffix.lower() != ".pdf":
        raise ValueError(f"Source paper PDF must be an existing .pdf file: {pdf}")
    if pdf.parent != final_pptx.parent:
        raise ValueError(
            f"Source paper PDF must be in the same directory as the final PPTX ({final_pptx.parent}), found {pdf.parent}"
        )
    if work_dir in pdf.parents or pdf == work_dir:
        raise ValueError(f"Source paper PDF must be outside the generated work directory: {pdf}")
    header = pdf.read_bytes()[:5]
    if header != b"%PDF-" or pdf.stat().st_size < 1024:
        raise ValueError(f"Source paper PDF is empty or not a valid PDF document: {pdf}")
    return pdf


def check_author_conclusion(slide_texts):
    if len(slide_texts) < 3:
        return False
    last_is_closing = bool(CLOSING_RE.search(slide_texts[-1]))
    target_text = slide_texts[-2] if last_is_closing else slide_texts[-1]
    return bool(CONCLUSION_RE.search(target_text))


def fingerprint(path):
    info = path.lstat()
    return (info.st_dev, info.st_ino, info.st_mode, info.st_size, info.st_mtime_ns)


def plan(work, final, protected_files=()):
    home = Path.home().resolve()
    protected = {Path("/"), home, home.parent, home / "Desktop", home / "Documents", home / "Downloads"}
    if work in protected or work in Path(__file__).resolve().parents:
        raise ValueError("Refusing to clean a shared/system/Skill directory")
    if not work.is_dir():
        raise ValueError("Work directory is unavailable")
    marker = work / MARKER
    if marker.is_symlink() or not marker.is_file():
        raise ValueError(f"Missing generated-only ownership marker: {marker}")
    owner = json.loads(marker.read_text(encoding="utf-8"))
    if owner.get("owner") != "ppt-consultant" or owner.get("generated_only") is not True:
        raise ValueError("Work directory is not marked as generated-only")
    keep = {final, marker, *protected_files}
    files, directories, allocated = [], [], 0

    def fail(error):
        raise error

    for parent, dirs, names in os.walk(work, topdown=True, followlinks=False, onerror=fail):
        parent = Path(parent)
        directories.append(parent)
        for name in list(dirs):
            path = parent / name
            if path.is_symlink():
                dirs.remove(name)
                names.append(name)
        for name in names:
            path = parent / name
            if path in keep:
                continue
            info = path.lstat()
            if not (stat.S_ISREG(info.st_mode) or stat.S_ISLNK(info.st_mode)):
                raise ValueError(f"Unexpected special file in work directory: {path}")
            files.append((path, fingerprint(path)))
            allocated += getattr(info, "st_blocks", 0) * 512
    # Remove the marker last so a partial cleanup remains recognizable.
    files.append((marker, fingerprint(marker)))
    allocated += getattr(marker.stat(), "st_blocks", 0) * 512
    return files, sorted(directories, key=lambda p: len(p.parts), reverse=True), allocated


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--work-dir", required=True, type=Path)
    parser.add_argument("--final", required=True, type=Path)
    parser.add_argument("--mode", choices=("pptx_only", "literature_sharing"), default="pptx_only",
                        help="Delivery mode; literature_sharing verifies companion source PDF and author conclusion slide")
    parser.add_argument("--source-pdf", type=Path,
                        help="Full-text paper PDF that must coexist in the same directory as --final")
    parser.add_argument("--apply", action="store_true", help="Execute the inspected cleanup plan")
    args = parser.parse_args()
    try:
        work = absolute_without_symlinks(args.work_dir)
        final = absolute_without_symlinks(args.final)
        pages, slide_texts = validate_final(final)
        original_hash = digest(final)

        companion_pdf = None
        companion_hash = None
        if args.mode == "literature_sharing" and args.source_pdf is None:
            raise ValueError("literature_sharing mode requires --source-pdf pointing to the verified full-text paper PDF")
        if args.source_pdf is not None:
            companion_pdf = validate_companion_pdf(args.source_pdf, final, work)
            companion_hash = digest(companion_pdf)

        protected_files = (companion_pdf,) if companion_pdf is not None else ()
        files, directories, allocated = plan(work, final, protected_files=protected_files)
        result = {
            "status": "dry_run", "mode": args.mode,
            "work_dir": str(work), "final": str(final),
            "slides": pages, "final_sha256": original_hash,
            "generated_files_to_delete": len(files),
            "generated_bytes_to_delete": sum(item[1][3] for item in files),
            "allocated_bytes_to_delete": allocated,
            "scope": "Marked generated-only directory; symlinks are unlinked, never followed.",
        }
        if companion_pdf is not None:
            result["source_pdf"] = str(companion_pdf)
            result["source_pdf_sha256"] = companion_hash
            result["source_pdf_same_dir"] = True
        if args.mode == "literature_sharing":
            has_conclusion = check_author_conclusion(slide_texts)
            result["author_conclusion_before_end"] = has_conclusion
            if not has_conclusion:
                result["warning"] = "No obvious author conclusion slide found immediately before the closing/thank-you slide"

        if args.apply:
            for path, before in files:
                if fingerprint(path) != before:
                    raise ValueError(f"Work file changed after inspection: {path}")
            for path, before in files:
                if fingerprint(path) != before:
                    raise ValueError(f"Work file changed during cleanup: {path}")
                path.unlink()
            for path in directories:
                if path == final.parent or path in final.parents:
                    continue
                path.rmdir()
            if digest(final) != original_hash:
                raise ValueError("Final PPTX changed during cleanup")
            if companion_pdf is not None and digest(companion_pdf) != companion_hash:
                raise ValueError("Companion source PDF changed during cleanup")
            result.update(status="cleaned", final_unchanged=True, work_dir_removed=not work.exists())
            if companion_pdf is not None:
                result["source_pdf_unchanged"] = True
        print(json.dumps(result, ensure_ascii=False))
    except (ValueError, OSError, KeyError, BadZipFile, ET.ParseError) as error:
        parser.exit(1, f"Cleanup stopped: {error}\n")


if __name__ == "__main__":
    main()
