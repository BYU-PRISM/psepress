"""Shared ZIP handling for Streamlit, static browser conversion and the batch tool."""
from __future__ import annotations

import io
import re
import shutil
import tempfile
import zipfile
from pathlib import Path, PurePosixPath

from conference_templates import (
    CONFERENCE_PRESETS, DEFAULT_CONFERENCE_KEY, ROOT, latex_escape_text, word_template,
)
from latex_to_word import DocxTemplateConverter

KEYWORDS_PATH = ROOT / "PSEkeywords.txt"


def approved_keywords() -> list[str]:
    if not KEYWORDS_PATH.is_file():
        return []
    keywords: list[str] = []
    seen: set[str] = set()
    for raw_line in KEYWORDS_PATH.read_text(encoding="utf-8", errors="replace").splitlines():
        for part in [item.strip() for item in raw_line.split("\t")]:
            if not part:
                continue
            if part in seen:
                continue
            seen.add(part)
            keywords.append(part)
    return keywords


def parse_keyword_text(value: str) -> list[str]:
    keywords: list[str] = []
    seen: set[str] = set()
    for raw_part in re.split(r"[,;\r\n]+", value):
        keyword = raw_part.strip()
        if not keyword or keyword in seen:
            continue
        seen.add(keyword)
        keywords.append(keyword)
    return keywords


def merge_keywords(*groups: list[str]) -> list[str]:
    merged: list[str] = []
    seen: set[str] = set()
    for group in groups:
        for keyword in group:
            if keyword in seen:
                continue
            seen.add(keyword)
            merged.append(keyword)
    return merged


def _override_keywords_in_tex(tex_path: Path, selected_keywords: list[str]) -> None:
    keyword_text = ", ".join(latex_escape_text(keyword) for keyword in selected_keywords)
    override = f"\\renewcommand{{\\PaperKeywords}}{{%\n{keyword_text}}}"
    tex_source = tex_path.read_text(encoding="utf-8")
    pattern = re.compile(r"\\(?:re)?newcommand\{\\PaperKeywords\}\{.*?\}", re.DOTALL)
    if pattern.search(tex_source):
        tex_source = pattern.sub(lambda _: override, tex_source, count=1)
    elif "\\begin{document}" in tex_source:
        tex_source = tex_source.replace("\\begin{document}", override + "\n\n\\begin{document}", 1)
    else:
        tex_source = tex_source.rstrip() + "\n\n" + override + "\n"
    tex_path.write_text(tex_source, encoding="utf-8")


def visible_tex_members(archive_bytes: bytes) -> list[str]:
    with zipfile.ZipFile(io.BytesIO(archive_bytes)) as archive:
        members: list[str] = []
        for info in archive.infolist():
            if info.is_dir():
                continue
            rel_path = PurePosixPath(info.filename)
            if "__MACOSX" in rel_path.parts:
                continue
            if rel_path.name.startswith("."):
                continue
            if rel_path.suffix.lower() == ".tex":
                members.append(str(rel_path))
    return sorted(set(members))


def default_tex_choice(options: list[str]) -> str:
    for preferred in ("main.tex", "template.tex"):
        for option in options:
            if PurePosixPath(option).name == preferred:
                return option
    return options[0]


def safe_extract_archive(archive_bytes: bytes, destination: Path) -> None:
    destination = destination.resolve()
    with zipfile.ZipFile(io.BytesIO(archive_bytes)) as archive:
        if sum(info.file_size for info in archive.infolist()) > 256 * 1024**2:
            raise ValueError("The uncompressed project exceeds 256 MB.")
        for info in archive.infolist():
            rel_path = PurePosixPath(info.filename)
            if not rel_path.parts:
                continue
            if "__MACOSX" in rel_path.parts:
                continue

            target_path = destination.joinpath(*rel_path.parts).resolve()
            if destination not in (target_path, *target_path.parents):
                raise ValueError(f"Unsafe archive path: {info.filename}")

            if info.is_dir():
                target_path.mkdir(parents=True, exist_ok=True)
                continue

            target_path.parent.mkdir(parents=True, exist_ok=True)
            with archive.open(info) as source, target_path.open("wb") as sink:
                shutil.copyfileobj(source, sink)


def convert_manuscript(
    archive_bytes: bytes,
    selected_tex: str,
    selected_keywords: list[str] | None = None,
    selection: str = DEFAULT_CONFERENCE_KEY,
) -> tuple[bytes, str]:
    with tempfile.TemporaryDirectory() as temp_dir_name:
        temp_dir = Path(temp_dir_name)
        extract_root = temp_dir / "latex_project"
        extract_root.mkdir(parents=True, exist_ok=True)
        safe_extract_archive(archive_bytes, extract_root)

        tex_path = extract_root.joinpath(*PurePosixPath(selected_tex).parts)
        if not tex_path.resolve().is_relative_to(extract_root.resolve()) or not tex_path.is_file():
            raise FileNotFoundError(f"Selected TeX file was not found after extraction: {selected_tex}")
        if selected_keywords:
            _override_keywords_in_tex(tex_path, selected_keywords)

        output_name = f"{tex_path.stem}-from-latex.docx"
        output_path = temp_dir / output_name

        DocxTemplateConverter(
            template_path=word_template(selection),
            project_root=extract_root,
            tex_path=tex_path,
            output_path=output_path,
            conference=CONFERENCE_PRESETS[selection],
        ).convert()

        return output_path.read_bytes(), output_name
