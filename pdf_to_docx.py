#!/usr/bin/env python3
"""Convert text-based or OCR-readable PDF files to Word DOCX."""

from __future__ import annotations

import argparse
import io
import shutil
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

try:
    import fitz
except ImportError as exc:  # pragma: no cover - exercised by users before install
    raise SystemExit(
        "Dependance manquante: PyMuPDF.\n"
        "Installe les dependances avec: python3 -m pip install -r requirements.txt"
    ) from exc

try:
    from docx import Document
    from docx.enum.text import WD_BREAK
    from docx.shared import Inches, Pt, RGBColor
except ImportError as exc:  # pragma: no cover - exercised by users before install
    raise SystemExit(
        "Dependance manquante: python-docx.\n"
        "Installe les dependances avec: python3 -m pip install -r requirements.txt"
    ) from exc


@dataclass
class ConversionStats:
    pages: int = 0
    native_pages: int = 0
    ocr_pages: int = 0
    empty_pages: int = 0
    engine: str = "simple"


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Convertit un PDF en fichier .docx Word. "
            "Les PDF avec couche texte sont extraits directement; les pages sans "
            "texte peuvent passer par OCR."
        )
    )
    parser.add_argument("input_pdf", type=Path, help="Chemin du fichier PDF source")
    parser.add_argument(
        "output_docx",
        type=Path,
        nargs="?",
        help="Chemin du fichier DOCX de sortie. Par defaut: meme nom que le PDF.",
    )
    parser.add_argument(
        "--mode",
        choices=("hybrid", "text", "ocr"),
        default="hybrid",
        help=(
            "text: extraction native seulement; ocr: OCR sur chaque page; "
            "hybrid: texte natif puis OCR si la page semble vide."
        ),
    )
    parser.add_argument(
        "--engine",
        choices=("auto", "layout", "simple"),
        default="auto",
        help=(
            "auto: layout si le PDF contient du texte natif, simple sinon; "
            "layout: meilleure conservation de la mise en page avec pdf2docx; "
            "simple: extraction texte/OCR page par page."
        ),
    )
    parser.add_argument(
        "--ocr-lang",
        default="fra+eng",
        help="Langues Tesseract pour l'OCR, par exemple 'fra', 'eng' ou 'fra+eng'.",
    )
    parser.add_argument(
        "--ocr-dpi",
        type=int,
        default=220,
        help="Resolution de rendu utilisee pour l'OCR. 200-300 est un bon compromis.",
    )
    parser.add_argument(
        "--min-native-chars",
        type=int,
        default=20,
        help="Nombre minimum de caracteres pour considerer qu'une page a du texte.",
    )
    parser.add_argument(
        "--include-page-preview",
        action="store_true",
        help=(
            "Ajoute une image de chaque page dans le DOCX. Utile pour garder les "
            "schemas/vectoriels non editables visuellement."
        ),
    )
    parser.add_argument(
        "--no-page-breaks",
        action="store_true",
        help="Ne pas ajouter de saut de page Word entre les pages PDF.",
    )
    return parser


def count_native_text_chars(input_pdf: Path) -> int:
    with fitz.open(input_pdf) as pdf:
        return sum(len(page_native_text(page)) for page in pdf)


def convert_with_layout_engine(input_pdf: Path, output_docx: Path) -> ConversionStats:
    try:
        from pdf2docx import Converter
    except ImportError as exc:  # pragma: no cover - exercised by users before install
        raise RuntimeError(
            "Dependance manquante: pdf2docx. "
            "Installe les dependances avec: python3 -m pip install -r requirements.txt"
        ) from exc

    if count_native_text_chars(input_pdf) == 0:
        raise RuntimeError(
            "Le moteur layout a besoin d'une couche texte dans le PDF. "
            "Pour un scan ou du texte vectorise en formes, utilise: --engine simple --mode ocr"
        )

    output_docx.parent.mkdir(parents=True, exist_ok=True)
    with fitz.open(input_pdf) as pdf:
        page_count = pdf.page_count

    converter = Converter(str(input_pdf))
    try:
        converter.convert(str(output_docx))
    finally:
        converter.close()

    return ConversionStats(
        pages=page_count,
        native_pages=page_count,
        ocr_pages=0,
        empty_pages=0,
        engine="layout",
    )


def setup_document() -> Document:
    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.6)
    section.bottom_margin = Inches(0.6)
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)

    style = document.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(10.5)
    return document


def iter_native_paragraphs(page: fitz.Page) -> Iterable[list[dict[str, object]]]:
    text_dict = page.get_text("dict")
    for block in text_dict.get("blocks", []):
        if block.get("type") != 0:
            continue

        paragraph: list[dict[str, object]] = []
        for line in block.get("lines", []):
            line_spans = []
            for span in line.get("spans", []):
                text = span.get("text", "")
                if text.strip():
                    line_spans.append(span)

            if not line_spans:
                continue

            if paragraph:
                paragraph.append({"text": " "})
            paragraph.extend(line_spans)

        if paragraph:
            yield paragraph


def page_native_text(page: fitz.Page) -> str:
    return page.get_text("text").strip()


def add_spans_to_document(document: Document, paragraphs: Iterable[list[dict[str, object]]]) -> None:
    for spans in paragraphs:
        para = document.add_paragraph()
        for span in spans:
            text = str(span.get("text", ""))
            run = para.add_run(text)
            font_name = str(span.get("font", ""))
            flags = int(span.get("flags", 0))

            if "Bold" in font_name or flags & 16:
                run.bold = True
            if "Italic" in font_name or "Oblique" in font_name or flags & 2:
                run.italic = True


def render_page_png(page: fitz.Page, dpi: int) -> io.BytesIO:
    zoom = dpi / 72
    pixmap = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
    stream = io.BytesIO(pixmap.tobytes("png"))
    stream.seek(0)
    return stream


def add_page_preview(document: Document, page: fitz.Page) -> None:
    stream = render_page_png(page, dpi=140)
    document.add_picture(stream, width=Inches(6.5))


def ocr_page(page: fitz.Page, lang: str, dpi: int) -> str:
    if shutil.which("tesseract") is None:
        raise RuntimeError(
            "Tesseract n'est pas installe ou introuvable dans le PATH. "
            "Installe-le pour convertir les pages scannees ou vectorisees sans couche texte."
        )

    try:
        from PIL import Image
        import pytesseract
    except ImportError as exc:
        raise RuntimeError(
            "Dependances OCR manquantes. Installe-les avec: "
            "python3 -m pip install Pillow pytesseract"
        ) from exc

    stream = render_page_png(page, dpi=dpi)
    image = Image.open(stream)
    return pytesseract.image_to_string(image, lang=lang).strip()


def add_ocr_text(document: Document, text: str) -> None:
    for chunk in text.splitlines():
        line = chunk.strip()
        if line:
            document.add_paragraph(line)


def add_empty_notice(document: Document, message: str) -> None:
    paragraph = document.add_paragraph()
    run = paragraph.add_run(message)
    run.italic = True
    run.font.color.rgb = RGBColor(120, 120, 120)


def convert_pdf_to_docx(
    input_pdf: Path,
    output_docx: Path,
    engine: str,
    mode: str,
    ocr_lang: str,
    ocr_dpi: int,
    min_native_chars: int,
    include_page_preview: bool,
    page_breaks: bool,
) -> ConversionStats:
    if not input_pdf.exists():
        raise FileNotFoundError(f"PDF introuvable: {input_pdf}")
    if input_pdf.suffix.lower() != ".pdf":
        raise ValueError("Le fichier source doit avoir l'extension .pdf")

    if engine == "layout":
        return convert_with_layout_engine(input_pdf, output_docx)

    if engine == "auto" and mode != "ocr" and count_native_text_chars(input_pdf) >= min_native_chars:
        return convert_with_layout_engine(input_pdf, output_docx)

    document = setup_document()
    stats = ConversionStats(engine="simple")

    with fitz.open(input_pdf) as pdf:
        stats.pages = pdf.page_count

        for index, page in enumerate(pdf, start=1):
            document.add_heading(f"Page {index}", level=2)

            if include_page_preview:
                add_page_preview(document, page)

            native_text = page_native_text(page)
            should_use_native = mode in ("hybrid", "text") and len(native_text) >= min_native_chars
            should_use_ocr = mode == "ocr" or (mode == "hybrid" and not should_use_native)

            if should_use_native:
                add_spans_to_document(document, iter_native_paragraphs(page))
                stats.native_pages += 1
            elif should_use_ocr:
                text = ocr_page(page, lang=ocr_lang, dpi=ocr_dpi)
                if text:
                    add_ocr_text(document, text)
                    stats.ocr_pages += 1
                else:
                    add_empty_notice(document, "[Aucun texte detecte par OCR sur cette page]")
                    stats.empty_pages += 1
            else:
                add_empty_notice(document, "[Aucun texte natif detecte sur cette page]")
                stats.empty_pages += 1

            if page_breaks and index < stats.pages:
                document.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    output_docx.parent.mkdir(parents=True, exist_ok=True)
    document.save(output_docx)
    return stats


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    input_pdf = args.input_pdf.expanduser().resolve()
    output_docx = (
        args.output_docx.expanduser().resolve()
        if args.output_docx
        else input_pdf.with_suffix(".docx")
    )

    try:
        stats = convert_pdf_to_docx(
            input_pdf=input_pdf,
            output_docx=output_docx,
            engine=args.engine,
            mode=args.mode,
            ocr_lang=args.ocr_lang,
            ocr_dpi=args.ocr_dpi,
            min_native_chars=args.min_native_chars,
            include_page_preview=args.include_page_preview,
            page_breaks=not args.no_page_breaks,
        )
    except Exception as exc:
        print(f"Erreur: {exc}", file=sys.stderr)
        return 1

    print(f"DOCX genere: {output_docx}")
    print(
        f"Moteur: {stats.engine}\n"
        "Pages: "
        f"{stats.pages} total, "
        f"{stats.native_pages} texte natif, "
        f"{stats.ocr_pages} OCR, "
        f"{stats.empty_pages} vides"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
