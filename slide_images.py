"""Renders each slide of a deck to a picture, so the report can draw on it.

LibreOffice prints the deck to a PDF and pypdfium2 turns each page into a JPEG.
Both are already here: LibreOffice converts an older .ppt, and pypdfium2 reads
uploaded PDFs. Nothing in this file is required. A deck whose slides cannot be
rendered still gets its report, so every failure gives back an empty result
instead of raising.

LibreOffice lays a deck out itself, so a slide picture is close to what PowerPoint
shows but not identical, mostly where it substitutes a font. The outlines the
report draws over it come from the shapes' own coordinates, which are exact, so on
a slide LibreOffice reflows a box can sit a little off the thing it points at.
"""

import os
import logging
import pathlib
import subprocess
import tempfile
from contextlib import closing


# the same limit the .ppt conversion gives LibreOffice, since it is the same work
RENDER_TIMEOUT_SECONDS = 120

# the picture is only ever looked at, so a small JPEG will do: a few hundred KB a
# slide rather than several MB, which keeps a long deck inside Lambda's /tmp
MAX_SLIDE_PIXELS = 1600
JPEG_QUALITY = 80

# past this the rendering is skipped. The Lambda has 15 minutes for the whole
# deck, most of which a long one spends asking Claude to describe its pictures.
MAX_SLIDES = 100


def folder_name(saved_name):
    return os.path.splitext(saved_name)[0] + "_slides"


def image_name(number):
    return f"slide-{number}.jpg"


# the report is the only list of what was rendered: neither the website nor the
# delete goes looking in the folder or the bucket for pictures to trust
def names_in_report(report):
    return [slide["image"] for slide in report.get("slides", []) if slide.get("image")]


# gives back {slide number: picture name} for the slides it managed to render
def render_slides(soffice, filepath, output_folder, saved_name):
    if soffice is None:
        logging.info(f"{saved_name}: no LibreOffice, so the report gets no slide pictures.")
        return {}

    try:
        import pypdfium2 as pdfium
    except ImportError:
        logging.info(f"{saved_name}: pypdfium2 is not installed, so the report gets no slide pictures.")
        return {}

    try:
        with tempfile.TemporaryDirectory(prefix="slide-pictures-") as working_folder:
            pdf_path = export_pdf(soffice, filepath, working_folder)

            if pdf_path is None:
                return {}

            return save_pictures(pdfium, pdf_path, output_folder, saved_name)
    except Exception as e:
        logging.warning(f"{saved_name}: could not render the slides. Error: {e}")
        return {}


def export_pdf(soffice, filepath, directory):
    # A second LibreOffice cannot start while another one holds the usual settings
    # folder: it exits straight away having written nothing. That happens on a
    # laptop with LibreOffice open, and right after an older .ppt is converted, so
    # this run is given a settings folder of its own and left to itself.
    profile = pathlib.Path(directory, "libreoffice-profile").as_uri()

    try:
        result = subprocess.run(
            [soffice, "-env:UserInstallation=" + profile, "--headless",
             "--convert-to", "pdf", "--outdir", directory, filepath],
            capture_output=True,
            timeout=RENDER_TIMEOUT_SECONDS,
        )
    except subprocess.TimeoutExpired:
        logging.warning(f"Rendering {os.path.basename(filepath)} to a PDF took too long and was stopped.")
        return None

    path = os.path.join(directory, os.path.splitext(os.path.basename(filepath))[0] + ".pdf")

    if not os.path.exists(path):
        logging.warning(
            f"LibreOffice did not produce a PDF for {os.path.basename(filepath)} "
            f"(exit code {result.returncode}): {result.stderr[:200]!r}")
        return None

    return path


def save_pictures(pdfium, pdf_path, output_folder, saved_name):
    folder = os.path.join(output_folder, folder_name(saved_name))
    os.makedirs(folder, exist_ok=True)
    pictures = {}

    with closing(pdfium.PdfDocument(pdf_path)) as document:
        for number in range(1, len(document) + 1):
            with closing(document[number - 1]) as page:
                bitmap = page.render(scale=2.0)

                try:
                    picture = bitmap.to_pil().convert("RGB")
                finally:
                    bitmap.close()

            picture.thumbnail((MAX_SLIDE_PIXELS, MAX_SLIDE_PIXELS))
            picture.save(os.path.join(folder, image_name(number)), "JPEG", quality=JPEG_QUALITY)
            picture.close()
            pictures[number] = image_name(number)

    logging.info(f"{saved_name}: rendered {len(pictures)} slide picture(s).")

    return pictures
