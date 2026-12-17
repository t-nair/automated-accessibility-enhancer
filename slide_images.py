"""Renders each slide of a deck to a picture, so the report can draw on it.

LibreOffice prints the deck to a PDF and pypdfium2 turns each page into a JPEG.
Both are already here: LibreOffice converts an older .ppt, and pypdfium2 reads
uploaded PDFs. Nothing in this file is required. A deck whose slides cannot be
rendered still gets its report, so every failure gives back an empty result
instead of raising.

LibreOffice lays a deck out itself, so a slide picture is close to what PowerPoint
shows but not identical, mostly where it substitutes a font. That matters for the
outlines the report draws over the picture, so a second pass asks LibreOffice for
the same deck as a drawing, which says where it put each shape, and the report
outlines what was drawn rather than what the file claims.
"""

import os
import logging
import pathlib
import subprocess
import tempfile
import xml.etree.ElementTree as ElementTree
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


# gives back ({slide number: picture name}, {slide number: [drawn box, ...]}) for
# the slides it managed to render. Either half can be empty on its own: a deck can
# have pictures the report cannot measure, and the page copes with both.
def render_slides(soffice, filepath, output_folder, saved_name):
    if soffice is None:
        logging.info(f"{saved_name}: no LibreOffice, so the report gets no slide pictures.")
        return {}, {}

    try:
        import pypdfium2 as pdfium
    except ImportError:
        logging.info(f"{saved_name}: pypdfium2 is not installed, so the report gets no slide pictures.")
        return {}, {}

    try:
        with tempfile.TemporaryDirectory(prefix="slide-pictures-") as working_folder:
            pdf_path = convert(soffice, filepath, working_folder, "pdf")

            if pdf_path is None:
                return {}, {}

            pictures = save_pictures(pdfium, pdf_path, output_folder, saved_name)

            return pictures, measure_slides(soffice, filepath, working_folder, saved_name)
    except Exception as e:
        logging.warning(f"{saved_name}: could not render the slides. Error: {e}")
        return {}, {}


def convert(soffice, filepath, directory, extension):
    # A second LibreOffice cannot start while another one holds the usual settings
    # folder: it exits straight away having written nothing. That happens on a
    # laptop with LibreOffice open, and right after an older .ppt is converted, so
    # this run is given a settings folder of its own and left to itself.
    profile = pathlib.Path(directory, "libreoffice-profile").as_uri()

    try:
        result = subprocess.run(
            [soffice, "-env:UserInstallation=" + profile, "--headless",
             "--convert-to", extension, "--outdir", directory, filepath],
            capture_output=True,
            timeout=RENDER_TIMEOUT_SECONDS,
        )
    except subprocess.TimeoutExpired:
        logging.warning(
            f"Converting {os.path.basename(filepath)} to {extension} took too long and was stopped.")
        return None

    path = os.path.join(
        directory, os.path.splitext(os.path.basename(filepath))[0] + "." + extension)

    if not os.path.exists(path):
        logging.warning(
            f"LibreOffice did not produce a {extension} for {os.path.basename(filepath)} "
            f"(exit code {result.returncode}): {result.stderr[:200]!r}")
        return None

    return path


# Where LibreOffice actually put each shape, which is not always where the file
# says. A text box set to grow with its text stores the size PowerPoint worked out;
# LibreOffice works it out again from its own fonts, so the box it draws can be a
# line taller, and an outline taken from the file would cut through the last line.
# The drawing is a second conversion rather than a reading of the PDF, because a
# PDF has pages of marks on them and no shapes to ask about.
def measure_slides(soffice, filepath, directory, saved_name):
    svg_path = None

    # this runs after the pictures are saved, so it has to keep its failures to
    # itself: a deck the report cannot measure still gets outlines from the file
    try:
        svg_path = convert(soffice, filepath, directory, "svg")

        if svg_path is None:
            return {}

        drawn = boxes_from_drawing(svg_path)
        logging.info(f"{saved_name}: measured the shapes on {len(drawn)} slide(s).")

        return drawn
    except Exception as e:
        logging.warning(f"{saved_name}: could not measure the shapes on the slides. Error: {e}")
        return {}
    finally:
        # a long deck's drawing is far bigger than its pictures, and nothing below
        # needs it, so it goes now rather than when the whole folder is cleaned up
        if svg_path is not None and os.path.exists(svg_path):
            os.remove(svg_path)


def boxes_from_drawing(svg_path):
    slides = {}
    number = 0
    slide_size = None

    for event, element in ElementTree.iterparse(svg_path, events=("start", "end")):
        tag = element.tag.rsplit("}", 1)[-1]

        if event == "start":
            if tag == "svg":
                slide_size = drawing_size(element.get("viewBox"))
            elif tag == "g" and element.get("class") == "Slide":
                # LibreOffice draws a spare hidden slide ahead of the real ones
                number = 0 if element.get("id") == "dummy-slide" else number + 1
            continue

        if tag == "rect" and element.get("class") == "BoundingBox" and number and slide_size:
            box = drawn_box(element, slide_size)

            if box is not None:
                slides.setdefault(number, []).append(box)

        # the drawing is read a piece at a time, so a deck of a hundred slides does
        # not have to fit in memory all at once
        element.clear()

    return slides


def drawing_size(view_box):
    if not view_box:
        return None

    parts = view_box.split()

    if len(parts) != 4 or float(parts[2]) <= 0 or float(parts[3]) <= 0:
        return None

    return float(parts[2]), float(parts[3])


def drawn_box(element, slide_size):
    width, height = slide_size

    try:
        values = [float(element.get(name)) for name in ("x", "y", "width", "height")]
    except (TypeError, ValueError):
        return None

    return {
        "left": round(100 * values[0] / width, 2),
        "top": round(100 * values[1] / height, 2),
        "width": round(100 * values[2] / width, 2),
        "height": round(100 * values[3] / height, 2),
    }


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
