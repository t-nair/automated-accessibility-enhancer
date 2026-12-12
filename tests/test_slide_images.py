import os
import sys

from pptx import Presentation
from pptx.util import Emu

# make sure the tests can import the project files from the folder above
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import slide_images
import z_reorder


def one_blank_slide():
    presentation = Presentation()

    return presentation, presentation.slides.add_slide(presentation.slide_layouts[6])


def percentages(presentation, slide):
    return [
        (shape.name, z_reorder.box_as_percentages(box, presentation.slide_width, presentation.slide_height))
        for shape, box in z_reorder.get_shapes_with_box(slide.shapes)
    ]


def test_the_names_follow_the_saved_file():
    assert slide_images.folder_name("abc12345_Lecture.pptx") == "abc12345_Lecture_slides"
    assert slide_images.image_name(3) == "slide-3.jpg"


def test_no_libreoffice_means_no_pictures_rather_than_a_crash(tmp_path):
    assert slide_images.render_slides(None, "Lecture.pptx", str(tmp_path), "abc_Lecture.pptx") == {}
    assert os.listdir(tmp_path) == []


def test_a_missing_file_is_reported_as_no_pictures(tmp_path):
    # whatever LibreOffice does with a path that is not there, nothing may escape
    missing = str(tmp_path / "not-a-deck.pptx")

    assert slide_images.render_slides("soffice-that-is-not-installed", missing, str(tmp_path), "x.pptx") == {}


def test_a_shape_gets_its_place_on_the_slide_as_percentages():
    presentation, slide = one_blank_slide()
    box = slide.shapes.add_textbox(
        Emu(presentation.slide_width // 4), Emu(presentation.slide_height // 2),
        Emu(presentation.slide_width // 2), Emu(presentation.slide_height // 4))
    box.text_frame.text = "halfway down, a quarter in"

    assert percentages(presentation, slide) == [
        (box.name, {"left": 25.0, "top": 50.0, "width": 50.0, "height": 25.0}),
    ]


def test_a_placeholder_takes_the_place_it_inherits_from_the_layout():
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[5])
    title = slide.shapes.title
    layout_title = presentation.slide_layouts[5].placeholders[0]

    boxes = dict((shape.name, box) for shape, box in z_reorder.get_shapes_with_box(slide.shapes))

    assert boxes[title.name] == (layout_title.left, layout_title.top, layout_title.width, layout_title.height)


# a shape with nothing to inherit either reports None, and then it is left off the
# picture rather than drawn in the corner
class ShapeWithNoPlace:
    left = None
    top = None
    width = None
    height = None


def test_a_shape_with_no_position_anywhere_gets_no_box():
    assert z_reorder.placed_box(ShapeWithNoPlace(), 0, 0, 1, 1) is None
    assert z_reorder.box_as_percentages(None, 9144000, 6858000) is None
    assert z_reorder.box_as_percentages((0, 0, 10, 10), 0, 0) is None


def test_a_shape_inside_a_group_is_placed_in_the_slide_not_the_group():
    presentation, slide = one_blank_slide()
    first = slide.shapes.add_textbox(Emu(1000000), Emu(500000), Emu(2000000), Emu(800000))
    second = slide.shapes.add_textbox(Emu(4000000), Emu(2000000), Emu(1500000), Emu(600000))
    group = slide.shapes.add_group_shape([first, second])

    # shrink the group on the slide without touching the space its children are
    # measured in, so everything inside it should come out at half size
    group.left, group.top = Emu(0), Emu(0)
    group.width = Emu(group._element.chExt.cx // 2)
    group.height = Emu(group._element.chExt.cy // 2)

    placed = dict(percentages(presentation, slide))
    half_of_first_width = round(100 * 2000000 / presentation.slide_width / 2, 2)

    assert placed[first.name]["left"] == 0.0
    assert placed[first.name]["top"] == 0.0
    assert placed[first.name]["width"] == half_of_first_width
    # the second box sits 3000000 along inside the group, so half that on the slide
    assert placed[second.name]["left"] == round(100 * 1500000 / presentation.slide_width, 2)


def test_the_walk_lists_the_same_shapes_as_the_plain_one():
    presentation, slide = one_blank_slide()
    first = slide.shapes.add_textbox(Emu(1000000), Emu(500000), Emu(2000000), Emu(800000))
    second = slide.shapes.add_textbox(Emu(4000000), Emu(2000000), Emu(1500000), Emu(600000))
    slide.shapes.add_group_shape([first, second])
    slide.shapes.add_textbox(Emu(0), Emu(0), Emu(900000), Emu(900000))

    plain = [shape.name for shape in z_reorder.get_shapes(slide.shapes)]
    walked = [shape.name for shape, box in z_reorder.get_shapes_with_box(slide.shapes)]

    assert walked == plain


def test_the_report_record_carries_the_box():
    presentation, slide = one_blank_slide()
    box = slide.shapes.add_textbox(Emu(0), Emu(0), Emu(presentation.slide_width), Emu(presentation.slide_height))
    box.text_frame.text = "the whole slide"

    record = z_reorder.describe_shape_for_report(box, 1, False, {"left": 0, "top": 0, "width": 100, "height": 100})

    assert record["box"] == {"left": 0, "top": 0, "width": 100, "height": 100}
    assert z_reorder.describe_shape_for_report(box, 1, False)["box"] is None
