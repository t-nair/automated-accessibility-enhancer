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
    assert slide_images.render_slides(None, "Lecture.pptx", str(tmp_path), "abc_Lecture.pptx") == ({}, {})
    assert os.listdir(tmp_path) == []


def test_a_missing_file_is_reported_as_no_pictures(tmp_path):
    # whatever LibreOffice does with a path that is not there, nothing may escape
    missing = str(tmp_path / "not-a-deck.pptx")

    assert slide_images.render_slides(
        "soffice-that-is-not-installed", missing, str(tmp_path), "x.pptx") == ({}, {})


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


# a drawing of two slides, cut down to the parts the measuring looks at: the size
# of a slide, the spare slide LibreOffice puts first, and one box per shape
A_DRAWING = """<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 500">
 <g id="dummy-slide" class="Slide">
  <rect class="BoundingBox" x="0" y="0" width="10" height="10"/>
 </g>
 <g id="id1" class="Slide">
  <g class="Page">
   <rect class="BoundingBox" x="100" y="50" width="400" height="125"/>
   <rect class="BoundingBox" x="0" y="0" width="1000" height="500"/>
  </g>
 </g>
 <g id="id2" class="Slide">
  <g class="Page">
   <rect class="BoundingBox" x="250" y="250" width="500" height="250"/>
  </g>
 </g>
</svg>
"""


def a_drawing_file(tmp_path, text=A_DRAWING):
    path = tmp_path / "deck.svg"
    path.write_text(text, encoding="utf-8")

    return str(path)


def test_the_drawing_gives_a_box_per_shape_as_percentages(tmp_path):
    drawn = slide_images.boxes_from_drawing(a_drawing_file(tmp_path))

    # the spare slide is not one of the deck's, so slide 1 is the first real one
    assert sorted(drawn) == [1, 2]
    assert drawn[1][0] == {"left": 10.0, "top": 10.0, "width": 40.0, "height": 25.0}
    assert drawn[2] == [{"left": 25.0, "top": 50.0, "width": 50.0, "height": 50.0}]


def test_a_drawing_without_a_size_measures_nothing(tmp_path):
    assert slide_images.boxes_from_drawing(
        a_drawing_file(tmp_path, A_DRAWING.replace('viewBox="0 0 1000 500"', ""))) == {}


def test_measuring_survives_libreoffice_not_being_there(tmp_path):
    assert slide_images.measure_slides(
        "soffice-that-is-not-installed", "deck.pptx", str(tmp_path), "deck.pptx") == {}


def a_record(slide, box):
    return {"slide": slide, "name": "TextBox 1", "box": box}


def test_a_box_takes_the_height_it_was_drawn_at():
    # the shape says it is 39% tall; the drawing of it is a line taller than that
    record = a_record(1, {"left": 2.57, "top": 32.21, "width": 42.64, "height": 39.04})
    drawn = {1: [{"left": 2.57, "top": 32.2, "width": 42.64, "height": 42.51}]}

    z_reorder.use_drawn_boxes([record], drawn)

    assert record["box"] == {"left": 2.57, "top": 32.21, "width": 42.64, "height": 42.51}


def test_a_box_with_nothing_like_it_in_the_drawing_is_left_alone():
    box = {"left": 2.57, "top": 32.21, "width": 42.64, "height": 39.04}
    record = a_record(1, dict(box))

    # same size, but somewhere else on the slide, and a box on another slide
    z_reorder.use_drawn_boxes([record], {
        1: [{"left": 60.0, "top": 32.21, "width": 42.64, "height": 42.51}],
        2: [{"left": 2.57, "top": 32.21, "width": 42.64, "height": 42.51}],
    })

    assert record["box"] == box


def test_a_shape_with_no_box_is_not_measured():
    record = a_record(1, None)

    z_reorder.use_drawn_boxes([record], {1: [{"left": 0, "top": 0, "width": 50, "height": 50}]})

    assert record["box"] is None


def test_the_nearest_of_several_drawn_boxes_wins():
    box = {"left": 10.0, "top": 10.0, "width": 30.0, "height": 20.0}
    record = a_record(1, dict(box))

    z_reorder.use_drawn_boxes([record], {1: [
        {"left": 10.2, "top": 10.0, "width": 30.0, "height": 99.0},
        {"left": 10.0, "top": 10.0, "width": 30.0, "height": 22.0},
    ]})

    assert record["box"]["height"] == 22.0
