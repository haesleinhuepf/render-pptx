"""Remove the layout/theme styling (backgrounds, decoration, colors) from a presentation."""
import io

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE

WHITE = RGBColor(255, 255, 255)
BLACK = RGBColor(0, 0, 0)
DARK_FILL_LUMA_THRESHOLD = 48
BRIGHT_BORDER_LUMA_THRESHOLD = 200


def _remove_shape(shape):
    element = shape.element
    element.getparent().remove(element)


def _shape_has_image(shape):
    try:
        return shape.shape_type == MSO_SHAPE_TYPE.PICTURE
    except NotImplementedError:
        return False


def _set_background_white(container):
    fill = container.background.fill
    fill.solid()
    fill.fore_color.rgb = WHITE


def _luma(rgb):
    return 0.2126 * rgb[0] + 0.7152 * rgb[1] + 0.0722 * rgb[2]


def _fill_rgb(fill):
    """Explicit RGB of a fill, or None if it has none (no fill, theme color, ...)."""
    if getattr(fill, "type", None) is None:
        return None
    try:
        return fill.fore_color.rgb
    except (AttributeError, TypeError, ValueError):
        return None


def _set_fill_white_if_dark(fill, force_if_unknown=False):
    if fill is None:
        return
    rgb = _fill_rgb(fill)
    if (rgb is None and force_if_unknown) or (rgb is not None and _luma(rgb) <= DARK_FILL_LUMA_THRESHOLD):
        fill.solid()
        fill.fore_color.rgb = WHITE


def _line_is_explicitly_missing(line):
    ln = getattr(line, "_ln", None)
    if ln is None:
        return True
    try:
        return ln.find(".//a:noFill", namespaces=ln.nsmap) is not None
    except (AttributeError, TypeError, ValueError):
        return False


def _set_line_black_if_bright(line, force_if_unknown=False):
    if line is None or _line_is_explicitly_missing(line):
        return
    fill = getattr(line, "fill", None)
    if fill is None:
        return
    rgb = _fill_rgb(fill)
    if (rgb is None and force_if_unknown) or (rgb is not None and _luma(rgb) >= BRIGHT_BORDER_LUMA_THRESHOLD):
        fill.solid()
        fill.fore_color.rgb = BLACK


def _set_text_frame_black(text_frame):
    for paragraph in text_frame.paragraphs:
        paragraph.font.color.rgb = BLACK
        for run in paragraph.runs:
            run.font.color.rgb = BLACK


def _set_shape_text_black(shape):
    has_text_frame = getattr(shape, "has_text_frame", False)
    has_table = getattr(shape, "has_table", False)
    force_unknown_colors = not _shape_has_image(shape)
    shape_fill = getattr(shape, "fill", None)
    has_unknown_fill = getattr(shape_fill, "type", None) is None

    _set_line_black_if_bright(
        getattr(shape, "line", None),
        force_if_unknown=force_unknown_colors and has_unknown_fill,
    )
    #_set_fill_white_if_dark(
    #    shape_fill, force_if_unknown=force_unknown_colors or has_text_frame or has_table
    #)

    if has_text_frame:
        _set_text_frame_black(shape.text_frame)

    if has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                _set_fill_white_if_dark(cell.fill, force_if_unknown=True)
                _set_text_frame_black(cell.text_frame)

    try:
        child_shapes = shape.shapes
    except AttributeError:
        child_shapes = None
    if child_shapes is not None:
        for child_shape in child_shapes:
            _set_shape_text_black(child_shape)


def _strip_template_shapes(template_shapes):
    for shape in list(template_shapes):
        if _shape_has_image(shape) or not getattr(shape, "is_placeholder", False):
            _remove_shape(shape)


def strip_layout(prs):
    """Remove master/layout decoration and color styling from ``prs`` in place."""
    containers = []
    for master in prs.slide_masters:
        containers.append(master)
        containers.extend(master.slide_layouts)

    for container in containers:
        _set_background_white(container)
        _strip_template_shapes(container.shapes)
        for shape in container.shapes:
            _set_shape_text_black(shape)

    for slide in prs.slides:
        _set_background_white(slide)
        for shape in slide.shapes:
            _set_shape_text_black(shape)
    return prs


def stripped_copy(prs):
    """Return a copy of ``prs`` with the layout removed; ``prs`` itself is not modified."""
    buffer = io.BytesIO()
    prs.save(buffer)
    buffer.seek(0)
    return strip_layout(Presentation(buffer))
