import io

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

from render_pptx import render_presentation, render_slide


def _picture_bytes():
    img = Image.new("RGB", (100, 100), (255, 0, 0))
    img.paste((0, 0, 255), (50, 0, 100, 100))  # right half blue
    buf = io.BytesIO()
    img.save(buf, "PNG")
    buf.seek(0)
    return buf


def _deck(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(2), Inches(2))
    box.fill.solid()
    box.fill.fore_color.rgb = RGBColor(0, 255, 0)
    pic = slide.shapes.add_picture(_picture_bytes(), Inches(4), Inches(4), Inches(2), Inches(2))
    pic.crop_left = 0.5  # keep only blue half
    path = tmp_path / "t.pptx"
    prs.save(path)
    return path


def test_shape_and_cropped_picture(tmp_path):
    img = render_slide(_deck(tmp_path), 0, width=1000)
    assert img.size == (1000, 750)
    assert img.getpixel((50, 50)) == (0, 255, 0)
    assert img.getpixel((500, 500)) == (0, 0, 255)  # no red from cropped half
    assert img.getpixel((900, 700)) == (255, 255, 255)


def _set_gradient_stops(grad_fill, colors):
    from lxml import etree

    ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    gs_list = grad_fill.find("{%s}gsLst" % ns)
    for stop in list(gs_list):
        gs_list.remove(stop)
    for i, color in enumerate(colors):
        stop = etree.SubElement(
            gs_list, "{%s}gs" % ns, pos=str(i * 100000 // (len(colors) - 1)))
        etree.SubElement(stop, "{%s}srgbClr" % ns, val=color)
    grad_fill.find("{%s}lin" % ns).set("ang", "0")


def test_shape_linear_gradient_uses_all_stops(tmp_path):
    from pptx.enum.shapes import MSO_SHAPE

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(2), Inches(1))
    shape.fill.gradient()
    _set_gradient_stops(shape._element.spPr.find(
        "{http://schemas.openxmlformats.org/drawingml/2006/main}gradFill"),
        ("ff0000", "00ff00", "0000ff"))
    path = tmp_path / "shape-gradient.pptx"
    prs.save(path)

    img = render_slide(path, 0, width=720)
    assert img.getpixel((80, 108))[0] > 220
    assert img.getpixel((144, 108))[1] > 220
    assert img.getpixel((208, 108))[2] > 220


def test_gradient_stop_saturation_modifier():
    from lxml import etree
    from render_pptx.renderer import _xml_color

    color = etree.fromstring(
        b'<a:srgbClr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        b'val="8080c0"><a:satMod val="200000"/></a:srgbClr>')
    assert _xml_color(color, {}) == (96, 96, 224, 255)


def test_background_linear_gradient(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.gradient()
    grad_fill = slide._element.cSld.bg.bgPr.find(
        "{http://schemas.openxmlformats.org/drawingml/2006/main}gradFill")
    _set_gradient_stops(grad_fill, ("ff0000", "0000ff"))
    path = tmp_path / "background-gradient.pptx"
    prs.save(path)

    img = render_slide(path, 0, width=720)
    assert img.getpixel((40, 375))[0] > 220
    assert img.getpixel((680, 375))[2] > 220


def test_table_cell_linear_gradient(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    table = slide.shapes.add_table(
        1, 1, Inches(1), Inches(1), Inches(2), Inches(2)).table
    table.cell(0, 0).fill.gradient()
    grad_fill = table.cell(0, 0)._tc.tcPr.find(
        "{http://schemas.openxmlformats.org/drawingml/2006/main}gradFill")
    _set_gradient_stops(grad_fill, ("ff0000", "0000ff"))
    path = tmp_path / "table-gradient.pptx"
    prs.save(path)

    img = render_slide(path, 0, width=720)
    assert img.getpixel((80, 144))[0] > 220
    assert img.getpixel((208, 144))[2] > 220


def test_export_png(tmp_path):
    paths = render_presentation(_deck(tmp_path), tmp_path / "out", width=500)
    assert len(paths) == 1 and Image.open(paths[0]).format == "PNG"


def _text_deck(tmp_path, text, rotation=0, tabs=()):
    from lxml import etree
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tb = slide.shapes.add_textbox(Inches(1), Inches(3), Inches(8), Inches(1))
    tb.rotation = rotation
    para = tb.text_frame.paragraphs[0]
    para.add_run().text = text
    if tabs:
        ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
        pPr = para._p.get_or_add_pPr()
        lst = etree.SubElement(pPr, "{%s}tabLst" % ns)
        for pos in tabs:
            etree.SubElement(lst, "{%s}tab" % ns, pos=str(int(Inches(pos))), algn="l")
    path = tmp_path / "txt.pptx"
    prs.save(path)
    return path


def _dark_columns(img):
    return [x for x in range(img.width)
            if any(img.getpixel((x, y))[0] < 100 for y in range(img.height))]


def test_tab_uses_ruler_position(tmp_path):
    img = render_slide(_text_deck(tmp_path, "A\tB", tabs=(4,)), 0, width=1000)
    cols = _dark_columns(img)
    # "B" starts at 1in margin + 0.1in inset + 4in tab = 5.1in -> 510px of 1000px (10in)
    assert any(500 <= x <= 530 for x in cols)
    assert not any(130 < x < 500 for x in cols)


def test_text_rotation(tmp_path):
    img = render_slide(_text_deck(tmp_path, "HELLO WORLD", rotation=90), 0, width=1000)
    cols = _dark_columns(img)
    # horizontal text spans wide; rotated by 90 it becomes narrow
    assert max(cols) - min(cols) < 100


def test_placeholder_inherits_bottom_vertical_anchor(tmp_path):
    from pptx.enum.text import MSO_ANCHOR

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    title = slide.shapes.title
    title._base_placeholder.text_frame.vertical_anchor = MSO_ANCHOR.BOTTOM
    title.text = "Hello"
    path = tmp_path / "bottom-anchor.pptx"
    prs.save(path)

    img = render_slide(path, 0, width=1000)
    dark_rows = [y for y in range(img.height)
                 if any(img.getpixel((x, y))[0] < 100 for x in range(img.width))]
    title_midpoint = round((title.top + title.height / 2) / prs.slide_height * img.height)
    assert dark_rows and min(dark_rows) > title_midpoint


def test_indentation_without_tab(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tb = slide.shapes.add_textbox(Inches(1), Inches(3), Inches(8), Inches(1))
    para = tb.text_frame.paragraphs[0]
    para.add_run().text = "Indented"
    para._p.get_or_add_pPr().set("marL", str(int(Inches(2))))
    path = tmp_path / "ind.pptx"
    prs.save(path)
    cols = _dark_columns(render_slide(path, 0, width=1000))
    assert min(cols) >= 300  # 1in box + 0.1in inset + 2in indent -> 310px


def test_font_size_as_specified(tmp_path):
    from render_pptx import renderer
    sizes = []
    orig = renderer._font
    renderer._font = lambda size, bold=False, name=None, italic=False: sizes.append(size) or orig(size, bold, name, italic)
    try:
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        tb = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
        run = tb.text_frame.paragraphs[0].add_run()
        run.text = "x"
        from pptx.util import Pt
        run.font.size = Pt(20)
        path = tmp_path / "f.pptx"
        prs.save(path)
        render_slide(path, 0, width=720)  # 720px / 10in = 72 px per in = 1px per pt
    finally:
        renderer._font = orig
    assert sizes == [20]


def test_theme_text_color(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tb = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = "X"
    run.font.color.theme_color = MSO_THEME_COLOR.ACCENT_1
    path = tmp_path / "theme-color.pptx"
    prs.save(path)

    img = render_slide(path, 0, width=720)
    pixels = img.load()
    assert any(pixels[x, y] == (79, 129, 189)
               for y in range(img.height) for x in range(img.width))


def test_theme_text_color_tint(tmp_path):
    from lxml import etree
    ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tb = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = "X"
    run.font.color.theme_color = MSO_THEME_COLOR.ACCENT_1
    color = run._r.rPr.find("{%s}solidFill/{%s}schemeClr" % (ns, ns))
    etree.SubElement(color, "{%s}tint" % ns, val="50000")
    path = tmp_path / "theme-color-tint.pptx"
    prs.save(path)

    img = render_slide(path, 0, width=720)
    pixels = img.load()
    assert any(pixels[x, y] == (167, 192, 222)
               for y in range(img.height) for x in range(img.width))


def test_shape_style_font_color(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(4), Inches(2))
    shape.text_frame.text = "X"  # autoshape style's fontRef is lt1 (white), no explicit run color
    path = tmp_path / "shape-font-ref.pptx"
    prs.save(path)

    img = render_slide(path, 0, width=720)
    inside = [img.getpixel((x, y)) for x in range(80, 400) for y in range(80, 200)]
    assert (255, 255, 255) in inside
    assert (0, 0, 0) not in inside


def test_inherited_theme_text_color(tmp_path):
    from lxml import etree
    ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tb = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
    tb.text_frame.paragraphs[0].add_run().text = "X"
    lst = tb.text_frame._txBody.find("{%s}lstStyle" % ns)
    lvl = etree.SubElement(lst, "{%s}lvl1pPr" % ns)
    rpr = etree.SubElement(lvl, "{%s}defRPr" % ns)
    fill = etree.SubElement(rpr, "{%s}solidFill" % ns)
    etree.SubElement(fill, "{%s}schemeClr" % ns, val="accent1")
    path = tmp_path / "inherited-theme-color.pptx"
    prs.save(path)

    img = render_slide(path, 0, width=720)
    pixels = img.load()
    assert any(pixels[x, y] == (79, 129, 189)
               for y in range(img.height) for x in range(img.width))


def test_inherited_size_and_font_name(tmp_path):
    from render_pptx import renderer
    seen = []
    orig = renderer._font
    renderer._font = lambda size, bold=False, name=None, italic=False: seen.append((size, name)) or orig(size, bold, name, italic)
    try:
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[0])  # title slide
        slide.shapes.title.text = "T"  # size from master title style (44pt), theme font
        tb = slide.shapes.add_textbox(Inches(1), Inches(5), Inches(4), Inches(1))
        run = tb.text_frame.paragraphs[0].add_run()
        run.text = "x"
        run.font.name = "DejaVu Sans"
        path = tmp_path / "i.pptx"
        prs.save(path)
        render_slide(path, 0, width=720)
    finally:
        renderer._font = orig
    assert seen[0][0] > 19  # title is not rendered with the 18pt fallback
    assert seen[0][1] == "Calibri"
    assert seen[-1] == (18, "DejaVu Sans")


def test_inherited_indentation_and_tabs(tmp_path):
    from lxml import etree
    ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tb = slide.shapes.add_textbox(Inches(1), Inches(3), Inches(8), Inches(1))
    tf = tb.text_frame
    tf.paragraphs[0].add_run().text = "A"
    tf.add_paragraph().add_run().text = "B"
    # indentation and tab stops defined once in the shape's list style, not per paragraph
    lst = tf._txBody.find("{%s}lstStyle" % ns)
    lvl = etree.SubElement(lst, "{%s}lvl1pPr" % ns, marL=str(int(Inches(2))))
    path = tmp_path / "inh.pptx"
    prs.save(path)  # (list style is inserted before save so python-pptx keeps it)
    img = render_slide(path, 0, width=1000)
    assert min(_dark_columns(img)) >= 300


def test_table_theme_fill_modifiers(tmp_path):
    from lxml import etree
    ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    table = slide.shapes.add_table(1, 1, Inches(1), Inches(1), Inches(2), Inches(2)).table
    cell = table.cell(0, 0)
    cell.fill.solid()
    cell.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_6
    scheme_color = cell._tc.tcPr.find("{%s}solidFill/{%s}schemeClr" % (ns, ns))
    etree.SubElement(scheme_color, "{%s}lumMod" % ns, val="60000")
    etree.SubElement(scheme_color, "{%s}lumOff" % ns, val="40000")
    path = tmp_path / "table-theme-fill.pptx"
    prs.save(path)

    img = render_slide(path, 0, width=720)
    assert img.getpixel((144, 144)) == (250, 192, 144)


def test_table_style_alternating_fills_and_cell_override(tmp_path):
    from lxml import etree
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT

    ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    table = slide.shapes.add_table(3, 1, Inches(1), Inches(1), Inches(2), Inches(3)).table
    cell = table.cell(2, 0)
    cell.fill.solid()
    cell.fill.fore_color.rgb = RGBColor(0, 255, 0)
    path = tmp_path / "table-style-fills.pptx"
    prs.save(path)

    prs = Presentation(path)
    table = next(shape.table for shape in prs.slides[0].shapes if shape.has_table)
    style_id = "{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}"
    table._tbl.tblPr.find("{%s}tableStyleId" % ns).text = style_id
    table._tbl.tblPr.set("firstRow", "0")
    table._tbl.tblPr.set("bandRow", "1")

    style_part = prs.part.part_related_by(RT.TABLE_STYLES)
    styles = etree.fromstring(style_part.blob)
    style = etree.SubElement(
        styles, "{%s}tblStyle" % ns,
        styleId="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}",
        styleName="Medium Style 2 - Accent 1")
    whole_fill = etree.SubElement(etree.SubElement(
        etree.SubElement(style, "{%s}wholeTbl" % ns), "{%s}tcStyle" % ns),
        "{%s}fill" % ns)
    etree.SubElement(etree.SubElement(whole_fill, "{%s}solidFill" % ns),
                     "{%s}schemeClr" % ns, val="accent1")
    band_fill = etree.SubElement(etree.SubElement(
        etree.SubElement(style, "{%s}band1H" % ns), "{%s}tcStyle" % ns),
        "{%s}fill" % ns)
    band_color = etree.SubElement(etree.SubElement(
        band_fill, "{%s}solidFill" % ns), "{%s}schemeClr" % ns, val="accent1")
    etree.SubElement(band_color, "{%s}tint" % ns, val="50000")
    style_part._blob = etree.tostring(styles, xml_declaration=True, encoding="UTF-8")

    prs.save(path)

    img = render_slide(path, 0, width=720)
    assert img.getpixel((144, 108)) == (167, 192, 222)
    assert img.getpixel((144, 180)) == (79, 129, 189)
    assert img.getpixel((144, 252)) == (0, 255, 0)


def test_table_style_uses_declared_theme_color(tmp_path):
    from lxml import etree
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT

    ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    table = slide.shapes.add_table(1, 1, Inches(1), Inches(1), Inches(2), Inches(2)).table
    table._tbl.tblPr.set("firstRow", "0")
    table._tbl.tblPr.set("bandRow", "1")
    style_id = "{8A0DE7A6-89E2-40E7-9C1E-5849B6C87C28}"
    table._tbl.tblPr.find("{%s}tableStyleId" % ns).text = style_id

    style_part = prs.part.part_related_by(RT.TABLE_STYLES)
    styles = etree.fromstring(style_part.blob)
    style = etree.SubElement(styles, "{%s}tblStyle" % ns, styleId=style_id)
    fill = etree.SubElement(
        etree.SubElement(
            etree.SubElement(
                etree.SubElement(style, "{%s}band1H" % ns), "{%s}tcStyle" % ns),
            "{%s}fill" % ns),
        "{%s}solidFill" % ns)
    color = etree.SubElement(fill, "{%s}schemeClr" % ns, val="accent4")
    etree.SubElement(color, "{%s}alpha" % ns, val="40000")
    style_part._blob = etree.tostring(styles, xml_declaration=True, encoding="UTF-8")

    path = tmp_path / "table-style-alpha-fill.pptx"
    prs.save(path)
    img = render_slide(path, 0, width=720)
    from render_pptx.renderer import _theme_colors
    theme = _theme_colors(Presentation(path).slide_masters[0])
    assert img.getpixel((144, 144)) == theme["accent4"]


def test_preset_shapes_are_not_boxes(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    for kind in (MSO_SHAPE.RIGHT_ARROW, MSO_SHAPE.DONUT, MSO_SHAPE.UP_ARROW):
        slide.shapes.add_shape(kind, Inches(1), Inches(1), Inches(2), Inches(2))
        img = render_slide_from(prs, tmp_path)
        w, h = img.size
        # corners of the shape's bounding box stay empty for arrows/donuts; donut centre is a hole
        x0, y0 = int(w * 1 / 10), int(h * 1 / 7.5)
        assert img.getpixel((x0 + 2, y0 + 2)) == (255, 255, 255)
        slide.shapes._spTree.remove(slide.shapes[-1]._element)


def test_cloud_has_no_detached_accent_strokes():
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    shape = slide.shapes.add_shape(
        MSO_SHAPE.CLOUD, Inches(1), Inches(1), Inches(5), Inches(3))
    shape.fill.background()
    shape.line.color.rgb = RGBColor(210, 90, 20)

    img = render_slide(prs, 0, width=720).convert("RGB")
    assert img.getpixel((196, 99)) == (255, 255, 255)
    assert img.getpixel((105, 120)) != (255, 255, 255)


def render_slide_from(prs, tmp_path):
    path = tmp_path / "s.pptx"
    prs.save(path)
    return render_slide(path, 0, 1000).convert("RGB")


def test_outline_color_weight_and_dash(tmp_path):
    from pptx.enum.dml import MSO_LINE
    from pptx.util import Pt
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(4), Inches(2))
    shape.fill.background()
    shape.line.color.rgb = RGBColor(255, 0, 0)
    shape.line.width = Pt(6)
    shape.line.dash_style = MSO_LINE.DASH
    img = render_slide_from(prs, tmp_path)
    scale = img.width / prs.slide_width
    y = round(Inches(1) * scale)
    row = [img.getpixel((x, y)) for x in range(round(Inches(1) * scale) + 12, round(Inches(5) * scale) - 12)]
    red = [px == (255, 0, 0) for px in row]
    assert any(red) and not all(red)  # dashes with gaps
    assert all(px in ((255, 0, 0), (255, 255, 255)) or px[1] == px[2] for px in row)
    # thick line: pixels well above the nominal edge are still red inside a dash
    x_dash = next(x for x, r in zip(range(round(Inches(1) * scale) + 12, 10 ** 6), red) if r)
    px = img.getpixel((x_dash, y - 3))
    assert px[0] == 255 and px[1] < 30


def _last_dark_row(img):
    gray = img.convert("L")
    return max(y for y in range(img.height) if any(gray.getpixel((x, y)) < 128 for x in range(300)))


def _break_deck(tmp_path, trailing_break, empty_para_size=None):
    from pptx.util import Pt

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tf = slide.shapes.add_textbox(Inches(0), Inches(0), Inches(8), Inches(5)).text_frame
    tf.paragraphs[0].text = "first"
    tf.paragraphs[0].runs[0].font.size = Pt(20)
    if trailing_break:
        tf.paragraphs[0].add_line_break()
    if empty_para_size:
        from lxml import etree
        end = etree.SubElement(tf.add_paragraph()._p, "{http://schemas.openxmlformats.org/drawingml/2006/main}endParaRPr")
        end.set("sz", str(empty_para_size * 100))
    p = tf.add_paragraph()
    p.text = "second"
    p.runs[0].font.size = Pt(20)
    path = tmp_path / "br.pptx"
    prs.save(path)
    return render_slide(path, 0, width=1000)


def test_trailing_line_break_adds_empty_line(tmp_path):
    plain = _last_dark_row(_break_deck(tmp_path, False))
    with_br = _last_dark_row(_break_deck(tmp_path, True))
    assert with_br - plain > 20  # one extra ~20pt line (~33px at 1000px width)


def test_empty_paragraph_uses_end_paragraph_size(tmp_path):
    small = _last_dark_row(_break_deck(tmp_path, False, empty_para_size=10))
    large = _last_dark_row(_break_deck(tmp_path, False, empty_para_size=40))
    assert large - small > 40


def _spacing_deck(tmp_path, ppr_xml="", body_attrs=None):
    from lxml import etree
    from pptx.util import Pt

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tf = slide.shapes.add_textbox(Inches(0), Inches(0), Inches(8), Inches(5)).text_frame
    for attr, value in (body_attrs or {}).items():
        if attr == "lnSpcReduction":
            etree.SubElement(tf._txBody.bodyPr, "{http://schemas.openxmlformats.org/drawingml/2006/main}normAutofit",
                             lnSpcReduction=value)
        else:
            tf._txBody.bodyPr.set(attr, value)
    for i, text in enumerate(("first", "second")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = text
        p.runs[0].font.size = Pt(20)
        if ppr_xml:
            ppr = p._p.get_or_add_pPr()
            for child in etree.fromstring(
                    '<x xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">%s</x>' % ppr_xml):
                ppr.append(child)
    path = tmp_path / "spc.pptx"
    prs.save(path)
    return _last_dark_row(render_slide(path, 0, width=1000))


def test_line_spacing_percent_and_reduction(tmp_path):
    plain = _spacing_deck(tmp_path)
    double = _spacing_deck(tmp_path, '<a:lnSpc><a:spcPct val="200000"/></a:lnSpc>')
    reduced = _spacing_deck(tmp_path, '<a:lnSpc><a:spcPct val="200000"/></a:lnSpc>',
                            {"lnSpcReduction": "100000"})
    # 20pt * 1.2 = 24pt = 33px per line at 1000px width; two lines each get one extra line
    assert 60 < double - plain < 75
    assert abs(reduced - plain) <= 2


def test_space_before_and_after_paragraph(tmp_path):
    plain = _spacing_deck(tmp_path)
    spaced = _spacing_deck(tmp_path, '<a:spcBef><a:spcPts val="3600"/></a:spcBef>'
                                     '<a:spcAft><a:spcPts val="3600"/></a:spcAft>')
    # only the gap between the two paragraphs counts: 36pt + 36pt = 100px
    assert 95 < spaced - plain < 105
    first_last = _spacing_deck(tmp_path, '<a:spcBef><a:spcPts val="3600"/></a:spcBef>',
                               {"spcFirstLastPara": "1"})
    assert 95 < first_last - plain < 105


def test_body_inset(tmp_path):
    plain = _spacing_deck(tmp_path)
    inset = _spacing_deck(tmp_path, body_attrs={"tIns": str(Inches(1))})
    assert 90 < inset - plain < 100  # 1in replaces the default 0.05in top inset


def test_greyscale(tmp_path):
    img = render_slide(str(_deck(tmp_path)), width=200, greyscale=True)
    assert img.mode == "L"
    assert render_slide(str(_deck(tmp_path)), width=200).mode == "RGB"


def test_keep_layout_false_removes_master_decoration(tmp_path):
    prs = Presentation()
    master = prs.slide_masters[0]
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    deco = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(2), Inches(2))
    deco.fill.solid()
    deco.fill.fore_color.rgb = RGBColor(255, 0, 0)
    master.shapes._spTree.append(deco._element)  # move the shape onto the master
    master.background.fill.solid()
    master.background.fill.fore_color.rgb = RGBColor(0, 0, 128)

    with_layout = render_slide(prs, width=200)
    assert with_layout.getpixel((5, 5)) == (255, 0, 0)
    assert with_layout.getpixel((190, 140)) == (0, 0, 128)

    stripped = render_slide(prs, width=200, keep_layout=False)
    assert stripped.getpixel((5, 5)) == (255, 255, 255)
    assert stripped.getpixel((190, 140)) == (255, 255, 255)

    # the original presentation is left untouched
    assert render_slide(prs, width=200).getpixel((5, 5)) == (255, 0, 0)


def test_cli_flags(tmp_path):
    from render_pptx.cli import main
    main([str(_deck(tmp_path)), str(tmp_path / "out"), "--width", "200", "--no-layout", "--greyscale"])
    assert Image.open(tmp_path / "out" / "slide_1.png").mode == "L"
