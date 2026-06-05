"""
Deterministic PPTX generator for ImmoConsulting presentations.
Handles Inhalt slides programmatically — no AI involved in formatting.
"""
import copy
import io
from lxml import etree
from pptx import Presentation
from pptx.util import Cm, Pt, Emu
from pptx.oxml.ns import qn

TEMPLATE_PATH = "static/template.pptx"

# Inhalt slide right-panel layout constants (in cm)
X_NUM = 15.0       # x position of chapter number boxes
X_TEXT = 18.0      # x position of chapter text boxes
Y_START = 4.5      # top of chapter list area
Y_END = 17.5       # bottom of chapter list area
NUM_W = 1.5        # width of number box
NUM_H = 1.2        # height of number box
TEXT_W = 12.5      # width of text box
TEXT_H_BASE = 1.5  # base height of text box

# Colors
RED_HEX = "C3322D"
NSMAP = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def _cm(val):
    return int(val * 914400 / 2.54)


def _active_color_xml():
    return "<a:solidFill xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main'><a:srgbClr val='C3322D'/></a:solidFill>"


def _grey_color_xml():
    return "<a:solidFill xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main'><a:schemeClr val='bg1'><a:lumMod val='75000'/></a:schemeClr></a:solidFill>"


def _make_number_sp(shape_id, chapter_num, x_cm, y_cm, greyed):
    """Create a chapter number textbox XML element."""
    color = _grey_color_xml() if greyed else _active_color_xml()
    label = f"{chapter_num:02d}"
    xml = f"""<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
               xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:nvSpPr>
    <p:cNvPr id="{shape_id}" name="ChNum_{label}"/>
    <p:cNvSpPr txBox="1"/>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm>
      <a:off x="{_cm(x_cm)}" y="{_cm(y_cm)}"/>
      <a:ext cx="{_cm(NUM_W)}" cy="{_cm(NUM_H)}"/>
    </a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    <a:noFill/>
  </p:spPr>
  <p:txBody>
    <a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr>
    <a:lstStyle/>
    <a:p>
      <a:r>
        <a:rPr lang="en-AT" sz="3600" dirty="0">
          {color}
        </a:rPr>
        <a:t>{label}</a:t>
      </a:r>
    </a:p>
  </p:txBody>
</p:sp>"""
    return etree.fromstring(xml)


def _make_text_sp(shape_id, chapter_num, title, x_cm, y_cm, h_cm, greyed):
    """Create a chapter title textbox XML element."""
    if greyed:
        color_inner = "<a:solidFill><a:schemeClr val='bg1'><a:lumMod val='75000'/></a:schemeClr></a:solidFill>"
    else:
        color_inner = ""

    xml = f"""<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
               xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:nvSpPr>
    <p:cNvPr id="{shape_id}" name="ChText_{chapter_num:02d}"/>
    <p:cNvSpPr txBox="1"/>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm>
      <a:off x="{_cm(x_cm)}" y="{_cm(y_cm)}"/>
      <a:ext cx="{_cm(TEXT_W)}" cy="{_cm(h_cm)}"/>
    </a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    <a:noFill/>
  </p:spPr>
  <p:txBody>
    <a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr>
    <a:lstStyle/>
    <a:p>
      <a:pPr lvl="0" algn="just">
        <a:lnSpc><a:spcPct val="100000"/></a:lnSpc>
      </a:pPr>
      <a:r>
        <a:rPr lang="de-DE" sz="2400" dirty="0">
          {color_inner}
          <a:latin typeface="Arial" pitchFamily="34" charset="0"/>
        </a:rPr>
        <a:t>{_escape(title)}​</a:t>
      </a:r>
    </a:p>
  </p:txBody>
</p:sp>"""
    return etree.fromstring(xml)


def _escape(text):
    return (text
            .replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace('"', "&quot;"))


def _copy_slide_xml(source_slide):
    """Return a deep copy of a slide's spTree children."""
    return [copy.deepcopy(el) for el in source_slide.shapes._spTree]


def _add_inhalt_slide(prs, template_inhalt_slide, chapters, active_chapter_index):
    """
    Clone the template Inhalt slide and populate with N chapters.
    active_chapter_index: 0-based index of the chapter starting now.
    All chapters before it are greyed. Current + future are active.
    """
    layout = template_inhalt_slide.slide_layout
    new_slide = prs.slides.add_slide(layout)
    sp_tree = new_slide.shapes._spTree

    # Clear auto-generated placeholders
    for child in list(sp_tree)[2:]:
        sp_tree.remove(child)

    # Copy background shapes from template (everything except the chapter entries)
    skip_names = {"TextBox 13", "TextBox 14", "TextBox 15",
                  "TextBox 17", "TextBox 18", "TextBox 19"}
    for shape in template_inhalt_slide.shapes:
        if shape.name not in skip_names:
            sp_tree.append(copy.deepcopy(shape.element))

    # Calculate vertical spacing
    n = len(chapters)
    available = Y_END - Y_START
    spacing = available / n

    shape_id_start = 200 + active_chapter_index * 20

    for i, title in enumerate(chapters):
        greyed = i < active_chapter_index
        y_num = Y_START + i * spacing + (spacing - NUM_H) / 2
        y_text = Y_START + i * spacing + (spacing - TEXT_H_BASE) / 2

        num_el = _make_number_sp(
            shape_id=shape_id_start + i * 2,
            chapter_num=i + 1,
            x_cm=X_NUM,
            y_cm=y_num,
            greyed=greyed,
        )
        text_el = _make_text_sp(
            shape_id=shape_id_start + i * 2 + 1,
            chapter_num=i + 1,
            title=title,
            x_cm=X_TEXT,
            y_cm=y_text,
            h_cm=TEXT_H_BASE,
            greyed=greyed,
        )
        sp_tree.append(num_el)
        sp_tree.append(text_el)

    return new_slide


def _fill_title_slide(slide, title, author, date):
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        name = shape.name
        if "1" in name:  # Title placeholder
            tf = shape.text_frame
            tf.paragraphs[0].runs[0].text = title
        elif "2" in name:  # Author
            tf = shape.text_frame
            if tf.paragraphs:
                for run in tf.paragraphs[0].runs:
                    run.text = ""
                if tf.paragraphs[0].runs:
                    tf.paragraphs[0].runs[0].text = author
        elif "3" in name:  # Date
            tf = shape.text_frame
            full = date.split("/")
            if len(tf.paragraphs) >= 2:
                if tf.paragraphs[0].runs:
                    tf.paragraphs[0].runs[0].text = "/".join(full[:2]) + "/" if len(full) >= 2 else date
                if tf.paragraphs[1].runs:
                    tf.paragraphs[1].runs[0].text = full[2] if len(full) >= 3 else ""
            elif tf.paragraphs and tf.paragraphs[0].runs:
                tf.paragraphs[0].runs[0].text = date


def _add_content_slide(prs, template_slide, title, bullets):
    """Add a content slide using the standard content layout from the template."""
    layout = template_slide.slide_layout
    new_slide = prs.slides.add_slide(layout)

    for shape in new_slide.placeholders:
        if shape.placeholder_format.idx == 0:
            shape.text_frame.paragraphs[0].text = title
        elif shape.placeholder_format.idx == 1:
            tf = shape.text_frame
            tf.clear()
            for i, bullet in enumerate(bullets):
                if i == 0:
                    p = tf.paragraphs[0]
                else:
                    p = tf.add_paragraph()
                p.text = bullet

    return new_slide


_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _delete_slides_except_first(prs):
    """
    Delete all slides except the first from the presentation,
    properly removing both the sldIdLst entry and the OPC relationship
    so no duplicate parts end up in the ZIP.
    """
    sldIdLst = prs._element.find(qn("p:sldIdLst"))
    sld_id_elements = list(sldIdLst)[1:]  # all except first

    for sId in sld_id_elements:
        rId = sId.get(f"{{{_REL_NS}}}id")
        if rId:
            prs.part._rels.pop(rId)
        sldIdLst.remove(sId)


def generate(title, author, date, chapters):
    """
    Generate a presentation.

    chapters: list of dicts:
      { "title": str, "bullets": [str, ...] }

    Returns bytes of the generated PPTX.
    """
    prs = Presentation(TEMPLATE_PATH)

    # Grab inhalt template reference BEFORE stripping slides
    template_inhalt_slide = prs.slides[1]

    # Strip all slides except title, removing parts cleanly
    _delete_slides_except_first(prs)

    # Modify title slide
    title_slide = prs.slides[0]
    for shape in title_slide.shapes:
        if not shape.has_text_frame:
            continue
        name = shape.name
        if "Placeholder 1" in name:
            for p in shape.text_frame.paragraphs:
                for r in p.runs:
                    r.text = ""
            if shape.text_frame.paragraphs[0].runs:
                shape.text_frame.paragraphs[0].runs[0].text = title
        elif "Placeholder 2" in name:
            for p in shape.text_frame.paragraphs:
                for r in p.runs:
                    r.text = ""
            if shape.text_frame.paragraphs and shape.text_frame.paragraphs[0].runs:
                shape.text_frame.paragraphs[0].runs[0].text = author
        elif "Placeholder 3" in name:
            for p in shape.text_frame.paragraphs:
                for r in p.runs:
                    r.text = ""
            if shape.text_frame.paragraphs and shape.text_frame.paragraphs[0].runs:
                shape.text_frame.paragraphs[0].runs[0].text = date

    chapter_titles = [ch["title"] for ch in chapters]
    content_layout = prs.slide_layouts[1]

    # Initial overview Inhalt (all chapters active)
    _add_inhalt_slide(prs, template_inhalt_slide, chapter_titles, active_chapter_index=0)

    for ch_idx, chapter in enumerate(chapters):
        ch_title = chapter["title"]
        bullets = chapter.get("bullets", [])

        # Split into slides of max 6 bullets
        for slide_start in range(0, max(1, len(bullets)), 6):
            slide_bullets = bullets[slide_start:slide_start + 6]
            slide_title = ch_title if slide_start == 0 else f"{ch_title} ({slide_start // 6 + 1})"

            new_slide = prs.slides.add_slide(content_layout)
            for ph in new_slide.placeholders:
                if ph.placeholder_format.idx == 0:
                    ph.text_frame.paragraphs[0].text = slide_title
                elif ph.placeholder_format.idx == 1:
                    tf = ph.text_frame
                    tf.clear()
                    for i, bullet in enumerate(slide_bullets):
                        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                        p.text = bullet

        # Inhalt transition before next chapter
        if ch_idx < len(chapters) - 1:
            _add_inhalt_slide(
                prs,
                template_inhalt_slide,
                chapter_titles,
                active_chapter_index=ch_idx + 1,
            )

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.read()
