# -*- coding: utf-8 -*-
"""
Reference Template Builder for Laporan PKL SMK Darussalam Martapura & Makalah Ilmiah
Menerapkan seluruh standardisasi:
- SMK_DARUSSALAM_INFO (identitas sekolah, kepala sekolah, 5 jurusan)
- to_twips() OpenXML conversion
- set_p_formatting() & set_run_font()
- set_cell_margins(), set_table_borders_none(), apply_plain_table_grid()
- add_cover_anchor(), build_pengesahan_table(), add_toc_field()
- setup_chapter_heading2_numbering(), add_seq_caption(), add_tof_field()
- insert_svg_with_png_fallback(), normalize_image()
- add_centered_page_footer() (LowerRoman bagian awal & Decimal mulai 1 bagian isi)
- find_para_index() & find_table_containing() (locator dinamis)
"""

import os
import docx
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

SMK_DARUSSALAM_INFO = {
    "school_name": "SMK DARUSSALAM MARTAPURA",
    "foundation": "YAYASAN PONDOK PESANTREN DARUSSALAM MARTAPURA",
    "npsn": "30300243",
    "address": "Jl. Tanjung Rema, Kec. Martapura, Kab. Banjar, Kalimantan Selatan",
    "regency": "KABUPATEN BANJAR",
    "province": "KALIMANTAN SELATAN",
    "city": "Martapura",
    "principal": "Drs. H. M. Yuseran Ya'cub",
    "majors": {
        "TP": "Teknik Pemesinan",
        "DKV": "Desain Komunikasi Visual",
        "TSM": "Teknik Sepeda Motor",
        "TKR": "Teknik Kendaraan Ringan",
        "KPR": "Asisten Keperawatan",
    },
}

def to_twips(val):
    if val is None:
        return None
    if hasattr(val, 'pt'):
        return int(val.pt * 20)
    if hasattr(val, 'cm'):
        return int(val.cm * 567)
    if isinstance(val, (int, float)):
        return int(val * 20) if val <= 50 else int(val)
    return int(val)

def set_run_font(run, name="Times New Roman", size=Pt(12), bold=False, italic=False, color_rgb=(0, 0, 0)):
    """Apply Times New Roman consistently across ASCII, HAnsi, and Complex Script font slots."""
    run.font.name = name
    run.font.size = size
    run.font.bold = bold
    run.font.italic = italic
    if color_rgb is not None:
        run.font.color.rgb = RGBColor(*color_rgb)
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)
    rFonts.set(qn("w:cs"), name)

def set_p_formatting(p, style=None, align=None, left=None, first_line=None, hanging=None,
                     space_before=None, space_after=None, line_spacing=1.5):
    if style:
        p.style = style
    if align is not None:
        p.alignment = align
        
    pPr = p._p.get_or_add_pPr()
    
    if left is not None or first_line is not None or hanging is not None:
        for child in list(pPr):
            if child.tag.endswith('ind'):
                pPr.remove(child)
        ind_elem = parse_xml(f'<w:ind {nsdecls("w")}/>')
        if left is not None:
            ind_elem.set(qn('w:left'), str(to_twips(left)))
        if first_line is not None:
            ind_elem.set(qn('w:firstLine'), str(to_twips(first_line)))
        if hanging is not None:
            ind_elem.set(qn('w:hanging'), str(to_twips(hanging)))
        pPr.append(ind_elem)
        
    if space_before is not None or space_after is not None or line_spacing is not None:
        for child in list(pPr):
            if child.tag.endswith('spacing'):
                pPr.remove(child)
        sp_elem = parse_xml(f'<w:spacing {nsdecls("w")}/>')
        if space_before is not None:
            sp_elem.set(qn('w:before'), str(to_twips(space_before)))
        if space_after is not None:
            sp_elem.set(qn('w:after'), str(to_twips(space_after)))
        if line_spacing is not None:
            line_val = int(line_spacing * 240)
            sp_elem.set(qn('w:line'), str(line_val))
            sp_elem.set(qn('w:lineRule'), 'auto')
        pPr.append(sp_elem)

def set_section_margins(section):
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(3.0)
    section.left_margin = Cm(4.0)
    section.bottom_margin = Cm(3.0)
    section.right_margin = Cm(3.0)

def add_page_number_field(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)

def add_toc_field(paragraph):
    sdt_xml = f'''
    <w:sdt {nsdecls("w")}>
      <w:sdtPr>
        <w:docPartObj>
          <w:docPartGallery w:val="Table of Contents"/>
          <w:docPartUnique/>
        </w:docPartObj>
      </w:sdtPr>
      <w:sdtContent>
        <w:p>
          <w:pPr><w:pStyle w:val="TOCHeading"/></w:pPr>
        </w:p>
        <w:p>
          <w:pPr>
            <w:pStyle w:val="TOC1"/>
            <w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8500"/></w:tabs>
          </w:pPr>
          <w:fldSimple w:instr="TOC \\o &quot;1-3&quot; \\h \\z \\u"/>
        </w:p>
      </w:sdtContent>
    </w:sdt>
    '''
    paragraph._p.addprevious(parse_xml(sdt_xml))

def configure_document_styles(doc, space_after_pt=0, caption_size=Pt(12), caption_italic=False):
    """Configure base paragraph, heading, caption, TOC, and Table of Figures styles."""
    style_normal = doc.styles['Normal']
    style_normal.font.name = 'Times New Roman'
    style_normal.font.size = Pt(12)
    style_normal.font.color.rgb = RGBColor(0, 0, 0)
    style_normal.paragraph_format.line_spacing = 1.5
    style_normal.paragraph_format.space_before = Pt(0)
    style_normal.paragraph_format.space_after = Pt(space_after_pt)

    # Heading 1
    h1 = doc.styles['Heading 1']
    h1.font.name = 'Times New Roman'
    h1.font.size = Pt(14)
    h1.font.bold = True
    h1.font.color.rgb = RGBColor(0, 0, 0)
    h1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    h1.paragraph_format.line_spacing = 1.5
    h1.paragraph_format.space_before = Pt(6)
    h1.paragraph_format.space_after = Pt(6)

    # Heading 2
    h2 = doc.styles['Heading 2']
    h2.font.name = 'Times New Roman'
    h2.font.size = Pt(12)
    h2.font.bold = True
    h2.font.color.rgb = RGBColor(0, 0, 0)
    h2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h2.paragraph_format.line_spacing = 1.5
    h2.paragraph_format.space_before = Pt(10)
    h2.paragraph_format.space_after = Pt(0)

    # Heading 3
    h3 = doc.styles['Heading 3']
    h3.font.name = 'Times New Roman'
    h3.font.size = Pt(12)
    h3.font.bold = True
    h3.font.color.rgb = RGBColor(0, 0, 0)
    h3.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h3.paragraph_format.line_spacing = 1.5
    h3.paragraph_format.space_before = Pt(6)
    h3.paragraph_format.space_after = Pt(0)

    ensure_toc_and_tof_styles(doc, caption_size=caption_size, caption_italic=caption_italic)


def set_cell_margins(cell, top=80, bottom=80, left=120, right=120):
    """Set table cell padding in dxa/twips."""
    tcPr = cell._tc.get_or_add_tcPr()
    for child in list(tcPr):
        if child.tag.endswith("tcMar"):
            tcPr.remove(child)
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders_none(table):
    """Remove all borders from a table (useful for Pengesahan / Pengujian layout tables)."""
    tblPr = table._tbl.tblPr
    for child in list(tblPr):
        if child.tag.endswith("tblBorders"):
            tblPr.remove(child)
    borders_xml = f"""
    <w:tblBorders {nsdecls("w")}>
        <w:top w:val="none"/>
        <w:bottom w:val="none"/>
        <w:left w:val="none"/>
        <w:right w:val="none"/>
        <w:insideH w:val="none"/>
        <w:insideV w:val="none"/>
    </w:tblBorders>
    """
    tblPr.append(parse_xml(borders_xml))


def set_table_borders_grid(table, color="000000", sz="4"):
    """Apply uniform single black grid borders to a data table."""
    tblPr = table._tbl.tblPr
    for child in list(tblPr):
        if child.tag.endswith("tblBorders"):
            tblPr.remove(child)
    borders_xml = f"""
    <w:tblBorders {nsdecls("w")}>
        <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
        <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
        <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
        <w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
        <w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
        <w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>
    </w:tblBorders>
    """
    tblPr.append(parse_xml(borders_xml))


def apply_plain_table_grid(table):
    """Apply Word's standard Table Grid style without cell shading or custom border overrides."""
    table.style = table._parent.part.document.styles["Table Grid"]
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = table._tbl.tblPr
    for tag in ("tblBorders", "shd"):
        for el in list(tblPr.findall(qn(f"w:{tag}"))):
            tblPr.remove(el)
    for row_idx, row in enumerate(table.rows):
        for cell in row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            for tag in ("tcBorders", "shd"):
                for el in list(tcPr.findall(qn(f"w:{tag}"))):
                    tcPr.remove(el)
            for p in cell.paragraphs:
                set_p_formatting(p, align=WD_ALIGN_PARAGRAPH.CENTER, left=0, first_line=0,
                                 space_before=0, space_after=0, line_spacing=1.15)
                for r in p.runs:
                    set_run_font(r, name="Times New Roman", size=Pt(12), bold=(row_idx == 0))


def ensure_toc_and_tof_styles(doc, caption_size=Pt(12), caption_italic=False):
    """Ensure Caption, TableofFigures (styleId), and lowercase toc 1/2/3 styles exist without Word COM conflicts."""
    for sname in ("Caption", "List Paragraph"):
        try:
            st = doc.styles[sname]
        except KeyError:
            st = doc.styles.add_style(sname, docx.enum.style.WD_STYLE_TYPE.PARAGRAPH)
        st.font.name = "Times New Roman"
        st.font.color.rgb = RGBColor(0, 0, 0)
        if sname == "Caption":
            st.font.size = caption_size
            st.font.bold = False
            st.font.italic = caption_italic
            st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            st.paragraph_format.line_spacing = 1.15
            st.paragraph_format.space_before = Pt(0)
            st.paragraph_format.space_after = Pt(0)
            st_rPr = st._element.get_or_add_rPr()
            for tag in ("b", "bCs", "i", "iCs", "sz", "szCs"):
                for el in list(st_rPr.findall(qn(f"w:{tag}"))):
                    st_rPr.remove(el)
            sz_half_pt = str(int(caption_size.pt * 2))
            st_rPr.append(parse_xml(f'<w:sz {nsdecls("w")} w:val="{sz_half_pt}"/>'))
            st_rPr.append(parse_xml(f'<w:szCs {nsdecls("w")} w:val="{sz_half_pt}"/>'))
        else:
            st.font.size = Pt(12)

    try:
        tof = doc.styles["table of figures"]
    except KeyError:
        tof = doc.styles.add_style("table of figures", docx.enum.style.WD_STYLE_TYPE.PARAGRAPH)
        tof._element.set(qn("w:styleId"), "TableofFigures")
    tof.font.name = "Times New Roman"
    tof.font.size = Pt(11)
    tof.font.color.rgb = RGBColor(0, 0, 0)

    for sname, sid, sz, bold in [
        ("toc 1", "TOC1", 12, True),
        ("toc 2", "TOC2", 12, False),
        ("toc 3", "TOC3", 11, False),
    ]:
        try:
            st = doc.styles[sname]
        except KeyError:
            st = doc.styles.add_style(sname, docx.enum.style.WD_STYLE_TYPE.PARAGRAPH)
            st._element.set(qn("w:styleId"), sid)
        st.font.name = "Times New Roman"
        st.font.size = Pt(sz)
        st.font.bold = bold
        st.font.color.rgb = RGBColor(0, 0, 0)
        st.paragraph_format.line_spacing = 1.15
        st.paragraph_format.space_before = Pt(0)
        st.paragraph_format.space_after = Pt(2)


def setup_chapter_heading2_numbering(doc, num_chapters=5, base_id=901):
    """Create separate upperLetter (A., B., C.) abstractNum+num per chapter so each BAB restarts at A."""
    tmp_p = doc.add_paragraph(style="List Number")
    tmp_p._element.getparent().remove(tmp_p._element)

    numbering_elm = doc.part.numbering_part.numbering_definitions._numbering
    num_ids = []
    for offset in range(num_chapters):
        aid = base_id + offset
        abstract_xml = f"""
        <w:abstractNum {nsdecls("w")} w:abstractNumId="{aid}">
          <w:multiLevelType w:val="singleLevel"/>
          <w:lvl w:ilvl="0">
            <w:start w:val="1"/>
            <w:numFmt w:val="upperLetter"/>
            <w:lvlText w:val="%1."/>
            <w:lvlJc w:val="left"/>
            <w:pPr>
              <w:ind w:left="425" w:hanging="425"/>
            </w:pPr>
            <w:rPr>
              <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>
              <w:b/>
              <w:sz w:val="24"/>
            </w:rPr>
          </w:lvl>
        </w:abstractNum>
        """
        numbering_elm.append(parse_xml(abstract_xml))
        num_ids.append(aid)
    for aid in num_ids:
        num_xml = f"""
        <w:num {nsdecls("w")} w:numId="{aid}">
          <w:abstractNumId w:val="{aid}"/>
        </w:num>
        """
        numbering_elm.append(parse_xml(num_xml))
    return num_ids


def set_p_num_pr(p, num_id, ilvl=0):
    """Bind a paragraph to a specific Word numbering definition (numId)."""
    pPr = p._p.get_or_add_pPr()
    for child in list(pPr):
        if child.tag.endswith("numPr"):
            pPr.remove(child)
    pPr.append(parse_xml(f'<w:numPr {nsdecls("w")}><w:ilvl w:val="{ilvl}"/><w:numId w:val="{num_id}"/></w:numPr>'))


def add_seq_caption(doc, label_prefix, seq_name, title_text, bold=False, italic=False, size=Pt(12), space_before=0, space_after=0, align=None):
    """Insert a Word Caption paragraph with a native SEQ field (defaults: 12pt regular, 0pt spacing, JUSTIFY for Tabel / CENTER for Gambar)."""
    if align is None:
        align = WD_ALIGN_PARAGRAPH.JUSTIFY if label_prefix.strip().startswith("Tabel") else WD_ALIGN_PARAGRAPH.CENTER
    p = doc.add_paragraph()
    set_p_formatting(
        p,
        style="Caption",
        align=align,
        space_before=space_before,
        space_after=space_after,
        line_spacing=1.15,
    )
    r_pre = p.add_run(label_prefix)
    set_run_font(r_pre, size=size, bold=bold, italic=italic)

    for tag_xml in [
        f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>',
        f'<w:instrText {nsdecls("w")} xml:space="preserve"> SEQ {seq_name} \\* ARABIC </w:instrText>',
        f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>',
    ]:
        r_f = p.add_run()
        set_run_font(r_f, size=size, bold=bold, italic=italic)
        r_f._r.append(parse_xml(tag_xml))

    r_val = p.add_run("1")
    set_run_font(r_val, size=size, bold=bold, italic=italic)

    r_end = p.add_run()
    set_run_font(r_end, size=size, bold=bold, italic=italic)
    r_end._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))

    r_tit = p.add_run(f" {title_text}")
    set_run_font(r_tit, size=size, bold=bold, italic=italic)
    return p


def insert_svg_with_png_fallback(doc, paragraph, svg_path, png_path, width=Cm(12.5), part_name="diagram.svg"):
    """Embed a Word-safe vector SVG (no <filter>) with PNG fallback via asvg:svgBlip."""
    paragraph.text = ""
    for child in list(paragraph._p):
        if child.tag.endswith("r"):
            paragraph._p.remove(child)
    run = paragraph.add_run()
    run.add_picture(png_path, width=width)

    if svg_path and os.path.exists(svg_path):
        with open(svg_path, "rb") as f:
            svg_bytes = f.read()
        svg_partname = PackURI(f"/word/media/{part_name}")
        existing = [part for part in doc.part.package.parts if part.partname == svg_partname]
        if existing:
            svg_part = existing[0]
            svg_part._blob = svg_bytes
        else:
            svg_part = Part(svg_partname, "image/svg+xml", svg_bytes, doc.part.package)
        r_id_svg = doc.part.relate_to(svg_part, RT.IMAGE)

        a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
        blips = paragraph._p.findall(f".//{{{a_ns}}}blip")
        if blips:
            blip = blips[0]
            for old_ext in list(blip.findall(f"{{{a_ns}}}extLst")):
                blip.remove(old_ext)
            ext_lst = parse_xml(
                f'<a:extLst xmlns:a="{a_ns}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                f'  <a:ext uri="{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}">'
                f'    <asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="{r_id_svg}"/>'
                f'  </a:ext>'
                f'</a:extLst>'
            )
            blip.append(ext_lst)
    return paragraph


def add_tof_field(doc, seq_label, tab_pos=7938):
    """Insert an automatic Word Table of Figures field paragraph (TOC \\h \\z \\c)."""
    p = doc.add_paragraph()
    p.style = "table of figures"
    pPr = p._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:tabs {nsdecls("w")}><w:tab w:val="right" w:leader="dot" w:pos="{tab_pos}"/></w:tabs>'))
    set_p_formatting(p, space_before=0, space_after=0, line_spacing=1.2)

    for tag_xml in [
        f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>',
        f'<w:instrText {nsdecls("w")} xml:space="preserve"> TOC \\h \\z \\c "{seq_label}" </w:instrText>',
        f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>',
        f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>',
    ]:
        r = p.add_run()
        set_run_font(r, size=Pt(11))
        r._r.append(parse_xml(tag_xml))
    return p


def normalize_image(src_path, out_path, max_width=1400, quality=88):
    """Apply EXIF orientation correction, convert to RGB, and resize huge camera photos for crisp DOCX output."""
    from PIL import Image, ImageOps

    im = Image.open(src_path)
    im = ImageOps.exif_transpose(im)
    if im.mode in ("RGBA", "LA", "P"):
        bg = Image.new("RGB", im.size, (255, 255, 255))
        if im.mode == "P":
            im = im.convert("RGBA")
        bg.paste(im, mask=im.split()[-1] if im.mode in ("RGBA", "LA") else None)
        im = bg
    else:
        im = im.convert("RGB")
    if im.width > max_width:
        new_h = int(im.height * (max_width / im.width))
        im = im.resize((max_width, new_h), Image.Resampling.LANCZOS)
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    im.save(out_path, "JPEG", quality=quality)
    return out_path


def update_word_fields(docx_path, export_pdf_path=None):
    """Update SEQ captions, TOC, and Tables of Figures via Microsoft Word COM on Windows (optional PDF export)."""
    import win32com.client

    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        wdoc = word.Documents.Open(os.path.abspath(docx_path))
        wdoc.Fields.Update()
        wdoc.Repaginate()
        for toc in wdoc.TablesOfContents:
            toc.Update()
        for tof in wdoc.TablesOfFigures:
            tof.Update()
        wdoc.Fields.Update()
        wdoc.Repaginate()
        wdoc.Save()
        stats = {
            "pages": wdoc.ComputeStatistics(2),
            "toc_count": wdoc.TablesOfContents.Count,
            "tof_count": wdoc.TablesOfFigures.Count,
        }
        if export_pdf_path:
            wdoc.ExportAsFixedFormat(os.path.abspath(export_pdf_path), 17)
        wdoc.Close(False)
        return stats
    finally:
        word.Quit()


def add_cover_anchor(doc, text="COVER"):
    """Insert a tiny white Heading 1 anchor so the cover page appears in Word's automatic TOC."""
    p_cov_anchor = doc.add_paragraph()
    p_cov_anchor.style = "Heading 1"
    set_p_formatting(p_cov_anchor, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=0, line_spacing=1.0)
    r_anchor = p_cov_anchor.add_run(text)
    set_run_font(r_anchor, size=Pt(3), bold=False, color_rgb=(255, 255, 255))
    return p_cov_anchor


def build_pengesahan_table(
    doc,
    pembimbing_dudi,
    pembimbing_sekolah,
    pimpinan_dudi,
    kepala_sekolah=SMK_DARUSSALAM_INFO["principal"],
):
    """Build the borderless Halaman Pengesahan table with merged centered Mengesahkan/Mengetahui rows."""
    table = doc.add_table(rows=8, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders_none(table)

    rows_data = [
        ("merged", "Mengesahkan:", None),
        ("cols", "Pembimbing Lapangan (DU/DI),", "Pembimbing Sekolah,"),
        ("cols", "\n\n", "\n\n"),
        ("bold", pembimbing_dudi, pembimbing_sekolah),
        ("merged", "Mengetahui:", None),
        ("cols", "Pimpinan Industri / Instansi,", "Kepala SMK Darussalam Martapura,"),
        ("cols", "\n\n", "\n\n"),
        ("bold", pimpinan_dudi, kepala_sekolah),
    ]

    for r_idx, (kind, left_txt, right_txt) in enumerate(rows_data):
        if kind == "merged":
            cell = table.cell(r_idx, 0).merge(table.cell(r_idx, 1))
            set_cell_margins(cell, top=60, bottom=40, left=80, right=80)
            p = cell.paragraphs[0]
            set_p_formatting(p, align=WD_ALIGN_PARAGRAPH.CENTER, left=0, first_line=0,
                             space_before=0, space_after=0, line_spacing=1.15)
            r = p.add_run(left_txt)
            set_run_font(r, size=Pt(12), bold=True)
        else:
            for c_idx, txt in enumerate((left_txt, right_txt)):
                cell = table.cell(r_idx, c_idx)
                set_cell_margins(cell, top=30, bottom=30, left=80, right=80)
                p = cell.paragraphs[0]
                set_p_formatting(p, align=WD_ALIGN_PARAGRAPH.CENTER, left=0, first_line=0,
                                 space_before=0, space_after=0, line_spacing=1.15)
                if txt:
                    r = p.add_run(txt)
                    set_run_font(r, size=Pt(12), bold=(kind == "bold"))
    return table


def add_centered_page_footer(section, num_format="lowerRoman", start_at=None, hide_first_page=False):
    """Configure centered bottom page numbering (lowerRoman for front matter, decimal for body)."""
    section.different_first_page_header_footer = hide_first_page
    footer = section.footer
    footer.is_linked_to_previous = False

    if hide_first_page:
        fp_footer = section.first_page_footer
        fp_footer.is_linked_to_previous = False
        for p in fp_footer.paragraphs:
            p.text = ""

    pg_num_type = section._sectPr.find(qn("w:pgNumType"))
    if pg_num_type is None:
        pg_num_type = parse_xml(f'<w:pgNumType {nsdecls("w")}/>')
        section._sectPr.append(pg_num_type)
    pg_num_type.set(qn("w:fmt"), num_format)
    if start_at is not None:
        pg_num_type.set(qn("w:start"), str(start_at))
    elif qn("w:start") in pg_num_type.attrib:
        del pg_num_type.attrib[qn("w:start")]

    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.text = ""
    set_p_formatting(p, align=WD_ALIGN_PARAGRAPH.CENTER, left=0, first_line=0,
                     space_before=0, space_after=0, line_spacing=1.0)
    r = p.add_run()
    set_run_font(r, size=Pt(12))
    add_page_number_field(r)
    return p


def find_para_index(doc, needle, exact=False):
    """Locate a paragraph index dynamically by text instead of relying on brittle hard-coded indices."""
    target = needle.strip().lower()
    for idx, p in enumerate(doc.paragraphs):
        txt = p.text.strip().lower()
        if (txt == target) if exact else (target in txt):
            return idx
    return None


def find_table_containing(doc, needle):
    """Locate a table dynamically by cell text instead of hard-coding doc.tables[i]."""
    target = needle.strip().lower()
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                if target in cell.text.lower():
                    return tbl
    return None
