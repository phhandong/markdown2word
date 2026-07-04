# -*- coding: utf-8 -*-
"""
Post-process pandoc docx output:
1. Three-line (academic) tables: ONLY top (thick) + bottom (thick) at table
   level, and a thin bottom border under the header row cells. All other
   borders are OMITTED (not sz=0) so Word does not render hairlines.
2. Remap pStyle ImageCaption -> FigureCaption (matches reference doc style).
3. Ensure header row repeats (tblHeader).
4. Apply font/size/bold/italic/color from style.config to the docx's
   styles.xml — overrides docDefaults, Normal, heading 1-4, FigureCaption,
   TableCaption, Reference. This makes style.config the single source of
   truth for fonts; the reference template's fonts are overridden.

Usage: python postprocess_docx.py <input.docx> <output.docx> [style.config]
"""
import sys, re, shutil, zipfile, configparser
from pathlib import Path

THICK = '12'   # 1.5pt
THIN  = '6'    # 0.75pt
BLACK = '000000'

# ---- style.config loading ----
# Map config section -> style name in styles.xml (matched by <w:name w:val="...">).
# 'docDefaults' is special: it sets the document-wide default run properties.
STYLE_MAP = [
    ('body',            '__docDefaults__'),  # special-cased
    ('body',            'Normal'),
    ('h1',              'heading 1'),
    ('h2',              'heading 2'),
    ('h3',              'heading 3'),
    ('h4',              'heading 4'),
    ('figure_caption',  'Figure Caption'),
    ('table_caption',   'Table Caption'),
    ('reference',       'Reference'),
]

def str_to_bool(s):
    return str(s).strip().lower() in ('true', '1', 'yes', 'on')

def build_rpr(cfg, section):
    """Build a <w:rPr>...</w:rPr> from a config section."""
    font_cn = cfg.get(section, 'font_cn', fallback='宋体')
    font_latin = cfg.get(section, 'font_latin', fallback='Times New Roman')
    size = cfg.get(section, 'size', fallback='24')
    bold = str_to_bool(cfg.get(section, 'bold', fallback='false'))
    italic = str_to_bool(cfg.get(section, 'italic', fallback='false'))
    color = cfg.get(section, 'color', fallback='000000')
    parts = [f'<w:rFonts w:ascii="{font_latin}" w:eastAsia="{font_cn}" '
             f'w:hAnsi="{font_latin}" w:cs="{font_latin}" w:hint="eastAsia"/>']
    if bold:
        parts.append('<w:b/><w:bCs/>')
    if italic:
        parts.append('<w:i/><w:iCs/>')
    else:
        parts.append('<w:i w:val="0"/><w:iCs w:val="0"/>')
    parts.append(f'<w:color w:val="{color}"/>')
    parts.append(f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>')
    return '<w:rPr>' + ''.join(parts) + '</w:rPr>'

def load_config(path):
    cfg = configparser.ConfigParser()
    if path and Path(path).is_file():
        cfg.read(path, encoding='utf-8')
    return cfg

# ---- styles.xml processing ----
def process_styles_xml(xml: str, cfg) -> str:
    # 1. docDefaults: replace the rPr inside <w:rPrDefault>
    if cfg.has_section('body'):
        rpr = build_rpr(cfg, 'body')
        if '<w:rPrDefault>' in xml:
            xml = re.sub(r'(<w:rPrDefault>).*?(</w:rPrDefault>)',
                         lambda m: m.group(1) + rpr + m.group(2), xml, count=1, flags=re.S)
        else:
            xml = re.sub(r'(<w:docDefaults>)',
                         r'\1<w:rPrDefault>' + rpr + '</w:rPrDefault>', xml, count=1)

    # 2. per-style rPr override
    for section, style_name in STYLE_MAP:
        if style_name == '__docDefaults__':
            continue  # already handled above
        if not cfg.has_section(section):
            continue
        rpr = build_rpr(cfg, section)
        xml = override_style_rpr(xml, style_name, rpr)
    return xml

def override_style_rpr(xml: str, style_name: str, rpr: str) -> str:
    """Replace (or inject) the <w:rPr> inside the style whose w:name == style_name."""
    # Match the whole <w:style ...>...</w:style> block that contains the name.
    # Allow optional whitespace before /> in the name tag.
    name_pat = r'<w:name\s+w:val="' + re.escape(style_name) + r'"\s*/>'
    pat = r'(<w:style\b[^>]*>(?:(?!</w:style>).)*?' + name_pat + r'(?:(?!</w:style>).)*?</w:style>)'
    m = re.search(pat, xml, flags=re.S)
    if not m:
        return xml  # style not present, skip
    block = m.group(1)
    if '<w:rPr>' in block:
        new_block = re.sub(r'<w:rPr>.*?</w:rPr>', rpr, block, count=1, flags=re.S)
    elif '</w:pPr>' in block:
        new_block = block.replace('</w:pPr>', rpr + '</w:pPr>', 1)
    else:
        new_block = block.replace('</w:style>', rpr + '</w:style>', 1)
    return xml[:m.start()] + new_block + xml[m.end():]

# ---- document.xml processing ----
def tbl_borders():
    return (f'<w:tblBorders>'
            f'<w:top w:val="single" w:sz="{THICK}" w:space="0" w:color="{BLACK}"/>'
            f'<w:bottom w:val="single" w:sz="{THICK}" w:space="0" w:color="{BLACK}"/>'
            f'</w:tblBorders>')

def tc_header_borders():
    return (f'<w:tcBorders>'
            f'<w:bottom w:val="single" w:sz="{THIN}" w:space="0" w:color="{BLACK}"/>'
            f'</w:tcBorders>')

def process_document_xml(xml: str) -> str:
    # 1. remap caption style
    xml = xml.replace('<w:pStyle w:val="ImageCaption"/>',
                      '<w:pStyle w:val="FigureCaption"/>')
    xml = xml.replace('<w:pStyle w:val="ImageCaption" />',
                      '<w:pStyle w:val="FigureCaption" />')

    def transform_table(m):
        tbl = m.group(0)
        tbl = re.sub(r'<w:tblBorders>.*?</w:tblBorders>', '', tbl, flags=re.S)
        tbl = re.sub(r'<w:tcBorders>.*?</w:tcBorders>', '', tbl, flags=re.S)
        borders = tbl_borders()
        if '<w:tblPr>' in tbl:
            tbl = tbl.replace('</w:tblPr>', borders + '</w:tblPr>', 1)
        else:
            tbl = tbl.replace('<w:tbl>', '<w:tbl><w:tblPr>' + borders + '</w:tblPr>', 1)
        tr_match = re.search(r'<w:tr[ >].*?</w:tr>', tbl, re.S)
        if tr_match:
            tr = tr_match.group(0)
            if '<w:trPr>' in tr:
                if '<w:tblHeader' not in tr:
                    tr = tr.replace('</w:trPr>', '<w:tblHeader/></w:trPr>', 1)
            else:
                tr = re.sub(r'(<w:tr[^>]*>)', r'\1<w:trPr><w:tblHeader/></w:trPr>', tr, count=1)
            def add_tc(tc_m):
                tc = tc_m.group(0)
                b = tc_header_borders()
                if '<w:tcPr>' in tc:
                    tc = tc.replace('</w:tcPr>', b + '</w:tcPr>', 1)
                else:
                    tc = re.sub(r'(<w:tc[^>]*>)', r'\1<w:tcPr>' + b + '</w:tcPr>', tc, count=1)
                def strip_lead(tm):
                    return tm.group(1) + tm.group(2).lstrip(' \t　') + tm.group(3)
                tc = re.sub(r'(<w:t[^>]*>)([^<]*)(</w:t>)', strip_lead, tc)
                return tc
            tr = re.sub(r'<w:tc[ >].*?</w:tc>', add_tc, tr, flags=re.S)
            tbl = tbl[:tr_match.start()] + tr + tbl[tr_match.end():]
        # every row: add <w:cantSplit/> so a single row never breaks across pages
        def add_cant_split(tr_m):
            tr = tr_m.group(0)
            if '<w:trPr>' in tr:
                if '<w:cantSplit' not in tr:
                    tr = tr.replace('</w:trPr>', '<w:cantSplit/></w:trPr>', 1)
            else:
                tr = re.sub(r'(<w:tr[^>]*>)', r'\1<w:trPr><w:cantSplit/></w:trPr>', tr, count=1)
            return tr
        tbl = re.sub(r'<w:tr[ >].*?</w:tr>', add_cant_split, tbl, flags=re.S)
        return tbl

    xml = re.sub(r'<w:tbl[ >].*?</w:tbl>', transform_table, xml, flags=re.S)

    # 4. Keep figures with their captions, and avoid splitting either:
    #    - image paragraph (contains <w:drawing>): add keepNext + keepLines
    #      so it stays on the same page as the caption that follows.
    #    - FigureCaption paragraph: add keepLines so the caption text wraps
    #      together.
    def add_to_ppr(para, props):
        """Inject <w:.../> props into the para's <w:pPr>, creating pPr if absent."""
        if '<w:pPr>' in para:
            if props.strip() and props.strip() not in para:
                para = para.replace('<w:pPr>', '<w:pPr>' + props, 1)
        else:
            # insert a pPr right after <w:p ...>
            para = re.sub(r'(<w:p\b[^>]*>)', r'\1<w:pPr>' + props + '</w:pPr>', para, count=1)
        return para

    def fix_figure_para(pm):
        para = pm.group(0)
        is_image = '<w:drawing>' in para or '<w:drawing ' in para
        is_caption = '<w:pStyle w:val="FigureCaption"' in para
        if is_image:
            para = add_to_ppr(para, '<w:keepNext/><w:keepLines/>')
        elif is_caption:
            para = add_to_ppr(para, '<w:keepLines/>')
        return para

    xml = re.sub(r'<w:p[ >].*?</w:p>', fix_figure_para, xml, flags=re.S)

    # 5. Insert blank lines for visual spacing.
    #    (a) before a heading if the previous paragraph is body text
    #        (a paragraph with text, not a heading or caption);
    #    (b) after a figure caption (FigureCaption) paragraph;
    #    (c) after a table.
    #    Blank = a self-closing <w:p/> (Word renders as one empty line).
    BLANK = '<w:p/>'
    HEADING_RE = re.compile(r'<w:pStyle w:val="[1-4]"')
    CAPTION_RE = re.compile(r'<w:pStyle w:val="FigureCaption"')
    TEXT_RE = re.compile(r'<w:t[^>]*>[^<]+</w:t>')

    # Walk top-level paragraphs/tables in document order; decide where to
    # insert a blank. Rebuild the xml with the blanks inserted.
    block_pat = re.compile(r'<w:tbl[ >].*?</w:tbl>|<w:p[ >].*?</w:p>|<w:p/>', re.S)
    out = []
    pos = 0
    prev_para = None  # last paragraph block seen (xml string), for rule (a)
    for m in block_pat.finditer(xml):
        out.append(xml[pos:m.start()])
        block = m.group(0)
        is_table = block.startswith('<w:tbl')
        is_para = block.startswith('<w:p') and not block.startswith('<w:p/>')
        is_blank = block == '<w:p/>'
        # rule (a): heading preceded by body-text paragraph -> insert blank before
        if is_para and HEADING_RE.search(block) and prev_para is not None:
            if (TEXT_RE.search(prev_para)
                    and not HEADING_RE.search(prev_para)
                    and not CAPTION_RE.search(prev_para)):
                out.append(BLANK)
        out.append(block)
        # rule (b): after a figure caption paragraph -> blank
        if is_para and CAPTION_RE.search(block):
            out.append(BLANK)
        # rule (c): after a table -> blank
        if is_table:
            out.append(BLANK)
        # track prev_para for rule (a) (skip blanks/tables)
        if is_para:
            prev_para = block
        elif is_blank:
            prev_para = None  # a blank breaks the "body text immediately before" chain
        pos = m.end()
    out.append(xml[pos:])
    xml = ''.join(out)
    return xml

def main(inp, outp, cfg_path=None):
    inp, outp = Path(inp), Path(outp)
    cfg = load_config(cfg_path)
    tmp = outp.with_suffix('.tmp.docx')
    with zipfile.ZipFile(inp, 'r') as zin:
        names = zin.namelist()
        data = {n: zin.read(n) for n in names}
    # document.xml: tables + caption remap
    doc = data['word/document.xml'].decode('utf-8')
    data['word/document.xml'] = process_document_xml(doc).encode('utf-8')
    # styles.xml: font overrides from config
    if 'word/styles.xml' in data and (cfg_path and Path(cfg_path).is_file()):
        styles = data['word/styles.xml'].decode('utf-8')
        data['word/styles.xml'] = process_styles_xml(styles, cfg).encode('utf-8')
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for n in names:
            zout.writestr(n, data[n])
    shutil.move(str(tmp), str(outp))
    print(f'postprocessed -> {outp} ({outp.stat().st_size} bytes)')

if __name__ == '__main__':
    cfg = sys.argv[3] if len(sys.argv) > 3 else 'style.config'
    main(sys.argv[1], sys.argv[2], cfg)
