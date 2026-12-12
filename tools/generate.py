# generate.py - makes every input file of the samples (Data/): Word, Excel and PowerPoint documents, the letterheads and
# stamps (DOCX and PDF), the mail merge templates and their data sources, and the pictures they use.
#
#   pip install pillow openpyxl python-pptx
#   python tools/generate.py
#
# All the documents are written from scratch by this script (Word documents as raw Open XML through docxgen.py, so every
# field code, content control and run split is exactly as listed here); they contain no third-party content.
import io
import json
import os
import sys
import uuid

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docxgen import *  # noqa: E402,F401,F403
import docxgen  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCS = os.path.join(ROOT, 'Data', 'documents')
MM = os.path.join(ROOT, 'Data', 'mail-merge')
IMG = os.path.join(ROOT, 'Data', 'images')
for d in (DOCS, MM, IMG):
    os.makedirs(d, exist_ok=True)

B = '<w:b/>'
I = '<w:i/>'
BLUE = '<w:color w:val="1F4E79"/>'
BIG = '<w:b/><w:sz w:val="32"/><w:szCs w:val="32"/><w:color w:val="1F4E79"/>'
SMALL = '<w:sz w:val="16"/><w:szCs w:val="16"/><w:color w:val="595959"/>'
PH = '<w:rStyle w:val="PlaceholderText"/>'
COMPANY = 'Alder & Finch Ltd'
ADDRESS = '14 Harbour Street, Riverton RT1 4AF  \u00b7  +44 20 7946 0000  \u00b7  hello@alderfinch.example'


def D(name):
    return os.path.join(DOCS, name)


def M(name):
    return os.path.join(MM, name)


def jdump(path, data):
    with open(path, 'w', encoding='utf-8', newline='\n') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
        f.write('\n')


def text_file(path, text):
    with open(path, 'w', encoding='utf-8', newline='\n') as f:
        f.write(text)


def H(text):
    return p(r(text, BIG))


# ============================================================ pictures ============================================================
from PIL import Image, ImageDraw, ImageFont  # noqa: E402


def font(size, bold=False):
    for name in (('arialbd.ttf', 'Arial Bold.ttf', 'DejaVuSans-Bold.ttf') if bold else ('arial.ttf', 'Arial.ttf', 'DejaVuSans.ttf')):
        for folder in ('C:/Windows/Fonts', '/Library/Fonts', '/usr/share/fonts/truetype/dejavu', ''):
            try:
                return ImageFont.truetype(os.path.join(folder, name) if folder else name, size)
            except OSError:
                pass
    return ImageFont.load_default()


def png(img):
    b = io.BytesIO()
    img.save(b, 'PNG', optimize=True)
    return b.getvalue()


def logo_png():
    im = Image.new('RGB', (600, 160), (255, 255, 255))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle([4, 4, 152, 156], 26, fill=(31, 78, 121))
    d.text((24, 36), 'AF', font=font(80, True), fill=(255, 255, 255))
    d.text((176, 30), 'ALDER & FINCH', font=font(42, True), fill=(31, 78, 121))
    d.text((178, 92), 'supplies and logistics', font=font(30), fill=(90, 90, 90))
    return png(im)


def photo_png():
    im = Image.new('RGB', (300, 360), (214, 228, 240))
    d = ImageDraw.Draw(im)
    d.ellipse([95, 60, 205, 170], fill=(120, 140, 160))
    d.pieslice([40, 180, 260, 420], 180, 360, fill=(120, 140, 160))
    return png(im)


def signature_png():
    im = Image.new('RGBA', (400, 140), (255, 255, 255, 0))
    d = ImageDraw.Draw(im)
    pts = [(20, 100), (50, 40), (70, 110), (95, 50), (120, 105), (150, 60), (170, 95), (200, 70), (240, 90), (280, 60), (330, 80), (380, 50)]
    d.line(pts, fill=(20, 40, 140), width=5, joint='curve')
    d.line([(60, 120), (360, 115)], fill=(20, 40, 140), width=3)
    return png(im)


def placeholder_png():
    # the grey picture an empty picture content control shows in Word (our own drawing)
    im = Image.new('RGB', (200, 200), (242, 242, 242))
    d = ImageDraw.Draw(im)
    d.rectangle([0, 0, 199, 199], outline=(166, 166, 166), width=2)
    d.polygon([(50, 140), (90, 85), (120, 120), (135, 105), (155, 140)], fill=(190, 190, 190))
    d.ellipse([125, 60, 145, 80], fill=(190, 190, 190))
    return png(im)


def chart_png():
    im = Image.new('RGB', (900, 420), (255, 255, 255))
    d = ImageDraw.Draw(im)
    vals = [('Q1', 182), ('Q2', 236), ('Q3', 214), ('Q4', 291)]
    d.line([(80, 370), (860, 370)], fill=(120, 120, 120), width=2)
    for i, (q, v) in enumerate(vals):
        x = 140 + i * 190
        d.rectangle([x, 370 - v, x + 110, 370], fill=(46, 116, 181))
        d.text((x + 34, 380), q, font=font(26), fill=(60, 60, 60))
        d.text((x + 22, 370 - v - 34), '%d k' % v, font=font(24, True), fill=(31, 78, 121))
    d.text((80, 16), 'Orders shipped per quarter', font=font(30, True), fill=(31, 78, 121))
    return png(im)


LOGO, PHOTO, SIGNATURE, PLACEHOLDER, CHART = logo_png(), photo_png(), signature_png(), placeholder_png(), chart_png()
for name, data in (('logo.png', LOGO), ('photo.png', PHOTO), ('signature.png', SIGNATURE), ('chart.png', CHART)):
    with open(os.path.join(IMG, name), 'wb') as f:
        f.write(data)

# ============================================================ documents ============================================================
LOREM = [
    'Order volumes grew in every region this quarter. The new warehouse in Riverton took over the northern routes in the '
    'second month, which shortened the average delivery time from 3.4 to 2.6 days and freed two trucks for the coastal towns.',
    'Returns stayed below one percent of the orders. Most of them were damaged in transit on the longest routes; the packing '
    'instructions for fragile goods were updated in week 7 and the number of claims has fallen since.',
    'The customer survey ran for four weeks and collected 1,240 answers. Customers value the tracking messages and the '
    'single invoice per month; they ask for delivery windows shorter than half a day and for a portal to download documents.',
    'Energy costs rose by six percent. The solar panels on the Riverton roof cover a fifth of the warehouse consumption on '
    'a sunny day, and the cooling of the cold store was moved to night hours where the tariff is lower.',
]
FOOTER = p(r('Alder & Finch Ltd \u00b7 Quarterly report \u00b7 Page ', SMALL), fld(' PAGE ', '1', SMALL), r(' of ', SMALL),
           fld(' NUMPAGES ', '4', SMALL), ppr='<w:jc w:val="right"/>')
HEADER = p(r('QUARTERLY OPERATIONS REPORT', SMALL), ppr='<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="4" w:color="A6A6A6"/></w:pBdr>')


def bullets(*items):
    return ''.join(styled('ListBullet', r(x)) for x in items)


def numbered(*items):
    return ''.join(styled('ListNumber', r(x)) for x in items)


orders = [['Week', 'Region', 'Orders', 'Returns', 'On time']]
regions = ['North', 'Coast', 'Midlands', 'West']
for w_ in range(1, 14):
    for k, reg in enumerate(regions):
        orders.append([str(w_), reg, '{:,}'.format(400 + (w_ * 37 + k * 91) % 260), str((w_ + k * 3) % 7), '%d %%' % (93 + (w_ + k) % 6)])

report_body = (
    styled('Title', r('Quarterly Operations Report'))
    + p(r('Alder & Finch Ltd \u00b7 Fourth quarter 2026', I + BLUE))
    + p(inline_picture('rIdLogo', 2286000, 609600, 1, 'logo.png', 'Alder & Finch logo'))
    + styled('Heading1', bookmark('Summary', 1, r('Summary')))
    + p(r(LOREM[0]))
    + p(r('Highlights of the quarter:'))
    + bullets('Average delivery time 2.6 days (was 3.4).', 'Returns 0.8 % of the orders.', 'Customer satisfaction 4.6 of 5.')
    + p(r('The figures below come from the order system; the full table is in the appendix. More about the services on '),
        hyperlink('rIdLink', 'our web site'), r('.'),
        '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>')
    + styled('Heading1', bookmark('Figures', 2, r('Figures')))
    + p(inline_picture('rIdChart', 5486400, 2560320, 2, 'chart.png', 'Bar chart: orders shipped per quarter'))
    + styled('Heading2', r('Deliveries'))
    + p(r(LOREM[1]))
    + styled('Heading2', r('Customers'))
    + p(r(LOREM[2]))
    + numbered('Shorter delivery windows.', 'A document portal.', 'One invoice per month for all branches.')
    + styled('Heading1', r('Costs'))
    + p(r(LOREM[3]))
    + table([['Cost item', 'Q3', 'Q4', 'Change'], ['Fuel', '41,200', '39,800', '-3.4 %'], ['Energy', '12,900', '13,700', '+6.2 %'],
             ['Staff', '188,000', '191,500', '+1.9 %'], ['Total', '242,100', '245,000', '+1.2 %']],
            widths=[3600, 1800, 1800, 1800], shade_first=True)
    + page_break()
    + styled('Heading1', bookmark('Appendix', 3, r('Appendix: orders per week')))
    + p(r('The header row repeats on every page.'))
    + table(orders, widths=[1200, 2400, 1800, 1800, 1800], header=True, shade_first=True)
    + p(r('End of report.', I)))
FOOTNOTE = p(r('Web site of the company; the link is kept in the PDF.', SMALL))
REPORT_KW = dict(headers=[HEADER], footers=[FOOTER], footnotes=[FOOTNOTE],
                 images={'rIdLogo': ('logo.png', LOGO), 'rIdChart': ('chart.png', CHART)},
                 rels_extra=['<Relationship Id="rIdLink" Type="%s" Target="https://twinpage.io/" TargetMode="External"/>' % HLREL],
                 core=[('title', 'Quarterly Operations Report'), ('subject', 'Operations, fourth quarter 2026'),
                       ('creator', 'Alder & Finch Ltd'), ('keywords', 'report, logistics, sample')])
write(D('report.docx'), report_body, **REPORT_KW)
# the same document as a Word template (.dotx) and as a single-file "Word XML Document" (Flat OPC)
write(D('report-template.dotx'), report_body, main_ct=CT_TEMPLATE, **REPORT_KW)
write_flat_opc(D('report-flat.xml'), parts(report_body, **REPORT_KW))

# a business letter with room at the top of every page for a letterhead (used with the letterhead layers)
LETTER_PARAS = [
    'Thank you for your order of 2 December. This letter confirms the delivery plan we agreed on the phone and the prices for '
    'the coming year.',
    'The goods will be shipped in three parts. The first part leaves our Riverton warehouse on 15 January, the second on '
    '29 January and the last one on 12 February. Each delivery is announced one day in advance with a two-hour window.',
    'The prices in the attached schedule are fixed until 31 December 2027. Fuel surcharges are not added for deliveries '
    'inside the regions listed in the schedule; for other places we will quote each delivery separately.',
    'Payment is due within 30 days of each delivery. Invoices are sent by e-mail as PDF/A files with the invoice data '
    'embedded, so your accounting system can read them without typing.',
    'If any part of the plan does not suit you, call your account manager or reply to this letter; we will be glad to '
    'adjust the dates.',
]
letter_body = (p(r('Riverton, 11 December 2026'), ppr='<w:jc w:val="right"/>')
               + p(r('Brightwater Hotels plc', B)) + p(r('Attn. Ms Laura Kent, Purchasing')) + p(r('2 Lake Road, Elmford EF3 9QA'))
               + p(r('Delivery plan and prices for 2027', B + BLUE), ppr='<w:spacing w:before="360"/>')
               + p(r('Dear Ms Kent,'))
               + ''.join(p(r(x)) for x in LETTER_PARAS * 2)
               + p(r('Yours sincerely,')) + p(inline_picture('rIdSig', 1371600, 480060, 3, 'signature.png', 'Signature'))
               + p(r('Daniel Finch, Managing Director')))
write(D('letter.docx'), letter_body, images={'rIdSig': ('signature.png', SIGNATURE)}, top_margin=2835,
      core=[('title', 'Delivery plan 2027'), ('creator', 'Alder & Finch Ltd')])

# a letterhead as a Word document: only a header and a footer; its first page is laid under the pages of another document
LH_HEADER = (p(inline_picture('rIdLogo', 2286000, 609600, 4, 'logo.png', 'Alder & Finch logo'), ppr='<w:spacing w:after="0"/>')
             + p(r('Supplies and logistics since 1998', SMALL), ppr='<w:pBdr><w:bottom w:val="single" w:sz="18" w:space="6" w:color="1F4E79"/></w:pBdr>'))
LH_FOOTER = p(r(COMPANY + '  \u00b7  ' + ADDRESS, SMALL), ppr='<w:pBdr><w:top w:val="single" w:sz="6" w:space="6" w:color="1F4E79"/></w:pBdr><w:jc w:val="center"/>')
write(D('letterhead.docx'), p(), headers=[LH_HEADER], footers=[LH_FOOTER], images={'rIdLogo': ('logo.png', LOGO)},
      core=[('title', 'Alder & Finch letterhead')])

# a "COPY" stamp as a Word document: a one-cell table with a red double border at the top right of the page
STAMP_CELL = p(r('COPY', '<w:b/><w:color w:val="C00000"/><w:spacing w:val="40"/><w:sz w:val="56"/><w:szCs w:val="56"/>'),
               ppr='<w:jc w:val="center"/><w:spacing w:before="60" w:after="60"/>')
write(D('stamp-copy.docx'),
      '<w:tbl><w:tblPr><w:tblW w:w="2600" w:type="dxa"/><w:jc w:val="right"/><w:tblBorders>'
      + ''.join('<w:%s w:val="double" w:sz="12" w:space="0" w:color="C00000"/>' % x for x in ('top', 'left', 'bottom', 'right'))
      + '</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2600"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2600" w:type="dxa"/></w:tcPr>'
      + STAMP_CELL + '</w:tc></w:tr></w:tbl>' + p(), top_margin=567)

# a document that names a font that does not exist, for the font substitution sample
write(D('missing-font.docx'),
      p(r('This paragraph asks for "Nonexistent Sans", a font no system has.', '<w:rFonts w:ascii="Nonexistent Sans" w:hAnsi="Nonexistent Sans"/>'))
      + p(r('This one uses Calibri, the default font of the document.')))

# Word 2003 XML ("Word XML Document" of Word 2003): a short memo
W2003 = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<?mso-application progid="Word.Document"?>\n'
         '<w:wordDocument xmlns:w="http://schemas.microsoft.com/office/word/2003/wordml" xml:space="preserve">'
         '<w:fonts><w:defaultFonts w:ascii="Calibri" w:h-ansi="Calibri"/></w:fonts>'
         '<w:body>'
         '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="36"/><w:color w:val="1F4E79"/></w:rPr><w:t>Memo</w:t></w:r></w:p>'
         '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>To: </w:t></w:r><w:r><w:t>all warehouse staff</w:t></w:r></w:p>'
         '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Subject: </w:t></w:r><w:r><w:t>new packing instructions for fragile goods</w:t></w:r></w:p>'
         '<w:p><w:r><w:t>From Monday every parcel marked FRAGILE is packed with two layers of padding and a corner guard on each edge. '
         'The packing station shows the instructions on screen; the printed copy hangs next to station 4.</w:t></w:r></w:p>'
         '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/>'
         '<w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders></w:tblPr>'
         '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="5000"/></w:tblGrid>'
         '<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Weight</w:t></w:r></w:p></w:tc>'
         '<w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Padding</w:t></w:r></w:p></w:tc></w:tr>'
         '<w:tr><w:tc><w:p><w:r><w:t>up to 5 kg</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>two layers of bubble wrap</w:t></w:r></w:p></w:tc></w:tr>'
         '<w:tr><w:tc><w:p><w:r><w:t>over 5 kg</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>foam inserts and a wooden base</w:t></w:r></w:p></w:tc></w:tr>'
         '</w:tbl>'
         '<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>Operations team</w:t></w:r></w:p>'
         '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1418" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr>'
         '</w:body></w:wordDocument>\n')
text_file(D('memo-word2003.xml'), W2003)

# Rich Text Format
RTF = (r'{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\fswiss\fcharset0 Calibri;}{\f1\fswiss\fcharset0 Calibri Light;}}'
       r'{\colortbl;\red31\green78\blue121;\red192\green0\blue0;}'
       r'\paperw11906\paperh16838\margl1418\margr1134\margt1134\margb1134'
       r'\pard\sa240\f1\fs44\cf1 Price list 2027\par'
       r'\pard\sa160\f0\fs22\cf0 Prices in pounds, without VAT, valid from 1 January to 31 December 2027. Items marked '
       r'{\b\cf2 new} were added this year.\par'
       r'\trowd\trgaph108\trleft0\clbrdrt\brdrs\clbrdrl\brdrs\clbrdrb\brdrs\clbrdrr\brdrs\cellx4000\clbrdrt\brdrs\clbrdrl\brdrs\clbrdrb\brdrs\clbrdrr\brdrs\cellx6000'
       r'\clbrdrt\brdrs\clbrdrl\brdrs\clbrdrb\brdrs\clbrdrr\brdrs\cellx8000'
       r'\pard\intbl{\b Item}\cell{\b Unit}\cell{\b Price}\cell\row'
       r'\trowd\trgaph108\trleft0\clbrdrt\brdrs\clbrdrl\brdrs\clbrdrb\brdrs\clbrdrr\brdrs\cellx4000\clbrdrt\brdrs\clbrdrl\brdrs\clbrdrb\brdrs\clbrdrr\brdrs\cellx6000'
       r'\clbrdrt\brdrs\clbrdrl\brdrs\clbrdrb\brdrs\clbrdrr\brdrs\cellx8000'
       r'\pard\intbl Pallet delivery\cell pallet\cell 48.00\cell\row'
       r'\trowd\trgaph108\trleft0\clbrdrt\brdrs\clbrdrl\brdrs\clbrdrb\brdrs\clbrdrr\brdrs\cellx4000\clbrdrt\brdrs\clbrdrl\brdrs\clbrdrb\brdrs\clbrdrr\brdrs\cellx6000'
       r'\clbrdrt\brdrs\clbrdrl\brdrs\clbrdrb\brdrs\clbrdrr\brdrs\cellx8000'
       r'\pard\intbl Parcel up to 30 kg\cell parcel\cell 9.50\cell\row'
       r'\trowd\trgaph108\trleft0\clbrdrt\brdrs\clbrdrl\brdrs\clbrdrb\brdrs\clbrdrr\brdrs\cellx4000\clbrdrt\brdrs\clbrdrl\brdrs\clbrdrb\brdrs\clbrdrr\brdrs\cellx6000'
       r'\clbrdrt\brdrs\clbrdrl\brdrs\clbrdrb\brdrs\clbrdrr\brdrs\cellx8000'
       r'\pard\intbl Cold-chain parcel {\b\cf2 new}\cell parcel\cell 14.90\cell\row'
       r'\pard\sb240\i Alder & Finch Ltd\par}' + '\n')
text_file(D('price-list.rtf'), RTF)

# ------------------------------------------------------------ PDF letterheads and stamp ------------------------------------------------------------


def write_pdf(path, pages, width=595.28, height=841.89):
    """A minimal PDF: each page is a content stream using /F1 Helvetica, /F2 Helvetica-Bold and /GS1 (30 % opacity)."""
    objs = []

    def add(s):
        objs.append(s)
        return len(objs)

    f1 = add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>')
    f2 = add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>')
    gs = add('<< /Type /ExtGState /ca 0.3 /CA 0.3 >>')
    pages_id = len(objs) + 1 + 2 * len(pages)
    kids = []
    for content in pages:
        data = content.encode('latin-1')
        c = add('<< /Length %d >>\nstream\n' % len(data) + content + '\nendstream')
        kids.append(add('<< /Type /Page /Parent %d 0 R /MediaBox [0 0 %.2f %.2f] /Contents %d 0 R '
                        '/Resources << /Font << /F1 %d 0 R /F2 %d 0 R >> /ExtGState << /GS1 %d 0 R >> >> >>'
                        % (pages_id, width, height, c, f1, f2, gs)))
    add('<< /Type /Pages /Kids [%s] /Count %d >>' % (' '.join('%d 0 R' % k for k in kids), len(kids)))
    info = add('<< /Title (%s) /Producer (Twinpage samples generator) /CreationDate (D:20260101000000Z) >>' % os.path.basename(path))
    catalog = add('<< /Type /Catalog /Pages %d 0 R >>' % pages_id)
    out = b'%PDF-1.4\n%\xe2\xe3\xcf\xd3\n'
    offsets = []
    for i, o in enumerate(objs, 1):
        offsets.append(len(out))
        out += ('%d 0 obj\n%s\nendobj\n' % (i, o)).encode('latin-1')
    xref = len(out)
    out += ('xref\n0 %d\n0000000000 65535 f \n' % (len(objs) + 1)).encode('ascii')
    out += ''.join('%010d 00000 n \n' % o for o in offsets).encode('ascii')
    out += ('trailer\n<< /Size %d /Root %d 0 R /Info %d 0 R >>\nstartxref\n%d\n%%%%EOF\n' % (len(objs) + 1, catalog, info, xref)).encode('ascii')
    with open(path, 'wb') as f:
        f.write(out)


def pdf_text(x, y, size, text, bold=False, rgb=(0, 0, 0)):
    t_ = text.replace('\\', '\\\\').replace('(', '\\(').replace(')', '\\)')
    return 'BT /%s %g Tf %.3f %.3f %.3f rg %g %g Td (%s) Tj ET\n' % ('F2' if bold else 'F1', size, rgb[0], rgb[1], rgb[2], x, y, t_)


NAVY = (31 / 255, 78 / 255, 121 / 255)
GREY = (0.35, 0.35, 0.35)
ADDRESS_PDF = '14 Harbour Street, Riverton RT1 4AF  -  +44 20 7946 0000  -  hello@alderfinch.example'


def letterhead_first():
    s = '%.3f %.3f %.3f rg 0 771.89 595.28 70 re f\n' % NAVY            # the band at the top
    s += '1 1 1 rg 56 786 44 44 re f\n'                                  # the logo square
    s += pdf_text(62, 797, 22, 'AF', True, NAVY)
    s += pdf_text(112, 806, 20, 'ALDER & FINCH', True, (1, 1, 1))
    s += pdf_text(113, 789, 10, 'supplies and logistics since 1998', False, (0.85, 0.9, 0.95))
    s += pdf_text(410, 806, 8.5, 'Riverton warehouse', True, (1, 1, 1))
    s += pdf_text(410, 794, 8.5, 'Mon-Fri 7:00-19:00', False, (0.85, 0.9, 0.95))
    s += '%.3f %.3f %.3f rg 0 0 8 771.89 re f\n' % NAVY                  # an accent along the left edge
    s += '%.3f %.3f %.3f RG 0.8 w 56 52 m 539 52 l S\n' % NAVY            # the footer rule
    s += pdf_text(56, 38, 7.5, 'Alder & Finch Ltd  -  ' + ADDRESS_PDF, False, GREY)
    s += pdf_text(56, 27, 7.5, 'Registered in England No. 01234567  -  VAT GB 123 4567 89', False, GREY)
    return s


def letterhead_next():
    s = '%.3f %.3f %.3f rg 0 821.89 595.28 20 re f\n' % NAVY            # a thin band on continuation pages
    s += pdf_text(56, 827, 9, 'ALDER & FINCH', True, (1, 1, 1))
    s += '%.3f %.3f %.3f RG 0.8 w 56 52 m 539 52 l S\n' % NAVY
    s += pdf_text(56, 38, 7.5, 'Alder & Finch Ltd  -  ' + ADDRESS_PDF, False, GREY)
    return s


write_pdf(D('letterhead.pdf'), [letterhead_first()])
write_pdf(D('letterhead-continuation.pdf'), [letterhead_next()])
# a two-page letterhead: page 1 for the first page of a letter, page 2 for the others
write_pdf(D('letterhead-2pages.pdf'), [letterhead_first(), letterhead_next()])
# a diagonal DRAFT watermark, 30 % opaque
write_pdf(D('stamp-draft.pdf'), ['q /GS1 gs 0.75 0.1 0.1 rg BT /F2 120 Tf 0.7071 0.7071 -0.7071 0.7071 150 250 Tm (DRAFT) Tj ET Q\n'])

# ------------------------------------------------------------ Excel ------------------------------------------------------------
import openpyxl  # noqa: E402
from openpyxl.chart import BarChart, Reference  # noqa: E402
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side  # noqa: E402
from openpyxl.worksheet.properties import PageSetupProperties  # noqa: E402

wb = openpyxl.Workbook()
wb.properties.creator = 'Alder & Finch Ltd'
wb.properties.title = 'Budget 2027'
# colours as ARGB with an opaque alpha (FF...), as Excel writes them
thin = Side(style='thin', color='FFA6A6A6')
box = Border(left=thin, right=thin, top=thin, bottom=thin)
head_fill = PatternFill('solid', fgColor='FF1F4E79')
ws = wb.active
ws.title = 'Summary'
ws['A1'] = 'Budget 2027'
ws['A1'].font = Font(size=18, bold=True, color='FF1F4E79')
ws['A2'] = 'All amounts in GBP thousands. The print area of this sheet is A1:F26; the notes below it are not printed.'
ws['A2'].font = Font(italic=True, color='FF595959')
rows = [('Region', 'Q1', 'Q2', 'Q3', 'Q4', 'Year'),
        ('North', 182, 201, 195, 240), ('Coast', 133, 150, 171, 166), ('Midlands', 210, 222, 214, 251), ('West', 98, 104, 120, 131)]
for i, row in enumerate(rows):
    for j, v in enumerate(row):
        c = ws.cell(row=4 + i, column=1 + j, value=v)
        c.border = box
        if i == 0:
            c.font = Font(bold=True, color='FFFFFFFF')
            c.fill = head_fill
    if i:
        c = ws.cell(row=4 + i, column=6, value=sum(row[1:]))  # a value, not a formula: the file is not calculated by a spreadsheet program
        c.border = box
        c.font = Font(bold=True)
        for j in range(2, 7):
            ws.cell(row=4 + i, column=j).number_format = '#,##0'
ws.cell(row=9, column=1, value='Total').font = Font(bold=True)
for j in range(2, 7):
    c = ws.cell(row=9, column=j, value=sum(ws.cell(row=k, column=j).value for k in range(5, 9)))
    c.font = Font(bold=True)
    c.number_format = '#,##0'
    c.border = box
ws.cell(row=9, column=1).border = box
ws.column_dimensions['A'].width = 16
for col in 'BCDEF':
    ws.column_dimensions[col].width = 11
chart = BarChart()
chart.title = 'Budget per quarter'
chart.y_axis.title = 'GBP thousands'
chart.add_data(Reference(ws, min_col=2, max_col=5, min_row=4, max_row=8), from_rows=False, titles_from_data=True)
chart.set_categories(Reference(ws, min_col=1, min_row=5, max_row=8))
chart.height, chart.width = 7, 15
ws.add_chart(chart, 'A11')
ws['A30'] = 'Working notes (outside the print area): check the Coast figures with the regional manager.'
ws.print_area = 'A1:F26'
ws.page_setup.orientation = 'portrait'
ws.oddFooter.center.text = 'Page &P of &N'

wo = wb.create_sheet('Orders')
wo.append(['Order', 'Date', 'Customer', 'Region', 'Items', 'Amount', 'Status'])
for c in wo[1]:
    c.font = Font(bold=True, color='FFFFFFFF')
    c.fill = head_fill
customers = ['Brightwater Hotels', 'Elmford Schools', 'Kestrel Clinics', 'Lakeside Foods', 'Northgate Offices', 'Riverton Council']
for k in range(1, 181):
    wo.append(['A-%05d' % (27000 + k), '2027-%02d-%02d' % (1 + k % 12, 1 + k % 28), customers[k % len(customers)], regions[k % 4],
               1 + (k * 7) % 40, round(80 + (k * 53.7) % 2400, 2), ('shipped', 'open', 'invoiced')[k % 3]])
    wo.cell(row=k + 1, column=6).number_format = '#,##0.00'
for col, wd in zip('ABCDEFG', (10, 12, 22, 12, 8, 12, 10)):
    wo.column_dimensions[col].width = wd
wo.print_title_rows = '1:1'               # the header row repeats on every printed page
wo.page_setup.orientation = 'landscape'
wo.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
wo.page_setup.fitToWidth = 1               # one page wide, as many pages high as needed
wo.page_setup.fitToHeight = 0
wo.oddHeader.left.text = 'Orders 2027'
wo.oddFooter.right.text = 'Page &P of &N'

wh = wb.create_sheet('Lookup')
wh.append(['Code', 'Meaning'])
wh.append(['S', 'shipped'])
wh.sheet_state = 'hidden'                  # hidden sheets are not printed
wb.save(D('budget.xlsx'))


def add_chart_caches(path, sheet):
    """openpyxl writes chart series as cell references only; Excel stores the last values next to them (numCache / strCache)
    and readers draw the chart from those. Put the cached values in, as Excel would."""
    import re
    import zipfile as zf

    def cells(ref):
        m = re.match(r"'?[^'!]+'?!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?", ref)
        c1, r1, c2, r2 = m.group(1), int(m.group(2)), m.group(3) or m.group(1), int(m.group(4) or m.group(2))
        cols = [chr(x) for x in range(ord(c1), ord(c2) + 1)]
        return [sheet['%s%d' % (c, r_)].value for r_ in range(r1, r2 + 1) for c in cols]

    def num(m):
        vals = cells(m.group(1))
        pts = ''.join('<pt idx="%d"><v>%s</v></pt>' % (i, v) for i, v in enumerate(vals))
        return '<numRef><f>%s</f><numCache><formatCode>General</formatCode><ptCount val="%d"/>%s</numCache></numRef>' % (m.group(1), len(vals), pts)

    def txt(m):
        vals = cells(m.group(1))
        pts = ''.join('<pt idx="%d"><v>%s</v></pt>' % (i, esc(str(v))) for i, v in enumerate(vals))
        return '<strRef><f>%s</f><strCache><ptCount val="%d"/>%s</strCache></strRef>' % (m.group(1), len(vals), pts)

    with zf.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    with zf.ZipFile(path, 'w', zf.ZIP_DEFLATED) as z:
        for info, data in items:
            if info.filename.startswith('xl/charts/chart'):
                x = data.decode('utf-8')
                # openpyxl writes the chart namespace as the default one (no c: prefix)
                x = re.sub(r'<cat><numRef><f>([^<]+)</f></numRef></cat>', lambda m: '<cat>' + txt(m) + '</cat>', x)
                x = re.sub(r'<numRef><f>([^<]+)</f></numRef>', num, x)
                x = re.sub(r'<strRef><f>([^<]+)</f></strRef>', txt, x)
                data = x.encode('utf-8')
            z.writestr(info, data)


add_chart_caches(D('budget.xlsx'), ws)

# ------------------------------------------------------------ PowerPoint ------------------------------------------------------------
from pptx import Presentation  # noqa: E402
from pptx.chart.data import CategoryChartData  # noqa: E402
from pptx.dml.color import RGBColor  # noqa: E402
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION  # noqa: E402
from pptx.util import Inches, Pt  # noqa: E402

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
prs.core_properties.author = 'Alder & Finch Ltd'
prs.core_properties.title = 'Quarterly review'
prs.core_properties.last_modified_by = 'Alder & Finch Ltd'


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


s = prs.slides.add_slide(prs.slide_layouts[0])
s.shapes.title.text = 'Quarterly review'
s.placeholders[1].text = 'Alder & Finch Ltd \u00b7 fourth quarter 2026'
notes(s, 'Welcome everyone; the review takes 20 minutes.')

s = prs.slides.add_slide(prs.slide_layouts[1])
s.shapes.title.text = 'Highlights'
tf = s.placeholders[1].text_frame
tf.text = 'Delivery time down from 3.4 to 2.6 days'
for line in ('Returns below one percent', 'New warehouse in Riverton took over the northern routes', 'Customer satisfaction 4.6 of 5'):
    tf.add_paragraph().text = line
notes(s, 'Mention the new routes first.')

s = prs.slides.add_slide(prs.slide_layouts[5])
s.shapes.title.text = 'Orders per region'
cd = CategoryChartData()
cd.categories = ['Q1', 'Q2', 'Q3', 'Q4']
for name, vals in (('North', (182, 201, 195, 240)), ('Coast', (133, 150, 171, 166)), ('Midlands', (210, 222, 214, 251))):
    cd.add_series(name, vals)
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.8), Inches(1.6), Inches(11.7), Inches(5.4), cd).chart
ch.has_legend = True
ch.legend.position = XL_LEGEND_POSITION.BOTTOM
ch.legend.include_in_layout = False
notes(s, 'The Midlands lead every quarter.')

s = prs.slides.add_slide(prs.slide_layouts[5])
s.shapes.title.text = 'Costs'
tbl = s.shapes.add_table(5, 4, Inches(1.5), Inches(1.8), Inches(10), Inches(3)).table
for i, row in enumerate([('Cost item', 'Q3', 'Q4', 'Change'), ('Fuel', '41,200', '39,800', '-3.4 %'), ('Energy', '12,900', '13,700', '+6.2 %'),
                         ('Staff', '188,000', '191,500', '+1.9 %'), ('Total', '242,100', '245,000', '+1.2 %')]):
    for j, v in enumerate(row):
        tbl.cell(i, j).text = v
notes(s, 'Energy is the only item that grew noticeably.')

s = prs.slides.add_slide(prs.slide_layouts[6])
s.shapes.add_picture(io.BytesIO(LOGO), Inches(4.2), Inches(2.2), Inches(4.8))
box_ = s.shapes.add_textbox(Inches(2), Inches(4.6), Inches(9.3), Inches(1))
box_.text_frame.text = 'Thank you'
para = box_.text_frame.paragraphs[0]
para.runs[0].font.size = Pt(40)
para.runs[0].font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
from pptx.enum.text import PP_ALIGN  # noqa: E402
para.alignment = PP_ALIGN.CENTER
prs.save(D('slides.pptx'))

# ============================================================ mail merge ============================================================
_id = [700]


def nid():
    _id[0] += 1
    return _id[0]


def sdtpr(tag=None, alias=None, rpr='', kind='', plc=False, binding=None):
    s = '<w:sdtPr>'
    if rpr:
        s += '<w:rPr>%s</w:rPr>' % rpr
    if alias:
        s += '<w:alias w:val="%s"/>' % esc(alias)
    if tag:
        s += '<w:tag w:val="%s"/>' % esc(tag)
    s += '<w:id w:val="%d"/>' % nid()
    if plc:
        s += '<w:showingPlcHdr/>'
    if binding:
        s += ('<w:dataBinding w:prefixMappings="xmlns:ns0=\'urn:example:contract\'" w:xpath="%s" '
              'w:storeItemID="{11111111-2222-3333-4444-555555555555}"/>' % binding)
    return s + kind + '</w:sdtPr>'


def cc(tag, content, alias=None, rpr='', kind='<w:text/>', plc=False, binding=None):
    """A content control; kind '' is a rich text control."""
    return '<w:sdt>%s<w:sdtContent>%s</w:sdtContent></w:sdt>' % (sdtpr(tag, alias, rpr, kind, plc, binding), content)


def group(content, tag=None):
    t_ = '<w:alias w:val="%s"/><w:tag w:val="%s"/>' % (tag, tag) if tag else ''
    return '<w:sdt><w:sdtPr>%s<w:id w:val="%d"/><w:group/></w:sdtPr><w:sdtContent>%s</w:sdtContent></w:sdt>' % (t_, nid(), content)


def ph(text='Click or tap here to enter text.'):
    return r(text, PH)


DATE = ('<w:date><w:dateFormat w:val="d MMMM yyyy"/><w:lid w:val="en-GB"/><w:storeMappedDataAs w:val="dateTime"/>'
        '<w:calendar w:val="gregorian"/></w:date>')
DROP = ('<w:dropDownList><w:listItem w:displayText="Choose an item." w:value=""/><w:listItem w:displayText="Draft" w:value="draft"/>'
        '<w:listItem w:displayText="Signed" w:value="signed"/><w:listItem w:displayText="Cancelled" w:value="cancelled"/></w:dropDownList>')
COMBO = '<w:comboBox><w:listItem w:displayText="Riverton" w:value="Riverton"/><w:listItem w:displayText="Elmford" w:value="Elmford"/></w:comboBox>'
CHECK = ('<w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/>'
         '<w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>')
GOTHIC = '<w:rFonts w:ascii="MS Gothic" w:eastAsia="MS Gothic" w:hAnsi="MS Gothic" w:hint="eastAsia"/>'
PIC = {'rIdPh': ('placeholder.png', PLACEHOLDER)}


def IF(*parts_, rpr=''):
    """IF field whose code mixes text and nested fields."""
    s = fbegin(rpr) + instr(' IF ', rpr)
    for x in parts_:
        s += x if x.startswith('<') else instr(x, rpr)
    return s + fsep(rpr) + r('x', rpr) + fend(rpr)


# ---------------- text markers (the job offer of the text markers page) ----------------
split_marker = (r('Employee number: ') + r('{{Emp', rsid='00A1B2C3') + '<w:proofErr w:type="spellStart"/>'
                + r('loyee', rsid='00D4E5F6') + '<w:proofErr w:type="spellEnd"/>' + r('No}}', rsid='00A1B2C3'))
write(M('text-markers.docx'),
      H('Job offer')
      + p(r('Dear \u00abFirstName\u00bb \u00abLastName\u00bb,'))
      + p(r('From [StartDate:d MMMM yyyy] your salary will be <<Salary:N2>> GBP per year.'))
      + p(r('Position: '), r('{{Position}}', B), r(', department: ${Department}, office: %City%.'))
      + p(split_marker)
      + p(r('Text [in brackets] stays text; the marker {{Bonus}} has no data and stays as well (and is listed in the warnings).'))
      + p(r('Kind regards,')) + p(r('\u00abManager\u00bb, Human Resources')))
jdump(M('text-markers.json'), {'FirstName': 'Maria', 'LastName': 'Peters', 'StartDate': '2027-02-01', 'Salary': 58500,
                               'Position': 'senior designer', 'Department': 'Marketing', 'City': 'Riverton', 'EmployeeNo': 'E-0412',
                               'Manager': 'Helen Ward'})

# ---------------- MERGEFIELD switches; the data source is a Word document with a table ----------------
write(M('merge-fields.docx'),
      H('Notice')
      + p(mf('Title'), r(' '), mf('LastName', '~* Upper'), r(','))
      + p(r('Full name: '), mf('FullName', '~* Caps'))
      + p(r('Date: '), mf('Date', '~@ "d MMMM yyyy"'), r(' / '), mf('Date', '~@ "dd/MM/yy"'))
      + p(r('Amount: '), mf('Amount', '~# "#,##0.00"'), r(' GBP / '), mf('Count', '~* Roman'), r(' / '), mf('Count', '~* Ordinal'))
      + p(r('Contact: '), mf('Phone', '~b "phone " ~f "; "'), mf('Fax', '~b "fax "'))
      + p(r('Note: '), fbegin() + instr(' MERGEFIELD Note ~* MERGEFORMAT ') + fsep() + r('\u00abNote\u00bb', B + '<w:color w:val="C00000"/>') + fend())
      + p(mf('Fax'))
      + p(r('End of the notice.')))
datasource(M('merge-fields-data.docx'), ['Title', 'LastName', 'FullName', 'Date', 'Amount', 'Count', 'Phone', 'Fax', 'Note'],
           [['Ms', 'Peters', 'maria peters', '2026-04-12', '1250.5', '12', '+44 20 7946 0123', '', 'urgent'],
            ['Mr', 'Grant', 'oliver grant', '2026-05-03', '89', '3', '', '+44 20 7946 0999', '']])

# ---------------- IF, SKIPIF, = formulas, FILLIN, ASK, SET, REF, MERGEREC, MERGESEQ ----------------
SKIP = fbegin() + instr(' SKIPIF ') + mf('Status') + instr(' = "archived" ') + fsep() + fend()
write(M('if-fields.docx'),
      H('Customer letter')
      + p(SKIP, r('Dear '), IF(mf('Title'), ' = "Mr" "Sir" "Madam"'), r(' ('), mf('Name'), r('),'))
      + p(IF(mf('Balance'), ' > 0 "Amount due: ', mf('Balance', '~# "#,##0.00"'), ' GBP." "Nothing is due."'))
      + p(IF(mf('City'), ' = "River*" "Delivery in Riverton is free." "Delivery at the standard rate."'))
      + p(r('Order total: '), fbegin() + instr(' = ') + mf('Qty') + instr(' * ') + mf('Price') + instr(' ~# "#,##0.00" ') + fsep() + r('0') + fend(), r(' GBP'))
      + p(r('Signed by: '), fld(' FILLIN "Who signs the letter?" ~d "Sales department" ', 'Sales department'))
      + p(fld(' SET Discount "5" ', ''), fld(' ASK Courier "Which courier?" ~d "Swift Couriers" ', ''),
          r('Discount: '), fld(' REF Discount ', '5'), r(' %, courier: '), fld(' REF Courier ', 'Swift Couriers'))
      + p(r('Letter '), fld(' MERGESEQ ', '1'), r(' (record '), fld(' MERGEREC ', '1'), r(' of the data source)')))
datasource(M('if-fields-data.docx'), ['Title', 'Name', 'Balance', 'City', 'Qty', 'Price', 'Status'],
           [['Mr', 'John Smith', '1250.5', 'Riverton', '3', '199.9', 'active'],
            ['Ms', 'Olga King', '0', 'Elmford', '1', '50', 'archived'],
            ['Ms', 'Anna Orr', '0', 'Lakeside', '2', '1000', 'active']])

# ---------------- labels: NEXT and MERGEREC ----------------
NEXT = fld(' NEXT ', '')


def label(first):
    return (p(*(([] if first else [NEXT]) + [mf('Name', rpr=B), r(' (record '), fld(' MERGEREC ', '1'), r(')')]))
            + p(mf('Street')) + p(mf('City'), r(' '), mf('Postcode')))


write(M('labels.docx'), table([[label(True), label(False)], [label(False), label(False)]], widths=[4600, 4600]) + p())
datasource(M('labels-data.docx'), ['Name', 'Street', 'City', 'Postcode'],
           [['Anna Orr', '12 Mill Lane', 'Riverton', 'RT1 2AB'], ['Ben Lee', '5 Park Road', 'Elmford', 'EF3 9QA'],
            ['Vera Nash', '1 High Street', 'Lakeside', 'LS4 1AA'], ['Glen Peters', '28 Quay Walk', 'Riverton', 'RT2 7CD'],
            ['Dora Kim', '3 Station Road', 'Elmford', 'EF1 4BB'], ['Evan Zane', '7 Church Street', 'Northgate', 'NG5 2EE']])

# ---------------- repeating regions: TableStart / TableEnd, {{#each}}, repeating section control ----------------
items = [{'Service': 'Layout design', 'Qty': 1, 'Amount': 840}, {'Service': 'Page production', 'Qty': 12, 'Amount': 360},
         {'Service': 'Support, month', 'Qty': 3, 'Amount': 150}]
stage_item = cc(None, p(r('Stage: '), cc('Stage', ph('stage'), plc=True), r(' \u2014 due '), cc('Due', ph('date'), plc=True)),
                kind='<w15:repeatingSectionItem/>')
write(M('regions.docx'),
      H('Invoice')
      + p(r('Invoice No. '), mf('Number'), r(' for {{Client}}'))
      + table([['Service', 'Qty', 'Amount, GBP'],
               [p(mf('TableStart:Items'), mf('Service')), p(mf('Qty')), p(mf('Amount', '~# "#,##0"'), mf('TableEnd:Items'))],
               [p(r('Total', B)), '', p(mf('Total', '~# "#,##0"', rpr=B))]], widths=[4400, 1600, 3000], shade_first=True)
      + p(r('Payments:'))
      + p(r('{{#each Payments}}'))
      + p(r('\u2022 {{Date:dd MMM yyyy}} \u2014 {{Sum:N2}} GBP'))
      + p(r('{{/each}}'))
      + p(r('Contacts: {{#each People}}{{Name}} ({{Role}}); {{/each}}'))
      + table([['Item', 'Qty'], ['{{#each Lines}}{{Item}}', '{{Qty}}{{/each}}']], widths=[4400, 1600], shade_first=True)
      + p(r('Stages (a repeating section content control):'))
      + cc('Stages', stage_item, kind='<w15:repeatingSection/>')
      + p(r('Thank you for your business.')))
jdump(M('regions.json'), {'Number': '2026-041', 'Client': 'Brightwater Hotels plc', 'Total': 1350, 'Items': items,
                          'Payments': [{'Date': '2026-04-15', 'Sum': 500}, {'Date': '2026-05-15', 'Sum': 850}],
                          'People': [{'Name': 'Anna Novak', 'Role': 'account manager'}, {'Name': 'Ilya Kim', 'Role': 'designer'}],
                          'Lines': [{'Item': 'A4 paper', 'Qty': 10}, {'Item': 'Toner', 'Qty': 2}],
                          'Stages': [{'Stage': 'Sketch', 'Due': '20 Apr 2026'}, {'Stage': 'Layout', 'Due': '5 May 2026'},
                                     {'Stage': 'Delivery', 'Due': '20 May 2026'}]})

# ---------------- conditions with markers: {{#if}}, {{else}}, {{#unless}} ----------------
write(M('conditions.docx'),
      H('Order notice')
      + p(r('Dear {{Name}},'))
      + p(r('{{#if VIP}}')) + p(r('As a VIP customer you get a 10 % discount.')) + p(r('{{else}}'))
      + p(r('Ask your account manager about the VIP programme.')) + p(r('{{/if}}'))
      + p(r('Payment: {{#if Paid}}received{{else}}expected{{/if}}. {{#unless Delivered}}The order is on its way.{{/unless}}'))
      + p(IF(mf('Total'), ' >= 500 "Delivery is free." "Delivery costs 15 GBP."'))
      + p(r('Delivery address:', B)) + p(mf('Address1')) + p(mf('Address2')) + p(mf('City')))
jdump(M('conditions.json'), [
    {'Name': 'John Smith', 'VIP': True, 'Paid': True, 'Delivered': False, 'Total': 1250,
     'Address1': '12 Mill Lane', 'Address2': '', 'City': 'Riverton RT1 2AB'},
    {'Name': 'Olga King', 'VIP': False, 'Paid': False, 'Delivered': True, 'Total': 430,
     'Address1': '1 High Street', 'Address2': 'Suite 305', 'City': 'Lakeside LS4 1AA'}])

# ---------------- content controls ----------------
write(M('content-controls.docx'),
      H('Supply contract')
      + p(r('Client: '), cc('ClientName', ph(), rpr=B, plc=True))
      + p(r('Account manager: '), cc(None, r('manager'), alias='Manager'))
      + p(r('Contract date: '), cc('ContractDate', ph('Click or tap to enter a date.'), kind=DATE, plc=True))
      + p(r('Status: '), cc('Status', ph('Choose an item.'), kind=DROP, plc=True))
      + p(r('Office: '), cc('City', r('Riverton'), kind=COMBO))
      + p(cc('Express', r('\u2610', GOTHIC), kind=CHECK), r(' Express delivery'))
      + p(r('Notes (rich text control, a block):'))
      + cc('Notes', p(ph()), kind='', plc=True)
      + p(r('Logo (picture control):')) + cc('Logo', p(inline_picture('rIdPh', 1080000, 1080000, 7, 'placeholder.png')), kind='<w:picture/>')
      + p(r('Not in the data: '), cc('Unknown', ph(), plc=True), r(' \u2014 end.')),
      images=PIC)
jdump(M('content-controls.json'), {'ClientName': 'Brightwater Hotels plc', 'Manager': 'Anna Novak', 'ContractDate': '2026-04-12',
                                   'Status': 'Signed', 'City': 'Elmford', 'Express': True, 'Notes': 'Delivery in two parts.'})

# content controls bound to a custom XML part
xml0 = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<contract xmlns="urn:example:contract"><client>Client</client>'
        '<date>2026-01-01T00:00:00</date><express>false</express><number>C-0</number></contract>')
write(M('xml-binding.docx'),
      H('Contract (bound to XML)')
      + p(r('Contract No. '), cc('Number', r('C-0'), binding='/ns0:contract[1]/ns0:number[1]'))
      + p(r('Client: '), cc('Client', r('Client', B), binding='/ns0:contract[1]/ns0:client[1]'))
      + p(r('Date: '), cc('Date', r('1 January 2026'), kind=DATE, binding='/ns0:contract[1]/ns0:date[1]'))
      + p(cc('Express', r('\u2610', GOTHIC), kind=CHECK, binding='/ns0:contract[1]/ns0:express[1]'), r(' Express'))
      + p(r('A second control bound to the same XML node: '), cc('Number2', r('C-0'), binding='/ns0:contract[1]/ns0:number[1]')),
      custom_xml=(xml0, '{11111111-2222-3333-4444-555555555555}'))
text_file(M('xml-binding.xml'), '<?xml version="1.0" encoding="UTF-8"?>\n<contract xmlns="urn:example:contract"><client>Northwind Traders</client>'
          '<date>2026-04-12T00:00:00</date><express>true</express><number>C-2026-118</number></contract>\n'.replace('Northwind Traders', 'Kestrel Clinics Ltd'))

# group controls
write(M('group-controls.docx'),
      H('Account statement')
      + p(r('Text outside the group can be edited; the group below is protected, but the controls inside it are filled.'))
      + group(p(r('Customer: '), cc('Client', r('[customer]')), r(', city '), cc('City', r('[city]', B)), r('.'))
              + table([['Balance on 1 December 2026', p(cc('Balance', r('[amount]')))]], widths=[4600, 4600])
              + p(r('No differences were found.'))
              + group(p(r('Prepared by: '), cc('Manager', r('[name]')), r('.'))), tag='Block')
      + p(r('Reference: '), group(r('statement No. ') + cc('Number', r('[number]')) + r(' of ') + cc('Date', r('[date]'))), r('.')))
jdump(M('group-controls.json'), {'Client': 'Lakeside Foods Ltd', 'City': 'Lakeside', 'Balance': '12,540.00 GBP', 'Manager': 'Anna Novak',
                                 'Number': 'ST-2026-118', 'Date': '11 Dec 2026'})


# building block gallery controls: the value names a building block saved in the template's glossary
def docpart(name, cat, body_, behavior='content'):
    g = '{%s}' % str(uuid.uuid5(uuid.NAMESPACE_DNS, 'twinpage-samples-' + name)).upper()
    return ('<w:docPart><w:docPartPr><w:name w:val="%s"/><w:category><w:name w:val="%s"/><w:gallery w:val="docParts"/></w:category>'
            '<w:behaviors><w:behavior w:val="%s"/></w:behaviors><w:guid w:val="%s"/></w:docPartPr>'
            '<w:docPartBody>%s</w:docPartBody></w:docPart>') % (esc(name), esc(cat), behavior, g, body_)


gloss = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:glossaryDocument %s><w:docParts>' % docxgen.NS
         + docpart('Prepayment', 'Contract', p(r('Payment: ', B), r('100 % in advance within 5 working days.')) + p(r('Delivery '), r('after the payment arrives', I), r('.')))
         + docpart('Net 30', 'Contract', p(r('Payment: ', B), r('within 30 days of delivery.')) + p(r('Delivery '), r('as scheduled', I), r('.')))
         + docpart('E-signed', 'Contract', p(r('signed '), r('electronically', B)))
         + docpart('English law', 'Legal', p(r('This contract is governed by the law of England and Wales.')))
         + '</w:docParts></w:glossaryDocument>')
LIST = '<w:docPartList><w:docPartGallery w:val="Quick Parts"/><w:docPartCategory w:val="Contract"/></w:docPartList>'
LISTL = '<w:docPartList><w:docPartGallery w:val="Quick Parts"/><w:docPartCategory w:val="Legal"/></w:docPartList>'
CHOOSE = 'Choose a building block.'
write(M('building-blocks.docx'),
      H('Supply contract No. 118')
      + p(r('1. Payment terms:'))
      + cc('Payment', p(r(CHOOSE, PH)), alias='Payment', kind=LIST, plc=True)
      + p(r('2. This contract is '), cc('Signing', r(CHOOSE, PH), alias='Signing', kind=LIST, plc=True), r('.'))
      + p(r('3. Disputes:'))
      + cc('Law', p(r(CHOOSE, PH)), alias='Law', kind=LISTL, plc=True),
      rels_extra=['<Relationship Id="rIdGl" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/glossaryDocument" Target="glossary/document.xml"/>'],
      extra_ct=[('word/glossary/document.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml')],
      extra_files={'word/glossary/document.xml': gloss})
jdump(M('building-blocks.json'), {'Payment': 'Net 30', 'Signing': 'E-signed', 'Law': 'English law'})


# equation controls: linear format text, or an equation from another document
def mr(t_):
    return '<m:r><m:t>%s</m:t></m:r>' % esc(t_)


EQ = '<w:equation/>'
write(M('equations.docx'),
      H('Calculation sheet')
      + p(r('Mean (display equation):'))
      + cc('Mean', p('<m:oMathPara><m:oMath>' + mr('x') + '</m:oMath></m:oMathPara>'), alias='Mean', kind=EQ)
      + p(r('Pythagoras: '), cc('Pyth', '<m:oMath>' + mr('x') + '</m:oMath>', alias='Pyth', kind=EQ), r(', with subscripts: '),
          cc('Sum', '<m:oMath>' + mr('x') + '</m:oMath>', alias='Sum', kind=EQ), r('.'))
      + p(r('An equation taken from another document: '), cc('Frag', '<m:oMath>' + mr('x') + '</m:oMath>', alias='Frag', kind=EQ), r('.')))
write(M('equation-fragment.docx'), p('<m:oMath><m:f><m:num>' + mr('a+b') + '</m:num><m:den>' + mr('2') + '</m:den></m:f>'
                                     + mr('\u2265') + '<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>' + mr('ab') + '</m:e></m:rad></m:oMath>'))
jdump(M('equations.json'), {'Mean': 'm=(x_1+x_2+x_3)/3', 'Pyth': 'c^2=a^2+b^2', 'Sum': 'S_n=a_1+a_n'})

# ---------------- bookmarks (the certificate of the bookmarks page) ----------------
write(M('bookmarks.docx'),
      H('Certificate')
      + p(r('Certificate No. '), bookmark('CertificateNo', 1, r('0000', B)))
      + p(r('This certifies that '), bookmark('FullName', 2, r('Surname', I) + r(' Name', I)), r(' has completed the course'))
      + '<w:p><w:bookmarkStart w:id="3" w:name="CourseTitle"/>' + r('Course title') + '<w:bookmarkEnd w:id="3"/></w:p>'
      + p(r('with a score of '), '<w:bookmarkStart w:id="4" w:name="Score"/><w:bookmarkEnd w:id="4"/>', r(' points.'))
      + table([['Issued on', p(bookmark('Issued', 5, r('dd/mm/yyyy')))]], widths=[3000, 4000])
      + p(r('Word\'s own bookmark: '), bookmark('_GoBack', 7, r('is left alone'))))
jdump(M('bookmarks.json'), [
    {'CertificateNo': 'CU-2026-0412-0067', 'FullName': 'Alex Jordan', 'CourseTitle': 'People management, advanced level', 'Score': '94', 'Issued': '12/04/2026'},
    {'CertificateNo': 'CU-2026-0412-0068', 'FullName': 'Priya Shah', 'CourseTitle': 'People management, advanced level', 'Score': '97', 'Issued': '12/04/2026'}])


def bs(name, i):
    return '<w:bookmarkStart w:id="%d" w:name="%s"/>' % (i, name)


def be(i):
    return '<w:bookmarkEnd w:id="%d"/>' % i


def cellp(*parts_):
    return '<w:p>' + ''.join(parts_) + '</w:p>'


write(M('bookmarks-cells.docx'),
      H('Specification')
      + p(r('Bookmark Total runs from the first to the last cell of the Total row:'))
      + table([[cellp(r('Item', B)), cellp(r('Qty', B)), cellp(r('Amount, GBP', B))],
               [cellp(r('A4 paper')), cellp(r('10')), cellp(r('35'))],
               [cellp(bs('Total', 1), r('Total: 0')), cellp(r('\u2014')), cellp(r('0'), be(1))]], widths=[3000, 3000, 3000])
      + p(r('Bookmark Draft runs from the "draft" cell to the paragraph after the table:'))
      + table([[cellp(r('Status', B)), cellp(r('Signed')), cellp(r('11 Dec 2026'))],
               [cellp(r('Remark', B)), cellp(bs('Draft', 2), r('draft')), cellp(r('do not send'))],
               [cellp(r('Version', B)), cellp(r('0.3')), cellp(r('\u2014'))]], widths=[3000, 3000, 3000])
      + p(r('Text up to the end of the bookmark'), be(2), r(' \u2014 and after it.'))
      + p(r('End of the specification.')))
jdump(M('bookmarks-cells.json'), {'Total': 'Specification total: 35 GBP', 'Draft': 'Final version'})


# ---------------- DOCVARIABLE and DOCPROPERTY ----------------
def dvar(name, sw='', res='x'):
    return fld(' DOCVARIABLE %s %s' % (name, sw), res)


def dprop(name, sw='', res='x'):
    return fld(' DOCPROPERTY %s %s' % (name, sw), res)


write(M('document-variables.docx'),
      H('Contract')
      + p(r('Contract '), dprop('ContractNo', res='C-0'), r(' between '), dvar('Client', res='client'), r(' and the supplier.'))
      + p(r('Title: '), dprop('Title', res='template'), r('; in capitals: '), dvar('Client', '~* Upper', res='CLIENT'))
      + p(r('Amount: '), dvar('Amount', '~# "#,##0.00"', res='0.00'), r(' GBP'))
      + p(r('Not set: '), dvar('NoSuchVariable', res='')),
      headers=[p(r('Header: '), dprop('ContractNo', res='C-0'), r(' \u00b7 '), dvar('Client', res='client'))],
      custom_props=[('ContractNo', 'C-0')], core=[('title', 'template'), ('creator', 'nobody')], docvars=[('Client', 'client')])

# ---------------- legacy form fields (the application of the form fields page) ----------------


def ff_text(name, extra='', res='\u2002\u2002\u2002\u2002\u2002', rpr=''):
    pr = '<w:rPr>%s</w:rPr>' % rpr if rpr else ''
    return ('<w:r>%s<w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="%s"/><w:enabled/><w:calcOnExit w:val="0"/><w:textInput>%s</w:textInput></w:ffData></w:fldChar></w:r>'
            % (pr, name, extra) + '<w:r>%s<w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r><w:r>%s<w:fldChar w:fldCharType="separate"/></w:r>' % (pr, pr)
            + '<w:r><w:rPr>%s<w:noProof/></w:rPr><w:t>%s</w:t></w:r><w:r>%s<w:fldChar w:fldCharType="end"/></w:r>' % (rpr, res, pr))


def ff_check(name):
    return ('<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="%s"/><w:enabled/><w:calcOnExit w:val="0"/><w:checkBox><w:sizeAuto/><w:default w:val="0"/></w:checkBox></w:ffData></w:fldChar></w:r>' % name
            + '<w:r><w:instrText xml:space="preserve"> FORMCHECKBOX </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>')


def ff_drop(name, entries):
    return ('<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="%s"/><w:enabled/><w:calcOnExit w:val="0"/><w:ddList>%s</w:ddList></w:ffData></w:fldChar></w:r>'
            % (name, ''.join('<w:listEntry w:val="%s"/>' % e for e in entries))
            + '<w:r><w:instrText xml:space="preserve"> FORMDROPDOWN </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>')


write(M('form-fields.docx'),
      H('Application')
      + p(r('Applicant: '), bookmark('Applicant', 11, ff_text('Applicant')))
      + p(r('Code: '), bookmark('Code', 12, ff_text('Code', '<w:maxLength w:val="5"/><w:format w:val="UPPERCASE"/>', rpr=B)))
      + p(r('Amount: '), bookmark('Sum', 13, ff_text('Sum', '<w:type w:val="number"/><w:format w:val="#,##0.00"/>')))
      + p(r('Department: '), bookmark('Department', 14, ff_drop('Department', ['Sales', 'Analytics', 'Legal'])))
      + p(bookmark('Agree', 15, ff_check('Agree')), r(' I agree to the terms')),
      settings_extra='<w:documentProtection w:edit="forms" w:enforcement="1"/>')
jdump(M('form-fields.json'), {'Applicant': 'Ivan Kuznetsov', 'Code': 'abcdefgh', 'Sum': '1250.5', 'Department': 'Analytics', 'Agree': True})

# ---------------- images ----------------
write(M('images.docx'),
      H('Employee card')
      + p(r('Logo (text marker): {{Logo}}'))
      + p(r('Photo (merge field): '), mf('Photo'))
      + p(r('Signature (picture control):')) + cc('Signature', p(inline_picture('rIdPh', 1440000, 504000, 7, 'placeholder.png')), kind='<w:picture/>')
      + p(r('Stamp (an empty bookmark): '), '<w:bookmarkStart w:id="21" w:name="Stamp"/><w:bookmarkEnd w:id="21"/>'),
      images=PIC)


# ---------------- barcodes: MERGEBARCODE / DISPLAYBARCODE fields and barcode values ----------------
def MB(field, typ, sw=''):
    return fld(' MERGEBARCODE %s %s %s' % (field, typ, sw), '')


write(M('barcode-fields.docx'),
      H('Product label')
      + p(r('QR (MERGEBARCODE Url QR): '), MB('Url', 'QR'))
      + p(r('Code 128 with text: '), MB('Sku', 'CODE128', '~t'))
      + p(r('EAN-13: '), MB('Ean', 'EAN13', '~t'))
      + p(r('QR at 50 %, blue: '), MB('Url', 'QR', '~s 50 ~f 0x794E1F'))
      + p(r('DISPLAYBARCODE, a quarter turn (~r 1): '.replace('~', BS)), fld(' DISPLAYBARCODE "TP-2026-041" CODE128 ~t ~r 1 ', '')))
datasource(M('barcode-fields-data.docx'), ['Url', 'Sku', 'Ean'], [['https://twinpage.io/p/2026-041', 'SKU-2026-041', '5012345678900']])
write(M('barcode-values.docx'),
      H('Receipt')
      + p(r('Pay by QR code: {{Pay}}'))
      + p(r('Tracking number (picture control):')) + cc('Track', p(inline_picture('rIdPh', 2520000, 720000, 7, 'placeholder.png')), kind='<w:picture/>'),
      images=PIC)

# ---------------- fragments: other documents in rich text controls ----------------
heading_style = ('<w:style w:type="paragraph" w:customStyle="1" w:styleId="FragHead"><w:name w:val="Frag Head"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
                 '<w:pPr><w:spacing w:before="120" w:after="60"/></w:pPr><w:rPr><w:b/><w:color w:val="C55A11"/><w:sz w:val="28"/></w:rPr></w:style>')
write(M('fragment-terms.docx'),
      p(r('Delivery terms'), ppr='<w:pStyle w:val="FragHead"/>')
      + p(r('The goods are delivered '), r('within 10 days', B), r(' of payment.'))
      + numbered('Acceptance against the delivery note.', 'Claims within 5 days.')
      + table([['Part', 'Date'], ['First', '15 May 2026'], ['Second', '1 Jun 2026']], widths=[3000, 3000], shade_first=True) + p(),
      styles_extra=heading_style)
write(M('fragment-inline.docx'), p(r('as agreed with '), r('the logistics department', I)))
write(M('fragments.docx'),
      H('Contract')
      + p(r('1. Subject: supply of equipment.'))
      + cc('Terms', p(ph()), kind='', plc=True)
      + p(r('2. Dates: '), cc('Note', ph(), kind='', plc=True), r('.'))
      + p(r('3. Signatures of the parties.')))
write(M('fragment-table.docx'), p(r('delivery in three parts:'))
      + table([['Part', 'Date'], ['First', '15 May 2026'], ['Second', '1 Jun 2026'], ['Third', '15 Jun 2026']], widths=[3000, 3000], shade_first=True)
      + p(r('the dates may move by agreement of the parties')))
write(M('fragment-inline-table.docx'),
      H('Supplementary agreement')
      + p(r('1. Delivery: '), cc('Terms', r('[terms]', PH), alias='Terms', kind='', plc=True), r('. The other terms of the contract do not change.'))
      + p(r('2. This agreement takes effect when signed.')))

# ---------------- Match Fields: Word's address fields mapped to the columns of a CSV data source ----------------
# Word's address fields in the order of w:fieldMapData (the Match Fields dialog); a mapped entry names the data column.
MAPPED = {1: ('Salutation', 5), 2: ('Given name', 0), 4: ('Family name', 1), 8: ('Organisation', 2), 13: ('Zip', 4)}
fmd = ''
for i in range(31):
    if i in MAPPED:
        n, col = MAPPED[i]
        fmd += '<w:fieldMapData><w:type w:val="dbColumn"/><w:name w:val="%s"/><w:column w:val="%d"/><w:lid w:val="en-GB"/></w:fieldMapData>' % (esc(n), col)
    else:
        fmd += '<w:fieldMapData><w:lid w:val="en-GB"/></w:fieldMapData>'
MAILMERGE = ('<w:mailMerge><w:mainDocumentType w:val="formLetters"/><w:dataType w:val="textFile"/><w:connectString w:val=""/>'
             '<w:query w:val="SELECT * FROM match-fields.csv"/><w:odso>%s</w:odso></w:mailMerge>' % fmd)
write(M('match-fields.docx'),
      H('Invitation')
      + p(mf('"Courtesy Title"', '~m'), r(' '), mf('"First Name"', '~m'), r(' '), mf('"Last Name"', '~m'), r(','))
      + p(r('we invite the staff of '), mf('Company', '~m'), r(' to the opening of our new office.'))
      + p(r('Postcode for your visitor pass: '), mf('"Postal Code"', '~m'), r('.'))
      + p(r('Town (a field without a match, the column name itself): '), mf('Town')),
      settings_extra=MAILMERGE)
text_file(M('match-fields.csv'), 'Given name,Family name,Organisation,Town,Zip,Salutation\n'
          'Anna,Berg,"Alpha ""North"" Ltd",Riverton,RT1 2AB,Ms\n'
          'Boris,Cole,Beta Systems,Lakeside,LS4 1AA,Mr\n')

# ---------------- citations and bibliography ----------------
BIBNS = 'http://schemas.openxmlformats.org/officeDocument/2006/bibliography'


def citation(tags, extra='', lcid=2057):
    code = ' CITATION %s%s ~l %d ' % (tags[0], ''.join(' ~m ' + t_ for t_ in tags[1:]), lcid)
    if extra:
        code = code.replace(' ~l', ' ' + extra + ' ~l')
    return cc(None, fbegin() + instr(code) + fsep() + r('(citation)', '<w:noProof/>') + fend(), kind='<w:citation/>')


BIBP = cc(None, p(r('References', B)) + cc(None, p(fbegin() + instr(' BIBLIOGRAPHY ') + fsep() + r('(bibliography)', '<w:noProof/>') + fend()),
                                           kind='<w:bibliography/>'),
          kind='<w:docPartObj><w:docPartGallery w:val="Bibliographies"/><w:docPartUnique/></w:docPartObj>')
empty_sources = ('<?xml version="1.0" standalone="yes"?>\n<b:Sources SelectedStyle="\\APASixthEditionOfficeOnline.xsl" StyleName="APA" Version="6" '
                 'xmlns:b="%s" xmlns="%s"></b:Sources>' % (BIBNS, BIBNS))
write(M('bibliography.docx'),
      H('Review')
      + p(r('The approach is described in a book '), citation(['Smi20']), r(', scaling in an article '), citation(['Doe21']), r('.'))
      + p(r('See also '), citation(['Bro19']), r(' and '), citation(['Twi26']), r('; with a page number: '), citation(['Smi20'], '~p 12'),
          r('; two sources at once: '), citation(['Smi20', 'Doe21']), r('.'))
      + BIBP,
      rels_extra=['<Relationship Id="rIdCx" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>'],
      extra_ct=[('customXml/itemProps1.xml', 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml')],
      extra_files={'customXml/item1.xml': empty_sources,
                   'customXml/itemProps1.xml': ('<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ds:datastoreItem ds:itemID="{6E9C1E2A-5C2B-4E5E-9C79-0A1B2C3D4E5F}" '
                                                'xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="%s"/></ds:schemaRefs></ds:datastoreItem>' % BIBNS),
                   'customXml/_rels/item1.xml.rels': ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                                                      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>')})
# the same review in German and in Russian: citations with \l of the language, the paragraphs in that language - the citations and
# the bibliography use Word's words, names and dates of the language ("Abgerufen am", "S.", "u. a."; "Получено", "стр.", "и др.")
for lang, lcid, heading, refs, words in (
        ('de-DE', 1031, 'Übersicht', 'Literaturverzeichnis',
         ('Der Ansatz wird in einem Buch beschrieben ', ', die Skalierung in einem Artikel ', 'Siehe auch ', ' und ', '; mit Seitenzahl: ')),
        ('ru-RU', 1049, 'Обзор', 'Список литературы',
         ('Подход описан в книге ', ', масштабирование - в статье ', 'См. также ', ' и ', '; с номером страницы: '))):
    write(M('bibliography-%s.docx' % lang[:2]),
          H(heading)
          + p(r(words[0]), citation(['Smi20'], lcid=lcid), r(words[1]), citation(['Doe21'], lcid=lcid), r('.'))
          + p(r(words[2]), citation(['Bro19'], lcid=lcid), r(words[3]), citation(['Twi26'], lcid=lcid), r(words[4]),
              citation(['Smi20'], '~p 12', lcid=lcid), r('.'))
          + BIBP.replace('References', refs),
          lang=lang,
          rels_extra=['<Relationship Id="rIdCx" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>'],
          extra_ct=[('customXml/itemProps1.xml', 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml')],
          extra_files={'customXml/item1.xml': empty_sources,
                       'customXml/itemProps1.xml': ('<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ds:datastoreItem ds:itemID="{6E9C1E2A-5C2B-4E5E-9C79-0A1B2C3D4E60}" '
                                                    'xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="%s"/></ds:schemaRefs></ds:datastoreItem>' % BIBNS),
                       'customXml/_rels/item1.xml.rels': ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                                                          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>')})
jdump(M('bibliography-sources.json'), [
    {'Tag': 'Smi20', 'SourceType': 'Book', 'Author': 'Smith, John', 'Title': 'Document Engineering', 'Year': '2020', 'City': 'London', 'Publisher': 'Acme Press'},
    {'Tag': 'Doe21', 'SourceType': 'JournalArticle', 'Author': 'Doe, Jane; Roe, Rick', 'Title': 'Merging at Scale', 'JournalName': 'Journal of Documents',
     'Year': '2021', 'Pages': '10-25', 'Volume': '7', 'Issue': '2'},
    {'Tag': 'Bro19', 'SourceType': 'Book', 'Author': ['Brown, Anna', 'Green, Bert', 'White, Carl'], 'Title': 'Templates in Practice', 'Year': '2019',
     'City': 'Berlin', 'Publisher': 'Docs Ltd'},
    {'Tag': 'Twi26', 'SourceType': 'InternetSite', 'Author': 'Twinpage', 'Title': 'Mail merge guide', 'InternetSiteTitle': 'Twinpage Docs', 'Year': '2026',
     'Month': 'December', 'Day': '1', 'URL': 'https://twinpage.io/mail-merge', 'YearAccessed': '2026', 'MonthAccessed': 'December', 'DayAccessed': '11'}])

# ---------------- data sources: one invoice letter filled from objects, DataTable, JSON, XML, CSV, a Word table ----------------
INVOICE_BODY = (
      H('Invoice reminder')
      + p(r('Customer No. '), mf('CustomerId'))
      + p(r('Dear '), mf('ContactName'), r(','))
      + p(r('our records show an open amount of '), mf('Balance', '~# "#,##0.00"', B), r(' GBP for invoice '), mf('InvoiceNo'),
          r(' of '), mf('InvoiceDate', '~@ "d MMMM yyyy"'), r('.'))
      + p(IF(mf('Balance'), ' > 1000 "Please pay within 7 days." "Please pay at your convenience."'))
      + p(r('Ship to: '), mf('City')))
write(M('invoice-letter.docx'), INVOICE_BODY, core=[('title', 'Invoice reminder')])
# the same letter with the filter and sort of Word's recipient list saved in the template (Mailings > Edit Recipient List)
write(M('invoice-letter-query.docx'), INVOICE_BODY, core=[('title', 'Invoice reminder')],
      settings_extra=('<w:mailMerge><w:mainDocumentType w:val="formLetters"/><w:linkToQuery/><w:dataType w:val="textFile"/>'
                      '<w:connectString w:val=""/><w:query w:val="SELECT * FROM `customers.csv` WHERE ((`Balance` &gt; 1000)) ORDER BY `ContactName`"/>'
                      '</w:mailMerge>'))
CUSTOMERS = [
    {'CustomerId': 'C-1001', 'ContactName': 'Laura Kent', 'Balance': 1840.50, 'InvoiceNo': 'INV-27001', 'InvoiceDate': '2026-11-02', 'City': 'Elmford'},
    {'CustomerId': 'C-1002', 'ContactName': 'Tom Baker', 'Balance': 320.00, 'InvoiceNo': 'INV-27014', 'InvoiceDate': '2026-11-09', 'City': 'Riverton'},
    {'CustomerId': 'C-1003', 'ContactName': 'Mei Chen', 'Balance': 4100.00, 'InvoiceNo': 'INV-27022', 'InvoiceDate': '2026-11-15', 'City': 'Lakeside'}]
jdump(M('customers.json'), CUSTOMERS)
text_file(M('customers.csv'), 'CustomerId;ContactName;Balance;InvoiceNo;InvoiceDate;City\n'
          + ''.join('%s;%s;%.2f;%s;%s;%s\n' % (c['CustomerId'], c['ContactName'], c['Balance'], c['InvoiceNo'], c['InvoiceDate'], c['City']) for c in CUSTOMERS))
text_file(M('customers.xml'), '<?xml version="1.0" encoding="UTF-8"?>\n<Customer>\n  <CustomerId>C-1001</CustomerId>\n  <ContactName>Laura Kent</ContactName>\n'
          '  <Balance>1840.50</Balance>\n  <InvoiceNo>INV-27001</InvoiceNo>\n  <InvoiceDate>2026-11-02</InvoiceDate>\n  <City>Elmford</City>\n</Customer>\n')
datasource(M('customers-data.docx'), list(CUSTOMERS[0].keys()),
           [[('%.2f' % v) if isinstance(v, float) else str(v) for v in c.values()] for c in CUSTOMERS])

# ---------------- ADDRESSBLOCK and GREETINGLINE: Word's address block and greeting line ----------------
# The field codes as Word's "Address Block" and "Greeting Line" dialogs write them: the \f format holds the line breaks of the
# block (w:cr in the code), \d formats the address by the country of each record.
def cr_field(parts_, result):
    out = fbegin()
    for i, x in enumerate(parts_):
        if i:
            out += '<w:r><w:cr/></w:r>'
        out += instr(x)
    return out + fsep() + r(result) + fend()


ADDRESSBLOCK = [' ADDRESSBLOCK ~f "<<_TITLE0_ >><<_FIRST0_>><< _LAST0_>><< _SUFFIX0_>>', '<<_COMPANY_', '>><<_STREET1_', '>><<_STREET2_',
                '>><<_CITY_>><<, _STATE_>><< _POSTAL_>><<', '_COUNTRY_>>" ~l 2057 ~c 2 ~e "United Kingdom" ~d ']
GREETINGLINE = [' GREETINGLINE ~f "<<_BEFORE_ Dear >><<_TITLE0_>><< _LAST0_>><<_AFTER_ ,>>" ~l 2057 ~e "Dear Sir or Madam," ']
write(M('address-letter.docx'),
      p(r(COMPANY, B)) + p(r(ADDRESS, SMALL), ppr='<w:spacing w:after="480"/>')
      + p(cr_field(ADDRESSBLOCK, '\u00abAddressBlock\u00bb'), ppr='<w:spacing w:after="0"/>')
      + p(r('11 December 2026'), ppr='<w:spacing w:before="360" w:after="240"/><w:jc w:val="right"/>')
      + p(cr_field(GREETINGLINE, '\u00abGreetingLine\u00bb'))
      + p(r('our new price list for 2027 is enclosed. As a customer since last year you keep your current prices until the end '
            'of March.'))
      + p(r('Yours sincerely,')) + p(r('Anna Novak, account manager')))
# column names as Word knows its address fields ("First Name", "Postal Code"...): no Match Fields needed
text_file(M('address-list.csv'), 'Title,First Name,Last Name,Company,Address 1,Address 2,City,State,Postal Code,Country\n'
          'Ms,Laura,Kent,Brightwater Hotels plc,2 Lake Road,,Elmford,,EF3 9QA,United Kingdom\n'
          'Mr,Daniel,Price,Northwind Traders Inc.,500 Market Street,Suite 210,San Francisco,CA,94105,United States\n'
          ',Karl,Weber,Weber & Söhne GmbH,Ringstraße 7,,Wien,,1010,Österreich\n'
          'Dr,,Moreau,Clinique du Parc,12 rue de la Paix,,Paris,,75002,France\n'
          ',,,Kestrel Clinics Ltd,9 Hill Street,,Lakeside,,LS4 2BB,United Kingdom\n')
# the same letter for a list whose columns have other names: MergeOptions.FieldMap maps Word's address fields to them
text_file(M('address-list-crm.csv'), 'Salutation;GivenName;Surname;Account;Street;Town;Zip;CountryName\n'
          'Mrs;Mei;Chen;Lakeside Dental;4 Quay Street;Dublin;D02 X285;Ireland\n')

# ---------------- letters for a letterhead: room at the top, two pages for a long letter ----------------
LETTER_TPL = (p(r('Riverton, {{Date:d MMMM yyyy}}'), ppr='<w:jc w:val="right"/>')
              + p(r('{{Company}}', B)) + p(r('Attn. {{ContactName}}')) + p(r('{{Street}}')) + p(r('{{City}} {{Postcode}}'))
              + p(r('Your account review {{Year}}', B + BLUE), ppr='<w:spacing w:before="360"/>')
              + p(r('Dear {{ContactName}},'))
              + p(r('thank you for working with us in {{Year}}. You placed {{Orders}} orders with a total value of {{Total:N2}} GBP.'))
              + p(r('{{#if Long}}')) + ''.join(p(r(x)) for x in LETTER_PARAS * 2) + p(r('{{/if}}'))
              + p(r('Yours sincerely,')) + p(r('{{Manager}}, account manager')))
write(M('account-letter.docx'), LETTER_TPL, top_margin=2835)
jdump(M('account-letters.json'), [
    {'Company': 'Brightwater Hotels plc', 'ContactName': 'Laura Kent', 'Street': '2 Lake Road', 'City': 'Elmford', 'Postcode': 'EF3 9QA',
     'Year': 2026, 'Orders': 48, 'Total': 18420.5, 'Long': True, 'Manager': 'Anna Novak', 'Date': '2026-12-11'},
    {'Company': 'Kestrel Clinics Ltd', 'ContactName': 'Dr Mei Chen', 'Street': '9 Hill Street', 'City': 'Lakeside', 'Postcode': 'LS4 2BB',
     'Year': 2026, 'Orders': 12, 'Total': 4100, 'Long': False, 'Manager': 'Tom Baker', 'Date': '2026-12-11'},
    {'Company': 'Elmford Schools Trust', 'ContactName': 'Mr Sam Ortiz', 'Street': '1 College Way', 'City': 'Elmford', 'Postcode': 'EF1 1AA',
     'Year': 2026, 'Orders': 30, 'Total': 9875.25, 'Long': True, 'Manager': 'Anna Novak', 'Date': '2026-12-11'}])

print('generated: %d documents, %d mail merge files, %d pictures' % (len(os.listdir(DOCS)), len(os.listdir(MM)), len(os.listdir(IMG))))
