# docxgen.py - a small raw-XML writer for the sample Word documents (DOCX, DOTX, Flat OPC, Word 2003 XML).
#
# Writing the XML by hand keeps full control over what a template holds: how the runs of a merge field or a text marker are
# split, the field codes, content control properties, bookmarks and the parts Word stores next to the document. The output
# is deterministic (fixed ZIP entry times), so regenerating the samples gives the same bytes.
import base64
import os
import zipfile
from xml.sax.saxutils import escape

BS = chr(92)  # a backslash: field switches are written as "~" in this file and turned into backslashes here

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS = ('xmlns:w="%s" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
      'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '
      'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" '
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14 w15"') % W
IMGREL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
HLREL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'


def esc(s):
    return escape(s, {'"': '&quot;'})


def t(text):
    sp = ' xml:space="preserve"' if text != text.strip() or '  ' in text else ''
    return '<w:t%s>%s</w:t>' % (sp, esc(text))


def r(text, rpr='', rsid=None):
    a = ' w:rsidR="%s"' % rsid if rsid else ''
    pr = '<w:rPr>%s</w:rPr>' % rpr if rpr else ''
    return '<w:r%s>%s%s</w:r>' % (a, pr, t(text))


def p(*runs, ppr=''):
    pr = '<w:pPr>%s</w:pPr>' % ppr if ppr else ''
    return '<w:p>%s%s</w:p>' % (pr, ''.join(runs))


def styled(style, *runs, ppr=''):
    return p(*runs, ppr='<w:pStyle w:val="%s"/>%s' % (style, ppr))


def page_break():
    return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'


def _pr(x):
    return '<w:rPr>%s</w:rPr>' % x if x else ''


def fbegin(rpr=''):
    return '<w:r>%s<w:fldChar w:fldCharType="begin"/></w:r>' % _pr(rpr)


def fsep(rpr=''):
    return '<w:r>%s<w:fldChar w:fldCharType="separate"/></w:r>' % _pr(rpr)


def fend(rpr=''):
    return '<w:r>%s<w:fldChar w:fldCharType="end"/></w:r>' % _pr(rpr)


def instr(text, rpr=''):
    return '<w:r>%s<w:instrText xml:space="preserve">%s</w:instrText></w:r>' % (_pr(rpr), esc(text.replace('~', BS)))


def fld(code, result='', rpr=''):
    """A complex field: begin, field code, separate, the stored result, end."""
    s = fbegin(rpr) + instr(code, rpr) + fsep(rpr)
    if result:
        s += r(result, rpr)
    return s + fend(rpr)


def mf(name, switches='', rpr='', result=None):
    """MERGEFIELD name [switches]; Word shows the stored result <<name>> until the merge."""
    shown = name.strip('"').replace(' ', '_')
    return fld(' MERGEFIELD %s %s' % (name, switches), '«%s»' % shown if result is None else result, rpr)


def bookmark(name, n, inner=''):
    return '<w:bookmarkStart w:id="%d" w:name="%s"/>%s<w:bookmarkEnd w:id="%d"/>' % (n, esc(name), inner, n)


def hyperlink(rid, text):
    return '<w:hyperlink r:id="%s">%s</w:hyperlink>' % (rid, r(text, '<w:rStyle w:val="Hyperlink"/>'))


def inline_picture(rid, cx, cy, pid, name='picture.png', descr=''):
    """An inline picture of cx x cy EMU (914400 EMU = 1 inch)."""
    return ('<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
            '<wp:extent cx="%d" cy="%d"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="%d" name="Picture %d" descr="%s"/>'
            '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="%s"/><pic:cNvPicPr/></pic:nvPicPr>'
            '<pic:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
            '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
            % (cx, cy, pid, pid, esc(descr), name, rid, cx, cy))


def table(rows, widths=None, borders=True, header=False, shade_first=False):
    n = len(rows[0])
    widths = widths or [9000 // n] * n
    s = '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>'
    if borders:
        s += '<w:tblBorders>' + ''.join('<w:%s w:val="single" w:sz="4" w:space="0" w:color="auto"/>' % b
                                         for b in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')) + '</w:tblBorders>'
    s += '</w:tblPr><w:tblGrid>' + ''.join('<w:gridCol w:w="%d"/>' % w for w in widths) + '</w:tblGrid>'
    for k, row in enumerate(rows):
        trpr = '<w:trPr><w:tblHeader/></w:trPr>' if header and k == 0 else ''
        s += '<w:tr>' + trpr
        for i, c in enumerate(row):
            if not c.startswith('<w:p') and not c.startswith('<w:tbl') and not c.startswith('<w:sdt'):
                c = p(r(c, '<w:b/>' if shade_first and k == 0 else '')) if c else p()
            shade = '<w:shd w:val="clear" w:color="auto" w:fill="DCE6F1"/>' if shade_first and k == 0 else ''
            s += '<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/>%s</w:tcPr>%s</w:tc>' % (widths[i], shade, c)
        s += '</w:tr>'
    return s + '</w:tbl>'


SECT = ('<w:sectPr>%s<w:pgSz w:w="%d" w:h="%d"/><w:pgMar w:top="%d" w:right="1134" w:bottom="1134" w:left="1418" '
        'w:header="567" w:footer="567" w:gutter="0"/><w:cols w:space="708"/>%s</w:sectPr>')

BASE_STYLES = (
    '<w:docDefaults><w:rPrDefault><w:rPr>'
    '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Times New Roman"/><w:sz w:val="22"/><w:szCs w:val="22"/>'
    '<w:lang w:val="%s" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/>'
    '</w:pPr></w:pPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
    '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style>'
    '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/>'
    '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>'
    '<w:pPr><w:spacing w:after="240"/></w:pPr><w:rPr><w:rFonts w:ascii="Calibri Light" w:hAnsi="Calibri Light"/><w:color w:val="1F4E79"/><w:sz w:val="52"/><w:szCs w:val="52"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>'
    '<w:pPr><w:keepNext/><w:spacing w:before="360" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:rFonts w:ascii="Calibri Light" w:hAnsi="Calibri Light"/>'
    '<w:color w:val="2E74B5"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>'
    '<w:pPr><w:keepNext/><w:spacing w:before="200" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:rFonts w:ascii="Calibri Light" w:hAnsi="Calibri Light"/>'
    '<w:color w:val="2E74B5"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr></w:style>'
    '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>'
    '<w:style w:type="character" w:styleId="PlaceholderText"><w:name w:val="Placeholder Text"/><w:semiHidden/><w:rPr><w:color w:val="808080"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="ListBullet"><w:name w:val="List Bullet"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:spacing w:after="60"/></w:pPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="ListNumber"><w:name w:val="List Number"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:numPr><w:numId w:val="2"/></w:numPr><w:spacing w:after="60"/></w:pPr></w:style>')

NUMBERING = (
    '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/>'
    '<w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'
    '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr></w:lvl></w:abstractNum>'
    '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/>'
    '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>'
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>')

CT_MAIN = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
CT_TEMPLATE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml'


def parts(body, headers=None, footers=None, first_header=None, lang='en-US', settings_extra='', footnotes=None, rels_extra=None,
          custom_xml=None, docvars=None, custom_props=None, core=None, extra_files=None, extra_ct=None, styles_extra='',
          images=None, landscape=False, top_margin=1134, main_ct=CT_MAIN, sect_extra=''):
    """The parts of a Word package: {part name: text or bytes}, plus the content types and relationships."""
    headers = headers or []
    footers = footers or []
    images = images or {}
    rels = ['<Relationship Id="rIdSt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
            '<Relationship Id="rIdSe" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>',
            '<Relationship Id="rIdNu" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>']
    ct = ['<Override PartName="/word/document.xml" ContentType="%s"/>' % main_ct,
          '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>',
          '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>',
          '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>']
    refs = ''
    files = {}

    def hdrftr(kind, i, xml, typ):
        tag = 'hdr' if kind == 'header' else 'ftr'
        rid = 'rId%s%d%s' % (kind[0].upper(), i, typ[0])
        rels.append('<Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/%s" Target="%s%d%s.xml"/>'
                    % (rid, kind, kind, i, typ[0]))
        ct.append('<Override PartName="/word/%s%d%s.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.%s+xml"/>'
                  % (kind, i, typ[0], kind))
        files['word/%s%d%s.xml' % (kind, i, typ[0])] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:%s %s>%s</w:%s>' % (tag, NS, xml, tag)
        if images:  # headers and footers have their own relationships: the pictures are listed there too
            files['word/_rels/%s%d%s.xml.rels' % (kind, i, typ[0])] = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                + ''.join('<Relationship Id="%s" Type="%s" Target="media/%s"/>' % (rid, IMGREL, nm) for rid, (nm, _) in images.items()) + '</Relationships>')
        return '<w:%sReference w:type="%s" r:id="%s"/>' % (kind, typ, rid)

    for i, h in enumerate(headers, 1):
        refs += hdrftr('header', i, h, 'default')
    if first_header is not None:
        refs += hdrftr('header', 9, first_header, 'first')
    for i, f in enumerate(footers, 1):
        refs += hdrftr('footer', i, f, 'default')
    if first_header is not None:
        refs += hdrftr('footer', 9, p(), 'first')
    if footnotes:
        rels.append('<Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>')
        ct.append('<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>')
        fn = ('<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
              '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>')
        for i, f in enumerate(footnotes, 1):
            fn += '<w:footnote w:id="%d">%s</w:footnote>' % (i, f)
        files['word/footnotes.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:footnotes %s>%s</w:footnotes>' % (NS, fn)
    for rid, (name, data) in images.items():
        rels.append('<Relationship Id="%s" Type="%s" Target="media/%s"/>' % (rid, IMGREL, name))
        files['word/media/' + name] = data
    rels.extend(rels_extra or [])
    for pn, ctype in (extra_ct or []):
        ct.append('<Override PartName="/%s" ContentType="%s"/>' % (pn, ctype))
    if custom_xml:
        # a custom XML part for data binding: (xml text, store item id)
        xml, sid = custom_xml
        rels.append('<Relationship Id="rIdCx" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>')
        files['customXml/item1.xml'] = xml
        files['customXml/itemProps1.xml'] = ('<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ds:datastoreItem ds:itemID="%s" '
                                             'xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs/></ds:datastoreItem>' % sid)
        files['customXml/_rels/item1.xml.rels'] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>')
        ct.append('<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>')
    pkg_rels = ['<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>']
    if custom_props:
        pkg_rels.append('<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>')
        ct.append('<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>')
        props = ''.join('<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="%d" name="%s"><vt:lpwstr>%s</vt:lpwstr></property>'
                        % (i + 2, esc(k), esc(v)) for i, (k, v) in enumerate(custom_props))
        files['docProps/custom.xml'] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
                                        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">%s</Properties>' % props)
    if core:
        pkg_rels.append('<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>')
        ct.append('<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>')
        files['docProps/core.xml'] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                                      'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">%s</cp:coreProperties>'
                                      % ''.join('<dc:%s>%s</dc:%s>' % (k, esc(v), k) for k, v in core))
    dv = ''
    if docvars:
        dv = '<w:docVars>' + ''.join('<w:docVar w:name="%s" w:val="%s"/>' % (esc(k), esc(v)) for k, v in docvars) + '</w:docVars>'
    files['[Content_Types].xml'] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                                    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
                                    '<Default Extension="png" ContentType="image/png"/>' + ''.join(ct) + '</Types>')
    files['_rels/.rels'] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                            + ''.join(pkg_rels) + '</Relationships>')
    files['word/_rels/document.xml.rels'] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                                             + ''.join(rels) + '</Relationships>')
    files['word/styles.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles %s>%s%s</w:styles>' % (NS, BASE_STYLES % lang, styles_extra)
    files['word/numbering.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:numbering %s>%s</w:numbering>' % (NS, NUMBERING)
    files['word/settings.xml'] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings %s>%s<w:defaultTabStop w:val="708"/>%s'
                                  '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'
                                  % (NS, settings_extra, dv))
    w, h = (16838, 11906) if landscape else (11906, 16838)
    orient = '<w:titlePg/>' if first_header is not None else ''
    files['word/document.xml'] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document %s><w:body>%s%s</w:body></w:document>'
                                  % (NS, body, SECT % (refs, w, h, top_margin, orient + sect_extra)))
    for k, v in (extra_files or {}).items():
        files[k] = v
    return files


def save_zip(path, files):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for k in ['[Content_Types].xml', '_rels/.rels'] + sorted(x for x in files if x not in ('[Content_Types].xml', '_rels/.rels')):
            zi = zipfile.ZipInfo(k, date_time=(2026, 1, 1, 0, 0, 0))  # a fixed entry time keeps the files byte-identical
            zi.compress_type = zipfile.ZIP_DEFLATED
            data = files[k]
            z.writestr(zi, data.encode('utf-8') if isinstance(data, str) else data)


def write(path, body, **kw):
    """Writes a DOCX (or, with main_ct=CT_TEMPLATE, a DOTX)."""
    save_zip(path, parts(body, **kw))


def write_flat_opc(path, files):
    """The same package as Word's "Word XML Document" (Flat OPC, pkg:package): every part inline, binary parts base64."""
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<?mso-application progid="Word.Document"?>\n'
           '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">']
    import re
    cts = files['[Content_Types].xml']
    for name in ['_rels/.rels'] + sorted(x for x in files if x not in ('[Content_Types].xml', '_rels/.rels')):
        data = files[name]
        m = re.search(r'PartName="/%s" ContentType="([^"]+)"' % re.escape(name), cts)
        if name.endswith('.rels'):
            ctype = 'application/vnd.openxmlformats-package.relationships+xml'
        elif m:
            ctype = m.group(1)
        elif name.endswith('.png'):
            ctype = 'image/png'
        else:
            ctype = 'application/xml'
        if isinstance(data, bytes):
            out.append('<pkg:part pkg:name="/%s" pkg:contentType="%s" pkg:compression="store"><pkg:binaryData>%s</pkg:binaryData></pkg:part>'
                       % (name, ctype, base64.b64encode(data).decode('ascii')))
        else:
            xml = re.sub(r'^<\?xml[^>]*\?>\s*', '', data)
            out.append('<pkg:part pkg:name="/%s" pkg:contentType="%s"><pkg:xmlData>%s</pkg:xmlData></pkg:part>' % (name, ctype, xml))
    out.append('</pkg:package>\n')
    with open(path, 'w', encoding='utf-8', newline='\n') as f:
        f.write(''.join(out))


def datasource(path, header, rows):
    """A Word data source: a document with one table whose first row holds the field names."""
    write(path, table([header] + rows, borders=True, shade_first=True) + p())
