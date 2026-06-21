#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Minimal .docx generator (no external deps).
Reads a structured text file where lines are tagged:
  H1: <heading>     -> big bold heading
  H2: <subheading>  -> bold subheading
  Q:  <question>    -> bold question line
  A:  <answer text> -> normal paragraph
  -   <bullet>      -> bullet point
  (blank line)      -> spacer
Produces a valid Word .docx.
"""
import sys, zipfile, html, datetime

def esc(t):
    return html.escape(t, quote=True)

def para(text, bold=False, size=None, bullet=False, color=None):
    runs_props = []
    if bold:
        runs_props.append('<w:b/>')
    if size:
        runs_props.append(f'<w:sz w:val="{size*2}"/><w:szCs w:val="{size*2}"/>')
    if color:
        runs_props.append(f'<w:color w:val="{color}"/>')
    rpr = f'<w:rPr>{"".join(runs_props)}</w:rPr>' if runs_props else ''
    ppr_items = []
    if bullet:
        ppr_items.append('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')
    if size and bold:
        ppr_items.append('<w:spacing w:before="160" w:after="80"/>')
    ppr = f'<w:pPr>{"".join(ppr_items)}</w:pPr>' if ppr_items else ''
    return f'<w:p>{ppr}<w:r>{rpr}<w:t xml:space="preserve">{esc(text)}</w:t></w:r></w:p>'

def build_body(lines):
    out = []
    for raw in lines:
        line = raw.rstrip('\n')
        if line.strip() == '':
            out.append('<w:p/>')
        elif line.startswith('H1:'):
            out.append(para(line[3:].strip(), bold=True, size=16, color='1F3864'))
        elif line.startswith('H2:'):
            out.append(para(line[3:].strip(), bold=True, size=13, color='2E5496'))
        elif line.startswith('Q:'):
            out.append(para(line[2:].strip(), bold=True, size=11, color='000000'))
        elif line.startswith('A:'):
            out.append(para(line[2:].strip(), bold=False, size=11))
        elif line.startswith('- '):
            out.append(para(line[2:].strip(), bullet=True, size=11))
        else:
            out.append(para(line, size=11))
    return ''.join(out)

DOC_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body>{body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body>
</w:document>'''

CONTENT_TYPES = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
</Types>'''

RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>'''

DOC_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
</Relationships>'''

NUMBERING = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:abstractNum w:abstractNumId="0">
<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="\u2022"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>
</w:abstractNum>
<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
</w:numbering>'''

def main():
    infile = sys.argv[1]
    outfile = sys.argv[2]
    with open(infile, encoding='utf-8') as f:
        lines = f.readlines()
    body = build_body(lines)
    doc = DOC_XML.format(body=body)
    with zipfile.ZipFile(outfile, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', CONTENT_TYPES)
        z.writestr('_rels/.rels', RELS)
        z.writestr('word/document.xml', doc)
        z.writestr('word/_rels/document.xml.rels', DOC_RELS)
        z.writestr('word/numbering.xml', NUMBERING)
    print('Wrote', outfile)

if __name__ == '__main__':
    main()
