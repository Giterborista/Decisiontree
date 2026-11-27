"""Build the English PDF from its retained structured source, without another guide."""
from pathlib import Path
import json
from xml.sax.saxutils import escape
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, PageBreak

ROOT = Path(__file__).resolve().parents[1]

def main():
    body = ParagraphStyle('body', fontName='Helvetica', fontSize=10.5, leading=15, spaceAfter=11, textColor=colors.HexColor('#19324c'))
    title = ParagraphStyle('title', parent=body, fontName='Helvetica-Bold', fontSize=22, leading=27, spaceAfter=18)
    heading = ParagraphStyle('heading', parent=body, fontName='Helvetica-Bold', fontSize=16, leading=21, spaceAfter=16)
    story = []
    source = json.loads((ROOT / 'data/user_guide.en.json').read_text(encoding='utf-8'))
    for block in source['blocks']:
        kind, text = block['kind'], block['text']
        if kind == 'title':
            story.append(Paragraph(escape(text), title))
        elif kind == 'section':
            if not text.startswith('1.'):
                story.append(PageBreak())
            story.append(Paragraph(escape(text), heading))
        elif kind == 'paragraph':
            story.append(Paragraph(escape(text), body))
        else:
            raise ValueError('Unknown guide block kind: ' + kind)
    def footer(canvas, document):
        canvas.setFont('Helvetica', 8)
        canvas.setFillColor(colors.HexColor('#52677b'))
        canvas.drawString(43, 26, 'ELSC - Interface guide - Local release candidate 1.0.0-rc1')
        canvas.drawRightString(552, 26, str(document.page))
    path = ROOT / 'WebPage_Codes_and_Docs/ELSC_Project_UI.pdf'
    doc = SimpleDocTemplate(str(path), pagesize=(595.28, 841.89), leftMargin=43, rightMargin=43, topMargin=40, bottomMargin=49,
                            title='ELSC questionnaire: interface guide', author='ELSC project - attribution pending review')
    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    print('Built English PDF from data/user_guide.en.json')

if __name__ == '__main__':
    main()
