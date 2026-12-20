"""Generate DocGate benchmark documents (good + intentionally broken) in ./docgate_test_samples."""
import sys
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from lxml import etree
from docx import Document
from docx.shared import Inches as DInches
from docx.oxml import OxmlElement
from openpyxl import Workbook

OUT = Path(sys.argv[1] if len(sys.argv) > 1 else "./docgate_test_samples")
OUT.mkdir(parents=True, exist_ok=True)

def no_autofit(tf):
    bodyPr = tf._txBody.find(qn('a:bodyPr'))
    for c in list(bodyPr):
        bodyPr.remove(c)
    etree.SubElement(bodyPr, qn('a:noAutofit'))

# ---------------- PPTX good
prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
for i, (title, bullets) in enumerate([
    ("분기 실적 보고", ["매출 12% 증가", "신규 고객 34곳", "다음 분기 계획 수립"]),
    ("Project Overview", ["Scope and timeline", "Team roles", "Risks and mitigations"]),
    ("다음 단계", ["제안서 검토", "일정 확정"])]):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    t = s.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(11.5), Inches(1.0)); t.text_frame.text = title
    t.text_frame.paragraphs[0].runs[0].font.size = Pt(36)
    b = s.shapes.add_textbox(Inches(0.8), Inches(1.9), Inches(7.5), Inches(4.5))
    b.text_frame.text = bullets[0]
    for x in bullets[1:]:
        b.text_frame.add_paragraph().text = x
    for p in b.text_frame.paragraphs:
        for r in p.runs: r.font.size = Pt(22)
    card = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(9.0), Inches(2.0), Inches(3.5), Inches(3.0))
    card.text_frame.text = "요약 카드"
    tb = s.shapes.add_table(2, 2, Inches(0.8), Inches(5.6), Inches(6), Inches(1.0)).table
    tb.cell(0, 0).text = "항목"; tb.cell(0, 1).text = "값"; tb.cell(1, 0).text = "매출"; tb.cell(1, 1).text = "100"
prs.save(OUT / "good.pptx")

# ---------------- PPTX bad: overflow, overlap, off-slide, blank slide
prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
s = prs.slides.add_slide(prs.slide_layouts[6])
tb = s.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(0.5)); tf = tb.text_frame; tf.word_wrap = True
tf.text = "This is a very long sentence that will overflow the small text box and spill downward onto other content"
for p in tf.paragraphs:
    for r in p.runs: r.font.size = Pt(20)
no_autofit(tf)
tb2 = s.shapes.add_textbox(Inches(1), Inches(1.6), Inches(5), Inches(0.5)); tb2.text_frame.text = "Second box below that gets overlapped"
tb3 = s.shapes.add_textbox(Inches(11.5), Inches(3), Inches(4), Inches(0.6)); tb3.text_frame.text = "Off slide text going outside"
tb4 = s.shapes.add_textbox(Inches(1), Inches(4), Inches(5), Inches(0.6)); tb4.text_frame.text = "Overlap A text here"
tb5 = s.shapes.add_textbox(Inches(2), Inches(4.1), Inches(5), Inches(0.6)); tb5.text_frame.text = "Overlap B text here"
prs.slides.add_slide(prs.slide_layouts[6])  # blank slide
s3 = prs.slides.add_slide(prs.slide_layouts[6])
s3.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1)).text_frame.text = "마지막 정상 슬라이드"
prs.save(OUT / "bad.pptx")

# ---------------- DOCX good
d = Document()
d.add_heading("정상 문서", 1)
d.add_paragraph("이것은 정상적인 한국어 문단입니다. 여백 안에 잘 들어갑니다.")
d.add_paragraph("Second paragraph with English text that wraps normally within the page margins.")
t = d.add_table(rows=3, cols=3); t.style = "Table Grid"
for i, row in enumerate([["항목", "값", "비고"], ["매출", "100", "정상"], ["비용", "40", "정상"]]):
    for j, v in enumerate(row):
        t.cell(i, j).text = v
d.save(OUT / "good.docx")

# ---------------- DOCX bad: negative indent off page, overlapping frames, blank page
d = Document()
d.add_paragraph("Normal paragraph")
p = d.add_paragraph("This paragraph has a negative left indent so it runs into the left margin and off the page edge")
p.paragraph_format.left_indent = DInches(-1.5)
def frame(par, x, y, w, h):
    pPr = par._p.get_or_add_pPr()
    fp = OxmlElement('w:framePr')
    for k, v in {'w': str(w), 'h': str(h), 'x': str(x), 'y': str(y), 'hAnchor': 'page', 'vAnchor': 'page', 'wrap': 'notBeside'}.items():
        fp.set(qn('w:' + k), v)
    pPr.append(fp)
p1 = d.add_paragraph("Floating box one text content"); frame(p1, 1440, 4320, 4000, 600)
p2 = d.add_paragraph("Floating box two overlapping"); frame(p2, 2000, 4400, 4000, 600)
d.add_page_break(); d.add_page_break()
d.add_paragraph("after blank page")
d.save(OUT / "bad.docx")

# ---------------- XLSX good
wb = Workbook(); ws = wb.active; ws.title = "Report"
ws["A1"] = "분기 보고서"
ws["A3"] = "항목"; ws["B3"] = "금액"; ws["C3"] = "비율"
rows = [("Alpha", 1234.5, 0.4), ("Beta", 990, 0.35), ("Gamma", 700, 0.25)]
for i, (a, b, c) in enumerate(rows, start=4):
    ws[f"A{i}"] = a; ws[f"B{i}"] = b; ws[f"C{i}"] = c
    ws[f"C{i}"].number_format = "0%"
ws["A7"] = "합계"; ws["B7"] = "=SUM(B4:B6)"; ws["C7"] = "=SUM(C4:C6)"; ws["C7"].number_format = "0%"
ws["D4"] = "2026-12-20"; ws["E4"] = "wide text content here ok"
ws.column_dimensions["D"].width = 14; ws.column_dimensions["E"].width = 30; ws.column_dimensions["A"].width = 12
ws["A9"] = "Note: totals are in KRW"
wb.save(OUT / "good.xlsx")

# ---------------- XLSX bad
wb = Workbook(); ws = wb.active; ws.title = "Sales"
ws["A1"] = "Item"; ws["B1"] = "Amount"
ws["A2"] = "a"; ws["B2"] = 10
ws["A3"] = "b"; ws["B3"] = 20
ws["B4"] = "=SUM(B2:B3)"
ws["C2"] = "=B2/0"
ws["C3"] = "=NoSuchFunc(1)"
ws["C4"] = '=B2+"abc"'
ws["C5"] = "=VLOOKUP(99,A2:B3,2,FALSE)"
ws["C6"] = "=SQRT(-1)"
ws["D2"] = "=E2+1"; ws["E2"] = "=D2+1"
ws["F2"] = "=Sheet2!A1"
ws["G2"] = 123456789012; ws.column_dimensions["G"].width = 4
ws["G3"] = "=DATE(2026,12,20)"; ws["G3"].number_format = "yyyy-mm-dd"
ws["H2"] = "=SUM(B2:B2)"
wb.save(OUT / "bad.xlsx")

# ---------------- HTML
(OUT / "good.html").write_text('''<!doctype html><html><head><meta charset="utf-8"><style>@page{size:A4;margin:20mm} body{font-family:'Noto Sans KR',sans-serif}</style></head><body><h1>정상 HTML 보고서</h1><p>본문 내용입니다. 여백 안에 있습니다.</p><ul><li>첫째 항목</li><li>Second item</li></ul><table border=1><tr><th>항목</th><th>값</th></tr><tr><td>매출</td><td>100</td></tr></table></body></html>''', encoding="utf-8")
(OUT / "bad.html").write_text('''<!doctype html><html><head><meta charset="utf-8"><style>body{margin:0} .a{position:absolute;left:-40px;top:100px;font-size:24px} .b{position:absolute;left:200px;top:300px;font-size:24px} .c{position:absolute;left:260px;top:305px;font-size:24px} .d{position:absolute;left:900px;top:500px;font-size:24px;white-space:nowrap}</style></head><body>
<div class="a">Left edge overflow text</div><div class="b">Overlap text one here</div><div class="c">Overlap text two here</div><div class="d">Right overflow text that goes beyond the page</div>
</body></html>''', encoding="utf-8")

# ---------------- PDF (from good/bad docx via LibreOffice done separately)
print("ok", sorted(p.name for p in OUT.iterdir()))
