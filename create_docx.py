import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

def set_cell_background(cell, fill_hex):
    """Sets background color of a cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    """Sets cell padding (in twentieths of a point, dxa)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('w:top', top), ('w:bottom', bottom), ('w:left', left), ('w:right', right)]:
        node = OxmlElement(m)
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def set_table_borders(table):
    """Sets thin grey borders for a table."""
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        '<w:tblBorders %s>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>'
        '<w:left w:val="none"/>'
        '<w:right w:val="none"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="E0E0E0"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="E0E0E0"/>'
        '</w:tblBorders>' % nsdecls('w')
    )
    tblPr.append(borders)

def style_heading(paragraph, text, size=15):
    """Styles a section heading."""
    paragraph.paragraph_format.space_before = Pt(12)
    paragraph.paragraph_format.space_after = Pt(6)
    run = paragraph.add_run(text)
    run.font.name = '맑은 고딕'
    run.font.size = Pt(size)
    run.bold = True
    run.font.color.rgb = RGBColor(15, 23, 42)

def add_check_row(table, row_idx, val1, val2, check_states, evidence):
    """Fills a row in the privacy compliance checklist table."""
    row = table.rows[row_idx]
    
    # 0: Criteria
    row.cells[0].paragraphs[0].text = val1
    row.cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # 1: Details
    row.cells[1].paragraphs[0].text = val2
    row.cells[1].paragraphs[0].paragraph_format.left_indent = Inches(0.1)
    
    # 2, 3, 4: Checked status (충족, 미충족, 해당없음)
    for c_idx, state in enumerate(check_states):
        cell_idx = 2 + c_idx
        row.cells[cell_idx].paragraphs[0].text = "■" if state else "□"
        row.cells[cell_idx].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        
    # 5: Evidence
    row.cells[5].paragraphs[0].text = evidence
    row.cells[5].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

def create_school_checklist():
    doc = docx.Document()
    
    # Page setup
    section = doc.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    
    # Base Style
    style = doc.styles['Normal']
    font = style.font
    font.name = '맑은 고딕'
    font.size = Pt(10)
    font.color.rgb = RGBColor(51, 65, 85)
    
    # Document title
    title_p = doc.add_paragraph()
    title_p.paragraph_format.space_after = Pt(20)
    title_run = title_p.add_run("학습지원 소프트웨어 필수기준 체크리스트")
    title_run.font.size = Pt(18)
    title_run.bold = True
    title_run.font.color.rgb = RGBColor(15, 23, 42)
    
    # 1. 제품/서비스 개요
    h1 = doc.add_paragraph()
    style_heading(h1, "□ 제품/서비스 개요", 13)
    
    # Overview Table (4 rows, 4 columns)
    t1 = doc.add_table(rows=4, cols=4)
    t1.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t1)
    
    # Merge cells for "주요 내용 및 기능·특장점"
    t1.cell(2, 0).merge(t1.cell(3, 0)) # Merge key cells vertically
    t1.cell(2, 1).merge(t1.cell(3, 3)) # Merge content cells horizontally and vertically
    
    headers = [
        ("제품/서비스명", "생성형 AI 윤리 핵심가이드 게이트", "공급자", "교사(ainfo0408)"),
        ("접속경로", "https://github.com/ainfo0408/ex", "", ""),
        ("주요 내용 및\n기능·특장점", "", "", ""),
    ]
    
    # Fill row 0
    t1.cell(0, 0).paragraphs[0].text = "제품/서비스명"
    t1.cell(0, 1).paragraphs[0].text = "생성형 AI 윤리 핵심가이드 게이트"
    t1.cell(0, 2).paragraphs[0].text = "공급자"
    t1.cell(0, 3).paragraphs[0].text = "교사(ainfo0408)"
    
    # Fill row 1
    t1.cell(1, 0).paragraphs[0].text = "접속경로"
    t1.cell(1, 1).merge(t1.cell(1, 3))
    t1.cell(1, 1).paragraphs[0].text = "https://github.com/ainfo0408/ex"
    
    # Fill rows 2 & 3 (Merged)
    t1.cell(2, 0).paragraphs[0].text = "주요 내용 및\n기능·특장점"
    desc_p = t1.cell(2, 1).paragraphs[0]
    desc_p.text = (
        "◦ 생성형 AI 활용 전 올바른 AI 활용을 위한 윤리 핵심가이드(6가지) 제공\n"
        "◦ 6가지 가이드를 모두 숙지하여 체크해야만 하단 서약 동의 버튼이 활성화되는 참여형 게이트 구조\n"
        "◦ 전적으로 브라우저 로컬 기기 내에서 실행되며 서버로 어떠한 개인정보도 전송하지 않는 구조로 보안성 극대화\n"
        "◦ 눈이 편안한 현대적인 다크 글래스모피즘(Glassmorphism) 테마 디자인 적용"
    )
    
    # Styles for table 1
    gray_cols = [0, 2]
    for row in t1.rows:
        for idx, cell in enumerate(row.cells):
            set_cell_margins(cell, top=140, bottom=140, left=180, right=180)
            # Center text in key columns
            if idx in gray_cols and cell.paragraphs[0].text in ["제품/서비스명", "공급자", "접속경로", "주요 내용 및\n기능·특장점"]:
                set_cell_background(cell, "F1F5F9")
                cell.paragraphs[0].runs[0].bold = True
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # 2. 개인정보보호 기준 충족여부
    h2 = doc.add_paragraph()
    style_heading(h2, "□ 개인정보보호 기준 충족여부", 13)
    
    # Checklist Table (11 rows, 6 columns)
    t2 = doc.add_table(rows=11, cols=6)
    t2.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t2)
    
    # Headers
    headers_t2 = ["선정기준", "세부 내용", "확인", "", "", "증빙(예시)"]
    for i, title in enumerate(headers_t2):
        cell = t2.cell(0, i)
        cell.paragraphs[0].text = title
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_background(cell, "F1F5F9")
        if cell.paragraphs[0].runs:
            cell.paragraphs[0].runs[0].bold = True
            
    # Merge "확인" header across 3 columns
    t2.cell(0, 2).merge(t2.cell(0, 4))
    
    # Sub-headers for "확인" in Row 1
    subheaders = ["충족", "미충족", "해당 없음"]
    for i, sub in enumerate(subheaders):
        cell = t2.cell(1, 2 + i)
        cell.paragraphs[0].text = sub
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_background(cell, "F1F5F9")
        if cell.paragraphs[0].runs:
            cell.paragraphs[0].runs[0].bold = True
            
    # Merge criteria cells vertically for header rows 0 & 1
    t2.cell(0, 0).merge(t2.cell(1, 0))
    t2.cell(0, 1).merge(t2.cell(1, 1))
    t2.cell(0, 5).merge(t2.cell(1, 5))
    
    # Add Checklist contents
    # Check format: [충족, 미충족, 해당없음]
    checklist_data = [
        ("1. 최소처리\n원칙 준수", "1-1. 개인정보가 최소한으로 수집되는가?", [True, False, False], "(개인정보처리방침 제1조)"),
        ("1. 최소처리\n원칙 준수", "1-2. 개인정보 수집·이용 목적이 기재되어 있는가?", [True, False, False], "(개인정보처리방침 제1조)"),
        ("1. 최소처리\n원칙 준수", "1-3. 개인정보 수집항목, 보유기간 등이 기재되어 있는가?", [True, False, False], "(개인정보처리방침 제1조, 제2조)"),
        ("2. 개인정보\n안전조치 의무", "2-1. 개인정보 안전성 확보에 필요한 조치 사항이 기재되어 있는가?", [True, False, False], "(개인정보처리방침 제6조)"),
        ("3. 열람/정정/\n삭제/처리정지\n절차", "3-1. 이용자에게 언제든지 자신의 정보를 열람·정정·삭제·처리정지를 요구할 수 있는 절차가 안내되어 있는가?", [True, False, False], "(개인정보처리방침 제4조)"),
        ("4. 만14세\n미만 아동의\n개인정보 보호", "4-1. 만 14세 미만 아동의 경우 법정대리인 동의 등 아동의 개인정보 보호를 위한 절차가 마련되어 있는가?", [True, False, False], "(개인정보처리방침 제4조)"),
        ("5. 보호책임자/\n제3자제공/\n위탁 등", "5-1. 개인정보 보호책임자 관련 정보가 안내되어 있는가?", [True, False, False], "(개인정보처리방침 제7조)"),
        ("5. 보호책임자/\n제3자제공/\n위탁 등", "5-2. 개인정보 제3자 제공에 관한 정보가 기재되어 있는가? (필요시)", [False, False, True], "(개인정보를 제3자에게 제공하지 않음)"),
        ("5. 보호책임자/\n제3자제공/\n위탁 등", "5-3. 개인정보 위·수탁관계에 관한 정보가 기재되어 있는가? (필요시)", [False, False, True], "(개인정보 위탁관계없음)"),
    ]
    
    for idx, data in enumerate(checklist_data):
        row_idx = 2 + idx
        add_check_row(t2, row_idx, data[0], data[1], data[2], data[3])
        
    # Merge Criteria cells vertically
    t2.cell(2, 0).merge(t2.cell(4, 0)) # 1. 최소처리
    t2.cell(8, 0).merge(t2.cell(10, 0)) # 5. 보호책임자 (merged vertically)
    
    # Align and size adjustments
    for row in t2.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=100, bottom=100, left=120, right=120)
            
    # 3. 작성일 및 문의처
    h3 = doc.add_paragraph()
    style_heading(h3, "□ 작성일 및 문의처", 13)
    
    t3 = doc.add_table(rows=2, cols=2)
    t3.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t3)
    
    t3.cell(0, 0).paragraphs[0].text = "작성일"
    t3.cell(0, 1).paragraphs[0].text = "2026. 6. 27."
    t3.cell(1, 0).paragraphs[0].text = "문의처"
    t3.cell(1, 1).paragraphs[0].text = "이메일) contact@ethics-guide.org"
    
    for row in t3.rows:
        for idx, cell in enumerate(row.cells):
            set_cell_margins(cell, top=120, bottom=120, left=150, right=150)
            if idx == 0:
                set_cell_background(cell, "F1F5F9")
                cell.paragraphs[0].runs[0].bold = True
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                
    doc.save("학교용 필수 기준 체크리스트_윤리게이트.docx")
    print("학교용 필수 기준 체크리스트_윤리게이트.docx 생성 완료")

def create_eduzip_checklist():
    doc = docx.Document()
    
    # Page setup
    section = doc.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    
    # Base Style
    style = doc.styles['Normal']
    font = style.font
    font.name = '맑은 고딕'
    font.size = Pt(10)
    font.color.rgb = RGBColor(51, 65, 85)
    
    # Document title
    title_p = doc.add_paragraph()
    title_p.paragraph_format.space_after = Pt(20)
    title_run = title_p.add_run("학습지원 소프트웨어 필수기준 체크리스트(공급자용)")
    title_run.font.size = Pt(16)
    title_run.bold = True
    title_run.font.color.rgb = RGBColor(15, 23, 42)
    
    # 1. 제품/서비스 개요
    h1 = doc.add_paragraph()
    style_heading(h1, "□ 제품/서비스 개요", 13)
    
    # Overview Table
    t1 = doc.add_table(rows=4, cols=4)
    t1.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t1)
    
    # Merge cells
    t1.cell(2, 0).merge(t1.cell(3, 0)) 
    t1.cell(2, 1).merge(t1.cell(3, 3))
    
    # Fill row 0
    t1.cell(0, 0).paragraphs[0].text = "제품/서비스명"
    t1.cell(0, 1).paragraphs[0].text = "생성형 AI 윤리 핵심가이드 게이트"
    t1.cell(0, 2).paragraphs[0].text = "공급자"
    t1.cell(0, 3).paragraphs[0].text = "교사(ainfo0408)"
    
    # Fill row 1
    t1.cell(1, 0).paragraphs[0].text = "접속경로"
    t1.cell(1, 1).merge(t1.cell(1, 3))
    t1.cell(1, 1).paragraphs[0].text = "https://github.com/ainfo0408/ex"
    
    # Fill rows 2 & 3 (Merged)
    t1.cell(2, 0).paragraphs[0].text = "주요 내용 및\n기능·특장점"
    desc_p = t1.cell(2, 1).paragraphs[0]
    desc_p.text = (
        "◦ 생성형 AI 활용 전 올바른 AI 활용을 위한 윤리 핵심가이드(6가지) 제공\n"
        "◦ 6가지 가이드를 모두 숙지하여 체크해야만 하단 서약 동의 버튼이 활성화되는 참여형 게이트 구조\n"
        "◦ 전적으로 브라우저 로컬 기기 내에서 실행되며 서버로 어떠한 개인정보도 전송하지 않는 구조로 보안성 극대화\n"
        "◦ 눈이 편안한 현대적인 다크 글래스모피즘(Glassmorphism) 테마 디자인 적용"
    )
    
    # Styles for table 1
    gray_cols = [0, 2]
    for row in t1.rows:
        for idx, cell in enumerate(row.cells):
            set_cell_margins(cell, top=140, bottom=140, left=180, right=180)
            if idx in gray_cols and cell.paragraphs[0].text in ["제품/서비스명", "공급자", "접속경로", "주요 내용 및\n기능·특장점"]:
                set_cell_background(cell, "F1F5F9")
                cell.paragraphs[0].runs[0].bold = True
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                
    # 2. 개인정보보호 기준 충족여부
    h2 = doc.add_paragraph()
    style_heading(h2, "□ 개인정보보호 기준 충족여부", 13)
    
    # Checklist Table (11 rows, 6 columns)
    t2 = doc.add_table(rows=11, cols=6)
    t2.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t2)
    
    # Headers
    headers_t2 = ["선정기준", "세부 내용", "확인", "", "", "증빙"]
    for i, title in enumerate(headers_t2):
        cell = t2.cell(0, i)
        cell.paragraphs[0].text = title
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_background(cell, "F1F5F9")
        if cell.paragraphs[0].runs:
            cell.paragraphs[0].runs[0].bold = True
            
    t2.cell(0, 2).merge(t2.cell(0, 4))
    
    subheaders = ["충족", "미충족", "해당 없음"]
    for i, sub in enumerate(subheaders):
        cell = t2.cell(1, 2 + i)
        cell.paragraphs[0].text = sub
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_background(cell, "F1F5F9")
        if cell.paragraphs[0].runs:
            cell.paragraphs[0].runs[0].bold = True
            
    t2.cell(0, 0).merge(t2.cell(1, 0))
    t2.cell(0, 1).merge(t2.cell(1, 1))
    t2.cell(0, 5).merge(t2.cell(1, 5))
    
    # Checklist contents (for Eduzip, 5-2 and 5-3 are 충족 with clause evidence)
    checklist_data = [
        ("1. 최소처리\n원칙 준수", "1-1. 개인정보가 최소한으로 수집되는가?", [True, False, False], "(개인정보 처리방침\n제3조 등)"),
        ("1. 최소처리\n원칙 준수", "1-2. 개인정보 수집·이용 목적이 기재되어 있는가?", [True, False, False], "(개인정보 처리방침\n제1조 등)"),
        ("1. 최소처리\n원칙 준수", "1-3. 개인정보 수집항목, 보유기간 등이 기재되어 있는가?", [True, False, False], "(개인정보 처리방침\n제2조, 제3조 등)"),
        ("2. 개인정보\n안전조치 의무", "2-1. 개인정보 안전성 확보에 필요한 조치 사항이 기재되어 있는가?", [True, False, False], "(개인정보 처리방침\n제6조 등)"),
        ("3. 열람/정정/\n삭제/처리정지\n절차", "3-1. 이용자에게 언제든지 자신의 정보를 열람·정정·삭제·처리정지를 요구할 수 있는 절차가 안내되어 있는가?", [True, False, False], "(개인정보 처리방침\n제7조 등)"),
        ("4. 만14세\n미만 아동의\n개인정보 보호", "4-1. 만 14세 미만 아동의 경우 법정대리인 동의 등 아동의 개인정보 보호를 위한 절차가 마련되어 있는가?", [True, False, False], "(개인정보 처리방침\n제4조 등)"),
        ("5. 보호책임자/\n제3자제공/\n위탁 등", "5-1. 개인정보 보호책임자 관련 정보가 안내되어 있는가?", [True, False, False], "(개인정보 처리방침\n제8조 등)"),
        ("5. 보호책임자/\n제3자제공/\n위탁 등", "5-2. 개인정보 제3자 제공에 관한 정보가 기재되어 있는가? (필요시)", [True, False, False], "(개인정보 처리방침\n제9조 등)"),
        ("5. 보호책임자/\n제3자제공/\n위탁 등", "5-3. 개인정보 위·수탁관계에 관한 정보가 기재되어 있는가? (필요시)", [True, False, False], "(개인정보 처리방침\n제10조 등)"),
    ]
    
    for idx, data in enumerate(checklist_data):
        row_idx = 2 + idx
        add_check_row(t2, row_idx, data[0], data[1], data[2], data[3])
        
    t2.cell(2, 0).merge(t2.cell(4, 0)) # Merge 1
    t2.cell(8, 0).merge(t2.cell(10, 0)) # Merge 5
    
    for row in t2.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=100, bottom=100, left=120, right=120)
            
    # Bottom notice text
    notice_p = doc.add_paragraph()
    notice_p.paragraph_format.space_before = Pt(8)
    notice_p.paragraph_format.space_after = Pt(12)
    notice_run = notice_p.add_run("※ 개인정보처리방침 확인 방법 : 사이트 하단 개인정보처리방침 또는 개인정보처리방침 첨부파일 참고")
    notice_run.font.size = Pt(9.5)
    notice_run.bold = True
    notice_run.font.color.rgb = RGBColor(15, 23, 42)
    
    # 3. 작성일 및 문의처
    h3 = doc.add_paragraph()
    style_heading(h3, "□ 작성일 및 문의처", 13)
    
    t3 = doc.add_table(rows=2, cols=2)
    t3.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t3)
    
    t3.cell(0, 0).paragraphs[0].text = "작성일"
    t3.cell(0, 1).paragraphs[0].text = "2026. 2. 26."
    t3.cell(1, 0).paragraphs[0].text = "문의처"
    t3.cell(1, 1).paragraphs[0].text = "(전화) 02-2212-1485(교무실)  (이메일) contact@ethics-guide.org"
    
    for row in t3.rows:
        for idx, cell in enumerate(row.cells):
            set_cell_margins(cell, top=120, bottom=120, left=150, right=150)
            if idx == 0:
                set_cell_background(cell, "F1F5F9")
                cell.paragraphs[0].runs[0].bold = True
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                
    doc.save("에듀집 탑재용 체크리스트_윤리게이트.docx")
    print("에듀집 탑재용 체크리스트_윤리게이트.docx 생성 완료")

if __name__ == "__main__":
    create_school_checklist()
    create_eduzip_checklist()
