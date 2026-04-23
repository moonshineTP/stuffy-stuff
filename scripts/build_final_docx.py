import re
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
import sys

# Đảm bảo in console tiếng Việt không bị lỗi encoding
sys.stdout.reconfigure(encoding='utf-8')

def set_margins(doc):
    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(3)
        section.right_margin = Cm(2)

def set_font(run, bold=False, italic=False, size=14):
    run.font.name = 'Times New Roman'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic

def add_paragraph_with_formatting(doc, text, style_type="normal"):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.5
    
    if style_type == "title":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(text.replace('# ', '').upper())
        set_font(run, bold=True, size=16)
    elif style_type == "heading":
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = p.add_run(text.replace('## ', ''))
        set_font(run, bold=True, size=14)
    elif style_type == "italic_centered":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        text = text.strip('*')
        run = p.add_run(text)
        set_font(run, italic=True)
    elif style_type == "sapo":
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        text = text.strip('*')
        run = p.add_run(text)
        set_font(run, italic=True, bold=True)
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.first_line_indent = Cm(1.27) # Thụt lề dòng đầu tiêu chuẩn
        
        # Xử lý in đậm trong markdown (**text**)
        parts = re.split(r'(\*\*.*?\*\*)', text)
        for part in parts:
            if part.startswith('**') and part.endswith('**'):
                run = p.add_run(part[2:-2])
                set_font(run, bold=True)
            else:
                run = p.add_run(part)
                set_font(run)

def build_docx():
    doc = Document()
    set_margins(doc)
    
    with open('Noi_dung_Bao_dien_tu.md', 'r', encoding='utf-8') as f:
        lines = f.readlines()
        
    for line in lines:
        line = line.strip()
        if not line:
            continue
            
        if line.startswith('---'):
            continue
            
        if line.startswith('# '):
            add_paragraph_with_formatting(doc, line, "title")
            
        elif line.startswith('## '):
            add_paragraph_with_formatting(doc, line, "heading")
            
        elif line.startswith('![') and '](' in line:
            # Parse cấu trúc ảnh markdown: ![caption](path)
            match = re.search(r'!\[(.*?)\]\((.*?)\)', line)
            if match:
                caption = match.group(1)
                img_path = match.group(2)
                try:
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    run = p.add_run()
                    run.add_picture(img_path, width=Cm(15)) # Resize ảnh vừa trang
                    
                    # Thêm chú thích ảnh
                    p_cap = doc.add_paragraph()
                    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_cap.paragraph_format.space_after = Pt(12)
                    run_cap = p_cap.add_run(caption)
                    set_font(run_cap, italic=True)
                except Exception as e:
                    print(f"Lỗi chèn ảnh {img_path}: {e}")
        elif line.startswith('*Thể loại'):
            add_paragraph_with_formatting(doc, line, "italic_centered")
        elif line.startswith('*Sự bùng nổ'):
            add_paragraph_with_formatting(doc, line, "sapo")
        else:
            add_paragraph_with_formatting(doc, line, "normal")
            
    # Phần thông tin tác giả (Quy định chấm kín)
    doc.add_page_break()
    p_info = doc.add_paragraph()
    p_info.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_info = p_info.add_run("THÔNG TIN TÁC GIẢ\n(Phần này được chấm kín, sẽ cắt phách trước khi chấm)")
    set_font(run_info, bold=True, size=14)
    
    info_text = "\nHọ và tên: ............................................................................\nNăm sinh: ............................................................................\nĐơn vị công tác/Học tập: .............................................................\nChức vụ: ............................................................................\nSố điện thoại: .......................................................................\nEmail: ...............................................................................\n"
    
    p_details = doc.add_paragraph()
    p_details.paragraph_format.line_spacing = 2.0
    run_details = p_details.add_run(info_text)
    set_font(run_details)
    
    doc.save('final.docx')
    print("Đã biên dịch thành công toàn bộ nội dung sang file final.docx!")

if __name__ == '__main__':
    build_docx()
