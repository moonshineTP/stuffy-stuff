import docx
from docx.shared import Pt, Cm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

def create_template():
    # Tạo document mới
    doc = docx.Document()
    
    # Thiết lập kích thước khổ giấy A4
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    
    # Thiết lập căn lề: Trái 3cm, Phải 2cm, Trên 2.5cm, Dưới 2.5cm
    section.left_margin = Cm(3.0)
    section.right_margin = Cm(2.0)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    
    # Cài đặt font mặc định là Times New Roman, cỡ 14
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Times New Roman'
    font.size = Pt(14)
    
    # Đoạn 1: Tiêu đề bài viết (Viết HOA, In đậm)
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_title = p_title.add_run('TÊN BÀI VIẾT BÁO ĐIỆN TỬ (VIẾT HOA IN ĐẬM)')
    run_title.bold = True
    
    # Đoạn 2: Ghi chú thể loại
    p_category = doc.add_paragraph()
    p_category.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_cat = p_category.add_run('Thể loại bài viết: Báo điện tử')
    
    # Đoạn 3: Sapo (In nghiêng, tối đa 60 từ)
    p_sapo = doc.add_paragraph()
    p_sapo.paragraph_format.line_spacing = 1.5
    run_sapo = p_sapo.add_run('Sapo bài viết: Đây là đoạn tóm tắt mở đầu, bắt buộc phải in nghiêng và không được vượt quá 60 từ. Viết sao cho thật thu hút, gợi mở vấn đề và bao quát được nội dung bài viết...')
    run_sapo.italic = True
    
    # Đoạn 4: Nội dung chính
    p_body_title = doc.add_paragraph()
    p_body_title.paragraph_format.line_spacing = 1.5
    run_body_title = p_body_title.add_run('1. Tiểu mục đầu tiên của bài viết (Heading 1)')
    run_body_title.bold = True
    
    p_body = doc.add_paragraph()
    p_body.paragraph_format.line_spacing = 1.5
    p_body.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_body.add_run('Đây là phần nội dung chính của bài viết. Toàn bộ phần này và các đoạn văn khác đều được cài đặt tự động với Font Times New Roman, cỡ 14, giãn cách dòng (line spacing) 1.5. Bạn chỉ cần gõ nội dung vào đây. Bạn cũng có thể chèn trực tiếp hình ảnh vào các đoạn văn.')
    
    # Lưu file
    doc.save('templates/Template_BaoDienTu.docx')
    print("Đã tạo thành công Template_BaoDienTu.docx")

if __name__ == '__main__':
    create_template()
