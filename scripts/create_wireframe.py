import docx
from docx.shared import Pt, Cm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os

def create_wireframe():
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
    
    # Tiêu đề
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_title = p_title.add_run('NHẬN DIỆN "CHỦ NGHĨA PHONG KIẾN CÔNG NGHỆ" VÀ BÀI TOÁN BẢO VỆ NỀN TẢNG TƯ TƯỞNG CỦA ĐẢNG TRONG KỶ NGUYÊN SỐ')
    run_title.bold = True
    
    # Ghi chú thể loại
    p_cat = doc.add_paragraph()
    p_cat.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_cat = p_cat.add_run('Thể loại bài viết: Báo điện tử')
    
    # Sapo
    p_sapo = doc.add_paragraph()
    p_sapo.paragraph_format.line_spacing = 1.5
    run_sapo = p_sapo.add_run('Sự bùng nổ của kỷ nguyên số không chỉ làm thay đổi phương thức sản xuất mà còn khai sinh một hình thái bóc lột mới: Chủ nghĩa tư bản kỹ thuật số. Khi các tập đoàn Big Tech hành xử như những "lãnh chúa phong kiến số", việc nhận diện và đấu tranh bảo vệ nền tảng tư tưởng trở nên cấp thiết hơn bao giờ hết.')
    run_sapo.italic = True
    
    # Heading 1
    p_h1 = doc.add_paragraph()
    p_h1.paragraph_format.line_spacing = 1.5
    p_h1.paragraph_format.space_before = Pt(12)
    run_h1 = p_h1.add_run('1. Sự chuyển dịch từ Tư bản truyền thống sang Phong kiến công nghệ')
    run_h1.bold = True
    
    # Body text 1
    p_b1 = doc.add_paragraph()
    p_b1.paragraph_format.line_spacing = 1.5
    p_b1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_b1.add_run('[VĂN BẢN CHỖ TRỐNG - THAY THẾ BẰNG LUẬN ĐIỂM CỦA BẠN] Khác với chủ nghĩa tư bản truyền thống tích lũy đất đai và máy móc, chủ nghĩa tư bản kỹ thuật số tích lũy dữ liệu. Dữ liệu trở thành nguồn tài nguyên cốt lõi. Trong bối cảnh đó, các tập đoàn công nghệ lớn (Big Tech) không chỉ tạo ra lợi nhuận thông qua cạnh tranh thị trường mà tiến tới việc thâu tóm các "bờ cõi số" (nền tảng số).')
    
    # Chèn ảnh
    image_path = r"C:\Users\admin\.gemini\antigravity\brain\63539cff-29e9-4610-925a-7d4f13d4020e\technofeudalism_placeholder_1776936365316.png"
    if os.path.exists(image_path):
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_img = p_img.add_run()
        run_img.add_picture(image_path, width=Cm(14))
        
        # Chú thích ảnh
        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_cap = p_cap.add_run('Ảnh 1: Minh họa về sự trỗi dậy của Chủ nghĩa tư bản số và mạng lưới kiểm soát dữ liệu (Nguồn ảnh: Minh họa giả định)')
        run_cap.italic = True
        run_cap.font.size = Pt(12)
    
    # Heading 2
    p_h2 = doc.add_paragraph()
    p_h2.paragraph_format.line_spacing = 1.5
    p_h2.paragraph_format.space_before = Pt(12)
    run_h2 = p_h2.add_run('2. Thách thức đối với công tác bảo vệ nền tảng tư tưởng')
    run_h2.bold = True
    
    # Body text 2
    p_b2 = doc.add_paragraph()
    p_b2.paragraph_format.line_spacing = 1.5
    p_b2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_b2.add_run('[VĂN BẢN CHỖ TRỐNG - THAY THẾ BẰNG LUẬN ĐIỂM CỦA BẠN] Các thế lực thù địch thường sử dụng luận điệu "trung lập công nghệ" để che đậy bản chất thao túng thuật toán. Mạng xã hội với "bong bóng bộ lọc" (filter bubble) dễ dàng phân phối các thông tin độc hại, sai lệch nhằm làm suy giảm niềm tin của quần chúng nhân dân. Đây là hình thức diễn biến hòa bình tinh vi trong không gian mạng.')
    
    # Thông tin tác giả (Tách trang mới theo quy định)
    doc.add_page_break()
    p_info_title = doc.add_paragraph()
    p_info_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_info_title = p_info_title.add_run('THÔNG TIN TÁC GIẢ')
    run_info_title.bold = True
    
    p_info = doc.add_paragraph()
    p_info.paragraph_format.line_spacing = 1.5
    p_info.add_run('Họ và tên: [Điền họ và tên]\nNăm sinh: [Điền năm sinh]\nBút danh (nếu có): [Điền bút danh]\nChức danh khoa học, chức vụ: [Điền chức danh, chức vụ]\nĐơn vị công tác: [Điền đơn vị công tác]\nĐịa chỉ liên hệ: [Điền địa chỉ]\nSố điện thoại: [Điền số điện thoại]\nEmail: [Điền email]\nSố Căn cước công dân: [Điền số CCCD]\nSố tài khoản cá nhân, ngân hàng: [Điền STK]')
    
    # Lưu file
    doc.save('templates/Wireframe_BaoDienTu.docx')
    print("Đã tạo thành công Wireframe_BaoDienTu.docx")

if __name__ == '__main__':
    create_wireframe()
