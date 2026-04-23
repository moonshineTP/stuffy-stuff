import re

def count_words(filepath):
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            text = f.read()
            
        # Xóa các thẻ markdown chèn ảnh để không đếm link ảnh vào số từ
        text = re.sub(r'!\[.*?\]\(.*?\)', '', text)
        
        # Xóa các ký tự đặc biệt không phải là chữ
        text = re.sub(r'[^\w\s]', ' ', text, flags=re.UNICODE)
        
        # Tách từ và đếm
        words = text.split()
        return len(words)
    except Exception as e:
        return str(e)

if __name__ == "__main__":
    filepath = "specs/Noi_dung_Bao_dien_tu.md"
    count = count_words(filepath)
    print(f"Số từ trong bài viết: {count} từ.")
