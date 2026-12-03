import os
import fitz  # PyMuPDF
from docx import Document
from PIL import Image
import io

# Đường dẫn thư mục gốc
BASE_DIR = r"C:\Users\lebin\Downloads\Portfolio_DamKhanhChi_11.36"
IMG_DIR = os.path.join(BASE_DIR, "assets", "img")
os.makedirs(IMG_DIR, exist_ok=True)

def extract_docx_images(docx_path, prefix):
    """Trích xuất ảnh từ file .docx"""
    if not os.path.exists(docx_path):
        print(f"Không tìm thấy file: {docx_path}")
        return
    
    doc = Document(docx_path)
    img_count = 1
    
    # Duyệt qua các relationship trong document để tìm ảnh
    for rel in doc.part.rels.values():
        if "image" in rel.target_ref:
            img_data = rel.target_part.blob
            img_ext = os.path.splitext(rel.target_ref)[1].lower()
            if img_ext not in ['.png', '.jpg', '.jpeg', '.gif', '.bmp']:
                img_ext = '.png' # default
            
            # Lưu ảnh với tên định dạng: prefix_h{count}.png
            # Chuyển đổi sang PNG để đồng nhất nếu cần, hoặc giữ nguyên extension
            out_path = os.path.join(IMG_DIR, f"{prefix}_h{img_count}{img_ext}")
            
            with open(out_path, "wb") as f:
                f.write(img_data)
            
            print(f"Đã trích xuất: {out_path}")
            img_count += 1

def extract_pdf_images(pdf_path, prefix):
    """Trích xuất ảnh từ file .pdf"""
    if not os.path.exists(pdf_path):
        print(f"Không tìm thấy file: {pdf_path}")
        return
        
    doc = fitz.open(pdf_path)
    img_count = 1
    
    for page_index in range(len(doc)):
        page = doc[page_index]
        image_list = page.get_images(full=True)
        
        for img_index, img in enumerate(image_list, start=1):
            xref = img[0]
            base_image = doc.extract_image(xref)
            image_bytes = base_image["image"]
            image_ext = base_image["ext"]
            
            if image_ext not in ['png', 'jpg', 'jpeg', 'gif', 'bmp']:
                image_ext = 'png'
                
            out_path = os.path.join(IMG_DIR, f"{prefix}_h{img_count}.{image_ext}")
            
            with open(out_path, "wb") as f:
                f.write(image_bytes)
            
            print(f"Đã trích xuất: {out_path}")
            img_count += 1
            
    doc.close()

if __name__ == "__main__":
    # Xử lý Bài 2 (Docx) - Nếu có ảnh trong bài 2
    # Dựa trên code bai-2.html chưa thấy thẻ img, nhưng cứ thử extract xem sao
    # extract_docx_images(os.path.join(BASE_DIR, "Bài 2.docx"), "bai2") 
    
    # Xử lý Bài 3 (Docx) - Code html đang trỏ tới bai3_h1.png, bai3_h2.png, bai3_h3.png
    extract_docx_images(os.path.join(BASE_DIR, "Bài 3.docx"), "bai3")
    
    # Xử lý Bài 4 (PDF)
    extract_pdf_images(os.path.join(BASE_DIR, "Bài 4.pdf"), "bai4")
    
    # Xử lý Bài 5 (PDF) - Code html trỏ tới bai5_h1.png ... bai5_h6.png
    extract_pdf_images(os.path.join(BASE_DIR, "Bài 5.pdf"), "bai5")
    
    print("Hoàn tất trích xuất ảnh.")
