import streamlit as st
from docx import Document
import io

# Hàm xử lý điền dữ liệu và trả về file Word dạng dữ liệu byte (để tải về từ web)
def xuat_van_ban(trich_yeu, ngay_ky, kinh_gui, noi_dung_chinh, nguoi_ky):
    doc = Document("MauCongVan.docx")
    
    du_lieu_thay_the = {
        "{{trich_yeu}}": trich_yeu,
        "{{ngay_ky}}": ngay_ky,
        "{{kinh_gui}}": kinh_gui,
        "{{noi_dung_chinh}}": noi_dung_chinh,
        "{{nguoi_ky}}": nguoi_ky
    }
    
    # Duyệt quét thay thế chữ trong văn bản chính
    for p in doc.paragraphs:
        for key, value in du_lieu_thay_the.items():
            if key in p.text:
                p.text = p.text.replace(key, value)
                
    # Duyệt quét thay thế chữ trong bảng biểu (Phần Người ký)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for key, value in du_lieu_thay_the.items():
                        if key in p.text:
                            p.text = p.text.replace(key, value)
                            
    # Lưu file vào bộ nhớ đệm thay vì lưu ổ cứng máy chủ
    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio

# --- GIAO DIỆN TRANG WEB (STREAMLIT) ---
st.set_page_config(page_title="Xuất Công Văn Tự Động", page_icon="📝", layout="centered")

st.title("📝 HỆ THỐNG XUẤT CÔNG VĂN TỰ ĐỘNG")
st.write("Điền thông tin vào form dưới đây để tự động tạo file Word Công văn chuẩn định dạng.")

# Tạo các ô nhập liệu trên giao diện web
trich_yeu = st.text_input("Trích yếu nội dung:", placeholder="Ví dụ: V/v cấp phép an toàn thực phẩm")
ngay_ky = st.text_input("Ngày ký văn bản:", value="ngày 13 tháng 06 năm 2026")
kinh_gui = st.text_input("Kính gửi (Cơ quan):", placeholder="Ví dụ: Ủy ban Nhân dân tỉnh...")
nguoi_ky = st.text_input("Người ký (Họ tên):", placeholder="Ví dụ: Nguyễn Văn A")
noi_dung_chinh = st.text_area("Nội dung chính:", height=200, placeholder="Nhập toàn bộ nội dung công văn tại đây...")

st.markdown("---")

# Xử lý khi nhấn nút tạo văn bản
if st.button("TẠO VĂN BẢN MẪU", type="primary"):
    if not all([trich_yeu, ngay_ky, kinh_gui, noi_dung_chinh, nguoi_ky]):
        st.error("⚠️ Vui lòng điền đầy đủ tất cả các trường thông tin!")
    else:
        try:
            # Tiến hành tạo file
            file_word = xuat_van_ban(trich_yeu, ngay_ky, kinh_gui, noi_dung_chinh, nguoi_ky)
            
            # Hiện nút bấm Tải file về máy người dùng
            st.success("🎉 Đã tạo văn bản thành công! Bấm nút bên dưới để tải về máy.")
            st.download_button(
                label="📥 TẢI FILE CÔNG VĂN (.DOCX)",
                data=file_word,
                file_name=f"CongVan_XuatBan_{trich_yeu.replace(' ', '_')[:15]}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
        except Exception as e:
            st.error(f"Có lỗi xảy ra: {str(e)}")