# Tách Quyết Định DOCX Theo Ấp

Công cụ tách file Word (`.docx`) trộn thư (Mail Merge) gồm nhiều quyết định thành **mỗi file 1 trang**, tự động **phân loại thư mục theo từng ấp** và **đặt tên file theo `<Số QĐ>_<Họ và tên>.docx`**, giữ nguyên **100% định dạng gốc** (bảng biểu, căn lề, font chữ, chữ ký).

🌐 **Dùng trực tiếp trên trình duyệt (không cần cài đặt):**  
👉 **https://phuocvinh308.github.io/tach-quyet-dinh-docx/**

---

## Tính năng nổi bật

- **🔒 Bảo mật tuyệt đối (100% Client-Side):** Bản Web App xử lý hoàn toàn trên trình duyệt của người dùng bằng JavaScript (`JSZip` + `DOMParser`). Không gửi bất kỳ file hay thông tin cá nhân (CCCD, họ tên, ngày sinh) nào lên máy chủ.
- **📐 Giữ nguyên 100% định dạng Word gốc:** Tách trực tiếp ở mức cấu trúc XML (`word/document.xml`) theo từng section, giữ nguyên bảng biểu, font chữ, căn lề, kích thước trang.
- **📁 Tự động gom thư mục theo ấp:** Nhận diện tự động tên ấp (`cư ngụ tại ấp ...`) và chuẩn hóa Unicode tiếng Việt (NFC).
- **🏷️ Đặt tên file linh hoạt:** Hỗ trợ các mẫu `{Số QĐ}_{Họ và tên}`, `{Số QĐ} _ {Họ và tên}`, `{Số QĐ} - {Họ và tên}`, `{Họ và tên}`, hoặc tự động đánh số QĐ nếu file gốc để trống số.
- **👀 Xem trước & tìm kiếm:** Hiển thị bảng thống kê số lượng theo từng ấp và danh sách file chi tiết trước khi tải xuống file `.zip`.
- **💻 Kèm bản Python CLI:** Dành cho nhu cầu chạy hàng loạt trên máy tính (`python/split_docx.py`).

---

## Cách sử dụng

### Cách 1: Dùng trực tiếp trên Web (Khuyên dùng)
1. Mở trang web: **https://phuocvinh308.github.io/tach-quyet-dinh-docx/**
2. Kéo thả 1 hoặc nhiều file `.docx` (đã trộn thư) vào khung tải lên.
3. Chọn mẫu tên file và cách chia thư mục (mặc định: theo từng ấp, tên file `{Số QĐ}_{Họ và tên}.docx`).
4. Bấm **Phân tích & Xem trước** để kiểm tra thống kê theo từng ấp.
5. Bấm **Tải về file ZIP** để nhận toàn bộ kết quả.

### Cách 2: Chạy bằng Python CLI
```bash
pip install -r python/requirements.txt

# Tách cơ bản
python3 python/split_docx.py "Quyet_dinh.docx" -o "./ket_qua"

# Tách + tự đánh số QĐ bắt đầu từ 3246 (nếu file gốc trống số) + nén ZIP
python3 python/split_docx.py "Quyet_dinh.docx" -o "./ket_qua" --auto-number-start 3246 --zip
```

---

## Giấy phép

Phát hành theo giấy phép [MIT](LICENSE).
