# DT Studio — Công cụ lọc CO, tách PDF & tạo DT.txt

Công cụ web nội bộ (Python + Vanilla JS) hỗ trợ xử lý dữ liệu đơn hàng Columbia:

- **Đọc đa định dạng bảng:** `.csv` (tự nhận diện UTF-16 / UTF-8 / GB18030, tự đoán dấu phân cách), `.xlsx`, `.xls`.
- **Lọc trùng tự động theo toàn bộ cột nội dung tem:** Tự đọc tiêu đề cột theo từng file, tự động loại trừ các cột không dùng để gộp (`底图名称`, `参考数`, `PC`, `工单号`), hỗ trợ bật/tắt linh hoạt từng cột.
- **Sắp xếp & nhân bản tự động:** Chọn mã CO nhỏ nhất làm đại diện mỗi nhóm, cộng dồn `参考数`, tính số bản lặp theo ngưỡng (mặc định `8000`).
- **Tách PDF & xuất kết quả:** Tách từng trang PDF bằng PyMuPDF vào thư mục `DT/`, tạo file `DT.txt` (CRLF), tải gói nén `<CO đầu tiên>.zip` hoặc lưu trực tiếp ra thư mục trên máy.
- **Trang hướng dẫn tích hợp:** Có sẵn tại `/guide` (hỗ trợ Dark / Light mode).

## Cài đặt

Yêu cầu Python 3.9+ và cài thư viện:

```bash
pip install -r requirements.txt
```

*(Nếu cần đọc file `.xls` đời cũ, cài thêm `pip install pandas xlrd`.)*

## Khởi chạy

- **Cách 1 (Windows):** Nhấp đúp vào `start_web.bat`.
- **Cách 2 (Terminal):**
  ```bash
  python server.py 8765
  ```

Mở trình duyệt tại:
- Công cụ chính: `http://127.0.0.1:8765`
- Trang hướng dẫn: `http://127.0.0.1:8765/guide`
