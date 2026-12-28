# Công cụ căn chỉnh lệch tem (Độc lập - Chuyền sản xuất)

Ứng dụng Python nhỏ gọn (`tkinter` + `pywin32`), **chạy hoàn toàn độc lập ở bất kỳ thư mục nào** (không phụ thuộc cấu trúc source code MES).

## 1. Tính năng chính
- **Tự quét phôi tem `.btw`** trực tiếp từ thư mục MES đang cài trên máy trạm (`mes_dir` — chỉ cần bấm **Chọn...** 1 lần đầu tiên).
- **Tự sao lưu bản gốc** vào `Master\` khi chỉnh 1 phôi lần đầu (`auto_backup_from_mes: true`), không cần IT copy thủ công.
- **Chỉ dịch chuyển toàn bộ con tem** (Lên / Xuống / Trái / Phải) theo bước `0.1 / 0.5 / 1.0 mm`, giới hạn cứng `±5.0 mm`.
- **Không** mở cửa sổ BarTender, **không** cho sửa font, cỡ chữ, barcode hay độ đậm nhạt.
- **In thử tem mẫu** trước khi bấm **Lưu áp dụng**.
- **Ghi log đầy đủ** vào `logs/offset_history.log` (`thời gian | user | file | old -> new`).

## 2. Lưu ý cho máy in Citizen CL-E730
- CL-E730 có độ phân giải **300 dpi** (1 dot ≈ **0.085 mm**), nên bước nhảy `0.1 mm` (≈ 1 dot) rất sát thực tế căn chỉnh.
- Có thể điền cố định tên máy in Windows vào `printer_name` trong `config.json` (để trống sẽ dùng máy in lưu sẵn trong phôi `.btw`).
- Khi IT cập nhật thiết kế tem mới cho chuyền, cần xóa file cũ tương ứng trong `Master\` để tool tự lấy lại bản gốc mới (hoặc copy bản gốc mới đè vào `Master\`).

## 3. Cài đặt & chạy
```powershell
pip install -r requirements.txt
python app.py
```

## 4. Đóng gói 1 file `.exe` mang đi máy chuyền
```powershell
pip install pyinstaller
pyinstaller --onefile --windowed --name LabelOffsetTool app.py
```
Copy `dist\LabelOffsetTool.exe` và `config.json` vào 1 folder riêng bất kỳ trên máy chuyền (không cần cài Python).
