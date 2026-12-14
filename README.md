# Điền bệnh án ngoại trú

Ứng dụng Angular + Spring Boot đọc danh sách bệnh nhân từ `.xlsx`, `.csv` hoặc `.json`, cho chọn người bệnh, bổ sung thông tin và tải bệnh án `.docx` đã điền. Mẫu Word không nằm trong GitHub hay Docker image. Mỗi lần tải lên, nội dung mẫu được lưu thành một phiên bản mới trong bảng `DOCUMENT` của PostgreSQL dùng chung với `analyze-project`. Dữ liệu bệnh nhân chỉ được xử lý trong bộ nhớ và không lưu vào bảng này.

## Dữ liệu và mẫu Word

Nút **Kiểm thử** tạo DOCX bằng API /api/generate và dựng bản xem ngay trên trình duyệt bằng docx-preview, trong iframe sandbox. Không chuyển PDF, không gửi file đến dịch vụ xem tài liệu bên ngoài, không cần LibreOffice hay Microsoft Word trên máy chủ. Docker đã bỏ bước cài LibreOffice. Bản xem bao gồm toàn bộ nội dung; bố cục, hộp văn bản nổi và ngắt trang có thể khác Word. Nút tải trong hộp thoại dùng đúng file DOCX đã xem; nút tải trực tiếp vẫn hoạt động độc lập.

Trình duyệt giữ tối đa 3 DOCX vừa kiểm thử (tổng tối đa 8 MiB), tái sử dụng trong 5 phút khi mẫu và dữ liệu không đổi. Cache chỉ nằm trong bộ nhớ, bị xóa khi tải danh sách/mẫu mới hoặc đóng ứng dụng. Docker dùng BuildKit cache mount cho npm và Maven để tái sử dụng gói tải về giữa các lần build khi builder hỗ trợ cache.

Dòng đầu trong Excel/CSV là tên cột, mỗi dòng sau là một bệnh nhân. JSON chấp nhận một object hoặc mảng object. Tên cột tiếng Việt như `Họ và tên`, `Ngày sinh`, `Chẩn đoán ban đầu` được chuẩn hóa thành mã trường.

Với mẫu Word mới, đặt mã trường như `{{ho_ten}}`, `{{ngay_sinh}}`, `{{chan_doan_ban_dau}}` tại vị trí cần điền. Ứng dụng đọc mã trường trực tiếp từ mẫu, hiển thị tổng số trường và tạo bảng đối chiếu giá trị từ danh sách với giá trị sẽ điền. Người dùng có thể sửa từng giá trị trước khi tải `.docx`. Mẫu v6 gốc không có mã trường nên backend tìm nhãn và dấu chấm có sẵn để điền. Một số ô vuông, ngày tách thành từng phần và các khoảng trống không có nhãn rõ ràng cần kiểm tra trong file tải về. Để điền đáng tin cậy, hãy chuyển các vị trí quan trọng của mẫu mới sang mã trường.

