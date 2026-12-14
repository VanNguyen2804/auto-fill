# Điền bệnh án ngoại trú

Ứng dụng Angular + Spring Boot đọc danh sách bệnh nhân từ `.xlsx`, `.csv` hoặc `.json`, cho chọn người bệnh, bổ sung thông tin và tải bệnh án `.docx` đã điền. Mẫu Word không nằm trong GitHub hay Docker image. Mỗi lần tải lên, nội dung mẫu được lưu thành một phiên bản mới trong bảng `DOCUMENT` của PostgreSQL dùng chung với `analyze-project`. Dữ liệu bệnh nhân chỉ được xử lý trong bộ nhớ và không lưu vào bảng này.

## Dữ liệu và mẫu Word

Nút **Kiểm thử** mở bản xem toàn bộ bệnh án đã điền trong hộp thoại, không bắt buộc trước khi tải Word. Bản xem được chuyển sang PDF trên máy chủ; nút tải trong hộp thoại dùng đúng file DOCX đã tạo. Khi đổi mẫu, bệnh nhân hoặc sửa dữ liệu, bản xem cũ được xóa và lần kiểm thử tiếp theo sẽ tạo lại.

Docker đã cài LibreOffice để chuyển PDF. Khi chạy backend trực tiếp trên Linux/macOS, cài LibreOffice và bảo đảm `soffice` có trong PATH, hoặc đặt `preview.office-executable` thành đường dẫn tới chương trình. Trên Windows, mặc định dùng Microsoft Word đã cài; để dùng LibreOffice, cấu hình đường dẫn đầy đủ tới `soffice.com`. Chuyển đổi có giới hạn 60 giây, file tạm được xóa sau khi hoàn tất. Font có trên máy chủ ảnh hưởng tới cách hiển thị PDF; cài Times New Roman trên máy chủ nếu cần khớp font với Word.

Dòng đầu trong Excel/CSV là tên cột, mỗi dòng sau là một bệnh nhân. JSON chấp nhận một object hoặc mảng object. Tên cột tiếng Việt như `Họ và tên`, `Ngày sinh`, `Chẩn đoán ban đầu` được chuẩn hóa thành mã trường.

Với mẫu Word mới, đặt mã trường như `{{ho_ten}}`, `{{ngay_sinh}}`, `{{chan_doan_ban_dau}}` tại vị trí cần điền. Ứng dụng đọc mã trường trực tiếp từ mẫu, hiển thị tổng số trường và tạo bảng đối chiếu giá trị từ danh sách với giá trị sẽ điền. Người dùng có thể sửa từng giá trị trước khi tải `.docx`. Mẫu v6 gốc không có mã trường nên backend tìm nhãn và dấu chấm có sẵn để điền. Một số ô vuông, ngày tách thành từng phần và các khoảng trống không có nhãn rõ ràng cần kiểm tra trong file tải về. Để điền đáng tin cậy, hãy chuyển các vị trí quan trọng của mẫu mới sang mã trường.

