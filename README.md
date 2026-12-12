# Điền bệnh án ngoại trú

Ứng dụng Angular + Spring Boot đọc danh sách bệnh nhân từ `.xlsx`, `.csv` hoặc `.json`, cho chọn người bệnh, bổ sung thông tin và tải bệnh án `.docx` đã điền. Mẫu Word không nằm trong GitHub hay Docker image. Mỗi lần tải lên, nội dung mẫu được lưu thành một phiên bản mới trong bảng `DOCUMENT` của PostgreSQL dùng chung với `analyze-project`. Dữ liệu bệnh nhân chỉ được xử lý trong bộ nhớ và không lưu vào bảng này.

## Chạy tại máy

Cần Java 17, Maven, Node.js 20, npm và PostgreSQL. Đặt `SPRING_DATASOURCE_URL`, `SPRING_DATASOURCE_USERNAME`, `SPRING_DATASOURCE_PASSWORD` trỏ đến cùng database mà `analyze-project` đang dùng. Chạy `mvn spring-boot:run` trong `backend`, rồi `npm ci` và `npm start` trong `frontend`. Mở `http://localhost:4200`. Angular chuyển tiếp `/api` đến Spring Boot qua `proxy.conf.json`.

Backend tự tạo bảng `document` nếu chưa tồn tại. Bảng có `id`, `file_name`, `version`, `content` (`BYTEA`) và `created_at`; mỗi tên file có phiên bản tăng dần. Mỗi lần upload đều tạo một bản ghi mới, kể cả khi tên file và nội dung giống phiên bản trước. Ứng dụng không sửa bảng hay Flyway history của `analyze-project`.

## Dữ liệu và mẫu Word

Dòng đầu trong Excel/CSV là tên cột, mỗi dòng sau là một bệnh nhân. JSON chấp nhận một object hoặc mảng object. Tên cột tiếng Việt như `Họ và tên`, `Ngày sinh`, `Chẩn đoán ban đầu` được chuẩn hóa thành mã trường.

Với mẫu Word mới, đặt mã trường như `{{ho_ten}}`, `{{ngay_sinh}}`, `{{chan_doan_ban_dau}}` tại vị trí cần điền. Ứng dụng đọc mã trường trực tiếp từ mẫu, hiển thị tổng số trường và tạo bảng đối chiếu giá trị từ danh sách với giá trị sẽ điền. Người dùng có thể sửa từng giá trị trước khi tải `.docx`. Mẫu v6 gốc không có mã trường nên backend tìm nhãn và dấu chấm có sẵn để điền. Một số ô vuông, ngày tách thành từng phần và các khoảng trống không có nhãn rõ ràng cần kiểm tra trong file tải về. Để điền đáng tin cậy, hãy chuyển các vị trí quan trọng của mẫu mới sang mã trường.

`.gitignore` và `.dockerignore` bỏ qua mọi file `.docx`. Nếu một mẫu Word từng được commit hoặc push trong tương lai, chỉ thêm quy tắc bỏ qua sẽ không xóa nó khỏi lịch sử Git; cần xử lý lịch sử riêng.

## Build và Render

Chạy `npm run build` trong `frontend` và `mvn clean install` trong `backend`. `render.yaml` tạo một Docker Web Service. Điền ba biến `SPRING_DATASOURCE_*` trên Render bằng thông tin của database đang dùng cho `analyze-project`. Dockerfile build Angular, đưa kết quả vào Spring Boot static resources rồi chạy JAR trên cổng `PORT`. Health check là `/api/health`.
