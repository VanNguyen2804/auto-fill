# Cloudflare frontend, Render backend

Cập nhật 13/12/2026. Mỗi dự án dùng một Cloudflare Worker để phục vụ Angular và chuyển `/api/*` đến Spring Boot đang chạy trên Render. PostgreSQL và các tác vụ nền tiếp tục do backend Render quản lý. Gắn domain Cloudflare **không loại bỏ thời gian chờ khởi động** của Web Service Render Free.

| Dự án | Worker | Render API hiện được cấu hình |
| --- | --- | --- |
| auto-fill | `auto-fill` | `https://auto-fill-medical-record.onrender.com` |
| analyze-project | `analyze-project` | `https://analyze-project.onrender.com` |

Mỗi repo có `wrangler.jsonc` ở root và `cloudflare/worker.js`. File Wrangler trỏ tới thư mục Angular sau build; Worker chuyển request `/api/*` cùng đường dẫn, query, method và body sang Render. Hai URL Render trong bảng là giá trị `vars.API_ORIGIN`; nếu Dashboard Render cấp URL khác, sửa `API_ORIGIN` trong **đúng repo** rồi deploy lại. Không thêm `/api` vào `API_ORIGIN`.

## Thiết lập trong Cloudflare Dashboard

Ở **Workers & Pages → Worker → Settings → Build configuration** của từng dự án:

| Ô | auto-fill | analyze-project |
| --- | --- | --- |
| Git repository | `VanNguyen2804/auto-fill` | `VanNguyen2804/analyze-project` |
| Root directory | Để trống: root repo | Để trống: root repo |
| Build command | Để trống | Để trống |
| Deploy command | `npm --prefix frontend ci && npm --prefix frontend run build && npx wrangler deploy` | `npm --prefix frontend ci && npm --prefix frontend run build && npx wrangler deploy` |

Build và deploy trong **cùng một lệnh** để Wrangler thấy `frontend/dist/...` sau khi Angular build. `auto-fill` dùng `frontend/dist/auto-fill`; `analyze-project` dùng `frontend/dist/analyzeproject`. Không thêm `--assets` vào deploy command vì đường dẫn đã ở `wrangler.jsonc`. Nếu Cloudflare yêu cầu Node version cho analyze-project, chọn Node 24.15.0 trở lên (hoặc 22.22.3 trở lên).

Xóa các biến database đã từng đặt dưới **Worker Variables and Secrets** của Cloudflare (`SPRING_DATASOURCE_URL`, `SPRING_DATASOURCE_USERNAME`, `SPRING_DATASOURCE_PASSWORD`): frontend Worker không cần chúng. Giữ chúng trên **Render Web Service**. Nếu từng điền mật khẩu ở dạng Variable và log build đã hiển thị giá trị, đổi mật khẩu database và cập nhật Render. Không đưa URL chứa mật khẩu vào `API_ORIGIN`.

`analyze-project` dùng `frontend/src/assets/app-config.js` với `apiUrl: ""` để frontend gọi `/api/*` cùng domain. Nếu trước đây đã đặt biến build `API_BASE_URL` để trỏ thẳng Render, Build command ở trên dùng `npm run build` và không chạy `build:render`, nên file runtime config vẫn giữ giá trị cùng origin.

## Kiểm tra sau deploy

1. Mở URL `*.workers.dev` của mỗi Worker. `auto-fill` hiển thị giao diện; `analyze-project/landing` và các đường dẫn Angular khác phải mở/refresh được.
2. Mở `<worker-url>/api/health`. Kết quả phải là JSON từ Render, không phải `index.html`. Request đầu có thể chờ Render Free thức dậy.
3. Trong DevTools → Network, các request `/api/*` phải gọi cùng domain Cloudflare, nhận JSON hoặc file từ Render; không có lỗi CORS.
4. Với auto-fill, thử upload danh sách, upload mẫu Word và tải DOCX. Với analyze-project, thử trang đọc dữ liệu và một thao tác ghi hợp lệ.
5. Chỉ sau khi cả giao diện và API hoạt động mới thêm domain riêng trong tab **Domains** của Worker.

Nếu `/api/health` trả 404, kiểm tra URL thật của Render trong Dashboard và sửa `vars.API_ORIGIN`. Nếu trả HTML của Angular, kiểm tra `assets.run_worker_first` trong `wrangler.jsonc` và xác nhận code mới đã được deploy. Nếu timeout, kiểm tra backend Render và log của Web Service.

## Nguồn chính thức

- [Cloudflare Worker Static Assets và SPA routing](https://developers.cloudflare.com/workers/static-assets/routing/single-page-application/)
- [Cloudflare Workers Builds configuration](https://developers.cloudflare.com/workers/ci-cd/builds/configuration/)
- [Cloudflare Worker proxy example](https://developers.cloudflare.com/workers/examples/cors-header-proxy/)
