# Hướng dẫn đưa auto-fill và analyze-project lên Cloudflare

> Cập nhật: 13/12/2026. Hai repository hiện là ứng dụng Angular + Spring Boot dùng chung PostgreSQL. Hướng dẫn này phân biệt rõ phần có thể triển khai ngay với phần phải sửa code và chuyển dữ liệu. Chỉ mua domain hoặc bấm `npx wrangler deploy` không chuyển được Java và PostgreSQL.

## Cấu hình đã thêm vào code

Hai repository hiện có `wrangler.jsonc` ở root và `cloudflare/worker.js`. Mỗi Worker phục vụ Angular và chuyển `/api/*` vào một Spring Boot Container. Dùng **Root directory rỗng** trong Cloudflare Builds (root repository). `auto-fill` và `analyze-project` là hai Worker khác nhau. Các ví dụ cấu hình frontend riêng ở những mục sau chỉ dành cho việc thử giao diện, **không dùng khi triển khai bản gộp**.

| Repo / Worker | Build command trên Cloudflare | Deploy command |
| --- | --- | --- |
| `auto-fill` | `npm --prefix frontend ci && npm --prefix frontend run build` | `npx wrangler deploy` |
| `analyze-project` | `npm --prefix frontend ci && npm --prefix frontend run build` | `npx wrangler deploy` |

Đặt Node phiên bản đáp ứng Angular trong môi trường build (analyze-project cần ít nhất Node 22.22.3 hoặc 24.15.0). Cloudflare Builds phải có khả năng build Docker image. Trước deploy, tạo ba Worker secrets trong **mỗi** Worker: `SPRING_DATASOURCE_URL`, `SPRING_DATASOURCE_USERNAME`, `SPRING_DATASOURCE_PASSWORD`; dùng cùng thông tin PostgreSQL hiện tại. Với analyze-project, `APP_SCHEDULING_ENABLED` mặc định `false` để không chạy trùng lịch với Render. Sau khi ngừng scheduler Render, đổi thành `true` và khởi động lại Container; Cron Trigger trong Worker đánh thức Container mỗi 5 phút. Giữ database ở nhà cung cấp hiện tại cho tới khi hoàn tất migration D1 riêng.

## 1. Kiến trúc đích

Thay `example.com` bằng domain của bạn.

| Địa chỉ | Thành phần | Cloudflare |
| --- | --- | --- |
| `auto.example.com` | Giao diện và API auto-fill | **Một Worker**: Static Assets + Container Spring Boot |
| `analyze.example.com` | Giao diện và API analyze-project | **Một Worker**: Static Assets + Container Spring Boot |

**Một file `wrangler.jsonc` cho FE và BE trong mỗi repository là khả thi.** Cloudflare có [ví dụ chính thức cho frontend tĩnh + container backend](https://developers.cloudflare.com/containers/examples/container-backend/). Worker phục vụ Angular từ `assets.directory` và chuyển `/api/*` tới Container. Hai repository có thể dùng hai file Wrangler tương ứng, mỗi file triển khai một Worker và một Container. File Wrangler là cấu hình; vẫn cần `main` (Worker script định tuyến), Dockerfile và các secret. Một file Wrangler không tự chạy Java hoặc tạo PostgreSQL.

Hai backend đang dùng **cùng một PostgreSQL**. Cloudflare D1 là SQLite, không phải PostgreSQL. Vì vậy có hai mốc hoàn thành:

1. **Bỏ Render cho ứng dụng:** bốn thành phần trên chạy ở Cloudflare; PostgreSQL hiện tại vẫn ở nhà cung cấp database. Cách này giữ được code và dữ liệu hiện có.
2. **Toàn bộ dữ liệu cũng ở Cloudflare:** thay PostgreSQL bằng D1. Đây là dự án sửa backend và di chuyển dữ liệu riêng; **không thực hiện bằng cấu hình Dashboard**. Đừng xóa PostgreSQL trước khi mốc này hoàn tất.

Nếu mục tiêu chính là bỏ thời gian chờ của Render, hoàn tất mốc 1 trước. Container Cloudflare cũng có cold start khi dừng; cần kiểm thử thời gian khởi động Spring Boot và cấu hình vòng đời phù hợp, không hứa rằng mọi request đầu tiên sẽ tức thì.

## 2. Trước khi thay đổi production

- Ghi lại bốn URL đang hoạt động trên Render, domain thật và nơi đặt PostgreSQL. Không chép mật khẩu database vào Git.
- Sao lưu PostgreSQL bằng công cụ của nhà cung cấp hoặc `pg_dump`; kiểm tra có thể khôi phục. `DOCUMENT` chứa mẫu Word của auto-fill; analyze-project chứa lịch sử và các bảng nghiệp vụ.
- Ghi lại toàn bộ biến môi trường của hai Render Web Services. Giữ nguyên backend Render trong khi kiểm thử Cloudflare. Không chạy đồng thời hai scheduler analyze-project cùng ghi vào một database.
- Cài Node, Docker Desktop và đăng nhập Cloudflare CLI. Làm việc trên một branch Git riêng. Cloudflare Containers cần tính năng Containers được bật trên tài khoản; kiểm tra trong Dashboard trước khi bắt đầu backend.

## 3. Màn hình Worker của auto-fill trong ảnh

Màn hình **Settings → Build configuration** có `Build command`, `Deploy command`, `Root directory` nhưng **không có Build output directory**: đó là Worker, không phải Pages. Với Worker, thư mục build nằm ở `assets.directory` trong file Wrangler. Đây là cấu hình cho **giao diện**, chưa phải backend.

Tại repository `auto-fill`, cấu hình hoàn chỉnh phải đặt Wrangler ở **root repo** để thấy cả `frontend/` lẫn `Dockerfile`. Ví dụ phần định tuyến trong `wrangler.jsonc`:

```jsonc
{
  "name": "auto-fill",
  "compatibility_date": "2026-12-13",
  "main": "cloudflare/index.js",
  "assets": {
    "directory": "./frontend/dist/auto-fill",
    "binding": "ASSETS",
    "not_found_handling": "single-page-application",
    "run_worker_first": ["/api", "/api/*"]
  },
  "containers": [{
    "class_name": "Backend",
    "scheduling_policy": "durable_object",
    "images": {"base": {"dockerfile": "./Dockerfile"}}
  }],
  "durable_objects": {
    "bindings": [{"name": "BACKEND", "class_name": "Backend"}]
  },
  "exports": {"Backend": {"type": "durable-object", "storage": "sqlite"}}
}
```

Đây là **khung cấu hình**, chưa thể deploy riêng: cần viết `cloudflare/index.js` theo [ví dụ Cloudflare](https://developers.cloudflare.com/containers/examples/container-backend/), bảo đảm cổng Container là `10000` và chuyển secret database vào Container. Build frontend từ root bằng lệnh có `cd frontend` phù hợp với môi trường build; Dockerfile gốc cũng được build từ root. Ở màn hình hiện tại, `Root directory = frontend` sẽ **không thấy Dockerfile gốc** nên phải đổi thành root repo trước khi deploy kiểu gộp.

Nếu chỉ thử giao diện tạm thời, cấu hình cũ `frontend/wrangler.jsonc` và các ô sau vẫn dùng được:

| Ô | Giá trị |
| --- | --- |
| Production branch | `main` (nếu đây là branch production của bạn) |
| Root directory | `frontend` |
| Build command | `npm run build` |
| Deploy command | `npx wrangler deploy` |

Không dùng cấu hình chỉ có assets làm mốc hoàn thành: nút tải tài liệu và tạo DOCX cần Container backend.

## 4. Giao diện analyze-project

Tạo **Worker thứ hai** từ repository `analyze-project` với tên, ví dụ, `analyze-project`. Đặt `wrangler.jsonc` ở root repo, trỏ `assets.directory` tới `./frontend/dist/analyzeproject`, `main` tới Worker script định tuyến, và `containers.images.base.dockerfile` tới `./backend/Dockerfile`. Dùng cùng cấu trúc `containers`, `durable_objects`, `exports` như ở mục 3; cổng backend là `8080`. Khi build Container, Dockerfile phải dùng build context `backend/`; kiểm tra cấu hình image/build context theo tài liệu Cloudflare trước khi deploy. Nếu chưa có Container, cấu hình frontend độc lập tạm thời trong `analyze-project/frontend/wrangler.jsonc` là:

```jsonc
{
  "name": "analyze-frontend",
  "compatibility_date": "2026-12-13",
  "assets": {
    "directory": "./dist/analyzeproject",
    "not_found_handling": "single-page-application"
  }
}
```

Với Worker gộp, cấu hình `API_BASE_URL` thành chuỗi rỗng để Angular gọi `/api/*` cùng origin; cập nhật script build/runtime config tương ứng. Không thêm `/api` vào giá trị này. Không đặt mật khẩu database trong biến build frontend. Kiểm tra thực tế thư mục `dist/analyzeproject` sau build vì Angular có thể thay đổi output khi nâng phiên bản.

## 5. Kết nối API cho auto-fill

Hiện `auto-fill/frontend/src/app/app.component.ts` gọi `/api/documents`, `/api/patients`, `/api/generate` bằng URL tương đối. Có hai cách; chọn **một** trước khi đưa người dùng sang domain mới:

### Cách A: cùng domain, Worker giao diện chuyển `/api/*` tới Container (khuyến nghị)

- Thêm Worker script vào project ở root, cấu hình `assets.run_worker_first: ["/api", "/api/*"]` và `assets.binding: "ASSETS"`.
- Trong handler, chuyển nguyên method, body, query string, response và status tới Container binding `BACKEND`; giữ header phù hợp cho multipart upload và file DOCX download.
- Chỉ nhận đường dẫn `/api/*`; tài nguyên Angular còn lại phục vụ từ `env.ASSETS`.
- Đây là cách giữ nguyên frontend. Sau khi viết script phải kiểm thử cả upload `.xlsx`/`.csv`/`.json`, upload `.docx`, liệt kê và tải `.docx`.

### Cách B: frontend gọi API domain riêng (chỉ khi chủ động tách Worker)

- Sửa Angular để dùng `API_BASE_URL=https://api-auto.example.com` ở thời điểm build hoặc runtime, tương tự analyze-project.
- Thêm CORS cho `https://auto.example.com` trên backend auto-fill và kiểm thử OPTIONS, multipart, download.

**Chưa có Worker script cho A hoặc B trong repository hiện tại**. Deploy riêng static assets sẽ chỉ cho ra giao diện. Đừng coi đó là bản chuyển đổi đã hoàn tất.

## 6. Hai backend Spring Boot trên Cloudflare Containers

Không dùng `npm run build` để build backend Java. Mỗi repository có **một Worker vừa phục vụ frontend vừa làm cổng HTTP tới một Container chạy Docker image**. Xem ví dụ chính thức [Static frontend, container backend](https://developers.cloudflare.com/containers/examples/container-backend/) và [Deploy Containers](https://developers.cloudflare.com/containers/guides/deploy/) để hoàn thiện `wrangler.jsonc`, Worker entrypoint và Container binding tương ứng. Cần Docker đang chạy khi build/deploy image.

### auto-fill API

- Dockerfile hiện tại ở root repo build cả Angular lẫn Spring Boot, chạy cổng `${PORT:-10000}`. Có thể dùng để thử container, nhưng nên tạo Dockerfile backend riêng để không build Angular hai lần. Nếu đổi Dockerfile, kiểm tra `EXPOSE`, `PORT` và cổng Worker proxy trùng nhau.
- Chuyển `SPRING_DATASOURCE_URL`, `SPRING_DATASOURCE_USERNAME`, `SPRING_DATASOURCE_PASSWORD` vào secret/config của Container. Dùng URL PostgreSQL hiện tại; không dùng `localhost` vì database không nằm trong container.
- Nếu database đòi TLS, giữ tùy chọn SSL trong JDBC URL. Chạy thử kết nối, `GET /api/documents`, upload mẫu và xuất DOCX trước khi cắt Render.

### analyze-project API

- Dùng `analyze-project/backend/Dockerfile`; container chạy cổng `${PORT:-8080}`. Cấu hình Worker chuyển request `/api/*` đến cổng này.
- Chuyển các biến hiện có từ Render: `SPRING_DATASOURCE_*`, `SPRING_PROFILES_ACTIVE=prod`, `APP_FRONTEND_ENABLED=false`, `APP_CORS_ALLOWED_ORIGINS=https://analyze.example.com` và các biến nghiệp vụ đang dùng. Giữ `https://analyze-frontend.onrender.com` trong CORS nếu còn dùng để thử; nhiều origin phân cách bằng dấu phẩy.
- Kiểm tra `GET /api/health`, API đọc và một thao tác ghi hợp lệ. Xác nhận Flyway chạy thành công; không chạy `flyway clean` hoặc reset database production.
- Dự án có nhiều `@Scheduled` (đồng bộ kết quả, dự đoán, checkpoint). Container có thể dừng nên scheduler trong JVM **không bảo đảm chạy đúng giờ**. Trước khi tắt backend Render, tách các tác vụ cần chạy đúng giờ sang Cloudflare Cron Trigger/Container cron hoặc một worker luôn chạy; thêm khóa/chống chạy trùng và kiểm thử. Khi đã chuyển scheduler, tắt scheduler ở Render để không có hai nguồn ghi cùng lúc.

Worker/Container không tự nhận các biến của Render. Các secret phải được khai báo cho deployment Cloudflare và **truyền vào môi trường của Container** theo cấu hình container; chỉ thêm secret vào Worker mà không chuyển tiếp thì Spring Boot sẽ không đọc được. Kiểm tra giới hạn upload, bộ nhớ, thời gian xử lý và khả năng kết nối outbound tới PostgreSQL trước khi dùng thật.

## 7. Nếu bắt buộc database cũng phải ở Cloudflare

Không thể trỏ JDBC PostgreSQL sang D1. Cần thực hiện lần lượt:

1. Kiểm kê schema và toàn bộ truy vấn của cả hai backend; xác định bảng dùng chung và chính sách giữ dữ liệu `DOCUMENT` dạng binary.
2. Thiết kế schema D1/SQLite, chuyển migration Flyway PostgreSQL, kiểu dữ liệu, khóa, transaction, truy vấn `pg_advisory_xact_lock` và các câu SQL riêng của PostgreSQL. `analyze-project` hiện dùng advisory lock tại nhiều repository; phải thay bằng cơ chế đồng bộ tương đương.
3. Viết adapter truy cập D1 qua Workers binding/API hoặc chuyển logic backend sang Worker. Spring JDBC/JPA hiện tại không thể nối D1 như PostgreSQL. Với file DOCX lớn, cân nhắc R2 và lưu metadata trong D1.
4. Viết công cụ xuất dữ liệu PostgreSQL → nhập D1; đối chiếu số bản ghi, checksum/size file, khóa ngoại và kết quả nghiệp vụ. Chạy thử trên bản sao trước.
5. Chặn ghi ngắn hạn, đồng bộ phần dữ liệu cuối, chuyển traffic, xác minh rồi mới ngừng PostgreSQL. Giữ backup và đường rollback.

Đây là một **đợt phát triển và migration**; nếu chưa hoàn thành các bước này thì trạng thái đúng là “ứng dụng ở Cloudflare, database ở nhà cung cấp PostgreSQL”, không phải “100% Cloudflare”. [D1 dùng SQLite](https://developers.cloudflare.com/d1/); [Hyperdrive chỉ kết nối database hiện có](https://developers.cloudflare.com/hyperdrive/).

## 8. Gắn domain và cắt Render

Sau khi cả hai URL `*.workers.dev` hoạt động đầy đủ cả giao diện lẫn API, vào từng Worker → **Domains** → thêm custom domain tương ứng trong bảng ở mục 1. Cloudflare quản lý DNS cho domain; làm theo màn hình xác nhận record và chứng chỉ. Không tạo CNAME trỏ tới Render cho cùng hostname. Kiểm tra HTTPS và domain đã active rồi mới đưa người dùng sang.

Checklist cuối:

- `auto.example.com`: mở trang; upload danh sách và mẫu Word; xuất và mở DOCX; dữ liệu mẫu còn sau khi deploy lại.
- `analyze.example.com/landing` và một deep link: refresh không 404; Network gọi `/api/*` cùng domain, nhận JSON.
- `analyze.example.com/api/health`: hoạt động; kiểm tra log, kết nối database, Flyway và tác vụ lịch theo giờ Việt Nam.
- Chỉ tắt Render sau khi xác nhận không còn client gọi `*.onrender.com`, không còn scheduler Render ghi dữ liệu, và đã có backup/rollback.

## Tài liệu chính thức

- [Cloudflare Workers Static Assets và SPA](https://developers.cloudflare.com/workers/static-assets/routing/single-page-application/)
- [Cloudflare Containers: bắt đầu](https://developers.cloudflare.com/containers/get-started/)
- [Cloudflare Containers: deploy](https://developers.cloudflare.com/containers/guides/deploy/)
- [Cloudflare Containers: Cron](https://developers.cloudflare.com/containers/examples/cron/)
- [Cloudflare D1](https://developers.cloudflare.com/d1/)
- [Cloudflare Workers custom domains](https://developers.cloudflare.com/workers/configuration/routing/custom-domains/)
