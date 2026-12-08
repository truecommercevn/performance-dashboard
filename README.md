# Performance Dashboard (SSO)

Đăng nhập Microsoft SSO, mỗi SLT chỉ thấy team của mình; master thấy tất cả. Dữ liệu tự refresh mỗi giờ từ SharePoint (site People Insights Hub, thư mục `Performance Dashboard`).

## Nguồn dữ liệu (SharePoint)
- `Performance Dashboard/Dashboard Access.xlsx` – sheet Views (name = tên SLT, label, emails cách nhau bằng `;`) và Master access.
- `Performance Dashboard/Skill Will/Skill Will - <SLT>.xlsx` (sheet H1 2026, H2 2026...).
- `Performance Dashboard/Flight Risk/Flight Risk Matrix - <SLT>.xlsx`.

Tên SLT trong tên file phải trùng cột `name` trong Views.

## GitHub variables
- SITE_URL = `https://tcapc.sharepoint.com/sites/performance`
- FOLDER = `Performance Dashboard`
- SHAREPOINT_ORIGIN = `https://tcapc.sharepoint.com`
- FILES =
  `{"access":"Dashboard Access\\.xlsx","sw[]":"Skill Will::Skill Will - (.+)\\.xlsx","fr[]":"Flight Risk::Flight Risk Matrix - (.+)\\.xlsx"}`

Secrets: TENANT_ID, CLIENT_ID, CLIENT_SECRET, AZURE_STATIC_WEB_APPS_API_TOKEN.

## Thêm người
Sửa `Dashboard Access.xlsx` (điền email) rồi chạy workflow, hoặc chờ giờ tiếp theo.

## Chạy thử local
Đặt file vào `inputs/access.xlsx`, `inputs/sw/<SLT>.xlsx`, `inputs/fr/<SLT>.xlsx`, `inputs/auth.json`, rồi `python build.py --out site --api api`.
