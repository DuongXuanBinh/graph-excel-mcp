# Dùng trên Claude Code cloud

[English](cloud.md)

Mỗi phiên cloud chạy trong một container mới, nên package đã cài và phiên đăng nhập của lần trước sẽ mất. Vì vậy cần lưu cấu hình vào cloud environment. Mỗi người dùng một environment cá nhân với token của chính mình.

## 1. Setup script

```bash
npm install -g -s graph-excel-mcp || echo "graph-excel-mcp: install failed"
mkdir -p ~/.claude   # setup skips Claude Code when this folder is missing
graph-excel-mcp setup || echo "graph-excel-mcp: skill setup failed"
```

`setup` cài skill hướng dẫn agent dùng `graph-excel-mcp call …` khi không có MCP tool.

## 2. Mạng

Nếu environment giới hạn mạng, cho phép 2 host:

- `graph.microsoft.com`
- `login.microsoftonline.com`

Host mới cho phép khi phiên đang chạy có thể vẫn lỗi `fetch failed (ENOTFOUND)` trong phiên đó. Mở phiên mới, hoặc thêm `NODE_USE_ENV_PROXY=1` trước lệnh (Node 22.21 trở lên).

## 3. Đăng nhập

Đăng nhập một lần trên máy của bạn:

```bash
npx -y graph-excel-mcp login
```

Chép refresh token vào clipboard, không hiện ra màn hình (macOS; trên Windows thay `pbcopy` bằng `clip`):

```bash
node -p "JSON.parse(require('fs').readFileSync(require('os').homedir() + '/.graph-excel/token.json', 'utf8')).refresh_token" | pbcopy
```

Dán vào biến môi trường của environment dạng `GRAPH_EXCEL_REFRESH_TOKEN=<token>`, lưu lại rồi mở phiên mới. Không dán token vào chat.

`graph-excel-mcp call login_status` cho biết đang đăng nhập bằng tài khoản nào.

## Lưu ý

- Token này đọc và ghi được mọi file mà bạn mở được trên SharePoint và OneDrive. Ai dùng được environment thì dùng được token, nên không đặt token trong environment dùng chung.
- Giá trị lưu trong environment không tự gia hạn, nên thường hết hiệu lực khoảng 90 ngày sau khi đăng nhập, hoặc sớm hơn khi bạn đổi mật khẩu hay admin buộc đăng xuất. Khi đó lỗi sẽ ghi là Microsoft từ chối token: đăng nhập lại rồi thay giá trị mới.
- Công ty có thể chặn đăng nhập từ địa chỉ cloud (Conditional Access). Việc này do admin quyết định.
- Không đặt biến vẫn đăng nhập được cho riêng một phiên: agent chạy `graph-excel-mcp login` và đưa mã cho bạn.
- Các tool cần Excel add-in (dropdown, conditional format, freeze panes) không chạy trên cloud, vì server phải nằm trên máy đang mở workbook.
