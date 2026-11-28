# graph-excel với Codex

[English](codex.md)

## Cài dạng plugin (nên dùng)

```bash
codex plugin marketplace add mickey-ichi/graph-excel-mcp
codex plugin add graph-excel@graph-excel
```

Plugin có sẵn server (không cần `npx` lúc khởi động), skill `graph-excel` và `tool_timeout_sec = 120`. Sau khi thêm
marketplace, bạn cũng có thể cài từ danh sách plugin trong app Codex. Cập nhật bằng
`codex plugin marketplace upgrade graph-excel` rồi chạy lại `codex plugin add graph-excel@graph-excel`.

Plugin chuyển các biến `GRAPH_EXCEL_HOME`, `GRAPH_EXCEL_BRIDGE`, `GRAPH_EXCEL_BRIDGE_PORT`, `GRAPH_EXCEL_BRIDGE_ORIGIN`
từ môi trường lúc mở Codex. Muốn dùng [Excel add-in](excel-addin.vi.md), mở Codex khi đã có `GRAPH_EXCEL_BRIDGE=1`
(ví dụ thêm `export GRAPH_EXCEL_BRIDGE=1` vào shell profile).

## Cài dạng MCP server

```bash
codex mcp add graph-excel -- npx -y graph-excel-mcp
npx -y graph-excel-mcp setup
```

Lệnh đầu đăng ký MCP server vào `~/.codex/config.toml`.

Lệnh thứ hai chép skill `graph-excel` vào các thư mục sau:
- `~/.agents/skills` (Codex và Cursor đọc ở đây);
- `~/.claude/skills` và `~/.codex/skills`, nếu hai thư mục này đã có.

Nếu đã có một skill khác trùng tên, lệnh sẽ bỏ qua. Chạy lại với `--force` để thay.

Bạn cũng có thể tự sửa `~/.codex/config.toml`:

```toml
[mcp_servers.graph-excel]
command = "npx"
args = ["-y", "graph-excel-mcp"]
tool_timeout_sec = 120
```

Với workbook lớn, nên đặt `tool_timeout_sec`: các lệnh ghi gộp nhiều thao tác và lệnh tự giãn dòng có thể chạy lâu hơn
mức mặc định 60 giây.

Codex chỉ truyền vài biến môi trường (như `HOME`, `PATH`) cho MCP server. Token mặc định nằm ở `~/.graph-excel`, nên
không cần cấu hình gì thêm. Nếu bạn để token ở chỗ khác thì khai báo cho server:

```toml
env = { GRAPH_EXCEL_HOME = "/duong/dan" }
```

`npx graph-excel-mcp config` in toàn bộ phần trên, cùng cấu hình cho Claude Code, Claude Desktop và Cursor.

## Đăng nhập

Bảo Codex kiểu "kiểm tra đăng nhập graph-excel". Codex sẽ gọi `login_status`, tool này trả về một URL và một mã. Bạn
mở https://login.microsoft.com/device, nhập mã rồi tự đăng nhập. Codex không bao giờ đăng nhập hộ bạn. Bạn cũng có thể
chạy `npx graph-excel-mcp login` trong terminal.

## Thử nhanh

- "Mở <link SharePoint> và liệt kê các sheet kèm vùng đang có dữ liệu."
- "Tìm TC-012 trong file đó và cho xem cả dòng."
- "Đặt cột B rộng 6 ký tự, C:D rộng 24, bật xuống dòng cho cột E và tự giãn dòng 2–40. Dry run trước."
- "Merge từng nhóm của cột B trong B3:B40 rồi kẻ viền mảnh cho A2:E40."

Mọi lệnh ghi đều chạy dry run trước: Codex cho bạn xem những gì sẽ thay đổi và chỉ ghi sau khi bạn đồng ý.

Riêng lệnh xoá còn cần thêm một bằng chứng: `contentHash` lấy từ dry run, hoặc tên sheet. Nhờ vậy Codex chỉ xoá được
đúng phần bạn đã xem.

## Duyệt thao tác

Các tool có khai báo annotation MCP:
- `readOnlyHint` cho các tool chỉ đọc;
- `destructiveHint` cho các tool ghi đè hoặc xoá.

Codex dùng các annotation này thế nào thì tuỳ chế độ approval bạn chọn. Bước dry run và bằng chứng khi xoá thì luôn
áp dụng, dù bạn chọn chế độ nào.

## Xử lý lỗi

| Hiện tượng | Cách xử lý |
|---|---|
| Báo `Not signed in` | Gọi `login_status` (hoặc chạy `npx graph-excel-mcp login`) rồi đăng nhập bằng mã thiết bị |
| Tool bị timeout | Tăng `tool_timeout_sec` trong `config.toml` |
| `codex mcp list` có server nhưng Codex không bao giờ gọi | Khởi động lại Codex, vì MCP server chỉ được nạp khi bắt đầu phiên |
| Đã đăng nhập nhưng server không thấy token | Đặt `GRAPH_EXCEL_HOME` trong `env` của server (xem phần trên) |
| Dropdown, conditional formatting, cố định dòng/cột | Microsoft Graph không hỗ trợ; làm trực tiếp trong Excel |
