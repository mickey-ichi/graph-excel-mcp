# Excel add-in (graph-excel bridge)

[English](excel-addin.md)

Microsoft Graph không làm được một số việc: data validation (dropdown), conditional formatting, freeze panes,
autofilter của sheet, copy sheet, và đọc xem ô nào đang merge. Excel thì làm được qua JavaScript API của nó.
Add-in **graph-excel bridge** là một task pane nhỏ chạy ngay trong workbook bạn đang mở, làm đúng những thao tác
đó thay cho graph-excel MCP server trên máy bạn.

```
agent ──MCP──> graph-excel server ──http://127.0.0.1:47815──> task pane trong Excel ──Office.js──> workbook
```

Các việc khác (đọc, ghi giá trị, format, layout, merge...) vẫn đi qua Graph, không cần add-in. Thay đổi qua add-in là
thay đổi bình thường trên workbook đang mở nên co-authoring vẫn chạy: người khác thấy ngay, không ai bị thay file.

## 1. Bật bridge

Thêm `GRAPH_EXCEL_BRIDGE=1` vào env của graph-excel server:

```bash
claude mcp add --scope user graph-excel -e GRAPH_EXCEL_BRIDGE=1 -- npx -y graph-excel-mcp
codex mcp add graph-excel --env GRAPH_EXCEL_BRIDGE=1 -- npx -y graph-excel-mcp
```

Client dùng JSON (Claude Desktop, Cursor): thêm `"env": { "GRAPH_EXCEL_BRIDGE": "1" }` vào mục `graph-excel`.

## 2. Cài add-in

Chọn một trong hai cách. `npx graph-excel-mcp addin-manifest` in ra cả đường dẫn file lẫn URL.

**Cho cả tổ chức (admin Microsoft 365, nên dùng):**

1. [Microsoft 365 admin center](https://admin.cloud.microsoft) → **Settings → Integrated apps → Upload custom apps**.
2. App type **Office Add-in with an XML manifest** → **Provide link to manifest file** →
   `https://mickey-ichi.github.io/graph-excel-mcp/manifest.xml` → **Validate** → **Next**.
3. Chọn người dùng (chỉ mình, tất cả, hoặc nhóm) → chấp nhận quyền → **Finish deployment**.

Nút **graph-excel bridge** sẽ hiện ở tab Home cho những người đó, trên Excel web lẫn desktop, có thể mất tới 24 giờ.
Bản cập nhật của task pane tự đến với mọi người (phục vụ từ GitHub Pages); chỉ khi đổi phiên bản manifest mới phải
deploy lại.

**Chỉ cho mình (không cần admin):**

1. Tải [manifest.xml](https://mickey-ichi.github.io/graph-excel-mcp/manifest.xml)
   (cũng có trong gói npm: `addin/manifest.xml`).
2. Excel web: **Home → Add-ins → Advanced… → Upload My Add-in** → chọn file → **Upload**.
   Excel desktop: **Home → Add-ins → My Add-ins → Upload My Add-in** (Windows), hoặc chép file vào
   `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef` (Mac).

Add-in xin quyền **ReadWriteDocument** (workbook đang mở). Microsoft tự thêm SendReceiveData và ProfileAccess cho mọi
add-in dạng task pane.

## 3. Ghép cặp một lần mỗi máy

1. Mở workbook, bấm **graph-excel bridge** ở tab Home.
2. Nhờ agent dùng một tool add-in bất kỳ, hoặc gọi `bridge_status` với `pair: true`. Agent trả về mã 6 số
   (hiệu lực 10 phút).
3. Gõ mã vào task pane → **Pair**. Panel chuyển xanh: **Connected**.

Panel lưu một token; phía server lưu trong `~/.graph-excel/bridge.json` (mode 600). Không phải ghép lại trừ khi bạn xoá
dữ liệu site của trình duyệt.

Để panel mở trong lúc agent làm việc với workbook đó. Nút **Pause** trong panel chặn mọi thao tác.

## Tools

| Tool | Việc làm |
|---|---|
| `bridge_status` | Bridge có bật không, workbook nào đang mở panel, và mã ghép cặp khi cần |
| `get_validation` / `set_validation` | Đọc hoặc đặt dropdown (danh sách hoặc `=vùng`), số nguyên, số thập phân, ngày, giờ, độ dài chữ hoặc công thức tuỳ chỉnh, kèm lời nhắc và cảnh báo lỗi. Bản chạy thử liệt kê các ô không khớp danh sách mới (và gợi ý sửa, ví dụ `ok` → `OK`) |
| `list_conditional_formats` / `set_conditional_format` | Liệt kê, thêm, xoá conditional format: theo giá trị ô, chứa chữ, công thức, thang màu, data bar, top/bottom, trùng lặp |
| `set_view` | Freeze panes (dòng, cột, cả hai, hoặc bỏ) và autofilter của sheet |
| `copy_sheet` | Copy một sheet kèm format, validation và conditional format |
| `get_merged_areas` | Liệt kê các vùng merge trong một range |

Quy tắc giống các tool khác: mọi thay đổi là chạy thử cho tới khi `send: true`, và kết quả được đọc lại từ Excel
(`applied-verified` hoặc `mismatch`).

## Bảo mật

- Server chỉ nghe trên `127.0.0.1`, và chỉ khi `GRAPH_EXCEL_BRIDGE=1`.
- Request phải đến từ origin của add-in (`https://mickey-ichi.github.io`) và mang token có được khi ghép cặp.
- Task pane chỉ chạy một danh sách thao tác có tên cố định. Server không bao giờ gửi code để chạy.
- Mã nguồn panel nằm trong [`addin/`](../addin), chính là thứ GitHub Pages phục vụ từ nhánh `gh-pages`.

## Giới hạn và xử lý lỗi

- Mỗi lúc chỉ một session agent giữ được bridge (cổng 47815). Session thứ hai báo cổng đang bận. Đổi cổng bằng
  `GRAPH_EXCEL_BRIDGE_PORT` và mở panel với `?port=` (chỉ khi bạn tự host panel).
- Panel báo **"Waiting for the graph-excel MCP server"**: server chưa chạy với `GRAPH_EXCEL_BRIDGE=1`, hoặc session agent
  đã kết thúc. Mở session và gọi `bridge_status`.
- Tool báo **"Open … in Excel and click graph-excel bridge"**: panel chưa mở cho file đó, hoặc tab Excel nằm nền quá lâu
  nên trình duyệt hãm nó lại. Đưa tab Excel lên trước.
- Thao tác nào Excel không xong trong 40 giây sẽ báo lỗi kèm bước bị kẹt thay vì treo panel.
- Đã thử trên Excel web (Chrome). Excel desktop Windows và Mac chạy được nhưng ít thử hơn.
- Tự host panel: phục vụ `addin/` qua HTTPS, sửa các URL trong `manifest.xml`, và thêm origin của bạn vào
  `GRAPH_EXCEL_BRIDGE_ORIGIN` (cách nhau bằng dấu phẩy).
