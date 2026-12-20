# AGENTS.md

Hướng dẫn cho AI agent khi làm việc với dự án **Quản lý Gia Đình Phật Tử Chánh Tuệ**.

## 1. Tổng quan kiến trúc

Dự án gồm đúng 2 file chính (không có bước build, không dùng framework):

- [index.html](index.html): Toàn bộ giao diện (HTML + CSS + JavaScript thuần), triển khai tĩnh (ví dụ Netlify).
- [CODE.js](CODE.js): Backend API viết bằng **Google Apps Script**, lưu dữ liệu trên **Google Sheets**.

Các tab dữ liệu chính trong Sheet (xem `HEAD` trong `CODE.js`):
`CaiDat`, `Admin`, `ThanhVien`, `DiemDanh`, `LichLe`, `ThongBao`, `LichSu`, `DeAn`, `TuHoc`.

## 2. Quy tắc chung

- **Ngôn ngữ**: Trao đổi, thông báo UI, nhãn nút và comment code đều dùng **tiếng Việt**, giữ đúng thuật ngữ GĐPT (_Huynh trưởng, Đoàn sinh, Oanh Vũ, Thiếu, Thanh, Pháp danh, Bậc học, Cấp…_).
- **Thay đổi tối thiểu**: Chỉ sửa phần liên quan trực tiếp đến yêu cầu; không tự ý refactor toàn bộ file.
- **Dọn sạch code khi refactor hoặc xóa tính năng**: Khi được yêu cầu refactor hoặc xóa bỏ một tính năng, phải xóa đầy đủ code liên quan ở cả **HTML**, **JavaScript**, **CSS** (trong `index.html`) và backend (**`CODE.js`**), đồng thời kiểm tra kỹ và **không xóa** những phần đang dùng chung với tính năng khác.
- **Không tự tạo thêm file/thư viện** (npm, bundler, framework CSS/JS) nếu người dùng không yêu cầu.
- **Bảo mật dữ liệu hiển thị**: Mọi dữ liệu người dùng nhập khi ghép vào HTML phải đi qua hàm `esc(...)`.
- **Múi giờ & ngày tháng**: Backend dùng `Asia/Ho_Chi_Minh`, lưu ngày chuẩn ISO `YYYY-MM-DD`, hiển thị trên UI qua `fd(pd(...))` / `fdm(...)`.

## 3. Quy ước Frontend (`index.html`)

### Hệ thống giao diện & Responsive

- Tái sử dụng biến màu CSS ở `:root` (`--p`, `--p2`, `--pd`, `--pl`, `--pll`, `--gold`, `--bg`, `--card`, `--tx`, `--mu`, `--bd`, `--red`, `--amb`, `--blue`, `--sh`).
- Tái sử dụng component sẵn có: `.card`, `.seg`, `.btn` (`.sec`, `.ghost`, `.red`, `.sm`), `.tag`, `I(name, size)`.
- **Hỗ trợ cả điện thoại lẫn máy tính**:
  - Breakpoint chính: `< 760px` (mobile), `>= 760px` (tablet/desktop), `>= 960px` (có sidebar trái, ẩn bottom nav).
  - Bảng nhiều cột trên mobile nên chuyển thành dạng thẻ (card) hoặc dễ vuốt, nút bấm đủ lớn để chạm.
  - Không để nhân đôi `id` hoặc `popovertarget` khi làm responsive (ưu tiên biến đổi CSS trên cùng một DOM).

### Trạng thái Loading

Tái sử dụng đúng 3 helper có sẵn để tránh giật bố cục và tránh bấm đúp:

- **Tải dữ liệu trang/tab**: `loadingHtml("Đang tải…")`.
- **Lưu / Tạo / Kiểm tra trên nút**: `const restore = setBtnBusy(btn, "Đang lưu…");` (gọi `restore()` trong `catch`/`finally`).
- **Xóa hoặc thao tác dễ làm giãn rộng nút / giật bảng**: Dùng overlay toàn trang `showProgress("Đang xóa…")` và `hideProgress()` trong `finally`.

## 4. Quy ước Backend (`CODE.js`)

- **Không tự ý đổi tên/thứ tự cột** trong `HEAD` nếu chưa có xác nhận (tránh lệch dữ liệu Google Sheet đang chạy).
- **Xóa mềm (`isDeleted`)**: Với các tab cần giữ lịch sử (như `QuyDoan` cho cả quỹ thu và chi tiêu), thêm cột `isDeleted` ở **cuối** `HEAD` để không làm lệch cột cũ; khi xóa chỉ đánh dấu `isDeleted = 'TRUE'` (dùng `softDeleteRow_`, cập nhật `CapNhat` và người thao tác) thay vì `deleteRow`. Khi đọc dữ liệu trả về API phải lọc bỏ các dòng có `isDeleted` (`'TRUE'` / `'true'` / `'1'`).
- Luôn kiểm tra dữ liệu đầu vào trước khi ghi Sheet; trả lỗi rõ ràng bằng tiếng Việt.
- Khi thêm/sửa hàm API ở `CODE.js`, nhắc người dùng **triển khai phiên bản mới** trên Google Apps Script để API mới có hiệu lực.

## 5. Kiểm tra trước khi hoàn tất

Sau khi sửa `index.html`, kiểm tra cú pháp toàn bộ thẻ `<script>` bằng Node.js:

```powershell
node -e "const fs=require('fs');const html=fs.readFileSync('d:/Github/gdpt-chanh-tue/index.html','utf8');const scripts=[...html.matchAll(/<script[^>]*>([\s\S]*?)<\/script>/g)];scripts.forEach((m,i)=>{if(m[1].trim()){new Function(m[1]);console.log('Script',i,'OK');}});"
```

Luôn nêu rõ phần đã kiểm tra và phần chưa kiểm tra thực tế trên trình duyệt (đặc biệt là giao diện điện thoại).

---

## 6. Một số quy tắc thêm

### Quy tắc khi thêm tính năng mới (Frontend + Backend)

```markdown
## Quy trình thêm tính năng mới

1. Xác định rõ dữ liệu cần lưu: dùng tab Sheet hiện có hay thêm tab mới trong `HEAD` của `CODE.js`.
2. Viết hàm xử lý API trong `CODE.js` (kiểm tra quyền token, validate dữ liệu, lưu lịch sử nếu cần).
3. Thiết kế UI trong `index.html` dùng lại CSS token (`:root`) và component (`.card`, `.seg`, `.btn`).
4. Thêm đầy đủ trạng thái: đang tải (`loadingHtml`), đang lưu (`setBtnBusy`), đang xóa (`showProgress`), rỗng (empty state) và báo lỗi (`toast`).
5. Đảm bảo hiển thị tốt ở màn hình điện thoại (~375px–414px) và máy tính (>= 960px).
6. Chạy kiểm tra cú pháp JS trong `index.html`.
```

### Quy tắc thiết kế Responsive (Mobile-first)

```markdown
## Quy tắc Responsive

- Ưu tiên thiết kế cho màn hình điện thoại trước, sau đó mở rộng cho `min-width: 760px` và `min-width: 960px`.
- Thanh điều hướng phụ (`.seg`) cho phép vuốt ngang mượt trên mobile, không để tràn khung ngang của trang (`overflow-x`).
- Hạn chế bảng rộng phải kéo ngang trên điện thoại; ưu tiên chuyển mỗi dòng thành 1 thẻ có nhãn rõ ràng.
- Chiều cao vùng chạm của nút trên mobile tối thiểu 36px–40px.
```

### Quy tắc khi yêu cầu sửa nhanh / giao việc cho Agent

```markdown
## Mẫu prompt tham khảo cho người dùng

- Sửa giao diện:
  "Chỉnh lại view [Tên tab/mục] cho gọn đẹp hơn, hợp cả view điện thoại. Giữ nguyên toàn bộ hành vi hiện tại."
- Thêm loading:
  "Thêm loading bằng [setBtnBusy / showProgress / loadingHtml] cho nút/mục [Tên chức năng], đảm bảo không bị bấm đúp và không giật bố cục."
- Thêm sắp xếp / lọc:
  "Mặc định sắp xếp danh sách [Tên danh sách] theo [Tên cột] [tăng dần/giảm dần]; dòng thiếu giá trị xếp cuối."
- Sửa đồng bộ API + UI:
  "Thêm trường [Tên trường] cho [Chức năng] ở cả `CODE.js` và `index.html`. Lưu ý không làm lệch dữ liệu cũ trong Google Sheet."
```
