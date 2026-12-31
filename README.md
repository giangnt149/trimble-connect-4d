# Trimble Connect 4D & Cốt thép Extension (Tekla + Civil 3D)

Extension dạng panel bên cạnh cho **Trimble Connect 3D Viewer** (dùng `trimble-connect-workspace-api`):
- Khi **pick vào 1 khối bê tông** (từ Tekla hoặc Civil 3D), panel tự đọc khóa liên kết (`PourNumber` / `CastUnit` / `Ma_Khoi`).
- Hiển thị **Bảng 1: Thời gian & Tiến độ (4D)** khớp từ file Excel/CSV/JSON nạp trực tiếp trên panel.
- Hiển thị **Bảng 2: Danh sách các thanh thép & vị trí lắp dựng** cùng Mã khối.
- **Click vào 1 dòng thanh thép** để tự động làm mờ bê tông (`opacity: 0.2`), tô sáng thanh thép và zoom camera tới đúng vị trí thanh thép trong mô hình 3D.

---

## 1. Cấu trúc thư mục
- `index.html`, `styles.css`, `app.js`: Giao diện và logic Extension (không cần build, chạy thẳng file tĩnh).
- `manifest.json`: File khai báo Extension cho Trimble Connect.
- `Mau_TienDo_4D.csv`: File tiến độ mẫu (có thể mở bằng Excel để chỉnh sửa và lưu lại `.xlsx` hoặc `.csv`).
- `serve_local.ps1`: Chạy server local có bật sẵn CORS để test nhanh trên máy.

---

## 2. Chuẩn bị dữ liệu ở Tekla Structures & Civil 3D

### A. Tekla Structures
1. Đặt mã khối thống nhất theo **Pour Number** (nếu quản lý theo đợt đổ bê tông) hoặc **Cast Unit Position** (ví dụ `T1-DOT1`, `T1-DOT2`).
2. Đảm bảo mỗi thanh thép nằm trong khối bê tông đều mang cùng thuộc tính `PourNumber` / `CastUnit` đó và có thuộc tính vị trí (`Location` / `Zone` / `Layer` hoặc UDA tự đặt).
3. Khi xuất **IFC** (hoặc đồng bộ qua Tekla Connector):
   - Bật xuất **Rebars** (`IfcReinforcingBar`), **Pour objects** / **Assemblies**.
   - Đảm bảo Property Sets xuất kèm `PourNumber` / `CastUnit`, `RebarPos`/`Mark`, `Size`, `Length`, `Weight`, `Location`.

### B. Civil 3D
1. Mở `STYLEMANAGER` $\rightarrow$ tạo **Property Set Definition** áp dụng cho `3D Solid` / `Corridor Solid`, gồm các trường:
   - `Ma_Khoi` (trùng với mã trong file Excel tiến độ & mã gắn cho thép bên Tekla, ví dụ `CONG-C1-K1`)
   - `Ly_Trinh` (Station / vị trí cọc)
2. Xuất **IFC** (IFC4 hoặc IFC2x3 có Property Sets) rồi tải lên cùng project Trimble Connect.

---

## 3. Cách test nhanh trên máy (Chế độ Demo)
1. Chuột phải `serve_local.ps1` $\rightarrow$ **Run with PowerShell** (hoặc chạy `powershell -ExecutionPolicy Bypass -File .\serve_local.ps1`).
2. Mở trình duyệt vào `http://localhost:8080`.
3. Bấm **Bật Demo** để test chọn khối mẫu (`T1-DOT1`, `T1-DOT2`, `CONG-C1-K1`) và thử nạp file Excel/CSV tiến độ của bạn.

---

## 4. Cách gắn vào Trimble Connect Web (Chạy thật với mô hình 3D)
Trimble Connect Web yêu cầu Extension và `manifest.json` phải được host qua **HTTPS có bật CORS** (`Access-Control-Allow-Origin: *`).

### Cách host miễn phí nhanh nhất (GitHub Pages / Netlify / Cloudflare Pages):
1. Đưa toàn bộ thư mục `TrimbleConnect_4D_Extension` lên 1 repo GitHub (hoặc kéo thả lên Netlify Drop).
2. Bật **GitHub Pages** để có địa chỉ dạng: `https://<username>.github.io/<repo>/`.
3. Mở file `manifest.json`, thay `<YOUR-HTTPS-DOMAIN>` bằng domain của bạn:
   ```json
   {
     "url": "https://<username>.github.io/<repo>/index.html",
     "title": "BIM 4D & Thép",
     "icon": "https://<username>.github.io/<repo>/icon.svg",
     "description": "Xem tiến độ 4D và vị trí thanh thép khi pick khối bê tông.",
     "extensionType": ["3dviewer"],
     "enabled": true
   }
   ```
   *(Lưu ý: GitHub Pages và Netlify mặc định đã bật sẵn CORS cho file tĩnh `manifest.json`.)*
4. Mở project trên **Trimble Connect Web** $\rightarrow$ **Settings** $\rightarrow$ **Apps & Capabilities** $\rightarrow$ **+ Add Custom** $\rightarrow$ dán link tới `manifest.json` $\rightarrow$ **Add**.
5. Mở **3D Viewer**, bật icon **BIM 4D & Thép** ở thanh công cụ bên phải và click thử vào một khối bê tông.

> **Mẹo kiểm tra tên thuộc tính thực tế:** Khi mới đưa mô hình IFC lên, hãy mở mục **"Kiểm tra thuộc tính thô của đối tượng vừa pick (Debug)"** ở cuối panel để xem chính xác tên Property Set / trường mà Tekla & Civil 3D đã xuất ra, sau đó bấm nút **Cấu hình** trên góc phải để bổ sung nếu cần.
