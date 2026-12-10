# ThiOnline Pro — Nền tảng tạo & thi trắc nghiệm trực tuyến đa giáo viên

Chỉ cần **Đăng nhập Gmail → Kéo thả file đề Word (`.docx`) → Nhận ngay Link thi & Mã QR trong 2 giây!**
Không cần cài `.exe`, không cần Google Apps Script, không tốn phí AI Gemini!

## Tính năng nổi bật
- **Đăng nhập Gmail cho nhiều giáo viên độc lập** (Supabase Auth + Row-Level Security: mỗi giáo viên có kho đề, danh sách học sinh và bảng điểm hoàn toàn riêng biệt).
- **Chuyển đổi `.docx` 100% tự động trên trình duyệt**:
  - Giải mã **MathType gốc (OLE/MTEF v5)**, **Word Equation (OMML)**, **LaTeX (`$...$`)**
  - Tự vẽ **bảng thống kê kẻ khung chuẩn MathJax (`\begin{array}`)** hỗ trợ cả ô gộp ngang
  - Tự nhận diện **đáp án gạch chân** (4PA & Đúng/Sai `Đ`/`S`), câu có và không có lời giải
  - Tự tách & tải **hình ảnh minh họa** lên Cloud Storage
- **Phòng thi online chuẩn SGK cho học sinh**: Trộn câu & đáp án, đồng hồ đếm ngược, chống rời tab (Anti-cheat), tài khoản Admin test, hiện lời giải khi đạt ngưỡng điểm, **xuất bảng điểm Excel (`.xlsx`) chuẩn 2 tab `KetQua` + `DanhSach`**.

---

## Cách chạy thử ngay trên máy tính (Chế độ Local Demo — mất 5 giây)
```bash
cd thi-online-pro
python -m http.server 8080
```
Sau đó mở trình duyệt vào `http://localhost:8080` → bấm **Vào dùng thử ngay** → kéo thả `ĐỀ SỐ 27.docx` để trải nghiệm trọn bộ từ đầu tới cuối!

---

## Cách triển khai online cho NHIỀU GIÁO VIÊN dùng Gmail (MIỄN PHÍ 100% trên Supabase + Vercel)

### Bước 1: Tạo Database miễn phí trên Supabase (2 phút)
1. Truy cập https://supabase.com → đăng nhập bằng GitHub → bấm **New Project** (đặt tên `thi-online-pro`, chọn region Singapore).
2. Mở file `supabase_schema.sql`, **đổi `admin@gmail.com` trong hàm `is_super_admin()` thành Gmail thật của bạn**, rồi vào **SQL Editor → New Query** → dán toàn bộ nội dung `supabase_schema.sql` → bấm **Run**.
3. Vào **Project Settings → API** → copy **Project URL** và **anon public key** dán vào file `config.js`.
4. Trong `config.js`, thêm Gmail thật của bạn vào `ADMIN_EMAILS` và điền Zalo/SĐT của bạn vào `CONTACT_INFO` (giữ `REQUIRE_TEACHER_APPROVAL: true` để khóa bảo vệ chỉ cho GV đã duyệt sử dụng).

### Bước 2: Bật nút "Đăng nhập bằng Google (Gmail)" (2 phút)
1. Vào https://console.cloud.google.com → tạo OAuth 2.0 Client ID (Web application) với:
   - Authorized redirect URI: `https://<PROJECT_REF>.supabase.co/auth/v1/callback`
2. Quay lại **Supabase → Authentication → Providers → Google** → bật **Enable**, dán **Client ID** và **Client Secret** → Save.
3. Vào **Supabase → Authentication → URL Configuration** → thêm domain Vercel của bạn vào **Site URL** và **Redirect URLs**.

### Bước 3: Đẩy lên Vercel & Quản lý duyệt Giáo viên (1 phút)
1. Push thư mục `thi-online-pro` lên 1 repository GitHub.
2. Vào https://vercel.com → **Add New Project** → chọn repo vừa tạo → bấm **Deploy** (không cần cấu hình build vì là static ES Modules siêu nhanh!).
3. **Quy trình đăng ký & duyệt GV:**
   - Giáo viên mới bấm **Đăng nhập bằng Google** → gặp màn hình **Đăng ký sử dụng** (điền Họ tên, SĐT/Zalo, Trường) → bấm gửi yêu cầu.
   - Bạn đăng nhập bằng Gmail Admin → thấy tab **👑 Quản lý GV** (có chấm đỏ báo số người chờ duyệt) → bấm **✅ Duyệt**, **+30 ngày**, **+1 năm**, **🔒 Khóa**, hoặc nhập trước Gmail để cấp quyền sẵn.
   - Quyền được chặn chặt **tận tầng Database (Supabase RLS)** — GV chưa được duyệt hoặc hết hạn tuyệt đối không thể tạo đề hay tải ảnh.
