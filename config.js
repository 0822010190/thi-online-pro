// ============================================================================
// CẤU HÌNH SUPABASE & QUYỀN CHỦ HỆ THỐNG (SUPER ADMIN)
// ----------------------------------------------------------------------------
// - Nếu để trống SUPABASE_URL / SUPABASE_ANON_KEY: Web chạy chế độ Local Demo
//   (bạn vẫn test được đầy đủ cả tab "👑 Quản lý GV" ngay trên máy!).
// - Khi đưa lên mạng: điền Project URL & anon key của Supabase + Gmail của bạn
//   vào ADMIN_EMAILS (và đặt đúng Gmail đó trong supabase_schema.sql).
// ============================================================================
window.APP_CONFIG = {
  SUPABASE_URL: "https://momasxwanhydhaydawrp.supabase.co",
  SUPABASE_ANON_KEY: "sb_publishable_MTVgNVrEzb9UMHOWzChTNg_5DuiMLtJ",

  // Danh sách Gmail CHỦ HỆ THỐNG (được quyền duyệt / khóa / gia hạn giáo viên & kiểm tra mọi đề)
  ADMIN_EMAILS: [
    "tuan.tl.hp@gmail.com",
    "o822010190@gmail.com",
  ],

  // Bật chế độ bắt buộc giáo viên mới phải được bạn duyệt mới được tạo đề
  REQUIRE_TEACHER_APPROVAL: true,

  // Thông tin liên hệ hiển thị trên màn hình "Chờ kích hoạt tài khoản"
  CONTACT_INFO: "Liên hệ Zalo / SĐT: 0822010190 (Thầy Ngô Văn Tuấn) để được kích hoạt tài khoản nhanh.",
};
