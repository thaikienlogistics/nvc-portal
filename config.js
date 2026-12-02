// Kết nối Supabase cho trang nhà xe. Khoá PUBLISHABLE là khoá công khai (như mọi app web) — dữ liệu được bảo vệ
// bằng đăng nhập + RLS (nhà xe chỉ thấy NVC của mình). TUYỆT ĐỐI không để khoá service_role / mật khẩu DB ở đây.
window.NVC_CONFIG = { url: "https://ckgkgpczbpgcmzacclmp.supabase.co", anonKey: "sb_publishable_mqghFqieCsMyu3F1L0WGcw_twYWYca2", vapidKey: "BImq7Eq91yfQ69GZnYPiW1S2cjduleTcfLsfVuFzfey9mhjM9E0vwva35fsf7wNsqYNI4E3zNa20Y2A0YIIQ7Fw" };
