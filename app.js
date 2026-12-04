"use strict";
// 🚚 ĐƠN GIAO NHÀ XE — nhà xe / chành đăng nhập xem đơn kho giao cho mình, ✓ ghi nhận, 📥 tải Excel, ➕ báo đơn thiếu.
// Dữ liệu: Supabase (bảng nvc_*, RLS: chỉ thấy NVC của tài khoản). Ít truyền tải: lần đầu lấy đơn trong khoảng ngày +
// đơn CẦN XEM ở mọi ngày; bấm ↻ / tự làm mới chỉ lấy phần đã đổi sau lần trước (cap_nhat / xn_luc).
(function () {
  const CFG = window.NVC_CONFIG || {};
  const sb = window.supabase.createClient(CFG.url, CFG.anonKey,
    { auth: { persistSession: true, autoRefreshToken: true, storageKey: "nvc-portal-auth" } });
  const $ = (id) => document.getElementById(id);
  const MOC = "2026-11-26";
  const COT = "id,ngay_xe,du_lieu,cu,ban,huy,cap_nhat,xn_ban,xn_nguoi,xn_luc,can_xem,len_web";
  const S = { tk: null, hang: null, rows: new Map(), tu: "", den: "", loc: "can", q: "", chon: new Set(), moc: "", mocXn: "",
    them: [], hen: null, ph: new Map(), ht: "", goiY: new Map(), nhanh: "", mbTu: "", sx: { k: "", lui: false }, neo: "", thuTu: [], cuTruoc: false };
  const p2 = (n) => String(n).padStart(2, "0");
  const iso = (d) => `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}`;
  const congNgay = (n) => { const d = new Date(); d.setDate(d.getDate() + n); return iso(d); };
  const NHANH = [["Hôm nay", 0, 0], ["Ngày mai", 1, 1], ["7 ngày tới", 0, 7], ["7 ngày qua", -7, 0]];
  const vn = (s) => { s = String(s || ""); return /^\d{4}-\d{2}-\d{2}/.test(s) ? `${s.slice(8, 10)}/${s.slice(5, 7)}/${s.slice(0, 4)}` : s; };
  const gio = (s) => { if (!s) return ""; const d = new Date(s); return `${p2(d.getHours())}:${p2(d.getMinutes())} ${p2(d.getDate())}/${p2(d.getMonth() + 1)}`; };
  const THU = ["Chủ nhật", "Thứ 2", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6", "Thứ 7"];
  const so = (v, n = 2) => (Math.round((Number(v) || 0) * 10 ** n) / 10 ** n).toLocaleString("vi-VN");
  const khongDau = (s) => String(s || "").normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/đ/gi, "d").toLowerCase();
  function el(tag, cls, chu) { const e = document.createElement(tag); if (cls) e.className = cls; if (chu != null) e.textContent = chu; return e; }
  let henToast = null;
  function toast(m, ms = 3500) { const t = $("toast"); t.textContent = m; t.classList.remove("hidden"); clearTimeout(henToast); henToast = setTimeout(() => t.classList.add("hidden"), ms); }
  window.NVC = { sb, $, el, toast, gio, vn, so, khongDau, saoChep, don: S.rows };   // dùng chung cho thieu.js

  // ── ĐĂNG NHẬP (máy nhớ phiên — mở lại là vào luôn) ──
  function hienDn(loi = "") {
    $("man-chinh").classList.add("hidden"); $("man-dn").classList.remove("hidden");
    $("dn-loi").textContent = loi;
    try { $("dn-u").value = localStorage.getItem("nvc-u") || ""; } catch (e) { /* */ }
    setTimeout(() => ($("dn-u").value ? $("dn-p") : $("dn-u")).focus(), 50);
  }
  $("f-dn").onsubmit = async (e) => {
    e.preventDefault();
    const u = $("dn-u").value.trim().toLowerCase(), p = $("dn-p").value;
    if (!u || !p) return;
    $("dn-nut").disabled = true; $("dn-loi").textContent = "";
    const { error } = await sb.auth.signInWithPassword({ email: u.includes("@") ? u : `${u}@nvc.local`, password: p });
    $("dn-nut").disabled = false;
    if (error) {
      $("dn-loi").textContent = /invalid/i.test(error.message) ? "Sai tên đăng nhập hoặc mật khẩu" : error.message;
      const f = $("f-dn"); f.classList.remove("lac"); void f.offsetWidth; f.classList.add("lac");   // rung lại mỗi lần sai
      return;
    }
    try { localStorage.setItem("nvc-u", u); } catch (er) { /* */ }
    $("dn-p").value = "";
    vaoApp();
  };
  $("dn-hien").onclick = () => {
    const p = $("dn-p"), hien = p.type === "password";
    p.type = hien ? "text" : "password"; $("dn-hien").textContent = hien ? "🙈" : "👁";
    $("dn-hien").setAttribute("aria-label", hien ? "Ẩn mật khẩu" : "Hiện mật khẩu"); p.focus();
  };
  $("b-thoat").onclick = async () => { clearInterval(S.hen); await sb.auth.signOut(); location.reload(); };

  // ── 🔔 BÁO ĐIỆN THOẠI (Web Push): bật 1 lần trên mỗi máy. App kho gửi khi có đơn mới / đổi / huỷ, thiếu hàng, phản hồi.
  // iPhone chỉ nhận khi trang đã "Thêm vào MH chính" và mở từ biểu tượng đó (giới hạn của Apple).
  const hoTroTb = () => "serviceWorker" in navigator && "PushManager" in window && "Notification" in window && !!CFG.vapidKey;
  const laIphone = () => /iphone|ipad|ipod/i.test(navigator.userAgent)
    && !(navigator.standalone || matchMedia("(display-mode: standalone)").matches);
  const khoaVapid = () => {
    const s = CFG.vapidKey.replace(/-/g, "+").replace(/_/g, "/"), b = atob(s + "=".repeat((4 - (s.length % 4)) % 4));
    return Uint8Array.from(b, (c) => c.charCodeAt(0));
  };
  async function dangKyTb(hoi) {
    const reg = await navigator.serviceWorker.register("sw.js");
    await navigator.serviceWorker.ready;
    if (Notification.permission !== "granted") {
      if (!hoi || (await Notification.requestPermission()) !== "granted") return false;
    }
    const sub = (await reg.pushManager.getSubscription())
      || (await reg.pushManager.subscribe({ userVisibleOnly: true, applicationServerKey: khoaVapid() }));
    const { error } = await sb.rpc("nvc_dang_ky_tb", { p: sub.toJSON() });
    if (error) throw error;
    return true;
  }
  async function dangKyCu() {
    const reg = "serviceWorker" in navigator ? await navigator.serviceWorker.getRegistration() : null;
    return reg && Notification.permission === "granted" ? reg.pushManager.getSubscription() : null;
  }
  async function veTb() {
    const b = $("b-tb");
    if (!hoTroTb()) { b.classList.toggle("hidden", !laIphone()); return; }
    const sub = await dangKyCu();
    b.classList.remove("hidden"); b.classList.toggle("bat", !!sub);
    b.textContent = sub ? "🔔 Đã bật" : Notification.permission === "denied" ? "🔕 Bị chặn" : "🔔 Bật thông báo";
    b.title = sub ? "Máy này đang nhận thông báo — bấm để tắt" : "Báo về máy / điện thoại này khi có đơn mới, thay đổi, thiếu hàng";
  }
  $("b-tb").onclick = async () => {
    if (!hoTroTb()) {
      toast(laIphone() ? "iPhone: bấm nút Chia sẻ ⬆ → \"Thêm vào MH chính\", mở trang từ biểu tượng đó rồi bấm 🔔 lần nữa"
        : "Trình duyệt này không hỗ trợ thông báo — dùng Chrome / Edge / Safari mới", 9000);
      return;
    }
    if (Notification.permission === "denied") {
      toast("Thông báo đang bị chặn: bấm biểu tượng 🔒 cạnh địa chỉ trang → Thông báo → Cho phép, rồi tải lại trang", 9000);
      return;
    }
    const sub = await dangKyCu();
    if (sub) {
      if (!confirm("Tắt thông báo trên máy này?")) return;
      await sb.rpc("nvc_huy_tb", { p_endpoint: sub.endpoint }); await sub.unsubscribe();
      toast("🔕 Đã tắt thông báo trên máy này"); veTb();
      return;
    }
    try { if (await dangKyTb(true)) toast("🔔 Đã bật — đơn mới / thay đổi / thiếu hàng sẽ báo về máy này", 5000); }
    catch (e) { toast("Không bật được thông báo: " + (e.message || e), 8000); }
    veTb();
  };
  async function ganTb() {               // vào app: máy đã cho phép thì đăng ký lại (endpoint có thể đổi) — không hỏi gì
    if (hoTroTb()) { try { await dangKyTb(false); } catch (e) { /* lần mở sau thử lại */ } }
    veTb();
  }
  if ("serviceWorker" in navigator) {
    navigator.serviceWorker.addEventListener("message", (e) => { if (e.data === "tai-lai") $("b-tai-lai").click(); });
  }

  // 🏭 Tài khoản KHO: chọn nhà xe trên đầu trang để XEM đơn của nhà xe đó (như nhà xe thấy, chỉ xem — không ghi nhận /
  // phản hồi thay nhà xe) + tab ⚠ Thiếu hàng của mọi nhà xe (báo thiếu ngay từ đơn đang xem).
  const KHOA_KHO_XEM = "nvc-kho-xem";
  async function vaoKho(kho) {
    S.tk = kho; S.kho = true;
    document.body.classList.add("la-kho");
    $("them-kho").classList.remove("hidden");             // kho: tab Báo đơn thiếu chỉ để duyệt / bỏ qua / xoá, không có form báo
    $("man-dn").classList.add("hidden"); $("man-chinh").classList.remove("hidden");
    const { data: ds } = await sb.from("nvc_hang").select("ma,ten,mau").order("ten");
    S.dsHang = ds || [];
    const s = $("h-nvc"); s.innerHTML = "";
    S.dsHang.forEach((h) => s.appendChild(new Option(h.ten, h.ma)));
    let nho = "";
    try { nho = localStorage.getItem(KHOA_KHO_XEM) || ""; } catch (e) { /* */ }
    s.value = S.dsHang.some((h) => h.ma === nho) ? nho : (S.dsHang[0] || {}).ma || "";
    s.classList.remove("hidden");
    s.onchange = () => { try { localStorage.setItem(KHOA_KHO_XEM, s.value); } catch (e) { /* */ } chonHang(); };
    datHdr();
    docNgay();
    $("l-tu").value = S.tu; $("l-den").value = S.den; $("l-tu").min = MOC; $("l-den").min = MOC; veNhanh();
    window.thieuVao(true);
    await chonHang();
    ganTb();
    henLamMoi();
  }
  async function chonHang() {
    S.hang = S.dsHang.find((h) => h.ma === $("h-nvc").value) || { ma: "", ten: "(chưa có nhà xe)", mau: "" };
    if (window.thieuDatNvc) window.thieuDatNvc(S.hang.ma);   // tab Thiếu hàng + xuất Excel theo nhà xe đang xem
    document.title = `Kho · ${S.hang.ten} — đơn giao`;
    $("h-ten").textContent = `🏭 Kho · đơn ${S.hang.ten}`;
    S.moc = ""; S.mocXn = ""; S.chon.clear(); S.ph.clear();
    await taiDu(true);
    taiPhanHoi();
    taiThem();
  }
  // Tự làm mới 3 phút / lần khi đang mở: chỉ lấy phần đổi; phản hồi chỉ tải lại khi còn phản hồi chờ kho trả lời (ít truyền tải)
  function henLamMoi() {
    clearInterval(S.hen);
    S.hen = setInterval(() => {
      if (document.visibilityState !== "visible") return;
      taiDu(false);
      window.thieuTai();
      if (!$("tab-them").classList.contains("hidden")) taiThem();      // chỉ tải lại khi đang mở tab — ít truyền tải
      if ([...S.ph.values()].some((ds) => ds.some((x) => x.trang_thai === "moi"))) taiPhanHoi();
    }, 3 * 60 * 1000);
  }

  async function vaoApp() {
    const { data: tk, error } = await sb.from("nvc_tai_khoan").select("username,nvc,ho_ten,active").maybeSingle();
    if (!error && !tk) {
      const { data: kho } = await sb.rpc("nvc_kho_toi");
      if (kho) { vaoKho(kho); return; }
    }
    if (error || !tk || !tk.active) {
      await sb.auth.signOut();
      hienDn(error ? `Lỗi: ${error.message}` : "Tài khoản này không phải tài khoản nhà xe hoặc đã bị khoá — liên hệ kho.");
      return;
    }
    S.tk = tk;
    const { data: h } = await sb.from("nvc_hang").select("ma,ten,mau,cai_dat").eq("ma", tk.nvc).maybeSingle();
    S.hang = h || { ma: tk.nvc, ten: tk.nvc, mau: "" };
    datHinhThuc(S.hang.cai_dat);
    document.title = `${S.hang.ten} — Đơn giao`;
    $("h-ten").textContent = `🚚 ${S.hang.ten} — đơn kho giao`;
    $("man-dn").classList.add("hidden"); $("man-chinh").classList.remove("hidden");
    datHdr();
    docNgay();
    $("l-tu").value = S.tu; $("l-den").value = S.den; $("l-tu").min = MOC; $("l-den").min = MOC; veNhanh();
    $("t-mau-ma").textContent = maBao(1);
    await taiDu(true);
    taiThem();
    taiPhanHoi();
    window.thieuVao(false);
    ganTb();
    henLamMoi();
  }

  // ── TẢI ĐƠN ──
  async function layHet(q) {
    const ra = [];
    for (let i = 0; ; i += 1000) {
      const { data, error } = await q().range(i, i + 999);
      if (error) throw error;
      ra.push(...data);
      if (data.length < 1000) return ra;
    }
  }
  // (02/12) id đơn đổi từ số dòng sang mã bill; tải dần không thấy dòng bị đổi / xoá → bỏ dòng id cũ cùng mã bill.
  const maBill = (r) => String((r.du_lieu || {}).mb || "").trim();
  function boIdCu(r) {
    const mb = maBill(r);
    if (!mb || String(r.id).split("~")[0] !== mb) return;
    S.rows.forEach((x, id) => {
      if (id !== r.id && String(id).split("~")[0] !== mb && maBill(x) === mb) { S.rows.delete(id); S.chon.delete(id); }
    });
  }
  async function taiDu(dau) {
    $("b-tai-lai").disabled = true;
    if (dau) { S.dangTai = true; ve(); }
    try {
      const { data: lan } = await sb.from("nvc_lan_day").select("luc").order("id", { ascending: false }).limit(1);
      $("h-cap-nhat").textContent = lan && lan[0] ? `Kho cập nhật lúc ${gio(lan[0].luc)} · ${S.tk.ho_ten || S.tk.username}` : (S.tk.ho_ten || S.tk.username);
      let rows;
      const xem = () => sb.from("nvc_v_don").select(COT).eq("nvc", S.hang.ma);   // kho xem mọi nhà xe → lọc nhà xe đang chọn
      if (dau) {
        rows = await layHet(() => xem()
          .or(`can_xem.eq.true,ngay_xe.is.null,and(ngay_xe.gte.${S.tu},ngay_xe.lte.${S.den})`).order("ngay_xe").order("id"));
        S.rows.clear();
      } else {
        rows = await layHet(() => xem().or(`cap_nhat.gt.${S.moc || MOC},xn_luc.gt.${S.mocXn || MOC}`).order("id"));
      }
      rows.forEach((r) => {
        if (!dau) boIdCu(r);
        if (!dau && !S.rows.has(r.id) && !r.can_xem && r.ngay_xe && (r.ngay_xe < S.tu || r.ngay_xe > S.den)) return;
        S.rows.set(r.id, r);
        if (r.cap_nhat > S.moc) S.moc = r.cap_nhat;
        if (r.xn_luc && r.xn_luc > S.mocXn) S.mocXn = r.xn_luc;
      });
      if (!dau && rows.length) toast(`↻ ${rows.length} đơn vừa thay đổi`);
      capNhatGoiY();
      ve();
    } catch (e) {
      if (/JWT|token/i.test(e.message || "")) { hienDn("Phiên đăng nhập hết hạn — đăng nhập lại"); return; }
      toast("Lỗi tải đơn: " + (e.message || e), 6000);
    } finally {
      $("b-tai-lai").disabled = false;
      if (dau) { S.dangTai = false; ve(); }
    }
  }
  $("b-tai-lai").onclick = () => { taiDu(false); window.thieuTai(); };

  // ── TRẠNG THÁI · LỌC ──
  const ttCua = (r) => (r.huy ? (r.can_xem ? "huy" : "huy_da") : r.xn_ban == null ? "moi" : r.xn_ban < r.ban ? "doi" : "da");
  const NHAN = { moi: "Mới", doi: "Có đổi", huy: "Đã huỷ", da: "✓ Đã ghi nhận", huy_da: "Huỷ (đã xem)" };
  const trongKhoang = (r) => !r.ngay_xe || (r.ngay_xe >= S.tu && r.ngay_xe <= S.den);
  const khopQ = (r) => {
    if (!S.q) return true;
    const d = r.du_lieu || {};
    return khongDau([d.mb, d.kh, d.q, d.dc, d.kv, d.ht, d.xc, d.lx, d.g1, d.g2, d.goc, d.f].join(" ")).includes(S.q);
  };
  const khopHt = (r) => !S.ht || (r.du_lieu || {}).nh === S.ht;
  const dl = (r) => r.du_lieu || {};
  const THU_TT = { moi: 0, doi: 1, huy: 2, da: 3, huy_da: 4 };
  const KHOA = { mb: (r) => dl(r).mb, q: (r) => dl(r).q, dc: (r) => dl(r).dc, kv: (r) => dl(r).kv, ht: (r) => dl(r).ht || dl(r).pp,
    nq: (r) => dl(r).nq, kg: (r) => Number(dl(r).kg) || 0, m3: (r) => Number(dl(r).m3) || 0, tt: (r) => THU_TT[ttCua(r)] };
  const soSanh = (a, b) => (typeof a === "number" ? a - b : String(a || "").localeCompare(String(b || ""), "vi", { numeric: true }));
  function loc() {
    const tat = [...S.rows.values()];
    const can = tat.filter((r) => r.can_xem);
    const dem = { can: can.length, moi: can.filter((r) => ttCua(r) === "moi").length, doi: can.filter((r) => ttCua(r) === "doi").length,
      huy: can.filter((r) => ttCua(r) === "huy").length,
      tat: tat.filter((r) => !r.huy && trongKhoang(r)).length, da: tat.filter((r) => ttCua(r) === "da").length };
    const theo = { can: can, moi: can.filter((r) => ttCua(r) === "moi"), doi: can.filter((r) => ttCua(r) === "doi"),
      huy: can.filter((r) => ttCua(r) === "huy"), tat: tat.filter((r) => trongKhoang(r) && (!r.huy || r.can_xem)),
      da: tat.filter((r) => ttCua(r) === "da") }[S.loc] || [];
    const k = KHOA[S.sx.k], huong = S.sx.lui ? -1 : 1;
    // Mặc định ngày giao MỚI nhất lên trên (nút 📅 đảo lại); đơn chưa có ngày luôn ở cuối
    const soNgay = (a, b) => (!a.ngay_xe || !b.ngay_xe ? !a.ngay_xe - !b.ngay_xe : a.ngay_xe.localeCompare(b.ngay_xe) * (S.cuTruoc ? 1 : -1));
    return { dem, ds: theo.filter((r) => khopQ(r) && khopHt(r)).sort((a, b) => soNgay(a, b)
      || (k ? soSanh(k(a), k(b)) * huong : 0)
      || (dl(a).xc || dl(a).ht || "").localeCompare(dl(b).xc || dl(b).ht || "", "vi")
      || (dl(a).ts || "").localeCompare(dl(b).ts || "")) };
  }

  // ── VẼ ──
  const DOI_TRUONG = [["mb", "Mã bill"], ["q", "Tên quán"], ["dc", "Địa chỉ"], ["kv", "Khu vực"], ["kg", "KG"], ["m3", "M3"],
    ["ht", "Chuyến / hình thức"], ["lx", "Loại xe"], ["nx", "Ngày giao xe"], ["nq", "Ngày giao quán"], ["g1", "Ghi chú 1"], ["g2", "Ghi chú 2"]];
  function chuDoi(r) {
    const a = r.cu || {}, b = r.du_lieu || {};
    return DOI_TRUONG.filter(([k]) => String(a[k] ?? "") !== String(b[k] ?? ""))
      .map(([k, t]) => `${t}: ${(k === "nx" || k === "nq" ? vn(a[k]) : a[k]) || "—"} → ${(k === "nx" || k === "nq" ? vn(b[k]) : b[k]) || "—"}`).join(" · ");
  }
  function ve() {
    const { dem, ds } = loc();
    const tk = $("tk"); tk.innerHTML = "";
    [["can", "Cần xem", "moi"], ["moi", "Mới", "moi"], ["doi", "Có đổi", "doi"], ["huy", "Mới huỷ", "huy"],
      ["tat", "Tất cả", ""], ["da", "Đã ghi nhận", "da"]].forEach(([k, chu, lop]) => {
      const b = el("button", lop + (S.loc === k ? " on" : ""));
      b.appendChild(el("span", null, chu)); b.appendChild(el("b", null, S.dangTai ? "…" : String(dem[k])));
      b.onclick = () => { S.loc = k; S.chon.clear(); ve(); };
      tk.appendChild(b);
    });
    document.querySelectorAll("#cot-dau [data-k]").forEach((b) => {
      const on = S.sx.k === b.dataset.k;
      b.classList.toggle("sx", on); b.dataset.huong = on ? (S.sx.lui ? "▼" : "▲") : "";
    });
    S.thuTu = ds.map((r) => r.id);
    const tatCb = $("cd-cb"), soChon = ds.filter((r) => S.chon.has(r.id)).length;
    tatCb.checked = !!ds.length && soChon === ds.length; tatCb.indeterminate = !!soChon && soChon < ds.length;
    const bang = $("bang"); bang.innerHTML = "";
    if (S.dangTai) {                      // mở lại trang: chưa tải xong thì KHÔNG báo "không có đơn" / cho bấm Excel
      bang.appendChild(el("div", "trong", "⏳ Đang tải đơn…"));
      $("b-ghi-nhan").disabled = true; $("b-excel").disabled = true; $("b-bo-ghi").classList.add("hidden");
      $("b-ghi-nhan").textContent = "✓ Ghi nhận"; $("b-excel").textContent = "📥 Tải Excel"; $("hd-chu").textContent = "";
      return;
    }
    if (!ds.length) {
      bang.appendChild(el("div", "trong", S.loc === "can" ? "✓ Không còn đơn nào cần xem — đã ghi nhận hết." : "Không có đơn nào."));
    } else {
      const nhom = new Map();
      ds.forEach((r) => { const k = r.ngay_xe || ""; if (!nhom.has(k)) nhom.set(k, []); nhom.get(k).push(r); });
      nhom.forEach((rs, ngay) => {
        const h = el("div", "ngay");
        const cb = el("input"); cb.type = "checkbox"; cb.checked = rs.every((r) => S.chon.has(r.id));
        cb.title = "Chọn cả ngày";
        cb.onchange = () => { rs.forEach((r) => (cb.checked ? S.chon.add(r.id) : S.chon.delete(r.id))); ve(); };
        const lb = el("label"); lb.appendChild(cb);
        lb.appendChild(el("b", null, ngay ? `${THU[new Date(ngay + "T00:00:00").getDay()]} ${vn(ngay)}` : "Chưa có ngày giao xe"));
        h.appendChild(lb);
        const song = rs.filter((r) => !r.huy);
        h.appendChild(el("span", "tong", `${song.length} đơn · ${so(song.reduce((s, r) => s + (Number(r.du_lieu.kg) || 0), 0))} kg · ${so(song.reduce((s, r) => s + (Number(r.du_lieu.m3) || 0), 0), 3)} m3`));
        const moi = rs.filter((r) => r.can_xem).length;
        if (moi) h.appendChild(el("span", "the moi", `${moi} cần xem`));
        const cp = el("button", "nut-nho", "📋 Sao chép ngày"); cp.type = "button";
        cp.title = "Chép danh sách đơn của ngày này (gửi tài xế qua Zalo)";
        cp.onclick = () => saoChep(chuNgay(ngay, song), `Đã chép ${song.length} đơn ngày ${vn(ngay) || "chưa có ngày"}`);
        h.appendChild(cp);
        bang.appendChild(h);
        rs.forEach((r, i) => bang.appendChild(dongDon(r, i + 1)));
      });
    }
    const chon = ds.filter((r) => S.chon.has(r.id));
    const canGhi = (chon.length ? chon : ds).filter((r) => r.can_xem);
    const chuGhi = S.loc === "huy" ? "✓ Xác nhận huỷ" : "✓ Ghi nhận";
    $("b-ghi-nhan").textContent = canGhi.length ? `${chuGhi} ${canGhi.length} đơn${chon.length ? " đã chọn" : ""}` : chuGhi;
    $("b-ghi-nhan").disabled = !canGhi.length;
    // Bỏ ghi nhận chỉ hiện khi đang xem "đã ghi nhận" hoặc đã tick chọn — tránh bấm nhầm bỏ cả danh sách
    const boGhi = (chon.length ? chon : ds).filter((r) => r.xn_ban != null && !r.can_xem);
    $("b-bo-ghi").classList.toggle("hidden", !boGhi.length || (!chon.length && S.loc !== "da"));
    $("b-bo-ghi").textContent = `↩ Bỏ ghi nhận ${boGhi.length} đơn`;
    const xuat = (chon.length ? chon : ds).filter((r) => !r.huy);
    $("b-excel").textContent = `📥 Tải Excel (${xuat.length} đơn)`;
    $("b-excel").disabled = !xuat.length;
    $("hd-chu").textContent = chon.length ? `Đã chọn ${chon.length} đơn` : `${ds.length} đơn — bấm vào đơn để xem chi tiết, gọi quán, chỉ đường`;
  }
  // PC: 1 đơn = 1 hàng như bảng tính (cột thẳng hàng với tiêu đề #cot-dau); điện thoại: CSS gộp còn 2 dòng (.c-phu).
  // Chi tiết đầy đủ khi bấm vào đơn.
  function dongDon(r, stt) {
    const d = dl(r), tt = ttCua(r), phs = S.ph.get(r.id) || [];
    const row = el("div", `dong luoi st-${tt}${S.chon.has(r.id) ? " da-chon" : ""}`);
    row.tabIndex = 0; row.dataset.id = r.id;
    row.onclick = (e) => { if (e.target.closest("input,button,a")) return; moChiTiet(r); };
    row.onkeydown = phimDong;
    const o = (cls, chu, goiY) => { const c = el("span", cls, chu); if (goiY) c.title = goiY; row.appendChild(c); return c; };
    const cb = el("input"); cb.type = "checkbox"; cb.checked = S.chon.has(r.id); cb.setAttribute("aria-label", "Chọn đơn");
    cb.onclick = (e) => chonDon(r.id, cb.checked, e.shiftKey);
    o("c-cb").appendChild(cb);
    o("c-stt", String(stt));
    // tên file đơn (Pending Dry 07-12-2026…) dưới mã bill → biết bill nằm trong file nào
    const tenF = (d.f || "").replace(/\.xls[xm]?$/i, "");
    o("c-mb mb", d.mb || "—", [d.mb, d.f].filter(Boolean).join("\n")).appendChild(el("small", "f", tenF));
    const q = o("c-q", null, [d.q, d.g1, d.g2].filter(Boolean).join("\n"));
    q.appendChild(el("b", "ten", d.q || "(không tên)"));
    if (d.g1 || d.g2) q.appendChild(el("span", "ghi", " 📝"));
    o("c-dc", d.dc || "", d.dc);
    o("c-kv", d.kv || "", d.kv);
    const ht = [d.ht || d.pp, d.lx].filter(Boolean).join(" · ");
    o("c-ht", ht, ht);
    o("c-nq", d.nq ? vn(d.nq).slice(0, 5) : "", d.nq ? "Giao quán " + vn(d.nq) : "");
    o("c-kg so", so(d.kg)); o("c-m3 so", so(d.m3, 3));
    const chip = () => el("span", "the " + tt.replace("_da", ""), NHAN[tt]);
    const phChu = phs.length ? (phs[0].trang_thai === "moi" ? "💬 chờ kho" : "💬 kho đã xem") : "";
    const ttc = o("c-tt", null, phChu);
    ttc.appendChild(chip());
    if (phs.length) ttc.appendChild(el("span", "ph-" + phs[0].trang_thai, " 💬"));
    const phu = o("c-phu");
    if (tt !== "da") { phu.appendChild(chip()); phu.appendChild(document.createTextNode(" ")); }
    phu.appendChild(document.createTextNode([d.mb, d.kv, ht, d.nq && d.nq !== r.ngay_xe ? `giao quán ${vn(d.nq).slice(0, 5)}` : "", tenF]
      .filter(Boolean).join(" · ")));
    if (phs.length) phu.appendChild(el("span", "ph-" + phs[0].trang_thai, " · " + phChu));
    if (tt === "doi" && r.cu) { const ct = chuDoi(r); if (ct) row.appendChild(el("div", "doi-chi-tiet", `Đổi: ${ct}`)); }
    return row;
  }
  // Shift + bấm ô chọn = chọn liền một dải (như Excel); ↑↓ chuyển đơn, Space chọn, Enter xem chi tiết
  function chonDon(id, on, dai) {
    const a = S.thuTu.indexOf(S.neo), b = S.thuTu.indexOf(id);
    (dai && a >= 0 && b >= 0 ? S.thuTu.slice(Math.min(a, b), Math.max(a, b) + 1) : [id]).forEach((x) => (on ? S.chon.add(x) : S.chon.delete(x)));
    S.neo = id; ve();
  }
  const veDong = (id) => { const e = [...$("bang").querySelectorAll(".dong")].find((x) => x.dataset.id === id); if (e) e.focus(); };
  function phimDong(e) {
    const row = e.currentTarget, id = row.dataset.id;
    if (e.target !== row) return;
    // preventDefault: thiếu nó, cú Enter này "bấm" luôn nút ✕ vừa nhận focus trong hộp chi tiết → hộp đóng ngay
    if (e.key === "Enter") { e.preventDefault(); moChiTiet(S.rows.get(id)); }
    else if (e.key === " ") { e.preventDefault(); chonDon(id, !S.chon.has(id), e.shiftKey); veDong(id); }
    else if (e.key === "ArrowDown" || e.key === "ArrowUp") {
      e.preventDefault();
      const ds = [...$("bang").querySelectorAll(".dong")], x = ds[ds.indexOf(row) + (e.key === "ArrowDown" ? 1 : -1)];
      if (x) x.focus();
    }
  }
  document.querySelectorAll("#cot-dau [data-k]").forEach((b) => {
    b.onclick = () => {                     // bấm 1: tăng dần · 2: giảm dần · 3: về thứ tự mặc định
      const k = b.dataset.k;
      S.sx = S.sx.k !== k ? { k, lui: false } : S.sx.lui ? { k: "", lui: false } : { k, lui: true };
      ve();
    };
  });
  $("cd-cb").onchange = () => { const on = $("cd-cb").checked; loc().ds.forEach((r) => (on ? S.chon.add(r.id) : S.chon.delete(r.id))); ve(); };
  $("b-in").onclick = () => { document.body.classList.toggle("in-chon", S.chon.size > 0); window.print(); };
  const datHdr = () => document.documentElement.style.setProperty("--hdr", `${document.querySelector("header").offsetHeight}px`);
  addEventListener("resize", datHdr);

  // ── 🔎 CHI TIẾT 1 ĐƠN + TÁC VỤ: gọi quán, chỉ đường, sao chép, phản hồi, ghi nhận / bỏ ghi nhận ──
  const sdt = (s) => String(s || "").replace(/[^\d+]/g, "");
  const chuDon = (r, stt) => {
    const d = r.du_lieu || {};
    return [`${stt ? stt + ". " : ""}${d.q || "(không tên)"}${d.mb ? " — " + d.mb : ""}`, d.dc && `   📍 ${d.dc}`,
      `   ${so(d.kg)} kg · ${so(d.m3, 3)} m3${d.ht || d.pp ? " · " + (d.ht || d.pp) : ""}${d.nq ? " · giao quán " + vn(d.nq) : ""}`,
      d.dt && `   📞 ${d.dt}`, d.g1 && `   📝 ${d.g1}`].filter(Boolean).join("\n");
  };
  const chuNgay = (ngay, rs) => [`📅 ${ngay ? THU[new Date(ngay + "T00:00:00").getDay()] + " " + vn(ngay) : "Chưa có ngày giao xe"} — ${rs.length} đơn · `
    + `${so(rs.reduce((s, r) => s + (Number(r.du_lieu.kg) || 0), 0))} kg · ${so(rs.reduce((s, r) => s + (Number(r.du_lieu.m3) || 0), 0), 3)} m3`,
  ...rs.map((r, i) => chuDon(r, i + 1))].join("\n");
  async function saoChep(chu, bao) {
    try { await navigator.clipboard.writeText(chu); }
    catch (e) {                           // http / trình duyệt cũ: chép kiểu cũ
      const t = el("textarea"); t.value = chu; t.style.cssText = "position:fixed;opacity:0"; document.body.appendChild(t);
      t.select(); try { document.execCommand("copy"); } catch (er) { /* */ } t.remove();
    }
    toast("📋 " + bao);
  }
  let ctDon = null;
  function moChiTiet(r) {
    ctDon = r;
    const d = r.du_lieu || {}, tt = ttCua(r);
    $("ct-ten").textContent = d.q || "(không tên)";
    const st = $("ct-tt"); st.className = "the " + tt.replace("_da", ""); st.textContent = NHAN[tt];
    $("ct-mb").textContent = d.mb || "";
    const g = $("ct-ds"); g.innerHTML = "";
    [["Địa chỉ", d.dc], ["Khu vực", d.kv], ["Mã KH", d.kh], ["Số lượng", `${so(d.kg)} kg · ${so(d.m3, 3)} m3`],
      ["Chuyến / hình thức", [d.ht || d.pp, d.lx].filter(Boolean).join(" · ")], ["Giao xe", vn(d.nx)], ["Giao quán", vn(d.nq)],
      ["Ghi chú 1", d.g1], ["Ghi chú 2", d.g2], ["Số ĐT quán", d.dt], ["NVC gốc", d.goc], ["File", d.f],
      ["Lên web", r.len_web ? gio(r.len_web) + (r.ban > 1 && r.cap_nhat ? ` · ${r.huy ? "huỷ" : "sửa"} ${gio(r.cap_nhat)}` : "") : ""],
      ["Ghi nhận", r.xn_ban != null ? `${r.xn_nguoi || ""} · ${gio(r.xn_luc)}${r.can_xem ? " (bản cũ)" : ""}` : "chưa"]]
      .filter(([, v]) => v).forEach(([k, v]) => { g.appendChild(el("dt", null, k)); g.appendChild(el("dd", null, v)); });
    const doi = tt === "doi" && r.cu ? chuDoi(r) : "";
    $("ct-doi").textContent = doi ? `Đổi: ${doi}` : ""; $("ct-doi").classList.toggle("hidden", !doi);
    const phs = S.ph.get(r.id) || [];
    $("ct-ph").textContent = phs.length ? phs.map((x) => `${gio(x.tao_luc)} · ${chuPh(x)}`).join("\n") : "";
    $("ct-ph").classList.toggle("hidden", !phs.length);
    const goi = $("ct-goi"); goi.classList.toggle("hidden", !sdt(d.dt)); goi.href = "tel:" + sdt(d.dt);
    $("ct-ban-do").href = "https://www.google.com/maps/search/?api=1&query=" + encodeURIComponent(d.dc || [d.q, d.kv].filter(Boolean).join(", "));  // khu vực là mã tuyến nội bộ (Quận 3a) — chỉ ghép khi thiếu địa chỉ
    $("ct-ghi").classList.toggle("hidden", !r.can_xem); $("ct-ghi").textContent = r.huy ? "✓ Xác nhận huỷ" : "✓ Ghi nhận";
    $("ct-bo").classList.toggle("hidden", !(r.xn_ban != null && !r.can_xem));
    if (!$("d-ct").open) $("d-ct").showModal();
  }
  $("ct-dong").onclick = () => $("d-ct").close();
  $("ct-chep").onclick = () => ctDon && saoChep(chuDon(ctDon), "Đã chép thông tin đơn");
  $("ct-phan-hoi").onclick = () => { if (!ctDon) return; $("d-ct").close(); moPhanHoi(ctDon); };
  $("ct-thieu").onclick = () => { if (!ctDon) return; $("d-ct").close(); window.thieuBaoTuDon(ctDon, S.kho ? S.hang.ma : ""); };
  async function doiGhiNhan(r, ghi) {
    const { error } = await sb.rpc(ghi ? "nvc_ghi_nhan" : "nvc_bo_ghi_nhan", { p_ids: [r.id] });
    if (error) { toast("Lỗi: " + error.message, 6000); return; }
    Object.assign(r, ghi ? { xn_ban: r.ban, xn_nguoi: S.tk.ho_ten || S.tk.username, xn_luc: new Date().toISOString(), can_xem: false }
      : { xn_ban: null, xn_nguoi: null, xn_luc: null, can_xem: true });
    toast(ghi ? "✓ Đã ghi nhận đơn" : "↩ Đã bỏ ghi nhận đơn");
    ve(); moChiTiet(r);
  }
  $("ct-ghi").onclick = () => ctDon && doiGhiNhan(ctDon, true);
  $("ct-bo").onclick = () => ctDon && confirm("Bỏ ghi nhận đơn này? Đơn sẽ về lại \"cần xem\".") && doiGhiNhan(ctDon, false);

  // ── 💬 PHẢN HỒI THEO ĐƠN (không lấy / ghi chú) · ↩ BỎ GHI NHẬN · GỢI Ý QUÁN ──
  const chuPh = (x) => `${x.loai === "khong_lay" ? "🚫 Báo không lấy" : "📝 Ghi chú"}${x.noi_dung ? ": " + x.noi_dung : ""} · `
    + `${x.trang_thai === "moi" ? "⏳ chờ kho xem" : "✓ kho đã xem"}${x.kho_tra_loi ? " — Kho: " + x.kho_tra_loi : ""}`;
  async function taiPhanHoi() {
    const { data, error } = await sb.from("nvc_phan_hoi").select("id,don_id,loai,noi_dung,tao_luc,trang_thai,kho_tra_loi")
      .eq("nvc", S.hang.ma).order("tao_luc", { ascending: false }).limit(500);
    if (error) return;                      // web chưa cài phản hồi → bỏ qua, không làm phiền nhà xe
    S.ph.clear();
    (data || []).forEach((x) => { if (!S.ph.has(x.don_id)) S.ph.set(x.don_id, []); S.ph.get(x.don_id).push(x); });
    if (!S.dangTai) ve();
  }
  let phDon = null;
  function moPhanHoi(r) {
    phDon = r;
    const d = r.du_lieu || {};
    $("ph-don").textContent = [d.q || "(không tên)", d.mb, r.ngay_xe ? "giao xe " + vn(r.ngay_xe) : "", r.huy ? "đã huỷ" : ""].filter(Boolean).join(" · ");
    $("ph-nd").value = ""; $("ph-loi").textContent = "";
    const box = $("ph-cu"); box.innerHTML = "";
    (S.ph.get(r.id) || []).forEach((x) => {
      const c = el("div", "ph-muc");
      c.appendChild(el("span", null, `${gio(x.tao_luc)} · ${chuPh(x)}`));
      if (x.trang_thai === "moi") {
        const b = el("button", "nut-ph", "Rút lại"); b.type = "button";
        b.onclick = async () => {
          const { error } = await sb.rpc("nvc_rut_phan_hoi", { p_id: x.id });
          if (error) { $("ph-loi").textContent = error.message; return; }
          await taiPhanHoi(); moPhanHoi(r);
        };
        c.appendChild(b);
      }
      box.appendChild(c);
    });
    if ($("d-ct").open) $("d-ct").close();
    if (!$("d-ph").open) $("d-ph").showModal();
  }
  $("ph-dong").onclick = () => $("d-ph").close();
  $("f-ph").onsubmit = async (e) => {
    e.preventDefault();
    if (!phDon) return;
    const loai = (document.querySelector('input[name="ph-loai"]:checked') || {}).value || "ghi_chu";
    const nd = $("ph-nd").value.trim();
    if (loai === "ghi_chu" && !nd) { $("ph-loi").textContent = "Nhập nội dung ghi chú"; return; }
    $("ph-gui").disabled = true;
    const { error } = await sb.rpc("nvc_gui_phan_hoi", { p_id: phDon.id, p_loai: loai, p_noi_dung: nd });
    $("ph-gui").disabled = false;
    if (error) { $("ph-loi").textContent = error.message; return; }
    $("d-ph").close();
    toast("✓ Đã gửi phản hồi — kho sẽ kiểm tra và báo lại");
    taiPhanHoi();
  };
  $("b-bo-ghi").onclick = async () => {
    const { ds } = loc();
    const chon = ds.filter((r) => S.chon.has(r.id));
    const ids = (chon.length ? chon : ds).filter((r) => r.xn_ban != null && !r.can_xem).map((r) => r.id);
    if (!ids.length || !confirm(`Bỏ ghi nhận ${ids.length} đơn? Các đơn này sẽ về lại "cần xem".`)) return;
    $("b-bo-ghi").disabled = true;
    const { data, error } = await sb.rpc("nvc_bo_ghi_nhan", { p_ids: ids });
    $("b-bo-ghi").disabled = false;
    if (error) { toast("Lỗi bỏ ghi nhận: " + error.message, 6000); return; }
    ids.forEach((id) => { const r = S.rows.get(id); if (r) Object.assign(r, { xn_ban: null, xn_nguoi: null, xn_luc: null, can_xem: true }); });
    S.chon.clear();
    toast(`↩ Đã bỏ ghi nhận ${data} đơn`);
    ve();
  };
  // Gợi ý tên quán / địa chỉ lấy từ chính các đơn đã tải (không tải thêm gì)
  function capNhatGoiY() {
    const m = new Map();
    S.rows.forEach((r) => { const d = r.du_lieu || {}; if (d.q && !m.has(d.q)) m.set(d.q, d.dc || ""); });
    S.goiY = m;
    const dq = $("ds-quan"), dd = $("ds-dc"), dcs = new Set();
    dq.innerHTML = ""; dd.innerHTML = "";
    [...m.keys()].sort((a, b) => a.localeCompare(b, "vi")).slice(0, 800).forEach((q) => {
      const o = el("option"); o.value = q; if (m.get(q)) { o.label = m.get(q); dcs.add(m.get(q)); }
      dq.appendChild(o);
    });
    [...dcs].slice(0, 800).forEach((v) => { const o = el("option"); o.value = v; dd.appendChild(o); });
  }
  $("t-q").addEventListener("change", () => {
    const dc = S.goiY.get($("t-q").value.trim());
    if (dc && !$("t-dc").value.trim()) $("t-dc").value = dc;
  });
  $("l-ht").onchange = () => { S.ht = $("l-ht").value; S.chon.clear(); ve(); };

  // ── LỌC NGÀY / TÌM ──
  // Khoảng ngày nhớ theo TỪNG tài khoản trên máy này tới khi chọn lại: bấm nút nhanh → nhớ tên nút (mai mở "Hôm nay"
  // vẫn là ngày mai đó), chọn tay → nhớ đúng ngày đã chọn.
  const khoaNgay = () => `nvc-ngay:${S.tk.username}`;
  function docNgay() {
    let v = null;
    try { v = JSON.parse(localStorage.getItem(khoaNgay()) || "null"); } catch (e) { /* */ }
    const n = v && NHANH.find((x) => x[0] === v.n);
    S.nhanh = n ? n[0] : "";
    const [tu, den] = n ? [congNgay(n[1]), congNgay(n[2])] : v && v.tu && v.den ? [v.tu, v.den] : [congNgay(-2), congNgay(7)];
    S.tu = tu < MOC ? MOC : tu; S.den = den < S.tu ? S.tu : den;
    try { S.cuTruoc = localStorage.getItem(`nvc-cu-truoc:${S.tk.username}`) === "1"; } catch (e) { S.cuTruoc = false; }
    veThuTu();
  }
  function veThuTu() { $("l-thu-tu").textContent = S.cuTruoc ? "📅 Ngày cũ trước" : "📅 Ngày mới trước"; }
  $("l-thu-tu").onclick = () => {
    S.cuTruoc = !S.cuTruoc;
    try { localStorage.setItem(`nvc-cu-truoc:${S.tk.username}`, S.cuTruoc ? "1" : "0"); } catch (e) { /* */ }
    veThuTu(); ve();
  };
  function veNhanh() { $("l-nhanh").querySelectorAll("button").forEach((b) => b.classList.toggle("on", b.textContent === S.nhanh)); }
  const doiNgay = (nhanh) => {
    S.tu = $("l-tu").value || MOC; S.den = $("l-den").value || S.tu;
    if (S.tu < MOC) S.tu = MOC;
    S.nhanh = typeof nhanh === "string" ? nhanh : "";
    try { localStorage.setItem(khoaNgay(), JSON.stringify(S.nhanh ? { n: S.nhanh } : { tu: S.tu, den: S.den })); } catch (e) { /* */ }
    veNhanh();
    if (S.loc !== "can" && S.loc !== "moi" && S.loc !== "doi" && S.loc !== "huy") S.chon.clear();
    taiDu(true);
  };
  $("l-tu").onchange = doiNgay; $("l-den").onchange = doiNgay;
  NHANH.forEach(([t, a, b]) => {
    const n = el("button", null, t); n.type = "button";
    n.onclick = () => { $("l-tu").value = congNgay(a) < MOC ? MOC : congNgay(a); $("l-den").value = congNgay(b); S.loc = "tat"; doiNgay(t); };
    $("l-nhanh").appendChild(n);
  });
  let henQ = null;
  $("l-q").oninput = () => { clearTimeout(henQ); henQ = setTimeout(() => { S.q = khongDau($("l-q").value.trim()); ve(); }, 200); };

  // ── ✓ GHI NHẬN · 📥 EXCEL ──
  $("b-ghi-nhan").onclick = async () => {
    const { ds } = loc();
    const chon = ds.filter((r) => S.chon.has(r.id));
    const ids = (chon.length ? chon : ds).filter((r) => r.can_xem).map((r) => r.id);
    if (!ids.length) return;
    $("b-ghi-nhan").disabled = true;
    const { data, error } = await sb.rpc("nvc_ghi_nhan", { p_ids: ids });
    if (error) { toast("Lỗi ghi nhận: " + error.message, 6000); $("b-ghi-nhan").disabled = false; return; }
    const luc = new Date().toISOString(), ai = S.tk.ho_ten || S.tk.username;
    ids.forEach((id) => { const r = S.rows.get(id); if (r) Object.assign(r, { xn_ban: r.ban, xn_nguoi: ai, xn_luc: luc, can_xem: false }); });
    S.chon.clear();
    toast(`✓ Đã ghi nhận ${data} đơn`);
    ve();
  };
  $("b-excel").onclick = async () => {
    const { ds } = loc();
    const chon = ds.filter((r) => S.chon.has(r.id));
    const xuat = (chon.length ? chon : ds).filter((r) => !r.huy);
    const b = $("b-excel"), cu = b.textContent;
    b.disabled = true; b.textContent = "⏳ Đang tạo Excel…";
    try { const kq = await window.xuatExcelNvc(xuat, S.hang); toast(`📥 ${kq.ten} · ${kq.so_don} đơn · ${kq.so_sheet} sheet`); }
    catch (e) { toast(e.message || String(e), 6000); }
    finally { b.disabled = false; b.textContent = cu; }
  };

  // ── ➕ BÁO ĐƠN THIẾU ──
  function moTab(t, tai = true) {
    document.querySelectorAll(".tab button").forEach((x) => x.classList.toggle("on", x.dataset.tab === t));
    ["don", "them", "thieu"].forEach((k) => $("tab-" + k).classList.toggle("hidden", k !== t));
    if (tai && t === "them") taiThem();
    if (tai && t === "thieu") window.thieuTai();
  }
  document.querySelectorAll(".tab button").forEach((b) => { b.onclick = () => moTab(b.dataset.tab); });
  // Hình thức / loại xe theo CÀI ĐẶT app của nhà xe này (app đẩy lên nvc_hang.cai_dat); chưa có thì dùng danh sách mặc định của app
  const HT_MAC_DINH = ["KG", "M3", "Xe chuyến", "Thu hồi hàng", "BHX"];
  const XE_MAC_DINH = ["Xe Van", "Xe 1T2", "Xe 1T4", "Xe 2 Tấn", "Xe 3 Tấn", "Xe 5 Tấn", "Xe 10 Tấn", "Xe 15 Tấn", "Khác"];
  function datHinhThuc(cd) {
    const ht = (cd && cd.ht && cd.ht.length ? cd.ht : HT_MAC_DINH), xe = (cd && cd.xe && cd.xe.length ? cd.xe : XE_MAC_DINH);
    const s = $("t-ht"), l = $("t-lx");
    s.innerHTML = ""; s.appendChild(new Option("— Chọn hình thức —", "")); ht.forEach((x) => s.appendChild(new Option(x, x)));
    l.innerHTML = ""; l.appendChild(new Option("— Chọn loại xe —", "")); xe.forEach((x) => l.appendChild(new Option(x, x)));
    s.onchange = () => { $("t-o-lx").classList.toggle("hidden", s.value !== "Xe chuyến"); if (s.value !== "Xe chuyến") l.value = ""; };
  }
  const TT_THEM = { moi: ["⏳ Chờ kho duyệt", "moi"], duyet: ["✓ Kho đã duyệt — chờ vào app", "doi"], da_keo: ["✓ Đã vào đơn", "da"],
    bo_qua: ["Kho bỏ qua", "huy"] };
  async function taiThem() {
    let q = sb.from("nvc_don_them").select("id,du_lieu,nguoi,tao_luc,trang_thai,xu_ly_luc,xu_ly_nguoi,ghi_chu_kho")
      .order("tao_luc", { ascending: false }).limit(200);
    if (S.kho) {                         // kho: theo nhà xe đang chọn ở thanh trên + bộ lọc trạng thái
      if (!S.hang || !S.hang.ma) return;
      q = q.eq("nvc", S.hang.ma);
      if ($("them-loc").value) q = q.eq("trang_thai", $("them-loc").value);
    }
    const { data, error } = await q;
    if (error) { toast("Lỗi tải đơn đã báo: " + error.message, 5000); return; }
    S.them = data || [];
    const moi = S.them.filter((x) => x.trang_thai === "moi").length;
    $("so-them").textContent = String(moi); $("so-them").classList.toggle("hidden", !moi);
    $("so-them").title = S.kho ? `${moi} đơn nhà xe báo thiếu chờ kho duyệt` : `${moi} đơn chờ kho duyệt`;
    if (S.kho) $("them-duyet-het").textContent = `✓ Duyệt tất cả đang chờ${moi ? ` (${moi})` : ""}`;
    const box = $("ds-them"); box.innerHTML = "";
    if (!S.them.length) { box.appendChild(el("p", "trong", S.kho ? `${S.hang.ten}: không có đơn báo thiếu nào ở mục này.` : "Chưa báo đơn thiếu nào.")); return; }
    S.them.forEach((x) => box.appendChild(theThem(x)));
  }
  function theThem(x) {
    const d = x.du_lieu || {}, c = el("div", "the-them " + x.trang_thai), a = el("div");
    const t = el("b", null, `${d.q || "(không tên)"}${d.mb ? " · " + d.mb : ""} `);
    if (d.ht) t.appendChild(el("span", "ht", d.ht + (d.lx ? " · " + d.lx : "")));
    a.appendChild(t);
    if (d.mbt && d.mbt !== d.mb) a.appendChild(el("small", "mb", `Mã báo: ${d.mbt}`));
    a.appendChild(el("small", null, [d.dc, d.nx ? "giao xe " + vn(d.nx) : "", d.kg ? `${d.kg} kg` : "", d.m3 ? `${d.m3} m3` : "", d.xe, d.g]
      .filter(Boolean).join(" · ")));
    a.appendChild(el("small", null, `Báo lúc ${gio(x.tao_luc)} · ${x.nguoi}`
      + (x.xu_ly_luc && x.trang_thai !== "moi" ? ` · Kho xử lý ${gio(x.xu_ly_luc)}${x.xu_ly_nguoi ? " · " + x.xu_ly_nguoi : ""}` : "")
      + (x.ghi_chu_kho ? ` · Kho: ${x.ghi_chu_kho}` : "")));
    c.appendChild(a);
    const b = el("div"), [chu, lop] = TT_THEM[x.trang_thai] || [x.trang_thai, ""];
    b.appendChild(el("span", "the " + lop, chu));
    const nh = el("div", "nut-them"), nut = (chu2, lop2, fn) => { const n = el("button", "nut " + lop2, chu2); n.type = "button"; n.onclick = fn; nh.appendChild(n); };
    if (!S.kho && x.trang_thai === "moi") {
      nut("Rút lại", "", async () => {
        if (!confirm("Rút lại đơn đã báo này?")) return;
        const { error: er } = await sb.rpc("nvc_rut_bao", { p_id: x.id });
        if (er) toast(er.message, 5000); else taiThem();
      });
    }
    if (S.kho) {
      if (x.trang_thai === "moi") {
        nut("✓ Duyệt", "xanh", () => xuLyThem([x.id], "duyet"));
        nut("✗ Bỏ qua", "", () => { const ly = prompt("Lý do bỏ qua (nhà xe sẽ thấy):", ""); if (ly !== null) xuLyThem([x.id], "bo_qua", ly); });
      }
      if (x.trang_thai === "duyet" || x.trang_thai === "bo_qua") nut("↩ Đưa lại chờ", "", () => xuLyThem([x.id], "moi"));
      nut("🗑 Xoá", "do", async () => {
        const vao = x.trang_thai === "da_keo" ? "\n\nĐơn này ĐÃ VÀO APP — lần app bấm “Cập nhật lên web” sau sẽ hỏi có xoá trong app không." : "";
        if (!confirm(`Xoá hẳn đơn báo thiếu ${d.mb || d.q || ""} trên web?${vao}`)) return;
        const { error: er } = await sb.rpc("nvc_kho_xoa_bao_them", { p_ids: [x.id] });
        if (er) toast(er.message, 5000); else { toast("🗑 Đã xoá đơn báo thiếu"); taiThem(); }
      });
    }
    if (nh.childNodes.length) b.appendChild(nh);
    c.appendChild(b);
    return c;
  }
  async function xuLyThem(ids, tt, ghi = "") {
    const { error } = await sb.rpc("nvc_kho_xu_ly_bao_them", { p_ids: ids, p_trang_thai: tt, p_nguoi: "", p_ghi_chu: ghi || "" });
    if (error) { toast(error.message, 5000); return; }
    toast({ duyet: `✓ Đã duyệt ${ids.length} đơn — mở app QuanLyChanhXe bấm 📥 để đưa vào đơn`, bo_qua: "Đã bỏ qua — nhà xe sẽ thấy lý do",
      moi: "↩ Đã đưa lại chờ duyệt" }[tt] || "Đã lưu", 5000);
    taiThem();
  }
  $("them-loc").onchange = () => taiThem();
  $("them-duyet-het").onclick = () => {
    const ids = S.them.filter((x) => x.trang_thai === "moi").map((x) => x.id);
    if (!ids.length) { toast("Không có đơn nào đang chờ duyệt"); return; }
    if (confirm(`Duyệt ${ids.length} đơn ${S.hang.ten} báo thiếu? App sẽ đưa các đơn này vào danh sách đơn.`)) xuLyThem(ids, "duyet");
  };
  function maBao(n) {
    const d = new Date();
    return `${(S.hang.ma || "").replace(/[^a-z0-9]/gi, "").slice(0, 3).toUpperCase()}-${p2(d.getDate())}${p2(d.getMonth() + 1)}`
      + `${String(d.getFullYear()).slice(2)}-${String(n).padStart(3, "0")}`;
  }
  // ⚡ Tự động: điền trước số đoán theo danh sách đã báo hôm nay; server cấp số chính thức khi gửi (2 người báo cùng lúc không trùng)
  $("t-mb-tu").onclick = () => {
    const hn = iso(new Date());
    S.mbTu = maBao(S.them.filter((x) => iso(new Date(x.tao_luc)) === hn).length + 1);
    $("t-mb").value = S.mbTu;
  };
  $("t-mb-dan").onclick = async () => {
    try {
      const t = ((await navigator.clipboard.readText()) || "").trim().split(/\r?\n/)[0].trim().slice(0, 60);
      if (!t) { toast("Chưa copy mã bill nào"); return; }
      $("t-mb").value = t; S.mbTu = "";
    } catch (er) {
      $("t-mb").focus();
      toast("Trình duyệt chưa cho dán tự động — bấm giữ ô mã bill rồi chọn Dán (máy tính: Ctrl+V)", 5000);
    }
  };
  $("f-them").onsubmit = async (e) => {
    e.preventDefault();
    const g = (id) => $(id).value.trim();
    const p = { mb: g("t-mb"), q: g("t-q"), dc: g("t-dc"), nx: g("t-nx"), kg: Number(g("t-kg")) || 0, m3: Number(g("t-m3")) || 0, xe: g("t-xe"), g: g("t-g"),
      ht: g("t-ht"), lx: g("t-ht") === "Xe chuyến" ? g("t-lx") : "" };
    if (!p.q && !p.mb) { $("t-loi").textContent = "Nhập tên quán hoặc mã bill"; return; }
    if (p.ht === "Xe chuyến" && !p.lx) { $("t-loi").textContent = "Chọn loại xe cho đơn xe chuyến"; return; }
    if (S.mbTu && p.mb === S.mbTu) p.tu_dong = true;
    $("t-nut").disabled = true; $("t-loi").textContent = "";
    const { data: idMoi, error } = await sb.rpc("nvc_bao_them", { p });
    $("t-nut").disabled = false;
    if (error) { $("t-loi").textContent = error.message; return; }
    ["t-mb", "t-q", "t-dc", "t-kg", "t-m3", "t-xe", "t-g", "t-ht", "t-lx"].forEach((id) => { $(id).value = ""; });
    $("t-o-lx").classList.add("hidden");
    S.mbTu = "";
    await taiThem();
    const d = (S.them.find((t) => t.id === idMoi) || {}).du_lieu || {};
    toast(p.tu_dong && d.mb ? `✓ Đã gửi báo đơn thiếu — mã bill ${d.mb}`
      : d.mbt ? `✓ Đã gửi báo đơn thiếu — mã báo ${d.mbt}` : "✓ Đã gửi báo đơn thiếu cho kho", 5000);
  };

  sb.auth.onAuthStateChange((ev) => { if (ev === "SIGNED_OUT") $("man-chinh").classList.add("hidden"); });
  // Đợi mọi script nạp xong (thieu.js sau app.js) — mạng tải tệp chậm mà Supabase trả lời nhanh thì vaoApp gọi thieuVao chưa có
  document.addEventListener("DOMContentLoaded", async () => {
    if (!CFG.url || !CFG.anonKey) { hienDn("Trang chưa cài kết nối (config.js)"); return; }
    // 📱 Quét QR kho gửi: link #dn=<base64url {u, p}> → đăng nhập thẳng, xoá ngay khỏi thanh địa chỉ (phần sau # không gửi
    // lên máy chủ). Kho "Đổi mật khẩu" = QR cũ hết hiệu lực.
    const m = location.hash.match(/^#dn=([\w-]+)/);
    if (m) {
      history.replaceState(null, "", location.pathname + location.search);
      try {
        const s = m[1].replace(/-/g, "+").replace(/_/g, "/");
        const { u, p } = JSON.parse(decodeURIComponent(escape(atob(s + "=".repeat((4 - (s.length % 4)) % 4)))));
        await sb.auth.signOut();
        const { error } = await sb.auth.signInWithPassword({ email: `${u}@nvc.local`, password: p });
        if (error) { hienDn("Mã QR đã hết hiệu lực (kho đã đổi mật khẩu) — xin kho mã QR mới"); return; }
        try { localStorage.setItem("nvc-u", u); } catch (er) { /* */ }
        vaoApp();
        return;
      } catch (e) { hienDn("Mã QR không đúng — xin kho mã QR mới"); return; }
    }
    const { data } = await sb.auth.getSession();
    if (data.session) vaoApp(); else hienDn();
  });
})();
