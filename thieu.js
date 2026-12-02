"use strict";
// ⚠ THIẾU HÀNG — kho báo vụ thiếu (mã phiếu chốt giao xe, nhiều mã, nhiều ảnh chứng từ) → nhà xe xử lý TỪNG MÃ
// (giao bù / bồi thường / trả hàng / đã giao đủ) → kho xác nhận từng mã → đủ hết thì vụ tự đóng.
// (02/12) Nhà xe cũng báo được: chi tiết đơn → ⚠ Báo hàng thiếu → chọn mã hàng (danh mục kho cập nhật từ Excel) + SL + ảnh
// → vụ mở ở "chờ nhà xe" → nhà xe ghi cách xử lý từng mã → kho xác nhận / chốt. Kho tra đơn ngay trong tab để báo từ đơn.
// Quyền + trạng thái do hàm nvc_thieu_* trên Supabase quyết định; trang này chỉ hiển thị + gửi.
// Ảnh: mỗi bên tối đa 3 ảnh / vụ, nén ngay trên máy (cạnh dài ≤ 1280px, JPEG 0,6) → ~60–150KB/ảnh.
(function () {
  const { sb, $, el, toast, gio, vn, so, khongDau, saoChep, don } = window.NVC;
  const KHO_ANH = "nvc-thieu", ANH_TOI_DA = 3, KHOA_MH = "nvc-ma-hang";
  const XL = { bu_hang: "🚚 Giao bù hàng", boi_thuong: "💵 Bồi thường tiền", tra_hang: "↩ Trả hàng", du_hang: "✓ Đã giao đủ" };
  const XL_KHO = { kho_bu: "🏭 Kho bù cho quán", ...XL };    // kho tự chốt được thêm "kho bù", nhà xe thì không
  const coSo = (k) => k === "bu_hang" || k === "tra_hang" || k === "kho_bu";
  // Đỏ = nhà xe CHƯA có phương án xử lý (việc gấp) · vàng = chờ kho xác nhận · xanh = xong · xám = huỷ
  const TT = { cho_nvc: ["⚠ Chờ nhà xe xử lý", "do"], cho_kho: ["📨 Chờ kho xác nhận", "doi"], dong: ["✓ Đã xong", "da"],
    huy: ["Đã huỷ", "xam"] };
  const dangMo = (v) => v && (v.trang_thai === "cho_nvc" || v.trang_thai === "cho_kho");
  // ⏰ Quá hạn: chờ nhà xe quá 48 giờ (tính từ lúc vụ chuyển sang chờ nhà xe) → số ngày, 0 = chưa quá hạn
  const QUA_HAN_GIO = 48;
  const quaHan = (v) => (v && v.trang_thai === "cho_nvc" && v.cho_nvc_tu
    && Date.now() - new Date(v.cho_nvc_tu).getTime() > QUA_HAN_GIO * 3600e3
    ? Math.max(1, Math.floor((Date.now() - new Date(v.cho_nvc_tu).getTime()) / 864e5)) : 0);
  const LOC = [["mo", "Đang mở", dangMo, ""], ["cho_nvc", "Chờ nhà xe", (v) => v.trang_thai === "cho_nvc", "do"],
    ["qua_han", "⏰ Quá hạn", (v) => quaHan(v) > 0, "do"],
    ["cho_kho", "Chờ kho", (v) => v.trang_thai === "cho_kho", "doi"], ["dong", "Đã xong", (v) => v.trang_thai === "dong", ""],
    ["huy", "Đã huỷ", (v) => v.trang_thai === "huy", ""], ["tat", "Tất cả", () => true, ""]];
  const T = { kho: false, uid: "", vu: [], loc: "mo", nvc: "", q: "", ct: null, sua: null, xoa: [], anhMoi: [], don: new Map(), hen: null,
    mh: new Map(), mhTai: null };
  const tien = (n) => `${so(n, 0)}đ`;

  window.thieuVao = async (kho) => {
    T.kho = kho;
    const { data } = await sb.auth.getSession();
    T.uid = (data && data.session && data.session.user && data.session.user.id) || "";
    $("th-o-nvc").classList.toggle("hidden", !kho); $("th-tra-o").classList.toggle("hidden", !kho);
    $("th-tao").textContent = kho ? "➕ Báo thiếu hàng" : "⚠ Báo thiếu hàng cho kho";
    if (kho) {
      await taiHang();
      donHetHan();
      nhacQuaHan();
      clearInterval(T.hen);
      T.hen = setInterval(() => { if (document.visibilityState === "visible") { taiVu(); nhacQuaHan(); } }, 2 * 60 * 1000);
    }
    await taiVu();
  };
  window.thieuTai = () => taiVu();
  // Kho đổi nhà xe ở thanh trên → tab thiếu hàng chỉ hiện vụ nhà xe đó (vẫn chọn "Tất cả nhà xe" trong tab để xem chung)
  window.thieuDatNvc = (ma) => { T.nvc = ma || ""; $("th-nvc").value = T.nvc; demSo(); veDs(); };

  // ── DANH SÁCH VỤ ──
  async function taiVu() {
    const { data, error } = await sb.from("nvc_v_thieu").select("*").order("cap_nhat", { ascending: false }).limit(500);
    if (error) { if (!/nvc_v_thieu/.test(error.message)) toast("Lỗi tải thiếu hàng: " + error.message, 6000); return; }
    T.vu = data || [];
    demSo();
    veDs();
  }
  // Số trên tab (kho: theo nhà xe đang chọn): ĐỎ = vụ nhà xe chưa có phương án xử lý · VÀNG (chỉ kho) = vụ chờ kho xác nhận.
  // Ô chọn nhà xe kèm số vụ đang mở từng nhà xe.
  function demSo() {
    const hop = (v) => !T.nvc || v.nvc === T.nvc;
    const choNx = T.vu.filter((v) => v.trang_thai === "cho_nvc" && hop(v)).length;
    const choKho = T.kho ? T.vu.filter((v) => v.trang_thai === "cho_kho" && hop(v)).length : 0;
    const a = $("so-thieu"), b = $("so-thieu-kho");
    a.textContent = String(choNx); a.classList.toggle("hidden", !choNx);
    a.title = T.kho ? `${choNx} vụ nhà xe CHƯA có phương án xử lý` : `${choNx} vụ thiếu hàng bạn cần chọn phương án xử lý`;
    b.textContent = String(choKho); b.classList.toggle("hidden", !choKho); b.title = `${choKho} vụ chờ KHO xác nhận phương án`;
    [...$("th-nvc").options].forEach((o) => {
      if (!o.value) return;
      const n = T.vu.filter((v) => v.nvc === o.value && dangMo(v)).length;
      o.text = n ? `${o.dataset.ten} · ${n} đang mở` : o.dataset.ten;
    });
  }
  async function taiHang() {
    const { data } = await sb.from("nvc_hang").select("ma,ten").order("ten");
    [$("th-nvc"), $("tht-nvc")].forEach((s, i) => {
      s.innerHTML = ""; s.appendChild(new Option(i ? "— Chọn nhà xe —" : "Tất cả nhà xe", ""));
      (data || []).forEach((h) => { const o = new Option(h.ten, h.ma); o.dataset.ten = h.ten; s.appendChild(o); });
    });
    $("th-nvc").value = T.nvc;
    demSo();
  }
  // Danh mục mã hàng: giữ trong máy (localStorage), mỗi lần mở chỉ hỏi mốc {n, moc} — đổi mới tải lại cả danh mục.
  // Web chưa cài danh mục / lỗi mạng → form vẫn gõ tay mã + tên được.
  function taiMaHang() {
    if (T.mh.size || T.mhTai) return T.mhTai;
    T.mhTai = (async () => {
      const { data: moc, error } = await sb.rpc("nvc_ma_hang_moc");
      if (error || !moc) return;
      let c = null;
      try { c = JSON.parse(localStorage.getItem(KHOA_MH) || "null"); } catch (e) { /* */ }
      if (!c || c.moc !== moc.moc || c.n !== moc.n) {
        const { data, error: e2 } = await sb.rpc("nvc_ds_ma_hang");
        if (e2 || !data) return;
        c = data;
        try { localStorage.setItem(KHOA_MH, JSON.stringify(c)); } catch (e) { /* máy hết chỗ: dùng trong phiên */ }
      }
      T.mh = new Map((c.ds || []).map(([ma, ten, dvt]) => [ma, { ten: ten || "", dvt: dvt || "", km: khongDau(ma), kt: khongDau(ten) }]));
    })().finally(() => { T.mhTai = null; });
    return T.mhTai;
  }
  // Ô mã hàng nhận cả mã lẫn tên đúng như trong danh mục → trả mã
  function timMa(chu) {
    const s = String(chu || "").trim();
    if (!s || T.mh.has(s)) return s;
    const k = khongDau(s);
    for (const [ma, v] of T.mh) if (v.km === k || v.kt === k) return ma;
    return s;
  }
  // Gợi ý khi gõ ở ô Mã hàng / Tên hàng: không dấu, nhiều từ không cần liền nhau ("tra cuc" → Trà hoa cúc), khớp mã lẫn tên.
  // Hộp nằm TRONG dialog (top layer) với position:fixed — dialog không transform nên toạ độ theo màn hình, không bị cắt.
  const GY = { hop: el("div", "gy"), o: null, ds: [], i: -1 };
  GY.hop.hidden = true;
  GY.hop.onmousedown = (e) => e.preventDefault();          // bấm vào hộp / thanh cuộn không làm ô nhập mất focus
  $("d-th-tao").append(GY.hop);
  $("d-th-tao").addEventListener("scroll", anGoiY);
  $("d-th-tao").addEventListener("close", anGoiY);
  window.addEventListener("resize", anGoiY);
  function timGoiY(q, toiDa = 40) {
    const tu = khongDau(q).split(/\s+/).filter(Boolean), kq = [];
    for (const [ma, v] of T.mh) {
      if (tu.every((t) => v.km.includes(t) || v.kt.includes(t))) kq.push([v.km.startsWith(tu[0]) ? 0 : v.kt.startsWith(tu[0]) ? 1 : 2, ma, v]);
    }
    kq.sort((a, b) => a[0] - b[0] || a[2].ten.length - b[2].ten.length);
    return { ds: kq.slice(0, toiDa), n: kq.length };
  }
  function moGoiY(o) {
    const q = o.value.trim(), hop = GY.hop;
    if (q.length < (o.classList.contains("t-mh") ? 1 : 2)) { anGoiY(); return; }
    GY.o = o; GY.i = -1; GY.ds = []; hop.innerHTML = "";
    if (!T.mh.size) {
      hop.appendChild(el("div", "gy-p", "Chưa có danh mục mã hàng — kho cập nhật trong app exe: NVC ONLINE → tab 📦 Mã hàng → chọn file Excel. "
        + "Trong lúc chờ vẫn gõ tay mã + tên được."));
    } else {
      const { ds, n } = timGoiY(q);
      GY.ds = ds.map((x) => x[1]);
      if (!ds.length) hop.appendChild(el("div", "gy-p", "Không thấy mã nào khớp — gõ tay tên hàng (mã ngoài danh mục sẽ tô vàng)."));
      ds.forEach(([, ma, v], i) => {
        const d = el("div", "gy-d"); d.setAttribute("role", "option");
        d.append(el("b", null, ma), el("span", null, v.ten || "—"), el("small", null, v.dvt));
        d.onmousedown = (e) => { e.preventDefault(); chonGoiY(i); };
        hop.appendChild(d);
      });
      if (n > ds.length) hop.appendChild(el("div", "gy-p", `… còn ${n - ds.length} mã nữa — gõ thêm chữ để lọc`));
    }
    const r = o.getBoundingClientRect(), rong = Math.min(Math.max(r.width, 380), innerWidth - 16), duoi = innerHeight - r.bottom;
    const len = duoi < 220 && r.top > duoi;
    Object.assign(hop.style, { left: `${Math.max(8, Math.min(r.left, innerWidth - rong - 8))}px`, width: `${rong}px`,
      top: len ? "" : `${r.bottom + 4}px`, bottom: len ? `${innerHeight - r.top + 4}px` : "",
      maxHeight: `${Math.min(320, (len ? r.top : duoi) - 12)}px` });
    hop.hidden = false;
  }
  function anGoiY() { GY.hop.hidden = true; GY.o = null; GY.i = -1; }
  function chonGoiY(i) {
    const ma = GY.ds[i], v = T.mh.get(ma), r = GY.o && GY.o.closest(".th-sua");
    if (!v || !r) return;
    const mh = r.querySelector(".t-mh");
    mh.value = ma; mh.classList.remove("la"); mh.title = "";
    r.querySelector(".t-h").value = v.ten;
    if (v.dvt) r.querySelector(".t-dvt").value = v.dvt;
    anGoiY();
    r.querySelector(".t-sl").focus();
  }
  function phimGoiY(e) {
    if (GY.hop.hidden || GY.o !== e.target) return;
    const ds = GY.hop.querySelectorAll(".gy-d");
    if ((e.key === "ArrowDown" || e.key === "ArrowUp") && ds.length) {
      e.preventDefault();
      GY.i = (GY.i + (e.key === "ArrowDown" ? 1 : -1) + ds.length) % ds.length;
      ds.forEach((d, k) => d.classList.toggle("on", k === GY.i));
      ds[GY.i].scrollIntoView({ block: "nearest" });
    } else if (e.key === "Enter" && ds.length) { e.preventDefault(); chonGoiY(Math.max(GY.i, 0)); }
    else if (e.key === "Escape") { e.preventDefault(); anGoiY(); }   // Esc chỉ đóng gợi ý, không đóng cả form
  }

  function veDs() {
    const hop = (v) => !T.nvc || v.nvc === T.nvc;
    const tk = $("th-tk"); tk.innerHTML = "";
    LOC.forEach(([k, chu, f, lop]) => {
      const b = el("button", lop + (T.loc === k ? " on" : "")); b.type = "button";
      b.appendChild(el("span", null, chu)); b.appendChild(el("b", null, String(T.vu.filter((v) => hop(v) && f(v)).length)));
      b.onclick = () => { T.loc = k; veDs(); };
      tk.appendChild(b);
    });
    const f = LOC.find((x) => x[0] === T.loc)[2];
    const ds = T.vu.filter((v) => hop(v) && f(v)
      && (!T.q || khongDau([v.ma, v.ma_chot, v.ds_mb, v.ds_quan, v.ds_nguon, v.ten_nvc, v.ghi_chu].join(" ")).includes(T.q)))
      .sort((a, b) => quaHan(b) - quaHan(a));          // vụ quá hạn lên đầu (sort ổn định → còn lại giữ thứ tự cập nhật)
    const box = $("th-ds"); box.innerHTML = "";
    if (!ds.length) {
      box.appendChild(el("div", "trong", T.kho ? "Chưa có vụ thiếu hàng nào ở mục này — bấm ➕ Báo thiếu hàng để tạo."
        : "Không có vụ thiếu hàng nào ở mục này."));
      return;
    }
    ds.forEach((v) => {
      const qh = quaHan(v);
      const r = el("div", "dong-th st-" + v.trang_thai + (qh ? " qua-han" : "")); r.tabIndex = 0;
      r.onclick = () => moVu(v.id);
      r.onkeydown = (e) => { if (e.key === "Enter") { e.preventDefault(); moVu(v.id); } };
      const a = el("div", "c1"); a.appendChild(el("b", "mb", v.ma));
      a.appendChild(el("span", "nx", [T.kho && v.ten_nvc, v.tao_ben === "nvc" ? "🚚 nhà xe báo" : "🏭 kho báo"].filter(Boolean).join(" · ")));
      r.appendChild(a);
      // Bill + quán là thông tin chính để nhận ra vụ; dòng phụ: file nguồn của đơn + phiếu chốt
      const b = el("div", "c2"), bq = el("span", "bq"), mbs = (v.ds_mb || "").split(" ").filter(Boolean);
      bq.append(el("b", null, mbs.length > 2 ? `${mbs.slice(0, 2).join(", ")} +${mbs.length - 2} bill` : mbs.join(", ") || "—"),
        ` · ${v.ds_quan || "(chưa rõ quán)"}`);
      bq.title = [v.ds_mb, v.ds_quan].filter(Boolean).join(" · ");
      b.appendChild(bq);
      const phu = [v.ds_nguon && `📄 ${v.ds_nguon}`, v.ma_chot && `Phiếu chốt ${v.ma_chot}`].filter(Boolean).join(" · ");
      if (phu) { const s = el("small", null, phu); s.title = phu; b.appendChild(s); }
      r.appendChild(b);
      const c3 = el("div", "c3", `${v.ngay_xe ? `giao xe ${vn(v.ngay_xe).slice(0, 5)} · ` : ""}${v.so_ma} mã · ✓ ${v.da_xn}/${v.so_ma}`
        + `${v.so_anh ? ` · 📷 ${v.so_anh}` : ""}`);
      if (Number(v.tien_bt) > 0) c3.append(" · ", el("span", "tien", tien(v.tien_bt)));
      r.appendChild(c3);
      const c4 = el("div", "c4"); const [chu, lop] = TT[v.trang_thai];
      c4.appendChild(el("span", "the " + lop, chu));
      if (qh) c4.appendChild(el("small", "qh", `⏰ Quá hạn ${qh} ngày`));
      if (dangMo(v) && v.khong) c4.appendChild(el("small", "loi-nho", ` · ${v.khong} mã kho không đồng ý`));
      r.appendChild(c4);
      r.appendChild(el("div", "c5", gio(v.cap_nhat)));
      box.appendChild(r);
    });
  }
  $("th-nvc").onchange = () => { T.nvc = $("th-nvc").value; demSo(); veDs(); };
  let henQ = null;
  $("th-q").oninput = () => { clearTimeout(henQ); henQ = setTimeout(() => { T.q = khongDau($("th-q").value.trim()); veDs(); }, 200); };

  // ── CHI TIẾT 1 VỤ ──
  async function moVu(id) {
    const [v, d, a, l] = await Promise.all([
      sb.from("nvc_v_thieu").select("*").eq("id", id).maybeSingle(),
      sb.from("nvc_thieu_dong").select("*").eq("vu_id", id).order("id"),
      sb.from("nvc_thieu_anh").select("id,duong_dan,ben,nguoi,user_id,tao_luc").eq("vu_id", id).order("id"),
      sb.from("nvc_thieu_ls").select("id,ben,nguoi,noi_dung,tao_luc").eq("vu_id", id).order("id")]);
    const loi = [v, d, a, l].find((x) => x.error);
    if (loi || !v.data) { toast("Lỗi mở vụ: " + (loi ? loi.error.message : "không thấy vụ"), 6000); return; }
    const url = new Map();
    if (a.data.length) {
      const { data: su } = await sb.storage.from(KHO_ANH).createSignedUrls(a.data.map((x) => x.duong_dan), 3600);
      (su || []).forEach((x) => { if (x.signedUrl) url.set(x.path, x.signedUrl); });
    }
    T.ct = { vu: v.data, dong: d.data, anh: a.data, ls: l.data, url };
    veCt();
    if (!$("d-th").open) $("d-th").showModal();
  }
  const chuXl = (d) => (d.xu_ly ? [XL_KHO[d.xu_ly],
    d.xu_ly === "boi_thuong" && d.tien != null ? tien(d.tien)
      : coSo(d.xu_ly) && d.sl_xu_ly != null ? `${so(d.sl_xu_ly)}${d.dvt ? " " + d.dvt : ""}` : "",
    d.nvc_ghi_chu && `(${d.nvc_ghi_chu})`].filter(Boolean).join(" ") : "⏳ Chưa xử lý");
  const chuXn = (d) => (d.xl_ben === "kho" && d.kho_xn === "dong_y" ? `🏭 Kho đã chốt${d.kho_ghi_chu ? ` (${d.kho_ghi_chu})` : ""}`
    : d.kho_xn === "dong_y" ? `${d.xu_ly === "du_hang" ? "✓ Đồng ý" : "✓ Đã nhận bù"}${d.kho_ghi_chu ? ` (${d.kho_ghi_chu})` : ""}`
    : d.kho_xn === "khong" ? `✗ Không đồng ý${d.kho_ghi_chu ? ": " + d.kho_ghi_chu : ""}` : d.xu_ly ? "⏳ Chưa xác nhận" : "—");
  // Nhãn màu: phương án nhà xe (giao bù xanh dương · bồi thường đỏ · trả hàng tím · đủ xanh lá · kho bù cam) và kho xác nhận
  // (đồng ý xanh đặc · không đồng ý đỏ đặc · chờ xác nhận vàng · kho tự chốt chàm) — nhìn lướt biết mã nào xong / vướng
  const LOP_XL = { bu_hang: "xl-bu", boi_thuong: "xl-bt", tra_hang: "xl-tra", du_hang: "xl-du", kho_bu: "xl-kb" };
  const nhanXl = (d) => el("span", "pill " + (LOP_XL[d.xu_ly] || "xl-chua"), chuXl(d));
  const nhanXn = (d) => el("span", "pill " + (d.xl_ben === "kho" && d.kho_xn === "dong_y" ? "xn-chot" : d.kho_xn === "dong_y" ? "xn-ok"
    : d.kho_xn === "khong" ? "xn-khong" : d.xu_ly ? "xn-cho" : "xn-trong"), chuXn(d));
  const toMau = (s) => { s.dataset.v = s.value; s.addEventListener("change", () => { s.dataset.v = s.value; }); };
  // Mã còn sửa được: kho — mọi mã khi vụ mở (kho chốt được cả mã nhà xe chưa xử lý) · nhà xe — mã kho chưa đồng ý / chưa chốt
  const suaDong = (d, mo) => mo && (T.kho || d.kho_xn !== "dong_y");
  // Ô số đi kèm cách xử lý: SL (giao bù / trả / kho bù) hoặc tiền (bồi thường); đổi cách → điền sẵn SL thiếu
  function oSoXl(d, s, n) {
    const doi = (dau) => {
      const k = s.value.replace(/^kho:/, "");
      n.classList.toggle("hidden", !coSo(k) && k !== "boi_thuong");
      n.placeholder = k === "boi_thuong" ? "Số tiền (đ)" : `Số lượng${d.dvt ? " (" + d.dvt + ")" : ""}`;
      if (dau) n.value = k === "boi_thuong" ? (d.tien ?? "") : (d.sl_xu_ly ?? "");
      else n.value = coSo(k) ? d.sl : "";
    };
    s.addEventListener("change", () => doi(false)); doi(true);
  }
  function oSo() { const n = el("input", "so-xl"); n.type = "number"; n.min = "0"; n.step = "any"; n.inputMode = "decimal"; return n; }
  // Tick nhiều mã (hoặc Chọn tất cả) → áp 1 cách xử lý cho cả loạt → bấm Gửi / Lưu như thường
  function thanhLoat(sd) {
    const o = el("div", "th-loat"), lb = el("label"), tat = el("input"), s = el("select"), b = el("button", "nut", "Áp dụng");
    tat.type = "checkbox"; lb.append(tat, " Chọn tất cả"); b.type = "button"; s.setAttribute("aria-label", "Cách xử lý cho các mã đã chọn");
    s.appendChild(new Option("— Cách xử lý cho các mã đã chọn —", ""));
    if (T.kho) {
      s.appendChild(new Option("✓ Đồng ý cách nhà xe xử lý", "dong_y"));
      Object.entries(XL_KHO).forEach(([k, chu]) => s.appendChild(new Option(k === "kho_bu" ? chu : "🏭 Kho chốt: " + chu, "kho:" + k)));
    } else Object.entries(XL).forEach(([k, chu]) => s.appendChild(new Option(chu, k)));
    const hop = () => [...sd.querySelectorAll(".th-dong[data-id] input.chon")];
    tat.onchange = () => hop().forEach((c) => { c.checked = tat.checked; });
    b.onclick = () => {
      const chon = hop().filter((c) => c.checked);
      if (!s.value) { toast("Chọn cách xử lý trước"); return; }
      if (!chon.length) { toast("Tick chọn mã (hoặc ☑ Chọn tất cả)"); return; }
      let n = 0;
      chon.forEach((c) => {
        const sel = c.closest(".th-dong").querySelector(T.kho ? "select.xn" : "select.xl");
        if (![...sel.options].some((x) => x.value === s.value)) return;      // "đồng ý" mà nhà xe chưa xử lý mã đó
        sel.value = s.value; sel.dispatchEvent(new Event("change")); n++;
      });
      const nut = T.kho ? "💾 Lưu xử lý / xác nhận" : "📨 Gửi xử lý cho kho";
      toast(n < chon.length ? `Đã áp cho ${n}/${chon.length} mã — ${chon.length - n} mã nhà xe chưa xử lý nên chưa "đồng ý" được. Bấm ${nut}`
        : `Đã áp cho ${n} mã — kiểm tra SL rồi bấm ${nut}`, 6000);
    };
    o.append(lb, s, b);
    return o;
  }
  function veCt() {
    const { vu, dong, anh, ls, url } = T.ct, mo = dangMo(vu), box = $("th-ct");
    box.innerHTML = "";
    const dau = el("div", "ct-dau"), t = el("div");
    t.appendChild(el("h3", null, `⚠ ${vu.ma}${T.kho ? " · " + vu.ten_nvc : ""}`));
    t.appendChild(el("span", "the " + TT[vu.trang_thai][1], TT[vu.trang_thai][0]));
    if (quaHan(vu)) t.append(" ", el("span", "the qh-the", `⏰ Quá hạn ${quaHan(vu)} ngày — nhà xe chưa có phương án`));
    const x = el("button", "nut", "✕"); x.type = "button"; x.setAttribute("aria-label", "Đóng"); x.onclick = () => $("d-th").close();
    dau.append(t, x); box.appendChild(dau);
    box.appendChild(el("p", "th-phu", [vu.ma_chot && `Phiếu chốt: ${vu.ma_chot}`, vu.ngay_xe && `Giao xe: ${vn(vu.ngay_xe)}`,
      `${vu.tao_ben === "nvc" ? "🚚 Nhà xe báo" : "🏭 Kho báo"} ${gio(vu.tao_luc)}${vu.tao_nguoi ? " · " + vu.tao_nguoi : ""}`]
      .filter(Boolean).join(" · ")));
    if (vu.ghi_chu) box.appendChild(el("p", "ct-hop ph", vu.ghi_chu));
    if (T.kho && mo) {          // vụ khác cùng nhà xe, đang mở, có chung mã bill → gộp về 1 vụ cho dễ xử lý / đối chiếu
      const bill = new Set(dong.map((d) => d.mb).filter(Boolean));
      T.vu.filter((x) => x.id !== vu.id && x.nvc === vu.nvc && dangMo(x) && (x.ds_mb || "").split(" ").some((m) => bill.has(m)))
        .forEach((x) => {
          const p = el("div", "ct-hop doi th-gop"), b = el("button", "nut", "🔗 Gộp vào vụ này"); b.type = "button";
          p.append(el("span", null, `Cùng bill còn vụ ${x.ma} đang mở (${x.so_ma} mã${x.so_anh ? `, ${x.so_anh} ảnh` : ""}) — gộp để xử lý chung 1 vụ`), b);
          b.onclick = () => gopVu(x, vu);
          box.appendChild(p);
        });
    }

    const soKho = anh.filter((a) => a.ben === "kho").length, soNx = anh.length - soKho;
    const conLai = ANH_TOI_DA - (T.kho ? soKho : soNx);
    const sa = el("section", "th-sec");
    sa.appendChild(el("h4", null, `📷 Ảnh chứng từ · kho ${soKho}/${ANH_TOI_DA} · nhà xe ${soNx}/${ANH_TOI_DA}`));
    const g = el("div", "th-anh");
    const xem = anh.filter((a) => !/\.pdf$/i.test(a.duong_dan) && url.get(a.duong_dan))
      .map((a) => ({ src: url.get(a.duong_dan), chu: `${a.ben === "kho" ? "Kho" : "Nhà xe"} · ${a.nguoi} · ${gio(a.tao_luc)}`, a }));
    anh.forEach((a) => {
      const u = url.get(a.duong_dan) || "", f = el("figure"), lk = el("a");
      lk.href = u || "#"; lk.target = "_blank"; lk.rel = "noopener";
      if (/\.pdf$/i.test(a.duong_dan)) lk.appendChild(el("span", "pdf", "📄 PDF"));
      else {
        const im = el("img"); im.src = u; im.loading = "lazy"; im.alt = "Ảnh chứng từ"; lk.appendChild(im);
        lk.onclick = (e) => { e.preventDefault(); xemAnh(xem, xem.findIndex((x) => x.a === a)); };
      }
      const cap = el("figcaption", null, `${a.ben === "kho" ? "Kho" : "Nhà xe"} · ${gio(a.tao_luc)}`);
      if (mo && (T.kho || a.user_id === T.uid)) {
        const b = el("button", "nut-ph", "✕"); b.type = "button"; b.title = "Gỡ ảnh"; b.onclick = () => goAnh(a); cap.appendChild(b);
      }
      f.append(lk, cap); g.appendChild(f);
    });
    if (mo && conLai > 0) {
      g.appendChild(nutChonAnh(`➕ Thêm ảnh / chụp (còn ${conLai})`, (fs) => {
        if (fs.length > conLai) toast(`Mỗi bên tối đa ${ANH_TOI_DA} ảnh — chỉ lấy ${conLai} ảnh đầu`, 4500);
        themAnh(vu, fs.slice(0, conLai));
      }));
    } else if (!anh.length) g.appendChild(el("p", "trong-nho", "Không có ảnh."));
    sa.appendChild(g); box.appendChild(sa);

    const daXn = dong.filter((d) => d.kho_xn === "dong_y").length;
    const sd = el("section", "th-sec");
    sd.appendChild(el("h4", null, `📦 Các mã thiếu (${dong.length}) · kho đã xác nhận ${daXn}/${dong.length}`));
    const loat = dong.filter((d) => suaDong(d, mo)).length >= 2;
    if (loat) sd.appendChild(thanhLoat(sd));
    const bang = el("div", "th-bang"), d0 = el("div", "th-dong th-dau");
    ["Mã thiếu", "Phương án xử lý (nhà xe)", "Kho xác nhận phương án"].forEach((c) => d0.appendChild(el("div", null, c)));
    bang.appendChild(d0);
    // Nhóm theo mã bill (quán + file nguồn ở đầu nhóm) — xử lý cả bill 1 lần bằng ô "chọn cả bill", hoặc lẻ từng mã
    const nhom = new Map();
    dong.forEach((d, i) => { const k = d.mb || ""; if (!nhom.has(k)) nhom.set(k, []); nhom.get(k).push([d, i + 1]); });
    nhom.forEach((ds, mb) => {
      if (mb || nhom.size > 1) bang.appendChild(dauNhom(mb, ds.map((x) => x[0]), mo, loat));
      ds.forEach(([d, stt]) => bang.appendChild(dongCt(d, stt, mo, loat)));
    });
    sd.appendChild(bang);
    const tongSl = dong.reduce((s, d) => s + (Number(d.sl) || 0), 0), tienBt = dong.reduce((s, d) => s + (d.xu_ly === "boi_thuong" ? Number(d.tien) || 0 : 0), 0);
    const tg = el("p", "th-tong");
    [[`${[...nhom.keys()].filter(Boolean).length}`, " bill"], [so(tongSl), " SL thiếu"], [`${daXn}/${dong.length}`, " mã xong"]]
      .concat(tienBt ? [[tien(tienBt), " bồi thường"]] : []).forEach(([s, chu]) => { const x = el("span"); x.append(el("b", null, s), chu); tg.appendChild(x); });
    sd.appendChild(tg);
    box.appendChild(sd);

    const sl = el("section", "th-sec"); sl.appendChild(el("h4", null, "🕘 Lịch sử & trao đổi"));
    const ul = el("div", "th-ls");
    ls.forEach((m) => {
      const c = el("div", "th-ls-muc " + m.ben), h = el("div", "dau");
      h.append(el("b", null, m.ben === "kho" ? "🏭 Kho" : "🚚 Nhà xe"), el("span", null, `${m.nguoi} · ${gio(m.tao_luc)}`));
      c.append(h, el("div", null, m.noi_dung)); ul.appendChild(c);
    });
    sl.appendChild(ul);
    const fm = el("form", "th-nhan"), inp = el("input"), gb = el("button", "nut", "Gửi");
    inp.placeholder = `Nhắn cho ${T.kho ? "nhà xe" : "kho"}…`; inp.maxLength = 1000; inp.setAttribute("aria-label", "Tin nhắn");
    fm.append(inp, gb);
    fm.onsubmit = async (e) => {
      e.preventDefault();
      const nd = inp.value.trim(); if (!nd) return;
      gb.disabled = true;
      const { error } = await sb.rpc("nvc_thieu_nhan", { p_vu: vu.id, p_noi_dung: nd });
      gb.disabled = false;
      if (error) { toast(error.message, 5000); return; }
      await moVu(vu.id); taiVu();
    };
    sl.appendChild(fm); box.appendChild(sl);

    const nb = el("div", "nut-hang");
    const nut = (chu, lop, fn) => { const b = el("button", "nut " + lop, chu); b.type = "button"; b.onclick = fn; nb.appendChild(b); };
    nut("📋 Chép nội dung", "", () => saoChep(chuVu(), "Đã chép nội dung vụ — dán vào Zalo"));
    if (!T.kho && mo && dong.some((d) => d.kho_xn !== "dong_y")) nut("📨 Gửi xử lý cho kho", "chinh", guiXuLy);
    if (T.kho && mo) {
      nut("💾 Lưu xử lý / xác nhận", "xanh", luuXn);
      nut("✏️ Sửa vụ", "", () => moTao(T.ct)); nut("🔒 Đóng vụ", "", () => doiTt("dong")); nut("🗑 Huỷ vụ", "", () => doiTt("huy"));
    }
    if (T.kho && !mo) nut("↺ Mở lại vụ", "", () => doiTt("mo"));
    if (T.kho && vu.trang_thai === "huy") nut("🗑 Xoá vĩnh viễn", "do", xoaVu);
    box.appendChild(nb);
  }
  function dauNhom(mb, ds, mo, loat) {
    const h = el("div", "th-nhom"), d0 = ds[0], ten = el("span");
    ten.append(el("b", null, mb ? `🧾 ${mb}` : "Không có mã bill"), d0.quan ? ` · ${d0.quan}` : "");
    if (loat && ds.some((d) => suaDong(d, mo))) {
      const lb = el("label", "chon-ma"), cb = el("input"); cb.type = "checkbox"; cb.setAttribute("aria-label", `Chọn cả bill ${mb}`);
      cb.onchange = () => h.parentNode.querySelectorAll(`.th-dong[data-nhom="${CSS.escape(mb)}"] input.chon`).forEach((c) => { c.checked = cb.checked; });
      lb.append(cb, ten); h.appendChild(lb);
    } else h.appendChild(ten);
    const phu = [d0.nguon && `📄 ${d0.nguon}`, `${ds.length} mã · ✓ ${ds.filter((d) => d.kho_xn === "dong_y").length}/${ds.length} xong`]
      .filter(Boolean).join(" · ");
    h.appendChild(el("small", null, phu));
    return h;
  }
  async function gopVu(tu, vao) {
    if (!confirm(`Gộp vụ ${tu.ma} vào vụ ${vao.ma}?\nToàn bộ mã, ảnh, lịch sử của ${tu.ma} chuyển sang ${vao.ma}; vụ ${tu.ma} bị xoá.`)) return;
    const { error } = await sb.rpc("nvc_thieu_gop", { p_tu: tu.id, p_vao: vao.id });
    if (error) { toast(error.message, 6000); return; }
    toast(`🔗 Đã gộp ${tu.ma} vào ${vao.ma}`);
    await taiVu(); await moVu(vao.id);
  }
  function dongCt(d, stt, mo, loat) {
    const r = el("div", "th-dong xl-" + (d.kho_xn === "dong_y" ? "ok" : d.kho_xn === "khong" ? "khong" : d.xu_ly ? "cho" : "moi"));
    r.dataset.id = d.id; r.dataset.nhom = d.mb || "";
    const a = el("div", "th-ma"), tieu = el("b", null, `${stt}. ${d.ma_hang || d.hang || d.mb || "—"}`);
    if (loat && suaDong(d, mo)) {
      const lb = el("label", "chon-ma"), cb = el("input", "chon"); cb.type = "checkbox"; cb.setAttribute("aria-label", "Chọn mã này");
      lb.append(cb, tieu); a.appendChild(lb);
    } else a.appendChild(tieu);
    if (d.ma_hang && d.hang) a.appendChild(el("span", null, d.hang));
    if (!d.mb && d.quan) a.appendChild(el("span", null, d.quan));
    a.appendChild(el("span", null, `thiếu ${so(d.sl)}${d.dvt ? " " + d.dvt : ""}`));
    const b = el("div", "th-nvc"); b.appendChild(el("small", "nhan", "Phương án xử lý"));
    if (!T.kho && suaDong(d, mo)) {
      const s = el("select", "xl"); s.setAttribute("aria-label", "Cách xử lý");
      s.appendChild(new Option("— Chọn cách xử lý —", ""));
      Object.entries(XL).forEach(([k, chu]) => s.appendChild(new Option(chu, k)));
      s.value = d.xu_ly; toMau(s);
      const n = oSo(), gc = el("input", "gc");
      gc.placeholder = "Ghi chú (vd: giao bù ngày 05/12)"; gc.maxLength = 500; gc.value = d.nvc_ghi_chu || "";
      oSoXl(d, s, n);
      const h = el("div", "hang-xl"); h.append(s, n);
      b.append(h, gc);
      if (d.kho_xn === "khong") b.appendChild(el("small", "loi-nho", `Kho không đồng ý${d.kho_ghi_chu ? ": " + d.kho_ghi_chu : ""} — sửa lại rồi gửi`));
    } else {
      b.appendChild(nhanXl(d));
      if (d.nvc_luc) b.appendChild(el("small", "mo", `${d.xl_ben === "kho" ? "🏭 Kho chốt · " : "🚚 "}${d.nvc_nguoi} · ${gio(d.nvc_luc)}`));
    }
    const c = el("div", "th-kho"); c.appendChild(el("small", "nhan", "Kho xác nhận phương án"));
    if (T.kho && mo) {
      // Kho: xác nhận cách nhà xe xử lý, HOẶC tự chốt cách xử lý (kho bù cho quán…) → mã xong luôn, nhà xe chỉ xem
      const s = el("select", "xn"), khoChot = d.xl_ben === "kho"; s.setAttribute("aria-label", "Kho xác nhận / tự chốt");
      s.appendChild(new Option(khoChot ? "↺ Bỏ chốt — trả về nhà xe xử lý" : "— Chưa xác nhận —", ""));
      if (d.xu_ly && !khoChot) {
        const g1 = el("optgroup"); g1.label = "Xác nhận cách nhà xe xử lý";
        g1.append(new Option(d.xu_ly === "du_hang" ? "✓ Đồng ý (đã giao đủ)" : "✓ Đã nhận bù / đồng ý", "dong_y"), new Option("✗ Không đồng ý", "khong"));
        s.appendChild(g1);
      }
      const g2 = el("optgroup"); g2.label = "🏭 Kho tự chốt (xong luôn, nhà xe chỉ xem)";
      Object.entries(XL_KHO).forEach(([k, chu]) => g2.appendChild(new Option(k === "kho_bu" ? chu : "Kho chốt: " + chu, "kho:" + k)));
      s.appendChild(g2);
      s.value = khoChot ? "kho:" + d.xu_ly : d.kho_xn; toMau(s);
      const n = oSo(), gc = el("input", "gc");
      gc.placeholder = "Ghi chú kho (lý do không đồng ý, ngày bù…)"; gc.maxLength = 500; gc.value = d.kho_ghi_chu || "";
      oSoXl(d, s, n);
      s.addEventListener("change", () => { if (s.value === "dong_y" && d.kho_xn === "khong" && gc.value === d.kho_ghi_chu) gc.value = ""; });
      const h = el("div", "hang-xl"); h.append(s, n);
      c.append(h, gc);
    } else {
      c.appendChild(nhanXn(d));
      if (d.kho_luc && d.kho_xn) c.appendChild(el("small", "mo", gio(d.kho_luc)));
    }
    r.append(a, b, c);
    return r;
  }
  function chuVu() {
    const { vu, dong } = T.ct;
    return [`⚠ ${vu.ma} — ${vu.ten_nvc}${vu.ma_chot ? " · Phiếu chốt " + vu.ma_chot : ""}${vu.ngay_xe ? " · giao xe " + vn(vu.ngay_xe) : ""}`,
      `Trạng thái: ${TT[vu.trang_thai][0]}`, vu.ghi_chu && `Ghi chú: ${vu.ghi_chu}`,
      ...dong.map((d, i) => `${i + 1}. ${[d.mb, d.quan, d.ma_hang, d.hang].filter(Boolean).join(" · ") || "—"}`
        + ` · thiếu ${so(d.sl)}${d.dvt ? " " + d.dvt : ""} → ${chuXl(d)} · ${chuXn(d)}`)].filter(Boolean).join("\n");
  }
  const loDong = (cls) => [...$("th-ct").querySelectorAll(".th-dong[data-id]")].map((r) => ({ r, s: r.querySelector("select." + cls) }))
    .filter((x) => x.s);
  async function guiXuLy() {
    const ds = loDong("xl").map(({ r, s }) => {
      const n = r.querySelector(".so-xl"), v = n.value === "" ? null : Number(n.value);
      return { id: Number(r.dataset.id), xu_ly: s.value, sl_xu_ly: coSo(s.value) ? v : null,
        tien: s.value === "boi_thuong" ? v : null, ghi_chu: r.querySelector(".th-nvc .gc").value.trim() };
    });
    if (ds.some((x) => !x.xu_ly)) { toast("Chọn cách xử lý cho TẤT CẢ các mã rồi mới gửi kho", 4500); return; }
    if (ds.some((x) => x.xu_ly === "boi_thuong" && !(x.tien > 0))) { toast("Nhập số tiền bồi thường", 4000); return; }
    const { data, error } = await sb.rpc("nvc_thieu_xu_ly", { p_vu: T.ct.vu.id, p: { dong: ds } });
    if (error) { toast(error.message, 6000); return; }
    toast(data ? `📨 Đã gửi xử lý ${data} mã cho kho` : "Không có gì thay đổi");
    await moVu(T.ct.vu.id); taiVu();
  }
  async function luuXn() {
    const ds = loDong("xn").map(({ r, s }) => {
      const id = Number(r.dataset.id), ghi_chu = r.querySelector(".th-kho .gc").value.trim();
      if (!s.value.startsWith("kho:")) return { id, kho_xn: s.value, ghi_chu };
      const k = s.value.slice(4), n = r.querySelector(".th-kho .so-xl"), v = n.value === "" ? null : Number(n.value);
      return { id, xu_ly: k, sl_xu_ly: coSo(k) ? v : null, tien: k === "boi_thuong" ? v : null, ghi_chu };
    });
    if (ds.some((x) => x.kho_xn === "khong" && !x.ghi_chu)) { toast("Ghi lý do cho mã không đồng ý (nhà xe cần biết để sửa)", 4500); return; }
    if (ds.some((x) => x.xu_ly === "boi_thuong" && !(x.tien > 0))) { toast("Nhập số tiền bồi thường cho mã kho chốt bồi thường", 4500); return; }
    const { data, error } = await sb.rpc("nvc_thieu_kho_xn", { p_vu: T.ct.vu.id, p: { dong: ds } });
    if (error) { toast(error.message, 6000); return; }
    toast(data === "dong" ? "✓ Đã xác nhận đủ — vụ đã đóng" : data === "cho_nvc" ? "💾 Đã lưu — chờ nhà xe sửa mã không đồng ý" : "💾 Đã lưu xác nhận");
    await moVu(T.ct.vu.id); taiVu();
  }
  // Vụ đã huỷ → xoá hẳn (mã, ảnh, lịch sử). Server xoá dữ liệu trước, trả đường dẫn ảnh → xoá tệp trong Storage
  async function xoaVu() {
    const vu = T.ct.vu;
    if (!confirm(`XOÁ VĨNH VIỄN vụ ${vu.ma}?\n\nMọi mã thiếu, ảnh, lịch sử của vụ sẽ mất hẳn — KHÔNG khôi phục được.`)) return;
    const { data: anh, error } = await sb.rpc("nvc_thieu_xoa", { p_vu: vu.id });
    if (error) { toast(error.message, 6000); return; }
    if (anh && anh.length) await sb.storage.from(KHO_ANH).remove(anh);
    $("d-th").close();
    toast(`🗑 Đã xoá vĩnh viễn vụ ${vu.ma}${anh && anh.length ? ` (kèm ${anh.length} ảnh)` : ""}`, 5000);
    taiVu();
  }
  async function doiTt(tt) {
    let ly = "";
    if (tt === "mo") { if (!confirm("Mở lại vụ này?")) return; }
    else {
      ly = prompt(tt === "dong" ? "Đóng vụ (kể cả mã chưa xác nhận)? Ghi lý do nếu có:" : "Huỷ vụ này? Nhà xe sẽ thấy vụ đã huỷ. Lý do:", "");
      if (ly === null) return;
    }
    const { error } = await sb.rpc("nvc_thieu_doi_tt", { p_vu: T.ct.vu.id, p_tt: tt, p_ly_do: ly });
    if (error) { toast(error.message, 6000); return; }
    toast({ dong: "🔒 Đã đóng vụ", huy: "🗑 Đã huỷ vụ", mo: "↺ Đã mở lại vụ" }[tt]);
    await moVu(T.ct.vu.id); taiVu();
  }

  // ── ẢNH: nén trên máy → tải lên Storage (thư mục <nvc>/<id vụ>/) → ghi vào vụ ──
  function nutChonAnh(chu, xong) {
    const lb = el("label", "th-them-anh"), inp = el("input"), o = el("span");
    inp.type = "file"; inp.accept = "image/*,application/pdf"; inp.multiple = true;
    inp.onchange = () => { const fs = [...inp.files]; inp.value = ""; if (fs.length) xong(fs); };
    o.append(chu, el("small", null, "hoặc Ctrl+V để dán ảnh"));
    lb.append(o, inp);
    return lb;
  }
  // Nén ngay trên máy: cạnh dài ≤ 1280px, WebP 0,6 (nhỏ hơn JPEG ~30%, chữ biên bản vẫn đọc được);
  // trình duyệt không xuất được WebP (Safari cũ) → JPEG 0,6. Không nhỏ hơn bản gốc thì giữ gốc.
  async function nenAnh(f) {
    if (f.daNen || !/^image\//.test(f.type) || f.type === "image/gif") return f;
    try {
      const bmp = await createImageBitmap(f), k = Math.min(1, 1280 / Math.max(bmp.width, bmp.height));
      const c = el("canvas"); c.width = Math.round(bmp.width * k); c.height = Math.round(bmp.height * k);
      c.getContext("2d").drawImage(bmp, 0, 0, c.width, c.height);
      const xuat = (kieu) => new Promise((ok) => c.toBlob(ok, kieu, 0.6));
      let b = await xuat("image/webp");
      if (!b || b.type !== "image/webp") b = await xuat("image/jpeg");
      if (!b || b.size >= f.size) return Object.assign(f, { daNen: true });
      const ten = (f.name || "anh").replace(/\.\w+$/, "") + (b.type === "image/webp" ? ".webp" : ".jpg");
      return Object.assign(new File([b], ten, { type: b.type }), { daNen: true });
    } catch (e) { return f; }
  }
  const DUOI = { "application/pdf": "pdf", "image/png": "png", "image/webp": "webp" };
  async function dangAnh(vu, fs) {
    const ds = [];
    for (const [i, f] of fs.entries()) {
      toast(`⏳ Đang tải ảnh ${i + 1}/${fs.length}…`, 60000);
      const b = await nenAnh(f);
      const p = `${vu.nvc}/${vu.id}/${Date.now()}-${Math.random().toString(36).slice(2, 8)}.${DUOI[b.type] || "jpg"}`;
      const { error } = await sb.storage.from(KHO_ANH).upload(p, b, { contentType: b.type || "image/jpeg", upsert: false });
      if (error) throw new Error(`${f.name}: ${error.message}`);
      ds.push(p);
    }
    const { data, error } = await sb.rpc("nvc_thieu_anh_them", { p_vu: vu.id, p_ds: ds });
    if (error) throw error;
    toast(`📷 Đã thêm ${data} ảnh`);
  }
  async function themAnh(vu, fs) {
    try { await dangAnh(vu, fs); } catch (e) { toast("Lỗi tải ảnh: " + (e.message || e), 7000); }
    await moVu(vu.id); taiVu();
  }
  // Bấm ảnh → xem to (dialog chồng lên vụ / form; ←/→ chuyển ảnh, Esc hoặc bấm nền để đóng)
  const XEM = { d: el("dialog", "xem-anh"), ds: [], i: 0 };
  document.body.appendChild(XEM.d);
  XEM.d.onclick = (e) => { if (e.target === XEM.d) XEM.d.close(); };
  XEM.d.onkeydown = (e) => {
    if (XEM.ds.length < 2 || !/^Arrow(Left|Right)$/.test(e.key)) return;
    XEM.i = (XEM.i + (e.key === "ArrowRight" ? 1 : -1) + XEM.ds.length) % XEM.ds.length; veXem();
  };
  function xemAnh(ds, i) { XEM.ds = ds; XEM.i = Math.max(0, i); veXem(); if (!XEM.d.open) XEM.d.showModal(); }
  function veXem() {
    const d = XEM.d, u = XEM.ds[XEM.i], im = el("img"), cap = el("div", "xa-cap");
    d.innerHTML = ""; im.src = u.src; im.alt = u.chu;
    const goc = el("a", "nut", "↗ Mở gốc"); goc.href = u.src; goc.target = "_blank"; goc.rel = "noopener";
    const x = el("button", "nut", "✕"); x.type = "button"; x.setAttribute("aria-label", "Đóng"); x.onclick = () => d.close();
    cap.append(el("span", null, `${XEM.ds.length > 1 ? `${XEM.i + 1}/${XEM.ds.length} · ` : ""}${u.chu}`), goc, x);
    d.append(im, cap);
    if (XEM.ds.length > 1) {
      [["‹", -1, "xa-truoc"], ["›", 1, "xa-sau"]].forEach(([chu, buoc, lop]) => {
        const b = el("button", "xa-nut " + lop, chu); b.type = "button"; b.setAttribute("aria-label", buoc < 0 ? "Ảnh trước" : "Ảnh sau");
        b.onclick = () => { XEM.i = (XEM.i + buoc + XEM.ds.length) % XEM.ds.length; veXem(); };
        d.appendChild(b);
      });
    }
  }
  // Ctrl+V: dán ảnh chụp màn hình / ảnh copy vào form báo thiếu hoặc vụ đang mở (không dán khi đang xem ảnh to)
  document.addEventListener("paste", (e) => {
    const fs = [...((e.clipboardData && e.clipboardData.files) || [])].filter((f) => /^image\//.test(f.type) || f.type === "application/pdf");
    if (!fs.length || XEM.d.open) return;
    if ($("d-th-tao").open) { e.preventDefault(); themAnhMoi(fs); return; }
    if (!$("d-th").open || !T.ct || !dangMo(T.ct.vu)) return;
    e.preventDefault();
    const con = ANH_TOI_DA - T.ct.anh.filter((a) => a.ben === (T.kho ? "kho" : "nvc")).length;
    if (con <= 0) { toast(`Đủ ${ANH_TOI_DA} ảnh của bên mình — gỡ bớt ảnh cũ rồi dán lại`, 4500); return; }
    if (fs.length > con) toast(`Mỗi bên tối đa ${ANH_TOI_DA} ảnh — chỉ lấy ${con} ảnh đầu`, 4500);
    themAnh(T.ct.vu, fs.slice(0, con));
  });
  async function goAnh(a) {
    if (!confirm("Gỡ ảnh này khỏi vụ?")) return;
    const { data: dd, error } = await sb.rpc("nvc_thieu_anh_xoa", { p_id: a.id });
    if (error) { toast(error.message, 5000); return; }
    await sb.storage.from(KHO_ANH).remove([dd]);
    await moVu(T.ct.vu.id); taiVu();
  }
  // ⏰ Kho mở trang: nhờ web nhắc nhà xe các vụ quá hạn (tối đa 30 phút / lần từ máy này; web giới hạn mỗi vụ 1 lần / 24 giờ)
  async function nhacQuaHan() {
    if (Date.now() - (T.nhac || 0) < 30 * 60e3) return;
    T.nhac = Date.now();
    try { const { data } = await sb.rpc("nvc_kho_nhac_qua_han"); if (data) taiVu(); } catch (e) { /* lần sau */ }
  }
  // Vụ đóng / huỷ quá 90 ngày: xoá ảnh qua Storage API (SQL không xoá được tệp) rồi xoá vụ — chạy âm thầm khi kho mở trang
  async function donHetHan() {
    try {
      const { data: ds } = await sb.rpc("nvc_thieu_het_han");
      for (let i = 0; ds && i < ds.length; i += 100) await sb.storage.from(KHO_ANH).remove(ds.slice(i, i + 100));
      await sb.rpc("nvc_thieu_xoa_het_han");
    } catch (e) { /* lần sau làm tiếp */ }
  }

  // ── TẠO / SỬA VỤ: kho (mọi nhà xe) · nhà xe (vụ của mình) ──
  // pre = điền sẵn khi báo từ 1 đơn: {nvc?, mb, quan, ngay_xe}. Ảnh mới: mỗi bên tối đa 3 / vụ (tính cả ảnh đã có khi sửa).
  function moTao(ct, pre = null) {
    T.sua = ct ? ct.vu : null; T.xoa = []; T.anhMoi = []; T.pre = pre;
    T.anhCon = ANH_TOI_DA - (ct ? ct.anh.filter((a) => a.ben === (T.kho ? "kho" : "nvc")).length : 0);
    $("tht-tieu").textContent = ct ? `✏️ Sửa vụ ${ct.vu.ma}` : T.kho ? "➕ Báo thiếu hàng cho nhà xe" : "⚠ Báo thiếu hàng cho kho";
    $("tht-o-nvc").classList.toggle("hidden", !T.kho);
    $("tht-nvc").value = ct ? ct.vu.nvc : (pre && pre.nvc) || T.nvc; $("tht-nvc").disabled = !!ct;
    $("tht-chot").value = ct ? ct.vu.ma_chot : "";
    $("tht-ngay").value = ct ? ct.vu.ngay_xe || "" : (pre && pre.ngay_xe) || "";
    $("tht-gc").value = ct ? ct.vu.ghi_chu : "";
    $("tht-ds").innerHTML = "";
    (ct ? ct.dong : [{ mb: pre ? pre.mb : "", quan: pre ? pre.quan : "" }]).forEach((d) => dongSua(d));
    $("tht-dan").value = ""; $("tht-loi").textContent = "";
    // Bill đã có vụ đang mở → server gộp mã mới vào vụ đó (1 bill = 1 vụ mở); báo trước cho người nhập biết
    const gop = !ct && pre && pre.mb ? T.vu.find((x) => dangMo(x) && (!pre.nvc || x.nvc === pre.nvc)
      && (x.ds_mb || "").split(" ").includes(pre.mb)) : null;
    $("tht-gop").classList.toggle("hidden", !gop);
    $("tht-gop").textContent = gop ? `🔗 Bill ${pre.mb} đang có vụ ${gop.ma} mở (${gop.so_ma} mã) — mã bạn nhập sẽ THÊM vào vụ đó, không tạo vụ mới.` : "";
    $("tht-gui").textContent = ct ? "💾 Lưu vụ" : gop ? `📨 Thêm vào vụ ${gop.ma}` : T.kho ? "📨 Gửi vụ cho nhà xe" : "📨 Gửi kho";
    veAnhMoi();
    if ($("d-th").open) $("d-th").close();
    $("d-th-tao").showModal();
    taiMaHang();
    const dau = $("tht-ds").querySelector(".th-sua");
    const vao = pre ? dau.querySelector(".t-mh") : ct ? $("tht-chot")
      : T.kho && !$("tht-nvc").value ? $("tht-nvc") : dau.querySelector(".t-mb");
    setTimeout(() => vao && vao.focus(), 50);
  }
  $("th-tao").onclick = () => moTao(null);
  // Chi tiết đơn → ⚠ Báo hàng thiếu (vụ gắn sẵn mã bill / quán / ngày giao xe của đơn). Kho: nvc = nhà xe đang xem.
  window.thieuBaoTuDon = (r, nvc = "") => {
    const d = r.du_lieu || {};
    moTao(null, { nvc, mb: d.mb || "", quan: d.q || "", ngay_xe: r.ngay_xe || "" });
  };
  // Kho: tra đơn trên web → ⚠ Báo thiếu ngay từ đơn (điền sẵn nhà xe, mã bill, quán, ngày giao xe)
  let henTra = null;
  $("th-tra").oninput = () => {
    clearTimeout(henTra);
    const q = $("th-tra").value.trim(), box = $("th-tra-kq");
    if (q.length < 3) { box.innerHTML = ""; return; }
    henTra = setTimeout(async () => {
      const { data, error } = await sb.rpc("nvc_kho_tra_don", { p_q: q });
      box.innerHTML = "";
      if (error) { box.appendChild(el("small", "loi-nho", error.message)); return; }
      const ds = (data || []).filter((x) => !T.nvc || x.nvc === T.nvc);
      if (T.nvc && ds.length < (data || []).length) {
        box.appendChild(el("small", "mo", `Đang tra trong ${$("th-nvc").selectedOptions[0].dataset.ten} — chọn "Tất cả nhà xe" để tra mọi nhà xe`));
      }
      ds.slice(0, 20).forEach((x) => {
        const r = el("div", "th-tra-dong"), a = el("div");
        a.appendChild(el("b", null, `${x.mb || x.id} · ${x.quan || "(không tên)"}`)); a.appendChild(el("br"));
        a.appendChild(el("small", null, [x.ten_nvc, x.ngay_xe && "giao xe " + vn(x.ngay_xe), x.huy && "đã huỷ", x.dia_chi]
          .filter(Boolean).join(" · ")));
        const b = el("button", "nut", "⚠ Báo thiếu"); b.type = "button";
        b.onclick = () => moTao(null, { nvc: x.nvc, mb: x.mb || "", quan: x.quan || "", ngay_xe: x.ngay_xe || "" });
        r.append(a, b); box.appendChild(r);
      });
      if (!ds.length) box.appendChild(el("small", "mo", "Không thấy đơn nào khớp."));
    }, 400);
  };
  ["tht-x", "tht-huy"].forEach((id) => { $(id).onclick = () => $("d-th-tao").close(); });
  function dongSua(d = {}) {
    const r = el("div", "th-sua"), khoa = !!d.xu_ly;
    r.dataset.id = d.id || "";
    const o = (cls, v, ph, so_ = false) => {
      const i = el("input", cls); i.value = v ?? ""; i.placeholder = ph; i.disabled = khoa; i.setAttribute("aria-label", ph);
      if (so_) { i.type = "number"; i.min = "0"; i.step = "any"; i.inputMode = "decimal"; }
      r.appendChild(i); return i;
    };
    const mb = o("t-mb", d.mb, "Mã bill"), q = o("t-q", d.quan, "Quán (tự điền)");
    const mh = o("t-mh", d.ma_hang, "Gõ mã / tên…"), h = o("t-h", d.hang, "Tên hàng (gõ để tìm)");
    o("t-sl", d.sl, "SL thiếu", true); const dvt = o("t-dvt", d.dvt, "ĐVT");
    mb.setAttribute("list", "th-ds-don");
    [mh, h].forEach((i) => {
      i.autocomplete = "off";
      i.addEventListener("input", () => moGoiY(i));
      i.addEventListener("keydown", phimGoiY);
      i.addEventListener("blur", anGoiY);
    });
    h.addEventListener("change", () => {
      const ma = mh.value.trim() ? "" : timMa(h.value), v = T.mh.get(ma);
      if (v) { mh.value = ma; if (v.dvt && !dvt.value) dvt.value = v.dvt; }
    });
    mb.addEventListener("input", () => goiYDon(mb.value));
    mb.addEventListener("change", () => { const x = T.don.get(mb.value.trim()); if (x && !q.value) q.value = x; });
    mh.addEventListener("change", () => {
      const ma = timMa(mh.value), v = T.mh.get(ma);
      mh.value = ma;
      mh.classList.toggle("la", !!ma && T.mh.size > 0 && !v);
      mh.title = mh.classList.contains("la") ? "Mã chưa có trong danh mục — vẫn gửi được, nhớ ghi tên hàng" : "";
      if (v) { h.value = v.ten; if (v.dvt) dvt.value = v.dvt; }
    });
    const x = el("button", "nut-ph", "✕"); x.type = "button"; x.disabled = khoa;
    x.title = khoa ? "Nhà xe đã xử lý mã này — không bỏ được" : "Bỏ mã này";
    x.onclick = () => { if (d.id) T.xoa.push(d.id); r.remove(); };
    r.appendChild(x);
    $("tht-ds").appendChild(r);
    return r;
  }
  $("tht-them").onclick = () => {
    const p = T.pre;   // báo từ 1 đơn: dòng mới cùng đơn đó, chỉ cần chọn mã hàng
    dongSua(p ? { mb: p.mb, quan: p.quan } : {}).querySelector(p ? ".t-mh" : ".t-mb").focus();
  };
  // Dán từ Excel: mỗi dòng "Mã bill ⇥ Mã hàng (hoặc tên hàng) ⇥ SL ⇥ ĐVT" (copy nhiều ô liền nhau)
  $("tht-dan-nut").onclick = async () => {
    const ds = $("tht-dan").value.split(/\r?\n/).map((x) => x.split("\t").map((c) => c.trim())).filter((c) => c.some(Boolean));
    if (!ds.length) return;
    await taiMaHang();
    [...$("tht-ds").querySelectorAll(".th-sua")].forEach((r) => {
      if (!r.dataset.id && [...r.querySelectorAll("input")].every((i) => !i.value || i.classList.contains("t-mb") || i.classList.contains("t-q"))) r.remove();
    });
    ds.forEach(([mb, hang, sl, dvt]) => {
      const ma = timMa(hang), v = T.mh.get(ma);
      mb = mb || (T.pre ? T.pre.mb : "");
      dongSua({ mb, quan: T.don.get(mb) || (T.pre && mb === T.pre.mb ? T.pre.quan : ""), ma_hang: v ? ma : "", hang: v ? v.ten : hang,
        sl: sl ? Number(String(sl).replace(",", ".")) || "" : "", dvt: dvt || (v ? v.dvt : "") });
    });
    $("tht-dan").value = ""; $("tht-dan").closest("details").open = false;
    toast(`Đã thêm ${ds.length} dòng`);
  };
  let henDon = null;
  function goiYDon(q) {
    clearTimeout(henDon);
    q = q.trim();
    if (q.length < 3) return;
    if (!T.kho) {                        // nhà xe: gợi ý từ đơn đã tải trên trang, không gọi mạng
      const k = khongDau(q), dl = $("th-ds-don");
      dl.innerHTML = "";
      let n = 0;
      for (const r of don.values()) {
        const d = r.du_lieu || {};
        if (!d.mb || !khongDau(`${d.mb} ${d.q || ""}`).includes(k)) continue;
        T.don.set(d.mb, d.q || "");
        const o = el("option"); o.value = d.mb; o.label = [d.q, r.ngay_xe && vn(r.ngay_xe).slice(0, 5)].filter(Boolean).join(" · ");
        dl.appendChild(o);
        if (++n >= 30) break;
      }
      return;
    }
    henDon = setTimeout(async () => {
      const { data } = await sb.rpc("nvc_kho_tra_don", { p_q: q });
      const nvc = $("tht-nvc").value, dl = $("th-ds-don");
      dl.innerHTML = "";
      (data || []).filter((x) => !nvc || x.nvc === nvc).slice(0, 30).forEach((x) => {
        if (!x.mb) return;
        T.don.set(x.mb, x.quan || "");
        const o = el("option"); o.value = x.mb; o.label = [x.quan, x.ngay_xe && vn(x.ngay_xe).slice(0, 5), x.huy && "đã huỷ"].filter(Boolean).join(" · ");
        dl.appendChild(o);
      });
    }, 300);
  }
  // Ảnh trong form: nén NGAY khi chọn / dán → ô ảnh hiện dung lượng thật sẽ tải lên
  async function themAnhMoi(fs) {
    const con = T.anhCon - T.anhMoi.length;
    if (con <= 0) { toast(`Đủ ${ANH_TOI_DA} ảnh của bên mình`, 4000); return; }
    if (fs.length > con) toast(`Mỗi bên tối đa ${ANH_TOI_DA} ảnh — chỉ lấy ${con} ảnh đầu`, 4500);
    T.anhMoi.push(...(await Promise.all(fs.slice(0, con).map(nenAnh))));
    veAnhMoi();
  }
  function veAnhMoi() {
    const g = $("tht-anh"); g.innerHTML = "";
    const xem = [];
    T.anhMoi.forEach((f, i) => {
      const fi = el("figure");
      if (/^image\//.test(f.type)) {
        const im = el("img"), src = URL.createObjectURL(f), k = xem.length;
        im.src = src; im.alt = f.name; im.onclick = () => xemAnh(xem, k); fi.appendChild(im);
        xem.push({ src, chu: `${f.name} · ${Math.round(f.size / 1024)}KB` });
      } else fi.appendChild(el("span", "pdf", "📄 " + f.name));
      const cap = el("figcaption", null, `${Math.round(f.size / 1024)}KB`), b = el("button", "nut-ph", "✕");
      b.type = "button"; b.title = "Bỏ ảnh"; b.onclick = () => { T.anhMoi.splice(i, 1); veAnhMoi(); };
      cap.appendChild(b); fi.appendChild(cap); g.appendChild(fi);
    });
    const con = T.anhCon - T.anhMoi.length;
    if (con > 0) g.appendChild(nutChonAnh(`➕ Chọn ảnh / chụp (còn ${con})`, themAnhMoi));
    else g.appendChild(el("p", "trong-nho", `Đủ ${ANH_TOI_DA} ảnh của bên mình — gỡ bớt ảnh cũ trong vụ nếu cần thay.`));
  }
  $("f-th").onsubmit = async (e) => {
    e.preventDefault();
    const loi = (m) => { $("tht-loi").textContent = m; };
    const dong = [...$("tht-ds").querySelectorAll(".th-sua")].filter((r) => !r.querySelector("input").disabled).map((r) => {
      const g = (c) => r.querySelector("." + c).value.trim();
      return { id: r.dataset.id ? Number(r.dataset.id) : null, mb: g("t-mb"), quan: g("t-q"), ma_hang: g("t-mh"), hang: g("t-h"),
        sl: g("t-sl") === "" ? 0 : Number(g("t-sl")), dvt: g("t-dvt") };
    }).filter((d) => d.id || d.ma_hang || d.hang || (T.kho && d.mb));
    const nvc = $("tht-nvc").value;
    if (T.kho && !T.sua && !nvc) { loi("Chọn nhà xe"); return; }
    if (!T.sua && !dong.length) { loi(T.kho ? "Thêm ít nhất 1 mã thiếu (mã bill hoặc mã hàng)" : "Chọn mã hàng thiếu (hoặc ghi tên hàng)"); return; }
    if (dong.some((d) => !(d.sl > 0))) { loi("Nhập số lượng thiếu (> 0) cho từng mã"); return; }
    const p = { ma_chot: $("tht-chot").value.trim(), ngay_xe: $("tht-ngay").value, ghi_chu: $("tht-gc").value.trim(), dong };
    if (T.kho) { Object.assign(p, { nvc, xoa: T.xoa }); if (T.sua) p.id = T.sua.id; }
    else p.mb = (T.pre && T.pre.mb) || (dong.find((d) => d.mb) || {}).mb || "";
    $("tht-gui").disabled = true; loi("");
    const { data: vu, error } = await sb.rpc(T.kho ? "nvc_thieu_luu" : "nvc_thieu_nvc_bao", { p });
    if (error) { $("tht-gui").disabled = false; loi(error.message); return; }
    let loiAnh = "";
    if (T.anhMoi.length) { try { await dangAnh(vu, T.anhMoi); } catch (er) { loiAnh = er.message || String(er); } }
    $("tht-gui").disabled = false;
    $("d-th-tao").close();
    toast(loiAnh ? `Đã lưu vụ ${vu.ma} nhưng lỗi tải ảnh: ${loiAnh} — mở vụ thêm lại ảnh` : T.sua ? "💾 Đã lưu vụ"
      : vu.gop ? `🔗 Đã thêm ${vu.moi} mã vào vụ ${vu.ma} (cùng bill — không tạo vụ mới)`
      : T.kho ? `📨 Đã gửi vụ ${vu.ma} cho nhà xe` : `📨 Đã báo kho vụ ${vu.ma} — chọn cách xử lý từng mã rồi bấm "Gửi xử lý cho kho"`, 7000);
    await taiVu();
    moVu(vu.id);
  };

  // ── 📥 XUẤT EXCEL bảng kê thiếu hàng (chốt cuối tháng / đối chiếu): lọc khoảng ngày → tải vụ + từng mã → excel.js dựng file
  const iso = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  const ngaySau = (s) => { const d = new Date(s + "T00:00:00"); d.setDate(d.getDate() + 1); return iso(d); };
  async function taiHet(tao) {          // PostgREST trả tối đa 1000 dòng / lần → lấy từng trang
    const kq = [];
    for (let i = 0; ; i += 1000) {
      const { data, error } = await tao().range(i, i + 999);
      if (error) throw error;
      kq.push(...(data || []));
      if (!data || data.length < 1000) return kq;
    }
  }
  (() => {
    const n = new Date(), y = n.getFullYear(), m = n.getMonth(), box = $("thx-nhanh");
    [["Tháng này", new Date(y, m, 1), n], ["Tháng trước", new Date(y, m - 1, 1), new Date(y, m, 0)],
      ["7 ngày qua", new Date(y, m, n.getDate() - 6), n], ["Hôm nay", n, n]].forEach(([chu, tu, den]) => {
      const b = el("button", "nut", chu); b.type = "button";
      b.onclick = () => { $("thx-tu").value = iso(tu); $("thx-den").value = iso(den); };
      box.appendChild(b);
    });
  })();
  $("th-xuat").onclick = () => {
    const n = new Date();
    if (!$("thx-tu").value) { $("thx-tu").value = iso(new Date(n.getFullYear(), n.getMonth(), 1)); $("thx-den").value = iso(n); }
    $("thx-o-nvc").classList.toggle("hidden", !T.kho);
    if (T.kho) {
      const s = $("thx-nvc");
      if (!s.options.length) [...$("th-nvc").options].forEach((o) => s.appendChild(new Option(o.dataset.ten || o.text, o.value)));
      s.value = T.nvc;
    }
    $("thx-loi").textContent = ""; $("thx-gui").disabled = false;
    $("d-th-xuat").showModal();
  };
  ["thx-x", "thx-huy"].forEach((id) => { $(id).onclick = () => $("d-th-xuat").close(); });
  $("f-thx").onsubmit = async (e) => {
    e.preventDefault();
    const tu = $("thx-tu").value, den = $("thx-den").value, theo = $("thx-theo").value, tt = $("thx-tt").value;
    const nvc = T.kho ? $("thx-nvc").value : "", loi = (m) => { $("thx-loi").textContent = m; }, nut = $("thx-gui");
    if (!tu || !den || tu > den) { loi("Chọn khoảng ngày (từ ngày ≤ đến ngày)"); return; }
    nut.disabled = true; nut.textContent = "⏳ Đang tải dữ liệu…"; loi("");
    try {
      const vu = await taiHet(() => {
        let q = sb.from("nvc_v_thieu").select("*").order("tao_luc").order("id");
        q = theo === "ngay_xe" ? q.gte("ngay_xe", tu).lte("ngay_xe", den)
          : q.gte("tao_luc", `${tu}T00:00:00+07:00`).lt("tao_luc", `${ngaySau(den)}T00:00:00+07:00`);
        if (nvc) q = q.eq("nvc", nvc);
        if (tt === "dong") q = q.eq("trang_thai", "dong");
        else if (tt === "mo") q = q.in("trang_thai", ["cho_nvc", "cho_kho"]);
        else if (tt === "") q = q.neq("trang_thai", "huy");
        return q;
      });
      if (!vu.length) { loi("Không có vụ thiếu hàng nào trong khoảng này."); return; }
      const dong = [];
      for (let i = 0; i < vu.length; i += 150) {
        const ids = vu.slice(i, i + 150).map((v) => v.id);
        dong.push(...await taiHet(() => sb.from("nvc_thieu_dong").select("*").in("vu_id", ids).order("vu_id").order("id")));
      }
      nut.textContent = "⏳ Đang dựng file Excel…";
      const pham = T.kho ? (nvc ? $("thx-nvc").selectedOptions[0].text : "Tất cả nhà xe") : (vu[0].ten_nvc || "");
      const kq = await window.xuatExcelThieu(vu, dong, { tu, den, theo, pham, tt: $("thx-tt").selectedOptions[0].text, kho: T.kho });
      $("d-th-xuat").close();
      toast(`📥 Đã tải ${kq.ten} — ${vu.length} vụ · ${dong.length} mã`, 6000);
    } catch (er) { loi("Lỗi xuất Excel: " + (er.message || er)); }
    finally { nut.disabled = false; nut.textContent = "📥 Tải file Excel"; }
  };
})();
