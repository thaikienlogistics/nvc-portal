"use strict";
// 📥 FILE EXCEL CHO NHÀ XE — dựng lại ĐÚNG mẫu "Xuất & Gửi NVC" của app QuanLyChanhXe (main_window._do_export): sheet
// "Tổng hợp" + mỗi hình thức 1 sheet (Xe tháng · Xe chuyến · KG · M3 · Thu hồi hàng · BHX · Khác), tiêu đề màu NVC,
// cột / độ rộng / dòng TỔNG CỘNG / chỗ ký như file đang gửi qua Zalo. Thư viện ExcelJS chỉ tải khi bấm (≈1 MB).
(function () {
  const EXCELJS = "https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js";
  let dangTai = null;
  const taiThuVien = () => dangTai || (dangTai = new Promise((ok, loi) => {
    if (window.ExcelJS) return ok();
    const s = document.createElement("script");
    s.src = EXCELJS; s.onload = () => ok(); s.onerror = () => { dangTai = null; loi(new Error("Không tải được thư viện Excel — kiểm tra mạng")); };
    document.head.appendChild(s);
  }));
  const ARGB = (h) => "FF" + String(h || "37474F").replace("#", "").toUpperCase();
  const nhat = (hex, f) => {
    const h = String(hex || "37474F").replace("#", "");
    const c = [0, 2, 4].map((i) => parseInt(h.slice(i, i + 2), 16)).map((v) => Math.round(v + (255 - v) * f));
    return c.map((v) => v.toString(16).padStart(2, "0")).join("").toUpperCase();
  };
  const vn = (s) => { s = String(s || ""); return /^\d{4}-\d{2}-\d{2}/.test(s) ? `${s.slice(8, 10)}/${s.slice(5, 7)}/${s.slice(0, 4)}` : s; };
  const bayGio = () => { const d = new Date(), p = (n) => String(n).padStart(2, "0"); return `${p(d.getDate())}/${p(d.getMonth() + 1)}/${d.getFullYear()} ${p(d.getHours())}:${p(d.getMinutes())}`; };
  const THIN = { style: "thin", color: { argb: "FFD0D7DE" } };
  const VIEN = { top: THIN, left: THIN, bottom: THIN, right: THIN };
  const NEN = (hex) => ({ type: "pattern", pattern: "solid", fgColor: { argb: ARGB(hex) } });
  const DXE_BG = ["FFF3E0", "E8F5E9", "E3F2FD", "F3E5F5", "FFF9C4", "FCE4EC", "E0F2F1", "EDE7F6", "F1F8E9", "FBE9E7", "E0F7FA", "F5F5F5", "FFF8E1", "E8EAF6", "F9FBE7"];
  const DXE_FG = ["E65100", "1B5E20", "0D47A1", "4A148C", "F57F17", "880E4F", "004D40", "311B92", "33691E", "BF360C", "006064", "424242", "FF6F00", "1A237E", "558B2F"];
  const BS_MAU = ["", "C62828", "F9A825", "E65100", "6A1B9A", "1565C0"];
  const BS_BG = { 1: "FFFDE7", 2: "FFCDD2", 3: "FFE0B2", 4: "E8EAF6", 5: "E0F2F1" };
  const BS_FG = { 1: "E65100", 2: "C62828", 3: "BF360C", 4: "3949AB", 5: "00695C" };
  const NHOM = { XeThang: "Xe tháng", XeChuyen: "Xe chuyến", KG: "KG", M3: "M3", "Thu_hồi_hàng": "Thu hồi hàng", BHX: "BHX", Khac: "Khác" };
  const THU_TU = ["XeThang", "XeChuyen", "KG", "M3", "Thu_hồi_hàng", "BHX", "Khac"];
  const tenSheet = (s) => String(s).replace(/[\\/*?:[\]]/g, "_").slice(0, 28);

  function tieuDe(ws, cuoi, chu1, nen1, chu2, nen2, mauChu2, dam2) {
    ws.mergeCells(`A1:${cuoi}1`);
    const a = ws.getCell("A1");
    a.value = chu1; a.font = { bold: true, size: 13, color: { argb: "FFFFFFFF" } }; a.fill = NEN(nen1);
    a.alignment = { vertical: "middle", horizontal: "left" }; a.border = VIEN; ws.getRow(1).height = 26;
    ws.mergeCells(`A2:${cuoi}2`);
    const b = ws.getCell("A2");
    b.value = chu2; b.fill = NEN(nen2); b.border = VIEN; b.alignment = { vertical: "middle", horizontal: "left" };
    b.font = dam2 ? { bold: true, size: 11, color: { argb: "FFFFFFFF" } } : { italic: true, size: 10, color: { argb: ARGB(mauChu2) } };
    ws.getRow(2).height = dam2 ? 20 : 16;
    ws.getRow(3).height = 4;
  }
  function hangTieuDe(ws, cot, mau) {
    const r = ws.getRow(4);
    cot.forEach((h, i) => {
      const c = r.getCell(i + 1);
      c.value = h; c.fill = NEN(mau); c.font = { bold: true, size: 10, color: { argb: "FFFFFFFF" } }; c.border = VIEN;
      c.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
    });
    r.height = 22;
  }
  const mauNgay = (ds) => { const m = new Map(); ds.forEach((r) => { const d = r.d.nx; if (d && !m.has(d)) m.set(d, m.size % DXE_BG.length); }); return m; };

  async function xuat(dsDon, hang) {
    await taiThuVien();
    const ds = dsDon.map((r) => ({ id: r.id, d: r.du_lieu || {}, lw: r.len_web }));
    const gioVn = (s) => { if (!s) return ""; const d = new Date(s), p = (n) => String(n).padStart(2, "0");
      return `${p(d.getHours())}:${p(d.getMinutes())} ${p(d.getDate())}/${p(d.getMonth() + 1)}/${d.getFullYear()}`; };
    if (!ds.length) throw new Error("Không có đơn nào để xuất");
    const wb = new window.ExcelJS.Workbook();
    wb.creator = "Kho — Đơn giao nhà xe";
    const mau = String(hang.mau || "#37474F").replace("#", "") || "37474F";
    const tenNvc = hang.ten || hang.ma;
    const bs = Math.max(0, ...ds.map((r) => Number(r.d.bs) || 0));
    const bsTag = bs ? `  ★ BỔ SUNG L${bs} ★` : "";
    const bsMau = bs ? BS_MAU[Math.min(bs, BS_MAU.length - 1)] : "";
    const soCpg = ds.filter((r) => r.d.ng === "CPG").length;
    // ── Tổng hợp ──
    const ws0 = wb.addWorksheet("Tổng hợp", { views: [{ state: "frozen", ySplit: 4 }] });
    tieuDe(ws0, "R", `  TỔNG HỢP — ${bayGio()}  │  ${ds.length} đơn${bsTag}`, "1A237E",
      bs ? `  ★ ĐƠN BỔ SUNG L${bs}  │  CPG: ${soCpg} đơn  │  ThaiKien: ${ds.length - soCpg} đơn` : `  CPG: ${soCpg} đơn  │  ThaiKien: ${ds.length - soCpg} đơn`,
      bs ? bsMau : "E8EAF6", "546E7A", !!bs);
    hangTieuDe(ws0, ["Nguồn", "Mã Bill", "Mã KH", "Tên quán", "Địa chỉ", "Quận", "KG", "M3", "NVC gốc", "NVC đã gán", "Hình thức",
      "Xe chuyến", "Loại xe", "Ngày giao xe", "Ngày giao quán", "Ghi chú 1", "Ghi chú 2", "Số ĐT", "File nguồn", "Lên web lúc"], "1A237E");
    const tong = [...ds].sort((a, b) => (a.d.nx || "9999").localeCompare(b.d.nx || "9999") || (a.d.xc || "").localeCompare(b.d.xc || "")
      || (a.d.f || "").localeCompare(b.d.f || "") || (a.d.ts || "").localeCompare(b.d.ts || ""));
    const ng0 = mauNgay(tong);
    let tkg = 0, tm3 = 0;
    tong.forEach((r, i) => {
      const d = r.d, row = ws0.getRow(5 + i), cpg = d.ng === "CPG", lv = Number(d.bs) || 0;
      tkg += Number(d.kg) || 0; tm3 += Number(d.m3) || 0;
      const nen = lv ? (BS_BG[lv] || "FCE4EC") : cpg ? "F3E5F5" : ((i + 1) % 2 === 0 ? "F5F7FF" : "FFFFFF");
      [d.ng || "ThaiKien", d.mb, d.kh, d.q, d.dc, d.kv, Number(d.kg) || 0, Number(d.m3) || 0, d.goc, tenNvc, d.pp || "", d.xc || "", d.lx,
        vn(d.nx), vn(d.nq), d.g1, d.g2, d.dt, d.f, gioVn(r.lw)].forEach((v, j) => {
        const c = row.getCell(j + 1), ci = j + 1;
        c.value = v ?? ""; c.border = VIEN; c.fill = NEN(nen);
        if (ci === 1) { c.alignment = { horizontal: "center" }; c.font = { bold: true, size: 9, color: { argb: cpg ? "FF6A1B9A" : "FF1565C0" } }; }
        else if (ci === 2) { c.alignment = { horizontal: "center" }; c.font = { name: "Consolas", size: 9, color: { argb: "FF546E7A" } }; }
        else if (ci === 7 || ci === 8) { c.alignment = { horizontal: "right" }; c.numFmt = "#,##0.##"; }
        else if (ci === 10) c.font = { bold: true, size: 10, color: { argb: ARGB(mau) } };
        else if (ci === 14 && ng0.has(d.nx)) { const k = ng0.get(d.nx); c.fill = NEN(DXE_BG[k]); c.font = { bold: true, size: 10, color: { argb: ARGB(DXE_FG[k]) } }; c.alignment = { horizontal: "center", vertical: "middle" }; }
        else if (ci === 15) c.alignment = { horizontal: "center", vertical: "middle" };
        else if (ci === 16 && lv) { c.font = { bold: true, size: 10, color: { argb: ARGB(BS_FG[lv] || "C62828") } }; c.fill = NEN(BS_BG[lv] || "FCE4EC"); }
      });
      row.height = 19;
    });
    dongTong(ws0, 5 + tong.length, "F", 7, 8, tkg, tm3, 20);
    [9, 14, 13, 26, 38, 18, 8, 8, 22, 14, 11, 20, 10, 13, 14, 22, 22, 14, 28, 17].forEach((w, i) => { ws0.getColumn(i + 1).width = w; });
    // ── mỗi hình thức 1 sheet ──
    const nhom = new Map();
    ds.forEach((r) => { const k = NHOM[r.d.nh] ? r.d.nh : "Khac"; if (!nhom.has(k)) nhom.set(k, []); nhom.get(k).push(r); });
    const nvcSafe = (tenNvc.replace(/ /g, "").replace(/[^A-Za-z0-9]/g, "").slice(0, 14)) || "NVC";
    const files = [...new Set(ds.map((r) => r.d.f).filter(Boolean))].join(", ");
    const nhatMau = nhat(mau, 0.88);
    THU_TU.filter((k) => nhom.has(k)).forEach((k) => {
      const rows = nhom.get(k).sort((a, b) => (a.d.nx || "9999").localeCompare(b.d.nx || "9999") || (a.d.f || "").localeCompare(b.d.f || "")
        || (a.d.ts || "").localeCompare(b.d.ts || ""));
      const ws = wb.addWorksheet(tenSheet(`${nvcSafe}_${k}`), {
        views: [{ state: "frozen", ySplit: 4 }],
        pageSetup: { orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0 } });
      tieuDe(ws, "Q", `  NVC: ${tenNvc}  —  ${NHOM[k]}  (${rows.length} đơn)${bsTag}`, mau,
        bs ? `  ★ ĐƠN BỔ SUNG L${bs}  │  Xuất: ${bayGio()}  │  File: ${files}` : `  Xuất: ${bayGio()}  │  File nguồn: ${files}`,
        bs ? bsMau : nhatMau, "546E7A", !!bs);
      hangTieuDe(ws, ["STT", "Nguồn", "Mã Bill", "Mã KH", "Tên quán", "Địa chỉ", "Quận / Khu vực", "KG", "M3", "NVC gốc (file)",
        "Tên chuyến / H.thức", "Loại xe", "Ngày giao xe", "Ngày giao quán", "Ghi chú 1", "Ghi chú 2", "Số ĐT", "File nguồn"], mau);
      const xen = /KG/.test(k) ? "FFFDE7" : /M3/.test(k) ? "E8F5E9" : /Xe/.test(k) ? "EDE7F6" : nhat(mau, 0.94);
      const ng = mauNgay(rows);
      let kg = 0, m3 = 0;
      rows.forEach((r, i) => {
        const d = r.d, row = ws.getRow(5 + i), cpg = d.ng === "CPG", lv = Number(d.bs) || 0, stt = i + 1;
        kg += Number(d.kg) || 0; m3 += Number(d.m3) || 0;
        const nen = lv ? (BS_BG[lv] || "FCE4EC") : cpg ? "F3E5F5" : (stt % 2 === 0 ? xen : "FFFFFF");
        [stt, d.ng || "ThaiKien", d.mb, d.kh, d.q, d.dc, d.kv, Number(d.kg) || 0, Number(d.m3) || 0, d.goc, d.ht, d.lx, vn(d.nx), vn(d.nq),
          d.g1, d.g2, d.dt, d.f].forEach((v, j) => {
          const c = row.getCell(j + 1), ci = j + 1;
          c.value = v ?? ""; c.fill = NEN(nen); c.border = VIEN; c.font = { size: 10 };
          if (ci === 1) { c.alignment = { horizontal: "center" }; c.font = { size: 9, color: { argb: "FF78909C" } }; }
          else if (ci === 2) { c.alignment = { horizontal: "center" }; c.font = { bold: true, size: 9, color: { argb: cpg ? "FF6A1B9A" : "FF1565C0" } }; }
          else if (ci === 3) { c.alignment = { horizontal: "center" }; c.font = { name: "Consolas", size: 9, color: { argb: "FF546E7A" } }; }
          else if (ci === 8 || ci === 9) { c.alignment = { horizontal: "right", vertical: "middle" }; c.font = { bold: true, size: 10 }; c.numFmt = "#,##0.##"; }
          else if (ci === 10) c.font = { size: 9, italic: true, color: { argb: "FF78909C" } };
          else if (ci === 13 && ng.has(d.nx)) { const q = ng.get(d.nx); c.fill = NEN(DXE_BG[q]); c.font = { bold: true, size: 10, color: { argb: ARGB(DXE_FG[q]) } }; c.alignment = { horizontal: "center", vertical: "middle" }; }
          else if (ci === 14) c.alignment = { horizontal: "center", vertical: "middle" };
          else if (ci === 15 && lv) { c.font = { bold: true, size: 10, color: { argb: ARGB(BS_FG[lv] || "C62828") } }; c.fill = NEN(BS_BG[lv] || "FCE4EC"); }
        });
        row.height = 20;
      });
      const dt = dongTong(ws, 5 + rows.length, "G", 8, 9, kg, m3, 18);
      if (k === "KG" || k === "M3") {
        [[1, "Người lập phiếu"], [5, "NVC xác nhận"], [10, "Kế toán"]].forEach(([ci, chu]) => {
          const c = ws.getRow(dt + 2).getCell(ci); c.value = chu; c.font = { bold: true, size: 10, color: { argb: "FF1565C0" } }; c.alignment = { horizontal: "center" };
          const g = ws.getRow(dt + 4).getCell(ci); g.value = "___________________"; g.alignment = { horizontal: "center" };
        });
      }
      [5, 9, 14, 13, 26, 38, 18, 8, 8, 22, 22, 12, 13, 13, 14, 22, 14, 28].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
    });
    const buf = await wb.xlsx.writeBuffer();
    const d = new Date(), p = (n) => String(n).padStart(2, "0");
    const ten = `${(tenNvc || "NVC").replace(/[^A-Za-z0-9]/g, "_")}_${p(d.getDate())}${p(d.getMonth() + 1)}${d.getFullYear()}_${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}.xlsx`;
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
    a.download = ten;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 60000);
    return { ten, so_sheet: wb.worksheets.length, so_don: ds.length };
  }
  function dongTong(ws, r, cuoiGop, cKg, cM3, kg, m3, soCot) {
    ws.mergeCells(`A${r}:${cuoiGop}${r}`);
    const row = ws.getRow(r), nen = NEN("FFF9C4");
    const a = row.getCell(1); a.value = "TỔNG CỘNG"; a.font = { bold: true, size: 11, color: { argb: "FF1A237E" } }; a.fill = nen; a.border = VIEN; a.alignment = { horizontal: "center", vertical: "middle" };
    [[cKg, Math.round(kg * 100) / 100, "#,##0.##"], [cM3, Math.round(m3 * 10000) / 10000, "#,##0.####"]].forEach(([ci, v, f]) => {
      const c = row.getCell(ci); c.value = v; c.font = { bold: true, size: 11, color: { argb: "FFB71C1C" } }; c.fill = nen; c.border = VIEN; c.numFmt = f; c.alignment = { horizontal: "right" };
    });
    for (let ci = cM3 + 1; ci <= soCot; ci++) { const c = row.getCell(ci); c.fill = nen; c.border = VIEN; }
    row.height = 22;
    return r;
  }
  window.xuatExcelNvc = xuat;
})();
