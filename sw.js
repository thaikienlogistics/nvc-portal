"use strict";
// 🔔 Nhận thông báo (Web Push) app kho gửi — hiện lên máy / điện thoại kể cả khi trang đang đóng. Bấm thông báo → mở trang
// (đang mở thì đưa lên trước + tải lại dữ liệu). Cùng tag (vd 'don', 'thieu-12') → tin mới thay tin cũ, không chồng.
self.addEventListener("push", (e) => {
  let d = {};
  try { d = e.data ? e.data.json() : {}; } catch (er) { d = { tieu_de: e.data ? e.data.text() : "" }; }
  e.waitUntil(self.registration.showNotification(d.tieu_de || "Đơn giao nhà xe", {
    body: d.noi_dung || "", tag: d.tag || undefined, renotify: !!d.tag, icon: "icon-192.png", badge: "icon-192.png",
    data: { url: d.url || self.registration.scope },
  }));
});
self.addEventListener("notificationclick", (e) => {
  e.notification.close();
  const url = (e.notification.data && e.notification.data.url) || self.registration.scope;
  e.waitUntil(self.clients.matchAll({ type: "window", includeUncontrolled: true }).then((ds) => {
    const c = ds.find((x) => x.url.startsWith(self.registration.scope));
    if (c) { c.postMessage("tai-lai"); return c.focus(); }
    return self.clients.openWindow(url);
  }));
});
