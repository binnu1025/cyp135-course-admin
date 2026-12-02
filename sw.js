// CYP135 票務系統 PWA Service Worker
// 刻意不做離線 HTML 快取：本系統頻繁發版且依賴即時 GAS 資料，
// 保持純網路轉發可滿足 Android/Chrome PWA 安裝條件，同時避免使用者卡在舊版畫面。
self.addEventListener('install', function () {
  self.skipWaiting();
});

self.addEventListener('activate', function (event) {
  event.waitUntil(self.clients.claim());
});

self.addEventListener('fetch', function () {
  // 交由瀏覽器預設網路請求處理
});
