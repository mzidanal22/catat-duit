// Service worker ringan agar Catat Duit bisa di-install sebagai PWA di HP.
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', (e) => e.waitUntil(self.clients.claim()));
