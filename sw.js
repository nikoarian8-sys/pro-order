/* PRO Order — service worker: shows order notifications (app can be closed). */
const API_URL = 'https://script.google.com/macros/s/AKfycbzWCcU1kaJ8MhkQ3qIl-Le9S2Vis_da97WUK6IeQJB6wLerWavWV1l2xy8JEvQrJiPmWg/exec';

self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));

async function textFor() {
  const fallback = { title: 'PRO Order', body: 'Ada order yang menunggu tindakan Anda.', tab: '' };
  try {
    const sub = await self.registration.pushManager.getSubscription();
    if (!sub) return fallback;
    const ctl = new AbortController(); setTimeout(() => ctl.abort(), 8000);
    const r = await fetch(API_URL, { method: 'POST', body: JSON.stringify({ action: 'getPushMsg', args: [sub.endpoint] }), signal: ctl.signal });
    const j = await r.json();
    return (j && j.ok && j.data) || fallback;
  } catch (e) { return fallback; }
}

self.addEventListener('push', e => {
  e.waitUntil(textFor().then(t => self.registration.showNotification(t.title, {
    body: t.body, icon: 'order-icon-192.png', badge: 'order-icon-192.png',
    tag: 'order-' + (t.tab || 'x'), renotify: true,
    vibrate: [200, 100, 200], data: { url: self.registration.scope + (t.tab ? '?tab=' + t.tab : '') },
  })));
});

self.addEventListener('notificationclick', e => {
  e.notification.close();
  const url = (e.notification.data && e.notification.data.url) || self.registration.scope;
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(list => {
    for (const w of list) {
      if (w.url.indexOf(self.registration.scope) === 0 && 'focus' in w) { w.postMessage({ openTab: new URL(url).searchParams.get('tab') }); return w.focus(); }
    }
    return self.clients.openWindow(url);
  }));
});
