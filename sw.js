/* 앱 화면만 저장한다. 숙제와 사진은 저장하지 않는다. 화면을 고치면 V 숫자를 올린다. */
const V = 'truemath-hw-21', SHELL = ['./', 'manifest.webmanifest', 'truemath-192.png', 'truemath-180.png'];
self.addEventListener('install', e => e.waitUntil(caches.open(V).then(c => c.addAll(SHELL.map(u => new Request(u, { cache: 'reload' })))).then(() => self.skipWaiting())));
/* 19번은 제출이 안 되는 고장 난 화면이었다. 19번이 남아 있던 폰은 열려 있는 화면까지 바로 새 화면으로 바꾼다. */
self.addEventListener('activate', e => e.waitUntil((async () => {
  const k = await caches.keys(), bad = k.includes('truemath-hw-19');
  await Promise.all(k.filter(x => x.startsWith('truemath-hw-') && x !== V).map(x => caches.delete(x)));
  await self.clients.claim();
  /* 화면 바꾸기는 기다리지 않는다: 이 파일이 켜지기를 새 화면이 기다리므로 서로 멈출 수 있다 */
  if (bad) self.clients.matchAll({ type: 'window' }).then(w => w.forEach(x => x.navigate(x.url).catch(() => {}))).catch(() => {});
})()));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET') return;
  /* 글꼴 목록은 받아둔 것을 먼저 쓰고 뒤에서 새로 받는다 */
  if (u.hostname === 'fonts.googleapis.com') {
    e.respondWith(caches.open('tmhw-font').then(async c => {
      const old = await c.match(e.request), net = fetch(e.request).then(r => { if (r.ok || r.type === 'opaque') c.put(e.request, r.clone()); return r; });
      if (old) { net.catch(() => {}); return old; }
      return net;
    }));
    return;
  }
  if (u.origin !== location.origin) return;
  if (e.request.mode === 'navigate') {
    /* 저장해 둔 화면을 바로 연다. 새 버전은 이 파일의 V 가 바뀔 때 통째로 다시 받는다. */
    e.respondWith(caches.open(V).then(c => c.match('./')).then(r => r || fetch(e.request.url, { cache: 'no-cache' })));
  } else {
    e.respondWith(caches.match(e.request).then(r => r || fetch(e.request)));
  }
});
/* 알림: 신호를 받으면 본인 문구를 서버에서 읽어와 띄운다. 못 읽어도 기본 문구는 반드시 띄운다. */
async function show() {
  let list = [], c, boss = false;
  try {
    c = await caches.open('tmhw-auth');
    const a = await (await c.match('auth')).json(); boss = !!a.boss;
    const seen = await (await c.match('seen'))?.json() || [];
    const r = await fetch('https://script.google.com/macros/s/' + a.api + '/exec', { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action: 'inbox', key: a.key }), signal: AbortSignal.timeout(20000) });
    const j = await r.json();
    if (j.ok) list = j.data.filter(n => !seen.includes(n.id)).slice(-3);
    await c.put('seen', new Response(JSON.stringify([...seen, ...list.map(n => n.id)].slice(-30))));
  } catch (e) {}
  if (!list.length) list = [{ id: 'news', text: boss ? '학생이 보낸 새 메시지가 있습니다. 눌러서 확인해 주세요.' : '선생님이 보낸 새 소식이 있어요. 눌러서 확인해 주세요.' }];
  /* 아이콘 오른쪽 위 숫자: 앱의 종을 눌러 읽기 전까지 받은 알림 개수 */
  try {
    c ||= await caches.open('tmhw-auth');
    const n = Number(await (await c.match('count'))?.text() || 0) + list.length;
    await c.put('count', new Response(String(n)));
    if (self.navigator.setAppBadge) await self.navigator.setAppBadge(n);
  } catch (e) {}
  await Promise.all(list.map(n => self.registration.showNotification('트루매쓰 숙제', { body: n.text, tag: n.id, icon: 'truemath-192.png', badge: 'badge-96.png', lang: 'ko' })));
  (await self.clients.matchAll({ type: 'window' })).forEach(x => x.postMessage('new'));
}
self.addEventListener('push', e => e.waitUntil(show()));
self.addEventListener('notificationclick', e => {
  e.notification.close();
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(w => w.length ? (w[0].postMessage('bell'), w[0].focus()) : self.clients.openWindow('./#bell')));
});
