/* Compartir archivos en Android: el POST lo procesa este SW, nunca GitHub ni otro servidor. */
(() => {
  const scope = new URL(self.registration.scope);
  const action = new URL('share-target', scope).pathname;
  const MAX_FILE = 20 * 1024 * 1024;
  const MAX_TOTAL = 50 * 1024 * 1024;
  const TTL = 60 * 60 * 1000;
  const extensions = /\.(xlsx|xls|xlsm|xlsb|ods|fods|csv|tsv|txt)$/i;

  function database() {
    return new Promise((resolve, reject) => {
      const request = indexedDB.open('zcalc-share-inbox', 1);
      request.onupgradeneeded = () => request.result.createObjectStore('shares', {keyPath: 'id'});
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
  }

  async function store(files) {
    const db = await database();
    try {
      const id = crypto.randomUUID();
      const now = Date.now();
      await new Promise((resolve, reject) => {
        const tx = db.transaction('shares', 'readwrite');
        const table = tx.objectStore('shares');
        const scan = table.openCursor();
        const remaining = [];
        scan.onsuccess = () => {
          const cursor = scan.result;
          if (cursor) {
            if (cursor.value.createdAt < now - TTL) cursor.delete();
            else remaining.push({id: cursor.key, createdAt: cursor.value.createdAt});
            cursor.continue();
          } else {
            // Limitar también el total pendiente: como máximo tres envíos.
            remaining.sort((a, b) => b.createdAt - a.createdAt);
            remaining.slice(2).forEach(item => table.delete(item.id));
            table.put({id, createdAt: now, files});
          }
        };
        tx.oncomplete = () => resolve();
        tx.onabort = () => reject(tx.error);
        tx.onerror = () => reject(tx.error);
      });
      return id;
    } finally { db.close(); }
  }

  function redirect(key, value) {
    const url = new URL(scope);
    url.searchParams.set(key, value);
    return Response.redirect(url.href, 303);
  }

  self.addEventListener('fetch', event => {
    const request = event.request;
    const url = new URL(request.url);
    if (request.method !== 'POST' || url.origin !== scope.origin || url.pathname !== action) return;
    event.respondWith((async () => {
      try {
        const origin = request.headers.get('Origin');
        if (origin && origin !== 'null' && origin !== scope.origin) return redirect('share-error', 'origin');
        const length = Number(request.headers.get('Content-Length') || 0);
        if (length > MAX_TOTAL + 1024 * 1024) return redirect('share-error', 'size');
        const form = await request.formData();
        const files = form.getAll('spreadsheets').filter(value => value instanceof File);
        if (!files.length) return redirect('share-error', 'empty');
        if (files.length > 10 || files.some(file => file.size > MAX_FILE) ||
            files.reduce((n, file) => n + file.size, 0) > MAX_TOTAL) return redirect('share-error', 'size');
        if (files.some(file => !extensions.test(file.name))) return redirect('share-error', 'type');
        const id = await store(files);
        return redirect('share', id);
      } catch {
        return redirect('share-error', 'storage');
      }
    })());
  });
})();
