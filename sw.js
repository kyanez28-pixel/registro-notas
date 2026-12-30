// Service Worker para PWA — Registro de Notas
const CACHE_NAME = 'registro-notas-v149';
const ASSETS = [
  './',
  './index.html',
  './manifest.json',
  './icon.svg',
  './icon-192.png',
  './icon-512.png',
  './CRONOGRAMA DE MINUTOS CÍVICOS.pdf',
  './cronograma_minutos_civicos.json',
  './pca_lengua_7mo.json',
  './proyecto_interdisciplinar_7mo_egb.json',
  './proyecto_5to_egb.json',
  './PROYECTO_INTERDISCIPLINAR_7MO_EGB.docx',
  './PLANIFICACION_MICROCURRICULAR_7MO_LENGUA_1ER_TRIMESTRE final.docx',
  './planificacion LENGUA_2do_TRIMESTRE final.docx',
  './Instructivo-de-Evaluacion-Estudiantil-2025.pdf',
  './PROYECTO-5TO EGB.pdf',
  './official_attendance_7c.json',
  './Reporte_Asistencia_7mo_C_1er_Trimestre.xls',
  './MEMORANDO N°1 C.E..pdf'
];

self.addEventListener('install', (e) => {
  e.waitUntil(
    caches.open(CACHE_NAME).then((cache) => {
      return cache.addAll(ASSETS).catch(() => { });
    })
  );
  self.skipWaiting();
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys().then((keys) => {
      return Promise.all(
        keys.map((k) => {
          if (k !== CACHE_NAME) return caches.delete(k);
        })
      );
    })
  );
  self.clients.claim();
});

// Escuchar mensaje SKIP_WAITING del cliente
self.addEventListener('message', (e) => {
  if (e.data && e.data.type === 'SKIP_WAITING') {
    self.skipWaiting();
  }
});

self.addEventListener('fetch', (e) => {
  // Network first, falling back to cache
  if (e.request.method !== 'GET') return;
  e.respondWith(
    fetch(e.request)
      .then((res) => {
        if (res && res.status === 200 && res.type === 'basic') {
          const clone = res.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(e.request, clone));
        }
        return res;
      })
      .catch(() => caches.match(e.request))
  );
});
