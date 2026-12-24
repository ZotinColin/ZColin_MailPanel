const paths = {
  minimize:'M4 12h16',maximize:'M5 5h14v14H5z',restore:'M5 9h10v10H5z M9 9V5h10v10h-4',
  search:'M20 20l-5-5 M17 10a7 7 0 1 1-14 0 7 7 0 1 1 14 0',
  calendar:'M4 5h16v16H4z M8 3v4m8-4v4M4 10h16M8 14h2m3 0h2m-7 3h2',
  clip:'M20 11l-8 8a5.6 5.6 0 0 1-8-8l8-8a4 4 0 0 1 5.6 5.6l-8 8a2 2 0 0 1-2.8-2.8l7-7',
  filter:'M3 6h4m4 0h10M3 17h10m4 0h4M11 6a2 2 0 1 1-4 0 2 2 0 1 1 4 0m6 11a2 2 0 1 1-4 0 2 2 0 1 1 4 0',
  flag:'M5 21V4Q9 2 13 4t7 0v10q-3 2-7 0t-8 0',
  important:'M12 4v10m0 4v1',
  down:'M6 9l6 6 6-6',left:'M15 5l-7 7 7 7', right:'M9 5l7 7-7 7',close:'M6 6l12 12M18 6 6 18',
  batch:'M8 3h12v14h-2M4 7h11v14H4zM7 12h5m-5 4h4',
  sort:'M4 6h10M4 12h7M4 18h4M18 4v16l-3-3m3 3 3-3',
  folder:'M3 6q0-2 2-2h5l2 3h7q2 0 2 2v9q0 2-2 2H5q-2 0-2-2z M3 10h18',
  copy:'M8 8h12v13H8z M5 16H3V3h12v2',
  download:'M12 3v12m-5-5 5 5 5-5M4 15v5h16v-5',
  open:'M14 4h6v6m0-6-10 10M9 5H4v15h15v-6',
  refresh:'M20 9A8 8 0 1 0 20 15M20 4v5h-5',
  file:'M5 3h9l5 5v13H5z M14 3v6h5M9 13h6m-6 4h4',
  image:'M3 4h18v16H3z M3 17l5-5 4 4 3-3 6 6M16 9a1 1 0 1 1-2 0 1 1 0 1 1 2 0'
}
function icon(key) {
  const logo = '<rect x="1" y="4" width="19" height="15" rx="3" fill="#1267bd" stroke="none"/><path d="m2 6 8.5 6L19 6" stroke="white"/><circle cx="16.5" cy="15.5" r="4.5" fill="#cfe7ff" stroke="white"/><path d="m19.7 18.7 3 3" stroke="#1267bd" stroke-width="2.3"/>'
  return '<svg viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="1.65" stroke-linecap="round" stroke-linejoin="round">' +
    (key==='logo' ? logo : '<path d="'+paths[key]+'"/>')+'</svg>'
}
document.querySelectorAll('[data-icon]').forEach(el=>el.innerHTML=icon(el.dataset.icon))
