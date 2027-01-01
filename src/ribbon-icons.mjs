import {tabSymbols} from './tab-symbols.mjs';
// Hand-drawn ribbon symbols. The outlines follow the current Office theme.
const paper = '<path fill="#fff" stroke="#637381" d="M4 3h12l4 4v14H4z M15 3v5h5"/>';
const grid = '<path fill="#fff" stroke="#74808a" d="M2 4h20v16H2z M2 9h20 M2 14h20 M9 9v11 M15 9v11"/>';
const blue = '#2879b8', green = '#238350', red = '#ca493f';
const band = color => grid + '<path fill="'+color+'" stroke="none" d="M2 4h20v5H2z"/>';
const plus = '<path stroke="'+green+'" stroke-width="2.2" d="M6 1v10M1 6h10"/>';
const symbols = {
 ...tabSymbols,
 idea:'<path d="M8 16c0-4-3-4-3-8a7 7 0 0 1 14 0c0 4-3 4-3 8zM9 19h6m-5 3h4M12 16V9l-2-2m2 2 2-2"/>',
 more:'<path d="M6 6h12"/><path d="M6 10h12l-6 7z" fill="currentColor" stroke="none"/>',
 paste:'<rect x="3" y="4" width="14" height="16" rx="1" fill="#ffd585" stroke="#b07928"/><rect x="7" y="2" width="6" height="4" rx="1" fill="#fff" stroke="#967231"/><path fill="#fff" stroke="#596b77" d="M10 10h11v12H10z M13 14h5m-5 3h5"/>',
 copy:'<path stroke="#717b82" fill="white" d="M3 2h10v15H3z"/><path fill="#e1f0ff" stroke="#2879b8" d="M9 7h8l4 4v11H9z M16 7v5h5 M12 15h6m-6 3h6"/>',
 cut:'<path stroke="#83909c" stroke-width="2" d="M5 2l11 14M19 2 8 16"/><g stroke="#267bc2" stroke-width="2"><circle cx="6" cy="18" r="3.4"/><circle cx="18" cy="18" r="3.4"/></g>',
 paint:'<path stroke="#97632e" fill="#ffc369" d="M4 2h16v7H4z M4 9v4h6v7a2 2 0 0 0 4 0v-7h6V9z"/><path stroke="#66747f" fill="#dee7f2" d="M4 8h16v4H4z"/>',
 fill:'<path d="M2 13l9-9 9 9-9 8zM6 2l7 8"/><path fill="#ffd747" stroke="none" d="M4 13h14l-7 6z"/><path fill="#3893d5" stroke="none" d="M21 13q-5 8 0 8t0-8"/>',
 wrap:'<path d="M2 5h10M2 10h14M2 17h6"/><path stroke="#247aba" stroke-width="2" d="M16 10a4 4 0 1 1 0 8h-5l3-3m-3 3 3 3"/>',
 merge:'<path d="M2 3h20v18H2zM2 8h20M2 16h20"/><path stroke="#2171b6" d="M3 12h7l-2-2m2 2-2 2m13-2h-7l2-2m-2 2 2 2"/>',
 top:'<path d="M3 4h18M3 9h18"/><path stroke="#297eb1" d="M12 21V13l-3 3m3-3 3 3"/>',
 middle:'<path d="M3 10h18M3 14h18"/><path stroke="#297eb1" d="M12 1v6l-3-3m3 3 3-3m-3 19v-6l-3 3m3-3 3 3"/>',
 bottom:'<path d="M3 15h18M3 20h18"/><path stroke="#297eb1" d="M12 3v8l-3-3m3 3 3-3"/>',
 conditional:grid+'<path stroke="none" fill="#ee8170" d="M3 5h8v3H3zM3 10h5v3H3z"/><path stroke="none" fill="#5bac6a" d="M3 15h11v4H3zM15 5h6v3h-6z"/><path stroke="none" fill="#f9c650" d="M10 10h11v3H10z"/>',
 table:band(blue)+'<path stroke="#529ed2" d="M3 11h18M3 17h18" opacity=".5" stroke-width="3"/>',
 styles:band(green)+'<path fill="#ffce72" stroke="#946735" d="m9 21 2-5L21 6l3 3-10 10z"/>',
 insert:'<g transform="translate(4 4) scale(.85)">'+grid+'</g>'+plus,
 delete:'<g transform="translate(4 4) scale(.85)">'+grid+'</g><path stroke="#cb422e" stroke-width="2.5" d="M2 2l8 8M2 10l8-8"/>',
 format:grid+'<path stroke="#267abc" stroke-width="2" d="M5 2h14m-3-2 3 2-3 2M8 0 5 2l3 2M9 9v10"/>',
 sort:'<path stroke="'+blue+'" d="M1 10l3-8 3 8M2 7h4"/><path stroke="'+red+'" d="M1 14h6l-6 8h6"/><path fill="#dcebf7" stroke="#5a7287" d="M10 4h13l-5 7v8l-3 2V11z"/>',
 search:'<circle cx="10" cy="10" r="7.6" stroke="#3785ba" fill="#daefff" stroke-width="1.7"/><path stroke="#526778" stroke-width="3" d="m16 16 6 6"/>',
 erase:'<path fill="#f3abbd" stroke="#975573" d="m3 15 11-12 8 7-11 12H9z"/><path d="M3 15l5-5 8 7-5 5H9z" fill="#fefefe" stroke="#737777"/>',
 down:'<path d="M3 3h18v18H3z M3 8h18"/><path d="M12 10v8l-4-4m4 4 4-4" stroke="#297bb7" stroke-width="2"/>',
 chart:'<path d="M2 3v18h20"/><path stroke="#4788c7" stroke-width="4" d="M6 18V9"/><path stroke="#eb8d42" stroke-width="4" d="M12 18V4"/><path stroke="#59a268" stroke-width="4" d="M18 18v-7"/>',
 line:'<path d="M2 3v18h20"/><path stroke="#358ac5" stroke-width="2" d="M5 15l5-8 5 5 6-9"/><path stroke="#e78b3e" stroke-width="2" d="M5 9l5 7 5-2 6 3"/>',
 pivot:band(green)+'<path d="M8 11h10v10m-4-4 4 4 4-4" stroke="#2677bd" stroke-width="2.5"/>',
 file:paper, note:'<path d="M2 3h20v13H10l-5 5v-5H2z" fill="#ffe4a2" stroke="#996324"/><path stroke="#9b7241" d="M6 7h12M6 11h8"/>',
 print:'<path d="M6 8V2h12v6M6 18H2V8h20v10h-4" fill="#c4d3df" stroke="#546574"/><path fill="white" stroke="#546574" d="M6 14h12v8H6zM9 17h6"/>',
 validation:'<path d="M2 6l4 4 6-7" stroke="#18834c" stroke-width="2.3"/><path d="M12 13l8 8m0-8-8 8" stroke="#ca493f" stroke-width="2.3"/>',
 freeze:band(blue)+'<path stroke="#2775af" stroke-width="2" d="M9 4v16M2 9h20"/>',
 minus:'<path d="M4 12h16"/>', up:'<path d="m5 15 7-7 7 7"/>',
 back:'<circle cx="12" cy="12" r="10"/><path d="M18 12H6l5-5m-5 5 5 5"/>',
};
export function ribbonIcon(name, fallback) {
  const art=symbols[name];
  return art ? '<svg viewBox="0 0 24 24" aria-hidden="true" class="ribbon-art">'+art+'</svg>' : fallback(name);
}
