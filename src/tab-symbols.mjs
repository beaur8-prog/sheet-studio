// All ribbon artwork uses a 24-unit grid, including the compact command stacks.
const blue='#337fc0',green='#258557',orange='#e89440',red='#ce5146',grey='#667583',purple='#885bac';
const stroke=(d,c=grey,w=1.35)=>`<path d="${d}" stroke="${c}" stroke-width="${w}"/>`;
const fill=(d,c)=>`<path d="${d}" fill="${c}" stroke="none"/>`;
const rect=(x,y,w,h,c='#fff',line=grey)=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${c}" stroke="${line}" stroke-width="1.15"/>`;
const dot=(x,y,r,c)=>`<circle cx="${x}" cy="${y}" r="${r}" stroke="none" fill="${c}"/>`;
const letters=(str,x,y,c,n=9)=>`<text x="${x}" y="${y}" stroke="none" fill="${c}" font-family="Segoe UI, sans-serif" font-weight="600" font-size="${n}">${str}</text>`;
const page=rect(4,2,16,20),cells=rect(2,4,20,16)+stroke('M2 9h20M2 14h20M9 4v16M15 4v16','#9eabb4',1);
const minigrid='<g transform="translate(1,2) scale(.78)">'+cells+'</g>';
const axis=stroke('M2 3v18h20'),tick=stroke('M10 17l4 4 8-10',green,2.6);
const arrow=stroke('M2 12h19m-5-5 5 5-5 5',blue,2);
const lens='<circle cx="10" cy="10" r="7.5" fill="#e6f6ff" stroke="#3675a4"/>'+stroke('m16 16 6 6',grey,3);
const chart=axis+fill('M5 18V9h4v9zM17 18V6h4v12z',blue)+fill('M11 18V3h4v15z',orange);
const note=fill('M2 3h20v13H11l-6 5v-5H2z','#fff0b9')+stroke('M2 3h20v13H11l-6 5v-5H2z','#a67727');
const sheet=page+stroke('M7 7h10M7 10h10M7 13h10M7 16h10','#97a6b1');
const fx=(text,color)=>rect(4,2,16,20,'white',grey)+fill('M4 2h16v6H4z',color)+letters(text,5,18,color,text.length>2?6.8:10);
const sort=(a,b)=>letters(a,2,10,blue,11)+letters(b,2,22,red,11)+stroke('M17 3v17m-4-4 4 4 4-4',grey,1.8);
export const tabSymbols={
  picture:rect(2,4,20,16,'#e4f3ff')+dot(16,9,2.4,orange)+fill('M3 19l6-10 6 10z',green)+fill('M10 19l6-6 5 6z',blue),
  breaks:page+stroke('M7 5h10M7 8h10M7 16h10M7 19h10','#a2b4c3',1)+stroke('M1 12h3m3 0h3m3 0h3m3 0h4',blue,2),
  column:chart, horizontal:axis+fill('M5 4h16v4H5zM5 15h12v4H5z',blue)+fill('M5 9h8v4H5z',orange),
  area:axis+fill('M4 19V9l6-5 6 9 6-5v11z',blue)+fill('M4 19v-5l6-3 6 4 6-2v6z',orange),
  pie:dot(12,12,10,blue)+fill('M12 12V2a10 10 0 0 1 10 10z',orange)+fill('M12 12h10a10 10 0 0 1-6 9z',green)+stroke('M12 2v10h10M12 12l4 9','white',1),
  ring:dot(12,12,10,blue)+fill('M12 12V2a10 10 0 0 1 10 10z',orange)+dot(12,12,5,'white'),
  scatter:axis+dot(6,14,2,blue)+dot(10,10,2,blue)+dot(14,12,2,orange)+dot(18,5,2,blue)+dot(20,9,2,orange),
  bubble:axis+dot(7,14,3.4,blue)+dot(13,7,4.4,orange)+dot(19,13,3,green),
  radar:stroke('M12 1 22 9 18 21H6L2 9zM12 1v11L2 9m20 0-10 3-6 9m6-9 6 9','#a4b0ba',1)+stroke('M12 4l6 6-4 5-6 3-4-8z',blue,2),
  combo:chart+stroke('M4 10l6 4 5-4 7-8',green,2),
  allCharts:chart+dot(17,15,7,'#fff')+dot(17,15,6,green)+fill('M17 15V8a7 7 0 0 1 7 7z',orange),
  symbol:letters('Ω',2,20,blue,22), link:stroke('M10 8l4-4a5 5 0 0 1 7 7l-4 4m-3 1-4 4a5 5 0 0 1-7-7l4-4M8 16l8-8',blue,2.3),
  newSheet:minigrid+stroke('M17 11v11M11.5 16.5h11',green,2.5),
  margins:page+stroke('M7 2v20m10-20v20M4 6h16M4 18h16',blue,1.3),
  orientation:sheet+rect(2,10,20,12,'#f8fcff',blue)+stroke('M5 13h14M5 16h14M5 19h9',blue,1),
  size:rect(6,6,15,16)+stroke('M6 2h15m-13-2-2 2 2 2m11-4 2 2-2 2M2 6v16m-2-2 2 2 2-2M0 8l2-2 2 2',blue,1.2),
  printArea:cells+rect(3,5,12,10,'#dcedff',blue)+stroke('M3 10h12M9 5v10',blue,1),
  titles:cells+fill('M2 4h20v5H2zM2 9h7v11H2z',blue)+stroke('M2 9h7V4','#fff',1),
  header:sheet+fill('M5 3h14v3H5zM5 18h14v3H5z',blue),
  selectPane:rect(2,3,20,18)+rect(13,3,9,18,'#e2f2fc',blue)+stroke('M15 7h5M15 11h5M15 15h5',blue)+fill('M4 7l8 7-4 1-2 4z',grey),
  functionFx:letters('ƒ',1,19,blue,22)+letters('x',11,19,grey,15),
  finance:fx('₩',green), logic:fx('IF',purple), strings:fx('Aa',blue), dateFx:fx('31',red), lookup:fx('A1',blue), math:fx('π',orange), other:fx('ƒx',green), recent:fx('ƒx',grey)+dot(18,17,6,blue)+stroke('M18 13v4l3 1','white'),
  names:cells+rect(1,8,22,9,'#dcf3de',green)+letters('ABC',4,15,green,7),
  defineName:minigrid+letters('A',12,22,green,14),useName:letters('ƒx',1,18,blue,15)+stroke('M14 11h8m-3-3 3 3-3 3',green,2),
  precedents:cells+stroke('M5 6v6h13m-3-3 3 3-3 3',blue,2)+dot(5,6,2,blue),
  calculate:rect(4,2,16,20)+rect(6,4,12,5,'#cbe7fb',blue)+stroke('M7 12h10M7 15h10M7 18h10M10 11v8m4-8v8',grey,1.4),
  inspect:lens+letters('ƒx',5,13,blue,9), formulas:cells+rect(3,9,18,7,'white',blue)+letters('=A1',5,15,blue,7),
  importData:sheet+stroke('M2 16h13m-4-4 4 4-4 4',green,2.6),csv:page+rect(1,9,22,10,'#fff',green)+letters('CSV',3,17,green,8),
  refresh:stroke('M20 9a9 9 0 0 0-16-2L2 10m0-6v6h6M4 15a9 9 0 0 0 16 2l2-3m0 6v-6h-6',green,2.1),
  asc:sort('A','Z'),desc:sort('Z','A'),sorted:rect(2,3,20,18)+letters('A',4,11,blue)+letters('Z',14,19,red)+stroke('M16 5v7l-2-2m2 2 2-2M7 19v-7l-2 2m2-2 2 2'),
  clearFilter:stroke('M2 3h20L14 12v6l-5 3v-9z')+stroke('M14 13l8 8m0-8-8 8',red,2.2),
  split:cells+fill('M9 4h6v16H9z','#d5ecff')+stroke('M9 2v20M15 2v20',blue,1.7),
  duplicates:cells+fill('M3 5h5v14H3zM16 5h5v14h-5z','#8cc0e5')+stroke('M13 13l9 9m0-9-9 9',red,2.6),
  outline:stroke('M4 4h5v16H4M13 6h9M13 12h9M13 18h9')+rect(1,9,6,6,'white',blue)+stroke('M2 12h4m-2-2v4',blue),
  addNote:note+stroke('M12 6v7M8.5 9.5h7',green,2),
  removeNote:note+stroke('M9 6l7 7m0-7-7 7',red,2),
  next:arrow,previous:'<g transform="rotate(180 12 12)">'+arrow+'</g>',
  notes:note+stroke('M6 7h12M6 11h12'), lock:minigrid+rect(11,12,11,10,'#f9cf75','#9a6a29')+stroke('M13 12V9a3.5 3.5 0 0 1 7 0v3','#9a6a29',2),
  zoom100:lens+letters('100',4,12,blue,7), fit:minigrid+dot(16,14,5,'#d0edff')+stroke('M20 14a4 4 0 1 1-8 0 4 4 0 1 1 8 0m-1 3 4 5',blue,1.8),
  macro:rect(2,3,19,17)+fill('M2 3h19v5H2z',purple)+stroke('M5 11h8M5 14h5')+fill('M13 10v13l10-6z',green),
  workbook:page+rect(1,7,14,13,'#217346',green)+letters('S',5,17,'white',10),
  keyboard:rect(1,5,22,14)+stroke('M4 9h16M4 12h16M8 16h8',blue,1.8),
  training:fill('M2 8l10-5 10 5-10 5z',blue)+stroke('M5 12v5q7 5 14 0v-5m3-3v8',blue,2),
  help:dot(12,12,10,blue)+letters('?',8,18,'white',16),
  checkFile:sheet+tick, undoFilter:stroke('M3 4h18l-7 8v6l-4 2v-8z')+stroke('M14 11a5 5 0 1 1 1 9m-1-5v-5h5',blue,2)
};
