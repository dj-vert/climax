// 회사 양식(template.json)의 입력 칸만 채워 .xlsx 를 만든다. 수식·시트보호·인쇄설정은 그대로 둔다.
(function (root) {
  const EMU = 9525, COLS = [30, 100, 100, 30, 100, 100, 30, 100, 100, 30, 100, 100].map(p => p * EMU);
  const ROW = 285750, PHOTO_ROW = 5, PHOTO_ROWS = 12;
  const RATE = { 1: 20000, 2: 30000, 3: 40000, 4: 40000, guest: 10000 };
  const esc = s => String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const serial = d => { const [y, m, day] = d.split('-').map(Number); return Math.round(Date.UTC(y, m - 1, day) / 864e5) + 25569; };
  const uniq = a => [...new Set(a)];

  // 자주 가는 암장 좌표. 여기 없는 곳은 화면에서 장소를 한 번 적으면 그 브라우저가 기억한다.
  const GYMS = [
    { name: '서울숲클라이밍 구로점', lat: 37.484927, lng: 126.896538 },
    { name: '서울숲클라이밍 잠실점', lat: 37.51103, lng: 127.084156 },
    { name: '서울숲클라이밍 종로점', lat: 37.569705, lng: 126.990024 },
    { name: '서울숲클라이밍 영등포점', lat: 37.517735, lng: 126.900243 }
  ];
  const meters = (a, b) => { const r = Math.PI / 180, x = (b.lng - a.lng) * r * Math.cos((a.lat + b.lat) / 2 * r), y = (b.lat - a.lat) * r; return Math.hypot(x, y) * 6371000; };
  function nearest(gps, extra = [], limit = 400) {
    let best = null;
    for (const g of [...extra, ...GYMS]) { const d = meters(gps, g); if (d <= limit && (!best || d < best.d)) best = { name: g.name, d }; }
    return best;
  }

  // 사진 바이트에서 크기·회전·촬영일을 읽는다 (사진 자체는 바꾸지 않는다)
  function readPhoto(b) {
    const v = new DataView(b.buffer, b.byteOffset, b.byteLength), str = (o, n) => String.fromCharCode(...b.subarray(o, o + n));
    if (b.length > 24 && v.getUint32(0) === 0x89504e47) return { ext: 'png', w: v.getUint32(16), h: v.getUint32(20), orient: 1, taken: '', time: '', gps: null };
    if (b.length > 12 && str(4, 4) === 'ftyp') return { ext: 'heic' };
    if (b.length < 4 || v.getUint16(0) !== 0xffd8) return null;
    const r = { ext: 'jpeg', w: 0, h: 0, orient: 1, taken: '', time: '', gps: null };
    let p = 2;
    while (p + 4 < b.length) {
      if (b[p] !== 0xff) { p++; continue; }
      const m = b[p + 1];
      if (m === 0xff) { p++; continue; }
      if (m === 0xda || m === 0xd9) break;
      const len = v.getUint16(p + 2);
      if (m === 0xe1 && str(p + 4, 4) === 'Exif') { try { exif(p + 10); } catch (e) { /* 손상된 촬영정보는 무시 */ } }
      if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) { r.h = v.getUint16(p + 5); r.w = v.getUint16(p + 7); break; }
      p += 2 + len;
    }
    function exif(t) {
      const le = v.getUint16(t) === 0x4949, u16 = o => v.getUint16(o, le), u32 = o => v.getUint32(o, le);
      const ifd = (o, f) => { for (let i = 0, n = u16(o); i < n; i++) { const e = o + 2 + i * 12; f(u16(e), e); } };
      ifd(t + u32(t + 4), (tag, e) => {
        if (tag === 0x112) r.orient = u16(e + 8);
        if (tag === 0x8769) ifd(t + u32(e + 8), (g, x) => {
          if (g === 0x9003) { const s = str(t + u32(x + 8), 10); if (/^\d{4}:\d\d:\d\d$/.test(s) && s[0] !== '0') { r.taken = s.replace(/:/g, '-'); r.time = str(t + u32(x + 8) + 11, 5); } }
        });
        if (tag === 0x8825) {
          const q = {}, deg = x => [0, 1, 2].reduce((a, i) => { const o = t + u32(x + 8) + i * 8, n = u32(o + 4); return a + (n ? u32(o) / n : 0) / 60 ** i; }, 0);
          ifd(t + u32(e + 8), (g, x) => { if (g === 1 || g === 3) q[g] = str(x + 8, 1); if (g === 2 || g === 4) q[g] = deg(x); });
          if (q[2] && q[4]) r.gps = { lat: q[1] === 'S' ? -q[2] : q[2], lng: q[3] === 'W' ? -q[4] : q[4] };
        }
      });
    }
    return r.w && r.h ? r : null;
  }

  // 한 주가 한 시트다. 같은 주(월~일)의 활동은 한 시트에 함께 적는다.
  const week = d => Math.floor((serial(d) - 2) / 7);
  function assign(acts) {
    const list = [...acts].sort((a, b) => (a.date || '9999') < (b.date || '9999') ? -1 : (a.date || '9999') > (b.date || '9999') ? 1 : 0);
    const sheets = [[], [], [], []], over = [];
    list.filter(a => a.sheet).forEach(a => sheets[a.sheet - 1].push(a));
    const groups = [];
    for (const a of list.filter(a => !a.sheet)) {
      const last = groups[groups.length - 1];
      if (last && a.date && last[0].date && week(last[0].date) === week(a.date)) last.push(a); else groups.push([a]);
    }
    const free = [0, 1, 2, 3].filter(i => !sheets[i].length);
    groups.forEach((g, i) => i < free.length ? sheets[free[i]].push(...g) : over.push(...g));
    return { sheets, over };
  }

  // '서울숲클라이밍 구로점 / 잠실점'처럼 같은 암장 이름은 한 번만 쓴다 (장소 칸이 좁다)
  const joinPlaces = ps => { const head = (ps[0] || '').split(' ')[0]; return ps.map((x, i) => i && x.startsWith(head + ' ') && x.length > head.length + 1 ? x.slice(head.length + 1) : x).join(' / '); };
  // 시트에는 사진 2장까지. 활동이 둘이면 활동마다 한 장씩 고른다.
  function pickPhotos(acts, max = 2) {
    const out = acts.map(() => []); let n = 0;
    for (let k = 0; n < max && acts.some(a => (a.photos || [])[k]); k++) acts.forEach((a, i) => { if (n < max && (a.photos || [])[k]) { out[i].push(a.photos[k]); n++; } });
    return out.flat();
  }
  const autoText = place => place ? `${place}에서 동호회 활동 및 세션 진행` : '';
  function merge(acts) {
    const names = acts.flatMap(a => a.members), places = uniq(acts.map(a => a.place).filter(Boolean));
    return {
      dates: uniq(acts.map(a => a.date).filter(Boolean)), place: joinPlaces(places),
      content: uniq(acts.map(a => a.content || autoText(a.place)).filter(Boolean)).map((t, i, l) => l.length > 1 && acts.length === l.length && acts[i].date ? `[${+acts[i].date.slice(5, 7)}/${+acts[i].date.slice(8)}] ${t}` : t).join(' / '),
      members: names, guests: acts.flatMap(a => a.guests).filter(g => g.name), photos: pickPhotos(acts)
    };
  }
  function tally(sheets) {
    const count = new Map(), guests = new Map();
    sheets.forEach(s => { s.members.forEach(n => count.set(n, (count.get(n) || 0) + 1)); s.guests.forEach(g => guests.has(g.name) || guests.set(g.name, g.dept)); });
    const rows = [1, 2, 3, 4].map(k => { const n = [...count.values()].filter(c => c === k).length; return { k, n, won: n * RATE[k] }; });
    const g = { n: guests.size, won: guests.size * RATE.guest };
    return { count, guests, rows, g, people: rows.reduce((a, r) => a + r.n, 0) + g.n, won: rows.reduce((a, r) => a + r.won, 0) + g.won };
  }

  // 사진 칸(A6:L17) 안에 비율을 지켜 가장 크게 놓는다
  function layout(photos) {
    const W = COLS.reduce((a, b) => a + b) - 80000, H = ROW * PHOTO_ROWS - 80000, gap = 50000;
    const ps = photos.map(p => { const turn = p.orient === 6 || p.orient === 8; return { p, turn, ar: turn ? p.h / p.w : p.w / p.h }; });
    let best = null;
    for (let r = 1; r <= Math.min(4, ps.length); r++) {
      const per = Math.ceil(ps.length / r), rows = [];
      for (let i = 0; i < ps.length; i += per) rows.push(ps.slice(i, i + per));
      const hmax = (H - gap * (rows.length - 1)) / rows.length;
      const hs = rows.map(q => Math.min(hmax, (W - gap * (q.length - 1)) / q.reduce((a, x) => a + x.ar, 0)));
      const area = rows.reduce((a, q, i) => a + q.reduce((c, x) => c + x.ar * hs[i] * hs[i], 0), 0);
      if (!best || area > best.area) best = { area, rows, hs };
    }
    if (!best) return [];
    let y = 40000 + (H - best.hs.reduce((a, b) => a + b, 0) - gap * (best.rows.length - 1)) / 2;
    const out = [];
    best.rows.forEach((q, i) => {
      const h = best.hs[i], w = q.reduce((a, x) => a + x.ar * h, 0) + gap * (q.length - 1);
      let x = 40000 + (W - w) / 2;
      q.forEach(o => { out.push({ p: o.p, turn: o.turn, x: Math.round(x), y: Math.round(y), w: Math.round(o.ar * h), h: Math.round(h) }); x += o.ar * h + gap; });
      y += h + gap;
    });
    return out;
  }
  const colAt = x => { let c = 0; while (c < 11 && x >= COLS[c]) x -= COLS[c++]; return [c, Math.round(x)]; };
  const mark = (t, x, y) => { const [c, cx] = colAt(x), r = Math.floor(y / ROW); return `<xdr:${t}><xdr:col>${c}</xdr:col><xdr:colOff>${cx}</xdr:colOff><xdr:row>${PHOTO_ROW + r}</xdr:row><xdr:rowOff>${Math.round(y - r * ROW)}</xdr:rowOff></xdr:${t}>`; };
  const ROT = { 3: 10800000, 6: 5400000, 8: 16200000 };
  function drawing(boxes) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` + boxes.map((b, i) => {
      const w = b.turn ? b.h : b.w, h = b.turn ? b.w : b.h, x = b.x + (b.w - w) / 2, y = 1461000 + b.y + (b.h - h) / 2, rot = ROT[b.p.orient];
      return `<xdr:twoCellAnchor editAs="oneCell">${mark('from', b.x, b.y)}${mark('to', b.x + b.w, b.y + b.h)}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${i + 2}" name="활동 사진 ${i + 1}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId${i + 1}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm${rot ? ` rot="${rot}"` : ''}><a:off x="${Math.max(0, Math.round(x))}" y="${Math.max(0, Math.round(y))}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`;
    }).join('') + '</xdr:wsDr>';
  }

  // 입력 칸은 값으로, 수식 칸은 계산해 둔 결과(미리보기용)만 갱신
  function fill(xml, set, calc) {
    const left = new Set(Object.keys(set));
    const out = xml.replace(/<c r="([A-Z]+\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, (all, ref, attr, inner) => {
      if (ref in calc) return `<c r="${ref}"${attr}>${inner.replace(/<v\/>|<v>[\s\S]*?<\/v>/, `<v>${esc(calc[ref])}</v>`)}</c>`;
      if (!left.delete(ref)) return all;
      const v = set[ref], s = (attr.match(/ s="\d+"/) || [''])[0];
      if (v === '' || v == null) return `<c r="${ref}"${s}/>`;
      return typeof v === 'number' ? `<c r="${ref}"${s}><v>${v}</v></c>` : `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
    });
    if (left.size) throw new Error('양식에 없는 칸: ' + [...left].join(', '));
    return out;
  }
  const SPOT = (i, per, top) => ['B', 'E', 'H'][Math.floor(i / per)] + (top + i % per);
  const NEXT = { B: 'C', E: 'F', H: 'I' };
  const sign = n => n ? [...n.replace(/\s/g, '')].join(' ') + ' (인)' : '(인)';

  async function build(d, tpl, JSZip) {
    const { sheets, over } = assign(d.acts);
    if (over.length) throw new Error('4개 시트에 다 들어가지 않는 활동이 있어요.');
    const S = sheets.map(merge), T = tally(S), files = { ...tpl }, zip = new JSZip();
    if (S.some(s => s.members.length > 60 || s.guests.length > 20)) throw new Error('한 시트에는 회원 60명, 비회원 20명까지 들어가요.');
    if (T.count.size > 75 || T.guests.size > 25) throw new Error('메인 시트에는 회원 75명, 비회원 25명까지 들어가요.');
    const media = [], before = new Map();
    S.forEach((s, i) => {
      const set = { D2: d.club, D3: s.place, J2: s.dates.length > 1 ? s.dates.map(x => `${+x.slice(5, 7)}/${+x.slice(8)}`).join(', ') : s.dates[0] ? serial(s.dates[0]) : '', A20: s.content }, calc = {};
      const here = {};
      s.members.forEach((n, j) => { const ref = SPOT(j, 20, 25), k = (before.get(n) || 0) + 1; set[ref] = n; calc[NEXT[ref[0]] + ref.slice(1)] = k + '회'; here[k] = (here[k] || 0) + 1; });
      s.guests.forEach((g, j) => { set['K' + (25 + j)] = g.name; set['L' + (25 + j)] = g.dept; });
      const all = s.members.length + s.guests.length + ' 명';
      Object.assign(calc, { J3: all, L46: all, L45: s.guests.length + ' 명', F45: (here[1] || 0) + ' 명', F46: (here[2] || 0) + ' 명', I45: (here[3] || 0) + ' 명', I46: (here[4] || 0) + ' 명' });
      s.members.forEach(n => before.set(n, (before.get(n) || 0) + 1));
      const path = `xl/worksheets/sheet${i + 2}.xml`, rels = `xl/worksheets/_rels/sheet${i + 2}.xml.rels`;
      let xml = fill(files[path], set, calc);
      if (s.photos.length) {
        xml = xml.replace('</worksheet>', '<drawing r:id="rId2"/></worksheet>');
        files[rels] = files[rels].replace('</Relationships>', `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${i + 1}.xml"/></Relationships>`);
        files[`xl/drawings/drawing${i + 1}.xml`] = drawing(layout(s.photos));
        files[`xl/drawings/_rels/drawing${i + 1}.xml.rels`] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + layout(s.photos).map((b, j) => {
          media.push(b.p); return `<Relationship Id="rId${j + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image${media.length}.${b.p.ext}"/>`;
        }).join('') + '</Relationships>';
        files['[Content_Types].xml'] = files['[Content_Types].xml'].replace('</Types>', `<Override PartName="/xl/drawings/drawing${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>`);
      }
      files[path] = xml;
    });
    files['[Content_Types].xml'] = files['[Content_Types].xml'].replace(/<Default Extension="xml"/, '<Default Extension="png" ContentType="image/png"/>$&');

    const [y, m, day] = d.written.split('-').map(Number);
    const set = { D2: d.sport, D3: d.club, J2: serial(d.month + '-01'), K43: ` ${y}년  ${m}월  ${day}일`, K44: sign(d.writer), K45: sign(d.president) }, calc = { J3: T.count.size + ' 명' };
    [...T.count].forEach(([n, c], i) => { const ref = SPOT(i, 25, 8); set[ref] = n; calc[NEXT[ref[0]] + ref.slice(1)] = c < 6 ? c + '회' : ''; });
    [...T.guests].forEach(([n, dept], i) => { set['K' + (8 + i)] = n; calc['L' + (8 + i)] = dept; });
    T.rows.forEach((r, i) => { calc['K' + (36 + i)] = r.n; calc['L' + (36 + i)] = r.won; });
    Object.assign(calc, { K40: T.g.n, L40: T.g.won, K41: T.people, L41: T.won });
    files['xl/worksheets/sheet1.xml'] = fill(files['xl/worksheets/sheet1.xml'], set, calc);
    const now = new Date().toISOString().slice(0, 19) + 'Z';
    files['docProps/core.xml'] = files['docProps/core.xml'].replace(/(<dcterms:modified[^>]*>)[^<]*/, '$1' + now);

    for (const [name, v] of Object.entries(files)) typeof v === 'string' ? zip.file(name, v) : zip.file(name, v.b64, { base64: true });
    media.forEach((p, i) => zip.file(`xl/media/image${i + 1}.${p.ext}`, p.bytes, { compression: 'STORE' }));
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  // 지난 보고서에서 회원·장소·서명자를 읽는다
  async function readReport(bytes, JSZip) {
    const zip = await JSZip.loadAsync(bytes), xml = async p => new DOMParser().parseFromString(await zip.file(p).async('string'), 'text/xml');
    const tag = (n, t) => [...n.getElementsByTagName(t)], text = n => tag(n, 't').filter(t => t.parentNode.localName !== 'rPh').map(t => t.textContent).join('');
    const sst = zip.file('xl/sharedStrings.xml') ? tag(await xml('xl/sharedStrings.xml'), 'si').map(text) : [];
    const rel = Object.fromEntries(tag(await xml('xl/_rels/workbook.xml.rels'), 'Relationship').map(r => [r.getAttribute('Id'), r.getAttribute('Target')]));
    const book = {};
    for (const s of tag(await xml('xl/workbook.xml'), 'sheet')) {
      const cells = {};
      for (const c of tag(await xml('xl/' + rel[s.getAttribute('r:id')].replace(/^\/?(xl\/)?/, '')), 'c')) {
        const v = tag(c, 'v')[0], t = c.getAttribute('t');
        cells[c.getAttribute('r')] = (t === 's' ? sst[+(v ? v.textContent : -1)] || '' : t === 'inlineStr' ? text(c) : v ? v.textContent : '').trim();
      }
      book[s.getAttribute('name')] = cells;
    }
    const main = book['메인'];
    if (!main || !book['1회']) throw new Error('월간 활동 보고 양식이 아니에요.');
    const members = [], places = [];
    for (let i = 0; i < 75; i++) members.push(main[SPOT(i, 25, 8)]);
    for (const n of ['1회', '2회', '3회', '4회']) if (book[n]) { const ps = (book[n].D3 || '').split(' / '), head = ps[0].includes(' ') ? ps[0].split(' ')[0] + ' ' : ''; places.push(...ps.map((x, i) => i && head && !x.includes(' ') ? head + x : x)); }
    const name = s => (s || '').replace(/\(인\)|\s/g, '');
    return { sport: main.D2, club: main.D3, writer: name(main.K44), president: name(main.K45), members: uniq(members.filter(Boolean)), places: uniq(places.filter(Boolean)) };
  }

  const api = { readPhoto, nearest, assign, merge, tally, build, readReport, autoText, layout };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Report = api;
})(typeof window !== 'undefined' ? window : globalThis);
