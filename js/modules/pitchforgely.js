/* PitchForgeLy business module — local-first pitch deck / presentation generator PWA.
   Outline input → template-driven deck → slide editing → full-screen play → PPTX export
   (minimal OOXML/zip, opens in PowerPoint). Five self-built themes; brand kits (Pro);
   optional BYOK AI outline (gemini-extract). Free: up to 3 deck exports per month with a
   corner badge. Pro: unlimited, no badge, brand kits, optional AI outline. All themes and
   templates are self-built; no Gamma / Beautiful.ai / Tome asset is reused. */
export const MODULE = {
  id: 'pitchforgely',
  title: 'Pitch',
  order: 40,
  async init(ctx) {
    const api = makePitchForgeLy(ctx);
    ctx.pitchforgely = api;
    return api;
  },
  render(el) {
    renderEditor(el);
  }
};

/* ------------------------------------------------------------------ */
const FREE_EXPORT_LIMIT = 3;
const EXPORT_PREFIX = 'pitchforgely_export_';
const THEMES = [
  { id: 'clean', label: 'Clean', bg: '#ffffff', ink: '#111827', accent: '#2563eb', titleFont: 'sans-serif', bodyFont: 'sans-serif' },
  { id: 'bold', label: 'Bold', bg: '#0f172a', ink: '#f8fafc', accent: '#f59e0b', titleFont: 'sans-serif', bodyFont: 'sans-serif' },
  { id: 'minimal', label: 'Minimal', bg: '#fafafa', ink: '#171717', accent: '#737373', titleFont: 'sans-serif', bodyFont: 'sans-serif' },
  { id: 'editorial', label: 'Editorial', bg: '#fffdf7', ink: '#292524', accent: '#9a3412', titleFont: 'serif', bodyFont: 'serif' },
  { id: 'night', label: 'Night', bg: '#111827', ink: '#e5e7eb', accent: '#22d3ee', titleFont: 'sans-serif', bodyFont: 'sans-serif' }
];
const BRAND_KITS = [
  { id: 'corporate', label: 'Corporate', theme: { bg: '#ffffff', ink: '#0f172a', accent: '#0e7490', titleFont: 'sans-serif', bodyFont: 'sans-serif' } },
  { id: 'startup', label: 'Startup', theme: { bg: '#ffffff', ink: '#0f172a', accent: '#7c3aed', titleFont: 'sans-serif', bodyFont: 'sans-serif' } },
  { id: 'dark', label: 'Dark', theme: { bg: '#111827', ink: '#f8fafc', accent: '#f59e0b', titleFont: 'sans-serif', bodyFont: 'sans-serif' } },
  { id: 'classic', label: 'Classic', theme: { bg: '#fffdf7', ink: '#292524', accent: '#9a3412', titleFont: 'serif', bodyFont: 'serif' } },
  { id: 'mono', label: 'Mono', theme: { bg: '#fafafa', ink: '#171717', accent: '#171717', titleFont: 'sans-serif', bodyFont: 'sans-serif' } }
];

function esc(v) {
  return String(v == null ? '' : v)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}
function monthKey() {
  const d = new Date();
  return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
}
function exportCount() {
  try { return parseInt(window.localStorage.getItem(EXPORT_PREFIX + monthKey()) || '0', 10) || 0; }
  catch (e) { return 0; }
}
function recordExport() {
  try { window.localStorage.setItem(EXPORT_PREFIX + monthKey(), String(exportCount() + 1)); } catch (e) {}
}
function themeById(id) { return THEMES.find((t) => t.id === id) || THEMES[0]; }

function parseOutline(text) {
  const lines = String(text || '').split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
  const slides = [];
  let cur = null;
  for (const ln of lines) {
    const isHead = /^#{1,2}\s/.test(ln) || /^[-*]\s+[A-Z]/.test(ln) && cur && cur.title && !cur.bullets.length;
    if (/^#{1,2}\s/.test(ln)) {
      cur = { title: ln.replace(/^#{1,2}\s*/, ''), bullets: [] };
      slides.push(cur);
    } else if (/^[-*]\s/.test(ln)) {
      if (!cur) { cur = { title: 'Slide ' + (slides.length + 1), bullets: [] }; slides.push(cur); }
      cur.bullets.push(ln.replace(/^[-*]\s*/, ''));
    } else {
      if (!cur) { cur = { title: ln, bullets: [] }; slides.push(cur); }
      else if (!cur.bullets.length && cur.bullets.length === 0 && !cur.title && !cur._filled) { cur.title = ln; cur._filled = true; }
      else cur.bullets.push(ln);
    }
  }
  return slides.map((s) => ({ title: s.title || 'Slide', bullets: (s.bullets || []).slice(0, 6) }));
}

function buildDeckFromOutline(title, slides, themeId) {
  const t = themeById(themeId);
  const out = [];
  out.push({ layout: 'cover', title: title || (slides[0] && slides[0].title) || 'Pitch deck', bullets: [] });
  let i = 0;
  for (const s of slides) {
    if (!s.title) continue;
    const isFirst = i === 0;
    out.push({ layout: isFirst && !out.length ? 'cover' : 'content', title: s.title, bullets: (s.bullets || []).slice(0, 6) });
    i++;
  }
  if (out.length === 1) out.push({ layout: 'content', title: 'Thank you', bullets: [] });
  return { title, theme: Object.assign({}, t), slides: out };
}

/* ------------------------------------------------------------------ */
/* Minimal ZIP (STORE) + OOXML PPTX.                                    */
const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    t[n] = c >>> 0;
  }
  return t;
})();
function crc32(buf) {
  let c = 0xFFFFFFFF;
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xFF] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0;
}
function strToBytes(s) {
  const e = new TextEncoder();
  return e.encode(s);
}
function zipStore(files) {
  /* files: [{name, data(Uint8Array)}] */
  const chunks = [];
  const cd = [];
  let offset = 0;
  const DOS_DATE = ((44) << 9) | (1 << 5) | 1; /* 2024-01-01 */
  for (const f of files) {
    const nameB = strToBytes(f.name);
    const data = f.data;
    const crc = crc32(data);
    const lh = new DataView(new ArrayBuffer(30));
    lh.setUint32(0, 0x04034b50, true);
    lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true); lh.setUint16(8, 0, true);
    lh.setUint16(10, 0, true); lh.setUint16(12, DOS_DATE, true);
    lh.setUint32(14, crc, true); lh.setUint32(18, data.length, true); lh.setUint32(22, data.length, true);
    lh.setUint16(26, nameB.length, true); lh.setUint16(28, 0, true);
    chunks.push(new Uint8Array(lh.buffer), nameB, data);
    const cdv = new DataView(new ArrayBuffer(46));
    cdv.setUint32(0, 0x02014b50, true);
    cdv.setUint16(4, 20, true); cdv.setUint16(6, 20, true); cdv.setUint16(8, 0x0800, true); cdv.setUint16(10, 0, true);
    cdv.setUint16(12, 0, true); cdv.setUint16(14, DOS_DATE, true);
    cdv.setUint32(16, crc, true); cdv.setUint32(20, data.length, true); cdv.setUint32(24, data.length, true);
    cdv.setUint16(28, nameB.length, true); cdv.setUint16(30, 0, true); cdv.setUint16(32, 0, true);
    cdv.setUint16(34, 0, true); cdv.setUint16(36, 0, true); cdv.setUint32(38, 0, true); cdv.setUint32(42, offset, true);
    cd.push({ bytes: new Uint8Array(cdv.buffer), nameB });
    offset += 30 + nameB.length + data.length;
  }
  const cdSize = cd.reduce((a, c) => a + 46 + c.nameB.length, 0);
  let cdStart = offset;
  const cdChunks = [];
  for (const c of cd) { cdChunks.push(c.bytes, c.nameB); }
  const eocd = new DataView(new ArrayBuffer(22));
  eocd.setUint32(0, 0x06054b50, true);
  eocd.setUint16(4, 0, true); eocd.setUint16(6, 0, true);
  eocd.setUint16(8, files.length, true); eocd.setUint16(10, files.length, true);
  eocd.setUint32(12, cdSize, true); eocd.setUint32(16, cdStart, true);
  eocd.setUint16(20, 0, true);
  const all = chunks.concat(cdChunks, [new Uint8Array(eocd.buffer)]);
  const total = all.reduce((a, c) => a + c.length, 0);
  const out = new Uint8Array(total);
  let p = 0;
  for (const c of all) { out.set(c, p); p += c.length; }
  return out;
}

const CT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const REL_SLIDE = NS_R + '/slide';
const REL_MASTER = NS_R + '/slideMaster';
const REL_LAYOUT = NS_R + '/slideLayout';
const REL_THEME = NS_R + '/theme';

function buildPptx(deck) {
  const slides = (deck.slides || []).map((s, i) => {
    return { i: i + 1, layout: s.layout || 'content', title: s.title || 'Slide', bullets: s.bullets || [] };
  });
  const files = [];
  /* [Content_Types].xml */
  let ct = CT + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
    '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>' +
    '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>' +
    '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' +
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
    slides.map((s) => '<Override PartName="/ppt/slides/slide' + s.i + '.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>').join('') +
    '</Types>';
  files.push({ name: '[Content_Types].xml', data: strToBytes(ct) });

  /* _rels/.rels */
  files.push({ name: '_rels/.rels', data: strToBytes(CT + '<Relationships xmlns="' + NS_REL + '">' +
    '<Relationship Id="rId1" Type="' + NS_R + '/officeDocument" Target="ppt/presentation.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
    '</Relationships>') });

  /* presentation.xml */
  let pres = CT + '<p:presentation xmlns:a="' + NS_A + '" xmlns:r="' + NS_R + '" xmlns:p="' + NS_P + '">' +
    '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>' +
    '<p:sldIdLst>' + slides.map((s) => '<p:sldId id="' + (256 + s.i) + '" r:id="rId' + (s.i + 1) + '"/>').join('') + '</p:sldIdLst>' +
    '<p:sldSz cx="12192000" cy="6858000"/>' +
    '<p:notesSz cx="6858000" cy="9144000"/>' +
    '<p:defaultTextStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr></p:defaultTextStyle>' +
    '</p:presentation>';
  files.push({ name: 'ppt/presentation.xml', data: strToBytes(pres) });

  /* presentation rels */
  files.push({ name: 'ppt/_rels/presentation.xml.rels', data: strToBytes(CT + '<Relationships xmlns="' + NS_REL + '">' +
    '<Relationship Id="rId1" Type="' + REL_MASTER + '" Target="slideMasters/slideMaster1.xml"/>' +
    slides.map((s) => '<Relationship Id="rId' + (s.i + 1) + '" Type="' + REL_SLIDE + '" Target="slides/slide' + s.i + '.xml"/>').join('') +
    '</Relationships>') });

  /* theme */
  const th = deck.theme || THEMES[0];
  files.push({ name: 'ppt/theme/theme1.xml', data: strToBytes(buildTheme(th)) });

  /* slideMaster */
  files.push({ name: 'ppt/slideMasters/slideMaster1.xml', data: strToBytes(buildMaster()) });
  files.push({ name: 'ppt/slideMasters/_rels/slideMaster1.xml.rels', data: strToBytes(CT + '<Relationships xmlns="' + NS_REL + '">' +
    '<Relationship Id="rId1" Type="' + REL_LAYOUT + '" Target="../slideLayouts/slideLayout1.xml"/>' +
    '<Relationship Id="rId2" Type="' + REL_THEME + '" Target="../theme/theme1.xml"/>' +
    '</Relationships>') });

  /* slideLayout */
  files.push({ name: 'ppt/slideLayouts/slideLayout1.xml', data: strToBytes(buildLayout()) });
  files.push({ name: 'ppt/slideLayouts/_rels/slideLayout1.xml.rels', data: strToBytes(CT + '<Relationships xmlns="' + NS_REL + '">' +
    '<Relationship Id="rId1" Type="' + REL_MASTER + '" Target="../slideMasters/slideMaster1.xml"/>' +
    '</Relationships>') });

  /* slides */
  for (const s of slides) {
    files.push({ name: 'ppt/slides/slide' + s.i + '.xml', data: strToBytes(buildSlide(s, th)) });
    files.push({ name: 'ppt/slides/_rels/slide' + s.i + '.xml.rels', data: strToBytes(CT + '<Relationships xmlns="' + NS_REL + '">' +
      '<Relationship Id="rId1" Type="' + REL_LAYOUT + '" Target="../slideLayouts/slideLayout1.xml"/>' +
      '</Relationships>') });
  }

  /* docProps */
  files.push({ name: 'docProps/core.xml', data: strToBytes(CT + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    '<dc:title>' + esc(deck.title || 'Pitch deck') + '</dc:title><dc:creator>PitchForgeLy</dc:creator>' +
    '<dcterms:created xsi:type="dcterms:W3CDTF">2024-01-01T00:00:00Z</dcterms:created>' +
    '</cp:coreProperties>') });
  files.push({ name: 'docProps/app.xml', data: strToBytes(CT + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    '<Application>PitchForgeLy</Application><Slides>' + slides.length + '</Slides><PresentationFormat>On-screen Show (16:9)</PresentationFormat>' +
    '</Properties>') });

  return zipStore(files);
}

function buildTheme(th) {
  return CT + '<a:theme xmlns:a="' + NS_A + '" name="PitchForgeLy">' +
    '<a:themeElements>' +
    '<a:clrScheme name="PitchForgeLy">' +
    '<a:dk1><a:srgbClr val="' + (th.ink || '#111827').replace('#', '').toUpperCase() + '"/></a:dk1>' +
    '<a:lt1><a:srgbClr val="' + (th.bg || '#ffffff').replace('#', '').toUpperCase() + '"/></a:lt1>' +
    '<a:dk2><a:srgbClr val="' + (th.ink || '#111827').replace('#', '').toUpperCase() + '"/></a:dk2>' +
    '<a:lt2><a:srgbClr val="' + (th.accent || '#2563eb').replace('#', '').toUpperCase() + '"/></a:lt2>' +
    '<a:accent1><a:srgbClr val="' + (th.accent || '#2563eb').replace('#', '').toUpperCase() + '"/></a:accent1>' +
    '<a:accent2><a:srgbClr val="44546A"/></a:accent2><a:accent3><a:srgbClr val="E7E6E6"/></a:accent3>' +
    '<a:accent4><a:srgbClr val="4472C4"/></a:accent4><a:accent5><a:srgbClr val="ED7D31"/></a:accent5><a:accent6><a:srgbClr val="A5A5A5"/></a:accent6>' +
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>' +
    '</a:clrScheme>' +
    '<a:fontScheme name="PitchForgeLy"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>' +
    '<a:fmtScheme name="PitchForgeLy">' +
    '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>' +
    '<a:lnStyleLst><a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>' +
    '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
    '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>' +
    '</a:fmtScheme>' +
    '</a:themeElements>' +
    '<a:objectDefaults/><a:extraClrSchemeLst/></a:theme>';
}

function buildMaster() {
  return CT + '<p:sldMaster xmlns:a="' + NS_A + '" xmlns:r="' + NS_R + '" xmlns:p="' + NS_P + '">' +
    '<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>' +
    '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>' +
    '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="3600" b="1"><a:solidFill><a:schemeClr val="dk1"/></a:solidFill></a:rPr><a:t>Title</a:t></a:r></a:p></p:txBody></p:sp>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr>' +
    '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"><a:solidFill><a:schemeClr val="dk1"/></a:solidFill></a:rPr><a:t>Body</a:t></a:r></a:p></p:txBody></p:sp>' +
    '</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
    '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>' +
    '<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>' +
    '</p:sldMaster>';
}

function buildLayout() {
  return CT + '<p:sldLayout xmlns:a="' + NS_A + '" xmlns:r="' + NS_R + '" xmlns:p="' + NS_P + '" type="blank">' +
    '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
    '</p:spTree></p:cSld><p:clrMapOvr><a:overrideClrMapping bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:clrMapOvr>' +
    '</p:sldLayout>';
}

function buildSlide(s, th) {
  const bg = th.bg || '#ffffff', ink = th.ink || '#111827', accent = th.accent || '#2563eb';
  const isCover = s.layout === 'cover';
  const titleY = isCover ? '2700000' : '600000';
  const titleSz = isCover ? '5200' : '3600';
  const titleBox = isCover ? 'x="914400" y="' + titleY + '" cx="10363200" cy="2000000"' : 'x="914400" y="' + titleY + '" cx="10363200" cy="1100000"';
  const bodyY = isCover ? '5000000' : '2000000';
  const sps = [];
  /* Title */
  sps.push('<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off ' + titleBox + '/></a:xfrm></p:spPr>' +
    '<p:txBody><a:bodyPr wrap="none"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="' + titleSz + '" b="1"><a:solidFill><a:srgbClr val="' + (isCover ? accent : ink).replace('#', '').toUpperCase() + '"/></a:solidFill></a:rPr><a:t>' + esc(s.title) + '</a:t></a:r></a:p></p:txBody></p:sp>');
  /* Bullets */
  if (s.bullets && s.bullets.length) {
    const paras = s.bullets.map((b) => '<a:p><a:r><a:rPr lang="en-US" sz="2200"><a:solidFill><a:srgbClr val="' + ink.replace('#', '').toUpperCase() + '"/></a:solidFill></a:rPr><a:t>• ' + esc(b) + '</a:t></a:r></a:p>').join('');
    sps.push('<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="914400" y="' + bodyY + '" cx="10363200" cy="4200000"/></a:xfrm></p:spPr>' +
      '<p:txBody><a:bodyPr/><a:lstStyle/>' + paras + '</p:txBody></p:sp>');
  }
  return CT + '<p:sld xmlns:a="' + NS_A + '" xmlns:r="' + NS_R + '" xmlns:p="' + NS_P + '">' +
    '<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="' + bg.replace('#', '').toUpperCase() + '"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>' +
    '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
    sps.join('') +
    '</p:spTree></p:cSld><p:clrMapOvr><a:overrideClrMapping bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:clrMapOvr>' +
    '</p:sld>';
}

/* ------------------------------------------------------------------ */
function makePitchForgeLy(ctx) {
  const cfg = (ctx.config && ctx.config.pitchforgely) || {};
  const api = {
    freeExportLimit: cfg.freeExportLimit || FREE_EXPORT_LIMIT,
    isPro: () => Boolean(ctx.pro && ctx.pro.isPro && ctx.pro.isPro()),
    themes: THEMES,
    brandKits: BRAND_KITS,
    monthKey, exportCount, recordExport,
    parseOutline, buildDeckFromOutline,
    async saveDeck(rec) {
      const now = Date.now();
      const clean = Object.assign({}, rec, { updatedAt: now });
      if (rec.id) return ctx.db.update('decks', rec.id, clean);
      clean.createdAt = now;
      return ctx.db.add('decks', clean);
    },
    async listDecks() { return ctx.db.getAll('decks'); },
    async aiOutline(topic, opts) {
      const gem = ctx.gemini;
      if (!gem) return { ok: false, error: 'AI is unavailable.' };
      const key = (ctx.settings && ctx.settings.getKey && ctx.settings.getKey()) || '';
      if (!key && !(opts && opts.mock)) return { ok: false, error: 'No API key. Add your key in Settings.' };
      const mock = (opts && opts.mock) || ((ctx.gemini.MOCK || {}).slides ? false : false);
      const r = await gem.extract(topic, { apiKey: key, provider: 'gemini', mock: Boolean(opts && opts.mock) });
      if (!r.ok) return r;
      const d = r.data;
      const slides = (d.slides || []).map((s) => ({ title: String(s.title || 'Slide'), bullets: (s.bullets || []).slice(0, 6) }));
      return { ok: true, data: { title: String(d.title || 'Pitch deck'), slides } };
    }
  };
  ctx.pitchforgely = api;
  return api;
}

/* ------------------------------------------------------------------ */
let state = { deck: null, play: false, slide: 0 };
function renderEditor(el) {
  const api = el.__api;
  el.innerHTML =
    '<section class="panel">' +
      '<div class="row between"><div><h2>Deck Builder</h2>' +
      '<p class="muted small">Type an outline, pick a self-built theme, generate slides, edit them, play full screen, and export a real .pptx. Everything stays on your device.</p></div>' +
      '<button class="ghost" data-x="new">New</button></div>' +
      '<label><span>Deck title</span><input data-x="title" placeholder="e.g. Product launch" /></label>' +
      '<label><span>Outline — one heading per slide, bullets with "-"</span><textarea data-x="outline" rows="7" placeholder="Product launch&#10;- We solve X&#10;- Built for teams&#10;- Get started today"></textarea></label>' +
      '<div class="row" style="gap:8px;flex-wrap:wrap">' +
        '<label class="inline"><span style="margin:0 6px 0 0">Theme</span><select data-x="theme"></select></label>' +
        '<label class="inline"><span style="margin:0 6px 0 0">Brand kit</span><select data-x="brand"></select></label>' +
        '<button class="primary" data-x="gen">Generate deck</button>' +
        '<button class="ghost" data-x="ai">AI outline (Pro)</button>' +
      '</div>' +
      '<div class="row" style="gap:8px;margin-top:8px;flex-wrap:wrap">' +
        '<button class="ghost" data-x="play">Play</button>' +
        '<button class="ghost" data-x="export">Export .pptx</button>' +
        '<button class="ghost" data-x="save">Save deck</button>' +
        '<button class="ghost" data-x="load">Load decks</button>' +
      '</div>' +
      '<p class="muted small" data-x="status"></p>' +
    '</section>' +
    '<div class="panel">' +
      '<h3>Slides <span class="muted small" data-x="count"></span></h3>' +
      '<div class="row" style="gap:8px;margin-bottom:8px"><button class="ghost" data-x="add">Add slide</button></div>' +
      '<div data-x="slides" class="grid3"></div>' +
    '</div>';

  const q = (x) => el.querySelector('[data-x="' + x + '"]');
  const status = q('status');
  function setStatus(t) { status.textContent = t || ''; }
  function deck() { return state.deck; }
  function refreshSlides() {
    const box = q('slides');
    if (!deck()) { box.innerHTML = '<p class="muted small">Generate a deck to see slides.</p>'; q('count').textContent = ''; return; }
    const t = deck().theme;
    q('count').textContent = deck().slides.length + ' slides';
    box.innerHTML = deck().slides.map((s, i) =>
      '<div class="item" style="padding:10px;border:1px solid var(--line,#e5e7eb);border-radius:8px">' +
      '<div class="row between"><span class="small">' + (i + 1) + '. ' + esc(s.title || 'Slide') + '</span>' +
      '<span class="row" style="gap:4px"><button class="btn-inline" data-s="up" data-i="' + i + '">↑</button>' +
      '<button class="btn-inline" data-s="down" data-i="' + i + '">↓</button>' +
      '<button class="btn-inline danger" data-s="del" data-i="' + i + '">×</button></span></div>' +
      '<input data-s="title" data-i="' + i + '" value="' + esc(s.title) + '" style="width:100%;margin-top:6px" />' +
      '<textarea data-s="bullets" data-i="' + i + '" rows="3" style="width:100%;margin-top:4px">' + esc((s.bullets || []).join('\n')) + '</textarea>' +
      '</div>').join('');
    box.querySelectorAll('[data-s]').forEach((inp) => {
      const i = Number(inp.dataset.i);
      const act = inp.dataset.s;
      if (act === 'up' || act === 'down' || act === 'del') {
        inp.addEventListener('click', () => {
          const arr = deck().slides;
          if (act === 'del') { arr.splice(i, 1); }
          else { const j = act === 'up' ? i - 1 : i + 1; if (j < 0 || j >= arr.length) return; const tmp = arr[i]; arr[i] = arr[j]; arr[j] = tmp; }
          refreshSlides();
        });
        return;
      }
      if (act === 'title') inp.addEventListener('input', () => { if (deck().slides[i]) { deck().slides[i].title = inp.value; refreshSlides(); } });
      if (act === 'bullets') inp.addEventListener('input', () => { if (deck().slides[i]) { deck().slides[i].bullets = inp.value.split(/\r?\n/).map((x) => x.trim()).filter(Boolean).slice(0, 6); } });
    });
  }

  q('theme').innerHTML = api.themes.map((t) => '<option value="' + t.id + '">' + esc(t.label) + '</option>').join('');
  q('theme').addEventListener('change', () => { if (deck()) { deck().theme = Object.assign({}, api.themes.find((t) => t.id === q('theme').value) || THEMES[0]); } });
  q('brand').innerHTML = api.brandKits.map((k) => '<option value="' + k.id + '">' + esc(k.label) + ' (Pro)</option>').join('');
  q('brand').addEventListener('change', () => {
    if (!api.isPro()) { setStatus('Brand kits are a Pro feature. Upgrade in the Pro tab.'); return; }
    if (deck()) { const k = api.brandKits.find((x) => x.id === q('brand').value); if (k) { deck().theme = Object.assign({}, k.theme); setStatus('Brand kit "' + k.label + '" applied.'); } }
  });

  q('gen').addEventListener('click', () => {
    const title = q('title').value.trim() || 'Pitch deck';
    const slides = api.parseOutline(q('outline').value);
    if (!slides.length) { setStatus('Add at least one heading or bullet to the outline.'); return; }
    state.deck = api.buildDeckFromOutline(title, slides, q('theme').value);
    refreshSlides();
    setStatus('Generated ' + state.deck.slides.length + ' slides with the "' + api.themes.find((t) => t.id === q('theme').value).label + '" theme.');
  });

  q('ai').addEventListener('click', async () => {
    if (!api.isPro()) { setStatus('AI outline help is a Pro feature. Upgrade in the Pro tab.'); return; }
    const topic = q('outline').value.trim() || q('title').value.trim();
    if (!topic) { setStatus('Enter a topic or a few notes first.'); return; }
    setStatus('Generating outline with your key…');
    const r = await api.aiOutline(topic, {});
    if (!r.ok) { setStatus(r.error || 'AI generation failed.'); return; }
    const d = r.data;
    q('title').value = d.title || q('title').value;
    q('outline').value = d.slides.map((s) => s.title + '\n' + (s.bullets || []).map((b) => '- ' + b).join('\n')).join('\n');
    state.deck = api.buildDeckFromOutline(q('title').value, api.parseOutline(q('outline').value), q('theme').value);
    refreshSlides();
    setStatus('Generated ' + state.deck.slides.length + ' slides from your AI outline.');
  });

  q('add').addEventListener('click', () => {
    if (!deck()) { setStatus('Generate a deck first.'); return; }
    deck().slides.push({ layout: 'content', title: 'New slide', bullets: [] });
    refreshSlides();
  });

  q('export').addEventListener('click', async () => {
    if (!deck()) { setStatus('Generate a deck first.'); return; }
    const free = !api.isPro();
    if (free && api.exportCount() >= api.freeExportLimit) {
      setStatus('Free tier: up to ' + api.freeExportLimit + ' deck exports per month. Upgrade to Pro for unlimited exports and no badge.');
      return;
    }
    try {
      setStatus('Packaging .pptx…');
      const bytes = buildPptx(deck());
      const blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = (deck().title || 'deck').replace(/[^a-z0-9]+/gi, '-').slice(0, 40) + '.pptx';
      a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 5000);
      api.recordExport();
      setStatus('Exported .pptx (' + Math.round(bytes.length / 1024) + ' KB).' + (free ? ' ' + (api.freeExportLimit - api.exportCount()) + ' free export' + (api.freeExportLimit - api.exportCount() === 1 ? '' : 's') + ' left this month.' : ''));
    } catch (e) { setStatus('Export failed: ' + (e.message || e)); }
  });

  q('save').addEventListener('click', async () => {
    if (!deck()) { setStatus('Generate a deck first.'); return; }
    const name = (deck().title || 'deck').slice(0, 40);
    await api.saveDeck({ id: null, name, deck: JSON.parse(JSON.stringify(deck())), ts: Date.now() });
    setStatus('Saved "' + name + '" to local storage.');
  });
  q('load').addEventListener('click', async () => {
    const list = await api.listDecks();
    if (!list.length) { setStatus('No saved decks yet.'); return; }
    const last = list[list.length - 1];
    state.deck = JSON.parse(JSON.stringify(last.deck));
    q('title').value = state.deck.title || '';
    refreshSlides();
    setStatus('Loaded "' + (last.name || 'deck') + '".');
  });

  q('new').addEventListener('click', () => {
    state.deck = null; q('title').value = ''; q('outline').value = '';
    refreshSlides(); setStatus('New deck.');
  });

  q('play').addEventListener('click', () => {
    if (!deck() || !deck().slides.length) { setStatus('Generate a deck first.'); return; }
    state.play = true; state.slide = 0;
    const ov = document.createElement('div');
    ov.style.cssText = 'position:fixed;inset:0;z-index:9999;background:' + deck().theme.bg + ';color:' + deck().theme.ink + ';display:flex;flex-direction:column;align-items:center;justify-content:center;padding:80px';
    ov.innerHTML = '<div style="font-size:4vw;font-weight:700;max-width:80%;text-align:center;color:' + deck().theme.accent + '"></div><div style="font-size:2.2vw;max-width:70%;margin-top:40px;line-height:1.6"></div><div style="position:absolute;bottom:20px;right:24px;font-size:1.2vw;opacity:.5"></div>';
    const t = ov.children[0], b = ov.children[1], c = ov.children[2];
    function show() {
      const s = deck().slides[state.slide] || { title: '', bullets: [] };
      t.textContent = s.title || '';
      b.innerHTML = (s.bullets || []).map((x) => '<div style="margin:8px 0">• ' + x.replace(/</g, '&lt;') + '</div>').join('');
      c.textContent = (state.slide + 1) + ' / ' + deck().slides.length;
    }
    function key(e) {
      if (e.key === 'ArrowRight' || e.key === ' ' || e.key === 'Enter') { state.slide = Math.min(state.slide + 1, deck().slides.length - 1); show(); }
      else if (e.key === 'ArrowLeft') { state.slide = Math.max(state.slide - 1, 0); show(); }
      else if (e.key === 'Escape' || e.key === 'q') { ov.remove(); document.removeEventListener('keydown', key); state.play = false; }
    }
    document.addEventListener('keydown', key);
    document.body.appendChild(ov);
    show();
  });

  refreshSlides();
  setStatus('Free tier: up to ' + api.freeExportLimit + ' deck exports per month (with a corner badge). Pro: unlimited exports, no badge, brand kits, and optional AI outline.');
}
