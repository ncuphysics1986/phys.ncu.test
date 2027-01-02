/* ════════════════════════════════════════════════════════════════
   國立中央大學物理學系網站 · 渲染引擎（app.js）· 單一權威版本
   最後整理：2026-11-18（系所人員所有師資卡片可開詳情、英文標題）
   ────────────────────────────────────────────────────────────────
   搭配 index.html（外殼＋CSS）與 8 個 *.xlsx（資料）。三者一起部署。
   ────────────────────────────────────────────────────────────────
   運作模型：
     init() → 讀 website.xlsx 設定 SECTIONS → 平行載入各分區 xlsx（LOADP）
     → buildNav()/buildMobileNav() 建選單 → navigateTo() → renderPage()
     renderPage() 以單一 switch 依「版面類型」分派給對應 renderXxx()（30+ 種）。
   資料契約：所有工作頁一律「依欄名」讀取；開關欄 isOn() 同時支援 1/0 與布林；
     順序欄 orderNum()；公告總庫由 parseNewsSheet() 依內容定位表頭。
   安全/無障礙：無行內事件處理器，全部事件委派（data-act/data-goto/data-onerr）
     ＋ JS 指派 .onclick / addEventListener（相容嚴格 CSP script-src 'self'）；
     javascript: 連結白名單（gotoArg）；Email 反爬（emailSpan/hydrateEmails）；
     行動版漢堡抽屜目錄（buildMobileNav）；每頁更新 document.title。
   ⚠ 整檔取代部署，勿手動合併片段。
═════════════════════════════════════════════════════════════════ */
'use strict';

/* ════════════════════════════════════════════════════
   SITE CONFIG  — overridable by website.xlsx
════════════════════════════════════════════════════ */
const SECTIONS = [
  { key:'intro',    label:'系所簡介', xlsxFile:'introduction.xlsx', show:true },
  { key:'faculty',  label:'系所人員', xlsxFile:'faculty.xlsx',      show:true },
  { key:'research', label:'學術成果', xlsxFile:'research.xlsx',     show:true },
  { key:'student',  label:'學生專區', xlsxFile:'student.xlsx',      show:true },
  { key:'emi',      label:'EMI專區',  xlsxFile:'emi.xlsx',           show:true },
  { key:'highschool', label:'高中生專區', xlsxFile:'highschool.xlsx', show:true },
  { key:'alumni',   label:'系友專區', xlsxFile:'alumni.xlsx',      show:true },   /* B方案 2026-07-03 */
  { key:'news',     label:'所有公告', xlsxFile:'news.xlsx',          show:true },
];

/* ── App state ── */
const DATA = {};
const LOADP = {};   /* LOADP[sectionKey] = 載入中的 Promise（漸進式載入） */
let curSection  = '';
let curPageId   = '';
let returnState = null;
let activeFacultyDetail = null;  /* 語言切換時保留目前教師的工作頁與原始列索引 */
let researchRows = [];

/* ════════════════════════════════════════════════════
   XLSX LOADER — always bypass cache
════════════════════════════════════════════════════ */
async function loadXlsx(filename) {
  /* cache:'no-cache' = 每次都向伺服器驗證 ETag：檔案沒變回 304（不重新下載），
     檔案更新自動抓新版 — 兼顧速度與即時性 */
  const resp = await fetch(filename, { cache:'no-cache' });
  if (!resp.ok) throw new Error('無法讀取 ' + filename);
  const lastMod = resp.headers.get('Last-Modified') || resp.headers.get('Date') || '';
  const wb = XLSX.read(await resp.arrayBuffer(), { type:'array' });
  const out = { _lastMod: lastMod };
  wb.SheetNames.forEach(name => {
    out[name] = XLSX.utils.sheet_to_json(wb.Sheets[name], { defval:'' });
  });
  return out;
}

/* website.xlsx — override key / xlsxFile / show */
async function applyWebsiteConfig() {
  try {
    const wb = await loadXlsx('website.xlsx');
    setVersionBadge(wb._lastMod);
    (wb['網頁架構'] || []).forEach(row => {
      const sec = SECTIONS.find(s => s.label === row['選單分類']);
      if (!sec) return;
      if (row['選單分類_en']) sec.labelEn = String(row['選單分類_en']).trim();
      if (row['選單Key'])  sec.key      = row['選單Key'];
      if (row['xlsx檔名']) sec.xlsxFile = row['xlsx檔名'];
      if (row['是否顯示'] !== undefined && row['是否顯示'] !== '')
        sec.show = isOn(row['是否顯示']);
      const ord = parseFloat(row['顯示順序']);
      if (!isNaN(ord)) sec.order = ord;
    });
    /* 依「顯示順序」排序導覽列（未填者排最後，維持原相對順序） */
    SECTIONS.sort((a, b) => (a.order ?? 999) - (b.order ?? 999));
  } catch(_) { setVersionBadge(''); }
}

function setVersionBadge(lastMod) {
  const el = document.getElementById('vb-text');
  if (!el) return;   /* 外殼缺 #vb-text 時安靜略過（防呆：避免例外中斷啟動流程） */
  if (!lastMod) { el.textContent = t('已載入'); return; }
  try {
    const d = new Date(lastMod);
    if (isNaN(d)) { el.textContent = t('已載入'); return; }
    const p = n => String(n).padStart(2,'0');
    el.textContent = `${t('已更新')}　${d.getFullYear()}-${p(d.getMonth()+1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
  } catch(_) { el.textContent = t('已載入'); }
}

/* ════════════════════════════════════════════════════
   UTILITIES
════════════════════════════════════════════════════ */
function esc(v) {
  return String(v ?? '')
    .replace(/&/g,'&amp;').replace(/</g,'&lt;')
    .replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}

/* 儲存格裡每行一個「名稱｜網址」 → [{ name, url }] */
function linkLines(v) {
  return String(v ?? '').split('\n').map(x => {
    const k = x.lastIndexOf('｜');
    return { name:x.slice(0, Math.max(k, 0)).trim(), url:x.slice(k + 1).trim() };
  }).filter(l => l.url);
}

/* 連結欄填的是信箱（mailto: 或直接填信箱）→ 取出地址，交給 emailSpan() 輸出；不是信箱回傳空字串 */
function linkEmail(url) {
  if (!/^mailto:|^[^\s\/:]+@[^\s\/]+$/i.test(url)) return '';
  let s = url.replace(/^mailto:/i, '');
  try { s = decodeURIComponent(s); } catch (_) {}
  return (s.match(/[\w.+-]+@[\w-]+(?:\.[\w-]+)+/) || [s])[0];
}

/* 統一的顯示開關判斷 — 取代散落各處的 on==='TRUE'||'True'||1… 容錯碼。
   接受真布林、'TRUE'/'True'、1、'是'、'Y' 等為「顯示」；
   僅 false、'FALSE'、'否'、'0'、'N'、空白 視為「隱藏」。 */
function isOn(v) {
  if (v === true)  return true;
  if (v === false) return false;
  const s = String(v ?? '').trim().toUpperCase();
  return !(s === '' || s === 'FALSE' || s === '否' || s === '0' || s === 'N' || s === 'NO');
}
/* 人員工作頁的「啟用」顯示旗標：1=顯示、0/否/N/FALSE=隱藏、空白或整欄缺漏=顯示
   （安全預設，與手冊「空=顯示」一致，避免新增列漏填而整批消失）。 */
function rowEnabled(r) {
  if (!('啟用' in r)) return true;
  const v = String(r['啟用'] ?? '').trim();
  return v === '' || isOn(v);
}
/* 統一的順序值 — 數字優先，缺值或非數字排最後（99） */
function orderNum(v) {
  const n = parseFloat(v);
  return isNaN(n) ? 99 : n;
}

/* ════════════════════════════════════════════════════
   雙語引擎（Phase 2, 2026-07-03）
   ─ 路由：#en/分區/分頁（中文版無前綴，既有連結不變）
   ─ 資料：載入後以「欄名_en」覆蓋「欄名」，可逆（切回中文還原）
   ─ 政策：英文版隱藏 news / highschool 分區（EN_HIDDEN_SECTIONS）
════════════════════════════════════════════════════ */
let LANG = 'zh';
const EN_HIDDEN_SECTIONS = new Set(['highschool']);
const TITLE_SUFFIX = { zh: '｜國立中央大學物理學系', en: ' | Department of Physics, NCU' };
const T_EN = {
  ' 物理小年會':' Annual Physics Meeting','日期：':'Date: ','地點：':'Venue: ',' 海報':' poster',
  '讀取設定檔與資料中':'Loading site data','載入資料中':'Loading',
  '（此頁面暫無內容）':'(No content on this page yet)','（此分類暫無照片）':'(No photos in this category yet)',
  '← 返回列表':'← Back to list','暫無研究計畫資料':'No research project records yet','暫無著作資料':'No publication records yet',
  '已更新':'Updated','已載入':'Loaded',
  '查看完整內容':'View full article',
  '研究計畫':'Projects','研究著作':'Publications',
  '辦公室':'Office','研究室':'Office phone','實驗室':'Lab phone',
  '計畫年度':'Year','計畫名稱':'Project','執行起迄':'Period',
  '分類':'Category','課程名稱':'Course Title','課號':'Code','全/半年':'Duration','必/選':'Type','學分':'Credits',
  '一年級':'Year 1','二年級':'Year 2','三、四年級':'Years 3–4','全':'Full year','半':'One semester',
  '理論物理':'Theoretical','實驗物理':'Experimental','數學課程':'Mathematics',
  '研究所課程':'Graduate Courses','實驗室 ':'Laboratories ','中文名稱':'Name (Chinese)','英文名稱':'Name (English)',
  '實驗室主持人':'Principal Investigator','實驗室網頁':'Website',
  '教師獲獎紀錄':'Faculty Awards','獲獎年度':'Year','主辦單位':'Organizer','榮譽名稱':'Award','獲獎人':'Recipient(s)',
  '國外學者來訪':'International Visitors','來訪者':'Visitor','來訪國家':'Country','職稱':'Title','來訪單位':'Affiliation','邀請人':'Host','日期':'Date',
  ' 位':'',' 筆':'',' 間':'',
  '歷史沿革':'History','教育目標與核心能力':'Educational Goals & Core Competencies','系所活動':'Events & Gallery',
  '研究成果 ':'Research Results ',' 項':'','大學部課程':'Undergraduate Courses','學生活動空間':'Student Space',
  '學生獲獎紀錄':'Student Awards','姓名':'Name','身份':'Role','指導教授':'Advisor','得獎日期':'Date','得獎名稱':'Award',
  '研究生論文':'Theses','學生':'Student','指導老師':'Advisor','學位':'Degree','學年度':'Year','論文題目':'Thesis Title',
  '學生國外差旅':'Student Travel','教師':'Advisor','出國期間':'Period','國家':'Country','經費來源':'Funding','出國目的':'Purpose',
  '相關學程':'Related Programs','物理系刊':'Physics Newsletter',
  '課程介紹':'Course Descriptions','導師：':'Instructor: ','實驗專題':'Research Projects','實驗物理課':'Experimental Physics','指導教授：':'Advisor: ',
};
const t = s => (LANG === 'en' && (s in T_EN)) ? T_EN[s] : s;
function langHash(sec, pg) { return (LANG === 'en' ? '#en/' : '#') + sec + '/' + pg; }
function parseLangHash(h) { const seg = h.split('/'); let en = false;
  if (seg[0] === 'en') { en = true; seg.shift(); } return { en, seg }; }
/* 可逆覆蓋：欄名_en 非空 → 蓋到 欄名；原值暫存於 row['\u0000zh']，切回中文即還原 */
function overlayRows(sheets, en) {
  for (const n in sheets) { const rows = sheets[n]; if (!Array.isArray(rows)) continue;
    for (const r of rows) {
      if (en) { let st = r['\u0000zh'];
        for (const k in r) { if (k.length > 3 && k.slice(-3) === '_en' && r[k] !== '' && r[k] != null) {
          const b = k.slice(0, -3); if (!(b in r)) continue;
          if (!st) st = r['\u0000zh'] = {}; if (!(b in st)) st[b] = r[b]; r[b] = r[k]; } } }
      else { const st = r['\u0000zh']; if (st) { for (const b in st) r[b] = st[b]; delete r['\u0000zh']; } }
    } }
}
function applyLangToSections() { const en = LANG === 'en';
  SECTIONS.forEach(s => { if (s._zh === undefined) s._zh = { label: s.label, show: s.show };
    s.label = en && s.key === 'news' ? 'All Announcements' : ((en && s.labelEn) ? s.labelEn : s._zh.label);
    s.show  = en ? (s._zh.show && !EN_HIDDEN_SECTIONS.has(s.key)) : s._zh.show; });
}
function setLang(en) { if ((LANG === 'en') === !!en) return;
  LANG = en ? 'en' : 'zh';
  document.documentElement.lang = en ? 'en' : 'zh-TW';
  applyLangToSections();
  for (const k in DATA) overlayRows(DATA[k], en);
  const tg = document.getElementById('lang-toggle'); if (tg) tg.textContent = en ? '中' : 'EN';
  const logoHomeLink = document.getElementById('site-logo-home');
  if (logoHomeLink) logoHomeLink.href = en ? './#en/home' : './#home';
  document.querySelectorAll('[data-footer-lang]').forEach(el => { el.hidden = el.dataset.footerLang !== (en ? 'en' : 'zh'); });
  buildNav(); buildMobileNav(); physicsFooter();
}

/* 安全解碼網址片段：location.hash 可能被瀏覽器百分比編碼（如中文分頁ID），
   解碼後才能對上 getPages 的分頁ID；解碼失敗則原樣返回 */
function decSeg(s) {
  try { return decodeURIComponent(s || ''); } catch (_) { return s || ''; }
}
/* Email 反爬：輸出的 HTML 不含 @ 字面（拆成 data-u / data-d，顯示用「[at]」），
   bot 的正規表示式抓不到完整信箱；載入後由 hydrateEmails() 在前端組回為純文字顯示
   （不建立 mailto 連結，反爬效果更佳——無 href 可供爬蟲擷取） */
function emailSpan(addr) {
  const s = String(addr || '').trim();
  const at = s.indexOf('@');
  if (at < 1) return esc(s);
  const u = s.slice(0, at), d = s.slice(at + 1);
  return `<span class="eml" data-u="${esc(u)}" data-d="${esc(d)}">✉ ${esc(u)}<span class="eml-sep"> [at] </span>${esc(d)}</span>`;
}
function hydrateEmails(root) {
  (root || document).querySelectorAll('span.eml:not([data-eml-done])').forEach(el => {
    const u = el.getAttribute('data-u'), d = el.getAttribute('data-d');
    el.setAttribute('data-eml-done', '1');
    if (!u || !d) return;
    el.textContent = '✉ ' + u + '@' + d;   /* 純文字呈現，不建立 mailto 連結 */
  });
}

function toBullets(str) {
  if (!str) return '';
  const lines = String(str).split('\n').map(s => s.trim()).filter(Boolean);
  if (lines.length === 1) return `<p>${esc(lines[0])}</p>`;
  return '<ul>' + lines.map(l => `<li>${esc(l)}</li>`).join('') + '</ul>';
}

function fileBadge(type) {
  const t = String(type || '').toUpperCase().trim();
  if (t === 'PDF')                                             return `<span class="badge b-pdf">PDF</span>`;
  if (t === 'DOC' || t === 'DOCX')                            return `<span class="badge b-doc">${esc(t)}</span>`;
  if (t === 'YOUTUBE')                                        return `<span class="badge b-yt">YouTube</span>`;
  if (t === '' || t === '連結' || t === 'LINK' || t === 'URL') return `<span class="badge b-link">連結</span>`;
  return `<span class="badge b-other">${esc(type)}</span>`;
}

function getPages(sectionKey) {
  const sheets = DATA[sectionKey];
  if (!sheets) return [];
  return (sheets['頁面設定'] || [])
    .filter(r => {
      const id = r['分頁ID'];
      return id && id !== '［說明］' && isOn(r['啟用']);
    })
    .sort((a,b) => orderNum(a['排列順序']) - orderNum(b['排列順序']))
    .map(r => ({ id:r['分頁ID'], label:r['分頁標題'], cfg:r }));
}

/* ── goTo: jump to any page from content links
   Usage in xlsx: javascript:goTo('faculty/faculty') ── */
let newsPendingParam = '';  /* 網址第三段：公告=WP-ID（展開該則），教師／研究成果=detailKey（開啟該筆） */

/* 固定網址：教師用信箱帳號（沒有信箱用姓名），研究成果用英文題目。改姓名、改列序都不影響既有網址。 */
function facultyKey(r) {
  return String(r['Email'] || '').split('@')[0].trim().toLowerCase() || String(r['\u0000zh']?.['姓名'] ?? r['姓名'] ?? '').trim();
}
function researchKey(r) {
  const slug = String(r['題目'] || '').normalize('NFKD').replace(/[\u0300-\u036f]/g, '').toLowerCase()
    .replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 80).replace(/-+$/, '');
  return slug || String(r['\u0000zh']?.['標題'] ?? r['標題'] ?? '').trim();
}
function setDetailHash(key) {
  const h = langHash(curSection, curPageId) + '/' + encodeURIComponent(key);
  if (key && decSeg(location.hash) !== decSeg(h)) history.pushState(null, '', h);
}
/* 換頁後，若網址帶有第三段就開啟該筆；找不到則把網址改回清單頁 */
function openPendingDetail() {
  const key = newsPendingParam;
  if (!key || curSection === 'news') return;
  newsPendingParam = '';
  const card = [...document.querySelectorAll('#list-view [data-key]')].find(c => c.dataset.key === key);
  if (!card) { history.replaceState(null, '', langHash(curSection, curPageId)); return; }
  if (card.dataset.act === 'openFaculty') openFacultyDetail(card.dataset.sec, parseInt(card.dataset.idx, 10), card.dataset.sheet);
  else openResearchModal(parseInt(card.dataset.idx, 10));
}

function goTo(hash) {
  const parts = hash.replace('#','').split('/');
  const sec = parts[0], pg = parts[1];
  if (parts[2]) newsPendingParam = decodeURIComponent(parts[2]);
  const section = SECTIONS.find(s => s.show && s.key === sec);
  if (section && pg) {
    navigateTo(sec, pg);
  }
}

/* ════════════════════════════════════════════════════
   NAV — built dynamically from SECTIONS + getPages
════════════════════════════════════════════════════ */
function buildNav() {
  const menu = document.getElementById('main-menu');
  menu.innerHTML = '';
  { const li=document.createElement('li'); li.dataset.section='home';
    const a=document.createElement('a'); a.href=LANG==='en'?'#en/home':'#home';
    a.textContent=LANG==='en'?'Home':'首頁';
    a.onclick=e=>{e.preventDefault();navigateHome();};
    li.appendChild(a); menu.appendChild(li); }
  SECTIONS.filter(s => s.show).forEach(sec => {
    const li = document.createElement('li');
    li.dataset.section = sec.key;
    const a  = document.createElement('a');
    a.href = '#';
    a.textContent = sec.label;
    a.onclick = async e => {
      e.preventDefault();
      if (!DATA[sec.key] && LOADP[sec.key]) {
        document.getElementById('list-view').innerHTML = `<div class="loading">${t('載入資料中')}</div>`;
        try { await LOADP[sec.key]; } catch(_) {}
        buildNav();
      }
      const pg = getPages(sec.key);
      if (pg.length) navigateTo(sec.key, pg[0].id);
    };
    const ul = document.createElement('ul');
    getPages(sec.key).forEach(p => {
      const sli = document.createElement('li');
      const sa  = document.createElement('a');
      sa.href = '#'; sa.textContent = p.label;
      sa.onclick = e => { e.preventDefault(); navigateTo(sec.key, p.id); };
      sli.appendChild(sa); ul.appendChild(sli);
    });
    li.appendChild(a); li.appendChild(ul);
    menu.appendChild(li);
  });
  menu.querySelectorAll(':scope > li').forEach(li=>li.classList.toggle('active',li.dataset.section===curSection));
  buildMobileNav();   /* 行動版目錄與桌機選單同步重建 */
}

/* ── 行動版抽屜式網頁目錄（與 buildNav 同源資料）── */
function buildMobileNav() {
  const body = document.getElementById('mobile-nav-body');
  if (!body) return;
  body.innerHTML = '';
  { const lb = document.createElement('button');            /* 雙語：抽屜內切換鈕 */
    lb.type = 'button'; lb.className = 'mnav-lang';
    lb.textContent = LANG === 'en' ? '中文版' : 'English';
    lb.onclick = () => document.getElementById('lang-toggle')?.click();
    body.appendChild(lb); }
  { const secDiv=document.createElement('div'); secDiv.className='mnav-sec';
    const btn=document.createElement('button'); btn.type='button'; btn.className='mnav-sec-title';
    btn.textContent=LANG==='en'?'Home':'首頁';
    btn.onclick=()=>{navigateHome();closeMobileNav();};
    secDiv.appendChild(btn);body.appendChild(secDiv); }
  SECTIONS.filter(s => s.show).forEach(sec => {
    const secDiv = document.createElement('div');
    secDiv.className = 'mnav-sec';
    const title = document.createElement('button');
    title.type = 'button';
    title.className = 'mnav-sec-title';
    title.textContent = sec.label;
    title.onclick = async () => {
      if (!DATA[sec.key] && LOADP[sec.key]) { try { await LOADP[sec.key]; } catch (_) {} buildNav(); }
      const pg = getPages(sec.key);
      if (pg.length) { navigateTo(sec.key, pg[0].id); closeMobileNav(); }
    };
    secDiv.appendChild(title);
    const ul = document.createElement('ul');
    ul.className = 'mnav-sub';
    getPages(sec.key).forEach(p => {
      const li = document.createElement('li');
      const a  = document.createElement('a');
      a.href = '#';
      a.textContent = p.label;
      a.onclick = e => { e.preventDefault(); navigateTo(sec.key, p.id); closeMobileNav(); };
      li.appendChild(a); ul.appendChild(li);
    });
    secDiv.appendChild(ul);
    body.appendChild(secDiv);
  });
}

function openMobileNav() {
  const d = document.getElementById('mobile-nav');
  const o = document.getElementById('mobile-nav-overlay');
  const t = document.getElementById('nav-toggle');
  if (!d) return;
  // Native inert keeps every link inside the closed drawer out of keyboard focus and accessibility tree.
  // Do not combine aria-hidden=true with focusable descendants (Freego HM1240400C/HM1240401C).
  d.inert = false;
  d.classList.add('open'); o.classList.add('open');
  if (t) t.setAttribute('aria-expanded', 'true');
  document.body.classList.add('nav-open');
  const c = document.getElementById('mobile-nav-close'); if (c) c.focus();
}
function closeMobileNav() {
  const d = document.getElementById('mobile-nav');
  const o = document.getElementById('mobile-nav-overlay');
  const t = document.getElementById('nav-toggle');
  if (!d) return;
  // Prevent Tab from entering visually hidden drawer links, even during the slide-out.
  const hadDrawerFocus = d.contains(document.activeElement);
  d.inert = true;
  d.classList.remove('open'); o.classList.remove('open');
  if (t) t.setAttribute('aria-expanded', 'false');
  document.body.classList.remove('nav-open');
  // Focus the toggle after unhiding it; useful for keyboard/assistive-tech users.
  if (t && hadDrawerFocus) t.focus();
}
/* 一次性綁定漢堡鈕 / 關閉鈕 / 遮罩 / Esc（靜態元素，載入即可綁定） */
(function initMobileNav() {
  const t = document.getElementById('nav-toggle');
  const c = document.getElementById('mobile-nav-close');
  const o = document.getElementById('mobile-nav-overlay');
  if (t) t.addEventListener('click', openMobileNav);
  if (c) c.addEventListener('click', closeMobileNav);
  if (o) o.addEventListener('click', closeMobileNav);
  document.addEventListener('keydown', e => { if (e.key === 'Escape') closeMobileNav(); });
})();

/* ════════════════════════════════════════════════════
   NAVIGATION
════════════════════════════════════════════════════ */
/* ── Independent landing page: no workbook/schema changes ── */
function homeOpenSection(sectionKey) {
  const sec=SECTIONS.find(s=>s.show&&s.key===sectionKey);
  if (!sec) return;
  const pages=getPages(sectionKey);
  if (pages.length) navigateTo(sectionKey,pages[0].id);
  else if (LOADP[sectionKey]) LOADP[sectionKey].then(()=>{
    const p=getPages(sectionKey)[0];if(p)navigateTo(sectionKey,p.id);
  });
}
function homeDateNumber(v) {
  if (v instanceof Date) return v.getTime();
  if (typeof v==='number') return (v-25569)*86400000;
  const n=Date.parse(String(v||''));return Number.isFinite(n)?n:0;
}
function homeSectionButton(key, label, cls='home-more') {
  return `<button type="button" class="${cls}" data-home-section="${esc(key)}">${esc(label)} <span aria-hidden="true">→</span></button>`;
}
function homeNewsRows() {
  const sheets=DATA.news||{};
  const zh=sheets['公告總庫']||[];
  const en=sheets['英文公告']||[];
  const rows=parseNewsSheet(LANG==='en'?en:zh);
  return rows.sort((a,b)=>homeDateNumber(b.date)-homeDateNumber(a.date));
}
/* 首頁公告專用分類：不修改 news.xlsx，也不影響「所有公告」頁面。 */
const HOME_NEWS_TABS = [
  {key:'全部',zh:'全部公告',en:'All News'},
  {key:'課程訊息',zh:'課程訊息',en:'Courses'},
  {key:'招生',zh:'招生公告',en:'Admissions'},
  {key:'考試',zh:'考試公告',en:'Examinations'},
  {key:'獎學金',zh:'獎學金公告',en:'Scholarships'},
  {key:'計畫',zh:'計畫公告',en:'Projects'},
  {key:'演講',zh:'演講公告',en:'Seminars'},
  {key:'研討會',zh:'研討會公告',en:'Conferences'},
  {key:'高中生專區',zh:'高中生專區',en:'High School'},
  {key:'其他',zh:'其他公告',en:'General'},
];
const HOME_NEWS_PIN_MARKS=new Set(['首頁重要','置頂','公告置頂']);
const HOME_NEWS_SUB_EN={
  '全部':'All','重要公告':'Featured','助教資訊':'Teaching assistants',
  '選課與修課':'Registration & courses','課程異動':'Course changes','其他課務':'Other courses',
  '學士班':'Undergraduate','碩士班':'Master’s','博士班':'Doctoral','其他招生':'Other admissions',
  '學位考試':'Degree examinations','資格考':'Qualifying examinations','其他考試':'Other examinations',
  '獲獎名單':'Recipients','申請資訊':'Applications','其他獎助':'Other scholarships',
  '徵件與申請':'Calls & applications','補助與成果':'Grants & results','其他計畫':'Other projects',
  'Colloquium':'Colloquium','Seminar':'Seminar','專題講座':'Lectures','其他演講':'Other talks',
  '研討會活動':'Conferences & events','徵稿資訊':'Calls for papers','其他研討會':'Other conferences',
  '招生相關':'Admissions','活動資訊':'Events','其他高中生公告':'Other high-school news',
  '行政與場地':'Administration & facilities','徵才招募':'Recruitment',
  '榮譽表揚':'Honors','其他公告':'Other announcements',
};
let homeNewsSelected='全部';
let homeNewsSubSelected='全部';
function homeNewsIsPinned(r){return r.subs.some(s=>HOME_NEWS_PIN_MARKS.has(String(s).trim()));}

/* 舊站公告中大量「其他」沒有次分類；只在首頁用明確標題詞輔助歸類，
   不覆寫 Excel 的官方分類、不影響完整公告頁的資料。 */
const HOME_NEWS_SOURCE_CATS={
  '課程':'課程訊息','課程訊息':'課程訊息','招生':'招生','招生公告':'招生',
  '考試':'考試','考試公告':'考試','獎學金':'獎學金','獎學金公告':'獎學金',
  '計畫':'計畫','計畫公告':'計畫','演講':'演講','演講公告':'演講',
  '研討會':'研討會','研討會公告':'研討會',
  '高中生':'高中生專區','高中生公告':'高中生專區','高中生專區':'高中生專區',
};
const HOME_NEWS_TITLE_CATS=[
  ['獎學金',/(?:獎學金|助學金|獎助學金|獎助金)/i],
  ['招生',/(?:招生|甄試入學|特殊選才|申請入學|考試入學|繁星推薦|入學簡章|入學複試)/i],
  ['考試',/(?:資格考|學位考試|論文口試|口試公告|博士班資格考)/i],
  ['課程訊息',/(?:課程|課表|選課|修課|加退選|停修|停開課|開課|教學助理|TA甄選|學分抵免|暑修|課務)/i],
  ['研討會',/(?:研討會|國際會議|學術會議|conference|workshop)/i],
  ['演講',/(?:演講|學術講座|專題講座|colloquium|seminar)/i],
  ['計畫',/(?:計畫徵件|研究計畫申請|研究計畫徵件|教學實踐研究計畫|計畫補助申請)/i],
  ['高中生專區',/(?:高中生專區|高中生參訪|高中物理營|高中生科學)/i],
];
function homeNewsCategories(r){
  const cats=new Set();
  const original=HOME_NEWS_SOURCE_CATS[String(r.cat||'').trim()];
  if(original)cats.add(original);
  /* 歷史資料允許跨分類（例如「招生＋高中生」、「學位考試＋演講」），
     所以首頁分類筆數可能重疊；保留原來的跨分類行為。 */
  r.subs.forEach(s=>{
    const label=HOME_NEWS_SOURCE_CATS[String(s||'').trim()];
    if(label)cats.add(label);
  });
  /* 官方沒有歸類時，才以明確標題詞歸類舊「其他」公告。 */
  if(!cats.size){
    const title=String(r.title||'');
    const found=HOME_NEWS_TITLE_CATS.find(([,re])=>re.test(title));
    cats.add(found?found[0]:'其他');
  }
  return [...cats];
}
function homeNewsSubCat(r,main){
  const manual=r.subs.find(s=>{
    const v=String(s||'').trim();
    return v && !HOME_NEWS_PIN_MARKS.has(v) && v!==r.cat &&
      HOME_NEWS_SOURCE_CATS[v]!==main;
  });
  if(manual)return String(manual).trim();
  const title=String(r.title||'');
  switch(main){
    case '課程訊息':
      if(/(?:教學助理|助教|TA甄選|TA需求)/i.test(title))return '助教資訊';
      if(/(?:停課|停開|調課|教室異動|課程異動|補課)/i.test(title))return '課程異動';
      if(/(?:選課|修課|加退選|學分|抵免|課表|暑修)/i.test(title))return '選課與修課';
      return '其他課務';
    case '招生':
      if(/(?:博士|PhD|doctoral)/i.test(title))return '博士班';
      if(/(?:碩士|研究所|master)/i.test(title))return '碩士班';
      if(/(?:學士|大學部|高中|特殊選才|申請入學|繁星)/i.test(title))return '學士班';
      return '其他招生';
    case '考試':
      if(/(?:資格考|qualifying)/i.test(title))return '資格考';
      if(/(?:學位考試|口試|thesis defense)/i.test(title))return '學位考試';
      return '其他考試';
    case '獎學金':
      if(/(?:獲獎|得獎|錄取名單|獲選|核定名單)/i.test(title))return '獲獎名單';
      if(/(?:申請|截止|受理|徵選)/i.test(title))return '申請資訊';
      return '其他獎助';
    case '計畫':
      if(/(?:申請|徵件|受理|截止|徵求)/i.test(title))return '徵件與申請';
      if(/(?:補助|成果|獲獎|核定)/i.test(title))return '補助與成果';
      return '其他計畫';
    case '演講':
      if(/colloquium/i.test(title))return 'Colloquium';
      if(/seminar/i.test(title))return 'Seminar';
      if(/(?:講座|演講|專題)/i.test(title))return '專題講座';
      return '其他演講';
    case '研討會':
      if(/(?:徵稿|投稿|call for paper)/i.test(title))return '徵稿資訊';
      if(/(?:研討會|conference|workshop|論壇)/i.test(title))return '研討會活動';
      return '其他研討會';
    case '高中生專區':
      if(/(?:招生|入學|科學班)/i.test(title))return '招生相關';
      if(/(?:活動|參訪|營隊|競賽)/i.test(title))return '活動資訊';
      return '其他高中生公告';
    default:
      if(/(?:徵才|招聘|徵聘|招募|誠徵|徵求.*助理|徵人)/i.test(title))return '徵才招募';
      if(/(?:恭賀|榮獲|得獎|獲獎|表揚|傑出)/i.test(title))return '榮譽表揚';
      if(/(?:公告|通知|停水|停電|維修|施工|清潔|消毒|借用|通訊錄|失物|場地|教室|館舍|辦公室)/i.test(title))return '行政與場地';
      if(/(?:活動|報名|參訪|展覽|競賽|工作坊)/i.test(title))return '活動資訊';
      return '其他公告';
  }
}
function homeNewsLinkHTML(r,pinned){
  return `<li class="home-tab-news-row${pinned?' is-pinned':''}">
    <button type="button" class="home-tab-news-title" data-home-news="${esc(r.wpid)}">${esc(r.title)}</button>
    <time class="home-tab-news-date">${esc(newsFmtDate(r.date))}</time>
  </li>`;
}
/* 次分類僅用於首頁，不需修改 index.html / 全部公告頁樣式。 */
function homeNewsEnsureStyles(){
  if(document.getElementById('home-news-subcategory-style'))return;
  const style=document.createElement('style');
  style.id='home-news-subcategory-style';
  style.textContent=`
    .home-news-subcats{display:flex;flex-wrap:wrap;align-items:center;gap:8px;margin:12px 0 14px;padding:4px 0 6px}
    .home-news-subcats[hidden]{display:none!important}
    .home-news-sub-label{color:#456477;font-size:.86rem;font-weight:700;margin-right:2px}
    .home-news-subbtn{appearance:none;cursor:pointer;border:1px solid #cedfe7;background:#fff;
      border-radius:20px;color:#38576a;padding:6px 13px;font:inherit;font-size:.82rem;line-height:1.4}
    .home-news-subbtn:hover,.home-news-subbtn:focus-visible{border-color:#07899a;color:#087f90}
    .home-news-subbtn.active{background:#07899a;color:#fff;border-color:#07899a;font-weight:700}
    .home-news-subcount{margin-left:5px;font-size:.76em;opacity:.8}
    @media(max-width:640px){.home-news-subcats{gap:6px}.home-news-subbtn{padding:5px 10px;font-size:.79rem}}
  `;
  document.head.appendChild(style);
}
async function homeFillNews(){
  const tabs=document.getElementById('home-news-tabs');
  const subtabs=document.getElementById('home-news-subcats');
  const list=document.getElementById('home-news-list');
  const more=document.getElementById('home-news-more');
  if(!tabs||!subtabs||!list)return;
  try{
    if(LOADP.news)await LOADP.news;
    if(curSection!=='home'||!list.isConnected)return;
    const entries=homeNewsRows().map(r=>{
      const homeCats=homeNewsCategories(r);
      const homeSubs={};
      homeCats.forEach(main=>{homeSubs[main]=homeNewsSubCat(r,main);});
      return {...r,homeCats,homeSubs};
    });
    const en=LANG==='en';
    if(!HOME_NEWS_TABS.some(tab=>tab.key===homeNewsSelected))homeNewsSelected='全部';
    const countByMain={};
    HOME_NEWS_TABS.forEach(tab=>{countByMain[tab.key]=tab.key==='全部'?entries.length:entries.filter(r=>r.homeCats.includes(tab.key)).length;});
    const render=()=>{
      const selected=HOME_NEWS_TABS.find(tab=>tab.key===homeNewsSelected)||HOME_NEWS_TABS[0];
      tabs.innerHTML=HOME_NEWS_TABS.map(tab=>
        `<button type="button" class="home-tab-news-tab${tab.key===homeNewsSelected?' active':''}" role="tab" aria-selected="${tab.key===homeNewsSelected}" data-home-news-tab="${esc(tab.key)}">${en?tab.en:tab.zh}<span class="home-tab-count">${countByMain[tab.key]}</span></button>`
      ).join('');
      const group=selected.key==='全部'?entries:entries.filter(r=>r.homeCats.includes(selected.key));
      if(selected.key==='全部'){
        homeNewsSubSelected='全部';
        subtabs.hidden=true;
        subtabs.innerHTML='';
      }else{
        const counts={};
        group.forEach(r=>{counts[r.homeSubs[selected.key]]=(counts[r.homeSubs[selected.key]]||0)+1;});
        const names=Object.keys(counts).sort((a,b)=>counts[b]-counts[a]||a.localeCompare(b,'zh-Hant'));
        if(homeNewsSubSelected!=='全部'&&!names.includes(homeNewsSubSelected))homeNewsSubSelected='全部';
        subtabs.hidden=false;
        subtabs.innerHTML=`<span class="home-news-sub-label">${en?'Topics':'次分類'}</span>`+
          ['全部',...names].map(name=>{
            const count=name==='全部'?group.length:counts[name];
            const label=en?(HOME_NEWS_SUB_EN[name]||name):name;
            return `<button type="button" class="home-news-subbtn${name===homeNewsSubSelected?' active':''}" aria-pressed="${name===homeNewsSubSelected}" data-home-news-sub="${esc(name)}">${esc(label)}<span class="home-news-subcount">${count}</span></button>`;
          }).join('');
        subtabs.querySelectorAll('[data-home-news-sub]').forEach(btn=>btn.addEventListener('click',()=>{
          homeNewsSubSelected=btn.dataset.homeNewsSub;render();
        }));
      }
      const shown=homeNewsSubSelected==='全部'?group:group.filter(r=>r.homeSubs[selected.key]===homeNewsSubSelected);
      const pinned=selected.key==='全部'?shown.filter(homeNewsIsPinned):[];
      const normal=selected.key==='全部'?shown.filter(r=>!homeNewsIsPinned(r)):shown;
      list.innerHTML=(pinned.map(r=>homeNewsLinkHTML(r,true)).join('')+
        normal.slice(0,15).map(r=>homeNewsLinkHTML(r,false)).join(''))||
        `<li class="home-empty">${en?'No announcements in this category.':'這個分類目前沒有公告。'}</li>`;
      tabs.querySelectorAll('[data-home-news-tab]').forEach(btn=>btn.addEventListener('click',()=>{
        homeNewsSelected=btn.dataset.homeNewsTab;
        homeNewsSubSelected='全部';render();
      }));
      list.querySelectorAll('[data-home-news]').forEach(btn=>btn.addEventListener('click',async()=>{
        const sec=SECTIONS.find(s=>s.key==='news'&&s.show);if(!sec)return;
        const pages=getPages('news');if(!pages.length)return;
        newsPendingParam=btn.dataset.homeNews;
        await navigateTo('news',pages[0].id);
      }));
    };
    render();
    /* 「所有公告」專供完整清單瀏覽，不帶入首頁分類篩選。 */
    if(more)more.onclick=async()=>{
      const pages=getPages('news');if(!pages.length)return;
      newsPendingParam='';
      await navigateTo('news',pages[0].id);
    };
  }catch(e){
    if(list.isConnected)list.innerHTML='<li class="home-empty">公告資料無法載入，請確認 news.xlsx 是否存在。</li>';
    console.warn('Home announcements:',e);
  }
}

async function homeFillResearch() {
  const target=document.getElementById('home-research-grid');
  if(!target)return;
  try {
    if(LOADP.research)await LOADP.research;
    if(curSection!=='home'||!target.isConnected)return;
    const rows=(DATA.research?.['研究成果']||[]).filter(r=>String(r['標題']||r['題目']||'').trim()).slice(0,6);
    target.innerHTML=rows.length?rows.map(r=>{
      const t=LANG==='en'?(r['題目']||r['標題']):(r['標題']||r['題目']);
      return `<article class="home-paper">
        <div class="home-paper-accent"></div>
        <div class="home-paper-inner"><div class="home-paper-journal">${esc(r['期刊']||'RESEARCH HIGHLIGHTS')}</div>
        <h3>${esc(t)}</h3>
        <p>${esc(String(r['作者']||'').slice(0,160))}</p>
        ${r['網頁連結']&&/^https?:\/\//i.test(String(r['網頁連結']))?`<a href="${esc(r['網頁連結'])}" target="_blank" rel="noopener noreferrer">${LANG==='en'?'Read publication':'查看研究論文'} →</a>`:''}
        </div></article>`;
    }).join(''):'<p class="home-empty">目前沒有研究成果資料。</p>';
  } catch(e){if(target.isConnected)target.innerHTML='<p class="home-empty">研究資料讀取失敗。</p>';console.warn('Home research:',e);}
}
/* 無障礙：無子頁籤時保留隱藏的 div；有子頁籤時才建立真正的 nav。
   避免 JavaScript 停用或停留首頁時，頁面出現空白的導覽地標。 */
function updateSubNav(pages, activePageId) {
  const prev = document.getElementById('sub-nav');
  if (!prev) return;
  if (!pages || !pages.length) {
    if (prev.tagName.toLowerCase() === 'nav') {
      const placeholder = document.createElement('div');
      placeholder.id = 'sub-nav';
      placeholder.hidden = true;
      prev.replaceWith(placeholder);
    } else {
      prev.replaceChildren();
      prev.hidden = true;
    }
    return;
  }
  let nav = prev;
  if (prev.tagName.toLowerCase() !== 'nav') {
    nav = document.createElement('nav');
    nav.id = 'sub-nav';
    prev.replaceWith(nav);
  }
  nav.hidden = false;
  nav.setAttribute('aria-label', LANG === 'en' ? 'Section pages' : '子頁籤');
  nav.replaceChildren();
  pages.forEach(p => {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.textContent = p.label;
    btn.classList.toggle('active', p.id === activePageId);
    if (p.id === activePageId) btn.setAttribute('aria-current', 'page');
    btn.onclick = () => navigateTo(curSection, p.id);
    nav.appendChild(btn);
  });
}

function navigateHome() {
  homeNewsEnsureStyles();
  activeFacultyDetail=null;
  curSection='home';curPageId='';
  document.body.classList.add('show-home');
  document.getElementById('detail-view').style.display='none';
  document.getElementById('list-view').style.display='';
  document.querySelectorAll('#main-menu > li').forEach(li=>li.classList.toggle('active',li.dataset.section==='home'));
  const en=LANG==='en';
  document.title=(en?'Home':'首頁')+(en?TITLE_SUFFIX.en:TITLE_SUFFIX.zh);
  document.getElementById('hero-title').textContent=en?'Department of Physics':'國立中央大學物理學系';
  document.getElementById('hero-sub').textContent=en?'National Central University':'Department of Physics · National Central University';
  document.getElementById('hero-bg').style.backgroundImage='';
  document.getElementById('breadcrumb').hidden=true;
  updateSubNav([]);
  const menu=[
    ['faculty',en?'Faculty':'系所師資','♙'],
    ['intro',en?'About us':'認識物理系','◈'],
    ['alumni',en?'Alumni':'系友專區','◎'],
    ['highschool',en?'Admissions':'招生資訊','✦'],
    ['student',en?'Students':'學生專區','▤'],
    ['research',en?'Research':'研究成果','⚛'],
  ].filter(([key])=>SECTIONS.some(s=>s.key===key&&s.show));
  const quick=menu.map(([key,title,icon])=>`<button class="home-portal" type="button" data-home-section="${key}"><span class="home-portal-icon">${icon}</span><span>${esc(title)}</span><b aria-hidden="true">›</b></button>`).join('');
  document.getElementById('list-view').innerHTML=`
    <div class="home-legacy-banner" role="img" aria-label="${en?'NCU Department of Physics':'國立中央大學物理學系'}">
      <div class="home-banner-inner"><span class="home-banner-kicker">NATIONAL CENTRAL UNIVERSITY</span>
      <h2>${en?'Department of Physics':'國立中央大學物理學系'}</h2>
      <div class="home-banner-line"></div><p>Department of Physics, National Central University</p></div>
    </div>
    <div class="home-portal-row" aria-label="${en?'Quick links':'系所快速入口'}">${quick}</div>
    <section class="home-legacy-section home-tabbed-news" aria-label="${en?'Announcements':'首頁公告'}">
      <div class="home-heading"><div><span>ANNOUNCEMENTS</span><h2>${en?'Announcements':'系所公告'}</h2></div></div>
      <div class="home-tab-news-tabs" id="home-news-tabs" role="tablist" aria-label="${en?'Announcement categories':'公告分類'}"></div>
      <div class="home-news-subcats" id="home-news-subcats" role="group" aria-label="${en?'Announcement topics':'公告次分類'}" hidden></div>
      <ul class="home-tab-news-list" id="home-news-list"><li class="home-empty">${en?'Loading news…':'正在讀取公告…'}</li></ul>
      <button type="button" id="home-news-more" class="home-tab-news-more">${en?'View all announcements':'查看更多公告'}</button>
    </section>
    <section class="home-legacy-section">
      <div class="home-heading"><div><span>RESEARCH HIGHLIGHTS</span><h2>${en?'Research Highlights':'研究成果'}</h2></div>${homeSectionButton('research',en?'More Research':'更多研究成果')}</div>
      <div id="home-research-grid" class="home-research-grid"><p class="home-empty">${en?'Loading research…':'正在讀取研究成果…'}</p></div>
    </section>
    <section class="home-legacy-section home-bottom-links"><div class="home-heading"><div><span>EXPLORE</span><h2>${en?'Explore Our Department':'探索物理學系'}</h2></div></div><div class="home-bottom-row">
      ${homeSectionButton('faculty',en?'Faculty':'系所師資','home-bottom-btn')}
      ${homeSectionButton('intro',en?'About Us':'系所簡介','home-bottom-btn')}
      ${homeSectionButton('alumni',en?'Alumni':'系友專區','home-bottom-btn')}
    </div></section>`;
  document.querySelectorAll('[data-home-section]').forEach(el=>el.addEventListener('click',()=>homeOpenSection(el.dataset.homeSection)));
  const hash=en?'#en/home':'#home';
  if(location.hash!==hash)history.replaceState(null,'',hash);
  homeFillResearch();homeFillNews();
}

async function navigateTo(sectionKey, pageId) {
  document.body.classList.remove('show-home');
  activeFacultyDetail = null;  /* 一般換頁應離開教師詳細頁 */
  document.getElementById('detail-view').style.display = 'none';
  document.getElementById('list-view').style.display   = '';

  /* 該分區資料尚在背景載入 → 顯示載入動畫並等待 */
  if (!DATA[sectionKey] && LOADP[sectionKey]) {
    document.getElementById('list-view').innerHTML = `<div class="loading">${t('載入資料中')}</div>`;
    try { await LOADP[sectionKey]; } catch(_) {}
  }

  curSection = sectionKey; curPageId = pageId;
  document.getElementById('breadcrumb').hidden=false;

  document.querySelectorAll('#main-menu > li')
    .forEach(li => li.classList.toggle('active', li.dataset.section === sectionKey));

  const pages = getPages(sectionKey);
  const page  = pages.find(p => p.id === pageId);
  if (!page) return;

  document.getElementById('hero-title').textContent = page.cfg['頁首大標題'] || page.label;
  document.getElementById('hero-sub').textContent   = page.cfg['頁首副標題'] || '';
  const bg = page.cfg['頁首圖URL'] || '';
  document.getElementById('hero-bg').style.backgroundImage = bg ? `url('${esc(bg)}')` : '';
  document.getElementById('bc-sec').textContent  = SECTIONS.find(s => s.key === sectionKey)?.label || sectionKey;
  document.getElementById('bc-page').textContent = page.label;
  /* 無障礙：SPA 換頁時更新分頁標題，利於螢幕報讀器與檢測工具辨識當前頁面 */
  document.title = page.label + (LANG === 'en' ? TITLE_SUFFIX.en : TITLE_SUFFIX.zh);

  updateSubNav(pages, pageId);

  /* Update URL hash */
  const newHash = langHash(sectionKey, pageId) + (newsPendingParam ? '/' + encodeURIComponent(newsPendingParam) : '');
  if (decSeg(location.hash) !== decSeg(newHash)) history.pushState(null, '', newHash);

  renderPage(sectionKey, page);
}

/* ════════════════════════════════════════════════════
   PAGE DISPATCHER  (single switch, no patches)
════════════════════════════════════════════════════ */
function renderPage(sectionKey, page) {
  const area      = document.getElementById('list-view');
  area.innerHTML  = '<div class="loading">載入中</div>';
  const sheets    = DATA[sectionKey];
  const layout    = page.cfg['版面類型']   || '';
  const sheetName = page.cfg['資料工作頁'] || '';
  const desc      = page.cfg['說明文字']   || '';

  setTimeout(() => {
    try {
      switch (layout) {
        case 'timeline':       renderTimeline(area, sheets, sheetName, desc);      break;
        case 'text':           renderText(area, desc);                             break;
        case 'cards':          renderChairCards(area, sheets, sheetName, page);    break;
        case 'table':          renderCompetency(area, sheets, sheetName, desc);    break;
        case 'links':          renderRegulations(area, sheets, sheetName, page);   break;
        case 'events':         renderActivities(area, sheets, sheetName);          break;
        case 'faculty':        renderFaculty(area, sheets, sheetName, sectionKey, page); break;
        case 'staff':          renderStaff(area, sheets, sheetName);               break;
        case 'assistant':      renderAssistant(area, sheets, sheetName);           break;
        case 'phd':            renderPhd(area, sheets, sheetName);                 break;
        case 'research':       renderResearch(area, sheets, sheetName);            break;
        case 'lab':            renderLab(area, sheets, sheetName);                 break;
        case 'awards':         renderAwards(area, sheets, sheetName);              break;
        case 'visitors':       renderVisitors(area, sheets, sheetName);            break;
        case 'course_ug':      renderCourseUG(area, sheets, sheetName);            break;
        case 'course_pg':      renderCoursePG(area, sheets, sheetName);            break;
        case 'annualmeeting':  renderAnnualMeeting(area, sheets);                  break;
        case 'scholarship':    renderScholarship(area, sheets, sheetName);         break;
        case 'space':          renderSpaces(area, sheets, sheetName);              break;
        case 'student_awards': renderStudentAwards(area, sheets, sheetName);       break;
        case 'theses':         renderTheses(area, sheets, sheetName);              break;
        case 'travel':         renderStudentTravel(area, sheets, sheetName);       break;
        case 'program':        renderPrograms(area, sheets, sheetName);            break;
        case 'journal':        renderJournals(area, sheets, sheetName);            break;
        case 'emi':            renderEmi(area, sheets, sheetName);                 break;
        case 'portal':         renderPortal(area, sheets, sheetName);              break;
        case 'linkcards':      renderLinkCards(area, sheets, sheetName, page);     break;
        case 'newslist':       renderNewsListPage(area, sheets, sheetName, page);  break;
        case 'news':           renderNews(area, sheets, sheetName);                break;
        default:
          if (sheetName && sheets[sheetName]) renderGenericTable(area, sheets, sheetName);
          else renderText(area, desc);
      }
      physicsResources(area,layout,sectionKey,page);
      openPendingDetail();   /* 清單畫好後，網址帶有第三段就開啟該筆 */
    } catch(e) {
      area.innerHTML = `<div class="error-msg">⚠ 頁面載入失敗：${esc(e.message)}</div>`;
    }
  }, 0);
}

/* ════════════════════════════════════════════════════
   RENDERERS
════════════════════════════════════════════════════ */

function renderTimeline(area, sheets, sheetName, desc) {
  const data = sheetDataRows(sheets[sheetName] || [], ['類型','時期']);
  const eras = [], events = [];
  /* 雙語：本表表頭不在第 1 列（橫幅型），列鍵為 __EMPTY_x，通用覆蓋搆不到；
     改經 sheetDataRows 的欄名映射讀「欄名_en」，空值回退中文 */
  const G = (r, c) => { if (LANG === 'en') { const v = String(data.at(r, c + '_en') ?? '').trim(); if (v) return v; }
    return String(data.at(r, c)).trim(); };
  data.rows.forEach(r => {
    const type = String(data.at(r,'類型')).trim();
    const rec = {
      era:   String(data.at(r,'時期')).trim() || '1',
      year:  G(r,'年份'),
      title: G(r,'標題'),
      sub:   G(r,'副標題'),
      body:  G(r,'內文'),
    };
    if (type === 'era') eras.push(rec);
    else if (type === 'event') events.push(rec);
  });

  const eraColor = { '1':'var(--gold)', '2':'var(--blue)', '3':'#1d9e75' };
  const eraIcon  = { '1':'🌱', '2':'🚀', '3':'⚛' };

  let html = `<h2 class="section-heading">${t('歷史沿革')}</h2>`;

  /* 依時期分組：左側該時期的事件群 + 右側該時期卡片，同列對齊 */
  const eraList = eras.length ? eras : [...new Set(events.map(e=>e.era))].sort().map(era=>({era,title:'',sub:'',body:''}));

  html += '<div class="tl-grid">';
  eraList.forEach(e => {
    const color = eraColor[e.era] || 'var(--gold)';
    const evs = events.filter(ev => ev.era === e.era);

    /* 左欄：此時期的時間節點群 */
    html += '<div class="tlg-left">';
    evs.forEach(it => {
      html += `<div class="tlv-item">`
        + `<div class="tlv-marker"><span class="tlv-dot" style="background:${color}"></span></div>`
        + `<div class="tlv-content">`
        + `<div class="tlv-year" style="color:${color}">${esc(it.year)}</div>`
        + `<div class="tlv-title">${esc(it.title)}</div>`
        + (it.body ? `<div class="tlv-note">${esc(it.body)}</div>` : '')
        + `</div></div>`;
    });
    html += '</div>';

    /* 右欄：此時期卡片 */
    html += `<div class="tlg-right"><div class="tl-era" style="border-left:4px solid ${color}">`
      + `<div class="tl-era-head"><span class="tl-era-icon">${esc(eraIcon[e.era]||'')}</span>`
      + `<span class="tl-era-title">${esc(e.title)}</span>`
      + (e.sub ? `<span class="tl-era-sub">${esc(e.sub)}</span>` : '')
      + `</div>`;
    if (e.body) {
      html += '<div class="text-content tl-era-body">';
      e.body.split('\n\n').forEach(p => { if (p.trim()) html += `<p>${esc(p.trim())}</p>`; });
      html += '</div>';
    }
    html += '</div></div>';
  });
  html += '</div>';

  /* 相容：無 era 段落且有說明文字時，附在末尾 */
  if (!eras.length && desc) {
    html += '<div class="text-content" style="margin-top:24px">';
    desc.split('\n\n').forEach(p => { if (p.trim()) html += `<p>${esc(p.trim())}</p>`; });
    html += '</div>';
  }

  area.innerHTML = html;
}

function renderText(area, desc) {
  if (!desc) { area.innerHTML = `<p style="color:var(--muted)">${t('（此頁面暫無內容）')}</p>`; return; }
  let html = '<div class="text-content">';
  desc.split('\n\n').forEach(p => { if (p.trim()) html += `<p>${esc(p.trim())}</p>`; });
  area.innerHTML = html + '</div>';
}

function renderChairCards(area, sheets, sheetName, page) {
  const rows = sheets[sheetName] || [];
  let html = `<h2 class="section-heading">${esc(page.cfg['頁首大標題']||'')} <span class="section-count">${rows.length}${t(' 位')}</span></h2><div class="chair-grid">`;
  rows.forEach(r => {
    const photo = r['照片URL'] || '';
    const tags  = (r['專長']||'').split(/[,，]/).map(s=>s.trim()).filter(Boolean);
    html += '<div class="chair-card"><div class="chair-photo-wrap">';
    if (photo) {
      html += `<img loading="lazy" decoding="async" src="${esc(photo)}" alt="${esc(r['姓名']||'')}" data-onerr="hideflex">`;
      html += '<div class="chair-no-photo" style="display:none">👤</div>';
    } else { html += '<div class="chair-no-photo">👤</div>'; }
    html += `</div><div class="chair-body"><h3>${esc(r['姓名']||'')}</h3>`;
    html += `<div class="chair-dates">📅 ${esc(r['服務起']||'')} — ${esc(r['服務迄']||'')}</div>`;
    if (r['最高學歷']) html += `<div class="chair-edu">🎓 ${esc(r['最高學歷'])}</div>`;
    if (tags.length) html += '<div class="chair-tags">' + tags.map(t=>`<span class="chair-tag">${esc(t)}</span>`).join('') + '</div>';
    html += '</div></div>';
  });
  area.innerHTML = html + '</div>';
}

function renderFaculty(area, sheets, sheetName, sectionKey, page) {
  const rows = sheets[sheetName] || [];
  /* 選用篩選：頁面設定『篩選』欄，格式「欄名=值」（例：在職狀態=退休）。
     空白＝不篩選。用於把多個分頁共用同一張工作頁（如專任/退休共用「師資」）。 */
  const spec = (page && page.cfg && page.cfg['篩選']) ? String(page.cfg['篩選']).trim() : '';
  let fcol = '', fval = '';
  if (spec.includes('=')) { const i = spec.indexOf('='); fcol = spec.slice(0, i).trim(); fval = spec.slice(i + 1).trim(); }
  /* 保留原始列索引（idx）——詳情頁靠它回查整張工作頁，篩選後不可重新編號 */
  const visible = [];
  rows.forEach((r, idx) => {
    if (fcol && String(r[fcol] ?? '').trim() !== fval) return;
    if (!rowEnabled(r)) return;
    visible.push({ r, idx });
  });
  const heading = (page && page.label) || sheetName;
  // 師資版面的所有卡片（含退休、訪問、兼任、合聘、博士後）皆可開啟詳細資料。
  const detailable = sectionKey === 'faculty';
  let html = `<h2 class="section-heading">${esc(heading)} <span class="section-count">${visible.length}${LANG === 'en' ? ' People' : ' 位'}</span></h2><div class="faculty-grid">`;
  visible.forEach(({ r, idx }) => {
    const photo = r['照片URL'] || '';
    // 僅指定外部個人網站的教師使用直接跳轉；其他教師維持站內個人詳細頁。
    const directWebsite = String(r['個人網站URL'] || '').trim();
    const externalWebsite = /^https:\/\/[^\s]+$/i.test(directWebsite) ? directWebsite : '';
    const detailAttrs = externalWebsite
      ? ` role="link" tabindex="0" aria-label="${LANG==='en'?'Open website of ':'開啟個人網站：'}${esc(r['姓名']||'')}" data-act="openFacultyWebsite" data-website="${esc(externalWebsite)}"`
      : detailable
      ? ` role="button" tabindex="0" aria-label="${LANG==='en'?`Details of ${esc(r['姓名']||'')}`:`${esc(r['姓名']||'')} 詳細資料`}" data-act="openFaculty" data-key="${esc(facultyKey(r))}" data-sec="${esc(sectionKey)}" data-idx="${idx}" data-sheet="${esc(sheetName)}"`
      : '';
    html += `<div class="faculty-card${detailable ? '' : ' faculty-card-static'}"${detailAttrs}>`;
    if (photo) {
      html += `<img class="fc-photo" loading="lazy" decoding="async" src="${esc(photo)}" alt="${esc(r['姓名']||'')}" data-onerr="hideflex">`;
      html += '<div class="fc-no-photo" style="display:none">👤</div>';
    } else { html += '<div class="fc-no-photo">👤</div>'; }
    html += `<div class="fc-info"><h3>${esc(r['姓名']||'')}</h3><div class="fc-title">${esc(r['職稱']||'')}</div>`;
    const areaLine = (r['研究領域 Research area']||'').split('\n')[0];
    if (areaLine) html += `<div class="fc-area">${esc(areaLine)}</div>`;
    if (r['Email']) html += `<div class="fc-email">${emailSpan(r['Email'])}</div>`;
    html += '</div></div>';
  });
  area.innerHTML = html + '</div>';
}

function openFacultyDetail(sectionKey, idx, sheetName) {
  returnState = { sectionKey, pageId: curPageId };
  const sheets = DATA[sectionKey];
  const r      = (sheets[sheetName]||[])[idx];
  if (!r) return;
  activeFacultyDetail = { sectionKey, pageId: curPageId, sheetName, idx, key: facultyKey(r) };
  setDetailHash(activeFacultyDetail.key);
  const name   = r['姓名']  || '';
  const title  = r['職稱']  || '';
  const photo  = r['照片URL'] || '';
  /* 英文模式 overlayRows() 會把師資的「姓名」替換成「姓名_en」，
     但研究計畫／著作工作表仍使用原始中文姓名作為關聯鍵。
     以保留的原始姓名配對，顯示名稱則仍遵循目前的語言。 */
  const matchName = String(r['\u0000zh']?.['姓名'] ?? r['姓名'] ?? '').trim();
  const samePerson = p => String(p['\u0000zh']?.['姓名'] ?? p['姓名'] ?? '').trim() === matchName;
  const pubs   = (sheets['研究著作'] || []).filter(samePerson);
  const projs  = (sheets['研究計畫'] || []).filter(samePerson);
  // 國科會連結：僅接受已填入的官方 HTTPS URL。沒有連結時保留原研究清單。
  const nstcUrl = raw => {
    try {
      const u = new URL(String(raw || '').trim());
      return u.protocol === 'https:' && ['arspb.nstc.gov.tw', 'wrs.nstc.gov.tw'].includes(u.hostname) ? u.href : '';
    } catch (_) { return ''; }
  };
  const projectUrl = nstcUrl(r['研究計畫URL']);
  const publicationUrl = nstcUrl(r['研究著作URL']);
  const externalLabel = LANG === 'en' ? 'Open NSTC website ↗' : '開啟國科會網站 ↗';
  const tabName = (zh, en) => LANG === 'en' ? en : zh;
  const projectsTab = projectUrl
    ? `<a class="fd-tab-btn" href="${esc(projectUrl)}" target="_blank" rel="noopener noreferrer" aria-label="${tabName('研究計畫（開啟國科會網站）','Research Projects (opens NSTC website)')}">${tabName('研究計畫','Research Projects')} ↗</a>`
    : `<button class="fd-tab-btn active" data-act="switchFdTab" data-tab="fd-projs">${t('研究計畫')} (${projs.length})</button>`;
  const pubsTab = publicationUrl
    ? `<a class="fd-tab-btn" href="${esc(publicationUrl)}" target="_blank" rel="noopener noreferrer" aria-label="${tabName('研究著作（開啟國科會網站）','Research Publications (opens NSTC website)')}">${tabName('研究著作','Research Publications')} ↗</a>`
    : `<button class="fd-tab-btn${projectUrl ? ' active' : ''}" data-act="switchFdTab" data-tab="fd-pubs">${t('研究著作')} (${pubs.length})</button>`;

  const fdLabel = (zh, en) => LANG === 'en' ? en : zh;
  const hasResearchLinks = !!(projectUrl || publicationUrl || projs.length || pubs.length);
  const labRaw = (LANG === 'en' && r['實驗室 Laboratory_en']) || r['實驗室 Laboratory'] || r['實驗室'] || '';
  const positionText = LANG === 'en' ? (r['現職 Position_en'] || r['現職 Position'] || '') : (r['現職 Position'] || '');
  const isChen = r['Email'] === 'asperchen@phy.ncu.edu.tw';
  const labURL = (labRaw.match(/https?:\/\/[^\s\n]+/)||[])[0] || (isChen ? 'https://ppslab1.webnode.tw/' : '');
  const labName= labRaw.replace(/\n?https?:\/\/[^\s\n]+/g,'').trim();

  document.getElementById('detail-view').innerHTML = `
<button class="fd-back" data-act="closeFaculty">${t('← 返回列表')}</button>
<div class="fd-layout">
  <div class="fd-sidebar">
    ${photo
      ? `<img class="fd-photo" src="${esc(photo)}" alt="${esc(name)}" data-onerr="hideflex"><div class="fd-no-photo" style="display:none">👤</div>`
      : '<div class="fd-no-photo">👤</div>'}
    <div class="fd-contact">
      ${isChen ? '<a href="files/guide/chen.html" target="_blank" rel="noopener">'+fdLabel('所有部落格文章','Research blog')+' ↗</a>' : ''}
      ${r['辦公室']     ? `<div>🏢 ${t('辦公室')}：${esc(r['辦公室'])}</div>`       : ''}
      ${r['研究室電話'] ? `<div>📞 ${t('研究室')}：${esc(r['研究室電話'])}</div>`   : ''}
      ${/^S\d+-\d/.test(String(r['實驗室'] || '').trim()) ? `<div>🔬 ${fdLabel('實驗室位置','Lab room')}：${esc(r['實驗室'])}</div>` : ''}
      ${r['實驗室電話'] ? `<div>📞 ${fdLabel('實驗室電話','Lab phone')}：${esc(r['實驗室電話'])}</div>`   : ''}
      ${r['Email']      ? `<div>${emailSpan(r['Email'])}</div>` : ''}
    </div>
  </div>
  <div class="fd-main">
    <h1>${esc(name)}</h1><div class="fd-rank">${esc(title)}</div>
    <hr class="fd-divider">
    ${(labName||labURL) ? `<div class="fd-section"><h3>${fdLabel('實驗室 Laboratory', 'Laboratory')}</h3><p>${esc(labName)}${labURL?` <a href="${esc(labURL)}" target="_blank" rel="noopener noreferrer">${esc(labURL)}</a>`:''}</p></div>` : ''}
    ${positionText         ? `<div class="fd-section"><h3>${fdLabel('現職 Position', 'Current Position')}</h3>${toBullets(positionText)}</div>`                   : ''}
    ${r['學歷 Education']         ? `<div class="fd-section"><h3>${fdLabel('學歷 Education', 'Education')}</h3>${toBullets(r['學歷 Education'])}</div>`                   : ''}
    ${r['經歷 Experience']        ? `<div class="fd-section"><h3>${fdLabel('經歷 Experience', 'Experience')}</h3>${toBullets(r['經歷 Experience'])}</div>`                  : ''}
    ${r['學術榮譽 Academic honor'] ? `<div class="fd-section"><h3>${fdLabel('學術榮譽 Academic honor', 'Academic Honors')}</h3>${toBullets(r['學術榮譽 Academic honor'])}</div>` : ''}
    ${r['研究領域 Research area']  ? `<div class="fd-section"><h3>${fdLabel('研究領域 Research area', 'Research Areas')}</h3>${toBullets(r['研究領域 Research area'])}</div>`   : ''}
    ${hasResearchLinks ? `<div class="fd-tabs">${projectsTab}${pubsTab}</div>` : ''}
    <div id="fd-projs" style="display:${hasResearchLinks && !projectUrl ? 'block' : 'none'}">
      ${projs.length
        ? `<table class="proj-table"><thead><tr><th>${t('計畫年度')}</th><th>${t('計畫名稱')}</th><th>${t('執行起迄')}</th></tr></thead><tbody>`
          + projs.map(p=>`<tr><td>${esc(String(p['計畫年度']||''))}</td><td>${esc(p['計畫名稱']||'')}</td><td>${esc(p['執行起迄']||'')}</td></tr>`).join('')
          + '</tbody></table>'
        : `<p style="color:var(--muted);font-size:.9rem">${t('暫無研究計畫資料')}</p>`}
    </div>
    <div id="fd-pubs" style="display:${projectUrl && !publicationUrl ? 'block' : 'none'}">
      ${pubs.length
        ? pubs.map(p=>`<div class="pub-item"><div class="pub-title">${esc(p['論文標題']||'')}</div><div class="pub-meta">${esc(p['出版期刊']||'')}${p['出版年度']?' · '+esc(String(p['出版年度']).replace('.0','')):''}</div></div>`).join('')
        : `<p style="color:var(--muted);font-size:.9rem">${t('暫無著作資料')}</p>`}
    </div>
  </div>
</div>`;
  document.getElementById('list-view').style.display   = 'none';
  document.getElementById('detail-view').style.display = 'block';
  window.scrollTo(0,0);
  document.getElementById('hero-title').textContent = name;
  document.getElementById('hero-sub').textContent   = title;
  document.getElementById('bc-page').textContent    = name;
  document.title = name + (LANG === 'en' ? TITLE_SUFFIX.en : TITLE_SUFFIX.zh);
}

function closeFacultyDetail() {
  if (returnState) navigateTo(returnState.sectionKey, returnState.pageId);
}

function switchFdTab(btn, tabId) {
  document.querySelectorAll('.fd-tab-btn').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  ['fd-projs','fd-pubs'].forEach(id => {
    const el = document.getElementById(id);
    if (el) el.style.display = id === tabId ? 'block' : 'none';
  });
}

function renderStaff(area, sheets, sheetName) {
  const cols = ['姓名','職稱','辦公室','Email','辦公室電話','工作執掌'];
  const rows = (sheets[sheetName] || []).filter(rowEnabled);
  let html = `<h2 class="section-heading">${esc(LANG === 'en' ? ({'辦公室人員':'Administrative Staff','助理人員':'Research Assistants','在學博士生':'PhD Students'}[sheetName] || sheetName) : sheetName)} <span class="section-count">${rows.length}${LANG === 'en' ? ' People' : ' 位'}</span></h2><div class="table-wrap"><table class="data-table"><thead><tr>${cols.map(c=>`<th>${esc(LANG === 'en' ? ({'姓名':'Name','職稱':'Position','辦公室':'Office','辦公室電話':'Office Phone','工作執掌':'Responsibilities','實驗室':'Laboratory','研究室電話':'Office Phone','實驗室電話':'Lab Phone','實驗室 Laboratory':'Laboratory','中文姓名':'Chinese Name','英文姓名':'English Name','指導教授':'Advisor','研究室分機':'Extension'}[c] || c) : c)}</th>`).join('')}</tr></thead><tbody>`;
  rows.forEach(r => {
    html += '<tr>' + cols.map(c => `<td>${c==='Email'?emailSpan(r[c]):esc(r[c]||'')}</td>`).join('') + '</tr>';
  });
  area.innerHTML = html + '</tbody></table></div>';
}

function renderAssistant(area, sheets, sheetName) {
  const cols = ['姓名','職稱','辦公室','實驗室','Email','研究室電話','實驗室電話','實驗室 Laboratory'];
  const last = cols.length - 1;
  const rows = (sheets[sheetName] || []).filter(rowEnabled);
  let html = `<h2 class="section-heading">${esc(LANG === 'en' ? ({'辦公室人員':'Administrative Staff','助理人員':'Research Assistants','在學博士生':'PhD Students'}[sheetName] || sheetName) : sheetName)} <span class="section-count">${rows.length}${LANG === 'en' ? ' People' : ' 位'}</span></h2><div class="table-wrap"><table class="data-table nowrap-table"><thead><tr>${cols.map(c=>`<th>${esc(LANG === 'en' ? ({'姓名':'Name','職稱':'Position','辦公室':'Office','辦公室電話':'Office Phone','工作執掌':'Responsibilities','實驗室':'Laboratory','研究室電話':'Office Phone','實驗室電話':'Lab Phone','實驗室 Laboratory':'Laboratory','中文姓名':'Chinese Name','英文姓名':'English Name','指導教授':'Advisor','研究室分機':'Extension'}[c] || c) : c)}</th>`).join('')}</tr></thead><tbody>`;
  rows.forEach(r => { html += '<tr>' + cols.map((c,i)=>`<td${i===last?' class="wrap-col"':''}>${c==='Email'?emailSpan(r[c]):esc(String(r[c]||''))}</td>`).join('') + '</tr>'; });
  area.innerHTML = html + '</tbody></table></div>';
}

function renderPhd(area, sheets, sheetName) {
  const cols = ['中文姓名','英文姓名','指導教授','研究室分機'];
  const rows = (sheets[sheetName] || []).filter(rowEnabled);
  let html = `<h2 class="section-heading">${esc(LANG === 'en' ? ({'辦公室人員':'Administrative Staff','助理人員':'Research Assistants','在學博士生':'PhD Students'}[sheetName] || sheetName) : sheetName)} <span class="section-count">${rows.length}${LANG === 'en' ? ' People' : ' 位'}</span></h2><div class="table-wrap"><table class="data-table"><thead><tr>${cols.map(c=>`<th>${esc(LANG === 'en' ? ({'姓名':'Name','職稱':'Position','辦公室':'Office','辦公室電話':'Office Phone','工作執掌':'Responsibilities','實驗室':'Laboratory','研究室電話':'Office Phone','實驗室電話':'Lab Phone','實驗室 Laboratory':'Laboratory','中文姓名':'Chinese Name','英文姓名':'English Name','指導教授':'Advisor','研究室分機':'Extension'}[c] || c) : c)}</th>`).join('')}</tr></thead><tbody>`;
  rows.forEach(r => { html += '<tr>' + cols.map(c=>`<td>${r[c]!==''?esc(String(r[c])):''}</td>`).join('') + '</tr>'; });
  area.innerHTML = html + '</tbody></table></div>';
}

function renderGenericTable(area, sheets, sheetName) {
  const rows = sheets[sheetName] || [];
  if (!rows.length) { area.innerHTML = '<div class="error-msg">此工作頁無資料</div>'; return; }
  const cols = Object.keys(rows[0]).filter(k => k !== '_lastMod');
  let html = `<h2 class="section-heading">${esc(sheetName)}</h2><div class="table-wrap"><table class="data-table"><thead><tr>${cols.map(c=>`<th>${esc(LANG === 'en' ? ({'姓名':'Name','職稱':'Position','辦公室':'Office','辦公室電話':'Office Phone','工作執掌':'Responsibilities','實驗室':'Laboratory','研究室電話':'Office Phone','實驗室電話':'Lab Phone','實驗室 Laboratory':'Laboratory','中文姓名':'Chinese Name','英文姓名':'English Name','指導教授':'Advisor','研究室分機':'Extension'}[c] || c) : c)}</th>`).join('')}</tr></thead><tbody>`;
  rows.forEach(r => { html += '<tr>' + cols.map(c=>`<td>${esc(String(r[c]||''))}</td>`).join('') + '</tr>'; });
  area.innerHTML = html + '</tbody></table></div>';
}

function renderCompetency(area, sheets, sheetName, desc) {
  const rows = sheets[sheetName] || [];
  const groupOrder = [], groupMap = {};
  let cur = '';
  rows.forEach(r => {
    if (r['學制']) cur = r['學制'];
    if (!groupMap[cur]) { groupMap[cur]=[]; groupOrder.push(cur); }
    groupMap[cur].push(r);
  });
  let html = `<h2 class="section-heading">${t('教育目標與核心能力')}</h2>${desc ? `<div class="meeting-desc">${esc(desc)}</div>` : ''}`;
  [...new Set(groupOrder)].forEach(g => {
    html += `<div class="comp-group"><h3>${esc(g)}</h3>`;
    groupMap[g].forEach(r => {
      html += `<div class="comp-row"><div class="comp-zh">${esc(r['核心能力（中）']||'')}</div><div class="comp-en">${esc(r['核心能力（英）']||'')}</div><div class="comp-desc">${esc(r['說明']||'')}</div></div>`;
    });
    html += '</div>';
  });
  area.innerHTML = html;
}

async function renderRegulations(area, sheets, sheetName, page) {
  const data = sheetDataRows(sheets[sheetName] || [], ['分類','名稱']);
  const heading = (page && page.cfg && page.cfg['頁首大標題']) || '系所規章';
  const catOrder = [], catMap = {};
  data.rows.forEach(r => {
    const cat = String(data.at(r,'分類')).trim() || '其他';
    if (!catMap[cat]) { catMap[cat]=[]; catOrder.push(cat); }
    catMap[cat].push(r);
  });
  /* 含 goTo 公告路徑的列以公告頁面式呈現（內容由公告總庫帶出） */
  const newsRef = r => String(data.at(r,'URL / 相對路徑') || data.at(r,'URL')).match(/goTo\('[^']*\/(\d+)'\)/);
  let byId = null;
  if (data.rows.some(newsRef)) {
    area.innerHTML = '<div class="loading">載入公告資料中</div>';
    const db = await getNewsDB();
    byId = {};
    db.forEach(x => { if (x.wpid) byId[x.wpid] = x; });
  }
  let html = `<h2 class="section-heading">${esc(heading)}</h2>`;
  catOrder.forEach(cat => {
    html += `<div class="reg-wrap"><div class="reg-cat-title">${esc(cat)}</div>`;
    let list = '';
    catMap[cat].forEach(r => {
      const name = String(data.at(r,'名稱')).trim();
      const url  = String(data.at(r,'URL / 相對路徑') || data.at(r,'URL')).trim();
      const type = String(data.at(r,'檔案類型') || data.at(r,'類型')).trim();
      const sub  = String(data.at(r,'子分類')).trim();
      if (!name) return;
      const m = byId && newsRef(r);
      const item = m ? byId[m[1]] : null;
      if (item) {
        if (list) { html += `<ul class="reg-list">${list}</ul>`; list = ''; }
        html += newsItemHTML(item, false);
        return;
      }
      list += `<li class="reg-item">${fileBadge(type)}`;
      if (sub) list += `<span class="b-sub">${esc(sub)}</span>`;
      list += url ? `<a ${cardLinkAttrs(url)}>${esc(name)}</a>` : `<span class="name">${esc(name)}</span>`;
      list += '</li>';
    });
    if (list) html += `<ul class="reg-list">${list}</ul>`;
    html += '</div>';
  });
  area.innerHTML = html;
}

function renderActivities(area, sheets, sheetName) {
  const rows = sheets[sheetName] || [];
  const catOrder = [], catMap = {};
  rows.forEach(r => {
    const cat = r['分類']||'活動';
    if (!catMap[cat]) { catMap[cat]=[]; catOrder.push(cat); }
    catMap[cat].push(r);
  });
  let html = `<h2 class="section-heading">${t('系所活動')}</h2>`;
  catOrder.forEach(cat => {
    html += `<div class="reg-wrap"><div class="reg-cat-title">${esc(cat)}</div><ul class="reg-list">`;
    catMap[cat].forEach(r => {
      const title = r['標題']||'', url = r['URL']||'', type = r['類型']||'';
      html += `<li class="reg-item">${fileBadge(type)}`;
      html += url ? `<a href="${esc(url)}" target="_blank" rel="noopener noreferrer">${esc(title)}</a>` : `<span class="name">${esc(title)}</span>`;
      html += '</li>';
    });
    html += '</ul></div>';
  });
  area.innerHTML = html;
}

/* 研究成果英文版優先使用 Excel「題目」欄（原有英文論文題名），中文維持「標題」欄。 */
function researchDisplayTitle(r) {
  const zh = String(r['標題'] || '').trim();
  const en = String(r['題目'] || '').trim();
  return LANG === 'en' ? (en || zh) : zh;
}

function renderResearch(area, sheets, sheetName) {
  researchRows = sheets[sheetName] || [];
  let html = `<h2 class="section-heading">${t('研究成果 ')}<span class="section-count">${researchRows.length}${t(' 項')}</span></h2><div class="research-grid">`;
  researchRows.forEach((r, idx) => {
    const photo = r['照片URL']||'';
    html += `<div class="research-card" role="button" tabindex="0" aria-label="${LANG==='en'?`Details of ${esc(researchDisplayTitle(r))}`:`${esc(researchDisplayTitle(r) || '研究成果')} 詳細資料`}" data-act="openResearch" data-key="${esc(researchKey(r))}" data-idx="${idx}">`;
    if (photo) {
      html += `<img class="rc-img" loading="lazy" decoding="async" src="${esc(photo)}" alt="${esc(researchDisplayTitle(r))}" data-onerr="hideflex">`;
      html += '<div class="rc-no-img" style="display:none">🔬</div>';
    } else { html += '<div class="rc-no-img">🔬</div>'; }
    const authors = r['作者']||'';
    html += `<div class="rc-body"><div class="rc-journal">${esc(r['期刊']||'')}</div><div class="rc-title">${esc(researchDisplayTitle(r))}</div><div class="rc-authors">${esc(authors.length>80?authors.slice(0,80)+'…':authors)}</div></div></div>`;
  });
  area.innerHTML = html + '</div>';
}

function openResearchModal(idx) {
  const r = researchRows[idx]; if (!r) return;
  const photo = r['照片URL']||'';
  document.getElementById('modal-body').innerHTML = `
<div class="rmodal-head">
  <div class="rj">${esc(r['期刊']||'')}</div>
  <h2>${esc(researchDisplayTitle(r))}</h2>
  <div class="ra">${esc(r['作者']||'')}</div>
</div>
<div class="rmodal-body">
  ${photo?`<img src="${esc(photo)}" alt="${esc(researchDisplayTitle(r))}" data-onerr="hide"><p class="rmodal-caption">${esc(r['圖說明']||'')}</p>`:''}
  ${(()=>{ /* 摘要依語言分流：中文版=中文說明、英文版=英文摘要；缺文互為回退（2026-07-06b） */
    const z=String(r['研究說明(中文)']||'').trim(), e2=String(r['研究說明(英文)']||'').trim();
    const en=LANG==='en', ab=en?(e2||z):(z||e2);
    return ab?`<div class="rmodal-desc"><strong>${en?'Abstract':'摘要'}</strong><br>${esc(ab)}</div>`:'';
  })()}
  ${LANG !== 'en' && r['題目'] ? `<div class="rmodal-desc" style="font-style:italic">${esc(r['題目'])}</div>` : ''}
  ${r['網頁連結']?`<a class="rmodal-link" href="${esc(r['網頁連結'])}" target="_blank" rel="noopener noreferrer">🔗 ${t('查看完整內容')}</a>`:''}
</div>`;
  document.getElementById('modal-overlay').classList.add('open');
  researchOpen = true;
  setDetailHash(researchKey(r));
  document.title = researchDisplayTitle(r) + (LANG === 'en' ? TITLE_SUFFIX.en : TITLE_SUFFIX.zh);
}

let researchOpen = false;   /* 研究成果彈窗開著時，網址帶有該篇的固定網址 */
function closeModal() {
  document.getElementById('modal-overlay').classList.remove('open');
  if (!researchOpen) return;
  researchOpen = false;
  history.replaceState(null, '', langHash(curSection, curPageId));
  document.title = document.getElementById('bc-page').textContent + (LANG === 'en' ? TITLE_SUFFIX.en : TITLE_SUFFIX.zh);
}
document.getElementById('modal-overlay').addEventListener('click', e => {
  if (e.target === document.getElementById('modal-overlay')) closeModal();
});

function renderLab(area, sheets, sheetName) {
  const rows = sheets[sheetName]||[];
  let html = `<h2 class="section-heading">${t('實驗室 ')}<span class="section-count">${rows.length}${t(' 間')}</span></h2><div class="table-wrap"><table class="data-table"><thead><tr><th>${t('中文名稱')}</th><th>${t('英文名稱')}</th><th>${t('實驗室主持人')}</th><th scope="col">${LANG==='en'?'Lab location':'實驗室位置'}</th><th>${t('實驗室網頁')}</th></tr></thead><tbody>`;
  rows.forEach(r => {
    const web = r['實驗室網頁']||'';
    html += `<tr><td>${esc(r['中文名稱']||'')}</td><td>${esc(r['英文名稱']||'')}</td><td>${esc(r['實驗室主持人']||'')}</td><td>${String(r['實驗室位置']||'—').split('、').map(room=>`<span style="white-space:nowrap">${esc(room)}</span>`).join('<br>')}</td><td>${web?`<a href="${esc(web)}" target="_blank" rel="noopener noreferrer">🔗 連結</a>`:''}</td></tr>`;
  });
  area.innerHTML = html + '</tbody></table></div>';
}

function renderAwards(area, sheets, sheetName) {
  const rows = [...(sheets[sheetName]||[])].sort((a,b)=>(b['獲獎年度']||0)-(a['獲獎年度']||0));
  let html = `<h2 class="section-heading">${t('教師獲獎紀錄')} <span class="section-count">${rows.length}${t(' 筆')}</span></h2><div class="table-wrap"><table class="data-table"><thead><tr><th>${t('獲獎年度')}</th><th>${t('主辦單位')}</th><th>${t('榮譽名稱')}</th><th>${t('獲獎人')}</th></tr></thead><tbody>`;
  rows.forEach(r => { html += `<tr><td>${esc(String(r['獲獎年度']||''))}</td><td>${esc(r['主辦單位']||'')}</td><td>${esc(r['榮譽名稱']||'')}</td><td>${esc(r['獲獎人']||'')}</td></tr>`; });
  area.innerHTML = html + '</tbody></table></div>';
}

function renderVisitors(area, sheets, sheetName) {
  const rows = sheets[sheetName]||[];
  let html = `<h2 class="section-heading">${t('國外學者來訪')} <span class="section-count">${rows.length}${t(' 筆')}</span></h2><div class="table-wrap"><table class="data-table visitor-table"><colgroup><col style="width:20%"><col style="width:10%"><col style="width:10%"><col style="width:34%"><col style="width:11%"><col style="width:15%"></colgroup><thead><tr><th>${t('來訪者')}</th><th>${t('來訪國家')}</th><th>${t('職稱')}</th><th>${t('來訪單位')}</th><th>${t('邀請人')}</th><th>${t('日期')}</th></tr></thead><tbody>`;
  rows.forEach(r => { html += `<tr><td>${esc(r['來訪者']||'')}</td><td>${esc(r['來訪國家']||'')}</td><td>${esc(r['來訪者職稱']||'')}</td><td>${esc(r['來訪單位']||'')}</td><td>${esc(r['邀請人']||'')}</td><td>${esc(r['日期']||'')}</td></tr>`; });
  area.innerHTML = html + '</tbody></table></div>';
}

/* ════════════════════════════════════════════════════
   STUDENT RENDERERS
════════════════════════════════════════════════════ */

/* ── Unified tab system ── */
function initTabs(container) {
  container.querySelectorAll('.tab-btn').forEach(btn => {
    btn.onclick = () => {
      const group   = btn.dataset.group;
      const panelId = btn.dataset.panel;
      const style   = btn.dataset.style || 'tab-navy';
      container.querySelectorAll(`.tab-btn[data-group="${group}"]`).forEach(b => b.classList.remove('tab-navy','tab-blue'));
      btn.classList.add(style);
      container.querySelectorAll(`.tab-panel[data-group="${group}"]`).forEach(p => p.classList.remove('active'));
      const panel = container.querySelector('#' + panelId);
      if (panel) panel.classList.add('active');
    };
  });
}

function renderCourseUG(area, sheets, sheetName) {
  const catColors = {
    '理論物理':{ bg:'#2563a820', border:'#2563a8', text:'#2563a8' },
    '實驗物理':{ bg:'#c8960c20', border:'#c8960c', text:'#7a5a00' },
    '數學課程':{ bg:'#2a7a4b20', border:'#2a7a4b', text:'#246a41' },
  };
  const gradeOrder = [], gradeMap = {};
  let curGrade = '';
  (sheets[sheetName]||[]).forEach(r => {
    const g = String(r['年級']||'').replace('▌ ','').trim();
    if (!g) return;
    if (g !== curGrade) { curGrade = g; if (!gradeMap[g]) { gradeMap[g]=[]; gradeOrder.push(g); } }
    if (r['科目名']) gradeMap[curGrade].push(r);
  });
  const grades = [...new Set(gradeOrder)].filter(g => (gradeMap[g]||[]).length > 0);

  let html = `<h2 class="section-heading">${t('大學部課程')}</h2><div class="tab-bar">`;
  grades.forEach((g,i) => {
    const lbl = (g.includes('三')||g.includes('四')) ? '三、四年級' : g;
    html += `<button class="tab-btn${i===0?' tab-navy':''}" data-group="ug" data-panel="ug-${i}">${esc(t(lbl))}</button>`;
  });
  html += '</div>';
  grades.forEach((g,i) => {
    html += `<div id="ug-${i}" class="tab-panel${i===0?' active':''}" data-group="ug"><div class="table-wrap"><table class="data-table ug-course-table"><colgroup><col class="ug-c-cat"><col class="ug-c-name"><col class="ug-c-course"><col class="ug-c-code"><col class="ug-c-term"></colgroup><thead><tr><th>${t('分類')}</th><th>${LANG==='en'?'Course (Chinese)':t('課程名稱')}</th><th>${LANG==='en'?'Course Title':'Course'}</th><th>${t('課號')}</th><th>${t('全/半年')}</th></tr></thead><tbody>`;
      (gradeMap[g]||[]).forEach(r => {
      const cat = r['分類']||'', cc = catColors[cat];
      const catBadge = cc ? `<span class="cat-inline" style="background:${cc.bg};border:1px solid ${cc.border};color:${cc.text}">${esc(t(cat))}</span>` : '';
      html += `<tr><td class="ug-c-cat">${catBadge}</td><td>${esc(r['科目名']||'')}</td><td>${esc(r['Course']||'')}</td><td><code>${esc(r['課號']||'')}</code></td><td class="ug-c-term">${esc(t(String(r['全/半年']||'').trim()))}</td></tr>`;
    });
    html += '</tbody></table></div>';
    html += '</div>';
  });
  html += buildCourseIntro(sheets[sheetName], sheets['實驗物理介紹']);
  html += buildEmiSection(sheets['大學部EMI課程地圖'], '大學部 EMI 課程地圖');   // EMI 課程地圖移到全頁最下方（不再夾在一年級分頁內）
  area.innerHTML = html;
  initTabs(area);
}

/* 課程介紹：「大學部課程」有填說明的科目，加上「實驗物理介紹」各導師的班（照片欄每行一個路徑）。
   說明裡空一行＝分段。英文版只列出有填「說明_en」「內容_en」的，都沒有就不顯示這一區。 */
function buildCourseIntro(courses, labs) {
  const groups = new Map();
  const add = (group, r, col, title, photos) => {
    const text = String((LANG === 'en' ? r[col + '_en'] : r[col]) || '').trim();
    if (!text) return;
    if (!groups.has(group)) groups.set(group, []);
    groups.get(group).push(`<details class="faq-item"><summary class="faq-q">${esc(title)}</summary><div class="faq-a">`
      + text.split(/\n\s*\n/).map(p => `<p>${esc(p.trim()).replace(/\n/g,'<br>')}</p>`).join('')
      + (photos.length ? `<div class="ameet-grid course-photos">${photos.map((u, i) => `<a class="ameet-photo" href="${esc(u)}" target="_blank" rel="noopener"><img src="${esc(u)}" loading="lazy" decoding="async" alt="${esc(title)} ${i + 1}" data-onerr="ameet"></a>`).join('')}</div>` : '')
      + '</div></details>');
  };
  (courses || []).forEach(r => add(r['分類'] || '', r, '說明', LANG === 'en' ? r['Course'] : r['科目名'], []));
  (labs || []).forEach(r => add('實驗物理', r, '內容', t('導師：') + r['導師'], String(r['照片'] || '').split('\n').map(u => u.trim()).filter(Boolean)));
  return groups.size ? `<div class="emi-section-block"><h2 class="section-heading">${t('課程介紹')}</h2>`
    + [...groups].map(([g, items]) => `<h3 class="course-group">${esc(t(g))}</h3><div class="faq-list">${items.join('')}</div>`).join('') + '</div>' : '';
}

function renderCoursePG(area, sheets, sheetName) {
  /* tabindex：手機上表格要左右捲動，讓鍵盤也捲得到 */
  const table = (rows, name) => `<div class="table-wrap" tabindex="0" role="region" aria-label="${esc(name)}"><table class="data-table nowrap-table"><thead><tr><th>${LANG==='en'?'Course (Chinese)':t('課程名稱')}</th><th>${LANG==='en'?'Course Title':'Course'}</th><th>${t('課號')}</th><th>${LANG==='en'?'Requirement':t('必/選')}</th><th>${t('學分')}</th></tr></thead><tbody>` + rows.map(r => {
    const reqZh=String(r['必/選']||''), bc = reqZh.includes('必')?'req-must':'req-elec', req = LANG === 'en' ? (reqZh.includes('必') ? 'Required' : reqZh.includes('選') ? 'Elective' : reqZh) : reqZh;
    return `<tr><td>${esc(r['科目名']||'')}</td><td>${esc(r['Course']||'')}</td><td><code>${esc(r['課號']||'')}</code></td><td><span class="req-badge ${bc}">${esc(req)}</span></td><td>${esc(String(r['學分數']||''))}</td></tr>`;
  }).join('') + '</tbody></table></div>';
  area.innerHTML = `<h2 class="section-heading">${t('研究所課程')}</h2>` + table(sheets[sheetName]||[], t('研究所課程'))
    + buildEmiSection(sheets['研究所EMI課程地圖'], '研究所 EMI 課程地圖')
    + buildPastCourses(sheets['研究所歷年課程'], table);
}

/* 歷年開設課程：依「分類」欄分組，每組一個可展開的區塊；順序照工作頁。沒有這張工作頁就不顯示。 */
function buildPastCourses(rows, table) {
  const en = LANG === 'en', groups = new Map();
  (rows || []).filter(r => String(r['課號'] || '').trim()).forEach(r => {
    const g = String(r['分類'] || '').trim() || (en ? 'Others' : '其他');
    if (!groups.has(g)) groups.set(g, []);
    groups.get(g).push(r);
  });
  if (!groups.size) return '';
  const count = n => en ? `${n} courses` : `${n} 門`;
  const total = [...groups.values()].reduce((sum, list) => sum + list.length, 0);
  return `<div class="emi-section-block"><h2 class="section-heading">${en ? 'Past Courses' : '歷年開設課程'} <span class="section-count">${count(total)}</span></h2>`
    + `<p class="emi-note past-note">${en ? 'Courses offered in past years. They may not be available every semester; for current offerings, please use the Course registration link at the top of this page.' : '這些是過去開設過的課程，不一定每學期都有開。當學期的開課請查本頁上方的「選課系統」。'}</p>`
    + '<div class="faq-list">' + [...groups].map(([g, list]) =>
      `<details class="faq-item"><summary class="faq-q">${esc(g)}${en ? ` (${list.length})` : `（${list.length}）`}</summary><div class="faq-a">${table(list, g)}</div></details>`).join('')
    + '</div></div>';
}

function buildEmiSection(rows, title) {
  if (!rows || !rows.length) return '';
  const header = Object.values(rows[0]);
  let noteText = '';
  const data = rows.slice(1).filter(r => {
    const vals = Object.values(r);
    if (!vals.some(v => v !== '')) return false;
    /* 整列只有第一格有內容 → 視為說明文字，移出表格 */
    const first = String(vals[0]||'').trim();
    if (first && vals.slice(1).every(v => String(v ?? '').trim() === '')) {
      noteText += (noteText ? '<br>' : '') + esc(first);
      return false;
    }
    return true;
  });
  let html = `<div class="emi-section-block" data-student-course-fix="2026-11-20-v3"><div class="emi-section-title">${esc(LANG === 'en' ? title.replace('大學部', 'Undergraduate').replace('研究所', 'Graduate').replace('課程地圖', 'Course Map') : title)} <span class="emi-section-subtitle">English as Medium of Instruction</span></div>`;
  html += '<div class="table-wrap"><table class="data-table" style="table-layout:fixed;width:100%"><thead><tr>';
  header.forEach(h => { const v=String(h||'').split('\n')[0]; html += `<th>${esc(LANG === 'en' ? ({'課程名稱':'Course (Chinese)','必/選修':'Requirement','修課年級':'Year','上學期學分數':'First-semester credits','下學期學分數':'Second-semester credits','備註':'Notes'}[v] || v) : v)}</th>`; });
  html += '</tr></thead><tbody>';
  /* 必/選修欄依表頭偵測（大學部地圖有此欄，研究所無） */
  const reqIdx = header.findIndex(h => String(h||'').startsWith('必/選'));
  data.forEach(r => {
    const vals = Object.values(r);
    html += '<tr>';
    vals.forEach((v,vi) => {
      const s = String(v||'');
      if (vi===reqIdx && s) html += `<td><span class="req-badge ${s.includes('必')?'req-must':'req-elec'}">${esc(s)}</span></td>`;
      else if (vi===4||vi===5) html += `<td style="text-align:center">${esc(s)}</td>`;
      else html += `<td>${esc(s)}</td>`;
    });
    html += '</tr>';
  });
  html += `</tbody></table></div><p class="emi-note">${LANG === 'en' ? (noteText || 'Note: x means the course is not offered in that semester; numbers indicate credits.') : (noteText || '說明：「x」表示該學期不開課　｜　上/下學期欄數字為學分數')}</p></div>`;
  return html;
}

function renderAnnualMeeting(area, sheets) {
  const meetInfo  = sheets['物理小年會']  || [];
  const albumDefs = sheets['小年會相簿']  || [];
  const histRows  = sheets['歷年小年會']  || [];
  const yearRows  = (sheets['小年會年度資訊'] || []).filter(r => String(r['年份']||'').trim());
  const descRow   = meetInfo.find(r => String(r['欄位']||'').includes('活動說明'));
  const desc      = descRow ? String(descRow['內容/路徑']||'') : '';

  let html = `<div class="meeting-desc">${esc(desc).replace(/\\n|\n/g,'<br>')}</div>`;

  if (albumDefs.length) {
    html += `<div class="section-heading mt-24">${LANG === 'en' ? 'Photo Gallery' : '活動相簿'}</div><div class="tab-bar">`;
    albumDefs.forEach((r,i) => {
      html += `<button class="tab-btn${i===0?' tab-navy':''}" data-group="alb" data-panel="alb-${i}">${esc(r['分類']||'')}</button>`;
    });
    html += '</div>';
    albumDefs.forEach((r,i) => {
      html += `<div id="alb-${i}" class="tab-panel${i===0?' active':''}" data-group="alb">`;
      html += buildCarousel(`alb${i}`, r['圖片跑馬燈路徑']||'', 28);
      html += '</div>';
    });
  }

  html += `<div class="section-heading mt-24">${LANG === 'en' ? 'Past Annual Physics Meetings' : '歷年小年會'}</div>`;
  const yearOrder = [], yearMap = {};
  histRows.forEach(r => {
    const yr = String(r['年份']||''), cls = r['實驗班']||'';
    if (!yr) return;
    if (!yearMap[yr]) { yearMap[yr]={}; yearOrder.push(yr); }
    if (!yearMap[yr][cls]) yearMap[yr][cls] = [];
    yearMap[yr][cls].push(r);
  });
  /* 年份 = 「小年會年度資訊」啟用的年份 ＋「歷年小年會」有名單的年份，新的排前面。
     新增一屆：在「小年會年度資訊」填一列、啟用填 1；各班名單與合照加在「歷年小年會」。啟用填 0 則整年不顯示。 */
  const info = {}, hidden = new Set();
  yearRows.forEach(r => {
    const y = String(r['年份']).trim();
    if (rowEnabled(r)) info[y] = r; else hidden.add(y);
  });
  const years = [...new Set([...Object.keys(info), ...yearOrder])].filter(y => !hidden.has(y)).sort((a,b) => orderNum(b) - orderNum(a));
  html += '<div class="tab-bar">';
  years.forEach((y,i) => { html += `<button class="tab-btn${i===0?' tab-navy':''}" data-group="yr" data-panel="yr-${y}">${esc(y)}</button>`; });
  html += '</div>';
  years.forEach((y,i) => {
    const classes = Object.keys(yearMap[y] || {});
    const teamsOf = c => yearMap[y][c].filter(r => String(r['組員']||'').trim() || String(r['專題題目']||'').trim());
    const photoOf = c => {
      // 合照路徑：優先用 Excel「照片URL」欄（取該實驗班任一列有填者）；未填則退回自動路徑
      const customRow = yearMap[y][c].find(r => String(r['照片URL']||'').trim());
      const custom = customRow ? String(customRow['照片URL']).trim() : '';
      if (custom === '無') return '';   /* 這一班沒有合照 */
      const photoSrc  = custom || `files/student/annual-meeting/previousmeeting/${y}/${c}.webp`;
      const photoBase = custom ? custom.replace(/\.[^.\/]+$/,'') : `files/student/annual-meeting/previousmeeting/${y}/${c}`;
      return `<div class="ameet-photo"><img src="${esc(photoSrc)}" data-base="${esc(photoBase)}" loading="lazy" alt="${esc(y)} ${esc(c)}" data-onerr="ameet"></div>`;
    };
    html += `<div id="yr-${y}" class="tab-panel${i===0?' active':''}" data-group="yr">`;
    if (info[y]) html += annualMeetingInfo(y, info[y]);
    if (!classes.some(c => teamsOf(c).length)) {   /* 沒有分組名單的年份（2025 起）：各班合照並排 */
      if (classes.length) html += `<div class="ameet-grid">${classes.map(c => `<figure><figcaption>${esc(c)}</figcaption>${photoOf(c)}</figure>`).join('')}</div>`;
      html += '</div>';
      return;
    }
    if (classes.length > 1) {
      html += '<div class="tab-bar">';
      classes.forEach((c,ci) => { html += `<button class="tab-btn${ci===0?' tab-blue':''}" data-group="cls-${y}" data-panel="cls-${y}-${ci}" data-style="tab-blue">${esc(t(c))}</button>`; });
      html += '</div>';
    }
    classes.forEach((c,ci) => {
      html += `<div id="cls-${y}-${ci}" class="tab-panel${ci===0?' active':''}" data-group="cls-${y}">`;
      html += '<div class="ameet-row">';
      html += photoOf(c);
      const teams = teamsOf(c);
      if (teams.length) {   /* 只有合照、還沒有名單的班級不畫空表格 */
        html += `<table class="data-table ameet-table"><thead><tr><th>${LANG === 'en' ? 'Team Members' : '組員'}</th><th>${LANG === 'en' ? 'Project Title' : '專題題目'}</th></tr></thead><tbody>`;
        teams.forEach(r => {
          const title = r['專題題目']||'', url = r['海報URL']||'';
          const sub = [r['指導教授'] && t('指導教授：') + r['指導教授'], r['備註']].filter(Boolean).join('　');   /* 題目下方小字；兩欄都空白就不顯示 */
          html += `<tr><td>${esc(r['組員']||'')}</td><td>${url?`<a href="${esc(url)}" target="_blank" rel="noopener noreferrer">${esc(title)}</a>`:esc(title)}${sub?`<div class="ameet-sub">${esc(sub)}</div>`:''}</td></tr>`;
        });
        html += '</tbody></table>';
      }
      html += '</div></div>';
    });
    html += '</div>';
  });
  area.innerHTML = html;
  initTabs(area);
}

/* 每屆小年會的資訊卡：日期、地點、連結（每行「名稱｜網址」）、海報縮圖 */
function annualMeetingInfo(y, r) {
  const name = `${y}${t(' 物理小年會')}`, poster = String(r['海報圖']||'').trim();
  const line = (label, v) => String(v||'').trim() ? `<div>${t(label)}${esc(String(v).trim())}</div>` : '';
  const date = typeof r['日期'] === 'number' ? newsFmtDate(r['日期']).replace(/-/g, '/') : r['日期'];   /* Excel 自動轉成日期時還原 */
  const links = linkLines(r['連結']).filter(l => /^(https?:\/\/|files\/)/.test(l.url));
  return `<div class="meeting-desc meeting-info">`
    + (poster ? `<a href="${esc(poster)}" target="_blank" rel="noopener"><img src="${esc(poster)}" width="150" alt="${esc(name)}${t(' 海報')}" loading="lazy" decoding="async" data-onerr="hide"></a>` : '')
    + `<div><h2>${esc(name)}</h2>${line('日期：', date)}${line('地點：', r['地點'])}`
    + (links.length ? `<div class="meeting-links">${links.map(l => `<a class="prog-link" href="${esc(l.url)}" target="_blank" rel="noopener">${esc(l.name || l.url)}</a>`).join('')}</div>` : '')
    + '</div></div>';
}

const CAROUSEL_MAX_BY_FOLDER = {"files/student/annual-meeting/alumni": 10, "files/student/annual-meeting/award": 16, "files/student/annual-meeting/banner": 4, "files/student/annual-meeting/oral": 28, "files/student/annual-meeting/poster": 28, "files/student/spaces/1FPLZ/images": 17, "files/student/spaces/7FMFR/images": 6, "files/student/spaces/ChenR/images": 6, "files/student/spaces/ExhR/images": 4, "files/student/spaces/StudyR/images": 1, "files/student/spaces/workshop/images": 4};
function buildCarousel(id, folder, maxCount) {
  maxCount = CAROUSEL_MAX_BY_FOLDER[String(folder).replace(/\/$/, "")] || maxCount;
  if (!folder) return '<p style="color:var(--muted);font-size:.88rem;padding:12px">（圖片資料夾未設定）</p>';
  let slides = '', dots = '';
  for (let i = 1; i <= maxCount; i++) {
    const active = i===1?' cs-active':'';
    const base = `${esc(folder)}/${i}`;
    slides += `<div class="cs-slide${active}"><img src="${base}.webp" data-base="${base}" data-fallback="1" loading="lazy" alt="" data-onerr="cs"></div>`;
    dots   += `<span class="cs-dot${active}" data-idx="${i-1}"></span>`;
  }
  return `<div class="carousel" id="cs-${esc(id)}"><div class="cs-track">${slides}</div><button class="cs-btn cs-prev" data-id="${esc(id)}" data-dir="-1">&#8249;</button><button class="cs-btn cs-next" data-id="${esc(id)}" data-dir="1">&#8250;</button><div class="cs-dots" data-id="${esc(id)}">${dots}</div></div>`;
}

document.getElementById('content').addEventListener('click', e => {
  const btn = e.target.closest('.cs-btn');
  const dot = e.target.closest('.cs-dot');
  if (btn) {
    const id = btn.dataset.id, dir = parseInt(btn.dataset.dir);
    const c  = document.getElementById('cs-' + id); if (!c) return;
    const slides = c.querySelectorAll('.cs-slide');
    let cur = [...slides].findIndex(s => s.classList.contains('cs-active'));
    goCarousel(c, (cur + dir + slides.length) % slides.length);
  }
  if (dot) {
    const wrap = dot.closest('.cs-dots');
    const c = wrap ? document.getElementById('cs-' + wrap.dataset.id) : null;
    if (c) goCarousel(c, parseInt(dot.dataset.idx));
  }
});

function goCarousel(container, idx) {
  container.querySelectorAll('.cs-slide').forEach((s,i) => s.classList.toggle('cs-active', i===idx));
  container.querySelectorAll('.cs-dot').forEach((d,i)   => d.classList.toggle('active',    i===idx));
}

/* 圖片載入失敗 → 整張幻燈片連同一顆圓點移除，輪播只剩實際存在的照片 */
function csImgFail(img) {
  // 先嘗試其他副檔名（.webp → .jpg → .png → .jpeg）再放棄
  const base = img.dataset.base;
  if (base) {
    const tried = (img.dataset.tried || 'webp').split(',');
    const order = ['webp','jpg','png','jpeg'];
    const next = order.find(ext => !tried.includes(ext));
    if (next) {
      img.dataset.tried = tried.concat(next).join(',');
      img.src = `${base}.${next}`;
      return;   // 換副檔名再試一次，先不剔除
    }
  }
  const slide    = img.closest('.cs-slide');
  const carousel = img.closest('.carousel');
  if (!slide || !carousel) return;
  const wasActive = slide.classList.contains('cs-active');
  slide.remove();
  const dots = carousel.querySelectorAll('.cs-dot');
  if (dots.length) dots[dots.length - 1].remove();
  carousel.querySelectorAll('.cs-dot').forEach((d,i) => d.dataset.idx = i);
  const remaining = carousel.querySelectorAll('.cs-slide');
  if (!remaining.length) {
    carousel.outerHTML = `<p style="color:var(--muted);font-size:.88rem;padding:12px">${t('（此分類暫無照片）')}</p>`;
    return;
  }
  if (wasActive) goCarousel(carousel, 0);
}

/* 小年會合照載入失敗：先試其他副檔名，全失敗則隱藏整個照片區（表格仍正常顯示） */
function ameetImgFail(img) {
  const base = img.dataset.base;
  const tried = (img.dataset.tried || 'webp').split(',');
  const order = ['webp','jpg','png','jpeg'];
  const next = order.find(ext => !tried.includes(ext));
  if (base && next) {
    img.dataset.tried = tried.concat(next).join(',');
    img.src = `${base}.${next}`;
    return;
  }
  const box = img.closest('.ameet-photo');
  if (box) box.remove();
}

function renderScholarship(area, sheets, sheetName) {
  const rows = sheets[sheetName]||[];
  let html = `<h2 class="section-heading">${LANG === 'en' ? 'Scholarships' : '獎學金'}</h2><div class="link-cards">`;
  rows.forEach(r => {
    html += `<a href="${esc(r['URL']||'#')}" target="_blank" rel="noopener noreferrer" class="link-card"><div class="lc-title">${esc(r['連結標籤']||'')}</div><div class="lc-desc">${esc(r['說明']||'')}</div></a>`;
  });
  html += '</div>';
  /* 獎學金公告：自公告總庫匯入（分類=獎學金）。政策：英文版不顯示公告，故略過本區塊 */
  if (LANG !== 'en') {
    html += `<h2 class="section-heading mt-32">獎學金公告 <span class="section-count" id="schol-news-count"></span></h2>
  <div id="schol-news"><div class="loading">載入獎學金公告中</div></div>`;
  }
  area.innerHTML = html;
  if (LANG !== 'en') loadScholNews();
}

/* 獎學金公告區塊：獨立於主公告頁的 newsState，避免互相干擾 */
const SCHOL_PAGE_SIZE = 15;
let scholNewsState = { all: [], shown: SCHOL_PAGE_SIZE };

async function loadScholNews() {
  const box = document.getElementById('schol-news');
  if (!box) return;
  try { if (!DATA['news'] && LOADP['news']) await LOADP['news']; } catch (_) {}
  if (!document.getElementById('schol-news')) return;   /* 使用者已切換頁面 */
  const newsSheets = DATA['news'];
  const all = (newsSheets && newsSheets['公告總庫']) ? parseNewsSheet(newsSheets['公告總庫']) : [];
  const schol = all.filter(r => r.cat === '獎學金' || r.subs.includes('獎學金'));
  schol.sort((a, b) => (newsToDate(b.date) || 0) - (newsToDate(a.date) || 0));
  scholNewsState = { all: schol, shown: SCHOL_PAGE_SIZE };
  renderScholNews();
}

function renderScholNews() {
  const box = document.getElementById('schol-news');
  if (!box) return;
  const { all, shown } = scholNewsState;
  const cntEl = document.getElementById('schol-news-count');
  if (cntEl) cntEl.textContent = all.length + ' 則';
  if (!all.length) { box.innerHTML = '<div class="error-msg">目前沒有獎學金公告</div>'; return; }
  const slice = all.slice(0, shown);
  let html = slice.map(r => newsItemHTML(r, false)).join('');
  if (all.length > shown) {
    html += `<button class="news-more-btn" data-act="scholNewsMore">載入更多（已顯示 ${slice.length} / ${all.length} 則）</button>`;
  } else {
    html += `<div class="news-count-info">已顯示全部 ${all.length} 則獎學金公告</div>`;
  }
  box.innerHTML = html;
}

function scholNewsMore() {
  scholNewsState.shown += SCHOL_PAGE_SIZE;
  renderScholNews();
}

function renderSpaces(area, sheets, sheetName) {
  const raw  = sheets[sheetName]||[];
  const rows = raw.slice(1).filter(r => Object.values(r)[0] && String(Object.values(r)[0]).trim());
  let html = `<h2 class="section-heading">${t('學生活動空間')}</h2><div class="spaces-grid">`;
  rows.forEach((r, idx) => {
    const v = Object.values(r);
    const useEn = LANG === 'en';
    const name=String((useEn && v[5]) || v[0] || '').replace(/\n/g,' '), loc=String(v[1]||''), hours=String((useEn && v[6]) || v[2] || '');
    const desc=String((useEn && v[7]) || v[3] || ''), folder=String(v[4]||'');
    html += `<div class="space-card"><div class="sp-header"><div class="sp-name">${esc(name)}</div><div class="sp-meta"><span class="sp-loc">📍 ${esc(loc)}</span><span class="sp-hours">🕐 ${esc(hours)}</span></div></div><div class="sp-desc">${esc(desc).replace(/\n/g,'<br>')}</div>`;
    if (folder) html += buildCarousel('sp'+idx, folder, 17);
    html += '</div>';
  });
  area.innerHTML = html + '</div>';
}

function renderStudentAwards(area, sheets, sheetName) {
  const rows = (sheets[sheetName]||[]).filter(r => r['姓名'] && !String(r['姓名']).startsWith('※'));
  let html = `<h2 class="section-heading">${t('學生獲獎紀錄')} <span class="section-count">${rows.length}${t(' 筆')}</span></h2><div class="table-wrap"><table class="data-table nowrap-table"><thead><tr><th>${t('姓名')}</th><th>${t('身份')}</th><th>${t('指導教授')}</th><th>${t('得獎日期')}</th><th>${t('得獎名稱')}</th></tr></thead><tbody>`;
  rows.forEach(r => { html += `<tr><td>${esc(r['姓名']||'')}</td><td>${esc(r['職稱']||'')}</td><td>${esc(r['指導教授']||'')}</td><td>${esc(r['得獎日期']||'')}</td><td class="wrap-col">${esc(r['得獎名稱']||'')}</td></tr>`; });
  area.innerHTML = html + '</tbody></table></div>';
}

function renderTheses(area, sheets, sheetName) {
  const rows = (sheets[sheetName]||[]).filter(r => r['學生']);
  let html = `<h2 class="section-heading">${t('研究生論文')} <span class="section-count">${rows.length}${t(' 筆')}</span></h2><div class="table-wrap"><table class="data-table" style="table-layout:fixed;width:100%"><colgroup><col style="width:6em"><col style="width:7em"><col style="width:5.5em"><col style="width:5em"><col></colgroup><thead><tr><th>${t('學生')}</th><th>${t('指導老師')}</th><th style="white-space:nowrap">${t('學位')}</th><th>${t('學年度')}</th><th>${t('論文題目')}</th></tr></thead><tbody>`;
  rows.forEach(r => {
    const deg = String(r['碩/博士']||''), originalDeg = String(r['\u0000zh']?.['碩/博士'] || deg), bc = (originalDeg.includes('博') || /PhD/i.test(deg)) ? 'badge-phd' : 'badge-ms';
    html += `<tr><td>${esc(r['學生']||'')}</td><td>${esc(r['指導老師']||'')}</td><td><span class="deg-badge ${bc}">${esc(deg)}</span></td><td>${esc(String(r['學年度']||'').replace('.0',''))}</td><td>${esc(r['論文題目']||'')}</td></tr>`;
  });
  area.innerHTML = html + '</tbody></table></div>';
}

function renderStudentTravel(area, sheets, sheetName) {
  const rows = sheets[sheetName]||[];
  let html = `<h2 class="section-heading">${t('學生國外差旅')} <span class="section-count">${rows.length}${t(' 筆')}</span></h2><div class="table-wrap"><table class="data-table nowrap-table"><thead><tr><th>${t('學生')}</th><th>${t('教師')}</th><th>${t('身份')}</th><th>${t('出國期間')}</th><th>${t('國家')}</th><th>${t('經費來源')}</th><th>${t('出國目的')}</th></tr></thead><tbody>`;
  rows.forEach(r => { html += `<tr><td>${esc(r['學生']||'')}</td><td>${esc(r['教師']||'')}</td><td>${esc(r['身份']||'')}</td><td>${esc(r['出國期間']||'')}</td><td>${esc(r['國家']||'')}</td><td>${esc(r['經費來源']||'')}</td><td class="purpose-cell wrap-col">${esc(r['出國目的']||'')}</td></tr>`; });
  area.innerHTML = html + '</tbody></table></div>';
}

function renderPrograms(area, sheets, sheetName) {
  const rows = sheets[sheetName]||[];
  let html = `<h2 class="section-heading">${t('相關學程')}</h2><div class="program-list">`;
  rows.forEach(r => {
    html += `<div class="prog-row"><div class="prog-name">${esc(r['學程名稱']||'')}</div><div class="prog-desc">${esc(r['說明']||'')}</div>${r['URL']?`<a class="prog-link" href="${esc(r['URL'])}" target="_blank" rel="noopener noreferrer">${LANG === 'en' ? 'Visit website' : '查看網頁'} →</a>`:''}</div>`;
  });
  area.innerHTML = html + '</div>';
}

function renderJournals(area, sheets, sheetName) {
  const rows = sheets[sheetName]||[];
  let html = `<h2 class="section-heading">${t('物理系刊')}</h2><div class="journal-grid">`;
  rows.forEach(r => {
    const pdf=r['PDF路徑或URL']||'', cover=r['封面路徑']||'', note=r['備註']||'';
    html += `<div class="journal-card"><div class="jc-cover">${cover?`<img src="${esc(cover)}" alt="${esc(r['期次/標題']||'')}" loading="lazy" data-onerr="hide">`:' 📖'}</div><div class="jc-body"><div class="jc-issue">${esc(r['期次/標題']||'')}</div><div class="jc-year">${esc(String(r['出版年份']||''))}</div><div class="jc-links">${pdf?`<a class="jc-btn" href="${esc(pdf)}" target="_blank" rel="noopener noreferrer">${pdf.startsWith('http')?(LANG==='en'?'🔗 Read online':'🔗 線上閱讀'):'📄 PDF'}</a>`:''}${note&&note.startsWith('http')?`<a class="jc-btn jc-yt" href="${esc(note)}" target="_blank" rel="noopener noreferrer">▶ YouTube</a>`:''}</div></div></div>`;
  });
  area.innerHTML = html + '</div>';
}

/* 正式英文公告直接取自 news.xlsx 的「英文公告」工作表。
   舊站原文完整保存在 Excel，無需 news_en.json 或對應 CSV。 */
const NEWS_CATEGORY_EN = {
  '全部':'All', '其他':'General', '演講':'Seminars', '獎學金':'Scholarships',
  '招生':'Admissions', '研討會':'Conferences', '考試':'Examinations',
  '計畫':'Projects', '活動':'Events', '徵才':'Recruitment',
  '學術':'Academic', '公告':'Announcements', '課程':'Courses', '榮譽':'Honors'
};
function newsCategoryLabel(cat) {
  return LANG === 'en' ? (NEWS_CATEGORY_EN[cat] || cat) : cat;
}
/* ── 所有公告 ── */
const NEWS_PAGE_SIZE = 30;
let newsState = { all:[], cat:'全部', year:'', q:'', shown:NEWS_PAGE_SIZE };

/* 公告總庫解析（欄位定位＋顯示過濾），renderNews 與 newslist 共用 */
function parseNewsSheet(ws) {
  if (!ws || !ws.length) return [];
  const keys = Object.keys(ws[0] || {}).filter(k => k !== '_lastMod');
  let headerIdx = -1;
  const colMap = {};
  for (let i = 0; i < Math.min(ws.length, 8); i++) {
    const vals = keys.map(k => String(ws[i][k] ?? '').trim());
    if (vals.includes('標題') && vals.includes('分類')) {
      headerIdx = i;
      keys.forEach(k => {
        const name = String(ws[i][k] ?? '').trim();
        if (name) colMap[name] = k;
      });
      break;
    }
  }
  if (headerIdx === -1) keys.forEach(k => { colMap[k] = k; });
  const dataRows = headerIdx === -1 ? ws : ws.slice(headerIdx + 1);
  const at = (r, name) => r[colMap[name]] ?? '';

  return dataRows.filter(r => {
    const title = String(at(r,'標題')).trim();
    if (!title || title === '標題') return false;
    return isOn(at(r,'顯示'));
  }).map(r => ({
    wpid:  String(at(r,'WP-ID')).trim(),
    cat:   String(at(r,'分類')).trim() || '其他',
    subs:  String(at(r,'次分類')).split('、').map(s=>s.trim()).filter(Boolean),
    date:  at(r,'刊登日期'),
    title: String(at(r,'標題')).trim(),
    body:  String(at(r,'內文(純文字)')).trim(),
    links: [
      { slot:1, name:String(at(r,'連結1名稱')).trim(), url:String(at(r,'連結1網址')).trim() },
      { slot:2, name:String(at(r,'連結2名稱')).trim(), url:String(at(r,'連結2網址')).trim() },
      { slot:3, name:String(at(r,'連結3名稱')).trim(), url:String(at(r,'連結3網址')).trim() },
      { slot:4, name:String(at(r,'連結4名稱')).trim(), url:String(at(r,'連結4網址')).trim() },
      { slot:5, name:String(at(r,'連結5名稱')).trim(), url:String(at(r,'連結5網址')).trim() },
      { slot:6, name:String(at(r,'連結6名稱')).trim(), url:String(at(r,'連結6網址')).trim() },
      /* 更多連結：第 7 個以後，每行一個「名稱｜網址」 */
      ...linkLines(at(r,'更多連結')).map((l, i) => ({ slot:7 + i, ...l })),
    ].filter((l, i, a) => l.url && !/^\s*javascript:/i.test(l.url) && a.findIndex(x => decSeg(x.url) === decSeg(l.url)) === i),   /* 同一網址只列一次（%E4… 和中文寫法算同一個） */
    imgs:  String(at(r,'圖片')).split('\n').map(x => x.trim()).filter(x => /^(https:\/\/|files\/)/.test(x)),   /* 每行一張 */
    src:   String(at(r,'原始連結')).trim().replace(/^https?:\/\/(www\.)?phy\.ncu\.edu\.tw\/.*$/i, ''),   /* 舊站的原始公告不再連出去，內容都已在本站 */
    pub:   String(at(r,'發布者')).trim(),
  }));
}

/* 公告內文的表格：連續兩行以上「| 欄 | 欄 |」就畫成表格。
     標題列的下一行寫 |---|---|；格子裡 ^^ = 併到上一格、<< = 併到左邊那格、<br> = 換行。
     標題列以外的格子，內容和某個連結的名稱相同時直接可以點，內文下方不再重複列出該連結。 */
const NEWS_TABLE_LINE = /^\s*\|.*\|\s*$/;
function newsBodyHTML(r, inTable) {
  const plain = t => `<div class="news-body-text">${esc(t)}</div>`;
  let html = '', text = [], table = [], count = 0;
  const flushText = () => {
    const part = text.join('\n').replace(/^\s*\n/, '').trimEnd();
    if (part) html += plain(part);
    text = [];
  };
  const flushTable = () => {
    if (table.length > 1) { flushText(); html += newsTableHTML(table, r, inTable, ++count); }
    else text.push(...table);
    table = [];
  };
  r.body.split('\n').forEach(line => {
    if (NEWS_TABLE_LINE.test(line)) table.push(line);
    else { flushTable(); text.push(line); }
  });
  flushTable();
  if (!count) return plain(r.body);
  flushText();
  return html;
}
function newsTableHTML(lines, r, inTable, count) {
  const rows = lines.map(l => l.trim().slice(1, -1).split('|').map(c => c.trim()));
  let head = rows.findIndex(c => c.every(x => /^:?-{3,}:?$/.test(x)));
  if (head < 0) head = 0; else rows.splice(head, 1);
  const n = Math.max(...rows.map(c => c.length)), key = t => t.replace(/<br>|\s+/g, '');
  const cell = (v, isHead) => {
    const link = t => {
      const l = !isHead && key(t) && r.links.find(x => !inTable.has(x) && !linkEmail(x.url) && key(x.name) === key(t));
      if (!l) return '';
      inTable.add(l);
      return `<a href="${esc(l.url)}" target="_blank" rel="noopener">${t.split('<br>').map(esc).join('<br>')}</a>`;
    };
    return link(v) || v.split('<br>').map(t => link(t) || esc(t)).join('<br>');
  };
  /* 短的格子不換行、長的格子保留最小寬度，手機上放不下時左右捲動 */
  const fit = v => {
    const n = Math.max(...v.split('<br>').map(l => [...l].reduce((sum, ch) => sum + (ch.charCodeAt(0) > 255 ? 1 : .55), 0)));
    return n <= 10 ? ' class="short"' : n > 24 ? ' class="long"' : '';
  };
  const row = (c, y) => {
    const tag = y < head ? 'th' : 'td', end = y < head ? head : rows.length;
    let out = '';
    for (let x = 0; x < n; x++) {
      let v = c[x] ?? '', w = 1, h = 1;
      if (v === '<<' && x) continue;
      if (v === '^^' && y && y !== head) continue;
      if (v === '<<' || v === '^^') v = '';
      while (c[x + w] === '<<') w++;
      while (y + h < end && rows[y + h][x] === '^^') h++;
      out += `<${tag}${tag === 'th' ? ' scope="col"' : ''}${fit(v)}${w > 1 ? ` colspan="${w}"` : ''}${h > 1 ? ` rowspan="${h}"` : ''}>${cell(v, y < head)}</${tag}>`;
    }
    return `<tr>${out}</tr>`;
  };
  return `<div class="table-wrap news-table-wrap" tabindex="0" role="region" aria-label="${esc(r.title)}${count > 1 ? ` (${count})` : ''}"><table class="data-table news-table">`
    + (head ? `<thead>${rows.slice(0, head).map((c, y) => row(c, y)).join('')}</thead>` : '')
    + `<tbody>${rows.slice(head).map((c, y) => row(c, y + head)).join('')}</tbody></table></div>`;
}
/* 搜尋用的內文：拿掉表格符號 */
function newsBodyWords(body) {
  return body.split('\n').map(l => NEWS_TABLE_LINE.test(l) ? l.replace(/\||\^\^|<<|<br>|-{3,}/g, ' ') : l).join('\n');
}

/* 單則公告的條列卡片 HTML（展開式），newsRenderList 與 newslist 共用 */
function newsItemHTML(r, showBadge, showSubcategory = true) {
  const inTable = new Set();   /* 已放進內文表格的連結 */
  const body = r.body ? newsBodyHTML(r, inTable) : '';
  const links = r.links.filter(l => !inTable.has(l));
  return `<div class="news-item">
  <div class="news-item-row" role="button" tabindex="0" aria-expanded="false" data-act="newsToggle">
    ${showBadge ? `<span class="news-badge">${esc(newsCategoryLabel(r.cat))}</span>` : ''}
    <div class="news-item-title">${esc(r.title)}</div>
    <div class="news-item-date">${esc(newsFmtDate(r.date))}</div>
  </div>
  <div class="news-item-body">
    <div class="news-meta-line">🗓 ${esc(newsFmtDate(r.date))}${r.pub ? (LANG === 'en' ? '　📋 Publisher: ' : '　📋 發布者：') + esc(r.pub) : ''}${showSubcategory && r.subs.length ? (LANG === 'en' ? '　🏷 Subcategory: ' : '　🏷 次分類：') + esc(r.subs.map(newsCategoryLabel).join(LANG === 'en' ? ', ' : '、')) : ''}</div>
    ${body ? body : r.imgs.length ? '' : `<div class="news-body-text" style="color:var(--muted)">${LANG === 'en' ? '(No description)' : '（無內文）'}</div>`}
    ${r.imgs.length ? `<div class="news-imgs">${r.imgs.map((u, i) => `<a href="${esc(u)}" target="_blank" rel="noopener"><img src="${esc(u)}" alt="${esc(r.title)}${LANG === 'en' ? ' – image ' : ' 附圖 '}${i + 1}" loading="lazy" decoding="async" data-onerr="hide"></a>`).join('')}</div>` : ''}
    ${links.length ? `<div class="news-links-block">${links.map(l => linkEmail(l.url) ? emailSpan(linkEmail(l.url)) : `<a href="${esc(l.url)}" target="_blank" rel="noopener">🔗 ${esc(l.name || l.url)}</a>`).join('')}</div>` : ''}
    ${r.src ? `<div class="news-src-link"><a href="${esc(r.src)}" target="_blank" rel="noopener">${LANG === 'en' ? 'View original announcement' : '查看原始公告'} →</a></div>` : ''}
  </div>
</div>`;
}

async function renderNews(area, sheets, sheetName) {
  /* 「所有公告」只提供完整清單與年份篩選；分類篩選僅在首頁。 */
  const useEnglish=LANG==='en';
  const selectedSheet=useEnglish?'英文公告':sheetName;
  const ws=sheets[selectedSheet];
  if(!ws||!ws.length){
    area.innerHTML=`<div class="error-msg">${useEnglish?'English announcement worksheet is missing.':'找不到公告資料工作頁'}</div>`;
    return;
  }
  const rows=parseNewsSheet(ws);
  const years=[...new Set(rows.map(r=>newsYear(r.date)).filter(Boolean))].sort((a,b)=>b-a);
  newsState={all:rows,cat:'全部',year:'',q:'',shown:NEWS_PAGE_SIZE};
  area.innerHTML=`
<h2 class="section-heading">${useEnglish?'All Announcements':'所有公告'} <span class="section-count" id="news-count">${rows.length}${useEnglish?' announcements':' 則'}</span></h2>
<div class="news-toolbar">
  <input type="search" class="news-year-sel news-search" id="news-search" placeholder="${useEnglish?'Search announcements':'搜尋公告標題或內容'}" aria-label="${useEnglish?'Search announcements':'搜尋公告標題或內容'}">
  <select class="news-year-sel" id="news-year" aria-label="${useEnglish?'Filter by year':'依年份篩選公告'}"><option value="">${useEnglish?'All Years':'全部年份'}</option>${years.map(y=>`<option value="${y}">${y}</option>`).join('')}</select>
</div>
<div id="news-list"></div>`;
  document.getElementById('news-year').addEventListener('change',e=>{
    newsState.year=e.target.value;
    newsState.shown=NEWS_PAGE_SIZE;
    newsRenderList();
  });
  /* 搜尋：空白分隔多個關鍵字，全部符合才列出；注音等輸入法選字中不觸發 */
  const search=document.getElementById('news-search');
  const runSearch=()=>{ newsState.q=search.value; newsState.shown=NEWS_PAGE_SIZE; newsRenderList(); };
  search.addEventListener('input',e=>{ if(!e.isComposing) runSearch(); });
  search.addEventListener('compositionend',runSearch);
  /* 保留 WP-ID 直達與展開；不再從網址參數套用分類篩選。 */
  const param=newsPendingParam;
  newsPendingParam='';
  if(/^\d+$/.test(param)){
    const idx=rows.findIndex(r=>r.wpid===param);
    if(idx!==-1){
      newsState.shown=Math.max(NEWS_PAGE_SIZE,idx+1);
      newsRenderList();
      setTimeout(()=>{
        const el=document.querySelectorAll('#news-list .news-item')[idx];
        if(el){
          el.classList.add('open');
          const toggle=el.querySelector('.news-item-row');
          if(toggle)toggle.setAttribute('aria-expanded','true');
          el.scrollIntoView({behavior:'smooth',block:'center'});
        }
      },50);
      return;
    }
  }
  newsRenderList();
}

/* Excel 日期序號或字串/Date 皆可解析 */
function newsToDate(d) {
  if (!d && d !== 0) return null;
  if (d instanceof Date) return isNaN(d) ? null : d;
  if (typeof d === 'number') {
    /* Excel serial number (days since 1899-12-30) */
    const dt = new Date(Math.round((d - 25569) * 86400 * 1000));
    return isNaN(dt) ? null : dt;
  }
  const dt = new Date(d);
  return isNaN(dt) ? null : dt;
}

function newsYear(d) {
  const dt = newsToDate(d);
  return dt ? String(dt.getFullYear()) : '';
}

function newsFmtDate(d) {
  const dt = newsToDate(d);
  if (!dt) return String(d ?? '').slice(0,10);
  const p = n => String(n).padStart(2,'0');
  return `${dt.getFullYear()}-${p(dt.getMonth()+1)}-${p(dt.getDate())}`;
}

function newsFiltered() {
  const { all, cat, year } = newsState;
  const words = String(newsState.q || '').toLowerCase().split(/\s+/).filter(Boolean);
  return all.filter(r => {
    if (words.length) {
      const text = r.text || (r.text = [r.title, newsBodyWords(r.body), ...r.links.map(l => l.name)].join(' ').toLowerCase());
      if (!words.every(w => text.includes(w))) return false;
    }
    if (cat !== '全部' && r.cat !== cat && !r.subs.includes(cat)) return false;
    if (year && newsYear(r.date) !== year) return false;
    return true;
  });
}

function newsRenderList() {
  const listEl = document.getElementById('news-list');
  if (!listEl) return;
  const filtered = newsFiltered();
  const countEl = document.getElementById('news-count');
  if (countEl) countEl.textContent = filtered.length + (LANG === 'en' ? ' announcements' : ' 則');

  if (!filtered.length) {
    listEl.innerHTML = '<div class="news-empty">' + (LANG === 'en' ? 'No announcements found.' : '查無符合的公告') + '</div>';
    return;
  }

  const slice = filtered.slice(0, newsState.shown);
  let html = '';
  slice.forEach(r => {
    html += newsItemHTML(r, false, false);
  });

  if (filtered.length > newsState.shown) {
    html += `<button class="news-more-btn" data-act="newsLoadMore">${LANG === 'en' ? `Load more (${slice.length} / ${filtered.length})` : `載入更多（已顯示 ${slice.length} / ${filtered.length} 則）`}</button>`;
  } else {
    html += `<div class="news-count-info">${LANG === 'en' ? `Showing all ${filtered.length} announcements` : `已顯示全部 ${filtered.length} 則公告`}</div>`;
  }
  listEl.innerHTML = html;
}

function newsToggle(rowEl) {
  const open = rowEl.closest('.news-item').classList.toggle('open');
  rowEl.setAttribute('aria-expanded', open ? 'true' : 'false');
}

function newsLoadMore() {
  newsState.shown += NEWS_PAGE_SIZE;
  newsRenderList();
}

/* ── 共用：橫幅式工作頁定位（前 2 列為標題與說明，依表頭名稱對應欄位） ── */
function sheetDataRows(ws, requiredCols) {
  if (!ws || !ws.length) return { rows: [], at: () => '' };
  const keys = Object.keys(ws[0]).filter(k => k !== '_lastMod');
  let headerIdx = -1;
  const colMap = {};
  for (let i = 0; i < Math.min(ws.length, 8); i++) {
    const vals = keys.map(k => String(ws[i][k] ?? '').trim());
    if (requiredCols.every(c => vals.includes(c))) {
      headerIdx = i;
      keys.forEach(k => { const n = String(ws[i][k] ?? '').trim(); if (n) colMap[n] = k; });
      break;
    }
  }
  if (headerIdx === -1) keys.forEach(k => { colMap[k] = k; });
  const rows = (headerIdx === -1 ? ws : ws.slice(headerIdx + 1))
    .filter(r => Object.values(r).some(v => String(v ?? '').trim()));
  const at = (r, name) => r[colMap[name]] ?? '';
  return { rows, at };
}

/* 嚴格解析 javascript:goTo('...')：只取出字串參數，連反斜線/引號都排除以防跳脫；
   任何其他 javascript: 內容一律視為無效、不執行（白名單） */
function gotoArg(url) {
  const m = /^javascript:\s*goTo\(\s*['"]([^'"\\]*)['"]\s*\)\s*;?\s*$/.exec(String(url || '').trim());
  return m ? m[1] : null;
}
/* 卡片連結屬性：javascript:goTo(...) → 以 data-goto 站內跳頁（事件委派，不執行任意 JS）；其餘開新分頁 */
function cardLinkAttrs(url) {
  const u = String(url || '').trim();
  if (!u) return 'href="#" data-noop="1"';
  if (u.startsWith('javascript:')) {
    const arg = gotoArg(u);
    return arg !== null ? `href="#" data-goto="${esc(arg)}"` : 'href="#" data-noop="1"';
  }
  return `href="${esc(u)}" target="_blank" rel="noopener noreferrer"`;
}
/* ════════════════════════════════════════════════════
   事件委派（取代所有行內 on* 處理器，符合嚴格 CSP script-src 'self'）
   click：data-goto 站內跳頁、data-noop 無作用連結、data-act 各類動作
   error（捕獲階段）：圖片載入失敗的處置（hide / hideflex / 換副檔名）
════════════════════════════════════════════════════ */
document.addEventListener('click', e => {
  const t = e.target.closest && e.target.closest('[data-goto],[data-noop],[data-act]');
  if (!t) return;
  if (t.hasAttribute('data-goto')) { e.preventDefault(); goTo(t.getAttribute('data-goto')); return; }
  if (t.hasAttribute('data-noop')) { e.preventDefault(); return; }
  e.preventDefault();
  switch (t.getAttribute('data-act')) {
    case 'closeModal':    closeModal(); break;
    case 'closeFaculty':  closeFacultyDetail(); break;
    case 'newsToggle':    newsToggle(t); break;
    case 'newsLoadMore':  newsLoadMore(); break;
    case 'scholNewsMore': scholNewsMore(); break;
    case 'openResearch':  openResearchModal(parseInt(t.dataset.idx, 10)); break;
    case 'openFacultyWebsite': { const u = t.dataset.website || ''; if (/^https:\/\/[^\s]+$/i.test(u)) window.open(u, '_blank', 'noopener,noreferrer'); break; }
    case 'openFaculty':   openFacultyDetail(t.dataset.sec, parseInt(t.dataset.idx, 10), t.dataset.sheet); break;
    case 'switchFdTab':   switchFdTab(t, t.dataset.tab); break;
  }
});
window.addEventListener('error', e => {
  const el = e.target;
  if (!el || el.tagName !== 'IMG') return;
  switch (el.getAttribute('data-onerr')) {
    case 'hide':     el.style.display = 'none'; break;
    case 'hideflex': el.style.display = 'none';
                     if (el.nextElementSibling) el.nextElementSibling.style.display = 'flex'; break;
    case 'cs':       csImgFail(el); break;
    case 'ameet':    ameetImgFail(el); break;
  }
}, true);  /* 捕獲階段：img error 不冒泡，必須在 capture 攔截 */

/* 無障礙：role=button 的 div（公告列、師資/研究卡）以 Enter/Space 啟動（原生 button/a 不重複處理） */
document.addEventListener('keydown', e => {
  if (e.key !== 'Enter' && e.key !== ' ' && e.key !== 'Spacebar') return;
  const t = e.target;
  if (!t || !t.matches || !t.matches('[data-act],[data-goto],[data-noop]')) return;
  if (/^(BUTTON|A|INPUT|SELECT|TEXTAREA)$/.test(t.tagName)) return;
  e.preventDefault();
  t.click();
});

/* Email 反爬：監看內容區，任何渲染（list-view / detail-view）後自動把信箱組回純文字（不建 mailto） */
(function () {
  const content = document.getElementById('content');
  if (!content) return;
  hydrateEmails(content);
  hydrateEmails(document.getElementById('footer-nav'));
  new MutationObserver(() => hydrateEmails(content))
    .observe(content, { childList: true, subtree: true });
})();


/* ── 高中生專區主頁（portal） ── */
/* 比例長條：依該組最大值等比縮放，最大項填滿、其餘按比例 */
function renderBars(rows, data) {
  const items = rows.map(r => ({
    name: String(data.at(r,'標題')).trim(),
    pctRaw: String(data.at(r,'分類')).trim(),
    note: String(data.at(r,'內容/路徑')).trim(),
    pct: parseFloat(String(data.at(r,'分類')).replace(/[^0-9.]/g,'')) || 0,
  })).filter(it => it.name);
  const max = Math.max(1, ...items.map(it => it.pct));
  let html = '<div class="major-bars">';
  items.forEach(it => {
    const w = Math.round(it.pct / max * 100);
    html += `<div class="major-row">`
      + `<div class="major-name">${esc(it.name)}</div>`
      + `<div class="major-track"><div class="major-fill" style="width:${w}%"></div></div>`
      + `<div class="major-pct">${esc(it.pctRaw)}</div>`
      + `</div>`
      + (it.note ? `<div class="major-note">${esc(it.note)}</div>` : '');
  });
  return html + '</div>';
}

async function renderPortal(area, sheets, sheetName) {
  const data = sheetDataRows(sheets[sheetName], ['區塊','標題']);
  const blocks = { '設定':[], '數據':[], '影片':[], '課程地圖':[], '雙軌':[], '出路數據':[], '升學領域':[], '出路':[], '產業對照':[], '問答':[], '入口':[], '公告':[] };
  data.rows.forEach(r => {
    const b = String(data.at(r,'區塊')).trim();
    if (blocks[b]) blocks[b].push(r);
  });
  const get = name => {
    const row = blocks['設定'].find(r => String(data.at(r,'標題')).trim() === name);
    return row ? String(data.at(row,'內容/路徑')).trim() : '';
  };
  const about = get('關於我們');

  /* 影片清單（標題＋YouTube URL，由 Excel 控制；相容舊「設定/介紹影片」） */
  const ytId = u => { const m = String(u).match(/(?:youtube\.com\/watch\?v=|youtu\.be\/|youtube\.com\/embed\/)([\w-]+)/); return m ? m[1] : ''; };
  let videos = blocks['影片'].map(r => ({ title:String(data.at(r,'標題')).trim(), id:ytId(data.at(r,'內容/路徑')) })).filter(v => v.id);
  if (!videos.length) { const legacy = get('介紹影片'); if (ytId(legacy)) videos = [{title:'介紹影片', id:ytId(legacy)}]; }

  let html = '';

  /* 影片：左側標題列表 + 右側嵌入播放器 */
  if (videos.length) {
    const single = videos.length === 1;
    html += `<div class="vid-block${single?' vid-single':''}">`;
    if (!single) {
      html += '<ul class="vid-list">' + videos.map((v,i) =>
        `<li class="vid-item${i===0?' active':''}" data-vid="${esc(v.id)}" data-i="${i}">${esc(v.title)}</li>`
      ).join('') + '</ul>';
    }
    html += `<div class="vid-player"><div class="portal-video"><iframe id="vid-frame" src="https://www.youtube.com/embed/${esc(videos[0].id)}" title="${esc(videos[0].title)}" allowfullscreen loading="lazy"></iframe></div></div>`;
    html += '</div>';
  }

  /* 數據亮點卡（為什麼選中央物理）：標題=大數字、分類=標籤、內容/路徑=說明 */
  if (blocks['數據'].length) {
    html += '<h2 class="section-heading">為什麼選中央物理</h2>';
    html += '<div class="stat-grid">';
    blocks['數據'].forEach(r => {
      const num   = String(data.at(r,'標題')).trim();        // 大數字 / 主標
      const label = String(data.at(r,'分類')).trim();        // 標籤
      const note  = String(data.at(r,'內容/路徑')).trim();   // 一句說明
      if (!num && !label) return;
      html += `<div class="stat-card">`
        + `<div class="stat-num">${esc(num)}</div>`
        + (label ? `<div class="stat-label">${esc(label)}</div>` : '')
        + (note ? `<div class="stat-note">${esc(note)}</div>` : '')
        + `</div>`;
    });
    html += '</div>';
  }

  /* 關於我們 */
  if (about) {
    html += '<h2 class="section-heading">關於我們</h2>';
    html += `<div class="portal-about">${esc(about).replace(/\\n|\n/g,'<br>')}</div>`;
  }

  /* 雙軌學程課程地圖：水平三節點時間線（大一→大二→大三大四雙軌） */
  if (blocks['課程地圖'].length || blocks['雙軌'].length) {
    html += `<h2 class="section-heading">${esc(get('課程標題') || '四年怎麼學？認識甲乙制')}</h2>`;
    const intro = get('課程說明') || '中大物理獨創「甲乙制」雙軌學程：大三起依興趣選擇路徑——想廣泛修課、保留彈性走「甲制」；想及早投入研究、做專題寫論文走「乙制」。兩條路都通往升學與就業。';
    if (intro) html += `<p class="career-lead">${esc(intro)}</p>`;

    /* 三個年級節點（標題=年級、分類=課程清單以頓號或換行分隔、內容/路徑=備註） */
    if (blocks['課程地圖'].length) {
      html += '<div class="cmap-track">';
      blocks['課程地圖'].forEach((r) => {
        const year = String(data.at(r,'標題')).trim();
        const courses = String(data.at(r,'分類')).trim();
        const note = String(data.at(r,'內容/路徑')).trim();
        const list = courses.split(/[、,\n]/).map(s=>s.trim()).filter(Boolean);
        const isEvent = /小年會|盛事|專題成果|發表/.test(year + courses);
        html += `<div class="cmap-node${isEvent ? ' cmap-event' : ''}">`
          + `<div class="cmap-dot"></div>`
          + `<div class="cmap-stem"></div>`
          + `<div class="cmap-card"><div class="cmap-year">${esc(year)}</div>`;
        if (isEvent) {
          html += `<div class="cmap-event-title">${esc(courses)}</div>`
            + (note ? `<div class="cmap-event-note">${esc(note)}</div>` : '');
        } else if (list.length) {
          html += '<div class="cmap-courses">'+list.map(c=>`<span class="cmap-course">${esc(c)}</span>`).join('')+'</div>';
        }
        html += `</div></div>`;
      });
      html += '</div>';
    }

    /* 雙軌對照卡（標題=制度名、分類=適合誰一句話、內容/路徑=課程內容以頓號或換行分隔） */
    if (blocks['雙軌'].length) {
      html += '<div class="track-grid">';
      blocks['雙軌'].forEach((r, idx) => {
        const name = String(data.at(r,'標題')).trim();
        const who  = String(data.at(r,'分類')).trim();
        const items = String(data.at(r,'內容/路徑')).trim().split(/[、,\n]/).map(s=>s.trim()).filter(Boolean);
        const cls = idx===0 ? 'track-a' : 'track-b';
        html += `<div class="track-card ${cls}">`
          + `<div class="track-name">${esc(name)}</div>`
          + (who ? `<div class="track-who">${esc(who)}</div>` : '')
          + (items.length ? '<ul class="track-list">'+items.map(i=>`<li>${esc(i)}</li>`).join('')+'</ul>' : '')
          + `</div>`;
      });
      html += '</div>';
    }
  }

  /* 畢業出路：上方數據條 + 下方比例條（標題/說明可由「設定」區塊控制） */
  if (blocks['出路數據'].length || blocks['出路'].length || blocks['升學領域'].length || blocks['產業對照'].length) {
    html += `<h2 class="section-heading">${esc(get('出路標題') || '畢業出路')}</h2>`;

    /* 出路數據條（標題=數字、分類=標籤、內容/路徑=說明） */
    if (blocks['出路數據'].length) {
      html += '<div class="career-stats">';
      blocks['出路數據'].forEach(r => {
        const num   = String(data.at(r,'標題')).trim();
        const label = String(data.at(r,'分類')).trim();
        const note  = String(data.at(r,'內容/路徑')).trim();
        if (!num && !label) return;
        html += `<div class="career-stat">`
          + `<div class="career-stat-num">${esc(num)}</div>`
          + (label ? `<div class="career-stat-label">${esc(label)}</div>` : '')
          + (note ? `<div class="career-stat-note">${esc(note)}</div>` : '')
          + `</div>`;
      });
      html += '</div>';
    }

    /* 升學深造領域（水平比例條：標題=領域、分類=百分比數字、內容/路徑=說明） */
    if (blocks['升學領域'].length) {
      html += `<h3 class="career-subhead">${esc(get('升學標題') || '升學深造，他們讀什麼？')}</h3>`;
      html += renderBars(blocks['升學領域'], data);
    }

    /* 出路產業比例條（單組，標題=產業、分類=百分比） */
    if (blocks['出路'].length) {
      html += `<h3 class="career-subhead">${esc(get('就業標題') || '就業，他們進哪些產業？')}</h3>`;
      html += renderBars(blocks['出路'], data);
    }

    /* 產業對照（碩博 vs 大學部 雙色並排：標題=產業、分類=碩博%、內容/路徑=大學部%） */
    if (blocks['產業對照'].length) {
      html += `<h3 class="career-subhead">${esc(get('對照標題') || '學歷越高，越進尖端科技')}</h3>`;
      const lead = get('對照說明') || '中大物理系畢業生高度集中於半導體與光電產業——畢業 2–5 年的產業分布顯示，學歷越高、越往核心研發走。';
      html += `<p class="career-lead">${esc(lead)}</p>`;
      const item1 = esc(get('對照圖例1') || '碩博班');
      const item2 = esc(get('對照圖例2') || '大學部');
      const items = blocks['產業對照'].map(r => ({
        name: String(data.at(r,'標題')).trim(),
        pg:   parseFloat(String(data.at(r,'分類')).replace(/[^0-9.]/g,'')) || 0,
        ug:   parseFloat(String(data.at(r,'內容/路徑')).replace(/[^0-9.]/g,'')) || 0,
      })).filter(it => it.name);
      const max = Math.max(1, ...items.map(it => Math.max(it.pg, it.ug)));
      html += `<div class="cmp-legend"><span class="cmp-key"><i class="cmp-pg"></i>${item1}</span><span class="cmp-key"><i class="cmp-ug"></i>${item2}</span></div>`;
      html += '<div class="major-bars">';
      items.forEach(it => {
        html += `<div class="cmp-row"><div class="cmp-name">${esc(it.name)}</div><div class="cmp-bars">`
          + `<div class="cmp-line"><div class="cmp-fill cmp-pg" style="width:${Math.round(it.pg/max*100)}%"></div><span class="cmp-val">${it.pg}%</span></div>`
          + `<div class="cmp-line"><div class="cmp-fill cmp-ug" style="width:${Math.round(it.ug/max*100)}%"></div><span class="cmp-val">${it.ug}%</span></div>`
          + `</div></div>`;
      });
      html += '</div>';
    }
  }

  /* 常見問題 Q&A（手風琴：標題=問題、內容/路徑=答案；標題文字由「問答標題」設定控制） */
  if (blocks['問答'].length) {
    html += `<h2 class="section-heading">${esc(get('問答標題') || '常見問題 Q&A')}</h2>`;
    html += '<div class="faq-list">';
    blocks['問答'].forEach(r => {
      const q = String(data.at(r,'標題')).trim();
      const a = String(data.at(r,'內容/路徑')).trim();
      if (!q) return;
      const aHtml = esc(a).replace(/\\n|\n/g,'<br>')
        .replace(/\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)/g, '<a href="$2" target="_blank" rel="noopener">$1</a>')
        .replace(/(^|[\s>])(https?:\/\/[^\s<]+)/g, '$1<a href="$2" target="_blank" rel="noopener">$2</a>');
      html += `<details class="faq-item">`
        + `<summary class="faq-q">${esc(q)}</summary>`
        + `<div class="faq-a">${aHtml}</div>`
        + `</details>`;
    });
    html += '</div>';
  }

  /* 入口（系所規章式分類連結清單，依「分類」欄分組） */
  if (blocks['入口'].length) {
    html += '<h2 class="section-heading">入口</h2>';
    const catOrder = [], catMap = {};
    blocks['入口'].forEach(r => {
      const cat = String(data.at(r,'分類')).trim() || '入口';
      if (!catMap[cat]) { catMap[cat]=[]; catOrder.push(cat); }
      catMap[cat].push(r);
    });
    catOrder.forEach(cat => {
      html += `<div class="reg-wrap"><div class="reg-cat-title">${esc(cat)}</div><ul class="reg-list">`;
      catMap[cat].forEach(r => {
        const title = String(data.at(r,'標題')).trim();
        const url   = String(data.at(r,'內容/路徑')).trim();
        if (!title) return;
        html += `<li class="reg-item"><a ${cardLinkAttrs(url)}>${esc(title)}</a></li>`;
      });
      html += '</ul></div>';
    });
  }

  area.innerHTML = html || `<p style="color:var(--muted)">${t('（此頁面暫無內容）')}</p>`;

  /* 影片列表：點標題切換播放器 */
  if (videos.length > 1) {
    const frame = area.querySelector('#vid-frame');
    area.querySelectorAll('.vid-item').forEach(li => {
      li.addEventListener('click', () => {
        area.querySelectorAll('.vid-item').forEach(x => x.classList.remove('active'));
        li.classList.add('active');
        if (frame) frame.src = `https://www.youtube.com/embed/${li.dataset.vid}`;
      });
    });
  }

  /* 公告區（公告頁面式條列，內容由公告總庫帶出；標題由「公告標題」設定列控制） */
  if (blocks['公告'].length) {
    const annTitle = get('公告標題') || '入學須知';
    const annArea = document.createElement('div');
    area.appendChild(annArea);
    annArea.innerHTML = `<h2 class="section-heading">${esc(annTitle)}</h2><div class="loading">載入公告資料中</div>`;
    const db = await getNewsDB();
    const byId = {};
    db.forEach(x => { if (x.wpid) byId[x.wpid] = x; });
    let ahtml = `<h2 class="section-heading">${esc(annTitle)} <span class="section-count">${blocks['公告'].length} 則</span></h2>`;
    blocks['公告'].forEach(r => {
      const title = String(data.at(r,'標題')).trim();
      const url   = String(data.at(r,'內容/路徑')).trim();
      if (!title) return;
      const m = url.match(/goTo\('[^']*\/(\d+)'\)/);
      const item = m ? byId[m[1]] : null;
      if (item) {
        ahtml += newsItemHTML(item, false);
      } else {
        ahtml += `<div class="news-item"><a class="news-item-row" style="text-decoration:none" ${cardLinkAttrs(url)}>
  <div class="news-item-title">${esc(title)}</div>
  <div class="news-item-date">→</div>
</a></div>`;
      }
    });
    annArea.innerHTML = ahtml;
  }
}

/* ── 連結卡片頁（linkcards） ── */
function renderLinkCards(area, sheets, sheetName, page) {
  const data = sheetDataRows(sheets[sheetName], ['標題','URL']);
  const heading = page.cfg['頁首大標題'] || page.label || sheetName;
  const desc = page.cfg['說明文字'] || '';

  let html = `<h2 class="section-heading">${esc(heading)} <span class="section-count">${data.rows.filter(r => String(data.at(r,'URL')).trim()).length} 項</span></h2>`;
  if (desc) html += `<p style="color:var(--muted);font-size:.88rem;margin:-12px 0 20px">${esc(desc)}</p>`;
  html += '<div class="portal-cards">';
  data.rows.forEach(r => {
    const title = String(data.at(r,'標題')).trim();
    const url   = String(data.at(r,'URL')).trim();
    const note  = String(data.at(r,'說明')).trim();
    if (!title) return;
    if (!url) {   /* 沒有網址＝告示：整列顯示、不能點；說明裡的信箱改用防蒐集寫法 */
      const text = note.split(/([\w.+-]+@[\w.-]+\w)/).map((x,k) => k % 2 ? emailSpan(x) : esc(x)).join('');
      html += `<div class="portal-card portal-notice"><div><div class="portal-card-title">${esc(title)}</div>${note ? `<div class="portal-card-desc">${text}</div>` : ''}</div></div>`;
      return;
    }
    const isPdf = /\.pdf(\?|$)/i.test(url);
    html += `<a class="portal-card" ${cardLinkAttrs(url)}>
  <div><div class="portal-card-title">${isPdf ? '📄 ' : ''}${esc(title)}</div>${note ? `<div class="portal-card-desc">${esc(note)}</div>` : ''}</div>
  <div class="portal-card-arrow">→</div>
</a>`;
  });
  html += '</div>';
  area.innerHTML = html;
}

/* 取得公告總庫資料（任一已載入分區中含「公告總庫」工作頁者） */
async function getNewsDB() {
  const find = () => {
    for (const sec of SECTIONS.filter(s => s.show)) {
      const d = DATA[sec.key];
      if (d && d['公告總庫']) return d['公告總庫'];
    }
    return null;
  };
  let ws = find();
  if (!ws) {
    await Promise.allSettled(Object.values(LOADP));
    ws = find();
  }
  return ws ? parseNewsSheet(ws) : [];
}

/* ── newslist：條列式公告清單頁（依工作頁的 goTo WP-ID 從公告總庫撈完整內容） ── */
async function renderNewsListPage(area, sheets, sheetName, page) {
  const data = sheetDataRows(sheets[sheetName], ['標題','URL']);
  const heading = page.cfg['頁首大標題'] || page.label || sheetName;
  const desc = page.cfg['說明文字'] || '';

  area.innerHTML = '<div class="loading">載入公告資料中</div>';
  const db = await getNewsDB();
  const byId = {};
  db.forEach(r => { if (r.wpid) byId[r.wpid] = r; });

  let html = `<h2 class="section-heading">${esc(heading)} <span class="section-count">${data.rows.length} 則</span></h2>`;
  if (desc) html += `<p style="color:var(--muted);font-size:.88rem;margin:-12px 0 20px">${esc(desc)}</p>`;

  data.rows.forEach(r => {
    const title = String(data.at(r,'標題')).trim();
    const url   = String(data.at(r,'URL')).trim();
    if (!title) return;
    const m = url.match(/goTo\('[^']*\/(\d+)'\)/);
    const item = m ? byId[m[1]] : null;
    if (item) {
      /* 公告總庫有資料 → 完整條列卡片（含日期、可展開內文與連結） */
      html += newsItemHTML(item, false);
    } else {
      /* 無對應公告 → 簡單列，點擊依 URL 行為 */
      html += `<div class="news-item"><a class="news-item-row" style="text-decoration:none" ${cardLinkAttrs(url)}>
  <div class="news-item-title">${esc(title)}</div>
  <div class="news-item-date">→</div>
</a></div>`;
    }
  });

  area.innerHTML = html;
}

function renderEmi(area, sheets, sheetName) {
  const ws = sheets[sheetName];
  if (!ws || !ws.length) { area.innerHTML = '<div class="error-msg">找不到 EMI 資料工作頁</div>'; return; }

  const CAT_CLS = { '教師專區':'teacher', '學生專區':'student', '助教專區':'ta', '資源連結':'resource' };

  const rows = ws.filter(r => {
    const cat = String(r['分類']||'').trim();
    if (!cat || cat === '分類' || cat === '［說明］') return false;
    return isOn(r['啟用']);
  });

  const groupOrder = [], groupMap = {};
  rows.forEach(r => {
    const cat = String(r['分類']||'').trim();
    const name= String(r['名稱']||'').trim();
    const url = String(r['URL']  ||'').trim();
    if (!cat || !name || !url) return;
    if (!groupMap[cat]) { groupMap[cat]=[]; groupOrder.push(cat); }
    groupMap[cat].push({ name, url });
  });

  if (!groupOrder.length) {
    area.innerHTML = '<div class="error-msg">EMI 資料為空，請確認工作頁格式正確。</div>';
    return;
  }

  let html = '<div class="emi-wrap">';
  groupOrder.forEach(cat => {
    const cls = CAT_CLS[cat] || 'resource';
    html += `<div class="emi-cat-section emi-cat-${esc(cls)}">`;
    html += `<div class="emi-cat-title">${esc(cat)}</div>`;
    html += `<div class="emi-cat-div"></div>`;
    html += '<div class="emi-links-grid">';
    groupMap[cat].forEach(({ name, url }) => {
      html += `<a class="emi-link-card" ${cardLinkAttrs(url)}><div class="emi-link-name">${esc(name)}</div><div class="emi-link-arrow">→</div></a>`;
    });
    html += '</div></div>';
  });
  html += '</div>';
  area.innerHTML = html;
}

/* ════════════════════════════════════════════════════
   INIT
════════════════════════════════════════════════════ */
async function init() {
  /* 補捉 app.js 載入前就已失敗的靜態圖（如 logo）：補發一次 error 事件交由委派處理 */
  document.querySelectorAll('img[data-onerr]').forEach(img => {
    if (img.complete && img.naturalWidth === 0) img.dispatchEvent(new Event('error'));
  });
  /* 系徽返回獨立首頁。 */
  const logoHome = document.getElementById('site-logo-home');
  if (logoHome) logoHome.addEventListener('click',e=>{
    e.preventDefault();closeMobileNav();closeModal();navigateHome();window.scrollTo(0,0);
  });
  /* 雙語：自初始 hash 判定語言（在任何渲染之前），並綁定切換鈕 */
  const __init_lang = parseLangHash(location.hash.replace('#',''));
  if (__init_lang.en) { LANG = 'en'; document.documentElement.lang = 'en'; }
  document.querySelectorAll('[data-footer-lang]').forEach(el => { el.hidden = el.dataset.footerLang !== LANG; });   /* 直接開英文網址時,頁尾政策連結也要是英文 */
  if (logoHome) logoHome.href = LANG === 'en' ? './#en/home' : './#home';
  const __lb = document.getElementById('lang-toggle');
  if (__lb) { __lb.textContent = LANG === 'en' ? '中' : 'EN';
    __lb.onclick = async () => {
      // 切換語言前先記住正在看的教師，換頁後由 openPendingDetail() 開回同一位。
      const detail = activeFacultyDetail ? { ...activeFacultyDetail } : null;
      setLang(LANG !== 'en');
      if (curSection==='home') { navigateHome(); return; }
      let sec = curSection;
      if (!SECTIONS.find(s => s.show && s.key === sec)) sec = SECTIONS.find(s => s.show)?.key;
      const pgs = getPages(sec) || [];
      const pg = (sec === curSection && curPageId && pgs.find(p => p.id === curPageId)) ? curPageId : pgs[0]?.id;
      if (pg) {
        if (detail && detail.sectionKey === sec && detail.pageId === pg) newsPendingParam = detail.key;
        await navigateTo(sec, pg);
      }
    }; }

  document.getElementById('list-view').innerHTML = `<div class="loading">${t('讀取設定檔與資料中')}</div>`;

  physicsFooter();
  await applyWebsiteConfig();
  if (LANG === 'en') applyLangToSections();

  /* 全部 xlsx 同時開始載入（不互相等待）；Promise 存入 LOADP */
  SECTIONS.filter(s => s.show).forEach(sec => {
    LOADP[sec.key] = loadXlsx(sec.xlsxFile)
      .then(d => {
        if (LANG === 'en') overlayRows(d, true);
        DATA[sec.key] = d;
        const vb = document.getElementById('vb-text');   /* 防呆：徽章缺失不可拖垮資料載入 */
        if (vb && vb.textContent === '載入中…')
          setVersionBadge(d._lastMod);
      })
      .catch(e => {
        DATA[sec.key] = { '頁面設定':[] };
        console.warn('Failed to load', sec.xlsxFile, e.message);
      });
  });

  /* 決定首頁目標分區（hash 優先，否則第一個分區） */
  const [rawSec, rawPg, hashSub] = __init_lang.seg;
  const hashSec = decSeg(rawSec), hashPg = decSeg(rawPg);
  if (hashSub) newsPendingParam = decSeg(hashSub);
  const showHome = !hashSec || hashSec==='home';
  let targetKey = showHome ? null : (SECTIONS.find(s => s.show && s.key === hashSec)?.key
               || SECTIONS.find(s => s.show)?.key);
  if (showHome) { buildNav(); navigateHome(); }

  /* 只等目標分區載完就先渲染（小檔案幾百 ms 內完成，不被公告 1.7MB 拖慢） */
  if (targetKey) {
    try { await LOADP[targetKey]; } catch(_) {}
    buildNav();
    const pages = getPages(targetKey);
    const pg = (hashSec === targetKey && hashPg && pages.find(p => p.id === hashPg)) ? hashPg
             : (pages[0]?.id);
    if (pg) navigateTo(targetKey, pg);
  }

  /* 其餘分區於背景載完後重建導覽列（補齊下拉子選單） */
  Promise.allSettled(Object.values(LOADP)).then(() => buildNav());

  window.addEventListener('popstate', () => {
    if (researchOpen) { researchOpen = false; closeModal(); }   /* 上一頁／下一頁：先收彈窗，網址由瀏覽器決定 */
    const { en, seg } = parseLangHash(location.hash.replace('#',''));
    if (en !== (LANG === 'en')) setLang(en);
    const [rawSec, rawPg, sub] = seg;
    const sec = decSeg(rawSec), pg = decSeg(rawPg);
    newsPendingParam = sub ? decSeg(sub) : '';
    if (!sec || sec==='home') { navigateHome(); return; }
    const s = SECTIONS.find(s => s.show && s.key === sec);
    if (s && pg) navigateTo(sec, pg);
    else if (!s || !pg) {                       /* 語言切換或不完整 hash → 導向可見首頁 */
      const fk = SECTIONS.find(x => x.show)?.key;
      const fp = fk && getPages(fk)[0]?.id;
      if (fk && fp) navigateTo(fk, fp);
    }
  });
}

const physicsLinks = {
  "foot": [
    [
      "https://www.ncu.edu.tw/",
      "國立中央大學",
      "NCU"
    ],
    [
      "https://ncu.edu.tw/asc",
      "國立中央大學校友服務網",
      "Alumni Service Center"
    ],
    [
      "https://in.ncu.edu.tw/~ncunet/",
      "國立中央大學校友總會",
      "Alumni Association"
    ],
    [
      "https://ncu.edu.tw/asc/distinguished/distinguished_newest.php",
      "國立中央大學傑出校友網站",
      "Distinguished Alumni"
    ],
    [
      "https://rd.ncu.edu.tw/p/412-1012-2491.php?Lang=zh-tw",
      "加強實質審查期刊專區",
      "Journal Review"
    ],
    [
      "https://computers.phy.ncu.edu.tw/",
      "物理系電腦室（IP 申請）",
      "Computer Center / IP"
    ],
    [
      "https://careercenter.ncu.edu.tw/",
      "國立中央大學職涯發展中心",
      "Career Center"
    ],
    [
      "https://sites.google.com/view/ncugpe/首頁",
      "普通物理實驗室",
      "General Physics Lab"
    ],
    [
      "https://m.facebook.com/groups/ncuphy.alumni/",
      "系友會Facebook",
      "Physics Alumni Facebook"
    ],
    [
      "https://www.youtube.com/channel/UCh5TUbH4sJ6ol3fG3qhUT6A/featured",
      "YouTube",
      "YouTube"
    ],
    [
      "files/guide/vi.html",
      "Tiếng Việt",
      "Tiếng Việt"
    ]
  ],
  "fields": [
    [
      "天文物理",
      "Astrophysics",
      [
        "陳俞融",
        "陳文屏",
        "瞿怡仁"
      ]
    ],
    [
      "科學教育",
      "Science Education",
      [
        "朱慶琪",
        "鄭劭家"
      ]
    ],
    [
      "重力與高能物理",
      "Gravity and High Energy Physics",
      [
        "陳江梅",
        "余欣珊",
        "郭家銘",
        "瞿怡仁",
        "張元翰",
        "章文箴",
        "江祖永",
        "井上優貴",
        "林伯儒"
      ]
    ],
    [
      "原分子與光學",
      "Atomic, Molecular and Optical Physics",
      [
        "陳俞融",
        "鄭王曜",
        "廖文德"
      ]
    ],
    [
      "軟凝態與生物物理",
      "Soft Matter and Biophysics",
      [
        "伊林",
        "黎璧賢",
        "曹恒光",
        "陳宣毅",
        "陳賜原",
        "田溶根",
        "羅健榮",
        "薛雅薇",
        "李紀倫",
        "林耿慧",
        "李明道",
        "温福來",
        "胡皓為"
      ]
    ],
    [
      "電漿與強場雷射物理",
      "Plasma and High-Field Laser Physics",
      [
        "伊林",
        "陳仕宏",
        "白植豪",
        "朱旭新",
        "林明緯",
        "黃振崗"
      ]
    ],
    [
      "凝態物理",
      "Condensed Matter Physics",
      [
        "楊仲準",
        "郭明庭",
        "羅夢凡",
        "陸大安",
        "唐毓慧",
        "陳永富",
        "徐翰",
        "林孟凱",
        "粘正勳",
        "陳炯豪",
        "李昭融"
      ]
    ]
  ],
  "links": {
    "course_ug": [
      [
        "files/guide/map18.pdf",
        "大學部課程地圖",
        "Undergraduate curriculum"
      ],
      [
        "files/guide/EMI課程地圖_115學年度.pdf",
        "115 學年度 EMI 課程地圖",
        "2026–27 EMI map"
      ]
    ],
    "course_pg": [
      [
        "files/guide/map20.pdf",
        "研究所課程地圖",
        "Graduate curriculum"
      ],
      [
        "https://cis.ncu.edu.tw/Course/main/news/announce",
        "選課系統",
        "Course registration"
      ],
      [
        "files/guide/EMI課程地圖_115學年度.pdf",
        "115 學年度 EMI 課程地圖",
        "2026–27 EMI map"
      ]
    ],
    "space": [
      [
        "files/introduction/regulations/safety/機械工廠-安全衛生工作守則.pdf",
        "安全衛生工作守則",
        "Occupational Safety and Health Regulations for the Machine Shop"
      ],
      [
        "files/introduction/regulations/safety/機械工廠-圓鋸機操作標準說明書.pdf",
        "圓鋸機操作標準說明書",
        "Circular Saw Standard Operating Procedure"
      ],
      [
        "files/introduction/regulations/safety/機械工廠-車床操作標準說明書.pdf",
        "車床操作標準說明書",
        "Lathe Standard Operating Procedure"
      ],
      [
        "files/introduction/regulations/safety/機械工廠-鋸床操作標準說明書.pdf",
        "鋸床操作標準說明書",
        "Sawing Machine Standard Operating Procedure"
      ],
      [
        "files/introduction/regulations/safety/機械工廠-鑽床操作標準說明書.pdf",
        "鑽床操作標準說明書",
        "Drill Press Standard Operating Procedure"
      ],
      [
        "files/introduction/regulations/safety/機械工廠-氬焊機電焊機操作標準說明書.pdf",
        "氬焊機電焊機操作標準說明書",
        "TIG Welding and Arc Welding Machine Standard Operating Procedure"
      ],
      [
        "files/introduction/regulations/safety/機械工廠-帶鋸機標準說明書.pdf",
        "帶鋸機標準說明書",
        "Band Saw Standard Operating Procedure"
      ]
    ],
    "program": [
      [
        "files/introduction/regulations/graduate/國立中央大學物理學系與中央研究院合作辦理國際研究生學程修業辦法111.01.12教務會議通過.pdf",
        "TIGP 修業辦法",
        "TIGP degree requirements"
      ]
    ]
  }
};
function physicsNav(entries,name,footer=false){
 const nav=document.createElement('nav');
 nav.setAttribute('aria-label',name);
 nav.style.cssText='display:flex;flex-wrap:wrap;gap:10px 18px;align-items:center;line-height:1.55;'+(footer?'justify-content:center;max-width:1080px;margin:0 auto 18px;padding-bottom:18px;border-bottom:1px solid #496274':'background:#edf6f7;border-left:4px solid #00869a;padding:14px 18px;margin:0 0 24px');
 for(const [url,zh,en] of entries){
  const a=document.createElement('a');
  a.textContent=LANG==='en'?en:zh;a.href=url;
  a.target='_blank';a.rel='noopener noreferrer';
  a.style.cssText='text-decoration:underline;text-underline-offset:4px;overflow-wrap:anywhere;color:'+(footer?'#effaff':'#005d70');
  nav.append(a);
 }
 return nav;
}
function physicsFooter(){
 const f=document.getElementById('footer-nav');
 if(!f)return;
 document.getElementById('physics-quicklinks')?.remove();
 const n=physicsNav(physicsLinks.foot,LANG==='en'?'Quick links':'常用連結',true);
 n.id='physics-quicklinks';f.prepend(n);
}
function physicsResources(area,layout,section,page){
 const en=LANG==='en',h=area.querySelector('h2');
 const put=n=>h?h.after(n):area.prepend(n);
 const entries=physicsLinks.links[layout];
 if(entries && section==='student'){
  const nav=physicsNav(entries,en?'Related resources':'相關資源');
  if(layout==='space'){
   const label=document.createElement('strong');
   label.textContent=en?'Machine shop safety':'機械工廠安全與操作';
   nav.prepend(label);
  }
  put(nav);
 }
 if(layout==='scholarship' && !en){
  const btn=document.createElement('button');btn.type='button';btn.textContent='查看獎學金公告 ↓';
  btn.style.cssText='color:white;background:#006979;border:none;padding:11px 18px;border-radius:5px;cursor:pointer;font:inherit;margin-bottom:18px';
  btn.onclick=()=>{const head=area.querySelector('#schol-news-count')?.parentElement;if(head){head.tabIndex=-1;head.focus({preventScroll:true});head.scrollIntoView({block:'center'});}};
  put(btn);
 }
 if(section!=='faculty'||page.id!=='faculty')return;
 const bar=document.createElement('div'),label=document.createElement('label'),sel=document.createElement('select'),status=document.createElement('span');
 bar.style.cssText='display:flex;align-items:center;gap:12px;flex-wrap:wrap;margin-bottom:22px';
 label.textContent=en?'By research field':'依領域別';label.htmlFor=sel.id='physics-fields';
 sel.style.cssText='max-width:100%;font:inherit;padding:8px;border-radius:4px;color:#19384b;background:white;border:1px solid #59939e';
 status.setAttribute('role','status');
 const cards=Array.from(area.querySelectorAll('.faculty-card'));
 const names=cards.map(c=>{const r=DATA.faculty['師資'][+c.dataset.idx];return String(r?.['\u0000zh']?.['姓名']||r?.['姓名']||c.querySelector('h3').textContent).replace(/\s/g,'')});
 sel.add(new Option(en?'All fields':'全部領域',''));
 const groups=physicsLinks.fields.slice();
 groups.push(['其他／未分類','Other / unclassified',names.filter(n=>!physicsLinks.fields.some(g=>g[2].includes(n)))]);
 groups.forEach(([zh,eng,list],i)=>{if(names.some(n=>list.includes(n)))sel.add(new Option(en?eng:zh,String(i)))});
 sel.onchange=()=>{
  let count=0;
  cards.forEach((c,i)=>{const ok=sel.value===''||groups[+sel.value][2].includes(names[i]);c.style.display=ok?'':'none';if(ok)count++});
  status.textContent=sel.value===''?'':(en?'Showing ':'顯示 ')+count+' / '+cards.length;
 };
 bar.append(label,sel,status);put(bar);
}

init();
