/**
 * ATOM connect — ระบบหลังบ้าน (Google Apps Script + Google Sheet)
 * ---------------------------------------------------------------
 * วางโค้ดนี้ทั้งไฟล์ใน Apps Script ของ Google Sheet ที่จะใช้เก็บงาน
 * แล้วแก้ 2 บรรทัดด้านล่างนี้ (หรือปล่อยว่างก็ได้)
 */
const OWNER_EMAIL = '';   // อีเมลเริ่มต้นที่รับแจ้งเตือน (ว่าง = อีเมลบัญชี Google นี้) · เปลี่ยนทีหลังได้ในแท็บ "จัดการระบบ" ของเว็บ ไม่ต้องแก้ตรงนี้
const SITE_URL    = 'https://atom-connect.pages.dev/';   // ลิงก์เว็บบน GitHub เช่น https://ชื่อผู้ใช้.github.io/atom-connect/ (ใส่แล้วจะมีลิงก์ในอีเมล)

/* ===== ไม่ต้องแก้ส่วนล่างนี้ ===== */
const API_VERSION = '1.14.0';   // ต้องตรงกับ APP_VER ใน index.html (เวอร์ชันแบบเกม MAJOR.MINOR.PATCH)
const COLS = ['jobs', 'reviews', 'briefs', 'audit', 'meta'];
const URG_TH = { very: 'ด่วนมาก', urgent: 'ด่วน', normal: 'ปกติ' };

function sheet_(col) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSpreadsheetTimeZone() !== 'Asia/Bangkok') ss.setSpreadsheetTimeZone('Asia/Bangkok');   // เวลาในชีตเป็นเวลาไทย
  let s = ss.getSheetByName(col);
  if (!s) { s = ss.insertSheet(col); s.appendRow(['id', 'updatedAt', 'json']); }
  return s;
}
function all_(col) {
  const v = sheet_(col).getDataRange().getValues(), out = [];
  for (let i = 1; i < v.length; i++) { try { out.push(JSON.parse(v[i][2])); } catch (e) {} }
  return out;
}
function find_(col, id) {
  const s = sheet_(col), v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) === id) { try { return { row: i + 1, doc: JSON.parse(v[i][2]) }; } catch (e) { return { row: i + 1, doc: {} }; } }
  }
  return null;
}
function save_(col, id, doc, row) {
  const s = sheet_(col), vals = [id, new Date(), JSON.stringify(doc)];
  if (row) s.getRange(row, 1, 1, 3).setValues([vals]); else s.appendRow(vals);
}
/* ===== แต่ละคนมีพื้นที่ของตัวเอง =====
 * รหัสผ่าน (ตั้งใน Apps Script > การตั้งค่าโปรเจกต์ > คุณสมบัติของสคริปต์):
 *   ADMIN_KEY       = ผู้ดูแลระบบ (บัญชีแยก ไม่ใช่ของใครคนใดคนหนึ่ง) เข้าได้ทุกบัญชี เปิด/ปิดรายชื่อผู้รับงาน
 *   KEY_donkka      = รหัสของดลกมล (จัดการได้เฉพาะงานของตัวเอง เหมือนคนอื่น)
 *   KEY_sujirasri   = รหัสของสุจิรา (คนอื่นก็ใช้ KEY_ ตามด้วยชื่อผู้ใช้อีเมล มข. เช่น KEY_nakam)
 * การแสดงชื่อในหน้าสั่งงาน เปิด/ปิดได้ในเว็บ เฉพาะผู้ดูแลระบบ (เก็บใน meta/people)
 * บันทึกการทำงานทุกรายการ ระบบใส่ "by" (ใครทำ) ให้เอง ปลอมจากหน้าเว็บไม่ได้
 */
const STAFF_LIST = [
  ['donkka', 'ดลกมล กาญจนางกูร', 'AT'], ['sujirasri', 'สุจิรา ศรีสวัสดิ์', 'SJ'],
  ['sanucha', 'ผศ.ดร.อนุชา โสมาบุตร', 'SA'], ['narich', 'รศ.ดร.นรินทร์ ชมภูพวง', 'NR'], ['natnpa', 'รศ.ดร.นาฏนภา หีบแก้ว ปัดชาสุวรรณ์', 'NN'],
  ['kritse', 'ผศ.ดร.กฤษฎางค์ เสนาวงษ์', 'KS'], ['anchso', 'อ.ดร.อัญชนา สมดี', 'AC'], ['alonph', 'อ.ดร.อลงกรณ์ ผาผง', 'AL'],
  ['sunsch', 'อ.ดร.ศันสนีย์ ชุมพลบัญชร', 'SS'], ['pakvth', 'อ.ดร.ภัควิรุฬห์ ถือสมบัติ', 'PK'], ['chanwi', 'อ.ดร.จันทร์ทิวา วิกรัยพัฒน์', 'CW'],
  ['pajawi', 'อ.ดร.เบญญาภา ศรีสว่างวงศ์', 'PJ'], ['samaka', 'อ.สมาพร กอบุตร', 'SM'], ['tanoch', 'อ.ถนอมศักดิ์ ไชยคำ', 'TN'],
  ['parisa', 'อ.ดร.ปริยากร สงวนกิตติพันธุ์', 'PR'], ['korrat', 'อ.ดร.กรวัฒน์ อรรถโสภา', 'KR'], ['kamokoo', 'อ.ดร.กมลวรรณ คุ้มพุฒ', 'KM'],
  ['pnattapong', 'ณัฐพงษ์ เพชรดีทน', 'NP'], ['nakam', 'นวรัตน์ กำลังเลิศ', 'NK'], ['phatchanee', 'พัชนี สมพงษ์', 'PC'],
  ['saornr', 'อรฤดี ศรีเสน', 'OR'], ['ruthai', 'ฤทัยรัตน์ ศรีธรรมวงษ์', 'RT'], ['sunion', 'สุนิสา อ่อนตา', 'SU'],
  ['chulaluk', 'จุฬาลักษณ์ ธรรมวรรณ', 'CL'], ['sutako', 'สุธาสินี โคตรสีทา', 'ST'], ['chakkarin', 'จักรินทร์ ศิลารัตน์', 'CK'],
  ['patspr', 'ภัสราภรณ์ พรหมเทพ', 'PS'], ['piysan', 'ปิยะธิดา ศานติสิริรัฐ', 'PY'], ['chaile', 'ชัยมงคล เล่งตระกูล', 'CM']
];
const STAFF = {};
STAFF_LIST.forEach(x => { STAFF[x[0]] = { name: x[1], pfx: x[2], mail: x[0] === 'donkka' ? '' : x[0] + '@kku.ac.th' }; });
const PEOPLE_DEF = { donkka: true, sujirasri: true };   // ค่าเริ่มต้น: คนอื่นซ่อนไว้ก่อน
function people_() { const m = find_('meta', 'people'); return (m && m.doc && m.doc.show) ? m.doc : { show: PEOPLE_DEF }; }
const shown_ = (pp, k) => k === 'donkka' || !!(pp.show || {})[k];
const ownerOf_ = d => (d && STAFF[d.to]) ? d.to : 'donkka';
const sid_ = k => k === 'donkka' ? 'state' : 'state_' + k;
/* คืนค่า '*' = ผู้ดูแลระบบ, คีย์ของคน, หรือ '' = ไม่ใช่แอดมิน */
function who_(key) {
  if (!key) return '';
  const p = PropertiesService.getScriptProperties(), k = String(key);
  const all = p.getProperties(), m = all.ADMIN_KEY; if (m && k === m) return '*';
  for (const s in STAFF) { const v = all['KEY_' + s]; if (v && k === v) return s; }
  return '';
}
const owns_ = (who, d) => who === '*' || (!!who && ownerOf_(d) === who);
function notifyFor_(k) {
  const p = PropertiesService.getScriptProperties();
  if (k && k !== 'donkka') return p.getProperty('NOTIFY_' + k) || STAFF[k].mail;
  return p.getProperty('NOTIFY_EMAIL') || OWNER_EMAIL || Session.getEffectiveUser().getEmail();
}
function toFor_(job) { return notifyFor_(ownerOf_(job)); }
function notifyTo_() { return notifyFor_('donkka'); }
function cleanEmails_(v) {
  const list = String(v || '').split(/[,\s;]+/).map(x => x.trim()).filter(Boolean);
  if (!list.length || list.length > 3) throw new Error('ใส่อีเมล 1–3 อีเมล คั่นด้วยเครื่องหมายจุลภาค');
  list.forEach(x => { if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(x)) throw new Error('รูปแบบอีเมลไม่ถูกต้อง: ' + x); });
  return list.join(',');
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet() { return out_({ ok: true, service: 'ATOM connect' }); }

function doPost(e) {
  const raw = (e && e.postData && e.postData.contents) || '';
  if (raw.length > 60000) return out_({ ok: false, error: 'ข้อมูลยาวเกินไป' });
  let b; try { b = JSON.parse(raw); } catch (x) { return out_({ ok: false, error: 'bad request' }); }
  const who = who_(b.key), admin = !!who;
  try {
    if (b.a === 'pull') {
      const jobs = all_('jobs'), states = {}, meta = {};
      all_('meta').forEach(m => { if (m && m.id) meta[m.id] = m; });
      for (const k in STAFF) { if (meta[sid_(k)]) states[k] = meta[sid_(k)]; }
      const people = (meta.people && meta.people.show) ? meta.people : { show: PEOPLE_DEF };
      const r = { ok: true, ver: API_VERSION, now: Date.now(), admin: admin, who: who, people: { show: people.show }, jobs: jobs.filter(j => !j.trash || owns_(who, j)), reviews: all_('reviews'), states: states, state: states.donkka || null };
      if (admin) {
        const mine = {}; jobs.forEach(j => { if (owns_(who, j)) mine[j.id] = 1; });
        r.briefs = {}; all_('briefs').forEach(x => { if (mine[x.id]) r.briefs[x.id] = x; });
        r.audit = all_('audit').filter(a => who === '*' || (a.to || 'donkka') === who);
        r.notify = {}; for (const k in STAFF) if (owns_(who, { to: k })) r.notify[k] = notifyFor_(k);
      }
      return out_(r);
    }
    if (b.a === 'put') return out_(put_(b, who));
    if (b.a === 'del') {
      if (!admin) throw new Error('admin only');
      return out_(del_(b, who));
    }
    if (b.a === 'deliver') {
      if (!admin) throw new Error('admin only');
      return out_(deliver_(b, who));
    }
    if (b.a === 'setNotify' || b.a === 'testNotify') {
      const k = STAFF[b.to] ? b.to : (who !== '*' ? who : 'donkka');
      if (!owns_(who, { to: k })) throw new Error('admin only');
      if (b.a === 'setNotify') {
        const v = cleanEmails_(b.email);
        PropertiesService.getScriptProperties().setProperty(k === 'donkka' ? 'NOTIFY_EMAIL' : 'NOTIFY_' + k, v);
        return out_({ ok: true, notifyEmail: v });
      }
      MailApp.sendEmail({ to: notifyFor_(k), subject: '[ATOM connect] ทดสอบอีเมลแจ้งเตือน', name: 'ATOM connect',
        body: 'ถ้าได้รับอีเมลนี้ แปลว่าการแจ้งเตือนงานใหม่ส่งมาที่อีเมลนี้ได้แล้ว' + (SITE_URL ? '\n\nเปิดคิวงาน: ' + SITE_URL : '') });
      return out_({ ok: true, notifyEmail: notifyFor_(k) });
    }
  } catch (x) { return out_({ ok: false, error: String((x && x.message) || x) }); }
  return out_({ ok: false, error: 'unknown action' });
}

function put_(b, who) {
  const admin = !!who;
  const col = b.col, id = String(b.id || ''), d = b.data;
  if (COLS.indexOf(col) < 0 || !/^[\w-]{1,40}$/.test(id) || !d || typeof d !== 'object' || Array.isArray(d)) throw new Error('bad input');
  d.id = id;
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ex = find_(col, id);
    if (col === 'meta' && id === 'people') {   // เปิด/ปิดชื่อในหน้าสั่งงาน: เฉพาะผู้ดูแลระบบ
      if (who !== '*') throw new Error('admin only');
      const show = {}; Object.keys(d.show || {}).forEach(k => { if (STAFF[k] && d.show[k]) show[k] = true; });
      show.donkka = true;
      const doc = { id: 'people', show: show };
      save_(col, id, doc, ex && ex.row); return { ok: true, doc: doc };
    }
    if (col === 'meta') {
      const k = id === 'state' ? 'donkka' : id.replace(/^state_/, '');
      if (!admin || !STAFF[k] || id !== sid_(k) || !owns_(who, { to: k })) throw new Error('admin only');
      save_(col, id, d, ex && ex.row); return { ok: true, doc: d };
    }
    if (col === 'jobs') {
      if (admin && (!owns_(who, d) || (ex && !owns_(who, ex.doc)))) throw new Error('admin only');
      if (!STAFF[d.to]) delete d.to;
      if (!ex && !admin && !shown_(people_(), ownerOf_(d))) throw new Error('not available');   // คนที่ซ่อนอยู่ รับงานใหม่ไม่ได้
      if (ex) {
        const cxq = !admin && requesterCxOk_(ex.doc, d);
        if (!admin && !cxq && !requesterRevOk_(ex.doc, d)) throw new Error('admin only');
        save_(col, id, d, ex.row);
        if (cxq) notifyCx_(d); else if (!admin) notifyRev_(d);   // คนสั่งงานขอแก้ไข: ส่งอีเมลแจ้งทันที
        return { ok: true, doc: d };
      }
      const jobs = all_('jobs');
      if (!admin) { d.status = 'pending'; d.revs = []; d.files = []; }
      if (!admin) {   // ประเภทงานที่ปิดรับ (ล็อก/ซ่อน) ส่งเข้ามาไม่ได้
        const st = find_('meta', sid_(ownerOf_(d))), sv = (st && st.doc.svc) || {}, k = d.portal === 'free' ? 'free' : d.cat;
        const v = sv[k] || (k === 'free' && st && st.doc.freeOpen === false ? 'locked' : 'open');
        if (v !== 'open') throw new Error('service closed');
      }
      const max = Math.max.apply(null, [100].concat(jobs.map(j => +j.num || 0)));
      if (!(+d.num > 100) || jobs.some(j => +j.num === +d.num)) d.num = max + 1;
      if (d.portal === 'free') d.freeNo = jobs.filter(j => j.portal === 'free').length + 1;
      const now = Date.now();
      const back = admin && d.backfill === true && +d.createdAt > 0 && +d.createdAt <= now;   // แอดมินบันทึกงานย้อนหลัง: ใช้วันที่สั่งจริง
      if (!admin) delete d.backfill;
      if (!back && (!(+d.createdAt) || Math.abs(+d.createdAt - now) > 10 * 60 * 1000)) d.createdAt = now;
      d.code = newCode_(jobs, +d.createdAt, d.portal, ownerOf_(d));
      save_(col, id, d); return { ok: true, doc: d };
    }
    if (ex && !admin) throw new Error('exists');
    if (col === 'briefs') {
      const job = find_('jobs', id);
      if (!job) throw new Error('no job');
      if (ex && !owns_(who, job.doc)) throw new Error('admin only');
      d.code = job.doc.code;
      save_(col, id, d, ex && ex.row);
      if (!ex && !job.doc.backfill) notify_(job.doc, d);   // งานย้อนหลังไม่ต้องส่งอีเมลแจ้งเตือน
      return { ok: true, doc: d };
    }
    if (col === 'audit') {   // ใครทำ: ระบบใส่ให้เอง เก็บเป็นหลักฐาน
      if (admin && who !== '*') d.to = who;
      d.by = who === '*' ? 'ผู้ดูแลระบบ' : admin ? STAFF[who].name : 'ผู้สั่งงาน (ผ่านหน้าเว็บ)';
      d.at = Date.now();
    }
    save_(col, id, d, ex && ex.row); return { ok: true, doc: d };   // reviews, audit
  } finally { lock.releaseLock(); }
}

/* คนสั่งงานขอแก้ไขได้ (+1 Rev) แต่เปลี่ยนส่วนอื่นของงานไม่ได้ */
function stable_(x) {
  if (Array.isArray(x)) return '[' + x.map(stable_).join(',') + ']';
  if (x && typeof x === 'object') return '{' + Object.keys(x).sort().map(k => JSON.stringify(k) + ':' + stable_(x[k])).join(',') + '}';
  return JSON.stringify(x);
}
function requesterRevOk_(o, n) {
  const strip = x => { const c = Object.assign({}, x); delete c.revs; delete c.status; return stable_(c); };
  if (strip(o) !== strip(n)) return false;
  const a = o.revs || [], r = n.revs || [];
  if (r.length !== a.length + 1 || stable_(r.slice(0, a.length)) !== stable_(a)) return false;
  if (!r[r.length - 1] || r[r.length - 1].src !== 'requester') return false;
  return n.status === o.status || n.status === 'doing';
}

/* คนสั่งงานขอยกเลิก: เพิ่ม cxReq ได้ครั้งเดียว ส่วนอื่นของงานต้องเหมือนเดิม */
function requesterCxOk_(o, n) {
  if (o.cxReq || !n.cxReq || o.status === 'done' || o.status === 'cancel' || o.trash) return false;
  const strip = x => { const c = Object.assign({}, x); delete c.cxReq; return stable_(c); };
  if (strip(o) !== strip(n)) return false;
  const q = n.cxReq;
  if (typeof q !== 'object' || Array.isArray(q) || !Array.isArray(q.reasons) || q.reasons.length > 12) return false;
  if (String(q.note || '').length > 1000 || String(q.by || '').length > 120 || !isMail_(q.email)) return false;
  return Object.keys(q).every(k => ['by', 'email', 'at', 'reasons', 'note'].indexOf(k) >= 0);
}
function notifyCx_(job) {
  try {
    const to = toFor_(job); if (!to) return;
    const q = job.cxReq || {}, why = (q.reasons || []).concat(q.note ? [q.note] : []).join('\n- ');
    const lines = ['มีคำขอยกเลิกงาน ' + job.code + ' · ' + (job.title || ''), '', 'ผู้ขอ: ' + (q.by || '-') + ' · ' + (q.email || '-'), '', 'เหตุผล:', '- ' + (why || '-'), '', 'งานยังอยู่ในคิวจนกว่าจะกดอนุมัติในหน้าจัดการระบบ'];
    if (SITE_URL) lines.push('', 'จัดการระบบ: ' + SITE_URL + '#admin');
    const o = { to: to, subject: ('[ATOM connect] ขอยกเลิกงาน ' + job.code + ' ' + (job.title || '')).slice(0, 240), body: lines.join('\n'), name: 'ATOM connect' };
    if (isMail_(q.email)) o.replyTo = String(q.email).trim();
    MailApp.sendEmail(o);
  } catch (e) { console.error(e); }
}

/* รหัสติดตาม: [GE-]AT + วัน(2) + เดือน(2) + ปี พ.ศ.(4) + ลำดับงานของวันนั้น(4) · งาน GE = GE-AT190225690001 · ฟรีแลนซ์ = AT190225690001 · นับแยกกัน (เวลาไทย) */
function newCode_(jobs, t, portal, k) {
  const tz = 'Asia/Bangkok', dt = new Date(t);
  const p = (portal === 'org' ? 'GE-' + STAFF[k || 'donkka'].pfx : 'AT') + Utilities.formatDate(dt, tz, 'ddMM') + (+Utilities.formatDate(dt, tz, 'yyyy') + 543);
  const n = jobs.reduce((m, j) => { const c = String(j.code || ''); return c.indexOf(p) === 0 ? Math.max(m, +c.slice(p.length) || 0) : m; }, 0) + 1;
  return p + ('000' + n).slice(-4);
}

function notify_(job, brief) {
  try {
    const to = toFor_(job);
    if (!to) return;
    const tz = 'Asia/Bangkok', f = t => t ? Utilities.formatDate(new Date(+t), tz, 'dd/MM/yyyy HH:mm') : '-';
    const pub = job.pub || {};
    const title = job.title || brief.headline || brief.service || brief.workType || '(ไม่มีชื่องาน)';
    const lines = [
      'มีงานใหม่เข้าคิว ATOM connect', '',
      'รหัสงาน: ' + job.code,
      'โซน: ' + (job.portal === 'free' ? 'ฟรีแลนซ์ / งานส่วนตัว' : 'งาน GE · ส่งถึง ' + STAFF[ownerOf_(job)].name),
      'ชื่องาน: ' + title,
      'ผู้สั่ง: ' + (brief.name || job.requester || '-') + (brief.dept || job.dept ? ' · ' + (brief.dept || job.dept) : ''),
      'ความด่วน: ' + (URG_TH[job.urgency] || 'ปกติ') + (job.urgentReason ? ' (' + job.urgentReason + ')' : ''),
      'วันที่ต้องใช้: ' + (pub.date || brief.date || '-'),
      'รายละเอียด: ' + String(pub.detail || brief.detail || '-').slice(0, 300),
      brief.spec ? 'สเปกงาน:\n' + String(brief.spec).slice(0, 1500) : null,
      pub.link || brief.link ? 'ลิงก์ไฟล์: ' + (pub.link || brief.link) : null,
      'ติดต่อ: ' + [brief.email, brief.phone, brief.line ? 'LINE ' + brief.line : '', brief.contact].filter(Boolean).join(' · '),
      'ส่งเมื่อ: ' + f(job.createdAt) + ' · รับเข้าระบบ: ' + f(job.receivedAt)
    ].filter(x => x !== null);
    if (SITE_URL) lines.push('', 'เปิดคิวงาน: ' + SITE_URL);
    const subject = (job.urgency === 'very' ? 'ด่วนมาก · ' : '') + '[ATOM connect] งานใหม่ ' + job.code + ' ' + title;
    MailApp.sendEmail({ to: to, subject: subject.slice(0, 240), body: lines.join('\n'), name: 'ATOM connect' });
  } catch (e) { console.error(e); }
}

const isMail_ = x => /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(String(x || '').trim());
const trackUrl_ = code => SITE_URL ? SITE_URL + '#t=' + encodeURIComponent(code) : '';

/* แอดมินลบงานถาวร: เฉพาะงานในถังขยะ งานที่ยกเลิกแล้ว หรืองานเทส (ลบบรีฟคู่กันด้วย) */
function del_(b, who) {
  const ids = (Array.isArray(b.ids) ? b.ids : []).map(String).filter(x => /^[\w-]{1,40}$/.test(x)).slice(0, 300);
  if (!ids.length) throw new Error('bad input');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const js = sheet_('jobs'), jv = js.getDataRange().getValues(), ok = {}, jr = [];
    for (let i = 1; i < jv.length; i++) {
      const id = String(jv[i][0]); if (ids.indexOf(id) < 0) continue;
      let d = {}; try { d = JSON.parse(jv[i][2]); } catch (e) {}
      if (owns_(who, d) && (d.trash || d.status === 'cancel' || d.test === true)) { ok[id] = 1; jr.push(i + 1); }
    }
    const bs = sheet_('briefs'), bv = bs.getDataRange().getValues(), br = [];
    for (let i = 1; i < bv.length; i++) if (ok[String(bv[i][0])]) br.push(i + 1);
    jr.sort((a, b) => b - a).forEach(r => js.deleteRow(r));
    br.sort((a, b) => b - a).forEach(r => bs.deleteRow(r));
    return { ok: true, deleted: Object.keys(ok).length };
  } finally { lock.releaseLock(); }
}

/* แอดมินส่งงานถึงอีเมลผู้สั่งงาน (อีเมลจากบรีฟ) */
function deliver_(b, who) {
  const job = find_('jobs', String(b.id || '')), br = find_('briefs', String(b.id || ''));
  if (!job) throw new Error('no job');
  const j = job.doc, brief = (br && br.doc) || {}, to = String(brief.email || '').trim();
  if (!owns_(who, j)) throw new Error('admin only');
  if (!isMail_(to)) throw new Error('no requester email');
  const lk = String(b.link || '').trim();
  if (!/^https:\/\//i.test(lk)) throw new Error('bad link');
  const label = String(b.label || 'ไฟล์งาน').slice(0, 40), title = j.title || brief.headline || brief.service || '(ไม่มีชื่องาน)';
  const lines = [
    'เรียน ' + (brief.name || 'ผู้สั่งงาน'), '',
    'ส่งงาน ' + label + ' ของงาน ' + j.code + ' · ' + title,
    b.msg ? '\n' + String(b.msg).slice(0, 2000) + '\n' : '',
    'ลิงก์ไฟล์งาน: ' + lk,
    b.note ? 'สิ่งที่ส่งมอบ: ' + String(b.note).slice(0, 300) : null, '',
    trackUrl_(j.code) ? 'ตรวจงานหรือขอแก้ไข (พิมพ์สิ่งที่อยากแก้ ระบบแจ้งผู้ทำงานทันที):\n' + trackUrl_(j.code) : null, '',
    STAFF[ownerOf_(j)].name + ' · ศูนย์บริการการศึกษาทั่วไป มข. · ATOM connect'
  ].filter(x => x !== null);
  const rt = toFor_(j).split(',')[0];
  MailApp.sendEmail({ to: to, subject: ('[ATOM connect] ส่งงาน ' + label + ' · ' + j.code + ' ' + title).slice(0, 240), body: lines.join('\n'), name: 'ATOM connect', replyTo: rt });
  return { ok: true, to: to.replace(/^(.{2}).*(@.*)$/, '$1…$2') };
}

/* คนสั่งงานขอแก้ไขผ่านเว็บ: แจ้งอีเมลผู้ทำงาน */
function notifyRev_(job) {
  try {
    const to = toFor_(job); if (!to) return;
    const r = (job.revs || [])[(job.revs || []).length - 1] || {}, title = job.title || '(ไม่มีชื่องาน)';
    const lines = [
      'มีคำขอแก้ไขงาน ' + job.code + ' · ' + title, '',
      'Rev ที่: ' + (r.n || (job.revs || []).length),
      'ผู้ขอแก้: ' + (r.by || '-') + (r.email ? ' · ' + r.email : ''), '',
      'รายละเอียดที่ขอแก้:', String(r.note || '-').slice(0, 3000),
      r.link ? '\nลิงก์อ้างอิง: ' + r.link : null
    ].filter(x => x !== null);
    if (trackUrl_(job.code)) lines.push('', 'เปิดงาน: ' + trackUrl_(job.code));
    const o = { to: to, subject: ((job.urgency === 'very' ? 'ด่วนมาก · ' : '') + '[ATOM connect] ขอแก้ไข Rev ' + (r.n || '') + ' · ' + job.code + ' ' + title).slice(0, 240), body: lines.join('\n'), name: 'ATOM connect' };
    if (isMail_(r.email)) o.replyTo = String(r.email).trim();
    MailApp.sendEmail(o);
  } catch (e) { console.error(e); }
}

/* กดรันฟังก์ชันนี้ 1 ครั้งตอนติดตั้ง: สร้างแท็บข้อมูล และขอสิทธิ์ส่งอีเมล */
function setup() {
  COLS.forEach(sheet_);
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('ADMIN_KEY')) Logger.log('ยังไม่ได้ตั้ง ADMIN_KEY: ไปที่ ตั้งค่าโปรเจกต์ (รูปเฟือง) > คุณสมบัติของสคริปต์ แล้วเพิ่ม ADMIN_KEY');
  Logger.log('อีเมลแจ้งเตือนจะส่งไปที่: ' + notifyTo_());
  Logger.log('เหลือโควตาส่งอีเมลวันนี้: ' + MailApp.getRemainingDailyQuota());
}
