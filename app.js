import { firebaseConfig, ADMIN_EMAILS, COURSE } from './firebase-config.js';
import { SECS, DEFAULT_GROUPS, MAX_IMGS, parseBlocks, BULLET, hasContent } from './content.js';
import { exportPptx } from './pptx.js';
import { initializeApp } from 'https://www.gstatic.com/firebasejs/10.12.2/firebase-app.js';
import { getAuth, onAuthStateChanged, GoogleAuthProvider, signInWithPopup, createUserWithEmailAndPassword, signInWithEmailAndPassword, sendEmailVerification, sendPasswordResetEmail, signOut, updateProfile } from 'https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js';
import { getFirestore, initializeFirestore, persistentLocalCache, persistentMultipleTabManager, doc, collection, onSnapshot, setDoc, updateDoc, deleteDoc, addDoc, getDocs, query, where, increment, Timestamp } from 'https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js';

const fbApp = initializeApp(firebaseConfig);
const auth = getAuth(fbApp);
let db;
try { db = initializeFirestore(fbApp, { localCache: persistentLocalCache({ tabManager: persistentMultipleTabManager() }) }); } catch (e) { db = getFirestore(fbApp); }

// LINE 內建瀏覽器無法使用 Google 登入 → 自動改用外部瀏覽器開啟
const UA = navigator.userAgent || '';
if (/\bLine\//i.test(UA) && !/openExternalBrowser=1/.test(location.search)) location.replace(location.pathname + '?openExternalBrowser=1' + location.hash);
const inApp = /\bLine\/|FBAN|FBAV|Instagram|MicroMessenger|; wv\)/i.test(UA);

/* ---------- 工具 ---------- */
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = (v) => String(v ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const okUrl = (u) => typeof u === 'string' && /^https:\/\//i.test(u);
const num = (i) => String(i + 1).padStart(2, '0');
const fmtAt = (t) => { if (!t) return ''; const d = new Date(t); return `${d.getMonth() + 1}/${d.getDate()} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`; };
const pdate = (s) => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
const fmtDate = (s) => { if (!s) return ''; const d = pdate(s); return `${d.getMonth() + 1}/${d.getDate()}（${'日一二三四五六'[d.getDay()]}）`; };
function toast(m) { const t = $('#toast'); t.textContent = m; t.classList.add('on'); clearTimeout(toast.t); toast.t = setTimeout(() => t.classList.remove('on'), 2800); }
const errText = (e) => {
  const c = (e && e.code) || '';
  return ({
    'auth/invalid-email': 'Email 格式不正確', 'auth/email-already-in-use': '這個 Email 已註冊，請直接登入', 'auth/weak-password': '密碼至少 6 個字元',
    'auth/invalid-credential': 'Email 或密碼錯誤', 'auth/wrong-password': 'Email 或密碼錯誤', 'auth/user-not-found': '查無此帳號', 'auth/too-many-requests': '嘗試太多次，請稍後再試',
    'auth/popup-closed-by-user': '登入視窗已關閉', 'auth/unauthorized-domain': '此網址尚未加入 Firebase 授權網域（請通知老師）', 'permission-denied': '沒有權限（可能已過截止時間，或不是本組成員）', 'resource-exhausted': 'Firebase 今日免費額度已用完，請通知老師', 'unavailable': '網路不穩，連不上資料庫，請稍後再試', 'auth/popup-blocked': '登入視窗被瀏覽器擋住，請允許彈出視窗後再試', 'auth/network-request-failed': '網路連線失敗，請檢查網路', 'auth/web-storage-unsupported': '這個瀏覽器不支援登入，請改用 Chrome 或 Safari', 'auth/operation-not-supported-in-this-environment': '請改用 Chrome 或 Safari 開啟網站',
  })[c] || '發生錯誤：' + (c || (e && e.message) || '');
};

/* ---------- 狀態 ---------- */
const S = { u: null, cfg: undefined, plans: {}, users: {}, fb: {}, imgs: [], imgsG: null, secs: {}, secUnsub: null, ready: false, sec: null, unsubs: [], imgUnsub: null, busy: false };
const ED = { key: null };
let mounted = null;

const isAdmin = () => !!S.u && S.u.emailVerified && ADMIN_EMAILS.map((e) => e.toLowerCase()).includes((S.u.email || '').toLowerCase());
const groups = () => (S.cfg && Array.isArray(S.cfg.groups) ? S.cfg.groups : []);
const grp = (id) => groups().find((g) => g.id === id);
const me = () => (S.u ? S.users[S.u.uid] : null);
const myGroup = () => (me() ? me().groupId : null);
const plan = (g) => S.plans[g] || { sections: {} };
const deadlineMs = () => (S.cfg && S.cfg.deadlineAt && S.cfg.deadlineAt.toMillis ? S.cfg.deadlineAt.toMillis() : null);
const locked = () => !!(S.cfg && S.cfg.lock && deadlineMs() && Date.now() > deadlineMs());
const canWrite = (g) => isAdmin() || (myGroup() === g && !locked());
const membersOf = (g) => Object.entries(S.users).filter(([, u]) => u.groupId === g).map(([id, u]) => ({ id, ...u }));
const nameOf = (uid) => (S.users[uid] && S.users[uid].name) || '同學';
const secOf = (g, k) => { const n = S.secs[g + '__' + k]; if (n) return n; const p = plan(g); return (p.sections && p.sections[k]) || {}; };
const fullPlan = (g) => { const p = plan(g), sections = {}; SECS.forEach((s) => { const o = (p.sections && p.sections[s.k]) || {}; sections[s.k] = { ...o, text: S.imgsG === g ? secOf(g, s.k).text || '' : o.text || '' }; }); return { ...p, sections }; };
const filledCount = (g) => SECS.filter((s) => hasContent(plan(g), s.k)).length;

/* ---------- 登入 ---------- */
onAuthStateChanged(auth, (u) => {
  S.u = u; stopData();
  if (!u) return renderLogin();
  if (!u.emailVerified) return renderVerify();
  startData();
});

function shell(inner) { $('#nav').innerHTML = ''; $('#app').innerHTML = `<section class="band hero login"><div class="wrap narrow">${inner}</div></section>`; }

function renderLogin(mode = 'login') {
  mounted = null;
  shell(`<h1>${esc(COURSE.title)}<br>${esc(COURSE.subtitle)}</h1>
  <p>登入後加入你的組別，每週把簡報內容放進對應章節，隨時可匯出完整的商業計畫書 PPT。</p>
  ${inApp ? '<div class="card login-card warnbox">你正在 App 內建的瀏覽器裡，Google 登入可能失敗。請點右上角「⋯」選擇「用瀏覽器開啟」，改用 Chrome 或 Safari。</div>' : ''}
  <div class="card login-card">
    <button class="google" id="g"><svg viewBox="0 0 48 48" width="20" height="20" aria-hidden="true"><path fill="#EA4335" d="M24 9.5c3.5 0 6.6 1.2 9 3.5l6.7-6.7C35.6 2.4 30.2 0 24 0 14.6 0 6.6 5.4 2.6 13.3l7.8 6C12.3 13.6 17.6 9.5 24 9.5z"/><path fill="#4285F4" d="M46.5 24.5c0-1.6-.1-3.1-.4-4.5H24v9h12.7c-.6 3-2.3 5.5-4.8 7.2l7.5 5.8c4.4-4.1 7.1-10.1 7.1-17.5z"/><path fill="#FBBC05" d="M10.4 28.7A14.5 14.5 0 0 1 9.5 24c0-1.6.3-3.2.8-4.7l-7.8-6A24 24 0 0 0 0 24c0 3.9.9 7.5 2.6 10.7l7.8-6z"/><path fill="#34A853" d="M24 48c6.5 0 11.9-2.1 15.9-5.8l-7.5-5.8c-2.1 1.4-4.8 2.3-8.4 2.3-6.4 0-11.7-4.1-13.6-9.8l-7.8 6C6.6 42.6 14.6 48 24 48z"/></svg>使用 Google 帳號登入</button>
    <div class="or"><span>或使用 Email</span></div>
    <form id="ef">
      ${mode === 'reg' ? '<label class="lbl" for="nm">姓名</label><input id="nm" required maxlength="30" autocomplete="name">' : ''}
      <label class="lbl" for="em">Email</label><input id="em" type="email" required autocomplete="email">
      <label class="lbl" for="pw">密碼 <small>${mode === 'reg' ? '至少 6 個字元' : ''}</small></label><input id="pw" type="password" required minlength="6" autocomplete="${mode === 'reg' ? 'new-password' : 'current-password'}">
      <button class="pri wide" type="submit">${mode === 'reg' ? '註冊並寄送驗證信' : '登入'}</button>
    </form>
    <div class="links">${mode === 'reg' ? '<a href="#" id="sw">已有帳號？登入</a>' : '<a href="#" id="sw">第一次使用？註冊新帳號</a><a href="#" id="fg">忘記密碼</a>'}</div>
    <p class="err" id="er"></p>
  </div>`);
  const er = $('#er');
  $('#g').onclick = async () => { try { await signInWithPopup(auth, new GoogleAuthProvider()); } catch (e) { er.textContent = errText(e); } };
  $('#sw').onclick = (e) => { e.preventDefault(); renderLogin(mode === 'reg' ? 'login' : 'reg'); };
  if ($('#fg')) $('#fg').onclick = async (e) => { e.preventDefault(); const em = $('#em').value.trim(); if (!em) { er.textContent = '請先輸入 Email'; return; } try { await sendPasswordResetEmail(auth, em); er.textContent = '已寄出重設密碼信，請到信箱查看。'; } catch (x) { er.textContent = errText(x); } };
  $('#ef').onsubmit = async (e) => {
    e.preventDefault(); er.textContent = '';
    const em = $('#em').value.trim(), pw = $('#pw').value;
    try {
      if (mode === 'reg') {
        const c = await createUserWithEmailAndPassword(auth, em, pw);
        await updateProfile(c.user, { displayName: $('#nm').value.trim() });
        await sendEmailVerification(c.user);
        renderVerify();
      } else await signInWithEmailAndPassword(auth, em, pw);
    } catch (x) { er.textContent = errText(x); }
  };
}

function renderVerify() {
  mounted = null;
  shell(`<h1>請驗證你的 Email</h1>
  <p>驗證信已寄到 <b>${esc(S.u && S.u.email)}</b>。請到信箱點擊驗證連結（找不到請看垃圾郵件匣），完成後回到這裡按下方按鈕。</p>
  <div class="card login-card"><button class="pri wide" id="done">我已完成驗證</button><button class="wide" id="again">重新寄送驗證信</button><button class="wide ghost" id="out">登出</button><p class="err" id="er"></p></div>`);
  $('#done').onclick = async () => { await auth.currentUser.reload(); if (auth.currentUser.emailVerified) { await auth.currentUser.getIdToken(true); S.u = auth.currentUser; startData(); } else $('#er').textContent = '尚未驗證成功，請確認已點擊信中的連結。'; };
  $('#again').onclick = async () => { try { await sendEmailVerification(auth.currentUser); $('#er').textContent = '已重新寄出。'; } catch (e) { $('#er').textContent = errText(e); } };
  $('#out').onclick = () => signOut(auth);
}

/* ---------- 資料訂閱 ---------- */
function stopData() { S.unsubs.forEach((f) => f()); S.unsubs = []; if (S.imgUnsub) S.imgUnsub(); if (S.secUnsub) S.secUnsub(); S.imgUnsub = S.secUnsub = null; S.imgsG = null; S.secs = {}; S.ready = false; S.cfg = undefined; S.plans = {}; S.users = {}; S.fb = {}; ED.key = null; mounted = null; }
function startData() {
  stopData();
  $('#app').innerHTML = '<div class="band"><div class="wrap empty">載入中…</div></div>';
  const got = { cfg: 0, plans: 0, users: 0, fb: 0 };
  const done = (k) => { got[k] = 1; if (Object.values(got).every(Boolean)) S.ready = true; if (S.ready) render(); };
  const fail = (e) => { console.error(e); $('#app').innerHTML = `<div class="band"><div class="wrap empty">${esc(errText(e))}<br><button id="out2">登出</button></div></div>`; $('#out2').onclick = () => signOut(auth); };
  S.unsubs.push(onSnapshot(doc(db, 'config', 'main'), (s) => { S.cfg = s.exists() ? s.data() : null; done('cfg'); }, fail));
  S.unsubs.push(onSnapshot(collection(db, 'plans'), (q) => { const o = {}; q.forEach((d) => (o[d.id] = d.data())); S.plans = o; done('plans'); }, fail));
  S.unsubs.push(onSnapshot(collection(db, 'users'), (q) => { const o = {}; q.forEach((d) => (o[d.id] = d.data())); S.users = o; done('users'); }, fail));
  S.unsubs.push(onSnapshot(collection(db, 'feedback'), (q) => { const o = {}; q.forEach((d) => (o[d.id] = d.data())); S.fb = o; done('fb'); }, fail));
}
function watchImgs(g) {
  if (S.imgsG === g) return;
  if (S.imgUnsub) S.imgUnsub();
  if (S.secUnsub) S.secUnsub();
  S.imgsG = g; S.imgs = []; S.secs = {};
  S.secUnsub = onSnapshot(query(collection(db, 'secs'), where('g', '==', g)), (q) => {
    const o = {}; q.forEach((d) => (o[d.id] = d.data())); S.secs = o;
    const r = route();
    if (r.t === 'group' && r.g === g && mounted === g && $('#editor')) syncEditor();
    else if (r.t === 'doc' && r.g === g) render();
  }, (e) => toast(errText(e)));
  S.imgUnsub = onSnapshot(query(collection(db, 'images'), where('gid', '==', g)), (q) => {
    S.imgs = q.docs.map((d) => ({ id: d.id, ...d.data() })).sort((a, b) => (a.order || 0) - (b.order || 0));
    if (ED.key && ED.gid === g) drawImgs();
    if (route().t === 'doc') render();
  }, (e) => toast(errText(e)));
}
const imgsOf = (k) => S.imgs.filter((i) => i.sec === k);

/* ---------- 路由 ---------- */
function route() {
  const h = location.hash.slice(1);
  if (h === 'teacher') return { t: 'teacher' };
  if (h === 'me') return { t: 'me' };
  let m = h.match(/^(g\d+)\/doc$/); if (m && grp(m[1])) return { t: 'doc', g: m[1] };
  m = h.match(/^(g\d+)$/); if (m && grp(m[1])) return { t: 'group', g: m[1] };
  return { t: 'home' };
}
window.addEventListener('hashchange', async () => { await flush(); mounted = null; render(); window.scrollTo({ top: 0 }); });

function renderNav(r) {
  const mg = myGroup();
  let h = `<a href="#home" class="${r.t === 'home' ? 'on' : ''}">全部組別</a>`;
  if (mg && grp(mg)) h += `<a href="#${esc(mg)}" class="${(r.t === 'group' || r.t === 'doc') && r.g === mg ? 'on' : ''}">我的組別</a>`;
  if (isAdmin()) h += `<a href="#teacher" class="${r.t === 'teacher' ? 'on' : ''}">教師後台</a>`;
  h += `<a href="#me" class="${r.t === 'me' ? 'on' : ''}">${esc((me() && me().name) || '我的帳號')}</a>`;
  $('#nav').innerHTML = h;
}

function render() {
  if (!S.ready || !S.u) return;
  const r = route();
  renderNav(r);
  if (!S.cfg) { mounted = null; return isAdmin() ? renderSetup() : renderMsg('老師尚未完成課程設定，請稍後再來。'); }
  if (!isAdmin() && (!me() || !me().groupId || !grp(me().groupId))) { mounted = null; return renderOnboard(); }
  if (r.t === 'group') { watchImgs(r.g); if (mounted === r.g && $('#editor')) return partial(r.g); return renderGroup(r.g); }
  if (ED.key) leaveEditor();
  mounted = null;
  if (r.t === 'doc') { watchImgs(r.g); return renderDoc(r.g); }
  if (r.t === 'teacher') return isAdmin() ? ($('#mxbox') ? updateTeacher() : renderTeacher()) : renderMsg('只有老師可以使用教師後台。');
  if (r.t === 'me') return renderMe();
  renderHome();
}
const renderMsg = (m) => { $('#app').innerHTML = `<div class="band"><div class="wrap empty">${esc(m)}</div></div>`; };

/* ---------- 首次設定（老師） ---------- */
function renderSetup() {
  $('#app').innerHTML = `<section class="band hero"><div class="wrap narrow"><h1>歡迎，老師</h1><p>資料庫目前是空的。按下方按鈕建立預設的 ${DEFAULT_GROUPS.length} 個組別，之後可在教師後台新增、改名或刪除。</p><button class="acc" id="init">建立預設組別</button></div></section>`;
  $('#init').onclick = async () => { try { await setDoc(doc(db, 'config', 'main'), { groups: DEFAULT_GROUPS, deadline: '', deadlineAt: null, lock: false }); toast('已建立'); } catch (e) { toast(errText(e)); } };
}

/* ---------- 加入組別 ---------- */
function renderOnboard() {
  // 別的同學加入時資料會更新：表單已在畫面上就只更新人數，不重建（否則正在輸入的姓名會被清掉）
  if ($('#ob')) { $$('#ob [data-cnt]').forEach((e) => (e.textContent = membersOf(e.dataset.cnt).length + ' 人')); return; }
  const u = me() || {};
  $('#app').innerHTML = `<section class="band hero"><div class="wrap narrow"><h1>選擇你的組別</h1><p>填好姓名後選擇組別，同組同學就能一起編輯你們的商業計畫書。</p></div></section>
  <section class="band"><div class="wrap narrow"><form id="ob" class="card">
    <div class="row2"><div><label class="lbl" for="nm">姓名</label><input id="nm" required maxlength="30" value="${esc(u.name || (S.u.displayName || ''))}"></div>
    <div><label class="lbl" for="sid">學號 <small>選填</small></label><input id="sid" maxlength="20" value="${esc(u.sid || '')}"></div></div>
    <div class="lbl">組別</div>
    <div class="pick">${groups().map((g) => `<label><input type="radio" name="gp" value="${esc(g.id)}" ${u.groupId === g.id ? 'checked' : ''}><span>${esc(g.name)}<small data-cnt="${esc(g.id)}">${membersOf(g.id).length} 人</small></span></label>`).join('')}</div>
    <div class="bar"><span class="st">${locked() ? '已過截止時間，無法變更組別' : ''}</span><button class="pri" type="submit" ${locked() ? 'disabled' : ''}>加入</button></div></form></div></section>`;
  $('#ob').onsubmit = async (e) => { e.preventDefault(); const g = ($('input[name=gp]:checked') || {}).value; if (!g) { toast('請選擇組別'); return; } await saveMe($('#nm').value.trim(), $('#sid').value.trim(), g); };
}
async function saveMe(name, sid, groupId) {
  if (!name) { toast('請填寫姓名'); return false; }
  try { await setDoc(doc(db, 'users', S.u.uid), { name: name.slice(0, 30), sid: (sid || '').slice(0, 20), email: S.u.email, groupId, at: Date.now() }); toast('已儲存'); if (groupId) location.hash = groupId; return true; } catch (e) { toast(errText(e)); return false; }
}

/* ---------- 首頁 ---------- */
function deadlineHTML() {
  const d = S.cfg.deadline;
  if (!d) return '<span class="chip">老師尚未設定截止日</span>';
  const left = Math.ceil((deadlineMs() - Date.now()) / 86400000);
  return `<span class="chip strong">全部完成截止：${esc(fmtDate(d))} 23:59</span><span class="chip">${left > 0 ? `還有 ${left} 天` : left === 0 ? '今天截止' : '已截止'}${locked() ? '・已鎖定編輯' : ''}</span>`;
}
function segs(g) { return `<div class="segs">${SECS.map((s) => `<i class="${hasContent(plan(g), s.k) ? 'on' : ''}" title="${esc(s.t)}"></i>`).join('')}</div>`; }
function renderHome() {
  const mg = myGroup();
  $('#app').innerHTML = `<section class="band hero"><div class="wrap">
    <h1>${esc(COURSE.title)}　${esc(COURSE.subtitle)}</h1>
    <p>每組把簡報內容依章節放進來：文字可直接貼上，表格從 Excel／Google 試算表複製貼上，圖片可截圖後按 Ctrl+V。隨時可預覽完整計畫書並匯出 PPT。</p>
    <div class="chips">${deadlineHTML()}${mg && grp(mg) ? `<a class="btn acc" href="#${esc(mg)}">前往我的組別：${esc(grp(mg).name)}</a>` : ''}</div></div></section>
  <section class="band"><div class="wrap"><div class="grid">${groups().map((g) => {
    const p = plan(g.id), n = filledCount(g.id);
    return `<a class="gcard ${g.id === mg ? 'me' : ''}" href="#${esc(g.id)}"><h3>${esc(g.name)}</h3><div class="sm">${esc(p.project || '尚未填寫計畫名稱')}</div>${segs(g.id)}<div class="sm">${n} / ${SECS.length} 章・${membersOf(g.id).length} 位組員</div></a>`;
  }).join('')}</div></div></section>`;
}

/* ---------- 我的帳號 ---------- */
function renderMe() {
  if ($('#mf')) return;
  const u = me() || {};
  $('#app').innerHTML = `<section class="band hero"><div class="wrap narrow"><h1>我的帳號</h1><p>${esc(S.u.email)}</p></div></section>
  <section class="band"><div class="wrap narrow"><form id="mf" class="card">
  <div class="row2"><div><label class="lbl" for="nm">姓名</label><input id="nm" required maxlength="30" value="${esc(u.name || S.u.displayName || '')}"></div><div><label class="lbl" for="sid">學號</label><input id="sid" maxlength="20" value="${esc(u.sid || '')}"></div></div>
  <label class="lbl" for="gs">組別</label><select id="gs" ${locked() && !isAdmin() ? 'disabled' : ''}><option value="">${isAdmin() ? '（老師不需加入組別）' : '請選擇'}</option>${groups().map((g) => `<option value="${esc(g.id)}" ${u.groupId === g.id ? 'selected' : ''}>${esc(g.name)}</option>`).join('')}</select>
  <div class="bar"><button type="button" class="ghost" id="out">登出</button><span class="st"></span><button class="pri" type="submit">儲存</button></div></form></div></section>`;
  $('#mf').onsubmit = async (e) => { e.preventDefault(); await saveMe($('#nm').value.trim(), $('#sid').value.trim(), $('#gs').value || null); };
  $('#out').onclick = () => signOut(auth);
}

/* ---------- 組別編輯頁 ---------- */
const PARTS = [{ k: 'cover', t: '封面資訊', en: 'Cover' }, ...SECS];
function sideHTML(g) {
  const cur = ED.key && ED.gid === g ? ED.k : S.sec || 'cover';
  return PARTS.map((s, i) => {
    const on = s.k === 'cover' ? !!plan(g).project : hasContent(plan(g), s.k);
    return `<button data-sec="${s.k}" class="${s.k === cur ? 'cur' : ''}"><span class="n">${i ? num(i - 1) : '★'}</span><span class="t">${esc(s.t)}</span><i class="${on ? 'on' : ''}"></i></button>`;
  }).join('');
}
function headHTML(g) {
  const ms = membersOf(g);
  const fb = S.fb[g] || {};
  return `<a class="back" href="#home">← 全部組別</a><h1>${esc(grp(g).name)}</h1>
  <div class="chips">${ms.length ? ms.map((m) => `<span class="chip">${esc(m.name)}</span>`).join('') : '<span class="chip">尚無組員</span>'}${deadlineHTML()}</div>
  <div class="chips"><a class="btn acc" href="#${esc(g)}/doc">預覽完整計畫書／匯出 PPT</a>${!canWrite(g) ? `<span class="chip">${locked() ? '已截止，僅能瀏覽' : '非本組成員，僅能瀏覽'}</span>` : ''}${fb.total !== undefined && fb.total !== '' ? `<span class="chip strong">總分 ${esc(fb.total)}</span>` : ''}</div>`;
}
function renderGroup(g) {
  if (ED.key && ED.gid !== g) leaveEditor();
  $('#app').innerHTML = `<section class="band hero gh"><div class="wrap" id="ghead">${headHTML(g)}</div></section>
  <section class="band"><div class="wrap gwrap"><nav class="side" id="side">${sideHTML(g)}</nav><div class="pane" id="pane"></div></div></section>`;
  mounted = g; bindSide(g);
  mountEditor(g, S.sec || 'cover');
}
function partial(g) { $('#ghead').innerHTML = headHTML(g); $('#side').innerHTML = sideHTML(g); bindSide(g); syncEditor(); drawFb(); }
function bindSide(g) { $$('#side button').forEach((b) => (b.onclick = async () => { await flush(); S.sec = b.dataset.sec; $('#side').innerHTML = sideHTML(g); bindSide(g); mountEditor(g, S.sec); if (innerWidth < 900) $('#pane').scrollIntoView({ behavior: 'smooth' }); })); }

function mountEditor(g, k) {
  if (ED.key && ED.key !== g + '/' + k) leaveEditor();
  const p = plan(g), w = canWrite(g);
  const sec = PARTS.find((x) => x.k === k), idx = SECS.findIndex((x) => x.k === k);
  const d = k === 'cover' ? {} : secOf(g, k);
  Object.assign(ED, { key: g + '/' + k, gid: g, k, writable: w, text: d.text || '', project: p.project || '', slogan: p.slogan || '', base: k === 'cover' ? p.coverAt || 0 : d.at || 0, rev: 0, saved: 0, saving: false, again: false, conflict: false });
  S.sec = k;
  const ro = (v) => `<div class="readtx">${esc(v) || '（尚未填寫）'}</div>`;
  let body;
  if (k === 'cover') {
    body = `<div class="hint"><b>封面資訊</b>　這些內容會出現在 PPT 封面：計畫名稱（產品／服務名稱）、一句話標語，以及一張代表圖片（選填，例如產品示意圖或 Logo）。</div>
    <label class="lbl" for="pj">計畫名稱</label>${w ? '<input id="pj" maxlength="40" placeholder="例：時光迴廊 VR 古蹟導覽">' : ro(ED.project)}
    <label class="lbl" for="sl">一句話標語 <small>選填</small></label>${w ? '<input id="sl" maxlength="60" placeholder="例：戴上頭盔，走進三百年前的台南">' : ro(ED.slogan)}
    <div class="lbl">封面圖片 <small>選填，1 張</small></div><div class="imgs" id="imgs"></div>${w ? dropHTML() : ''}`;
  } else {
    body = `<div class="hint"><b>撰寫提示</b>　${esc(sec.h)}</div>
    <label class="lbl" for="tx">內容 <small>以「-」或「•」開頭的行會變成條列；從 Excel 複製的表格會自動排成表格</small></label>
    ${w ? '<textarea id="tx" placeholder="把簡報上的文字貼在這裡…"></textarea>' : ro(ED.text)}
    <div class="lbl">圖片 <small>每章最多 ${MAX_IMGS} 張，可加圖說、調整順序</small></div><div class="imgs" id="imgs"></div>${w ? dropHTML() : ''}`;
  }
  $('#pane').innerHTML = `<div class="kicker">${k === 'cover' ? 'COVER' : '第 ' + num(idx) + ' 章　' + esc(sec.en)}</div><h2>${esc(sec.t)}</h2>
  <div class="flag" id="conf" hidden>組員剛剛也更新了這一章。<br><button id="takeR">載入組員的版本</button><button id="keepM">保留我的版本並儲存</button></div>
  <div id="editor">${body}<div class="bar"><span class="st" id="st"></span></div></div><div id="fbbox"></div>`;
  if (w) {
    if (k === 'cover') { const pj = $('#pj'), sl = $('#sl'); pj.value = ED.project; sl.value = ED.slogan; pj.oninput = () => { ED.project = pj.value; touch(); }; sl.oninput = () => { ED.slogan = sl.value; touch(); }; pj.onblur = sl.onblur = () => { if (dirty()) save(); }; }
    else { const t = $('#tx'); t.value = ED.text; grow(t); t.oninput = () => { ED.text = t.value; grow(t); touch(); }; t.onblur = () => { if (dirty()) save(); }; }
    bindDrop();
  }
  drawImgs(); drawMeta(); drawFb();
}
const dropHTML = () => `<div class="drop" id="drop">截圖後在此頁按 <b>Ctrl+V</b> 貼上、把圖片拖曳到這裡，或 <label>選擇圖片<input type="file" id="file" accept="image/*" multiple></label></div>`;
function grow(t) { t.style.height = 'auto'; t.style.height = Math.max(280, t.scrollHeight + 4) + 'px'; }
const setSt = (m) => { const e = $('#st'); if (e) e.textContent = m; };
const dirty = () => ED.rev !== ED.saved;
function touch() { ED.rev++; setSt('尚未儲存…'); clearTimeout(ED.timer); ED.timer = setTimeout(() => save(), 3500); }
function drawMeta() {
  if (!ED.key || ED.saving) return;
  const p = plan(ED.gid);
  const d = ED.k === 'cover' ? { at: p.coverAt, by: p.coverBy } : secOf(ED.gid, ED.k);
  setSt(d.at ? `最後更新：${nameOf(d.by)}・${fmtAt(d.at)}${ED.writable ? '・輸入後自動儲存' : ''}` : ED.writable ? '輸入後自動儲存' : '');
}
async function save(force) {
  if (!ED.key || !ED.writable) return;
  clearTimeout(ED.timer);
  if (ED.conflict && !force) { setSt('有版本衝突，請先選擇上方的處理方式'); return; }
  if (ED.saving) { ED.again = true; return; }
  ED.saving = true; setSt('儲存中…');
  const { key, gid, k, rev } = ED, at = Date.now();
  try {
    if (k === 'cover') {
      await setDoc(doc(db, 'plans', gid), { project: ED.project.trim().slice(0, 40), slogan: ED.slogan.trim().slice(0, 60), coverAt: at, coverBy: S.u.uid, updatedAt: at }, { merge: true });
    } else {
      const text = ED.text.slice(0, 40000);
      await setDoc(doc(db, 'secs', gid + '__' + k), { g: gid, k, text, at, by: S.u.uid });
      const filled = !!text.trim(), p = plan(gid);
      if (!p.filled || p.filled[k] !== filled) await setDoc(doc(db, 'plans', gid), { filled: { [k]: filled }, updatedAt: at }, { merge: true });
    }
    if (ED.key === key) { ED.base = at; ED.saved = rev; ED.saving = false; setSt('已儲存 ' + fmtAt(at)); }
  } catch (e) { ED.saving = false; setSt(errText(e) + '（內容仍在畫面上）'); }
  ED.saving = false;
  if (ED.again && ED.key === key) { ED.again = false; if (dirty()) save(); }
}
async function flush() { if (ED.key && ED.writable && dirty() && !ED.conflict) await save(); }
function leaveEditor() { if (ED.key && ED.writable && dirty() && !ED.conflict) save(); clearTimeout(ED.timer); ED.key = null; }
function syncEditor() {
  if (!ED.key) return;
  if (canWrite(ED.gid) !== ED.writable && !dirty()) return mountEditor(ED.gid, ED.k);
  const p = plan(ED.gid);
  const d = ED.k === 'cover' ? { at: p.coverAt || 0, by: p.coverBy, project: p.project, slogan: p.slogan } : secOf(ED.gid, ED.k);
  if ((d.at || 0) === ED.base || ED.saving) return drawMeta();
  if (!ED.writable) { mountEditor(ED.gid, ED.k); return; }
  if (!dirty()) { loadInPlace(d); return; }
  if (d.by !== S.u.uid) {
    ED.conflict = true; clearTimeout(ED.timer); $('#conf').hidden = false;
    $('#takeR').onclick = () => { ED.conflict = false; mountEditor(ED.gid, ED.k); };
    $('#keepM').onclick = () => { ED.conflict = false; $('#conf').hidden = true; save(true); };
  }
}

// 把組員的新版本放進輸入框，但不重建畫面、不移動游標
function loadInPlace(d) {
  ED.base = d.at || 0; ED.conflict = false; const c = $('#conf'); if (c) c.hidden = true;
  const put = (el, v) => { if (!el || el.value === v) return; const f = document.activeElement === el, a = el.selectionStart, b = el.selectionEnd; el.value = v; if (f) { try { el.setSelectionRange(Math.min(a, v.length), Math.min(b, v.length)); } catch (e) {} } };
  if (ED.k === 'cover') { ED.project = d.project || ''; ED.slogan = d.slogan || ''; put($('#pj'), ED.project); put($('#sl'), ED.slogan); }
  else { ED.text = d.text || ''; const t = $('#tx'); put(t, ED.text); if (t) grow(t); }
  drawMeta();
}

/* ---------- 圖片 ---------- */
function drawImgs() {
  const el = $('#imgs'); if (!el || !ED.key) return;
  if (el.contains(document.activeElement) && document.activeElement.classList.contains('cap')) return;
  const list = imgsOf(ED.k), w = ED.writable;
  const sig = ED.key + '|' + w + '|' + list.map((m) => m.id + ':' + (m.caption || '') + ':' + m.order).join(',');
  if (el.dataset.sig === sig) return; el.dataset.sig = sig;
  el.innerHTML = list.length ? list.map((m, i) => `<figure data-id="${esc(m.id)}"><div class="ph"><img src="${esc(m.data)}" alt="${esc(m.caption || '圖片')}"></div>
    ${w ? `<input class="cap" maxlength="60" placeholder="圖說（選填）" value="${esc(m.caption || '')}">
    <div class="ops">${ED.k !== 'cover' ? `<button data-mv="-1" ${i === 0 ? 'disabled' : ''} aria-label="往前">←</button><button data-mv="1" ${i === list.length - 1 ? 'disabled' : ''} aria-label="往後">→</button>` : ''}<button data-del class="del">刪除</button></div>` : m.caption ? `<figcaption>${esc(m.caption)}</figcaption>` : ''}</figure>`).join('') : '<div class="note">（尚無圖片）</div>';
  if (!w) return;
  $$('figure', el).forEach((f) => {
    const id = f.dataset.id, m = S.imgs.find((x) => x.id === id);
    const cap = $('.cap', f);
    cap.onchange = async () => { try { await updateDoc(doc(db, 'images', id), { caption: cap.value.trim().slice(0, 60) }); setSt('圖說已儲存'); } catch (e) { toast(errText(e)); } };
    $$('[data-mv]', f).forEach((b) => (b.onclick = async () => {
      const L = imgsOf(ED.k), i = L.findIndex((x) => x.id === id), j = i + Number(b.dataset.mv); if (j < 0 || j >= L.length) return;
      try { await updateDoc(doc(db, 'images', L[i].id), { order: L[j].order }); await updateDoc(doc(db, 'images', L[j].id), { order: L[i].order }); } catch (e) { toast(errText(e)); }
    }));
    const del = $('[data-del]', f);
    del.onclick = async () => {
      if (del.dataset.c !== '1') { del.dataset.c = '1'; del.textContent = '確定刪除？'; return; }
      try { await deleteDoc(doc(db, 'images', id)); await countImg(m.gid, m.sec, -1); } catch (e) { toast(errText(e)); }
    };
  });
}
async function countImg(g, k, d) { if (k === 'cover') return; await setDoc(doc(db, 'plans', g), { sections: { [k]: { img: increment(d) } }, updatedAt: Date.now() }, { merge: true }); }
function bindDrop() {
  const dr = $('#drop'), f = $('#file'); if (!dr) return;
  f.onchange = () => { upload([...f.files]); f.value = ''; };
  dr.ondragover = (e) => { e.preventDefault(); dr.classList.add('over'); };
  dr.ondragleave = () => dr.classList.remove('over');
  dr.ondrop = (e) => { e.preventDefault(); dr.classList.remove('over'); upload([...e.dataTransfer.files]); };
}
document.addEventListener('paste', (e) => {
  if (!ED.key || !ED.writable || !$('#drop')) return;
  const fs = [...((e.clipboardData && e.clipboardData.files) || [])].filter((f) => f.type.startsWith('image/'));
  if (!fs.length) return;
  const txt = e.clipboardData.getData('text/plain'), tg = e.target;
  if (txt && tg && (tg.tagName === 'TEXTAREA' || tg.tagName === 'INPUT')) return; // 從簡報複製文字時，只貼文字
  e.preventDefault(); upload(fs);
});
function loadImage(file) { return new Promise((res, rej) => { const u = URL.createObjectURL(file), im = new Image(); im.onload = () => { res(im); setTimeout(() => URL.revokeObjectURL(u), 1000); }; im.onerror = rej; im.src = u; }); }
async function compress(file) {
  const im = await loadImage(file);
  let max = 1800, q = 0.86;
  for (let i = 0; i < 7; i++) {
    const r = Math.min(1, max / Math.max(im.naturalWidth, im.naturalHeight));
    const w = Math.round(im.naturalWidth * r), h = Math.round(im.naturalHeight * r);
    const c = document.createElement('canvas'); c.width = w; c.height = h;
    const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, w, h); x.drawImage(im, 0, 0, w, h);
    const data = c.toDataURL('image/jpeg', q);
    if (data.length < 850000) return { data, w, h };
    max = Math.round(max * 0.82); q = Math.max(0.6, q - 0.06);
  }
  throw new Error('圖片太大，請縮小後再試');
}
async function upload(files) {
  const { gid, k, key } = ED;
  files = files.filter((f) => f.type.startsWith('image/'));
  if (!files.length) { toast('只能上傳圖片檔'); return; }
  const limit = k === 'cover' ? 1 : MAX_IMGS;
  if (k === 'cover') { const old = imgsOf('cover'); for (const o of old) await deleteDoc(doc(db, 'images', o.id)).catch(() => {}); files = files.slice(0, 1); }
  let n = 0;
  for (const f of files) {
    if (ED.key !== key) return;
    if (imgsOf(k).length + n >= limit) { toast(`每章最多 ${limit} 張`); break; }
    setSt(`處理圖片中…（${n + 1}/${files.length}）`);
    try {
      const c = await compress(f);
      await addDoc(collection(db, 'images'), { gid, sec: k, data: c.data, w: c.w, h: c.h, caption: '', order: Date.now() + n, by: S.u.uid, at: Date.now() });
      await countImg(gid, k, 1); n++;
    } catch (e) { toast(e.code ? errText(e) : e.message); }
  }
  if (n) setSt(`已加入 ${n} 張圖片`);
}

/* ---------- 回饋 ---------- */
function drawFb() {
  const box = $('#fbbox'); if (!box || !ED.key) return;
  const all = S.fb[ED.gid] || {}, f = all[ED.k] || {};
  if (isAdmin()) {
    if (box.contains(document.activeElement)) return;
    box.innerHTML = `<div class="fb"><h3>老師回饋</h3><div class="row2"><div><label class="lbl" for="fbc">評語</label><textarea id="fbc" rows="3"></textarea></div><div><label class="lbl" for="fbs">分數</label><input id="fbs" type="number" min="0" max="100" inputmode="numeric"></div></div><div class="bar"><span class="st" id="fbst">${f.at ? '上次回饋 ' + fmtAt(f.at) : '學生會看到評語與分數'}</span><button class="acc" id="fbsave">儲存回饋</button></div></div>`;
    $('#fbc').value = f.comment || ''; $('#fbs').value = f.score ?? '';
    $('#fbsave').onclick = async () => {
      const sc = $('#fbs').value.trim();
      try { await setDoc(doc(db, 'feedback', ED.gid), { [ED.k]: { comment: $('#fbc').value.slice(0, 3000), score: sc === '' ? '' : Math.max(0, Math.min(100, Number(sc) || 0)), at: Date.now() } }, { merge: true }); $('#fbst').textContent = '已儲存'; document.activeElement.blur(); } catch (e) { toast(errText(e)); }
    };
  } else if (f.comment || (f.score !== '' && f.score != null)) {
    box.innerHTML = `<div class="fb"><h3>老師回饋</h3>${f.score !== '' && f.score != null ? `<div class="score">${esc(f.score)}<small> 分</small></div>` : ''}<p class="pre">${esc(f.comment || '')}</p></div>`;
  } else box.innerHTML = '';
}

/* ---------- 完整計畫書預覽 ---------- */
function blocksHTML(text) {
  return parseBlocks(text).map((b) => {
    if (b.type === 'table') return `<div class="scroll"><table class="dt"><thead><tr>${b.rows[0].map((c) => `<th>${esc(c)}</th>`).join('')}</tr></thead><tbody>${b.rows.slice(1).map((r) => `<tr>${r.map((c) => `<td>${esc(c)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
    let h = '', inList = false;
    for (const l of b.lines) {
      if (BULLET.test(l)) { if (!inList) { h += '<ul>'; inList = true; } h += `<li>${esc(l.replace(BULLET, ''))}</li>`; }
      else { if (inList) { h += '</ul>'; inList = false; } h += `<p>${esc(l)}</p>`; }
    }
    return h + (inList ? '</ul>' : '');
  }).join('');
}
function renderDoc(g) {
  const p = fullPlan(g), ms = membersOf(g).map((m) => m.name), cov = imgsOf('cover')[0];
  const secs = SECS.map((s, i) => {
    if (!hasContent(p, s.k)) return `<section class="dsec empty-sec" id="d-${s.k}"><div class="dnum">${num(i)}</div><h2>${esc(s.t)}<small>${esc(s.en)}</small></h2><p class="note">（尚未填寫）</p></section>`;
    const im = imgsOf(s.k);
    return `<section class="dsec" id="d-${s.k}"><div class="dnum">${num(i)}</div><h2>${esc(s.t)}<small>${esc(s.en)}</small></h2><div class="dbody">${blocksHTML(p.sections[s.k].text)}</div>
    ${im.length ? `<div class="dimgs">${im.map((m) => `<figure><img src="${esc(m.data)}" alt="${esc(m.caption || '')}">${m.caption ? `<figcaption>${esc(m.caption)}</figcaption>` : ''}</figure>`).join('')}</div>` : ''}</section>`;
  }).join('');
  $('#app').innerHTML = `<div class="band tools noprint"><div class="wrap toolbar"><a href="#${esc(g)}">← 回到編輯</a><span class="st">${filledCount(g)} / ${SECS.length} 章已填寫，未填寫的章節不會出現在 PPT</span><button id="print">列印／存成 PDF</button><button class="acc" id="xp">匯出 PPT</button></div></div>
  <article class="doc">
    <header class="dcover"><div class="dcl"><div class="dk">${esc(COURSE.title)}　${esc(COURSE.subtitle)}</div><h1>${esc(p.project || grp(g).name)}</h1>${p.slogan ? `<p class="dslogan">${esc(p.slogan)}</p>` : ''}<hr><p><span>組別</span>${esc(grp(g).name)}</p>${ms.length ? `<p><span>成員</span>${esc(ms.join('、'))}</p>` : ''}</div>
    <div class="dcr">${cov ? `<img src="${esc(cov.data)}" alt="">` : '<svg viewBox="0 0 200 200" aria-hidden="true"><circle cx="100" cy="100" r="96" fill="none" stroke="#2B4185" stroke-width="1.5"/><circle cx="100" cy="100" r="64" fill="none" stroke="#2B4185" stroke-width="1.5"/><circle cx="100" cy="100" r="32" fill="#2B4185" opacity=".6"/><circle cx="160" cy="44" r="6" fill="#E0115F"/></svg>'}</div></header>
    <nav class="dtoc"><h2>目錄</h2><ol>${SECS.map((s, i) => `<li class="${hasContent(p, s.k) ? '' : 'off'}"><a href="#${esc(g)}/doc" data-jump="d-${s.k}"><b>${num(i)}</b>${esc(s.t)}</a></li>`).join('')}</ol></nav>
    ${secs}
  </article>`;
  $$('[data-jump]').forEach((a) => (a.onclick = (e) => { e.preventDefault(); document.getElementById(a.dataset.jump).scrollIntoView({ behavior: 'smooth' }); }));
  $('#print').onclick = () => window.print();
  $('#xp').onclick = () => doExport(g);
}
async function doExport(g) {
  const b = $('#xp'); b.disabled = true; b.textContent = '產生中…';
  try {
    let images = S.imgsG === g ? S.imgs : (await getDocs(query(collection(db, 'images'), where('gid', '==', g)))).docs.map((d) => ({ id: d.id, ...d.data() }));
    if (S.imgsG !== g) watchImgs(g);
    const p = fullPlan(g);
    await exportPptx({ course: COURSE, groupName: grp(g).name, plan: p, members: membersOf(g).map((m) => m.name), images, fileName: `${(p.project || grp(g).name).replace(/[\\/:*?"<>|]/g, '')}_商業計畫書.pptx` });
    toast('PPT 已下載');
  } catch (e) { console.error(e); toast('匯出失敗：' + (e.message || e)); }
  b.disabled = false; b.textContent = '匯出 PPT';
}

/* ---------- 教師後台 ---------- */
function mxHTML() {
  return `<table class="mx"><thead><tr><th>組別</th><th>封面</th>${SECS.map((s, i) => `<th title="${esc(s.t)}">${num(i)}</th>`).join('')}<th>完成</th><th>組員</th></tr></thead><tbody>${groups().map((g) => {
    const p = plan(g.id);
    return `<tr><td><a href="#${esc(g.id)}">${esc(g.name)}</a></td><td><i class="${p.project ? 'on' : ''}"></i></td>${SECS.map((s) => `<td><i class="${hasContent(p, s.k) ? 'on' : ''}${S.fb[g.id] && S.fb[g.id][s.k] ? ' fb' : ''}" title="${esc(g.name)}｜${esc(s.t)}"></i></td>`).join('')}<td class="r">${filledCount(g.id)}/${SECS.length}</td><td class="r">${membersOf(g.id).length}</td></tr>`;
  }).join('')}</tbody></table>`;
}
function usersHTML() {
  const list = Object.entries(S.users).sort((a, b) => String(a[1].groupId).localeCompare(String(b[1].groupId)) || String(a[1].sid || '').localeCompare(String(b[1].sid || '')));
  if (!list.length) return '<p class="note">尚無學生加入。</p>';
  return `<table class="ut"><thead><tr><th>姓名</th><th>學號</th><th>Email</th><th>組別</th><th>操作</th></tr></thead><tbody>${list.map(([id, u]) => `<tr><td>${esc(u.name)}</td><td>${esc(u.sid || '')}</td><td class="em">${esc(u.email || '')}</td><td><select data-uid="${esc(id)}" aria-label="${esc(u.name)} 的組別"><option value="">（未分組）</option>${groups().map((g) => `<option value="${esc(g.id)}" ${u.groupId === g.id ? 'selected' : ''}>${esc(g.name)}</option>`).join('')}</select></td><td><button class="ghost delu" data-deluid="${esc(id)}">刪除</button></td></tr>`).join('')}</tbody></table>`;
}
function updateTeacher() { $('#mxbox').innerHTML = mxHTML(); if (!$('#ubox').contains(document.activeElement)) { $('#ubox').innerHTML = usersHTML(); bindUsers(); } }
function bindUsers() {
  $$('#ubox [data-deluid]').forEach((b) => (b.onclick = async () => {
    const uid = b.dataset.deluid, u = S.users[uid] || {};
    if (uid === S.u.uid) { toast('不能刪除自己的帳號'); return; }
    if (b.dataset.c !== '1') { b.dataset.c = '1'; b.textContent = '確定刪除？'; setTimeout(() => { if (b.isConnected) { b.dataset.c = ''; b.textContent = '刪除'; } }, 4000); return; }
    try { await deleteDoc(doc(db, 'users', uid)); b.blur(); delete S.users[uid]; $('#ubox').innerHTML = usersHTML(); bindUsers(); $('#mxbox').innerHTML = mxHTML(); toast(`已從名單移除 ${u.name || ''}`); } catch (e) { toast(errText(e)); }
  }));
  $$('#ubox select').forEach((s) => (s.onchange = async () => { const u = S.users[s.dataset.uid]; try { await setDoc(doc(db, 'users', s.dataset.uid), { ...u, groupId: s.value || null, at: Date.now() }); toast('已調整組別'); } catch (e) { toast(errText(e)); } })); }
function renderTeacher() {
  const c = S.cfg;
  $('#app').innerHTML = `<section class="band hero"><div class="wrap"><h1>教師後台</h1><p>管理組別、設定全部完成的截止日、查看各組進度與給回饋。</p></div></section>
  <section class="band"><div class="wrap">
  <div class="panel"><h2>截止日</h2><div class="row3"><div><label class="lbl" for="dl">全部章節完成日期</label><input type="date" id="dl" value="${esc(c.deadline || '')}"></div>
    <label class="chk"><input type="checkbox" id="lk" ${c.lock ? 'checked' : ''}> 截止後鎖定，學生不能再修改</label><button class="pri" id="savedl">儲存截止日</button></div></div>
  <div class="panel"><h2>組別</h2><p class="note">可以新增、改名；只有沒有組員、也沒有內容的組別可以刪除。</p><div id="gl" class="gl">${groups().map(gRow).join('')}</div>
    <div class="bar"><button id="addg">＋ 新增組別</button><span class="st"></span><button class="pri" id="saveg">儲存組別</button></div></div>
  <div class="panel"><h2>各組進度</h2><p class="note">藍色＝已填寫，洋紅外框＝已給回饋。點組名進入閱讀與回饋。</p><div class="scroll" id="mxbox">${mxHTML()}</div></div>
  <div class="panel"><h2>學生名單</h2><div class="scroll" id="ubox">${usersHTML()}</div></div>
  </div></section>`;
  bindUsers();
  $('#savedl').onclick = async () => {
    const v = $('#dl').value;
    let at = null; if (v) { const d = pdate(v); d.setHours(23, 59, 59, 0); at = Timestamp.fromDate(d); }
    try { await updateDoc(doc(db, 'config', 'main'), { deadline: v, deadlineAt: at, lock: $('#lk').checked }); toast('截止日已儲存'); } catch (e) { toast(errText(e)); }
  };
  const bindRows = () => $$('#gl .del').forEach((b) => (b.onclick = () => {
    const id = b.dataset.id;
    if (membersOf(id).length || filledCount(id) || (S.plans[id] && S.plans[id].project)) { toast('這組已有組員或內容，無法刪除'); return; }
    if (b.dataset.c !== '1') { b.dataset.c = '1'; b.textContent = '確定？'; return; }
    b.closest('.grow').remove(); toast('按「儲存組別」後生效');
  }));
  bindRows();
  $('#addg').onclick = () => {
    const ids = $$('#gl input').map((x) => x.dataset.id);
    let n = ids.length + 1; while (ids.includes('g' + String(n).padStart(2, '0'))) n++;
    $('#gl').insertAdjacentHTML('beforeend', gRow({ id: 'g' + String(n).padStart(2, '0'), name: '' }));
    $('#gl').lastElementChild.querySelector('input').focus(); bindRows();
  };
  $('#saveg').onclick = async () => {
    const list = $$('#gl input').map((x) => ({ id: x.dataset.id, name: x.value.trim().slice(0, 40) })).filter((g) => g.name);
    if (!list.length) { toast('至少要有一組'); return; }
    try { await updateDoc(doc(db, 'config', 'main'), { groups: list }); toast('組別已儲存'); renderTeacher(); } catch (e) { toast(errText(e)); }
  };
}
const gRow = (g) => `<div class="grow"><span class="gid">${esc(g.id)}</span><input data-id="${esc(g.id)}" value="${esc(g.name)}" maxlength="40" placeholder="組名" aria-label="組名"><button class="del ghost" data-id="${esc(g.id)}">刪除</button></div>`;
