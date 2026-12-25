// ====== CONFIGURATION ======
// ID d'application (client) créé dans Microsoft Entra ID / Azure.
const CLIENT_ID = '170b3123-2d8a-4b00-9605-4e9fad9e696c';
// "consumers" = comptes Microsoft personnels (OneDrive perso).
const AUTHORITY = 'https://login.microsoftonline.com/consumers/oauth2/v2.0';
const SCOPE = 'Files.Read offline_access';
const GRAPH = 'https://graph.microsoft.com/v1.0';
const RT_KEY = 'od_refresh_token';
const SORT_KEY = 'od_sort';
const SCOPE_KEY = 'od_scope';
const DUR_KEY = 'od_durations';
const SLIDE_DEFAULT = 5;   // secondes par photo, par défaut
const SLIDE_MIN = 1;
const SLIDE_MAX = 60;
const ZOOM_STEP = 80;      // déplacement en pixels pour ↑ / ↓ en zoom

// Langues : les 7 langues les plus parlées dans le monde
const LANGS = ['fr', 'en', 'es', 'zh', 'hi', 'ar', 'bn'];
const LANG = (() => {
  const c = (navigator.language || 'en').slice(0, 2).toLowerCase();
  return LANGS.includes(c) ? c : 'en';
})();

const I18N = {
  fr: {
    appTitle: 'OneDrive Viewer', loginTitle: 'Connexion OneDrive',
    loginWait: 'Connexion à votre compte Microsoft…',
    noConn: 'Aucune connexion mémorisée sur la TV.', reconnect: 'Reconnexion requise :',
    sessionInvalid: 'session de connexion invalide, rechargez la page.',
    retry: '(rechargez la page pour recommencer)', error: 'Erreur : ',
    hintBrowser: 'Rouge : recherche · Jaune : tri · Vert : diaporama · Pause : portée de la recherche · Bleu : dossier précédent · 1 à 5 : colonnes',
    hintViewer: 'OK : zoom largeur · Rouge : rotation · ↑↓ : défilement (zoom) ou durée (diaporama) · Pause : pause · Bleu : retour',
    searchPh: 'Rechercher', searchLabel: 'Recherche : ',
    scope0: 'Dossier actuel', scope1: 'Dossier et sous-dossiers', scope2: 'Tout OneDrive',
    sortLabel: 'Tri : ', cols: ' · {n} col.',
    sort0: 'Nom A→Z', sort1: 'Nom Z→A', sort2: 'Date (récent d’abord)', sort3: 'Date (ancien d’abord)',
    loading: 'Chargement…', searching: 'Recherche…', empty: 'Dossier vide', noResult: 'Aucun résultat',
    count: '{n} élément(s)', folder: 'dossier', video: 'vidéo', photo: 'photo',
    nothing: 'Aucune photo ou vidéo à afficher', root: 'OneDrive',
    confirm: 'Fermer OneDrive Viewer ?', quit: 'Quitter', logout: 'Se déconnecter', cancel: 'Annuler',
    slide: '▶ Diaporama', paused: '❚❚ Pause', rotation: 'rotation', zoom: 'zoom', jsError: 'Erreur JS : ',
  },
  en: {
    appTitle: 'OneDrive Viewer', loginTitle: 'OneDrive sign-in',
    loginWait: 'Signing in to your Microsoft account…',
    noConn: 'No saved sign-in on this TV.', reconnect: 'Sign-in required:',
    sessionInvalid: 'invalid sign-in session, reload the page.',
    retry: '(reload the page to try again)', error: 'Error: ',
    hintBrowser: 'Red: search · Yellow: sort · Green: slideshow · Pause: search scope · Blue: previous folder · 1–5: columns',
    hintViewer: 'OK: full-width zoom · Red: rotate · ↑↓: pan (zoom) or delay (slideshow) · Pause: pause · Blue: back',
    searchPh: 'Search', searchLabel: 'Search: ',
    scope0: 'Current folder', scope1: 'Folder and subfolders', scope2: 'Entire OneDrive',
    sortLabel: 'Sort: ', cols: ' · {n} col.',
    sort0: 'Name A→Z', sort1: 'Name Z→A', sort2: 'Date (newest first)', sort3: 'Date (oldest first)',
    loading: 'Loading…', searching: 'Searching…', empty: 'Empty folder', noResult: 'No results',
    count: '{n} item(s)', folder: 'folder', video: 'video', photo: 'photo',
    nothing: 'No photo or video to show', root: 'OneDrive',
    confirm: 'Close OneDrive Viewer?', quit: 'Quit', logout: 'Sign out', cancel: 'Cancel',
    slide: '▶ Slideshow', paused: '❚❚ Paused', rotation: 'rotation', zoom: 'zoom', jsError: 'JS error: ',
  },
  es: {
    appTitle: 'OneDrive Viewer', loginTitle: 'Inicio de sesión en OneDrive',
    loginWait: 'Iniciando sesión en tu cuenta de Microsoft…',
    noConn: 'No hay sesión guardada en este televisor.', reconnect: 'Se requiere iniciar sesión:',
    sessionInvalid: 'sesión de inicio no válida, recarga la página.',
    retry: '(recarga la página para volver a intentarlo)', error: 'Error: ',
    hintBrowser: 'Rojo: buscar · Amarillo: ordenar · Verde: diapositivas · Pausa: ámbito de búsqueda · Azul: carpeta anterior · 1–5: columnas',
    hintViewer: 'OK: zoom a ancho completo · Rojo: girar · ↑↓: desplazar (zoom) o duración (diapositivas) · Pausa: pausa · Azul: volver',
    searchPh: 'Buscar', searchLabel: 'Búsqueda: ',
    scope0: 'Carpeta actual', scope1: 'Carpeta y subcarpetas', scope2: 'Todo OneDrive',
    sortLabel: 'Orden: ', cols: ' · {n} col.',
    sort0: 'Nombre A→Z', sort1: 'Nombre Z→A', sort2: 'Fecha (más reciente primero)', sort3: 'Fecha (más antigua primero)',
    loading: 'Cargando…', searching: 'Buscando…', empty: 'Carpeta vacía', noResult: 'Sin resultados',
    count: '{n} elemento(s)', folder: 'carpeta', video: 'vídeo', photo: 'foto',
    nothing: 'No hay fotos ni vídeos para mostrar', root: 'OneDrive',
    confirm: '¿Cerrar OneDrive Viewer?', quit: 'Salir', logout: 'Cerrar sesión', cancel: 'Cancelar',
    slide: '▶ Diapositivas', paused: '❚❚ Pausa', rotation: 'rotación', zoom: 'zoom', jsError: 'Error de JS: ',
  },
  zh: {
    appTitle: 'OneDrive 查看器', loginTitle: 'OneDrive 登录',
    loginWait: '正在登录你的 Microsoft 账户…',
    noConn: '此电视上没有保存的登录信息。', reconnect: '需要重新登录：',
    sessionInvalid: '登录会话无效，请刷新页面。',
    retry: '（刷新页面重试）', error: '错误：',
    hintBrowser: '红：搜索 · 黄：排序 · 绿：幻灯片 · 暂停：搜索范围 · 蓝：上一文件夹 · 1–5：列数',
    hintViewer: '确定：全宽缩放 · 红：旋转 · ↑↓：平移（缩放时）或时长（幻灯片）· 暂停：暂停 · 蓝：返回',
    searchPh: '搜索', searchLabel: '搜索：',
    scope0: '当前文件夹', scope1: '文件夹及子文件夹', scope2: '整个 OneDrive',
    sortLabel: '排序：', cols: ' · {n} 列',
    sort0: '名称 A→Z', sort1: '名称 Z→A', sort2: '日期（最新优先）', sort3: '日期（最旧优先）',
    loading: '加载中…', searching: '搜索中…', empty: '文件夹为空', noResult: '没有结果',
    count: '{n} 项', folder: '文件夹', video: '视频', photo: '照片',
    nothing: '没有可显示的照片或视频', root: 'OneDrive',
    confirm: '关闭 OneDrive 查看器？', quit: '退出', logout: '退出登录', cancel: '取消',
    slide: '▶ 幻灯片', paused: '❚❚ 已暂停', rotation: '旋转', zoom: '缩放', jsError: 'JS 错误：',
  },
  hi: {
    appTitle: 'OneDrive व्यूअर', loginTitle: 'OneDrive साइन-इन',
    loginWait: 'आपके Microsoft खाते में साइन इन हो रहा है…',
    noConn: 'इस टीवी पर कोई सहेजा गया साइन-इन नहीं है।', reconnect: 'साइन-इन आवश्यक है:',
    sessionInvalid: 'साइन-इन सत्र अमान्य है, पेज रीलोड करें।',
    retry: '(फिर से कोशिश करने के लिए पेज रीलोड करें)', error: 'त्रुटि: ',
    hintBrowser: 'लाल: खोज · पीला: क्रमबद्ध · हरा: स्लाइडशो · पॉज़: खोज का दायरा · नीला: पिछला फ़ोल्डर · 1–5: कॉलम',
    hintViewer: 'OK: पूरी चौड़ाई ज़ूम · लाल: घुमाएँ · ↑↓: स्क्रॉल (ज़ूम) या अवधि (स्लाइडशो) · पॉज़: रोकें · नीला: वापस',
    searchPh: 'खोजें', searchLabel: 'खोज: ',
    scope0: 'वर्तमान फ़ोल्डर', scope1: 'फ़ोल्डर और उप-फ़ोल्डर', scope2: 'पूरा OneDrive',
    sortLabel: 'क्रम: ', cols: ' · {n} कॉलम',
    sort0: 'नाम A→Z', sort1: 'नाम Z→A', sort2: 'तारीख (नवीनतम पहले)', sort3: 'तारीख (पुराना पहले)',
    loading: 'लोड हो रहा है…', searching: 'खोज रहे हैं…', empty: 'फ़ोल्डर खाली है', noResult: 'कोई परिणाम नहीं',
    count: '{n} आइटम', folder: 'फ़ोल्डर', video: 'वीडियो', photo: 'फ़ोटो',
    nothing: 'दिखाने के लिए कोई फ़ोटो या वीडियो नहीं', root: 'OneDrive',
    confirm: 'OneDrive Viewer बंद करें?', quit: 'बंद करें', logout: 'साइन आउट', cancel: 'रद्द करें',
    slide: '▶ स्लाइडशो', paused: '❚❚ रुका हुआ', rotation: 'घुमाव', zoom: 'ज़ूम', jsError: 'JS त्रुटि: ',
  },
  ar: {
    appTitle: 'عارض OneDrive', loginTitle: 'تسجيل الدخول إلى OneDrive',
    loginWait: 'جارٍ تسجيل الدخول إلى حساب Microsoft…',
    noConn: 'لا يوجد تسجيل دخول محفوظ على هذا التلفاز.', reconnect: 'مطلوب تسجيل الدخول:',
    sessionInvalid: 'جلسة تسجيل الدخول غير صالحة، أعد تحميل الصفحة.',
    retry: '(أعد تحميل الصفحة للمحاولة مجددًا)', error: 'خطأ: ',
    hintBrowser: 'أحمر: بحث · أصفر: ترتيب · أخضر: عرض الشرائح · إيقاف مؤقت: نطاق البحث · أزرق: المجلد السابق · 1–5: الأعمدة',
    hintViewer: 'موافق: تكبير بعرض الشاشة · أحمر: تدوير · ↑↓: تمرير (تكبير) أو المدة (عرض الشرائح) · إيقاف مؤقت: إيقاف · أزرق: رجوع',
    searchPh: 'بحث', searchLabel: 'بحث: ',
    scope0: 'المجلد الحالي', scope1: 'المجلد والمجلدات الفرعية', scope2: 'كامل OneDrive',
    sortLabel: 'ترتيب: ', cols: ' · {n} أعمدة',
    sort0: 'الاسم A→Z', sort1: 'الاسم Z→A', sort2: 'التاريخ (الأحدث أولًا)', sort3: 'التاريخ (الأقدم أولًا)',
    loading: 'جارٍ التحميل…', searching: 'جارٍ البحث…', empty: 'المجلد فارغ', noResult: 'لا توجد نتائج',
    count: '{n} عنصر', folder: 'مجلد', video: 'فيديو', photo: 'صورة',
    nothing: 'لا توجد صور أو فيديوهات للعرض', root: 'OneDrive',
    confirm: 'إغلاق عارض OneDrive؟', quit: 'إغلاق', logout: 'تسجيل الخروج', cancel: 'إلغاء',
    slide: '▶ عرض الشرائح', paused: '❚❚ متوقف مؤقتًا', rotation: 'تدوير', zoom: 'تكبير', jsError: 'خطأ JS: ',
  },
  bn: {
    appTitle: 'OneDrive ভিউয়ার', loginTitle: 'OneDrive সাইন-ইন',
    loginWait: 'আপনার Microsoft অ্যাকাউন্টে সাইন ইন হচ্ছে…',
    noConn: 'এই টিভিতে কোনো সংরক্ষিত সাইন-ইন নেই।', reconnect: 'সাইন-ইন প্রয়োজন:',
    sessionInvalid: 'সাইন-ইন সেশন বৈধ নয়, পেজ রিলোড করুন।',
    retry: '(আবার চেষ্টা করতে পেজ রিলোড করুন)', error: 'ত্রুটি: ',
    hintBrowser: 'লাল: খোঁজ · হলুদ: সাজানো · সবুজ: স্লাইডশো · পজ: খোঁজের পরিসর · নীল: আগের ফোল্ডার · 1–5: কলাম',
    hintViewer: 'OK: পূর্ণ প্রস্থে জুম · লাল: ঘোরান · ↑↓: স্ক্রল (জুম) বা সময় (স্লাইডশো) · পজ: থামান · নীল: ফিরে যান',
    searchPh: 'খুঁজুন', searchLabel: 'খোঁজ: ',
    scope0: 'বর্তমান ফোল্ডার', scope1: 'ফোল্ডার ও উপ-ফোল্ডার', scope2: 'পুরো OneDrive',
    sortLabel: 'সাজানো: ', cols: ' · {n} কলাম',
    sort0: 'নাম A→Z', sort1: 'নাম Z→A', sort2: 'তারিখ (নতুন আগে)', sort3: 'তারিখ (পুরনো আগে)',
    loading: 'লোড হচ্ছে…', searching: 'খোঁজা হচ্ছে…', empty: 'ফোল্ডার খালি', noResult: 'কোনো ফলাফল নেই',
    count: '{n} টি আইটেম', folder: 'ফোল্ডার', video: 'ভিডিও', photo: 'ছবি',
    nothing: 'দেখানোর মতো কোনো ছবি বা ভিডিও নেই', root: 'OneDrive',
    confirm: 'OneDrive Viewer বন্ধ করবেন?', quit: 'বন্ধ করুন', logout: 'সাইন আউট', cancel: 'বাতিল',
    slide: '▶ স্লাইডশো', paused: '❚❚ থামানো', rotation: 'ঘোরানো', zoom: 'জুম', jsError: 'JS ত্রুটি: ',
  },
};

// Traduction d'une clé, avec remplacement de {n} ou {s}
function t(key, vars) {
  let s = (I18N[LANG] && I18N[LANG][key]) || I18N.en[key] || key;
  if (vars) for (const k in vars) s = s.replace('{' + k + '}', vars[k]);
  return s;
}

// Touches de la télécommande webOS
const KEY = {
  LEFT: 37, UP: 38, RIGHT: 39, DOWN: 40, ENTER: 13,
  BACK: 461, ESC: 27, BS: 8,
  RED: 403, GREEN: 404, YELLOW: 405, BLUE: 406,
  PAUSE: 19, PLAY: 415,
};
let COLS = Number(localStorage.getItem('od_cols')) || 4;

const SORT_IDS = ['name', 'name-desc', 'date', 'date-asc'];
const SCOPE_COUNT = 3; // 0 = dossier actuel, 1 = dossier et sous-dossiers, 2 = tout OneDrive

const $ = (id) => document.getElementById(id);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

const state = {
  token: null,
  expires: 0,
  stack: [{ id: null, name: 'OneDrive' }], // null = racine
  all: [],      // contenu brut du dossier courant
  items: [],    // contenu affiché (filtré et trié)
  remote: [],   // résultats de la recherche Microsoft (portées 1 et 2)
  focus: 0,
  query: '',
  scope: Number(localStorage.getItem(SCOPE_KEY)) || 0,
  searching: false,
  sort: localStorage.getItem(SORT_KEY) || 'name',
};
let slideSeconds = Number(localStorage.getItem(DUR_KEY)) || SLIDE_DEFAULT; // durée commune à toutes les photos
let searchTimer = null;
let searchSeq = 0;           // numéro de la recherche en cours (ignore les réponses périmées)
let media = [];
let mIndex = 0;
let rot = 0;                 // rotation de la photo affichée (0, 90, 180, 270)
let zoomOn = false;          // zoom largeur (touche OK)
let panY = 0;                // décalage vertical en zoom (pixels)
let panMax = 0;
let slideActive = false;     // session de diaporama ouverte
let slideRunning = false;    // diaporama en cours (faux = en pause)
let slideTimer = null;
let confirmSel = 2;          // 0 = Quitter, 1 = Se déconnecter, 2 = Annuler

// ====== AUTHENTIFICATION ======
function saveTokens(j) {
  state.token = j.access_token;
  state.expires = Date.now() + j.expires_in * 1000;
  if (j.refresh_token) localStorage.setItem(RT_KEY, j.refresh_token);
}

// Encodage manuel du corps (sans URLSearchParams) pour compatibilité webOS
function encodeForm(params) {
  return Object.keys(params)
    .map((k) => encodeURIComponent(k) + '=' + encodeURIComponent(params[k]))
    .join('&');
}

async function postForm(url, params) {
  const r = await fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: encodeForm(params),
  });
  const j = await r.json();
  return { ok: r.ok, data: j };
}

// Message expliquant pourquoi une reconnexion est demandée (affiché sur l'écran de connexion)
let authNote = '';

async function getToken() {
  if (state.token && Date.now() < state.expires - 60000) return state.token;
  const rt = localStorage.getItem(RT_KEY);
  if (!rt) {
    authNote = t('noConn');
    return null;
  }
  const res = await postForm(`${AUTHORITY}/token`, {
    client_id: CLIENT_ID,
    grant_type: 'refresh_token',
    refresh_token: rt,
    scope: SCOPE,
  });
  if (res.ok) {
    saveTokens(res.data);
    return state.token;
  }
  authNote = t('reconnect') + ' ' + location.origin + ' — ' +
    String(res.data.error || 'erreur') + ' ' + String(res.data.error_description || '').slice(0, 120);
  // Seul un jeton révoqué ou expiré est supprimé ; une autre erreur garde le jeton
  if (res.data.error === 'invalid_grant') localStorage.removeItem(RT_KEY);
  return null;
}

// Connexion web : code d'autorisation + PKCE (adapté aux navigateurs, sans saisie de code)
const REDIRECT_URI = location.origin + location.pathname;
const PKCE_KEY = 'od_pkce';

function randomString(len) {
  const chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-._~';
  const arr = new Uint8Array(len);
  crypto.getRandomValues(arr);
  let s = '';
  for (let i = 0; i < len; i++) s += chars[arr[i] % chars.length];
  return s;
}

function base64url(buf) {
  const bytes = new Uint8Array(buf);
  let s = '';
  for (let i = 0; i < bytes.length; i++) s += String.fromCharCode(bytes[i]);
  return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

// Envoie l'utilisateur sur la page de connexion Microsoft.
// forceLogin : demande de ressaisir le compte (après « Se déconnecter »).
async function startLogin(forceLogin) {
  const verifier = randomString(64);
  const challenge = base64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
  const st = randomString(24);
  sessionStorage.setItem(PKCE_KEY, JSON.stringify({ verifier, state: st }));
  const params = {
    client_id: CLIENT_ID,
    response_type: 'code',
    redirect_uri: REDIRECT_URI,
    response_mode: 'query',
    scope: SCOPE,
    code_challenge: challenge,
    code_challenge_method: 'S256',
    state: st,
  };
  if (forceLogin) params.prompt = 'login';
  location.href = `${AUTHORITY}/authorize?${encodeForm(params)}`;
}

// Échange le code reçu contre des jetons
async function finishLogin(code, st) {
  const saved = JSON.parse(sessionStorage.getItem(PKCE_KEY) || 'null');
  sessionStorage.removeItem(PKCE_KEY);
  if (!saved || saved.state !== st) throw new Error(t('sessionInvalid'));
  const res = await postForm(`${AUTHORITY}/token`, {
    client_id: CLIENT_ID,
    grant_type: 'authorization_code',
    code: code,
    redirect_uri: REDIRECT_URI,
    code_verifier: saved.verifier,
    scope: SCOPE,
  });
  if (!res.ok) throw new Error(res.data.error_description || res.data.error || 'code');
  saveTokens(res.data);
}

// Se déconnecter : efface la connexion mémorisée et ouvre la page de connexion Microsoft
async function logout() {
  localStorage.removeItem(RT_KEY);
  state.token = null;
  state.expires = 0;
  state.all = [];
  state.items = [];
  state.stack = [{ id: null, name: t('root') }];
  hideConfirm();
  $('loginMsg').textContent = t('loginWait');
  show('login');
  await startLogin(true);
}

// ====== GRAPH ======
async function graphGet(url) {
  const token = await getToken();
  const r = await fetch(url, { headers: { Authorization: 'Bearer ' + token } });
  if (!r.ok) throw new Error('Graph ' + r.status);
  return r.json();
}

// Récupère toutes les pages d'une requête Graph
async function pagedGet(url) {
  let all = [];
  while (url) {
    const page = await graphGet(url);
    all = all.concat(page.value || []);
    url = page['@odata.nextLink'] || null;
  }
  return all;
}

const isFolder = (it) => !!it.folder;
const isImage = (it) => !!it.file && (it.file.mimeType || '').startsWith('image/');
const isVideo = (it) => !!it.file && (it.file.mimeType || '').startsWith('video/');
const keepVisible = (it) => isFolder(it) || isImage(it) || isVideo(it);

async function listFolder(id) {
  const base = id ? `${GRAPH}/me/drive/items/${id}/children` : `${GRAPH}/me/drive/root/children`;
  const all = await pagedGet(base + '?$top=200&$expand=thumbnails');
  return all.filter(keepVisible);
}

// ====== TRI ET RECHERCHE ======
function sortItems(list) {
  const byName = (a, b) => a.name.localeCompare(b.name, LANG, { numeric: true });
  const byDate = (a, b) =>
    String(a.lastModifiedDateTime || '').localeCompare(String(b.lastModifiedDateTime || ''));
  const cmp = {
    'name': byName,
    'name-desc': (a, b) => byName(b, a),
    'date': (a, b) => byDate(b, a),
    'date-asc': byDate,
  }[state.sort] || byName;

  return list.slice().sort((a, b) => {
    if (isFolder(a) !== isFolder(b)) return isFolder(a) ? -1 : 1; // dossiers en premier
    return cmp(a, b);
  });
}

// Recherche locale : chaque mot doit figurer dans le nom ou dans les métadonnées
// (appareil, date de prise de vue, lieu). Les tags OneDrive ne sont pas accessibles par l'API.
function matches(it, q) {
  const p = it.photo || {};
  const l = it.location || {};
  const fields = [it.name, p.cameraMake, p.cameraModel, p.takenDateTime, l.displayName, l.city, l.state, l.country]
    .map((v) => String(v || '').toLowerCase());
  return q.toLowerCase().split(/\s+/).every((w) => fields.some((f) => f.includes(w)));
}

function sortLabelText() {
  return t('sort' + SORT_IDS.indexOf(state.sort));
}

function applyView() {
  const q = state.query.trim();
  let list;
  if (!q) list = state.all;
  else if (state.scope === 0) list = state.all.filter((it) => matches(it, q));
  else list = state.remote;
  state.items = sortItems(list);
  state.focus = 0;

  $('sortLabel').textContent = t('sortLabel') + sortLabelText() + t('cols', { n: COLS });
  $('scopeLabel').textContent = t('searchLabel') + t('scope' + state.scope);
  render();

  if (state.searching) $('status').textContent = t('searching');
  else if (!state.all.length && !q) $('status').textContent = t('empty');
  else if (!state.items.length) $('status').textContent = t('noResult');
  else $('status').textContent = t('count', { n: state.items.length });
  updateFocus();
}

function cycleSort() {
  const i = SORT_IDS.indexOf(state.sort);
  state.sort = SORT_IDS[(i + 1) % SORT_IDS.length];
  localStorage.setItem(SORT_KEY, state.sort);
  applyView();
}

// Annule une recherche Microsoft en cours (ses résultats seront ignorés)
function cancelSearch() {
  clearTimeout(searchTimer);
  searchSeq++;
  state.searching = false;
}

// Recherche Microsoft : dossier et sous-dossiers (portée 1) ou tout OneDrive (portée 2)
async function runRemoteSearch() {
  clearTimeout(searchTimer);
  const q = state.query.trim();
  if (!q || state.scope === 0) {
    state.searching = false;
    return applyView();
  }
  const seq = ++searchSeq;
  const cur = currentLevel();
  const base = state.scope === 2 || !cur.id
    ? `${GRAPH}/me/drive/root`
    : `${GRAPH}/me/drive/items/${cur.id}`;
  const url = `${base}/search(q='${encodeURIComponent(q.replace(/'/g, "''"))}')?$top=200&$expand=thumbnails`;

  state.searching = true;
  applyView();
  let errMsg = null;
  try {
    const items = await pagedGet(url);
    if (seq !== searchSeq) return;
    state.remote = items.filter(keepVisible);
  } catch (e) {
    if (seq !== searchSeq) return;
    state.remote = [];
    errMsg = e.message;
  }
  if (seq !== searchSeq) return;
  state.searching = false;
  applyView();
  if (errMsg) $('status').textContent = t('error') + errMsg;
}

function cycleScope() {
  state.scope = (state.scope + 1) % SCOPE_COUNT;
  localStorage.setItem(SCOPE_KEY, String(state.scope));
  if (state.query.trim()) runRemoteSearch();
  else applyView();
}

// ====== NAVIGATION ======
function show(name) {
  ['login', 'browser', 'viewer'].forEach((s) => $(s).classList.toggle('hidden', s !== name));
}

function currentLevel() {
  return state.stack[state.stack.length - 1];
}

async function openCurrent() {
  const cur = currentLevel();
  cancelSearch();
  $('status').textContent = t('loading');
  show('browser');
  $('path').textContent = state.stack.map((s) => s.name).join(' / ');
  state.query = '';
  $('search').value = '';
  try {
    state.all = await listFolder(cur.id);
    applyView();
  } catch (e) {
    $('status').textContent = t('error') + e.message;
  }
}

function render() {
  const grid = $('grid');
  grid.innerHTML = '';
  state.items.forEach((it, i) => {
    const li = document.createElement('li');
    li.className = isFolder(it) ? 'folder' : isVideo(it) ? 'video' : 'photo';
    li.style.width = `calc(${100 / COLS}% - 12px)`;
    if (i === state.focus) li.classList.add('focus');

    // Miniature la plus grande disponible (800 px environ), pour une meilleure netteté
    const th = it.thumbnails && it.thumbnails[0];
    const thumbUrl = th ? ((th.large || th.medium || th.small) || {}).url : null;
    if (thumbUrl && !isFolder(it)) {
      const img = document.createElement('img');
      img.className = 'thumb';
      img.src = thumbUrl;
      img.alt = '';
      li.appendChild(img);
    }

    const label = document.createElement('div');
    label.className = 'label';
    label.textContent = it.name; // textContent : pas d'injection HTML
    li.appendChild(label);
    grid.appendChild(li);
  });
  const focused = grid.children[state.focus];
  if (focused) focused.scrollIntoView({ block: 'nearest' });
}

// Chemin simplifié d'un résultat de recherche (ex. /Photos/2019)
function pathOf(it) {
  const p = it.parentReference && it.parentReference.path;
  return p ? p.replace(/^\/drive\/root:/, '') || '/' : '';
}

function updateFocus() {
  [...$('grid').children].forEach((li, i) => li.classList.toggle('focus', i === state.focus));
  // Barre d'état : position, nom, type et, pour une recherche élargie, le dossier de l'élément
  const sel = state.items[state.focus];
  if (sel) {
    const type = isFolder(sel) ? t('folder') : isVideo(sel) ? t('video') : t('photo');
    const where = state.scope > 0 && state.query.trim() && pathOf(sel) ? ` — ${pathOf(sel)}` : '';
    $('status').textContent = `${state.focus + 1} / ${state.items.length} · ${sel.name} (${type})${where}`;
  }
  const li = $('grid').children[state.focus];
  if (li) li.scrollIntoView({ block: 'nearest' });
}

async function activate(index) {
  const it = state.items[index];
  if (!it) return;
  if (isFolder(it)) {
    if (state.query.trim() && state.scope > 0) {
      // Dossier trouvé par recherche : on l'ouvre directement, le fil d'Ariane est simplifié
      state.stack = [{ id: null, name: t('root') }, { id: it.id, name: it.name }];
    } else {
      state.stack.push({ id: it.id, name: it.name });
    }
    await openCurrent();
  } else {
    media = state.items.filter((x) => !isFolder(x));
    mIndex = media.indexOf(it);
    show('viewer');
    showMedia();
  }
}

// Retour depuis le dossier racine : proposer de fermer l'appli
async function goBack() {
  if (state.stack.length > 1) {
    state.stack.pop();
    await openCurrent();
  } else {
    askQuit();
  }
}

// ====== FERMETURE, DÉCONNEXION ======
function askQuit() {
  confirmSel = 2;
  renderConfirm();
  $('confirm').classList.remove('hidden');
}

function hideConfirm() {
  $('confirm').classList.add('hidden');
}

function renderConfirm() {
  $('btnYes').classList.toggle('focus', confirmSel === 0);
  $('btnLogout').classList.toggle('focus', confirmSel === 1);
  $('btnNo').classList.toggle('focus', confirmSel === 2);
}

function closeApp() {
  if (window.webOS && webOS.platformBack) webOS.platformBack();
  else window.close();
}

// ====== VISIONNEUSE ======
// Nombre de colonnes de la grille (touches 1 à 5), mémorisé
function setCols(n) {
  COLS = n;
  localStorage.setItem('od_cols', String(n));
  applyView();
}

// Orientation EXIF : [rotation, miroir] pour chaque valeur de la balise
const EXIF_ORIENT = { 1: [0, 0], 2: [0, 1], 3: [180, 0], 4: [180, 1], 5: [270, 1], 6: [90, 0], 7: [90, 1], 8: [270, 0] };
let exif = [0, 0];
let currentBlob = null;

// Lit la balise d'orientation EXIF d'un fichier JPEG (1 si absente)
function readExifOrientation(buf) {
  const v = new DataView(buf);
  if (v.getUint16(0) !== 0xFFD8) return 1;
  let off = 2;
  while (off < v.byteLength - 4) {
    const marker = v.getUint16(off);
    if (marker === 0xFFE1) {
      const start = off + 4;
      if (v.getUint32(start) !== 0x45786966) return 1; // "Exif"
      const tiff = start + 6;
      const little = v.getUint16(tiff) === 0x4949;
      const ifd = tiff + v.getUint32(tiff + 4, little);
      const n = v.getUint16(ifd, little);
      for (let i = 0; i < n; i++) {
        const e = ifd + 2 + i * 12;
        if (v.getUint16(e, little) === 0x0112) return v.getUint16(e + 8, little);
      }
      return 1;
    }
    if ((marker & 0xFF00) !== 0xFF00) return 1;
    off += 2 + v.getUint16(off + 2);
  }
  return 1;
}

// Charge l'original, corrige l'orientation EXIF, puis affiche
async function loadOriented(it, url) {
  const img = $('photo');
  try {
    const buf = await (await fetch(url)).arrayBuffer();
    if (media[mIndex] !== it) return;
    exif = EXIF_ORIENT[readExifOrientation(buf)] || [0, 0];
    if (currentBlob) URL.revokeObjectURL(currentBlob);
    currentBlob = URL.createObjectURL(new Blob([buf], { type: it.file.mimeType }));
    img.src = currentBlob;
  } catch (e) {
    if (media[mIndex] !== it) return;
    exif = [0, 0];
    img.src = url; // repli : affichage direct, sans correction d'orientation
  }
  applyRotation();
  refreshCaption();
  img.classList.remove('hidden'); // affichage seulement quand l'orientation est correcte
}

function applyRotation() {
  const img = $('photo');
  const total = (exif[0] + rot) % 360;
  const flip = exif[1] ? -1 : 1;
  const rotated = total === 90 || total === 270;
  const W = window.innerWidth;
  const H = window.innerHeight;
  const nw = img.naturalWidth;
  const nh = img.naturalHeight;
  img.style.maxWidth = 'none';
  img.style.maxHeight = 'none';

  if (zoomOn && nw && nh) {
    // Zoom : la photo, après rotation, occupe toute la largeur de l'écran.
    // OK / ↑↓ permettent ensuite de la faire défiler verticalement.
    const dispH = rotated ? W * nw / nh : W * nh / nw;
    panMax = Math.max(0, (dispH - H) / 2);
    panY = Math.max(-panMax, Math.min(panMax, panY));
    if (rotated) {
      img.style.width = 'auto';
      img.style.height = W + 'px';
      img.style.top = '50%';
      img.style.left = '50%';
      img.style.transform = `translate(-50%, -50%) translateY(${panY}px) rotate(${total}deg) scaleX(${flip})`;
    } else {
      img.style.width = W + 'px';
      img.style.height = 'auto';
      img.style.top = '50%';
      img.style.left = '0';
      img.style.transform = `translateY(-50%) translateY(${panY}px) rotate(${total}deg) scaleX(${flip})`;
    }
    return;
  }

  // Affichage normal : photo entière
  panMax = 0;
  panY = 0;
  if (rotated) {
    // Boîte inversée (largeur = hauteur de l'écran) pour que la photo tourne sans rognage
    img.style.width = '100vh';
    img.style.height = '100vw';
    img.style.top = '50%';
    img.style.left = '50%';
    img.style.transform = `translate(-50%, -50%) rotate(${total}deg) scaleX(${flip})`;
  } else {
    img.style.width = '100%';
    img.style.height = '100%';
    img.style.top = '0';
    img.style.left = '0';
    img.style.transform = `rotate(${total}deg) scaleX(${flip})`;
  }
}

function rotate() {
  const it = media[mIndex];
  if (!it || isVideo(it)) return;
  rot = (rot + 90) % 360;
  applyRotation();
  refreshCaption();
}

// Zoom largeur (touche OK) pour les photos
function toggleZoom() {
  const it = media[mIndex];
  if (!it || isVideo(it)) return;
  zoomOn = !zoomOn;
  panY = 0;
  applyRotation();
  refreshCaption();
}

// Défilement vertical en zoom (↑ / ↓)
function pan(delta) {
  if (!zoomOn) return;
  panY = Math.max(-panMax, Math.min(panMax, panY + delta));
  applyRotation();
}

function refreshCaption() {
  const it = media[mIndex];
  if (!it) return;
  $('caption').textContent =
    `${mIndex + 1} / ${media.length} — ${it.name}` +
    (rot ? ` · ${t('rotation')} ${rot}°` : '') +
    (zoomOn ? ` · ${t('zoom')}` : '');
}

// HEIC/HEIF : le navigateur de la TV ne sait pas les afficher, on utilise la version convertie par Microsoft
function isHeic(it) {
  return /\.(heic|heif)$/i.test(it.name) || /heic|heif/i.test(it.file.mimeType || '');
}

function heicUrl(it) {
  const th = it.thumbnails && it.thumbnails[0];
  const t2 = th && (th.large || th.medium);
  return t2 ? t2.url : null;
}

function showMedia() {
  clearTimeout(slideTimer);
  rot = 0;
  exif = [0, 0];
  zoomOn = false;
  panY = 0;
  const it = media[mIndex];
  const url = it['@microsoft.graph.downloadUrl'];
  const img = $('photo');
  const vid = $('video');

  img.classList.add('hidden');
  vid.classList.add('hidden');
  vid.pause();
  vid.removeAttribute('src');

  if (isVideo(it)) {
    vid.src = url;
    vid.classList.remove('hidden');
    vid.play().catch(() => {});
  } else {
    // Pas d'ancienne photo affichée pendant le chargement : l'image reste masquée jusqu'à l'orientation calculée
    img.removeAttribute('src');
    if (isHeic(it)) {
      img.src = heicUrl(it) || url;
      img.classList.remove('hidden');
    } else {
      loadOriented(it, url);
    }
  }
  applyRotation();
  refreshCaption();
  refreshIndicator();
  scheduleNext();
}

function moveMedia(delta) {
  mIndex = (mIndex + delta + media.length) % media.length;
  showMedia();
}

// ====== DIAPORAMA ======
function getDuration() {
  return slideSeconds;
}

// Durée du diaporama, réglée avec haut / bas et conservée pour toutes les photos suivantes
function setDuration(delta) {
  const it = media[mIndex];
  if (!it || isVideo(it)) return;
  slideSeconds = Math.min(SLIDE_MAX, Math.max(SLIDE_MIN, slideSeconds + delta));
  localStorage.setItem(DUR_KEY, String(slideSeconds));
  refreshIndicator();
  scheduleNext();
}

function scheduleNext() {
  clearTimeout(slideTimer);
  if (!slideActive || !slideRunning) return;
  const it = media[mIndex];
  if (!it || isVideo(it)) return; // une vidéo passe à la suivante à sa fin (onended)
  slideTimer = setTimeout(() => moveMedia(1), getDuration() * 1000);
}

function refreshIndicator() {
  const ind = $('slideIndicator');
  if (!slideActive) {
    ind.classList.add('hidden');
    return;
  }
  const it = media[mIndex];
  const dur = it && !isVideo(it) ? ` · ${getDuration()} s` : '';
  ind.textContent = (slideRunning ? t('slide') : t('paused')) + dur;
  ind.classList.remove('hidden');
}

function startSlideshow() {
  media = state.items.filter((x) => !isFolder(x));
  if (!media.length) {
    $('status').textContent = t('nothing');
    return;
  }
  mIndex = 0;
  slideActive = true;
  slideRunning = true;
  show('viewer');
  showMedia();
}

// Pause / reprise (touche Pause, ou Vert dans la visionneuse)
function togglePause() {
  if (!slideActive) {
    slideActive = true;
    slideRunning = true;
  } else {
    slideRunning = !slideRunning;
  }
  const it = media[mIndex];
  if (it && isVideo(it)) {
    if (slideRunning) $('video').play().catch(() => {});
    else $('video').pause();
  }
  refreshIndicator();
  scheduleNext();
}

function exitViewer() {
  $('video').pause();
  clearTimeout(slideTimer);
  slideActive = false;
  slideRunning = false;
  zoomOn = false;
  refreshIndicator();
  show('browser');
}

$('video').onended = () => {
  if (slideActive && slideRunning) moveMedia(1);
};

// Une fois la photo chargée, ses dimensions servent au calcul du zoom
$('photo').addEventListener('load', () => {
  if (zoomOn) applyRotation();
});

// ====== RECHERCHE ======
$('search').addEventListener('input', (e) => {
  state.query = e.target.value;
  if (state.scope === 0 || !state.query.trim()) {
    cancelSearch();
    applyView();
    return;
  }
  // Recherche Microsoft : lancée après une courte pause de saisie
  clearTimeout(searchTimer);
  state.searching = true;
  searchTimer = setTimeout(runRemoteSearch, 700);
  applyView();
});

// ====== TÉLÉCOMMANDE ======
function onKey(e) {
  // 10009 : code « Retour » envoyé par certaines télécommandes, traité comme la touche Retour
  const k = e.keyCode === 10009 ? KEY.BACK : e.keyCode;
  const active = document.activeElement;

  // Boîte de confirmation : Quitter / Se déconnecter / Annuler
  if (!$('confirm').classList.contains('hidden')) {
    e.preventDefault();
    if (k === KEY.LEFT) confirmSel = Math.max(0, confirmSel - 1);
    else if (k === KEY.RIGHT) confirmSel = Math.min(2, confirmSel + 1);
    else if (k === KEY.ENTER) {
      if (confirmSel === 0) closeApp();
      else if (confirmSel === 1) logout().catch(() => {});
      else hideConfirm();
    } else if (k === KEY.BLUE || k === KEY.BACK || k === KEY.ESC || k === KEY.BS) {
      hideConfirm();
    }
    renderConfirm();
    return;
  }

  // Champ de recherche actif : laisser la saisie fonctionner normalement
  if (active && active.id === 'search') {
    if (k === KEY.PAUSE) {
      e.preventDefault();
      cycleScope();
      return;
    }
    if (k === KEY.DOWN || k === KEY.ENTER || k === KEY.BACK || k === KEY.ESC) {
      e.preventDefault();
      // Valider la recherche si elle est en attente
      if (state.scope > 0 && state.query.trim()) runRemoteSearch();
      active.blur();
      updateFocus();
    }
    return;
  }

  // Visionneuse (photo ou diaporama)
  if (!$('viewer').classList.contains('hidden')) {
    e.preventDefault();
    if (k === KEY.LEFT) moveMedia(-1);
    else if (k === KEY.RIGHT) moveMedia(1);
    else if (k === KEY.UP) {
      if (zoomOn) pan(-ZOOM_STEP);
      else if (slideActive) setDuration(1);
    } else if (k === KEY.DOWN) {
      if (zoomOn) pan(ZOOM_STEP);
      else if (slideActive) setDuration(-1);
    } else if (k === KEY.RED) rotate();
    else if (k === KEY.GREEN || k === KEY.PAUSE) togglePause();
    else if (k === KEY.PLAY && !slideRunning) togglePause();
    else if (k === KEY.ENTER) {
      const v = $('video');
      if (!v.classList.contains('hidden')) v.paused ? v.play() : v.pause();
      else toggleZoom();
    } else if (k === KEY.BLUE || k === KEY.BACK || k === KEY.ESC || k === KEY.BS) {
      exitViewer();
    }
    return;
  }

  if ($('browser').classList.contains('hidden')) return;
  e.preventDefault();

  if (k === KEY.YELLOW) return cycleSort();
  // Rouge : recherche · Pause : portée de la recherche · Bleu : retour
  // (la touche Retour système renvoie à l'accueil de la TV)
  if (k >= 49 && k <= 53) return setCols(k - 48); // touches 1 à 5 : nombre de colonnes
  if (k === KEY.RED) return $('search').focus();
  if (k === KEY.PAUSE) return cycleScope();
  if (k === KEY.BLUE) return goBack();
  if (k === KEY.GREEN || k === KEY.PLAY) return startSlideshow();

  const n = state.items.length;
  if (k === KEY.LEFT) state.focus = Math.max(0, state.focus - 1);
  else if (k === KEY.RIGHT) state.focus = Math.min(n - 1, state.focus + 1);
  else if (k === KEY.UP) state.focus = Math.max(0, state.focus - COLS);
  else if (k === KEY.DOWN) state.focus = Math.min(n - 1, state.focus + COLS);
  else if (k === KEY.ENTER) return activate(state.focus);
  else if (k === KEY.BACK || k === KEY.ESC || k === KEY.BS) return goBack();
  else return;

  updateFocus();
}

// ====== DÉMARRAGE ======
document.addEventListener('keydown', onKey);

// Textes de l'interface dans la langue du téléviseur
function applyLang() {
  document.documentElement.lang = LANG;
  document.documentElement.dir = LANG === 'ar' ? 'rtl' : 'ltr';
  document.title = t('appTitle');
  const set = (id, txt) => { const el = $(id); if (el) el.textContent = txt; };
  set('loginTitle', t('loginTitle'));
  set('hintBrowser', t('hintBrowser'));
  set('hintViewer', t('hintViewer'));
  set('confirmText', t('confirm'));
  set('btnYes', t('quit'));
  set('btnLogout', t('logout'));
  set('btnNo', t('cancel'));
  $('search').placeholder = t('searchPh');
}

async function init() {
  applyLang();
  try {
    const params = new URLSearchParams(location.search);
    if (params.get('error')) {
      throw new Error(params.get('error_description') || params.get('error'));
    }
    if (params.get('code')) {
      await finishLogin(params.get('code'), params.get('state'));
      // Retire le code de l'adresse, pour ne pas le réutiliser au rechargement
      history.replaceState(null, '', location.pathname);
    }
    const token = await getToken();
    if (!token) {
      $('loginMsg').textContent = authNote || t('loginWait');
      show('login');
      await startLogin(false);
      return;
    }
    state.stack = [{ id: null, name: t('root') }];
    await openCurrent();
  } catch (e) {
    show('login');
    $('loginMsg').textContent = t('error') + e.message + ' ' + t('retry');
  }
}

init();
