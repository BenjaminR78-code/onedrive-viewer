// ====== CONFIGURATION ======
// ID d'application (client) créé dans Microsoft Entra ID / Azure.
const CLIENT_ID = '170b3123-2d8a-4b00-9605-4e9fad9e696c';
// "consumers" = comptes Microsoft personnels (OneDrive perso).
const AUTHORITY = 'https://login.microsoftonline.com/consumers/oauth2/v2.0';
const SCOPE = 'Files.Read offline_access';
const GRAPH = 'https://graph.microsoft.com/v1.0';
const RT_KEY = 'od_refresh_token';
const SORT_KEY = 'od_sort';
const DUR_KEY = 'od_durations';
const SLIDE_DEFAULT = 5;   // secondes par photo, par défaut
const SLIDE_MIN = 1;
const SLIDE_MAX = 60;

// Touches de la télécommande webOS
const KEY = {
  LEFT: 37, UP: 38, RIGHT: 39, DOWN: 40, ENTER: 13,
  BACK: 461, ESC: 27, BS: 8,
  RED: 403, GREEN: 404, YELLOW: 405, BLUE: 406,
  PAUSE: 19, PLAY: 415,
};
let COLS = Number(localStorage.getItem('od_cols')) || 4;

const SORTS = [
  { id: 'name', label: 'Nom A→Z' },
  { id: 'name-desc', label: 'Nom Z→A' },
  { id: 'date', label: 'Date (récent d’abord)' },
  { id: 'date-asc', label: 'Date (ancien d’abord)' },
];

const $ = (id) => document.getElementById(id);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

const state = {
  token: null,
  expires: 0,
  stack: [{ id: null, name: 'OneDrive' }], // null = racine
  all: [],      // contenu brut du dossier courant
  items: [],    // contenu filtré et trié, affiché
  focus: 0,
  query: '',
  sort: localStorage.getItem(SORT_KEY) || 'name',
};
let slideSeconds = Number(localStorage.getItem(DUR_KEY)) || SLIDE_DEFAULT; // durée commune à toutes les photos
let media = [];
let mIndex = 0;
let rot = 0;                 // rotation de la photo affichée (0, 90, 180, 270)
let slideActive = false;     // session de diaporama ouverte
let slideRunning = false;    // diaporama en cours (faux = en pause)
let slideTimer = null;
let confirmSel = 1;          // 0 = Oui, 1 = Non (fermeture de l'appli)

// ====== AUTHENTIFICATION (device code flow) ======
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
    authNote = 'Aucune connexion mémorisée sur la TV.';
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
  authNote = 'Origine : ' + location.origin + ' — Reconnexion : ' +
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

// Envoie l'utilisateur sur la page de connexion Microsoft
async function startLogin() {
  const verifier = randomString(64);
  const challenge = base64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
  const st = randomString(24);
  sessionStorage.setItem(PKCE_KEY, JSON.stringify({ verifier, state: st }));
  const q = encodeForm({
    client_id: CLIENT_ID,
    response_type: 'code',
    redirect_uri: REDIRECT_URI,
    response_mode: 'query',
    scope: SCOPE,
    code_challenge: challenge,
    code_challenge_method: 'S256',
    state: st,
  });
  location.href = `${AUTHORITY}/authorize?${q}`;
}

// Échange le code reçu contre des jetons
async function finishLogin(code, st) {
  const saved = JSON.parse(sessionStorage.getItem(PKCE_KEY) || 'null');
  sessionStorage.removeItem(PKCE_KEY);
  if (!saved || saved.state !== st) throw new Error('session de connexion invalide, rechargez la page.');
  const res = await postForm(`${AUTHORITY}/token`, {
    client_id: CLIENT_ID,
    grant_type: 'authorization_code',
    code: code,
    redirect_uri: REDIRECT_URI,
    code_verifier: saved.verifier,
    scope: SCOPE,
  });
  if (!res.ok) throw new Error(res.data.error_description || res.data.error || 'échange du code');
  saveTokens(res.data);
}

// ====== GRAPH ======
async function graphGet(url) {
  const token = await getToken();
  const r = await fetch(url, { headers: { Authorization: 'Bearer ' + token } });
  if (!r.ok) throw new Error('Graph ' + r.status);
  return r.json();
}

const isFolder = (it) => !!it.folder;
const isImage = (it) => !!it.file && (it.file.mimeType || '').startsWith('image/');
const isVideo = (it) => !!it.file && (it.file.mimeType || '').startsWith('video/');

async function listFolder(id) {
  let url = id
    ? `${GRAPH}/me/drive/items/${id}/children`
    : `${GRAPH}/me/drive/root/children`;
  url += '?$top=200&$expand=thumbnails';

  let all = [];
  while (url) {
    const page = await graphGet(url);
    all = all.concat(page.value || []);
    url = page['@odata.nextLink'] || null;
  }
  return all.filter((it) => isFolder(it) || isImage(it) || isVideo(it));
}

// ====== TRI ET RECHERCHE ======
function sortItems(list) {
  const byName = (a, b) => a.name.localeCompare(b.name, 'fr', { numeric: true });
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

function applyView() {
  const q = state.query.trim().toLowerCase();
  let list = state.all;
  if (q) list = list.filter((it) => it.name.toLowerCase().includes(q));
  state.items = sortItems(list);
  state.focus = 0;

  $('sortLabel').textContent = 'Tri : ' + SORTS.find((s) => s.id === state.sort).label + ` · ${COLS} col.`;
  render();

  if (!state.all.length) $('status').textContent = 'Dossier vide';
  else if (!state.items.length) $('status').textContent = 'Aucun résultat';
  else $('status').textContent = `${state.items.length} élément(s)`;
  updateFocus();
}

function cycleSort() {
  const i = SORTS.findIndex((s) => s.id === state.sort);
  state.sort = SORTS[(i + 1) % SORTS.length].id;
  localStorage.setItem(SORT_KEY, state.sort);
  applyView();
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
  $('status').textContent = 'Chargement…';
  show('browser');
  $('path').textContent = state.stack.map((s) => s.name).join(' / ');
  state.query = '';
  $('search').value = '';
  try {
    state.all = await listFolder(cur.id);
    applyView();
  } catch (e) {
    $('status').textContent = 'Erreur : ' + e.message;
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

function updateFocus() {
  [...$('grid').children].forEach((li, i) => li.classList.toggle('focus', i === state.focus));
  // Barre d'état : position, nom et type de l'élément sélectionné
  const sel = state.items[state.focus];
  if (sel) {
    const type = isFolder(sel) ? 'dossier' : isVideo(sel) ? 'vidéo' : 'photo';
    $('status').textContent = `${state.focus + 1} / ${state.items.length} · ${sel.name} (${type})`;
  }
  const li = $('grid').children[state.focus];
  if (li) li.scrollIntoView({ block: 'nearest' });
}

async function activate(index) {
  const it = state.items[index];
  if (!it) return;
  if (isFolder(it)) {
    state.stack.push({ id: it.id, name: it.name });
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

// ====== FERMETURE DE L'APPLI ======
function askQuit() {
  confirmSel = 1;
  renderConfirm();
  $('confirm').classList.remove('hidden');
}

function hideConfirm() {
  $('confirm').classList.add('hidden');
}

function renderConfirm() {
  $('btnYes').classList.toggle('focus', confirmSel === 0);
  $('btnNo').classList.toggle('focus', confirmSel === 1);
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
  if (total === 90 || total === 270) {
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

function refreshCaption() {
  const it = media[mIndex];
  if (!it) return;
  $('caption').textContent =
    `${mIndex + 1} / ${media.length} — ${it.name}` + (rot ? ` · rotation ${rot}°` : '');
}

// HEIC/HEIF : le navigateur de la TV ne sait pas les afficher, on utilise la version convertie par Microsoft
function isHeic(it) {
  return /\.(heic|heif)$/i.test(it.name) || /heic|heif/i.test(it.file.mimeType || '');
}

function heicUrl(it) {
  const th = it.thumbnails && it.thumbnails[0];
  const t = th && (th.large || th.medium);
  return t ? t.url : null;
}

function showMedia() {
  clearTimeout(slideTimer);
  rot = 0;
  exif = [0, 0];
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
  ind.textContent = (slideRunning ? '▶ Diaporama' : '❚❚ Pause') + dur;
  ind.classList.remove('hidden');
}

function startSlideshow() {
  media = state.items.filter((x) => !isFolder(x));
  if (!media.length) {
    $('status').textContent = 'Aucune photo ou vidéo à afficher';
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
  refreshIndicator();
  show('browser');
}

$('video').onended = () => {
  if (slideActive && slideRunning) moveMedia(1);
};

// ====== RECHERCHE ======
$('search').addEventListener('input', (e) => {
  state.query = e.target.value;
  applyView();
});

// ====== TÉLÉCOMMANDE ======
function onKey(e) {
  // 10009 : code « Retour » envoyé par certaines télécommandes, traité comme la touche Retour
  const k = e.keyCode === 10009 ? KEY.BACK : e.keyCode;
  const active = document.activeElement;

  // Boîte de confirmation de fermeture
  if (!$('confirm').classList.contains('hidden')) {
    e.preventDefault();
    if (k === KEY.LEFT) confirmSel = 0;
    else if (k === KEY.RIGHT) confirmSel = 1;
    else if (k === KEY.ENTER) {
      if (confirmSel === 0) closeApp();
      else hideConfirm();
    } else if (k === KEY.BLUE || k === KEY.BACK || k === KEY.ESC || k === KEY.BS) {
      hideConfirm();
    }
    renderConfirm();
    return;
  }

  // Champ de recherche actif : laisser la saisie fonctionner normalement
  if (active && active.id === 'search') {
    if (k === KEY.DOWN || k === KEY.ENTER || k === KEY.BACK || k === KEY.ESC) {
      e.preventDefault();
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
    else if (k === KEY.UP && slideActive) setDuration(1);
    else if (k === KEY.DOWN && slideActive) setDuration(-1);
    else if (k === KEY.RED) rotate();
    else if (k === KEY.GREEN || k === KEY.PAUSE) togglePause();
    else if (k === KEY.PLAY && !slideRunning) togglePause();
    else if (k === KEY.ENTER) {
      const v = $('video');
      if (!v.classList.contains('hidden')) v.paused ? v.play() : v.pause();
    } else if (k === KEY.BLUE || k === KEY.BACK || k === KEY.ESC || k === KEY.BS) {
      exitViewer();
    }
    return;
  }

  if ($('browser').classList.contains('hidden')) return;
  e.preventDefault();

  if (k === KEY.YELLOW) return cycleSort();
  // Rouge : recherche · Bleu : retour (la touche Retour système renvoie à l'accueil de la TV)
  if (k >= 49 && k <= 53) return setCols(k - 48); // touches 1 à 5 : nombre de colonnes
  if (k === KEY.RED) return $('search').focus();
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

async function init() {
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
      $('loginMsg').textContent = authNote || 'Connexion à votre compte Microsoft…';
      show('login');
      await startLogin();
      return;
    }
    state.stack = [{ id: null, name: 'OneDrive' }];
    await openCurrent();
  } catch (e) {
    show('login');
    $('loginMsg').textContent = 'Erreur : ' + e.message + ' (rechargez la page pour recommencer)';
  }
}

init();
