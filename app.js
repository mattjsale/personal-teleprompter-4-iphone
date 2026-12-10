// ---------- Setup / Preview screen ----------

const video = document.getElementById('preview');
const cameraHud = document.getElementById('camera-hud');
const flipBtn = document.getElementById('flip-camera-btn');
const loadScriptBtn = document.getElementById('load-script-btn');
const scriptOverlay = document.getElementById('script-overlay');

let currentStream = null;
let facingMode = 'user';

function stopCurrentStream() {
  if (currentStream) {
    currentStream.getTracks().forEach((t) => t.stop());
    currentStream = null;
  }
}

async function startCamera(mode) {
  stopCurrentStream();
  cameraHud.textContent = 'Loading camera...';
  try {
    const stream = await navigator.mediaDevices.getUserMedia({
      audio: true,
      video: {
        facingMode: mode,
        width: { ideal: 1920 },
        height: { ideal: 1080 },
        frameRate: { ideal: 60 }
      }
    });
    currentStream = stream;
    video.srcObject = stream;
    video.classList.toggle('mirrored', mode === 'user');

    const track = stream.getVideoTracks()[0];
    const s = track.getSettings();
    cameraHud.textContent =
      `${s.width}x${s.height} @ ${Math.round(s.frameRate)}fps — ${track.label || mode}`;
  } catch (err) {
    cameraHud.textContent = 'Camera error: ' + err.message;
  }
}

flipBtn.addEventListener('click', () => {
  facingMode = facingMode === 'user' ? 'environment' : 'user';
  startCamera(facingMode);
});

// ---------- Script input ----------

const scriptSource = document.getElementById('script-source');
const scriptPreviewScreen = document.getElementById('script-preview');
const xlsxInput = document.getElementById('xlsx-input');
const sheetPicker = document.getElementById('sheet-picker');
const sheetSelect = document.getElementById('sheet-select');
const sheetConfirmBtn = document.getElementById('sheet-confirm-btn');
const pasteInput = document.getElementById('paste-input');
const parsePasteBtn = document.getElementById('parse-paste-btn');
const parseError = document.getElementById('parse-error');
const scriptBackBtn = document.getElementById('script-back-btn');
const previewList = document.getElementById('preview-list');
const previewBackBtn = document.getElementById('preview-back-btn');
const previewConfirmBtn = document.getElementById('preview-confirm-btn');

let workbook = null;
let scriptBlocks = [];

function showScriptSub(id) {
  document.querySelectorAll('.script-sub').forEach((el) => el.classList.remove('active'));
  document.getElementById(id).classList.add('active');
}

function formatTime(sec) {
  const m = Math.floor(sec / 60);
  const s = String(Math.floor(sec % 60)).padStart(2, '0');
  return `${m}:${s}`;
}

function renderPreview(blocks) {
  previewList.innerHTML = '';
  blocks.forEach((b) => {
    const div = document.createElement('div');
    div.className = 'preview-block';
    const label = b.section ? `${formatTime(b.startSec)}–${formatTime(b.endSec)} — ${b.section}` : `${formatTime(b.startSec)}–${formatTime(b.endSec)}`;
    div.innerHTML = `<div class="meta">${label}</div><div class="text"></div>`;
    div.querySelector('.text').textContent = b.text;
    previewList.appendChild(div);
  });
}

function acceptBlocks(blocks, error) {
  parseError.textContent = '';
  if (error) {
    parseError.textContent = error;
    return;
  }
  scriptBlocks = blocks;
  renderPreview(blocks);
  showScriptSub('script-preview');
}

loadScriptBtn.addEventListener('click', () => {
  scriptOverlay.classList.add('active');
  showScriptSub('script-source');
});

scriptBackBtn.addEventListener('click', () => {
  scriptOverlay.classList.remove('active');
});

xlsxInput.addEventListener('change', async () => {
  const file = xlsxInput.files[0];
  if (!file) return;
  parseError.textContent = '';
  try {
    const data = await file.arrayBuffer();
    workbook = XLSX.read(data, { type: 'array' });
    sheetSelect.innerHTML = '';
    workbook.SheetNames.forEach((name) => {
      const opt = document.createElement('option');
      opt.value = name;
      opt.textContent = name;
      sheetSelect.appendChild(opt);
    });
    // default to a sheet whose name looks like a script sheet, if any
    const scriptSheet = workbook.SheetNames.find((n) => /script/i.test(n));
    if (scriptSheet) sheetSelect.value = scriptSheet;
    sheetPicker.classList.add('active');
  } catch (err) {
    parseError.textContent = 'Could not read that file: ' + err.message;
  }
});

sheetConfirmBtn.addEventListener('click', () => {
  if (!workbook) return;
  const ws = workbook.Sheets[sheetSelect.value];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  const { blocks, error } = parseScriptRows(rows);
  acceptBlocks(blocks, error);
});

parsePasteBtn.addEventListener('click', () => {
  const rows = pastedTextToRows(pasteInput.value);
  const { blocks, error } = parseScriptRows(rows);
  acceptBlocks(blocks, error);
});

previewBackBtn.addEventListener('click', () => {
  showScriptSub('script-source');
});

previewConfirmBtn.addEventListener('click', () => {
  scriptOverlay.classList.remove('active');
  // TODO (next phase): hand scriptBlocks off to the teleprompter/recording screen
  console.log('Confirmed script blocks:', scriptBlocks);
});

if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('sw.js');
  });

  // When a newly-pushed service worker takes over, reload once so the
  // page itself picks up the latest HTML/CSS/JS automatically.
  let hasReloaded = false;
  navigator.serviceWorker.addEventListener('controllerchange', () => {
    if (hasReloaded) return;
    hasReloaded = true;
    window.location.reload();
  });
}

startCamera(facingMode);
