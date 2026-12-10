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
      // Turn off the call-oriented processing (echo cancellation, noise
      // suppression, auto gain) iOS applies by default — it's tuned for
      // voice calls and tends to make a close-talking room recording sound
      // thin, "pumping," or processed. Plain, unprocessed mic audio instead.
      audio: {
        echoCancellation: false,
        noiseSuppression: false,
        autoGainControl: false
      },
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
    const audioTrack = stream.getAudioTracks()[0];
    const as = audioTrack ? audioTrack.getSettings() : null;
    const audioLine = as
      ? `audio: ${audioTrack.label || 'mic'}${as.sampleRate ? ' @ ' + as.sampleRate + 'Hz' : ''}${as.echoCancellation !== undefined ? ', echoCancel ' + as.echoCancellation : ''}`
      : 'audio: none';
    cameraHud.textContent =
      `${s.width}x${s.height} @ ${Math.round(s.frameRate)}fps — ${track.label || mode}\n${audioLine}`;
  } catch (err) {
    cameraHud.textContent = 'Camera error: ' + err.message;
  }
}

flipBtn.addEventListener('click', () => {
  facingMode = facingMode === 'user' ? 'environment' : 'user';
  startCamera(facingMode);
});

// ---------- Display settings (font size / overlay darkness), persisted ----------

const settingsBtn = document.getElementById('settings-btn');
const settingsOverlay = document.getElementById('settings-overlay');
const settingsCloseBtn = document.getElementById('settings-close-btn');
const fontSizeRange = document.getElementById('font-size-range');
const overlayDarknessRange = document.getElementById('overlay-darkness-range');
const wpmRange = document.getElementById('wpm-range');
const wpmValueEl = document.getElementById('wpm-value');

const DEFAULT_SETTINGS = { fontSize: 30, overlayDarkness: 0, wpm: 140 };

function loadSettings() {
  try {
    const saved = JSON.parse(localStorage.getItem('tp-settings') || '{}');
    return { ...DEFAULT_SETTINGS, ...saved };
  } catch (e) {
    return { ...DEFAULT_SETTINGS };
  }
}

function applySettings(settings) {
  document.documentElement.style.setProperty('--tp-font-size', settings.fontSize + 'px');
  document.documentElement.style.setProperty('--tp-overlay-darkness', settings.overlayDarkness);
  fontSizeRange.value = settings.fontSize;
  overlayDarknessRange.value = settings.overlayDarkness;
  wpmRange.value = settings.wpm;
  wpmValueEl.textContent = settings.wpm;
}

function saveSettings(settings) {
  localStorage.setItem('tp-settings', JSON.stringify(settings));
}

let currentSettings = loadSettings();
applySettings(currentSettings);

function openSettings() { settingsOverlay.classList.add('active'); }
settingsBtn.addEventListener('click', openSettings);
settingsCloseBtn.addEventListener('click', () => settingsOverlay.classList.remove('active'));

fontSizeRange.addEventListener('input', () => {
  currentSettings.fontSize = Number(fontSizeRange.value);
  applySettings(currentSettings);
  saveSettings(currentSettings);
});

overlayDarknessRange.addEventListener('input', () => {
  currentSettings.overlayDarkness = Number(overlayDarknessRange.value);
  applySettings(currentSettings);
  saveSettings(currentSettings);
});

wpmRange.addEventListener('input', () => {
  currentSettings.wpm = Number(wpmRange.value);
  applySettings(currentSettings);
  saveSettings(currentSettings);
  repaceLoadedScript();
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
let rawScriptBlocks = []; // parsed from the sheet, before WPM pacing is applied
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
  rawScriptBlocks = blocks;
  scriptBlocks = applyWpmPacing(rawScriptBlocks, currentSettings.wpm);
  renderPreview(scriptBlocks);
  showScriptSub('script-preview');
}

// Re-times the already-loaded script when the pace setting changes, so it
// takes effect right away instead of only on the next script load.
function repaceLoadedScript() {
  if (rawScriptBlocks.length === 0) return;
  scriptBlocks = applyWpmPacing(rawScriptBlocks, currentSettings.wpm);
  if (document.getElementById('script-preview').classList.contains('active')) {
    renderPreview(scriptBlocks);
  }
  if (document.body.classList.contains('mode-teleprompter')) {
    // stay on the same paragraph rather than jumping to whatever paragraph
    // the old absolute elapsed time now lands in under the new pacing
    jumpToBlock(Math.max(activeBlockIndex, 0));
  }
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
  enterTeleprompterMode(scriptBlocks);
});

// ---------- Teleprompter + recording ----------

const backToSetupBtn = document.getElementById('back-to-setup-btn');
const teleprompterTextEl = document.getElementById('teleprompter-text');
const teleprompterWrap = document.getElementById('teleprompter-text-wrap');
const recTimerEl = document.getElementById('rec-timer');
const navControls = document.getElementById('teleprompter-nav-controls');
const prevBlockBtn = document.getElementById('prev-block-btn');
const pauseResumeBtn = document.getElementById('pause-resume-btn');
const nextBlockBtn = document.getElementById('next-block-btn');
const settingsBtnTp = document.getElementById('settings-btn-tp');
const recordBtn = document.getElementById('record-btn');
const stopBtn = document.getElementById('stop-btn');
const saveBtn = document.getElementById('save-btn');
const discardBtn = document.getElementById('discard-btn');

let blockEls = [];
let activeBlockIndex = 0;
let isPaused = false;
let manualOffsetSec = 0; // added to real elapsed time; lets Prev/Next/pause "nudge" without affecting recording speed
let recordStartMs = 0;
let rafId = null;

let recorder = null;
let chunks = [];
let recordedBlob = null;
let wakeLock = null;

function buildTeleprompterText(blocks) {
  teleprompterTextEl.innerHTML = '';
  const padTop = document.createElement('div');
  padTop.style.height = '70vh';
  teleprompterTextEl.appendChild(padTop);

  blockEls = blocks.map((b) => {
    const div = document.createElement('div');
    div.className = 'tp-block';
    const sectionEl = document.createElement('div');
    sectionEl.className = 'tp-section';
    sectionEl.textContent = b.section || '';
    const textEl = document.createElement('div');
    textEl.className = 'tp-text';
    textEl.textContent = b.text;
    div.appendChild(sectionEl);
    div.appendChild(textEl);
    teleprompterTextEl.appendChild(div);
    return div;
  });

  const padBottom = document.createElement('div');
  padBottom.style.height = '70vh';
  teleprompterTextEl.appendChild(padBottom);
}

function getReadingLineY() {
  return teleprompterWrap.clientHeight * 0.4;
}

function scrollToElapsed(elapsedSec) {
  // Which block is "current" (for the highlight fade) is still per-block...
  let idx = scriptBlocks.findIndex((b) => elapsedSec < b.endSec);
  if (idx === -1) idx = scriptBlocks.length - 1;
  if (idx !== activeBlockIndex) {
    blockEls.forEach((el, i) => el.classList.toggle('current', i === idx));
    activeBlockIndex = idx;
  }

  // ...but the actual scroll position is one continuous function across the
  // whole script (not reset per-block), so there's no jump at paragraph
  // boundaries even though there's a visual gap between blocks.
  const firstStart = scriptBlocks[0].startSec;
  const lastEnd = scriptBlocks[scriptBlocks.length - 1].endSec;
  const totalDuration = Math.max(lastEnd - firstStart, 0.1);
  const firstTop = blockEls[0].offsetTop;
  const lastEl = blockEls[blockEls.length - 1];
  const totalHeight = lastEl.offsetTop + lastEl.offsetHeight - firstTop;
  const progress = Math.min(Math.max((elapsedSec - firstStart) / totalDuration, 0), 1);
  teleprompterWrap.scrollTop = firstTop + progress * totalHeight - getReadingLineY();
}

function currentElapsed() {
  return manualOffsetSec + (Date.now() - recordStartMs) / 1000;
}

function tick() {
  if (!isPaused) scrollToElapsed(currentElapsed());
  rafId = requestAnimationFrame(tick);
}

function jumpToBlock(idx) {
  if (idx < 0 || idx >= scriptBlocks.length) return;
  manualOffsetSec = scriptBlocks[idx].startSec - (Date.now() - recordStartMs) / 1000;
  scrollToElapsed(currentElapsed());
}

function setRecordPhase(phase) {
  recordBtn.style.display = phase === 'ready' ? '' : 'none';
  stopBtn.style.display = phase === 'recording' ? '' : 'none';
  saveBtn.style.display = phase === 'review' ? '' : 'none';
  discardBtn.style.display = phase === 'review' ? '' : 'none';
  // Prev/Next are available both before recording (to pick a starting point)
  // and during it; Pause only makes sense while actually recording.
  navControls.style.display = (phase === 'recording' || phase === 'ready') ? 'flex' : 'none';
  pauseResumeBtn.style.display = phase === 'recording' ? '' : 'none';
  recTimerEl.style.display = phase === 'recording' ? '' : 'none';
  backToSetupBtn.style.display = phase === 'ready' ? '' : 'none';
}

function enterTeleprompterMode(blocks) {
  document.body.classList.add('mode-teleprompter');
  buildTeleprompterText(blocks);
  activeBlockIndex = -1;
  recordStartMs = Date.now();
  manualOffsetSec = 0;
  scrollToElapsed(0);
  setRecordPhase('ready');
}

backToSetupBtn.addEventListener('click', () => {
  document.body.classList.remove('mode-teleprompter');
});

prevBlockBtn.addEventListener('click', () => jumpToBlock(activeBlockIndex - 1));
nextBlockBtn.addEventListener('click', () => jumpToBlock(activeBlockIndex + 1));
settingsBtnTp.addEventListener('click', openSettings);

pauseResumeBtn.addEventListener('click', () => {
  if (!isPaused) {
    isPaused = true;
    pauseResumeBtn.textContent = 'Resume';
  } else {
    // keep elapsed continuous across the pause, regardless of how long it was paused
    const frozenElapsed = currentElapsed();
    isPaused = false;
    manualOffsetSec = frozenElapsed - (Date.now() - recordStartMs) / 1000;
    pauseResumeBtn.textContent = 'Pause';
  }
});

function pickMimeType() {
  const candidates = [
    'video/mp4;codecs=h264,aac',
    'video/mp4',
    'video/webm;codecs=vp9,opus',
    'video/webm'
  ];
  for (const c of candidates) {
    if (window.MediaRecorder && MediaRecorder.isTypeSupported(c)) return c;
  }
  return '';
}

async function requestWakeLock() {
  try {
    if ('wakeLock' in navigator) wakeLock = await navigator.wakeLock.request('screen');
  } catch (err) { /* not fatal — screen may just dim/lock during a long take */ }
}

async function releaseWakeLock() {
  if (wakeLock) {
    try { await wakeLock.release(); } catch (e) {}
    wakeLock = null;
  }
}

function updateRecTimer() {
  const secs = Math.floor((Date.now() - recordStartMs) / 1000);
  const m = Math.floor(secs / 60);
  const s = String(secs % 60).padStart(2, '0');
  recTimerEl.textContent = `${m}:${s}`;
}
let timerInterval = null;

const COUNTDOWN_SECONDS = 3; // fixed — not exposed as a setting
const countdownOverlay = document.getElementById('countdown-overlay');
const countdownNumberEl = document.getElementById('countdown-number');

function runCountdown() {
  return new Promise((resolve) => {
    let n = COUNTDOWN_SECONDS;
    countdownOverlay.classList.add('active');
    countdownNumberEl.textContent = n;
    const interval = setInterval(() => {
      n -= 1;
      if (n <= 0) {
        clearInterval(interval);
        countdownOverlay.classList.remove('active');
        resolve();
      } else {
        countdownNumberEl.textContent = n;
      }
    }, 1000);
  });
}

async function beginRecording() {
  chunks = [];
  recordedBlob = null;
  const mimeType = pickMimeType();
  const recorderOpts = { videoBitsPerSecond: 10_000_000, audioBitsPerSecond: 192_000 };
  if (mimeType) recorderOpts.mimeType = mimeType;

  try {
    recorder = new MediaRecorder(currentStream, recorderOpts);
  } catch (err) {
    cameraHud.textContent = 'Recorder error: ' + err.message;
    return;
  }
  recorder.ondataavailable = (e) => {
    if (e.data && e.data.size > 0) chunks.push(e.data);
  };
  recorder.onstop = () => {
    const outType = recorder.mimeType || 'video/mp4';
    recordedBlob = new Blob(chunks, { type: outType });
  };

  await requestWakeLock();

  // Start from wherever Prev/Next left the view positioned, not always block 0
  const startIdx = Math.max(activeBlockIndex, 0);
  recordStartMs = Date.now();
  manualOffsetSec = scriptBlocks[startIdx].startSec;
  isPaused = false;
  pauseResumeBtn.textContent = 'Pause';
  recorder.start();
  tick();
  timerInterval = setInterval(updateRecTimer, 250);

  setRecordPhase('recording');
}

recordBtn.addEventListener('click', async () => {
  recordBtn.disabled = true;
  await runCountdown();
  recordBtn.disabled = false;
  beginRecording();
});

stopBtn.addEventListener('click', async () => {
  recorder.stop();
  cancelAnimationFrame(rafId);
  clearInterval(timerInterval);
  await releaseWakeLock();
  setRecordPhase('review');
});

saveBtn.addEventListener('click', async () => {
  if (!recordedBlob) return;
  const ext = recordedBlob.type.includes('mp4') ? 'mp4' : 'webm';
  const file = new File([recordedBlob], `teleprompter-${Date.now()}.${ext}`, { type: recordedBlob.type });

  if (navigator.canShare && navigator.canShare({ files: [file] })) {
    try {
      await navigator.share({ files: [file], title: 'Teleprompter recording' });
    } catch (err) { /* user cancelled the share sheet — not an error */ }
  } else {
    const url = URL.createObjectURL(recordedBlob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `teleprompter-${Date.now()}.${ext}`;
    document.body.appendChild(a);
    a.click();
    a.remove();
  }
});

discardBtn.addEventListener('click', () => {
  recordedBlob = null;
  chunks = [];
  // Deliberately leave the scroll position where it was when you stopped —
  // use Prev/Next to pick where the next take should start from.
  setRecordPhase('ready');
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
