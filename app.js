// ---------- Setup / Preview screen ----------

const video = document.getElementById('preview');
const cameraHud = document.getElementById('camera-hud');
const flipBtn = document.getElementById('flip-camera-btn');
const loadScriptBtn = document.getElementById('load-script-btn');
const stubOverlay = document.getElementById('stub-overlay');
const stubCloseBtn = document.getElementById('stub-close-btn');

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

loadScriptBtn.addEventListener('click', () => {
  stubOverlay.classList.add('active');
});

stubCloseBtn.addEventListener('click', () => {
  stubOverlay.classList.remove('active');
});

if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('sw.js');
  });
}

startCamera(facingMode);
