/* 웹 변환기 화면: 상태(idle, busy, done, error)를 바꾸고 작업자와 메시지를 주고받는다 */
const MAX_DECK_BYTES = 150 * 1024 * 1024;
const SAMPLE_URL = 'demo/sample-deck.pptx';
const COMMAND_LINE = 'The command line version below can convert it.';
const REASONS = {
  runtime: 'The converter code could not be downloaded. Check your internet connection, then try again.',
  sample: 'The sample deck could not be downloaded. Check your internet connection, then try again.',
  file: 'Your browser could not read this file. It may have been changed, moved or renamed since you chose it. Choose it again.',
  crash: `This deck is more than the browser can handle. ${COMMAND_LINE}`,
  size: `This deck is over 150 MB, which is too large to convert in a browser tab. ${COMMAND_LINE}`,
  type: 'This is not a .pptx file. If it is an older .ppt, open it in PowerPoint and save it as .pptx.'
};

const byId = id => document.getElementById(id);
const states = document.querySelectorAll('[data-state]');
const sampleView = byId('sample-view');
const meter = byId('meter');

let worker = null;
let workerReady = false;
let job = null;
let deckView = null;
let downloads = [];

/* ---------- 화면 상태 ---------- */
function show(state) {
  states.forEach(element => { element.hidden = element.dataset.state !== state; });
  const heading = document.querySelector(`[data-state="${state}"] h2`);
  // 바뀐 내용을 화면 낭독기가 바로 읽게 한다
  if (heading) heading.focus({ preventScroll: true });
  else byId('deck').focus({ preventScroll: true });
}

function setProgress(text, share) {
  byId('stage').textContent = text;
  meter.classList.toggle('waiting', share === null);
  meter.firstElementChild.style.transform = share === null ? '' : `scaleX(${share})`;
  if (share === null) meter.removeAttribute('aria-valuenow');
  else meter.setAttribute('aria-valuenow', String(Math.round(share * 100)));
}

function fail(message, canRetry) {
  byId('reason').textContent = message;
  byId('retry').hidden = !canRetry;
  show('error');
}

function showView(deck) {
  sampleView.hidden = deck;
  if (!deck) closePreview();
  byId('sample-source').hidden = deck;
  byId('show-sample').hidden = !deck;
  byId('viewer-label').textContent = deck
    ? `Preview of ${job.name}`
    : 'Sample deck, converted by this tool';
}

/* ---------- 변환 ---------- */
const plural = (count, word) => `${count} ${word}${count === 1 ? '' : 's'}`;

function setJob(name, load, own) {
  job = { name, load, own };
  document.querySelectorAll('[data-deck-name]').forEach(element => {
    element.textContent = name;
    element.title = name;
  });
}

/* own: 사용자가 고른 파일이면 참. 읽지 못한 이유와 다시 시도할 수 있는지가 견본과 다르다. */
function start(name, load, own) {
  setJob(name, load, own);
  setProgress('Getting the converter ready', null);
  show('busy');
  run(job);
}

async function run(current) {
  let deck;
  try {
    deck = await current.load();
  } catch (error) {
    // 바뀐 파일은 다시 읽어도 실패하므로 새로 고르게 한다
    if (job === current) fail(current.own ? REASONS.file : REASONS.sample, !current.own);
    return;
  }
  if (job !== current) return;
  if (!worker) {
    worker = new Worker('convert-worker.js', { type: 'module' });
    worker.addEventListener('message', receive);
    workerReady = false;
    worker.addEventListener('error', () => {
      // 준비됐다는 말이 없었다면 작업자 파일을 내려받지 못한 것이다
      const reason = workerReady ? REASONS.crash : REASONS.runtime;
      stopWorker();
      fail(reason, true);
    });
  }
  worker.postMessage({ name: current.name, deck, skipHidden: byId('skip-hidden').checked }, [deck]);
}

function receive({ data }) {
  if (data.type === 'ready') {
    workerReady = true;
  } else if (data.type === 'progress') {
    setProgress(`Slide ${data.slide} of ${data.total}`, data.slide / data.total);
  } else if (data.type === 'done') {
    finish(data);
  } else {
    // 메모리가 부족했을 수 있으니 다음 변환은 새 작업자로 시작한다
    if (data.reason !== 'deck') stopWorker();
    fail(data.message || REASONS[data.reason], data.reason !== 'deck');
  }
}

function stopWorker() {
  if (worker) worker.terminate();
  worker = null;
}

function finish({ summary, page, bundle }) {
  const stem = job.name.replace(/\.[^.]+$/, '');
  downloads.forEach(URL.revokeObjectURL);
  downloads = [
    offer(byId('save-page'), new Blob([page], { type: 'text/html' }), `${stem}.html`),
    offer(byId('save-bundle'), new Blob([bundle], { type: 'application/zip' }), `${stem}.zip`)
  ];

  byId('done-title').textContent = `${plural(summary.slides, 'slide')} converted`;
  const counts = [['charts', 'chart'], ['tables', 'table'], ['media', 'media file']]
    .filter(([key]) => summary[key]).map(([key, word]) => plural(summary[key], word));
  byId('counts').textContent = counts.length ? `Including ${counts.join(', ').replace(/, (?=[^,]*$)/, ' and ')}.` : '';

  const notes = byId('notes');
  notes.hidden = summary.notes.length === 0;
  notes.open = summary.notes.length > 0 && summary.notes.length <= 3;
  notes.querySelector('summary').textContent = `${plural(summary.notes.length, 'thing')} to check`;
  notes.querySelector('ul').replaceChildren(...summary.notes.map(text => {
    const item = document.createElement('li');
    item.textContent = text;
    return item;
  }));

  openPreview(new TextDecoder().decode(page));
  showView(true);
  show('done');
}

/* 변환된 덱은 이 페이지에 접근할 수 없는 격리된 틀에서 연다 */
function openPreview(html) {
  closePreview();
  deckView = document.createElement('iframe');
  deckView.title = 'Your converted deck';
  deckView.sandbox = 'allow-scripts allow-popups allow-popups-to-escape-sandbox';
  deckView.allow = 'fullscreen';
  deckView.src = 'preview.html';
  deckView.addEventListener('load', () => deckView.contentWindow.postMessage(html, '*'), { once: true });
  sampleView.after(deckView);
}

function closePreview() {
  if (deckView) deckView.remove();
  deckView = null;
}

function offer(link, blob, name) {
  link.href = URL.createObjectURL(blob);
  link.download = name;
  return link.href;
}

/* ---------- 입력 ---------- */
function convertFile(file) {
  if (!file) return;
  const refusal = !/\.(pptx|pptm|ppsx|potx)$/i.test(file.name) ? REASONS.type
    : file.size > MAX_DECK_BYTES ? REASONS.size : null;
  if (refusal) {
    setJob(file.name, null, true);
    fail(refusal, false);
  } else {
    start(file.name, () => file.arrayBuffer(), true);
  }
}

function restart() {
  job = null;
  byId('deck').value = '';
  show('idle');
}

byId('deck').addEventListener('change', event => convertFile(event.target.files[0]));
byId('use-sample').addEventListener('click', () => start('sample-deck.pptx', async () => {
  const response = await fetch(SAMPLE_URL);
  if (!response.ok) throw new Error(`${SAMPLE_URL}: ${response.status}`);
  return response.arrayBuffer();
}, false));
byId('retry').addEventListener('click', () => start(job.name, job.load, job.own));
byId('cancel').addEventListener('click', () => {
  stopWorker();
  restart();
});
document.querySelectorAll('[data-restart]').forEach(button => button.addEventListener('click', restart));
byId('show-sample').addEventListener('click', () => showView(false));

/* 페이지 어디에 놓아도 변환한다. 막지 않으면 브라우저가 파일을 열어 페이지를 떠난다. */
const busy = () => !document.querySelector('[data-state="busy"]').hidden;
const hasFile = event => Array.from(event.dataTransfer.types).includes('Files');
window.addEventListener('dragover', event => {
  if (!hasFile(event)) return;
  event.preventDefault();
  document.body.classList.toggle('dragging', !busy());
});
window.addEventListener('dragleave', event => {
  if (!event.relatedTarget) document.body.classList.remove('dragging');
});
window.addEventListener('drop', event => {
  if (!hasFile(event)) return;
  event.preventDefault();
  document.body.classList.remove('dragging');
  if (busy()) return;
  restart();
  byId('convert').scrollIntoView({ block: 'nearest' });
  convertFile(event.dataTransfer.files[0]);
});

/* ---------- 견본 덱의 슬라이드로 이동 ---------- */
document.querySelectorAll('[data-show-slide]').forEach(link => link.addEventListener('click', event => {
  if (event.metaKey || event.ctrlKey || event.shiftKey) return;
  event.preventDefault();
  if (deckView) showView(false);
  const { showSlide } = sampleView.contentWindow;
  if (showSlide) showSlide(Number(link.dataset.showSlide) - 1);
  else sampleView.src = link.href; // 견본을 아직 받는 중이면 그 슬라이드로 연다
  byId('convert').scrollIntoView({ block: 'start' });
  sampleView.focus({ preventScroll: true });
}));
