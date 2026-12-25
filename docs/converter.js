/* 웹 변환기 화면: 상태(idle, busy, done, error)를 바꾸고 작업자와 메시지를 주고받는다 */
import { language, say } from './strings.js';

const MAX_DECK_BYTES = 150 * 1024 * 1024;
const SAMPLE_URL = 'demo/sample-deck.pptx';
const NEXT_SLIDE = { ArrowRight: 1, ArrowLeft: -1 };

const byId = id => document.getElementById(id);
const states = document.querySelectorAll('[data-state]');
const sampleView = byId('sample-view');
const meter = byId('meter');

let worker = null;
let workerReady = false;
let job = null;
let deckView = null;
let downloads = [];
let result = null;    // 마지막으로 끝난 변환: { name, summary, html }
let showsDeck = false;
let reason = null;    // 오류 화면의 이유. 언어를 바꾸면 다시 쓴다

/* ---------- 화면 상태 ---------- */
function show(state) {
  states.forEach(element => { element.hidden = element.dataset.state !== state; });
  byId('back-to-result').hidden = !result;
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

/* 이유는 strings.js에 있는 이름이거나, 변환기가 두 언어로 준 문구다 */
function fail(why, canRetry) {
  reason = why;
  writeReason();
  byId('retry').hidden = !canRetry;
  show('error');
}

function writeReason() {
  byId('reason').textContent = typeof reason === 'string' ? say(reason) : reason[language()];
}

/* 변환 도구가 화면에 다 보이지 않으면 그쪽으로 옮긴다. 완료 문구가 위쪽 메뉴에 가리지 않는다 */
function reveal() {
  const bench = byId('convert');
  const { top, bottom } = bench.getBoundingClientRect();
  const offset = parseFloat(getComputedStyle(bench).scrollMarginTop);
  if (top < offset || bottom > window.innerHeight) bench.scrollIntoView({ block: 'start' });
}

/* 바꾼 결과와 예시를 오간다. 숨기기만 하므로 보던 슬라이드가 그대로 남는다 */
function showView(deck) {
  showsDeck = deck;
  sampleView.hidden = deck;
  if (deckView) deckView.hidden = !deck;
  byId('views').hidden = !result;
  byId('sample-source').hidden = deck;
  byId('show-deck').setAttribute('aria-pressed', String(deck));
  byId('show-sample').setAttribute('aria-pressed', String(!deck));
  writeViewLabel();
}

function writeViewLabel() {
  byId('sample-label').hidden = showsDeck;
  byId('deck-label').hidden = !showsDeck;
  byId('deck-label').textContent = result ? result.name : '';
}

/* ---------- 변환 ---------- */
function setJob(name, load, own) {
  job = { name, load, own };
  writeName(name);
}

function writeName(name) {
  document.querySelectorAll('[data-deck-name]').forEach(element => {
    element.textContent = name;
    element.title = name;
  });
}

/* own: 사용자가 고른 파일이면 참. 읽지 못한 이유와 다시 시도할 수 있는지가 견본과 다르다. */
function start(name, load, own) {
  setJob(name, load, own);
  setProgress(say('preparing'), null);
  show('busy');
  reveal();
  run(job);
}

async function run(current) {
  let deck;
  try {
    deck = await current.load();
  } catch (error) {
    // 바뀐 파일은 다시 읽어도 실패하므로 새로 고르게 한다
    if (job === current) fail(current.own ? 'file' : 'sample', !current.own);
    return;
  }
  if (job !== current) return;
  if (!worker) {
    worker = new Worker('convert-worker.js', { type: 'module' });
    worker.addEventListener('message', receive);
    workerReady = false;
    worker.addEventListener('error', () => {
      // 준비됐다는 말이 없었다면 작업자 파일을 내려받지 못한 것이다
      const why = workerReady ? 'crash' : 'runtime';
      stopWorker();
      fail(why, true);
    });
  }
  worker.postMessage({ name: current.name, deck, skipHidden: byId('skip-hidden').checked }, [deck]);
}

function receive({ data }) {
  if (data.type === 'ready') {
    workerReady = true;
  } else if (data.type === 'progress') {
    setProgress(say('progress', data.slide, data.total), data.slide / data.total);
  } else if (data.type === 'done') {
    finish(data);
  } else {
    // 메모리가 부족했을 수 있으니 다음 변환은 새 작업자로 시작한다
    if (data.reason !== 'deck') stopWorker();
    fail(data.message || data.reason, data.reason !== 'deck');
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

  result = { name: job.name, summary, html: new TextDecoder().decode(page) };
  writeResult();
  openPreview();
  showResult();
}

function showResult() {
  writeName(result.name);
  showView(true);
  show('done');
  reveal();
}

function writeResult() {
  const { summary } = result;
  byId('done-title').textContent = say('done', summary.slides);
  byId('counts').textContent = say('counts', summary);
  byId('counts').hidden = !byId('counts').textContent;

  const found = summary.notes[language()];
  const notes = byId('notes');
  notes.hidden = found.length === 0;
  notes.open = found.length > 0 && found.length <= 3;
  notes.querySelector('summary').textContent = say('notes', found.length);
  notes.querySelector('ul').replaceChildren(...found.map(({ slide, text }) => {
    const item = document.createElement('li');
    if (slide) {
      const go = document.createElement('button');
      go.type = 'button';
      go.textContent = say('slide', slide);
      go.addEventListener('click', () => {
        showView(true);
        tellViewer({ pptxSlide: slide });
        if (deckView.getBoundingClientRect().top > window.innerHeight * 0.6) deckView.scrollIntoView({ block: 'center' });
      });
      item.append(go, ' ');
    }
    item.append(text);
    return item;
  }));
}

/* 변환된 덱은 이 페이지에 접근할 수 없는 격리된 틀에서 연다 */
function openPreview() {
  if (deckView) deckView.remove();
  deckView = document.createElement('iframe');
  deckView.title = say('deckTitle');
  deckView.sandbox = 'allow-scripts allow-popups allow-popups-to-escape-sandbox';
  deckView.allow = 'fullscreen';
  deckView.src = `preview.html?lang=${language()}`;
  const { html } = result;
  deckView.addEventListener('load', ({ target }) => target.contentWindow.postMessage(html, '*'), { once: true });
  sampleView.after(deckView);
}

const currentView = () => (showsDeck ? deckView : sampleView);
const tellViewer = message => currentView().contentWindow.postMessage(message, '*');

function offer(link, blob, name) {
  link.href = URL.createObjectURL(blob);
  link.download = name;
  return link.href;
}

/* ---------- 입력 ---------- */
function convertFile(file) {
  if (!file) return;
  const refusal = !/\.(pptx|pptm|ppsx|potx)$/i.test(file.name) ? 'type' : file.size > MAX_DECK_BYTES ? 'size' : null;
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
byId('back-to-result').addEventListener('click', showResult);
byId('show-sample').addEventListener('click', () => showView(false));
byId('show-deck').addEventListener('click', () => showView(true));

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
  showView(false);
  const { showSlide } = sampleView.contentWindow;
  if (showSlide) showSlide(Number(link.dataset.showSlide) - 1);
  else sampleView.src = link.href; // 견본을 아직 받는 중이면 그 슬라이드로 연다
  byId('convert').scrollIntoView({ block: 'start' });
  sampleView.focus({ preventScroll: true });
}));

/* ---------- 슬라이드 화면과 주고받는 말 ---------- */
// 변환한 뒤 어디를 누르지 않아도 화살표 키로 슬라이드를 넘긴다
document.addEventListener('keydown', event => {
  const step = NEXT_SLIDE[event.key];
  if (!step || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey || event.target.closest('input, pre')) return;
  const { top, bottom } = currentView().getBoundingClientRect();
  if (bottom < 100 || top > window.innerHeight - 100) return;
  event.preventDefault();
  tellViewer({ pptxStep: step });
});

// 휴대폰에서 크게 보기를 누르면 슬라이드 틀이 화면 전체를 쓴다
window.addEventListener('message', ({ source, data }) => {
  if (source !== currentView().contentWindow || typeof data?.pptxExpand !== 'boolean') return;
  currentView().classList.toggle('expanded', data.pptxExpand);
  document.documentElement.classList.toggle('view-expanded', data.pptxExpand);
});

function applyLanguage() {
  byId('views').setAttribute('aria-label', say('views'));
  sampleView.title = say('sampleTitle');
  if (reason) writeReason();
  if (!result) return;
  writeResult();
  openPreview();
  showView(showsDeck);
}
document.addEventListener('pagelanguage', () => {
  applyLanguage();
  // 처음에는 슬라이드 화면이 스스로 언어를 고른다. 바꿨을 때만 다시 연다
  sampleView.src = `demo/sample-deck.html?lang=${language()}`;
});
if (!(navigator.language || 'en').toLowerCase().startsWith(language())) sampleView.src = `demo/sample-deck.html?lang=${language()}`;
applyLanguage();
