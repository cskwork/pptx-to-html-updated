/* 변환 작업자: 브라우저 안에서 Python 변환기를 실행한다. 덱은 이 탭을 떠나지 않는다. */
const PYODIDE = 'https://cdn.jsdelivr.net/pyodide/v314.0.8/full/';
const DECK_DIR = '/decks';
const WORK_DIR = '/work';

let runtime = null;

async function loadRuntime() {
  const [{ loadPyodide }, converter] = await Promise.all([
    import(`${PYODIDE}pyodide.mjs`),
    fetch(new URL('converter.zip', self.location.href)).then(response => {
      if (!response.ok) throw new Error(`converter.zip: ${response.status}`);
      return response.arrayBuffer();
    })
  ]);
  const python = await loadPyodide({ indexURL: PYODIDE, stdout: () => {} });
  python.unpackArchive(converter, 'zip', { extractDir: '/converter' });
  python.FS.mkdirTree(DECK_DIR);
  python.FS.mkdirTree(WORK_DIR);
  python.runPython("import sys; sys.path.insert(0, '/converter')");
  return python;
}

/* 글꼴 변환 도구는 변환할 수 있는 글꼴 목록이 덱에 있을 때만 받는다 */
async function loadFontTools(python, deckPath) {
  const check = python.runPython(`
import zipfile
def has_font_table(path):
    try:
        with zipfile.ZipFile(path) as package:
            return 'ppt/fontTable.xml' in package.namelist()
    except zipfile.BadZipFile:
        return False
has_font_table`);
  if (check(deckPath)) await python.loadPackage('fonttools');
  check.destroy();
}

self.onmessage = async ({ data }) => {
  let python;
  try {
    runtime = runtime || loadRuntime();
    python = await runtime;
  } catch (error) {
    runtime = null;
    console.error(error);
    self.postMessage({ type: 'error', reason: 'runtime' });
    return;
  }

  const deckPath = `${DECK_DIR}/${data.name.replace(/[/\\]/g, '_')}`;
  try {
    python.FS.writeFile(deckPath, new Uint8Array(data.deck));
    await loadFontTools(python, deckPath);
    const entry = python.pyimport('browser_entry');
    const onProgress = (slide, total) => self.postMessage({ type: 'progress', slide, total });
    const summary = JSON.parse(entry.convert_for_browser(deckPath, WORK_DIR, data.skipHidden, onProgress));
    if (summary.error) {
      self.postMessage({ type: 'error', reason: 'deck', message: summary.error });
      return;
    }
    const page = python.FS.readFile(`${WORK_DIR}/single.html`);
    const bundle = python.FS.readFile(`${WORK_DIR}/bundle.zip`);
    self.postMessage({ type: 'done', summary, page, bundle }, [page.buffer, bundle.buffer]);
  } catch (error) {
    console.error(error);
    self.postMessage({ type: 'error', reason: 'crash' });
  } finally {
    if (python.FS.analyzePath(deckPath).exists) python.FS.unlink(deckPath);
  }
};

// 페이지가 '작업자를 못 받음'과 '변환하다 멈춤'을 구분하는 신호
self.postMessage({ type: 'ready' });
