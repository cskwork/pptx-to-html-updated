/* 페이지의 문구. 영어는 index.html에 있고, 여기에는 한국어와 실행 중에 만드는 두 언어의 문구가 있다 */
const LINK = (href, text) => `<a href="${href}" target="_blank" rel="noopener">${text}</a>`;
const see = number => `${number}번 슬라이드 보기<span class="sr-only"> (예시 자료)</span>`;

export const KOREAN = {
  'page-title': 'PPTX to HTML: 파워포인트를 웹 페이지로 바꾸기',
  skip: '본문으로 건너뛰기',
  'nav-features': '바뀌는 것과 한계', 'nav-command': '개발자용', 'nav-docs': '문서',
  'hero-title': '파워포인트를 <span class="together">웹 페이지로</span> 바꿔 드립니다',
  'hero-text': 'PPT 파일을 고르면 어느 브라우저에서나 열리는 슬라이드가 됩니다. 글자와 차트가 그대로 살아 있습니다. 파일은 이 브라우저 안에서만 처리하고 어디에도 올리지 않습니다.',
  'back-to-result': '방금 바꾼 결과로 돌아가기',
  choose: 'PPT 파일 고르기', 'or-drop': '이 페이지에 끌어다 놓아도 됩니다',
  'skip-hidden': '숨긴 슬라이드 빼기', 'use-sample': '예시로 해 보기',
  'download-size': '처음 바꿀 때 변환 프로그램을 약 7MB 내려받습니다.',
  converting: '바꾸고 있습니다', cancel: '취소',
  'save-page': 'HTML 파일 하나 받기', 'save-page-use': '메일이나 메신저로 보낼 때',
  'save-bundle': '폴더(.zip) 받기', 'save-bundle-use': '홈페이지에 올릴 때',
  share: '인터넷 링크로 공유하는 방법',
  'share-1': '<b>폴더(.zip)</b>를 받아 압축을 풉니다.',
  'share-2': `${LINK('https://app.netlify.com/signup', 'Netlify에 무료로 가입')}하거나 로그인합니다. 그냥 올리면 링크를 열 때 비밀번호를 묻고, 페이지도 곧 사라집니다.`,
  'share-3': `같은 브라우저에서 ${LINK('https://app.netlify.com/drop', 'Netlify Drop')}을 열고, <b>index.html</b>이 바로 들어 있는 폴더를 끌어다 놓습니다.`,
  'share-4': '프로젝트 화면에 <b>Make public</b>(공개) 단추가 보이면 누릅니다. 누르기 전에는 나만 볼 수 있습니다.',
  'share-5': '<b>netlify.app</b>으로 끝나는 주소를 복사합니다. 시크릿 창에서도 열리는지 확인한 뒤 보냅니다.',
  'share-note': 'Netlify는 별도의 서비스이고 화면이 영어로 나옵니다. 공개하면 주소를 아는 사람은 누구나 볼 수 있으니, 사내 자료는 회사 홈페이지 담당자에게 폴더를 전달하세요.',
  keep: '이 페이지를 새로 고치거나 닫으면 결과가 사라지니, 먼저 내려받으세요.',
  another: '다른 파일 바꾸기',
  'not-converted': '바꾸지 못했습니다', retry: '다시 시도', 'choose-another': '다른 파일 고르기',
  'sample-label': '이 도구로 바꾼 예시 자료', 'my-deck': '바꾼 결과', sample: '예시', 'sample-source': '예시 PPT 받기',
  'features-title': '무엇이 그대로이고, 무엇이 달라지나요',
  'features-text': '변환이 끝나면 다시 확인해야 할 슬라이드를 목록으로 알려 드립니다.',
  'col-deck': 'PPT의 요소', 'col-page': '웹 페이지에서', 'col-limits': '한계', 'col-example': '예시',
  text: '글자',
  'text-page': '글꼴, 크기, 색, 글머리표, 번호, 간격을 옮깁니다. 슬라이드 마스터에서만 정한 것도 포함합니다.',
  'text-limits': '파일에 포함된 글꼴은 옮기지 않습니다. 원래 글꼴이 없는 컴퓨터에서는 비슷한 글꼴로 보여 줄이 다르게 바뀔 수 있습니다.',
  charts: '차트',
  'charts-page': '막대, 꺾은선, 영역, 원형, 도넛, 분산형, 방사형, 거품형 차트를 그립니다. 통화 기호, 단위, 소수 자릿수는 PPT와 같습니다. 막대나 점을 가리키면 값이 나오고, <strong>데이터 보기</strong>를 누르면 모든 숫자가 표로 나옵니다.',
  'charts-limits': `<dl class="limits">
    <dt>그리지 못하는 차트</dt><dd>주식형과 표면형은 숫자를 표로 보여 줍니다. 지도, 폭포, 트리맵 같은 최신 차트는 빠집니다.</dd>
    <dt>모양이 달라지는 것</dt><dd>3차원 차트는 평평하게 그립니다. 로그 눈금은 일반 눈금으로 바뀝니다. 자리가 좁으면 긴 이름은 “…”으로 줄고 이름표 일부가 빠집니다.</dd>
    <dt>숫자</dt><dd>분수, 날짜, 지수 형식은 일반 숫자로 나옵니다. 이런 차트는 확인할 것 목록에서 알려 드립니다.</dd>
  </dl>
  <details class="rare"><summary>드문 경우</summary><ul>
    <li>차트 하나에는 한 가지 글자 크기를 씁니다.</li>
    <li>보조 축의 막대는 다른 막대 위에 겹치지 않고 옆에 놓입니다. PPT에서 보조 축을 숨겼으면 기본 축의 눈금을 함께 씁니다.</li>
    <li>두 번째 항목 축은 그리지 않습니다. 항목 이름은 <strong>데이터 보기</strong>에 있습니다.</li>
    <li>항목이 여러 단계이면 차트에는 가장 안쪽 단계만, 표에는 모든 단계가 나옵니다.</li>
    <li>축 조합을 정확히 읽을 수 없거나 글자에 비해 너무 작은 차트는 표가 됩니다.</li>
    <li>천이나 백만 단위로 줄여 보이던 축은 전체 숫자로 나옵니다.</li>
  </ul></details>`,
  tables: '표',
  'tables-page': '합친 칸, 머리글과 합계 줄, 줄무늬, 테두리, 칸 색을 옮깁니다.',
  'tables-limits': '파워포인트가 파일 안에 저장하지 않는 표 스타일이 있습니다. 이런 표는 색이 빠집니다.',
  shapes: '도형',
  'shapes-page': '화살표, 순서도, 말풍선, 연결선, 자유형 도형을 확대해도 선명한 SVG로 그립니다.',
  'shapes-limits': '드문 도형은 사각형으로 그립니다. 무늬 채우기, 그룹 전체의 채우기, 수식으로 정한 윤곽은 옮기지 못합니다. 이런 도형은 목록에서 알려 드립니다.',
  animations: '애니메이션',
  'animations-page': '나타내기 효과가 슬라이드를 열 때 원래 순서대로 재생됩니다.',
  'animations-limits': '클릭을 기다리지 않고 이어서 재생됩니다. 끝내기, 강조, 이동 경로 효과는 빠집니다.',
  links: '링크',
  'links-page': '웹 주소로 가는 링크와 다른 슬라이드로 가는 링크가 작동합니다.',
  'links-limits': '프로그램을 실행하거나 컴퓨터의 파일을 여는 링크는 뺍니다.',
  media: '그림과 영상',
  'media-page': '그림은 원본 해상도와 자르기를 유지합니다. 영상과 소리에는 재생 단추가 붙습니다.',
  'media-limits': 'WMF, EMF, TIFF 그림은 브라우저에서 보이지 않습니다. 바꿔 넣을 수 있게 목록에서 알려 드립니다.',
  smartart: 'SmartArt',
  'smartart-page': '파워포인트가 마지막으로 그린 모양을 도형과 글자로 옮깁니다.',
  'smartart-limits': '파일에 그 모양이 저장되어 있지 않으면 글자만 목록으로 나옵니다.',
  'see-3': see(3), 'see-4': see(4), 'see-5': see(5), 'see-6': see(6),
  'left-out': '발표자 노트, 메모, 화면 전환, 매크로는 옮기지 않습니다. 옛 .ppt 파일과 암호가 걸린 파일은 먼저 파워포인트에서 .pptx로 다시 저장해야 합니다.',
  'command-title': '개발자용: 명령줄로 바꾸기',
  'command-text': '이 페이지에서 파일을 바꿀 때는 필요하지 않습니다. 같은 변환기를 스크립트에서 쓰거나 여러 파일을 한꺼번에 바꿀 때 씁니다. Python 3.7 이상이 필요하고 파워포인트는 없어도 됩니다.',
  'option-single': '모든 내용을 담은 HTML 파일 하나도 함께 만듭니다. 메일로 보내기 좋습니다.',
  'option-hidden': '파워포인트에서 숨긴 슬라이드를 뺍니다.',
  install: '설치', 'convert-one': '파일 하나 바꾸기', 'convert-folder': '폴더 전체 바꾸기', copy: '복사',
  'command-result': '<code>output/presentation.html</code>을 브라우저에서 여세요. 같은 폴더에 변환 보고서도 있습니다.',
  'docs-title': '문서',
  'docs-readme': '설치, 옵션, 결과 파일, 문제 해결 (영어)',
  'docs-architecture': '슬라이드가 HTML로 바뀌는 과정 (한국어)',
  'docs-skill': 'Claude Code 같은 에이전트가 PPT를 대신 바꾸게 하는 설명서 (영어)',
  'docs-changelog': '버전마다 바뀐 내용 (영어)',
  report: '잘못 바뀐 PPT 알려 주기'
};

const plural = (count, word) => `${count} ${word}${count === 1 ? '' : 's'}`;
const listed = items => items.join(', ').replace(/, (?=[^,]*$)/, ' and ');

export const MESSAGES = {
  en: {
    preparing: 'Getting the converter ready',
    progress: (slide, total) => `Slide ${slide} of ${total}`,
    done: slides => `${plural(slides, 'slide')} converted`,
    counts: ({ charts, tables, media }) => {
      const found = [[charts, 'chart'], [tables, 'table'], [media, 'media file']].filter(([count]) => count);
      return found.length ? `Including ${listed(found.map(([count, word]) => plural(count, word)))}.` : '';
    },
    notes: count => `${plural(count, 'thing')} to check`,
    slide: number => `Slide ${number}`,
    sampleTitle: 'Sample deck converted to HTML', deckTitle: 'Your converted deck', views: 'Preview',
    copied: 'Copied', selected: 'Selected', menu: 'Menu', other: '한국어',
    runtime: 'The converter code could not be downloaded. Check your internet connection, then try again.',
    sample: 'The sample deck could not be downloaded. Check your internet connection, then try again.',
    file: 'Your browser could not read this file. It may have been changed, moved or renamed since you chose it. Choose it again.',
    crash: 'This deck is more than the browser can handle. The command line version below can convert it.',
    size: 'This deck is over 150 MB, which is too large to convert in a browser tab. The command line version below can convert it.',
    type: 'This is not a .pptx file. If it is an older .ppt, open it in PowerPoint and save it as .pptx.'
  },
  ko: {
    preparing: '변환 프로그램을 준비하고 있습니다',
    progress: (slide, total) => `${total}장 가운데 ${slide}번째 슬라이드`,
    done: slides => `슬라이드 ${slides}장을 바꿨습니다`,
    counts: ({ charts, tables, media }) => {
      const found = [[charts, '차트'], [tables, '표'], [media, '그림과 영상']].filter(([count]) => count);
      return found.length ? `${found.map(([count, word]) => `${word} ${count}개`).join(', ')} 포함` : '';
    },
    notes: count => `확인할 것 ${count}건`,
    slide: number => `${number}번 슬라이드`,
    sampleTitle: 'HTML로 바꾼 예시 자료', deckTitle: '바꾼 결과', views: '미리보기',
    copied: '복사했습니다', selected: '선택했습니다', menu: '메뉴', other: 'English',
    runtime: '변환 프로그램을 내려받지 못했습니다. 인터넷 연결을 확인한 뒤 다시 시도해 주세요.',
    sample: '예시 자료를 내려받지 못했습니다. 인터넷 연결을 확인한 뒤 다시 시도해 주세요.',
    file: '이 파일을 읽지 못했습니다. 고른 뒤에 내용이나 이름, 위치가 바뀌었을 수 있습니다. 파일을 다시 골라 주세요.',
    crash: '브라우저에서 처리하기에는 너무 큰 자료입니다. 그림이나 영상을 줄이거나, 아래의 개발자용 명령줄로 바꿔 주세요.',
    size: '150MB가 넘어 브라우저에서 바꿀 수 없습니다. 그림이나 영상을 줄이거나, 아래의 개발자용 명령줄로 바꿔 주세요.',
    type: '.pptx 파일이 아닙니다. 옛 .ppt 파일이라면 파워포인트에서 열어 .pptx로 다시 저장한 뒤 골라 주세요.'
  }
};

/* ---------- 문구 바꾸기 ---------- */
const root = document.documentElement;
const parts = Array.from(document.querySelectorAll('[data-t]'));
const english = new Map(parts.map(element => [element, element.innerHTML]));
const englishTitle = document.title;

export const language = () => root.lang;
export const say = (name, ...values) => {
  const message = MESSAGES[language()][name];
  return typeof message === 'function' ? message(...values) : message;
};

export function setLanguage(chosen) {
  root.lang = chosen;
  const korean = chosen === 'ko';
  parts.forEach(element => {
    const html = korean ? KOREAN[element.dataset.t] : english.get(element);
    if (element.innerHTML !== html) element.innerHTML = html;
  });
  document.title = korean ? KOREAN['page-title'] : englishTitle;
  root.classList.remove('translating');
}
