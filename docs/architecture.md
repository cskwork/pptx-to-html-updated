# 구조 문서

PPTX 파일은 XML을 묶은 ZIP이다. 변환기는 표준 라이브러리만으로 이 XML을 읽어 HTML, CSS, SVG와 Chart.js 설정으로 바꾼다. 명령줄과 웹 페이지가 같은 Python 코드를 쓴다.

## 전체 흐름

```
명령줄 (convert_pptx_to_html_v2.py)      웹 (docs/converter.js → convert-worker.js → browser_entry.py)
                    └───────────────┬───────────────┘
                     check_presentation(): 파일 종류 확인
                                    │
                     EnhancedPPTXToHTMLV2.convert()
                                    │
   슬라이드마다 process_slide()
     1. 마스터와 레이아웃을 읽어 Theme, PlaceholderContext를 만든다
     2. 배경을 슬라이드 → 레이아웃 → 마스터 순으로 찾는다
     3. 마스터, 레이아웃, 슬라이드의 도형을 순서대로 처리한다
     4. 나타내기 효과의 시작 시각을 계산한다
                                    │
   bundle.build_page(), build_stylesheet(): 결과 파일 조립
                                    │
   선택: bundle.write_single_file(): 파일 하나로 합치기
```

## 모듈

규칙만 담은 모듈은 파일이나 화면을 다루지 않으므로 작은 XML 조각만으로 검사할 수 있다.

| 모듈 | 책임 | 입출력 |
|---|---|---|
| `package_paths.py` | ZIP 안의 관계 파일 경로와 대상 경로 해석 | 없음 |
| `links.py` | 허용할 주소, 슬라이드 이동, 파일 이름의 URL 변환 | 없음 |
| `text_styles.py` | 겹쳐진 문단 서식 합치기, 자동 맞춤, 글머리표 | 없음 |
| `placeholders.py` | 도형이 따르는 레이아웃과 마스터 도형 찾기 | 없음 |
| `theme.py` | 테마 색, 글꼴, 배경 채우기, 색 대응표, 기본 표 스타일 | 없음 |
| `shape_geometry.py` | 프리셋과 자유형 도형을 SVG 경로로 변환 | 없음 |
| `animation_handler.py` | 나타내기 효과와 그림자를 CSS로 변환 | 없음 |
| `smartart_parser.py` | 저장된 그림이 없는 SmartArt의 글 추출 | 없음 |
| `chart_extractor.py` | 차트 XML을 Chart.js 설정으로 변환 | ZIP 읽기 |
| `font_manager.py` | PowerPoint가 포함한 글꼴(.fntdata)의 이름을 알리고, `ppt/fontTable.xml`에 적힌 글꼴은 WOFF로 변환 | ZIP 읽기, 파일 쓰기 |
| `number_format.py` | 엑셀 표시 형식(통화, 단위, 소수, %)을 구역 목록으로 바꾸고 표에 숫자를 쓴다. 그림에서는 `chart_labels.js`의 `showNumber()`가 같은 목록을 쓴다 | 없음 |
| `messages.py` | 사용자에게 보이는 문구의 한국어판 | 없음 |
| `bundle.py`, `viewer/` | HTML 조립, 파일 하나로 합치기, 뷰어 | 파일 쓰기 |
| `browser_entry.py` | 웹 변환기의 진입점. 요약을 JSON으로 돌려준다 | 파일 쓰기 |
| `logger.py` | 로그, 통계, 보고서 | 파일 쓰기 |
| `convert_pptx_to_html_v2.py` | 명령줄, 슬라이드 순회, 요소별 HTML 생성 | 전체 조율 |

## 서식 상속

PowerPoint 텍스트는 대부분 서식을 직접 갖지 않는다. 아래 순서로 겹쳐서 값이 정해지며 뒤의 층이 앞의 층을 덮는다.

1. 프레젠테이션 기본 텍스트 스타일
2. 마스터의 제목, 본문, 기타 스타일(`p:txStyles`)
3. 마스터 플레이스홀더, 레이아웃 플레이스홀더
4. 도형 스타일(`p:style`)의 `a:fontRef`: 글꼴과 글자색. `idx="none"`이면 색만 정하고, 제목은 `minor`여도 제목 글꼴을 유지한다
5. 도형 자신의 `a:lstStyle`
6. 문단 속성(`a:pPr`), 글자 속성(`a:rPr`)

글꼴, 색, 크기, 굵기가 모두 이 순서를 따른다(`placeholders.py`의 `list_styles`). 어느 층도 글꼴을 정하지 않으면 테마 글꼴을 쓴다. 표 스타일은 프레젠테이션 기본 텍스트 스타일보다 강하고 셀 자신의 서식보다 약하다. 링크는 테마의 링크 색을 쓰되, 글자 자신이나 도형 스타일이 정한 색이 있으면 그 색을 쓴다.

위치와 채우기, 선도 같은 방식으로 상속한다. 도형 스타일(`p:style`)이 있는 도형은 더 먼 상위의 채우기, 선, 효과를 물려받지 않는다.

테마 색 이름은 마스터의 `p:clrMap`과 슬라이드의 재정의를 거쳐 실제 색이 된다. `tint`와 `shade`는 선형 빛 세기에서 섞는다.

## 좌표

`1px = 914400 / 96 EMU`로 고정한다. 위치와 크기는 반드시 `emu_to_layout_px()`로 바꾼다. `dpi` 인자는 이전 호출과의 호환을 위해 받기만 하고 쓰지 않는다. 그림은 원본 파일을 그대로 복사한다.

사각형, 글상자, 그림의 테두리는 `_rectangle_edge()`가 `.ppt-edge` 요소로 따로 그린다. 선의 가운데가 도형 가장자리에 온다. 도형 자신에 CSS `border`를 주면 선 굵기만큼 글상자가 좁아져 줄바꿈이 달라지므로 쓰지 않는다.

## 뷰어

`viewer/viewer.css`와 `viewer/viewer.js`가 화면과 동작을 모두 맡는다. 차트는 `viewer/chart_labels.js`의 `drawChart()`가 그리고, `bundle.py`가 이 파일을 `viewer.js` 앞에 붙여 한 파일로 내보낸다. 덱마다 다른 값은 CSS 변수로만 전달한다.

- 차트 설정은 `<canvas data-chart-config>`에 들어 있고, 슬라이드를 처음 열 때 그린다. 그리지 못하면 canvas 안의 표를 보여 준다.
- 차트의 글자는 이 차례로 지킨다. 숫자는 온전하게 쓰거나 뺀다. 그림 영역은 캔버스 너비와 높이의 35% 이상이다(원형과 방사형은 반지름이 짧은 변의 25% 이상). 이름은 Chart.js가 놓고, 길면 …으로 줄인다. 데이터 레이블은 배치가 끝난 그림 위에 놓고, 겹치지 않는 자리가 없으면 뺀다.
- 그림 영역이 모자라면 글자를 12px로 줄여 한 번 더 그린다. 그래도 모자라면 표를 보여 준다.
- 빠진 내용은 툴팁과 차트마다 있는 View data 단추나 도구 막대의 차트 단추가 여는 표에서 읽는다. 화면이 작아 글자가 읽기 어려우면 표 위에 차트를 크게 다시 그린다. 표는 `chart_extractor.py`의 `chart_table()`이 만든다. 축 제목에는 단위가 있으므로 `axis_titles()`가 전체 글자를 표 제목 아래에 적는다.
- 차트 그룹마다 자기 축이 있다(`c:axId`). 항목 축을 지우지 않은 쌍이 주 축이다(`_main_group()`). 둘 다 지웠거나 둘 다 보이면 `c:plotArea`에 먼저 적힌 쌍을 쓴다. 그룹이 적힌 순서는 축을 정하지 않고, 시리즈와 범례의 순서로만 남는다.
- 덱에 보이는 두 번째 값 축은 오른쪽(`y1`)에, 가로 막대에서는 위(`x1`)에 놓는다. 덱이 지운 두 번째 값 축의 시리즈는 주 축의 눈금을 함께 쓰고, 그 눈금은 함께 쓰는 모든 시리즈로 정한다(`_own_axes()`).
- 이 두 규칙으로 정해지지 않는 조합은 짐작해서 그리지 않는다(`_has_unclear_axes()`). 설정에 `tableOnly`를 넣어 표를 보여 주고, 변환 보고서에 알린다.
- 산점도는 덱에 보이는 두 번째 X축도 `x1`에 그린다. 두 번째 항목 축은 그리지 않고 제목과 이름을 표 제목 아래에 적으며, 변환 보고서에 알린다.
- 애니메이션은 `.slide.active`가 될 때마다 다시 재생한다. 동작 줄이기 설정을 따른다.
- 현재 슬라이드는 주소의 `?slide=n`에 남는다. `window.showSlide(index)`로도 이동할 수 있다.

## 웹 변환기

```
index.html ─ converter.js ──postMessage──▶ convert-worker.js ─▶ Pyodide ─▶ browser_entry.py
                  │                                                   (converter.zip = scripts/ 사본)
                  └─▶ preview.html (격리된 iframe): 변환 결과 미리 보기
```

- 덱은 브라우저 탭의 메모리에서만 처리한다. 네트워크로 받는 것은 Pyodide(jsDelivr)와 `converter.zip`이고, `ppt/fontTable.xml`이 있는 덱이면 `fonttools`를 더 받는다.
- 변환은 Web Worker에서 실행하므로 화면이 멈추지 않는다. 취소하면 작업자를 종료한다.
- 미리 보기는 `sandbox` iframe에서 열리고, `preview.html`의 콘텐츠 보안 정책이 외부 요청을 막는다.
- `scripts/`를 고치면 `python tools/build_site.py`로 `docs/converter.zip`과 견본 결과를 다시 만든다. `tests/test_site.py`가 두 버전이 같은지 검사한다.

## 오류 처리

- 파일을 열 수 없으면 `InputError`에 이유를 담아 바로 끝낸다.
- 요소 하나가 실패하면 그 요소만 건너뛰고 기록한다. 변환은 계속한다.
- 건너뛴 도형, 차트, 그림은 경고로 남아 `<덱>_report.md`와 웹 변환기의 확인 목록에 나온다.

## 보안

- 텍스트와 속성은 `html.escape`로 처리한다.
- 링크는 허용한 스킴(`http`, `https`, `mailto`, `tel`, `ftp`, `sms`)만 남긴다.
- ZIP 안의 대상 경로는 패키지 밖으로 나갈 수 없다.

## 테스트

```bash
pip install -r requirements-dev.txt
python -m pytest tests
```

규칙 모듈은 XML 조각으로, 전체 변환은 `docs/demo/sample-deck.pptx`로 검사한다. 견본 덱은 `tools/build_demo_deck.py`가 만들고 숫자는 모두 지어낸 것이다.
