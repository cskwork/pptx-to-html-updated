"""
사용자에게 보이는 변환 문구. 영어 문구가 열쇠이고, 여기에는 한국어만 적는다.
로거는 영어로 기록하고, 웹 화면은 translate()로 고른 언어를 쓴다. 값은 {이름} 자리에 넣는다.
"""

KOREAN = {
    # 차트
    'A chart was left out because its data could not be found. Open the deck in PowerPoint, save it again and convert it once more.':
        '차트 하나를 옮기지 못했습니다. 차트의 데이터를 찾을 수 없습니다. 파워포인트에서 파일을 열어 다시 저장한 뒤 바꿔 보세요.',
    'A chart was left out because it could not be read. Paste it into the slide as a picture to keep it.':
        '차트 하나를 읽지 못해 옮기지 못했습니다. 파워포인트에서 이 차트를 그림으로 바꿔 넣으면 그대로 보입니다.',
    'A chart was left out because it has no data that can be read. Paste it into the slide as a picture to keep it.':
        '차트 하나를 옮기지 못했습니다. 읽을 수 있는 데이터가 없습니다. 파워포인트에서 이 차트를 그림으로 바꿔 넣으면 그대로 보입니다.',
    'A {kind} chart cannot be drawn, so its numbers are shown as a table. To keep its look, paste the chart as a picture in PowerPoint.':
        '{kind} 차트는 그릴 수 없어 숫자를 표로 보여 줍니다. 모양을 살리려면 파워포인트에서 차트를 그림으로 바꿔 넣으세요.',
    'A newer PowerPoint chart (such as a map, waterfall or treemap) cannot be drawn. Paste it into the slide as a picture to keep it.':
        '지도, 폭포, 트리맵 같은 최신 차트는 옮길 수 없습니다. 파워포인트에서 이 차트를 그림으로 바꿔 넣으면 그대로 보입니다.',
    'A chart uses the number format {code}, which cannot be reproduced. Its numbers are shown without that format.':
        '차트의 표시 형식 {code}을(를) 그대로 옮길 수 없어 형식 없이 숫자만 보여 줍니다.',
    'A chart axis shows its numbers in larger units (such as thousands) in PowerPoint. Here the numbers are written out in full.':
        '파워포인트에서 천이나 백만 단위로 줄여 보이던 차트 축입니다. 여기에서는 줄이지 않은 전체 숫자를 보여 줍니다.',
    'A chart combines its axes in a way that cannot be drawn reliably, so it is shown as a table':
        '차트의 축 조합을 정확하게 그릴 수 없어 표로 보여 줍니다.',
    'A chart has a logarithmic axis. It is drawn with even steps, so small values may be hard to see':
        '로그 눈금을 쓰는 차트를 일반 눈금으로 그렸습니다. 작은 값은 잘 보이지 않을 수 있습니다.',
    'A chart label takes its text from other cells or fields, so part of it may be missing':
        '다른 셀에서 글자를 가져오는 차트 이름표가 있습니다. 글자 일부가 빠졌을 수 있습니다.',
    'A chart has a second category axis. It is not drawn; View data lists its title and names':
        '차트의 두 번째 항목 축은 그리지 않았습니다. 축 제목과 항목 이름은 차트의 데이터 표에 있습니다.',
    # 도형, 그림, 미디어
    'Shape "{kind}" is not supported yet and is drawn as a rectangle': '"{kind}" 도형은 아직 지원하지 않아 사각형으로 그렸습니다.',
    'Shape outline skipped: its points are defined by formulas': '윤곽이 수식으로 정해진 도형의 윤곽선을 그리지 못했습니다.',
    'Curve skipped: its size is defined by a formula': '크기가 수식으로 정해진 곡선을 그리지 못했습니다.',
    'Pattern fills are not supported, so a shape may have the wrong colour': '무늬 채우기는 지원하지 않습니다. 도형의 색이 다를 수 있습니다.',
    'Fills shared by a group are not supported, so a shape may have the wrong colour': '그룹 전체에 적용한 채우기는 지원하지 않습니다. 도형의 색이 다를 수 있습니다.',
    'A picture or media file is missing from the deck: {name}': '파워포인트 파일 안에 그림이나 미디어 파일이 없습니다: {name}',
    '{name} is a {kind} picture, which browsers cannot show. Replace it with PNG or SVG in PowerPoint.':
        '{name}은(는) 브라우저에서 볼 수 없는 {kind} 그림입니다. 파워포인트에서 PNG나 SVG로 바꿔 넣으세요.',
    '{name} may not play in browsers. MP4 or MP3 is safest.': '{name}은(는) 브라우저에서 재생되지 않을 수 있습니다. MP4나 MP3로 바꾸면 안전합니다.',
    'A video is linked, not stored in the deck: {name}': '동영상이 파일 안에 없고 링크로만 연결되어 있습니다: {name}',
    'A sound is linked, not stored in the deck: {name}': '소리가 파일 안에 없고 링크로만 연결되어 있습니다: {name}',
    'Embedded object skipped (type: {kind}). It has no picture to show in its place.': '삽입된 개체({kind})를 옮기지 못했습니다. 대신 보여 줄 그림도 없습니다.',
    'SmartArt has no saved drawing, so only its text was kept': 'SmartArt에 저장된 그림이 없어 글자만 옮겼습니다.',
    # 표, 링크, 글꼴
    'Table style is not stored in the deck, so its colours are missing': '표 스타일이 파일 안에 저장되어 있지 않아 표의 색이 빠졌습니다.',
    'Picture fills in table cells are not supported': '표 칸에 넣은 배경 그림은 옮기지 못했습니다.',
    'Link removed because it runs code or opens a local file: {name}': '프로그램을 실행하거나 내 컴퓨터의 파일을 여는 링크를 뺐습니다: {name}',
    'Fonts embedded in the deck are not carried over: {names}. A computer without them shows a similar font.':
        '파일에 포함된 글꼴은 옮기지 않습니다: {names}. 이 글꼴이 없는 컴퓨터에서는 비슷한 글꼴로 보입니다.',
    'An embedded font could not be used: {name}. A similar font is shown.': '파일에 포함된 글꼴을 쓸 수 없어 비슷한 글꼴로 보여 줍니다: {name}',
    # 슬라이드와 파일
    'Hidden in PowerPoint but included here. The "skip hidden slides" option leaves it out.':
        '파워포인트에서 숨긴 슬라이드인데 결과에 들어 있습니다. 빼려면 "숨긴 슬라이드 빼기"를 선택하고 다시 바꾸세요.',
    'Slide could not be converted': '이 슬라이드를 바꾸지 못했습니다.',
    'One part of the slide could not be converted and was left out': '슬라이드의 요소 하나를 바꾸지 못해 뺐습니다.',
    'Part of the deck could not be read: {name}': '파일의 일부를 읽지 못했습니다: {name}',
    'No slide could be converted': '바꿀 수 있는 슬라이드가 없습니다.',
    'The deck could not be converted.': '이 파일을 바꾸지 못했습니다.',
    'Conversion failed': '이 파일을 바꾸지 못했습니다.',
    'File not found: {name}': '파일을 찾을 수 없습니다: {name}',
    'This is an old .ppt file or a password-protected deck. Open it in PowerPoint, remove the password if there is one, and save it as .pptx.':
        '옛 형식(.ppt)이거나 암호가 걸린 파일입니다. 파워포인트에서 열어 암호를 풀고 .pptx로 다시 저장한 뒤 넣어 주세요.',
    'This file is not a PowerPoint .pptx deck, or it is damaged.': '파워포인트(.pptx) 파일이 아니거나 손상된 파일입니다.',
    'This file has no PowerPoint slides in it. Choose a .pptx deck.': '이 파일에는 파워포인트 슬라이드가 없습니다. .pptx 파일을 골라 주세요.',
    # 차트의 데이터 표
    'Series': '계열', 'Size': '크기', 'Share': '비율', 'Label': '이름표',
    'X axis': 'X축', 'Y axis': 'Y축', 'Horizontal axis': '가로축', 'Vertical axis': '세로축',
    'Bottom axis': '아래쪽 축', 'Top axis': '위쪽 축', 'Left axis': '왼쪽 축', 'Right axis': '오른쪽 축',
    'Second category axis': '두 번째 항목 축', 'Axis of {names}': '{names}의 축',
    'Column chart': '세로 막대 차트', 'Bar chart': '가로 막대 차트', 'Line chart': '꺾은선 차트', 'Area chart': '영역 차트',
    'Pie chart': '원형 차트', 'Doughnut chart': '도넛 차트', 'Scatter chart': '분산형 차트', 'Bubble chart': '거품형 차트',
    'Radar chart': '방사형 차트', 'Combined chart': '혼합 차트', 'Stock chart': '주식형 차트', 'Surface chart': '표면형 차트',
    'Pie-of-pie chart': '원형 대 원형 차트',
}
KINDS = {'stock': '주식형', 'surface': '표면형', 'pie-of-pie': '원형 대 원형', 'unknown': '알 수 없는 형식'}


def is_korean(language: str) -> bool:
    return (language or '').lower().startswith('ko')


def translate(message: str, language: str = 'en', **values) -> str:
    """영어 문구를 고른 언어로 바꾸고 값을 넣는다. 번역이 없으면 영어 그대로다."""
    if is_korean(language):
        message = KOREAN.get(message, message)
        if 'kind' in values:
            values['kind'] = KINDS.get(values['kind'], values['kind'])
    return message.format(**values) if values else message
