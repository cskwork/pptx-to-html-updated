#!/bin/bash
################################################################################
# PPTX to HTML Converter - Shell Script (macOS/Linux)
# 사용법: ./convert.sh <input.pptx> [output_dir] [dpi] [--single-file] [--skip-hidden]
################################################################################

RED='\033[0;31m'
GREEN='\033[0;32m'
YELLOW='\033[1;33m'
BLUE='\033[0;34m'
NC='\033[0m'

SCRIPT_DIR="$( cd "$( dirname "${BASH_SOURCE[0]}" )" && pwd )"
CONVERTER="$SCRIPT_DIR/scripts/convert_pptx_to_html_v2.py"

show_help() {
    echo "사용법:"
    echo "  ./convert.sh <input.pptx> [output_dir] [dpi] [옵션]"
    echo ""
    echo "  input.pptx      변환할 PowerPoint 파일 (필수)"
    echo "  output_dir      출력 디렉토리 (기본값: output)"
    echo "  dpi             이전 버전 호환용. 그림은 항상 원본 해상도로 저장합니다."
    echo "  --single-file   그림과 글꼴까지 담은 HTML 파일 하나를 함께 만듭니다."
    echo "  --skip-hidden   PowerPoint에서 숨긴 슬라이드를 뺍니다."
    echo ""
    echo "예시:"
    echo "  ./convert.sh presentation.pptx"
    echo "  ./convert.sh \"발표 자료 (최종).pptx\" my_output --single-file"
}

if [ "$1" == "-h" ] || [ "$1" == "--help" ]; then
    show_help
    exit 0
fi

if [ -z "$1" ]; then
    echo -e "${RED}❌ 오류: 입력 파일을 지정해주세요${NC}"
    echo ""
    show_help
    exit 1
fi

INPUT_FILE="$1"
shift
OUTPUT_DIR="output"
if [ -n "$1" ] && [[ "$1" != --* ]]; then
    OUTPUT_DIR="$1"
    shift
fi

if command -v python3 &> /dev/null; then
    PYTHON_CMD="python3"
elif command -v python &> /dev/null; then
    PYTHON_CMD="python"
else
    echo -e "${RED}❌ 오류: Python이 설치되어 있지 않습니다${NC}"
    exit 1
fi

echo -e "${BLUE}📄 입력 파일:${NC} $INPUT_FILE"
echo -e "${BLUE}📁 출력 디렉토리:${NC} $OUTPUT_DIR"
echo ""

"$PYTHON_CMD" "$CONVERTER" "$INPUT_FILE" "$OUTPUT_DIR" "$@"
EXIT_CODE=$?

if [ $EXIT_CODE -ne 0 ]; then
    echo -e "${RED}❌ 변환 실패 (종료 코드: $EXIT_CODE)${NC}"
    if [ -f "$OUTPUT_DIR/conversion.log" ]; then
        echo -e "${YELLOW}📋 로그:${NC} $OUTPUT_DIR/conversion.log"
    fi
    exit $EXIT_CODE
fi

DECK_NAME="$(basename "$INPUT_FILE")"
HTML_FILE="$OUTPUT_DIR/${DECK_NAME%.*}.html"
echo -e "${GREEN}✅ 변환 완료!${NC} $HTML_FILE"

# 사람이 터미널에서 실행했을 때만 묻는다. 다른 스크립트 안에서는 바로 끝난다.
if [ -t 0 ] && [ -t 1 ]; then
    read -p "지금 브라우저에서 열까요? (y/n) " -n 1 -r
    echo ""
    if [[ $REPLY =~ ^[Yy]$ ]]; then
        if command -v open &> /dev/null; then
            open "$HTML_FILE"
        elif command -v xdg-open &> /dev/null; then
            xdg-open "$HTML_FILE"
        else
            echo -e "${YELLOW}⚠️  브라우저를 자동으로 열 수 없습니다. 파일을 직접 열어주세요.${NC}"
        fi
    fi
fi
