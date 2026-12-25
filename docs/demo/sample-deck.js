/*
 * 차트를 그리고 글자를 놓는다. bundle.py가 viewer.js 앞에 붙인다. 지키는 차례는 이렇다.
 *   1. 숫자는 온전하게 쓴다. 자리가 없으면 자르지 않고 뺀다.
 *   2. 그림 영역은 캔버스 너비와 높이의 35% 이상이다. 글자를 줄여 한 번 더 그려도 안 되면 null을 돌려주고, 뷰어가 표를 보여 준다.
 *   3. 항목 이름과 범례는 Chart.js가 놓는다. 긴 이름은 정해진 폭에서 …으로 줄인다.
 *   4. 데이터 레이블은 배치가 끝난 그림 위에 그린다. 다른 글자와 겹치지 않는 자리가 없으면 뺀다.
 * 빠진 내용은 툴팁과 View data 표에 있다.
 */
const drawChart = (() => {
    'use strict';

    const LINE_HEIGHT = 1.2;
    const FULL_CIRCLE = Math.PI * 2;
    const MIN_PLOT = 0.35;
    const MIN_RADIUS = 0.25;
    const RETRY_SIZE = 12;
    const HEADROOM = 1.5;      // 레이블이 있는 차트가 그림 밖에 비워 두는 폭. 글자 크기의 배수
    const NAME_HEIGHT = 0.3;   // 가로축 이름이 쓸 수 있는 높이
    const SIDE_WIDTH = 0.25;   // 옆에 놓인 범례나 이름이 쓸 수 있는 폭
    const TITLE_LENGTH = 0.6;  // 축 제목은 그림의 가운데에 놓이므로 캔버스보다 짧게 둔다
    const HANGUL_KANA_HANJA = /[\u3040-\u30ff\u3400-\u9fff\uac00-\ud7a3]/;
    const INSIDE = new Set(['inEnd', 'ctr', 'inBase']);
    const placedLabels = new WeakMap();

    const isRound = chart => chart.config.type === 'pie' || chart.config.type === 'doughnut';
    const isPoints = chart => chart.config.type === 'scatter' || chart.config.type === 'bubble';
    const hasLabels = chart => chart.config.data.datasets.some(dataset => dataset.valueLabels);
    const clamp = (value, low, high) => Math.min(high, Math.max(low, value));

    /* ---------- 내용 ---------- */

    const EXACT_DIGITS = 10;
    const PLAIN = { before: '', after: '', scale: 1, min: 0, max: EXACT_DIGITS, whole: 1, group: true };

    // 덱의 표시 형식(number_format.py가 만든 구역 목록)대로 숫자를 쓴다. 형식이 없으면 소수를 줄이지 않는다.
    // exact이면 형식의 자릿수보다 자세한 소수도 남긴다. 툴팁과 축은 반올림한 값을 정확한 값처럼 보이지 않게 한다
    function showNumber(value, sections, exact) {
        const formats = sections && sections.length ? sections : [PLAIN];
        let section = formats[0];
        let sign = value < 0 ? '-' : '';
        if (value < 0 && formats.length > 1) {
            [, section] = formats;
            sign = '';
        } else if (value === 0 && formats.length > 2) {
            [, , section] = formats;
        }
        const { before, after, scale, min, max, whole, group } = section;
        if (max === undefined) return before + after || !exact ? before + after : showNumber(value, null);
        const number = Number(Math.abs(value * scale).toPrecision(15));
        const wholeDigits = number ? Math.floor(Math.log10(number)) + 1 : 1;
        const room = clamp(EXACT_DIGITS - wholeDigits, 0, 20);
        const digits = new Intl.NumberFormat(undefined, {
            useGrouping: group, minimumIntegerDigits: Math.max(1, whole),
            minimumFractionDigits: min, maximumFractionDigits: Math.max(min, exact || section === PLAIN ? room : max)
        }).format(number);
        return `${sign}${before}${!exact && whole === 0 ? digits.replace(/^0(?=\D|$)/, '') : digits}${after}`;
    }

    // 전체에서 차지하는 비율. 덱이 정한 형식이 없으면 소수 첫째 자리까지 쓴다
    const showShare = (value, sections) => (sections && sections.length ? showNumber(value, sections)
        : new Intl.NumberFormat(undefined, { style: 'percent', maximumFractionDigits: 1 }).format(value));

    // 점 하나가 덱에서 가진 값과, 그 점에 정해진 레이블
    function read(dataset, index) {
        const values = dataset.values || dataset.data;
        const raw = values[index];
        const point = raw !== null && typeof raw === 'object' ? raw : null;
        const labels = dataset.valueLabels || { parts: [] };
        return {
            point,
            value: point ? point.y : raw,
            total: values.reduce((sum, value) => sum + (Number(value) || 0), 0),
            label: { format: labels.format, shareFormat: labels.shareFormat, ...((labels.points || {})[point ? point.index : index] || labels) },
            source: (dataset.pointFormats || {})[point ? point.index : index] || dataset.format
        };
    }

    function labelText(chart, dataset, index) {
        const { point, value, total, label, source } = read(dataset, index);
        const parts = {
            series: () => dataset.label,
            category: () => (point ? showNumber(point.x, dataset.xFormat) : chart.data.labels[index]),
            value: () => showNumber(value, label.format || source),
            share: () => showShare(total ? value / total : 0, label.shareFormat),
            size: () => showNumber(point ? point.size : 0, dataset.sizeFormat)
        };
        return label.text || label.parts.map(part => parts[part]()).join(label.separator || (isRound(chart) ? '\n' : ', '));
    }

    // 툴팁에는 빠졌을 수 있는 내용(직접 쓴 레이블, 비율, 거품 크기)까지 쓴다
    function tooltipLines({ chart, dataset, dataIndex }) {
        const { point, value, total, label, source } = read(dataset, dataIndex);
        const { scales = {}, indexAxis } = chart.config.options;
        const axis = scales[indexAxis === 'y' && !point ? dataset.xAxisID || 'x' : dataset.yAxisID || 'y'];
        const formats = [source, label.format, !dataset.values && axis?.ticks?.numberFormat];
        let text = showNumber(value, formats.find(format => format && format.length), true);
        if (point) text = `(${showNumber(point.x, dataset.xFormat, true)}, ${text})${point.size === undefined ? '' : `, size ${showNumber(point.size, dataset.sizeFormat, true)}`}`;
        if (isRound(chart) && total) text += ` (${showShare(value / total)})`;
        const lines = `${dataset.label}: ${text}${label.text ? `\n${label.text}` : ''}`;
        return wrap(chart.ctx, lines, fontOf(RETRY_SIZE), chart.width * 0.7).lines;
    }

    /* ---------- 글자 ---------- */

    // 긴 글자를 낱말 사이에서 나눈다. 폭보다 긴 낱말은 그대로 둔다.
    // 한글, 가나, 한자는 네 글자가 들어갈 폭만 있으면 언제나 글자 사이에서 나눈다
    function wrap(ctx, text, font, maxWidth) {
        ctx.font = font;
        const width = line => ctx.measureText(line).width;
        const lines = [];
        const roomy = maxWidth >= width('가') * 4;
        String(text).split('\n').forEach(paragraph => {
            let line = '';
            paragraph.split(' ').forEach(word => {
                const longer = line ? `${line} ${word}` : word;
                if (width(longer) <= maxWidth) {
                    line = longer;
                    return;
                }
                if (line) lines.push(line);
                line = word;
                while (roomy && HANGUL_KANA_HANJA.test(word) && width(line) > maxWidth && line.length > 1) {
                    let count = line.length - 1;
                    while (count > 1 && width(line.slice(0, count)) > maxWidth) count -= 1;
                    lines.push(line.slice(0, count));
                    line = line.slice(count);
                }
            });
            lines.push(line);
        });
        return { lines, width: Math.max(...lines.map(width)) };
    }

    const fontOf = (size, weight = '') => `${weight} ${size}px ${Chart.defaults.font.family}`.trim();

    // 한 줄을 폭에 맞춰 …으로 줄인다. 숫자가 든 낱말은 중간에서 자르지 않고, 남길 것이 없으면 빈 글자다
    function shorten(ctx, text, font, maxWidth) {
        ctx.font = font;
        const fits = candidate => ctx.measureText(candidate).width <= maxWidth;
        if (fits(text)) return text;
        const words = text.split(' ');
        while (words.length > 1) {
            words.pop();
            if (fits(`${words.join(' ')}…`)) return `${words.join(' ')}…`;
        }
        // 이어 붙인 그림 문자나 자모로 나뉜 한글을 중간에서 자르지 않는다
        const letters = /\d/.test(words[0]) ? [] : Array.from(new Intl.Segmenter().segment(words[0]), ({ segment }) => segment);
        while (letters.length > 2) {
            letters.pop();
            if (fits(`${letters.join('')}…`)) return `${letters.join('')}…`;
        }
        return '';
    }

    // 낱말 사이에서 줄을 바꾸고, 줄 수나 폭을 넘으면 …으로 줄인다
    function fitText(ctx, text, font, maxWidth, maxLines) {
        const { lines } = wrap(ctx, text, font, maxWidth);
        const kept = [];
        while (kept.length < Math.min(maxLines, lines.length)) {
            const isLast = kept.length === maxLines - 1;
            const line = isLast ? lines.slice(kept.length).join(' ') : lines[kept.length];
            const short = shorten(ctx, line, font, maxWidth);
            kept.push(short);
            if (short !== line) break;
        }
        return kept.length > 1 ? kept : kept[0];
    }

    // 가로축: 칸 안에 모든 이름이 들어가면 줄을 바꿔 바로 쓴다. 아니면 한 줄로 두고 Chart.js가 기울이고 걸러 낸다
    function nameRoomBelow({ chart, width }, size) {
        const names = chart.data.labels;
        const slot = width / Math.max(1, names.length) - 8;
        const height = chart.height * NAME_HEIGHT;
        const maxLines = Math.max(1, Math.min(3, Math.floor(height / (size * LINE_HEIGHT))));
        const whole = names.every(name => {
            const block = wrap(chart.ctx, name, fontOf(size), slot);
            return block.width <= slot && block.lines.length <= maxLines;
        });
        // Chart.js는 50도까지 기울인다
        const tilted = (height - size * LINE_HEIGHT * Math.cos(50 / 180 * Math.PI)) / Math.sin(50 / 180 * Math.PI);
        return whole ? { maxWidth: slot, maxLines } : { maxWidth: Math.max(slot, tilted), maxLines: 1 };
    }

    const hasSideLegend = ({ config: { options: { plugins: { legend } } } }) => legend.display && ['left', 'right'].includes(legend.position);

    function nameRoomBeside({ chart, height }, size) {
        const row = height / Math.max(1, chart.data.labels.length);
        return {
            maxWidth: chart.width * (hasSideLegend(chart) ? SIDE_WIDTH : 0.4),
            maxLines: Math.max(1, Math.min(2, Math.floor((row - 4) / (size * LINE_HEIGHT))))
        };
    }

    // 방사형: 가장 작은 원과 범례가 쓰고 남은 폭을 양쪽에 나눈다
    function nameRoomAround(chart, index) {
        const { length } = chart.data.labels;
        // 이름이 적으면 맨 위와 맨 아래의 이름은 양쪽으로 더 뻗을 수 있다
        if (length <= 6 && (index === 0 || index * 2 === length)) return chart.width * 0.5;
        const free = chart.width * (hasSideLegend(chart) ? 0.9 - SIDE_WIDTH : 1) - Math.min(chart.width, chart.height) * (MIN_RADIUS + 0.03) * 2;
        return clamp(free / 2, chart.width * 0.12, chart.width * SIDE_WIDTH);
    }

    // 제목, 범례, 축의 글자가 정해진 폭을 넘지 않게 한다
    function boundText(chart) {
        const { ctx, config } = chart;
        const { options } = config;
        const { legend, title } = options.plugins;
        options.plugins.tooltip = {
            callbacks: {
                title: ([item]) => (item && typeof item.raw !== 'object'
                    ? wrap(ctx, chart.data.labels[item.dataIndex], fontOf(RETRY_SIZE, 'bold'), chart.width * 0.7).lines : ''),
                label: tooltipLines
            }
        };
        Object.values(options.scales || {}).forEach(scale => {
            const { numberFormat } = scale.ticks;
            if (numberFormat) scale.ticks.callback = tick => showNumber(tick, numberFormat, true);
            // Chart.js는 세로축과 범례에 폭을 똑같이 나눠 주고, 넘치는 숫자의 앞을 자른다
            scale.beforeFit = axis => {
                if (!axis.isHorizontal()) axis.maxWidth = Math.max(axis.maxWidth, chart.width * 0.6);
            };
            if (scale.title?.display) {
                const { text, font } = scale.title;
                scale.title.text = ({ scale: axis }) => (
                    fitText(ctx, text, fontOf(font.size), (axis.isHorizontal() ? chart.width : chart.height) * TITLE_LENGTH, 1));
            }
        });
        const names = (options.scales || {})[options.indexAxis === 'y' ? 'y' : 'x'];
        if (names && !isPoints(chart)) {
            const { size } = names.ticks.font;
            let room = null;
            names.ticks.callback = function nameLines(value, index) {
                if (index === 0) room = (this.isHorizontal() ? nameRoomBelow : nameRoomBeside)(this, size);
                return fitText(ctx, this.getLabelForValue(value), fontOf(size), room.maxWidth, room.maxLines);
            };
        }
        const around = options.scales?.r?.pointLabels;
        if (around) {
            around.callback = (name, index) => fitText(ctx, name, fontOf(around.font.size), nameRoomAround(chart, index), 2);
        }
        if (legend.display) {
            const beside = legend.position === 'left' || legend.position === 'right';
            const generate = Chart.overrides[config.type]?.plugins?.legend?.labels?.generateLabels
                || Chart.defaults.plugins.legend.labels.generateLabels;
            if (beside) legend.maxWidth = Number.MAX_SAFE_INTEGER;
            legend.labels.generateLabels = target => generate(target).sort((a, b) => a.datasetIndex - b.datasetIndex || 0).map(item => ({
                ...item, text: fitText(ctx, item.text, fontOf(legend.labels.font.size), target.width * (beside ? SIDE_WIDTH : 0.45), 1)
            }));
        }
        if (title.display) {
            const { text, font } = title;
            title.text = () => fitText(ctx, text, fontOf(font.size, font.weight), chart.width * 0.95, 2);
        }
    }

    /* ---------- 배치 확인 ---------- */

    const within = (box, frame) => box.left >= frame.left - 1 && box.right <= frame.right + 1
        && box.top >= frame.top - 1 && box.bottom <= frame.bottom + 1;
    const touch = (a, b) => a.left < b.right && b.left < a.right && a.top < b.bottom && b.top < a.bottom;
    const canvasFrame = chart => ({ left: 0, top: 0, right: chart.width, bottom: chart.height });

    // 축 글자 하나가 캔버스에서 차지하는 범위
    function tickBox(ctx, { label, font, textOffset, options }) {
        ctx.font = font.string;
        const lines = [].concat(label);
        const width = Math.max(...lines.map(line => ctx.measureText(line).width));
        const start = -width * { left: 0, center: 0.5, right: 1 }[options.textAlign];
        const top = textOffset - font.lineHeight / 2;
        const [sin, cos] = [Math.sin(options.rotation || 0), Math.cos(options.rotation || 0)];
        const corners = [start, start + width].flatMap(a => [top, top + lines.length * font.lineHeight].map(b => [
            options.translation[0] + a * cos - b * sin, options.translation[1] + a * sin + b * cos]));
        const [xs, ys] = [0, 1].map(side => corners.map(corner => corner[side]));
        return { left: Math.min(...xs), right: Math.max(...xs), top: Math.min(...ys), bottom: Math.max(...ys) };
    }

    // 기울인 이름은 왼쪽 아래로 뻗는데 Chart.js는 첫 이름의 자리만 비운다. 나머지 이름은 캔버스 안에 드는 만큼만 쓴다
    function trimTiltedNames(chart) {
        Object.values(chart.scales).filter(scale => scale.type === 'category' && scale.isHorizontal() && scale.labelRotation).forEach(scale => {
            const { size } = scale.options.ticks.font;
            const turn = scale.labelRotation / 180 * Math.PI;
            scale.ticks.forEach((tick, index) => {
                const reach = scale.getPixelForTick(index) - size * LINE_HEIGHT * Math.sin(turn) - 2;
                tick.label = shorten(chart.ctx, [].concat(tick.label).join(' '), fontOf(size), reach / Math.cos(turn));
            });
        });
    }

    // 방사형 이름은 앞의 이름과 겹치거나 캔버스를 벗어나면 뺀다
    function hideCrowdedNames(chart) {
        const items = chart.scales.r?._pointLabelItems || [];
        items.forEach((item, index) => {
            item.visible = within(item, canvasFrame(chart)) && !items.slice(0, index).some(other => other.visible && touch(item, other));
        });
    }

    function isUsable(chart) {
        const { chartArea: area, legend, width, height, scales } = chart;
        const frame = canvasFrame(chart);
        const shorter = Math.min(width, height);
        if (isRound(chart)) {
            const radius = Math.max(...chart.getSortedVisibleDatasetMetas().map(meta => meta.controller.outerRadius));
            if (radius < shorter * MIN_RADIUS) return false;
        } else if (scales.r) {
            if (scales.r.drawingArea < shorter * MIN_RADIUS) return false;
        } else if (area.right - area.left < width * MIN_PLOT || area.bottom - area.top < height * MIN_PLOT) {
            return false;
        }
        if (legend.options.display) {
            const whole = legend.legendItems.every(({ text }, index) => {
                const { left, top, width: wide, height: high } = legend.legendHitBoxes[index];
                return text && within({ left, top, right: left + wide, bottom: top + high }, legend);
            });
            if (!whole || !within(legend, frame)) return false;
        }
        return Object.values(scales).filter(scale => scale.axis !== 'r' && scale.options.display).every(scale => {
            const items = scale.getLabelItems(area).filter(({ label }) => [].concat(label).join(''));
            return (items.length || scale.type !== 'category' || !chart.data.labels.join('')) && items.every(item => within(tickBox(chart.ctx, item), frame));
        });
    }

    /* ---------- 데이터 레이블의 자리 ---------- */

    // 막대 안의 자리. 글자가 막대 밖으로 나오면 fits가 거짓이다
    function insideBar(label, bar, area) {
        const { width, height, size, position } = label;
        const thickness = height - size * 0.35;
        const [low, high] = bar.horizontal ? [area.left, area.right] : [area.top, area.bottom];
        const end = clamp(bar.horizontal ? bar.x : bar.y, low, high);
        const base = clamp(bar.base, low, high);
        const length = Math.abs(end - base);
        const extent = bar.horizontal ? width : thickness;
        const spare = Math.max(0, length - extent);
        const offset = extent / 2 + Math.min(size * 0.3, spare / 2);
        const middle = {
            inEnd: end - Math.sign(end - base) * offset,
            inBase: base + Math.sign(end - base) * offset
        }[position] ?? (end + base) / 2;
        const fits = extent <= length && (bar.horizontal ? thickness <= bar.height : width <= bar.width);
        return { ...(bar.horizontal ? { x: middle, y: bar.y } : { x: bar.x, y: middle }), length, fits };
    }

    // 레이블이 놓일 수 있는 자리의 중심. 앞의 것일수록 먼저 쓴다.
    // moved는 덱이 정한 자리가 아니라는 뜻이고, strict는 다른 막대를 건드리면 안 된다는 뜻이다
    function spotsOnAxes(label, area) {
        const { meta, item, width, height, size, position, radius } = label;
        const gap = size * 0.3;
        const wantsInside = INSIDE.has(position);
        if (meta.type === 'bar') {
            const bar = item.getProps(['x', 'y', 'base', 'width', 'height', 'horizontal'], true);
            const inside = insideBar(label, bar, area);
            const extent = bar.horizontal ? width : height - size * 0.35;
            if (meta.vScale.options.stacked) {
                const { x, y } = inside;
                const aside = bar.horizontal
                    ? [[x, y - bar.height / 2 - height / 2], [x, y + bar.height / 2 + height / 2]]
                    : [[x + bar.width / 2 + width / 2 + gap, y], [x - bar.width / 2 - width / 2 - gap, y]];
                const spots = aside.map(([left, top]) => ({ x: left, y: top, moved: true, strict: true }));
                return extent <= inside.length ? [{ x, y, moved: !inside.fits, strict: !inside.fits }, ...spots] : spots;
            }
            const outward = Math.sign((bar.horizontal ? bar.x : bar.y) - bar.base) || (bar.horizontal ? 1 : -1);
            const beyond = bar.horizontal
                ? { x: clamp(bar.x, area.left, area.right) + outward * (width / 2 + gap), y: bar.y, moved: wantsInside }
                : { x: bar.x, y: clamp(bar.y, area.top, area.bottom) + outward * (height / 2 + gap), moved: wantsInside };
            const end = insideBar({ ...label, position: 'inEnd' }, bar, area);
            return [
                ...(wantsInside && inside.fits ? [inside] : []),
                beyond,
                ...(extent <= end.length ? [{ x: end.x, y: end.y, moved: true }] : [])
            ];
        }
        const { x, y } = item.tooltipPosition(true);
        if (y < area.top - 1 || y > area.bottom + 1 || x < area.left - 1 || x > area.right + 1) return [];
        const above = height / 2 + gap + radius;
        const beside = width / 2 + gap * 2 + radius;
        // 영역형의 레이블은 PowerPoint에서 색칠한 면 위에 놓인다
        const moved = wantsInside || Boolean(meta._dataset.fill);
        const middle = clamp(x, area.left + width / 2, area.right - width / 2);
        const around = [{ x: middle, y: y - above }, { x: x + beside, y }, { x: middle, y: y + above }, { x: x - beside, y }]
            .map(spot => ({ ...spot, moved }));
        return radius * 2 > Math.hypot(width, height) ? [{ x, y }, ...around] : around;
    }

    // 조각 안에 레이블이 다 들어가는 자리. 없으면 null
    function insideSlice(label, arc) {
        const outer = arc.outerRadius;
        const inner = arc.innerRadius;
        const middle = (arc.startAngle + arc.endAngle) / 2;
        const half = (arc.endAngle - arc.startAngle) / 2;
        for (const share of [0.5, 0.6, 0.7, 0.8]) {
            const distance = inner + (outer - inner) * share;
            const x = Math.cos(middle) * distance;
            const y = Math.sin(middle) * distance;
            const nearest = Math.hypot(Math.max(0, Math.abs(x) - label.width / 2), Math.max(0, Math.abs(y) - label.height / 2));
            const fits = [[-1, -1], [1, -1], [1, 1], [-1, 1]].every(([sideX, sideY]) => {
                const cornerX = x + (sideX * label.width) / 2;
                const cornerY = y + (sideY * label.height) / 2;
                const turn = Math.atan2(cornerY, cornerX) - middle;
                const away = Math.abs(turn - Math.round(turn / FULL_CIRCLE) * FULL_CIRCLE);
                return Math.hypot(cornerX, cornerY) <= outer && nearest >= inner && (half >= Math.PI - 0.001 || away <= half);
            });
            if (fits) return { x: arc.x + x, y: arc.y + y };
        }
        return null;
    }

    // 원 밖에서 조각의 한가운데를 향한 자리. 글자가 원에 닿지 않을 때까지 바깥으로 민다
    function outsideSlice(label, arc) {
        const turn = (arc.startAngle + arc.endAngle) / 2;
        const clear = arc.outerRadius + label.size * 0.3;
        const at = distance => [Math.cos(turn) * distance, Math.sin(turn) * distance];
        const away = ([x, y]) => Math.hypot(Math.max(0, Math.abs(x) - label.width / 2), Math.max(0, Math.abs(y) - label.height / 2));
        let distance = clear;
        while (away(at(distance)) < clear) distance += 1;
        const [x, y] = at(distance);
        return { x: arc.x + x, y: arc.y + y, moved: label.position !== 'outEnd' };
    }

    function spotsOnPie(label, outermost) {
        const arc = label.item.getProps(['x', 'y', 'startAngle', 'endAngle', 'innerRadius', 'outerRadius'], true);
        const inside = insideSlice(label, arc);
        // 안쪽 고리의 레이블은 뺄 곳이 없다
        const outside = arc.outerRadius < outermost - 1 ? null : outsideSlice(label, arc);
        const spots = label.position === 'outEnd' ? [outside, inside && { ...inside, moved: true }] : [inside, outside];
        return spots.filter(Boolean);
    }

    // 제자리를 벗어난 레이블은 차트의 글자색에 테두리를 둘러, 배경과 막대 어느 쪽 위에서도 읽히게 한다.
    // 덱이 레이블에 바탕을 칠했으면 그 위에서 읽히므로 그대로 둔다
    const repaint = (label, color) => (label.fill ? {} : { color, halo: true });

    // 글자색의 반대쪽인 흰색이나 검은색
    function opposite(color) {
        const [red, green, blue] = [1, 3, 5].map(start => parseInt(color.slice(start, start + 2), 16));
        return red * 0.299 + green * 0.587 + blue * 0.114 > 140 ? '#000000' : '#FFFFFF';
    }

    // 줄 높이에는 글자 위아래의 빈 곳이 들어 있어 그만큼은 뺀다
    const inkBox = ({ x, y, width, height, size }) => ({
        left: x - width / 2 - 1, right: x + width / 2 + 1, top: y - height / 2 + size * 0.17, bottom: y + height / 2 - size * 0.17
    });

    // 막대는 차지한 네모로, 점은 가운데와 반지름으로 적는다. x, y는 값이 있는 자리다
    function marksOf(chart) {
        return chart.getSortedVisibleDatasetMetas().flatMap(meta => meta.data.filter(item => !item.skip).map(item => {
            if (meta.type !== 'bar') return { item, ...item.tooltipPosition(true), radius: meta.type === 'bubble' ? item.options.radius : 0 };
            const { x, y, base, width, height, horizontal } = item.getProps(['x', 'y', 'base', 'width', 'height', 'horizontal'], true);
            const box = horizontal
                ? { left: Math.min(x, base), right: Math.max(x, base), top: y - height / 2, bottom: y + height / 2 }
                : { left: x - width / 2, right: x + width / 2, top: Math.min(y, base), bottom: Math.max(y, base) };
            return { item, x, y, radius: 0, box, stacked: meta.vScale.options.stacked };
        }));
    }

    const distanceTo = (box, { x, y, radius }) => Math.max(0,
        Math.hypot(Math.max(0, box.left - x, x - box.right), Math.max(0, box.top - y, y - box.bottom)) - radius);

    // 레이블보다 먼저 자리를 차지한 글자
    function fixedText(chart) {
        const scale = chart.scales.r;
        if (!scale) return [];
        const { size } = Chart.defaults.font;
        const rings = scale.ticks.slice(1).map(({ value, label }) => inkBox({
            x: scale.xCenter, y: scale.yCenter - scale.getDistanceFromCenterForValue(value),
            width: String(label).length * size * 0.6, height: size * LINE_HEIGHT, size
        }));
        return scale._pointLabelItems.filter(item => item.visible).concat(rings);
    }

    function collect(chart, { size, color }) {
        const maxWidth = Math.max(chart.width * 0.3, size * 5);
        return chart.getSortedVisibleDatasetMetas().flatMap(meta => {
            const dataset = chart.data.datasets[meta.index];
            const labels = dataset.valueLabels;
            if (!labels) return [];
            return meta.data.flatMap((item, index) => {
                const { point, value, label } = read(dataset, index);
                if (value === null || value === undefined || item.skip || (isRound(chart) && !chart.getDataVisibility(index))) return [];
                const text = labelText(chart, dataset, index);
                if (!text) return [];
                const { lines, width } = wrap(chart.ctx, text, fontOf(size), maxWidth);
                return [{
                    meta, item, size, lines, width, height: lines.length * size * LINE_HEIGHT, radius: point?.r || 0,
                    color: label.color || labels.color || color, fill: label.fill || labels.fill, position: label.position || labels.position
                }];
            });
        });
    }

    function placeLabels(chart, options) {
        const { chartArea: area, scales } = chart;
        const round = isRound(chart);
        const room = scales.r ? 0 : options.size * HEADROOM;
        // 보조 축이 있는 쪽은 그 축의 글자가 자리를 쓴다
        const roomAt = side => (Object.values(scales).some(({ options: { position, display } }) => position === side && display) ? 0 : room);
        const region = {
            left: area.left - (round ? room : 0), right: Math.min(chart.width, area.right + roomAt('right')),
            top: Math.max(0, area.top - roomAt('top')), bottom: area.bottom + (round ? room : 0)
        };
        const marks = round ? [] : marksOf(chart);
        const outermost = round ? Math.max(...chart.getSortedVisibleDatasetMetas().map(meta => meta.controller.outerRadius)) : 0;
        const taken = fixedText(chart);
        // 원형은 큰 조각부터, 선은 위의 점부터 놓는다
        const order = ({ meta, item }) => {
            if (round) return -item.getProps(['circumference'], true).circumference;
            return meta.type === 'bar' ? 0 : item.tooltipPosition(true).y;
        };
        return collect(chart, options).sort((a, b) => order(a) - order(b)).flatMap(label => {
            const own = marks.find(mark => mark.item === label.item);
            const others = marks.filter(mark => mark !== own);
            const spot = (round ? spotsOnPie(label, outermost) : spotsOnAxes(label, area)).find(({ x, y, strict, moved }) => {
                const box = inkBox({ ...label, x, y });
                if (!within(box, region) || taken.some(other => touch(box, other))) return false;
                if (round) return true;
                if (strict || own.stacked) return !strict || !others.some(other => other.box && touch(box, other.box));
                if (!moved && own.box && within({ left: x, right: x, top: y, bottom: y }, own.box)) return true;
                // 제 점보다 다른 점에 가까우면 남의 값으로 읽힌다
                return !others.some(other => !other.stacked && distanceTo(box, other) < distanceTo(box, own) - 1);
            });
            if (!spot) return [];
            const placed = { ...label, x: spot.x, y: spot.y, ...(spot.moved ? repaint(label, options.color) : {}) };
            const box = inkBox(placed);
            if (!label.fill && others.some(other => other.box && touch(box, other.box))) placed.halo = true;
            taken.push(box);
            return [placed];
        });
    }

    /* ---------- 그리기 ---------- */

    // 레이블이 그림 밖에 설 자리. 크기가 늘 같으며 Chart.js의 배치 상자 규격을 따른다
    const headroom = (position, size) => ({
        position, weight: 500,
        options: { display: false },  // 이 상자 때문에 축과 범례에 허용되는 폭이 줄지 않게 한다
        isHorizontal: () => position === 'top' || position === 'bottom',
        update(width, height) {
            this.width = this.isHorizontal() ? width : size;
            this.height = this.isHorizontal() ? size : height;
        },
        draw() {}
    });

    const plugin = {
        id: 'valueLabels',
        beforeInit: boundText,
        start(chart, args, options) {
            if (!hasLabels(chart) || chart.config.type === 'radar') return;
            const sides = isRound(chart) ? ['top', 'bottom', 'left', 'right'] : ['top', 'right'];
            sides.forEach(side => Chart.layouts.addBox(chart, headroom(side, options.size * HEADROOM)));
        },
        afterUpdate(chart, args, options) {
            chart.ctx.save();
            trimTiltedNames(chart);
            hideCrowdedNames(chart);
            placedLabels.set(chart, hasLabels(chart) ? placeLabels(chart, options) : []);
            chart.ctx.restore();
        },
        afterDatasetsDraw(chart) {
            const { ctx } = chart;
            ctx.save();
            ctx.textAlign = 'center';
            ctx.textBaseline = 'middle';
            placedLabels.get(chart).forEach(({ x, y, lines, width, height, size, color, halo, fill }) => {
                if (fill) {
                    ctx.fillStyle = fill;
                    ctx.fillRect(x - width / 2 - 2, y - height / 2, width + 4, height);
                }
                ctx.font = fontOf(size);
                ctx.fillStyle = color;
                ctx.strokeStyle = opposite(color);
                ctx.lineWidth = 3;
                ctx.lineJoin = 'round';
                lines.forEach((line, row) => {
                    const middle = y - height / 2 + (row + 0.5) * size * LINE_HEIGHT;
                    if (halo) ctx.strokeText(line, x, middle);
                    ctx.fillText(line, x, middle);
                });
            });
            ctx.restore();
        }
    };

    function limitText(node, size) {
        Object.entries(node).forEach(([key, value]) => {
            if (key === 'size') node.size = Math.min(value, size);
            else if (value && typeof value === 'object') limitText(value, size);
        });
    }

    // 차트를 그린다. 그림 영역이 너무 작아지면 글자를 줄여 한 번 더 그리고, 그래도 작으면 null이다
    // 축의 뜻이 분명하지 않은 차트는 그리지 않는다. 변환기가 tableOnly로 정한다
    // maxSize는 덱의 크기가 아닌 캔버스에 그릴 때 글자의 최대 크기다
    return (canvas, config, maxSize = Infinity) => {
        if (config.tableOnly) return null;
        for (const size of [maxSize, Math.min(maxSize, RETRY_SIZE)]) {
            const attempt = JSON.parse(JSON.stringify(config));
            limitText(attempt.options, size);
            const chart = new Chart(canvas, { ...attempt, plugins: [plugin] });
            if (isUsable(chart)) return chart;
            chart.destroy();
        }
        return null;
    };
})();

(function () {
    'use strict';

    const root = document.documentElement;
    const wrapper = document.querySelector('.stage-wrapper');
    const stage = document.querySelector('.slide-stage');
    const slides = Array.from(document.querySelectorAll('.slide'));
    const byId = id => document.getElementById(id);
    const prevButton = byId('prev');
    const nextButton = byId('next');
    const overviewButton = byId('overview');
    const chartsButton = byId('charts');
    const fullscreenButton = byId('fullscreen');
    const slideWidth = Number(stage.dataset.width);
    const slideHeight = Number(stage.dataset.height);
    const last = slides.length - 1;
    const THUMB_WIDTH = 260;
    const SWIPE_DISTANCE = 48;
    const IDLE_DELAY = 2600;
    const READABLE_TEXT = 10;      // 이보다 작게 보이는 차트 글자는 휴대폰에서 읽기 어렵다 (px)
    const SMALL_FRAME = 480;       // 이보다 좁은 틀 안에서는 큰 화면을 부탁한다 (px)
    const embedded = window.parent !== window;
    let current = 0;

    /* ---------- 화면의 언어: 주소의 ?lang=, 없으면 브라우저의 언어 ---------- */
    const KOREAN = {
        'Slides': '슬라이드', 'Previous slide': '이전 슬라이드', 'Next slide': '다음 슬라이드', 'All slides': '모든 슬라이드',
        'Full screen': '크게 보기', 'Exit full screen': '크게 보기 끝내기', 'Chart data': '차트 자세히 보기', 'Chart': '차트',
        'Left arrow': '왼쪽 화살표', 'Right arrow': '오른쪽 화살표', 'View data': '데이터 보기', 'Close': '닫기'
    };
    const isKorean = (new URLSearchParams(window.location.search).get('lang') || navigator.language || '').toLowerCase().startsWith('ko');
    const say = text => (isKorean && KOREAN[text]) || text;
    const slideName = slide => (isKorean ? slide.getAttribute('aria-label').replace(/^Slide (\d+)/, '$1번 슬라이드') : slide.getAttribute('aria-label'));

    function nameButton(button, label, shortcut) {
        button.setAttribute('aria-label', say(label));
        button.title = `${say(label)} (${say(shortcut)})`;
    }

    function translateControls() {
        const controls = document.querySelector('.controls');
        controls.lang = isKorean ? 'ko' : 'en';
        controls.setAttribute('aria-label', say('Slides'));
        nameButton(prevButton, 'Previous slide', 'Left arrow');
        nameButton(nextButton, 'Next slide', 'Right arrow');
        nameButton(overviewButton, 'All slides', 'O');
        nameButton(chartsButton, 'Chart data', 'D');
        nameButton(fullscreenButton, 'Full screen', 'F');
        chartsButton.insertAdjacentHTML('beforeend', `<span>${say('Chart')}</span>`);
    }

    /* ---------- 파일 하나로 저장한 덱의 그림과 미디어 연결 ---------- */
    function connectEmbeddedFiles() {
        const store = byId('embedded-files');
        if (!store) return;
        const files = JSON.parse(store.textContent);
        ['src', 'poster', 'href'].forEach(name => {
            document.querySelectorAll(`[data-embed-${name}]`).forEach(element => {
                element.setAttribute(name, files[element.getAttribute(`data-embed-${name}`)]);
            });
        });
        document.querySelectorAll('video, audio').forEach(media => media.load());
    }

    /* ---------- 차트 ---------- */
    const dataDialog = document.createElement('dialog');
    dataDialog.className = 'chart-dialog';
    dataDialog.tabIndex = -1;
    dataDialog.lang = isKorean ? 'ko' : 'en';
    dataDialog.innerHTML = `<div class="chart-panel" tabindex="0" role="region" aria-label="${say('Chart data')}"></div>`
        + `<form method="dialog"><button>${say('Close')}</button></form>`;
    document.body.appendChild(dataDialog);
    // 표 밖의 어두운 바탕을 눌러도 닫힌다
    dataDialog.addEventListener('click', event => { if (event.target === dataDialog) dataDialog.close(); });

    const dataPanel = dataDialog.firstElementChild;
    const charts = new Map();  // 차트의 자리 → { config, table }. 그림으로 그리지 못한 차트는 config가 null이다
    let opened = [];

    const isLight = color => [0.299, 0.587, 0.114].reduce(
        (sum, weight, index) => sum + weight * parseInt(color.slice(1 + index * 2, 3 + index * 2), 16), 0) > 140;

    // 화면에서 차트의 글자가 읽기 어려울 만큼 작으면 대화 상자의 폭에 맞춰 다시 그린다
    function enlarged({ config }) {
        const scale = parseFloat(stage.style.getPropertyValue('--stage-scale'));
        if (!config || config.options.plugins.legend.labels.font.size * scale >= READABLE_TEXT) return null;
        const canvas = document.createElement('canvas');
        canvas.width = dataPanel.clientWidth - 16;
        canvas.height = Math.min(420, Math.max(260, canvas.width * 0.8));
        canvas.setAttribute('role', 'img');
        canvas.setAttribute('aria-label', config.options.plugins.title.text || say('Chart'));
        // 어두운 슬라이드의 차트는 글자가 밝다
        canvas.classList.toggle('on-dark', isLight(config.options.color));
        dataPanel.appendChild(canvas);
        const copy = JSON.parse(JSON.stringify(config));
        copy.options.animation = false;
        const chart = drawChart(canvas, copy, 13);
        if (!chart) canvas.remove();
        return chart;
    }

    let drawnLarge = [];
    function fillDialog() {
        drawnLarge.forEach(chart => chart.destroy());
        dataPanel.replaceChildren();
        drawnLarge = opened.map(holder => {
            const large = enlarged(charts.get(holder));
            dataPanel.appendChild(charts.get(holder).table.cloneNode(true));
            return large;
        }).filter(Boolean);
    }

    function openCharts(holders) {
        opened = holders;
        askForRoom();
        dataDialog.showModal();
        dataDialog.focus();
        fillDialog();
        dataPanel.scrollTop = 0;
    }
    dataDialog.addEventListener('close', () => {
        opened = [];
        askForRoom();
    });

    // 차트에 다 쓰지 못한 이름과 숫자까지 표로 볼 수 있게 한다
    function addDataButton(holder, table) {
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'chart-data-button';
        button.textContent = say('View data');
        button.setAttribute('aria-haspopup', 'dialog');
        button.setAttribute('aria-label', `${say('View data')}: ${table.caption.firstElementChild.textContent}`);
        button.addEventListener('click', event => {
            event.stopPropagation();
            openCharts([holder]);
        });
        holder.appendChild(button);
        // 손가락으로 쓰는 화면에는 가리키기가 없으므로 차트를 눌러 연다
        holder.addEventListener('click', event => {
            if (window.matchMedia('(hover: none)').matches && !event.target.closest('a')) openCharts([holder]);
        });
    }

    function drawCharts(scope, animate) {
        scope.querySelectorAll('canvas[data-chart-config]:not([data-drawn])').forEach(canvas => {
            canvas.dataset.drawn = '1';
            const table = canvas.querySelector('table');
            const holder = canvas.parentElement;
            let chart = null;
            let config = null;
            try {
                config = JSON.parse(canvas.dataset.chartConfig);
                charts.set(holder, { config: JSON.parse(canvas.dataset.chartConfig), table });
                if (!animate) config.options.animation = false;
                // 화면에 맞춰 늘어난 크기가 아니라 덱의 크기로 그려야 어느 화면에서나 배치가 같다
                canvas.width = parseFloat(holder.style.width);
                canvas.height = parseFloat(holder.style.height);
                chart = drawChart(canvas, config);
            } catch (error) {
                console.error('Chart could not be drawn', error);
            }
            if (!chart) {
                charts.set(holder, { config: config && !config.tableOnly ? config : null, table });
                // 차트를 그릴 수 없거나 그림이 들어갈 자리가 없으면 같은 데이터를 표로 보여 준다
                const panel = document.createElement('div');
                panel.className = 'chart-panel';
                panel.appendChild(table);
                canvas.replaceWith(panel);
            }
            addDataButton(holder, table);
        });
    }

    /* ---------- 이동 ---------- */
    function clamp(index) {
        return Math.min(last, Math.max(0, index));
    }

    function slideFromUrl() {
        return clamp((parseInt(new URLSearchParams(window.location.search).get('slide'), 10) || 1) - 1);
    }

    function writeUrl(method) {
        try {
            const url = new URL(window.location.href);
            url.searchParams.set('slide', String(current + 1));
            window.history[method]({}, '', url);
        } catch (error) {
            // file://이나 격리된 iframe에서는 주소를 바꿀 수 없다. 이동은 그대로 된다.
        }
    }

    function render(index) {
        slides[current].querySelectorAll('video, audio').forEach(media => media.pause());
        current = clamp(index);
        slides.forEach((slide, i) => slide.classList.toggle('active', i === current));
        prevButton.disabled = current === 0;
        nextButton.disabled = current === last;
        chartsButton.hidden = !slides[current].querySelector('.chart-element');
        byId('counter').textContent = `${current + 1} / ${slides.length}`;
        byId('progress').style.width = `${((current + 1) / slides.length) * 100}%`;
        drawCharts(slides[current], !window.matchMedia('(prefers-reduced-motion: reduce)').matches);
    }

    function goTo(index) {
        if (clamp(index) === current) return;
        render(index);
        writeUrl('pushState');
    }

    /* ---------- 크기 ---------- */
    const TURN_WIDTH = 700;
    let isBig = false;

    function fit() {
        const portrait = window.innerWidth < window.innerHeight;
        // 가로 슬라이드를 세로 화면에서 크게 볼 때는 옆으로 눕힌다. 휴대폰을 돌리면 화면을 채운다
        root.classList.toggle('turned', isBig && portrait && window.innerWidth <= TURN_WIDTH && slideWidth > slideHeight);
        const scale = Math.min(wrapper.clientWidth / slideWidth, wrapper.clientHeight / slideHeight);
        stage.style.setProperty('--stage-scale', scale);
        const thumb = Math.min(THUMB_WIDTH, (window.innerWidth - 48) / 2) / slideWidth;
        root.style.setProperty('--thumb-scale', thumb);
        if (dataDialog.open) fillDialog();
    }

    /* ---------- 모든 슬라이드 보기 ---------- */
    slides.forEach((slide, index) => {
        const pick = document.createElement('button');
        pick.type = 'button';
        pick.className = 'slide-pick';
        pick.setAttribute('aria-label', slideName(slide));
        pick.innerHTML = `<span>${index + 1}</span>`;
        pick.addEventListener('click', () => {
            showAll(false);
            goTo(index);
        });
        slide.appendChild(pick);
    });

    function showAll(open) {
        root.classList.toggle('show-all', open);
        overviewButton.setAttribute('aria-pressed', String(open));
        // 목록에서는 단추만 초점을 받고, 슬라이드 안의 링크는 건너뛴다
        slides.forEach(slide => Array.from(slide.children).forEach(child => {
            if (!child.classList.contains('slide-pick')) child.inert = open;
        }));
        if (open) {
            drawCharts(stage, false);
            const pick = slides[current].querySelector('.slide-pick');
            pick.focus({ preventScroll: true });
            pick.scrollIntoView({ block: 'center' });
        } else {
            wrapper.scrollTo(0, 0);
            overviewButton.focus();
        }
    }

    const isOverview = () => root.classList.contains('show-all');

    /* ---------- 크게 보기 ---------- */
    // 다른 페이지의 작은 틀 안에 있으면, 큰 화면이 필요한 동안 그 페이지에 틀을 넓혀 달라고 부탁한다
    let hasRoom = false;
    function askForRoom() {
        const wanted = !document.fullscreenElement && (isBig || (dataDialog.open || opened.length > 0) && (hasRoom || window.innerWidth < SMALL_FRAME));
        if (!embedded || wanted === hasRoom) return;
        hasRoom = wanted;
        window.parent.postMessage({ pptxExpand: wanted }, '*');
    }

    function setBig(on) {
        isBig = on;
        root.classList.toggle('big', on);
        fullscreenButton.querySelector('path').setAttribute('d', on ? 'M9 4v5H4M15 4v5h5M9 20v-5H4M15 20v-5h5' : 'M9 4H4v5M15 4h5v5M9 20H4v-5M15 20h5v-5');
        nameButton(fullscreenButton, on ? 'Exit full screen' : 'Full screen', 'F');
        askForRoom();
        fit();
        wake();
    }

    // 아이폰에는 전체 화면 기능이 없으므로 페이지 안에서 크게 보여 준다
    function toggleFullscreen() {
        if (document.fullscreenElement) document.exitFullscreen();
        else if (isBig) setBig(false);
        else if (document.fullscreenEnabled && root.requestFullscreen) root.requestFullscreen().catch(() => setBig(true));
        else setBig(true);
    }

    let idleTimer = 0;
    function wake() {
        root.classList.remove('idle');
        window.clearTimeout(idleTimer);
        if (isBig) idleTimer = window.setTimeout(() => root.classList.add('idle'), IDLE_DELAY);
    }

    /* ---------- 입력 ---------- */
    prevButton.addEventListener('click', () => goTo(current - 1));
    nextButton.addEventListener('click', () => goTo(current + 1));
    overviewButton.addEventListener('click', () => showAll(!isOverview()));
    chartsButton.addEventListener('click', () => openCharts(Array.from(slides[current].querySelectorAll('.chart-element'))));
    fullscreenButton.addEventListener('click', toggleFullscreen);
    ['pointermove', 'pointerdown', 'keydown'].forEach(name => document.addEventListener(name, wake));
    document.addEventListener('fullscreenchange', () => setBig(Boolean(document.fullscreenElement)));

    const keys = {
        ArrowRight: () => goTo(current + 1), PageDown: () => goTo(current + 1),
        ArrowDown: () => goTo(current + 1), ' ': () => goTo(current + 1),
        ArrowLeft: () => goTo(current - 1), PageUp: () => goTo(current - 1), ArrowUp: () => goTo(current - 1),
        Home: () => goTo(0), End: () => goTo(last),
        o: () => showAll(true), f: toggleFullscreen, d: () => { if (!chartsButton.hidden) chartsButton.click(); }
    };
    document.addEventListener('keydown', event => {
        if (event.ctrlKey || event.metaKey || event.altKey || dataDialog.open) return;
        if (isOverview()) {
            if (event.key === 'Escape' || event.key.toLowerCase() === 'o') showAll(false);
            return;
        }
        if (event.key === 'Escape' && isBig) toggleFullscreen();
        // 재생 막대와 단추, 링크의 원래 키 동작을 빼앗지 않는다
        if (event.target.closest('video, audio')) return;
        if (event.key === ' ' && event.target.closest('button, a')) return;
        const action = keys[event.key.length === 1 ? event.key.toLowerCase() : event.key];
        if (!action) return;
        event.preventDefault();
        action();
    });

    let touch = null;
    wrapper.addEventListener('touchstart', event => {
        touch = event.touches.length === 1 ? event.touches[0] : null;
    }, { passive: true });
    wrapper.addEventListener('touchend', event => {
        const zoomed = window.visualViewport && window.visualViewport.scale > 1.05;
        if (!touch || isOverview() || zoomed || dataDialog.open || event.target.closest('video, audio')) return;
        let dx = event.changedTouches[0].clientX - touch.clientX;
        let dy = event.changedTouches[0].clientY - touch.clientY;
        if (root.classList.contains('turned')) [dx, dy] = [dy, -dx];
        if (Math.abs(dx) > SWIPE_DISTANCE && Math.abs(dx) > Math.abs(dy) * 1.5) goTo(current + (dx < 0 ? 1 : -1));
    });

    stage.addEventListener('click', event => {
        const link = event.target.closest('a[data-goto]');
        if (!link) return;
        event.preventDefault();
        goTo(Number(link.dataset.goto) - 1);
    });

    // 이 덱을 틀에 넣은 페이지는 { pptxSlide: 3 }이나 { pptxStep: 1 }을 보내 슬라이드를 넘길 수 있다
    window.addEventListener('message', ({ source, data }) => {
        if (!embedded || source !== window.parent || !data || isOverview() || dataDialog.open) return;
        if (Number.isInteger(data.pptxSlide)) goTo(data.pptxSlide - 1);
        else if (Number.isInteger(data.pptxStep)) goTo(current + data.pptxStep);
    });

    window.addEventListener('popstate', () => render(slideFromUrl()));
    window.addEventListener('resize', fit);
    window.addEventListener('beforeprint', () => {
        // 숨어 있던 차트는 크기가 0이라 먼저 펼친 뒤 그린다
        root.classList.add('show-all');
        drawCharts(stage, false);
        root.classList.remove('show-all');
    });

    connectEmbeddedFiles();
    translateControls();
    fit();
    render(slideFromUrl());
    writeUrl('replaceState');

    window.showSlide = goTo;
    window.nextSlide = () => goTo(current + 1);
    window.prevSlide = () => goTo(current - 1);
})();
