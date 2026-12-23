// 사용법: node chart_label_boxes.js <viewer 폴더> < 설정 목록(JSON): [{ config, size: [너비, 높이] }]
// 가짜 캔버스에 차트를 그리고, 실제로 쓰인 모든 글자의 자리와 그림의 배치를 JSON 목록으로 출력한다.
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const read = name => fs.readFileSync(path.join(process.argv[2], name), 'utf8');
global.window = undefined;
vm.runInThisContext(read('chart.umd.js'));
vm.runInThisContext(`${read('chart_labels.js')}\nglobalThis.drawChart = drawChart;`);

// 옮기기와 돌리기를 따라가며 글자의 네 귀퉁이를 적는 캔버스. 글자 폭은 어림한다
function fakeCanvas(width, height, texts) {
    const start = { font: '10px x', textAlign: 'start', x: 0, y: 0, turn: 0 };
    const saved = [];
    const state = {
        ...start, kind: 'chart',
        save() { saved.push({ font: state.font, textAlign: state.textAlign, fillStyle: state.fillStyle, x: state.x, y: state.y, turn: state.turn }); },
        restore() { Object.assign(state, saved.pop()); },
        translate(x, y) {
            const [sin, cos] = [Math.sin(state.turn), Math.cos(state.turn)];
            state.x += x * cos - y * sin;
            state.y += x * sin + y * cos;
        },
        rotate(turn) { state.turn += turn; },
        measureText(text) {
            const size = parseFloat(state.font.match(/[\d.]+(?=px)/)[0]);
            const units = [...String(text)].reduce((sum, letter) => sum + (letter > '\u2e80' ? 1 : 0.55), 0);
            return { width: units * size };
        },
        fillText(text, x, y) {
            if (!String(text)) return;
            const size = parseFloat(state.font.match(/[\d.]+(?=px)/)[0]);
            const wide = state.measureText(text).width;
            const left = x - wide * ({ center: 0.5, right: 1, end: 1 }[state.textAlign] || 0);
            const [sin, cos] = [Math.sin(state.turn), Math.cos(state.turn)];
            const corner = (a, b) => [state.x + a * cos - b * sin, state.y + a * sin + b * cos];
            const [top, bottom] = [y - size * 0.35, y + size * 0.35];  // 글자가 실제로 찍히는 높이
            const [middleX, middleY] = corner(left + wide / 2, y);
            texts.push({
                text: String(text), kind: state.kind, x: middleX, y: middleY, width: wide, size, color: state.fillStyle,
                corners: [corner(left, top), corner(left + wide, top), corner(left + wide, bottom), corner(left, bottom)]
            });
        }
    };
    const context = new Proxy(state, { get: (target, name) => (name in target ? target[name] : () => {}) });
    const canvas = { width, height, style: {}, getContext: () => context, getAttribute: () => null, setAttribute() {}, removeAttribute() {}, addEventListener() {}, removeEventListener() {} };
    state.canvas = canvas;
    return { canvas, state };
}

// 돌아간 네모 두 개가 1px 넘게 겹치는가
function overlap(a, b) {
    return [a, b].every(box => [[0, 1], [1, 2]].every(([from, to]) => {
        const [x, y] = [box[to][0] - box[from][0], box[to][1] - box[from][1]];
        const length = Math.hypot(x, y);
        const [first, second] = [a, b].map(corners => corners.map(corner => (corner[0] * x + corner[1] * y) / length));
        return Math.min(Math.max(...first) - Math.min(...second), Math.max(...second) - Math.min(...first)) > 1;
    }));
}

function draw({ config, size: [width, height] }) {
    const texts = [];
    const { canvas, state } = fakeCanvas(width, height, texts);
    Object.assign(config.options, { animation: false, devicePixelRatio: 1 });
    const chart = drawChart(canvas, config);
    if (!chart) return { table: true, width, height };

    const [plugin] = chart.config.plugins;
    const { afterDatasetsDraw } = plugin;
    plugin.afterDatasetsDraw = (...args) => {
        state.kind = 'label';
        afterDatasetsDraw(...args);
        state.kind = 'chart';
    };
    texts.length = 0;
    chart.draw();
    plugin.afterDatasetsDraw = afterDatasetsDraw;

    const { left, right, top, bottom } = chart.chartArea;
    const marks = chart.getSortedVisibleDatasetMetas().flatMap(meta => meta.data.map((item, index) => {
        const { x, y } = item.tooltipPosition(true);
        const { base, width: wide, startAngle, endAngle } = item;
        const { callbacks } = chart.options.plugins.tooltip;
        const tooltip = callbacks.label({ chart, dataset: chart.data.datasets[meta.index], dataIndex: index }).join(' ');
        return { x: item.x, y: item.y, base, width: wide, startAngle, endAngle, series: meta.index, index, tip: [x, y], tooltip };
    }));
    const round = ['pie', 'doughnut'].includes(chart.config.type);
    return {
        table: false, width, height, marks,
        texts: texts.map(({ corners, ...text }) => text),
        outside: texts.filter(({ corners }) => corners.some(([x, y]) => x < -1 || x > width + 1 || y < -1 || y > height + 1)),
        overlaps: texts.flatMap((a, index) => texts.slice(0, index).filter(b => overlap(a.corners, b.corners)).map(b => [b, a])),
        area: { left, right, top, bottom },
        scales: Object.fromEntries(Object.values(chart.scales).map(scale => [scale.id, {
            type: scale.type, min: scale.min, max: scale.max, reverse: Boolean(scale.options.reverse),
            position: scale.options.position, display: scale.options.display
        }])),
        legend: (chart.legend?.legendItems || []).map(item => item.text),
        radius: chart.scales.r ? chart.scales.r.drawingArea : round ? chart.getDatasetMeta(0).controller.outerRadius : null
    };
}

console.log(JSON.stringify(JSON.parse(fs.readFileSync(0, 'utf8')).map(draw)));
