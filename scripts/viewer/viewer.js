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
