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
    const fullscreenButton = byId('fullscreen');
    const slideWidth = Number(stage.dataset.width);
    const slideHeight = Number(stage.dataset.height);
    const last = slides.length - 1;
    const THUMB_WIDTH = 260;
    const SWIPE_DISTANCE = 48;
    const IDLE_DELAY = 2200;
    let current = 0;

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
    dataDialog.innerHTML = '<div class="chart-panel" tabindex="0" role="region" aria-label="Chart data"></div>'
        + '<form method="dialog"><button>Close</button></form>';
    document.body.appendChild(dataDialog);
    // 표 밖의 어두운 바탕을 눌러도 닫힌다
    dataDialog.addEventListener('click', event => { if (event.target === dataDialog) dataDialog.close(); });

    // 차트에 다 쓰지 못한 이름과 숫자까지 표로 볼 수 있게 한다
    function addDataButton(holder, table) {
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'chart-data-button';
        button.textContent = 'View data';
        button.setAttribute('aria-haspopup', 'dialog');
        button.setAttribute('aria-label', `View data: ${table.caption.firstElementChild.textContent}`);
        button.addEventListener('click', event => {
            event.stopPropagation();
            dataDialog.firstElementChild.replaceChildren(table.cloneNode(true));
            dataDialog.showModal();
        });
        holder.appendChild(button);
    }

    function drawCharts(scope, animate) {
        scope.querySelectorAll('canvas[data-chart-config]:not([data-drawn])').forEach(canvas => {
            canvas.dataset.drawn = '1';
            const table = canvas.querySelector('table');
            const holder = canvas.parentElement;
            let chart = null;
            try {
                const config = JSON.parse(canvas.dataset.chartConfig);
                if (!animate) config.options.animation = false;
                // 화면에 맞춰 늘어난 크기가 아니라 덱의 크기로 그려야 어느 화면에서나 배치가 같다
                canvas.width = parseFloat(holder.style.width);
                canvas.height = parseFloat(holder.style.height);
                chart = drawChart(canvas, config);
            } catch (error) {
                console.error('Chart could not be drawn', error);
            }
            if (!chart) {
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
    function fit() {
        const scale = Math.min(wrapper.clientWidth / slideWidth, wrapper.clientHeight / slideHeight);
        stage.style.setProperty('--stage-scale', scale);
        const thumb = Math.min(THUMB_WIDTH, (window.innerWidth - 48) / 2) / slideWidth;
        root.style.setProperty('--thumb-scale', thumb);
    }

    /* ---------- 모든 슬라이드 보기 ---------- */
    slides.forEach((slide, index) => {
        const pick = document.createElement('button');
        pick.type = 'button';
        pick.className = 'slide-pick';
        pick.setAttribute('aria-label', `Go to ${slide.getAttribute('aria-label')}`);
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

    /* ---------- 전체 화면 ---------- */
    function toggleFullscreen() {
        if (document.fullscreenElement) document.exitFullscreen();
        else root.requestFullscreen().catch(() => { fullscreenButton.disabled = true; });
    }

    let idleTimer = 0;
    function wake() {
        root.classList.remove('idle');
        window.clearTimeout(idleTimer);
        if (document.fullscreenElement) idleTimer = window.setTimeout(() => root.classList.add('idle'), IDLE_DELAY);
    }

    /* ---------- 입력 ---------- */
    prevButton.addEventListener('click', () => goTo(current - 1));
    nextButton.addEventListener('click', () => goTo(current + 1));
    overviewButton.addEventListener('click', () => showAll(!isOverview()));
    fullscreenButton.hidden = !document.fullscreenEnabled;
    fullscreenButton.addEventListener('click', toggleFullscreen);
    ['pointermove', 'pointerdown', 'keydown'].forEach(name => document.addEventListener(name, wake));
    document.addEventListener('fullscreenchange', wake);

    const keys = {
        ArrowRight: () => goTo(current + 1), PageDown: () => goTo(current + 1),
        ArrowDown: () => goTo(current + 1), ' ': () => goTo(current + 1),
        ArrowLeft: () => goTo(current - 1), PageUp: () => goTo(current - 1), ArrowUp: () => goTo(current - 1),
        Home: () => goTo(0), End: () => goTo(last),
        o: () => showAll(true), f: toggleFullscreen
    };
    document.addEventListener('keydown', event => {
        if (event.ctrlKey || event.metaKey || event.altKey || dataDialog.open) return;
        if (isOverview()) {
            if (event.key === 'Escape' || event.key.toLowerCase() === 'o') showAll(false);
            return;
        }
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
        const dx = event.changedTouches[0].clientX - touch.clientX;
        const dy = event.changedTouches[0].clientY - touch.clientY;
        if (Math.abs(dx) > SWIPE_DISTANCE && Math.abs(dx) > Math.abs(dy) * 1.5) goTo(current + (dx < 0 ? 1 : -1));
    });

    stage.addEventListener('click', event => {
        const link = event.target.closest('a[data-goto]');
        if (!link) return;
        event.preventDefault();
        goTo(Number(link.dataset.goto) - 1);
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
    fit();
    render(slideFromUrl());
    writeUrl('replaceState');

    window.showSlide = goTo;
    window.nextSlide = () => goTo(current + 1);
    window.prevSlide = () => goTo(current - 1);
})();
