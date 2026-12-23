/* 코드 복사와 모바일 메뉴 */
(function () {
  'use strict';

  const RESET_DELAY = 1800;

  document.querySelectorAll('[data-copy]').forEach(button => {
    const label = button.querySelector('.copy-label');
    const code = button.closest('.code-card').querySelector('code');
    let timer = 0;

    button.addEventListener('click', async () => {
      let copied = true;
      try {
        await navigator.clipboard.writeText(code.textContent);
      } catch (error) {
        // 복사할 권한이 없으면 직접 복사할 수 있게 글을 선택해 둔다
        copied = false;
        window.getSelection().selectAllChildren(code);
      }
      button.classList.toggle('copied', copied);
      label.textContent = copied ? 'Copied' : 'Selected';
      window.clearTimeout(timer);
      timer = window.setTimeout(() => {
        button.classList.remove('copied');
        label.textContent = 'Copy';
      }, RESET_DELAY);
    });
  });

  const menu = document.querySelector('.menu');
  const close = () => { menu.open = false; };
  menu.addEventListener('click', event => { if (event.target.closest('a')) close(); });
  document.addEventListener('click', event => { if (!menu.contains(event.target)) close(); });
  document.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || !menu.open) return;
    close();
    menu.querySelector('summary').focus();
  });
})();
