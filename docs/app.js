/* 언어, 코드 복사, 모바일 메뉴 */
import { language, say, setLanguage } from './strings.js';

const RESET_DELAY = 1800;
const toggle = document.getElementById('language');
const menu = document.querySelector('.menu');

function useLanguage(chosen) {
  setLanguage(chosen);
  toggle.textContent = say('other');
  toggle.lang = chosen === 'ko' ? 'en' : 'ko';
  menu.querySelector('summary').setAttribute('aria-label', say('menu'));
  document.dispatchEvent(new CustomEvent('pagelanguage'));
}

toggle.addEventListener('click', () => {
  const chosen = language() === 'ko' ? 'en' : 'ko';
  try { localStorage.setItem('language', chosen); } catch (error) { /* 저장하지 못해도 이 화면은 바뀐다 */ }
  const url = new URL(window.location.href);
  url.searchParams.set('lang', chosen);
  window.history.replaceState(null, '', url);
  useLanguage(chosen);
});
useLanguage(language());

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
    label.textContent = say(copied ? 'copied' : 'selected');
    window.clearTimeout(timer);
    timer = window.setTimeout(() => {
      button.classList.remove('copied');
      setLanguage(language());
    }, RESET_DELAY);
  });
});

const close = () => { menu.open = false; };
menu.addEventListener('click', event => { if (event.target.closest('a')) close(); });
document.addEventListener('click', event => { if (!menu.contains(event.target)) close(); });
document.addEventListener('keydown', event => {
  if (event.key !== 'Escape' || !menu.open) return;
  close();
  menu.querySelector('summary').focus();
});
