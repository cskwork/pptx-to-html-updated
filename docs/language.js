/* 화면이 그려지기 전에 언어를 정한다: 주소의 ?lang=, 직접 고른 언어, 브라우저의 언어 순서다 */
(() => {
  let saved = null;
  try { saved = localStorage.getItem('language'); } catch (error) { /* 저장소를 막은 브라우저 */ }
  const wanted = new URLSearchParams(location.search).get('lang') || saved || navigator.language || 'en';
  document.documentElement.lang = wanted.toLowerCase().startsWith('ko') ? 'ko' : 'en';
  // 영어가 잠깐 보였다 바뀌지 않게 strings.js가 문구를 바꿀 때까지 가린다
  if (document.documentElement.lang === 'ko') document.documentElement.classList.add('translating');
})();
