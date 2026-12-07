(() => {
  const welcome = document.getElementById('welcome');
  if (typeof welcome.showModal !== 'function' || window.matchMedia('print').matches) return;

  const poster = welcome.querySelector('img');
  function showPoster() {
    if (poster.naturalWidth) welcome.classList.add('welcome-ready');
  }

  welcome.addEventListener('cancel', event => event.preventDefault());
  welcome.addEventListener('keydown', event => {
    if (event.key === 'Escape') event.preventDefault();
  });
  poster.addEventListener('load', showPoster, {once: true});

  welcome.showModal();
  if (poster.complete) showPoster();
})();

document.addEventListener('DOMContentLoaded',()=>{
 document.getElementById('back-welcome').onclick=()=>document.getElementById('welcome').showModal();
});

