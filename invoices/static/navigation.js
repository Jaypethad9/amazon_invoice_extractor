// Leave vertical scrolling, pinch zoom and taps on controls to the browser.
let swipeStart;
document.addEventListener('touchstart', event => {
  swipeStart = null;
  if (event.touches.length !== 1 || event.target.closest('a, button, input, label, summary')) return;
  const surface = event.target.closest('.invoice-details, .review-deck.paged');
  if (surface) swipeStart = { surface, touch: event.touches[0] };
}, { passive: true });
document.addEventListener('touchcancel', () => { swipeStart = null; });
document.addEventListener('touchend', event => {
  if (!swipeStart) return;
  const { surface, touch } = swipeStart;
  swipeStart = null;
  const end = event.changedTouches[0];
  const dx = end.clientX - touch.clientX;
  const dy = end.clientY - touch.clientY;
  if (Math.abs(dx) < 60 || Math.abs(dx) < 2 * Math.abs(dy)) return;
  surface.dispatchEvent(new CustomEvent('invoice-swipe', { bubbles: true, detail: dx < 0 ? 1 : -1 }));
}, { passive: true });

if (!CSS.supports('hanging-punctuation', 'first')) {
  document.querySelectorAll('blockquote,dd,p,td').forEach((el) => {
    if (/^[“‘«"']/.test(el.textContent.trim())) el.classList.add('opening-quote');
  });
}

const menu = document.querySelector('.mobile-menu');
if (menu) {
  document.addEventListener('click', (e) => {
    if (!menu.contains(e.target) || e.target.closest('a')) menu.open = false;
  });
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && menu.open) {
      menu.open = false;
      menu.querySelector('summary').focus();
    }
  });
}
