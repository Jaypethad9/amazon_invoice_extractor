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
