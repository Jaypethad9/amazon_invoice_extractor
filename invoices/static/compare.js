(() => {
  const deck = document.querySelector('.review-deck');
  const cards = [...deck.querySelectorAll('.review-card')];
  const previous = deck.querySelector('.previous');
  const next = deck.querySelector('.next');
  const position = document.querySelector('.review-position');
  let index = 0;

  function preview(button, card) {
    button.hidden = false;
    button.disabled = !card;
    const label = button.querySelector('span');
    const status = card?.querySelector('.review-state');
    label.textContent = card?.dataset.number || '';
    label.classList.toggle('long-number', label.textContent.length > 24);
    if (status) {
      const badge = document.createElement('small');
      badge.textContent = status.textContent.trim();
      label.append(badge);
    }
    button.title = card ? button.getAttribute('aria-label') + ' · ' + card.dataset.number : '';
  }

  function show(target) {
    if (!cards[target]) return;
    const direction = Math.sign(target - index);
    const restoreFocus = cards[index].contains(document.activeElement);
    cards[index].hidden = true;
    index = target;
    const card = cards[index];
    card.hidden = false;
    card.open = true;
    position.textContent = `Comparison ${index + 1} of ${cards.length} · ${card.dataset.number}`;
    const focused = document.activeElement;
    preview(previous, cards[index - 1]);
    preview(next, cards[index + 1]);
    if (restoreFocus || focused?.disabled) card.querySelector('summary').focus({ preventScroll: true });
    if (direction && deck.getBoundingClientRect().top < 0) {
      deck.scrollIntoView({ block: 'start' });
    }
    if (direction && !matchMedia('(prefers-reduced-motion: reduce)').matches) {
      card.animate([{ transform: `translateX(${direction * 6}px)`, opacity: .8 },
                    { transform: 'none', opacity: 1 }], { duration: 150, easing: 'ease-out' });
    }
  }

  deck.classList.add('paged');
  position.hidden = false;
  cards.forEach(card => { card.hidden = true; });
  show(0);
  previous.onclick = () => show(index - 1);
  next.onclick = () => show(index + 1);
  deck.addEventListener('invoice-swipe', event => show(index + event.detail));
  deck.addEventListener('keydown', event => {
    if (event.altKey || event.ctrlKey || event.metaKey || event.shiftKey) return;
    if (event.key !== 'ArrowLeft' && event.key !== 'ArrowRight') return;
    event.preventDefault();
    show(index + (event.key === 'ArrowLeft' ? -1 : 1));
  });
})();
