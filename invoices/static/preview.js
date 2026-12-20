// Only keep a few decoded pages in the current document. No browser storage.
const previewCache = new Map();

function rememberPage(key, page) {
  previewCache.delete(key);
  previewCache.set(key, page);
  if (previewCache.size > 4) {
    const oldest = previewCache.keys().next().value;
    URL.revokeObjectURL(previewCache.get(oldest).image.src);
    previewCache.delete(oldest);
  }
}
window.addEventListener('pagehide', () => {
  for (const { image } of previewCache.values()) URL.revokeObjectURL(image.src);
  previewCache.clear();
});

function mountPreview(original) {
  const paper = original.querySelector('.paper');
  const status = original.querySelector('small');
  const [previous, next] = original.querySelectorAll('button');
  const expand = original.querySelector('.expand-preview');
  expand.onclick = () => {
    // Move the live viewer so page navigation and pending requests are preserved.
    const modal = document.createElement('dialog');
    modal.className = 'screen-preview';
    modal.setAttribute('aria-label', 'Original document');
    const slot = document.createComment('preview');
    const close = document.createElement('button');
    close.textContent = 'Done';
    close.type = 'button';
    original.replaceWith(slot);
    expand.replaceWith(close);
    modal.append(original);
    document.body.append(modal);
    function exitPreview() {
      modal.close();
      close.replaceWith(expand);
      slot.replaceWith(original);
      modal.remove();
      expand.focus({ preventScroll: true });
    }
    close.onclick = exitPreview;
    modal.oncancel = event => {
      event.preventDefault();
      exitPreview();
    };
    modal.showModal();
    close.focus();
  };
  const controller = new AbortController();
  const { signal } = controller;
  // Keep small text crisp at desktop zoom levels and on high-density phones.
  const width = Math.min(
    1600,
    Math.max(800, Math.ceil(paper.clientWidth * Math.max(1.5, devicePixelRatio))),
  );
  const key = (page) => original.dataset.upload + ':' + width + ':' + page;
  let current, count, timer, pendingPage, pendingRequest;

  async function fetchPage(page) {
    const params = new URLSearchParams({ width });
    if (page) params.set('page', page);
    const response = await fetch(original.dataset.src + '?' + params, {
      signal,
      headers: { Accept: 'image/webp, image/png;q=0.8' },
    });
    if (!response.ok || !response.headers.has('X-Page')) throw new Error('Page unavailable');
    const number = Number(response.headers.get('X-Page'));
    const total = Number(response.headers.get('X-Page-Count'));
    const blob = await response.blob();
    const image = new Image();
    image.alt = 'Original invoice page ' + number;
    image.decoding = 'async';
    image.src = URL.createObjectURL(blob);
    try {
      await image.decode();
      signal.throwIfAborted();
    } catch (error) {
      URL.revokeObjectURL(image.src);
      throw error;
    }
    const result = { image, number, total };
    rememberPage(key(number), result);
    return result;
  }

  function getPage(page) {
    const cached = page && previewCache.get(key(page));
    if (cached) {
      rememberPage(key(page), cached);
      return cached;
    }
    if (pendingRequest && pendingPage === page) return pendingRequest;
    pendingPage = page;
    const request = fetchPage(page).finally(() => {
      if (request === pendingRequest) pendingRequest = null;
    });
    pendingRequest = request;
    return request;
  }

  async function loadPage(page) {
    clearTimeout(timer);
    previous.disabled = next.disabled = true;
    status.textContent = 'Loading…';
    try {
      const result = await getPage(page);
      if (signal.aborted) return;
      if (!current) original.dataset.startPage = result.number;
      current = result.number;
      count = result.total;
      paper.replaceChildren(result.image);
      paper.scrollTop = 0;
      status.textContent = current + ' / ' + count;
      if (current < count && !navigator.connection?.saveData) {
        // Give the visible page priority and share the request with a quick Next click.
        timer = setTimeout(() => {
          if (!previewCache.has(key(current + 1))) getPage(current + 1).catch(() => {});
        }, 240);
      }
    } catch (error) {
      if (!signal.aborted)
        status.textContent = current ? 'Page ' + current + ' · Try again' : 'Preview unavailable';
    } finally {
      if (!signal.aborted && current) {
        previous.disabled = current <= 1;
        next.disabled = current >= count;
      }
    }
  }

  previous.onclick = () => loadPage(current - 1);
  next.onclick = () => loadPage(current + 1);
  loadPage(Number(original.dataset.startPage) || undefined);
  return () => {
    clearTimeout(timer);
    controller.abort();
    paper.replaceChildren();
    previous.onclick = next.onclick = expand.onclick = null;
  };
}
