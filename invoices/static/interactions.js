/* Short, interruptible motion. Repeated actions settle faster within a tab. */
const motionAllowed = matchMedia('(prefers-reduced-motion: no-preference)');
const useCounts = new Map();

function durationFor(kind, initial) {
  const key = 'folio.motion.' + kind;
  let count = useCounts.get(key) || 0;
  try {
    count = Number(sessionStorage.getItem(key)) || 0;
    sessionStorage.setItem(key, String(count + 1));
  } catch {
    /* Private storage may be disabled. */
  }
  useCounts.set(key, count + 1);
  return motionAllowed.matches ? Math.round(initial / (1 + Math.min(count, 8) * 0.25)) : 0;
}

function move(element, frames, duration) {
  if (!duration || !motionAllowed.matches || !element.animate) return;
  const effect = element.animate(frames, { duration, easing: 'cubic-bezier(.2,.8,.25,1)' });
  let last = performance.now();
  function checkFrame(now) {
    if (effect.playState !== 'running') return;
    if (!motionAllowed.matches || now - last > 1000 / 24) {
      effect.finish();
      return;
    }
    last = now;
    requestAnimationFrame(checkFrame);
  }
  requestAnimationFrame(checkFrame);
  return effect;
}

function showPanel(panel, source = document.activeElement) {
  const from = source?.getBoundingClientRect();
  panel.showModal();
  const to = panel.getBoundingClientRect();
  const x = from
    ? Math.min(to.width, Math.max(0, from.left + from.width / 2 - to.left))
    : to.width / 2;
  const y = from
    ? Math.min(to.height, Math.max(0, from.top + from.height / 2 - to.top))
    : to.height / 2;
  const dx = from ? from.left + from.width / 2 - to.left - x : 0;
  const dy = from ? from.top + from.height / 2 - to.top - y : 0;
  panel.style.transformOrigin = x + 'px ' + y + 'px';
  move(
    panel,
    [
      {
        clipPath: 'circle(24px at ' + x + 'px ' + y + 'px)',
        transform: 'translate(' + dx + 'px,' + dy + 'px) scale(.94)',
        opacity: 0.85,
      },
      {
        clipPath: 'circle(145% at ' + x + 'px ' + y + 'px)',
        transform: 'translate(0,0) scale(1)',
        opacity: 1,
      },
    ],
    durationFor(panel.classList.contains('invoice-details') ? 'view' : 'dialog', 240),
  );
}

function buttonState(button, state, text, duration) {
  const old = button.getBoundingClientRect();
  button.dataset.state = state;
  button.querySelector('.action-label').textContent = text;
  const box = button.getBoundingClientRect();
  if (old.width && box.width) {
    const offset = old.left + old.width / 2 - box.left - box.width / 2;
    move(
      button,
      [
        { transform: 'translateX(' + offset + 'px) scaleX(' + old.width / box.width + ')' },
        { transform: 'translateX(0) scaleX(1)' },
      ],
      duration,
    );
  }
  const icon = button.querySelector('.icon-stack');
  for (const layer of icon.children) {
    const active = layer.dataset.icon === state;
    if (active === !layer.hidden) continue;
    layer.hidden = false;
    const sharp = { opacity: 1, filter: 'blur(0)' };
    const soft = { opacity: 0, filter: 'blur(3px)' };
    const animation = move(layer, active ? [soft, sharp] : [sharp, soft], duration);
    if (!active) {
      const hide = () => {
        layer.hidden = layer.dataset.icon !== button.dataset.state;
      };
      if (animation) animation.onfinish = hide;
      else hide();
    }
  }
}

function trackAction(button, primaryIcon) {
  const icons = document.createElement('span');
  icons.className = 'icon-stack';
  icons.setAttribute('aria-hidden', 'true');
  for (const [state, name] of Object.entries({
    idle: primaryIcon,
    ready: 'file',
    pending: 'clock',
    done: 'check',
    partial: 'alert',
  })) {
    const layer = document.createElement('span');
    layer.dataset.icon = state;
    layer.hidden = state !== 'idle';
    layer.innerHTML = '<svg class="icon"><use href="#ic-' + name + '"/></svg>';
    icons.append(layer);
  }
  const label = document.createElement('span');
  label.className = 'action-label';
  label.textContent = button.textContent.trim();
  button.replaceChildren(icons, label);
  button.dataset.state = 'idle';
}

async function commitAction(form, button, pending, surface, stream = null, prepare = null) {
  if (surface.dataset.busy) return;
  const before = button.querySelector('.action-label').textContent;
  const initial = button.dataset.state;
  const data = new FormData(form);
  if (button.name) data.set(button.name, button.value);
  const status = surface.querySelector('.outcome');
  const duration = durationFor('commit', 210);
  surface.dataset.busy = 'true';
  const controls = [...surface.querySelectorAll('button:not(:disabled)')];
  controls.forEach((control) => (control.disabled = true));
  status.hidden = false;
  status.textContent = pending;
  status.setAttribute('role', 'status');
  buttonState(button, 'pending', pending, duration);
  if (surface.open) surface.oncancel = (e) => e.preventDefault();
  const started = performance.now();
  try {
    if (prepare) await prepare(data, status);
    const response = await fetch(form.action, {
      method: 'POST',
      body: data,
      headers: { Accept: stream ? 'application/x-ndjson' : 'application/json' },
    });
    if (
      response.redirected ||
      !response.headers.get('content-type')?.includes(stream ? 'application/x-ndjson' : 'application/json')
    ) {
      throw new Error(
        response.redirected
          ? 'Session expired. Log in again before retrying.'
          : 'Could not confirm the change. Check the dashboard before retrying.',
      );
    }
    const result = stream ? await stream(response, status, data) : await response.json();
    if (!response.ok || !result.title)
      throw new Error(result.error || 'Check your entries and try again.');
    // A fast response should not flash a loading icon for a single frame.
    const remaining = duration - (performance.now() - started);
    if (remaining > 0) await new Promise((resolve) => setTimeout(resolve, remaining));
    const partial = result.title === 'Review needed';
    buttonState(button, partial ? 'partial' : 'done', result.title, duration);
    status.textContent = result.message;
    surface.dataset.busy = partial ? 'partial' : 'done';
    status.scrollIntoView({ block: 'nearest' });
    move(status, [{ clipPath: 'inset(0 100% 0 0)' }, { clipPath: 'inset(0 0 0 0)' }], duration);
    if (partial && stream) {
      status.textContent += ' Action needed. ' + result.error;
      surface.querySelector('.scan-review').hidden = false;
      return;
    }
    setTimeout(() => location.replace('/'), partial ? 1550 : 1050);
  } catch (error) {
    delete surface.dataset.busy;
    surface.oncancel = null;
    controls.forEach((control) => (control.disabled = false));
    buttonState(button, initial, before, duration);
    status.setAttribute('role', 'alert');
    status.textContent =
      error instanceof TypeError
        ? 'Connection interrupted. Check the dashboard before retrying.'
        : error.message;
    status.scrollIntoView({ block: 'nearest' });
  }
}
