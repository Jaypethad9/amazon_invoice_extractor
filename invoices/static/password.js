document.querySelectorAll('.credentials input[type=password]').forEach((field) => {
  const wrap = document.createElement('div');
  wrap.className = 'password';
  field.before(wrap);
  const toggle = document.createElement('button');
  toggle.type = 'button';
  toggle.textContent = 'Show';
  toggle.onclick = () => {
    field.type = field.type === 'password' ? 'text' : 'password';
    toggle.textContent = field.type === 'password' ? 'Show' : 'Hide';
  };
  wrap.append(field, toggle);
});
