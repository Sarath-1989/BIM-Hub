(() => {
  const menu = document.querySelector('.menu-toggle');
  const nav = document.querySelector('.main-nav');
  menu?.addEventListener('click', () => {
    const open = nav.classList.toggle('open');
    menu.setAttribute('aria-expanded', String(open));
    menu.textContent = open ? 'Close' : 'Menu';
  });
  document.querySelectorAll('.main-nav a').forEach((link) => link.addEventListener('click', () => {
    nav.classList.remove('open'); menu?.setAttribute('aria-expanded', 'false'); if (menu) menu.textContent = 'Menu';
  }));
  document.querySelector('#year').textContent = new Date().getFullYear();
  const form = document.querySelector('#proposal-form');
  const message = document.querySelector('#form-message');
  form?.addEventListener('submit', (event) => {
    event.preventDefault();
    const data = new FormData(form);
    const text = [`New Asterwix website enquiry`, `Name: ${data.get('name')}`, `Email: ${data.get('email')}`, `Company: ${data.get('company') || '—'}`, `Project type: ${data.get('project')}`, `Scope: ${data.get('scope')}`].join('\n');
    const url = `https://wa.me/971588330899?text=${encodeURIComponent(text)}`;
    window.open(url, '_blank', 'noopener');
    message.textContent = 'Opening WhatsApp with your project enquiry. You can send it after reviewing the message.';
  });
})();
