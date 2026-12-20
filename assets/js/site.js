// Mobile menu and contact form. Loaded on every page.
(function () {
  var header = document.querySelector('header.site');
  var btn = document.querySelector('.menu-btn');
  if (header && btn) {
    btn.addEventListener('click', function () {
      var open = header.classList.toggle('open');
      btn.setAttribute('aria-expanded', open ? 'true' : 'false');
      btn.textContent = open ? 'Close' : 'Menu';
    });
    header.querySelectorAll('nav.main a').forEach(function (a) {
      a.addEventListener('click', function () {
        header.classList.remove('open');
        btn.setAttribute('aria-expanded', 'false');
        btn.textContent = 'Menu';
      });
    });
  }

  // The form stays hidden until the server says it can send email.
  var form = document.querySelector('form.contact-form');
  if (!form) return;
  fetch('/api/contact', { headers: { accept: 'application/json' } })
    .then(function (r) { return r.ok ? r.json() : { enabled: false }; })
    .then(function (s) { if (s && s.enabled) form.hidden = false; })
    .catch(function () {});

  var status = form.querySelector('.form-status');
  form.addEventListener('submit', function (ev) {
    ev.preventDefault();
    var submit = form.querySelector('button[type=submit]');
    submit.disabled = true;
    status.textContent = 'Sending…';
    var data = Object.fromEntries(new FormData(form).entries());
    fetch('/api/contact', {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify(data)
    })
      .then(function (r) { return r.json().then(function (j) { return { ok: r.ok, j: j }; }); })
      .then(function (res) {
        if (res.ok) {
          form.reset();
          status.textContent = 'Thanks, your message has been sent. I’ll be in touch soon.';
        } else {
          status.textContent = (res.j && res.j.error) || 'Something went wrong. Please email hello@craigmutoko.co.uk instead.';
        }
      })
      .catch(function () { status.textContent = 'Something went wrong. Please email hello@craigmutoko.co.uk instead.'; })
      .finally(function () { submit.disabled = false; });
  });
})();
