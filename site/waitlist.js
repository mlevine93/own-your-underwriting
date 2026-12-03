// Waitlist form: posts name, email, company and role to /api/waitlist. Nothing else is sent.
document.addEventListener('DOMContentLoaded', () => {
  const form = document.getElementById('waitlist-form');
  const status = document.getElementById('form-status');
  if (!form) return;
  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    const data = Object.fromEntries(new FormData(form));
    status.className = 'form-status';
    if (!data.name.trim() || !data.company.trim() || !data.role) {
      status.textContent = 'Please fill in all four fields.'; status.classList.add('err'); return;
    }
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(data.email.trim())) {
      status.textContent = 'That email doesn\'t look right.'; status.classList.add('err'); return;
    }
    const btn = form.querySelector('button');
    btn.disabled = true; status.textContent = 'Sending...';
    try {
      const res = await fetch('/api/waitlist', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(data),
      });
      const out = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(out.error || 'Something went wrong. Please try again.');
      form.reset();
      status.textContent = 'You\'re on the list. Thanks.'; status.classList.add('ok');
    } catch (err) {
      status.textContent = err.message; status.classList.add('err');
    } finally { btn.disabled = false; }
  });
});
