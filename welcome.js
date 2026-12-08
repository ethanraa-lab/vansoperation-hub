const skipKey = 'dotcom-skip-welcome';
const skip = document.querySelector('#skip-welcome');
try {
  skip.checked = localStorage.getItem(skipKey) === '1';
  if (skip.checked && !new URLSearchParams(location.search).has('welcome') && !location.hash) {
    location.replace('workspace.html');
  }
} catch {
  // The welcome page remains available when browser storage is disabled.
}

skip.addEventListener('change', () => {
  try { localStorage.setItem(skipKey, skip.checked ? '1' : '0'); } catch {}
});

const filters = document.querySelectorAll('[data-brand-filter]');
for (const button of filters) {
  button.addEventListener('click', () => {
    for (const option of filters) option.setAttribute('aria-pressed', String(option === button));
    const brand = button.dataset.brandFilter;
    for (const card of document.querySelectorAll('[data-for-brand]')) {
      card.hidden = brand !== 'all' && card.dataset.forBrand !== brand;
    }
  });
}

if ('IntersectionObserver' in window && !matchMedia('(prefers-reduced-motion: reduce)').matches) {
  const observer = new IntersectionObserver(entries => {
    for (const entry of entries) {
      if (!entry.isIntersecting) continue;
      entry.target.classList.add('revealed');
      observer.unobserve(entry.target);
    }
  }, { threshold: 0.12 });
  for (const section of document.querySelectorAll('.welcome-tool, .steps-welcome, .start-panel')) {
    observer.observe(section);
  }
}
