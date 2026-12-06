// Apply the saved appearance choice before first paint, and keep <meta> tags in sync.
(() => {
  const KEY = 'financial-flow-theme';
  const mq = typeof matchMedia === 'function' ? matchMedia('(prefers-color-scheme: dark)') : null;
  const apply = () => {
    let choice = null;
    try { choice = localStorage.getItem(KEY); } catch {}
    const html = document.documentElement;
    if (choice === 'light' || choice === 'dark') html.setAttribute('data-theme', choice);
    else html.removeAttribute('data-theme');
    const dark = choice === 'dark' || (choice !== 'light' && !!mq?.matches);
    const cs = document.querySelector('meta[name="color-scheme"]');
    if (cs) cs.setAttribute('content', dark ? 'dark' : 'light');
    const tc = document.querySelector('meta[name="theme-color"]');
    if (tc) tc.setAttribute('content', dark ? '#131c2e' : '#2563eb');
  };
  apply();
  mq?.addEventListener?.('change', apply);
  addEventListener('ff-theme', apply);
})();
