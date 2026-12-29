(() => {
  const $ = (id) => document.getElementById(id);
  window.__shellStatus = ({ text, progress = null, sweep = false, retry = false } = {}) => {
    const busy = typeof progress === 'number' || sweep;
    $('progress').hidden = !busy;
    $('text').hidden = busy;
    $('spinner').hidden = busy || retry;
    $('retry').hidden = !retry;
    if (typeof text === 'string') {
      $('text').textContent = text;
      $('progress-text').textContent = text;
    }
    const bar = $('bar');
    bar.classList.toggle('sweep', busy && typeof progress !== 'number');
    if (typeof progress === 'number') {
      const clamped = Math.max(0, Math.min(1, progress));
      const percent = Math.floor(clamped * 100);
      $('fill').style.width = `${clamped * 100}%`;
      $('percent').textContent = `${percent}%`;
      bar.setAttribute('aria-valuenow', String(percent));
    } else {
      $('fill').style.width = '';
      $('percent').textContent = '';
      bar.removeAttribute('aria-valuenow');
    }
  };
  $('retry').addEventListener('click', () => {
    $('retry').hidden = true;
    window.__TAURI_INTERNALS__?.invoke('retry_connection').catch(() => {
      $('retry').hidden = false;
    });
  });
})();
