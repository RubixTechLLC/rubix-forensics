'use strict';

/*
 * Renderer side of App Telemetry. The ingest key never comes here. Only an
 * error's name, message, and stack cross the bridge, and the main process
 * scrubs them before anything is sent.
 */

const TelemetryUI = (() => {
  const api = window.api || {};
  let enabled = false;
  const els = {};

  function forward(err) {
    if (!enabled || typeof api.reportError !== 'function') return;
    const e = err && typeof err === 'object' ? err : { message: String(err) };
    api.reportError({
      name: String(e.name || 'Error'),
      message: String(e.message || err || ''),
      stack: String(e.stack || ''),
    }).catch(() => {});
  }

  window.addEventListener('error', (event) => forward(event.error || { name: 'Error', message: event.message }));
  window.addEventListener('unhandledrejection', (event) => forward(event.reason));

  const ready = (async () => {
    try {
      const status = typeof api.telemetryStatus === 'function' ? await api.telemetryStatus() : null;
      enabled = Boolean(status && status.enabled);
    } catch {
      enabled = false;
    }
    return enabled;
  })();

  const nextFrame = () => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));

  function bind() {
    els.modal = document.getElementById('report-modal');
    els.text = document.getElementById('report-text');
    els.shot = document.getElementById('report-shot');
    els.send = document.getElementById('report-send');
    els.status = document.getElementById('report-status');
    els.cancel = document.getElementById('report-cancel');
    if (!els.modal) return;
    els.text.addEventListener('input', () => { els.send.disabled = !els.text.value.trim(); });
    els.send.addEventListener('click', () => submit());
    els.cancel.addEventListener('click', close);
  }

  function open() {
    if (!els.modal) bind();
    if (!els.modal) return false;
    els.text.value = '';
    els.shot.checked = false;
    els.send.disabled = true;
    els.status.textContent = enabled ? '' : 'Telemetry is turned off in this build.';
    els.modal.hidden = false;
    els.text.focus();
    return true;
  }

  function close() {
    if (els.modal) els.modal.hidden = true;
  }

  /**
   * Hide the audit log, mailbox list, file name, and every dialog while the
   * screenshot is taken. The service stores the picture as attached and does
   * not scrub it.
   */
  async function withRedaction(fn) {
    document.body.classList.add('telemetry-redact');
    await nextFrame();
    try {
      return await fn();
    } finally {
      document.body.classList.remove('telemetry-redact');
    }
  }

  async function submit() {
    const whatHappened = els.text.value.trim();
    if (!whatHappened) return { sent: false, reason: 'empty' };
    const includeScreenshot = els.shot.checked;
    els.send.disabled = true;
    els.status.textContent = 'Sending…';
    let result;
    try {
      const send = () => api.reportBug({ whatHappened, includeScreenshot });
      result = includeScreenshot ? await withRedaction(send) : await send();
    } catch {
      result = { sent: false, reason: 'error' };
    }
    if (result && result.sent) {
      close();
      const toast = document.getElementById('toast');
      if (toast) {
        toast.textContent = 'Thanks, your report was sent.';
        toast.className = 'toast';
        toast.hidden = false;
        setTimeout(() => { toast.hidden = true; }, 3500);
      }
    } else {
      els.status.textContent = 'The report could not be sent. Please try again later.';
      els.send.disabled = false;
    }
    return result;
  }

  return { ready, open, close, submit, withRedaction, get enabled() { return enabled; } };
})();

window.TelemetryUI = TelemetryUI;
