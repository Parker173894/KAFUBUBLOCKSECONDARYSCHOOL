(() => {
  'use strict';

  const config = document.currentScript.dataset;
  const ACTIVITY_INTERVAL_MS = 10000;
  const MAX_ACTIVITY_DELAY_MS = 12000;
  const WARNING_MS = 30000;
  let deadline = Date.now() + Number(config.remainingMs);
  let lastPing = -Infinity;
  let lastInteraction = 0;
  let pendingActivity;
  let deadlineTimer;
  let activeCheck;
  let revision = 0;
  let appliedRevision = 0;
  let signedOut = false;
  let concealed = false;
  let priorVisibility = '';

  const warning = document.createElement('aside');
  warning.className = 'notice warning';
  warning.hidden = true;
  warning.setAttribute('role', 'status');
  warning.style.cssText = 'position:fixed;bottom:1rem;right:1rem;z-index:9999;max-width:min(26rem,calc(100vw - 2rem));background:#fff7df;color:#392600;box-shadow:0 3px 14px #0003;border-radius:.5rem;padding:1rem';
  warning.textContent = 'Your session will end soon. Save your work or stay signed in.';
  const stay = document.createElement('button');
  stay.className = 'btn secondary';
  stay.style.margin = '.5rem 0 0';
  stay.type = 'button';
  stay.textContent = 'Stay Signed In';
  warning.append(document.createElement('br'), stay);
  document.body.append(warning);

  function concealPage() {
    if (!concealed) priorVisibility = document.documentElement.style.visibility;
    concealed = true;
    document.documentElement.style.visibility = 'hidden';
  }

  function revealPage() {
    if (!concealed) return;
    document.documentElement.style.visibility = priorVisibility;
    concealed = false;
  }

  function signOut(reason) {
    if (signedOut) return;
    signedOut = true;
    window.clearTimeout(deadlineTimer);
    window.clearTimeout(pendingActivity);
    concealPage();
    window.location.replace(reason === 'inactive' ? config.idleUrl : config.endedUrl);
  }

  function scheduleDeadline() {
    window.clearTimeout(deadlineTimer);
    if (signedOut) return;
    const remaining = deadline - Date.now();
    if (remaining <= 0) {
      warning.hidden = true;
      concealPage();
      verifySession();
      return;
    }
    warning.hidden = remaining > WARNING_MS;
    deadlineTimer = window.setTimeout(scheduleDeadline, remaining > WARNING_MS ? remaining - WARNING_MS : remaining);
  }

  async function syncSession(sendActivity, delay = 0) {
    const check = ++revision;
    const timeout = new AbortController();
    const timeoutTimer = window.setTimeout(() => timeout.abort(), 6000);
    try {
      const headers = { 'X-CSRF-Token': config.csrf };
      if (sendActivity) headers['X-Portal-Activity-Delay'] = String(delay);
      const response = await fetch(sendActivity ? config.activityUrl : config.statusUrl, {
        method: sendActivity ? 'POST' : 'GET',
        credentials: 'same-origin',
        cache: 'no-store',
        signal: timeout.signal,
        headers,
      });
      if (!response.ok && response.status !== 401) throw new Error('Session check unavailable');
      const result = await response.json();
      if (signedOut || check < appliedRevision) return;
      appliedRevision = check;
      if (response.status === 401 || !result.authenticated) {
        signOut(result.reason);
      } else if (Number.isFinite(result.remaining_ms) && result.remaining_ms > 0) {
        deadline = Date.now() + result.remaining_ms;
        revealPage();
        scheduleDeadline();
      } else {
        signOut('inactive');
      }
    } catch {
      // If offline at the deadline, keep the old screen hidden and leave it.
      if (!signedOut && check >= appliedRevision && Date.now() >= deadline) signOut('inactive');
    } finally {
      window.clearTimeout(timeoutTimer);
    }
  }

  function verifySession() {
    if (signedOut) return;
    if (Date.now() >= deadline) concealPage();
    if (!activeCheck) activeCheck = syncSession(false).finally(() => { activeCheck = undefined; });
  }

  function ping() {
    pendingActivity = undefined;
    if (signedOut || document.hidden) return;
    const now = Date.now();
    if (now >= deadline) {
      verifySession();
      return;
    }
    const delay = now - lastInteraction;
    if (delay < 0 || delay > MAX_ACTIVITY_DELAY_MS) return;
    lastPing = now;
    syncSession(true, delay);
  }

  function recordInteraction(event) {
    if (!event.isTrusted || signedOut || document.hidden) return;
    lastInteraction = Date.now();
    if (pendingActivity !== undefined) return;
    const wait = ACTIVITY_INTERVAL_MS - (lastInteraction - lastPing);
    if (wait > 0) pendingActivity = window.setTimeout(ping, wait);
    else ping();
  }

  stay.addEventListener('click', event => {
    if (!event.isTrusted || signedOut) return;
    window.clearTimeout(pendingActivity);
    lastInteraction = Date.now();
    ping();
  });
  for (const event of ['pointerdown', 'pointermove', 'keydown', 'input', 'wheel', 'touchstart']) {
    document.addEventListener(event, recordInteraction, { capture: true, passive: true });
  }
  document.addEventListener('visibilitychange', () => { if (!document.hidden) verifySession(); });
  window.addEventListener('pagehide', event => { if (event.persisted) concealPage(); });
  window.addEventListener('pageshow', event => { if (event.persisted) verifySession(); });
  // Other tabs can share a sign-in. Read-only checks never renew inactivity.
  scheduleDeadline();
})();
