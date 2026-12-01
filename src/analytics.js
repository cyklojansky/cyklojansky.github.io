const GA_ID = 'G-9SV52MV2K7';
const KEY = 'cyklojansky-consent';
const MONTH = 30 * 24 * 60 * 60 * 1000;
const KEEP = { yes: 12 * MONTH, no: 6 * MONTH };

window.dataLayer = window.dataLayer || [];
function gtag() { dataLayer.push(arguments); }
gtag('consent', 'default', { analytics_storage: 'denied', ad_storage: 'denied', ad_user_data: 'denied', ad_personalization: 'denied' });

(() => {
  const bar = document.getElementById('consent');
  let loaded = false;

  function get() {
    try {
      const c = JSON.parse(localStorage.getItem(KEY));
      if (c && KEEP[c.v] && Date.now() - c.t < KEEP[c.v]) return c.v;
      localStorage.removeItem(KEY);
    } catch {}
    return null;
  }

  function set(v) {
    try { localStorage.setItem(KEY, JSON.stringify({ v, t: Date.now() })); } catch {}
  }

  function load() {
    gtag('consent', 'update', { analytics_storage: 'granted' });
    if (loaded) return;
    loaded = true;
    gtag('js', new Date());
    gtag('config', GA_ID);
    const s = document.createElement('script');
    s.async = true;
    s.src = 'https://www.googletagmanager.com/gtag/js?id=' + GA_ID;
    document.head.appendChild(s);
  }

  function clearCookies() {
    const host = location.hostname.split('.');
    const domains = [location.hostname];
    for (let i = 1; i < host.length - 1; i++) domains.push('.' + host.slice(i).join('.'));
    document.cookie.split(';').forEach(c => {
      const n = c.split('=')[0].trim();
      if (!n.startsWith('_ga')) return;
      document.cookie = n + '=; expires=Thu, 01 Jan 1970 00:00:00 GMT; path=/';
      domains.forEach(d => document.cookie = n + '=; expires=Thu, 01 Jan 1970 00:00:00 GMT; path=/; domain=' + d);
    });
  }

  function choose(v) {
    set(v);
    bar.hidden = true;
    if (v === 'yes') load();
    else {
      gtag('consent', 'update', { analytics_storage: 'denied' });
      clearCookies();
    }
  }

  document.getElementById('consent_yes').onclick = () => choose('yes');
  document.getElementById('consent_no').onclick = () => choose('no');
  document.getElementById('cookies').onclick = () => { bar.hidden = false; };

  const c = get();
  if (c === 'yes') load();
  else if (c !== 'no') bar.hidden = false;
})();
