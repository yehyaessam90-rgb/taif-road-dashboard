/* Cloudflare Pages Function — runs on Cloudflare before the page is sent.
   - /?view=junctions, /?view=chainage → open to everyone (read-only single page)
   - the full dashboard         → needs the site password (or the owner's admin link)
   Only SHA-256 hashes are kept here; the password itself is never in the code. The browser keeps
   the accepted password / admin key in an HttpOnly cookie, so it is asked once per device. */
const PW_HASH = '395f650485cdc21971ba15bcb1e54042ad380910a7f5a4a42d2e1c78828b5ee5';
const ADMIN_HASH = 'bb132136cba17058787561571dffaa8bfe3d15bac2e1d651b5f0fb7f76dfd34b';
const COOKIE = 'trd_key';
const YEAR = 365 * 24 * 3600;

const sha = async s => [...new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(s)))].map(b => b.toString(16).padStart(2, '0')).join('');
const getCookie = (req, name) => { const m = (req.headers.get('Cookie') || '').match(new RegExp('(?:^|;\\s*)' + name + '=([^;]*)')); return m ? decodeURIComponent(m[1]) : null; };
const setCookie = v => `${COOKIE}=${encodeURIComponent(v)}; Path=/; Max-Age=${YEAR}; HttpOnly; Secure; SameSite=Lax`;
const valid = async v => !!v && [PW_HASH, ADMIN_HASH].includes(await sha(v));
const safeNext = n => (typeof n === 'string' && /^\/(?!\/)/.test(n)) ? n : '/';
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);

function loginPage(next, wrong) {
  const html = `<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Taif Road Sec-C — Sign in</title><meta name="robots" content="noindex"><link rel="icon" href="/assets/favicon.svg" type="image/svg+xml">
<style>
:root{--bg:#f3f5f4;--card:#fff;--text:#16201b;--muted:#5d6b64;--brand:#0f6b45;--border:#dfe5e2;--bad:#d23b3a}
@media (prefers-color-scheme:dark){:root{--bg:#0f1412;--card:#171e1b;--text:#e6ece9;--muted:#9aa8a1;--brand:#2fb36d;--border:#26302c;--bad:#e66767}}
*{box-sizing:border-box}body{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;background:var(--bg);color:var(--text);font:15px/1.5 system-ui,-apple-system,"Segoe UI",Roboto,Cairo,sans-serif;padding:16px}
.c{width:100%;max-width:400px;background:var(--card);border:1px solid var(--border);border-radius:16px;padding:28px 26px;box-shadow:0 12px 40px rgba(0,0,0,.08)}
.h{display:flex;gap:12px;align-items:center;margin-bottom:18px}.lg{width:44px;height:44px;border-radius:11px;background:var(--brand);display:grid;place-items:center;color:#fff;font-weight:700;flex:none}
h1{font-size:17px;margin:0}.s{color:var(--muted);font-size:13px}
label{display:block;font-weight:600;font-size:13px;margin:16px 0 6px}
input{width:100%;font:inherit;padding:11px 12px;border-radius:10px;border:1px solid var(--border);background:transparent;color:var(--text)}
input:focus{outline:2px solid var(--brand);outline-offset:1px}
button{width:100%;margin-top:14px;font:inherit;font-weight:700;padding:11px;border:0;border-radius:10px;background:var(--brand);color:#fff;cursor:pointer}
.e{color:var(--bad);font-size:13px;margin-top:8px}.ar{direction:rtl;text-align:right;color:var(--muted);font-size:13.5px;margin-top:4px}
a{color:var(--brand);font-weight:600}.f{margin-top:18px;padding-top:14px;border-top:1px solid var(--border);font-size:13px;color:var(--muted)}
</style></head><body><form class="c" method="post" action="/__login">
<div class="h"><div class="lg">TR</div><div><h1>Taif Road Sec-C — Project Controls</h1><div class="s">This part of the dashboard is private</div></div></div>
<div class="ar">هذه الصفحة محمية — أدخل كلمة السر</div>
<label for="pw">Password</label><input id="pw" name="pw" type="password" autocomplete="current-password" autofocus required>
<input type="hidden" name="next" value="${esc(next)}">
${wrong ? '<div class="e">Wrong password — كلمة السر غير صحيحة</div>' : ''}
<button type="submit">Open the dashboard</button>
<div class="f">Open without a password: <a href="/?view=junctions">Junctions</a> · <a href="/?view=chainage">Chainage 0.00 – 3.50</a></div>
</form></body></html>`;
  return new Response(html, { status: wrong ? 403 : 401, headers: { 'Content-Type': 'text/html; charset=utf-8', 'Cache-Control': 'no-store', 'X-Robots-Tag': 'noindex' } });
}

export async function onRequest(ctx) {
  const { request, next } = ctx;
  const url = new URL(request.url);
  const p = url.pathname;

  if (p === '/__login') {
    if (request.method !== 'POST') return Response.redirect(url.origin + '/', 303);
    const form = await request.formData();
    const pw = String(form.get('pw') || ''), to = safeNext(String(form.get('next') || '/'));
    if (!(await valid(pw))) return loginPage(to, true);
    return new Response(null, { status: 303, headers: { Location: to, 'Set-Cookie': setCookie(pw), 'Cache-Control': 'no-store' } });
  }
  if (p === '/__logout') return new Response(null, { status: 303, headers: { Location: '/?view=junctions', 'Set-Cookie': `${COOKIE}=; Path=/; Max-Age=0; HttpOnly; Secure; SameSite=Lax` } });

  // only the dashboard page itself is guarded (see _routes.json)
  if (p !== '/' && p !== '/index.html' && p !== '/index') return next();
  if (['junctions', 'chainage', 'ch035'].includes((url.searchParams.get('view') || '').toLowerCase())) {
    const r = await next(); const h = new Headers(r.headers); h.set('Cache-Control', 'no-store');
    return new Response(r.body, { status: r.status, headers: h });
  }
  // the owner's admin link unlocks the browser too
  const adm = url.searchParams.get('admin');
  if (adm && adm !== 'off' && await sha(adm) === ADMIN_HASH) {
    const r = await next(); const h = new Headers(r.headers); h.append('Set-Cookie', setCookie(adm)); h.set('Cache-Control', 'no-store');
    return new Response(r.body, { status: r.status, headers: h });
  }
  if (await valid(getCookie(request, COOKIE))) {
    const r = await next(); const h = new Headers(r.headers); h.set('Cache-Control', 'no-store');
    return new Response(r.body, { status: r.status, headers: h });
  }
  return loginPage(p + url.search, false);
}
