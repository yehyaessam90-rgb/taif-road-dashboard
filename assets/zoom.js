/* Zoom & pan for full-size pictures (daily junction photos, weekly report pictures).
   Any <img class="wk-full"> that appears on the page gets: mouse wheel / pinch zoom around the pointer,
   drag to pan, double-click (double-tap) to zoom in / back, buttons − 100% + Fit, full screen,
   keyboard + − 0. Nothing to set up: the image is wrapped when it is added to the page. */
(function () {
  'use strict';
  const MIN = 1, MAX = 8;

  function attach(img) {
    if (img.dataset.zoomed) return;
    img.dataset.zoomed = '1';
    const stage = document.createElement('div');
    stage.className = 'zm-stage';
    stage.tabIndex = 0;
    const bar = document.createElement('div');
    bar.className = 'zm-bar';
    bar.innerHTML = '<button data-z="out" title="Zoom out (−)">−</button><button data-z="pct" title="Back to fit (0)">100%</button><button data-z="in" title="Zoom in (+)">＋</button><button data-z="fit" title="Fit the picture">⤢ Fit</button><button data-z="full" title="Full screen">⛶</button><span class="zm-hint">wheel / pinch to zoom · drag to move · double-click</span>';
    img.parentNode.insertBefore(stage, img);
    stage.appendChild(img);
    stage.appendChild(bar);
    img.classList.add('zm-img');
    img.draggable = false;

    let s = 1, tx = 0, ty = 0;
    const apply = () => {
      // keep the picture inside the frame
      const r = stage.getBoundingClientRect(), w = img.offsetWidth * s, h = img.offsetHeight * s;
      const mx = Math.max(0, (w - r.width) / 2), my = Math.max(0, (h - r.height) / 2);
      tx = Math.min(mx, Math.max(-mx, tx)); ty = Math.min(my, Math.max(-my, ty));
      img.style.transform = `translate(${tx}px, ${ty}px) scale(${s})`;
      bar.querySelector('[data-z="pct"]').textContent = Math.round(s * 100) + '%';
      stage.classList.toggle('zm-on', s > 1.001);
    };
    // zoom to `ns`, keeping the point (cx, cy) of the frame still
    const zoomAt = (ns, cx, cy) => {
      ns = Math.min(MAX, Math.max(MIN, ns));
      const r = stage.getBoundingClientRect();
      const px = (cx ?? r.left + r.width / 2) - (r.left + r.width / 2), py = (cy ?? r.top + r.height / 2) - (r.top + r.height / 2);
      tx = px - (px - tx) * ns / s; ty = py - (py - ty) * ns / s; s = ns;
      if (s === 1) { tx = 0; ty = 0; }
      apply();
    };
    const reset = () => { s = 1; tx = 0; ty = 0; apply(); };

    stage.addEventListener('wheel', e => { e.preventDefault(); zoomAt(s * (e.deltaY < 0 ? 1.2 : 1 / 1.2), e.clientX, e.clientY); }, { passive: false });
    stage.addEventListener('dblclick', e => { if (e.target.closest('.zm-bar')) return; s > 1.001 ? reset() : zoomAt(2.5, e.clientX, e.clientY); });
    bar.addEventListener('click', e => {
      const z = (e.target.closest('button') || {}).dataset?.z; if (!z) return;
      e.stopPropagation();
      if (z === 'in') zoomAt(s * 1.4); else if (z === 'out') zoomAt(s / 1.4); else if (z === 'pct' || z === 'fit') reset();
      else if (z === 'full') { if (document.fullscreenElement) document.exitFullscreen(); else if (stage.requestFullscreen) stage.requestFullscreen(); }
    });
    document.addEventListener('fullscreenchange', () => { if (stage.isConnected) setTimeout(reset, 60); });
    stage.addEventListener('keydown', e => {
      if (e.key === '+' || e.key === '=') { zoomAt(s * 1.4); e.preventDefault(); }
      else if (e.key === '-' || e.key === '_') { zoomAt(s / 1.4); e.preventDefault(); }
      else if (e.key === '0') { reset(); e.preventDefault(); }
    });

    // drag (mouse) and pinch / pan (touch) with pointer events
    const pts = new Map(); let last = null, pinch = null, tap = 0;
    stage.addEventListener('pointerdown', e => {
      if (e.target.closest('.zm-bar')) return;
      stage.setPointerCapture(e.pointerId); pts.set(e.pointerId, { x: e.clientX, y: e.clientY });
      if (pts.size === 1) {
        last = { x: e.clientX, y: e.clientY };
        if (e.pointerType === 'touch') { const t = Date.now(); if (t - tap < 300) { s > 1.001 ? reset() : zoomAt(2.5, e.clientX, e.clientY); tap = 0; } else tap = t; }
      }
      if (pts.size === 2) { const [a, b] = [...pts.values()]; pinch = { d: Math.hypot(a.x - b.x, a.y - b.y), s }; }
    });
    stage.addEventListener('pointermove', e => {
      if (!pts.has(e.pointerId)) return;
      pts.set(e.pointerId, { x: e.clientX, y: e.clientY });
      if (pts.size === 2 && pinch) { const [a, b] = [...pts.values()]; zoomAt(pinch.s * Math.hypot(a.x - b.x, a.y - b.y) / pinch.d, (a.x + b.x) / 2, (a.y + b.y) / 2); return; }
      if (last && s > 1.001) { tx += e.clientX - last.x; ty += e.clientY - last.y; last = { x: e.clientX, y: e.clientY }; apply(); stage.classList.add('zm-drag'); }
    });
    const up = e => { pts.delete(e.pointerId); if (pts.size < 2) pinch = null; if (!pts.size) { last = null; stage.classList.remove('zm-drag'); } else { const p = [...pts.values()][0]; last = { x: p.x, y: p.y }; } };
    stage.addEventListener('pointerup', up); stage.addEventListener('pointercancel', up);
    img.addEventListener('load', reset);
    apply();
  }

  const scan = root => (root.querySelectorAll ? root.querySelectorAll('img.wk-full') : []).forEach(attach);
  new MutationObserver(ms => ms.forEach(m => m.addedNodes.forEach(n => { if (n.nodeType !== 1) return; if (n.matches && n.matches('img.wk-full')) attach(n); else scan(n); })))
    .observe(document.documentElement, { childList: true, subtree: true });
  document.addEventListener('DOMContentLoaded', () => scan(document));
  window.ZOOM = { attach };
})();
