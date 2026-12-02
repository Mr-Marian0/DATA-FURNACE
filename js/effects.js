/* ==========================================================================
   DataFurnace — Atmosphere
   Rising embers, scroll heat bar, reveal-on-scroll, number count-ups and
   toast notifications. Everything here is decorative and fails silently.
   ========================================================================== */
(function (root) {
  'use strict';
  const DF = (root.DF = root.DF || {});
  const reduceMotion = () => root.matchMedia && root.matchMedia('(prefers-reduced-motion: reduce)').matches;

  /* ---------- Embers ----------------------------------------------------- */
  const Embers = {
    running: false, canvas: null, ctx: null, parts: [], raf: 0, boost: 0,
    init(canvas) {
      try {
        this.canvas = canvas;
        this.ctx = canvas.getContext('2d');
        this.resize();
        root.addEventListener('resize', () => this.resize());
        document.addEventListener('visibilitychange', () => { if (document.hidden) this.stop(); else if (this.enabled) this.start(); });
      } catch (e) { /* decorative */ }
    },
    resize() {
      if (!this.canvas) return;
      const dpr = Math.min(2, root.devicePixelRatio || 1);
      this.w = root.innerWidth; this.h = root.innerHeight;
      this.canvas.width = this.w * dpr; this.canvas.height = this.h * dpr;
      this.ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    },
    spawn(burst) {
      const fromFurnace = burst && this.origin;
      return {
        x: fromFurnace ? this.origin.x + (Math.random() - 0.5) * 160 : Math.random() * this.w,
        y: fromFurnace ? this.origin.y : this.h + 10,
        r: 0.6 + Math.random() * 2.2,
        vy: (burst ? 1.6 : 0.35) + Math.random() * (burst ? 2.4 : 0.9),
        vx: (Math.random() - 0.5) * (burst ? 1.6 : 0.4),
        life: 0, max: 300 + Math.random() * 500, wob: Math.random() * Math.PI * 2,
        hue: 18 + Math.random() * 28
      };
    },
    burst(n = 60, el) {
      if (!this.running) return;
      if (el) { const r = el.getBoundingClientRect(); this.origin = { x: r.left + r.width / 2, y: r.top + r.height * 0.7 }; }
      for (let i = 0; i < n; i++) this.parts.push(this.spawn(true));
    },
    start() {
      if (this.running || !this.ctx || reduceMotion()) return;
      this.running = true;
      const target = () => Math.min(90, Math.floor((this.w * this.h) / 22000));
      const tick = () => {
        if (!this.running) return;
        const { ctx } = this;
        ctx.clearRect(0, 0, this.w, this.h);
        while (this.parts.length < target()) this.parts.push(this.spawn(false));
        // On the light theme, additive blending would wash the embers out, so paint them normally.
        ctx.globalCompositeOperation = 'source-over';
        for (let i = this.parts.length - 1; i >= 0; i--) {
          const p = this.parts[i];
          p.life++;
          p.wob += 0.03;
          p.x += p.vx + Math.sin(p.wob) * 0.35;
          p.y -= p.vy;
          const t = p.life / p.max;
          if (t >= 1 || p.y < -20) { this.parts.splice(i, 1); continue; }
          const a = Math.sin(Math.PI * Math.min(1, t * 1.2)) * 0.9;
          const g = ctx.createRadialGradient(p.x, p.y, 0, p.x, p.y, p.r * 4);
          g.addColorStop(0, `hsla(${p.hue + 15}, 100%, 60%, ${a * 0.75})`);
          g.addColorStop(0.4, `hsla(${p.hue}, 95%, 50%, ${a * 0.35})`);
          g.addColorStop(1, 'hsla(10, 100%, 40%, 0)');
          ctx.fillStyle = g;
          ctx.beginPath(); ctx.arc(p.x, p.y, p.r * 4, 0, Math.PI * 2); ctx.fill();
        }
        ctx.globalCompositeOperation = 'source-over';
        this.raf = requestAnimationFrame(tick);
      };
      this.raf = requestAnimationFrame(tick);
    },
    stop() {
      this.running = false;
      cancelAnimationFrame(this.raf);
      if (this.ctx) this.ctx.clearRect(0, 0, this.w, this.h);
    },
    enabled: true
  };

  /* ---------- Reveal on scroll ------------------------------------------- */
  let observer = null;
  function reveal(scope) {
    const els = (scope || document).querySelectorAll('.reveal:not(.in)');
    if (!('IntersectionObserver' in root) || reduceMotion()) { els.forEach((e) => e.classList.add('in')); return; }
    if (!observer) {
      observer = new IntersectionObserver((entries) => {
        for (const en of entries) if (en.isIntersecting) { en.target.classList.add('in'); observer.unobserve(en.target); }
      }, { threshold: 0.12, rootMargin: '0px 0px -40px 0px' });
    }
    els.forEach((e) => observer.observe(e));
  }

  /* ---------- Scroll heat bar -------------------------------------------- */
  function scrollHeat(el) {
    if (!el) return;
    let ticking = false;
    const update = () => {
      const max = document.documentElement.scrollHeight - root.innerHeight;
      el.style.transform = `scaleX(${max > 0 ? Math.min(1, root.scrollY / max) : 0})`;
      ticking = false;
    };
    root.addEventListener('scroll', () => { if (!ticking) { ticking = true; requestAnimationFrame(update); } }, { passive: true });
    update();
  }

  /* ---------- Count-up numbers ------------------------------------------- */
  function countUp(el, to, formatter, ms = 1100) {
    if (reduceMotion() || typeof to !== 'number' || !isFinite(to)) { el.textContent = formatter(to); return; }
    const start = performance.now();
    const step = (now) => {
      const t = Math.min(1, (now - start) / ms);
      const e = 1 - Math.pow(1 - t, 4);
      el.textContent = formatter(t >= 1 ? to : to * e);
      if (t < 1) requestAnimationFrame(step);
    };
    requestAnimationFrame(step);
  }

  /* ---------- Toasts ----------------------------------------------------- */
  function toast(title, message, kind = 'info', ms = 6000) {
    try {
      const box = document.getElementById('toasts');
      if (!box) return;
      const icon = kind === 'error' ? 'warn' : kind === 'ok' ? 'check' : 'flame';
      const t = document.createElement('div');
      t.className = `toast ${kind}`;
      t.setAttribute('role', kind === 'error' ? 'alert' : 'status');
      t.innerHTML = `<svg class="ic"><use href="#i-${icon}"/></svg><div><strong></strong><p></p></div><button type="button" aria-label="Dismiss"><svg class="ic"><use href="#i-close"/></svg></button>`;
      t.querySelector('strong').textContent = title;
      t.querySelector('p').textContent = message || '';
      const close = () => { t.classList.add('leaving'); setTimeout(() => t.remove(), 300); };
      t.querySelector('button').addEventListener('click', close);
      box.appendChild(t);
      while (box.children.length > 4) box.firstChild.remove();
      if (ms) setTimeout(close, ms);
    } catch (e) { /* last resort */ console.error(title, message); }
  }

  DF.Effects = { Embers, reveal, scrollHeat, countUp, toast, reduceMotion };
})(window);
