// Deterministic timeline helpers: every scene defines render(t) (seconds).
const clamp = (x, a = 0, b = 1) => Math.min(b, Math.max(a, x));
const ease = t => 1 - Math.pow(1 - t, 3);
const easeIO = t => (t < .5 ? 4 * t * t * t : 1 - Math.pow(-2 * t + 2, 3) / 2);
const prog =(t, t0, d) => ease(clamp((t - t0) / d));
const $ = s => document.querySelector(s);
const $$ = s => [...document.querySelectorAll(s)];
function show(el, t, t0, d = 0.5, dy = 24, t1 = Infinity, d1 = 0.4) {
  const pin = prog(t, t0, d), pout = t1 === Infinity ? 0 : prog(t, t1, d1);
  el.style.opacity = pin * (1 - pout);
  el.style.transform = `translateY(${(1 - pin) * dy - pout * dy * 0.5}px)`;
}
function typeText(el, full, t, t0, cps = 40) {
  const n = Math.floor(clamp((t - t0) * cps, 0, full.length));
  el.textContent = full.slice(0, n);
}
function seeded(seed) { let s = seed; return () => (s = (s * 16807) % 2147483647) / 2147483647; }
