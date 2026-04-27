/* ══════════════════════════════════════════════════════
   HOME.JS — Particles + Counter animations
   ══════════════════════════════════════════════════════ */

// ── Particle system ───────────────────────────────────
(function initParticles() {
  const canvas = document.getElementById('particles');
  if (!canvas) return;
  const ctx = canvas.getContext('2d');
  let W, H, particles = [], raf;

  function resize() {
    W = canvas.width  = window.innerWidth;
    H = canvas.height = window.innerHeight;
  }
  resize();
  window.addEventListener('resize', resize);

  function createParticle() {
    return {
      x: Math.random() * W,
      y: Math.random() * H,
      vx: (Math.random() - 0.5) * 0.4,
      vy: (Math.random() - 0.5) * 0.4,
      r:  Math.random() * 1.5 + 0.5,
      a:  Math.random() * 0.5 + 0.1,
      color: Math.random() > 0.7 ? '#FFD700' : '#2E6DA4',
    };
  }

  for (let i = 0; i < 120; i++) particles.push(createParticle());

  function draw() {
    ctx.clearRect(0, 0, W, H);

    // connections
    for (let i = 0; i < particles.length; i++) {
      for (let j = i + 1; j < particles.length; j++) {
        const dx = particles[i].x - particles[j].x;
        const dy = particles[i].y - particles[j].y;
        const d  = Math.sqrt(dx*dx + dy*dy);
        if (d < 120) {
          ctx.beginPath();
          ctx.strokeStyle = `rgba(46,109,164,${0.15 * (1 - d/120)})`;
          ctx.lineWidth = 0.5;
          ctx.moveTo(particles[i].x, particles[i].y);
          ctx.lineTo(particles[j].x, particles[j].y);
          ctx.stroke();
        }
      }
    }

    // dots
    particles.forEach(p => {
      ctx.beginPath();
      ctx.arc(p.x, p.y, p.r, 0, Math.PI * 2);
      ctx.fillStyle = p.color.replace(')', `,${p.a})`).replace('rgb', 'rgba').replace('#FFD700', `rgba(255,215,0,${p.a})`).replace('#2E6DA4', `rgba(46,109,164,${p.a})`);
      // Simpler:
      ctx.fillStyle = p.color + Math.round(p.a * 255).toString(16).padStart(2,'0');
      ctx.fill();

      p.x += p.vx; p.y += p.vy;
      if (p.x < 0 || p.x > W) p.vx *= -1;
      if (p.y < 0 || p.y > H) p.vy *= -1;
    });

    raf = requestAnimationFrame(draw);
  }
  draw();
})();


// ── Animated counters ─────────────────────────────────
function animateCounter(el, target, suffix, duration) {
  let start = null;
  function step(ts) {
    if (!start) start = ts;
    const pct = Math.min((ts - start) / duration, 1);
    const ease = 1 - Math.pow(1 - pct, 3);
    el.textContent = Math.floor(ease * target) + (pct >= 1 ? (suffix || '') : '');
    if (pct < 1) requestAnimationFrame(step);
  }
  requestAnimationFrame(step);
}

document.addEventListener('DOMContentLoaded', function() {
  const cards = document.querySelectorAll('.hs-card');
  if (!cards.length) return;

  const observer = new IntersectionObserver(entries => {
    entries.forEach(e => {
      if (e.isIntersecting) {
        const card   = e.target;
        const val    = parseInt(card.dataset.val);
        const suffix = card.dataset.suffix || '';
        const el     = card.querySelector('.hs-num');
        animateCounter(el, val, suffix, 1800);
        observer.unobserve(card);
      }
    });
  }, { threshold: 0.5 });

  cards.forEach(c => observer.observe(c));

  // Feature card stagger
  document.querySelectorAll('.feat-card').forEach((card, i) => {
    card.style.opacity = '0';
    card.style.transform = 'translateY(30px)';
    setTimeout(() => {
      card.style.transition = 'opacity 0.6s ease, transform 0.6s ease';
      card.style.opacity = '1';
      card.style.transform = 'none';
    }, 200 + i * 100);
  });
});

// Smooth scroll for anchor links
document.querySelectorAll('a[href^="#"]').forEach(a => {
  a.addEventListener('click', e => {
    const target = document.querySelector(a.getAttribute('href'));
    if (target) { e.preventDefault(); target.scrollIntoView({ behavior: 'smooth' }); }
  });
});