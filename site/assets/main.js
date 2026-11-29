// Fight Club — site behaviour and motion (no dependencies)
document.documentElement.classList.add("js");

// ---- Config: edit here when registration opens ----
const CONFIG = {
  // Registration link (Google Form now; Razorpay later). While empty, Register buttons show "Registration opening soon".
  registrationUrl: "https://forms.gle/phh9iAbvcWDDPFNa7",
};

// Original "rules" lines that rotate under the hero title
const RULES = [
  "Check in by 3:55. No exceptions.",
  "Team strength 3250 or lower.",
  "No 0 GP tricks. Ever.",
  "Settle it on the pitch.",
  "Eight walk in. One walks out champion.",
  "Every Saturday. 4 PM sharp.",
];

const reduceMotion = window.matchMedia("(prefers-reduced-motion: reduce)").matches;
const IST = 330 * 60000; // UTC+5:30 in ms
const istNow = () => new Date(Date.now() + IST); // read UTC fields as IST wall clock

// ---------------------------------------------------------------- navigation
const toggle = document.querySelector(".nav-toggle");
const nav = document.getElementById("site-nav");
if (toggle && nav) {
  const setOpen = (open) => {
    nav.classList.toggle("open", open);
    toggle.setAttribute("aria-expanded", String(open));
    toggle.textContent = open ? "Close" : "Menu";
  };
  toggle.addEventListener("click", () => setOpen(!nav.classList.contains("open")));
  nav.addEventListener("click", (e) => { if (e.target.closest("a")) setOpen(false); });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && nav.classList.contains("open")) { setOpen(false); toggle.focus(); }
  });
  document.addEventListener("click", (e) => {
    if (nav.classList.contains("open") && !nav.contains(e.target) && !toggle.contains(e.target)) setOpen(false);
  });
  window.matchMedia("(min-width: 761px)").addEventListener("change", (e) => { if (e.matches) setOpen(false); });
}

// ---------------------------------------------------------------- register buttons
document.querySelectorAll("[data-register]").forEach((btn) => {
  if (CONFIG.registrationUrl) {
    btn.href = CONFIG.registrationUrl;
    btn.textContent = "Register · ₹50";
    btn.target = "_blank";
    btn.rel = "noopener";
    btn.removeAttribute("aria-disabled");
  } else {
    btn.removeAttribute("href");
    btn.setAttribute("aria-disabled", "true");
    btn.textContent = "Registration opening soon";
  }
});

// ---------------------------------------------------------------- header: scrolled state + progress bar
const header = document.querySelector(".site-header");
if (header) {
  const onScroll = () => {
    const max = document.documentElement.scrollHeight - window.innerHeight;
    header.style.setProperty("--progress", max > 0 ? Math.min(1, window.scrollY / max) : 0);
    header.classList.toggle("scrolled", window.scrollY > 10);
  };
  window.addEventListener("scroll", onScroll, { passive: true });
  onScroll();
}

// ---------------------------------------------------------------- hero title stagger
document.querySelectorAll(".hero-title .word").forEach((w, i) => w.style.setProperty("--i", i));

// ---------------------------------------------------------------- rotating rules
const ticker = document.querySelector(".rules-ticker");
if (ticker) {
  const no = ticker.querySelector(".rule-no");
  const text = ticker.querySelector(".rule-text");
  let idx = 0;
  const show = (i) => { no.textContent = `Rule #${i + 1}`; text.textContent = RULES[i]; };
  show(0);
  if (!reduceMotion) {
    setInterval(() => {
      ticker.classList.remove("in");
      ticker.classList.add("out");
      setTimeout(() => {
        idx = (idx + 1) % RULES.length;
        show(idx);
        ticker.classList.remove("out");
        void ticker.offsetWidth; // restart animation
        ticker.classList.add("in");
      }, 360);
    }, 3400);
  }
}

// ---------------------------------------------------------------- scoreboard count-up
document.querySelectorAll(".scoreboard > div").forEach((cell, i) => cell.style.setProperty("--i", i));
const fmt = (el, n) => {
  const prefix = el.dataset.prefix || "";
  if (el.dataset.format === "h:mm") return `${Math.floor(n / 60)}:${String(n % 60).padStart(2, "0")}`;
  return prefix + n;
};
document.querySelectorAll(".scoreboard .v[data-count]").forEach((el, i) => {
  const target = Number(el.dataset.count);
  if (reduceMotion) { el.textContent = fmt(el, target); return; }
  el.textContent = fmt(el, 0);
  const start = performance.now() + 650 + i * 100; // after the cell flips in
  const dur = 1300;
  el.classList.add("counting");
  const step = (t) => {
    const p = Math.min(1, Math.max(0, (t - start) / dur));
    const eased = 1 - Math.pow(1 - p, 3);
    el.textContent = fmt(el, Math.round(target * eased));
    if (p < 1) requestAnimationFrame(step); else el.classList.remove("counting");
  };
  requestAnimationFrame(step);
});

// ---------------------------------------------------------------- scroll reveal
const revealSelector = "h2, .section-intro, .card, .match, .col-title, .fixture, .notice, .small-note";
document.querySelectorAll("[data-reveal]").forEach((sec) => {
  sec.querySelectorAll(revealSelector).forEach((el, i) => {
    el.classList.add("reveal-item");
    el.style.setProperty("--i", Math.min(i, 12));
  });
});
const paperHeadings = document.querySelectorAll(".paper h2");
if ("IntersectionObserver" in window && !reduceMotion) {
  const io = new IntersectionObserver((entries) => {
    entries.forEach((e) => {
      if (e.isIntersecting) { e.target.classList.add("is-visible"); io.unobserve(e.target); }
    });
  }, { threshold: 0.15, rootMargin: "0px 0px -8% 0px" });
  document.querySelectorAll("[data-reveal]").forEach((el) => io.observe(el));
  paperHeadings.forEach((el) => io.observe(el));
} else {
  document.querySelectorAll("[data-reveal], .paper h2").forEach((el) => el.classList.add("is-visible"));
}

// ---------------------------------------------------------------- hero crest tilts toward the pointer
const crestImg = document.querySelector(".crest-img");
const heroEl = document.querySelector(".hero");
if (crestImg && heroEl && !reduceMotion && window.matchMedia("(pointer: fine)").matches) {
  heroEl.addEventListener("pointermove", (e) => {
    const r = crestImg.getBoundingClientRect();
    const dx = (e.clientX - (r.left + r.width / 2)) / window.innerWidth;
    const dy = (e.clientY - (r.top + r.height / 2)) / window.innerHeight;
    crestImg.style.setProperty("--ry", `${(dx * 24).toFixed(2)}deg`);
    crestImg.style.setProperty("--rx", `${(-dy * 18).toFixed(2)}deg`);
  });
  heroEl.addEventListener("pointerleave", () => {
    crestImg.style.setProperty("--ry", "0deg");
    crestImg.style.setProperty("--rx", "0deg");
  });
}

// ---------------------------------------------------------------- card spotlight follows the pointer
document.querySelectorAll(".card").forEach((card) => {
  card.addEventListener("pointermove", (e) => {
    const r = card.getBoundingClientRect();
    card.style.setProperty("--mx", `${e.clientX - r.left}px`);
    card.style.setProperty("--my", `${e.clientY - r.top}px`);
  });
});

// ---------------------------------------------------------------- live schedule (Saturdays, IST)
const fixtures = document.querySelectorAll(".fixture[data-start]");
function updateLive() {
  const ist = istNow();
  const isSat = ist.getUTCDay() === 6;
  const mins = ist.getUTCHours() * 60 + ist.getUTCMinutes();
  fixtures.forEach((row) => {
    const s = Number(row.dataset.start), e = Number(row.dataset.end);
    row.classList.toggle("live", isSat && mins >= s && mins < e);
    row.classList.toggle("past", isSat && mins >= e && mins < 1080); // reset after 6 PM
  });
}
if (fixtures.length) { updateLive(); setInterval(updateLive, 30000); }

// ---------------------------------------------------------------- countdown to Saturday 3:40 PM IST (ticks every second)
const countdownEl = document.getElementById("countdown");
if (countdownEl) {
  function nextWindow(now) {
    const ist = new Date(now.getTime() + IST);
    const start = new Date(Date.UTC(ist.getUTCFullYear(), ist.getUTCMonth(), ist.getUTCDate(), 15, 40));
    start.setUTCDate(start.getUTCDate() + ((6 - ist.getUTCDay() + 7) % 7));
    let end = new Date(start.getTime() + 120 * 60000);
    if (ist >= end) {
      start.setUTCDate(start.getUTCDate() + 7);
      end = new Date(start.getTime() + 120 * 60000);
    }
    return { start: new Date(start.getTime() - IST), end: new Date(end.getTime() - IST) };
  }
  const pad = (n) => String(n).padStart(2, "0");
  let lastSec = -1;
  function render() {
    const now = new Date();
    const { start, end } = nextWindow(now);
    if (now >= start && now < end) {
      countdownEl.innerHTML = "<strong>Matchday is live: check-in open / matches in progress.</strong>";
      return;
    }
    const diff = start - now;
    const d = Math.floor(diff / 86400000);
    const h = Math.floor((diff % 86400000) / 3600000);
    const m = Math.floor((diff % 3600000) / 60000);
    const s = Math.floor((diff % 60000) / 1000);
    const dateStr = start.toLocaleDateString("en-IN", { weekday: "short", day: "numeric", month: "short", timeZone: "Asia/Kolkata" });
    countdownEl.innerHTML = `Next check-in <strong>${dateStr}, 3:40 PM IST</strong> <span class="clock">${d}D ${pad(h)}H ${pad(m)}M <span class="sec${s !== lastSec && !reduceMotion ? " tick" : ""}">${pad(s)}S</span></span>`;
    lastSec = s;
  }
  render();
  setInterval(render, 1000);
}

// ---------------------------------------------------------------- footer year
document.querySelectorAll("[data-year]").forEach((el) => (el.textContent = new Date().getFullYear()));
