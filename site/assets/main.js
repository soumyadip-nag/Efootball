// Fight Club — small site behaviour (no dependencies)

// ---- Config: edit here when registration opens ----
const CONFIG = {
  // Paste the Google Form link here once setup() has created it, e.g. "https://forms.gle/xxxx".
  // While empty, every Register button shows "Registration opening soon".
  registrationUrl: "https://forms.gle/phh9iAbvcWDDPFNa7",
};

// Mobile navigation toggle
const toggle = document.querySelector(".nav-toggle");
const nav = document.getElementById("site-nav");
if (toggle && nav) {
  const setOpen = (open) => {
    nav.classList.toggle("open", open);
    toggle.setAttribute("aria-expanded", String(open));
    toggle.textContent = open ? "Close" : "Menu";
  };
  toggle.addEventListener("click", () => setOpen(!nav.classList.contains("open")));
  // Close after choosing a link, on Escape, on tapping outside, or when the screen grows to desktop width
  nav.addEventListener("click", (e) => { if (e.target.closest("a")) setOpen(false); });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && nav.classList.contains("open")) { setOpen(false); toggle.focus(); }
  });
  document.addEventListener("click", (e) => {
    if (nav.classList.contains("open") && !nav.contains(e.target) && !toggle.contains(e.target)) setOpen(false);
  });
  window.matchMedia("(min-width: 761px)").addEventListener("change", (e) => { if (e.matches) setOpen(false); });
}

// Register buttons
document.querySelectorAll("[data-register]").forEach((btn) => {
  if (CONFIG.registrationUrl) {
    btn.href = CONFIG.registrationUrl;
    btn.textContent = "Register · ₹50";
    btn.target = "_blank";
    btn.removeAttribute("aria-disabled");
    btn.rel = "noopener";
  } else {
    btn.removeAttribute("href");
    btn.setAttribute("aria-disabled", "true");
    btn.textContent = "Registration opening soon";
  }
});

// Countdown to the next Saturday check-in (3:40 PM IST). Tournament runs until 5:40 PM.
const countdownEl = document.getElementById("countdown");
if (countdownEl) {
  const IST = 330 * 60000; // UTC+5:30 in ms

  function nextWindow(now) {
    const ist = new Date(now.getTime() + IST); // read UTC fields as IST wall clock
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

  function render() {
    const now = new Date();
    const { start, end } = nextWindow(now);
    if (now >= start && now < end) {
      countdownEl.innerHTML = "<strong>Matchday is live — check-in open / matches in progress.</strong>";
      return;
    }
    const diff = start - now;
    const d = Math.floor(diff / 86400000);
    const h = Math.floor((diff % 86400000) / 3600000);
    const m = Math.floor((diff % 3600000) / 60000);
    const dateStr = start.toLocaleDateString("en-IN", { weekday: "short", day: "numeric", month: "short", timeZone: "Asia/Kolkata" });
    countdownEl.innerHTML = `Next check-in <strong>${dateStr}, 3:40 PM IST</strong> <span class="clock">${d}D ${pad(h)}H ${pad(m)}M</span>`;
  }

  render();
  setInterval(render, 30000);
}

// Footer year
document.querySelectorAll("[data-year]").forEach((el) => (el.textContent = new Date().getFullYear()));
