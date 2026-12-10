/* =====================================================
   SANKALP MARATHI MANDAL — SHARED JAVASCRIPT
   =====================================================
   ALL SITE DATA IS SERVED FROM EXCEL WORKBOOKS IN THIS
   REPO (converted from the original Google Sheets).
   To update content, edit the .xlsx files in /data —
   the site reads them directly in the browser (SheetJS):

     data/events.xlsx                 → ONE sheet for homepage event cards,
                                 Event Timeline page, AND the homepage
                                 "Book a Performance" teaser. "Event Type"
                                 column = Event or Performance. Event rows
                                 with a Type (previous/current/future) show
                                 as the 3 featured homepage cards; ALL Event
                                 rows show on the Timeline page (grouped by
                                 Year); Performance rows show in the
                                 homepage teaser. See README for full column
                                 list.
     data/testimonials.xlsx  → homepage Community Voices
     data/highlights.json    → homepage slider (AUTO — just
                               add photos to assets/images/highlights/)
     data/logo-variants.json → homepage Community Pride Wall (AUTO — just
                               add image files to
                               assets/images/branding/logo-variants/, any
                               filename works, no coding needed)
     data/sponsors.xlsx        → homepage Presenting Sponsors cards
     data/team.xlsx             → Our Team page
     data/shala-team.xlsx        → Marathi Shala team section
     data/faq.xlsx            → FAQs page
     data/shala-faq.xlsx               → Marathi Shala FAQs
     data/shala-calendar.xlsx → Shala Calendar page (Year, Month, Day, Title, Type, Time, Notes)
     data/forms.xlsx          → Forms & Sign-ups page (Title, Description, Link, Active, Order)
                                 — add a row to publish any Google Forms / Tally
                                 link on the site with zero coding. See README.
     data/showcase.xlsx       → Showcase page (Event, Title, Description, Category,
                                 YouTubeURL, ImageURL, DocumentURL, Active, Order) —
                                 fill in exactly one of YouTubeURL / ImageURL /
                                 DocumentURL per row (photos in assets/images/showcase/,
                                 PDFs in docs/showcase/). Rows sharing the same Event
                                 name are grouped under one heading (e.g. "Ganpati 2026
                                 — Aarti & Documents" vs "Ganpati 2026 — Competition") —
                                 leave Event blank for the default ungrouped section.
                                 Ordered by priority within and across groups.
     data/programs.xlsx       → Book a Performance page — the program menu
                                 (Title, Description, ImageURL, InstagramURL,
                                 PriceType [Free/Paid], PriceDetails, Active,
                                 Order). Logo/photo images live in
                                 assets/images/programs/.
     data/program-participants.xlsx → Participants for each program (Program,
                                 Name, Role, Order). "Program" must match a
                                 Title in data/programs.xlsx exactly — rows are
                                 grouped onto that program's card.

   Images live in assets/images/. Add new images there
   and reference them by relative path in the workbooks.

   join.html / sponsor.html / book-a-performance.html use native <form>
   submissions sent to Web3Forms (no Google Forms, no backend). Set
   CONFIG.WEB3FORMS_ACCESS_KEY below with a free key from
   https://web3forms.com for submissions to be delivered.
   ===================================================== */

const CONFIG = {
  EVENTS_DB: 'data/events.xlsx',
  TESTIMONIALS_CSV: 'data/testimonials.xlsx',
  HIGHLIGHTS_JSON: 'data/highlights.json',
  LOGO_VARIANTS_JSON: 'data/logo-variants.json',
  CULTURE_ICONS_JSON: 'data/culture-icons.json',
  MARQUEE_JSON: 'data/marquee.json',
  SPONSORS_DB: 'data/sponsors.xlsx',
  TEAM_CSV: 'data/team.xlsx',
  SHALA_TEAM_CSV: 'data/shala-team.xlsx',
  FAQS_CSV: 'data/faq.xlsx',
  SHALA_FAQS_CSV: 'data/shala-faq.xlsx',
  SHALA_GUIDELINES_PARENTS_CSV: 'data/shala-guidelines-parents.xlsx',
  SHALA_GUIDELINES_TEACHERS_CSV: 'data/shala-guidelines-teachers.xlsx',
  SHALA_ADMISSIONS_CSV: 'data/shala-admissions.xlsx',
  SHALA_EVENTS_DB: 'data/shala-events.xlsx',
  SHALA_CALENDAR_CSV: 'data/shala-calendar.xlsx',
  FORMS_CSV: 'data/forms.xlsx',
  SHOWCASE_CSV: 'data/showcase.xlsx',
  PROGRAMS_CSV: 'data/programs.xlsx',
  PROGRAM_PARTICIPANTS_CSV: 'data/program-participants.xlsx',

  SLIDER_INTERVAL: 4000,

  // FORM DELIVERY — no Google Forms. Join Us (join.html) and Become a
  // Sponsor (sponsor.html) submit via Web3Forms (a free, no-login email
  // relay for static sites). Get your key at https://web3forms.com —
  // enter your email, no account/password needed, a key arrives by email
  // instantly. Paste it below and both forms start working.
  WEB3FORMS_ACCESS_KEY: 'b5ba71b4-5c39-405f-9c67-1383a073f01f',

  // In addition to the Web3Forms email above, Join Us / Become a Sponsor
  // submissions are also logged as a row in a CSV in the repo (via the
  // admin Worker's public /api/submit endpoint), visible/removable from
  // the "Inquiries" tab in the admin panel — so the team has a record even
  // if an email gets lost. Best-effort only: if this fails, the form still
  // succeeds/fails based on Web3Forms alone.
  SUBMISSION_LOG_ENDPOINT: 'https://sankalp-admin.sankalpsj.workers.dev/api/submit',
};

/* =====================================================
   NAV — mobile toggle + active link
   ===================================================== */
function initNav() {
  const toggle = document.querySelector('.nav-toggle');
  const links = document.querySelector('.nav-links');
  if (toggle && links) {
    toggle.addEventListener('click', () => {
      const open = links.classList.toggle('open');
      toggle.setAttribute('aria-expanded', open);
    });
    links.querySelectorAll('a').forEach(a => a.addEventListener('click', () => links.classList.remove('open')));
  }
  const here = location.pathname.split('/').pop() || 'index.html';
  document.querySelectorAll('.nav-links a').forEach(a => {
    if (a.getAttribute('href') === here) a.classList.add('active');
  });
}

/* =====================================================
   ANNOUNCEMENT MARQUEE — homepage only, controlled from the admin panel
   (data/marquee.json: { active, text, link }). Hidden by default in the
   HTML; only shown here if active is true and text is non-empty, so an
   admin can flip it off between announcements with zero code changes.
   ===================================================== */
function initMarquee() {
  const banner = document.getElementById('marquee-banner');
  const track = document.getElementById('marquee-track');
  if (!banner || !track) return; // only present on index.html

  fetch(CONFIG.MARQUEE_JSON, { cache: 'no-store' })
    .then(res => res.ok ? res.json() : null)
    .then(cfg => {
      if (!cfg || !cfg.active || !cfg.text) return; // stays hidden (default state)
      track.innerHTML = '';
      // Repeated so the CSS marquee animation (translateX -50%) loops seamlessly.
      for (let i = 0; i < 6; i++) {
        const span = document.createElement('span');
        span.className = 'marquee-item';
        span.textContent = cfg.text;
        track.appendChild(span);
        const dot = document.createElement('span');
        dot.className = 'marquee-dot';
        track.appendChild(dot);
      }
      if (cfg.link) {
        banner.style.cursor = 'pointer';
        banner.addEventListener('click', () => { window.location.href = cfg.link; });
      }
      banner.style.display = '';
    })
    .catch(() => { /* no marquee.json yet, or a network hiccup — stays hidden */ });
}

/* =====================================================
   SCROLL REVEAL — gentle fade-up for sections
   ===================================================== */
function initReveal() {
  if (!('IntersectionObserver' in window)) return;
  const targets = document.querySelectorAll('.section-divider, .about-card, .info-card, .shala-highlight, .impact-slider-container, .partners-section, .doc-article');
  const io = new IntersectionObserver(entries => {
    entries.forEach(en => {
      if (en.isIntersecting) { en.target.classList.add('revealed'); io.unobserve(en.target); }
    });
  }, { threshold: 0.15 });
  targets.forEach(t => { t.classList.add('reveal'); io.observe(t); });
}

/* =====================================================
   BACK TO TOP
   ===================================================== */
function initBackToTop() {
  const btn = document.querySelector('.back-to-top');
  if (!btn) return;
  window.addEventListener('scroll', () => {
    btn.classList.toggle('visible', window.scrollY > 500);
  }, { passive: true });
  btn.addEventListener('click', () => window.scrollTo({ top: 0, behavior: 'smooth' }));
}

/* =====================================================
   HELPERS
   ===================================================== */
function viewFullSize(imageUrl) { window.open(imageUrl, '_blank'); }

function badgeText(t, label) {
  // Show the sheet's own wording (e.g. "Coming soon") when it isn't one of
  // the internal keywords, so the badge says what the admin typed.
  const l = (label || '').trim();
  if (l && !['previous', 'current', 'future'].includes(l.toLowerCase())) return l;
  return t === 'previous' ? 'Previous' : t === 'current' ? 'Upcoming' : 'Future';
}

function escapeHtml(s) {
  return String(s || '').replace(/[&<>"']/g, c => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[c]));
}

/* Warn when the site is opened as a file:// page — data cannot load without a server */
function fileProtocolNotice() {
  if (location.protocol !== 'file:') return false;
  const msg = `<div style="text-align:center;padding:32px;color:#92400e;background:#fffbeb;border:1px dashed #f59e0b;border-radius:12px;max-width:640px;margin:0 auto;">
    <p style="font-weight:700;margin-bottom:8px;">Data can't load when the page is opened directly as a file.</p>
    <p style="font-size:14px;line-height:1.6;">Double-click <strong>Start Local Preview.command</strong> in the site folder to view the site with data,<br>or visit the live site once it's on GitHub Pages.</p>
  </div>`;
  ['timeline-loading','events-grid','testimonials-container','team-container','shala-team-container','faq-container','shala-faq-container']
    .forEach(id => { const el = document.getElementById(id); if (el) el.innerHTML = msg; });
  return true;
}

/* Load an Excel workbook and return rows of the first sheet as objects */
function loadSheet(path, onDone, onError) {
  if (location.protocol === 'file:') return;
  // no-store: these .xlsx files are edited live via the admin panel, so a
  // stale browser-cached copy would silently hide brand-new/updated rows.
  fetch(path, { cache: 'no-store' })
    .then(r => { if (!r.ok) throw new Error(r.status); return r.arrayBuffer(); })
    .then(buf => {
      const wb = XLSX.read(buf, { type: 'array' });
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '' });
      onDone(rows.map(r => {
        const out = {};
        for (const k in r) out[String(k).trim()] = String(r[k]).trim();
        return out;
      }));
    })
    .catch(err => { console.error('Failed to load', path, err); if (onError) onError(err); });
}

const MONTH_NUM = { jan:1, feb:2, mar:3, apr:4, may:5, jun:6, jul:7, aug:8, sep:9, oct:10, nov:11, dec:12 };
function monthNum(m) { return MONTH_NUM[(m || '').slice(0,3).toLowerCase()] || 0; }

/* Derive previous/current/future from Year+Month vs today */
function deriveType(e) {
  const now = new Date();
  const y = parseInt(e.Year) || now.getFullYear();
  const m = monthNum(e.Month);
  const nowKey = now.getFullYear() * 100 + (now.getMonth() + 1);
  const evKey = y * 100 + m;
  if (evKey < nowKey) return 'previous';
  if (evKey === nowKey) return 'current';
  return 'future';
}

/* =====================================================
   EVENT MODAL
   ===================================================== */
let modalTriggerElement = null;
const FOCUSABLE_ELEMENTS = 'button, [href], input, select, textarea, [tabindex]:not([tabindex="-1"])';

function animateModalOpen(el) {
  const r = el.getBoundingClientRect();
  const ox = ((r.left + r.width / 2) / window.innerWidth) * 100;
  const oy = ((r.top + r.height / 2) / window.innerHeight) * 100;
  const mc = document.getElementById('modal-content');
  mc.style.transformOrigin = `${ox}% ${oy}%`;
  mc.classList.add('animating-in');
  setTimeout(() => mc.classList.remove('animating-in'), 400);
}

function openModal(e, clickedElement) {
  const modal = document.getElementById('modal');
  if (!modal) return;
  const flyer = (e.Flyer || e.ImageURL || '').trim();
  const media = document.getElementById('modal-media');
  modalTriggerElement = clickedElement;

  if (flyer) {
    media.innerHTML = `
      <div class="modal-media-container">
        <img src="${flyer}" alt="Event flyer for ${escapeHtml(e.Name)}" loading="eager">
        <button class="view-fullsize-btn" onclick="viewFullSize('${flyer}')" title="View Full Size" aria-label="View full size image">
          <svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" stroke="currentColor">
            <path stroke-linecap="round" stroke-linejoin="round" d="M21 21l-5.197-5.197m0 0A7.5 7.5 0 105.196 5.196a7.5 7.5 0 0010.607 10.607zM10.5 7.5v6m3-3h-6" />
          </svg>
        </button>
      </div>`;
    media.style.display = 'flex';
  } else {
    media.innerHTML = '';
    media.style.display = 'none';
  }

  document.getElementById('modal-title').innerText = e.Name || '';
  document.getElementById('modal-desc').innerText  = e.Description || e.Summary || '';
  document.getElementById('modal-meta').innerHTML  = `
    <div class="meta-item">
      <svg class="meta-icon" xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" stroke="currentColor">
        <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M8 7V3m8 4V3m-9 8h10M5 21h14a2 2 0 002-2V7a2 2 0 00-2-2H5a2 2 0 00-2 2v12a2 2 0 002 2z" />
      </svg>
      <span><strong>Date:</strong> ${escapeHtml(e.Month)} ${escapeHtml(e.Date || '')}${e.Date ? ',' : ''} ${escapeHtml(e.Year)}</span>
    </div>
    ${e.Time   ? `<div class="meta-item"><svg class="meta-icon" xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 8v4l3 3m6-3a9 9 0 11-18 0 9 9 0 0118 0z"/></svg><span><strong>Time:</strong> ${escapeHtml(e.Time)}</span></div>` : ''}
    ${e.Venue  ? `<div class="meta-item"><svg class="meta-icon" xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 21V5a2 2 0 00-2-2H7a2 2 0 00-2 2v16m14 0h2m-2 0h-5m-9 0H3m2 0h5M9 7h1m-1 4h1m4-4h1m-1 4h1m-5 10v-5a1 1 0 011-1h2a1 1 0 011 1v5m-4 0h4"/></svg><span><strong>Venue:</strong> ${escapeHtml(e.Venue)}${e.Location ? ', ' + escapeHtml(e.Location) : ''}</span></div>` : ''}
    ${e.Contact? `<div class="meta-item"><svg class="meta-icon" xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M3 8l7.89 5.26a2 2 0 002.22 0L21 8M5 19h14a2 2 0 002-2V7a2 2 0 00-2-2H5a2 2 0 00-2 2v10a2 2 0 002 2z"/></svg><span><strong>Contact:</strong> ${escapeHtml(e.Contact)}</span></div>` : ''}
  `;

  modal.classList.add('active');
  document.body.classList.add('modal-open');
  animateModalOpen(clickedElement);
  setTimeout(() => document.getElementById('modal-close-btn').focus(), 100);
  initFocusTrap();
}

function closeModal() {
  const modal = document.getElementById('modal');
  modal.style.opacity = '0';
  setTimeout(() => {
    modal.classList.remove('active');
    modal.style.opacity = '';
    document.body.classList.remove('modal-open');
    if (modalTriggerElement) { modalTriggerElement.focus(); modalTriggerElement = null; }
  }, 200);
}

function initFocusTrap() {
  const modal = document.getElementById('modal');
  const els   = modal.querySelectorAll(FOCUSABLE_ELEMENTS);
  const first = els[0], last = els[els.length - 1];
  modal.addEventListener('keydown', function(e) {
    if (e.key !== 'Tab') return;
    if (e.shiftKey) { if (document.activeElement === first) { last.focus();  e.preventDefault(); } }
    else            { if (document.activeElement === last)  { first.focus(); e.preventDefault(); } }
  });
}

document.addEventListener('keydown', e => {
  const modal = document.getElementById('modal');
  if (e.key === 'Escape' && modal?.classList.contains('active')) closeModal();
});

/* =====================================================
   EVENTS GRID (homepage)
   ===================================================== */
function ev3CardHtml(e, t, cssClass) {
  return `
    <article class="ev3-card ${cssClass}" tabindex="0" role="button" aria-label="View details for ${escapeHtml(e.Name)}">
      <div class="ev3-media">
        ${e.ImageURL ? `<img src="${e.ImageURL}" alt="${escapeHtml(e.Name)} event image" loading="lazy">` : ''}
        <div class="ev3-footer">
          <span class="ev3-footer-date">${escapeHtml(e.Month)} ${escapeHtml(e.Date || '')}${e.Date ? ',' : ''} ${escapeHtml(e.Year)}</span>
          <span class="event-badge badge-${t}">${escapeHtml(badgeText(t, e.Type))}</span>
        </div>
      </div>
      <div class="ev3-body">
        <div class="ev3-name">${escapeHtml(e.Name)}</div>
        ${e.Venue    ? `<div class="event-venue-info"><svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" stroke="currentColor" class="venue-icon location-building"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 21V5a2 2 0 00-2-2H7a2 2 0 00-2 2v16m14 0h2m-2 0h-5m-9 0H3m2 0h5M9 7h1m-1 4h1m4-4h1m-1 4h1m-5 10v-5a1 1 0 011-1h2a1 1 0 011 1v5m-4 0h4"/></svg><span>${escapeHtml(e.Venue)}</span></div>` : ''}
        ${e.Location ? `<div class="event-venue-info"><svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" stroke="currentColor" class="venue-icon venue-pin"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M17.657 16.657L13.414 20.9a1.998 1.998 0 01-2.827 0l-4.244-4.243a8 8 0 1111.314 0z"/><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M15 11a3 3 0 11-6 0 3 3 0 016 0z"/></svg><span>${escapeHtml(e.Location)}</span></div>` : ''}
        <p class="event-description">${escapeHtml(e.Summary || e.Description || '')}</p>
      </div>
    </article>`;
}

/* The admin panel's Type column is free text, so accept the badge labels
   people naturally type (Past / Upcoming / Coming soon) in any case, not
   just the internal previous/current/future keywords. */
const FEATURED_TYPE_ALIASES = {
  previous: 'previous', past: 'previous', prev: 'previous',
  current: 'current', upcoming: 'current', now: 'current',
  future: 'future', 'coming soon': 'future', soon: 'future', next: 'future'
};
function featuredType(t) {
  return FEATURED_TYPE_ALIASES[(t || '').trim().toLowerCase().replace(/\s+/g, ' ')] || null;
}

/* Tag the grid with how many cards it holds so the CSS can lay out 1 or 2
   cards centered and evenly sized instead of leaving empty grid slots. */
function setEv3Count(grid) {
  const n = grid.querySelectorAll('.ev3-card').length;
  grid.classList.remove('ev3-count-1', 'ev3-count-2', 'ev3-count-3');
  if (n >= 1 && n <= 3) grid.classList.add('ev3-count-' + n);
}

function loadEvents() {
  const grid = document.getElementById('events-grid');
  if (!grid) return;
  grid.innerHTML = '<div class="skeleton-card"></div><div class="skeleton-card"></div><div class="skeleton-card"></div>';

  loadSheet(CONFIG.EVENTS_DB, rows => {
      grid.innerHTML = '';
      const featured = rows.filter(e =>
        e.Name && e.Name.trim() &&
        (e['Event Type'] || 'Event').trim() !== 'Performance' &&
        e.Type && e.Type.trim()
      );

      const order = { previous: 0, current: 1, future: 2 };
      const areaClass = { previous: 'ev3-previous', current: 'ev3-upcoming', future: 'ev3-future' };
      featured
        .map(e => ({ e, t: featuredType(e.Type) }))
        .filter(x => x.t)
        .sort((a, b) => order[a.t] - order[b.t])
        .forEach(({ e, t }) => {
          const card = document.createElement('div');
          card.innerHTML = ev3CardHtml(e, t, areaClass[t]);
          const el = card.firstElementChild;
          el.addEventListener('click', function() { openModal(e, this); });
          el.addEventListener('keydown', function(ev) { if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); openModal(e, this); } });
          grid.appendChild(el);
        });
      setEv3Count(grid);
    },
    () => { grid.innerHTML = '<p style="text-align:center;color:var(--apple-gray);grid-column:1/-1;">Events could not be loaded right now.</p>'; }
  );
}

/* =====================================================
   SHALA ADMISSIONS BANNER (shala.html) — occasional announcement strip
   at the top of the page, right under the sub-nav. Admin-editable via
   data/shala-admissions.xlsx (Message/CTAText/CTALink columns) and only
   shown when a row's Active is Yes — same "hidden unless enabled" pattern
   as the homepage marquee, just Excel-driven instead of a JSON toggle so
   the Shala team can write it in the admin panel's table editor.
   ===================================================== */
function renderShalaAdmissions() {
  const el = document.getElementById('shala-admissions-banner');
  if (!el) return;

  loadSheet(CONFIG.SHALA_ADMISSIONS_CSV, rows => {
      const active = rows
        .filter(r => r.Message && r.Message.trim() && (r.Active || '').trim().toLowerCase() === 'yes')
        .sort((a, b) => (parseInt(a.Order) || 0) - (parseInt(b.Order) || 0))[0];
      if (!active) { el.style.display = 'none'; return; }

      el.innerHTML = `
        <h3><i class="fas fa-bell" style="color:#f59e0b;"></i> ${escapeHtml(active.Title || 'Announcement')}</h3>
        <p>${escapeHtml(active.Message)}</p>
        ${active.CTAText && active.CTALink
          ? `<a class="cta-button cta-primary" style="max-width:280px;" href="${escapeHtml(active.CTALink)}" rel="noopener">${escapeHtml(active.CTAText)}</a>`
          : ''}
      `;
      el.style.display = '';
    },
    () => { el.style.display = 'none'; }
  );
}

/* =====================================================
   SHALA EVENTS (shala.html) — own dedicated data/shala-events.xlsx sheet,
   fully independent from the main events database so the Shala team can
   manage it without touching data/events.xlsx. Reuses the exact homepage
   event card (ev3CardHtml) and click-to-open modal. Section hides itself
   entirely if no rows are present yet.
   ===================================================== */
function renderShalaEvents() {
  const grid = document.getElementById('shala-events-grid');
  const section = document.getElementById('shala-events');
  if (!grid || !section) return;

  loadSheet(CONFIG.SHALA_EVENTS_DB, rows => {
      const shalaEvents = rows.filter(e => e.Name && e.Name.trim());
      // Only current + future are shown here (same featured-card treatment
      // as the homepage), never "previous" — this section is meant to
      // highlight what's coming up, not a full history.
      const current = shalaEvents.find(e => (e.Type || '').trim().toLowerCase() === 'current');
      const future  = shalaEvents.find(e => (e.Type || '').trim().toLowerCase() === 'future');
      const toShow = [
        current && { e: current, t: 'current', cls: 'ev3-upcoming' },
        future  && { e: future,  t: 'future',  cls: 'ev3-future' },
      ].filter(Boolean);

      if (!toShow.length) { section.style.display = 'none'; return; }

      grid.innerHTML = '';
      toShow.forEach(({ e, t, cls }) => {
        const card = document.createElement('div');
        card.innerHTML = ev3CardHtml(e, t, cls);
        const el = card.firstElementChild;
        el.addEventListener('click', function() { openModal(e, this); });
        el.addEventListener('keydown', function(ev) { if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); openModal(e, this); } });
        grid.appendChild(el);
      });
      setEv3Count(grid);
    },
    () => { section.style.display = 'none'; }
  );
}

/* =====================================================
   PAGE SUB-NAV (shala.html) — pill anchor links under the page hero,
   scrolls to matching sections and highlights whichever one is currently
   in view via IntersectionObserver.
   ===================================================== */
function initSubnav() {
  const nav = document.querySelector('.subnav');
  if (!nav) return;
  const links = [...nav.querySelectorAll('a')];
  const sections = links
    .map(a => document.getElementById(a.getAttribute('href').slice(1)))
    .filter(Boolean);

  links.forEach(a => {
    a.addEventListener('click', e => {
      const target = document.getElementById(a.getAttribute('href').slice(1));
      if (!target) return;
      e.preventDefault();
      const navHeight = nav.getBoundingClientRect().height + document.querySelector('.site-nav').getBoundingClientRect().height + 16;
      const top = target.getBoundingClientRect().top + window.scrollY - navHeight;
      window.scrollTo({ top, behavior: 'smooth' });
    });
  });

  if (!sections.length) return;
  const observer = new IntersectionObserver(entries => {
    entries.forEach(entry => {
      if (!entry.isIntersecting) return;
      const id = entry.target.id;
      links.forEach(a => a.classList.toggle('active', a.getAttribute('href') === '#' + id));
    });
  }, { rootMargin: '-30% 0px -60% 0px' });
  sections.forEach(s => observer.observe(s));
}

/* =====================================================
   BOOK A PERFORMANCE — homepage teaser (Performance rows
   from the same unified data/events.xlsx sheet)
   ===================================================== */
function perfPromoCardHtml(p) {
  const isPaid = (p['Price Type'] || '').trim().toLowerCase() === 'paid';
  const details = (p['Price Details'] || '').trim();
  const badge = isPaid ? (details ? `Paid · ${escapeHtml(details)}` : 'Paid') : 'Free';
  const media = p.ImageURL && p.ImageURL.trim()
    ? `<img src="${p.ImageURL}" alt="${escapeHtml(p.Name)}" loading="lazy">`
    : `<i class="fas fa-music"></i>`;
  return `
    <div class="perf-promo-item">
      <div class="perf-promo-item-img">${media}</div>
      <div>
        <div class="perf-promo-item-title">${escapeHtml(p.Name)}</div>
        ${p.Description ? `<div class="perf-promo-item-desc">${escapeHtml(p.Description)}</div>` : ''}
        <span class="perf-promo-item-badge">${badge}</span>
      </div>
    </div>`;
}

function renderPerfPromo() {
  const grid = document.getElementById('perf-promo-grid');
  if (!grid) return;

  loadSheet(CONFIG.EVENTS_DB, rows => {
      const performances = rows.filter(e => e.Name && e.Name.trim() && (e['Event Type'] || '').trim() === 'Performance');
      if (!performances.length) { document.getElementById('perf-promo')?.remove(); return; }
      grid.innerHTML = performances.map(perfPromoCardHtml).join('');
    },
    () => { document.getElementById('perf-promo')?.remove(); }
  );
}

/* =====================================================
   EVENT TIMELINE (event-timeline.html)
   ===================================================== */
let timelineData = {};

function loadTimeline() {
  const timeline = document.getElementById('timeline');
  if (!timeline) return;
  const loading = document.getElementById('timeline-loading');

  loadSheet(CONFIG.EVENTS_DB, rows => {
      timelineData = {};
      rows.forEach(e => { if (!e.Name && e.Title) e.Name = e.Title; });
      rows
        .filter(e => e.Name && e.Name.trim() && (e['Event Type'] || 'Event').trim() !== 'Performance')
        .forEach(e => {
        const y = e.Year || 'Other';
        (timelineData[y] = timelineData[y] || []).push(e);
      });
      Object.values(timelineData).forEach(list => list.sort((a, b) => {
        const d = monthNum(a.Month) - monthNum(b.Month);
        return d !== 0 ? d : (parseInt(a.Date) || 0) - (parseInt(b.Date) || 0);
      }));

      const years = Object.keys(timelineData).sort((a, b) => b - a);
      const tabs = document.getElementById('yearSelector');
      const thisYear = String(new Date().getFullYear());
      const defaultYear = years.includes(thisYear) ? thisYear : years[0];

      tabs.innerHTML = years.map(y =>
        `<button type="button" class="year-tab${y === defaultYear ? ' active' : ''}" data-year="${escapeHtml(y)}" role="tab" aria-selected="${y === defaultYear}">${escapeHtml(y)}</button>`
      ).join('');
      tabs.querySelectorAll('.year-tab').forEach(btn => {
        btn.addEventListener('click', () => {
          if (btn.classList.contains('active')) return;
          tabs.querySelectorAll('.year-tab').forEach(b => { b.classList.remove('active'); b.setAttribute('aria-selected', 'false'); });
          btn.classList.add('active'); btn.setAttribute('aria-selected', 'true');
          renderTimelineYear(btn.dataset.year);
        });
      });

      if (loading) loading.style.display = 'none';
      tabs.style.display = 'flex';
      renderTimelineYear(defaultYear);
    },
    () => { if (loading) loading.textContent = 'Error loading events. Please try again.'; }
  );
}

function renderTimelineYear(year) {
  const timeline = document.getElementById('timeline');
  timeline.innerHTML = '';
  if (!year || !timelineData[year]) return;

  timelineData[year].forEach((e, i) => {
    const t = deriveType(e);
    const item = document.createElement('div');
    item.className = `timeline-item ${t}`;
    item.style.animationDelay = `${Math.min(i, 8) * 0.08}s`;
    item.innerHTML = `
      <div class="timeline-marker"></div>
      <div class="timeline-content" tabindex="0" role="button" aria-label="View details for ${escapeHtml(e.Name)}">
        <div class="month-label">${escapeHtml(e.Month)} ${escapeHtml(e.Year)}</div>
        ${e.ImageURL ? `<img class="timeline-event-image" src="${e.ImageURL}" alt="${escapeHtml(e.Name)}" loading="lazy">` : ''}
        <div class="timeline-event-title">${escapeHtml(e.Name)}</div>
        <div class="timeline-event-summary">${escapeHtml(e.Summary || e.Description || '')}</div>
      </div>`;
    const card = item.querySelector('.timeline-content');
    card.addEventListener('click', function() { openModal(e, this); });
    card.addEventListener('keydown', function(ev) { if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); openModal(e, this); } });
    timeline.appendChild(item);
  });
}

/* =====================================================
   TESTIMONIALS (homepage)
   ===================================================== */
function loadTestimonials() {
  const container = document.getElementById('testimonials-container');
  if (!container) return;
  loadSheet(CONFIG.TESTIMONIALS_CSV, rows => {
      container.innerHTML = '';
      const active = rows
        .filter(t => t.Active && t.Active.toUpperCase() === 'YES')
        .sort((a, b) => parseInt(a['Display Order'] || 0) - parseInt(b['Display Order'] || 0));
      active.forEach(t => {
        const card = document.createElement('div');
        card.className = 'testimonial-card';
        const showPic = t['Show Profile Picture']?.toUpperCase() === 'YES' && t['Profile Image URL'];
        card.innerHTML = `
          ${showPic ? `<div class="testimonial-profile"><img src="${t['Profile Image URL']}" alt="${escapeHtml(t.Name)}" loading="lazy" onerror="this.style.display='none'"><div class="testimonial-name">${escapeHtml(t.Name)}</div></div>` : `<div class="testimonial-name">${escapeHtml(t.Name)}</div>`}
          <p class="testimonial-text">"${escapeHtml(t.Testimonial)}"</p>`;
        container.appendChild(card);
      });
      if (!active.length) container.innerHTML = '<p style="text-align:center;color:var(--apple-gray);">No testimonials available at this time.</p>';
  });
}

/* =====================================================
   IMPACT SLIDER (homepage)
   ===================================================== */
let slides = [], currentSlideIndex = 0, slideInterval;

function loadImpactSlider() {
  if (!document.getElementById('slider')) return;
  if (location.protocol === 'file:') return;
  fetch(CONFIG.HIGHLIGHTS_JSON, { cache: 'no-store' })
    .then(r => { if (!r.ok) throw new Error(r.status); return r.json(); })
    .then(items => {
      slides = items.filter(s => s.photo);
      buildSlider();
      showSlide(0);
      startAutoSlide();
    })
    .catch(err => console.error('Failed to load highlights', err));
}

/* =====================================================
   CULTURE ICON RIBBON (homepage, right after the hero)
   Auto-loads from data/culture-icons.json, which GitHub Actions
   regenerates whenever a file is added to or removed from
   assets/images/culture-icons/. No coding needed — just drop an
   image in that folder (or use the admin panel) and it flows in
   automatically. Deliberately no captions under the icons.
   ===================================================== */
function renderCultureIconRibbon(isRetry) {
  const track = document.getElementById('icon-strip-track');
  if (!track) return;
  if (location.protocol === 'file:') return;
  fetch(CONFIG.CULTURE_ICONS_JSON, { cache: 'no-store' })
    .then(r => { if (!r.ok) throw new Error(r.status); return r.json(); })
    .then(items => {
      const srcs = items.map(i => i.src).filter(Boolean);
      if (!srcs.length) return;
      const doubled = [...srcs, ...srcs]; // duplicate so the marquee loops seamlessly
      track.innerHTML = doubled.map(src =>
        `<div class="icon-strip-item"><img src="${escapeHtml(src)}" alt="" loading="lazy"></div>`
      ).join('');
    })
    .catch(err => {
      console.error('Failed to load culture icons', err);
      // Flaky mobile connections occasionally drop this fetch — retry once
      // after a short delay instead of leaving the row permanently empty.
      if (!isRetry) setTimeout(() => renderCultureIconRibbon(true), 1500);
    });
}

/* =====================================================
   COMMUNITY PRIDE WALL (homepage)
   Auto-loads from data/logo-variants.json, which GitHub
   Actions regenerates whenever a file is added to or removed
   from assets/images/branding/logo-variants/. No coding
   needed — just drop an image in that folder and push (or
   upload it via GitHub's web UI) and it flows in automatically.
   ===================================================== */
function renderLogoPride() {
  const row1 = document.getElementById('pride-row-1');
  const row2 = document.getElementById('pride-row-2');
  if (!row1 || !row2) return;
  if (location.protocol === 'file:') return;
  fetch(CONFIG.LOGO_VARIANTS_JSON, { cache: 'no-store' })
    .then(r => { if (!r.ok) throw new Error(r.status); return r.json(); })
    .then(items => {
      const srcs = items.map(i => i.src).filter(Boolean);
      if (!srcs.length) return;
      const mid = Math.ceil(srcs.length / 2);
      fillPrideRow(row1, srcs.slice(0, mid));
      fillPrideRow(row2, srcs.length > mid ? srcs.slice(mid) : srcs.slice(0, mid));
    })
    .catch(err => console.error('Failed to load logo variants', err));
}

function fillPrideRow(el, srcs) {
  const doubled = [...srcs, ...srcs]; // duplicate so the marquee loops seamlessly
  el.innerHTML = doubled.map(src =>
    `<div class="pride-chip"><img src="${escapeHtml(src)}" alt="Community logo artwork" loading="lazy"></div>`
  ).join('');
}

function buildSlider() {
  const slider = document.getElementById('slider');
  const thumbs = document.getElementById('thumbs');
  slider.innerHTML = ''; thumbs.innerHTML = '';
  slides.forEach((s, i) => {
    const slide = document.createElement('div');
    slide.className = 'slide';
    slide.innerHTML = `<img class="bg-img" src="${s.photo}" alt="" loading="lazy"><img class="fg-img" src="${s.photo}" onclick="openPopup('${s.photo}')" alt="${escapeHtml(s.title || 'Highlight photo')}" loading="lazy">${s.title ? `<div class="slide-title">${escapeHtml(s.title)}</div>` : ''}`;
    slider.appendChild(slide);
    const thumb = document.createElement('div');
    thumb.className = 'thumbnail';
    thumb.innerHTML = `<img src="${s.photo}" alt="${escapeHtml(s.title || '')}" loading="lazy">`;
    thumb.onclick = () => showSlide(i);
    thumbs.appendChild(thumb);
  });
}

function showSlide(i) {
  document.querySelectorAll('.slide').forEach(s => s.classList.remove('active'));
  document.querySelectorAll('.thumbnail').forEach(t => t.classList.remove('active'));
  currentSlideIndex = i;
  document.querySelectorAll('.slide')[i]?.classList.add('active');
  document.querySelectorAll('.thumbnail')[i]?.classList.add('active');
}

function nextSlide() { showSlide((currentSlideIndex + 1) % slides.length); }
function prevSlide() { showSlide((currentSlideIndex - 1 + slides.length) % slides.length); }
function startAutoSlide() { if (slideInterval) clearInterval(slideInterval); slideInterval = setInterval(nextSlide, CONFIG.SLIDER_INTERVAL); }
function openPopup(src) { document.getElementById('popupImg').src = src; document.getElementById('popup').classList.add('active'); clearInterval(slideInterval); }
function closePopup() { document.getElementById('popup').classList.remove('active'); startAutoSlide(); }

/* =====================================================
   PRESENTING SPONSORS (homepage)
   Reads data/sponsors.xlsx (edited via the admin panel). Each sponsor's
   own brand color drives the card accent — see the CSS block above for
   how AccentColor is applied via a --accent custom property per card.
   ===================================================== */
function sponsorContactRow(iconClass, value, href) {
  if (!value) return '';
  const inner = href
    ? `<a href="${escapeHtml(href)}" target="_blank" rel="noopener">${escapeHtml(value)}</a>`
    : `<span>${escapeHtml(value)}</span>`;
  return `<div class="sponsor-contact-item"><i class="fas ${iconClass}"></i>${inner}</div>`;
}

function renderSponsors() {
  const grid = document.getElementById('sponsors-grid');
  if (!grid) return;
  loadSheet(CONFIG.SPONSORS_DB, rows => {
      const active = rows
        .filter(s => s.Name && (s.Active || '').toLowerCase() === 'yes')
        .sort((a, b) => (parseInt(a.DisplayOrder) || 0) - (parseInt(b.DisplayOrder) || 0));

      grid.innerHTML = active.map(s => {
        const accent = (s.AccentColor || '').trim();
        const style = accent ? ` style="--accent:${escapeHtml(accent)}"` : '';
        const avatar = s.AvatarURL
          ? `<img src="${escapeHtml(s.AvatarURL)}" alt="${escapeHtml(s.Name)}" loading="lazy" onerror="this.parentElement.innerHTML='<i class=\\'fas fa-user\\'></i>'">`
          : `<i class="fas fa-user"></i>`;
        const icon = (s.Icon || '').trim();
        // Middle badge: real business logo if one's set, otherwise fall back
        // to the small Font Awesome icon so the badge is never empty.
        const middleBadge = s.LogoURL
          ? `<img src="${escapeHtml(s.LogoURL)}" alt="${escapeHtml(s.BusinessName || s.Name)}" loading="lazy" onerror="this.parentElement.innerHTML='<i class=\\'fas fa-${escapeHtml(icon || 'star')}\\'></i>'">`
          : `<i class="fas fa-${escapeHtml(icon || 'star')}"></i>`;

        const websiteHref = s.Website ? (s.Website.startsWith('http') ? s.Website : `https://${s.Website}`) : '';
        const contactRows = [
          sponsorContactRow('fa-globe', s.Website, websiteHref),
          sponsorContactRow('fa-phone', s.Phone, s.Phone ? `tel:${s.Phone.replace(/[^\d+]/g, '')}` : ''),
          sponsorContactRow('fa-envelope', s.Email, s.Email ? `mailto:${s.Email}` : ''),
          sponsorContactRow('fa-at', s.SocialLabel, s.SocialURL || ''),
        ].join('');

        // Cap visible tags so a sponsor with a long tag list doesn't blow
        // out the card's height — show the first 5 plus a "+N more" chip.
        // Keeps this data-agnostic (no need to trim the admin's real data).
        const tagList = (s.Tags || '').split(',').map(t => t.trim()).filter(Boolean);
        const visibleTags = tagList.slice(0, 5);
        const extraTagCount = tagList.length - visibleTags.length;
        const tags = visibleTags.map(t => `<span class="sponsor-tag">${escapeHtml(t)}</span>`).join('')
          + (extraTagCount > 0 ? `<span class="sponsor-tag sponsor-tag-more">+${extraTagCount} more</span>` : '');

        const pills = [
          s.Category ? `<span class="sponsor-category">${escapeHtml(s.Category)}</span>` : '',
          s.Tier ? `<span class="sponsor-tier">${escapeHtml(s.Tier)}</span>` : '',
        ].join('');

        return `
          <div class="sponsor-card"${style}>
            <div class="sponsor-card-body">
              <div class="sponsor-card-head">
                <div class="sponsor-avatar">${avatar}</div>
                <div>
                  <div class="sponsor-name">${escapeHtml(s.Name)}${icon ? ` <i class="fas fa-${escapeHtml(icon)} sponsor-name-icon"></i>` : ''}</div>
                  ${s.Role ? `<div class="sponsor-role">${escapeHtml(s.Role)}</div>` : ''}
                </div>
              </div>
              <hr class="sponsor-divider">
              <div class="sponsor-brand-row">
                <div class="sponsor-icon-badge">${middleBadge}</div>
                <div>
                  ${s.BusinessName ? `<div class="sponsor-business-name">${escapeHtml(s.BusinessName)}</div>` : ''}
                  ${s.Tagline ? `<div class="sponsor-tagline">${escapeHtml(s.Tagline)}</div>` : ''}
                </div>
              </div>
              ${pills ? `<div class="sponsor-pills">${pills}</div>` : ''}
              ${s.Description ? `<p class="sponsor-description">${escapeHtml(s.Description)}</p>` : ''}
              ${tags ? `<div class="sponsor-tags">${tags}</div>` : ''}
              ${contactRows ? `<hr class="sponsor-contact-divider"><div class="sponsor-contact">${contactRows}</div>` : ''}
            </div>
          </div>`;
      }).join('');

      if (!active.length) grid.closest('.partners-section')?.style.setProperty('display', 'none');
  }, () => { grid.closest('.partners-section')?.style.setProperty('display', 'none'); });
}

/* =====================================================
   TEAM (our-team.html + marathi-shala.html)
   ===================================================== */

// URL-safe anchor id for a Group name, e.g. "Board Of Directors" -> "group-board-of-directors"
function groupSlug(g) {
  return 'group-' + g.toString().trim().toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/(^-+|-+$)/g, '');
}

// subnavId is optional: pass the id of an empty <nav class="subnav"> to get
// a pill for every distinct Group in the sheet, generated automatically —
// add/rename/remove a Group in the xlsx and the sub-nav follows with no
// code changes. Same pattern as shala.html's sub-nav, just built from data
// instead of hardcoded.
function renderTeamGrid(csv, containerId, subnavId) {
  const container = document.getElementById(containerId);
  if (!container) return;
  const subnav = subnavId ? document.getElementById(subnavId) : null;
  loadSheet(csv, rows => {
      const members = rows.filter(m => m.Name && m.Name.trim());
      // Group values sometimes carry stray whitespace (incl. non-breaking
      // spaces) from being pasted into the xlsx — normalize so "Teachers"
      // and " Teachers" don't split into two separate headings/pills.
      members.forEach(m => { m.Group = (m.Group || '').replace(/ /g, ' ').trim(); });
      const groups = [...new Set(members.map(m => m.Group))];

      container.innerHTML = groups.map(g => `
        <h2 class="timeline-year" id="${groupSlug(g)}" style="text-align:center;margin-top:40px;">${escapeHtml(g)}</h2>
        <div class="team-grid" style="padding-top:20px;padding-bottom:20px;">
          ${members.filter(m => m.Group === g).map(m => {
            const initials = m.Name.split(' ').map(w => w[0]).join('').slice(0, 2).toUpperCase();
            const avatar = m.Photo
              ? `<img class="team-avatar" src="${m.Photo}" alt="${escapeHtml(m.Name)}" loading="lazy" onerror="this.outerHTML='<div class=\\'team-avatar\\'>${initials}</div>'">`
              : `<div class="team-avatar">${initials}</div>`;
            return `
              <div class="team-card">
                ${avatar}
                <div class="team-name">${escapeHtml(m.Name)}</div>
                <div class="team-role">${escapeHtml(m.Position)}</div>
              </div>`;
          }).join('')}
        </div>`).join('');

      if (subnav) {
        if (groups.length > 1) {
          subnav.innerHTML = `<div class="subnav-inner">${groups.map(g => `<a href="#${groupSlug(g)}">${escapeHtml(g)}</a>`).join('')}</div>`;
          subnav.style.display = '';
          initSubnav();
        } else {
          subnav.style.display = 'none';
        }
      }
  });
}

/* =====================================================
   FORMS & SIGN-UPS (forms.html)
   Self-service list of external form links (Google Forms,
   Tally, etc.) — no coding required to add/remove one, just
   edit data/forms.xlsx. See README "Updating Forms & Sign-ups".
   ===================================================== */
function renderForms() {
  const container = document.getElementById('forms-container');
  if (!container) return;
  loadSheet(CONFIG.FORMS_CSV, rows => {
      const forms = rows
        .filter(f => f.Title && f.Title.trim() && f.Link && f.Link.trim())
        .filter(f => !f.Active || f.Active.toLowerCase() !== 'no')
        .sort((a, b) => parseInt(a.Order || 0) - parseInt(b.Order || 0));

      if (!forms.length) {
        container.innerHTML = `<p style="text-align:center;color:var(--apple-gray);max-width:500px;margin:0 auto;">No forms are open right now — check back soon!</p>`;
        return;
      }

      container.innerHTML = `<div class="info-cards">
        ${forms.map(f => `
          <div class="info-card">
            <div class="about-icon"><i class="fas fa-file-lines"></i></div>
            <h4>${escapeHtml(f.Title)}</h4>
            ${f.Description ? `<p>${escapeHtml(f.Description)}</p>` : ''}
            <p style="margin-top:14px;"><a href="${f.Link}" target="_blank" rel="noopener" style="color:var(--brand-gradient-start);font-weight:600;text-decoration:none;">Open Form <i class="fas fa-arrow-up-right-from-square" style="font-size:12px;"></i></a></p>
          </div>`).join('')}
      </div>`;
  });
}

/* =====================================================
   SHOWCASE (showcase.html)
   ===================================================== */
function extractYouTubeId(url) {
  if (!url) return null;
  const m = String(url).match(/(?:youtu\.be\/|youtube\.com\/(?:watch\?v=|embed\/|shorts\/|v\/))([A-Za-z0-9_-]{11})/);
  return m ? m[1] : null;
}

// Media type is derived automatically from which URL column is filled in
// data/showcase.xlsx — no separate "Type" column to keep in sync.
function showcaseType(v) {
  if (extractYouTubeId(v.YouTubeURL)) return { key: 'video', label: 'Video', icon: 'fa-play' };
  if (v.ImageURL && v.ImageURL.trim()) return { key: 'photo', label: 'Photo', icon: 'fa-image' };
  return { key: 'doc', label: 'Document', icon: 'fa-file-lines' };
}

function showcaseMediaHtml(v) {
  const videoId = extractYouTubeId(v.YouTubeURL);
  if (videoId) {
    return `<div class="showcase-media showcase-clickable-media" tabindex="0" role="button" aria-label="Play video: ${escapeHtml(v.Title)}" onclick="openVideoModal('${videoId}')" onkeydown="if(event.key==='Enter')openVideoModal('${videoId}')">
               <img src="https://img.youtube.com/vi/${videoId}/hqdefault.jpg" alt="${escapeHtml(v.Title)}" loading="lazy">
               <div class="showcase-hover-icon"><i class="fas fa-play"></i></div>
             </div>`;
  }
  if (v.ImageURL && v.ImageURL.trim()) {
    const safeTitle = escapeHtml(v.Title).replace(/'/g, "\\'");
    return `<div class="showcase-media showcase-clickable-media" tabindex="0" role="button" aria-label="View image: ${escapeHtml(v.Title)}" onclick="openShowcaseImage('${v.ImageURL}', '${safeTitle}')" onkeydown="if(event.key==='Enter')openShowcaseImage('${v.ImageURL}', '${safeTitle}')">
               <img src="${v.ImageURL}" alt="${escapeHtml(v.Title)}" loading="lazy">
               <div class="showcase-hover-icon"><i class="fas fa-expand"></i></div>
             </div>`;
  }
  // Document (PDF or other file) — opens in a new tab, no modal needed.
  const isPdf = /\.pdf(\?|$)/i.test(v.DocumentURL || '');
  return `<a class="showcase-media showcase-clickable-media" href="${v.DocumentURL}" target="_blank" rel="noopener" aria-label="Open document: ${escapeHtml(v.Title)}">
             <i class="fas ${isPdf ? 'fa-file-pdf' : 'fa-file-lines'}" style="font-size:48px;color:var(--brand-gradient-start);"></i>
             <div class="showcase-hover-icon"><i class="fas fa-arrow-up-right-from-square"></i></div>
           </a>`;
}

function showcaseCardHtml(v) {
  const t = showcaseType(v);
  return `
    <div class="showcase-card type-${t.key}">
      ${showcaseMediaHtml(v)}
      <div class="showcase-body">
        <span class="showcase-type-badge"><i class="fas ${t.icon}"></i>${t.label}</span>
        ${v.Category ? `<div class="showcase-meta">${escapeHtml(v.Category)}</div>` : ''}
        <div class="showcase-title">${escapeHtml(v.Title)}</div>
        ${v.Description ? `<p class="showcase-desc">${escapeHtml(v.Description)}</p>` : ''}
      </div>
    </div>`;
}

function renderShowcase() {
  const container = document.getElementById('showcase-grid');
  if (!container) return;
  loadSheet(CONFIG.SHOWCASE_CSV, rows => {
      const items = rows
        .filter(v => v.Title && v.Title.trim() && (extractYouTubeId(v.YouTubeURL) || (v.ImageURL && v.ImageURL.trim()) || (v.DocumentURL && v.DocumentURL.trim())))
        .filter(v => !v.Active || v.Active.toLowerCase() !== 'no')
        .sort((a, b) => parseInt(a.Order || 0) - parseInt(b.Order || 0));

      if (!items.length) {
        container.innerHTML = `<p style="text-align:center;color:var(--apple-gray);">Nothing to show yet — check back soon!</p>`;
        return;
      }

      // Group by Event (blank Event = ungrouped, no heading). Groups appear in
      // the order their first (lowest-Order) item shows up, same pattern as
      // the FAQ page's category grouping.
      const groups = [...new Set(items.map(v => (v.Event || '').trim()))];
      container.innerHTML = groups.map(g => `
        ${g ? `<h2 class="timeline-year" style="text-align:center;margin:40px 0 20px;">${escapeHtml(g)}</h2>` : ''}
        <div class="showcase-grid">
          ${items.filter(v => (v.Event || '').trim() === g).map(showcaseCardHtml).join('')}
        </div>`).join('');
  });
}

function openVideoModal(videoId) {
  const modal = document.getElementById('video-modal');
  const frame = document.getElementById('video-modal-frame');
  if (!modal || !frame || !videoId) return;
  frame.src = `https://www.youtube.com/embed/${videoId}?autoplay=1&rel=0`;
  modal.classList.add('active');
  document.body.classList.add('modal-open');
}

function closeVideoModal() {
  const modal = document.getElementById('video-modal');
  const frame = document.getElementById('video-modal-frame');
  if (!modal || !frame) return;
  modal.classList.remove('active');
  frame.src = '';
  document.body.classList.remove('modal-open');
}

function openShowcaseImage(src, alt) {
  const popup = document.getElementById('showcase-popup');
  const img = document.getElementById('showcase-popup-img');
  if (!popup || !img || !src) return;
  img.src = src;
  img.alt = alt || 'Showcase image';
  popup.classList.add('active');
}

function closeShowcaseImage() {
  const popup = document.getElementById('showcase-popup');
  if (!popup) return;
  popup.classList.remove('active');
}

/* =====================================================
   BOOK A PERFORMANCE (book-a-performance.html)
   Program menu (data/programs.xlsx) + participants
   (data/program-participants.xlsx, grouped by matching
   "Program" == programs.xlsx "Title") + a Web3Forms request
   form ("Request This Program" pre-selects the dropdown and
   scrolls down to it).
   ===================================================== */
function programPriceBadgeHtml(p) {
  const isPaid = (p.PriceType || '').trim().toLowerCase() === 'paid';
  const details = (p.PriceDetails || '').trim();
  const label = isPaid ? (details ? `Paid · ${escapeHtml(details)}` : 'Paid') : 'Free';
  return `<span class="program-price-badge ${isPaid ? 'paid' : 'free'}">${label}</span>`;
}

function programCardHtml(p, participants) {
  const media = p.ImageURL && p.ImageURL.trim()
    ? `<img src="${p.ImageURL}" alt="${escapeHtml(p.Title)}" loading="lazy">`
    : `<i class="fas fa-music"></i>`;
  const safeTitle = String(p.Title || '').replace(/\\/g, '\\\\').replace(/'/g, "\\'");

  return `
    <div class="program-card">
      <div class="program-media">${media}</div>
      <div class="program-body">
        <div class="program-title-row">
          <div class="program-title">${escapeHtml(p.Title)}</div>
          ${programPriceBadgeHtml(p)}
        </div>
        ${p.InstagramURL && p.InstagramURL.trim() ? `<a class="program-insta-link" href="${p.InstagramURL}" target="_blank" rel="noopener"><i class="fa-brands fa-instagram"></i> View on Instagram</a>` : ''}
        ${p.Description ? `<p class="program-desc">${escapeHtml(p.Description)}</p>` : ''}
        ${participants.length ? `
        <div class="program-participants">
          <div class="program-participants-label">Participants</div>
          <ul>
            ${participants.map(pr => `<li><span class="program-participant-name">${escapeHtml(pr.Name)}</span>${pr.Role ? `<span class="program-participant-role">${escapeHtml(pr.Role)}</span>` : ''}</li>`).join('')}
          </ul>
        </div>` : ''}
        <button type="button" class="cta-button cta-secondary program-request-btn" onclick="selectProgramForRequest('${safeTitle}')">Request This Program</button>
      </div>
    </div>`;
}

function selectProgramForRequest(title) {
  const select = document.getElementById('programSelect');
  if (select) select.value = title;
  document.getElementById('performance-request-section')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
}

function renderPrograms() {
  const grid = document.getElementById('program-grid');
  const select = document.getElementById('programSelect');
  if (!grid && !select) return;

  loadSheet(CONFIG.PROGRAMS_CSV, programs => {
      const active = programs
        .filter(p => p.Title && p.Title.trim())
        .filter(p => !p.Active || p.Active.toLowerCase() !== 'no')
        .sort((a, b) => parseInt(a.Order || 0) - parseInt(b.Order || 0));

      if (select) {
        select.innerHTML = '<option value="" disabled selected>Choose a program…</option>'
          + active.map(p => `<option value="${escapeHtml(p.Title)}">${escapeHtml(p.Title)}</option>`).join('');
      }

      if (!grid) return;

      if (!active.length) {
        grid.innerHTML = `<p style="text-align:center;color:var(--apple-gray);padding:40px 24px;">No programs are listed yet — check back soon!</p>`;
        return;
      }

      const buildGrid = participantRows => {
        const byProgram = title => participantRows
          .filter(pr => pr.Name && pr.Name.trim() && pr.Program === title)
          .sort((a, b) => parseInt(a.Order || 0) - parseInt(b.Order || 0));
        grid.innerHTML = `<div class="program-grid">${active.map(p => programCardHtml(p, byProgram(p.Title))).join('')}</div>`;
      };

      loadSheet(CONFIG.PROGRAM_PARTICIPANTS_CSV, buildGrid, () => buildGrid([]));
  }, () => {
      if (grid) grid.innerHTML = `<p style="text-align:center;color:var(--apple-gray);padding:40px 24px;">Programs could not be loaded right now.</p>`;
      if (select) select.innerHTML = '<option value="" disabled selected>Could not load programs</option>';
  });
}

/* =====================================================
   SHALA CALENDAR (calendar.html)
   ===================================================== */
const CALENDAR_TYPE_COLORS = {
  class: '#764ba2',
  event: '#E36C18',
  holiday: '#B5171D',
  exam: '#10b981'
};
const CALENDAR_TYPE_LABELS = { class: 'Class', event: 'Event', holiday: 'Holiday', exam: 'Exam' };
const CALENDAR_DEFAULT_COLOR = '#6b7280';
const CALENDAR_MONTH_NAMES = ['January','February','March','April','May','June','July','August','September','October','November','December'];

let calendarEntries = [];
let calendarViewYear = null;
let calendarViewMonth = null; // 0-indexed
let calendarSelectedKey = null;

function calendarColorFor(type) {
  return CALENDAR_TYPE_COLORS[(type || '').toLowerCase()] || CALENDAR_DEFAULT_COLOR;
}

function loadShalaCalendar() {
  if (!document.getElementById('calGrid')) return;
  loadSheet(CONFIG.SHALA_CALENDAR_CSV, rows => {
    calendarEntries = rows
      .map(r => {
        const year = parseInt(r.Year);
        const month = monthNum(r.Month); // 1-12
        const day = parseInt(r.Day);
        return { year, month, day, title: r.Title, type: r.Type, time: r.Time, notes: r.Notes };
      })
      .filter(e => e.title && e.year && e.month && e.day);

    buildCalendarLegend();

    const now = new Date();
    let vy = now.getFullYear(), vm = now.getMonth();
    const hasEntries = (y, m) => calendarEntries.some(e => e.year === y && e.month === m + 1);
    if (!hasEntries(vy, vm)) {
      let found = false;
      for (let i = 1; i <= 24 && !found; i++) {
        let ty = vy, tm = vm + i;
        ty += Math.floor(tm / 12); tm = ((tm % 12) + 12) % 12;
        if (hasEntries(ty, tm)) { vy = ty; vm = tm; found = true; }
      }
      if (!found) {
        for (let i = 1; i <= 24 && !found; i++) {
          let ty = vy, tm = vm - i;
          ty += Math.floor(tm / 12); tm = ((tm % 12) + 12) % 12;
          if (hasEntries(ty, tm)) { vy = ty; vm = tm; found = true; }
        }
      }
    }
    calendarViewYear = vy; calendarViewMonth = vm;
    renderCalendarMonth();
  }, () => {
    const grid = document.getElementById('calGrid');
    if (grid) grid.innerHTML = '<p style="grid-column:1/-1;text-align:center;color:var(--apple-gray);">Calendar could not be loaded right now.</p>';
  });

  document.getElementById('calPrev')?.addEventListener('click', () => shiftCalendarMonth(-1));
  document.getElementById('calNext')?.addEventListener('click', () => shiftCalendarMonth(1));
}

function shiftCalendarMonth(delta) {
  calendarViewMonth += delta;
  calendarViewYear += Math.floor(calendarViewMonth / 12);
  calendarViewMonth = ((calendarViewMonth % 12) + 12) % 12;
  calendarSelectedKey = null;
  renderCalendarMonth();
}

function buildCalendarLegend() {
  const legend = document.getElementById('calLegend');
  if (!legend) return;
  legend.innerHTML = Object.keys(CALENDAR_TYPE_LABELS).map(t => `
    <div class="calendar-legend-item">
      <span class="calendar-legend-dot" style="background:${CALENDAR_TYPE_COLORS[t]}"></span>
      <span>${CALENDAR_TYPE_LABELS[t]}</span>
    </div>`).join('');
}

function renderCalendarMonth() {
  const label = document.getElementById('calMonthLabel');
  const grid = document.getElementById('calGrid');
  if (!label || !grid) return;
  label.textContent = `${CALENDAR_MONTH_NAMES[calendarViewMonth]} ${calendarViewYear}`;

  const monthEntries = calendarEntries.filter(e => e.year === calendarViewYear && e.month === calendarViewMonth + 1);
  const firstWeekday = new Date(calendarViewYear, calendarViewMonth, 1).getDay();
  const daysInMonth = new Date(calendarViewYear, calendarViewMonth + 1, 0).getDate();
  const totalCells = Math.ceil((firstWeekday + daysInMonth) / 7) * 7;

  const today = new Date();
  const todayKey = `${today.getFullYear()}-${today.getMonth() + 1}-${today.getDate()}`;

  let html = '';
  for (let i = 0; i < totalCells; i++) {
    const dayNum = i - firstWeekday + 1;
    let cellDate, inMonth;
    if (dayNum < 1) {
      cellDate = new Date(calendarViewYear, calendarViewMonth, dayNum);
      inMonth = false;
    } else if (dayNum > daysInMonth) {
      cellDate = new Date(calendarViewYear, calendarViewMonth, dayNum);
      inMonth = false;
    } else {
      cellDate = new Date(calendarViewYear, calendarViewMonth, dayNum);
      inMonth = true;
    }
    const y = cellDate.getFullYear(), m = cellDate.getMonth() + 1, d = cellDate.getDate();
    const key = `${y}-${m}-${d}`;
    const dayEntries = inMonth ? monthEntries.filter(e => e.day === d) : [];
    const classes = ['calendar-day'];
    if (!inMonth) classes.push('other-month');
    if (key === todayKey) classes.push('today');
    if (dayEntries.length) classes.push('has-events');
    if (key === calendarSelectedKey) classes.push('selected');

    const shown = dayEntries.slice(0, 2);
    const extra = dayEntries.length - shown.length;
    const chips = shown.map(e => `<div class="calendar-chip" style="background:${calendarColorFor(e.type)}">${escapeHtml(e.title)}</div>`).join('')
      + (extra > 0 ? `<div class="calendar-chip-more">+${extra} more</div>` : '');
    const dots = dayEntries.slice(0, 4).map(e => `<span class="calendar-day-dot" style="background:${calendarColorFor(e.type)}"></span>`).join('');

    html += `<div class="${classes.join(' ')}" data-key="${key}">
      <div class="calendar-day-num">${d}</div>
      <div class="calendar-day-chips">${chips}</div>
      <div class="calendar-day-dots">${dots}</div>
    </div>`;
  }
  grid.innerHTML = html;

  grid.querySelectorAll('.calendar-day.has-events').forEach(cell => {
    cell.addEventListener('click', () => {
      calendarSelectedKey = calendarSelectedKey === cell.dataset.key ? null : cell.dataset.key;
      renderCalendarMonth();
    });
  });

  renderCalendarAgenda(monthEntries);
}

function renderCalendarAgenda(monthEntries) {
  const title = document.getElementById('calAgendaTitle');
  const list = document.getElementById('calAgendaList');
  if (!title || !list) return;

  if (calendarSelectedKey) {
    const [y, m, d] = calendarSelectedKey.split('-').map(Number);
    const entries = monthEntries.filter(e => e.day === d);
    const dateLabel = new Date(y, m - 1, d).toLocaleDateString(undefined, { weekday: 'long', month: 'long', day: 'numeric' });
    title.textContent = dateLabel;
    list.innerHTML = entries.length ? entries.map(calendarAgendaItem).join('') : '<p class="calendar-agenda-empty">Nothing scheduled.</p>';
    return;
  }

  title.textContent = `${CALENDAR_MONTH_NAMES[calendarViewMonth]} at a glance`;
  const sorted = [...monthEntries].sort((a, b) => a.day - b.day);
  list.innerHTML = sorted.length
    ? sorted.map(e => calendarAgendaItem(e, true)).join('')
    : '<p class="calendar-agenda-empty">No classes or events scheduled this month yet.</p>';
}

function calendarAgendaItem(e, showDate) {
  const dateStr = showDate ? `${CALENDAR_MONTH_NAMES[e.month - 1].slice(0, 3)} ${e.day}` : '';
  const meta = [e.time, e.notes].filter(Boolean).join(' · ');
  return `<div class="calendar-agenda-item">
    <span class="calendar-agenda-dot" style="background:${calendarColorFor(e.type)}"></span>
    <div>
      ${dateStr ? `<div class="calendar-agenda-date">${escapeHtml(dateStr)}</div>` : ''}
      <div class="calendar-agenda-name">${escapeHtml(e.title)}</div>
      ${meta ? `<div class="calendar-agenda-meta">${escapeHtml(meta)}</div>` : ''}
    </div>
  </div>`;
}

/* =====================================================
   WEB3FORMS SUBMISSION (join.html + sponsor.html)
   No Google Forms — forms POST via fetch() to Web3Forms,
   a free no-login email relay. Set CONFIG.WEB3FORMS_ACCESS_KEY
   (get one free at https://web3forms.com) for delivery to work.
   ===================================================== */
// Form field names -> the columns the admin panel's "Inquiries" tab expects
// for each form (see SUBMISSION_LOGS in admin-worker/src/index.js). Only
// Join Us / Become a Sponsor are logged this way — Book a Performance's
// request form isn't.
const SUBMISSION_LOG_FORMS = {
  joinForm: { key: 'join', fields: ['Full Name', 'Email', 'Phone', 'Family or Kids', 'Message'], multi: { 'Interested In': 'Interested In' } },
  sponsorForm: { key: 'sponsor', fields: ['Organization Name', 'Contact Person', 'Email', 'Phone', 'Sponsorship Interest', 'Message'] },
};

// Best-effort copy of a submission into the admin panel's CSV-backed
// "Inquiries" list, alongside the Web3Forms email above. Never blocks or
// affects the form's own success/error UI — if this silently fails, the
// email path (already validated) is still the source of truth.
function logSubmissionForReview(form, formId) {
  const cfg = SUBMISSION_LOG_FORMS[formId];
  if (!cfg || !CONFIG.SUBMISSION_LOG_ENDPOINT) return;
  const fd = new FormData(form);
  const payload = { form: cfg.key, botcheck: !!fd.get('botcheck') };
  cfg.fields.forEach(name => { payload[name] = fd.get(name) || ''; });
  if (cfg.multi) {
    Object.entries(cfg.multi).forEach(([fieldName, payloadKey]) => {
      payload[payloadKey] = fd.getAll(fieldName).join('; ');
    });
  }
  fetch(CONFIG.SUBMISSION_LOG_ENDPOINT, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload)
  }).catch(() => { /* best-effort — Web3Forms above is the primary path */ });
}

function initWeb3Form(formId) {
  const form = document.getElementById(formId);
  if (!form) return;

  const keyInput = form.querySelector('input[name="access_key"]');
  const statusEl = form.querySelector('.form-status');
  const submitBtn = form.querySelector('.form-submit-btn');
  const card = form.closest('.form-card');
  const successEl = card ? card.querySelector('.form-success') : null;

  const key = CONFIG.WEB3FORMS_ACCESS_KEY;
  if (keyInput) keyInput.value = key || '';

  form.addEventListener('submit', function(e) {
    e.preventDefault();

    if (!key || key === 'REPLACE_WITH_YOUR_WEB3FORMS_ACCESS_KEY') {
      if (statusEl) {
        statusEl.textContent = 'Form isn\'t fully set up yet — a Web3Forms access key is needed. Please contact us directly in the meantime.';
        statusEl.className = 'form-status form-status-error';
      }
      return;
    }

    logSubmissionForReview(form, formId);

    const originalBtnText = submitBtn ? submitBtn.textContent : '';
    if (submitBtn) { submitBtn.disabled = true; submitBtn.textContent = 'Sending...'; }
    if (statusEl) { statusEl.textContent = ''; statusEl.className = 'form-status'; }

    fetch('https://api.web3forms.com/submit', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Accept: 'application/json' },
      body: JSON.stringify(Object.fromEntries(new FormData(form)))
    })
      .then(res => res.json())
      .then(data => {
        if (data.success) {
          if (card && successEl) {
            form.style.display = 'none';
            successEl.style.display = 'block';
          } else if (statusEl) {
            statusEl.textContent = 'Thank you — your submission was received.';
            statusEl.className = 'form-status form-status-success';
            form.reset();
          }
        } else {
          throw new Error(data.message || 'Submission failed');
        }
      })
      .catch(() => {
        if (statusEl) {
          statusEl.textContent = 'Something went wrong sending your message. Please try again in a moment.';
          statusEl.className = 'form-status form-status-error';
        }
      })
      .finally(() => {
        if (submitBtn) { submitBtn.disabled = false; submitBtn.textContent = originalBtnText; }
      });
  });
}

/* =====================================================
   FAQ ACCORDION (faqs.html + marathi-shala.html)
   ===================================================== */
function renderFaqs(csv, containerId, groupByCategory) {
  const container = document.getElementById(containerId);
  if (!container) return;
  loadSheet(csv, rows => {
      let faqs = rows
        .filter(f => f.Question && f.Question.trim())
        .filter(f => !f.Active || f.Active.toLowerCase() !== 'no' || csv === CONFIG.SHALA_FAQS_CSV)
        .sort((a, b) => parseInt(a.Order || 0) - parseInt(b.Order || 0));

      const item = f => `
        <div class="faq-item">
          <button class="faq-question" aria-expanded="false">${escapeHtml(f.Question)}</button>
          <div class="faq-answer"><div class="faq-answer-inner">${escapeHtml(f.Answer)}</div></div>
        </div>`;

      if (groupByCategory) {
        const cats = [...new Set(faqs.map(f => f.Category || 'General'))];
        container.innerHTML = cats.map(c => `
          <div class="faq-category">
            <button class="faq-category-header" aria-expanded="false">
              <span>${escapeHtml(c)}</span>
              <i class="fas fa-chevron-down"></i>
            </button>
            <div class="faq-category-body">
              <div class="faq-category-body-inner">
                ${faqs.filter(f => (f.Category || 'General') === c).map(item).join('')}
              </div>
            </div>
          </div>`).join('');
        initFaqCategoryAccordion(container);
      } else {
        container.innerHTML = faqs.map(item).join('');
      }
      initFaqAccordion(container);
  });
}

function initFaqCategoryAccordion(scope) {
  (scope || document).querySelectorAll('.faq-category').forEach(cat => {
    const btn = cat.querySelector('.faq-category-header');
    btn.addEventListener('click', () => {
      const open = cat.classList.toggle('open');
      btn.setAttribute('aria-expanded', open ? 'true' : 'false');
    });
  });
}

function initFaqAccordion(scope) {
  (scope || document).querySelectorAll('.faq-item').forEach(item => {
    const btn = item.querySelector('.faq-question');
    const answer = item.querySelector('.faq-answer');
    btn.addEventListener('click', () => {
      const isOpen = item.classList.contains('open');
      document.querySelectorAll('.faq-item.open').forEach(o => {
        o.classList.remove('open');
        o.querySelector('.faq-answer').style.maxHeight = null;
        o.querySelector('.faq-question').setAttribute('aria-expanded', 'false');
      });
      if (!isOpen) {
        item.classList.add('open');
        answer.style.maxHeight = answer.scrollHeight + 'px';
        btn.setAttribute('aria-expanded', 'true');
      }
    });
  });
}

/* =====================================================
   INIT
   ===================================================== */
document.addEventListener('DOMContentLoaded', function() {
  initNav();
  initMarquee();
  initBackToTop();
  initReveal();
  fileProtocolNotice();
  loadEvents();
  renderPerfPromo();
  loadTestimonials();
  loadImpactSlider();
  renderSponsors();
  renderCultureIconRibbon();
  renderLogoPride();
  loadTimeline();
  renderTeamGrid(CONFIG.TEAM_CSV, 'team-container', 'team-subnav');
  renderTeamGrid(CONFIG.SHALA_TEAM_CSV, 'shala-team-container');
  renderFaqs(CONFIG.FAQS_CSV, 'faq-container', false);
  renderFaqs(CONFIG.SHALA_FAQS_CSV, 'shala-faq-container', true);
  renderFaqs(CONFIG.SHALA_GUIDELINES_PARENTS_CSV, 'shala-guidelines-parents-container', false);
  renderFaqs(CONFIG.SHALA_GUIDELINES_TEACHERS_CSV, 'shala-guidelines-teachers-container', false);
  renderShalaAdmissions();
  renderShalaEvents();
  initSubnav();
  renderShowcase();
  loadShalaCalendar();
  renderForms();
  renderPrograms();
  initWeb3Form('joinForm');
  initWeb3Form('sponsorForm');
  initWeb3Form('performanceRequestForm');

  const modal = document.getElementById('modal');
  modal?.addEventListener('click', function(e) { if (e.target === this) closeModal(); });

  const videoModal = document.getElementById('video-modal');
  videoModal?.addEventListener('click', function(e) { if (e.target === this) closeVideoModal(); });

  const showcasePopup = document.getElementById('showcase-popup');
  showcasePopup?.addEventListener('click', function() { closeShowcaseImage(); });

  document.addEventListener('keydown', function(e) {
    if (e.key !== 'Escape') return;
    if (videoModal?.classList.contains('active')) closeVideoModal();
    if (showcasePopup?.classList.contains('active')) closeShowcaseImage();
  });

  const yearEl = document.getElementById('currentYear');
  if (yearEl) yearEl.textContent = new Date().getFullYear();
});
