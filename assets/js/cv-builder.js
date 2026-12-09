/* UK CV builder: form -> live preview -> Word (.docx) and PDF, all in the browser. */
(function () {
  'use strict';

  var STORE_KEY = 'jj-cv-builder-v1';
  var LIBS = {
    docx: 'https://cdn.jsdelivr.net/npm/docx@8.5.0/build/index.umd.js',
    pdfmake: 'https://cdn.jsdelivr.net/npm/pdfmake@0.2.10/build/pdfmake.min.js',
    pdffonts: 'https://cdn.jsdelivr.net/npm/pdfmake@0.2.10/build/vfs_fonts.js'
  };
  var FONT_BASE = 'https://cdn.jsdelivr.net/gh/google/fonts@605c9f29dd5770762bd7ee8ea8ac4ae7664b2b7b/ofl/carlito/';
  var FONT_FILES = { normal: 'Carlito-Regular.ttf', bold: 'Carlito-Bold.ttf', italics: 'Carlito-Italic.ttf', bolditalics: 'Carlito-BoldItalic.ttf' };

  /* ---------- schema ---------- */
  var SECTIONS = [
    { key: 'contact', title: 'Name & contact', kind: 'object',
      tip: '<b>One line only.</b> Use a professional email. With +44, drop the leading 0 (07553… becomes +44 7553…). Give your town, not your street address. Customise your LinkedIn URL so it has no random numbers. Right to work is optional: add it if employers may wonder about sponsorship.',
      fields: [
        { k: 'name', label: 'Full name', ph: 'Firstname Lastname', full: true, ac: 'name' },
        { k: 'email', label: 'Email', ph: 'firstname.lastname@email.com', type: 'email', ac: 'email' },
        { k: 'phone', label: 'Phone', ph: '+44 7XXX XXXXXX', type: 'tel', ac: 'tel' },
        { k: 'linkedin', label: 'LinkedIn', ph: 'linkedin.com/in/your-name', opt: true },
        { k: 'location', label: 'Town', ph: 'Glasgow, Scotland', ac: 'address-level2' },
        { k: 'rtw', label: 'Right to work', ph: 'Graduate visa – no sponsorship needed until 2028', opt: true, full: true }
      ] },
    { key: 'profile', title: 'Professional profile', kind: 'text', rows: 6,
      tip: '<b>4–6 lines, written fresh for each application.</b> Who you are and your level, your biggest proof point (with a number), key skills that match the advert, what you want next, and your highest qualification. Lead with facts, not adjectives: avoid “motivated”, “passionate”, “hard-working”.',
      ph: 'MSc Digital Marketing graduate (Distinction) with two years’ hands-on SEO and website experience. Grew organic traffic 45% for a local retailer by rebuilding 60 product pages. Skilled in GA4, Search Console and Shopify. Looking for a junior SEO role where I can own technical audits and content planning.' },
    { key: 'work', title: 'Work experience', kind: 'list', add: 'Add a job', label: 'Job',
      tip: '<b>Most recent first.</b> 3–6 bullets for recent or relevant roles, 1–2 for older or unrelated ones. Start each bullet with a past-tense verb (Delivered, Built, Increased); present tense only for a current job. Quantify wherever you can: %, £, posts, clients, followers. Part-time, placement and internship roles all count.',
      fields: [
        { k: 'title', label: 'Job title', ph: 'Marketing Assistant' },
        { k: 'company', label: 'Company, city', ph: 'Acme Ltd, Glasgow' },
        { k: 'start', label: 'Start', ph: 'Jan 2025' },
        { k: 'end', label: 'End', ph: 'Present' },
        { k: 'bullets', label: 'Achievements', hint: 'One per line. Put the most relevant first.', ph: 'Grew Instagram reach by 40% in 3 months through a weekly content calendar.\nBuilt 12 landing pages in Shopify, lifting conversion rate from 1.8% to 2.6%.', area: true, full: true }
      ] },
    { key: 'projects', title: 'Academic projects & practical experience', kind: 'list', add: 'Add a project', label: 'Project', optional: true,
      tip: '<b>Great for students and graduates.</b> Treat projects like jobs: name, context, what you did, result. Include live links where you can. Remove this section once your work experience is strong enough.',
      fields: [
        { k: 'name', label: 'Project name', ph: 'Website relaunch' },
        { k: 'context', label: 'Brand, module or client', ph: 'Local café, MSc module' },
        { k: 'date', label: 'Date', ph: 'Mar 2026', full: true },
        { k: 'bullets', label: 'What you did', hint: 'One per line: what you built, skills or tools used, outcome.', ph: 'Rebuilt the café’s Wix site and wrote 8 location pages.\nUsed keyword research, on-page SEO and GA4.\nGraded Distinction; site now ranks top 3 for “café Paisley”.', area: true, full: true }
      ] },
    { key: 'skills', title: 'Systems & skills', kind: 'list', add: 'Add a skills line', label: 'Line', compact: true,
      tip: '<b>Group skills into 3–5 labelled lines.</b> Hard skills and named tools first; add “(basic)” or “(advanced)” if needed. Mirror the exact tool names in the job advert. Soft skills belong in your bullets as evidence, not here.',
      fields: [
        { k: 'label', label: 'Category', ph: 'Analytics & Reporting' },
        { k: 'items', label: 'Skills and tools', ph: 'Google Analytics 4, Search Console, Looker Studio' }
      ] },
    { key: 'education', title: 'Education', kind: 'list', add: 'Add a qualification', label: 'Degree',
      tip: '<b>Most recent first.</b> UK master’s: Distinction, Merit or Pass. UK bachelor’s: First, 2:1, 2:2. For an overseas degree, give the grade as stated (e.g. CGPA 8.2/10) or leave it out. School results are only needed for your first graduate job, if at all.',
      fields: [
        { k: 'degree', label: 'Degree', ph: 'MSc Digital Marketing' },
        { k: 'grade', label: 'Classification', ph: 'Distinction', opt: true },
        { k: 'start', label: 'Start year', ph: '2025' },
        { k: 'end', label: 'End year', ph: '2026' },
        { k: 'institution', label: 'University, city, country', ph: 'University of the West of Scotland, Paisley, UK', full: true },
        { k: 'detail', label: 'Dissertation or modules', ph: 'Dissertation: AI search and small e-commerce brands', opt: true, full: true }
      ] },
    { key: 'quals', title: 'Professional qualifications', kind: 'list', add: 'Add a certification', label: 'Certification', optional: true,
      tip: '<b>Optional but valuable.</b> Free, recognised options: Google Analytics, Google Digital Marketing & E-commerce, HubSpot, Meta Blueprint, Semrush Academy. Mark unfinished ones “In progress”.',
      fields: [
        { k: 'name', label: 'Certification', ph: 'Google Analytics Certification', full: true },
        { k: 'issuer', label: 'Issuing body', ph: 'Google' },
        { k: 'year', label: 'Year', ph: '2026 or In progress' }
      ] },
    { key: 'portfolio', title: 'Selected portfolio & academic work', kind: 'list', add: 'Add a link', label: 'Link', optional: true, compact: true,
      tip: '<b>Use short, tidy labels</b> (“Canva Portfolio”); the link is attached for you. Check every link opens without a login.',
      fields: [
        { k: 'label', label: 'Label', ph: 'Portfolio' },
        { k: 'url', label: 'Link', ph: 'yourname.co.uk', type: 'url' }
      ] },
    { key: 'leadership', title: 'Leadership & volunteering', kind: 'list', add: 'Add a role', label: 'Role', optional: true,
      tip: '<b>Student ambassador, society committee, charity, church or community roles all count.</b> Add one short result in brackets if you have one.',
      fields: [
        { k: 'role', label: 'Role', ph: 'Student Ambassador' },
        { k: 'org', label: 'Organisation', ph: 'University of Glasgow' },
        { k: 'dates', label: 'Dates', ph: 'Sep 2025 – Present', full: true }
      ] },
    { key: 'awards', title: 'Awards & achievements', kind: 'list', add: 'Add an award', label: 'Award', optional: true,
      tip: '<b>Optional:</b> scholarships, competition wins, dean’s list, employee recognition.',
      fields: [
        { k: 'award', label: 'Award or achievement', ph: 'Global Excellence Scholarship', full: true },
        { k: 'org', label: 'Organisation', ph: 'University of Strathclyde' },
        { k: 'year', label: 'Year', ph: '2025' }
      ] },
    { key: 'languages', title: 'Languages', kind: 'text', rows: 2, optional: true,
      tip: '<b>Optional.</b> Include if it’s relevant to the role or genuinely strong. Use: native, fluent, professional, conversational or basic.',
      ph: 'English (fluent), Malayalam (native), Hindi (conversational)' },
    { key: 'interests', title: 'Interests', kind: 'text', rows: 2, optional: true,
      tip: '<b>Optional; one line.</b> Only include if it’s specific and adds something, e.g. “Food photography – run an Instagram page with 1,200 followers”.',
      ph: 'Food photography – run an Instagram page with 1,200 followers' }
  ];

  var HEADINGS = {
    profile: 'PROFESSIONAL PROFILE', work: 'WORK EXPERIENCE', projects: 'ACADEMIC PROJECTS & PRACTICAL EXPERIENCE',
    skills: 'SYSTEMS & SKILLS', education: 'EDUCATION', quals: 'PROFESSIONAL QUALIFICATIONS',
    portfolio: 'SELECTED PORTFOLIO & ACADEMIC WORK', leadership: 'LEADERSHIP & VOLUNTEERING',
    awards: 'AWARDS & ACHIEVEMENTS', languages: 'LANGUAGES', interests: 'INTERESTS'
  };

  function blankItem(sec) { var o = {}; sec.fields.forEach(function (f) { o[f.k] = ''; }); return o; }
  function blankState() {
    var s = {};
    SECTIONS.forEach(function (sec) {
      if (sec.kind === 'object') s[sec.key] = blankItem(sec);
      else if (sec.kind === 'text') s[sec.key] = '';
      else s[sec.key] = sec.optional ? [] : [blankItem(sec)];
    });
    s.skills = [blankItem(sec('skills')), blankItem(sec('skills')), blankItem(sec('skills'))];
    return s;
  }
  function sec(key) { for (var i = 0; i < SECTIONS.length; i++) if (SECTIONS[i].key === key) return SECTIONS[i]; }

  var EXAMPLE = {
    contact: { name: 'Alex Morgan', email: 'alex.morgan@email.com', phone: '+44 7700 900123', linkedin: 'linkedin.com/in/alexmorgan-marketing', location: 'Glasgow, Scotland', rtw: '' },
    profile: 'Digital marketing graduate (MSc, Distinction) with 18 months’ experience in email and social for e-commerce brands. Grew email revenue 32% for a Shopify homeware store by rebuilding its welcome and abandoned-cart flows. Confident with Klaviyo, Shopify, GA4 and Canva. Looking for a CRM or email marketing role where I can own lifecycle journeys and testing.',
    work: [
      { title: 'Email Marketing Assistant', company: 'Northbank Home, Glasgow', start: 'Jun 2025', end: 'Present', bullets: 'Rebuild welcome and abandoned-cart flows in Klaviyo, lifting flow revenue 32% in four months.\nPlan and send 3 campaigns a week to a 48,000-person list, keeping spam complaints under 0.05%.\nRun monthly A/B tests on subject lines and send times, and report results to the marketing manager.' },
      { title: 'Sales Assistant (part-time)', company: 'Boots, Glasgow', start: 'Sep 2024', end: 'May 2025', bullets: 'Met weekly sales targets and signed up 150+ customers to the loyalty scheme.' }
    ],
    projects: [
      { name: 'Website relaunch', context: 'Local café, MSc module', date: 'Mar 2025', bullets: 'Rebuilt the café’s Wix site and wrote 8 location-focused pages.\nGraded Distinction; site now ranks top 3 for “café Paisley”.' }
    ],
    skills: [
      { label: 'Email & CRM', items: 'Klaviyo (advanced), Mailchimp, segmentation, A/B testing' },
      { label: 'E-commerce & Web', items: 'Shopify, Wix, on-page SEO' },
      { label: 'Analytics & Tools', items: 'Google Analytics 4, Search Console, Canva, Microsoft Office' }
    ],
    education: [
      { degree: 'MSc Digital Marketing', grade: 'Distinction', start: '2024', end: '2025', institution: 'University of the West of Scotland, Paisley, UK', detail: 'Dissertation: how AI search changes email acquisition for small brands' },
      { degree: 'BA Business Administration', grade: '2:1', start: '2020', end: '2023', institution: 'University of Leeds, Leeds, UK', detail: '' }
    ],
    quals: [
      { name: 'Google Digital Marketing & E-commerce Certificate', issuer: 'Google', year: '2025' },
      { name: 'Klaviyo Email Marketing Certificate', issuer: 'Klaviyo', year: 'In progress' }
    ],
    portfolio: [{ label: 'Portfolio', url: 'alexmorgan.co.uk' }],
    leadership: [{ role: 'Marketing Officer', org: 'UWS Business Society', dates: 'Sep 2024 – Jun 2025' }],
    awards: [],
    languages: 'English (native), French (conversational)',
    interests: ''
  };

  /* ---------- state ---------- */
  var state = load() || blankState();
  function load() {
    try { var raw = localStorage.getItem(STORE_KEY); if (!raw) return null; return merge(JSON.parse(raw)); } catch (e) { return null; }
  }
  function merge(saved) {
    var s = blankState();
    SECTIONS.forEach(function (sc) {
      var v = saved && saved[sc.key];
      if (v == null) return;
      if (sc.kind === 'text') s[sc.key] = String(v);
      else if (sc.kind === 'object') sc.fields.forEach(function (f) { s[sc.key][f.k] = v[f.k] ? String(v[f.k]) : ''; });
      else if (Array.isArray(v)) s[sc.key] = v.map(function (it) { var o = blankItem(sc); sc.fields.forEach(function (f) { o[f.k] = it && it[f.k] ? String(it[f.k]) : ''; }); return o; });
    });
    return s;
  }
  var saveTimer;
  function save() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(function () { try { localStorage.setItem(STORE_KEY, JSON.stringify(state)); } catch (e) {} }, 300);
  }

  /* ---------- helpers ---------- */
  function esc(s) { return String(s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function t(s) { return (s || '').trim(); }
  function lines(s) { return (s || '').split(/\n+/).map(function (x) { return x.trim().replace(/^[•●\-–*]\s*/, ''); }).filter(Boolean); }
  function join(parts, sep) { return parts.map(t).filter(Boolean).join(sep); }
  function range(a, b) { a = t(a); b = t(b); return a && b ? a + ' – ' + b : (a || b); }
  function href(u) {
    u = t(u); if (!u) return '';
    if (/^mailto:|^https?:\/\//i.test(u)) return u;
    if (/^[^\s@]+@[^\s@]+$/.test(u)) return 'mailto:' + u;
    return 'https://' + u.replace(/^\/+/, '');
  }
  function shortUrl(u) { return t(u).replace(/^https?:\/\//i, '').replace(/^www\./i, '').replace(/\/$/, ''); }
  function hasAny(obj) { for (var k in obj) if (t(obj[k])) return true; return false; }

  /* ---------- CV model (shared by preview, Word and PDF) ---------- */
  function buildBlocks(s) {
    var B = [];
    var c = s.contact;
    if (t(c.name)) B.push({ t: 'name', text: t(c.name) });
    var parts = [];
    if (t(c.email)) parts.push({ text: t(c.email), link: href(t(c.email).indexOf('@') > 0 ? 'mailto:' + t(c.email) : '') });
    if (t(c.phone)) parts.push({ text: t(c.phone) });
    if (t(c.linkedin)) parts.push({ text: shortUrl(c.linkedin), link: href(c.linkedin) });
    if (t(c.location)) parts.push({ text: t(c.location) });
    if (t(c.rtw)) parts.push({ text: t(c.rtw) });
    if (parts.length) B.push({ t: 'contact', parts: parts });

    function head(key) { B.push({ t: 'heading', text: HEADINGS[key] }); }

    if (t(s.profile)) { head('profile'); B.push({ t: 'para', text: t(s.profile).replace(/\s*\n+\s*/g, ' '), justify: true }); }

    var work = s.work.filter(hasAny);
    if (work.length) { head('work'); work.forEach(function (w) {
      B.push({ t: 'entry', left: join([w.title, w.company], ' | '), right: range(w.start, w.end) });
      lines(w.bullets).forEach(function (l) { B.push({ t: 'bullet', runs: [{ text: l }] }); });
    }); }

    var pr = s.projects.filter(hasAny);
    if (pr.length) { head('projects'); pr.forEach(function (p) {
      B.push({ t: 'entry', left: join([p.name, p.context], ' | '), right: t(p.date) });
      lines(p.bullets).forEach(function (l) { B.push({ t: 'bullet', runs: [{ text: l }] }); });
    }); }

    var sk = s.skills.filter(hasAny);
    if (sk.length) { head('skills'); sk.forEach(function (k) {
      B.push(t(k.label) ? { t: 'labelled', label: t(k.label), text: t(k.items) } : { t: 'para', text: t(k.items) });
    }); }

    var ed = s.education.filter(hasAny);
    if (ed.length) { head('education'); ed.forEach(function (e) {
      B.push({ t: 'entry', left: join([e.degree, e.grade], ' – '), right: range(e.start, e.end) });
      if (t(e.institution)) B.push({ t: 'para', text: t(e.institution) });
      if (t(e.detail)) B.push({ t: 'bullet', runs: [{ text: t(e.detail) }] });
    }); }

    var q = s.quals.filter(hasAny);
    if (q.length) { head('quals'); q.forEach(function (x) {
      var txt = join([x.name, x.issuer], ' — ') + (t(x.year) ? ' (' + t(x.year) + ')' : '');
      B.push({ t: 'bullet', runs: [{ text: txt }] });
    }); }

    var pf = s.portfolio.filter(hasAny);
    if (pf.length) { head('portfolio'); pf.forEach(function (x) {
      var runs = [];
      if (t(x.label)) runs.push({ text: t(x.label) + (t(x.url) ? ': ' : '') });
      if (t(x.url)) runs.push({ text: shortUrl(x.url), link: href(x.url) });
      B.push({ t: 'bullet', runs: runs });
    }); }

    var ld = s.leadership.filter(hasAny);
    if (ld.length) { head('leadership'); ld.forEach(function (x) {
      B.push({ t: 'bullet', runs: [{ text: join([x.role, x.org], ' — ') + (t(x.dates) ? ' (' + t(x.dates) + ')' : '') }] });
    }); }

    var aw = s.awards.filter(hasAny);
    if (aw.length) { head('awards'); aw.forEach(function (x) {
      B.push({ t: 'bullet', runs: [{ text: join([x.award, x.org], ' — ') + (t(x.year) ? ' (' + t(x.year) + ')' : '') }] });
    }); }

    if (t(s.languages)) { head('languages'); B.push({ t: 'para', text: t(s.languages).replace(/\s*\n+\s*/g, ', ') }); }
    if (t(s.interests)) { head('interests'); B.push({ t: 'para', text: t(s.interests).replace(/\s*\n+\s*/g, ' ') }); }
    return B;
  }

  /* ---------- form ---------- */
  var form = document.getElementById('cv-form');
  var ICON = {
    chev: '<svg class="chev" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m6 9 6 6 6-6"/></svg>',
    up: '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m18 15-6-6-6 6"/></svg>',
    down: '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m6 9 6 6 6-6"/></svg>',
    del: '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6"/></svg>',
    plus: '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 5v14M5 12h14"/></svg>'
  };
  var openState = {};

  function fieldHtml(f, path, value) {
    var id = 'f-' + path.replace(/\./g, '-');
    var lab = '<label for="' + id + '">' + esc(f.label) + (f.opt ? ' <span class="opt">(optional)</span>' : '') + '</label>';
    var input = f.area
      ? '<textarea id="' + id + '" data-path="' + path + '" rows="4" placeholder="' + esc(f.ph || '') + '">' + esc(value) + '</textarea>'
      : '<input id="' + id + '" data-path="' + path + '" type="' + (f.type || 'text') + '" value="' + esc(value) + '" placeholder="' + esc(f.ph || '') + '"' + (f.ac ? ' autocomplete="' + f.ac + '"' : ' autocomplete="off"') + (f.type === 'url' ? ' inputmode="url"' : '') + '>';
    var extra = (f.hint ? '<span class="hint">' + esc(f.hint) + '</span>' : '') + '<span class="warn" data-warn="' + path + '"></span>';
    return '<div class="field' + (f.full ? ' full' : '') + '">' + lab + input + extra + '</div>';
  }

  function sectionMeta(sc) {
    var v = state[sc.key];
    if (sc.kind === 'list') { var n = v.filter(hasAny).length; return n ? n + ' added' : (sc.optional ? 'Optional' : ''); }
    if (sc.kind === 'text') return t(v) ? 'Added' : (sc.optional ? 'Optional' : '');
    return '';
  }

  function sectionBody(sc) {
    var h = '<p class="tip">' + sc.tip + '</p>';
    if (sc.kind === 'object') {
      h += '<div class="grid2">' + sc.fields.map(function (f) { return fieldHtml(f, sc.key + '.' + f.k, state[sc.key][f.k]); }).join('') + '</div>';
    } else if (sc.kind === 'text') {
      var id = 'f-' + sc.key;
      h += '<div class="field"><label for="' + id + '" class="sr-only">' + esc(sc.title) + '</label><textarea id="' + id + '" data-path="' + sc.key + '" rows="' + sc.rows + '" placeholder="' + esc(sc.ph) + '">' + esc(state[sc.key]) + '</textarea><span class="warn" data-warn="' + sc.key + '"></span></div>';
    } else {
      var arr = state[sc.key];
      arr.forEach(function (item, i) {
        h += '<div class="item"><div class="item-head"><span class="n">' + esc(sc.label) + ' ' + (i + 1) + '</span><span class="acts">' +
          '<button type="button" class="icon-btn" data-act="up" data-sec="' + sc.key + '" data-i="' + i + '" aria-label="Move ' + esc(sc.label.toLowerCase()) + ' ' + (i + 1) + ' up"' + (i === 0 ? ' disabled' : '') + '>' + ICON.up + '</button>' +
          '<button type="button" class="icon-btn" data-act="down" data-sec="' + sc.key + '" data-i="' + i + '" aria-label="Move ' + esc(sc.label.toLowerCase()) + ' ' + (i + 1) + ' down"' + (i === arr.length - 1 ? ' disabled' : '') + '>' + ICON.down + '</button>' +
          '<button type="button" class="icon-btn" data-act="del" data-sec="' + sc.key + '" data-i="' + i + '" aria-label="Remove ' + esc(sc.label.toLowerCase()) + ' ' + (i + 1) + '">' + ICON.del + '</button>' +
          '</span></div><div class="grid2">' +
          sc.fields.map(function (f) { return fieldHtml(f, sc.key + '.' + i + '.' + f.k, item[f.k]); }).join('') + '</div></div>';
      });
      h += '<button type="button" class="btn small" data-act="add" data-sec="' + sc.key + '">' + ICON.plus + esc(sc.add) + '</button>';
    }
    return h;
  }

  function renderForm() {
    form.innerHTML = SECTIONS.map(function (sc, idx) {
      var open = openState[sc.key] != null ? openState[sc.key] : idx < 3;
      return '<details class="sec" data-sec="' + sc.key + '"' + (open ? ' open' : '') + '><summary><span>' + esc(sc.title) + '</span><span style="display:flex;align-items:center;gap:10px"><span class="meta" data-meta="' + sc.key + '">' + sectionMeta(sc) + '</span>' + ICON.chev + '</span></summary><div class="body" data-body="' + sc.key + '">' + sectionBody(sc) + '</div></details>';
    }).join('');
    runChecks();
  }
  function rerenderSection(key, focusSel) {
    var body = form.querySelector('[data-body="' + key + '"]');
    body.innerHTML = sectionBody(sec(key));
    form.querySelector('[data-meta="' + key + '"]').textContent = sectionMeta(sec(key));
    if (focusSel) { var el = body.querySelector(focusSel); if (el) el.focus(); }
    runChecks();
  }

  form.addEventListener('toggle', function (e) { var d = e.target; if (d.dataset && d.dataset.sec) openState[d.dataset.sec] = d.open; }, true);
  form.addEventListener('input', function (e) {
    var p = e.target.getAttribute('data-path'); if (!p) return;
    var ks = p.split('.');
    if (ks.length === 1) state[ks[0]] = e.target.value;
    else if (ks.length === 2) state[ks[0]][ks[1]] = e.target.value;
    else state[ks[0]][+ks[1]][ks[2]] = e.target.value;
    form.querySelector('[data-meta="' + ks[0] + '"]').textContent = sectionMeta(sec(ks[0]));
    save(); schedulePreview(); runChecks();
  });
  form.addEventListener('click', function (e) {
    var b = e.target.closest('[data-act]'); if (!b) return;
    var key = b.dataset.sec, i = +b.dataset.i, arr = state[key], sc = sec(key), focus = null;
    if (b.dataset.act === 'add') { arr.push(blankItem(sc)); focus = '[data-path="' + key + '.' + (arr.length - 1) + '.' + sc.fields[0].k + '"]'; }
    else if (b.dataset.act === 'del') {
      if (hasAny(arr[i]) && !confirm('Remove this ' + sc.label.toLowerCase() + '?')) return;
      arr.splice(i, 1); focus = '[data-act="add"]';
    }
    else if (b.dataset.act === 'up' && i > 0) { arr.splice(i - 1, 0, arr.splice(i, 1)[0]); focus = '[data-act="up"][data-i="' + (i - 1) + '"]:not([disabled]), [data-act="down"][data-i="' + (i - 1) + '"]'; }
    else if (b.dataset.act === 'down' && i < arr.length - 1) { arr.splice(i + 1, 0, arr.splice(i, 1)[0]); focus = '[data-act="down"][data-i="' + (i + 1) + '"]:not([disabled]), [data-act="up"][data-i="' + (i + 1) + '"]'; }
    rerenderSection(key, focus); save(); schedulePreview();
  });

  /* ---------- gentle checks from the template's guidance ---------- */
  var BUZZ = ['motivated', 'passionate', 'hard-working', 'hardworking', 'team player', 'go-getter', 'self-starter', 'results-driven'];
  var AMERICAN = { optimize: 'optimise', optimized: 'optimised', organize: 'organise', organized: 'organised', analyze: 'analyse', analyzed: 'analysed', program: 'programme', color: 'colour', behavior: 'behaviour', center: 'centre', prioritize: 'prioritise', utilize: 'utilise', specialized: 'specialised', customized: 'customised' };
  function setWarn(path, msg) { var el = form.querySelector('[data-warn="' + path + '"]'); if (el) el.textContent = msg || ''; }
  function spellingHints(text) {
    var found = [];
    (text.toLowerCase().match(/[a-z]+/g) || []).forEach(function (w) { if (AMERICAN[w] && found.indexOf(w) < 0) found.push(w); });
    return found.length ? 'UK spelling: ' + found.map(function (w) { return w + ' → ' + AMERICAN[w]; }).join(', ') + '.' : '';
  }
  function runChecks() {
    var ph = t(state.contact.phone).replace(/\s/g, '');
    setWarn('contact.phone', /^\+440/.test(ph) ? 'With +44, drop the leading 0: +44 7… not +44 07….' : '');
    var em = t(state.contact.email);
    setWarn('contact.email', em && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(em) ? 'This doesn’t look like a complete email address.' : '');
    var li = t(state.contact.linkedin);
    setWarn('contact.linkedin', /\/in\/[^/]*-[a-z0-9]*\d{3,}[a-z0-9]*\/?$/i.test(li) ? 'Tip: customise your LinkedIn URL so it has no random numbers.' : '');
    var loc = t(state.contact.location);
    setWarn('contact.location', /\d/.test(loc) ? 'Give your town only, not your street address or postcode.' : '');
    var p = state.profile.toLowerCase();
    var buzz = BUZZ.filter(function (w) { return p.indexOf(w) >= 0; });
    var msgs = [];
    if (buzz.length) msgs.push('Swap “' + buzz.join('”, “') + '” for a fact or number.');
    var sp = spellingHints(state.profile); if (sp) msgs.push(sp);
    setWarn('profile', msgs.join(' '));
    state.work.forEach(function (w, i) { setWarn('work.' + i + '.bullets', spellingHints(w.bullets)); });
    state.projects.forEach(function (w, i) { setWarn('projects.' + i + '.bullets', spellingHints(w.bullets)); });
  }

  /* ---------- preview ---------- */
  var paper = document.getElementById('paper');
  var wrap = document.getElementById('paper-wrap');
  var stage = document.getElementById('stage');
  var pagesEl = document.getElementById('pages');
  var MM = 96 / 25.4;

  function runsHtml(runs) {
    return runs.map(function (r) { return r.link ? '<a href="' + esc(r.link) + '" target="_blank" rel="noopener">' + esc(r.text) + '</a>' : esc(r.text); }).join('');
  }
  function renderPreview() {
    var B = buildBlocks(state);
    var h = B.map(function (b) {
      switch (b.t) {
        case 'name': return '<p class="p-name">' + esc(b.text) + '</p>';
        case 'contact': return '<p class="p-contact">' + b.parts.map(function (p) { return runsHtml([p]); }).join(' | ') + '</p>';
        case 'heading': return '<p class="p-h">' + esc(b.text) + '</p>';
        case 'para': return '<p class="p-para' + (b.justify ? ' j' : '') + '">' + esc(b.text) + '</p>';
        case 'labelled': return '<p class="p-para"><b>' + esc(b.label) + ':</b> ' + esc(b.text) + '</p>';
        case 'entry': return '<p class="p-entry"><span>' + esc(b.left) + '</span><span class="r">' + esc(b.right) + '</span></p>';
        case 'bullet': return '<p class="p-bullet">' + runsHtml(b.runs) + '</p>';
      }
    }).join('');
    paper.innerHTML = '<div class="inner">' + (h || '<p class="empty-msg">Your CV appears here as you type.</p>') + '</div>';
    layoutPreview();
  }
  function layoutPreview() {
    var inner = paper.querySelector('.inner');
    var contentH = inner ? inner.getBoundingClientRect().height / currentScale() : 0;
    var pageContent = 267 * MM;
    var pages = Math.max(1, Math.ceil((contentH - 2) / pageContent));
    paper.querySelectorAll('.pb').forEach(function (n) { n.remove(); });
    paper.style.minHeight = (297 * pages) + 'mm';
    for (var k = 1; k < pages; k++) {
      var d = document.createElement('div'); d.className = 'pb';
      d.style.top = (15 * MM + k * pageContent) + 'px';
      d.innerHTML = '<span>Page ' + (k + 1) + '</span>';
      paper.appendChild(d);
    }
    var hasContent = buildBlocks(state).length > 0;
    pagesEl.textContent = !hasContent ? '' : pages > 2 ? 'About ' + pages + ' pages: aim for 2 at most' : 'About ' + pages + ' page' + (pages > 1 ? 's' : '');
    pagesEl.className = 'pages' + (pages > 2 ? ' over' : '');
    fit();
  }
  var scale = 1;
  function currentScale() { return scale || 1; }
  function fit() {
    var avail = stage.clientWidth - 36;
    var w = 210 * MM;
    scale = Math.min(1, avail / w);
    paper.style.transform = 'scale(' + scale + ')';
    wrap.style.width = (w * scale) + 'px';
    wrap.style.height = (paper.offsetHeight * scale) + 'px';
  }
  var pvTimer;
  function schedulePreview() { clearTimeout(pvTimer); pvTimer = setTimeout(renderPreview, 120); }
  window.addEventListener('resize', function () { clearTimeout(pvTimer); pvTimer = setTimeout(fit, 100); });
  if (window.ResizeObserver) { var lastW = 0; new ResizeObserver(function () { if (stage.clientWidth !== lastW) { lastW = stage.clientWidth; fit(); } }).observe(stage); }
  if (document.fonts && document.fonts.ready) document.fonts.ready.then(function () { layoutPreview(); });

  /* ---------- downloads ---------- */
  var statusEl = document.getElementById('status');
  function status(msg) { statusEl.textContent = msg || ''; }
  var loaded = {};
  function loadScript(src) {
    if (loaded[src]) return loaded[src];
    loaded[src] = new Promise(function (res, rej) {
      var s = document.createElement('script'); s.src = src; s.async = true;
      s.onload = res; s.onerror = function () { loaded[src] = null; rej(new Error('Could not load ' + src)); };
      document.head.appendChild(s);
    });
    return loaded[src];
  }
  function fileName(ext) {
    var n = t(state.contact.name).replace(/[\\/:*?"<>|]+/g, '').replace(/\s+/g, ' ');
    return (n ? n + ' – CV' : 'CV') + '.' + ext;
  }
  function saveBlob(blob, name) {
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a'); a.href = url; a.download = name; document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 1500);
  }

  /* Word: mirrors the template (A4, 15 mm margins, Calibri, sizes and spacing from the original .docx) */
  function buildDocx(B) {
    var D = window.docx;
    var F = 'Calibri';
    function run(text, o) { o = o || {}; return new D.TextRun({ text: text, font: F, size: o.size || 21, bold: !!o.bold }); }
    function runs(rs, o) {
      return rs.map(function (r) {
        return r.link
          ? new D.ExternalHyperlink({ link: r.link, children: [new D.TextRun({ text: r.text, font: F, size: (o && o.size) || 21, color: '0563C1', underline: {} })] })
          : run(r.text, o);
      });
    }
    var body = { line: 264 };
    var kids = B.map(function (b) {
      switch (b.t) {
        case 'name': return new D.Paragraph({ alignment: D.AlignmentType.CENTER, spacing: { after: 40 }, children: [run(b.text, { bold: true, size: 36 })] });
        case 'contact':
          var ch = [];
          b.parts.forEach(function (p, i) { if (i) ch.push(run(' | ')); ch = ch.concat(runs([p])); });
          return new D.Paragraph({ alignment: D.AlignmentType.CENTER, spacing: { after: 80 }, children: ch });
        case 'heading': return new D.Paragraph({ keepNext: true, spacing: { before: 200, after: 80 }, border: { bottom: { style: D.BorderStyle.SINGLE, size: 6, color: '000000', space: 2 } }, children: [run(b.text, { bold: true, size: 23 })] });
        case 'para': return new D.Paragraph({ alignment: b.justify ? D.AlignmentType.JUSTIFIED : D.AlignmentType.LEFT, spacing: { after: 60, line: body.line }, children: [run(b.text)] });
        case 'labelled': return new D.Paragraph({ spacing: { after: 60, line: body.line }, children: [run(b.label + ': ', { bold: true }), run(b.text)] });
        case 'entry': return new D.Paragraph({ keepNext: true, spacing: { before: 120, after: 40 }, tabStops: [{ type: D.TabStopType.RIGHT, position: 10206 }],
          children: [run(b.left, { bold: true }), new D.TextRun({ font: F, size: 21, bold: true, children: [new D.Tab(), b.right] })] });
        case 'bullet': return new D.Paragraph({ numbering: { reference: 'cv-bullets', level: 0 }, spacing: { after: 40, line: body.line }, children: runs(b.runs) });
      }
    });
    return new D.Document({
      creator: t(state.contact.name) || 'CV',
      title: fileName('docx').replace(/\.docx$/, ''),
      styles: { default: { document: { run: { font: F, size: 21 } } } },
      numbering: { config: [{ reference: 'cv-bullets', levels: [{ level: 0, format: D.LevelFormat.BULLET, text: '●', alignment: D.AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720, hanging: 360 } }, run: { font: F, size: 16 } } }] }] },
      sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 850, right: 850, bottom: 850, left: 850 } } }, children: kids }]
    });
  }

  /* PDF: same layout with Carlito, a free font metrically identical to Calibri */
  var fontsReady = null;
  function b64(buf) {
    var bin = '', bytes = new Uint8Array(buf), CH = 0x8000;
    for (var i = 0; i < bytes.length; i += CH) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + CH));
    return btoa(bin);
  }
  function loadPdfFonts() {
    if (fontsReady) return fontsReady;
    var keys = Object.keys(FONT_FILES);
    fontsReady = Promise.all(keys.map(function (k) {
      return fetch(FONT_BASE + FONT_FILES[k]).then(function (r) { if (!r.ok) throw new Error('font'); return r.arrayBuffer(); });
    })).then(function (bufs) {
      keys.forEach(function (k, i) { window.pdfMake.vfs[FONT_FILES[k]] = b64(bufs[i]); });
      window.pdfMake.fonts = Object.assign({}, window.pdfMake.fonts, { Carlito: FONT_FILES });
      return 'Carlito';
    }).catch(function () { fontsReady = null; return 'Roboto'; });
    return fontsReady;
  }
  function buildPdf(B, font) {
    var W = 595.28 - 2 * 42.5;
    function runs(rs) { return rs.map(function (r) { return r.link ? { text: r.text, link: r.link, color: '#0563C1', decoration: 'underline' } : { text: r.text }; }); }
    var nodes = B.map(function (b) {
      switch (b.t) {
        case 'name': return { text: b.text, bold: true, fontSize: 18, alignment: 'center', margin: [0, 0, 0, 2] };
        case 'contact':
          var parts = [];
          b.parts.forEach(function (p, i) { if (i) parts.push({ text: ' | ' }); parts = parts.concat(runs([p])); });
          return { text: parts, alignment: 'center', margin: [0, 0, 0, 4] };
        case 'heading': return { stack: [{ text: b.text, bold: true, fontSize: 11.5 }, { canvas: [{ type: 'line', x1: 0, y1: 1.5, x2: W, y2: 1.5, lineWidth: 0.75 }] }], margin: [0, 10, 0, 4], _keep: true };
        case 'para': return { text: b.text, alignment: b.justify ? 'justify' : 'left', lineHeight: 1.1, margin: [0, 0, 0, 3] };
        case 'labelled': return { text: [{ text: b.label + ': ', bold: true }, { text: b.text }], lineHeight: 1.1, margin: [0, 0, 0, 3] };
        case 'entry': return { columns: [{ text: b.left, bold: true, width: '*' }, { text: b.right, bold: true, width: 'auto', alignment: 'right' }], columnGap: 12, margin: [0, 6, 0, 2], _keep: true };
        case 'bullet': return { columns: [{ text: '•', width: 18 }, { text: runs(b.runs), width: '*', lineHeight: 1.1 }], columnGap: 0, margin: [18, 0, 0, 2] };
      }
    });
    // keep headings and job titles with the line that follows them
    var content = [];
    for (var i = 0; i < nodes.length; i++) {
      var n = nodes[i];
      if (n._keep && nodes[i + 1]) {
        var group = [n]; var j = i + 1;
        while (nodes[j] && nodes[j]._keep) { group.push(nodes[j]); j++; }
        if (nodes[j]) group.push(nodes[j]);
        group.forEach(function (g) { delete g._keep; });
        content.push({ stack: group, unbreakable: true });
        i = j;
      } else { delete n._keep; content.push(n); }
    }
    return {
      pageSize: 'A4', pageMargins: [42.5, 42.5, 42.5, 42.5],
      info: { title: fileName('pdf').replace(/\.pdf$/, ''), author: t(state.contact.name) },
      defaultStyle: { font: font, fontSize: 10.5 },
      content: content
    };
  }

  var busy = false;
  function download(kind, btn) {
    var B = buildBlocks(state);
    if (!B.length) { status('Add some details first; your CV is empty.'); return; }
    if (busy) return; busy = true;
    var btns = document.querySelectorAll('[data-dl]'); btns.forEach(function (x) { x.disabled = true; });
    status(kind === 'pdf' ? 'Creating your PDF…' : 'Creating your Word document…');
    var job;
    if (kind === 'docx') {
      job = loadScript(LIBS.docx).then(function () { return window.docx.Packer.toBlob(buildDocx(B)); })
        .then(function (blob) { saveBlob(blob, fileName('docx')); return fileName('docx'); });
    } else {
      job = loadScript(LIBS.pdfmake).then(function () { return loadScript(LIBS.pdffonts); }).then(loadPdfFonts).then(function (font) {
        return new Promise(function (res) { window.pdfMake.createPdf(buildPdf(B, font)).getBlob(function (blob) { saveBlob(blob, fileName('pdf')); res(fileName('pdf')); }); });
      });
    }
    job.then(function (name) { status('Downloaded “' + name + '”.'); })
      .catch(function () { status('Sorry, that didn’t work. Check your connection and try again.'); })
      .then(function () { busy = false; btns.forEach(function (x) { x.disabled = false; }); });
  }
  document.querySelectorAll('[data-dl]').forEach(function (b) { b.addEventListener('click', function () { download(b.dataset.dl, b); }); });

  /* ---------- toolbar ---------- */
  document.getElementById('btn-example').addEventListener('click', function () {
    var hasData = buildBlocks(state).length > 0;
    if (hasData && !confirm('Replace your current details with the example?')) return;
    state = merge(EXAMPLE); save(); renderForm(); renderPreview(); status('Example loaded. Replace it with your own details.');
  });
  document.getElementById('btn-clear').addEventListener('click', function () {
    if (!confirm('Clear everything and start again? This can’t be undone.')) return;
    state = blankState(); openState = {}; try { localStorage.removeItem(STORE_KEY); } catch (e) {}
    renderForm(); renderPreview(); status('Cleared.');
  });

  renderForm();
  renderPreview();
})();
