#!/usr/bin/env python3
"""Build assets/joyal-johnson-cv.pdf from cv.html as a two-page UK-style A4 CV.

Run from the repo root:  python3 .claude/build-cv-pdf.py
The public PDF has no email address. To also write a private copy with your email
(saved outside the repo, for applications you send yourself), run:
    CV_EMAIL=you@example.com python3 .claude/build-cv-pdf.py
Reads the roles, skills and education from cv.html, so the PDF always matches
the web CV. Needs Google Chrome (used headless to print the PDF).
"""
import html, os, re, subprocess, sys, tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
OUT = os.path.join(ROOT, "assets", "joyal-johnson-cv.pdf")

CONTACT = ["Glasgow, Scotland", "linkedin.com/in/jo11", "joyaljohnson.com/hire"]
PRIVATE_EMAIL = os.environ.get("CV_EMAIL", "").strip()
PRIVATE_OUT = os.path.join(os.path.dirname(ROOT), "Joyal Johnson CV (with email).pdf")
RIGHT_TO_WORK = ("Right to work: UK Graduate visa, valid to Nov 2028. Open to roles with Skilled Worker "
                 "sponsorship; as a new entrant I qualify for the lower salary threshold.")


def text(fragment):
    return html.unescape(re.sub(r"<[^>]+>", "", fragment)).strip()


def esc(s):
    return html.escape(s, quote=False)


src = open(os.path.join(ROOT, "cv.html"), encoding="utf-8").read()

headline = text(re.search(r"<h1[^>]*>Joyal Johnson</h1>\s*<p[^>]*>(.*?)</p>", src, re.S).group(1))
summary = text(re.search(r"<h1[^>]*>Joyal Johnson</h1>\s*<p[^>]*>.*?</p>\s*<p[^>]*>(.*?)</p>", src, re.S).group(1))

def section(title):
    m = re.search(r"<h2[^>]*>%s</h2>(.*?)(?=<h2|</main>)" % re.escape(title), src, re.S)
    return m.group(1) if m else ""

roles = []
for block in re.findall(r'<div class="role">(.*?)</ul>', section("Experience"), re.S):
    spans = re.findall(r"<span[^>]*>(.*?)</span>", block, re.S)
    title, company, dates = text(spans[0]), text(spans[2]), text(spans[3])
    bullets = [text(li) for li in re.findall(r"<li>(.*?)</li>", block, re.S)]
    roles.append((title, company, dates, bullets))

skills = [(text(h), text(p)) for h, p in re.findall(r'<div class="skill-card"><h3>(.*?)</h3><p>(.*?)</p>', src, re.S)]

education = []
for block in re.findall(r'<div class="role"[^>]*>(.*?)</div>\s*</div>', section("Education"), re.S):
    parts = [text(d) for d in re.findall(r"<div[^>]*>(.*?)</div>", block + "</div>", re.S) if text(d)]
    if len(parts) >= 3:
        education.append(parts[-3:])

quals = [text(s) for s in re.findall(r'<span class="pill">Certified</span><span[^>]*>(.*?)</span>', src, re.S)]

leadership = []
for row in re.findall(r"<div[^>]*>(<span[^>]*>[^<]*</span>,.*?)</div>", section("Leadership &amp; volunteering"), re.S):
    leadership.append(text(row))

if not (roles and skills and education):
    sys.exit("Could not read roles, skills or education from cv.html; check its structure.")

def role_html(r):
    title, company, dates, bullets = r
    lis = "".join("<li>%s</li>" % esc(b) for b in bullets)
    return ('<div class="role"><div class="rh"><span><b>%s</b> · %s</span><span class="d">%s</span></div><ul>%s</ul></div>'
            % (esc(title), esc(company), esc(dates), lis))

def build(contact):
    return """<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><title>Joyal Johnson CV</title>
<style>
@page{size:A4;margin:14mm 15mm}
*{box-sizing:border-box}
body{margin:0;font:9.6pt/1.42 Inter,'Helvetica Neue',Arial,sans-serif;color:#1b1a22}
h1{margin:0;font-size:21pt;font-weight:600;letter-spacing:-.01em}
.hl{margin:2px 0 6px;font-size:11pt;color:#433a7a;font-weight:500}
.contact{font-size:9pt;color:#444}
.rtw{margin:6px 0 0;font-size:8.8pt;color:#444}
h2{margin:13px 0 6px;padding-bottom:3px;font-size:9pt;letter-spacing:.12em;text-transform:uppercase;color:#433a7a;border-bottom:1px solid #d6d3e6}
p{margin:0}
.role{margin:0 0 8px}
.rh{break-after:avoid}
li{break-inside:avoid}
.rh{display:flex;justify-content:space-between;gap:12px}
.d{color:#555;white-space:nowrap}
ul{margin:3px 0 0;padding-left:15px}
li{margin:0 0 2px}
.sk{display:grid;grid-template-columns:150px 1fr;gap:3px 10px}
.sk b{font-weight:600}
.edu div{display:flex;justify-content:space-between;gap:12px;margin-bottom:3px}
.list div{margin-bottom:2px}
</style></head><body>
<h1>Joyal Johnson</h1>
<p class="hl">%(headline)s</p>
<p class="contact">%(contact)s</p>
<p class="rtw">%(rtw)s</p>
<h2>Profile</h2><p>%(summary)s</p>
<h2>Experience</h2>%(roles)s
<h2>Skills &amp; systems</h2><div class="sk">%(skills)s</div>
<h2>Education</h2><div class="edu">%(edu)s</div>
<h2>Professional qualifications</h2><div class="list">%(quals)s</div>
<h2>Leadership &amp; volunteering</h2><div class="list">%(lead)s</div>
<h2>References</h2><p>Available on request.</p>
</body></html>""" % {
    "headline": esc(headline),
    "contact": " · ".join(esc(c) for c in contact),
    "rtw": esc(RIGHT_TO_WORK),
    "summary": esc(summary),
    "roles": "".join(role_html(r) for r in roles),
    "skills": "".join("<b>%s</b><span>%s</span>" % (esc(h), esc(p)) for h, p in skills),
    "edu": "".join('<div><span><b>%s</b>, %s</span><span class="d">%s</span></div>' % tuple(esc(x) for x in e) for e in education),
    "quals": "".join("<div>%s</div>" % esc(q) for q in quals),
    "lead": "".join("<div>%s</div>" % esc(l) for l in leadership[:4]),
}

def render(doc, out):
    with tempfile.TemporaryDirectory() as tmp:
        page = os.path.join(tmp, "cv.html")
        open(page, "w", encoding="utf-8").write(doc)
        subprocess.run([CHROME, "--headless=new", "--no-pdf-header-footer", "--print-to-pdf=" + out, "file://" + page],
                       check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    pages = len(re.findall(rb"/Type\s*/Page[^s]", open(out, "rb").read()))
    print("Wrote %s (%d page%s, %d roles)" % (out, pages, "" if pages == 1 else "s", len(roles)))

render(build(CONTACT), OUT)
if PRIVATE_EMAIL:
    render(build([CONTACT[0], PRIVATE_EMAIL] + CONTACT[1:]), PRIVATE_OUT)
