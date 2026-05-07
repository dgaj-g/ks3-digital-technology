"""Inject school logo (base64) and school name into the four HTML files."""
import os, re

HERE = os.path.dirname(os.path.abspath(__file__))
SCHOOL = "St Mary's Grammar School, Magherafelt"

with open(os.path.join(HERE, '.logo_b64.txt')) as f:
    LOGO = f.read().strip()


def patch(filename, before_marker, replacement):
    """Insert `replacement` before the line containing `before_marker`."""
    path = os.path.join(HERE, filename)
    with open(path) as f:
        content = f.read()
    if before_marker not in content:
        raise SystemExit(f"Marker not found in {filename}: {before_marker!r}")
    if 'school-banner' in content or 'school-logo-img' in content:
        # Already patched — strip prior banners first
        content = re.sub(r'<!-- SCHOOL-BANNER-START -->.*?<!-- SCHOOL-BANNER-END -->', '', content, flags=re.DOTALL)
    content = content.replace(before_marker, replacement + before_marker, 1)
    with open(path, 'w') as f:
        f.write(content)
    print(f'Patched: {filename}')


# ---------- index.html: small school strip in the hero, school footer ----------
brief_strip = f'''<!-- SCHOOL-BANNER-START -->
<style>
  .school-banner {{
    display: flex;
    align-items: center;
    gap: 14px;
    background: rgba(255, 255, 255, 0.06);
    border: 1px solid rgba(255, 255, 255, 0.12);
    border-radius: 50px;
    padding: 8px 18px 8px 8px;
    margin-bottom: 24px;
  }}
  .school-banner img {{ height: 42px; width: auto; }}
  .school-banner .school-name {{
    color: #ffd700;
    font-size: 0.92em;
    font-weight: 600;
    letter-spacing: 0.5px;
  }}
  .school-banner .school-name small {{
    display: block;
    color: #c9c9ff;
    font-weight: 400;
    font-size: 0.78em;
    letter-spacing: 1px;
    text-transform: uppercase;
    margin-top: 2px;
  }}
  @media print {{
    .school-banner {{ background: #fff !important; border: 1px solid #ccc !important; }}
    .school-banner .school-name {{ color: #302b63 !important; }}
    .school-banner .school-name small {{ color: #666 !important; }}
  }}
</style>
<div class="school-banner">
  <img src="{LOGO}" alt="School crest">
  <div class="school-name">{SCHOOL}<small>Year 10 Digital Technology</small></div>
</div>
<!-- SCHOOL-BANNER-END -->
'''

# Place the strip inside hero-content, before the chip
brief_path = os.path.join(HERE, 'index.html')
with open(brief_path) as f:
    content = f.read()
# Strip prior banner block if present
content = re.sub(r'<!-- SCHOOL-BANNER-START -->.*?<!-- SCHOOL-BANNER-END -->\n?', '', content, flags=re.DOTALL)
content = content.replace(
    '<div class="chip">⚡ The Big Pitch — Group Project</div>',
    brief_strip + '    <div class="chip">⚡ The Big Pitch — Group Project</div>'
)
# Update footer
content = content.replace(
    '<strong>App Den — The Big Pitch</strong> · Year 10 Digital Technology · Group Project · 6 × 50 minutes',
    f'<strong>App Den — The Big Pitch</strong><br>{SCHOOL} · Year 10 Digital Technology · Group Project · 6 × 50 minutes'
)
with open(brief_path, 'w') as f:
    f.write(content)
print('Patched: index.html')


# ---------- workbook.html: logo on cover ----------
wb_path = os.path.join(HERE, 'workbook.html')
with open(wb_path) as f:
    content = f.read()
content = re.sub(r'<!-- SCHOOL-LOGO-START -->.*?<!-- SCHOOL-LOGO-END -->\n?', '', content, flags=re.DOTALL)
cover_logo = f'''<!-- SCHOOL-LOGO-START -->
  <img src="{LOGO}" alt="School crest" style="height:90px;width:auto;display:block;margin:0 auto 12px;">
  <div style="color:#ffd700;font-size:0.95em;font-weight:600;letter-spacing:1px;margin-bottom:18px;">{SCHOOL}</div>
  <!-- SCHOOL-LOGO-END -->
  '''
content = content.replace(
    '<div class="tagline">⚡ The Big Pitch</div>',
    cover_logo + '<div class="tagline">⚡ The Big Pitch</div>'
)
with open(wb_path, 'w') as f:
    f.write(content)
print('Patched: workbook.html')


# ---------- marksheet.html: logo in header on each page ----------
ms_path = os.path.join(HERE, 'marksheet.html')
with open(ms_path) as f:
    content = f.read()
content = re.sub(r'<!-- SCHOOL-LOGO-START -->.*?<!-- SCHOOL-LOGO-END -->', '', content, flags=re.DOTALL)
# Page 1 header
content = content.replace(
    '<div class="meta-tag">⚡ The Big Pitch</div>',
    f'''<!-- SCHOOL-LOGO-START --><div style="display:flex;align-items:center;gap:10px;">
        <img src="{LOGO}" alt="School crest" style="height:50px;width:auto;">
        <div style="text-align:right;">
          <div style="color:#302b63;font-weight:700;font-size:0.82em;letter-spacing:0.3px;">{SCHOOL}</div>
          <div class="meta-tag" style="margin-top:4px;display:inline-block;">⚡ The Big Pitch</div>
        </div>
      </div><!-- SCHOOL-LOGO-END -->'''
)
# Page 2 header — replace "Cont." tag
content = content.replace(
    '<div class="meta-tag">Cont.</div>',
    f'''<!-- SCHOOL-LOGO-START --><div style="display:flex;align-items:center;gap:10px;">
        <img src="{LOGO}" alt="School crest" style="height:50px;width:auto;">
        <div style="text-align:right;">
          <div style="color:#302b63;font-weight:700;font-size:0.82em;letter-spacing:0.3px;">{SCHOOL}</div>
          <div class="meta-tag" style="margin-top:4px;display:inline-block;">Cont.</div>
        </div>
      </div><!-- SCHOOL-LOGO-END -->'''
)
with open(ms_path, 'w') as f:
    f.write(content)
print('Patched: marksheet.html')


# ---------- teacher_pacing_guide.html: logo in header ----------
pg_path = os.path.join(HERE, 'teacher_pacing_guide.html')
with open(pg_path) as f:
    content = f.read()
content = re.sub(r'<!-- SCHOOL-LOGO-START -->.*?<!-- SCHOOL-LOGO-END -->', '', content, flags=re.DOTALL)
# All three pages have <div class="private">
def replace_private(content, num):
    return content.replace(
        '<div class="private">🔒 Teacher only</div>',
        f'''<!-- SCHOOL-LOGO-START --><div style="display:flex;align-items:center;gap:10px;">
          <img src="{LOGO}" alt="School crest" style="height:46px;width:auto;">
          <div style="text-align:right;">
            <div style="color:#302b63;font-weight:700;font-size:0.78em;letter-spacing:0.3px;">{SCHOOL}</div>
            <div class="private" style="margin-top:4px;display:inline-block;">🔒 Teacher only</div>
          </div>
        </div><!-- SCHOOL-LOGO-END -->''', 1
    )
# Replace all three
content = replace_private(content, 1)
content = replace_private(content, 2)
content = replace_private(content, 3)
with open(pg_path, 'w') as f:
    f.write(content)
print('Patched: teacher_pacing_guide.html')

print('\nAll HTML files branded.')
