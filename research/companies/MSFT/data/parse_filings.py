from bs4 import BeautifulSoup
import re
from pathlib import Path

base = Path('research/companies/MSFT/data')

def extract_text(path):
    html = path.read_text(encoding='utf-8', errors='ignore')
    soup = BeautifulSoup(html, 'lxml')
    # Replace table cells cleanly
    for td in soup.find_all(['td', 'th']):
        if td.string:
            td.string = td.get_text(' ', strip=True)
    text = soup.get_text('\n')
    lines = [re.sub(r'\s+', ' ', l).strip() for l in text.splitlines()]
    lines = [l for l in lines if l]
    return '\n'.join(lines)

for fname, outname in [('10k_fy26.htm', '10k_fy26.txt'), ('10q_q1fy27.htm', '10q_q1fy27.txt'), ('def14a_2026.htm', 'def14a_2026.txt')]:
    outp = base / outname
    if not outp.exists():
        txt = extract_text(base / fname)
        outp.write_text(txt, encoding='utf-8')
        print(f"Parsed {outname}: {len(txt):,} chars, {len(txt.splitlines()):,} lines")
    else:
        txt = outp.read_text(encoding='utf-8')
        print(f"Exists {outname}: {len(txt):,} chars")
