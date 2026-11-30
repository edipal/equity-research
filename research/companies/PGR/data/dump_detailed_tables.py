import re
from bs4 import BeautifulSoup

OUT = 'research/companies/PGR/data/filings'

print("================ 1. Q3 2026 10-Q CORE FS & SEGMENTS ================")
q3t = open(f'{OUT}/q3_2026_10q_tables.txt').read()
print(q3t[:12000])
