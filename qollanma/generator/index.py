"""PDF matnidan ko'rsatkich va «Diqqat» bloklari sahifalarini hisoblash.
python3 index.py book.pdf index-terms.json out.json"""
import json, re, subprocess, sys
pdf, terms_f, out_f = sys.argv[1:4]
n = int(re.search(r'Pages:\s+(\d+)', subprocess.run(['pdfinfo', pdf], capture_output=True, text=True).stdout).group(1))
def norm(s):
    s = s.lower()
    s = re.sub(r"[‘’ʻʼ`´']", "'", s)
    s = s.replace('“', '"').replace('”', '"').replace('«', '"').replace('»', '"')
    s = re.sub(r'[–—]', '-', s)
    return re.sub(r'\s+', ' ', s)
pages = [norm(subprocess.run(['pdftotext', '-f', str(i), '-l', str(i), pdf, '-'], capture_output=True, text=True).stdout) for i in range(1, n + 1)]
first = next(i for i, p in enumerate(pages) if 'i qism. iv' in p and 'mundarija' not in p)
last = next(i for i, p in enumerate(pages) if i > first and 'ilovalar butun' in p.replace('\n', ' ')) if any('ilovalar butun' in p for p in pages) else n
data = json.load(open(terms_f))
L = "a-z'ʻоқғҳ0-9"
res = {}
miss = []
for t in data['terms']:
    name = t['t']
    keys = [k.strip() for k in re.split(r'[,()/]| va ', name) if len(k.strip()) >= 3]
    found = []
    for k in keys:
        nk = norm(k)
        if len(nk) <= 4:
            pat = re.compile(r"(?<![a-z'])" + re.escape(nk) + r"(?![a-z'])")
        else:
            pat = re.compile(r"(?<![a-z'])" + re.escape(nk))
        for i in range(first, last):
            if pat.search(pages[i]) and (i + 1) not in found:
                found.append(i + 1)
    found.sort()
    if not found:
        miss.append(name)
        continue
    res[name] = found[:6] + (['…'] if len(found) > 6 else [])
warn = {}
wmiss = 0
for j, w in enumerate(data['warns']):
    nw = norm(re.sub(r'\*\*|==|\{!|!\}', '', w))[:45].strip()
    hit = next((i + 1 for i in range(first, last) if nw and nw in pages[i]), None)
    if hit is None:
        wmiss += 1
    warn[j] = hit
res['__warn'] = warn
json.dump(res, open(out_f, 'w'), ensure_ascii=False)
print('pages', n, 'content', first + 1, '-', last, 'terms', len(res) - 1, 'missing', len(miss), 'warn-miss', wmiss)
print('missing sample:', miss[:25])
