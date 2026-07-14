import re, sys, pandas as pd
sys.stdout.reconfigure(encoding='utf-8')

files = {
    'abstract':     'manuscript/abstract.txt',
    'introduction': 'manuscript/introduction.txt',
    'methodology':  'manuscript/methodology.txt',
    'findings':     'manuscript/findings.txt',
    'discussion':   'manuscript/discussion.txt',
    'conclusion':   'manuscript/conclusion.txt',
}

def strip_notes(text):
    idx = text.find('\n---')
    return text[:idx] if idx != -1 else text

texts = {}
for k, v in files.items():
    with open(v, encoding='utf-8') as f:
        texts[k] = strip_notes(f.read())

print('=== STYLE ===')
em  = re.compile(r' — |--')
yld = re.compile(r'\byield(?:ed|ing|s)\b', re.I)
we  = re.compile(r'\bwe\b', re.I)
issues = []
for name, text in texts.items():
    for i, line in enumerate(text.splitlines(), 1):
        if em.search(line):  issues.append(f'[{name}:{i}] EM DASH: {line.strip()[:80]}')
        if yld.search(line): issues.append(f'[{name}:{i}] YIELD:   {line.strip()[:80]}')
        if we.search(line):  issues.append(f'[{name}:{i}] WE:      {line.strip()[:80]}')
print('Style issues found:', len(issues))
for iss in issues:
    print(' ', iss)

print()
print('=== INTERNAL NUMBER CONSISTENCY (findings driver counts vs P-tag counts) ===')
driver_checks = [
    ('age/generational 36',   36, r'Age and generational barriers are the most pervasive'),
    ('trust 17',              17, r'Trust and distrust appear in 17 papers'),
    ('usage 13',              13, r'Usage barriers and complexity are reported in 13'),
    ('value 13',              13, r'Value barriers, also present in 13 papers'),
    ('risk 12',               12, r'Perceived risk appears in 12 papers'),
    ('cost 11',               11, r'Cost barriers, present in 11 papers'),
    ('self-efficacy 9',        9, r'Self-efficacy and digital literacy appear in 9'),
    ('image 8',                8, r'Image barriers, reported in 8 papers'),
    ('tradition 8',            8, r'Tradition and cash habit also appear in 8 papers'),
    ('social influence 8',     8, r'Social influence appears in 8 papers'),
    ('privacy 8',              8, r'Privacy concern is reported in 8 papers'),
    ('security 6',             6, r'Security concern covers'),
    ('infrastructure 6',       6, r'Infrastructure barriers appear in 6 papers'),
    ('impersonalisation 4',    4, r'Impersonalisation.*reported in 4 papers'),
    ('inertia 3',              3, r'Inertia and switching costs.*reported in 3 papers'),
]
ft = texts['findings']
for label, expected, pattern in driver_checks:
    m = re.search(pattern, ft)
    if not m:
        print(f'  {label}: PATTERN NOT FOUND')
        continue
    # grab text from match to end of paragraph (double newline)
    chunk = ft[m.start():]
    para_end = chunk.find('\n\n')
    para = chunk[:para_end] if para_end != -1 else chunk[:600]
    tags = re.findall(r'\bP\d+\b', para)
    actual = len(tags)
    status = 'OK' if actual == expected else f'MISMATCH -- stated={expected}, P-tags counted={actual}'
    print(f'  {label}: {status}')

print()
print('=== CROSS-SECTION CONSISTENCY ===')
disc = texts['discussion']

# infrastructure count in 5.5
m = re.search(r'infrastructure barriers appear across (\w+) papers', disc)
print(f'  Discussion 5.5 infrastructure: "{m.group(1) if m else "NOT FOUND"}" (should be "six")')

# financial inclusion sentence/paper count
m2 = re.search(r'financial inclusion.*?covering (\d+) sentences across (\d+) papers', disc, re.IGNORECASE)
if m2:
    print(f'  Discussion 5.5 financial inclusion: {m2.group(1)} sentences / {m2.group(2)} papers')
    # 4.2 says 60 sentences; theme_summary says Papers (any coverage)
    print(f'  (Findings 4.2 states: primary theme in 5 papers, 60 sentences)')
else:
    print('  financial inclusion cross-ref: NOT FOUND in discussion')

# BERTopic numbers cross-check between abstract, findings, methodology
a_sent = re.search(r'(\d+) sentence-level units', texts['abstract'])
m_sent = re.search(r'(\d+) sentence-level documents', texts['methodology'])
f_sent = re.search(r'(\d+) sentences drawn from', texts['findings'])
print(f'  Sentence count: abstract={a_sent.group(1) if a_sent else "?"}, methodology={m_sent.group(1) if m_sent else "?"}, findings={f_sent.group(1) if f_sent else "?"}')

a_topics = re.search(r'Nine thematic areas', texts['abstract'])
m_topics = re.search(r'nine thematic areas', texts['methodology'])
f_topics = re.search(r'nine thematic areas', texts['findings'])
print(f'  Nine themes mentioned: abstract={"YES" if a_topics else "NO"}, methodology={"YES" if m_topics else "NO"}, findings={"YES" if f_topics else "NO"}')

# Total papers consistent
for name, text in texts.items():
    m = re.search(r'\b53\b', text)
    if m:
        pass  # don't flood output
nums = {}
for name, text in texts.items():
    all_53 = re.findall(r'53 (?:papers|open-access|eligible|unique)', text)
    if all_53:
        nums[name] = all_53
print(f'  "53 papers" mentions: {list(nums.keys())}')

print()
print('=== CITATION COVERAGE ===')
full_text = '\n\n'.join(texts.values())
cited = set('P'+n for n in re.findall(r'\bP(\d+)\b', full_text))
excluded = {'P24','P41','P45'}
df = pd.read_csv('results/table1_final.csv')
eligible = set(df['ID'].tolist())
missing = sorted(eligible - cited, key=lambda x: int(x[1:]))
bad = cited & excluded
print(f'  Eligible papers cited: {len(cited & eligible)}/53')
print(f'  Missing from text: {missing}')
print(f'  Excluded papers cited: {bad}')
