#!/usr/bin/env bash
# convert.sh — convert a Chinese-academic markdown report to a formatted .docx
# using a pandoc reference style, three-line tables, [n] references, and
# 一、/1.1/1.1.1/1.1.1.1 Chinese section numbering.
#
# Usage:
#   convert.sh <input.md> [output.docx]
#
# If output is omitted, writes <input-stem>.docx next to the input.
# A verification pass runs after conversion and prints a summary; it exits
# non-zero if any of the formatting requirements is missing.
#
# All pipeline files (reference.docx, captions_refs_headings.lua,
# postprocess_docx.py, style.config) live next to this script, so the skill
# is self-contained and can be run from anywhere.

set -euo pipefail

if [ $# -lt 1 ]; then
  echo "usage: $0 <input.md> [output.docx]" >&2
  exit 2
fi

IN="$1"
if [ ! -f "$IN" ]; then
  echo "error: input not found: $IN" >&2
  exit 2
fi

# Resolve the skill directory = directory containing this script.
# All pipeline files are resolved relative to it, so the skill is portable.
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"

OUT="${2:-$(cd "$(dirname "$IN")" && pwd)/$(basename "${IN%.md}").docx}"
RAW="${OUT%.docx}.raw.docx"

REF_DOC="$SCRIPT_DIR/reference.docx"
LUA="$SCRIPT_DIR/captions_refs_headings.lua"
POST="$SCRIPT_DIR/postprocess_docx.py"
CFG="$SCRIPT_DIR/style.config"

for f in "$REF_DOC" "$LUA" "$POST"; do
  if [ ! -f "$f" ]; then
    echo "error: missing pipeline component: $(basename "$f") (expected next to convert.sh in $SCRIPT_DIR)" >&2
    exit 2
  fi
done

command -v pandoc >/dev/null || { echo "error: pandoc not installed" >&2; exit 2; }
command -v python >/dev/null || { echo "error: python not installed" >&2; exit 2; }

echo "→ pandoc: $IN -> $RAW"
pandoc "$IN" -o "$RAW" --from gfm \
  --reference-doc="$REF_DOC" \
  --lua-filter="$LUA"

echo "→ postprocess: $RAW -> $OUT"
if [ -f "$CFG" ]; then
  python "$POST" "$RAW" "$OUT" "$CFG"
else
  echo "  (style.config not found — skipping font overrides, using reference doc defaults)"
  python "$POST" "$RAW" "$OUT"
fi

rm -f "$RAW"

echo "→ verify: $OUT"
python - "$OUT" <<'PYEOF'
import sys, re, zipfile
docx = sys.argv[1]
z = zipfile.ZipFile(docx)
doc = z.read('word/document.xml').decode('utf-8')

problems = []
warnings = []

tbls = re.findall(r'<w:tblBorders>.*?</w:tblBorders>', doc, re.S)
for i, t in enumerate(tbls):
    names = re.findall(r'<w:(top|left|bottom|right|insideH|insideV) ', t)
    if set(names) - {'top', 'bottom'}:
        problems.append(f'table {i+1} has extra borders: {names}')

refs = re.findall(r'\[(\d+)\]', doc)
if len(refs) < 1:
    warnings.append('no [n] reference markers (ok if the source has no references section)')

paras = re.findall(r'<w:p[ >].*?</w:p>', doc, re.S)
h1ok = h1_present = h4_present = False
for p in paras:
    texts = ''.join(re.findall(r'<w:t[^>]*>([^<]*)</w:t>', p))
    if '<w:pStyle w:val="1"' in p:
        h1_present = True
        if not h1ok:
            h1ok = texts.startswith(('一','二','三','四','五','六','七','八','九','十'))
    if '<w:pStyle w:val="4"' in p:
        h4_present = True
# H4 font/size/bold now live in styles.xml (injected from style.config)
h4ok = False
if h4_present:
    try:
        sxml = z.read('word/styles.xml').decode('utf-8')
        m = re.search(r'<w:style\b[^>]*>(?:(?!</w:style>).)*?<w:name\s+w:val="heading 4"\s*/>(?:(?!</w:style>).)*?</w:style>', sxml, re.S)
        if m:
            blk = m.group(0)
            rpr = re.search(r'<w:rPr>(.*?)</w:rPr>', blk, re.S)
            if rpr:
                r = rpr.group(1)
                h4ok = ('黑体' in r and 'w:sz w:val="24"' in r and '<w:b/>' in r)
    except Exception:
        pass
if h1_present and not h1ok: problems.append('H1 missing 一、 numbering')
if h4_present and not h4ok: problems.append('H4 not 黑体/小四/加粗 (check style.config [h4])')
if not h1_present: warnings.append('no H1 found')
if not h4_present: warnings.append('no H4 found (ok if the source has no level-4 headings)')

if '<w:instrText' in doc and 'TOC' in doc:
    problems.append('TOC field present (should be removed)')

print(f'  tables: {len(tbls)} | refs: {len(refs)} | H1 num: {h1ok} | H4 style: {h4ok} | TOC: absent')
for w in warnings: print(f'  note: {w}')
if problems:
    print('  [FAIL] verification:')
    for p in problems: print(f'    - {p}')
    sys.exit(1)
print('  [OK] all formatting requirements met')
PYEOF

echo "done: $OUT"
