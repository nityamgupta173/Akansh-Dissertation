#!/bin/bash
# Build the cover, render it with LibreOffice and print the top of each text line (pt from page top).
set -e
C=/home/user/Akansh-Dissertation/dissertation/cover
R=/tmp/claude-0/-home-user-Akansh-Dissertation/d49a1ee6-f965-5a06-8754-87712bb297ae/scratchpad/cover_out
node $C/build_cover.js $1 >/dev/null
cp $C/Akansh_Agarwal_Dissertation_Cover.docx $R/c.docx
(cd $R && python3 /root/.claude/skills/synced/d7b78281-39c8-43f1-a5ac-521fda742908_1bf9b61e-0b98-44e8-9b7c-b11d955df36c/docx/scripts/office/soffice.py --headless --convert-to pdf c.docx >/dev/null 2>&1)
pdftotext -bbox-layout $R/c.pdf $R/b.html
python3 -I -c "
import re
h=open('$R/b.html').read()
for m in re.finditer(r'<line xMin=\"([\d.]+)\" yMin=\"([\d.]+)\" xMax=\"([\d.]+)\" yMax=\"([\d.]+)\">(.*?)</line>', h, re.S):
    print(round(float(m.group(2)),1), ' '.join(re.findall(r'>([^<]+)</word>', m.group(5))))
" | head -3
