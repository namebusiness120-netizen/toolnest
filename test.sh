#!/usr/bin/env bash
# ToolNest converter test.  Chalane ke liye: bash test.sh   (server chalu hona chahiye)
mkdir -p /tmp/test && cd /tmp/test && rm -f test.* out.* back.pdf
cat > test.html <<'EOF'
<html><body><h1>Test Report</h1><p>This line has <b>bold</b> and <i>italic</i> words.</p><ul><li>First point</li><li>Second point</li></ul>
<table border="1" cellpadding="4" width="100%"><tr><th>Item</th><th>Qty</th><th>Amount</th></tr><tr><td>Pen</td><td>10</td><td>50.00</td></tr><tr><td>Bag</td><td>2</td><td>900.00</td></tr><tr><td>Grand Total</td><td></td><td>950.00</td></tr></table></body></html>
EOF
U=http://localhost:3000
soffice --headless --convert-to pdf test.html >/dev/null
curl -s -o out.docx -w "Word: %{http_code}\n" -F file=@test.pdf $U/api/pdf-to-word
curl -s -o out.xlsx -w "Excel: %{http_code}\n" -F file=@test.pdf $U/api/pdf-to-excel
curl -s -o back.pdf -w "Word to PDF: %{http_code}\n" -F file=@out.docx $U/api/office-to-pdf
python3 - <<'EOF'
try:
    import docx, openpyxl
    tables = len(docx.Document('out.docx').tables)
    rows = list(openpyxl.load_workbook('out.xlsx').active.iter_rows(values_only=True))
    ok = tables == 1 and ('Grand Total', None, 950) in rows
    print('Word tables:', tables)
    print('RESULT: PASS' if ok else 'RESULT: FAIL')
except Exception as e:
    print('RESULT: FAIL', e)
EOF
