"""Bundle offline editor. No network or packages required."""
from pathlib import Path
import re

p = Path(__file__).resolve().parent
lib = (p/'vendor/exceljs-4.4.0.min.js').read_text('utf-8')
# ExcelJS assumes referenced drawing parts exist even when importing only values.
# Some printable invoices reference an absent drawing; ignore only that artwork.
needle = 't.drawings[r].anchors.forEach('
assert lib.count(needle) == 1
lib = lib.replace(needle, '(t.drawings[r]?.anchors||[]).forEach(')
needle = 'n=e.drawingRels[t];n&&(o.rels='
assert lib.count(needle) == 1
lib = lib.replace(needle, 'n=e.drawingRels[t];r&&n&&(o.rels=')
# Reuse the ZIP reader already embedded in pinned ExcelJS, without a second copy.
needle = 'const i=e("fs"),s=e("jszip"),'
assert lib.count(needle) == 1
lib = lib.replace(needle, 'const i=e("fs"),s=(globalThis.EditorZip=e("jszip")),')
license_text = (p/'vendor/LICENSE-exceljs.txt').read_text('utf-8')
lib = re.sub(r'</script', lambda _: r'<\/script', lib, flags=re.I)
lib = re.sub(r'(?m)^//# sourceMappingURL=.*$', '', lib)
html = (p/'editor.template.html').read_text('utf-8').replace('<!-- EXCEL_BUNDLE -->', '<script>/*\n'+license_text+'\n*/\n'+lib+'\n</script>')
html = html.replace('window.onbeforeunload=', (p/'excel-import.js').read_text('utf-8')+'\n'+(p/'sheet-view.js').read_text('utf-8')+'\n'+(p/'upd-view.js').read_text('utf-8')+chr(10)+(p/'upd-lines.js').read_text('utf-8')+chr(10)+(p/'printed-lines.js').read_text('utf-8')+chr(10)+(p/'save-xlsx.js').read_text('utf-8')+'\nwindow.onbeforeunload=')
(p/'index.html').write_text(html, encoding='utf-8')
