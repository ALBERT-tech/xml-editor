"""Bundle offline editor. No network or packages required."""
from pathlib import Path
import re

p = Path(__file__).resolve().parent
lib = (p/'vendor/exceljs-4.4.0.min.js').read_text('utf-8')
license_text = (p/'vendor/LICENSE-exceljs.txt').read_text('utf-8')
lib = re.sub(r'</script', lambda _: r'<\/script', lib, flags=re.I)
lib = re.sub(r'(?m)^//# sourceMappingURL=.*$', '', lib)
html = (p/'editor.template.html').read_text('utf-8').replace('<!-- EXCEL_BUNDLE -->', '<script>/*\n'+license_text+'\n*/\n'+lib+'\n</script>')
html = html.replace('window.onbeforeunload=', (p/'excel-import.js').read_text('utf-8')+'\n'+(p/'sheet-view.js').read_text('utf-8')+'\nwindow.onbeforeunload=')
(p/'index.html').write_text(html, encoding='utf-8')
