"""Offline spreadsheet view: write through XML spans, repeat fields, sparse addresses."""
from pathlib import Path
from playwright.sync_api import sync_playwright
with sync_playwright() as pw:
    try: b=pw.chromium.launch()
    except Exception: b=pw.chromium.launch(channel='chrome')
    p=b.new_page(); p.set_default_timeout(5000);p.goto(Path(__file__).with_name('index.html').resolve().as_uri());p.context.set_offline(True)
    def click(id): p.locator('#'+id).click()
    def upload(text): p.locator('#file').set_input_files(dict(name='sample.xml',mimeType='application/xml',buffer=text.encode()))
    click('sheet');assert p.locator('#sheetRows tr').count()==2
    p.locator('#sheetRows button').get_by_text('20',exact=True).click();p.locator('#value').fill('25');click('apply');assert p.locator('#sheetRows').is_visible();click('undo'); assert p.locator('#sheetRows').get_by_text('20',exact=True).is_visible()
    src="<root><!-- keep --><item code='001'><v>A</v><v>B</v></item><item code='002'><v>C</v></item></root>";upload(src);click('sheet');assert p.locator('#sheetGrid th').all_text_contents()==['№','@code','v','v [2]'];p.locator('#sheetRows').get_by_text('B',exact=True).click();p.locator('#value').fill('X & Y');click('apply');click('source');assert p.locator('#raw').input_value()==src.replace('>B<','>X &amp; Y<')
    p.on('dialog',lambda d:d.accept());upload('<книга><лист имя="План"><строка номер="10"><ячейка адрес="C10">Товар</ячейка></строка></лист><лист имя="Итог"/></книга>');click('sheet');assert p.locator('#sheetRows td').all_text_contents()==['10','','','Товар'];p.locator('#rowGroup').select_option('sheet1');assert p.locator('#sheetRows tr').count()==0
    b.close();print('PASS: demo records, undo, repeated columns, exact XML patch, sparse Excel grid and sheet selection')
