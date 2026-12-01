"""End-to-end: a single sheet >4 MiB and a hidden second sheet in one download."""
from pathlib import Path
from base64 import b64decode
import xml.etree.ElementTree as ET
from playwright.sync_api import sync_playwright

with sync_playwright() as pw:
    try: browser = pw.chromium.launch()
    except Exception: browser = pw.chromium.launch(channel='chrome')
    p = browser.new_page(accept_downloads=True)
    p.goto(Path(__file__).with_name('index.html').resolve().as_uri()); p.context.set_offline(True)
    data = p.evaluate('''async () => {const w=new ExcelJS.Workbook(),s=w.addWorksheet('Данные'), h=w.addWorksheet('Итог');h.state='hidden';h.getCell('B3').value='конец';for(let n=1;n<=12000;n++)s.addRow([n,'данные'.repeat(30)]);const b=new Uint8Array(await w.xlsx.writeBuffer());let str='';for(let i=0;i<b.length;i+=8192)str+=String.fromCharCode(...b.subarray(i,i+8192));return btoa(str)}''')
    p.locator('#file').set_input_files(dict(name='large.xlsx', mimeType='application/octet-stream', buffer=b64decode(data)));p.locator('#bookOk').click()
    assert p.locator('#bigView').is_visible() and p.locator('#bigRows tr').count()==120
    p.locator('#forwardPage').click();p.locator('#bigRows button').first.click();p.locator('#value').fill('61 < &');p.locator('#apply').click()
    p.locator('#bigGridToggle').click();assert p.locator('#sheetRows tr').count()==50;p.locator('#bigSheet').select_option('1');assert p.locator('#sheetRows td').all_text_contents()==['3','','конец'];p.locator('#sheetRows button').click();p.locator('#value').fill('исправлено');p.locator('#apply').click()
    with p.expect_download() as event: p.locator('#save').click()
    f=event.value.path();size=f.stat().st_size;assert size>4*1024**2
    a,b=ET.parse(f).getroot().findall('лист');assert len(a.findall('строка'))==12000 and len(list(a.iter('ячейка')))==24000
    assert a.find(".//ячейка[@адрес='A61']").text=='61 < &' and a.find(".//ячейка[@адрес='B12000']").text=='данные'*30
    assert b.get('видимость')=='hidden' and b.find('.//ячейка').text=='исправлено';p.locator('#fresh').click();assert p.locator('#grid').is_visible() and not p.locator('#bigView').is_visible()
    browser.close();print(f'PASS: {size} bytes, 2 sheets, 24001 cells, edits across pages and sheets; fresh XML works')
