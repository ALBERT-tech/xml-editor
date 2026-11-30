"""Browser import/export test, no network, no Excel installation."""
from pathlib import Path
from base64 import b64decode
import xml.etree.ElementTree as ET
from playwright.sync_api import sync_playwright

with sync_playwright() as pw:
    try: b=pw.chromium.launch()
    except Exception: b=pw.chromium.launch(channel='chrome')
    page=b.new_page(accept_downloads=True); page.set_default_timeout(6000)
    page.goto(Path(__file__).with_name('index.html').resolve().as_uri()); page.context.set_offline(True)
    blob=page.evaluate('''async () => {const w=new ExcelJS.Workbook(), a=w.addWorksheet('Заказ'), z=w.addWorksheet('Склад');z.state='hidden'; a.addRow(['Код','Описание']); a.addRow(['001','Папки & <файлы>']); a.getCell('C3').value=3; a.getCell('C3').numFmt='000';a.getCell('D3').value={formula:'C3*2', result:6};z.getCell('G10').value='В наличии';return btoa(String.fromCharCode(...new Uint8Array(await w.xlsx.writeBuffer())))}''')
    def choose(data): page.locator('#file').set_input_files(dict(name='заказ.xlsx', mimeType='application/octet-stream', buffer=data))
    choose(b64decode(blob)); page.locator('#bookOk').click(); assert 'листов: 2' in page.locator('#info').inner_text()
    with page.expect_download() as dl: page.locator('#save').click()
    assert dl.value.suggested_filename=='заказ.xml'; root=ET.parse(dl.value.path()).getroot(); a,z=root.findall('лист'); assert z.get('видимость')=='hidden'
    values={c.get('адрес'):c for c in a.iter('ячейка')}; assert values['A2'].text=='001' and values['B2'].text=='Папки & <файлы>' and values['C3'].text=='003'; assert values['D3'].text=='6' and values['D3'].get('формула')=='C3*2'; assert z.find('строка').get('номер')=='10'
    choose(b64decode(blob));page.locator('#sheets').select_option('1');page.locator('#bookOk').click();page.locator('#source').click();raw=page.locator('#raw').input_value();assert len(ET.fromstring(raw).findall('лист'))==1 and 'G10' in raw
    choose(b'not xlsx');page.locator('#bookError').wait_for();page.locator('#bookCancel').click();assert page.locator('#raw').input_value()==raw
    b.close()
print('PASS: offline XLSX, all sheets / selected sheet, hidden sheet, addresses, padded codes, cached formula, XML download, invalid workbook keeps document')
