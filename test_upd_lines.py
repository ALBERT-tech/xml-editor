"""Offline CRUD and round-trip of VAT, rounded from exact decimals."""
from pathlib import Path
import xml.etree.ElementTree as ET
from playwright.sync_api import sync_playwright
with sync_playwright() as pw:
    try:b=pw.chromium.launch()
    except Exception:b=pw.chromium.launch(channel='chrome')
    p=b.new_page(viewport={'width':1400,'height':820});p.set_default_timeout(5000);p.goto(Path(__file__).with_name('index.html').resolve().as_uri());p.context.set_offline(True)
    def click(i):p.locator('#'+i).click()
    def export():
        with p.expect_download() as e:click('save')
        return ET.parse(e.value.path()).getroot()
    def submit():p.locator('#lineForm button.primary').click();assert not p.locator('#lineDialog').is_visible()
    click('updDemo');click('addLine');p.locator('#lineName').fill('Новая & строка');p.locator('#linePrice').fill('10,005');p.locator('#lineQty').fill('3');p.locator('#lineRate').select_option('22%');submit();d=export();r=d.findall('.//СведТов')[-1];assert r.get('СтТовБезНДС')=='30.02' and r.findtext('СумНал/СумНал')=='6.60' and r.get('СтТовУчНал')=='36.62';assert d.find('.//ВсегоОпл').get('СтТовУчНалВсего')=='2136.62'
    p.locator('#updRows tr').last.get_by_text('Изменить').click();p.locator('#lineQty').fill('4');submit();d=export();assert d.findtext('.//ВсегоОпл/СумНалВсего/СумНал')=='8.80' and d.find('.//ВсегоОпл').get('СтТовУчНалВсего')=='2148.82'
    p.once('dialog',lambda dialog:dialog.dismiss());p.locator('#updRows tr').first.get_by_text('Удалить').click();assert p.locator('#updRows tr').count()==3
    p.once('dialog',lambda dialog:dialog.accept());p.locator('#updRows tr').first.get_by_text('Удалить').click();d=export();assert [r.get('НомСтр') for r in d.findall('.//СведТов')]==['1','2'] and d.find('.//ВсегоОпл').get('СтТовУчНалВсего')=='348.82';click('lineUndo');assert p.locator('#updRows tr').count()==3;click('lineRedo');assert p.locator('#updRows tr').count()==2
    p.screenshot(path=Path(__file__).with_name('upd-lines-demo.png'));b.close();print('PASS: add, edit, mixed VAT, decimal rounding, cancel deletion, delete, renumber, undo/redo, downloaded XML')
