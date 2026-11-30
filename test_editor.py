"""Offline browser round-trip. Dependencies: Python, playwright, Chrome/Chromium."""
import codecs
from pathlib import Path
from tempfile import TemporaryDirectory
from playwright.sync_api import sync_playwright

HERE = Path(__file__).resolve().parent
original = ("<?xml version='1.0' encoding='UTF-8'?>\r\n"
            "<r xmlns:k='urn:test' id='001'>до<k:x v = '01'/>между<k:x/>после"
            "<!-- keep --><![CDATA[<ok>]]></r>\r\n").encode()
with sync_playwright() as pw, TemporaryDirectory(dir=HERE) as tmp:
    try:
        browser = pw.chromium.launch()
    except Exception:
        browser = pw.chromium.launch(channel='chrome')
    p = browser.new_page(accept_downloads=True)
    p.set_default_timeout(5000)
    p.goto((HERE / 'index.html').as_uri())
    def upload(data):
        p.locator('#file').set_input_files(dict(name='test.xml', mimeType='application/xml', buffer=data))
        p.wait_for_function("document.querySelector('#filename').textContent.startsWith('test.xml')")
    def click(id): p.locator('#'+id).click()
    def download():
        with p.expect_download() as event: click('save')
        path = Path(tmp) / 'download.xml'
        event.value.save_as(path)
        return path.read_bytes()
    upload(codecs.BOM_UTF8 + original)
    click('source'); click('tree')
    assert download() == codecs.BOM_UTF8 + original
    p.get_by_role('button', name='01', exact=True).click()
    p.locator('#value').fill("А & 'Б' < В"); click('apply')
    click('diff'); assert p.locator('#after').text_content() == 'А &amp; &apos;Б&apos; &lt; В'
    click('undo'); assert 'не изменён' in p.locator('#info').text_content()
    click('redo'); data = download()
    assert data == codecs.BOM_UTF8 + original.replace(b"'01'", "'А &amp; &apos;Б&apos; &lt; В'".encode())
    upload(data); p.get_by_role('button', name="А & 'Б' < В", exact=True).wait_for()
    click('source'); p.locator('#raw').fill('<r><x></r>'); click('tree')
    assert p.locator('#raw').is_visible() and p.locator('#info.bad').count()
    p.locator('#raw').fill('<!DOCTYPE root><root/>'); click('save'); assert 'DTD' in p.locator('#info').text_content()
    p.locator('#raw').fill('<root>исправлено</root>'); click('tree'); assert p.locator('#grid').is_visible()
    browser.close()
print('PASS: offline import, unchanged bytes, edit, diff, undo/redo, download/reopen, malformed XML, DTD, repair')
