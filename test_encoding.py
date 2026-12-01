"""Offline browser import, preview and download of non-UTF-8 documents."""
from pathlib import Path
import codecs
from playwright.sync_api import sync_playwright

with sync_playwright() as pw:
    try: browser = pw.chromium.launch()
    except Exception: browser = pw.chromium.launch(channel='chrome')
    p = browser.new_page(accept_downloads=True)
    p.goto(Path(__file__).with_name('index.html').resolve().as_uri())
    for codec, declaration, bom, choice in [('cp1251','windows-1251',b'','windows-1251'),('koi8-r',None,b'','koi8-r'),('cp866','IBM866',b'','ibm866'),('utf-16-le','UTF-16',codecs.BOM_UTF16_LE,'utf-16le'),('utf-16-be','UTF-16BE',b'','utf-16be')]:
        data = (f'<?xml version="1.0" encoding="{declaration}"?>\r\n' if declaration else '') + '<текст>Ёлка № 3</текст>'.replace(' №', '')
        p.locator('#file').set_input_files(dict(name='source.xml', mimeType='application/xml', buffer=bom+data.encode(codec)))
        p.locator('#encodingDialog').wait_for()
        if declaration: assert p.locator('#encSelect').input_value()==choice
        else: p.locator('#encSelect').select_option(choice)
        assert 'Ёлка' in p.locator('#encPreview').text_content()
        p.locator('#encAccept').click(); assert p.locator('#grid').is_visible()
        with p.expect_download() as e: p.locator('#save').click()
        assert e.value.path().read_bytes().decode('utf-8') == (data.replace(declaration,'UTF-8') if declaration else data)
    browser.close(); print('PASS: CP1251, KOI8-R manual, IBM866, UTF-16LE/BE -> readable preview and correct UTF-8 bytes')
