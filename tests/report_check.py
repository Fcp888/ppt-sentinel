"""Validate the generated offline HTML, including print and 390px layout."""
from pathlib import Path
from playwright.sync_api import sync_playwright
try:
    import pymupdf as fitz
except ImportError:
    import fitz
import sys

root=Path(__file__).resolve().parents[1]
qa=root/'qa'
html=Path(sys.argv[1]).resolve() if len(sys.argv)>1 else qa/'ui-check.html'
with sync_playwright() as pw:
    browser=pw.chromium.launch(channel='msedge',headless=True,
           args=['--disable-background-networking','--disable-extensions','--disable-sync'])
    context=browser.new_context(offline=True,viewport={'width':1260,'height':810})
    page=context.new_page()
    requests=[]
    page.on('request',lambda r:requests.append(r.url))
    page.goto(html.as_uri())
    assert page.locator('h1').count()==1
    assert page.locator('script').count()==0
    assert page.locator('li').count()==6
    assert page.locator('article').count()>=2
    assert page.locator('tbody tr').count()==8
    assert 'SHA-256' in page.locator('footer').inner_text()
    assert not any(x.startswith(('http://','https://')) for x in requests)
    page.screenshot(path=str(qa/'report.png'))
    page.pdf(path=str(qa/'print.pdf'),format='A4',print_background=True,margin=dict(top='12mm',bottom='12mm',left='12mm',right='12mm'))
    page.set_viewport_size({'width':390,'height':840})
    assert page.evaluate('document.documentElement.scrollWidth <= 390')
    page.screenshot(path=str(qa/'mobile-report.png'))
    browser.close()
with fitz.open(qa/'print.pdf') as printed:
    print('Print pages:',len(printed))
    for i,p in enumerate(printed):
        text=p.get_text()
        assert text.strip()
        assert all(b[0]>0 and b[2]<=p.rect.width+1 for b in p.get_text('blocks') if b[6]==0)
        print(i+1,len(text))
print('PASS HTML, mobile, offline, A4')
