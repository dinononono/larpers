import base64
import os
import re
from datetime import datetime
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
from threading import Thread

from openpyxl import load_workbook
from playwright.sync_api import expect, sync_playwright


ROOT = Path(__file__).resolve().parent.parent
DEMO = ROOT / 'dist' / 'index.html'
FIXTURES = ROOT / 'tests' / 'fixtures'
ORIGINAL = (FIXTURES / 'lee-sample.xlsx').read_bytes()
assert ORIGINAL == base64.b64decode(re.search(r"const DEMO='([^']+)'", DEMO.read_text())[1])
ORIGINAL_ROWS = list(load_workbook(BytesIO(ORIGINAL)).active.values)
SOURCE = ('https://www.epa.gov/system/files/documents/2025-06/'
          'finalma0100153permitmod-2022.pdf#page=2')


def fixture(modify):
    wb = load_workbook(BytesIO(ORIGINAL))
    modify(wb.active)
    result = BytesIO()
    wb.save(result)
    wb.close()
    return result.getvalue()


def verify_export(page, month, expected_filename):
    with page.expect_download() as download:
        page.locator('#approve').click()
    assert download.value.suggested_filename == expected_filename
    wb = load_workbook(BytesIO(Path(download.value.path()).read_bytes()))
    assert wb.sheetnames == ['Monthly Report', 'Permit Change Log']
    rows = list(wb['Monthly Report'].values)
    assert rows == (ORIGINAL_ROWS if month == 'August 2022' else
                    ORIGINAL_ROWS[:1] + [(None,) * 10] + ORIGINAL_ROWS[2:])
    log = dict(wb['Permit Change Log'].values)
    for field, value in {
        'Reporting month': month, 'Permit': 'MA0100153', 'Outfall': '001',
        'Workbook entry': 'Monthly Report!A2:J2', 'Effective date': '2022-09-27',
        'Source': SOURCE, 'Prepared by role': 'Operator', 'Approved by role': 'Reviewer',
        'Decision': ('Keep original entry' if month == 'August 2022' else
                     'Omit monthly average total aluminum entry'),
    }.items():
        assert log[field] == value, (field, log[field])
    assert datetime.fromisoformat(log['Sent for review at']) <= datetime.fromisoformat(log['Approved at'])
    wb.close()


def text_contrast(page, text, background):
    def luminance(css_rgb):
        channels = [int(v) / 255 for v in re.findall(r'\d+', css_rgb)[:3]]
        linear = [v / 12.92 if v <= .04045 else ((v + .055) / 1.055) ** 2.4 for v in channels]
        return sum(v * weight for v, weight in zip(linear, (.2126, .7152, .0722)))

    foreground_rgb = page.locator(text).evaluate('(el) => getComputedStyle(el).color')
    background_rgb = page.locator(background).evaluate('(el) => getComputedStyle(el).backgroundColor')
    lo, hi = sorted((luminance(foreground_rgb), luminance(background_rgb)))
    return (hi + .05) / (lo + .05)


server = ThreadingHTTPServer(('127.0.0.1', 0), partial(SimpleHTTPRequestHandler, directory=DEMO.parent))
Thread(target=server.serve_forever, daemon=True).start()
url = f'http://127.0.0.1:{server.server_port}/{DEMO.name}'

with sync_playwright() as playwright:
    browser = playwright.chromium.launch(executable_path=os.environ.get('WORKBOOK_REVIEW_CHROMIUM'))
    page = browser.new_page(accept_downloads=True, viewport={'width': 1440, 'height': 900})
    errors = []
    page.on('pageerror', lambda error: errors.append(str(error)))
    page.goto(url)
    expect(page).to_have_title('Wastewater permit review')
    assert 'permitdesk' not in page.locator('body').inner_text().lower()
    assert page.evaluate("""async () => {
        const faces = await document.fonts.load('660 54px Montserrat');
        return faces.some(face => face.family === 'Montserrat' && face.status === 'loaded');
    }""")
    for selector in ('h1', '.intro-copy', '#operator', '#month', '#submitReview'):
        assert page.locator(selector).evaluate("(el) => getComputedStyle(el).fontFamily").startswith('Montserrat')
    for selector, minimum in (('#operator', 84), ('#month', 84), ('#submitReview', 64)):
        assert page.locator(selector).bounding_box()['height'] >= minimum
    for copy, surface in (('#submitReview', '#submitReview'), ('#operator small', '#operator'),
                          ('#actionCopy', '#action'), ('#proposed', '#proposed')):
        assert text_contrast(page, copy, surface) >= 4.5, (copy, surface)
    desktop_cards = [item.bounding_box() for item in page.locator('.card').all()]
    assert desktop_cards[0]['y'] == desktop_cards[1]['y']
    assert desktop_cards[1]['x'] - (desktop_cards[0]['x'] + desktop_cards[0]['width']) >= 24
    assert desktop_cards[1]['x'] + desktop_cards[1]['width'] - desktop_cards[0]['x'] >= 1300
    page.locator('#zoom').click()
    proof = page.get_by_role('dialog')
    expect(proof).to_be_visible()
    assert proof.bounding_box()['width'] >= 1200
    expect(proof.get_by_role('button', name='Close')).to_be_focused()
    page.keyboard.press('Escape')
    expect(proof).to_be_hidden()
    page.locator('#reviewer').click()
    expect(page.locator('#actionTitle')).to_have_text('Waiting for the operator')
    for button in ('#approve', '#download'):
        expect(page.locator(button)).to_be_hidden()
    page.locator('#operator').click()
    page.locator('#month').select_option(label='September 2022')
    expect(page.locator('#actionTitle')).to_contain_text('manual check')
    assert text_contrast(page, '#actionCopy', '#action') >= 4.5
    expect(page.locator('#submitReview')).to_be_hidden()
    page.locator('#reviewer').click()
    expect(page.locator('#approve')).to_be_hidden()
    print('PASS: approval requires operator handoff, September is blocked')

    page.locator('#operator').click()
    page.locator('#month').select_option(label='October 2022')
    page.locator('#submitReview').click()
    page.locator('#openReviewer').click()
    page.locator('#sendBack').click()
    expect(page.locator('#actionTitle')).to_have_text('Returned to operator')
    page.locator('#reviewer').click()
    expect(page.locator('#approve')).to_be_hidden()
    page.locator('#operator').click()
    page.locator('#submitReview').click()
    page.locator('#openReviewer').click()
    verify_export(page, 'October 2022', 'lee-2022-10-reviewed.xlsx')
    print('PASS: October return, resend, approval, download, unchanged neighbors and formulas, and audit data')

    page.locator('#operator').click()
    page.locator('#month').select_option(label='August 2022')
    page.locator('#submitReview').click()
    page.locator('#openReviewer').click()
    verify_export(page, 'August 2022', 'lee-2022-08-reviewed.xlsx')
    print('PASS: August still includes the original row and formulas, with an audit log')

    page.locator('#operator').click()
    page.locator('#month').select_option(label='October 2022')
    page.get_by_text('Use different files', exact=True).click()
    page.locator('#xlsx').set_input_files({'name': 'replacement.xlsx', 'mimeType': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'buffer': ORIGINAL})
    expect(page.locator('#submitReview')).to_be_visible()
    page.locator('#reviewer').click()
    expect(page.locator('#download')).to_be_hidden()
    page.locator('#operator').click()
    page.get_by_text('Use different files', exact=True).click()
    for title, mutate in [
        ('No matching row', lambda ws: setattr(ws['D2'], 'value', 'Total mercury')),
        ('Multiple matches', lambda ws: ws.append(ORIGINAL_ROWS[1])),
        ('Readings present', lambda ws: setattr(ws['G2'], 'value', 0)),
        ('Readings present', lambda ws: setattr(ws['H2'], 'value', '=1+1')),
    ]:
        page.locator('#xlsx').set_input_files({'name': 'variant.xlsx', 'mimeType': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'buffer': fixture(mutate)})
        expect(page.locator('#actionTitle')).to_have_text(title)
        expect(page.locator('#submitReview')).to_be_hidden()
    print('PASS: workbook replacement invalidates approval, and missing/duplicate matches and input values/formulas block')

    page.locator('#reset').click()
    page.locator('#pdf').set_input_files({'name': 'mismatch.pdf', 'mimeType': 'application/pdf', 'buffer': b'%PDF-1.7 nonmatching test input'})
    expect(page.locator('#actionTitle')).to_have_text('Source not verified')
    expect(page.locator('#submitReview')).to_be_hidden()
    page.locator('#pdf').set_input_files(FIXTURES / 'lee-amendment.pdf')
    expect(page.locator('#inputMessage')).to_have_text('Verified lee-amendment.pdf.')
    expect(page.locator('#submitReview')).to_be_visible()
    print('PASS: rejects a different PDF and accepts the official EPA amendment')

    phone = browser.new_page(viewport={'width': 390, 'height': 844})
    phone.goto(url)
    operator = phone.locator('#operator')
    phone.keyboard.press('Tab')
    expect(operator).to_be_focused()
    phone.keyboard.press('Tab')
    expect(phone.locator('#reviewer')).to_be_focused()
    phone.keyboard.press('Enter')
    expect(phone.locator('#actionTitle')).to_have_text('Waiting for the operator')
    phone.keyboard.press('Tab')
    expect(phone.locator('#month')).to_be_focused()
    phone.keyboard.press('Tab')
    expect(phone.locator('#zoom')).to_be_focused()
    phone.keyboard.press('Enter')
    expect(phone.get_by_role('dialog')).to_be_visible()
    phone.keyboard.press('Escape')
    expect(phone.get_by_role('dialog')).to_be_hidden()
    expect(phone.locator('#zoom')).to_be_focused()
    boxes = [item.bounding_box() for item in phone.locator('.card').all()]
    assert boxes[0]['y'] + boxes[0]['height'] < boxes[1]['y']
    assert phone.locator('body').evaluate('(body) => body.scrollWidth') == 390
    print('PASS: spaced desktop cards, stacked narrow cards, and keyboard switching and evidence zoom')

    assert not errors, errors
    browser.close()
server.shutdown()
