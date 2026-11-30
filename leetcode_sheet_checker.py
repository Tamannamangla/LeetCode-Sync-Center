#!/usr/bin/env python3
import os, re, sys, time
from getpass import getpass
from pathlib import Path

# Try to use curl_cffi for Cloudflare bypass, fallback to requests
try:
    from curl_cffi import requests
    USE_CURL_CFFI = True
except ImportError:
    import requests
    USE_CURL_CFFI = False

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

USERNAME = 'Tamanna3008_'
INPUT = Path(sys.argv[1]) if len(sys.argv) > 1 else Path('Nelsen DSA Practice Problems.xlsx')
OUTPUT = INPUT.with_name(INPUT.stem + '_ACCOUNT_CHECKED.xlsx')
BASE = 'https://leetcode.com'

def load_env_file():
    env_path = Path('.env')
    if env_path.exists():
        with open(env_path, 'r', encoding='utf-8') as f:
            for line in f:
                line = line.strip()
                if line and not line.startswith('#') and '=' in line:
                    k, v = line.split('=', 1)
                    k, v = k.strip(), v.strip()
                    if k and v and k not in os.environ:
                        os.environ[k] = v

def slug_from_url(url):
    m = re.search(r'leetcode\.com/problems/([^/?#]+)', str(url or ''))
    return m.group(1).lower() if m else ''

def get_session_and_csrf():
    load_env_file()
    session_cookie = os.environ.get('LEETCODE_SESSION', '').strip()
    csrf = os.environ.get('LEETCODE_CSRF', '').strip() or os.environ.get('csrftoken', '').strip()

    if not session_cookie:
        try:
            session_cookie = getpass('LEETCODE_SESSION: ').strip()
        except (EOFError, KeyboardInterrupt):
            raise SystemExit('\nCancelled.')

    if not csrf:
        try:
            csrf = getpass('csrftoken: ').strip()
        except (EOFError, KeyboardInterrupt):
            raise SystemExit('\nCancelled.')

    if not session_cookie or not csrf:
        raise SystemExit('Both cookie values are required.')
    return session_cookie, csrf

def fetch_submissions(session_cookie, csrf):
    cookies = {'LEETCODE_SESSION': session_cookie, 'csrftoken': csrf}
    headers = {
        'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36',
        'Referer': BASE + '/submissions/',
        'Origin': BASE,
        'x-csrftoken': csrf
    }

    accepted_slugs, accepted_titles = set(), set()
    total = 0
    offset = 0

    print("Fetching submissions from LeetCode...")
    while True:
        url = BASE + f'/api/submissions/?offset={offset}&limit=20'
        if USE_CURL_CFFI:
            resp = requests.get(url, cookies=cookies, headers=headers, impersonate='chrome120', timeout=30)
        else:
            resp = requests.get(url, cookies=cookies, headers=headers, timeout=30)

        if resp.status_code in (401, 403):
            raise SystemExit('LeetCode rejected the session (status 403/401). Check cookies or Cloudflare clearance.')
        resp.raise_for_status()

        data = resp.json()
        if not isinstance(data, dict) or 'submissions_dump' not in data:
            raise SystemExit('Could not read submissions; session may have expired.')

        batch = data.get('submissions_dump', [])
        if not batch:
            break

        for sub in batch:
            total += 1
            if str(sub.get('status_display', '')).strip().lower() == 'accepted':
                if sub.get('title_slug'):
                    accepted_slugs.add(str(sub['title_slug']).strip().lower())
                if sub.get('title'):
                    accepted_titles.add(str(sub['title']).strip().lower())

        if not data.get('has_next'):
            break

        offset += 20
        if offset % 100 == 0:
            print(f'Checked {total} submissions...')
        time.sleep(0.2)

    print(f'Finished fetching. Total submissions: {total}. Unique accepted: {len(accepted_slugs)}')
    return accepted_slugs, accepted_titles, total

def process_excel(accepted_slugs, accepted_titles, total, input_path=INPUT, output_path=OUTPUT):
    if not input_path.exists():
        raise SystemExit(f'Cannot find {input_path}.')

    wb = load_workbook(input_path)
    ws = wb[wb.sheetnames[0]]
    header_row = None
    for r in range(1, min(ws.max_row, 15) + 1):
        vals = [str(c.value).strip().lower() if c.value is not None else '' for c in ws[r]]
        if 'problem name' in vals and 'leetcode link' in vals:
            header_row = r
            headers = {v: i + 1 for i, v in enumerate(vals) if v}
            break

    if not header_row:
        raise SystemExit("Couldn't find 'Problem Name' and 'LeetCode Link' columns.")

    check_col, match_col = ws.max_column + 1, ws.max_column + 2
    ws.cell(header_row, check_col, 'Account Verification')
    ws.cell(header_row, match_col, 'Matched By')
    counts = {'Already solved': 0, 'Remaining': 0, 'Needs checking': 0}
    rows_data = []

    for r in range(header_row + 1, ws.max_row + 1):
        name = ws.cell(r, headers['problem name']).value
        link = ws.cell(r, headers['leetcode link']).value
        if not name and not link:
            continue

        slug = slug_from_url(link)
        title = str(name or '').strip().lower()

        if slug and slug in accepted_slugs:
            status, how = 'Already solved', 'Accepted submission (problem slug)'
        elif title and title in accepted_titles:
            status, how = 'Already solved', 'Accepted submission (title)'
        elif slug:
            status, how = 'Remaining', 'No Accepted record found in fetched history'
        else:
            status, how = 'Needs checking', 'Could not identify problem from link'

        ws.cell(r, check_col, status)
        ws.cell(r, match_col, how)
        counts[status] += 1

        color = {'Already solved': 'D9EAD3', 'Remaining': 'FCE4D6', 'Needs checking': 'FFF2CC'}[status]
        ws.cell(r, check_col).fill = PatternFill('solid', fgColor=color)

        rows_data.append({
            'row': r,
            'name': name,
            'link': link,
            'status': status,
            'how': how
        })

    for c in (check_col, match_col):
        ws.cell(header_row, c).font = Font(bold=True)
    ws.column_dimensions[get_column_letter(check_col)].width = 24
    ws.column_dimensions[get_column_letter(match_col)].width = 48

    wb.save(output_path)
    return counts, rows_data

def main():
    session_cookie, csrf = get_session_and_csrf()
    accepted_slugs, accepted_titles, total = fetch_submissions(session_cookie, csrf)
    counts, rows_data = process_excel(accepted_slugs, accepted_titles, total)

    print('\nFinished. Submission records checked:', total)
    for k, v in counts.items():
        print(f'{k}: {v}')
    print('Output:', OUTPUT.resolve())

if __name__ == '__main__':
    main()
