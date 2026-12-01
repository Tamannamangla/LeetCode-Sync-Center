import os
import json
import csv
import re
import threading
import datetime
import time
import base64
import hashlib
import hmac
from pathlib import Path
from flask import Flask, render_template_string, request, jsonify, send_file, Response
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter
import leetcode_sheet_checker as checker
from leetcode_fetcher import fetch_problem_details
from fetchers.codeforces import fetch_cf_problem_details, fetch_cf_user_data, generate_cf_ladder
from fetchers.gfg import fetch_gfg_problem_details, fetch_gfg_user_data
from services.github_sync import (
    LANG_CONFIG,
    normalize_lang_key,
    build_folder_name,
    generate_multi_lang_files,
    refresh_platform_github_map,
    commit_platform_problem_to_github,
)

app = Flask(__name__)

BASE_DIR = Path(__file__).resolve().parent

def load_env():
    env_file = BASE_DIR / '.env'
    if env_file.exists():
        try:
            with open(env_file, 'r', encoding='utf-8') as f:
                for line in f:
                    line = line.strip()
                    if line and not line.startswith('#') and '=' in line:
                        k, v = line.split('=', 1)
                        k, v = k.strip(), v.strip()
                        if k and v:
                            os.environ[k] = v
        except Exception:
            pass

load_env()
STORE_FILE = BASE_DIR / "problems_store.json"
CLASSWORK_FILE = BASE_DIR / "classwork_store.json"
EXCEL_FILE = BASE_DIR / "Nelsen DSA Practice Problems_ACCOUNT_CHECKED.xlsx"
GITHUB_CACHE_FILE = BASE_DIR / "github_cache.json"
META_CACHE_FILE = BASE_DIR / "leetcode_metadata_cache.json"
ALL_SOLVED_FILE = BASE_DIR / "all_leetcode_solved.json"
SUBMISSIONS_CACHE_FILE = BASE_DIR / "submissions_cache.json"
UPLOAD_FOLDER = BASE_DIR / "uploads"
UPLOAD_FOLDER.mkdir(exist_ok=True)

GITHUB_REPO = "Tamannamangla/Programming-Abstractions"
SYNC_SETTINGS_FILE = BASE_DIR / "sync_settings.json"
ALL_PROBLEMS_CACHE_FILE = BASE_DIR / "leetcode_all_problems_cache.json"

PROFILES_FILE = BASE_DIR / "user_profiles.json"
USERS_DIR = BASE_DIR / "users"
USERS_DIR.mkdir(exist_ok=True)

ADMIN_PIN = os.environ.get('ADMIN_PIN', '2026').strip()
ADMIN_SECRET = os.environ.get('ADMIN_SECRET', 'sync_center_super_secret_admin_key_2026').strip()

def get_admin_token():
    return hashlib.sha256(f"{ADMIN_PIN}:{ADMIN_SECRET}".encode('utf-8')).hexdigest()

def is_admin_authenticated():
    from flask import has_request_context, request
    if not has_request_context():
        return True
    
    token = request.cookies.get('admin_token') or request.headers.get('X-Admin-Token')
    if token and hmac.compare_digest(token, get_admin_token()):
        return True
        
    # On local Mac (127.0.0.1), stay authenticated as admin unless explicitly logged out
    if request.remote_addr in ('127.0.0.1', '::1') and request.cookies.get('admin_logged_out') != 'true':
        return True
        
    return False

DEFAULT_PROFILES = {
    "tamanna": {
        "id": "tamanna",
        "name": "Tamanna",
        "leetcode_user": "__Tamanna",
        "github_repo": "Tamannamangla/Programming-Abstractions",
        "codeforces_handle": "Tamanna__",
        "cf_github_repo": "",
        "gfg_handle": "manglasts6e8",
        "gfg_github_repo": "",
        "default_language": "java",
        "is_default": True,
        "is_admin": True,
        "created_at": "2026-11-28 00:00:00"
    },
    "guest": {
        "id": "guest",
        "name": "Guest Practice",
        "leetcode_user": "guest_coder",
        "github_repo": "guest/practice-solutions",
        "codeforces_handle": "",
        "cf_github_repo": "",
        "gfg_handle": "",
        "gfg_github_repo": "",
        "default_language": "java",
        "is_default": False,
        "is_admin": False,
        "created_at": "2026-11-28 00:00:00"
    }
}

def _normalize_profile_fields(prof):
    prof.setdefault('email', '')
    prof.setdefault('bio', '')
    prof.setdefault('google_sub', '')
    prof.setdefault('profile_pin_hash', '')
    prof.setdefault('leetcode_user', '')
    prof.setdefault('github_repo', '')
    prof.setdefault('codeforces_handle', '')
    prof.setdefault('cf_github_repo', '')
    prof.setdefault('gfg_handle', '')
    prof.setdefault('gfg_github_repo', '')
    prof.setdefault('default_language', 'java')
    return prof

def hash_profile_pin(pin):
    pin_str = str(pin or '').strip()
    if not pin_str:
        return ''
    salt = os.urandom(16).hex()
    dk = hashlib.pbkdf2_hmac('sha256', pin_str.encode('utf-8'), salt.encode('utf-8'), 100000).hex()
    return f"{salt}${dk}"

def verify_profile_pin(pin, stored_hash):
    if not stored_hash or '$' not in stored_hash:
        return False
    salt, dk_stored = stored_hash.split('$', 1)
    dk_check = hashlib.pbkdf2_hmac('sha256', str(pin or '').strip().encode('utf-8'), salt.encode('utf-8'), 100000).hex()
    return hmac.compare_digest(dk_check, dk_stored)

def _cleanup_profile_files(pid):
    if pid in ('tamanna', 'guest'):
        return
    for f_path in USERS_DIR.glob(f"{pid}_*"):
        try:
            if f_path.is_file():
                f_path.unlink()
        except Exception:
            pass

def load_profiles():
    if PROFILES_FILE.exists():
        try:
            with open(PROFILES_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
                profs = data.get('profiles', DEFAULT_PROFILES)
                for k, v in DEFAULT_PROFILES.items():
                    if k not in profs:
                        profs[k] = dict(v)
                for k in list(profs.keys()):
                    _normalize_profile_fields(profs[k])
                return profs, data.get('active_profile_id', 'tamanna')
        except Exception:
            pass
    return DEFAULT_PROFILES, 'tamanna'

def save_profiles(profiles, active_id='tamanna'):
    with open(PROFILES_FILE, 'w', encoding='utf-8') as f:
        json.dump({'active_profile_id': active_id, 'profiles': profiles}, f, indent=2)

def get_current_profile_id():
    try:
        from flask import has_request_context, request
        if has_request_context():
            pid = request.args.get('profile') or request.cookies.get('active_profile')
            if request.is_json and request.json:
                pid = pid or request.json.get('profile_id')
            profiles, default_id = load_profiles()
            
            # Security: If requested profile is tamanna, require admin auth
            if pid == 'tamanna':
                if is_admin_authenticated():
                    return 'tamanna'
                return 'guest'
                
            if pid and pid in profiles:
                return pid
                
            # If no pid specified: admin gets tamanna, strangers get guest
            if is_admin_authenticated():
                return 'tamanna'
            return 'guest'
    except Exception:
        pass
    return 'tamanna'

def get_current_profile():
    profiles, _ = load_profiles()
    pid = get_current_profile_id()
    return profiles.get(pid, profiles.get('tamanna', DEFAULT_PROFILES['tamanna']))

def get_profile_credentials(profile_id=None):
    if profile_id is None:
        profile_id = get_current_profile_id()
    profiles, _ = load_profiles()
    p = profiles.get(profile_id, {})
    
    # If tamanna, fall back to .env if not set on profile
    if profile_id == 'tamanna':
        l_sess = p.get('leetcode_session') or os.environ.get('LEETCODE_SESSION', '').strip()
        l_csrf = p.get('leetcode_csrf') or os.environ.get('csrftoken', '').strip() or os.environ.get('LEETCODE_CSRF', '').strip()
        gh_tok = p.get('github_token') or os.environ.get('GITHUB_TOKEN', '').strip()
    else:
        l_sess = p.get('leetcode_session', '').strip()
        l_csrf = p.get('leetcode_csrf', '').strip()
        gh_tok = p.get('github_token', '').strip()

    return {
        'leetcode_session': l_sess,
        'leetcode_csrf': l_csrf,
        'github_token': gh_tok,
        'has_leetcode': bool(l_sess and l_csrf),
        'has_github': bool(gh_tok)
    }

def get_profile_github_token(profile_id=None):
    return get_profile_credentials(profile_id)['github_token']

def get_profile_leetcode_cookies(profile_id=None):
    creds = get_profile_credentials(profile_id)
    return creds['leetcode_session'], creds['leetcode_csrf']

def get_store_file_for(pid=None):
    if pid is None:
        pid = get_current_profile_id()
    if pid == 'tamanna':
        return STORE_FILE
    return USERS_DIR / f"{pid}_problems.json"

def get_classwork_file_for(pid=None):
    if pid is None:
        pid = get_current_profile_id()
    if pid == 'tamanna':
        return CLASSWORK_FILE
    return USERS_DIR / f"{pid}_classwork.json"

def get_excel_file_for(pid=None):
    if pid is None:
        pid = get_current_profile_id()
    if pid == 'tamanna':
        return EXCEL_FILE
    return USERS_DIR / f"{pid}_ACCOUNT_CHECKED.xlsx"

def get_lc_all_solved_file_for(pid=None):
    if pid is None:
        pid = get_current_profile_id()
    if pid == 'tamanna':
        return ALL_SOLVED_FILE
    return USERS_DIR / f"{pid}_lc_all_solved.json"

def get_submissions_cache_file_for(pid=None):
    if pid is None:
        pid = get_current_profile_id()
    if pid == 'tamanna':
        return SUBMISSIONS_CACHE_FILE
    return USERS_DIR / f"{pid}_submissions_cache.json"

def get_cf_queue_file_for(pid=None):
    if pid is None:
        pid = get_current_profile_id()
    return USERS_DIR / f"{pid}_cf_queue.json"

def get_cf_solved_file_for(pid=None):
    if pid is None:
        pid = get_current_profile_id()
    return USERS_DIR / f"{pid}_cf_solved.json"

def get_cf_info_file_for(pid=None):
    if pid is None:
        pid = get_current_profile_id()
    return USERS_DIR / f"{pid}_cf_info.json"

def get_gfg_queue_file_for(pid=None):
    if pid is None:
        pid = get_current_profile_id()
    return USERS_DIR / f"{pid}_gfg_queue.json"

def get_gfg_solved_file_for(pid=None):
    if pid is None:
        pid = get_current_profile_id()
    return USERS_DIR / f"{pid}_gfg_solved.json"

def get_gfg_info_file_for(pid=None):
    if pid is None:
        pid = get_current_profile_id()
    return USERS_DIR / f"{pid}_gfg_info.json"

def _read_json_safe(path, default):
    if path.exists():
        try:
            with open(path, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            pass
    return default

def _write_json_safe(path, data):
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(data, f, indent=2)

def load_cf_queue(pid=None):
    items = _read_json_safe(get_cf_queue_file_for(pid), [])
    for it in items:
        it.setdefault('starred', False)
        it.setdefault('notes', '')
        it.setdefault('stuck_reason', '')
        it.setdefault('account_status', 'Remaining')
    return items

def save_cf_queue(items, pid=None):
    _write_json_safe(get_cf_queue_file_for(pid), items)

def load_cf_solved(pid=None):
    return _read_json_safe(get_cf_solved_file_for(pid), [])

def save_cf_solved(items, pid=None):
    _write_json_safe(get_cf_solved_file_for(pid), items)

def load_cf_info(pid=None):
    return _read_json_safe(get_cf_info_file_for(pid), {})

def save_cf_info(info, pid=None):
    _write_json_safe(get_cf_info_file_for(pid), info)

def load_gfg_queue(pid=None):
    items = _read_json_safe(get_gfg_queue_file_for(pid), [])
    for it in items:
        it.setdefault('starred', False)
        it.setdefault('notes', '')
        it.setdefault('stuck_reason', '')
        it.setdefault('account_status', 'Remaining')
    return items

def save_gfg_queue(items, pid=None):
    _write_json_safe(get_gfg_queue_file_for(pid), items)

def load_gfg_solved(pid=None):
    return _read_json_safe(get_gfg_solved_file_for(pid), [])

def save_gfg_solved(items, pid=None):
    _write_json_safe(get_gfg_solved_file_for(pid), items)

def load_gfg_info(pid=None):
    return _read_json_safe(get_gfg_info_file_for(pid), {})

def save_gfg_info(info, pid=None):
    _write_json_safe(get_gfg_info_file_for(pid), info)

def load_all_problems_cache():
    if ALL_PROBLEMS_CACHE_FILE.exists():
        try:
            with open(ALL_PROBLEMS_CACHE_FILE, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            pass
    return {}

def load_sync_settings():
    if SYNC_SETTINGS_FILE.exists():
        try:
            with open(SYNC_SETTINGS_FILE, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            pass
    return {
        "auto_sync_enabled": True,
        "auto_commit_enabled": False,
        "schedule": "Every midnight (00:00)",
        "webhook_key": "sync_auto_prod_key",
        "last_sync_time": "Never",
        "last_sync_status": "Idle",
        "last_sync_message": "Midnight scheduler active. Ready to sync daily at 00:00.",
        "history": []
    }

def save_sync_settings(settings):
    with open(SYNC_SETTINGS_FILE, 'w', encoding='utf-8') as f:
        json.dump(settings, f, indent=2)

def update_env_variable(key, value):
    env_path = BASE_DIR / ".env"
    lines = []
    found = False
    if env_path.exists():
        with open(env_path, 'r', encoding='utf-8') as f:
            lines = f.readlines()
    new_lines = []
    for line in lines:
        if line.strip().startswith(f"{key}="):
            new_lines.append(f"{key}={value}\n")
            found = True
        else:
            new_lines.append(line)
    if not found:
        new_lines.append(f"{key}={value}\n")
    with open(env_path, 'w', encoding='utf-8') as f:
        f.writelines(new_lines)
    os.environ[key] = value

def get_heatmap_data(platform_filter='combined', pid=None):
    date_counts = {}

    if platform_filter in ('combined', 'lc'):
        lc_solved = load_all_solved_leetcode(pid)
        for it in lc_solved:
            ts = it.get('timestamp')
            if ts:
                d = datetime.datetime.fromtimestamp(ts).date()
                date_counts[d] = date_counts.get(d, 0) + 1

    if platform_filter in ('combined', 'cf'):
        cf_solved = load_cf_solved(pid)
        for it in cf_solved:
            ts = it.get('timestamp')
            if ts:
                d = datetime.datetime.fromtimestamp(ts).date()
                date_counts[d] = date_counts.get(d, 0) + 1

    today = datetime.date.today()

    cur_streak = 0
    check_d = today
    while check_d in date_counts and date_counts[check_d] > 0:
        cur_streak += 1
        check_d -= datetime.timedelta(days=1)
    if cur_streak == 0:
        check_d = today - datetime.timedelta(days=1)
        while check_d in date_counts and date_counts[check_d] > 0:
            cur_streak += 1
            check_d -= datetime.timedelta(days=1)

    max_streak = 0
    all_sorted_dates = sorted(date_counts.keys())
    streak = 0
    for i, d in enumerate(all_sorted_dates):
        if i == 0 or d == all_sorted_dates[i-1] + datetime.timedelta(days=1):
            streak += 1
        else:
            streak = 1
        if streak > max_streak:
            max_streak = streak

    peak_day_val = max(date_counts.values()) if date_counts else 0

    # 12-Week Rolling Velocity Bars
    def sun_weekday(d):
        return (d.weekday() + 1) % 7
    cur_week_end = today + datetime.timedelta(days=(6 - sun_weekday(today)))
    weeks_count = 12
    start_week = cur_week_end - datetime.timedelta(days=(weeks_count * 7) - 1)

    weekly_bars = []
    w_cursor = start_week
    for w in range(weeks_count):
        w_end = w_cursor + datetime.timedelta(days=6)
        w_cnt = 0
        w_active_days = 0
        day_cursor = w_cursor
        while day_cursor <= w_end:
            cnt = date_counts.get(day_cursor, 0)
            w_cnt += cnt
            if cnt > 0:
                w_active_days += 1
            day_cursor += datetime.timedelta(days=1)
        
        label = f"{w_cursor.strftime('%b %d')} - {w_end.strftime('%b %d')}"
        short_label = f"{w_cursor.strftime('%b %d')}"
        weekly_bars.append({
            'week_index': w,
            'label': label,
            'short_label': short_label,
            'count': w_cnt,
            'active_days': w_active_days,
            'avg_per_active_day': round(w_cnt / w_active_days, 1) if w_active_days > 0 else 0,
            'is_current': (w_cursor <= today <= w_end)
        })
        w_cursor += datetime.timedelta(days=7)

    max_week_cnt = max((b['count'] for b in weekly_bars), default=1) or 1
    for b in weekly_bars:
        b['bar_percent'] = min(100, max(8, int((b['count'] / max_week_cnt) * 100))) if b['count'] > 0 else 0

    # 30-Day Daily Sprint Strip
    daily_sprint = []
    for i in range(29, -1, -1):
        d = today - datetime.timedelta(days=i)
        cnt = date_counts.get(d, 0)
        daily_sprint.append({
            'date': d.strftime('%Y-%m-%d'),
            'day_name': d.strftime('%a'),
            'day_initial': d.strftime('%a')[0],
            'day_num': d.strftime('%d'),
            'formatted': d.strftime('%a, %b %d, %Y'),
            'count': cnt,
            'is_today': (d == today)
        })

    # Weekday Distribution (Mon..Sun)
    weekday_order = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun']
    weekday_map = {w: 0 for w in weekday_order}
    for d, cnt in date_counts.items():
        weekday_map[d.strftime('%a')] += cnt
    max_wd_cnt = max(weekday_map.values()) if weekday_map else 1
    total_submissions = sum(weekday_map.values())
    weekday_stats = []
    peak_weekday = None
    peak_weekday_cnt = -1
    for w in weekday_order:
        cnt = weekday_map[w]
        if cnt > peak_weekday_cnt:
            peak_weekday_cnt = cnt
            peak_weekday = w
        pct = round((cnt / total_submissions * 100), 1) if total_submissions > 0 else 0
        bar_pct = int((cnt / max_wd_cnt) * 100) if max_wd_cnt > 0 else 0
        weekday_stats.append({
            'day': w,
            'count': cnt,
            'percentage': pct,
            'bar_percent': bar_pct,
            'is_peak': False
        })
    for ws in weekday_stats:
        if ws['day'] == peak_weekday:
            ws['is_peak'] = True

    # Monthly Milestones
    monthly_map = {}
    for d, cnt in date_counts.items():
        m_key = d.strftime('%Y-%m')
        m_name = d.strftime('%B %Y')
        if m_key not in monthly_map:
            monthly_map[m_key] = {'name': m_name, 'count': 0, 'active_days': 0}
        monthly_map[m_key]['count'] += cnt
        monthly_map[m_key]['active_days'] += 1

    sorted_months = sorted(monthly_map.items(), reverse=True)[:6]
    monthly_milestones = []
    total_all = sum(date_counts.values()) or 1
    for m_key, m_info in sorted_months:
        monthly_milestones.append({
            'name': m_info['name'],
            'count': m_info['count'],
            'active_days': m_info['active_days'],
            'pct_of_total': round((m_info['count'] / total_all) * 100, 1)
        })

    return {
        'current_streak': cur_streak,
        'longest_streak': max_streak,
        'active_days': len(date_counts),
        'total_submissions_6m': sum(date_counts.values()),
        'peak_day_velocity': peak_day_val,
        'weekly_bars': weekly_bars,
        'daily_sprint': daily_sprint,
        'weekday_stats': weekday_stats,
        'peak_weekday': peak_weekday,
        'peak_weekday_cnt': peak_weekday_cnt,
        'monthly_milestones': monthly_milestones,
        'weeks': [],
        'months_labels': []
    }

def generate_problem_files(slug, title, topic, difficulty):
    details, _ = fetch_problem_details(slug)
    all_cache = load_all_problems_cache()
    slug_to_id = {v['slug']: int(v['id']) for v in all_cache.values() if 'slug' in v and 'id' in v}
    num = (details.get('number') if details else None) or slug_to_id.get(slug) or 1
    folder_name = f"{num:04d}-{slug}"

    tags_str = ", ".join(details.get('tags', [])) if (details and details.get('tags')) else (topic or 'Algorithms')
    desc_html = details.get('content', '') if details else ''

    desc_clean = desc_html
    desc_clean = re.sub(r'</?(p|div|ul|ol|li)[^>]*>', '\n', desc_clean)
    desc_clean = re.sub(r'<code>(.*?)</code>', r'`\1`', desc_clean)
    desc_clean = re.sub(r'<strong>(.*?)</strong>', r'**\1**', desc_clean)
    desc_clean = re.sub(r'<em>(.*?)</em>', r'*\1*', desc_clean)
    desc_clean = re.sub(r'&nbsp;', ' ', desc_clean)
    desc_clean = re.sub(r'&lt;', '<', desc_clean)
    desc_clean = re.sub(r'&gt;', '>', desc_clean)
    desc_clean = re.sub(r'&amp;', '&', desc_clean)
    desc_clean = re.sub(r'\n{3,}', '\n\n', desc_clean).strip()
    if not desc_clean:
        desc_clean = f"Problem statement available on LeetCode: https://leetcode.com/problems/{slug}/"

    readme = f"# {num}. {title}\n\n"
    readme += f"**Difficulty:** `{difficulty or 'Medium'}`  \n"
    readme += f"**Topics:** `{tags_str}`  \n"
    readme += f"**LeetCode URL:** [Problem Link](https://leetcode.com/problems/{slug}/)\n\n"
    readme += f"## Problem Statement\n\n{desc_clean}\n\n"
    readme += f"## Solution\n\nRefer to `{folder_name}.java` in this directory.\n"

    java_code = f"// Problem: {num}. {title}\n"
    java_code += f"// LeetCode Link: https://leetcode.com/problems/{slug}/\n"
    java_code += f"// Difficulty: {difficulty or 'Medium'}\n"
    java_code += f"// Topic: {tags_str}\n\n"
    java_code += "class Solution {\n"
    java_code += "    // Solution synced from LeetCode via Sync Center\n"
    java_code += "}\n"

    return folder_name, readme, java_code

def commit_problem_to_github(slug, title, topic, difficulty, token=None, repo=None, lang=None):
    if not token:
        token = get_profile_github_token()
    if not token:
        return False, "GitHub Personal Access Token is required to commit directly to repository. Please set your token in Profile Settings."

    if not repo:
        repo = get_profile_github_repo()

    if not lang:
        cur = get_current_profile()
        lang = cur.get('default_language', 'java')

    details, _ = fetch_problem_details(slug)
    all_cache = load_all_problems_cache()
    slug_to_id = {v['slug']: int(v['id']) for v in all_cache.values() if 'slug' in v and 'id' in v}
    num = (details.get('number') if details else None) or slug_to_id.get(slug) or 1
    tags_str = ", ".join(details.get('tags', [])) if (details and details.get('tags')) else (topic or 'Algorithms')
    desc_html = details.get('content', '') if details else ''
    desc_clean = re.sub(r'</?(p|div|ul|ol|li)[^>]*>', '\n', desc_html)
    desc_clean = re.sub(r'<code>(.*?)</code>', r'`\1`', desc_clean)
    desc_clean = re.sub(r'<strong>(.*?)</strong>', r'**\1**', desc_clean)
    desc_clean = re.sub(r'<em>(.*?)</em>', r'*\1*', desc_clean)
    desc_clean = re.sub(r'&nbsp;', ' ', desc_clean)
    desc_clean = re.sub(r'&lt;', '<', desc_clean)
    desc_clean = re.sub(r'&gt;', '>', desc_clean)
    desc_clean = re.sub(r'&amp;', '&', desc_clean)
    desc_clean = re.sub(r'\n{3,}', '\n\n', desc_clean).strip()

    succ, msg, _, _ = commit_platform_problem_to_github(
        platform='lc',
        identifier=str(num),
        slug=slug,
        title=title,
        topic=tags_str,
        difficulty=difficulty or 'Medium',
        link=f"https://leetcode.com/problems/{slug}/",
        token=token,
        repo=repo,
        lang=lang,
        desc_text=desc_clean,
    )
    if succ:
        refresh_platform_github_map_for('lc')
    return succ, msg

def perform_full_sync(source='Scheduler'):
    settings = load_sync_settings()
    sync_entry = {
        'timestamp': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'source': source,
        'status': 'Running',
        'details': ''
    }
    creds = get_profile_credentials()
    if not creds['has_leetcode']:
        sync_entry['status'] = 'Skipped'
        sync_entry['details'] = 'LeetCode session cookies not configured for this profile (Manual Mode). Questions can be toggled manually with 1 click.'
        settings['last_sync_time'] = sync_entry['timestamp']
        settings['last_sync_status'] = 'Skipped'
        settings['last_sync_message'] = sync_entry['details']
        settings.setdefault('history', []).insert(0, sync_entry)
        settings['history'] = settings['history'][:20]
        save_sync_settings(settings)
        return sync_entry

    try:
        session_cookie, csrf = creds['leetcode_session'], creds['leetcode_csrf']
        slugs, titles, total = checker.fetch_submissions(session_cookie, csrf)
        save_cached_submissions(slugs, titles, total)

        problems = load_store()
        for p in problems:
            status, matched_by = match_problem(p['name'], p['link'], slugs, titles)
            p['account_status'] = status
            p['matched_by'] = matched_by
        save_store(problems)

        cw_problems = load_classwork()
        for cw in cw_problems:
            cw_slug = cw.get('slug', '')
            if cw_slug in slugs:
                cw['account_status'] = 'Already solved'
        save_classwork(cw_problems)

        gh_map = refresh_github_map()

        committed_count = 0
        if settings.get('auto_commit_enabled'):
            token = creds['github_token']
            if token:
                for p in problems:
                    if p.get('account_status') == 'Already solved':
                        p_slug = checker.slug_from_url(p.get('link', ''))
                        if p_slug and p_slug not in gh_map:
                            succ, _ = commit_problem_to_github(p_slug, p.get('name', ''), p.get('topic', ''), p.get('difficulty', ''), token)
                            if succ:
                                committed_count += 1
                if committed_count > 0:
                    gh_map = refresh_github_map()

        now_str = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        settings['last_sync_time'] = now_str
        settings['last_sync_status'] = 'Success'
        msg = f"Synced {total} submissions from LeetCode. GitHub refreshed ({len(gh_map)} folders in repo)."
        if committed_count > 0:
            msg += f" Auto-committed {committed_count} missing problem(s) to repo."
        settings['last_sync_message'] = msg
        sync_entry['status'] = 'Success'
        sync_entry['details'] = msg
    except Exception as e:
        now_str = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        settings['last_sync_time'] = now_str
        settings['last_sync_status'] = 'Error'
        settings['last_sync_message'] = f"Sync failed: {str(e)}"
        sync_entry['status'] = 'Error'
        sync_entry['details'] = str(e)

    settings.setdefault('history', []).insert(0, sync_entry)
    settings['history'] = settings['history'][:20]
    save_sync_settings(settings)
    return sync_entry

def auto_sync_worker():
    last_midnight_checked = None
    while True:
        try:
            time.sleep(30)
            settings = load_sync_settings()
            if not settings.get('auto_sync_enabled', False):
                continue
            now = datetime.datetime.now()
            today_str = now.strftime('%Y-%m-%d')
            if now.hour == 0 and last_midnight_checked != today_str:
                last_midnight_checked = today_str
                perform_full_sync(source='Midnight Cron')
        except Exception as e:
            print("Auto-sync background error:", e)

# Start background thread automatically
threading.Thread(target=auto_sync_worker, daemon=True).start()


def load_cached_submissions(profile_id=None):
    s_file = get_submissions_cache_file_for(profile_id)
    if s_file.exists():
        try:
            with open(s_file, 'r', encoding='utf-8') as f:
                data = json.load(f)
                return set(data.get('slugs', [])), set(data.get('titles', [])), data.get('total', 0)
        except Exception:
            pass
    return set(), set(), 0

def save_cached_submissions(slugs, titles, total, profile_id=None):
    s_file = get_submissions_cache_file_for(profile_id)
    with open(s_file, 'w', encoding='utf-8') as f:
        json.dump({'slugs': list(slugs), 'titles': list(titles), 'total': total}, f, indent=2)

def normalize_topic(topic_str):
    if not topic_str:
        return 'General'
    t = str(topic_str).strip()
    tl = t.lower()
    
    if tl in ['array', 'arrays']:
        return 'Arrays'
    elif tl in ['string', 'strings']:
        return 'Strings'
    elif tl in ['tree', 'trees', 'binary tree', 'binary search tree']:
        return 'Trees'
    elif tl in ['heap', 'priority queue', 'priority queue / heap']:
        return 'Priority Queue / Heap'
    elif tl in ['linked list', 'linkedlist']:
        return 'Linked List'
    elif tl in ['linkedhashmap']:
        return 'LinkedHashMap'
    elif tl in ['arraylist']:
        return 'ArrayList'
    elif tl in ['hash table', 'hashmap', 'hashtable', 'map']:
        return 'HashMap'
    elif tl in ['hashset', 'set']:
        return 'HashSet'
    elif tl in ['stack']:
        return 'Stack'
    elif tl in ['dfs', 'depth-first search', 'depth first search']:
        return 'DFS'
    elif tl in ['bfs', 'breadth-first search', 'breadth first search']:
        return 'BFS'
    elif tl in ['dynamic programming', 'dp']:
        return 'Dynamic Programming'
    elif tl in ['math', 'mathematics']:
        return 'Math'
    elif tl in ['database', 'sql']:
        return 'Database'
    elif tl in ['recursion']:
        return 'Recursion'
    elif tl in ['backtracking']:
        return 'Backtracking'
    elif tl in ['graphs', 'graph']:
        return 'Graphs'
    elif tl in ['bit manipulation']:
        return 'Bit Manipulation'
    elif tl in ['binary search']:
        return 'Binary Search'
    elif tl in ['divide and conquer']:
        return 'Divide and Conquer'
    elif tl in ['two pointers']:
        return 'Two Pointers'
    elif tl in ['greedy']:
        return 'Greedy'
    elif tl in ['trie']:
        return 'Trie'
    return t.title()

def clean_lang_name(lang_str):
    if not lang_str:
        return 'Java'
    l = str(lang_str).lower().strip()
    if 'python' in l:
        return 'Python'
    elif l == 'cpp':
        return 'C++'
    elif l == 'mysql':
        return 'MySQL'
    elif l == 'java':
        return 'Java'
    elif l in ['javascript', 'js']:
        return 'JavaScript'
    elif l in ['typescript', 'ts']:
        return 'TypeScript'
    return l.capitalize()

def get_profile_github_repo(profile_id=None):
    if profile_id is None:
        profile_id = get_current_profile_id()
    profiles, _ = load_profiles()
    p = profiles.get(profile_id, {})
    return p.get('github_repo') or (GITHUB_REPO if profile_id == 'tamanna' else '')

def get_platform_github_repo(platform='lc', profile_id=None):
    if profile_id is None:
        profile_id = get_current_profile_id()
    profiles, _ = load_profiles()
    p = profiles.get(profile_id, {})
    if platform == 'cf':
        return p.get('cf_github_repo', '').strip()
    if platform == 'gfg':
        return p.get('gfg_github_repo', '').strip()
    return p.get('github_repo') or (GITHUB_REPO if profile_id == 'tamanna' else '')

def get_github_cache_file(profile_id=None, platform='lc'):
    if profile_id is None:
        profile_id = get_current_profile_id()
    if platform == 'cf':
        return USERS_DIR / f"{profile_id}_cf_github_cache.json"
    if platform == 'gfg':
        return USERS_DIR / f"{profile_id}_gfg_github_cache.json"
    if profile_id == 'tamanna':
        return GITHUB_CACHE_FILE
    return USERS_DIR / f"{profile_id}_github_cache.json"

def load_platform_github_map(platform='lc', profile_id=None):
    c_file = get_github_cache_file(profile_id, platform=platform)
    return _read_json_safe(c_file, {})

def load_github_map(profile_id=None):
    return load_platform_github_map('lc', profile_id)

def refresh_platform_github_map_for(platform='lc', profile_id=None):
    if profile_id is None:
        profile_id = get_current_profile_id()
    repo = get_platform_github_repo(platform, profile_id)
    c_file = get_github_cache_file(profile_id, platform=platform)
    token = get_profile_github_token(profile_id)
    return refresh_platform_github_map(repo, c_file, platform=platform, token=token)

def refresh_github_map(profile_id=None):
    return refresh_platform_github_map_for('lc', profile_id)

def load_metadata_cache():
    if META_CACHE_FILE.exists():
        try:
            with open(META_CACHE_FILE, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            pass
    return {}

def load_all_solved_leetcode(profile_id=None):
    f_path = get_lc_all_solved_file_for(profile_id)
    if f_path.exists():
        try:
            with open(f_path, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            pass
    return []

def load_store(profile_id=None):
    if profile_id is None:
        profile_id = get_current_profile_id()
    s_file = get_store_file_for(profile_id)
    if s_file.exists():
        try:
            with open(s_file, 'r', encoding='utf-8') as f:
                probs = json.load(f)
                for p in probs:
                    p.setdefault('starred', False)
                    p.setdefault('notes', '')
                    p.setdefault('stuck_reason', '')
                return probs
        except Exception:
            pass
    # If custom user profile without existing store, initialize from default store with clean Remaining status
    if profile_id != 'tamanna' and STORE_FILE.exists():
        try:
            with open(STORE_FILE, 'r', encoding='utf-8') as f:
                base_probs = json.load(f)
                user_probs = []
                for p in base_probs:
                    cp = dict(p)
                    cp['status'] = 'Remaining'
                    cp['account_status'] = 'Remaining'
                    cp['starred'] = False
                    cp['notes'] = ''
                    cp['stuck_reason'] = ''
                    cp['matched_by'] = ''
                    user_probs.append(cp)
                save_store(user_probs, profile_id)
                return user_probs
        except Exception:
            pass
    return []

def save_store(problems, profile_id=None):
    if profile_id is None:
        profile_id = get_current_profile_id()
    s_file = get_store_file_for(profile_id)
    with open(s_file, 'w', encoding='utf-8') as f:
        json.dump(problems, f, indent=2)
    export_to_excel(problems, load_classwork(profile_id), output_path=get_excel_file_for(profile_id))

def load_classwork(profile_id=None):
    if profile_id is None:
        profile_id = get_current_profile_id()
    c_file = get_classwork_file_for(profile_id)
    if c_file.exists():
        try:
            with open(c_file, 'r', encoding='utf-8') as f:
                cw = json.load(f)
                for p in cw:
                    p.setdefault('starred', False)
                    p.setdefault('notes', '')
                    p.setdefault('stuck_reason', '')
                return cw
        except Exception:
            pass
    return []

def save_classwork(classwork_list, profile_id=None):
    if profile_id is None:
        profile_id = get_current_profile_id()
    c_file = get_classwork_file_for(profile_id)
    with open(c_file, 'w', encoding='utf-8') as f:
        json.dump(classwork_list, f, indent=2)
    export_to_excel(load_store(profile_id), classwork_list, output_path=get_excel_file_for(profile_id))

def export_to_excel(problems, classwork=None, output_path=EXCEL_FILE):
    github_map = load_github_map()
    wb = Workbook()
    
    # 1. Practice Problems Tab
    ws1 = wb.active
    ws1.title = "Practice_Problems"

    headers1 = [
        "Sr. No.", "Problem Name", "LeetCode Link", "Topic", 
        "Difficulty", "Status", "Stuck / Notes", "Matched By", 
        "GitHub Repo Status", "GitHub Link", "Starred", "Notes"
    ]
    ws1.append(headers1)

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    thin = Side(border_style="thin", color="D9D9D9")
    border = Border(top=thin, left=thin, right=thin, bottom=thin)

    for col_num in range(1, len(headers1) + 1):
        cell = ws1.cell(row=1, column=col_num)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for idx, p in enumerate(problems, 1):
        status = p.get('account_status', 'Remaining')
        slug = checker.slug_from_url(p.get('link', ''))
        gh_info = github_map.get(slug)
        if status == 'Already solved':
            gh_status = "In Repo" if gh_info else "Missing in Repo"
            gh_url = gh_info['url'] if gh_info else ""
        else:
            gh_status = "In Repo" if gh_info else "-"
            gh_url = gh_info['url'] if gh_info else ""

        row_vals = [
            idx,
            p.get('name', ''),
            p.get('link', ''),
            p.get('topic', 'Other'),
            p.get('difficulty', 'Medium'),
            status,
            p.get('stuck_reason', ''),
            p.get('matched_by', '-'),
            gh_status,
            gh_url,
            "Yes" if p.get('starred') else "No",
            p.get('notes', '')
        ]
        ws1.append(row_vals)
        r = idx + 1
        
        if status == 'Already solved':
            color_hex = 'D9EAD3'
        elif status == 'Not able to solve':
            color_hex = 'FADBD8'
        elif status == 'Remaining':
            color_hex = 'FCE4D6'
        else:
            color_hex = 'FFF2CC'
        ws1.cell(r, 6).fill = PatternFill('solid', fgColor=color_hex)
        
        if gh_status == "In Repo":
            ws1.cell(r, 9).fill = PatternFill('solid', fgColor='D9EAD3')
        elif gh_status == "Missing in Repo":
            ws1.cell(r, 9).fill = PatternFill('solid', fgColor='FCE4D6')

        for c in range(1, len(headers1) + 1):
            ws1.cell(r, c).border = border
            if c in (1, 5, 6, 9, 11):
                ws1.cell(r, c).alignment = Alignment(horizontal="center")

    widths1 = [10, 38, 45, 20, 14, 22, 35, 24, 22, 50, 12, 40]
    for i, w in enumerate(widths1, 1):
        ws1.column_dimensions[get_column_letter(i)].width = w

    # 2. Classwork Assignments Tab
    if classwork:
        ws2 = wb.create_sheet(title="Classwork_Assignments")
        headers2 = [
            "LeetCode #", "Problem Name", "Class Tag", "Topic", 
            "Difficulty", "Status", "Why Not Solved", "GitHub Status", "LeetCode URL"
        ]
        ws2.append(headers2)
        for col_num in range(1, len(headers2) + 1):
            cell = ws2.cell(row=1, column=col_num)
            cell.font = header_font
            cell.fill = PatternFill(start_color="333f48", end_color="333f48", fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for idx, cw in enumerate(classwork, 1):
            st = cw.get('account_status', 'Remaining')
            ws2.append([
                cw.get('number', ''),
                cw.get('title', ''),
                cw.get('tag', 'Classwork'),
                cw.get('topic', 'General'),
                cw.get('difficulty', 'Medium'),
                st,
                cw.get('stuck_reason', ''),
                "In Repo" if cw.get('gh_status') == 'in_repo' else ("Missing" if st == 'Already solved' else "-"),
                cw.get('link', '')
            ])
            r = idx + 1
            c_hex = 'D9EAD3' if st == 'Already solved' else ('FADBD8' if st == 'Not able to solve' else 'FCE4D6')
            ws2.cell(r, 6).fill = PatternFill('solid', fgColor=c_hex)
            for c in range(1, len(headers2) + 1):
                ws2.cell(r, c).border = border

        widths2 = [14, 38, 20, 20, 14, 20, 35, 18, 45]
        for i, w in enumerate(widths2, 1):
            ws2.column_dimensions[get_column_letter(i)].width = w

    wb.save(output_path)

def match_problem(name, link, accepted_slugs, accepted_titles):
    slug = checker.slug_from_url(link)
    title = str(name or '').strip().lower()

    if slug and slug in accepted_slugs:
        return 'Already solved', 'Accepted submission (problem slug)'
    elif title and title in accepted_titles:
        return 'Already solved', 'Accepted submission (title)'
    elif slug:
        return 'Remaining', 'No Accepted record found in fetched history'
    else:
        return 'Needs checking', 'Could not identify problem from link'

HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="en" data-theme="dark">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>SyncCenter — LeetCode & GitHub Workspace</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
  <style>
    :root {
      --font-sans: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
      --font-mono: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace;
      --transition: all 0.15s cubic-bezier(0.16, 1, 0.3, 1);
      --radius-sm: 6px;
      --radius-md: 8px;
      --radius-lg: 12px;
      --radius-xl: 16px;
    }

    [data-theme="dark"] {
      --bg: #090a0f;
      --surface: #0e1017;
      --card: #12151f;
      --card-bg: #12151f;
      --card-sub: #171b26;
      --card-hover: #1c2130;
      --bg-hover: #1c2130;
      --border: rgba(255, 255, 255, 0.08);
      --border-subtle: rgba(255, 255, 255, 0.04);
      --text: #f3f4f6;
      --text-muted: #9ca3af;
      --text-dim: #6b7280;
      --primary: #38bdf8;
      --primary-hover: #0284c7;
      --primary-subtle: rgba(56, 189, 248, 0.1);
      --accent: #38bdf8;
      --accent-hover: #0284c7;
      --success: #34d399;
      --success-subtle: rgba(52, 211, 153, 0.1);
      --warning: #fbbf24;
      --warning-subtle: rgba(251, 191, 36, 0.1);
      --danger: #f87171;
      --danger-subtle: rgba(248, 113, 113, 0.1);
      --purple: #c084fc;
      --purple-subtle: rgba(192, 132, 252, 0.1);
      --gold: #facc15;
      --input-bg: #0c0e14;
      --shadow-sm: 0 1px 2px rgba(0,0,0,0.4);
      --shadow: 0 10px 30px rgba(0,0,0,0.5);
      --glass: rgba(18, 21, 31, 0.92);
    }

    [data-theme="light"] {
      --bg: #f8fafc;
      --surface: #f1f5f9;
      --card: #ffffff;
      --card-bg: #ffffff;
      --card-sub: #f8fafc;
      --card-hover: #f1f5f9;
      --bg-hover: #f1f5f9;
      --border: #e2e8f0;
      --border-subtle: #f1f5f9;
      --text: #0f172a;
      --text-muted: #64748b;
      --text-dim: #94a3b8;
      --primary: #0284c7;
      --primary-hover: #0369a1;
      --primary-subtle: rgba(2, 132, 199, 0.08);
      --accent: #0284c7;
      --accent-hover: #0369a1;
      --success: #059669;
      --success-subtle: #ecfdf5;
      --warning: #d97706;
      --warning-subtle: #fffbeb;
      --danger: #dc2626;
      --danger-subtle: #fef2f2;
      --purple: #9333ea;
      --purple-subtle: #faf5ff;
      --gold: #b45309;
      --input-bg: #ffffff;
      --shadow-sm: 0 1px 3px rgba(0,0,0,0.06);
      --shadow: 0 10px 25px -5px rgba(0,0,0,0.08);
      --glass: rgba(255, 255, 255, 0.95);
    }

    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      font-family: var(--font-sans);
      background: var(--bg);
      color: var(--text);
      min-height: 100vh;
      padding: 1.5rem 1.75rem 4rem;
      transition: background 0.2s ease, color 0.2s ease;
      line-height: 1.5;
      -webkit-font-smoothing: antialiased;
    }
    .container { max-width: 1440px; margin: 0 auto; }

    /* Top Brand Bar */
    .top-bar {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 1.5rem;
      flex-wrap: wrap;
      gap: 1.25rem;
      padding-bottom: 1.25rem;
      border-bottom: 1px solid var(--border);
    }
    .brand-section {
      display: flex;
      align-items: center;
      gap: 1rem;
    }
    .brand-logo {
      width: 34px;
      height: 34px;
      border-radius: var(--radius-md);
      background: linear-gradient(135deg, #0284c7, #6366f1);
      display: flex;
      align-items: center;
      justify-content: center;
      color: #fff;
      font-weight: 700;
      font-size: 0.95rem;
      letter-spacing: -0.05em;
    }
    .brand h1 {
      font-size: 1.25rem;
      font-weight: 700;
      letter-spacing: -0.02em;
      color: var(--text);
    }
    .brand-meta {
      display: flex;
      align-items: center;
      gap: 0.5rem;
      margin-top: 0.2rem;
      font-size: 0.8rem;
      color: var(--text-dim);
    }
    .badge-account {
      background: var(--card-sub);
      border: 1px solid var(--border);
      padding: 0.15rem 0.5rem;
      border-radius: var(--radius-sm);
      font-size: 0.76rem;
      font-weight: 500;
      color: var(--text-muted);
    }
    .badge-account strong { color: var(--text); }
    .badge-account a { color: var(--primary); text-decoration: none; font-weight: 600; }
    .badge-account a:hover { text-decoration: underline; }

    .header-actions {
      display: flex;
      gap: 0.5rem;
      align-items: center;
      flex-wrap: wrap;
    }

    /* Buttons */
    .btn {
      padding: 0.48rem 0.9rem;
      border-radius: var(--radius-md);
      font-weight: 600;
      font-size: 0.82rem;
      cursor: pointer;
      border: 1px solid transparent;
      display: inline-flex;
      align-items: center;
      gap: 0.4rem;
      transition: var(--transition);
      font-family: var(--font-sans);
      text-decoration: none;
      line-height: 1.25;
      user-select: none;
    }
    .btn-primary {
      background: var(--primary);
      color: #fff;
      border-color: var(--primary);
    }
    .btn-primary:hover {
      background: var(--primary-hover);
      transform: translateY(-1px);
    }
    .btn-secondary {
      background: var(--card);
      color: var(--text);
      border-color: var(--border);
    }
    .btn-secondary:hover {
      background: var(--card-hover);
      border-color: var(--primary);
    }
    .btn-danger {
      background: var(--danger-subtle);
      color: var(--danger);
      border-color: rgba(239, 68, 68, 0.3);
    }
    .btn-danger:hover {
      background: var(--danger);
      color: #fff;
    }
    .btn-ghost {
      background: transparent;
      color: var(--text-muted);
      border-color: transparent;
    }
    .btn-ghost:hover {
      background: var(--card-hover);
      color: var(--text);
    }

    .theme-toggle-btn {
      background: var(--card);
      border: 1px solid var(--border);
      color: var(--text-muted);
      font-size: 0.8rem;
      font-weight: 600;
      padding: 0.45rem 0.8rem;
      border-radius: var(--radius-md);
      display: flex;
      align-items: center;
      gap: 0.35rem;
      cursor: pointer;
      transition: var(--transition);
      font-family: var(--font-sans);
    }
    .theme-toggle-btn:hover { border-color: var(--primary); color: var(--text); }

    /* Linear-Style Segmented View Switcher */
    .view-switcher-bar {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 1.5rem;
      flex-wrap: wrap;
      gap: 0.85rem;
    }
    .view-switcher {
      display: flex;
      background: var(--card);
      padding: 0.25rem;
      border-radius: var(--radius-lg);
      border: 1px solid var(--border);
      gap: 0.25rem;
    }
    .view-btn {
      padding: 0.45rem 1rem;
      border-radius: var(--radius-md);
      font-size: 0.84rem;
      font-weight: 600;
      cursor: pointer;
      border: none;
      background: transparent;
      color: var(--text-muted);
      transition: var(--transition);
      display: flex;
      align-items: center;
      gap: 0.45rem;
      font-family: var(--font-sans);
    }
    .view-btn:hover { color: var(--text); }
    .view-btn.active {
      background: var(--primary);
      color: #fff;
    }
    .view-btn .pill-count {
      background: rgba(0, 0, 0, 0.15);
      padding: 0.1rem 0.45rem;
      border-radius: 10px;
      font-size: 0.72rem;
      font-weight: 700;
    }
    .view-btn.active .pill-count {
      background: rgba(255, 255, 255, 0.25);
      color: #fff;
    }

    .right-tools {
      display: flex;
      gap: 0.5rem;
      align-items: center;
    }

    /* Metric KPI Cards (Linear / Vercel style) */
    .stats-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
      gap: 0.85rem;
      margin-bottom: 1.25rem;
    }
    .stat-card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: var(--radius-lg);
      padding: 1.15rem 1.25rem;
      transition: var(--transition);
      position: relative;
    }
    .stat-card:hover { border-color: rgba(255,255,255,0.18); transform: translateY(-1px); }
    [data-theme="light"] .stat-card:hover { border-color: #cbd5e1; }
    .stat-card .label {
      font-size: 0.72rem;
      font-weight: 700;
      color: var(--text-dim);
      text-transform: uppercase;
      letter-spacing: 0.06em;
      margin-bottom: 0.35rem;
    }
    .stat-card .val {
      font-size: 1.85rem;
      font-weight: 700;
      letter-spacing: -0.03em;
      color: var(--text);
      line-height: 1.2;
    }
    .stat-card .sub {
      font-size: 0.76rem;
      color: var(--text-muted);
      margin-top: 0.35rem;
    }
    .stat-card.blue .val { color: var(--primary); }
    .stat-card.green .val { color: var(--success); }
    .stat-card.orange .val { color: var(--warning); }
    .stat-card.red .val { color: var(--danger); }
    .stat-card.purple .val { color: var(--purple); }
    .stat-card.gold .val { color: var(--gold); }

    /* Segmented Multi-Bar Progress */
    .progress-box {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: var(--radius-lg);
      padding: 1.1rem 1.35rem;
      margin-bottom: 1.25rem;
    }
    .progress-label-row {
      display: flex;
      justify-content: space-between;
      align-items: center;
      font-size: 0.84rem;
      font-weight: 600;
    }
    .progress-segments-bar {
      height: 8px;
      background: var(--card-sub);
      border-radius: 4px;
      overflow: hidden;
      margin-top: 0.75rem;
      display: flex;
      gap: 2px;
    }
    .seg-inrepo { background: var(--success); height: 100%; transition: width 0.5s ease; }
    .seg-missing { background: var(--warning); height: 100%; transition: width 0.5s ease; }
    .seg-notable { background: var(--danger); height: 100%; transition: width 0.5s ease; }
    .seg-remaining { background: var(--card-sub); height: 100%; }

    .progress-legend {
      display: flex;
      gap: 1.25rem;
      margin-top: 0.75rem;
      font-size: 0.78rem;
      color: var(--text-muted);
      flex-wrap: wrap;
    }
    .legend-item { display: inline-flex; align-items: center; gap: 0.4rem; }
    .legend-dot { width: 8px; height: 8px; border-radius: 50%; }

    /* Topic Mastery & Analytics Drawer */
    .analytics-panel {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: var(--radius-lg);
      padding: 1.25rem 1.4rem;
      margin-bottom: 1.25rem;
      box-shadow: var(--shadow);
      display: none;
      animation: fadeIn 0.2s ease;
    }
    .analytics-panel.active { display: block; }
    .analytics-header {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 1rem;
      border-bottom: 1px solid var(--border-subtle);
      padding-bottom: 0.75rem;
      flex-wrap: wrap;
      gap: 0.75rem;
    }
    .analytics-subtabs {
      display: flex;
      background: var(--card-sub);
      padding: 0.2rem;
      border-radius: var(--radius-md);
      gap: 0.2rem;
      border: 1px solid var(--border);
    }
    .analytics-subtab {
      padding: 0.3rem 0.75rem;
      border-radius: var(--radius-sm);
      font-size: 0.78rem;
      font-weight: 600;
      cursor: pointer;
      border: none;
      background: transparent;
      color: var(--text-muted);
    }
    .analytics-subtab.active {
      background: var(--primary);
      color: #fff;
    }
    .analytics-grid {
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(230px, 1fr));
      gap: 0.75rem;
    }
    .topic-progress-card {
      background: var(--card-sub);
      border: 1px solid var(--border);
      border-radius: var(--radius-md);
      padding: 0.75rem 0.85rem;
      cursor: pointer;
      transition: var(--transition);
    }
    .topic-progress-card:hover {
      border-color: var(--primary);
      transform: translateY(-1px);
    }
    .tpc-header {
      display: flex;
      justify-content: space-between;
      font-size: 0.82rem;
      font-weight: 600;
      margin-bottom: 0.4rem;
    }
    .tpc-bar {
      height: 4px;
      background: var(--border);
      border-radius: 2px;
      overflow: hidden;
    }
    .tpc-fill {
      height: 100%;
      background: var(--primary);
      border-radius: 2px;
    }

    /* Classwork Add Box (Linear issue creator style) */
    .classwork-input-card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: var(--radius-lg);
      padding: 1.25rem 1.4rem;
      margin-bottom: 1.25rem;
    }
    .cw-header h2 {
      font-size: 1.15rem;
      font-weight: 700;
      letter-spacing: -0.01em;
      margin-bottom: 0.25rem;
    }
    .cw-header p {
      color: var(--text-muted);
      font-size: 0.84rem;
      margin-bottom: 1rem;
    }
    .cw-input-row {
      display: flex;
      gap: 0.65rem;
      flex-wrap: wrap;
      align-items: center;
    }
    .cw-input-group {
      position: relative;
      display: flex;
      align-items: center;
      flex: 1;
      min-width: 220px;
    }
    .cw-input-icon {
      position: absolute;
      left: 12px;
      color: var(--text-dim);
      font-size: 0.85rem;
      font-family: var(--font-mono);
      pointer-events: none;
    }
    .cw-input {
      background: var(--input-bg);
      border: 1px solid var(--border);
      border-radius: var(--radius-md);
      padding: 0.55rem 0.85rem 0.55rem 2.2rem;
      color: var(--text);
      font-family: var(--font-sans);
      font-size: 0.86rem;
      width: 100%;
      outline: none;
      transition: var(--transition);
    }
    .cw-input:focus {
      border-color: var(--primary);
      box-shadow: 0 0 0 2px var(--primary-subtle);
    }

    /* Upload Zone */
    .upload-zone {
      background: var(--card);
      border: 2px dashed var(--border);
      border-radius: var(--radius-lg);
      padding: 1.5rem 2rem;
      text-align: center;
      margin-bottom: 1.25rem;
      display: none;
    }
    .upload-zone.active { display: block; }
    .upload-zone h3 { font-size: 1.05rem; font-weight: 700; margin-bottom: 0.35rem; }
    .upload-zone p { color: var(--text-muted); font-size: 0.84rem; margin-bottom: 1rem; }
    .file-input-wrapper { display: flex; justify-content: center; gap: 0.75rem; align-items: center; }
    .file-input-hidden { display: none; }

    /* Sticky Filter Panel */
    .filter-panel {
      position: sticky;
      top: 12px;
      z-index: 40;
      background: var(--glass);
      backdrop-filter: blur(14px);
      -webkit-backdrop-filter: blur(14px);
      border: 1px solid var(--border);
      border-radius: var(--radius-lg);
      padding: 1.15rem 1.35rem;
      margin-bottom: 1.25rem;
      display: flex;
      flex-direction: column;
      gap: 0.85rem;
      box-shadow: var(--shadow-sm);
    }
    .filter-row {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 0.75rem;
      justify-content: space-between;
    }
    .filter-group {
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 0.35rem;
    }
    .filter-label {
      font-size: 0.72rem;
      font-weight: 700;
      color: var(--text-dim);
      margin-right: 0.25rem;
      text-transform: uppercase;
      letter-spacing: 0.05em;
    }
    .filter-section-divider {
      height: 1px;
      background: var(--border-subtle);
      margin: 0.15rem 0;
    }

    /* Filter Tabs & Pills */
    .filter-tab {
      padding: 0.35rem 0.75rem;
      border-radius: var(--radius-sm);
      font-size: 0.8rem;
      background: var(--card-sub);
      color: var(--text-muted);
      border: 1px solid var(--border);
      cursor: pointer;
      font-weight: 500;
      transition: var(--transition);
      font-family: var(--font-sans);
    }
    .filter-tab:hover { background: var(--card-hover); color: var(--text); }
    .filter-tab.active {
      background: var(--primary);
      color: #fff;
      font-weight: 600;
      border-color: var(--primary);
    }

    .filter-tab.diff-easy.active { background: var(--success); color: #fff; border-color: var(--success); }
    .filter-tab.diff-medium.active { background: var(--warning); color: #fff; border-color: var(--warning); }
    .filter-tab.diff-hard.active { background: var(--danger); color: #fff; border-color: var(--danger); }

    .filter-tab.status-solved.active { background: var(--success); color: #fff; border-color: var(--success); }
    .filter-tab.status-notable.active { background: var(--danger); color: #fff; border-color: var(--danger); }
    .filter-tab.gh-inrepo.active { background: var(--success); color: #fff; border-color: var(--success); }
    .filter-tab.gh-missing.active { background: var(--warning); color: #fff; border-color: var(--warning); }
    .filter-tab.starred-tab.active { background: var(--gold); color: #000; border-color: var(--gold); }

    /* Topic Pills */
    .topic-pills-wrap {
      display: flex;
      flex-wrap: wrap;
      gap: 0.35rem;
      align-items: center;
    }
    .topic-pill {
      padding: 0.28rem 0.65rem;
      border-radius: 14px;
      font-size: 0.78rem;
      background: var(--card-sub);
      color: var(--text-muted);
      border: 1px solid var(--border);
      cursor: pointer;
      font-weight: 500;
      transition: var(--transition);
      display: inline-flex;
      align-items: center;
      gap: 0.35rem;
      font-family: var(--font-sans);
    }
    .topic-pill:hover {
      background: var(--card-hover);
      color: var(--text);
      border-color: var(--primary);
    }
    .topic-pill.active {
      background: var(--primary);
      color: #fff;
      border-color: var(--primary);
      font-weight: 600;
    }
    .topic-count {
      background: rgba(0, 0, 0, 0.15);
      padding: 0.05rem 0.4rem;
      border-radius: 8px;
      font-size: 0.7rem;
      font-weight: 600;
    }
    [data-theme="light"] .topic-count {
      background: rgba(0, 0, 0, 0.06);
    }
    .topic-pill.active .topic-count {
      background: rgba(255, 255, 255, 0.25);
      color: #fff;
    }

    .select-dropdown {
      background: var(--input-bg);
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: var(--radius-sm);
      padding: 0.4rem 0.75rem;
      font-size: 0.82rem;
      font-weight: 500;
      cursor: pointer;
      outline: none;
      font-family: var(--font-sans);
      transition: var(--transition);
    }
    .select-dropdown:focus { border-color: var(--primary); }

    .search-box-wrapper {
      position: relative;
      display: flex;
      align-items: center;
    }
    .search-kbd {
      position: absolute;
      right: 10px;
      background: var(--card-sub);
      border: 1px solid var(--border);
      border-radius: 4px;
      font-size: 0.7rem;
      font-family: var(--font-mono);
      color: var(--text-dim);
      padding: 0.1rem 0.35rem;
      pointer-events: none;
    }
    .search-box {
      background: var(--input-bg);
      border: 1px solid var(--border);
      border-radius: var(--radius-md);
      padding: 0.48rem 2.4rem 0.48rem 0.85rem;
      color: var(--text);
      font-size: 0.84rem;
      min-width: 270px;
      font-family: var(--font-sans);
      outline: none;
      transition: var(--transition);
    }
    .search-box:focus { border-color: var(--primary); box-shadow: 0 0 0 2px var(--primary-subtle); }

    .filter-summary {
      display: flex;
      justify-content: space-between;
      align-items: center;
      font-size: 0.82rem;
      color: var(--text-muted);
      padding-top: 0.5rem;
      border-top: 1px solid var(--border-subtle);
    }
    .active-chips {
      display: flex;
      gap: 0.35rem;
      flex-wrap: wrap;
      align-items: center;
    }
    .chip {
      background: var(--card-sub);
      border: 1px solid var(--border);
      padding: 0.15rem 0.55rem;
      border-radius: var(--radius-sm);
      font-size: 0.76rem;
      font-weight: 500;
      display: inline-flex;
      align-items: center;
      gap: 0.35rem;
      cursor: pointer;
    }
    .chip:hover { border-color: var(--warning); color: var(--warning); }

    .reset-btn {
      background: none;
      border: none;
      color: var(--primary);
      cursor: pointer;
      font-size: 0.82rem;
      font-weight: 600;
      font-family: var(--font-sans);
    }
    .reset-btn:hover { text-decoration: underline; }

    /* Table Container (Linear / GitHub style) */
    .table-card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: var(--radius-lg);
      overflow: hidden;
      box-shadow: var(--shadow-sm);
    }
    .table-wrapper {
      overflow-x: auto;
      max-height: 720px;
    }
    table {
      width: 100%;
      border-collapse: collapse;
      font-size: 0.86rem;
      text-align: left;
    }
    th {
      background: var(--card-sub);
      color: var(--text-dim);
      padding: 0.8rem 1rem;
      font-size: 0.72rem;
      text-transform: uppercase;
      letter-spacing: 0.05em;
      font-weight: 700;
      border-bottom: 1px solid var(--border);
      position: sticky;
      top: 0;
      z-index: 20;
      user-select: none;
      cursor: pointer;
    }
    th:hover { color: var(--text); }
    .sort-indicator { font-size: 0.7rem; margin-left: 0.25rem; opacity: 0.6; }
    td {
      padding: 0.85rem 1rem;
      border-bottom: 1px solid var(--border-subtle);
      vertical-align: middle;
    }
    tbody tr {
      transition: background 0.1s ease;
    }
    tbody tr:hover { background: var(--card-hover); }
    tbody tr.highlight-pick {
      background: rgba(56, 189, 248, 0.12) !important;
      border-left: 3px solid var(--primary);
    }

    /* Table Column Elements */
    .problem-col {
      display: flex;
      align-items: center;
      gap: 0.5rem;
    }
    .prob-link {
      font-weight: 600;
      color: var(--text);
      text-decoration: none;
      transition: var(--transition);
    }
    .prob-link:hover { color: var(--primary); }

    .topic-tag {
      background: var(--card-sub);
      border: 1px solid var(--border);
      color: var(--text-muted);
      padding: 0.2rem 0.55rem;
      border-radius: var(--radius-sm);
      font-size: 0.76rem;
      font-weight: 500;
      white-space: nowrap;
      cursor: pointer;
    }
    .topic-tag:hover { color: var(--primary); border-color: var(--primary); }

    /* Badges */
    .badge {
      padding: 0.24rem 0.6rem;
      border-radius: var(--radius-sm);
      font-size: 0.76rem;
      font-weight: 600;
      display: inline-flex;
      align-items: center;
      gap: 0.3rem;
      white-space: nowrap;
      border: 1px solid transparent;
    }
    .badge-easy { background: var(--success-subtle); color: var(--success); border-color: rgba(52, 211, 153, 0.2); }
    .badge-medium { background: var(--warning-subtle); color: var(--warning); border-color: rgba(251, 191, 36, 0.2); }
    .badge-hard { background: var(--danger-subtle); color: var(--danger); border-color: rgba(248, 113, 113, 0.2); }

    /* Status Action Cluster */
    .status-cluster {
      display: flex;
      align-items: center;
      gap: 0.4rem;
      flex-wrap: wrap;
    }
    .status-toggle-btn {
      padding: 0.32rem 0.7rem;
      border-radius: var(--radius-sm);
      font-size: 0.78rem;
      font-weight: 600;
      border: 1px solid transparent;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 0.35rem;
      transition: var(--transition);
      font-family: var(--font-sans);
    }
    .badge-solved {
      background: var(--success-subtle);
      color: var(--success);
      border-color: rgba(52, 211, 153, 0.3);
    }
    .badge-remaining {
      background: var(--card-sub);
      color: var(--text-muted);
      border-color: var(--border);
    }
    .badge-notable {
      background: var(--danger-subtle);
      color: var(--danger);
      border-color: rgba(248, 113, 113, 0.3);
    }
    .status-toggle-btn:hover {
      transform: translateY(-1px);
    }
    .toggle-icon { font-size: 0.72rem; opacity: 0.7; }

    /* Stuck / Not Able Button */
    .btn-stuck {
      background: var(--card-sub);
      border: 1px solid var(--border);
      color: var(--text-muted);
      padding: 0.3rem 0.6rem;
      border-radius: var(--radius-sm);
      font-size: 0.76rem;
      font-weight: 600;
      cursor: pointer;
      transition: var(--transition);
      display: inline-flex;
      align-items: center;
      gap: 0.25rem;
      font-family: var(--font-sans);
    }
    .btn-stuck:hover {
      border-color: var(--danger);
      color: var(--danger);
      background: var(--danger-subtle);
    }
    .btn-stuck.active {
      background: var(--danger-subtle);
      color: var(--danger);
      border-color: rgba(248, 113, 113, 0.4);
    }
    .stuck-reason-chip {
      font-size: 0.72rem;
      color: var(--danger);
      background: var(--danger-subtle);
      border: 1px solid rgba(248, 113, 113, 0.2);
      padding: 0.15rem 0.45rem;
      border-radius: var(--radius-sm);
      margin-top: 0.25rem;
      display: block;
      max-width: 240px;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
      cursor: pointer;
    }

    .badge-gh-inrepo {
      background: var(--success-subtle);
      color: var(--success);
      border: 1px solid rgba(52, 211, 153, 0.25);
      text-decoration: none;
      transition: var(--transition);
    }
    .badge-gh-inrepo:hover {
      background: var(--success);
      color: #fff;
    }
    .badge-gh-missing {
      background: var(--warning-subtle);
      color: var(--warning);
      border: 1px solid rgba(251, 191, 36, 0.25);
    }
    .badge-gh-none { color: var(--text-dim); }

    .badge-insheet {
      background: var(--purple-subtle);
      color: var(--purple);
      border: 1px solid rgba(192, 132, 252, 0.3);
      padding: 0.25rem 0.6rem;
      border-radius: var(--radius-sm);
      font-weight: 600;
      font-size: 0.76rem;
    }
    .btn-add-sheet {
      background: var(--primary-subtle);
      color: var(--primary);
      border: 1px solid var(--primary);
      padding: 0.22rem 0.6rem;
      border-radius: var(--radius-sm);
      font-weight: 600;
      font-size: 0.76rem;
      cursor: pointer;
      transition: var(--transition);
      font-family: var(--font-sans);
    }
    .btn-add-sheet:hover {
      background: var(--primary);
      color: #fff;
    }

    .btn-read-desc {
      background: var(--card-sub);
      color: var(--text-muted);
      border: 1px solid var(--border);
      padding: 0.26rem 0.6rem;
      border-radius: var(--radius-sm);
      font-size: 0.76rem;
      font-weight: 500;
      cursor: pointer;
      transition: var(--transition);
      font-family: var(--font-sans);
    }
    .btn-read-desc:hover {
      border-color: var(--primary);
      color: var(--primary);
    }

    .row-btn {
      background: none;
      border: none;
      cursor: pointer;
      font-size: 0.85rem;
      color: var(--text-dim);
      transition: var(--transition);
      padding: 0.2rem 0.4rem;
      border-radius: var(--radius-sm);
      font-family: var(--font-sans);
    }
    .row-btn:hover { color: var(--text); background: var(--card-hover); }
    .star-btn.active { color: var(--gold); }
    .note-btn.has-notes { color: var(--primary); font-weight: 700; }
    .delete-btn { color: var(--text-dim); }
    .delete-btn:hover { color: var(--danger); }

    /* Modals */
    .modal-overlay {
      position: fixed;
      inset: 0;
      background: rgba(0,0,0,0.6);
      backdrop-filter: blur(4px);
      z-index: 150;
      display: none;
      align-items: center;
      justify-content: center;
      padding: 1.5rem;
    }
    .modal-overlay.active { display: flex; }
    .modal-card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: var(--radius-xl);
      width: 720px;
      max-width: 95vw;
      max-height: 85vh;
      box-shadow: var(--shadow);
      display: flex;
      flex-direction: column;
      overflow: hidden;
      animation: fadeIn 0.15s ease;
    }
    .modal-header {
      padding: 1.15rem 1.4rem;
      border-bottom: 1px solid var(--border-subtle);
      display: flex;
      justify-content: space-between;
      align-items: center;
    }
    .modal-header h3 { font-size: 1.1rem; font-weight: 700; letter-spacing: -0.01em; }
    .modal-body {
      padding: 1.4rem;
      overflow-y: auto;
      font-size: 0.9rem;
      line-height: 1.6;
      color: var(--text);
    }
    .modal-footer {
      padding: 0.9rem 1.4rem;
      border-top: 1px solid var(--border-subtle);
      display: flex;
      justify-content: flex-end;
      gap: 0.65rem;
      align-items: center;
      flex-wrap: wrap;
    }

    .problem-desc-content pre {
      background: var(--input-bg);
      border: 1px solid var(--border);
      border-radius: var(--radius-md);
      padding: 0.85rem 1rem;
      overflow-x: auto;
      font-family: var(--font-mono);
      font-size: 0.84rem;
      margin: 0.75rem 0;
      color: var(--text);
    }
    .problem-desc-content code {
      background: var(--card-sub);
      padding: 0.12rem 0.35rem;
      border-radius: 4px;
      font-family: var(--font-mono);
      font-size: 0.84rem;
      color: var(--primary);
    }
    .problem-desc-content p { margin-bottom: 0.75rem; }
    .problem-desc-content ul { padding-left: 1.5rem; margin-bottom: 0.75rem; }

    /* Slide-Over Drawer for Notes */
    .drawer-overlay {
      position: fixed;
      inset: 0;
      background: rgba(0,0,0,0.5);
      backdrop-filter: blur(3px);
      z-index: 100;
      display: none;
    }
    .drawer-overlay.active { display: block; }
    .drawer {
      position: fixed;
      top: 0;
      right: -460px;
      width: 440px;
      max-width: 90vw;
      height: 100vh;
      background: var(--card);
      border-left: 1px solid var(--border);
      box-shadow: -10px 0 30px rgba(0,0,0,0.3);
      z-index: 101;
      padding: 1.75rem 1.5rem;
      display: flex;
      flex-direction: column;
      transition: right 0.25s cubic-bezier(0.16, 1, 0.3, 1);
    }
    .drawer.active { right: 0; }
    .drawer-header {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 1.25rem;
      border-bottom: 1px solid var(--border-subtle);
      padding-bottom: 0.85rem;
    }
    .drawer-header h3 { font-size: 1.15rem; font-weight: 700; }
    .drawer textarea {
      flex: 1;
      background: var(--input-bg);
      border: 1px solid var(--border);
      border-radius: var(--radius-md);
      padding: 0.9rem;
      color: var(--text);
      font-family: var(--font-sans);
      font-size: 0.88rem;
      resize: none;
      outline: none;
      line-height: 1.6;
      margin-bottom: 1.25rem;
    }
    .drawer textarea:focus { border-color: var(--primary); }

    /* Toast Notification */
    .toast {
      position: fixed;
      bottom: 24px;
      right: 24px;
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: var(--radius-md);
      padding: 0.75rem 1.25rem;
      box-shadow: var(--shadow);
      z-index: 200;
      display: none;
      font-weight: 500;
      font-size: 0.84rem;
      animation: slideUp 0.2s ease;
    }

    .empty-state {
      padding: 3rem 2rem;
      text-align: center;
      color: var(--text-muted);
    }
    .empty-state h4 { font-size: 1.1rem; margin-bottom: 0.4rem; color: var(--text); font-weight: 600; }
    .empty-state p { font-size: 0.85rem; margin-bottom: 1rem; color: var(--text-dim); }

    @keyframes fadeIn { from { opacity: 0; transform: translateY(-4px); } to { opacity: 1; transform: translateY(0); } }
    @keyframes slideUp { from { opacity: 0; transform: translateY(8px); } to { opacity: 1; transform: translateY(0); } }

    /* ================= RESPONSIVE SYSTEM (MOBILE, TABLET, LAPTOP, DESKTOP) ================= */

    /* Small Laptops & Horizontal Tablets (1024px - 1280px) */
    @media (max-width: 1280px) {
      .container { max-width: 100%; padding: 0 0.5rem; }
      .top-bar { gap: 1rem; }
      .header-actions { gap: 0.35rem; }
      .header-actions .btn { padding: 0.42rem 0.75rem; font-size: 0.8rem; }
      .stats-grid { grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); }
    }

    /* Tablets (768px - 1023px) */
    @media (max-width: 1023px) {
      body { padding: 1.25rem 1rem 3rem; }
      .container { max-width: 100%; padding: 0; }
      
      /* Top Bar */
      .top-bar {
        flex-direction: column;
        align-items: stretch;
        gap: 1rem;
        padding-bottom: 1rem;
      }
      .brand-section {
        width: 100%;
        justify-content: space-between;
        align-items: center;
        flex-wrap: wrap;
      }
      .brand-meta {
        flex-wrap: wrap;
        gap: 0.4rem;
      }
      .header-actions {
        width: 100%;
        display: flex;
        flex-wrap: wrap;
        gap: 0.45rem;
        align-items: center;
      }
      .header-actions .btn {
        flex: 1 1 auto;
        min-width: 110px;
        justify-content: center;
      }

      /* View Navigation */
      .view-switcher-bar {
        flex-direction: column;
        align-items: stretch;
        gap: 0.75rem;
      }
      .view-switcher {
        overflow-x: auto;
        flex-wrap: nowrap;
        -webkit-overflow-scrolling: touch;
        scrollbar-width: none;
        padding: 0.25rem;
      }
      .view-switcher::-webkit-scrollbar { display: none; }
      .view-btn {
        white-space: nowrap;
        padding: 0.45rem 0.9rem;
        font-size: 0.82rem;
      }
      .right-tools {
        width: 100%;
        justify-content: flex-start;
        gap: 0.5rem;
      }

      /* Activity Hub */
      .activity-header {
        flex-direction: column;
        align-items: flex-start;
        gap: 0.85rem;
      }
      .activity-stats-pills {
        display: grid;
        grid-template-columns: repeat(2, 1fr);
        gap: 0.5rem;
        width: 100%;
      }
      .activity-pill {
        width: 100%;
        justify-content: space-between;
      }
      .activity-nav-tabs {
        display: flex;
        overflow-x: auto;
        width: 100%;
        scrollbar-width: none;
      }
      .activity-nav-tabs::-webkit-scrollbar { display: none; }
      .act-tab-btn {
        white-space: nowrap;
        flex: 1;
        text-align: center;
      }
      .velocity-chart-wrapper {
        overflow-x: auto;
        -webkit-overflow-scrolling: touch;
      }
      .velocity-bars-container {
        min-width: 540px;
      }
      .weekday-row {
        grid-template-columns: 80px 1fr 110px;
        gap: 0.65rem;
      }
      .monthly-grid {
        grid-template-columns: repeat(2, 1fr);
      }
      .sprint-strip-card {
        overflow-x: auto;
        -webkit-overflow-scrolling: touch;
      }
      .sprint-grid {
        min-width: 620px;
      }

      /* Stats & KPI Grid */
      .stats-grid {
        grid-template-columns: repeat(3, 1fr);
        gap: 0.75rem;
      }

      /* Filter Panel */
      .filter-panel {
        position: static;
        padding: 1rem;
      }
      .filter-row {
        flex-direction: column;
        align-items: stretch;
        gap: 0.75rem;
      }
      .filter-group {
        width: 100%;
        gap: 0.4rem;
      }
      .search-box-wrapper {
        width: 100%;
        max-width: 100% !important;
      }
      .search-box {
        width: 100%;
        min-width: 100%;
      }
      .select-dropdown {
        width: 100%;
      }
      .topic-pills-wrap {
        max-height: 150px;
        overflow-y: auto;
      }

      /* Table Wrapper */
      .table-wrapper {
        overflow-x: auto;
        -webkit-overflow-scrolling: touch;
        max-height: 650px;
      }
      table {
        min-width: 780px;
      }

      /* Modals */
      .modal-card {
        width: 94vw !important;
        max-width: 94vw !important;
      }
    }

    /* Mobile Phones (480px - 767px) */
    @media (max-width: 767px) {
      body {
        padding: 0.85rem 0.65rem 2.5rem;
      }

      /* Brand Header */
      .brand-section {
        gap: 0.65rem;
      }
      .brand-logo {
        width: 30px;
        height: 30px;
        font-size: 0.85rem;
      }
      .brand h1 {
        font-size: 1.12rem;
      }
      .brand-meta {
        font-size: 0.74rem;
        gap: 0.35rem;
      }
      .badge-account {
        font-size: 0.7rem;
        padding: 0.12rem 0.45rem;
        max-width: 180px;
        overflow: hidden;
        text-overflow: ellipsis;
        white-space: nowrap;
      }

      /* Actions Grid */
      .header-actions {
        display: grid;
        grid-template-columns: repeat(2, 1fr);
        gap: 0.4rem;
      }
      .header-actions .btn {
        padding: 0.45rem 0.5rem;
        font-size: 0.76rem;
        min-width: 0;
        width: 100%;
        justify-content: center;
        text-align: center;
      }
      .header-actions a.btn-primary {
        grid-column: span 2;
        padding: 0.55rem;
        font-size: 0.82rem;
        font-weight: 700;
      }

      /* KPI Cards */
      .stats-grid {
        grid-template-columns: repeat(2, 1fr);
        gap: 0.55rem;
      }
      .stat-card {
        padding: 0.8rem 0.85rem;
      }
      .stat-card .label {
        font-size: 0.68rem;
        margin-bottom: 0.2rem;
      }
      .stat-card .val {
        font-size: 1.45rem;
      }
      .stat-card .sub {
        font-size: 0.68rem;
        margin-top: 0.25rem;
      }

      /* Progress Multi-Bar */
      .progress-box {
        padding: 0.85rem 1rem;
      }
      .progress-legend {
        gap: 0.6rem;
        font-size: 0.72rem;
      }

      /* Analytics */
      .analytics-header {
        flex-direction: column;
        align-items: flex-start;
        gap: 0.6rem;
      }
      .analytics-grid {
        grid-template-columns: 1fr;
      }

      /* Activity Hub */
      .activity-card {
        padding: 0.9rem;
      }
      .activity-stats-pills {
        grid-template-columns: repeat(2, 1fr);
        gap: 0.4rem;
      }
      .activity-pill {
        padding: 0.35rem 0.55rem;
        font-size: 0.72rem;
      }
      .activity-pill strong {
        font-size: 0.8rem;
      }
      .activity-nav-tabs {
        flex-direction: column;
      }
      .act-tab-btn {
        padding: 0.45rem;
        font-size: 0.75rem;
      }
      .weekday-row {
        grid-template-columns: 65px 1fr 90px;
        gap: 0.45rem;
      }
      .weekday-name {
        font-size: 0.75rem;
      }
      .weekday-stats-label {
        font-size: 0.68rem;
      }
      .weekday-insight {
        flex-direction: column;
        align-items: flex-start;
        gap: 0.35rem;
        font-size: 0.72rem;
      }
      .monthly-grid {
        grid-template-columns: 1fr;
      }

      /* Classwork Creator */
      .classwork-input-card {
        padding: 0.95rem;
      }
      .cw-input-row {
        flex-direction: column;
        align-items: stretch;
        gap: 0.5rem;
      }
      .cw-input-group {
        min-width: 100%;
      }
      .cw-input-row .btn {
        width: 100%;
        justify-content: center;
        padding: 0.5rem;
      }

      /* Filters */
      .filter-panel {
        padding: 0.85rem;
      }
      .filter-tab {
        padding: 0.3rem 0.6rem;
        font-size: 0.76rem;
      }
      .topic-pill {
        padding: 0.22rem 0.55rem;
        font-size: 0.74rem;
      }
      .filter-summary {
        flex-direction: column;
        align-items: flex-start;
        gap: 0.5rem;
      }

      /* Modals */
      .modal-card {
        width: 96vw !important;
        max-width: 96vw !important;
        max-height: 90vh;
        border-radius: var(--radius-lg);
      }
      .modal-header {
        padding: 0.85rem 1rem;
      }
      .modal-header h3 {
        font-size: 1rem;
      }
      .modal-body {
        padding: 1rem 0.9rem;
        font-size: 0.85rem;
        max-height: 68vh;
      }
      .modal-body div[style*="grid-template-columns: 1fr 1fr"] {
        grid-template-columns: 1fr !important;
        gap: 0.5rem !important;
      }
      .modal-footer {
        padding: 0.75rem 0.9rem;
        flex-direction: column-reverse;
        align-items: stretch;
      }
      .modal-footer .btn {
        width: 100%;
        justify-content: center;
      }

      /* Slide-Over Drawer */
      .drawer {
        width: 100vw;
        max-width: 100vw;
        right: -100vw;
        padding: 1.25rem 1rem;
      }
    }

    /* Small Mobile Phones (< 480px: iPhone SE, Galaxy Mini, etc.) */
    @media (max-width: 480px) {
      body {
        padding: 0.6rem 0.45rem 2rem;
      }
      .brand-section {
        flex-direction: column;
        align-items: flex-start;
        gap: 0.45rem;
      }
      .stats-grid {
        grid-template-columns: repeat(2, 1fr);
        gap: 0.45rem;
      }
      .stat-card {
        padding: 0.65rem 0.7rem;
      }
      .stat-card .val {
        font-size: 1.25rem;
      }
      .activity-stats-pills {
        grid-template-columns: 1fr;
      }
      .weekday-row {
        grid-template-columns: 55px 1fr 75px;
        gap: 0.35rem;
      }
      .weekday-name {
        font-size: 0.72rem;
      }
    }

    /* Switch Toggle */
    .switch-toggle {
      position: relative;
      display: inline-block;
      width: 36px;
      height: 20px;
    }
    .switch-toggle input { opacity: 0; width: 0; height: 0; }
    .switch-toggle .slider {
      position: absolute;
      cursor: pointer;
      top: 0; left: 0; right: 0; bottom: 0;
      background-color: var(--border);
      transition: 0.2s;
      border-radius: 20px;
    }
    .switch-toggle .slider:before {
      position: absolute;
      content: "";
      height: 14px;
      width: 14px;
      left: 3px;
      bottom: 3px;
      background-color: white;
      transition: 0.2s;
      border-radius: 50%;
    }
    .switch-toggle input:checked + .slider {
      background-color: var(--primary);
    }
    .switch-toggle input:checked + .slider:before {
      transform: translateX(16px);
    }

    .sync-card-row {
      display: flex;
      flex-direction: column;
      gap: 0.6rem;
    }
    .sync-setting-box {
      background: var(--bg);
      border: 1px solid var(--border);
      border-radius: var(--radius-md);
      padding: 0.75rem 0.9rem;
    }

    .status-indicator-dot {
      width: 7px;
      height: 7px;
      border-radius: 50%;
      background: #64748b;
      display: inline-block;
      margin-right: 0.35rem;
      transition: all 0.2s ease;
    }
    .status-indicator-dot.active {
      background: #10b981;
      box-shadow: 0 0 7px rgba(16, 185, 129, 0.7);
    }

    .btn-commit-icon {
      padding: 0.15rem 0.45rem;
      font-size: 0.68rem;
      font-weight: 600;
      border-radius: var(--radius-sm);
      background: var(--bg-hover);
      border: 1px solid var(--border);
      color: var(--primary);
      cursor: pointer;
      transition: all 0.15s ease;
      white-space: nowrap;
    }
    .btn-commit-icon:hover {
      background: var(--primary);
      color: #fff;
      border-color: var(--primary);
    }

    /* Activity & Contribution Heatmap */
    .activity-section {
      margin: 1.15rem 0 1.35rem 0;
    }
    .activity-card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius-lg);
      padding: 1.15rem 1.35rem;
      box-shadow: var(--shadow-sm);
    }
    .activity-header {
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 0.75rem;
      margin-bottom: 1rem;
    }
    .activity-title {
      font-size: 0.95rem;
      font-weight: 700;
      color: var(--text);
      letter-spacing: -0.01em;
      margin: 0;
    }
    .activity-subtitle {
      font-size: 0.78rem;
      color: var(--text-dim);
      display: block;
      margin-top: 0.15rem;
    }
    .badge-streak {
      background: rgba(245, 158, 11, 0.12);
      color: #f59e0b;
      border: 1px solid rgba(245, 158, 11, 0.25);
      border-radius: 9999px;
      padding: 0.15rem 0.55rem;
      font-size: 0.72rem;
      font-weight: 600;
      display: inline-flex;
      align-items: center;
    }
    .activity-stats-pills {
      display: flex;
      gap: 0.45rem;
      flex-wrap: wrap;
    }
    .activity-pill {
      display: flex;
      align-items: center;
      gap: 0.4rem;
      padding: 0.25rem 0.6rem;
      border-radius: var(--radius-md);
      background: var(--bg);
      border: 1px solid var(--border);
      font-size: 0.74rem;
      color: var(--text-muted);
    }
    .activity-pill strong {
      color: var(--text);
      font-weight: 700;
    }
    .activity-pill.highlight {
      border-color: rgba(16, 185, 129, 0.35);
      background: rgba(16, 185, 129, 0.08);
    }
    .activity-pill.highlight strong {
      color: var(--success);
    }
    .pill-dot {
      width: 6px;
      height: 6px;
      border-radius: 50%;
      background: var(--success);
      display: inline-block;
    }
    /* ================= NEW ACTIVITY & VELOCITY DASHBOARD ================= */
    .activity-nav-tabs {
      display: inline-flex;
      background: var(--bg);
      border: 1px solid var(--border);
      border-radius: var(--radius-md);
      padding: 3px;
      gap: 3px;
      margin-bottom: 1rem;
    }
    .act-tab-btn {
      background: transparent;
      border: 1px solid transparent;
      border-radius: var(--radius-sm);
      color: var(--text-muted);
      font-size: 0.76rem;
      font-weight: 600;
      padding: 0.35rem 0.8rem;
      cursor: pointer;
      transition: all 0.15s ease;
    }
    .act-tab-btn:hover {
      color: var(--text);
    }
    .act-tab-btn.active {
      background: var(--card-bg);
      border-color: var(--border);
      color: var(--text);
      box-shadow: 0 1px 3px rgba(0, 0, 0, 0.1);
    }
    .act-tab-content {
      display: none;
    }
    .act-tab-content.active {
      display: block;
      animation: fadeIn 0.15s ease;
    }

    /* 1. Weekly Velocity Bar Chart */
    .velocity-chart-wrapper {
      background: var(--bg);
      border: 1px solid var(--border);
      border-radius: var(--radius-md);
      padding: 1.1rem 1.25rem 0.75rem 1.25rem;
      margin-bottom: 0.9rem;
    }
    .velocity-chart-header {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 1rem;
      font-size: 0.75rem;
      color: var(--text-muted);
    }
    .velocity-bars-container {
      display: flex;
      align-items: flex-end;
      justify-content: space-between;
      gap: 10px;
      height: 135px;
      padding-top: 1.2rem;
      position: relative;
    }
    .velocity-baseline {
      position: absolute;
      left: 0;
      right: 0;
      top: 45%;
      border-top: 1px dashed rgba(255, 255, 255, 0.08);
      pointer-events: none;
    }
    [data-theme="light"] .velocity-baseline {
      border-top-color: rgba(0, 0, 0, 0.08);
    }
    .velocity-col {
      flex: 1;
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: flex-end;
      height: 100%;
      position: relative;
      cursor: pointer;
      min-width: 24px;
    }
    .velocity-val {
      font-size: 0.72rem;
      font-weight: 700;
      color: var(--text-muted);
      margin-bottom: 5px;
      transition: all 0.15s ease;
    }
    .velocity-bar {
      width: 100%;
      max-width: 38px;
      border-radius: 5px 5px 2px 2px;
      transition: height 0.35s cubic-bezier(0.16, 1, 0.3, 1), transform 0.15s ease;
      background: linear-gradient(180deg, var(--accent) 0%, rgba(56, 189, 248, 0.25) 100%);
    }
    .velocity-bar.high {
      background: linear-gradient(180deg, var(--success) 0%, rgba(16, 185, 129, 0.35) 100%);
    }
    .velocity-bar.zero {
      height: 4px !important;
      background: rgba(255, 255, 255, 0.07);
    }
    [data-theme="light"] .velocity-bar.zero {
      background: rgba(0, 0, 0, 0.07);
    }
    .velocity-col:hover .velocity-bar:not(.zero) {
      filter: brightness(1.25);
      transform: scaleY(1.03);
    }
    .velocity-col:hover .velocity-val {
      color: var(--text);
      transform: translateY(-2px);
    }
    .velocity-label {
      margin-top: 0.6rem;
      font-size: 0.68rem;
      color: var(--text-dim);
      white-space: nowrap;
    }
    .velocity-col.is-current .velocity-label {
      color: var(--accent);
      font-weight: 700;
    }
    .velocity-footer {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-top: 0.75rem;
      font-size: 0.73rem;
      color: var(--text-dim);
    }

    /* 2. Weekday Rhythm */
    .weekday-rhythm-wrapper {
      background: var(--bg);
      border: 1px solid var(--border);
      border-radius: var(--radius-md);
      padding: 1.1rem 1.25rem;
      margin-bottom: 0.9rem;
    }
    .weekday-row {
      display: grid;
      grid-template-columns: 85px 1fr 140px;
      align-items: center;
      gap: 1rem;
      margin-bottom: 0.65rem;
    }
    .weekday-name {
      font-size: 0.8rem;
      font-weight: 600;
      color: var(--text);
      display: flex;
      align-items: center;
      gap: 0.4rem;
    }
    .weekday-track {
      height: 9px;
      background: rgba(255, 255, 255, 0.06);
      border-radius: 999px;
      overflow: hidden;
    }
    [data-theme="light"] .weekday-track {
      background: rgba(0, 0, 0, 0.06);
    }
    .weekday-fill {
      height: 100%;
      border-radius: 999px;
      background: var(--accent);
      transition: width 0.4s ease;
    }
    .weekday-fill.peak {
      background: var(--success);
      box-shadow: 0 0 8px rgba(16, 185, 129, 0.4);
    }
    .weekday-stats-label {
      font-size: 0.74rem;
      color: var(--text-muted);
      text-align: right;
    }
    .peak-pill {
      font-size: 0.6rem;
      text-transform: uppercase;
      letter-spacing: 0.04em;
      padding: 0.1rem 0.35rem;
      border-radius: 3px;
      background: rgba(16, 185, 129, 0.2);
      color: var(--success);
      font-weight: 700;
    }
    .weekday-insight {
      margin-top: 0.8rem;
      padding-top: 0.75rem;
      border-top: 1px solid var(--border);
      font-size: 0.76rem;
      color: var(--text-dim);
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 0.5rem;
    }

    /* 3. Monthly Milestones */
    .monthly-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(170px, 1fr));
      gap: 0.75rem;
      margin-bottom: 0.9rem;
    }
    .monthly-card {
      background: var(--bg);
      border: 1px solid var(--border);
      border-radius: var(--radius-md);
      padding: 0.85rem 1rem;
      transition: border-color 0.15s ease;
    }
    .monthly-card:hover {
      border-color: rgba(255, 255, 255, 0.22);
    }
    .monthly-name {
      font-size: 0.78rem;
      font-weight: 700;
      color: var(--text-muted);
      margin-bottom: 0.25rem;
    }
    .monthly-count {
      font-size: 1.25rem;
      font-weight: 800;
      color: var(--text);
      margin-bottom: 0.4rem;
    }
    .monthly-progress-track {
      height: 5px;
      background: rgba(255, 255, 255, 0.06);
      border-radius: 999px;
      overflow: hidden;
      margin-bottom: 0.4rem;
    }
    [data-theme="light"] .monthly-progress-track {
      background: rgba(0, 0, 0, 0.06);
    }
    .monthly-progress-fill {
      height: 100%;
      background: var(--accent);
      border-radius: 999px;
    }
    .monthly-meta {
      display: flex;
      justify-content: space-between;
      font-size: 0.7rem;
      color: var(--text-dim);
    }

    /* 4. 30-Day Daily Sprint Strip */
    .sprint-strip-card {
      background: var(--bg);
      border: 1px solid var(--border);
      border-radius: var(--radius-md);
      padding: 0.85rem 1rem;
    }
    .sprint-header {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 0.65rem;
    }
    .sprint-title {
      font-size: 0.78rem;
      font-weight: 700;
      color: var(--text);
    }
    .sprint-grid {
      display: flex;
      gap: 5px;
      overflow-x: auto;
      padding-bottom: 4px;
    }
    .sprint-col {
      min-width: 28px;
      flex: 1;
      display: flex;
      flex-direction: column;
      align-items: center;
      gap: 3px;
      padding: 0.35rem 0.15rem;
      border-radius: 5px;
      border: 1px solid transparent;
      cursor: pointer;
      transition: all 0.15s ease;
    }
    .sprint-col:hover {
      border-color: var(--accent);
      background: rgba(255, 255, 255, 0.04);
      transform: translateY(-2px);
    }
    .sprint-col.is-today {
      border-color: var(--accent);
      background: rgba(56, 189, 248, 0.08);
    }
    .sprint-initial {
      font-size: 0.62rem;
      color: var(--text-dim);
      text-transform: uppercase;
      font-weight: 600;
    }
    .sprint-num {
      font-size: 0.68rem;
      font-weight: 600;
      color: var(--text-muted);
    }
    .sprint-badge {
      width: 22px;
      height: 22px;
      border-radius: 4px;
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 0.7rem;
      font-weight: 700;
    }
    .sprint-badge.active {
      background: rgba(16, 185, 129, 0.18);
      color: var(--success);
      border: 1px solid rgba(16, 185, 129, 0.4);
    }
    .sprint-badge.rest {
      color: var(--text-dim);
      font-weight: 400;
      opacity: 0.35;
    }
    .sprint-footer {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-top: 0.55rem;
      font-size: 0.72rem;
      color: var(--text-dim);
    }

    /* Profile Switcher Dropdown */
    .profile-switcher-container {
      position: relative;
    }
    .profile-switch-btn {
      display: flex;
      align-items: center;
      gap: 0.45rem;
      background: var(--bg);
      border: 1px solid var(--border);
      border-radius: var(--radius-md);
      padding: 0.25rem 0.6rem;
      color: var(--text);
      font-size: 0.74rem;
      font-weight: 600;
      cursor: pointer;
      transition: all 0.15s ease;
    }
    .profile-switch-btn:hover {
      border-color: var(--accent);
      background: rgba(255, 255, 255, 0.04);
    }
    .profile-avatar-pill {
      width: 20px;
      height: 20px;
      border-radius: 50%;
      background: linear-gradient(135deg, var(--accent) 0%, #6366f1 100%);
      color: #0f172a;
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 0.68rem;
      font-weight: 800;
    }
    .profile-arrow {
      font-size: 0.6rem;
      color: var(--text-dim);
    }
    .profile-dropdown-card {
      display: none;
      position: absolute;
      top: calc(100% + 6px);
      left: 0;
      min-width: 260px;
      background: var(--card-bg);
      border: 1px solid var(--border);
      border-radius: var(--radius-md);
      box-shadow: 0 10px 25px -5px rgba(0, 0, 0, 0.4);
      padding: 0.4rem;
      z-index: 100;
    }
    .profile-dropdown-card.active {
      display: block;
      animation: fadeIn 0.15s ease;
    }
    .dropdown-heading {
      font-size: 0.68rem;
      text-transform: uppercase;
      letter-spacing: 0.05em;
      color: var(--text-dim);
      padding: 0.35rem 0.5rem 0.2rem 0.5rem;
      font-weight: 700;
    }
    .dropdown-profile-row {
      display: flex;
      align-items: center;
      gap: 0.6rem;
      padding: 0.45rem 0.6rem;
      border-radius: var(--radius-sm);
      cursor: pointer;
      transition: background 0.12s ease;
    }
    .dropdown-profile-row:hover {
      background: rgba(255, 255, 255, 0.05);
    }
    [data-theme="light"] .dropdown-profile-row:hover {
      background: rgba(0, 0, 0, 0.04);
    }
    .dropdown-profile-row.active-profile {
      background: rgba(56, 189, 248, 0.08);
      border: 1px solid rgba(56, 189, 248, 0.25);
    }
    .profile-row-avatar {
      width: 24px;
      height: 24px;
      border-radius: 50%;
      background: var(--border);
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 0.7rem;
      font-weight: 700;
      color: var(--text);
    }
    .dropdown-profile-row.active-profile .profile-row-avatar {
      background: var(--accent);
      color: #0f172a;
    }
    .profile-row-info {
      flex: 1;
      display: flex;
      flex-direction: column;
    }
    .profile-row-name {
      font-size: 0.78rem;
      font-weight: 600;
      color: var(--text);
      display: flex;
      align-items: center;
      gap: 0.35rem;
    }
    .profile-row-meta {
      font-size: 0.68rem;
      color: var(--text-dim);
    }
    .badge-tag {
      font-size: 0.58rem;
      text-transform: uppercase;
      background: rgba(255, 255, 255, 0.08);
      padding: 0.05rem 0.3rem;
      border-radius: 3px;
      color: var(--text-muted);
    }
    .profile-check-icon {
      color: var(--accent);
      font-weight: 800;
      font-size: 0.82rem;
    }
    .dropdown-divider {
      height: 1px;
      background: var(--border);
      margin: 0.35rem 0;
    }
    .profile-add-action {
      width: 100%;
      text-align: center;
      font-size: 0.74rem;
      padding: 0.4rem 0.5rem;
      justify-content: center;
    }

    /* ================= MULTI-PLATFORM OVERVIEW & SUB-NAV ================= */
    .platform-overview-grid {
      display: grid;
      grid-template-columns: repeat(3, 1fr);
      gap: 1rem;
      margin-bottom: 1.25rem;
    }
    .platform-card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: var(--radius-lg);
      padding: 1.15rem 1.25rem;
      display: flex;
      flex-direction: column;
      gap: 0.65rem;
      transition: var(--transition);
    }
    .platform-card:hover {
      border-color: var(--primary);
      transform: translateY(-2px);
    }
    .platform-card-top {
      display: flex;
      justify-content: space-between;
      align-items: flex-start;
      gap: 0.5rem;
    }
    .platform-card-title {
      font-size: 1rem;
      font-weight: 700;
      color: var(--text);
      display: flex;
      align-items: center;
      gap: 0.45rem;
      flex-wrap: wrap;
    }
    .platform-card-handle {
      font-size: 0.76rem;
      color: var(--text-muted);
      font-family: var(--font-mono);
    }
    .platform-card-repo {
      font-size: 0.74rem;
      color: var(--text-dim);
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }
    .platform-card-repo a {
      color: var(--primary);
      text-decoration: none;
    }
    .platform-card-repo a:hover { text-decoration: underline; }
    .platform-card-stats {
      display: flex;
      justify-content: space-between;
      align-items: baseline;
      margin-top: 0.2rem;
    }
    .platform-card-big {
      font-size: 1.7rem;
      font-weight: 800;
      letter-spacing: -0.03em;
      color: var(--text);
    }
    .platform-card-sub {
      font-size: 0.76rem;
      color: var(--text-muted);
    }
    .platform-bar-track {
      height: 5px;
      border-radius: 999px;
      background: var(--card-sub);
      overflow: hidden;
    }
    .platform-bar-fill {
      height: 100%;
      border-radius: 999px;
      transition: width 0.4s ease;
    }
    .platform-card-actions {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 0.5rem;
      margin-top: 0.25rem;
      padding-top: 0.65rem;
      border-top: 1px solid var(--border-subtle);
    }
    .sub-view-bar {
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 0.75rem;
      margin-bottom: 1.15rem;
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: var(--radius-lg);
      padding: 0.6rem 0.9rem;
    }
    .sub-tabs {
      display: flex;
      gap: 0.35rem;
      flex-wrap: wrap;
    }
    .sub-tab-btn {
      padding: 0.38rem 0.85rem;
      border-radius: var(--radius-sm);
      font-size: 0.8rem;
      font-weight: 600;
      border: 1px solid transparent;
      background: transparent;
      color: var(--text-muted);
      cursor: pointer;
      transition: var(--transition);
      display: inline-flex;
      align-items: center;
      gap: 0.4rem;
      font-family: var(--font-sans);
    }
    .sub-tab-btn:hover { color: var(--text); background: var(--card-sub); }
    .sub-tab-btn.active {
      background: var(--primary-subtle);
      color: var(--primary);
      border-color: rgba(56, 189, 248, 0.35);
    }
    .cf-rating-pill {
      padding: 0.2rem 0.55rem;
      border-radius: var(--radius-sm);
      font-size: 0.75rem;
      font-weight: 700;
      font-family: var(--font-mono);
      display: inline-block;
    }
    .cf-r-gray { background: rgba(148, 163, 184, 0.14); color: #94a3b8; }
    .cf-r-green { background: var(--success-subtle); color: var(--success); }
    .cf-r-cyan { background: rgba(6, 182, 212, 0.15); color: #22d3ee; }
    .cf-r-blue { background: var(--primary-subtle); color: var(--primary); }
    .cf-r-violet { background: var(--purple-subtle); color: var(--purple); }
    .cf-r-orange { background: var(--warning-subtle); color: var(--warning); }
    .ladder-builder-row {
      display: flex;
      flex-wrap: wrap;
      gap: 0.5rem;
      align-items: center;
      margin-top: 0.75rem;
      padding-top: 0.75rem;
      border-top: 1px solid var(--border-subtle);
    }
    .vel-source-pills {
      display: inline-flex;
      background: var(--bg);
      border: 1px solid var(--border);
      border-radius: var(--radius-sm);
      padding: 2px;
      gap: 2px;
    }
    .vel-source-btn {
      background: transparent;
      border: none;
      color: var(--text-muted);
      font-size: 0.72rem;
      font-weight: 600;
      padding: 0.25rem 0.6rem;
      border-radius: 4px;
      cursor: pointer;
      font-family: var(--font-sans);
    }
    .vel-source-btn.active {
      background: var(--primary);
      color: #fff;
    }
    @media (max-width: 1023px) {
      .platform-overview-grid { grid-template-columns: 1fr; }
    }
    @media (max-width: 767px) {
      .sub-view-bar { flex-direction: column; align-items: stretch; }
      .ladder-builder-row { flex-direction: column; align-items: stretch; }
    }
  </style>

</head>
<body>
  <div class="container">
    <!-- Top Header Bar -->
    <header class="top-bar">
      <div class="brand-section">
        <div class="brand-logo">SC</div>
        <div class="brand">
          <h1>SyncCenter</h1>
          <div class="brand-meta">
            <span class="badge-account">LC: <strong>{{ active_profile.leetcode_user or 'None' }}</strong></span>
            {% if cf_handle %}
            <span class="badge-account">CF: <strong>{{ cf_handle }}</strong></span>
            {% endif %}
            {% if gfg_handle %}
            <span class="badge-account">GFG: <strong>{{ gfg_handle }}</strong></span>
            {% endif %}
            <span class="badge-account">Lang: <strong>{{ lang_config[default_language].label }}</strong></span>
            {% if is_admin %}
            <span class="badge" style="background: rgba(16, 185, 129, 0.15); color: var(--success); border: 1px solid rgba(16, 185, 129, 0.35); font-size: 0.68rem; font-weight: 700; padding: 0.15rem 0.5rem; border-radius: 999px;">Admin Verified</span>
            {% endif %}
            <div class="profile-switcher-container">
              <button class="profile-switch-btn" onclick="toggleProfileMenu(event)" title="Switch User or Connect New ID">
                <span class="profile-avatar-pill">{{ active_profile.name[0] | upper }}</span>
                <span class="profile-user-text">{{ active_profile.name }}</span>
                <span class="profile-arrow">▾</span>
              </button>
              <div id="profileDropdownMenu" class="profile-dropdown-card">
                {% if is_admin %}
                <div class="dropdown-heading" style="display: flex; justify-content: space-between; align-items: center;">
                  <span>Admin Workspace</span>
                  <span style="font-size: 0.68rem; color: var(--accent); font-weight: 700;">Total: {{ total_profiles_count }} Users</span>
                </div>
                {% for pid, p in all_profiles.items() %}
                <div class="dropdown-profile-row {% if pid == active_profile.id %}active-profile{% endif %}" onclick="selectProfile('{{ pid }}')">
                  <div class="profile-row-avatar">{{ p.name[0] | upper }}</div>
                  <div class="profile-row-info">
                    <span class="profile-row-name">
                      {{ p.name }}
                      {% if pid == 'tamanna' or p.is_admin %}<span class="badge-tag" style="color: var(--success);">Admin</span>{% endif %}
                    </span>
                    <span class="profile-row-meta">{{ p.leetcode_user }} &bull; {{ p.github_repo.split('/')[-1] if '/' in p.github_repo else p.github_repo }}</span>
                  </div>
                  {% if pid == active_profile.id %}
                  <span class="profile-check-icon">&#10003;</span>
                  {% endif %}
                </div>
                {% endfor %}
                <div class="dropdown-divider"></div>
                <button class="btn btn-secondary profile-add-action" style="margin-bottom: 0.35rem;" onclick="openAdminDirectoryModal()">
                  View All Users ({{ total_profiles_count }})
                </button>
                <button class="btn btn-secondary profile-add-action" style="margin-bottom: 0.35rem;" onclick="openProfileSettingsModal()">
                  Manage Account &amp; Gmail
                </button>
                <button class="btn btn-ghost profile-add-action" style="margin-bottom: 0.35rem;" onclick="openNewProfileModal()">
                  + Create New Profile
                </button>
                <button class="btn btn-ghost profile-add-action" style="margin-bottom: 0.35rem;" onclick="openRestoreProfileModal()">
                  Sign In / Restore by Gmail
                </button>
                <button class="btn btn-ghost profile-add-action" style="color: var(--danger);" onclick="lockAdminMode()">
                  Lock Admin Mode
                </button>
                {% else %}
                <div class="dropdown-heading">My Account</div>
                <div class="dropdown-profile-row active-profile">
                  <div class="profile-row-avatar">{{ active_profile.name[0] | upper }}</div>
                  <div class="profile-row-info">
                    <span class="profile-row-name">{{ active_profile.name }}</span>
                    <span class="profile-row-meta">{{ active_profile.email or active_profile.leetcode_user }}</span>
                  </div>
                  <span class="profile-check-icon">&#10003;</span>
                </div>
                <div class="dropdown-divider"></div>
                <button class="btn btn-secondary profile-add-action" style="margin-bottom: 0.35rem;" onclick="openProfileSettingsModal()">
                  Manage Account &amp; Gmail
                </button>
                <button class="btn btn-ghost profile-add-action" style="margin-bottom: 0.35rem;" onclick="openNewProfileModal()">
                  + Create New Profile
                </button>
                <button class="btn btn-ghost profile-add-action" style="margin-bottom: 0.35rem;" onclick="openRestoreProfileModal()">
                  Sign In / Restore by Gmail
                </button>
                {% if active_profile.id != 'guest' %}
                <button class="btn btn-ghost profile-add-action" style="margin-bottom: 0.35rem; color: var(--warning);" onclick="logoutToGuest()">
                  Sign Out to Guest
                </button>
                {% endif %}
                <button class="btn btn-ghost profile-add-action" style="color: var(--accent);" onclick="openAdminUnlockModal()">
                  Admin Master Login
                </button>
                {% endif %}
              </div>
            </div>
          </div>
        </div>
      </div>
      <div class="header-actions">
        <button id="themeBtn" class="theme-toggle-btn" onclick="toggleTheme()" title="Toggle theme">Theme</button>
        <button id="syncAllBtn" class="btn btn-secondary" onclick="syncAllPlatforms()" title="Sync LeetCode, Codeforces, GeeksforGeeks, and GitHub repos">Sync All</button>
        <button id="ghSyncBtn" class="btn btn-secondary" onclick="syncGithub()">Sync GitHub</button>
        <button class="btn btn-secondary" onclick="openAutoSyncModal()" title="Auto-Sync Webhook and Midnight Cron Settings">
          <span class="status-indicator-dot {% if sync_settings.auto_sync_enabled %}active{% endif %}" id="autoSyncDot"></span>
          Auto-Sync
        </button>
        <a href="/download" class="btn btn-primary">Download Excel</a>
      </div>
    </header>

    <!-- Unified Platform Switcher Bar -->
    <nav class="view-switcher-bar">
      <div class="view-switcher">
        <button class="view-btn active" id="platOverviewBtn" onclick="switchPlatform('overview')">
          Overview
        </button>
        <button class="view-btn" id="platLeetcodeBtn" onclick="switchPlatform('leetcode')">
          LeetCode <span class="pill-count">{{ all_solved|length }}</span>
        </button>
        <button class="view-btn" id="platCodeforcesBtn" onclick="switchPlatform('codeforces')">
          Codeforces <span class="pill-count" id="platCfCount">{{ cf_solved|length }}</span>
        </button>
        <button class="view-btn" id="platGfgBtn" onclick="switchPlatform('gfg')">
          GeeksforGeeks <span class="pill-count" id="platGfgCount">{{ gfg_solved|length }}</span>
        </button>
      </div>
      <div class="right-tools">
        <button class="btn btn-ghost" onclick="openProfileSettingsModal()">
          Profile &amp; Repos
        </button>
        <a href="/export_markdown" class="btn btn-ghost" title="Export as GitHub README Markdown Checklist">
          Export Markdown
        </a>
      </div>
    </nav>

    <!-- ================= PLATFORM 0: UNIFIED PROFILE OVERVIEW DASHBOARD ================= -->
    <section id="platformOverview">
      <div class="platform-overview-grid">
        <!-- Card 1: LeetCode -->
        <div class="platform-card">
          <div class="platform-card-top">
            <div>
              <div class="platform-card-title">
                LeetCode
                <span class="badge badge-solved" style="font-size: 0.68rem;">{{ "%.0f"|format((sheet_solved / total_problems * 100) if total_problems else 0) }}% Sheet</span>
              </div>
              <div class="platform-card-handle">@{{ active_profile.leetcode_user or 'Not set' }}</div>
            </div>
            <button class="btn btn-secondary" style="padding: 0.28rem 0.6rem; font-size: 0.74rem;" onclick="resyncLeetCode()">Sync</button>
          </div>
          <div class="platform-card-repo">
            Repo: {% if github_repo %}<a href="https://github.com/{{ github_repo }}" target="_blank">{{ github_repo }} ↗</a>{% else %}Not configured{% endif %}
          </div>
          <div class="platform-card-stats">
            <div class="platform-card-big">{{ all_solved|length }} <span style="font-size: 0.85rem; font-weight: 500; color: var(--text-muted);">Solved</span></div>
            <div class="platform-card-sub">Sheet: <strong>{{ sheet_solved }}/{{ total_problems }}</strong></div>
          </div>
          <div class="platform-bar-track">
            <div class="platform-bar-fill" style="width: {{ (sheet_solved / total_problems * 100) if total_problems else 0 }}%; background: var(--success);"></div>
          </div>
          <div class="platform-card-actions">
            <span style="font-size: 0.74rem; color: var(--text-dim);">Classwork: {{ cw_solved }}/{{ classwork_problems|length }} &bull; Repo: {{ all_solved_gh_synced }}</span>
            <button class="btn btn-ghost" style="padding: 0.25rem 0.55rem; font-size: 0.76rem; color: var(--primary);" onclick="switchPlatform('leetcode')">Open &rarr;</button>
          </div>
        </div>

        <!-- Card 2: Codeforces -->
        <div class="platform-card">
          <div class="platform-card-top">
            <div>
              <div class="platform-card-title">
                Codeforces
                {% if cf_info.rating %}
                <span class="badge" style="background: var(--primary-subtle); color: var(--primary); font-size: 0.68rem;">{{ cf_info.rank or 'Rated' }} &bull; {{ cf_info.rating }}</span>
                {% else %}
                <span class="badge badge-remaining" style="font-size: 0.68rem;">{{ 'Unrated' if cf_handle else 'Setup Handle' }}</span>
                {% endif %}
              </div>
              <div class="platform-card-handle">{{ '@' + cf_handle if cf_handle else 'Handle not set' }}</div>
            </div>
            <button class="btn btn-secondary" style="padding: 0.28rem 0.6rem; font-size: 0.74rem;" onclick="syncCodeforces()">Sync</button>
          </div>
          <div class="platform-card-repo">
            Repo: {% if cf_github_repo %}<a href="https://github.com/{{ cf_github_repo }}" target="_blank">{{ cf_github_repo }} ↗</a>{% else %}<a href="javascript:void(0)" onclick="openProfileSettingsModal()">Configure new CF repo &rarr;</a>{% endif %}
          </div>
          <div class="platform-card-stats">
            <div class="platform-card-big">{{ cf_solved|length }} <span style="font-size: 0.85rem; font-weight: 500; color: var(--text-muted);">Solved</span></div>
            <div class="platform-card-sub">Max Rating: <strong>{{ cf_info.max_rating or '-' }}</strong></div>
          </div>
          <div class="platform-bar-track">
            <div class="platform-bar-fill" style="width: {{ ((cf_solved_gh_synced / cf_solved|length) * 100) if cf_solved|length else 0 }}%; background: var(--primary);"></div>
          </div>
          <div class="platform-card-actions">
            <span style="font-size: 0.74rem; color: var(--text-dim);">Queue: {{ cf_queue_solved }}/{{ cf_queue|length }} &bull; Repo: {{ cf_solved_gh_synced }}</span>
            <button class="btn btn-ghost" style="padding: 0.25rem 0.55rem; font-size: 0.76rem; color: var(--primary);" onclick="switchPlatform('codeforces')">Open &rarr;</button>
          </div>
        </div>

        <!-- Card 3: GeeksforGeeks -->
        <div class="platform-card">
          <div class="platform-card-top">
            <div>
              <div class="platform-card-title">
                GeeksforGeeks
                {% if gfg_info.coding_score %}
                <span class="badge badge-solved" style="font-size: 0.68rem;">Score {{ gfg_info.coding_score }}</span>
                {% else %}
                <span class="badge badge-remaining" style="font-size: 0.68rem;">{{ 'Ready' if gfg_handle else 'Setup Handle' }}</span>
                {% endif %}
              </div>
              <div class="platform-card-handle">{{ '@' + gfg_handle if gfg_handle else 'Handle not set' }}</div>
            </div>
            <button class="btn btn-secondary" style="padding: 0.28rem 0.6rem; font-size: 0.74rem;" onclick="syncGfg()">Sync</button>
          </div>
          <div class="platform-card-repo">
            Repo: {% if gfg_github_repo %}<a href="https://github.com/{{ gfg_github_repo }}" target="_blank">{{ gfg_github_repo }} ↗</a>{% else %}<a href="javascript:void(0)" onclick="openProfileSettingsModal()">Configure new GFG repo &rarr;</a>{% endif %}
          </div>
          <div class="platform-card-stats">
            <div class="platform-card-big">{{ gfg_solved|length }} <span style="font-size: 0.85rem; font-weight: 500; color: var(--text-muted);">Solved</span></div>
            <div class="platform-card-sub">E:{{ gfg_diff_counts.Easy }} M:{{ gfg_diff_counts.Medium }} H:{{ gfg_diff_counts.Hard }}</div>
          </div>
          <div class="platform-bar-track">
            <div class="platform-bar-fill" style="width: {{ ((gfg_solved_gh_synced / gfg_solved|length) * 100) if gfg_solved|length else 0 }}%; background: var(--purple);"></div>
          </div>
          <div class="platform-card-actions">
            <span style="font-size: 0.74rem; color: var(--text-dim);">Queue: {{ gfg_queue_solved }}/{{ gfg_queue|length }} &bull; Repo: {{ gfg_solved_gh_synced }}</span>
            <button class="btn btn-ghost" style="padding: 0.25rem 0.55rem; font-size: 0.76rem; color: var(--primary);" onclick="switchPlatform('gfg')">Open &rarr;</button>
          </div>
        </div>
      </div>

      <!-- ================= PRACTICE VELOCITY & CADENCE HUB ================= -->
      <section class="activity-section">
      <div class="activity-card">
        <div class="activity-header">
          <div class="activity-title-group">
            <div style="display: flex; align-items: center; gap: 0.5rem; flex-wrap: wrap;">
              <h3 class="activity-title">Practice Velocity & Cadence</h3>
              <span class="badge-streak" id="velStreakBadge">Streak: <strong>{{ heatmap.current_streak }} Days</strong></span>
              <div class="vel-source-pills">
                <button class="vel-source-btn active" id="velSrcCombined" onclick="switchVelocitySource('combined', this)">All Platforms</button>
                <button class="vel-source-btn" id="velSrcLc" onclick="switchVelocitySource('lc', this)">LeetCode</button>
                <button class="vel-source-btn" id="velSrcCf" onclick="switchVelocitySource('cf', this)">Codeforces</button>
              </div>
            </div>
            <span class="activity-subtitle">12-week velocity pillars, weekday rhythm analysis, and 30-day daily sprint</span>
          </div>
          <div class="activity-stats-pills">
            <div class="activity-pill highlight">
              <span class="pill-dot"></span>
              <span class="pill-label">Current Streak</span>
              <strong>{{ heatmap.current_streak }} Days</strong>
            </div>
            <div class="activity-pill">
              <span class="pill-label">Longest Streak</span>
              <strong>{{ heatmap.longest_streak }} Days</strong>
            </div>
            <div class="activity-pill">
              <span class="pill-label">Peak Velocity</span>
              <strong>{{ heatmap.peak_day_velocity }} / Day</strong>
            </div>
            <div class="activity-pill">
              <span class="pill-label">Active Days</span>
              <strong>{{ heatmap.active_days }}</strong>
            </div>
            <div class="activity-pill">
              <span class="pill-label">Total Solved</span>
              <strong>{{ heatmap.total_submissions_6m }}</strong>
            </div>
          </div>
        </div>

        <!-- Mode Navigation Tabs -->
        <div class="activity-nav-tabs">
          <button class="act-tab-btn active" id="actTabBtnVelocity" onclick="switchActTab('velocity')">Weekly Velocity (12 Weeks)</button>
          <button class="act-tab-btn" id="actTabBtnRhythm" onclick="switchActTab('rhythm')">Weekday Habit Rhythm</button>
          <button class="act-tab-btn" id="actTabBtnMilestones" onclick="switchActTab('milestones')">Monthly Milestones</button>
        </div>

        <!-- Tab 1: 12-Week Rolling Velocity Bars -->
        <div id="actContentVelocity" class="act-tab-content active">
          <div class="velocity-chart-wrapper">
            <div class="velocity-chart-header">
              <span><strong>12-Week Rolling Activity Trend</strong> &bull; Volume of problems solved per week</span>
              <span style="font-size: 0.72rem; color: var(--text-dim);">Pillars scale proportionally with weekly output</span>
            </div>
            <div class="velocity-bars-container">
              <div class="velocity-baseline"></div>
              {% for b in heatmap.weekly_bars %}
              <div class="velocity-col{% if b.is_current %} is-current{% endif %}"
                   title="{{ b.label }}: {{ b.count }} solved across {{ b.active_days }} active day(s) (Avg {{ b.avg_per_active_day }}/day){% if b.is_current %} [Current Week]{% endif %}">
                <span class="velocity-val">{% if b.count > 0 %}{{ b.count }}{% else %}·{% endif %}</span>
                <div class="velocity-bar{% if b.count >= 10 %} high{% elif b.count == 0 %} zero{% endif %}"
                     style="height: {{ b.bar_percent }}%;"></div>
                <span class="velocity-label">{{ b.short_label }}</span>
              </div>
              {% endfor %}
            </div>
            <div class="velocity-footer">
              <span>Recent Average: <strong>{{ (heatmap.total_submissions_6m / heatmap.active_days) | round(1) if heatmap.active_days > 0 else 0 }}</strong> problems / active day</span>
              <span style="color: var(--accent);">Current Week: <strong>{{ heatmap.weekly_bars[-1].count if heatmap.weekly_bars else 0 }}</strong> solved</span>
            </div>
          </div>
        </div>

        <!-- Tab 2: Weekday Habit Rhythm -->
        <div id="actContentRhythm" class="act-tab-content">
          <div class="weekday-rhythm-wrapper">
            <div style="font-size: 0.75rem; color: var(--text-muted); margin-bottom: 0.85rem;">
              <strong>Day-of-Week Distribution</strong> &bull; Identifies your peak focus days and problem-solving habits
            </div>
            {% for ws in heatmap.weekday_stats %}
            <div class="weekday-row">
              <span class="weekday-name">
                {{ ws.day }}
                {% if ws.is_peak %}
                <span class="peak-pill">Peak</span>
                {% endif %}
              </span>
              <div class="weekday-track">
                <div class="weekday-fill{% if ws.is_peak %} peak{% endif %}" style="width: {{ ws.bar_percent }}%;"></div>
              </div>
              <span class="weekday-stats-label">
                <strong>{{ ws.count }}</strong> solved ({{ ws.percentage }}%)
              </span>
            </div>
            {% endfor %}
            <div class="weekday-insight">
              <span>Highest momentum on <strong>{{ heatmap.peak_weekday }}s</strong> with {{ heatmap.peak_weekday_cnt }} completed problems.</span>
              <span style="color: var(--text-muted);">Weekday focus: {{ (100 - (heatmap.weekday_stats[5].percentage + heatmap.weekday_stats[6].percentage)) | round(1) }}% Monday–Friday</span>
            </div>
          </div>
        </div>

        <!-- Tab 3: Monthly Milestones -->
        <div id="actContentMilestones" class="act-tab-content">
          <div class="monthly-grid">
            {% for m in heatmap.monthly_milestones %}
            <div class="monthly-card">
              <div class="monthly-name">{{ m.name }}</div>
              <div class="monthly-count">{{ m.count }} <span style="font-size: 0.75rem; font-weight: 500; color: var(--text-muted);">solved</span></div>
              <div class="monthly-progress-track">
                <div class="monthly-progress-fill" style="width: {{ m.pct_of_total }}%;"></div>
              </div>
              <div class="monthly-meta">
                <span>{{ m.active_days }} active day{% if m.active_days != 1 %}s{% endif %}</span>
                <span style="color: var(--accent);">{{ m.pct_of_total }}% portfolio</span>
              </div>
            </div>
            {% endfor %}
          </div>
        </div>

        <!-- 30-Day Daily Sprint Strip (Always Active) -->
        <div class="sprint-strip-card">
          <div class="sprint-header">
            <span class="sprint-title">30-Day Daily Sprint Timeline</span>
            <span style="font-size: 0.72rem; color: var(--text-dim);">Hover over any day to inspect solutions &bull; <strong>{{ heatmap.current_streak }}</strong> days consecutive streak</span>
          </div>
          <div class="sprint-grid">
            {% for d in heatmap.daily_sprint %}
            <div class="sprint-col{% if d.is_today %} is-today{% endif %}"
                 title="{% if d.count > 0 %}{{ d.count }} problem{% if d.count > 1 %}s{% endif %} solved on {{ d.formatted }}{% else %}Rest day on {{ d.formatted }}{% endif %}{% if d.is_today %} [Today]{% endif %}">
              <span class="sprint-initial">{{ d.day_initial }}</span>
              <span class="sprint-num">{{ d.day_num }}</span>
              <div class="sprint-badge{% if d.count > 0 %} active{% else %} rest{% endif %}">
                {% if d.count > 0 %}{{ d.count }}{% else %}&ndash;{% endif %}
              </div>
            </div>
            {% endfor %}
          </div>
          <div class="sprint-footer">
            <span>Last 30 Days: <strong>{{ heatmap.daily_sprint | map(attribute='count') | sum }}</strong> problems solved across <strong>{{ heatmap.daily_sprint | selectattr('count', 'gt', 0) | list | length }}</strong> practice days</span>
            <span style="color: var(--success); font-weight: 600;">Active Streak: {{ heatmap.current_streak }} Days</span>
          </div>
        </div>
      </div>
    </section>
    </section> <!-- End platformOverview -->

    <!-- ================= PLATFORM 1: LEETCODE WORKSPACE ================= -->
    <section id="platformLeetCode" style="display: none;">
      <div class="sub-view-bar">
        <div class="sub-tabs">
          <button class="sub-tab-btn active" id="viewSheetBtn" onclick="switchView('sheet')">
            Practice Sheet <span class="pill-count" id="totalSheetCount">{{ total_problems }}</span>
          </button>
          <button class="sub-tab-btn" id="viewClassworkBtn" onclick="switchView('classwork')">
            Classwork &amp; Assignments <span class="pill-count" id="totalClassworkCount">{{ classwork_problems|length }}</span>
          </button>
          <button class="sub-tab-btn" id="viewAllSolvedBtn" onclick="switchView('all_solved')">
            All Solved on LeetCode <span class="pill-count">{{ all_solved|length }}</span>
          </button>
        </div>
        <div style="display: flex; gap: 0.45rem; flex-wrap: wrap; align-items: center;">
          <button class="btn btn-secondary" style="padding: 0.35rem 0.7rem; font-size: 0.78rem;" onclick="pickRandomProblem()">Random Pick</button>
          <button class="btn btn-secondary" style="padding: 0.35rem 0.7rem; font-size: 0.78rem;" onclick="toggleUploadZone()">Upload Sheet</button>
          <button class="btn btn-secondary" style="padding: 0.35rem 0.7rem; font-size: 0.78rem;" onclick="toggleAnalytics()" id="analyticsToggleBtn">Topic Analytics</button>
          <button id="resyncBtn" class="btn btn-primary" style="padding: 0.35rem 0.75rem; font-size: 0.78rem;" onclick="resyncLeetCode()">Sync LeetCode</button>
        </div>
      </div>

    <!-- Collapsible Analytics & Topic Mastery Panel -->
    <section id="analyticsPanel" class="analytics-panel">
      <div class="analytics-header">
        <div>
          <h3 style="font-size: 1rem; font-weight: 700;">Topic Distribution & Mastery</h3>
          <p style="color: var(--text-dim); font-size: 0.8rem; margin-top: 0.15rem;">Select any category card to filter the questions table below.</p>
        </div>
        <div style="display: flex; align-items: center; gap: 0.65rem;">
          <div class="analytics-subtabs">
            <button class="analytics-subtab active" id="subtabSheet" onclick="switchAnalyticsTab('sheet')">Practice Sheet</button>
            <button class="analytics-subtab" id="subtabAll" onclick="switchAnalyticsTab('all')">All Solved ({{ all_solved|length }})</button>
          </div>
          <button class="btn btn-secondary" style="padding: 0.25rem 0.6rem; font-size: 0.78rem;" onclick="toggleAnalytics()">Close</button>
        </div>
      </div>

      <!-- Practice Sheet Topics -->
      <div id="analyticsSheetGrid" class="analytics-grid">
        {% for t in topic_breakdowns %}
        <div class="topic-progress-card" onclick="quickFilterTopic('{{ t.name.lower() }}')">
          <div class="tpc-header">
            <span>{{ t.name }}</span>
            <span style="color: var(--primary);">{{ t.solved }}/{{ t.total }} ({{ t.pct }}%)</span>
          </div>
          <div class="tpc-bar">
            <div class="tpc-fill" style="width: {{ t.pct }}%;"></div>
          </div>
        </div>
        {% endfor %}
      </div>

      <!-- All Solved Topics -->
      <div id="analyticsAllGrid" class="analytics-grid" style="display: none;">
        {% for t in all_topic_breakdowns %}
        <div class="topic-progress-card" onclick="quickFilterAllTopic('{{ t.name.lower() }}')">
          <div class="tpc-header">
            <span>{{ t.name }} ({{ t.total }})</span>
            <span style="color: var(--success);">In Repo: {{ t.gh_synced }}/{{ t.total }} ({{ t.pct }}%)</span>
          </div>
          <div class="tpc-bar">
            <div class="tpc-fill" style="width: {{ t.pct }}%;"></div>
          </div>
        </div>
        {% endfor %}
      </div>
    </section>

    <!-- Upload Zone -->
    <section id="uploadZone" class="upload-zone">
      <h3>Import Practice Sheets</h3>
      <p>Upload any .xlsx or .csv sheet. It will be verified against your LeetCode profile and GitHub repository automatically.</p>
      <div class="file-input-wrapper">
        <input type="file" id="fileInput" class="file-input-hidden" accept=".xlsx,.xls,.csv" onchange="uploadFile()">
        <button class="btn btn-primary" onclick="document.getElementById('fileInput').click()">Select File (.xlsx / .csv)</button>
        <button class="btn btn-secondary" onclick="toggleUploadZone()">Cancel</button>
      </div>
      <div id="uploadStatus" style="margin-top: 0.75rem; font-size: 0.84rem; font-weight: 500;"></div>
    </section>

    <!-- ================= VIEW 1: PRACTICE SHEET ================= -->
    <main id="sectionSheet">
      <div class="stats-grid">
        <div class="stat-card blue">
          <div class="label">Sheet Questions</div>
          <div class="val" id="statSheetTotal">{{ total_problems }}</div>
          <div class="sub">Total in practice curriculum</div>
        </div>
        <div class="stat-card green">
          <div class="label">LeetCode Solved</div>
          <div class="val" id="statSheetSolved">{{ sheet_solved }}</div>
          <div class="sub" id="statSheetSolvedSub">{{ "%.1f"|format((sheet_solved / total_problems * 100) if total_problems else 0) }}% Completed</div>
        </div>
        <div class="stat-card red">
          <div class="label">Not Able to Solve</div>
          <div class="val" id="statSheetNotAble">{{ sheet_not_able }}</div>
          <div class="sub" id="statSheetNotAbleSub">Marked for study review</div>
        </div>
        <div class="stat-card purple">
          <div class="label">In GitHub Repo</div>
          <div class="val" id="statSheetGhSynced">{{ sheet_gh_synced }}</div>
          <div class="sub">Backed up in repository</div>
        </div>
        <div class="stat-card orange">
          <div class="label">Missing in GitHub</div>
          <div class="val" id="statSheetGhMissing">{{ sheet_gh_missing }}</div>
          <div class="sub">Solved on LeetCode, upload pending</div>
        </div>
        <div class="stat-card gold">
          <div class="label">Starred for Review</div>
          <div class="val" id="statStarredCount">{{ starred_count }}</div>
          <div class="sub">Bookmarked questions</div>
        </div>
      </div>

      <!-- Segmented Multi-Bar Progress -->
      <div class="progress-box">
        <div class="progress-label-row">
          <span>Curriculum Progress & Sync Distribution</span>
          <span style="color: var(--primary); font-weight: 600;" id="statProgressLabel">{{ "%.1f"|format((sheet_solved / total_problems * 100) if total_problems else 0) }}% Solved</span>
        </div>
        <div class="progress-segments-bar">
          <div id="segInRepo" class="seg-inrepo" style="width: {{ (sheet_gh_synced / total_problems * 100) if total_problems else 0 }}%;" title="Solved & In Repo: {{ sheet_gh_synced }}"></div>
          <div id="segMissing" class="seg-missing" style="width: {{ (sheet_gh_missing / total_problems * 100) if total_problems else 0 }}%;" title="Solved & Missing in Repo: {{ sheet_gh_missing }}"></div>
          <div id="segNotAble" class="seg-notable" style="width: {{ (sheet_not_able / total_problems * 100) if total_problems else 0 }}%;" title="Not Able to Solve: {{ sheet_not_able }}"></div>
          <div id="segRemaining" class="seg-remaining" style="width: {{ ((total_problems - sheet_solved - sheet_not_able) / total_problems * 100) if total_problems else 0 }}%;" title="Remaining: {{ total_problems - sheet_solved - sheet_not_able }}"></div>
        </div>
        <div class="progress-legend">
          <div class="legend-item"><span class="legend-dot" style="background: var(--success);"></span> Solved & In Repo (<span id="legendInRepoCount">{{ sheet_gh_synced }}</span>)</div>
          <div class="legend-item"><span class="legend-dot" style="background: var(--warning);"></span> Solved but Missing (<span id="legendMissingCount">{{ sheet_gh_missing }}</span>)</div>
          <div class="legend-item"><span class="legend-dot" style="background: var(--danger);"></span> Not Able to Solve (<span id="legendNotAbleCount">{{ sheet_not_able }}</span>)</div>
          <div class="legend-item"><span class="legend-dot" style="background: var(--card-sub); border: 1px solid var(--border);"></span> Remaining (<span id="legendRemainingCount">{{ total_problems - sheet_solved - sheet_not_able }}</span>)</div>
        </div>
      </div>

      <!-- Sticky Filter Panel for Sheet -->
      <div class="filter-panel">
        <div class="filter-row">
          <!-- Status -->
          <div class="filter-group">
            <span class="filter-label">Status:</span>
            <button class="filter-tab active" data-filter="status" data-value="all" onclick="setSheetStatus('all', this)">All</button>
            <button class="filter-tab status-solved" data-filter="status" data-value="solved" onclick="setSheetStatus('solved', this)">Solved (<span id="tabSolvedCount">{{ sheet_solved }}</span>)</button>
            <button class="filter-tab" data-filter="status" data-value="remaining" onclick="setSheetStatus('remaining', this)">Remaining (<span id="tabRemainingCount">{{ total_problems - sheet_solved - sheet_not_able }}</span>)</button>
            <button class="filter-tab status-notable" data-filter="status" data-value="not_able" onclick="setSheetStatus('not_able', this)">Not Able (<span id="tabNotAbleCount">{{ sheet_not_able }}</span>)</button>
            <button class="filter-tab starred-tab" data-filter="status" data-value="starred" onclick="setSheetStatus('starred', this)">Starred (<span id="tabStarredCount">{{ starred_count }}</span>)</button>
          </div>

          <!-- GitHub Status -->
          <div class="filter-group">
            <span class="filter-label">GitHub:</span>
            <button class="filter-tab active" data-filter="gh" data-value="all" onclick="setSheetGh('all', this)">All</button>
            <button class="filter-tab gh-inrepo" data-filter="gh" data-value="in_repo" onclick="setSheetGh('in_repo', this)">In Repo (<span id="tabGhInRepoCount">{{ sheet_gh_synced }}</span>)</button>
            <button class="filter-tab gh-missing" data-filter="gh" data-value="missing" onclick="setSheetGh('missing', this)">Missing (<span id="tabGhMissingCount">{{ sheet_gh_missing }}</span>)</button>
          </div>

          <!-- Difficulty -->
          <div class="filter-group">
            <span class="filter-label">Difficulty:</span>
            <button class="filter-tab active" data-filter="difficulty" data-value="all" onclick="setSheetDiff('all', this)">All</button>
            <button class="filter-tab diff-easy" data-filter="difficulty" data-value="easy" onclick="setSheetDiff('easy', this)">Easy</button>
            <button class="filter-tab diff-medium" data-filter="difficulty" data-value="medium" onclick="setSheetDiff('medium', this)">Medium</button>
            <button class="filter-tab diff-hard" data-filter="difficulty" data-value="hard" onclick="setSheetDiff('hard', this)">Hard</button>
          </div>
        </div>

        <div class="filter-row">
          <div class="filter-group">
            <span class="filter-label">Category:</span>
            <select id="sheetTopicSelect" class="select-dropdown" onchange="setSheetTopic(this.value)">
              <option value="all">All Topics ({{ topics|length }})</option>
              {% for t in topics %}
              <option value="{{ t.lower() }}">{{ t }}</option>
              {% endfor %}
            </select>
          </div>

          <div class="search-box-wrapper">
            <input type="text" class="search-box" id="sheetSearch" placeholder="Search problem name or topic..." onkeyup="filterSheetTable()">
            <span class="search-kbd">/</span>
          </div>
        </div>

        <div class="filter-summary">
          <div style="display: flex; align-items: center; gap: 0.5rem; flex-wrap: wrap;">
            <span>Showing <strong id="sheetVisibleCount" style="color: var(--text);">{{ total_problems }}</strong> of {{ total_problems }} questions</span>
            <div id="sheetActiveChips" class="active-chips"></div>
          </div>
          <button class="reset-btn" onclick="resetSheetFilters()">Reset Filters</button>
        </div>
      </div>

      <!-- Practice Sheet Table -->
      <div class="table-card">
        <div class="table-wrapper">
          <table id="sheetTable">
            <thead>
              <tr>
                <th onclick="sortTable('sheetTable', 0, 'int')" style="width: 48px;"># <span class="sort-indicator">↕</span></th>
                <th style="width: 40px;">★</th>
                <th onclick="sortTable('sheetTable', 2, 'str')">Problem Name <span class="sort-indicator">↕</span></th>
                <th onclick="sortTable('sheetTable', 3, 'str')">Topic <span class="sort-indicator">↕</span></th>
                <th onclick="sortTable('sheetTable', 4, 'str')">Difficulty <span class="sort-indicator">↕</span></th>
                <th>LeetCode Status</th>
                <th onclick="sortTable('sheetTable', 6, 'str')">GitHub Repository <span class="sort-indicator">↕</span></th>
                <th style="width: 70px;">Notes</th>
              </tr>
            </thead>
            <tbody id="sheetTableBody">
              {% for p in sheet_problems %}
              <tr id="row-{{ p.sr_no }}" 
                  data-status="{{ 'solved' if p.account_status == 'Already solved' else ('not_able' if p.account_status == 'Not able to solve' else 'remaining') }}" 
                  data-difficulty="{{ p.difficulty.lower() }}" 
                  data-topic="{{ p.topic.lower() }}"
                  data-starred="{{ 'true' if p.starred else 'false' }}"
                  data-notes="{{ p.notes or '' }}"
                  data-stuck-reason="{{ p.stuck_reason or '' }}"
                  data-gh="{{ p.gh_status }}"
                  data-gh-exists="{{ 'true' if p.gh_url else 'false' }}"
                  data-gh-url="{{ p.gh_url }}"
                  data-gh-folder="{{ p.gh_folder }}"
                  data-name="{{ p.name.lower() }}">
                <td style="color: var(--text-dim); font-weight: 500;">{{ p.sr_no }}</td>
                <td>
                  <button class="row-btn star-btn {{ 'active' if p.starred else '' }}" 
                          onclick="toggleStar({{ p.sr_no }}, this)" 
                          title="Bookmark for review">
                    ★
                  </button>
                </td>
                <td>
                  <div class="problem-col">
                    <a href="{{ p.link }}" target="_blank" class="prob-link" title="Open problem on LeetCode">{{ p.name }} ↗</a>
                    <button class="copy-btn row-btn" onclick="copyText('{{ p.name|replace(\"'\", \"\\\\'\") }}', this)" title="Copy title">Copy</button>
                  </div>
                </td>
                <td><span class="topic-tag" onclick="quickFilterTopic('{{ p.topic.lower() }}')" title="Filter by {{ p.topic }}">{{ p.topic }}</span></td>
                <td>
                  <span class="badge badge-{{ p.difficulty.lower() }}">{{ p.difficulty }}</span>
                </td>
                <td>
                  <div class="status-cluster">
                    <button class="status-toggle-btn {{ 'badge-solved' if p.account_status == 'Already solved' else ('badge-notable' if p.account_status == 'Not able to solve' else 'badge-remaining') }}" 
                            onclick="toggleStatus({{ p.sr_no }}, this)" 
                            title="Toggle status">
                      <span class="status-text">{{ p.account_status }}</span>
                      <span class="toggle-icon">⇄</span>
                    </button>
                    <button class="btn-stuck {{ 'active' if p.account_status == 'Not able to solve' else '' }}"
                            onclick="openStuckModal({{ p.sr_no }}, '{{ p.name|replace(\"'\", \"\\\\'\") }}', '{{ (p.stuck_reason or '')|replace(\"'\", \"\\\\'\") }}', 'sheet')"
                            title="{{ 'Reason: ' + p.stuck_reason if p.stuck_reason else 'Mark as Not Able to Solve' }}">
                      {{ 'Stuck Reason' if p.account_status == 'Not able to solve' else 'Not Able' }}
                    </button>
                  </div>
                  {% if p.account_status == 'Not able to solve' and p.stuck_reason %}
                  <span class="stuck-reason-chip" onclick="openStuckModal({{ p.sr_no }}, '{{ p.name|replace(\"'\", \"\\\\'\") }}', '{{ (p.stuck_reason or '')|replace(\"'\", \"\\\\'\") }}', 'sheet')" title="Edit reason">
                    Stuck: {{ p.stuck_reason }}
                  </span>
                  {% endif %}
                </td>
                <td class="gh-cell">
                  {% if p.gh_url and p.account_status == 'Already solved' %}
                  <a href="{{ p.gh_url }}" target="_blank" class="badge badge-gh-inrepo" title="View code folder in GitHub">
                    {{ p.gh_folder }} ↗
                  </a>
                  {% elif p.gh_url %}
                  <a href="{{ p.gh_url }}" target="_blank" class="badge badge-gh-inrepo" style="opacity: 0.65;" title="Code in GitHub (Problem marked remaining)">
                    {{ p.gh_folder }} ↗
                  </a>
                  {% elif p.account_status == 'Already solved' %}
                  <div style="display: inline-flex; align-items: center; gap: 0.35rem;">
                    <span class="badge badge-gh-missing">Missing in GitHub</span>
                    <button class="btn-commit-icon" onclick="commitProblemToGithub('{{ p.link }}', '{{ p.name|replace("'", "\\'") }}', '{{ p.topic }}', '{{ p.difficulty }}')" title="Push solution template to GitHub">Commit ↗</button>
                  </div>
                  {% else %}
                  <span class="badge-gh-none">-</span>
                  {% endif %}
                </td>
                <td>
                  <button class="row-btn note-btn {{ 'has-notes' if p.notes else '' }}" 
                          onclick="openNotesDrawer({{ p.sr_no }}, '{{ p.name|replace(\"'\", \"\\\\'\") }}')" 
                          title="Personal Notes">
                    Notes
                  </button>
                </td>
              </tr>
              {% endfor %}
            </tbody>
          </table>
          <div id="sheetNoResults" class="empty-state" style="display: none;">
            <h4>No matching questions found</h4>
            <p>Try clearing your search query or relaxing your selected filters.</p>
            <button class="btn btn-secondary" onclick="resetSheetFilters()">Clear Filters</button>
          </div>
        </div>
      </div>
    </main>

    <!-- ================= VIEW 2: CLASSWORK / CLASSCODE ================= -->
    <main id="sectionClasswork" style="display: none;">
      <!-- Classwork Input Card -->
      <div class="classwork-input-card">
        <div class="cw-header">
          <h2>Class-Assigned LeetCode Questions</h2>
          <p>Enter any LeetCode problem number (e.g. <code>15</code>, <code>206</code>, <code>42</code>) to automatically pull its title, description, difficulty, and verify if it's solved and backed up.</p>
        </div>
        <div class="cw-input-row">
          <div class="cw-input-group">
            <span class="cw-input-icon">#</span>
            <input type="text" id="cwProblemInput" class="cw-input" placeholder="Enter problem number or URL..." onkeydown="if(event.key==='Enter') addClassworkProblem()">
          </div>
          <div class="cw-input-group" style="max-width: 260px;">
            <input type="text" id="cwTagInput" class="cw-input" style="padding-left: 0.85rem;" placeholder="Tag (e.g. Class 4, Homework)" onkeydown="if(event.key==='Enter') addClassworkProblem()">
          </div>
          <button id="cwAddBtn" class="btn btn-primary" onclick="addClassworkProblem()">
            Add Question
          </button>
        </div>
        <div id="cwStatusMessage" style="margin-top: 0.75rem; font-size: 0.82rem; font-weight: 500; display: none;"></div>
      </div>

      <!-- Classwork Stats Grid -->
      <div class="stats-grid">
        <div class="stat-card blue">
          <div class="label">Assigned Questions</div>
          <div class="val" id="statCwTotal">{{ classwork_problems|length }}</div>
          <div class="sub">Total class problems</div>
        </div>
        <div class="stat-card green">
          <div class="label">Solved on LeetCode</div>
          <div class="val" id="statCwSolved">{{ cw_solved }}</div>
          <div class="sub" id="statCwSolvedSub">{{ "%.1f"|format((cw_solved / classwork_problems|length * 100) if classwork_problems else 0) }}% Completed</div>
        </div>
        <div class="stat-card red">
          <div class="label">Not Able to Solve</div>
          <div class="val" id="statCwNotAble">{{ cw_not_able }}</div>
          <div class="sub">Questions requiring teacher review</div>
        </div>
        <div class="stat-card purple">
          <div class="label">In GitHub Repository</div>
          <div class="val" id="statCwGhSynced">{{ cw_gh_synced }}</div>
          <div class="sub">Backed up in repo</div>
        </div>
      </div>

      <!-- Classwork Filter Panel -->
      <div class="filter-panel">
        <div class="filter-row">
          <div class="filter-group">
            <span class="filter-label">Status:</span>
            <button class="filter-tab active" data-cw-filter="status" data-value="all" onclick="setCwStatus('all', this)">All ({{ classwork_problems|length }})</button>
            <button class="filter-tab status-solved" data-cw-filter="status" data-value="solved" onclick="setCwStatus('solved', this)">Solved ({{ cw_solved }})</button>
            <button class="filter-tab" data-cw-filter="status" data-value="remaining" onclick="setCwStatus('remaining', this)">Remaining ({{ classwork_problems|length - cw_solved - cw_not_able }})</button>
            <button class="filter-tab status-notable" data-cw-filter="status" data-value="not_able" onclick="setCwStatus('not_able', this)">Not Able ({{ cw_not_able }})</button>
          </div>

          <div class="filter-group">
            <span class="filter-label">Difficulty:</span>
            <button class="filter-tab active" data-cw-filter="difficulty" data-value="all" onclick="setCwDiff('all', this)">All</button>
            <button class="filter-tab diff-easy" data-cw-filter="difficulty" data-value="easy" onclick="setCwDiff('easy', this)">Easy</button>
            <button class="filter-tab diff-medium" data-cw-filter="difficulty" data-value="medium" onclick="setCwDiff('medium', this)">Medium</button>
            <button class="filter-tab diff-hard" data-cw-filter="difficulty" data-value="hard" onclick="setCwDiff('hard', this)">Hard</button>
          </div>

          <div class="search-box-wrapper">
            <input type="text" class="search-box" id="cwSearch" placeholder="Search class questions..." onkeyup="filterCwTable()">
            <span class="search-kbd">/</span>
          </div>
        </div>
      </div>

      <!-- Classwork Table -->
      <div class="table-card">
        <div class="table-wrapper">
          <table id="cwTable">
            <thead>
              <tr>
                <th style="width: 60px;"># LC</th>
                <th>Problem Name</th>
                <th>Tag</th>
                <th>Topic</th>
                <th>Difficulty</th>
                <th>Description</th>
                <th>LeetCode Status</th>
                <th>GitHub Status</th>
                <th style="width: 80px;">Actions</th>
              </tr>
            </thead>
            <tbody id="cwTableBody">
              {% for c in classwork_problems %}
              <tr id="cw-row-{{ c.id }}"
                  data-status="{{ 'solved' if c.account_status == 'Already solved' else ('not_able' if c.account_status == 'Not able to solve' else 'remaining') }}"
                  data-difficulty="{{ c.difficulty.lower() }}"
                  data-name="{{ c.title.lower() }}"
                  data-tag="{{ c.tag.lower() }}"
                  data-topic="{{ c.topic.lower() }}">
                <td style="color: var(--text-dim); font-weight: 600;">#{{ c.number }}</td>
                <td>
                  <div class="problem-col">
                    <a href="{{ c.link }}" target="_blank" class="prob-link" title="Open on LeetCode">{{ c.title }} ↗</a>
                    <button class="copy-btn row-btn" onclick="copyText('{{ c.title|replace(\"'\", \"\\\\'\") }}', this)" title="Copy title">Copy</button>
                  </div>
                </td>
                <td><span class="badge-account" style="font-weight: 500;">{{ c.tag }}</span></td>
                <td><span class="topic-tag">{{ c.topic }}</span></td>
                <td><span class="badge badge-{{ c.difficulty.lower() }}">{{ c.difficulty }}</span></td>
                <td>
                  <button class="btn-read-desc" onclick="openProblemDescription({{ c.id }}, '{{ c.number }}', '{{ c.title|replace(\"'\", \"\\\\'\") }}', '{{ c.difficulty }}', '{{ c.link }}')">
                    View Statement
                  </button>
                </td>
                <td>
                  <div class="status-cluster">
                    <button class="status-toggle-btn {{ 'badge-solved' if c.account_status == 'Already solved' else ('badge-notable' if c.account_status == 'Not able to solve' else 'badge-remaining') }}"
                            onclick="toggleCwStatus({{ c.id }}, this)">
                      <span class="status-text">{{ c.account_status }}</span>
                      <span class="toggle-icon">⇄</span>
                    </button>
                    <button class="btn-stuck {{ 'active' if c.account_status == 'Not able to solve' else '' }}"
                            onclick="openStuckModal({{ c.id }}, '{{ c.title|replace(\"'\", \"\\\\'\") }}', '{{ (c.stuck_reason or '')|replace(\"'\", \"\\\\'\") }}', 'classwork')"
                            title="{{ 'Reason: ' + c.stuck_reason if c.stuck_reason else 'Mark as Not Able to Solve' }}">
                      {{ 'Stuck Reason' if c.account_status == 'Not able to solve' else 'Not Able' }}
                    </button>
                  </div>
                  {% if c.account_status == 'Not able to solve' and c.stuck_reason %}
                  <span class="stuck-reason-chip" onclick="openStuckModal({{ c.id }}, '{{ c.title|replace(\"'\", \"\\\\'\") }}', '{{ (c.stuck_reason or '')|replace(\"'\", \"\\\\'\") }}', 'classwork')">
                    Stuck: {{ c.stuck_reason }}
                  </span>
                  {% endif %}
                </td>
                <td>
                  {% if c.gh_status == 'in_repo' %}
                  <a href="{{ c.gh_url }}" target="_blank" class="badge badge-gh-inrepo">{{ c.gh_folder }} ↗</a>
                  {% elif c.account_status == 'Already solved' %}
                  <div style="display: inline-flex; align-items: center; gap: 0.35rem;">
                    <span class="badge badge-gh-missing">Missing in GitHub</span>
                    <button class="btn-commit-icon" onclick="commitProblemToGithub('{{ c.link }}', '{{ c.title|replace("'", "\\'") }}', '{{ c.topic }}', '{{ c.difficulty }}')" title="Push solution template to GitHub">Commit ↗</button>
                  </div>
                  {% else %}
                  <span class="badge-gh-none">-</span>
                  {% endif %}
                </td>
                <td>
                  <div style="display: flex; gap: 0.35rem; align-items: center;">
                    <button class="row-btn note-btn {{ 'has-notes' if c.notes else '' }}" onclick="openCwNotesDrawer({{ c.id }}, '{{ c.title|replace(\"'\", \"\\\\'\") }}')" title="Personal Notes">Notes</button>
                    <button class="row-btn delete-btn" onclick="deleteClassworkProblem({{ c.id }}, '{{ c.title|replace(\"'\", \"\\\\'\") }}')" title="Remove">Remove</button>
                  </div>
                </td>
              </tr>
              {% endfor %}
            </tbody>
          </table>
          <div id="cwNoResults" class="empty-state" style="{{ 'display: none;' if classwork_problems else 'display: block;' }}">
            <h4>No classwork problems found</h4>
            <p>Enter any problem number above (e.g. <code>15</code>, <code>206</code>) to automatically add it to your classwork list.</p>
          </div>
        </div>
      </div>
    </main>

    <!-- ================= VIEW 3: ALL SOLVED ON LEETCODE ================= -->
    <main id="sectionAllSolved" style="display: none;">
      <div class="stats-grid">
        <div class="stat-card blue">
          <div class="label">Total Solved</div>
          <div class="val">{{ all_solved|length }}</div>
          <div class="sub">Unique problems solved on LeetCode</div>
        </div>
        <div class="stat-card green">
          <div class="label">Synced to GitHub</div>
          <div class="val">{{ all_solved_gh_synced }}</div>
          <div class="sub">In Programming-Abstractions</div>
        </div>
        <div class="stat-card orange">
          <div class="label">Missing in GitHub</div>
          <div class="val">{{ all_solved_gh_missing }}</div>
          <div class="sub">Solved on LeetCode, upload pending</div>
        </div>
        <div class="stat-card purple">
          <div class="label">In Practice Sheet</div>
          <div class="val">{{ all_in_sheet_count }}</div>
          <div class="sub">Covered in current practice sheet</div>
        </div>
        <div class="stat-card gold">
          <div class="label">Extra Solved</div>
          <div class="val">{{ all_extra_count }}</div>
          <div class="sub">Solved outside practice sheet</div>
        </div>
      </div>

      <!-- Multi-Dimensional Filter Panel for ALL SOLVED View -->
      <div class="filter-panel">
        <!-- Row 1: Level & Sheet Origin -->
        <div class="filter-row">
          <div class="filter-group">
            <span class="filter-label">Difficulty:</span>
            <button class="filter-tab active" data-all-filter="diff" data-value="all" onclick="setAllDiffFilter('all', this)">All ({{ all_solved|length }})</button>
            <button class="filter-tab diff-easy" data-all-filter="diff" data-value="easy" onclick="setAllDiffFilter('easy', this)">Easy ({{ all_diff_counts.Easy }})</button>
            <button class="filter-tab diff-medium" data-all-filter="diff" data-value="medium" onclick="setAllDiffFilter('medium', this)">Medium ({{ all_diff_counts.Medium }})</button>
            <button class="filter-tab diff-hard" data-all-filter="diff" data-value="hard" onclick="setAllDiffFilter('hard', this)">Hard ({{ all_diff_counts.Hard }})</button>
          </div>

          <div class="filter-group">
            <span class="filter-label">Sheet Status:</span>
            <button class="filter-tab active" data-all-filter="origin" data-value="all" onclick="setAllOriginFilter('all', this)">All ({{ all_solved|length }})</button>
            <button class="filter-tab" data-all-filter="origin" data-value="in_sheet" onclick="setAllOriginFilter('in_sheet', this)">In Sheet ({{ all_in_sheet_count }})</button>
            <button class="filter-tab" data-all-filter="origin" data-value="extra" onclick="setAllOriginFilter('extra', this)">Extra Solved ({{ all_extra_count }})</button>
          </div>
        </div>

        <div class="filter-section-divider"></div>

        <!-- Row 2: GitHub Backup & Language -->
        <div class="filter-row">
          <div class="filter-group">
            <span class="filter-label">GitHub:</span>
            <button class="filter-tab active" data-all-filter="gh" data-value="all" onclick="setAllGhFilter('all', this)">All ({{ all_solved|length }})</button>
            <button class="filter-tab gh-missing" data-all-filter="gh" data-value="missing" onclick="setAllGhFilter('missing', this)">Missing ({{ all_solved_gh_missing }})</button>
            <button class="filter-tab gh-inrepo" data-all-filter="gh" data-value="in_repo" onclick="setAllGhFilter('in_repo', this)">In Repo ({{ all_solved_gh_synced }})</button>
          </div>

          <div class="filter-group">
            <span class="filter-label">Language:</span>
            <button class="filter-tab active" data-all-filter="lang" data-value="all" onclick="setAllLangFilter('all', this)">All</button>
            {% for lang_name, lcount in all_lang_counts.items() %}
            <button class="filter-tab" data-all-filter="lang" data-value="{{ lang_name.lower() }}" onclick="setAllLangFilter('{{ lang_name.lower() }}', this)">
              {{ lang_name }} ({{ lcount }})
            </button>
            {% endfor %}
          </div>
        </div>

        <div class="filter-section-divider"></div>

        <!-- Row 3: Question Topic Pills + Full Dropdown -->
        <div class="filter-row" style="align-items: flex-start;">
          <div style="flex: 1; display: flex; flex-direction: column; gap: 0.45rem;">
            <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 0.5rem;">
              <span class="filter-label">Category:</span>
              <div style="display: flex; align-items: center; gap: 0.4rem;">
                <span style="font-size: 0.76rem; color: var(--text-dim);">More categories:</span>
                <select id="allTopicSelect" class="select-dropdown" onchange="setAllTopicFromSelect(this.value)">
                  <option value="all">All Topics ({{ all_topics|length }})</option>
                  {% for t in all_topics %}
                  <option value="{{ t.lower() }}">{{ t }} ({{ all_topic_counts[t] }})</option>
                  {% endfor %}
                </select>
              </div>
            </div>
            
            <!-- Quick Topic Pills -->
            <div class="topic-pills-wrap">
              <button class="topic-pill active" data-all-topic="all" onclick="setAllTopicPill('all', this)">
                All Topics <span class="topic-count">{{ all_solved|length }}</span>
              </button>
              {% for top_t, t_count in all_top_topics %}
              <button class="topic-pill" data-all-topic="{{ top_t.lower() }}" onclick="setAllTopicPill('{{ top_t.lower() }}', this)">
                {{ top_t }} <span class="topic-count">{{ t_count }}</span>
              </button>
              {% endfor %}
            </div>
          </div>
        </div>

        <div class="filter-section-divider"></div>

        <!-- Row 4: Search & Sorting -->
        <div class="filter-row">
          <div class="search-box-wrapper" style="flex: 1; max-width: 480px;">
            <input type="text" class="search-box" id="allSearch" style="width: 100%;" placeholder="Search title, category, language, level..." onkeyup="filterAllTable()">
            <span class="search-kbd">/</span>
          </div>

          <div class="filter-group">
            <span class="filter-label">Sort:</span>
            <select id="allSortSelect" class="select-dropdown" onchange="handleAllSort(this.value)">
              <option value="default">Default Order</option>
              <option value="name_asc">Title (A → Z)</option>
              <option value="name_desc">Title (Z → A)</option>
              <option value="diff_easy">Difficulty (Easy → Hard)</option>
              <option value="diff_hard">Difficulty (Hard → Easy)</option>
              <option value="gh_missing">GitHub (Missing First)</option>
              <option value="gh_synced">GitHub (In Repo First)</option>
              <option value="time_newest">Solved Time (Newest First)</option>
            </select>
          </div>
        </div>

        <!-- Summary & Reset -->
        <div class="filter-summary">
          <div style="display: flex; align-items: center; gap: 0.5rem; flex-wrap: wrap;">
            <span>Showing <strong id="allVisibleCount" style="color: var(--text);">{{ all_solved|length }}</strong> of {{ all_solved|length }} solved problems</span>
            <div id="allActiveChips" class="active-chips"></div>
          </div>
          <button class="reset-btn" onclick="resetAllSolvedFilters()">Reset Filters</button>
        </div>
      </div>

      <!-- All Solved Table -->
      <div class="table-card">
        <div class="table-wrapper">
          <table id="allTable">
            <thead>
              <tr>
                <th onclick="sortTable('allTable', 0, 'int')" style="width: 48px;"># <span class="sort-indicator">↕</span></th>
                <th onclick="sortTable('allTable', 1, 'str')">Problem Name <span class="sort-indicator">↕</span></th>
                <th onclick="sortTable('allTable', 2, 'str')">Topic <span class="sort-indicator">↕</span></th>
                <th onclick="sortTable('allTable', 3, 'str')">Difficulty <span class="sort-indicator">↕</span></th>
                <th onclick="sortTable('allTable', 4, 'str')">Language <span class="sort-indicator">↕</span></th>
                <th onclick="sortTable('allTable', 5, 'str')">Sheet Membership <span class="sort-indicator">↕</span></th>
                <th onclick="sortTable('allTable', 6, 'str')">Solved Time <span class="sort-indicator">↕</span></th>
                <th onclick="sortTable('allTable', 7, 'str')">GitHub Repository <span class="sort-indicator">↕</span></th>
              </tr>
            </thead>
            <tbody id="allTableBody">
              {% for s in all_solved %}
              <tr id="all-row-{{ loop.index }}"
                  data-gh="{{ 'in_repo' if s.gh_info else 'missing' }}" 
                  data-difficulty="{{ s.difficulty.lower() }}"
                  data-topic="{{ s.topic.lower() }}"
                  data-lang="{{ s.lang_clean.lower() }}"
                  data-origin="{{ 'in_sheet' if s.in_sheet else 'extra' }}"
                  data-name="{{ s.title.lower() }}"
                  data-time="{{ s.time or '' }}">
                <td style="color: var(--text-dim); font-weight: 500;">{{ loop.index }}</td>
                <td>
                  <div class="problem-col">
                    <a href="{{ s.link }}" target="_blank" class="prob-link" title="Open problem on LeetCode">{{ s.title }} ↗</a>
                    <button class="copy-btn row-btn" onclick="copyText('{{ s.title|replace(\"'\", \"\\\\'\") }}', this)" title="Copy title">Copy</button>
                  </div>
                </td>
                <td>
                  <span class="topic-tag" onclick="quickFilterAllTopic('{{ s.topic.lower() }}')" title="Filter by {{ s.topic }}">{{ s.topic }}</span>
                </td>
                <td>
                  <span class="badge badge-{{ s.difficulty.lower() }}">{{ s.difficulty }}</span>
                </td>
                <td><span class="topic-tag">{{ s.lang_clean }}</span></td>
                <td>
                  {% if s.in_sheet %}
                  <span class="badge-insheet" title="This problem is in your practice curriculum">In Sheet</span>
                  {% else %}
                  <button class="btn-add-sheet" onclick="addProblemToSheet('{{ s.title|replace(\"'\", \"\\\\'\") }}', '{{ s.link }}', '{{ s.topic }}', '{{ s.difficulty }}', this)" title="Add this solved question to Practice Sheet">
                    Add to Sheet
                  </button>
                  {% endif %}
                </td>
                <td style="color: var(--text-dim); font-size: 0.82rem;">{{ s.time or '-' }}</td>
                <td>
                  {% if s.gh_info %}
                  <a href="{{ s.gh_info.url }}" target="_blank" class="badge badge-gh-inrepo" title="View code folder in GitHub">
                    {{ s.gh_info.folder }} ↗
                  </a>
                  {% else %}
                  <div style="display: inline-flex; align-items: center; gap: 0.35rem;">
                    <span class="badge badge-gh-missing">Missing in GitHub</span>
                    <button class="btn-commit-icon" onclick="commitProblemToGithub('{{ s.link }}', '{{ s.title|replace("'", "\\'") }}', '{{ s.tags|join(", ") if s.tags else "DSA" }}', '{{ s.difficulty }}')" title="Push solution template to GitHub">Commit ↗</button>
                  </div>
                  {% endif %}
                </td>
              </tr>
              {% endfor %}
            </tbody>
          </table>
          <div id="allNoResults" class="empty-state" style="display: none;">
            <h4>No solved problems match the filters</h4>
            <p>Try clearing your search query or clicking Reset Filters.</p>
            <button class="btn btn-secondary" onclick="resetAllSolvedFilters()">Clear Filters</button>
          </div>
        </div>
      </div>
    </main>
    </section> <!-- End platformLeetCode -->

    <!-- ================= PLATFORM 2: CODEFORCES WORKSPACE ================= -->
    <section id="platformCodeforces" style="display: none;">
      <div class="sub-view-bar">
        <div class="sub-tabs">
          <button class="sub-tab-btn active" id="cfSubQueueBtn" onclick="switchCfSubView('queue')">
            Practice Queue <span class="pill-count" id="cfQueueCountBadge">{{ cf_queue|length }}</span>
          </button>
          <button class="sub-tab-btn" id="cfSubSolvedBtn" onclick="switchCfSubView('solved')">
            All Solved on Codeforces <span class="pill-count">{{ cf_solved|length }}</span>
          </button>
        </div>
        <div style="display: flex; gap: 0.45rem; flex-wrap: wrap; align-items: center;">
          <span class="badge-account">Handle: <strong>{{ cf_handle or 'Not Set' }}</strong></span>
          <span class="badge-account">Repo: {% if cf_github_repo %}<a href="https://github.com/{{ cf_github_repo }}" target="_blank">{{ cf_github_repo }} ↗</a>{% else %}<a href="javascript:void(0)" onclick="openProfileSettingsModal()">Set Repo</a>{% endif %}</span>
          <button class="btn btn-secondary" style="padding: 0.35rem 0.7rem; font-size: 0.78rem;" onclick="syncPlatformGithub('cf', this)">Sync CF Repo</button>
          <button id="cfSyncBtn" class="btn btn-primary" style="padding: 0.35rem 0.75rem; font-size: 0.78rem;" onclick="syncCodeforces()">Sync Codeforces</button>
        </div>
      </div>

      <!-- CF KPI Cards -->
      <div class="stats-grid">
        <div class="stat-card blue">
          <div class="label">Current Rating</div>
          <div class="val">{{ cf_info.rating or 'Unrated' }}</div>
          <div class="sub">{{ cf_info.rank or ('Set handle in Profile Settings' if not cf_handle else 'Unrated') }}</div>
        </div>
        <div class="stat-card purple">
          <div class="label">Max Rating</div>
          <div class="val">{{ cf_info.max_rating or '-' }}</div>
          <div class="sub">{{ cf_info.max_rank or 'Peak rank' }}</div>
        </div>
        <div class="stat-card green">
          <div class="label">Total CF Solved</div>
          <div class="val">{{ cf_solved|length }}</div>
          <div class="sub">Unique accepted problems</div>
        </div>
        <div class="stat-card gold">
          <div class="label">Practice Queue</div>
          <div class="val" id="cfQueueSolvedVal">{{ cf_queue_solved }} / {{ cf_queue|length }}</div>
          <div class="sub">Self-curated &amp; ladder problems</div>
        </div>
        <div class="stat-card orange">
          <div class="label">In CF GitHub Repo</div>
          <div class="val">{{ cf_solved_gh_synced }}</div>
          <div class="sub">{{ cf_solved_gh_missing }} missing in repo</div>
        </div>
      </div>

      <!-- CF Subview 1: Practice Queue + Rating Ladder Generator -->
      <div id="cfQueueSection">
        <div class="classwork-input-card">
          <div class="cw-header">
            <h2>Codeforces Practice Queue &amp; Rating Ladder</h2>
            <p>Add any problem by ID (e.g. <strong>1950A</strong>) or URL, or generate an unsolved practice set by rating &amp; tag.</p>
          </div>
          <div class="cw-input-row">
            <div class="cw-input-group">
              <span class="cw-input-icon">CF</span>
              <input type="text" id="cfProblemInput" class="cw-input" placeholder="e.g. 1950A or https://codeforces.com/problemset/problem/1950/A" onkeydown="if(event.key==='Enter') addCfProblem()">
            </div>
            <button id="cfAddBtn" class="btn btn-primary" onclick="addCfProblem()">+ Add to Queue</button>
          </div>

          <div class="ladder-builder-row">
            <span class="filter-label">Auto-Generate Ladder:</span>
            <select id="cfLadderMin" class="select-dropdown">
              <option value="800" selected>Min: 800</option>
              <option value="900">Min: 900</option>
              <option value="1000">Min: 1000</option>
              <option value="1100">Min: 1100</option>
              <option value="1200">Min: 1200</option>
              <option value="1400">Min: 1400</option>
              <option value="1600">Min: 1600</option>
              <option value="1800">Min: 1800</option>
            </select>
            <select id="cfLadderMax" class="select-dropdown">
              <option value="1000">Max: 1000</option>
              <option value="1200" selected>Max: 1200</option>
              <option value="1400">Max: 1400</option>
              <option value="1600">Max: 1600</option>
              <option value="1900">Max: 1900</option>
              <option value="2200">Max: 2200</option>
              <option value="2600">Max: 2600</option>
            </select>
            <select id="cfLadderTag" class="select-dropdown">
              <option value="all">All Tags</option>
              <option value="implementation">Implementation</option>
              <option value="greedy">Greedy</option>
              <option value="math">Math</option>
              <option value="dp">Dynamic Programming</option>
              <option value="binary search">Binary Search</option>
              <option value="graphs">Graphs</option>
              <option value="trees">Trees</option>
              <option value="data structures">Data Structures</option>
              <option value="two pointers">Two Pointers</option>
              <option value="strings">Strings</option>
            </select>
            <select id="cfLadderCount" class="select-dropdown">
              <option value="10">10 Problems</option>
              <option value="15" selected>15 Problems</option>
              <option value="25">25 Problems</option>
            </select>
            <button id="cfGenBtn" class="btn btn-secondary" onclick="generateCfLadder()">Generate Ladder</button>
          </div>
          <div id="cfStatusMsg" style="margin-top: 0.65rem; font-size: 0.8rem; display: none;"></div>
        </div>

        <div class="filter-panel">
          <div class="filter-row">
            <div class="filter-group">
              <span class="filter-label">Status:</span>
              <button class="filter-tab active" data-cfq-filter="status" data-value="all" onclick="setCfQueueStatus('all', this)">All ({{ cf_queue|length }})</button>
              <button class="filter-tab status-solved" data-cfq-filter="status" data-value="solved" onclick="setCfQueueStatus('solved', this)">Solved ({{ cf_queue_solved }})</button>
              <button class="filter-tab" data-cfq-filter="status" data-value="remaining" onclick="setCfQueueStatus('remaining', this)">Remaining ({{ cf_queue|length - cf_queue_solved - cf_queue_not_able }})</button>
              <button class="filter-tab status-notable" data-cfq-filter="status" data-value="not_able" onclick="setCfQueueStatus('not_able', this)">Not Able ({{ cf_queue_not_able }})</button>
              <button class="filter-tab starred-tab" data-cfq-filter="status" data-value="starred" onclick="setCfQueueStatus('starred', this)">Starred</button>
            </div>
            <div class="search-box-wrapper">
              <input type="text" class="search-box" id="cfQueueSearch" placeholder="Search ID, title, tag..." onkeyup="filterCfQueueTable()">
              <span class="search-kbd">/</span>
            </div>
          </div>
        </div>

        <div class="table-card">
          <div class="table-wrapper">
            <table id="cfQueueTable">
              <thead>
                <tr>
                  <th style="width: 72px;">ID</th>
                  <th style="width: 40px;">★</th>
                  <th>Problem Name</th>
                  <th>Rating</th>
                  <th>Tags</th>
                  <th>Status</th>
                  <th>GitHub Repository</th>
                  <th style="width: 120px;">Actions</th>
                </tr>
              </thead>
              <tbody id="cfQueueTableBody">
                {% for q in cf_queue %}
                {% set r = q.rating or 0 %}
                {% set rcls = 'cf-r-gray' if r < 1200 else ('cf-r-green' if r < 1400 else ('cf-r-cyan' if r < 1600 else ('cf-r-blue' if r < 1900 else ('cf-r-violet' if r < 2100 else 'cf-r-orange')))) %}
                <tr id="cfq-row-{{ q.id }}"
                    data-status="{{ 'solved' if q.account_status == 'Already solved' else ('not_able' if q.account_status == 'Not able to solve' else 'remaining') }}"
                    data-starred="{{ 'true' if q.starred else 'false' }}"
                    data-notes="{{ q.notes or '' }}"
                    data-name="{{ q.title.lower() }} {{ q.id.lower() }}"
                    data-tags="{{ (q.tags|join(', ')).lower() }}">
                  <td style="font-family: var(--font-mono); font-weight: 700; color: var(--primary);">{{ q.id }}</td>
                  <td>
                    <button class="row-btn star-btn {{ 'active' if q.starred else '' }}" onclick="toggleCfStar('{{ q.id }}', this)" title="Bookmark">★</button>
                  </td>
                  <td>
                    <div class="problem-col">
                      <a href="{{ q.link }}" target="_blank" class="prob-link" title="Open on Codeforces">{{ q.title }} ↗</a>
                      <button class="copy-btn row-btn" onclick="copyText('{{ q.id }} - {{ q.title|replace(\"'\", \"\\\\'\") }}', this)">Copy</button>
                    </div>
                  </td>
                  <td>
                    <span class="cf-rating-pill {{ rcls }}">{{ q.rating or 'Unrated' }}</span>
                  </td>
                  <td>
                    <span class="topic-tag">{{ (q.tags[:2]|join(', '))|title if q.tags else q.topic }}</span>
                  </td>
                  <td>
                    <div class="status-cluster">
                      <button class="status-toggle-btn {{ 'badge-solved' if q.account_status == 'Already solved' else ('badge-notable' if q.account_status == 'Not able to solve' else 'badge-remaining') }}"
                              onclick="toggleCfStatus('{{ q.id }}', this)">
                        <span class="status-text">{{ q.account_status }}</span>
                        <span class="toggle-icon">⇄</span>
                      </button>
                      <button class="btn-stuck {{ 'active' if q.account_status == 'Not able to solve' else '' }}"
                              onclick="openStuckModal('{{ q.id }}', '{{ q.id }} - {{ q.title|replace(\"'\", \"\\\\'\") }}', '{{ (q.stuck_reason or '')|replace(\"'\", \"\\\\'\") }}', 'cf')">
                        {{ 'Stuck Reason' if q.account_status == 'Not able to solve' else 'Not Able' }}
                      </button>
                    </div>
                    {% if q.account_status == 'Not able to solve' and q.stuck_reason %}
                    <span class="stuck-reason-chip" onclick="openStuckModal('{{ q.id }}', '{{ q.id }} - {{ q.title|replace(\"'\", \"\\\\'\") }}', '{{ (q.stuck_reason or '')|replace(\"'\", \"\\\\'\") }}', 'cf')">
                      Stuck: {{ q.stuck_reason }}
                    </span>
                    {% endif %}
                  </td>
                  <td class="gh-cell">
                    {% if q.gh_status == 'in_repo' %}
                    <a href="{{ q.gh_url }}" target="_blank" class="badge badge-gh-inrepo">{{ q.gh_folder }} ↗</a>
                    {% elif q.account_status == 'Already solved' %}
                    <div style="display: inline-flex; align-items: center; gap: 0.35rem;">
                      <span class="badge badge-gh-missing">Missing</span>
                      <button class="btn-commit-icon" onclick="commitPlatformProblem('cf', '{{ q.id }}', '{{ q.slug }}', '{{ q.link }}', '{{ q.title|replace(\"'\", \"\\\\'\") }}', '{{ (q.tags|join(\", \")) if q.tags else q.topic }}', '{{ q.rating or \"Rated\" }}')">Commit ↗</button>
                    </div>
                    {% else %}
                    <span class="badge-gh-none">-</span>
                    {% endif %}
                  </td>
                  <td>
                    <div style="display: flex; gap: 0.35rem; align-items: center;">
                      <button class="row-btn note-btn {{ 'has-notes' if q.notes else '' }}" onclick="openPlatformNotesDrawer('cf', '{{ q.id }}', '{{ q.id }} - {{ q.title|replace(\"'\", \"\\\\'\") }}')">Notes</button>
                      <button class="row-btn delete-btn" onclick="deleteCfProblem('{{ q.id }}', '{{ q.title|replace(\"'\", \"\\\\'\") }}')">Remove</button>
                    </div>
                  </td>
                </tr>
                {% endfor %}
              </tbody>
            </table>
            {% if not cf_queue %}
            <div class="empty-state">
              <h4>Your Codeforces Practice Queue is empty</h4>
              <p>Paste any problem ID like <strong>1950A</strong> above, or click <strong>Generate Ladder</strong> to build a custom rating set.</p>
            </div>
            {% endif %}
            <div id="cfQueueNoResults" class="empty-state" style="display: none;">
              <h4>No matching Codeforces queue items</h4>
              <p>Try clearing your filter or search query.</p>
            </div>
          </div>
        </div>
      </div>

      <!-- CF Subview 2: All Solved on Codeforces -->
      <div id="cfSolvedSection" style="display: none;">
        <div class="filter-panel">
          <div class="filter-row">
            <div class="filter-group">
              <span class="filter-label">Rating:</span>
              <button class="filter-tab active" data-cfs-filter="band" data-value="all" onclick="setCfSolvedBand('all', this)">All ({{ cf_solved|length }})</button>
              <button class="filter-tab" data-cfs-filter="band" data-value="800-1199" onclick="setCfSolvedBand('800-1199', this)">800–1199</button>
              <button class="filter-tab" data-cfs-filter="band" data-value="1200-1599" onclick="setCfSolvedBand('1200-1599', this)">1200–1599</button>
              <button class="filter-tab" data-cfs-filter="band" data-value="1600-1999" onclick="setCfSolvedBand('1600-1999', this)">1600–1999</button>
              <button class="filter-tab" data-cfs-filter="band" data-value="2000+" onclick="setCfSolvedBand('2000+', this)">2000+</button>
            </div>
            <div class="filter-group">
              <span class="filter-label">GitHub:</span>
              <button class="filter-tab active" data-cfs-filter="gh" data-value="all" onclick="setCfSolvedGh('all', this)">All</button>
              <button class="filter-tab gh-inrepo" data-cfs-filter="gh" data-value="in_repo" onclick="setCfSolvedGh('in_repo', this)">In Repo ({{ cf_solved_gh_synced }})</button>
              <button class="filter-tab gh-missing" data-cfs-filter="gh" data-value="missing" onclick="setCfSolvedGh('missing', this)">Missing ({{ cf_solved_gh_missing }})</button>
            </div>
          </div>
          <div class="filter-row">
            <div class="filter-group">
              <span class="filter-label">Tag:</span>
              <select id="cfSolvedTagSelect" class="select-dropdown" onchange="filterCfSolvedTable()">
                <option value="all">All Tags ({{ cf_all_tags|length }})</option>
                {% for t in cf_all_tags %}
                <option value="{{ t.lower() }}">{{ t }}</option>
                {% endfor %}
              </select>
            </div>
            <div class="search-box-wrapper">
              <input type="text" class="search-box" id="cfSolvedSearch" placeholder="Search CF solved problem or ID..." onkeyup="filterCfSolvedTable()">
              <span class="search-kbd">/</span>
            </div>
          </div>
        </div>

        <div class="table-card">
          <div class="table-wrapper">
            <table id="cfSolvedTable">
              <thead>
                <tr>
                  <th style="width: 72px;">ID</th>
                  <th>Problem Name</th>
                  <th>Rating</th>
                  <th>Tags</th>
                  <th>Language</th>
                  <th>Solved Date</th>
                  <th>GitHub Repository</th>
                </tr>
              </thead>
              <tbody id="cfSolvedTableBody">
                {% for s in cf_solved %}
                {% set r = s.rating or 0 %}
                {% set rcls = 'cf-r-gray' if r < 1200 else ('cf-r-green' if r < 1400 else ('cf-r-cyan' if r < 1600 else ('cf-r-blue' if r < 1900 else ('cf-r-violet' if r < 2100 else 'cf-r-orange')))) %}
                <tr data-band="{{ s.rating_band }}"
                    data-gh="{{ 'in_repo' if s.gh_info else 'missing' }}"
                    data-tags="{{ (s.tags|join(', ')).lower() }}"
                    data-name="{{ s.title.lower() }} {{ s.id.lower() }}">
                  <td style="font-family: var(--font-mono); font-weight: 700; color: var(--primary);">{{ s.id }}</td>
                  <td>
                    <div class="problem-col">
                      <a href="{{ s.link }}" target="_blank" class="prob-link">{{ s.title }} ↗</a>
                      <button class="copy-btn row-btn" onclick="copyText('{{ s.id }} - {{ s.title|replace(\"'\", \"\\\\'\") }}', this)">Copy</button>
                    </div>
                  </td>
                  <td><span class="cf-rating-pill {{ rcls }}">{{ s.rating or 'Unrated' }}</span></td>
                  <td><span class="topic-tag">{{ (s.tags[:2]|join(', '))|title if s.tags else s.topic }}</span></td>
                  <td><span class="topic-tag">{{ s.lang_clean }}</span></td>
                  <td style="color: var(--text-dim); font-size: 0.82rem;">{{ s.time or '-' }}</td>
                  <td class="gh-cell">
                    {% if s.gh_info %}
                    <a href="{{ s.gh_info.url }}" target="_blank" class="badge badge-gh-inrepo">{{ s.gh_info.folder }} ↗</a>
                    {% else %}
                    <div style="display: inline-flex; align-items: center; gap: 0.35rem;">
                      <span class="badge badge-gh-missing">Missing</span>
                      <button class="btn-commit-icon" onclick="commitPlatformProblem('cf', '{{ s.id }}', '{{ s.slug }}', '{{ s.link }}', '{{ s.title|replace(\"'\", \"\\\\'\") }}', '{{ (s.tags|join(\", \")) if s.tags else s.topic }}', '{{ s.rating or \"Rated\" }}', '{{ s.lang_clean }}')">Commit ↗</button>
                    </div>
                    {% endif %}
                  </td>
                </tr>
                {% endfor %}
              </tbody>
            </table>
            {% if not cf_solved %}
            <div class="empty-state">
              <h4>No Codeforces solved history synced yet</h4>
              <p>Add your Codeforces handle in Profile Settings and click <strong>Sync Codeforces</strong> — no cookies required!</p>
              <button class="btn btn-primary" onclick="openProfileSettingsModal()">Configure Codeforces Handle</button>
            </div>
            {% endif %}
            <div id="cfSolvedNoResults" class="empty-state" style="display: none;">
              <h4>No solved Codeforces problems match filters</h4>
            </div>
          </div>
        </div>
      </div>
    </section> <!-- End platformCodeforces -->

    <!-- ================= PLATFORM 3: GEEKSFORGEEKS WORKSPACE ================= -->
    <section id="platformGfg" style="display: none;">
      <div class="sub-view-bar">
        <div class="sub-tabs">
          <button class="sub-tab-btn active" id="gfgSubQueueBtn" onclick="switchGfgSubView('queue')">
            Practice Queue <span class="pill-count" id="gfgQueueCountBadge">{{ gfg_queue|length }}</span>
          </button>
          <button class="sub-tab-btn" id="gfgSubSolvedBtn" onclick="switchGfgSubView('solved')">
            All Solved on GFG <span class="pill-count">{{ gfg_solved|length }}</span>
          </button>
        </div>
        <div style="display: flex; gap: 0.45rem; flex-wrap: wrap; align-items: center;">
          <span class="badge-account">Handle: <strong>{{ gfg_handle or 'Not Set' }}</strong></span>
          <span class="badge-account">Repo: {% if gfg_github_repo %}<a href="https://github.com/{{ gfg_github_repo }}" target="_blank">{{ gfg_github_repo }} ↗</a>{% else %}<a href="javascript:void(0)" onclick="openProfileSettingsModal()">Set Repo</a>{% endif %}</span>
          <button class="btn btn-secondary" style="padding: 0.35rem 0.7rem; font-size: 0.78rem;" onclick="syncPlatformGithub('gfg', this)">Sync GFG Repo</button>
          <button id="gfgSyncBtn" class="btn btn-primary" style="padding: 0.35rem 0.75rem; font-size: 0.78rem;" onclick="syncGfg()">Sync GFG</button>
        </div>
      </div>

      <!-- GFG KPI Cards -->
      <div class="stats-grid">
        <div class="stat-card green">
          <div class="label">Coding Score</div>
          <div class="val">{{ gfg_info.coding_score or 0 }}</div>
          <div class="sub">{{ 'Synced from public profile' if gfg_handle else 'Set GFG handle in Profile Settings' }}</div>
        </div>
        <div class="stat-card blue">
          <div class="label">GFG Streak</div>
          <div class="val">{{ gfg_info.streak or 0 }} Days</div>
          <div class="sub">Longest POTD streak</div>
        </div>
        <div class="stat-card purple">
          <div class="label">Total GFG Solved</div>
          <div class="val">{{ gfg_solved|length }}</div>
          <div class="sub">E:{{ gfg_diff_counts.Easy }} M:{{ gfg_diff_counts.Medium }} H:{{ gfg_diff_counts.Hard }}</div>
        </div>
        <div class="stat-card gold">
          <div class="label">GFG Practice Queue</div>
          <div class="val" id="gfgQueueSolvedVal">{{ gfg_queue_solved }} / {{ gfg_queue|length }}</div>
          <div class="sub">Manual &amp; URL tracked problems</div>
        </div>
        <div class="stat-card orange">
          <div class="label">In GFG GitHub Repo</div>
          <div class="val">{{ gfg_solved_gh_synced }}</div>
          <div class="sub">{{ gfg_solved_gh_missing }} missing in repo</div>
        </div>
      </div>

      <!-- GFG Subview 1: Practice Queue -->
      <div id="gfgQueueSection">
        <div class="classwork-input-card">
          <div class="cw-header">
            <h2>GeeksforGeeks Practice Queue</h2>
            <p>Paste any GeeksforGeeks problem URL or title. If GFG rate-limits auto-sync, you can always track and commit problems manually here.</p>
          </div>
          <div class="cw-input-row">
            <div class="cw-input-group">
              <span class="cw-input-icon">GFG</span>
              <input type="text" id="gfgProblemInput" class="cw-input" placeholder="e.g. https://www.geeksforgeeks.org/problems/kadanes-algorithm-1587115620/1 or Kadane's Algorithm" onkeydown="if(event.key==='Enter') addGfgProblem()">
            </div>
            <select id="gfgAddDiffSelect" class="select-dropdown">
              <option value="">Auto Difficulty</option>
              <option value="School">School</option>
              <option value="Basic">Basic</option>
              <option value="Easy">Easy</option>
              <option value="Medium">Medium</option>
              <option value="Hard">Hard</option>
            </select>
            <button id="gfgAddBtn" class="btn btn-primary" onclick="addGfgProblem()">+ Add GFG Problem</button>
          </div>
          <div id="gfgStatusMsg" style="margin-top: 0.65rem; font-size: 0.8rem; display: none;"></div>
        </div>

        <div class="filter-panel">
          <div class="filter-row">
            <div class="filter-group">
              <span class="filter-label">Status:</span>
              <button class="filter-tab active" data-gfgq-filter="status" data-value="all" onclick="setGfgQueueStatus('all', this)">All ({{ gfg_queue|length }})</button>
              <button class="filter-tab status-solved" data-gfgq-filter="status" data-value="solved" onclick="setGfgQueueStatus('solved', this)">Solved ({{ gfg_queue_solved }})</button>
              <button class="filter-tab" data-gfgq-filter="status" data-value="remaining" onclick="setGfgQueueStatus('remaining', this)">Remaining ({{ gfg_queue|length - gfg_queue_solved - gfg_queue_not_able }})</button>
              <button class="filter-tab status-notable" data-gfgq-filter="status" data-value="not_able" onclick="setGfgQueueStatus('not_able', this)">Not Able ({{ gfg_queue_not_able }})</button>
              <button class="filter-tab starred-tab" data-gfgq-filter="status" data-value="starred" onclick="setGfgQueueStatus('starred', this)">Starred</button>
            </div>
            <div class="search-box-wrapper">
              <input type="text" class="search-box" id="gfgQueueSearch" placeholder="Search GFG problem..." onkeyup="filterGfgQueueTable()">
              <span class="search-kbd">/</span>
            </div>
          </div>
        </div>

        <div class="table-card">
          <div class="table-wrapper">
            <table id="gfgQueueTable">
              <thead>
                <tr>
                  <th style="width: 48px;">#</th>
                  <th style="width: 40px;">★</th>
                  <th>Problem Name</th>
                  <th>Difficulty</th>
                  <th>Status</th>
                  <th>GitHub Repository</th>
                  <th style="width: 120px;">Actions</th>
                </tr>
              </thead>
              <tbody id="gfgQueueTableBody">
                {% for q in gfg_queue %}
                {% set dlow = q.difficulty.lower() %}
                {% set dcls = 'easy' if dlow in ('school', 'basic', 'easy') else ('hard' if dlow == 'hard' else 'medium') %}
                <tr id="gfgq-row-{{ q.slug }}"
                    data-status="{{ 'solved' if q.account_status == 'Already solved' else ('not_able' if q.account_status == 'Not able to solve' else 'remaining') }}"
                    data-starred="{{ 'true' if q.starred else 'false' }}"
                    data-notes="{{ q.notes or '' }}"
                    data-name="{{ q.title.lower() }}">
                  <td style="color: var(--text-dim);">{{ loop.index }}</td>
                  <td>
                    <button class="row-btn star-btn {{ 'active' if q.starred else '' }}" onclick="toggleGfgStar('{{ q.slug }}', this)">★</button>
                  </td>
                  <td>
                    <div class="problem-col">
                      <a href="{{ q.link }}" target="_blank" class="prob-link">{{ q.title }} ↗</a>
                      <button class="copy-btn row-btn" onclick="copyText('{{ q.title|replace(\"'\", \"\\\\'\") }}', this)">Copy</button>
                    </div>
                  </td>
                  <td><span class="badge badge-{{ dcls }}">{{ q.difficulty }}</span></td>
                  <td>
                    <div class="status-cluster">
                      <button class="status-toggle-btn {{ 'badge-solved' if q.account_status == 'Already solved' else ('badge-notable' if q.account_status == 'Not able to solve' else 'badge-remaining') }}"
                              onclick="toggleGfgStatus('{{ q.slug }}', this)">
                        <span class="status-text">{{ q.account_status }}</span>
                        <span class="toggle-icon">⇄</span>
                      </button>
                      <button class="btn-stuck {{ 'active' if q.account_status == 'Not able to solve' else '' }}"
                              onclick="openStuckModal('{{ q.slug }}', '{{ q.title|replace(\"'\", \"\\\\'\") }}', '{{ (q.stuck_reason or '')|replace(\"'\", \"\\\\'\") }}', 'gfg')">
                        {{ 'Stuck Reason' if q.account_status == 'Not able to solve' else 'Not Able' }}
                      </button>
                    </div>
                    {% if q.account_status == 'Not able to solve' and q.stuck_reason %}
                    <span class="stuck-reason-chip" onclick="openStuckModal('{{ q.slug }}', '{{ q.title|replace(\"'\", \"\\\\'\") }}', '{{ (q.stuck_reason or '')|replace(\"'\", \"\\\\'\") }}', 'gfg')">
                      Stuck: {{ q.stuck_reason }}
                    </span>
                    {% endif %}
                  </td>
                  <td class="gh-cell">
                    {% if q.gh_status == 'in_repo' %}
                    <a href="{{ q.gh_url }}" target="_blank" class="badge badge-gh-inrepo">{{ q.gh_folder }} ↗</a>
                    {% elif q.account_status == 'Already solved' %}
                    <div style="display: inline-flex; align-items: center; gap: 0.35rem;">
                      <span class="badge badge-gh-missing">Missing</span>
                      <button class="btn-commit-icon" onclick="commitPlatformProblem('gfg', '{{ q.slug }}', '{{ q.slug }}', '{{ q.link }}', '{{ q.title|replace(\"'\", \"\\\\'\") }}', '{{ q.topic }}', '{{ q.difficulty }}')">Commit ↗</button>
                    </div>
                    {% else %}
                    <span class="badge-gh-none">-</span>
                    {% endif %}
                  </td>
                  <td>
                    <div style="display: flex; gap: 0.35rem; align-items: center;">
                      <button class="row-btn note-btn {{ 'has-notes' if q.notes else '' }}" onclick="openPlatformNotesDrawer('gfg', '{{ q.slug }}', '{{ q.title|replace(\"'\", \"\\\\'\") }}')">Notes</button>
                      <button class="row-btn delete-btn" onclick="deleteGfgProblem('{{ q.slug }}', '{{ q.title|replace(\"'\", \"\\\\'\") }}')">Remove</button>
                    </div>
                  </td>
                </tr>
                {% endfor %}
              </tbody>
            </table>
            {% if not gfg_queue %}
            <div class="empty-state">
              <h4>Your GeeksforGeeks Practice Queue is empty</h4>
              <p>Paste any GFG problem link or title above to start tracking solutions and pushing commits.</p>
            </div>
            {% endif %}
            <div id="gfgQueueNoResults" class="empty-state" style="display: none;">
              <h4>No matching GFG queue items</h4>
            </div>
          </div>
        </div>
      </div>

      <!-- GFG Subview 2: All Solved on GFG -->
      <div id="gfgSolvedSection" style="display: none;">
        <div class="filter-panel">
          <div class="filter-row">
            <div class="filter-group">
              <span class="filter-label">Difficulty:</span>
              <button class="filter-tab active" data-gfgs-filter="diff" data-value="all" onclick="setGfgSolvedDiff('all', this)">All ({{ gfg_solved|length }})</button>
              <button class="filter-tab" data-gfgs-filter="diff" data-value="school" onclick="setGfgSolvedDiff('school', this)">School ({{ gfg_diff_counts.School }})</button>
              <button class="filter-tab" data-gfgs-filter="diff" data-value="basic" onclick="setGfgSolvedDiff('basic', this)">Basic ({{ gfg_diff_counts.Basic }})</button>
              <button class="filter-tab diff-easy" data-gfgs-filter="diff" data-value="easy" onclick="setGfgSolvedDiff('easy', this)">Easy ({{ gfg_diff_counts.Easy }})</button>
              <button class="filter-tab diff-medium" data-gfgs-filter="diff" data-value="medium" onclick="setGfgSolvedDiff('medium', this)">Medium ({{ gfg_diff_counts.Medium }})</button>
              <button class="filter-tab diff-hard" data-gfgs-filter="diff" data-value="hard" onclick="setGfgSolvedDiff('hard', this)">Hard ({{ gfg_diff_counts.Hard }})</button>
            </div>
            <div class="filter-group">
              <span class="filter-label">GitHub:</span>
              <button class="filter-tab active" data-gfgs-filter="gh" data-value="all" onclick="setGfgSolvedGh('all', this)">All</button>
              <button class="filter-tab gh-inrepo" data-gfgs-filter="gh" data-value="in_repo" onclick="setGfgSolvedGh('in_repo', this)">In Repo ({{ gfg_solved_gh_synced }})</button>
              <button class="filter-tab gh-missing" data-gfgs-filter="gh" data-value="missing" onclick="setGfgSolvedGh('missing', this)">Missing ({{ gfg_solved_gh_missing }})</button>
            </div>
          </div>
          <div class="filter-row">
            <div class="search-box-wrapper" style="width: 100%; max-width: 480px;">
              <input type="text" class="search-box" id="gfgSolvedSearch" style="width: 100%;" placeholder="Search GFG solved title..." onkeyup="filterGfgSolvedTable()">
              <span class="search-kbd">/</span>
            </div>
          </div>
        </div>

        <div class="table-card">
          <div class="table-wrapper">
            <table id="gfgSolvedTable">
              <thead>
                <tr>
                  <th style="width: 48px;">#</th>
                  <th>Problem Name</th>
                  <th>Difficulty</th>
                  <th>Language</th>
                  <th>GitHub Repository</th>
                </tr>
              </thead>
              <tbody id="gfgSolvedTableBody">
                {% for s in gfg_solved %}
                {% set dlow = s.difficulty.lower() %}
                {% set dcls = 'easy' if dlow in ('school', 'basic', 'easy') else ('hard' if dlow == 'hard' else 'medium') %}
                <tr data-diff="{{ dlow }}"
                    data-gh="{{ 'in_repo' if s.gh_info else 'missing' }}"
                    data-name="{{ s.title.lower() }}">
                  <td style="color: var(--text-dim);">{{ loop.index }}</td>
                  <td>
                    <div class="problem-col">
                      <a href="{{ s.link }}" target="_blank" class="prob-link">{{ s.title }} ↗</a>
                      <button class="copy-btn row-btn" onclick="copyText('{{ s.title|replace(\"'\", \"\\\\'\") }}', this)">Copy</button>
                    </div>
                  </td>
                  <td><span class="badge badge-{{ dcls }}">{{ s.difficulty }}</span></td>
                  <td><span class="topic-tag">{{ s.lang or 'Java' }}</span></td>
                  <td class="gh-cell">
                    {% if s.gh_info %}
                    <a href="{{ s.gh_info.url }}" target="_blank" class="badge badge-gh-inrepo">{{ s.gh_info.folder }} ↗</a>
                    {% else %}
                    <div style="display: inline-flex; align-items: center; gap: 0.35rem;">
                      <span class="badge badge-gh-missing">Missing</span>
                      <button class="btn-commit-icon" onclick="commitPlatformProblem('gfg', '{{ s.slug }}', '{{ s.slug }}', '{{ s.link }}', '{{ s.title|replace(\"'\", \"\\\\'\") }}', 'DSA', '{{ s.difficulty }}')">Commit ↗</button>
                    </div>
                    {% endif %}
                  </td>
                </tr>
                {% endfor %}
              </tbody>
            </table>
            {% if not gfg_solved %}
            <div class="empty-state">
              <h4>No GeeksforGeeks solved history synced yet</h4>
              <p>Add your public GFG handle in Profile Settings and click <strong>Sync GFG</strong> (or use the Practice Queue above anytime).</p>
              <button class="btn btn-primary" onclick="openProfileSettingsModal()">Configure GFG Handle</button>
            </div>
            {% endif %}
            <div id="gfgSolvedNoResults" class="empty-state" style="display: none;">
              <h4>No solved GFG problems match filters</h4>
            </div>
          </div>
        </div>
      </div>
    </section> <!-- End platformGfg -->
  </div>


  <!-- Modal: Auto-Sync & Webhook Cron Center -->
  <div id="autoSyncModal" class="modal-overlay" onclick="closeAutoSyncModal(event)">
    <div class="modal-card" style="width: 580px; max-width: 95vw;" onclick="event.stopPropagation()">
      <div class="modal-header">
        <div>
          <h3>Auto-Sync & Scheduled Tasks</h3>
          <p style="color: var(--text-dim); font-size: 0.8rem; margin-top: 0.15rem;">
            Automated midnight polling and two-way GitHub repository synchronization
          </p>
        </div>
        <button class="btn btn-ghost" style="padding: 0.2rem 0.5rem;" onclick="closeAutoSyncModal()">✕</button>
      </div>

      <div class="modal-body" style="display: flex; flex-direction: column; gap: 0.9rem;">
        <!-- Toggle Cards -->
        <div class="sync-card-row">
          <div class="sync-setting-box">
            <div style="display: flex; justify-content: space-between; align-items: center;">
              <div>
                <strong style="font-size: 0.86rem; color: var(--text);">Midnight Auto-Poll (00:00)</strong>
                <p style="font-size: 0.76rem; color: var(--text-dim); margin-top: 0.15rem;">
                  Background daemon polls LeetCode for new submissions every night.
                </p>
              </div>
              <label class="switch-toggle">
                <input type="checkbox" id="autoSyncToggle" {% if sync_settings.auto_sync_enabled %}checked{% endif %} onchange="toggleAutoSyncOption('auto_sync')">
                <span class="slider"></span>
              </label>
            </div>
          </div>

          <div class="sync-setting-box">
            <div style="display: flex; justify-content: space-between; align-items: center;">
              <div>
                <strong style="font-size: 0.86rem; color: var(--text);">Auto-Commit Missing to GitHub</strong>
                <p style="font-size: 0.76rem; color: var(--text-dim); margin-top: 0.15rem;">
                  Creates solution files & README in <code>{{ github_repo }}</code>.
                </p>
              </div>
              <label class="switch-toggle">
                <input type="checkbox" id="autoCommitToggle" {% if sync_settings.auto_commit_enabled %}checked{% endif %} onchange="toggleAutoSyncOption('auto_commit')">
                <span class="slider"></span>
              </label>
            </div>
          </div>
        </div>

        <!-- GitHub Personal Access Token -->
        <div class="sync-setting-box">
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.35rem;">
            <strong style="font-size: 0.84rem; color: var(--text);">GitHub Personal Access Token (PAT)</strong>
            <span id="tokenStatusBadge" class="badge {% if has_github_token %}badge-solved{% else %}badge-remaining{% endif %}">
              {% if has_github_token %}Token Configured{% else %}No Token{% endif %}
            </span>
          </div>
          <p style="font-size: 0.76rem; color: var(--text-dim); margin-bottom: 0.5rem;">
            Required for committing solutions to GitHub. Generate at <a href="https://github.com/settings/tokens" target="_blank" style="color: var(--primary);">github.com/settings/tokens ↗</a> with <code>repo</code> scope.
          </p>
          <div style="display: flex; gap: 0.4rem;">
            <input type="password" id="githubTokenInput" placeholder="ghp_xxxxxxxxxxxxxxxxxxxx" 
                   style="flex: 1; background: var(--input-bg); border: 1px solid var(--border); border-radius: var(--radius-sm); padding: 0.35rem 0.65rem; color: var(--text); font-size: 0.82rem; outline: none;">
            <button class="btn btn-secondary" style="padding: 0.35rem 0.75rem; font-size: 0.8rem;" onclick="saveGithubToken()">Save Token</button>
          </div>
        </div>

        <!-- Webhook Trigger Endpoint & Crontab Setup -->
        <div class="sync-setting-box">
          <strong style="font-size: 0.84rem; color: var(--text); display: block; margin-bottom: 0.25rem;">External Webhook & Cron Trigger</strong>
          <p style="font-size: 0.76rem; color: var(--text-dim); margin-bottom: 0.5rem;">
            Trigger auto-sync anytime from external scripts, GitHub Actions, or local crontab without opening the browser.
          </p>
          <div style="display: flex; gap: 0.4rem; margin-bottom: 0.4rem;">
            <button class="btn btn-secondary" style="flex: 1; font-size: 0.78rem;" onclick="copyWebhookUrl()">Copy Webhook URL</button>
            <button class="btn btn-secondary" style="flex: 1; font-size: 0.78rem;" onclick="copyCrontabCmd()">Copy Midnight Crontab Command</button>
          </div>
        </div>

        <!-- Status & Activity History -->
        <div>
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.4rem;">
            <span style="font-size: 0.8rem; font-weight: 600; color: var(--text);">Recent Sync Runs</span>
            <div style="display: flex; align-items: center; gap: 0.4rem;">
              <span id="lastSyncStatusBadge" class="badge {% if sync_settings.last_sync_status == 'Success' %}badge-solved{% elif sync_settings.last_sync_status == 'Error' %}badge-notable{% else %}badge-remaining{% endif %}">{{ sync_settings.last_sync_status }}</span>
              <span id="lastSyncTimeText" style="font-size: 0.74rem; color: var(--text-dim);">{{ sync_settings.last_sync_time }}</span>
            </div>
          </div>
          <div style="font-size: 0.76rem; color: var(--text-dim); margin-bottom: 0.4rem;" id="lastSyncMessageText">{{ sync_settings.last_sync_message }}</div>
          <div id="syncHistoryList" style="max-height: 140px; overflow-y: auto; background: var(--bg); border: 1px solid var(--border); border-radius: var(--radius-md);">
            {% if sync_settings.history %}
              {% for h in sync_settings.history %}
              <div style="display: flex; justify-content: space-between; align-items: center; padding: 0.45rem 0.6rem; border-bottom: 1px solid var(--border); font-size: 0.78rem;">
                <div>
                  <span style="font-weight: 600; color: var(--text);">{{ h.source }}</span>
                  <span style="color: var(--text-dim); margin-left: 0.4rem;">{{ h.timestamp }}</span>
                  <div style="color: var(--text-muted); font-size: 0.74rem; margin-top: 0.15rem;">{{ h.details }}</div>
                </div>
                <span class="badge {% if h.status == 'Success' %}badge-solved{% else %}badge-notable{% endif %}">{{ h.status }}</span>
              </div>
              {% endfor %}
            {% else %}
              <div style="padding: 0.8rem; text-align: center; color: var(--text-dim); font-size: 0.8rem;">No sync events recorded yet.</div>
            {% endif %}
          </div>
        </div>
      </div>

      <div class="modal-footer" style="display: flex; justify-content: space-between; align-items: center;">
        <span style="font-size: 0.74rem; color: var(--text-dim);">Auto-polls daily at 00:00 local time</span>
        <div style="display: flex; gap: 0.4rem;">
          <button id="btnRunAutoSync" class="btn btn-primary" onclick="runManualAutoSync()">Run Sync Now</button>
          <button class="btn btn-secondary" onclick="closeAutoSyncModal()">Close</button>
        </div>
      </div>
    </div>
  </div>

  <!-- Modal: Connect New User Profile -->
  <div id="newProfileModal" class="modal-overlay" onclick="closeNewProfileModal(event)">
    <div class="modal-card" style="width: 540px; max-width: 95vw;" onclick="event.stopPropagation()">
      <div class="modal-header">
        <div>
          <h3 style="font-size: 1.05rem; font-weight: 700;">Create Multi-Platform Profile</h3>
          <p style="font-size: 0.76rem; color: var(--text-dim); margin-top: 0.2rem;">
            Private workspace isolated to you. Link Gmail optionally to restore your account on any device.
          </p>
        </div>
        <button class="btn btn-ghost" style="padding: 0.2rem 0.5rem;" onclick="closeNewProfileModal()">&times;</button>
      </div>
      <div class="modal-body" style="max-height: 70vh; overflow-y: auto;">
        <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 0.65rem; margin-bottom: 0.75rem;">
          <div>
            <label style="font-size: 0.78rem; font-weight: 600; color: var(--text);">Display Name</label>
            <input type="text" id="newProfName" class="search-input" placeholder="e.g. Alex" style="width: 100%; margin-top: 0.3rem; padding: 0.45rem 0.75rem;">
          </div>
          <div>
            <label style="font-size: 0.78rem; font-weight: 600; color: var(--text);">Default Commit Language</label>
            <select id="newProfLang" class="select-dropdown" style="width: 100%; margin-top: 0.3rem; padding: 0.45rem 0.65rem;">
              <option value="java" selected>Java (Default)</option>
              <option value="cpp">C++ (.cpp)</option>
              <option value="python">Python (.py)</option>
              <option value="javascript">JavaScript (.js)</option>
            </select>
          </div>
        </div>
        <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 0.65rem; margin-bottom: 0.75rem;">
          <div>
            <label style="font-size: 0.78rem; font-weight: 600; color: var(--text);">Link Gmail (optional)</label>
            <input type="email" id="newProfEmail" class="search-input" placeholder="alex@gmail.com" style="width: 100%; margin-top: 0.3rem; padding: 0.45rem 0.75rem;">
          </div>
          <div>
            <label style="font-size: 0.78rem; font-weight: 600; color: var(--text);">Recovery Passcode (optional)</label>
            <input type="password" id="newProfPin" class="search-input" placeholder="Min 4 chars for cross-device login" style="width: 100%; margin-top: 0.3rem; padding: 0.45rem 0.75rem;">
          </div>
        </div>
        <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 0.65rem; margin-bottom: 0.75rem;">
          <div>
            <label style="font-size: 0.78rem; font-weight: 600; color: var(--text);">LeetCode Username</label>
            <input type="text" id="newProfLeetcode" class="search-input" placeholder="e.g. alex_coder" style="width: 100%; margin-top: 0.3rem; padding: 0.45rem 0.75rem;">
          </div>
          <div>
            <label style="font-size: 0.78rem; font-weight: 600; color: var(--text);">LeetCode GitHub Repo (optional)</label>
            <input type="text" id="newProfGithub" class="search-input" placeholder="alex/Programming-Abstractions" style="width: 100%; margin-top: 0.3rem; padding: 0.45rem 0.75rem;">
          </div>
        </div>
        <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 0.65rem; margin-bottom: 0.75rem;">
          <div>
            <label style="font-size: 0.78rem; font-weight: 600; color: var(--text);">Codeforces Handle (optional)</label>
            <input type="text" id="newProfCfHandle" class="search-input" placeholder="e.g. alex_cf" style="width: 100%; margin-top: 0.3rem; padding: 0.45rem 0.75rem;">
          </div>
          <div>
            <label style="font-size: 0.78rem; font-weight: 600; color: var(--text);">Codeforces GitHub Repo (optional)</label>
            <input type="text" id="newProfCfRepo" class="search-input" placeholder="alex/Codeforces-Solutions" style="width: 100%; margin-top: 0.3rem; padding: 0.45rem 0.75rem;">
          </div>
        </div>
        <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 0.65rem; margin-bottom: 0.9rem;">
          <div>
            <label style="font-size: 0.78rem; font-weight: 600; color: var(--text);">GeeksforGeeks Handle (optional)</label>
            <input type="text" id="newProfGfgHandle" class="search-input" placeholder="e.g. alex_gfg" style="width: 100%; margin-top: 0.3rem; padding: 0.45rem 0.75rem;">
          </div>
          <div>
            <label style="font-size: 0.78rem; font-weight: 600; color: var(--text);">GFG GitHub Repo (optional)</label>
            <input type="text" id="newProfGfgRepo" class="search-input" placeholder="alex/GFG-Solutions" style="width: 100%; margin-top: 0.3rem; padding: 0.45rem 0.75rem;">
          </div>
        </div>
        
        <!-- Expandable Advanced Credentials -->
        <div style="margin-bottom: 1rem; border-top: 1px solid var(--border); padding-top: 0.75rem;">
          <button type="button" class="btn btn-ghost" style="padding: 0.2rem 0; font-size: 0.76rem; color: var(--accent);" onclick="toggleNewProfAuth()">
            <span id="newProfAuthToggleText">&#9656; Optional: Add Auto-Sync Credentials Now</span>
          </button>
          <div id="newProfAuthSection" style="display: none; margin-top: 0.65rem; background: var(--bg); border: 1px solid var(--border); border-radius: var(--radius-sm); padding: 0.75rem;">
            <p style="font-size: 0.72rem; color: var(--text-dim); margin-bottom: 0.65rem;">
              You can leave these blank! New users do not need credentials to practice and can mark problems solved with 1 click.
            </p>
            <div style="margin-bottom: 0.5rem;">
              <label style="font-size: 0.72rem; color: var(--text-muted);">LEETCODE_SESSION (optional)</label>
              <input type="password" id="newProfLeetcodeSession" class="search-input" placeholder="For automated LeetCode dump" style="width: 100%; margin-top: 0.2rem; padding: 0.35rem 0.6rem; font-size: 0.76rem;">
            </div>
            <div style="margin-bottom: 0.5rem;">
              <label style="font-size: 0.72rem; color: var(--text-muted);">csrftoken (optional)</label>
              <input type="password" id="newProfLeetcodeCsrf" class="search-input" placeholder="LeetCode csrf token" style="width: 100%; margin-top: 0.2rem; padding: 0.35rem 0.6rem; font-size: 0.76rem;">
            </div>
            <div>
              <label style="font-size: 0.72rem; color: var(--text-muted);">GitHub Personal Access Token (optional)</label>
              <input type="password" id="newProfGithubToken" class="search-input" placeholder="For automated repo commits" style="width: 100%; margin-top: 0.2rem; padding: 0.35rem 0.6rem; font-size: 0.76rem;">
            </div>
          </div>
        </div>

        <div style="background: rgba(56, 189, 248, 0.08); border: 1px solid rgba(56, 189, 248, 0.2); border-radius: var(--radius-sm); padding: 0.65rem 0.8rem; font-size: 0.74rem; color: var(--text-muted); display: flex; justify-content: space-between; align-items: center; gap: 0.5rem; flex-wrap: wrap;">
          <span>Initializes a private copy of {{ total_problems }} DSA problems.</span>
          <a href="javascript:void(0)" onclick="closeNewProfileModal(); openRestoreProfileModal();" style="color: var(--primary); font-weight: 600; text-decoration: none;">Already linked Gmail? Restore &rarr;</a>
        </div>
      </div>
      <div class="modal-footer" style="display: flex; justify-content: flex-end; gap: 0.5rem;">
        <button class="btn btn-secondary" onclick="closeNewProfileModal()">Cancel</button>
        <button class="btn btn-primary" onclick="submitNewProfile()">Create &amp; Switch Profile</button>
      </div>
    </div>
  </div>

  <!-- Modal: Professional Account Management & Settings -->
  <div id="profileSettingsModal" class="modal-overlay" onclick="closeProfileSettingsModal(event)">
    <div class="modal-card" style="width: 600px; max-width: 95vw;" onclick="event.stopPropagation()">
      <div class="modal-header">
        <div style="display: flex; align-items: center; gap: 0.75rem;">
          <div class="profile-avatar-pill" id="profHeaderAvatar" style="width: 38px; height: 38px; font-size: 1rem;">{{ active_profile.name[0] | upper }}</div>
          <div>
            <div style="display: flex; align-items: center; gap: 0.45rem; flex-wrap: wrap;">
              <h3 style="font-size: 1.05rem; font-weight: 700;" id="profHeaderTitle">{{ active_profile.name }}</h3>
              <span id="profRoleBadge" class="badge {% if is_admin %}badge-solved{% else %}badge-remaining{% endif %}" style="font-size: 0.66rem;">{{ 'Owner Admin' if active_profile.id == 'tamanna' else ('Guest Mode' if active_profile.id == 'guest' else 'Personal Account') }}</span>
            </div>
            <p style="font-size: 0.74rem; color: var(--text-dim); margin-top: 0.15rem;" id="profHeaderMeta">
              {{ active_profile.email or 'No Gmail linked' }} &bull; Joined {{ active_profile.created_at or 'System' }}
            </p>
          </div>
        </div>
        <button class="btn btn-ghost" style="padding: 0.2rem 0.5rem;" onclick="closeProfileSettingsModal()">&times;</button>
      </div>

      <!-- Professional Tab Switcher inside Modal -->
      <div style="padding: 0.65rem 1.4rem 0; border-bottom: 1px solid var(--border-subtle); background: var(--card-sub);">
        <div class="sub-tabs" style="gap: 0.4rem; padding-bottom: 0.55rem;">
          <button type="button" class="sub-tab-btn active" id="profTabBtnIdentity" onclick="switchProfileModalTab('identity')">Identity &amp; Platforms</button>
          <button type="button" class="sub-tab-btn" id="profTabBtnLinked" onclick="switchProfileModalTab('linked')">Gmail &amp; Sync Auth</button>
          <button type="button" class="sub-tab-btn" id="profTabBtnDanger" onclick="switchProfileModalTab('danger')">Data &amp; Danger Zone</button>
        </div>
      </div>

      <div class="modal-body" style="max-height: 62vh; overflow-y: auto;">
        <!-- TAB 1: IDENTITY & PLATFORMS -->
        <div id="profTabIdentity">
          <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 0.65rem; margin-bottom: 0.65rem;">
            <div>
              <label style="font-size: 0.76rem; font-weight: 600; color: var(--text-muted);">Display Name</label>
              <input type="text" id="profSettingName" class="search-input" style="width: 100%; margin-top: 0.25rem; padding: 0.45rem 0.65rem;">
            </div>
            <div>
              <label style="font-size: 0.76rem; font-weight: 600; color: var(--text-muted);">Default Commit Language</label>
              <select id="profSettingDefaultLang" class="select-dropdown" style="width: 100%; margin-top: 0.25rem; padding: 0.45rem 0.65rem;">
                <option value="java">Java (Default)</option>
                <option value="cpp">C++ (.cpp)</option>
                <option value="python">Python (.py)</option>
                <option value="javascript">JavaScript (.js)</option>
              </select>
            </div>
          </div>

          <div style="margin-bottom: 0.75rem;">
            <label style="font-size: 0.76rem; font-weight: 600; color: var(--text-muted);">Bio / Prep Target (optional)</label>
            <input type="text" id="profSettingBio" class="search-input" placeholder="e.g. Targeting SDE-1 / 1400+ CF Rating" style="width: 100%; margin-top: 0.25rem; padding: 0.45rem 0.65rem;">
          </div>

          <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 0.65rem; margin-bottom: 0.65rem;">
            <div>
              <label style="font-size: 0.76rem; font-weight: 600; color: var(--text-muted);">LeetCode Username</label>
              <input type="text" id="profSettingLeetcode" class="search-input" style="width: 100%; margin-top: 0.25rem; padding: 0.45rem 0.65rem;">
            </div>
            <div>
              <label style="font-size: 0.76rem; font-weight: 600; color: var(--text-muted);">LeetCode GitHub Repo</label>
              <input type="text" id="profSettingGithub" class="search-input" placeholder="username/repo-name" style="width: 100%; margin-top: 0.25rem; padding: 0.45rem 0.65rem;">
            </div>
          </div>

          <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 0.65rem; margin-bottom: 0.65rem;">
            <div>
              <label style="font-size: 0.76rem; font-weight: 600; color: var(--text-muted);">Codeforces Handle (Public API)</label>
              <input type="text" id="profSettingCfHandle" class="search-input" placeholder="e.g. Tamanna__" style="width: 100%; margin-top: 0.25rem; padding: 0.45rem 0.65rem;">
            </div>
            <div>
              <label style="font-size: 0.76rem; font-weight: 600; color: var(--text-muted);">Codeforces GitHub Repo</label>
              <input type="text" id="profSettingCfRepo" class="search-input" placeholder="username/Codeforces-Solutions" style="width: 100%; margin-top: 0.25rem; padding: 0.45rem 0.65rem;">
            </div>
          </div>

          <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 0.65rem;">
            <div>
              <label style="font-size: 0.76rem; font-weight: 600; color: var(--text-muted);">GeeksforGeeks Handle (Public)</label>
              <input type="text" id="profSettingGfgHandle" class="search-input" placeholder="e.g. manglasts6e8" style="width: 100%; margin-top: 0.25rem; padding: 0.45rem 0.65rem;">
            </div>
            <div>
              <label style="font-size: 0.76rem; font-weight: 600; color: var(--text-muted);">GFG GitHub Repo</label>
              <input type="text" id="profSettingGfgRepo" class="search-input" placeholder="username/GFG-Solutions" style="width: 100%; margin-top: 0.25rem; padding: 0.45rem 0.65rem;">
            </div>
          </div>
        </div>

        <!-- TAB 2: LINKED GMAIL & SYNC CREDENTIALS -->
        <div id="profTabLinked" style="display: none;">
          <!-- Linked Gmail Box -->
          <div class="sync-setting-box" style="margin-bottom: 0.9rem;">
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.4rem;">
              <strong style="font-size: 0.84rem; color: var(--text);">Linked Gmail &amp; Cross-Device Recovery</strong>
              <span id="profGmailBadge" class="badge badge-remaining">Not Linked</span>
            </div>
            <p style="font-size: 0.73rem; color: var(--text-dim); margin-bottom: 0.65rem;">
              Link your Gmail and set a Recovery Passcode so you can restore your private workspace from any phone, browser, or laptop.
            </p>
            <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 0.55rem; margin-bottom: 0.6rem;">
              <div>
                <label style="font-size: 0.72rem; color: var(--text-muted);">Gmail / Email Address</label>
                <input type="email" id="profSettingEmail" class="search-input" placeholder="you@gmail.com" style="width: 100%; margin-top: 0.2rem; padding: 0.4rem 0.65rem; font-size: 0.78rem;">
              </div>
              <div>
                <label style="font-size: 0.72rem; color: var(--text-muted);">Recovery Passcode (min 4 chars)</label>
                <input type="password" id="profSettingPin" class="search-input" placeholder="Leave blank to keep existing" style="width: 100%; margin-top: 0.2rem; padding: 0.4rem 0.65rem; font-size: 0.78rem;">
              </div>
            </div>
            <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 0.4rem;">
              <span id="profPinStatusText" style="font-size: 0.72rem; color: var(--text-dim);">Passcode not set yet</span>
              <button type="button" id="btnUnlinkGmail" class="btn btn-ghost" style="font-size: 0.72rem; padding: 0.25rem 0.55rem; color: var(--danger); display: none;" onclick="unlinkGmail()">Unlink Gmail</button>
            </div>
            {% if google_client_id %}
            <div style="margin-top: 0.65rem; padding-top: 0.65rem; border-top: 1px solid var(--border-subtle);">
              <div id="g_id_onload_link" class="g_id_signin_wrap"></div>
            </div>
            {% endif %}
          </div>

          <!-- Optional Integration 1: LeetCode -->
          <div class="sync-setting-box" style="margin-bottom: 0.9rem;">
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.4rem;">
              <strong style="font-size: 0.84rem; color: var(--text);">LeetCode Auto-Pull Cookies (Optional)</strong>
              <span id="profLeetcodeBadge" class="badge badge-remaining">Manual Mode</span>
            </div>
            <div style="display: flex; flex-direction: column; gap: 0.5rem; margin-bottom: 0.65rem;">
              <div>
                <label style="font-size: 0.72rem; color: var(--text-muted);">LEETCODE_SESSION</label>
                <input type="password" id="profSettingLeetcodeSession" class="search-input" placeholder="Leave blank to keep existing" style="width: 100%; margin-top: 0.2rem; padding: 0.4rem 0.65rem; font-size: 0.78rem;">
              </div>
              <div>
                <label style="font-size: 0.72rem; color: var(--text-muted);">csrftoken</label>
                <input type="password" id="profSettingLeetcodeCsrf" class="search-input" placeholder="Leave blank to keep existing" style="width: 100%; margin-top: 0.2rem; padding: 0.4rem 0.65rem; font-size: 0.78rem;">
              </div>
            </div>
            <div style="display: flex; justify-content: space-between; align-items: center;">
              <button type="button" class="btn btn-secondary" style="font-size: 0.74rem; padding: 0.3rem 0.6rem;" onclick="testLeetCodeCreds()">Test LeetCode Connection</button>
              <span id="testLeetcodeFeedback" style="font-size: 0.72rem;"></span>
            </div>
          </div>

          <!-- Optional Integration 2: GitHub PAT -->
          <div class="sync-setting-box">
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.4rem;">
              <strong style="font-size: 0.84rem; color: var(--text);">GitHub Auto-Push Token (PAT)</strong>
              <span id="profGithubBadge" class="badge badge-remaining">Read-Only</span>
            </div>
            <div style="margin-bottom: 0.65rem;">
              <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.2rem;">
                <label style="font-size: 0.72rem; color: var(--text-muted);">Personal Access Token (PAT)</label>
                <a href="https://github.com/settings/tokens/new?scopes=repo&description=LeetCode+Sync+Center" target="_blank" style="font-size: 0.72rem; color: var(--accent); text-decoration: none;">Generate Token on GitHub ↗</a>
              </div>
              <input type="password" id="profSettingGithubToken" class="search-input" placeholder="Leave blank to keep existing token" style="width: 100%; padding: 0.4rem 0.65rem; font-size: 0.78rem;">
            </div>
            <div style="display: flex; justify-content: space-between; align-items: center;">
              <button type="button" class="btn btn-secondary" style="font-size: 0.74rem; padding: 0.3rem 0.6rem;" onclick="testGitHubToken()">Test GitHub PAT</button>
              <span id="testGithubFeedback" style="font-size: 0.72rem;"></span>
            </div>
          </div>
        </div>

        <!-- TAB 3: DATA PORTABILITY & DANGER ZONE -->
        <div id="profTabDanger" style="display: none;">
          <div class="sync-setting-box" style="margin-bottom: 0.9rem;">
            <strong style="font-size: 0.84rem; color: var(--text); display: block; margin-bottom: 0.25rem;">Export Full Account Backup (.JSON)</strong>
            <p style="font-size: 0.73rem; color: var(--text-dim); margin-bottom: 0.6rem;">
              Download a portable JSON archive containing all your LeetCode, Codeforces, GeeksforGeeks queues, notes, stars, and stuck reasons (passwords/tokens excluded).
            </p>
            <div style="display: flex; gap: 0.5rem; flex-wrap: wrap;">
              <a href="/api/profile/export" class="btn btn-secondary" style="font-size: 0.76rem; padding: 0.35rem 0.7rem;">Download JSON Backup</a>
              <button type="button" class="btn btn-secondary" style="font-size: 0.76rem; padding: 0.35rem 0.7rem;" onclick="logoutToGuest()">Sign Out of Active Profile</button>
            </div>
          </div>

          <div class="sync-setting-box" style="margin-bottom: 0.9rem; border-color: rgba(251, 191, 36, 0.35);">
            <strong style="font-size: 0.84rem; color: var(--warning); display: block; margin-bottom: 0.25rem;">Reset Practice Progress</strong>
            <p style="font-size: 0.73rem; color: var(--text-dim); margin-bottom: 0.6rem;">
              Resets your solved checkboxes, notes, stars, and practice queues back to zero while keeping your profile and linked repos intact.
            </p>
            <button type="button" class="btn btn-secondary" style="font-size: 0.76rem; padding: 0.35rem 0.75rem; border-color: rgba(251, 191, 36, 0.45); color: var(--warning);" onclick="resetMyProgress()">Reset My Practice Progress</button>
          </div>

          <div class="sync-setting-box" id="profDeleteZoneBox" style="border-color: rgba(248, 113, 113, 0.4); background: rgba(248, 113, 113, 0.04);">
            <strong style="font-size: 0.84rem; color: var(--danger); display: block; margin-bottom: 0.25rem;">Delete Profile Permanently</strong>
            <div id="profSystemDeleteNote" style="display: none; font-size: 0.74rem; color: var(--text-dim);">
              System profiles (Owner Admin &amp; Guest Practice) are protected and cannot be self-deleted.
            </div>
            <div id="profCustomDeleteControls">
              <p style="font-size: 0.73rem; color: var(--text-dim); margin-bottom: 0.6rem;">
                Permanently deletes this profile, all practice progress, queues, and notes. This cannot be undone.
              </p>
              <div style="display: flex; flex-direction: column; gap: 0.45rem; margin-bottom: 0.6rem;">
                <input type="text" id="profDeleteConfirmInput" class="search-input" placeholder="Type DELETE to confirm" style="width: 100%; padding: 0.4rem 0.65rem; font-size: 0.78rem;">
                <input type="password" id="profDeletePinInput" class="search-input" placeholder="Enter Recovery Passcode (if set)" style="width: 100%; padding: 0.4rem 0.65rem; font-size: 0.78rem; display: none;">
              </div>
              <button type="button" class="btn btn-danger" style="font-size: 0.76rem; padding: 0.38rem 0.75rem;" onclick="deleteMyProfile()">Permanently Delete Profile</button>
            </div>
          </div>
        </div>

      </div>
      <div class="modal-footer" style="display: flex; justify-content: flex-end; gap: 0.5rem;">
        <button class="btn btn-secondary" onclick="closeProfileSettingsModal()">Close</button>
        <button class="btn btn-primary" onclick="saveProfileSettings()">Save Changes</button>
      </div>
    </div>
  </div>

  <!-- Modal: Sign In / Restore Profile by Gmail -->
  <div id="restoreProfileModal" class="modal-overlay" onclick="closeRestoreProfileModal(event)">
    <div class="modal-card" style="width: 440px; max-width: 95vw;" onclick="event.stopPropagation()">
      <div class="modal-header">
        <div>
          <h3 style="font-size: 1.05rem; font-weight: 700;">Sign In / Restore Profile</h3>
          <p style="font-size: 0.76rem; color: var(--text-dim); margin-top: 0.2rem;">
            Access your private workspace from any device using your linked Gmail &amp; Passcode.
          </p>
        </div>
        <button class="btn btn-ghost" style="padding: 0.2rem 0.5rem;" onclick="closeRestoreProfileModal()">&times;</button>
      </div>
      <div class="modal-body">
        <div style="margin-bottom: 0.75rem;">
          <label style="font-size: 0.78rem; font-weight: 600; color: var(--text);">Linked Gmail Address</label>
          <input type="email" id="restoreProfEmail" class="search-input" placeholder="you@gmail.com" style="width: 100%; margin-top: 0.3rem; padding: 0.45rem 0.75rem;">
        </div>
        <div style="margin-bottom: 0.75rem;">
          <label style="font-size: 0.78rem; font-weight: 600; color: var(--text);">Recovery Passcode</label>
          <input type="password" id="restoreProfPin" class="search-input" placeholder="Enter your passcode" style="width: 100%; margin-top: 0.3rem; padding: 0.45rem 0.75rem;" onkeydown="if(event.key==='Enter') submitRestoreProfile()">
        </div>
        <div id="restoreProfFeedback" style="font-size: 0.75rem; min-height: 18px; color: var(--danger);"></div>
      </div>
      <div class="modal-footer" style="display: flex; justify-content: space-between; align-items: center;">
        <a href="javascript:void(0)" onclick="closeRestoreProfileModal(); openNewProfileModal();" style="font-size: 0.76rem; color: var(--primary); text-decoration: none;">Create new instead &rarr;</a>
        <div style="display: flex; gap: 0.5rem;">
          <button class="btn btn-secondary" onclick="closeRestoreProfileModal()">Cancel</button>
          <button class="btn btn-primary" onclick="submitRestoreProfile()">Restore Workspace</button>
        </div>
      </div>
    </div>
  </div>

  <!-- Modal: Admin PIN Unlock -->
  <div id="adminUnlockModal" class="modal-overlay" onclick="closeAdminUnlockModal(event)">
    <div class="modal-card" style="width: 420px; max-width: 95vw;" onclick="event.stopPropagation()">
      <div class="modal-header">
        <div>
          <h3 style="font-size: 1.05rem; font-weight: 700;">Admin Master Unlock</h3>
          <p style="font-size: 0.76rem; color: var(--text-dim); margin-top: 0.2rem;">
            Enter the Owner PIN to access Tamanna's profile & global user directory.
          </p>
        </div>
        <button class="btn btn-ghost" style="padding: 0.2rem 0.5rem;" onclick="closeAdminUnlockModal()">&times;</button>
      </div>
      <div class="modal-body">
        <div style="margin-bottom: 0.75rem;">
          <label style="font-size: 0.78rem; font-weight: 600; color: var(--text);">Admin Security PIN</label>
          <input type="password" id="adminPinInput" class="search-input" placeholder="Enter PIN (e.g. 2026)" style="width: 100%; margin-top: 0.35rem; padding: 0.5rem 0.75rem; letter-spacing: 0.2em; font-size: 1rem; text-align: center;" onkeydown="if(event.key==='Enter') submitAdminLogin()">
        </div>
        <div id="adminUnlockFeedback" style="font-size: 0.76rem; min-height: 18px; color: var(--danger); text-align: center; margin-top: 0.3rem;"></div>
      </div>
      <div class="modal-footer" style="display: flex; justify-content: flex-end; gap: 0.5rem;">
        <button class="btn btn-secondary" onclick="closeAdminUnlockModal()">Cancel</button>
        <button class="btn btn-primary" onclick="submitAdminLogin()">Unlock Admin Access</button>
      </div>
    </div>
  </div>

  <!-- Modal: Admin Global User Directory -->
  {% if is_admin %}
  <div id="adminDirectoryModal" class="modal-overlay" onclick="closeAdminDirectoryModal(event)">
    <div class="modal-card" style="width: 720px; max-width: 95vw;" onclick="event.stopPropagation()">
      <div class="modal-header">
        <div>
          <h3 style="font-size: 1.05rem; font-weight: 700;">Admin Dashboard — Registered Users Directory</h3>
          <p style="font-size: 0.76rem; color: var(--text-dim); margin-top: 0.2rem;">
            Total Registered Users: <strong>{{ total_profiles_count }}</strong>. Non-admin users cannot see or access other profiles.
          </p>
        </div>
        <button class="btn btn-ghost" style="padding: 0.2rem 0.5rem;" onclick="closeAdminDirectoryModal()">&times;</button>
      </div>
      <div class="modal-body" style="max-height: 65vh; overflow-y: auto;">
        <table class="problem-table" style="width: 100%; font-size: 0.8rem;">
          <thead>
            <tr>
              <th style="padding: 0.6rem 0.75rem;">User</th>
              <th style="padding: 0.6rem 0.75rem;">Handles (LC / CF / GFG)</th>
              <th style="padding: 0.6rem 0.75rem; text-align: center;">Solved Stats</th>
              <th style="padding: 0.6rem 0.75rem; text-align: right;">Actions</th>
            </tr>
          </thead>
          <tbody>
            {% for u in admin_directory %}
            <tr>
              <td style="padding: 0.65rem 0.75rem; font-weight: 600;">
                <div style="display: flex; align-items: center; gap: 0.5rem;">
                  <span class="profile-avatar-pill" style="width: 24px; height: 24px; font-size: 0.7rem;">{{ u.name[0] | upper }}</span>
                  <span>{{ u.name }}</span>
                  {% if u.is_admin %}
                  <span class="badge" style="background: rgba(16, 185, 129, 0.15); color: var(--success); font-size: 0.62rem; padding: 0.1rem 0.4rem; border-radius: 4px;">Admin</span>
                  {% endif %}
                </div>
              </td>
              <td style="padding: 0.65rem 0.75rem; color: var(--text-muted);">
                <div><strong>LC: {{ u.leetcode_user or '-' }}</strong></div>
                <div style="font-size: 0.72rem; color: var(--text-dim);">CF: {{ u.codeforces_handle or '-' }} &bull; GFG: {{ u.gfg_handle or '-' }}</div>
              </td>
              <td style="padding: 0.65rem 0.75rem; text-align: center;">
                <span style="font-weight: 700; color: {% if u.solved_count > 0 %}var(--success){% else %}var(--text-dim){% endif %};">
                  LC {{ u.solved_count }}/{{ u.total_count }}
                </span>
                <div style="font-size: 0.7rem; color: var(--text-dim);">
                  CF: {{ u.cf_solved_count or 0 }} &bull; GFG: {{ u.gfg_solved_count or 0 }}
                </div>
              </td>
              <td style="padding: 0.65rem 0.75rem; text-align: right;">
                <div style="display: inline-flex; gap: 0.35rem;">
                  <button class="btn btn-secondary" style="padding: 0.25rem 0.55rem; font-size: 0.72rem;" onclick="adminSwitchToUser('{{ u.id }}')">
                    Switch &rarr;
                  </button>
                  {% if not u.is_admin and u.id != 'tamanna' and u.id != 'guest' %}
                  <button class="btn btn-ghost" style="padding: 0.25rem 0.45rem; font-size: 0.72rem; color: var(--danger);" onclick="adminDeleteUser('{{ u.id }}', '{{ u.name }}')">
                    Delete
                  </button>
                  {% endif %}
                </div>
              </td>
            </tr>
            {% endfor %}
          </tbody>
        </table>
      </div>
      <div class="modal-footer" style="display: flex; justify-content: space-between; align-items: center;">
        <span style="font-size: 0.74rem; color: var(--text-dim);">Logged in as Admin (Tamanna)</span>
        <button class="btn btn-secondary" onclick="closeAdminDirectoryModal()">Close</button>
      </div>
    </div>
  </div>
  {% endif %}

  <!-- Modal: Not Able to Solve / Stuck Explanation -->
  <div id="stuckModal" class="modal-overlay" onclick="closeStuckModal(event)">
    <div class="modal-card" style="width: 520px; max-width: 95vw;" onclick="event.stopPropagation()">
      <div class="modal-header">
        <h3>Mark as Not Able to Solve</h3>
        <button class="btn btn-ghost" style="padding: 0.2rem 0.5rem;" onclick="closeStuckModal()">✕</button>
      </div>
      <div class="modal-body">
        <p style="margin-bottom: 0.4rem; font-weight: 600; color: var(--text);" id="stuckModalProbTitle"></p>
        <p style="color: var(--text-muted); font-size: 0.84rem; margin-bottom: 0.85rem;">
          Explain why you could not solve this problem (optional). Your notes will be saved and displayed as a reminder when revising.
        </p>
        <textarea id="stuckModalReasonInput" style="width: 100%; height: 110px; background: var(--input-bg); border: 1px solid var(--border); border-radius: var(--radius-md); padding: 0.75rem; color: var(--text); font-family: var(--font-sans); font-size: 0.86rem; outline: none;" placeholder="e.g. Stuck on recursive transition, Time Limit Exceeded on O(N^2), failed corner cases with negative values..."></textarea>
      </div>
      <div class="modal-footer">
        <button class="btn btn-secondary" onclick="resetStuckStatus()" id="stuckResetBtn">Reset to Remaining</button>
        <button class="btn btn-danger" onclick="saveStuckStatus()">Confirm Not Able to Solve</button>
      </div>
    </div>
  </div>

  <!-- Modal: Problem Statement Reader -->
  <div id="descModal" class="modal-overlay" onclick="closeDescModal(event)">
    <div class="modal-card" onclick="event.stopPropagation()">
      <div class="modal-header">
        <div>
          <h3 id="descModalTitle"></h3>
          <div id="descModalMeta" style="display: flex; gap: 0.4rem; margin-top: 0.35rem; align-items: center;"></div>
        </div>
        <button class="btn btn-ghost" style="padding: 0.2rem 0.5rem;" onclick="closeDescModal()">✕</button>
      </div>
      <div class="modal-body problem-desc-content" id="descModalContent">
        <p>Loading problem statement from LeetCode...</p>
      </div>
      <div class="modal-footer">
        <a id="descModalLcLink" href="#" target="_blank" class="btn btn-primary">Solve on LeetCode ↗</a>
        <button class="btn btn-secondary" onclick="closeDescModal()">Close</button>
      </div>
    </div>
  </div>

  <!-- Notes Slide-Over Drawer -->
  <div id="drawerOverlay" class="drawer-overlay" onclick="closeNotesDrawer()"></div>
  <div id="notesDrawer" class="drawer">
    <div class="drawer-header">
      <div>
        <h3 id="drawerProbTitle">Problem Notes</h3>
        <span style="font-size: 0.78rem; color: var(--text-dim);">Personal key insights, edge cases, time/space complexity</span>
      </div>
      <button class="btn btn-ghost" style="padding: 0.2rem 0.5rem;" onclick="closeNotesDrawer()">✕</button>
    </div>
    <textarea id="notesTextarea" placeholder="Write your notes here... (e.g. key pattern: two-pointers, edge case: empty array, time O(N), space O(1))"></textarea>
    <div style="display: flex; justify-content: flex-end; gap: 0.65rem;">
      <button class="btn btn-secondary" onclick="closeNotesDrawer()">Cancel</button>
      <button class="btn btn-primary" onclick="saveProblemNotes()">Save Notes</button>
    </div>
  </div>

  <!-- Toast Notification -->
  <div id="toast" class="toast"></div>

  <script>
    // Theme Management
    function initTheme() {
      const saved = localStorage.getItem('theme') || 'dark';
      document.documentElement.setAttribute('data-theme', saved);
      updateThemeBtn(saved);
    }

    function toggleTheme() {
      const current = document.documentElement.getAttribute('data-theme') || 'dark';
      const next = current === 'dark' ? 'light' : 'dark';
      document.documentElement.setAttribute('data-theme', next);
      localStorage.setItem('theme', next);
      updateThemeBtn(next);
    }

    function updateThemeBtn(theme) {
      const btn = document.getElementById('themeBtn');
      btn.innerText = theme === 'dark' ? 'Light Mode' : 'Dark Mode';
    }

    initTheme();

    // Platform Switcher (Overview, LeetCode, Codeforces, GeeksforGeeks)
    function switchPlatform(plat) {
      localStorage.setItem('active_platform', plat);
      const overviewEl = document.getElementById('platformOverview');
      const lcEl = document.getElementById('platformLeetCode');
      const cfEl = document.getElementById('platformCodeforces');
      const gfgEl = document.getElementById('platformGfg');

      const btnOv = document.getElementById('platOverviewBtn');
      const btnLc = document.getElementById('platLeetcodeBtn');
      const btnCf = document.getElementById('platCodeforcesBtn');
      const btnGfg = document.getElementById('platGfgBtn');

      [overviewEl, lcEl, cfEl, gfgEl].forEach(el => { if (el) el.style.display = 'none'; });
      [btnOv, btnLc, btnCf, btnGfg].forEach(b => { if (b) b.classList.remove('active'); });

      if (plat === 'leetcode') {
        if (lcEl) lcEl.style.display = 'block';
        if (btnLc) btnLc.classList.add('active');
      } else if (plat === 'codeforces') {
        if (cfEl) cfEl.style.display = 'block';
        if (btnCf) btnCf.classList.add('active');
      } else if (plat === 'gfg') {
        if (gfgEl) gfgEl.style.display = 'block';
        if (btnGfg) btnGfg.classList.add('active');
      } else {
        if (overviewEl) overviewEl.style.display = 'block';
        if (btnOv) btnOv.classList.add('active');
      }
    }

    function switchCfSubView(sub) {
      localStorage.setItem('active_cf_sub', sub);
      const qSec = document.getElementById('cfQueueSection');
      const sSec = document.getElementById('cfSolvedSection');
      const qBtn = document.getElementById('cfSubQueueBtn');
      const sBtn = document.getElementById('cfSubSolvedBtn');
      if (qSec) qSec.style.display = sub === 'queue' ? 'block' : 'none';
      if (sSec) sSec.style.display = sub === 'solved' ? 'block' : 'none';
      if (qBtn) qBtn.classList.toggle('active', sub === 'queue');
      if (sBtn) sBtn.classList.toggle('active', sub === 'solved');
    }

    function switchGfgSubView(sub) {
      localStorage.setItem('active_gfg_sub', sub);
      const qSec = document.getElementById('gfgQueueSection');
      const sSec = document.getElementById('gfgSolvedSection');
      const qBtn = document.getElementById('gfgSubQueueBtn');
      const sBtn = document.getElementById('gfgSubSolvedBtn');
      if (qSec) qSec.style.display = sub === 'queue' ? 'block' : 'none';
      if (sSec) sSec.style.display = sub === 'solved' ? 'block' : 'none';
      if (qBtn) qBtn.classList.toggle('active', sub === 'queue');
      if (sBtn) sBtn.classList.toggle('active', sub === 'solved');
    }

    const VELOCITY_DATASETS = {
      combined: {{ heatmap|tojson }},
      lc: {{ heatmap_lc|tojson }},
      cf: {{ heatmap_cf|tojson }}
    };

    function switchVelocitySource(src, el) {
      const data = VELOCITY_DATASETS[src] || VELOCITY_DATASETS.combined;
      document.querySelectorAll('.vel-source-btn').forEach(b => b.classList.remove('active'));
      if (el) el.classList.add('active');

      const badge = document.getElementById('velStreakBadge');
      if (badge) badge.innerHTML = `Streak: <strong>${data.current_streak} Days</strong>`;

      const pills = document.querySelectorAll('.activity-stats-pills .activity-pill strong');
      if (pills.length >= 5) {
        pills[0].innerText = `${data.current_streak} Days`;
        pills[1].innerText = `${data.longest_streak} Days`;
        pills[2].innerText = `${data.peak_day_velocity} / Day`;
        pills[3].innerText = `${data.active_days}`;
        pills[4].innerText = `${data.total_submissions_6m}`;
      }

      const barsWrap = document.querySelector('.velocity-bars-container');
      if (barsWrap) {
        let html = '<div class="velocity-baseline"></div>';
        (data.weekly_bars || []).forEach(b => {
          const curCls = b.is_current ? ' is-current' : '';
          const barCls = b.count >= 10 ? ' high' : (b.count === 0 ? ' zero' : '');
          const valStr = b.count > 0 ? b.count : '·';
          html += `<div class="velocity-col${curCls}" title="${b.label}: ${b.count} solved across ${b.active_days} active day(s)">
            <span class="velocity-val">${valStr}</span>
            <div class="velocity-bar${barCls}" style="height: ${b.bar_percent}%;"></div>
            <span class="velocity-label">${b.short_label}</span>
          </div>`;
        });
        barsWrap.innerHTML = html;
      }

      const vFooter = document.querySelector('.velocity-footer');
      if (vFooter) {
        const avg = data.active_days > 0 ? (data.total_submissions_6m / data.active_days).toFixed(1) : '0';
        const curW = (data.weekly_bars && data.weekly_bars.length) ? data.weekly_bars[data.weekly_bars.length - 1].count : 0;
        vFooter.innerHTML = `<span>Recent Average: <strong>${avg}</strong> problems / active day</span>
          <span style="color: var(--accent);">Current Week: <strong>${curW}</strong> solved</span>`;
      }

      const sprintGrid = document.querySelector('.sprint-grid');
      if (sprintGrid) {
        let sHtml = '';
        let sum30 = 0, days30 = 0;
        (data.daily_sprint || []).forEach(d => {
          if (d.count > 0) { sum30 += d.count; days30++; }
          sHtml += `<div class="sprint-col${d.is_today ? ' is-today' : ''}" title="${d.count > 0 ? d.count + ' solved on ' + d.formatted : 'Rest day on ' + d.formatted}">
            <span class="sprint-initial">${d.day_initial}</span>
            <span class="sprint-num">${d.day_num}</span>
            <div class="sprint-badge ${d.count > 0 ? 'active' : 'rest'}">${d.count > 0 ? d.count : '&ndash;'}</div>
          </div>`;
        });
        sprintGrid.innerHTML = sHtml;
        const sFooter = document.querySelector('.sprint-footer');
        if (sFooter) {
          sFooter.innerHTML = `<span>Last 30 Days: <strong>${sum30}</strong> problems solved across <strong>${days30}</strong> practice days</span>
            <span style="color: var(--success); font-weight: 600;">Active Streak: ${data.current_streak} Days</span>`;
        }
      }
    }

    // View Switcher (Sheet, Classwork, All Solved inside LeetCode)
    function switchView(view) {
      switchPlatform('leetcode');
      localStorage.setItem('active_view', view);
      const sheetSec = document.getElementById('sectionSheet');
      const cwSec = document.getElementById('sectionClasswork');
      const allSec = document.getElementById('sectionAllSolved');
      const sheetBtn = document.getElementById('viewSheetBtn');
      const cwBtn = document.getElementById('viewClassworkBtn');
      const allBtn = document.getElementById('viewAllSolvedBtn');

      sheetSec.style.display = 'none';
      cwSec.style.display = 'none';
      allSec.style.display = 'none';
      sheetBtn.classList.remove('active');
      cwBtn.classList.remove('active');
      allBtn.classList.remove('active');

      if (view === 'sheet') {
        sheetSec.style.display = 'block';
        sheetBtn.classList.add('active');
        switchAnalyticsTab('sheet');
      } else if (view === 'classwork') {
        cwSec.style.display = 'block';
        cwBtn.classList.add('active');
      } else {
        allSec.style.display = 'block';
        allBtn.classList.add('active');
        switchAnalyticsTab('all');
      }
    }

    function toggleAnalytics() {
      const panel = document.getElementById('analyticsPanel');
      panel.classList.toggle('active');
      const btn = document.getElementById('analyticsToggleBtn');
      btn.classList.toggle('active', panel.classList.contains('active'));
    }

    function switchAnalyticsTab(tab) {
      const isSheet = (tab === 'sheet');
      document.getElementById('analyticsSheetGrid').style.display = isSheet ? 'grid' : 'none';
      document.getElementById('analyticsAllGrid').style.display = isSheet ? 'none' : 'grid';
      document.getElementById('subtabSheet').classList.toggle('active', isSheet);
      document.getElementById('subtabAll').classList.toggle('active', !isSheet);
    }

    function toggleUploadZone() {
      document.getElementById('uploadZone').classList.toggle('active');
    }

    function showToast(msg, isSuccess = true) {
      const toast = document.getElementById('toast');
      toast.innerText = msg;
      toast.style.borderColor = isSuccess ? 'var(--success)' : 'var(--danger)';
      toast.style.display = 'block';
      setTimeout(() => { toast.style.display = 'none'; }, 3200);
    }

    function copyText(text, btn) {
      navigator.clipboard.writeText(text);
      const old = btn.innerText;
      btn.innerText = 'Copied';
      setTimeout(() => { btn.innerText = old; }, 1500);
      showToast('Problem title copied to clipboard');
    }

    // ================= NOT ABLE TO SOLVE MODAL =================
    let activeStuckSrNo = null;
    let activeStuckScope = 'sheet';

    function openStuckModal(srNo, title, existingReason, scope = 'sheet') {
      activeStuckSrNo = srNo;
      activeStuckScope = scope;
      document.getElementById('stuckModalProbTitle').innerText = title;
      document.getElementById('stuckModalReasonInput').value = existingReason || '';
      document.getElementById('stuckModal').classList.add('active');
    }

    function closeStuckModal(e) {
      if (!e || e.target === document.getElementById('stuckModal')) {
        document.getElementById('stuckModal').classList.remove('active');
        activeStuckSrNo = null;
      }
    }

    async function saveStuckStatus() {
      if (!activeStuckSrNo) return;
      const reason = document.getElementById('stuckModalReasonInput').value.trim();

      try {
        let url = '/api/mark_not_able_to_solve';
        let body = { sr_no: activeStuckSrNo, reason, scope: activeStuckScope };
        if (activeStuckScope === 'cf') {
          url = '/api/cf/queue/mark_stuck';
          body = { id: activeStuckSrNo, reason };
        } else if (activeStuckScope === 'gfg') {
          url = '/api/gfg/queue/mark_stuck';
          body = { slug: activeStuckSrNo, reason };
        }
        const res = await fetch(url, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(body)
        });
        const data = await res.json();
        if (data.success) {
          showToast('Marked as Not Able to Solve');
          closeStuckModal();
          setTimeout(() => location.reload(), 500);
        }
      } catch (e) {
        showToast('Error saving status', false);
      }
    }

    async function resetStuckStatus() {
      if (!activeStuckSrNo) return;
      try {
        let url = activeStuckScope === 'sheet' ? '/api/toggle_status' : '/api/classwork/toggle_status';
        let body = activeStuckScope === 'sheet' 
          ? { sr_no: activeStuckSrNo, status: 'Remaining' }
          : { id: activeStuckSrNo, status: 'Remaining', stuck_reason: '' };
        if (activeStuckScope === 'cf') {
          url = '/api/cf/queue/mark_stuck';
          body = { id: activeStuckSrNo, reset: true };
        } else if (activeStuckScope === 'gfg') {
          url = '/api/gfg/queue/mark_stuck';
          body = { slug: activeStuckSrNo, reset: true };
        }

        const res = await fetch(url, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(body)
        });
        const data = await res.json();
        if (data.success) {
          showToast('Status reset to Remaining');
          closeStuckModal();
          setTimeout(() => location.reload(), 500);
        }
      } catch (e) {
        showToast('Error resetting status', false);
      }
    }

    // ================= CLASSWORK MANAGEMENT =================
    async function addClassworkProblem() {
      const input = document.getElementById('cwProblemInput');
      const tagInput = document.getElementById('cwTagInput');
      const statusMsg = document.getElementById('cwStatusMessage');
      const btn = document.getElementById('cwAddBtn');
      const val = input.value.trim();
      const tag = tagInput.value.trim() || 'Classwork';

      if (!val) {
        showToast('Please enter a problem number or link', false);
        return;
      }

      btn.disabled = true;
      btn.innerText = 'Fetching...';
      statusMsg.style.display = 'block';
      statusMsg.style.color = 'var(--primary)';
      statusMsg.innerText = 'Connecting to LeetCode API to fetch question details...';

      try {
        const res = await fetch('/api/classwork/add', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ query: val, tag: tag })
        });
        const data = await res.json();
        if (data.success) {
          showToast(`Added #${data.problem.number} (${data.problem.title}) to Classwork`);
          statusMsg.style.color = 'var(--success)';
          statusMsg.innerText = `Added #${data.problem.number}. Refreshing view...`;
          setTimeout(() => {
            localStorage.setItem('active_view', 'classwork');
            location.reload();
          }, 600);
        } else {
          statusMsg.style.color = 'var(--danger)';
          statusMsg.innerText = data.error || 'Failed to add problem';
          showToast(data.error || 'Failed to add', false);
        }
      } catch (err) {
        statusMsg.style.color = 'var(--danger)';
        statusMsg.innerText = 'Error: ' + err;
        showToast('Network error: ' + err, false);
      } finally {
        btn.disabled = false;
        btn.innerText = 'Add Question';
      }
    }

    async function deleteClassworkProblem(id, title) {
      if (!confirm(`Are you sure you want to remove "${title}" from Classwork?`)) return;
      try {
        const res = await fetch('/api/classwork/delete', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ id })
        });
        const data = await res.json();
        if (data.success) {
          showToast(`Removed "${title}" from Classwork`);
          const row = document.getElementById(`cw-row-${id}`);
          if (row) row.remove();
          document.getElementById('statCwTotal').innerText = data.total;
          document.getElementById('totalClassworkCount').innerText = data.total;
        }
      } catch (e) {
        showToast('Error deleting problem', false);
      }
    }

    async function toggleCwStatus(id, btn) {
      const current = btn.querySelector('.status-text').innerText;
      const next = (current === 'Already solved') ? 'Remaining' : 'Already solved';
      try {
        const res = await fetch('/api/classwork/toggle_status', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ id, status: next })
        });
        const data = await res.json();
        if (data.success) {
          showToast(`Status updated to "${next}"`);
          setTimeout(() => {
            localStorage.setItem('active_view', 'classwork');
            location.reload();
          }, 400);
        }
      } catch (e) {
        showToast('Error toggling status', false);
      }
    }

    // Problem Description Reader Modal
    async function openProblemDescription(id, number, title, difficulty, link) {
      const modal = document.getElementById('descModal');
      document.getElementById('descModalTitle').innerText = `#${number} - ${title}`;
      document.getElementById('descModalMeta').innerHTML = `
        <span class="badge badge-${difficulty.toLowerCase()}">${difficulty}</span>
      `;
      document.getElementById('descModalLcLink').href = link;
      document.getElementById('descModalContent').innerHTML = '<p>Loading problem statement...</p>';
      modal.classList.add('active');

      try {
        const res = await fetch(`/api/classwork/description/${id}`);
        const data = await res.json();
        if (data.success) {
          document.getElementById('descModalContent').innerHTML = data.content;
          if (data.tags && data.tags.length) {
            let tagsHtml = `<span class="badge badge-${data.difficulty.toLowerCase()}">${data.difficulty}</span>`;
            data.tags.forEach(t => {
              tagsHtml += `<span class="topic-tag">${t}</span>`;
            });
            document.getElementById('descModalMeta').innerHTML = tagsHtml;
          }
        } else {
          document.getElementById('descModalContent').innerHTML = '<p>Could not load description.</p>';
        }
      } catch (e) {
        document.getElementById('descModalContent').innerHTML = '<p>Error loading description.</p>';
      }
    }

    function closeDescModal(e) {
      if (!e || e.target === document.getElementById('descModal')) {
        document.getElementById('descModal').classList.remove('active');
      }
    }

    // Classwork Filters
    let cwStatus = 'all';
    let cwDiff = 'all';

    function setCwStatus(val, el) {
      cwStatus = val;
      document.querySelectorAll('[data-cw-filter="status"]').forEach(t => t.classList.remove('active'));
      el.classList.add('active');
      filterCwTable();
    }

    function setCwDiff(val, el) {
      cwDiff = val;
      document.querySelectorAll('[data-cw-filter="difficulty"]').forEach(t => t.classList.remove('active'));
      el.classList.add('active');
      filterCwTable();
    }

    function filterCwTable() {
      const q = document.getElementById('cwSearch').value.toLowerCase().trim();
      const rows = document.querySelectorAll('#cwTableBody tr');
      let visible = 0;

      rows.forEach(r => {
        const rowStatus = r.getAttribute('data-status');
        const rowDiff = r.getAttribute('data-difficulty');
        const rowName = r.getAttribute('data-name');
        const rowTag = r.getAttribute('data-tag');

        const matchesStatus = (cwStatus === 'all') || (rowStatus === cwStatus);
        const matchesDiff = (cwDiff === 'all') || (rowDiff === cwDiff);
        const matchesQuery = !q || rowName.includes(q) || rowTag.includes(q);

        if (matchesStatus && matchesDiff && matchesQuery) {
          r.style.display = '';
          visible++;
        } else {
          r.style.display = 'none';
        }
      });

      document.getElementById('cwNoResults').style.display = visible === 0 ? 'block' : 'none';
    }

    // Check active view from local storage
    function switchActTab(tab) {
      const tabs = ['velocity', 'rhythm', 'milestones'];
      tabs.forEach(t => {
        const btn = document.getElementById('actTabBtn' + t.charAt(0).toUpperCase() + t.slice(1));
        const content = document.getElementById('actContent' + t.charAt(0).toUpperCase() + t.slice(1));
        if (btn) btn.classList.toggle('active', t === tab);
        if (content) content.classList.toggle('active', t === tab);
      });
      localStorage.setItem('active_activity_tab', tab);
    }

    window.addEventListener('DOMContentLoaded', () => {
      const activePlat = localStorage.getItem('active_platform') || 'overview';
      const activeView = localStorage.getItem('active_view');
      if (activePlat === 'leetcode' && activeView) {
        switchView(activeView);
      } else {
        switchPlatform(activePlat);
      }
      const cfSub = localStorage.getItem('active_cf_sub') || 'queue';
      switchCfSubView(cfSub);
      const gfgSub = localStorage.getItem('active_gfg_sub') || 'queue';
      switchGfgSubView(gfgSub);

      const savedActTab = localStorage.getItem('active_activity_tab');
      if (savedActTab) {
        switchActTab(savedActTab);
      }
    });

    // Star / Bookmark Toggle
    async function toggleStar(srNo, btn) {
      const isStarred = btn.classList.contains('active');
      btn.classList.toggle('active', !isStarred);

      const row = document.getElementById(`row-${srNo}`);
      if (row) row.setAttribute('data-starred', !isStarred ? 'true' : 'false');

      try {
        const res = await fetch('/api/toggle_star', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ sr_no: srNo, starred: !isStarred })
        });
        const data = await res.json();
        if (data.success) {
          document.getElementById('statStarredCount').innerText = data.starred_count;
          document.getElementById('tabStarredCount').innerText = data.starred_count;
          showToast(!isStarred ? 'Added to Starred review' : 'Removed from Starred');
          filterSheetTable();
        }
      } catch (e) {
        showToast('Error updating star', false);
      }
    }

    // Personal Notes Drawer
    let activeNoteSrNo = null;
    let activeNoteScope = 'sheet';

    function openNotesDrawer(srNo, title) {
      activeNoteSrNo = srNo;
      activeNoteScope = 'sheet';
      document.getElementById('drawerProbTitle').innerText = title;
      const row = document.getElementById(`row-${srNo}`);
      const existingNotes = row ? (row.getAttribute('data-notes') || '') : '';
      document.getElementById('notesTextarea').value = existingNotes;
      document.getElementById('drawerOverlay').classList.add('active');
      document.getElementById('notesDrawer').classList.add('active');
    }

    function openCwNotesDrawer(id, title) {
      activeNoteSrNo = id;
      activeNoteScope = 'classwork';
      document.getElementById('drawerProbTitle').innerText = title;
      document.getElementById('notesTextarea').value = '';
      document.getElementById('drawerOverlay').classList.add('active');
      document.getElementById('notesDrawer').classList.add('active');
    }

    function openPlatformNotesDrawer(scope, key, title) {
      activeNoteSrNo = key;
      activeNoteScope = scope;
      document.getElementById('drawerProbTitle').innerText = title;
      const rowId = scope === 'cf' ? `cfq-row-${key}` : `gfgq-row-${key}`;
      const row = document.getElementById(rowId);
      const existingNotes = row ? (row.getAttribute('data-notes') || '') : '';
      document.getElementById('notesTextarea').value = existingNotes;
      document.getElementById('drawerOverlay').classList.add('active');
      document.getElementById('notesDrawer').classList.add('active');
    }

    function closeNotesDrawer() {
      document.getElementById('drawerOverlay').classList.remove('active');
      document.getElementById('notesDrawer').classList.remove('active');
      activeNoteSrNo = null;
    }

    async function saveProblemNotes() {
      if (!activeNoteSrNo) return;
      const notes = document.getElementById('notesTextarea').value.trim();
      try {
        let url = activeNoteScope === 'sheet' ? '/api/save_notes' : '/api/classwork/save_notes';
        let body = activeNoteScope === 'sheet' ? { sr_no: activeNoteSrNo, notes } : { id: activeNoteSrNo, notes };
        if (activeNoteScope === 'cf') {
          url = '/api/cf/queue/save_notes';
          body = { id: activeNoteSrNo, notes };
        } else if (activeNoteScope === 'gfg') {
          url = '/api/gfg/queue/save_notes';
          body = { slug: activeNoteSrNo, notes };
        }
        const res = await fetch(url, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(body)
        });
        const data = await res.json();
        if (data.success) {
          let rowId = activeNoteScope === 'sheet' ? `row-${activeNoteSrNo}` : (activeNoteScope === 'cf' ? `cfq-row-${activeNoteSrNo}` : (activeNoteScope === 'gfg' ? `gfgq-row-${activeNoteSrNo}` : ''));
          if (rowId) {
            const row = document.getElementById(rowId);
            if (row) {
              row.setAttribute('data-notes', notes);
              const noteBtn = row.querySelector('.note-btn');
              if (noteBtn) noteBtn.classList.toggle('has-notes', !!notes);
            }
          }
          showToast('Notes saved successfully');
          closeNotesDrawer();
        }
      } catch (e) {
        showToast('Error saving notes', false);
      }
    }

    // Pick Random Unsolved Problem
    function pickRandomProblem() {
      switchView('sheet');
      const rows = Array.from(document.querySelectorAll('#sheetTableBody tr'))
        .filter(r => r.getAttribute('data-status') === 'remaining');
      
      if (!rows.length) {
        showToast('All problems in the practice sheet are solved');
        return;
      }

      document.querySelectorAll('.highlight-pick').forEach(r => r.classList.remove('highlight-pick'));
      const pickedRow = rows[Math.floor(Math.random() * rows.length)];
      pickedRow.classList.add('highlight-pick');
      pickedRow.scrollIntoView({ behavior: 'smooth', block: 'center' });

      showToast(`Selected: ${pickedRow.querySelector('.prob-link').innerText}`);
    }

    // Interactive Manual Status Toggle with Preserved GitHub Attributes
    async function toggleStatus(srNo, btn) {
      const currentSolved = btn.classList.contains('badge-solved');
      const nextStatus = currentSolved ? 'Remaining' : 'Already solved';

      // Optimistic UI update
      btn.classList.toggle('badge-solved', !currentSolved);
      btn.classList.toggle('badge-remaining', currentSolved);
      btn.classList.remove('badge-notable');
      btn.querySelector('.status-text').innerText = nextStatus;

      const row = document.getElementById(`row-${srNo}`);
      if (row) {
        row.setAttribute('data-status', nextStatus === 'Already solved' ? 'solved' : 'remaining');
        
        const ghCell = row.querySelector('.gh-cell');
        const ghExists = row.getAttribute('data-gh-exists') === 'true';
        const ghUrl = row.getAttribute('data-gh-url');
        const ghFolder = row.getAttribute('data-gh-folder');

        if (nextStatus === 'Already solved') {
          if (ghExists && ghUrl) {
            ghCell.innerHTML = `<a href="${ghUrl}" target="_blank" class="badge badge-gh-inrepo">${ghFolder} ↗</a>`;
            row.setAttribute('data-gh', 'in_repo');
          } else {
            const probLink = row.querySelector('.prob-link');
            const linkHref = probLink ? probLink.href : '';
            const probTitle = row.getAttribute('data-name') || (probLink ? probLink.innerText.replace(' ↗', '') : '');
            const topic = row.getAttribute('data-topic') || '';
            const diff = row.getAttribute('data-difficulty') || '';
            ghCell.innerHTML = `<div style="display: inline-flex; align-items: center; gap: 0.35rem;">
              <span class="badge badge-gh-missing">Missing in GitHub</span>
              <button class="btn-commit-icon" onclick="commitProblemToGithub('${linkHref}', '${probTitle.replace(/'/g, "\\'")}', '${topic}', '${diff}')" title="Push solution template to GitHub">Commit ↗</button>
            </div>`;
            row.setAttribute('data-gh', 'missing');
          }
        } else {
          if (ghExists && ghUrl) {
            ghCell.innerHTML = `<a href="${ghUrl}" target="_blank" class="badge badge-gh-inrepo" style="opacity: 0.65;">${ghFolder} ↗</a>`;
            row.setAttribute('data-gh', 'in_repo');
          } else {
            ghCell.innerHTML = '<span class="badge-gh-none">-</span>';
            row.setAttribute('data-gh', 'none');
          }
        }
      }

      try {
        const res = await fetch('/api/toggle_status', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ sr_no: srNo, status: nextStatus })
        });
        const data = await res.json();
        if (data.success) {
          showToast(`Problem #${srNo} updated to "${nextStatus}"`);
          
          const total = parseInt(document.getElementById('statSheetTotal').innerText);
          const solved = data.solved_count;
          const remaining = data.remaining_count;
          const notAble = data.not_able_count || 0;

          document.getElementById('statSheetSolved').innerText = solved;
          document.getElementById('statSheetSolvedSub').innerText = `${(solved / total * 100).toFixed(1)}% Completed`;
          document.getElementById('statProgressLabel').innerText = `${(solved / total * 100).toFixed(1)}% Solved`;

          document.getElementById('tabSolvedCount').innerText = solved;
          document.getElementById('tabRemainingCount').innerText = remaining;
          document.getElementById('tabNotAbleCount').innerText = notAble;

          recountGhStats();
          filterSheetTable();
        }
      } catch (e) {
        showToast('Error updating status', false);
      }
    }

    function recountGhStats() {
      const rows = document.querySelectorAll('#sheetTableBody tr');
      let inRepo = 0, missing = 0, notAble = 0;
      rows.forEach(r => {
        const status = r.getAttribute('data-status');
        const gh = r.getAttribute('data-gh');
        if (status === 'solved') {
          if (gh === 'in_repo') inRepo++;
          if (gh === 'missing') missing++;
        } else if (status === 'not_able') {
          notAble++;
        }
      });
      document.getElementById('statSheetGhSynced').innerText = inRepo;
      document.getElementById('statSheetGhMissing').innerText = missing;
      document.getElementById('statSheetNotAble').innerText = notAble;
      document.getElementById('tabGhInRepoCount').innerText = inRepo;
      document.getElementById('tabGhMissingCount').innerText = missing;
      document.getElementById('tabNotAbleCount').innerText = notAble;
      document.getElementById('legendInRepoCount').innerText = inRepo;
      document.getElementById('legendMissingCount').innerText = missing;
      document.getElementById('legendNotAbleCount').innerText = notAble;

      const total = parseInt(document.getElementById('statSheetTotal').innerText);
      const solved = inRepo + missing;
      const remaining = total - solved - notAble;

      document.getElementById('segInRepo').style.width = `${(inRepo / total * 100).toFixed(1)}%`;
      document.getElementById('segMissing').style.width = `${(missing / total * 100).toFixed(1)}%`;
      document.getElementById('segNotAble').style.width = `${(notAble / total * 100).toFixed(1)}%`;
      document.getElementById('segRemaining').style.width = `${(remaining / total * 100).toFixed(1)}%`;
      document.getElementById('legendRemainingCount').innerText = remaining;
    }

    // Keyboard shortcut '/' to search
    window.addEventListener('keydown', (e) => {
      if (e.key === '/' && document.activeElement.tagName !== 'INPUT' && document.activeElement.tagName !== 'TEXTAREA') {
        e.preventDefault();
        const sheetSec = document.getElementById('sectionSheet');
        const cwSec = document.getElementById('sectionClasswork');
        let activeSearch = document.getElementById('allSearch');
        if (sheetSec.style.display !== 'none') activeSearch = document.getElementById('sheetSearch');
        else if (cwSec.style.display !== 'none') activeSearch = document.getElementById('cwSearch');
        activeSearch.focus();
      } else if (e.key === 'Escape') {
        if (document.getElementById('notesDrawer').classList.contains('active')) {
          closeNotesDrawer();
        } else if (document.getElementById('stuckModal').classList.contains('active')) {
          closeStuckModal();
        } else if (document.getElementById('descModal').classList.contains('active')) {
          closeDescModal();
        } else {
          document.getElementById('sheetSearch').value = '';
          document.getElementById('cwSearch').value = '';
          document.getElementById('allSearch').value = '';
          filterSheetTable();
          filterCwTable();
          filterAllTable();
        }
      }
    });

    function quickFilterTopic(topic) {
      switchView('sheet');
      document.getElementById('sheetTopicSelect').value = topic;
      setSheetTopic(topic);
    }

    // Table Sorting
    let sortOrders = {};
    function sortTable(tableId, colIdx, type) {
      const table = document.getElementById(tableId);
      const tbody = table.querySelector('tbody');
      const rows = Array.from(tbody.querySelectorAll('tr'));
      const key = `${tableId}-${colIdx}`;
      sortOrders[key] = !sortOrders[key];
      const asc = sortOrders[key];

      rows.sort((a, b) => {
        let valA = a.children[colIdx].innerText.trim();
        let valB = b.children[colIdx].innerText.trim();

        if (type === 'int') {
          return asc ? parseInt(valA) - parseInt(valB) : parseInt(valB) - parseInt(valA);
        }
        return asc ? valA.localeCompare(valB) : valB.localeCompare(valA);
      });

      rows.forEach(r => tbody.appendChild(r));
      showToast(`Sorted column ${asc ? 'Ascending' : 'Descending'}`);
    }

    // ================= SHEET FILTERS =================
    let sheetStatus = 'all';
    let sheetGh = 'all';
    let sheetDiff = 'all';
    let sheetTopic = 'all';

    function setSheetStatus(val, el) {
      sheetStatus = val;
      document.querySelectorAll('[data-filter="status"]').forEach(t => t.classList.remove('active'));
      el.classList.add('active');
      filterSheetTable();
    }

    function setSheetGh(val, el) {
      sheetGh = val;
      document.querySelectorAll('[data-filter="gh"]').forEach(t => t.classList.remove('active'));
      el.classList.add('active');
      filterSheetTable();
    }

    function setSheetDiff(val, el) {
      sheetDiff = val;
      document.querySelectorAll('[data-filter="difficulty"]').forEach(t => t.classList.remove('active'));
      el.classList.add('active');
      filterSheetTable();
    }

    function setSheetTopic(val) {
      sheetTopic = val;
      filterSheetTable();
    }

    function updateActiveChips() {
      const chipsEl = document.getElementById('sheetActiveChips');
      chipsEl.innerHTML = '';
      if (sheetStatus !== 'all') chipsEl.innerHTML += `<span class="chip" onclick="setSheetStatus('all', document.querySelector('[data-filter=\\'status\\'][data-value=\\'all\\']'))">Status: ${sheetStatus} ✕</span>`;
      if (sheetGh !== 'all') chipsEl.innerHTML += `<span class="chip" onclick="setSheetGh('all', document.querySelector('[data-filter=\\'gh\\'][data-value=\\'all\\']'))">GitHub: ${sheetGh} ✕</span>`;
      if (sheetDiff !== 'all') chipsEl.innerHTML += `<span class="chip" onclick="setSheetDiff('all', document.querySelector('[data-filter=\\'difficulty\\'][data-value=\\'all\\']'))">Diff: ${sheetDiff} ✕</span>`;
      if (sheetTopic !== 'all') chipsEl.innerHTML += `<span class="chip" onclick="quickFilterTopic('all')">Topic: ${sheetTopic} ✕</span>`;
    }

    function filterSheetTable() {
      const q = document.getElementById('sheetSearch').value.toLowerCase().trim();
      const rows = document.querySelectorAll('#sheetTableBody tr');
      let visible = 0;

      rows.forEach(r => {
        const rowStatus = r.getAttribute('data-status');
        const rowStarred = r.getAttribute('data-starred');
        const rowGh = r.getAttribute('data-gh');
        const rowDiff = r.getAttribute('data-difficulty');
        const rowTopic = r.getAttribute('data-topic');
        const rowName = r.getAttribute('data-name');

        let matchesStatus = true;
        if (sheetStatus === 'starred') {
          matchesStatus = (rowStarred === 'true');
        } else if (sheetStatus === 'not_able') {
          matchesStatus = (rowStatus === 'not_able');
        } else if (sheetStatus !== 'all') {
          matchesStatus = (rowStatus === sheetStatus);
        }

        const matchesGh = (sheetGh === 'all') || (rowGh === sheetGh);
        const matchesDiff = (sheetDiff === 'all') || (rowDiff === sheetDiff);
        const matchesTopic = (sheetTopic === 'all') || (rowTopic === sheetTopic);
        const matchesQuery = !q || rowName.includes(q) || rowTopic.includes(q);

        if (matchesStatus && matchesGh && matchesDiff && matchesTopic && matchesQuery) {
          r.style.display = '';
          visible++;
        } else {
          r.style.display = 'none';
        }
      });

      document.getElementById('sheetVisibleCount').innerText = visible;
      document.getElementById('sheetNoResults').style.display = visible === 0 ? 'block' : 'none';
      updateActiveChips();
    }

    function resetSheetFilters() {
      sheetStatus = 'all';
      sheetGh = 'all';
      sheetDiff = 'all';
      sheetTopic = 'all';
      document.getElementById('sheetSearch').value = '';
      document.getElementById('sheetTopicSelect').value = 'all';

      document.querySelectorAll('[data-filter]').forEach(t => {
        t.classList.toggle('active', t.getAttribute('data-value') === 'all');
      });
      filterSheetTable();
    }

    // ================= ALL SOLVED FILTERS =================
    let allDiff = 'all';
    let allOrigin = 'all';
    let allGh = 'all';
    let allLang = 'all';
    let allTopic = 'all';

    function setAllDiffFilter(val, el) {
      allDiff = val;
      document.querySelectorAll('[data-all-filter="diff"]').forEach(t => t.classList.remove('active'));
      el.classList.add('active');
      filterAllTable();
    }

    function setAllOriginFilter(val, el) {
      allOrigin = val;
      document.querySelectorAll('[data-all-filter="origin"]').forEach(t => t.classList.remove('active'));
      el.classList.add('active');
      filterAllTable();
    }

    function setAllGhFilter(val, el) {
      allGh = val;
      document.querySelectorAll('[data-all-filter="gh"]').forEach(t => t.classList.remove('active'));
      el.classList.add('active');
      filterAllTable();
    }

    function setAllLangFilter(val, el) {
      allLang = val;
      document.querySelectorAll('[data-all-filter="lang"]').forEach(t => t.classList.remove('active'));
      if (el) el.classList.add('active');
      filterAllTable();
    }

    function setAllTopicPill(val, el) {
      allTopic = val;
      document.querySelectorAll('.topic-pill').forEach(p => p.classList.remove('active'));
      if (el) el.classList.add('active');
      document.getElementById('allTopicSelect').value = val;
      filterAllTable();
    }

    function setAllTopicFromSelect(val) {
      allTopic = val;
      document.querySelectorAll('.topic-pill').forEach(p => {
        p.classList.toggle('active', p.getAttribute('data-all-topic') === val);
      });
      filterAllTable();
    }

    function quickFilterAllTopic(topic) {
      switchView('all_solved');
      allTopic = topic.toLowerCase();
      document.querySelectorAll('.topic-pill').forEach(p => {
        p.classList.toggle('active', p.getAttribute('data-all-topic') === allTopic);
      });
      const select = document.getElementById('allTopicSelect');
      if (select) select.value = allTopic;
      filterAllTable();
      const el = document.getElementById('sectionAllSolved');
      if (el) el.scrollIntoView({ behavior: 'smooth' });
    }

    function updateAllActiveChips() {
      const chipsEl = document.getElementById('allActiveChips');
      chipsEl.innerHTML = '';
      if (allDiff !== 'all') chipsEl.innerHTML += `<span class="chip" onclick="setAllDiffFilter('all', document.querySelector('[data-all-filter=\\'diff\\'][data-value=\\'all\\']'))">Level: ${allDiff.toUpperCase()} ✕</span>`;
      if (allOrigin !== 'all') chipsEl.innerHTML += `<span class="chip" onclick="setAllOriginFilter('all', document.querySelector('[data-all-filter=\\'origin\\'][data-value=\\'all\\']'))">Sheet: ${allOrigin === 'in_sheet' ? 'In Sheet' : 'Extra Solved'} ✕</span>`;
      if (allGh !== 'all') chipsEl.innerHTML += `<span class="chip" onclick="setAllGhFilter('all', document.querySelector('[data-all-filter=\\'gh\\'][data-value=\\'all\\']'))">GitHub: ${allGh === 'missing' ? 'Missing' : 'In Repo'} ✕</span>`;
      if (allLang !== 'all') chipsEl.innerHTML += `<span class="chip" onclick="setAllLangFilter('all', document.querySelector('[data-all-filter=\\'lang\\'][data-value=\\'all\\']'))">Lang: ${allLang.toUpperCase()} ✕</span>`;
      if (allTopic !== 'all') chipsEl.innerHTML += `<span class="chip" onclick="setAllTopicPill('all', document.querySelector('[data-all-topic=\\'all\\']'))">Topic: ${allTopic} ✕</span>`;
    }

    function filterAllTable() {
      const q = document.getElementById('allSearch').value.toLowerCase().trim();
      const rows = document.querySelectorAll('#allTableBody tr');
      let visible = 0;

      rows.forEach(r => {
        const rowGh = r.getAttribute('data-gh');
        const rowDiff = r.getAttribute('data-difficulty');
        const rowTopic = r.getAttribute('data-topic');
        const rowLang = r.getAttribute('data-lang');
        const rowOrigin = r.getAttribute('data-origin');
        const rowName = r.getAttribute('data-name');

        const matchesGh = (allGh === 'all') || (rowGh === allGh);
        const matchesDiff = (allDiff === 'all') || (rowDiff === allDiff);
        const matchesOrigin = (allOrigin === 'all') || (rowOrigin === allOrigin);
        const matchesLang = (allLang === 'all') || (rowLang === allLang);
        const matchesTopic = (allTopic === 'all') || (rowTopic === allTopic);
        const matchesQuery = !q || rowName.includes(q) || rowTopic.includes(q) || rowLang.includes(q) || rowDiff.includes(q);

        if (matchesGh && matchesDiff && matchesOrigin && matchesLang && matchesTopic && matchesQuery) {
          r.style.display = '';
          visible++;
        } else {
          r.style.display = 'none';
        }
      });

      document.getElementById('allVisibleCount').innerText = visible;
      document.getElementById('allNoResults').style.display = visible === 0 ? 'block' : 'none';
      updateAllActiveChips();
    }

    function resetAllSolvedFilters() {
      allDiff = 'all';
      allOrigin = 'all';
      allGh = 'all';
      allLang = 'all';
      allTopic = 'all';

      document.getElementById('allSearch').value = '';
      document.getElementById('allTopicSelect').value = 'all';
      document.getElementById('allSortSelect').value = 'default';

      document.querySelectorAll('[data-all-filter]').forEach(t => {
        t.classList.toggle('active', t.getAttribute('data-value') === 'all');
      });
      document.querySelectorAll('.topic-pill').forEach(p => {
        p.classList.toggle('active', p.getAttribute('data-all-topic') === 'all');
      });

      filterAllTable();
      showToast('Filters reset');
    }

    function handleAllSort(criterion) {
      const tbody = document.getElementById('allTableBody');
      const rows = Array.from(tbody.querySelectorAll('tr'));

      rows.sort((a, b) => {
        const nameA = a.getAttribute('data-name') || '';
        const nameB = b.getAttribute('data-name') || '';
        const diffMap = { 'easy': 1, 'medium': 2, 'hard': 3 };
        const diffA = diffMap[a.getAttribute('data-difficulty')] || 2;
        const diffB = diffMap[b.getAttribute('data-difficulty')] || 2;
        const ghA = a.getAttribute('data-gh') || '';
        const ghB = b.getAttribute('data-gh') || '';
        const timeA = a.getAttribute('data-time') || '';
        const timeB = b.getAttribute('data-time') || '';

        switch (criterion) {
          case 'name_asc': return nameA.localeCompare(nameB);
          case 'name_desc': return nameB.localeCompare(nameA);
          case 'diff_easy': return diffA - diffB;
          case 'diff_hard': return diffB - diffA;
          case 'gh_missing': return (ghA === 'missing' ? -1 : 1) - (ghB === 'missing' ? -1 : 1);
          case 'gh_synced': return (ghA === 'in_repo' ? -1 : 1) - (ghB === 'in_repo' ? -1 : 1);
          case 'time_newest': return timeB.localeCompare(timeA);
          default: return parseInt(a.children[0].innerText) - parseInt(b.children[0].innerText);
        }
      });

      rows.forEach(r => tbody.appendChild(r));
    }

    async function addProblemToSheet(name, link, topic, diff, btn) {
      btn.disabled = true;
      btn.innerText = 'Adding...';
      try {
        const res = await fetch('/api/add_to_sheet', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ name, link, topic, difficulty: diff })
        });
        const data = await res.json();
        if (data.success) {
          btn.outerHTML = '<span class="badge-insheet">In Sheet</span>';
          showToast(`Added "${name}" to Practice Sheet`);
          const countEl = document.getElementById('totalSheetCount');
          if (countEl) countEl.innerText = data.total_problems;
        } else {
          showToast(data.error || 'Failed to add', false);
          btn.disabled = false;
          btn.innerText = 'Add to Sheet';
        }
      } catch (err) {
        showToast('Error: ' + err, false);
        btn.disabled = false;
        btn.innerText = 'Add to Sheet';
      }
    }

    // ================= SYNC ACTIONS =================
    async function syncGithub() {
      const btn = document.getElementById('ghSyncBtn');
      btn.innerText = 'Syncing...';
      btn.disabled = true;
      try {
        const res = await fetch('/api/sync_github', { method: 'POST' });
        const data = await res.json();
        if (data.success) {
          showToast(`GitHub synchronized (${data.count} solutions found)`);
          setTimeout(() => location.reload(), 800);
        } else {
          showToast('GitHub sync error: ' + (data.error || 'Failed'), false);
        }
      } catch (err) {
        showToast('Network error: ' + err, false);
      } finally {
        btn.innerText = 'Sync GitHub';
        btn.disabled = false;
      }
    }

    async function resyncLeetCode() {
      const btn = document.getElementById('resyncBtn');
      btn.innerText = 'Syncing...';
      btn.disabled = true;
      try {
        const res = await fetch('/api/resync', { method: 'POST' });
        const data = await res.json();
        if (data.success) {
          showToast(`LeetCode synchronized (${data.solved} solved questions)`);
          setTimeout(() => location.reload(), 800);
        } else if (data.needs_auth) {
          showToast(data.error || 'LeetCode session cookies required for automated sync', false);
          openProfileSettingsModal();
        } else {
          showToast('LeetCode sync error: ' + (data.error || 'Failed'), false);
        }
      } catch (err) {
        showToast('Network error: ' + err, false);
      } finally {
        btn.innerText = 'Sync LeetCode';
        btn.disabled = false;
      }
    }

    async function uploadFile() {
      const input = document.getElementById('fileInput');
      if (!input.files || !input.files[0]) return;

      const file = input.files[0];
      const formData = new FormData();
      formData.append('file', file);

      const statusEl = document.getElementById('uploadStatus');
      statusEl.innerText = 'Uploading and verifying questions...';
      statusEl.style.color = 'var(--primary)';

      try {
        const res = await fetch('/api/upload', { method: 'POST', body: formData });
        const data = await res.json();
        if (data.success) {
          showToast(`Added ${data.added} questions (${data.duplicates} duplicates skipped)`);
          statusEl.innerText = `Success: ${data.added} added. Reloading view...`;
          setTimeout(() => location.reload(), 800);
        } else {
          statusEl.innerText = data.error || 'Upload failed';
          statusEl.style.color = 'var(--danger)';
        }
      } catch (err) {
        statusEl.innerText = 'Upload error: ' + err;
        statusEl.style.color = 'var(--danger)';
      }
    }

    // ================= PROFILE SWITCHER =================
    function toggleProfileMenu(e) {
      if (e) e.stopPropagation();
      const menu = document.getElementById('profileDropdownMenu');
      if (menu) menu.classList.toggle('active');
    }

    window.addEventListener('click', () => {
      const menu = document.getElementById('profileDropdownMenu');
      if (menu) menu.classList.remove('active');
    });

    async function selectProfile(profileId) {
      try {
        const res = await fetch('/api/profiles/switch', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ profile_id: profileId })
        });
        const data = await res.json();
        if (data.success) {
          showToast(`Switched profile to ${data.profile.name}`);
          setTimeout(() => location.reload(), 400);
        } else {
          showToast(data.error || 'Failed to switch profile', false);
        }
      } catch (err) {
        showToast('Error switching profile: ' + err, false);
      }
    }

    function openNewProfileModal() {
      const menu = document.getElementById('profileDropdownMenu');
      if (menu) menu.classList.remove('active');
      document.getElementById('newProfileModal').classList.add('active');
    }

    function closeNewProfileModal(e) {
      if (e && e.target !== e.currentTarget) return;
      document.getElementById('newProfileModal').classList.remove('active');
    }

    function toggleNewProfAuth() {
      const sec = document.getElementById('newProfAuthSection');
      const txt = document.getElementById('newProfAuthToggleText');
      if (!sec) return;
      const isHidden = sec.style.display === 'none' || sec.style.display === '';
      sec.style.display = isHidden ? 'block' : 'none';
      if (txt) txt.innerHTML = isHidden ? '&#9662; Hide Optional Credentials' : '&#9656; Optional: Add Auto-Sync Credentials Now';
    }

    async function submitNewProfile() {
      const name = document.getElementById('newProfName').value.trim();
      const email = document.getElementById('newProfEmail')?.value.trim() || '';
      const pin = document.getElementById('newProfPin')?.value.trim() || '';
      const leetcode = document.getElementById('newProfLeetcode').value.trim();
      const github = document.getElementById('newProfGithub').value.trim();
      const cfHandle = document.getElementById('newProfCfHandle')?.value.trim() || '';
      const cfRepo = document.getElementById('newProfCfRepo')?.value.trim() || '';
      const gfgHandle = document.getElementById('newProfGfgHandle')?.value.trim() || '';
      const gfgRepo = document.getElementById('newProfGfgRepo')?.value.trim() || '';
      const defLang = document.getElementById('newProfLang')?.value || 'java';
      const sess = document.getElementById('newProfLeetcodeSession')?.value.trim() || '';
      const csrf = document.getElementById('newProfLeetcodeCsrf')?.value.trim() || '';
      const ghToken = document.getElementById('newProfGithubToken')?.value.trim() || '';

      if (!name || (!leetcode && !cfHandle && !gfgHandle)) {
        showToast('Please enter your display name and at least one platform username', false);
        return;
      }

      const payload = {
        name: name,
        email: email,
        profile_pin: pin,
        leetcode_user: leetcode,
        github_repo: github,
        codeforces_handle: cfHandle,
        cf_github_repo: cfRepo,
        gfg_handle: gfgHandle,
        gfg_github_repo: gfgRepo,
        default_language: defLang
      };
      if (sess) payload.leetcode_session = sess;
      if (csrf) payload.leetcode_csrf = csrf;
      if (ghToken) payload.github_token = ghToken;

      try {
        const res = await fetch('/api/profiles/create', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(payload)
        });
        const data = await res.json();
        if (data.success) {
          showToast(`Profile created! Welcome, ${data.profile.name}`);
          setTimeout(() => location.reload(), 500);
        } else {
          showToast(data.error || 'Failed to create profile', false);
        }
      } catch (err) {
        showToast('Error creating profile: ' + err, false);
      }
    }

    // ================= PROFILE SETTINGS, GMAIL & ACCOUNT MANAGEMENT =================
    function switchProfileModalTab(tab) {
      const tabs = ['identity', 'linked', 'danger'];
      tabs.forEach(t => {
        const el = document.getElementById('profTab' + t.charAt(0).toUpperCase() + t.slice(1));
        const btn = document.getElementById('profTabBtn' + t.charAt(0).toUpperCase() + t.slice(1));
        if (el) el.style.display = (t === tab) ? 'block' : 'none';
        if (btn) btn.classList.toggle('active', t === tab);
      });
    }

    function openProfileSettingsModal(defaultTab = 'identity') {
      const menu = document.getElementById('profileDropdownMenu');
      if (menu) menu.classList.remove('active');
      switchProfileModalTab(defaultTab);
      document.getElementById('profileSettingsModal').classList.add('active');
      loadProfileSettingsData();
    }

    function closeProfileSettingsModal(e) {
      if (e && e.target !== e.currentTarget) return;
      document.getElementById('profileSettingsModal').classList.remove('active');
    }

    async function loadProfileSettingsData() {
      try {
        const res = await fetch('/api/profile');
        const data = await res.json();
        if (data.success && data.profile) {
          const p = data.profile;
          const setVal = (id, val) => { const el = document.getElementById(id); if (el) el.value = val || ''; };
          setVal('profSettingName', p.name);
          setVal('profSettingBio', p.bio);
          setVal('profSettingEmail', p.email);
          setVal('profSettingLeetcode', p.leetcode_user);
          setVal('profSettingGithub', p.github_repo);
          setVal('profSettingCfHandle', p.codeforces_handle);
          setVal('profSettingCfRepo', p.cf_github_repo);
          setVal('profSettingGfgHandle', p.gfg_handle);
          setVal('profSettingGfgRepo', p.gfg_github_repo);
          setVal('profSettingDefaultLang', p.default_language || 'java');

          const gmailBadge = document.getElementById('profGmailBadge');
          const unlinkBtn = document.getElementById('btnUnlinkGmail');
          if (gmailBadge) {
            if (p.email) {
              gmailBadge.innerText = p.google_linked ? 'Google Verified' : 'Gmail Linked';
              gmailBadge.className = 'badge badge-solved';
              if (unlinkBtn) unlinkBtn.style.display = 'inline-flex';
            } else {
              gmailBadge.innerText = 'Not Linked';
              gmailBadge.className = 'badge badge-remaining';
              if (unlinkBtn) unlinkBtn.style.display = 'none';
            }
          }

          const pinTxt = document.getElementById('profPinStatusText');
          if (pinTxt) {
            pinTxt.innerText = p.has_pin ? 'Recovery Passcode is active (enter new to change)' : 'No Recovery Passcode set yet';
            pinTxt.style.color = p.has_pin ? 'var(--success)' : 'var(--text-dim)';
          }

          // Danger zone visibility for system vs custom profiles
          const sysNote = document.getElementById('profSystemDeleteNote');
          const custCtrl = document.getElementById('profCustomDeleteControls');
          const delPinInp = document.getElementById('profDeletePinInput');
          if (p.is_system) {
            if (sysNote) sysNote.style.display = 'block';
            if (custCtrl) custCtrl.style.display = 'none';
          } else {
            if (sysNote) sysNote.style.display = 'none';
            if (custCtrl) custCtrl.style.display = 'block';
            if (delPinInp) delPinInp.style.display = p.has_pin ? 'block' : 'none';
          }

          const lcBadge = document.getElementById('profLeetcodeBadge');
          if (lcBadge) {
            if (p.has_leetcode) {
              lcBadge.innerText = 'Connected';
              lcBadge.className = 'badge badge-solved';
            } else {
              lcBadge.innerText = 'Manual Mode';
              lcBadge.className = 'badge badge-remaining';
            }
          }

          const ghBadge = document.getElementById('profGithubBadge');
          if (ghBadge) {
            if (p.has_github) {
              ghBadge.innerText = 'Token Configured';
              ghBadge.className = 'badge badge-solved';
            } else {
              ghBadge.innerText = 'Read-Only';
              ghBadge.className = 'badge badge-remaining';
            }
          }

          const lcFeedback = document.getElementById('testLeetcodeFeedback');
          if (lcFeedback) {
            lcFeedback.innerText = p.has_leetcode ? (p.masked_leetcode_session ? 'Active: ' + p.masked_leetcode_session : 'Configured') : 'Not set (Manual toggle mode)';
            lcFeedback.style.color = p.has_leetcode ? 'var(--success)' : 'var(--text-dim)';
          }
          
          const ghFeedback = document.getElementById('testGithubFeedback');
          if (ghFeedback) {
            ghFeedback.innerText = p.has_github ? (p.masked_github_token ? 'Active: ' + p.masked_github_token : 'Configured') : 'Not set (Public read-only)';
            ghFeedback.style.color = p.has_github ? 'var(--success)' : 'var(--text-dim)';
          }
        }
      } catch (err) {
        console.error('Error loading profile settings:', err);
      }
    }

    async function saveProfileSettings() {
      const name = document.getElementById('profSettingName')?.value.trim() || '';
      const bio = document.getElementById('profSettingBio')?.value.trim() || '';
      const email = document.getElementById('profSettingEmail')?.value.trim() || '';
      const pin = document.getElementById('profSettingPin')?.value.trim() || '';
      const leetcode = document.getElementById('profSettingLeetcode')?.value.trim() || '';
      const github = document.getElementById('profSettingGithub')?.value.trim() || '';
      const cfHandle = document.getElementById('profSettingCfHandle')?.value.trim() || '';
      const cfRepo = document.getElementById('profSettingCfRepo')?.value.trim() || '';
      const gfgHandle = document.getElementById('profSettingGfgHandle')?.value.trim() || '';
      const gfgRepo = document.getElementById('profSettingGfgRepo')?.value.trim() || '';
      const defLang = document.getElementById('profSettingDefaultLang')?.value || 'java';
      const sess = document.getElementById('profSettingLeetcodeSession')?.value.trim() || '';
      const csrf = document.getElementById('profSettingLeetcodeCsrf')?.value.trim() || '';
      const ghToken = document.getElementById('profSettingGithubToken')?.value.trim() || '';

      if (!name) {
        showToast('Display Name is required', false);
        return;
      }

      const payload = {
        name: name,
        bio: bio,
        email: email,
        leetcode_user: leetcode,
        github_repo: github,
        codeforces_handle: cfHandle,
        cf_github_repo: cfRepo,
        gfg_handle: gfgHandle,
        gfg_github_repo: gfgRepo,
        default_language: defLang
      };
      if (pin) payload.profile_pin = pin;
      if (sess) payload.leetcode_session = sess;
      if (csrf) payload.leetcode_csrf = csrf;
      if (ghToken) payload.github_token = ghToken;

      try {
        const res = await fetch('/api/profile/update', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(payload)
        });
        const data = await res.json();
        if (data.success) {
          showToast('Account settings updated successfully');
          closeProfileSettingsModal();
          setTimeout(() => location.reload(), 400);
        } else {
          showToast(data.error || 'Failed to update profile', false);
        }
      } catch (err) {
        showToast('Error updating profile: ' + err, false);
      }
    }

    async function unlinkGmail() {
      if (!confirm('Unlink your Gmail address from this profile?')) return;
      try {
        const res = await fetch('/api/profile/unlink_gmail', { method: 'POST' });
        const data = await res.json();
        if (data.success) {
          showToast('Gmail unlinked');
          loadProfileSettingsData();
        }
      } catch (e) { showToast('Error unlinking Gmail', false); }
    }

    async function logoutToGuest() {
      try {
        const res = await fetch('/api/profile/logout', { method: 'POST' });
        const data = await res.json();
        if (data.success) {
          showToast('Signed out to Guest mode');
          setTimeout(() => location.reload(), 350);
        }
      } catch (e) { showToast('Error signing out', false); }
    }

    async function resetMyProgress() {
      if (!confirm('Reset ALL solved statuses, notes, stars, and practice queues to zero? Your profile and repos will remain intact.')) return;
      try {
        const res = await fetch('/api/profile/reset_progress', { method: 'POST' });
        const data = await res.json();
        if (data.success) {
          showToast('Practice progress reset cleanly');
          setTimeout(() => location.reload(), 500);
        } else {
          showToast(data.error || 'Reset failed', false);
        }
      } catch (e) { showToast('Error resetting progress', false); }
    }

    async function deleteMyProfile() {
      const conf = document.getElementById('profDeleteConfirmInput')?.value.trim() || '';
      const pin = document.getElementById('profDeletePinInput')?.value.trim() || '';
      if (conf.toUpperCase() !== 'DELETE') {
        showToast('Type DELETE in the confirmation box first', false);
        return;
      }
      try {
        const res = await fetch('/api/profile/delete', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ confirm: conf, pin })
        });
        const data = await res.json();
        if (data.success) {
          showToast('Profile permanently deleted');
          setTimeout(() => location.reload(), 500);
        } else {
          showToast(data.error || 'Could not delete profile', false);
        }
      } catch (e) { showToast('Network error deleting profile', false); }
    }

    function openRestoreProfileModal() {
      const menu = document.getElementById('profileDropdownMenu');
      if (menu) menu.classList.remove('active');
      document.getElementById('restoreProfileModal')?.classList.add('active');
      const fb = document.getElementById('restoreProfFeedback');
      if (fb) fb.innerText = '';
    }

    function closeRestoreProfileModal(e) {
      if (e && e.target !== e.currentTarget) return;
      document.getElementById('restoreProfileModal')?.classList.remove('active');
    }

    async function submitRestoreProfile() {
      const email = document.getElementById('restoreProfEmail')?.value.trim() || '';
      const pin = document.getElementById('restoreProfPin')?.value.trim() || '';
      const fb = document.getElementById('restoreProfFeedback');
      if (!email || !pin) {
        if (fb) fb.innerText = 'Enter your linked Gmail and Recovery Passcode';
        return;
      }
      try {
        const res = await fetch('/api/profiles/restore', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ email, pin })
        });
        const data = await res.json();
        if (data.success) {
          showToast(`Welcome back, ${data.profile.name}!`);
          closeRestoreProfileModal();
          setTimeout(() => location.reload(), 400);
        } else {
          if (fb) fb.innerText = data.error || 'Invalid Gmail or passcode';
          showToast(data.error || 'Restore failed', false);
        }
      } catch (e) {
        if (fb) fb.innerText = 'Network error';
      }
    }

    async function testLeetCodeCreds() {
      const fb = document.getElementById('testLeetcodeFeedback');
      const sess = document.getElementById('profSettingLeetcodeSession')?.value.trim() || '';
      const csrf = document.getElementById('profSettingLeetcodeCsrf')?.value.trim() || '';
      if (fb) {
        fb.innerText = 'Testing connection...';
        fb.style.color = 'var(--text-muted)';
      }

      try {
        const res = await fetch('/api/profile/test_leetcode', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ leetcode_session: sess, leetcode_csrf: csrf })
        });
        const data = await res.json();
        if (fb) {
          if (data.success) {
            fb.innerText = 'Connected & Verified';
            fb.style.color = 'var(--success)';
            showToast('LeetCode cookies verified successfully!');
          } else {
            fb.innerText = data.error || 'Verification failed';
            fb.style.color = 'var(--danger)';
            showToast('LeetCode verification failed: ' + (data.error || 'Check cookies'), false);
          }
        }
      } catch (err) {
        if (fb) {
          fb.innerText = 'Network error';
          fb.style.color = 'var(--danger)';
        }
      }
    }

    async function testGitHubToken() {
      const fb = document.getElementById('testGithubFeedback');
      const token = document.getElementById('profSettingGithubToken')?.value.trim() || '';
      if (fb) {
        fb.innerText = 'Verifying token...';
        fb.style.color = 'var(--text-muted)';
      }

      try {
        const res = await fetch('/api/profile/test_github', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ github_token: token })
        });
        const data = await res.json();
        if (fb) {
          if (data.success) {
            fb.innerText = `@${data.username} verified`;
            fb.style.color = 'var(--success)';
            showToast(`GitHub token verified: @${data.username}`);
          } else {
            fb.innerText = data.error || 'Invalid token';
            fb.style.color = 'var(--danger)';
            showToast(data.error || 'Invalid GitHub token', false);
          }
        }
      } catch (err) {
        if (fb) {
          fb.innerText = 'Network error';
          fb.style.color = 'var(--danger)';
        }
      }
    }

    // ================= ADMIN CONTROLS =================
    function openAdminUnlockModal() {
      const menu = document.getElementById('profileDropdownMenu');
      if (menu) menu.classList.remove('active');
      const modal = document.getElementById('adminUnlockModal');
      if (modal) modal.classList.add('active');
      const pin = document.getElementById('adminPinInput');
      if (pin) {
        pin.value = '';
        setTimeout(() => pin.focus(), 100);
      }
      const fb = document.getElementById('adminUnlockFeedback');
      if (fb) fb.innerText = '';
    }

    function closeAdminUnlockModal(e) {
      if (e && e.target !== e.currentTarget) return;
      const modal = document.getElementById('adminUnlockModal');
      if (modal) modal.classList.remove('active');
    }

    async function submitAdminLogin() {
      const pin = document.getElementById('adminPinInput')?.value.trim();
      const fb = document.getElementById('adminUnlockFeedback');
      if (!pin) {
        if (fb) fb.innerText = 'Please enter the Admin PIN';
        return;
      }
      try {
        const res = await fetch('/api/admin/login', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ pin: pin })
        });
        const data = await res.json();
        if (data.success) {
          showToast('Admin access verified! Welcome Tamanna');
          closeAdminUnlockModal();
          setTimeout(() => location.reload(), 400);
        } else {
          if (fb) fb.innerText = data.error || 'Invalid PIN';
          showToast(data.error || 'Invalid Admin PIN', false);
        }
      } catch (err) {
        if (fb) fb.innerText = 'Login error';
        showToast('Error verifying PIN: ' + err, false);
      }
    }

    function openAdminDirectoryModal() {
      const menu = document.getElementById('profileDropdownMenu');
      if (menu) menu.classList.remove('active');
      const modal = document.getElementById('adminDirectoryModal');
      if (modal) modal.classList.add('active');
    }

    function closeAdminDirectoryModal(e) {
      if (e && e.target !== e.currentTarget) return;
      const modal = document.getElementById('adminDirectoryModal');
      if (modal) modal.classList.remove('active');
    }

    async function adminSwitchToUser(pid) {
      try {
        const res = await fetch('/api/profiles/switch', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ profile_id: pid })
        });
        const data = await res.json();
        if (data.success) {
          showToast(`Switched to profile: ${data.profile.name}`);
          setTimeout(() => location.reload(), 300);
        } else {
          showToast(data.error || 'Failed to switch profile', false);
        }
      } catch (err) {
        showToast('Error switching profile: ' + err, false);
      }
    }

    async function adminDeleteUser(pid, name) {
      if (!confirm(`Are you sure you want to permanently delete profile "${name}"? This will delete their personal progress sheet.`)) {
        return;
      }
      try {
        const res = await fetch('/api/admin/delete_user', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ profile_id: pid })
        });
        const data = await res.json();
        if (data.success) {
          showToast(`Profile "${name}" removed`);
          setTimeout(() => location.reload(), 400);
        } else {
          showToast(data.error || 'Failed to delete profile', false);
        }
      } catch (err) {
        showToast('Error deleting profile: ' + err, false);
      }
    }

    async function lockAdminMode() {
      try {
        const res = await fetch('/api/admin/logout', { method: 'POST' });
        const data = await res.json();
        if (data.success) {
          showToast('Admin mode locked. Returning to guest view.');
          setTimeout(() => location.reload(), 400);
        }
      } catch (err) {
        showToast('Error locking admin: ' + err, false);
      }
    }

    function openAutoSyncModal() {
      document.getElementById('autoSyncModal').classList.add('active');
      fetchSyncSettings();
    }

    function closeAutoSyncModal(e) {
      if (e && e.target !== e.currentTarget) return;
      document.getElementById('autoSyncModal').classList.remove('active');
    }

    async function fetchSyncSettings() {
      try {
        const res = await fetch('/api/sync_settings');
        const data = await res.json();
        if (data.success) {
          const s = data.settings;
          const autoSyncToggle = document.getElementById('autoSyncToggle');
          const autoCommitToggle = document.getElementById('autoCommitToggle');
          if (autoSyncToggle) autoSyncToggle.checked = !!s.auto_sync_enabled;
          if (autoCommitToggle) autoCommitToggle.checked = !!s.auto_commit_enabled;
          
          const timeText = document.getElementById('lastSyncTimeText');
          if (timeText) timeText.innerText = s.last_sync_time || 'Never';

          const statusBadge = document.getElementById('lastSyncStatusBadge');
          if (statusBadge) {
            statusBadge.innerText = s.last_sync_status || 'Idle';
            statusBadge.className = 'badge ' + (s.last_sync_status === 'Success' ? 'badge-solved' : (s.last_sync_status === 'Error' ? 'badge-notable' : 'badge-remaining'));
          }

          const msgText = document.getElementById('lastSyncMessageText');
          if (msgText) msgText.innerText = s.last_sync_message || 'Ready';

          const dot = document.getElementById('autoSyncDot');
          if (dot) {
            if (s.auto_sync_enabled) dot.classList.add('active');
            else dot.classList.remove('active');
          }

          const tokenStatus = document.getElementById('tokenStatusBadge');
          if (tokenStatus) {
            if (data.has_token) {
              tokenStatus.innerText = 'Token Configured';
              tokenStatus.className = 'badge badge-solved';
            } else {
              tokenStatus.innerText = 'No Token';
              tokenStatus.className = 'badge badge-remaining';
            }
          }

          renderSyncHistory(s.history || []);
        }
      } catch (err) {
        console.error('Error fetching sync settings:', err);
      }
    }

    function renderSyncHistory(history) {
      const container = document.getElementById('syncHistoryList');
      if (!container) return;
      if (!history || history.length === 0) {
        container.innerHTML = '<div style="padding: 0.8rem; text-align: center; color: var(--text-dim); font-size: 0.8rem;">No sync events recorded yet.</div>';
        return;
      }
      let html = '';
      history.slice(0, 8).forEach(item => {
        const isSuccess = item.status === 'Success';
        const badgeClass = isSuccess ? 'badge-solved' : (item.status === 'Running' ? 'badge-starred' : 'badge-notable');
        html += `
          <div style="display: flex; justify-content: space-between; align-items: center; padding: 0.45rem 0.6rem; border-bottom: 1px solid var(--border); font-size: 0.78rem;">
            <div>
              <span style="font-weight: 600; color: var(--text);">${item.source || 'Sync'}</span>
              <span style="color: var(--text-dim); margin-left: 0.4rem;">${item.timestamp}</span>
              <div style="color: var(--text-muted); font-size: 0.74rem; margin-top: 0.15rem;">${item.details || ''}</div>
            </div>
            <span class="badge ${badgeClass}">${item.status}</span>
          </div>
        `;
      });
      container.innerHTML = html;
    }

    async function toggleAutoSyncOption(key) {
      const autoSyncToggle = document.getElementById('autoSyncToggle');
      const autoCommitToggle = document.getElementById('autoCommitToggle');
      const val = key === 'auto_sync' ? autoSyncToggle.checked : autoCommitToggle.checked;
      const payload = {};
      if (key === 'auto_sync') payload.auto_sync_enabled = val;
      if (key === 'auto_commit') payload.auto_commit_enabled = val;

      try {
        const res = await fetch('/api/sync_settings', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(payload)
        });
        const data = await res.json();
        if (data.success) {
          showToast('Sync settings updated');
          const dot = document.getElementById('autoSyncDot');
          if (dot) {
            if (data.settings.auto_sync_enabled) dot.classList.add('active');
            else dot.classList.remove('active');
          }
        }
      } catch (err) {
        showToast('Failed to update settings', false);
      }
    }

    async function saveGithubToken() {
      const tokenInput = document.getElementById('githubTokenInput');
      const token = tokenInput.value.trim();
      if (!token) {
        showToast('Please enter a GitHub Personal Access Token', false);
        return;
      }
      try {
        const res = await fetch('/api/sync_settings', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ github_token: token })
        });
        const data = await res.json();
        if (data.success) {
          showToast('GitHub Personal Access Token saved');
          tokenInput.value = '';
          fetchSyncSettings();
        } else {
          showToast('Failed to save token', false);
        }
      } catch (err) {
        showToast('Error saving token', false);
      }
    }

    async function runManualAutoSync() {
      const btn = document.getElementById('btnRunAutoSync');
      const originalText = btn.innerText;
      btn.innerText = 'Syncing...';
      btn.disabled = true;

      try {
        const res = await fetch('/api/run_auto_sync', { method: 'POST' });
        const data = await res.json();
        if (data.success) {
          showToast('Sync completed successfully');
          fetchSyncSettings();
          setTimeout(() => window.location.reload(), 1200);
        } else {
          showToast('Sync failed: ' + (data.error || 'Unknown error'), false);
        }
      } catch (err) {
        showToast('Sync network error', false);
      } finally {
        btn.innerText = originalText;
        btn.disabled = false;
      }
    }

    function copyWebhookUrl() {
      const url = window.location.origin + '/api/webhook/sync?key=sync_auto_prod_key';
      navigator.clipboard.writeText(url).then(() => {
        showToast('Webhook URL copied to clipboard');
      }).catch(() => {
        prompt('Copy Webhook URL:', url);
      });
    }

    function copyCrontabCmd() {
      const cmd = `0 0 * * * /usr/bin/curl -s -X POST "${window.location.origin}/api/webhook/sync?key=sync_auto_prod_key" > /dev/null 2>&1`;
      navigator.clipboard.writeText(cmd).then(() => {
        showToast('Midnight crontab command copied');
      }).catch(() => {
        prompt('Copy Crontab Command:', cmd);
      });
    }

    async function commitProblemToGithub(link, title, topic, difficulty) {
      showToast('Creating files and pushing to GitHub...');
      try {
        const res = await fetch('/api/github/commit_problem', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ link, title, topic, difficulty })
        });
        const data = await res.json();
        if (data.success) {
          showToast(`Committed ${data.folder} to GitHub repo!`);
          const slug = link.split('problems/')[1]?.split('/')[0] || '';
          document.querySelectorAll('tr').forEach(row => {
            const probLink = row.querySelector('.prob-link');
            if (probLink && (probLink.href.includes('/' + slug) || probLink.href.includes(slug))) {
              const ghCell = row.querySelector('.gh-cell') || row.querySelector('td:nth-last-child(1)') || row.querySelector('td:nth-last-child(2)');
              if (ghCell) {
                ghCell.innerHTML = `<a href="${data.url}" target="_blank" class="badge badge-gh-inrepo" title="View in GitHub">${data.folder} ↗</a>`;
                row.setAttribute('data-gh', 'in_repo');
                row.setAttribute('data-gh-exists', 'true');
                row.setAttribute('data-gh-url', data.url);
                row.setAttribute('data-gh-folder', data.folder);
              }
            }
          });
          recountGhStats();
        } else if (data.needs_token || data.needs_auth) {
          showToast(data.error || 'GitHub token required. Opening Profile Settings...', false);
          openProfileSettingsModal();
          setTimeout(() => {
            const inp = document.getElementById('profSettingGithubToken');
            if (inp) inp.focus();
          }, 350);
        } else {
          showToast(data.error || 'Failed to commit', false);
        }
      } catch (err) {
        showToast('Network error while committing', false);
      }
    }

    async function commitPlatformProblem(platform, identifier, slug, link, title, topic, difficulty, lang = '') {
      showToast(`Creating ${platform.toUpperCase()} solution files & pushing to GitHub...`);
      try {
        const res = await fetch('/api/github/commit_problem', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ platform, identifier, slug, link, title, topic, difficulty, lang })
        });
        const data = await res.json();
        if (data.success) {
          showToast(`Committed ${data.folder} to repo!`);
          setTimeout(() => location.reload(), 600);
        } else if (data.needs_token || data.needs_auth || data.needs_repo) {
          showToast(data.error || 'Please configure repo / PAT in Profile Settings', false);
          openProfileSettingsModal();
        } else {
          showToast(data.error || 'Failed to commit', false);
        }
      } catch (err) {
        showToast('Network error while committing', false);
      }
    }

    async function syncAllPlatforms() {
      const btn = document.getElementById('syncAllBtn');
      if (btn) { btn.disabled = true; btn.innerText = 'Syncing All...'; }
      try {
        const res = await fetch('/api/sync_all', { method: 'POST' });
        const data = await res.json();
        if (data.success) {
          showToast('Synced all configured platforms & GitHub repos!');
          setTimeout(() => location.reload(), 700);
        } else {
          showToast(data.error || 'Sync failed', false);
        }
      } catch (e) {
        showToast('Network error syncing all platforms', false);
      } finally {
        if (btn) { btn.disabled = false; btn.innerText = 'Sync All'; }
      }
    }

    async function syncPlatformGithub(platform, btn) {
      const orig = btn ? btn.innerText : '';
      if (btn) { btn.disabled = true; btn.innerText = 'Syncing...'; }
      try {
        const res = await fetch('/api/sync_github', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ platform })
        });
        const data = await res.json();
        if (data.success) {
          showToast(`Repo synchronized (${data.count} folders matched)`);
          setTimeout(() => location.reload(), 600);
        } else {
          showToast(data.error || 'Failed to sync repo', false);
        }
      } catch (e) {
        showToast('Network error syncing repo', false);
      } finally {
        if (btn) { btn.disabled = false; btn.innerText = orig; }
      }
    }

    // ================= CODEFORCES ACTIONS & FILTERS =================
    async function syncCodeforces() {
      const btn = document.getElementById('cfSyncBtn');
      if (btn) { btn.disabled = true; btn.innerText = 'Syncing CF...'; }
      try {
        const res = await fetch('/api/cf/sync', { method: 'POST' });
        const data = await res.json();
        if (data.success) {
          showToast(`Codeforces synced! ${data.solved_count} solved problems loaded.`);
          setTimeout(() => location.reload(), 600);
        } else if (data.needs_handle) {
          showToast(data.error, false);
          openProfileSettingsModal();
          setTimeout(() => { document.getElementById('profSettingCfHandle')?.focus(); }, 350);
        } else {
          showToast(data.error || 'Codeforces sync failed', false);
        }
      } catch (e) {
        showToast('Network error syncing Codeforces', false);
      } finally {
        if (btn) { btn.disabled = false; btn.innerText = 'Sync Codeforces'; }
      }
    }

    async function addCfProblem() {
      const inp = document.getElementById('cfProblemInput');
      const btn = document.getElementById('cfAddBtn');
      const msg = document.getElementById('cfStatusMsg');
      const q = inp ? inp.value.trim() : '';
      if (!q) { showToast('Enter a Codeforces ID like 1950A or problem URL', false); return; }

      if (btn) { btn.disabled = true; btn.innerText = 'Adding...'; }
      try {
        const res = await fetch('/api/cf/queue/add', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ query: q })
        });
        const data = await res.json();
        if (data.success) {
          showToast(`Added ${data.problem.id} - ${data.problem.title}`);
          setTimeout(() => location.reload(), 450);
        } else {
          if (msg) { msg.style.display = 'block'; msg.style.color = 'var(--danger)'; msg.innerText = data.error; }
          showToast(data.error || 'Failed to add CF problem', false);
        }
      } catch (e) {
        showToast('Network error', false);
      } finally {
        if (btn) { btn.disabled = false; btn.innerText = '+ Add to Queue'; }
      }
    }

    async function generateCfLadder() {
      const minR = parseInt(document.getElementById('cfLadderMin')?.value || '800');
      const maxR = parseInt(document.getElementById('cfLadderMax')?.value || '1200');
      const tag = document.getElementById('cfLadderTag')?.value || 'all';
      const count = parseInt(document.getElementById('cfLadderCount')?.value || '15');
      const btn = document.getElementById('cfGenBtn');

      if (btn) { btn.disabled = true; btn.innerText = 'Generating...'; }
      try {
        const res = await fetch('/api/cf/queue/generate', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ min_rating: Math.min(minR, maxR), max_rating: Math.max(minR, maxR), tag, count })
        });
        const data = await res.json();
        if (data.success) {
          showToast(`Added ${data.added} unsolved Codeforces problems to your ladder!`);
          setTimeout(() => location.reload(), 500);
        } else {
          showToast(data.error || 'Could not generate ladder', false);
        }
      } catch (e) {
        showToast('Network error generating ladder', false);
      } finally {
        if (btn) { btn.disabled = false; btn.innerText = 'Generate Ladder'; }
      }
    }

    async function toggleCfStatus(id, btn) {
      const cur = btn.querySelector('.status-text').innerText;
      const next = cur === 'Already solved' ? 'Remaining' : 'Already solved';
      try {
        const res = await fetch('/api/cf/queue/toggle_status', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ id, status: next })
        });
        const data = await res.json();
        if (data.success) {
          showToast(`${id} marked ${next}`);
          setTimeout(() => location.reload(), 300);
        }
      } catch (e) { showToast('Error updating status', false); }
    }

    async function toggleCfStar(id, btn) {
      try {
        const res = await fetch('/api/cf/queue/toggle_star', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ id })
        });
        const data = await res.json();
        if (data.success) {
          btn.classList.toggle('active', data.starred);
          const row = document.getElementById(`cfq-row-${id}`);
          if (row) row.setAttribute('data-starred', data.starred ? 'true' : 'false');
          showToast(data.starred ? 'Starred' : 'Unstarred');
        }
      } catch (e) { showToast('Error toggling star', false); }
    }

    async function deleteCfProblem(id, title) {
      if (!confirm(`Remove ${id} (${title}) from Codeforces queue?`)) return;
      try {
        const res = await fetch('/api/cf/queue/delete', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ id })
        });
        const data = await res.json();
        if (data.success) {
          document.getElementById(`cfq-row-${id}`)?.remove();
          showToast(`Removed ${id}`);
        }
      } catch (e) { showToast('Error removing item', false); }
    }

    let cfQStatus = 'all';
    function setCfQueueStatus(val, el) {
      cfQStatus = val;
      document.querySelectorAll('[data-cfq-filter="status"]').forEach(b => b.classList.remove('active'));
      if (el) el.classList.add('active');
      filterCfQueueTable();
    }
    function filterCfQueueTable() {
      const q = (document.getElementById('cfQueueSearch')?.value || '').toLowerCase().trim();
      const rows = document.querySelectorAll('#cfQueueTableBody tr');
      let vis = 0;
      rows.forEach(r => {
        const st = r.getAttribute('data-status');
        const star = r.getAttribute('data-starred') === 'true';
        const name = r.getAttribute('data-name') || '';
        const tags = r.getAttribute('data-tags') || '';
        const matchSt = (cfQStatus === 'all') || (cfQStatus === 'starred' ? star : st === cfQStatus);
        const matchQ = !q || name.includes(q) || tags.includes(q);
        const show = matchSt && matchQ;
        r.style.display = show ? '' : 'none';
        if (show) vis++;
      });
      const empty = document.getElementById('cfQueueNoResults');
      if (empty) empty.style.display = (rows.length > 0 && vis === 0) ? 'block' : 'none';
    }

    let cfSBand = 'all', cfSGh = 'all';
    function setCfSolvedBand(val, el) {
      cfSBand = val;
      document.querySelectorAll('[data-cfs-filter="band"]').forEach(b => b.classList.remove('active'));
      if (el) el.classList.add('active');
      filterCfSolvedTable();
    }
    function setCfSolvedGh(val, el) {
      cfSGh = val;
      document.querySelectorAll('[data-cfs-filter="gh"]').forEach(b => b.classList.remove('active'));
      if (el) el.classList.add('active');
      filterCfSolvedTable();
    }
    function filterCfSolvedTable() {
      const q = (document.getElementById('cfSolvedSearch')?.value || '').toLowerCase().trim();
      const tag = (document.getElementById('cfSolvedTagSelect')?.value || 'all').toLowerCase();
      const rows = document.querySelectorAll('#cfSolvedTableBody tr');
      let vis = 0;
      rows.forEach(r => {
        const band = r.getAttribute('data-band') || '';
        const gh = r.getAttribute('data-gh') || '';
        const tags = r.getAttribute('data-tags') || '';
        const name = r.getAttribute('data-name') || '';
        const show = (cfSBand === 'all' || band === cfSBand) &&
                     (cfSGh === 'all' || gh === cfSGh) &&
                     (tag === 'all' || tags.includes(tag)) &&
                     (!q || name.includes(q) || tags.includes(q));
        r.style.display = show ? '' : 'none';
        if (show) vis++;
      });
      const empty = document.getElementById('cfSolvedNoResults');
      if (empty) empty.style.display = (rows.length > 0 && vis === 0) ? 'block' : 'none';
    }

    // ================= GEEKSFORGEEKS ACTIONS & FILTERS =================
    async function syncGfg() {
      const btn = document.getElementById('gfgSyncBtn');
      if (btn) { btn.disabled = true; btn.innerText = 'Syncing GFG...'; }
      try {
        const res = await fetch('/api/gfg/sync', { method: 'POST' });
        const data = await res.json();
        if (data.success) {
          showToast(`GeeksforGeeks synced! ${data.solved_count} solved problems loaded.`);
          setTimeout(() => location.reload(), 600);
        } else if (data.needs_handle) {
          showToast(data.error, false);
          openProfileSettingsModal();
          setTimeout(() => { document.getElementById('profSettingGfgHandle')?.focus(); }, 350);
        } else {
          showToast(data.error || 'GFG sync unavailable right now (manual queue still works!)', false);
        }
      } catch (e) {
        showToast('Network error syncing GeeksforGeeks', false);
      } finally {
        if (btn) { btn.disabled = false; btn.innerText = 'Sync GFG'; }
      }
    }

    async function addGfgProblem() {
      const inp = document.getElementById('gfgProblemInput');
      const diffSel = document.getElementById('gfgAddDiffSelect');
      const btn = document.getElementById('gfgAddBtn');
      const q = inp ? inp.value.trim() : '';
      const diff = diffSel ? diffSel.value : '';
      if (!q) { showToast('Enter a GFG URL or problem title', false); return; }

      if (btn) { btn.disabled = true; btn.innerText = 'Adding...'; }
      try {
        const res = await fetch('/api/gfg/queue/add', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ query: q, difficulty: diff })
        });
        const data = await res.json();
        if (data.success) {
          showToast(`Added "${data.problem.title}" to GFG queue`);
          setTimeout(() => location.reload(), 450);
        } else {
          showToast(data.error || 'Failed to add GFG problem', false);
        }
      } catch (e) {
        showToast('Network error', false);
      } finally {
        if (btn) { btn.disabled = false; btn.innerText = '+ Add GFG Problem'; }
      }
    }

    async function toggleGfgStatus(slug, btn) {
      const cur = btn.querySelector('.status-text').innerText;
      const next = cur === 'Already solved' ? 'Remaining' : 'Already solved';
      try {
        const res = await fetch('/api/gfg/queue/toggle_status', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ slug, status: next })
        });
        const data = await res.json();
        if (data.success) {
          showToast(`Updated status to ${next}`);
          setTimeout(() => location.reload(), 300);
        }
      } catch (e) { showToast('Error updating status', false); }
    }

    async function toggleGfgStar(slug, btn) {
      try {
        const res = await fetch('/api/gfg/queue/toggle_star', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ slug })
        });
        const data = await res.json();
        if (data.success) {
          btn.classList.toggle('active', data.starred);
          const row = document.getElementById(`gfgq-row-${slug}`);
          if (row) row.setAttribute('data-starred', data.starred ? 'true' : 'false');
          showToast(data.starred ? 'Starred' : 'Unstarred');
        }
      } catch (e) { showToast('Error toggling star', false); }
    }

    async function deleteGfgProblem(slug, title) {
      if (!confirm(`Remove "${title}" from GFG queue?`)) return;
      try {
        const res = await fetch('/api/gfg/queue/delete', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ slug })
        });
        const data = await res.json();
        if (data.success) {
          document.getElementById(`gfgq-row-${slug}`)?.remove();
          showToast(`Removed "${title}"`);
        }
      } catch (e) { showToast('Error removing item', false); }
    }

    let gfgQStatus = 'all';
    function setGfgQueueStatus(val, el) {
      gfgQStatus = val;
      document.querySelectorAll('[data-gfgq-filter="status"]').forEach(b => b.classList.remove('active'));
      if (el) el.classList.add('active');
      filterGfgQueueTable();
    }
    function filterGfgQueueTable() {
      const q = (document.getElementById('gfgQueueSearch')?.value || '').toLowerCase().trim();
      const rows = document.querySelectorAll('#gfgQueueTableBody tr');
      let vis = 0;
      rows.forEach(r => {
        const st = r.getAttribute('data-status');
        const star = r.getAttribute('data-starred') === 'true';
        const name = r.getAttribute('data-name') || '';
        const show = ((gfgQStatus === 'all') || (gfgQStatus === 'starred' ? star : st === gfgQStatus)) && (!q || name.includes(q));
        r.style.display = show ? '' : 'none';
        if (show) vis++;
      });
      const empty = document.getElementById('gfgQueueNoResults');
      if (empty) empty.style.display = (rows.length > 0 && vis === 0) ? 'block' : 'none';
    }

    let gfgSDiff = 'all', gfgSGh = 'all';
    function setGfgSolvedDiff(val, el) {
      gfgSDiff = val;
      document.querySelectorAll('[data-gfgs-filter="diff"]').forEach(b => b.classList.remove('active'));
      if (el) el.classList.add('active');
      filterGfgSolvedTable();
    }
    function setGfgSolvedGh(val, el) {
      gfgSGh = val;
      document.querySelectorAll('[data-gfgs-filter="gh"]').forEach(b => b.classList.remove('active'));
      if (el) el.classList.add('active');
      filterGfgSolvedTable();
    }
    function filterGfgSolvedTable() {
      const q = (document.getElementById('gfgSolvedSearch')?.value || '').toLowerCase().trim();
      const rows = document.querySelectorAll('#gfgSolvedTableBody tr');
      let vis = 0;
      rows.forEach(r => {
        const diff = r.getAttribute('data-diff') || '';
        const gh = r.getAttribute('data-gh') || '';
        const name = r.getAttribute('data-name') || '';
        const show = (gfgSDiff === 'all' || diff === gfgSDiff) &&
                     (gfgSGh === 'all' || gh === gfgSGh) &&
                     (!q || name.includes(q));
        r.style.display = show ? '' : 'none';
        if (show) vis++;
      });
      const empty = document.getElementById('gfgSolvedNoResults');
      if (empty) empty.style.display = (rows.length > 0 && vis === 0) ? 'block' : 'none';
    }
  </script>

</body>
</html>
"""

def parse_uploaded_sheet(filepath):
    ext = filepath.suffix.lower()
    raw_rows = []

    if ext in ('.xlsx', '.xls'):
        wb = load_workbook(filepath, data_only=True)
        ws = wb[wb.sheetnames[0]]
        for row in ws.iter_rows(values_only=True):
            if any(cell is not None and str(cell).strip() != '' for cell in row):
                raw_rows.append([str(c).strip() if c is not None else '' for c in row])
    elif ext == '.csv':
        with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
            reader = csv.reader(f)
            for row in reader:
                if any(cell.strip() != '' for cell in row):
                    raw_rows.append([cell.strip() for cell in row])

    if not raw_rows:
        return []

    header_idx = None
    headers = {}
    for idx, row in enumerate(raw_rows[:15]):
        lower_row = [c.lower() for c in row]
        has_name = any(k in lower_row for k in ['problem name', 'problem', 'question', 'title', 'name'])
        has_link = any(k in lower_row for k in ['leetcode link', 'link', 'url', 'leetcode url', 'problem link'])
        if has_name or has_link:
            header_idx = idx
            for col_idx, col_name in enumerate(lower_row):
                if col_name in ['problem name', 'problem', 'question', 'title', 'name']:
                    headers.setdefault('name', col_idx)
                elif col_name in ['leetcode link', 'link', 'url', 'leetcode url', 'problem link', 'leetcode']:
                    headers.setdefault('link', col_idx)
                elif col_name in ['topic', 'category', 'pattern', 'tag', 'tags']:
                    headers.setdefault('topic', col_idx)
                elif col_name in ['difficulty', 'level', 'diff']:
                    headers.setdefault('difficulty', col_idx)
            break

    if header_idx is None:
        header_idx = 0
        headers = {'name': 0, 'link': 1 if len(raw_rows[0]) > 1 else 0}

    parsed = []
    for row in raw_rows[header_idx + 1:]:
        name = row[headers['name']] if 'name' in headers and headers['name'] < len(row) else ''
        link = row[headers['link']] if 'link' in headers and headers['link'] < len(row) else ''
        topic = row[headers['topic']] if 'topic' in headers and headers['topic'] < len(row) else 'Other'
        diff = row[headers['difficulty']] if 'difficulty' in headers and headers['difficulty'] < len(row) else 'Medium'

        if not name and not link:
            continue
        if not name and link:
            slug = checker.slug_from_url(link)
            name = slug.replace('-', ' ').title() if slug else 'Untitled Problem'

        parsed.append({
            'name': name.strip(),
            'link': link.strip(),
            'topic': normalize_topic(topic.strip() or 'Other'),
            'difficulty': diff.strip().capitalize() or 'Medium'
        })
    return parsed

@app.route('/')
def index():
    cur_profile = get_current_profile()
    profiles, _ = load_profiles()
    active_repo = cur_profile.get('github_repo') or GITHUB_REPO
    active_user = cur_profile.get('leetcode_user') or '__Tamanna'

    sheet_problems = load_store()
    classwork_problems = load_classwork()
    github_map = load_github_map()
    all_solved = load_all_solved_leetcode()
    meta_cache = load_metadata_cache()

    sheet_slugs = {checker.slug_from_url(p.get('link', '')) for p in sheet_problems if checker.slug_from_url(p.get('link', ''))}
    sheet_names = {p.get('name', '').strip().lower() for p in sheet_problems if p.get('name')}

    sheet_solved = 0
    sheet_not_able = 0
    sheet_gh_synced = 0
    sheet_gh_missing = 0
    starred_count = 0
    topic_stats = {}

    for p in sheet_problems:
        topic = normalize_topic(p.get('topic', 'Other'))
        p['topic'] = topic
        if topic not in topic_stats:
            topic_stats[topic] = {'name': topic, 'total': 0, 'solved': 0}
        topic_stats[topic]['total'] += 1

        if p.get('starred'):
            starred_count += 1

        slug = checker.slug_from_url(p.get('link', ''))
        gh_info = github_map.get(slug)

        status = p.get('account_status', 'Remaining')
        if status == 'Already solved':
            sheet_solved += 1
            topic_stats[topic]['solved'] += 1
            if gh_info:
                p['gh_status'] = 'in_repo'
                p['gh_url'] = gh_info['url']
                p['gh_folder'] = gh_info['folder']
                sheet_gh_synced += 1
            else:
                p['gh_status'] = 'missing'
                p['gh_url'] = ''
                p['gh_folder'] = ''
                sheet_gh_missing += 1
        elif status == 'Not able to solve':
            sheet_not_able += 1
            if gh_info:
                p['gh_status'] = 'in_repo'
                p['gh_url'] = gh_info['url']
                p['gh_folder'] = gh_info['folder']
            else:
                p['gh_status'] = 'none'
                p['gh_url'] = ''
                p['gh_folder'] = ''
        else:
            if gh_info:
                p['gh_status'] = 'in_repo'
                p['gh_url'] = gh_info['url']
                p['gh_folder'] = gh_info['folder']
            else:
                p['gh_status'] = 'none'
                p['gh_url'] = ''
                p['gh_folder'] = ''

    # Classwork stats
    cw_solved = 0
    cw_not_able = 0
    cw_gh_synced = 0
    for cw in classwork_problems:
        c_status = cw.get('account_status', 'Remaining')
        if c_status == 'Already solved':
            cw_solved += 1
        elif c_status == 'Not able to solve':
            cw_not_able += 1

        c_slug = cw.get('slug', '')
        c_gh = github_map.get(c_slug)
        if c_gh:
            cw['gh_status'] = 'in_repo'
            cw['gh_url'] = c_gh['url']
            cw['gh_folder'] = c_gh['folder']
            cw_gh_synced += 1
        else:
            cw['gh_status'] = 'missing'
            cw['gh_url'] = ''
            cw['gh_folder'] = ''

    # Topic breakdowns for Practice Sheet analytics
    topic_breakdowns = []
    for t_name, s in topic_stats.items():
        pct = int(s['solved'] / s['total'] * 100) if s['total'] else 0
        topic_breakdowns.append({'name': t_name, 'total': s['total'], 'solved': s['solved'], 'pct': pct})
    topic_breakdowns.sort(key=lambda x: (-x['pct'], -x['total'], x['name']))

    # Enhance all_solved with Difficulty, Topic, Language, Sheet Membership, and GitHub
    all_solved_gh_synced = 0
    all_solved_gh_missing = 0
    all_topics_counts = Counter()
    all_lang_counts = Counter()
    all_diff_counts = {'Easy': 0, 'Medium': 0, 'Hard': 0}
    all_in_sheet_count = 0
    all_solved_topic_stats = {}

    for s in all_solved:
        slug = s.get('slug', '').lower()
        title_lower = s.get('title', '').strip().lower()
        gh_info = github_map.get(slug)
        s['gh_info'] = gh_info
        if gh_info:
            all_solved_gh_synced += 1
        else:
            all_solved_gh_missing += 1

        in_sheet = (slug in sheet_slugs) or (title_lower in sheet_names)
        s['in_sheet'] = in_sheet
        if in_sheet:
            all_in_sheet_count += 1

        # Difficulty & Topic from metadata cache
        m = meta_cache.get(slug, {})
        diff = m.get('difficulty', 'Medium').capitalize()
        if diff not in all_diff_counts:
            diff = 'Medium'
        all_diff_counts[diff] += 1
        s['difficulty'] = diff

        topic = normalize_topic(m.get('topic', 'General'))
        s['topic'] = topic
        all_topics_counts[topic] += 1

        if topic not in all_solved_topic_stats:
            all_solved_topic_stats[topic] = {'name': topic, 'total': 0, 'gh_synced': 0}
        all_solved_topic_stats[topic]['total'] += 1
        if gh_info:
            all_solved_topic_stats[topic]['gh_synced'] += 1

        lang_clean = clean_lang_name(s.get('lang', 'java'))
        s['lang_clean'] = lang_clean
        all_lang_counts[lang_clean] += 1

    # Topic breakdowns for All Solved view in analytics
    all_topic_breakdowns = []
    for t_name, st in all_solved_topic_stats.items():
        pct = int(st['gh_synced'] / st['total'] * 100) if st['total'] else 0
        all_topic_breakdowns.append({'name': t_name, 'total': st['total'], 'gh_synced': st['gh_synced'], 'pct': pct})
    all_topic_breakdowns.sort(key=lambda x: (-x['total'], x['name']))

    is_admin = is_admin_authenticated()
    profiles, _ = load_profiles()
    total_profiles_count = len(profiles)

    # Privacy: Non-admin visitors only see their own active profile!
    if is_admin:
        visible_profiles = profiles
    else:
        visible_profiles = {cur_profile['id']: cur_profile}

    admin_directory = []
    if is_admin:
        for pid, p in profiles.items():
            p_store = load_store(pid)
            p_solved = sum(1 for item in p_store if item.get('account_status') == 'Already solved')
            p_cf_solved = len(load_cf_solved(pid))
            p_gfg_solved = len(load_gfg_solved(pid))
            admin_directory.append({
                'id': pid,
                'name': p.get('name', pid),
                'leetcode_user': p.get('leetcode_user', ''),
                'codeforces_handle': p.get('codeforces_handle', ''),
                'gfg_handle': p.get('gfg_handle', ''),
                'github_repo': p.get('github_repo', ''),
                'solved_count': p_solved,
                'total_count': len(p_store),
                'cf_solved_count': p_cf_solved,
                'gfg_solved_count': p_gfg_solved,
                'is_admin': p.get('is_admin', False) or pid == 'tamanna',
                'created_at': p.get('created_at', 'Existing')
            })
        admin_directory.sort(key=lambda x: (not x['is_admin'], x['name']))

    top_topics = all_topics_counts.most_common(12)

    # ================= CODEFORCES DATA =================
    cf_handle = cur_profile.get('codeforces_handle', '').strip()
    cf_repo = get_platform_github_repo('cf')
    cf_info = load_cf_info()
    cf_github_map = load_platform_github_map('cf')
    cf_queue = load_cf_queue()
    cf_solved = load_cf_solved()
    cf_solved_ids = {str(x.get('id', '')).upper() for x in cf_solved}

    cf_queue_solved = 0
    cf_queue_not_able = 0
    cf_queue_gh_synced = 0
    for q in cf_queue:
        qid_low = str(q.get('id', '')).lower()
        qslug = str(q.get('slug', '')).lower()
        gh_hit = cf_github_map.get(qid_low) or cf_github_map.get(qslug)
        if str(q.get('id', '')).upper() in cf_solved_ids and q.get('account_status') != 'Not able to solve':
            q['account_status'] = 'Already solved'
        st = q.get('account_status', 'Remaining')
        if st == 'Already solved':
            cf_queue_solved += 1
        elif st == 'Not able to solve':
            cf_queue_not_able += 1
        if gh_hit:
            q['gh_status'] = 'in_repo'
            q['gh_url'] = gh_hit['url']
            q['gh_folder'] = gh_hit['folder']
            cf_queue_gh_synced += 1
        else:
            q['gh_status'] = 'missing' if st == 'Already solved' else 'none'
            q['gh_url'] = ''
            q['gh_folder'] = ''

    cf_solved_gh_synced = 0
    cf_solved_gh_missing = 0
    cf_lang_counts = Counter()
    cf_tag_counts = Counter()
    for s in cf_solved:
        sid_low = str(s.get('id', '')).lower()
        sslug = str(s.get('slug', '')).lower()
        gh_hit = cf_github_map.get(sid_low) or cf_github_map.get(sslug)
        s['gh_info'] = gh_hit
        if gh_hit:
            cf_solved_gh_synced += 1
        else:
            cf_solved_gh_missing += 1
        s['lang_clean'] = s.get('lang') or 'Java'
        cf_lang_counts[s['lang_clean']] += 1
        for tg in (s.get('tags') or ['Algorithms']):
            cf_tag_counts[tg.title()] += 1
        r = s.get('rating')
        if not r:
            s['rating_band'] = 'unrated'
        elif r < 1200:
            s['rating_band'] = '800-1199'
        elif r < 1600:
            s['rating_band'] = '1200-1599'
        elif r < 2000:
            s['rating_band'] = '1600-1999'
        else:
            s['rating_band'] = '2000+'

    # ================= GEEKSFORGEEKS DATA =================
    gfg_handle = cur_profile.get('gfg_handle', '').strip()
    gfg_repo = get_platform_github_repo('gfg')
    gfg_info = load_gfg_info()
    gfg_github_map = load_platform_github_map('gfg')
    gfg_queue = load_gfg_queue()
    gfg_solved = load_gfg_solved()
    gfg_solved_slugs = {str(x.get('slug', '')).lower() for x in gfg_solved}

    gfg_queue_solved = 0
    gfg_queue_not_able = 0
    gfg_queue_gh_synced = 0
    for q in gfg_queue:
        qslug = str(q.get('slug', '')).lower()
        gh_hit = gfg_github_map.get(qslug) or gfg_github_map.get(f"gfg-{qslug}")
        if qslug in gfg_solved_slugs and q.get('account_status') != 'Not able to solve':
            q['account_status'] = 'Already solved'
        st = q.get('account_status', 'Remaining')
        if st == 'Already solved':
            gfg_queue_solved += 1
        elif st == 'Not able to solve':
            gfg_queue_not_able += 1
        if gh_hit:
            q['gh_status'] = 'in_repo'
            q['gh_url'] = gh_hit['url']
            q['gh_folder'] = gh_hit['folder']
            gfg_queue_gh_synced += 1
        else:
            q['gh_status'] = 'missing' if st == 'Already solved' else 'none'
            q['gh_url'] = ''
            q['gh_folder'] = ''

    gfg_solved_gh_synced = 0
    gfg_solved_gh_missing = 0
    gfg_diff_counts = {'School': 0, 'Basic': 0, 'Easy': 0, 'Medium': 0, 'Hard': 0}
    for s in gfg_solved:
        sslug = str(s.get('slug', '')).lower()
        gh_hit = gfg_github_map.get(sslug) or gfg_github_map.get(f"gfg-{sslug}")
        s['gh_info'] = gh_hit
        if gh_hit:
            gfg_solved_gh_synced += 1
        else:
            gfg_solved_gh_missing += 1
        d_lbl = str(s.get('difficulty', 'Medium')).title()
        if d_lbl not in gfg_diff_counts:
            d_lbl = 'Medium'
        s['difficulty'] = d_lbl
        gfg_diff_counts[d_lbl] += 1

    default_language = normalize_lang_key(cur_profile.get('default_language', 'java'))

    return render_template_string(
        HTML_TEMPLATE,
        github_repo=active_repo,
        leetcode_user=active_user,
        cf_handle=cf_handle,
        cf_github_repo=cf_repo,
        cf_info=cf_info,
        cf_queue=cf_queue,
        cf_solved=cf_solved,
        cf_queue_solved=cf_queue_solved,
        cf_queue_not_able=cf_queue_not_able,
        cf_queue_gh_synced=cf_queue_gh_synced,
        cf_solved_gh_synced=cf_solved_gh_synced,
        cf_solved_gh_missing=cf_solved_gh_missing,
        cf_lang_counts=cf_lang_counts,
        cf_top_tags=cf_tag_counts.most_common(12),
        cf_all_tags=sorted(list(cf_tag_counts.keys())),
        gfg_handle=gfg_handle,
        gfg_github_repo=gfg_repo,
        gfg_info=gfg_info,
        gfg_queue=gfg_queue,
        gfg_solved=gfg_solved,
        gfg_queue_solved=gfg_queue_solved,
        gfg_queue_not_able=gfg_queue_not_able,
        gfg_queue_gh_synced=gfg_queue_gh_synced,
        gfg_solved_gh_synced=gfg_solved_gh_synced,
        gfg_solved_gh_missing=gfg_solved_gh_missing,
        gfg_diff_counts=gfg_diff_counts,
        default_language=default_language,
        lang_config=LANG_CONFIG,
        active_profile=cur_profile,
        all_profiles=visible_profiles,
        admin_directory=admin_directory,
        is_admin=is_admin,
        total_profiles_count=total_profiles_count,
        sheet_problems=sheet_problems,
        topics=sorted(list(topic_stats.keys())),
        topic_breakdowns=topic_breakdowns,
        total_problems=len(sheet_problems),
        sheet_solved=sheet_solved,
        sheet_not_able=sheet_not_able,
        sheet_gh_synced=sheet_gh_synced,
        sheet_gh_missing=sheet_gh_missing,
        starred_count=starred_count,
        classwork_problems=classwork_problems,
        cw_solved=cw_solved,
        cw_not_able=cw_not_able,
        cw_gh_synced=cw_gh_synced,
        all_solved=all_solved,
        all_topics=sorted(list(all_topics_counts.keys())),
        all_topic_counts=all_topics_counts,
        all_top_topics=top_topics,
        all_topic_breakdowns=all_topic_breakdowns,
        all_lang_counts=all_lang_counts,
        all_diff_counts=all_diff_counts,
        all_in_sheet_count=all_in_sheet_count,
        all_extra_count=len(all_solved) - all_in_sheet_count,
        all_solved_gh_synced=all_solved_gh_synced,
        all_solved_gh_missing=all_solved_gh_missing,
        heatmap=get_heatmap_data('combined'),
        heatmap_lc=get_heatmap_data('lc'),
        heatmap_cf=get_heatmap_data('cf'),
        sync_settings=load_sync_settings(),
        creds=get_profile_credentials(),
        has_github_token=bool(get_profile_github_token()),
        google_client_id=os.environ.get('GOOGLE_CLIENT_ID', '').strip()
    )

@app.route('/api/admin/login', methods=['POST'])
def api_admin_login():
    data = request.json or {}
    pin = str(data.get('pin', '')).strip()
    admin_pin = os.environ.get('ADMIN_PIN', '2026').strip()
    if pin == admin_pin:
        token = get_admin_token()
        resp = jsonify({
            'success': True,
            'message': 'Admin authenticated successfully. Welcome back, Tamanna!',
            'active_id': 'tamanna'
        })
        resp.set_cookie('admin_token', token, max_age=30*24*3600, path='/', httponly=True, samesite='Lax')
        resp.set_cookie('active_profile', 'tamanna', max_age=30*24*3600, path='/')
        resp.set_cookie('admin_logged_out', '', max_age=0, path='/')
        return resp
    return jsonify({'success': False, 'error': 'Invalid Admin PIN'}), 401

@app.route('/api/admin/logout', methods=['POST'])
def api_admin_logout():
    resp = jsonify({'success': True, 'message': 'Admin mode locked'})
    resp.set_cookie('admin_token', '', max_age=0, path='/')
    resp.set_cookie('admin_logged_out', 'true', max_age=30*24*3600, path='/')
    resp.set_cookie('active_profile', 'guest', max_age=30*24*3600, path='/')
    return resp

@app.route('/api/admin/users', methods=['GET'])
def api_admin_users():
    if not is_admin_authenticated():
        return jsonify({'success': False, 'error': 'Admin authorization required'}), 403
    profiles, _ = load_profiles()
    users_list = []
    for pid, p in profiles.items():
        p_store = load_store(pid)
        p_solved = sum(1 for item in p_store if item.get('account_status') == 'Already solved')
        users_list.append({
            'id': pid,
            'name': p.get('name', pid),
            'email': p.get('email', ''),
            'leetcode_user': p.get('leetcode_user', ''),
            'github_repo': p.get('github_repo', ''),
            'solved_count': p_solved,
            'total_count': len(p_store),
            'is_admin': p.get('is_admin', False) or pid == 'tamanna',
            'created_at': p.get('created_at', 'Existing')
        })
    users_list.sort(key=lambda x: (not x['is_admin'], x['name']))
    return jsonify({'success': True, 'total_profiles': len(users_list), 'users': users_list})

@app.route('/api/admin/delete_user', methods=['POST'])
def api_admin_delete_user():
    if not is_admin_authenticated():
        return jsonify({'success': False, 'error': 'Admin authorization required'}), 403
    data = request.json or {}
    pid = data.get('profile_id', '').strip()
    if pid in ('tamanna', 'guest'):
        return jsonify({'success': False, 'error': 'Cannot delete default system profiles'}), 400
    profiles, active_id = load_profiles()
    if pid in profiles:
        del profiles[pid]
        _cleanup_profile_files(pid)
        save_profiles(profiles, active_id='tamanna')
        return jsonify({'success': True, 'message': f'Profile {pid} deleted'})
    return jsonify({'success': False, 'error': 'Profile not found'}), 404

@app.route('/api/profiles', methods=['GET'])
def api_get_profiles():
    profiles, active_id = load_profiles()
    cur_id = get_current_profile_id()
    is_admin = is_admin_authenticated()
    if is_admin:
        return jsonify({
            'success': True,
            'is_admin': True,
            'active_id': cur_id,
            'total_profiles': len(profiles),
            'profiles': profiles
        })
    else:
        cur_p = profiles.get(cur_id, profiles.get('guest', DEFAULT_PROFILES['guest']))
        return jsonify({
            'success': True,
            'is_admin': False,
            'active_id': cur_id,
            'total_profiles': 1,
            'profiles': {cur_id: cur_p}
        })

@app.route('/api/profiles/switch', methods=['POST'])
def api_switch_profile():
    data = request.json or {}
    pid = data.get('profile_id', '').strip()
    profiles, _ = load_profiles()
    if pid not in profiles:
        return jsonify({'success': False, 'error': f'Profile {pid} not found'}), 404
    
    if pid == 'tamanna' and not is_admin_authenticated():
        return jsonify({'success': False, 'needs_pin': True, 'error': 'Admin PIN required to access Tamanna master profile'}), 403

    cur_id = get_current_profile_id()
    if pid != cur_id and not is_admin_authenticated():
        return jsonify({'success': False, 'needs_pin': True, 'error': 'Access denied: You can only access your own profile'}), 403

    save_profiles(profiles, active_id=pid)
    resp = jsonify({'success': True, 'active_id': pid, 'profile': profiles[pid]})
    resp.set_cookie('active_profile', pid, max_age=30*24*3600, path='/')
    return resp

@app.route('/api/profile', methods=['GET'])
def api_get_profile():
    p = get_current_profile()
    creds = get_profile_credentials(p['id'])
    return jsonify({
        'success': True,
        'profile': {
            'id': p['id'],
            'name': p['name'],
            'email': p.get('email', ''),
            'bio': p.get('bio', ''),
            'google_linked': bool(p.get('google_sub')),
            'has_pin': bool(p.get('profile_pin_hash')),
            'is_system': p['id'] in ('tamanna', 'guest'),
            'is_admin': bool(p.get('is_admin', False) or p['id'] == 'tamanna'),
            'created_at': p.get('created_at', ''),
            'leetcode_user': p.get('leetcode_user', ''),
            'github_repo': p.get('github_repo', ''),
            'codeforces_handle': p.get('codeforces_handle', ''),
            'cf_github_repo': p.get('cf_github_repo', ''),
            'gfg_handle': p.get('gfg_handle', ''),
            'gfg_github_repo': p.get('gfg_github_repo', ''),
            'default_language': normalize_lang_key(p.get('default_language', 'java')),
            'has_leetcode': creds['has_leetcode'],
            'has_github': creds['has_github'],
            'masked_leetcode_session': (creds['leetcode_session'][:6] + '...' + creds['leetcode_session'][-4:]) if creds['leetcode_session'] else '',
            'masked_github_token': ('ghp_...' + creds['github_token'][-4:]) if creds['github_token'] else ''
        }
    })

@app.route('/api/profile/update', methods=['POST'])
def api_update_profile():
    data = request.json or {}
    profiles, _ = load_profiles()
    pid = get_current_profile_id()
    if pid not in profiles:
        return jsonify({'success': False, 'error': 'Profile not found'}), 404
    
    p = profiles[pid]
    if 'name' in data and data['name'].strip():
        p['name'] = data['name'].strip()
    if 'email' in data:
        new_email = data['email'].strip().lower()
        if new_email:
            if not re.match(r'^[^@\s]+@[^@\s]+\.[^@\s]+$', new_email):
                return jsonify({'success': False, 'error': 'Please enter a valid email address'}), 400
            for opid, op in profiles.items():
                if opid != pid and op.get('email', '').strip().lower() == new_email:
                    return jsonify({'success': False, 'error': 'This Gmail/email is already linked to another profile'}), 400
        p['email'] = new_email
        if not new_email:
            p['google_sub'] = ''
    if 'bio' in data:
        p['bio'] = data['bio'].strip()[:160]
    if 'profile_pin' in data and data['profile_pin'].strip():
        raw_pin = data['profile_pin'].strip()
        if len(raw_pin) < 4:
            return jsonify({'success': False, 'error': 'Recovery Passcode must be at least 4 characters'}), 400
        p['profile_pin_hash'] = hash_profile_pin(raw_pin)
    if 'leetcode_user' in data and data['leetcode_user'].strip():
        p['leetcode_user'] = data['leetcode_user'].strip()
    if 'github_repo' in data:
        p['github_repo'] = data['github_repo'].strip()
    if 'codeforces_handle' in data:
        p['codeforces_handle'] = data['codeforces_handle'].strip()
    if 'cf_github_repo' in data:
        p['cf_github_repo'] = data['cf_github_repo'].strip()
    if 'gfg_handle' in data:
        p['gfg_handle'] = data['gfg_handle'].strip()
    if 'gfg_github_repo' in data:
        p['gfg_github_repo'] = data['gfg_github_repo'].strip()
    if 'default_language' in data:
        p['default_language'] = normalize_lang_key(data['default_language'])

    if 'leetcode_session' in data and data['leetcode_session'].strip():
        p['leetcode_session'] = data['leetcode_session'].strip()
        if pid == 'tamanna':
            update_env_variable('LEETCODE_SESSION', data['leetcode_session'].strip())
    if 'leetcode_csrf' in data and data['leetcode_csrf'].strip():
        p['leetcode_csrf'] = data['leetcode_csrf'].strip()
        if pid == 'tamanna':
            update_env_variable('csrftoken', data['leetcode_csrf'].strip())
    if 'github_token' in data and data['github_token'].strip():
        p['github_token'] = data['github_token'].strip()
        if pid == 'tamanna':
            update_env_variable('GITHUB_TOKEN', data['github_token'].strip())

    save_profiles(profiles, active_id=pid)
    safe_p = {k: v for k, v in p.items() if k not in ('profile_pin_hash', 'leetcode_session', 'leetcode_csrf', 'github_token')}
    return jsonify({'success': True, 'profile': safe_p})

@app.route('/api/profile/unlink_gmail', methods=['POST'])
def api_unlink_gmail():
    profiles, _ = load_profiles()
    pid = get_current_profile_id()
    if pid not in profiles:
        return jsonify({'success': False, 'error': 'Profile not found'}), 404
    profiles[pid]['email'] = ''
    profiles[pid]['google_sub'] = ''
    save_profiles(profiles, active_id=pid)
    return jsonify({'success': True, 'message': 'Gmail unlinked from profile'})

@app.route('/api/profile/logout', methods=['POST'])
def api_profile_logout():
    resp = jsonify({'success': True, 'message': 'Signed out to Guest profile'})
    resp.set_cookie('active_profile', 'guest', max_age=30*24*3600, path='/')
    if is_admin_authenticated():
        resp.set_cookie('admin_token', '', max_age=0, path='/')
        resp.set_cookie('admin_logged_out', 'true', max_age=30*24*3600, path='/')
    return resp

@app.route('/api/profile/reset_progress', methods=['POST'])
def api_profile_reset_progress():
    pid = get_current_profile_id()
    probs = load_store(pid)
    for item in probs:
        item['account_status'] = 'Remaining'
        item['status'] = 'Remaining'
        item['matched_by'] = ''
        item['starred'] = False
        item['notes'] = ''
        item['stuck_reason'] = ''
    save_store(probs, pid)
    save_classwork([], pid)
    save_cf_queue([], pid)
    save_gfg_queue([], pid)
    return jsonify({'success': True, 'message': 'All practice queues and sheet progress reset to 0'})

@app.route('/api/profile/delete', methods=['POST'])
def api_profile_self_delete():
    pid = get_current_profile_id()
    if pid in ('tamanna', 'guest'):
        return jsonify({'success': False, 'error': 'System profiles (Admin & Guest) cannot be self-deleted.'}), 400

    data = request.json or {}
    confirm_text = str(data.get('confirm', '')).strip()
    profiles, _ = load_profiles()
    if pid not in profiles:
        return jsonify({'success': False, 'error': 'Profile not found'}), 404

    p = profiles[pid]
    if confirm_text.upper() != 'DELETE' and confirm_text.lower() != p.get('name', '').strip().lower():
        return jsonify({'success': False, 'error': 'Please type DELETE to confirm permanent account deletion.'}), 400

    if p.get('profile_pin_hash'):
        pin_input = data.get('pin', '').strip()
        if not verify_profile_pin(pin_input, p.get('profile_pin_hash')):
            return jsonify({'success': False, 'error': 'Incorrect Recovery Passcode'}), 403

    del profiles[pid]
    _cleanup_profile_files(pid)
    save_profiles(profiles, active_id='guest')

    resp = jsonify({'success': True, 'message': f"Profile '{p.get('name')}' permanently deleted."})
    resp.set_cookie('active_profile', 'guest', max_age=30*24*3600, path='/')
    return resp

@app.route('/api/profile/export', methods=['GET'])
def api_profile_export():
    p = get_current_profile()
    pid = p['id']
    safe_profile = {k: v for k, v in p.items() if k not in ('profile_pin_hash', 'leetcode_session', 'leetcode_csrf', 'github_token')}
    backup = {
        'exported_at': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'profile': safe_profile,
        'leetcode_sheet': load_store(pid),
        'leetcode_classwork': load_classwork(pid),
        'codeforces_queue': load_cf_queue(pid),
        'codeforces_solved': load_cf_solved(pid),
        'gfg_queue': load_gfg_queue(pid),
        'gfg_solved': load_gfg_solved(pid)
    }
    return Response(
        json.dumps(backup, indent=2),
        mimetype='application/json',
        headers={'Content-Disposition': f'attachment; filename={pid}_synccenter_backup.json'}
    )

@app.route('/api/profiles/restore', methods=['POST'])
def api_restore_profile_by_email():
    data = request.json or {}
    email = data.get('email', '').strip().lower()
    pin = data.get('pin', '').strip()
    if not email or not pin:
        return jsonify({'success': False, 'error': 'Linked Gmail address and Recovery Passcode are required'}), 400

    profiles, _ = load_profiles()
    matched_pid = None
    for pid, prof in profiles.items():
        if prof.get('email', '').strip().lower() == email:
            matched_pid = pid
            break

    if not matched_pid:
        return jsonify({'success': False, 'error': 'Invalid Gmail or Recovery Passcode'}), 401

    prof = profiles[matched_pid]
    if not prof.get('profile_pin_hash'):
        return jsonify({'success': False, 'error': 'This profile has a linked Gmail but no Recovery Passcode set yet.'}), 400

    if not verify_profile_pin(pin, prof.get('profile_pin_hash')):
        return jsonify({'success': False, 'error': 'Invalid Gmail or Recovery Passcode'}), 401

    if matched_pid == 'tamanna' and not is_admin_authenticated():
        return jsonify({'success': False, 'error': 'Owner Master Profile requires Admin PIN login.'}), 403

    save_profiles(profiles, active_id=matched_pid)
    resp = jsonify({'success': True, 'active_id': matched_pid, 'profile': {'id': matched_pid, 'name': prof.get('name')}})
    resp.set_cookie('active_profile', matched_pid, max_age=30*24*3600, path='/')
    return resp

@app.route('/api/profiles/google_auth', methods=['POST'])
def api_profiles_google_auth():
    client_id = os.environ.get('GOOGLE_CLIENT_ID', '').strip()
    if not client_id:
        return jsonify({'success': False, 'error': 'Google OAuth Client ID is not configured on this server.'}), 400

    data = request.json or {}
    id_token = data.get('credential', '').strip()
    mode = data.get('mode', 'signin')  # 'link' or 'signin'
    if not id_token:
        return jsonify({'success': False, 'error': 'Missing Google credential token'}), 400

    try:
        import requests as req_lib
        r = req_lib.get('https://oauth2.googleapis.com/tokeninfo', params={'id_token': id_token}, timeout=10)
        if r.status_code != 200:
            return jsonify({'success': False, 'error': 'Google token verification failed'}), 401
        info = r.json()
        if info.get('aud') != client_id or info.get('email_verified') not in (True, 'true'):
            return jsonify({'success': False, 'error': 'Invalid Google token audience or unverified email'}), 401

        email = info.get('email', '').strip().lower()
        sub = info.get('sub', '').strip()
        g_name = info.get('name', '').strip() or email.split('@')[0]
    except Exception as e:
        return jsonify({'success': False, 'error': f'Google verification error: {e}'}), 500

    profiles, _ = load_profiles()
    if mode == 'link':
        pid = get_current_profile_id()
        for opid, op in profiles.items():
            if opid != pid and op.get('email', '').strip().lower() == email:
                return jsonify({'success': False, 'error': 'This Gmail is already linked to another profile'}), 400
        profiles[pid]['email'] = email
        profiles[pid]['google_sub'] = sub
        save_profiles(profiles, active_id=pid)
        return jsonify({'success': True, 'email': email, 'message': f'Google account {email} linked!'})

    # Sign in or create new profile from verified Google account
    found_pid = None
    for pid, prof in profiles.items():
        if prof.get('google_sub') == sub or (email and prof.get('email', '').strip().lower() == email):
            found_pid = pid
            break

    if found_pid:
        if found_pid == 'tamanna' and not is_admin_authenticated():
            return jsonify({'success': False, 'error': 'Admin PIN required to open Tamanna master profile'}), 403
        profiles[found_pid]['google_sub'] = sub
        save_profiles(profiles, active_id=found_pid)
        resp = jsonify({'success': True, 'active_id': found_pid, 'profile': {'id': found_pid, 'name': profiles[found_pid]['name']}})
        resp.set_cookie('active_profile', found_pid, max_age=30*24*3600, path='/')
        return resp

    new_pid = re.sub(r'[^a-zA-Z0-9_-]', '', g_name.lower().replace(' ', '_')) or f"user_{int(time.time())}"
    if new_pid in profiles:
        new_pid = f"{new_pid}_{int(time.time()) % 10000}"
    profiles[new_pid] = _normalize_profile_fields({
        'id': new_pid,
        'name': g_name,
        'email': email,
        'google_sub': sub,
        'leetcode_user': email.split('@')[0],
        'github_repo': '',
        'default_language': 'java',
        'is_default': False,
        'is_admin': False,
        'created_at': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    })
    save_profiles(profiles, active_id=new_pid)
    load_store(new_pid)
    resp = jsonify({'success': True, 'active_id': new_pid, 'profile': {'id': new_pid, 'name': g_name}})
    resp.set_cookie('active_profile', new_pid, max_age=30*24*3600, path='/')
    return resp

@app.route('/api/profile/test_leetcode', methods=['POST'])
def api_test_leetcode():
    data = request.json or {}
    sess = data.get('leetcode_session', '').strip()
    csrf = data.get('leetcode_csrf', '').strip()
    if not sess or not csrf:
        creds = get_profile_credentials()
        sess = sess or creds['leetcode_session']
        csrf = csrf or creds['leetcode_csrf']

    if not sess or not csrf:
        return jsonify({'success': False, 'error': 'Both LEETCODE_SESSION and csrftoken are required'}), 400

    try:
        cookies = {'LEETCODE_SESSION': sess, 'csrftoken': csrf}
        headers = {
            'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7)',
            'Referer': 'https://leetcode.com/submissions/',
            'x-csrftoken': csrf
        }
        if checker.USE_CURL_CFFI:
            resp = checker.requests.get('https://leetcode.com/api/submissions/?offset=0&limit=1', cookies=cookies, headers=headers, impersonate='chrome120', timeout=15)
        else:
            import requests
            resp = requests.get('https://leetcode.com/api/submissions/?offset=0&limit=1', cookies=cookies, headers=headers, timeout=15)

        if resp.status_code == 200 and 'submissions_dump' in resp.json():
            return jsonify({'success': True, 'message': 'LeetCode cookies verified successfully! Auto-sync is ready.'})
        else:
            return jsonify({'success': False, 'error': f'LeetCode returned HTTP {resp.status_code}. Session cookies may be invalid or expired.'}), 400
    except Exception as e:
        return jsonify({'success': False, 'error': f'Connection test failed: {str(e)}'}), 500

@app.route('/api/profile/test_github', methods=['POST'])
def api_test_github():
    data = request.json or {}
    token = data.get('github_token', '').strip()
    if not token:
        creds = get_profile_credentials()
        token = creds['github_token']

    if not token:
        return jsonify({'success': False, 'error': 'GitHub Personal Access Token is required'}), 400

    try:
        import requests
        headers = {'Authorization': f'token {token}', 'Accept': 'application/vnd.github.v3+json'}
        resp = requests.get('https://api.github.com/user', headers=headers, timeout=10)
        if resp.status_code == 200:
            user_data = resp.json()
            scopes = resp.headers.get('X-OAuth-Scopes', '')
            has_repo = 'repo' in scopes or 'public_repo' in scopes
            return jsonify({
                'success': True,
                'username': user_data.get('login'),
                'scopes': scopes,
                'has_repo_scope': has_repo,
                'message': f"Connected to GitHub as @{user_data.get('login')}. Ready to auto-commit solutions!"
            })
        else:
            return jsonify({'success': False, 'error': f'GitHub authentication failed (HTTP {resp.status_code}). Please verify your token.'}), 400
    except Exception as e:
        return jsonify({'success': False, 'error': f'Connection test error: {str(e)}'}), 500

@app.route('/api/profiles/create', methods=['POST'])
def api_create_profile():
    data = request.json or {}
    name = data.get('name', '').strip()
    email = data.get('email', '').strip().lower()
    profile_pin = data.get('profile_pin', '').strip()
    leetcode_user = data.get('leetcode_user', '').strip()
    github_repo = data.get('github_repo', '').strip()
    codeforces_handle = data.get('codeforces_handle', '').strip()
    cf_github_repo = data.get('cf_github_repo', '').strip()
    gfg_handle = data.get('gfg_handle', '').strip()
    gfg_github_repo = data.get('gfg_github_repo', '').strip()
    default_language = normalize_lang_key(data.get('default_language', 'java'))
    leetcode_session = data.get('leetcode_session', '').strip()
    leetcode_csrf = data.get('leetcode_csrf', '').strip()
    github_token = data.get('github_token', '').strip()

    if not name or not (leetcode_user or codeforces_handle or gfg_handle):
        return jsonify({'success': False, 'error': 'Display name and at least one platform username (LeetCode, Codeforces, or GFG) are required'}), 400

    profiles, _ = load_profiles()
    if email:
        if not re.match(r'^[^@\s]+@[^@\s]+\.[^@\s]+$', email):
            return jsonify({'success': False, 'error': 'Please enter a valid Gmail/email address'}), 400
        for op in profiles.values():
            if op.get('email', '').strip().lower() == email:
                return jsonify({'success': False, 'error': 'That Gmail is already linked to an existing profile. Use Sign In / Restore instead.'}), 400

    pid = re.sub(r'[^a-zA-Z0-9_-]', '', name.lower().replace(' ', '_')) or f"user_{int(time.time())}"
    if pid in profiles:
        pid = f"{pid}_{int(time.time()) % 10000}"

    handle_base = leetcode_user or codeforces_handle or gfg_handle or pid
    profiles[pid] = {
        'id': pid,
        'name': name,
        'email': email,
        'bio': '',
        'google_sub': '',
        'profile_pin_hash': hash_profile_pin(profile_pin) if profile_pin else '',
        'leetcode_user': leetcode_user or handle_base,
        'github_repo': github_repo or f"{handle_base}/Programming-Abstractions",
        'codeforces_handle': codeforces_handle,
        'cf_github_repo': cf_github_repo,
        'gfg_handle': gfg_handle,
        'gfg_github_repo': gfg_github_repo,
        'default_language': default_language,
        'is_default': False,
        'is_admin': False,
        'leetcode_session': leetcode_session,
        'leetcode_csrf': leetcode_csrf,
        'github_token': github_token,
        'created_at': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    }
    save_profiles(profiles, active_id=pid)
    
    # Initialize sheet for the user
    load_store(pid)

    safe_p = {k: v for k, v in profiles[pid].items() if k not in ('profile_pin_hash', 'leetcode_session', 'leetcode_csrf', 'github_token')}
    resp = jsonify({'success': True, 'active_id': pid, 'profile': safe_p})
    resp.set_cookie('active_profile', pid, max_age=30*24*3600, path='/')
    return resp

@app.route('/api/toggle_status', methods=['POST'])
def api_toggle_status():
    data = request.json or {}
    sr_no = data.get('sr_no')
    new_status = data.get('status')

    problems = load_store()
    updated = False
    for p in problems:
        if p.get('sr_no') == sr_no:
            current = p.get('account_status', 'Remaining')
            if new_status:
                p['account_status'] = new_status
            else:
                p['account_status'] = 'Remaining' if current == 'Already solved' else 'Already solved'
            
            if p['account_status'] == 'Already solved':
                p['matched_by'] = 'Manually marked as solved'
                p['stuck_reason'] = ''
            elif p['account_status'] == 'Not able to solve':
                p['matched_by'] = 'Marked as Not Able to Solve'
            else:
                p['matched_by'] = 'Manually marked as remaining'
                p['stuck_reason'] = ''
            updated = True
            break

    if updated:
        save_store(problems)
        solved = sum(1 for p in problems if p.get('account_status') == 'Already solved')
        not_able = sum(1 for p in problems if p.get('account_status') == 'Not able to solve')
        return jsonify({
            'success': True,
            'sr_no': sr_no,
            'new_status': p['account_status'],
            'stuck_reason': p.get('stuck_reason', ''),
            'matched_by': p['matched_by'],
            'solved_count': solved,
            'not_able_count': not_able,
            'remaining_count': len(problems) - solved - not_able
        })
    return jsonify({'success': False, 'error': 'Problem not found'}), 404

@app.route('/api/mark_not_able_to_solve', methods=['POST'])
def api_mark_not_able_to_solve():
    data = request.json or {}
    sr_no = data.get('sr_no')
    reason = data.get('reason', '').strip()
    scope = data.get('scope', 'sheet')

    if scope == 'sheet':
        problems = load_store()
        for p in problems:
            if p.get('sr_no') == sr_no:
                p['account_status'] = 'Not able to solve'
                p['stuck_reason'] = reason
                p['matched_by'] = 'Marked as Not Able to Solve'
                save_store(problems)
                
                solved = sum(1 for x in problems if x.get('account_status') == 'Already solved')
                not_able = sum(1 for x in problems if x.get('account_status') == 'Not able to solve')
                remaining = len(problems) - solved - not_able
                return jsonify({
                    'success': True,
                    'sr_no': sr_no,
                    'status': 'Not able to solve',
                    'stuck_reason': reason,
                    'solved_count': solved,
                    'not_able_count': not_able,
                    'remaining_count': remaining
                })
    elif scope == 'classwork':
        cw = load_classwork()
        for p in cw:
            if p.get('id') == sr_no or p.get('number') == sr_no:
                p['account_status'] = 'Not able to solve'
                p['stuck_reason'] = reason
                save_classwork(cw)
                return jsonify({'success': True, 'id': p.get('id'), 'status': 'Not able to solve', 'stuck_reason': reason})

    return jsonify({'success': False, 'error': 'Problem not found'}), 404

@app.route('/api/classwork/add', methods=['POST'])
def api_classwork_add():
    data = request.json or {}
    query = data.get('query', '').strip()
    tag = data.get('tag', '').strip() or 'Classwork'

    if not query:
        return jsonify({'success': False, 'error': 'Please provide a LeetCode problem number or slug'}), 400

    details, err = fetch_problem_details(query)
    if err or not details:
        return jsonify({'success': False, 'error': err or 'Problem could not be fetched'}), 404

    cw_list = load_classwork()
    for p in cw_list:
        if p.get('number') == details['number'] or p.get('slug') == details['slug']:
            return jsonify({'success': False, 'error': f"Problem #{details['number']} ({details['title']}) is already in Classwork!"}), 400

    slugs, titles, _ = load_cached_submissions()
    if not slugs:
        creds = get_profile_credentials()
        if creds['has_leetcode']:
            try:
                slugs, titles, total = checker.fetch_submissions(creds['leetcode_session'], creds['leetcode_csrf'])
                save_cached_submissions(slugs, titles, total)
            except Exception:
                pass

    is_solved = (details['slug'] in slugs) or (details['title'].lower() in titles)
    status = 'Already solved' if is_solved else 'Remaining'

    gh_map = load_github_map()
    gh_info = gh_map.get(details['slug'])

    new_item = {
        'id': len(cw_list) + 1,
        'number': details['number'],
        'title': details['title'],
        'slug': details['slug'],
        'link': details['link'],
        'difficulty': details['difficulty'],
        'topic': normalize_topic(details['topic']),
        'tags': details['tags'],
        'tag': tag,
        'content': details['content'],
        'account_status': status,
        'stuck_reason': '',
        'notes': '',
        'gh_status': 'in_repo' if gh_info else 'missing',
        'gh_url': gh_info['url'] if gh_info else '',
        'gh_folder': gh_info['folder'] if gh_info else '',
        'date_added': 'Today'
    }
    cw_list.append(new_item)
    save_classwork(cw_list)

    return jsonify({
        'success': True,
        'problem': new_item,
        'total': len(cw_list)
    })

@app.route('/api/classwork/delete', methods=['POST'])
def api_classwork_delete():
    data = request.json or {}
    item_id = data.get('id')
    cw_list = load_classwork()
    new_cw = [p for p in cw_list if p.get('id') != item_id and p.get('number') != item_id]
    if len(new_cw) != len(cw_list):
        save_classwork(new_cw)
        return jsonify({'success': True, 'total': len(new_cw)})
    return jsonify({'success': False, 'error': 'Item not found'}), 404

@app.route('/api/classwork/toggle_status', methods=['POST'])
def api_classwork_toggle_status():
    data = request.json or {}
    item_id = data.get('id')
    status = data.get('status')
    stuck_reason = data.get('stuck_reason')

    cw_list = load_classwork()
    for p in cw_list:
        if p.get('id') == item_id or p.get('number') == item_id:
            p['account_status'] = status
            if stuck_reason is not None:
                p['stuck_reason'] = stuck_reason
            save_classwork(cw_list)
            return jsonify({'success': True, 'status': status, 'stuck_reason': p['stuck_reason']})
    return jsonify({'success': False, 'error': 'Item not found'}), 404

@app.route('/api/classwork/description/<int:item_id>')
def api_classwork_description(item_id):
    cw_list = load_classwork()
    for p in cw_list:
        if p.get('id') == item_id or p.get('number') == item_id:
            return jsonify({
                'success': True,
                'number': p.get('number'),
                'title': p.get('title'),
                'difficulty': p.get('difficulty'),
                'tags': p.get('tags', []),
                'content': p.get('content', '')
            })
    return jsonify({'success': False, 'error': 'Not found'}), 404

@app.route('/api/classwork/save_notes', methods=['POST'])
def api_classwork_save_notes():
    data = request.json or {}
    item_id = data.get('id')
    notes = data.get('notes', '')
    cw_list = load_classwork()
    for p in cw_list:
        if p.get('id') == item_id or p.get('number') == item_id:
            p['notes'] = notes
            save_classwork(cw_list)
            return jsonify({'success': True, 'notes': notes})
    return jsonify({'success': False, 'error': 'Item not found'}), 404

@app.route('/api/toggle_star', methods=['POST'])
def api_toggle_star():
    data = request.json or {}
    sr_no = data.get('sr_no')
    starred = data.get('starred', True)

    problems = load_store()
    updated = False
    for p in problems:
        if p.get('sr_no') == sr_no:
            p['starred'] = bool(starred)
            updated = True
            break

    if updated:
        save_store(problems)
        starred_count = sum(1 for p in problems if p.get('starred'))
        return jsonify({'success': True, 'sr_no': sr_no, 'starred': starred, 'starred_count': starred_count})
    return jsonify({'success': False, 'error': 'Problem not found'}), 404

@app.route('/api/save_notes', methods=['POST'])
def api_save_notes():
    data = request.json or {}
    sr_no = data.get('sr_no')
    notes = data.get('notes', '')

    problems = load_store()
    updated = False
    for p in problems:
        if p.get('sr_no') == sr_no:
            p['notes'] = notes
            updated = True
            break

    if updated:
        save_store(problems)
        return jsonify({'success': True, 'sr_no': sr_no, 'notes': notes})
    return jsonify({'success': False, 'error': 'Problem not found'}), 404

@app.route('/api/add_to_sheet', methods=['POST'])
def api_add_to_sheet():
    data = request.json or {}
    name = data.get('name')
    link = data.get('link')
    topic = data.get('topic', 'General')
    diff = data.get('difficulty', 'Medium')

    if not name or not link:
        return jsonify({'success': False, 'error': 'Missing name or link'}), 400

    problems = load_store()
    slug = checker.slug_from_url(link)
    for p in problems:
        p_slug = checker.slug_from_url(p.get('link', ''))
        if (slug and p_slug == slug) or p.get('name', '').lower() == name.lower():
            return jsonify({'success': False, 'error': 'Problem already in practice sheet'}), 400

    new_p = {
        'sr_no': len(problems) + 1,
        'name': name,
        'link': link,
        'topic': normalize_topic(topic),
        'difficulty': diff,
        'account_status': 'Already solved',
        'matched_by': 'Added from LeetCode Solved list',
        'starred': False,
        'notes': '',
        'stuck_reason': ''
    }
    problems.append(new_p)
    save_store(problems)
    return jsonify({
        'success': True,
        'sr_no': new_p['sr_no'],
        'total_problems': len(problems)
    })

@app.route('/export_markdown')
def export_markdown():
    problems = load_store()
    lines = [
        f"# DSA Practice Progress - {GITHUB_REPO}",
        "",
        f"> Tracked via LeetCode Sheet Checker | {sum(1 for p in problems if p.get('account_status') == 'Already solved')}/{len(problems)} Solved",
        "",
        "| # | Status | Problem Name | Topic | Difficulty | GitHub Repo |",
        "|---|---|---|---|---|---|"
    ]
    github_map = load_github_map()
    for idx, p in enumerate(problems, 1):
        slug = checker.slug_from_url(p.get('link', ''))
        gh = github_map.get(slug)
        is_solved = p.get('account_status') == 'Already solved'
        chk = "[x]" if is_solved else "[ ]"
        gh_link = f"[{gh['folder']}]({gh['url']})" if gh else ("Missing" if is_solved else "-")
        lines.append(f"| {idx} | {chk} | [{p.get('name')}]({p.get('link')}) | {p.get('topic')} | {p.get('difficulty')} | {gh_link} |")
    
    md_content = "\n".join(lines)
    return Response(md_content, mimetype='text/markdown', headers={"Content-disposition": "attachment; filename=DSA_PRACTICE_CHECKLIST.md"})

@app.route('/api/sync_github', methods=['POST'])
def api_sync_github():
    try:
        data = request.json or {} if request.is_json else {}
        platform = data.get('platform', 'all')
        counts = {}
        if platform in ('all', 'lc'):
            counts['lc'] = len(refresh_platform_github_map_for('lc'))
        if platform in ('all', 'cf') and get_platform_github_repo('cf'):
            counts['cf'] = len(refresh_platform_github_map_for('cf'))
        if platform in ('all', 'gfg') and get_platform_github_repo('gfg'):
            counts['gfg'] = len(refresh_platform_github_map_for('gfg'))
        total_cnt = sum(counts.values())
        return jsonify({'success': True, 'count': total_cnt, 'counts': counts})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/api/upload', methods=['POST'])
def api_upload():
    if 'file' not in request.files:
        return jsonify({'success': False, 'error': 'No file part in request'}), 400

    file = request.files['file']
    if file.filename == '':
        return jsonify({'success': False, 'error': 'No selected file'}), 400

    filepath = UPLOAD_FOLDER / file.filename
    file.save(filepath)

    try:
        new_problems = parse_uploaded_sheet(filepath)
        if not new_problems:
            return jsonify({'success': False, 'error': 'Could not find any questions in file'}), 400

        slugs, titles, _ = load_cached_submissions()
        if not slugs:
            creds = get_profile_credentials()
            if creds['has_leetcode']:
                try:
                    slugs, titles, total = checker.fetch_submissions(creds['leetcode_session'], creds['leetcode_csrf'])
                    save_cached_submissions(slugs, titles, total)
                except Exception:
                    pass

        existing_problems = load_store()
        existing_slugs = {checker.slug_from_url(p.get('link', '')) for p in existing_problems if checker.slug_from_url(p.get('link', ''))}
        existing_titles = {p.get('name', '').strip().lower() for p in existing_problems if p.get('name')}

        added = 0
        duplicates = 0

        for p in new_problems:
            p_slug = checker.slug_from_url(p.get('link', ''))
            p_title = p.get('name', '').strip().lower()

            if (p_slug and p_slug in existing_slugs) or (p_title and p_title in existing_titles):
                duplicates += 1
                continue

            status, matched_by = match_problem(p['name'], p['link'], slugs, titles)
            existing_problems.append({
                'sr_no': len(existing_problems) + 1,
                'name': p['name'],
                'link': p['link'],
                'topic': p['topic'],
                'difficulty': p['difficulty'],
                'account_status': status,
                'matched_by': matched_by,
                'starred': False,
                'notes': '',
                'stuck_reason': ''
            })
            if p_slug:
                existing_slugs.add(p_slug)
            if p_title:
                existing_titles.add(p_title)
            added += 1

        save_store(existing_problems)
        return jsonify({'success': True, 'added': added, 'duplicates': duplicates, 'total': len(existing_problems)})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/api/resync', methods=['POST'])
def api_resync():
    creds = get_profile_credentials()
    if not creds['has_leetcode']:
        return jsonify({
            'success': False,
            'needs_auth': True,
            'auth_type': 'leetcode',
            'error': 'LeetCode session cookies not configured for this profile. You can add your cookies in Profile Settings for automated sync, or mark questions as solved manually with 1 click.'
        }), 400
    try:
        session_cookie, csrf = creds['leetcode_session'], creds['leetcode_csrf']
        slugs, titles, total = checker.fetch_submissions(session_cookie, csrf)
        save_cached_submissions(slugs, titles, total)

        problems = load_store()
        for p in problems:
            status, matched_by = match_problem(p['name'], p['link'], slugs, titles)
            p['account_status'] = status
            p['matched_by'] = matched_by

        save_store(problems)
        solved = sum(1 for p in problems if p.get('account_status') == 'Already solved')
        return jsonify({'success': True, 'solved': solved, 'remaining': len(problems) - solved})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500


@app.route('/api/sync_settings', methods=['GET', 'POST'])
def api_sync_settings():
    settings = load_sync_settings()
    if request.method == 'GET':
        masked_token = '***' if os.environ.get('GITHUB_TOKEN') else ''
        return jsonify({
            'success': True,
            'settings': settings,
            'has_token': bool(os.environ.get('GITHUB_TOKEN')),
            'token_preview': masked_token
        })

    data = request.json or {}
    if 'auto_sync_enabled' in data:
        settings['auto_sync_enabled'] = bool(data['auto_sync_enabled'])
    if 'auto_commit_enabled' in data:
        settings['auto_commit_enabled'] = bool(data['auto_commit_enabled'])
    if 'github_token' in data and data['github_token'].strip():
        token = data['github_token'].strip()
        update_env_variable('GITHUB_TOKEN', token)

    save_sync_settings(settings)
    return jsonify({'success': True, 'settings': settings, 'has_token': bool(os.environ.get('GITHUB_TOKEN'))})

@app.route('/api/run_auto_sync', methods=['POST'])
def api_run_auto_sync():
    try:
        res = perform_full_sync(source='Manual Web Trigger')
        return jsonify({'success': True, 'result': res})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/api/webhook/sync', methods=['GET', 'POST'])
def api_webhook_sync():
    settings = load_sync_settings()
    configured_key = settings.get('webhook_key', 'sync_auto_prod_key')

    provided_key = request.args.get('key') or request.headers.get('X-Webhook-Key') or (request.json.get('key') if request.is_json else None)
    if configured_key and provided_key != configured_key:
        return jsonify({'success': False, 'error': 'Invalid or missing webhook key'}), 403

    source = request.args.get('source') or 'Webhook Trigger'
    res = perform_full_sync(source=source)
    return jsonify({'success': True, 'sync_result': res})

@app.route('/api/github/commit_problem', methods=['POST'])
def api_github_commit_problem():
    data = request.json or {}
    platform = data.get('platform', 'lc').strip().lower()
    identifier = str(data.get('identifier', '')).strip()
    slug = data.get('slug', '').strip()
    link = data.get('link', '').strip()

    if platform == 'lc':
        if not slug and link:
            slug = checker.slug_from_url(link)
    elif platform == 'cf':
        if not slug and data.get('title'):
            slug = re.sub(r'[^a-z0-9]+', '-', data['title'].lower()).strip('-')
        if not identifier and link:
            m = re.search(r'(?:problemset/problem|contest)/(\d+)/(?:problem/)?([A-Za-z]\d*)', link)
            if m:
                identifier = f"{m.group(1)}{m.group(2).upper()}"
    elif platform == 'gfg':
        if not slug and link:
            m = re.search(r'geeksforgeeks\.org/problems/([^/?#]+)', link, re.IGNORECASE)
            if m:
                slug = m.group(1).lower()
        if not slug and data.get('title'):
            slug = re.sub(r'[^a-z0-9]+', '-', data['title'].lower()).strip('-')

    if not slug:
        return jsonify({'success': False, 'error': 'Problem slug is required'}), 400

    title = data.get('title', slug.replace('-', ' ').title())
    topic = data.get('topic', 'DSA')
    difficulty = data.get('difficulty', 'Medium')
    cur = get_current_profile()
    lang = data.get('lang') or cur.get('default_language', 'java')

    creds = get_profile_credentials()
    token = creds['github_token']
    if not token:
        return jsonify({
            'success': False,
            'needs_token': True,
            'needs_auth': True,
            'auth_type': 'github',
            'error': 'GitHub Personal Access Token is required to push solution files into your repository. Please add your PAT in Profile Settings.'
        }), 400

    repo = get_platform_github_repo(platform)
    if not repo:
        plat_label = {'lc': 'LeetCode', 'cf': 'Codeforces', 'gfg': 'GeeksforGeeks'}.get(platform, platform)
        return jsonify({
            'success': False,
            'needs_repo': True,
            'error': f'Please configure your {plat_label} GitHub repository in Profile Settings before committing.'
        }), 400

    if platform == 'lc':
        details, _ = fetch_problem_details(slug)
        all_cache = load_all_problems_cache()
        slug_to_id = {v['slug']: int(v['id']) for v in all_cache.values() if 'slug' in v and 'id' in v}
        identifier = str((details.get('number') if details else None) or slug_to_id.get(slug) or 0)
        desc_html = details.get('content', '') if details else ''
        desc_clean = re.sub(r'</?(p|div|ul|ol|li)[^>]*>', '\n', desc_html)
        desc_clean = re.sub(r'<[^>]+>', '', desc_clean).strip()
        link = link or f"https://leetcode.com/problems/{slug}/"
    else:
        desc_clean = ""

    succ, msg, folder, folder_url = commit_platform_problem_to_github(
        platform=platform,
        identifier=identifier,
        slug=slug,
        title=title,
        topic=topic,
        difficulty=difficulty,
        link=link,
        token=token,
        repo=repo,
        lang=lang,
        desc_text=desc_clean,
    )
    if succ:
        refresh_platform_github_map_for(platform)
        return jsonify({'success': True, 'message': msg, 'folder': folder, 'url': folder_url})
    else:
        return jsonify({'success': False, 'error': msg}), 500

# ================= CODEFORCES API ROUTES =================

@app.route('/api/cf/sync', methods=['POST'])
def api_cf_sync():
    data = request.json or {} if request.is_json else {}
    cur = get_current_profile()
    handle = data.get('handle', '').strip() or cur.get('codeforces_handle', '').strip()
    if not handle:
        return jsonify({
            'success': False,
            'needs_handle': True,
            'error': 'Please enter your Codeforces handle in Profile Settings first.'
        }), 400

    res, err = fetch_cf_user_data(handle)
    if err:
        return jsonify({'success': False, 'error': err}), 400

    save_cf_info(res['user_info'])
    save_cf_solved(res['solved'])

    # Update queue status automatically for matching solved problems
    solved_ids = {str(x['id']).upper() for x in res['solved']}
    queue = load_cf_queue()
    for q in queue:
        if str(q.get('id', '')).upper() in solved_ids and q.get('account_status') != 'Not able to solve':
            q['account_status'] = 'Already solved'
    save_cf_queue(queue)

    # Refresh CF GitHub repo if configured
    if get_platform_github_repo('cf'):
        refresh_platform_github_map_for('cf')

    return jsonify({
        'success': True,
        'user_info': res['user_info'],
        'solved_count': len(res['solved'])
    })

@app.route('/api/cf/queue/add', methods=['POST'])
def api_cf_queue_add():
    data = request.json or {}
    query = data.get('query', '').strip()
    if not query:
        return jsonify({'success': False, 'error': 'Please enter a Codeforces problem ID (e.g. 1950A) or URL'}), 400

    details, err = fetch_cf_problem_details(query)
    if err or not details:
        return jsonify({'success': False, 'error': err or 'Problem not found'}), 404

    queue = load_cf_queue()
    for existing in queue:
        if str(existing.get('id', '')).upper() == str(details['id']).upper():
            return jsonify({'success': False, 'error': f"Problem {details['id']} ({details['title']}) is already in your Codeforces queue."}), 400

    solved_ids = {str(x.get('id', '')).upper() for x in load_cf_solved()}
    status = 'Already solved' if str(details['id']).upper() in solved_ids else 'Remaining'

    new_item = {
        'id': details['id'],
        'contest_id': details.get('contest_id', 0),
        'index': details.get('index', ''),
        'title': details['title'],
        'slug': details['slug'],
        'link': details['link'],
        'rating': details.get('rating'),
        'tags': details.get('tags', []),
        'topic': details.get('topic', 'Algorithms'),
        'account_status': status,
        'starred': False,
        'notes': '',
        'stuck_reason': '',
        'added_at': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    }
    queue.insert(0, new_item)
    save_cf_queue(queue)
    return jsonify({'success': True, 'problem': new_item})

@app.route('/api/cf/queue/generate', methods=['POST'])
def api_cf_queue_generate():
    data = request.json or {}
    min_r = int(data.get('min_rating', 800) or 800)
    max_r = int(data.get('max_rating', 1200) or 1200)
    tag = str(data.get('tag', '')).strip()
    count = min(50, max(5, int(data.get('count', 15) or 15)))

    queue = load_cf_queue()
    solved_ids = {str(x.get('id', '')).upper() for x in load_cf_solved()}
    queued_ids = {str(x.get('id', '')).upper() for x in queue}
    exclude = solved_ids | queued_ids

    picked = generate_cf_ladder(min_rating=min_r, max_rating=max_r, tag=tag, count=count, exclude_ids=exclude)
    if not picked:
        return jsonify({'success': False, 'error': 'No matching unsolved problems found for that rating/tag range.'}), 404

    now_str = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    added = 0
    for p in picked:
        queue.append({
            'id': p['id'],
            'contest_id': p.get('contest_id', 0),
            'index': p.get('index', ''),
            'title': p['title'],
            'slug': p['slug'],
            'link': p['link'],
            'rating': p.get('rating'),
            'tags': p.get('tags', []),
            'topic': p.get('topic', 'Algorithms'),
            'account_status': 'Remaining',
            'starred': False,
            'notes': '',
            'stuck_reason': '',
            'added_at': now_str
        })
        added += 1

    save_cf_queue(queue)
    return jsonify({'success': True, 'added': added, 'total': len(queue)})

@app.route('/api/cf/queue/toggle_status', methods=['POST'])
def api_cf_queue_toggle():
    data = request.json or {}
    pid = str(data.get('id', '')).upper()
    new_status = data.get('status')
    queue = load_cf_queue()
    for q in queue:
        if str(q.get('id', '')).upper() == pid:
            cur = q.get('account_status', 'Remaining')
            q['account_status'] = new_status or ('Remaining' if cur == 'Already solved' else 'Already solved')
            if q['account_status'] != 'Not able to solve':
                q['stuck_reason'] = ''
            save_cf_queue(queue)
            return jsonify({'success': True, 'status': q['account_status']})
    return jsonify({'success': False, 'error': 'Problem not found in queue'}), 404

@app.route('/api/cf/queue/toggle_star', methods=['POST'])
def api_cf_queue_star():
    data = request.json or {}
    pid = str(data.get('id', '')).upper()
    queue = load_cf_queue()
    for q in queue:
        if str(q.get('id', '')).upper() == pid:
            q['starred'] = not q.get('starred', False)
            save_cf_queue(queue)
            return jsonify({'success': True, 'starred': q['starred']})
    return jsonify({'success': False, 'error': 'Not found'}), 404

@app.route('/api/cf/queue/save_notes', methods=['POST'])
def api_cf_queue_notes():
    data = request.json or {}
    pid = str(data.get('id', '')).upper()
    notes = data.get('notes', '')
    queue = load_cf_queue()
    for q in queue:
        if str(q.get('id', '')).upper() == pid:
            q['notes'] = notes
            save_cf_queue(queue)
            return jsonify({'success': True})
    return jsonify({'success': False, 'error': 'Not found'}), 404

@app.route('/api/cf/queue/mark_stuck', methods=['POST'])
def api_cf_queue_stuck():
    data = request.json or {}
    pid = str(data.get('id', '')).upper()
    reason = data.get('reason', '').strip()
    is_reset = data.get('reset', False)
    queue = load_cf_queue()
    for q in queue:
        if str(q.get('id', '')).upper() == pid:
            if is_reset:
                q['account_status'] = 'Remaining'
                q['stuck_reason'] = ''
            else:
                q['account_status'] = 'Not able to solve'
                q['stuck_reason'] = reason
            save_cf_queue(queue)
            return jsonify({'success': True, 'status': q['account_status']})
    return jsonify({'success': False, 'error': 'Not found'}), 404

@app.route('/api/cf/queue/delete', methods=['POST'])
def api_cf_queue_delete():
    data = request.json or {}
    pid = str(data.get('id', '')).upper()
    queue = [q for q in load_cf_queue() if str(q.get('id', '')).upper() != pid]
    save_cf_queue(queue)
    return jsonify({'success': True})

# ================= GEEKSFORGEEKS API ROUTES =================

@app.route('/api/gfg/sync', methods=['POST'])
def api_gfg_sync():
    data = request.json or {} if request.is_json else {}
    cur = get_current_profile()
    handle = data.get('handle', '').strip() or cur.get('gfg_handle', '').strip()
    if not handle:
        return jsonify({
            'success': False,
            'needs_handle': True,
            'error': 'Please enter your GeeksforGeeks handle in Profile Settings first.'
        }), 400

    res, err = fetch_gfg_user_data(handle)
    if err or not res:
        return jsonify({'success': False, 'error': err or 'Failed to sync GFG profile'}), 400

    save_gfg_info(res['user_info'])
    save_gfg_solved(res['solved'])

    solved_slugs = {str(x['slug']).lower() for x in res['solved']}
    queue = load_gfg_queue()
    for q in queue:
        if str(q.get('slug', '')).lower() in solved_slugs and q.get('account_status') != 'Not able to solve':
            q['account_status'] = 'Already solved'
    save_gfg_queue(queue)

    if get_platform_github_repo('gfg'):
        refresh_platform_github_map_for('gfg')

    return jsonify({
        'success': True,
        'user_info': res['user_info'],
        'solved_count': len(res['solved'])
    })

@app.route('/api/gfg/queue/add', methods=['POST'])
def api_gfg_queue_add():
    data = request.json or {}
    query = data.get('query', '').strip()
    custom_diff = data.get('difficulty', '').strip()
    if not query:
        return jsonify({'success': False, 'error': 'Please enter a GeeksforGeeks problem URL, slug, or title'}), 400

    details, err = fetch_gfg_problem_details(query)
    if err or not details:
        return jsonify({'success': False, 'error': err or 'Could not parse problem'}), 400

    if custom_diff in ('School', 'Basic', 'Easy', 'Medium', 'Hard'):
        details['difficulty'] = custom_diff

    queue = load_gfg_queue()
    for existing in queue:
        if str(existing.get('slug', '')).lower() == str(details['slug']).lower():
            return jsonify({'success': False, 'error': f"'{details['title']}' is already in your GeeksforGeeks queue."}), 400

    solved_slugs = {str(x.get('slug', '')).lower() for x in load_gfg_solved()}
    status = 'Already solved' if str(details['slug']).lower() in solved_slugs else 'Remaining'

    new_item = {
        'id': details['slug'],
        'slug': details['slug'],
        'title': details['title'],
        'link': details['link'],
        'difficulty': details['difficulty'],
        'topic': details.get('topic', 'DSA'),
        'account_status': status,
        'starred': False,
        'notes': '',
        'stuck_reason': '',
        'added_at': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    }
    queue.insert(0, new_item)
    save_gfg_queue(queue)
    return jsonify({'success': True, 'problem': new_item})

@app.route('/api/gfg/queue/toggle_status', methods=['POST'])
def api_gfg_queue_toggle():
    data = request.json or {}
    slug = str(data.get('slug', '')).lower()
    new_status = data.get('status')
    queue = load_gfg_queue()
    for q in queue:
        if str(q.get('slug', '')).lower() == slug:
            cur = q.get('account_status', 'Remaining')
            q['account_status'] = new_status or ('Remaining' if cur == 'Already solved' else 'Already solved')
            if q['account_status'] != 'Not able to solve':
                q['stuck_reason'] = ''
            save_gfg_queue(queue)
            return jsonify({'success': True, 'status': q['account_status']})
    return jsonify({'success': False, 'error': 'Not found'}), 404

@app.route('/api/gfg/queue/toggle_star', methods=['POST'])
def api_gfg_queue_star():
    data = request.json or {}
    slug = str(data.get('slug', '')).lower()
    queue = load_gfg_queue()
    for q in queue:
        if str(q.get('slug', '')).lower() == slug:
            q['starred'] = not q.get('starred', False)
            save_gfg_queue(queue)
            return jsonify({'success': True, 'starred': q['starred']})
    return jsonify({'success': False, 'error': 'Not found'}), 404

@app.route('/api/gfg/queue/save_notes', methods=['POST'])
def api_gfg_queue_notes():
    data = request.json or {}
    slug = str(data.get('slug', '')).lower()
    notes = data.get('notes', '')
    queue = load_gfg_queue()
    for q in queue:
        if str(q.get('slug', '')).lower() == slug:
            q['notes'] = notes
            save_gfg_queue(queue)
            return jsonify({'success': True})
    return jsonify({'success': False, 'error': 'Not found'}), 404

@app.route('/api/gfg/queue/mark_stuck', methods=['POST'])
def api_gfg_queue_stuck():
    data = request.json or {}
    slug = str(data.get('slug', '')).lower()
    reason = data.get('reason', '').strip()
    is_reset = data.get('reset', False)
    queue = load_gfg_queue()
    for q in queue:
        if str(q.get('slug', '')).lower() == slug:
            if is_reset:
                q['account_status'] = 'Remaining'
                q['stuck_reason'] = ''
            else:
                q['account_status'] = 'Not able to solve'
                q['stuck_reason'] = reason
            save_gfg_queue(queue)
            return jsonify({'success': True, 'status': q['account_status']})
    return jsonify({'success': False, 'error': 'Not found'}), 404

@app.route('/api/gfg/queue/delete', methods=['POST'])
def api_gfg_queue_delete():
    data = request.json or {}
    slug = str(data.get('slug', '')).lower()
    queue = [q for q in load_gfg_queue() if str(q.get('slug', '')).lower() != slug]
    save_gfg_queue(queue)
    return jsonify({'success': True})

# ================= UNIFIED MULTI-PLATFORM SYNC =================

@app.route('/api/sync_all', methods=['POST'])
def api_sync_all():
    cur = get_current_profile()
    creds = get_profile_credentials()
    summary = {}

    if creds['has_leetcode']:
        try:
            slugs, titles, total = checker.fetch_submissions(creds['leetcode_session'], creds['leetcode_csrf'])
            save_cached_submissions(slugs, titles, total)
            problems = load_store()
            for p in problems:
                status, matched_by = match_problem(p['name'], p['link'], slugs, titles)
                p['account_status'] = status
                p['matched_by'] = matched_by
            save_store(problems)
            summary['leetcode'] = f"Synced ({total} submissions)"
        except Exception as e:
            summary['leetcode'] = f"Error: {e}"
    else:
        summary['leetcode'] = "Manual Mode (no cookies)"

    cf_handle = cur.get('codeforces_handle', '').strip()
    if cf_handle:
        cf_res, cf_err = fetch_cf_user_data(cf_handle)
        if cf_res:
            save_cf_info(cf_res['user_info'])
            save_cf_solved(cf_res['solved'])
            summary['codeforces'] = f"Synced ({len(cf_res['solved'])} solved)"
        else:
            summary['codeforces'] = f"Error: {cf_err}"
    else:
        summary['codeforces'] = "No handle set"

    gfg_handle = cur.get('gfg_handle', '').strip()
    if gfg_handle:
        gfg_res, gfg_err = fetch_gfg_user_data(gfg_handle)
        if gfg_res:
            save_gfg_info(gfg_res['user_info'])
            save_gfg_solved(gfg_res['solved'])
            summary['gfg'] = f"Synced ({len(gfg_res['solved'])} solved)"
        else:
            summary['gfg'] = f"Skipped/Blocked: {gfg_err}"
    else:
        summary['gfg'] = "No handle set"

    gh_counts = {}
    for plat in ('lc', 'cf', 'gfg'):
        if get_platform_github_repo(plat):
            gh_counts[plat] = len(refresh_platform_github_map_for(plat))
    summary['github'] = gh_counts

    return jsonify({'success': True, 'summary': summary})

@app.route('/download')
def download():
    if EXCEL_FILE.exists():
        return send_file(EXCEL_FILE, as_attachment=True, download_name='Nelsen DSA Practice Problems_ACCOUNT_CHECKED.xlsx')
    return "File not found", 404

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5050))
    host = '0.0.0.0' if os.environ.get('PORT') else '127.0.0.1'
    app.run(host=host, port=port, debug=False)
