import json
import re
import time
import datetime
from pathlib import Path
import requests

BASE_DIR = Path(__file__).resolve().parent.parent
CF_PROBLEMS_CACHE = BASE_DIR / "codeforces_problems_cache.json"
CF_API_BASE = "https://codeforces.com/api"

_LAST_CF_CALL = 0.0


def _cf_get(endpoint, params=None, timeout=15):
    """Polite Codeforces API GET wrapper honoring >=1s gap between requests."""
    global _LAST_CF_CALL
    elapsed = time.time() - _LAST_CF_CALL
    if elapsed < 1.05:
        time.sleep(1.05 - elapsed)
    _LAST_CF_CALL = time.time()

    url = f"{CF_API_BASE}/{endpoint}"
    headers = {"User-Agent": "SyncCenter-MultiPlatform-Tracker/1.0"}
    resp = requests.get(url, params=params or {}, headers=headers, timeout=timeout)
    if resp.status_code == 429:
        time.sleep(2.0)
        _LAST_CF_CALL = time.time()
        resp = requests.get(url, params=params or {}, headers=headers, timeout=timeout)

    data = resp.json()
    if data.get("status") != "OK":
        raise RuntimeError(data.get("comment") or f"Codeforces API error (HTTP {resp.status_code})")
    return data.get("result")


def slugify_cf_title(name):
    s = re.sub(r'[^a-zA-Z0-9]+', '-', (name or '').strip().lower()).strip('-')
    return s or 'problem'


def parse_cf_problem_query(query):
    """Extract (contest_id, index, problem_id) from inputs like '1950A', '1950/A', or CF URLs."""
    q = str(query or '').strip()
    if not q:
        return None

    # URL patterns: /problemset/problem/1950/A or /contest/1950/problem/A
    m = re.search(r'(?:problemset/problem|contest)/(\d+)/(?:problem/)?([A-Za-z]\d*)', q, re.IGNORECASE)
    if m:
        cid, idx = int(m.group(1)), m.group(2).upper()
        return cid, idx, f"{cid}{idx}"

    # Shorthand like 1950A, 1950-A, 1950/A, 1950 A
    m = re.match(r'^(\d+)\s*[-/]?\s*([A-Za-z]\d*)$', q)
    if m:
        cid, idx = int(m.group(1)), m.group(2).upper()
        return cid, idx, f"{cid}{idx}"

    return None


def get_cf_problems_index(force_refresh=False):
    """Load or fetch global Codeforces problemset index, cached for 24h."""
    if not force_refresh and CF_PROBLEMS_CACHE.exists():
        try:
            age = time.time() - CF_PROBLEMS_CACHE.stat().st_mtime
            with open(CF_PROBLEMS_CACHE, 'r', encoding='utf-8') as f:
                cached = json.load(f)
            if cached and age < 86400:
                return cached
        except Exception:
            pass

    try:
        result = _cf_get("problemset.problems", timeout=25)
        problems = result.get("problems", [])
        lookup = {}
        for p in problems:
            cid = p.get("contestId")
            idx = str(p.get("index", "")).upper()
            if not cid or not idx:
                continue
            pid = f"{cid}{idx}"
            tags = p.get("tags", [])
            lookup[pid] = {
                "id": pid,
                "contest_id": cid,
                "index": idx,
                "title": p.get("name", pid),
                "slug": slugify_cf_title(p.get("name", pid)),
                "rating": p.get("rating"),
                "tags": tags,
                "topic": tags[0].title() if tags else "Algorithms",
                "link": f"https://codeforces.com/problemset/problem/{cid}/{idx}"
            }
        with open(CF_PROBLEMS_CACHE, 'w', encoding='utf-8') as f:
            json.dump(lookup, f)
        return lookup
    except Exception as e:
        print("Error fetching Codeforces problemset index:", e)
        if CF_PROBLEMS_CACHE.exists():
            try:
                with open(CF_PROBLEMS_CACHE, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except Exception:
                pass
    return {}


def fetch_cf_problem_details(query):
    """Resolve a Codeforces problem ID or URL into structured problem metadata."""
    parsed = parse_cf_problem_query(query)
    index = get_cf_problems_index()

    if parsed:
        cid, idx, pid = parsed
        if pid in index:
            return index[pid], None
        # Try refreshing cache once if not found
        index = get_cf_problems_index(force_refresh=True)
        if pid in index:
            return index[pid], None
        return {
            "id": pid,
            "contest_id": cid,
            "index": idx,
            "title": f"Codeforces {pid}",
            "slug": pid.lower(),
            "rating": None,
            "tags": ["Competitive Programming"],
            "topic": "Competitive Programming",
            "link": f"https://codeforces.com/problemset/problem/{cid}/{idx}"
        }, None

    # Fallback: title search in cached problemset
    q_low = str(query or '').strip().lower()
    if q_low and index:
        for p in index.values():
            if p.get("title", "").lower() == q_low:
                return p, None
        for p in index.values():
            if q_low in p.get("title", "").lower():
                return p, None

    return None, f"Could not resolve Codeforces problem '{query}'. Try an ID like 1950A or a problem URL."


def clean_cf_lang(lang_str):
    l = (lang_str or '').lower()
    if 'java' in l and 'javascript' not in l:
        return 'Java'
    if 'c++' in l or 'gnu c++' in l or 'clang++' in l:
        return 'C++'
    if 'python' in l or 'pypy' in l:
        return 'Python'
    if 'javascript' in l or 'node' in l:
        return 'JavaScript'
    if 'rust' in l:
        return 'Rust'
    if 'go' in l:
        return 'Go'
    if 'kotlin' in l:
        return 'Kotlin'
    if 'c#' in l:
        return 'C#'
    if 'gnu c' in l:
        return 'C'
    return lang_str or 'Other'


def fetch_cf_user_data(handle):
    """Fetch user rating/rank and all unique solved problems from Codeforces official API."""
    clean_handle = str(handle or '').strip()
    if not clean_handle:
        return None, "Codeforces handle is required"

    try:
        info_list = _cf_get("user.info", params={"handles": clean_handle})
        user_raw = info_list[0] if info_list else {}
        user_info = {
            "handle": user_raw.get("handle", clean_handle),
            "rating": user_raw.get("rating", 0),
            "max_rating": user_raw.get("maxRating", 0),
            "rank": (user_raw.get("rank") or "Unrated").title(),
            "max_rank": (user_raw.get("maxRank") or "Unrated").title(),
            "avatar": user_raw.get("titlePhoto", ""),
            "last_synced": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }

        subs = _cf_get("user.status", params={"handle": clean_handle, "from": 1, "count": 5000})
        solved_map = {}
        for sub in subs:
            if sub.get("verdict") != "OK":
                continue
            prob = sub.get("problem", {})
            cid = prob.get("contestId")
            idx = str(prob.get("index", "")).upper()
            name = prob.get("name", "")
            if not name:
                continue
            pid = f"{cid}{idx}" if cid and idx else slugify_cf_title(name)
            ts = int(sub.get("creationTimeSeconds") or 0)
            tags = prob.get("tags", [])
            rating = prob.get("rating")
            lang_clean = clean_cf_lang(sub.get("programmingLanguage", ""))

            # Keep latest accepted submission or fill metadata
            if pid not in solved_map or ts > solved_map[pid]["timestamp"]:
                dt_str = datetime.datetime.fromtimestamp(ts).strftime("%Y-%m-%d") if ts else "-"
                solved_map[pid] = {
                    "id": pid,
                    "contest_id": cid or 0,
                    "index": idx,
                    "title": name,
                    "slug": slugify_cf_title(name),
                    "link": f"https://codeforces.com/problemset/problem/{cid}/{idx}" if cid and idx else f"https://codeforces.com/problemset",
                    "rating": rating,
                    "tags": tags,
                    "topic": tags[0].title() if tags else "Algorithms",
                    "lang": lang_clean,
                    "timestamp": ts,
                    "time": dt_str
                }

        solved_list = sorted(solved_map.values(), key=lambda x: -x.get("timestamp", 0))
        return {"user_info": user_info, "solved": solved_list}, None
    except Exception as e:
        return None, str(e)


def generate_cf_ladder(min_rating=800, max_rating=1200, tag='', count=20, exclude_ids=None):
    """Generate a curated Codeforces practice batch from the cached problemset."""
    index = get_cf_problems_index()
    if not index:
        return []

    exclude_set = {str(x).upper() for x in (exclude_ids or set())}
    tag_low = str(tag or '').strip().lower()

    candidates = []
    for pid, p in index.items():
        if pid.upper() in exclude_set:
            continue
        r = p.get("rating")
        if r is None:
            continue
        if r < min_rating or r > max_rating:
            continue
        if tag_low and tag_low != 'all':
            p_tags = [t.lower() for t in p.get("tags", [])]
            if tag_low not in p_tags:
                continue
        candidates.append(p)

    # Sort newest/highest contestId first within rating bands so problems are modern and clean
    candidates.sort(key=lambda x: (x.get("rating", 0), -x.get("contest_id", 0)))
    if len(candidates) <= count:
        return candidates

    # Spread evenly across rating spectrum
    step = max(1, len(candidates) // count)
    picked = candidates[::step][:count]
    return picked
