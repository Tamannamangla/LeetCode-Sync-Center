import json
import re
import datetime
from pathlib import Path

try:
    from curl_cffi import requests as cffi_requests
    USE_CURL_CFFI = True
except ImportError:
    USE_CURL_CFFI = False
import requests as std_requests

BASE_DIR = Path(__file__).resolve().parent.parent


def _http_get(url, timeout=15, headers=None):
    hdrs = {
        "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
        "Accept": "text/html,application/json,*/*",
    }
    if headers:
        hdrs.update(headers)
    if USE_CURL_CFFI:
        return cffi_requests.get(url, headers=hdrs, impersonate="chrome120", timeout=timeout)
    return std_requests.get(url, headers=hdrs, timeout=timeout)


def _http_post(url, json_body=None, timeout=15, headers=None):
    hdrs = {
        "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
        "Accept": "application/json, text/plain, */*",
        "Content-Type": "application/json",
        "Origin": "https://www.geeksforgeeks.org",
        "Referer": "https://www.geeksforgeeks.org/",
    }
    if headers:
        hdrs.update(headers)
    if USE_CURL_CFFI:
        return cffi_requests.post(url, json=json_body or {}, headers=hdrs, impersonate="chrome120", timeout=timeout)
    return std_requests.post(url, json=json_body or {}, headers=hdrs, timeout=timeout)


def clean_gfg_slug(raw):
    s = re.sub(r'[^a-zA-Z0-9-]+', '-', (raw or '').strip().lower()).strip('-')
    return s or 'gfg-problem'


def title_from_gfg_slug(slug):
    # Strip trailing numeric GFG problem ID suffix like -1587115620 if present
    cleaned = re.sub(r'-\d{6,}$', '', slug)
    return cleaned.replace('-', ' ').title()


def parse_gfg_problem_query(query):
    """Extract (slug, link, title_guess) from a GFG URL, slug, or title."""
    q = str(query or '').strip()
    if not q:
        return None, None, None

    # URL like https://www.geeksforgeeks.org/problems/kadanes-algorithm-1587115620/1
    m = re.search(r'geeksforgeeks\.org/problems/([^/?#]+)', q, re.IGNORECASE)
    if m:
        slug = m.group(1).lower()
        link = q if q.startswith('http') else f"https://www.geeksforgeeks.org/problems/{slug}/1"
        return slug, link, title_from_gfg_slug(slug)

    # Slug vs title
    if ' ' not in q and '-' in q:
        slug = clean_gfg_slug(q)
        return slug, f"https://www.geeksforgeeks.org/problems/{slug}/1", title_from_gfg_slug(slug)

    slug = clean_gfg_slug(q)
    return slug, f"https://www.geeksforgeeks.org/problems/{slug}/1", q.strip()


def fetch_gfg_problem_details(query):
    """Resolve GFG URL, slug, or title into structured metadata with graceful fallback."""
    slug, link, title_guess = parse_gfg_problem_query(query)
    if not slug:
        return None, "Please enter a GeeksforGeeks problem URL, slug, or title."

    title = title_guess
    difficulty = "Medium"
    topic = "DSA"

    try:
        resp = _http_get(link, timeout=12)
        if resp.status_code == 200:
            html = resp.text
            # Try Next.js embedded data first
            next_match = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', html, re.DOTALL)
            if next_match:
                try:
                    nd = json.loads(next_match.group(1))
                    props = nd.get("props", {}).get("pageProps", {})
                    prob_data = props.get("initialState", {}).get("problem", {}) or props.get("problemData", {}) or {}
                    if isinstance(prob_data, dict):
                        title = prob_data.get("problem_name") or prob_data.get("title") or title
                        diff_raw = str(prob_data.get("difficulty") or "").strip()
                        if diff_raw:
                            difficulty = diff_raw.title()
                        tags = prob_data.get("tags", {})
                        if isinstance(tags, dict):
                            t_list = tags.get("topic_tags") or []
                            if t_list:
                                topic = str(t_list[0]).title()
                except Exception:
                    pass

            # Fallback HTML title tag
            if title == title_guess:
                t_m = re.search(r'<title>(.*?)</title>', html, re.IGNORECASE | re.DOTALL)
                if t_m:
                    raw_t = re.sub(r'\s*\|\s*(Practice|GeeksforGeeks).*$', '', t_m.group(1), flags=re.IGNORECASE).strip()
                    if raw_t and "just a moment" not in raw_t.lower() and "404" not in raw_t.lower():
                        title = raw_t
    except Exception:
        pass

    if difficulty not in ("School", "Basic", "Easy", "Medium", "Hard"):
        difficulty = "Medium"

    return {
        "id": slug,
        "slug": slug,
        "title": title,
        "link": link,
        "difficulty": difficulty,
        "topic": topic
    }, None


def _extract_next_data_user(html, clean_handle):
    """Parse GeeksforGeeks profile __NEXT_DATA__ JSON when available."""
    m = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', html, re.DOTALL)
    if not m:
        return None
    try:
        data = json.loads(m.group(1))
        page_props = data.get("props", {}).get("pageProps", {})
        user_info = page_props.get("userInfo") or page_props.get("userData") or {}
        if not user_info and not page_props.get("userSubmissionsInfo"):
            return None

        subs_info = page_props.get("userSubmissionsInfo") or {}
        solved_list = []
        diff_counts = {"School": 0, "Basic": 0, "Easy": 0, "Medium": 0, "Hard": 0}
        seen_slugs = set()

        for diff_key, items in subs_info.items():
            diff_label = str(diff_key).strip().title()
            if diff_label not in diff_counts:
                diff_label = "Medium"
            if isinstance(items, dict):
                iter_items = items.values()
            elif isinstance(items, list):
                iter_items = items
            else:
                iter_items = []
            for it in iter_items:
                if not isinstance(it, dict):
                    continue
                pname = it.get("pname") or it.get("name") or it.get("question") or ""
                pslug = it.get("slug") or clean_gfg_slug(pname)
                if not pname or pslug in seen_slugs:
                    continue
                seen_slugs.add(pslug)
                diff_counts[diff_label] += 1
                solved_list.append({
                    "id": pslug,
                    "title": pname,
                    "slug": pslug,
                    "link": f"https://www.geeksforgeeks.org/problems/{pslug}/1",
                    "difficulty": diff_label,
                    "topic": "DSA",
                    "lang": "Java"
                })

        total_solved = user_info.get("total_problems_solved") or len(solved_list) or sum(diff_counts.values())
        return {
            "user_info": {
                "handle": user_info.get("user_name") or clean_handle,
                "coding_score": int(user_info.get("score") or user_info.get("coding_score") or 0),
                "streak": int(user_info.get("pod_solved_longest_streak") or user_info.get("streak") or 0),
                "institute_rank": str(user_info.get("institute_rank") or "-"),
                "total_solved": int(total_solved or 0),
                "difficulty_counts": diff_counts,
                "last_synced": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            },
            "solved": solved_list
        }
    except Exception:
        return None


def _extract_rsc_profile_metrics(html):
    """Extract score, streak, and institute_rank from Next.js App Router profile HTML (/profile/<handle>)."""
    metrics = {}
    unescaped = html.replace('\\"', '"')
    m_score = re.search(r'"total_problems_solved":\s*(\d+).*?"score":\s*(\d+)|"score":\s*(\d+).*?"total_problems_solved":\s*(\d+)', unescaped)
    if m_score:
        metrics['coding_score'] = int(m_score.group(2) or m_score.group(3) or 0)
        metrics['total_solved'] = int(m_score.group(1) or m_score.group(4) or 0)
    else:
        m_s2 = re.search(r'"designation":[^,]*,"score":\s*(\d+)', unescaped)
        if m_s2:
            metrics['coding_score'] = int(m_s2.group(1))
    m_streak = re.search(r'"pod_solved_longest_streak":\s*(\d+)', unescaped)
    if m_streak:
        metrics['streak'] = int(m_streak.group(1))
    m_rank = re.search(r'"institute_rank":\s*"([^"]*)"', unescaped)
    if m_rank and m_rank.group(1):
        metrics['institute_rank'] = m_rank.group(1)
    return metrics


def fetch_gfg_user_data(handle):
    """Fetch public GeeksforGeeks profile metrics & solved problems with resilient fallbacks."""
    clean_handle = str(handle or '').strip()
    if not clean_handle:
        return None, "GeeksforGeeks handle is required"

    errors = []

    # Primary: Practice API submissions endpoint
    try:
        api_url = "https://practiceapi.geeksforgeeks.org/api/v1/user/problems/submissions/"
        r = _http_post(api_url, json_body={"handle": clean_handle, "requestType": "", "year": "", "month": ""}, timeout=12)
        if r.status_code == 200:
            payload = r.json()
            res = payload.get("result")
            if isinstance(res, dict) and res:
                solved_list = []
                diff_counts = {"School": 0, "Basic": 0, "Easy": 0, "Medium": 0, "Hard": 0}
                seen = set()
                for diff_key, probs_dict in res.items():
                    diff_label = str(diff_key).strip().title()
                    if diff_label not in diff_counts:
                        diff_label = "Medium"
                    if isinstance(probs_dict, dict):
                        for pid_key, p_val in probs_dict.items():
                            pname = p_val.get("pname") if isinstance(p_val, dict) else str(p_val)
                            pslug = (p_val.get("slug") if isinstance(p_val, dict) else None) or clean_gfg_slug(pname)
                            if not pname or pslug in seen:
                                continue
                            seen.add(pslug)
                            diff_counts[diff_label] += 1
                            solved_list.append({
                                "id": pslug,
                                "title": pname,
                                "slug": pslug,
                                "link": f"https://www.geeksforgeeks.org/problems/{pslug}/1",
                                "difficulty": diff_label,
                                "topic": "DSA",
                                "lang": "Java"
                            })

                # Also fetch profile page (/profile/<handle> then /user/<handle>/) for coding_score / streak
                coding_score = 0
                streak = 0
                inst_rank = "-"
                for prof_url in (
                    f"https://www.geeksforgeeks.org/profile/{clean_handle}",
                    f"https://www.geeksforgeeks.org/user/{clean_handle}/",
                ):
                    try:
                        prof_resp = _http_get(prof_url, timeout=10)
                        if prof_resp.status_code == 200:
                            nd_parsed = _extract_next_data_user(prof_resp.text, clean_handle)
                            if nd_parsed:
                                coding_score = nd_parsed["user_info"].get("coding_score", 0)
                                streak = nd_parsed["user_info"].get("streak", 0)
                                inst_rank = nd_parsed["user_info"].get("institute_rank", "-")
                                break
                            rsc = _extract_rsc_profile_metrics(prof_resp.text)
                            if rsc:
                                coding_score = rsc.get("coding_score", coding_score)
                                streak = rsc.get("streak", streak)
                                inst_rank = rsc.get("institute_rank", inst_rank)
                                break
                    except Exception:
                        pass

                return {
                    "user_info": {
                        "handle": clean_handle,
                        "coding_score": coding_score,
                        "streak": streak,
                        "institute_rank": inst_rank,
                        "total_solved": len(solved_list),
                        "difficulty_counts": diff_counts,
                        "last_synced": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    },
                    "solved": solved_list
                }, None
    except Exception as e:
        errors.append(f"GFG API: {e}")

    # Fallback: Direct public profile HTML parse
    for prof_url in (
        f"https://www.geeksforgeeks.org/profile/{clean_handle}",
        f"https://www.geeksforgeeks.org/user/{clean_handle}/",
    ):
        try:
            resp = _http_get(prof_url, timeout=15)
            if resp.status_code == 200:
                parsed = _extract_next_data_user(resp.text, clean_handle)
                if parsed:
                    return parsed, None
                rsc = _extract_rsc_profile_metrics(resp.text)
                if rsc and ("coding_score" in rsc or "total_solved" in rsc):
                    return {
                        "user_info": {
                            "handle": clean_handle,
                            "coding_score": rsc.get("coding_score", 0),
                            "streak": rsc.get("streak", 0),
                            "institute_rank": rsc.get("institute_rank", "-"),
                            "total_solved": rsc.get("total_solved", 0),
                            "difficulty_counts": {"School": 0, "Basic": 0, "Easy": 0, "Medium": 0, "Hard": 0},
                            "last_synced": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        },
                        "solved": []
                    }, None
        except Exception as e:
            errors.append(f"GFG profile fetch error: {e}")

    return None, " | ".join(errors) or "Could not fetch GeeksforGeeks profile (you can still track GFG problems manually)."
