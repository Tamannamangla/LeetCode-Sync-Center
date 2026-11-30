import re
import json
from pathlib import Path
from curl_cffi import requests

BASE_DIR = Path(__file__).resolve().parent
ALL_PROBLEMS_CACHE = BASE_DIR / "leetcode_all_problems_cache.json"

def get_problems_index():
    if ALL_PROBLEMS_CACHE.exists():
        try:
            with open(ALL_PROBLEMS_CACHE, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            pass
    
    # Fetch and cache
    try:
        s = requests.Session(impersonate='chrome120')
        r = s.get('https://leetcode.com/api/problems/all/', timeout=15)
        if r.status_code == 200:
            data = r.json()
            lookup = {}
            for p in data.get('stat_status_pairs', []):
                num = p['stat']['frontend_question_id']
                diff_map = {1: 'Easy', 2: 'Medium', 3: 'Hard'}
                lookup[str(num)] = {
                    'id': num,
                    'title': p['stat']['question__title'],
                    'slug': p['stat']['question__title_slug'],
                    'difficulty': diff_map.get(p['difficulty']['level'], 'Medium'),
                    'paid_only': p.get('paid_only', False)
                }
            with open(ALL_PROBLEMS_CACHE, 'w', encoding='utf-8') as f:
                json.dump(lookup, f)
            return lookup
    except Exception as e:
        print("Error building LeetCode index:", e)
    return {}

def fetch_problem_details(query):
    query_str = str(query).strip()
    slug = None
    number = None

    index = get_problems_index()

    # 1. Check if numeric
    if query_str.isdigit():
        number = int(query_str)
        if query_str in index:
            slug = index[query_str]['slug']
    # 2. Check if URL
    elif 'leetcode.com/problems/' in query_str:
        m = re.search(r'leetcode\.com/problems/([^/]+)', query_str)
        if m:
            slug = m.group(1).lower()
    else:
        # Check if slug matches index
        q_lower = query_str.lower().strip()
        for k, v in index.items():
            if v['slug'] == q_lower:
                slug = q_lower
                number = int(k)
                break
        if not slug:
            slug = q_lower

    if not slug:
        return None, f"Could not find problem #{query_str} on LeetCode."

    # Fetch rich metadata and description via GraphQL
    try:
        s = requests.Session(impersonate='chrome120')
        gql = """
        query questionContent($titleSlug: String!) {
          question(titleSlug: $titleSlug) {
            questionId
            questionFrontendId
            title
            titleSlug
            content
            difficulty
            topicTags {
              name
            }
          }
        }
        """
        r = s.post('https://leetcode.com/graphql', json={'query': gql, 'variables': {'titleSlug': slug}}, timeout=12)
        if r.status_code == 200:
            data = r.json()
            q = data.get('data', {}).get('question', {})
            if not q:
                return None, f"Problem '{slug}' not found on LeetCode."
            
            tags = [t['name'] for t in q.get('topicTags', [])]
            primary_topic = tags[0] if tags else 'General'
            frontend_id = int(q.get('questionFrontendId') or number or 0)

            return {
                'number': frontend_id,
                'title': q.get('title'),
                'slug': q.get('titleSlug'),
                'link': f"https://leetcode.com/problems/{q.get('titleSlug')}/",
                'difficulty': q.get('difficulty', 'Medium'),
                'topic': primary_topic,
                'tags': tags,
                'content': q.get('content') or '<p>No description provided by LeetCode.</p>'
            }, None
        return None, f"LeetCode GraphQL returned error status {r.status_code}"
    except Exception as e:
        return None, f"Network error connecting to LeetCode: {e}"

if __name__ == '__main__':
    res, err = fetch_problem_details('15')
    print('Result:', res['number'], res['title'] if res else err)
