import base64
import json
import re
import requests

LANG_CONFIG = {
    "java": {
        "label": "Java",
        "ext": "java",
        "comment": "//",
    },
    "cpp": {
        "label": "C++",
        "ext": "cpp",
        "comment": "//",
    },
    "python": {
        "label": "Python",
        "ext": "py",
        "comment": "#",
    },
    "javascript": {
        "label": "JavaScript",
        "ext": "js",
        "comment": "//",
    },
}


def normalize_lang_key(lang):
    l = str(lang or "java").strip().lower()
    if l in ("c++", "cpp", "gnu c++", "cxx"):
        return "cpp"
    if l in ("py", "python", "python3", "pypy"):
        return "python"
    if l in ("js", "javascript", "node", "nodejs"):
        return "javascript"
    return "java"


def build_folder_name(platform, identifier, slug):
    clean_slug = re.sub(r'[^a-z0-9-]+', '-', (slug or 'problem').lower()).strip('-') or 'problem'
    if platform == 'lc':
        try:
            num = int(identifier or 0)
            return f"{num:04d}-{clean_slug}" if num > 0 else clean_slug
        except Exception:
            return clean_slug
    elif platform == 'cf':
        pid = re.sub(r'[^A-Za-z0-9]+', '', str(identifier or '')).upper()
        return f"{pid}-{clean_slug}" if pid else clean_slug
    elif platform == 'gfg':
        if clean_slug.startswith("gfg-"):
            return clean_slug
        return f"gfg-{clean_slug}"
    return clean_slug


def generate_multi_lang_files(platform, identifier, slug, title, topic, difficulty, link, lang="java", desc_text=""):
    lang_key = normalize_lang_key(lang)
    cfg = LANG_CONFIG[lang_key]
    ext = cfg["ext"]
    cmt = cfg["comment"]
    folder_name = build_folder_name(platform, identifier, slug)

    platform_names = {
        "lc": "LeetCode",
        "cf": "Codeforces",
        "gfg": "GeeksforGeeks",
    }
    plat_label = platform_names.get(platform, "Practice")
    diff_label = str(difficulty or ("Rated" if platform == "cf" else "Medium"))
    topic_label = str(topic or "Algorithms")
    safe_link = link or "#"

    readme = f"# {identifier + '. ' if identifier and platform != 'gfg' else ''}{title}\n\n"
    readme += f"**Platform:** `{plat_label}`  \n"
    readme += f"**Difficulty / Rating:** `{diff_label}`  \n"
    readme += f"**Topics:** `{topic_label}`  \n"
    readme += f"**Problem URL:** [Open on {plat_label}]({safe_link})\n\n"
    if desc_text:
        readme += f"## Problem Statement\n\n{desc_text}\n\n"
    readme += f"## Solution\n\nRefer to `{folder_name}.{ext}` in this directory.\n"

    header = (
        f"{cmt} Platform: {plat_label}\n"
        f"{cmt} Problem: {title}\n"
        f"{cmt} Link: {safe_link}\n"
        f"{cmt} Difficulty/Rating: {diff_label}\n"
        f"{cmt} Topic: {topic_label}\n\n"
    )

    if lang_key == "java":
        if platform == "cf":
            body = (
                "import java.util.*;\nimport java.io.*;\n\n"
                "public class Main {\n"
                "    public static void main(String[] args) throws Exception {\n"
                "        // Solution synced via SyncCenter\n"
                "    }\n"
                "}\n"
            )
        else:
            body = (
                "class Solution {\n"
                "    // Solution synced via SyncCenter\n"
                "}\n"
            )
    elif lang_key == "cpp":
        if platform == "cf":
            body = (
                "#include <bits/stdc++.h>\nusing namespace std;\n\n"
                "int main() {\n"
                "    ios::sync_with_stdio(false);\n"
                "    cin.tie(nullptr);\n"
                "    // Solution synced via SyncCenter\n"
                "    return 0;\n"
                "}\n"
            )
        else:
            body = (
                "#include <bits/stdc++.h>\nusing namespace std;\n\n"
                "class Solution {\n"
                "public:\n"
                "    // Solution synced via SyncCenter\n"
                "};\n"
            )
    elif lang_key == "python":
        if platform == "cf":
            body = (
                "import sys\n\n"
                "def solve():\n"
                "    # Solution synced via SyncCenter\n"
                "    pass\n\n"
                "if __name__ == '__main__':\n"
                "    solve()\n"
            )
        else:
            body = (
                "class Solution:\n"
                "    # Solution synced via SyncCenter\n"
                "    pass\n"
            )
    else:  # javascript
        body = "// Solution synced via SyncCenter\nfunction solve() {\n}\n"

    return folder_name, ext, readme, header + body


def get_default_branch(repo, headers):
    try:
        r = requests.get(f"https://api.github.com/repos/{repo}", headers=headers, timeout=10)
        if r.status_code == 200:
            return r.json().get("default_branch", "main")
    except Exception:
        pass
    return "main"


def refresh_platform_github_map(repo, cache_file, platform="lc", token=None):
    if not repo or "/" not in repo:
        return {}
    headers = {"Accept": "application/vnd.github.v3+json", "User-Agent": "SyncCenter/1.0"}
    if token:
        headers["Authorization"] = f"token {token}"

    try:
        branch = get_default_branch(repo, headers)
        api_url = f"https://api.github.com/repos/{repo}/git/trees/{branch}?recursive=1"
        res = requests.get(api_url, headers=headers, timeout=15)
        if res.status_code == 200:
            data = res.json()
            all_paths = [item["path"] for item in data.get("tree", []) if item.get("type") in ("tree", "blob")]
            github_map = {}
            seen_top = set()
            for path in all_paths:
                top = path.split("/")[0]
                if not top or top.startswith(".") or top in seen_top:
                    continue
                seen_top.add(top)

                if platform == "lc":
                    m = re.match(r'^(\d+)-(.*)', top)
                    if m:
                        slug = m.group(2).lower()
                        github_map[slug] = {
                            "number": int(m.group(1)),
                            "folder": top,
                            "url": f"https://github.com/{repo}/tree/{branch}/{top}",
                        }
                elif platform == "cf":
                    # Match 1950A-slug or 1950A or 1950A_slug
                    m = re.match(r'^(\d+[A-Za-z]\d*)(?:[-_](.*))?', top)
                    if m:
                        pid = m.group(1).upper()
                        slug = (m.group(2) or pid).lower()
                        entry = {
                            "id": pid,
                            "folder": top,
                            "url": f"https://github.com/{repo}/tree/{branch}/{top}",
                        }
                        github_map[pid.lower()] = entry
                        github_map[slug] = entry
                elif platform == "gfg":
                    # Match gfg-slug or slug or file slug.java/.cpp
                    base = re.sub(r'\.(java|cpp|py|js)$', '', top, flags=re.IGNORECASE)
                    clean_key = re.sub(r'^gfg-', '', base.lower())
                    entry = {
                        "folder": top,
                        "url": f"https://github.com/{repo}/tree/{branch}/{top}",
                    }
                    github_map[clean_key] = entry
                    github_map[base.lower()] = entry

            with open(cache_file, "w", encoding="utf-8") as f:
                json.dump(github_map, f, indent=2)
            return github_map
    except Exception as e:
        print(f"Error refreshing GitHub tree for {repo} ({platform}):", e)

    if cache_file.exists():
        try:
            with open(cache_file, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}


def commit_platform_problem_to_github(
    platform, identifier, slug, title, topic, difficulty, link, token, repo, lang="java", desc_text=""
):
    if not token:
        return False, "GitHub Personal Access Token is required to commit directly to repository.", "", ""
    if not repo or "/" not in repo:
        return False, "Target GitHub repository is not configured for this platform. Please set it in Profile Settings.", "", ""

    folder_name, ext, readme_content, code_content = generate_multi_lang_files(
        platform, identifier, slug, title, topic, difficulty, link, lang=lang, desc_text=desc_text
    )

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github.v3+json",
        "User-Agent": "SyncCenter-MultiPlatform",
    }
    branch = get_default_branch(repo, headers)

    files = [
        (f"{folder_name}/README.md", readme_content, f"Add README for {folder_name}"),
        (f"{folder_name}/{folder_name}.{ext}", code_content, f"Add {ext} solution template for {folder_name}"),
    ]

    for file_path, file_content, commit_msg in files:
        url = f"https://api.github.com/repos/{repo}/contents/{file_path}"
        try:
            get_res = requests.get(url, headers=headers, params={"ref": branch}, timeout=10)
            sha = get_res.json().get("sha") if get_res.status_code == 200 else None
        except Exception:
            sha = None

        payload = {
            "message": commit_msg,
            "content": base64.b64encode(file_content.encode("utf-8")).decode("utf-8"),
            "branch": branch,
        }
        if sha:
            payload["sha"] = sha

        try:
            put_res = requests.put(url, json=payload, headers=headers, timeout=15)
            if put_res.status_code not in (200, 201):
                err_msg = put_res.json().get("message", put_res.text)
                return False, f"GitHub API error for {file_path} ({repo}): {err_msg}", "", ""
        except Exception as e:
            return False, f"Network error pushing to GitHub: {e}", "", ""

    folder_url = f"https://github.com/{repo}/tree/{branch}/{folder_name}"
    return True, f"Committed {folder_name} ({ext}) to {repo}", folder_name, folder_url
