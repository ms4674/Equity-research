"""Collect live, machine-readable metrics for each harness.

Writes data/github_metrics.json and data/registry_downloads.json.
Requires the `gh` CLI (authenticated, read-only is enough) and network access
to api.npmjs.org and pypistats.org.
"""

import datetime as dt
import json
import pathlib
import re
import subprocess
import time
import urllib.parse
import urllib.request

HERE = pathlib.Path(__file__).parent
DATA = HERE / "data"

# harness key -> GitHub repo. Muse Code is distributed as a closed binary and has no repo.
REPOS = {
    "claude_code": "anthropics/claude-code",
    "codex_cli": "openai/codex",
    "antigravity_cli": "google-antigravity/antigravity-cli",
    "gemini_cli": "google-gemini/gemini-cli",
    "grok_build": "xai-org/grok-build",
    "deepseek_harness": "deepseek-ai/deepseek-harness",
    "qwen_code": "QwenLM/qwen-code",
    "kimi_code": "MoonshotAI/kimi-code",
    "zcode": "zai-org/ZCode",
    "mistral_vibe": "mistralai/mistral-vibe",
}

NPM = {
    "claude_code": "@anthropic-ai/claude-code",
    "codex_cli": "@openai/codex",
    "gemini_cli": "@google/gemini-cli",
    "deepseek_harness": "@deepseek-ai/dsh",
    "qwen_code": "@qwen-code/qwen-code",
    "kimi_code": "@moonshot-ai/kimi-code",
}
PYPI = {"mistral_vibe": "mistral-vibe"}

QUERY = """
query($owner:String!,$name:String!,$since30:GitTimestamp!,$since90:GitTimestamp!){
  repository(owner:$owner,name:$name){
    nameWithOwner createdAt pushedAt isArchived diskUsage
    stargazerCount forkCount
    watchers{totalCount}
    licenseInfo{spdxId}
    primaryLanguage{name}
    openIssues:issues(states:OPEN){totalCount}
    closedIssues:issues(states:CLOSED){totalCount}
    openPRs:pullRequests(states:OPEN){totalCount}
    mergedPRs:pullRequests(states:MERGED){totalCount}
    latestRelease{tagName publishedAt}
    defaultBranchRef{name target{... on Commit{
      all:history{totalCount}
      d30:history(since:$since30){totalCount}
      d90:history(since:$since90){totalCount}
    }}}
  }
}
"""


RELEASES_QUERY = """
query($owner:String!,$name:String!,$after:String){
  repository(owner:$owner,name:$name){
    releases(first:100,after:$after,orderBy:{field:CREATED_AT,direction:DESC}){
      nodes{publishedAt isPrerelease}
      pageInfo{hasNextPage endCursor}
    }
  }
}
"""


def gh(*args, attempts=4):
    for attempt in range(attempts):
        out = subprocess.run(["gh", "api", *args], capture_output=True, text=True)
        if out.returncode == 0:
            return out.stdout
        if attempt < attempts - 1 and re.search(r"HTTP 50\d|timeout", out.stderr):
            time.sleep(2 ** (attempt + 1))
            continue
        raise RuntimeError(f"gh api {' '.join(args)[:120]} failed: {out.stderr.strip()}")


def last_page(path):
    """Total item count for a REST list endpoint, read from the Link header at per_page=1."""
    sep = "&" if "?" in path else "?"
    raw = gh("-i", f"{path}{sep}per_page=1")
    head, _, body = raw.partition("\r\n\r\n")
    if not body:
        head, _, body = raw.partition("\n\n")
    m = re.search(r'[?&]page=(\d+)>; rel="last"', head)
    if m:
        return int(m.group(1))
    return len(json.loads(body))


def releases_since(repo, cutoff):
    """(stable, prerelease) counts for releases published on or after cutoff."""
    # GraphQL rather than REST: the REST payload embeds every asset and times out on openai/codex.
    owner, name = repo.split("/")
    stable = pre = 0
    after = None
    for _ in range(30):
        args = ["graphql", "-F", f"owner={owner}", "-F", f"name={name}", "-f", f"query={RELEASES_QUERY}"]
        if after:
            args += ["-F", f"after={after}"]
        rel = json.loads(gh(*args))["data"]["repository"]["releases"]
        older = 0
        for r in rel["nodes"]:
            published = r.get("publishedAt")
            if not published:
                continue
            if dt.datetime.fromisoformat(published.replace("Z", "+00:00")) >= cutoff:
                if r["isPrerelease"]:
                    pre += 1
                else:
                    stable += 1
            else:
                older += 1
        if not rel["pageInfo"]["hasNextPage"] or (rel["nodes"] and older == len(rel["nodes"])):
            break
        after = rel["pageInfo"]["endCursor"]
    return stable, pre


def http_json(url):
    req = urllib.request.Request(url, headers={"User-Agent": "harness-comparison/1.0"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        return json.load(resp)


def main():
    now = dt.datetime.now(dt.timezone.utc)
    since30 = (now - dt.timedelta(days=30)).strftime("%Y-%m-%dT%H:%M:%SZ")
    since90 = (now - dt.timedelta(days=90)).strftime("%Y-%m-%dT%H:%M:%SZ")
    cutoff90 = now - dt.timedelta(days=90)

    github = {"collected_at_utc": now.strftime("%Y-%m-%dT%H:%M:%SZ"), "repos": {}}
    for key, repo in REPOS.items():
        owner, name = repo.split("/")
        r = json.loads(
            gh("graphql", "-F", f"owner={owner}", "-F", f"name={name}",
               "-F", f"since30={since30}", "-F", f"since90={since90}", "-f", f"query={QUERY}")
        )["data"]["repository"]
        hist = (r["defaultBranchRef"] or {}).get("target") or {}
        stable90, pre90 = releases_since(repo, cutoff90)
        github["repos"][key] = {
            "repo": r["nameWithOwner"],
            "created_at": r["createdAt"],
            "pushed_at": r["pushedAt"],
            "archived": r["isArchived"],
            "disk_usage_kb": r["diskUsage"],
            "stars": r["stargazerCount"],
            "forks": r["forkCount"],
            "watchers": r["watchers"]["totalCount"],
            "license": (r["licenseInfo"] or {}).get("spdxId"),
            "primary_language": (r["primaryLanguage"] or {}).get("name"),
            "open_issues": r["openIssues"]["totalCount"],
            "closed_issues": r["closedIssues"]["totalCount"],
            "open_prs": r["openPRs"]["totalCount"],
            "merged_prs": r["mergedPRs"]["totalCount"],
            "commits_total": (hist.get("all") or {}).get("totalCount"),
            "commits_30d": (hist.get("d30") or {}).get("totalCount"),
            "commits_90d": (hist.get("d90") or {}).get("totalCount"),
            "contributors": last_page(f"repos/{repo}/contributors?anon=true"),
            "releases_total": last_page(f"repos/{repo}/releases"),
            "stable_releases_90d": stable90,
            "prereleases_90d": pre90,
            "latest_release_tag": (r["latestRelease"] or {}).get("tagName"),
            "latest_release_at": (r["latestRelease"] or {}).get("publishedAt"),
        }
        print(key, github["repos"][key]["stars"])

    registry = {"collected_at_utc": github["collected_at_utc"], "npm": {}, "pypi": {}}
    for key, pkg in NPM.items():
        quoted = urllib.parse.quote(pkg, safe="@")
        entry = {"package": pkg}
        for period in ("last-week", "last-month"):
            try:
                entry[period] = http_json(f"https://api.npmjs.org/downloads/point/{period}/{quoted}")["downloads"]
            except Exception as exc:
                entry[period] = None
                entry[f"{period}_error"] = str(exc)
        try:
            meta = http_json(f"https://registry.npmjs.org/{quoted}/latest")
            entry["latest_version"] = meta.get("version")
        except Exception as exc:
            entry["latest_version_error"] = str(exc)
        registry["npm"][key] = entry
        print("npm", pkg, entry.get("last-week"))
    for key, pkg in PYPI.items():
        entry = {"package": pkg}
        try:
            recent = http_json(f"https://pypistats.org/api/packages/{pkg}/recent")["data"]
            entry["last-week"] = recent["last_week"]
            entry["last-month"] = recent["last_month"]
        except Exception as exc:
            entry["error"] = str(exc)
        try:
            entry["latest_version"] = http_json(f"https://pypi.org/pypi/{pkg}/json")["info"]["version"]
        except Exception as exc:
            entry["latest_version_error"] = str(exc)
        registry["pypi"][key] = entry
        print("pypi", pkg, entry.get("last-week"))

    DATA.mkdir(exist_ok=True)
    (DATA / "github_metrics.json").write_text(json.dumps(github, indent=2) + "\n")
    (DATA / "registry_downloads.json").write_text(json.dumps(registry, indent=2) + "\n")


if __name__ == "__main__":
    main()
