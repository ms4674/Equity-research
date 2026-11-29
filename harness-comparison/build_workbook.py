"""Build the frontier-lab harness comparison workbook.

Quantities in data/github_metrics.json and data/registry_downloads.json are
collected by collect_metrics.py. Everything else is transcribed from the
vendor pages named in the Sources sheet, read on 2026-11-29. A blank feature
cell means those pages did not say, which is not evidence of absence.
"""

import json
import pathlib

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = pathlib.Path(__file__).parent
OUT = HERE / "frontier-lab-harnesses-2026-11-29.xlsx"

NAVY = "1F4E79"
TEAL = "0F6E6B"
AMBER = "C47D12"
RED = "8C2F2F"
GREEN = "1E7A46"
SLATE = "334155"
PALE = "F4F7FB"
PALE_TEAL = "E5F4F3"
PALE_AMBER = "FEF6E8"
PALE_GREEN = "E7F6EE"
PALE_RED = "FDECEC"
GREY = "F1F5F9"
WHITE = "FFFFFF"
LINE = "D6DEE8"

thin = Border(
    left=Side(style="thin", color=LINE),
    right=Side(style="thin", color=LINE),
    top=Side(style="thin", color=LINE),
    bottom=Side(style="thin", color=LINE),
)
fill_navy = PatternFill("solid", fgColor=NAVY)
fill_teal = PatternFill("solid", fgColor=TEAL)
fill_pale = PatternFill("solid", fgColor=PALE)
fill_grey = PatternFill("solid", fgColor=GREY)
fill_amber = PatternFill("solid", fgColor=PALE_AMBER)
fill_green = PatternFill("solid", fgColor=PALE_GREEN)
fill_white = PatternFill("solid", fgColor=WHITE)
font_white = Font(name="Calibri", bold=True, color=WHITE, size=11)
font_header = Font(name="Calibri", bold=True, color=WHITE, size=10)
font_base = Font(name="Calibri", size=10, color="1A1A1A")
font_bold = Font(name="Calibri", size=10, color="1A1A1A", bold=True)
font_small = Font(name="Calibri", size=9, color="475569")
font_title = Font(name="Calibri", size=18, bold=True, color=NAVY)
font_h2 = Font(name="Calibri", size=13, bold=True, color=NAVY)
wrap = Alignment(wrap_text=True, vertical="center", horizontal="left")
wrap_c = Alignment(wrap_text=True, vertical="center", horizontal="center")
left = Alignment(vertical="center", horizontal="left", wrap_text=True)

# status, note. Y documented present, P documented with a limit, N documented
# absent, "" not stated in the pages read.
FEATURES = [
    ("plan_mode", "Plan mode (edits blocked until approved)"),
    ("subagents", "Subagents with their own context"),
    ("parallel", "Parallel agents or sessions"),
    ("hooks", "Lifecycle hooks"),
    ("mcp", "MCP client"),
    ("skills", "Skills / reusable skill bundles"),
    ("plugins", "Plugins, extensions, or a marketplace"),
    ("slash", "User-defined slash commands or prompts"),
    ("agents_md", "Reads AGENTS.md"),
    ("headless", "Headless mode for scripts and CI"),
    ("sdk", "SDK or a protocol to drive the agent"),
    ("acp", "Agent Client Protocol"),
    ("ide", "First-party IDE extension"),
    ("desktop", "First-party desktop app"),
    ("web", "Web or cloud agent (runs off the user's machine)"),
    ("mobile", "First-party mobile use"),
    ("memory", "Memory across sessions"),
    ("worktrees", "Built-in git worktrees"),
    ("sandbox", "OS-level sandbox for commands"),
    ("checkpoints", "Checkpoints or rewind"),
    ("compaction", "Context compaction"),
    ("web_search", "Built-in web search or fetch"),
    ("computer", "Browser or computer use"),
    ("media_in", "Image or video input"),
    ("scheduled", "Scheduled or recurring runs"),
    ("review", "Built-in code review"),
    ("byo_model", "Models other than the vendor's, or a local model"),
    ("windows", "Runs on Windows"),
    ("oss", "Source published under an OSI licence"),
    ("opt_out", "Documented telemetry or training opt-out"),
    ("enterprise", "SSO, admin policy, or audit logs"),
    ("free", "A free way to use it"),
]

F = {
    "claude": {
        "plan_mode": ("P", "Overview says it plans the approach, and the VS Code extension has plan review. No statement that edits are blocked."),
        "subagents": ("Y", "Overview: a lead agent assigns subtasks and merges results. Docs index links 'a harness for every task' on subagent workflows."),
        "parallel": ("Y", "Overview: spawn several agents at once, plus background agents and parallel web sessions."),
        "hooks": ("Y", "Overview: hooks run shell commands before or after actions."),
        "mcp": ("Y", "Overview: MCP quickstart for Drive, Jira, Slack, and custom servers."),
        "skills": ("Y", "Overview: skills package repeatable workflows such as /review-pr."),
        "plugins": ("Y", "README points at the plugins directory and claude-plugins-official."),
        "slash": ("Y", "Overview treats skills as shared slash workflows."),
        "agents_md": ("Y", "Overview: an existing AGENTS.md is read in place of CLAUDE.md."),
        "headless": ("Y", "Overview: claude -p for pipes, CI, and scripts."),
        "sdk": ("Y", "Overview: Agent SDK drives the same tools programmatically."),
        "ide": ("Y", "Overview: first-party VS Code and JetBrains plugins."),
        "desktop": ("Y", "Overview: desktop app for macOS, Windows x64 and ARM64; Linux beta via apt."),
        "web": ("Y", "Overview: claude.ai/code runs tasks in the browser, including repos not on the machine."),
        "mobile": ("Y", "Overview: Claude iOS and Android apps, Remote Control, and claude --teleport."),
        "memory": ("Y", "Overview: auto memory saved across sessions."),
        "web_search": ("", "Not named on the overview page. The chat product has web search; the harness page does not."),
        "computer": ("Y", "Overview: Chrome integration, 'debug live web applications'."),
        "scheduled": ("Y", "Overview: /schedule, cloud scheduled tasks, desktop scheduled tasks, and /loop."),
        "review": ("Y", "Overview: GitHub Code Review on every PR, plus review in CI."),
        "byo_model": ("P", "Overview: the terminal, VS Code, and JetBrains support third-party providers. Subscription use is Anthropic models."),
        "windows": ("Y", "Overview: native PowerShell and CMD installers. Git for Windows is recommended; PowerShell is the fallback shell."),
        "oss": ("N", "Public GitHub repo with no SPDX licence from the API, and the README names none."),
        "opt_out": ("Y", "claude.com/pricing: model training is Opt-out on Free, Pro, Max, and Ultra."),
        "enterprise": ("Y", "Pricing: Enterprise adds SSO, SCIM, audit logs, compliance API, custom retention, HIPAA."),
        "free": ("N", "Pricing comparison: Claude Code is No on Free and Yes on every paid plan."),
    },
    "codex": {
        "subagents": ("Y", "Pricing feature table: subagents and custom agents, on every listed plan including API key."),
        "parallel": ("P", "Cloud chats run off the machine. Simultaneous local agents are not named."),
        "mcp": ("Y", "Feature table: MCP."),
        "skills": ("Y", "Feature table: Skills."),
        "plugins": ("Y", "Feature table: Plugins. API-key use is marked Limited."),
        "agents_md": ("Y", "Feature table: custom instructions with AGENTS.md. README also."),
        "headless": ("Y", "Feature table: Codex SDK, codex exec, and scriptable workflows."),
        "sdk": ("Y", "Same row."),
        "ide": ("Y", "Feature table: IDE extension. README links the IDE install."),
        "desktop": ("Y", "README: codex app, and the desktop app is a feature-table row."),
        "web": ("Y", "Feature table: Codex cloud and ChatGPT Work on the web. README links chatgpt.com/codex."),
        "mobile": ("Y", "Plus includes iOS. Feature table: mobile remote control. API key has neither."),
        "memory": ("P", "Feature table: Memories, Limited to specific regions."),
        "worktrees": ("Y", "Feature table: worktrees and built-in Git tools."),
        "sandbox": ("Y", "Feature table: sandboxing and permission controls."),
        "web_search": ("Y", "Feature table: web search."),
        "computer": ("P", "Feature table: Computer Use, browser use, and Record & Replay, each Limited by region."),
        "media_in": ("P", "Image generation and editing is a row. Image input is not listed separately. Voice dictation is separate."),
        "scheduled": ("Y", "Feature table: scheduled tasks, project and standalone."),
        "review": ("Y", "Feature table: local /review, and GitHub code review on plans other than API key."),
        "byo_model": ("P", "API-key mode bills API models. No arbitrary or local endpoint is listed."),
        "windows": ("Y", "README: native Windows install.ps1."),
        "oss": ("Y", "README and GitHub: Apache-2.0."),
        "opt_out": ("P", "Feature table: no training on API or business data by default. Consumer plans are not given that row."),
        "enterprise": ("Y", "Feature table: SAML SSO, SCIM, EKM, RBAC, audit logs, compliance API on Enterprise."),
        "free": ("P", "Free and Go: GPT-6 Luna in the desktop app, subject to rollout. The CLI is not in that sentence."),
    },
    "antigravity": {
        "subagents": ("Y", "Pricing: the $0 plan includes subagents."),
        "parallel": ("Y", "Pricing: parallel background agents on the $0 plan; /boost and multi-agent teamwork on Google AI Pro."),
        "sdk": ("Y", "Pricing: Python SDK on the $0 plan."),
        "ide": ("Y", "Pricing: IDE extensions on every individual plan."),
        "desktop": ("Y", "README: shared agent engine and session export with the Antigravity 2.0 app."),
        "mobile": ("P", "Google AI Pro adds Remote Control. No first-party phone app is named."),
        "computer": ("Y", "Pricing: browser use on the $0 plan."),
        "scheduled": ("Y", "Pricing: scheduled tasks on the $0 plan."),
        "byo_model": ("P", "Paid plans add Claude partner models and, on Ultra, 'full access to third-party partner models'. Sign-in is a Google account. No bring-your-own endpoint is offered."),
        "windows": ("Y", "README: install.ps1 and install.cmd."),
        "oss": ("N", "GitHub licence field is empty and the README states none."),
        "opt_out": ("Y", "README: Interactions data is collected, and you can opt out in settings."),
        "enterprise": ("Y", "Pricing: Gemini Enterprise Standard or Plus from $30 per seat per month, with admin controls and spend caps."),
        "free": ("Y", "Pricing: individual plan at $0 a month, weekly baseline quota."),
    },
    "gemini_cli": {
        "mcp": ("Y", "README: MCP servers in settings, with a setup guide."),
        "plugins": ("Y", "README: custom extensions."),
        "slash": ("Y", "README: custom commands."),
        "agents_md": ("N", "README documents GEMINI.md, not AGENTS.md."),
        "headless": ("Y", "README: gemini -p, plus JSON and stream-json output."),
        "ide": ("Y", "README: IDE integration, VS Code companion."),
        "desktop": ("N", "No first-party desktop app in the README."),
        "web": ("N", "No hosted agent in the README. This CLI is the local enterprise tool."),
        "mobile": ("N", "Not described."),
        "sandbox": ("Y", "README links the sandboxing and security guide."),
        "checkpoints": ("Y", "README: checkpointing, save and resume conversations."),
        "web_search": ("Y", "README: web fetch and web search tools."),
        "media_in": ("Y", "README: generate apps from PDFs, images, or sketches."),
        "review": ("P", "README gives querying pull requests as an example task, not a review product."),
        "byo_model": ("P", "Gemini API key or Vertex, and a -m model flag. Not other vendors' APIs."),
        "windows": ("P", "Install is npm, Homebrew, MacPorts, or conda. No Windows installer is documented."),
        "oss": ("Y", "README: Apache-2.0."),
        "opt_out": ("P", "README links a telemetry guide. The opt-out control is not quoted there."),
        "enterprise": ("Y", "README: built for Gemini Code Assist Standard and Enterprise, with an enterprise guide."),
        "free": ("N", "README: free individual access and Google AI Pro and Ultra moved to Antigravity CLI on 18 June 2026."),
    },
    "grok": {
        "plan_mode": ("Y", "Repo user guide 19-plan-mode.md. Guide tree is from the mirror, last pushed 2026-09-29."),
        "subagents": ("Y", "User guide 16-subagents.md."),
        "hooks": ("Y", "User guide 10-hooks.md. README lists hooks."),
        "mcp": ("Y", "README and user guide 07-mcp-servers.md."),
        "skills": ("Y", "README and user guide 08-skills.md."),
        "plugins": ("Y", "README and user guide 09-plugins.md."),
        "slash": ("P", "User guide 04-slash-commands.md exists. It does not say the commands are user-defined."),
        "headless": ("Y", "README: headless for scripting and CI. User guide 14-headless-mode.md."),
        "acp": ("Y", "README: embedded in editors via ACP."),
        "ide": ("P", "ACP into editors. No first-party IDE extension is named."),
        "desktop": ("N", "Not in the README."),
        "web": ("Y", "x.ai/news/grok-build-for-everyone: Grok Build on the web, iOS, and Android, on every plan."),
        "mobile": ("Y", "Same post."),
        "memory": ("Y", "User guide 13-memory.md."),
        "sandbox": ("Y", "User guide 18-sandbox.md."),
        "checkpoints": ("Y", "README crate layout: 'Host filesystem, VCS, execution, checkpoints'."),
        "web_search": ("Y", "README: searches the web."),
        "review": ("P", "x.ai/pricing puts 'code hosting and AI code reviews' on Premium and above. That is the subscription, not a documented CLI command."),
        "byo_model": ("P", "User guide 11-custom-models.md. Local servers are not confirmed in the files read."),
        "windows": ("Y", "README: prebuilt macOS, Linux, and Windows binaries, install.ps1. Building on Windows from this tree is untested."),
        "oss": ("Y", "Apache-2.0. README: external contributions are not accepted; the repo is a periodic monorepo mirror."),
        "enterprise": ("Y", "docs.x.ai/x-subscription/pricing: team seats at the Premium, Super, and Ultra rates, with central billing and usage analytics."),
        "free": ("P", "x.ai/pricing: Free is $0 with limited agent requests. No request count is published."),
    },
    "muse": {
        "subagents": ("P", "Muse Wonder launch post describes the model as planning tasks and delegating to sub-agents. That is said of the model, not listed as a harness control."),
        "computer": ("P", "Same post: Muse Wonder has advanced computer use. Again said of the model."),
        "web_search": ("Y", "Subscription help: Everyday Usage includes web search."),
        "media_in": ("Y", "Subscription help: prompts include image and video uploads."),
        "opt_out": ("Y", "Subscriptions doc: Contributor mode is the default and can be turned off, after which content is not used to train Meta models."),
        "oss": ("N", "The agent ships as a binary. No source repo. A separate session SDK is described elsewhere as MIT; that repo was not found in this pass."),
        "free": ("N", "Help page: pay as you go, or a subscription from $5. No free allowance is stated."),
        "enterprise": ("", "Not on the subscription pages read."),
    },
    "deepseek": {
        "plan_mode": ("P", "README at commit 870fb1c says the TUI includes Plan Mode. The README retrieved 2026-11-29 does not repeat it."),
        "subagents": ("P", "That same commit lists subagents and workflows. The current README does not."),
        "skills": ("P", "That commit lists reusable skills. The current README does not."),
        "plugins": ("Y", "Current README: everything-is-a-plugin architecture, Cordis plugins."),
        "headless": ("Y", "docs/cli-help.md on master: dsh --profile headless, and dsh -p in the install docs."),
        "sdk": ("Y", "apps/cli doc: SDK and ACP are profiles of the same launcher, not separate products."),
        "acp": ("Y", "Same doc: dsh --profile acp."),
        "ide": ("P", "ACP is the integration path. No first-party IDE extension is named."),
        "desktop": ("P", "The launcher reserves a desktop profile for an Electron app."),
        "web": ("Y", "Current README: dsh web serves a local Web UI at 127.0.0.1:3080."),
        "mobile": ("N", "Not described."),
        "sandbox": ("P", "cli-help documents permission presets and an approval policy. An OS sandbox is not named."),
        "compaction": ("P", "Commit 870fb1c README lists context compaction. The current README does not."),
        "agents_md": ("N", "The repo's AGENTS.md is contributor guidance, not a documented project convention the agent loads."),
        "windows": ("P", "Node application. No Windows installer in the current README."),
        "oss": ("Y", "MIT."),
        "free": ("P", "The software is free. Model use is billed on the DeepSeek API. No free token allowance was found."),
    },
    "qwen": {
        "plan_mode": ("Y", "README: Plan Mode, read-only before edits, then confirmation, auto-edit, Auto Mode, or YOLO."),
        "subagents": ("Y", "README: SubAgents, foreground or background."),
        "parallel": ("Y", "README: Agent Teams and Agent Arena, both marked experimental, and opt-in Dynamic Workflows."),
        "hooks": ("Y", "README: hooks at lifecycle events."),
        "mcp": ("Y", "README: any MCP server."),
        "skills": ("Y", "README: built-in skills, /learn, and auto-skills."),
        "plugins": ("Y", "README: channel plugin adapters."),
        "slash": ("P", "Many built-in slash commands. User-authored commands are not the thing described; skills are."),
        "agents_md": ("Y", "README: QWEN.md and AGENTS.md load automatically."),
        "headless": ("Y", "README: qwen -p for scripts and CI."),
        "sdk": ("Y", "README: TypeScript, Python, and Java SDKs."),
        "acp": ("Y", "README: qwen serve speaks HTTP and SSE ACP. Experimental."),
        "ide": ("Y", "README: VS Code, Zed, and JetBrains."),
        "desktop": ("Y", "README: desktop app for macOS, Windows, and Linux."),
        "web": ("Y", "README: qwen serve --open, experimental Web UI."),
        "mobile": ("P", "Chat channels include Telegram, WeChat, DingTalk, Feishu, QQ, and email. No first-party phone app."),
        "memory": ("Y", "README: Auto-Memory across sessions."),
        "worktrees": ("Y", "README: Agent Arena uses isolated git worktrees, and a worktree guide is linked."),
        "sandbox": ("Y", "README: built-in sandbox."),
        "computer": ("Y", "README: Computer Use and Browser Use through native MCP tools."),
        "media_in": ("P", "image_gen creates images. Voice input and Qwen Live screen sharing are documented. Passing an image into the prompt is not."),
        "scheduled": ("Y", "README: /loop and cron tools."),
        "review": ("Y", "README: built-in /review skill."),
        "byo_model": ("Y", "README: OpenAI, Anthropic, Gemini, and Qwen APIs, plus Ollama and vLLM, switchable at runtime."),
        "windows": ("Y", "README: install.ps1."),
        "oss": ("Y", "Apache-2.0. README says the project started from Gemini CLI v0.8.2 and diverged at Qwen Code v0.1."),
        "opt_out": ("P", "README links terms and privacy. An opt-out switch is not quoted."),
        "free": ("P", "The software is free. Use needs a Qwen Plus or Pro subscription or an API key. No free quota was found on the README."),
    },
    "kimi": {
        "subagents": ("Y", "README: built-in coder, explore, and plan subagents."),
        "parallel": ("Y", "README: subagents for focused, parallel work."),
        "hooks": ("Y", "README: lifecycle hooks."),
        "mcp": ("Y", "README: /mcp-config, conversational MCP setup."),
        "skills": ("Y", "README: install skills from the marketplace or any GitHub repo."),
        "plugins": ("Y", "README: plugin marketplace, with a trust level shown at install."),
        "headless": ("", "Not in the README."),
        "acp": ("Y", "README: kimi acp for Zed, JetBrains, and any ACP client."),
        "ide": ("P", "Through ACP. No first-party IDE extension is named."),
        "desktop": ("Y", "Not in the README. GitHub release tag kimi-code-desktop@1.5.1 was published 2026-11-26."),
        "web_search": ("Y", "README: fetch web pages."),
        "media_in": ("Y", "README: video input, drop a screen recording into the chat."),
        "byo_model": ("Y", "README: other compatible providers, configured alongside Moonshot."),
        "windows": ("P", "install.ps1, but Git for Windows is required because the shell is Git Bash."),
        "oss": ("Y", "MIT. Replaces the archived MoonshotAI/kimi-cli."),
        "free": ("N", "Kimi help center: Kimi Code is included on Plus, Pro, Max, and Ultra. An API key is the other login. No free allowance is stated."),
    },
    "zcode": {
        "plugins": ("Y", "README: UI plugins, with a declaration required on plugin pull requests."),
        "headless": ("P", "The zcode command takes agent-CLI arguments beyond the TUI and --web. A non-interactive flag is not shown."),
        "sdk": ("Y", "README repo map: packages/client is an agent client SDK."),
        "ide": ("N", "No IDE extension. The product is its own desktop and web app."),
        "desktop": ("Y", "README: Electron desktop for macOS, Windows, and Linux."),
        "web": ("Y", "README: zcode --web and a web client, both local."),
        "byo_model": ("P", "README: ZCODE_BUILTIN_PROVIDER_CONFIG_FILE overrides the built-in provider config."),
        "windows": ("Y", "README: bundle --os win --arch x64 or arm64."),
        "oss": ("Y", "Apache-2.0."),
        "free": ("P", "The software is free. GLM Coding Plan starts at $18, or you bring a provider. No free quota in the plan doc."),
    },
    "mistral": {
        "headless": ("P", "README links 'Programmatic mode' in the repo docs. That page was not opened."),
        "sdk": ("P", "Same link. It is not named an SDK."),
        "ide": ("P", "README links 'Use Vibe in other IDEs'. That page was not opened."),
        "desktop": ("N", "Not described."),
        "web": ("P", "Pricing: the Vibe product is on web and mobile. The coding agent documented in the README is the terminal."),
        "mobile": ("P", "Pricing Free plan: access on web and mobile, for Vibe generally."),
        "sandbox": ("P", "README: it asks before anything risky, and links a safety guide. An OS sandbox is not named."),
        "web_search": ("P", "Pricing: the Free plan has limited web searches, for Vibe generally, not pinned to the CLI."),
        "media_in": ("P", "Pricing: basic image generation on Free Vibe. Not pinned to the CLI."),
        "byo_model": ("P", "Enterprise includes custom models. The CLI signs in with a Mistral account or an API key."),
        "windows": ("Y", "README: uv tool install on Windows, after installing uv."),
        "oss": ("Y", "Apache-2.0. README: pull requests are not accepted."),
        "opt_out": ("Y", "README: enable_telemetry = false in config.toml."),
        "enterprise": ("Y", "Pricing: Enterprise has audit logs, SAML SSO, custom models, and private deployments."),
        "free": ("Y", "Pricing: the Free plan includes Vibe for code in the terminal, with limited coding sessions."),
    },
}

HARNESSES = [
    # id, product, lab, command, positioning
    ("claude", "Claude Code", "Anthropic", "claude", "Flagship coding harness"),
    ("codex", "Codex CLI", "OpenAI", "codex", "Flagship coding harness"),
    ("antigravity", "Antigravity CLI", "Google", "agy", "Flagship coding harness for individuals"),
    ("gemini_cli", "Gemini CLI", "Google", "gemini", "Kept for Gemini Code Assist enterprise licences"),
    ("grok", "Grok Build", "xAI (SpaceXAI)", "grok", "Flagship coding harness"),
    ("muse", "Muse Code", "Meta", "muse", "Flagship coding harness, closed binary"),
    ("deepseek", "DeepSeek Harness", "DeepSeek", "dsh", "Open-source harness, developer preview"),
    ("qwen", "Qwen Code", "Alibaba (Qwen)", "qwen", "Open-source multi-provider harness"),
    ("kimi", "Kimi Code CLI", "Moonshot AI", "kimi", "Flagship coding harness; replaces archived Kimi CLI"),
    ("zcode", "ZCode", "Z.ai (Zhipu)", "zcode", "Open-source desktop, web, and terminal harness"),
    ("mistral", "Mistral Vibe", "Mistral", "vibe", "Open-source terminal harness"),
]


def feature(hid, key):
    return F.get(hid, {}).get(key, ("", ""))


def main():
    github = json.loads((HERE / "data" / "github_metrics.json").read_text())
    registry = json.loads((HERE / "data" / "registry_downloads.json").read_text())
    collected = github["collected_at_utc"]

    wb = Workbook()
    cover(wb, collected)
    scorecard(wb, github, registry)
    identity(wb, github, registry)
    pricing(wb)
    rates(wb)
    features(wb)
    benchmarks(wb)
    distribution(wb, github, registry)
    sources(wb, collected)
    gaps(wb)

    for ws in wb.worksheets:
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.page_setup.paperSize = ws.PAPERSIZE_TABLOID
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.oddHeader.left.text = "Frontier-lab coding harnesses"
        ws.oddFooter.left.text = "Read 2026-11-29. Figures go stale quickly."
        ws.oddFooter.right.text = "Page &P of &N"
        ws.sheet_view.showGridLines = False
        ws.sheet_view.zoomScale = 110
        ws.sheet_properties.tabColor = NAVY

    wb.active = wb["01 Scorecard"]
    wb.save(OUT)
    print(OUT)


def paint_header(ws, row, start, end, fill=fill_navy):
    for col in range(start, end + 1):
        cell = ws.cell(row, col)
        cell.fill = fill
        cell.font = font_header
        cell.alignment = wrap_c
        cell.border = thin


def paint_body(ws, row, start, end, zebra=False):
    for col in range(start, end + 1):
        cell = ws.cell(row, col)
        cell.font = font_base
        cell.alignment = left
        cell.border = thin
        if zebra and cell.fill.fgColor is None or zebra:
            if zebra and row % 2 == 0 and (cell.fill.fgColor is None or cell.fill.fgColor.rgb in (None, "00000000")):
                cell.fill = fill_pale


def set_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def cover(wb, collected):
    ws = wb.active
    ws.title = "00 Read me"
    set_widths(ws, [28, 120])
    ws.row_dimensions[1].height = 28
    ws.merge_cells("A1:B1")
    ws["A1"] = "Frontier-lab coding harnesses, compared"
    ws["A1"].font = font_title
    ws.merge_cells("A2:B2")
    ws["A2"] = "As of 29 November 2026. Eleven harnesses shipped by labs that train frontier models. Attributes are counted from vendor pages and from the public registries, not estimated."
    ws["A2"].font = Font(name="Calibri", size=12, color=SLATE)
    ws["A2"].alignment = wrap
    ws.row_dimensions[2].height = 32

    rows = [
        ("What this is", "A quantified comparison of the agent harness each lab wraps around its own models: the program that reads a repo, edits files, runs commands, and decides when to stop. The same model scores differently in different harnesses, so the harness is the product being compared."),
        ("Who is in", "Anthropic Claude Code, OpenAI Codex CLI, Google Antigravity CLI, Google Gemini CLI, xAI Grok Build, Meta Muse Code, DeepSeek Harness, Alibaba Qwen Code, Moonshot Kimi Code CLI, Z.ai ZCode, Mistral Vibe."),
        ("Who is out", "GitHub Copilot CLI leads Terminal-Bench 4.1 at 71.2% and is cited on the benchmark sheet for context. It is not a row: GitHub does not train the model. Cursor, Factory, Amp, and OpenCode are harness companies, not model labs. Amazon Kiro, MiniMax, Xiaomi MiMo, and Tencent Hy3 have models on the boards but no first-party harness was verified in this pass."),
        ("Two Googles", "Gemini CLI's own README says free and Google AI plan access moved to Antigravity CLI on 18 June 2026, and that Gemini CLI is not tuned for Gemini 4 and should not be used to benchmark those models. Both are rows, because both are still shipped."),
        ("How a feature is scored", "Y means a page we opened states it. P means that page states it with a limit: beta, one platform, one plan, or a different surface of the same product. N means the page states it is absent. A blank means those pages did not say. Blank is not a finding that the feature is missing. The feature score treats Y as 1, P as 0.5, and everything else as 0, over 32 features. Labs whose docs we opened less of score lower. The feature sheet shows the count of blanks."),
        ("How the index works", "The benchmark index is 60% of the harness's best Terminal-Bench 4.1 resolution rate plus 40% of its best Bug Hunt score, with Bug Hunt restated as a percentage of 105. It is only computed when both numbers exist, so a lab is never given a zero for a board it has not been run on, and a thorough README cannot outrank a measured result. Feature breadth and token price stay in their own columns. The index is a reading aid. The component columns are the evidence."),
        ("Reference model", "The model in that harness's best Terminal-Bench 4.1 row. If it has no such row, the model in its best own-harness Bug Hunt row. Prices are API list prices, which is the marginal cost, not what a subscriber pays."),
        ("Illustrative turn", "The rate sheet prices one made-up turn: 20,000 uncached input tokens, 80,000 cached input tokens, 5,000 output tokens. It is there so rates can be compared in dollars. It is not a measurement of any harness."),
        ("Distribution caveat", "npm and PyPI downloads count one install channel. Claude Code's README says npm installation is deprecated, yet the package still records downloads. Antigravity, Grok Build, and Muse Code ship curl installers and have no registry count. Star counts compare public repositories, and Muse Code has none. DeepSeek Harness and Grok Build show zero issues because the tracker is unused, not because there are no bugs."),
        ("Registry snapshot", f"GitHub figures were read from the GraphQL API at {collected}. Download counts were read from api.npmjs.org and pypistats.org at the same time. Re-run collect_metrics.py and then this script to refresh them."),
        ("What we did not do", "No harness was installed or run. No company revenue or valuation is included, because no primary disclosure was opened in this pass. Where a page named a plan and not a price, the price cell is blank."),
        ("Files", "frontier-lab-harnesses-2026-11-29.xlsx is this workbook. collect_metrics.py and data/*.json reproduce the registry columns. build_workbook.py rebuilds the workbook."),
    ]
    r = 4
    for title, body in rows:
        ws.cell(r, 1, title).font = font_bold
        ws.cell(r, 1).fill = fill_pale
        ws.cell(r, 1).alignment = wrap
        ws.cell(r, 1).border = thin
        ws.cell(r, 2, body).font = font_base
        ws.cell(r, 2).alignment = wrap
        ws.cell(r, 2).border = thin
        ws.row_dimensions[r].height = 48 if len(body) < 280 else 64
        r += 1
    ws.auto_filter.ref = None
    ws.freeze_panes = "A4"
    ws.oddHeader.center.text = ""
    ws.print_title_rows = "1:2"
    ws.page_setup.orientation = "landscape"
    ws.sheet_view.showGridLines = False


def scorecard(wb, github, registry):
    ws = wb.create_sheet("01 Scorecard")
    headers = [
        "Harness", "Lab", "Command", "Role", "Licence", "Open source",
        "Latest version we could pin", "GitHub stars", "Commits, last 30 days",
        "Package downloads, last 7 days", "Install channel counted",
        "Free tier", "Entry paid, USD/month", "Top individual, USD/month",
        "Reference model", "Input, USD/MTok", "Cached input, USD/MTok", "Output, USD/MTok",
        "Illustrative turn, USD", "Terminal-Bench 4.1, own harness",
        "Bug Hunt, own harness, /105",         "Verified features, of 32",
        "Feature score, 0-100", "Benchmark index, 0-100", "How the index was built",
    ]
    ws.append(headers)
    paint_header(ws, 1, 1, len(headers))
    ws.row_dimensions[1].height = 36
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}12"

    # Static facts keyed by harness. Prices and benchmarks are literals from the Sources sheet.
    meta = {
        "claude": ("No OSI licence on the repo", "No", "2.1.332 (npm and GitHub release, 2026-11-25)", "npm, deprecated by the README", "No", 20, 200, "Claude Opus 5.5", 4, 0.20, 20, 65.8, None),
        "codex": ("Apache-2.0", "Yes", "0.172.0 (npm and GitHub release rust-v0.172.0, 2026-11-24)", "npm", "Desktop app only, limited", None, 500, "GPT-6.2 Astra", 8, 0.40, 40, 62.1, 62.7),
        "antigravity": ("No OSI licence on the repo", "No", "1.5.20 (GitHub release, 2026-11-29)", "None: curl installer", "Yes, weekly quota", 19.99, 199.99, "Gemini 4 Carbon", 2, 0.10, 10, 64.5, 61),
        "gemini_cli": ("Apache-2.0", "Yes", "0.71.1 (npm and GitHub release, 2026-11-24)", "npm", "No", None, None, None, None, None, None, None, None),
        "grok": ("Apache-2.0", "Yes", "Not pinned: mirror has no GitHub release; last push 2026-09-29", "None: curl installer", "Limited, size unpublished", 8, 200, "grok-4.7", 2, 0.50, 6, 38.8, 29),
        "muse": ("Proprietary binary", "No", "Not pinned: no public repo", "None", "No", 5, 200, "Muse Wonder", 4, 0.20, 20, 47.0, 42),
        "deepseek": ("MIT", "Yes", "0.2.2-rc.5 (npm; all 37 releases in 90 days are pre-releases)", "npm", "Software only; API is paid", None, None, "DeepSeek V4.1 Flash, off-peak", 0.15, 0.003, 0.6, None, 42.7),
        "qwen": ("Apache-2.0", "Yes", "0.29.1 (npm). Newest GitHub release tag is an SDK tag, not the CLI.", "npm", "Software only", None, None, None, None, None, None, None, None),
        "kimi": ("MIT", "Yes", "2.8.1 (npm). Newest GitHub release tag is the desktop app, 1.5.1.", "npm", "No", 19, 199, None, None, None, None, None, None),
        "zcode": ("Apache-2.0", "Yes", "4.0.0 (GitHub release, 2026-11-23)", "None found", "Software only", 18, None, None, None, None, None, None, None),
        "mistral": ("Apache-2.0", "Yes", "3.1.5 (PyPI and GitHub release, 2026-11-24)", "PyPI", "Yes, limited coding sessions", 14.99, 14.99, "Mistral Large (version unnamed)", 0.50, 0.05, 1.50, None, None),
    }
    # Bug hunt for codex is set; claude's own-harness best is 58, separate from the TB reference model.
    bug = {"claude": 58, "codex": 62.7, "antigravity": 61, "grok": 29, "muse": 42, "deepseek": 42.7}

    repos = github["repos"]
    repo_for = {
        "claude": "claude_code", "codex": "codex_cli", "antigravity": "antigravity_cli",
        "gemini_cli": "gemini_cli", "grok": "grok_build", "deepseek": "deepseek_harness",
        "qwen": "qwen_code", "kimi": "kimi_code", "zcode": "zcode", "mistral": "mistral_vibe",
    }
    downloads = {
        "claude": registry["npm"]["claude_code"]["last-week"],
        "codex": registry["npm"]["codex_cli"]["last-week"],
        "gemini_cli": registry["npm"]["gemini_cli"]["last-week"],
        "deepseek": registry["npm"]["deepseek_harness"]["last-week"],
        "qwen": registry["npm"]["qwen_code"]["last-week"],
        "kimi": registry["npm"]["kimi_code"]["last-week"],
        "mistral": registry["pypi"]["mistral_vibe"]["last-week"],
    }

    costs = {}
    for hid, *_ in HARNESSES:
        m = meta[hid]
        inp, cached, out = m[8], m[9], m[10]
        if inp is None:
            continue
        costs[hid] = 20000 / 1e6 * inp + 80000 / 1e6 * cached + 5000 / 1e6 * out
    for i, (hid, name, lab, cmd, role) in enumerate(HARNESSES):
        r = i + 2
        m = meta[hid]
        licence, oss, version, channel, free, entry, top, model, inp, cached, out, tb, _bh = m
        repo = repos.get(repo_for.get(hid, ""), {})
        yes = sum(1 for key, _ in FEATURES if feature(hid, key)[0] == "Y")
        partial = sum(1 for key, _ in FEATURES if feature(hid, key)[0] == "P")
        verified = yes + partial
        score = (yes + 0.5 * partial) / len(FEATURES) * 100
        bh = bug.get(hid)
        cost = costs.get(hid)
        if tb is not None and bh is not None:
            index = 0.6 * tb + 0.4 * (bh / 105 * 100)
            built = "60% Terminal-Bench 4.1 + 40% Bug Hunt. Both are own-harness scores."
        elif bh is not None:
            index = None
            built = f"Not indexed: no own-harness Terminal-Bench row. Bug Hunt alone is {bh / 105 * 100:.1f} of 100."
        elif tb is not None:
            index = None
            built = "Not indexed: no own-harness Bug Hunt row."
        else:
            index = None
            built = "Not indexed: no own-harness score on either board."
        values = [
            name, lab, cmd, role, licence, oss, version,
            repo.get("stars"), repo.get("commits_30d"), downloads.get(hid), channel,
            free, entry, top, model, inp, cached, out, cost,
            tb / 100 if tb is not None else None,
            bh, verified, score,
        ]
        for c, v in enumerate(values, 1):
            ws.cell(r, c, v)
        ws.cell(r, 24, index)
        ws.cell(r, 25, built)
        paint_body(ws, r, 1, len(headers), zebra=True)
        ws.cell(r, 1).font = font_bold
        ws.row_dimensions[r].height = 36

    for col, fmt in {8: "#,##0", 9: "#,##0", 10: "#,##0", 13: '"$"#,##0.00', 14: '"$"#,##0.00',
                     16: '"$"#,##0.000', 17: '"$"#,##0.000', 18: '"$"#,##0.000', 19: '"$"#,##0.0000',
                     20: "0.0%", 21: "0.0", 22: "0", 23: "0.0", 24: "0.0"}.items():
        for r in range(2, 13):
            ws.cell(r, col).number_format = fmt
            ws.cell(r, col).alignment = wrap_c

    note_row = 14
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=12)
    ws.cell(note_row, 1, "Entry price is monthly billing. Claude Pro is $17 a month on annual billing ($200 up front) and $20 monthly; the monthly figure is used. Codex Plus has no dollar amount on the Codex pricing page we opened; Pro is listed at $100, $200, and $500, so the top is $500 and the entry cell is blank. Antigravity's paid tiers are Google AI Pro at $19.99 and Google AI Ultra at $99.99 (5x) or $199.99 (20x), from Google's plan pages; the top used is the 20x tier. Gemini 4 Carbon's rate is the introductory price through 30 November 2026; it doubles on 1 December. Grok 4.7's rate is the under-200k-prompt tier. DeepSeek's rate is off-peak; peak is double. Mistral's rate is the pricing-page sentence for 'Mistral Large', which does not name the version; the same page recommends Mistral Large 4 for coding. Bug Hunt is blank where the lab's model was graded inside someone else's harness. The benchmark index is 60% Terminal-Bench 4.1 and 40% Bug Hunt, and only where both are own-harness scores. Terminal-Bench intervals are about ±3 points and Bug Hunt has measured a 9-point swing on a fixed configuration, so the top three indexes are not a ranking.")
    ws.cell(note_row, 1).font = font_small
    ws.cell(note_row, 1).alignment = wrap
    ws.row_dimensions[note_row].height = 96

    set_widths(ws, [20, 18, 12, 28, 26, 14, 42, 14, 16, 18, 28, 22, 16, 16, 32, 14, 16, 14, 16, 18, 16, 14, 14, 12, 62])
    ws.auto_filter.ref = f"A1:Y12"
    ws.print_title_rows = "1:1"
    ws.page_setup.orientation = "landscape"
    ws.oddHeader.center.text = "Scorecard"

    # Rank chart of the index. Data is already in the sheet.
    # Chart source holds only the harnesses with both benchmarks, so a blank
    # index is not drawn as zero.
    ws.cell(16, 27, "Harness")
    ws.cell(16, 28, "Benchmark index")
    chart_row = 17
    for r in range(2, 13):
        if ws.cell(r, 24).value is None:
            continue
        ws.cell(chart_row, 27, ws.cell(r, 1).value)
        ws.cell(chart_row, 28, ws.cell(r, 24).value)
        chart_row += 1
    ws.column_dimensions["AA"].hidden = True
    ws.column_dimensions["AB"].hidden = True
    chart = BarChart()
    chart.type = "bar"
    chart.style = 10
    chart.title = "Benchmark index, harnesses with both scores"
    data = Reference(ws, min_col=28, min_row=16, max_row=chart_row - 1)
    cats = Reference(ws, min_col=27, min_row=17, max_row=chart_row - 1)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.shape = 4
    chart.legend = None
    chart.height = 7
    chart.width = 18
    chart.series[0].graphicalProperties.solidFill = NAVY
    ws.add_chart(chart, "A16")


def identity(wb, github, registry):
    ws = wb.create_sheet("02 Identity")
    headers = ["Harness", "Lab", "Command", "First public repo or launch", "Implementation",
               "Licence", "Operating systems documented", "Surfaces documented", "Default or reference model",
               "Context window, tokens", "Max output, tokens", "Source repo", "Repo created", "Last push",
               "Contributors", "Open issues", "Merged pull requests", "Commits, all time", "Commits, 90 days",
               "Stable releases, 90 days", "Pre-releases, 90 days", "Notes"]
    ws.append(headers)
    paint_header(ws, 1, 1, len(headers))
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "C2"
    repos = github["repos"]
    rows = {
        "claude": ("Repo created 2025-02-22. Product launch date not re-verified.", "TypeScript repo; installed binary. Node 18+ badge on the README.", "None stated", "macOS, Linux, WSL, Windows native", "Terminal, VS Code, JetBrains, desktop, web, iOS, Android, CI, Slack", "Plan-dependent. Free has no Claude Code. Paid plans include Sonnet, Opus, and Haiku; Fable is metered.", 1_000_000, 128_000, "anthropics/claude-code", "Public repo is not the whole history: 1,185 commits and 207 merged PRs against 94,098 closed issues."),
        "codex": ("Repo created 2025-04-13.", "Rust", "Apache-2.0", "macOS, Linux, Windows", "Terminal, IDE, desktop, web, iOS, SDK, CI", "No single default. Free desktop is GPT-6 Luna. Reference model for the index is GPT-6.2 Astra.", None, None, "openai/codex", "Context window for GPT-6.2 was not on the pricing page we opened."),
        "antigravity": ("Repo created 2026-05-13. Individuals moved here from Gemini CLI on 2026-06-18.", "Not stated by GitHub (no primary language)", "None stated", "macOS, Linux, Windows", "Terminal, desktop app, IDE extensions, Python SDK", "Not stated. Free plan's Gemini models are 4 Hydrogen and 3.8 Flash. Reference model is Gemini 4 Carbon.", 1_048_576, 1_048_576, "google-antigravity/antigravity-cli", "Small public repo: 120 commits, 7 contributors. The app and the CLI share an engine the repo does not contain."),
        "gemini_cli": ("Repo created 2025-04-17.", "TypeScript", "Apache-2.0", "Wherever Node runs; installers named for macOS and Linux", "Terminal, VS Code companion", "Not stated. The README's example flag is gemini-2.5-flash. README says the harness is not tuned for Gemini 4.", None, None, "google-gemini/gemini-cli", "Actively released (15 stable and 78 pre-releases in 90 days) but no longer the individual product."),
        "grok": ("Repo created 2026-07-14. xAI's news post says a beta existed by July and the web and mobile surfaces shipped 19 August 2026.", "Rust", "Apache-2.0", "macOS, Linux, Windows", "Terminal, ACP editors, web, iOS, Android", "docs.x.ai: for code, use Grok 4.7.", 500_000, None, "xai-org/grok-build", "Mirror, not a forge: 1 contributor, 0 issues, 0 pull requests, 0 releases, last push 2026-09-29. External contributions are refused."),
        "muse": ("Beta announced 5 August 2026 (VentureBeat, quoting Mark Zuckerberg). Plans page and Wonder model: 12 October 2026.", "Native binary. Language not published.", "Proprietary", "Not stated on the pages read", "Terminal confirmed. Web, desktop, and mobile were not on the pages read.", "Not stated. Subscriptions include Muse Spark, Muse Wonder, and Muse Image; Wonder Full is on the $50 and $200 plans. Reference model is Muse Wonder.", 1_000_000, None, "None", "No public source repo, so no star or commit count."),
        "deepseek": ("Repo created 2026-08-13. README: developer preview, breaking changes expected.", "TypeScript", "MIT", "Node. Windows installer not documented.", "Terminal, local web UI, SDK profile, ACP profile, reserved desktop profile", "API model id deepseek-flash, which is DeepSeek-V4.1-Flash-1017. Harness default not separately stated.", 1_000_000, 384_000, "deepseek-ai/deepseek-harness", "Largest star count in the set and the fastest commit rate. Zero issues and zero pull requests: the README routes feedback to Discussions."),
        "qwen": ("Repo created 2025-06-26. README: independent of Gemini CLI since v0.1; a 1.0 preview branch also exists.", "TypeScript", "Apache-2.0", "Linux, macOS, Windows", "Terminal, desktop, web, VS Code, Zed, JetBrains, chat channels, SDKs", "No single default. Provider is chosen at runtime.", None, None, "QwenLM/qwen-code", "Newest GitHub release tag on 2026-11-29 is sdk-typescript-v0.1.41, not the CLI. CLI version is the npm version."),
        "kimi": ("Repo created 2026-05-22. Predecessor kimi-cli archived; the archive notice is dated 2026-09-21.", "TypeScript, shipped as a native binary", "MIT", "macOS, Linux, Windows via Git Bash", "Terminal, ACP editors, desktop release tag", "Kimi models. The README does not name the default version.", None, None, "MoonshotAI/kimi-code", "Release tag kimi-code-desktop@1.5.1 on 2026-11-26 is the desktop app. npm package @moonshot-ai/kimi-code is 2.8.1."),
        "zcode": ("Repo created 2026-09-20. README changelog starts at v3.14.3 on 2026-09-23.", "TypeScript", "Apache-2.0", "macOS, Windows, Linux", "Desktop, local web, terminal TUI, remote SSH and WSL", "GLM Coding Plan supports GLM-5.4, GLM-5.3, and GLM-5.3-Flash. Default inside ZCode not stated.", None, None, "zai-org/ZCode", "12 commits and 3 contributors against a v4.0.0 release: the public history looks squashed or mirrored. Zero issues and zero pull requests."),
        "mistral": ("Repo created 2025-12-08.", "Python 3.12+", "Apache-2.0", "macOS, Linux, Windows", "Terminal. Web and mobile are stated for the Vibe product, not clearly for the CLI.", "Pricing page: for coding, use Mistral Large 4. The price sentence says Mistral Large and does not give the version.", None, None, "mistralai/mistral-vibe", "Pull requests are not accepted. 15 contributors, 109 commits."),
    }
    repo_for = {
        "claude": "claude_code", "codex": "codex_cli", "antigravity": "antigravity_cli",
        "gemini_cli": "gemini_cli", "grok": "grok_build", "deepseek": "deepseek_harness",
        "qwen": "qwen_code", "kimi": "kimi_code", "zcode": "zcode", "mistral": "mistral_vibe",
    }
    for i, (hid, name, lab, cmd, role) in enumerate(HARNESSES):
        r = i + 2
        launched, lang, lic, oss_doc, surfaces, model, ctx, maxout, repo_name, note = rows[hid]
        repo = repos.get(repo_for.get(hid, ""), {})
        vals = [name, lab, cmd, launched, lang, lic, oss_doc, surfaces, model, ctx, maxout,
                repo.get("repo", repo_name), repo.get("created_at", ""), repo.get("pushed_at", ""),
                repo.get("contributors"), repo.get("open_issues"), repo.get("merged_prs"),
                repo.get("commits_total"), repo.get("commits_90d"), repo.get("stable_releases_90d"),
                repo.get("prereleases_90d"), note]
        for c, v in enumerate(vals, 1):
            ws.cell(r, c, v)
        paint_body(ws, r, 1, len(headers), zebra=True)
        ws.cell(r, 1).font = font_bold
        ws.row_dimensions[r].height = 60
        for col in (10, 11, 15, 16, 17, 18, 19, 20, 21):
            ws.cell(r, col).number_format = "#,##0"
            ws.cell(r, col).alignment = wrap_c
    set_widths(ws, [20, 18, 12, 36, 28, 22, 32, 40, 40, 18, 16, 32, 22, 22, 14, 14, 16, 16, 14, 16, 16, 46])
    ws.auto_filter.ref = f"A1:V12"
    ws.print_title_rows = "1:1"


def pricing(wb):
    ws = wb.create_sheet("03 Pricing")
    headers = ["Harness", "Free", "Entry paid plan", "USD/month", "Mid plans, USD/month",
               "Top individual, USD/month", "Team seat, USD/month", "Enterprise",
               "What the limit is", "API key billing", "Source", "Notes"]
    ws.append(headers)
    paint_header(ws, 1, 1, len(headers))
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "B2"
    data = [
        ("Claude Code", "Not for Claude Code. The chat Free plan exists.", "Pro", 20, "Max 100", 200, None,
         "Self-serve Enterprise is $20 per seat per month plus usage at API rates, billed annually.",
         "A rolling 5-hour limit and a weekly limit, as a multiple of Pro. Ultra has no 5-hour limit for verified accounts and 10x Pro weekly. Max and Ultra include Fable up to half the weekly limit.",
         "Yes. Usage credits on paid plans, and API credits bundled on Max ($100) and Ultra ($200).",
         "https://claude.com/pricing",
         "Pro is $17 a month with annual billing, $200 up front. Prices exclude tax. Team seat price was not printed on the page."),
        ("Codex CLI", "Free and Go: GPT-6 Luna in the desktop app, subject to rollout.", "Plus", None, "Pro 100; Pro 200", 500, None,
         "Enterprise and Edu are listed, with SCIM, audit logs, and residency controls. No seat price on the page.",
         "Local-message estimates per 5 hours on Plus, for example 6-50 for GPT-6.2 Astra and 17-180 for GPT-6.2 Sol. Pro plans currently have no 5-hour limit. Weekly limits may apply. Cloud tasks draw more.",
         "Yes. API-key sessions bill at API rates and lose cloud features such as GitHub review and Slack.",
         "https://developers.openai.com/codex/pricing",
         "The Plus dollar amount is not on this page. Go's price is not either. Pro is stated at $100, $200, or $500, with Ultrafast on the $500 tier."),
        ("Antigravity CLI", "Yes. $0 individual plan, weekly baseline quota.", "Google AI Pro", 19.99, "Google AI Ultra 5x 99.99", 199.99, 30,
         "Gemini Enterprise Standard or Plus from $30 per seat per month, or pay as you go with a $0 seat fee.",
         "Free refreshes weekly. Pro and Ultra refresh every 5 hours, with a weekly cap too. Quota depends on how much work the agent does. Several models leave the consumer plans on 30 November 2026.",
         "Business can use API consumption pricing. No bring-your-own-key option is stated for individuals.",
         "https://antigravity.google/pricing and https://one.google.com/about/google-ai-plans/",
         "The $19.99, $99.99, and $199.99 figures are on Google's AI plan pages, not on the Antigravity page, which names the plans and not the prices. US pages."),
        ("Gemini CLI", "No. Free access moved to Antigravity on 18 June 2026.", "Gemini Code Assist", None, None, None, None,
         "The README says it is for Code Assist Standard and Enterprise licences. The seat price was not opened.",
         "Not stated in the README.",
         "Yes. Gemini API key, or Vertex AI.",
         "https://github.com/google-gemini/gemini-cli",
         "A Code Assist price was not collected. Do not reuse the Antigravity prices for this row."),
        ("Grok Build", "Yes, limited. Free is $0 and the limit is unpublished.", "Plus", 8, "Premium 30; Super 100", 200, 30,
         "Team seats match the individual prices: Premium $30, Super $100, Ultra $200. Plus is not sold for teams.",
         "One weekly pool shared across Grok Chat, Imagine, Voice, Bot, Build, and Cursor. Premium is 4x Plus, Super 15x, Ultra 50x. The Plus pool is never given in tokens or requests.",
         "Yes. An API key bills at model rates and is outside the subscription pool.",
         "https://x.ai/pricing and https://docs.x.ai/x-subscription/pricing",
         "Docs page says last updated 11 October 2026. Annual billing is $80, $300, $1,000, and $2,000. Third-party models in Cursor are extra."),
        ("Muse Code", "No free allowance stated.", "Everyday Usage", 5, "High 15; Power 50", 200, None,
         "Not on the pages read.",
         "Everyday is 10-50 prompts per 5 hours. High is 5x, Power 20x, Maximum 80x, each with a weekly cap too. Both windows apply.",
         "Yes. Extra API keys bill per token. The subscription key works only inside the CLI.",
         "https://dev.meta.ai/help/subscriptions/what-is-a-muse-code-subscription",
         "Contributor mode is on by default and trades usage for permission to train on your content. It can be switched off. Wonder and Wonder Full are unavailable in South Korea; Muse Image is unavailable in India."),
        ("DeepSeek Harness", "The software is free. No token allowance was found.", "None", None, None, None, None,
         "Not found.",
         "API rate limits: deepseek-flash concurrency 2,500, deepseek-v4-pro concurrency 500.",
         "Yes. This is the only way to pay.",
         "https://api-docs.deepseek.com/quick_start/pricing",
         "Peak hours are 01:00-04:00 and 06:00-10:00 UTC, Monday to Friday, excluding Chinese public holidays. Off-peak is half price, and includes all weekend hours."),
        ("Qwen Code", "The software is free. A free quota was not found.", "Not confirmed from a vendor page", None, None, None, None,
         "Not opened.",
         "Not opened.",
         "Yes. The README says an API key is the alternative to a Qwen Plus or Pro subscription.",
         "https://github.com/QwenLM/qwen-code",
         "A secondary roundup says Qwen Coding Plan Pro is $50 a month with 6,000 requests per 5 hours. That page was not the vendor's, so the price is not entered."),
        ("Kimi Code CLI", "No free allowance stated.", "Plus", 19, "Pro 39; Max 99", 199, None,
         "Not opened.",
         "New plans keep a rolling 5-hour limit and drop the weekly limit. Usage also draws a monthly shared credit pool.",
         "Yes. Login is Kimi Code OAuth or a Moonshot platform API key.",
         "https://www.kimi.ai/help/membership/membership-pricing",
         "Annual billing is $180, $372, $948, and $1,908. The help page's table was captured 19 October 2026. Prices are in USD."),
        ("ZCode", "The software is free.", "GLM Coding Plan Lite", 18, "Pro and Max: dollar prices not on the official page we opened", None, None,
         "A team plan exists; its price was not opened. The doc points at a separate team-benefits page.",
         "Lite 2,000 credits per 5 hours and 10,000 a week. Pro 12,000 and 60,000. Max 28,000 and 140,000. Off-peak, weekdays outside 14:00-18:00 Singapore time, costs half the credits. No overage: you wait.",
         "Yes. The plan doc also lists an API path, and the README allows a local provider config.",
         "https://docs.z.ai/devpack/overview",
         "Lite 'starting at 18 USD' is the vendor's sentence. Pro and Max dollar amounts appear on a secondary pricing write-up and are not entered. ZCode usage counts 1.5x credits on the secondary page; that multiplier was not on the official page we opened."),
        ("Mistral Vibe", "Yes. Limited coding sessions, messages, and web searches.", "Pro", 14.99, "Team 24.99 per user", 14.99, 24.99,
         "Custom. Audit logs, SAML SSO, private deployments.",
         "Not quantified. Pro is described as up to 40x the image generations of Free, and the FAQ gives Flash answers at 150 a day on Pro and 200 on Team.",
         "Yes. API key sign-in, billed per token.",
         "https://mistral.ai/pricing/",
         "Prices exclude tax. Verified students pay $5.99. The FAQ's API example is Mistral Large at $0.50 in and $1.50 out per million tokens."),
    ]
    for i, row in enumerate(data):
        r = i + 2
        for c, v in enumerate(row, 1):
            ws.cell(r, c, v)
        paint_body(ws, r, 1, len(headers), zebra=True)
        ws.cell(r, 1).font = font_bold
        ws.row_dimensions[r].height = 72
        for col in (4, 6, 7):
            ws.cell(r, col).number_format = '"$"#,##0.00'
            ws.cell(r, col).alignment = wrap_c
    set_widths(ws, [20, 36, 28, 14, 36, 18, 16, 40, 46, 36, 42, 46])
    ws.auto_filter.ref = f"A1:L12"
    ws.print_title_rows = "1:1"


def rates(wb):
    ws = wb.create_sheet("04 Model rates")
    ws["A1"] = "API list prices, USD per million tokens. The illustrative turn is 20,000 uncached input tokens, 80,000 cached input tokens, and 5,000 output tokens. Edit the three assumption cells to recompute every row."
    ws["A1"].font = font_base
    ws.merge_cells("A1:L1")
    ws["A2"] = "Uncached input tokens"
    ws["B2"] = 20000
    ws["C2"] = "Cached input tokens"
    ws["D2"] = 80000
    ws["E2"] = "Output tokens"
    ws["F2"] = 5000
    for col in (2, 4, 6):
        ws.cell(2, col).font = font_bold
        ws.cell(2, col).fill = fill_amber
        ws.cell(2, col).number_format = "#,##0"
        ws.cell(2, col).border = thin
    for col in (1, 3, 5):
        ws.cell(2, col).font = font_bold
        ws.cell(2, col).alignment = left
    ws.row_dimensions[1].height = 32

    headers = ["Harness", "Model", "Role", "Input", "Cached input", "Output", "Context", "Max output",
               "Illustrative turn, USD", "Price in force", "Source"]
    for c, h in enumerate(headers, 1):
        ws.cell(4, c, h)
    paint_header(ws, 4, 1, len(headers))
    rows = [
        ("Claude Code", "Claude Fable 5.2", "Top model. Tied for the harness's best Terminal-Bench 4.1 score.", 8, 0.20, 40, 1_000_000, 128_000, "Current", "https://platform.claude.com/docs/en/about-claude/pricing"),
        ("Claude Code", "Claude Opus 5.5", "Reference model. Tied for the best Terminal-Bench 4.1 score, at a lower run cost than Fable.", 4, 0.20, 20, 1_000_000, 128_000, "Current", "https://platform.claude.com/docs/en/about-claude/pricing"),
        ("Claude Code", "Claude Sonnet 5.5", "Mid tier.", 2, 0.10, 10, 1_000_000, 128_000, "Current", "https://platform.claude.com/docs/en/about-claude/pricing"),
        ("Claude Code", "Claude Haiku 5.5, prompt at or under 100k", "Cheap tier. Price doubles above 100k prompt tokens.", 0.10, 0.01, 0.50, 1_000_000, 128_000, "Current", "https://platform.claude.com/docs/en/about-claude/pricing"),
        ("Codex CLI", "GPT-6.2 Astra", "Reference model. Best Terminal-Bench 4.1 and best Bug Hunt row.", 8, 0.40, 40, None, None, "Current, standard speed, USD pay-as-you-go", "https://developers.openai.com/codex/pricing"),
        ("Codex CLI", "GPT-6.2 Sol", "Cheaper sibling, announced the same day.", 2, 0.10, 10, None, None, "Current, standard speed", "https://developers.openai.com/codex/pricing"),
        ("Antigravity CLI", "Gemini 4 Carbon", "Reference model. Best Terminal-Bench 4.1 row.", 2, 0.10, 10, 1_048_576, 1_048_576, "Through 30 November 2026. Doubles on 1 December.", "https://aistudio.google.com/docs/pricing"),
        ("Antigravity CLI", "Gemini 4 Carbon, from 1 Dec 2026", "Same model, post-introductory price.", 4, 0.20, 20, 1_048_576, 1_048_576, "From 1 December 2026", "https://aistudio.google.com/docs/pricing"),
        ("Antigravity CLI", "Gemini 4 Neon", "Best Bug Hunt row. Not on the free plan.", 3, 0.15, 15, 1_048_576, 65_536, "Current", "https://aistudio.google.com/docs/pricing"),
        ("Antigravity CLI", "Gemini 4 Hydrogen", "On the free Antigravity plan.", 1.50, 0.075, 7.50, 1_048_576, 1_048_576, "Current. Free-tier API use is not billed; paid is.", "https://aistudio.google.com/docs/pricing"),
        ("Grok Build", "grok-4.7, prompt under 200k", "Reference model. The illustrative turn is under the threshold.", 2, 0.50, 6, 500_000, None, "Current", "https://docs.x.ai/docs/models"),
        ("Grok Build", "grok-4.7, prompt at or over 200k", "Long-context rate, charged on every token in the request.", 4, 1.00, 12, 500_000, None, "Current", "https://docs.x.ai/docs/models"),
        ("Muse Code", "Muse Wonder", "Reference model. Best Terminal-Bench 4.1 row.", 4, 0.20, 20, 1_000_000, None, "Launched 12 October 2026", "https://dev.meta.ai/resources/blog/build-with-muse-wonder"),
        ("Muse Code", "Muse Spark 1.3", "Cheaper model. The contributor variant is $0.10 / $0.002 / $0.20 and is used to train.", 1.25, 0.15, 4.25, 1_000_000, None, "Current, not used to train", "https://dev.meta.ai/products/muse-code"),
        ("Muse Code", "Muse Wonder Full", "Subscription only, on the $50 and $200 plans. No API price published.", None, None, None, None, None, "No token price", "https://dev.meta.ai/resources/blog/build-with-muse-wonder"),
        ("DeepSeek Harness", "deepseek-flash, off-peak", "Reference model. V4.1-Flash-1017. Off-peak is most hours.", 0.15, 0.003, 0.60, 1_000_000, 384_000, "Current", "https://api-docs.deepseek.com/quick_start/pricing"),
        ("DeepSeek Harness", "deepseek-flash, peak", "Peak is weekday 01:00-04:00 and 06:00-10:00 UTC.", 0.30, 0.006, 1.20, 1_000_000, 384_000, "Current", "https://api-docs.deepseek.com/quick_start/pricing"),
        ("DeepSeek Harness", "deepseek-v4-pro, off-peak", "Larger model. Weaker than Flash on Terminal-Bench 4.1.", 0.66, 0.022, 1.98, 1_000_000, 384_000, "Current", "https://api-docs.deepseek.com/quick_start/pricing"),
        ("Mistral Vibe", "Mistral Large, version unnamed", "Reference model. The page recommends Large 4 for coding and prices 'Mistral Large' without the version.", 0.50, 0.05, 1.50, None, None, "Current. Cached rate is the stated 90% discount.", "https://mistral.ai/pricing/"),
    ]
    for i, row in enumerate(rows):
        r = 5 + i
        for c, v in enumerate(row, 1):
            ws.cell(r, c, v)
        # Illustrative cost in column I, formula.
        if row[3] is None:
            ws.cell(r, 9, None)
        else:
            ws.cell(r, 9, f"=$B$2/1000000*D{r}+$D$2/1000000*E{r}+$F$2/1000000*F{r}")
        paint_body(ws, r, 1, len(headers), zebra=True)
        ws.cell(r, 1).font = font_bold
        ws.row_dimensions[r].height = 30
        for col in (4, 5, 6):
            ws.cell(r, col).number_format = '"$"#,##0.000'
        ws.cell(r, 9).number_format = '"$"#,##0.0000'
        for col in (7, 8):
            ws.cell(r, col).number_format = "#,##0"
    note = 5 + len(rows) + 1
    ws.merge_cells(start_row=note, start_column=1, end_row=note, end_column=8)
    ws.cell(note, 1, "Cached input for Claude is the 5-minute cache-hit price. Cache writes cost more and are not in the illustration. Gemini cache prices are implicit caching; explicit caching is not supported on Gemini 4. Grok's cached rate is higher, relative to input, than the others, so a turn that mostly hits cache saves Grok less. DeepSeek's cached column is a cache hit, and the discount is far steeper than a percentage of input. Mistral's cached price is input times 0.10, from the sentence 'cached input tokens reduce input cost by up to 90%'. Qwen, Kimi, and Z.ai token prices were not opened. Gemini 4 Neon's default synchronous max output is 65,536; long decode reaches the full window.")
    ws.cell(note, 1).font = font_small
    ws.cell(note, 1).alignment = wrap
    ws.row_dimensions[note].height = 60
    set_widths(ws, [22, 46, 55, 12, 14, 12, 14, 14, 20, 42, 55])
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:K{4+len(rows)}"
    ws.print_title_rows = "4:4"

    chart = BarChart()
    chart.type = "bar"
    chart.style = 10
    chart.title = "Illustrative turn, USD"
    data = Reference(ws, min_col=9, min_row=4, max_row=4 + len(rows))
    cats = Reference(ws, min_col=2, min_row=5, max_row=4 + len(rows))
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.legend = None
    chart.height = 10
    chart.width = 20
    chart.series[0].graphicalProperties.solidFill = TEAL
    ws.add_chart(chart, "A27")


def features(wb):
    ws = wb.create_sheet("05 Features")
    ws.cell(1, 1, "Y, documented. P, documented with a limit. N, documented as absent. Blank, not stated in the pages read. Blank is not a finding. Notes for every mark are in the columns to the right of the score block, one column per harness.")
    ws.merge_cells("A1:L1")
    ws["A1"].font = font_small
    ws["A1"].alignment = wrap
    ws.row_dimensions[1].height = 28
    ws.cell(3, 1, "Feature")
    for i, (hid, name, lab, cmd, role) in enumerate(HARNESSES):
        ws.cell(3, 2 + i, name)
    paint_header(ws, 3, 1, 1 + len(HARNESSES))
    fills = {"Y": PatternFill("solid", fgColor="CDEBD8"), "P": PatternFill("solid", fgColor="FDE8C8"),
             "N": PatternFill("solid", fgColor="F6D0D0")}
    fonts = {"Y": Font(name="Calibri", size=10, bold=True, color=GREEN),
             "P": Font(name="Calibri", size=10, bold=True, color=AMBER),
             "N": Font(name="Calibri", size=10, bold=True, color=RED)}
    for r, (key, label) in enumerate(FEATURES, 4):
        ws.cell(r, 1, label).font = font_base
        ws.cell(r, 1).alignment = left
        ws.cell(r, 1).border = thin
        for i, (hid, *_) in enumerate(HARNESSES):
            status, _note = feature(hid, key)
            cell = ws.cell(r, 2 + i, status or None)
            cell.alignment = wrap_c
            cell.border = thin
            cell.fill = fills.get(status, fill_grey)
            cell.font = fonts.get(status, Font(name="Calibri", size=10, color="94A3B8"))
        ws.row_dimensions[r].height = 18
    base = 4 + len(FEATURES)
    ws.cell(base, 1, "Documented yes").font = font_bold
    ws.cell(base + 1, 1, "Documented partial").font = font_bold
    ws.cell(base + 2, 1, "Documented no").font = font_bold
    ws.cell(base + 3, 1, "Not stated").font = font_bold
    ws.cell(base + 4, 1, "Feature score, 0-100").font = font_bold
    for i in range(len(HARNESSES)):
        col = get_column_letter(2 + i)
        ws.cell(base, 2 + i, f'=COUNTIF({col}4:{col}{base-1},"Y")')
        ws.cell(base + 1, 2 + i, f'=COUNTIF({col}4:{col}{base-1},"P")')
        ws.cell(base + 2, 2 + i, f'=COUNTIF({col}4:{col}{base-1},"N")')
        ws.cell(base + 3, 2 + i, f'=COUNTBLANK({col}4:{col}{base-1})')
        ws.cell(base + 4, 2 + i, f'=({col}{base}+0.5*{col}{base+1})/{len(FEATURES)}*100')
        for r in range(base, base + 5):
            ws.cell(r, 2 + i).font = font_bold
            ws.cell(r, 2 + i).alignment = wrap_c
            ws.cell(r, 2 + i).border = thin
            ws.cell(r, 2 + i).fill = fill_pale
        ws.cell(base + 4, 2 + i).number_format = "0.0"
        ws.cell(base + 4, 2 + i).fill = PatternFill("solid", fgColor="D9E4F2")
    for r in range(base, base + 5):
        ws.cell(r, 1).border = thin
        ws.cell(r, 1).fill = fill_pale

    note_col = 2 + len(HARNESSES) + 1
    ws.cell(3, note_col, "Notes")
    paint_header(ws, 3, note_col, note_col)
    for r, (key, label) in enumerate(FEATURES, 4):
        bits = []
        for hid, name, *_ in HARNESSES:
            status, note = feature(hid, key)
            if note:
                bits.append(f"{name} [{status}]: {note}")
        ws.cell(r, note_col, " ".join(bits)).font = font_small
        ws.cell(r, note_col).alignment = wrap
        ws.cell(r, note_col).border = thin
    ws.column_dimensions[get_column_letter(note_col)].width = 80
    ws.column_dimensions["A"].width = 52
    for i in range(len(HARNESSES)):
        ws.column_dimensions[get_column_letter(2 + i)].width = 14
    ws.freeze_panes = "B4"
    ws.auto_filter.ref = f"A3:{get_column_letter(1+len(HARNESSES))}{3+len(FEATURES)}"
    ws.print_title_rows = "3:3"
    ws.page_setup.orientation = "landscape"
    ws.oddHeader.center.text = "Features"


def benchmarks(wb):
    ws = wb.create_sheet("06 Benchmarks")
    ws["A1"] = "Terminal-Bench 4.1, best row per harness. Resolution rate, read from tbench.ai on 2026-11-29. Cost and tokens are for the whole benchmark run, not per task. A harness with no row here has not published a score on its own agent."
    ws["A1"].font = font_base
    ws["A1"].alignment = wrap
    ws.merge_cells("A1:H1")
    ws.row_dimensions[1].height = 30
    headers = ["Rank on the board", "Harness", "Model", "Effort", "Resolution", "95% interval", "Tokens", "Run cost, USD", "Model release"]
    for c, h in enumerate(headers, 1):
        ws.cell(3, c, h)
    paint_header(ws, 3, 1, len(headers))
    tb = [
        (1, "GitHub Copilot CLI (not a row in this comparison)", "Copilot Fusion", "max", 0.712, 0.029, 3.3e9, 2000, "2026-11-17"),
        (2, "Claude Code", "Claude Opus 5.5", "max", 0.658, 0.031, 8.0e9, 4700, "2026-09-22"),
        (2, "Claude Code", "Claude Fable 5.2", "max", 0.658, 0.028, 15.7e9, 16500, "2026-11-09"),
        (4, "Antigravity CLI", "Gemini 4 Carbon", "high", 0.645, 0.032, 3.8e9, 1400, "2026-10-28"),
        (5, "Claude Code", "Claude Sonnet 5.5", "max", 0.639, 0.030, 19.4e9, 7300, "2026-09-28"),
        (6, "Codex CLI", "GPT-6.2 Astra", "max", 0.621, 0.023, 1.1e9, 1400, "2026-11-17"),
        (7, "Codex CLI", "GPT-6.2 Sol", "max", 0.615, 0.028, 1.1e9, 300, "2026-11-17"),
        (8, "Antigravity CLI", "Gemini 4 Neon", "xhigh", 0.612, 0.028, 3.2e9, 1900, "2026-11-18"),
        (18, "Muse Code", "Muse Wonder", "xhigh", 0.470, 0.038, 5.5e9, 2500, "2026-10-12"),
        (22, "Grok Build", "Grok 4.7", "xhigh", 0.388, 0.036, 5.5e9, 3700, "2026-09-21"),
        (27, "Muse Code", "Muse Ember", "xhigh", 0.306, 0.038, 8.1e9, 200, "2026-11-09"),
        (41, "Muse Code", "Muse Spark 1.3", "xhigh", 0.148, 0.030, 9.0e9, None, "2026-09-02"),
    ]
    for i, row in enumerate(tb):
        r = 4 + i
        for c, v in enumerate(row, 1):
            ws.cell(r, c, v)
        paint_body(ws, r, 1, len(headers), zebra=True)
        ws.cell(r, 5).number_format = "0.0%"
        ws.cell(r, 6).number_format = "0.0%"
        ws.cell(r, 7).number_format = '#,##0.0,,"B"'
        ws.cell(r, 8).number_format = '"$"#,##0'
        if row[1].startswith("GitHub"):
            for c in range(1, len(headers) + 1):
                ws.cell(r, c).fill = fill_grey
    ws.cell(17, 1, "Models from Kimi, DeepSeek, Qwen, Z.ai, and Mistral appear on this board inside Claude Code, not inside their own harness. Those rows are on the full board and are not repeated here, because they measure Claude Code plus that model. Gemini CLI's README says it should not be used to benchmark Gemini 4, and it has no row. Source: https://www.tbench.ai/leaderboard/terminal-bench/4.0, which rendered the 4.1 board.")
    ws.merge_cells("A17:I17")
    ws["A17"].font = font_small
    ws["A17"].alignment = wrap
    ws.row_dimensions[17].height = 36

    ws["A19"] = "Bug Hunt Bench, 105 real bugs in two production repos, graded blind on the diff. Updated 25 November 2026, 226 rows. The score is planted bugs fixed. Extras are real defects that were not planted and are not in the score. A row with more than one run is the mean. Source: https://github.com/phuryn/bug-hunt-bench"
    ws["A19"].font = font_base
    ws["A19"].alignment = wrap
    ws.merge_cells("A19:L19")
    ws.row_dimensions[19].height = 32
    headers2 = ["Own harness?", "Harness used", "Lab", "Model", "Effort", "Runs", "Fixed, of 105",
                "Repo 1, of 45", "Repo 2, of 60", "Wall, minutes", "Cost, USD", "Cost kind", "Date"]
    for c, h in enumerate(headers2, 1):
        ws.cell(21, c, h)
    paint_header(ws, 21, 1, len(headers2), fill_teal)
    hunt = [
        ("Yes", "Codex CLI", "OpenAI", "GPT-6.2 Astra", "max", 3, 62.7, 25.7, 37, 122, 28.35, "list", "2026-11-18"),
        ("Yes", "Antigravity CLI", "Google", "Gemini 4 Neon", "xhigh", 3, 61, 22.3, 38.7, 56, 34.42, "list", "2026-11-25"),
        ("Yes", "Codex CLI", "OpenAI", "GPT-6.2 Sol", "max", 3, 54.7, 20.7, 34, 68, 7.00, "list", "2026-11-18"),
        ("Yes", "Claude Code", "Anthropic", "Fable 5.2", "max", 3, 58, 23, 35, 143, 139.65, "list", "2026-11-09"),
        ("Yes", "Claude Code", "Anthropic", "Opus 5.5", "max", 3, 41.7, 19, 22.7, 67, 58.53, "list", "2026-09-23"),
        ("Yes", "DeepSeek Harness", "DeepSeek", "DeepSeek V4.1 Flash 1017", "max", 7, 42.7, 19, 23.7, 62, 1.84, "bill", "2026-10-18"),
        ("Yes", "Muse Code", "Meta", "Muse Wonder Full 1.0", "max", 2, 42, 21.5, 20.5, 145, None, "not reported", "2026-10-14"),
        ("Yes", "Grok Build", "xAI", "Grok 4.7", "xhigh", 5, 29, 13, 16, 45, 22.96, "floor", "2026-10-08"),
        ("No", "Claude Code", "Moonshot", "Kimi K3.1 Pro", "max", 3, 36, 17, 19, 65, 13.76, "bill", "2026-10-23"),
        ("No", "Claude Code", "Z.ai", "GLM-5.4", "max", 1, 28, 13, 15, 70, None, "not reported", "2026-11-24"),
        ("No", "Claude Code", "Alibaba", "Qwen3.8-Flash", "max", 1, 26, 13, 13, 97, 1.81, "list", "2026-09-11"),
        ("No", "Claude Code", "Mistral", "Mistral Large 4", "high", 3, 15, 5, 10, 111, 11.95, "bill", "2026-10-07"),
    ]
    for i, row in enumerate(hunt):
        r = 22 + i
        for c, v in enumerate(row, 1):
            ws.cell(r, c, v)
        paint_body(ws, r, 1, len(headers2), zebra=True)
        ws.cell(r, 11).number_format = '"$"#,##0.00'
        if row[0] == "No":
            for c in range(1, len(headers2) + 1):
                if ws.cell(r, c).fill.fgColor is None or True:
                    ws.cell(r, c).fill = fill_grey
        ws.cell(r, 7).font = font_bold
    ws.cell(35, 1, "Grey rows are the lab's model running inside Claude Code, so they are not a score for Kimi Code, ZCode, Qwen Code, or Vibe. Cost kinds are not comparable: list is a token estimate at published rates, bill is an invoice, floor is a reconstructed lower bound. The bench's author reports a 9-point range of 105 on a fixed configuration, so gaps of a few points between single runs are noise. Nineteen of the 105 bugs have never been fixed by any model. Source README, updated 25 November 2026.")
    ws.merge_cells("A35:L35")
    ws["A35"].font = font_small
    ws["A35"].alignment = wrap
    ws.row_dimensions[35].height = 36

    ws["A37"] = "One controlled comparison, not a benchmark. Sunbin Kim, 25 November 2026: the same local Qwen3.8-Flash-Next (3-bit, about 130 tokens/second) and the same two prompts, one harness at a time, no network. Four harnesses produced a working page. Sample size is one run each. https://sunbin.kim/one-local-model-five-coding-agent-harnesses/"
    ws["A37"].font = font_base
    ws["A37"].alignment = wrap
    ws.merge_cells("A37:G37")
    ws.row_dimensions[37].height = 32
    headers3 = ["Harness", "Version", "Minutes", "Model requests", "Tokens generated", "Code written", "Worked"]
    for c, h in enumerate(headers3, 1):
        ws.cell(39, c, h)
    paint_header(ws, 39, 1, len(headers3))
    local = [
        ("Claude Code", "2.1.326", 8.9, 49, 63000, "541 lines, 2 files", "Yes"),
        ("Codex CLI", "0.169.0", 33.0, 184, 218000, "1,610 lines, 3 files", "Yes"),
        ("DeepSeek Harness", "0.2.2-rc.3", 10.4, 38, 71000, "611 lines, 3 files", "Yes"),
        ("Grok Build, Chat Completions", "1.0.77", 14.1, 50, 103000, "1,277 lines, 8 files", "No"),
        ("Grok Build, Responses API", "1.0.77", 74.8, 493, 511000, "1,219 lines, 4 files", "No"),
        ("Antigravity SDK, not the CLI", "0.1.23", 57.3, 172, 366000, "3,025 lines, 10 files", "Page worked; run stopped at the context limit before prompt 2"),
    ]
    for i, row in enumerate(local):
        r = 40 + i
        for c, v in enumerate(row, 1):
            ws.cell(r, c, v)
        paint_body(ws, r, 1, len(headers3), zebra=True)
        ws.cell(r, 4).number_format = "#,##0"
        ws.cell(r, 5).number_format = "#,##0"
    ws.cell(47, 1, "The author says Antigravity CLI cannot point at a local OpenAI-compatible server, which is why the SDK was used, and that Grok Build's failure was a tool-call mismatch with this model rather than a test of Grok Build on Grok. OpenCode, which is not a lab harness, finished fastest at 7.3 minutes and is omitted here.")
    ws.merge_cells("A47:G47")
    ws["A47"].font = font_small
    ws["A47"].alignment = wrap
    ws.row_dimensions[47].height = 30

    set_widths(ws, [42, 32, 28, 16, 16, 16, 18, 16, 16, 16, 14, 16, 16])
    ws.freeze_panes = "A4"
    ws.print_title_rows = "3:3"


def distribution(wb, github, registry):
    ws = wb.create_sheet("07 Distribution")
    ws["A1"] = f"Registry snapshot {github['collected_at_utc']}. Stars, issues, and commits come from the GitHub GraphQL API. Downloads come from api.npmjs.org and pypistats.org. Download columns are blank where the harness has no package on that registry; that usually means a curl installer, not zero users."
    ws["A1"].font = font_base
    ws["A1"].alignment = wrap
    ws.merge_cells("A1:N1")
    ws.row_dimensions[1].height = 32
    headers = ["Harness", "Repo", "Stars", "Forks", "Watchers", "Contributors", "Open issues",
               "Closed issues", "Open pull requests", "Merged pull requests", "Commits, 30 days",
               "Commits, 90 days", "Package", "Downloads, 7 days", "Downloads, 30 days"]
    for c, h in enumerate(headers, 1):
        ws.cell(3, c, h)
    paint_header(ws, 3, 1, len(headers))
    repo_for = [
        ("Claude Code", "claude_code", "npm", "claude_code"),
        ("Codex CLI", "codex_cli", "npm", "codex_cli"),
        ("Antigravity CLI", "antigravity_cli", None, None),
        ("Gemini CLI", "gemini_cli", "npm", "gemini_cli"),
        ("Grok Build", "grok_build", None, None),
        ("Muse Code", None, None, None),
        ("DeepSeek Harness", "deepseek_harness", "npm", "deepseek_harness"),
        ("Qwen Code", "qwen_code", "npm", "qwen_code"),
        ("Kimi Code CLI", "kimi_code", "npm", "kimi_code"),
        ("ZCode", "zcode", None, None),
        ("Mistral Vibe", "mistral_vibe", "pypi", "mistral_vibe"),
    ]
    for i, (name, key, reg, rkey) in enumerate(repo_for):
        r = 4 + i
        repo = github["repos"].get(key, {}) if key else {}
        pkg = registry[reg][rkey] if reg else {}
        vals = [name, repo.get("repo", "no public repo"), repo.get("stars"), repo.get("forks"),
                repo.get("watchers"), repo.get("contributors"), repo.get("open_issues"),
                repo.get("closed_issues"), repo.get("open_prs"), repo.get("merged_prs"),
                repo.get("commits_30d"), repo.get("commits_90d"),
                pkg.get("package"), pkg.get("last-week"), pkg.get("last-month")]
        for c, v in enumerate(vals, 1):
            ws.cell(r, c, v)
        paint_body(ws, r, 1, len(headers), zebra=True)
        ws.cell(r, 1).font = font_bold
        for c in range(3, 16):
            ws.cell(r, c).number_format = "#,##0"
    set_widths(ws, [20, 36, 12, 12, 12, 14, 14, 14, 16, 16, 16, 16, 28, 18, 18])
    ws.freeze_panes = "C4"
    ws.auto_filter.ref = "A3:O14"
    ws.print_title_rows = "3:3"

    chart = BarChart()
    chart.type = "bar"
    chart.style = 10
    chart.grouping = "clustered"
    chart.title = "Commits in the last 30 days"
    data = Reference(ws, min_col=11, min_row=3, max_row=14)
    cats = Reference(ws, min_col=1, min_row=4, max_row=14)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.legend = None
    chart.height = 8
    chart.width = 18
    chart.series[0].graphicalProperties.solidFill = NAVY
    ws.add_chart(chart, "A17")

    chart2 = BarChart()
    chart2.type = "bar"
    chart2.style = 10
    chart2.title = "GitHub stars"
    data2 = Reference(ws, min_col=3, min_row=3, max_row=14)
    chart2.add_data(data2, titles_from_data=True)
    chart2.set_categories(cats)
    chart2.legend = None
    chart2.height = 8
    chart2.width = 18
    chart2.series[0].graphicalProperties.solidFill = TEAL
    ws.add_chart(chart2, "A34")


def sources(wb, collected):
    ws = wb.create_sheet("08 Sources")
    headers = ["#", "What it supports", "URL", "Read"]
    ws.append(headers)
    paint_header(ws, 1, 1, 4)
    items = [
        ("Claude plans, feature gates, training opt-out, enterprise seat price", "https://claude.com/pricing", "2026-11-29"),
        ("Claude API rates, context, max output", "https://platform.claude.com/docs/en/about-claude/pricing", "2026-11-29"),
        ("Claude Code surfaces and features", "https://code.claude.com/docs/en/overview", "2026-11-29"),
        ("Claude Code README, licence absence, Windows install", "https://github.com/anthropics/claude-code", "2026-11-29"),
        ("Codex plans, usage estimates, feature table, USD token rates", "https://developers.openai.com/codex/pricing", "2026-11-29"),
        ("Codex README, licence, install", "https://github.com/openai/codex", "2026-11-29"),
        ("Antigravity plans and included capabilities", "https://antigravity.google/pricing", "2026-11-29"),
        ("Antigravity README, data opt-out, Windows install", "https://github.com/google-antigravity/antigravity-cli", "2026-11-29"),
        ("Google AI Plus, Pro, and Ultra prices", "https://one.google.com/about/google-ai-plans/", "2026-11-29"),
        ("Gemini API rates for Carbon, Neon, Hydrogen, Flash", "https://aistudio.google.com/docs/pricing", "2026-11-29"),
        ("Gemini CLI status, features, and the June 2026 move", "https://github.com/google-gemini/gemini-cli", "2026-11-29"),
        ("Grok model rates and context", "https://docs.x.ai/docs/models", "2026-11-29"),
        ("X Subscription prices and the shared usage pool", "https://x.ai/pricing", "2026-11-29"),
        ("X Subscription team seats, annual prices", "https://docs.x.ai/x-subscription/pricing", "2026-11-29"),
        ("Grok Build on web and mobile", "https://x.ai/news/grok-build-for-everyone", "2026-11-29"),
        ("Grok Build README, licence, user-guide index", "https://github.com/xai-org/grok-build", "2026-11-29"),
        ("Muse Code subscription prices and limits", "https://dev.meta.ai/help/subscriptions/what-is-a-muse-code-subscription", "2026-11-29"),
        ("Muse Code subscription mechanics and contributor mode", "https://dev.meta.ai/docs/muse-code/subscriptions", "2026-11-29"),
        ("Muse Spark token rates", "https://dev.meta.ai/products/muse-code", "2026-11-29"),
        ("Muse Wonder launch price and description", "https://dev.meta.ai/resources/blog/build-with-muse-wonder", "2026-11-29"),
        ("Muse Code launch date, secondary", "https://venturebeat.com/orchestration/meta-enters-the-ai-coding-wars-with-muse-spark-1-2-and-muse-code-with-persistent-async-background-agents", "2026-11-29"),
        ("DeepSeek API rates, context, peak hours", "https://api-docs.deepseek.com/quick_start/pricing", "2026-11-29"),
        ("DeepSeek Harness README", "https://github.com/deepseek-ai/deepseek-harness", "2026-11-29"),
        ("DeepSeek Harness CLI help, headless and approvals", "https://github.com/deepseek-ai/deepseek-harness/blob/master/docs/cli-help.md", "2026-11-29"),
        ("Qwen Code README, features, install, licence", "https://github.com/QwenLM/qwen-code", "2026-11-29"),
        ("Kimi Code CLI README", "https://github.com/MoonshotAI/kimi-code", "2026-11-29"),
        ("Kimi membership prices", "https://www.kimi.ai/help/membership/membership-pricing", "2026-11-29"),
        ("Kimi CLI archived, successor notice", "https://github.com/MoonshotAI/kimi-cli/issues/2661", "2026-11-29"),
        ("ZCode README", "https://github.com/zai-org/ZCode", "2026-11-29"),
        ("GLM Coding Plan quotas and the $18 starting price", "https://docs.z.ai/devpack/overview", "2026-11-29"),
        ("Mistral Vibe README and telemetry switch", "https://github.com/mistralai/mistral-vibe", "2026-11-29"),
        ("Mistral plan prices and the Mistral Large token example", "https://mistral.ai/pricing/", "2026-11-29"),
        ("Terminal-Bench 4.1 board", "https://www.tbench.ai/leaderboard/terminal-bench/4.0", "2026-11-29"),
        ("Bug Hunt Bench README and table", "https://github.com/phuryn/bug-hunt-bench", "2026-11-29"),
        ("Same model, five harnesses, one GPU", "https://sunbin.kim/one-local-model-five-coding-agent-harnesses/", "2026-11-29"),
        ("GitHub star, issue, commit, and release counts", "GitHub GraphQL API, via collect_metrics.py", collected),
        ("npm download counts", "https://api.npmjs.org", collected),
        ("PyPI download counts", "https://pypistats.org", collected),
    ]
    for i, (what, url, when) in enumerate(items, 1):
        ws.append([i, what, url, when])
        paint_body(ws, i + 1, 1, 4, zebra=True)
        ws.cell(i + 1, 3).font = Font(name="Calibri", size=10, color="1D4E89")
    set_widths(ws, [6, 78, 110, 22])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:D{1+len(items)}"
    ws.print_title_rows = "1:1"


def gaps(wb):
    ws = wb.create_sheet("09 Not collected")
    ws["A1"] = "Deliberately blank, so the other sheets do not hide a hole."
    ws["A1"].font = font_h2
    headers = ["Item", "Why it is blank"]
    ws.append([None, None])
    ws["A3"] = "Item"
    ws["B3"] = "Why it is blank"
    paint_header(ws, 3, 1, 2)
    gaps = [
        ("Company revenue and valuation, all eleven labs", "No earnings release, blog post, or filing was opened in this pass. Secondary estimates were not copied in."),
        ("Codex Plus and Go dollar prices", "The Codex pricing page lists Free at $0 and Pro at $100, $200, and $500. Plus and Go are named without a price."),
        ("Claude Team seat price", "The pricing page describes Team and does not print a monthly seat price. Enterprise self-serve is printed, at $20 plus usage."),
        ("Gemini Code Assist seat price", "The Gemini CLI README names the licence and not the price."),
        ("Qwen Coding Plan price", "A secondary page says Pro is $50 a month. The vendor page was not opened, so the cell is blank."),
        ("GLM Coding Plan Pro and Max dollar prices", "The vendor page prints quotas and 'starting at 18 USD'. It does not print Pro or Max prices."),
        ("Kimi, Qwen, and GLM API token rates", "Those pricing pages were not opened. Credit multipliers on the GLM plan are not dollars."),
        ("GPT-6.2 context window and max output", "Not on the Codex pricing page."),
        ("Mistral Large 4 context window, and confirmation that the $0.50/$1.50 rate is Large 4", "The pricing FAQ says 'Mistral Large' and, separately, recommends Large 4 for coding."),
        ("Muse Code feature inventory", "The pages opened are billing and launch pages. Hooks, MCP, skills, sandbox, and worktrees are blank because of that, not because a page denied them."),
        ("ZCode and Mistral Vibe feature inventory", "Scored from the README and the pricing page. Their longer docs were not opened, so most feature cells are blank."),
        ("Grok Build behaviour after 29 September 2026", "The public mirror was last pushed that day. Rates and prices come from live docs; feature marks that cite the user guide are as of the mirror."),
        ("Hands-on speed, reliability, and cost per task", "Nothing was installed. The one controlled comparison on the benchmark sheet is Sunbin Kim's, with a sample of one."),
        ("Security posture", "No sandbox implementation was read. A Y on sandbox means a vendor page names one."),
    ]
    for i, (item, why) in enumerate(gaps):
        r = 4 + i
        ws.cell(r, 1, item).font = font_bold
        ws.cell(r, 2, why).font = font_base
        ws.cell(r, 1).alignment = wrap
        ws.cell(r, 2).alignment = wrap
        ws.cell(r, 1).border = thin
        ws.cell(r, 2).border = thin
        ws.cell(r, 1).fill = fill_amber
        ws.row_dimensions[r].height = 32
    set_widths(ws, [78, 120])
    ws.freeze_panes = "A4"
    ws.print_title_rows = "3:3"


if __name__ == "__main__":
    main()
