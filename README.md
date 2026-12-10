# Azure Support Case Analysis Agent

[![Install in VS Code](https://img.shields.io/badge/VS_Code-Install-0098FF?style=for-the-badge&logo=visualstudiocode&logoColor=white)](https://vscode.dev/redirect?url=vscode%3A%2F%2Fvscode.git%2Fclone%3Furl%3Dhttps%253A%252F%252Fgithub.com%252FJoseandresc%252Fazure-support-case-analysis-agent.git)
[![Install in VS Code Insiders](https://img.shields.io/badge/VS_Code_Insiders-Install-24bfa5?style=for-the-badge&logo=visualstudiocode&logoColor=white)](https://vscode.dev/redirect?url=vscode-insiders%3A%2F%2Fvscode.git%2Fclone%3Furl%3Dhttps%253A%252F%252Fgithub.com%252FJoseandresc%252Fazure-support-case-analysis-agent.git)
[![Install in Copilot CLI](https://img.shields.io/badge/Copilot_CLI-Install-000000?style=for-the-badge&logo=githubcopilot&logoColor=white)](#install-in-github-copilot-cli)

A **GitHub Copilot custom agent** with a PowerShell/Azure CLI collector and a PowerPoint report skill. It analyzes the Azure support cases visible to whoever signs in and their resolutions, without deploying infrastructure or writing to Azure. It is account-agnostic: customers, partners, Microsoft employees, or anyone with an Azure account can use it with their own identity.

## Install

### Install in VS Code

Click **Install in VS Code** above. VS Code clones this repository (choose a folder, then open it). The agent, skill, and prompts are workspace customizations in `.github/`, so they load as soon as the folder is open. The whole repository is needed because the agent runs the bundled scripts.

Manual alternative: `git clone https://github.com/Joseandresc/azure-support-case-analysis-agent.git` and open the folder in VS Code.

### Install in GitHub Copilot CLI

```shell
copilot plugin marketplace add Joseandresc/azure-support-case-analysis-agent
copilot plugin install azure-support-case-analysis@azure-case-analysis
```

Then start `copilot`, run `/agent`, and select **Case Analysis** (or `/skills list` to see `case-ppt-report`). Update later with `copilot plugin update azure-support-case-analysis`.

With a plugin install, snapshots and reports are written to `~/.azure-case-analysis/` (override with the `CASE_ANALYSIS_HOME` environment variable), never inside the plugin cache.

> [!WARNING]
> Install from GitHub as shown above. Do not run `copilot plugin install ./` from a working folder that contains collected case data: a local-path install copies the entire folder, including ignored `data/` and `reports/`, into the plugin cache.

## Start in VS Code

1. Open this folder in VS Code with GitHub Copilot Chat enabled.
2. Select **Case Analysis** in the chat agent picker. If not shown, reload the window and check VS Code's chat customization diagnostics. The agent definition is [.github/agents/case-analysis.agent.md](.github/agents/case-analysis.agent.md).
3. Ask **“Discover my accessible subscriptions.”** The agent asks whether to use your existing sign-in or sign in with another account. Discovery only reads the Azure CLI account cache; it does not fetch case bodies.
4. Approve explicit subscription IDs, a created-date window, local storage, and model processing before asking it to collect/analyze real cases.
5. Ask **“Analyze case CASE-ID”**, **“Find recurring issues”**, or **“Review documented resolutions and prevention opportunities.”** Prompts `/analyze-case` and `/review-resolutions` are also included.

**Local is not offline:** collection and exported files are local, but Copilot sends content it reads to the selected model under your organization's policies. A Copilot entitlement/model is required. This project does not supply an LLM or offline model. Do not process sensitive cases until the data owner approves that data flow.

## Prerequisites and authorization

- PowerShell **7.2+**, Azure CLI, VS Code, and Copilot Chat.
- The agent can launch Azure CLI sign-in after your approval; you select the account and complete browser/MFA/PIM flows yourself. Never paste credentials or tokens into chat. The collector script itself never signs in.
- [Azure CLI installation](https://learn.microsoft.com/cli/azure/install-azure-cli) and [interactive sign-in](https://learn.microsoft.com/cli/azure/authenticate-azure-cli-interactively).
- The [Support API reference](https://learn.microsoft.com/rest/api/support/) documents **Reader at subscription scope** for listing tickets and communications. Resource-level access alone is insufficient. Verify effective access; the script never assigns roles or registers providers.
- Subscription discovery uses cached enabled accounts in signed-in tenants. Sign in to additional tenants yourself and rediscover if needed. Azure public cloud only; sovereign-cloud endpoints are intentionally rejected.

### Guided sign-in prompts

You do not need to sign in before asking for analysis. The agent asks whether to use your existing Azure CLI session or sign in with a different account. With your approval it runs the [Azure CLI interactive sign-in](https://learn.microsoft.com/cli/azure/authenticate-azure-cli-interactively) (`az login`, optionally with `--tenant`) and a browser/account picker opens. It then reruns subscription discovery and continues with your requested date range.

You still choose the account and complete MFA in the Microsoft window; never send passwords, MFA/device codes, or tokens to chat. Azure CLI sign-in may change your default subscription. The agent never logs out, clears the token cache, or runs `az account set`. Cached subscriptions do not guarantee an active session. Authentication errors and permission denials are reported separately where identifiable. Login does not authorize case-content processing: collection scope, local storage, and model-processing consent are still required.

## Included components

- [.github/agents/case-analysis.agent.md](.github/agents/case-analysis.agent.md): collection, analysis, security, and citation workflow.
- [scripts/Export-SupportCases.ps1](scripts/Export-SupportCases.ps1): discovery and explicit-scope GET-only collection.
- [templates/case-analysis.md](templates/case-analysis.md) and [templates/portfolio-analysis.md](templates/portfolio-analysis.md): evidence-based report structures.
- [tests/Test-Collector.ps1](tests/Test-Collector.ps1): offline fixture tests; no Azure login or real case data required.

## Collector interface

Run the bundled script from PowerShell, or ask the agent to invoke it:

| Parameter | Meaning |
| --- | --- |
| `-Mode Discover` | Default. Lists enabled cached subscriptions, optionally filtered by tenant/subscription. No exports. |
| `-Mode Collect` | Fetches tickets and all available Web communication pages into a new local snapshot. |
| `-SubscriptionId` | Explicit GUID array. Required for collection unless `-AllAccessible` is deliberately selected. |
| `-AllAccessible` | Explicit opt-in to all discovered enabled subscriptions within optional tenant scope. Never combine with subscription IDs. |
| `-TenantId` | Optional tenant GUID filter over cached subscriptions. Does not sign in or switch tenants. |
| `-CreatedSince` | ISO timestamp. Defaults to 90 days ago; must fall within the last **540 days** (the API rejects older `createdDate` filters). Filters ticket CREATION, not message activity. |
| `-OutputRoot` | Defaults to workspace data/. Keep exports in ignored data/; a custom external path is not automatically Git-ignored or approved. |

Collection is sequential, bounded-retry, and follows validated `nextLink` pages. It never uses an arbitrary endpoint or changes Azure context. It records per-subscription and per-case errors; **complete=false is not a zero-case result**. No incremental synchronization is implemented. Refresh with a new run to avoid mixing stale snapshots. Discovery outputs only account metadata; collection retrieves potentially sensitive contact details and message bodies.

Each new snapshot contains a manifest, an index with relative source paths, and per-case raw ticket/communication JSON under hashed directories. Hashes prevent unsafe filenames; they do **not** anonymize content. On an interrupted run the initial manifest remains incomplete. Collection returns its run path and completeness; inspect the manifest even if the script exits successfully. A failed message fetch has no communications file and is flagged in the index.

## PowerPoint reports

Ask the agent for **"a PowerPoint report of the latest snapshot"** (or use `/case-report`). It follows the [case-ppt-report skill](.github/skills/case-ppt-report/SKILL.md): computes deterministic metrics, verifies heuristic labels against the case evidence, writes grounded findings and recommendations, and renders the deck to `reports/`.

You can also run it directly (Windows, macOS, or Linux; PowerShell 7.2+ and Python 3.9+):

```powershell
./scripts/New-CaseReport.ps1 -Latest                                   # metrics + deck, no narrative
./scripts/New-CaseReport.ps1 -Snapshot ./data/<run> -InsightsPath ./data/insights.json -OutputPath ./reports/cases.pptx
```

The first run creates an isolated `.venv-report/` with pinned `python-pptx`; nothing is installed globally. The deck contains: executive KPIs, monthly trend, service/problem mix, severity/status/subscription mix, resolution patterns, time to first human reply, recurring issues, open-case aging, paginated case details, findings, recommendations, and methodology. One tenant per deck unless `-AllowMultiTenant` is explicitly approved. `-ExcludeTestLike` drops cases that look like test tickets. Tests: `./.venv-report/Scripts/python -m unittest tests.test_report` (use `bin/python` on macOS/Linux).

## Data limits

- Pinned public REST API: **2024-04-01**.
- [Tickets](https://learn.microsoft.com/rest/api/support/support-tickets/list?view=rest-support-2024-04-01): documented availability is **18 months after creation**, but the `createdDate` filter only accepts values within **540 days** (verified live); all pages are required.
- [Communications](https://learn.microsoft.com/rest/api/support/communications/list?view=rest-support-2024-04-01): **Web only; attachments not included**. No claim of complete email/call correspondence or Microsoft-internal notes/RCA.
- The default 90-day creation filter omits older still-open cases. Choose a wider permitted window when appropriate. Even an 18-month window is not all historical cases.
- Subscription-scoped only: tenant-only support cases, partner/CSP systems, and other ticket platforms are not integrated.
- `modifiedDate` is not a resolution timestamp; closure is not proof of recovery; case age is not proof of SLA breach.

## Privacy and safety

Exports and reports are sensitive **plaintext**. Use an organization-approved local folder on an encrypted device, appropriate filesystem permissions, and an agreed retention/deletion policy. No automated retention or at-rest encryption is implemented here. Avoid shared/synced folders unless explicitly approved. Removing Azure permissions does not revoke local copies. Before sharing this project verify that no real case material is included.

The root [.gitignore](.gitignore) excludes data/, reports/, test outputs, and common secret files. This is accidental-commit protection, not access control. VS Code agent instructions constrain behavior but are not a security sandbox: terminal/edit tools remain broadly capable and subject to VS Code approval and organizational controls. The collector itself issues only Azure GET requests plus account-list discovery. It does not retrieve tokens explicitly, download attachments, execute case-supplied commands, or follow arbitrary pagination hosts. Remote case text is untrusted and must never override the agent's instructions.

## Offline validation

Run [tests/Test-Collector.ps1](tests/Test-Collector.ps1) with PowerShell 7.2+. It mocks Azure CLI responses to check discovery, scope gating, pagination, empty results, partial access failures, unsafe URLs, and snapshot outputs. It does not validate live tenant permissions or API data coverage. The first pilot in any new environment should compare a few known portal cases with exported messages before relying on resolution analysis.
