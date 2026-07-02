# Get-AdoServerActiveCommitters

Counts unique **active committers** on an **Azure DevOps Server (on-prem)** collection, for **GitHub Advanced Security (GHAS)** per-committer budget forecasting.

Read-only. Pure first-party REST API. No third-party modules. Nothing leaves your network.

---

## What it measures

GHAS bills **one license per active committer**:

> an identity present in a **push** made within the last **N days** (default **90**), deduplicated across the whole estate, **Git only**, regardless of when the underlying commit was originally *authored*.

Azure DevOps **Server** (on-prem) has **no native committer estimator** — the cloud-only `meterUsageEstimate` API does not exist on-prem. This script reproduces the metric using only the documented REST API:

```text
GET {collection}/_apis/git/repositories
GET {collection}/_apis/git/repositories/{repoId}/pushes?searchCriteria.fromDate=...
```

- The committer identity is taken from each push's `pushedBy` field — the resolved Azure DevOps / Active Directory identity. Its `uniqueName` carries the domain alias (e.g. `DOMAIN\jdoe`) that is synced to Entra ID.
- The **deduplication key** is `pushedBy.id` (the identity GUID) — the on-prem equivalent of the cloud committer report's `cuid`.

Verified against **Azure DevOps Server 2022.0.1** (REST `api-version 7.0`).

---

## Requirements

- **PowerShell 7.0+** (`#Requires -Version 7.0`)
- Network access to the Azure DevOps Server collection
- A **Personal Access Token (PAT)** with scope **Code = Read**

Run it on a jump box that can reach the server.

---

## Quick start

```powershell
# Fully interactive — prompts for collection URL, PAT, and options
.\Get-AdoServerActiveCommitters.ps1
```

```powershell
# Provide the collection and window up front — prompts only for the PAT
.\Get-AdoServerActiveCommitters.ps1 -CollectionUrl https://devops.contoso.net/main -Days 90
```

```powershell
# On-prem server with an internal / self-signed TLS certificate
.\Get-AdoServerActiveCommitters.ps1 -CollectionUrl https://devops.contoso.net/tfs/main -SkipCertificateCheck
```

Any parameter you pass on the command line skips its interactive prompt, so a fully-parameterised run is unattended.

---

## Parameters

| Parameter | Type | Default | Description |
| --- | --- | --- | --- |
| `-CollectionUrl` | string | *prompted* | Full URL to the ADO Server **collection** (what the team calls "the org"), e.g. `https://devops.contoso.net/main` or `https://devops.contoso.net/tfs/main`. |
| `-Pat` | securestring | *prompted (hidden)* | Personal Access Token, scope **Code = Read**. |
| `-Days` | int | `90` | Look-back window in days. `90` is the GHAS definition. |
| `-OutputFolder` | string | timestamped folder next to the script | Destination folder for the CSV/HTML reports. |
| `-ServiceAccountPattern` | string | built-in regex | Regex used to **flag** (not remove) build/service/bot identities so a human-only number is also reported. Override if your service accounts follow a different naming pattern. |
| `-IncludeCommitEmails` | switch | off | Also expand every push to collect git author/committer emails. Slower (one extra REST call per push); the committer count and AD alias do **not** need it. |
| `-SkipCertificateCheck` | switch | off | Skip TLS validation, for servers using an internal/self-signed certificate. |

---

## Output

All reports are written to the output folder (default: `report-<yyyy-MM-dd_HHmm>` next to the script).

| File | Description |
| --- | --- |
| `committer-report.html` | Self-contained HTML report — big headline numbers plus every statistic. **Open this in a browser.** |
| `committers-90d.csv` | One row per unique committer identity: AD alias, display name, identity GUID, first/last push, push count, projects, repos, and a service-account flag. |
| `committer-by-repo-90d.csv` | One row per identity **per repository**. |
| `unresolved-authors-90d.csv` | *(only with `-IncludeCommitEmails`)* commit author emails that didn't map to any pusher identity. |
| `run.log` | Full session transcript. No secrets — the PAT and auth header are never written. |
| `error.txt` | Written only on failure — a focused dump of the exception (HTTP status, response body, URL in flight, stack trace). |

### Headline numbers

The report shows three counts:

- **Total** active committers (the GHAS license baseline)
- **Excluding services** — human-only count
- **Flagged as service** — build/service/bot identities

**Forecast:** multiply *Total* (or the human-only number) by your GHAS per-active-committer price to estimate the monthly licensing cost.

---

## Creating the PAT

1. In Azure DevOps Server: **User settings → Personal access tokens → New Token**.
2. Scope: **Code → Read**.
3. Copy the token and paste it when prompted (input is hidden), or pass it via `-Pat`.

---

## Notes on the count

- **Git only.** TFVC is not counted — GHAS active committers are a Git-only concept.
- **Disabled repositories are skipped.**
- The window is enforced **by push date** (client-side guard), so it's exactly the last *N* days even if the server filter were lenient.
- Service accounts are **flagged, not removed** — they still count toward GHAS, but you also get a human-only number.

---

## Troubleshooting

| Symptom | Fix |
| --- | --- |
| **401 / 403** | PAT expired or missing the **Code (Read)** scope. |
| **TLS / certificate** error | Re-run with `-SkipCertificateCheck`. |
| **404 / 4xx** | Check the collection URL and that this is Azure DevOps Server 2022. |
| **400 `VssInvalidPreviewVersionException`** (`...must be supplied ... 7.0-preview`) | Handled automatically — the script detects this and retries every call with the `-preview` api-version. No action needed. |

On any failure the script writes `run.log` and `error.txt` to the output folder — send both to your Microsoft contact for diagnosis.

---

## Design notes

- **Read-only** and idempotent — it only issues `GET` requests.
- Retries with exponential backoff on throttling (`429`) and transient `5xx`; fails fast on auth/cert/DNS errors.
- Never calls `exit`, so running `.\Get-AdoServerActiveCommitters.ps1` directly in a console won't close your terminal. For automation, the process exit code is `0` on success and `1` on failure (`pwsh -File ...`).
