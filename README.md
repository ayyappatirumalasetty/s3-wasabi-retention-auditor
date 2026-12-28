# S3 / Wasabi Retention Auditor

A **vendor-neutral, read-only** auditing tool for **Wasabi** and **S3-compatible** buckets with **Versioning** and **Object Lock** enabled.

It answers the questions backup and cloud FinOps teams run into every day:
- *Why is my bucket 5x larger than my live files?*
- *How much deleted/overwritten history is still locked (`COMPLIANCE` / `GOVERNANCE` / Legal Hold) vs. free to purge right now?*
- *On which dates do my locked versions expire?*
- *Which prefixes/folders hold the most reclaimable space?*

It produces a single formatted **Excel workbook** (with charts and plain-English findings) — and **never modifies or deletes anything** in your bucket.

---

## Key Features

- **100% Vendor-Neutral** — Uses only standard S3 API metadata (`ListObjectVersions`, `GetObjectRetention`, `GetObjectLegalHold`). Works with any backup or application workload (Veeam, Commvault, Rubrik, custom apps, etc.).
- **High-Performance Hybrid Collector** — Parallel Python (`boto3`) listing and `HEAD` retention queries backed by a **low-memory SQLite checkpoint**.
- **Resumable Scans** — Interrupted runs resume right where they left off using `-Resume`.
- **Multi-Sheet Executive Excel Report** — Generated automatically via `ImportExcel` (Microsoft Excel does **not** need to be installed):
  - **Dashboard** — KPI cards, plain-English findings, and 3 overview charts.
  - **Retention Cohorts** — Groups versions by write date (`LastModified`), lock mode, expiry date, and lock state, with daily write-volume charts.
  - **Expiry Timeline** — Day-by-day (or month-by-month) schedule of when locked data becomes purgeable, plus cumulative free-to-delete area chart.
  - **Top Folders** — Configurable prefix depth (`-FolderDepth`) showing total size, live data, locked history, free-to-delete history, and **`% reclaimable now`**.
  - **Cost Estimate** *(optional)* — Separate sheet with an editable price-per-TB-per-month cell.
  - **Guide & Glossary** — Plain-English explanations of versioning, delete markers, `COMPLIANCE`, `GOVERNANCE`, Legal Hold, and cohorts.
  - **Detail Data** — Filterable per-version table with `TopFolder` column. Automatically splits across sheets or writes a full CSV when buckets exceed Excel's 1M-row limit (`-ExcelDetail Auto`).
- **Key Anonymization** — Optional `-AnonymizeKeys` switch replaces filenames with a short SHA-256 hash while preserving folder prefixes and extensions so reports can be safely shared with managers or vendors.
- **Optional Windows GUI** — `WasabiRetentionReport-GUI.ps1` provides a clean WPF front-end with live progress tracking and ETA.

---

## Architecture

```mermaid
flowchart LR
    A[Wasabi / S3 Bucket] -->|Parallel ListObjectVersions| B[Embedded Python Collector]
    A -->|Parallel Retention & Legal Hold| B
    B -->|Checkpoints & SQL Aggregation| C[(Local SQLite DB)]
    C -->|summary.json + Detail CSVs| D[PowerShell Excel Builder]
    D --> E[Formatted .xlsx Report]
    D --> F[Optional Full CSV Export]
```

---

## Prerequisites

- **PowerShell 7+** (Windows)
- **Python 3.9+** with `boto3` (`pip install boto3`)
- PowerShell modules (auto-checked by the script):
  - `ImportExcel`
  - `AWS.Tools.Common`
  - `AWS.Tools.S3`

---

## Quick Start (CLI)

1. Configure a read-only Wasabi/S3 credentials profile (see [`policies/readonly-iam-policy.json`](policies/readonly-iam-policy.json)):
   ```powershell
   aws configure --profile wasabi
   ```

2. Run the audit:
   ```powershell
   .\Get-WasabiRetentionReport.ps1 `
       -Bucket my-backup-bucket `
       -Endpoint "https://s3.eu-west-1.wasabisys.com" `
       -Region "eu-west-1" `
       -Profile wasabi
   ```

3. Common options:
   ```powershell
   # Group Top Folders 2 levels deep and anonymize object keys for sharing
   .\Get-WasabiRetentionReport.ps1 -Bucket my-backup-bucket -Profile wasabi -FolderDepth 2 -AnonymizeKeys

   # Resume an interrupted scan
   .\Get-WasabiRetentionReport.ps1 -Bucket my-backup-bucket -Profile wasabi -Resume

   # Scan only one prefix and export full CSV without the Cost Estimate sheet
   .\Get-WasabiRetentionReport.ps1 -Bucket my-backup-bucket -Profile wasabi -Prefix "backups/" -ExportCsv -NoCostSheet
   ```

## Quick Start (GUI)

Run the WPF front-end in the same folder as `Get-WasabiRetentionReport.ps1`:

```powershell
pwsh .\WasabiRetentionReport-GUI.ps1
```

---

## Key Parameters

| Parameter | Default | Description |
| :--- | :--- | :--- |
| `-Bucket` | *(required)* | Target bucket name |
| `-Endpoint` | `https://s3.eu-west-1.wasabisys.com` | S3-compatible endpoint URL |
| `-Region` | `eu-west-1` | Bucket region |
| `-Profile` | `wasabi` | AWS CLI credentials profile name |
| `-Prefix` | `""` | Optional prefix to limit the scan |
| `-FolderDepth` | `1` | Number of `/` path segments used for `Top Folders` & `TopFolder` |
| `-AnonymizeKeys` | `$false` | Hash object filenames while preserving folder prefix & extension |
| `-Threads` | `64` | Parallel retention (`HEAD`) threads |
| `-ListThreads` | `24` | Parallel listing threads |
| `-ExcelDetail` | `Auto` | `Auto`, `All`, `NoDeleteMarkers`, or `None` |
| `-PricePerTBMonth` | `6.99` | Initial USD/TB/month value for the optional Cost Estimate sheet |
| `-NoCostSheet` | `$false` | Omit the Cost Estimate sheet |
| `-ExportCsv` | `$false` | Always write the full detail CSV alongside the Excel workbook |
| `-Resume` | `$false` | Reuse an existing SQLite checkpoint from an interrupted run |

---

## Security Notes

- **Read-only by design:** Uses only `List*` and `Get*` S3 API calls.
- **Minimal permissions:** Attach [`policies/readonly-iam-policy.json`](policies/readonly-iam-policy.json) to a dedicated audit IAM user.
- **Credential handling:** Credentials are passed to the collector through process environment variables, never command-line arguments.

---

## License

Released under the [MIT License](LICENSE).
