# M365 God-Tier Admin Tool (v4.1)

A single-file PowerShell WinForms GUI for Microsoft 365 administrators. Its main job is
**cleaning up the OneDrive sites of disabled users** and reclaiming storage. It also includes
Entra security review, non-work file scanning, tenant license/mailbox actions, Teams cleanup and
storage monitoring.

> **Warning:** several buttons permanently delete data or change tenant-wide settings.
> Read the "Safety" section before using the red and orange buttons.

---

## 1. Requirements

| Item | Details |
|------|---------|
| PowerShell | **Windows PowerShell 5.1 only.** The script exits under PowerShell 7 (the SharePoint Online module does not run there). |
| Modules | `Microsoft.Graph.Authentication`, `Microsoft.Online.SharePoint.PowerShell`, `ExchangeOnlineManagement`, `ImportExcel`. Missing modules are installed automatically for the current user. |
| Roles | An account that can administer SharePoint (SPO admin), Graph (read scopes), Exchange Online and Purview/Compliance. |
| Network | Access to Microsoft 365 endpoints for Graph, SharePoint admin, Exchange Online and Purview. |
| Disk | Logs and reports are written to `C:\temp` (created automatically). |

## 2. Starting the tool

1. Rename the file to `.ps1` (for example `Empty_SPO_Sites_RecyleBinv3_8.ps1`).
2. Open **Windows PowerShell 5.1** (not PowerShell 7).
3. Run:
   ```powershell
   powershell.exe -ExecutionPolicy Bypass -File .\Empty_SPO_Sites_RecyleBinv3_8.ps1
   ```
4. Fill in the top bar:
   - **SPO admin URL**: for example `https://<tenant>-admin.sharepoint.com`
   - **Purview/EXO UPN**: your admin account
5. Click **CONNECT ALL**. The indicators `[O] Graph`, `[O] SPO`, `[O] Exchange`, `[O] Purview` show the state.
   Use **DISCONNECT** to close all sessions.

## 3. Tabs overview

| Tab | Purpose |
|-----|---------|
| **1. Storage Cleanup** | Find OneDrives of disabled/inactive users and safely delete and purge them. Main workflow. |
| **2. Entra Security Hero** | Collect alerts, incidents, risky users, risk detections, Secure Score and Conditional Access posture. Per-user actions: revoke sessions, force password change, enable MFA, disable account. |
| **3. Non-Work File Scanner** | Scan selected OneDrives for risky or non-work file types, delete files, build an extension inventory, and manage the tenant sync block list. |
| **4. Tenant Power Admin** | Load all users, assign or remove licenses, convert mailboxes to shared, enable litigation hold. |
| **5. Teams Guardian** | List Teams inactive for 90 days, then archive (reversible) or delete (30-day soft delete). |
| **6. Storage Sync** | Check tenant storage and the recycle bin, purge soft-deleted sites, show the daily usage trend. |

---

## 4. Tab 1: Storage Cleanup (recommended workflow)

### Filters
- **Min size GB**: only list OneDrives at or above this size.
- **Inactive (days)**: minimum days without activity.
- **Disabled accounts only**: restrict the list to disabled users.
- **SIMULATION (dry-run purge)**: Safe Purge and PHL Clean report what they would do and change nothing.
- **PHL older than (days)** and **PHL: delete permanently**: settings for Preservation Hold Library cleanup.

### Loading the list
- **SCAN ALL SPO SITES**: lists all OneDrive sites from SharePoint admin. Users are read from Entra in bulk.
- **SCAN USAGE REPORT**: lists OneDrives from the Microsoft 365 usage report.
- **IMPORT CSV/XLSX**: import a list of UPNs and look up their OneDrive and sign-in activity.
- **REFRESH DETAILS**: re-read size, activity, sign-in and status for ticked rows (or all rows if none are ticked).
- **SELECT DISABLED**, **REMOVE TICKED ROWS**, **COPY URLS**, **EXPORT CSV**: grid helpers.

### Buttons
| Button | What it does | Changes data? |
|--------|--------------|---------------|
| DETECT | Finds retention policies that apply to OneDrive. | No |
| 1. PROVISION | Triggers OneDrive provisioning. | Yes (creates site) |
| 2. GRANT ADMIN | Makes you Site Collection Admin on the ticked OneDrives. | Yes (permissions) |
| PHASE 1: EXCLUDE | Adds the ticked sites as exceptions to the retention policies (100-exclusion limit per policy, handled in waves). | Yes (policy) |
| CHECK PREFLIGHT | Read-only safety check of each ticked site. | No |
| DIAGNOSE EXCLUSIONS | Read-only: shows what each retention policy holds and why a site is blocked. | No |
| **SAFE PURGE** | Soft-deletes and then **permanently purges** the ticked OneDrives. | **Yes, irreversible** |
| FORCE SYNC | Verifies deletions have replicated and refreshes storage numbers. | No |
| CLEAN EXCLUSIONS | Removes exclusions to free the 100-slot limit. | Yes (policy) |
| PROOF REPORT | Exports the audit trail of this session. | No |
| TENANT STORAGE | Shows real tenant storage. | No |
| PHL SCAN | Read-only: count and size of the Preservation Hold Library per OneDrive. | No |
| PHL CLEAN | Deletes preserved copies older than N days from the Preservation Hold Library. Honours SIMULATION. | **Yes** |
| CANCEL | Stops the running operation. | n/a |

### Recommended order
1. Connect, then **SCAN ALL SPO SITES** with *Disabled accounts only* ticked.
2. Review the list. Export it (**EXPORT CSV**) as a backup record.
3. Tick a **small pilot batch** (2-3 users with no business need for the data).
4. **DETECT** the retention policies, then **PHASE 1: EXCLUDE** if policies apply.
5. **CHECK PREFLIGHT**. Only rows reported as deletable are processed.
6. Tick **SIMULATION** and run **SAFE PURGE** once as a dry run.
7. Untick SIMULATION and run **SAFE PURGE** for real (see "Safety").
8. **FORCE SYNC** to confirm the sites are gone, then **PROOF REPORT**.

### Preflight statuses
The Preflight Status column explains why each site can or cannot be deleted, for example:
- *Live (no OneDrive policy) - will soft-delete and purge*: ready.
- *Live + excluded*: ready, exclusions in place.
- *NOT excluded [slots n/100] from: ...*: run Phase 1 (or Clean Exclusions if a policy is full).
- *Site archived*: blocked.
- *In recycle bin*: can be purged.
- *Site not found in SPO*: nothing to delete.

---

## 5. Tab 3: Non-Work File Scanner and sync block list

- **SCAN SELECTED ONEDRIVES**: walks every folder in the ticked OneDrives and lists matching files.
- **DELETE SELECTED FILES**: permanently deletes ticked files (irreversible).
- **EXTENSION INVENTORY**: counts extensions found in the ticked OneDrives. **EXPORT INVENTORY** saves it.
- **VIEW SYNC POLICY**: shows the current tenant `ExcludedFileExtensions` value.
- **ADD SCANNED EXTS**: appends every extension found by the last scan to the block list text box.
- **EXPORT POLICY TEXT**: saves the list and the equivalent `Set-SPOTenant` command to a text file.
- **APPLY SYNC POLICY**: writes the list to the tenant.

### Read this before using APPLY SYNC POLICY
- It runs `Set-SPOTenant -ExcludedFileExtensions` and **affects all users in the organization**.
- It **replaces** the whole tenant list with what is in the text box. It does not merge with the existing list.
  Run **VIEW SYNC POLICY** first and copy anything you need to keep.
- The text box is pre-filled with the full default list:
  `exe, msi, bat, cmd, ps1, vbs, dll, sys, scr, com, pif, jar, lnk, reg, hta, cpl, msc, gadget, application, appref-ms, xbap, deploy, manifest, crx, xpi, wsf`.
  If you only want a limited first phase (for example `msi,deploy,manifest`), **edit the box before applying**.
- The **Allowed** box lists extensions that are always removed from the list before applying (for example `ps1,lnk`).
- Users who sync folders from their `C:` drive (installers, ClickOnce applications) may see files that no
  longer sync. Run **EXTENSION INVENTORY** first, pilot with a limited list, and keep the exported policy text as a rollback record.

---

## 6. Tab 6: Storage Sync

- **CHECK STORAGE NOW**: reads quota, live used storage, the recycle bin and the Microsoft report, then compares with the last check.
- **PURGE TICKED FROM RECYCLE BIN**: permanently removes soft-deleted sites. Storage is only released after the purge.
- **REPORT TREND**: daily OneDrive / SharePoint storage for the last 30 days.
- **EXPORT BIN CSV**: exports the recycle bin list.

Microsoft usage reports can lag by up to 4 hours, so numbers may not drop immediately.

---

## 7. Safety

- Safe Purge only acts on **ticked rows** that pass preflight. Archived or not-excluded sites are skipped.
- A confirmation dialog lists the sites and total size. If any belong to an **Active** user, it adds a
  **"WARNING: n belong to ACTIVE users"** line. Do not continue if you see it.
- For a real purge you must also type `PURGE`.
- Purged data cannot be recovered. Export the list first and keep the audit CSV.
- The tool never changes your own account in the security tab (disable, password, MFA and license actions skip it).
- Test every new batch with **SIMULATION** first.

## 8. Logs and output files

| File | Content |
|------|---------|
| `C:\temp\M365_SuperHero.log` | Full session log with timestamps. |
| `C:\temp\PurgeAudit_yyyyMMdd.csv` | Result of each purge (Purged / Failed / Skipped / Simulated). |
| `C:\temp\ForceSync_yyyyMMdd_HHmmss.csv` | Replication check results. |

---

## 9. Troubleshooting

### "Quota exceeded - raising quota and retrying" then "STEP raise-quota failed: An error was encountered while retrieving the user profile"
**Cause:** the OneDrive is over its storage quota, so the delete is refused. The tool tries to raise the
quota with `Set-SPOSite -StorageQuota 5242880 -StorageQuotaWarningLevel 5000000`, but that call needs the
owner's SharePoint user profile, which is missing or broken for some disabled accounts.

**Options:**
1. Click **2. GRANT ADMIN** for the failed sites, empty both recycle bins and delete content until the site is
   under quota, then run **SAFE PURGE** again. This does not need the user profile.
2. Check the user in SharePoint admin center, User profiles, Manage User Profiles. If the profile is missing,
   it may need to be recreated (for example by temporarily re-enabling the account), then raise the quota and purge.
3. Do not delete the Entra accounts as a shortcut if you need to keep their mailboxes.

Also check the Preservation Hold Library (**PHL SCAN**) and recycle bins. They count against quota.

### Other common issues
| Symptom | What to try |
|---------|-------------|
| Script exits immediately | You are in PowerShell 7. Start **Windows PowerShell 5.1**. |
| SPO connection fails | The tool retries with device authentication. Check the admin URL spelling. |
| "Retention policy list is empty" | Press **DETECT**, or type the policy names (separated by `;`). |
| "At least one policy is full" | Run **CLEAN EXCLUSIONS** (limit is 100 exclusions per policy). |
| Status shows "Unknown" | Press **REFRESH DETAILS** after connecting Graph. |
| Site still listed after purge | Wait and run **FORCE SYNC**; replication can take time. |

---

## 10. Support notes

- The tool is a single script; keep a copy of each version you run in production.
- When asking for help, include the relevant lines from `C:\temp\M365_SuperHero.log`
  (remove names or UPNs you do not want to share).
