<div align="center">

# Active Directory Scripts

**PowerShell scripts for Active Directory inventory, health checks, groups, and cleanup**

مجموعة سكربتات PowerShell لإدارة Active Directory: فحوصات سلامة وتقارير وإدارة جماعية للمستخدمين والأجهزة والمجموعات.

[![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-5391FE?style=for-the-badge&logo=powershell&logoColor=white)](https://learn.microsoft.com/en-us/powershell/)
[![Platform](https://img.shields.io/badge/Platform-Windows-0F172A?style=for-the-badge)](https://www.microsoft.com/windows)
[![License](https://img.shields.io/badge/License-MIT-F59E0B?style=for-the-badge)](LICENSE)
[![CI](https://github.com/mabdulkadr/ActiveDirectory-Scripts/actions/workflows/ci.yml/badge.svg)](https://github.com/mabdulkadr/ActiveDirectory-Scripts/actions/workflows/ci.yml)

</div>

## Overview

**Active Directory Scripts** is a production-oriented toolkit of standalone PowerShell tools covering the most common Active Directory tasks: health checks, reporting, bulk user management, computer lifecycle, and group synchronization. Each tool ships in its own folder with a dedicated README, works independently, and depends only on the RSAT **ActiveDirectory** module on Windows PowerShell 5.1+. It is built for IT operations and helpdesk teams that manage users, computers, groups, and Domain Controllers every day.

## Features

- **Get AD Health** (`Get-ADHealth\`) — Domain Controller health check covering DNS, ICMP, uptime, time sync, disk, services, and `DCDIAG`, delivered as an HTML report.
- **Active Directory Reports** (`ActiveDirectoryReports\`) — Six menu-driven HTML inventory reports: computers, Domain Controllers, workstations, servers, account status, and OS grouping.
- **AD Groups Report** (`AD-GroupsReport\`) — Full group inventory CSV with metadata, member-type counts, nesting, and inactivity flags.
- **Get AD Users Details** (`Get-ADUsers-Details\`) — OU-scoped user inventory with inactivity calculation and desktop CSV export.
- **Disable Users in OU** (`DisableUsersInOU\`) — Bulk-disables every enabled user account in an OU, with per-user logging and optional CSV report.
- **Disable-InactiveComputers** (`Disable-InactiveComputers\`) — Identifies stale computer objects by last logon and optionally disables or deletes them with an HTML audit trail.
- **Add-UsersFromCSVToADGroup** (`Add-UsersFromCSVToADGroup\`) — Bulk-adds users to a group from a CSV file, skipping existing members.
- **Shadow Group** (`Shadow-Group\`) — Keeps a group in exact sync with the users of one or more OUs, with dry-run mode and a per-run change cap.
- **Join Unjoin Computer Tool** (`JoinUnjoinComputerTool-GUI\`) — WPF GUI for helpdesk teams to join, disjoin, and clean up computer objects across AD and Microsoft Entra ID, with light/dark theme.

## Requirements

| Item | Requirement |
| --- | --- |
| Operating System | Windows 10 / Windows 11 / Windows Server 2016+ (domain-joined) |
| PowerShell | Windows PowerShell **5.1 or later** |
| Module | RSAT: Active Directory module (`ActiveDirectory`) on the machine running the tool |
| Permissions | Per-tool permissions are documented in each tool's own README. Most scripts are **read-only**; the disable/delete/add tools require write rights in AD |

## Installation

```powershell
git clone https://github.com/mabdulkadr/ActiveDirectory-Scripts.git
```

Each tool is **self-contained**: copy a tool folder and run its script without shared dependencies.

## Usage

Run a tool's script from its own folder; parameters and options are documented in each tool's README and in the script's comment-based help (`Get-Help .\ScriptName.ps1 -Detailed`). Quick start:

```powershell
# Domain Controller health check with HTML report
.\Get-ADHealth\Get-ADHealth.ps1
```

## Examples

- **Daily health check:** run `Get-ADHealth.ps1` against your Domain Controllers to produce the HTML health report (DNS, services, time sync, disk, `DCDIAG`).
- **Safe group sync:** run `Sync-ShadowGroup.ps1` in dry-run mode first to preview the changes before letting it sync a group with the users of an OU.

## Index

| Tool | File | Description | Exit codes |
| --- | --- | --- | --- |
| Get AD Health (CLI) | `Get-ADHealth\Get-ADHealth.ps1` | Comprehensive Domain Controller health check with HTML report and optional SMTP delivery. | 0 = Success, 1 = Failure |
| Active Directory Reports (CLI) | `ActiveDirectoryReports\Invoke-ActiveDirectoryReport.ps1` | Menu-driven HTML inventory for AD computers, Domain Controllers, workstations, servers, account status, and OS grouping. | 0 = Success, 1 = Failure |
| AD Groups Report (CLI) | `AD-GroupsReport\Get-ADGroupReport.ps1` | Full domain group inventory with membership, nesting, and inactivity analysis. | 0 = Success, 1 = Failure |
| Get AD Users Details (CLI) | `Get-ADUsers-Details\Get-ADUserDetails.ps1` | OU-scoped user inventory with account attributes and inactivity metrics. | 0 = Success, 1 = Failure |
| Disable Users in OU (CLI) | `DisableUsersInOU\Disable-ADUserInOU.ps1` | Bulk disables every enabled user account in a target OU. | 0 = Success, 1 = Failure |
| Disable-InactiveComputers (CLI) | `Disable-InactiveComputers\Disable-ADInactiveComputer.ps1` | Finds stale computer accounts and optionally disables or deletes them. | 0 = Success, 1 = Failure |
| Add-UsersFromCSVToADGroup (CLI) | `Add-UsersFromCSVToADGroup\Add-UsersFromCSVToADGroup.ps1` | Bulk-adds users to an AD group from a CSV file, skipping existing members. | 0 = Success, 1 = Failure |
| Shadow Group (CLI) | `Shadow-Group\Sync-ShadowGroup.ps1` | Synchronizes a group with the users of one or more OUs, with dry-run mode and a change cap. | 0 = Success, 1 = Failure |
| Join Unjoin Computer Tool (GUI) | `JoinUnjoinComputerTool-GUI\JoinUnjoinComputerTool-v2.ps1` | WPF GUI for domain join/disjoin, AD object deletion, Entra ID enrollment, and device snapshots. | 0 = Normal exit after the user closes the window |

Project structure:

```text
ActiveDirectory-Scripts
|
|-- ActiveDirectoryReports\
|   `-- Invoke-ActiveDirectoryReport.ps1
|-- AD-GroupsReport\
|   `-- Get-ADGroupReport.ps1
|-- Add-UsersFromCSVToADGroup\
|   `-- Add-UsersFromCSVToADGroup.ps1
|-- Disable-InactiveComputers\
|   `-- Disable-ADInactiveComputer.ps1
|-- DisableUsersInOU\
|   `-- Disable-ADUserInOU.ps1
|-- Get-ADHealth\
|   `-- Get-ADHealth.ps1
|-- Get-ADUsers-Details\
|   `-- Get-ADUserDetails.ps1
|-- JoinUnjoinComputerTool-GUI\
|   |-- JoinUnjoinComputerTool-v1.ps1
|   `-- JoinUnjoinComputerTool-v2.ps1
|-- Shadow-Group\
|   `-- Sync-ShadowGroup.ps1
`-- README.md
```

## Safety

- Most scripts are **read-only**; always review the destructive tools (`DisableUsersInOU`, `Disable-InactiveComputers`, `Shadow-Group`) against a staging OU first.
- Apply the per-tool security requirements from each README. Never hard-code credentials in these scripts.
- The GUI tool (`JoinUnjoinComputerTool-GUI`) must be run from an **elevated** PowerShell session: open PowerShell as Administrator first — the tool does not elevate itself.

## Logging & Exit Codes

- CLI tools exit with **0 on success** and **1 on failure** (the GUI tool exits 0 when the window is closed normally).
- Tools that change accounts keep a per-item log or report (for example per-user logging in `DisableUsersInOU` and the HTML audit trail in `Disable-InactiveComputers`); see each tool's README for its exact log/report behaviour.

## Changelog

See [CHANGELOG.md](CHANGELOG.md). Latest: documentation standardised to the unified layout (2026-12-29).

## Contributing

Contributions are welcome — see [CONTRIBUTING.md](CONTRIBUTING.md). Report issues at [github.com/mabdulkadr/ActiveDirectory-Scripts/issues](https://github.com/mabdulkadr/ActiveDirectory-Scripts/issues).

## License

This project is licensed under the [MIT License](LICENSE).

## Author

**Mohammad Abdelkader Omar** — [momar.tech](https://www.momar.tech/) · Tool page: [Active Directory Scripts on momar.tech](https://www.momar.tech/p/active-directory-scripts-tool.html) · GitHub: [@mabdulkadr](https://github.com/mabdulkadr)

---

## Disclaimer

This collection and every script it contains are provided as-is with no warranty of any kind. Test the tools in a staging environment before deploying to production. The authors assume no liability for any damage or data loss resulting from their use.

<div align="center">

**If this collection saves you time, star the repo — it helps others find it.**

[![Buy Me A Coffee](https://img.shields.io/badge/Buy%20Me%20A%20Coffee-FFDD00?style=for-the-badge&logo=buy-me-a-coffee&logoColor=black)](https://www.buymeacoffee.com/mabdulkadrx)

Built with [**PowerShell Enterprise Admin**](https://github.com/mabdulkadr/powershell-enterprise-admin)

</div>
