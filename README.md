# Time-Based (Temporary) Group Membership in Active Directory with PowerShell

Give a user access to an Active Directory group **for a limited time**. The membership removes itself when the time is up, so you get Just-in-Time access without a cleanup job. Requests run through the au2mator Self-Service Portal, so help desk staff and managers can ask for temporary access without admin rights.

## What it does

- Adds a user to an Active Directory group with a time to live (TTL), using `Add-ADGroupMember -MemberTimeToLive`.
- Lets the requester choose a **duration in minutes** or an **end date**.
- Reports the result in the portal, including the calculated time limit, and keeps an audit trail of every request.
- Can notify the requester by mail and by a Microsoft Teams card.

## How it works

1. A user or help desk agent submits the request in the au2mator Self-Service Portal (user, group, duration or end date). An approval step is optional.
2. The script calculates the TTL from the duration (`c_TTL`, minutes) or from the end date (`c_EndDate`).
3. It runs `Add-ADGroupMember -Identity <group> -Members <user> -MemberTimeToLive <TimeSpan>`.
4. Active Directory removes the member automatically when the TTL expires.

Core of the script:

```powershell
$ttl = New-TimeSpan -Minutes 120
Add-ADGroupMember -Identity "TTLGroup" -Members "Michael.Seidl" -MemberTimeToLive $ttl
```

## Requirements

- au2mator 5.0.8 or later for the au2mator Hook (default, `$a2m_useau2matorHook = $true`). With older versions set `$a2m_useau2matorHook = $false`; the script then reads the request data from the au2mator database.
- Forest functional level **Windows Server 2016 or higher**.
- The **Privileged Access Management** optional feature enabled once for the forest. Be careful: once enabled, it cannot be disabled again, so test it in a lab first. See [Prerequisites and Test.ps1](./Prerequisites%20and%20Test.ps1).
- The `ActiveDirectory` PowerShell module.
- An account that is allowed to change the membership of the target groups. Follow least privilege and delegate only the rights on the groups you want to use.
- au2mator Self-Service Portal with the PowerShell runner configured (see Getting Started). Mail and Teams notifications are optional and configured in the script variables.

## Quick test without the portal

```powershell
# 1) Forest functional level must be Windows Server 2016 or higher
(Get-ADForest).ForestMode

# 2) Is the PAM optional feature enabled?
Get-ADOptionalFeature -Filter "name -eq 'privileged access management feature'"

# 3) Add a user to a group for 5 minutes
Add-ADGroupMember -Identity "TTLGroup" -Members "Michael.Seidl" -MemberTimeToLive (New-TimeSpan -Minutes 5)

# 4) Show the remaining time to live (seconds)
(Get-ADGroup "TTLGroup" -Property member -ShowMemberTimeToLive).member
```

## Input parameters of the portal service

| Parameter | Meaning |
|---|---|
| `c_User` | User who gets the temporary membership |
| `c_Group` | Active Directory group |
| `c_Type` | `Duration` or `EndDate` |
| `c_TTL` | Duration in minutes (when type is `Duration`) |
| `c_EndDate` | End of the membership (when type is `EndDate`) |

## Typical use cases

- Temporary admin or project access for external consultants.
- Just-in-Time access to privileged groups for on-premises Active Directory.
- Time-limited access to file shares, applications, or test environments.

## Version history

- v 2.0 Migrated to Code Template V 2.0 (au2mator Hook, `a2m_` variables, KeyVault/Stored/Other authentication, multi-language mails), 07.12.2026
- v 2.1 Bugfixes, 07.12.2026

## FAQ

**Does it work without au2mator?** Yes. The core is a single cmdlet. The portal adds the request form, approvals, notifications, and the audit trail.

**Does the membership really expire on its own?** Yes. Active Directory removes the member when the TTL ends, so you do not need a scheduled cleanup job.

**Can I use it with Microsoft Entra ID roles?** Not with this script. It is for on-premises Active Directory groups. For Azure roles and hybrid environments, see the Hybrid PIM section below.

## Need more than expiring groups? au2mator Hybrid PIM

Time-based group membership is a good first step for Just-in-Time access in on-premises Active Directory. If you also need to manage privileged roles in the cloud, au2mator offers a **Privileged Identity Management (PIM) solution for on-premises and Azure** that works **without Microsoft Entra ID P2 and without Microsoft 365 E5 licenses**:

- One portal for on-premises and Azure privileged access
- Optional approval for access requests
- Role management: define who may request which roles
- Time-limited rights, with an audit trail

Learn more: [au2mator Privileged Identity Management](https://au2mator.com/privileged-identity-management/?utm_source=github&utm_medium=social&utm_campaign=AD_TempGroupMembership&utm_content=Readme) | [Just-in-Time admin access in Active Directory (article)](https://au2mator.com/blog/just-in-time-admin-access-active-directory-expiring-group-membership/?utm_source=github&utm_medium=social&utm_campaign=AD_TempGroupMembership&utm_content=Readme) | [Book a PIM call](https://au2mator.com/book-a-pim-call/?utm_source=github&utm_medium=social&utm_campaign=AD_TempGroupMembership&utm_content=Readme)
## Getting Started

1. [Install and download au2mator Self-Service Portal](https://click.au2mator.com/au2matorInstall/?utm_source=github&utm_medium=social&utm_campaign=AD_TempGroupMembership&utm_content=Readme)
2. [Configure au2mator to run PowerShell scripts](https://click.au2mator.com/StartWithPowerShell/?utm_source=github&utm_medium=social&utm_campaign=AD_TempGroupMembership&utm_content=Readme)
3. Download this PowerShell script and save it to your au2mator PowerShell script path.
4. Read the [article on Just-in-Time admin access with expiring group membership](https://au2mator.com/blog/just-in-time-admin-access-active-directory-expiring-group-membership/?utm_source=github&utm_medium=social&utm_campaign=AD_TempGroupMembership&utm_content=Readme) and see more [Active Directory solutions](https://au2mator.com/Active-Directory/?utm_source=github&utm_medium=social&utm_campaign=AD_TempGroupMembership&utm_content=Readme).

The au2mator Self-Service Portal starts processes in your Microsoft automation engines: [System Center Orchestrator](https://au2mator.com/scorch-automation/?utm_source=github&utm_medium=social&utm_campaign=AD_TempGroupMembership&utm_content=Readme), [Azure Automation](https://au2mator.com/azure-automation-self-service/?utm_source=github&utm_medium=social&utm_campaign=AD_TempGroupMembership&utm_content=Readme) and [PowerShell](https://au2mator.com/powershell-automation-self-service/?utm_source=github&utm_medium=social&utm_campaign=AD_TempGroupMembership&utm_content=Readme).

## Premier Services

au2mator is happy to support you with automation. More information: [au2mator.com/premier-services](https://au2mator.com/premier-services/?utm_source=github&utm_medium=social&utm_campaign=AD_TempGroupMembership&utm_content=Readme)

## Contribute

Feel free to add features and find or fix bugs. [www.au2mator.com](https://au2mator.com/?utm_source=github&utm_medium=social&utm_campaign=AD_TempGroupMembership&utm_content=Readme)