# ------------------------------------------------------------
# Time-based (Temporary) Group Membership in Active Directory
# Enables "Just in time admin access" via expiring group membership (TTL)
# ------------------------------------------------------------

# 1) Check forest functional level (must be Windows Server 2016 or higher)
(Get-ADForest).ForestMode

# 2) Check whether the PAM optional feature is enabled
Get-ADOptionalFeature -Filter "name -eq 'privileged access management feature'"

# 3) Enable PAM optional feature (RUN ONCE - review carefully!)
#    Replace 'domain.local' with your AD forest root domain DNS name.
# Enable-ADOptionalFeature 'Privileged Access Management Feature' `
#   -Scope ForestOrConfigurationSet `
#   -Target domain.local

# 4) Add a user to a group with a TTL (example: 5 minutes)
$User  = "Michael.Seidl"
$Group = "TTLGroup"
$ttl   = New-TimeSpan -Minutes 5

Add-ADGroupMember -Identity $Group -Members $User -MemberTimeToLive $ttl

# 5) Verify: show remaining TTL for members (seconds)
(Get-ADGroup $Group -Property member -ShowMemberTimeToLive).member

