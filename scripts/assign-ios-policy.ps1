[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateSet("Pilot", "Production")]
    [string]$Ring,

    [string]$PolicyPath = "policies/compliance/ios-min-version-17.json",

    [string]$AssignmentsPath = "config/assignments.json",

    [switch]$DryRun
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# 1. Load policy definition and ring mapping
if (-not (Test-Path -Path $PolicyPath)) {
    throw "Policy file not found: $PolicyPath"
}
if (-not (Test-Path -Path $AssignmentsPath)) {
    throw "Assignments file not found: $AssignmentsPath"
}

$Policy = Get-Content -Path $PolicyPath -Raw | ConvertFrom-Json
$Config = Get-Content -Path $AssignmentsPath -Raw | ConvertFrom-Json

switch ($Ring) {
    "Pilot" {
        $TargetGroupName = $Config.pilotGroupName
        $TargetGroupId   = $Config.pilotGroupId
    }
    "Production" {
        $TargetGroupName = $Config.prodGroupName
        $TargetGroupId   = $Config.prodGroupId
    }
}

if ([string]::IsNullOrWhiteSpace($TargetGroupId)) {
    throw "Missing group ID for ring '$Ring' in $AssignmentsPath."
}

$PolicyName = $Policy.displayName
Write-Host "Ring: $Ring | Policy: '$PolicyName' (min iOS $($Policy.osMinimumVersion)) | Target: $TargetGroupName ($TargetGroupId)"

# 2. Dry-run exit before touching Microsoft Graph
if ($DryRun) {
    Write-Host "[DRY-RUN] Would query Intune for compliance policy '$PolicyName'."
    Write-Host "[DRY-RUN] Would check existing assignments for group '$TargetGroupId'."
    Write-Host "[DRY-RUN] Would assign '$PolicyName' to '$TargetGroupName' ($TargetGroupId) if not already present."
    exit 0
}

# 3. Query Intune for the compliance policy ID
$BaseUri = "https://graph.microsoft.com/v1.0/deviceManagement/deviceCompliancePolicies"
$Policies = (Invoke-MgGraphRequest -Method GET -Uri $BaseUri).value
$MatchedPolicy = $Policies | Where-Object { $_.displayName -eq $PolicyName } | Select-Object -First 1

if (-not $MatchedPolicy) {
    throw "Policy '$PolicyName' was not found in Intune."
}

# 4. Check existing assignments (idempotency)
$AssignUri = "$BaseUri/$($MatchedPolicy.id)/assignments"
$ExistingAssignments = (Invoke-MgGraphRequest -Method GET -Uri $AssignUri).value
$AlreadyAssigned = $ExistingAssignments | Where-Object { $_.target.groupId -eq $TargetGroupId }

if ($AlreadyAssigned) {
    Write-Host "SKIP: '$PolicyName' is already assigned to '$TargetGroupName' ($TargetGroupId)."
    exit 0
}

# 5. Assign policy to the target Entra ID group
$Body = @{
    target = @{
        "@odata.type" = "#microsoft.graph.groupAssignmentTarget"
        groupId       = $TargetGroupId
    }
} | ConvertTo-Json -Depth 4

Invoke-MgGraphRequest -Method POST -Uri $AssignUri -Body $Body -ContentType "application/json"
Write-Host "ASSIGNED: '$PolicyName' -> '$TargetGroupName' ($TargetGroupId)."
