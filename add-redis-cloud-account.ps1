param(
    [Parameter(Mandatory=$true)]
    [string]$AccountName,
    [Parameter(Mandatory=$true)]
    [string]$AccountNumber,
    [Parameter(Mandatory=$true)]
    [string]$ApplicationId
)

# Ensure Microsoft.Graph module is installed and imported
if (-not (Get-Module -ListAvailable -Name Microsoft.Graph)) {
    Write-Host "Installing Microsoft.Graph PowerShell module..."
    Install-Module Microsoft.Graph -Scope CurrentUser -Force
}
Import-Module Microsoft.Graph

# Connect to Microsoft Graph if not already connected
if (-not (Get-MgContext)) {
    Connect-MgGraph -Scopes "Application.ReadWrite.All","Group.ReadWrite.All","AppRoleAssignment.ReadWrite.All"
}

$roles = @("owner", "manage", "member", "owner", "billing_admin", "viewer")

foreach ($role in $roles) {
    $CleanName = $AccountName -replace '\W', '_'

    $groupName = "RedisCloud_${CleanName}_${AccountNumber}_${role}_Group"
    Write-Host "Creating group: $groupName"
    $group = New-MgGroup -DisplayName $groupName -MailEnabled:$false -MailNickname $groupName -SecurityEnabled:$true

    $appRoleName = "RedisCloud_${CleanName}_${AccountNumber}_${role}_Role"
    $appRoleValue = "${AccountNumber}=${role}"
    $appRoleDescription = "Access for $role to $CleanName ($AccountNumber)"
    $appRoleId = [guid]::NewGuid()

    # Get current app roles
    $app = Get-MgApplication -Filter "AppId eq '${ApplicationId}'"
    $appRoles = @()
    if ($app.AppRoles) {
        $appRoles = $app.AppRoles
    }

    # Add new app role to the list
    $newAppRole = [Microsoft.Graph.PowerShell.Models.MicrosoftGraphAppRole]::new()
    $newAppRole.AllowedMemberTypes = @("User", "Group")
    $newAppRole.Description = $appRoleDescription
    $newAppRole.DisplayName = $appRoleName
    $newAppRole.Id = $appRoleId
    $newAppRole.IsEnabled = $true
    $newAppRole.Value = $appRoleValue
    $newAppRole.Origin = "Application"

    $updatedAppRoles = $appRoles + $newAppRole

    # Update the application with the new app roles
    Update-MgApplication -ApplicationId $app.AppId -AppRoles $updatedAppRoles
    Write-Host "Added app role: $appRoleName"

    
    # Get the service principal for the application
    $sp = Get-MgServicePrincipal -Filter "appId eq '$ApplicationId'"

    Write-Host "Assigning group $groupName to app role $appRoleName"
    New-MgServicePrincipalAppRoleAssignment `
        -ServicePrincipalId $sp.Id `
        -PrincipalId $group.Id `
        -ResourceId $sp.Id `
        -AppRoleId $appRoleId


}