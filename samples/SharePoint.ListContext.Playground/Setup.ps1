#Requires -Version 7.4
#Requires -Modules PnP.PowerShell

<#
.SYNOPSIS
Makes what the Playground needs on your tenant: three Sites with their Lists, some items in them, and the settings that reach them.

.DESCRIPTION
It makes the communication Sites playground-hub, playground-sales-denmark and playground-sales-sweden, and applies the PnP template of each,
from the folder Templates. A Site that is there already is not made again, and an item that is there is left as it is. Then it writes the Sites'
addresses, and how to sign in, to appsettings.local.json, which git ignores.

.PARAMETER Tenant
The name in front of .sharepoint.com, such as contoso.

.PARAMETER ClientId
Your own app registration for PnP PowerShell. If you leave it out, it is the one in the environment variable ENTRAID_APP_ID. It has to be allowed to
make Sites and Lists, as the one that Register-PnPEntraIDAppForInteractiveLogin makes is.

.PARAMETER Prefix
What the addresses of the Sites start with, if playground is taken.

.PARAMETER CertificateThumbprint
Signs in with this certificate, from your personal certificate store, instead of in the browser.

.PARAMETER Owner
Who owns the Sites, by e-mail. Only needed with a certificate: in the browser, that is you.

.EXAMPLE
./Setup.ps1 -Tenant contoso
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidatePattern('^[a-z0-9-]+$', ErrorMessage = 'Give the name in front of .sharepoint.com, such as contoso, instead of {0}.')]
    [string] $Tenant,
    [string] $ClientId = $env:ENTRAID_APP_ID,
    [string] $Prefix = 'playground',
    [string] $CertificateThumbprint,
    [string] $Owner
)

$ErrorActionPreference = 'Stop'
if (-not $ClientId) {
    throw 'Give -ClientId, or put the client id of your app registration in the environment variable ENTRAID_APP_ID. ' +
        "If you have none, this makes one: Register-PnPEntraIDAppForInteractiveLogin -ApplicationName Playground -Tenant $Tenant.onmicrosoft.com"
}

$root = "https://$Tenant.sharepoint.com"
$signIn = @{ ClientId = $ClientId; Tenant = "$Tenant.onmicrosoft.com" }
$signIn += $CertificateThumbprint ? @{ Thumbprint = $CertificateThumbprint } : @{ Interactive = $true }

$sites = [ordered]@{
    'hub'           = 'Playground hub'
    'sales-denmark' = 'Playground sales, Denmark'
    'sales-sweden'  = 'Playground sales, Sweden'
}

foreach ($name in $sites.Keys) {
    $url = "$root/sites/$Prefix-$name"
    Connect-PnPOnline -Url $root @signIn
    if (-not (Invoke-PnPSPRestMethod -Method Post -Url '/_api/SP.Site.Exists' -Content @{ url = $url }).value) {
        Write-Host "Making $url"
        $site = @{ Type = 'CommunicationSite'; Title = $sites[$name]; Url = $url; Lcid = 1033 }
        if ($Owner) { $site.Owner = $Owner }
        New-PnPSite @site -Wait | Out-Null
    }

    Write-Host "Applying Templates/$name.xml to $url"
    Connect-PnPOnline -Url $url @signIn
    Invoke-PnPSiteTemplate -Path (Join-Path $PSScriptRoot 'Templates' "$name.xml")
}

[ordered]@{
    SignIn       = [ordered]@{ TenantId = $signIn.Tenant; ClientId = $ClientId; CertificateThumbprint = $CertificateThumbprint }
    SalesContext = @{ SiteRoles = [ordered]@{ Hub = "$root/sites/$Prefix-hub"; Sales = "$root/sites/$Prefix-sales-denmark" } }
    Sweden       = "$root/sites/$Prefix-sales-sweden"
} | ConvertTo-Json | Set-Content (Join-Path $PSScriptRoot 'appsettings.local.json')

Write-Host 'Done. Start the Playground with: dotnet run --project samples/SharePoint.ListContext.Playground'
