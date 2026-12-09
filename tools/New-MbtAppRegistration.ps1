#Requires -Version 7.0
#Requires -Modules Microsoft.Graph.Authentication
<#
.SYNOPSIS
    Creates the Entra ID app registration of Mailbox Transfer, grants admin consent,
    and optionally creates and uploads the certificate for the app-only sign-in.

.DESCRIPTION
    DRAFT - to test on a lab tenant before shipping.
    Uses only Invoke-MgGraphRequest (module Microsoft.Graph.Authentication, already required by the tool).
    Run as Global Administrator or Privileged Role Administrator.
    With -AppOnly, run it on the operator's PC, in the operator's session: the certificate
    is created in Cert:\CurrentUser\My with a non-exportable private key.

.EXAMPLE
    .\New-MbtAppRegistration.ps1 -WhatIf
.EXAMPLE
    .\New-MbtAppRegistration.ps1 -Tasks Export
.EXAMPLE
    .\New-MbtAppRegistration.ps1 -AppOnly
.EXAMPLE
    .\New-MbtAppRegistration.ps1 -AssignTo 11111111-2222-3333-4444-555555555555
.EXAMPLE
    .\New-MbtAppRegistration.ps1 -AppOnly -CertificateFile D:\MailboxTransfer.cer -SkipApplicationConsent
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [string] $DisplayName = 'Mailbox Transfer',

    # Tenant to sign in to (id or domain). Empty: the home tenant of the admin account.
    [string] $TenantId,

    # Sign in with a code on another device (servers, remote sessions, no browser).
    [switch] $UseDeviceCode,

    # Export: read rights only. ExportImport: read and write (covers export).
    [ValidateSet('Export', 'ExportImport')]
    [string] $Tasks = 'ExportImport',

    # Adds User.Read.All: the tool then finds the mailbox and archive ids by itself.
    [switch] $WithUserReadAll,

    # Also sets up the sign-in without a person (certificate + application permissions).
    [switch] $AppOnly,

    # An existing .cer to upload instead of creating a certificate on this PC.
    [string] $CertificateFile,

    # Lifetime of the created certificate. Shorter is safer; plan the renewal.
    [ValidateRange(1, 24)]
    [int] $CertificateMonths = 12,

    # RSA key size of the created certificate (Entra ID accepts RSA only, not ECC).
    [ValidateSet(3072, 4096)]
    [int] $KeyLength = 4096,

    # CurrentUser: a workstation, one operator. LocalMachine: a server (run as administrator).
    [ValidateSet('CurrentUser', 'LocalMachine')]
    [string] $CertificateStore = 'CurrentUser',

    # LocalMachine only: accounts or groups allowed to use the private key (Read), e.g. 'CONTOSO\gmsa-mbt$'.
    [string[]] $GrantKeyAccess,

    # Adds the application permissions without tenant-wide consent (to scope them with Exchange RBAC for Applications).
    [switch] $SkipApplicationConsent,

    # Object ids of the users or groups allowed to sign in (sets "Assignment required: Yes"). Groups need Entra ID P1.
    [string[]] $AssignTo
)

$ErrorActionPreference = 'Stop'

if ($AppOnly -and -not $CertificateFile -and $CertificateStore -eq 'LocalMachine') {
    $admin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    if (-not $admin) { throw 'The machine store (LocalMachine) needs PowerShell run as administrator.' }
    if (-not $GrantKeyAccess) { Write-Warning 'No -GrantKeyAccess: only the administrators of this server will be able to use the certificate.' }
}
$graphAppId = '00000003-0000-0000-c000-000000000000'

# --- Permissions --------------------------------------------------------------------------------------------
$delegated = if ($Tasks -eq 'Export') {
    'MailboxFolder.Read', 'MailboxItem.Read', 'MailboxItem.Export', 'Mail.Read'
} else {
    'MailboxFolder.ReadWrite', 'MailboxItem.Read', 'MailboxItem.ImportExport', 'Mail.Read'
}
$application = if ($Tasks -eq 'Export') {
    'MailboxFolder.Read.All', 'MailboxItem.Read.All', 'MailboxItem.Export.All', 'Mail.Read'
} else {
    'MailboxFolder.ReadWrite.All', 'MailboxItem.Read.All', 'MailboxItem.ImportExport.All', 'Mail.Read'
}
if ($WithUserReadAll) {
    $delegated += 'User.Read.All'
    if (-not $SkipApplicationConsent) { $application += 'User.Read.All' }
}

# --- Sign in ------------------------------------------------------------------------------------------------
$connect = @{ NoWelcome = $true; Scopes = 'Application.ReadWrite.All', 'DelegatedPermissionGrant.ReadWrite.All', 'AppRoleAssignment.ReadWrite.All' }
if ($TenantId) { $connect.TenantId = $TenantId }
if ($UseDeviceCode) { $connect.UseDeviceCode = $true }
Connect-MgGraph @connect
$tenantId = (Get-MgContext).TenantId

$graphSp = Invoke-MgGraphRequest GET "/v1.0/servicePrincipals(appId='$graphAppId')?`$select=id,oauth2PermissionScopes,appRoles"

function Resolve-MbtPermissionId([string[]] $Names, [object[]] $Catalog, [string] $Kind) {
    foreach ($name in $Names) {
        $entry = $Catalog | Where-Object { $_.value -eq $name } | Select-Object -First 1
        if (-not $entry) { throw "Microsoft Graph has no $Kind permission named '$name' in this tenant." }
        $entry.id
    }
}

$access = @(Resolve-MbtPermissionId $delegated $graphSp.oauth2PermissionScopes 'delegated' | ForEach-Object { @{ id = $_; type = 'Scope' } })
if ($AppOnly) {
    $roleIds = @(Resolve-MbtPermissionId $application $graphSp.appRoles 'application')
    $access += $roleIds | ForEach-Object { @{ id = $_; type = 'Role' } }
}

if (-not $PSCmdlet.ShouldProcess("tenant $tenantId", "Create the app registration '$DisplayName'")) { return }

# --- 1. App registration: public client, broker redirect URI, permissions --------------------------------------
$app = Invoke-MgGraphRequest POST '/v1.0/applications' -Body (@{
    displayName            = $DisplayName
    signInAudience         = 'AzureADMyOrg'
    isFallbackPublicClient = $true                       # Allow public client flows (device code)
    requiredResourceAccess = @(@{ resourceAppId = $graphAppId; resourceAccess = $access })
} | ConvertTo-Json -Depth 6)

Invoke-MgGraphRequest PATCH "/v1.0/applications/$($app.id)" -Body (@{
    publicClient = @{ redirectUris = @("ms-appx-web://microsoft.aad.brokerplugin/$($app.appId)") }
} | ConvertTo-Json -Depth 4)

# --- 2. Service principal (retry: the new app takes a few seconds to replicate) --------------------------------
$sp = $null
foreach ($attempt in 1..6) {
    try { $sp = Invoke-MgGraphRequest POST '/v1.0/servicePrincipals' -Body (@{ appId = $app.appId } | ConvertTo-Json); break }
    catch { if ($attempt -eq 6) { throw }; Start-Sleep -Seconds (5 * $attempt) }
}

# --- 3. Admin consent for the delegated permissions ------------------------------------------------------------
Invoke-MgGraphRequest POST '/v1.0/oauth2PermissionGrants' -Body (@{
    clientId    = $sp.id
    consentType = 'AllPrincipals'
    resourceId  = $graphSp.id
    scope       = $delegated -join ' '
} | ConvertTo-Json) | Out-Null

# --- 3b. Only the named operators may sign in ------------------------------------------------------------------
if ($AssignTo) {
    Invoke-MgGraphRequest PATCH "/v1.0/servicePrincipals/$($sp.id)" -Body (@{ appRoleAssignmentRequired = $true } | ConvertTo-Json)
    foreach ($principal in $AssignTo) {
        Invoke-MgGraphRequest POST "/v1.0/servicePrincipals/$($sp.id)/appRoleAssignedTo" -Body (@{
            principalId = $principal
            resourceId  = $sp.id
            appRoleId   = '00000000-0000-0000-0000-000000000000'   # default access
        } | ConvertTo-Json) | Out-Null
    }
}

# --- 4. App-only: certificate and application permissions ----------------------------------------------------
$thumbprint = $null
if ($AppOnly) {
    if ($CertificateFile) {
        $cert = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($CertificateFile)
    } else {
        # CNG key store (the legacy CSP cannot sign with PSS), non-exportable private key.
        # SHA-384 signs the certificate itself; the sign-in signature stays SHA-256, set by MSAL and Entra ID.
        $certParams = @{
            Subject           = "CN=$($DisplayName -replace '\s', '')"
            CertStoreLocation = "Cert:\$CertificateStore\My"
            Provider         = 'Microsoft Software Key Storage Provider'
            KeyAlgorithm      = 'RSA'
            KeyLength         = $KeyLength
            HashAlgorithm     = 'SHA384'
            KeyUsage          = 'DigitalSignature'
            KeyExportPolicy   = 'NonExportable'
            NotAfter          = (Get-Date).AddMonths($CertificateMonths)
        }
        $cert = New-SelfSignedCertificate @certParams

        # Server: let the named accounts sign with the private key (Read on the CNG key file).
        if ($CertificateStore -eq 'LocalMachine' -and $GrantKeyAccess) {
            $key  = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
            $file = Join-Path $env:ProgramData "Microsoft\Crypto\Keys\$($key.Key.UniqueName)"
            $acl  = Get-Acl -LiteralPath $file
            foreach ($account in $GrantKeyAccess) {
                $acl.AddAccessRule([System.Security.AccessControl.FileSystemAccessRule]::new($account, 'Read', 'Allow'))
            }
            Set-Acl -LiteralPath $file -AclObject $acl
        }
    }
    $thumbprint = $cert.Thumbprint

    Invoke-MgGraphRequest PATCH "/v1.0/applications/$($app.id)" -Body (@{
        keyCredentials = @(@{
            type        = 'AsymmetricX509Cert'
            usage       = 'Verify'
            key         = [Convert]::ToBase64String($cert.RawData)
            displayName = $cert.Subject
        })
    } | ConvertTo-Json -Depth 4)

    if (-not $SkipApplicationConsent) {
        foreach ($roleId in $roleIds) {
            Invoke-MgGraphRequest POST "/v1.0/servicePrincipals/$($graphSp.id)/appRoleAssignedTo" -Body (@{
                principalId = $sp.id
                resourceId  = $graphSp.id
                appRoleId   = $roleId
            } | ConvertTo-Json) | Out-Null
        }
    }
}

# --- 5. What to give the operator ----------------------------------------------------------------------------
$auth = if ($AppOnly) {
@"

    Auth = @{
        AppClientId           = '$($app.appId)'
        CertificateThumbprint = '$thumbprint'
    }
"@
}

Write-Host ''
Write-Host 'Done. Paste this into config\MailboxTransfer.config.local.psd1 on the operator''s PC:' -ForegroundColor Green
Write-Host ''
Write-Host @"
@{
    Tenant = @{
        TenantId = '$tenantId'
        ClientId = '$($app.appId)'
    }$auth
}
"@
if ($AppOnly -and $SkipApplicationConsent) {
    Write-Host ''
    Write-Host 'Application permissions are requested but NOT consented: assign them with Exchange RBAC for Applications (reference guide 4.6).' -ForegroundColor Yellow
}
if ($AppOnly) {
    Write-Host ''
    Write-Host "The certificate ends on $($cert.NotAfter.ToString('yyyy-MM-dd')). Put a reminder in your calendar." -ForegroundColor Yellow
}
