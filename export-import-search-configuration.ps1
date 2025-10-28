Import-Module PnP.PowerShell -ErrorAction Stop

function Export-PnPSearchConfigurationToFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceSiteUrl,
        [Parameter(Mandatory)][string]$OutputFilePath,
        [Parameter()][System.Management.Automation.PSCredential]$Credential,
        [ValidateSet('Web','Tenant')][string]$Scope = 'Web'
    )

    try {
        if ($Credential) {
            Connect-PnPOnline -Url $SourceSiteUrl -Credentials $Credential
        } else {
            Connect-PnPOnline -Url $SourceSiteUrl -UseWebLogin
        }

        $configXml = Get-PnPSearchConfiguration -Scope $Scope
        if (-not $configXml) {
            Write-Error "No search configuration returned for $SourceSiteUrl (Scope=$Scope)."
            return
        }

        $configXml | Out-File -FilePath $OutputFilePath -Encoding utf8
        Write-Host "Search configuration exported to $OutputFilePath"
    }
    finally {
        Disconnect-PnPOnline -ErrorAction SilentlyContinue
    }
}

function Import-PnPSearchConfigurationFromFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$TargetSiteUrl,
        [Parameter(Mandatory)][string]$InputFilePath,
        [Parameter()][System.Management.Automation.PSCredential]$Credential,
        [ValidateSet('Web','Tenant')][string]$Scope = 'Web',
        [switch]$Force
    )

    if (-not (Test-Path $InputFilePath)) {
        Throw "Input file not found: $InputFilePath"
    }

    $xml = Get-Content -Path $InputFilePath -Raw

    try {
        if ($Credential) {
            Connect-PnPOnline -Url $TargetSiteUrl -Credentials $Credential
        } else {
            Connect-PnPOnline -Url $TargetSiteUrl -UseWebLogin
        }

        if ($Force.IsPresent) {
            Set-PnPSearchConfiguration -Configuration $xml -Scope $Scope -Force
        } else {
            Set-PnPSearchConfiguration -Configuration $xml -Scope $Scope
        }

        Write-Host "Search configuration imported to $TargetSiteUrl (Scope=$Scope)"
    }
    finally {
        Disconnect-PnPOnline -ErrorAction SilentlyContinue
    }
}

# Export-PnPSearchConfigurationToFile -SourceSiteUrl "https://m365devlearner.sharepoint.com/sites/TicketingSite" -OutputFilePath ".\Search\search-config.xml" -Scope "Web"

Import-PnPSearchConfigurationFromFile -TargetSiteUrl "https://m365devlearner.sharepoint.com/sites/DocumentCenter" -InputFilePath ".\Search\search-config.xml" -Scope "Web"
