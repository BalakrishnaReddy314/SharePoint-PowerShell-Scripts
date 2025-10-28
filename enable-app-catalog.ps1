# Define the site URL where you want to enable the app catalog
$SiteUrl = "https://m365devlearner.sharepoint.com/sites/DocumentCenter"

# Connect to SharePoint Online using interactive login
Connect-PnPOnline -Url $SiteUrl -useWebLogin

# Enable the Site Collection App Catalog
Add-PnPSiteCollectionAppCatalog -Site $SiteUrl

# Disconnect from SharePoint Online
Disconnect-PnPOnline

Write-Host "Site Collection App Catalog has been enabled for $SiteUrl" -ForegroundColor Green