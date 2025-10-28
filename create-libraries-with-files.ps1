# Parameters
$SiteURLs = @(
    # "https://m365devlearner.sharepoint.com/sites/TicketingSite",
    "https://m365devlearner.sharepoint.com/sites/customportal",
    "https://m365devlearner.sharepoint.com/sites/DevSite2"
)  # Replace with your array of site URLs

$NumberOfLibraries = 5
$NumberOfFiles = 500

# Function to generate random string
function Get-RandomString {
    param (
        [int]$Length = 10
    )
    $characters = 'abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789'
    $random = 1..$Length | ForEach-Object { Get-Random -Maximum $characters.Length }
    return -join ($characters[$random])
}

# Main execution
foreach ($SiteURL in $SiteURLs) {
    try {
        # Connect to SharePoint site
        Connect-PnPOnline -Url $SiteURL -UseWebLogin
        Write-Host "Connected to: $SiteURL" -ForegroundColor Cyan

        # Create 5 document libraries
        for ($lib = 1; $lib -le $NumberOfLibraries; $lib++) {
            $libraryName = "TestLibrary_$lib" + "_" + (Get-RandomString -Length 6)
            
            # Create new document library
            New-PnPList -Title $libraryName -Template DocumentLibrary -ErrorAction Stop
            Write-Host "Created library: $libraryName in $SiteURL" -ForegroundColor Yellow

            # Create 500 files in the library
            for ($i = 1; $i -le $NumberOfFiles; $i++) {
                try {
                    # Generate random file name
                    $randomName = Get-RandomString -Length 12
                    $fileName = "TestFile_$randomName.txt"
                    
                    # Create a temporary empty file
                    $tempFile = [System.IO.Path]::GetTempFileName()
                    Set-Content -Path $tempFile -Value "This is test file $i in $libraryName"
                    
                    # Upload file to SharePoint
                    Add-PnPFile -Path $tempFile -Folder $libraryName -NewFileName $fileName -ErrorAction Stop
                    
                    # Remove temporary file
                    Remove-Item -Path $tempFile -Force
                    
                    if ($i % 100 -eq 0) {  # Show progress every 100 files
                        Write-Host "Created file $i of $NumberOfFiles in $libraryName" -ForegroundColor Green
                    }
                }
                catch {
                    Write-Host "Error creating file $i in $libraryName : $_" -ForegroundColor Red
                }
            }
            Write-Host "Completed $NumberOfFiles files in $libraryName" -ForegroundColor Green
        }
    }
    catch {
        Write-Host "Error processing site $SiteURL : $_" -ForegroundColor Red
    }
    finally {
        # Disconnect from current site
        Disconnect-PnPOnline
        Write-Host "Disconnected from $SiteURL" -ForegroundColor Cyan
    }
}

Write-Host "Script execution completed" -ForegroundColor Magenta