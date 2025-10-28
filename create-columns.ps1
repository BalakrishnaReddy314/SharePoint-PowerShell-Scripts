# Import the PnP PowerShell module
# Ensure you have installed the PnP.PowerShell module before running this script

# Define variables
$SiteUrl = "https://m365devlearner.sharepoint.com/sites/DocumentCenter"
$LibraryName = "Metadata Test"

# Connect to the site using PnP PowerShell
Connect-PnPOnline -Url $SiteUrl -UseWebLogin

# Function to create a random column
function New-RandomColumn {
    param (
        [string]$LibraryName,
        [string]$ColumnName,
        [string]$ColumnType
    )

    switch ($ColumnType) {
        "Text" {
            Add-PnPField -List $LibraryName -DisplayName $ColumnName -InternalName $ColumnName -Type Text
        }
        "Number" {
            Add-PnPField -List $LibraryName -DisplayName $ColumnName -InternalName $ColumnName -Type Number
        }
        "Choice" {
            Add-PnPField -List $LibraryName -DisplayName $ColumnName -InternalName $ColumnName -Type Choice -AddFieldOptions AddToDefaultContentType -Choices "Option1", "Option2", "Option3"
        }
        "DateTime" {
            Add-PnPField -List $LibraryName -DisplayName $ColumnName -InternalName $ColumnName -Type DateTime
        }
        "Boolean" {
            Add-PnPField -List $LibraryName -DisplayName $ColumnName -InternalName $ColumnName -Type Boolean
        }
        "Person" {
            Add-PnPField -List $LibraryName -DisplayName $ColumnName -InternalName $ColumnName -Type User
        }
        default {
            Write-Host "Unsupported column type: $ColumnType"
        }
    }
}

# Define column types
$ColumnTypes = @("Text", "Number", "Choice", "DateTime", "Boolean", "Person")

# Generate 10 random columns
for ($i = 1; $i -le 10; $i++) {
    $ColumnType = Get-Random -InputObject $ColumnTypes
    $ColumnName = "$ColumnType`_Column$i" # Include column type in the name
    Write-Host "Creating column: $ColumnName of type $ColumnType"
    New-RandomColumn -LibraryName $LibraryName -ColumnName $ColumnName -ColumnType $ColumnType
}

Disconnect-PnPOnline

Write-Host "Columns created successfully."
