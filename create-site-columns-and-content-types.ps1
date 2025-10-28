<#
.SYNOPSIS
    Creates SharePoint site columns from a CSV file.

.DESCRIPTION
    This function reads column definitions from a CSV file and creates corresponding site columns in SharePoint using PnP PowerShell.
    The CSV file must contain specific headers that define the properties of each column.

.PARAMETER CsvFilePath
    The full path to the CSV file containing the column definitions.

.PARAMETER SiteUrl
    The URL of the SharePoint site where the columns will be created.

.PARAMETER Credential
    The credentials to use for connecting to SharePoint.

.EXAMPLE
    New-SharePointSiteColumnsFromCsv -CsvFilePath "C:\Columns.csv" -SiteUrl "https://contoso.sharepoint.com/sites/demo" -Credential (Get-Credential)

.CSV TEMPLATE
    The CSV file should have the following headers (columns):

        InternalName    : The unique internal name for the column (no spaces or special characters).
        DisplayName     : The user-friendly name shown in SharePoint lists and libraries.
        FieldType       : The type of the column (e.g., Text, Note, Choice, Number, Currency, DateTime, Boolean, User, Lookup, URL, Calculated).
        Group           : The group under which the column will be categorized in SharePoint.
        Required        : Specify 'Yes' if the column is mandatory, otherwise 'No'.
        Unique          : Specify 'Yes' if values must be unique, otherwise 'No'.
        DefaultValue    : The default value for the column (if applicable).
        Description     : A description for the column, shown as help text in SharePoint.
        MaxLength       : Maximum number of characters (for Text fields).
        RichText        : 'Yes' for enhanced rich text (for Note fields), otherwise 'No'.
        NumberOfLines   : Number of lines for Note fields.
        Choices         : For Choice fields: semicolon-separated list of options (e.g., Red;Green;Blue).
        Multi           : 'Yes' if multiple values are allowed (for Choice or Lookup fields), otherwise 'No'.
        MinValue        : Minimum value (for Number or Currency fields).
        MaxValue        : Maximum value (for Number or Currency fields).
        CurrencyLocale  : Locale ID for currency (e.g., 1033 for US Dollar).
        DateFormat      : For DateTime fields: 'DateOnly' or 'DateTime'.
        SelectionMode   : For User fields: 'PeopleOnly' or 'PeopleAndGroups'.
        LookupList      : For Lookup fields: the name or GUID of the target list.
        LookupField     : For Lookup fields: the field in the target list to display.
        UrlFormat       : For URL fields: 'Hyperlink' or 'Image'.
        Formula         : For Calculated fields: the calculation formula.
        OutputType      : For Calculated fields: result type ('Text', 'Number', 'DateTime', etc.).

    Only fill in the columns relevant to the field type you are creating. Leave irrelevant columns blank for each row.

.NOTES
    Author: Your Name
    Date:   2025-06-08
#>

function New-SharePointSiteColumnsFromCsv {
    param(
        [Parameter(Mandatory)]
        [string]$CsvFilePath
    )

    $columns = Import-Csv -Path $CsvFilePath

    foreach ($column in $columns) {
        $fieldXml = "<Field Type='$($column.FieldType)' Name='$($column.InternalName)' DisplayName='$($column.DisplayName)' Group='$($column.Group)' Required='$([bool]::Parse($column.Required -eq "Yes"))' Unique='$([bool]::Parse($column.Unique -eq "Yes"))' DefaultValue='$([System.Web.HttpUtility]::HtmlEncode($column.DefaultValue))' Description='$([System.Web.HttpUtility]::HtmlEncode($column.Description))'>"

        switch ($column.FieldType) {
            "Text" {
                if ($column.MaxLength) {
                    $fieldXml += "<MaxLength>$($column.MaxLength)</MaxLength>"
                }
            }
            "Note" {
                if ($column.RichText -eq "Yes") {
                    $fieldXml += "<RichText>TRUE</RichText>"
                }
                if ($column.NumberOfLines) {
                    $fieldXml += "<NumLines>$($column.NumberOfLines)</NumLines>"
                }
            }
            "Choice" {
                $choices = $column.Choices -split ";"
                $fieldXml += "<CHOICES>"
                if (-not $choices) {
                    Write-Warning "No choices provided for Choice field: $($column.InternalName)"
                }
                foreach ($choice in $choices) {
                    $fieldXml += "<CHOICE>$choice</CHOICE>"
                }
                $fieldXml += "</CHOICES>"
                if ($column.Multi -eq "Yes") {
                    $fieldXml += "<MultiChoice>TRUE</MultiChoice>"
                }
            }
            "Number" {
                if ($column.MinValue) {
                    $fieldXml += "<Min>$($column.MinValue)</Min>"
                }
                if ($column.MaxValue) {
                    $fieldXml += "<Max>$($column.MaxValue)</Max>"
                }
            }
            "Currency" {
                if ($column.CurrencyLocale) {
                    $fieldXml += "<LCID>$($column.CurrencyLocale)</LCID>"
                }
            }
            "DateTime" {
                if ($column.DateFormat) {
                    $fieldXml += "<Format>$($column.DateFormat)</Format>"
                }
            }
            "User" {
                if ($column.SelectionMode) {
                    $fieldXml += "<UserSelectionMode>$($column.SelectionMode)</UserSelectionMode>"
                }
            }
            "Lookup" {
                if ($column.LookupList -and $column.LookupField) {
                    $fieldXml += "<List>$($column.LookupList)</List><ShowField>$($column.LookupField)</ShowField>"
                }
            }
            "URL" {
                if ($column.UrlFormat) {
                    $fieldXml += "<Format>$($column.UrlFormat)</Format>"
                }
            }
            "Calculated" {
                if ($column.Formula -and $column.OutputType) {
                    $fieldXml += "<Formula>$($column.Formula)</Formula><OutputType>$($column.OutputType)</OutputType>"
                }
            }
        }

        # Complete the XML
        $fieldXml += "</Field>"

        # Execute the command inside the try-catch block
        try {
            Add-PnPFieldFromXml -FieldXml $fieldXml -ErrorAction Stop
            Write-Host "Created site column: $($column.DisplayName)"
        } catch {
            Write-Error "Failed to create site column: $($column.DisplayName). Error: $_"
        }
    }
}

function New-SharePointContentType {
    param(
        [Parameter(Mandatory)]
        [string]$ContentTypeName,
        [Parameter(Mandatory)]
        [string]$Group,
        [string]$ParentContentType, # Default to Document content type
        [Parameter(Mandatory)]
        [array]$Columns
    )

    # Set default value for ParentContentType if not provided
    if (-not $ParentContentType) {
        $ParentContentType = "0x0101" # Default to Document content type
    }

    # Create the content type without specifying an ID (SharePoint will generate one)
    $contentType = Add-PnPContentType -Name $ContentTypeName -Group $Group -ParentContentType $ParentContentType

    # Add columns to the content type
    foreach ($column in $Columns) {
        Add-PnPContentTypeField -ContentType $contentType.Name -Field $column
    }

    Write-Host "Content type '$ContentTypeName' created successfully with columns."
}

# Define the CSV file path and site URL
$SiteUrl = "https://m365devlearner.sharepoint.com/sites/ticketingSite"
$CsvFilePath = ".\template-files\site-columns.csv"

# Define the content type and library names
$ContentTypeName = "HR Documents"
$ContentTypeGroup = "HR Content Types"
$LibraryName = "HR Documents Library"

# [string]$userName = "balakrishna@m365devlearner.onmicrosoft.com"
# [securestring]$password = "SharePoint102" | ConvertTo-SecureString -AsPlainText -Force
# [pscredential]$creds = New-Object System.Management.Automation.PSCredential -ArgumentList $userName, $password

# Import-Module PnP.PowerShell -ErrorAction Stop
Connect-PnPOnline -Url $SiteUrl -UseWebLogin
Get-PnPContext

# Create site columns from the CSV file
New-SharePointSiteColumnsFromCsv -CsvFilePath $CsvFilePath

# Get all the columns created from the CSV file
$columns = (Import-Csv -Path $CsvFilePath).InternalName

# Create the content type and add the columns to it
New-SharePointContentType -ContentTypeName $ContentTypeName -Group $ContentTypeGroup -Columns $columns

# Create a document library and add the content type to it
New-PnPList -Title $LibraryName -Template DocumentLibrary -Url $LibraryName.Replace(" ", "") -EnableContentTypes $true
Add-PnPContentTypeToList -List $LibraryName -ContentType $ContentTypeName

Write-Host "HR content type and library created successfully."

Disconnect-PnPOnline

# Connect-PnPOnline -Url "https://m365devlearner.sharepoint.com/sites/ticketingSite" -UseWebLogin