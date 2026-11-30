# Email Cleanup App
# Configuration-driven GitHub edition
# Requires PowerShell 7, Windows, and Microsoft.Graph PowerShell modules.

[CmdletBinding()]
param(
    [string]$ConfigPath = (Join-Path $PSScriptRoot 'EmailCleanupApp.config.json')
)

$ErrorActionPreference = 'Stop'

if ([Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    & pwsh.exe -NoProfile -STA -File $PSCommandPath -ConfigPath $ConfigPath
    exit $LASTEXITCODE
}

if (-not (Test-Path -LiteralPath $ConfigPath -PathType Leaf)) {
    throw "Configuration file not found: $ConfigPath"
}

try {
    $Config = Get-Content -LiteralPath $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
}
catch {
    throw "Unable to read configuration file '$ConfigPath': $($_.Exception.Message)"
}

$RequiredConfigProperties = @('Application', 'Graph', 'Search', 'Move')
foreach ($PropertyName in $RequiredConfigProperties) {
    if (-not $Config.PSObject.Properties[$PropertyName]) {
        throw "Configuration file is missing the '$PropertyName' section."
    }
}

if (-not $Config.Search.AgeOptions -or @($Config.Search.AgeOptions).Count -eq 0) {
    throw "Configuration must contain at least one Search.AgeOptions entry."
}

Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
Import-Module Microsoft.Graph.Mail -ErrorAction Stop

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase

$AppTitle = [string]$Config.Application.Title
$AppSubtitle = [string]$Config.Application.Subtitle
$WindowWidth = [int]$Config.Application.WindowWidth
$WindowHeight = [int]$Config.Application.WindowHeight
$WindowMinWidth = [int]$Config.Application.MinimumWindowWidth
$WindowMinHeight = [int]$Config.Application.MinimumWindowHeight
[xml]$Xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="$AppTitle"
        Width="$WindowWidth"
        Height="$WindowHeight"
        MinWidth="$WindowMinWidth"
        MinHeight="$WindowMinHeight"
        WindowStartupLocation="CenterScreen"
        Background="#F3F4F6">
    <Grid Margin="20">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <Border Grid.Row="0" Padding="18" Margin="0,0,0,12" Background="White" CornerRadius="8">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <StackPanel Grid.Column="0">
                    <TextBlock Text="$AppTitle" FontSize="26" FontWeight="SemiBold" Foreground="#111827"/>
                    <TextBlock Text="$AppSubtitle" Margin="0,5,0,0" FontSize="14" Foreground="#4B5563"/>
                    <TextBlock Name="AccountText" Text="Not connected" Margin="0,8,0,0" FontSize="13" Foreground="#6B7280"/>
                </StackPanel>
                <Button Name="ConnectButton" Grid.Column="1" Width="140" Height="38" Margin="15,0,0,0"
                        Content="Connect" Background="#2563EB" Foreground="White" BorderThickness="0" FontWeight="SemiBold"/>
            </Grid>
        </Border>

        <Border Grid.Row="1" Padding="18" Margin="0,0,0,12" Background="White" CornerRadius="8">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="160"/>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="140"/>
                </Grid.ColumnDefinitions>
                <TextBlock Grid.Column="0" Margin="0,0,10,0" VerticalAlignment="Center" Text="Older than:" FontWeight="SemiBold"/>
                <ComboBox Name="AgeComboBox" Grid.Column="1" Height="32" VerticalContentAlignment="Center">
                </ComboBox>
                <Button Name="SearchButton" Grid.Column="3" Width="140" Height="34" Content="Search" IsEnabled="False"
                        Background="#059669" Foreground="White" BorderThickness="0" FontWeight="SemiBold"/>
            </Grid>
        </Border>

        <Border Grid.Row="2" Padding="12" Margin="0,0,0,12" Background="#E0F2FE" CornerRadius="6">
            <StackPanel>
                <TextBlock Name="StatusText" Text="Select Connect to sign in." Foreground="#075985" TextWrapping="Wrap"/>
                <ProgressBar Name="DeleteProgressBar" Height="16" Margin="0,10,0,0" Minimum="0" Maximum="100"
                             Value="0" Visibility="Collapsed" Foreground="#2563EB" Background="#DBEAFE"/>
                <TextBlock Name="DeleteProgressText" Margin="0,5,0,0" Foreground="#075985"
                           Text="" Visibility="Collapsed"/>
            </StackPanel>
        </Border>

        <Border Grid.Row="3" Padding="12" Margin="0,0,0,12" Background="White" CornerRadius="8">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="240"/>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <TextBlock Grid.Column="0" Margin="0,0,10,0" VerticalAlignment="Center" Text="Filter folder:" FontWeight="SemiBold"/>
                <ComboBox Name="ResultFolderFilter" Grid.Column="1" Height="32" VerticalContentAlignment="Center" IsEnabled="False"/>
                <TextBlock Name="FoundCounterText" Grid.Column="3" VerticalAlignment="Center" FontSize="16" FontWeight="SemiBold"
                           Foreground="#111827" Text="Found: 0"/>
            </Grid>
        </Border>

        <Border Grid.Row="4" Background="White" CornerRadius="8">
            <DataGrid Name="ResultsGrid" Margin="8" AutoGenerateColumns="False" IsReadOnly="True"
                      SelectionMode="Extended" SelectionUnit="FullRow" GridLinesVisibility="Horizontal"
                      AlternatingRowBackground="#F9FAFB" CanUserAddRows="False" CanUserDeleteRows="False">
                <DataGrid.Columns>
                    <DataGridTextColumn Header="Received" Binding="{Binding Received}" Width="145"/>
                    <DataGridTextColumn Header="Folder" Binding="{Binding Folder}" Width="170"/>
                    <DataGridTextColumn Header="Sender" Binding="{Binding Sender}" Width="220"/>
                    <DataGridTextColumn Header="Subject" Binding="{Binding Subject}" Width="*"/>
                    <DataGridTextColumn Header="Attachments" Binding="{Binding HasAttachments}" Width="100"/>
                </DataGrid.Columns>
            </DataGrid>
        </Border>

        <Border Grid.Row="5" Padding="12" Margin="0,12,0,0" Background="White" CornerRadius="8">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <TextBlock Name="SummaryText" Grid.Column="0" VerticalAlignment="Center" Text="No search has been run."
                           FontWeight="SemiBold" Foreground="#374151"/>
                <Button Name="DeleteAllButton" Grid.Column="1" Width="190" Height="36" Margin="15,0,0,0"
                        Content="Move all shown" IsEnabled="False" Background="#B91C1C"
                        Foreground="White" BorderThickness="0" FontWeight="SemiBold"/>
                <Button Name="DeleteButton" Grid.Column="2" Width="240" Height="36" Margin="10,0,0,0"
                        Content="Move selected to Deleted Items" IsEnabled="False" Background="#DC2626"
                        Foreground="White" BorderThickness="0" FontWeight="SemiBold"/>
            </Grid>
        </Border>
    </Grid>
</Window>
"@

$Reader = New-Object System.Xml.XmlNodeReader $Xaml
$Window = [Windows.Markup.XamlReader]::Load($Reader)

$ConnectButton = $Window.FindName('ConnectButton')
$SearchButton  = $Window.FindName('SearchButton')
$DeleteButton  = $Window.FindName('DeleteButton')
$DeleteAllButton = $Window.FindName('DeleteAllButton')
$ResultFolderFilter = $Window.FindName('ResultFolderFilter')
$FoundCounterText = $Window.FindName('FoundCounterText')
$AgeComboBox   = $Window.FindName('AgeComboBox')
$AccountText   = $Window.FindName('AccountText')
$StatusText    = $Window.FindName('StatusText')
$ResultsGrid   = $Window.FindName('ResultsGrid')
$SummaryText      = $Window.FindName('SummaryText')
$DeleteProgressBar = $Window.FindName('DeleteProgressBar')
$DeleteProgressText = $Window.FindName('DeleteProgressText')

foreach ($AgeOption in @($Config.Search.AgeOptions)) {
    if ([string]::IsNullOrWhiteSpace([string]$AgeOption.Label) -or [int]$AgeOption.Months -le 0) {
        throw 'Each Search.AgeOptions entry must have a Label and a positive Months value.'
    }

    $Item = [System.Windows.Controls.ComboBoxItem]::new()
    $Item.Content = [string]$AgeOption.Label
    $Item.Tag = [int]$AgeOption.Months
    [void]$AgeComboBox.Items.Add($Item)
}

$DefaultAgeIndex = [int]$Config.Search.DefaultAgeOptionIndex
if ($DefaultAgeIndex -lt 0 -or $DefaultAgeIndex -ge $AgeComboBox.Items.Count) {
    $DefaultAgeIndex = 0
}
$AgeComboBox.SelectedIndex = $DefaultAgeIndex

$script:IsSearching = $false
$script:LastSearchResults = @()
$script:DisplayedResults = @()

function Update-Window {
    $Window.Dispatcher.Invoke([action]{}, [System.Windows.Threading.DispatcherPriority]::Background)
}


function Update-ResultFilter {
    $SelectedFolder = [string]$ResultFolderFilter.SelectedItem
    if ([string]::IsNullOrWhiteSpace($SelectedFolder) -or $SelectedFolder -eq 'All folders') {
        $script:DisplayedResults = @($script:LastSearchResults)
    }
    else {
        $script:DisplayedResults = @($script:LastSearchResults | Where-Object { $_.Folder -eq $SelectedFolder })
    }
    $ResultsGrid.ItemsSource = $null
    $ResultsGrid.ItemsSource = $script:DisplayedResults
    $FoundCounterText.Text = "Shown: $($script:DisplayedResults.Count) of $($script:LastSearchResults.Count)"
    $DeleteAllButton.IsEnabled = $script:DisplayedResults.Count -gt 0
    $DeleteAllButton.Content = "Move all shown ($($script:DisplayedResults.Count))"
}

function Get-AllMailFolders {
    param(
        [Parameter(Mandatory)] [string]$UserId,
        [string]$ParentFolderId,
        [string[]]$ExcludedFolderIds = @()
    )

    if ([string]::IsNullOrWhiteSpace($ParentFolderId)) {
        $Folders = Get-MgUserMailFolder -UserId $UserId -All `
            -Property 'id,displayName,parentFolderId,childFolderCount' `
            -IncludeHiddenFolders:$false -ErrorAction Stop
    }
    else {
        $Folders = Get-MgUserMailFolderChildFolder -UserId $UserId -MailFolderId $ParentFolderId -All `
            -Property 'id,displayName,parentFolderId,childFolderCount' `
            -IncludeHiddenFolders:$false -ErrorAction Stop
    }

    foreach ($Folder in $Folders) {
        if ($Folder.Id -in $ExcludedFolderIds) {
            continue
        }

        $Folder

        if ($Folder.ChildFolderCount -gt 0) {
            Get-AllMailFolders -UserId $UserId -ParentFolderId $Folder.Id -ExcludedFolderIds $ExcludedFolderIds
        }
    }
}

function Invoke-MailSearch {
    try {
        $script:IsSearching = $true
        $SearchButton.IsEnabled = $false
        $ConnectButton.IsEnabled = $false
        $DeleteButton.IsEnabled = $false
        $DeleteAllButton.IsEnabled = $false
        $ResultFolderFilter.IsEnabled = $false
        $FoundCounterText.Text = 'Found: 0'
        $ResultsGrid.ItemsSource = $null
        $SummaryText.Text = 'Searching...'
        $StatusText.Text = 'Reading mailbox folders...'
        Update-Window

        $Context = Get-MgContext
        if (-not $Context) {
            throw 'Not connected to Microsoft Graph.'
        }

        $UserId = $Context.Account
        $SelectedAge = $AgeComboBox.SelectedItem
        $Months = [int]$SelectedAge.Tag
        $AgeDescription = [string]$SelectedAge.Content
        $GraphDate = (Get-Date).AddMonths(-$Months).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
        $Filter = "receivedDateTime lt $GraphDate"

        $ExcludedFolderIds = @(
            foreach ($WellKnownFolderName in @($Config.Search.ExcludedWellKnownFolders)) {
                if (-not [string]::IsNullOrWhiteSpace([string]$WellKnownFolderName)) {
                    (Get-MgUserMailFolder -UserId $UserId -MailFolderId ([string]$WellKnownFolderName) -Property 'id' -ErrorAction Stop).Id
                }
            }
        )

        $MailFolders = @(Get-AllMailFolders -UserId $UserId -ExcludedFolderIds $ExcludedFolderIds)
        $Results = [System.Collections.Generic.List[object]]::new()
        $SkippedFolders = [System.Collections.Generic.List[string]]::new()
        $FolderNumber = 0

        foreach ($Folder in $MailFolders) {
            $FolderNumber++
            $StatusText.Text = "Searching folder $FolderNumber of $($MailFolders.Count): $($Folder.DisplayName)"
            Update-Window

            try {
                Get-MgUserMailFolderMessage -UserId $UserId -MailFolderId $Folder.Id `
                    -Filter $Filter -Property 'id,subject,receivedDateTime,from,hasAttachments' `
                    -Sort 'receivedDateTime DESC' -All -PageSize 100 -ErrorAction Stop |
                ForEach-Object {
                    $Message = $_
                    $SenderAddress = if ($Message.From.EmailAddress.Address) {
                        $Message.From.EmailAddress.Address
                    }
                    elseif ($Message.From.EmailAddress.Name) {
                        $Message.From.EmailAddress.Name
                    }
                    else {
                        '(unknown sender)'
                    }

                    $MessageSubject = if ([string]::IsNullOrWhiteSpace($Message.Subject)) {
                        '(no subject)'
                    }
                    else {
                        $Message.Subject
                    }

                    $Received = if ($null -ne $Message.ReceivedDateTime) {
                        ([DateTimeOffset]$Message.ReceivedDateTime).LocalDateTime.ToString('dd/MM/yyyy HH:mm')
                    }
                    else {
                        '(unknown date)'
                    }

                    $SortDate = if ($null -ne $Message.ReceivedDateTime) {
                        [DateTimeOffset]$Message.ReceivedDateTime
                    }
                    else {
                        [DateTimeOffset]::MinValue
                    }

                    $Results.Add([PSCustomObject]@{
                        Received       = $Received
                        Folder         = $Folder.DisplayName
                        Sender         = $SenderAddress
                        Subject        = $MessageSubject
                        HasAttachments = if ($Message.HasAttachments) { 'Yes' } else { 'No' }
                        MessageId      = $Message.Id
                        SortDate       = $SortDate
                    })
                    if (($Results.Count % 10) -eq 0) {
                        $FoundCounterText.Text = "Found: $($Results.Count) | $($Folder.DisplayName)"
                        Update-Window
                    }
                }
                $FoundCounterText.Text = "Found: $($Results.Count) | Completed $($Folder.DisplayName)"
                Update-Window
            }
            catch {
                $SkippedFolders.Add("$($Folder.DisplayName): $($_.Exception.Message)")
            }
        }

        $script:LastSearchResults = @($Results | Sort-Object SortDate -Descending)
        $ResultFolderFilter.Items.Clear()
        [void]$ResultFolderFilter.Items.Add('All folders')
        foreach ($FolderName in @($script:LastSearchResults.Folder | Sort-Object -Unique)) {
            [void]$ResultFolderFilter.Items.Add($FolderName)
        }
        $ResultFolderFilter.SelectedIndex = 0
        $ResultFolderFilter.IsEnabled = $script:LastSearchResults.Count -gt 0
        Update-ResultFilter
        $Count = $script:LastSearchResults.Count
        $FoundCounterText.Text = "Found: $Count"
        $SummaryText.Text = "$Count message(s) found older than $AgeDescription."

        if ($SkippedFolders.Count -gt 0) {
            $StatusText.Text = "Search complete. $Count message(s) found. $($SkippedFolders.Count) folder(s) could not be searched."
        }
        else {
            $StatusText.Text = "Search complete. $Count message(s) found. No messages have been changed."
        }
    }
    catch {
        $StatusText.Text = "Search failed: $($_.Exception.Message)"
        $SummaryText.Text = 'Search failed.'
        [System.Windows.MessageBox]::Show(
            $Window,
            $_.Exception.Message,
            'Search failed',
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Error
        ) | Out-Null
    }
    finally {
        $script:IsSearching = $false
        $SearchButton.IsEnabled = $true
        $ConnectButton.IsEnabled = $true
        $DeleteButton.IsEnabled = $ResultsGrid.SelectedItems.Count -gt 0
    }
}

$ConnectButton.Add_Click({
    try {
        $ConnectButton.IsEnabled = $false
        $StatusText.Text = 'Opening Microsoft 365 sign-in...'
        Update-Window

        Connect-MgGraph -Scopes @($Config.Graph.Scopes) -NoWelcome -ContextScope Process
        $Context = Get-MgContext

        if (-not $Context) {
            throw 'Microsoft Graph did not return a connection context.'
        }
        foreach ($RequiredScope in @($Config.Graph.Scopes)) {
            if ($Context.Scopes -notcontains $RequiredScope) {
                throw "The connection does not include the required $RequiredScope permission."
            }
        }

        $AccountText.Text = "Connected as $($Context.Account)"
        $StatusText.Text = 'Connected successfully. Choose an age, then select Search.'
        $ConnectButton.Content = 'Connected'
        $SearchButton.IsEnabled = $true
    }
    catch {
        $StatusText.Text = "Connection failed: $($_.Exception.Message)"
        $ConnectButton.IsEnabled = $true
        [System.Windows.MessageBox]::Show(
            $Window,
            $_.Exception.Message,
            'Connection failed',
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Error
        ) | Out-Null
    }
})

$SearchButton.Add_Click({ Invoke-MailSearch })

function Invoke-MoveMessages {
    param(
        [Parameter(Mandatory)] [object[]]$MessagesToMove,
        [switch]$SkipConfirmation
    )

    $SelectedMessages = @($MessagesToMove)
    if ($SelectedMessages.Count -eq 0) { return }

    if (-not $SkipConfirmation) {
        $Confirmation = [System.Windows.MessageBox]::Show(
            $Window,
            "Move $($SelectedMessages.Count) selected message(s) to Deleted Items?`n`nThe messages will not be permanently deleted.",
            'Confirm move',
            [System.Windows.MessageBoxButton]::YesNo,
            [System.Windows.MessageBoxImage]::Warning
        )
        if ($Confirmation -ne [System.Windows.MessageBoxResult]::Yes) { return }
    }

    try {
        $DeleteButton.IsEnabled = $false
        $DeleteAllButton.IsEnabled = $false
        $SearchButton.IsEnabled = $false
        $ConnectButton.IsEnabled = $false
        $ResultFolderFilter.IsEnabled = $false
        $DeleteProgressBar.Value = 0
        $DeleteProgressBar.Visibility = 'Visible'
        $DeleteProgressText.Visibility = 'Visible'

        $TotalCount = $SelectedMessages.Count
        $ProcessedCount = 0
        $MovedCount = 0
        $FailedCount = 0
        $MovedIds = [System.Collections.Generic.List[string]]::new()
        $BatchSize = [Math]::Max(1, [Math]::Min([int]$Config.Move.BatchSize, 20))
        $MaximumRetries = [Math]::Max(1, [int]$Config.Move.MaximumRetries)
        $BatchNumber = 0
        $TotalBatches = [math]::Ceiling($TotalCount / $BatchSize)

        for ($Offset = 0; $Offset -lt $TotalCount; $Offset += $BatchSize) {
            $BatchNumber++
            $LastIndex = [math]::Min($Offset + $BatchSize - 1, $TotalCount - 1)
            $CurrentMessages = @($SelectedMessages[$Offset..$LastIndex])
            $Pending = [System.Collections.Generic.List[object]]::new()

            for ($Index = 0; $Index -lt $CurrentMessages.Count; $Index++) {
                $Pending.Add([PSCustomObject]@{
                    RequestId = [string]($Index + 1)
                    Message   = $CurrentMessages[$Index]
                })
            }

            $Attempt = 0
            while ($Pending.Count -gt 0 -and $Attempt -lt $MaximumRetries) {
                $Attempt++
                $Requests = @(
                    foreach ($Item in $Pending) {
                        $EncodedMessageId = [uri]::EscapeDataString([string]$Item.Message.MessageId)
                        @{
                            id      = $Item.RequestId
                            method  = 'POST'
                            url     = "/me/messages/$EncodedMessageId/move"
                            headers = @{ 'Content-Type' = 'application/json' }
                            body    = @{ destinationId = [string]$Config.Move.DestinationFolder }
                        }
                    }
                )

                $PercentComplete = if ($TotalCount -gt 0) {
                    [math]::Round(($ProcessedCount / $TotalCount) * 100)
                }
                else { 0 }

                $DeleteProgressBar.Value = $PercentComplete
                $DeleteProgressText.Text = "Batch $BatchNumber of $TotalBatches | Processed $ProcessedCount of $TotalCount | Moved $MovedCount | Failed $FailedCount"
                $StatusText.Text = 'Moving messages in Microsoft Graph batches. Please keep this window open.'
                Update-Window

                try {
                    $BatchBody = @{ requests = $Requests } | ConvertTo-Json -Depth 8 -Compress
                    $BatchResponse = Invoke-MgGraphRequest -Method POST -Uri 'https://graph.microsoft.com/v1.0/$batch' `
                        -Body $BatchBody -ContentType 'application/json' -ErrorAction Stop

                    $RetryItems = [System.Collections.Generic.List[object]]::new()
                    $RetryAfterSeconds = 0

                    foreach ($Item in @($Pending)) {
                        $Response = @($BatchResponse.responses | Where-Object { [string]$_.id -eq $Item.RequestId }) | Select-Object -First 1

                        if ($Response -and $Response.status -ge 200 -and $Response.status -lt 300) {
                            $MovedCount++
                            $ProcessedCount++
                            $MovedIds.Add([string]$Item.Message.MessageId)
                        }
                        elseif ($Response -and ($Response.status -eq 429 -or $Response.status -ge 500) -and $Attempt -lt $MaximumRetries) {
                            $RetryItems.Add($Item)
                            $HeaderValue = $Response.headers.'Retry-After'
                            if (-not $HeaderValue) { $HeaderValue = $Response.headers.'retry-after' }
                            $ParsedDelay = 0
                            if ([int]::TryParse([string]$HeaderValue, [ref]$ParsedDelay)) {
                                $RetryAfterSeconds = [math]::Max($RetryAfterSeconds, $ParsedDelay)
                            }
                        }
                        else {
                            $FailedCount++
                            $ProcessedCount++
                        }
                    }

                    $Pending = $RetryItems
                    if ($Pending.Count -gt 0) {
                        if ($RetryAfterSeconds -le 0) {
                            $RetryAfterSeconds = [math]::Min([math]::Pow(2, $Attempt), [int]$Config.Move.MaximumRetryDelaySeconds)
                        }
                        $DeleteProgressText.Text = "Microsoft Graph is busy. Retrying $($Pending.Count) message(s) in $RetryAfterSeconds second(s)..."
                        Update-Window
                        Start-Sleep -Seconds $RetryAfterSeconds
                    }
                }
                catch {
                    if ($Attempt -lt $MaximumRetries) {
                        $Delay = [math]::Min([math]::Pow(2, $Attempt), [int]$Config.Move.MaximumRetryDelaySeconds)
                        $DeleteProgressText.Text = "Batch request failed temporarily. Retrying in $Delay second(s)..."
                        Update-Window
                        Start-Sleep -Seconds $Delay
                    }
                    else {
                        $FailedCount += $Pending.Count
                        $ProcessedCount += $Pending.Count
                        $Pending.Clear()
                    }
                }
            }

            if ($Pending.Count -gt 0) {
                $FailedCount += $Pending.Count
                $ProcessedCount += $Pending.Count
                $Pending.Clear()
            }
        }

        $script:LastSearchResults = @($script:LastSearchResults | Where-Object { $_.MessageId -notin $MovedIds })
        Update-ResultFilter
        $DeleteProgressBar.Value = 100
        $DeleteProgressText.Text = "Complete | Processed $ProcessedCount of $TotalCount | Moved $MovedCount | Failed $FailedCount"
        $SummaryText.Text = "$($script:LastSearchResults.Count) matching message(s) remain in the results."

        if ($FailedCount -eq 0) {
            $StatusText.Text = "$MovedCount message(s) moved to Deleted Items."
        }
        else {
            $StatusText.Text = "$MovedCount message(s) moved to Deleted Items. $FailedCount message(s) could not be moved."
            [System.Windows.MessageBox]::Show(
                $Window,
                "$MovedCount message(s) were moved to Deleted Items.`n$FailedCount message(s) could not be moved after automatic retries.",
                'Move completed',
                [System.Windows.MessageBoxButton]::OK,
                [System.Windows.MessageBoxImage]::Warning
            ) | Out-Null
        }
    }
    catch {
        $StatusText.Text = "Move failed: $($_.Exception.Message)"
        [System.Windows.MessageBox]::Show(
            $Window,
            $_.Exception.Message,
            'Move failed',
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Error
        ) | Out-Null
    }
    finally {
        $SearchButton.IsEnabled = $true
        $ConnectButton.IsEnabled = $true
        $ResultFolderFilter.IsEnabled = $script:LastSearchResults.Count -gt 0
        $DeleteButton.IsEnabled = $false
        $DeleteButton.Content = 'Move selected to Deleted Items'
        $DeleteAllButton.IsEnabled = $script:DisplayedResults.Count -gt 0
        $DeleteAllButton.Content = "Move all shown ($($script:DisplayedResults.Count))"
    }
}

$DeleteButton.Add_Click({
    Invoke-MoveMessages -MessagesToMove @($ResultsGrid.SelectedItems)
})

$DeleteAllButton.Add_Click({
    if ($script:DisplayedResults.Count -eq 0) { return }
    $Confirmation = [System.Windows.MessageBox]::Show(
        $Window,
        "Move all $($script:DisplayedResults.Count) currently shown message(s) to Deleted Items?`n`nOnly messages visible under the current folder filter will be moved.",
        'Confirm move all shown',
        [System.Windows.MessageBoxButton]::YesNo,
        [System.Windows.MessageBoxImage]::Warning
    )
    if ($Confirmation -eq [System.Windows.MessageBoxResult]::Yes) {
        Invoke-MoveMessages -MessagesToMove @($script:DisplayedResults) -SkipConfirmation
    }
})

$ResultFolderFilter.Add_SelectionChanged({
    if ($ResultFolderFilter.SelectedIndex -ge 0) { Update-ResultFilter }
})

$ResultsGrid.Add_SelectionChanged({
    if (-not $script:IsSearching -and $ResultsGrid.SelectedItems.Count -gt 0) {
        $DeleteButton.IsEnabled = $true
        $DeleteButton.Content = "Move $($ResultsGrid.SelectedItems.Count) selected to Deleted Items"
    }
    else {
        $DeleteButton.IsEnabled = $false
        $DeleteButton.Content = 'Move selected to Deleted Items'
    }
})

$Window.Add_Closed({
    Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
})

$Window.ShowDialog() | Out-Null
