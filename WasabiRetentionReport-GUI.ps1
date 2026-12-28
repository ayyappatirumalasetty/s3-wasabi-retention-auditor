<#
.SYNOPSIS
    Friendly Windows front-end for Get-WasabiRetentionReport.ps1 (input form + live phases, progress bar and ETA).

.DESCRIPTION
    - Runs under Windows PowerShell 5.1 (this is what ps2exe produces) or PowerShell 7.
    - The real work is done by the ENGINE script, which is started in a hidden PowerShell 7 process.
      The engine script is NOT modified: this GUI only reads its console output.
    - Build-Exe.ps1 embeds the engine script inside the EXE, so you ship ONE file.
      When you run this .ps1 directly (for testing), put the engine .ps1 in the same folder.
    - Access / Secret keys are handed to the engine through environment variables of the child process,
      never on the command line, and are never written to disk.
    - NOTE: keep this file free of console output (Write-Host etc.); ps2exe -noConsole turns that into pop-ups.
#>

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms

# Build-Exe.ps1 replaces the next line with the compressed engine script. Leave it as it is.
$script:EngineB64 = '__ENGINE_B64__'

$script:AppName = 'Wasabi Retention Report'
$script:DataDir = Join-Path $env:LOCALAPPDATA 'WasabiRetentionReport'
$script:SettingsFile = Join-Path $script:DataDir 'settings.json'

# =====================================================================
#  Small helpers
# =====================================================================
function Show-Box([string]$Text, [string]$Icon = 'Information', [string]$Buttons = 'OK') {
    return [System.Windows.MessageBox]::Show($Text, $script:AppName, $Buttons, $Icon)
}

function Get-AppDir {
    if ($PSScriptRoot) { return $PSScriptRoot }
    try { return (Split-Path ([System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName) -Parent) } catch { return (Get-Location).Path }
}

function Find-Pwsh {
    $c = Get-Command pwsh -ErrorAction SilentlyContinue
    if ($c) { return $c.Source }
    foreach ($p in @("$env:ProgramFiles\PowerShell\7\pwsh.exe", "${env:ProgramFiles(x86)}\PowerShell\7\pwsh.exe", "$env:LOCALAPPDATA\Microsoft\powershell\pwsh.exe")) {
        if ($p -and (Test-Path $p)) { return $p }
    }
    return $null
}

function Ensure-Pwsh {
    $p = Find-Pwsh
    if ($p) { return $p }
    $msg = "PowerShell 7 is required to run the scan (it reads thousands of objects in parallel) but it is not installed.`n`nInstall it now with winget? (takes about a minute)"
    if ((Show-Box $msg 'Question' 'YesNo') -ne 'Yes') { return $null }
    if (-not (Get-Command winget -ErrorAction SilentlyContinue)) {
        $null = Show-Box "winget is not available on this computer.`nPlease install PowerShell 7 from https://aka.ms/powershell and start this program again." 'Warning'
        return $null
    }
    try {
        Start-Process winget -ArgumentList 'install --id Microsoft.PowerShell --source winget --accept-package-agreements --accept-source-agreements' -Wait
    } catch { }
    $p = Find-Pwsh
    if (-not $p) { $null = Show-Box "PowerShell 7 still was not found after the installation. Please install it manually from https://aka.ms/powershell." 'Warning' }
    return $p
}

function Resolve-Engine {
    New-Item -ItemType Directory -Path $script:DataDir -Force | Out-Null
    if ($script:EngineB64.Length -gt 200) {
        $dir = Join-Path $script:DataDir 'engine'
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        $target = Join-Path $dir 'Get-WasabiRetentionReport.ps1'
        $gz = New-Object System.IO.MemoryStream (, [Convert]::FromBase64String($script:EngineB64))
        $z  = New-Object System.IO.Compression.GZipStream ($gz, [System.IO.Compression.CompressionMode]::Decompress)
        $out = New-Object System.IO.MemoryStream
        $z.CopyTo($out); $z.Dispose()
        [System.IO.File]::WriteAllBytes($target, $out.ToArray())
        return $target
    }
    $f = Get-ChildItem -Path (Get-AppDir) -Filter 'Get-WasabiRetentionReport*.ps1' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if ($f) { return $f.FullName }
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = 'Locate the Get-WasabiRetentionReport script'
    $dlg.Filter = 'PowerShell script (*.ps1)|*.ps1'
    if ($dlg.ShowDialog() -eq 'OK') { return $dlg.FileName }
    return $null
}

function Format-Dur([double]$s) {
    if ($s -lt 0) { $s = 0 }
    $t = [TimeSpan]::FromSeconds([math]::Round($s))
    if ($t.TotalHours -ge 1)   { return ('{0} h {1:00} min' -f [int][math]::Floor($t.TotalHours), $t.Minutes) }
    if ($t.TotalMinutes -ge 1) { return ('{0} min {1:00} s' -f [int]$t.Minutes, $t.Seconds) }
    return ('{0} s' -f [int]$t.Seconds)
}
function Format-Clock([TimeSpan]$t) { return ('{0:00}:{1:00}:{2:00}' -f [int][math]::Floor($t.TotalHours), $t.Minutes, $t.Seconds) }

# =====================================================================
#  Window (XAML)
# =====================================================================
$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Wasabi Retention Report" Width="1120" Height="780" MinWidth="980" MinHeight="700"
        WindowStartupLocation="CenterScreen" Background="#F4F6F8" FontFamily="Segoe UI" FontSize="13">
  <Window.Resources>
    <Style x:Key="Primary" TargetType="Button">
      <Setter Property="Background" Value="#2E9E5B"/>
      <Setter Property="Foreground" Value="White"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Padding" Value="18,9"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="bd" Background="{TemplateBinding Background}" CornerRadius="6" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="bd" Property="Opacity" Value="0.88"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter TargetName="bd" Property="Opacity" Value="0.4"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="Secondary" TargetType="Button" BasedOn="{StaticResource Primary}">
      <Setter Property="Background" Value="#E3E8ED"/>
      <Setter Property="Foreground" Value="#26323B"/>
    </Style>
    <Style x:Key="Danger" TargetType="Button" BasedOn="{StaticResource Primary}">
      <Setter Property="Background" Value="#D64545"/>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Padding" Value="6,5"/>
      <Setter Property="Margin" Value="0,2,0,8"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
    </Style>
    <Style TargetType="PasswordBox">
      <Setter Property="Padding" Value="6,5"/>
      <Setter Property="Margin" Value="0,2,0,8"/>
    </Style>
    <Style TargetType="ComboBox">
      <Setter Property="Padding" Value="6,5"/>
      <Setter Property="Margin" Value="0,2,0,8"/>
    </Style>
    <Style TargetType="CheckBox">
      <Setter Property="Margin" Value="0,3,0,3"/>
    </Style>
    <Style x:Key="Lbl" TargetType="TextBlock">
      <Setter Property="Foreground" Value="#5B6773"/>
      <Setter Property="FontSize" Value="12"/>
    </Style>
    <Style x:Key="CardTitle" TargetType="TextBlock">
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="FontSize" Value="14"/>
      <Setter Property="Margin" Value="0,0,0,10"/>
      <Setter Property="Foreground" Value="#1E2A32"/>
    </Style>
    <Style x:Key="Card" TargetType="Border">
      <Setter Property="Background" Value="White"/>
      <Setter Property="CornerRadius" Value="10"/>
      <Setter Property="Padding" Value="16"/>
      <Setter Property="BorderBrush" Value="#E1E6EA"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Margin" Value="0,0,0,12"/>
    </Style>
    <Style x:Key="Tile" TargetType="Border">
      <Setter Property="Background" Value="#F4F6F8"/>
      <Setter Property="CornerRadius" Value="8"/>
      <Setter Property="Padding" Value="12,9"/>
      <Setter Property="Margin" Value="0,0,8,0"/>
    </Style>
  </Window.Resources>

  <Grid>
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
    </Grid.RowDefinitions>

    <Border Grid.Row="0" Background="#1E2A32" Padding="22,14">
      <StackPanel>
        <TextBlock Text="Wasabi Retention Report" Foreground="White" FontSize="21" FontWeight="SemiBold"/>
        <TextBlock Text="Object Lock / retention analysis of a Wasabi bucket - read-only, nothing is ever deleted" Foreground="#9FB3C0" FontSize="12" Margin="0,2,0,0"/>
      </StackPanel>
    </Border>

    <Grid Grid.Row="1" Margin="16">
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="410"/>
        <ColumnDefinition Width="16"/>
        <ColumnDefinition Width="*"/>
      </Grid.ColumnDefinitions>

      <!-- ================= LEFT: settings ================= -->
      <Grid Grid.Column="0">
        <Grid.RowDefinitions>
          <RowDefinition Height="*"/>
          <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <ScrollViewer x:Name="pnlSettings" Grid.Row="0" VerticalScrollBarVisibility="Auto">
          <StackPanel Margin="0,0,8,0">

            <Border Style="{StaticResource Card}">
              <StackPanel>
                <TextBlock Text="1  Bucket" Style="{StaticResource CardTitle}"/>
                <TextBlock Text="Bucket name" Style="{StaticResource Lbl}"/>
                <TextBox x:Name="tbBucket" ToolTip="Exact name of the Wasabi bucket"/>
                <TextBlock Text="Region (pick or type)" Style="{StaticResource Lbl}"/>
                <ComboBox x:Name="cbRegion" IsEditable="True"/>
                <TextBlock Text="Endpoint (filled in automatically from the region)" Style="{StaticResource Lbl}"/>
                <TextBox x:Name="tbEndpoint" Margin="0,2,0,0"/>
              </StackPanel>
            </Border>

            <Border Style="{StaticResource Card}">
              <StackPanel>
                <TextBlock Text="2  Credentials" Style="{StaticResource CardTitle}"/>
                <RadioButton x:Name="rbProfile" Content="Use a saved AWS profile" IsChecked="True" Margin="0,0,0,4"/>
                <TextBox x:Name="tbProfile" ToolTip="Profile name in ~\.aws\credentials"/>
                <RadioButton x:Name="rbKeys" Content="Enter access keys" Margin="0,2,0,4"/>
                <StackPanel x:Name="pnlKeys" IsEnabled="False">
                  <TextBlock Text="Access key" Style="{StaticResource Lbl}"/>
                  <TextBox x:Name="tbAccess"/>
                  <TextBlock Text="Secret key (hidden, never saved)" Style="{StaticResource Lbl}"/>
                  <PasswordBox x:Name="pbSecret" Margin="0,2,0,0"/>
                </StackPanel>
              </StackPanel>
            </Border>

            <Border Style="{StaticResource Card}">
              <StackPanel>
                <TextBlock Text="3  Where to save the report" Style="{StaticResource CardTitle}"/>
                <Grid>
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <TextBox x:Name="tbOutDir" Grid.Column="0" Margin="0,2,8,0"/>
                  <Button x:Name="btnBrowse" Grid.Column="1" Content="Browse..." Style="{StaticResource Secondary}" Padding="12,6" Margin="0,2,0,0"/>
                </Grid>
              </StackPanel>
            </Border>

            <Border Style="{StaticResource Card}">
              <StackPanel>
                <TextBlock Text="Options" Style="{StaticResource CardTitle}"/>
                <CheckBox x:Name="cbAnon" Content="Anonymize object keys in report (hash filenames, keep folder prefix)"/>
                <CheckBox x:Name="cbCsv" Content="Also export the detail rows as CSV"/>
                <CheckBox x:Name="cbResume" Content="Resume an earlier interrupted run"/>
                <CheckBox x:Name="cbAuto" Content="Install missing PowerShell modules automatically" IsChecked="True"/>
                <CheckBox x:Name="cbNoCost" Content="Leave out the 'Cost Estimate' sheet"/>
                <Expander Header="Advanced settings" Margin="0,10,0,0">
                  <StackPanel Margin="0,8,0,0">
                    <UniformGrid Columns="2">
                      <StackPanel Margin="0,0,6,0">
                        <TextBlock Text="Parallel threads" Style="{StaticResource Lbl}"/>
                        <TextBox x:Name="tbThreads" Text="15"/>
                      </StackPanel>
                      <StackPanel Margin="6,0,0,0">
                        <TextBlock Text="Batch size (versions)" Style="{StaticResource Lbl}"/>
                        <TextBox x:Name="tbChunk" Text="1000"/>
                      </StackPanel>
                      <StackPanel Margin="0,0,6,0">
                        <TextBlock Text="Max rows per detail sheet" Style="{StaticResource Lbl}"/>
                        <TextBox x:Name="tbMaxRows" Text="1000000"/>
                      </StackPanel>
                      <StackPanel Margin="6,0,0,0">
                        <TextBlock Text="Price per TB / month (USD)" Style="{StaticResource Lbl}"/>
                        <TextBox x:Name="tbPrice" Text="6.99"/>
                      </StackPanel>
                      <StackPanel Margin="0,0,6,0">
                        <TextBlock Text="Only scan this prefix" Style="{StaticResource Lbl}"/>
                        <TextBox x:Name="tbPrefix" ToolTip="Optional, e.g. backups/server1/"/>
                      </StackPanel>
                      <StackPanel Margin="6,0,0,0">
                        <TextBlock Text="Folder depth (Top Folders)" Style="{StaticResource Lbl}"/>
                        <TextBox x:Name="tbFolderDepth" Text="1" ToolTip="Number of / path levels to group on Top Folders (1 to 10)"/>
                      </StackPanel>
                    </UniformGrid>
                    <TextBlock Text="Time zone for the 'local' columns" Style="{StaticResource Lbl}"/>
                    <ComboBox x:Name="cbTz"/>
                    <TextBlock Text="Detail sheet in Excel" Style="{StaticResource Lbl}"/>
                    <ComboBox x:Name="cbDetail" ToolTip="Auto = everything if it fits, otherwise leave out delete markers / split over several sheets"/>
                  </StackPanel>
                </Expander>
              </StackPanel>
            </Border>

          </StackPanel>
        </ScrollViewer>

        <StackPanel Grid.Row="1" Orientation="Horizontal" Margin="0,4,8,0">
          <Button x:Name="btnStart" Content="Start report" Style="{StaticResource Primary}" Width="190" Margin="0,0,10,0"/>
          <Button x:Name="btnStop" Content="Stop" Style="{StaticResource Danger}" Width="100" IsEnabled="False"/>
        </StackPanel>
      </Grid>

      <!-- ================= RIGHT: progress ================= -->
      <Grid Grid.Column="2">
        <Grid.RowDefinitions>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="Auto"/>
          <RowDefinition Height="*"/>
        </Grid.RowDefinitions>

        <Border Grid.Row="0" Style="{StaticResource Card}">
          <UniformGrid x:Name="stepper" Columns="5"/>
        </Border>

        <Border Grid.Row="1" Style="{StaticResource Card}">
          <StackPanel>
            <TextBlock x:Name="tbActivity" Text="Ready. Fill in the form and press Start." FontSize="17" FontWeight="SemiBold" Foreground="#1E2A32" TextWrapping="Wrap"/>
            <TextBlock x:Name="tbDetail" Text="" Style="{StaticResource Lbl}" TextWrapping="Wrap" Margin="0,3,0,12" MinHeight="16"/>

            <Grid>
              <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
              <TextBlock Text="Overall progress" Style="{StaticResource Lbl}"/>
              <TextBlock x:Name="tbPercent" Grid.Column="1" Text="0 %" FontWeight="SemiBold" Foreground="#1E2A32"/>
            </Grid>
            <ProgressBar x:Name="pbOverall" Height="12" Minimum="0" Maximum="100" Foreground="#2E9E5B" Background="#E3E8ED" BorderThickness="0" Margin="0,4,0,12"/>

            <Grid>
              <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
              <TextBlock x:Name="tbStepName" Text="Current step" Style="{StaticResource Lbl}"/>
              <TextBlock x:Name="tbStepInfo" Grid.Column="1" Text="" Style="{StaticResource Lbl}"/>
            </Grid>
            <ProgressBar x:Name="pbStep" Height="8" Minimum="0" Maximum="100" Foreground="#2E7DD7" Background="#E3E8ED" BorderThickness="0" Margin="0,4,0,14"/>

            <UniformGrid Columns="4">
              <Border Style="{StaticResource Tile}">
                <StackPanel>
                  <TextBlock Text="Elapsed" Style="{StaticResource Lbl}"/>
                  <TextBlock x:Name="tbElapsed" Text="00:00:00" FontSize="18" FontWeight="SemiBold" Foreground="#1E2A32"/>
                  <TextBlock Text=" " Style="{StaticResource Lbl}"/>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Tile}">
                <StackPanel>
                  <TextBlock Text="Time remaining (this step)" Style="{StaticResource Lbl}"/>
                  <TextBlock x:Name="tbEta" Text="--" FontSize="18" FontWeight="SemiBold" Foreground="#1E2A32"/>
                  <TextBlock x:Name="tbEtaSub" Text=" " Style="{StaticResource Lbl}"/>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Tile}">
                <StackPanel>
                  <TextBlock Text="Speed" Style="{StaticResource Lbl}"/>
                  <TextBlock x:Name="tbSpeed" Text="--" FontSize="18" FontWeight="SemiBold" Foreground="#1E2A32"/>
                  <TextBlock Text=" " Style="{StaticResource Lbl}"/>
                </StackPanel>
              </Border>
              <Border Style="{StaticResource Tile}" Margin="0">
                <StackPanel>
                  <TextBlock Text="Versions found" Style="{StaticResource Lbl}"/>
                  <TextBlock x:Name="tbVersions" Text="--" FontSize="18" FontWeight="SemiBold" Foreground="#1E2A32"/>
                  <TextBlock x:Name="tbVersionsSub" Text=" " Style="{StaticResource Lbl}"/>
                </StackPanel>
              </Border>
            </UniformGrid>
          </StackPanel>
        </Border>

        <Border x:Name="bnr" Grid.Row="2" Style="{StaticResource Card}" Visibility="Collapsed" BorderThickness="2">
          <Grid>
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <TextBlock x:Name="tbBanner" TextWrapping="Wrap" VerticalAlignment="Center" FontSize="13"/>
            <StackPanel Grid.Column="1" Orientation="Horizontal" Margin="12,0,0,0">
              <Button x:Name="btnOpenReport" Content="Open report" Style="{StaticResource Primary}" Margin="0,0,8,0"/>
              <Button x:Name="btnOpenFolder" Content="Open folder" Style="{StaticResource Secondary}"/>
            </StackPanel>
          </Grid>
        </Border>

        <Border Grid.Row="3" Style="{StaticResource Card}" Margin="0">
          <Grid>
            <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
            <Grid Margin="0,0,0,8">
              <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
              <TextBlock Text="Live log" Style="{StaticResource CardTitle}" Margin="0"/>
              <Button x:Name="btnCopyLog" Grid.Column="1" Content="Copy log" Style="{StaticResource Secondary}" Padding="10,4"/>
            </Grid>
            <TextBox x:Name="tbLog" Grid.Row="1" IsReadOnly="True" FontFamily="Consolas" FontSize="12" Margin="0"
                     Background="#0F1A20" Foreground="#CFE8D8" BorderThickness="0" Padding="10"
                     VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" TextWrapping="NoWrap"/>
          </Grid>
        </Border>
      </Grid>
    </Grid>
  </Grid>
</Window>
'@

$win = [System.Windows.Markup.XamlReader]::Parse($xaml)
$ui = @{}
foreach ($n in @('pnlSettings','tbBucket','cbRegion','tbEndpoint','rbProfile','tbProfile','rbKeys','pnlKeys','tbAccess','pbSecret',
                 'tbOutDir','btnBrowse','cbSkip','cbCsv','cbResume','cbAuto','cbNoCost','tbThreads','tbChunk','tbMaxRows','tbPrice',
                 'tbPrefix','tbSnapPrefix','cbTz','cbDetail','btnStart','btnStop','stepper','tbActivity','tbDetail','tbPercent',
                 'pbOverall','tbStepName','tbStepInfo','pbStep','tbElapsed','tbEta','tbEtaSub','tbSpeed','tbVersions','tbVersionsSub',
                 'bnr','tbBanner','btnOpenReport','btnOpenFolder','btnCopyLog','tbLog')) {
    $ui[$n] = $win.FindName($n)
}

# =====================================================================
#  Stepper (the 5 phases)
# =====================================================================
$bc = New-Object System.Windows.Media.BrushConverter
function New-Brush([string]$c) { return $bc.ConvertFromString($c) }

$phaseNames  = @('Prerequisites', 'List versions', 'Read retention', 'Analyse data', 'Build Excel')
$phaseTitles = @('Checking prerequisites', 'Listing all object versions', 'Reading retention for every version', 'Computing retention cohorts and totals', 'Building the Excel report')
$phaseBase   = @(0, 3, 15, 80, 88)
$phaseWeight = @(3, 12, 65, 8, 12)
$script:steps = @()
for ($i = 0; $i -lt 5; $i++) {
    $sp = New-Object System.Windows.Controls.StackPanel
    $sp.HorizontalAlignment = 'Center'
    $b = New-Object System.Windows.Controls.Border
    $b.Width = 34; $b.Height = 34
    $b.CornerRadius = New-Object System.Windows.CornerRadius 17
    $t = New-Object System.Windows.Controls.TextBlock
    $t.HorizontalAlignment = 'Center'; $t.VerticalAlignment = 'Center'
    $t.FontWeight = 'Bold'; $t.Foreground = (New-Brush '#FFFFFF')
    $b.Child = $t
    $l = New-Object System.Windows.Controls.TextBlock
    $l.Text = $phaseNames[$i]; $l.FontSize = 12; $l.Margin = New-Object System.Windows.Thickness 0, 6, 0, 0
    $l.HorizontalAlignment = 'Center'
    [void]$sp.Children.Add($b); [void]$sp.Children.Add($l)
    [void]$ui.stepper.Children.Add($sp)
    $script:steps += [pscustomobject]@{ Circle = $b; Num = $t; Label = $l }
}

function Set-Step([int]$i, [string]$state) {
    $s = $script:steps[$i]
    switch ($state) {
        'pending' { $s.Circle.Background = (New-Brush '#D5DCE2'); $s.Num.Text = [string]($i + 1); $s.Label.Foreground = (New-Brush '#7B8794'); $s.Label.FontWeight = 'Normal' }
        'active'  { $s.Circle.Background = (New-Brush '#2E7DD7'); $s.Num.Text = [string]($i + 1); $s.Label.Foreground = (New-Brush '#1E2A32'); $s.Label.FontWeight = 'SemiBold' }
        'done'    { $s.Circle.Background = (New-Brush '#2E9E5B'); $s.Num.Text = [string][char]0x2713; $s.Label.Foreground = (New-Brush '#1E2A32'); $s.Label.FontWeight = 'Normal' }
        'fail'    { $s.Circle.Background = (New-Brush '#D64545'); $s.Num.Text = '!'; $s.Label.Foreground = (New-Brush '#D64545'); $s.Label.FontWeight = 'SemiBold' }
    }
}
function Reset-Steps { for ($i = 0; $i -lt 5; $i++) { Set-Step $i 'pending' } }
Reset-Steps

# =====================================================================
#  Fill the form (defaults + remembered settings)
# =====================================================================
$regions = @('us-east-1','us-east-2','us-central-1','us-west-1','ca-central-1','eu-west-1','eu-west-2','eu-west-3','eu-central-1','eu-central-2','eu-south-1','ap-northeast-1','ap-northeast-2','ap-southeast-1','ap-southeast-2')
foreach ($r in $regions) { [void]$ui.cbRegion.Items.Add($r) }
foreach ($z in [System.TimeZoneInfo]::GetSystemTimeZones()) { [void]$ui.cbTz.Items.Add($z.Id) }
foreach ($d in @('Auto','All','NoDeleteMarkers','None')) { [void]$ui.cbDetail.Items.Add($d) }
$ui.cbDetail.SelectedItem = 'Auto'
$ui.cbRegion.Text = 'eu-west-1'
$ui.tbEndpoint.Text = 'https://s3.eu-west-1.wasabisys.com'
$ui.tbProfile.Text = 'wasabi2customer'
$ui.tbOutDir.Text = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Wasabi Reports'
$ui.cbTz.SelectedItem = [System.TimeZoneInfo]::Local.Id

function Save-Settings {
    try {
        New-Item -ItemType Directory -Path $script:DataDir -Force | Out-Null
        $o = [ordered]@{
            Bucket = $ui.tbBucket.Text; Region = $ui.cbRegion.Text; Endpoint = $ui.tbEndpoint.Text
            UseKeys = [bool]$ui.rbKeys.IsChecked; Profile = $ui.tbProfile.Text; OutDir = $ui.tbOutDir.Text
            SkipSnap = [bool]$ui.cbSkip.IsChecked; Csv = [bool]$ui.cbCsv.IsChecked; AutoInstall = [bool]$ui.cbAuto.IsChecked
            NoCost = [bool]$ui.cbNoCost.IsChecked; Threads = $ui.tbThreads.Text; Chunk = $ui.tbChunk.Text; MaxRows = $ui.tbMaxRows.Text
            Price = $ui.tbPrice.Text; Prefix = $ui.tbPrefix.Text; SnapPrefix = $ui.tbSnapPrefix.Text
            TimeZone = [string]$ui.cbTz.SelectedItem; ExcelDetail = [string]$ui.cbDetail.SelectedItem
        }
        ($o | ConvertTo-Json) | Set-Content -Path $script:SettingsFile -Encoding UTF8
    } catch { }
}
function Load-Settings {
    try {
        if (-not (Test-Path $script:SettingsFile)) { return }
        $s = Get-Content -Path $script:SettingsFile -Raw | ConvertFrom-Json
        if ($s.Bucket)      { $ui.tbBucket.Text = $s.Bucket }
        if ($s.Region)      { $ui.cbRegion.Text = $s.Region }
        if ($s.Endpoint)    { $ui.tbEndpoint.Text = $s.Endpoint }
        if ($s.Profile)     { $ui.tbProfile.Text = $s.Profile }
        if ($s.OutDir)      { $ui.tbOutDir.Text = $s.OutDir }
        if ($s.UseKeys)     { $ui.rbKeys.IsChecked = $true }
        if ($null -ne $s.SkipSnap)    { $ui.cbSkip.IsChecked = [bool]$s.SkipSnap }
        if ($null -ne $s.Csv)         { $ui.cbCsv.IsChecked = [bool]$s.Csv }
        if ($null -ne $s.AutoInstall) { $ui.cbAuto.IsChecked = [bool]$s.AutoInstall }
        if ($null -ne $s.NoCost)      { $ui.cbNoCost.IsChecked = [bool]$s.NoCost }
        if ($s.Threads)     { $ui.tbThreads.Text = [string]$s.Threads }
        if ($s.Chunk)       { $ui.tbChunk.Text = [string]$s.Chunk }
        if ($s.MaxRows)     { $ui.tbMaxRows.Text = [string]$s.MaxRows }
        if ($s.Price)       { $ui.tbPrice.Text = [string]$s.Price }
        if ($null -ne $s.Prefix) { $ui.tbPrefix.Text = [string]$s.Prefix }
        if ($s.SnapPrefix)  { $ui.tbSnapPrefix.Text = [string]$s.SnapPrefix }
        if ($s.TimeZone -and $ui.cbTz.Items.Contains($s.TimeZone)) { $ui.cbTz.SelectedItem = $s.TimeZone }
        if ($s.ExcelDetail) { $ui.cbDetail.SelectedItem = $s.ExcelDetail }
    } catch { }
}
Load-Settings

# credentials radio buttons
$ui.rbProfile.Add_Checked({ $ui.pnlKeys.IsEnabled = $false; $ui.tbProfile.IsEnabled = $true })
$ui.rbKeys.Add_Checked({ $ui.pnlKeys.IsEnabled = $true; $ui.tbProfile.IsEnabled = $false })
if ($ui.rbKeys.IsChecked) { $ui.pnlKeys.IsEnabled = $true; $ui.tbProfile.IsEnabled = $false }

# region -> endpoint
function Sync-Endpoint([string]$region) {
    $region = $region.Trim()
    if (-not $region) { return }
    $cur = $ui.tbEndpoint.Text.Trim()
    if ($cur -eq '' -or $cur -match '^https://s3\.[a-z0-9-]+\.wasabisys\.com/?$') { $ui.tbEndpoint.Text = "https://s3.$region.wasabisys.com" }
}
$ui.cbRegion.Add_SelectionChanged({ if ($ui.cbRegion.SelectedItem) { Sync-Endpoint ([string]$ui.cbRegion.SelectedItem) } })
$ui.cbRegion.Add_LostFocus({ Sync-Endpoint $ui.cbRegion.Text })

$ui.btnBrowse.Add_Click({
    $d = New-Object System.Windows.Forms.FolderBrowserDialog
    $d.Description = 'Choose the folder where the report will be saved'
    if (Test-Path $ui.tbOutDir.Text) { $d.SelectedPath = $ui.tbOutDir.Text }
    if ($d.ShowDialog() -eq 'OK') { $ui.tbOutDir.Text = $d.SelectedPath }
})
$ui.btnCopyLog.Add_Click({ try { [System.Windows.Clipboard]::SetText($ui.tbLog.Text) } catch { } })

# =====================================================================
#  Run state + progress bookkeeping
# =====================================================================
$script:proc = $null; $script:readers = @(); $script:running = $false; $script:cancelled = $false
$script:sw = $null; $script:phaseSw = $null; $script:phase = -1; $script:phaseFrac = 0
$script:reportPath = ''; $script:csvPath = ''; $script:failLines = New-Object System.Collections.ArrayList
$script:capture = 0; $script:unread = 0; $script:logBuf = New-Object System.Text.StringBuilder
$script:logFile = ''; $script:outDir = ''; $script:retTotal = 0; $script:errHint = ''

function Update-Overall {
    if ($script:phase -lt 0) { return }
    $pct = $phaseBase[$script:phase] + $phaseWeight[$script:phase] * $script:phaseFrac
    $pct = [math]::Min(100, [math]::Max(0, [math]::Round($pct)))
    $ui.pbOverall.Value = $pct
    $ui.tbPercent.Text = ('{0} %' -f [int]$pct)
}

function Enter-Phase([int]$n) {
    if ($n -eq $script:phase) { return }
    for ($i = 0; $i -lt $n; $i++) { Set-Step $i 'done' }
    Set-Step $n 'active'
    $script:phase = $n
    $script:phaseSw = [System.Diagnostics.Stopwatch]::StartNew()
    $script:phaseFrac = 0
    $ui.tbActivity.Text = $phaseTitles[$n]
    $ui.tbStepName.Text = ('Step {0} of 5: {1}' -f ($n + 1), $phaseNames[$n])
    $ui.tbStepInfo.Text = ''
    $ui.tbEta.Text = '--'; $ui.tbEtaSub.Text = ' '; $ui.tbSpeed.Text = '--'
    $ui.pbStep.IsIndeterminate = $true
    Update-Overall
}

function Update-Step([double]$done, [double]$total, [string]$unit) {
    $frac = 1.0
    if ($total -gt 0) { $frac = [math]::Min(1.0, $done / $total) }
    $ui.pbStep.IsIndeterminate = $false
    $ui.pbStep.Value = 100 * $frac
    $script:phaseFrac = $frac
    Update-Overall
    $ui.tbStepInfo.Text = ('{0:N0} / {1:N0} {2}  ({3:N0} %)' -f $done, $total, $unit, [math]::Floor(100 * $frac))
    $el = $script:phaseSw.Elapsed.TotalSeconds
    if ($done -gt 0 -and $el -ge 1 -and $done -lt $total) {
        $rate = $done / $el
        $rem = ($total - $done) / $rate
        $ui.tbEta.Text = Format-Dur $rem
        $ui.tbEtaSub.Text = 'ready about ' + (Get-Date).AddSeconds($rem).ToString('HH:mm')
        $ui.tbSpeed.Text = ('{0:N1} {1}/s' -f $rate, $unit)
    } elseif ($done -ge $total) {
        $ui.tbEta.Text = 'done'; $ui.tbEtaSub.Text = ' '
    }
}

function Add-Log([string]$line) { [void]$script:logBuf.AppendLine($line) }

function Process-Line([string]$line) {
    $line = $line -replace '\x1b\[[0-9;]*[A-Za-z]', ''
    if ($line.Trim() -eq '') { return }
    Add-Log $line

    if ($script:capture -gt 0) {
        if ($line -match '^\s+\S' -and $line -notmatch '^\s*\[') { [void]$script:failLines.Add($line.Trim()); $script:capture-- } else { $script:capture = 0 }
    }

    if ($line -match '^\s*\[(\d)/4\]') {
        Enter-Phase ([int]$Matches[1])
        if ($line -match 'Reading retention for (\d+) versions \((\d+) threads\)') {
            $script:retTotal = [int]$Matches[1]
            $ui.tbDetail.Text = ('{0:N0} versions to read using {1} parallel threads' -f $script:retTotal, $Matches[2])
            if ($script:retTotal -eq 0) { Update-Step 0 0 'versions' }
        }
    }
    elseif ($line -match '^\s*page (\d+): (\d+) versions, (\d+) delete markers') {
        $ui.tbVersions.Text = ('{0:N0}' -f [int]$Matches[2])
        $ui.tbVersionsSub.Text = ('+ {0:N0} delete markers' -f [int]$Matches[3])
        $ui.tbStepInfo.Text = ('page {0}' -f $Matches[1])
        $ui.tbDetail.Text = 'Listing the bucket - this takes longer for buckets with many versions'
    }
    elseif ($line -match '^\s*(\d+) / (\d+)\s+\|\s+([\d.,]+) versions/sec') {
        Update-Step ([double]$Matches[1]) ([double]$Matches[2]) 'versions'
    }
    elseif ($line -match '^\s*Resuming: (\d+) versions already') {
        $ui.tbDetail.Text = ('Resuming - {0:N0} versions were already read in the earlier run' -f [int]$Matches[1])
    }
    elseif ($line -match 'computing retention cohorts') {
        $ui.tbActivity.Text = 'Computing retention cohorts and totals'
        $ui.tbDetail.Text = $line.Trim()
    }
    elseif ($line -match "^\s*Writing sheet '(.+?)' \(([\d,.]+) rows\)") {
        $ui.tbActivity.Text = ("Writing sheet '{0}'" -f $Matches[1])
        $ui.tbDetail.Text = ('{0} rows - this can take several minutes for big buckets' -f $Matches[2])
    }
    elseif ($line -match '^\s*\[\s*(OK|FAIL|\.\.)\s*\]') {
        $ui.tbDetail.Text = $line.Trim()
        if ($Matches[1] -eq 'FAIL') { [void]$script:failLines.Add($line.Trim()); $script:capture = 3 }
    }
    elseif ($line -match '^Excel report : (.+?)\s{2,}\(') { $script:reportPath = $Matches[1].Trim() }
    elseif ($line -match '^Excel report : (.+)$')         { $script:reportPath = $Matches[1].Trim() }
    elseif ($line -match '^Detail CSV\s+: (.+)$')         { $script:csvPath = $Matches[1].Trim() }
    elseif ($line -match '^WARNING: (\d+) versions could not be read') { $script:errHint = ('{0:N0} versions could not be read (network/permission). Tick "Resume" and run again to retry only those.' -f [int]$Matches[1]) }
    elseif ($line -match '^WARNING: No versions found') { [void]$script:failLines.Add('No versions were found. Check bucket name, endpoint/region, credentials and prefix.') }
    elseif ($line -match '^ERROR:') { [void]$script:failLines.Add($line.Substring(6).Trim()) }
    elseif ($line -match '^WARNING:') { $ui.tbDetail.Text = $line.Trim() }
}

function Flush-Log {
    if ($script:logBuf.Length -eq 0) { return }
    $txt = $script:logBuf.ToString()
    [void]$script:logBuf.Clear()
    $ui.tbLog.AppendText($txt)
    if ($ui.tbLog.LineCount -gt 6000) {
        $lines = $ui.tbLog.Text -split "`r?`n"
        $ui.tbLog.Text = ($lines | Select-Object -Skip 1500) -join "`r`n"
    }
    $ui.tbLog.ScrollToEnd()
    if ($script:logFile) { try { [System.IO.File]::AppendAllText($script:logFile, $txt) } catch { } }
}

function Pump-Reader($r) {
    $n = 0
    while (-not $r.Done -and $n -lt 300) {
        if ($null -eq $r.Task) { $r.Task = $r.Reader.ReadLineAsync() }
        if (-not $r.Task.IsCompleted) { break }
        $line = $r.Task.Result
        $r.Task = $null
        if ($null -eq $line) { $r.Done = $true; break }
        if ($r.Tag) { $line = $r.Tag + $line }
        Process-Line $line
        $n++
    }
}

function Show-Banner([string]$kind, [string]$text, [bool]$haveFile) {
    switch ($kind) {
        'ok'   { $ui.bnr.BorderBrush = (New-Brush '#2E9E5B'); $ui.bnr.Background = (New-Brush '#EAF6EF') }
        'warn' { $ui.bnr.BorderBrush = (New-Brush '#E0A100'); $ui.bnr.Background = (New-Brush '#FFF6DD') }
        'fail' { $ui.bnr.BorderBrush = (New-Brush '#D64545'); $ui.bnr.Background = (New-Brush '#FCEBEB') }
    }
    $ui.tbBanner.Text = $text
    $ui.btnOpenReport.Visibility = $(if ($haveFile) { 'Visible' } else { 'Collapsed' })
    $ui.btnOpenFolder.Visibility = $(if ($script:outDir) { 'Visible' } else { 'Collapsed' })
    $ui.bnr.Visibility = 'Visible'
}

function Complete-Run([int]$exitCode) {
    $script:timer.Stop()
    Flush-Log
    $script:running = $false
    $el = Format-Clock $script:sw.Elapsed
    $ui.tbElapsed.Text = $el
    $ui.pbStep.IsIndeterminate = $false
    $ui.pnlSettings.IsEnabled = $true
    $ui.btnStart.IsEnabled = $true
    $ui.btnStop.IsEnabled = $false
    $haveFile = [bool]($script:reportPath -or $script:csvPath)

    if ($script:cancelled) {
        if ($script:phase -ge 0) { Set-Step $script:phase 'fail' }
        $ui.tbActivity.Text = 'Stopped'
        $ui.tbDetail.Text = 'Progress of the retention step is saved - tick "Resume" next time to continue where it stopped.'
        Show-Banner 'warn' ('Run stopped after ' + $el + '.') $false
    }
    elseif ($haveFile -and $exitCode -eq 0) {
        for ($i = 0; $i -lt 5; $i++) { Set-Step $i 'done' }
        $script:phase = 4; $script:phaseFrac = 1; Update-Overall
        $ui.pbOverall.Value = 100; $ui.tbPercent.Text = '100 %'; $ui.pbStep.Value = 100
        $ui.tbActivity.Text = 'Finished'
        $ui.tbEta.Text = 'done'; $ui.tbEtaSub.Text = ' '
        $kind = 'ok'
        if ($script:reportPath) { $msg = 'Report ready in ' + $el + ':  ' + $script:reportPath } else { $kind = 'warn'; $msg = 'The Excel report could not be created, CSV files were written instead (' + $el + '):  ' + $script:csvPath }
        if ($script:errHint) { $kind = 'warn'; $msg += "`n" + $script:errHint }
        $ui.tbDetail.Text = ''
        $script:openTarget = $(if ($script:reportPath) { $script:reportPath } else { $script:csvPath })
        Show-Banner $kind $msg $true
    }
    else {
        if ($script:phase -ge 0) { Set-Step $script:phase 'fail' }
        $ui.tbActivity.Text = 'The run did not finish'
        $reason = ''
        if ($script:failLines.Count -gt 0) { $reason = (($script:failLines | Select-Object -First 5) -join "`n") } else { $reason = 'See the live log below for details.' }
        $ui.tbDetail.Text = ''
        Show-Banner 'fail' ($reason) $false
    }
}

function Stop-Run {
    if (-not $script:running -or -not $script:proc) { return }
    $script:cancelled = $true
    try { Start-Process -FilePath 'taskkill.exe' -ArgumentList @('/PID', [string]$script:proc.Id, '/T', '/F') -WindowStyle Hidden -Wait } catch { }
}

$script:timer = New-Object System.Windows.Threading.DispatcherTimer
$script:timer.Interval = [TimeSpan]::FromMilliseconds(200)
$script:timer.Add_Tick({
    if (-not $script:running) { return }
    foreach ($r in $script:readers) { Pump-Reader $r }
    Flush-Log
    $ui.tbElapsed.Text = Format-Clock $script:sw.Elapsed
    $allDone = $true
    foreach ($r in $script:readers) { if (-not $r.Done) { $allDone = $false } }
    $exited = $false
    try { $exited = $script:proc.HasExited } catch { $exited = $true }
    if (($allDone -and $exited) -or ($exited -and $script:cancelled)) {
        $code = 1
        try { $code = $script:proc.ExitCode } catch { }
        Complete-Run $code
    }
})

# =====================================================================
#  Start
# =====================================================================
$wrapper = @'
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$global:wrrFail = $false
try {
    $engine = $env:WRR_ENGINE
    $p = $env:WRR_PARAMS | ConvertFrom-Json -AsHashtable
    if ($env:WRR_AK) { $p['AccessKey'] = $env:WRR_AK; $p['SecretKey'] = $env:WRR_SK }
    $env:WRR_AK = $null; $env:WRR_SK = $null; $env:WRR_PARAMS = $null
    & $engine @p *>&1 | ForEach-Object {
        if ($_ -is [System.Management.Automation.ProgressRecord]) { return }
        elseif ($_ -is [System.Management.Automation.WarningRecord]) { 'WARNING: ' + $_.Message }
        elseif ($_ -is [System.Management.Automation.ErrorRecord]) { $global:wrrFail = $true; 'ERROR: ' + $_.Exception.Message }
        elseif ($_ -is [System.Management.Automation.InformationRecord]) { $_.ToString() }
        else { [string]$_ }
    }
} catch {
    'ERROR: ' + $_.Exception.Message
    $global:wrrFail = $true
}
if ($global:wrrFail) { exit 1 } else { exit 0 }
'@

function Get-Inputs {
    $bucket = $ui.tbBucket.Text.Trim()
    if (-not $bucket) { $null = Show-Box 'Please enter the bucket name.' 'Warning'; $null = $ui.tbBucket.Focus(); return $null }
    $ep = $ui.tbEndpoint.Text.Trim()
    $u = $null
    if (-not [System.Uri]::TryCreate($ep, [System.UriKind]::Absolute, [ref]$u) -or $u.Scheme -notin @('https', 'http')) {
        $null = Show-Box "The endpoint is not a valid URL.`nExample: https://s3.eu-west-1.wasabisys.com" 'Warning'; $null = $ui.tbEndpoint.Focus(); return $null
    }
    $region = $ui.cbRegion.Text.Trim()
    if (-not $region) { $null = Show-Box 'Please choose or type the region (for example eu-west-1).' 'Warning'; return $null }
    $out = $ui.tbOutDir.Text.Trim()
    if (-not $out) { $null = Show-Box 'Please choose the folder where the report should be saved.' 'Warning'; return $null }

    $p = [ordered]@{ Bucket = $bucket; Endpoint = $ep; Region = $region; OutputDir = $out }
    foreach ($f in @(@('Threads', 'tbThreads', 1, 128), @('ChunkSize', 'tbChunk', 10, 100000), @('MaxRowsPerSheet', 'tbMaxRows', 1000, 1048575))) {
        $v = 0
        if (-not [int]::TryParse($ui[$f[1]].Text.Trim(), [ref]$v) -or $v -lt $f[2] -or $v -gt $f[3]) {
            $null = Show-Box ("'{0}' must be a whole number between {1} and {2}." -f $f[0], $f[2], $f[3]) 'Warning'; $null = $ui[$f[1]].Focus(); return $null
        }
        $p[$f[0]] = $v
    }
    $price = 0.0
    $pt = $ui.tbPrice.Text.Trim().Replace(',', '.')
    if (-not [double]::TryParse($pt, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$price) -or $price -lt 0) {
        $null = Show-Box 'The price per TB must be a number, for example 6.99.' 'Warning'; $null = $ui.tbPrice.Focus(); return $null
    }
    $p['PricePerTBMonth'] = $price
    $fd = 1
    if (-not [int]::TryParse($ui.tbFolderDepth.Text.Trim(), [ref]$fd) -or $fd -lt 1 -or $fd -gt 10) {
        $null = Show-Box 'Folder depth must be a whole number between 1 and 10.' 'Warning'; $null = $ui.tbFolderDepth.Focus(); return $null
    }
    $p['FolderDepth'] = $fd
    if ($ui.tbPrefix.Text.Trim()) { $p['Prefix'] = $ui.tbPrefix.Text.Trim() }
    if ($ui.cbTz.SelectedItem) { $p['TimeZoneId'] = [string]$ui.cbTz.SelectedItem }
    $p['ExcelDetail'] = [string]$ui.cbDetail.SelectedItem

    if ($ui.rbKeys.IsChecked) {
        if (-not $ui.tbAccess.Text.Trim() -or -not $ui.pbSecret.Password) { $null = Show-Box 'Please enter both the access key and the secret key.' 'Warning'; return $null }
    } else {
        if (-not $ui.tbProfile.Text.Trim()) { $null = Show-Box 'Please enter the AWS profile name.' 'Warning'; $null = $ui.tbProfile.Focus(); return $null }
        $p['Profile'] = $ui.tbProfile.Text.Trim()
    }
    if ($ui.cbNoCost.IsChecked) { $p['NoCostSheet'] = $true }
    if ($ui.cbAnon.IsChecked)   { $p['AnonymizeKeys'] = $true }
    if ($ui.cbCsv.IsChecked)    { $p['ExportCsv'] = $true }
    if ($ui.cbAuto.IsChecked)   { $p['AutoInstall'] = $true }
    if ($ui.cbResume.IsChecked) { $p['Resume'] = $true }
    return $p
}

function Start-Run {
    $pwsh = Ensure-Pwsh
    if (-not $pwsh) { return }
    $engine = $script:EnginePath
    if (-not $engine -or -not (Test-Path $engine)) { $null = Show-Box 'The engine script could not be found.' 'Error'; return }

    $p = Get-Inputs
    if (-not $p) { return }

    # checkpoint from an earlier run?
    if (-not $p.Contains('Resume')) {
        $ck = Join-Path $p['OutputDir'] ('wasabi_checkpoint_{0}.csv' -f $p['Bucket'])
        if (Test-Path $ck) {
            $fi = Get-Item $ck
            $q = ("A saved checkpoint from an earlier run was found:`n{0}`n(last written {1}, {2:N1} MB)`n`nYES = resume where it stopped (skips versions already read)`nNO = start fresh (the checkpoint is deleted)`nCANCEL = go back" -f $ck, $fi.LastWriteTime.ToString('yyyy-MM-dd HH:mm'), ($fi.Length / 1MB))
            $a = Show-Box $q 'Question' 'YesNoCancel'
            if ($a -eq 'Cancel') { return }
            if ($a -eq 'Yes') { $p['Resume'] = $true; $ui.cbResume.IsChecked = $true }
        }
    }

    Save-Settings

    $json = $p | ConvertTo-Json -Compress
    $enc = [Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes($wrapper))
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $pwsh
    $psi.Arguments = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -EncodedCommand ' + $enc
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.RedirectStandardInput = $true
    $psi.StandardOutputEncoding = [System.Text.Encoding]::UTF8
    $psi.StandardErrorEncoding = [System.Text.Encoding]::UTF8
    $psi.WorkingDirectory = Split-Path $engine -Parent
    $psi.EnvironmentVariables['WRR_ENGINE'] = $engine
    $psi.EnvironmentVariables['WRR_PARAMS'] = $json
    if ($ui.rbKeys.IsChecked) {
        $psi.EnvironmentVariables['WRR_AK'] = $ui.tbAccess.Text.Trim()
        $psi.EnvironmentVariables['WRR_SK'] = $ui.pbSecret.Password.Trim()
    }

    # reset UI + state
    $ui.tbLog.Clear(); [void]$script:logBuf.Clear()
    $ui.bnr.Visibility = 'Collapsed'
    $ui.tbVersions.Text = '--'; $ui.tbVersionsSub.Text = ' '
    $ui.pbOverall.Value = 0; $ui.tbPercent.Text = '0 %'; $ui.pbStep.Value = 0
    Reset-Steps
    $script:phase = -1; $script:phaseFrac = 0; $script:cancelled = $false; $script:retTotal = 0
    $script:reportPath = ''; $script:csvPath = ''; $script:errHint = ''; $script:capture = 0
    $script:failLines.Clear()
    $script:outDir = $p['OutputDir']
    $logDir = Join-Path $script:DataDir 'logs'
    New-Item -ItemType Directory -Path $logDir -Force | Out-Null
    $script:logFile = Join-Path $logDir ('run_{0}.log' -f (Get-Date -Format 'yyyyMMdd_HHmmss'))

    try {
        $script:proc = [System.Diagnostics.Process]::Start($psi)
        $script:proc.StandardInput.Close()
    } catch {
        $null = Show-Box ('Could not start PowerShell 7: ' + $_.Exception.Message) 'Error'
        return
    }
    $script:readers = @(
        @{ Reader = $script:proc.StandardOutput; Task = $null; Done = $false; Tag = '' },
        @{ Reader = $script:proc.StandardError;  Task = $null; Done = $false; Tag = 'ERROR: ' }
    )
    $script:running = $true
    $script:sw = [System.Diagnostics.Stopwatch]::StartNew()
    $ui.pnlSettings.IsEnabled = $false
    $ui.btnStart.IsEnabled = $false
    $ui.btnStop.IsEnabled = $true
    Enter-Phase 0
    $ui.tbDetail.Text = 'Starting ...'
    $script:timer.Start()
}

$ui.btnStart.Add_Click({ Start-Run })
$ui.btnStop.Add_Click({
    if ((Show-Box 'Stop the run now?  The progress of the retention step is kept so you can resume later.' 'Question' 'YesNo') -eq 'Yes') { Stop-Run }
})
$ui.btnOpenReport.Add_Click({ try { if ($script:openTarget) { Start-Process -FilePath $script:openTarget } } catch { $null = Show-Box $_.Exception.Message 'Warning' } })
$ui.btnOpenFolder.Add_Click({
    try {
        if ($script:openTarget -and (Test-Path $script:openTarget)) { Start-Process -FilePath 'explorer.exe' -ArgumentList ('/select,"{0}"' -f $script:openTarget) }
        elseif ($script:outDir) { Start-Process -FilePath 'explorer.exe' -ArgumentList ('"{0}"' -f $script:outDir) }
    } catch { }
})

$win.Add_Closing({
    param($s, $e)
    if ($script:running) {
        if ((Show-Box 'A run is still in progress. Stop it and close the program?' 'Question' 'YesNo') -ne 'Yes') { $e.Cancel = $true; return }
        Stop-Run
    }
    Save-Settings
})

# =====================================================================
#  Go
# =====================================================================
try {
    $script:openTarget = ''
    $script:EnginePath = Resolve-Engine
    if (-not $script:EnginePath) { $null = Show-Box 'The engine script (Get-WasabiRetentionReport...ps1) was not found, so the program cannot start.' 'Error'; return }
    $null = $win.ShowDialog()
} catch {
    $null = Show-Box ('Unexpected error: ' + $_.Exception.Message) 'Error'
}
