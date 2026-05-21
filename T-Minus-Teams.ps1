<#
.SYNOPSIS
    Pre-meeting walk-up sequence script for Microsoft Teams.
.DESCRIPTION
    Checks the local Outlook calendar for upcoming Teams meetings. If a meeting is found 
    within the look-ahead window, it checks if the user is marked as Out of Office. 
    If not, it waits until exactly the walk-up track starts, launches the Teams 
    pre-join lobby when it ends, and plays a walk-up track.
#>

# Force STA mode (required for WPF UI initialization)
if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    $scriptPath = $MyInvocation.MyCommand.Path
    if (-not $scriptPath) { $scriptPath = $PSCommandPath }
    if ($scriptPath) {
        $cmdArgs = "-NoProfile -ExecutionPolicy Bypass -STA -File `"$scriptPath`""
        Start-Process powershell.exe -ArgumentList $cmdArgs -WindowStyle Hidden -Wait
        exit
    }
}

# Bulletproof path resolution
$scriptDir = $PSScriptRoot
if (-not $scriptDir) { 
    $scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition 
}
if (-not $scriptDir) { 
    $scriptDir = "C:\Scripts" # Ultimate failsafe
}

$logPath = Join-Path -Path $scriptDir -ChildPath "T-Minus-Teams.log"
$lockPath = Join-Path -Path $scriptDir -ChildPath "T-Minus-Teams.lock"
$statePath = Join-Path -Path $scriptDir -ChildPath "T-Minus-Teams.state.json"

# Ensure the directory actually exists (fixes the DirectoryNotFoundException)
if (-not (Test-Path $scriptDir)) {
    New-Item -ItemType Directory -Path $scriptDir | Out-Null
}

# Simple logging function
Function Write-Log {
    Param ([string]$Message)
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logEntry = "[$timestamp] $Message"
    Add-Content -Path $logPath -Value $logEntry
    Write-Host $logEntry
}

Function Get-TriggerState {
    if (-not (Test-Path $statePath)) { return $null }
    try {
        Get-Content -LiteralPath $statePath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    } catch {
        return $null
    }
}

Function Test-AlreadyTriggered {
    Param (
        [string]$EntryId,
        [datetime]$MeetingStart
    )
    if (-not $EntryId) { return $false }
    $s = Get-TriggerState
    if (-not $s) { return $false }
    $startKey = $MeetingStart.ToUniversalTime().ToString("o", [System.Globalization.CultureInfo]::InvariantCulture)
    return ($s.EntryId -eq $EntryId -and $s.MeetingStartUtc -eq $startKey)
}

Function Save-TriggerState {
    Param (
        [string]$EntryId,
        [datetime]$MeetingStart
    )
    $payload = [ordered]@{
        EntryId         = $EntryId
        MeetingStartUtc = $MeetingStart.ToUniversalTime().ToString("o", [System.Globalization.CultureInfo]::InvariantCulture)
        TriggeredAtUtc  = (Get-Date).ToUniversalTime().ToString("o", [System.Globalization.CultureInfo]::InvariantCulture)
    }
    ($payload | ConvertTo-Json -Compress) | Set-Content -LiteralPath $statePath -Encoding UTF8
}

Function Get-WavDuration {
    Param ([string]$path)
    if (-not (Test-Path $path)) { return $null }
    $stream = New-Object System.IO.FileStream($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read)
    $reader = New-Object System.IO.BinaryReader($stream)
    try {
        $riff = [System.Text.Encoding]::ASCII.GetString($reader.ReadBytes(4))
        if ($riff -ne 'RIFF') { return $null }
        $reader.ReadUInt32() | Out-Null
        $wave = [System.Text.Encoding]::ASCII.GetString($reader.ReadBytes(4))
        if ($wave -ne 'WAVE') { return $null }
        $sampleRate = 0
        $byteRate = 0
        $dataSize = 0
        while ($stream.Position -lt $stream.Length) {
            $chunkIdBytes = $reader.ReadBytes(4)
            if ($chunkIdBytes.Length -lt 4) { break }
            $chunkId = [System.Text.Encoding]::ASCII.GetString($chunkIdBytes)
            $chunkSize = $reader.ReadUInt32()
            if ($chunkId -eq 'fmt ') {
                $audioFormat = $reader.ReadUInt16()
                $numChannels = $reader.ReadUInt16()
                $sampleRate = $reader.ReadUInt32()
                $byteRate = $reader.ReadUInt32()
                $blockAlign = $reader.ReadUInt16()
                $bitsPerSample = $reader.ReadUInt16()
                $remaining = $chunkSize - 16
                if ($remaining -gt 0) { $reader.ReadBytes($remaining) | Out-Null }
            } elseif ($chunkId -eq 'data') {
                $dataSize = $chunkSize
                break
            } else {
                $skipSize = $chunkSize
                if ($skipSize % 2 -eq 1) { $skipSize++ }
                if ($stream.Position + $skipSize -le $stream.Length) {
                    $stream.Position += $skipSize
                } else {
                    break
                }
            }
        }
        if ($byteRate -gt 0 -and $dataSize -gt 0) {
            return [TimeSpan]::FromSeconds($dataSize / $byteRate)
        }
    } finally {
        $reader.Close()
        $stream.Close()
    }
    return $null
}

$lockStream = $null
try {
    try {
        $lockStream = [System.IO.File]::Open(
            $lockPath,
            [System.IO.FileMode]::OpenOrCreate,
            [System.IO.FileAccess]::ReadWrite,
            [System.IO.FileShare]::None
        )
    } catch {
        Write-Log "Another instance is running (lock in use). Exiting to avoid overlapping runs."
        exit 0
    }

    Write-Log "--- Starting Hype Check ---"

    # Dynamic audio detection
    $wavFiles = Get-ChildItem -Path $scriptDir -Filter "*.wav"
    $audioPath = $null
    $audioDurationSec = 0
    if ($wavFiles) {
        $audioPath = $wavFiles[0].FullName
        Write-Log "Detected audio file: $audioPath"
        $detectedDuration = Get-WavDuration -path $audioPath
        if ($detectedDuration) {
            $audioDurationSec = $detectedDuration.TotalSeconds
            Write-Log "Detected audio duration: $audioDurationSec seconds"
        } else {
            $audioDurationSec = 60
            Write-Log "Could not parse WAV duration. Defaulting to 60 seconds."
        }
    } else {
        Write-Log "No audio track (.wav) found in $scriptDir."
    }

# Hook into Outlook
try {
    $outlook = New-Object -ComObject Outlook.Application
    $namespace = $outlook.GetNamespace("MAPI")
    $calendar = $namespace.GetDefaultFolder(9)
    $items = $calendar.Items
    
    # CRITICAL: You must sort by Start date BEFORE enabling IncludeRecurrences
    $items.Sort("[Start]")
    $items.IncludeRecurrences = $true
} catch {
    Write-Log "ERROR: Failed to hook into Outlook COM object. Exiting."
    exit
}

# Look ahead 15 minutes to catch the next immediate meeting
$now = Get-Date
$lookAhead = $now.AddMinutes(15)

# Format dates exactly how the Outlook COM object expects them
$strNow = $now.ToString("MM/dd/yyyy hh:mm tt")
$strLookAhead = $lookAhead.ToString("MM/dd/yyyy hh:mm tt")

$filter = "[Start] >= '$strNow' AND [Start] <= '$strLookAhead'"
Write-Log "Scanning calendar with filter: $filter"

$upcomingMeetings = $items.Restrict($filter)

$targetMeeting = $null
$teamsUrl = $null

# Find the next Teams meeting and extract the join link
foreach ($meeting in $upcomingMeetings) {
    if ($meeting.Body -match "(https://teams\.microsoft\.com/l/meetup-join/[^\s`"<>]+)") {
        $targetMeeting = $meeting
        $teamsUrl = $Matches[1]
        break
    }
}

if ($targetMeeting) {
    $meetingStart = [datetime]$targetMeeting.Start
    Write-Log "Found Teams meeting: '$($targetMeeting.Subject)' starting at $meetingStart"
    
    # --- Out of Office Check ---
    $isOof = $false
    
    # Format the meeting start time exactly how the COM object expects it
    $strMeetingStart = $meetingStart.ToString("MM/dd/yyyy hh:mm tt")
    
    # Look for any calendar items that overlap with this meeting's start time
    $oofFilter = "[Start] <= '$strMeetingStart' AND [End] >= '$strMeetingStart'"
    Write-Log "Checking for OOO with filter: $oofFilter"
    
    $overlappingItems = $items.Restrict($oofFilter)
    
    foreach ($item in $overlappingItems) {
        # 3 is the internal property value for "Out of Office"
        if ($item.BusyStatus -eq 3) { 
            $isOof = $true
            Write-Log "Detected an Out of Office block ('$($item.Subject)') covering this meeting time."
            break
        }
    }

    if ($isOof) {
        Write-Log "Skipping sequence because you are marked as Out of Office."
    } else {
        # Calculate exactly the audio duration before start time
        $hypeTime = $meetingStart.AddSeconds(-$audioDurationSec)
        
        # Wait until the exact hype time
        $timeToWait = New-TimeSpan -Start (Get-Date) -End $hypeTime
        
        if ($timeToWait.TotalSeconds -gt 0) {
            Write-Log "Waiting $($timeToWait.TotalSeconds) seconds until hype time ($hypeTime)..."
            Start-Sleep -Seconds $timeToWait.TotalSeconds
        }

        $entryId = [string]$targetMeeting.EntryID
        if (Test-AlreadyTriggered -EntryId $entryId -MeetingStart $meetingStart) {
            Write-Log "Sequence already ran for this meeting (state file). Skipping duplicate trigger."
        } else {
            Write-Log "Initiating Sequence! Displaying interactive flyout."
            Save-TriggerState -EntryId $entryId -MeetingStart $meetingStart
            
            $actionResult = "Join" # Default action if no UI is shown or no audio path
            
            if ($audioPath -and (Test-Path -LiteralPath $audioPath)) {
                try {
                    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
                    
                    $xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="T-Minus Teams" Height="140" Width="360"
        WindowStyle="None" AllowsTransparency="True" Background="Transparent"
        ShowInTaskbar="False" Topmost="True" ResizeMode="NoResize">
    <Border Background="#1E1E1E" BorderBrush="#333333" BorderThickness="1" CornerRadius="12">
        <Border.Effect>
            <DropShadowEffect BlurRadius="15" Direction="270" RenderingBias="Quality" ShadowDepth="3" Opacity="0.5"/>
        </Border.Effect>
        <Grid Margin="16">
            <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="*"/>
            </Grid.RowDefinitions>
            
            <TextBlock Grid.Row="0" Text="UPCOMING TEAMS MEETING" Foreground="#464EB8" FontSize="10" FontWeight="Bold"/>
            
            <StackPanel Grid.Row="1" Margin="0,6,0,12">
                <TextBlock Name="txtSubject" Text="Meeting" Foreground="#FFFFFF" FontSize="15" FontWeight="SemiBold" TextTrimming="CharacterEllipsis"/>
                <TextBlock Name="txtTimer" Text="Hype track playing..." Foreground="#999999" FontSize="11" Margin="0,2,0,0"/>
            </StackPanel>
            
            <Grid Grid.Row="2" VerticalAlignment="Bottom">
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                
                <ProgressBar Name="progressAudio" Height="4" Background="#2D2D2D" Foreground="#464EB8" Minimum="0" Maximum="100" Value="100" VerticalAlignment="Center" Margin="0,0,16,0" BorderThickness="0"/>
                
                <StackPanel Grid.Column="1" Orientation="Horizontal">
                    <Button Name="btnDismiss" Content="Dismiss" Width="68" Height="26" Margin="0,0,8,0" Background="#2B2B2B" Foreground="#CCCCCC" BorderBrush="#3A3A3A" Focusable="False">
                        <Button.Resources>
                            <Style TargetType="Border">
                                <Setter Property="CornerRadius" Value="4"/>
                            </Style>
                        </Button.Resources>
                    </Button>
                    <Button Name="btnJoin" Content="Join Now" Width="76" Height="26" Background="#464EB8" Foreground="#FFFFFF" BorderBrush="Transparent" FontWeight="SemiBold" Focusable="False">
                        <Button.Resources>
                            <Style TargetType="Border">
                                <Setter Property="CornerRadius" Value="4"/>
                            </Style>
                        </Button.Resources>
                    </Button>
                </StackPanel>
            </Grid>
        </Grid>
    </Border>
</Window>
"@

                    $reader = New-Object System.Xml.XmlNodeReader ([xml]$xaml)
                    $window = [Windows.Markup.XamlReader]::Load($reader)

                    $txtSubject = $window.FindName("txtSubject")
                    $txtTimer = $window.FindName("txtTimer")
                    $progressAudio = $window.FindName("progressAudio")
                    $btnDismiss = $window.FindName("btnDismiss")
                    $btnJoin = $window.FindName("btnJoin")

                    $txtSubject.Text = $targetMeeting.Subject
                    $script:actionResult = "Timeout"

                    $player = New-Object System.Media.SoundPlayer $audioPath
                    
                    $totalDurationMs = $audioDurationSec * 1000
                    $script:elapsed = 0

                    $timer = New-Object System.Windows.Threading.DispatcherTimer
                    $timer.Interval = [TimeSpan]::FromMilliseconds(100)

                    $timer.Add_Tick({
                        $script:elapsed += 100
                        $remainingMs = $totalDurationMs - $script:elapsed
                        if ($remainingMs -le 0) {
                            $timer.Stop()
                            $window.Close()
                        } else {
                            $remainingSec = [Math]::Ceiling($remainingMs / 1000)
                            $txtTimer.Text = "Hype track playing... ${remainingSec}s remaining"
                            $progressAudio.Value = ($remainingMs / $totalDurationMs) * 100
                        }
                    })

                    $btnDismiss.Add_Click({
                        $script:actionResult = "Dismiss"
                        $window.Close()
                    })

                    $btnJoin.Add_Click({
                        $script:actionResult = "Join"
                        $window.Close()
                    })

                    $window.Add_Closing({
                        $player.Stop()
                        $timer.Stop()
                    })

                    $window.Add_Loaded({
                        $player.Play()
                        $timer.Start()
                    })

                    # Position bottom right
                    $screen = [System.Windows.SystemParameters]
                    $workArea = $screen::WorkArea
                    $window.Left = $workArea.Right - $window.Width - 20
                    $window.Top = $workArea.Bottom - $window.Height - 20

                    $window.ShowDialog() | Out-Null
                    $actionResult = $script:actionResult
                } catch {
                    Write-Log "ERROR displaying WPF UI: $_"
                    Write-Log "Fallback: Playing audio synchronously."
                    $player = New-Object System.Media.SoundPlayer $audioPath
                    $player.PlaySync()
                    $actionResult = "Join"
                }
            } else {
                Write-Log "No audio track to play."
                $actionResult = "Join"
            }

            if ($actionResult -eq "Join" -or $actionResult -eq "Timeout") {
                Write-Log "Action: $actionResult. Opening Teams lobby."
                Start-Process $teamsUrl
            } else {
                Write-Log "Action: Dismiss. Audio stopped, Teams lobby launch cancelled."
            }
        }
    }
} else {
    Write-Log "No upcoming Teams meetings found in the next 15 minutes."
}

# COM Object Cleanup
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($calendar) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($namespace) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($outlook) | Out-Null
[System.GC]::Collect()
[System.GC]::WaitForPendingFinalizers()

Write-Log "--- Check Complete ---"

} finally {
    if ($null -ne $lockStream) {
        $lockStream.Dispose()
    }
}
