# T-Minus-Teams

A script package that runs silently in the background, automatically finds your next Microsoft Teams meeting, launches the pre-join lobby, and plays your walk-up track so it ends exactly when the meeting starts.

## Features
* **Completely Invisible Execution:** Utilizes a lightweight VBScript wrapper (`launcher.vbs`) to execute the PowerShell script completely hidden, preventing the annoying CMD window flash every 10 minutes.
* **Smart PTO Detection:** Checks your local Outlook calendar for `Out of Office` blocks (BusyStatus = 3) and automatically suspends the hype sequence so your PC doesn't blast music in an empty room while you're on vacation.
* **Dynamic WAV Discovery & Timing:** Place any `.wav` audio file in the folder. The script automatically scans the directory for audio and parses the file's binary header to calculate the duration dynamically, adjusting the start time so the audio ends precisely when your meeting begins.
* **Interactive Control Flyout:** Displays a modern Windows 11-style notification card near the system tray during playback, complete with a countdown timer and progress bar.
  * **Join Now:** Instantly skips the countdown, stops the music, and opens the Teams lobby.
  * **Dismiss:** Instantly cancels the meeting join and silences the playback.
* **Auto-Launch Lobby:** Extracts the hidden Teams URL from the calendar invite and drops you directly into the camera/audio pre-join screen.

## How It Works
1. Windows Task Scheduler triggers `wscript.exe` to run `launcher.vbs` invisibly.
2. The wrapper launches `T-Minus-Teams.ps1` in Single Threaded Apartment (`-STA`) mode.
3. The script hooks into the local Outlook desktop client via COM objects and scans the calendar for any meetings starting in the next 15 minutes (with recurrence expansion).
4. Verifies you aren't currently marked as Out of Office.
5. Scans the local folder for a `.wav` file, reads its binary header to determine its exact length, and extracts the Teams `meetup-join` URL.
6. Pauses execution until the exact start time of the walk-up track (T-minus audio duration).
7. Launches the interactive countdown flyout and starts playing the track in the background.
8. Automatically launches the Teams pre-join lobby when the countdown reaches zero.

## Prerequisites
* Windows OS.
* Outlook Desktop Client (must be authenticated and running/syncing).
* A `.wav` audio file (any length, any filename) placed in the script directory.

## Setup & Configuration

### 1. File Placement
1. Clone or download this repository to a permanent location (e.g., `C:\Scripts\T-Minus-Teams\`).
2. Place any `.wav` file you want to use as your hype track in the exact same directory as the scripts. Ensure `launcher.vbs`, `install.ps1`, and `T-Minus-Teams.ps1` are all present.

### 2. Automated Setup
This repository includes an installer script that will automatically configure the Windows Task Scheduler job for your specific user profile. 

1. Navigate to the folder where you saved the files.
2. Right-click **`install.ps1`** and select **Run with PowerShell**. 
3. Accept the UAC prompt (the script requires Administrator privileges to register the Scheduled Task and configure the battery/execution policies).
4. The script will automatically build the task to run every 10 minutes entirely in the background.

*Note: If you ever move the folder to a new location, simply run `install.ps1` again to update the Scheduled Task path.*
