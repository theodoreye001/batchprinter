param(
    [string]$PrinterName,
    [string[]]$Files,
    [int]$DelaySeconds = 4,
    [switch]$ArchivePrinted,
    [switch]$DryRun,
    [switch]$NoPrompt
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

function Restart-InWindowsPowerShell {
    if ($PSVersionTable.PSEdition -eq 'Desktop') {
        return
    }

    $windowsPowerShell = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    if (-not (Test-Path -LiteralPath $windowsPowerShell)) {
        throw 'powershell.exe was not found.'
    }

    $argumentList = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $PSCommandPath)

    if ($PrinterName) {
        $argumentList += '-PrinterName'
        $argumentList += $PrinterName
    }

    foreach ($file in $Files) {
        $argumentList += '-Files'
        $argumentList += $file
    }

    if ($DelaySeconds -ne 4) {
        $argumentList += '-DelaySeconds'
        $argumentList += $DelaySeconds.ToString()
    }

    if ($ArchivePrinted) {
        $argumentList += '-ArchivePrinted'
    }

    if ($DryRun) {
        $argumentList += '-DryRun'
    }

    if ($NoPrompt) {
        $argumentList += '-NoPrompt'
    }

    $relaunch = Start-Process -FilePath $windowsPowerShell -ArgumentList $argumentList -Wait -PassThru
    exit $relaunch.ExitCode
}

function Add-WindowsFormsAssemblies {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
}

function Get-InstalledPrinterNames {
    Add-Type -AssemblyName System.Drawing
    $printerNames = New-Object System.Collections.Generic.List[string]
    foreach ($installedPrinter in [System.Drawing.Printing.PrinterSettings]::InstalledPrinters) {
        [void]$printerNames.Add([string]$installedPrinter)
    }

    return @($printerNames)
}

function Get-DefaultPrinterName {
    try {
        $deviceValue = (Get-ItemProperty 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Windows' -Name Device).Device
        if ([string]::IsNullOrWhiteSpace($deviceValue)) {
            return $null
        }

        return ($deviceValue -split ',')[0].Trim()
    }
    catch {
        return $null
    }
}

function Set-DefaultPrinterName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    (New-Object -ComObject WScript.Network).SetDefaultPrinter($Name)
}

function Resolve-InputFiles {
    param(
        [string[]]$SelectedFiles
    )

    $resolvedFiles = New-Object System.Collections.Generic.List[string]
    foreach ($selectedFile in $SelectedFiles) {
        if ([string]::IsNullOrWhiteSpace($selectedFile)) {
            continue
        }

        $resolvedPath = Resolve-Path -LiteralPath $selectedFile -ErrorAction Stop
        [void]$resolvedFiles.Add($resolvedPath.ProviderPath)
    }

    return @($resolvedFiles)
}

function Start-PrintJob {
    param(
        [Parameter(Mandatory = $true)]
        [string]$FilePath
    )

    $process = Start-Process -FilePath $FilePath -Verb Print -PassThru
    if ($null -eq $process) {
        return
    }

    Start-Sleep -Seconds 2
    if (-not $process.HasExited) {
        $process.CloseMainWindow() | Out-Null
        Start-Sleep -Milliseconds 500
        if (-not $process.HasExited) {
            Stop-Process -Id $process.Id -Force -ErrorAction SilentlyContinue
        }
    }
}

function Move-FilesToArchive {
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$FilePaths
    )

    $baseDirectory = Split-Path -Path $FilePaths[0] -Parent
    $archiveDirectory = Join-Path $baseDirectory 'Printed Archive'

    if (-not (Test-Path -LiteralPath $archiveDirectory)) {
        [void](New-Item -ItemType Directory -Path $archiveDirectory)
    }

    foreach ($filePath in $FilePaths) {
        Move-Item -LiteralPath $filePath -Destination $archiveDirectory -Force
    }

    Invoke-Item -LiteralPath $archiveDirectory
    return $archiveDirectory
}

function Get-LogPath {
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$FilePaths
    )

    $logDirectory = Split-Path -Path $FilePaths[0] -Parent
    return (Join-Path $logDirectory 'PS-BatchPrinting-Log.txt')
}

function Write-WorkflowHeader {
    param(
        [Parameter(Mandatory = $true)]
        [string]$PrinterName
    )

    return @(
        ('Start time: {0}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))
        ('Default printer: {0}' -f $PrinterName)
    )
}

function Invoke-BatchPrint {
    param(
        [Parameter(Mandatory = $true)]
        [string]$PrinterName,

        [Parameter(Mandatory = $true)]
        [string[]]$Files,

        [Parameter(Mandatory = $true)]
        [int]$DelaySeconds,

        [Parameter(Mandatory = $true)]
        [bool]$ArchivePrinted,

        [Parameter(Mandatory = $true)]
        [bool]$DryRun,

        [Parameter(Mandatory = $true)]
        [scriptblock]$ProgressCallback
    )

    $resolvedFiles = @(Resolve-InputFiles -SelectedFiles $Files)
    if ($resolvedFiles.Count -eq 0) {
        throw 'No files were selected.'
    }

    $availablePrinters = @(Get-InstalledPrinterNames)
    if ($availablePrinters -notcontains $PrinterName) {
        throw ("Printer was not found: {0}" -f $PrinterName)
    }

    $originalDefaultPrinter = Get-DefaultPrinterName
    $defaultPrinterChanged = $false
    $transcriptStarted = $false
    $logPath = Get-LogPath -FilePaths $resolvedFiles
    $archivePath = $null

    try {
        if ($originalDefaultPrinter -ne $PrinterName) {
            Set-DefaultPrinterName -Name $PrinterName
            $defaultPrinterChanged = $true
        }

        Start-Transcript -Path $logPath -Append | Out-Null
        $transcriptStarted = $true

        foreach ($headerLine in (Write-WorkflowHeader -PrinterName $PrinterName)) {
            & $ProgressCallback ([pscustomobject]@{
                    Type    = 'Log'
                    Message = $headerLine
                    Percent = 0
                    Current = ''
                    Index   = 0
                    Total   = $resolvedFiles.Count
                })
        }

        for ($index = 0; $index -lt $resolvedFiles.Count; $index++) {
            $resolvedFile = $resolvedFiles[$index]
            $percent = [int](($index / [double]$resolvedFiles.Count) * 100)
            & $ProgressCallback ([pscustomobject]@{
                    Type    = 'BeforeFile'
                    Message = ('Processing {0}' -f $resolvedFile)
                    Percent = $percent
                    Current = $resolvedFile
                    Index   = ($index + 1)
                    Total   = $resolvedFiles.Count
                })

            if ($DryRun) {
                $message = ('[DryRun] {0}' -f $resolvedFile)
            }
            else {
                Start-PrintJob -FilePath $resolvedFile
                Start-Sleep -Seconds $DelaySeconds
                $message = ('Printed {0}' -f $resolvedFile)
            }

            & $ProgressCallback ([pscustomobject]@{
                    Type    = 'AfterFile'
                    Message = $message
                    Percent = [int]((($index + 1) / [double]$resolvedFiles.Count) * 100)
                    Current = $resolvedFile
                    Index   = ($index + 1)
                    Total   = $resolvedFiles.Count
                })
        }

        if ($ArchivePrinted -and -not $DryRun) {
            $archivePath = Move-FilesToArchive -FilePaths $resolvedFiles
            $archiveMessage = ('Archived files to {0}' -f $archivePath)
            & $ProgressCallback ([pscustomobject]@{
                    Type    = 'Archive'
                    Message = $archiveMessage
                    Percent = 100
                    Current = ''
                    Index   = $resolvedFiles.Count
                    Total   = $resolvedFiles.Count
                })
        }

        return [pscustomobject]@{
            LogPath        = $logPath
            FileCount      = $resolvedFiles.Count
            ArchivePath    = $archivePath
            OriginalPrinter = $originalDefaultPrinter
        }
    }
    finally {
        if ($defaultPrinterChanged -and $originalDefaultPrinter) {
            try {
                Set-DefaultPrinterName -Name $originalDefaultPrinter
            }
            catch {
                & $ProgressCallback ([pscustomobject]@{
                        Type    = 'Warning'
                        Message = ('Failed to restore the original default printer: {0}' -f $_.Exception.Message)
                        Percent = 100
                        Current = ''
                        Index   = 0
                        Total   = $resolvedFiles.Count
                    })
            }
        }

        if ($transcriptStarted) {
            try {
                Stop-Transcript | Out-Null
            }
            catch {
            }
        }
    }
}

function Show-ErrorDialog {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message
    )

    [System.Windows.Forms.MessageBox]::Show(
        $Message,
        'PS Batch Printing',
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    ) | Out-Null
}

function Show-InfoDialog {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message
    )

    [System.Windows.Forms.MessageBox]::Show(
        $Message,
        'PS Batch Printing',
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    ) | Out-Null
}

function Show-MainForm {
    param(
        [string]$InitialPrinterName,
        [string[]]$InitialFiles,
        [int]$InitialDelaySeconds,
        [bool]$InitialArchivePrinted,
        [bool]$InitialDryRun
    )

    Add-WindowsFormsAssemblies
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $availablePrinters = @(Get-InstalledPrinterNames)
    if ($availablePrinters.Count -eq 0) {
        throw 'No installed printers were found.'
    }

    $defaultPrinter = Get-DefaultPrinterName
    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'PS Batch Printing'
    $form.StartPosition = 'CenterScreen'
    $form.Size = New-Object System.Drawing.Size(920, 700)
    $form.MinimumSize = New-Object System.Drawing.Size(920, 700)

    $titleLabel = New-Object System.Windows.Forms.Label
    $titleLabel.Location = New-Object System.Drawing.Point(20, 18)
    $titleLabel.Size = New-Object System.Drawing.Size(840, 24)
    $titleLabel.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
    $titleLabel.Text = 'Batch Printing Tool'
    $form.Controls.Add($titleLabel)

    $printerLabel = New-Object System.Windows.Forms.Label
    $printerLabel.Location = New-Object System.Drawing.Point(20, 58)
    $printerLabel.Size = New-Object System.Drawing.Size(110, 20)
    $printerLabel.Text = 'Printer'
    $form.Controls.Add($printerLabel)

    $printerComboBox = New-Object System.Windows.Forms.ComboBox
    $printerComboBox.Location = New-Object System.Drawing.Point(20, 82)
    $printerComboBox.Size = New-Object System.Drawing.Size(520, 28)
    $printerComboBox.DropDownStyle = 'DropDownList'
    [void]$printerComboBox.Items.AddRange($availablePrinters)
    $form.Controls.Add($printerComboBox)

    $refreshPrintersButton = New-Object System.Windows.Forms.Button
    $refreshPrintersButton.Location = New-Object System.Drawing.Point(555, 80)
    $refreshPrintersButton.Size = New-Object System.Drawing.Size(120, 30)
    $refreshPrintersButton.Text = 'Refresh Printers'
    $form.Controls.Add($refreshPrintersButton)

    $delayLabel = New-Object System.Windows.Forms.Label
    $delayLabel.Location = New-Object System.Drawing.Point(700, 58)
    $delayLabel.Size = New-Object System.Drawing.Size(150, 20)
    $delayLabel.Text = 'Delay Seconds'
    $form.Controls.Add($delayLabel)

    $delayNumeric = New-Object System.Windows.Forms.NumericUpDown
    $delayNumeric.Location = New-Object System.Drawing.Point(700, 82)
    $delayNumeric.Size = New-Object System.Drawing.Size(120, 28)
    $delayNumeric.Minimum = 1
    $delayNumeric.Maximum = 60
    $delayNumeric.Value = $InitialDelaySeconds
    $form.Controls.Add($delayNumeric)

    $optionsPanel = New-Object System.Windows.Forms.Panel
    $optionsPanel.Location = New-Object System.Drawing.Point(20, 125)
    $optionsPanel.Size = New-Object System.Drawing.Size(860, 35)
    $form.Controls.Add($optionsPanel)

    $archiveCheckBox = New-Object System.Windows.Forms.CheckBox
    $archiveCheckBox.Location = New-Object System.Drawing.Point(0, 6)
    $archiveCheckBox.Size = New-Object System.Drawing.Size(250, 24)
    $archiveCheckBox.Text = 'Archive printed files'
    $archiveCheckBox.Checked = $InitialArchivePrinted
    $optionsPanel.Controls.Add($archiveCheckBox)

    $dryRunCheckBox = New-Object System.Windows.Forms.CheckBox
    $dryRunCheckBox.Location = New-Object System.Drawing.Point(260, 6)
    $dryRunCheckBox.Size = New-Object System.Drawing.Size(180, 24)
    $dryRunCheckBox.Text = 'Dry run only'
    $dryRunCheckBox.Checked = $InitialDryRun
    $optionsPanel.Controls.Add($dryRunCheckBox)

    $fileLabel = New-Object System.Windows.Forms.Label
    $fileLabel.Location = New-Object System.Drawing.Point(20, 175)
    $fileLabel.Size = New-Object System.Drawing.Size(300, 20)
    $fileLabel.Text = 'Files'
    $form.Controls.Add($fileLabel)

    $fileListBox = New-Object System.Windows.Forms.ListBox
    $fileListBox.Location = New-Object System.Drawing.Point(20, 200)
    $fileListBox.Size = New-Object System.Drawing.Size(860, 220)
    $fileListBox.SelectionMode = 'MultiExtended'
    $fileListBox.HorizontalScrollbar = $true
    $form.Controls.Add($fileListBox)

    $addFilesButton = New-Object System.Windows.Forms.Button
    $addFilesButton.Location = New-Object System.Drawing.Point(20, 435)
    $addFilesButton.Size = New-Object System.Drawing.Size(120, 32)
    $addFilesButton.Text = 'Add Files'
    $form.Controls.Add($addFilesButton)

    $removeFilesButton = New-Object System.Windows.Forms.Button
    $removeFilesButton.Location = New-Object System.Drawing.Point(155, 435)
    $removeFilesButton.Size = New-Object System.Drawing.Size(140, 32)
    $removeFilesButton.Text = 'Remove Selected'
    $form.Controls.Add($removeFilesButton)

    $clearFilesButton = New-Object System.Windows.Forms.Button
    $clearFilesButton.Location = New-Object System.Drawing.Point(310, 435)
    $clearFilesButton.Size = New-Object System.Drawing.Size(120, 32)
    $clearFilesButton.Text = 'Clear List'
    $form.Controls.Add($clearFilesButton)

    $startButton = New-Object System.Windows.Forms.Button
    $startButton.Location = New-Object System.Drawing.Point(740, 435)
    $startButton.Size = New-Object System.Drawing.Size(140, 32)
    $startButton.Text = 'Start Printing'
    $form.Controls.Add($startButton)

    $progressBar = New-Object System.Windows.Forms.ProgressBar
    $progressBar.Location = New-Object System.Drawing.Point(20, 490)
    $progressBar.Size = New-Object System.Drawing.Size(860, 24)
    $progressBar.Minimum = 0
    $progressBar.Maximum = 100
    $form.Controls.Add($progressBar)

    $statusLabel = New-Object System.Windows.Forms.Label
    $statusLabel.Location = New-Object System.Drawing.Point(20, 525)
    $statusLabel.Size = New-Object System.Drawing.Size(860, 20)
    $statusLabel.Text = 'Ready.'
    $form.Controls.Add($statusLabel)

    $logTextBox = New-Object System.Windows.Forms.TextBox
    $logTextBox.Location = New-Object System.Drawing.Point(20, 552)
    $logTextBox.Size = New-Object System.Drawing.Size(860, 90)
    $logTextBox.Multiline = $true
    $logTextBox.ReadOnly = $true
    $logTextBox.ScrollBars = 'Vertical'
    $logTextBox.Font = New-Object System.Drawing.Font('Consolas', 9)
    $form.Controls.Add($logTextBox)

    $fileDialog = New-Object System.Windows.Forms.OpenFileDialog
    $fileDialog.Multiselect = $true
    $fileDialog.Filter = 'Printable files|*.pdf;*.doc;*.docx;*.xls;*.xlsx;*.ppt;*.pptx;*.csv;*.txt|All files|*.*'
    $fileDialog.Title = 'Select files to print'

    $worker = New-Object System.ComponentModel.BackgroundWorker
    $worker.WorkerReportsProgress = $true
    $worker.WorkerSupportsCancellation = $false

    $script:uiState = [hashtable]::Synchronized(@{
            IsRunning = $false
        })

    $appendLog = {
        param([string]$Message)
        $timestamped = ('[{0}] {1}' -f (Get-Date -Format 'HH:mm:ss'), $Message)
        if ([string]::IsNullOrWhiteSpace($logTextBox.Text)) {
            $logTextBox.Text = $timestamped
        }
        else {
            $logTextBox.AppendText([Environment]::NewLine + $timestamped)
        }
    }

    $setUiEnabled = {
        param([bool]$IsEnabled)
        $printerComboBox.Enabled = $IsEnabled
        $refreshPrintersButton.Enabled = $IsEnabled
        $delayNumeric.Enabled = $IsEnabled
        $archiveCheckBox.Enabled = $IsEnabled
        $dryRunCheckBox.Enabled = $IsEnabled
        $addFilesButton.Enabled = $IsEnabled
        $removeFilesButton.Enabled = $IsEnabled
        $clearFilesButton.Enabled = $IsEnabled
    }

    $updateStartButton = {
        $hasPrinter = -not [string]::IsNullOrWhiteSpace([string]$printerComboBox.SelectedItem)
        $hasFiles = $fileListBox.Items.Count -gt 0
        $startButton.Enabled = (-not $script:uiState.IsRunning) -and $hasPrinter -and $hasFiles
    }

    $refreshPrinters = {
        $currentSelection = [string]$printerComboBox.SelectedItem
        $printerComboBox.Items.Clear()
        $freshPrinters = @(Get-InstalledPrinterNames)
        [void]$printerComboBox.Items.AddRange($freshPrinters)

        if ($freshPrinters.Count -eq 0) {
            $statusLabel.Text = 'No printers found.'
            & $updateStartButton
            return
        }

        if ($currentSelection -and ($freshPrinters -contains $currentSelection)) {
            $printerComboBox.SelectedItem = $currentSelection
        }
        elseif ($InitialPrinterName -and ($freshPrinters -contains $InitialPrinterName)) {
            $printerComboBox.SelectedItem = $InitialPrinterName
        }
        elseif ($defaultPrinter -and ($freshPrinters -contains $defaultPrinter)) {
            $printerComboBox.SelectedItem = $defaultPrinter
        }
        else {
            $printerComboBox.SelectedIndex = 0
        }

        $statusLabel.Text = ('Loaded {0} printers.' -f $freshPrinters.Count)
        & $updateStartButton
    }

    $addFilesToList = {
        param([string[]]$CandidateFiles)
        foreach ($candidateFile in @(Resolve-InputFiles -SelectedFiles $CandidateFiles)) {
            if ($fileListBox.Items.Contains($candidateFile)) {
                continue
            }

            [void]$fileListBox.Items.Add($candidateFile)
            & $appendLog ('Queued file: {0}' -f $candidateFile)
        }

        $statusLabel.Text = ('{0} files queued.' -f $fileListBox.Items.Count)
        & $updateStartButton
    }

    $worker.add_DoWork({
            param($sender, $eventArgs)

            $job = $eventArgs.Argument
            $result = Invoke-BatchPrint -PrinterName $job.PrinterName -Files $job.Files -DelaySeconds $job.DelaySeconds -ArchivePrinted $job.ArchivePrinted -DryRun $job.DryRun -ProgressCallback {
                param($update)
                $sender.ReportProgress($update.Percent, $update)
            }
            $eventArgs.Result = [pscustomobject]@{
                Workflow = $result
                DryRun   = $job.DryRun
            }
        })

    $worker.add_ProgressChanged({
            param($sender, $eventArgs)

            $update = $eventArgs.UserState
            if ($null -eq $update) {
                return
            }

            $boundedPercent = [Math]::Max(0, [Math]::Min(100, [int]$update.Percent))
            $progressBar.Value = $boundedPercent

            if ($update.Type -eq 'BeforeFile') {
                $statusLabel.Text = ('Printing file {0} of {1}' -f $update.Index, $update.Total)
            }
            elseif ($update.Type -eq 'AfterFile') {
                $statusLabel.Text = ('Completed file {0} of {1}' -f $update.Index, $update.Total)
            }
            elseif ($update.Type -eq 'Archive') {
                $statusLabel.Text = 'Archiving printed files.'
            }
            elseif ($update.Type -eq 'Warning') {
                $statusLabel.Text = 'Completed with warning.'
            }

            & $appendLog $update.Message
        })

    $worker.add_RunWorkerCompleted({
            param($sender, $eventArgs)

            $script:uiState.IsRunning = $false
            & $setUiEnabled $true
            $progressBar.Value = 100

            if ($eventArgs.Error) {
                $statusLabel.Text = 'Printing failed.'
                & $appendLog ('ERROR: {0}' -f $eventArgs.Error.Exception.Message)
                Show-ErrorDialog -Message $eventArgs.Error.Exception.Message
                & $updateStartButton
                return
            }

            $result = $eventArgs.Result
            $workflow = $result.Workflow
            $statusLabel.Text = ('Finished {0} files.' -f $workflow.FileCount)
            & $appendLog ('Log file: {0}' -f $workflow.LogPath)

            $completionLines = @(
                ('Completed {0} files.' -f $workflow.FileCount)
                ('Log file: {0}' -f $workflow.LogPath)
            )

            if ($workflow.ArchivePath) {
                $completionLines += ('Archive folder: {0}' -f $workflow.ArchivePath)
            }

            if ($result.DryRun) {
                $completionLines += 'Dry run mode was enabled. No print jobs were sent.'
            }

            Show-InfoDialog -Message ($completionLines -join [Environment]::NewLine)
            & $updateStartButton
        })

    $refreshPrintersButton.Add_Click({
            & $refreshPrinters
            & $appendLog 'Printer list refreshed.'
        })

    $printerComboBox.Add_SelectedIndexChanged({
            & $updateStartButton
        })

    $addFilesButton.Add_Click({
            if ($fileDialog.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
                return
            }

            & $addFilesToList $fileDialog.FileNames
        })

    $removeFilesButton.Add_Click({
            $selected = @($fileListBox.SelectedItems)
            if ($selected.Count -eq 0) {
                return
            }

            foreach ($item in $selected) {
                & $appendLog ('Removed file: {0}' -f $item)
                $fileListBox.Items.Remove($item)
            }

            $statusLabel.Text = ('{0} files queued.' -f $fileListBox.Items.Count)
            & $updateStartButton
        })

    $clearFilesButton.Add_Click({
            if ($fileListBox.Items.Count -eq 0) {
                return
            }

            $fileListBox.Items.Clear()
            & $appendLog 'Cleared all queued files.'
            $statusLabel.Text = 'Ready.'
            & $updateStartButton
        })

    $startButton.Add_Click({
            if ($worker.IsBusy) {
                return
            }

            $selectedPrinter = [string]$printerComboBox.SelectedItem
            if ([string]::IsNullOrWhiteSpace($selectedPrinter)) {
                Show-ErrorDialog -Message 'Select a printer first.'
                return
            }

            if ($fileListBox.Items.Count -eq 0) {
                Show-ErrorDialog -Message 'Add at least one file first.'
                return
            }

            $fileSet = @()
            foreach ($item in $fileListBox.Items) {
                $fileSet += [string]$item
            }

            $modeLabel = if ($dryRunCheckBox.Checked) { 'dry run' } else { 'print' }
            $confirmation = @(
                ('Printer: {0}' -f $selectedPrinter)
                ('Files: {0}' -f $fileSet.Count)
                ('Delay seconds: {0}' -f [int]$delayNumeric.Value)
                ('Archive after completion: {0}' -f $archiveCheckBox.Checked)
                ('Mode: {0}' -f $modeLabel)
                ''
                'Start this batch now?'
            ) -join [Environment]::NewLine

            $confirmResult = [System.Windows.Forms.MessageBox]::Show(
                $confirmation,
                'Confirm Batch Print',
                [System.Windows.Forms.MessageBoxButtons]::OKCancel,
                [System.Windows.Forms.MessageBoxIcon]::Question
            )

            if ($confirmResult -ne [System.Windows.Forms.DialogResult]::OK) {
                return
            }

            $script:uiState.IsRunning = $true
            & $setUiEnabled $false
            $progressBar.Value = 0
            $statusLabel.Text = 'Starting print workflow.'
            & $appendLog ('Starting batch with {0} files on printer {1}.' -f $fileSet.Count, $selectedPrinter)
            & $updateStartButton

            $worker.RunWorkerAsync([pscustomobject]@{
                    PrinterName    = $selectedPrinter
                    Files          = $fileSet
                    DelaySeconds   = [int]$delayNumeric.Value
                    ArchivePrinted = [bool]$archiveCheckBox.Checked
                    DryRun         = [bool]$dryRunCheckBox.Checked
                })
        })

    $form.Add_Shown({
            & $refreshPrinters
            if ($InitialFiles -and $InitialFiles.Count -gt 0) {
                & $addFilesToList $InitialFiles
            }
        })

    [void]$form.ShowDialog()
}

Restart-InWindowsPowerShell
Add-WindowsFormsAssemblies

if ($NoPrompt) {
    $progressSink = {
        param($update)
        if ($update.Message) {
            Write-Host $update.Message
        }
    }

    $result = Invoke-BatchPrint -PrinterName $PrinterName -Files $Files -DelaySeconds $DelaySeconds -ArchivePrinted ([bool]$ArchivePrinted) -DryRun ([bool]$DryRun) -ProgressCallback $progressSink
    Write-Host ('Log file: {0}' -f $result.LogPath)
}
else {
    Show-MainForm -InitialPrinterName $PrinterName -InitialFiles $Files -InitialDelaySeconds $DelaySeconds -InitialArchivePrinted ([bool]$ArchivePrinted) -InitialDryRun ([bool]$DryRun)
}
