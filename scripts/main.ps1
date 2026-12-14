
$rootFolder = $PSScriptRoot
$env:ROOT_FOLDER = $rootFolder
$scriptFolder = Join-Path $rootFolder "scripts"

# Auto-discover the scripts in this folder. Scripts starting with "dev-" are
# development tools and are not shown in the interactive menu.
$launcherName = $MyInvocation.MyCommand.Name

$foundScripts = @(
    Get-ChildItem -LiteralPath $scriptFolder -Filter "*.ps1" -File |
        Where-Object {
            $_.Name -ne $launcherName -and
            $_.Name -notlike "dev-*"
        } |
        Select-Object -ExpandProperty Name
)

# Keep a sensible order for the known scripts; any new script is appended
# alphabetically, so adding a file to this folder is enough to register it.
$preferredOrder = @(
    "fileToFolder.ps1",
    "folderToFile.ps1"
)

$scripts = @(
    $preferredOrder | Where-Object { $foundScripts -contains $_ }
) + @(
    $foundScripts |
        Where-Object { $preferredOrder -notcontains $_ } |
        Sort-Object
)

# These scripts do not need a result folder selected by the menu.
$noResultFolderScripts = @("fileToFolder.ps1", "compareOutput.ps1")

while ($true) {
    Clear-Host

    Write-Host "====================================" -ForegroundColor Cyan
    Write-Host "      FORENSIC SCRIPT LAUNCHER" -ForegroundColor Cyan
    Write-Host "====================================" -ForegroundColor Cyan
    Write-Host ""

    for ($i = 0; $i -lt $scripts.Count; $i++) {
        Write-Host "$($i + 1). $($scripts[$i])"
    }

    Write-Host "0. Exit"
    Write-Host ""

    $choice = Read-Host "Choose a script (0-$($scripts.Count))"

    if ($choice -eq "0") {
        break
    }

    if ($choice -notmatch '^\d+$' -or
        [int]$choice -lt 1 -or
        [int]$choice -gt $scripts.Count) {
        Write-Host "Invalid selection." -ForegroundColor Red
        Start-Sleep -Seconds 2
        continue
    }

    $selectedScript = $scripts[[int]$choice - 1]
    $scriptPath = Join-Path $scriptFolder $selectedScript

    # Most scripts need a result folder selected by the menu
    if ($selectedScript -notin $noResultFolderScripts) {
        $resultFolders = @(
            Get-ChildItem -LiteralPath $rootFolder -Directory |
                Where-Object {
                    $_.Name -match '^result-.+'
                } |
                Sort-Object Name
        )

        if ($resultFolders.Count -eq 0) {
            Write-Host "No result folders found. Run fileToFolder.ps1 first." `
                -ForegroundColor Red
            Read-Host "Press Enter to continue"
            continue
        }

        Write-Host ""
        Write-Host "Available result folders:" -ForegroundColor Cyan

        for ($i = 0; $i -lt $resultFolders.Count; $i++) {
            Write-Host "$($i + 1). $($resultFolders[$i].Name)"
        }

        Write-Host ""

        do {
            $folderChoice = Read-Host "Choose a result folder (1-$($resultFolders.Count))"
            $validChoice = $folderChoice -match '^\d+$' -and
                [int]$folderChoice -ge 1 -and
                [int]$folderChoice -le $resultFolders.Count

            if (-not $validChoice) {
                Write-Host "Invalid selection. Try again." -ForegroundColor Red
            }
        } until ($validChoice)

        $selectedResultFolder = $resultFolders[[int]$folderChoice - 1].FullName

        # Make the selected folder available to the child script
        $env:SELECTED_RESULT_FOLDER = $selectedResultFolder
    }

    if ($selectedScript -in $noResultFolderScripts) {
        $documents = @(
            Get-ChildItem -LiteralPath $rootFolder -File |
                Where-Object {
                    $_.Extension -in '.docx', '.odt', '.zip' -and $_.Name -notlike '~$*'
                } |
                Sort-Object Name
        )

        if ($documents.Count -eq 0) {
            Write-Host "No documents found. Please put them in the same folder as the main.ps1 script." `
                -ForegroundColor Red
            Read-Host "Press Enter to continue"
            continue
        }

        Write-Host ""
        Write-Host "Available documents:" -ForegroundColor Cyan

        for ($i = 0; $i -lt $documents.Count; $i++) {
            Write-Host "$($i + 1). $($documents[$i].Name)"
        }

        Write-Host ""

        do {
            $docChoice = Read-Host "Choose a document (1-$($documents.Count))"
            $validChoice = $docChoice -match '^\d+$' -and
                [int]$docChoice -ge 1 -and
                [int]$docChoice -le $documents.Count

            if (-not $validChoice) {
                Write-Host "Invalid selection. Try again." -ForegroundColor Red
            }
        } until ($validChoice)

        $selectedDocument = $documents[[int]$docChoice - 1].FullName

        $env:SELECTED_DOCUMENT = $selectedDocument
    }

    Clear-Host
    Write-Host "Running $selectedScript..." -ForegroundColor Yellow
    Write-Host "------------------------------"

    if (Test-Path -LiteralPath $scriptPath -PathType Leaf) {
        $ErrorActionPreference = 'Stop'
        try {
            & $scriptPath
        }
        catch {
            Write-Host "Script crashed: $_" -ForegroundColor Red
            Write-Host $_.ScriptStackTrace -ForegroundColor Red
            Read-Host "Press Enter to close"
        }
    }
    else {
        Write-Host "Script not found: $scriptPath" -ForegroundColor Red
    }
}

# Clean up the environment variable when exiting
Remove-Item Env:\SELECTED_RESULT_FOLDER -ErrorAction SilentlyContinue
Remove-Item Env:\SELECTED_DOCUMENT -ErrorAction SilentlyContinue
Remove-Item Env:\ROOT_FOLDER -ErrorAction SilentlyContinue

Write-Host "Goodbye!" -ForegroundColor Cyan

