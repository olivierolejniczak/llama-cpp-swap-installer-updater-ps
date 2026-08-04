#Requires -Version 5.1
<#
.SYNOPSIS
    Installer, updater, and auto-tuner for llama-swap and llama.cpp on Windows.
.DESCRIPTION
    Fully unattended, no parameters: every run installs/updates the llama-swap and
    llama.cpp binaries, asks whichllm/llmfit for a hardware-appropriate model
    recommendation and downloads it if no models are present yet, scans the model
    directory for config.yaml/opencode.json, auto-tunes each model's runtime flags
    (flash-attn, batch/ubatch size, threads, mmap) via a llama-bench sweep, and
    registers a scheduled task so this keeps happening daily and at login.

    Re-run any time to pick up new models or binary updates; already-tuned models
    are skipped (cached by llama.cpp version + model file size) so re-runs are fast.

    Directories created:
      <script_root>\llama-swap\   - llama-swap binary + config
      <script_root>\llama.cpp\    - llama.cpp binaries (+ CUDA runtime if applicable)
#>

# No user-facing switches -- this script always runs the full unattended pipeline.
# $Full previously gated that behavior; kept as a constant so the pre-existing
# Read-Host shim and internal helpers below don't need to be touched one by one.
$Full = $true

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Ensure TLS 1.2 for older PowerShell / Windows versions
[System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12

# -------------------------------------------------------------------------------
# Paths and constants
# -------------------------------------------------------------------------------

$ScriptRoot     = Split-Path -Parent $MyInvocation.MyCommand.Path
$LlamaSwapDir   = Join-Path $ScriptRoot 'llama-swap'
$LlamaCppDir    = Join-Path $ScriptRoot 'llama.cpp'
$DownloadDir    = Join-Path $ScriptRoot '.downloads'
$SettingsFile   = Join-Path $ScriptRoot 'settings.json'

# Populated only when -Recommend is used; read via Get-RecommendationHintFor.
$script:Recommendation = $null

$GH_API             = 'https://api.github.com/repos'
$REPO_LLAMA_SWAP    = 'mostlygeek/llama-swap'
$REPO_LLAMA_CPP     = 'ggml-org/llama.cpp'

# -------------------------------------------------------------------------------
# Console helpers
# -------------------------------------------------------------------------------

function Write-Banner {
    $sep = '-' * 60
    Write-Host ''
    Write-Host $sep -ForegroundColor DarkCyan
    Write-Host '  llama-swap + llama.cpp  |  Installer / Updater' -ForegroundColor Cyan
    Write-Host $sep -ForegroundColor DarkCyan
    Write-Host ''
}

function Write-Section ([string]$Title) {
    $pad = '-' * [Math]::Max(0, 55 - $Title.Length)
    Write-Host ''
    Write-Host "  -- $Title $pad" -ForegroundColor Yellow
    Write-Host ''
}

function Write-Ok   ([string]$Msg) { Write-Host "  [OK] $Msg" -ForegroundColor Green  }
function Write-Info ([string]$Msg) { Write-Host "  [..] $Msg" -ForegroundColor Gray   }
function Write-Warn ([string]$Msg) { Write-Host "  [!!] $Msg" -ForegroundColor Yellow }
function Write-Do   ([string]$Msg) { Write-Host "  [>>] $Msg" -ForegroundColor Cyan   }

# Shadows the built-in Read-Host: every prompt is answered with an empty response
# instead of blocking on input. Every call site in this script already treats an
# empty/whitespace response as "accept the default", so this single shim makes
# the entire wizard unattended without touching each prompt -- except the few call
# sites (recommendation download selection, the build-type menu) that have no safe
# empty-input default; those check $Full explicitly instead.
function Read-Host {
    [CmdletBinding()]
    param(
        [Parameter(Position = 0)][string]$Prompt,
        [switch]$AsSecureString
    )
    if ($Full) {
        if ($Prompt) { Write-Host "  $Prompt`: (auto)" -ForegroundColor DarkGray }
        return ''
    }
    Microsoft.PowerShell.Utility\Read-Host @PSBoundParameters
}

function Read-Confirm ([string]$Prompt, [bool]$Default = $true) {
    $hint = if ($Default) { 'Y/n' } else { 'y/N' }
    $r    = (Read-Host "  $Prompt ($hint)").Trim()
    if ([string]::IsNullOrEmpty($r)) { return $Default }
    return $r -match '^[yY]$'
}

function Read-OptionalParam ([string]$Label, [string]$Saved) {
    $hint = if ($Saved) { "[$Saved] (- to clear)" } else { '(Enter to omit)' }
    $val  = (Read-Host "  $Label $hint").Trim()
    if ([string]::IsNullOrEmpty($val)) { return $Saved }
    if ($val -eq '-') { return '' }
    return $val
}

# -------------------------------------------------------------------------------
# GitHub API
# -------------------------------------------------------------------------------

function Get-LatestRelease ([string]$Repo) {
    $uri = "$GH_API/$Repo/releases/latest"
    try {
        return Invoke-RestMethod -Uri $uri -Headers @{ 'User-Agent' = 'llama-installer/1.0' }
    }
    catch {
        $code = $_.Exception.Response.StatusCode.value__
        if ($code -eq 403) {
            throw 'GitHub API rate limit reached. Wait a few minutes and try again.'
        }
        throw "Failed to fetch release info for '$Repo': $_"
    }
}

function Get-LatestLlamaCppRelease {
    # Not every llama.cpp release includes Windows builds, and releases that do
    # sometimes have builds uploaded incrementally. Walk recent releases and return
    # the first one that has a complete-enough Windows build set (>= 4 x64 zips).
    $page = 1
    while ($true) {
        $uri  = "$GH_API/ggml-org/llama.cpp/releases?per_page=20&page=$page"
        try {
            $releases = Invoke-RestMethod -Uri $uri -Headers @{ 'User-Agent' = 'llama-installer/1.0' }
        }
        catch {
            $code = $_.Exception.Response.StatusCode.value__
            if ($code -eq 403) { throw 'GitHub API rate limit reached. Wait a few minutes and try again.' }
            throw "Failed to fetch llama.cpp releases: $_"
        }
        if (-not $releases -or $releases.Count -eq 0) {
            throw 'No llama.cpp releases found.'
        }
        foreach ($rel in $releases) {
            $winBuilds = @($rel.assets | Where-Object {
                $_.name -match '^llama-[^-]+-bin-win-.+-x64\.zip$'
            })
            if ($winBuilds.Count -ge 4) { return $rel }
        }
        $page++
    }
}

# -------------------------------------------------------------------------------
# Settings  (persists user choices across runs)
# -------------------------------------------------------------------------------

function Read-Settings {
    $defaults = @{
        ModelDir     = ''
        ListenHost   = 'localhost'
        ListenPort   = '8080'
        TunedModels  = @{}
        Params       = @{
            CtxVal = 65536; OutVal = 8192; FullGpu = $true
            Parallel = 1; KvQuant = $true
            TempStr = ''; TopPStr = ''; TopKStr = ''
            MinPStr = ''; RepPenStr = ''; PresPenStr = ''
        }
    }
    if (-not (Test-Path $SettingsFile)) { return $defaults }
    try {
        $json = Get-Content $SettingsFile -Raw | ConvertFrom-Json
        if ($json.ModelDir)   { $defaults.ModelDir   = $json.ModelDir }
        if ($json.ListenHost) { $defaults.ListenHost = $json.ListenHost }
        if ($json.ListenPort) { $defaults.ListenPort = $json.ListenPort }
        if ($json.Params) {
            $p = $json.Params
            if ($null -ne $p.CtxVal)     { $defaults.Params.CtxVal     = [int]$p.CtxVal }
            if ($null -ne $p.OutVal)     { $defaults.Params.OutVal     = [int]$p.OutVal }
            if ($null -ne $p.FullGpu)    { $defaults.Params.FullGpu    = [bool]$p.FullGpu }
            if ($null -ne $p.Parallel)   { $defaults.Params.Parallel   = [int]$p.Parallel }
            if ($null -ne $p.KvQuant)    { $defaults.Params.KvQuant    = [bool]$p.KvQuant }
            if ($null -ne $p.TempStr)    { $defaults.Params.TempStr    = [string]$p.TempStr }
            if ($null -ne $p.TopPStr)    { $defaults.Params.TopPStr    = [string]$p.TopPStr }
            if ($null -ne $p.TopKStr)    { $defaults.Params.TopKStr    = [string]$p.TopKStr }
            if ($null -ne $p.MinPStr)    { $defaults.Params.MinPStr    = [string]$p.MinPStr }
            if ($null -ne $p.RepPenStr)  { $defaults.Params.RepPenStr  = [string]$p.RepPenStr }
            if ($null -ne $p.PresPenStr) { $defaults.Params.PresPenStr = [string]$p.PresPenStr }
        }
        if ($json.TunedModels) {
            $tuned = @{}
            foreach ($prop in $json.TunedModels.PSObject.Properties) {
                $v = $prop.Value
                $tuned[$prop.Name] = @{
                    CacheKey = [string]$v.CacheKey; FlashAttn = [string]$v.FlashAttn
                    Batch    = [string]$v.Batch;     UBatch    = [string]$v.UBatch
                    Threads  = [string]$v.Threads;   Mmap      = [string]$v.Mmap
                }
            }
            $defaults.TunedModels = $tuned
        }
    } catch { }
    return $defaults
}

function Save-Settings ([hashtable]$Updates) {
    $current = Read-Settings
    foreach ($key in $Updates.Keys) { $current[$key] = $Updates[$key] }
    $current | ConvertTo-Json -Depth 5 | Set-Content -Path $SettingsFile -Encoding UTF8
}

# -------------------------------------------------------------------------------
# Version tracking  (each install dir keeps a .version file)
# -------------------------------------------------------------------------------

function Get-LocalVersion ([string]$Dir) {
    $f = Join-Path $Dir '.version'
    if (Test-Path $f) { return (Get-Content $f -Raw).Trim() }
    return ''
}

function Save-LocalVersion ([string]$Dir, [string]$Version) {
    Set-Content -Path (Join-Path $Dir '.version') -Value $Version -Encoding UTF8
}

# -------------------------------------------------------------------------------
# Download + extract
# -------------------------------------------------------------------------------

function Invoke-Download ([string]$Url, [string]$OutFile) {
    $fileName = Split-Path -Leaf $OutFile
    Write-Do "Downloading $fileName..."

    # HEAD request to get total size for the progress bar
    $total = 0L
    try {
        $req           = [System.Net.HttpWebRequest]::Create($Url)
        $req.Method    = 'HEAD'
        $req.UserAgent = 'llama-installer/1.0'
        $resp  = $req.GetResponse()
        $total = $resp.ContentLength
        $resp.Dispose()
    } catch { }

    # Download on a thread pool thread; poll the output file size for progress
    $wc   = New-Object System.Net.WebClient
    $wc.Headers.Add('User-Agent', 'llama-installer/1.0')
    $task = $wc.DownloadFileTaskAsync([Uri]$Url, $OutFile)

    $barWidth = 40
    $lastPct  = -1

    try {
        while (-not $task.IsCompleted) {
            if ($total -gt 0) {
                try {
                    $downloaded = (Get-Item $OutFile -ErrorAction Stop).Length
                    $pct        = [math]::Min(99, [int]($downloaded / $total * 100))
                    if ($pct -ne $lastPct) {
                        $filled = [int]($pct / 100 * $barWidth)
                        $bar    = ('=' * $filled) + ('-' * ($barWidth - $filled))
                        $dlMb   = '{0:N1}' -f ($downloaded / 1MB)
                        $totMb  = '{0:N1}' -f ($total / 1MB)
                        Write-Host "`r  [$bar] $pct% ($dlMb / $totMb MB)  " -NoNewline
                        $lastPct = $pct
                    }
                } catch { }
            } else {
                Write-Host "`r  Downloading...  " -NoNewline
            }
            Start-Sleep -Milliseconds 200
        }
    } finally {
        $wc.Dispose()
    }

    if ($task.IsFaulted) { throw $task.Exception.InnerException }

    Write-Host "`r  [$('=' * $barWidth)] 100%                              "
    Write-Ok "$fileName downloaded."
}

# -------------------------------------------------------------------------------
# Process / file-lock helpers
# -------------------------------------------------------------------------------

function Get-ProcessesUsingDir ([string]$Dir) {
    # Finds processes that have any loaded module (EXE or DLL) under $Dir.
    # Returns an array of hashtables: @{ Name; Id; MainModule }. Returns empty if none.
    $dirLower = $Dir.ToLower()
    $procs = @()
    Get-Process | ForEach-Object {
        $proc = $_
        # Check the main executable
        try {
            $mainExe = $proc.MainModule.FileName
            if ($mainExe -and $mainExe.ToLower().StartsWith($dirLower)) {
                $procs += @{ Name = $proc.Name; Id = $proc.Id; MainModule = $mainExe }
                return
            }
        } catch { }
        # Check loaded modules (DLLs)
        try {
            $proc.Modules | ForEach-Object {
                $mod = $_.FileName
                if ($mod -and $mod.ToLower().StartsWith($dirLower)) {
                    $procs += @{ Name = $proc.Name; Id = $proc.Id; MainModule = $proc.MainModule.FileName }
                    return
                }
            }
        } catch { }
    }
    return $procs
}

function Stop-LockedProcesses ([hashtable[]]$Processes, [string]$LockedFile = '') {
    # Prompts the user to stop processes that have $LockedFile open.
    # Returns $true if all processes were stopped successfully, $false otherwise.
    Write-Host ''
    Write-Warn "The following process(es) are using files that need to be updated:"
    Write-Host ''
    foreach ($p in $Processes) {
        $exe = [System.IO.Path]::GetFileName($p.MainModule)
        Write-Host "  - $exe (PID $($p.Id))" -ForegroundColor Yellow
    }
    if ($LockedFile) {
        Write-Host "  Locked file: $([System.IO.Path]::GetFileName($LockedFile))" -ForegroundColor Yellow
    }
    Write-Host ''

    $choice = Read-Confirm -Prompt 'Stop these processes and retry' -Default $false
    if (-not $choice) {
        Write-Warn 'Install aborted.'
        exit 1
    }

    foreach ($p in $Processes) {
        Write-Info "Stopping $($p.Name) (PID $($p.Id))..."
        try {
            Stop-Process -Name $p.Name -Force -ErrorAction Stop
        } catch {
            Write-Warn "Failed to stop $($p.Name): $_"
        }
    }

    # Give the OS a moment to release file handles
    Start-Sleep -Seconds 1

    # Verify they're actually gone
    $stillRunning = @(Get-Process -Name $Processes[0].Name -ErrorAction SilentlyContinue)
    if ($stillRunning.Count -gt 0) {
        Write-Warn 'Processes did not terminate. Please stop them manually and run the installer again.'
        exit 1
    }

    return $true
}

function Expand-ToDir ([string]$Zip, [string]$Dest) {
    # Extracts $Zip into $Dest, merging with any existing content.
    # If the zip contains a single top-level folder (GitHub release convention),
    # its contents are promoted directly into $Dest so there is no extra nesting.
    # Handles file-in-use by detecting locked processes and offering to stop them.

    $staging = Join-Path $DownloadDir "_staging_$([System.IO.Path]::GetFileNameWithoutExtension($Zip))"
    if (Test-Path $staging) { Remove-Item $staging -Recurse -Force }

    Expand-Archive -Path $Zip -DestinationPath $staging -Force

    if (-not (Test-Path $Dest)) {
        New-Item -ItemType Directory -Path $Dest -Force | Out-Null
    }

    $lockedFile = $null
    $copyOk     = $false
    $items      = @(Get-ChildItem $staging)

    if ($items.Count -eq 1 -and $items[0].PSIsContainer) {
        $src = $items[0].FullName
    } else {
        $src = $staging
    }

    # Attempt copy; on failure, detect locked processes and retry once
    try {
        Get-ChildItem $src | Copy-Item -Destination $Dest -Recurse -Force
        $copyOk = $true
    }
    catch {
        if ($_.Exception -is [System.IO.IOException]) {
            # Extract the locked file path from the exception message
            $msg = $_.Exception.Message
            if ($msg -match "'([^']+)'") {
                $lockedFile = $Matches[1]
            } else {
                $lockedFile = Join-Path $Dest 'unknown'
            }

            $lockedProcs = @(Get-ProcessesUsingDir -Dir $Dest)
            if ($lockedProcs.Count -gt 0) {
                Stop-LockedProcesses -Processes $lockedProcs -LockedFile $lockedFile
                # Retry after processes are stopped
                Start-Sleep -Milliseconds 300
                try {
                    Get-ChildItem $src | Copy-Item -Destination $Dest -Recurse -Force
                    $copyOk = $true
                } catch {
                    Write-Warn "Still unable to copy after stopping processes."
                }
            }
        }
    }

    if (-not $copyOk) {
        Write-Warn "Failed to extract $([System.IO.Path]::GetFileName($Zip))."
        if ($lockedFile) {
            Write-Info "Locked file: $lockedFile"
        }
        Write-Info "Staging directory cleaned up."
        Remove-Item $staging -Recurse -Force -ErrorAction SilentlyContinue
        exit 1
    }

    Remove-Item $staging -Recurse -Force
}

# -------------------------------------------------------------------------------
# llama-swap
# -------------------------------------------------------------------------------

function Install-Or-Update-LlamaSwap {
    Write-Section 'llama-swap'

    $rel    = Get-LatestRelease -Repo $REPO_LLAMA_SWAP
    $latest = $rel.tag_name
    $local  = Get-LocalVersion -Dir $LlamaSwapDir

    Write-Info "Latest    : $latest"
    if ($local) { Write-Info "Installed : $local" }
    else        { Write-Info "Installed : (not found)" }

    if ($local -eq $latest -and (Test-Path $LlamaSwapDir)) {
        Write-Ok 'llama-swap is already up to date.'
        return
    }

    # Locate the Windows asset.
    # goreleaser typically produces: llama-swap_Windows_x86_64.zip
    # Also matches variants: win, windows, amd64, x86_64, x64.
    $asset = $rel.assets | Where-Object {
        $_.name -match '(?i)(windows|win).*(x86_64|amd64|x64).*\.zip$'
    } | Select-Object -First 1

    if (-not $asset) {
        Write-Warn 'Could not automatically find a Windows asset. Available assets:'
        $rel.assets | ForEach-Object { Write-Info "  $($_.name)" }
        throw "No Windows asset found for llama-swap $latest. Check the release page manually."
    }

    Write-Info "Asset     : $($asset.name)"

    $zip = Join-Path $DownloadDir $asset.name
    Invoke-Download -Url $asset.browser_download_url -OutFile $zip

    Write-Do "Installing to $LlamaSwapDir ..."
    if (Test-Path $LlamaSwapDir) { Remove-Item $LlamaSwapDir -Recurse -Force }
    # Proactive: check for processes holding files before we start copying
    $swapLocks = @(Get-ProcessesUsingDir -Dir $LlamaSwapDir)
    if ($swapLocks.Count -gt 0) {
        Stop-LockedProcesses -Processes $swapLocks
    }
    Expand-ToDir -Zip $zip -Dest $LlamaSwapDir
    Remove-Item $zip -Force

    Save-LocalVersion -Dir $LlamaSwapDir -Version $latest
    Write-Ok "llama-swap $latest installed."
}

# -------------------------------------------------------------------------------
# llama.cpp
# -------------------------------------------------------------------------------

function Get-WindowsBuilds ($Assets) {
    # Match: llama-b1234-bin-win-<buildtype>-x64.zip
    return @($Assets | Where-Object {
        $_.name -match '^llama-[^-]+-bin-win-.+-x64\.zip$'
    } | Sort-Object { $_.name })
}

function Get-CudartAsset ($Assets, [string]$CudaVersion) {
    return $Assets | Where-Object {
        $_.name -like "cudart-llama-bin-win-cuda-$CudaVersion-x64.zip"
    } | Select-Object -First 1
}

function Get-NvidiaCudaVersion {
    try {
        $smi = nvidia-smi 2>$null | Out-String
        if ($smi -match 'CUDA Version:\s*(\d+\.\d+)') { return $Matches[1] }
    } catch { }
    return $null
}

function Select-Build ($Builds, [string]$CurrentBuild) {
    $labels = $Builds | ForEach-Object {
        if ($_.name -match '^llama-[^-]+-bin-win-(.+)-x64\.zip$') { $Matches[1] } else { $_.name }
    }

    # Pre-select the current build if present, otherwise 0
    $cursor = 0
    for ($i = 0; $i -lt $labels.Count; $i++) {
        if ($labels[$i] -eq $CurrentBuild) { $cursor = $i; break }
    }

    # Detect NVIDIA GPU and find the best matching CUDA build
    $recommendedIdx = -1
    $nvCuda = Get-NvidiaCudaVersion
    if ($nvCuda) {
        $nvVer  = [version]$nvCuda
        $bestVer = $null
        for ($i = 0; $i -lt $labels.Count; $i++) {
            if ($labels[$i] -match '^cuda-(\d+\.\d+)$') {
                $v = [version]$Matches[1]
                if ($v -le $nvVer -and ($null -eq $bestVer -or $v -gt $bestVer)) {
                    $bestVer = $v
                    $recommendedIdx = $i
                }
            }
        }
        if ($recommendedIdx -ge 0 -and $CurrentBuild -eq '') {
            $cursor = $recommendedIdx
        }
    }

    if ($Full) {
        Write-Info "Auto-selected build: $($labels[$cursor])"
        return @{ Asset = $Builds[$cursor]; Type = $labels[$cursor] }
    }

    Write-Host '  Available llama.cpp Windows builds:' -ForegroundColor Cyan
    Write-Host '  Use arrow keys to select, Enter to confirm.' -ForegroundColor DarkGray
    Write-Host ''
    Write-Host '  Notes:' -ForegroundColor DarkGray
    if ($nvCuda) {
        Write-Host "  * NVIDIA GPU detected (CUDA $nvCuda) -- recommended build is pre-selected" -ForegroundColor DarkGray
    }
    Write-Host '  * avx2   -- recommended for most modern CPUs (Intel Haswell+ / AMD Ryzen)' -ForegroundColor DarkGray
    Write-Host '  * vulkan -- GPU acceleration via Vulkan; works on AMD, Intel, and NVIDIA' -ForegroundColor DarkGray
    Write-Host '  * avx    -- for older CPUs that lack AVX2 support' -ForegroundColor DarkGray
    Write-Host ''

    $esc         = [char]27
    $labelWidth  = ($labels | ForEach-Object { "  $_".Length } | Measure-Object -Maximum).Maximum + 2
    $markerWidth = '  <- recommended'.Length  # longest possible marker; pads shorter ones to this width

    function Draw-Menu ([int]$Selected) {
        for ($i = 0; $i -lt $labels.Count; $i++) {
            $label  = $labels[$i]
            $isRec  = ($i -eq $recommendedIdx)
            $marker = if ($label -eq $CurrentBuild) { '  <- current' }
                      elseif ($isRec) { '  <- recommended' }
                      else { '' }

            $labelPart  = "  $label".PadRight($labelWidth)
            $markerPart = $marker.PadRight($markerWidth)

            if ($i -eq $Selected) {
                Write-Host $labelPart -BackgroundColor DarkGreen -ForegroundColor White -NoNewline
                if ($isRec) {
                    Write-Host $markerPart -ForegroundColor DarkGreen
                } else {
                    Write-Host $markerPart
                }
            } elseif ($isRec) {
                Write-Host "$labelPart$markerPart" -ForegroundColor DarkGreen
            } else {
                Write-Host "$labelPart$markerPart" -ForegroundColor Gray
            }
        }
    }

    Draw-Menu $cursor

    while ($true) {
        $key = $Host.UI.RawUI.ReadKey('NoEcho,IncludeKeyDown')
        switch ($key.VirtualKeyCode) {
            38 {  # Up
                if ($cursor -gt 0) {
                    $cursor--
                    [Console]::Write("$esc[$($labels.Count)A")
                    Draw-Menu $cursor
                }
            }
            40 {  # Down
                if ($cursor -lt $labels.Count - 1) {
                    $cursor++
                    [Console]::Write("$esc[$($labels.Count)A")
                    Draw-Menu $cursor
                }
            }
            13 {  # Enter
                Write-Host ''
                return @{ Asset = $Builds[$cursor]; Type = $labels[$cursor] }
            }
        }
    }
}

function Install-Or-Update-LlamaCpp ([switch]$ForceMenu) {
    Write-Section 'llama.cpp'

    $rel    = Get-LatestLlamaCppRelease
    $latest = $rel.tag_name
    $local  = Get-LocalVersion -Dir $LlamaCppDir

    $btFile       = Join-Path $LlamaCppDir '.buildtype'
    $currentBuild = ''
    if (Test-Path $btFile) { $currentBuild = (Get-Content $btFile -Raw).Trim() }

    Write-Info "Latest    : $latest"
    if ($local) { Write-Info "Installed : $local  [$currentBuild]" }
    else        { Write-Info "Installed : (not found)" }

    if ($local -eq $latest -and (Test-Path $LlamaCppDir) -and -not $ForceMenu) {
        Write-Ok 'llama.cpp is already up to date.'
        return $currentBuild
    }

    $builds = @(Get-WindowsBuilds -Assets $rel.assets)
    if ($builds.Count -eq 0) { throw "No Windows builds found for llama.cpp $latest." }

    # On updates, auto-select the current build type without prompting
    # (skipped when -ForceMenu is set, e.g. during --reconfigure)
    $choice = $null
    if ($currentBuild -ne '' -and -not $ForceMenu) {
        $labels = @($builds | ForEach-Object {
            if ($_.name -match '^llama-[^-]+-bin-win-(.+)-x64\.zip$') { $Matches[1] } else { $_.name }
        })
        for ($i = 0; $i -lt $labels.Count; $i++) {
            if ($labels[$i] -eq $currentBuild) {
                $choice = @{ Asset = $builds[$i]; Type = $labels[$i] }
                Write-Info "Build type : $currentBuild (unchanged)"
                break
            }
        }
        if (-not $choice) {
            Write-Warn "Build '$currentBuild' not found in $latest -- please select manually."
        }
    }
    if (-not $choice) {
        $choice = Select-Build -Builds $builds -CurrentBuild $currentBuild
    }

    $selected  = $choice.Asset
    $buildType = $choice.Type

    # If same version and same build type are already installed, nothing to do
    if ($local -eq $latest -and $buildType -eq $currentBuild) {
        Write-Ok "llama.cpp $latest [$buildType] is already up to date."
        return $buildType
    }

    # Download main binary zip
    $zip = Join-Path $DownloadDir $selected.name
    Invoke-Download -Url $selected.browser_download_url -OutFile $zip

    # Download matching CUDA runtime only when the CUDA build type is new or has changed
    $cudaZip = $null
    if ($buildType -match '^cuda-(.+)$' -and $buildType -ne $currentBuild) {
        $cudaVer = $Matches[1]
        Write-Info "CUDA build changed - downloading cudart (cuda $cudaVer)..."

        $cudart = Get-CudartAsset -Assets $rel.assets -CudaVersion $cudaVer
        if ($cudart) {
            Write-Info "Found: $($cudart.name)"
            $cudaZip = Join-Path $DownloadDir $cudart.name
            Invoke-Download -Url $cudart.browser_download_url -OutFile $cudaZip
        }
        else {
            Write-Warn "No matching cudart zip found for cuda-$cudaVer in this release."
            Write-Warn 'CUDA DLLs may be missing. Install the CUDA Toolkit from nvidia.com if needed.'
        }
    }

    Write-Do "Installing to $LlamaCppDir ..."
    # Wipe the directory only when the build type changes (or on a fresh install)
    # so that CUDA DLLs from a previous same-version install are preserved on updates
    if ((Test-Path $LlamaCppDir) -and $buildType -ne $currentBuild) {
        Remove-Item $LlamaCppDir -Recurse -Force
    }

    # Proactive: check for processes holding files before we start copying
    $cppLocks = @(Get-ProcessesUsingDir -Dir $LlamaCppDir)
    if ($cppLocks.Count -gt 0) {
        Stop-LockedProcesses -Processes $cppLocks
    }
    Expand-ToDir -Zip $zip -Dest $LlamaCppDir
    Remove-Item $zip -Force

    if ($cudaZip -and (Test-Path $cudaZip)) {
        Write-Do 'Merging CUDA runtime DLLs...'
        # Proactive: check for processes holding files before CUDA merge
        $cudaLocks = @(Get-ProcessesUsingDir -Dir $LlamaCppDir)
        if ($cudaLocks.Count -gt 0) {
            Stop-LockedProcesses -Processes $cudaLocks
        }
        Expand-ToDir -Zip $cudaZip -Dest $LlamaCppDir
        Remove-Item $cudaZip -Force
    }

    Save-LocalVersion -Dir $LlamaCppDir -Version $latest
    Set-Content -Path $btFile -Value $buildType -Encoding UTF8

    Write-Ok "llama.cpp $latest [$buildType] installed."
    return $buildType
}

# -------------------------------------------------------------------------------
# Model recommendation (whichllm / llmfit)
# -------------------------------------------------------------------------------
# These tools' scoring engines are NOT reimplemented here -- they are invoked as
# external decision engines and their JSON output is parsed and surfaced. Their
# benchmark data changes continuously; re-implementing that in PowerShell would
# be a maintenance burden with no upside.
#
# Field names in ConvertTo-WhichllmSummary / ConvertTo-LlmfitSummary are best-effort
# based on each tool's documented --json output. Verify against a live
# `whichllm --json` / `llmfit recommend --use-case coding --json` run and adjust
# the candidate property names in Get-FirstProperty calls below if a tool's schema
# has since changed -- lookups degrade to $null rather than throwing.
#
# Adjacent tools (llm-checker, local-llm-workbench) were evaluated and deliberately
# not integrated -- see conversation/task notes; revisit only if whichllm/llmfit
# prove insufficient.

function Test-CommandAvailable ([string]$Name) {
    return [bool](Get-Command $Name -ErrorAction SilentlyContinue)
}

function Get-FirstProperty ($Obj, [string[]]$Names) {
    if (-not $Obj) { return $null }
    foreach ($n in $Names) {
        if ($Obj.PSObject.Properties.Name -contains $n -and $null -ne $Obj.$n) { return $Obj.$n }
    }
    return $null
}

function Install-Whichllm {
    if (Test-CommandAvailable 'whichllm') { return $true }
    Write-Warn 'whichllm is not installed.'
    if (-not (Read-Confirm 'Install whichllm now (uv tool install / pip install)?' -Default $false)) { return $false }

    if (Test-CommandAvailable 'uv') {
        Write-Do 'Running: uv tool install whichllm'
        uv tool install whichllm
    } elseif (Test-CommandAvailable 'pip') {
        Write-Do 'Running: pip install --user whichllm'
        pip install --user whichllm
    } else {
        Write-Warn 'Neither uv nor pip found on PATH. Install Python (or uv) first, then re-run.'
        return $false
    }

    if (-not (Test-CommandAvailable 'whichllm')) {
        Write-Warn 'whichllm still not found on PATH after install. You may need to open a new shell.'
        return $false
    }
    Write-Ok 'whichllm installed.'
    return $true
}

function Invoke-WhichllmJson ([string[]]$ExtraArgs = @()) {
    $allArgs = @('--json') + $ExtraArgs
    try {
        $raw = & whichllm @allArgs 2>$null
        if (-not $raw) { return $null }
        return ($raw -join "`n") | ConvertFrom-Json
    } catch {
        Write-Warn "whichllm invocation failed (whichllm $($allArgs -join ' ')): $_"
        return $null
    }
}

function ConvertTo-WhichllmSummary ($Json) {
    # Real schema captured from whichllm 0.5.15 --json on 2026-08-03:
    # { hardware: {...}, models: [ { rank, model_id, artifact_filename, quant_type,
    #   fit_type, estimated_tok_per_sec, speed_confidence, speed_range_tok_per_sec: [lo, hi],
    #   quality_score, can_run, warnings, ... }, ... ] }
    if (-not $Json) { return $null }
    $top = $null
    if (($Json.PSObject.Properties.Name -contains 'models') -and $Json.models -and $Json.models.Count -gt 0) {
        $top = $Json.models[0]
    } elseif ($Json.PSObject.Properties.Name -contains 'model_id') {
        $top = $Json
    }
    if (-not $top) { return $null }

    $modelId      = Get-FirstProperty $top @('model_id')
    $artifactFile = Get-FirstProperty $top @('artifact_filename')
    $displayName  = if ($artifactFile) { [System.IO.Path]::GetFileNameWithoutExtension($artifactFile) }
                    elseif ($modelId)  { ($modelId -split '/')[-1] }
                    else               { $null }

    return [PSCustomObject]@{
        Name           = $displayName
        ModelId        = $modelId
        ArtifactFile   = $artifactFile
        ArtifactRepoId = Get-FirstProperty $top @('artifact_repo_id')
        Quant        = Get-FirstProperty $top @('quant_type', 'quant')
        FitType      = Get-FirstProperty $top @('fit_type', 'fit')
        TokPerSec    = Get-FirstProperty $top @('estimated_tok_per_sec', 'tokens_per_second', 'speed')
        Confidence   = Get-FirstProperty $top @('speed_confidence', 'confidence')
        SpeedRange   = Get-FirstProperty $top @('speed_range_tok_per_sec', 'speed_range', 'confidence_range')
        QualityScore = Get-FirstProperty $top @('quality_score')
        CanRun       = Get-FirstProperty $top @('can_run')
        Warnings     = Get-FirstProperty $top @('warnings')
        Raw          = $Json
    }
}

function Get-WhichllmHardwareNote ($Json) {
    # Reports the actually-detected memory bandwidth for the primary discrete GPU
    # (via WMI Win32_VideoController inside whichllm), rather than inferring
    # detection success/failure from the per-model speed_confidence label --
    # speed_confidence is frequently "low" for partial_offload fits even when
    # bandwidth WAS detected correctly (that's inherent offload-speed uncertainty).
    if (-not $Json -or -not ($Json.PSObject.Properties.Name -contains 'hardware')) { return $null }
    $gpus = $Json.hardware.gpus
    if (-not $gpus) { return $null }
    $discrete = $gpus | Where-Object { $_.vendor -eq 'nvidia' -or -not $_.shared_memory } | Select-Object -First 1
    if (-not $discrete) { return $null }
    return [PSCustomObject]@{ Name = $discrete.name; BandwidthGbps = $discrete.memory_bandwidth_gbps }
}

function Get-WhichllmRecommendation {
    Write-Section 'whichllm recommendation'

    if (-not (Test-CommandAvailable 'whichllm')) {
        if (-not (Install-Whichllm)) {
            Write-Info 'Skipping whichllm recommendation.'
            return $null
        }
    }

    Write-Do 'Running: whichllm --json  (default / ambitious mode)'
    $defaultJson = Invoke-WhichllmJson
    $default     = ConvertTo-WhichllmSummary $defaultJson

    Write-Do 'Running: whichllm --gpu-only --speed usable --vram-headroom 1GB --json  (conservative mode)'
    $conservativeJson = Invoke-WhichllmJson -ExtraArgs @('--gpu-only', '--speed', 'usable', '--vram-headroom', '1GB')
    $conservative     = ConvertTo-WhichllmSummary $conservativeJson

    $hw = Get-WhichllmHardwareNote -Json $defaultJson
    if ($hw) {
        if ($null -eq $hw.BandwidthGbps) {
            Write-Warn "whichllm could not determine memory bandwidth for $($hw.Name) via WMI -- its speed estimates for this GPU default to low confidence."
        } else {
            Write-Info "Detected GPU: $($hw.Name) ($($hw.BandwidthGbps) GB/s memory bandwidth via WMI)."
        }
    }

    foreach ($s in @($default, $conservative)) {
        if ($s -and $s.Confidence -and ([string]$s.Confidence).ToLower() -eq 'low' -and $hw -and $null -ne $hw.BandwidthGbps) {
            Write-Info "Note: 'low' speed confidence here reflects inherent partial-offload estimation uncertainty (see the model's speed_range), not a hardware-detection failure."
        }
    }

    if ($default) {
        $range = if ($default.SpeedRange) { " range=[$($default.SpeedRange[0])-$($default.SpeedRange[1])]" } else { '' }
        Write-Ok "Default mode top pick      : $($default.Name) [$($default.Quant)] fit=$($default.FitType) speed=$($default.TokPerSec)$range ($($default.Confidence))"
    }
    if ($conservative) {
        $range = if ($conservative.SpeedRange) { " range=[$($conservative.SpeedRange[0])-$($conservative.SpeedRange[1])]" } else { '' }
        Write-Ok "Conservative mode top pick  : $($conservative.Name) [$($conservative.Quant)] fit=$($conservative.FitType) speed=$($conservative.TokPerSec)$range ($($conservative.Confidence))"
    }
    if (-not $default -and -not $conservative) {
        Write-Warn 'whichllm produced no usable output.'
    }

    return @{ Default = $default; Conservative = $conservative; RawDefault = $defaultJson; RawConservative = $conservativeJson }
}

function Install-Llmfit {
    if (Test-CommandAvailable 'llmfit') { return $true }
    Write-Warn 'llmfit is not installed.'
    if (-not (Read-Confirm 'Download the llmfit Windows binary from its latest GitHub release?' -Default $false)) { return $false }

    $repo = 'AlexsJones/llmfit'
    try {
        $rel = Get-LatestRelease -Repo $repo
    } catch {
        Write-Warn "Could not fetch llmfit releases: $_"
        return $false
    }

    $asset = $rel.assets | Where-Object {
        $_.name -match '(?i)windows' -and $_.name -match '(?i)(x86_64|amd64|x64)' -and $_.name -match '\.(zip|exe)$'
    } | Select-Object -First 1
    if (-not $asset) {
        Write-Warn 'Could not find a Windows asset in the latest llmfit release. Available assets:'
        $rel.assets | ForEach-Object { Write-Info "  $($_.name)" }
        return $false
    }

    if (-not (Test-Path $DownloadDir)) { New-Item -ItemType Directory -Path $DownloadDir -Force | Out-Null }
    $toolsDir = Join-Path $ScriptRoot '.tools\llmfit'
    New-Item -ItemType Directory -Path $toolsDir -Force | Out-Null

    if ($asset.name -match '\.zip$') {
        $zip = Join-Path $DownloadDir $asset.name
        Invoke-Download -Url $asset.browser_download_url -OutFile $zip
        Expand-ToDir -Zip $zip -Dest $toolsDir
    } else {
        $exePath = Join-Path $toolsDir 'llmfit.exe'
        Invoke-Download -Url $asset.browser_download_url -OutFile $exePath
    }

    $exe = Get-ChildItem $toolsDir -Filter 'llmfit*.exe' -Recurse | Select-Object -First 1
    if (-not $exe) {
        Write-Warn 'Downloaded llmfit but could not locate llmfit.exe inside the download.'
        return $false
    }

    # Session-only PATH addition; a signed precompiled binary needs no build step,
    # but making the PATH change persistent is left to the user rather than done silently.
    $env:PATH = "$($exe.DirectoryName);$env:PATH"
    Write-Ok "llmfit installed to $($exe.DirectoryName) (added to PATH for this session only)."
    Write-Info 'Add that folder to your permanent PATH if you want llmfit available in new shells.'
    return $true
}

function Invoke-LlmfitJson ([string[]]$ExtraArgs = @()) {
    $allArgs = @('recommend') + $ExtraArgs + @('--json')
    try {
        $raw = & llmfit @allArgs 2>$null
        if (-not $raw) { return $null }
        return ($raw -join "`n") | ConvertFrom-Json
    } catch {
        Write-Warn "llmfit invocation failed (llmfit $($allArgs -join ' ')): $_"
        return $null
    }
}

function ConvertTo-LlmfitSummary ($Json) {
    # Real schema captured from llmfit 1.1.7 --json on 2026-08-03:
    # { models: [ { name, best_quant, estimated_tps, fit_level, score,
    #   score_components: { context, fit, quality, speed }, notes: [...], ... } ], system: {...} }
    if (-not $Json) { return $null }
    $top = $null
    if (($Json.PSObject.Properties.Name -contains 'models') -and $Json.models -and $Json.models.Count -gt 0) {
        $top = $Json.models[0]
    } elseif ($Json.PSObject.Properties.Name -contains 'name') {
        $top = $Json
    }
    if (-not $top) { return $null }

    $rawName = Get-FirstProperty $top @('name', 'model')
    # llmfit's name is a full HF-style repo id (e.g. "Qwen/Qwen2.5-Coder-3B"); use the
    # last path segment for matching against local .gguf filenames, same as whichllm's Name.
    $displayName = if ($rawName) { ($rawName -split '/')[-1] } else { $null }
    $comp        = Get-FirstProperty $top @('score_components')
    $notes       = Get-FirstProperty $top @('notes')

    return [PSCustomObject]@{
        Name          = $displayName
        FullName      = $rawName
        Quant         = Get-FirstProperty $top @('best_quant', 'quant')
        FitType       = Get-FirstProperty $top @('fit_level', 'fit_label', 'run_mode')
        Score         = Get-FirstProperty $top @('score')
        QualityScore  = if ($comp) { Get-FirstProperty $comp @('quality') } else { $null }
        SpeedScore    = if ($comp) { Get-FirstProperty $comp @('speed') } else { $null }
        FitScore      = if ($comp) { Get-FirstProperty $comp @('fit') } else { $null }
        ContextScore  = if ($comp) { Get-FirstProperty $comp @('context') } else { $null }
        TokPerSec     = Get-FirstProperty $top @('estimated_tps', 'measured_tps')
        Justification = if ($notes) { ($notes -join '; ') } else { Get-FirstProperty $top @('justification', 'reason') }
        GgufSources   = Get-FirstProperty $top @('gguf_sources')
        Raw           = $Json
    }
}

function Get-LlmfitRecommendation {
    Write-Section 'llmfit recommendation (cross-check)'

    if (-not (Test-CommandAvailable 'llmfit')) {
        if (-not (Install-Llmfit)) {
            Write-Info 'Skipping llmfit recommendation.'
            return $null
        }
    }

    Write-Do 'Running: llmfit recommend --use-case coding --json'
    $json    = Invoke-LlmfitJson -ExtraArgs @('--use-case', 'coding')
    $summary = ConvertTo-LlmfitSummary $json

    if ($summary) {
        Write-Ok "llmfit top pick: $($summary.Name) [$($summary.Quant)] fit=$($summary.FitType) score=$($summary.Score) tok/s=$($summary.TokPerSec) (quality=$($summary.QualityScore) speed=$($summary.SpeedScore) fit=$($summary.FitScore) context=$($summary.ContextScore))"
        if ($summary.Justification) { Write-Info "  $($summary.Justification)" }
    } else {
        Write-Warn 'llmfit produced no usable output.'
    }

    return @{ Summary = $summary; Raw = $json }
}

function Resolve-RecommendationTieBreak ($Whichllm, $Llmfit) {
    # Deterministic, side-effect-free tie-break used only when whichllm's default pick and
    # llmfit's pick disagree. Rules, in priority order:
    #   1. Never prefer a pick whichllm itself flags as not runnable (can_run: false).
    #   2. Prefer the pick with the higher quality score (both tools report a 0-1 "quality"
    #      component from a quality benchmark, so they're on the same scale).
    #   3. If quality scores are missing/tied, default to llmfit, since its score already
    #      blends quality/speed/fit/context, vs whichllm default mode being explicitly "ambitious".
    $w = if ($Whichllm -and $Whichllm.Default) { $Whichllm.Default } else { $null }
    $l = if ($Llmfit -and $Llmfit.Summary) { $Llmfit.Summary } else { $null }
    if (-not $w -or -not $l) { return $null }
    if ($w.Name -and $l.Name -and ($w.Name -eq $l.Name)) { return $null }

    if (($w.PSObject.Properties.Name -contains 'CanRun') -and ($w.CanRun -eq $false)) {
        return @{ Winner = 'llmfit'; WinnerModel = $l; Reason = "whichllm's own pick is flagged can_run=false" }
    }

    $wQuality = 0.0; $lQuality = 0.0
    $wHasQuality = [double]::TryParse([string]$w.QualityScore, [ref]$wQuality)
    $lHasQuality = [double]::TryParse([string]$l.QualityScore, [ref]$lQuality)

    if ($wHasQuality -and $lHasQuality -and ($wQuality -ne $lQuality)) {
        if ($wQuality -gt $lQuality) {
            return @{ Winner = 'whichllm'; WinnerModel = $w; Reason = "higher quality score ($wQuality vs $lQuality)" }
        }
        return @{ Winner = 'llmfit'; WinnerModel = $l; Reason = "higher quality score ($lQuality vs $wQuality)" }
    }

    return @{ Winner = 'llmfit'; WinnerModel = $l; Reason = 'quality scores unavailable or tied; llmfit score already blends fit/quality/speed/context' }
}

function Show-RecommendationComparison ($Whichllm, $Llmfit) {
    Write-Section 'whichllm vs llmfit'

    $wName = if ($Whichllm -and $Whichllm.Default) { $Whichllm.Default.Name } else { $null }
    $lName = if ($Llmfit -and $Llmfit.Summary) { $Llmfit.Summary.Name } else { $null }

    Write-Host "  whichllm (default)      : $wName" -ForegroundColor White
    if ($Whichllm -and $Whichllm.Conservative) {
        Write-Host "  whichllm (conservative)  : $($Whichllm.Conservative.Name)" -ForegroundColor White
    }
    Write-Host "  llmfit (coding)          : $lName" -ForegroundColor White
    Write-Host ''

    $tieBreak = $null
    if ($wName -and $lName) {
        if ($wName -eq $lName) {
            Write-Ok 'whichllm and llmfit agree on the top model.'
        } else {
            $tieBreak = Resolve-RecommendationTieBreak -Whichllm $Whichllm -Llmfit $Llmfit
            Write-Warn 'whichllm and llmfit DISAGREE on the top model -- review both justifications above.'
            if ($tieBreak) {
                Write-Info "Auto tie-break picked '$($tieBreak.Winner)' -> $($tieBreak.WinnerModel.Name): $($tieBreak.Reason)"
                Write-Info 'This only orders which pick downstream steps (config defaults, download) treat as primary -- both are still shown above.'
            }
        }
    }

    return $tieBreak
}

function Test-BackendMismatch ([string]$RecommendedFitType, [string]$InstalledBuildType) {
    # Flags cases where following the recommendation would require a different
    # llama.cpp build type than what's currently installed (tracked via .buildtype).
    # This is the real analogue of "needs a non-mainline binary" for this repo --
    # there is no VBR-style binary-protection mechanism here to consider.
    if (-not $RecommendedFitType -or -not $InstalledBuildType) { return }
    $needsGpu    = $RecommendedFitType -match 'gpu'
    $hasGpuBuild = $InstalledBuildType -match '^(cuda-|vulkan)'
    if ($needsGpu -and -not $hasGpuBuild) {
        Write-Warn "Recommendation assumes GPU offload ('$RecommendedFitType') but the installed llama.cpp build is '$InstalledBuildType' (no GPU backend)."
        Write-Warn "Run 'install.ps1 -Reconfigure' and pick a CUDA/Vulkan build to follow this recommendation -- that is outside the standard update-only flow."
    }
}

function Write-RecommendationLog ($Recommendation, [string]$ChosenModelName = '') {
    if (-not $Recommendation) { return }
    if (-not (Test-Path $LlamaSwapDir)) { New-Item -ItemType Directory -Path $LlamaSwapDir -Force | Out-Null }

    $logPath = Join-Path $LlamaSwapDir 'recommendation.log'
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("==== $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') ====")

    if ($Recommendation.Whichllm) {
        $w = $Recommendation.Whichllm
        if ($w.Default) {
            $range = if ($w.Default.SpeedRange) { " range=[$($w.Default.SpeedRange[0])-$($w.Default.SpeedRange[1])]" } else { '' }
            $lines.Add("whichllm default      : $($w.Default.Name) [$($w.Default.Quant)] fit=$($w.Default.FitType) speed=$($w.Default.TokPerSec)$range confidence=$($w.Default.Confidence)")
        }
        if ($w.Conservative) {
            $range = if ($w.Conservative.SpeedRange) { " range=[$($w.Conservative.SpeedRange[0])-$($w.Conservative.SpeedRange[1])]" } else { '' }
            $lines.Add("whichllm conservative : $($w.Conservative.Name) [$($w.Conservative.Quant)] fit=$($w.Conservative.FitType) speed=$($w.Conservative.TokPerSec)$range confidence=$($w.Conservative.Confidence)")
        }
    }
    if ($Recommendation.Llmfit -and $Recommendation.Llmfit.Summary) {
        $l = $Recommendation.Llmfit.Summary
        $lines.Add("llmfit (coding)       : $($l.Name) [$($l.Quant)] fit=$($l.FitType) score=$($l.Score) tok/s=$($l.TokPerSec) (quality=$($l.QualityScore) speed=$($l.SpeedScore) fit=$($l.FitScore) context=$($l.ContextScore))")
        if ($l.Justification) { $lines.Add("  justification: $($l.Justification)") }
    }
    if ($Recommendation.TieBreak) {
        $tb = $Recommendation.TieBreak
        $lines.Add("Auto tie-break        : $($tb.Winner) -> $($tb.WinnerModel.Name) ($($tb.Reason))")
    }
    if ($ChosenModelName) {
        $lines.Add("Matched local .gguf   : $ChosenModelName")
    } else {
        $lines.Add('Matched local .gguf   : (none found in model directory yet)')
    }
    $lines.Add('')

    Add-Content -Path $logPath -Value ($lines -join "`r`n") -Encoding UTF8
    Write-Ok "Decision logged to $logPath"
}

function Get-RecommendationHintFor ([string]$ModelName) {
    if (-not $script:Recommendation) { return $null }
    $w = if ($script:Recommendation.Whichllm -and $script:Recommendation.Whichllm.Default) { $script:Recommendation.Whichllm.Default } else { $null }
    $l = if ($script:Recommendation.Llmfit -and $script:Recommendation.Llmfit.Summary) { $script:Recommendation.Llmfit.Summary } else { $null }

    # When whichllm and llmfit disagree, check whichever the tie-break picked first.
    $candidates = @()
    if ($script:Recommendation.TieBreak -and $script:Recommendation.TieBreak.Winner -eq 'llmfit') {
        $candidates += $l; $candidates += $w
    } else {
        $candidates += $w; $candidates += $l
    }
    foreach ($c in $candidates) {
        if ($c -and $c.Name -and $ModelName -like "*$($c.Name)*") { return $c }
    }
    return $null
}

function Merge-RecommendationDefaults ([hashtable]$Base, $Hint) {
    $merged = $Base.Clone()
    if ($Hint.FitType) { $merged.FullGpu = ($Hint.FitType -notmatch 'cpu') }
    return $merged
}

function Invoke-RecommendFlow ([string]$InstalledBuildType = '') {
    Write-Section 'Model Recommendation (-Recommend)'
    Write-Info 'Invoking whichllm and/or llmfit as external decision engines -- no scoring is done locally in this script.'
    Write-Host ''

    $whichllm = Get-WhichllmRecommendation

    $llmfit = $null
    if (Read-Confirm 'Also cross-check with llmfit?' -Default $true) {
        $llmfit = Get-LlmfitRecommendation
    }

    $tieBreak = Show-RecommendationComparison -Whichllm $whichllm -Llmfit $llmfit

    $primary = if ($tieBreak -and $tieBreak.Winner -eq 'llmfit') { $tieBreak.WinnerModel } `
               elseif ($whichllm -and $whichllm.Default) { $whichllm.Default } `
               else { $null }
    $fitType = if ($primary) { $primary.FitType } else { $null }
    Test-BackendMismatch -RecommendedFitType $fitType -InstalledBuildType $InstalledBuildType

    return @{ Whichllm = $whichllm; Llmfit = $llmfit; TieBreak = $tieBreak }
}

# -------------------------------------------------------------------------------
# Recommendation download (opt-in, always explicitly confirmed -- never silent)
# -------------------------------------------------------------------------------

function Get-HuggingFaceFileList ([string]$Repo) {
    try {
        $meta = Invoke-RestMethod -Uri "https://huggingface.co/api/models/$Repo" -Headers @{ 'User-Agent' = 'llama-installer/1.0' }
        return @($meta.siblings | ForEach-Object { $_.rfilename })
    } catch {
        Write-Warn "Could not query Hugging Face repo '$Repo': $_"
        return @()
    }
}

function Select-GgufFileForQuant ([string[]]$Files, [string]$Quant) {
    $ggufFiles = @($Files | Where-Object { $_ -like '*.gguf' -and $_ -notlike '*mmproj*' })
    if ($ggufFiles.Count -eq 0) { return $null }
    if ($Quant) {
        $match = @($ggufFiles | Where-Object { $_ -match [regex]::Escape($Quant) })
        if ($match.Count -gt 0) { return $match | Select-Object -First 1 }
    }
    return $ggufFiles | Select-Object -First 1
}

function Resolve-RecommendationDownload ($Hint) {
    # whichllm gives an exact repo+filename when it found a measured GGUF mirror.
    if (($Hint.PSObject.Properties.Name -contains 'ArtifactRepoId') -and $Hint.ArtifactRepoId -and $Hint.ArtifactFile) {
        return @{ Repo = $Hint.ArtifactRepoId; FileName = $Hint.ArtifactFile }
    }
    # llmfit only gives candidate repos (gguf_sources); resolve the actual filename via the HF API.
    if (($Hint.PSObject.Properties.Name -contains 'GgufSources') -and $Hint.GgufSources) {
        foreach ($src in @($Hint.GgufSources)) {
            $repo = Get-FirstProperty $src @('repo')
            if (-not $repo) { continue }
            $files = Get-HuggingFaceFileList -Repo $repo
            $file  = Select-GgufFileForQuant -Files $files -Quant $Hint.Quant
            if ($file) { return @{ Repo = $repo; FileName = $file } }
        }
    }
    return $null
}

function Invoke-RecommendationDownload ($Recommendation, [string]$ModelDir) {
    if (-not $Recommendation) { return }

    $options = New-Object System.Collections.Generic.List[hashtable]
    if ($Recommendation.Whichllm -and $Recommendation.Whichllm.Default)      { $options.Add(@{ Label = 'whichllm (default)';      Hint = $Recommendation.Whichllm.Default }) }
    if ($Recommendation.Whichllm -and $Recommendation.Whichllm.Conservative) { $options.Add(@{ Label = 'whichllm (conservative)'; Hint = $Recommendation.Whichllm.Conservative }) }
    if ($Recommendation.Llmfit -and $Recommendation.Llmfit.Summary)         { $options.Add(@{ Label = 'llmfit (coding)';          Hint = $Recommendation.Llmfit.Summary }) }
    if ($options.Count -eq 0) { return }

    Write-Host ''
    if (-not $Full -and -not (Read-Confirm 'Download one of the recommended GGUF models now?' -Default $false)) {
        Write-Info 'Skipping model download.'
        return
    }

    Write-Host ''
    Write-Host '  Choose which recommendation to download:' -ForegroundColor Cyan
    $winnerIdx = -1
    for ($i = 0; $i -lt $options.Count; $i++) {
        $h = $options[$i].Hint
        $isWinner = $Recommendation.TieBreak -and $Recommendation.TieBreak.WinnerModel -and ($Recommendation.TieBreak.WinnerModel.Name -eq $h.Name)
        if ($isWinner) { $winnerIdx = $i }
        $tag = if ($isWinner) { '  [tie-break pick]' } else { '' }
        Write-Host "    [$($i + 1)] $($options[$i].Label): $($h.Name) [$($h.Quant)]$tag" -ForegroundColor White
    }
    Write-Host "    [0] Cancel" -ForegroundColor White
    Write-Host ''

    $choiceIdx      = 0
    $preResolved    = $null
    if ($Full) {
        if ($winnerIdx -ge 0) {
            $choiceIdx = $winnerIdx + 1
        } else {
            # No tie-break decision (e.g. llmfit was skipped) -- prefer the first
            # option that actually has a downloadable GGUF mirror instead of
            # blindly taking the "default" pick, which is often the most
            # ambitious/low-confidence estimate with no real mirror at all.
            $resolvableIdx = -1
            for ($i = 0; $i -lt $options.Count; $i++) {
                $r = Resolve-RecommendationDownload -Hint $options[$i].Hint
                if ($r) { $resolvableIdx = $i; $preResolved = $r; break }
            }
            $choiceIdx = if ($resolvableIdx -ge 0) { $resolvableIdx + 1 } else { 1 }
        }
        Write-Info "Auto-selected: $($options[$choiceIdx - 1].Label)"
    } else {
        $choiceStr = (Read-Host '  Selection').Trim()
        if (-not [int]::TryParse($choiceStr, [ref]$choiceIdx) -or $choiceIdx -lt 1 -or $choiceIdx -gt $options.Count) {
            Write-Info 'Cancelled.'
            return
        }
    }

    $hint   = $options[$choiceIdx - 1].Hint
    $target = if ($preResolved) { $preResolved } else { Resolve-RecommendationDownload -Hint $hint }
    if (-not $target) {
        Write-Warn "Could not resolve a downloadable GGUF source for '$($hint.Name)'. You'll need to find and download it manually."
        return
    }

    Write-Do "Resolved: https://huggingface.co/$($target.Repo)/resolve/main/$($target.FileName)"
    if (-not (Read-Confirm "Download $($target.FileName) from $($target.Repo) into ${ModelDir}?" -Default $true)) {
        Write-Info 'Download cancelled.'
        return
    }

    if (-not (Test-Path $ModelDir)) { New-Item -ItemType Directory -Path $ModelDir -Force | Out-Null }
    $destPath = Join-Path $ModelDir $target.FileName
    if (Test-Path $destPath) {
        Write-Warn "$($target.FileName) already exists in $ModelDir."
        if (-not (Read-Confirm 'Overwrite?' -Default $false)) { return }
    }

    Invoke-Download -Url "https://huggingface.co/$($target.Repo)/resolve/main/$($target.FileName)?download=true" -OutFile $destPath
    Write-Ok "Downloaded to $destPath"
}

# -------------------------------------------------------------------------------
# Model directory selection
# -------------------------------------------------------------------------------

function Select-ModelDirectory ([bool]$ForceNew = $false) {
    Write-Section 'Model Directory'

    $saved      = Read-Settings
    $defaultDir = if ($saved.ModelDir -and (Test-Path $saved.ModelDir)) {
        $saved.ModelDir
    } else {
        Join-Path $ScriptRoot 'models'
    }

    if ($ForceNew) {
        Write-Host '  Reconfigure mode -- choose a model directory.' -ForegroundColor Cyan
        Write-Host ''
        $customDir = (Read-Host "  Model directory [$defaultDir]").Trim()
        $modelDir  = if ([string]::IsNullOrEmpty($customDir)) { $defaultDir } else { $customDir }
        if ([string]::IsNullOrEmpty($modelDir)) {
            Write-Warn 'No directory specified.'
            return $null
        }
    }
    else {
        Write-Host '  Where are your .gguf model files located?' -ForegroundColor Cyan
        Write-Host '  Press Enter to use the default, or type a custom path.' -ForegroundColor DarkGray
        Write-Host ''

        $customDir = (Read-Host "  Model directory [$defaultDir]").Trim()
        $modelDir  = if ([string]::IsNullOrEmpty($customDir)) { $defaultDir } else { $customDir }
    }

    if (-not $ForceNew -and $modelDir -eq $defaultDir -and -not (Test-Path $modelDir)) {
        New-Item -ItemType Directory -Path $modelDir -Force | Out-Null
        Write-Ok "Created $modelDir"
        Write-Host ''
        Write-Host '  Please place your .gguf model files in:' -ForegroundColor Yellow
        Write-Host "    $modelDir" -ForegroundColor White
        Write-Host ''
        $null = Read-Host '  Press Enter when ready to scan for models'
    } elseif (-not (Test-Path $modelDir)) {
        Write-Warn "Directory not found: $modelDir"
        Write-Info 'Skipping config.yaml and opencode.json.'
        return $null
    }

    return $modelDir
}

# -------------------------------------------------------------------------------
# VRAM auto-tuning -- picks per-model --ctx-size / --gpu-layers from actual GGUF
# metadata and detected VRAM, instead of applying one blanket setting to every
# model regardless of size (which overflows VRAM into slow shared/system RAM
# for larger models -- see benchmark-results from real runs on an RTX 3050
# Laptop, where a uniform --gpu-layers 999 --ctx-size 65536 dropped a 7B model
# to ~0.8 tok/s).
# -------------------------------------------------------------------------------

function Read-GgufString ([System.IO.BinaryReader]$Reader) {
    $len = $Reader.ReadUInt64()
    if ($len -eq 0) { return '' }
    $bytes = $Reader.ReadBytes([int]$len)
    return [System.Text.Encoding]::UTF8.GetString($bytes)
}

function Read-GgufValue ([System.IO.BinaryReader]$Reader, [uint32]$Type) {
    switch ($Type) {
        0  { return $Reader.ReadByte() }                      # UINT8
        1  { return $Reader.ReadSByte() }                     # INT8
        2  { return $Reader.ReadUInt16() }                    # UINT16
        3  { return $Reader.ReadInt16() }                     # INT16
        4  { return $Reader.ReadUInt32() }                    # UINT32
        5  { return $Reader.ReadInt32() }                     # INT32
        6  { return $Reader.ReadSingle() }                    # FLOAT32
        7  { return ($Reader.ReadByte() -ne 0) }               # BOOL
        8  { return (Read-GgufString $Reader) }                # STRING
        10 { return $Reader.ReadUInt64() }                    # UINT64
        11 { return $Reader.ReadInt64() }                     # INT64
        12 { return $Reader.ReadDouble() }                    # FLOAT64
        9 {                                                    # ARRAY
            $elemType = $Reader.ReadUInt32()
            $arrLen   = $Reader.ReadUInt64()
            $arr = New-Object System.Collections.Generic.List[object]
            for ($i = [uint64]0; $i -lt $arrLen; $i++) { $arr.Add((Read-GgufValue $Reader $elemType)) }
            return $arr
        }
        default { throw "Unknown GGUF value type $Type" }
    }
}

function Read-GgufMetadata ([string]$Path) {
    # Minimal GGUF (v2/v3) metadata-only parser -- just enough to read the
    # architecture hyperparameters needed for VRAM/KV-cache sizing, without
    # depending on llama.cpp's own tooling being installed.
    # A just-downloaded file can briefly be locked or present an inconsistent/still-
    # flushing view to a new file handle (AV real-time scanning is the common cause
    # on Windows). Retry the whole open+parse as one unit so either failure mode
    # -- OpenRead throwing, or a truncated/garbage read causing a parse error --
    # gets retried, instead of only covering the open step.
    $maxAttempts = 8
    $lastError   = $null
    for ($attempt = 1; $attempt -le $maxAttempts; $attempt++) {
        $result = @{}
        $fs = $null
        try {
            $fs = [System.IO.File]::OpenRead($Path)
            $br = New-Object System.IO.BinaryReader($fs)
            $magic = $br.ReadBytes(4)
            if (($magic[0] -ne 0x47) -or ($magic[1] -ne 0x47) -or ($magic[2] -ne 0x55) -or ($magic[3] -ne 0x46)) {
                return $result   # not a GGUF file -- no point retrying
            }
            $null = $br.ReadUInt32()      # version
            $null = $br.ReadUInt64()      # tensor_count
            $kvCount = $br.ReadUInt64()

            for ($i = [uint64]0; $i -lt $kvCount; $i++) {
                $key   = Read-GgufString $br
                $type  = $br.ReadUInt32()
                $value = Read-GgufValue $br $type
                $result[$key] = $value
            }
            return $result
        } catch {
            $lastError = $_.Exception.Message
        } finally {
            if ($fs) { $fs.Close() }
        }
        if ($attempt -lt $maxAttempts) { Start-Sleep -Milliseconds (500 * $attempt) }
    }
    Write-Warn "Giving up reading GGUF metadata from '$Path' after $maxAttempts attempts: $lastError"
    return @{}
}

function Get-GgufModelInfo ([string]$Path) {
    $meta = Read-GgufMetadata -Path $Path
    if (-not $meta -or -not $meta.ContainsKey('general.architecture')) { return $null }
    $arch = $meta['general.architecture']

    $blockCount  = $meta["$arch.block_count"]
    $headCount   = $meta["$arch.attention.head_count"]
    $headCountKv = $meta["$arch.attention.head_count_kv"]
    $embedLength = $meta["$arch.embedding_length"]
    $ctxLength   = $meta["$arch.context_length"]

    if (-not $headCountKv) { $headCountKv = $headCount }   # no GQA -> same as head_count
    if (-not $blockCount -or -not $headCount -or -not $embedLength) { return $null }

    return [PSCustomObject]@{
        Architecture    = $arch
        BlockCount      = [int]$blockCount
        HeadCount       = [int]$headCount
        HeadCountKv     = [int]$headCountKv
        EmbeddingLength = [int]$embedLength
        HeadDim         = [double]$embedLength / [double]$headCount
        MaxContext      = if ($ctxLength) { [int]$ctxLength } else { 0 }
        FileSizeBytes   = (Get-Item $Path).Length
    }
}

function Get-GpuVramMb {
    if (-not (Get-Command nvidia-smi -ErrorAction SilentlyContinue)) { return $null }
    try {
        $line = (nvidia-smi --query-gpu=memory.total --format=csv,noheader,nounits 2>$null) | Select-Object -First 1
        if ($line) { return [int]($line.Trim()) }
    } catch { }
    return $null
}

function Get-TunedModelParams ($Info, [int]$DesiredCtx, [int]$VramMb, [bool]$KvQuant) {
    # KV cache bytes/token = 2 (K+V) * n_layers * n_kv_heads * head_dim * bytes_per_element.
    # q8_0 is ~1 byte/element (plus small per-block overhead); unquantized (f16) is 2 bytes.
    $bytesPerKvElem  = if ($KvQuant) { 1.0625 } else { 2.0 }
    $kvBytesPerToken = 2 * $Info.BlockCount * $Info.HeadCountKv * $Info.HeadDim * $bytesPerKvElem

    $headroomMb  = 768   # OS desktop/compositor/other GPU clients
    $computeMb   = 512   # rough allowance for compute buffers/activations
    $availableMb = $VramMb - $headroomMb - $computeMb
    $weightMb    = $Info.FileSizeBytes / 1MB

    $maxCtxAllowed = if ($Info.MaxContext -gt 0) { [Math]::Min($DesiredCtx, $Info.MaxContext) } else { $DesiredCtx }
    $ctxSteps = @($maxCtxAllowed, 32768, 16384, 8192, 4096, 2048) |
                Where-Object { $_ -gt 0 -and $_ -le $maxCtxAllowed } |
                Sort-Object -Descending -Unique

    # Try full GPU offload first, shrinking context until weights + KV cache fit.
    foreach ($ctx in $ctxSteps) {
        $kvMb = ($kvBytesPerToken * $ctx) / 1MB
        if (($weightMb + $kvMb) -le $availableMb) {
            return @{ CtxSize = $ctx; GpuLayers = 999; FullOffload = $true; EstimatedVramMb = [Math]::Round($weightMb + $kvMb) }
        }
    }

    # Doesn't fit even at the smallest context with full offload -- partially offload layers.
    $floorCtx = if ($ctxSteps.Count -gt 0) { $ctxSteps[-1] } else { [Math]::Min(2048, [Math]::Max($maxCtxAllowed, 1)) }
    $kvMb = ($kvBytesPerToken * $floorCtx) / 1MB
    $vramForWeights = $availableMb - $kvMb

    if ($vramForWeights -le 0 -or $Info.BlockCount -le 0) {
        return @{ CtxSize = $floorCtx; GpuLayers = 0; FullOffload = $false; EstimatedVramMb = [Math]::Round([Math]::Max($kvMb, 0)) }
    }
    $perLayerMb = $weightMb / $Info.BlockCount
    $layersFit  = [Math]::Max(0, [Math]::Min($Info.BlockCount, [int]([Math]::Floor($vramForWeights / $perLayerMb))))

    return @{ CtxSize = $floorCtx; GpuLayers = $layersFit; FullOffload = $false; EstimatedVramMb = [Math]::Round(($layersFit * $perLayerMb) + $kvMb) }
}

function Read-AutoTuneSharedParams {
    # Like Read-ModelParams, minus the context-size/GPU-offload prompts -- those are
    # computed per model instead of asked once for all models.
    $d = (Read-Settings).Params

    $ctxStr = (Read-Host "  Ideal context window size, used where VRAM allows it [$($d.CtxVal)]").Trim()
    $ctxVal = 0
    if (-not [int]::TryParse($ctxStr, [ref]$ctxVal) -or $ctxVal -le 0) { $ctxVal = $d.CtxVal }

    $outStr = (Read-Host "  Max output tokens for opencode [$($d.OutVal)]").Trim()
    $outVal = 0
    if (-not [int]::TryParse($outStr, [ref]$outVal) -or $outVal -le 0) { $outVal = $d.OutVal }

    $parallelStr = (Read-Host "  Parallel requests (--parallel) [$($d.Parallel)]").Trim()
    $parallelVal = 0
    if (-not [int]::TryParse($parallelStr, [ref]$parallelVal) -or $parallelVal -le 0) { $parallelVal = $d.Parallel }

    $kvQuantDefault = if ($null -ne $d.KvQuant) { $d.KvQuant } else { $true }
    $kvQuant = Read-Confirm 'KV Cache Quantization (--cache-type-k/v q8_0, reduces VRAM -- recommended for auto-tuning)?' -Default $kvQuantDefault

    $tempStr    = Read-OptionalParam 'Temperature     ' $d.TempStr
    $topPStr    = Read-OptionalParam 'Top_P           ' $d.TopPStr
    $topKStr    = Read-OptionalParam 'Top_K           ' $d.TopKStr
    $minPStr    = Read-OptionalParam 'Min_P           ' $d.MinPStr
    $repPenStr  = Read-OptionalParam 'Repeat Penalty  ' $d.RepPenStr
    $presPenStr = Read-OptionalParam 'Presence Penalty' $d.PresPenStr

    return @{
        CtxVal = $ctxVal;  OutVal      = $outVal
        Parallel = $parallelVal
        KvQuant = $kvQuant; TempStr    = $tempStr
        TopPStr = $topPStr; TopKStr    = $topKStr
        MinPStr = $minPStr; RepPenStr  = $repPenStr
        PresPenStr = $presPenStr
    }
}

function Get-AutoTunedParamsForModels ($Files) {
    $vramMb = Get-GpuVramMb
    if (-not $vramMb) {
        Write-Warn 'Could not detect NVIDIA GPU VRAM via nvidia-smi -- auto-tune is unavailable.'
        return $null
    }
    Write-Info "Detected GPU VRAM: $vramMb MB"

    Write-Host ''
    Write-Host '  -- Auto-tune shared settings (context/GPU offload are computed per model) --' -ForegroundColor Yellow
    Write-Host ''
    $baseParams = Read-AutoTuneSharedParams
    Save-Settings @{ Params = $baseParams }
    Write-Host ''

    $result = @{}
    foreach ($file in $Files) {
        $name = [System.IO.Path]::GetFileNameWithoutExtension($file.Name)
        $info = Get-GgufModelInfo -Path $file.FullName
        if (-not $info) {
            Write-Warn "Could not read GGUF metadata for '$name' -- will configure it manually instead."
            continue
        }

        $tuned = Get-TunedModelParams -Info $info -DesiredCtx $baseParams.CtxVal -VramMb $vramMb -KvQuant $baseParams.KvQuant
        $entryParams = $baseParams.Clone()
        $entryParams.CtxVal = $tuned.CtxSize
        if ($tuned.FullOffload) {
            $entryParams.FullGpu   = $true
            $entryParams.GpuLayers = $null
        } else {
            $entryParams.FullGpu   = $false
            $entryParams.GpuLayers = $tuned.GpuLayers
        }

        $offloadLabel = if ($tuned.FullOffload) { 'full GPU offload' } else { "$($tuned.GpuLayers)/$($info.BlockCount) layers on GPU" }
        Write-Ok "$name -> ctx=$($tuned.CtxSize), $offloadLabel (est. ~$($tuned.EstimatedVramMb) MB VRAM)"
        $result[$name] = $entryParams
    }
    return $result
}

# -------------------------------------------------------------------------------
# Parameter helpers  (shared between config wizard and --scan)
# -------------------------------------------------------------------------------

function Read-ModelParams ([hashtable]$Defaults = $null) {
    $d = if ($Defaults) { $Defaults } else { (Read-Settings).Params }

    $ctxStr = (Read-Host "  Context window size [$($d.CtxVal)]").Trim()
    $ctxVal = 0
    if (-not [int]::TryParse($ctxStr, [ref]$ctxVal) -or $ctxVal -le 0) { $ctxVal = $d.CtxVal }

    $outStr = (Read-Host "  Max output tokens for opencode [$($d.OutVal)]").Trim()
    $outVal = 0
    if (-not [int]::TryParse($outStr, [ref]$outVal) -or $outVal -le 0) { $outVal = $d.OutVal }

    $fullGpu    = Read-Confirm 'Load model fully on GPU (--gpu-layers 999)?' -Default $d.FullGpu

    $parallelStr = (Read-Host "  Parallel requests (--parallel) [$($d.Parallel)]").Trim()
    $parallelVal = 0
    if (-not [int]::TryParse($parallelStr, [ref]$parallelVal) -or $parallelVal -le 0) { $parallelVal = $d.Parallel }

    $kvQuantDefault = if ($null -ne $d.KvQuant) { $d.KvQuant } else { (Read-Settings).Params.KvQuant }
    $kvQuant    = Read-Confirm 'KV Cache Quantization (--cache-type-k/v q8_0, reduces VRAM)?' -Default $kvQuantDefault

    $tempStr    = Read-OptionalParam 'Temperature     ' $d.TempStr
    $topPStr    = Read-OptionalParam 'Top_P           ' $d.TopPStr
    $topKStr    = Read-OptionalParam 'Top_K           ' $d.TopKStr
    $minPStr    = Read-OptionalParam 'Min_P           ' $d.MinPStr
    $repPenStr  = Read-OptionalParam 'Repeat Penalty  ' $d.RepPenStr
    $presPenStr = Read-OptionalParam 'Presence Penalty' $d.PresPenStr

    $params = @{
        CtxVal = $ctxVal;  OutVal      = $outVal
        FullGpu = $fullGpu; Parallel   = $parallelVal
        KvQuant = $kvQuant; TempStr    = $tempStr
        TopPStr = $topPStr; TopKStr    = $topKStr
        MinPStr = $minPStr; RepPenStr  = $repPenStr
        PresPenStr = $presPenStr
    }
    return $params
}

function Build-ModelEntry ([string]$Name, [string]$ModelPath, [hashtable]$Params) {
    $llamaServerExe = Join-Path $LlamaCppDir 'llama-server.exe'
    $cmd = "$llamaServerExe -m `"$ModelPath`" --port `${PORT} --ctx-size $($Params.CtxVal)"
    if ($Params.FullGpu)                                         { $cmd += ' --gpu-layers 999' }
    elseif ($Params.GpuLayers)                                   { $cmd += " --gpu-layers $($Params.GpuLayers)" }
    if ($Params.Parallel -gt 1)                                  { $cmd += " --parallel $($Params.Parallel)" }
    if ($Params.KvQuant)                                         { $cmd += ' --cache-type-k q8_0 --cache-type-v q8_0' }
    if (-not [string]::IsNullOrEmpty($Params.TempStr))          { $cmd += " --temp $($Params.TempStr)" }
    if (-not [string]::IsNullOrEmpty($Params.TopPStr))          { $cmd += " --top-p $($Params.TopPStr)" }
    if (-not [string]::IsNullOrEmpty($Params.TopKStr))          { $cmd += " --top-k $($Params.TopKStr)" }
    if (-not [string]::IsNullOrEmpty($Params.MinPStr))          { $cmd += " --min-p $($Params.MinPStr)" }
    if (-not [string]::IsNullOrEmpty($Params.RepPenStr))        { $cmd += " --repeat-penalty $($Params.RepPenStr)" }
    if (-not [string]::IsNullOrEmpty($Params.PresPenStr))       { $cmd += " --presence-penalty $($Params.PresPenStr)" }
    return @{ Name = $Name; Cmd = $cmd; ContextLimit = $Params.CtxVal; OutputLimit = $Params.OutVal }
}

function New-StartBatContent ([string]$SwapExe, [string]$ConfigPath, [string]$ListenAddr) {
    # Best-effort switch to the Windows "High performance" power plan before launching
    # llama-swap, since it serves indefinitely -- no restore needed, unlike the
    # benchmark flow's Set-MaxPerformanceMode/Restore-PerformanceMode pair below.
    # Silently ignored if it fails (e.g. no admin rights); llama-swap still starts.
    return "@echo off`r`npowercfg /setactive 8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c >nul 2>&1`r`n`"$SwapExe`" --config `"$ConfigPath`" --listen $ListenAddr`r`npause`r`n"
}

function Write-SwapConfig ([System.Collections.Generic.List[hashtable]]$Models, [string]$ConfigPath) {
    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.AppendLine('healthCheckTimeout: 60')
    [void]$sb.AppendLine('globalTTL: 600')
    [void]$sb.AppendLine('startPort: 8081')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('models:')
    if ($Models.Count -eq 0) {
        [void]$sb.AppendLine('  # No models defined.')
    } else {
        foreach ($m in $Models) {
            $yamlCmd = $m.Cmd -replace "'", "''"
            [void]$sb.AppendLine("  $($m.Name):")
            [void]$sb.AppendLine("    cmd: '$yamlCmd'")
        }
    }
    Set-Content -Path $ConfigPath -Value $sb.ToString() -Encoding UTF8
}

# -------------------------------------------------------------------------------
# llama-swap  config.yaml
# -------------------------------------------------------------------------------

function New-OpencodeConfig ([string]$BaseUrl, $Models) {
    Write-Section 'opencode - opencode.json'

    if (-not (Read-Confirm 'Create / update opencode.json?')) {
        Write-Info 'Skipping opencode configuration.'
        return
    }

    $opencodeDir  = Join-Path $env:USERPROFILE '.config\opencode'
    $opencodeFile = Join-Path $opencodeDir 'opencode.json'

    if (-not (Test-Path $opencodeDir)) {
        New-Item -ItemType Directory -Path $opencodeDir -Force | Out-Null
    }

    $apiUrl = "$BaseUrl/v1"

    # Build the models object block -- each model is a keyed entry with name + limits
    $modelEntries = [System.Collections.Generic.List[string]]::new()
    foreach ($m in $Models) {
        $entry = @"
        "$($m.Name)": {
          "name": "$($m.Name)",
          "limit": {
            "context": $($m.ContextLimit),
            "output": $($m.OutputLimit)
          }
        }
"@
        $modelEntries.Add($entry.TrimEnd())
    }
    $modelsBlock = $modelEntries -join ",`n"

    $json = @"
{
  "`$schema": "https://opencode.ai/config.json",
  "provider": {
    "llama-swap": {
      "npm": "@ai-sdk/openai-compatible",
      "name": "llama-swap",
      "options": {
        "baseURL": "$apiUrl"
      },
      "models": {
$modelsBlock
      }
    }
  }
}
"@

    Set-Content -Path $opencodeFile -Value $json -Encoding UTF8
    Write-Ok "opencode.json written to $opencodeFile"
}

# -------------------------------------------------------------------------------
# Scan helpers
# -------------------------------------------------------------------------------

function Parse-CmdString ([string]$Cmd) {
    $p = @{
        CtxVal = 65536; OutVal = 8192; FullGpu = $true
        Parallel = 1; KvQuant = $null
        TempStr = ''; TopPStr = ''; TopKStr = ''
        MinPStr = ''; RepPenStr = ''; PresPenStr = ''
    }
    if ($Cmd -match '--ctx-size\s+(\d+)')            { $p.CtxVal     = [int]$Matches[1] }
    if ($Cmd -match '--gpu-layers\s+999')            { $p.FullGpu    = $true }
    if ($Cmd -match '--parallel\s+(\d+)')            { $p.Parallel   = [int]$Matches[1] }
    if ($Cmd -match '--cache-type-k')                { $p.KvQuant    = $true }
    if ($Cmd -match '--temp\s+([\d.]+)')             { $p.TempStr    = $Matches[1] }
    if ($Cmd -match '--top-p\s+([\d.]+)')            { $p.TopPStr    = $Matches[1] }
    if ($Cmd -match '--top-k\s+(\d+)')               { $p.TopKStr    = $Matches[1] }
    if ($Cmd -match '--min-p\s+([\d.]+)')            { $p.MinPStr    = $Matches[1] }
    if ($Cmd -match '--repeat-penalty\s+([\d.]+)')   { $p.RepPenStr  = $Matches[1] }
    if ($Cmd -match '--presence-penalty\s+([\d.]+)') { $p.PresPenStr = $Matches[1] }
    return $p
}

function Read-ConfigModels {
    $configPath = Join-Path $LlamaSwapDir 'config.yaml'
    $result = @{}
    if (-not (Test-Path $configPath)) { return $result }
    $lines = Get-Content $configPath
    $currentModel = $null
    foreach ($line in $lines) {
        if ($line -match '^  ([^#][^:]*):$') {
            $currentModel = $Matches[1].Trim()
        } elseif ($currentModel -and $line -match "^    cmd:\s+'(.*)'$") {
            $result[$currentModel] = $Matches[1] -replace "''", "'"
            $currentModel = $null
        }
    }
    return $result
}

function Read-OpencodeModels {
    $opencodeFile = Join-Path $env:USERPROFILE '.config\opencode\opencode.json'
    $result = @{}
    if (-not (Test-Path $opencodeFile)) { return $result }
    try {
        $json     = Get-Content $opencodeFile -Raw | ConvertFrom-Json
        $provider = $json.provider.'llama-swap'
        if ($provider -and $provider.models) {
            $provider.models.PSObject.Properties | ForEach-Object {
                $result[$_.Name] = @{
                    Context = [int]$_.Value.limit.context
                    Output  = [int]$_.Value.limit.output
                }
            }
        }
    } catch { }
    return $result
}

function Read-ExistingListenAddr {
    $batFile = Join-Path $ScriptRoot 'start-llama-swap.bat'
    if (Test-Path $batFile) {
        $content = Get-Content $batFile -Raw
        if ($content -match '--listen\s+(\S+)') { return $Matches[1] }
    }
    return 'localhost:8080'
}

# -------------------------------------------------------------------------------
# Benchmarking (-Benchmark)
#
# Modeled on BjornMelin/local-llm-workbench's ollama-benchmarks (speed/memory/
# context CSV benchmarks), adapted for llama.cpp/llama-swap instead of Ollama:
#   - Speed/context use the real "timings" block llama.cpp's /completion
#     endpoint returns (actual predicted-token counts), rather than the
#     word-count-based estimate the Ollama scripts use.
#   - Memory samples the llama-swap/llama-server process tree + nvidia-smi
#     during a single longer generation, since llama.cpp keeps the model
#     resident rather than spawning per-request like `ollama run`.
#   - Context here sweeps up to the model's *already-configured* --ctx-size
#     (read from opencode.json / config.yaml), since unlike Ollama's
#     --num_ctx, llama.cpp's context size is fixed at server startup and
#     can't be overridden per-request.
# -------------------------------------------------------------------------------

function Set-MaxPerformanceMode {
    # Ported from ALTICAP_lib_config.ps1's shared power-management helper: switches
    # Windows to the High/Ultimate Performance power plan and sets the NVIDIA driver's
    # "Prefer Maximum Performance" PowerMizer level, so benchmark tok/s numbers aren't
    # skewed by power-saving throttling. Best-effort -- registry changes need admin
    # rights and are silently skipped otherwise. Pair with Restore-PerformanceMode.
    $state = @{ PreviousPlan = $null; NvRegPath = $null; OnBattery = $false }

    $bat = Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue | Select-Object -First 1
    $state.OnBattery = [bool]($bat -and $bat.BatteryStatus -eq 1)
    if ($state.OnBattery) {
        Write-Warn 'Running on battery -- plug in for best benchmark performance.'
    }

    $raw = powercfg /getactivescheme 2>$null
    if ($raw -match 'GUID[: ]+([a-f0-9]{8}-[a-f0-9-]+)') { $state.PreviousPlan = $Matches[1] }
    powercfg /setactive 8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c 2>$null
    if ($LASTEXITCODE -eq 0) {
        Write-Ok 'Power plan -> High performance'
    } else {
        powercfg /duplicatescheme e9a42b02-d5df-448d-aa00-03f14749eb61 2>$null
        $up = (powercfg /list 2>$null) | Where-Object { $_ -match 'e9a42b02' } |
              ForEach-Object { if ($_ -match 'GUID[: ]+([a-f0-9]{8}-[a-f0-9-]+)') { $Matches[1] } }
        if ($up) {
            powercfg /setactive $up 2>$null
            Write-Ok 'Power plan -> Ultimate performance'
        }
    }

    $nvClass = 'HKLM:\SYSTEM\CurrentControlSet\Control\Class\{4d36e968-e325-11ce-bfc1-08002be10318}'
    try {
        $nvKey = Get-ChildItem $nvClass -ErrorAction Stop |
                 Where-Object {
                     $d = (Get-ItemProperty $_.PSPath -Name 'DriverDesc' -ErrorAction SilentlyContinue).DriverDesc
                     $d -and ($d -like '*GeForce*' -or $d -like '*RTX*' -or $d -like '*GTX*' -or $d -like '*Quadro*')
                 } | Select-Object -First 1
        if ($nvKey) {
            Set-ItemProperty $nvKey.PSPath 'PowerMizerEnable'  1 -Type DWord -ErrorAction Stop
            Set-ItemProperty $nvKey.PSPath 'PowerMizerLevel'   1 -Type DWord -ErrorAction Stop
            Set-ItemProperty $nvKey.PSPath 'PowerMizerLevelAC' 1 -Type DWord -ErrorAction Stop
            $state.NvRegPath = $nvKey.PSPath
            Write-Ok 'NVIDIA GPU -> Prefer maximum performance'
        }
    } catch {
        Write-Info 'NVIDIA PowerMizer registry not accessible (run as Administrator to enable this).'
    }

    return $state
}

function Restore-PerformanceMode ($State) {
    if (-not $State) { return }
    if ($State.PreviousPlan) {
        powercfg /setactive $State.PreviousPlan 2>$null
        Write-Info 'Power plan restored.'
    }
    if ($State.NvRegPath) {
        Set-ItemProperty $State.NvRegPath 'PowerMizerLevel'   0 -Type DWord -ErrorAction SilentlyContinue
        Set-ItemProperty $State.NvRegPath 'PowerMizerLevelAC' 0 -Type DWord -ErrorAction SilentlyContinue
    }
}

function Show-DefaultParams ([hashtable]$Params) {
    Write-Host '  Default parameters (from existing models):' -ForegroundColor Cyan
    Write-Host "    Context window : $($Params.CtxVal)" -ForegroundColor White
    Write-Host "    Max output     : $($Params.OutVal)" -ForegroundColor White
    $gpuLabel      = if ($Params.FullGpu) { 'Yes (--gpu-layers 999)' } else { 'No' }
    $parallelLabel = $Params.Parallel
    $kvQuantLabel  = if ($Params.KvQuant) { 'Yes (q8_0)' } else { 'No' }
    Write-Host "    GPU offload    : $gpuLabel" -ForegroundColor White
    Write-Host "    Parallel reqs  : $parallelLabel" -ForegroundColor White
    Write-Host "    KV Cache Quant : $kvQuantLabel" -ForegroundColor White
    $samplers = @()
    if ($Params.TempStr)    { $samplers += "temp=$($Params.TempStr)" }
    if ($Params.TopPStr)    { $samplers += "top_p=$($Params.TopPStr)" }
    if ($Params.TopKStr)    { $samplers += "top_k=$($Params.TopKStr)" }
    if ($Params.MinPStr)    { $samplers += "min_p=$($Params.MinPStr)" }
    if ($Params.RepPenStr)  { $samplers += "repeat_penalty=$($Params.RepPenStr)" }
    if ($Params.PresPenStr) { $samplers += "presence_penalty=$($Params.PresPenStr)" }
    $samplerLine = if ($samplers.Count -gt 0) { $samplers -join ', ' } else { '(defaults)' }
    Write-Host "    Sampling       : $samplerLine" -ForegroundColor White
    Write-Host ''
}

function Invoke-Scan {
    Write-Section 'Model Scan'

    $existingCmds   = Read-ConfigModels
    $existingLimits = Read-OpencodeModels
    $listenAddr     = Read-ExistingListenAddr
    $serverBaseUrl  = "http://$listenAddr"

    # Determine model directory: prefer saved settings, fall back to inferring from config.yaml
    $savedDir    = (Read-Settings).ModelDir
    $inferredDir = $null
    if ($savedDir -and (Test-Path $savedDir)) {
        $inferredDir = $savedDir
    } else {
        foreach ($cmd in $existingCmds.Values) {
            if ($cmd -match '-m\s+"([^"]+)"') {
                # Walk up from the model file until we find the root models dir
                $inferredDir = Split-Path -Parent $Matches[1]
                break
            }
        }
    }

    if ($inferredDir -and (Test-Path $inferredDir)) {
        Write-Host '  Previously configured model directory:' -ForegroundColor Cyan
        Write-Host "    $inferredDir" -ForegroundColor White
        Write-Host ''
        if (Read-Confirm 'Scan this directory?') {
            $modelDir = $inferredDir
        } else {
            $modelDir = (Read-Host '  Enter model directory path (or Enter to cancel)').Trim()
            if ([string]::IsNullOrEmpty($modelDir) -or -not (Test-Path $modelDir)) {
                Write-Info 'Scan cancelled.'
                return
            }
        }
    } else {
        $modelDir = Select-ModelDirectory
        if (-not $modelDir) { return }
    }

    # Persist the resolved model directory
    Save-Settings @{ ModelDir = $modelDir }

    # Scan current .gguf files
    $ggufFiles    = @(Get-ChildItem -Path $modelDir -Filter '*.gguf' -Recurse | Where-Object { $_.Name -notlike '*mmproj*' } | Sort-Object FullName)
    $currentNames = @($ggufFiles | ForEach-Object { [System.IO.Path]::GetFileNameWithoutExtension($_.Name) })

    # Compute diff
    $existingNames  = @($existingCmds.Keys)
    $removedNames   = @($existingNames | Where-Object { $_ -notin $currentNames })
    $addedFiles     = @($ggufFiles    | Where-Object { [System.IO.Path]::GetFileNameWithoutExtension($_.Name) -notin $existingNames })
    $unchangedNames = @($existingNames | Where-Object { $_ -in $currentNames })

    Write-Host ''
    Write-Info "Models found : $($ggufFiles.Count)"
    if ($removedNames.Count -gt 0) {
        Write-Warn "Removed ($($removedNames.Count)): $($removedNames -join ', ')"
    }
    if ($addedFiles.Count -gt 0) {
        Write-Do "Added ($($addedFiles.Count)): $(($addedFiles | ForEach-Object { $_.BaseName }) -join ', ')"
    }
    if ($removedNames.Count -eq 0 -and $addedFiles.Count -eq 0) {
        Write-Ok 'No changes detected in model folder.'
    }

    # Start with unchanged models (keep their existing cmd and limits as-is)
    $models = [System.Collections.Generic.List[hashtable]]::new()
    foreach ($name in $unchangedNames) {
        $parsed = Parse-CmdString -Cmd $existingCmds[$name]
        $outVal = if ($existingLimits.ContainsKey($name)) { $existingLimits[$name].Output } else { 8192 }
        $models.Add(@{ Name = $name; Cmd = $existingCmds[$name]; ContextLimit = $parsed.CtxVal; OutputLimit = $outVal })
    }

    # Configure added models
    if ($addedFiles.Count -gt 0) {
        Write-Host ''
        Write-Host "  -- Configuring $($addedFiles.Count) new model(s) --" -ForegroundColor Yellow
        Write-Host ''

        $paramsForNew  = $null
        $perModelMode  = $false
        $autoTunedNew  = $null

        Write-Host ''
        if (Read-Confirm 'Auto-tune new model(s) context/GPU offload based on detected VRAM?') {
            $autoTunedNew = Get-AutoTunedParamsForModels -Files $addedFiles
        } elseif ($existingNames.Count -gt 0) {
            # Offer defaults derived from the first existing model
            $firstName     = $existingNames | Select-Object -First 1
            $defaultParams = Parse-CmdString -Cmd $existingCmds[$firstName]
            $defaultParams.OutVal = if ($existingLimits.ContainsKey($firstName)) { $existingLimits[$firstName].Output } else { 8192 }

            Show-DefaultParams -Params $defaultParams
            if (Read-Confirm 'Apply these parameters to all new models?') {
                $paramsForNew = $defaultParams
            } else {
                # User declined shared defaults -- configure each new model individually
                $perModelMode = $true
            }
        } elseif ($addedFiles.Count -eq 1) {
            # Single new model, no existing models -- prompt directly
            Write-Host ''
            $paramsForNew = Read-ModelParams
        } else {
            # Multiple new models, no existing models -- ask whether to share
            Write-Host ''
            if (Read-Confirm 'Use the same parameters for all new models?') {
                Write-Host ''
                Write-Host '  -- Shared parameters (applied to all new models) --' -ForegroundColor Yellow
                Write-Host ''
                $paramsForNew = Read-ModelParams
            } else {
                $perModelMode = $true
            }
        }

        if ($paramsForNew) { Save-Settings @{ Params = $paramsForNew } }

        $lastParams = $null
        $idx = 1
        foreach ($file in $addedFiles) {
            $name = [System.IO.Path]::GetFileNameWithoutExtension($file.Name)
            Write-Host "  -- New model $idx/$($addedFiles.Count): $name" -ForegroundColor Yellow

            $hint = Get-RecommendationHintFor -ModelName $name
            if ($hint) {
                Write-Ok "  Matches recommendation: $($hint.Name) [$($hint.Quant)] fit=$($hint.FitType) -- pre-filling GPU offload default."
            }
            Write-Host ''

            if ($autoTunedNew -and $autoTunedNew.ContainsKey($name)) {
                $p = $autoTunedNew[$name]
            } elseif ($paramsForNew) {
                $p = $paramsForNew
            } else {
                $seedDefaults = if ($hint) { Merge-RecommendationDefaults -Base (Read-Settings).Params -Hint $hint } else { $null }
                $p = Read-ModelParams -Defaults $seedDefaults
                $lastParams = $p
            }
            $models.Add((Build-ModelEntry -Name $name -ModelPath $file.FullName -Params $p))
            Write-Ok "Configured: $name"
            $idx++
        }

        if ($lastParams) { Save-Settings @{ Params = $lastParams } }
    }

    # Write output files
    $configPath = Join-Path $LlamaSwapDir 'config.yaml'
    Write-SwapConfig -Models $models -ConfigPath $configPath
    Write-Ok 'config.yaml updated.'

    if ($models.Count -gt 0) {
        New-OpencodeConfig -BaseUrl $serverBaseUrl -Models $models
    }

    $swapExe    = Join-Path $LlamaSwapDir 'llama-swap.exe'
    $batFile    = Join-Path $ScriptRoot 'start-llama-swap.bat'
    $batContent = New-StartBatContent -SwapExe $swapExe -ConfigPath $configPath -ListenAddr $listenAddr
    Set-Content -Path $batFile -Value $batContent -Encoding ASCII -NoNewline
    Write-Ok 'start-llama-swap.bat updated.'

    return ,$models
}

# -------------------------------------------------------------------------------
# Main
# -------------------------------------------------------------------------------

function Get-LlamaBenchWinner ([string]$BenchExe, [string]$ModelPath, [string[]]$ExtraArgs, [int]$Reps = 2) {
    # Local-scoped: llama-bench logs backend-load info to stderr, and with the
    # script-wide $ErrorActionPreference = 'Stop', even a 2>$null-redirected
    # stderr line is treated as a terminating error before the redirection is
    # honored. Continue here (reverts on function return) so stderr is truly discarded.
    $ErrorActionPreference = 'Continue'
    $benchArgs = @('-m', $ModelPath, '-ngl', '999', '-r', $Reps, '-o', 'jsonl', '--progress') + $ExtraArgs
    $json = & $BenchExe @benchArgs 2>$null
    $records = @($json) | Where-Object { $_ -and $_.Trim().StartsWith('{') } | ForEach-Object {
        try { $_ | ConvertFrom-Json } catch { $null }
    } | Where-Object { $_ }
    return @($records | Where-Object { [int]$_.n_gen -gt 0 } | Sort-Object avg_ts -Descending | Select-Object -First 1)[0]
}

function Set-CmdRuntimeFlags ([string]$Cmd, [hashtable]$Flags) {
    # Strips any prior occurrence of these flags, then re-adds them with the
    # llama-bench sweep's winning values, so re-tuning is idempotent.
    $c = $Cmd
    $c = $c -replace '\s+--flash-attn\s+\S+', ''
    $c = $c -replace '\s+--flash-attn\b', ''
    $c = $c -replace '\s+--batch-size\s+\S+', ''
    $c = $c -replace '\s+--ubatch-size\s+\S+', ''
    $c = $c -replace '\s+--threads\s+\S+', ''
    $c = $c -replace '\s+--no-mmap\b', ''
    $c += " --batch-size $($Flags.Batch) --ubatch-size $($Flags.UBatch) --threads $($Flags.Threads)"
    # llama-server's --flash-attn takes an explicit on/off/auto value now (older
    # builds accepted it as a bare boolean switch); always pass one explicitly.
    $c += if ($Flags.FlashAttn -eq '1') { ' --flash-attn on' } else { ' --flash-attn off' }
    if ($Flags.Mmap -eq '0')      { $c += ' --no-mmap' }
    return $c
}

function Invoke-LlamaBenchAutoTune ([System.Collections.Generic.List[hashtable]]$Models) {
    # Ported from ALTICAP_OS_LlamaCppBench_v1_0_0.ps1's phases 1/2/4 (GPU kernels,
    # threads, mmap) -- runs llama-bench.exe directly against each .gguf (needs
    # exclusive GPU access, so llama-swap is stopped first) and writes the winning
    # flags into that model's cmd in config.yaml. KV-cache type and context/GPU-layer
    # split are left to the existing GGUF-metadata-based auto-tune (Get-TunedModelParams)
    # since those are capacity decisions, not speed-sweep ones.
    #
    # Results are cached in settings.json keyed by llama.cpp version + model file size,
    # so re-runs (e.g. the daily scheduled task) only re-sweep new/changed models.
    Write-Section 'Runtime flag auto-tune (llama-bench)'

    $benchExe = Join-Path $LlamaCppDir 'llama-bench.exe'
    if (-not (Test-Path $benchExe)) {
        Write-Warn 'llama-bench.exe not found -- skipping runtime-flag auto-tune.'
        return
    }

    $llamaCppVersion = Get-LocalVersion -Dir $LlamaCppDir
    $tuned = (Read-Settings).TunedModels

    $vramMb  = Get-GpuVramMb
    $vramGb  = if ($vramMb) { [Math]::Floor($vramMb / 1024) } else { 4 }
    $bSweep  = if ($vramGb -le 8) { '512,1024' } else { '512,1024,2048' }
    $ubSweep = '128,256,512'

    $cpu        = Get-CimInstance Win32_Processor -ErrorAction SilentlyContinue | Select-Object -First 1
    $cpuCores   = if ($cpu) { [int]$cpu.NumberOfCores } else { 8 }
    $cpuLogical = if ($cpu) { [int]$cpu.NumberOfLogicalProcessors } else { 16 }
    $tSweep     = (@([Math]::Max(2, [int]($cpuCores / 2)), [int]($cpuCores * 3 / 4), $cpuCores,
                      [Math]::Min($cpuLogical, [int]($cpuCores * 1.5)), $cpuLogical) | Sort-Object -Unique) -join ','

    Stop-Process -Name 'llama-swap' -Force -ErrorAction SilentlyContinue

    $changed   = $false
    $perfState = Set-MaxPerformanceMode
    try {
        foreach ($m in $Models) {
            $modelPath = $null
            if ($m.Cmd -match '-m\s+"([^"]+)"') { $modelPath = $Matches[1] }
            if (-not $modelPath -or -not (Test-Path $modelPath)) { continue }

            $cacheKey = "$llamaCppVersion|$((Get-Item $modelPath).Length)"
            if ($tuned.ContainsKey($m.Name) -and $tuned[$m.Name].CacheKey -eq $cacheKey) {
                Write-Info "$($m.Name): already tuned for this llama.cpp build -- reusing cached flags."
                $m.Cmd = Set-CmdRuntimeFlags -Cmd $m.Cmd -Flags $tuned[$m.Name]
                continue
            }

            Write-Do "$($m.Name): running llama-bench sweep (flash-attn/batch/ubatch/threads/mmap)..."

            $p1 = Get-LlamaBenchWinner -BenchExe $benchExe -ModelPath $modelPath -ExtraArgs @('-fa', '0,1', '-b', $bSweep, '-ub', $ubSweep, '-p', '512', '-n', '128')
            if (-not $p1) { Write-Warn "  $($m.Name): sweep produced no results -- leaving flags unchanged."; continue }
            $fa = if ($p1.flash_attn) { '1' } else { '0' }
            $b  = [string]$p1.n_batch
            $ub = [string]$p1.n_ubatch

            $p2      = Get-LlamaBenchWinner -BenchExe $benchExe -ModelPath $modelPath -ExtraArgs @('-fa', $fa, '-b', $b, '-ub', $ub, '-t', $tSweep, '-p', '512', '-n', '128')
            $threads = if ($p2) { [string]$p2.n_threads } else { [string]$cpuCores }

            $p4   = Get-LlamaBenchWinner -BenchExe $benchExe -ModelPath $modelPath -ExtraArgs @('-fa', $fa, '-b', $b, '-ub', $ub, '-t', $threads, '-mmp', '0,1', '-p', '512', '-n', '128')
            # llama-bench's jsonl reports mmap usage as load_mode: "mmap" or "none", not a boolean field.
            $mmap = if ($p4) { if ($p4.load_mode -eq 'mmap') { '1' } else { '0' } } else { '1' }

            $flags = @{ CacheKey = $cacheKey; FlashAttn = $fa; Batch = $b; UBatch = $ub; Threads = $threads; Mmap = $mmap }
            $tuned[$m.Name] = $flags
            $changed = $true

            $m.Cmd = Set-CmdRuntimeFlags -Cmd $m.Cmd -Flags $flags
            Write-Ok "  $($m.Name): flash-attn=$fa batch=$b ubatch=$ub threads=$threads mmap=$mmap"
        }
    } finally {
        Restore-PerformanceMode -State $perfState
    }

    if ($changed) { Save-Settings @{ TunedModels = $tuned } }
}

function Register-UpdateTask {
    $taskName   = 'llama-cpp-swap-updater'
    $scriptPath = Join-Path $ScriptRoot 'install.ps1'

    $existing = Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
    if ($existing) {
        Write-Info "Scheduled task '$taskName' already exists -- leaving it as-is."
        return
    }

    Write-Do 'Registering scheduled task...'

    $currentUser = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name

    # Build the task XML directly so every setting is explicit.
    # LogonType InteractiveToken = runs only when the user is already logged on (no admin/UAC needed)
    # StartWhenAvailable = "Run as soon as possible after a scheduled start is missed"
    # AllowHardTerminate = "If the running task does not end when requested, force it to stop"
    # DisallowStartIfOnBatteries / StopIfGoingOnBatteries = false (AC-power restriction disabled)
    $xml = @"
<?xml version="1.0" encoding="UTF-16"?>
<Task version="1.2" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <RegistrationInfo>
    <Description>Silently checks for and installs updates to llama.cpp and llama-swap.</Description>
  </RegistrationInfo>
  <Triggers>
    <CalendarTrigger>
      <StartBoundary>2000-01-01T03:00:00</StartBoundary>
      <ScheduleByDay><DaysInterval>1</DaysInterval></ScheduleByDay>
    </CalendarTrigger>
    <LogonTrigger>
      <UserId>$currentUser</UserId>
    </LogonTrigger>
  </Triggers>
  <Principals>
    <Principal id="Author">
      <UserId>$currentUser</UserId>
      <LogonType>InteractiveToken</LogonType>
      <RunLevel>LeastPrivilege</RunLevel>
    </Principal>
  </Principals>
  <Settings>
    <MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
    <DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries>
    <StopIfGoingOnBatteries>false</StopIfGoingOnBatteries>
    <AllowHardTerminate>true</AllowHardTerminate>
    <StartWhenAvailable>true</StartWhenAvailable>
    <RunOnlyIfNetworkAvailable>false</RunOnlyIfNetworkAvailable>
    <IdleSettings>
      <StopOnIdleEnd>true</StopOnIdleEnd>
      <RestartOnIdle>false</RestartOnIdle>
    </IdleSettings>
    <AllowStartOnDemand>true</AllowStartOnDemand>
    <Enabled>true</Enabled>
    <Hidden>false</Hidden>
    <RunOnlyIfIdle>false</RunOnlyIfIdle>
    <WakeToRun>false</WakeToRun>
    <ExecutionTimeLimit>PT0S</ExecutionTimeLimit>
    <Priority>7</Priority>
  </Settings>
  <Actions Context="Author">
    <Exec>
      <Command>powershell.exe</Command>
      <Arguments>-NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File "$scriptPath"</Arguments>
    </Exec>
  </Actions>
</Task>
"@

    $tmpXml = Join-Path $env:TEMP 'llama-updater-task.xml'
    [System.IO.File]::WriteAllText($tmpXml, $xml, [System.Text.Encoding]::Unicode)

    try {
        $out      = schtasks.exe /Create /TN $taskName /XML $tmpXml /F 2>&1
        $exitCode = $LASTEXITCODE
        if ($exitCode -ne 0) {
            Write-Warn "Failed to create scheduled task: $out"
            return
        }
    }
    finally {
        Remove-Item $tmpXml -ErrorAction SilentlyContinue
    }

    Write-Ok "Scheduled task '$taskName' created (daily at 03:00 + at login)."
}

function Main {
    Write-Banner

    Write-Info "Script root : $ScriptRoot"
    Write-Info "llama-swap  : $LlamaSwapDir"
    Write-Info "llama.cpp   : $LlamaCppDir"
    Write-Info 'No prompts -- using detected hardware for every decision.'

    if (-not (Test-Path $DownloadDir)) {
        New-Item -ItemType Directory -Path $DownloadDir -Force | Out-Null
    }

    try {
        Install-Or-Update-LlamaSwap
        $installedBuildType = Install-Or-Update-LlamaCpp

        $script:Recommendation = Invoke-RecommendFlow -InstalledBuildType $installedBuildType

        $modelDir = Select-ModelDirectory
        if ($modelDir) {
            Save-Settings @{ ModelDir = $modelDir }
            Invoke-RecommendationDownload -Recommendation $script:Recommendation -ModelDir $modelDir
        }

        Write-Host ''
        $configuredModels = Invoke-Scan
        $matchedNames = @()
        if ($configuredModels) {
            $matchedNames = @($configuredModels | Where-Object { Get-RecommendationHintFor -ModelName $_.Name } | ForEach-Object { $_.Name })
        }
        Write-RecommendationLog -Recommendation $script:Recommendation -ChosenModelName ($matchedNames -join ', ')

        if ($configuredModels -and $configuredModels.Count -gt 0) {
            Invoke-LlamaBenchAutoTune -Models $configuredModels
            $configPath = Join-Path $LlamaSwapDir 'config.yaml'
            Write-SwapConfig -Models $configuredModels -ConfigPath $configPath
            Write-Ok 'config.yaml updated with tuned runtime flags.'
        }
    }
    finally {
        if (Test-Path $DownloadDir) {
            Get-ChildItem $DownloadDir -Filter '*.zip' -ErrorAction SilentlyContinue |
                Remove-Item -Force -ErrorAction SilentlyContinue
            $remaining = Get-ChildItem $DownloadDir -ErrorAction SilentlyContinue
            if (-not $remaining) { Remove-Item $DownloadDir -Force -ErrorAction SilentlyContinue }
        }
    }

    Write-Host ''
    Register-UpdateTask

    Write-Section 'Done'
    Write-Ok 'Install/update/recommend/download/tune complete.'
    Write-Host ''
}

Main
