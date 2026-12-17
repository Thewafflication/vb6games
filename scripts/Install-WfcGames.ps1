<#
.SYNOPSIS
Installs or removes the games of a wfc-games package.

.DESCRIPTION
Run by the package's .wpm/install.cmd and remove.cmd. As an administrator the
games go to Program Files\WFC Games\<Static|Dynamic> for every user, with
Start menu shortcuts in the Programs list; without administrator rights
they go to %LOCALAPPDATA%\Programs\WFC Games\<Static|Dynamic> with shortcuts
for the current user. Each shortcut starts the game built for this machine's
architecture (the x86 program on a machine that has no other).

Each game's data files go beside its program, where it looks for them
(App.Path). Updating and removing take away only the files SHA256SUMS of the
installed package lists: what the player saved there stays, and so does a file
the games write (the statistics of Capture King) once it has changed.

.PARAMETER Source
The unpacked package: one folder per game, and SHA256SUMS.

.PARAMETER Link
static or dynamic: which package this is.

.PARAMETER Uninstall
Removes the games and their shortcuts, but not the player's files.
#>
[CmdletBinding()]
param(
    [string]$Source = '',
    [Parameter(Mandatory)][ValidateSet('static', 'dynamic')][string]$Link,
    [switch]$Uninstall
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
# Windows PowerShell 5.1 leaves $PSCommandPath empty in parameter defaults, so
# the folder of this script is taken here.
if (-not $Source) { $Source = $PSScriptRoot }

$names = [ordered]@{
    captureking = 'Capture King'
    clix = 'Clix'
    connect4 = 'Connect 4'
    executioner = 'Executioner'
    pipes = 'Pipes'
    restaum = 'Resta Um'
    sumboku = 'SuMBOku'
}

# Files of the package that the games write.
$written = 'captureking/User/User.txt', 'captureking/User/settings.cpt'
# Files the games leave that nobody needs.
$scratch = 'captureking/game.tmp', 'captureking/write.tmp'

$identity = [Security.Principal.WindowsIdentity]::GetCurrent()
$administrator = ([Security.Principal.WindowsPrincipal]$identity).IsInRole(
    [Security.Principal.WindowsBuiltInRole]::Administrator)
if ($administrator) {
    $programs = $env:ProgramW6432
    if (-not $programs) { $programs = $env:ProgramFiles }
    $start = Join-Path $env:ProgramData 'Microsoft\Windows\Start Menu\Programs'
} else {
    $programs = Join-Path $env:LOCALAPPDATA 'Programs'
    $start = Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs'
}
$kind = if ($Link -eq 'static') { 'Static' } else { 'Dynamic' }
$games = Join-Path $programs 'WFC Games'
$target = Join-Path $games $kind
# The shortcuts sit directly in the Programs list; older packages put them in
# a "WFC Games" folder, which is cleaned up here.
$menu = $start
$oldMenu = Join-Path $start 'WFC Games'
$label = if ($Link -eq 'static') { '' } else { ' (dynamic)' }
$suffix = if ($Link -eq 'static') { '' } else { '-dynamic' }

# Not Get-FileHash: Windows PowerShell does not find it when PowerShell 7
# started WPM, whose module path it inherits.
function Get-Hash([string]$Path) {
    $algorithm = [Security.Cryptography.SHA256]::Create()
    $bytes = $algorithm.ComputeHash([IO.File]::ReadAllBytes($Path))
    [BitConverter]::ToString($bytes).Replace('-', '')
}

# Removes the files the installed SHA256SUMS lists, then the folders that are
# empty. Packages before the data files listed only the programs.
function Remove-InstalledFile {
    $list = Join-Path $target 'SHA256SUMS'
    if (Test-Path -LiteralPath $list) {
        foreach ($line in Get-Content -LiteralPath $list) {
            $hash, $name = $line -split '  ', 2
            $path = Join-Path $target $name
            if (-not (Test-Path -LiteralPath $path)) { continue }
            if ($written -contains $name -and (Get-Hash $path) -ne $hash) {
                continue
            }
            Remove-Item -LiteralPath $path -Force
        }
        Remove-Item -LiteralPath $list -Force
    }
    foreach ($name in $scratch) {
        $path = Join-Path $target $name
        if (Test-Path -LiteralPath $path) {
            Remove-Item -LiteralPath $path -Force
        }
    }
    if (-not (Test-Path -LiteralPath $target)) { return }
    $folders = @(Get-ChildItem -LiteralPath $target -Recurse -Directory |
            Sort-Object { $_.FullName.Length } -Descending |
            ForEach-Object FullName) + $target
    foreach ($folder in $folders) {
        if (-not (Get-ChildItem -LiteralPath $folder -Force)) {
            Remove-Item -LiteralPath $folder -Force
        }
    }
}

function Remove-InstalledGame {
    foreach ($folder in $menu, $oldMenu) {
        foreach ($game in $names.Keys) {
            $shortcut = Join-Path $folder "$($names[$game])$label.lnk"
            if (Test-Path -LiteralPath $shortcut) {
                Remove-Item -LiteralPath $shortcut -Force
            }
        }
    }
    Remove-InstalledFile
    foreach ($folder in $oldMenu, $games) {
        if ((Test-Path -LiteralPath $folder) -and
            -not (Get-ChildItem -LiteralPath $folder -Force)) {
            Remove-Item -LiteralPath $folder -Force
        }
    }
}

if ($Uninstall) {
    Remove-InstalledGame
    Write-Output "Removed the $Link games from $target"
    if (Test-Path -LiteralPath $target) {
        Write-Output 'The files the player saved there were kept.'
    }
    return
}

Remove-InstalledGame
New-Item -ItemType Directory -Force -Path $target | Out-Null
# The list goes first, so an installation that stops half way can be removed.
$list = Join-Path $Source 'SHA256SUMS'
Copy-Item -LiteralPath $list -Destination $target -Force
foreach ($line in Get-Content -LiteralPath $list) {
    $name = ($line -split '  ', 2)[1]
    $path = Join-Path $target $name
    # What is still here of these is the player's.
    if ($written -contains $name -and (Test-Path -LiteralPath $path)) {
        continue
    }
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $path) |
        Out-Null
    Copy-Item -LiteralPath (Join-Path $Source $name) -Destination $path -Force
}

$machine = $env:PROCESSOR_ARCHITEW6432
if (-not $machine) { $machine = $env:PROCESSOR_ARCHITECTURE }
$architecture = switch ($machine) {
    'ARM64' { 'arm64' }
    'AMD64' { 'x64' }
    default { 'x86' }
}
$shell = New-Object -ComObject WScript.Shell
foreach ($game in $names.Keys) {
    $folder = Join-Path $target $game
    $program = Join-Path $folder "$game-$architecture$suffix.exe"
    if (-not (Test-Path -LiteralPath $program)) {
        $program = Join-Path $folder "$game-x86$suffix.exe"
    }
    $shortcut = $shell.CreateShortcut(
        (Join-Path $menu "$($names[$game])$label.lnk"))
    $shortcut.TargetPath = $program
    $shortcut.WorkingDirectory = $folder
    $shortcut.IconLocation = "$program,0"
    $shortcut.Description = "$($names[$game]), a VB6 game built with WFC"
    $shortcut.Save()
}
Write-Output "Installed the $Link games to $target"
