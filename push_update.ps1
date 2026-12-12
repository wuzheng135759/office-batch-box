# Push local changes to GitHub using the saved token.
# Usage:  .\push_update.ps1            (auto commit message)
#         .\push_update.ps1 "msg"
param([string]$Message = "")

$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

$tokenFile = Join-Path (Split-Path $PSScriptRoot) ".state\gh_token.txt"
if (-not (Test-Path $tokenFile)) {
    $tokenFile = (Get-ChildItem (Split-Path $PSScriptRoot) -Recurse -Filter "gh_token.txt" -ErrorAction SilentlyContinue |
        Select-Object -First 1).FullName
}
if (-not (Test-Path $tokenFile)) { throw "token file not found" }
$token = (Get-Content $tokenFile -Raw).Trim()

if (-not $Message) {
    $Message = "chore: update " + (Get-Date -Format "yyyy-MM-dd HH:mm")
}

git add -A
$st = git status --porcelain
if ($st) {
    git -c user.name="fenzhong-tech" -c user.email="fenzhong2308@qq.com" commit -m $Message | Out-Null
    Write-Host "committed: $Message"
} else {
    Write-Host "nothing to commit"
}

$pair = "x-access-token:$token"
$b64 = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes($pair))
git -c http.extraheader="AUTHORIZATION: basic $b64" push origin main
Write-Host "pushed -> https://github.com/wuzheng135759/office-batch-box"