# 一键推送（在 office-batch-box 文件夹里运行）
#   用法:  .\一键推送.ps1 -RepoName office-batch-box
#   如果没装 gh 命令，脚本会打印需要你手动执行的两行 git 命令。

param(
    [string]$RepoName = "office-batch-box",
    [string]$CommitMsg = "feat: 办公批处理盒子 v1.0 首次发布",
    [string]$UserName = "分钟科技",
    [string]$UserMail = "fenzhong2308@qq.com"
)

$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

function Info($m) { Write-Host "  $m" -ForegroundColor Gray }
function Ok($m)   { Write-Host "✓ $m" -ForegroundColor Green }
function Warn($m) { Write-Host "! $m" -ForegroundColor Yellow }

Write-Host "`n=== 办公批处理盒子 · 一键推送 ===" -ForegroundColor Cyan

# --- 1. git 是否存在 ---
if (-not (Get-Command git -ErrorAction SilentlyContinue)) {
    Warn "没找到 git。"
    Info "两个选择："
    Info "  A. 装 Git: https://git-scm.com/download/win  装完重开 PowerShell 再跑这个脚本"
    Info "  B. 不装，直接用网页拖拽上传（见 发布步骤.md 第 3 步 路线 A）"
    exit 1
}
Ok ("git " + (git --version))

# --- 2. 身份 ---
$curName = (git config user.name) 2>$null
if (-not $curName) {
    git config user.name $UserName
    git config user.email $UserMail
    Ok "已设置 git 身份：$UserName <$UserMail>"
} else {
    Info "git 身份：$curName"
}

# --- 3. init / commit ---
if (-not (Test-Path ".git")) {
    git init -b main | Out-Null
    Ok "已初始化仓库"
} else {
    Info "已存在 .git"
}

git add -A
$status = git status --porcelain
if ($status) {
    git commit -m $CommitMsg | Out-Null
    Ok "已提交改动"
} else {
    Info "没有新改动需要提交"
}

$branch = (git rev-parse --abbrev-ref HEAD).Trim()
$commits = (git rev-list --count HEAD) 2>$null
Ok "当前分支 $branch，共 $commits 个提交"

# --- 4. 有没有 remote ---
$remote = (git remote get-url origin) 2>$null
if ($remote) {
    Ok "已配置远程仓库：$remote"
    Write-Host "`n直接推送：" -ForegroundColor Cyan
    git push -u origin $branch
    if ($LASTEXITCODE -eq 0) { Ok "推送成功" } else { Warn "推送失败，检查 token 或网络" }
    exit 0
}

# --- 5. 有 gh 就用 gh 建仓 ---
if (Get-Command gh -ErrorAction SilentlyContinue) {
    $auth = (gh auth status) 2>&1
    if ($LASTEXITCODE -eq 0) {
        Ok "检测到已登录的 gh，正在创建远程仓库并推送…"
        gh repo create $RepoName --public --source . --push `
            --description "Windows 单文件批量处理工具：图片/Excel/PDF/重命名，免安装不联网"
        if ($LASTEXITCODE -eq 0) {
            Ok "完成！去 https://github.com/$((gh api user --jq .login))/$RepoName 看看"
            Info "别忘了：About 里填 Website = https://idc.fzyidc.cn"
            Info "别忘了：发 Release 上传 发布包/办公批处理盒子_v1.0.zip"
        }
        exit 0
    }
}

# --- 6. 什么都没有，给出手动指令 ---
Write-Host "`n需要你手动做两步：" -ForegroundColor Cyan
Write-Host ""
Write-Host "1) 浏览器打开 https://github.com/new" -ForegroundColor White
Write-Host "   仓库名填: $RepoName   选 Public   不要勾 README" -ForegroundColor White
Write-Host ""
Write-Host "2) 回到这里运行（把 你的用户名 换成真的）：" -ForegroundColor White
Write-Host ""
Write-Host "   git remote add origin https://github.com/你的用户名/$RepoName.git" -ForegroundColor Yellow
Write-Host "   git push -u origin $branch" -ForegroundColor Yellow
Write-Host ""
Info "push 要密码时：不填密码，填 Personal Access Token"
Info "  生成地址: https://github.com/settings/tokens  →  Tokens(classic)  →  勾 repo"
Write-Host ""
Ok "本地仓库已经准备好了，就差一个远程地址。"
