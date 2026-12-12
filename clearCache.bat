@echo off
rem =====================================================================
rem  clearCache.bat  --  OneLife cache cleaner (clear only stale caches)
rem
rem  Why: the game decides whether cache.fcz is stale by the file NAME LIST
rem  only. If a file is edited but keeps its name, the cache is never
rem  rebuilt, so the old script deleted all 7 caches every time.
rem  This one compares source file time vs cache time and deletes only the
rem  caches that are really stale.
rem
rem  Usage:
rem    clearCache.bat           smart clean (default)
rem    clearCache.bat /force    delete every cache (old behaviour)
rem    clearCache.bat /dry      preview only, delete nothing
rem    clearCache.bat /nopause  close at once (no 5s auto-close wait)
rem
rem  The window closes itself 5 seconds after the run ends; pressing any
rem  key closes it at once. Use /nopause when calling from a script.
rem =====================================================================
setlocal
title OneLife clear cache
rem NOTE: 'shift' also shifts %0, so save the script path first.
set "OL_SELF=%~f0"
cd /d "%~dp0"

set "OL_CLEARCACHE_FORCE="
set "OL_CLEARCACHE_DRYRUN="
set "OL_CLEARCACHE_NOPAUSE="
:parse_args
if "%~1"=="" goto run
if /i "%~1"=="/force"   set "OL_CLEARCACHE_FORCE=1"
if /i "%~1"=="-force"   set "OL_CLEARCACHE_FORCE=1"
if /i "%~1"=="/dry"     set "OL_CLEARCACHE_DRYRUN=1"
if /i "%~1"=="-dry"     set "OL_CLEARCACHE_DRYRUN=1"
if /i "%~1"=="/nopause" set "OL_CLEARCACHE_NOPAUSE=1"
if /i "%~1"=="-nopause" set "OL_CLEARCACHE_NOPAUSE=1"
shift
goto parse_args

:run
powershell -NoProfile -ExecutionPolicy Bypass -Command "$k='#@'+'PS'+'@#';$t=[IO.File]::ReadAllText($env:OL_SELF,[Text.Encoding]::UTF8);$i=$t.IndexOf($k);if($i -lt 0){Write-Host 'ERROR: embedded PowerShell section not found.';exit 9};Invoke-Expression $t.Substring($i+$k.Length)"
exit /b %ERRORLEVEL%

#@PS@#
# =====================================================================
#  以下为 PowerShell 部分, 由上面的 cmd 读取后执行(标记行不要删, 也不要再写一遍)
#
#  清理逻辑:
#    - 逐个缓存比较: 有源文件比缓存新 -> 删这个缓存; 源文件都比缓存旧 -> 保留
#    - 缓存与源文件的对应关系和 gameSource 里的 FolderCache / BinFolderCache 一致
#    - 音效 *.aiff 有改动时, 连带清掉 reverbCache 里对应的混响(游戏只查混响文件是否存在)
#  用法:
#    clearCache.bat          按需清理(默认)
#    clearCache.bat /force   强制清理全部缓存(旧版行为)
#    clearCache.bat /dry     只预览, 不删除
#    clearCache.bat /nopause 直接关闭(不等 5 秒)
# =====================================================================
$ErrorActionPreference = 'Stop'

# 意外错误: 打印原因, 停 5 秒再关窗口, 免得一闪而过看不到
trap {
    Write-Host ''
    Write-Host ('[错误] ' + $_.Exception.Message)
    Write-Host '窗口将在 5 秒后自动关闭 ...'
    Start-Sleep -Seconds 5
    exit 2
    }
try { $Host.UI.RawUI.WindowTitle = 'OneLife 清除缓存（按需）' } catch {}

$root  = (Get-Location).Path
$force = ($env:OL_CLEARCACHE_FORCE  -eq '1')
$dry   = ($env:OL_CLEARCACHE_DRYRUN -eq '1')
$nopause = ($env:OL_CLEARCACHE_NOPAUSE -eq '1')

# 缓存 -> 源文件 对应表(和 gameSource 里各个 FolderCache / BinFolderCache 一致)
#   Cache        : 要清的缓存文件名(支持通配符)
#   Sources      : 参与比较的源文件(游戏只缓存目录顶层文件, 不递归)
#   Exclude      : 不参与比较的个别文件
#   SkipWildcard : 不参与比较的文件名通配
$rules = @(
    [pscustomobject]@{ Dir='animations';  Cache='cache.fcz';      Sources=@('*.txt');          Exclude=@();                                                       SkipWildcard=@() }
    [pscustomobject]@{ Dir='categories';  Cache='cache.fcz';      Sources=@('*.txt');          Exclude=@();                                                       SkipWildcard=@() }
    [pscustomobject]@{ Dir='objects';     Cache='cache.fcz';      Sources=@('*.txt');          Exclude=@('nextObjectNumber.txt','nextObjectNumberOffset.txt');   SkipWildcard=@('groundHeat_*') }
    [pscustomobject]@{ Dir='transitions'; Cache='cache.fcz';      Sources=@('*.txt');          Exclude=@();                                                       SkipWildcard=@() }
    [pscustomobject]@{ Dir='sprites';     Cache='cache.fcz';      Sources=@('*.txt');          Exclude=@('nextSpriteNumber.txt','nextSpriteNumberOffset.txt');   SkipWildcard=@() }
    [pscustomobject]@{ Dir='sprites';     Cache='bin_*cache.fcz'; Sources=@('*.tga');          Exclude=@();                                                       SkipWildcard=@() }
    [pscustomobject]@{ Dir='sounds';      Cache='bin_*cache.fcz'; Sources=@('*.aiff','*.ogg'); Exclude=@();                                                       SkipWildcard=@() }
)

function Get-CacheSources {
    param(
        [string]$Dir,
        [string[]]$Patterns,
        [string[]]$Exclude,
        [string[]]$SkipWildcard
    )
    if (-not $Exclude)      { $Exclude = @() }
    if (-not $SkipWildcard) { $SkipWildcard = @() }

    $dirInfo = New-Object System.IO.DirectoryInfo($Dir)
    $result = New-Object System.Collections.Generic.List[System.IO.FileInfo]
    foreach ($pattern in $Patterns) {
        foreach ($file in $dirInfo.GetFiles($pattern)) {
            if ($Exclude -contains $file.Name) { continue }
            $skip = $false
            foreach ($w in $SkipWildcard) {
                if ($file.Name -like $w) { $skip = $true; break }
            }
            if (-not $skip) { [void]$result.Add($file) }
        }
    }
    return ,$result
}

# 结束前等待: 默认 5 秒后自动关闭窗口; 期间按任意键立即关闭
function Wait-Close {
    param([int]$Seconds = 5)
    Write-Host ''
    Write-Host ('窗口将在 ' + $Seconds + ' 秒后自动关闭, 按任意键立即关闭 ...')
    $canKey = $true
    try { $null = [Console]::KeyAvailable } catch { $canKey = $false }
    $end = (Get-Date).AddSeconds($Seconds)
    while ((Get-Date) -lt $end) {
        if ($canKey) {
            try {
                if ([Console]::KeyAvailable) { [void][Console]::ReadKey($true); break }
                }
            catch { $canKey = $false }
            }
        Start-Sleep -Milliseconds 100
        }
    }

$sw = [System.Diagnostics.Stopwatch]::StartNew()
Write-Host ''
Write-Host '========== OneLife 缓存清理（只清有改动的） =========='
Write-Host ("数据目录: " + $root)
if ($force)     { Write-Host '模式: 强制清理全部缓存' }
elseif ($dry)   { Write-Host '模式: 预览（不删除任何文件）' }
Write-Host ''

# 游戏/编辑器在跑时缓存可能被占用, 提前提示
$running = New-Object System.Collections.Generic.List[string]
foreach ($pn in @('OneLife','EditOneLife','OneLifeServer','DataKit','TownPlanner','Editor-Release')) {
    foreach ($p in @(Get-Process -Name $pn -ErrorAction SilentlyContinue)) {
        if (-not $running.Contains($p.ProcessName)) { [void]$running.Add($p.ProcessName) }
    }
}
if ($running.Count -gt 0) {
    Write-Host ("[提示] 检测到正在运行: " + ($running -join '、') + " —— 若缓存被占用会删除失败, 建议先关闭。")
    Write-Host ''
}

$deleted     = New-Object System.Collections.Generic.List[string]
$kept        = 0
$failed      = 0
$wouldDelete = 0
$soundIds    = New-Object System.Collections.Generic.List[string]

foreach ($rule in $rules) {
    $dir = [System.IO.Path]::Combine($root, $rule.Dir)
    if (-not [System.IO.Directory]::Exists($dir)) {
        Write-Host ("  [跳过] {0}\{1}  （目录不存在）" -f $rule.Dir, $rule.Cache)
        continue
    }

    $dirInfo = New-Object System.IO.DirectoryInfo($dir)
    $cacheFiles = @($dirInfo.GetFiles($rule.Cache))
    if ($cacheFiles.Count -eq 0) {
        Write-Host ("  [跳过] {0}\{1}  （现在没有缓存, 启动时会自动生成）" -f $rule.Dir, $rule.Cache)
        continue
    }

    $sources = Get-CacheSources -Dir $dir -Patterns $rule.Sources -Exclude $rule.Exclude -SkipWildcard $rule.SkipWildcard

    $newestSource = [datetime]::MinValue
    foreach ($s in $sources) {
        $t = $s.LastWriteTime
        if ($t -gt $newestSource) { $newestSource = $t }
    }

    foreach ($cache in $cacheFiles) {
        $cacheTime = $cache.LastWriteTime
        $rel = $rule.Dir + '\' + $cache.Name

        if (-not $force -and $newestSource -le $cacheTime) {
            Write-Host ("  [保留] {0}  （源文件 {1} 个, 均比缓存旧）" -f $rel, $sources.Count)
            $kept++
            continue
        }

        # 找出比缓存新的源文件, 用于显示和音效混响联动
        $newer = New-Object System.Collections.Generic.List[System.IO.FileInfo]
        foreach ($s in $sources) {
            if ($s.LastWriteTime -gt $cacheTime) { [void]$newer.Add($s) }
        }

        $detail = ''
        if ($newer.Count -gt 0) {
            $names = @($newer | Sort-Object LastWriteTime -Descending |
                       Select-Object -First 3 | ForEach-Object { $_.Name })
            $detail = ($names -join '、')
            if ($newer.Count -gt $names.Count) { $detail += (" 等 {0} 个" -f $newer.Count) }
        }

        if ($dry) {
            $wouldDelete++
            if ($force) { Write-Host ("  [将清] {0}  （强制模式）" -f $rel) }
            else        { Write-Host ("  [将清] {0}  （{1} 处改动: {2}）" -f $rel, $newer.Count, $detail) }
            if ($rule.Dir -eq 'sounds') { foreach ($f in $newer) { if ($f.Name -match '^(\d+)\.aiff$') { [void]$soundIds.Add($Matches[1]) } } }
            continue
        }

        try {
            $cache.Delete()
            if ($force) { Write-Host ("  [清理] {0}  （强制模式）" -f $rel) }
            else        { Write-Host ("  [清理] {0}  （{1} 处改动: {2}）" -f $rel, $newer.Count, $detail) }
            [void]$deleted.Add($rel)
            if ($rule.Dir -eq 'sounds') {
                foreach ($f in $newer) {
                    if ($f.Name -match '^(\d+)\.aiff$') { [void]$soundIds.Add($Matches[1]) }
                }
            }
        }
        catch {
            Write-Host ("  [失败] {0}  （{1}）" -f $rel, $_.Exception.Message)
            $failed++
        }
    }
}

# ---- 音效改动时, 联动清掉对应混响 ----
# 游戏的混响缓存只检查 reverbCache\<id>.aiff 是否存在, 不比较时间;
# 音效内容改了但 id 没变时旧混响会一直用下去, 所以这里顺手把改过的音效的混响清掉,
# 游戏启动时会只重新生成这几个, 然后再重建 reverbCache 的 bin cache。
$reverbNote = ''
if ($soundIds.Count -gt 0) {
    $ids = @($soundIds | Select-Object -Unique)
    $reverbDir = [System.IO.Path]::Combine($root, 'reverbCache')
    $impulse   = [System.IO.Path]::Combine($root, 'reverbImpulseResponse.aiff')
    if ([System.IO.Directory]::Exists($reverbDir) -and [System.IO.File]::Exists($impulse)) {
        $hit = 0
        foreach ($id in $ids) {
            $rf = [System.IO.Path]::Combine($reverbDir, ($id + '.aiff'))
            if (-not [System.IO.File]::Exists($rf)) { continue }
            if ($dry) { $hit++; continue }
            try { [System.IO.File]::Delete($rf); $hit++ } catch {}
        }
        if ($hit -gt 0) {
            if (-not $dry) {
                foreach ($cf in @([System.IO.Directory]::GetFiles($reverbDir, 'bin_*cache.fcz'))) {
                    try { [System.IO.File]::Delete($cf) } catch {}
                }
                $reverbNote = ("联动: 音效有改动, 已清理 {0} 个对应混响, 游戏启动时会重新生成。" -f $hit)
            }
            else {
                $reverbNote = ("预览: 音效有改动, 会连带清理 {0} 个对应混响。" -f $hit)
            }
        }
    }
}

Write-Host ''
if ($dry) {
    if ($wouldDelete -eq 0) { Write-Host '预览结果: 没有需要清理的缓存。' }
    else                    { Write-Host ("预览结果: 会清理 {0} 个缓存, 保留 {1} 个。" -f $wouldDelete, $kept) }
}
elseif ($deleted.Count -eq 0 -and $failed -eq 0) {
    Write-Host '没有需要清理的缓存（其余缓存都不比源文件旧, 或本来就还没生成）。'
}
else {
    Write-Host ("已清理 {0} 个缓存文件, 保留 {1} 个。" -f $deleted.Count, $kept)
    if ($failed -gt 0) { Write-Host ("有 {0} 个缓存删除失败（可能正被游戏/编辑器占用）。" -f $failed) }
}
if ($reverbNote) { Write-Host $reverbNote }
Write-Host ("耗时 {0:0.0} 秒" -f $sw.Elapsed.TotalSeconds)
if (-not $force) { Write-Host '提示: 需要强制全部重建时运行  clearCache.bat /force' }

if (-not $nopause) { Wait-Close 5 }

if ($failed -gt 0) { exit 1 }
