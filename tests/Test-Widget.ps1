# =====================================================================
#  tests\Test-Widget.ps1
#  不依赖 Pester 的自检脚本, 用目标运行时 Windows PowerShell 5.1 跑:
#    powershell.exe -NoProfile -ExecutionPolicy Bypass -File tests\Test-Widget.ps1
#  覆盖: A股交易所推断 / 市场识别 / 数值格式化(区域无关) / 假期表跨年检测
#        以及 Draw-Card 的离屏渲染(输出 PNG 供人工核对排版)
# =====================================================================
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$widget = Join-Path $root 'PDD-Widget.ps1'
$renderDir = Join-Path $env:TEMP 'spw-render'
if (-not (Test-Path -LiteralPath $renderDir)) { New-Item -ItemType Directory -Path $renderDir | Out-Null }

$script:Pass = 0; $script:Fail = 0
function Check([string]$name, $actual, $expected) {
    if ([string]$actual -eq [string]$expected) {
        $script:Pass++
        Write-Host ("  ok    {0} = {1}" -f $name, $actual)
    } else {
        $script:Fail++
        Write-Host ("  FAIL  {0}: got [{1}] want [{2}]" -f $name, $actual, $expected) -ForegroundColor Red
    }
}

Write-Host '[1] 加载 PDD-Widget.ps1 (-NoRun)'
. $widget -NoRun
Check 'loaded' $true $true

Write-Host '[2] A股交易所推断 (920 段/沪B/深市)'
Check '600519 -> sh' (Get-AShareExchange '600519') 'sh'
Check '688981 -> sh' (Get-AShareExchange '688981') 'sh'
Check '900901 -> sh(沪B)' (Get-AShareExchange '900901') 'sh'
Check '000001 -> sz' (Get-AShareExchange '000001') 'sz'
Check '300750 -> sz' (Get-AShareExchange '300750') 'sz'
Check '920047 -> bj' (Get-AShareExchange '920047') 'bj'
Check '430047 -> bj' (Get-AShareExchange '430047') 'bj'
Check '830799 -> bj' (Get-AShareExchange '830799') 'bj'

Write-Host '[3] 市场识别'
Check '920047 kind' (Get-MarketKind '920047') 'ASH'
Check 'bj920047 kind' (Get-MarketKind 'bj920047') 'ASH'
Check '00700 kind' (Get-MarketKind '00700') 'HK'
Check 'PDD kind' (Get-MarketKind 'PDD') 'US'

Write-Host '[4] 数值格式化不随系统区域漂移 (de-DE 小数点是逗号)'
$old = [System.Threading.Thread]::CurrentThread.CurrentCulture
try {
    [System.Threading.Thread]::CurrentThread.CurrentCulture = [System.Globalization.CultureInfo]::GetCultureInfo('de-DE')
    Check 'Format-Price 1435.26' (Format-Price 1435.26) '1,435.26'
    Check 'Format-Vol 4178000' (Format-Vol 4178000) '417.80万'
    Check 'Format-Amt 5.95e9 CNY' (Format-Amt 5954830000 'CNY') '59.55亿元'
} finally {
    [System.Threading.Thread]::CurrentThread.CurrentCulture = $old
}

Write-Host '[5] 假期表跨年检测 (内置表 2026-2027)'
Check 'ASH 2026 covered' (Test-HolidayTableFresh 'ASH' 2026) $true
Check 'ASH 2027 covered' (Test-HolidayTableFresh 'ASH' 2027) $true
Check 'HK 2027 covered' (Test-HolidayTableFresh 'HK' 2027) $true
Check 'ASH 2028 covered?' (Test-HolidayTableFresh 'ASH' 2028) $false
Check 'HK 2028 covered?' (Test-HolidayTableFresh 'HK' 2028) $false
Check 'ASH 2027-01-01 holiday' (Test-MarketHoliday 'ASH' (Get-Date '2027-01-01')) $true
Check 'ASH 2027-02-05 holiday' (Test-MarketHoliday 'ASH' (Get-Date '2027-02-05')) $true
Check 'ASH 2027-02-15 not holiday' (Test-MarketHoliday 'ASH' (Get-Date '2027-02-15')) $false
Check 'HK 2027-02-08 holiday' (Test-MarketHoliday 'HK' (Get-Date '2027-02-08')) $true
Check 'HK 2027-10-08 holiday' (Test-MarketHoliday 'HK' (Get-Date '2027-10-08')) $true
Check 'US 2027-03-26 Good Friday' (Test-MarketHoliday 'US' (Get-Date '2027-03-26')) $true
Check 'US early close 2026-11-27' (Get-EarlyClose 'US' (Get-Date '2026-11-27')) 780
Check 'US early close 2026-12-24' (Get-EarlyClose 'US' (Get-Date '2026-12-24')) 780
Check 'US early close 2027-11-26' (Get-EarlyClose 'US' (Get-Date '2027-11-26')) 780
Check 'US normal day no early close' (Get-EarlyClose 'US' (Get-Date '2026-12-15')) 0
Check 'HK half-day 2026-12-24' (Get-EarlyClose 'HK' (Get-Date '2026-12-24')) 720
Check 'HK half-day 2027-02-05' (Get-EarlyClose 'HK' (Get-Date '2027-02-05')) 720
Check 'HK normal day no early close' (Get-EarlyClose 'HK' (Get-Date '2026-12-15')) 0
$script:Ticker = 'PDD'
Check 'quote match PDD' (Test-QuoteMatchesTicker ([pscustomobject]@{ Code = 'PDD' })) $true
Check 'quote mismatch BABA' (Test-QuoteMatchesTicker ([pscustomobject]@{ Code = 'BABA' })) $false
$script:Ticker = '920047'
Check 'quote match bj 920047' (Test-QuoteMatchesTicker ([pscustomobject]@{ Code = '920047' })) $true
Check 'ticker key hk00700' (Get-TickerKey 'hk00700') '00700'
Check 'ticker key 700 -> 00700' (Get-TickerKey '700') '00700'
$script:Cfg.Ticker = '920047'
Check 'quote page bj' (Get-QuotePageUrl) 'https://quote.eastmoney.com/bj/920047.html'
$script:Cfg.Ticker = '600519'
Check 'quote page sh' (Get-QuotePageUrl) 'https://quote.eastmoney.com/sh600519.html'
$script:Ticker = 'PDD'

Write-Host '[6] 成交额/涨跌方向'
$q = [pscustomobject]@{
    Name = '贵州茅台'; Code = '600519'; Price = 1435.26; PrevClose = 1410.27
    Open = 1408.00; High = 1442.50; Low = 1401.10; Volume = 4178000; Amount = 5954830000
    QuoteTime = '2026-11-13 16:14:55'; Chg = 24.99; Pct = 1.7724; Up = 1; Stale = $false
    Currency = 'CNY'; Market = 'ASH'; Warn = ''
}

function Render-Card([double]$scale, [string]$outFile) {
    $script:Scale = $scale
    Initialize-Assets
    $w = [int](350 * $scale); $h = [int](152 * $scale)
    $bmp = New-Object System.Drawing.Bitmap($w, $h)
    $bmp.SetResolution([single](96 * $scale), [single](96 * $scale))
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    try {
        $g.Clear([System.Drawing.Color]::FromArgb(255, 40, 40, 40))
        Draw-Card $g $w $h
    } finally { $g.Dispose() }
    $bmp.Save($outFile, [System.Drawing.Imaging.ImageFormat]::Png)
    $size = (Get-Item -LiteralPath $outFile).Length
    $bmp.Dispose()
    return $size
}

Write-Host '[7] 离屏渲染 (排版自检, PNG 输出到 ' + $renderDir + ')'
$script:Ticker = '600519'; $script:StockName = '贵州茅台'
$script:Quote = $q; $script:Cfg.Ticker = '600519'; $script:Cfg.StockName = '贵州茅台'
$script:DemoOn = $false; $script:Fetching = $false; $script:FetchErr = ''
$script:SourceUsed = '腾讯'; $script:QuoteAt = Get-Date; $script:SesCache = $null
Check 'render 100% 涨' ((Render-Card 1.0 (Join-Path $renderDir 'a-96-up.png')) -gt 1000) $true

# 大跌 + 长名称(港股) — 检查长名字是否压到徽章
$q2 = $q | Select-Object *
$q2.Name = '阿里巴巴-W(港股通)'; $q2.Code = '09988'; $q2.Price = 118.4; $q2.PrevClose = 121.9
$q2.Chg = -3.5; $q2.Pct = -2.8712; $q2.Up = -1; $q2.Currency = 'HKD'; $q2.Open = 0; $q2.High = 0; $q2.Low = 0
$q2.Volume = 0; $q2.Amount = 0; $q2.QuoteTime = ''
$script:Ticker = '09988'; $script:StockName = '阿里巴巴-W'; $script:Cfg.Ticker = '09988'
$script:Quote = $q2
Check 'render 100% 跌+长名' ((Render-Card 1.0 (Join-Path $renderDir 'b-96-down.png')) -gt 1000) $true

# 失败态: 只有 err, 没有行情
$script:Quote = $null
$script:FetchErr = '[tencent] timeout after 4000ms; [eastmoney] eastmoney no quote for 920047 ()'
Check 'render 失败态' ((Render-Card 1.0 (Join-Path $renderDir 'c-96-error.png')) -gt 1000) $true

# 北交所老代码告警
$q3 = $q | Select-Object *
$q3.Code = '430047'; $q3.Name = '诺思兰德'; $q3.Price = 8.17; $q3.PrevClose = 8.17; $q3.Chg = 0; $q3.Pct = 0
$q3.Up = 0; $q3.Volume = 0; $q3.Amount = 0; $q3.Warn = '量额为 0, 可能已停用/迁移至 92xxxx'
$script:Quote = $q3; $script:Ticker = '430047'; $script:StockName = '诺思兰德'; $script:Cfg.Ticker = '430047'
$script:FetchErr = ''
Check 'render 北交所告警' ((Render-Card 1.0 (Join-Path $renderDir 'd-96-warn.png')) -gt 1000) $true

# 150% 缩放
$script:Quote = $q; $script:Ticker = '600519'; $script:Cfg.Ticker = '600519'
Check 'render 150%' ((Render-Card 1.5 (Join-Path $renderDir 'e-144-up.png')) -gt 1000) $true

Write-Host ''
Write-Host '[8] 市场前缀剥离 (P0: 不能吃掉真实美股代码)'
Check 'USB 不被剥' (Get-TickerKey 'USB') 'USB'
Check 'SHW 不被剥' (Get-TickerKey 'SHW') 'SHW'
Check 'USA 不被剥' (Get-TickerKey 'USA') 'USA'
Check 'BJS 不被剥' (Get-TickerKey 'BJS') 'BJS'
Check 'USAA 不被剥' (Get-TickerKey 'USAA') 'USAA'
Check 'usPDD 正常剥' (Get-TickerKey 'usPDD') 'PDD'
Check 'usAAPL 正常剥' (Get-TickerKey 'usAAPL') 'AAPL'
Check 'sh600519 正常剥' (Get-TickerKey 'sh600519') '600519'
Check 'bj920047 正常剥' (Get-TickerKey 'bj920047') '920047'
Check 'hk00700 正常剥' (Get-TickerKey 'hk00700') '00700'
Check 'hk0700 正常剥(4位)' (Get-TickerKey 'hk0700') '00700'
$script:Cfg.Ticker = 'USB'
Check 'USB 行情页不再串台' (Get-QuotePageUrl) 'https://quote.eastmoney.com/us/USB.html'
$script:Cfg.Ticker = 'SHW'
Check 'SHW 行情页不再串台' (Get-QuotePageUrl) 'https://quote.eastmoney.com/us/SHW.html'
$script:Cfg.Ticker = 'usPDD'
Check 'usPDD 行情页仍正确' (Get-QuotePageUrl) 'https://quote.eastmoney.com/us/PDD.html'
$script:Cfg.Ticker = 'PDD'

Write-Host '[9] 标的匹配不再串台 (P1: 全等, 不用 StartsWith)'
$script:Ticker = 'USB'
Check 'USB vs USB 匹配' (Test-QuoteMatchesTicker ([pscustomobject]@{ Code = 'USB' })) $true
$script:Ticker = 'B'
Check 'B vs USB 不匹配' (Test-QuoteMatchesTicker ([pscustomobject]@{ Code = 'USB' })) $false
$script:Ticker = 'PD'
Check 'PD vs PDD 不匹配' (Test-QuoteMatchesTicker ([pscustomobject]@{ Code = 'PDD' })) $false
$script:Ticker = 'PDD'

Write-Host '[10] 启动缓存命中判定 (Load-LastQuote 改为全等)'
$oldLast = $script:LastPath
$tmpLast = Join-Path $renderDir 'lastQuote-test.json'
$script:LastPath = $tmpLast
try {
    $saved = [pscustomobject]@{ Code = 'PDD'; Price = 100.0; Pct = 1.0; SavedAt = (Get-Date).ToString('o') }
    [System.IO.File]::WriteAllText($tmpLast, ($saved | ConvertTo-Json -Depth 4))
    $script:Ticker = 'PDD'
    Check '缓存 PDD -> PDD 命中' ([bool](Load-LastQuote)) $true
    $script:Ticker = 'PD'
    Check '缓存 PDD -> PD 不误命中' ([bool](Load-LastQuote)) $false
    $script:Ticker = 'usPDD'
    Check '缓存 PDD -> usPDD 命中' ([bool](Load-LastQuote)) $true
    $script:Ticker = 'USB'
    Check '缓存 PDD -> USB 不命中' ([bool](Load-LastQuote)) $false
} finally {
    $script:LastPath = $oldLast
    Remove-Item -LiteralPath $tmpLast -Force -ErrorAction SilentlyContinue
    $script:Ticker = 'PDD'
}

Write-Host '[11] Load-Cfg 白名单与粘性源持久化'
$oldCfg = $script:CfgPath
$tmpCfg = Join-Path $renderDir 'config-test.json'
$script:CfgPath = $tmpCfg
try {
    [System.IO.File]::WriteAllText($tmpCfg, '{"Ticker": "PDD; calc.exe", "LastGoodSrc": "tencent"}')
    Load-Cfg
    Check '非法 Ticker 回退 PDD' $script:Cfg.Ticker 'PDD'
    Check '粘性源从配置恢复' $script:LastGoodSrc 'tencent'
    [System.IO.File]::WriteAllText($tmpCfg, '{"Ticker": "600519", "LastGoodSrc": "hacked"}')
    Load-Cfg
    Check '合法 Ticker 保留' $script:Cfg.Ticker '600519'
    Check '未知粘性源被丢弃' $script:LastGoodSrc ''
} finally {
    $script:CfgPath = $oldCfg
    Remove-Item -LiteralPath $tmpCfg -Force -ErrorAction SilentlyContinue
    $script:Cfg.Ticker = 'PDD'
    $script:Cfg.LastGoodSrc = ''
    $script:LastGoodSrc = ''
}

Write-Host '[12] 右键菜单处理器作用域 (v1.3.3 回归: 函数返回后事件处理器仍能访问菜单项)'
$oldCfg2 = $script:CfgPath
$tmpCfg2 = Join-Path $renderDir 'config-menu-test.json'
$script:CfgPath = $tmpCfg2
try {
    $script:Cfg.AutoHide = $true
    $script:Cfg.TopMost = $false
    $script:Cfg.BodyStyle = 'glass'
    $script:DemoOn = $false
    Build-Form
    Check 'Build-Form 成功' ($null -ne $script:Form) $true
    $menu = $script:Form.ContextMenuStrip
    Check '右键菜单项数' $menu.Items.Count 12
    $miOpen = $menu.GetType().GetMethod('OnOpening', [System.Reflection.BindingFlags]'NonPublic,Instance')
    Check 'OnOpening 方法存在' ($null -ne $miOpen) $true
    $ea = New-Object System.ComponentModel.CancelEventArgs
    try {
        $miOpen.Invoke($menu, [object[]]@($ea.PSObject.BaseObject)) | Out-Null
        Check 'OnOpening 不抛异常' $true $true
    } catch {
        Check 'OnOpening 不抛异常' $false $true
    }
    # 模拟设置对话框改过配置后打开菜单: 勾选状态应同步
    $script:Cfg.AutoHide = $false; $script:Cfg.TopMost = $true; $script:Cfg.BodyStyle = 'text'
    $ea2 = New-Object System.ComponentModel.CancelEventArgs
    $miOpen.Invoke($menu, [object[]]@($ea2.PSObject.BaseObject)) | Out-Null
    Check 'Opening 同步 AutoHide' $script:ItAutoHide.Checked $false
    Check 'Opening 同步 TopMost' $script:ItTop.Checked $true
    Check 'Opening 同步 BodyStyle' $script:ItBody.Checked $true
    # 点击菜单项: 处理器里不再是 $null, 应能正常翻转
    $script:ItAutoHide.PerformClick()
    Check '点击 AutoHide 翻转' $script:Cfg.AutoHide $true
    $script:ItBody.PerformClick()
    Check '点击 Body 翻转' $script:Cfg.BodyStyle 'glass'
    $script:ItTop.PerformClick()
    Check '点击 Top 翻转' $script:Cfg.TopMost $false
} finally {
    $script:CfgPath = $oldCfg2
    Remove-Item -LiteralPath $tmpCfg2 -Force -ErrorAction SilentlyContinue
    $script:Cfg.AutoHide = $true
    $script:Cfg.TopMost = $true
    $script:Cfg.BodyStyle = 'glass'
    $script:DemoOn = $false
}

Write-Host ("结果: {0} 通过 / {1} 失败" -f $script:Pass, $script:Fail)
if ($script:Fail -gt 0) { exit 1 } else { exit 0 }
