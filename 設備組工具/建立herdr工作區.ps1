# 建立設備組 herdr 工作區（在 herdr 的任一格子裡執行）
#   powershell -ExecutionPolicy Bypass -File 設備組工具\建立herdr工作區.ps1
# 會新增四個工作區；不會關閉既有的工作區。重跑會再建一套，請先把舊的關掉。
param([switch]$NoAgents)

if ($env:HERDR_ENV -ne "1") { Write-Host "請在 herdr 的格子裡執行" -ForegroundColor Red; exit 1 }
$root = "C:\Users\user\allen"
$envArgs = @("--env", "PYTHONIOENCODING=utf-8")

function J($out) { ($out | Out-String) | ConvertFrom-Json }

function New-Ws($label, $cwd, $firstTab) {
    $r = (J (herdr workspace create --cwd $cwd --label $label @envArgs --no-focus)).result
    herdr tab rename $r.tab.tab_id $firstTab | Out-Null
    return @{ ws = $r.workspace.workspace_id; tab = $r.tab.tab_id; pane = $r.root_pane.pane_id; cwd = $cwd }
}
function New-Tab($ws, $label) {
    $r = (J (herdr tab create --workspace $ws.ws --cwd $ws.cwd --label $label @envArgs --no-focus)).result
    return $r.root_pane.pane_id
}
function Split($pane, $dir, $cwd, $ratio = 0.5) {
    (J (herdr pane split $pane --direction $dir --ratio $ratio --cwd $cwd @envArgs --no-focus)).result.pane.pane_id
}
function Name($pane, $label) { herdr pane rename $pane $label | Out-Null }
function Hint($pane, $text) { herdr pane run $pane "Write-Host '$text' -ForegroundColor Cyan" | Out-Null }
$agents = @()
function Agent($pane, $name, $kind) { $script:agents += , @($pane, $name, $kind) }

# 🔵 平板管理 ------------------------------------------------------------
$w = New-Ws "🔵 平板管理" $root "上網儀表板"
$a = $w.pane; $b = Split $a right $root; $c = Split $b down $root
Name $a "總覽"; Name $b "未上網iPad"; Name $c "未上網Surface"
herdr pane run $a "uv run tablet_dashboard.py --view summary" | Out-Null
herdr pane run $b "uv run tablet_dashboard.py --view ipad" | Out-Null
herdr pane run $c "uv run tablet_dashboard.py --view surface" | Out-Null
$a = New-Tab $w "清單與巡檢"; $b = Split $a right $root 0.6
Name $a "平板助手"; Name $b "指令列"; Agent $a "tablet" "claude"
Hint $b "產出未上網清單：uv run --with pandas --with openpyxl python check_offline_tablets.py"

# 🟢 設備組網頁 ----------------------------------------------------------
$web = Join-Path $root "設備組網頁"
$w = New-Ws "🟢 設備組網頁" $web "編輯發布"
$a = $w.pane; $b = Split $a right $web 0.6
Name $a "網頁助手"; Name $b "指令列"; Agent $a "web" "claude"
herdr pane run $b "git status --short" | Out-Null
$a = New-Tab $w "上線檢查"; Name $a "上線驗證"
Hint $a "線上網址：https://allen605612-prog.github.io/facilities/設備組網頁/   驗證：curl.exe -s <網址> | Select-String <關鍵字>"

# 🟠 網路與設備 ----------------------------------------------------------
$tool = Join-Path $root "設備組工具"
$w = New-Ws "🟠 網路與設備" $tool "Wi-Fi票券"
$a = $w.pane; $b = Split $a right $tool 0.6
Name $a "網路助手"; Name $b "指令列"; Agent $a "network" "claude"
Hint $b "UniFi 優惠券：在左邊網路助手輸入 /UniFi優惠券"
$a = New-Tab $w "硬碟健康"; Name $a "硬碟檢查"
Hint $a "硬碟健康：在任一 Claude 格子輸入 /硬碟健康檢查"

# 🟣 教學與行政 ----------------------------------------------------------
$exam = Join-Path $root "出題"
$w = New-Ws "🟣 教學與行政" $exam "出題講義"
$a = $w.pane; $b = Split $a right $exam
Name $a "出題助手"; Name $b "配圖助手"
Agent $a "exam" "claude"; Agent $b "image" "codex"
$a = New-Tab $w "得獎與名條"; $b = Split $a right $root 0.6
herdr pane run $a "Set-Location '$root'" | Out-Null
Name $a "行政助手"; Name $b "指令列"; Agent $a "office" "claude"
Hint $b "得獎海報 /得獎海報、橫幅 /橫幅、名條 SOP：班級名條彙整_SOP.md"

# 啟動 AI 助手 -------------------------------------------------------------
if (-not $NoAgents) {
    Start-Sleep 2
    foreach ($x in $agents) {
        $out = herdr agent start $x[1] --kind $x[2] --pane $x[0] --timeout 60000 2>&1 | Out-String
        if ($out -match '"error"|agent_not_ready') { Write-Host "⚠ $($x[1])（$($x[0])）需要手動確認：$out" -ForegroundColor Yellow }
        else { Write-Host "✓ $($x[1]) 已啟動（$($x[0])）" -ForegroundColor Green }
    }
}
Write-Host "完成。Alt+1～9 切換工作區。" -ForegroundColor Green
