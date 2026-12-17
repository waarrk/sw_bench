# analysis/QUESTIONS.md の疑問を分ける測定（リモートデスクトップのままでよい分．GPU の試験は gpu_followup で PC の前）
#   pwsh -File followup.ps1 [-Py <python.exe>] [-Only <label,...>]
param([string]$Py = "python", [string]$Only = "")
$ErrorActionPreference = "Continue"
Set-Location $PSScriptRoot
$runs = @(
    # 近道の 1 回目だけ短いのは前の人の道のせいか: 近道を 4 回続けてから人の道を 4 回
    @{label = "followup_realism_blocks";  args = @("--suite", "realism", "--real-order", "blocks", "--real-rounds", "2")},
    # 部品を作る時間が 2 群に分かれるのは溜まるせいか: 回ごとに SOLIDWORKS を起動し直す
    @{label = "followup_realism_restart"; args = @("--suite", "realism", "--restart-each", "--real-rounds", "2")},
    # 干渉しない対・STEP の設定・保存の差・閉じたあとのメモリ
    @{label = "followup_short";           args = @("--suite", "stress", "--attacks", "interf,stepopts,savesplit,memreturn", "--stress-minutes", "300")},
    # churn を分ける（どの操作が溜めるか，GDI と部品数のどちらで落ちるか）．1 本 200 分まで
    @{label = "followup_churn";           args = @("--suite", "stress", "--attacks", "churn,churn_reopen,churn_create,churn_gdi", "--stress-minutes", "800")}
)
foreach ($r in $runs) {
    if ($Only -and -not ($Only.Split(",") -contains $r.label)) { continue }
    $log = "results/$($r.label)_console.log"
    "=== $(Get-Date -Format s) $($r.label) 開始" | Tee-Object -FilePath results/followup.log -Append
    & $Py swbench.py run --label $r.label --size large --disk-mb 0 @($r.args) *> $log
    "=== $(Get-Date -Format s) $($r.label) 終了 exit=$LASTEXITCODE" | Tee-Object -FilePath results/followup.log -Append
}
