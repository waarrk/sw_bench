# 一晩の対照実験（PC の前でサインインしたまま，画面を消さずに実行する）
#   pwsh -File overnight.ps1 [-Py <python.exe>]
param([string]$Py = "python")
$ErrorActionPreference = "Continue"
Set-Location $PSScriptRoot
$runs = @(
    @{label = "before_realism";         args = @("--suite", "realism", "--real-rounds", "2")},
    @{label = "before_storage_console"; args = @("--suite", "storage", "--real", "--store-rounds", "2")},
    @{label = "before_stress_console";  args = @("--suite", "stress", "--real", "--attacks", "windows,parts,step,overlap,chain", "--stress-minutes", "150")},
    @{label = "before_churn_console";   args = @("--suite", "stress", "--real", "--attacks", "churn", "--stress-minutes", "150")}
)
foreach ($r in $runs) {
    $log = "results/$($r.label)_console.log"
    "=== $(Get-Date -Format s) $($r.label) 開始" | Tee-Object -FilePath results/overnight.log -Append
    & $Py swbench.py run --label $r.label --size large --disk-mb 0 @($r.args) *> $log
    "=== $(Get-Date -Format s) $($r.label) 終了 exit=$LASTEXITCODE" | Tee-Object -FilePath results/overnight.log -Append
}
