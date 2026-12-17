# analysis/QUESTIONS.md の GPU と VRAM の疑問を分ける測定．PC の前でサインインしたまま，画面を消さずに実行する
#   pwsh -File gpu_followup.ps1 [-Py <python.exe>]
param([string]$Py = "python")
$ErrorActionPreference = "Continue"
Set-Location $PSScriptRoot
$runs = @(
    # 共有 GPU メモリを使い始めると遅くなるか: マウスで 30 秒回す（コマ数を増やす）
    @{label = "gpu_followup_drag30";  args = @("--suite", "realism", "--drag-seconds", "30")},
    # イメージ品質・断面の設定・解決済みで開いた 448/512/1024 個（VRAM とコミット）
    @{label = "gpu_followup_stress";  args = @("--suite", "stress", "--real", "--drag-seconds", "30", "--attacks", "quality,section_gfx,parts_resolved", "--stress-minutes", "300")}
)
foreach ($r in $runs) {
    $log = "results/$($r.label)_console.log"
    "=== $(Get-Date -Format s) $($r.label) 開始" | Tee-Object -FilePath results/gpu_followup.log -Append
    & $Py swbench.py run --label $r.label --size large --disk-mb 0 @($r.args) *> $log
    "=== $(Get-Date -Format s) $($r.label) 終了 exit=$LASTEXITCODE" | Tee-Object -FilePath results/gpu_followup.log -Append
}
