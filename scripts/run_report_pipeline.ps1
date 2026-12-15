<#
.SYNOPSIS
  Low-token one-shot report pipeline for project-to-template-report skill:
    1) Pre-build plan lint (anti-AI-slop, anti-automation-trace, code width <= 84, summary depth >= 2, secret check)
    2) Single-session hidden Word COM build (pixel-aligned 4x3 cover table, cloned lab headers, VS Code Light+ code boxes,
       three-line academic tables, deterministic auto-pagination fixer, integrated PDF export)
    3) Post-build contract diff + OOXML hygiene + PDF render + 2x3 contact-sheet generator + zero-leak verification
.EXAMPLE
  pwsh -ExecutionPolicy Bypass -File .\run_report_pipeline.ps1 `
    -Source ".\template.doc" `
    -Plan ".\report_plan.json" `
    -Out ".\<学号>-<姓名>-<课程名称>.docx" `
    -TemplateContract ".\template_contract.json"
#>
param(
    [Parameter(Mandatory=$true)][string]$Source,
    [Parameter(Mandatory=$true)][string]$Plan,
    [Parameter(Mandatory=$true)][string]$Out,
    [string]$TemplateContract = "",
    [string]$RenderDir = "",
    [string]$PdfOut = "",
    [string]$QaOut = "",
    [ValidateSet('Auto','PowerShell7','WindowsPowerShell')][string]$Runtime = 'PowerShell7'
)

$ErrorActionPreference = 'Stop'
$scriptDir = $PSScriptRoot
$outFull = [IO.Path]::GetFullPath($Out)
$outDir = Split-Path -Parent $outFull
$stem = [IO.Path]::GetFileNameWithoutExtension($outFull)

if (-not $PdfOut)    { $PdfOut    = Join-Path $outDir ($stem + '.pdf') }
if (-not $RenderDir) { $RenderDir = Join-Path $outDir ($stem + '_pages') }
if (-not $QaOut)     { $QaOut     = Join-Path $outDir ($stem + '.qa_full.json') }

$uvCmd = Get-Command uv -ErrorAction SilentlyContinue
function Invoke-QaPython([string[]]$PyArgs) {
    if ($uvCmd) {
        & uv run --with python-docx --with pypdfium2 --with pillow python @PyArgs
    } else {
        & python @PyArgs
    }
    if ($LASTEXITCODE -ne 0) { throw "QA script exited with code $LASTEXITCODE" }
}

Write-Output "=== [1/3] PRE-BUILD PLAN LINT (ZERO-TOKEN GATE) ==="
$qaPy = Join-Path $scriptDir 'verify_report_qa.py'
Invoke-QaPython @($qaPy, '--lint-plan', $Plan)

Write-Output "=== [2/3] WORD COM BUILD + COVER ALIGN + AUTO-PAGINATION + PDF ==="
& pwsh -NoProfile -ExecutionPolicy Bypass -File (Join-Path $scriptDir 'build_multi_lab_report.ps1') `
    -Source $Source `
    -Plan $Plan `
    -Out $outFull `
    -PdfOut $PdfOut `
    -Runtime $Runtime
if ($LASTEXITCODE -ne 0) { throw "Word build failed with code $LASTEXITCODE" }

Write-Output "=== [3/3] POST-BUILD CONTRACT + OOXML HYGIENE + CONTACT SHEETS ==="
if (Test-Path $RenderDir) { Remove-Item $RenderDir -Recurse -Force }
$qaArgs = @($qaPy, '--docx', $outFull, '--pdf', $PdfOut, '--render-dir', $RenderDir, '--qa-out', $QaOut)
if ($TemplateContract -and (Test-Path $TemplateContract)) {
    $qaArgs += @('--template-contract', $TemplateContract)
}
Invoke-QaPython $qaArgs

# Clean up any orphan headless Word COM process without touching user's visible Word windows
Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq [IntPtr]::Zero } | Stop-Process -Force -ErrorAction SilentlyContinue
Write-Output "=== PIPELINE COMPLETE: $outFull ==="
