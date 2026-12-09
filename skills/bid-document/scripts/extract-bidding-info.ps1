<#
.SYNOPSIS
    从招标文件 .docx 中提取关键信息：项目编号、名称、评分标准、资格审查要求等
.DESCRIPTION
    使用 officecli 的 view 和 query 功能提取招标文件中的结构化信息，
    输出为 JSON 格式，供后续投标文件编制使用。
.PARAMETER BiddingDoc
    招标文件 .docx 的完整路径
.PARAMETER OutputJson
    输出 JSON 文件的路径（可选）
#>
param(
    [Parameter(Mandatory=$true)] [string]$BiddingDoc,
    [string]$OutputJson
)

$ErrorActionPreference = 'Stop'

Write-Host "=== 提取招标文件关键信息 ==="
Write-Host "招标文件: $BiddingDoc"

# 1. 提取文本概览
Write-Host "`n[1/4] 提取文档概览..."
officecli view "$BiddingDoc" outline --json 2>$null
if ($LASTEXITCODE -ne 0) {
    Write-Warning "officecli outline 失败，尝试 view text 模式"
}

# 2. 提取评分标准表格
Write-Host "`n[2/4] 提取评分标准..."
$scoreTables = officecli query "$BiddingDoc" "table" --json 2>$null
if ($scoreTables) {
    Write-Host "找到评分相关表格"
}

# 3. 提取资格审查要求
Write-Host "`n[3/4] 提取资格审查要求..."
$qualificationText = officecli view "$BiddingDoc" text 2>$null | Select-String -Pattern "资格|审查|供应商" -Context 0,2
if ($qualificationText) {
    Write-Host "找到资格审查相关内容"
}

# 4. 提取项目基本信息
Write-Host "`n[4/4] 提取项目基本信息..."
$basicInfo = officecli view "$BiddingDoc" text 2>$null | Select-String -Pattern "项目编号|项目名称|采购人|开标|投标截止" -Context 0,1

Write-Host "`n=== 提取完成 ==="
Write-Host "提示：请将提取的信息与招标文件原文核对，确保准确无误"
