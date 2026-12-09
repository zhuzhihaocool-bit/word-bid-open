<#
.SYNOPSIS
    投标文件提交前自动验证脚本
.DESCRIPTION
    运行 officecli validate、view issues、view stats 检查投标文件质量
.PARAMETER BidDoc
    投标文件 .docx 的完整路径
.PARAMETER ResidualPattern
    旧项目名、旧编号、其他城市名等需要检索的残留模式，可传多个。
#>
param(
    [Parameter(Mandatory=$true)] [string]$BidDoc,
    [string[]]$ResidualPattern = @()
)

$ErrorActionPreference = 'Continue'
$errors = @()

Write-Host "=== 投标文件质量验证 ==="
Write-Host "文件: $BidDoc`n"

# 1. Schema 验证
Write-Host "[1/5] Schema 验证..."
$result = officecli validate "$BidDoc" --json 2>$null
if ($LASTEXITCODE -ne 0) {
    $errors += "Schema 验证失败"
    Write-Host "  ❌ 失败"
} else {
    Write-Host "  ✅ 通过"
}

# 2. 格式问题检查
Write-Host "`n[2/5] 格式问题检查..."
$issues = officecli view "$BidDoc" issues --json 2>$null
if ($issues -match "overflow|outside|clip") {
    $errors += "存在文本溢出问题"
    Write-Host "  ⚠️  发现溢出问题"
} else {
    Write-Host "  ✅ 无格式问题"
}

# 3. 文档统计
Write-Host "`n[3/5] 文档统计..."
$stats = officecli view "$BidDoc" stats --json 2>$null
Write-Host "  已输出统计信息"

# 4. 占位符检查
Write-Host "`n[4/5] 占位符检查..."
$text = officecli view "$BidDoc" text 2>$null
$placeholders = $text | Select-String -Pattern "xxxx|XXXX|lorem|ipsum|<TODO>|\{\{.*\}\}|\$.*\$|（待|（需|（请|TBD|TODO" -AllMatches
if ($placeholders) {
    $errors += "存在未填写的占位符"
    Write-Host "  ❌ 发现占位符:"
    $placeholders | ForEach-Object { Write-Host "    - $_" }
} else {
    Write-Host "  ✅ 无残留占位符"
}

# 5. 自定义残留检索
Write-Host "`n[5/6] 自定义残留检索..."
if ($ResidualPattern.Count -eq 0) {
    Write-Host "  （未提供残留模式，跳过）"
} else {
    $residualHits = @()
    foreach ($pattern in $ResidualPattern) {
        $matches = $text | Select-String -Pattern $pattern -AllMatches
        if ($matches) {
            $residualHits += $matches
        }
    }
    if ($residualHits.Count -gt 0) {
        $errors += "存在旧项目/模板残留"
        Write-Host "  ❌ 发现残留:"
        $residualHits | Select-Object -First 30 | ForEach-Object { Write-Host "    - $_" }
    } else {
        Write-Host "  ✅ 未发现指定残留"
    }
}

# 6. 页面截图（可选，用于视觉检查）
Write-Host "`n[6/6] 截图检查..."
Write-Host "  （请手动运行: officecli view `"$BidDoc`" screenshot --page 1）"

# 汇总
Write-Host "`n=== 验证结果 ==="
if ($errors.Count -eq 0) {
    Write-Host "✅ 全部通过"
} else {
    Write-Host "❌ 发现 $($errors.Count) 个问题:"
    $errors | ForEach-Object { Write-Host "  - $_" }
}
