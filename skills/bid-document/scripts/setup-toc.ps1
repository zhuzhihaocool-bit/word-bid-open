<#
.SYNOPSIS
    使用 Word COM 为投标文件设置多级自动编号和生成目录
.DESCRIPTION
    将标题1/2/3/4设置为多级自动编号（如 1、1.1、1.1.1），
    并在文档开头插入/更新总目录
.PARAMETER DocPath
    投标文件 .docx 的完整路径
#>
param(
    [Parameter(Mandatory=$true)] [string]$DocPath
)

$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

try {
    Write-Host "Opening: $DocPath"
    $doc = $word.Documents.Open($DocPath)

    # 1. 设置多级列表链接到标题样式
    Write-Host "[1/3] 设置多级自动编号..."
    $listGallery = $word.ListGalleries.Item(3)  # wdOutlineNumberGallery
    $listTemplate = $listGallery.ListTemplates.Item(1)
    
    # 链接标题1-4到列表层级
    for ($level = 1; $level -le 4; $level++) {
        $listLevel = $listTemplate.ListLevels.Item($level)
        $listLevel.LinkedStyle = "标题 $level"
    }

    # 2. 应用多级列表到文档
    $doc.Content.ListFormat.ApplyListTemplate($listTemplate)

    # 3. 在文档开头插入目录
    Write-Host "[2/3] 插入/更新目录..."
    $tocRange = $doc.Range(0, 0)
    
    # 查找是否已有目录
    $existingToc = $doc.TablesOfContents
    if ($existingToc.Count -gt 0) {
        Write-Host "  发现现有目录，正在更新..."
        for ($i = 1; $i -le $existingToc.Count; $i++) {
            $existingToc.Item($i).Update()
        }
    } else {
        Write-Host "  正在插入新目录..."
        $toc = $doc.TablesOfContents.Add($tocRange, $true, 1, 3)  # 1-3级标题
    }

    # 4. 保存
    Write-Host "[3/3] 保存..."
    $doc.Save()
    $doc.Close()
    Write-Host "✅ 完成！目录和编号已设置"
} finally {
    $word.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}
