param(
    [Parameter(Mandatory=$true)] [string]$MainDoc,
    [Parameter(Mandatory=$true)] [string]$SourceDoc,
    [Parameter(Mandatory=$true)] [string]$AnchorPattern,
    [string]$NextAnchorPattern,
    [switch]$SkipFirstParagraphs = $true,
    [int]$SkipCount = 2
)

$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

try {
    Write-Host "Opening main document: $MainDoc"
    $mainDoc = $word.Documents.Open($MainDoc)

    # Find anchor paragraph
    $anchorPara = $null
    for ($i = 1; $i -le $mainDoc.Paragraphs.Count; $i++) {
        $text = $mainDoc.Paragraphs.Item($i).Range.Text.Trim()
        if ($text -match $AnchorPattern) {
            $anchorPara = $i
            Write-Host "Found anchor '$AnchorPattern' at paragraph $i"
            break
        }
    }
    if (-not $anchorPara) { throw "Anchor paragraph not found: $AnchorPattern" }

    # Delete old content if next anchor specified
    if ($NextAnchorPattern) {
        $nextPara = $null
        for ($i = $anchorPara + 1; $i -le $mainDoc.Paragraphs.Count; $i++) {
            if ($mainDoc.Paragraphs.Item($i).Range.Text.Trim() -match $NextAnchorPattern) {
                $nextPara = $i
                break
            }
        }
        if ($nextPara) {
            $startRange = $mainDoc.Paragraphs.Item($anchorPara + 1).Range.Start
            $endRange = $mainDoc.Paragraphs.Item($nextPara - 1).Range.End
            Write-Host "Deleting old content (para $($anchorPara+1) to $($nextPara-1))"
            $mainDoc.Range($startRange, $endRange).Delete()
        }
    }

    # Open source and copy
    Write-Host "Opening source: $SourceDoc"
    $sourceDoc = $word.Documents.Open($SourceDoc)

    $sourceStart = if ($SkipFirstParagraphs) {
        $sourceDoc.Paragraphs.Item($SkipCount + 1).Range.Start
    } else {
        $sourceDoc.Paragraphs.Item(1).Range.Start
    }
    $sourceEnd = $sourceDoc.Paragraphs.Item($sourceDoc.Paragraphs.Count).Range.End - 1
    $sourceDoc.Range($sourceStart, $sourceEnd).Copy()
    $sourceDoc.Close($false)

    # Paste after anchor
    $pasteTarget = $mainDoc.Paragraphs.Item($anchorPara).Range
    $pasteTarget.Collapse(0)
    $pasteTarget.Paste()

    # Save
    $mainDoc.Save()
    Write-Host "Saved: $MainDoc"
    $mainDoc.Close()
    Write-Host "Done!"
} finally {
    $word.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}
