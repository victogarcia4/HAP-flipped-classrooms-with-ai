$ErrorActionPreference = "Stop"

$root = "C:\Users\skint\Desktop\Flipping the AP Classroom"
$template = "C:\Users\skint\Downloads\Brochure.docx"
$target = Join-Path $root "BIOL2402\lecture_activities\Unit_5\BIOL2402-CH13-Endocrine_System-Instructor_Guide.docx"
$fallbackTarget = Join-Path $root "BIOL2402\lecture_activities\Unit_5\BIOL2402-CH13-Endocrine_System-Instructor_Guide_Brochure_Format.docx"
$xmlGenerator = Join-Path $root "tools\generate_ch13_brochure_docxml.js"
$zipper = Join-Path $root "tools\zip_folder_openxml.js"
$documentXml = Join-Path $root "tools\ch13_brochure_document.xml"
$work = Join-Path $root ("tools\_brochure_ch13_work_" + [Guid]::NewGuid().ToString("N"))

New-Item -ItemType Directory -Path $work | Out-Null

node $xmlGenerator | Out-Null

$zipTemplate = Join-Path $work "template.zip"
Copy-Item -LiteralPath $template -Destination $zipTemplate -Force
Expand-Archive -LiteralPath $zipTemplate -DestinationPath $work -Force

Copy-Item -LiteralPath $documentXml -Destination (Join-Path $work "word\document.xml") -Force

$finalTarget = $target
if (Test-Path $target) {
    try {
        Remove-Item -LiteralPath $target -Force
    } catch {
        $finalTarget = $fallbackTarget
        if (Test-Path $finalTarget) { Remove-Item -LiteralPath $finalTarget -Force }
    }
}
$old = Get-Location
Set-Location $work
node $zipper $work "$finalTarget.zip" | Out-Null
Set-Location $old
Move-Item -LiteralPath "$finalTarget.zip" -Destination $finalTarget -Force

try { Remove-Item -LiteralPath $work -Recurse -Force } catch {}
Write-Host "Updated brochure-formatted instructor guide:"
Write-Host $finalTarget
