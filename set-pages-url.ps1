$ErrorActionPreference = 'Stop'
Write-Host 'OZBEK Office Add-in - GitHub Pages manzilini sozlash' -ForegroundColor Cyan
$ownerInput = Read-Host 'GitHub foydalanuvchi nomingiz (Enter = xurshidbekkomiljonov71-cpu)'
$owner = if ([string]::IsNullOrWhiteSpace($ownerInput)) { 'xurshidbekkomiljonov71-cpu' } else { $ownerInput }
$repo = Read-Host 'Repository nomi (Enter = ozbek-office-addin)'
if ([string]::IsNullOrWhiteSpace($owner)) { throw 'GitHub username kiritilmadi.' }
if ([string]::IsNullOrWhiteSpace($repo)) { $repo = 'ozbek-office-addin' }
$baseUrl = "https://$owner.github.io/$repo"
$baseDomain = "https://$owner.github.io"
$template = Join-Path $PSScriptRoot 'manifest-template.xml'
$out = Join-Path $PSScriptRoot 'manifest.xml'
$content = Get-Content -LiteralPath $template -Raw -Encoding UTF8
$content = $content.Replace('{{BASE_URL}}', $baseUrl).Replace('{{BASE_DOMAIN}}', $baseDomain)
Set-Content -LiteralPath $out -Value $content -Encoding UTF8
Write-Host "`nTayyor manifest: $out" -ForegroundColor Green
Write-Host "Sayt manzili: $baseUrl" -ForegroundColor Green
Write-Host 'Endi barcha loyiha fayllarini GitHub repository-ga yuklang.' -ForegroundColor Yellow
