param([string]$Name = "yahoo_clip.json")
$dir = "data\yahoo_html"
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$path = Join-Path $dir $Name
Get-Clipboard | Set-Content -Path $path -Encoding utf8
$len = (Get-Item $path).Length
Write-Host "Saved $path ($len bytes)"
