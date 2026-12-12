Write-Host "=== Info Sistem Singkat ===" -ForegroundColor Cyan
Write-Host "Pengguna : $env:USERNAME"
Write-Host "Komputer : $env:COMPUTERNAME"
Write-Host "Waktu    : $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
