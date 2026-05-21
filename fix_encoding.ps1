$path = "c:\Users\Administrator\Downloads\오리산지원가연동프로그램\create_excel.ps1"
$content = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8)
$bom = New-Object System.Text.UTF8Encoding $true
[System.IO.File]::WriteAllText($path, $content, $bom)
Write-Host "BOM added successfully"
$bytes = [System.IO.File]::ReadAllBytes($path)
Write-Host "First 3 bytes: $($bytes[0].ToString('X2')) $($bytes[1].ToString('X2')) $($bytes[2].ToString('X2'))"
