chcp 65001 | Out-Null
$itemId = "1000523091916"
$url = "https://www.ssg.com/item/itemView.ssg?itemId=$itemId"
$userAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"

try {
    Write-Host "Fetching $url..."
    $r = Invoke-WebRequest -Uri $url -UserAgent $userAgent -TimeoutSec 15 -UseBasicParsing
    Write-Host "Response Status: $($r.StatusCode)"
    
    $content = $r.Content
    Write-Host "Content length: $($content.Length)"
    
    # JSON-LD 또는 script 태그 중 상품 정보가 있는지 검색
    $matches = [regex]::Matches($content, '<script[^>]*>(.*?)</script>', [System.Text.RegularExpressions.RegexOptions]::Singleline)
    foreach ($m in $matches) {
        $val = $m.Groups[1].Value
        if ($val -like "*@type*Product*" -or $val -like "*itemPrice*" -or $val -like "*dispPrce*") {
            Write-Host "Found product JSON in script tag!"
            $preview = $val.Substring(0, [Math]::Min(1000, $val.Length))
            Write-Host $preview
            Write-Host "--------------------------------"
        }
    }
    
    # 가격과 관련된 meta 태그들
    $metaMatches = [regex]::Matches($content, '<meta\s+property="([^"]+)"\s+content="([^"]*)"')
    foreach ($mm in $metaMatches) {
        $prop = $mm.Groups[1].Value
        $val = $mm.Groups[2].Value
        if ($prop -like "*price*" -or $prop -like "*image*" -or $prop -like "*title*") {
            Write-Host "Meta property: $prop = $val"
        }
    }

    # "쓱배송" 이라는 글자가 있는지 검색
    if ($content -like "*쓱배송*") {
        Write-Host "Contains '쓱배송'"
    } else {
        Write-Host "No '쓱배송' text found directly"
    }

} catch {
    Write-Host "Error: $($_.Exception.Message)"
}
