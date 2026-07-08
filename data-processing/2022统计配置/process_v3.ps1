# ============================================
# Final Data Processing Script v3
# ============================================

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false; $excel.DisplayAlerts = $false
$srcPath = "D:\project\data-processing\2022配置统计表.xlsx"
$workbook = $excel.Workbooks.Open($srcPath)

function Read-Sheet($sheetName) {
    $sheet = $workbook.Sheets.Item($sheetName)
    $ur = $sheet.UsedRange
    $rows = $ur.Rows.Count; $cols = $ur.Columns.Count
    $data = @()
    for ($r = 1; $r -le $rows; $r++) {
        $rd = @(); $has = $false
        for ($c = 1; $c -le $cols; $c++) {
            $val = $sheet.Cells.Item($r, $c).Text
            if ($val) { $has = $true }
            $rd += $val
        }
        if ($has) { $data += ,$rd }
    }
    return $data
}

Write-Output "Reading data..."
$D1 = Read-Sheet "20-22年成交客户列表"
$D2 = Read-Sheet "23年成交列表"
$D3 = Read-Sheet "2024年成交列表"
$D4 = Read-Sheet "2025成交列表"
$D5 = Read-Sheet "成交电话列表"
$D6 = Read-Sheet "皮革总"
$D7 = Read-Sheet "包装食品"
Write-Output "Done reading."

# ========== Country mapping ==========
$cmap = @{
    "俄罗斯"="俄罗斯";"俄国"="俄罗斯";"美国"="美国";"USA"="美国";"阿联酋"="阿联酋";"UAE"="阿联酋"
    "印度"="印度";"印度尼西亚"="印尼";"越南"="越南";"越南老客户"="越南";"印尼"="印尼"
    "韩国"="韩国";"韩国/阿里"="韩国";"日本"="日本";"日本老客户"="日本"
    "墨西哥"="墨西哥";"墨西哥老客户"="墨西哥";"墨西哥蒙特雷"="墨西哥"
    "埃及"="埃及";"埃及/独立"="埃及";"荷兰"="荷兰";"荷兰/ali"="荷兰";"秘鲁"="秘鲁";"秘鲁/阿里"="秘鲁"
    "英国"="英国";"UK"="英国";"德国"="德国";"法国"="法国";"意大利"="意大利";"西班牙"="西班牙"
    "巴西"="巴西";"土耳其"="土耳其";"巴基斯坦"="巴基斯坦"
    "孟加拉"="孟加拉";"孟加拉国"="孟加拉";"泰国"="泰国"
    "马来西亚"="马来西亚";"菲律宾"="菲律宾";"澳大利亚"="澳大利亚";"加拿大"="加拿大"
    "波兰"="波兰";"葡萄牙"="葡萄牙"
    "以色列"="以色列";"伊朗"="伊朗";"伊拉克"="伊拉克"
    "沙特"="沙特";"沙特阿拉伯"="沙特"
    "南非"="南非";"肯尼亚"="肯尼亚";"阿根廷"="阿根廷"
    "哥伦比亚"="哥伦比亚";"智利"="智利"
    "新西兰"="新西兰";"匈牙利"="匈牙利";"乌克兰"="乌克兰"
    "罗马尼亚"="罗马尼亚";"保加利亚"="保加利亚"
    "立陶宛"="立陶宛";"芬兰"="芬兰";"瑞典"="瑞典"
    "黎巴嫩"="黎巴嫩";"缅甸"="缅甸";"蒙古"="蒙古"
    "乌兹别克斯坦"="乌兹别克斯坦";"哈萨克斯坦"="哈萨克斯坦"
    "洪都拉斯"="洪都拉斯";"危地马拉"="危地马拉"
    "津巴布韦"="津巴布韦";"摩洛哥"="摩洛哥"
    "阿富汗"="阿富汗";"马达加斯加"="马达加斯加"
    "埃塞俄比亚"="埃塞俄比亚";"埃塞"="埃塞俄比亚"
}

function cc($n) {
    if (-not $n) { return "" }
    $n = $n.Trim()
    if ($cmap.ContainsKey($n)) { return $cmap[$n] }
    return $n
}

function xe($t) {
    if (-not $t) { return "" }
    $m = [regex]::Match($t, '[\w\.\-\+]+@[\w\.\-]+\.\w+')
    if ($m.Success) { return $m.Value.Trim().TrimEnd(';').TrimEnd(',') }
    return ""
}

# ========== Build customer list ==========
$all = [System.Collections.ArrayList]::new()

function AddCust($co, $cn, $em, $ph, $cp, $url, $prod, $cat, $ind, $yr, $src) {
    $co = cc $co
    if (-not $em) { $em = xe $cp }
    if (-not $em) { $em = xe $url }
    if (-not $co -and -not $cn -and -not $em) { return }
    $o = New-Object PSObject -Property @{
        Country=[string]$co; Contact=[string]$cn; Email=[string]$em; Phone=[string]$ph
        Company=[string]$cp; Website=[string]$url; Product=[string]$prod
        Category=[string]$cat; Industry=[string]$ind; SourceYear=[string]$yr; Source=[string]$src
    }
    [void]$all.Add($o)
}

# 20-22年: 0国家,1联系人,2邮箱,3电话,4企业,5网址,6地址,7产品
for ($i=1;$i-lt$D1.Count;$i++){ $r=$D1[$i]; if($r[0].Trim()){AddCust $r[0].Trim() $r[1].Trim() $r[2].Trim() $r[3].Trim() $r[4].Trim() $r[5].Trim() $r[6].Trim() "" "" "20-22" "20-22年成交客户列表"} }
Write-Output "20-22: $($all.Count)"

# 23年: 0客户,1业务,2日期,3客户名,4国家,5联系方式,6产品,7分类,8行业
$c0=$all.Count; for($i=1;$i-lt$D2.Count;$i++){ $r=$D2[$i]; $n=$r[3].Trim(); if(!$n){$n=$r[0].Trim()}; if(!$r[4].Trim()-and!$n-and!$r[5].Trim()){continue}; AddCust $r[4].Trim() $n (xe $r[5].Trim()) "" $r[5].Trim() "" $r[6].Trim() $r[7].Trim() $r[8].Trim() "2023" "23年成交列表" }
Write-Output "23年: +$($all.Count-$c0) ($($all.Count))"

# 2024年: same format
$c0=$all.Count; for($i=1;$i-lt$D3.Count;$i++){ $r=$D3[$i]; $n=$r[3].Trim(); if(!$n){$n=$r[0].Trim()}; if(!$r[4].Trim()-and!$n-and!$r[5].Trim()-and!$r[6].Trim()){continue}; AddCust $r[4].Trim() $n (xe $r[5].Trim()) "" $r[5].Trim() "" $r[6].Trim() $r[7].Trim() $r[8].Trim() "2024" "2024年成交列表" }
Write-Output "2024: +$($all.Count-$c0) ($($all.Count))"

# 2025: same format
$c0=$all.Count; for($i=1;$i-lt$D4.Count;$i++){ $r=$D4[$i]; $n=$r[3].Trim(); if(!$n){$n=$r[0].Trim()}; if(!$r[4].Trim()-and!$n-and!$r[5].Trim()-and!$r[6].Trim()){continue}; AddCust $r[4].Trim() $n (xe $r[5].Trim()) "" $r[5].Trim() "" $r[6].Trim() $r[7].Trim() $r[8].Trim() "2025" "2025成交列表" }
Write-Output "2025: +$($all.Count-$c0) ($($all.Count))"

# 成交电话: 0国家,1联系人,2邮箱,3年份,4产品,5公司,6备注
$c0=$all.Count; for($i=1;$i-lt$D5.Count;$i++){ $r=$D5[$i]; if(!$r[0].Trim()-and!$r[1].Trim()-and!$r[2].Trim()){continue}; AddCust $r[0].Trim() $r[1].Trim() $r[2].Trim() "" $r[5].Trim() "" $r[4].Trim() "" "" $r[3].Trim() "成交电话列表" }
Write-Output "Phone: +$($all.Count-$c0) ($($all.Count))"

# 皮革总(成交): 0时间,1国家,2联系人,3邮箱,4电话,5公司,6产品,7星,8项目,9报价,10同行,11供应商,12备注,13等级
$c0=$all.Count; for($i=1;$i-lt$D6.Count;$i++){ $r=$D6[$i]; if($r[13].Trim()-ne"成交"){continue}; if(!$r[1].Trim()-and!$r[2].Trim()){continue}; AddCust $r[1].Trim() $r[2].Trim() $r[3].Trim() $r[4].Trim() $r[5].Trim() "" $r[6].Trim() "皮革" "皮革" $r[0].Trim() "皮革总(成交)" }
Write-Output "Leather: +$($all.Count-$c0) ($($all.Count))"

# 包装食品(成交/1): same format
$c0=$all.Count; for($i=1;$i-lt$D7.Count;$i++){ $r=$D7[$i]; $lv=$r[13].Trim(); if($lv-ne"成交"-and$lv-ne"1"){continue}; if(!$r[1].Trim()-and!$r[2].Trim()){continue}; AddCust $r[1].Trim() $r[2].Trim() $r[3].Trim() $r[4].Trim() $r[5].Trim() "" $r[6].Trim() "包装食品" "包装食品" $r[0].Trim() "包装食品(成交)" }
Write-Output "Food: +$($all.Count-$c0) ($($all.Count))"

# Dedup by email
$seen=@{}; $dedup=[System.Collections.ArrayList]::new()
foreach($c in $all){ $k=$c.Email+"|"+$c.Contact; if($c.Email-and$seen.ContainsKey($k)){continue}; if($c.Email){$seen[$k]=$true}; [void]$dedup.Add($c) }
$all=$dedup
Write-Output "After dedup: $($all.Count)"

# ========== Create output workbook ==========
$owb=$excel.Workbooks.Add()
# Remove extra sheets (keep 1)
while($owb.Sheets.Count -gt 1){ $owb.Sheets.Item($owb.Sheets.Count).Delete() }
$owb.Sheets.Item(1).Name="全部成交客户"

# ========== Helper to write headers ==========
function wh($sht,$row,$headers){
    for($c=0;$c-lt$headers.Count;$c++){
        $cell=$sht.Cells.Item($row,$c+1)
        $cell.Value2=[string]$headers[$c]
        $cell.Font.Bold=$true
        $cell.Interior.Color=0xD9E1F2
    }
}

# ========== SHEET 1: All customers (already created) ==========
$s1=$owb.Sheets.Item(1)
wh $s1 1 @("序号","国家","产品类别","行业","联系人","邮箱","电话","公司名称/地址","网址/其他","产品","来源年份","来源表")

$sorted=$all|Sort-Object{"$($_.Country)|$($_.Category)|$($_.Contact)"}
for($r=0;$r-lt$sorted.Count;$r++){
    $e=$sorted[$r]; $ri=$r+2
    $s1.Cells.Item($ri,1).Value2=[string]($r+1)
    $s1.Cells.Item($ri,2).Value2=[string]$e.Country
    $s1.Cells.Item($ri,3).Value2=[string]$e.Category
    $s1.Cells.Item($ri,4).Value2=[string]$e.Industry
    $s1.Cells.Item($ri,5).Value2=[string]$e.Contact
    $s1.Cells.Item($ri,6).Value2=[string]$e.Email
    $s1.Cells.Item($ri,7).Value2=[string]$e.Phone
    $s1.Cells.Item($ri,8).Value2=[string]$e.Company
    $s1.Cells.Item($ri,9).Value2=[string]$e.Website
    $s1.Cells.Item($ri,10).Value2=[string]$e.Product
    $s1.Cells.Item($ri,11).Value2=[string]$e.SourceYear
    $s1.Cells.Item($ri,12).Value2=[string]$e.Source
}
$s1.UsedRange.EntireColumn.AutoFit()|Out-Null
$s1.Application.ActiveWindow.SplitRow=1
$s1.Application.ActiveWindow.FreezePanes=$true
Write-Output "Sheet1 done: $($sorted.Count) rows"

# ========== SHEET 2: By Country ==========
$s2=$owb.Sheets.Add()
$s2.Name="按国家汇总"
wh $s2 1 @("序号","国家","客户数量","产品类别","客户列表","联系方式概览")

$byCtry=@{}
foreach($c in $all){ $cn=$c.Country; if(!$cn){$cn="(未知)"}; if(!$byCtry.ContainsKey($cn)){$byCtry[$cn]=[System.Collections.ArrayList]::new()}; [void]$byCtry[$cn].Add($c) }

$r2=2; $s2i=1
foreach($cn in ($byCtry.Keys|Sort-Object)){
    $items=$byCtry[$cn]
    $cats=($items|%{$_.Category}|?{$_}|Sort-Object -Unique)-join", "
    $names=($items|%{$_.Contact}|?{$_}|Sort-Object -Unique)-join"; "
    $emails=($items|%{if($_.Email){$_.Email}}|?{$_}|Select-Object -First 5)-join"; "

    $s2.Cells.Item($r2,1).Value2=[string]$s2i++
    $s2.Cells.Item($r2,2).Value2=[string]$cn
    $s2.Cells.Item($r2,3).Value2=[string]$items.Count
    $s2.Cells.Item($r2,4).Value2=[string]$cats
    $s2.Cells.Item($r2,5).Value2=[string]$names
    $s2.Cells.Item($r2,6).Value2=[string]$emails
    $r2++
}
$s2.UsedRange.EntireColumn.AutoFit()|Out-Null
Write-Output "Sheet2 done: $($r2-2) countries"

# ========== SHEET 3: By Category ==========
$s3=$owb.Sheets.Add()
$s3.Name="按产品类别汇总"
wh $s3 1 @("序号","产品类别","客户数量","涉及国家","客户列表","产品列表")

$byCat=@{}
foreach($c in $all){ $ct=$c.Category; if(!$ct){$ct="(未分类)"}; if(!$byCat.ContainsKey($ct)){$byCat[$ct]=[System.Collections.ArrayList]::new()}; [void]$byCat[$ct].Add($c) }

$r3=2; $s3i=1
foreach($ct in ($byCat.Keys|Sort-Object)){
    $items=$byCat[$ct]
    $countries=($items|%{$_.Country}|?{$_}|Sort-Object -Unique)-join", "
    $names=($items|%{$_.Contact}|?{$_}|Sort-Object -Unique|Select-Object -First 20)-join"; "
    $products=($items|%{$_.Product}|?{$_}|Sort-Object -Unique|Select-Object -First 20)-join"; "

    $s3.Cells.Item($r3,1).Value2=[string]$s3i++
    $s3.Cells.Item($r3,2).Value2=[string]$ct
    $s3.Cells.Item($r3,3).Value2=[string]$items.Count
    $s3.Cells.Item($r3,4).Value2=[string]$countries
    $s3.Cells.Item($r3,5).Value2=[string]$names
    $s3.Cells.Item($r3,6).Value2=[string]$products
    $r3++
}
$s3.UsedRange.EntireColumn.AutoFit()|Out-Null
Write-Output "Sheet3 done: $($r3-2) categories"

# ========== SHEET 4: Country-Category Detail ==========
$s4=$owb.Sheets.Add()
$s4.Name="按国家-产品明细"
wh $s4 1 @("序号","国家","产品类别","联系人","邮箱","电话","公司名称","产品","行业","来源表")

$sorted4=$all|Sort-Object{"$($_.Country)|$($_.Category)|$($_.Contact)"}
for($r=0;$r-lt$sorted4.Count;$r++){
    $e=$sorted4[$r]; $ri=$r+2
    $s4.Cells.Item($ri,1).Value2=[string]($r+1)
    $s4.Cells.Item($ri,2).Value2=[string]$e.Country
    $s4.Cells.Item($ri,3).Value2=[string]$e.Category
    $s4.Cells.Item($ri,4).Value2=[string]$e.Contact
    $s4.Cells.Item($ri,5).Value2=[string]$e.Email
    $s4.Cells.Item($ri,6).Value2=[string]$e.Phone
    $s4.Cells.Item($ri,7).Value2=[string]$e.Company
    $s4.Cells.Item($ri,8).Value2=[string]$e.Product
    $s4.Cells.Item($ri,9).Value2=[string]$e.Industry
    $s4.Cells.Item($ri,10).Value2=[string]$e.Source
}
$s4.UsedRange.EntireColumn.AutoFit()|Out-Null
Write-Output "Sheet4 done: $($sorted4.Count) rows"

# ========== SHEET 5: Statistics ==========
$s5=$owb.Sheets.Add()
$s5.Name="数据统计"

$tc=($all|%{$_.Country}|?{$_}|Sort-Object -Unique).Count
$tcat=($all|%{$_.Category}|?{$_}|Sort-Object -Unique).Count
$twe=($all|?{$_.Email}).Count
$twp=($all|?{$_.Phone}).Count

$s5.Cells.Item(1,1).Value2=[string]"统计项目"
$s5.Cells.Item(1,2).Value2=[string]"数值"
$s5.Cells.Item(1,1).Font.Bold=$true
$s5.Cells.Item(1,2).Font.Bold=$true

$s5.Cells.Item(2,1).Value2=[string]"成交客户总数"
$s5.Cells.Item(2,2).Value2=[string]$all.Count
$s5.Cells.Item(3,1).Value2=[string]"涉及国家数"
$s5.Cells.Item(3,2).Value2=[string]$tc
$s5.Cells.Item(4,1).Value2=[string]"产品类别数"
$s5.Cells.Item(4,2).Value2=[string]$tcat
$s5.Cells.Item(5,1).Value2=[string]"有邮箱客户数"
$s5.Cells.Item(5,2).Value2=[string]$twe
$s5.Cells.Item(6,1).Value2=[string]"有电话客户数"
$s5.Cells.Item(6,2).Value2=[string]$twp

$r5=8
$s5.Cells.Item($r5,1).Value2=[string]"国家分布"
$s5.Cells.Item($r5,1).Font.Bold=$true
$s5.Cells.Item($r5,2).Value2=[string]"客户数"
$s5.Cells.Item($r5,2).Font.Bold=$true
$r5++

$d1=$all|Group-Object{$_.Country}|Sort-Object Count -Descending
foreach($cd in $d1){ $nm=$cd.Name; if(!$nm){$nm="(未知)"}
    $s5.Cells.Item($r5,1).Value2=[string]$nm
    $s5.Cells.Item($r5,2).Value2=[string]$cd.Count
    $r5++
}

$r5++
$s5.Cells.Item($r5,1).Value2=[string]"产品类别分布"
$s5.Cells.Item($r5,1).Font.Bold=$true
$s5.Cells.Item($r5,2).Value2=[string]"客户数"
$s5.Cells.Item($r5,2).Font.Bold=$true
$r5++

$d2=$all|Group-Object{$_.Category}|Sort-Object Count -Descending
foreach($cd in $d2){ $nm=$cd.Name; if(!$nm){$nm="(未分类)"}
    $s5.Cells.Item($r5,1).Value2=[string]$nm
    $s5.Cells.Item($r5,2).Value2=[string]$cd.Count
    $r5++
}
$s5.UsedRange.EntireColumn.AutoFit()|Out-Null
Write-Output "Sheet5 done"

# ========== Save ==========
$outPath="D:\project\data-processing\成交客户整理_按国家产品分类.xlsx"
if(Test-Path $outPath){Remove-Item $outPath -Force}
$owb.SaveAs($outPath,51)
$owb.Close($false)
$workbook.Close($false)
$excel.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)|Out-Null

Write-Output "`n============================================"
Write-Output "DONE! $outPath"
Write-Output "Total customers: $($all.Count)"
Write-Output "Countries: $tc | Categories: $tcat"
Write-Output "============================================"
