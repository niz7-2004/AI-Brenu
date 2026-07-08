# ============================================
# Final Fixed Data Processing Script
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
Write-Output "Done."

# ========== Country map (expanded) ==========
$cmap = @{
    "俄罗斯"="俄罗斯";"俄国"="俄罗斯";"俄罗斯联邦"="俄罗斯"
    "美国"="美国";"USA"="美国";"United States"="美国";"United States of America"="美国"
    "阿联酋"="阿联酋";"UAE"="阿联酋";"阿拉伯联合酋长国"="阿联酋"
    "印度"="印度";"印度尼西亚"="印尼"
    "越南"="越南";"越南老客户"="越南"
    "印尼"="印尼"
    "韩国"="韩国";"韩国/阿里"="韩国";"South Korea"="韩国";"Korea"="韩国"
    "日本"="日本";"日本老客户"="日本"
    "墨西哥"="墨西哥";"墨西哥老客户"="墨西哥";"墨西哥蒙特雷"="墨西哥"
    "埃及"="埃及";"埃及/独立"="埃及"
    "荷兰"="荷兰";"荷兰/ali"="荷兰";"Netherlands"="荷兰"
    "秘鲁"="秘鲁";"秘鲁/阿里"="秘鲁"
    "英国"="英国";"UK"="英国";"United Kingdom"="英国"
    "德国"="德国";"Germany"="德国"
    "法国"="法国";"France"="法国"
    "意大利"="意大利";"Italy"="意大利"
    "西班牙"="西班牙";"Spain"="西班牙"
    "巴西"="巴西";"Brazil"="巴西"
    "土耳其"="土耳其";"Turkey"="土耳其"
    "巴基斯坦"="巴基斯坦";"Pakistan"="巴基斯坦"
    "孟加拉"="孟加拉";"孟加拉国"="孟加拉";"Bangladesh"="孟加拉"
    "泰国"="泰国";"Thailand"="泰国"
    "马来西亚"="马来西亚";"Malaysia"="马来西亚"
    "菲律宾"="菲律宾";"Philippines"="菲律宾"
    "澳大利亚"="澳大利亚";"Australia"="澳大利亚"
    "加拿大"="加拿大";"Canada"="加拿大"
    "波兰"="波兰";"Poland"="波兰"
    "葡萄牙"="葡萄牙";"Portugal"="葡萄牙"
    "以色列"="以色列";"Israel"="以色列"
    "伊朗"="伊朗";"Iran"="伊朗"
    "伊拉克"="伊拉克";"Iraq"="伊拉克"
    "沙特"="沙特";"沙特阿拉伯"="沙特";"Saudi Arabia"="沙特"
    "南非"="南非";"South Africa"="南非"
    "肯尼亚"="肯尼亚";"Kenya"="肯尼亚"
    "阿根廷"="阿根廷";"Argentina"="阿根廷"
    "哥伦比亚"="哥伦比亚";"Colombia"="哥伦比亚"
    "智利"="智利";"Chile"="智利"
    "新西兰"="新西兰";"New Zealand"="新西兰"
    "匈牙利"="匈牙利";"Hungary"="匈牙利"
    "乌克兰"="乌克兰";"Ukraine"="乌克兰"
    "罗马尼亚"="罗马尼亚";"Romania"="罗马尼亚"
    "保加利亚"="保加利亚";"Bulgaria"="保加利亚"
    "立陶宛"="立陶宛";"Lithuania"="立陶宛"
    "芬兰"="芬兰";"Finland"="芬兰"
    "瑞典"="瑞典";"Sweden"="瑞典"
    "黎巴嫩"="黎巴嫩";"Lebanon"="黎巴嫩"
    "缅甸"="缅甸";"Myanmar"="缅甸"
    "蒙古"="蒙古";"Mongolia"="蒙古"
    "乌兹别克斯坦"="乌兹别克斯坦";"Uzbekistan"="乌兹别克斯坦"
    "哈萨克斯坦"="哈萨克斯坦";"Kazakhstan"="哈萨克斯坦"
    "洪都拉斯"="洪都拉斯";"Honduras"="洪都拉斯"
    "危地马拉"="危地马拉";"Guatemala"="危地马拉"
    "津巴布韦"="津巴布韦";"Zimbabwe"="津巴布韦"
    "摩洛哥"="摩洛哥";"Morocco"="摩洛哥"
    "阿富汗"="阿富汗"
    "马达加斯加"="马达加斯加"
    "埃塞俄比亚"="埃塞俄比亚";"埃塞"="埃塞俄比亚"
    "布隆迪"="布隆迪";"刚果"="刚果";"马拉维"="马拉维";"索马里"="索马里"
    "苏丹"="苏丹";"纳米比亚"="纳米比亚";"特立尼达和多巴哥"="特立尼达和多巴哥"
    "马尔代夫"="马尔代夫";"塔吉克斯坦"="塔吉克斯坦";"萨尔瓦多"="萨尔瓦多"
    "台湾"="台湾";"香港"="香港";"冰岛"="冰岛"
    "尼日利亚"="尼日利亚";"加纳"="加纳";"坦桑尼亚"="坦桑尼亚";"阿尔及利亚"="阿尔及利亚"
    "巴林"="巴林";"卡塔尔"="卡塔尔";"科威特"="科威特";"阿曼"="阿曼";"约旦"="约旦"
    "格鲁吉亚"="格鲁吉亚";"亚美尼亚"="亚美尼亚";"阿塞拜疆"="阿塞拜疆"
    "塞尔维亚"="塞尔维亚";"克罗地亚"="克罗地亚";"斯洛文尼亚"="斯洛文尼亚";"斯洛伐克"="斯洛伐克"
    "捷克"="捷克";"奥地利"="奥地利";"瑞士"="瑞士";"挪威"="挪威";"丹麦"="丹麦";"爱尔兰"="爱尔兰"
    "希腊"="希腊";"塞浦路斯"="塞浦路斯";"巴拿马"="巴拿马"
    "多米尼加"="多米尼加";"哥斯达黎加"="哥斯达黎加";"波多黎各"="波多黎各"
    "厄瓜多尔"="厄瓜多尔";"玻利维亚"="玻利维亚";"乌拉圭"="乌拉圭";"巴拉圭"="巴拉圭"
    "委内瑞拉"="委内瑞拉";"柬埔寨"="柬埔寨";"老挝"="老挝";"尼泊尔"="尼泊尔"
    "斯里兰卡"="斯里兰卡";"毛里求斯"="毛里求斯";"突尼斯"="突尼斯"
    "科特迪瓦"="科特迪瓦";"利比亚"="利比亚";"新加坡"="新加坡";"斐济"="斐济"
    "白俄罗斯"="白俄罗斯";"比利时"="比利时"
}

# Email domain -> country inference
$emailCountry = @{
    ".mu" = "毛里求斯"; ".hu" = "匈牙利"; ".ru" = "俄罗斯"
    ".br" = "巴西"; ".mx" = "墨西哥"; ".tr" = "土耳其"
    ".za" = "南非"; ".eg" = "埃及"; ".ng" = "尼日利亚"
    ".ke" = "肯尼亚"; ".ma" = "摩洛哥"; ".tn" = "突尼斯"
    ".dz" = "阿尔及利亚"; ".gh" = "加纳"; ".tz" = "坦桑尼亚"
    ".ar" = "阿根廷"; ".cl" = "智利"; ".co" = "哥伦比亚"
    ".pe" = "秘鲁"; ".uy" = "乌拉圭"; ".ec" = "厄瓜多尔"
    ".vn" = "越南"; ".th" = "泰国"; ".my" = "马来西亚"
    ".ph" = "菲律宾"; ".id" = "印尼"; ".sg" = "新加坡"
    ".in" = "印度"; ".pk" = "巴基斯坦"; ".bd" = "孟加拉"
    ".lk" = "斯里兰卡"; ".np" = "尼泊尔"; ".mm" = "缅甸"
    ".mn" = "蒙古"; ".kz" = "哈萨克斯坦"; ".uz" = "乌兹别克斯坦"
    ".jp" = "日本"; ".kr" = "韩国"; ".tw" = "台湾"; ".hk" = "香港"
    ".au" = "澳大利亚"; ".nz" = "新西兰"
    ".uk" = "英国"; ".de" = "德国"; ".fr" = "法国"; ".it" = "意大利"
    ".es" = "西班牙"; ".pt" = "葡萄牙"; ".nl" = "荷兰"; ".be" = "比利时"
    ".pl" = "波兰"; ".lt" = "立陶宛"; ".fi" = "芬兰"; ".se" = "瑞典"
    ".no" = "挪威"; ".dk" = "丹麦"; ".ie" = "爱尔兰"; ".at" = "奥地利"
    ".ch" = "瑞士"; ".cz" = "捷克"; ".sk" = "斯洛伐克"
    ".ro" = "罗马尼亚"; ".bg" = "保加利亚"; ".gr" = "希腊"
    ".ua" = "乌克兰"; ".il" = "以色列"; ".sa" = "沙特"; ".ae" = "阿联酋"
    ".ir" = "伊朗"; ".iq" = "伊拉克"; ".lb" = "黎巴嫩"; ".jo" = "约旦"
    ".ca" = "加拿大"; ".com.br" = "巴西"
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
    if ($m.Success) { return $m.Value.Trim().TrimEnd(';').TrimEnd(',').TrimEnd('.') }
    return ""
}

# Infer country from email domain
function InferCountry($email) {
    if (-not $email) { return "" }
    $email = $email.Trim().ToLower()
    foreach ($suffix in $emailCountry.Keys | Sort-Object { $_.Length } -Descending) {
        if ($email.EndsWith($suffix)) { return $emailCountry[$suffix] }
    }
    return ""
}

# Categorize product by name
function CategorizeProduct($prod) {
    if (-not $prod) { return "", "" }

    # Machinery keywords (皮机)
    $machKW = @("机", "鼓", "涂", "挂晾", "喷浆", "挤水", "伸展", "真空", "拉软",
                 "绷板", "去肉", "压花", "磨革", "辊", "剪毛", "熨光", "削匀",
                 "线", "裁", "干燥", "绷", "转古", "剖层", "片皮", "烫", "印",
                 "震荡", "拉", "MACHINE", "machine", "TOGGLING", "ROLLER",
                 "COATING", "CUTTING", "SHAVING", "SPLITTING", "BUFFING",
                 "SAMMYING", "STAKING", "DRYING", "PRESS", "EMBOSSING",
                 "SHEARING", "IRONING", "FLESHING", "TANNING", "DRUM",
                 "MEASURING", "SPRAYING", "FINISHING", "CONVEYOR")

    # Supplies/parts keywords (辅料)
    $supplyKW = @("花板", "夹子", "膜", "刀", "带刀", "片皮刀", "烫印膜",
                   "配件", "化工", "染料", "涂饰", "加脂剂", "鞣剂",
                   "BLADE", "KNIFE", "PLATE", "FOIL", "FILM", "CHEMICAL")

    # Food machinery (食品机械/灌装机/包装机)
    $foodKW = @("灌装", "包装", "封口", "贴标", "吹膜", "制袋", "充填",
                 "灌", "FILLING", "PACKAGING", "FILLER", "CAPPING",
                 "LABELING", "BOTTLING", "SEALING", "WRAPPING", "BAG")

    $prodLower = $prod.ToLower()

    $hasMach = $false; $hasSupply = $false; $hasFood = $false
    foreach ($kw in $machKW) { if ($prodLower.Contains($kw.ToLower())) { $hasMach = $true; break } }
    foreach ($kw in $supplyKW) { if ($prodLower.Contains($kw.ToLower())) { $hasSupply = $true; break } }
    foreach ($kw in $foodKW) { if ($prodLower.Contains($kw.ToLower())) { $hasFood = $true; break } }

    if ($hasFood) { return "食品机械", "包装食品" }
    if ($hasSupply -and -not $hasMach) { return "辅料", "皮革" }
    if ($hasMach) { return "皮机", "皮革" }

    return "", ""
}

# ========== Build customer list ==========
$all = [System.Collections.ArrayList]::new()

function AddCust($co, $cn, $em, $ph, $cp, $url, $prod, $cat, $ind, $yr, $src) {
    $co = cc $co
    # Try infer country from email if empty
    if (-not $co -and $em) { $co = InferCountry $em }

    if (-not $em) { $em = xe $cp }
    if (-not $em) { $em = xe $url }
    if (-not $co -and -not $cn -and -not $em) { return }

    # Auto-categorize if empty
    if (-not $cat -or -not $ind) {
        $autoCat, $autoInd = CategorizeProduct $prod
        if (-not $cat) { $cat = $autoCat }
        if (-not $ind) { $ind = $autoInd }
    }

    $o = New-Object PSObject -Property @{
        Country=[string]$co; Contact=[string]$cn; Email=[string]$em; Phone=[string]$ph
        Company=[string]$cp; Website=[string]$url; Product=[string]$prod
        Category=[string]$cat; Industry=[string]$ind; SourceYear=[string]$yr; Source=[string]$src
    }
    [void]$all.Add($o)
}

# ====== 20-22年 (FIXED: product is col 8 [index 7], not col 7 [index 6]) ======
# Cols: 0国家,1联系人,2邮箱,3电话,4企业名称,5网址,6地址,7产品,8次数,9金额USD,10RMB,11采购额,12利润,13利润率
for ($i=1;$i-lt$D1.Count;$i++){
    $r=$D1[$i]; if(!$r[0].Trim()){continue}
    # Combine address (col6) with company name, keep website (col5) separate
    $addr = $r[6].Trim()
    $wurl = $r[5].Trim()
    $company = $r[4].Trim()
    if ($addr) { $company = "$company, $addr" }
    AddCust $r[0].Trim() $r[1].Trim() $r[2].Trim() $r[3].Trim() $company $wurl $r[7].Trim() "" "" "20-22" "20-22年成交客户列表"
}
Write-Output "20-22: $($all.Count)"

# ====== 23年 ======
$c0=$all.Count
for($i=1;$i-lt$D2.Count;$i++){
    $r=$D2[$i]; $n=$r[3].Trim(); if(!$n){$n=$r[0].Trim()}
    if(!$r[4].Trim()-and!$n-and!$r[5].Trim()){continue}
    $ei = xe $r[5].Trim()
    AddCust $r[4].Trim() $n $ei "" $r[5].Trim() "" $r[6].Trim() $r[7].Trim() $r[8].Trim() "2023" "23年成交列表"
}
Write-Output "23: +$($all.Count-$c0) ($($all.Count))"

# ====== 2024年 ======
$c0=$all.Count
for($i=1;$i-lt$D3.Count;$i++){
    $r=$D3[$i]; $n=$r[3].Trim(); if(!$n){$n=$r[0].Trim()}
    if(!$r[4].Trim()-and!$n-and!$r[5].Trim()-and!$r[6].Trim()){continue}
    $ei = xe $r[5].Trim()
    AddCust $r[4].Trim() $n $ei "" $r[5].Trim() "" $r[6].Trim() $r[7].Trim() $r[8].Trim() "2024" "2024年成交列表"
}
Write-Output "2024: +$($all.Count-$c0) ($($all.Count))"

# ====== 2025年 ======
$c0=$all.Count
for($i=1;$i-lt$D4.Count;$i++){
    $r=$D4[$i]; $n=$r[3].Trim(); if(!$n){$n=$r[0].Trim()}
    if(!$r[4].Trim()-and!$n-and!$r[5].Trim()-and!$r[6].Trim()){continue}
    $ei = xe $r[5].Trim()
    AddCust $r[4].Trim() $n $ei "" $r[5].Trim() "" $r[6].Trim() $r[7].Trim() $r[8].Trim() "2025" "2025成交列表"
}
Write-Output "2025: +$($all.Count-$c0) ($($all.Count))"

# ====== 成交电话列表 ======
# Cols: 0国家,1联系人,2邮箱,3年份,4产品,5公司,6备注
$c0=$all.Count
for($i=1;$i-lt$D5.Count;$i++){
    $r=$D5[$i]
    if(!$r[0].Trim()-and!$r[1].Trim()-and!$r[2].Trim()){continue}
    AddCust $r[0].Trim() $r[1].Trim() $r[2].Trim() "" $r[5].Trim() "" $r[4].Trim() "" "" $r[3].Trim() "成交电话列表"
}
Write-Output "Phone: +$($all.Count-$c0) ($($all.Count))"

# ====== 皮革总 (等级=成交) ======
# Cols: 0时间,1国家,2联系人,3邮箱,4电话,5公司,6产品,7星,8项目,9报价,10同行,11供应商,12备注,13等级
$c0=$all.Count
for($i=1;$i-lt$D6.Count;$i++){
    $r=$D6[$i]
    if($r[13].Trim()-ne"成交"){continue}
    if(!$r[1].Trim()-and!$r[2].Trim()){continue}
    AddCust $r[1].Trim() $r[2].Trim() $r[3].Trim() $r[4].Trim() $r[5].Trim() "" $r[6].Trim() "皮革" "皮革" $r[0].Trim() "皮革总(成交)"
}
Write-Output "Leather: +$($all.Count-$c0) ($($all.Count))"

# ====== 包装食品 (等级=成交 or 1) ======
$c0=$all.Count
for($i=1;$i-lt$D7.Count;$i++){
    $r=$D7[$i]; $lv=$r[13].Trim()
    if($lv-ne"成交"-and$lv-ne"1"){continue}
    if(!$r[1].Trim()-and!$r[2].Trim()){continue}
    AddCust $r[1].Trim() $r[2].Trim() $r[3].Trim() $r[4].Trim() $r[5].Trim() "" $r[6].Trim() "包装食品" "包装食品" $r[0].Trim() "包装食品(成交)"
}
Write-Output "Food: +$($all.Count-$c0) ($($all.Count))"

# ========== Dedup (keep first occurrence, merge info) ==========
Write-Output "`nBefore dedup: $($all.Count)"
# Dedup by email, keeping the entry with more info
$byEmail = @{}
foreach ($c in $all) {
    $em = $c.Email
    if ($em) {
        if ($byEmail.ContainsKey($em)) {
            # Merge: keep the entry with more non-empty fields
            $existing = $byEmail[$em]
            # If existing has no country but new one does, update
            if (-not $existing.Country -and $c.Country) { $existing.Country = $c.Country }
            if (-not $existing.Category -and $c.Category) { $existing.Category = $c.Category }
            if (-not $existing.Product -and $c.Product) { $existing.Product = $c.Product }
            if (-not $existing.Phone -and $c.Phone) { $existing.Phone = $c.Phone }
            # Keep the more detailed source
            if ($c.Source -ne "成交电话列表") { $existing.Source = $c.Source; $existing.SourceYear = $c.SourceYear }
        } else {
            $byEmail[$em] = $c
        }
    } else {
        $byEmail[$c.Contact + "|" + $c.Country + "|" + ($all.IndexOf($c))] = $c
    }
}

$dedup = [System.Collections.ArrayList]::new()
foreach ($k in $byEmail.Keys) { [void]$dedup.Add($byEmail[$k]) }
$all = $dedup
Write-Output "After dedup: $($all.Count)"

# ========== Create output: Two focused tables ==========
Write-Output "`nCreating output..."
$owb = $excel.Workbooks.Add()
while ($owb.Sheets.Count -gt 1) { $owb.Sheets.Item($owb.Sheets.Count).Delete() }
$owb.Sheets.Item(1).Name = "按国家"

function wh($sht, $row, $headers) {
    for ($c = 0; $c -lt $headers.Count; $c++) {
        $cell = $sht.Cells.Item($row, $c + 1)
        $cell.Value2 = [string]$headers[$c]
        $cell.Font.Bold = $true
        $cell.Interior.Color = 0xD9E1F2
    }
}

# Pre-compute country/category counts for the "小计" column
$countryCounts = @{}
$catCounts = @{}
foreach ($c in $all) {
    $cn = $c.Country; if (!$cn) { $cn = "(未知)" }
    $ct = $c.Category; if (!$ct) { $ct = "(未分类)" }
    if (!$countryCounts.ContainsKey($cn)) { $countryCounts[$cn] = 0 }; $countryCounts[$cn]++
    if (!$catCounts.ContainsKey($ct)) { $catCounts[$ct] = 0 }; $catCounts[$ct]++
}

# ==== Sheet 1: 按国家（逐客户明细，按国家分组排序）====
$s1 = $owb.Sheets.Item(1)
wh $s1 1 @("序号","国家","该国客户数","联系人","邮箱","电话","公司名称","成交产品","产品类别","行业","来源年份","来源表")

$sorted1 = $all | Sort-Object { "$($_.Country)|$($_.Category)|$($_.Contact)" }
for ($r = 0; $r -lt $sorted1.Count; $r++) {
    $e = $sorted1[$r]; $ri = $r + 2
    $cn = $e.Country; if (!$cn) { $cn = "(未知)" }
    $s1.Cells.Item($ri, 1).Value2  = [string]($r + 1)
    $s1.Cells.Item($ri, 2).Value2  = [string]$cn
    $s1.Cells.Item($ri, 3).Value2  = [string]$countryCounts[$cn]
    $s1.Cells.Item($ri, 4).Value2  = [string]$e.Contact
    $s1.Cells.Item($ri, 5).Value2  = [string]$e.Email
    $s1.Cells.Item($ri, 6).Value2  = [string]$e.Phone
    $s1.Cells.Item($ri, 7).Value2  = [string]$e.Company
    $s1.Cells.Item($ri, 8).Value2  = [string]$e.Product
    $s1.Cells.Item($ri, 9).Value2  = [string]$e.Category
    $s1.Cells.Item($ri, 10).Value2 = [string]$e.Industry
    $s1.Cells.Item($ri, 11).Value2 = [string]$e.SourceYear
    $s1.Cells.Item($ri, 12).Value2 = [string]$e.Source
}
$s1.UsedRange.EntireColumn.AutoFit() | Out-Null
$s1.Application.ActiveWindow.SplitRow = 1
$s1.Application.ActiveWindow.FreezePanes = $true
Write-Output "Sheet '按国家': $($sorted1.Count) rows"

# ==== Sheet 2: 按产品类别（逐客户明细，按产品类别分组排序）====
$s2 = $owb.Sheets.Add(); $s2.Name = "按产品类别"
wh $s2 1 @("序号","产品类别","该类客户数","国家","联系人","邮箱","电话","公司名称","成交产品","行业","来源年份","来源表")

$sorted2 = $all | Sort-Object { "$($_.Category)|$($_.Country)|$($_.Contact)" }
for ($r = 0; $r -lt $sorted2.Count; $r++) {
    $e = $sorted2[$r]; $ri = $r + 2
    $ct = $e.Category; if (!$ct) { $ct = "(未分类)" }
    $s2.Cells.Item($ri, 1).Value2  = [string]($r + 1)
    $s2.Cells.Item($ri, 2).Value2  = [string]$ct
    $s2.Cells.Item($ri, 3).Value2  = [string]$catCounts[$ct]
    $s2.Cells.Item($ri, 4).Value2  = [string]$e.Country
    $s2.Cells.Item($ri, 5).Value2  = [string]$e.Contact
    $s2.Cells.Item($ri, 6).Value2  = [string]$e.Email
    $s2.Cells.Item($ri, 7).Value2  = [string]$e.Phone
    $s2.Cells.Item($ri, 8).Value2  = [string]$e.Company
    $s2.Cells.Item($ri, 9).Value2  = [string]$e.Product
    $s2.Cells.Item($ri, 10).Value2 = [string]$e.Industry
    $s2.Cells.Item($ri, 11).Value2 = [string]$e.SourceYear
    $s2.Cells.Item($ri, 12).Value2 = [string]$e.Source
}
$s2.UsedRange.EntireColumn.AutoFit() | Out-Null
$s2.Application.ActiveWindow.SplitRow = 1
$s2.Application.ActiveWindow.FreezePanes = $true
Write-Output "Sheet '按产品类别': $($sorted2.Count) rows"

# ========== Stats summary ==========
$tc = ($all | % { $_.Country } | ? { $_ } | Sort-Object -Unique).Count
$tcat = ($all | % { $_.Category } | ? { $_ } | Sort-Object -Unique).Count
$twe = ($all | ? { $_.Email }).Count
$twp = ($all | ? { $_.Phone }).Count

# ========== Save ==========
$outPath = "D:\project\data-processing\成交客户整理_按国家产品分类.xlsx"
if (Test-Path $outPath) { Remove-Item $outPath -Force }
$owb.SaveAs($outPath, 51)
$owb.Close($false)
$workbook.Close($false)
$excel.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null

Write-Output "`n============================================"
Write-Output "DONE! $outPath"
Write-Output "Sheet1 '按国家': $($sorted1.Count) rows, $tc countries"
Write-Output "Sheet2 '按产品类别': $($sorted2.Count) rows, $tcat categories"
Write-Output "Total: $($all.Count) | With email: $twe | With phone: $twp"
Write-Output "============================================"
