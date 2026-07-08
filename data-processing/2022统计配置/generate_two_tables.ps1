# ============================================
# Generate two summary tables from 2022配置统计表.xlsx
# Output:
#   1. 按国家分类汇总表.xlsx
#   2. 按产品大类分类汇总表.xlsx (3 sheets: 皮革机械/包装机械/食品机械)
# ============================================
$ErrorActionPreference = "Stop"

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

Write-Output "Reading sheets..."
$D1 = Read-Sheet "20-22年成交客户列表"
$D2 = Read-Sheet "23年成交列表"
$D3 = Read-Sheet "2024年成交列表"
$D4 = Read-Sheet "2025成交列表"
$D5 = Read-Sheet "成交电话列表"
$D6 = Read-Sheet "皮革总"
$D7 = Read-Sheet "包装食品"
Write-Output "Done.`n"

# ========== Country map ==========
$cmap = @{
    "俄罗斯"="俄罗斯";"俄国"="俄罗斯";"俄罗斯联邦"="俄罗斯"
    "美国"="美国";"USA"="美国";"United States"="美国"
    "阿联酋"="阿联酋";"UAE"="阿联酋"
    "印度"="印度";"印度尼西亚"="印尼";"印尼"="印尼"
    "越南"="越南";"越南老客户"="越南"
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
    "伊朗"="伊朗";"Iran"="伊朗";"伊拉克"="伊拉克";"Iraq"="伊拉克"
    "沙特"="沙特";"沙特阿拉伯"="沙特";"Saudi Arabia"="沙特"
    "南非"="南非";"South Africa"="南非"
    "肯尼亚"="肯尼亚";"Kenya"="肯尼亚"
    "阿根廷"="阿根廷";"Argentina"="阿根廷"
    "哥伦比亚"="哥伦比亚";"Colombia"="哥伦比亚";"智利"="智利";"Chile"="智利"
    "新西兰"="新西兰";"New Zealand"="新西兰"
    "匈牙利"="匈牙利";"Hungary"="匈牙利"
    "乌克兰"="乌克兰";"Ukraine"="乌克兰"
    "罗马尼亚"="罗马尼亚";"Romania"="罗马尼亚"
    "保加利亚"="保加利亚";"Bulgaria"="保加利亚"
    "立陶宛"="立陶宛";"Lithuania"="立陶宛"
    "芬兰"="芬兰";"Finland"="芬兰"
    "瑞典"="瑞典";"Sweden"="瑞典"
    "黎巴嫩"="黎巴嫩";"Lebanon"="黎巴嫩"
    "缅甸"="缅甸";"Myanmar"="缅甸";"蒙古"="蒙古";"Mongolia"="蒙古"
    "乌兹别克斯坦"="乌兹别克斯坦";"Uzbekistan"="乌兹别克斯坦"
    "哈萨克斯坦"="哈萨克斯坦";"Kazakhstan"="哈萨克斯坦"
    "洪都拉斯"="洪都拉斯";"Honduras"="洪都拉斯"
    "危地马拉"="危地马拉";"Guatemala"="危地马拉"
    "津巴布韦"="津巴布韦";"Zimbabwe"="津巴布韦"
    "摩洛哥"="摩洛哥";"Morocco"="摩洛哥"
    "阿富汗"="阿富汗";"马达加斯加"="马达加斯加"
    "埃塞俄比亚"="埃塞俄比亚";"埃塞"="埃塞俄比亚"
    "尼日利亚"="尼日利亚";"加纳"="加纳";"坦桑尼亚"="坦桑尼亚";"阿尔及利亚"="阿尔及利亚"
    "巴林"="巴林";"卡塔尔"="卡塔尔";"科威特"="科威特";"阿曼"="阿曼";"约旦"="约旦"
    "台湾"="台湾";"香港"="香港";"冰岛"="冰岛"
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
    "布隆迪"="布隆迪";"刚果"="刚果";"马拉维"="马拉维";"索马里"="索马里"
    "苏丹"="苏丹";"纳米比亚"="纳米比亚";"特立尼达和多巴哥"="特立尼达和多巴哥"
    "马尔代夫"="马尔代夫";"塔吉克斯坦"="塔吉克斯坦";"萨尔瓦多"="萨尔瓦多"
}

$emailCountry = @{
    ".mu"="毛里求斯";".hu"="匈牙利";".ru"="俄罗斯";".br"="巴西";".mx"="墨西哥";".tr"="土耳其"
    ".za"="南非";".eg"="埃及";".ng"="尼日利亚";".ke"="肯尼亚";".ma"="摩洛哥";".tn"="突尼斯"
    ".dz"="阿尔及利亚";".gh"="加纳";".tz"="坦桑尼亚";".ar"="阿根廷";".cl"="智利";".co"="哥伦比亚"
    ".pe"="秘鲁";".uy"="乌拉圭";".ec"="厄瓜多尔";".vn"="越南";".th"="泰国";".my"="马来西亚"
    ".ph"="菲律宾";".id"="印尼";".sg"="新加坡";".in"="印度";".pk"="巴基斯坦";".bd"="孟加拉"
    ".lk"="斯里兰卡";".np"="尼泊尔";".mm"="缅甸";".mn"="蒙古";".kz"="哈萨克斯坦";".uz"="乌兹别克斯坦"
    ".jp"="日本";".kr"="韩国";".tw"="台湾";".hk"="香港";".au"="澳大利亚";".nz"="新西兰"
    ".uk"="英国";".de"="德国";".fr"="法国";".it"="意大利";".es"="西班牙";".pt"="葡萄牙"
    ".nl"="荷兰";".be"="比利时";".pl"="波兰";".lt"="立陶宛";".fi"="芬兰";".se"="瑞典"
    ".no"="挪威";".dk"="丹麦";".ie"="爱尔兰";".at"="奥地利";".ch"="瑞士";".cz"="捷克";".sk"="斯洛伐克"
    ".ro"="罗马尼亚";".bg"="保加利亚";".gr"="希腊";".ua"="乌克兰";".il"="以色列"
    ".sa"="沙特";".ae"="阿联酋";".ir"="伊朗";".iq"="伊拉克";".lb"="黎巴嫩";".jo"="约旦"
    ".ca"="加拿大";".com.br"="巴西"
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

function InferCountry($email) {
    if (-not $email) { return "" }
    $email = $email.Trim().ToLower()
    foreach ($suffix in $emailCountry.Keys | Sort-Object { $_.Length } -Descending) {
        if ($email.EndsWith($suffix)) { return $emailCountry[$suffix] }
    }
    return ""
}

# ========== Product → 大类 mapping ==========
# Priority: STRONG leather indicators first (皮/革/花板/转鼓...), then food, then packaging
function GetMajorCategory($prod, $cat, $ind, $srcSheet) {
    if (-not $prod) { $prod = "" }
    $p = $prod.ToLower()

    # ---- STRONG leather indicators (unambiguous, check FIRST) ----
    $strongLeather = @(
        "花板","夹子","转鼓","转古","削匀","磨革","片皮","去肉","挤水",
        "绷板","喷浆","挂晾","剪毛","熨光","拉软","毛毡","梳毛","量革",
        "灰皮","蓝皮","皮样","皮机","皮厂","毛皮","皮革","leather","tannery",
        "转移膜","烫印膜","拉软布","不锈钢鼓","不锈钢古","八角鼓","划槽",
        "堆皮","滤毛","甩软","手喷","toggling","fleshing","sammying",
        "shaving","splitting","buffing","embossing","shearing","ironing",
        "staking","tanning"
    )
    foreach ($kw in $strongLeather) { if ($p.Contains($kw.ToLower())) { return "皮革机械" } }

    # ---- STRONG food PROCESSING indicators ----
    $strongFood = @(
        "冰淇淋","冰淇凌","制冰","雪糕","冰棍","冰棒",
        "灌肠","绞肉","斩拌","肉丸","鱼丸",
        "和面","揉面","压面","醒发","打蛋","打饼",
        "面包","饼干","糕点","月饼","蛋糕","馒头","包子","饺子","烧卖",
        "烤箱","烤炉","烘培","烘焙","烧烤","蒸箱","蒸笼","炸锅",
        "切菜","切丁","切丝","切肉","剁肉",
        "磨浆","磨粉","打浆","碾米","砻谷",
        "豆浆","豆腐","豆制品",
        "榨汁","果酱","果脯","蜜饯",
        "糖果","巧克力","爆米花","薯片","薯条",
        "奶酪","奶粉","奶油","酸奶",
        "屠宰","禽类","蛋品",
        "茶叶","制茶","炒茶","咖啡",
        "膨化","速冻","冷冻","冷藏",
        "ice cream","icecream","ice maker","sausage","bakery","dough",
        "chocolate","candy","noodle","bread","cake","biscuit",
        "dairy","milk","cheese","yogurt","butter"
    )
    foreach ($kw in $strongFood) { if ($p.Contains($kw.ToLower())) { return "食品机械" } }

    # ---- STRONG packaging indicators (灌装机/封口机/打包机...) ----
    $strongPack = @(
        "灌装","封口","贴标","打包","缠绕","封箱","捆扎","收缩",
        "吹膜","制袋","充填","套标","喷码","码垛","开箱","装箱",
        "真空包装","包装机","包装膜","分装机",
        "filling","packaging","filler","capping","labeling","bottling",
        "sealing","wrapping","stretch","shrink","pallet","carton"
    )
    foreach ($kw in $strongPack) { if ($p.Contains($kw.ToLower())) { return "包装机械" } }

    # ---- Source sheet hints ----
    if ($srcSheet -eq "包装食品(成交)") {
        # Only if still unclassified: from 包装食品 sheet → 包装机械
        return "包装机械"
    }

    # ---- Category/industry labels ----
    if ($cat -eq "包装食品" -or $ind -eq "包装食品") { return "包装机械" }
    if ($cat -eq "食品机械" -or $ind -eq "食品机械") { return "食品机械" }

    # ---- Weaker leather indicators (含"机""鼓""刀"等但前面都没匹配) ----
    $weakLeather = @(
        "机","鼓","刀","涂","辊","烫","印","泵","线","膜",
        "machine","roller","coating","drum","press","blade","knife",
        "plate","foil","film","chemical","spray","dry","oven","conveyor",
        "measuring","stainless","finishing"
    )
    foreach ($kw in $weakLeather) { if ($p.Contains($kw.ToLower())) { return "皮革机械" } }
    if ($cat -eq "皮机" -or $cat -eq "辅料" -or $cat -eq "皮革" -or
        $ind -eq "皮机" -or $ind -eq "辅料" -or $ind -eq "皮革") { return "皮革机械" }

    # ---- Weaker food/pack indicators ----
    if ($p.Contains("食品") -or $p.Contains("食物") -or $p.Contains("food") -or
        $p.Contains("饮料") -or $p.Contains("drink") -or $p.Contains("beverage") -or
        $p.Contains("酱") -or $p.Contains("汁") -or $p.Contains("sauce") -or
        $p.Contains("油") -or $p.Contains("oil") -or $p.Contains("soup")) {
        # Could be food or packaging - check if packaging words also present
        if ($p.Contains("灌") -or $p.Contains("装") -or $p.Contains("包") -or
            $p.Contains("fill") -or $p.Contains("pack")) {
            return "包装机械"
        }
        return "食品机械"
    }

    # Default
    return "皮革机械"
}

# ========== Build customer list ==========
$all = [System.Collections.ArrayList]::new()

function AddCust($co, $cn, $em, $ph, $cp, $addr, $prod, $cat, $ind, $date, $amount, $remarks, $yr, $src) {
    $co = cc $co
    if (-not $co -and $em) { $co = InferCountry $em }
    # Extract email from mixed fields
    if (-not $em) { $em = xe $cp }; if (-not $em) { $em = xe $addr }; if (-not $em) { $em = xe $remarks }
    # Extract phone from mixed fields
    if (-not $ph) { $phMatch = [regex]::Match("$cp $addr $remarks", '(?:\+?\d{1,4}[\s\-\.]?)?\(?\d{2,4}\)?[\s\-\.]?\d{2,4}[\s\-\.]?\d{3,9}'); if ($phMatch.Success) { $ph = $phMatch.Value.Trim() } }
    if (-not $co -and -not $cn -and -not $em) { return }

    # Clean company name: take first meaningful line, strip email/phone/url
    $cleanCompany = $cp
    if ($cp) {
        $lines = ($cp -split "`r`n|`n|`r") | ? { $_.Trim() } | % { $_.Trim() }
        # Pick first line that isn't just an email or phone
        $best = ""
        foreach ($line in $lines) {
            if ($line -match '^[\w\.\-\+]+@[\w\.\-]+\.\w+$') { continue }
            if ($line -match '^\+?[\d\s\-\(\)]{6,20}$') { continue }
            if ($line -match '^https?://') { continue }
            $best = $line; break
        }
        if ($best) {
            # Strip email/phone from best line
            if ($em) { $best = $best -replace [regex]::Escape($em), '' }
            if ($ph) { $best = $best -replace [regex]::Escape($ph), '' }
            $best = $best.Trim().TrimEnd(',').TrimEnd(';').TrimEnd('/').TrimEnd('-').Trim()
            $cleanCompany = $best
        }
    }

    # Build address from remaining lines if addr is empty
    $cleanAddr = $addr
    if (-not $cleanAddr -and $cp) {
        $addrLines = ($cp -split "`r`n|`n|`r") | ? { $_.Trim() } | % { $_.Trim() }
        $rest = @()
        $skipFirst = $true
        foreach ($line in $addrLines) {
            if ($skipFirst -and $cleanCompany -and $line.Contains($cleanCompany)) { $skipFirst = $false; continue }
            if ($line -match '^[\w\.\-\+]+@[\w\.\-]+\.\w+$') { continue }
            if ($line -match '^\+?[\d\s\-\(\)]{6,20}$') { continue }
            $rest += $line
        }
        if ($rest.Count -gt 0) { $cleanAddr = ($rest -join ", ") }
    }

    $majorCat = GetMajorCategory $prod $cat $ind $src

    $o = New-Object PSObject -Property @{
        Country    = [string]$co
        MajorCat   = [string]$majorCat
        Category   = [string]$cat
        Industry   = [string]$ind
        Company    = [string]$cleanCompany
        Contact    = [string]$cn
        Email      = [string]$em
        Phone      = [string]$ph
        Address    = [string]$cleanAddr
        Product    = [string]$prod
        OrderDate  = [string]$date
        Amount     = [string]$amount
        Remarks    = [string]$remarks
        SourceYear = [string]$yr
        Source     = [string]$src
    }
    [void]$all.Add($o)
}

# ====== 20-22年 ======
for ($i=1; $i -lt $D1.Count; $i++) {
    $r = $D1[$i]; if (!$r[0].Trim()) { continue }
    $company = $r[4].Trim(); $address = $r[6].Trim()
    if ($address) { $company = "$company, $address" }
    $remarkParts = @()
    if ($r[5].Trim())  { $remarkParts += "网址: $($r[5].Trim())" }
    if ($r[8].Trim())  { $remarkParts += "次数: $($r[8].Trim())" }
    if ($r[9].Trim())  { $remarkParts += "金额USD: $($r[9].Trim())" }
    if ($r[10].Trim()) { $remarkParts += "RMB: $($r[10].Trim())" }
    if ($r[11].Trim()) { $remarkParts += "采购额: $($r[11].Trim())" }
    if ($r[12].Trim()) { $remarkParts += "利润: $($r[12].Trim())" }
    if ($r[13].Trim()) { $remarkParts += "利润率: $($r[13].Trim())" }
    $remarks = ($remarkParts -join "; ")
    $amount = if ($r[9].Trim()) { "USD $($r[9].Trim())" } else { "" }
    AddCust $r[0].Trim() $r[1].Trim() $r[2].Trim() $r[3].Trim() $company $address $r[7].Trim() "" "" "" $amount $remarks "20-22" "20-22年成交客户列表"
}
Write-Output "20-22: $($all.Count)"

# ====== 23年 ======
$c0 = $all.Count
for ($i=1; $i -lt $D2.Count; $i++) {
    $r = $D2[$i]; $country = $r[4].Trim(); $custName = $r[3].Trim()
    if (!$custName) { $custName = $r[0].Trim() }
    $contactInfo = $r[5].Trim()
    if (!$country -and !$custName -and !$contactInfo) { continue }
    $email = xe $contactInfo
    $remarkParts = @()
    if ($r[1].Trim())  { $remarkParts += "业务: $($r[1].Trim())" }
    if ($r[2].Trim())  { $remarkParts += "下单日期: $($r[2].Trim())" }
    if ($r[9].Trim())  { $remarkParts += "付款渠道: $($r[9].Trim())" }
    if ($r[10].Trim()) { $remarkParts += "合同金额: $($r[10].Trim())" }
    if ($r[11].Trim()) { $remarkParts += "实际收汇: $($r[11].Trim())" }
    if ($r[16].Trim()) { $remarkParts += "供应商: $($r[16].Trim())" }
    if ($r[21].Trim()) { $remarkParts += "利润: $($r[21].Trim())" }
    if ($r[23].Trim()) { $remarkParts += "备注: $($r[23].Trim())" }
    $remarks = ($remarkParts -join "; ")
    $amount = if ($r[10].Trim()) { "$($r[10].Trim())" } else { "" }
    AddCust $country $custName $email "" $contactInfo "" $r[6].Trim() $r[7].Trim() $r[8].Trim() $r[2].Trim() $amount $remarks "2023" "23年成交列表"
}
Write-Output "23: +$($all.Count-$c0) ($($all.Count))"

# ====== 2024年 ======
$c0 = $all.Count
for ($i=1; $i -lt $D3.Count; $i++) {
    $r = $D3[$i]; $country = $r[4].Trim(); $custName = $r[3].Trim()
    if (!$custName) { $custName = $r[0].Trim() }
    $contactInfo = $r[5].Trim()
    if (!$country -and !$custName -and !$contactInfo -and !$r[6].Trim()) { continue }
    $email = xe $contactInfo
    $remarkParts = @()
    if ($r[1].Trim())  { $remarkParts += "业务: $($r[1].Trim())" }
    if ($r[2].Trim())  { $remarkParts += "下单日期: $($r[2].Trim())" }
    if ($r[9].Trim())  { $remarkParts += "付款渠道: $($r[9].Trim())" }
    if ($r[10].Trim()) { $remarkParts += "合同金额: $($r[10].Trim())" }
    if ($r[11].Trim()) { $remarkParts += "实际收汇: $($r[11].Trim())" }
    if ($r[16].Trim()) { $remarkParts += "供应商: $($r[16].Trim())" }
    if ($r[21].Trim()) { $remarkParts += "利润: $($r[21].Trim())" }
    if ($r[23].Trim()) { $remarkParts += "备注: $($r[23].Trim())" }
    $remarks = ($remarkParts -join "; ")
    $amount = if ($r[10].Trim()) { "$($r[10].Trim())" } else { "" }
    AddCust $country $custName $email "" $contactInfo "" $r[6].Trim() $r[7].Trim() $r[8].Trim() $r[2].Trim() $amount $remarks "2024" "2024年成交列表"
}
Write-Output "2024: +$($all.Count-$c0) ($($all.Count))"

# ====== 2025年 ======
$c0 = $all.Count
for ($i=1; $i -lt $D4.Count; $i++) {
    $r = $D4[$i]; $country = $r[4].Trim(); $custName = $r[3].Trim()
    if (!$custName) { $custName = $r[0].Trim() }
    $contactInfo = $r[5].Trim()
    if (!$country -and !$custName -and !$contactInfo -and !$r[6].Trim()) { continue }
    $email = xe $contactInfo
    $remarkParts = @()
    if ($r[1].Trim())  { $remarkParts += "业务: $($r[1].Trim())" }
    if ($r[2].Trim())  { $remarkParts += "下单日期: $($r[2].Trim())" }
    if ($r[9].Trim())  { $remarkParts += "付款渠道: $($r[9].Trim())" }
    if ($r[10].Trim()) { $remarkParts += "合同金额: $($r[10].Trim())" }
    if ($r[11].Trim()) { $remarkParts += "实际收汇: $($r[11].Trim())" }
    if ($r[16].Trim()) { $remarkParts += "供应商: $($r[16].Trim())" }
    if ($r[21].Trim()) { $remarkParts += "利润: $($r[21].Trim())" }
    if ($r[23].Trim()) { $remarkParts += "备注: $($r[23].Trim())" }
    $remarks = ($remarkParts -join "; ")
    $amount = if ($r[10].Trim()) { "$($r[10].Trim())" } else { "" }
    AddCust $country $custName $email "" $contactInfo "" $r[6].Trim() $r[7].Trim() $r[8].Trim() $r[2].Trim() $amount $remarks "2025" "2025成交列表"
}
Write-Output "2025: +$($all.Count-$c0) ($($all.Count))"

# ====== 成交电话列表 ======
$c0 = $all.Count
for ($i=1; $i -lt $D5.Count; $i++) {
    $r = $D5[$i]
    if (!$r[0].Trim() -and !$r[1].Trim() -and !$r[2].Trim()) { continue }
    $remarkParts = @()
    if ($r[6].Trim()) { $remarkParts += "备注: $($r[6].Trim())" }
    $remarks = ($remarkParts -join "; ")
    AddCust $r[0].Trim() $r[1].Trim() $r[2].Trim() "" $r[5].Trim() "" $r[4].Trim() "" "" $r[3].Trim() "" $remarks $r[3].Trim() "成交电话列表"
}
Write-Output "Phone: +$($all.Count-$c0) ($($all.Count))"

# ====== 皮革总 (等级=成交) ======
$c0 = $all.Count
for ($i=1; $i -lt $D6.Count; $i++) {
    $r = $D6[$i]
    if ($r[13].Trim() -ne "成交") { continue }
    if (!$r[1].Trim() -and !$r[2].Trim()) { continue }
    $remarkParts = @()
    if ($r[0].Trim())  { $remarkParts += "时间/渠道: $($r[0].Trim())" }
    if ($r[6].Trim())  { $remarkParts += "客户画像: $($r[6].Trim())" }
    if ($r[7].Trim())  { $remarkParts += "星级: $($r[7].Trim())" }
    if ($r[8].Trim())  { $remarkParts += "项目名称: $($r[8].Trim())" }
    if ($r[9].Trim())  { $remarkParts += "报价: $($r[9].Trim())" }
    if ($r[10].Trim()) { $remarkParts += "同行: $($r[10].Trim())" }
    if ($r[11].Trim()) { $remarkParts += "供应商: $($r[11].Trim())" }
    if ($r[12].Trim()) { $remarkParts += "备注: $($r[12].Trim())" }
    $remarks = ($remarkParts -join "; ")
    AddCust $r[1].Trim() $r[2].Trim() $r[3].Trim() $r[4].Trim() $r[5].Trim() "" $r[6].Trim() "皮革" "皮革" $r[0].Trim() "" $remarks $r[0].Trim() "皮革总(成交)"
}
Write-Output "Leather: +$($all.Count-$c0) ($($all.Count))"

# ====== 包装食品 (等级=成交 or 1) ======
$c0 = $all.Count
for ($i=1; $i -lt $D7.Count; $i++) {
    $r = $D7[$i]; $lv = $r[13].Trim()
    if ($lv -ne "成交" -and $lv -ne "1") { continue }
    if (!$r[1].Trim() -and !$r[2].Trim()) { continue }
    $remarkParts = @()
    if ($r[0].Trim())  { $remarkParts += "时间: $($r[0].Trim())" }
    if ($r[7].Trim())  { $remarkParts += "星级: $($r[7].Trim())" }
    if ($r[8].Trim())  { $remarkParts += "项目名称: $($r[8].Trim())" }
    if ($r[9].Trim())  { $remarkParts += "报价: $($r[9].Trim())" }
    if ($r[10].Trim()) { $remarkParts += "同行: $($r[10].Trim())" }
    if ($r[11].Trim()) { $remarkParts += "供应商: $($r[11].Trim())" }
    if ($r[12].Trim()) { $remarkParts += "备注: $($r[12].Trim())" }
    $remarks = ($remarkParts -join "; ")
    AddCust $r[1].Trim() $r[2].Trim() $r[3].Trim() $r[4].Trim() $r[5].Trim() "" $r[6].Trim() "包装食品" "包装食品" $r[0].Trim() "" $remarks $r[0].Trim() "包装食品(成交)"
}
Write-Output "Food: +$($all.Count-$c0) ($($all.Count))"

# ========== Dedup ==========
Write-Output "`nBefore dedup: $($all.Count)"
$byEmail = @{}
foreach ($c in $all) {
    $em = $c.Email
    if ($em) {
        if ($byEmail.ContainsKey($em)) {
            $existing = $byEmail[$em]
            if (-not $existing.Country -and $c.Country)   { $existing.Country = $c.Country }
            if (-not $existing.Product -and $c.Product)   { $existing.Product = $c.Product }
            if (-not $existing.Phone -and $c.Phone)       { $existing.Phone = $c.Phone }
            if (-not $existing.OrderDate -and $c.OrderDate) { $existing.OrderDate = $c.OrderDate }
            if (-not $existing.Amount -and $c.Amount)     { $existing.Amount = $c.Amount }
            if ($c.Remarks) {
                if ($existing.Remarks) { $existing.Remarks = "$($existing.Remarks) | $($c.Remarks)" }
                else { $existing.Remarks = $c.Remarks }
            }
        } else { $byEmail[$em] = $c }
    } else {
        $byEmail["$($c.Contact)|$($c.Country)|$($all.IndexOf($c))"] = $c
    }
}
$dedup = [System.Collections.ArrayList]::new()
foreach ($k in $byEmail.Keys) { [void]$dedup.Add($byEmail[$k]) }
$all = $dedup
Write-Output "After dedup: $($all.Count)"

# ========== Excel Output: One file, two sheets ==========
$headers = @("序号","国家","产品大类","产品小类","行业","客户名称/公司","联系人","邮箱","电话","公司地址","主要产品","成交日期","成交金额","备注(完整原始信息)","来源年份","来源表")

function wh($sht, $row, $hdrs) {
    for ($c = 0; $c -lt $hdrs.Count; $c++) {
        $cell = $sht.Cells.Item($row, $c + 1)
        $cell.Value2 = [string]$hdrs[$c]
        $cell.Font.Bold = $true
        $cell.Interior.Color = 0xD9E1F2
    }
}

function WriteRows($sht, $data, $startRow) {
    $r = $startRow
    for ($i = 0; $i -lt $data.Count; $i++) {
        $e = $data[$i]; $ri = $r + $i
        $sht.Cells.Item($ri, 1).Value2  = [string]($i + 1)
        $sht.Cells.Item($ri, 2).Value2  = [string]$e.Country
        $sht.Cells.Item($ri, 3).Value2  = [string]$e.MajorCat
        $sht.Cells.Item($ri, 4).Value2  = [string]$e.Category
        $sht.Cells.Item($ri, 5).Value2  = [string]$e.Industry
        $sht.Cells.Item($ri, 6).Value2  = [string]$e.Company
        $sht.Cells.Item($ri, 7).Value2  = [string]$e.Contact
        $sht.Cells.Item($ri, 8).Value2  = [string]$e.Email
        $sht.Cells.Item($ri, 9).Value2  = [string]$e.Phone
        $sht.Cells.Item($ri, 10).Value2 = [string]$e.Address
        $sht.Cells.Item($ri, 11).Value2 = [string]$e.Product
        $sht.Cells.Item($ri, 12).Value2 = [string]$e.OrderDate
        $sht.Cells.Item($ri, 13).Value2 = [string]$e.Amount
        $sht.Cells.Item($ri, 14).Value2 = [string]$e.Remarks
        $sht.Cells.Item($ri, 15).Value2 = [string]$e.SourceYear
        $sht.Cells.Item($ri, 16).Value2 = [string]$e.Source
    }
    return $r + $data.Count
}

# Simple merge: merge cells in a column for consecutive identical values
function MergeColumnSimple($sht, $colNum, $startRow, $endRow) {
    $mergeStart = $startRow
    for ($r = $startRow + 1; $r -le $endRow; $r++) {
        $prevVal = $sht.Cells.Item($r - 1, $colNum).Value2
        $currVal = $sht.Cells.Item($r, $colNum).Value2
        if ([string]$currVal -ne [string]$prevVal) {
            if ($r - $mergeStart -ge 2) {
                $range = $sht.Range($sht.Cells.Item($mergeStart, $colNum), $sht.Cells.Item($r - 1, $colNum))
                try { $range.Merge() | Out-Null } catch {}
                $range.VerticalAlignment = -4108
                $range.HorizontalAlignment = -4108
            }
            $mergeStart = $r
        }
    }
    # Last group
    if ($endRow - $mergeStart -ge 1) {
        $range = $sht.Range($sht.Cells.Item($mergeStart, $colNum), $sht.Cells.Item($endRow, $colNum))
        try { $range.Merge() | Out-Null } catch {}
        $range.VerticalAlignment = -4108
        $range.HorizontalAlignment = -4108
    }
}

function FormatSheet($sht, $startRow, $endRow) {
    # Merge same-value cells
    MergeColumnSimple $sht 2 $startRow $endRow  # 国家
    MergeColumnSimple $sht 3 $startRow $endRow  # 产品大类
    # Column widths
    $w = @(6,10,10,8,8,28,14,26,14,28,30,10,14,55,10,14)
    for ($c = 0; $c -lt 16; $c++) { $sht.Cells.Item(1, $c+1).EntireColumn.ColumnWidth = $w[$c] }
    $sht.Application.ActiveWindow.SplitRow = 1
    $sht.Application.ActiveWindow.FreezePanes = $true
}

Write-Output "`nCreating output..."

$owb = $excel.Workbooks.Add()
while ($owb.Sheets.Count -gt 1) { $owb.Sheets.Item($owb.Sheets.Count).Delete() }

# ==== Sheet 1: 按国家 ====
$s1 = $owb.Sheets.Item(1); $s1.Name = "按国家"
wh $s1 1 $headers
$sorted1 = $all | Sort-Object { "$($_.Country)|$($_.MajorCat)|$($_.Contact)" }
$endRow1 = WriteRows $s1 $sorted1 2
FormatSheet $s1 2 $endRow1
Write-Output "Sheet '按国家': $($sorted1.Count) rows"

# ==== Sheet 2: 按产品大类 ====
$s2 = $owb.Sheets.Add(); $s2.Name = "按产品大类"
wh $s2 1 $headers
$sorted2 = $all | Sort-Object { "$($_.MajorCat)|$($_.Country)|$($_.Contact)" }
$endRow2 = WriteRows $s2 $sorted2 2
FormatSheet $s2 2 $endRow2
Write-Output "Sheet '按产品大类': $($sorted2.Count) rows"

$outPath = "D:\project\data-processing\成交客户分类汇总.xlsx"
if (Test-Path $outPath) { Remove-Item $outPath -Force }
$owb.SaveAs($outPath, 51); $owb.Close($false)
Write-Output "`nFile: $outPath"

# ========== Cleanup ==========
$workbook.Close($false)
$excel.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null

$stats = @{}
foreach ($c in $all) { $mc = $c.MajorCat; if (!$stats[$mc]) { $stats[$mc] = 0 }; $stats[$mc]++ }
$countryCount = ($all | % { $_.Country } | ? { $_ } | Sort-Object -Unique).Count

Write-Output "`n============================================"
Write-Output "ALL DONE!"
Write-Output "  $outPath"
Write-Output "  Sheet1 '按国家': $($sorted1.Count) rows"
Write-Output "  Sheet2 '按产品大类': $($sorted2.Count) rows"
Write-Output "  Total: $($all.Count) | Countries: $countryCount"
foreach ($k in $stats.Keys) { Write-Output "  $k : $($stats[$k])" }
Write-Output "============================================"
