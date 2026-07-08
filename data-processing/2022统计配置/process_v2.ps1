# ============================================
# Fixed Data Processing Script v2
# ============================================

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$srcPath = "D:\project\data-processing\2022配置统计表.xlsx"
$workbook = $excel.Workbooks.Open($srcPath)

function Read-Sheet($sheetName) {
    $sheet = $workbook.Sheets.Item($sheetName)
    $usedRange = $sheet.UsedRange
    $rows = $usedRange.Rows.Count
    $cols = $usedRange.Columns.Count
    $data = @()
    for ($r = 1; $r -le $rows; $r++) {
        $rowData = @()
        $hasData = $false
        for ($c = 1; $c -le $cols; $c++) {
            $val = $sheet.Cells.Item($r, $c).Text
            if ($val) { $hasData = $true }
            $rowData += $val
        }
        if ($hasData) { $data += ,$rowData }
    }
    return $data
}

# ========== Read all data ==========
$data_20_22 = Read-Sheet "20-22年成交客户列表"
$data_2023 = Read-Sheet "23年成交列表"
$data_2024 = Read-Sheet "2024年成交列表"
$data_2025 = Read-Sheet "2025成交列表"
$data_phone = Read-Sheet "成交电话列表"
$data_leather = Read-Sheet "皮革总"
$data_food = Read-Sheet "包装食品"

Write-Output "All data read."

# ========== Country name standardization map ==========
$countryCleanup = @{
    "俄罗斯" = "俄罗斯"; "俄罗斯联邦" = "俄罗斯"; "俄国" = "俄罗斯"
    "美国" = "美国"; "USA" = "美国"; "United States" = "美国"
    "阿联酋" = "阿联酋"; "UAE" = "阿联酋"
    "印度" = "印度"; "印度尼西亚" = "印尼"
    "越南" = "越南"; "越南老客户" = "越南"
    "印尼" = "印尼"
    "韩国" = "韩国"; "韩国/阿里" = "韩国"; "South Korea" = "韩国"
    "日本" = "日本"; "日本老客户" = "日本"
    "墨西哥" = "墨西哥"; "墨西哥老客户" = "墨西哥"; "墨西哥蒙特雷" = "墨西哥"
    "埃及" = "埃及"; "埃及/独立" = "埃及"
    "荷兰" = "荷兰"; "荷兰/ali" = "荷兰"; "Netherlands" = "荷兰"
    "秘鲁" = "秘鲁"; "秘鲁/阿里" = "秘鲁"
    "英国" = "英国"; "UK" = "英国"; "United Kingdom" = "英国"
    "德国" = "德国"; "Germany" = "德国"
    "法国" = "法国"; "France" = "法国"
    "意大利" = "意大利"; "Italy" = "意大利"
    "西班牙" = "西班牙"; "Spain" = "西班牙"
    "巴西" = "巴西"; "Brazil" = "巴西"
    "土耳其" = "土耳其"; "Turkey" = "土耳其"
    "巴基斯坦" = "巴基斯坦"; "Pakistan" = "巴基斯坦"
    "孟加拉" = "孟加拉"; "孟加拉国" = "孟加拉"; "Bangladesh" = "孟加拉"
    "泰国" = "泰国"; "Thailand" = "泰国"
    "马来西亚" = "马来西亚"; "Malaysia" = "马来西亚"
    "菲律宾" = "菲律宾"; "Philippines" = "菲律宾"
    "澳大利亚" = "澳大利亚"; "Australia" = "澳大利亚"
    "加拿大" = "加拿大"; "Canada" = "加拿大"
    "波兰" = "波兰"; "Poland" = "波兰"
    "葡萄牙" = "葡萄牙"; "Portugal" = "葡萄牙"
    "以色列" = "以色列"; "Israel" = "以色列"
    "伊朗" = "伊朗"; "Iran" = "伊朗"
    "伊拉克" = "伊拉克"; "Iraq" = "伊拉克"
    "沙特" = "沙特"; "沙特阿拉伯" = "沙特"
    "南非" = "南非"; "South Africa" = "南非"
    "肯尼亚" = "肯尼亚"; "Kenya" = "肯尼亚"
    "阿根廷" = "阿根廷"; "Argentina" = "阿根廷"
    "哥伦比亚" = "哥伦比亚"; "Colombia" = "哥伦比亚"
    "智利" = "智利"; "Chile" = "智利"
    "新西兰" = "新西兰"; "New Zealand" = "新西兰"
    "匈牙利" = "匈牙利"; "Hungary" = "匈牙利"
    "乌克兰" = "乌克兰"; "Ukraine" = "乌克兰"
    "罗马尼亚" = "罗马尼亚"; "Romania" = "罗马尼亚"
    "保加利亚" = "保加利亚"; "Bulgaria" = "保加利亚"
    "立陶宛" = "立陶宛"; "Lithuania" = "立陶宛"
    "芬兰" = "芬兰"; "Finland" = "芬兰"
    "瑞典" = "瑞典"; "Sweden" = "瑞典"
    "黎巴嫩" = "黎巴嫩"; "Lebanon" = "黎巴嫩"
    "缅甸" = "缅甸"; "Myanmar" = "缅甸"
    "蒙古" = "蒙古"; "Mongolia" = "蒙古"
    "乌兹别克斯坦" = "乌兹别克斯坦"; "Uzbekistan" = "乌兹别克斯坦"
    "哈萨克斯坦" = "哈萨克斯坦"; "Kazakhstan" = "哈萨克斯坦"
    "洪都拉斯" = "洪都拉斯"; "Honduras" = "洪都拉斯"
    "危地马拉" = "危地马拉"; "Guatemala" = "危地马拉"
    "津巴布韦" = "津巴布韦"; "Zimbabwe" = "津巴布韦"
    "摩洛哥" = "摩洛哥"; "Morocco" = "摩洛哥"
    "阿富汗" = "阿富汗"; "马达加斯加" = "马达加斯加"
    "埃塞俄比亚" = "埃塞俄比亚"; "埃塞" = "埃塞俄比亚"
}

function Clean-Country($name) {
    if (-not $name) { return "" }
    $name = $name.Trim()
    if ($countryCleanup.ContainsKey($name)) { return $countryCleanup[$name] }
    return $name
}

# ========== Extract emails ==========
function Extract-Email($text) {
    if (-not $text) { return "" }
    $match = [regex]::Match($text, '[\w\.\-\+]+@[\w\.\-]+\.\w+')
    if ($match.Success) { return $match.Value.Trim().TrimEnd(';').TrimEnd(',') }
    return ""
}

function Extract-Phone($text) {
    if (-not $text) { return "" }
    # Try common phone patterns
    $patterns = @(
        '(?:\+\d{1,4}[\s\-\.]?)?\(?\d{2,4}\)?[\s\-\.]?\d{2,4}[\s\-\.]?\d{4,9}',
        '(?:what.s app|WhatsApp|Tel|Phone|Mob|Cell)[:\s]*\+?\d[\d\s\-\.]{6,20}',
        '\+?\d{1,4}[\s\-\.]\d{2,4}[\s\-\.]\d{3,4}[\s\-\.]\d{3,4}'
    )
    foreach ($p in $patterns) {
        $match = [regex]::Match($text, $p, 'IgnoreCase')
        if ($match.Success) { return $match.Value.Trim() }
    }
    return ""
}

# ========== Unified customer list (convert hashtable -> PSObject for Group-Object compatibility) ==========
$allCustomers = [System.Collections.ArrayList]::new()

function Add-Customer($country, $contact, $email, $phone, $company, $website, $product, $category, $industry, $sourceYear, $sourceSheet) {
    $country = Clean-Country $country

    # Extract email from company/website fields if not found
    if (-not $email) { $email = Extract-Email $company }
    if (-not $email) { $email = Extract-Email $website }
    if (-not $phone) { $phone = Extract-Phone $company }
    if (-not $phone) { $phone = Extract-Phone $website }

    if (-not $country -and -not $contact -and -not $email) { return }

    $obj = New-Object PSObject -Property @{
        Country = $country
        Contact = $contact
        Email = $email
        Phone = $phone
        Company = $company
        Website = $website
        Product = $product
        Category = $category
        Industry = $industry
        SourceYear = $sourceYear
        SourceSheet = $sourceSheet
    }
    [void]$allCustomers.Add($obj)
}

# ===== 20-22年成交客户列表 =====
# Headers: 国家, 联系人, 邮箱, 电话, 企业名称, 网址, 地址, 产品, 次数, 金额美元, 人民币, 采购额, 利润, 利润率
for ($i = 1; $i -lt $data_20_22.Count; $i++) {
    $row = $data_20_22[$i]
    $country = $row[0].Trim(); if (-not $country) { continue }
    Add-Customer $country $row[1].Trim() $row[2].Trim() $row[3].Trim() $row[4].Trim() $row[5].Trim() $row[6].Trim() "" "" "20-22" "20-22年成交客户列表"
}
Write-Output "20-22年: $($allCustomers.Count)"

# ===== 23年成交列表 =====
# Cols: 客户(0), 业务(1), 下单日期(2), 客户名字(3), 国家(4), 联系方式(5), 下单产品(6), 产品分类(7), 行业(8), 付款渠道(9), ...
$c1 = $allCustomers.Count
for ($i = 1; $i -lt $data_2023.Count; $i++) {
    $row = $data_2023[$i]
    $country = $row[4].Trim()
    $custName = $row[3].Trim(); if (-not $custName) { $custName = $row[0].Trim() }
    $contactInfo = $row[5].Trim()
    if (-not $country -and -not $custName -and -not $contactInfo) { continue }
    $email = Extract-Email $contactInfo
    $phone = Extract-Phone $contactInfo
    Add-Customer $country $custName $email $phone $contactInfo "" $row[6].Trim() $row[7].Trim() $row[8].Trim() "2023" "23年成交列表"
}
Write-Output "23年: +$($allCustomers.Count - $c1) (total $($allCustomers.Count))"

# ===== 2024年成交列表 =====
$c1 = $allCustomers.Count
for ($i = 1; $i -lt $data_2024.Count; $i++) {
    $row = $data_2024[$i]
    $country = $row[4].Trim()
    $custName = $row[3].Trim(); if (-not $custName) { $custName = $row[0].Trim() }
    $contactInfo = $row[5].Trim()
    if (-not $country -and -not $custName -and -not $contactInfo -and -not $row[6].Trim()) { continue }
    $email = Extract-Email $contactInfo
    $phone = Extract-Phone $contactInfo
    Add-Customer $country $custName $email $phone $contactInfo "" $row[6].Trim() $row[7].Trim() $row[8].Trim() "2024" "2024年成交列表"
}
Write-Output "2024年: +$($allCustomers.Count - $c1) (total $($allCustomers.Count))"

# ===== 2025成交列表 =====
$c1 = $allCustomers.Count
for ($i = 1; $i -lt $data_2025.Count; $i++) {
    $row = $data_2025[$i]
    $country = $row[4].Trim()
    $custName = $row[3].Trim(); if (-not $custName) { $custName = $row[0].Trim() }
    $contactInfo = $row[5].Trim()
    if (-not $country -and -not $custName -and -not $contactInfo -and -not $row[6].Trim()) { continue }
    $email = Extract-Email $contactInfo
    $phone = Extract-Phone $contactInfo
    Add-Customer $country $custName $email $phone $contactInfo "" $row[6].Trim() $row[7].Trim() $row[8].Trim() "2025" "2025成交列表"
}
Write-Output "2025年: +$($allCustomers.Count - $c1) (total $($allCustomers.Count))"

# ===== 成交电话列表 =====
# Cols: 国家(0), 联系人(1), 邮箱(2), 年份(3), 产品(4), 公司信息(5), 备注(6)
$c1 = $allCustomers.Count
for ($i = 1; $i -lt $data_phone.Count; $i++) {
    $row = $data_phone[$i]
    $country = $row[0].Trim()
    $contact = $row[1].Trim()
    $email = $row[2].Trim()
    $year = $row[3].Trim()
    $product = $row[4].Trim()
    $companyInfo = $row[5].Trim()
    if (-not $country -and -not $contact -and -not $email) { continue }
    Add-Customer $country $contact $email "" $companyInfo "" $product "" "" $year "成交电话列表"
}
Write-Output "成交电话: +$($allCustomers.Count - $c1) (total $($allCustomers.Count))"

# ===== 皮革总 (only 等级=成交) =====
# Cols: 时间(0), 国家(1), 联系人(2), 邮箱(3), 电话(4), 公司(5), 产品(6), 星级(7), 项目(8), 报价(9), 同行(10), 供应商(11), 备注(12), 等级(13)
$c1 = $allCustomers.Count
for ($i = 1; $i -lt $data_leather.Count; $i++) {
    $row = $data_leather[$i]
    if ($row[13].Trim() -ne "成交") { continue }
    $country = $row[1].Trim()
    $contact = $row[2].Trim()
    if (-not $country -and -not $contact) { continue }
    Add-Customer $country $contact $row[3].Trim() $row[4].Trim() $row[5].Trim() "" $row[6].Trim() "皮革" "皮革" $row[0].Trim() "皮革总(成交)"
}
Write-Output "皮革总(成交): +$($allCustomers.Count - $c1) (total $($allCustomers.Count))"

# ===== 包装食品 (only 等级=成交 or 1) =====
$c1 = $allCustomers.Count
for ($i = 1; $i -lt $data_food.Count; $i++) {
    $row = $data_food[$i]
    $level = $row[13].Trim()
    if ($level -ne "成交" -and $level -ne "1") { continue }
    $country = $row[1].Trim()
    $contact = $row[2].Trim()
    if (-not $country -and -not $contact) { continue }
    Add-Customer $country $contact $row[3].Trim() $row[4].Trim() $row[5].Trim() "" $row[6].Trim() "包装食品" "包装食品" $row[0].Trim() "包装食品(成交)"
}
Write-Output "包装食品(成交): +$($allCustomers.Count - $c1) (total $($allCustomers.Count))"

# ========== Remove duplicates (by email) ==========
Write-Output "`nTotal before dedup: $($allCustomers.Count)"
$seen = @{}
$deduped = [System.Collections.ArrayList]::new()
foreach ($c in $allCustomers) {
    $key = $c.Email + "|" + $c.Contact
    if ($c.Email -and $seen.ContainsKey($key)) { continue }
    if ($c.Email) { $seen[$key] = $true }
    [void]$deduped.Add($c)
}
$allCustomers = $deduped
Write-Output "Total after dedup: $($allCustomers.Count)"

# ========== Create output ==========
Write-Output "`nCreating output Excel..."

$outWorkbook = $excel.Workbooks.Add()

# ---- SHEET 1: All customers sorted by Country -> Category ----
$sheet1 = $outWorkbook.Sheets.Item(1)
$sheet1.Name = "全部成交客户"

$headers = @("序号", "国家", "产品类别", "行业", "联系人", "邮箱", "电话", "公司名称/地址", "网址/其他", "产品", "来源年份", "来源表")
for ($c = 0; $c -lt $headers.Count; $c++) {
    $cell = $sheet1.Cells.Item(1, $c + 1)
    $cell.Value2 = $headers[$c]
    $cell.Font.Bold = $true
    $cell.Interior.Color = 0xD9E1F2
}

$sorted = $allCustomers | Sort-Object { "$($_.Country)|$($_.Category)|$($_.Contact)" }
$row = 2
foreach ($entry in $sorted) {
    $cidx = @{
        1 = $row - 1
        2 = $entry.Country
        3 = $entry.Category
        4 = $entry.Industry
        5 = $entry.Contact
        6 = $entry.Email
        7 = $entry.Phone
        8 = $entry.Company
        9 = $entry.Website
        10 = $entry.Product
        11 = $entry.SourceYear
        12 = $entry.SourceSheet
    }
    foreach ($k in $cidx.Keys) {
        $sheet1.Cells.Item($row, $k).Value2 = if ($cidx[$k]) { $cidx[$k] } else { "" }
    }
    $row++
}
$sheet1.UsedRange.EntireColumn.AutoFit() | Out-Null
# Freeze header
$sheet1.Application.ActiveWindow.SplitRow = 1
$sheet1.Application.ActiveWindow.FreezePanes = $true
Write-Output "Sheet '全部成交客户': $($row-2) rows"

# ---- SHEET 2: By Country ----
$sheet2 = $outWorkbook.Sheets.Add()
$sheet2.Name = "按国家汇总"

$h2 = @("序号", "国家", "客户数量", "产品类别", "客户列表", "联系方式概览")
for ($c = 0; $c -lt $h2.Count; $c++) {
    $cell = $sheet2.Cells.Item(1, $c + 1)
    $cell.Value2 = $h2[$c]
    $cell.Font.Bold = $true
    $cell.Interior.Color = 0xD9E1F2
}

$byCountry = @{}
foreach ($c in $allCustomers) {
    $cnt = $c.Country; if (-not $cnt) { $cnt = "(未知)" }
    if (-not $byCountry.ContainsKey($cnt)) { $byCountry[$cnt] = [System.Collections.ArrayList]::new() }
    [void]$byCountry[$cnt].Add($c)
}

$row2 = 2; $seq2 = 1
foreach ($cntry in ($byCountry.Keys | Sort-Object)) {
    $items = $byCountry[$cntry]
    $categories = ($items | ForEach-Object { $_.Category } | Where-Object { $_ } | Sort-Object -Unique) -join ", "
    $names = ($items | ForEach-Object { $_.Contact } | Where-Object { $_ } | Sort-Object -Unique) -join "; "
    $contacts = ($items | ForEach-Object { if ($_.Email) { $_.Email } } | Where-Object { $_ } | Select-Object -First 5) -join "; "

    $sheet2.Cells.Item($row2, 1).Value2 = $seq2++
    $sheet2.Cells.Item($row2, 2).Value2 = $cntry
    $sheet2.Cells.Item($row2, 3).Value2 = $items.Count
    $sheet2.Cells.Item($row2, 4).Value2 = $categories
    $sheet2.Cells.Item($row2, 5).Value2 = $names
    $sheet2.Cells.Item($row2, 6).Value2 = $contacts
    $row2++
}
$sheet2.UsedRange.EntireColumn.AutoFit() | Out-Null
Write-Output "Sheet '按国家汇总': $($row2-2) countries"

# ---- SHEET 3: By Product Category ----
$sheet3 = $outWorkbook.Sheets.Add()
$sheet3.Name = "按产品类别汇总"

$h3 = @("序号", "产品类别", "客户数量", "涉及国家", "客户列表", "产品列表")
for ($c = 0; $c -lt $h3.Count; $c++) {
    $cell = $sheet3.Cells.Item(1, $c + 1)
    $cell.Value2 = $h3[$c]
    $cell.Font.Bold = $true
    $cell.Interior.Color = 0xD9E1F2
}

$byCategory = @{}
foreach ($c in $allCustomers) {
    $cat = $c.Category; if (-not $cat) { $cat = "(未分类)" }
    if (-not $byCategory.ContainsKey($cat)) { $byCategory[$cat] = [System.Collections.ArrayList]::new() }
    [void]$byCategory[$cat].Add($c)
}

$row3 = 2; $seq3 = 1
foreach ($cat in ($byCategory.Keys | Sort-Object)) {
    $items = $byCategory[$cat]
    $countries = ($items | ForEach-Object { $_.Country } | Where-Object { $_ } | Sort-Object -Unique) -join ", "
    $names = ($items | ForEach-Object { $_.Contact } | Where-Object { $_ } | Sort-Object -Unique | Select-Object -First 20) -join "; "
    $products = ($items | ForEach-Object { $_.Product } | Where-Object { $_ } | Sort-Object -Unique | Select-Object -First 20) -join "; "

    $sheet3.Cells.Item($row3, 1).Value2 = $seq3++
    $sheet3.Cells.Item($row3, 2).Value2 = $cat
    $sheet3.Cells.Item($row3, 3).Value2 = $items.Count
    $sheet3.Cells.Item($row3, 4).Value2 = $countries
    $sheet3.Cells.Item($row3, 5).Value2 = $names
    $sheet3.Cells.Item($row3, 6).Value2 = $products
    $row3++
}
$sheet3.UsedRange.EntireColumn.AutoFit() | Out-Null
Write-Output "Sheet '按产品类别汇总': $($row3-2) categories"

# ---- SHEET 4: Detail by Country -> Category ----
$sheet4 = $outWorkbook.Sheets.Add()
$sheet4.Name = "按国家-产品明细"

$h4 = @("序号", "国家", "产品类别", "联系人", "邮箱", "电话", "公司名称", "产品", "行业", "来源表")
for ($c = 0; $c -lt $h4.Count; $c++) {
    $cell = $sheet4.Cells.Item(1, $c + 1)
    $cell.Value2 = $h4[$c]
    $cell.Font.Bold = $true
    $cell.Interior.Color = 0xD9E1F2
}

$sorted4 = $allCustomers | Sort-Object { "$($_.Country)|$($_.Category)|$($_.Contact)" }
$row4 = 2; $seq4 = 1
foreach ($e in $sorted4) {
    $sheet4.Cells.Item($row4, 1).Value2 = $seq4++
    $sheet4.Cells.Item($row4, 2).Value2 = $e.Country
    $sheet4.Cells.Item($row4, 3).Value2 = $e.Category
    $sheet4.Cells.Item($row4, 4).Value2 = $e.Contact
    $sheet4.Cells.Item($row4, 5).Value2 = $e.Email
    $sheet4.Cells.Item($row4, 6).Value2 = $e.Phone
    $sheet4.Cells.Item($row4, 7).Value2 = $e.Company
    $sheet4.Cells.Item($row4, 8).Value2 = $e.Product
    $sheet4.Cells.Item($row4, 9).Value2 = $e.Industry
    $sheet4.Cells.Item($row4, 10).Value2 = $e.SourceSheet
    $row4++
}
$sheet4.UsedRange.EntireColumn.AutoFit() | Out-Null
Write-Output "Sheet '按国家-产品明细': $($row4-2) rows"

# ---- SHEET 5: Statistics ----
$sheet5 = $outWorkbook.Sheets.Add()
$sheet5.Name = "数据统计"

$totalCountries = ($allCustomers | ForEach-Object { $_.Country } | Where-Object { $_ } | Sort-Object -Unique).Count
$totalCategories = ($allCustomers | ForEach-Object { $_.Category } | Where-Object { $_ } | Sort-Object -Unique).Count
$totalWithEmail = ($allCustomers | Where-Object { $_.Email }).Count

$stats = @(
    @("统计项目", "数值"),
    @("成交客户总数", $allCustomers.Count),
    @("涉及国家数", $totalCountries),
    @("产品类别数", $totalCategories),
    @("有邮箱的客户数", $totalWithEmail),
    @("有电话的客户数", ($allCustomers | Where-Object { $_.Phone }).Count)
)

for ($i = 0; $i -lt $stats.Count; $i++) {
    $sheet5.Cells.Item($i + 1, 1).Value2 = $stats[$i][0]
    $sheet5.Cells.Item($i + 1, 2).Value2 = $stats[$i][1]
    if ($i -eq 0) {
        $sheet5.Cells.Item($i + 1, 1).Font.Bold = $true
        $sheet5.Cells.Item($i + 1, 2).Font.Bold = $true
    }
}

# Add country distribution
$row5 = $stats.Count + 2
$sheet5.Cells.Item($row5, 1).Value2 = "国家分布"
$sheet5.Cells.Item($row5, 1).Font.Bold = $true
$sheet5.Cells.Item($row5, 2).Value2 = "客户数"
$sheet5.Cells.Item($row5, 2).Font.Bold = $true
$row5++

$countryDist = $allCustomers | Group-Object { $_.Country } | Sort-Object Count -Descending
foreach ($cd in $countryDist) {
    $name = $cd.Name; if (-not $name) { $name = "(未知)" }
    $sheet5.Cells.Item($row5, 1).Value2 = $name
    $sheet5.Cells.Item($row5, 2).Value2 = $cd.Count
    $row5++
}

# Add category distribution
$row5++
$sheet5.Cells.Item($row5, 1).Value2 = "产品类别分布"
$sheet5.Cells.Item($row5, 1).Font.Bold = $true
$sheet5.Cells.Item($row5, 2).Value2 = "客户数"
$sheet5.Cells.Item($row5, 2).Font.Bold = $true
$row5++

$catDist = $allCustomers | Group-Object { $_.Category } | Sort-Object Count -Descending
foreach ($cd in $catDist) {
    $name = $cd.Name; if (-not $name) { $name = "(未分类)" }
    $sheet5.Cells.Item($row5, 1).Value2 = $name
    $sheet5.Cells.Item($row5, 2).Value2 = $cd.Count
    $row5++
}

$sheet5.UsedRange.EntireColumn.AutoFit() | Out-Null
Write-Output "Sheet '数据统计' created"

# ========== Save ==========
$outputPath = "D:\project\data-processing\成交客户整理_按国家产品分类.xlsx"
# Remove old file if exists
if (Test-Path $outputPath) {
    Remove-Item $outputPath -Force
}
$outWorkbook.SaveAs($outputPath, 51)  # xlOpenXMLWorkbook
$outWorkbook.Close($false)
$workbook.Close($false)
$excel.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null

Write-Output "`n============================================"
Write-Output "DONE! File: $outputPath"
Write-Output "============================================"
Write-Output "Total customers: $($allCustomers.Count)"
Write-Output "Countries: $totalCountries"
Write-Output "Product categories: $totalCategories"
