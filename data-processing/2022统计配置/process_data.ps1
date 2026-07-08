# ============================================
# Data Processing Script
# Extract completed customers, organize by country & product category
# ============================================

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

$srcPath = "D:\project\data-processing\2022配置统计表.xlsx"
$workbook = $excel.Workbooks.Open($srcPath)

# ============================================
# Helper function to read sheet into array
# ============================================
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
        if ($hasData) {
            $data += ,$rowData
        }
    }
    return $data
}

# ============================================
# Read all relevant sheets
# ============================================
Write-Output "Reading sheets..."

# Sheet 1: 20-22年成交客户列表
$data_20_22 = Read-Sheet "20-22年成交客户列表"

# Sheet 2-4: 23/24/25年成交列表
$data_2023 = Read-Sheet "23年成交列表"
$data_2024 = Read-Sheet "2024年成交列表"
$data_2025 = Read-Sheet "2025成交列表"

# Sheet 5: 成交电话列表
$data_phone = Read-Sheet "成交电话列表"

# Sheet 6-7: 皮革总, 包装食品 (need to filter for 成交)
$data_leather = Read-Sheet "皮革总"
$data_food = Read-Sheet "包装食品"

Write-Output "All sheets read successfully."
Write-Output ""

# ============================================
# Normalize all data into unified format
# ============================================
$allCustomers = [System.Collections.ArrayList]::new()

# Columns for unified format:
# 序号, 国家, 联系人, 邮箱, 电话, 公司名称, 地址/网址, 产品, 产品类别, 行业, 来源年份, 来源表

# --- Process 20-22年成交客户列表 ---
# Headers at row 0: 国家, 联系人, 邮箱, 电话, 企业名称, 网址, 地址, 产品, 次数, 金额美元, 人民币, 采购额, 利润, 利润率
for ($i = 1; $i -lt $data_20_22.Count; $i++) {
    $row = $data_20_22[$i]
    $country = $row[0].Trim()
    $contact = $row[1].Trim()
    $email = $row[2].Trim()
    $phone = $row[3].Trim()
    $company = $row[4].Trim()
    $website = $row[5].Trim()
    $address = $row[6].Trim()
    $product = $row[7].Trim()

    if (-not $country) { continue }

    $entry = @{
        序号 = 0
        国家 = $country
        联系人 = $contact
        邮箱 = $email
        电话 = $phone
        公司名称 = $company
        地址网址 = if ($website) { $website } else { $address }
        产品 = $product
        产品类别 = ""
        行业 = ""
        来源年份 = "20-22"
        来源表 = "20-22年成交客户列表"
    }
    [void]$allCustomers.Add($entry)
}

Write-Output "Extracted $($allCustomers.Count) records from 20-22年成交客户列表"

# --- Process 23年成交列表 ---
# Row 0 is header, Row 1 is sub-header, data starts from Row 2
# Cols: 客户(1), 业务(2), 下单日期(3), 客户名字(4), 国家(5), 联系方式(6), 下单产品(7), 产品分类(8), 行业(9), ...
$count_before = $allCustomers.Count
for ($i = 1; $i -lt $data_2023.Count; $i++) {
    $row = $data_2023[$i]
    $country = $row[4].Trim()
    $customerName = $row[3].Trim()
    if (-not $customerName) { $customerName = $row[0].Trim() }
    $contactInfo = $row[5].Trim()  # Contains company, email, phone mixed
    $product = $row[6].Trim()
    $productCategory = $row[7].Trim()
    $industry = $row[8].Trim()
    $salesPerson = $row[1].Trim()
    $orderDate = $row[2].Trim()

    if (-not $country -and -not $customerName) { continue }

    # Try to extract email from contact info
    $email = ""
    if ($contactInfo -match '[\w\.\-]+@[\w\.\-]+\.\w+') {
        $email = ($Matches[0]).Trim()
    }
    # Try to extract phone
    $phone = ""
    if ($contactInfo -match '(?:\+?\d{1,3}[-.\s]?)?\(?\d{2,4}\)?[-.\s]?\d{2,4}[-.\s]?\d{2,9}') {
        $phone = ($Matches[0]).Trim()
    }

    $entry = @{
        序号 = 0
        国家 = $country
        联系人 = $customerName
        邮箱 = $email
        电话 = $phone
        公司名称 = ""
        地址网址 = $contactInfo
        产品 = $product
        产品类别 = $productCategory
        行业 = $industry
        来源年份 = "2023"
        来源表 = "23年成交列表"
    }
    [void]$allCustomers.Add($entry)
}
Write-Output "Extracted $($allCustomers.Count - $count_before) records from 23年成交列表"

# --- Process 2024年成交列表 (same format) ---
$count_before = $allCustomers.Count
for ($i = 1; $i -lt $data_2024.Count; $i++) {
    $row = $data_2024[$i]
    $country = $row[4].Trim()
    $customerName = $row[3].Trim()
    if (-not $customerName) { $customerName = $row[0].Trim() }
    $contactInfo = $row[5].Trim()
    $product = $row[6].Trim()
    $productCategory = $row[7].Trim()
    $industry = $row[8].Trim()
    $salesPerson = $row[1].Trim()
    $orderDate = $row[2].Trim()

    if (-not $country -and -not $customerName -and -not $product) { continue }

    $email = ""
    if ($contactInfo -match '[\w\.\-]+@[\w\.\-]+\.\w+') {
        $email = ($Matches[0]).Trim()
    }
    $phone = ""
    if ($contactInfo -match '(?:\+?\d{1,3}[-.\s]?)?\(?\d{2,4}\)?[-.\s]?\d{2,4}[-.\s]?\d{2,9}') {
        $phone = ($Matches[0]).Trim()
    }

    $entry = @{
        序号 = 0
        国家 = $country
        联系人 = $customerName
        邮箱 = $email
        电话 = $phone
        公司名称 = $contactInfo
        地址网址 = ""
        产品 = $product
        产品类别 = $productCategory
        行业 = $industry
        来源年份 = "2024"
        来源表 = "2024年成交列表"
    }
    [void]$allCustomers.Add($entry)
}
Write-Output "Extracted $($allCustomers.Count - $count_before) records from 2024年成交列表"

# --- Process 2025成交列表 (same format) ---
$count_before = $allCustomers.Count
for ($i = 1; $i -lt $data_2025.Count; $i++) {
    $row = $data_2025[$i]
    $country = $row[4].Trim()
    $customerName = $row[3].Trim()
    if (-not $customerName) { $customerName = $row[0].Trim() }
    $contactInfo = $row[5].Trim()
    $product = $row[6].Trim()
    $productCategory = $row[7].Trim()
    $industry = $row[8].Trim()
    $salesPerson = $row[1].Trim()
    $orderDate = $row[2].Trim()

    if (-not $country -and -not $customerName -and -not $product) { continue }

    $email = ""
    if ($contactInfo -match '[\w\.\-]+@[\w\.\-]+\.\w+') {
        $email = ($Matches[0]).Trim()
    }
    $phone = ""
    if ($contactInfo -match '(?:\+?\d{1,3}[-.\s]?)?\(?\d{2,4}\)?[-.\s]?\d{2,4}[-.\s]?\d{2,9}') {
        $phone = ($Matches[0]).Trim()
    }

    $entry = @{
        序号 = 0
        国家 = $country
        联系人 = $customerName
        邮箱 = $email
        电话 = $phone
        公司名称 = $contactInfo
        地址网址 = ""
        产品 = $product
        产品类别 = $productCategory
        行业 = $industry
        来源年份 = "2025"
        来源表 = "2025成交列表"
    }
    [void]$allCustomers.Add($entry)
}
Write-Output "Extracted $($allCustomers.Count - $count_before) records from 2025成交列表"

# --- Process 成交电话列表 ---
# Cols: 国家(1), 联系人(2), 邮箱(3), 年份(4), 产品(5), 公司信息(6), 备注(7)
$count_before = $allCustomers.Count
for ($i = 1; $i -lt $data_phone.Count; $i++) {
    $row = $data_phone[$i]
    $country = $row[0].Trim()
    $contact = $row[1].Trim()
    $email = $row[2].Trim()
    $year = $row[3].Trim()
    $product = $row[4].Trim()
    $companyInfo = $row[5].Trim()
    $notes = $row[6].Trim()

    if (-not $country -and -not $contact) { continue }

    $entry = @{
        序号 = 0
        国家 = $country
        联系人 = $contact
        邮箱 = $email
        电话 = ""
        公司名称 = $companyInfo
        地址网址 = ""
        产品 = $product
        产品类别 = ""
        行业 = ""
        来源年份 = $year
        来源表 = "成交电话列表"
    }
    [void]$allCustomers.Add($entry)
}
Write-Output "Extracted $($allCustomers.Count - $count_before) records from 成交电话列表"

# --- Process 皮革总 (only rows with 等级=成交) ---
# Cols: 时间(1), 国家(2), 联系人(3), 邮箱(4), 电话(5), 公司(6), 产品(7), 星级(8), 项目(9), 报价(10), 同行(11), 供应商(12), 备注(13), 等级(14)
$count_before = $allCustomers.Count
for ($i = 1; $i -lt $data_leather.Count; $i++) {
    $row = $data_leather[$i]
    $level = $row[13].Trim()

    # Only take rows marked as "成交"
    if ($level -ne "成交") { continue }

    $time = $row[0].Trim()
    $country = $row[1].Trim()
    $contact = $row[2].Trim()
    $email = $row[3].Trim()
    $phone = $row[4].Trim()
    $company = $row[5].Trim()
    $product = $row[6].Trim()
    $notes = $row[12].Trim()

    if (-not $country -and -not $contact) { continue }

    $entry = @{
        序号 = 0
        国家 = $country
        联系人 = $contact
        邮箱 = $email
        电话 = $phone
        公司名称 = $company
        地址网址 = ""
        产品 = $product
        产品类别 = "皮革"
        行业 = "皮革"
        来源年份 = $time
        来源表 = "皮革总"
    }
    [void]$allCustomers.Add($entry)
}
Write-Output "Extracted $($allCustomers.Count - $count_before) records from 皮革总 (成交)"

# --- Process 包装食品 (only rows with 等级=成交) ---
# Same format as 皮革总
$count_before = $allCustomers.Count
for ($i = 1; $i -lt $data_food.Count; $i++) {
    $row = $data_food[$i]
    $level = $row[13].Trim()

    # Only take rows marked as "成交" or "1"
    if ($level -ne "成交" -and $level -ne "1") { continue }

    $time = $row[0].Trim()
    $country = $row[1].Trim()
    $contact = $row[2].Trim()
    $email = $row[3].Trim()
    $phone = $row[4].Trim()
    $company = $row[5].Trim()
    $product = $row[6].Trim()
    $notes = $row[12].Trim()

    if (-not $country -and -not $contact) { continue }

    $entry = @{
        序号 = 0
        国家 = $country
        联系人 = $contact
        邮箱 = $email
        电话 = $phone
        公司名称 = $company
        地址网址 = ""
        产品 = $product
        产品类别 = "包装食品"
        行业 = "包装食品"
        来源年份 = $time
        来源表 = "包装食品"
    }
    [void]$allCustomers.Add($entry)
}
Write-Output "Extracted $($allCustomers.Count - $count_before) records from 包装食品 (成交/1)"

Write-Output ""
Write-Output "============================================"
Write-Output "Total records extracted: $($allCustomers.Count)"
Write-Output "============================================"

# ============================================
# Clean up country names (standardize)
# ============================================
$countryMap = @{
    "俄罗斯" = "俄罗斯"
    "俄国" = "俄罗斯"
    "美国" = "美国"
    "阿联酋" = "阿联酋"
    "印度" = "印度"
    "越南" = "越南"
    "越南老客户" = "越南"
    "印尼" = "印尼"
    "印度尼西亚" = "印尼"
    "智利" = "智利"
    "英国" = "英国"
    "阿富汗" = "阿富汗"
    "马达加斯加" = "马达加斯加"
    "以色列" = "以色列"
    "伊拉克" = "伊拉克"
    "伊朗" = "伊朗"
    "土耳其" = "土耳其"
    "巴基斯坦" = "巴基斯坦"
    "孟加拉" = "孟加拉"
    "巴西" = "巴西"
    "墨西哥" = "墨西哥"
    "阿根廷" = "阿根廷"
    "哥伦比亚" = "哥伦比亚"
    "秘鲁" = "秘鲁"
    "南非" = "南非"
    "埃及" = "埃及"
    "尼日利亚" = "尼日利亚"
    "肯尼亚" = "肯尼亚"
    "乌兹别克斯坦" = "乌兹别克斯坦"
    "哈萨克斯坦" = "哈萨克斯坦"
    "韩国" = "韩国"
    "日本" = "日本"
    "泰国" = "泰国"
    "马来西亚" = "马来西亚"
    "菲律宾" = "菲律宾"
    "澳大利亚" = "澳大利亚"
    "加拿大" = "加拿大"
    "德国" = "德国"
    "法国" = "法国"
    "意大利" = "意大利"
    "西班牙" = "西班牙"
    "葡萄牙" = "葡萄牙"
    "荷兰" = "荷兰"
    "比利时" = "比利时"
    "波兰" = "波兰"
    "立陶宛" = "立陶宛"
    "乌克兰" = "乌克兰"
    "匈牙利" = "匈牙利"
    "罗马尼亚" = "罗马尼亚"
    "保加利亚" = "保加利亚"
    "希腊" = "希腊"
    "塞浦路斯" = "塞浦路斯"
    "黎巴嫩" = "黎巴嫩"
    "约旦" = "约旦"
    "沙特" = "沙特"
    "阿曼" = "阿曼"
    "科威特" = "科威特"
    "卡塔尔" = "卡塔尔"
    "巴林" = "巴林"
    "摩洛哥" = "摩洛哥"
    "突尼斯" = "突尼斯"
    "阿尔及利亚" = "阿尔及利亚"
    "利比亚" = "利比亚"
    "埃塞俄比亚" = "埃塞俄比亚"
    "坦桑尼亚" = "坦桑尼亚"
    "加纳" = "加纳"
    "科特迪瓦" = "科特迪瓦"
    "新加坡" = "新加坡"
    "新西兰" = "新西兰"
    "斐济" = "斐济"
    "白俄罗斯" = "白俄罗斯"
    "塞尔维亚" = "塞尔维亚"
    "克罗地亚" = "克罗地亚"
    "斯洛文尼亚" = "斯洛文尼亚"
    "斯洛伐克" = "斯洛伐克"
    "捷克" = "捷克"
    "奥地利" = "奥地利"
    "瑞士" = "瑞士"
    "瑞典" = "瑞典"
    "挪威" = "挪威"
    "丹麦" = "丹麦"
    "芬兰" = "芬兰"
    "爱尔兰" = "爱尔兰"
    "波多黎各" = "波多黎各"
    "多米尼加" = "多米尼加"
    "哥斯达黎加" = "哥斯达黎加"
    "巴拿马" = "巴拿马"
    "危地马拉" = "危地马拉"
    "厄瓜多尔" = "厄瓜多尔"
    "玻利维亚" = "玻利维亚"
    "乌拉圭" = "乌拉圭"
    "巴拉圭" = "巴拉圭"
    "委内瑞拉" = "委内瑞拉"
    "缅甸" = "缅甸"
    "柬埔寨" = "柬埔寨"
    "老挝" = "老挝"
    "尼泊尔" = "尼泊尔"
    "斯里兰卡" = "斯里兰卡"
    "格鲁吉亚" = "格鲁吉亚"
    "亚美尼亚" = "亚美尼亚"
    "阿塞拜疆" = "阿塞拜疆"
}

foreach ($entry in $allCustomers) {
    $country = $entry['国家']
    if ($countryMap.ContainsKey($country)) {
        $entry['国家'] = $countryMap[$country]
    }
}

# ============================================
# Group by Country -> Product Category
# ============================================
Write-Output "`n============================================"
Write-Output "GROUPED SUMMARY (by Country & Product Category)"
Write-Output "============================================"

$byCountryProduct = $allCustomers | Group-Object { "$($_.'国家')|$($_.'产品类别')" } | Sort-Object Name

foreach ($group in $byCountryProduct) {
    $parts = $group.Name -split '\|'
    $country = $parts[0]
    $category = $parts[1]
    if (-not $country) { $country = "(未知国家)" }
    if (-not $category) { $category = "(未分类)" }
    Write-Output "  $country / $category : $($group.Count) 条"
}

# ============================================
# Create output Excel workbook
# ============================================
Write-Output "`nCreating output file..."

$outWorkbook = $excel.Workbooks.Add()
$outWorkbook.Sheets.Item(1).Name = "汇总-全部成交客户"

# ============================================
# Sheet 1: All customers
# ============================================
$sheet1 = $outWorkbook.Sheets.Item(1)
$headers = @("序号", "国家", "产品类别", "行业", "联系人", "邮箱", "电话", "公司名称", "地址/网址", "产品", "来源年份", "来源表")

# Write headers
for ($c = 0; $c -lt $headers.Count; $c++) {
    $sheet1.Cells.Item(1, $c + 1) = $headers[$c]
    $sheet1.Cells.Item(1, $c + 1).Font.Bold = $true
}

# Sort by country then product category
$sorted = $allCustomers | Sort-Object { "$($_.'国家')$($_.'产品类别')$($_.'联系人')" }

$row = 2
foreach ($entry in $sorted) {
    $sheet1.Cells.Item($row, 1) = $row - 1
    $sheet1.Cells.Item($row, 2) = $entry['国家']
    $sheet1.Cells.Item($row, 3) = $entry['产品类别']
    $sheet1.Cells.Item($row, 4) = $entry['行业']
    $sheet1.Cells.Item($row, 5) = $entry['联系人']
    $sheet1.Cells.Item($row, 6) = $entry['邮箱']
    $sheet1.Cells.Item($row, 7) = $entry['电话']
    $sheet1.Cells.Item($row, 8) = $entry['公司名称']
    $sheet1.Cells.Item($row, 9) = $entry['地址网址']
    $sheet1.Cells.Item($row, 10) = $entry['产品']
    $sheet1.Cells.Item($row, 11) = $entry['来源年份']
    $sheet1.Cells.Item($row, 12) = $entry['来源表']
    $row++
}

# Auto-fit columns
$usedRange1 = $sheet1.UsedRange
$usedRange1.EntireColumn.AutoFit() | Out-Null

Write-Output "Sheet '汇总-全部成交客户' created with $($row-2) rows"

# ============================================
# Sheet 2: By Country
# ============================================
$sheet2 = $outWorkbook.Sheets.Add()
$sheet2.Name = "按国家汇总"

$sheet2.Cells.Item(1, 1) = "序号"
$sheet2.Cells.Item(1, 2) = "国家"
$sheet2.Cells.Item(1, 3) = "客户数量"
$sheet2.Cells.Item(1, 4) = "产品类别"
$sheet2.Cells.Item(1, 5) = "客户列表"
$sheet2.Cells.Item(1, 6) = "联系方式"
for ($c = 1; $c -le 6; $c++) {
    $sheet2.Cells.Item(1, $c).Font.Bold = $true
}

$byCountry = $allCustomers | Group-Object '国家' | Sort-Object { $_.Name }
$row2 = 2
$seq = 1
foreach ($countryGroup in $byCountry) {
    if (-not $countryGroup.Name) { continue }

    # Get unique product categories
    $categories = ($countryGroup.Group | ForEach-Object { $_['产品类别'] } | Where-Object { $_ } | Sort-Object -Unique) -join ", "
    # Get customer names
    $customerNames = ($countryGroup.Group | ForEach-Object { $_['联系人'] } | Where-Object { $_ } | Sort-Object -Unique) -join "; "
    # Get contacts
    $contacts = ($countryGroup.Group | ForEach-Object {
        $parts = @()
        if ($_['邮箱']) { $parts += "邮箱:" + $_['邮箱'] }
        if ($_['电话']) { $parts += "电话:" + $_['电话'] }
        $parts -join " | "
    } | Where-Object { $_ } | Select-Object -First 5) -join "; "

    $sheet2.Cells.Item($row2, 1) = $seq++
    $sheet2.Cells.Item($row2, 2) = $countryGroup.Name
    $sheet2.Cells.Item($row2, 3) = $countryGroup.Count
    $sheet2.Cells.Item($row2, 4) = $categories
    $sheet2.Cells.Item($row2, 5) = $customerNames
    $sheet2.Cells.Item($row2, 6) = $contacts
    $row2++
}
$sheet2.UsedRange.EntireColumn.AutoFit() | Out-Null
Write-Output "Sheet '按国家汇总' created with $($row2-2) countries"

# ============================================
# Sheet 3: By Product Category
# ============================================
$sheet3 = $outWorkbook.Sheets.Add()
$sheet3.Name = "按产品类别汇总"

$sheet3.Cells.Item(1, 1) = "序号"
$sheet3.Cells.Item(1, 2) = "产品类别"
$sheet3.Cells.Item(1, 3) = "客户数量"
$sheet3.Cells.Item(1, 4) = "涉及国家"
$sheet3.Cells.Item(1, 5) = "客户列表"
$sheet3.Cells.Item(1, 6) = "产品列表"
for ($c = 1; $c -le 6; $c++) {
    $sheet3.Cells.Item(1, $c).Font.Bold = $true
}

$byProduct = $allCustomers | Group-Object '产品类别' | Sort-Object { $_.Name }
$row3 = 2
$seq3 = 1
foreach ($prodGroup in $byProduct) {
    $catName = $prodGroup.Name
    if (-not $catName) { $catName = "(未分类)" }

    $countries = ($prodGroup.Group | ForEach-Object { $_['国家'] } | Where-Object { $_ } | Sort-Object -Unique) -join ", "
    $customerNames = ($prodGroup.Group | ForEach-Object { $_['联系人'] } | Where-Object { $_ } | Sort-Object -Unique) -join "; "
    $products = ($prodGroup.Group | ForEach-Object { $_['产品'] } | Where-Object { $_ } | Sort-Object -Unique) -join "; "

    $sheet3.Cells.Item($row3, 1) = $seq3++
    $sheet3.Cells.Item($row3, 2) = $catName
    $sheet3.Cells.Item($row3, 3) = $prodGroup.Count
    $sheet3.Cells.Item($row3, 4) = $countries
    $sheet3.Cells.Item($row3, 5) = $customerNames
    $sheet3.Cells.Item($row3, 6) = $products
    $row3++
}
$sheet3.UsedRange.EntireColumn.AutoFit() | Out-Null
Write-Output "Sheet '按产品类别汇总' created with $($row3-2) categories"

# ============================================
# Sheet 4: Detail by Country -> Product Category
# ============================================
$sheet4 = $outWorkbook.Sheets.Add()
$sheet4.Name = "国家-产品类别明细"

$detailHeaders = @("序号", "国家", "产品类别", "联系人", "邮箱", "电话", "公司名称", "产品", "行业", "来源表")
for ($c = 0; $c -lt $detailHeaders.Count; $c++) {
    $sheet4.Cells.Item(1, $c + 1) = $detailHeaders[$c]
    $sheet4.Cells.Item(1, $c + 1).Font.Bold = $true
}

# Sort by country -> product category
$sortedDetail = $allCustomers | Sort-Object { "$($_.'国家')|$($_.'产品类别')|$($_.'联系人')" }
$row4 = 2
$seq4 = 1
foreach ($entry in $sortedDetail) {
    $sheet4.Cells.Item($row4, 1) = $seq4++
    $sheet4.Cells.Item($row4, 2) = $entry['国家']
    $sheet4.Cells.Item($row4, 3) = $entry['产品类别']
    $sheet4.Cells.Item($row4, 4) = $entry['联系人']
    $sheet4.Cells.Item($row4, 5) = $entry['邮箱']
    $sheet4.Cells.Item($row4, 6) = $entry['电话']
    $sheet4.Cells.Item($row4, 7) = $entry['公司名称']
    $sheet4.Cells.Item($row4, 8) = $entry['产品']
    $sheet4.Cells.Item($row4, 9) = $entry['行业']
    $sheet4.Cells.Item($row4, 10) = $entry['来源表']
    $row4++
}
$sheet4.UsedRange.EntireColumn.AutoFit() | Out-Null
Write-Output "Sheet '国家-产品类别明细' created with $($row4-2) rows"

# ============================================
# Save
# ============================================
$outputPath = "D:\project\data-processing\成交客户整理_按国家产品分类.xlsx"
$outWorkbook.SaveAs($outputPath, 51)  # 51 = xlOpenXMLWorkbook
$outWorkbook.Close($false)
$workbook.Close($false)
$excel.Quit()

[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null

Write-Output "`n============================================"
Write-Output "DONE! Output saved to: $outputPath"
Write-Output "============================================"
Write-Output ""
Write-Output "Summary:"
Write-Output "  Total customers extracted: $($allCustomers.Count)"
Write-Output "  Countries: $(($allCustomers | ForEach-Object { $_['国家'] } | Where-Object { $_ } | Sort-Object -Unique).Count)"
Write-Output "  Product categories: $(($allCustomers | ForEach-Object { $_['产品类别'] } | Where-Object { $_ } | Sort-Object -Unique).Count)"
