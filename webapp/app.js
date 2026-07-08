const state = {
  rows: [],
  processed: [],
  filter: "all",
  availableDates: [],
  dateColumns: [],
  selectedDate: "",
  selectedImageFile: null,
  imageLead: null,
  enriching: false,
  stopEnrich: false,
};

const columnAliases = {
  employee: ["员工", "员工姓名", "业务员", "销售", "负责人", "跟进人", "客户经理", "employee", "sales", "owner"],
  contact_person: ["姓名", "名字", "联系人", "核心联系人", "主要联系人", "contact_person", "name", "customer", "客户", "客户名", "客户姓名"],
  phone: ["电话", "联系电话", "联系方式", "手机号", "手机号码", "手机", "WhatsApp", "Whatsapp", "phone", "mobile", "tel"],
  email: ["邮箱", "邮件", "电子邮箱", "Email", "email", "mail"],
  country: ["国家", "地区", "country", "region"],
  company_name: ["公司", "公司名", "公司名称", "公司信息", "客户公司", "company", "company_name"],
  address: ["地址", "公司地址", "详细地址", "address"],
  notes: ["备注", "说明", "跟进情况", "跟进记录", "notes", "comment", "message"],
  source_table: ["来源", "客户来源", "渠道", "source", "source_table"],
  main_product: ["意向购买机器", "意向购买的机器", "意向产品", "产品", "需求产品", "主要产品", "推荐主推产品", "main_product", "product"],
  transaction_amount: ["成交金额", "金额", "总分", "transaction_amount", "amount"],
  transaction_date: ["成交日期", "日期", "时间", "添加时间", "创建时间", "录入时间", "登记时间", "跟进日期", "提交时间", "transaction_date", "date", "__detected_date"],
};

const els = {
  dropZone: document.querySelector("#dropZone"),
  fileInput: document.querySelector("#fileInput"),
  chooseFileBtn: document.querySelector("#chooseFileBtn"),
  exportBtn: document.querySelector("#exportBtn"),
  employeeName: document.querySelector("#employeeName"),
  enrichAllBtn: document.querySelector("#enrichAllBtn"),
  stopEnrichBtn: document.querySelector("#stopEnrichBtn"),
  enrichStatus: document.querySelector("#enrichStatus"),
  fileMeta: document.querySelector("#fileMeta"),
  resultsBody: document.querySelector("#resultsBody"),
  pipelineStatus: document.querySelector("#pipelineStatus"),
  metricTotal: document.querySelector("#metricTotal"),
  metricValid: document.querySelector("#metricValid"),
  metricQualified: document.querySelector("#metricQualified"),
  metricScore: document.querySelector("#metricScore"),
  metricReview: document.querySelector("#metricReview"),
  replyInput: document.querySelector("#replyInput"),
  checkReplyBtn: document.querySelector("#checkReplyBtn"),
  fillReplyBtn: document.querySelector("#fillReplyBtn"),
  replyChecklist: document.querySelector("#replyChecklist"),
  replyScore: document.querySelector("#replyScore"),
  detailDrawer: document.querySelector("#detailDrawer"),
  closeDrawerBtn: document.querySelector("#closeDrawerBtn"),
  enrichProgressContainer: document.querySelector("#enrichProgressContainer"),
  enrichProgressFill: document.querySelector("#enrichProgressFill"),
  enrichProgressText: document.querySelector("#enrichProgressText"),
  previewModal: document.querySelector("#previewModal"),
  closePreviewBtn: document.querySelector("#closePreviewBtn"),
  cancelPreviewBtn: document.querySelector("#cancelPreviewBtn"),
  confirmExportBtn: document.querySelector("#confirmExportBtn"),
  previewTableBody: document.querySelector("#previewTableBody"),
  dateSelect: document.querySelector("#dateSelect"),
  dateInput: document.querySelector("#dateInput"),
  dateMeta: document.querySelector("#dateMeta"),
  imageDropZone: document.querySelector("#imageDropZone"),
  imageInput: document.querySelector("#imageInput"),
  chooseImageBtn: document.querySelector("#chooseImageBtn"),
  analyzeImageBtn: document.querySelector("#analyzeImageBtn"),
  addImageLeadBtn: document.querySelector("#addImageLeadBtn"),
  imagePreview: document.querySelector("#imagePreview"),
  imageStatus: document.querySelector("#imageStatus"),
  imageTextInput: document.querySelector("#imageTextInput"),
  imgPerson: document.querySelector("#imgPerson"),
  imgCompany: document.querySelector("#imgCompany"),
  imgPhone: document.querySelector("#imgPhone"),
  imgEmail: document.querySelector("#imgEmail"),
  searchTaskList: document.querySelector("#searchTaskList"),
  copySearchBtn: document.querySelector("#copySearchBtn"),
  collectBtn: document.querySelector("#collectBtn"),
  collectStatus: document.querySelector("#collectStatus"),
  collectResult: document.querySelector("#collectResult"),
  fbCard: document.querySelector("#fbCard"),
  fbPanel: document.querySelector("#fbPanel"),
  whatsappCard: document.querySelector("#whatsappCard"),
  whatsappPanel: document.querySelector("#whatsappPanel"),
  whatsappList: document.querySelector("#whatsappList"),
  whatsappMsgInput: document.querySelector("#whatsappMsgInput"),
  openWhatsappBtn: document.querySelector("#openWhatsappBtn"),
  copyWhatsappBtn: document.querySelector("#copyWhatsappBtn"),
  emailCard: document.querySelector("#emailCard"),
  emailPanel: document.querySelector("#emailPanel"),
  emailLangSelect: document.querySelector("#emailLangSelect"),
  emailList: document.querySelector("#emailList"),
  emailPreview: document.querySelector("#emailPreview"),
  openGmailBtn: document.querySelector("#openGmailBtn"),
  copyEmailBtn: document.querySelector("#copyEmailBtn"),
  sopInput: document.querySelector("#sopInput"),
  saveSopBtn: document.querySelector("#saveSopBtn"),
  sopStatus: document.querySelector("#sopStatus"),
  msgInput: document.querySelector("#msgInput"),
  triageBtn: document.querySelector("#triageBtn"),
  triageStatus: document.querySelector("#triageStatus"),
  triageResult: document.querySelector("#triageResult"),
  humanQueueWrap: document.querySelector("#humanQueueWrap"),
  humanQueue: document.querySelector("#humanQueue"),
};

const SOP_KEY = "baileno_sop_text";
const EMPLOYEE_KEY = "baileno_employee_name";

function normalizeKey(key) {
  return String(key || "").trim().toLowerCase().replace(/\s+/g, "_");
}

function getValue(row, field) {
  const aliases = columnAliases[field] || [field];
  for (const alias of aliases) {
    if (row[alias] !== undefined && String(row[alias]).trim() !== "") return row[alias];
    const normalizedAlias = normalizeKey(alias);
    const foundKey = Object.keys(row).find((key) => normalizeKey(key) === normalizedAlias);
    if (foundKey && String(row[foundKey]).trim() !== "") return row[foundKey];
  }
  return "";
}

function standardizeRow(row) {
  const record = {};
  Object.keys(columnAliases).forEach((field) => {
    record[field] = String(getValue(row, field) ?? "").trim();
  });
  record.detected_date = normalizeDateValue(row.__detected_date || record.transaction_date || detectDateInRow(row));
  return record;
}

function normalizeDateValue(value) {
  const raw = String(value || "").trim();
  if (!raw) return "";
  const isoMatch = raw.match(/(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})/);
  if (isoMatch) {
    const [, y, m, d] = isoMatch;
    return `${y}-${m.padStart(2, "0")}-${d.padStart(2, "0")}`;
  }
  const slashMatch = raw.match(/(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})/);
  if (slashMatch) {
    const [, a, b, yRaw] = slashMatch;
    const y = yRaw.length === 2 ? `20${yRaw}` : yRaw;
    return `${y}-${a.padStart(2, "0")}-${b.padStart(2, "0")}`;
  }
  const parsed = new Date(raw);
  if (!Number.isNaN(parsed.getTime())) {
    const y = parsed.getFullYear();
    const m = String(parsed.getMonth() + 1).padStart(2, "0");
    const d = String(parsed.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }
  return "";
}

function detectDateInRow(row) {
  const dateHints = ["日期", "时间", "添加", "创建", "录入", "登记", "跟进", "date", "time", "created", "added", "submit"];
  const key = Object.keys(row).find((item) => dateHints.some((hint) => normalizeKey(item).includes(normalizeKey(hint))));
  return key ? row[key] : "";
}

function parseCsv(text) {
  const rows = [];
  let cell = "";
  let row = [];
  let inQuotes = false;

  for (let i = 0; i < text.length; i += 1) {
    const char = text[i];
    const next = text[i + 1];
    if (char === '"' && inQuotes && next === '"') {
      cell += '"';
      i += 1;
    } else if (char === '"') {
      inQuotes = !inQuotes;
    } else if ((char === "," || char === "\t") && !inQuotes) {
      row.push(cell);
      cell = "";
    } else if ((char === "\n" || char === "\r") && !inQuotes) {
      if (char === "\r" && next === "\n") i += 1;
      row.push(cell);
      if (row.some((value) => value.trim() !== "")) rows.push(row);
      row = [];
      cell = "";
    } else {
      cell += char;
    }
  }
  row.push(cell);
  if (row.some((value) => value.trim() !== "")) rows.push(row);

  const headers = rows.shift()?.map((header) => header.trim().replace(/^\uFEFF/, "")) || [];
  return rows.map((values) => {
    const obj = {};
    headers.forEach((header, index) => {
      obj[header] = values[index] || "";
    });
    return obj;
  });
}

function classify(record) {
  const company = record.company_name;
  const email = record.email.toLowerCase();
  const address = record.address;
  const product = record.main_product;
  const notes = record.notes;
  const amount = Number(String(record.transaction_amount).replace(/[^\d.]/g, "")) || 0;
  const personalDomains = ["gmail.com", "yahoo.com", "hotmail.com", "outlook.com", "qq.com", "163.com", "icloud.com"];
  const domain = email.includes("@") ? email.split("@").pop() : "";
  const businessEmail = domain && !personalDomains.includes(domain);
  const knownLarge = ["kozha", "tannery", "leather", "duche", "law tanning", "sud leather", "akt"];
  const knownLargeMatch = knownLarge.some((item) => company.toLowerCase().includes(item));
  const hasCompany = company.length > 3;
  const hasAddress = address.length > 5;
  const hasBuyingSignal = /询价|报价|采购|新线|urgent|quote|price|buy|needs/i.test(`${product} ${notes}`);

  if (!hasCompany) return ["低", "无公司名称或公开主体信息不足"];
  if (knownLargeMatch) return ["高", "公司名称匹配行业重点客户"];
  if ((businessEmail && hasAddress && hasBuyingSignal) || amount >= 5000) return ["高", "企业邮箱/地址/需求信号完整"];
  if (businessEmail || hasAddress || hasBuyingSignal) return ["中", "有公司名和部分商业信号"];
  return ["低", "有公司名但信息不足，需要先轻触达"];
}

function scoreRecord(record, classification) {
  let score = 50;
  const productText = `${record.main_product} ${record.notes}`;
  // 更新为用户的产品关键词：自动贩卖机、瓶装三合一、直线型
  const highMatch = ["自动贩卖机", "vending", "贩卖机", "vender", "瓶装", "bottle", "三合一", "3 in 1", "直线型", "linear", "饮料机", "beverage"];
  const unrelated = ["房产", "旅游", "医疗", "教育", "金融", "保险", "律师", "咨询"];
  const premiumMarkets = ["美国", "德国", "法国", "英国", "意大利", "加拿大", "荷兰", "西班牙", "澳大利亚", "日本", "新加坡", "香港"];

  if (highMatch.some((keyword) => productText.includes(keyword))) score += 20;
  if (classification === "高") score += 10;
  if (premiumMarkets.includes(record.country)) score += 5;
  if (/采购|询价|报价|urgent|quote|price|buy|需要|want|looking/i.test(productText)) score += 8;
  if (record.company_name && record.email) score += 6;
  if (unrelated.some((keyword) => productText.includes(keyword))) score -= 30;
  if (["阿富汗", "伊朗", "叙利亚", "朝鲜", "苏丹"].includes(record.country)) score -= 20;

  return Math.max(0, Math.min(100, score));
}

function scoreWithCollected(record, collected) {
  /**
   * 基于 MAN 的分数计算 — M、A、N 是主要因素
   * 但即使 man，也要考虑产品匹配度等其他价值信号
   * 基础逻辑：
   * - M（购买力）：有钱吗？ → 30 分
   * - A（决策权）：能决策吗？ → 25 分
   * - N（需求）：有需求吗？ → 20 分
   * - 产品匹配：有相关产品兴趣吗？ → 补充 10 分
   * - 组合加分：M+A+N 配合 → 25 分
   */

  const man = record.MAN || "man";
  const hasM = man[0] === 'M';  // 有购买力（大写 M）
  const hasA = man[1] === 'A';  // 有决策权（大写 A）
  const hasN = man[2] === 'N';  // 有明确需求（大写 N）

  let score = 10;  // 基础分数（降低，让 MAN 的作用更明显）

  // 1. M - 购买力（30分）
  if (hasM) {
    score += 30;
  } else {
    score += 5;
  }

  // 2. A - 决策权（25分）
  if (hasA) {
    score += 25;
  } else {
    score += 4;
  }

  // 3. N - 明确需求（20分）
  if (hasN) {
    score += 20;
  } else {
    score += 3;
  }

  // 4. 组合加分 - M、A、N 配合（最高25分）
  if (hasM && hasA) score += 8;   // 既有钱又能决策
  if (hasM && hasN) score += 8;   // 既有钱又有需求
  if (hasA && hasN) score += 7;   // 既能决策又有需求
  if (hasM && hasA && hasN) score += 10;  // 三个都有：最优

  // 5. 产品匹配度（补充价值，即使 man 也可能有价值）
  const targetProducts = ["冰淇淋", "ice cream", "贩卖机", "vending", "饮料", "beverage", "三合一", "直线"];
  const mainProduct = (record.main_product || "").toLowerCase();
  const notes = (record.notes || "").toLowerCase();
  const productInterest = (collected?.product_interest || "").toLowerCase();
  const productMatch = targetProducts.some(p =>
    mainProduct.includes(p.toLowerCase()) || notes.includes(p.toLowerCase()) || productInterest.includes(p.toLowerCase())
  );
  if (productMatch) score += 10;

  // 6. 信息完整性加分
  if (collected?.website) score += 3;
  if (collected?.email && !collected.email.includes("qq.com")) score += 2;
  if (collected?.phone) score += 2;

  // 7. 风险检查（减分）
  const riskKeywords = ["scam", "fraud", "lawsuit", "停业", "破产", "诈骗", "倒闭"];
  const companyInfo = [record.company_name, record.main_product, collected?.summary || ""].join(" ").toLowerCase();
  if (riskKeywords.some(kw => companyInfo.includes(kw))) {
    score -= 30;
  }

  // 8. 查不到任何信息（减分但不致命）
  if (collected?.found === "no") {
    score -= 8;
  }

  return Math.max(0, Math.min(100, score));
}

function evaluateMan(record, classification, collected) {
  // 有 AI 数据时：优先用 AI 返回的 MAN，同时生成购买能力分析
  if (collected && !collected.__error) {
    // 优先用 AI 返回的 c.man（比如 "Man"、"mAN" 等）
    if (collected.man && /^[manMAN]{3}$/.test(collected.man)) {
      // 生成详细的购买能力分析（用于抽屉展示）
      const manAnalysis = analyzeMANScore(record, collected);
      record._manAnalysis = manAnalysis;
      return collected.man;
    }
  }

  // 初始导入时或 AI 没返回 MAN：基于表格数据简单判断
  const authority = /老板|总经理|经理|采购|负责人|owner|ceo|founder|director|manager|purchase|buyer/i.test(`${record.notes} ${record.contact_person}`) ? "A" : "a";

  // N = 有明确的采购信号（询价、报价、采购等强烈需求）
  // n = 只是有产品信息但无明确采购意图
  const strongNeedSignals = /询价|报价|采购|需要购买|想要|有意向|urgent|quote.*price|looking for|interested in buying|rfq|purchase order/i;
  const hasStrongNeed = strongNeedSignals.test(`${record.notes} ${record.main_product}`);
  const need = hasStrongNeed ? "N" : "n";

  // 初始导入时 M 总是小写 m（等查完 AI 再更新）
  const money = "m";

  return `${money}${authority}${need}`;
}

function valueClass(value) {
  return { "高": "high", "中": "mid", "低": "low" }[value] || "low";
}

// 把 AI 联网背调结果回写到客户行：区分人名/公司名，并采用 AI 判断的 MAN
function applyCollectedToRow(row, collected) {
  row.collected = collected || {};
  const c = row.collected;
  if (c.__error) return;
  // AI判断的MAN覆盖之前的粗判
  if (c.man && /^[manMAN]{3}$/.test(c.man)) row.MAN = c.man;
  // AI区分人名和公司名
  if (c.contact_person) {
    row.contact_person = c.contact_person;
  } else if (String(c.is_company).toLowerCase() === "yes" && c.biz_name) {
    // 之前误填进"客户"的其实是公司名 → 挪到公司列，客户名留空
    if (row.contact_person && !row.company_name) row.company_name = row.contact_person;
    row.contact_person = "";
  }
  if (c.biz_name && !row.company_name) row.company_name = c.biz_name;

  // 【新增】合并产品信息：AI 识别的产品需求
  if (c.product_interest && String(c.product_interest).trim()) {
    // 如果已有产品需求，则合并；如果没有，则用 AI 识别的结果
    if (row.main_product && String(row.main_product).trim()) {
      // 已有产品需求，检查是否需要补充
      const existing = String(row.main_product).toLowerCase();
      const aiProduct = String(c.product_interest).toLowerCase();
      if (!existing.includes(aiProduct.split(/[，|、 ]/)[0])) {
        // AI 识别的产品与已有的不重复，则合并
        row.main_product = `${row.main_product} / ${c.product_interest}`;
      }
    } else {
      // 没有产品需求，直接用 AI 识别的结果
      row.main_product = c.product_interest;
    }
  }

  // 【重要】AI 搜集后：重新评估 MAN，然后基于新 MAN 计算分数
  // 先用 AI 数据重新评估 MAN（会生成 _manAnalysis）
  const newMAN = evaluateMan(row, row.classification, c);
  row.MAN = newMAN;

  // 基于新的 MAN 计算分数
  row.score = scoreWithCollected(row, c);
  row.next_action = nextAction(row, row.classification, row.MAN);
}

function nextAction(record, classification, man) {
  if (classification === "高") return "深度背调 + 定制开发信";
  if (classification === "中") return "轻量背调 + 人工确认";
  if (record.phone && !record.company_name && !record.email) return "基础 SOP 话术";
  if (man.includes("N")) return "先询问数量/用途/交期";
  return "继续补充身份信息";
}

function buildReply(record) {
  const name = record.contact_person || "there";
  const product = record.main_product || "the machine";
  if (record.company_name) {
    return `Hi ${name}, thanks for your interest in ${product}. May I confirm your target capacity, delivery country, and whether this is for ${record.company_name}? Then our engineer can recommend the right model.`;
  }
  return `Hi ${name}, thanks for your message. Could you share the product you need, quantity, country, and whether you are buying for a company or personal use?`;
}

function extractLeadFromText(text) {
  const source = String(text || "");
  const email = source.match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i)?.[0] || "";
  const phone = source.match(/(?:\+?\d[\d\s().-]{6,}\d)/)?.[0]?.trim() || "";
  const companyMatch = source.match(/(?:公司|Company|Empresa|Business|Page|主页)[:：\s]+([^\n,，]+)/i);
  const nameMatch = source.match(/(?:姓名|联系人|Name|Contact|From|客户)[:：\s]+([^\n,，]+)/i);
  const productMatch = source.match(/(?:产品|需求|机器|Product|Machine|Need|Interested in)[:：\s]+([^\n,，]+)/i);
  const countryMatch = source.match(/(?:国家|地区|Country|Location)[:：\s]+([^\n,，]+)/i);

  return {
    contact_person: nameMatch?.[1]?.trim() || "",
    company_name: companyMatch?.[1]?.trim() || "",
    phone,
    email,
    country: countryMatch?.[1]?.trim() || "",
    main_product: productMatch?.[1]?.trim() || "",
    source_table: "截图识别",
    notes: source.slice(0, 500),
    添加时间: new Date().toISOString().slice(0, 10),
    __detected_date: new Date().toISOString().slice(0, 10),
  };
}

function normalizeImageLead(extracted) {
  const textLead = extractLeadFromText(extracted.raw_text || els.imageTextInput.value);
  return {
    ...textLead,
    contact_person: extracted.contact_person || textLead.contact_person,
    company_name: extracted.company_name || textLead.company_name,
    phone: extracted.phone || textLead.phone,
    email: extracted.email || textLead.email,
    country: extracted.country || textLead.country,
    address: extracted.address || "",
    main_product: extracted.main_product || textLead.main_product,
    source_table: extracted.source_table || "截图识别",
    notes: extracted.notes || textLead.notes,
  };
}

function renderImageLead(lead) {
  state.imageLead = lead;
  els.imgPerson.textContent = lead.contact_person || "-";
  els.imgCompany.textContent = lead.company_name || "-";
  els.imgPhone.textContent = lead.phone || "-";
  els.imgEmail.textContent = lead.email || "-";
  if (!els.imageTextInput.value.trim()) {
    els.imageTextInput.value = [
      lead.contact_person && `姓名: ${lead.contact_person}`,
      lead.company_name && `公司: ${lead.company_name}`,
      lead.phone && `电话: ${lead.phone}`,
      lead.email && `邮箱: ${lead.email}`,
      lead.country && `国家: ${lead.country}`,
      lead.main_product && `产品: ${lead.main_product}`,
      lead.notes && `备注: ${lead.notes}`,
    ].filter(Boolean).join("\n");
  }
}

async function analyzeImage() {
  if (!state.selectedImageFile) {
    els.imageStatus.textContent = "请先选择图片";
    return;
  }
  els.imageStatus.textContent = "AI识别中";
  const formData = new FormData();
  formData.append("file", state.selectedImageFile);
  try {
    const response = await fetch("/api/analyze-image", { method: "POST", body: formData });
    const payload = await response.json();
    if (!response.ok) {
      els.imageStatus.textContent = "需配置AI";
      els.imageTextInput.value = payload.error || "图片识别失败，请手动粘贴截图文字。";
      renderImageLead(extractLeadFromText(els.imageTextInput.value));
      return;
    }
    const lead = normalizeImageLead(payload.extracted || {});
    els.imageStatus.textContent = "已识别";
    renderImageLead(lead);
  } catch (error) {
    els.imageStatus.textContent = "识别失败";
    els.imageTextInput.value = "图片 AI 接口不可用。请确认使用 http://127.0.0.1:4174 打开，并配置 AI_API_KEY。";
  }
}

function addImageLeadToAnalysis() {
  const lead = state.imageLead || extractLeadFromText(els.imageTextInput.value);
  renderImageLead(lead);
  if (!(lead.contact_person || lead.company_name || lead.phone || lead.email)) {
    els.imageStatus.textContent = "信息不足";
    return;
  }
  setRawRows([lead, ...state.rows]);
  els.imageStatus.textContent = "已加入分析";
  renderSearchTasks();
}

function buildSearchQueries(row) {
  const name = row.contact_person || "";
  const company = row.company_name || "";
  const email = row.email || "";
  const phone = row.phone || "";
  const country = row.country || "";
  const base = [company, name, country].filter(Boolean).join(" ");
  return [
    base && `${base} official website`,
    base && `${base} Facebook`,
    base && `${base} LinkedIn`,
    company && `"${company}" leather tannery machinery`,
    email && `"${email}"`,
    phone && `"${phone}"`,
    base && `${base} scam fraud complaint`,
  ].filter(Boolean);
}

function renderSearchTasks() {
  const leads = state.processed.slice(0, 5);
  if (!leads.length) return;
  els.searchTaskList.innerHTML = leads.map((lead) => {
    const queries = buildSearchQueries(lead).slice(0, 4);
    return `
      <div class="search-task">
        <strong>${escapeHtml(lead.company_name || lead.contact_person || "未命名客户")}</strong>
        <div class="search-links">
          ${queries.map((query) => `<a href="https://www.google.com/search?q=${encodeURIComponent(query)}" target="_blank" rel="noreferrer">${escapeHtml(query)}</a>`).join("")}
        </div>
      </div>
    `;
  }).join("");
}

function processRows(rows) {
  state.rows = rows;
  const selectedRows = state.selectedDate
    ? rows.filter((row) => normalizeDateValue(row.__detected_date || detectDateInRow(row)) === state.selectedDate)
    : rows;

  state.processed = selectedRows
    .map(standardizeRow)
    .filter((record) => record.contact_person || record.phone || record.company_name || record.email)
    .map((record) => {
      const [classification, reason] = classify(record);
      // 初始导入：只用表格本身的数据做基础评分，不用 AI 数据
      const man = evaluateMan(record, classification, null);
      const score = scoreRecord(record, classification);
      return {
        ...record,
        classification,
        class_reason: reason,
        score,
        MAN: man,
        next_action: nextAction(record, classification, man),
      };
    })
    .sort((a, b) => b.score - a.score)
    .map((record, index) => ({ ...record, rank: index + 1 }));

  els.pipelineStatus.textContent = "已处理";
  render();
}

function setRawRows(rows, meta = {}) {
  state.rows = rows;
  state.dateColumns = meta.dateColumns || [];
  state.availableDates = meta.availableDates?.length ? meta.availableDates : collectAvailableDates(rows);
  if (state.availableDates.length && !state.availableDates.includes(state.selectedDate)) {
    state.selectedDate = state.availableDates[0];
  }
  if (!state.availableDates.length) state.selectedDate = "";
  renderDateControls();
  processRows(state.rows);
}

function collectAvailableDates(rows) {
  return [...new Set(rows.map((row) => normalizeDateValue(row.__detected_date || detectDateInRow(row))).filter(Boolean))].sort().reverse();
}

function renderDateControls() {
  const dates = state.availableDates;
  els.dateSelect.disabled = dates.length === 0;
  els.dateInput.disabled = dates.length === 0;
  els.dateSelect.innerHTML = dates.length
    ? `<option value="">全部日期</option>${dates.map((date) => `<option value="${date}">${date}</option>`).join("")}`
    : `<option value="">没有识别到日期</option>`;
  els.dateSelect.value = state.selectedDate;
  els.dateInput.value = state.selectedDate;
  const dateSource = state.dateColumns.length ? `日期列：${state.dateColumns.join(" / ")}` : "未找到明确日期列，可先检查表头是否包含日期或时间。";
  const rowText = state.selectedDate ? `当前只处理 ${state.selectedDate} 的信息。` : "当前处理全部日期。";
  els.dateMeta.textContent = dates.length ? `${dateSource} ${rowText}` : dateSource;
}

async function handleFile(file) {
  if (!file) return;
  els.fileMeta.textContent = `${file.name} / ${(file.size / 1024).toFixed(1)} KB`;
  const extension = file.name.split(".").pop().toLowerCase();
  els.pipelineStatus.textContent = "解析中";

  if (["xlsx", "xls"].includes(extension)) {
    try {
      const formData = new FormData();
      formData.append("file", file);
      const response = await fetch("/api/parse-upload", { method: "POST", body: formData });
      const payload = await response.json();
      if (!response.ok) {
        els.fileMeta.textContent = `解析失败：${payload.error || "请检查 Excel 文件"}`;
        els.pipelineStatus.textContent = "解析失败";
        return;
      }
      els.fileMeta.textContent = `${payload.filename} / ${payload.row_count} 行`;
      setRawRows(payload.rows, {
        dateColumns: payload.date_columns || [],
        availableDates: payload.available_dates || [],
      });
    } catch (error) {
      els.fileMeta.textContent = "Excel 需要用本地服务打开：请运行 python3 webapp/server.py 后访问 127.0.0.1:4174";
      els.pipelineStatus.textContent = "解析失败";
    }
    return;
  }

  const text = await file.text();
  if (extension === "json") {
    const parsed = JSON.parse(text);
    setRawRows(Array.isArray(parsed) ? parsed : parsed.rows || []);
  } else {
    setRawRows(parseCsv(text));
  }
}

function renderMetrics() {
  const total = state.processed.length;
  const qualified = state.processed.filter((row) => row.classification !== "低").length;
  const avgScore = total ? Math.round(state.processed.reduce((sum, row) => sum + row.score, 0) / total) : 0;
  const review = state.processed.filter((row) => row.classification !== "高" || row.MAN.includes("a")).length;
  els.metricTotal.textContent = total;
  els.metricValid.textContent = total ? "已完成本地处理" : "等待导入";
  els.metricQualified.textContent = qualified;
  els.metricScore.textContent = avgScore;
  els.metricReview.textContent = review;
}

function enrichCellHtml(row) {
  if (row.__searching) return `<span class="enrich-tag searching">查找中</span>`;
  const c = row.collected;
  if (!c) return `<span class="enrich-tag pending">未查</span>`;
  if (c.__error) return `<span class="enrich-tag fail" title="${escapeHtml(c.__error)}">查询失败</span>`;

  // 检查关键字段（真正的公司/联系人信息）
  const hasKeyInfo = !!(
    (c.biz_name && String(c.biz_name).trim()) ||
    (c.website && String(c.website).trim()) ||
    (c.company_email && String(c.company_email).trim()) ||
    (c.company_phone && String(c.company_phone).trim())
  );

  const found = c.found || "";

  // 根据 found 状态和是否有关键信息判断
  if (found === "no") {
    // found === "no" 表示完全查不到，就显示"未找到"
    return `<span class="enrich-tag none">未找到</span>`;
  }

  if (found === "ambiguous") {
    return `<span class="enrich-tag warn">多候选</span>`;
  }

  // found === "yes"，检查是否有关键信息
  if (hasKeyInfo) {
    return `<span class="enrich-tag ok">已找到</span>`;
  } else {
    return `<span class="enrich-tag partial">部分信息</span>`;
  }
}

function renderTable() {
  updateSystemInfo();
  const rows = state.processed.filter((row) => state.filter === "all" || row.classification === state.filter);
  if (!rows.length) {
    els.resultsBody.innerHTML = `<tr class="empty-row"><td colspan="11">暂无符合筛选条件的客户。</td></tr>`;
    return;
  }

  els.resultsBody.innerHTML = rows
    .map((row) => `
      <tr>
        <td>${row.rank}</td>
        <td class="customer-cell"><strong>${escapeHtml(row.contact_person || "（联系人待确认）")}</strong><span>${escapeHtml(row.company_name || row.email || row.phone || "-")}</span></td>
        <td>${escapeHtml(row.country || "-")}</td>
        <td>${escapeHtml(row.main_product || "-")}</td>
        <td>${escapeHtml(row.source_table || "-")}</td>
        <td><span class="badge ${valueClass(row.classification)}">${row.classification}</span></td>
        <td><strong>${row.MAN}</strong></td>
        <td>${row.score}</td>
        <td class="enrich-cell">${enrichCellHtml(row)}</td>
        <td>${escapeHtml(row.next_action)}</td>
        <td><button class="secondary-button view-btn" type="button" data-rank="${row.rank}"><i data-lucide="panel-right-open"></i><span>查看</span></button></td>
      </tr>
    `)
    .join("");
  refreshIcons();
}

function render() {
  renderMetrics();
  renderTable();
  renderSearchTasks();
}

function openDrawer(rank) {
  const row = state.processed.find((item) => item.rank === Number(rank));
  if (!row) return;
  document.querySelector("#drawerName").textContent = row.contact_person || row.company_name || "未命名客户";
  document.querySelector("#drawerClass").textContent = `${row.classification} 价值`;
  document.querySelector("#drawerMan").textContent = row.MAN;
  document.querySelector("#drawerScore").textContent = `${row.score} 分`;
  document.querySelector("#drawerCompany").textContent = row.company_name || "-";
  document.querySelector("#drawerContact").textContent = [row.phone, row.email].filter(Boolean).join(" / ") || "-";
  document.querySelector("#drawerNeed").textContent = row.main_product || "-";
  document.querySelector("#drawerReason").textContent = row.class_reason;
  document.querySelector("#drawerAction").textContent = row.next_action;
  state.currentRow = row;
  els.collectStatus.textContent = "";
  els.collectResult.innerHTML = "";

  // 显示 MAN 分析报告
  renderMANAnalysis(row);

  if (row.collected && !row.collected.__error) {
    renderCollected(row.collected);
  }
  els.detailDrawer.classList.add("is-open");
}

function renderMANAnalysis(row) {
  const manBox = document.querySelector("#manAnalysisBox");
  if (!row._manAnalysis) {
    manBox.setAttribute("hidden", "");
    return;
  }

  const man = row._manAnalysis;
  manBox.removeAttribute("hidden");

  document.querySelector("#manScoreNumber").textContent = man.score;
  document.querySelector("#manGrade").textContent = man.grade;

  const riskEl = document.querySelector("#manRiskLevel");
  riskEl.textContent = man.riskLevel;
  riskEl.className = "man-risk " + {
    "安全": "safe",
    "低风险": "low-risk",
    "中等风险": "medium-risk",
    "高风险": "high-risk",
    "极高风险": "high-risk"
  }[man.riskLevel];

  document.querySelector("#manRecommendation").textContent = man.recommendation;

  // 显示详细评分
  const detailsHtml = `
    <div class="man-detail-item"><strong>公司规模评分：</strong> ${man.scores.companyScale.toFixed(0)}/100 - ${man.details.companyScale}</div>
    <div class="man-detail-item"><strong>行业匹配度：</strong> ${man.scores.industryMatch.toFixed(0)}/100 - ${man.details.industryMatch}</div>
    <div class="man-detail-item"><strong>采购能力：</strong> ${man.scores.purchaseAbility.toFixed(0)}/100 - ${man.details.purchaseAbility}</div>
    <div class="man-detail-item"><strong>决策权力：</strong> ${man.scores.decisionMaker.toFixed(0)}/100 - ${man.details.decisionMaker}</div>
    <div class="man-detail-item"><strong>需求紧迫性：</strong> ${man.scores.urgency.toFixed(0)}/100 - ${man.details.urgency}</div>
  `;
  document.querySelector("#manDetails").innerHTML = detailsHtml;
}

function linkify(value) {
  const text = escapeHtml(String(value));
  return text.replace(/(https?:\/\/[^\s|]+)/g, '<a href="$1" target="_blank" rel="noreferrer">$1</a>');
}

function renderCollected(c) {
  const foundMap = { yes: "✅ 已找到", ambiguous: "⚠️ 多个候选（取最匹配的）", no: "❌ 公开网络未找到", "": "❌ 公开网络未找到" };
  els.collectStatus.textContent = foundMap[c.found] || "";
  const rows = [
    ["联系人(人名)", c.contact_person], ["公司/业务名", c.biz_name], ["是否公司主体", c.is_company],
    ["业务类型", c.biz_type], ["国家", c.country], ["城市", c.city],
    ["电话", c.phone], ["邮箱", c.email], ["网站", c.website], ["地址", c.address],
    ["社交媒体", c.social], ["规模/评分", c.size], ["简介", c.summary],
    ["产品需求", c.product_interest],  // 【新增】显示 AI 识别的产品
    ["MAN判断", c.man], ["MAN依据", c.man_reason], ["信息来源", c.sources],
  ].filter(([, v]) => String(v || "").trim());
  els.collectResult.innerHTML = rows.length
    ? rows.map(([k, v]) => `<div><dt>${k}</dt><dd>${linkify(v)}</dd></div>`).join("")
    : `<div><dt>结果</dt><dd>这个客户在公开网络上查不到资料（常见于只有用户名/手机号的个人买家）。</dd></div>`;
}

async function collectInfoForCurrent() {
  const row = state.currentRow;
  if (!row) return;
  els.collectStatus.textContent = "AI 联网搜集中，请稍候（约10-30秒）…";
  els.collectResult.innerHTML = "";
  els.collectBtn.disabled = true;
  try {
    const resp = await fetch("/api/collect-info", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        contact_person: row.contact_person, company_name: row.company_name,
        phone: row.phone, country: row.country, main_product: row.main_product, notes: row.notes,
      }),
    });
    const payload = await resp.json();
    if (!resp.ok) {
      els.collectStatus.textContent = payload.error || "搜集失败";
    } else {
      applyCollectedToRow(row, payload.collected || {});
      renderCollected(row.collected);
      // 回写后同步抽屉里的名字 / 公司 / MAN
      document.querySelector("#drawerName").textContent = row.contact_person || row.company_name || "未命名客户";
      document.querySelector("#drawerCompany").textContent = row.company_name || "-";
      document.querySelector("#drawerMan").textContent = row.MAN;
      renderTable();
    }
  } catch (error) {
    els.collectStatus.textContent = "接口不可用：请确认用 http://127.0.0.1:4174 打开，且服务在运行。";
  } finally {
    els.collectBtn.disabled = false;
  }
}

function isSearchable(row) {
  return Boolean(row.contact_person || row.company_name || row.phone || row.main_product);
}

async function enrichOneRow(row) {
  const resp = await fetch("/api/collect-info", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      contact_person: row.contact_person, company_name: row.company_name,
      phone: row.phone, country: row.country, main_product: row.main_product, notes: row.notes,
    }),
  });
  const payload = await resp.json();
  if (!resp.ok) throw new Error(payload.error || "搜集失败");
  return payload.collected || {};
}

async function enrichAll() {
  if (state.enriching) return;
  if (!state.processed.length) { alert("请先导入客户表。"); return; }

  const targets = state.processed.filter((row) => !row.collected || row.collected.__error);
  if (!targets.length) { els.enrichStatus.textContent = "全部客户已查询完成。"; return; }

  state.enriching = true;
  state.stopEnrich = false;
  els.enrichAllBtn.hidden = true;
  els.stopEnrichBtn.hidden = false;
  els.exportBtn.disabled = true;

  let done = 0, ok = 0, none = 0, fail = 0;
  const total = targets.length;

  for (const row of targets) {
    if (state.stopEnrich) break;
    const who = row.company_name || row.contact_person || row.phone || "未命名客户";
    els.enrichStatus.textContent = `联网查询中 ${done + 1}/${total}：${who} …（每个约 10-30 秒）`;

    if (!isSearchable(row)) {
      row.collected = { found: "no" };
      row.__searching = false;
      none += 1; done += 1; renderTable();
      continue;
    }

    // 标记为正在查找中
    row.__searching = true;
    renderTable();

    try {
      applyCollectedToRow(row, await enrichOneRow(row));
      const f = row.collected.found;
      if (f === "no" || (!row.collected.biz_name && !row.collected.email && !row.collected.website && !row.collected.phone && f !== "ambiguous")) {
        none += 1;
      } else {
        ok += 1;
      }
    } catch (error) {
      row.collected = { __error: String(error.message || error) };
      fail += 1;
    }
    row.__searching = false;
    done += 1;
    renderTable();
  }

  state.enriching = false;
  els.enrichAllBtn.hidden = false;
  els.stopEnrichBtn.hidden = true;
  els.exportBtn.disabled = false;

  const stopped = state.stopEnrich ? "（已手动停止）" : "";
  els.enrichStatus.textContent = `本轮完成${stopped}：找到 ${ok} · 未找到 ${none}` + (fail ? ` · 失败 ${fail}（可再点一次重查）` : "");
}

function escapeHtml(value) {
  return String(value).replace(/[&<>"']/g, (char) => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#039;",
  }[char]));
}

function checkReply() {
  const text = els.replyInput.value.trim();
  if (!text) return;
  const checks = [
    ["提到客户需求或产品", /machine|product|机器|产品|model|capacity|型号|产能/i.test(text)],
    ["询问国家、数量、用途或交期", /country|国家|quantity|数量|usage|用途|delivery|交期|capacity|产能/i.test(text)],
    ["留下人工跟进空间", /engineer|sales|colleague|人工|业务|专员|team|recommend/i.test(text)],
    ["语气不过度承诺", !/guarantee|保证最低|一定成交|100%|绝对/i.test(text)],
    ["没有索要敏感付款信息", !/password|验证码|bank card|银行卡|verification code/i.test(text)],
  ];
  const passed = checks.filter(([, ok]) => ok).length;
  els.replyScore.textContent = `${passed}/${checks.length}`;
  els.replyChecklist.innerHTML = checks.map(([label, ok]) => `
    <div class="check-item ${ok ? "good" : "warn"}">
      <i data-lucide="${ok ? "check-circle-2" : "alert-triangle"}"></i>
      <span>${label}${ok ? "：通过" : "：需要补充"}</span>
    </div>
  `).join("");
  refreshIcons();
}

function getGroupLabel(row) {
  const v = String(row.classification || "").trim();
  const mapping = { "A": "高", "B": "中", "C": "低" };
  return mapping[v] || v;
}

// ===== MAN 购买能力分析系统 =====
function analyzeMANScore(row, collected) {
  /**
   * 基于 MAN 大小写来计算购买能力分数
   * man = 0 分（没有任何价值）
   * 其他组合基于 M、A、N 的配合计算
   */

  const man = row.MAN || "man";
  const hasM = man[0] === 'M';  // 有购买力
  const hasA = man[1] === 'A';  // 有决策权
  const hasN = man[2] === 'N';  // 有明确需求

  // 直接用 scoreWithCollected 的逻辑计算分数
  let score = scoreWithCollected(row, collected);

  // 用于详细显示的维度评分（按 MAN 的配合情况）
  let scores = {
    companyScale: hasM ? 80 : 30,      // M大则公司规模评分高
    industryMatch: hasN ? 80 : 40,     // N大则行业匹配度高
    purchaseAbility: hasM ? 75 : 35,   // M大则采购能力强
    decisionMaker: hasA ? 90 : 40,     // A大则决策权强
    urgency: hasN ? 85 : 30,           // N大则需求紧迫
  };

  const weights = {
    companyScale: 0.30,
    industryMatch: 0.20,
    purchaseAbility: 0.25,
    decisionMaker: 0.15,
    urgency: 0.10,
  };

  // 基于 MAN 的等级判断
  let manGrade = "极低";
  let riskLevel = "极高风险";
  let recommendation = "❌ 不建议投入，没有购买价值";

  // MAN 的组合决定等级
  const manCount = (hasM ? 1 : 0) + (hasA ? 1 : 0) + (hasN ? 1 : 0);

  if (hasM && hasA && hasN) {
    // MAN 都有：最优客户
    manGrade = "极高";
    riskLevel = "安全";
    recommendation = "✅ 完美客户，高优先级，可立即跟进，准备定制方案";
  } else if (manCount === 2) {
    // 有两个：良好客户
    if (!hasM) {
      // aN：没钱但有决策权和需求
      manGrade = "中";
      riskLevel = "中等风险";
      recommendation = "⚠️ 有需求但可能无购买力，需先完成背调";
    } else {
      // M + (A or N)：有钱
      manGrade = "高";
      riskLevel = "低风险";
      recommendation = "✅ 重点跟进，值得投入资源";
    }
  } else if (manCount === 1) {
    // 只有一个：一般客户
    manGrade = "低";
    riskLevel = "高风险";
    recommendation = "⚠️ 信息不足，低优先级，谨慎跟进";
  } else {
    // 都没有：无价值
    manGrade = "极低";
    riskLevel = "极高风险";
    recommendation = "❌ 没有购买价值，不建议投入";
  }

  return {
    score: score,  // 已经是基于 MAN 的分数
    grade: manGrade,
    scores: scores,
    weights: weights,
    riskLevel: riskLevel,
    recommendation: recommendation,
    details: {
      companyScale: hasM ? "有购买力" : "购买力不足",
      industryMatch: hasM || hasN ? "信息匹配" : "信息不足",
      purchaseAbility: hasM ? "财务状况良好" : "财务状况未知",
      decisionMaker: hasA ? "有决策权" : "决策权不确定",
      urgency: hasN ? "需求明确且紧迫" : "需求不明确",
    }
  };
}

function previewResults() {
  if (!state.processed.length) {
    alert("没有数据可以预览");
    return;
  }

  const employee = (els.employeeName.value || "").trim() || "员工1";
  const exportConfig = getExportConfig();
  const fieldMapping = {
    "contact": "客户",
    "company": "公司",
    "country": "国家",
    "product": "产品需求",
    "source_table": "客户来源",
    "classification": "价值",
    "score": "分数",
    "phone": "电话",
    "email": "邮箱",
    "address": "地址",
    "man": "MAN",
    "webInfo": "联网资料",
    "founder": "创始人",
    "foundedYear": "成立年份",
    "companyPhone": "企业电话",
    "companyEmail": "企业邮箱",
    "mainProducts": "主营产品",
    "globalStores": "全球门店",
    "suppliers": "供应商",
    "socialMedia": "社媒账号",
    "chinaPurchase": "年中国采购额",
    "chinaSuppliers": "中国供应商",
  };

  const defaultFields = ["contact", "company", "country", "product", "source_table", "classification", "score", "man", "webInfo"];

  // 选择要显示的字段
  const selectedFields = [];
  const fieldOrder = ["contact", "country", "company", "product", "source_table", "classification", "score", "phone", "email", "address", "man", "webInfo", "founder", "foundedYear", "companyPhone", "companyEmail", "mainProducts", "globalStores", "suppliers", "socialMedia", "chinaPurchase", "chinaSuppliers"];

  for (const fieldId of fieldOrder) {
    const isChecked = fieldId in exportConfig ? exportConfig[fieldId] : defaultFields.includes(fieldId);
    if (isChecked) {
      selectedFields.push(fieldId);
    }
  }

  const grouped = {};
  for (const row of state.processed) {
    const group = getGroupLabel(row);
    if (!grouped[group]) grouped[group] = [];
    grouped[group].push(row);
  }

  const groupOrder = ["高", "中", "低"];
  let headerHtml = "<tr>";
  headerHtml += "<th style='text-align:center;'><strong>分组</strong></th>";
  for (const fieldId of selectedFields) {
    headerHtml += `<th style='text-align:center;'><strong>${fieldMapping[fieldId]}</strong></th>`;
  }
  headerHtml += "</tr>";
  const ncol = 1 + selectedFields.length;

  let html = "";
  for (const group of groupOrder) {
    if (!grouped[group]) continue;
    const rows = grouped[group];
    rows.sort((a, b) => (Number(b.score) || 0) - (Number(a.score) || 0));

    for (const row of rows) {
      const collected = row.collected || {};
      const foundLabel = { "yes": "已找到", "ambiguous": "多候选", "no": "未找到", "": "未查询" };
      const found = foundLabel[collected.found || ""] || "未查询";
      const bits = [
        collected.biz_type, collected.website, collected.email,
        collected.phone, collected.address, collected.summary
      ].filter(b => String(b || "").trim());
      const webInfo = bits.length ? `${found}：${bits.join(" | ")}` : found;

      html += `<tr class="group-${group}">
        <td><strong>${group}</strong></td>`;

      for (const fieldId of selectedFields) {
        let value = "";
        switch (fieldId) {
          case "contact": value = row.contact_person || ""; break;
          case "country": value = row.country || ""; break;
          case "company": value = row.company_name || ""; break;
          case "product": value = row.main_product || ""; break;
          case "source_table": value = row.source_table || ""; break;
          case "classification": value = row.classification || ""; break;
          case "score": value = row.score || ""; break;
          case "phone": value = row.phone || ""; break;
          case "email": value = row.email || ""; break;
          case "address": value = row.address || ""; break;
          case "man": value = row.MAN || ""; break;
          case "webInfo": value = webInfo; break;
          case "founder": value = collected.founder || ""; break;
          case "foundedYear": value = collected.founded_year || ""; break;
          case "companyPhone": value = collected.company_phone || ""; break;
          case "companyEmail": value = collected.company_email || ""; break;
          case "mainProducts": value = collected.main_products || ""; break;
          case "globalStores": value = collected.global_stores || ""; break;
          case "suppliers": value = collected.suppliers || ""; break;
          case "socialMedia": value = collected.social_media_list || ""; break;
          case "chinaPurchase": value = collected.china_purchase_annual || ""; break;
          case "chinaSuppliers": value = collected.china_suppliers || ""; break;
        }
        html += `<td>${value}</td>`;
      }
      html += `</tr>`;
    }
  }

  const previewTable = document.querySelector(".preview-table");
  if (previewTable) {
    const thead = previewTable.querySelector("thead");
    const tbody = previewTable.querySelector("tbody");
    if (thead) thead.innerHTML = headerHtml;
    if (tbody) tbody.innerHTML = html || `<tr><td colspan="${ncol}" style="text-align:center;color:#999;">暂无数据</td></tr>`;
  }

  const titleEl = document.querySelector("#previewModal h2");
  if (titleEl) {
    titleEl.textContent = `导出预览`;
  }

  // 打开预览时关闭侧栏
  els.detailDrawer.classList.remove("is-open");
  els.previewModal.removeAttribute("hidden");
}

function getExportConfig() {
  const config = {};
  const checkboxes = document.querySelectorAll('[id^="exportField_"]');
  for (const cb of checkboxes) {
    const fieldName = cb.id.replace(/^exportField_/, "");
    config[fieldName] = cb.checked;
  }
  return config;
}

async function exportResults() {
  if (!state.processed.length) return;
  const employee = (els.employeeName.value || "").trim();
  const rows = state.processed.map((row) => ({ ...row, employee: employee || "员工1" }));
  const filename = employee ? `客户背调结果_${employee}.xlsx` : "客户背调结果.xlsx";
  const exportConfig = getExportConfig();
  try {
    els.confirmExportBtn.disabled = true;
    els.confirmExportBtn.textContent = "正在生成...";
    const response = await fetch("/api/export", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        rows,
        filename,
        exportConfig,
      }),
    });
    if (!response.ok) {
      const payload = await response.json();
      alert(`导出失败：${payload.error || "未知错误"}`);
      return;
    }
    const blob = await response.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    a.click();
    URL.revokeObjectURL(url);
    els.previewModal.setAttribute("hidden", "");
  } catch (error) {
    alert("导出失败，请确认服务在运行（使用 http://127.0.0.1:4174 打开）。");
  } finally {
    els.confirmExportBtn.disabled = false;
    els.confirmExportBtn.innerHTML = '<i data-lucide="download"></i><span>确认下载</span>';
    refreshIcons();
  }
}

function refreshIcons() {
  if (window.lucide) window.lucide.createIcons();
}

els.chooseFileBtn.addEventListener("click", () => els.fileInput.click());
els.fileInput.addEventListener("change", (event) => handleFile(event.target.files[0]));
els.exportBtn.addEventListener("click", previewResults);
els.confirmExportBtn.addEventListener("click", exportResults);
els.closePreviewBtn.addEventListener("click", () => els.previewModal.setAttribute("hidden", ""));
els.cancelPreviewBtn.addEventListener("click", () => els.previewModal.setAttribute("hidden", ""));

// 员工名字快速编辑
function updateBrandName() {
  const employeeName = els.employeeName.value || "Brenu";
  const brandElement = document.querySelector(".brand strong");
  if (brandElement) {
    brandElement.textContent = employeeName;
  }
}

// 安全地添加编辑按钮事件监听
function initEditEmployeeBtn() {
  const editBtn = document.querySelector("#editEmployeeBtn");
  if (editBtn && !editBtn.hasEventListener) {
    editBtn.addEventListener("click", () => {
      const currentName = els.employeeName.value || "";
      const newName = prompt("请输入员工名字：", currentName);
      if (newName !== null && newName.trim() !== "") {
        const trimmedName = newName.trim();
        els.employeeName.value = trimmedName;
        localStorage.setItem(EMPLOYEE_KEY, trimmedName);
        updateBrandName();
      }
    });
    editBtn.hasEventListener = true;
  }
}

// 监听员工名字输入框变化
els.employeeName.addEventListener("input", updateBrandName);

// 页面加载完成后初始化
setTimeout(() => {
  initEditEmployeeBtn();
  updateBrandName();
}, 0);
els.enrichAllBtn.addEventListener("click", enrichAll);
els.stopEnrichBtn.addEventListener("click", () => {
  state.stopEnrich = true;
  els.enrichStatus.textContent = "正在停止…（等当前这个查完）";
});
els.checkReplyBtn.addEventListener("click", checkReply);
els.fillReplyBtn.addEventListener("click", () => {
  els.replyInput.value = "Hola, gracias por contactarnos. Could you tell us the machine model, target capacity, country, and delivery time? Our engineer will recommend the suitable solution and our sales team will follow up with details.";
  checkReply();
});
els.closeDrawerBtn.addEventListener("click", () => els.detailDrawer.classList.remove("is-open"));

// 编辑客户信息
function initEditFunctions() {
  const editInfoBtn = document.querySelector("#editInfoBtn");
  const editSection = document.querySelector("#editSection");
  const cancelEditBtn = document.querySelector("#cancelEditBtn");
  const saveEditBtn = document.querySelector("#saveEditBtn");

  if (!editInfoBtn) return;

  editInfoBtn.addEventListener("click", () => {
    const row = state.currentRow;
    if (!row) return;

    // 填充当前值到编辑表单
    document.querySelector("#editContact").value = row.contact_person || "";
    document.querySelector("#editCompany").value = row.company_name || "";
    document.querySelector("#editPhone").value = row.phone || "";
    document.querySelector("#editEmail").value = row.email || "";
    document.querySelector("#editProduct").value = row.main_product || "";

    // 显示编辑面板
    editSection.removeAttribute("hidden");
  });

  cancelEditBtn.addEventListener("click", () => {
    editSection.setAttribute("hidden", "");
  });

  saveEditBtn.addEventListener("click", () => {
    const row = state.currentRow;
    if (!row) return;

    // 更新行数据
    row.contact_person = document.querySelector("#editContact").value.trim();
    row.company_name = document.querySelector("#editCompany").value.trim();
    row.phone = document.querySelector("#editPhone").value.trim();
    row.email = document.querySelector("#editEmail").value.trim();
    row.main_product = document.querySelector("#editProduct").value.trim();

    // 重新计算分数（基于更新后的数据）
    row.score = scoreRecord(row, row.classification);

    // 隐藏编辑面板
    editSection.setAttribute("hidden", "");

    // 更新显示
    openDrawer(row.rank);
    renderTable();

    alert("信息已保存");
  });
}

// 页面加载完成后初始化编辑功能
setTimeout(initEditFunctions, 0);
els.collectBtn.addEventListener("click", collectInfoForCurrent);

// ===== 渠道入口：Facebook 自动SOP分流 =====
function openFbPanel() {
  els.fbPanel.hidden = false;
  els.fbPanel.scrollIntoView({ behavior: "smooth", block: "center" });
  refreshIcons();
}
els.fbCard.addEventListener("click", openFbPanel);
els.fbCard.addEventListener("keydown", (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); openFbPanel(); } });

els.whatsappCard.addEventListener("click", openWhatsappPanel);
els.whatsappCard.addEventListener("keydown", (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); openWhatsappPanel(); } });

els.emailCard.addEventListener("click", openEmailPanel);
els.emailCard.addEventListener("keydown", (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); openEmailPanel(); } });

function generateWhatsappList(filter = "high") {
  let filtered = state.processed;
  if (filter !== "all") {
    const valueMap = { "high": "高", "medium": "中" };
    filtered = state.processed.filter(r => r.classification === valueMap[filter]);
  }

  let html = "";
  for (const row of filtered) {
    if (!row.phone) continue;
    const phone = row.phone.replace(/\D/g, "");
    html += `<div class="customer-item" data-phone="${phone}" data-name="${row.contact_person}">
      <strong>${row.contact_person || "（无名字）"}</strong>
      <small>${row.company_name || row.country || ""}${row.phone ? " | " + row.phone : ""}</small>
    </div>`;
  }

  els.whatsappList.innerHTML = html || "<div style='padding: 12px; color: var(--muted);'>没有符合条件的客户</div>";

  document.querySelectorAll("#whatsappList .customer-item").forEach(item => {
    item.addEventListener("click", () => {
      document.querySelectorAll("#whatsappList .customer-item").forEach(i => i.classList.remove("is-selected"));
      item.classList.add("is-selected");
      const phone = item.dataset.phone;
      const name = item.dataset.name;
      els.whatsappMsgInput.value = `Hi ${name},\n\nI am reaching out because we noticed your company might benefit from our products/services.\n\nWould you be available for a brief discussion?\n\nBest regards`;
      els.openWhatsappBtn.disabled = false;
      els.copyWhatsappBtn.disabled = false;
    });
  });
}

function openWhatsappPanel() {
  els.whatsappPanel.hidden = false;
  generateWhatsappList("high");
  els.whatsappPanel.scrollIntoView({ behavior: "smooth", block: "center" });

  document.querySelectorAll("#whatsappPanel .filter-chip").forEach(chip => {
    chip.classList.remove("is-active");
    chip.addEventListener("click", (e) => {
      document.querySelectorAll("#whatsappPanel .filter-chip").forEach(c => c.classList.remove("is-active"));
      e.target.classList.add("is-active");
      generateWhatsappList(e.target.dataset.filter);
    });
  });
  document.querySelector("#whatsappPanel .filter-chip").classList.add("is-active");

  refreshIcons();
}

function generateEmailList() {
  let html = "";
  for (const row of state.processed) {
    if (!row.email) continue;
    html += `<div class="customer-item" data-email="${row.email}" data-name="${row.contact_person}" data-company="${row.company_name}">
      <strong>${row.contact_person || row.company_name || "（无信息）"}</strong>
      <small>${row.company_name || ""}${row.email ? " | " + row.email : ""}</small>
    </div>`;
  }

  els.emailList.innerHTML = html || "<div style='padding: 12px; color: var(--muted);'>没有邮箱信息的客户</div>";

  document.querySelectorAll("#emailList .customer-item").forEach(item => {
    item.addEventListener("click", () => {
      document.querySelectorAll("#emailList .customer-item").forEach(i => i.classList.remove("is-selected"));
      item.classList.add("is-selected");
      updateEmailPreview(item);
    });
  });
}

function updateEmailPreview(item) {
  const email = item.dataset.email;
  const name = item.dataset.name;
  const company = item.dataset.company;
  const lang = els.emailLangSelect.value;

  const templates = {
    en: `Subject: Partnership Opportunity - ${company || "Your Company"}

Dear ${name},

I hope this email finds you well. I am reaching out because we believe there is a strong potential for collaboration between our organization and ${company || "your company"}.

Our products are specifically designed to meet the needs of your industry, and I would love to discuss how we can help drive growth and efficiency for your business.

Would you be available for a brief call this week to explore this opportunity further?

Looking forward to hearing from you.

Best regards,
${els.employeeName.value || "Your Sales Team"}`,

    es: `Asunto: Oportunidad de Asociación - ${company || "Su Empresa"}

Estimado/a ${name},

Espero que se encuentre bien. Me dirijo a usted porque creemos que existe un fuerte potencial de colaboración entre nuestra organización y ${company || "su empresa"}.

Nuestros productos están diseñados específicamente para satisfacer las necesidades de su industria, y me encantaría discutir cómo podemos ayudar a impulsar el crecimiento y la eficiencia de su negocio.

¿Estaría disponible para una breve llamada esta semana para explorar esta oportunidad?

Quedo atenta a sus comentarios.

Saludos cordiales,
${els.employeeName.value || "Equipo de Ventas"}`,

    zh: `主题：合作机会 - ${company || "贵公司"}

尊敬的 ${name}：

感谢您抽出时间。我们注意到贵公司在 ${company || "行业"} 领域的出色表现，我们的产品和服务可能对贵公司的发展有所帮助。

我们专门为像您这样的企业设计产品，并希望能与您讨论如何为贵公司创造更多价值。

如果您有时间，我们很乐意与您安排一个简短的电话会议，进一步了解您的需求。

期待您的回复。

此致敬礼
${els.employeeName.value || "销售团队"}`
  };

  els.emailPreview.textContent = templates[lang] || templates.en;
  els.openGmailBtn.disabled = false;
  els.copyEmailBtn.disabled = false;
}

function openEmailPanel() {
  els.emailPanel.hidden = false;
  generateEmailList();
  els.emailPanel.scrollIntoView({ behavior: "smooth", block: "center" });
  refreshIcons();
}

els.emailLangSelect?.addEventListener("change", () => {
  const selected = document.querySelector("#emailList .customer-item.is-selected");
  if (selected) updateEmailPreview(selected);
});

els.openWhatsappBtn?.addEventListener("click", () => {
  const selected = document.querySelector("#whatsappList .customer-item.is-selected");
  if (selected) {
    const phone = selected.dataset.phone;
    const msg = els.whatsappMsgInput.value;
    const encoded = encodeURIComponent(msg);
    window.open(`https://web.whatsapp.com/send?phone=${phone}&text=${encoded}`, "_blank");
  }
});

els.copyWhatsappBtn?.addEventListener("click", () => {
  navigator.clipboard.writeText(els.whatsappMsgInput.value);
  alert("已复制到剪贴板");
});

els.openGmailBtn?.addEventListener("click", () => {
  const selected = document.querySelector("#emailList .customer-item.is-selected");
  if (selected) {
    const email = selected.dataset.email;
    const subject = `Partnership Opportunity - ${selected.dataset.company || "Your Company"}`;
    const body = els.emailPreview.textContent;
    const encoded = encodeURIComponent(`${body}`);
    const subjectEncoded = encodeURIComponent(subject);
    window.open(`https://mail.google.com/mail/?ui=2&fs=1&to=${email}&su=${subjectEncoded}&body=${encoded}`, "_blank");
  }
});

els.copyEmailBtn?.addEventListener("click", () => {
  navigator.clipboard.writeText(els.emailPreview.textContent);
  alert("已复制到剪贴板");
});

// 载入已保存的员工姓名（导出时用），随输入自动保存
els.employeeName.value = localStorage.getItem(EMPLOYEE_KEY) || "";
els.employeeName.addEventListener("input", () => {
  localStorage.setItem(EMPLOYEE_KEY, els.employeeName.value.trim());
});

// 载入已保存的 SOP
els.sopInput.value = localStorage.getItem(SOP_KEY) || "";
els.saveSopBtn.addEventListener("click", () => {
  localStorage.setItem(SOP_KEY, els.sopInput.value.trim());
  els.sopStatus.textContent = "已保存 ✓";
  setTimeout(() => { els.sopStatus.textContent = ""; }, 2000);
});

els.triageBtn.addEventListener("click", triageMessage);
async function triageMessage() {
  const message = els.msgInput.value.trim();
  if (!message) { els.triageStatus.textContent = "请先粘贴客户消息"; return; }
  els.triageStatus.textContent = "AI 判断中…";
  els.triageResult.innerHTML = "";
  els.triageBtn.disabled = true;
  try {
    const resp = await fetch("/api/triage", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ message, sop: localStorage.getItem(SOP_KEY) || "" }),
    });
    const payload = await resp.json();
    if (!resp.ok) { els.triageStatus.textContent = payload.error || "判断失败"; return; }
    renderTriage(payload.triage || {}, message);
  } catch (error) {
    els.triageStatus.textContent = "接口不可用：请确认用 http://127.0.0.1:4174 打开。";
  } finally {
    els.triageBtn.disabled = false;
  }
}

function renderTriage(t, message) {
  els.triageStatus.textContent = "";
  if (t.action === "auto_sop") {
    els.triageResult.innerHTML = `
      <div class="triage-card auto">
        <strong>✅ 自动发送 SOP</strong>（客户未点名具体产品）
        <div class="hint">意图：${escapeHtml(t.intent || "")}</div>
        <div class="reply-text">${escapeHtml(t.reply || "")}</div>
        <button class="secondary-button" id="copySopReplyBtn" type="button" style="margin-top:8px"><i data-lucide="copy"></i><span>复制话术</span></button>
        <div class="hint" style="margin-top:6px">⚠️ 自动发送到 Facebook 需接 Meta API（待配置）；目前请复制后手动发送。</div>
      </div>`;
    const btn = document.querySelector("#copySopReplyBtn");
    if (btn) btn.addEventListener("click", async () => { await navigator.clipboard.writeText(t.reply || ""); btn.querySelector("span").textContent = "已复制"; });
  } else {
    els.triageResult.innerHTML = `
      <div class="triage-card human">
        <strong>⚠️ 转人工处理</strong>（客户点名了具体产品）
        <div class="hint">具体产品：<b>${escapeHtml(t.product || "未提取到")}</b></div>
        <div class="hint">意图：${escapeHtml(t.intent || "")}</div>
      </div>`;
    addToHumanQueue(t, message);
  }
  refreshIcons();
}

function addToHumanQueue(t, message) {
  els.humanQueueWrap.hidden = false;
  const card = document.createElement("div");
  card.className = "triage-card human";
  card.innerHTML = `
    <strong>${escapeHtml(t.product || "具体需求")}</strong>
    <div class="hint">意图：${escapeHtml(t.intent || "")}</div>
    <div class="reply-text">${escapeHtml(message)}</div>`;
  els.humanQueue.prepend(card);
}
els.chooseImageBtn.addEventListener("click", () => els.imageInput.click());
els.imageInput.addEventListener("change", (event) => handleImageFile(event.target.files[0]));
els.analyzeImageBtn.addEventListener("click", analyzeImage);
els.addImageLeadBtn.addEventListener("click", addImageLeadToAnalysis);
els.imageTextInput.addEventListener("input", () => {
  renderImageLead(extractLeadFromText(els.imageTextInput.value));
});
els.dateSelect.addEventListener("change", () => {
  state.selectedDate = els.dateSelect.value;
  renderDateControls();
  processRows(state.rows);
});
els.dateInput.addEventListener("change", () => {
  state.selectedDate = els.dateInput.value;
  if (state.selectedDate && !state.availableDates.includes(state.selectedDate)) {
    state.availableDates = [state.selectedDate, ...state.availableDates].sort().reverse();
  }
  renderDateControls();
  processRows(state.rows);
});

els.dropZone.addEventListener("dragover", (event) => {
  event.preventDefault();
  els.dropZone.classList.add("is-dragover");
});
els.dropZone.addEventListener("dragleave", () => els.dropZone.classList.remove("is-dragover"));
els.dropZone.addEventListener("drop", (event) => {
  event.preventDefault();
  els.dropZone.classList.remove("is-dragover");
  handleFile(event.dataTransfer.files[0]);
});

function handleImageFile(file) {
  if (!file) return;
  state.selectedImageFile = file;
  els.imageStatus.textContent = `${file.name}`;
  els.imagePreview.src = URL.createObjectURL(file);
  els.imagePreview.classList.add("is-visible");
}

els.imageDropZone.addEventListener("dragover", (event) => {
  event.preventDefault();
  els.imageDropZone.classList.add("is-dragover");
});
els.imageDropZone.addEventListener("dragleave", () => els.imageDropZone.classList.remove("is-dragover"));
els.imageDropZone.addEventListener("drop", (event) => {
  event.preventDefault();
  els.imageDropZone.classList.remove("is-dragover");
  handleImageFile(event.dataTransfer.files[0]);
});

els.copySearchBtn.addEventListener("click", async () => {
  const text = state.processed.flatMap(buildSearchQueries).join("\n");
  if (!text) return;
  await navigator.clipboard.writeText(text);
  els.copySearchBtn.querySelector("span").textContent = "已复制";
  setTimeout(() => {
    els.copySearchBtn.querySelector("span").textContent = "复制搜索词";
  }, 1200);
});

document.querySelectorAll(".filter-chip").forEach((button) => {
  button.addEventListener("click", () => {
    document.querySelectorAll(".filter-chip").forEach((item) => item.classList.remove("is-active"));
    button.classList.add("is-active");
    state.filter = button.dataset.filter;
    renderTable();
  });
});

els.resultsBody.addEventListener("click", (event) => {
  const button = event.target.closest(".view-btn");
  if (button) openDrawer(button.dataset.rank);
});

// ===== 规则配置功能 =====
const SETTINGS_KEY = "app_settings";

function loadSettings() {
  const saved = localStorage.getItem(SETTINGS_KEY);
  return saved ? JSON.parse(saved) : {};
}

function saveSettings(settings) {
  localStorage.setItem(SETTINGS_KEY, JSON.stringify(settings));
  const statusEl = document.querySelector("#sysInfoSaved");
  if (statusEl) statusEl.textContent = "已保存";
}

function initSettings() {
  const settings = loadSettings();

  // 评分权重
  if (settings.scoreCompanyWeight !== undefined) {
    document.querySelector("#scoreCompanyWeight").value = settings.scoreCompanyWeight;
    document.querySelector("#scoreCompanyWeightDisplay").textContent = settings.scoreCompanyWeight + "%";
  }
  if (settings.scoreProductWeight !== undefined) {
    document.querySelector("#scoreProductWeight").value = settings.scoreProductWeight;
    document.querySelector("#scoreProductWeightDisplay").textContent = settings.scoreProductWeight + "%";
  }
  if (settings.scoreContactWeight !== undefined) {
    document.querySelector("#scoreContactWeight").value = settings.scoreContactWeight;
    document.querySelector("#scoreContactWeightDisplay").textContent = settings.scoreContactWeight + "%";
  }

  // 分类阈值
  if (settings.thresholdHigh !== undefined) {
    document.querySelector("#thresholdHigh").value = settings.thresholdHigh;
    document.querySelector("#thresholdHighDisplay").textContent = settings.thresholdHigh;
  }
  if (settings.thresholdMedium !== undefined) {
    document.querySelector("#thresholdMedium").value = settings.thresholdMedium;
    document.querySelector("#thresholdMediumDisplay").textContent = settings.thresholdMedium;
    document.querySelector("#thresholdMediumDisplaySmall").textContent = settings.thresholdMedium;
  }

  // MAN 评分要求
  if (settings.manMoneyScore !== undefined) {
    document.querySelector("#manMoneyScore").value = settings.manMoneyScore;
    document.querySelector("#manMoneyScoreDisplay").textContent = settings.manMoneyScore;
  }
  if (settings.manAuthorityScore !== undefined) {
    document.querySelector("#manAuthorityScore").value = settings.manAuthorityScore;
    document.querySelector("#manAuthorityScoreDisplay").textContent = settings.manAuthorityScore;
  }
  if (settings.manNeedScore !== undefined) {
    document.querySelector("#manNeedScore").value = settings.manNeedScore;
    document.querySelector("#manNeedScoreDisplay").textContent = settings.manNeedScore;
  }

  // 风险关键词
  if (settings.riskKeywords) {
    document.querySelector("#riskKeywordsInput").value = settings.riskKeywords;
  }

  // 搜索模板
  if (settings.googleSearchTemplate) {
    document.querySelector("#googleSearchTemplate").value = settings.googleSearchTemplate;
  }
  if (settings.linkedinSearchTemplate) {
    document.querySelector("#linkedinSearchTemplate").value = settings.linkedinSearchTemplate;
  }

  // 导出字段
  if (settings.exportFields) {
    Object.keys(settings.exportFields).forEach(field => {
      const checkbox = document.querySelector(`#exportField_${field}`);
      if (checkbox) checkbox.checked = settings.exportFields[field];
    });
  }
}

// 评分权重滑块
document.querySelectorAll(".rule-slider").forEach(slider => {
  slider.addEventListener("input", (e) => {
    const display = e.target.parentElement.querySelector("span");
    if (display) display.textContent = e.target.value + "%";
  });
});

// 分类阈值滑块
document.querySelector("#thresholdHigh").addEventListener("input", (e) => {
  document.querySelector("#thresholdHighDisplay").textContent = e.target.value;
});

document.querySelector("#thresholdMedium").addEventListener("input", (e) => {
  document.querySelector("#thresholdMediumDisplay").textContent = e.target.value;
  document.querySelector("#thresholdMediumDisplaySmall").textContent = e.target.value;
});

// 保存评分规则
document.querySelector("#resetScoreRulesBtn").addEventListener("click", () => {
  document.querySelector("#scoreCompanyWeight").value = 40;
  document.querySelector("#scoreCompanyWeightDisplay").textContent = "40%";
  document.querySelector("#scoreProductWeight").value = 30;
  document.querySelector("#scoreProductWeightDisplay").textContent = "30%";
  document.querySelector("#scoreContactWeight").value = 30;
  document.querySelector("#scoreContactWeightDisplay").textContent = "30%";
  const settings = loadSettings();
  settings.scoreCompanyWeight = 40;
  settings.scoreProductWeight = 30;
  settings.scoreContactWeight = 30;
  saveSettings(settings);
  alert("已重置为默认值");
});

// 保存分类规则
document.querySelector("#resetThresholdBtn").addEventListener("click", () => {
  document.querySelector("#thresholdHigh").value = 70;
  document.querySelector("#thresholdHighDisplay").textContent = "70";
  document.querySelector("#thresholdMedium").value = 40;
  document.querySelector("#thresholdMediumDisplay").textContent = "40";
  document.querySelector("#thresholdMediumDisplaySmall").textContent = "40";
  const settings = loadSettings();
  settings.thresholdHigh = 70;
  settings.thresholdMedium = 40;
  saveSettings(settings);
  alert("已重置为默认值");
});

// MAN 评分要求滑条
document.querySelector("#manMoneyScore").addEventListener("input", (e) => {
  document.querySelector("#manMoneyScoreDisplay").textContent = e.target.value;
  const settings = loadSettings();
  settings.manMoneyScore = parseInt(e.target.value);
  saveSettings(settings);
  renderTable();  // 重新渲染表格以应用新的过滤条件
});

document.querySelector("#manAuthorityScore").addEventListener("input", (e) => {
  document.querySelector("#manAuthorityScoreDisplay").textContent = e.target.value;
  const settings = loadSettings();
  settings.manAuthorityScore = parseInt(e.target.value);
  saveSettings(settings);
  renderTable();
});

document.querySelector("#manNeedScore").addEventListener("input", (e) => {
  document.querySelector("#manNeedScoreDisplay").textContent = e.target.value;
  const settings = loadSettings();
  settings.manNeedScore = parseInt(e.target.value);
  saveSettings(settings);
  renderTable();
});

// 重置 MAN 评分为默认
document.querySelector("#resetManScoresBtn").addEventListener("click", () => {
  document.querySelector("#manMoneyScore").value = 30;
  document.querySelector("#manMoneyScoreDisplay").textContent = "30";
  document.querySelector("#manAuthorityScore").value = 25;
  document.querySelector("#manAuthorityScoreDisplay").textContent = "25";
  document.querySelector("#manNeedScore").value = 20;
  document.querySelector("#manNeedScoreDisplay").textContent = "20";
  const settings = loadSettings();
  settings.manMoneyScore = 30;
  settings.manAuthorityScore = 25;
  settings.manNeedScore = 20;
  saveSettings(settings);
  renderTable();
  alert("已重置为默认值");
});

// 保存风险关键词
document.querySelector("#saveRiskKeywordsBtn").addEventListener("click", () => {
  const keywords = document.querySelector("#riskKeywordsInput").value;
  const settings = loadSettings();
  settings.riskKeywords = keywords;
  saveSettings(settings);
  alert("风险关键词已保存");
});

// 保存搜索模板
document.querySelector("#saveSearchTemplatesBtn").addEventListener("click", () => {
  const googleTemplate = document.querySelector("#googleSearchTemplate").value;
  const linkedinTemplate = document.querySelector("#linkedinSearchTemplate").value;
  const settings = loadSettings();
  settings.googleSearchTemplate = googleTemplate;
  settings.linkedinSearchTemplate = linkedinTemplate;
  saveSettings(settings);
  alert("搜索模板已保存");
});

// 保存导出配置
document.querySelector("#saveExportConfigBtn").addEventListener("click", () => {
  const fields = {};
  document.querySelectorAll(".checkbox-group input[type='checkbox']").forEach(cb => {
    const fieldName = cb.id.replace("exportField_", "");
    fields[fieldName] = cb.checked;
  });
  const settings = loadSettings();
  settings.exportFields = fields;
  saveSettings(settings);
  alert("导出配置已保存");
});

// 导出设置
document.querySelector("#exportSettingsBtn").addEventListener("click", () => {
  const settings = loadSettings();
  const json = JSON.stringify(settings, null, 2);
  const blob = new Blob([json], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "背调规则配置.json";
  a.click();
  URL.revokeObjectURL(url);
});

// 重置所有设置
document.querySelector("#resetAllSettingsBtn").addEventListener("click", () => {
  if (confirm("确定要重置所有规则配置吗？此操作不可撤销。")) {
    localStorage.removeItem(SETTINGS_KEY);
    location.reload();
  }
});

// 下载模板
document.querySelector("#downloadSimpleTemplate").addEventListener("click", () => {
  const csv = "姓名,电话,公司,国家,邮箱,产品需求,备注,客户来源\nMaria Gomez,+52 55 8123 7781,Duche S.A.,Mexico,maria@duche.mx,真空干燥机,采购经理,WhatsApp";
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "客户导入模板_简化版.csv";
  a.click();
  URL.revokeObjectURL(url);
});

document.querySelector("#downloadFullTemplate").addEventListener("click", () => {
  const csv = `姓名,电话,邮箱,公司,国家,地址,产品需求,备注,客户来源,员工,金额,日期
Maria Gomez,+52 55 8123 7781,maria@duche.mx,Coloidales Duche S.A.,Mexico,Mexico City,真空干燥机,采购经理询价,Facebook,张三,50000,2026-06-29
Ryan Law,+1 414 991 3320,ryan@lawtanning.com,Law Tanning,USA,Milwaukee,削匀机刀片,Owner需要刀片,阿里巴巴,李四,30000,2026-06-29
Andres,+52 33 1916 5818,,,,制冰机,只有电话,WhatsApp,王五,,2026-06-28`;
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "客户导入模板_完整版.csv";
  a.click();
  URL.revokeObjectURL(url);
});

// 页面加载时初始化设置
initSettings();

// 更新系统信息
function updateSystemInfo() {
  const totalEl = document.querySelector("#sysInfoTotal");
  const highEl = document.querySelector("#sysInfoHigh");
  if (totalEl) totalEl.textContent = state.processed.length;
  const highCount = state.processed.filter(r => r.classification === "高").length;
  if (highEl) highEl.textContent = highCount;
}

refreshIcons();
