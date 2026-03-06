import { chromium } from "playwright";
import ExcelJS from "exceljs";
import OpenAI from "openai"; // 【修改点 1】引入 openai 包
import dotenv from "dotenv";

// 加载环境变量
dotenv.config();

// 【修改点 2】初始化 OpenAI 客户端，但指向 DeepSeek 的服务器
const openai = new OpenAI({
  baseURL: "https://api.deepseek.com", // 关键！强制指定请求 DeepSeek 的地址
  apiKey: process.env.DEEPSEEK_API_KEY,
});

// ==========================================
// 模块 1：无头浏览器抓取网页文本 (保持不变)
// ==========================================
async function scrapePageText(url) {
  console.log(`🚀 正在启动浏览器访问: ${url}`);
  const browser = await chromium.launch({
    headless: true,
    channel: "chrome", // 核心魔法：告诉 Playwright 不要找自己的内核了，直接用本机的 Google Chrome
  });
  const page = await browser.newPage();

  await page.goto(url, { waitUntil: "networkidle" });
  const textContent = await page.evaluate(() =>
    document.body.innerText.replace(/\s+/g, " "),
  );

  await browser.close();
  console.log(`✅ 网页文本抓取完成，共提取 ${textContent.length} 个字符。`);
  return textContent;
}

// ==========================================
// 模块 2：让 DeepSeek 从文本中提取结构化 JSON
// ==========================================
async function extractProfessors(text) {
  console.log(`🧠 正在呼叫 DeepSeek 进行教授信息解析与清洗...`);
  // 将各种花式 (at), [at], {at} 替换为 @
  // 将各种 (dot), [dot], {dot} 替换为 .
  // 去除 @ 和 . 前后的多余空格
  const cleanedText = text
    .replace(/\s*[\(\[\{]?at[\)\]\}]?\s*/gi, "@")
    .replace(/\s*[\(\[\{]?dot[\)\]\}]?\s*/gi, ".");

  // 【升级版 Prompt】支持“教授/副教授”或“带有 Dr.”的提取逻辑
  const systemPrompt = `
  你是一个专业的数据提取助手。请严格按照要求从用户提供的网页文本中提取教职工信息。
  
  【提取范围】（满足以下任意一条即可提取）：
  1. 头衔或介绍中包含 "Professor"、"教授"、"副教授"、"助理教授" 的人员。
  2. 姓名或介绍中带有 "Dr."（博士）前缀或后缀的人员。
  
  【排除范围】：
  3. 如果一个人既不是教授类头衔，名字里也没有 "Dr."，请坚决排除（例如普通的 "Staff" 行政、"Student" 学生）。
  
  【输出规范】：
  4. 必须以合法的 JSON 数组格式返回，不要包含任何 Markdown 标记（如 \`\`\`json），直接输出原生 JSON。
  5. 数组每个对象包含："name" (姓名，请务必保留 Dr. 前缀)、"title" (职称或职位描述)、"email" (邮箱。如果没有找到则填 "N/A")。
  6. 【重要】防爬兜底：如果遇到邮箱混淆（例如将 "@" 写成 "(at)", "[at]" 或在前后加空格），请务必在提取时智能还原为标准的 "name@domain.com" 格式。
  `;

  // 【修改点 4】调用符合 OpenAI 规范的 chat.completions 接口
  const response = await openai.chat.completions.create({
    model: "deepseek-chat",
    messages: [
      { role: "system", content: systemPrompt },
      {
        role: "user",
        content: `待解析的网页文本如下：\n${cleanedText.substring(0, 30000)}`,
      }, // <--- 这里改用 cleanedText
    ],
    temperature: 0.1,
  });

  // 获取 DeepSeek 的回复文本
  const resultText = response.choices[0].message.content;

  // 清理 AI 可能自带的代码块标记，确保是纯 JSON
  const jsonStr = resultText.replace(/```json|```/g, "").trim();
  return JSON.parse(jsonStr);
}

// ==========================================
// 模块 3：将 JSON 数据写入并导出为 Excel (保持不变)
// ==========================================
async function exportToExcel(data, filename = "professors.xlsx") {
  console.log(`📊 正在生成 Excel 文件: ${filename}...`);
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Faculty List");

  sheet.columns = [
    { header: "姓名 (Name)", key: "name", width: 25 },
    { header: "职称 (Title)", key: "title", width: 35 },
    { header: "邮箱 (Email)", key: "email", width: 40 },
  ];

  sheet.views = [{ state: "frozen", ySplit: 1 }];
  sheet.addRows(data);

  await workbook.xlsx.writeFile(filename);
  console.log(`🎉 恭喜！Excel 文件已成功导出。`);
}

// ==========================================
// 主函数：调度大本营 (保持不变)
// ==========================================
async function main() {
  const targetUrl =
    "https://www.biologie.uni-hamburg.de/forschung/marine-oekosystemdynamik/mitarbeiter.html"; // 替换为真实 URL

  try {
    const rawText = await scrapePageText(targetUrl);
    const professorsData = await extractProfessors(rawText);

    console.table(professorsData);

    if (professorsData.length > 0) {
      await exportToExcel(professorsData, "faculty_target.xlsx");
    } else {
      console.log("⚠️ AI 没有在这个页面中找到符合条件的教授信息。");
    }
  } catch (error) {
    console.error("❌ 程序执行过程中发生错误:", error);
  }
}

main();
