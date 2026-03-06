import express from "express";
import cors from "cors";
import { chromium } from "playwright";
import ExcelJS from "exceljs";
import OpenAI from "openai";
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

dotenv.config();

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const app = express();

app.use(cors());
app.use(express.json());
// 托管前端静态页面
app.use(express.static(path.join(__dirname, "public")));

const openai = new OpenAI({
  baseURL: "https://api.deepseek.com",
  apiKey: process.env.DEEPSEEK_API_KEY,
});

// ==========================================
// 核心模块：抓取与解析
// ==========================================
async function scrapePageText(url) {
  console.log(`🚀 正在启动本地 Chrome 抓取: ${url}`);
  const browser = await chromium.launch({ headless: true });
  const page = await browser.newPage();

  await page.goto(url, { waitUntil: "networkidle" });
  const textContent = await page.evaluate(() =>
    document.body.innerText.replace(/\s+/g, " "),
  );

  await browser.close();
  return textContent;
}

async function extractProfessors(text) {
  console.log(`🧹 正在预处理文本并呼叫 DeepSeek...`);
  const cleanedText = text
    .replace(/\s*[\(\[\{]?at[\)\]\}]?\s*/gi, "@")
    .replace(/\s*[\(\[\{]?dot[\)\]\}]?\s*/gi, ".");

  const systemPrompt = `
    你是一个专业的数据提取助手。请严格按照要求从用户提供的网页文本中提取教职工信息。
    
    【提取范围】（只要满足以下任意一条即可提取）：
    1. 头衔或介绍中包含 "Professor"、"教授"、"副教授"、"助理教授" 的人员。
    2. 姓名或介绍中带有 "Dr."（博士）前缀或后缀的人员。
    3. 职位或介绍中表明其为某部门、专业、院系或实验室的负责人（例如包含 "Head", "Chair", "Director", "Dean", "Principal Investigator", "负责", "主任", "系主任", "院长" 等词汇）的人员。
    
    【排除范围】：
    4. 如果一个人既不是教授，名字里没有 "Dr."，也不是任何部门/专业的负责人，请坚决排除（例如普通的 "Staff" 行政人员、"Student" 学生、"Alumni" 校友）。
    
    【输出规范】：
    5. 必须以合法的 JSON 数组格式返回，直接输出原生 JSON，不要包含 Markdown 标记。
    6. 数组对象包含：
       - "name" (姓名，请保留 Dr. 等前缀)
       - "title" (职称或职位描述。如果他是负责人，请把负责的部门也写上，例如 "Head of Biology / Professor")
       - "email" (邮箱。未找到填 "N/A")。
    7. 【重要】如果遇到邮箱混淆（如(at), [dot]），请务必智能还原为标准的 "name@domain.com" 格式。
    `;

  const response = await openai.chat.completions.create({
    model: "deepseek-chat",
    messages: [
      { role: "system", content: systemPrompt },
      {
        role: "user",
        content: `待解析网页文本：\n${cleanedText.substring(0, 30000)}`,
      },
    ],
    temperature: 0.1,
  });

  const jsonStr = response.choices[0].message.content
    .replace(/```json|```/g, "")
    .trim();
  return JSON.parse(jsonStr);
}

// ==========================================
// API 接口：接收 URL 并返回 Excel 文件流
// ==========================================
app.post("/api/extract", async (req, res) => {
  const { url } = req.body;

  if (!url || !url.startsWith("http")) {
    return res
      .status(400)
      .json({ error: "请提供合法且完整的网页链接 (包含 http/https)" });
  }

  console.log(`\n🎯 收到前端提取请求：${url}`);

  try {
    // 1. 抓取纯文本
    const rawText = await scrapePageText(url);

    // 2. 呼叫 AI 解析为 JSON
    const professorsData = await extractProfessors(rawText);

    if (!professorsData || professorsData.length === 0) {
      throw new Error(
        "AI 未能在目标页面中提取到符合条件的教授信息，请检查该网页是否包含有效名单。",
      );
    }

    // 3. 将 JSON 写入内存中的 Excel Buffer
    console.log(`📊 正在生成 Excel 数据流...`);
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Faculty List");
    sheet.columns = [
      { header: "姓名 (Name)", key: "name", width: 25 },
      { header: "职称 (Title)", key: "title", width: 35 },
      { header: "邮箱 (Email)", key: "email", width: 40 },
    ];
    sheet.views = [{ state: "frozen", ySplit: 1 }];
    sheet.addRows(professorsData);

    const buffer = await workbook.xlsx.writeBuffer();

    // 4. 设置响应头，把文件流打回前端
    const domainName = new URL(url).hostname.replace("www.", "");
    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    );
    res.setHeader(
      "Content-Disposition",
      `attachment; filename="${domainName}_faculty.xlsx"`,
    );

    res.send(buffer);
    console.log("✅ Excel 文件流已成功推送至前端！");
  } catch (error) {
    console.error("❌ 处理请求时出错:", error.message);
    res.status(500).json({ error: error.message });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`✨ 服务已启动！请在浏览器访问: http://localhost:${PORT}`);
});
