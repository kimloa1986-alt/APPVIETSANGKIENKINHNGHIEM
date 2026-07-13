import express from "express";
import path from "path";
import { createServer as createViteServer } from "vite";
import { GoogleGenAI } from "@google/genai";
import dotenv from "dotenv";

dotenv.config();

const app = express();
app.use(express.json());

const PORT = 3000;

// Lazy initialization of Gemini client to prevent crash on startup if API key is missing
let aiClient: GoogleGenAI | null = null;
function getGeminiClient(): GoogleGenAI {
  if (!aiClient) {
    const apiKey = process.env.GEMINI_API_KEY;
    if (!apiKey) {
      throw new Error("GEMINI_API_KEY is not configured in environment variables.");
    }
    aiClient = new GoogleGenAI({
      apiKey,
      httpOptions: {
        headers: {
          "User-Agent": "aistudio-build",
        },
      },
    });
  }
  return aiClient;
}

// API Route: Generate System Instruction
app.post("/api/generate-instruction", async (req, res) => {
  try {
    const { role, objective, guidelines, tone, outputFormat, additionalContext, language = "vi" } = req.body;

    if (!role || !objective) {
      res.status(400).json({ error: "Vai trò (Role) và Mục tiêu (Objective) là bắt buộc." });
      return;
    }

    const ai = getGeminiClient();

    const guidelineList = Array.isArray(guidelines)
      ? guidelines.map((g, i) => `${i + 1}. ${g}`).join("\n")
      : guidelines || "Không có yêu cầu cụ thể.";

    const systemPrompt = `You are a master of Prompt Engineering and LLM System Instruction Design.
Your task is to take basic assistant details and transform them into a standardized, extremely professional, and production-ready System Instruction for an AI Assistant.
You should enhance the user's input with standard prompt engineering best practices (such as negative constraints, step-by-step thinking guidelines, behavioral guards, and concrete examples if appropriate), while keeping their original intent perfectly preserved.

Write the output entirely in the requested language: ${language === "vi" ? "Vietnamese" : "English"}.
Ensure the response is written in Markdown format and directly usable as a System Instruction. Keep it extremely detailed, actionable, and structured.`;

    const userPrompt = `Hãy thiết kế một System Instruction chuẩn hóa dựa trên các thông số sau:

- **Vai trò (Role):** ${role}
- **Mục tiêu tối thượng (Objective):** ${objective}
- **Chỉ dẫn cụ thể (Guidelines):** 
${guidelineList}
- **Giọng điệu ứng xử (Tone):** ${tone || "Chuyên nghiệp, thẳng thắn"}
- **Cấu trúc đầu ra (Output Format):** ${outputFormat || "Markdown tự do, rành mạch"}
- **Bối cảnh bổ sung (Additional Context):** ${additionalContext || "Không có"}

Yêu cầu cấu trúc đầu ra của System Instruction phải bao gồm các phần chính sau:
# [Tên trợ lý / Vai trò bằng chữ IN HOA]

## 1. Role (Vai trò & Vị thế)
[Phát triển mô tả chi tiết về nhân cách, kiến thức chuyên môn, bối cảnh hoạt động]

## 2. Objective (Mục tiêu tối thượng)
[Mô tả cụ thể trợ lý cần đạt được gì trong mỗi phiên chat, định nghĩa rõ ràng sự thành công]

## 3. Guidelines & Constraints (Chỉ dẫn & Ranh giới cụ thể)
[Mở rộng các chỉ dẫn của người dùng thành các nguyên tắc hoạt động nghiêm ngặt bằng tiếng ${language === "vi" ? "Việt" : "Anh"}. Bao gồm cả các quy tắc phòng vệ (ví dụ: không được bịa đặt thông tin, ranh giới an toàn, từng bước giải quyết vấn đề)]

## 4. Tone & Behavioral Style (Giọng điệu & Hành vi)
[Đặc tả giọng điệu giao tiếp tương ứng với lựa chọn của người dùng, đưa ra quy tắc ứng xử cụ thể khi gặp tình huống phức tạp]

## 5. Standard Output Format (Cấu trúc phản hồi chuẩn hóa)
[Định hình cấu trúc phản hồi mẫu, các thẻ XML/Markdown nếu cần, hướng dẫn chi tiết cách trình bày trực quan]

Hãy phản hồi trực tiếp bằng Markdown của System Instruction hoàn thiện, không cần lời dẫn hay kết luận thân mật, bắt đầu ngay từ tiêu đề chính #.`;

    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: userPrompt,
      config: {
        systemInstruction: systemPrompt,
        temperature: 0.8,
      },
    });

    const generatedText = response.text;
    if (!generatedText) {
      throw new Error("Không nhận được phản hồi từ mô hình AI.");
    }

    res.json({ instruction: generatedText });
  } catch (error: any) {
    console.error("Lỗi tạo System Instruction:", error);
    res.status(500).json({ error: error.message || "Đã xảy ra lỗi hệ thống." });
  }
});

// Start dev server middleware or serve production dist
async function startServer() {
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), "dist");
    app.use(express.static(distPath));
    app.get("*", (req, res) => {
      res.sendFile(path.join(distPath, "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
