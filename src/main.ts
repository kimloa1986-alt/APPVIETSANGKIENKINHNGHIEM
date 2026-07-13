// Declare globals for the external CDN libraries
declare global {
  interface Window {
    docx: any;
    PptxGenJS: any;
  }
}

// Fallback Model List as defined in AI_INSTRUCTIONS
const MODELS_LIST = [
  "gemini-3-flash-preview", // Default
  "gemini-3-pro-preview",    // Backup 1
  "gemini-2.5-flash"         // Backup 2
];

// App State
let apiKey: string = localStorage.getItem("gemini_api_key") || "";
let selectedModel: string = localStorage.getItem("gemini_selected_model") || MODELS_LIST[0];

// Store evaluation report details globally for summarizer and exporter
let lastEvaluationResult: any = null;
let generatedDraftText: string = "";

document.addEventListener("DOMContentLoaded", () => {
  initUI();
  checkApiKeyOnLoad();
});

// Initialize UI Elements & Event Listeners
function initUI() {
  // Tabs switching
  const navItems = document.querySelectorAll(".nav-item");
  const tabPanes = document.querySelectorAll(".tab-pane");

  navItems.forEach(item => {
    item.addEventListener("click", () => {
      const targetTab = item.getAttribute("data-tab");
      
      navItems.forEach(n => n.classList.remove("active"));
      tabPanes.forEach(p => p.classList.remove("active"));

      item.classList.add("active");
      const targetPane = document.getElementById(targetTab!);
      if (targetPane) targetPane.classList.add("active");

      // Auto-fill summarizer if we already have an evaluation
      if (targetTab === "tab-summarizer" && lastEvaluationResult) {
        autoFillSummarizer();
      }
    });
  });

  // Settings Modal opening/closing
  const settingsModal = document.getElementById("settings-modal")!;
  const btnOpenSettings = document.getElementById("btn-open-settings")!;
  const btnCloseSettings = document.getElementById("btn-close-settings")!;
  const btnSaveSettings = document.getElementById("btn-save-settings")!;
  const btnTestConnection = document.getElementById("btn-test-connection")!;
  const settingsApiKey = document.getElementById("settings-api-key") as HTMLInputElement;

  btnOpenSettings.addEventListener("click", () => {
    settingsApiKey.value = apiKey;
    highlightActiveModelCard(selectedModel);
    settingsModal.classList.add("active");
    document.getElementById("settings-modal-alert")?.classList.add("hidden");
  });

  btnCloseSettings.addEventListener("click", () => {
    settingsModal.classList.remove("active");
  });

  // Model cards in Settings Modal
  const modelCards = document.querySelectorAll(".model-card");
  modelCards.forEach(card => {
    card.addEventListener("click", () => {
      modelCards.forEach(c => c.classList.remove("active"));
      card.classList.add("active");
      const modelVal = card.getAttribute("data-model")!;
      localStorage.setItem("gemini_selected_model", modelVal);
      selectedModel = modelVal;
      updateHeaderModelIndicator();
    });
  });

  btnSaveSettings.addEventListener("click", () => {
    const enteredKey = settingsApiKey.value.trim();
    if (!enteredKey) {
      alert("Vui lòng nhập API Key.");
      return;
    }
    apiKey = enteredKey;
    localStorage.setItem("gemini_api_key", apiKey);
    
    updateHeaderModelIndicator();
    settingsModal.classList.remove("active");
    alert("Đã lưu cấu hình thành công!");
  });

  btnTestConnection.addEventListener("click", async () => {
    const testKey = settingsApiKey.value.trim();
    if (!testKey) {
      alert("Vui lòng nhập API Key để kiểm tra.");
      return;
    }
    const logBox = document.getElementById("connection-status-log")!;
    logBox.classList.remove("hidden");
    logBox.className = "connection-status-log";
    logBox.innerHTML = `<span>⏳</span> <span class="status-msg">Đang kiểm tra kết nối tới ${selectedModel}...</span>`;

    try {
      const isOk = await testGeminiConnection(testKey, selectedModel);
      if (isOk) {
        logBox.classList.add("success");
        logBox.innerHTML = `<span>✅</span> <span class="status-msg">Kết nối thành công! Key và Model hoạt động tốt.</span>`;
      } else {
        throw new Error("Không phản hồi.");
      }
    } catch (err: any) {
      logBox.classList.add("error");
      logBox.innerHTML = `<span>❌</span> <span class="status-msg">Kết nối thất bại: ${err.message || err}</span>`;
    }
  });

  // Word count listeners
  const evalContent = document.getElementById("eval-content") as HTMLTextAreaElement;
  evalContent.addEventListener("input", () => {
    const text = evalContent.value;
    const words = text.trim() ? text.trim().split(/\s+/).length : 0;
    const chars = text.length;
    document.getElementById("eval-word-count")!.innerText = words.toString();
    document.getElementById("eval-char-count")!.innerText = chars.toString();
  });

  // Evaluator Form submission
  const evaluatorForm = document.getElementById("evaluator-form")!;
  evaluatorForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    if (!checkApiKeyOrPrompt()) return;

    const title = (document.getElementById("eval-title") as HTMLInputElement).value;
    const field = (document.getElementById("eval-field") as HTMLSelectElement).value;
    const content = evalContent.value;

    await runEvaluation(title, field, content);
  });

  // Re-eval button
  document.getElementById("btn-re-eval")?.addEventListener("click", () => {
    document.getElementById("eval-result")?.classList.add("hidden");
    document.getElementById("evaluator-form")?.classList.remove("hidden");
  });

  // Scroll to summarizer shortcut
  document.getElementById("btn-scroll-to-summarizer")?.addEventListener("click", () => {
    // Switch to tab
    const tabSummarizer = document.querySelector('[data-tab="tab-summarizer"]') as HTMLButtonElement;
    tabSummarizer?.click();
  });

  // Writer form action
  const btnGenerateWrite = document.getElementById("btn-generate-write")!;
  btnGenerateWrite.addEventListener("click", async () => {
    if (!checkApiKeyOrPrompt()) return;

    const topic = (document.getElementById("write-topic") as HTMLInputElement).value;
    const field = (document.getElementById("write-field") as HTMLSelectElement).value;
    const section = (document.getElementById("write-section") as HTMLSelectElement).value;
    const detail = (document.getElementById("write-detail") as HTMLTextAreaElement).value;
    const tone = (document.getElementById("write-tone") as HTMLSelectElement).value;
    const length = (document.getElementById("write-length") as HTMLSelectElement).value;

    if (!topic) {
      alert("Vui lòng nhập ý tưởng chính hoặc đề tài.");
      return;
    }

    await runWriter(topic, field, section, detail, tone, length);
  });

  // Copy draft button
  document.getElementById("btn-copy-draft")?.addEventListener("click", () => {
    if (!generatedDraftText) {
      alert("Không có nội dung để sao chép.");
      return;
    }
    navigator.clipboard.writeText(generatedDraftText);
    alert("Đã sao chép nội dung bản nháp!");
  });

  // Export docx draft
  document.getElementById("btn-export-docx-draft")?.addEventListener("click", () => {
    if (!generatedDraftText) {
      alert("Không có nội dung để xuất bản.");
      return;
    }
    const topic = (document.getElementById("write-topic") as HTMLInputElement).value || "Sang_kien_kinh_nghiem";
    const sectionSelect = document.getElementById("write-section") as HTMLSelectElement;
    const sectionText = sectionSelect.options[sectionSelect.selectedIndex].text;
    exportDocx(topic + "_" + sectionText, generatedDraftText);
  });

  // Summarizer form action
  const summaryForm = document.getElementById("summary-form")!;
  summaryForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    if (!checkApiKeyOrPrompt()) return;

    const author = (document.getElementById("sum-author") as HTMLInputElement).value;
    const job = (document.getElementById("sum-job") as HTMLInputElement).value;
    const unit = (document.getElementById("sum-unit") as HTMLInputElement).value;
    const content = (document.getElementById("sum-content") as HTMLTextAreaElement).value;

    await runSummarizer(author, job, unit, content);
  });

  // Export docx summary Mẫu 2
  document.getElementById("btn-download-docx-sum")?.addEventListener("click", () => {
    if (!lastEvaluationResult || !lastEvaluationResult.summary) {
      alert("Không có dữ liệu tóm tắt để xuất. Vui lòng chạy Trích xuất trước.");
      return;
    }
    exportSummaryTableDocx();
  });

  // Export pptx slides
  document.getElementById("btn-download-pptx-slides")?.addEventListener("click", () => {
    if (!lastEvaluationResult || !lastEvaluationResult.slides) {
      alert("Không có dữ liệu slides để xuất. Vui lòng chạy Trích xuất trước.");
      return;
    }
    exportSlidesPptx();
  });

  // Initial update of Header indicator
  updateHeaderModelIndicator();
}

function checkApiKeyOnLoad() {
  if (!apiKey) {
    const settingsModal = document.getElementById("settings-modal")!;
    settingsModal.classList.add("active");
    document.getElementById("settings-modal-alert")?.classList.remove("hidden");
  }
}

function checkApiKeyOrPrompt(): boolean {
  if (!apiKey) {
    const settingsModal = document.getElementById("settings-modal")!;
    settingsModal.classList.add("active");
    document.getElementById("settings-modal-alert")?.classList.remove("hidden");
    alert("Vui lòng cấu hình API Key trước khi sử dụng.");
    return false;
  }
  return true;
}

function highlightActiveModelCard(model: string) {
  const cards = document.querySelectorAll(".model-card");
  cards.forEach(card => {
    if (card.getAttribute("data-model") === model) {
      card.classList.add("active");
    } else {
      card.classList.remove("active");
    }
  });
}

function updateHeaderModelIndicator() {
  const displayModelName = document.getElementById("display-model-name")!;
  const indicatorDot = document.querySelector("#current-model-badge .indicator-dot")!;
  
  displayModelName.innerText = selectedModel;
  
  if (apiKey) {
    indicatorDot.className = "indicator-dot online";
    document.getElementById("get-key-prompt")?.classList.add("hidden");
  } else {
    indicatorDot.className = "indicator-dot offline";
    document.getElementById("get-key-prompt")?.classList.remove("hidden");
  }
}

// Call Gemini API with automatic model fallbacks & retries on failure
async function callGeminiAPI(prompt: string, expectJson: boolean = false): Promise<string> {
  let lastError: any = null;
  
  // Try each model in the list in sequence
  for (let i = 0; i < MODELS_LIST.length; i++) {
    const currentModel = MODELS_LIST[i];
    console.log(`Attempting call with model: ${currentModel}`);
    
    // Update indicator UI
    const loadingModelStep = document.getElementById("step-model");
    if (loadingModelStep) {
      loadingModelStep.className = "progress-step active";
      loadingModelStep.querySelector(".step-status")!.innerHTML = `Đang chạy (${currentModel})`;
    }

    try {
      const url = `https://generativelanguage.googleapis.com/v1beta/models/${currentModel}:generateContent?key=${apiKey}`;
      const requestBody: any = {
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: {
          temperature: 0.7,
        }
      };

      if (expectJson) {
        requestBody.generationConfig.responseMimeType = "application/json";
      }

      const response = await fetch(url, {
        method: "POST",
        headers: {
          "Content-Type": "application/json"
        },
        body: JSON.stringify(requestBody)
      });

      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`HTTP ${response.status}: ${errorText || response.statusText}`);
      }

      const data = await response.json();
      const generatedText = data.candidates?.[0]?.content?.parts?.[0]?.text;
      
      if (!generatedText) {
        throw new Error("Không nhận được nội dung phản hồi từ API.");
      }

      // Success! Update UI and return
      if (loadingModelStep) {
        loadingModelStep.className = "progress-step success";
        loadingModelStep.querySelector(".step-status")!.innerHTML = "Xong";
      }
      return generatedText;
    } catch (err: any) {
      console.warn(`Model ${currentModel} failed:`, err);
      lastError = err;
      
      // Update UI for this step showing retry/fail
      if (loadingModelStep) {
        loadingModelStep.className = "progress-step error";
        loadingModelStep.querySelector(".step-status")!.innerHTML = `Lỗi model ${i + 1}`;
      }
      
      // Auto-retry with the next model
      continue;
    }
  }

  // If we reach here, all models failed
  throw lastError || new Error("Tất cả các model AI đều không phản hồi.");
}

// Test Connection Helper
async function testGeminiConnection(key: string, model: string): Promise<boolean> {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${key}`;
  const response = await fetch(url, {
    method: "POST",
    headers: {
      "Content-Type": "application/json"
    },
    body: JSON.stringify({
      contents: [{ parts: [{ text: "Hello! Reply with OK if you hear me." }] }],
      generationConfig: {
        maxOutputTokens: 10,
        temperature: 0.1
      }
    })
  });
  
  if (!response.ok) {
    throw new Error(`Lỗi kết nối (${response.status})`);
  }
  const data = await response.json();
  return !!data.candidates?.[0]?.content?.parts?.[0]?.text;
}

// Auto-fill summarizer from last evaluation
function autoFillSummarizer() {
  if (!lastEvaluationResult) return;
  
  const titleInput = document.getElementById("eval-title") as HTMLInputElement;
  const contentInput = document.getElementById("eval-content") as HTMLTextAreaElement;
  
  const sumContent = document.getElementById("sum-content") as HTMLTextAreaElement;
  if (sumContent && !sumContent.value) {
    sumContent.value = contentInput.value;
  }
}

// Main evaluation runner
async function runEvaluation(title: string, field: string, content: string) {
  const form = document.getElementById("evaluator-form")!;
  const loader = document.getElementById("eval-loading")!;
  const errorConsole = document.getElementById("eval-error-console")!;
  const resultCard = document.getElementById("eval-result")!;

  // Reset UI state
  form.classList.add("hidden");
  loader.classList.remove("hidden");
  errorConsole.classList.add("hidden");
  resultCard.classList.add("hidden");

  resetLoadingSteps();

  const prompt = `Bạn là một thành viên chủ chốt trong Hội đồng thẩm định và chấm điểm sáng kiến kinh nghiệm (SKKN) của Sở Giáo dục và Đào tạo tỉnh Đắk Lắk.
Hãy đánh giá tài liệu sau một cách nghiêm túc, chặt chẽ, tuân thủ đúng Quy chế ban hành kèm Quyết định số 658/QĐ-SGDĐT của Giám đốc Sở GDĐT Đắk Lắk.

Thông tin sáng kiến:
- Tên sáng kiến: "${title}"
- Lĩnh vực: "${field}"
- Nội dung sáng kiến:
"""
${content}
"""

Hãy thực hiện đánh giá kỹ lưỡng, tính điểm chính xác cho 3 Tiêu chuẩn (10 Tiêu chí) sau:
1. TIÊU CHUẨN 1: Tính khoa học, sư phạm (Tối đa 20 điểm - gồm 4 tiêu chí, mỗi tiêu chí tối đa 5 điểm).
2. TIÊU CHUẨN 2: Tính mới, tính sáng tạo (Tối đa 50 điểm - gồm 4 tiêu chí: TC1 tối đa 10đ, TC2 tối đa 10đ, TC3 tối đa 20đ, TC4 tối đa 10đ).
3. TIÊU CHUẨN 3: Tính hiệu quả, thực tiễn (Tối đa 30 điểm - gồm 2 tiêu chí, mỗi tiêu chí tối đa 15 điểm).

Quy tắc xếp loại:
- Loại A (Tốt): từ 85 đến 100 điểm, trong đó điểm Tiêu chuẩn 2 phải đạt từ 40 điểm trở lên.
- Loại B (Khá): từ 75 đến 84 điểm.
- Loại C (Trung bình): từ 60 đến 74 điểm.
- Không xếp loại: dưới 60 điểm.

Bạn cũng cần trích xuất tóm tắt sáng kiến (theo cấu trúc Mẫu 2) và phác thảo cấu trúc slide thuyết trình (gồm 8 slide) để bảo vệ sáng kiến trước Hội đồng.

Yêu cầu phản hồi bằng định dạng JSON duy nhất, có cấu trúc chính xác như sau:
{
  "std1_score": [số điểm Tiêu chuẩn 1, ví dụ: 17.5],
  "std1_comment": "[Nhận xét chi tiết cho Tiêu chuẩn 1]",
  "std2_score": [số điểm Tiêu chuẩn 2, ví dụ: 42],
  "std2_comment": "[Nhận xét chi tiết cho Tiêu chuẩn 2]",
  "std3_score": [số điểm Tiêu chuẩn 3, ví dụ: 25.5],
  "std3_comment": "[Nhận xét chi tiết cho Tiêu chuẩn 3]",
  "total_score": [tổng điểm từ 3 tiêu chuẩn],
  "grade": "[Xếp loại: A hoặc B hoặc C hoặc KXL]",
  "comments": "[Nhận xét chung toàn diện về ưu điểm, nhược điểm, bố cục, định dạng của sáng kiến viết bằng markdown]",
  "improvements": [
    "[Khuyến nghị cải tiến 1]",
    "[Khuyến nghị cải tiến 2]",
    "[Khuyến nghị cải tiến 3]"
  ],
  "summary": {
    "field": "${field}",
    "core": "[Tóm tắt giải pháp đổi mới, sáng tạo ngắn gọn trong khoảng 1/3 trang A4 (khoảng 150-200 từ)]",
    "scope": "[Phạm vi áp dụng và khả năng phổ biến trong ngành giáo dục]",
    "time": "[Thời điểm áp dụng thực tế]",
    "efficiency": "[Hiệu quả mang lại cụ thể]"
  },
  "slides": [
    {
      "num": 1,
      "title": "[Tiêu đề Slide 1 - Trang bìa bảo vệ sáng kiến]",
      "content": "- Dòng 1\\n- Dòng 2"
    },
    ...
  ]
}

Tuyệt đối không trả lời bằng lời dẫn, chỉ xuất duy nhất chuỗi JSON hợp lệ.`;

  try {
    // Step 1: Model active state handled inside callGeminiAPI
    const stepStd1 = document.getElementById("step-std1")!;
    stepStd1.className = "progress-step active";
    stepStd1.querySelector(".step-status")!.innerHTML = "Đang phân tích...";

    // Run AI call
    const responseJsonStr = await callGeminiAPI(prompt, true);

    // Update standard steps to show progress simulation (since we fetched everything in one detailed call)
    stepStd1.className = "progress-step success";
    stepStd1.querySelector(".step-status")!.innerHTML = "Hoàn tất";

    const stepStd2 = document.getElementById("step-std2")!;
    stepStd2.className = "progress-step success";
    stepStd2.querySelector(".step-status")!.innerHTML = "Hoàn tất";

    const stepStd3 = document.getElementById("step-std3")!;
    stepStd3.className = "progress-step success";
    stepStd3.querySelector(".step-status")!.innerHTML = "Hoàn tất";

    const stepFinish = document.getElementById("step-finish")!;
    stepFinish.className = "progress-step active";
    stepFinish.querySelector(".step-status")!.innerHTML = "Tổng hợp...";

    // Parse Response
    const parsedData = JSON.parse(responseJsonStr);
    
    // Store in global state
    lastEvaluationResult = parsedData;
    lastEvaluationResult.title = title;
    
    // Save to localStorage for persistence
    localStorage.setItem("last_eval_result", JSON.stringify(lastEvaluationResult));

    // Render results on Dashboard
    renderEvaluationResults(parsedData);

    stepFinish.className = "progress-step success";
    stepFinish.querySelector(".step-status")!.innerHTML = "Xong";

    // Show result board after brief visual delay
    setTimeout(() => {
      loader.classList.add("hidden");
      resultCard.classList.remove("hidden");
    }, 800);

  } catch (err: any) {
    console.error("Evaluation failed:", err);
    
    // Stop all steps and mark as stopped due to error
    const steps = document.querySelectorAll(".progress-steps .progress-step");
    steps.forEach(step => {
      if (step.classList.contains("active") || step.querySelector(".step-status")?.innerHTML === "Đang chờ") {
        step.className = "progress-step error";
        step.querySelector(".step-status")!.innerHTML = "Đã dừng do lỗi";
      }
    });

    errorConsole.classList.remove("hidden");
    document.getElementById("eval-error-message")!.innerText = err.message || err;
  }
}

function resetLoadingSteps() {
  const steps = document.querySelectorAll(".progress-steps .progress-step");
  steps.forEach(step => {
    step.className = "progress-step";
    step.querySelector(".step-status")!.innerHTML = "Đang chờ";
  });
}

function renderEvaluationResults(data: any) {
  document.getElementById("result-skkn-title")!.innerText = data.title || "Tên Sáng Kiến";
  document.getElementById("result-total-score")!.innerText = data.total_score.toString();

  // Ring Progress Bar math: circumference = 2 * pi * r (r=42 -> 263.89)
  const circle = document.getElementById("result-score-ring") as SVGCircleElement;
  if (circle) {
    const strokeOffset = 263.89 - (data.total_score / 100) * 263.89;
    circle.style.strokeDashoffset = strokeOffset.toString();
  }

  // Grade Badge Color & Text
  const gradeBadge = document.getElementById("result-grade-badge")!;
  gradeBadge.className = "grade-badge";
  let gradeText = "";
  if (data.grade === "A") {
    gradeBadge.classList.add("loai-a");
    gradeText = "Loại A (Tốt)";
  } else if (data.grade === "B") {
    gradeBadge.classList.add("loai-b");
    gradeText = "Loại B (Khá)";
  } else if (data.grade === "C") {
    gradeBadge.classList.add("loai-c");
    gradeText = "Loại C (Trung bình)";
  } else {
    gradeBadge.classList.add("loai-kxl");
    gradeText = "Không xếp loại";
  }
  gradeBadge.innerText = gradeText;

  // Sub-scores
  document.getElementById("score-std1")!.innerText = data.std1_score.toString();
  document.getElementById("score-std2")!.innerText = data.std2_score.toString();
  document.getElementById("score-std3")!.innerText = data.std3_score.toString();

  // Progress fills
  (document.querySelector(".progress-bar-fill.progress-std1") as HTMLElement).style.width = `${(data.std1_score / 20) * 100}%`;
  (document.querySelector(".progress-bar-fill.progress-std2") as HTMLElement).style.width = `${(data.std2_score / 50) * 100}%`;
  (document.querySelector(".progress-bar-fill.progress-std3") as HTMLElement).style.width = `${(data.std3_score / 30) * 100}%`;

  // Improvement checklist
  const impList = document.getElementById("result-improvements")!;
  impList.innerHTML = "";
  if (data.improvements && data.improvements.length > 0) {
    data.improvements.forEach((imp: string) => {
      const li = document.createElement("li");
      li.innerText = imp;
      impList.appendChild(li);
    });
  } else {
    impList.innerHTML = "<li>Sáng kiến đạt chất lượng rất cao, không cần cải tiến nhiều.</li>";
  }

  // Comments
  const parsedMarkdown = parseSimpleMarkdown(data.comments);
  document.getElementById("result-comments")!.innerHTML = `
    ${parsedMarkdown}
    <h3>Nhận xét chi tiết từng Tiêu chuẩn:</h3>
    <p><strong>Tiêu chuẩn 1 (Tính khoa học, sư phạm):</strong> ${data.std1_comment}</p>
    <p><strong>Tiêu chuẩn 2 (Tính mới, tính sáng tạo):</strong> ${data.std2_comment}</p>
    <p><strong>Tiêu chuẩn 3 (Tính hiệu quả, thực tiễn):</strong> ${data.std3_comment}</p>
  `;
}

// Simple helper to convert basic markdown headers, bold, bullets to HTML
function parseSimpleMarkdown(md: string): string {
  if (!md) return "";
  let html = md;
  // Replace headers
  html = html.replace(/^### (.*$)/gim, '<h3>$1</h3>');
  html = html.replace(/^## (.*$)/gim, '<h3>$1</h3>');
  html = html.replace(/^# (.*$)/gim, '<h2>$1</h2>');
  // Bold
  html = html.replace(/\*\*(.*?)\*\*/g, '<strong>$1</strong>');
  // Bullets
  html = html.replace(/^\s*-\s*(.*$)/gim, '<li>$1</li>');
  html = html.replace(/(<li>.*<\/li>)/sim, '<ul>$1</ul>');
  // Linebreaks
  html = html.replace(/\n/g, '<br>');
  return html;
}

// Writer logic
async function runWriter(topic: string, field: string, section: string, detail: string, tone: string, length: string) {
  const resultBox = document.getElementById("draft-result-box")!;
  const errorBox = document.getElementById("writer-error")!;
  
  resultBox.innerHTML = '<p class="placeholder-text">⏳ Đang phân tích ý tưởng và triển khai bản viết nháp. Vui lòng chờ...</p>';
  errorBox.classList.add("hidden");

  let sectionDesc = "";
  if (section === "all_outline") sectionDesc = "Dàn ý chi tiết cho 3 phần: I. Mở đầu, II. Nội dung (cơ sở lý luận, thực trạng, các giải pháp cụ thể), III. Kết luận & Kiến nghị theo Phụ lục 1.";
  else if (section === "intro") sectionDesc = "Phần I: Mở đầu, gồm các đề mục: Lý do chọn đề tài, Mục tiêu của đề tài, Đối tượng và phạm vi nghiên cứu, Giới hạn đề tài, Phương pháp nghiên cứu.";
  else if (section === "basis") sectionDesc = "Phần II.1: Cơ sở lý luận (Trình bày ngắn gọn, súc tích cơ sở lý thuyết liên quan đến đề tài).";
  else if (section === "state") sectionDesc = "Phần II.2: Thực trạng vấn đề nghiên cứu (Phân tích, đánh giá thực trạng học sinh/đơn vị học tập, chỉ rõ các hạn chế của cách làm cũ và số liệu thực tiễn).";
  else if (section === "solutions") sectionDesc = "Phần II.3: Các giải pháp cụ thể để giải quyết vấn đề (Trình bày chi tiết từng giải pháp dưới dạng các mục riêng 3.1, 3.2... Gồm: Tên giải pháp, Mục tiêu, Nội dung, Cách thức thực hiện và Điều kiện thực hiện).";
  else if (section === "results") sectionDesc = "Phần II.4: Kết quả khảo nghiệm (Chứng minh giá trị khoa học, xác định thước đo hiệu quả cụ thể bằng các số liệu minh họa định tính/định lượng).";
  else if (section === "conclusion") sectionDesc = "Phần III: Kết luận & Kiến nghị (Tóm tắt kết quả nghiên cứu không số liệu, các đề xuất kiến nghị xuất phát từ nội dung sáng kiến).";

  const prompt = `Bạn là một trợ lý viết sáng kiến kinh nghiệm (SKKN) chuyên nghiệp trong ngành Giáo dục Đắk Lắk.
Hãy hỗ trợ viết bản nháp chất lượng cao cho phần sau:

- **Đề tài/Ý tưởng:** "${topic}"
- **Lĩnh vực:** "${field}"
- **Phần cần viết:** "${sectionDesc}"
- **Dữ liệu/Bối cảnh thực tế bổ sung:** "${detail || "Không có"}"
- **Giọng điệu văn phong:** "${tone}"
- **Độ dài mong muốn:** "${length}"

Yêu cầu định dạng:
- Tuân thủ cấu trúc của Phụ lục 1.
- Viết văn phong sư phạm chuẩn mực, phân tích sâu sắc, khoa học, thực tế.
- Trình bày rõ ràng bằng markdown. Bắt đầu trực tiếp bằng nội dung viết nháp, không chào hỏi thân mật.`;

  try {
    const textResult = await callGeminiAPI(prompt, false);
    generatedDraftText = textResult;
    resultBox.innerHTML = parseSimpleMarkdown(textResult);
  } catch (err: any) {
    console.error("Writer failed:", err);
    resultBox.innerHTML = '<p class="placeholder-text">❌ Đã xảy ra lỗi khi tạo nội dung.</p>';
    errorBox.classList.remove("hidden");
    document.getElementById("writer-error-msg")!.innerText = err.message || err;
  }
}

// Summarizer logic
async function runSummarizer(author: string, job: string, unit: string, content: string) {
  const loader = document.getElementById("sum-loading")!;
  const resultPanel = document.getElementById("summarizer-results-panel")!;
  const errorConsole = document.getElementById("sum-error-console")!;

  loader.classList.remove("hidden");
  resultPanel.classList.add("hidden");
  errorConsole.classList.add("hidden");

  // If we don't have an evaluation result, or it belongs to a different title, let's create a temporary one
  if (!lastEvaluationResult) {
    lastEvaluationResult = {
      title: "Đề tài Sáng kiến Kinh nghiệm",
      grade: "A",
      total_score: 85
    };
  }

  // Update author, job, unit details
  lastEvaluationResult.author = author;
  lastEvaluationResult.job = job;
  lastEvaluationResult.unit = unit;

  const prompt = `Dựa trên văn bản sáng kiến kinh nghiệm sau, hãy trích xuất thông tin tóm tắt chuẩn chỉnh để điền vào Mẫu 2 (Phụ lục 3) và thiết kế slide thuyết trình bảo vệ (8 slide).

Nội dung sáng kiến:
"""
${content}
"""

Yêu cầu phản hồi bằng định dạng JSON duy nhất, có cấu trúc chính xác như sau:
{
  "field": "[Lĩnh vực chuyên môn, ví dụ: Toán, Tin học, Quản lý...]",
  "core": "[Tóm tắt các giải pháp đổi mới sáng tạo, nêu rõ điểm mới một cách ngắn gọn trong 1/3 trang A4 (khoảng 150-200 từ)]",
  "scope": "[Phạm vi áp dụng và khả năng phổ biến trong ngành giáo dục]",
  "time": "[Thời điểm áp dụng thực tế, ví dụ: Năm học 2025-2026]",
  "efficiency": "[Hiệu quả mang lại thực tiễn tại đơn vị, kèm số liệu nếu có]",
  "slides": [
    {
      "num": 1,
      "title": "Trang bìa",
      "content": "Báo cáo bảo vệ sáng kiến\\nĐề tài: [Tên đề tài]\\nTác giả: ${author}\\nĐơn vị: ${unit}"
    },
    {
      "num": 2,
      "title": "Lý do chọn đề tài",
      "content": "- Điểm cốt lõi 1\\n- Điểm cốt lõi 2\\n- Mục tiêu nghiên cứu"
    },
    {
      "num": 3,
      "title": "Thực trạng vấn đề",
      "content": "- Thuận lợi và khó khăn\\n- Các hạn chế của cách làm cũ\\n- Số liệu khảo sát thực trạng"
    },
    {
      "num": 4,
      "title": "Các giải pháp thực hiện",
      "content": "- Liệt kê tên các giải pháp chính (Giải pháp 1, Giải pháp 2...)\\n- Cách thức thực hiện cốt lõi"
    },
    {
      "num": 5,
      "title": "Chi tiết Giải pháp trọng tâm",
      "content": "- Cách triển khai thực tế giải pháp mới\\n- Các điều kiện cần có để thực hiện"
    },
    {
      "num": 6,
      "title": "Hiệu quả ứng dụng",
      "content": "- Kết quả so sánh đối chứng trước và sau khi áp dụng\\n- Số liệu định tính và định lượng minh họa"
    },
    {
      "num": 7,
      "title": "Kết luận & Kiến nghị",
      "content": "- Giá trị khoa học và khả năng nhân rộng\\n- Đề xuất kiến nghị với các cấp quản lý"
    },
    {
      "num": 8,
      "title": "Lời cảm ơn",
      "content": "Trân trọng cảm ơn Hội đồng thẩm định đã lắng nghe!\\nTác giả: ${author}"
    }
  ]
}

Chỉ trả về JSON duy nhất, không thêm lời dẫn.`;

  try {
    // Reuse callGeminiAPI which handles fallback
    const responseJsonStr = await callGeminiAPI(prompt, true);
    const parsedSum = JSON.parse(responseJsonStr);

    // Merge into global state
    lastEvaluationResult.summary = parsedSum;
    lastEvaluationResult.slides = parsedSum.slides;
    localStorage.setItem("last_eval_result", JSON.stringify(lastEvaluationResult));

    // Render Table
    document.getElementById("td-skkn-title")!.innerText = lastEvaluationResult.title;
    document.getElementById("td-skkn-author")!.innerText = author;
    document.getElementById("td-skkn-job")!.innerText = job;
    document.getElementById("td-skkn-unit")!.innerText = unit;

    document.getElementById("sum-td-field")!.innerText = parsedSum.field;
    document.getElementById("sum-td-core")!.innerText = parsedSum.core;
    document.getElementById("sum-td-scope")!.innerText = parsedSum.scope;
    document.getElementById("sum-td-time")!.innerText = parsedSum.time;
    document.getElementById("sum-td-efficiency")!.innerText = parsedSum.efficiency;

    document.getElementById("td-skkn-grade")!.innerText = lastEvaluationResult.grade || "A";

    // Render Slide Preview Cards
    renderSlidePreviews(parsedSum.slides);

    loader.classList.add("hidden");
    resultPanel.classList.remove("hidden");

  } catch (err: any) {
    console.error("Summarizer failed:", err);
    loader.classList.add("hidden");
    alert("Đã xảy ra lỗi khi trích xuất tóm tắt: " + (err.message || err));
  }
}

function renderSlidePreviews(slides: any[]) {
  const grid = document.getElementById("slide-preview-grid")!;
  grid.innerHTML = "";

  slides.forEach(slide => {
    const card = document.createElement("div");
    card.className = "slide-thumb";
    
    const formattedContent = slide.content.replace(/\n/g, '<br>');
    
    card.innerHTML = `
      <div class="slide-num">SLIDE ${slide.num}</div>
      <div class="slide-title-thumb">${slide.title}</div>
      <div class="slide-desc-thumb">${formattedContent}</div>
    `;
    grid.appendChild(card);
  });
}

/* =========================================================================
   DOCX EXPORTING FUNCTIONALITY USING DOCX LIBRARY IN CLIENT
   ========================================================================= */
function exportDocx(filename: string, markdownContent: string) {
  if (!window.docx) {
    alert("Không tìm thấy thư viện docx. Vui lòng tải lại trang.");
    return;
  }

  const { Document, Packer, Paragraph, TextRun, HeadingLevel } = window.docx;

  // Process text lines to build docx paragraphs
  const lines = markdownContent.split("\n");
  const children: any[] = [];

  // Add Document Header Title
  children.push(new Paragraph({
    text: "BẢN THẢO SÁNG KIẾN KINH NGHIỆM 2026",
    heading: HeadingLevel.HEADING_1,
    spacing: { after: 300 }
  }));

  lines.forEach(line => {
    const trimmed = line.trim();
    if (!trimmed) return;

    if (trimmed.startsWith("###")) {
      children.push(new Paragraph({
        text: trimmed.replace("###", "").trim(),
        heading: HeadingLevel.HEADING_3,
        spacing: { before: 200, after: 100 }
      }));
    } else if (trimmed.startsWith("##")) {
      children.push(new Paragraph({
        text: trimmed.replace("##", "").trim(),
        heading: HeadingLevel.HEADING_2,
        spacing: { before: 250, after: 120 }
      }));
    } else if (trimmed.startsWith("#")) {
      children.push(new Paragraph({
        text: trimmed.replace("#", "").trim(),
        heading: HeadingLevel.HEADING_1,
        spacing: { before: 300, after: 150 }
      }));
    } else if (trimmed.startsWith("-") || trimmed.startsWith("*")) {
      children.push(new Paragraph({
        text: trimmed.substring(1).trim(),
        bullet: { level: 0 },
        spacing: { after: 100 }
      }));
    } else {
      children.push(new Paragraph({
        children: [
          new TextRun({
            text: trimmed,
            font: "Times New Roman",
            size: 28 // 14pt (size is in half-points)
          })
        ],
        spacing: { after: 150, line: 360 } // Line spacing 1.5 (360 dxa)
      }));
    }
  });

  const doc = new Document({
    sections: [{
      properties: {},
      children: children
    }]
  });

  Packer.toBlob(doc).then((blob: Blob) => {
    saveAsFile(blob, `${filename.replace(/\s+/g, "_")}.docx`);
  });
}

// Export Summary Table Mẫu 2
function exportSummaryTableDocx() {
  if (!window.docx) {
    alert("Thư viện docx chưa được tải.");
    return;
  }

  const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, AlignmentType } = window.docx;
  
  const sum = lastEvaluationResult.summary;
  const author = lastEvaluationResult.author || "N/A";
  const job = lastEvaluationResult.job || "N/A";
  const unit = lastEvaluationResult.unit || "N/A";

  const table = new Table({
    width: {
      size: 100,
      type: WidthType.PERCENTAGE,
    },
    rows: [
      // Header row
      new TableRow({
        children: [
          new TableCell({
            children: [new Paragraph({ text: "TT", alignment: AlignmentType.CENTER })],
            width: { size: 5, type: WidthType.PERCENTAGE }
          }),
          new TableCell({
            children: [new Paragraph({ text: "Tên sáng kiến / Giải pháp", alignment: AlignmentType.CENTER })],
            width: { size: 25, type: WidthType.PERCENTAGE }
          }),
          new TableCell({
            children: [new Paragraph({ text: "Tác giả", alignment: AlignmentType.CENTER })],
            width: { size: 15, type: WidthType.PERCENTAGE }
          }),
          new TableCell({
            children: [new Paragraph({ text: "Tóm tắt sáng kiến (Lĩnh vực, nội dung giải pháp, phạm vi áp dụng, thời điểm, hiệu quả)", alignment: AlignmentType.CENTER })],
            width: { size: 45, type: WidthType.PERCENTAGE }
          }),
          new TableCell({
            children: [new Paragraph({ text: "Xếp loại", alignment: AlignmentType.CENTER })],
            width: { size: 10, type: WidthType.PERCENTAGE }
          })
        ]
      }),
      // Content row
      new TableRow({
        children: [
          new TableCell({
            children: [new Paragraph({ text: "1", alignment: AlignmentType.CENTER })]
          }),
          new TableCell({
            children: [new Paragraph({
              children: [new TextRun({ text: lastEvaluationResult.title, bold: true })]
            })]
          }),
          new TableCell({
            children: [
              new Paragraph({ children: [new TextRun({ text: author, bold: true })] }),
              new Paragraph({ text: `Chức vụ: ${job}` }),
              new Paragraph({ text: `Đơn vị: ${unit}` })
            ]
          }),
          new TableCell({
            children: [
              new Paragraph({ children: [new TextRun({ text: "- Lĩnh vực: ", bold: true }), new TextRun(sum.field)] }),
              new Paragraph({ children: [new TextRun({ text: "- Nội dung sáng kiến: ", bold: true }), new TextRun(sum.core)] }),
              new Paragraph({ children: [new TextRun({ text: "- Phạm vi áp dụng: ", bold: true }), new TextRun(sum.scope)] }),
              new Paragraph({ children: [new TextRun({ text: "- Thời điểm: ", bold: true }), new TextRun(sum.time)] }),
              new Paragraph({ children: [new TextRun({ text: "- Hiệu quả: ", bold: true }), new TextRun(sum.efficiency)] })
            ]
          }),
          new TableCell({
            children: [new Paragraph({
              children: [new TextRun({ text: lastEvaluationResult.grade || "A", bold: true })],
              alignment: AlignmentType.CENTER
            })]
          })
        ]
      })
    ]
  });

  const doc = new Document({
    sections: [{
      children: [
        new Paragraph({
          children: [new TextRun({ text: "Mẫu 2: DANH SÁCH TÓM TẮT SÁNG KIẾN ĐỀ NGHỊ ĐÁNH GIÁ, CÔNG NHẬN", bold: true, size: 28 })],
          alignment: AlignmentType.CENTER,
          spacing: { after: 300 }
        }),
        table
      ]
    }]
  });

  Packer.toBlob(doc).then((blob: Blob) => {
    saveAsFile(blob, `Mau2_TomTat_SangKien_${author.replace(/\s+/g, "_")}.docx`);
  });
}

/* =========================================================================
   POWERPOINT EXPORTING FUNCTIONALITY USING PPTXGENJS LIBRARY IN CLIENT
   ========================================================================= */
function exportSlidesPptx() {
  if (!window.PptxGenJS) {
    alert("Thư viện PptxGenJS chưa được tải.");
    return;
  }

  const pptx = new window.PptxGenJS();
  pptx.layout = "LAYOUT_16x9";

  const slidesData = lastEvaluationResult.slides;
  const author = lastEvaluationResult.author || "Tác giả";

  slidesData.forEach((slideItem: any) => {
    const slide = pptx.addSlide();
    
    // Slide Background Color (Matching our Premium Dark design scheme)
    slide.background = { fill: "0b0f19" };

    // Draw Slide Accent Border
    slide.addShape(pptx.shapes.RECTANGLE, {
      x: 0,
      y: 0,
      w: "100%",
      h: 0.15,
      fill: "6366f1"
    });

    // Add Slide Title
    slide.addText(slideItem.title, {
      x: 0.8,
      y: 0.6,
      w: 8.5,
      h: 0.8,
      fontSize: 24,
      bold: true,
      color: "6366f1",
      fontFace: "Arial"
    });

    // Add Slide Content
    const bulletLines = slideItem.content.split("\n").map((line: string) => {
      let cleanLine = line.trim();
      if (cleanLine.startsWith("-") || cleanLine.startsWith("*")) {
        cleanLine = cleanLine.substring(1).trim();
      }
      return { text: cleanLine, options: { bullet: true, color: "f3f4f6", fontSize: 16 } };
    });

    slide.addText(bulletLines, {
      x: 0.8,
      y: 1.6,
      w: 11.5,
      h: 4.0,
      fontFace: "Arial",
      lineSpacing: 24
    });

    // Footer Text
    slide.addText(`Báo cáo Sáng kiến Kinh nghiệm 2026 - Tác giả: ${author}`, {
      x: 0.8,
      y: 5.8,
      w: 10,
      h: 0.3,
      fontSize: 10,
      color: "9ca3af",
      fontFace: "Arial"
    });
  });

  pptx.writeFile({ fileName: `Slide_BaoVe_SKKN_${author.replace(/\s+/g, "_")}.pptx` });
}

// Save Blob Helper
function saveAsFile(blob: Blob, filename: string) {
  const url = window.URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  window.URL.revokeObjectURL(url);
}
