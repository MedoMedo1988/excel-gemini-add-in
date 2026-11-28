/* global CustomFunctions, Office */

const GEMINI_STORAGE_KEYS = {
  API_KEY: "gemini_excel_api_key",
  MODEL: "gemini_excel_model",
  CACHE: "gemini_excel_formula_cache_v1"
};

const DEFAULT_GEMINI_MODEL = "gemini-3.5-flash-lite";
const MAX_CACHE_ENTRIES = 1000;

// In-memory + localStorage smart cache so Excel recalculations don't waste API quota
let memoryCache = {};
try {
  const saved = localStorage.getItem(GEMINI_STORAGE_KEYS.CACHE);
  if (saved) memoryCache = JSON.parse(saved);
} catch (_) {
  memoryCache = {};
}

function saveCache() {
  try {
    const keys = Object.keys(memoryCache);
    if (keys.length > MAX_CACHE_ENTRIES) {
      const toRemove = keys.slice(0, keys.length - MAX_CACHE_ENTRIES);
      toRemove.forEach((k) => delete memoryCache[k]);
    }
    localStorage.setItem(GEMINI_STORAGE_KEYS.CACHE, JSON.stringify(memoryCache));
  } catch (_) {
    // Ignore storage quota errors
  }
}

function clearGeminiFormulaCache() {
  memoryCache = {};
  try {
    localStorage.removeItem(GEMINI_STORAGE_KEYS.CACHE);
  } catch (_) {}
}

function getGeminiCacheCount() {
  return Object.keys(memoryCache).length;
}

// Simple rate-limiting queue so dragging a formula across many rows runs smoothly
let requestQueue = Promise.resolve();
function enqueueRequest(taskFn) {
  const resultPromise = requestQueue.then(async () => {
    const res = await taskFn();
    await new Promise((r) => setTimeout(r, 250));
    return res;
  });
  requestQueue = resultPromise.catch(() => {});
  return resultPromise;
}

function formatMatrixContext(matrix) {
  if (matrix === null || matrix === undefined) return "";
  if (!Array.isArray(matrix)) return String(matrix);
  return matrix
    .map((row) =>
      Array.isArray(row)
        ? row.map((cell) => (cell === null || cell === undefined ? "" : String(cell))).join(" | ")
        : String(row)
    )
    .filter((line) => line.replace(/\|/g, "").trim().length > 0)
    .join("\n");
}

async function callGeminiApi(promptText, systemInstruction) {
  const apiKey = (localStorage.getItem(GEMINI_STORAGE_KEYS.API_KEY) || "").trim();
  const model = (localStorage.getItem(GEMINI_STORAGE_KEYS.MODEL) || DEFAULT_GEMINI_MODEL).trim();

  if (!apiKey) {
    return "⚠️ يرجى إدخال مفتاح Gemini API من اللوحة الجانبية أولاً";
  }

  const cacheKey = `${model}::${systemInstruction || ""}::${promptText}`;
  if (memoryCache[cacheKey]) {
    return memoryCache[cacheKey];
  }

  return enqueueRequest(async () => {
    if (memoryCache[cacheKey]) {
      return memoryCache[cacheKey];
    }

    const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent?key=${encodeURIComponent(apiKey)}`;
    const body = {
      contents: [{ role: "user", parts: [{ text: promptText }] }],
      generationConfig: {
        temperature: 0.2
      }
    };
    if (systemInstruction) {
      body.systemInstruction = { parts: [{ text: systemInstruction }] };
    }

    for (let attempt = 0; attempt < 3; attempt++) {
      try {
        const resp = await fetch(url, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(body)
        });

        if (resp.status === 429 && attempt < 2) {
          await new Promise((r) => setTimeout(r, 1500 * (attempt + 1)));
          continue;
        }

        const data = await resp.json();
        if (!resp.ok) {
          const errMsg = data?.error?.message || `HTTP ${resp.status}`;
          return `خطأ: ${errMsg}`;
        }

        const text = data?.candidates?.[0]?.content?.parts
          ?.map((p) => p.text || "")
          .join("")
          .trim();

        if (!text) return "لا توجد إجابة";

        memoryCache[cacheKey] = text;
        saveCache();
        if (typeof window !== "undefined" && typeof window.updateCacheCounterUI === "function") {
          window.updateCacheCounterUI();
        }
        return text;
      } catch (err) {
        if (attempt === 2) {
          return `خطأ اتصال: ${err.message || err}`;
        }
        await new Promise((r) => setTimeout(r, 1000));
      }
    }
    return "تعذر الاتصال بـ Gemini";
  });
}

/**
 * =GEMINI.ASK(prompt, [context])
 */
async function askGemini(prompt, context) {
  if (!prompt || !String(prompt).trim()) return "";
  const ctxText = formatMatrixContext(context);
  const fullPrompt = ctxText
    ? `${prompt}\n\nالبيانات:\n${ctxText}`
    : String(prompt);

  return await callGeminiApi(
    fullPrompt,
    "أنت مساعد إكسل دقيق ومختصر جداً. أجب بالنتيجة النهائية المباشرة فقط بدون مقدمات أو شرح إضافي أو علامات تنسيق ماركداون لتناسب خلية إكسل."
  );
}

/**
 * =GEMINI.TRANSLATE(text, targetLanguage)
 */
async function translateGemini(text, targetLanguage) {
  if (!text || !String(text).trim()) return "";
  const lang = targetLanguage && String(targetLanguage).trim() ? targetLanguage : "Arabic";
  return await callGeminiApi(
    `ترجم النص التالي إلى (${lang}) وأعطني الترجمة فقط بدون أي نص إضافي:\n${text}`,
    "أنت مترجم محترف. أعد النص المترجم فقط بدون شرح أو علامات تنصيص."
  );
}

/**
 * =GEMINI.EXTRACT(text, whatToExtract)
 */
async function extractGemini(text, whatToExtract) {
  if (!text || !String(text).trim()) return "";
  return await callGeminiApi(
    `استخرج (${whatToExtract}) فقط من النص التالي. إذا لم تجده أعد نصاً فارغاً:\n${text}`,
    "استخرج القيمة المطلوبة فقط بدقة بدون أي شرح إضافي."
  );
}

/**
 * =GEMINI.CLEAN(text, [instruction])
 */
async function cleanGemini(text, instruction) {
  if (!text || !String(text).trim()) return "";
  const rule = instruction && String(instruction).trim()
    ? instruction
    : "نظّف النص وأزل المسافات والرموز الزائدة وصحح الأخطاء الإملائية الواضحة";
  return await callGeminiApi(
    `${rule}:\n${text}`,
    "أعد النص النظيف النهائي فقط بدون أي مقدمات أو شرح."
  );
}

/**
 * =GEMINI.CLASSIFY(text, categories)
 */
async function classifyGemini(text, categories) {
  if (!text || !String(text).trim()) return "";
  return await callGeminiApi(
    `صنّف النص التالي ضمن واحدة فقط من هذه الفئات (${categories}):\n${text}`,
    "أعد اسم الفئة الأنسب فقط من القائمة المحددة بدون أي شرح."
  );
}

// Register Excel Custom Functions
if (typeof CustomFunctions !== "undefined") {
  CustomFunctions.associate("ASK", askGemini);
  CustomFunctions.associate("TRANSLATE", translateGemini);
  CustomFunctions.associate("EXTRACT", extractGemini);
  CustomFunctions.associate("CLEAN", cleanGemini);
  CustomFunctions.associate("CLASSIFY", classifyGemini);
}

// Expose helpers for the Task Pane UI
if (typeof window !== "undefined") {
  window.GEMINI_STORAGE_KEYS = GEMINI_STORAGE_KEYS;
  window.DEFAULT_GEMINI_MODEL = DEFAULT_GEMINI_MODEL;
  window.clearGeminiFormulaCache = clearGeminiFormulaCache;
  window.getGeminiCacheCount = getGeminiCacheCount;
}
