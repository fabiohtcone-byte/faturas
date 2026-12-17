import express from "express";
import path from "path";
import { fileURLToPath } from "url";
import dotenv from "dotenv";
import { GoogleGenAI, Type, ThinkingLevel } from "@google/genai";

dotenv.config();

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const getAiClient = () => {
  const apiKey = process.env.GEMINI_API_KEY || process.env.API_KEY;
  if (!apiKey) {
    throw new Error("GEMINI_API_KEY não configurada no servidor.");
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        "User-Agent": "aistudio-build",
      },
    },
  });
};

const AGRUPADORA_SCHEMA = {
  type: Type.OBJECT,
  properties: {
    concessionaria: {
      type: Type.STRING,
      description: "Nome da concessionária (ex: ELEKTRO, ENERGISA)",
    },
    valorTotal: {
      type: Type.STRING,
      description: "Valor total da fatura (R$)",
    },
    mesReferencia: {
      type: Type.STRING,
      description: "Mês/Ano de referência (ex: Fevereiro/2026)",
    },
    vencimento: { type: Type.STRING, description: "Data de vencimento" },
    numeroNotaFiscal: {
      type: Type.STRING,
      description: "Número da Nota Fiscal ou Fatura (ex: AGP-01...)",
    },
    pis: { type: Type.STRING, description: "Valor do PIS (R$)" },
    cofins: { type: Type.STRING, description: "Valor do COFINS (R$)" },
    icms: { type: Type.STRING, description: "Valor do ICMS (R$)" },
    cip: { type: Type.STRING, description: "Valor da CIP (R$)" },
  },
  required: ["valorTotal", "mesReferencia"],
};

const generateContentWithRetry = async (
  ai: GoogleGenAI,
  params: any,
  retries = 5,
  delay = 5000,
): Promise<any> => {
  try {
    let timeoutId: NodeJS.Timeout;
    const timeoutPromise = new Promise((_, reject) => {
      timeoutId = setTimeout(
        () =>
          reject(
            new Error(
              "TIMEOUT_API: A API demorou muito para responder (120s).",
            ),
          ),
        120000,
      );
    });

    try {
      const response = await Promise.race([
        ai.models.generateContent(params),
        timeoutPromise,
      ]);
      clearTimeout(timeoutId!);
      return response;
    } catch (error) {
      clearTimeout(timeoutId!);
      throw error;
    }
  } catch (error: any) {
    let errorStr = "";
    let errorCode = 0;
    let errorStatus = "";

    if (typeof error === "string") {
      errorStr = error;
    } else if (error && typeof error === "object") {
      const nestedError = error.error || error;
      errorCode = nestedError.code || error.status || 0;
      errorStatus = nestedError.status || "";
      errorStr = nestedError.message || error.message || JSON.stringify(error);
    }

    const isTransientError =
      errorCode === 429 ||
      errorCode === 500 ||
      errorCode === 502 ||
      errorCode === 503 ||
      errorCode === 504 ||
      errorStatus === "RESOURCE_EXHAUSTED" ||
      errorStatus === "INTERNAL" ||
      errorStatus === "UNAVAILABLE" ||
      errorStr.includes("429") ||
      errorStr.includes("500") ||
      errorStr.includes("502") ||
      errorStr.includes("503") ||
      errorStr.includes("504") ||
      errorStr.includes("RESOURCE_EXHAUSTED") ||
      errorStr.includes("INTERNAL") ||
      errorStr.includes("UNAVAILABLE");

    const isTimeout = errorStr.includes("TIMEOUT_API");
    const isLockError = errorStr.includes("Lock broken by another request");
    const isHardQuota =
      errorStr.includes("spending cap") ||
      errorStr.includes("monthly limit") ||
      errorStr.includes("prepayment credits are depleted");
    const isRateLimit =
      errorCode === 429 ||
      errorStatus === "RESOURCE_EXHAUSTED" ||
      errorStr.includes("429") ||
      errorStr.includes("RESOURCE_EXHAUSTED");

    if (
      retries > 0 &&
      (isTransientError || isTimeout || isLockError || isRateLimit) &&
      !isHardQuota
    ) {
      await new Promise((resolve) => setTimeout(resolve, delay));
      return generateContentWithRetry(ai, params, retries - 1, delay * 2);
    }

    if (isHardQuota || isRateLimit) {
      const msg = isHardQuota
        ? "O limite de gastos do seu projeto foi atingido. Verifique sua conta do Google Cloud (https://ai.google.dev/gemini-api/docs/billing)."
        : "Cota da API excedida ou limite de taxa atingido. Verifique seu plano e detalhes de faturamento no Google AI Studio (https://ai.google.dev/gemini-api/docs/billing). " +
          errorStr;
      const quotaError = new Error(msg);
      (quotaError as any).isQuotaError = true;
      throw quotaError;
    }

    throw error;
  }
};

async function startServer() {
  const app = express();
  const PORT = 3000;

  // Support large PDF base64 payloads for agrupadora invoices
  app.use(express.json({ limit: "50mb" }));

  // Endpoint 1: Agrupadora invoice extraction
  app.post("/api/gemini/agrupadora", async (req, res) => {
    try {
      const { base64Data, mimeType, systemInstruction } = req.body || {};
      if (!base64Data) {
        return res.status(400).json({ error: "base64Data é obrigatório." });
      }

      const ai = getAiClient();
      const response = await generateContentWithRetry(ai, {
        model: "gemini-2.5-flash",
        contents: [
          {
            parts: [
              {
                inlineData: {
                  mimeType: mimeType || "application/pdf",
                  data: base64Data,
                },
              },
              {
                text: "Extraia os dados desta fatura seguindo as instruções do sistema.",
              },
            ],
          },
        ],
        config: {
          responseMimeType: "application/json",
          responseSchema: AGRUPADORA_SCHEMA,
          thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
          systemInstruction: systemInstruction || "",
        },
      });

      return res.json({ text: response.text || "{}" });
    } catch (error: any) {
      console.error("[Server /api/gemini/agrupadora] Error:", error);
      return res.status(500).json({
        error: error?.message || "Erro ao processar fatura com Gemini API.",
        isQuotaError: Boolean(error?.isQuotaError),
      });
    }
  });

  // Endpoint 2: Assistente Portal chat query
  app.post("/api/gemini/assistente", async (req, res) => {
    try {
      const { query, systemInstruction } = req.body || {};
      if (!query) {
        return res.status(400).json({ error: "query é obrigatória." });
      }

      const ai = getAiClient();
      const response = await ai.models.generateContent({
        model: "gemini-2.5-flash",
        contents: query,
        config: {
          systemInstruction: systemInstruction || "",
        },
      });

      return res.json({ text: response.text || "" });
    } catch (error: any) {
      console.error("[Server /api/gemini/assistente] Error:", error);
      return res.status(500).json({
        error: error?.message || "Erro ao consultar assistente Gemini.",
      });
    }
  });

  if (process.env.NODE_ENV !== "production") {
    const { createServer: createViteServer } = await import("vite");
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(__dirname, "dist");
    app.use(express.static(distPath));
    app.get("*", (_req, res) => {
      res.sendFile(path.join(distPath, "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://0.0.0.0:${PORT}`);
  });
}

startServer();
