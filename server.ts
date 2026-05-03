import express from "express";
import path from "path";
import { createServer as createViteServer } from "vite";
import { GoogleGenAI } from "@google/genai";
import "dotenv/config";

async function startServer() {
  const app = express();
  const PORT = process.env.PORT || 3000;

  // Middleware to parse large JSON requests (for images/files)
  app.use(express.json({ limit: "50mb" }));

  // API Routes
  app.post("/api/generate", async (req, res) => {
    try {
      const apiKey = process.env.GEMINI_API_KEY;
      if (!apiKey || apiKey === "MY_GEMINI_API_KEY") {
        return res.status(400).json({ error: "Missing or invalid Gemini API Key. Please provide a valid GEMINI_API_KEY." });
      }

      const ai = new GoogleGenAI({ apiKey });
      const { options } = req.body;
      const response = await ai.models.generateContent(options);
      
      // Extract needed information from response to send back to client
      // The response object can be complex, simplifying what we send back:
      const simplifiedResponse = {
        text: response.text,
        candidates: response.candidates
      };
      res.json(simplifiedResponse);
    } catch (error: any) {
      console.error("API Error:", error);
      res.status(500).json({ error: error.message || "Failed to generate content" });
    }
  });

  app.get("/api/health", (req, res) => {
    res.json({ status: "ok" });
  });

  // Vite middleware for development or Static file serving for production
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { 
        middlewareMode: true,
        hmr: process.env.DISABLE_HMR === 'true' ? false : undefined
      },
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

  app.listen(PORT, () => {
    console.log(`Server running on http://0.0.0.0:${PORT}`);
  });
}

startServer();
