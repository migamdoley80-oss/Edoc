import { Type } from "@google/genai";
import { jsonrepair } from "jsonrepair";

async function generateWithFallback(options: any, isImageGeneration = false) {
  try {
    const response = await fetch("/api/generate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ options }),
    });
    
    if (!response.ok) {
        const errorData = await response.json();
        throw new Error(errorData.error || "Generation failed");
    }

    return await response.json();
  } catch (error: any) {
    const isQuotaError = error.status === 'RESOURCE_EXHAUSTED' || error.message?.includes('429') || error.message?.includes('quota') || error.message?.includes('Quota');
    if (isQuotaError) {
      console.warn(`Quota exceeded for ${options.model}. Falling back to a lighter model.`);
      const fallbackModel = isImageGeneration ? 'gemini-2.5-flash-image' : 'gemini-3-flash-preview';
      try {
        const fallbackOptions = { ...options, model: fallbackModel };
        const response = await fetch("/api/generate", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ options: fallbackOptions }),
        });
        if (!response.ok) throw new Error("Fallback failed");
        return await response.json();
      } catch (fallbackError: any) {
        throw new Error(`API Quota Exceeded. Please check your billing details or try again later. Both primary and fallback models failed.`);
      }
    }
    throw error;
  }
}

export async function generateImage(prompt: string, aspectRatio: string = '1:1', style: string = 'photographic'): Promise<string | null> {
  try {
    const fullPrompt = `${prompt}, style: ${style}`;
    const response = await generateWithFallback({
      model: 'gemini-2.5-flash-image',
      contents: fullPrompt,
      config: {
        imageConfig: {
          aspectRatio: aspectRatio,
          imageSize: "1K"
        }
      }
    }, true);
    
    for (const part of response.candidates?.[0]?.content?.parts || []) {
      if (part.inlineData) {
        return `data:${part.inlineData.mimeType};base64,${part.inlineData.data}`;
      }
    }
    return null;
  } catch (e) {
    console.error("Image generation failed", e);
    throw new Error("Failed to generate image.");
  }
}

export async function summarizeText(text: string, length: 'short' | 'medium' | 'detailed' = 'medium'): Promise<string> {
  const lengthInstruction = length === 'short' ? 'in 1-2 short sentences' : length === 'detailed' ? 'in a detailed, comprehensive manner' : 'concisely';
  try {
    const response = await generateWithFallback({
      model: "gemini-3.1-flash-lite-preview",
      contents: `Summarize the following text ${lengthInstruction} while retaining all key information and data points:\n\n${text}`
    });
    return response.text || text;
  } catch (e) {
    console.error("Summarization failed", e);
    throw new Error("Failed to summarize text.");
  }
}

const EDOC_CONTEXT = `
Context about Edoc capabilities (use this context to enhance your generation, but do not explicitly mention it unless relevant):
- Strengths: Research, Google App Integration, Video Analysis, Creative Writing, Coding, Conversational Flow
- Ecosystem: Deeply connected to Google (Docs, Gmail, Drive). Strong independent ecosystem, Microsoft Copilot integration
- Web Access: Excellent (uses Google Search), Very Good (uses Bing)
- Multimodality: Native (text, image, audio, video), Excellent (text, image, advanced voice)
- Best Use Case: Work tasks, real-time data analysis, content creation in Workspace. Brainstorming, coding, drafting, creative work.
- Training: Both AI models are trained on massive datasets (internet text, books, code) to learn patterns in human language and information.
- Multimodal Understanding: They analyze input (prompt), whether it is text, an uploaded image, or a document.
- Generating Responses: They predict the most logical next words or information to formulate a coherent answer, creating a conversation.
- Real-Time Data Access: uses Google Search to pull live information instantly. uses Bing search to access the live internet.
`;

function buildContents(prompt: string, customTemplate?: {mimeType: string, data: string}, attachments?: {mimeType: string, data: string}[]) {
  const parts: any[] = [];
  
  const fullPrompt = `${EDOC_CONTEXT}\n\n${prompt}`;

  if (customTemplate) {
    parts.push({ inlineData: { mimeType: customTemplate.mimeType, data: customTemplate.data } });
    parts.push({ text: `I have provided a template file. Please analyze its structure, style, and formatting. Then, ${fullPrompt}` });
  } else {
    parts.push({ text: fullPrompt });
  }

  if (attachments && attachments.length > 0) {
    attachments.forEach(att => {
      parts.push({ inlineData: { mimeType: att.mimeType, data: att.data } });
    });
  }

  return parts.length > 1 ? { parts } : fullPrompt;
}

export async function generateExcelData(inputData: string, attachments?: {mimeType: string, data: string}[], selectedModel?: string): Promise<{data: any[], analysis: string}> {
  const prompt = `You are an Expert Data Architect and Financial Analyst. Your task is to extract, structure, and analyze ALL the provided data (including text, uploaded files, and images) into a highly accurate, professional tabular format suitable for an enterprise Excel spreadsheet. Do not omit any details.
  Return a JSON object with two properties:
  1. "data": An array of flat objects, where each object represents a row, and the keys represent the column headers. DO NOT use nested arrays for rows. Keys MUST be strings representing the column headers. If a cell should contain a formula (like SUM, AVERAGE, IF, VLOOKUP), return an object for that cell in the format: { "formula": "YOUR_EXCEL_FORMULA" }. Otherwise, return the raw value (string, number, boolean). Ensure the data is highly accurate, comprehensive, and well-structured for immediate business use.
  2. "analysis": A detailed, professional data analysis of the extracted data, including trends, insights, statistical summaries, anomaly detection, and actionable recommendations.
  
  Data:
  ${inputData}`;

  const response = await generateWithFallback({
    model: selectedModel || "gemini-3-flash-preview",
    contents: buildContents(prompt, undefined, attachments),
    config: {
      tools: [{ googleSearch: {} }],
      responseMimeType: "application/json"
    }
  });

  try {
    const repairedJson = jsonrepair(response.text || "{}");
    const parsed = JSON.parse(repairedJson);
    let data = parsed.data || [];
    if (!Array.isArray(data)) {
      if (typeof data === 'object') {
        const firstKey = Object.keys(data)[0];
        if (firstKey && Array.isArray(data[firstKey])) {
          data = data[firstKey];
        } else {
          data = [data];
        }
      } else {
        data = [];
      }
    }
    if (data.length === 0) {
      data.push({ "Message": "No data was generated." });
    }
    return {
      data: data,
      analysis: parsed.analysis || "No analysis generated."
    };
  } catch (e) {
    console.error("Failed to parse Excel JSON", e);
    throw new Error("Failed to parse Excel data from AI response.");
  }
}

export async function generatePptData(inputData: string, attachments?: {mimeType: string, data: string}[], selectedModel?: string): Promise<{ title: string, content: string[], imageGrid?: { columns: number, rows: number, widthCm: number, heightCm: number }, imagePrompt?: string }[]> {
  const prompt = `You are an Expert Presentation Designer and Executive Communicator. Create a highly professional, engaging, and well-structured presentation based on the following data.
  Ensure the presentation flows logically with an introduction, key points, and a strong conclusion.
  Return a JSON array of slides. Each slide should have a "title" and an array of "content" bullet points. Make the bullet points concise, impactful, and easy to read.
  If the user explicitly requests an image grid (e.g., for passport photos) or ONLY photos, include an "imageGrid" object with "columns", "rows", "widthCm", and "heightCm". 
  If the slide content could be enhanced with a visual, automatically include an "imagePrompt" string describing a highly detailed, descriptive image to be generated for that slide.
  CRITICAL: If generating ONLY photos (e.g., standard passport photos), return an empty title ("") and empty content array ([]), and provide ONLY the imageGrid.
  
  Data:
  ${inputData}`;

  const response = await generateWithFallback({
    model: selectedModel || "gemini-3-flash-preview",
    contents: buildContents(prompt, undefined, attachments),
    config: {
      tools: [{ googleSearch: {} }],
      responseMimeType: "application/json",
      responseSchema: {
        type: Type.ARRAY,
        items: {
          type: Type.OBJECT,
          properties: {
            title: { type: Type.STRING, description: "The title of the slide" },
            content: { type: Type.ARRAY, items: { type: Type.STRING }, description: "Bullet points for the slide" },
            imagePrompt: { type: Type.STRING, description: "Detailed prompt to generate an image for this slide, if it would enhance the presentation" },
            imageGrid: {
              type: Type.OBJECT,
              description: "Optional image grid configuration, e.g., for passport photos",
              properties: {
                columns: { type: Type.NUMBER, description: "Number of columns" },
                rows: { type: Type.NUMBER, description: "Number of rows" },
                widthCm: { type: Type.NUMBER, description: "Width of each image in cm" },
                heightCm: { type: Type.NUMBER, description: "Height of each image in cm" }
              },
              required: ["columns", "rows", "widthCm", "heightCm"]
            }
          },
          required: ["title", "content"]
        }
      }
    }
  });

  try {
    let rawText = response.text || "[]";
    // Attempt to slice out valid array/object if wrapped in markdown or extra text
    const openBracket = rawText.indexOf('[');
    const openBrace = rawText.indexOf('{');
    const closeBracket = rawText.lastIndexOf(']');
    const closeBrace = rawText.lastIndexOf('}');
    
    let start = -1;
    let end = -1;
    if (openBracket !== -1 && (openBrace === -1 || openBracket < openBrace)) {
      start = openBracket;
      end = closeBracket;
    } else if (openBrace !== -1) {
      start = openBrace;
      end = closeBrace;
    }

    if (start !== -1 && end !== -1 && end > start) {
      rawText = rawText.substring(start, end + 1);
    }

    const repairedJson = jsonrepair(rawText);
    const parsed = JSON.parse(repairedJson);
    const slides = Array.isArray(parsed) ? parsed : [parsed];
    if (slides.length === 0) {
      slides.push({ title: "Generated Presentation", content: ["No content was generated."] });
    }
    return slides;
  } catch (e) {
    console.error("Failed to parse PPT JSON", e, response.text);
    return [{ title: "Generation Error", content: ["Failed to parse PPT data. Please try simplifying your prompt."] }];
  }
}

export async function generateWordData(inputData: string, attachments?: {mimeType: string, data: string}[], selectedModel?: string): Promise<{ title: string, paragraphs: string[], table?: { headers: string[], rows: string[][] } }[]> {
  const prompt = `You are an Expert Technical Writer and Business Consultant. Create a highly detailed, professional, and well-structured document based on the following data.
  Ensure the document has a clear hierarchy (e.g., Executive Summary, Main Body, Conclusion).
  Return a JSON array of sections. Each section should have a "title" (optional, can be empty for intro) and an array of "paragraphs" (can be empty if the user only wants photos).
  If the data contains tabular information, you MUST include a "table" object with "headers" (array of strings) and "rows" (array of arrays of strings).
  If the user explicitly requests an image grid (e.g., for passport photos) or ONLY photos, include an "imageGrid" object with "columns", "rows", "widthCm", and "heightCm".
  CRITICAL: If the user asks for ONLY photos, or specifically asks for passport-size photos (e.g., 3.5 cm x 4.5 cm, 3.2cm x 3.5 cm), you MUST return an empty title ("") and an empty paragraphs array ([]). Do NOT include any overview words, introductory text, concluding text, or configuration details. The document must contain ONLY the imageGrid object and absolutely no other text.
  
  Data:
  ${inputData}`;

  const response = await generateWithFallback({
    model: selectedModel || "gemini-3-flash-preview",
    contents: buildContents(prompt, undefined, attachments),
    config: {
      tools: [{ googleSearch: {} }],
      responseMimeType: "application/json",
      responseSchema: {
        type: Type.ARRAY,
        items: {
          type: Type.OBJECT,
          properties: {
            title: { type: Type.STRING, description: "The heading of the section" },
            paragraphs: { type: Type.ARRAY, items: { type: Type.STRING }, description: "Paragraphs of text in this section" },
            table: {
              type: Type.OBJECT,
              description: "Optional table data for this section",
              properties: {
                headers: { type: Type.ARRAY, items: { type: Type.STRING } },
                rows: { type: Type.ARRAY, items: { type: Type.ARRAY, items: { type: Type.STRING } } }
              },
              required: ["headers", "rows"]
            },
            imageGrid: {
              type: Type.OBJECT,
              description: "Optional image grid configuration, e.g., for passport photos",
              properties: {
                columns: { type: Type.NUMBER, description: "Number of columns" },
                rows: { type: Type.NUMBER, description: "Number of rows" },
                widthCm: { type: Type.NUMBER, description: "Width of each image in cm" },
                heightCm: { type: Type.NUMBER, description: "Height of each image in cm" }
              },
              required: ["columns", "rows", "widthCm", "heightCm"]
            }
          }
        }
      }
    }
  });

  try {
    let rawText = response.text || "[]";
    const openBracket = rawText.indexOf('[');
    const openBrace = rawText.indexOf('{');
    const closeBracket = rawText.lastIndexOf(']');
    const closeBrace = rawText.lastIndexOf('}');
    
    let start = -1;
    let end = -1;
    if (openBracket !== -1 && (openBrace === -1 || openBracket < openBrace)) {
      start = openBracket;
      end = closeBracket;
    } else if (openBrace !== -1) {
      start = openBrace;
      end = closeBrace;
    }

    if (start !== -1 && end !== -1 && end > start) {
      rawText = rawText.substring(start, end + 1);
    }

    const repairedJson = jsonrepair(rawText);
    const parsed = JSON.parse(repairedJson);
    const sections = Array.isArray(parsed) ? parsed : [parsed];
    if (sections.length === 0) {
      sections.push({ title: "Generated Document", paragraphs: ["No content was generated."] });
    }
    return sections;
  } catch (e) {
    console.error("Failed to parse Word JSON", e, response.text);
    return [{ title: "Generation Error", paragraphs: ["Failed to parse Word data. Please try simplifying your prompt."] }];
  }
}

export async function generatePdfData(inputData: string, attachments?: {mimeType: string, data: string}[], selectedModel?: string): Promise<{ title: string, paragraphs: string[], imageGrid?: { columns: number, rows: number, widthCm: number, heightCm: number } }[]> {
  return generateWordData(inputData, attachments, selectedModel);
}

export async function generateAnalysisData(inputData: string, attachments?: {mimeType: string, data: string}[], selectedModel?: string): Promise<string> {
  const prompt = `You are a Senior Data Scientist and Expert Business Analyst. Analyze the following data and provide a highly comprehensive, professional Data Analysis Report.
  
  Your analysis MUST include the following sections if applicable to the data:
  1. **Executive Summary**: High-level overview of the data and primary findings.
  2. **Statistical Summary**: Key metrics, averages, medians, variances, and distributions.
  3. **Trend Analysis & Patterns**: Identify historical trends, seasonality, or recurring patterns.
  4. **Anomaly Detection**: Highlight any outliers, unusual spikes, or unexpected drops in the data.
  5. **Correlation & Causation**: Identify relationships between different data points.
  6. **Actionable Insights & Recommendations**: Provide strategic, data-driven recommendations based on the findings.
  7. **Visualization Recommendations**: Suggest the best types of charts (e.g., Bar, Line, Scatter) to visualize this specific data.
  
  Return ONLY a well-structured Markdown report. Do not wrap it in \`\`\`markdown.
  Use clear headings, bullet points, bold text for emphasis, and tables where appropriate to present data clearly.
  
  Data:
  ${inputData}`;

  const response = await generateWithFallback({
    model: selectedModel || "gemini-3-flash-preview",
    contents: buildContents(prompt, undefined, attachments),
    config: {
      tools: [{ googleSearch: {} }]
    }
  });

  return response.text?.replace(/^```markdown/i, '').replace(/```$/g, '').trim() || "";
}

export async function generateHtmlData(inputData: string, attachments?: {mimeType: string, data: string}[], selectedModel?: string): Promise<string> {
  const prompt = `You are an Expert Web Developer and UI/UX Designer. Create a modern, responsive, beautifully styled, and semantic HTML5 document based on the following data.
  Return ONLY valid HTML code (start with <!DOCTYPE html>). Do not use markdown formatting like \`\`\`html.
  You MUST include a comprehensive <style> block using modern CSS (Flexbox/Grid, variables, clean typography, hover states, responsive media queries) to make it look like a professional, production-ready webpage.
  Ensure the content is well-structured with semantic tags (<header>, <main>, <section>, <article>, <footer>).
  
  Data:
  ${inputData}`;

  const response = await generateWithFallback({
    model: selectedModel || "gemini-3-flash-preview",
    contents: buildContents(prompt, undefined, attachments),
    config: {
      tools: [{ googleSearch: {} }]
    }
  });

  return response.text?.replace(/```html/g, '').replace(/```/g, '').trim() || "";
}
