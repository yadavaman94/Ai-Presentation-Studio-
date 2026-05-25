import express from "express";
import path from "path";
import dotenv from "dotenv";
import { GoogleGenAI, Type } from "@google/genai";

// Load environment variables in development
dotenv.config();

const app = express();
const PORT = 3000;

// Enable body parsers with an increased payload limit for Base64 PowerPoint uploads
app.use(express.json({ limit: "50mb" }));
app.use(express.urlencoded({ limit: "50mb", extended: true }));

// Lazy-initialized Gemini client to prevent crash on startup if API key is not yet set
let aiClient: GoogleGenAI | null = null;

function getGeminiClient(): GoogleGenAI {
  if (!aiClient) {
    const apiKey = process.env.GEMINI_API_KEY;
    if (!apiKey) {
      throw new Error("GEMINI_API_KEY is not defined in the environment. Please add it to your secrets settings.");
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

// REST API for presentation slide generation
app.post("/api/generate-slides", async (req, res) => {
  try {
    const { topic, template, slideCount = 6 } = req.body;

    if (!topic || typeof topic !== "string") {
      res.status(400).json({ error: "A search topic is required to generate presentation slides." });
      return;
    }

    const ai = getGeminiClient();

    const systemInstruction = `You are an expert presentation designer and content strategist. 
Your goal is to write extremely high-quality presentation slides about the user's requested topic.

Ensure the presentation has exactly ${slideCount} slides with a beautifully varied flow of slide layouts so that the presentation is visually diverse and professional.
Available layouts to choose from for slides:
- 'title': Only use this for the first slide (introduction). Features a strong title and descriptive subtitle.
- 'bullets': Clean heading with 3 to 5 highly concise, impactful bullet points.
- 'two-column': Excellent for comparisons, split concepts, or side-by-side comparison of 2 categories.
- 'quote': A powerful inspirational or expert quote, along with its author. Keep quote concise and strong.
- 'stat': Features a huge, punchy statistic number or percentage (e.g., "78%", "3.5x", "12M") and a descriptive label explaining the significance.
- 'image-grid': Slide focusing on visual storytelling with a prominent title and a content paragraph.

To achieve maximum visual engagement, mix layouts rather than repeating bullet points. For a ${slideCount}-slide deck, a recommended mix path behaves like:
1. Slide 1 (title): Introduction to topic
2. Slide 2 (bullets or stat): Focus theme / current context/problem / magnitude
3. Slide 3 (two-column or bullets): Structural breakdown / pros & cons / comparison
4. Slide 4 (stat or bullets): Impact metric or quantitative highlight
5. Slide 5 (quote or image-grid): Inspiring takeaway or case study
6. Slide 6 (bullets): Conclusion and roadmap/next-steps

The content should be factual, up-to-date, engaging, and professional. 
Fill all required fields for the selected layouts (e.g. bullet content for 'bullets', column1/column2 for 'two-column', quote/quoteAuthor for 'quote', statNumber/statLabel for 'stat').
Also provide a 'visualHint' string containing a specific topic descriptor (such as 'rocket launch', 'meeting room', 'office collaboration') that can be used to query an image or icon to place in the slide. Do not use generic terms like 'slide image'. Use descriptive, high-quality search terms keyword.`;

    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: `Generate a beautiful presentation deck on the topic: "${topic}". The selected mood/template is "${template}". Return the slide structure.`,
      config: {
        systemInstruction,
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.OBJECT,
          properties: {
            title: {
              type: Type.STRING,
              description: "The main presentation title.",
            },
            subtitle: {
              type: Type.STRING,
              description: "A professional presentation subtitle.",
            },
            slides: {
              type: Type.ARRAY,
              description: `List of slides. There must be exactly ${slideCount} slides in total.`,
              items: {
                type: Type.OBJECT,
                properties: {
                  title: {
                    type: Type.STRING,
                    description: "Heading of this slide.",
                  },
                  subtitle: {
                    type: Type.STRING,
                    description: "An optional category tag or minor subtitle for the top of this slide.",
                  },
                  layout: {
                    type: Type.STRING,
                    description: "The visual layout category. Must be one of: 'title', 'bullets', 'two-column', 'quote', 'stat', 'image-grid'.",
                  },
                  content: {
                    type: Type.ARRAY,
                    items: { type: Type.STRING },
                    description: "General bullet list items or content paragraphs (required if layout is bullets or image-grid).",
                  },
                  column1: {
                    type: Type.ARRAY,
                    items: { type: Type.STRING },
                    description: "Left column points/features (required if layout is two-column).",
                  },
                  column2: {
                    type: Type.ARRAY,
                    items: { type: Type.STRING },
                    description: "Right column points/features (required if layout is two-column).",
                  },
                  quote: {
                    type: Type.STRING,
                    description: "Primary quote text (required if layout is quote).",
                  },
                  quoteAuthor: {
                    type: Type.STRING,
                    description: "Name & role of the quote author (required if layout is quote).",
                  },
                  statNumber: {
                    type: Type.STRING,
                    description: "Large numbers/percentage to display, keep it short and bold (e.g. '85%', '10B+', '$150M') (required if layout is stat).",
                  },
                  statLabel: {
                    type: Type.STRING,
                    description: "Description of what this statistic represents (required if layout is stat).",
                  },
                  visualHint: {
                    type: Type.STRING,
                    description: "Specific photographic search term keywords to back up this slide (e.g., 'vintage camera', 'growth trend chart', 'ocean sunrise').",
                  },
                },
                required: ["title", "layout", "visualHint"],
              },
            },
          },
          required: ["title", "subtitle", "slides"],
        },
      },
    });

    const text = response.text;
    if (!text) {
      throw new Error("No text response received from Gemini.");
    }

    const data = JSON.parse(text);
    res.json(data);
  } catch (error: any) {
    console.error("Slide Generation Error:", error);
    res.status(500).json({
      error: error.message || "Failed to generate presentation slides via AI. Please check your API configuration.",
    });
  }
});

// Parse custom uploaded or structural text layouts and map to structured slide decks
app.post("/api/generate-from-structure", async (req, res) => {
  try {
    const { structureText, template, customRequirement } = req.body;

    if (!structureText || typeof structureText !== "string") {
      res.status(400).json({ error: "Structure text or outline content is required." });
      return;
    }

    const ai = getGeminiClient();

    const systemInstruction = `You are an expert presentation parser, slide designer, and content planner.
The user has provided their own custom presentation structure, layout, or raw outline text.
Your job is to parse this structure text and map it cleanly into our defined slide bento layouts in an ordered manner.
If any custom topic prompt or content requirement is provided, you MUST adapt, populate, or expand the content on each slide to match this new topic or requirement, while preserving the exact layout format, slide count, sequence, and overall structural bento flow of the uploaded outline presentation.

Available slide bento layouts to choose from:
- 'title': for first slide / cover slide. Features title and subtitle.
- 'bullets': clean heading with 3 to 5 concise and descriptive bullet points inside the 'content' array.
- 'two-column': excellent for comparisons or split content. Column A content goes to 'column1' and Column B to 'column2'.
- 'quote': an elegant quote with author. Match user's quotes or extract key statements, write inside 'quote' and 'quoteAuthor'.
- 'stat': a massive statistics layout. Short bold value (e.g. '85%', '3x', '$250B') in 'statNumber' and the explanation label in 'statLabel'.
- 'image-grid': a storytelling layout featuring a title and 1-2 content paragraphs in the 'content' array.

For each section/slide the user outlined in their text, select the absolute best matching layout out of these 6. If they specify layouts or layouts map cleanly to specific types (e.g., they wrote a long quote, or comparison columns, or figures/percentages), use that exact layout!
Fill all properties required for the chosen layouts cleanly. Keep text items extremely concise, professional, and visually clear.
Also provide a 'visualHint' string containing specific photographic keyword search term (e.g., 'growth trend chart', 'startup teamwork', 'city skyline') based on the slide's topics to render beautiful images on the slide canvas.`;

    let userPromptString = `Parse this custom presentation structure and convert it into beautiful slides. Selected template mood is "${template}". Here is the user structure:\n\n${structureText}`;
    if (customRequirement && customRequirement.trim()) {
      userPromptString += `\n\nCRITICAL CONTENT REQUIREMENT / TOPIC INSTRUCTION:\n${customRequirement}\nPlease rewrite/add the slide content so that it matches this requirement perfectly, while maintaining the same slide count and layout structures of the source.`;
    }

    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: userPromptString,
      config: {
        systemInstruction,
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.OBJECT,
          properties: {
            title: {
              type: Type.STRING,
              description: "The main presentation title parsed or inferred from the structure.",
            },
            subtitle: {
              type: Type.STRING,
              description: "A professional presentation subtitle.",
            },
            slides: {
              type: Type.ARRAY,
              description: "The list of slides mapped directly from the user's custom layout or structure.",
              items: {
                type: Type.OBJECT,
                properties: {
                  title: {
                    type: Type.STRING,
                    description: "Heading of this slide.",
                  },
                  subtitle: {
                    type: Type.STRING,
                    description: "An optional category tag or minor subtitle for the top of this slide.",
                  },
                  layout: {
                    type: Type.STRING,
                    description: "The layout mode. Must be one of: 'title', 'bullets', 'two-column', 'quote', 'stat', 'image-grid'.",
                  },
                  content: {
                    type: Type.ARRAY,
                    items: { type: Type.STRING },
                    description: "Bullet point items or description paragraphs (required for layouts 'bullets' or 'image-grid').",
                  },
                  column1: {
                    type: Type.ARRAY,
                    items: { type: Type.STRING },
                    description: "Left column bullet points (required if layout is two-column).",
                  },
                  column2: {
                    type: Type.ARRAY,
                    items: { type: Type.STRING },
                    description: "Right column bullet points (required if layout is two-column).",
                  },
                  quote: {
                    type: Type.STRING,
                    description: "Primary quote text (required if layout is quote).",
                  },
                  quoteAuthor: {
                    type: Type.STRING,
                    description: "Name & role of the quote author (required if layout is quote).",
                  },
                  statNumber: {
                    type: Type.STRING,
                    description: "Large bold figure or stat value (e.g. '80%', '50k+', '$2.4M') (required if layout is stat).",
                  },
                  statLabel: {
                    type: Type.STRING,
                    description: "A description of what this statistic represents (required if layout is stat).",
                  },
                  visualHint: {
                    type: Type.STRING,
                    description: "Photographic keywords describing this slide for a landscape background image zoom.",
                  },
                },
                required: ["title", "layout", "visualHint"],
              },
            },
          },
          required: ["title", "subtitle", "slides"],
        },
      },
    });

    const text = response.text;
    if (!text) {
      throw new Error("No parsed response text from Gemini.");
    }

    const data = JSON.parse(text);
    res.json(data);
  } catch (error: any) {
    console.error("Structure Parse Error:", error);
    res.status(500).json({
      error: error.message || "Failed to parse slide structure and construct presentation templates.",
    });
  }
});

// Parse binary PowerPoint (.pptx) file upload and recreate structured gorgeous layouts
app.post("/api/parse-pptx", async (req, res) => {
  try {
    const { fileBase64, fileName, template, customRequirement } = req.body;

    if (!fileBase64) {
      res.status(400).json({ error: "PowerPoint file data in Base64 encoding is required." });
      return;
    }

    const { default: AdmZip } = await import("adm-zip");
    
    // Unzip standard pptx container
    const buffer = Buffer.from(fileBase64, "base64");
    let zip;
    let zipEntries;
    try {
      zip = new AdmZip(buffer);
      zipEntries = zip.getEntries();
    } catch (zipError: any) {
      if (fileName && fileName.toLowerCase().endsWith(".ppt")) {
        res.status(400).json({
          error: "Legacy PowerPoint (.ppt) format is binary and not readable directly. Please open it in PowerPoint or Google Slides, choose 'Save As', select 'PowerPoint Presentation (.pptx)', and upload the .pptx file."
        });
        return;
      }
      res.status(400).json({
        error: "Failed to unzip and read the PowerPoint file. Ensure it is a valid, uncorrupted PowerPoint presentation (.pptx) file (not legacy .ppt format)."
      });
      return;
    }

    // PPTX stores slide text pages under ppt/slides/slideN.xml
    const slideEntries = zipEntries.filter(entry => 
      /^ppt\/slides\/slide[0-9]+\.xml$/.test(entry.entryName)
    );

    if (slideEntries.length === 0) {
      res.status(400).json({ error: "The uploaded file does not contain compatible slide XML patterns. Please verify this is a valid PowerPoint (.pptx) presentation." });
      return;
    }

    // Sort numerically slide1, slide2, ..., slide10
    slideEntries.sort((a, b) => {
      const numA = parseInt(a.entryName.match(/\d+/)?.[0] || "0", 10);
      const numB = parseInt(b.entryName.match(/\d+/)?.[0] || "0", 10);
      return numA - numB;
    });

    // Extract slide media images from ppt/media to serve as background options matching user's exact uploaded deck format!
    const mediaEntries = zipEntries.filter(entry => 
      /^ppt\/media\/image\d+\.(png|jpe?g|gif|webp|svg)$/i.test(entry.entryName)
    );
    
    const extractedImages: string[] = [];
    const maxImages = Math.min(mediaEntries.length, 24);
    for (let i = 0; i < maxImages; i++) {
      const entry = mediaEntries[i];
      const ext = entry.entryName.split(".").pop()?.toLowerCase() || "png";
      const mime = ext === "jpg" || ext === "jpeg" ? "jpeg" : ext;
      try {
        const base64 = entry.getData().toString("base64");
        extractedImages.push(`data:image/${mime};base64,${base64}`);
      } catch (err) {
        console.error("Failed to read image entry", entry.entryName);
      }
    }

    let extractedStructureText = `PowerPoint Outline extracted from "${fileName || "Presentation"}"\n\n`;

    // Extract text values inside <a:t> XML tags (the standard cell structure in PowerPoint)
    slideEntries.forEach((entry, idx) => {
      const rawXml = entry.getData().toString("utf8");
      
      // Extract texts inside <a:t>...</a:t>
      const matches: string[] = [];
      const regex = /<a:t(?:\s+[^>]*)?>(.*?)<\/a:t>/g;
      let match;
      while ((match = regex.exec(rawXml)) !== null) {
        if (match[1]) {
          const cleanText = match[1]
            .replace(/&amp;/g, "&")
            .replace(/&lt;/g, "<")
            .replace(/&gt;/g, ">")
            .replace(/&quot;/g, '"')
            .replace(/&#39;/g, "'")
            .replace(/&apos;/g, "'")
            .trim();
          if (cleanText && !matches.includes(cleanText)) {
            matches.push(cleanText);
          }
        }
      }

      if (matches.length > 0) {
        extractedStructureText += `--- Slide ${idx + 1} ---\n`;
        extractedStructureText += matches.map(m => `- ${m}`).join("\n") + "\n\n";
      }
    });

    const ai = getGeminiClient();

    const systemInstruction = `You are a premium presentation restructurer.
The user has uploaded a real PowerPoint (.pptx) file. We have parsed its internal structure, text content, and bullet lists directly from slides.
Your goal is to reconstruct this presentation based on its original content and slide flow, while transforming its design into beautiful content-driven bento layouts.
If any custom topic prompt or content requirement is provided, you MUST adapt, rewrite, or expand the content on each slide to match this new topic or requirement, while preserving the exact layout format, slide count, sequence, and overall structural bento flow of the uploaded outline presentation.
Try to keep the key content, headers, numbers, quotes, and comparative lists mapped accurately to slide-by-slide structures.

Available slide layouts:
- 'title': introductory cover slide. Title and subtitle.
- 'bullets': heading with 3 to 5 concise and descriptive bullet points.
- 'two-column': divide content into 2 distinct columns ('column1' & 'column2').
- 'quote': an elegant quote panel ('quote' and 'quoteAuthor').
- 'stat': numeric statistic label. Short bold value (e.g. '85%', '2x', '$5B') in 'statNumber' and description label in 'statLabel'.
- 'image-grid': simple text paragraphs (1-2 in the 'content' array) paired with an imagery theme.

Choose the best layout matching original content blocks. (E.g. if original slide has list items, use bullets or two-column; if it contains percentage/numbers, use 'stat').
Output in JSON with 'title', 'subtitle', and 'slides' matching our schema. Provide beautiful 'visualHint' keywords for each slide to fetch nice backdrops.`;

    let userPromptString = `Parse and transform this extracted PowerPoint structure into matching aesthetic slides matching the "${template}" template:\n\n${extractedStructureText}`;
    if (customRequirement && customRequirement.trim()) {
      userPromptString += `\n\nCRITICAL TOPIC / CONTENT REQUIREMENT TO BE INJECTED INTO THE SLIDES:\n${customRequirement}\nPlease rewrite the content of each slide to center on this new topic/focus, whilst keeping the same slide formats and layout structure sequence extracted from the template PPT file.`;
    }

    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: userPromptString,
      config: {
        systemInstruction,
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.OBJECT,
          properties: {
            title: {
              type: Type.STRING,
              description: "The main presentation title extracted/inferred from the PowerPoint deck.",
            },
            subtitle: {
              type: Type.STRING,
              description: "A professional presentation subtitle extracted or implied.",
            },
            slides: {
              type: Type.ARRAY,
              description: "The list of reconstructed slides matching original slide sequence.",
              items: {
                type: Type.OBJECT,
                properties: {
                  title: {
                    type: Type.STRING,
                  },
                  subtitle: {
                    type: Type.STRING,
                    description: "An optional category tag or minor subtitle for the top of this slide.",
                  },
                  layout: {
                    type: Type.STRING,
                    description: "The layouts: 'title', 'bullets', 'two-column', 'quote', 'stat', 'image-grid'.",
                  },
                  content: {
                    type: Type.ARRAY,
                    items: { type: Type.STRING },
                  },
                  column1: {
                    type: Type.ARRAY,
                    items: { type: Type.STRING },
                  },
                  column2: {
                    type: Type.ARRAY,
                    items: { type: Type.STRING },
                  },
                  quote: {
                    type: Type.STRING,
                  },
                  quoteAuthor: {
                    type: Type.STRING,
                  },
                  statNumber: {
                    type: Type.STRING,
                  },
                  statLabel: {
                    type: Type.STRING,
                  },
                  visualHint: {
                    type: Type.STRING,
                  },
                },
                required: ["title", "layout", "visualHint"],
              },
            },
          },
          required: ["title", "subtitle", "slides"],
        },
      },
    });

    const text = response.text;
    if (!text) {
      throw new Error("PowerPoint structuring returned an empty layout map from AI.");
    }

    const data = JSON.parse(text);
    data.extractedImages = extractedImages;
    res.json(data);
  } catch (error: any) {
    console.error("PPTX Upload Parse Error:", error);
    res.status(500).json({
      error: error.message || "Failed to parse PowerPoint slides content. Ensure it is a valid widescreen .pptx file.",
    });
  }
});

// Configure Vite or production static file serving
async function setupServer() {
  if (process.env.NODE_ENV !== "production") {
    const { createServer: createViteServer } = await import("vite");
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    // Production static serving
    const distPath = path.join(process.cwd(), "dist");
    app.use(express.static(distPath));
    app.get("*", (req, res) => {
      res.sendFile(path.join(distPath, "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`AI PPT Maker Server listening at http://localhost:${PORT}`);
  });
}

setupServer();
