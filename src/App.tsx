import { useState, useEffect, useRef } from "react";
import { motion, AnimatePresence } from "motion/react";
import { 
  Sparkles, 
  Presentation as PresentationIcon, 
  Download, 
  ChevronUp, 
  ChevronDown, 
  Trash2, 
  Plus, 
  FileDown, 
  Grid, 
  RefreshCw, 
  Languages, 
  Check, 
  Edit3, 
  Eye, 
  Image as ImageIcon,
  Palette,
  AlertCircle,
  UploadCloud,
  FileText,
  Upload,
  ArrowLeft,
  ArrowRight,
  Play,
  Pause
} from "lucide-react";

import { Presentation, Slide, TemplateId, TemplateStyle, SlideLayout } from "./types";
import { TEMPLATE_STYLES, LAYOUT_PRESETS } from "./templatesData";
import { exportToPowerPoint, exportToPdf } from "./exportUtils";

// Default presentation used as tutorial on startup
const INITIAL_PRESENTATION: Presentation = {
  title: "AI Presentation Slides Maker",
  subtitle: "Double-click content or use the customizer on the right to edit",
  slides: [
    {
      id: "tut-1",
      title: "Designing Presentations with Generative AI",
      subtitle: "A NEW ERA OF COLLABORATION",
      layout: "title",
      visualHint: "space galaxy futuristic",
    },
    {
      id: "tut-2",
      title: "Rapid Visual Prototyping",
      subtitle: "CORE ADVANTAGES",
      layout: "bullets",
      content: [
        "Generate multi-slide draft formats in seconds from simple text prompts.",
        "Change high-level design templates dynamically without breaking container layers.",
        "Swap individual slide layouts on the fly (e.g. bullets to stats or quotes).",
        "Maintain perfect 16:9 widescreen layout standard output parameters."
      ],
      visualHint: "creative brainstorming notes",
    },
    {
      id: "tut-3",
      title: "Evolving Beyond Bullet Points",
      subtitle: "VARY YOUR FLOW",
      layout: "two-column",
      column1: [
        "Traditional Slides:",
        "Repetitive, text-heavy formats",
        "Washes out customer attention span",
        "Hours spent fighting graphic margins"
      ],
      column2: [
        "AI Slide Designer:",
        "Rich layout variations mixed intelligently",
        "Keeps stakeholders highly engaged",
        "1-click export to PowerPoint and PDF formats"
      ],
      visualHint: "minimalist office desk",
    },
    {
      id: "tut-4",
      title: "Massive Efficiency Multiplier",
      subtitle: "PERFORMANCE HIGHLIGHT",
      layout: "stat",
      statNumber: "10x",
      statLabel: "Average acceleration in draft alignment and outlines compared to manual template assembly.",
      visualHint: "golden graph trend sky",
    },
    {
      id: "tut-5",
      title: "Inspiring Stakeholder Vision",
      subtitle: "EXPERT OPINION",
      layout: "quote",
      quote: "The art of presentation is getting people to believe in what's possible, not just showing them bullet lists of what was done.",
      quoteAuthor: "Julian Mercer, Lead Creative Innovator",
      visualHint: "stage speaker abstract light",
    },
    {
      id: "tut-6",
      title: "Seamless Native Document Exports",
      subtitle: "FULLY COLLABORATIVE",
      layout: "image-grid",
      content: ["When you are finished customizing, download clean editable PowerPoint (.pptx) templates or high-fidelity landscape A4 PDFs in one click of the header controls. Share with your team or lead your pitch instantly!"],
      visualHint: "modern computer screen workspace",
    }
  ]
};

// Reassuring loading messages of the generative AI engine
const LOADING_STATUS_MESSAGES = [
  "Structuring slide deck blueprint...",
  "Consulting AI layout strategist...",
  "Drafting conceptual headlines & stats...",
  "Polishing narrative tone for readability...",
  "Arranging content bento grid layouts...",
  "Mapping visual backdrop image search parameters...",
  "Injecting design hierarchy patterns..."
];

export default function App() {
  // Persistence state in localStorage
  const [presentation, setPresentation] = useState<Presentation>(() => {
    const saved = localStorage.getItem("ai_present_maker_data_v2");
    if (saved) {
      try {
        return JSON.parse(saved);
      } catch (err) {
        console.error("Failed to parse saved presentation deck", err);
      }
    }
    return INITIAL_PRESENTATION;
  });

  const [activeTemplateId, setActiveTemplateId] = useState<TemplateId>(() => {
    return (localStorage.getItem("ai_present_maker_template_v2") as TemplateId) || "oceanic";
  });

  const [activeSlideIndex, setActiveSlideIndex] = useState<number>(0);
  const [topicPrompt, setTopicPrompt] = useState("");
  const [requestedSlideCount, setRequestedSlideCount] = useState<number>(6);
  const [isGenerating, setIsGenerating] = useState(false);
  const [loadingMessageIndex, setLoadingMessageIndex] = useState(0);
  const [exportingProgress, setExportingProgress] = useState<number | null>(null);
  const [rightSidebarTab, setRightSidebarTab] = useState<"ai" | "structure" | "customize">("ai");
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  // Custom structure and layout importer state
  const [structureText, setStructureText] = useState<string>("");
  const [isAnalyzingStructure, setIsAnalyzingStructure] = useState<boolean>(false);
  const [uploadedFileName, setUploadedFileName] = useState<string | null>(null);
  const [uploadedFileBase64, setUploadedFileBase64] = useState<string | null>(null);
  const [isPptxUpload, setIsPptxUpload] = useState<boolean>(false);
  const [customRequirement, setCustomRequirement] = useState<string>("");
  const [extractedPptImages, setExtractedPptImages] = useState<string[]>([]);
  const [unsplashSearchQuery, setUnsplashSearchQuery] = useState<string>("");
  const [bgTargetSlides, setBgTargetSlides] = useState<number[]>([]);
  const [dragOver, setDragOver] = useState<boolean>(false);

  // States for sliding pages (autoplay & manual controls)
  const [isAutoplay, setIsAutoplay] = useState<boolean>(false);
  const [autoplayInterval, setAutoplayInterval] = useState<number>(4000);

  // Two Slots for custom uploaded background images in the customizer
  const [customBgA, setCustomBgA] = useState<string | null>(() => {
    try {
      return localStorage.getItem("ai_present_custom_bga") || null;
    } catch {
      return null;
    }
  });
  const [customBgB, setCustomBgB] = useState<string | null>(() => {
    try {
      return localStorage.getItem("ai_present_custom_bgb") || null;
    } catch {
      return null;
    }
  });

  // Sync state changes to localStorage
  useEffect(() => {
    try {
      if (customBgA) {
        localStorage.setItem("ai_present_custom_bga", customBgA);
      } else {
        localStorage.removeItem("ai_present_custom_bga");
      }
    } catch (e) {
      console.error(e);
    }
  }, [customBgA]);

  useEffect(() => {
    try {
      if (customBgB) {
        localStorage.setItem("ai_present_custom_bgb", customBgB);
      } else {
        localStorage.removeItem("ai_present_custom_bgb");
      }
    } catch (e) {
      console.error(e);
    }
  }, [customBgB]);

  // Sync state changes to localStorage
  useEffect(() => {
    localStorage.setItem("ai_present_maker_data_v2", JSON.stringify(presentation));
  }, [presentation]);

  useEffect(() => {
    localStorage.setItem("ai_present_maker_template_v2", activeTemplateId);
  }, [activeTemplateId]);

  // Rotate loading message
  useEffect(() => {
    let interval: any;
    if (isGenerating) {
      interval = setInterval(() => {
        setLoadingMessageIndex((prev) => (prev + 1) % LOADING_STATUS_MESSAGES.length);
      }, 3500);
    }
    return () => clearInterval(interval);
  }, [isGenerating]);

  // Autoplay sliding mechanism to automatically slide pages
  useEffect(() => {
    let playTimer: any;
    if (isAutoplay && presentation.slides.length > 0) {
      playTimer = setInterval(() => {
        setActiveSlideIndex((prev) => {
          if (prev >= presentation.slides.length - 1) {
            return 0; // Wrap around to the beginning
          }
          return prev + 1;
        });
      }, autoplayInterval);
    }
    return () => {
      if (playTimer) {
        clearInterval(playTimer);
      }
    };
  }, [isAutoplay, autoplayInterval, presentation.slides.length]);

  // Current active template configurations
  const activeTemplate = TEMPLATE_STYLES.find(t => t.id === activeTemplateId) || TEMPLATE_STYLES[0];
  const activeSlide: Slide | undefined = presentation.slides[activeSlideIndex];

  // AI-Generation execution callout to back-end
  const handleAiGeneration = async () => {
    if (!topicPrompt.trim()) {
      setErrorMessage("Please enter a topic or prompt details first.");
      return;
    }

    setErrorMessage(null);
    setIsGenerating(true);
    setLoadingMessageIndex(0);

    try {
      const response = await fetch("/api/generate-slides", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          topic: topicPrompt,
          template: activeTemplate.name,
          slideCount: requestedSlideCount
        })
      });

      if (!response.ok) {
        const errDetail = await response.json();
        throw new Error(errDetail.error || "Server failed while drafting AI slides.");
      }

      const generatedDeck = await response.json();
      
      // Inject unique safe ids for thumbnails list re-ordering capability
      const sanitizedSlides = generatedDeck.slides.map((s: any, idx: number) => ({
        ...s,
        id: `ai-slide-${Date.now()}-${idx}`
      }));

      setPresentation({
        title: generatedDeck.title || topicPrompt,
        subtitle: generatedDeck.subtitle || "AI Generated Slideshow Deck",
        slides: sanitizedSlides
      });
      
      setActiveSlideIndex(0);
      setRightSidebarTab("customize");
    } catch (err: any) {
      console.error(err);
      setErrorMessage(err.message || "An error occurred while calling the Gemini API on the server.");
    } finally {
      setIsGenerating(false);
    }
  };

  // Process uploaded custom layout/structure file client-side
  const handleFileUpload = (file: File) => {
    setErrorMessage(null);
    setUploadedFileName(file.name);
    
    const nameLower = file.name.toLowerCase();
    const isPowerpoint = nameLower.endsWith(".pptx") || nameLower.endsWith(".ppt") || nameLower.endsWith(".potx") || nameLower.endsWith(".pot") || nameLower.endsWith(".potm");
    setIsPptxUpload(isPowerpoint);

    if (isPowerpoint) {
      if (nameLower.endsWith(".ppt")) {
        setErrorMessage("Warning: Legacy binary .ppt format detected. While we allow uploading it, we highly recommend saving it as a modern XML-based .pptx file in PowerPoint first to prevent parsing errors.");
      }
      const reader = new FileReader();
      reader.onload = (e) => {
        const result = e.target?.result;
        if (typeof result === "string") {
          const base64Content = result.includes(",") ? result.split(",")[1] : result;
          setUploadedFileBase64(base64Content);
          setStructureText(`--- PowerPoint File Loaded ---\nFile Name: ${file.name}\nSize: ${(file.size / 1024).toFixed(1)} KB\nFormat: ${nameLower.endsWith(".ppt") ? "Legacy Binary (.ppt)" : "Modern OpenXML (.pptx)"}\n\nClick the button below to compile and transform this file's formatting, text slides, and layouts into the active ${activeTemplate.name} design preset!`);
        }
      };
      reader.onerror = () => {
        setErrorMessage("Could not inspect PowerPoint presentation file.");
      };
      reader.readAsDataURL(file);
    } else {
      setUploadedFileBase64(null);
      const reader = new FileReader();
      reader.onload = (e) => {
        const result = e.target?.result;
        if (typeof result === "string") {
          setStructureText(result);
        }
      };
      reader.onerror = () => {
        setErrorMessage("Could not read outline text file. Please verify its content.");
      };
      reader.readAsText(file);
    }
  };

  // Process custom customizer slide background upload
  const handleCustomBgUpload = (file: File) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const result = e.target?.result;
      if (typeof result === "string") {
        updateActiveSlide({
          backgroundImage: result,
          backgroundImageOpacity: 0.95
        });
      }
    };
    reader.readAsDataURL(file);
  };

  // Process custom customizer slide background upload to Slot A or B
  const handleSlotBgUpload = (file: File, slot: "A" | "B") => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const result = e.target?.result;
      if (typeof result === "string") {
        if (slot === "A") {
          setCustomBgA(result);
        } else {
          setCustomBgB(result);
        }
      }
    };
    reader.readAsDataURL(file);
  };

  // Generate presentation from detailed layout outline string or PowerPoint upload
  const handleStructureGeneration = async () => {
    if (!structureText.trim()) {
      setErrorMessage("Please paste custom format or outline details, or drop/upload a layout presentation file first.");
      return;
    }

    setErrorMessage(null);
    setIsAnalyzingStructure(true);

    try {
      let response;
      if (isPptxUpload && uploadedFileBase64) {
        response = await fetch("/api/parse-pptx", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            fileBase64: uploadedFileBase64,
            fileName: uploadedFileName,
            template: activeTemplate.name,
            customRequirement: customRequirement
          })
        });
      } else {
        response = await fetch("/api/generate-from-structure", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            structureText,
            template: activeTemplate.name,
            customRequirement: customRequirement
          })
        });
      }

      if (!response.ok) {
        let errorMsg = "Server failed while parsing format structure.";
        try {
          const contentType = response.headers.get("content-type");
          if (contentType && contentType.includes("application/json")) {
            const errDetail = await response.json();
            errorMsg = errDetail.error || errorMsg;
          } else {
            const textResponse = await response.text();
            if (textResponse.includes("PayloadTooLargeError") || textResponse.includes("too large") || response.status === 413) {
              errorMsg = "The file size is too large to handle. Please upload an optimized PowerPoint widescreen slide deck under 25MB, or copy-paste its slide layout text directly into the outline bar.";
            } else {
              errorMsg = `Server error ${response.status}: ${response.statusText || "Unable to read format contents."}`;
            }
          }
        } catch (subErr) {
          errorMsg = `Server returned invalid formatting page (Status ${response.status})`;
        }
        throw new Error(errorMsg);
      }

      let generatedDeck;
      try {
        generatedDeck = await response.json();
      } catch (jsonErr) {
        throw new Error("Unable to parse presentation slide schema structure. Ensure layout content outlines are in a clean pattern.");
      }
      
      const pptImages = generatedDeck.extractedImages || [];
      if (pptImages && Array.isArray(pptImages)) {
        setExtractedPptImages(pptImages);
      }

      const sanitizedSlides = generatedDeck.slides.map((s: any, idx: number) => ({
        ...s,
        id: `structure-slide-${Date.now()}-${idx}`,
        backgroundImage: pptImages[idx] || (pptImages.length > 0 ? pptImages[idx % pptImages.length] : undefined),
        backgroundImageOpacity: 0.95
      }));

      setPresentation({
        title: generatedDeck.title || "Custom Structured Deck",
        subtitle: generatedDeck.subtitle || "Mapped from uploaded presentation layout",
        slides: sanitizedSlides
      });
      
      setActiveSlideIndex(0);
      setRightSidebarTab("customize");
    } catch (err: any) {
      console.error(err);
      setErrorMessage(err.message || "An error occurred while compiling your structure into slides.");
    } finally {
      setIsAnalyzingStructure(false);
    }
  };

  // Helper functions for slide thumbnail management
  const updateActiveSlide = (fields: Partial<Slide>) => {
    if (!activeSlide) return;
    const slidesCopy = [...presentation.slides];
    slidesCopy[activeSlideIndex] = {
      ...activeSlide,
      ...fields
    };
    setPresentation({
      ...presentation,
      slides: slidesCopy
    });
  };

  const reorderSlide = (direction: "up" | "down", index: number) => {
    if (direction === "up" && index === 0) return;
    if (direction === "down" && index === presentation.slides.length - 1) return;

    const targetIdx = direction === "up" ? index - 1 : index + 1;
    const slidesCopy = [...presentation.slides];
    const temp = slidesCopy[index];
    slidesCopy[index] = slidesCopy[targetIdx];
    slidesCopy[targetIdx] = temp;

    setPresentation({
      ...presentation,
      slides: slidesCopy
    });
    setActiveSlideIndex(targetIdx);
  };

  const deleteSlide = (index: number) => {
    if (presentation.slides.length <= 1) {
      setErrorMessage("Your presentation must contain at least 1 slide.");
      return;
    }
    const slidesCopy = [...presentation.slides];
    slidesCopy.splice(index, 1);
    
    setPresentation({
      ...presentation,
      slides: slidesCopy
    });
    setActiveSlideIndex(Math.max(0, index - 1));
  };

  const addNewSlide = (layout: SlideLayout = "bullets") => {
    const fresh: Slide = {
      id: `custom-slide-${Date.now()}`,
      title: "Click to edit title",
      subtitle: "CATEGORY LABEL",
      layout,
      content: ["Insert bullet point description item"],
      visualHint: "abstract modern background",
      column1: ["Left side entry option"],
      column2: ["Right side entry option"],
      quote: "Insert elegant quote content statement.",
      quoteAuthor: "Quote Author, Title",
      statNumber: "50%",
      statLabel: "Significant metric label"
    };

    const slidesCopy = [...presentation.slides];
    slidesCopy.splice(activeSlideIndex + 1, 0, fresh);

    setPresentation({
      ...presentation,
      slides: slidesCopy
    });
    setActiveSlideIndex(activeSlideIndex + 1);
    setRightSidebarTab("customize");
  };

  // Trigger exporters
  const handlePptxExport = () => {
    setErrorMessage(null);
    try {
      exportToPowerPoint(presentation, activeTemplate);
    } catch (err: any) {
      setErrorMessage("PowerPoint export failed: " + err.message);
    }
  };

  const handlePdfExport = async () => {
    setErrorMessage(null);
    setExportingProgress(0);

    // Build the query container list of slide ids
    const slideIds = presentation.slides.map((_, idx) => `slide-canvas-${idx}`);
    
    try {
      await exportToPdf(slideIds, presentation.title, (progress) => {
        setExportingProgress(progress);
      });
    } catch (err: any) {
      setErrorMessage("PDF export error: " + err.message);
    } finally {
      // Clear progress toast after a small delay
      setTimeout(() => setExportingProgress(null), 1500);
    }
  };

  // Get visual images from keyword. Unsplash features landscape keyword matching.
  const getSlideImageUrl = (keyword: string) => {
    const term = encodeURIComponent(keyword || "abstract,minimalist");
    return `https://images.unsplash.com/featured/800x450/?${term}`;
  };

  return (
    <div className={`min-h-screen ${activeTemplate.bgColor} text-slate-900 flex flex-col font-sans transition-colors duration-300`}>
      
      {/* 1. Header Toolbar */}
      <header className="sticky top-0 z-40 bg-slate-900 text-white px-4 py-3 shadow-md border-b border-slate-800 flex flex-wrap gap-4 items-center justify-between">
        <div className="flex items-center gap-3">
          <div className="p-2 bg-gradient-to-tr from-indigo-500 to-pink-500 rounded-xl shadow-md">
            <PresentationIcon className="w-6 h-6 text-white" />
          </div>
          <div>
            <h1 className="text-lg font-bold tracking-tight bg-gradient-to-r from-white to-slate-300 bg-clip-text text-transparent flex items-center gap-2">
              AI Presentation Studio
              <span className="text-xs px-2 py-0.5 bg-gradient-to-r from-emerald-500 to-teal-600 text-white rounded-full font-semibold uppercase tracking-wider">
                Gemini 3.5
              </span>
            </h1>
            <p className="text-[10px] text-slate-400 font-mono hidden sm:block">
              {presentation.title ? `Active: ${presentation.title.slice(0, 42)}` : "Untitled Slides"}
            </p>
          </div>
        </div>

        {/* Outer Quick template swapper & exports */}
        <div className="flex items-center gap-2 flex-wrap sm:flex-nowrap">
          
          {/* Template Select Dropdown */}
          <div className="flex items-center gap-1.5 bg-slate-800 px-2.5 py-1.5 rounded-lg border border-slate-705">
            <Palette className="w-4 h-4 text-slate-300" />
            <select 
              value={activeTemplateId} 
              onChange={(e) => setActiveTemplateId(e.target.value as TemplateId)}
              className="bg-transparent border-none text-xs text-slate-150 text-white focus:outline-none cursor-pointer pr-1"
              id="global-template-selector"
            >
              {TEMPLATE_STYLES.map((t) => (
                <option key={t.id} value={t.id} className="bg-slate-900 text-white text-xs">
                  Style: {t.name}
                </option>
              ))}
            </select>
          </div>

          <div className="h-6 w-px bg-slate-800 hidden sm:block"></div>

          {/* PowerPoint download button */}
          <button
            onClick={handlePptxExport}
            className="flex items-center gap-1.5 px-3 py-1.5 bg-slate-800 hover:bg-slate-750 text-white text-xs font-semibold rounded-lg border border-slate-700 transition hover:border-orange-500/40"
            title="Download fully editable actual Microsoft PowerPoint output"
            id="btn-pptx-export"
          >
            <Download className="w-3.5 h-3.5 text-orange-400" />
            PowerPoint
          </button>

          {/* PDF Download Button */}
          <button
            onClick={handlePdfExport}
            className="flex items-center gap-1.5 px-3 py-1.5 bg-gradient-to-r from-indigo-600 to-indigo-700 hover:from-indigo-500 hover:to-indigo-600 text-white text-xs font-semibold rounded-lg shadow-sm transition"
            title="Export precise current slide preview renders as landscape A4 high-res PDF"
            id="btn-pdf-export"
          >
            <FileDown className="w-3.5 h-3.5 text-indigo-200" />
            Download PDF
          </button>
        </div>
      </header>

      {/* Error & Progress indicators */}
      <AnimatePresence>
        {errorMessage && (
          <motion.div 
            initial={{ opacity: 0, y: -10 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, y: -10 }}
            className="bg-red-50 border-b border-red-200 text-red-800 px-4 py-2.5 flex items-center justify-between text-xs"
          >
            <div className="flex items-center gap-2">
              <AlertCircle className="w-4 h-4 text-red-600 shrink-0" />
              <span>{errorMessage}</span>
            </div>
            <button 
              onClick={() => setErrorMessage(null)}
              className="text-red-500 hover:text-red-700 font-bold px-2 py-0.5"
            >
              ×
            </button>
          </motion.div>
        )}

        {exportingProgress !== null && (
          <motion.div 
            initial={{ opacity: 0, y: 15 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, y: 15 }}
            className="fixed bottom-4 left-4 z-50 bg-slate-900 text-white px-4 py-3 rounded-xl shadow-2xl border border-slate-800 flex items-center gap-3 max-w-sm"
          >
            <RefreshCw className="w-5 h-5 animate-spin text-indigo-400 shrink-0" />
            <div className="flex-1">
              <p className="text-xs font-bold">Generating PDF Documents...</p>
              <div className="w-full bg-slate-800 h-1.5 rounded-full mt-1 overflow-hidden">
                <div 
                  className="bg-indigo-500 h-full transition-all duration-350" 
                  style={{ width: `${exportingProgress}%` }}
                ></div>
              </div>
            </div>
            <span className="text-xs font-mono font-bold text-slate-400">{exportingProgress}%</span>
          </motion.div>
        )}
      </AnimatePresence>

      {/* 2. Main Workspace layout split */}
      <div className="flex-1 grid grid-cols-1 lg:grid-cols-12 overflow-hidden">
        
        {/* Workspace Outline (Left side - thumbnails list) */}
        <section className="lg:col-span-3 border-r border-slate-300 bg-slate-100/50 flex flex-col h-full overflow-hidden p-4">
          <div className="flex items-center justify-between mb-3 shrink-0">
            <h2 className="text-xs font-bold uppercase tracking-wider text-slate-500 flex items-center gap-1.5">
              <Grid className="w-3.5 h-3.5" />
              Slide Outline ({presentation.slides.length})
            </h2>
            <div className="flex items-center gap-1.5">
              <input
                type="file"
                id="outline-direct-pptx-picker"
                accept=".pptx,.ppt,.potx,.pot,.potm"
                className="hidden"
                onChange={(e) => {
                  if (e.target.files && e.target.files[0]) {
                    handleFileUpload(e.target.files[0]);
                    setRightSidebarTab("structure");
                  }
                }}
              />
              <button
                onClick={() => {
                  const picker = document.getElementById("outline-direct-pptx-picker");
                  if (picker) picker.click();
                }}
                className="text-xs px-2 py-1 bg-orange-50 hover:bg-orange-100 text-orange-700 font-bold border border-orange-200 rounded-lg flex items-center gap-1.5 shadow-3xs transition"
                title="Upload custom PowerPoint presentation format to reconstruct slides"
                id="btn-slide-outline-import-pptx"
              >
                <Upload className="w-3 h-3 text-orange-600 animate-pulse" />
                Upload PPT
              </button>
              <button 
                onClick={() => addNewSlide()}
                className="text-xs px-2.5 py-1 bg-white hover:bg-slate-50 text-slate-700 font-semibold border border-slate-200 rounded-lg flex items-center gap-1 shadow-xs transition"
                id="btn-slide-outline-add"
              >
                <Plus className="w-3 h-3" />
                Add
              </button>
            </div>
          </div>

          {/* Outlines List Container */}
          <div className="flex-1 overflow-y-auto space-y-2.5 max-h-[220px] lg:max-h-none pr-1">
            {presentation.slides.map((s, idx) => {
              const isActive = idx === activeSlideIndex;
              return (
                <div 
                  key={s.id}
                  onClick={() => setActiveSlideIndex(idx)}
                  className={`group relative p-2.5 rounded-xl border text-left cursor-pointer transition flex items-center gap-3 ${
                    isActive 
                      ? "bg-white border-indigo-500 ring-2 ring-indigo-500/10 shadow-sm" 
                      : "bg-white/60 hover:bg-white border-slate-200/80 hover:border-slate-350"
                  }`}
                  id={`thumbnail-card-${idx}`}
                >
                  {/* Number indicator */}
                  <span className="text-[10px] font-mono font-bold bg-slate-100 text-slate-500 px-1.5 py-1 rounded">
                    {idx + 1}
                  </span>

                  {/* Tiny layout icon & summary */}
                  <div className="flex-1 min-w-0">
                    <h3 className="text-xs font-semibold truncate text-slate-800">
                      {s.title || "(Untitled Slide)"}
                    </h3>
                    <p className="text-[9px] text-slate-400 capitalize font-mono mt-0.5">
                      Layout: {s.layout}
                    </p>
                  </div>

                  {/* Interaction controllers */}
                  <div className="flex items-center gap-0.5 shrink-0 sm:opacity-0 group-hover:opacity-100 transition pr-1">
                    <button 
                      onClick={(e) => {
                        e.stopPropagation();
                        reorderSlide("up", idx);
                      }}
                      disabled={idx === 0}
                      className="p-1 hover:bg-slate-100 text-slate-500 rounded disabled:opacity-30 disabled:hover:bg-transparent"
                      title="Move slide up"
                      id={`thumbnail-up-${idx}`}
                    >
                      <ChevronUp className="w-3.5 h-3.5" />
                    </button>
                    <button 
                      onClick={(e) => {
                        e.stopPropagation();
                        reorderSlide("down", idx);
                      }}
                      disabled={idx === presentation.slides.length - 1}
                      className="p-1 hover:bg-slate-100 text-slate-500 rounded disabled:opacity-30 disabled:hover:bg-transparent"
                      title="Move slide down"
                      id={`thumbnail-down-${idx}`}
                    >
                      <ChevronDown className="w-3.5 h-3.5" />
                    </button>
                    <button 
                      onClick={(e) => {
                        e.stopPropagation();
                        deleteSlide(idx);
                      }}
                      className="p-1 hover:bg-red-50 text-red-500 hover:text-red-650 rounded"
                      title="Delete slide"
                      id={`thumbnail-delete-${idx}`}
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>
              );
            })}
          </div>

          {/* Quick Deck Info Box */}
          <div className="mt-4 p-3 bg-white/70 border border-slate-200/60 rounded-xl text-left hidden lg:block">
            <h4 className="text-[10px] font-bold text-slate-500 uppercase tracking-widest mb-1">PRO-TIP: CUSTOMIZATION</h4>
            <p className="text-[11px] leading-relaxed text-slate-500">
              Double-click any text inside the widescreen center canvas to edit its slides values inline! Swapping layout configurations instantly reflows all content.
            </p>
          </div>
        </section>

        {/* 3. The Active Slide Viewport Canvas (Center Columns - span 6) */}
        <section className="lg:col-span-6 p-4 md:p-6 flex flex-col items-center justify-start overflow-hidden min-h-[460px] lg:min-h-0 bg-slate-200/40">
          
          {/* Layout visual state controller top header bar */}
          <div className="w-full max-w-2xl flex items-center justify-between mb-3 text-xs shrink-0 px-1">
            <div className="flex items-center gap-2">
              <span className="font-mono bg-slate-900 text-white rounded-md px-2 py-0.5 font-bold">
                SLIDE {activeSlideIndex + 1} OF {presentation.slides.length}
              </span>
              <span className="text-slate-500 text-[11px] italic hidden sm:inline">
                ({activeSlide?.layout || "title"} layout is selected)
              </span>
            </div>

            {/* Quick Layout Swapper Actions */}
            <div className="flex items-center gap-1.5 bg-white px-2 py-1 rounded-lg border border-slate-200 shadow-3xs">
              <span className="text-[10px] font-mono text-slate-400 uppercase">Reflow:</span>
              <select 
                value={activeSlide?.layout}
                onChange={(e) => updateActiveSlide({ layout: e.target.value as SlideLayout })}
                className="bg-transparent text-xs font-semibold text-slate-700 cursor-pointer focus:outline-none focus:ring-0 border-none pb-0.5"
                id="active-slide-layout-swapper"
              >
                {LAYOUT_PRESETS.map((preset) => (
                  <option key={preset.id} value={preset.id}>
                    {preset.name}
                  </option>
                ))}
              </select>
            </div>
          </div>

          {/* The true 16:9 Presentation Board Slide Aspect Box container */}
          {activeSlide ? (
            <div className="w-full max-w-2xl relative">
              
              {/* Visual Presentation Target container scaled to look absolute professional */}
              <div 
                id={`slide-canvas-${activeSlideIndex}`}
                className={`w-full aspect-[16/9] ${activeSlide.accentColor || activeTemplate.slideBgColor} ${activeTemplate.textColor} ${activeTemplate.fontFamily} border ${activeTemplate.borderStyle} shadow-xl relative overflow-hidden transition-all duration-300 p-8 md:p-11 flex flex-col justify-between`}
              >
                
                {/* Genuine PowerPoint Slide / Custom Background Image Backdrop */}
                {activeSlide.backgroundImage && (
                  <div className="absolute inset-0 z-0 pointer-events-none overflow-hidden">
                    <img 
                      src={activeSlide.backgroundImage}
                      referrerPolicy="no-referrer"
                      className="w-full h-full object-cover select-none"
                      style={{ opacity: activeSlide.backgroundImageOpacity !== undefined ? activeSlide.backgroundImageOpacity : 0.95 }}
                      alt="Slide Background Texture"
                    />
                    <div className="absolute inset-0 bg-black/15"></div>
                  </div>
                )}
                
                {/* Visual Top Decorative Trim (Template dependent) */}
                <div className={`absolute top-0 left-0 w-full h-[6px] bg-indigo-500 ${
                  activeTemplate.id === "carbon" ? "bg-emerald-400" :
                  activeTemplate.id === "warm-editorial" ? "bg-[#C96D56]" :
                  activeTemplate.id === "creative-bold" ? "bg-pink-500" :
                  activeTemplate.id === "forest-calm" ? "bg-[#B08D46]" :
                  activeTemplate.id === "midnight-royal" ? "bg-[#E6C665]" :
                  "bg-teal-500"
                }`}></div>

                {/* SLIDE CARD BACKGROUND PATTERNS (Subtle aesthetic enhancements so it has ZERO slop characteristics) */}
                {activeTemplate.id === "carbon" && (
                  <div className="absolute inset-0 opacity-2 pointer-events-none bg-[radial-gradient(#10B981_1px,transparent_1px)] [background-size:16px_16px]"></div>
                )}
                {activeTemplate.id === "creative-bold" && (
                  <div className="absolute inset-0 opacity-3 pointer-events-none bg-[linear-gradient(to_right,#312E81_1px,transparent_1px),linear-gradient(to_bottom,#312E81_1px,transparent_1px)] [background-size:24px_24px]"></div>
                )}

                {/* Subtitle / Category Label tracking */}
                <div className="flex justify-between items-start shrink-0 mb-2 relative z-10 select-none">
                  <input
                    type="text"
                    value={activeSlide.subtitle || ""}
                    onChange={(e) => updateActiveSlide({ subtitle: e.target.value })}
                    className="bg-transparent border-b border-transparent hover:border-dashed hover:border-slate-400/50 focus:border-indigo-400 uppercase text-[11px] tracking-widest font-bold tracking-tight font-mono focus:outline-none max-w-xs cursor-text py-0.5"
                    placeholder="CLICK TO ADD CATEGORY TAG"
                    title="Click inline to edit slide category tag"
                  />
                  
                  {/* Decorative slide count print visual */}
                  <span className="text-[11px] font-mono font-bold opacity-45">{activeSlideIndex + 1}</span>
                </div>

                {/* LAYOUT LOGIC */}
                <div className="flex-1 flex flex-col justify-center my-3 relative z-10 w-full min-h-0 overflow-hidden select-text">
                  <AnimatePresence mode="wait">
                    <motion.div
                      key={`${activeSlide.id}-${activeSlide.layout}`}
                      initial={{ opacity: 0, y: 8 }}
                      animate={{ opacity: 1, y: 0 }}
                      exit={{ opacity: 0, y: -8 }}
                      transition={{ duration: 0.2 }}
                      className="w-full h-full flex flex-col justify-center"
                    >
                      
                      {/* LAYOUT 1: COVER PAGE */}
                      {activeSlide.layout === "title" && (
                        <div className="text-left py-2">
                          <textarea
                            value={activeSlide.title || ""}
                            onChange={(e) => updateActiveSlide({ title: e.target.value })}
                            className={`w-full bg-transparent border-b border-transparent hover:border-dashed hover:border-slate-400/50 focus:border-indigo-400 text-3xl md:text-4xl ${activeTemplate.headingFont} focus:outline-none resize-none cursor-text mb-3 leading-tight`}
                            rows={2}
                            placeholder="Slide Title Text"
                            title="Click inline to edit Cover Title"
                          />
                          <div className={`w-32 h-[3px] my-3 rounded ${
                            activeTemplate.id === "carbon" ? "bg-emerald-400" :
                            activeTemplate.id === "warm-editorial" ? "bg-[#C96D56]" :
                            activeTemplate.id === "creative-bold" ? "bg-pink-500" :
                            activeTemplate.id === "forest-calm" ? "bg-[#B08D46]" :
                            "bg-teal-500"
                          }`} />
                          <textarea
                            value={activeSlide.content?.[0] || activeSlide.subtitle || presentation.subtitle || ""}
                            onChange={(e) => updateActiveSlide({ 
                              subtitle: e.target.value,
                              content: [e.target.value]
                            })}
                            className="w-full bg-transparent border-b border-transparent hover:border-dashed hover:border-slate-400/50 focus:border-indigo-400 text-[13px] md:text-sm focus:outline-none resize-none cursor-text text-slate-400 leading-relaxed"
                            rows={2}
                            placeholder="Decks introduction description details"
                            title="Click inline to edit Cover Subtitle"
                          />
                        </div>
                      )}

                      {/* LAYOUT 2: BULLET POINTS */}
                      {activeSlide.layout === "bullets" && (
                        <div className="grid grid-cols-1 md:grid-cols-12 gap-5 h-full items-center">
                          <div className="md:col-span-8 flex flex-col justify-center">
                            <input
                              type="text"
                              value={activeSlide.title || ""}
                              onChange={(e) => updateActiveSlide({ title: e.target.value })}
                              className={`w-full bg-transparent border-b border-transparent hover:border-dashed hover:border-slate-400/50 focus:border-indigo-400 text-xl md:text-2xl ${activeTemplate.headingFont} focus:outline-none cursor-text mb-4`}
                              placeholder="Slide Header Title"
                              title="Click inline to edit Title"
                            />
                            
                            <div className="space-y-2 md:space-y-3 pl-1 text-[12px] md:text-[13px] leading-relaxed">
                              {(activeSlide.content || []).map((point, index) => (
                                <div key={index} className="flex items-start gap-2">
                                  <span className="text-indigo-400 mt-1 font-bold shrink-0">▪</span>
                                  <input
                                    type="text"
                                    value={point}
                                    onChange={(e) => {
                                      const arr = [...(activeSlide.content || [])];
                                      arr[index] = e.target.value;
                                      updateActiveSlide({ content: arr });
                                    }}
                                    className="flex-1 bg-transparent border-b border-transparent hover:border-dashed hover:border-slate-400/50 focus:border-indigo-400 focus:outline-none cursor-text"
                                    placeholder="Enter bullet point details"
                                  />
                                </div>
                              ))}
                            </div>
                          </div>
                          
                          {/* Aesthetic side graphic helper based on visualHint keyword */}
                          <div className="md:col-span-4 hidden md:flex items-center justify-center">
                            <div className="w-full h-28 relative rounded-xl overflow-hidden border border-slate-700/10 group select-none shadow-3xs">
                              <img 
                                src={getSlideImageUrl(activeSlide.visualHint)} 
                                referrerPolicy="no-referrer"
                                alt={activeSlide.visualHint || "concept"} 
                                className="w-full h-full object-cover grayscale-30 contrast-110"
                              />
                              <div className="absolute inset-0 bg-gradient-to-t from-slate-900/40 to-transparent"></div>
                            </div>
                          </div>
                        </div>
                      )}

                      {/* LAYOUT 3: TWO COLUMN SIDE-BY-SIDE */}
                      {activeSlide.layout === "two-column" && (
                        <div className="h-full flex flex-col justify-center">
                          <input
                            type="text"
                            value={activeSlide.title || ""}
                            onChange={(e) => updateActiveSlide({ title: e.target.value })}
                            className={`w-full bg-transparent border-b border-transparent hover:border-dashed hover:border-slate-400/50 focus:border-indigo-400 text-xl md:text-2xl ${activeTemplate.headingFont} focus:outline-none cursor-text mb-4`}
                            placeholder="Slide Split Comparisons"
                          />

                          <div className="grid grid-cols-2 gap-4 md:gap-6">
                            
                            {/* Column 1 Box */}
                            <div className="p-3 rounded-lg border border-slate-400/10 bg-slate-400/2">
                              <h4 className="text-[10px] uppercase font-bold tracking-wider opacity-60 mb-2 border-b pb-1 border-dashed border-slate-400/20">CONCEPT A / ASSET</h4>
                              <div className="space-y-1.5 md:space-y-2.5 text-[11px] md:text-[12px] leading-relaxed">
                                {(activeSlide.column1 || []).map((point, index) => (
                                  <input
                                    key={index}
                                    type="text"
                                    value={point}
                                    onChange={(e) => {
                                      const arr = [...(activeSlide.column1 || [])];
                                      arr[index] = e.target.value;
                                      updateActiveSlide({ column1: arr });
                                    }}
                                    className="w-full bg-transparent border-b border-transparent hover:border-dashed hover:border-slate-400/30 focus:border-indigo-400 focus:outline-none cursor-text truncate"
                                    placeholder="Column 1 item"
                                  />
                                ))}
                              </div>
                            </div>

                            {/* Column 2 Box */}
                            <div className="p-3 rounded-lg border border-slate-400/10 bg-slate-400/2">
                              <h4 className="text-[10px] uppercase font-bold tracking-wider opacity-60 mb-2 border-b pb-1 border-dashed border-slate-400/20">CONCEPT B / OPTION</h4>
                              <div className="space-y-1.5 md:space-y-2.5 text-[11px] md:text-[12px] leading-relaxed">
                                {(activeSlide.column2 || []).map((point, index) => (
                                  <input
                                    key={index}
                                    type="text"
                                    value={point}
                                    onChange={(e) => {
                                      const arr = [...(activeSlide.column2 || [])];
                                      arr[index] = e.target.value;
                                      updateActiveSlide({ column2: arr });
                                    }}
                                    className="w-full bg-transparent border-b border-transparent hover:border-dashed hover:border-slate-400/30 focus:border-indigo-400 focus:outline-none cursor-text truncate"
                                    placeholder="Column 2 item"
                                  />
                                ))}
                              </div>
                            </div>
                          </div>
                        </div>
                      )}

                      {/* LAYOUT 4: EXPERT QUOTE HEADER */}
                      {activeSlide.layout === "quote" && (
                        <div className="text-center py-2 max-w-xl mx-auto flex flex-col items-center justify-center h-full">
                          <span className="text-3xl text-indigo-400 font-mono select-none">“</span>
                          <textarea
                            value={activeSlide.quote || ""}
                            onChange={(e) => updateActiveSlide({ quote: e.target.value })}
                            className="w-full bg-transparent border-b border-transparent hover:border-dashed hover:border-slate-400/50 focus:border-indigo-400 text-sm md:text-base italic text-center focus:outline-none resize-none leading-relaxed px-4"
                            rows={3}
                            placeholder="Double click to edit quote content statement text..."
                            title="Click inline to edit Quote Statement"
                          />
                          <span className="text-3xl text-indigo-400 font-mono leading-none select-none">”</span>
                          
                          <input
                            type="text"
                            value={activeSlide.quoteAuthor || ""}
                            onChange={(e) => updateActiveSlide({ quoteAuthor: e.target.value })}
                            className="bg-transparent border-b border-transparent hover:border-dashed hover:border-slate-400/50 focus:border-indigo-400 text-xs text-center font-bold tracking-tight focus:outline-none mt-2 w-48"
                            placeholder="Author Name, Title"
                            title="Click inline to edit Quote Author"
                          />
                        </div>
                      )}

                      {/* LAYOUT 5: MASSIVE STATISTICS PANEL */}
                      {activeSlide.layout === "stat" && (
                        <div className="h-full flex flex-col justify-center">
                          <input
                            type="text"
                            value={activeSlide.title || ""}
                            onChange={(e) => updateActiveSlide({ title: e.target.value })}
                            className={`w-full bg-transparent border-b border-transparent hover:border-dashed hover:border-slate-400/50 focus:border-indigo-400 text-xl md:text-2xl ${activeTemplate.headingFont} focus:outline-none cursor-text mb-4`}
                            placeholder="Slide Statistics Insight"
                          />

                          <div className="grid grid-cols-1 md:grid-cols-12 gap-5 items-center">
                            
                            {/* Big Number Left Column (Span 5) */}
                            <div className="md:col-span-5 text-center md:text-right border-b md:border-b-0 md:border-r border-slate-400/10 pb-4 md:pb-0 md:pr-6">
                              <input
                                type="text"
                                value={activeSlide.statNumber || ""}
                                onChange={(e) => updateActiveSlide({ statNumber: e.target.value })}
                                className="w-full bg-transparent border-b border-transparent hover:border-dashed hover:border-slate-400/50 focus:border-indigo-400 text-6xl md:text-7xl font-extrabold focus:outline-none text-center md:text-right text-indigo-550 tracking-tighter"
                                placeholder="100%"
                                title="Click to edit big stat number"
                              />
                            </div>

                            {/* Statistic Explainer Right (Span 7) */}
                            <div className="md:col-span-7 text-left md:pl-2">
                              <textarea
                                value={activeSlide.statLabel || ""}
                                onChange={(e) => updateActiveSlide({ statLabel: e.target.value })}
                                className="w-full bg-transparent border-b border-transparent hover:border-dashed hover:border-slate-400/50 focus:border-indigo-400 text-xs md:text-sm focus:outline-none resize-none leading-relaxed text-slate-400"
                                rows={3}
                                placeholder="Details describing the percentage multiplier or specific timeline stats values."
                                title="Click to edit stat explanation"
                              />
                            </div>
                          </div>
                        </div>
                      )}

                      {/* LAYOUT 6: IMAGE SPOTLIGHT SHIFT */}
                      {activeSlide.layout === "image-grid" && (
                        <div className="grid grid-cols-1 md:grid-cols-12 gap-4 md:gap-5 h-full items-center">
                          
                          {/* Left Description Box (Span 6) */}
                          <div className="md:col-span-6 flex flex-col justify-center">
                            <input
                              type="text"
                              value={activeSlide.title || ""}
                              onChange={(e) => updateActiveSlide({ title: e.target.value })}
                              className={`w-full bg-transparent border-b border-transparent hover:border-dashed hover:border-slate-400/50 focus:border-indigo-400 text-xl md:text-2xl ${activeTemplate.headingFont} focus:outline-none cursor-text mb-3`}
                              placeholder="Visual Presentation Spotlight"
                              title="Click to edit slide title"
                            />
                            
                            <textarea
                              value={activeSlide.content?.[0] || ""}
                              onChange={(e) => updateActiveSlide({ content: [e.target.value] })}
                              className="w-full bg-transparent border-b border-transparent hover:border-dashed hover:border-slate-400/50 focus:border-indigo-400 text-xs md:text-[13px] focus:outline-none resize-none leading-relaxed text-slate-400"
                              rows={5}
                              placeholder="Write beautiful storytelling paragraphs or descriptive reports to outline this visual topic item."
                              title="Click to edit description paragraph"
                            />
                          </div>

                          {/* Large Image Right panel (Span 6) */}
                          <div className="md:col-span-6 h-full min-h-[140px] md:min-h-[180px] relative rounded-xl overflow-hidden border border-slate-700/10 group shadow-sm flex flex-col justify-end">
                            <img 
                              src={getSlideImageUrl(activeSlide.visualHint)} 
                              referrerPolicy="no-referrer"
                              alt={activeSlide.visualHint} 
                              className="absolute inset-0 w-full h-full object-cover grayscale-[10%] brightness-90 contrast-105"
                            />
                            <div className="absolute inset-0 bg-gradient-to-t from-slate-950/85 via-slate-950/30 to-transparent"></div>
                            
                            {/* Overlay tag for the visual term */}
                            <div className="relative p-2.5 z-10 text-left bg-slate-950/50 backdrop-blur-3xs border-t border-slate-800/20">
                              <p className="text-[8px] font-mono tracking-widest text-[#B08D46] uppercase font-bold">Image Prompt Term</p>
                              <div className="flex items-center gap-1 mt-0.5">
                                <ImageIcon className="w-3.5 h-3.5 text-slate-300 shrink-0" />
                                <input
                                  type="text"
                                  value={activeSlide.visualHint || ""}
                                  onChange={(e) => updateActiveSlide({ visualHint: e.target.value })}
                                  className="w-full bg-transparent text-[11px] font-mono text-slate-200 border-none focus:outline-none cursor-text focus:ring-0 truncate"
                                  placeholder="abstract background pattern"
                                  title="Edit keyword to load a different Unsplash photo!"
                                />
                              </div>
                            </div>
                          </div>
                        </div>
                      )}

                    </motion.div>
                  </AnimatePresence>
                </div>

                {/* 6. Footer branding row (Aesthetic decor - no slop, highly professional) */}
                <div className="flex justify-between items-center text-[9px] font-mono opacity-50 shrink-0 mt-2 select-none border-t border-slate-400/15 pt-2 uppercase">
                  <span>PowerPoint & PDF Pack</span>
                  <span className="truncate max-w-xs text-right">
                    Style preset: {activeTemplate.name}
                  </span>
                </div>

              </div>

              {/* SLIDE NAVIGATION CONTROLLER (Manual Buttons, Auto Sliding, and Progress Indicator) */}
              <div className="w-full mt-4 bg-white border border-slate-200 rounded-xl p-3 shadow-2xs flex flex-col md:flex-row gap-3 items-center justify-between text-left">
                
                {/* Manual Navigation buttons */}
                <div className="flex items-center gap-1.5 w-full md:w-auto justify-between sm:justify-start">
                  <button
                    onClick={() => {
                      if (activeSlideIndex > 0) {
                        setActiveSlideIndex(activeSlideIndex - 1);
                      } else {
                        setActiveSlideIndex(presentation.slides.length - 1);
                      }
                    }}
                    className="p-1 px-3 bg-slate-50 hover:bg-slate-100 text-slate-700 rounded-lg border border-slate-200 hover:border-slate-300 transition flex items-center gap-1.5 text-xs font-bold shrink-0 shadow-3xs"
                    title="Slide to previous page (Left)"
                    id="deck-slide-prev"
                  >
                    <ArrowLeft className="w-3.5 h-3.5" />
                    <span>Prev</span>
                  </button>

                  <div className="px-3 py-1.5 bg-slate-50/50 border border-slate-150 rounded-md text-xs font-semibold font-mono text-slate-600 flex items-center select-none shadow-3xs shrink-0">
                    Page <span className="font-extrabold text-indigo-600 mx-1">{activeSlideIndex + 1}</span> of <span className="text-slate-500 ml-1 font-bold">{presentation.slides.length}</span>
                  </div>

                  <button
                    onClick={() => {
                      if (activeSlideIndex < presentation.slides.length - 1) {
                        setActiveSlideIndex(activeSlideIndex + 1);
                      } else {
                        setActiveSlideIndex(0);
                      }
                    }}
                    className="p-1 px-3 bg-slate-50 hover:bg-slate-100 text-slate-700 rounded-lg border border-slate-200 hover:border-slate-300 transition flex items-center gap-1.5 text-xs font-bold shrink-0 shadow-3xs"
                    title="Slide to next page (Right)"
                    id="deck-slide-next"
                  >
                    <span>Next</span>
                    <ArrowRight className="w-3.5 h-3.5" />
                  </button>
                </div>

                {/* Autoplay Slides / Slideshow Controls */}
                <div className="flex items-center gap-2 w-full md:w-auto justify-between md:justify-start border-t md:border-t-0 pt-2.5 md:pt-0 border-slate-100">
                  <button
                    onClick={() => setIsAutoplay(!isAutoplay)}
                    className={`px-3 py-1.5 rounded-lg text-xs font-bold flex items-center gap-1.5 transition border shrink-0 shadow-3xs ${
                      isAutoplay 
                        ? "bg-red-50 border-red-200 text-red-650 hover:bg-red-100 animate-pulse" 
                        : "bg-indigo-600 border-indigo-500 text-white hover:bg-indigo-700"
                    }`}
                    title={isAutoplay ? "Pause auto sliding" : "Start automatic sliding pages"}
                    id="deck-slide-autoplay"
                  >
                    {isAutoplay ? (
                      <>
                        <Pause className="w-3.5 h-3.5 text-red-600 animate-pulse" />
                        <span>Stop Slideshow</span>
                      </>
                    ) : (
                      <>
                        <Play className="w-3.5 h-3.5 fill-current" />
                        <span>Autoplay Slides</span>
                      </>
                    )}
                  </button>
                  
                  <div className="flex items-center gap-1 select-none font-mono">
                    <span className="text-[10px] text-slate-400">Interval:</span>
                    <select
                      value={autoplayInterval}
                      onChange={(e) => setAutoplayInterval(parseInt(e.target.value))}
                      className="text-[11px] font-semibold bg-slate-50 border border-slate-200 rounded-lg p-1.5 text-slate-700 focus:outline-none focus:ring-1 focus:ring-indigo-500 cursor-pointer"
                      disabled={isAutoplay}
                      title="Adjust auto-slide interval"
                      id="deck-slide-interval"
                    >
                      <option value={2000}>2s</option>
                      <option value={3000}>3s</option>
                      <option value={4000}>4s</option>
                      <option value={5000}>5s</option>
                      <option value={8000}>8s</option>
                      <option value={10000}>10s</option>
                    </select>
                  </div>
                </div>

                {/* Visual indicator progress circles to jump instantly */}
                <div className="hidden lg:flex items-center gap-1 select-none flex-wrap pr-1 max-w-[120px]">
                  {presentation.slides.map((_, dotIdx) => (
                    <button
                      key={dotIdx}
                      onClick={() => setActiveSlideIndex(dotIdx)}
                      className={`h-1.5 rounded-full transition-all duration-300 ${
                        dotIdx === activeSlideIndex 
                          ? "w-4 bg-indigo-600" 
                          : "w-1.5 bg-slate-250 hover:bg-indigo-400 bg-slate-305"
                      }`}
                      title={`Jump straight to slide page #${dotIdx + 1}`}
                    />
                  ))}
                </div>

              </div>
              
            </div>
          ) : (
            <div className="py-20 text-center">
              <PresentationIcon className="w-12 h-12 text-slate-300 mx-auto mb-2" />
              <p className="text-slate-500 font-semibold">No active slide selected.</p>
              <p className="text-xs text-slate-400">Click a slide from outline list or create one.</p>
            </div>
          )}

          {/* Quick Active Actions block */}
          {activeSlide && (
            <div className="flex flex-wrap gap-2.5 items-center justify-center mt-4">
              <button
                onClick={() => addNewSlide(activeSlide.layout)}
                className="px-3.5 py-1.5 bg-white hover:bg-slate-550 hover:bg-slate-50 text-slate-700 font-semibold text-xs border border-slate-200 rounded-lg shadow-3xs flex items-center gap-1.5 transition"
                title="Duplicate active layout"
              >
                <Plus className="w-3.5 h-3.5" />
                Duplicate Selected Layout
              </button>

              <button
                onClick={() => {
                  const arr = [...presentation.slides];
                  const promptTerm = prompt("Enter a new Unsplash image search term:", activeSlide.visualHint);
                  if (promptTerm) {
                    updateActiveSlide({ visualHint: promptTerm });
                  }
                }}
                className="px-3.5 py-1.5 bg-white hover:bg-slate-50 text-slate-700 font-semibold text-xs border border-slate-200 rounded-lg shadow-3xs flex items-center gap-1.5 transition"
                title="Change image keywords"
              >
                <RefreshCw className="w-3.5 h-3.5 text-teal-600 animate-hover-spin" />
                Regenerate Backdrop Image
              </button>
            </div>
          )}

        </section>

        {/* 4. AI Generator Console & Detail Editor Sidebar (Right side - spans 3) */}
        <section className="lg:col-span-3 border-l border-slate-300 bg-white flex flex-col h-full overflow-hidden">
          
          {/* Sidebar Tabs Selectors */}
          <div className="border-b border-slate-200 grid grid-cols-3 text-center shrink-0">
            <button
              onClick={() => setRightSidebarTab("ai")}
              className={`py-2 px-1 text-[10px] font-bold uppercase tracking-wider flex flex-col sm:flex-row items-center justify-center gap-1 border-b-2 transition ${
                rightSidebarTab === "ai" 
                  ? "border-indigo-600 text-indigo-600 bg-indigo-50/10" 
                  : "border-transparent text-slate-400 hover:text-slate-600"
              }`}
              id="sidebar-tab-ai"
            >
              <Sparkles className="w-3 h-3" />
              AI Prompt
            </button>
            <button
              onClick={() => setRightSidebarTab("structure")}
              className={`py-2 px-1 text-[10px] font-bold uppercase tracking-wider flex flex-col sm:flex-row items-center justify-center gap-1 border-b-2 transition ${
                rightSidebarTab === "structure" 
                  ? "border-indigo-600 text-indigo-600 bg-indigo-50/10" 
                  : "border-transparent text-slate-400 hover:text-slate-600"
              }`}
              id="sidebar-tab-structure"
            >
              <FileText className="w-3 h-3" />
              Upload Structure
            </button>
            <button
              onClick={() => setRightSidebarTab("customize")}
              className={`py-2 px-1 text-[10px] font-bold uppercase tracking-wider flex flex-col sm:flex-row items-center justify-center gap-1 border-b-2 transition ${
                rightSidebarTab === "customize" 
                  ? "border-indigo-600 text-indigo-600 bg-indigo-50/10" 
                  : "border-transparent text-slate-400 hover:text-slate-600"
              }`}
              id="sidebar-tab-customizer"
            >
              <Edit3 className="w-3 h-3" />
              Customizer
            </button>
          </div>

          {/* Sidebar Content body */}
          <div className="flex-1 overflow-y-auto p-4 space-y-4">

            {rightSidebarTab === "ai" && (
              
              /* AI DRAFT BUILDER TAB */
              <div className="space-y-4 text-left">
                <div>
                  <h3 className="text-xs font-bold text-slate-800 uppercase tracking-wide mb-1.5">
                    1. What is your presentation topic?
                  </h3>
                  <p className="text-[10px] text-slate-400 leading-relaxed mb-2">
                    Our AI copy writer handles headlines, quantitative statistics, expert citation quotes, and narrative bullet grids.
                  </p>
                  <textarea
                    value={topicPrompt}
                    onChange={(e) => setTopicPrompt(e.target.value)}
                    placeholder="e.g., A client pitch for a tech startup delivering specialty cold brew coffee via green electric cargo-bikes."
                    className="w-full text-xs p-3 border border-slate-200 rounded-xl focus:ring-1 focus:ring-indigo-500 focus:outline-none min-h-[90px] leading-relaxed"
                    id="input-topic-prompt"
                  />
                </div>

                {/* slide count control */}
                <div>
                  <div className="flex justify-between items-center mb-1.5">
                    <h3 className="text-xs font-bold text-slate-800 uppercase tracking-wide">
                      2. Slide Deck Size
                    </h3>
                    <span className="text-xs font-mono font-extrabold text-indigo-600 bg-indigo-50 border border-indigo-100 rounded px-1.5">
                      {requestedSlideCount} Slides
                    </span>
                  </div>
                  <input
                    type="range"
                    min="3"
                    max="12"
                    value={requestedSlideCount}
                    onChange={(e) => setRequestedSlideCount(Number(e.target.value))}
                    className="w-full h-1.5 bg-slate-200 rounded-lg appearance-none cursor-pointer accent-indigo-600 focus:outline-none"
                    id="slider-slide-count"
                  />
                  <div className="flex justify-between text-[10px] text-slate-400 font-mono mt-1">
                    <span>3 slides (Short Pitch)</span>
                    <span>12 slides (In-Depth)</span>
                  </div>
                </div>

                {/* Inline template previews */}
                <div>
                  <h3 className="text-xs font-bold text-slate-800 uppercase tracking-wide mb-2">
                    3. Select Mood Preset
                  </h3>
                  <div className="space-y-2 max-h-[220px] overflow-y-auto pr-1">
                    {TEMPLATE_STYLES.map((style) => {
                      const isSelected = activeTemplateId === style.id;
                      return (
                        <div
                          key={style.id}
                          onClick={() => setActiveTemplateId(style.id)}
                          className={`p-2.5 border rounded-xl cursor-pointer transition text-left flex items-start gap-2.5 ${
                            isSelected 
                              ? "border-indigo-600 bg-indigo-100/20 ring-1 ring-indigo-500/25" 
                              : "border-slate-200 hover:border-slate-350 hover:bg-slate-50"
                          }`}
                          id={`preset-card-${style.id}`}
                        >
                          <div className={`w-3.5 h-3.5 rounded-full mt-0.5 shrink-0 shadow-3xs ${
                            style.id === "carbon" ? "bg-emerald-400" :
                            style.id === "warm-editorial" ? "bg-[#C96D56]" :
                            style.id === "creative-bold" ? "bg-pink-500" :
                            style.id === "forest-calm" ? "bg-[#B08D46]" :
                            "bg-teal-500"
                          }`} />
                          <div className="flex-1 min-w-0">
                            <h4 className="text-xs font-bold text-slate-800 leading-tight flex justify-between">
                              {style.name}
                              {isSelected && <Check className="w-3.5 h-3.5 text-indigo-600" />}
                            </h4>
                            <p className="text-[10px] text-slate-500 leading-normal mt-0.5">
                              {style.description}
                            </p>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>

                {/* Call-to-action build button */}
                <button
                  type="button"
                  onClick={handleAiGeneration}
                  disabled={isGenerating}
                  className="w-full py-3 px-4 bg-gradient-to-r from-slate-900 to-indigo-950 text-white rounded-xl font-bold text-xs uppercase tracking-wider hover:shadow-md transition flex items-center justify-center gap-2.5 disabled:opacity-40"
                  id="btn-trigger-generation"
                >
                  {isGenerating ? (
                    <>
                      <RefreshCw className="w-4 h-4 animate-spin text-indigo-300" />
                      <span>Generating Deck...</span>
                    </>
                  ) : (
                    <>
                      <Sparkles className="w-4 h-4 text-pink-300" />
                      <span>Draft PDF & PowerPoint Now</span>
                    </>
                  )}
                </button>

                {/* Glowing AI Loading Spinner Drawer layout */}
                {isGenerating && (
                  <motion.div 
                    initial={{ opacity: 0, y: 10 }}
                    animate={{ opacity: 1, y: 0 }}
                    className="p-3.5 border border-indigo-100 bg-indigo-50/20 rounded-xl relative overflow-hidden"
                  >
                    <div className="absolute top-0 left-0 w-full bg-indigo-600 h-[3px] animate-pulse"></div>
                    <p className="text-[11px] font-bold text-indigo-800 font-mono animate-pulse">
                      STATUS REPORT:
                    </p>
                    <p className="text-xs text-indigo-950 font-medium mt-1">
                      {LOADING_STATUS_MESSAGES[loadingMessageIndex]}
                    </p>
                  </motion.div>
                )}

              </div>

            )}

            {rightSidebarTab === "structure" && (
              /* STRUCTURE IMPORT TAB */
              <div className="space-y-4 text-left">
                <div>
                  <h3 className="text-xs font-bold text-slate-800 uppercase tracking-wide mb-1.5 flex items-center gap-1.5">
                    <FileText className="w-4 h-4 text-indigo-500" />
                    1. Upload Presentation Structure
                  </h3>
                  <p className="text-[10px] text-slate-400 leading-relaxed mb-3">
                    Upload your PowerPoint presentation file (<strong>.pptx</strong>), or plain text outline (.txt, .md, .json) to instantly make a matching theme presentation.
                  </p>

                  {/* Drag and Drop Zone Conforming to Usability Patterns */}
                  <div
                    onDragOver={(e) => {
                      e.preventDefault();
                      setDragOver(true);
                    }}
                    onDragLeave={() => setDragOver(false)}
                    onDrop={(e) => {
                      e.preventDefault();
                      setDragOver(false);
                      if (e.dataTransfer.files && e.dataTransfer.files[0]) {
                        handleFileUpload(e.dataTransfer.files[0]);
                      }
                    }}
                    onClick={() => {
                      const picker = document.getElementById("structure-file-picker");
                      if (picker) picker.click();
                    }}
                    className={`border-2 border-dashed rounded-xl p-4 text-center cursor-pointer transition ${
                      dragOver 
                        ? "border-indigo-500 bg-indigo-50/50" 
                        : uploadedFileName 
                          ? "border-emerald-500 bg-emerald-50/10" 
                          : "border-slate-200 hover:border-slate-350 bg-slate-50/50"
                    }`}
                  >
                    <input
                      type="file"
                      id="structure-file-picker"
                      accept=".pptx,.ppt,.potx,.pot,.potm,.txt,.md,.json,.csv"
                      className="hidden"
                      onChange={(e) => {
                        if (e.target.files && e.target.files[0]) {
                          handleFileUpload(e.target.files[0]);
                        }
                      }}
                    />
                    <UploadCloud className={`w-8 h-8 mx-auto mb-2 ${uploadedFileName ? 'text-emerald-500 animate-bounce' : 'text-slate-400'}`} />
                    <p className="text-xs font-bold text-slate-700">
                      {uploadedFileName ? `Loaded: ${uploadedFileName}` : "Drag & Drop PPTX or outline file"}
                    </p>
                    <p className="text-[10px] text-slate-400 mt-1">
                      Supports .pptx, .txt, .md, .json or click to browse
                    </p>
                  </div>
                </div>

                {/* Plain Input / Paste area */}
                <div>
                  <label className="block text-[11px] font-bold text-slate-500 uppercase tracking-wider mb-1.5">
                    2. Or Paste Outline Content / Key Metrics
                  </label>
                  <textarea
                    value={structureText}
                    onChange={(e) => setStructureText(e.target.value)}
                    placeholder="Slide 1: Executive Summary&#10;- Vision to revolutionize healthcare&#10;- 2026 expansion plans&#10;&#10;Slide 2: Our Impact&#10;Key statistic: 250k+ active medical consultations&#10;Description: Exponential growth year over year."
                    className="w-full text-xs p-3 border border-slate-200 rounded-xl focus:ring-1 focus:ring-indigo-500 focus:outline-none min-h-[140px] leading-relaxed font-mono bg-slate-50/20"
                    id="input-structure-textarea"
                  />
                  <div className="bg-amber-50/60 border border-amber-100 p-2.5 text-[10px] text-amber-800 leading-normal rounded-lg mt-1.5">
                    <span className="font-bold">💡 Design Guide:</span> Mention quotes, split columns, list items, or numbers explicitly to trigger matching visual blocks automatically.
                  </div>
                </div>

                {/* Custom Content Requirements / Prompt Topic Overlay */}
                <div>
                  <label className="block text-[11px] font-bold text-slate-500 uppercase tracking-wider mb-1.5">
                    3. Content Topic or Custom Requirements (Optional)
                  </label>
                  <textarea
                    value={customRequirement}
                    onChange={(e) => setCustomRequirement(e.target.value)}
                    placeholder="e.g. Rewrite slide text to be about 'Renewable Wind Energy in Modern Cities' matching current slide layout sequence and slot counts!"
                    className="w-full text-xs p-3 border border-slate-200 rounded-xl focus:ring-1 focus:ring-indigo-500 focus:outline-none min-h-[90px] leading-relaxed bg-indigo-50/5 text-slate-800"
                    id="input-custom-requirement"
                  />
                  <p className="text-[10px] text-indigo-600/80 leading-normal mt-1">
                    ✨ Pro Tip: Let AI overwrite or augment structural slides with customized content topics on-the-fly!
                  </p>
                </div>

                {/* Template Preset Swapper Badge */}
                <div className="p-3 bg-slate-50 rounded-xl border border-slate-200 text-left">
                  <h4 className="text-[10px] font-bold text-slate-500 uppercase tracking-widest mb-1.5">Selected Presentation Theme Style</h4>
                  <div className="flex items-center gap-2 font-sans">
                    <div className={`w-3.5 h-3.5 rounded-full shrink-0 shadow-3xs ${
                      activeTemplate.id === "carbon" ? "bg-emerald-400" :
                      activeTemplate.id === "warm-editorial" ? "bg-[#C96D56]" :
                      activeTemplate.id === "creative-bold" ? "bg-pink-500" :
                      activeTemplate.id === "forest-calm" ? "bg-[#B08D46]" :
                      "bg-teal-500"
                    }`} />
                    <span className="text-xs font-bold text-slate-800">{activeTemplate.name} Preset</span>
                  </div>
                </div>

                {/* Action button to generate slides from the structure text */}
                <button
                  type="button"
                  onClick={handleStructureGeneration}
                  disabled={isAnalyzingStructure || !structureText.trim()}
                  className="w-full py-3 px-4 bg-gradient-to-r from-slate-900 via-indigo-950 to-indigo-900 text-white rounded-xl font-bold text-xs uppercase tracking-wider hover:shadow-md transition flex items-center justify-center gap-2.5 disabled:opacity-40"
                  id="btn-upload-structure-submit"
                >
                  {isAnalyzingStructure ? (
                    <>
                      <RefreshCw className="w-4 h-4 animate-spin text-indigo-300" />
                      <span>Mapping Custom Structure...</span>
                    </>
                  ) : (
                    <>
                      <Sparkles className="w-4 h-4 text-pink-300 animate-pulse" />
                      <span>Compile Structure to Slides</span>
                    </>
                  )}
                </button>
              </div>
            )}

            {rightSidebarTab === "customize" && (

              /* INDIVIDUAL SLIDE CUSTOMIZER TAB */
              <div className="space-y-4 text-left">
                {activeSlide ? (
                  <>
                    {/* Header info */}
                    <div>
                      <div className="flex items-center justify-between mb-1">
                        <span className="text-[10px] uppercase tracking-wider font-mono text-indigo-600 bg-indigo-50 px-2 py-0.5 rounded font-extrabold">
                          ACTIVE SLIDE {activeSlideIndex + 1}
                        </span>
                        <button 
                          onClick={() => deleteSlide(activeSlideIndex)}
                          className="text-[10px] font-bold text-red-500 hover:text-red-700 flex items-center gap-1"
                        >
                          <Trash2 className="w-3 h-3" /> Delete
                        </button>
                      </div>
                      
                      {/* Title customizer textbox */}
                      <label className="block text-[11px] font-bold text-slate-500 uppercase tracking-wider mt-3 mb-1">
                        Slide Title
                      </label>
                      <input
                        type="text"
                        value={activeSlide.title || ""}
                        onChange={(e) => updateActiveSlide({ title: e.target.value })}
                        className="w-full text-xs p-2.5 border border-slate-200 rounded-lg focus:ring-1 focus:ring-indigo-500 focus:outline-none font-medium text-slate-800"
                        placeholder="Slide Header Title"
                        id="customizer-slide-title"
                      />
                    </div>

                    {/* Category Label */}
                    <div>
                      <label className="block text-[11px] font-bold text-slate-500 uppercase tracking-wider mb-1">
                        Category Tag / Subtitle
                      </label>
                      <input
                        type="text"
                        value={activeSlide.subtitle || ""}
                        onChange={(e) => updateActiveSlide({ subtitle: e.target.value })}
                        className="w-full text-xs p-2.5 border border-slate-200 rounded-lg focus:ring-1 focus:ring-indigo-500 focus:outline-none font-mono text-slate-600"
                        placeholder="e.g. EXECUTIVE SUMMARY"
                        id="customizer-slide-tag"
                      />
                    </div>

                    {/* Change active slide layout */}
                    <div>
                      <label className="block text-[11px] font-bold text-slate-500 uppercase tracking-wider mb-1">
                        Container Layout Style
                      </label>
                      <select
                        value={activeSlide.layout}
                        onChange={(e) => updateActiveSlide({ layout: e.target.value as SlideLayout })}
                        className="w-full text-xs p-2.5 border border-slate-200 rounded-lg focus:ring-1 focus:ring-indigo-500 focus:outline-none focus:bg-white bg-slate-50 cursor-pointer font-semibold text-slate-700"
                        id="customizer-layout-selector"
                      >
                        {LAYOUT_PRESETS.map((preset) => (
                          <option key={preset.id} value={preset.id}>
                            {preset.name}
                          </option>
                        ))}
                      </select>
                      <p className="text-[10px] text-slate-400 mt-1 leading-relaxed">
                        Reflows existing text fields automatically into bento containers.
                      </p>
                    </div>

                    <hr className="border-slate-200 my-4" />

                    {/* DYNAMIC FIELD EDITOR SECTION (BASED ON LAYOUT) */}

                    {activeSlide.layout === "bullets" && (
                      <div className="space-y-3">
                        <label className="block text-[11px] font-bold text-slate-500 uppercase tracking-wider">
                          Bullet List Content (one per line)
                        </label>
                        <textarea
                          value={activeSlide.content?.join("\n") || ""}
                          onChange={(e) => updateActiveSlide({ content: e.target.value.split("\n") })}
                          className="w-full text-xs p-2.5 border border-slate-200 rounded-lg focus:ring-1 focus:ring-indigo-500 focus:outline-none font-sans min-h-[140px] leading-relaxed"
                          placeholder="Bullet point item 1&#10;Bullet point item 2&#10;Bullet point item 3"
                          id="customizer-bullets-textarea"
                        />
                      </div>
                    )}

                    {activeSlide.layout === "two-column" && (
                      <div className="space-y-3">
                        <div>
                          <label className="block text-[11px] font-bold text-slate-500 uppercase tracking-wider mb-1">
                            Column A Content (one per line)
                          </label>
                          <textarea
                            value={activeSlide.column1?.join("\n") || ""}
                            onChange={(e) => updateActiveSlide({ column1: e.target.value.split("\n") })}
                            className="w-full text-xs p-2 border border-slate-200 rounded-lg focus:ring-1 focus:ring-indigo-500 focus:outline-none min-h-[80px]"
                            placeholder="Column 1 item"
                            id="customizer-column-a-textarea"
                          />
                        </div>
                        <div>
                          <label className="block text-[11px] font-bold text-slate-500 uppercase tracking-wider mb-1">
                            Column B Content (one per line)
                          </label>
                          <textarea
                            value={activeSlide.column2?.join("\n") || ""}
                            onChange={(e) => updateActiveSlide({ column2: e.target.value.split("\n") })}
                            className="w-full text-xs p-2 border border-slate-200 rounded-lg focus:ring-1 focus:ring-indigo-500 focus:outline-none min-h-[80px]"
                            placeholder="Column 2 item"
                            id="customizer-column-b-textarea"
                          />
                        </div>
                      </div>
                    )}

                    {activeSlide.layout === "quote" && (
                      <div className="space-y-3">
                        <div>
                          <label className="block text-[11px] font-bold text-slate-500 uppercase tracking-wider mb-1">
                            Quotation Wording
                          </label>
                          <textarea
                            value={activeSlide.quote || ""}
                            onChange={(e) => updateActiveSlide({ quote: e.target.value })}
                            className="w-full text-xs p-2.5 border border-slate-200 rounded-lg focus:ring-1 focus:ring-indigo-500 focus:outline-none min-h-[90px] leading-relaxed italic"
                            placeholder="Enter quote message text"
                            id="customizer-quote-text"
                          />
                        </div>
                        <div>
                          <label className="block text-[11px] font-bold text-slate-500 uppercase tracking-wider mb-1">
                            Citation Author
                          </label>
                          <input
                            type="text"
                            value={activeSlide.quoteAuthor || ""}
                            onChange={(e) => updateActiveSlide({ quoteAuthor: e.target.value })}
                            className="w-full text-xs p-2 text-slate-800 border border-slate-200 rounded-lg focus:ring-1 focus:ring-indigo-500"
                            placeholder="e.g. Julian Mercer, CEO"
                            id="customizer-quote-author"
                          />
                        </div>
                      </div>
                    )}

                    {activeSlide.layout === "stat" && (
                      <div className="space-y-3">
                        <div>
                          <label className="block text-[11px] font-bold text-slate-500 uppercase tracking-wider mb-1">
                            Big Value/Statistic Number
                          </label>
                          <input
                            type="text"
                            value={activeSlide.statNumber || ""}
                            onChange={(e) => updateActiveSlide({ statNumber: e.target.value })}
                            className="w-full text-sm font-extrabold p-2 border border-slate-200 rounded-lg focus:ring-1 focus:ring-indigo-500 text-indigo-755 font-mono"
                            placeholder="e.g. 10x or 95%"
                            id="customizer-stat-value"
                          />
                        </div>
                        <div>
                          <label className="block text-[11px] font-bold text-slate-500 uppercase tracking-wider mb-1">
                            Statistic Explainer Description
                          </label>
                          <textarea
                            value={activeSlide.statLabel || ""}
                            onChange={(e) => updateActiveSlide({ statLabel: e.target.value })}
                            className="w-full text-xs p-2 border border-slate-200 rounded-lg focus:ring-1 focus:ring-indigo-500 min-h-[70px] leading-normal"
                            placeholder="Explanation details"
                            id="customizer-stat-label"
                          />
                        </div>
                      </div>
                    )}

                    {activeSlide.layout === "image-grid" && (
                      <div className="space-y-3">
                        <div>
                          <label className="block text-[11px] font-bold text-slate-500 uppercase tracking-wider mb-1">
                            Image Search Term (Keywords)
                          </label>
                          <input
                            type="text"
                            value={activeSlide.visualHint || ""}
                            onChange={(e) => updateActiveSlide({ visualHint: e.target.value })}
                            className="w-full text-xs p-2.5 border border-slate-200 rounded-lg focus:ring-1 focus:ring-indigo-500 font-mono text-teal-600"
                            placeholder="e.g., rocket launch space shuttle"
                            id="customizer-image-keyword"
                          />
                        </div>
                        <div>
                          <label className="block text-[11px] font-bold text-slate-500 uppercase tracking-wider mb-1">
                            Storytelling Description Paragraph
                          </label>
                          <textarea
                            value={activeSlide.content?.[0] || ""}
                            onChange={(e) => updateActiveSlide({ content: [e.target.value] })}
                            className="w-full text-xs p-2 border border-slate-200 rounded-lg focus:ring-1 focus:ring-indigo-500 min-h-[100px] leading-relaxed"
                            placeholder="Write slide descriptive paragraph"
                            id="customizer-image-bullets"
                          />
                        </div>
                      </div>
                    )}

                    {/* Unsplash Search Field and credit */}
                    <div>
                      <label className="block text-[11px] font-bold text-slate-500 uppercase tracking-wider mb-1">
                        Backdrop Keywords Accent
                      </label>
                      <input
                        type="text"
                        value={activeSlide.visualHint || ""}
                        onChange={(e) => updateActiveSlide({ visualHint: e.target.value })}
                        className="w-full text-xs p-2 border border-slate-200 rounded-lg focus:ring-1 focus:ring-indigo-500 font-mono"
                        placeholder="space launch concept"
                        title="Keywords used to resolve abstract slide backgrounds dynamically"
                        id="customizer-backdrop-keywords"
                      />
                    </div>
                        {/* CUSTOM BACKDROP / POWERPOINT DESIGN BACKGROUND SKINNING */}
                    <div className="pt-3 border-t border-slate-100 space-y-4">
                      <label className="block text-[11px] font-bold text-slate-500 uppercase tracking-wider">
                        Slide Background / PPTX Design Image
                      </label>

                      {/* Photo Search Tool & Presets */}
                      <div className="bg-slate-50 p-3 rounded-xl border border-slate-200 text-left space-y-2.5">
                        <div className="flex gap-1">
                          <span className="text-[10px] font-bold text-slate-500 uppercase tracking-widest text-indigo-600 block">
                            📸 Find & Apply Stock Photos
                          </span>
                        </div>
                        <p className="text-[10px] text-slate-400 leading-normal">
                          Search any keyword (e.g., &quot;wind turbine&quot;, &quot;blue tech pattern&quot;) to fetch beautiful stock photos.
                        </p>
                        <div className="flex flex-col gap-1.5">
                          <div className="flex gap-1.5">
                            <input
                              type="text"
                              value={unsplashSearchQuery}
                              onChange={(e) => setUnsplashSearchQuery(e.target.value)}
                              placeholder="e.g. luxury dark office"
                              className="flex-1 text-xs px-2.5 py-1.5 bg-white border border-slate-200 rounded-lg focus:outline-none focus:ring-1 focus:ring-indigo-500 font-mono"
                              id="input-photo-search-query-v2"
                            />
                            <button
                              onClick={() => {
                                const query = unsplashSearchQuery.trim() || "abstract minimalist";
                                const computedUrl = `https://images.unsplash.com/featured/1200x675/?${encodeURIComponent(query)}&sig=${Date.now()}`;
                                updateActiveSlide({
                                  backgroundImage: computedUrl,
                                  backgroundImageOpacity: 0.90
                                });
                              }}
                              className="bg-indigo-600 hover:bg-indigo-700 text-white text-[10px] font-bold px-3 py-1.5 rounded-lg border border-indigo-500 transition shadow-3xs"
                              id="btn-apply-searched-photo-v2"
                            >
                              Apply Active
                            </button>
                          </div>

                          <div className="grid grid-cols-2 gap-1.5 pt-0.5">
                            <button
                              onClick={() => {
                                const query = unsplashSearchQuery.trim() || "abstract minimalist";
                                const computedUrl = `https://images.unsplash.com/featured/1200x675/?${encodeURIComponent(query)}&sig=${Date.now()}`;
                                setPresentation({
                                  ...presentation,
                                  slides: presentation.slides.map(s => {
                                    if (s.layout === "title") {
                                      return { ...s, backgroundImage: computedUrl, backgroundImageOpacity: 0.90 };
                                    }
                                    return s;
                                  })
                                });
                                alert("Background photo successfully applied to all Cover (Title) Pages!");
                              }}
                              className="text-[9.5px] font-bold bg-indigo-50 text-indigo-700 hover:bg-indigo-100 border border-indigo-200 py-1 rounded-lg transition"
                              title="Set on all slides with Title/Cover layout"
                            >
                              ✨ Use on Covers
                            </button>
                            <button
                              onClick={() => {
                                if (bgTargetSlides.length === 0) {
                                  alert("Please make slide target page selections in the checklist below first!");
                                  return;
                                }
                                const query = unsplashSearchQuery.trim() || "abstract minimalist";
                                const computedUrl = `https://images.unsplash.com/featured/1200x675/?${encodeURIComponent(query)}&sig=${Date.now()}`;
                                setPresentation({
                                  ...presentation,
                                  slides: presentation.slides.map((s, idx) => {
                                    if (bgTargetSlides.includes(idx)) {
                                      return { ...s, backgroundImage: computedUrl, backgroundImageOpacity: 0.90 };
                                    }
                                    return s;
                                  })
                                });
                                alert(`Background photo applied on the ${bgTargetSlides.length} checked slides!`);
                              }}
                              className="text-[9.5px] font-bold bg-emerald-50 text-emerald-700 hover:bg-emerald-100 border border-emerald-205 py-1 rounded-lg transition"
                              title="Set on selected slides in checklist below"
                            >
                              ✅ Use Checked ({bgTargetSlides.length})
                            </button>
                          </div>
                        </div>

                        {/* Curated visual search preset shortcuts */}
                        <div className="space-y-1">
                          <span className="text-[9px] font-semibold text-slate-400 block font-mono uppercase">Quick Presets:</span>
                          <div className="flex flex-wrap gap-1">
                            {[
                              { label: "💼 Tech", query: "workspace minimalist tech desk" },
                              { label: "🌐 Network", query: "cyber circuit blue neural network" },
                              { label: "📈 Finance", query: "analytics graph trend city" },
                              { label: "🌌 Cosmic", query: "dark space starry deep nebula" },
                              { label: "🎨 Abstract", query: "pastel aesthetic brush texture" },
                              { label: "🌲 Forest", query: "foggy evergreen trees calm nature" },
                              { label: "🌅 Sunset", query: "peaceful warm sky beach sun" }
                            ].map((preset) => (
                              <button
                                key={preset.label}
                                onClick={() => {
                                  setUnsplashSearchQuery(preset.query);
                                  const computedUrl = `https://images.unsplash.com/featured/1200x675/?${encodeURIComponent(preset.query)}&sig=${Math.floor(Math.random() * 1000)}`;
                                  updateActiveSlide({
                                    backgroundImage: computedUrl,
                                    backgroundImageOpacity: 0.90
                                  });
                                }}
                                className="text-[9px] bg-white hover:bg-slate-100 text-slate-600 px-2 py-1 rounded border border-slate-200 transition font-mono"
                              >
                                {preset.label}
                              </button>
                            ))}
                          </div>
                        </div>
                      </div>

                      {/* DEVICE FILE UPLOAD SLOTS (2 SLOTS) */}
                      <div className="bg-slate-50 p-3 rounded-xl border border-slate-200 text-left space-y-3">
                        <span className="text-[10px] font-bold text-indigo-600 uppercase tracking-widest font-mono block">
                          💾 Device Upload Slots (2 Slots)
                        </span>
                        
                        <div className="grid grid-cols-2 gap-2">
                          {/* SLOT A */}
                          <div className="bg-white p-2 rounded-lg border border-slate-200 flex flex-col justify-between min-h-[140px] text-center relative shadow-3xs">
                            <span className="text-[9px] font-bold text-slate-400 font-mono tracking-wider absolute top-1 left-1 bg-slate-100 px-1.5 py-0.5 rounded">SLOT A</span>
                            {customBgA ? (
                              <div className="flex-1 flex flex-col justify-between pt-5 space-y-1.5">
                                <div className="w-full h-12 bg-slate-100 rounded border border-slate-250 overflow-hidden relative group">
                                  <img src={customBgA} className="w-full h-full object-cover" alt="Custom background A" />
                                  <button
                                    onClick={() => setCustomBgA(null)}
                                    className="absolute -top-1 -right-1 bg-red-500 hover:bg-red-650 text-white rounded-full p-0.5 w-4 h-4 flex items-center justify-center shadow transition-all text-[8px]"
                                    title="Delete background image A"
                                  >
                                    ✕
                                  </button>
                                </div>
                                <div className="space-y-1 pt-0.5 font-sans">
                                  <button
                                    onClick={() => {
                                      updateActiveSlide({
                                        backgroundImage: customBgA,
                                        backgroundImageOpacity: 0.95
                                      });
                                    }}
                                    className="w-full text-[7.5px] font-extrabold bg-indigo-50 text-indigo-700 border border-indigo-200 py-0.5 rounded-md hover:bg-indigo-100 transition leading-snug"
                                  >
                                    Use on Active
                                  </button>
                                  <button
                                    onClick={() => {
                                      setPresentation({
                                        ...presentation,
                                        slides: presentation.slides.map((s) => {
                                          if (s.layout === "title") {
                                            return { ...s, backgroundImage: customBgA, backgroundImageOpacity: 0.95 };
                                          }
                                          return s;
                                        })
                                      });
                                      alert("Applied Slot A image to all Cover Pages successfully!");
                                    }}
                                    className="w-full text-[7.5px] font-extrabold bg-purple-50 text-purple-700 border border-purple-200 py-0.5 rounded-md hover:bg-purple-100 transition leading-snug"
                                    title="Set Slot A image on all Cover (Title) slides"
                                  >
                                    Use on Covers
                                  </button>
                                  <button
                                    onClick={() => {
                                      if (bgTargetSlides.length === 0) {
                                        alert("Please select target slide pages in the checklist below first!");
                                        return;
                                      }
                                      setPresentation({
                                        ...presentation,
                                        slides: presentation.slides.map((s, idx) => {
                                          if (bgTargetSlides.includes(idx)) {
                                            return { ...s, backgroundImage: customBgA, backgroundImageOpacity: 0.95 };
                                          }
                                          return s;
                                        })
                                      });
                                      alert(`Set Slot A background on ${bgTargetSlides.length} checked slides!`);
                                    }}
                                    className="w-full text-[7.5px] font-extrabold bg-emerald-50 text-emerald-700 border border-emerald-200 py-0.5 rounded-md hover:bg-emerald-100 transition leading-snug"
                                    title="Set on checked slides below"
                                  >
                                    Use Checked ({bgTargetSlides.length})
                                  </button>
                                  
                                  <div className="pt-1.5 border-t border-slate-100 text-left">
                                    <p className="text-[7.5px] font-bold text-slate-400 uppercase font-mono mb-0.5">Paint Specific Slide:</p>
                                    <div className="flex flex-wrap gap-1 max-h-[44px] overflow-y-auto">
                                      {presentation.slides.map((s, sIdx) => {
                                        const isApplied = s.backgroundImage === customBgA;
                                        return (
                                          <button
                                            key={sIdx}
                                            onClick={() => {
                                              setPresentation({
                                                ...presentation,
                                                slides: presentation.slides.map((slideItem, idx) => {
                                                  if (idx === sIdx) {
                                                    return {
                                                      ...slideItem,
                                                      backgroundImage: isApplied ? undefined : customBgA,
                                                      backgroundImageOpacity: 0.95
                                                    };
                                                  }
                                                  return slideItem;
                                                })
                                              });
                                            }}
                                            className={`px-1 rounded text-[7.5px] font-bold font-mono border transition ${
                                              isApplied 
                                                ? "bg-indigo-600 border-indigo-750 text-white" 
                                                : "bg-slate-50 border-slate-200 text-slate-600 hover:bg-indigo-50 hover:text-indigo-600"
                                            }`}
                                            title={`Toggle Slot A background image on slide #${sIdx + 1}: ${s.title || 'Untitled'}`}
                                          >
                                            #{sIdx + 1}
                                          </button>
                                        );
                                      })}
                                    </div>
                                  </div>
                                </div>
                              </div>
                            ) : (
                              <div className="flex-1 flex flex-col items-center justify-center pt-5">
                                <input
                                  type="file"
                                  id="upload-slot-a"
                                  accept="image/*"
                                  className="hidden"
                                  onChange={(e) => {
                                    if (e.target.files && e.target.files[0]) {
                                      const reader = new FileReader();
                                      reader.onload = (ev) => {
                                        if (typeof ev.target?.result === "string") {
                                          setCustomBgA(ev.target.result);
                                        }
                                      };
                                      reader.readAsDataURL(e.target.files[0]);
                                    }
                                  }}
                                />
                                <button
                                  onClick={() => document.getElementById("upload-slot-a")?.click()}
                                  className="text-[9px] font-bold text-slate-500 bg-slate-50 hover:bg-slate-100 border border-dashed border-slate-300 rounded px-2.5 py-3 w-full flex flex-col items-center justify-center gap-1 transition"
                                >
                                  <UploadCloud className="w-3.5 h-3.5 text-slate-400 mx-auto" />
                                  <span>Upload Slot A</span>
                                </button>
                              </div>
                            )}
                          </div>

                          {/* SLOT B */}
                          <div className="bg-white p-2 rounded-lg border border-slate-200 flex flex-col justify-between min-h-[140px] text-center relative shadow-3xs">
                            <span className="text-[9px] font-bold text-slate-400 font-mono tracking-wider absolute top-1 left-1 bg-slate-100 px-1.5 py-0.5 rounded">SLOT B</span>
                            {customBgB ? (
                              <div className="flex-1 flex flex-col justify-between pt-5 space-y-1.5">
                                <div className="w-full h-12 bg-slate-100 rounded border border-slate-250 overflow-hidden relative group">
                                  <img src={customBgB} className="w-full h-full object-cover" alt="Custom background B" />
                                  <button
                                    onClick={() => setCustomBgB(null)}
                                    className="absolute -top-1 -right-1 bg-red-500 hover:bg-red-650 text-white rounded-full p-0.5 w-4 h-4 flex items-center justify-center shadow transition-all text-[8px]"
                                    title="Delete background image B"
                                  >
                                    ✕
                                  </button>
                                </div>
                                <div className="space-y-1 pt-0.5 font-sans">
                                  <button
                                    onClick={() => {
                                      updateActiveSlide({
                                        backgroundImage: customBgB,
                                        backgroundImageOpacity: 0.95
                                      });
                                    }}
                                    className="w-full text-[7.5px] font-extrabold bg-indigo-50 text-indigo-700 border border-indigo-200 py-0.5 rounded-md hover:bg-indigo-100 transition leading-snug"
                                  >
                                    Use on Active
                                  </button>
                                  <button
                                    onClick={() => {
                                      setPresentation({
                                        ...presentation,
                                        slides: presentation.slides.map((s) => {
                                          if (s.layout === "title") {
                                            return { ...s, backgroundImage: customBgB, backgroundImageOpacity: 0.95 };
                                          }
                                          return s;
                                        })
                                      });
                                      alert("Applied Slot B image to all Cover Pages successfully!");
                                    }}
                                    className="w-full text-[7.5px] font-extrabold bg-purple-50 text-purple-700 border border-purple-200 py-0.5 rounded-md hover:bg-purple-100 transition leading-snug"
                                    title="Set Slot B image on all Cover (Title) slides"
                                  >
                                    Use on Covers
                                  </button>
                                  <button
                                    onClick={() => {
                                      if (bgTargetSlides.length === 0) {
                                        alert("Please select target slide pages in the checklist below first!");
                                        return;
                                      }
                                      setPresentation({
                                        ...presentation,
                                        slides: presentation.slides.map((s, idx) => {
                                          if (bgTargetSlides.includes(idx)) {
                                            return { ...s, backgroundImage: customBgB, backgroundImageOpacity: 0.95 };
                                          }
                                          return s;
                                        })
                                      });
                                      alert(`Set Slot B background on ${bgTargetSlides.length} checked slides!`);
                                    }}
                                    className="w-full text-[7.5px] font-extrabold bg-emerald-50 text-emerald-700 border border-emerald-200 py-0.5 rounded-md hover:bg-emerald-100 transition leading-snug"
                                    title="Set on checked slides below"
                                  >
                                    Use Checked ({bgTargetSlides.length})
                                  </button>
                                  
                                  <div className="pt-1.5 border-t border-slate-100 text-left">
                                    <p className="text-[7.5px] font-bold text-slate-400 uppercase font-mono mb-0.5">Paint Specific Slide:</p>
                                    <div className="flex flex-wrap gap-1 max-h-[44px] overflow-y-auto">
                                      {presentation.slides.map((s, sIdx) => {
                                        const isApplied = s.backgroundImage === customBgB;
                                        return (
                                          <button
                                            key={sIdx}
                                            onClick={() => {
                                              setPresentation({
                                                ...presentation,
                                                slides: presentation.slides.map((slideItem, idx) => {
                                                  if (idx === sIdx) {
                                                    return {
                                                      ...slideItem,
                                                      backgroundImage: isApplied ? undefined : customBgB,
                                                      backgroundImageOpacity: 0.95
                                                    };
                                                  }
                                                  return slideItem;
                                                })
                                              });
                                            }}
                                            className={`px-1 rounded text-[7.5px] font-bold font-mono border transition ${
                                              isApplied 
                                                ? "bg-indigo-600 border-indigo-750 text-white" 
                                                : "bg-slate-50 border-slate-205 text-slate-600 hover:bg-indigo-50 hover:text-indigo-600"
                                            }`}
                                            title={`Toggle Slot B background image on slide #${sIdx + 1}: ${s.title || 'Untitled'}`}
                                          >
                                            #{sIdx + 1}
                                          </button>
                                        );
                                      })}
                                    </div>
                                  </div>
                                </div>
                              </div>
                            ) : (
                              <div className="flex-1 flex flex-col items-center justify-center pt-5">
                                <input
                                  type="file"
                                  id="upload-slot-b"
                                  accept="image/*"
                                  className="hidden"
                                  onChange={(e) => {
                                    if (e.target.files && e.target.files[0]) {
                                      const reader = new FileReader();
                                      reader.onload = (ev) => {
                                        if (typeof ev.target?.result === "string") {
                                          setCustomBgB(ev.target.result);
                                        }
                                      };
                                      reader.readAsDataURL(e.target.files[0]);
                                    }
                                  }}
                                />
                                <button
                                  onClick={() => document.getElementById("upload-slot-b")?.click()}
                                  className="text-[9px] font-bold text-slate-500 bg-slate-50 hover:bg-slate-100 border border-dashed border-slate-300 rounded px-2.5 py-3 w-full flex flex-col items-center justify-center gap-1 transition"
                                >
                                  <UploadCloud className="w-3.5 h-3.5 text-slate-400 mx-auto" />
                                  <span>Upload Slot B</span>
                                </button>
                              </div>
                            )}
                          </div>
                        </div>
                      </div>

                      {/* SLIDES CHECKLIST AREA (MULTI-PAGE TARGET SELECTION PAINTER) */}
                      <div className="bg-slate-50 p-3 rounded-xl border border-slate-200 text-left space-y-2.5">
                        <span className="text-[10px] font-bold text-indigo-600 uppercase tracking-widest font-mono block">
                          🎯 Check Slide Target Pages
                        </span>
                        <p className="text-[10px] text-slate-400">
                          Checkmark slide pages below, then click any background option&quot;s &quot;Use on Checked&quot; or &quot;Set on Checked&quot; to paint them instantly!
                        </p>

                        <div className="flex flex-wrap gap-1">
                          <button
                            onClick={() => {
                              const indices = presentation.slides
                                .map((_, i) => i)
                                .filter(i => i !== activeSlideIndex);
                              setBgTargetSlides(indices);
                            }}
                            className="text-[9px] font-bold bg-white border border-slate-200 rounded px-1.5 py-0.5 text-slate-600 hover:bg-slate-100 transition"
                          >
                            All Others
                          </button>
                          <button
                            onClick={() => {
                              const indices = presentation.slides
                                .map((_, i) => i)
                                .filter(i => presentation.slides[i].layout === "title");
                              setBgTargetSlides(indices);
                            }}
                            className="text-[9px] font-bold bg-indigo-50 border border-indigo-250 rounded px-1.5 py-0.5 text-indigo-700 hover:bg-indigo-100 transition"
                          >
                            Covers Only
                          </button>
                          <button
                            onClick={() => {
                              const indices = presentation.slides
                                .map((_, i) => i)
                                .filter(i => i !== activeSlideIndex && i > 0);
                              setBgTargetSlides(indices);
                            }}
                            className="text-[9px] font-bold bg-white border border-slate-200 rounded px-1.5 py-0.5 text-slate-600 hover:bg-slate-100 transition"
                          >
                            Content Only
                          </button>
                          <button
                            onClick={() => {
                              const indices = presentation.slides
                                .map((_, i) => i)
                                .filter(i => i !== activeSlideIndex && (i + 1) % 2 === 0);
                              setBgTargetSlides(indices);
                            }}
                            className="text-[9px] font-bold bg-white border border-slate-200 rounded px-1.5 py-0.5 text-slate-600 hover:bg-slate-100 transition"
                          >
                            Even Pages
                          </button>
                          <button
                            onClick={() => setBgTargetSlides([])}
                            className="text-[9px] font-bold bg-amber-50 border border-amber-200 rounded px-1.5 py-0.5 text-amber-700 hover:bg-amber-100 transition"
                          >
                            Reset Selection
                          </button>
                        </div>

                        {/* Checklist */}
                        <div className="max-h-24 overflow-y-auto border border-slate-200 bg-white rounded-lg p-1.5 space-y-1">
                          {presentation.slides.map((s, idx) => {
                            const isCurrent = idx === activeSlideIndex;
                            const isChecked = bgTargetSlides.includes(idx);
                            return (
                              <label
                                key={s.id || idx}
                                className={`flex items-center gap-1.5 py-0.5 px-1.5 rounded text-[10px] select-none text-left leading-tight ${
                                  isCurrent ? "bg-slate-100/70 text-slate-400 italic" : "hover:bg-slate-50 cursor-pointer text-slate-700 font-medium"
                                }`}
                              >
                                <input
                                  type="checkbox"
                                  disabled={isCurrent}
                                  checked={isCurrent ? false : isChecked}
                                  onChange={() => {
                                    if (isChecked) {
                                      setBgTargetSlides(bgTargetSlides.filter(i => i !== idx));
                                    } else {
                                      setBgTargetSlides([...bgTargetSlides, idx]);
                                    }
                                  }}
                                  className="rounded text-indigo-600 focus:ring-indigo-400 w-3 h-3 cursor-pointer disabled:opacity-50"
                                />
                                <span className="font-mono text-[9px] text-indigo-500 bg-indigo-50 px-1 rounded">#{idx + 1}</span>
                                <span className="truncate flex-1 font-bold">{s.title || "Untitled Slide"}</span>
                              </label>
                            );
                          })}
                        </div>
                      </div>

                      {/* EXTRACTED PPT LAYOUT IMAGES */}
                      {extractedPptImages.length > 0 && (
                        <div className="bg-slate-50 p-3 rounded-xl border border-slate-200 text-left space-y-2">
                          <p className="text-[10px] font-bold text-slate-500 uppercase tracking-widest flex items-center gap-1 font-mono">
                            <span className="w-1.5 h-1.5 rounded-full bg-orange-500 animate-pulse"></span>
                            PPT Template Slide Images
                          </p>
                          <div className="grid grid-cols-4 gap-1 max-h-32 overflow-y-auto p-1 bg-slate-150 rounded-lg border border-slate-200">
                            {extractedPptImages.map((imgBase64, idx) => (
                              <button
                                key={idx}
                                onClick={() => {
                                  updateActiveSlide({
                                    backgroundImage: imgBase64,
                                    backgroundImageOpacity: 0.95
                                  });
                                }}
                                className={`aspect-[16/9] w-full rounded border hover:border-indigo-505 overflow-hidden relative transition cursor-pointer ${
                                  activeSlide.backgroundImage === imgBase64 ? 'border-2 border-indigo-500 ring-1 ring-indigo-200' : 'border-slate-300'
                                }`}
                                title={`Click to set layout slide ${idx + 1} as active background`}
                              >
                                <img src={imgBase64} className="w-full h-full object-cover" alt="Extracted template slide" />
                                <span className="absolute bottom-0 right-0 bg-black/60 text-white text-[7px] px-1 font-mono">#{idx+1}</span>
                              </button>
                            ))}
                          </div>
                          
                          <button
                            onClick={() => {
                              if (bgTargetSlides.length === 0) {
                                alert("Please select slide pages in the checklist above first!");
                                return;
                              }
                              // Set currently selected background image (if any) or ask user
                              if (!activeSlide.backgroundImage) {
                                alert("Please click/choose one layout image to active slide first before painting layout onto targets.");
                                return;
                              }
                              setPresentation({
                                ...presentation,
                                slides: presentation.slides.map((s, idx) => {
                                  if (bgTargetSlides.includes(idx)) {
                                    return { ...s, backgroundImage: activeSlide.backgroundImage, backgroundImageOpacity: 0.95 };
                                  }
                                  return s;
                                })
                              });
                              alert(`Successfully painted layout design onto ${bgTargetSlides.length} slides!`);
                            }}
                            className="w-full text-[9px] font-bold text-slate-700 bg-white border border-slate-200 rounded py-1 hover:bg-slate-100 transition"
                          >
                            Paint Selected PPT Image onto Checked Slides
                          </button>
                        </div>
                      )}

                      {/* CURRENT BACKDROP STATE / FINE-TUNE */}
                      {activeSlide.backgroundImage ? (
                        <div className="bg-indigo-50/40 p-3 rounded-xl border border-indigo-100 space-y-3.5 text-left">
                          <div className="flex gap-2.5 items-center">
                            <div className="w-16 h-10 bg-slate-200 rounded-lg overflow-hidden border border-slate-300 relative shrink-0 shadow-3xs">
                              <img src={activeSlide.backgroundImage} className="w-full h-full object-cover" alt="Selected background" />
                            </div>
                            <div className="flex-1 min-w-0">
                              <p className="text-[9px] text-indigo-500 font-bold font-mono tracking-wider uppercase">Active Slide Backdrop</p>
                              <p className="text-[11px] font-bold text-slate-700 truncate" title={activeSlide.backgroundImage}>
                                {activeSlide.backgroundImage.startsWith("data:") ? "Extracted slide design (.pptx)" : "Stock Photo URL"}
                              </p>
                            </div>
                          </div>

                          <div className="space-y-1">
                            <span className="text-[10px] font-bold text-slate-500 uppercase tracking-widest block font-mono">Custom Image URL</span>
                            <input
                              type="text"
                              value={activeSlide.backgroundImage}
                              onChange={(e) => updateActiveSlide({ backgroundImage: e.target.value })}
                              placeholder="https://example.com/slide-bg.jpg"
                              className="w-full text-[10px] p-2 border border-slate-200 bg-white rounded-lg focus:outline-none focus:ring-1 focus:ring-indigo-500 font-mono truncate"
                            />
                          </div>

                          <div className="space-y-1">
                            <div className="flex justify-between text-[10px] font-bold text-slate-500 uppercase font-mono">
                              <span>Image Opacity</span>
                              <span>{Math.round((activeSlide.backgroundImageOpacity ?? 0.95) * 100)}%</span>
                            </div>
                            <input
                              type="range"
                              min="0"
                              max="1"
                              step="0.05"
                              value={activeSlide.backgroundImageOpacity ?? 0.95}
                              onChange={(e) => updateActiveSlide({ backgroundImageOpacity: parseFloat(e.target.value) })}
                              className="w-full h-1 bg-slate-200 rounded-lg appearance-none cursor-pointer accent-indigo-600"
                            />
                          </div>

                          <div className="flex gap-2">
                            <button
                              onClick={() => {
                                updateActiveSlide({ backgroundImage: undefined });
                              }}
                              className="flex-1 text-[10px] font-bold text-red-600 hover:text-red-700 bg-red-50 hover:bg-red-105 py-1.5 rounded-lg border border-red-200 transition text-center"
                              id="btn-remove-active-bg-v2"
                            >
                              Clear Image
                            </button>
                            <button
                              onClick={() => {
                                if (confirm("Apply this slide design background template to all slides in the entire deck?")) {
                                  setPresentation({
                                    ...presentation,
                                    slides: presentation.slides.map(s => ({
                                      ...s,
                                      backgroundImage: activeSlide.backgroundImage,
                                      backgroundImageOpacity: activeSlide.backgroundImageOpacity ?? 0.95
                                    }))
                                  });
                                }
                              }}
                              className="flex-1 text-[10px] font-bold text-indigo-600 hover:text-indigo-700 bg-indigo-50 hover:bg-indigo-105 py-1.5 rounded-lg border border-indigo-200 transition text-center"
                              id="btn-apply-bg-all-v2"
                            >
                              Apply to All
                            </button>
                          </div>
                        </div>
                      ) : (
                        <p className="text-[10px] text-slate-400 leading-normal italic bg-slate-50 p-2.5 rounded-lg border border-dashed border-slate-200 text-left">
                          Using default theme colors. Search a stock photo, upload to Slot A/B, or choose layout below!
                        </p>
                      )}
                    </div>
                  </>
                ) : (
                  <p className="text-xs text-slate-400 py-6 text-center">
                    Select a slide from deck outline to edit.
                  </p>
                )}
              </div>
            )}

          </div>

          {/* Quick Clear Local Storage Button */}
          <div className="p-3 border-t border-slate-100 bg-slate-50 flex items-center justify-between shrink-0">
            <span className="text-[10px] text-slate-400 font-mono">Offline-first saving</span>
            <button
              onClick={() => {
                if (confirm("Are you sure you want to reset this deck back to the default slides tutorial guide?")) {
                  localStorage.removeItem("ai_present_maker_data_v2");
                  setPresentation(INITIAL_PRESENTATION);
                  setActiveSlideIndex(0);
                }
              }}
              className="text-[9px] font-bold text-slate-500 hover:text-red-500 uppercase flex items-center gap-1 bg-white border border-slate-200 px-2 py-1 rounded shadow-3xs hover:border-red-200 transition"
              id="btn-workspace-reset"
            >
              Reset Draft
            </button>
          </div>

        </section>

      </div>
    </div>
  );
}
