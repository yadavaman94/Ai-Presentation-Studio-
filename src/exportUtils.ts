import pptxgen from "pptxgenjs";
import html2canvas from "html2canvas";
import jsPDF from "jspdf";
import { Presentation, TemplateStyle } from "./types";

/**
 * Downloads the current AI Presentation to a real PowerPoint (.pptx) file.
 * Formats slide shapes, texts, columns, quotes, and stats to match the selected theme styles.
 */
export const exportToPowerPoint = (presentation: Presentation, template: TemplateStyle) => {
  const pptx = new pptxgen();
  pptx.layout = "LAYOUT_16x9";
  
  pptx.title = presentation.title;
  pptx.subject = presentation.subtitle;
  pptx.author = "AI Presentation Slides Maker";

  // Map template colors to clean Hex codes for PowerPoint shapes & text.
  let bgHex = "F8FAFC"; // Light Slate fallback
  let textHex = "1E293B";
  let headingHex = "0F172A";
  let accentHex = "0D9488"; // Teal fallback
  let secondaryHex = "64748B";
  let isDark = false;

  if (template.id === "carbon") {
    bgHex = "0E0F11";
    textHex = "D4D4D8";
    headingHex = "10B981"; // Vibrant Emerald
    accentHex = "047857";
    secondaryHex = "71717A";
    isDark = true;
  } else if (template.id === "warm-editorial") {
    bgHex = "FAF7F0";
    textHex = "2C2621";
    headingHex = "C96D56"; // Terra Cotta
    accentHex = "8F7D6E";
    secondaryHex = "6B5E53";
    isDark = false;
  } else if (template.id === "creative-bold") {
    bgHex = "0A0518";
    textHex = "EBE9F5";
    headingHex = "EC4899"; // Cyber Pink
    accentHex = "6366F1"; // Neon Purple/Indigo
    secondaryHex = "9CA3AF";
    isDark = true;
  } else if (template.id === "forest-calm") {
    bgHex = "F3F6F2";
    textHex = "1B2F1F";
    headingHex = "1B2F1F"; // Forest Green Dark
    accentHex = "B08D46"; // Gold
    secondaryHex = "5E7261";
    isDark = false;
  } else if (template.id === "midnight-royal") {
    bgHex = "0E1527";
    textHex = "E2E8F0";
    headingHex = "E6C665"; // Royal Gold
    accentHex = "3B82F6"; // Slate Blue Accent
    secondaryHex = "64748B";
    isDark = true;
  }

  const slidesCount = presentation.slides.length;

  presentation.slides.forEach((slide, idx) => {
    const pptSlide = pptx.addSlide();
    
    // 1. Slide Background Solid Color
    pptSlide.background = { fill: bgHex };
    
    // 2. Top Aesthetic Bar (Theme Accent)
    pptSlide.addShape(pptx.ShapeType.rect, {
      x: 0,
      y: 0,
      w: "100%",
      h: 0.12,
      fill: { color: headingHex }
    });

    // 3. Footer indicator for branding & slide number
    pptSlide.addText(`${presentation.title}  |  Slide ${idx + 1} of ${slidesCount}`, {
      x: 0.8,
      y: 5.15,
      w: 6.0,
      h: 0.35,
      fontSize: 9,
      color: secondaryHex,
      fontFace: "Arial"
    });

    pptSlide.addText(`${idx + 1}`, {
      x: 8.8,
      y: 5.15,
      w: 1.0,
      h: 0.35,
      fontSize: 10,
      bold: true,
      color: headingHex,
      align: "right",
      fontFace: "Courier New"
    });

    // 4. Minor Slide Tracker (Category / Tag)
    if (slide.subtitle) {
      pptSlide.addText(slide.subtitle.toUpperCase(), {
        x: 0.8,
        y: 0.45,
        w: 8.4,
        h: 0.3,
        fontSize: 10,
        color: headingHex,
        bold: true,
        fontFace: template.id === "carbon" ? "Courier New" : "Arial"
      });
    }

    // 5. Layout Rendering Branch
    if (slide.layout === "title") {
      // Cover slide specific card decoration
      if (isDark) {
        pptSlide.addShape(pptx.ShapeType.rect, {
          x: 0.6,
          y: 1.5,
          w: 0.08,
          h: 2.5,
          fill: { color: headingHex }
        });
      }

      // Title Block
      pptSlide.addText(slide.title, {
        x: 0.9,
        y: 1.4,
        w: 8.2,
        h: 1.6,
        fontSize: 38,
        bold: true,
        color: headingHex,
        align: "left",
        fontFace: template.id === "warm-editorial" ? "Georgia" : "Arial"
      });

      // Divider Line
      pptSlide.addShape(pptx.ShapeType.rect, {
        x: 0.9,
        y: 3.1,
        w: 3.0,
        h: 0.03,
        fill: { color: secondaryHex }
      });

      // Subtitle text
      pptSlide.addText(slide.subtitle || presentation.subtitle, {
        x: 0.9,
        y: 3.25,
        w: 8.2,
        h: 0.8,
        fontSize: 18,
        italic: template.id === "warm-editorial",
        color: textHex,
        align: "left",
        fontFace: "Arial"
      });

    } else if (slide.layout === "bullets") {
      // Title
      pptSlide.addText(slide.title, {
        x: 0.8,
        y: 0.8,
        w: 8.4,
        h: 0.7,
        fontSize: 26,
        bold: true,
        color: headingHex,
        fontFace: template.id === "warm-editorial" ? "Georgia" : "Arial"
      });

      const bullets = slide.content || [];
      if (bullets.length > 0) {
        // Render bullet structures
        pptSlide.addText(
          bullets.map((b) => ({ text: `•  ${b}\n\n`, options: { fontFace: "Arial" } })),
          {
            x: 0.8,
            y: 1.7,
            w: 8.4,
            h: 3.2,
            fontSize: 15,
            color: textHex,
            fontFace: "Arial"
          }
        );
      } else {
        pptSlide.addText("Double-click slide on the workspace to add bullet points.", {
          x: 0.8,
          y: 2.0,
          w: 8.4,
          h: 1.0,
          fontSize: 14,
          italic: true,
          color: secondaryHex
        });
      }

    } else if (slide.layout === "two-column") {
      // Title
      pptSlide.addText(slide.title, {
        x: 0.8,
        y: 0.8,
        w: 8.4,
        h: 0.7,
        fontSize: 26,
        bold: true,
        color: headingHex,
        fontFace: template.id === "warm-editorial" ? "Georgia" : "Arial"
      });

      // Background shapes for columns
      pptSlide.addShape(pptx.ShapeType.roundRect, {
        x: 0.8,
        y: 1.6,
        w: 4.0,
        h: 3.2,
        fill: { color: isDark ? "FFFFFF" : "000000", alpha: 4 },
        line: { color: secondaryHex, width: 0.5 }
      });

      pptSlide.addShape(pptx.ShapeType.roundRect, {
        x: 5.2,
        y: 1.6,
        w: 4.0,
        h: 3.2,
        fill: { color: isDark ? "FFFFFF" : "000000", alpha: 4 },
        line: { color: secondaryHex, width: 0.5 }
      });

      // Left Column Items
      const col1 = slide.column1 || [];
      pptSlide.addText(
        col1.map((b) => ({ text: `▪  ${b}\n\n`, options: { fontFace: "Arial" } })),
        {
          x: 1.0,
          y: 1.8,
          w: 3.6,
          h: 2.8,
          fontSize: 13,
          color: textHex,
          fontFace: "Arial"
        }
      );

      // Right Column Items
      const col2 = slide.column2 || [];
      pptSlide.addText(
        col2.map((b) => ({ text: `▪  ${b}\n\n`, options: { fontFace: "Arial" } })),
        {
          x: 5.4,
          y: 1.8,
          w: 3.6,
          h: 2.8,
          fontSize: 13,
          color: textHex,
          fontFace: "Arial"
          
        }
      );

    } else if (slide.layout === "quote") {
      // Enveloping Rounded block
      pptSlide.addShape(pptx.ShapeType.roundRect, {
        x: 1.2,
        y: 1.3,
        w: 7.6,
        h: 3.2,
        fill: { color: isDark ? "1A2035" : "F1F5F9" },
        line: { color: headingHex, width: 1.5 }
      });

      // Double quotes quote text
      pptSlide.addText(`“${slide.quote || "Insert inspirational quotation."}”`, {
        x: 1.5,
        y: 1.6,
        w: 7.0,
        h: 1.8,
        fontSize: 20,
        italic: true,
        align: "center",
        color: textHex,
        fontFace: "Georgia"
      });

      // Author citation
      pptSlide.addText(`— ${slide.quoteAuthor || "Author Representative"}`, {
        x: 1.5,
        y: 3.6,
        w: 7.0,
        h: 0.5,
        fontSize: 13,
        bold: true,
        align: "center",
        color: headingHex,
        fontFace: "Arial"
      });

    } else if (slide.layout === "stat") {
      // Title
      pptSlide.addText(slide.title, {
        x: 0.8,
        y: 0.8,
        w: 8.4,
        h: 0.7,
        fontSize: 26,
        bold: true,
        color: headingHex,
        fontFace: template.id === "warm-editorial" ? "Georgia" : "Arial"
      });

      // Big massive statistcial number
      pptSlide.addText(slide.statNumber || "99%", {
        x: 0.8,
        y: 1.8,
        w: 4.0,
        h: 2.4,
        fontSize: 78,
        bold: true,
        color: headingHex,
        align: "center",
        fontFace: "Arial"
      });

      // Divider vertical line in the center
      pptSlide.addShape(pptx.ShapeType.rect, {
        x: 4.8,
        y: 1.8,
        w: 0.04,
        h: 2.4,
        fill: { color: headingHex }
      });

      // Descriptive sidebar
      pptSlide.addText(slide.statLabel || "Explanatory notes relating to the quantitative value generated.", {
        x: 5.1,
        y: 2.0,
        w: 4.1,
        h: 2.0,
        fontSize: 18,
        color: textHex,
        align: "left",
        fontFace: "Arial"
      });

    } else if (slide.layout === "image-grid") {
      // Title
      pptSlide.addText(slide.title, {
        x: 0.8,
        y: 0.8,
        w: 8.4,
        h: 0.7,
        fontSize: 26,
        bold: true,
        color: headingHex,
        fontFace: template.id === "warm-editorial" ? "Georgia" : "Arial"
      });

      // Descriptive paragraph block
      const bodyPara = slide.content && slide.content[0] ? slide.content[0] : "Visual narrative outline.";
      pptSlide.addText(bodyPara, {
        x: 0.8,
        y: 1.8,
        w: 4.2,
        h: 2.8,
        fontSize: 15,
        color: textHex,
        fontFace: "Arial"
      });

      // Interactive Placeholder Frame representing unsplash term
      pptSlide.addShape(pptx.ShapeType.roundRect, {
        x: 5.3,
        y: 1.6,
        w: 3.9,
        h: 3.0,
        fill: { color: headingHex, alpha: 12 },
        line: { color: headingHex, width: 1 }
      });

      pptSlide.addText(`PROMPT VISUAL FOCUS:\n"${slide.visualHint.toUpperCase()}"`, {
        x: 5.4,
        y: 2.6,
        w: 3.7,
        h: 1.0,
        fontSize: 11,
        bold: true,
        color: textHex,
        align: "center",
        fontFace: "Courier New"
      });
    }
  });

  // Save PPTX Download
  const cleanTitle = presentation.title.toLowerCase().replace(/[^a-z0-9]+/g, "_");
  pptx.writeFile({ fileName: `${cleanTitle || "presentation"}.pptx` });
};

/**
 * Downloads the presentation to a stunning PDF format by capturing individual slide canvases.
 * Scales pixels perfectly to maintain the high quality aspect coordinates.
 */
export const exportToPdf = async (
  slideIds: string[],
  presentationTitle: string,
  onProgress?: (progress: number) => void
) => {
  if (slideIds.length === 0) return;

  const landscapeWidth = 960;
  const landscapeHeight = 540;

  // Initialize jsPDF with customized 16:9 pixel scale matching presentation container coordinates.
  const pdf = new jsPDF({
    orientation: "landscape",
    unit: "px",
    format: [landscapeWidth, landscapeHeight]
  });

  for (let idx = 0; idx < slideIds.length; idx++) {
    const id = slideIds[idx];
    const element = document.getElementById(id);
    
    if (!element) {
      console.warn(`Could not locate element with DOM reference: ${id}`);
      continue;
    }

    // Set custom page addition from index 1 and up
    if (idx > 0) {
      pdf.addPage([landscapeWidth, landscapeHeight], "landscape");
    }

    // Notify user of progress ratio
    if (onProgress) {
      const percentage = Math.round((idx / slideIds.length) * 100);
      onProgress(percentage);
    }

    try {
      // Use html2canvas to paint the slide at 2x high resolution for optimal text/graphic rendering.
      const canvas = await html2canvas(element, {
        scale: 2, 
        useCORS: true,
        allowTaint: true,
        logging: false,
        backgroundColor: null
      });

      const imgData = canvas.toDataURL("image/png");
      pdf.addImage(imgData, "PNG", 0, 0, landscapeWidth, landscapeHeight);
    } catch (err) {
      console.error(`Failed capturing slide page index ${idx}:`, err);
    }
  }

  // Set final progress completed
  if (onProgress) {
    onProgress(100);
  }

  const cleanTitle = presentationTitle.toLowerCase().replace(/[^a-z0-9]+/g, "_");
  pdf.save(`${cleanTitle || "presentation"}.pdf`);
};
