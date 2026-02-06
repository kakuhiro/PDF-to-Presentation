import PptxGenJS from "pptxgenjs";
import { ProcessedSlide } from "../types";

/**
 * Crops a specific region from a base64 image string based on [ymin, xmin, ymax, xmax] (0-1000 scale)
 */
const cropImage = (base64Image: string, boundingBox: number[]): Promise<string> => {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => {
      const [ymin, xmin, ymax, xmax] = boundingBox;
      
      const originalWidth = img.width;
      const originalHeight = img.height;

      // Convert 0-1000 scale to pixel coordinates
      const x = (xmin / 1000) * originalWidth;
      const y = (ymin / 1000) * originalHeight;
      const w = ((xmax - xmin) / 1000) * originalWidth;
      const h = ((ymax - ymin) / 1000) * originalHeight;

      // Safety check for zero dimensions
      if (w <= 0 || h <= 0) {
          resolve(base64Image); // Fail safe: return original or empty
          return;
      }

      const canvas = document.createElement('canvas');
      canvas.width = w;
      canvas.height = h;
      const ctx = canvas.getContext('2d');
      if (!ctx) {
        reject(new Error("Could not get canvas context"));
        return;
      }

      // Draw the slice
      ctx.drawImage(img, x, y, w, h, 0, 0, w, h);
      
      resolve(canvas.toDataURL('image/png'));
    };
    img.onerror = (e) => reject(e);
    img.src = base64Image;
  });
};

export const generatePptx = async (processedSlides: ProcessedSlide[], outputFileName: string): Promise<void> => {
  const pres = new PptxGenJS();
  
  // Standard 16:9 Slide size in inches
  const SLIDE_W = 10;
  const SLIDE_H = 5.625;

  pres.layout = 'LAYOUT_16x9';
  pres.author = 'Gemini AI Converter';
  pres.title = 'Converted Presentation';

  for (const processedSlide of processedSlides) {
    if (!processedSlide.data) continue;
    
    const data = processedSlide.data;
    const slide = pres.addSlide();

    // 1. Background
    slide.background = { color: data.design.backgroundColor };

    // 2. Iterate through all positioned elements
    // Sort elements: Images first, then Text (to ensure text appears on top if overlapping)
    const sortedElements = [...data.elements].sort((a, b) => {
        if (a.type === 'image' && b.type === 'text') return -1;
        if (a.type === 'text' && b.type === 'image') return 1;
        return 0;
    });

    for (const el of sortedElements) {
        const [ymin, xmin, ymax, xmax] = el.boundingBox;

        // Convert 0-1000 coordinates to Inches
        const x = (xmin / 1000) * SLIDE_W;
        const y = (ymin / 1000) * SLIDE_H;
        const w = ((xmax - xmin) / 1000) * SLIDE_W;
        const h = ((ymax - ymin) / 1000) * SLIDE_H;

        if (el.type === 'image') {
            try {
                const croppedDataUrl = await cropImage(processedSlide.imageUrl, el.boundingBox);
                slide.addImage({
                    data: croppedDataUrl,
                    x: x,
                    y: y,
                    w: w,
                    h: h
                });
            } catch (e) {
                console.error("Failed to crop image element", e);
            }
        } else if (el.type === 'text' && el.content) {
            slide.addText(el.content, {
                x: x,
                y: y,
                w: w,
                h: h,
                fontSize: el.fontSize || 18,
                color: el.textColor?.replace('#', '') || '000000',
                bold: el.fontWeight === 'bold',
                align: el.align || 'left',
                valign: 'top', // Default to top alignment within the box
                wrap: true,    // Ensure text wraps within the bounding box
            });
        }
    }

    // Notes
    if (data.notes) {
      slide.addNotes(data.notes);
    }
  }

  // Generate Blob and trigger download manually to ensure extension control
  const blob = await pres.write({ outputType: 'blob' });
  
  // Create download link
  const url = URL.createObjectURL(blob as Blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = outputFileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
};
