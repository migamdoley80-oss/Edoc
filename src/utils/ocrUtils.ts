import Tesseract from 'tesseract.js';
import * as pdfjsLib from 'pdfjs-dist';

// Set up pdfjs worker (use a CDN since vite might not map the local worker well without extra config)
pdfjsLib.GlobalWorkerOptions.workerSrc = `https://cdnjs.cloudflare.com/ajax/libs/pdf.js/${pdfjsLib.version}/pdf.worker.min.mjs`;

export async function processOcr(file: File): Promise<string> {
  const isPdf = file.type === 'application/pdf';
  let extractedText = '';

  try {
    if (isPdf) {
      const arrayBuffer = await file.arrayBuffer();
      const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
      
      const numPages = pdf.numPages;
      const worker = await Tesseract.createWorker('eng');
      
      for (let i = 1; i <= numPages; i++) {
        const page = await pdf.getPage(i);
        const viewport = page.getViewport({ scale: 2.0 }); // Higher scale for better OCR
        
        const canvas = document.createElement('canvas');
        const context = canvas.getContext('2d');
        if (!context) continue;
        
        canvas.height = viewport.height;
        canvas.width = viewport.width;
        
        const renderContext = {
          canvasContext: context,
          viewport: viewport,
        } as any;
        
        await page.render(renderContext).promise;
        
        // Convert canvas data to OCR
        const { data: { text } } = await worker.recognize(canvas);
        extractedText += text + '\n\n';
      }
      
      await worker.terminate();
    } else if (file.type.startsWith('image/')) {
       // It's an image
       const worker = await Tesseract.createWorker('eng');
       const { data: { text } } = await worker.recognize(file);
       extractedText = text;
       await worker.terminate();
    }
  } catch (err) {
    console.error("OCR failed:", err);
  }

  return extractedText.trim();
}
