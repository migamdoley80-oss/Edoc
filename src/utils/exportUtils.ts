import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import pptxgen from 'pptxgenjs';
import { Document, Packer, Paragraph, TextRun, HeadingLevel, ImageRun, AlignmentType, PageOrientation, Header, Footer, PageNumber, Table, TableRow, TableCell, BorderStyle, WidthType } from 'docx';
import { saveAs } from 'file-saver';
import { jsPDF } from "jspdf";
import JSZip from 'jszip';

export interface StyleOptions {
  font: string;
  customFontName?: string;
  customFontBase64?: string;
  color: string;
  spacing: number;
  fontSize: number;
  alignment: 'left' | 'center' | 'right' | 'justify';
  pptBackgroundColor?: string;
  pptTitleColor?: string;
  pptContentColor?: string;
  excelHeaderColor?: string;
  excelHeaderFontColor?: string;
  excelBackgroundColor?: string;
  analysisIncludeCharts?: boolean;
  analysisIncludeStatisticalSummary?: boolean;
  imageAlignment?: 'left' | 'center' | 'right' | 'justify';
  imageWidth?: string;
  imageHeight?: string;
  imageCaption?: string;
  imageBorderColor?: string;
  imageBorderWidth?: number;
  imageBorderStyle?: 'solid' | 'dashed' | 'dotted' | 'none';
  pageSize?: 'A3' | 'A4' | 'Letter' | 'Legal';
  orientation?: 'portrait' | 'landscape';
  pptLayout?: 'LAYOUT_16x9' | 'LAYOUT_16x10' | 'LAYOUT_4x3' | 'LAYOUT_WIDE';
  pptTransition?: 'none' | 'fade' | 'wipe' | 'push' | 'cover' | 'uncover' | 'zoom' | 'split';
  wordIncludeHeader?: boolean;
  wordIncludeFooter?: boolean;
  wordIncludePageNumbers?: boolean;
}

export const defaultStyle: StyleOptions = {
  font: 'Helvetica',
  color: '#0F172A',
  spacing: 1.5,
  fontSize: 12,
  alignment: 'left',
  analysisIncludeCharts: true,
  analysisIncludeStatisticalSummary: true,
  pptBackgroundColor: '#FFFFFF',
  pptTitleColor: '#0F172A',
  pptContentColor: '#666666',
  pageSize: 'A4',
  orientation: 'portrait',
  pptLayout: 'LAYOUT_16x9',
  pptTransition: 'none',
  excelBackgroundColor: '#FFFFFF',
  excelHeaderColor: '#F3F4F6',
  excelHeaderFontColor: '#111827',
  wordIncludeHeader: false,
  wordIncludeFooter: false,
  wordIncludePageNumbers: true
};

export const exportHistoryPdf = (history: any[]) => {
  if (history.length === 0) return;
  const doc = new jsPDF();
  let y = 20;
  doc.setFontSize(16);
  doc.text("Generation History", 20, y);
  y += 10;
  
  doc.setFontSize(10);
  history.forEach((item, index) => {
    if (y > 270) {
      doc.addPage();
      y = 20;
    }
    const date = new Date(item.timestamp).toLocaleString();
    doc.setFont("helvetica", "bold");
    doc.text(`${index + 1}. ${item.type.toUpperCase()} - ${date}`, 20, y);
    y += 5;
    doc.setFont("helvetica", "normal");
    doc.text(`Template: ${item.template || 'standard'} | Font: ${item.styleOptions?.font || 'default'}`, 20, y);
    y += 5;
    const snippet = item.data.substring(0, 100).replace(/\n/g, ' ') + '...';
    const lines = doc.splitTextToSize(`Data: ${snippet}`, 170);
    doc.text(lines, 20, y);
    y += lines.length * 5 + 5;
  });
  
  doc.save('Edoc_History.pdf');
};

export const exportHistoryHtml = (history: any[]) => {
  if (history.length === 0) return;
  const htmlContent = `
    <!DOCTYPE html>
    <html lang="en">
    <head>
      <meta charset="UTF-8">
      <meta name="viewport" content="width=device-width, initial-scale=1.0">
      <title>Generation History</title>
      <style>
        body { font-family: system-ui, -apple-system, sans-serif; line-height: 1.5; color: #333; max-width: 64rem; margin: 0 auto; padding: 2rem; }
        h1 { border-bottom: 2px solid #e2e8f0; padding-bottom: 0.5rem; }
        .history-item { margin-bottom: 2rem; padding: 1.5rem; border: 1px solid #e2e8f0; border-radius: 0.5rem; background: #f8fafc; }
        .history-header { font-weight: bold; font-size: 1.125rem; margin-bottom: 0.5rem; color: #1e293b; }
        .history-meta { font-size: 0.875rem; color: #64748b; margin-bottom: 1rem; }
        .history-data { white-space: pre-wrap; font-family: monospace; font-size: 0.875rem; background: #fff; padding: 1rem; border: 1px solid #e2e8f0; border-radius: 0.25rem; overflow-x: auto; }
      </style>
    </head>
    <body>
      <h1>Generation History</h1>
      ${history.map((item, index) => `
        <div class="history-item">
          <div class="history-header">${index + 1}. ${item.type.toUpperCase()} - ${new Date(item.timestamp).toLocaleString()}</div>
          <div class="history-meta">
            Template: ${item.template || 'standard'} | Font: ${item.styleOptions?.font || 'default'} | Version: ${item.version}
          </div>
          <div class="history-data">${item.data.replace(/</g, '&lt;').replace(/>/g, '&gt;')}</div>
        </div>
      `).join('')}
    </body>
    </html>
  `;
  const blob = new Blob([htmlContent], { type: 'text/html;charset=utf-8' });
  saveAs(blob, 'Edoc_History.html');
};

function sanitizeBase64(base64String: string): string {
  if (!base64String) return '';
  let prefix = '';
  let data = base64String;
  if (base64String.includes(',')) {
    const parts = base64String.split(',');
    prefix = parts[0] + ',';
    data = parts[1];
  }
  data = data.replace(/[^A-Za-z0-9\+\/\=]/g, '');
  while (data.length % 4 !== 0) {
    data += '=';
  }
  return prefix + data;
}

function base64ToUint8Array(base64: string) {
  const sanitized = sanitizeBase64(base64);
  const base64Data = sanitized.includes(',') ? sanitized.split(',')[1] : sanitized;
  const binaryString = window.atob(base64Data);
  const len = binaryString.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
      bytes[i] = binaryString.charCodeAt(i);
  }
  return bytes;
}

export async function createExcelBlob(payload: {data: any[], analysis?: string} | any[], style: StyleOptions = defaultStyle): Promise<Blob> {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('Data');

  let data = Array.isArray(payload) ? payload : (payload.data || []);
  const analysis = !Array.isArray(payload) ? payload.analysis : undefined;

  // If data is an object (e.g. { "Sheet1": [...] }), extract the first array
  if (data && !Array.isArray(data) && typeof data === 'object') {
    const firstKey = Object.keys(data)[0];
    if (firstKey && Array.isArray(data[firstKey])) {
      data = data[firstKey];
    } else {
      data = [];
    }
  }

  if (data && Array.isArray(data) && data.length > 0) {
    // Check if data is an array of arrays
    const isArrayOfArrays = Array.isArray(data[0]);
    
    if (isArrayOfArrays) {
      // First row is headers
      const headers = data[0];
      worksheet.columns = headers.map((header: any, index: number) => ({
        header: String(header),
        key: `col_${index}`,
        width: Math.max(String(header).length + 5, 15)
      }));
      
      // Add rows (skip header row)
      const rows = data.slice(1).map(row => {
        const rowData: any = {};
        row.forEach((cell: any, index: number) => {
          rowData[`col_${index}`] = cell;
        });
        return rowData;
      });
      worksheet.addRows(rows);
    } else {
      // Extract headers from object keys
      const headers = Object.keys(data[0]);
      worksheet.columns = headers.map(header => ({
        header,
        key: header,
        width: Math.max(header.length + 5, 15)
      }));
      // Add rows
      worksheet.addRows(data);
    }

    // Style headers
    const headerRow = worksheet.getRow(1);
    const headerBgColor = (style.excelHeaderColor || '#F3F4F6').replace('#', '');
    const headerFontColor = (style.excelHeaderFontColor || '#111827').replace('#', '');
    
    headerRow.eachCell((cell) => {
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: `FF${headerBgColor}` }
      };
      cell.font = {
        name: style.customFontName || style.font || 'Arial',
        color: { argb: `FF${headerFontColor}` },
        bold: true,
        size: style.fontSize || 12
      };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
      cell.border = {
        top: { style: 'thin' },
        left: { style: 'thin' },
        bottom: { style: 'thin' },
        right: { style: 'thin' }
      };
    });

    // Style data rows
    const dataBgColor = (style.excelBackgroundColor || '#FFFFFF').replace('#', '');
    const dataFontColor = (style.color || '#000000').replace('#', '');
    
    const alignMap: Record<string, 'left' | 'center' | 'right' | 'justify'> = {
      'left': 'left', 'center': 'center', 'right': 'right', 'justify': 'justify'
    };

    worksheet.eachRow((row, rowNumber) => {
      if (rowNumber > 1) {
        row.eachCell((cell) => {
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: `FF${dataBgColor}` }
          };
          cell.font = {
            name: style.customFontName || style.font || 'Arial',
            color: { argb: `FF${dataFontColor}` },
            size: style.fontSize || 12
          };
          cell.alignment = { 
            vertical: 'middle', 
            horizontal: alignMap[style.alignment] || 'left',
            wrapText: true
          };
          cell.border = {
            top: { style: 'thin', color: { argb: 'FFE5E7EB' } },
            left: { style: 'thin', color: { argb: 'FFE5E7EB' } },
            bottom: { style: 'thin', color: { argb: 'FFE5E7EB' } },
            right: { style: 'thin', color: { argb: 'FFE5E7EB' } }
          };
        });
      }
    });
  }

  if (analysis) {
    const analysisSheet = workbook.addWorksheet('Data Analysis');
    analysisSheet.columns = [{ header: 'Analysis Report', key: 'report', width: 100 }];
    
    const headerRow = analysisSheet.getRow(1);
    headerRow.font = { bold: true, size: 14, name: style.customFontName || style.font || 'Arial' };
    headerRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF4F46E5' } };
    headerRow.getCell(1).font = { color: { argb: 'FFFFFFFF' }, bold: true, size: 14 };
    
    const lines = analysis.split('\n');
    lines.forEach(line => {
      analysisSheet.addRow([line]);
    });
    
    analysisSheet.eachRow((row, rowNumber) => {
      if (rowNumber > 1) {
        row.getCell(1).alignment = { wrapText: true, vertical: 'top' };
        row.getCell(1).font = { size: 12, name: style.customFontName || style.font || 'Arial' };
      }
    });
  }

  const buffer = await workbook.xlsx.writeBuffer();
  return new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

export async function createPptBlob(slidesData: { title: string, content: string[], imageGrid?: { columns: number, rows: number, widthCm: number, heightCm: number }, generatedImageUrl?: string }[], imageUrl?: string | null, template?: string, style: StyleOptions = defaultStyle): Promise<Blob> {
  const pres = new pptxgen();
  pres.layout = style.pptLayout || 'LAYOUT_16x9';
  const titleColor = (style.pptTitleColor || style.color).replace('#', '');
  const contentColor = (style.pptContentColor || '666666').replace('#', '');
  const bgColor = (style.pptBackgroundColor || 'FFFFFF').replace('#', '');
  
  const alignMap: Record<string, 'left' | 'center' | 'right'> = {
    'left': 'left', 'center': 'center', 'right': 'right', 'justify': 'left'
  };
  
  for (let index = 0; index < slidesData.length; index++) {
    const slideData = slidesData[index];
    const slide = pres.addSlide();
    slide.background = { color: bgColor };
    
    if (slideData.title) {
      slide.addText(slideData.title, { 
        x: 0.5, y: 0.5, w: '90%', h: 1, 
        fontSize: style.fontSize + 12, 
        bold: true, color: titleColor, fontFace: style.customFontName || style.font,
        align: alignMap[style.alignment]
      });
    }
    
    if (slideData.imageGrid && imageUrl) {
      try {
        const { columns, rows, widthCm, heightCm } = slideData.imageGrid;
        
        // Pptxgen works in inches
        const widthInch = widthCm / 2.54;
        const heightInch = heightCm / 2.54;
        
        const widthPx = widthCm * 37.8;
        const heightPx = heightCm * 37.8;
        
        const croppedImageUrl = await cropImageToAspectRatio(imageUrl, widthPx, heightPx);
        const cleanImageUrl = sanitizeBase64(croppedImageUrl);
        
        const startX = 0.5;
        const startY = slideData.title ? 1.5 : 0.5;
        const gap = 0.1; // inches
        
        let currentSlide = slide;
        const maxSlideHeightId = style.pptLayout === 'LAYOUT_4x3' ? 7.5 : 5.625;
        let yOffset = 0;
        let currentRowInSlide = 0;

        for (let r = 0; r < rows; r++) {
          const thisRowHeight = startY + (currentRowInSlide * (heightInch + gap)) + heightInch;
          if (thisRowHeight > maxSlideHeightId && currentRowInSlide > 0) {
            currentSlide = pres.addSlide();
            currentSlide.background = { color: bgColor };
            currentRowInSlide = 0;
          }

          for (let c = 0; c < columns; c++) {
            currentSlide.addImage({
              data: cleanImageUrl,
              x: startX + c * (widthInch + gap),
              y: startY + currentRowInSlide * (heightInch + gap),
              w: widthInch,
              h: heightInch
            });
          }
          currentRowInSlide++;
        }
      } catch (e) {
        console.error("Failed to add image grid to PPT", e);
      }
    } else if (slideData.content && slideData.content.length > 0) {
      const bulletOptions = { bullet: true, fontFace: style.customFontName || style.font, color: contentColor };
      
      if (slideData.generatedImageUrl) {
        const cleanImageUrl = sanitizeBase64(slideData.generatedImageUrl);
        slide.addImage({ 
          data: cleanImageUrl, 
          x: 0.5, 
          y: 1.5, 
          w: 4, 
          h: 3.5,
          sizing: { type: 'contain', w: 4, h: 3.5 }
        });
        const bulletPoints = slideData.content.map(text => ({ text, options: bulletOptions }));
        slide.addText(bulletPoints, { 
          x: 5.0, y: 1.5, w: 4.5, h: 3.5, 
          fontSize: style.fontSize, color: contentColor, valign: 'top', 
          lineSpacing: style.spacing * 15,
          align: alignMap[style.alignment]
        });
      } else if (index === 0 && imageUrl) {
        const cleanImageUrl = sanitizeBase64(imageUrl);
        slide.addImage({ 
          data: cleanImageUrl, 
          x: 0.5, 
          y: 1.5, 
          w: 4, 
          h: 3.5,
          sizing: { type: 'contain', w: 4, h: 3.5 }
        });
        const bulletPoints = slideData.content.map(text => ({ text, options: bulletOptions }));
        slide.addText(bulletPoints, { 
          x: 5.0, y: 1.5, w: 4.5, h: 3.5, 
          fontSize: style.fontSize, color: contentColor, valign: 'top', 
          lineSpacing: style.spacing * 15,
          align: alignMap[style.alignment]
        });
      } else {
        const bulletPoints = slideData.content.map(text => ({ text, options: bulletOptions }));
        slide.addText(bulletPoints, { 
          x: 0.5, y: 1.5, w: '90%', h: '70%', 
          fontSize: style.fontSize, color: contentColor, valign: 'top', 
          lineSpacing: style.spacing * 15,
          align: alignMap[style.alignment]
        });
      }
    } else if (slideData.generatedImageUrl) {
       // Just an image layer, no content or anything else.
       const cleanImageUrl = sanitizeBase64(slideData.generatedImageUrl);
       slide.addImage({ 
          data: cleanImageUrl, 
          x: 0.5, 
          y: 1.5, 
          w: 8.5, 
          h: 3.5,
          sizing: { type: 'contain', w: 8.5, h: 3.5 }
       });
    }
  }
  return pres.write({ outputType: 'blob' }) as Promise<Blob>;
}

const cropImageToAspectRatio = (dataUrl: string, targetWidth: number, targetHeight: number): Promise<string> => {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => {
      const canvas = document.createElement('canvas');
      const ctx = canvas.getContext('2d');
      if (!ctx) {
        resolve(dataUrl);
        return;
      }

      const targetRatio = targetWidth / targetHeight;
      const sourceRatio = img.width / img.height;

      let sourceX = 0;
      let sourceY = 0;
      let sourceWidth = img.width;
      let sourceHeight = img.height;

      if (sourceRatio > targetRatio) {
        // Source is wider, crop horizontally
        sourceWidth = img.height * targetRatio;
        sourceX = (img.width - sourceWidth) / 2;
      } else {
        // Source is taller, crop vertically
        sourceHeight = img.width / targetRatio;
        sourceY = (img.height - sourceHeight) / 2;
      }

      // Set canvas to a reasonable high resolution for printing
      const scale = Math.max(1, 1000 / Math.max(targetWidth, targetHeight));
      canvas.width = targetWidth * scale;
      canvas.height = targetHeight * scale;

      ctx.drawImage(
        img,
        sourceX, sourceY, sourceWidth, sourceHeight,
        0, 0, canvas.width, canvas.height
      );

      resolve(canvas.toDataURL('image/jpeg', 0.95));
    };
    img.onerror = () => resolve(dataUrl);
    img.src = dataUrl;
  });
};

export async function createWordBlob(sections: { title: string, paragraphs: string[], table?: { headers: string[], rows: string[][] }, imageGrid?: { columns: number, rows: number, widthCm: number, heightCm: number } }[], imageUrl?: string | null, template?: string, style: StyleOptions = defaultStyle): Promise<Blob> {
  const docChildren: any[] = [];
  
  const alignMap: Record<string, any> = {
    'left': AlignmentType.LEFT,
    'center': AlignmentType.CENTER,
    'right': AlignmentType.RIGHT,
    'justify': AlignmentType.JUSTIFIED
  };

  const imageAlignMap: Record<string, any> = {
    'left': AlignmentType.LEFT,
    'center': AlignmentType.CENTER,
    'right': AlignmentType.RIGHT,
    'justify': AlignmentType.JUSTIFIED
  };

  const hasImageGrid = sections.some(s => s.imageGrid);

  if (imageUrl && !hasImageGrid) {
    try {
      // Get actual image dimensions to maintain aspect ratio
      const getImgDimensions = (dataUrl: string): Promise<{width: number, height: number}> => {
        return new Promise((resolve) => {
          const img = new Image();
          img.onload = () => resolve({ width: img.width, height: img.height });
          img.onerror = () => resolve({ width: 800, height: 600 });
          img.src = dataUrl;
        });
      };
      
      const dims = await getImgDimensions(imageUrl);
      const maxWidth = 600; // Standard Word page width minus margins
      
      let w = dims.width;
      let h = dims.height;
      
      // Scale down if it exceeds max width
      if (w > maxWidth) {
        const ratio = maxWidth / w;
        w = maxWidth;
        h = h * ratio;
      }

      if (style.imageWidth) {
        if (style.imageWidth.includes('%')) {
          w = (parseInt(style.imageWidth) / 100) * maxWidth;
        } else {
          w = parseInt(style.imageWidth) || w;
        }
      }
      if (style.imageHeight) {
        if (style.imageHeight === 'auto') {
          h = w * (dims.height / dims.width);
        } else if (style.imageHeight.includes('%')) {
          h = (parseInt(style.imageHeight) / 100) * 800;
        } else {
          h = parseInt(style.imageHeight) || h;
        }
      }

      let borders: any = undefined;
      if (style.imageBorderStyle && style.imageBorderStyle !== 'none') {
        const borderStyleMap: any = {
          'solid': 'single',
          'dashed': 'dashed',
          'dotted': 'dotted'
        };
        const bStyle = borderStyleMap[style.imageBorderStyle] || 'single';
        const bColor = (style.imageBorderColor || '#000000').replace('#', '');
        const bSize = Math.max(1, (style.imageBorderWidth || 1) * 4);
        borders = {
          top: { style: bStyle, size: bSize, color: bColor },
          bottom: { style: bStyle, size: bSize, color: bColor },
          left: { style: bStyle, size: bSize, color: bColor },
          right: { style: bStyle, size: bSize, color: bColor },
        };
      }

      docChildren.push(new Paragraph({
        children: [
          new ImageRun({
            data: base64ToUint8Array(imageUrl),
            transformation: { width: w, height: h }
          } as any)
        ],
        spacing: { after: 100 },
        alignment: imageAlignMap[style.imageAlignment || 'center'],
        border: borders
      }));

      const captionText = style.imageCaption || "Generated Image";
      docChildren.push(new Paragraph({
        children: [new TextRun({ text: captionText, italics: true, size: Math.max(16, style.fontSize * 2 - 4), color: '666666' })],
        alignment: imageAlignMap[style.imageAlignment || 'center'],
        spacing: { after: 400 }
      }));
    } catch (e) { console.error("Failed to add image to Word", e); }
  }

  for (const section of sections) {
    if (section.title) {
      docChildren.push(new Paragraph({ 
        children: [new TextRun({ text: section.title, font: style.customFontName || style.font, color: style.color.replace('#', ''), size: (style.fontSize + 10) * 2, bold: true })],
        heading: HeadingLevel.HEADING_1, 
        spacing: { before: 400, after: 200 * style.spacing },
        alignment: alignMap[style.alignment]
      }));
    }
    (section.paragraphs || []).forEach(para => {
      if (para.trim()) {
        docChildren.push(new Paragraph({ 
          children: [new TextRun({ text: para, font: style.customFontName || style.font, size: style.fontSize * 2 })], 
          spacing: { after: 200 * style.spacing, line: 240 * style.spacing },
          alignment: alignMap[style.alignment]
        }));
      }
    });

    if (section.table && section.table.headers && section.table.rows) {
      const tableRows = [
        new TableRow({
          children: section.table.headers.map(header => new TableCell({
            children: [new Paragraph({ children: [new TextRun({ text: header, bold: true, font: style.customFontName || style.font, size: style.fontSize * 2 })] })],
            shading: { fill: "F3F4F6" },
            margins: { top: 100, bottom: 100, left: 100, right: 100 }
          }))
        }),
        ...section.table.rows.map(row => new TableRow({
          children: row.map(cell => new TableCell({
            children: [new Paragraph({ children: [new TextRun({ text: cell, font: style.customFontName || style.font, size: style.fontSize * 2 })] })],
            margins: { top: 100, bottom: 100, left: 100, right: 100 }
          }))
        }))
      ];

      docChildren.push(new Table({
        rows: tableRows,
        width: { size: 100, type: WidthType.PERCENTAGE },
        borders: {
          top: { style: BorderStyle.SINGLE, size: 1, color: "E5E7EB" },
          bottom: { style: BorderStyle.SINGLE, size: 1, color: "E5E7EB" },
          left: { style: BorderStyle.SINGLE, size: 1, color: "E5E7EB" },
          right: { style: BorderStyle.SINGLE, size: 1, color: "E5E7EB" },
          insideHorizontal: { style: BorderStyle.SINGLE, size: 1, color: "E5E7EB" },
          insideVertical: { style: BorderStyle.SINGLE, size: 1, color: "E5E7EB" }
        }
      }));
      
      docChildren.push(new Paragraph({ spacing: { after: 400 } })); // Add spacing after table
    }

    if (section.imageGrid && imageUrl) {
      try {
        const { columns, rows, widthCm, heightCm } = section.imageGrid;
        const widthPx = widthCm * 37.8; // approx cm to px
        const heightPx = heightCm * 37.8;
        
        const croppedImageUrl = await cropImageToAspectRatio(imageUrl, widthPx, heightPx);
        
        const gridRows = [];
        for (let r = 0; r < rows; r++) {
          const cells = [];
          for (let c = 0; c < columns; c++) {
            cells.push(new TableCell({
              children: [
                new Paragraph({
                  children: [
                    new ImageRun({
                      data: base64ToUint8Array(croppedImageUrl),
                      transformation: { width: widthPx, height: heightPx }
                    } as any)
                  ],
                  alignment: AlignmentType.CENTER
                })
              ],
              margins: { top: 0, bottom: 0, left: 0, right: 0 }
            }));
          }
          gridRows.push(new TableRow({ children: cells }));
        }

        docChildren.push(new Table({
          rows: gridRows,
          width: { size: 100, type: WidthType.PERCENTAGE },
          borders: {
            top: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
            bottom: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
            left: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
            right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
            insideHorizontal: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
            insideVertical: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" }
          }
        }));
        docChildren.push(new Paragraph({ spacing: { after: 400 } }));
      } catch (e) { console.error("Failed to add image grid to Word", e); }
    }
  }
  const doc = new Document({ 
    fonts: style.customFontName && style.customFontBase64 ? [
      {
        name: style.customFontName,
        data: base64ToUint8Array(style.customFontBase64) as any,
      }
    ] : undefined,
    styles: {
      default: {
        document: {
          run: {
            font: style.customFontName || style.font,
          }
        }
      }
    },
    sections: [{ 
      properties: {
        page: {
          size: {
            orientation: style.orientation === 'landscape' ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT
          },
          margin: hasImageGrid ? {
            top: 200,
            right: 200,
            bottom: 200,
            left: 200,
          } : undefined
        }
      }, 
      headers: {
        default: style.wordIncludeHeader ? new Header({
          children: [
            new Paragraph({
              children: [new TextRun({ text: "Generated Document", color: "888888" })],
              alignment: AlignmentType.RIGHT
            })
          ]
        }) : undefined
      },
      footers: {
        default: (style.wordIncludeFooter || style.wordIncludePageNumbers) ? new Footer({
          children: [
            new Paragraph({
              children: [
                ...(style.wordIncludeFooter ? [new TextRun({ text: "Confidential & Proprietary", color: "888888" })] : []),
                ...(style.wordIncludeFooter && style.wordIncludePageNumbers ? [new TextRun({ text: " | ", color: "888888" })] : []),
                ...(style.wordIncludePageNumbers ? [
                  new TextRun({ children: ["Page ", PageNumber.CURRENT], color: "888888" })
                ] : [])
              ],
              alignment: AlignmentType.CENTER
            })
          ]
        }) : undefined
      },
      children: docChildren 
    }] 
  });
  return Packer.toBlob(doc);
}

export async function createPdfBlob(sections: { title: string, paragraphs: string[], imageGrid?: { columns: number, rows: number, widthCm: number, heightCm: number } }[], imageUrl?: string | null, template?: string, style: StyleOptions = defaultStyle): Promise<Blob> {
  const format = style.pageSize?.toLowerCase() || 'a4';
  const orientation = style.orientation || 'portrait';
  const doc = new jsPDF({ format, orientation });
  
  // Add standard fonts for embedding
  doc.addFont('Helvetica', 'helvetica', 'normal');
  doc.addFont('Helvetica-Bold', 'helvetica', 'bold');
  doc.addFont('Times-Roman', 'times', 'normal');
  doc.addFont('Times-Bold', 'times', 'bold');
  doc.addFont('Courier', 'courier', 'normal');
  doc.addFont('Courier-Bold', 'courier', 'bold');

  let fontName = style.font === 'Times New Roman' ? 'times' : style.font === 'Courier' ? 'courier' : 'helvetica';

  if (style.customFontName && style.customFontBase64) {
    try {
      const cleanBase64 = sanitizeBase64(style.customFontBase64);
      doc.addFileToVFS(`${style.customFontName}.ttf`, cleanBase64);
      doc.addFont(`${style.customFontName}.ttf`, style.customFontName, 'normal');
      doc.addFont(`${style.customFontName}.ttf`, style.customFontName, 'bold');
      doc.addFont(`${style.customFontName}.ttf`, style.customFontName, 'italic');
      fontName = style.customFontName;
    } catch (e) {
      console.error("Failed to add custom font to PDF", e);
    }
  }

  const hasImageGrid = sections.some(s => s.imageGrid);
  const margin = hasImageGrid ? 5 : 20;
  let y = margin;
  const pageWidth = doc.internal.pageSize.width;
  const maxLineWidth = pageWidth - margin * 2;

  let x = margin;
  let alignOpt: "left" | "center" | "right" | "justify" = "left";
  if (style.alignment === 'center') { x = pageWidth / 2; alignOpt = 'center'; }
  else if (style.alignment === 'right') { x = pageWidth - margin; alignOpt = 'right'; }
  else if (style.alignment === 'justify') { alignOpt = 'justify'; }

  for (const section of sections) {
    if (section.imageGrid && imageUrl) {
      try {
        const { columns, rows, widthCm, heightCm } = section.imageGrid;
        // cm to mm is * 10
        const widthMm = widthCm * 10;
        const heightMm = heightCm * 10;
        
        // Convert to px for cropping (approx 37.8 px per cm)
        const widthPx = widthCm * 37.8;
        const heightPx = heightCm * 37.8;
        
        const croppedImageUrl = await cropImageToAspectRatio(imageUrl, widthPx, heightPx);
        const cleanImageUrl = sanitizeBase64(croppedImageUrl);
        const imgFormat = cleanImageUrl.includes('image/png') ? 'PNG' : 'JPEG';
        
        let startX = margin;
        
        // Center the grid horizontally
        const totalGridWidth = columns * widthMm;
        if (totalGridWidth < pageWidth) {
          startX = (pageWidth - totalGridWidth) / 2;
        }

        for (let r = 0; r < rows; r++) {
          for (let c = 0; c < columns; c++) {
             const thisX = startX + (c * widthMm);
             const thisY = y + (r * heightMm);
             // if it goes over page, add a new page
             if (thisY + heightMm > doc.internal.pageSize.height - margin && r > 0 && c === 0) {
                 doc.addPage();
                 y = margin - (r * heightMm); // Adjust y offset for new page
             }
             doc.addImage(cleanImageUrl, imgFormat, thisX, y + (r * heightMm), widthMm, heightMm);
          }
        }
        y += (rows * heightMm) + 10;
      } catch (e) { console.error("Failed to add image grid to PDF", e); }
      continue;
    }

    if (imageUrl && !hasImageGrid && sections.indexOf(section) === 0) {
    // Get actual image dimensions to maintain aspect ratio
    const getImgDimensions = (dataUrl: string): Promise<{width: number, height: number}> => {
      return new Promise((resolve) => {
        const img = new Image();
        img.onload = () => resolve({ width: img.width, height: img.height });
        img.onerror = () => resolve({ width: 800, height: 600 });
        img.src = dataUrl;
      });
    };
    
    const dims = await getImgDimensions(imageUrl);
    const maxWidth = pageWidth - margin * 2;
    
    // Convert px to mm roughly (1px = 0.264583 mm)
    let w = dims.width * 0.264583;
    let h = dims.height * 0.264583;
    
    // Scale down if it exceeds max width
    if (w > maxWidth) {
      const ratio = maxWidth / w;
      w = maxWidth;
      h = h * ratio;
    }

    if (style.imageWidth) {
      if (style.imageWidth.includes('%')) {
        w = (parseInt(style.imageWidth) / 100) * maxWidth;
      } else {
        w = parseInt(style.imageWidth) || w;
      }
    }
    if (style.imageHeight) {
      if (style.imageHeight === 'auto') {
        h = w * (dims.height / dims.width);
      } else if (style.imageHeight.includes('%')) {
        h = (parseInt(style.imageHeight) / 100) * 200;
      } else {
        h = parseInt(style.imageHeight) || h;
      }
    }

    let imgX = margin;
    if (style.imageAlignment === 'center') imgX = (pageWidth - w) / 2;
    else if (style.imageAlignment === 'right') imgX = pageWidth - margin - w;

    if (style.imageBorderStyle && style.imageBorderStyle !== 'none') {
      const bColor = style.imageBorderColor || '#000000';
      const bWidth = style.imageBorderWidth || 1;
      doc.setDrawColor(bColor);
      doc.setLineWidth(bWidth * 0.264583); 
      if (style.imageBorderStyle === 'dashed') {
        doc.setLineDashPattern([3, 3], 0);
      } else if (style.imageBorderStyle === 'dotted') {
        doc.setLineDashPattern([1, 1], 0);
      } else {
        doc.setLineDashPattern([], 0);
      }
      doc.rect(imgX - bWidth*0.264583, y - bWidth*0.264583, w + 2*bWidth*0.264583, h + 2*bWidth*0.264583);
      doc.setLineDashPattern([], 0); 
    }

    const cleanImageUrl = sanitizeBase64(imageUrl);
    const imgFormat = cleanImageUrl.includes('image/png') ? 'PNG' : 'JPEG';
    doc.addImage(cleanImageUrl, imgFormat, imgX, y, w, h);
    y += h + 10;

    const captionText = style.imageCaption || "Generated Image";
    doc.setFontSize(Math.max(8, style.fontSize - 2));
    doc.setFont(fontName, "italic");
    doc.setTextColor('#666666');
    let captionX = margin;
    let captionAlign: "left" | "center" | "right" | "justify" = "left";
    if (style.imageAlignment === 'center') { captionX = pageWidth / 2; captionAlign = 'center'; }
    else if (style.imageAlignment === 'right') { captionX = pageWidth - margin; captionAlign = 'right'; }
    else if (style.imageAlignment === 'justify') { captionAlign = 'justify'; }
    
    const captionLines = doc.splitTextToSize(captionText, maxLineWidth);
    const captionOptions: any = { align: captionAlign };
    if (captionAlign === 'justify') captionOptions.maxWidth = maxLineWidth;
    doc.text(captionLines, captionX, y, captionOptions);
    y += (captionLines.length * 5) + 5;
  }
  }

  for (const section of sections) {
    if (section.title) {
      doc.setFontSize(style.fontSize + 6);
      doc.setFont(fontName, "bold");
      doc.setTextColor(style.color);
      const titleLines = doc.splitTextToSize(section.title, maxLineWidth);
      if (y + (titleLines.length * 7) > doc.internal.pageSize.height - margin) { doc.addPage(); y = margin; }
      const titleOptions: any = { align: alignOpt };
      if (alignOpt === 'justify') titleOptions.maxWidth = maxLineWidth;
      doc.text(titleLines, x, y, titleOptions);
      y += (titleLines.length * 7) + 5;
    }
    doc.setFontSize(style.fontSize);
    doc.setFont(fontName, "normal");
    doc.setTextColor('#333333');
    (section.paragraphs || []).forEach(para => {
      if (para.trim()) {
        const lines = doc.splitTextToSize(para, maxLineWidth);
        if (y + (lines.length * 5 * style.spacing) > doc.internal.pageSize.height - margin) { doc.addPage(); y = margin; }
        const textOptions: any = { align: alignOpt, lineHeightFactor: style.spacing };
        if (alignOpt === 'justify') textOptions.maxWidth = maxLineWidth;
        doc.text(lines, x, y, textOptions);
        y += (lines.length * 5 * style.spacing) + 5;
      }
    });
    if (section.title || (section.paragraphs && section.paragraphs.length > 0)) {
      y += 5; 
    }
  }
  return doc.output('blob');
}

export async function createHtmlBlob(htmlContent: string, style: StyleOptions = defaultStyle): Promise<Blob> {
  let finalHtml = htmlContent;
  if (style.customFontName && style.customFontBase64) {
    const fontFace = `
      <style>
        @font-face {
          font-family: '${style.customFontName}';
          src: url(data:font/truetype;charset=utf-8;base64,${style.customFontBase64}) format('truetype');
        }
        body { font-family: '${style.customFontName}', sans-serif; }
      </style>
    `;
    if (finalHtml.includes('</head>')) {
      finalHtml = finalHtml.replace('</head>', `${fontFace}</head>`);
    } else {
      finalHtml = `${fontFace}${finalHtml}`;
    }
  }
  return new Blob([finalHtml], { type: 'text/html;charset=utf-8' });
}

export async function createAnalysisBlob(markdownContent: string): Promise<Blob> {
  return new Blob([markdownContent], { type: 'text/markdown;charset=utf-8' });
}

export async function exportToAnalysis(markdownContent: string, filename: string = 'Data_Analysis_Report.md') {
  if (!markdownContent) return;
  saveAs(await createAnalysisBlob(markdownContent), filename);
}

export async function createImageBlob(base64Data: string): Promise<Blob> {
  const byteString = atob(base64Data.split(',')[1] || base64Data);
  const mimeString = (base64Data.split(',')[0].match(/:(.*?);/) || [])[1] || 'image/jpeg';
  const ab = new ArrayBuffer(byteString.length);
  const ia = new Uint8Array(ab);
  for (let i = 0; i < byteString.length; i++) {
    ia[i] = byteString.charCodeAt(i);
  }
  return new Blob([ab], { type: mimeString });
}

export async function exportToImage(base64Data: string, filename: string = 'GeneratedImage.jpg') {
  if (!base64Data) return;
  saveAs(await createImageBlob(base64Data), filename);
}


export async function exportToExcel(payload: {data: any[], analysis?: string} | any[], filename: string = 'GeneratedData.xlsx') {
  const data = Array.isArray(payload) ? payload : (payload.data || []);
  if (!data || data.length === 0) return;
  saveAs(await createExcelBlob(payload, defaultStyle), filename);
}

export async function exportToPpt(slidesData: any[], filename: string = 'Presentation.pptx', imageUrl?: string | null) {
  if (!slidesData || slidesData.length === 0) return;
  saveAs(await createPptBlob(slidesData, imageUrl, undefined, defaultStyle), filename);
}

export async function exportToWord(sections: any[], filename: string = 'Document.docx', imageUrl?: string | null) {
  if (!sections || sections.length === 0) return;
  saveAs(await createWordBlob(sections, imageUrl, undefined, defaultStyle), filename);
}

export async function exportToPdf(sections: any[], filename: string = 'Document.pdf', style: StyleOptions = defaultStyle, imageUrl?: string | null) {
  if (!sections || sections.length === 0) return;
  saveAs(await createPdfBlob(sections, imageUrl, undefined, style), filename);
}

export async function exportToHtml(htmlContent: string, filename: string = 'Document.html') {
  if (!htmlContent) return;
  saveAs(await createHtmlBlob(htmlContent, defaultStyle), filename);
}

export async function exportHistoryZip(historyItems: any[]) {
  const zip = new JSZip();
  
  // Add metadata JSON
  const metadataBlob = new Blob([JSON.stringify(historyItems, null, 2)], { type: 'application/json' });
  zip.file('history_metadata.json', metadataBlob);
  
  for (const item of historyItems) {
    if (!item.parsedData) continue;
    
    let blob: Blob | null = null;
    let ext = '';
    const style = item.styleOptions || defaultStyle;
    
    try {
      switch (item.type) {
        case 'excel': blob = await createExcelBlob(item.parsedData, style); ext = 'xlsx'; break;
        case 'ppt': blob = await createPptBlob(item.parsedData, item.imageUrl, item.template, style); ext = 'pptx'; break;
        case 'word': blob = await createWordBlob(item.parsedData, item.imageUrl, item.template, style); ext = 'docx'; break;
        case 'pdf': blob = await createPdfBlob(item.parsedData, item.imageUrl, item.template, style); ext = 'pdf'; break;
        case 'html': blob = await createHtmlBlob(item.parsedData, style); ext = 'html'; break;
        case 'analysis': blob = await createAnalysisBlob(item.parsedData); ext = 'md'; break;
      }
      
      if (blob) {
        const date = new Date(item.timestamp);
        const dateStr = `${date.getFullYear()}${(date.getMonth()+1).toString().padStart(2, '0')}${date.getDate().toString().padStart(2, '0')}_${date.getHours().toString().padStart(2, '0')}${date.getMinutes().toString().padStart(2, '0')}${date.getSeconds().toString().padStart(2, '0')}`;
        zip.file(`${item.type}_${dateStr}_v${item.version}_${item.id.substring(0, 4)}.${ext}`, blob);
      }
    } catch (err) {
      console.error(`Failed to zip item ${item.id}`, err);
    }
  }
  
  const zipBlob = await zip.generateAsync({ type: 'blob' });
  saveAs(zipBlob, 'Edoc_History_Export.zip');
}

export async function downloadZip(historyItems: any[]) {
  const zip = new JSZip();
  
  for (const item of historyItems) {
    if (!item.parsedData) continue;
    
    let blob: Blob | null = null;
    let ext = '';
    const style = item.styleOptions || defaultStyle;
    
    try {
      switch (item.type) {
        case 'excel': blob = await createExcelBlob(item.parsedData, style); ext = 'xlsx'; break;
        case 'ppt': blob = await createPptBlob(item.parsedData, item.imageUrl, item.template, style); ext = 'pptx'; break;
        case 'word': blob = await createWordBlob(item.parsedData, item.imageUrl, item.template, style); ext = 'docx'; break;
        case 'pdf': blob = await createPdfBlob(item.parsedData, item.imageUrl, item.template, style); ext = 'pdf'; break;
        case 'html': blob = await createHtmlBlob(item.parsedData, style); ext = 'html'; break;
        case 'analysis': blob = await createAnalysisBlob(item.parsedData); ext = 'md'; break;
      }
      
      if (blob) {
        const date = new Date(item.timestamp);
        const dateStr = `${date.getFullYear()}${(date.getMonth()+1).toString().padStart(2, '0')}${date.getDate().toString().padStart(2, '0')}_${date.getHours().toString().padStart(2, '0')}${date.getMinutes().toString().padStart(2, '0')}${date.getSeconds().toString().padStart(2, '0')}`;
        zip.file(`${item.type}_${dateStr}_v${item.version}_${item.id.substring(0, 4)}.${ext}`, blob);
      }
    } catch (err) {
      console.error(`Failed to zip item ${item.id}`, err);
    }
  }
  
  const zipBlob = await zip.generateAsync({ type: 'blob' });
  saveAs(zipBlob, 'Edoc_History.zip');
}
