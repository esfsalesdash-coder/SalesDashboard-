import html2canvas from "html2canvas";
import jsPDF from "jspdf";

export interface ExportOptions {
  filename?: string;
  reportDate?: string;
  tabLabel?: string;
}

/**
 * Captures `element` and writes it to a multi-page A4 PDF.
 * SVG-based Recharts charts render correctly via html2canvas.
 */
export async function exportToPDF(
  element: HTMLElement,
  { filename = "dashboard.pdf", reportDate = "", tabLabel = "" }: ExportOptions = {}
): Promise<void> {
  // A4 dimensions at 96 dpi → mm
  const A4_W = 210; // mm
  const A4_H = 297; // mm
  const MARGIN = 12; // mm
  const CONTENT_W = A4_W - MARGIN * 2;

  // Temporarily force full height so html2canvas captures everything
  const prevOverflow = element.style.overflow;
  const prevMaxH    = element.style.maxHeight;
  element.style.overflow  = "visible";
  element.style.maxHeight = "none";

  const canvas = await html2canvas(element, {
    scale: 2,
    useCORS: true,
    logging: false,
    backgroundColor: "#ffffff",
    // Ensure SVGs (Recharts) are captured
    onclone: (doc) => {
      // Force white background on all chart containers
      doc.querySelectorAll(".recharts-wrapper").forEach((el) => {
        (el as HTMLElement).style.background = "#fff";
      });
    },
  });

  element.style.overflow  = prevOverflow;
  element.style.maxHeight = prevMaxH;

  const pdf = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
  const imgData = canvas.toDataURL("image/png");

  // Scale image to fit A4 width
  const imgPxW  = canvas.width;
  const imgPxH  = canvas.height;
  const ratio   = CONTENT_W / (imgPxW / 3.7795); // px → mm (96dpi)
  const imgMmW  = CONTENT_W;
  const imgMmH  = (imgPxH / 3.7795) * ratio;

  // Page content height (minus header space)
  const HEADER_H   = 18; // mm for the first-page title band
  const pageImgH   = A4_H - MARGIN * 2 - HEADER_H; // first page available height

  let posY = 0; // current Y position within the image (mm)
  let page = 0;

  while (posY < imgMmH) {
    if (page > 0) pdf.addPage();

    // Draw page header band on every page
    pdf.setFillColor(30, 100, 200);
    pdf.rect(0, 0, A4_W, 10, "F");
    pdf.setFontSize(9);
    pdf.setTextColor(255, 255, 255);
    pdf.text("Sales vs. Target Dashboard", MARGIN, 7);
    if (tabLabel) pdf.text(`· ${tabLabel}`, MARGIN + 52, 7);
    if (reportDate) {
      pdf.text(reportDate, A4_W - MARGIN, 7, { align: "right" });
    }
    pdf.text(`Page ${page + 1}`, A4_W / 2, 7, { align: "center" });

    // Available height for the image slice on this page
    const availH = page === 0 ? pageImgH : A4_H - MARGIN * 2;
    const sliceH = Math.min(availH, imgMmH - posY);

    // Clip: draw only the slice of the full image that belongs on this page
    // jsPDF addImage: (data, format, x, y, w, h, alias, compression, rotation)
    // To show only a portion, we position the image so the desired slice aligns with
    // the drawing area, then use a clip rect.
    const drawY = MARGIN + (page === 0 ? HEADER_H : 8);

    // jsPDF doesn't support native clip, so we tile using sourceImageWidth trick:
    // Draw the full image offset upward so the correct slice shows in the clip window.
    // We'll use the raw canvas pixel coords to draw only the slice.
    const srcY   = Math.round((posY / imgMmH) * imgPxH);
    const srcH   = Math.round((sliceH / imgMmH) * imgPxH);

    const sliceCanvas = document.createElement("canvas");
    sliceCanvas.width  = imgPxW;
    sliceCanvas.height = srcH;
    const ctx = sliceCanvas.getContext("2d")!;
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, sliceCanvas.width, sliceCanvas.height);
    const img = new Image();
    await new Promise<void>((resolve) => {
      img.onload = () => {
        ctx.drawImage(img, 0, srcY, imgPxW, srcH, 0, 0, imgPxW, srcH);
        resolve();
      };
      img.src = imgData;
    });

    pdf.addImage(sliceCanvas.toDataURL("image/png"), "PNG", MARGIN, drawY, imgMmW, sliceH);

    posY += availH;
    page++;
  }

  pdf.save(filename);
}
