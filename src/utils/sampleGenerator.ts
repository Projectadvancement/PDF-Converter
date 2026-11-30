import { PDFDocument, PageSizes, StandardFonts, rgb } from 'pdf-lib';

export async function createSamplePdf(
  title = 'Quarterly Operations Brief',
  pagesCount = 3
): Promise<File> {
  const doc = await PDFDocument.create();
  const bold = await doc.embedFont(StandardFonts.HelveticaBold);
  const regular = await doc.embedFont(StandardFonts.Helvetica);

  for (let p = 1; p <= pagesCount; p++) {
    const page = doc.addPage(PageSizes.A4);
    const { height } = page.getSize();
    page.drawText(`${title} — Page ${p}`, {
      x: 56,
      y: height - 72,
      size: 20,
      font: bold,
      color: rgb(0.1, 0.13, 0.2),
    });
    page.drawText(
      `This sample PDF page ${p} was generated 100% locally in your browser.`,
      {
        x: 56,
        y: height - 110,
        size: 12,
        font: regular,
        color: rgb(0.25, 0.3, 0.38),
      }
    );
    page.drawText(
      'You can merge, split, rotate, compress, or convert it to Word, Markdown, or PNG.',
      {
        x: 56,
        y: height - 134,
        size: 12,
        font: regular,
        color: rgb(0.25, 0.3, 0.38),
      }
    );
  }

  const bytes = await doc.save();
  return new File([bytes.buffer as ArrayBuffer], 'sample-operations-brief.pdf', {
    type: 'application/pdf',
  });
}

export async function createSecondSamplePdf(): Promise<File> {
  const doc = await PDFDocument.create();
  const bold = await doc.embedFont(StandardFonts.HelveticaBold);
  const regular = await doc.embedFont(StandardFonts.Helvetica);
  const page = doc.addPage(PageSizes.A4);
  const { height } = page.getSize();

  page.drawText('Appendix A — Financial Summary', {
    x: 56,
    y: height - 72,
    size: 20,
    font: bold,
    color: rgb(0.1, 0.13, 0.2),
  });
  page.drawText('Generated locally to demonstrate offline PDF merging.', {
    x: 56,
    y: height - 110,
    size: 12,
    font: regular,
    color: rgb(0.25, 0.3, 0.38),
  });

  const bytes = await doc.save();
  return new File([bytes.buffer as ArrayBuffer], 'sample-appendix.pdf', {
    type: 'application/pdf',
  });
}

export async function createSampleScannedPdf(): Promise<File> {
  const canvas = document.createElement('canvas');
  canvas.width = 794;
  canvas.height = 1123;
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('Canvas unavailable.');

  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  ctx.fillStyle = '#0F172A';
  ctx.font = 'bold 34px sans-serif';
  ctx.fillText('SCANNED RECEIPT #4092', 70, 140);
  ctx.font = '20px sans-serif';
  ctx.fillStyle = '#334155';
  ctx.fillText('This page is a flattened bitmap image with no text layer.', 70, 200);
  ctx.strokeStyle = '#CBD5E1';
  ctx.lineWidth = 3;
  ctx.strokeRect(70, 250, 650, 180);

  const blob = await new Promise<Blob>((resolve, reject) => {
    canvas.toBlob((b) => (b ? resolve(b) : reject(new Error('Failed'))), 'image/jpeg', 0.88);
  });
  canvas.width = 0;
  canvas.height = 0;

  const doc = await PDFDocument.create();
  const img = await doc.embedJpg(await blob.arrayBuffer());
  const page = doc.addPage(PageSizes.A4);
  page.drawImage(img, {
    x: 0,
    y: 0,
    width: PageSizes.A4[0],
    height: PageSizes.A4[1],
  });
  const bytes = await doc.save();
  return new File([bytes.buffer as ArrayBuffer], 'sample-scanned-receipt.pdf', {
    type: 'application/pdf',
  });
}

export function createSampleMarkdownFile(): File {
  const content = `# Offline Release Notes

PDF Converter converts your documents directly in your browser without uploading anything to external servers.

## Key Capabilities

- Merge and reorder multi-page PDFs
- Split pages visually or by range
- Compress PDFs with three quality tiers
- Convert between PDF, DOCX, Markdown, HTML, and images
`;
  return new File([content], 'sample-notes.md', { type: 'text/markdown' });
}

export async function createSampleImageFile(): Promise<File> {
  const canvas = document.createElement('canvas');
  canvas.width = 960;
  canvas.height = 640;
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('Canvas unavailable.');

  ctx.fillStyle = '#F8FAFC';
  ctx.fillRect(0, 0, 960, 640);
  ctx.fillStyle = '#E11D48';
  ctx.fillRect(60, 60, 840, 140);
  ctx.fillStyle = '#FFFFFF';
  ctx.font = 'bold 42px sans-serif';
  ctx.fillText('Sample Document Cover', 100, 145);
  ctx.fillStyle = '#1E293B';
  ctx.font = '24px sans-serif';
  ctx.fillText('Generated locally as a PNG image for PDF conversion.', 60, 270);

  const blob = await new Promise<Blob>((resolve, reject) => {
    canvas.toBlob((b) => (b ? resolve(b) : reject(new Error('Failed'))), 'image/png');
  });
  canvas.width = 0;
  canvas.height = 0;

  return new File([blob], 'sample-cover.png', { type: 'image/png' });
}
