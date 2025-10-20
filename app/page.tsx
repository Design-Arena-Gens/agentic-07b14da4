"use client";
import React, { useCallback, useMemo, useRef, useState } from 'react';
import { createWorker } from 'tesseract.js';
import { Document, Packer, Paragraph, HeadingLevel, TextRun } from 'docx';

function formatBytes(bytes: number): string {
  if (bytes === 0) return '0 B';
  const k = 1024;
  const sizes = ['B', 'KB', 'MB', 'GB'];
  const i = Math.floor(Math.log(bytes) / Math.log(k));
  return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
}

type ConversionStatus = 'idle' | 'reading' | 'ocr' | 'building' | 'done' | 'error';

type UIFile = {
  file: File;
  id: string;
  name: string;
  size: number;
  type: string;
};

export default function HomePage() {
  const [files, setFiles] = useState<UIFile[]>([]);
  const [status, setStatus] = useState<ConversionStatus>('idle');
  const [progress, setProgress] = useState<number>(0);
  const [message, setMessage] = useState<string>('');
  const [downloadUrl, setDownloadUrl] = useState<string | null>(null);
  const inputRef = useRef<HTMLInputElement | null>(null);

  const onDrop = useCallback((incoming: FileList | File[]) => {
    const accepted = Array.from(incoming).filter((f) => /pdf|image\//i.test(f.type));
    const mapped: UIFile[] = accepted.map((f, idx) => ({
      file: f,
      id: `${f.name}-${f.size}-${idx}-${Date.now()}`,
      name: f.name,
      size: f.size,
      type: f.type,
    }));
    setFiles(mapped);
    setDownloadUrl(null);
    setStatus('idle');
    setProgress(0);
    setMessage('');
  }, []);

  const handleSelect = useCallback((e: React.ChangeEvent<HTMLInputElement>) => {
    if (!e.target.files) return;
    onDrop(e.target.files);
  }, [onDrop]);

  const handleDrop = useCallback((e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    if (e.dataTransfer.files && e.dataTransfer.files.length) {
      onDrop(e.dataTransfer.files);
    }
  }, [onDrop]);

  const handleDragOver = useCallback((e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
  }, []);

  const canConvert = useMemo(() => files.length > 0, [files.length]);

  async function renderPdfToImages(pdfFile: File): Promise<HTMLCanvasElement[]> {
    const pdfjsLib: any = await import('pdfjs-dist/legacy/build/pdf');
    // @ts-ignore
    pdfjsLib.GlobalWorkerOptions.workerSrc = `//cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js`;
    const data = new Uint8Array(await pdfFile.arrayBuffer());
    const pdf = await pdfjsLib.getDocument({ data }).promise;
    const pages: HTMLCanvasElement[] = [];
    for (let i = 1; i <= pdf.numPages; i++) {
      const page = await pdf.getPage(i);
      const viewport = page.getViewport({ scale: 2 });
      const canvas = document.createElement('canvas');
      const context = canvas.getContext('2d');
      if (!context) throw new Error('Canvas not supported');
      canvas.width = viewport.width;
      canvas.height = viewport.height;
      await page.render({ canvasContext: context, viewport }).promise;
      pages.push(canvas);
      setProgress(Math.min(20, 20 * (i / pdf.numPages)));
    }
    return pages;
  }

  async function ocrImagesToText(images: (File | HTMLCanvasElement)[]): Promise<string[]> {
    const worker = await createWorker({ logger: (m) => {
      if (m.status === 'recognizing text' && m.progress != null) {
        setProgress((p) => Math.max(p, 20 + Math.floor(m.progress * 60)));
      }
    }} as any);
    try {
      await worker.loadLanguage('eng');
      await worker.initialize('eng');
      const texts: string[] = [];
      for (let i = 0; i < images.length; i++) {
        let image: any = images[i];
        if (image instanceof File) {
          image = URL.createObjectURL(image);
        } else if (image instanceof HTMLCanvasElement) {
          image = image;
        }
        const { data: { text } } = await worker.recognize(image);
        texts.push(text);
      }
      return texts;
    } finally {
      await worker.terminate();
    }
  }

  async function convert() {
    if (!files.length) return;
    setStatus('reading');
    setMessage('Preparing files...');
    setProgress(5);
    try {
      const first = files[0];
      let images: (File | HTMLCanvasElement)[] = [];
      if (/pdf/i.test(first.type)) {
        images = await renderPdfToImages(first.file);
      } else {
        images = files.map((f) => f.file);
      }

      setStatus('ocr');
      setMessage('Extracting text via OCR...');
      const texts = await ocrImagesToText(images);

      setStatus('building');
      setMessage('Building .docx document...');
      setProgress((p) => Math.max(85, p));

      const paragraphs: Paragraph[] = [];
      paragraphs.push(new Paragraph({ text: 'Converted Document', heading: HeadingLevel.HEADING_1 }));
      paragraphs.push(new Paragraph(' '));
      texts.forEach((t, idx) => {
        paragraphs.push(new Paragraph({
          children: [
            new TextRun({ text: `Page ${idx + 1}`, bold: true }),
          ]
        }));
        const lines = t.split(/\n/);
        lines.forEach((line) => {
          const content = line.trim().length === 0 ? ' ' : line;
          paragraphs.push(new Paragraph(content));
        });
        paragraphs.push(new Paragraph(' '));
      });

      const doc = new Document({ sections: [{ properties: {}, children: paragraphs }] });
      const blob = await Packer.toBlob(doc);
      const url = URL.createObjectURL(blob);
      setDownloadUrl(url);
      setStatus('done');
      setProgress(100);
      setMessage('Conversion complete.');
    } catch (err: any) {
      console.error(err);
      setStatus('error');
      setMessage(err?.message || 'Conversion failed');
    }
  }

  return (
    <main>
      <div className="container" role="main">
        <header className="header" aria-label="Site header">
          <span aria-hidden className="logo" />
          <div>
            <h1 className="title">DocuMorph</h1>
            <p className="subtitle">Convert images or PDFs into editable Word templates (.docx). No upload to server.</p>
          </div>
        </header>

        <div className="grid">
          <section className="panel" aria-labelledby="uploader-heading">
            <h2 id="uploader-heading">Upload files</h2>
            <p className="small">Supported: PDF, PNG, JPG. Max total ~25MB recommended for performance.</p>
            <div
              className="dnd"
              role="button"
              tabIndex={0}
              onKeyDown={(e) => { if (e.key === 'Enter' || e.key === ' ') inputRef.current?.click(); }}
              onDrop={handleDrop}
              onDragOver={handleDragOver}
              aria-disabled={status !== 'idle' && status !== 'done'}
              aria-describedby="dnd-help"
            >
              <p><strong>Drag and drop</strong> your files here, or</p>
              <button className="btn" onClick={() => inputRef.current?.click()} aria-label="Choose files to convert">Choose files</button>
              <p id="dnd-help" className="small">Use <span className="kbd">Enter</span>/<span className="kbd">Space</span> to open file picker.</p>
              <input
                ref={inputRef}
                type="file"
                accept="application/pdf,image/*"
                multiple
                className="visually-hidden"
                onChange={handleSelect}
                aria-hidden
              />
            </div>

            {files.length > 0 && (
              <div aria-live="polite" aria-atomic>
                <ul>
                  {files.map((f) => (
                    <li key={f.id}>
                      <span>{f.name}</span> <span className="small">({formatBytes(f.size)})</span>
                    </li>
                  ))}
                </ul>
              </div>
            )}

            <div style={{display:'flex',gap:12,marginTop:12,alignItems:'center'}}>
              <button className="btn" onClick={convert} disabled={!canConvert || status==='ocr' || status==='building'}>
                {status === 'idle' || status === 'reading' ? 'Convert to .docx' : status === 'ocr' ? 'Converting…' : status === 'building' ? 'Building…' : 'Re-run'}
              </button>
              {downloadUrl && (
                <a className="link" href={downloadUrl} download="converted.docx">Download .docx</a>
              )}
            </div>

            <div style={{marginTop:12}}>
              <div className="progress" role="progressbar" aria-valuemin={0} aria-valuemax={100} aria-valuenow={progress} aria-label="Conversion progress">
                <span style={{ width: `${progress}%` }} />
              </div>
              <p className="small" aria-live="polite">{message}</p>
            </div>
          </section>

          <aside className="panel help" aria-labelledby="help-heading">
            <h3 id="help-heading">Help & FAQ</h3>
            <details>
              <summary>Which file types are supported?</summary>
              <p>PDF, PNG, and JPG are supported. Multi-page PDFs are converted page-by-page.</p>
            </details>
            <details>
              <summary>Is my data uploaded to a server?</summary>
              <p>All processing happens in your browser using WebAssembly; files are not uploaded to any server.</p>
            </details>
            <details>
              <summary>How accurate is OCR?</summary>
              <p>OCR accuracy depends on image quality. For best results, provide high-resolution images with clear text.</p>
            </details>
            <details>
              <summary>Accessibility</summary>
              <p>The UI supports keyboard navigation and sufficient color contrast. Buttons and links have clear focus states.</p>
            </details>
          </aside>
        </div>

        <footer className="container" aria-label="Footer" style={{padding:0,marginTop:24}}>
          <p className="small">Built with ❤️. <a className="link" href="https://github.com/" rel="noopener noreferrer" target="_blank">Source</a></p>
        </footer>
      </div>
    </main>
  );
}
