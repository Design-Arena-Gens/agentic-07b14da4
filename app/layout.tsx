import './globals.css';
import type { Metadata } from 'next';

export const metadata: Metadata = {
  title: 'DocuMorph - Image/PDF to .docx',
  description: 'Upload images or PDFs and convert to editable Word templates (.docx).',
  metadataBase: new URL('https://agentic-07b14da4.vercel.app'),
  openGraph: {
    title: 'DocuMorph',
    description: 'Convert images/PDFs into editable .docx files',
    images: ['/og.png']
  },
  icons: {
    icon: '/favicon.ico'
  }
};

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="en">
      <body>
        {children}
      </body>
    </html>
  );
}
