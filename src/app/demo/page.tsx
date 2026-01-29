import { Suspense } from 'react';
import Link from 'next/link';
import { ArrowLeft, Info, Loader2 } from 'lucide-react';
import { DemoViewer } from './demo-viewer';

export const metadata = {
  title: 'PowerPoint Viewer Demo | looptech.ai',
  description: 'View PowerPoint presentations directly in your browser',
};

export default function DemoPage() {
  return (
    <div className="min-h-screen bg-zinc-950 text-zinc-100 flex flex-col">
      {/* Navigation Bar */}
      <nav className="flex items-center justify-between px-6 py-4 border-b border-zinc-800/50 bg-zinc-900/30 backdrop-blur-md">
        <Link
          href="/"
          className="flex items-center gap-2 text-sm font-medium text-zinc-400 hover:text-zinc-100 transition-colors"
        >
          <ArrowLeft className="size-4" />
          Back to Home
        </Link>

        <div className="flex items-center gap-2">
          <span className="text-xs font-medium text-cyan-400 bg-cyan-500/10 px-2 py-1 rounded-full border border-cyan-500/20">
            DEMO
          </span>
        </div>
      </nav>

      {/* Instructions Banner */}
      <div className="px-6 py-3 border-b border-zinc-800/50 bg-zinc-900/20">
        <div className="max-w-4xl mx-auto flex items-start gap-3">
          <Info className="size-4 text-cyan-400 mt-0.5 shrink-0" />
          <div className="text-xs text-zinc-400 leading-relaxed">
            <strong className="text-zinc-300 font-medium">How to use:</strong>{' '}
            Sign in with Microsoft, then paste a SharePoint or OneDrive link.
            The file will be fetched and displayed using Microsoft&apos;s Office Online viewer.
          </div>
        </div>
      </div>

      {/* Main Viewer Area */}
      <main className="flex-1 flex flex-col">
        <Suspense fallback={
          <div className="flex-1 flex items-center justify-center">
            <Loader2 className="size-8 text-cyan-400 animate-spin" />
          </div>
        }>
          <DemoViewer />
        </Suspense>
      </main>

      {/* Footer */}
      <footer className="px-6 py-4 border-t border-zinc-800/50 bg-zinc-900/20">
        <div className="max-w-4xl mx-auto flex items-center justify-between text-xs text-zinc-500">
          <span>
            Powered by{' '}
            <a
              href="https://looptech.ai"
              target="_blank"
              rel="noopener noreferrer"
              className="text-cyan-400 hover:text-cyan-300 transition-colors font-medium"
            >
              looptech.ai
            </a>
          </span>
          <span>
            Using Microsoft Office Online Viewer
          </span>
        </div>
      </footer>
    </div>
  );
}
