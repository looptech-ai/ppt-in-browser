# PPT Viewer

A lightweight, open source PowerPoint viewer that runs entirely in your browser. No server uploads, no accounts, 100% client-side.

## Features

- **100% Private** - Files never leave your device. All processing happens locally.
- **Drag & Drop** - Simply drop a .pptx file to view it
- **Keyboard Navigation** - Arrow keys, spacebar, Home/End for slide navigation
- **Fullscreen Mode** - Present directly from the browser
- **Dark Mode** - Automatic system theme detection
- **Zero Dependencies on Cloud Services** - No accounts, no authentication required

## Quick Start

```bash
# Install dependencies
npm install

# Start development server
npm run dev
```

Then open [http://localhost:3000](http://localhost:3000) and drop a PowerPoint file.

## How It Works

```
┌─────────────────────────────────────────────────────────┐
│                    Your Browser                         │
│  ┌──────────────┐  ┌──────────────┐  ┌──────────────┐  │
│  │ File Drop    │──│ pptx-preview │──│ Slide Render │  │
│  │ react-dropzone│  │ (parse XML) │  │ (DOM nodes)  │  │
│  └──────────────┘  └──────────────┘  └──────────────┘  │
│                                                         │
│  ┌──────────────────────────────────────────────────┐  │
│  │              Everything stays here               │  │
│  └──────────────────────────────────────────────────┘  │
└─────────────────────────────────────────────────────────┘
                         ⬆️
                   Your .pptx file
                   (never uploaded)
```

## Keyboard Shortcuts

| Key | Action |
|-----|--------|
| `→` / `↓` / `Space` | Next slide |
| `←` / `↑` | Previous slide |
| `Home` | First slide |
| `End` | Last slide |
| `Esc` | Exit fullscreen |

## Tech Stack

- **Framework**: [Next.js 16](https://nextjs.org) with React 19
- **PPTX Parsing**: [pptx-preview](https://www.npmjs.com/package/pptx-preview)
- **File Handling**: [react-dropzone](https://react-dropzone.js.org)
- **UI Components**: [Radix UI](https://radix-ui.com) primitives
- **Styling**: [Tailwind CSS 4](https://tailwindcss.com)
- **Icons**: [Lucide React](https://lucide.dev)

## Project Structure

```
├── src/
│   ├── app/
│   │   ├── layout.tsx       # Root layout with theme provider
│   │   ├── page.tsx         # Landing page with viewer
│   │   └── globals.css      # Global styles
│   ├── components/
│   │   ├── pptx-viewer-oss.tsx  # Main viewer component
│   │   ├── theme-provider.tsx   # Dark mode support
│   │   └── ui/                  # Radix UI components
│   └── lib/
│       └── utils.ts         # Utility functions
├── package.json
└── README.md
```

## Supported Features

### Works Well
- Text content and basic formatting
- Shapes and backgrounds
- Images
- Basic layouts
- Charts (via echarts integration in pptx-preview)

### Limitations
- Animations are not supported (static view)
- Embedded videos won't play
- Some complex transitions may not render
- Very complex SmartArt may have issues

## Development

```bash
# Run development server with hot reload
npm run dev

# Build for production
npm run build

# Start production server
npm start

# Run linting
npm run lint
```

## Self-Hosting

This app can be deployed to any static hosting service:

```bash
# Build static export
npm run build

# The output is in .next/standalone or can be served with `next start`
```

Deploy to:
- [Vercel](https://vercel.com) (recommended for Next.js)
- [Netlify](https://netlify.com)
- [Cloudflare Pages](https://pages.cloudflare.com)
- Any static file host

## Contributing

Contributions welcome! This is a simple app, but improvements to:
- PPTX rendering fidelity
- Additional file format support
- Accessibility improvements
- Performance optimizations

are all appreciated.

## License

MIT

## Credits

- [pptx-preview](https://www.npmjs.com/package/pptx-preview) - The core PPTX parsing library
- [react-dropzone](https://react-dropzone.js.org) - File drag & drop
- [Radix UI](https://radix-ui.com) - Accessible UI primitives
