# PPT Viewer

A browser-based PowerPoint viewer that supports both local files and SharePoint/OneDrive shared links. Uses the Microsoft Graph Shares API for accessing cloud files without OAuth setup.

## Features

- **Dual Input Mode** - Drag & drop local files OR paste SharePoint/OneDrive URLs
- **No OAuth Required** - Uses the Shares API for publicly shared files
- **100% Client-Side Rendering** - Files processed locally with pptx-preview
- **Keyboard Navigation** - Arrow keys, spacebar, Home/End for slide control
- **Fullscreen Mode** - Present directly from the browser
- **Dark Mode** - Automatic system theme detection

## Quick Start

```bash
npm install
npm run dev
```

Open [http://localhost:3000](http://localhost:3000)

## How It Works

### Local Files
Drop a .pptx file directly onto the page - it's processed entirely in your browser.

### SharePoint/OneDrive URLs
The app uses two approaches to access shared files:

#### 1. Microsoft Graph Shares API
For publicly shared files, we use the [Shares API](https://learn.microsoft.com/en-us/graph/api/shares-get):

```
1. Base64-encode the sharing URL
2. Replace + with -, / with _, remove trailing =
3. Prefix with "u!"
4. Call: GET /shares/{encoded-token}/driveItem
5. Use @microsoft.graph.downloadUrl to fetch the file
```

#### 2. Direct Download Fallback
For some SharePoint URLs, appending `?download=1` triggers a direct download.

### Architecture

```
┌─────────────────────────────────────────────────────────┐
│                    Your Browser                         │
│                                                         │
│  ┌──────────────┐      ┌──────────────────────────┐    │
│  │ Local File   │─────▶│                          │    │
│  │ (drag/drop)  │      │   pptx-preview           │    │
│  └──────────────┘      │   (parse & render)       │    │
│                        │                          │    │
│  ┌──────────────┐      │                          │    │
│  │ URL Input    │─┐    │                          │    │
│  │ (SharePoint) │ │    └──────────────────────────┘    │
│  └──────────────┘ │                                    │
│                   │                                    │
│  ┌────────────────▼────────────────┐                   │
│  │ 1. Shares API (Graph)           │                   │
│  │    GET /shares/{token}/driveItem│                   │
│  │                                 │                   │
│  │ 2. Direct Download (?download=1)│                   │
│  └─────────────────────────────────┘                   │
└─────────────────────────────────────────────────────────┘
                         ⬆️
           SharePoint / OneDrive (public links)
```

## URL Support

### Works With
- SharePoint sharing links ("Anyone with the link" access)
- OneDrive sharing links (publicly shared)
- Direct .pptx file URLs (CORS-enabled)

### Requires Authentication (not supported yet)
- Private SharePoint files
- Organization-only shared files
- Files requiring sign-in

For private files, download them locally first and use drag & drop.

## Keyboard Shortcuts

| Key | Action |
|-----|--------|
| `→` / `↓` / `Space` | Next slide |
| `←` / `↑` | Previous slide |
| `Home` | First slide |
| `End` | Last slide |
| `Esc` | Exit fullscreen |

## Project Structure

```
├── src/
│   ├── app/
│   │   ├── layout.tsx         # Root layout
│   │   ├── page.tsx           # Main page with viewer
│   │   └── globals.css        # Global styles
│   ├── components/
│   │   ├── pptx-viewer-hybrid.tsx  # Hybrid viewer (file + URL)
│   │   ├── pptx-viewer-oss.tsx     # Local-only viewer
│   │   ├── theme-provider.tsx      # Dark mode
│   │   └── ui/                     # Radix UI components
│   └── lib/
│       ├── sharepoint-shares.ts    # Shares API utilities
│       └── utils.ts                # General utilities
└── package.json
```

## Tech Stack

- **Framework**: [Next.js 16](https://nextjs.org) with React 19
- **PPTX Parsing**: [pptx-preview](https://www.npmjs.com/package/pptx-preview)
- **File Handling**: [react-dropzone](https://react-dropzone.js.org)
- **UI**: [Radix UI](https://radix-ui.com) + [Tailwind CSS 4](https://tailwindcss.com)
- **Icons**: [Lucide React](https://lucide.dev)

## Limitations

### Rendering
- Animations not supported (static slides)
- Embedded videos won't play
- Complex SmartArt may not render perfectly

### URL Access
- Only works with publicly shared files
- CORS restrictions may block some direct URLs
- Private files require local download first

## References

- [Microsoft Graph Shares API](https://learn.microsoft.com/en-us/graph/api/shares-get)
- [Encoding sharing URLs](https://learn.microsoft.com/en-us/graph/api/shares-get#encoding-sharing-urls)
- [pptx-preview library](https://www.npmjs.com/package/pptx-preview)

## License

MIT
