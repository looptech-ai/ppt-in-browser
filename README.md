# PowerPoint in Browser

A browser-based PowerPoint viewer that authenticates via Microsoft Azure AD to access and display presentations stored in SharePoint and OneDrive.

## Features

- **Azure AD Authentication** - OAuth2 flow using MSAL React for secure Microsoft account sign-in
- **SharePoint/OneDrive Integration** - Direct access to presentations stored in Microsoft cloud storage
- **Browser-Based Rendering** - View PowerPoint files without downloading using pptxjs
- **Real-Time Communication** - WebSocket support for live updates
- **Flexible Configuration** - Azure AD client ID configurable via URL parameter or localStorage

## Architecture

```
┌─────────────────────────────────────────────────────────────┐
│                        Next.js Frontend                      │
│  ┌─────────────┐  ┌──────────────┐  ┌────────────────────┐  │
│  │ Demo Page   │  │ MSAL Provider│  │ PowerPoint Viewer  │  │
│  │ URL Input   │──│ Auth Flow    │──│ pptxjs Rendering   │  │
│  └─────────────┘  └──────────────┘  └────────────────────┘  │
└─────────────────────────────────────────────────────────────┘
                              │
                              │ WebSocket / HTTP
                              ▼
┌─────────────────────────────────────────────────────────────┐
│                      Express Backend                         │
│  ┌─────────────┐  ┌──────────────┐  ┌────────────────────┐  │
│  │ Auth Routes │  │ OneDrive API │  │ WebSocket Server   │  │
│  │ Token Mgmt  │──│ File Fetch   │──│ Real-time Updates  │  │
│  └─────────────┘  └──────────────┘  └────────────────────┘  │
└─────────────────────────────────────────────────────────────┘
                              │
                              ▼
┌─────────────────────────────────────────────────────────────┐
│              Microsoft Graph API / SharePoint                │
└─────────────────────────────────────────────────────────────┘
```

## Quick Start

### Prerequisites

- Node.js 18+
- An Azure AD App Registration with appropriate permissions

### Installation

```bash
npm install
```

### Running the Application

Start both the Next.js frontend and Express backend:

```bash
npm run dev
```

Or run them separately:

```bash
# Frontend only
npm run dev:next

# Backend only
npm run dev:server
```

### Configuration

The Azure AD Client ID can be configured in multiple ways:

1. **URL Parameter** (recommended for testing):
   ```
   http://localhost:3000/demo?clientId=your-azure-client-id
   ```

2. **localStorage**:
   ```javascript
   localStorage.setItem('azure_client_id', 'your-azure-client-id')
   ```

3. **Environment Variable**:
   ```bash
   NEXT_PUBLIC_AZURE_CLIENT_ID=your-azure-client-id
   ```

## Azure AD Setup

1. Go to [Azure Portal](https://portal.azure.com) > App registrations
2. Create a new registration or use an existing one
3. Configure the following:
   - **Redirect URI**: `http://localhost:3000` (for development)
   - **API Permissions**:
     - `Files.Read`
     - `Files.Read.All`
     - `Sites.Read.All`
   - **Platform**: Single-page application (SPA)

4. Copy the Application (client) ID and use it to configure the viewer

## Usage

1. Navigate to `http://localhost:3000/demo`
2. If not configured, enter your Azure AD Client ID
3. Paste a SharePoint or OneDrive URL to a PowerPoint presentation
4. Click "View Presentation"
5. Sign in with your Microsoft account when prompted
6. View your presentation in the browser

### Supported URL Formats

- SharePoint: `https://tenant.sharepoint.com/sites/site/Shared%20Documents/presentation.pptx`
- OneDrive: `https://onedrive.live.com/...`
- OneDrive for Business: `https://tenant-my.sharepoint.com/personal/.../presentation.pptx`

## Project Structure

```
├── server/                 # Express backend
│   ├── index.ts           # Server entry point
│   ├── auth.ts            # Azure AD authentication
│   └── onedrive.ts        # OneDrive/SharePoint API
├── src/
│   ├── app/
│   │   ├── demo/          # Demo page components
│   │   └── page.tsx       # Landing page
│   ├── components/
│   │   ├── msal-provider.tsx      # MSAL authentication wrapper
│   │   ├── pptx-viewer.tsx        # PowerPoint renderer
│   │   └── ui/                    # Radix UI components
│   ├── hooks/
│   │   ├── use-msal-safe.ts       # Safe MSAL hook
│   │   └── use-websocket.ts       # WebSocket connection
│   └── lib/
│       ├── msal-config.ts         # MSAL configuration
│       ├── sharepoint-fetch.ts    # SharePoint API client
│       └── sharepoint-utils.ts    # URL parsing utilities
└── package.json
```

## Tech Stack

- **Frontend**: Next.js 16, React 19, TypeScript
- **Authentication**: MSAL React (Microsoft Authentication Library)
- **UI**: Radix UI, Tailwind CSS
- **Backend**: Express, WebSocket (ws)
- **PowerPoint Rendering**: pptxjs

## Development

### Adding New Features

The codebase follows a modular architecture:

- Authentication logic is centralized in `msal-provider.tsx` and `msal-config.ts`
- SharePoint/OneDrive interactions are in `lib/sharepoint-*.ts`
- UI components use Radix UI primitives in `components/ui/`

### Testing with Different Tenants

Use the URL parameter approach to quickly test with different Azure AD configurations:

```
http://localhost:3000/demo?clientId=tenant-a-client-id
http://localhost:3000/demo?clientId=tenant-b-client-id
```

## License

MIT
