# ChurchTools Agenda Export

This ChurchTools extension exports a selected event agenda to a downloadable Microsoft Word document.

It provides:

- A configurable 30-day or custom event date range.
- A list containing only events that have agendas.
- Optional service-group notes.
- An option to include or exclude items marked as before the event.
- Per-browser saved export preferences.
- Direct `.docx` downloads.

## Getting Started

### Prerequisites

-   Node.js 20.19+ or 22.12+ (Node.js 24 LTS recommended)
-   npm or yarn

### Installation

1. Clone the repository
2. Install dependencies:
    ```bash
    npm install
    ```

### Optional: Using Dev Container

This project includes a dev container configuration. If you use VS Code with the "Dev Containers" extension, you can:

1. Clone the repository
2. Open it in VS Code
3. Click the Remote Indicator in the bottom-left corner of VS Code status bar
4. Select "Reopen in Container"

The container includes the tools mentioned in the prerequisites pre-installed and also runs `npm install` on startup.

## Configuration

Copy `.env-example` to `.env` and use `ct-agenda-export` as `VITE_KEY`.

In the `.env` file, configure the necessary constants for your project. This file is included in `.gitignore` to prevent sensitive data from being committed to version control.

## Development and Deployment

### Development Server

Start a development server with hot-reload:

```bash
npm run dev
```

> **Note:** For local development, make sure to configure CORS in your ChurchTools
> instance to allow requests from your local development server
> (typically `http://localhost:5173`).
> This can be done in the ChurchTools admin settings under:
> "System Settings" > "Integrations" > "API" > "Cross-Origin Resource Sharing"
>
> If login works in Chrome but not in Safari, the issue is usually that Safari has stricter cookie handling:
> - Safari blocks `Secure; SameSite=None` cookies on `http://localhost` (Chrome allows them in dev).
> - Safari also blocks cookies if the API is on another domain (third‑party cookies).
>
> **Fix:**
> 1. Use a Vite proxy so API calls go through your local server (`/api → https://xyz.church.tools`). This makes cookies look first‑party.
> 2. Run your dev server with **HTTPS**. You can generate a local trusted certificate with [mkcert](https://github.com/FiloSottile/mkcert).
>
> With proxy + HTTPS, Safari will accept and store cookies just like Chrome.

### Building for Production

To create a production build:

```bash
npm run build
```

### Preview Production Build

To preview the production build locally:

```bash
npm run preview
```

### Deployment

To build and package your extension for deployment:

```bash
npm run deploy
```

This command will:

1. Build the project
2. Package it using the `scripts/package.js` script

You can find the package in the `releases` directory.

## API

The extension uses:

- `GET /events`
- `GET /events/{eventId}/agenda`
- `GET /servicegroups`

Types are documented in [src/utils/ct-types.d.ts](./src/utils/ct-types.d.ts).

## Usage

1. Choose a date range.
2. Load the matching events.
3. Select an event.
4. Select the service groups whose notes should appear.
5. Choose whether items before the event should be included.
6. Download the Word document.

## Attribution

This implementation is based on the behavior of [ChurchToolsAgendaZuWord](https://github.com/bensteUEM/ChurchToolsAgendaZuWord), which is provided under CC-BY-SA 2.0.

## Support

For questions about the ChurchTools API, visit the [Forum](https://forum.church.tools).
