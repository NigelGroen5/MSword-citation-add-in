# Citation Assist Word Add-in (MVP)

Microsoft Word add-in (Office.js + React) for analyzing selected text and linking it to citation results from a backend service.

## What this does

- Reads the current Word selection
- Sends selected text to `/analyze`
- Highlights selected text in Word
- Adds a citation comment in the document
- Shows citations in the task pane
- Lets you click a citation to re-select the linked text

## Tech stack

- Office.js
- React + TypeScript
- Fluent UI
- Webpack dev server
- Express proxy (`proxy.js`)

## Prerequisites

- Node.js 18+
- npm
- Microsoft Word (Web or Desktop)
- Office add-in dev certs (installed automatically by Office add-in tooling when needed)

## Install

```bash
npm install
```

## Run locally (recommended)

Use two terminals.

Terminal 1: run the React/Office dev server

```bash
npm run dev-server
```

Terminal 2: run the API proxy

```bash
node proxy.js
```

The proxy forwards `http://localhost:3001/api/*` to:

`https://citation-service-759083008215.us-east1.run.app/*`

## Launch the add-in

```bash
npm start
```

This runs Office add-in debugging and sideloads `manifest.xml`.

## Useful scripts

- `npm run dev-server` - start webpack dev server on `https://localhost:3000`
- `npm run build:dev` - development build
- `npm run build` - production build
- `npm start` - sideload add-in with Office add-in tooling
- `npm stop` - stop debugging/sideloading session
- `npm run validate` - validate `manifest.xml`

## API contract used by the add-in

- `GET /health`
- `POST /analyze`

Example analyze request body:

```json
{
  "text": "on-call security lead within 15 minutes",
  "document_id": "trustops-handbook-v1",
  "user_id": "candidate_1"
}
```

## Troubleshooting

- If Analyze fails, confirm both servers are running:
  - `https://localhost:3000` (task pane)
  - `http://localhost:3001` (proxy)
- If Word cannot load the add-in, run:

```bash
npm run validate
```

- If TLS/cert issues appear on localhost, re-run the Office add-in dev tooling (`npm start`) so cert setup can complete.

## Notes

- Citation mappings are session-memory only (not persisted).
- Backend authentication is not part of this MVP.
