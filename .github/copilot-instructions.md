# DocuMapper - Copilot Instructions

Web application that maps Excel data to Word templates and generates one document per row.

## Project Structure

- **src/server.js**: Express server, file uploads (multer), routes and download cleanup
- **src/controllers/excelController.js**: Parses Excel files
- **src/controllers/wordController.js**: Extracts placeholders from Word templates and stores templates temporarily
- **src/controllers/mappingController.js**: Generates documents and the DOCX/PDF ZIP files
- **public/**: Frontend in plain HTML, CSS and JavaScript, served by Express (no build step)

## Development Commands

Requires Node.js 18.12+ and the pnpm version set in `packageManager` (`package.json`).

```bash
pnpm install --frozen-lockfile
pnpm start       # http://localhost:3000 (or PORT)
pnpm audit
```

Use pnpm only: add packages with `pnpm add <package>`, commit `pnpm-lock.yaml`, and do not create `package-lock.json`.

## Key Technologies

- **Backend**: Node.js (JavaScript ES modules), Express, multer, exceljs, docxtemplater, pizzip, archiver
- **PDF conversion**: ConvertAPI, configured with the `CONVERT_API_SECRET` environment variable (never commit it)
- **Frontend**: HTML, CSS, JavaScript and Bootstrap (CDN)

## API

- `POST /api/excel/parse`
- `POST /api/word/extract-variables`
- `POST /api/mapping/generate`
- `POST /api/mapping/download-all-docx`
- `POST /api/mapping/download-all-pdf`
- `GET /api/download/:filename`
- `GET /api/health`
