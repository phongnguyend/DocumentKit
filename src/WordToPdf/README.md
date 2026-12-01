# Word to PDF

The same CLI / API / proxy / React 19 playground structure as `HtmlToPdf`,
using LibreOffice Writer for `.docx` and `.doc` files, or native .NET conversion with
`DocxObjectKit.Extensions.Pdf` for `.docx` files.

| Project | Purpose |
| --- | --- |
| `WordToPdf.LibreOffice.Cli` | Convert a local file from the command line |
| `WordToPdf.LibreOffice.Api` | Multipart file conversion API |
| `WordToPdf.DocxObjectKit.Api` | Native DOCX-to-PDF engine (no Office or LibreOffice required) |
| `WordToPdf.Proxy` | YARP gateway at `/libreoffice/*` and `/docxobjectkit/*` |
| `WordToPdf.Playground` | Drag/drop or browse, then view or download the PDF |

LibreOffice execution lives in the API project and is linked into its CLI. Excel and Word have independent converter implementations. Each conversion has an
isolated temporary directory and LibreOffice profile, macros disabled, a
90-second timeout, process-tree termination on cancellation, and cleanup.

## Docker Compose

To use released Docker Hub images, follow the [published-image setup](../../README.md#run-published-docker-images)
and run `docker compose -f compose.dockerhub.yaml up -d` after configuring
`DOCKERHUB_NAMESPACE` and `IMAGE_TAG` in this folder's `.env` file.
Copy `.env.sample` to `.env` if needed; `IMAGE_TAG` defaults to `latest`.
To use GitHub Container Registry (GHCR), set `GHCR_NAMESPACE=phongnguyend/documentkit`
(the lowercase GitHub owner/repository) in this folder's `.env` file, then run
`docker compose -f compose.ghcr.yaml up -d`. Set `IMAGE_TAG` to `latest`, a
release such as `1.2.3`, `branch-main` (if `main` is the default branch), or
`sha-<full-commit-SHA>`. For a fork, use its lowercase owner/repository instead.
If the packages are private, authenticate with `docker login ghcr.io` first.
This uses the same services and ports as the other Compose files. Stop it with
`docker compose -f compose.ghcr.yaml stop`; resume it with
`docker compose -f compose.ghcr.yaml start` after its first `up -d`.

The commands below build images locally.

From this directory:

```powershell
docker compose up --build -d
```

| Service | URL |
| --- | --- |
| Playground | http://localhost:8104 |
| Proxy | http://localhost:8100 |
| LibreOffice API | http://localhost:8101 |
| DocxObjectKit API | http://localhost:8102 |

The native engine Dockerfile uses `src/` as its build context; the other .NET Dockerfiles use this solution directory.
Their `Dockerfile.dockerignore` excludes local `bin/` and `obj/` output.
The LibreOffice containers include Office conversion tools; the native container includes Skia and fonts. All run as a non-root user.

## Local development

Requires .NET 11 SDK, Node.js 22.12+, npm, and LibreOffice.
Set `LIBREOFFICE_BIN` if LibreOffice is not at the standard Windows location
or available as `soffice` on PATH on Linux. Start these in separate terminals:

```powershell
dotnet build ./WordToPdf.slnx
dotnet run --project ./WordToPdf.LibreOffice.Api
dotnet run --project ./WordToPdf.DocxObjectKit.Api
dotnet run --project ./WordToPdf.Proxy
```

In `WordToPdf.Playground`, run `npm ci` and `npm run dev`, then open
http://localhost:5176. Vite forwards `/api/*` to the proxy at
http://localhost:62823, removing `/api`.
Copy `.env.sample` to `.env` to configure `WORD_TO_PDF_PROXY_URL`; use
`http://localhost:8100` for a Compose backend. Restart Vite after edits.
Docker uses Nginx forwarding to the proxy service, not the Vite environment variable.

## API

`POST /libreoffice/convert` on the proxy accepts `multipart/form-data` field
`file`, with a non-empty `.docx` or `.doc` upload up to 10 MB.
The API itself exposes `POST /convert` and `GET /health`; the proxy also has
`GET /health`. Success returns `application/pdf` with a download filename.
Invalid uploads return 400, unconvertible documents 422, missing LibreOffice
503, and conversion timeouts 504. Password-protected documents are unsupported.

```powershell
curl.exe -f -F "file=@sample.docx" http://localhost:8100/libreoffice/convert -o sample.pdf
```

## CLI

```powershell
dotnet run --project ./WordToPdf.LibreOffice.Cli -- input.docx output.pdf
```

The output path is optional (defaults to the input filename with `.pdf`).
An existing output PDF is overwritten. The CLI returns a nonzero exit code on failure.
The old nested `WordToPdf/LibreOfficeConverter` sample is replaced by these projects.

## Verification

Run `dotnet build ./WordToPdf.slnx`. In the playground, run `npm run build` and
`npm run test:e2e` (installed Google Chrome required). UI tests mock conversion
responses. For real conversion, start the Compose services and use the curl
example above with a valid document. Fonts and LibreOffice layout may differ
from Microsoft Office; install matching fonts for closest layout.

To run the live browser/API check against Docker Compose:

```powershell
$env:WORD_TO_PDF_PROXY_URL = "http://localhost:8100"
$env:WORD_TO_PDF_LIVE_TEST = "1"
npm run test:e2e
```

Run these commands from the playground directory.


### Native conversion

Select **DocxObjectKit** in the playground, or select both engines to compare their PDFs.
The native API runs on `http://localhost:62821` locally. Through the proxy:

```powershell
curl.exe -F "file=@document.docx" http://localhost:62823/docxobjectkit/convert -o document.pdf
```

It accepts non-empty DOCX uploads up to 10 MB and returns a searchable PDF.
Invalid/unsupported documents return HTTP 422; invalid size or extension returns HTTP 400.
`X-Conversion-Warning-Count` reports layout notes; the playground displays that count.
Native layout is experimental: advanced Word drawing, table and pagination features may differ.
See [DocxObjectKit limitations](../DocxObjectKit/README.md). Legacy `.doc` needs LibreOffice.

Run playground tests with `npm run test:e2e`. To include native API integration checks,
start the native API and proxy and set `WORD_TO_PDF_NATIVE_LIVE_TEST=1`.
`WORD_TO_PDF_NATIVE_URL` can override the proxy URL for those checks.
