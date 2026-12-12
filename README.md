# ToolNest

Free online tools. Zyada tar tools browser me chalte hain. Kuch tools ko backend server chahiye.

## Folder

```
index.html        website (frontend)
server/           backend (Node.js + Express)
Dockerfile        server ko LibreOffice, qpdf, ffmpeg, ghostscript ke saath chalane ke liye
setup.sh          Codespaces / Ubuntu par ek baar chalane wali setup script
netlify.toml      Netlify par server ka code chhupane ke liye
```

## Server wale tools

| Tool | Endpoint | Program |
|---|---|---|
| Word / Excel / PPT to PDF | `POST /api/office-to-pdf` | LibreOffice |
| PDF Password lagao / hatao | `POST /api/pdf-lock`, `/api/pdf-unlock` | qpdf |
| Compress PDF (server method) | `POST /api/compress-pdf` | Ghostscript |
| PDF Enhancer (scan saaf + OCR) | `POST /api/pdf-enhance` | poppler + ImageMagick + tesseract |
| Video Compressor | `POST /api/video-compress` | ffmpeg |
| GIF Maker | `POST /api/gif` | ffmpeg |
| URL Shortener | `POST /api/shorten`, `GET /s/:code` | SQLite |

`GET /api/health` batata hai kaun sa program server par installed hai.

## GitHub Codespaces me test

1. Repo me **Code → Codespaces → Create codespace on main**.
2. Zip upload kiya ho to terminal me: `unzip -o toolnest-backend.zip`
3. Ek baar setup (5-10 minute): `bash setup.sh`
4. Server chalao: `cd server && npm start`
5. Port **3000** ka popup aaye to **Open in Browser**. Site yahi se khulegi aur sab tools chalenge.
6. Kaam khatam hote hi Codespace **Stop** kar do (free hours bachte hain).

## Live karna (Docker)

Railway, Render ya kisi VPS par repo connect karo. Wo `Dockerfile` khud pakad lete hain.

- Kam se kam **1 GB RAM** rakho (LibreOffice aur ffmpeg ke liye). 2 GB better.
- URL Shortener ke links `/data` me save hote hain. Platform par **volume** mount karo `/data` par, warna redeploy par links ud jayenge.
- Local Docker test: `docker build -t toolnest .` phir `docker run -p 3000:3000 -v toolnest-data:/data toolnest`

## Netlify (frontend) + alag backend

Agar site Netlify par hai aur backend kahin aur:

1. `index.html` me `window.TOOLNEST_API = '';` dhundo aur backend ka link likho, jaise `'https://toolnest.up.railway.app'`.
2. Backend ke environment me `ALLOWED_ORIGINS=https://aapki-site.netlify.app` set karo.
3. Short links backend ke domain par bante hain. Apna domain chahiye to `PUBLIC_URL` set karo.

## Settings (environment variables)

| Name | Matlab | Default |
|---|---|---|
| `PORT` | server port | 3000 |
| `ALLOWED_ORIGINS` | kaun si sites API use kar sakti hain (comma se alag) | sab |
| `PUBLIC_URL` | short links ka base URL | request se |
| `DATA_DIR` | SQLite file ka folder | `server/data` |
| `TRUST_PROXY` | server ke aage kitne proxy hain | 1 |
| `OFFICE_CONCURRENCY`, `MEDIA_CONCURRENCY` | ek saath kitne jobs | 1, 1 |

## Limits

Word/Excel/PPT 30 MB, PDF 50 MB, Video Compressor 200 MB, GIF video 100 MB. Har IP par 15 minute me 20 conversions. Uploaded files kaam ke baad delete ho jati hain.

## Browser wale naye tools (server nahi chahiye)

- **PDF to PPT**: har page ek slide (image). Slide ka text edit nahi hota.
- **PDF to Excel**: text wali PDF ki tables .xlsx me. Scanned PDF ke liye pehle OCR. Complex ya merged tables me result check kar lena.

## Abhi bhi "Soon"

Plagiarism Checker (internet search API chahiye) aur saare AI tools.
