# Ambuja / ACC Black Friday Sale landing page

Static site (HTML/CSS/JS, no build step). Open `index.html` or deploy the folder to any static host.

## Pending from client
| Item | Where to drop it |
|---|---|
| Approved KV | `assets/kv.jpg` (desktop, 4:5) and `assets/kv-mobile.jpg` |
| Logos | `assets/logo-ambuja.png`, `assets/logo-acc.png` (text fallback shows until added) |
| API endpoint | `config.js` > `apiUrl` (blank = demo mode, submission simulated) |
| Final T&C | `index.html`, `#terms-content` (placeholder text now) |
| Offer end date | `config.js` > `offerEndsAt` (drives countdown; `""` hides it) |
| Domain | Deploy folder as-is |

## Form payload
`POST multipart/form-data` to `apiUrl`: `name`, `phone` (10 digits), `product` (`ACC Gold Water Shield` | `Ambuja Kawach`), `quantity`, `billNo`, `bill` (file), `submittedAt`, `source`.
Expected response: JSON with optional `referenceId` (shown to user). Non-2xx with `{message}` shows an error.

## Notes
- Phone validated as Indian mobile (6-9 start, 10 digits); +91/0 stripped on paste.
- Bill images auto-resized to 2000px JPEG in browser to speed up mobile uploads. PDF/HEIC accepted as-is, max 10 MB.
- Honeypot field for basic bot filtering. Server must still validate everything and dedupe bill numbers.
