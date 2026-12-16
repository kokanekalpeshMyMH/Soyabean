# Soyabean

Free-guide lead form, built as a Google Apps Script web app. Leads are saved to a Google Sheet.

## Pages
| File | Page |
|---|---|
| `Index.html` | The form: name, WhatsApp number, Privacy Policy tick, optional consultant tick |
| `Thanks.html` | Thank-you page: PDF download, optional questions (timeline, BHK, area) |
| `Privacy.html` | Privacy Policy |
| `Stop.html` | Unsubscribe page: deletes the person's details |
| `Code.gs` | Saves leads, serves the pages, handles unsubscribe |

## Setup
1. Create a Google Sheet and open **Extensions → Apps Script**.
2. Paste `Code.gs` into Code.gs.
3. Add each HTML file with **+ → HTML**, named exactly `Index`, `Thanks`, `Privacy`, `Stop`.
4. In `CONFIG` at the top of Code.gs, fill in `BRAND`, `GUIDE_TITLE` and `PDF_URL`.
   Leave `BROKER_NAME` and `BROKER_RERA` empty until you work with a MahaRERA-registered consultant.
5. **Deploy → New deployment → Web app**, Execute as **Me**, Who has access **Anyone**.
6. The Web app link is the form link. Unsubscribe link: form link + `?page=stop`.

## Sheet
- **Guide only**: people who only want free guides. Never share these.
- **Consultant OK**: people who ticked the optional consultant box. Share only with the consultant named on the form.
- Menu **Leads → Delete a number** removes a number from both tabs.

## After changes
**Deploy → Manage deployments → Edit → New version** (the link stays the same).
