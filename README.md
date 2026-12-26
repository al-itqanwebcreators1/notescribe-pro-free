# NoteScribe Pro — Free browser OCR

This is a static website. It does not need a Node.js server, Google Cloud account, API key, or paid OCR subscription.

## What it does

- Batch upload of photos from a phone or computer.
- Arabic and English OCR using Tesseract.js in the browser.
- Editable OCR text for proofreading.
- DOCX export for editable text.
- Original-page PDF export that embeds the source images and retains their visible drawings/layout.
- Editable-text PDF via the browser print dialog (choose **Save as PDF**).

## Run it

Open `index.html` in a modern browser while connected to the internet. The OCR engine and language data are loaded from public CDNs the first time. Your images are processed locally in your browser; they are not sent to a hosted OCR API.

For best compatibility, host the folder as a static website rather than opening the file directly.

## Free hosting with Cloudflare Pages

1. Create a GitHub account and a **public** repository named `notescribe-pro-free` (this project contains no secret keys).
2. Upload the contents of this folder to the repository root. Ensure `index.html`, `app.js`, and `style.css` are at the top level.
3. Create a Cloudflare account at https://dash.cloudflare.com/.
4. Open Workers & Pages, choose **Create application** → **Pages** → **Connect to Git**.
5. Select your GitHub repository.
6. For framework preset choose **None**. Leave the build command empty. Set the build output directory to `/` if accepted, or `.` depending on the dashboard prompt.
7. Deploy. Cloudflare will provide a `*.pages.dev` address.

Cloudflare's free plan and quotas can change; check the current plan details before relying on it for a public service.

## Important limitations

- "Unlimited" uploads cannot be guaranteed: the practical limit is the available memory, processing power, browser stability, and storage on the device. This app processes images one by one to reduce memory use.
- OCR accuracy is not 100%. Printed text usually performs better than handwriting. Faint, skewed, low-resolution pages, unusual handwriting, tables and complex page layouts can cause errors.
- Tesseract language data is downloaded from the internet and cached by the browser. First use may be slow; keep the page open and online until language data finishes downloading.
- Arabic and English OCR is supported, but exact mixed-direction formatting can need manual correction.
- Word export contains editable recognized text. It does not turn photographed drawings into editable Word shapes.
- Original-page PDF preserves the photo's appearance, including drawings and margins, but the content remains an image rather than editable text.
- Editable-text PDF uses the browser print dialog. Choose "Save as PDF" in the print destination.
- This starter has no user accounts or cloud file storage. Since OCR runs locally, the photos are not stored on a server by this app.
