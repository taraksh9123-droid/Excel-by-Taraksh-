# Excel Flow

Excel Flow is a browser-based spreadsheet with formulas, charts, formatting tools, and a workbook-aware AI agent that calls Groq through a Cloudflare Worker. The chat accepts up to three JPEG, PNG, or WebP images (4 MB each).

## Groq via Cloudflare Worker

The Worker keeps the Groq API key out of the public GitHub Pages app. It reads the key from a Cloudflare Worker secret and forwards chat requests to Groq.

1. Create a new, active Groq API key. A revoked key cannot be re-enabled by Cloudflare.
2. In Cloudflare, open **Workers & Pages** → **Create application** → **Start with Hello World!**. Name the new Worker `wordflow`; do not edit `mute-bar-a279`.
3. Open the new Worker’s code editor, replace the sample with the contents of `worker.js`, and deploy it.
4. In the new Worker’s **Settings** → **Variables and Secrets**, add:
   - A text variable named `ALLOWED_ORIGINS` with value `https://taraksh9123-droid.github.io,http://localhost:8000`.
   - A secret named `GROQ_API_KEY` with your new Groq key. Do not put this key in `index.html`, JavaScript, or Git.
5. Save/deploy the Worker settings. Copy its `workers.dev` URL, for example `https://wordflow.<your-subdomain>.workers.dev`.
6. Confirm the Worker URL matches the value in `index.html` (`https://wordflow.tarakshchoudhary.workers.dev/v1/chat/completions`); update it if Cloudflare assigned a different URL, then publish the updated static site.
7. Test `https://YOUR-WORKER-URL/health`, then try the **AI** button on your site.

The Worker URL is public, and CORS origin checks do not prevent direct requests. Set a rate limit for the Worker and monitor Groq usage. Never share the Groq key in chat or commit it to the repository.

## Search visibility

The app includes a descriptive page title, search/social metadata, `SoftwareApplication` structured data, and `robots.txt`. After deploying it to a public HTTPS URL:

1. Add the deployed site to Google Search Console.
2. Verify ownership using the existing Google verification file.
3. Request indexing for the homepage.
4. Add a sitemap in Search Console if the site grows beyond this single page.

Search rankings and AI Overview inclusion are determined by Google and cannot be guaranteed by metadata alone.

## Tests

Install the test dependencies and Chromium once, then run the workbook browser tests:

```sh
npm ci
npx playwright install chromium
npm test
```

Author
Taraksh Choudhary
