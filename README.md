# TaxFill

TaxFill prepares monthly figures for North Carolina sales and use tax and Wake County prepared food and beverage tax.

Open [TaxFill on GitHub Pages](https://anandcpm.github.io/taxfill/) or open `index.html` locally.

Enter your business name, reporting month, net sales, and three tax amounts. Review the totals, then print or download an Excel workbook. The References section links to filing portals and tax rates.

Calculations and Excel exports run in your browser. GitHub Actions publishes the site on pushes to `main`.

## Link previews

The initial HTML head contains the canonical URL, Open Graph tags, Twitter Card tags, and icons. The Pages workflow copies `assets/*.png` alongside the app. The 1200 × 630 preview uses illustrated forms and contains no user data.

After deployment, check that the [preview image](https://anandcpm.github.io/taxfill/assets/og-image.png) opens in a private browser window. Share the public site URL and look for the TaxFill name, headline, and blue and gold artwork.

- **iMessage** — Send the link in a new conversation and wait for the preview.
- **WhatsApp** — Paste the link into a chat and wait for the card before sending.
- **Slack** — Post the link in a test channel with link previews enabled.
- **LinkedIn** — Inspect the URL in [Post Inspector](https://www.linkedin.com/post-inspector/) to refresh the preview.

Platforms may cache earlier previews or crop the image differently.

## Reuse across Anew sites

Copy the metadata block and asset copy step. Confirm each site's public URL in its deployment settings, including any base path. Replace the brand, title, description, alt text, and all absolute URLs. Supply a 1200 × 630 `og-image.png`, 64 × 64 `favicon.png`, and 180 × 180 `apple-touch-icon.png` in `assets/`. Keep the logo and headline inside the centered square and use illustrative data only.
