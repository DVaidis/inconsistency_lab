# Inconsistency Lab

Website of the Inconsistency Lab (D. C. Vaidis) — https://dvaidis.github.io/inconsistency_lab/

Bilingual EN/FR static site, hosted on GitHub Pages. **The content comes from a Google Doc**
(link in `generateur/google-doc.txt`): edit the Doc, not the HTML.

- `.github/workflows/site.yml` — every hour, on each push, or on demand (Actions › « Mise à jour du site » › Run workflow): downloads the Doc, builds the pages, publishes them if something changed.
- `generateur/build_site.py` — reads the Doc (only its tables) and writes the pages (`index.html`, `vaidis.david.html`, one `nom.prenom.html` per member, `publications.html`). Python standard library only.
- `generateur/contenu-secours.docx` — content used when no Doc link is set.
- `assets/style.css` — design · `assets/site.js` — language switch, Bluesky feed, publications (OpenAlex), contact form (Web3Forms) · `assets/img/` — logos, favicons, optional team photos.

Local build: `python3 generateur/build_site.py --docx file.docx --out _site`

Code: MIT licence (see `LICENSE`). Texts, logos and images: © D. C. Vaidis.
