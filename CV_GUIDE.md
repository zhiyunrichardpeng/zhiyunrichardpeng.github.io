# CV Maintenance Guide (Single Source of Truth)

All versions of Zhiyun (Richard) Peng's CV are generated from a single structured file:

- **Source of truth:** `data/cv-data.json`
- **Website CV:** `cv.html` (renders `data/cv-data.js`)
- **Editable Word CV:** `assets/cv/Zhiyun_Peng_CV.docx`
- **Downloadable PDF CV:** `assets/cv/Zhiyun_Peng_CV.pdf`

## How to Update (or Ask Antigravity Agent)

1. Edit `data/cv-data.json` (e.g., add a new paper under `publication_groups`, add an award under `awards`, or update `last_updated`).
2. Run the build script from the repository root:

```powershell
py scripts/build_cv.py
```

3. Commit and push the updated `data/cv-data.json`, `data/cv-data.js`, `assets/cv/Zhiyun_Peng_CV.docx`, and `assets/cv/Zhiyun_Peng_CV.pdf`.

## Adding a New Paper Quickly

Add an object to the appropriate group in `data/cv-data.json` under `publication_groups` (or create a new group such as `conference-papers`):

```json
{
  "date": "2027.05",
  "badge": "Accepted",
  "badge_type": "accepted",
  "authors": "Zhiyun Peng, ...",
  "title": "Paper Title Here",
  "title_url": "https://...",
  "venue": "Conference or Journal Name, 2027.",
  "metrics": "Optional IF / ranking",
  "links": [
    { "label": "PDF", "url": "https://..." },
    { "label": "Video", "url": "https://..." }
  ]
}
```
