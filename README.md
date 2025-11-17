## ICP Classifier - Static Web App

This repo hosts a static, client-side ICP Prospect Classifier. Upload an `.xls`/`.xlsx` and it computes summary metrics, charts, and suggested GTM motions entirely in the browser (no backend).

### Local usage
Open `index.html` in your browser and upload your Excel sheet.

### Deploy to GitHub + Vercel (no build step)
1) Push this folder to the GitHub repo `hari8g/icpclassifier`:
```bash
cd /Users/harig/Desktop/icp_classifier_app
git init
git add .
git commit -m "feat: add static ICP classifier app"
git branch -M main
git remote add origin https://github.com/hari8g/icpclassifier.git
git push -u origin main
```

2) In Vercel:
- New Project → Import GitHub → select `hari8g/icpclassifier`.
- Framework preset: “Other”.
- Build command: leave empty (none).
- Output directory: `.` (project root).
- Environment variables: not needed.
- Deploy.

3) Use the generated URL; you can set a custom domain later in Vercel.

### Notes
- Parsing uses SheetJS (via CDN), charts use Chart.js (via CDN). The app is fully static.
- Expected columns (logical names): `companyName, segment, priorityTier, meddicTotal, icpScore, estimatedCurrentCloudMRR, managedServicesARR, condenseARR, gmAssumption, cacEstimate`. Missing values are handled with fallbacks.

### License
MIT


