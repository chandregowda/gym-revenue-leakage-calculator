# Gym Revenue Leakage Calculator

A premium, responsive Vue 3 + Vite + Tailwind CSS lead magnet for independent gym and fitness studio owners.

## Live website
https://chandregowda.github.io/gym-revenue-leakage-calculator/

## Features
- Live estimate of potential additional first-month membership revenue from enquiry conversion and renewals.
- Interactive Chart.js comparison of the two opportunity areas.
- Excel input-template download and Excel/CSV import.
- Downloadable PDF revenue report.
- Responsive layout for desktop and mobile.
- Calculations run in the browser; no gym financial inputs are sent to a server.

## Run locally
Requires Node.js 20+ and npm.

```bash
npm install
npm run dev
```

## Production build
```bash
npm run build
npm run preview
```

## Deployment
A GitHub Actions workflow in `.github/workflows/deploy.yml` builds the Vite app and deploys `dist/` to GitHub Pages on every push to `main`.

The Vite config sets the repository base path and registers `@vitejs/plugin-vue` and `@tailwindcss/vite`.

## Estimate disclaimer
The result estimates additional first-month membership revenue using the target rates supplied by the gym owner. The annualised figure multiplies that monthly estimate by 12 for illustration only. These values are not guaranteed revenue, recurring revenue or profit forecasts.
