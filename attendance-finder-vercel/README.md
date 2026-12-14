# Attendance Finder HR — Modular Vercel app

## Files
- `index.html`: full original page structure and UI markup
- `css/app.css`: original stylesheet separated from the HTML
- `js/main.js`: app startup and visible load-error handling
- `js/attendance-core.js`: original attendance calculations, processing, and Excel exports

## Deploy
Import this repository into Vercel as a static project. No build step is required; output directory is `.`.

## Notes
The app uses the XLSX style library via jsDelivr, so an internet connection is required in the browser. The app's current source does not include secure multi-user login/password management.
