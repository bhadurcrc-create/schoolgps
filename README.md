# Student Details Directory (UDISE: 19121105005 | 2026-27)

Interactive HTML directory generated from `19121105005_Students_Details 2026-27.xlsx` and configured for **GitHub Pages**.

## Repository Structure

```text
├── .github/workflows/pages.yml               # GitHub Actions workflow to build & deploy to GitHub Pages
├── 19121105005_Students_Details 2026-27.xlsx # Source student data workbook
├── build.py                                  # Regenerates index.html from the Excel workbook
├── index.html                                # Standalone interactive HTML dashboard/table
└── README.md
```

## Quick Start (GitHub & GitHub Pages)

1. Create a new repository on GitHub (for example, `student-details-19121105005`).
2. Initialize Git and push your files to the `main` branch:
   ```bash
   git init
   git add .
   git commit -m "Add student details HTML dashboard and GitHub Pages workflow"
   git branch -M main
   git remote add origin https://github.com/<YOUR-USERNAME>/<YOUR-REPO>.git
   git push -u origin main
   ```
3. In your GitHub repository, go to **Settings > Pages**, and under **Build and deployment > Source**, select **GitHub Actions**.
4. Whenever you push an updated Excel file to `main`, GitHub Actions automatically rebuilds `index.html` and publishes it.

## Local Preview & Rebuild

To regenerate `index.html` locally after editing the `.xlsx` file:

```bash
pip install openpyxl
python build.py
```

Open `index.html` in any browser to search, filter, sort, export filtered CSVs, or print/save as PDF.
