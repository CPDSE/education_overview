# SDU Pharmacy Programme — Course Overview

Interactive course overview for the Bachelor of Pharmacy programme at the University of Southern Denmark (SDU), showing the integrated data science elements across all semesters.

**Live page:** https://cpdse.github.io/education_overview/

## What it shows

- All 6 semesters with courses laid out in a grid
- SDU primary data-science categories per course, shown as colored, filterable badges
- Course header colours represent course categories, separately from the data-science badge colours
- Course-specific data-science details and links to available course materials
- Subtle course-category colours, with optional legend and filters under “Show course categories and filters”; closing it clears those filters

## Developed by

[Center for Pharmaceutical Data Science Education (CPDSE)](https://www.cpdse.dk)

## Build and deploy

Edit the SDU sheets in `Pharma_DS_Course_Overview.xlsx`, then run `python build.py` with `openpyxl` installed to regenerate `index.html`.

Pushes to `main` run the GitHub Actions workflow, which rebuilds the page and deploys it to GitHub Pages.
