# PDF Toolkit

A simple offline desktop app (Python + Tkinter) for common PDF tasks.

## Features
- Merge PDF
- Split PDF
- PDF to Word (tables kept as tables, text formatting preserved)
- PDF to Excel (tables detected, non-table text included, one sheet per PDF)
- Word to PDF
- Excel to PDF

## Installation
```bash
git clone https://github.com/<your-username>/<your-repo>.git
cd <your-repo>
pip install -r requirements.txt
python pdf_toolkit.py
```

## requirements.txt
```
pypdf==6.14.2
reportlab==5.0.0
python-docx==1.2.0
openpyxl==3.1.5
pdfplumber==0.11.10
```

## Pushing to GitHub

**First-time setup**
```bash
git init
git add .
git commit -m "Initial commit: PDF Toolkit"
git branch -M main
git remote add origin https://github.com/<your-username>/<your-repo>.git
git push -u origin main
```

**Pushing later changes**
```bash
git add .
git commit -m "Describe your change"
git push
```

**Useful checks**
```bash
git status          # see changed files
git log --oneline   # view commit history
git remote -v       # confirm the remote URL
```

> Create the empty repository on GitHub first (without a README or .gitignore), otherwise the first push may be rejected.

Suggested `.gitignore`:
```
__pycache__/
*.pyc
build/
dist/
*.spec
venv/
```

## Author
Developed by sudipshrestha
