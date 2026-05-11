# Bidgely Rate Model Generator

A browser-based tool that converts utility tariff PDFs into colour-coded, Bidgely-compatible Excel rate models using Claude AI.

## Features
- Bidgely-branded UI with clean modern design
- PDF upload (drag & drop or browse)
- Claude AI extracts all rate components automatically
- Full colour-coded Excel output matching Bidgely format
- Freeze panes, merged headers, correct column widths
- Admin settings page for API key, model, and prompt config
- 100% client-side — no server, no database

## Deploy to GitHub Pages
1. Push this repo to a public GitHub repository
2. Go to Settings > Pages > Source: main / (root) > Save
3. Visit https://YOUR_USERNAME.github.io/rate-model-app

## Usage
1. Open Admin Settings, paste your Anthropic API key
2. Go to PDF to Excel tab, upload a tariff PDF
3. Click Generate Excel Rate Model
4. Download your colour-coded Excel file

## Tech Stack
- Vanilla HTML/CSS/JS (no build step)
- Anthropic Claude API
- ExcelJS for colour Excel generation
- PDF.js for PDF text extraction
