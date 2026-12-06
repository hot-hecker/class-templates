# Class Template Portal

A mobile-friendly, 100% browser-based portal so **1 person** sets up a project template once (`.pdf`, `.jpg`, or `.docx`) and **65 people** just fill in their details on phone or desktop and download their ready-to-submit file.

## Files
- `index.html` + `app.js`: **Student Fill Portal** — pick a project, fill details (Name, Roll No, Photo, etc. auto-saved in `localStorage`), see live preview, and download `.pdf` or `.docx`.
- `mapper.html` + `mapper.js`: **Maintainer Visual Field Mapper** — upload sir's `.pdf` or `.jpg`/`.png`, drag boxes over each blank field, and export the JSON config.
- `templates/index.json`: Registry of active class templates.

## How the 1 Maintainer Publishes a New Template

### Case A: Sir sends `.pdf` or `.jpg` / `.png`
1. Open `mapper.html` in your browser.
2. Upload sir's `.pdf` or `.jpg`.
3. Drag boxes over each blank (`name`, `roll_no`, `photo`, `signature`, etc.) and set each field's label, type (`text`, `date`, `image`), and font size.
4. Copy the generated JSON, put sir's file in `templates/`, and add the JSON object to `templates/index.json`.

### Case B: Sir sends `.docx`
1. Open sir's `.docx` in Word / LibreOffice and replace blanks with `{{name}}`, `{{roll_no}}`, `{{project_title}}`, etc.
2. For image placeholders (like a photo or signature), insert a dummy image and set its **Alt Text** to `{{photo}}` or `{{signature}}`.
3. Put the `.docx` in `templates/` and add its entry to `templates/index.json` (or students can upload it directly via the local `.docx` loader).

## Hosting Free for 65 People
Because everything runs in the browser with zero backend:
- **Netlify Drop / Vercel / GitHub Pages:** Upload this folder and share the URL in your class WhatsApp group.
- **Local testing:** Double-click `index.html` (the built-in demo works even over `file://`), or serve the folder with any static server (`npx serve .` or VS Code Live Server).
