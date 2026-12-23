# UCCE Upgrade Runbook Builder

A static web page (plain HTML, CSS and JavaScript, no build step) that builds a Word runbook (.docx) and an Excel step tracker (.xlsx) for a Cisco UCCE or PCCE upgrade. It is the web version of the ucce-upgrade-runbook skill.

## Privacy

Everything runs in your browser. Worksheets and form values are never uploaded. The only external requests are the two library scripts from public CDNs. There is no tracking. Do not put passwords, keys or SNMP strings in worksheets; the parser warns and does not copy them.

## Publish on GitHub Pages

1. Create a GitHub repository and push this folder to the main branch.
2. Open Settings, then Pages.
3. Under Build and deployment choose "Deploy from a branch", pick the main branch, and choose the root folder (or /docs if you moved the site into a docs folder).
4. Save. The site appears at https://<user>.github.io/<repo>/ after a minute or two.

The empty `.nojekyll` file tells GitHub Pages to serve the files as they are.

## Edit the content

All runbook content lives in `data/runbook.json`: upgrade types, components, integrations, placeholder tokens, open items, sections and rows, risks and contacts. Edit the file and reload. Keep the version field up to date; it shows in the page footer. Unknown values must stay as "VERIFY in Cisco docs" or a red placeholder such as <Window>.

## Test locally

The page loads `data/runbook.json` with fetch, which needs http. Opening index.html as a file does not work.

    python3 -m http.server 8000

Then open http://localhost:8000/ in Chrome, Safari or Firefox.

## Libraries (pinned)

- ExcelJS 4.4.0: https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js
- docx 8.5.0: https://unpkg.com/docx@8.5.0/build/index.js

## Files

- index.html, css/style.css, js/app.js: the page
- js/model.js: builds the runbook model from form values and data
- js/parse.js: reads server worksheets (.xlsx, .csv)
- js/docx-export.js and js/xlsx-export.js: file builders
- data/runbook.json: content
