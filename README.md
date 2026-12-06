# visexcel

visexcel is a React + TypeScript Excel task pane add-in. It reads the active cell selection with Office.js, infers a chart recommendation, previews it with Chart.js, and creates an editable native Excel chart from that same selection.

## Requirements

- Node.js 20 or newer and npm
- Microsoft Excel for Windows with Office Add-ins enabled
- Internet access for npm packages and Microsoft's hosted Office.js runtime

## Setup and run

Open PowerShell in this folder and run:

```powershell
npm install
npm run validate:manifest
npm start
```

`npm start` serves the task pane over HTTPS on port 3000 and uses `office-addin-debugging` to sideload `manifest.xml` into desktop Excel. Trust the local development certificate if prompted. In Excel, select a range with at least one numeric series, then choose **Home → VizExcel → Visualize data**. The task pane refresh button rereads the current selection. Use **Generate chart in Excel** to insert a native chart on the active worksheet.

## Make a package for someone else

Excel web add-ins cannot run as a self-contained ZIP: Excel reads a manifest, then loads the task pane from an HTTPS website. The recipient does not need Node.js or this source project, but the task pane website must stay deployed. Microsoft documents that Office Add-in source locations are HTTPS URLs, not local file paths.

The included GitHub Actions workflow builds and deploys the task pane to GitHub Pages and creates a ZIP with a production manifest. First create an empty GitHub repository for the project, then from this folder:

```powershell
git init -b main
git add .
git commit -m "Prepare VizExcel add-in"
git remote add origin https://github.com/YOUR-ACCOUNT/YOUR-REPOSITORY.git
git push -u origin main
```

Replace the remote URL with the repository you created. Then:

1. In the repository, open **Settings → Pages** and set the source to **GitHub Actions**.
2. Let the **Build and deploy VizExcel** workflow complete. Download its `VizExcel-Excel-Add-in` artifact from the workflow run. That ZIP is the file you can send.
3. The recipient extracts the ZIP, opens Excel, chooses **Home → Add-ins → More Settings → Upload My Add-in**, and uploads `manifest.xml` from the extracted folder.

For a non-GitHub HTTPS host, build and create the same installer ZIP in PowerShell:

```powershell
npm install
npm run package:release -- -BaseUrl "https://your-host.example/vizexcel"
```

This creates `release/VizExcel-Excel-Add-in.zip`, with the manifest already pointing at that HTTPS address. Publish the included `release/web` files at the matching URL before distributing the ZIP. A ZIP by itself cannot host the task pane.

## Project structure

```text
manifest.xml                 Excel host, ribbon button, and task pane URL
index.html                   Task pane entry and Office.js runtime
src/
  App.tsx                     Task pane interface and Office selection lifecycle
  components/ChartPreview.tsx Chart.js preview
  services/excel.ts           Office.js selection read and native chart insertion
  utils/analyze.ts            Header, type, missing value, and recommendation rules
  types.ts                    Shared data and chart types
  styles.css                  Task pane styling
```

## Supported charts and behavior

- Category plus number: grouped column or bar; a small set of non-negative categories may recommend pie.
- Date plus number: line.
- Two numeric variables without a category: scatter.
- Multiple numeric series: grouped column, with manual line/bar alternatives.
- Missing values are ignored in type detection and rendered as gaps for numeric series.
- Selections without numeric data or with only one cell show a recoverable explanation.

Charts use the selected range itself, so the result remains editable and linked to the workbook data. Chart titles, series accent color, and legend visibility can be customized before insertion. No sample spreadsheet data is embedded in the workflow.

## Exact dependency setup

The dependencies are declared in `package.json`; `npm install` installs them. The main packages are `react`, `react-dom`, `chart.js`, `react-chartjs-2`, `@types/office-js`, `vite`, `typescript`, `office-addin-dev-certs`, `office-addin-debugging`, and `office-addin-manifest`. The Office.js runtime loads from Microsoft's hosted Office.js URL in `index.html`.
