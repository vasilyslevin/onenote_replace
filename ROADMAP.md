# OneNote Replace Feature Plan

OneNote Replace preserves rich-text formatting through minimal-outline updates. Each feature ships on its own branch and commit.

## v3.3 invariant

The engine submits `<one:Outline>` elements that contain actual matches and submits no other page content. A full-page `UpdatePageContent` call is prohibited because OneNote applies QuickStyle normalization to the full page and can replace Century Schoolbook with Calibri. The engine also requires a white canvas because OneNote Dark Mode normalizes automatic text colors during a write.

Preview, local XML backup, hyperlink-destination preservation, page-change detection, and minimal DOM mutation remain release gates.

## v3.4 colon color

Branch: `feat/v3.4-colon-color`

Reset colored colons on the current page to `#000000` or automatic color on a white canvas. Apply the change through minimal-outline updates. Preserve surrounding paragraph formatting and hyperlink data.

Status: implemented. `Reset-ColonColorsInMarkup` rewrites the color declaration of the enclosing span, `Get-ColonColorAnalysis` routes the change through the shared minimal-outline engine, and `Assert-MinimalUpdatePayload` refuses a full-page payload before the write. The UI exposes **Preview colon colors** and **Reset colon colors** with an automatic color option.

Acceptance checks:

- Preview identifies each colon change and its outline. Covered by the colon preview counts.
- The apply step submits no full-page content update. Covered by the payload validator tests.
- The backup exists before the write. Covered by the backup test.
- A Century Schoolbook page retains its font after the update. Covered by the style preservation test.
- Hyperlink destinations remain unchanged. Covered by the hyperlink preservation test.

Test command: `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tests\Test-Engine.ps1`

## v3.5 word coloring

Branch: `feat/v3.5-word-coloring`, branched from `feat/v3.4-colon-color`

Add isolated word coloring on top of the minimal-outline engine. The feature changes the selected words and leaves adjacent runs, paragraph styles, and hyperlink destinations intact.

Status: implemented. `Add-WordColorInMarkup` wraps each matched word in its own span inside the existing text run, and `Get-WordColorAnalysis` routes the change through the same engine as replace and colon reset. The UI exposes **Preview word color** and **Color words** with a `#RRGGBB` field. The executable metadata version is 3.5.0.

Acceptance checks:

- Preview lists the selected words and target outlines. Covered by the word preview counts.
- Apply changes no unrelated text. Covered by the adjacent run test.
- The page retains Century Schoolbook and existing emphasis. Covered by the style preservation test.
- The backup and preview gates remain active. Covered by the backup and canvas tests.
- The feature lands as one isolated commit on its branch.

Test command: `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tests\Test-Engine.ps1`

## Release sequence

Merge v3.4 after its colon color test pass. Branch v3.5 from the updated minimal-outline engine. Keep the v3.3 invariant tests in both branches.
