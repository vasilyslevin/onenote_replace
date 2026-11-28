# OneNote Replace Agent Rules

Read `README.md`, `ROADMAP.md`, and the current source before editing. OneNote Replace runs locally on Windows through the OneNote desktop COM API. It changes the current page after a preview and explicit confirmation.

## v3.3 architectural invariant

Submit `<one:Outline>` elements that contain actual matches. Submit each changed outline with a minimal update. Do not submit any other page content. Do not send a full-page `UpdatePageContent` request. A full-page submission triggers OneNote QuickStyle normalization and resets manually formatted Century Schoolbook text to Calibri.

Require a white page canvas while applying an update. OneNote Dark Mode normalizes automatic text colors during programmatic writes. The display may return to dark mode after the update.

Preserve these rules:

- Preview every match and list each outline that will change.
- Create a local XML backup before applying a change.
- Preserve hyperlink destinations while changing visible link names.
- Change the matched text nodes and leave surrounding font, size, emphasis, color, and markup intact.
- Detect a page change between preview and update.
- Keep one feature per commit and one feature per branch.

## v3.4 colon color

Branch `feat/v3.4-colon-color` resets colored colons on the current page to `#000000` or automatic color on a white canvas. The feature uses minimal-outline updates. Do not rebuild the page or resubmit unrelated outlines.

## v3.5 word coloring

Branch `feat/v3.5-word-coloring` adds isolated, targeted word coloring on top of the minimal-outline engine. The feature changes selected words. Preview, backup, hyperlink preservation, and minimal DOM mutation rules apply.

## Verification

- Run the preview against a duplicated page.
- Confirm the outline list contains outlines with matches.
- Confirm the backup exists before applying a change.
- Confirm hyperlink destinations remain unchanged.
- Confirm unrelated formatting and text nodes remain byte-identical.
- Test with Century Schoolbook text and a white canvas.
- Do not push without owner approval.
