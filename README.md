# Excel Tracer

An Excel add-in for tracing formulas. It runs on Windows, Mac and the web.

**What version 1 does**
- **Precedents and dependents:** lists a cell's direct inputs (precedents) or the cells that use it (dependents). Each entry shows the address, the value and the formula.
- **Large ranges:** a range of up to 30 cells is listed cell by cell. A larger range appears as one block.
- **Other sheets:** inputs on other sheets are tagged and counted.
- **Arrows:** drawn from each input cell to the traced cell. The arrowheads stop at the cell border.
- **Highlights:** the traced cell and each input cell get a coloured outline with no fill, so you can still click the cell underneath. The add-in never changes cell formatting.
- **Navigation:** use ↑/↓ to move through the list. Press Enter to go to a cell and trace from there, and Backspace to go back. Click an entry to go to it without retracing.
- **Follow selection:** an option that retraces automatically whenever you select a different cell.
- **Keyboard shortcuts:**

| Shortcut (Windows) | Shortcut (Mac) | Action |
|---|---|---|
| Ctrl+Alt+P | Cmd+Option+P | Trace precedents |
| Ctrl+Alt+D | Cmd+Option+D | Trace dependents |
| Ctrl+Alt+X | Cmd+Option+X | Clear arrows and highlights |

All arrows and highlights are shapes whose names start with `XTR_`. **Clear** removes them from every sheet. If you save the file while arrows are showing, they are saved with it, so clear them before sending a file on.

## Hosting
The add-in's files are served by GitHub Pages from the `main` branch, root folder, at `https://kennethkwek-prog.github.io/excel-tracer/`.

## Installing on Windows (test install from a shared folder)
1. Copy `manifest.xml` into a shared folder.
2. Register that folder's network path in Excel: **File > Options > Trust Center > Trust Center Settings > Trusted Add-in Catalogs**. Paste the path, tick **Show in Menu**, then restart Excel.
3. In Excel, go to **Home > Add-ins > More Add-ins > Shared Folder**, choose **Excel Tracer**, then **Add**.

## Known limits (version 1)
- Only direct precedents and dependents are shown. A full recursive map is planned for version 2.
- Links to other workbooks, and references built by `INDIRECT` or `OFFSET`, are not resolved. These are Excel API limits.
- Arrows are drawn only for cells on the active sheet. Cells on other sheets are listed in the panel and counted.
