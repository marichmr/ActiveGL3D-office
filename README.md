# ActiveGL3D-office

ActiveGL3D Office Add-in - real-time 3D graph for Excel, PowerPoint and Word.

Hosted with GitHub Pages: https://marichmr.github.io/ActiveGL3D-office/

## Install (sideload)

1. Download `manifest-content.xml` (Excel/PowerPoint, graph embedded in the
   document) and/or `manifest-taskpane.xml` (Word/Excel/PowerPoint, task pane).
2. Put the manifest file(s) in a shared folder and register that folder as a
   trusted add-in catalog in Office
   (File > Options > Trust Center > Trust Center Settings >
   Trusted Add-in Catalogs), then restart Office.
3. Insert > Get Add-ins > Shared Folder, and add ActiveGL3D Graph.

Word does not support content add-ins; use the task pane manifest in Word
and insert a snapshot image into the document.

Add-in version: v21 (2026-12-27). Computer-name catalog fix with NVHLab v25 (a \\localhost catalog is refused by Excel); payload loading from v19 kept. Reads the NVHLab graph
payload embedded in the workbook (custom XML
urn:aviss:nvhlab:graph) and shows it as the live,
rotatable graph object. Previous: v16 (2026-12-25). Color page Color Map combo:
Default / Jet / Turbo / Gist Earth / Viridis / Inferno (DLL v20 parity).
Colormap data derived from matplotlib (BSD-style license).
Turbo colormap by Anton Mikhailov (Google), Apache License 2.0.
