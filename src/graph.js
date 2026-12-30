// ActiveGL3D Office add-in v39: WebGL2 demo renderer with
// Web demo v6: 2D overlay positioned relative to its
// containing block (a centered card no longer shifts
// the graph right/down and clips it on maximize/zoom),
// opt-in window.ActiveGLFill2d fill instead of the
// report-aspect letterbox, and showWaveDemo() for the
// live rippling contour surface. The add-in pages set
// neither flag nor call, so their behavior is unchanged
// apart from the overlay offset bugfix.
// v39: modernized 2D/3D property panels (white pages,
// #0F6CBD accent, rounded corners) with a ! help button
// that explains the current page and the focused item.
// axis info panels and the full nine-page property sheet
// (Function, General, XAxis, YAxis, ZAxis, Graph3D, Plane,
// Cursor, Color), following the original DLL pages.
//
// Stage 1 interaction is kept identical to the DLL demo: up to
// 5 random waves, drag rotate, wheel zoom, Space pause,
// Ctrl+click pick with profile cursor lines, arrow-key cursor
// fine adjust (Shift = 10 cells), F toggles the complex
// Function demo surface. Stage 2 adds:
//  * Axis info, following the original DrawAxis(): one texture
//    sheet per axis (tick values + axis title drawn on an
//    offscreen canvas), shown on a screen-space quad attached
//    to the silhouette cube edge of that axis, so it always
//    faces the viewer and the transparent background never
//    covers the surface. X sits below, Z on the right face,
//    Y vertical; the panels move to the visible side while
//    rotating, and the Y panel hides when its projected edge
//    is shorter than 72 px (DLL rule, scaled by axis font).
//  * A property sheet opened by right-click or the Properties
//    button. Function page settings convert the complex demo
//    data with the original AvissFunctionEx math (Coordinate,
//    Spectral Unit, Acoustic Weighting, jw Weighting,
//    DbReference) and the Y level follows immediately; any
//    Function change switches to the Function demo so the
//    effect is visible. General (title/subtitle, axis font
//    size, Color Number) and Graph3D (Flat/Smooth color mode,
//    Mesh) main items are wired the same way.
// v5 fixes the plane bitmap (per-plane position, depth test,
// Alpha, upload only on change) and rebuilds the sheet layout
// after the original pages / DLL v10 dialog: two tab rows,
// OK/Cancel/Apply with Cancel reverting to the open-time
// snapshot, and left/right columns on every page.
// v6 fixes the axis-info placement (projection reserves
// margins so panels and the lower-left axis arrow stay inside
// the canvas, sheet glyphs keep their aspect and are never
// mirrored), blends a loaded plane texture under a
// semi-transparent surface, draws the coordinate triad in
// screen space at the lower left, stabilizes the Y autoscale,
// and persists property-sheet changes on Apply/OK (Office
// document settings, localStorage fallback).
// v7 shrinks the coordinate triad to one third and makes the
// YAxis Linear/Logarithmic/DB scale switch actually convert
// the Function data (DB only under the DB scale, as in DLL
// v10 rebuild_function_surface), re-leveling the Y axis on a
// scale change; the draw loop also survives a frame error
// instead of freezing.
// v8 persists plane bitmaps with the document (downscaled
// data URL in the document settings, restored on reopen)
// and matches the DLL Y-scale behavior exactly: with plain
// surface data a Linear/Logarithmic/DB switch changes
// nothing (DLL rebuild_function_surface returns false when
// no Function is stored, so the surface and Y range stay);
// only with Function data does it re-convert (signed dB
// only under DB) and re-level Y to the exact converted
// min/max, with the DLL four-tick panel (DB fractions
// 0/.42/.7325/1, geometric ticks under Logarithmic, surface
// heights always normalized linearly).
// v9 brightens the coordinate triad (DLL GL_LIGHT0 position
// is on the viewer side, z negative), keeps the Y panel
// title/ticks in step with the saved Y scale (the wave demo
// panel follows the axis scale/range like the DLL panel,
// while surface heights keep their own normalization), and
// zooms about the fitted graph center so the graph, axis
// panels and triad stay registered while zooming.
// v10 mirrors DLL v11-v16: the Y scale switch converts
// Maximum/Range/ticks from a canonical linear interval
// (DB Range = 20*decades, Logarithmic Range = decades,
// Linear Range = interval span) with scale-specific unit
// labels (physical unit under Linear/Logarithmic, dB only
// under DB, Decade for the Logarithmic range); graph types
// are the unified 18 originals (no Flat/Smooth variants),
// Flat/Smooth is the Color radio only (Smooth, Flat order),
// Color Flat is discrete banding quantized per pixel (no
// contour-line overlay, so real-time speed is kept), Smooth
// is the continuous ramp, shading stays smooth and Phong
// stays off by default; plain (wave) data levels the Y axis
// to the data interval, widening only, like ag3d_set_surface.
// v37: cursor info is a right split pane, as in NVHLab,
// instead of a one-line strip under the graph. The graph
// column (title/subtitle/canvas) and the cursor pane are
// separated by a draggable divider; the pane follows the
// Cursor page (Cursor Info. check + information items,
// CursorInfo Width, ViewAllData per-series blocks with
// Cursor Values / Indices / Maximum / Minimum / Delta /
// Total headings) for both 2D and 3D embedded graphs, in
// Excel/PowerPoint content objects and the Word task
// pane. Dragging the divider updates CursorInfo Width
// and persists it; the old bottom line stays as a status
// hint only. The layout is built by graph.js itself, so
// a cached older HTML page still splits correctly.
// v29: task-pane property edits reach the document.
// Apply/OK in the Word task pane now also replaces the
// tagged document picture in place (same frame size and
// tag, snapshot re-rendered at the picture frame aspect
// so it is never stretched), a snapshot first flushes
// uncommitted sheet fields, the selection poll never
// switches graphs while a property sheet is open, and
// 2D state is saved per graph object so Graph 1/2 in one
// document no longer overwrite each other. The live 2D
// graph is letterboxed to the report aspect
// (imageWidth/imageHeight) inside the task pane instead
// of filling a tall/wide pane and distorting, trailing
// -200 dB padding (NVHLab zero-magnitude sentinel) is a
// gap excluded from the auto range, and a saved view far
// wider than the data is clamped back to the data so the
// curve is not squeezed into the left half. Property
// sheet buttons are OK / Cancel / Apply in both sheets.
// v28: Word task-pane 2D fixes. The page layout is flex
// (no fixed calc() reserve), the 2D overlay is positioned
// from the canvas bounding rect and its backing store is
// mapped exactly onto the CSS rect at any DPR, legend and
// tick labels are measured/clamped instead of fixed-width,
// and Insert snapshot re-renders at the report image size
// (imageWidth x imageHeight, 2x, PNG DPI metadata) instead
// of stretching the tall task-pane canvas into the picture
// frame. The 2D auto Y range always includes negative
// data; a saved view is restored only for the same data
// fingerprint, and a legacy saved view that clips the data
// (e.g. 0..15000 over a +/- waveform) is widened to the
// data instead of clipping it. Double-click/Home really
// resets to the auto range. The Word selection poll no
// longer reloads the shown payload every 600 ms (that
// reverted property-sheet edits), and 2D Apply/OK re-reads
// every field (axis pairs together, series by index) and
// redraws immediately, like the live 3D sheet.
// v26: clicking a graph picture in Word selects the
// matching live graph in the task pane (picture alt text
// carries NVHLabGraph:<objectId>; untagged pictures from
// older documents are matched by document order and then
// tagged). Insert snapshot tags the inserted picture too.
// v25: Word task pane with several NVHLab graphs in one
// document (NVHLab v31 appends picture + payload blocks)
// gets a < > selector at the top of the task pane to
// switch the live graph between the embedded payloads;
// Insert snapshot then inserts the shown graph (2D
// overlay canvas included). PowerPoint content objects
// (one or two per slide) read their payload from the
// webextension property bag exactly as Excel objects do.
// v23 adds the 2D live graph object and multi-object
// workbooks (active reporting): NVHLab can embed several
// 2D/3D objects in one Excel file, each object carrying
// its own payload in its own webextension property bag
// (document settings are per add-in instance) plus its
// own custom XML part tagged with an object id. A 2D
// payload (graphType "2d", series lines) is drawn on a
// 2D canvas overlay with cursor, wheel zoom, drag pan
// and double-click reset; a 3D payload keeps the
// rotatable surface. The custom XML fallback matches the
// payload by object id, so objects never show each
// other's data.
// v20 keeps the NVHLab payload never loading on init
// (loadNvhlabPayload was only called on property-sheet
// Cancel) and stops the shared webview localStorage from
// resurrecting the previous document's graph inside
// Office; document settings are the only store there.
// v17 reads an NVHLab graph payload from the document
// (custom XML part urn:aviss:nvhlab:graph, written by
// NVHLab Graph > Embed in Office) and shows that surface
// as the live, rotatable graph object instead of the demo.
// The payload carries title, axes and display values; the
// Data sheet in the workbook keeps the same numbers.
// v16 adds the Viridis / Inferno color maps (DLL v20);
// v15 color maps (Color page combo, DLL v18): Default
// keeps the original ramp formula; Jet / Turbo / Gist
// Earth / Viridis / Inferno are the matplotlib colormaps
// sampled at 100 steps (t = i / 99). Flat bands and the Smooth ramp both
// follow the selection, in the fragment shader (100x1
// texture, linear interpolation) and in colorFor().
// v14 TopView Mode (General page) goes to the axis-aligned
// top view (azimuth 0, elevation 90: X increasing right, Z
// increasing up) at zoom 1 with no pan, so the fit layout
// fills the canvas under the title with the cube plus the X
// strip below and the Z strip on the right, as in the DLL
// v17 top view; unchecking restores the previous azimuth,
// elevation, zoom and pan exactly (also after save/reopen,
// and Cancel reverts the whole view).
// v13 matches the DLL v16 screen: jet palette formula,
// per-vertex normal lighting (Ambient/Diffuse sliders),
// no CSS blur for Antialiasing (it smeared the colors),
// plane bitmap loads enable Blending so the photo shows
// through the surface, and plane fill/grid defaults
// follow the DLL. v12 mirrors the DLL v16 demo data: the
// wave demo uses the DLL spawn rule (first three waves at
// once, then one every 0.3-0.8 s up to five; life 3-5 s;
// non-overlapping centers in [-1.4,1.4] surface coords;
// slow drift; smoothstep fade 0.35 s in / 0.7 s out;
// Gaussian sigma 0.85*scale, wave number
// rand(6.5,9.5)/sqrt(scale), cos(k*r - speed*age)), the
// surface is normalized by each frame's own min/max into
// the box half-height [-0.25,0.25] (DLL
// build_surface_vertices; the Y axis interval still only
// widens), and alpha follows the DLL exactly: a graph item
// is opaque unless Blending is on, when Alpha/255 applies
// (default Alpha 125) -- loading a plane bitmap no longer
// forces the surface semi-transparent, so enable Blending
// for the texture-overlay look. Plane fill alpha is
// Transparent ? Alpha/255 : 0.08 and plane bitmap alpha is
// Transparent ? Alpha/255 : 0.92, as in the DLL plane pass.
// v11: axis panels vanished in v10 because the new per-
// vertex info attribute (location 2) stayed enabled, bound
// to the just-deleted info buffer, while the texture
// program (locations 0/1 only) drew the panels; some
// WebGL drivers then drop those draws. The attribute is
// now disabled before every texture-program pass and
// before the main buffers are deleted.
// The C++ core port (wasm/) will replace this renderer later;
// the interaction model and property semantics are kept
// identical on purpose.
(function () {
  "use strict";
  const NX = 81, NZ = 81;
  const X_MAX = 200;              // Hz
  const Z_MIN = 1000, Z_MAX = 4000; // RPM
  const X_DELTA = X_MAX / (NX - 1); // FFT line spacing, Hz

  // Property sheet state. Defaults keep the stage 1 F-key demo
  // (magnitude) recognizable; the DLL Function page itself
  // defaults to Real / RMS / None / (jw)^0.
  // Unified original graph types (DLL v13): one entry per
  // type; the old Flat/Smooth variants are not types here.
  // Flat/Smooth is the Color mode only: Flat = discrete
  // color bands, Smooth = continuous ramp.
  const GRAPH_TYPES = ["ContourLineCeil","ContourLineFloor",
    "ContourLine3D","ContourMapCeil","ContourMapFloor",
    "ContourSurface","Mesh","MeshNoHiddenLine","MonoSurface",
    "ColorSurface","LandScape","Waterfall",
    "WaterfallNoHiddenLine","VectorCeil","VectorFloor",
    "Vector3D","Bar","Complex"];
  // Color maps (Color page combo): Default is the original
  // ActiveGL3D ramp; the others are the matplotlib
  // colormaps sampled at 100 steps (t = i / 99), 8-bit RGB:
  // https://matplotlib.org/stable/users/explain/colors/colormaps.html
  // Colormap data derived from matplotlib (BSD-style
  // license). Turbo colormap by Anton Mikhailov (Google),
  // Apache License 2.0.
  const COLOR_MAP_NAMES = ["Default", "Jet", "Turbo",
    "Gist Earth", "Viridis", "Inferno"];
  const COLOR_MAP_JET = [
    [0,0,128],[0,0,137],[0,0,150],[0,0,159],[0,0,173],
    [0,0,182],[0,0,196],[0,0,209],[0,0,218],[0,0,232],
    [0,0,241],[0,0,255],[0,0,255],[0,4,255],[0,16,255],
    [0,24,255],[0,36,255],[0,44,255],[0,56,255],[0,68,255],
    [0,76,255],[0,88,255],[0,96,255],[0,108,255],[0,120,255],
    [0,128,255],[0,140,255],[0,148,255],[0,160,255],[0,168,255],
    [0,180,255],[0,192,255],[0,200,255],[0,212,255],[0,220,254],
    [2,232,244],[12,244,235],[19,252,228],[28,255,219],[35,255,212],
    [44,255,202],[54,255,193],[60,255,186],[70,255,177],[77,255,170],
    [86,255,160],[93,255,154],[102,255,144],[112,255,135],[119,255,128],
    [128,255,119],[135,255,112],[144,255,102],[154,255,93],[160,255,86],
    [170,255,77],[177,255,70],[186,255,60],[193,255,54],[202,255,44],
    [212,255,35],[219,255,28],[228,255,19],[235,255,12],[244,248,2],
    [254,237,0],[255,230,0],[255,219,0],[255,211,0],[255,200,0],
    [255,189,0],[255,182,0],[255,171,0],[255,163,0],[255,152,0],
    [255,145,0],[255,134,0],[255,122,0],[255,115,0],[255,104,0],
    [255,96,0],[255,85,0],[255,74,0],[255,67,0],[255,56,0],
    [255,48,0],[255,37,0],[255,30,0],[255,19,0],[241,8,0],
    [232,0,0],[218,0,0],[209,0,0],[196,0,0],[182,0,0],
    [173,0,0],[159,0,0],[150,0,0],[137,0,0],[128,0,0]
  ];
  const COLOR_MAP_TURBO = [
    [48,18,59],[51,24,74],[54,33,95],[56,39,109],[59,47,128],
    [61,53,139],[63,62,156],[65,70,172],[66,75,181],[68,84,195],
    [69,89,203],[70,97,214],[70,105,224],[71,110,230],[71,118,238],
    [71,123,242],[70,130,248],[70,135,251],[68,143,254],[65,150,255],
    [62,155,254],[58,163,252],[55,168,250],[49,175,245],[44,183,240],
    [40,188,235],[35,195,228],[32,199,223],[28,205,216],[26,210,210],
    [24,215,202],[24,221,194],[24,224,189],[26,228,182],[29,231,178],
    [34,235,170],[42,239,161],[47,241,155],[56,244,145],[63,246,138],
    [74,248,128],[85,250,118],[93,252,111],[105,253,102],[113,254,95],
    [125,255,86],[132,255,81],[143,255,73],[153,254,66],[159,253,63],
    [167,252,58],[172,251,56],[180,248,54],[188,245,52],[193,243,52],
    [200,239,52],[205,236,52],[212,231,53],[217,228,54],[223,223,55],
    [229,217,56],[233,213,57],[238,207,58],[241,203,58],[245,197,58],
    [248,190,57],[250,186,57],[252,179,54],[253,174,53],[254,167,50],
    [254,158,47],[254,153,44],[254,144,41],[253,138,38],[251,129,34],
    [250,123,31],[248,114,28],[245,105,24],[243,99,21],[240,91,18],
    [237,85,16],[234,78,13],[229,71,11],[226,67,10],[221,61,8],
    [218,57,7],[212,51,5],[208,47,5],[202,42,4],[195,37,3],
    [190,33,2],[183,29,2],[178,26,1],[169,22,1],[161,18,1],
    [155,15,1],[146,11,1],[139,9,2],[129,6,2],[122,4,3]
  ];
  const COLOR_MAP_GIST_EARTH = [
    [0,0,0],[1,0,57],[3,0,89],[5,0,110],[7,7,116],
    [8,11,117],[10,18,117],[12,25,118],[13,30,118],[15,37,119],
    [17,41,119],[19,48,120],[21,55,120],[22,59,121],[24,65,121],
    [25,69,121],[27,75,122],[29,79,122],[31,85,123],[33,90,123],
    [34,94,124],[36,100,124],[37,103,125],[39,107,125],[41,112,126],
    [43,115,126],[45,120,127],[46,123,127],[48,128,128],[49,129,125],
    [50,131,121],[52,133,118],[53,134,115],[54,135,112],[55,137,109],
    [56,138,106],[58,140,102],[59,141,99],[60,143,96],[61,144,93],
    [63,146,90],[64,148,86],[65,149,84],[66,150,80],[67,152,77],
    [69,153,74],[71,154,71],[78,156,71],[85,158,73],[89,159,74],
    [96,161,76],[100,162,77],[107,164,79],[114,165,81],[118,166,82],
    [124,167,83],[127,168,83],[132,169,84],[135,170,85],[140,171,86],
    [145,173,87],[148,174,87],[153,175,88],[157,176,89],[162,177,90],
    [167,178,91],[170,179,92],[175,181,92],[178,182,93],[183,183,94],
    [184,180,95],[185,179,96],[186,176,97],[187,174,97],[188,172,98],
    [189,170,99],[191,167,100],[192,165,101],[193,163,103],[196,164,111],
    [198,165,116],[202,168,123],[205,170,130],[207,172,135],[211,175,143],
    [213,177,148],[216,180,155],[218,183,160],[222,187,167],[225,191,176],
    [227,195,182],[231,201,191],[233,205,197],[236,211,206],[240,218,215],
    [242,222,221],[245,231,230],[247,236,236],[251,245,245],[253,251,251]
  ];
  const COLOR_MAP_VIRIDIS = [
    [68,1,84],[69,4,87],[70,8,92],[70,11,94],[71,16,99],
    [71,19,101],[72,23,105],[72,27,109],[72,29,111],[72,33,115],
    [72,36,117],[72,40,120],[71,44,122],[71,46,124],[70,50,126],
    [70,52,128],[69,56,130],[68,58,131],[67,62,133],[66,65,134],
    [65,68,135],[63,71,136],[62,73,137],[61,77,138],[60,80,139],
    [59,82,139],[57,85,140],[56,88,140],[55,91,141],[54,93,141],
    [52,96,141],[51,99,141],[50,101,142],[49,104,142],[48,106,142],
    [46,109,142],[45,112,142],[44,113,142],[43,116,142],[42,118,142],
    [41,121,142],[40,124,142],[39,126,142],[38,129,142],[38,130,142],
    [37,133,142],[36,135,142],[35,138,141],[34,141,141],[33,143,141],
    [32,146,140],[32,147,140],[31,150,139],[31,153,138],[30,155,138],
    [31,158,137],[31,160,136],[31,162,135],[32,164,134],[34,167,133],
    [36,170,131],[37,172,130],[40,174,128],[42,176,127],[46,179,124],
    [50,182,122],[53,183,121],[58,186,118],[61,188,116],[66,190,113],
    [72,193,110],[76,194,108],[82,197,105],[86,198,103],[92,200,99],
    [96,202,96],[103,204,92],[110,206,88],[115,208,86],[122,209,81],
    [127,211,78],[134,213,73],[142,214,69],[147,215,65],[155,217,60],
    [160,218,57],[168,219,52],[173,220,48],[181,222,43],[189,223,38],
    [194,223,35],[202,225,31],[208,225,28],[216,226,25],[223,227,24],
    [229,228,25],[236,229,27],[241,229,29],[248,230,33],[253,231,37]
  ];
  const COLOR_MAP_INFERNO = [
    [0,0,4],[1,1,6],[2,2,12],[3,2,16],[5,4,23],
    [7,5,27],[10,7,34],[13,8,41],[16,9,45],[20,11,52],
    [22,11,57],[27,12,65],[31,12,72],[35,12,76],[40,11,83],
    [43,11,87],[49,10,92],[52,10,95],[57,9,99],[62,9,102],
    [66,10,104],[71,11,106],[74,12,107],[79,13,108],[84,15,109],
    [87,16,110],[92,18,110],[95,19,110],[100,21,110],[103,22,110],
    [108,24,110],[113,25,110],[116,26,110],[120,28,109],[124,29,109],
    [128,31,108],[133,33,107],[136,34,106],[141,35,105],[144,37,104],
    [149,38,103],[154,40,101],[157,41,100],[162,43,98],[165,44,96],
    [169,46,94],[173,48,93],[177,50,90],[182,52,88],[185,53,86],
    [189,56,83],[192,58,81],[196,60,78],[200,63,75],[203,65,73],
    [207,68,70],[210,70,68],[213,74,65],[216,76,62],[219,80,59],
    [223,83,55],[225,86,53],[228,90,49],[230,93,47],[233,97,43],
    [235,102,40],[237,105,37],[239,110,33],[241,113,31],[243,118,27],
    [245,123,23],[246,126,20],[247,132,16],[248,135,14],[249,140,10],
    [250,144,8],[251,150,6],[251,155,6],[252,159,7],[252,165,10],
    [252,168,13],[252,174,18],[252,180,24],[251,184,29],[251,190,35],
    [250,194,40],[249,199,47],[249,203,53],[247,209,61],[246,215,70],
    [245,219,76],[244,225,86],[243,229,93],[242,234,105],[241,239,117],
    [242,242,125],[243,246,138],[245,249,146],[249,252,157],[252,255,164]
  ];
  const COLOR_MAP_TABLES = { Jet: COLOR_MAP_JET,
    Turbo: COLOR_MAP_TURBO, "Gist Earth": COLOR_MAP_GIST_EARTH,
    Viridis: COLOR_MAP_VIRIDIS, Inferno: COLOR_MAP_INFERNO };
  function colorMapRgb(name, t) {
    t = Math.max(0, Math.min(1, t));
    const table = COLOR_MAP_TABLES[name];
    if (!table) {
      const jet = k => Math.max(0, Math.min(1,
        1.5 - Math.abs(4 * t - k)));
      return [jet(3), jet(2), jet(1)];
    }
    const x = t * 99, i = Math.floor(x);
    if (i >= 99) return table[99].map(v => v / 255);
    const f = x - i;
    return [0, 1, 2].map(k =>
      (table[i][k] + (table[i + 1][k] - table[i][k]) * f) / 255);
  }
  // Saved settings up to add-in v9 stored variant names;
  // migrate each to the unified type plus its Color mode.
  const LEGACY_GRAPH_TYPES = {
    ContourMapFlatCeil: ["ContourMapCeil", "Flat"],
    ContourMapSmoothCeil: ["ContourMapCeil", "Smooth"],
    ContourMapFlatFloor: ["ContourMapFloor", "Flat"],
    ContourMapSmoothFloor: ["ContourMapFloor", "Smooth"],
    ContourSurfaceFlat: ["ContourSurface", "Flat"],
    ContourSurfaceSmooth: ["ContourSurface", "Smooth"],
    MonoSurfaceFlat: ["MonoSurface", "Flat"],
    MonoSurfaceSmooth: ["MonoSurface", "Smooth"],
    ColorSurfaceFlat: ["ColorSurface", "Flat"],
    ColorSurfaceSmooth: ["ColorSurface", "Smooth"]
  };
  function migrateGraphType(item) {
    if (!item || typeof item !== "object") return;
    const legacy = LEGACY_GRAPH_TYPES[item.graphType];
    if (legacy) {
      item.graphType = legacy[0];
      item.colorMode = legacy[1];
    } else if (GRAPH_TYPES.indexOf(item.graphType) < 0) {
      item.graphType = "ContourSurface";
    }
    if (item.colorMode !== "Flat") item.colorMode = "Smooth";
  }
  function defaultGraphItem() {
    return { title:"Gabor representation - Gabor - Input",
      visible:true, graphType:"ContourSurface",
      light:true, lightX:20, lightY:20, lightZ:-20,
      blending:false, antialiasing:true, colorMode:"Smooth",
      color:"#ff00ff", ambient:100, diffuse:200, alpha:125,
      phong:false, mesh:false };
  }
  // DLL PlaneColor defaults: Front/Back RGB(255,200,200),
  // Left/Right RGB(200,200,255), Top/Bottom RGB(200,255,200).
  const PLANE_COLORS = { Front:"#ffc8c8", Back:"#ffc8c8",
    Left:"#c8c8ff", Right:"#c8c8ff",
    Top:"#c8ffc8", Bottom:"#c8ffc8" };
  function defaultPlane(visible, name) {
    return { visible:visible, transparent:false, alpha:125,
      texture:false, textureName:"", flipH:false, flipV:false,
      rotate:0, gridStyle:"Solid", gridWidth:1,
      gridColor:"#00ff00", color:PLANE_COLORS[name] || "#ffc8c8" };
  }
  function defaultAxis(min,max,unit) {
    return { min:min, max:max, unit:unit, visible:true,
      scale:"Linear", format:"Engineering", precision:4,
      selection:"Nominal Value", manual:false };
  }
  const props = {
    coordinate: "Magnitude", spectral: "RMS", acoustic: "None",
    jw: 0, dbReference: 2e-5,
    functionName: "Gabor representation - Gabor - Input",
    functionVisible: true, compareMode: false,
    graphType: "ContourSurface",
    title: "Autospectrum (Vibration 1)",
    subtitle: "Working: Input: Run-up: FFT Analyzer",
    titleVisible:true, subtitleVisible:true,
    titleFontSize:10, subtitleFontSize:10,
    axisFontSize: 10, colorNumber: 32,
    colorMode: "Smooth", colorMap: "Default", mesh: false,
    colorTableVisible:false, colorTableWidth:70,
    objectHeight:1.0, imageWidth:640, imageHeight:480,
    copyFileKind:"Bitmapfile", bitmapDpi:300,
    axisArrowVisible:true, memorySaveMode:false,
    axisConvert:true, topViewMode:false,
    transformMode:"Rotation",
    xAxis: defaultAxis(0,200,"Hz"),
    yAxis: Object.assign(defaultAxis(-58.64,21.36,"m/s2"),
      { scale:"DB", format:"Fixed", range:80 }),
    zAxis: defaultAxis(1000,4000,"RPM"),
    xAxisViewMode:"NONE",
    graphItems:[defaultGraphItem()], activeGraph:0,
    planes:{ Front:defaultPlane(false,"Front"),
      Back:defaultPlane(true,"Back"),
      Left:defaultPlane(true,"Left"),
      Right:defaultPlane(true,"Right"),
      Top:defaultPlane(false,"Top"),
      Bottom:defaultPlane(true,"Bottom") },
    autoYZ:true, selectedPlane:"Front",
    cursors:{ X:{visible:true,style:"Solid"},
      Z:{visible:true,style:"Solid"},
      Add:{visible:false,style:"Solid"} },
    cursorInfo:false, viewAllData:false,
    cursorItems:{ indices:false, values:true, deltaMax:false,
      deltaMin:false, maximum:false, minimum:false,
      reverberation:false },
    graphInfoVisible:false, graphInfo:"",
    cursorInfoWidth:1, autoCursorView:false,
    colors:{ controlBack:"#ffffff", graphBack:"#ffffff",
      graphLine:"#333333", xCursor:"#ffffff",
      yCursor:"#ffff00", addCursor:"#00ffff",
      titleFont:"#000000", title1Font:"#000000",
      xAxisFont:"#1a1a1a", yAxisFont:"#1a1a1a",
      zAxisFont:"#1a1a1a" }
  };

  let canvas, gl, prog, mvpLoc, texProg, texLoc, texAlphaLoc;
  let cmapLoc = null, cmapUseLoc = null;
  const cmapTex = {}; // name -> 100x1 WebGL texture
  // Original SetDefaultView(): XAngle -70, YAngle 10, i.e.
  // azimuth = -YAngle = -10, elevation = -XAngle = 70. At this
  // view X is below, Z on the right face, Y vertical at left.
  let azimuth = -10, elevation = 70, zoom = 1.0;
  let paused = false, functionMode = false;
  let externalData = null; // NVHLab payload surface (v17)
  // 2D live object state (v23).
  let mode2d = false, data2d = null, view2d = null;
  let cursor2d = null, overlay2d = null;
  let heights = new Float32Array(NX * NZ);
  let waves = [];
  let nextWaveSpawn = 0;
  // Wave demo clock: advances only in wave mode (DLL demo_t
  // freezes while paused or in Function mode).
  let waveClock = 0, lastComputeT = null;
  let cursor = null; // {i, j}
  let lastPanels = []; let panX=0, panY=0;
  // Loaded plane bitmaps, one per plane name:
  // { img, glTex, dirty }. dirty means the image changed
  // since the last upload; steady frames never re-upload.
  const planeTex = {};
  let startTime = 0, pauseAccum = 0, pauseStart = 0;
  let yLo = -1, yHi = 1, yTicks = [-1, -0.5, 0, 0.5, 1];
  let surfLo = -1, surfHi = 1; // surface normalization range
  // Canonical Y level (DLL v11): signed linear interval plus
  // decades; display Maximum/Range/min derive from it in the
  // selected scale, so a scale switch converts the numbers
  // instead of relabeling them.
  const yCanon = { valid:false, min:0, max:1, decades:4 };
  let plainSurfaceActive = false;
  let functionLinMin = 0, functionLinMax = 1;
  const axisTex = [null, null, null]; // {tex, key} for X, Y, Z

  // ---- Function conversion (original AvissFunctionEx) -------
  // CPB acoustic weighting tables, copied value for value from
  // wasm/aviss_function.cpp (the original avdtob tables).
  const CPB_FREQ = [0.1, 0.125, 0.16, 0.2, 0.25, 0.315, 0.4, 0.5, 0.63, 0.8, 1, 1.25,
    1.6, 2, 2.5, 3.15, 4, 5, 6.3, 8, 10, 12.5, 16, 20, 25, 31.5, 40, 50,
    63, 80, 100, 125, 160, 200, 250, 315, 400, 500, 630, 800, 1000, 1250,
    1600, 2000, 2500, 3150, 4000, 5000, 6300, 8000, 10000, 12500, 16000,
    20000, 25600];
  const CPB_TABLES = {
    A: [3.73278E-12, 9.11310E-12, 2.44622E-11, 5.97199E-11, 1.45794E-10,
    3.67436E-10, 9.55247E-10, 2.33165E-09, 5.87477E-09, 1.52663E-08,
    3.72392E-08, 9.07940E-08, 2.43143E-07, 5.91577E-07, 1.43659E-06,
    3.58970E-06, 9.20246E-06, 2.20082E-05, 5.36804E-05, 1.32488E-04,
    3.00776E-04, 6.61551E-04, 1.50895E-03, 3.02174E-03, 5.74071E-03,
    1.05572E-02, 1.87511E-02, 3.06367E-02, 4.88482E-02, 7.58762E-02,
    1.10342E-01, 1.55062E-01, 2.17658E-01, 2.86838E-01, 3.68340E-01,
    4.65374E-01, 5.77159E-01, 6.88020E-01, 8.02728E-01, 9.12557E-01,
    1.00000E+00, 1.06859E+00, 1.12113E+00, 1.14838E+00, 1.15759E+00,
    1.14839E+00, 1.11741E+00, 1.06604E+00, 9.86967E-01, 8.76546E-01,
    7.50902E-01, 6.13068E-01, 4.62333E-01, 3.41163E-01, 2.32896E-01],
    B: [1.51602E-08, 2.96093E-08, 6.20939E-08, 1.21273E-07, 2.36850E-07,
    4.73747E-07, 9.69910E-07, 1.89394E-06, 3.78730E-06, 7.75044E-06,
    1.51247E-05, 2.95010E-05, 6.17223E-05, 1.20143E-04, 2.33417E-04,
    4.62940E-04, 9.34727E-04, 1.78875E-03, 3.46389E-03, 6.73642E-03,
    1.22450E-02, 2.15749E-02, 3.85363E-02, 6.19431E-02, 9.46256E-02,
    1.39225E-01, 1.97211E-01, 2.62255E-01, 3.40261E-01, 4.30884E-01,
    5.21926E-01, 6.14692E-01, 7.12503E-01, 7.90580E-01, 8.55053E-01,
    9.06422E-01, 9.44479E-01, 9.68773E-01, 9.85218E-01, 9.95331E-01,
    1.00000E+00, 1.00084E+00, 9.97434E-01, 9.89816E-01, 9.76596E-01,
    9.54738E-01, 9.19994E-01, 8.72619E-01, 8.04781E-01, 7.12949E-01,
    6.09850E-01, 4.97434E-01, 3.74882E-01, 2.76528E-01, 1.88724E-01],
    C: [2.37327E-05, 3.70818E-05, 6.07538E-05, 9.49238E-05, 1.48312E-04,
    2.35439E-04, 3.79590E-04, 5.92984E-04, 9.41093E-04, 1.51664E-03,
    2.36775E-03, 3.69473E-03, 6.03928E-03, 9.40465E-03, 1.46180E-02,
    2.30113E-02, 3.65936E-02, 5.60323E-02, 8.61408E-02, 1.31987E-01,
    1.92072E-01, 2.71036E-01, 3.78960E-01, 4.88691E-01, 5.99856E-01,
    7.05444E-01, 7.96012E-01, 8.60981E-01, 9.09839E-01, 9.44479E-01,
    9.66079E-01, 9.80411E-01, 9.90556E-01, 9.96301E-01, 9.99938E-01,
    1.00219E+00, 1.00340E+00, 1.00376E+00, 1.00339E+00, 1.00217E+00,
    1.00000E+00, 9.96415E-01, 9.89956E-01, 9.80687E-01, 9.66492E-01,
    9.44159E-01, 9.09364E-01, 8.62293E-01, 7.95110E-01, 7.04297E-01,
    6.02408E-01, 4.91340E-01, 3.70278E-01, 2.73128E-01, 1.86401E-01],
    D: [4.66511E-04, 5.83138E-04, 7.46415E-04, 9.33021E-04, 1.16628E-03,
    1.46951E-03, 1.86604E-03, 2.33256E-03, 2.93901E-03, 3.73207E-03,
    4.66507E-03, 5.83133E-03, 7.46402E-03, 9.32995E-03, 1.16623E-02,
    1.46940E-02, 1.86583E-02, 2.33214E-02, 2.93819E-02, 3.73040E-02,
    4.66185E-02, 5.82496E-02, 7.45074E-02, 9.30400E-02, 1.16117E-01,
    1.45932E-01, 1.84529E-01, 2.29237E-01, 2.85965E-01, 3.57296E-01,
    4.36351E-01, 5.26816E-01, 6.36714E-01, 7.38384E-01, 8.32755E-01,
    9.10964E-01, 9.59132E-01, 9.68478E-01, 9.48410E-01, 9.32103E-01,
    1.00000E+00, 1.24752E+00, 1.78836E+00, 2.49741E+00, 3.28051E+00,
    3.77688E+00, 3.59088E+00, 3.02393E+00, 2.40687E+00, 1.87569E+00,
    1.48544E+00, 1.17906E+00, 9.15612E-01, 7.29866E-01, 5.68748E-01]
  };
  function acousticWeighting(kind, freq) {
    // None and L apply no weighting, as the original.
    const table = CPB_TABLES[kind];
    if (!table) return 1;
    if (freq < CPB_FREQ[0]) return 0;
    const last = CPB_FREQ.length - 1;
    if (freq >= CPB_FREQ[last]) return table[last];
    for (let i = 0; i <= last; i++) {
      if (freq === CPB_FREQ[i]) return table[i];
      if (freq < CPB_FREQ[i]) {
        // Original EstimateValue(): linear interpolation.
        const x1 = CPB_FREQ[i - 1], x2 = CPB_FREQ[i];
        return table[i - 1]
          + (table[i] - table[i - 1]) / (x2 - x1) * (freq - x1);
      }
    }
    return table[last];
  }
  // Convert one complex sample to its display value, in the
  // original GetYAxisValue() order: Coordinate, SpectralUnit,
  // AcousticWeighting, JwWeighting; phase returns right after
  // the coordinate step. Stored samples are power values, so
  // the spectral step takes the square root (density units
  // also divide by the line bandwidth) and the power-like
  // units (PWR/PSD/ESD) are squared back at the end, keeping
  // the sign. The result is then shown as signed dB against
  // DbReference, matching the core's dB Y scale. Returns NaN
  // where the original reported a non-success result (zero
  // under dB, 1/(jw)^n at 0 Hz); the caller substitutes the
  // finite minimum, as the core does. Under a Linear or
  // Logarithmic Y scale the linear value is returned as-is.
  function convertValue(re, im, freq, p) {
    let value;
    if (p.coordinate === "Magnitude") {
      value = Math.hypot(re, im);
    } else if (p.coordinate === "Phase") {
      // Original: atan(im/re) in degrees, 0 when re is 0.
      return re === 0 ? 0 : Math.atan(im / re) * 180 / Math.PI;
    } else if (p.coordinate === "Imaginary") {
      value = im;
    } else {
      // Real, and Nyquist: the original coordinate step
      // returns the real part for cNyquist.
      value = re;
    }
    // Spectral unit (FFT data, NBW = 1).
    const minus = value < 0;
    const density = !(p.spectral === "PWR" || p.spectral === "RMS");
    let v = Math.sqrt(Math.abs(value)
      / (density ? X_DELTA : 1));
    if (minus) v = -v;
    // Acoustic weighting.
    v *= acousticWeighting(p.acoustic, freq);
    // jw weighting: multiply by (j*omega)^n magnitude.
    if (p.jw !== 0) {
      if (freq === 0) {
        if (p.jw < 0) return NaN;
        v = 0;
      } else {
        v *= Math.pow(2 * Math.PI * freq, p.jw);
      }
    }
    // Square back for power-like units, keeping the sign.
    if (p.spectral !== "RMS" && p.spectral !== "RSD") {
      v = v < 0 ? -v * v : v * v;
    }
    // Signed dB against the reference (original GetDbValue),
    // only under the DB Y scale: DLL v10 db_display is
    // scale_type == astDB && coordinate != Phase, otherwise
    // the linear converted value is displayed. A missing
    // yAxis (headless callers) keeps the old dB behavior.
    const dbDisplay = !p.yAxis || p.yAxis.scale === "DB";
    if (!dbDisplay || !(p.dbReference > 0)) return v;
    if (v === 0) return NaN;
    const db = 20 * Math.log10(Math.abs(v) / p.dbReference);
    return v < 0 ? -db : db;
  }
  function complexDemo(i, j) {
    const fx = i / (NX - 1) * 4, fz = j / (NZ - 1);
    const re = Math.exp(-Math.pow(fx - 1.2, 2) * 2) * (1 - fz * 0.6)
             + 0.6 * Math.exp(-Math.pow(fx - 2.8, 2) * 3) * fz;
    const im = 0.5 * Math.sin(fx * 3) * Math.exp(-fz * 2);
    return [re, im];
  }

  // ---- Demo data --------------------------------------------
  // Wave demo identical to the DLL test app UpdateSurface:
  // up to five ripple sources in surface coords [-2,2],
  // random size/amplitude, fading in, drifting slowly and
  // fading out before a new one spawns somewhere else.
  function spawnWave(t) {
    let cx = 0, cy = 0;
    for (let attempt = 0; attempt < 8; attempt++) {
      cx = -1.4 + Math.random() * 2.8;
      cy = -1.4 + Math.random() * 2.8;
      let clear = true;
      for (const other of waves) {
        const dx = cx - other.cx, dy = cy - other.cy;
        if (dx * dx + dy * dy < 0.49) clear = false;
      }
      if (clear) break;
    }
    const scale = 0.35 + Math.random() * 1.55;
    return {
      cx, cy,
      vx: -0.25 + Math.random() * 0.5,
      vy: -0.25 + Math.random() * 0.5,
      amp: 0.30 + Math.random() * 0.65,
      waveNumber: (6.5 + Math.random() * 3.0) / Math.sqrt(scale),
      speed: 9 + Math.random() * 5,
      sigma: 0.85 * scale,
      born: t, life: 3 + Math.random() * 2
    };
  }
  function computeHeights(t) {
    if (externalData) { lastComputeT = t; return; }
    if (functionMode) {
      lastComputeT = t;
      let vmin = Infinity;
      // Linear converted interval, for the canonical Y level:
      // convert once more with the DB display switched off.
      const linProps = Object.assign({}, props,
        { yAxis: Object.assign({}, props.yAxis,
                               { scale: "Linear" }) });
      let linMin = Infinity, linMax = -Infinity;
      for (let j = 0; j < NZ; j++) for (let i = 0; i < NX; i++) {
        const c = complexDemo(i, j);
        const freq = i / (NX - 1) * X_MAX;
        const v = convertValue(c[0], c[1], freq, props);
        const lin = convertValue(c[0], c[1], freq, linProps);
        if (isFinite(lin)) {
          if (lin < linMin) linMin = lin;
          if (lin > linMax) linMax = lin;
        }
        heights[j * NX + i] = v;
        if (isFinite(v) && v < vmin) vmin = v;
      }
      if (isFinite(linMin) && isFinite(linMax)) {
        functionLinMin = linMin; functionLinMax = linMax;
      }
      if (!isFinite(vmin)) vmin = 0;
      for (let k = 0; k < heights.length; k++)
        if (!isFinite(heights[k])) heights[k] = vmin;
      return;
    }
    // Advance the wave clock by the frame step only, so
    // pausing, Function mode and headless computeHeights(0)
    // calls never make the waves jump (DLL demo_t).
    if (lastComputeT != null && t > lastComputeT)
      waveClock += Math.min(t - lastComputeT, 0.1);
    lastComputeT = t;
    t = waveClock;
    waves = waves.filter(w => t - w.born < w.life);
    // First three appear right away so the demo starts
    // lively, then one every 0.3-0.8 s until five run; a
    // replacement spawns shortly after one fades out.
    if (waves.length < 5 && t >= nextWaveSpawn) {
      waves.push(spawnWave(t));
      nextWaveSpawn = t + (waves.length < 3
        ? 0.05 : 0.3 + Math.random() * 0.5);
    }
    heights.fill(0);
    for (const w of waves) {
      const age = Math.max(0, t - w.born);
      // Smoothstep fade in/out so spawning and retiring a
      // wave never pops (DLL envelope).
      let envelope = 1;
      if (age < 0.35) {
        const f = age / 0.35;
        envelope = f * f * (3 - 2 * f);
      } else if (w.life - age < 0.7) {
        const f = (w.life - age) / 0.7;
        envelope = f * f * (3 - 2 * f);
      }
      const cx = Math.max(-1.6, Math.min(1.6, w.cx + w.vx * age));
      const cy = Math.max(-1.6, Math.min(1.6, w.cy + w.vy * age));
      const phase = w.speed * age;
      for (let j = 0; j < NZ; j++) for (let i = 0; i < NX; i++) {
        const x = -2 + 4 * i / (NX - 1);
        const y = -2 + 4 * j / (NZ - 1);
        const dx = x - cx, dy = y - cy;
        const r = Math.hypot(dx, dy);
        const falloff = Math.exp(-(r * r) / (w.sigma * w.sigma));
        heights[j * NX + i] += w.amp * envelope * falloff
          * Math.cos(w.waveNumber * r - phase);
      }
    }
  }

  // ---- Axis tick formatting / Y range -----------------------
  // Engineering labels as in the core: three significant
  // figures, thousands with a k suffix (1.0k .. 4.0k), zero
  // as 0.00.
  function formatTick(v, axis) {
    if (!isFinite(v)) return "";
    if (props.topViewMode && axis && axis !== props.yAxis) {
      // Original top-view labels: 0, 25, 50, 168 / 100m, 994m.
      if (v === 0) return "0";
      const a = Math.abs(v);
      if (a >= 0.001 && a < 1)
        return String(Math.round(v * 1000)) + "m";
      if (a >= 1000)
        return String(Math.round(v / 100) / 10).replace(/\.0$/, "") + "k";
      return String(Math.round(v * 100) / 100)
        .replace(/(\.\d*?)0+$/, "$1").replace(/\.$/, "");
    }
    if (axis) {
      const prec = axis.precision || 4;
      if (axis.format === "Fixed") return v.toFixed(Math.max(0, prec - 2));
      if (axis.format === "Scientific") return v.toExponential(Math.max(0, prec - 1));
    }
    if (v === 0) return "0.00";
    const a = Math.abs(v);
    if (a >= 1000) {
      const kv = v / 1000;
      let dec = 3 - Math.floor(Math.log10(Math.abs(kv)));
      dec = Math.max(0, Math.min(4, dec));
      let s = kv.toFixed(dec);
      if (s.indexOf(".") >= 0)
        s = s.replace(/0+$/, "").replace(/\.$/, ".0");
      return s + "k";
    }
    if (a < 0.01) return v.toPrecision(4);
    let dec = 2 - Math.floor(Math.log10(a)); // 50.0 / 200 / -58.6
    dec = Math.max(0, Math.min(6, dec));
    return v.toFixed(dec);
  }
  function formatRef(r) {
    if (r >= 0.01 && r < 10000) return String(r);
    const e = Math.floor(Math.log10(r));
    const m = r / Math.pow(10, e);
    return (Math.round(m * 1000) / 1000) + "e" + e;
  }
  // Round the data range outward to a 1/2/2.5/5 step with
  // four to six ticks, so lo/hi bracket the data and every
  // tick sits inside [lo, hi].
  function niceStep(span, target) {
    if (!isFinite(span) || !(span > 0)) return 1;
    const raw = span / Math.max(1, target || 4);
    const mag = Math.pow(10, Math.floor(Math.log10(raw)));
    for (const m of [1, 2, 2.5, 5, 10])
      if (raw <= m * mag * 1.0000001) return m * mag;
    return 10 * mag;
  }
  function niceRange(min, max) {
    if (!isFinite(min)) min = 0;
    if (!isFinite(max) || !(max > min)) max = min + 1;
    let step = niceStep(max - min, 4);
    let lo = Math.floor(min / step) * step;
    let hi = Math.ceil(max / step) * step;
    for (let guard = 0; guard < 64 && (hi - lo) / step > 5;
         guard++) {
      step = niceStep(step * 5.5, 4);
      lo = Math.floor(min / step) * step;
      hi = Math.ceil(max / step) * step;
    }
    if (hi <= lo) hi = lo + step;
    const ticks = [];
    const n = Math.round((hi - lo) / step);
    for (let k = 0; k <= n; k++)
      ticks.push(Math.round((lo + k * step) / step) * step);
    return { lo, hi, ticks, step };
  }
  // Manual Y range: nice ticks strictly inside [lo, hi], so
  // no label falls outside the cube edge. Falls back to the
  // endpoints when the span holds no nice step.
  function manualTicks(lo, hi) {
    if (!(hi > lo)) return [lo, hi];
    const step = niceStep(hi - lo, 4);
    const first = Math.ceil(lo / step - 1e-9);
    const last = Math.floor(hi / step + 1e-9);
    if (last - first < 1 || last - first > 20) return [lo, hi];
    const ticks = [];
    for (let k = first; k <= last; k++)
      ticks.push(Math.round(k * step / step) * step);
    return ticks;
  }
  // ---- Y scale conversion (DLL v11 canonical level) -------
  function yClampDecades(d) {
    if (!(d > 0) || !isFinite(d)) return 4;
    return Math.max(0.05, Math.min(30, d));
  }
  function ySignedDb(v, ref) {
    if (v === 0 || !(ref > 0)) return 0;
    const db = 20 * Math.log10(Math.abs(v) / ref);
    return v < 0 ? -db : db;
  }
  function ySignedSpanDecades(lo, hi, ref) {
    if (lo === 0 || hi === 0 || !(ref > 0)) return 4;
    return yClampDecades(
      (ySignedDb(hi, ref) - ySignedDb(lo, ref)) / 20);
  }
  function yRef() {
    return props.dbReference > 0 ? props.dbReference : 2e-5;
  }
  function yCanonFix() {
    if (!(yCanon.max > yCanon.min)) {
      const mid = (yCanon.max + yCanon.min) * 0.5;
      const half = Math.max(Math.abs(mid) * 0.5, 1e-12);
      yCanon.max = mid + half; yCanon.min = mid - half;
    }
    yCanon.decades = yClampDecades(yCanon.decades);
    yCanon.valid = true;
  }
  // Interpret the current display Maximum/Range/min (entered
  // or restored) in the selected scale, DLL y_read_display.
  function yReadDisplay() {
    const ax = props.yAxis, ref = yRef();
    if (ax.scale === "DB") {
      yCanon.decades = yClampDecades(ax.range / 20);
      yCanon.max = ref * Math.pow(10, ax.max / 20);
      yCanon.min = yCanon.max / Math.pow(10, yCanon.decades);
    } else if (ax.scale === "Logarithmic") {
      yCanon.decades = yClampDecades(ax.range);
      yCanon.max = ax.max;
      yCanon.min = ax.max / Math.pow(10, yCanon.decades);
    } else {
      yCanon.max = ax.max; yCanon.min = ax.min;
      yCanon.decades = ySignedSpanDecades(ax.min, ax.max, ref);
    }
    yCanonFix();
  }
  function yCanonInit() {
    if (!yCanon.valid) yReadDisplay();
  }
  // Derive display Maximum/Range/min from canonical state.
  // Phase Function values stay in degrees (effective Linear).
  function yWriteDisplay() {
    const ax = props.yAxis, ref = yRef();
    yCanon.decades = yClampDecades(yCanon.decades);
    const scale = (functionMode && props.coordinate === "Phase")
      ? "Linear" : ax.scale;
    if (scale === "DB") {
      const peak = yCanon.max !== 0 ? yCanon.max : yCanon.min;
      ax.max = ySignedDb(peak, ref);
      ax.range = 20 * yCanon.decades;
      ax.min = ax.max - ax.range;
    } else if (scale === "Logarithmic") {
      let peak = yCanon.max > 0 ? yCanon.max
                                 : Math.abs(yCanon.min);
      if (!(peak > 0)) peak = 1;
      ax.max = peak;
      ax.range = yCanon.decades;
      ax.min = peak / Math.pow(10, yCanon.decades);
    } else {
      ax.max = yCanon.max; ax.min = yCanon.min;
      ax.range = yCanon.max - yCanon.min;
    }
  }
  // Physical unit text; older saves stored the dB unit here.
  function yPhysicalUnit() {
    const u = String(props.yAxis.unit || "");
    return (!u || u.indexOf("dB/") === 0) ? "m/s2" : u;
  }
  // Y page unit labels follow the scale, as in the original:
  // Maximum carries the physical unit (Pa, m/s2, ...) except
  // under DB, where it is the dB reference; Range is dB,
  // Decade, or the physical unit.
  function yUnitLabels() {
    const phys = yPhysicalUnit();
    if (props.yAxis.scale === "DB") {
      const ref = yRef();
      return { max: "dB/" + (ref === 2e-5 ? "20.00u"
              : formatRef(ref)) + " Pa", range: "dB" };
    }
    if (props.yAxis.scale === "Logarithmic")
      return { max: phys, range: "Decade" };
    return { max: phys, range: phys };
  }
  function yAxisTitle() {
    if (functionMode && props.coordinate === "Phase")
      return "YAxis[deg]";
    // Title follows the checked scale: DB shows the dB
    // reference title even for plain (wave) data, as the
    // DLL panel title does; Linear/Logarithmic is plain.
    if (props.yAxis.scale !== "DB") return "YAxis";
    // DLL panel title is the axis title text, unchanged by
    // the Linear/Logarithmic/DB scale selection.
    if (!(props.dbReference > 0)) return "YAxis";
    return "YAxis dB/" + formatRef(props.dbReference) + " [m/s2]";
  }
  // DLL Y panel ticks: tick_count 4 over [lo, hi]. DB uses
  // the original label fractions of the range, Logarithmic
  // is geometric (linear when lo is not positive), Linear
  // is evenly spaced.
  function yAxisTicks(lo, hi) {
    if (!(hi > lo)) return [lo, hi];
    if (props.yAxis.scale === "DB")
      return [0, 0.42, 0.7325, 1].map(f => lo + (hi - lo) * f);
    if (props.yAxis.scale === "Logarithmic" && lo > 0)
      return [0, 1, 2, 3].map(k => lo * Math.pow(hi / lo, k / 3));
    return [0, 1, 2, 3].map(k => lo + (hi - lo) * k / 3);
  }

  // ---- Projection -------------------------------------------
  // M = Rx(-elevation) * Ry(-azimuth), orthographic, unit cube
  // (x: 0..200 Hz, y: value, z: 1000..4000 RPM, each -0.5..0.5).
  // A layout {s, ox, oy} scales/offsets the cube in NDC so the
  // cube plus its axis panels fit the canvas with margins
  // (see computeLayout); pan offsets add on top.
  let lastLayout = null;
  // Original top view: frequency (X in Hz) vertical with
  // Z (time/RPM) horizontal; position maps keep X
  // horizontal and Z vertical. Add-in model Z runs
  // min(-0.5) -> max(+0.5), so the frequency orientation
  // is azimuth -90 / elevation -90 here (DLL: 90/90).
  function topFreqVertical() {
    return props.topViewMode && props.xAxis.unit === "Hz";
  }
  function topViewAngles() {
    return topFreqVertical()
      ? { azimuth: -90, elevation: -90 }
      : { azimuth: 0, elevation: 90 };
  }
  function mvpFor(az, el, zm, aspect, layout) {
    const a = az * Math.PI / 180, e = el * Math.PI / 180;
    const cx = Math.cos(-e), sx = Math.sin(-e);
    const cy = Math.cos(-a), sy = Math.sin(-a);
    const lay = layout || lastLayout;
    const s = lay ? lay.s * zm : 0.78 * zm;
    const sX = lay && lay.sx != null ? lay.sx * zm : s;
    const sY = lay && lay.sy != null ? lay.sy * zm : s;
    // Zoom about the fitted graph center, not the cube
    // origin: the fitted bbox center is offset from the
    // origin (axis panels, triad reserve), so scaling the
    // offsets about the origin made the whole graph drift
    // sideways while zooming. DLL zoom likewise keeps the
    // graph center fixed.
    const cx0 = lay && lay.cx != null ? lay.cx : (lay ? lay.ox : 0);
    const cy0 = lay && lay.cy != null ? lay.cy : (lay ? lay.oy : -0.05);
    const ox = lay ? zm * lay.ox + (1 - zm) * cx0 : 0;
    const oy = lay ? zm * lay.oy + (1 - zm) * cy0 : -0.05;
    // column-major
    return new Float32Array([
      sX * cy / aspect, sY * sx * sy, -sY * cx * sy, 0,
      0, sY * cx, sY * sx, 0,
      sX * sy / aspect, -sY * sx * cy, sY * cx * cy, 0,
      ox + panX, oy + panY, 0, 1
    ]);
  }
  function projectFor(m, x, y, z, w, h) {
    const px = m[0] * x + m[4] * y + m[8] * z + m[12];
    const py = m[1] * x + m[5] * y + m[9] * z + m[13];
    return [(px * 0.5 + 0.5) * w, (1 - (py * 0.5 + 0.5)) * h];
  }
  // Lower-left coordinate triad geometry (screen px). Radius
  // is one third of the v6 size (tip about 18 px at normal
  // sizes, was 54 px), shrunk on small canvases so it never
  // clips. All triad proportions scale with the radius.
  function arrowMetrics(w, h) {
    const radius = Math.max(9, Math.min(18,
      Math.min(w, h) * 0.11 / 3));
    return { radius, ox: radius + 10, oy: h - radius - 10 };
  }
  // Fit layout at zoom 1: iterate scale/center until the cube
  // corners and the visible axis-panel quads sit inside the
  // canvas, reserving the lower-left corner for the axis
  // arrow. Zoom and pan then expand/offset from this fit, so
  // the default view never clips a panel (Y -2.00 included).
  function computeLayout(az, el, w, h, fontSize, yInfo) {
    let layout = { s: 0.78, ox: 0, oy: -0.05 };
    if (!(w > 40 && h > 40)) return layout;
    // Fit without pan: translation drags offset the fitted
    // graph instead of being cancelled by the fit.
    const savedPanX = panX, savedPanY = panY;
    panX = 0; panY = 0;
    try {
      return computeLayoutFit(az, el, w, h, fontSize, yInfo,
                              layout);
    } finally {
      panX = savedPanX; panY = savedPanY;
    }
  }
  function computeLayoutFit(az, el, w, h, fontSize, yInfo,
                            layout) {
    if (props.topViewMode) {
      // 2D-like fill (DLL v30): the surface rectangle fills
      // the area between the axis strips and the title,
      // with independent x/y scales.
      let fontScale = fontSize > 0 ? fontSize / 10 : 1;
      fontScale = Math.max(0.6, Math.min(1.6, fontScale));
      const strip = props.graphOnly ? 0 : 56 * fontScale;
      const ext = props.graphOnly ? 0 : 34 * fontScale;
      const titleReserve = (props.titleVisible
          ? (props.titleFontSize || 10) + 10 : 0)
        + (props.subtitleVisible
            ? (props.subtitleFontSize || 10) + 8 : 0) + 8;
      const fv = topFreqVertical();
      const left = 6 + (fv && props.xAxis.visible ? strip : 0);
      const right = w - 6 - (props.graphOnly ? 0
        : fv ? ext : (props.zAxis.visible ? strip : 0));
      const top = titleReserve + ext;
      const bottom = h - 6 -
        ((fv ? props.zAxis.visible : props.xAxis.visible)
          ? strip : 0);
      const availW = Math.max(40, right - left);
      const availH = Math.max(40, bottom - top);
      const cxPx = (left + right) / 2, cyPx = (top + bottom) / 2;
      return {
        s: 1, sx: availW / h, sy: availH / h,
        ox: cxPx / w * 2 - 1, oy: 1 - cyPx / h * 2,
        cx: cxPx / w * 2 - 1, cy: 1 - cyPx / h * 2
      };
    }
    const am = arrowMetrics(w, h);
    // In TopView the fitted graph fills the canvas, so
    // reserve the chart-title block at the top (DLL layout)
    // instead of letting the cube slide under the title.
    const titleReserve = props.topViewMode
      ? (props.titleVisible ? (props.titleFontSize || 10) + 10 : 0)
        + (props.subtitleVisible
            ? (props.subtitleFontSize || 10) + 8 : 0) + 8
      : 8;
    const reserve = props.axisArrowVisible
      ? { left: am.ox + am.radius * 0.25,
          bottom: am.radius * 0.9 + 12,
          top: titleReserve, right: 8 }
      : { left: 8, bottom: 8, top: titleReserve, right: 8 };
    const availW = Math.max(40, w - reserve.left - reserve.right);
    const availH = Math.max(40, h - reserve.top - reserve.bottom);
    const H = 0.25 * (props.objectHeight || 1);
    for (let iter = 0; iter < 10; iter++) {
      const m = mvpFor(az, el, 1, w / h, layout);
      let minX = Infinity, maxX = -Infinity;
      let minY = Infinity, maxY = -Infinity;
      const eat = pt => {
        if (pt[0] < minX) minX = pt[0];
        if (pt[0] > maxX) maxX = pt[0];
        if (pt[1] < minY) minY = pt[1];
        if (pt[1] > maxY) maxY = pt[1];
      };
      for (const y of [-H, H]) for (const z of [-0.5, 0.5])
        for (const x of [-0.5, 0.5]) eat(projectFor(m, x, y, z, w, h));
      const panels = computePanelsRaw(az, el, w, h, fontSize,
                                     yInfo, layout, true);
      for (const panel of panels)
        if (!panel.hidden && panel.quad) panel.quad.forEach(eat);
      const bw = Math.max(1, maxX - minX), bh = Math.max(1, maxY - minY);
      const f = Math.min(availW / bw, availH / bh);
      // Center the bbox in the available rect (px -> NDC).
      // Scaling expands the bbox around the projected cube
      // origin, not the bbox center, so account for that
      // before computing the shift or the fit oscillates.
      const wantCx = reserve.left + availW / 2;
      const wantCy = reserve.top + availH / 2;
      const originPx = [(layout.ox * 0.5 + 0.5) * w,
                        (1 - (layout.oy * 0.5 + 0.5)) * h];
      const scaledCx = originPx[0]
        + f * ((minX + maxX) / 2 - originPx[0]);
      const scaledCy = originPx[1]
        + f * ((minY + maxY) / 2 - originPx[1]);
      const dxPx = wantCx - scaledCx;
      const dyPx = wantCy - scaledCy;
      layout = {
        s: layout.s * f,
        ox: layout.ox + dxPx / w * 2,
        oy: layout.oy - dyPx / h * 2,
        // Fitted bbox center in NDC: the zoom pivot.
        cx: wantCx / w * 2 - 1,
        cy: 1 - wantCy / h * 2
      };
      if (Math.abs(f - 1) < 0.01
          && Math.abs(dxPx) < 1 && Math.abs(dyPx) < 1) break;
    }
    return layout;
  }

  // ---- Axis panel geometry ----------------------------------
  // For each axis, pick the silhouette edge: among the four
  // cube edges parallel to the axis, the one whose projected
  // midpoint is farthest from the projected cube center
  // perpendicular to the axis. The strip extends outward, away
  // from the center, so it never folds over the surface.
  // Opposite silhouette edges tie by symmetry, so the score
  // also prefers the DLL placement: X below (strip downward),
  // Z on the right face (right side, strip downward), Y on
  // the left; the original DrawAxis() edge breaks remaining
  // ties. Rotating moves each panel to the visible side.
  // Screen coordinates here are CSS pixels, y down.
  function originalEdges(m, az) {
    // View-space z row of the modelview, as in the core.
    const vm = [m[2], m[6], m[10]];
    const xSide = vm[0] > 0 ? -1 : 1;
    const zFront = vm[2] >= 0 ? -1 : 1;
    let azNorm = ((az + 180) % 360 + 360) % 360 - 180;
    const azAbs = Math.abs(azNorm);
    const azFromFront = azAbs <= 90 ? azAbs : 180 - azAbs;
    const yAtBack = azFromFront < 45 || azNorm === -45;
    const yX = yAtBack ? xSide : -xSide;
    const yZ = yAtBack ? -zFront : zFront;
    const h = 0.5, hy = 0.25 * (props.objectHeight || 1);
    return [
      [[-h, -hy, zFront * h], [h, -hy, zFront * h]], // X
      [[yX * h, -hy, yZ * h], [yX * h, hy, yZ * h]], // Y
      [[xSide * h, -hy, -h], [xSide * h, -hy, h]]    // Z
    ];
  }
  function axisEdges(axis) {
    // Four cube edges parallel to axis (0=X, 1=Y, 2=Z),
    // endpoints at value min -> max.
    const edges = [];
    for (const s1 of [-0.5, 0.5]) for (const s2 of [-0.5, 0.5]) {
      const a = [0, 0, 0], b = [0, 0, 0];
      const fixed = [0, 1, 2].filter(k => k !== axis);
      a[axis] = -0.5; b[axis] = 0.5;
      a[fixed[0]] = b[fixed[0]] = s1;
      a[fixed[1]] = b[fixed[1]] = s2;
      const hy = 0.25 * (props.objectHeight || 1);
      a[1] *= hy / 0.5; b[1] *= hy / 0.5;
      edges.push([a, b]);
    }
    return edges;
  }
  function computePanels(az, el, zm, w, h, fontSize, yInfo) {
    const layout = computeLayout(az, el, w, h, fontSize, yInfo);
    lastLayout = layout;
    return computePanelsRaw(az, el, w, h, fontSize, yInfo,
                            layout, false, zm);
  }
  // noClamp is set while computeLayout measures the bbox, so
  // the fit sees the true panel extent; at zoom <= 1 the
  // final panels are shifted minimally into the canvas as a
  // safety net. Above zoom 1 they must stay attached to the
  // cube edge (clamping detached them from the graph while
  // zooming), so they simply run off-canvas like the DLL.
  function computePanelsRaw(az, el, w, h, fontSize, yInfo,
                            layout, noClamp, zm) {
    const m = mvpFor(az, el, zm || 1, w / Math.max(1, h), layout);
    const center = projectFor(m, 0, 0, 0, w, h);
    const orig = originalEdges(m, az);
    let fontScale = fontSize > 0 ? fontSize / 10 : 1;
    fontScale = Math.max(0.6, Math.min(1.6, fontScale));
    const tickGen = (a, axisIdx) => {
      if (props.topViewMode && a.scale !== "Logarithmic"
          && a.max > a.min) {
        // Original nice steps: 0,25,...150,168 and
        // 0,0.1,...0.9,0.994 (endpoints included).
        const fv = topFreqVertical();
        const target = ((axisIdx === 0) === fv) ? 7 : 10;
        const raw = (a.max - a.min) / target;
        const mag = Math.pow(10, Math.floor(Math.log10(raw)));
        let step = mag, bestErr = Infinity;
        for (const f of [1, 2, 2.5, 5, 10]) {
          const cand = f * mag;
          const err = Math.abs(Math.log(cand / raw));
          if (err < bestErr) { bestErr = err; step = cand; }
        }
        const t = [a.min];
        let v = Math.ceil((a.min + step * 1e-9) / step) * step;
        while (v < a.max - step * 1e-6 && t.length < 15) {
          t.push(v); v += step;
        }
        t.push(a.max);
        return t;
      }
      if (a.scale === "Logarithmic" && a.min > 0 && a.max > a.min) {
        const t=[]; for(let k=0;k<=4;k++)
          t.push(a.min*Math.pow(a.max/a.min,k/4)); return t;
      }
      const t=[]; for(let k=0;k<=4;k++) t.push(a.min+(a.max-a.min)*k/4);
      return t;
    };
    const defs = [
      { axis: 0, name: "X", cfg: props.xAxis,
        title: props.topViewMode ? "[" + props.xAxis.unit + "]"
          : "XAxis[" + props.xAxis.unit + "]",
        ticks: tickGen(props.xAxis, 0),
        min: props.xAxis.min, max: props.xAxis.max },
      { axis: 1, name: "Y", cfg: props.yAxis, title: yInfo.title,
        ticks: yInfo.ticks, min: yInfo.lo, max: yInfo.hi },
      { axis: 2, name: "Z", cfg: props.zAxis,
        title: props.topViewMode ? "[" + props.zAxis.unit + "]"
          : "ZAxis[" + props.zAxis.unit + "]",
        ticks: tickGen(props.zAxis, 2),
        min: props.zAxis.min, max: props.zAxis.max }
    ];
    return defs.map(def => {
      const portrait = def.axis === 1;
      // Silhouette edge selection with placement preference.
      const bonus = 0.06 * Math.min(w, h);
      let best = null;
      for (const edge of axisEdges(def.axis)) {
        const A = projectFor(m, edge[0][0], edge[0][1], edge[0][2], w, h);
        const B = projectFor(m, edge[1][0], edge[1][1], edge[1][2], w, h);
        const mid = [(A[0] + B[0]) / 2, (A[1] + B[1]) / 2];
        let d = [B[0] - A[0], B[1] - A[1]];
        const len = Math.hypot(d[0], d[1]);
        const rel = [mid[0] - center[0], mid[1] - center[1]];
        let dist, nOut;
        if (len < 1e-6) {
          // Axis pointing at the viewer: edge projects to a
          // point (Y from directly above/below).
          d = portrait ? [0, -1] : [1, 0];
          dist = Math.hypot(rel[0], rel[1]);
          nOut = [0, 1];
        } else {
          d = [d[0] / len, d[1] / len];
          const along = rel[0] * d[0] + rel[1] * d[1];
          const perp = [rel[0] - along * d[0], rel[1] - along * d[1]];
          dist = Math.hypot(perp[0], perp[1]);
          nOut = dist > 1e-6
            ? [perp[0] / dist, perp[1] / dist] : [-d[1], d[0]];
        }
        let score = dist;
        if (def.axis === 0 && nOut[1] > 0) score += bonus; // X below
        if (def.axis === 2) {                              // Z right
          if (mid[0] > center[0]) score += bonus;
          if (edge[0][1] < 0) score += bonus; // bottom edge of the face
        }
        if (def.axis === 1 && mid[0] < center[0])
          score += bonus / 3;                              // Y left
        const isOrig = edge[0].every((v, k) => v === orig[def.axis][0][k])
          && edge[1].every((v, k) => v === orig[def.axis][1][k]);
        if (isOrig) score += 0.01;
        const cand = { edge, A, B, mid, d, len, dist, score };
        if (!best || score > best.score) best = cand;
      }
      if (props.topViewMode && def.axis !== 1) {
        // Original placement: frequency X strip on the
        // left, Z strip along the bottom (position maps:
        // X bottom, Z right). Model edges, min -> max.
        const hy2 = 0.25 * (props.objectHeight || 1);
        const fv = topFreqVertical();
        const fixed = def.axis === 0
          ? [[-0.5, -hy2, fv ? -0.5 : -0.5],
             [0.5, -hy2, fv ? -0.5 : -0.5]]
          : (fv ? [[-0.5, -hy2, -0.5], [-0.5, -hy2, 0.5]]
                : [[0.5, -hy2, -0.5], [0.5, -hy2, 0.5]]);
        const A = projectFor(m, fixed[0][0], fixed[0][1], fixed[0][2], w, h);
        const B = projectFor(m, fixed[1][0], fixed[1][1], fixed[1][2], w, h);
        const d0 = [B[0] - A[0], B[1] - A[1]];
        const len0 = Math.hypot(d0[0], d0[1]) || 1;
        best = { edge: fixed, A, B,
                 mid: [(A[0] + B[0]) / 2, (A[1] + B[1]) / 2],
                 d: [d0[0] / len0, d0[1] / len0], len: len0 };
      }
      const panel = {
        name: def.name, title: def.title, ticks: def.ticks, cfg: def.cfg,
        min: def.min, max: def.max, portrait, hidden: false,
        edge: best.edge, A: best.A, B: best.B, len: best.len,
        fontScale
      };
      if (!def.cfg.visible || (portrait && best.len < 72 * fontScale)) {
        // Y nearly pointing at the viewer (top/bottom view):
        // labels would pile up. Hide until readable again.
        panel.hidden = true;
        return panel;
      }
      let d = best.d;             // value min -> max on screen
      let n, r, S, E;             // outward, reading dir, quad ends
      let flipped = false, tickReversed = false, glyphUpOutward = false;
      if (portrait) {
        // Strip sideways, away from the cube center; the sheet
        // runs bottom -> top on screen so glyphs stay upright
        // at any elevation (tick order reverses past +/-90).
        n = [best.mid[0] >= center[0] ? 1 : -1, 0];
        flipped = n[0] < 0;
        S = best.A; E = best.B;
        if (d[1] > 0) { // max below min on screen (y down)
          tickReversed = true;
          S = best.B; E = best.A; d = [-d[0], -d[1]];
        }
        r = d;
      } else {
        // Strip outward from the silhouette edge. Glyph up is
        // whichever of +/-n points up-screen; reading direction
        // r follows, and the tick order derives from r vs the
        // value direction, so glyphs never mirror or flip.
        n = [-d[1], d[0]];
        if (n[0] * (best.mid[0] - center[0])
            + n[1] * (best.mid[1] - center[1]) < 0)
          n = [-n[0], -n[1]];
        glyphUpOutward = n[1] < 0 || (n[1] === 0 && n[0] > 0);
        const up = glyphUpOutward ? n : [-n[0], -n[1]];
        r = [-up[1], up[0]];
        tickReversed = (r[0] * d[0] + r[1] * d[1] < 0);
        flipped = tickReversed;
        S = tickReversed ? best.B : best.A;
        E = tickReversed ? best.A : best.B;
      }
      const width = (portrait ? 76 : 56) * fontScale;
      const ext = (portrait ? 24 : 34) * fontScale;
      // Strongly foreshortened axis: expand symmetrically to a
      // minimum length so tick labels do not pile up.
      const minLen = (portrait ? 80 : 120) * fontScale;
      let effLen = best.len;
      S = [S[0], S[1]]; E = [E[0], E[1]];
      if (effLen < minLen) {
        const grow = (minLen - effLen) / 2;
        S[0] -= r[0] * grow; S[1] -= r[1] * grow;
        E[0] += r[0] * grow; E[1] += r[1] * grow;
        effLen = minLen;
      }
      const quadLen = effLen + 2 * ext;
      panel.tickFractions = def.ticks.map(v => {
        let vf;
        if (def.cfg.scale === "Logarithmic"
            && def.min > 0 && def.max > def.min && v > 0)
          vf = Math.log(v / def.min) / Math.log(def.max / def.min);
        else
          vf = def.max !== def.min
            ? (v - def.min) / (def.max - def.min) : 0;
        let along = effLen * vf;
        if (tickReversed) along = effLen - along;
        return (ext + along) / quadLen;
      });
      panel.flipped = flipped;
      panel.tickReversed = tickReversed;
      panel.glyphUpOutward = glyphUpOutward;
      panel.n = n; panel.r = r;
      panel.width = width; panel.ext = ext; panel.effLen = effLen;
      const q0 = [S[0] - r[0] * ext, S[1] - r[1] * ext];
      const q1 = [E[0] + r[0] * ext, E[1] + r[1] * ext];
      const q2 = [q1[0] + n[0] * width, q1[1] + n[1] * width];
      const q3 = [q0[0] + n[0] * width, q0[1] + n[1] * width];
      panel.quad = [q0, q1, q2, q3];
      panel.quadLen = quadLen;
      if (!noClamp && (zm || 1) <= 1) {
        let minX = Infinity, maxX = -Infinity;
        let minY = Infinity, maxY = -Infinity;
        for (const q of panel.quad) {
          minX = Math.min(minX, q[0]); maxX = Math.max(maxX, q[0]);
          minY = Math.min(minY, q[1]); maxY = Math.max(maxY, q[1]);
        }
        let sx = 0, sy = 0;
        if (minX < 2) sx = 2 - minX;
        else if (maxX > w - 2) sx = (w - 2) - maxX;
        if (minY < 2) sy = 2 - minY;
        else if (maxY > h - 2) sy = (h - 2) - maxY;
        if (sx || sy)
          panel.quad = panel.quad.map(q => [q[0] + sx, q[1] + sy]);
        panel.shift = [sx, sy];
      }
      return panel;
    });
  }

  // ---- Axis sheet (one texture per axis) --------------------
  // The sheet holds only tick values and the axis title, on a
  // transparent background, as in the original. Variants keep
  // glyphs upright and unmirrored on whichever side the strip
  // lands (the original LeftTextureObject idea).
  function buildSheet(panel) {
    const cv = document.createElement("canvas");
    const ctx = cv.getContext("2d");
    const fs = panel.fontScale;
    const labels = panel.ticks.map(v => formatTick(v, panel.cfg));
    // Sheet size follows the on-screen quad (4x supersample),
    // so glyphs keep their true aspect at any edge length
    // instead of being squeezed along a fixed 8:1 sheet.
    const SS = 4;
    const quadLen = panel.quadLen || (panel.effLen + 2 * panel.ext);
    const setFont = px => {
      ctx.font = px + "px Arial, sans-serif";
      return px;
    };
    // Shrink a font until the text fits maxW sheet px.
    const fitFont = (text, px, maxW) => {
      setFont(px);
      const w = ctx.measureText(text).width;
      if (w > maxW && w > 0) px = Math.max(8, px * maxW / w);
      return setFont(px);
    };
    if (panel.portrait) {
      cv.width = Math.max(64, Math.round(panel.width * SS));
      cv.height = Math.max(64, Math.round(quadLen * SS));
      ctx.fillStyle = props.colors[panel.name.toLowerCase()+"AxisFont"] || "#1a1a1a";
      ctx.textAlign = "center";
      ctx.textBaseline = "middle";
      // Tick labels near the edge, about 13 px on screen at
      // font size 10 (panel width 76), never wider than the
      // label column.
      const labelPx = 13 * fs * SS;
      labels.forEach((s, i) => {
        const cy = (1 - panel.tickFractions[i]) * cv.height;
        fitFont(s, labelPx, cv.width * 0.62);
        ctx.save();
        ctx.translate(cv.width * 0.34, cy);
        if (panel.flipped) ctx.scale(-1, 1);
        ctx.fillText(s, 0, 0);
        ctx.restore();
      });
      // Title reading bottom-to-top along the outer side,
      // shrunk to the strip length so its ends never clip.
      if (props.topViewMode) ctx.fillStyle = "#ff0000";
      fitFont(panel.title, labelPx, cv.height * 0.92);
      ctx.save();
      ctx.translate(cv.width * 0.85, cv.height / 2);
      if (panel.flipped) ctx.scale(-1, 1);
      ctx.rotate(-Math.PI / 2);
      ctx.fillText(panel.title, 0, 0);
      ctx.restore();
    } else {
      cv.width = Math.max(64, Math.round(quadLen * SS));
      cv.height = Math.max(64, Math.round(panel.width * SS));
      ctx.fillStyle = props.colors[panel.name.toLowerCase()+"AxisFont"] || "#1a1a1a";
      ctx.textAlign = "center";
      ctx.textBaseline = "middle";
      const draw = (s, cx, cy, fontPx, maxW) => {
        fitFont(s, fontPx, maxW);
        ctx.save();
        ctx.translate(cx, cy);
        // Strip extends up-screen: flip glyphs vertically in
        // the sheet (original up=(0,+1) variant). The quad
        // mapping is then a reflection, so the flip makes
        // glyphs upright and unmirrored on screen; rotating
        // by PI instead would mirror them. Row order (edge
        // -> ticks -> title) is unchanged.
        if (panel.glyphUpOutward) ctx.scale(1, -1);
        ctx.fillText(s, 0, 0);
        ctx.restore();
      };
      // Tick row near the edge, title outward; about 13-14 px
      // on screen at font size 10 (panel width 56).
      const tickSpacing = labels.length > 1
        ? cv.width / labels.length : cv.width;
      labels.forEach((s, i) =>
        draw(s, panel.tickFractions[i] * cv.width,
             cv.height * 0.27, 13 * fs * SS, tickSpacing * 0.96));
      if (props.topViewMode) ctx.fillStyle = "#ff0000";
      draw(panel.title, cv.width / 2, cv.height * 0.76,
           14 * fs * SS, cv.width * 0.92);
    }
    return cv;
  }
  function sheetKey(panel) {
    return [panel.name, panel.title, panel.ticks.join(","),
      panel.flipped, panel.tickReversed, panel.glyphUpOutward,
      panel.fontScale.toFixed(2), panel.cfg.format, panel.cfg.precision,
      props.colors[panel.name.toLowerCase()+"AxisFont"],
      Math.round((panel.quadLen || panel.effLen) / 8),
      Math.round(panel.width)].join("|");
  }

  // ---- Surface rendering ------------------------------------
  function hexRgb(hex) {
    const n = parseInt(String(hex).replace("#",""), 16);
    return [((n>>16)&255)/255, ((n>>8)&255)/255, (n&255)/255];
  }
  // Height -> 0..1 fraction of this frame's own min/max:
  // DLL build_surface_vertices normalizes by the frame data
  // range under every scale and every Y level (manual,
  // widening plain interval, Function), so the surface
  // always fills the box half-height [-0.25, 0.25] even
  // though the Y axis interval only widens. Non-finite
  // heights land on the floor.
  function yFraction(h) {
    if (!isFinite(h)) return 0;
    const f = (h - surfLo) / Math.max(1e-9, surfHi - surfLo);
    return isFinite(f) ? Math.max(0, Math.min(1, f)) : 0;
  }
  function itemBrightness(item) {
    if (!item) return 1;
    // DLL fixed-pipeline lighting: Ambient/255 plus
    // Diffuse/255 times the normal/light dot product.
    // The dot product itself is per vertex (vertexLight);
    // this is only the flat fallback for line work.
    if (!item.light) return 1;
    return item.ambient / 255 + item.diffuse / 255 * 0.7;
  }
  // Eye-space vertex normals from the height gradient,
  // rotated with the same convention as mvpFor, so slopes
  // facing the DLL light (20,20,-20 eye space) brighten
  // and slopes facing away darken, as in the DLL Gouraud
  // shading. Recomputed per frame in buildBuffer.
  let eyeNormals = null;
  function computeEyeNormals() {
    const a = azimuth * Math.PI / 180;
    const e = elevation * Math.PI / 180;
    const cx = Math.cos(-e), sx = Math.sin(-e);
    const cy = Math.cos(-a), sy = Math.sin(-a);
    const H = 0.25 * (props.objectHeight || 1);
    const yAt = (i, j) => -H + 2 * H *
      yFraction(heights[Math.max(0, Math.min(NZ - 1, j)) * NX
        + Math.max(0, Math.min(NX - 1, i))]);
    eyeNormals = new Float32Array(NX * NZ * 3);
    const dx = 1 / (NX - 1), dz = 1 / (NZ - 1);
    for (let j = 0; j < NZ; j++) for (let i = 0; i < NX; i++) {
      const gx = (yAt(i + 1, j) - yAt(i - 1, j)) / (2 * dx);
      const gz = (yAt(i, j + 1) - yAt(i, j - 1)) / (2 * dz);
      let nx = -gx, ny = 1, nz = -gz;
      const l = Math.hypot(nx, ny, nz) || 1;
      nx /= l; ny /= l; nz /= l;
      const o = (j * NX + i) * 3;
      eyeNormals[o] = cy * nx + sy * nz;
      eyeNormals[o + 1] = sx * sy * nx + cx * ny - sx * cy * nz;
      eyeNormals[o + 2] = -cx * sy * nx + sx * ny + cx * cy * nz;
    }
  }
  function vertexLight(item, i, j, flatY) {
    if (!item || (!item.light && !props.topViewMode)) return 1;
    // TopView hillshade parity with the DLL: low ambient,
    // strong oblique diffuse, exaggerated slope tilt.
    const top = !!props.topViewMode;
    const amb = Math.max(0, Math.min(255, item.ambient)) / 255
      * (top ? 0.35 : 1);
    const dif = top
      ? Math.min(1.25,
          Math.max(0, Math.min(255, item.diffuse)) / 255 * 1.5)
      : Math.max(0, Math.min(255, item.diffuse)) / 255;
    let n;
    if (flatY != null || !eyeNormals) {
      // Flat map/ceiling: model normal is +Y (or -Y floor).
      const e = elevation * Math.PI / 180;
      const sgn = flatY != null && flatY < 0 ? -1 : 1;
      n = [0, sgn * Math.cos(e), sgn * Math.sin(-e)];
    } else {
      const o = (j * NX + i) * 3;
      n = [eyeNormals[o], eyeNormals[o + 1], eyeNormals[o + 2]];
    }
    const lx = top ? -16
      : item.lightX == null ? 20 : item.lightX;
    const ly = top ? 12
      : item.lightY == null ? 20 : item.lightY;
    const lz = top ? -13
      : item.lightZ == null ? -20 : item.lightZ;
    if (top && flatY == null) {
      n = [n[0] * 2.4, n[1] * 2.4, n[2]];
      const nl = Math.hypot(n[0], n[1], n[2]) || 1;
      n = [n[0] / nl, n[1] / nl, n[2] / nl];
    }
    const ll = Math.hypot(lx, ly, lz) || 1;
    const d = Math.max(0,
      (n[0] * lx + n[1] * ly + n[2] * lz) / ll);
    let b = amb + dif * d;
    if (item.phong) b *= 1.05;
    return b;
  }
  function colorFor(h, item) {
    const t = yFraction(h);
    let band = t;
    if ((item ? item.colorMode : props.colorMode) === "Flat") {
      // Discrete color bands (Color Number), shading smooth.
      const n = Math.max(2, Math.min(256,
        Math.round(props.colorNumber) || 32));
      band = (Math.min(n - 1, Math.floor(t * n)) + 0.5) / n;
    }
    // Selected color map (Color page); Default is the DLL
    // ramp formula, the others interpolate the 100 sampled
    // matplotlib entries. Flat quantized band above, so
    // bands and Smooth follow the same map.
    let rgb = colorMapRgb(props.colorMap, band);
    // Lighting is applied per vertex in the shader
    // (info.w); do not multiply here or it applies twice.
    return rgb;
  }
  function vertex(i, j) {
    const x = i / (NX - 1) - 0.5, z = j / (NZ - 1) - 0.5;
    const h = heights[j * NX + i];
    // DLL build_surface_vertices: y = (v - zmid) / zrange
    // * 0.5, i.e. the frame min/max fill [-0.25, 0.25].
    const f = yFraction(h);
    const y = (-0.25 + 0.5 * f) * (props.objectHeight || 1);
    return [x, y, z, h];
  }
  function buildBuffer() {
    let hmin = Infinity, hmax = -Infinity;
    for (const h of heights) {
      if (!isFinite(h)) continue;
      if (h < hmin) hmin = h; if (h > hmax) hmax = h;
    }
    if (!isFinite(hmin)) { hmin = 0; hmax = 1; }
    if (props.yAxis.manual) {
      // Manual Maximum/Range latch (DLL y_level_manual): the
      // canonical interval is kept until AutoScale or new
      // Function data; display values derive from it.
      yCanonInit();
      yWriteDisplay();
      yLo = props.yAxis.min; yHi = props.yAxis.max;
      if (!(yHi > yLo)) yHi = yLo + 1;
      yTicks = yAxisTicks(yLo, yHi);
      // Surface normalization is per-frame (DLL), even
      // under a manual Y level: only the axis labels keep
      // the manual interval.
      surfLo = hmin; surfHi = hmax;
      if (!(surfHi > surfLo)) surfHi = surfLo + 1;
    } else if (!functionMode) {
      // Plain data (DLL ag3d_set_surface): the first plain
      // frame levels exactly to the data interval, later
      // frames only widen it, so axis labels correspond to
      // the data instead of a leftover dB interval and do
      // not jitter as waves spawn and die.
      yCanonInit();
      if (!plainSurfaceActive && hmax - hmin < 1e-6) {
        // Waves are still fading in from zero; do not latch
        // a degenerate interval as the data level.
        yWriteDisplay();
        yLo = props.yAxis.min; yHi = props.yAxis.max;
        if (!(yHi > yLo)) yHi = yLo + 1;
        yTicks = yAxisTicks(yLo, yHi);
        surfLo = hmin; surfHi = hmax;
        if (!(surfHi > surfLo)) surfHi = surfLo + 1;
      } else if (!plainSurfaceActive) {
        yCanon.max = hmax; yCanon.min = hmin;
        plainSurfaceActive = true;
        yCanon.decades = ySignedSpanDecades(hmin, hmax, yRef());
        yCanonFix();
      } else if (hmax > yCanon.max || hmin < yCanon.min) {
        if (hmax > yCanon.max) yCanon.max = hmax;
        if (hmin < yCanon.min) yCanon.min = hmin;
        yCanon.decades = ySignedSpanDecades(
          yCanon.min, yCanon.max, yRef());
        yCanonFix();
      }
      if (plainSurfaceActive) {
        yWriteDisplay();
        yLo = props.yAxis.min; yHi = props.yAxis.max;
        if (!(yHi > yLo)) yHi = yLo + 1;
        yTicks = yAxisTicks(yLo, yHi);
        // Axis interval above only widens (DLL Y level);
        // the surface itself is normalized by this frame's
        // min/max, so a small wave still fills the box.
        surfLo = hmin; surfHi = hmax;
        if (!(surfHi > surfLo)) surfHi = surfLo + 1;
      }
    } else {
      // Function demo: canonical level from the linear
      // converted interval; display Maximum/Range/min derive
      // from it in the selected scale, so a later scale
      // switch converts instead of relabeling the same
      // numbers (DLL rebuild_function_surface).
      plainSurfaceActive = false;
      yCanon.max = functionLinMax; yCanon.min = functionLinMin;
      if (props.coordinate !== "Phase")
        yCanon.decades = ySignedSpanDecades(
          functionLinMin, functionLinMax, yRef());
      yCanonFix();
      yWriteDisplay();
      yLo = props.yAxis.min; yHi = props.yAxis.max;
      if (!(yHi > yLo)) yHi = yLo + 1;
      yTicks = yAxisTicks(yLo, yHi);
      surfLo = hmin; surfHi = hmax;
      if (!(surfHi > surfLo)) surfHi = surfLo + 1;
    }
    computeEyeNormals();
    const pos = [], col = [], info = [];
    // info per vertex: (height fraction, band count, use
    // ramp, brightness). Color Flat quantizes the fraction
    // per pixel in the fragment shader (the DLL band texture
    // with GL_NEAREST), so bands step like contour terraces
    // with no contour-line overlay and no extra CPU work.
    const pushV = (v, c, a, inf) => {
      pos.push(v[0],v[1],v[2]);
      col.push(c[0],c[1],c[2], a==null?1:a);
      const q = inf || [0,0,0,1];
      info.push(q[0],q[1],q[2],q[3]);
    };
    const line = (a,b,c,alpha) => { pushV(a,c,alpha); pushV(b,c,alpha); };
    let surfCount = 0;
    const surfStart = () => { surfCount = pos.length/3; };
    // Planes first (translucent quads + gridlines).
    const H = 0.25 * (props.objectHeight || 1);
    const planeQuads = {
      Front:[[-.5,-H,.5],[.5,-H,.5],[.5,H,.5],[-.5,H,.5]],
      Back:[[.5,-H,-.5],[-.5,-H,-.5],[-.5,H,-.5],[.5,H,-.5]],
      Left:[[-.5,-H,-.5],[-.5,-H,.5],[-.5,H,.5],[-.5,H,-.5]],
      Right:[[.5,-H,.5],[.5,-H,-.5],[.5,H,-.5],[.5,H,.5]],
      Top:[[-.5,H,.5],[.5,H,.5],[.5,H,-.5],[-.5,H,-.5]],
      Bottom:[[-.5,-H,-.5],[.5,-H,-.5],[.5,-H,.5],[-.5,-H,.5]]
    };
    const planeLines = [];
    const vm = (()=>{ const m=mvpFor(azimuth,elevation,1,1);
      return [m[2],m[6],m[10]]; })();
    const planeCenter = { Front:[0,0,.5], Back:[0,0,-.5],
      Left:[-.5,0,0], Right:[.5,0,0], Top:[0,H,0], Bottom:[0,-H,0] };
    for (const name in planeQuads) {
      if (props.topViewMode) break;
      const pl = props.planes[name];
      if (!pl.visible) continue;
      // Never draw a near vertical wall: it would cover the
      // surface. Only far walls (plus floor/ceiling, drawn
      // after the surface with depth test) are shown, as in
      // the original far-plane rendering.
      if (name!=="Top" && name!=="Bottom") {
        const c=planeCenter[name];
        if (c[0]*vm[0]+c[1]*vm[1]+c[2]*vm[2] > 0.01) continue;
      }
      if (props.autoYZ && (name==="Left"||name==="Right")) {
        // AutoYZ: keep only the far YZ plane.
        const farLeft = Math.sin(azimuth*Math.PI/180) >= 0;
        if ((name==="Left") !== farLeft) continue;
      }
      const q = planeQuads[name];
      // A textured plane shows the bitmap itself; the pale
      // fill would only wash it out, so skip the fill there
      // (gridlines below still draw).
      if (!planeTextureVisible(name)) {
        // DLL plane fill alpha: Transparent ? Alpha : 0.08.
        const a = pl.transparent
          ? Math.max(0, Math.min(255, pl.alpha)) / 255 : 0.08;
        const c = hexRgb(pl.color);
        pushV(q[0],c,a); pushV(q[1],c,a); pushV(q[2],c,a);
        pushV(q[0],c,a); pushV(q[2],c,a); pushV(q[3],c,a);
      }
      const gc = hexRgb(pl.gridColor);
      for (let k=1;k<4;k++) {
        const f=k/4, lerp=(u,v)=>u.map((x,i)=>x+(v[i]-x)*f);
        planeLines.push([lerp(q[0],q[1]), lerp(q[3],q[2]), gc, pl]);
        planeLines.push([lerp(q[0],q[3]), lerp(q[1],q[2]), gc, pl]);
      }
    }
    const planeCount = pos.length/3;
    surfStart();
    // DLL alpha rule (ApplyProperty): an item is opaque
    // unless Blending (transparency) is on, when
    // Alpha/255 applies (default Alpha 125). Loading a
    // plane bitmap does NOT force the surface
    // semi-transparent in the DLL; for the contour-over-
    // photo look the user enables Blending on the Graph3D
    // page, and draw() then renders planes/textures first
    // and the surface over them without depth writes.
    const alphaOf = item => item.blending
      ? Math.max(0, Math.min(255,
          item.alpha == null ? 125 : item.alpha)) / 255
      : 1;
    const drawItem = (item, yOff) => {
      if (!item.visible || !props.functionVisible) return;
      const type = item.graphType;
      const alpha = alphaOf(item);
      const mono = type.indexOf("Mono")===0 || type==="Complex";
      // GraphType and Color Flat/Smooth are independent
      // (DLL v12-v13): the type never rewrites the color
      // mode, and the color mode never rewrites the type.
      const effItem = item;
      const V = (i,j,flatY) => {
        const v = vertex(i,j);
        if (flatY != null) v[1] = flatY;
        v[1] += yOff || 0;
        return v;
      };
      const C = (h) => mono ? hexRgb(item.color) : colorFor(h, effItem);
      const bandN = (!mono && item.colorMode === "Flat")
        ? Math.max(2, Math.min(256,
            Math.round(props.colorNumber) || 32)) : 0;
      const tri = (a,b,c2) => {
        for (const vtx of [a,b,c2])
          pushV(vtx[0], C(vtx[1]), alpha,
            [yFraction(vtx[1]), bandN, mono ? 0 : 1,
             vertexLight(item, vtx[2], vtx[3], vtx[4])]);
      };
      const P = (i,j,flatY) =>
        [V(i,j,flatY), heights[j*NX+i], i, j, flatY];
      const isMap = type.indexOf("ContourMap")===0;
      const isLine = type.indexOf("ContourLine")===0;
      if (isMap || (!isLine && type!=="Mesh" && type!=="MeshNoHiddenLine"
          && type!=="LandScape" && type!=="Waterfall"
          && type!=="WaterfallNoHiddenLine" && type!=="Bar"
          && type.indexOf("Vector")!==0)) {
        const flatY = isMap ? (/Ceil/.test(type) ? H+0.01 : -H-0.01) : null;
        for (let j=0;j<NZ-1;j++) for (let i=0;i<NX-1;i++) {
          tri(P(i,j,flatY),P(i+1,j,flatY),P(i,j+1,flatY));
          tri(P(i+1,j,flatY),P(i+1,j+1,flatY),P(i,j+1,flatY));
        }
        surfStart();
      }
      // Line work is appended after surfCount via queue.
      const q = drawItem.queue;
      const L = (a,b,c) => q.push([a,b,c||hexRgb(item.color),alpha]);
      if (isLine || item.mesh || type==="Mesh" || type==="MeshNoHiddenLine"
          || type==="LandScape" || type.indexOf("Waterfall")===0) {
        const flatY = isLine ? (/Ceil/.test(type)?H+0.01:/Floor/.test(type)?-H-0.01:null) : null;
        const step = isLine ? 6 : 4;
        const rowsOnly = type.indexOf("Waterfall")===0 || type==="LandScape";
        for (let j=0;j<NZ;j+=step) for (let i=0;i<NX-1;i++)
          L(V(i,j,flatY), V(i+1,j,flatY), isLine?null:[0.15,0.15,0.15]);
        if (!rowsOnly) for (let i=0;i<NX;i+=step) for (let j=0;j<NZ-1;j++)
          L(V(i,j,flatY), V(i,j+1,flatY), isLine?null:[0.15,0.15,0.15]);
      }
      if (type==="Bar") {
        for (let j=2;j<NZ;j+=6) for (let i=2;i<NX;i+=6) {
          const v=V(i,j); L([v[0],-H,v[2]], v, C(heights[j*NX+i]));
        }
      }
      if (type.indexOf("Vector")===0) {
        const flatY = /Ceil/.test(type)?H+0.01:/Floor/.test(type)?-H-0.01:null;
        for (let j=2;j<NZ;j+=6) for (let i=2;i<NX;i+=6) {
          const v=V(i,j,flatY);
          L([v[0]-0.02,v[1],v[2]],[v[0]+0.02,v[1],v[2]],C(heights[j*NX+i]));
          L([v[0],v[1],v[2]-0.02],[v[0],v[1],v[2]+0.02],C(heights[j*NX+i]));
        }
      }
    };
    drawItem.queue = [];
    for (const item of props.graphItems) drawItem(item, 0);
    if (props.compareMode && props.graphItems.length)
      drawItem(Object.assign({}, props.graphItems[0],
        { graphType:"Mesh", color:"#0000ff" }), 0.03);
    for (const e of planeLines) {
      // Gridline style: dash/dot approximated by splitting.
      const pl=e[3];
      if (pl.gridStyle==="Solid") line(e[0],e[1],e[2],0.55);
      else {
        const n = pl.gridStyle==="Dot" ? 24 : 12;
        for (let k=0;k<n;k+=2) {
          const f1=k/n, f2=(k+1)/n;
          const lerp=(u,v,f)=>u.map((x,i)=>x+(v[i]-x)*f);
          line(lerp(e[0],e[1],f1), lerp(e[0],e[1],f2), e[2], 0.7);
        }
      }
    }
    for (const e of drawItem.queue) line(e[0],e[1],e[2],e[3]);
    // Cube edges in Graph Line Color.
    const corners=[];
    for (const y of [-H,H]) for (const z of [-0.5,0.5])
      for (const x of [-0.5,0.5]) corners.push([x,y,z]);
    const edgePairs=[[0,1],[2,3],[4,5],[6,7],[0,2],[1,3],
                     [4,6],[5,7],[0,4],[1,5],[2,6],[3,7]];
    for (const e of edgePairs)
      line(corners[e[0]],corners[e[1]],hexRgb(props.colors.graphLine));
    // The coordinate triad is drawn in screen space at the
    // lower left (drawAxisArrow), not in the cube buffer.
    // Cursors.
    const cursorLine=(pts,color,style)=>{
      const c=hexRgb(color);
      for(let k=0;k<pts.length-1;k++){
        if(style!=="Solid" && k%2===1) continue;
        line(pts[k],pts[k+1],c);
      }
    };
    if (cursor) {
      if (props.cursors.X.visible) {
        const pts=[]; for(let j=0;j<NZ;j++){const v=vertex(cursor.i,j);v[1]+=0.004;pts.push(v);}
        cursorLine(pts,props.colors.xCursor,props.cursors.X.style);
      }
      if (props.cursors.Z.visible) {
        const pts=[]; for(let i=0;i<NX;i++){const v=vertex(i,cursor.j);v[1]+=0.004;pts.push(v);}
        cursorLine(pts,props.colors.yCursor,props.cursors.Z.style);
      }
      if (props.cursors.Add.visible) {
        const v=vertex(cursor.i,cursor.j);
        cursorLine([[v[0]-0.05,v[1]+0.01,v[2]],[v[0]+0.05,v[1]+0.01,v[2]]],
          props.colors.addCursor,props.cursors.Add.style);
        cursorLine([[v[0],v[1]+0.01,v[2]-0.05],[v[0],v[1]+0.01,v[2]+0.05]],
          props.colors.addCursor,props.cursors.Add.style);
      }
    }
    const transparent = props.graphItems.some(
      i => i.visible && i.blending && i.alpha < 255);
    return { pos:new Float32Array(pos), col:new Float32Array(col),
             info:new Float32Array(info),
             surfCount, planeCount, transparent };
  }

  // Texture quad corners per plane, in (u,v) order
  // (0,0) (1,0) (1,1) (0,1) with the image top at v=1.
  // Front/Top/Bottom read correctly in the default view;
  // Back/Left/Right read correctly as far backdrop walls.
  // The quad is inset 0.002 toward the cube center so it
  // does not z-fight the translucent plane fill.
  function planeTextureCorners(name, H) {
    const e = 0.002, a = 0.5 - e, b = H - e;
    switch (name) {
      case "Front": return [[-0.5,-H,a],[0.5,-H,a],[0.5,H,a],[-0.5,H,a]];
      case "Back": return [[-0.5,-H,-a],[0.5,-H,-a],[0.5,H,-a],[-0.5,H,-a]];
      case "Left": return [[-a,-H,0.5],[-a,-H,-0.5],[-a,H,-0.5],[-a,H,0.5]];
      case "Right": return [[a,-H,-0.5],[a,-H,0.5],[a,H,0.5],[a,H,-0.5]];
      case "Top": return [[-0.5,b,-0.5],[0.5,b,-0.5],[0.5,b,0.5],[-0.5,b,0.5]];
      default: return [[-0.5,-b,-0.5],[0.5,-b,-0.5],[0.5,-b,0.5],[-0.5,-b,0.5]];
    }
  }
  function planeTextureUV(pl) {
    let uv = [[0,0],[1,0],[1,1],[0,1]];
    if (pl.flipH) uv = uv.map(u => [1-u[0], u[1]]);
    if (pl.flipV) uv = uv.map(u => [u[0], 1-u[1]]);
    const r = ((pl.rotate % 4) + 4) % 4;
    for (let k = 0; k < r; k++) uv = [uv[3], uv[0], uv[1], uv[2]];
    return uv;
  }
  function planeTextureAlpha(pl) {
    // DLL textured plane: Transparent ? Alpha : 0.92.
    return pl.transparent
      ? Math.max(0, Math.min(255, pl.alpha)) / 255 : 0.92;
  }
  function anyPlaneTexture() {
    return Object.keys(props.planes).some(planeTextureVisible);
  }
  function planeTextureVisible(name) {
    const pl = props.planes[name];
    return !!(pl && pl.visible && pl.texture && planeTex[name]
              && planeTex[name].img);
  }
  // Draw every visible textured plane at its own position,
  // with depth testing against the surface (same MVP depth
  // as the surface pass) and the plane Alpha. Called after
  // the surface and plane fills, before the line work, so
  // grid/cursor lines stay on top of the bitmap. The image
  // is uploaded only when it changed (dirty flag).
  function drawPlaneTextures() {
    const w = canvas.clientWidth, h = canvas.clientHeight;
    if (!w || !h) return;
    const names = Object.keys(props.planes)
      .filter(planeTextureVisible);
    if (!names.length) return;
    const m = mvpFor(azimuth, elevation, zoom, w / Math.max(1, h));
    const H = 0.25 * (props.objectHeight || 1);
    gl.useProgram(texProg);
    // Texture program uses locations 0/1 only; a leftover
    // enabled location 2 (main program info attribute)
    // can make some drivers drop the draw.
    gl.disableVertexAttribArray(2);
    gl.enable(gl.DEPTH_TEST);
    gl.depthMask(false);
    gl.enable(gl.BLEND);
    gl.blendFunc(gl.SRC_ALPHA, gl.ONE_MINUS_SRC_ALPHA);
    gl.uniform1i(texLoc, 0);
    for (const name of names) {
      const pl = props.planes[name];
      const entry = planeTex[name];
      if (!entry.glTex) { entry.glTex = gl.createTexture(); entry.dirty = true; }
      gl.bindTexture(gl.TEXTURE_2D, entry.glTex);
      if (entry.dirty) {
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MIN_FILTER, gl.LINEAR);
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MAG_FILTER, gl.LINEAR);
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_S, gl.CLAMP_TO_EDGE);
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_T, gl.CLAMP_TO_EDGE);
        gl.pixelStorei(gl.UNPACK_FLIP_Y_WEBGL, true);
        gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, gl.RGBA,
                      gl.UNSIGNED_BYTE, entry.img);
        gl.generateMipmap(gl.TEXTURE_2D);
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MIN_FILTER,
                         gl.LINEAR_MIPMAP_LINEAR);
        gl.pixelStorei(gl.UNPACK_FLIP_Y_WEBGL, false);
        entry.dirty = false;
      }
      gl.uniform1f(texAlphaLoc, planeTextureAlpha(pl));
      const corners = planeTextureCorners(name, H);
      const uv = planeTextureUV(pl);
      const verts = [];
      for (const k of [0,1,2,0,2,3]) {
        const c = corners[k];
        const px = m[0]*c[0] + m[4]*c[1] + m[8]*c[2] + m[12];
        const py = m[1]*c[0] + m[5]*c[1] + m[9]*c[2] + m[13];
        const pz = m[2]*c[0] + m[6]*c[1] + m[10]*c[2] + m[14];
        verts.push(px, py, pz, uv[k][0], uv[k][1]);
      }
      const buf = gl.createBuffer();
      gl.bindBuffer(gl.ARRAY_BUFFER, buf);
      gl.bufferData(gl.ARRAY_BUFFER, new Float32Array(verts),
                    gl.DYNAMIC_DRAW);
      gl.enableVertexAttribArray(0);
      gl.vertexAttribPointer(0, 3, gl.FLOAT, false, 20, 0);
      gl.enableVertexAttribArray(1);
      gl.vertexAttribPointer(1, 2, gl.FLOAT, false, 20, 12);
      gl.drawArrays(gl.TRIANGLES, 0, 6);
      gl.deleteBuffer(buf);
    }
    gl.depthMask(true);
    gl.disable(gl.BLEND);
  }
  function drawAxisPanels() {
    const w = canvas.clientWidth, h = canvas.clientHeight;
    if (!w || !h) return;
    const panels = lastPanels = computePanels(azimuth, elevation, zoom, w, h,
      props.axisFontSize,
      { lo: yLo, hi: yHi, ticks: yTicks, title: yAxisTitle() });
    gl.useProgram(texProg);
    // See drawPlaneTextures: location 2 must not stay
    // enabled (bound to the deleted info buffer) here,
    // or the axis panels silently fail to draw.
    gl.disableVertexAttribArray(2);
    gl.disable(gl.DEPTH_TEST);
    gl.enable(gl.BLEND);
    gl.blendFunc(gl.SRC_ALPHA, gl.ONE_MINUS_SRC_ALPHA);
    gl.uniform1f(texAlphaLoc, 1);
    panels.forEach((panel, idx) => {
      if (panel.hidden) return;
      const key = sheetKey(panel);
      if (!axisTex[idx] || axisTex[idx].key !== key) {
        if (!axisTex[idx]) {
          axisTex[idx] = { tex: gl.createTexture(), key: "" };
        }
        gl.bindTexture(gl.TEXTURE_2D, axisTex[idx].tex);
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MIN_FILTER,
                         gl.LINEAR);
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MAG_FILTER,
                         gl.LINEAR);
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_S,
                         gl.CLAMP_TO_EDGE);
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_T,
                         gl.CLAMP_TO_EDGE);
        gl.pixelStorei(gl.UNPACK_FLIP_Y_WEBGL, false);
        gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, gl.RGBA,
                      gl.UNSIGNED_BYTE, buildSheet(panel));
        gl.generateMipmap(gl.TEXTURE_2D);
        gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MIN_FILTER,
                         gl.LINEAR_MIPMAP_LINEAR);
        axisTex[idx].key = key;
      }
      gl.bindTexture(gl.TEXTURE_2D, axisTex[idx].tex);
      gl.uniform1i(texLoc, 0);
      // Screen-space quad: CSS pixels -> NDC. Sheet u runs
      // along the reading direction (landscape) or edge ->
      // outward (portrait); v runs edge -> outward (landscape)
      // or start -> end (portrait). Canvas row 0 is v = 0.
      const uv = panel.portrait
        ? [[0,1],[0,0],[1,0],[1,1]]
        : [[0,0],[1,0],[1,1],[0,1]];
      const verts = [];
      const order = [0, 1, 2, 0, 2, 3];
      for (const k of order) {
        const q = panel.quad[k];
        verts.push(q[0] / w * 2 - 1, 1 - q[1] / h * 2, 0,
                   uv[k][0], uv[k][1]);
      }
      const buf = gl.createBuffer();
      gl.bindBuffer(gl.ARRAY_BUFFER, buf);
      gl.bufferData(gl.ARRAY_BUFFER, new Float32Array(verts),
                    gl.DYNAMIC_DRAW);
      gl.enableVertexAttribArray(0);
      gl.vertexAttribPointer(0, 3, gl.FLOAT, false, 20, 0);
      gl.enableVertexAttribArray(1);
      gl.vertexAttribPointer(1, 2, gl.FLOAT, false, 20, 12);
      gl.drawArrays(gl.TRIANGLES, 0, 6);
      gl.deleteBuffer(buf);
    });
    gl.disable(gl.BLEND);
    gl.enable(gl.DEPTH_TEST);
  }
  // ---- Coordinate triad (original AxisArrow) ---------------
  // Three shaded arrows at the lower left, in screen space,
  // rotating with the view: red +X, green +Y, blue -Z (toward
  // the viewer in the original z-away convention). DLL
  // proportions: pipe from -0.5 to +0.5 of the tip length,
  // cone base at +0.5, tip at +1, cone radius 0.3, pipe
  // radius 0.05, 15 slices; size is one third of v6.
  // Returns screen-px triangles with per-vertex colors,
  // painter-sorted far to near, for headless tests.
  function axisArrowGeometry(az, el, w, h) {
    const am = arrowMetrics(w, h);
    const R = am.radius;
    const a = az * Math.PI / 180, e = el * Math.PI / 180;
    const cx = Math.cos(-e), sx = Math.sin(-e);
    const cy = Math.cos(-a), sy = Math.sin(-a);
    // View rotation rows, as in mvpFor (x right, y up, z away
    // from the viewer in the original convention, so a larger
    // view z is farther and paints first).
    const rot = v => [
      cy * v[0] + sy * v[2],
      sx * sy * v[0] + cx * v[1] - sx * cy * v[2],
      -cx * sy * v[0] + sx * v[1] + cx * cy * v[2]
    ];
    const arrows = [
      { dir: [1, 0, 0], rgb: [1, 0, 0] },        // +X red
      { dir: [0, 1, 0], rgb: [0, 1, 0] },        // +Y green
      { dir: [0, 0, -1], rgb: [0, 0, 1] }        // -Z blue
    ];
    const slices = 15, coneR = 0.3 * R, pipeR = 0.05 * R;
    // DLL GL_LIGHT0 position (20, 20, -20): on the viewer
    // side (view z is away from the viewer), so visible
    // faces are lit. The old +z light lit the far side and
    // the triad came out dark.
    const light = [20, 20, -20];
    const ll = Math.hypot(light[0], light[1], light[2]);
    const tris = [];
    const shade = (rgb, nView) => {
      const d = Math.max(0, (nView[0] * light[0]
        + nView[1] * light[1] + nView[2] * light[2]) / ll);
      // DLL material: ambient 0.35 + diffuse 0.90, plus a
      // specular highlight (0.45, shininess 24) toward the
      // viewer so cone/pipe curvature reads bright.
      const b = 0.35 + 0.90 * d;
      const hz = Math.max(0, -nView[2]);
      const spec = 0.45 * Math.pow(
        Math.max(0, (d * ll + hz) / (ll + 1)), 24);
      return [Math.min(1, rgb[0] * b + spec),
              Math.min(1, rgb[1] * b + spec),
              Math.min(1, rgb[2] * b + spec)];
    };
    for (const arrow of arrows) {
      const d = arrow.dir;
      const ref = Math.abs(d[1]) > 0.9 ? [1, 0, 0] : [0, 1, 0];
      let u = [ref[1] * d[2] - ref[2] * d[1],
               ref[2] * d[0] - ref[0] * d[2],
               ref[0] * d[1] - ref[1] * d[0]];
      const ul = Math.hypot(u[0], u[1], u[2]);
      u = u.map(v => v / ul);
      const v = [d[1] * u[2] - d[2] * u[1],
                 d[2] * u[0] - d[0] * u[2],
                 d[0] * u[1] - d[1] * u[0]];
      const ring = (sAlong, r, i) => {
        const t = i / slices * Math.PI * 2;
        const radial = [0, 1, 2].map(k =>
          Math.cos(t) * u[k] + Math.sin(t) * v[k]);
        const pt = [0, 1, 2].map(k =>
          d[k] * sAlong + radial[k] * r);
        return { pt, radial };
      };
      const emit = (verts) => {
        // verts: [{pt, normal}] in model space.
        const out = verts.map(({ pt, normal }) => {
          const pv = rot(pt), nv = rot(normal);
          return {
            x: am.ox + pv[0], y: am.oy - pv[1], z: pv[2],
            rgb: shade(arrow.rgb, nv)
          };
        });
        tris.push({ verts: out,
          z: (out[0].z + out[1].z + out[2].z) / 3 });
      };
      const tip = { pt: d.map(k => k * R), normal: d };
      for (let i = 0; i < slices; i++) {
        const b0 = ring(-0.5 * R, pipeR, i);
        const b1 = ring(-0.5 * R, pipeR, i + 1);
        const c0 = ring(0.5 * R, pipeR, i);
        const c1 = ring(0.5 * R, pipeR, i + 1);
        const P = (r) => ({ pt: r.pt, normal: r.radial });
        emit([P(b0), P(b1), P(c1)]);
        emit([P(b0), P(c1), P(c0)]);
        const k0 = ring(0.5 * R, coneR, i);
        const k1 = ring(0.5 * R, coneR, i + 1);
        // Cone normal tilted by the slope (radius/length).
        const slope = coneR / (0.5 * R);
        const inv = 1 / Math.sqrt(1 + slope * slope);
        const coneN = (r) => [0, 1, 2].map(k =>
          (r.radial[k] + d[k] * slope) * inv);
        emit([{ pt: k0.pt, normal: coneN(k0) },
              { pt: k1.pt, normal: coneN(k1) },
              { pt: tip.pt, normal: coneN(k0) }]);
        // Cone base cap, normal against the direction.
        const baseC = { pt: d.map(k => k * 0.5 * R),
                        normal: d.map(k => -k) };
        emit([baseC,
              { pt: k1.pt, normal: baseC.normal },
              { pt: k0.pt, normal: baseC.normal }]);
      }
    }
    tris.sort((t1, t2) => t2.z - t1.z);
    return { origin: [am.ox, am.oy], radius: R, tris };
  }
  function drawAxisArrow() {
    if (!props.axisArrowVisible) return;
    const w = canvas.clientWidth, h = canvas.clientHeight;
    if (!w || !h) return;
    const geo = axisArrowGeometry(azimuth, elevation, w, h);
    const pos = [], col = [];
    for (const tri of geo.tris) for (const vtx of tri.verts) {
      pos.push(vtx.x / w * 2 - 1, 1 - vtx.y / h * 2, 0);
      col.push(vtx.rgb[0], vtx.rgb[1], vtx.rgb[2], 1);
    }
    gl.useProgram(prog);
    bindColorMap();
    gl.disable(gl.DEPTH_TEST);
    gl.disable(gl.BLEND);
    gl.uniformMatrix4fv(mvpLoc, false, new Float32Array([
      1,0,0,0, 0,1,0,0, 0,0,1,0, 0,0,0,1]));
    const pb = gl.createBuffer();
    gl.bindBuffer(gl.ARRAY_BUFFER, pb);
    gl.bufferData(gl.ARRAY_BUFFER, new Float32Array(pos),
                  gl.DYNAMIC_DRAW);
    gl.enableVertexAttribArray(0);
    gl.vertexAttribPointer(0, 3, gl.FLOAT, false, 0, 0);
    const cb = gl.createBuffer();
    gl.bindBuffer(gl.ARRAY_BUFFER, cb);
    gl.bufferData(gl.ARRAY_BUFFER, new Float32Array(col),
                  gl.DYNAMIC_DRAW);
    gl.enableVertexAttribArray(1);
    gl.vertexAttribPointer(1, 4, gl.FLOAT, false, 0, 0);
    gl.disableVertexAttribArray(2);
    gl.vertexAttrib4f(2, 0, 0, 0, 1);
    gl.drawArrays(gl.TRIANGLES, 0, pos.length / 3);
    gl.deleteBuffer(pb); gl.deleteBuffer(cb);
    gl.enable(gl.DEPTH_TEST);
  }

  // ---- Cursor info split pane (v37) ----------------------
  // NVHLab shows cursor information in a split pane at
  // the right of the graph window (graph left, pane
  // right, divider drag adjusts the width, CursorInfo
  // Width is the pane width). The embedded object used
  // to print the same values as one line under the
  // graph, so they were neither separated nor readable
  // as blocks. Now the page is a row: graph column
  // (title/subtitle/canvas), divider, cursor pane; the
  // bottom line is only a status hint. The layout is
  // built here, not only in the HTML, so a cached older
  // content/taskpane page still splits.
  let cursorPaneEl = null, cursorSplitEl = null;
  let statusBarEl = null, splitDrag = null;
  let splitManualWidth = -1, splitPropWidthSeen = null;
  let splitLayoutKey = "", splitContentKey = null;
  function escapeHtml(t) {
    return String(t == null ? "" : t)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;")
      .replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }
  function clampSplitWidth(w, rowW) {
    w = Math.max(120, Math.min(420, Math.round(w) || 180));
    if (rowW > 0)
      w = Math.min(w, Math.max(110, Math.floor(rowW * 0.45)));
    return w;
  }
  function ensureSplitLayout() {
    if (cursorPaneEl && cursorSplitEl && statusBarEl)
      return true;
    if (typeof document === "undefined" || !canvas
        || !canvas.parentNode) return false;
    const info = document.getElementById("cursorInfo");
    if (!info) return false;
    let row = document.getElementById("graphRow");
    if (!row) {
      row = document.createElement("div");
      row.id = "graphRow";
      const col = document.createElement("div");
      col.id = "graphCol";
      canvas.parentNode.insertBefore(row, canvas);
      const title = document.getElementById("title");
      const sub = document.getElementById("subtitle");
      if (title) col.appendChild(title);
      if (sub) col.appendChild(sub);
      col.appendChild(canvas);
      row.appendChild(col);
      const split = document.createElement("div");
      split.id = "cursorSplit";
      row.appendChild(split);
      row.appendChild(info);
    }
    cursorPaneEl = info;
    cursorSplitEl = document.getElementById("cursorSplit");
    statusBarEl = document.getElementById("statusBar");
    if (!statusBarEl) {
      statusBarEl = document.createElement("div");
      statusBarEl.id = "statusBar";
      row.parentNode.insertBefore(statusBarEl,
                                  row.nextSibling);
    }
    row.style.cssText = "display:flex;flex-direction:row;"
      + "flex:1 1 auto;min-height:0;min-width:0;";
    const col = document.getElementById("graphCol");
    if (col) col.style.cssText = "display:flex;"
      + "flex-direction:column;flex:1 1 auto;"
      + "min-width:0;min-height:0;";
    cursorSplitEl.style.cssText = "flex:none;width:6px;"
      + "display:none;cursor:ew-resize;background:#d0d0d0;"
      + "border-left:1px solid #a0a0a0;"
      + "border-right:1px solid #a0a0a0;touch-action:none;";
    cursorSplitEl.title = "Drag to resize cursor info";
    cursorPaneEl.style.cssText = "flex:none;width:180px;"
      + "display:none;overflow:auto;padding:8px 10px;"
      + "font-size:12px;line-height:1.45;"
      + "word-break:break-word;background:#ffffff;"
      + "box-sizing:border-box;";
    statusBarEl.style.cssText = "padding:2px 10px;"
      + "font-size:12px;min-height:16px;flex:none;"
      + "white-space:nowrap;overflow:hidden;"
      + "text-overflow:ellipsis;";
    if (!cursorSplitEl._splitBound) {
      cursorSplitEl._splitBound = true;
      cursorSplitEl.addEventListener("pointerdown", e => {
        if (e.button !== 0 || !cursorPaneEl) return;
        e.preventDefault();
        try {
          cursorSplitEl.setPointerCapture(e.pointerId);
        } catch (err) {}
        splitDrag = { x: e.clientX,
                      w: cursorPaneEl.clientWidth };
      });
      cursorSplitEl.addEventListener("pointermove", e => {
        if (!splitDrag || !cursorPaneEl) return;
        const rowEl = cursorPaneEl.parentNode;
        splitManualWidth = clampSplitWidth(
          splitDrag.w - (e.clientX - splitDrag.x),
          rowEl ? rowEl.clientWidth : 0);
        splitLayoutKey = "";
        cursorPaneEl.style.width = splitManualWidth + "px";
      });
      const endDrag = () => {
        if (!splitDrag) return;
        splitDrag = null;
        if (splitManualWidth < 0) return;
        // Persist as CursorInfo Width, like dragging the
        // NVHLab pane edge: 2D stores pixels, the 3D page
        // keeps its original 1..10 width scale.
        if (mode2d && props2d) {
          props2d.cursorInfoWidth = Math.max(80,
            Math.min(400, splitManualWidth));
          splitPropWidthSeen = props2d.cursorInfoWidth;
          save2dState();
        } else {
          props.cursorInfoWidth = Math.max(1, Math.min(10,
            Math.round((splitManualWidth - 140) / 10)));
          splitPropWidthSeen =
            140 + props.cursorInfoWidth * 10;
          saveState();
        }
      };
      cursorSplitEl.addEventListener("pointerup", endDrag);
      cursorSplitEl.addEventListener("pointercancel",
                                     endDrag);
    }
    return true;
  }
  function cursorBlocksHtml(blocks) {
    return blocks.map((b, idx) => {
      let h = "";
      if (b.head)
        h += '<div style="font-weight:700;margin-top:'
          + (idx ? "12px" : "0") + ";"
          + (b.color ? "color:" + escapeHtml(b.color) + ";"
                     : "")
          + '">' + escapeHtml(b.head) + "</div>";
      for (const line of b.lines || [])
        h += "<div>" + escapeHtml(line) + "</div>";
      return h;
    }).join("");
  }
  // visible: pane shown; propWidthPx: CursorInfo Width
  // in pixels; blocks: [{head, color, lines}]; status:
  // bottom hint line. DOM is touched only on change, so
  // calling this every frame is cheap.
  function updateCursorSplit(visible, propWidthPx,
                             blocks, status) {
    if (!ensureSplitLayout()) return;
    if (propWidthPx !== splitPropWidthSeen) {
      // A property-page width change wins over an
      // earlier divider drag (NVHLab pane rule).
      if (splitPropWidthSeen !== null && !splitDrag)
        splitManualWidth = -1;
      splitPropWidthSeen = propWidthPx;
    }
    const rowEl = cursorPaneEl.parentNode;
    const rowW = rowEl ? rowEl.clientWidth : 0;
    const w = clampSplitWidth(
      splitManualWidth >= 0 ? splitManualWidth
                            : propWidthPx, rowW);
    const show = !!visible && rowW >= 260;
    const key = (show ? 1 : 0) + "|" + (show ? w : 0)
      + "|" + rowW;
    if (key !== splitLayoutKey) {
      splitLayoutKey = key;
      cursorPaneEl.style.display = show ? "block" : "none";
      cursorSplitEl.style.display = show ? "block" : "none";
      if (show) cursorPaneEl.style.width = w + "px";
      // The fixed Properties button sits at the top
      // right; keep it over the graph, not the pane.
      const propsBtn =
        document.getElementById("ag3dPropsBtn");
      if (propsBtn)
        propsBtn.style.right = show ? (w + 14) + "px"
                                    : "8px";
    }
    if (show) {
      const html = cursorBlocksHtml(blocks || []);
      if (html !== splitContentKey) {
        splitContentKey = html;
        cursorPaneEl.innerHTML = html;
      }
    }
    if (statusBarEl && status != null
        && statusBarEl.textContent !== status)
      statusBarEl.textContent = status;
  }
  // 3D cursor blocks, following the NVHLab pane items.
  function cursorPaneBlocks3d() {
    const ci = props.cursorItems || {};
    const anyItem = Object.keys(ci).some(k => ci[k])
      || props.graphInfoVisible;
    const visible = (props.cursorInfo
      || (props.autoCursorView && cursor)) && anyItem;
    const blocks = [];
    if (visible) {
      const xAt = i => props.xAxis.min
        + i / Math.max(1, NX - 1)
          * (props.xAxis.max - props.xAxis.min);
      const zAt = j => props.zAxis.min
        + j / Math.max(1, NZ - 1)
          * (props.zAxis.max - props.zAxis.min);
      const yUnit = props.yAxis.scale === "DB"
          && props.dbReference > 0
        ? "dB/" + formatRef(props.dbReference)
        : (props.yAxis.unit || "");
      const yLine = v => "Y = " + formatValue(v)
        + (yUnit ? " " + yUnit : "");
      const xLine = v => "X = " + formatValue(v)
        + (props.xAxis.unit ? " " + props.xAxis.unit : "");
      const zLine = v => "Z = " + formatValue(v)
        + (props.zAxis.unit ? " " + props.zAxis.unit : "");
      let mx = -Infinity, mn = Infinity;
      let mxi = 0, mxj = 0, mni = 0, mnj = 0;
      for (let j = 0; j < NZ; j++)
        for (let i = 0; i < NX; i++) {
          const v = heights[j * NX + i];
          if (!isFinite(v)) continue;
          if (v > mx) { mx = v; mxi = i; mxj = j; }
          if (v < mn) { mn = v; mni = i; mnj = j; }
        }
      const cur = cursor
        ? heights[cursor.j * NX + cursor.i] : NaN;
      if (ci.values || props.viewAllData)
        blocks.push({ head: "Cursor Values", lines: cursor
          ? [yLine(cur), xLine(xAt(cursor.i)),
             zLine(zAt(cursor.j))]
          : ["Y = -", "X = -", "Z = -"] });
      if (ci.indices)
        blocks.push({ head: "Cursor Indices", lines: [
          "X = index " + (cursor ? cursor.i + 1 : "-")
            + " of " + NX,
          "Z = index " + (cursor ? cursor.j + 1 : "-")
            + " of " + NZ] });
      if ((ci.maximum || props.viewAllData) && isFinite(mx))
        blocks.push({ head: "Maximum Value",
          lines: [yLine(mx), xLine(xAt(mxi)),
                  zLine(zAt(mxj))] });
      if ((ci.minimum || props.viewAllData) && isFinite(mn))
        blocks.push({ head: "Minimum Value",
          lines: [yLine(mn), xLine(xAt(mni)),
                  zLine(zAt(mnj))] });
      if (ci.deltaMax && cursor && isFinite(mx))
        blocks.push({ head: "DeltaMaximumValue Class",
          lines: [yLine(mx - cur),
                  xLine(xAt(mxi) - xAt(cursor.i)),
                  zLine(zAt(mxj) - zAt(cursor.j))] });
      if (ci.deltaMin && cursor && isFinite(mn))
        blocks.push({ head: "DeltaMinimumValue Class",
          lines: [yLine(cur - mn),
                  xLine(xAt(cursor.i) - xAt(mni)),
                  zLine(zAt(cursor.j) - zAt(mnj))] });
      if (ci.reverberation)
        blocks.push({ head: "ReverberationTime",
                      lines: ["n/a"] });
      if (props.graphInfoVisible && props.graphInfo)
        blocks.push({ head: "Graph Information",
                      lines: [props.graphInfo] });
    }
    return { visible, blocks };
  }
  // 2D cursor blocks: one block set per shown series
  // under ViewAllData (series name in its line color),
  // otherwise the active series, as in NVHLab.
  function cursorPaneBlocks2d(P) {
    const items = P.cursorItems || {};
    const anyItem = Object.keys(items).some(k => items[k])
      || P.viewGraphInfo;
    const visible = (P.cursorInfo
      || (P.autoCursorInfo && cursor2d !== null))
      && anyItem;
    const blocks = [];
    if (visible && data2d) {
      let shown;
      if (P.viewAllData) {
        shown = data2d.series
          .map((entry, si) => si)
          .filter(si => data2d.series[si].visible);
      } else {
        let si = Math.min(Math.max(0, P.activeSeries || 0),
                          data2d.series.length - 1);
        if (!data2d.series[si].visible) {
          const first = data2d.series
            .findIndex(entry => entry.visible);
          if (first >= 0) si = first;
        }
        shown = [si];
      }
      const yUnit = P.yUnitText || data2d.yUnit || "";
      const xUnit = P.xUnitText || data2d.xUnit || "";
      const yLine = v => "Y = " + formatValue(v)
        + (yUnit ? " " + yUnit : "");
      const xLine = v => "X = " + formatValue(v)
        + (xUnit ? " " + xUnit : "");
      for (const si of shown) {
        const entry = data2d.series[si];
        if (P.viewAllData && shown.length > 1)
          blocks.push({ head: entry.name,
                        color: seriesStyle2d(si).color,
                        lines: [] });
        let mx = -Infinity, mn = Infinity;
        let mxi = 0, mni = 0, ss = 0, nn = 0;
        entry.values.forEach((v, i) => {
          if (!isFinite(v)) return;
          if (v > mx) { mx = v; mxi = i; }
          if (v < mn) { mn = v; mni = i; }
          ss += v * v; nn++;
        });
        const cur = cursor2d !== null
            && cursor2d < entry.values.length
          ? entry.values[cursor2d] : NaN;
        const cx = cursor2d !== null
          ? xValue2d(data2d, cursor2d) : NaN;
        if (items.values)
          blocks.push({ head: "Cursor Values",
            lines: cursor2d !== null && isFinite(cur)
              ? [yLine(cur), xLine(cx)]
              : ["Y = -", "X = -"] });
        if (items.indices)
          blocks.push({ head: "Cursor Indices", lines: [
            "X = index "
              + (cursor2d !== null ? cursor2d + 1 : "-")
              + " of " + data2d.count,
            "Z = index 1 of 1"] });
        if (items.maximum && isFinite(mx))
          blocks.push({ head: "Maximum Value",
            lines: [yLine(mx),
                    xLine(xValue2d(data2d, mxi))] });
        if (items.minimum && isFinite(mn))
          blocks.push({ head: "Minimum Value",
            lines: [yLine(mn),
                    xLine(xValue2d(data2d, mni))] });
        if (items.deltaMax && isFinite(mx)
            && isFinite(cur))
          blocks.push({ head: "DeltaMaximumValue Class",
            lines: [yLine(mx - cur),
                    xLine(xValue2d(data2d, mxi) - cx)] });
        if (items.deltaMin && isFinite(mn)
            && isFinite(cur))
          blocks.push({ head: "DeltaMinimumValue Class",
            lines: [yLine(cur - mn),
                    xLine(cx - xValue2d(data2d, mni))] });
        if (items.reverberation)
          blocks.push({ head: "ReverberationTime",
                        lines: ["n/a"] });
        if (items.total && nn)
          blocks.push({ head: "Total",
            lines: [yLine(Math.sqrt(ss / nn))] });
      }
      if (P.viewGraphInfo)
        blocks.push({ head: "Graph Information", lines: [
          data2d.name + " (" + data2d.kind + ", "
          + data2d.count + " points)"] });
    }
    return { visible, blocks };
  }
  // Bind the selected color map texture for the main
  // program (unit 0). Default needs no texture: the shader
  // keeps the original ramp formula when u_cmap_use is 0.
  function bindColorMap() {
    if (!gl || !cmapLoc) return;
    const tex = cmapTex[props.colorMap];
    gl.activeTexture(gl.TEXTURE0);
    if (tex) gl.bindTexture(gl.TEXTURE_2D, tex);
    gl.uniform1i(cmapLoc, 0);
    gl.uniform1i(cmapUseLoc, tex ? 1 : 0);
  }
  function draw() {
    // Never let one bad frame kill the loop: a throw here
    // used to stop requestAnimationFrame and freeze the
    // display until reload.
    try { if (mode2d) draw2dFrame(); else drawFrame(); }
    catch (err) {
      if (!draw.reported) {
        draw.reported = true;
        if (typeof console !== "undefined") console.error(err);
      }
    }
    requestAnimationFrame(draw);
  }
  function drawFrame() {
    const t = paused ? (pauseStart - startTime - pauseAccum) / 1000
                     : (performance.now() - startTime - pauseAccum) / 1000;
    computeHeights(t);
    // Fit first so surface, planes, textures and panels all
    // share the same projection this frame.
    lastLayout = computeLayout(azimuth, elevation,
      canvas.clientWidth, canvas.clientHeight,
      props.axisFontSize,
      { lo: yLo, hi: yHi, ticks: yTicks, title: yAxisTitle() });
    const b = buildBuffer();
    gl.viewport(0, 0, canvas.width, canvas.height);
    const bg=hexRgb(props.colors.graphBack); gl.clearColor(bg[0],bg[1],bg[2],1);
    gl.clear(gl.COLOR_BUFFER_BIT | gl.DEPTH_BUFFER_BIT);
    gl.enable(gl.DEPTH_TEST);
    gl.useProgram(prog);
    bindColorMap();
    // Aspect from the CSS rect (the same w/h the layout
    // and axis panels use), not the rounded backing store:
    // at fractional DPR the two differ slightly and the
    // surface and panels disagreed.
    const aspect = canvas.clientWidth
      / Math.max(1, canvas.clientHeight);
    gl.uniformMatrix4fv(mvpLoc, false,
                        mvpFor(azimuth, elevation, zoom, aspect));
    const bind = (loc, data) => {
      const buf = gl.createBuffer();
      gl.bindBuffer(gl.ARRAY_BUFFER, buf);
      gl.bufferData(gl.ARRAY_BUFFER, data, gl.DYNAMIC_DRAW);
      gl.enableVertexAttribArray(loc);
      gl.vertexAttribPointer(loc, 3, gl.FLOAT, false, 0, 0);
      return buf;
    };
    const pb = bind(0, b.pos);
    const cb = gl.createBuffer();
    gl.bindBuffer(gl.ARRAY_BUFFER, cb);
    gl.bufferData(gl.ARRAY_BUFFER, b.col, gl.DYNAMIC_DRAW);
    gl.enableVertexAttribArray(1);
    gl.vertexAttribPointer(1, 4, gl.FLOAT, false, 0, 0);
    const ib = gl.createBuffer();
    gl.bindBuffer(gl.ARRAY_BUFFER, ib);
    gl.bufferData(gl.ARRAY_BUFFER, b.info, gl.DYNAMIC_DRAW);
    gl.enableVertexAttribArray(2);
    gl.vertexAttribPointer(2, 4, gl.FLOAT, false, 0, 0);
    const rebind = () => {
      gl.bindBuffer(gl.ARRAY_BUFFER, pb);
      gl.enableVertexAttribArray(0);
      gl.vertexAttribPointer(0, 3, gl.FLOAT, false, 0, 0);
      gl.bindBuffer(gl.ARRAY_BUFFER, cb);
      gl.enableVertexAttribArray(1);
      gl.vertexAttribPointer(1, 4, gl.FLOAT, false, 0, 0);
      gl.bindBuffer(gl.ARRAY_BUFFER, ib);
      gl.enableVertexAttribArray(2);
      gl.vertexAttribPointer(2, 4, gl.FLOAT, false, 0, 0);
    };
    gl.enable(gl.BLEND); gl.blendFunc(gl.SRC_ALPHA, gl.ONE_MINUS_SRC_ALPHA);
    if (b.transparent) {
      // Semi-transparent surface (Blending on, Alpha < 255):
      // plane fills and bitmaps first with no depth
      // writes, then the surface blends over them. Drawing
      // the surface first would let its depth hide the
      // bottom-plane photo except for a strip.
      gl.depthMask(false);
      gl.drawArrays(gl.TRIANGLES, 0, b.planeCount);
      drawPlaneTextures();
      gl.useProgram(prog);
      gl.enable(gl.BLEND);
      gl.blendFunc(gl.SRC_ALPHA, gl.ONE_MINUS_SRC_ALPHA);
      rebind();
      gl.uniformMatrix4fv(mvpLoc, false,
                          mvpFor(azimuth, elevation, zoom, aspect));
      gl.depthMask(false);
      gl.drawArrays(gl.TRIANGLES, b.planeCount,
                    b.surfCount - b.planeCount);
      gl.depthMask(true);
    } else {
      // Opaque surface first so it occludes far planes;
      // planes are translucent and must not write depth.
      gl.enable(gl.POLYGON_OFFSET_FILL);
      gl.polygonOffset(1, 1);
      gl.drawArrays(gl.TRIANGLES, b.planeCount,
                    b.surfCount - b.planeCount);
      gl.disable(gl.POLYGON_OFFSET_FILL);
      gl.depthMask(false);
      gl.drawArrays(gl.TRIANGLES, 0, b.planeCount);
      gl.depthMask(true);
      drawPlaneTextures();
    }
    gl.useProgram(prog);
    bindColorMap();
    gl.enable(gl.BLEND);
    gl.blendFunc(gl.SRC_ALPHA, gl.ONE_MINUS_SRC_ALPHA);
    rebind();
    gl.uniformMatrix4fv(mvpLoc, false,
                        mvpFor(azimuth, elevation, zoom, aspect));
    gl.drawArrays(gl.LINES, b.surfCount, b.pos.length / 3 - b.surfCount);
    gl.disableVertexAttribArray(2);
    gl.deleteBuffer(pb); gl.deleteBuffer(cb); gl.deleteBuffer(ib);
    drawAxisPanels();
    drawAxisArrow();
    // Cursor values live in the right split pane; the
    // bottom line is only the status hint.
    const pane3d = cursorPaneBlocks3d();
    const status3d = externalData
      ? externalData.name
        + "  (NVHLab data, drag: rotate, Ctrl+click: cursor,"
        + " right-click: Properties)"
      : functionMode
        ? "Function demo: " + props.coordinate
          + " / " + props.spectral + " / Acoustic "
          + props.acoustic + " / (jw)^" + props.jw
          + ", dB ref " + formatRef(props.dbReference)
          + "  (F: wave, right-click: Properties)"
        : "Wave demo  (F: Function, "
          + "right-click: Properties, Ctrl+click: cursor)";
    updateCursorSplit(pane3d.visible,
      140 + Math.max(1, Math.min(10,
        props.cursorInfoWidth || 1)) * 10,
      pane3d.blocks, status3d);
  }
  function pick(mx, my) {
    const w = canvas.clientWidth, h = canvas.clientHeight;
    const m = mvpFor(azimuth, elevation, zoom, w / Math.max(1, h));
    let best = null, bestD = 32 * 32;
    for (let j = 0; j < NZ; j++) for (let i = 0; i < NX; i++) {
      const v = vertex(i, j);
      const p = projectFor(m, v[0], v[1], v[2], w, h);
      const d = (p[0] - mx) ** 2 + (p[1] - my) ** 2;
      if (d < bestD) { bestD = d; best = { i, j }; }
    }
    if (best) cursor = best;
  }


  // ---- NVHLab payload (v17) --------------------------------
  // NVHLab embeds the graph data in the workbook custom XML
  // part (urn:aviss:nvhlab:graph) as JSON in a CDATA payload
  // element, and also as webextension properties. When such
  // a payload is present the add-in object shows that data
  // (drag rotate / zoom / pick / property sheet) instead of
  // the wave demo. Values are display values already (dB
  // when isDb), row-major nz rows of nx.
  // A property sheet is built from the graph shown when
  // it was first opened (Function list, title, axis
  // fields). Switching to another embedded graph kept
  // that sheet, so it showed the previous graph's
  // Function list (e.g. the Gabor demo item over an
  // Acoustic Map). Drop both sheets on a payload
  // change; the next open rebuilds from current data.
  function invalidatePropertySheets() {
    try {
      if (panel2dEl) { panel2dEl.remove(); panel2dEl = null; }
      sheet2dState = null;
    } catch (err) {}
    try {
      if (panelEl) { panelEl.remove(); panelEl = null; }
      sheetApi = null;
      if (sheetState) sheetState.open = false;
    } catch (err) {}
  }
  function applyNvhlabPayload(data) {
    if (!data || typeof data !== "object") return false;
    if (data.graphType === "2d" || Array.isArray(data.series))
      return apply2dPayload(data);
    mode2d = false; data2d = null;
    if (overlay2d) overlay2d.style.display = "none";
    const nx = data.nx | 0, nz = data.nz | 0;
    const values = data.values;
    if (nx < 2 || nz < 1 || !Array.isArray(values)
        || values.length < nx * nz) return false;
    // Resample onto the renderer grid (bilinear).
    for (let j = 0; j < NZ; j++) {
      const gz = nz === 1 ? 0 : j / (NZ - 1) * (nz - 1);
      const j0 = Math.floor(gz), j1 = Math.min(nz - 1, j0 + 1);
      const fz = gz - j0;
      for (let i = 0; i < NX; i++) {
        const gx = i / (NX - 1) * (nx - 1);
        const i0 = Math.floor(gx), i1 = Math.min(nx - 1, i0 + 1);
        const fx = gx - i0;
        const v00 = +values[j0 * nx + i0] || 0;
        const v10 = +values[j0 * nx + i1] || 0;
        const v01 = +values[j1 * nx + i0] || 0;
        const v11 = +values[j1 * nx + i1] || 0;
        heights[j * NX + i] =
          (v00 * (1 - fx) + v10 * fx) * (1 - fz)
          + (v01 * (1 - fx) + v11 * fx) * fz;
      }
    }
    externalData = { name: String(data.name || data.title
                                   || "NVHLab graph") };
    functionMode = false;
    plainSurfaceActive = false;
    yCanon.valid = false;
    if (data.title) props.title = String(data.title);
    if (data.subtitle) props.subtitle = String(data.subtitle);
    const axis = (ax, first, delta, count, unit) => {
      if (!ax) return;
      if (isFinite(first)) ax.min = +first;
      if (isFinite(delta) && count > 1)
        ax.max = +first + (+delta) * (count - 1);
      if (unit) ax.unit = String(unit);
      ax.scale = "Linear"; ax.manual = false;
    };
    axis(props.xAxis, data.xFirst, data.xDelta, nx, data.xUnit);
    axis(props.zAxis, data.zFirst, data.zDelta, nz, data.zUnit);
    if (props.yAxis) {
      props.yAxis.scale = "Linear";
      props.yAxis.manual = false;
      props.yAxis.unit = data.isDb ? "dB"
        : String(data.amplitudeUnit || props.yAxis.unit);
    }
    if (isFinite(data.dbReference) && data.dbReference > 0)
      props.dbReference = +data.dbReference;
    // Function list follows the embedded graph, not the
    // demo item the sheet was first built with.
    props.functionName = externalData.name;
    if (props.graphItems && props.graphItems[0])
      props.graphItems[0].title = externalData.name;
    invalidatePropertySheets();
    return true;
  }
  // Live wave surface (the DLL test-app ripple demo):
  // clear any NVHLab payload / 2D data so computeHeights
  // animates the waves again. Used by the web demo's
  // first tab; the Office object reaches the same state
  // with no payload. Axes go back to plain wave
  // coordinates so a previous run-up payload's Hz / RPM
  // / dB labels do not stick to the ripples.
  function showWaveDemo() {
    mode2d = false; data2d = null; view2d = null;
    if (overlay2d) overlay2d.style.display = "none";
    externalData = null;
    functionMode = false;
    plainSurfaceActive = false;
    yCanon.valid = false;
    paused = false;
    props.title = "3D Contour Surface (Live Wave)";
    props.subtitle =
      "Working: Live wave - drag: rotate, Space: pause";
    props.functionName = "Live Wave";
    if (props.graphItems && props.graphItems[0])
      props.graphItems[0].title = "Live Wave";
    const axis = (ax, min, max) => {
      if (!ax) return;
      ax.min = min; ax.max = max; ax.unit = "";
      ax.scale = "Linear"; ax.manual = false;
    };
    axis(props.xAxis, -2, 2);
    axis(props.zAxis, -2, 2);
    if (props.yAxis) {
      props.yAxis.unit = "";
      props.yAxis.scale = "Linear";
      props.yAxis.manual = false;
    }
    invalidatePropertySheets();
    if (typeof document !== "undefined") applyTitle();
    return true;
  }
  function payloadFromXml(xml) {
    if (!xml || typeof xml !== "string") return null;
    const m = xml.match(/<payload[^>]*>([\s\S]*?)<\/payload>/);
    if (!m) return null;
    let text = m[1].trim();
    const cdata = text.match(/^<!\[CDATA\[([\s\S]*)\]\]>$/);
    if (cdata) text = cdata[1];
    try { return JSON.parse(text); } catch (err) { return null; }
  }
  // Every NVHLab payload found in the document (Word
  // task pane: one per embedded graph). The selector in
  // taskpane.html (#graphSelector) switches between
  // them; content objects have no selector element and
  // always show their own payload.
  let nvhlabPayloads = [];
  let nvhlabPayloadIndex = -1;
  function updateGraphSelector() {
    const box = typeof document !== "undefined"
      && document.getElementById("graphSelector");
    if (!box) return;
    if (nvhlabPayloads.length < 2) {
      box.style.display = "none";
      return;
    }
    box.style.display = "flex";
    const label = document.getElementById("graphSelectorLabel");
    const data = nvhlabPayloads[nvhlabPayloadIndex] || {};
    if (label)
      label.textContent = "Graph "
        + (nvhlabPayloadIndex + 1) + " / "
        + nvhlabPayloads.length + ": "
        + String(data.title || data.name || "NVHLab graph");
    if (!box.dataset.wired) {
      box.dataset.wired = "1";
      const prev = document.getElementById("graphPrev");
      const next = document.getElementById("graphNext");
      if (prev) prev.addEventListener("click", () =>
        showNvhlabPayload(nvhlabPayloadIndex - 1));
      if (next) next.addEventListener("click", () =>
        showNvhlabPayload(nvhlabPayloadIndex + 1));
    }
  }
  function showNvhlabPayload(index) {
    if (!nvhlabPayloads.length) return false;
    const n = nvhlabPayloads.length;
    const at = ((index % n) + n) % n;
    if (!applyNvhlabPayload(nvhlabPayloads[at]))
      return false;
    nvhlabPayloadIndex = at;
    if (typeof document !== "undefined") {
      applyTitle(); applyColors(); applyColorTable();
      applyAntialiasing();
    }
    updateGraphSelector();
    return true;
  }
  const PICTURE_TAG = "NVHLabGraph:";
  function pictureTagId(text) {
    const t = String(text || "");
    const at = t.indexOf(PICTURE_TAG);
    if (at < 0) return "";
    return t.slice(at + PICTURE_TAG.length).trim()
      .split(/\s/)[0];
  }
  function showNvhlabPayloadById(id) {
    if (!id) return false;
    const at = nvhlabPayloads.findIndex(
      d => String(d.objectId || "") === String(id));
    if (at < 0) return false;
    if (at === nvhlabPayloadIndex) return true;
    return showNvhlabPayload(at);
  }
  function currentObjectId() {
    const data = nvhlabPayloads[nvhlabPayloadIndex];
    return data ? String(data.objectId || "") : "";
  }
  // Word: when the user clicks a graph picture in the
  // document, switch the task pane to that graph. The
  // picture alt text carries the object id (NVHLab v32
  // writes it; Insert snapshot tags its picture below).
  // Pictures from older documents have no tag: if the
  // document holds exactly as many pictures as payloads,
  // match by document order and tag the picture so the
  // next click is direct.
  let wordWatchWired = false;
  let wordWatchBusy = false;
  let wordWatchQueued = false;
  let wordPollTimer = null;
  // One selection check. A selected inline picture is not
  // always reported through selection.inlinePictures, so
  // also compare every body picture range with the
  // selection (tagged pictures included, any count).
  function syncWordSelection() {
    if (!nvhlabPayloads.length) return;
    // Never switch/reload the shown graph while a
    // property sheet is open: the poll runs every 600 ms
    // and a reload would revert the edits being made.
    if (panel2dEl && panel2dEl.style.display === "block")
      return;
    if (typeof panelEl !== "undefined" && panelEl
        && panelEl.style.display === "block") return;
    if (typeof Word === "undefined" || !Word.run) return;
    if (wordWatchBusy) { wordWatchQueued = true; return; }
    wordWatchBusy = true;
    Word.run(async ctx => {
      const sel = ctx.document.getSelection();
      const pics = sel.inlinePictures;
      pics.load("items/altTextDescription,"
        + "items/altTextTitle");
      const body = ctx.document.body.inlinePictures;
      body.load("items/altTextDescription,"
        + "items/altTextTitle");
      await ctx.sync();
      for (const pic of pics.items) {
        const id = pictureTagId(pic.altTextDescription)
          || pictureTagId(pic.altTextTitle);
        if (id && showNvhlabPayloadById(id)) return;
      }
      if (!body.items.length) return;
      const rels = body.items.map(pic =>
        pic.getRange().compareLocationWith(sel));
      await ctx.sync();
      for (let i = 0; i < rels.length; i++) {
        const rel = String(rels[i].value || "");
        if (rel !== "Equal" && rel !== "Inside"
            && rel !== "InsideStart"
            && rel !== "InsideEnd") continue;
        const pic = body.items[i];
        const id = pictureTagId(pic.altTextDescription)
          || pictureTagId(pic.altTextTitle);
        if (id && showNvhlabPayloadById(id)) return;
        // Untagged picture (older document): order match,
        // only when counts agree, then tag it. Never reload
        // the payload that is already shown: this runs on a
        // 600 ms poll, and re-applying the payload restored
        // the saved view/props and replaced the series
        // objects, silently reverting property-sheet edits
        // (and detaching the sheet's series checkboxes).
        if (body.items.length === nvhlabPayloads.length) {
          const data = nvhlabPayloads[i];
          if (data && data.objectId) {
            pic.altTextDescription =
              PICTURE_TAG + data.objectId;
            await ctx.sync();
          }
          if (i !== nvhlabPayloadIndex)
            showNvhlabPayload(i);
        }
        return;
      }
    }).catch(() => {}).then(() => {
      wordWatchBusy = false;
      if (wordWatchQueued) {
        wordWatchQueued = false;
        syncWordSelection();
      }
    });
  }
  function watchWordPictureSelection() {
    try {
      const doc = window.Office && Office.context
        && Office.context.document;
      const host = window.Office && Office.context
        && Office.context.host;
      const isWord = !host
        || String(host) === "Word"
        || (Office.HostType && host === Office.HostType.Word);
      if (!doc || !isWord) return;
      if (typeof document === "undefined"
          || !document.getElementById("graphSelector"))
        return;
      if (!wordWatchWired && doc.addHandlerAsync) {
        wordWatchWired = true;
        doc.addHandlerAsync(
          Office.EventType.DocumentSelectionChanged,
          () => syncWordSelection(),
          result => {
            // Registration can fail silently; the poll
            // below still catches picture clicks.
            if (result && result.status
                && Office.AsyncResultStatus
                && result.status
                   !== Office.AsyncResultStatus.Succeeded)
              wordWatchWired = false;
          });
      }
      // Poll as a backup: DocumentSelectionChanged does
      // not fire for every picture click in Word.
      if (!wordPollTimer
          && typeof setInterval !== "undefined")
        wordPollTimer = setInterval(
          () => syncWordSelection(), 600);
    } catch (err) { /* not Word: nothing to watch */ }
  }
  // After Insert snapshot: tag the inserted picture with
  // the shown graph id so clicking it later re-selects
  // this graph.
  function tagInsertedSnapshot() {
    const id = currentObjectId();
    if (!id || typeof Word === "undefined" || !Word.run)
      return;
    Word.run(async ctx => {
      const pics = ctx.document.getSelection()
        .inlinePictures;
      pics.load("items/altTextDescription");
      await ctx.sync();
      for (const pic of pics.items)
        pic.altTextDescription = PICTURE_TAG + id;
      await ctx.sync();
    }).catch(() => {});
  }
  // Replace the shown graph's document picture with a
  // fresh snapshot, in place: same frame size, same alt
  // text tag, rendered at the frame aspect. Apply/OK in
  // the task pane used to redraw only the pane, so the
  // picture in the document kept the old property values
  // until a separate Insert snapshot added a second
  // picture. Word task pane only (content objects are
  // live in the document already). First matching tagged
  // picture; an untagged document matches by order when
  // picture and payload counts agree, as in the poll.
  let wordPictureBusy = false;
  let wordPictureQueued = false;
  function updateWordGraphPicture() {
    if (typeof Word === "undefined" || !Word.run) return;
    if (typeof document === "undefined"
        || !document.getElementById("graphSelector")) return;
    if (wordPictureBusy) { wordPictureQueued = true; return; }
    const id = currentObjectId();
    const index = nvhlabPayloadIndex;
    if (!id && index < 0) return;
    wordPictureBusy = true;
    Word.run(async ctx => {
      const pics = ctx.document.body.inlinePictures;
      pics.load("items/altTextDescription,"
        + "items/altTextTitle,items/width,items/height");
      await ctx.sync();
      let pic = null;
      for (const item of pics.items) {
        const tag = pictureTagId(item.altTextDescription)
          || pictureTagId(item.altTextTitle);
        if (id && tag === id) { pic = item; break; }
      }
      if (!pic && index >= 0
          && pics.items.length === nvhlabPayloads.length)
        pic = pics.items[index];
      if (!pic) return;
      const width = pic.width, height = pic.height;
      const aspect = width > 0 && height > 0
        ? width / height : 0;
      const base64 = snapshotPngBase64(aspect);
      if (!base64) return;
      const inserted = pic.getRange()
        .insertInlinePictureFromBase64(base64, "Replace");
      inserted.load("width,height");
      await ctx.sync();
      if (width > 0) inserted.width = width;
      if (height > 0) inserted.height = height;
      if (id) inserted.altTextDescription =
        PICTURE_TAG + id;
      await ctx.sync();
    }).catch(err => {
      if (typeof console !== "undefined")
        console.error("updateWordGraphPicture", err);
    }).then(() => {
      wordPictureBusy = false;
      if (wordPictureQueued) {
        wordPictureQueued = false;
        updateWordGraphPicture();
      }
    });
  }
  // Keep every distinct payload, show the wanted object
  // (content add-in instance id) or the first one.
  function collectNvhlabPayloads(list, wantedId) {
    const seen = new Set();
    nvhlabPayloads = [];
    for (const data of list) {
      if (!data || typeof data !== "object") continue;
      const id = String(data.objectId || "");
      if (id && seen.has(id)) continue;
      if (id) seen.add(id);
      nvhlabPayloads.push(data);
    }
    if (!nvhlabPayloads.length) {
      nvhlabPayloadIndex = -1;
      updateGraphSelector();
      return false;
    }
    let at = 0;
    if (wantedId) {
      const hit = nvhlabPayloads.findIndex(
        d => String(d.objectId || "") === wantedId);
      if (hit >= 0) at = hit;
    }
    return showNvhlabPayload(at);
  }
  // Read the payload from the document. Order (v22):
  // 1. Document setting (webextension property bag): NVHLab
  //    writes the full payload JSON there. This is the only
  //    path that works in Excel for a freshly embedded
  //    object, because the Common API custom XML reader
  //    (Office.context.document.customXmlParts) is Word-only
  //    and silently yields nothing in Excel -- that left
  //    the demo surface showing (the "previous object").
  // 2. ExcelApi 1.5 workbook.customXmlParts (Excel), for
  //    workbooks whose property bag has no payload.
  // 3. Word Common API customXmlParts.
  // Async; the demo shows until the payload arrives, then
  // the surface is replaced in place.
  function loadNvhlabPayload(done) {
    const finish = ok => { if (done) done(!!ok); };
    const fromSettings = () => {
      try {
        const st = officeSettings();
        if (st) {
          const raw = st.get("nvhlabGraph");
          const data = typeof raw === "string"
            ? (() => { try { return JSON.parse(raw); }
                       catch (err) { return null; } })()
            : raw;
          if (data && applyNvhlabPayload(data)) return true;
        }
      } catch (err) { /* no usable setting */ }
      return false;
    };
    if (fromSettings()) {
      nvhlabPayloads = [];
      nvhlabPayloadIndex = -1;
      updateGraphSelector();
      finish(true);
      return;
    }
    // Which object is this instance? The property bag
    // carries the id beside the payload; the custom XML
    // fallback must pick the part with the same id, since
    // a workbook can hold several graph objects.
    let wantedId = "";
    try {
      const st = officeSettings();
      if (st) wantedId = String(st.get("nvhlabObjectId") || "");
    } catch (err) { /* no id: first payload wins */ }
    const fromWordApi = () => {
      try {
        const doc = window.Office && Office.context
          && Office.context.document;
        if (!doc || !doc.customXmlParts
            || !doc.customXmlParts.getByNamespaceAsync) {
          finish(false); return;
        }
        doc.customXmlParts.getByNamespaceAsync(
          "urn:aviss:nvhlab:graph", result => {
            const parts = result && result.value;
            if (!parts || !parts.length) {
              finish(false); return;
            }
            const found = [];
            let index = 0;
            const next = () => {
              if (index >= parts.length) {
                finish(collectNvhlabPayloads(found,
                                             wantedId));
                return;
              }
              parts[index++].getXmlAsync(r2 => {
                const data = payloadFromXml(r2 && r2.value);
                if (data) found.push(data);
                next();
              });
            };
            next();
          });
      } catch (err) { finish(false); }
    };
    try {
      const req = window.Office && Office.context
        && Office.context.requirements;
      const excelApi = req && req.isSetSupported
        && req.isSetSupported("ExcelApi", "1.5");
      if (excelApi && typeof Excel !== "undefined"
          && Excel.run) {
        Excel.run(async ctx => {
          const parts = ctx.workbook.customXmlParts
            .getByNamespace("urn:aviss:nvhlab:graph");
          parts.load("items");
          await ctx.sync();
          if (!parts.items || !parts.items.length)
            return false;
          const found = [];
          for (const part of parts.items) {
            const xml = part.xml;
            xml.load("value");
            await ctx.sync();
            const data = payloadFromXml(xml.value);
            if (data) found.push(data);
          }
          return collectNvhlabPayloads(found, wantedId);
        }).then(ok => { if (ok) finish(true);
                        else fromWordApi(); })
          .catch(() => fromWordApi());
        return;
      }
    } catch (err) { /* fall through to Word API */ }
    fromWordApi();
  }


  // ---- 2D live graph object (v23) ---------------------------
  // A 2D NVHLab payload carries series lines (display
  // values, dB when isDb) on a shared X axis. It is drawn
  // on a 2D canvas overlaying the WebGL canvas: axes with
  // grid and ticks, one polyline per series, legend,
  // click cursor with readout, wheel zoom about the
  // pointer, drag pan, double-click / Home resets the
  // view, arrow keys move the cursor. The full ActiveGL2D
  // property pages stay in NVHLab; the object shows the
  // embedded data live in the report.
  const SERIES_COLORS = ["#1f77b4", "#d62728", "#2ca02c",
    "#9467bd", "#ff7f0e", "#17becf", "#8c564b", "#e377c2"];
  // Auto Y range for 2D data. Negative data is always
  // inside the range (a +/- time waveform must not be
  // clipped at 0); a magnitude that starts at/near zero
  // keeps a zero baseline instead of a padded negative
  // axis, and the mirror rule applies at the top.
  function autoRange2d(yMin, yMax, bipolar) {
    let lo = yMin, hi = yMax;
    if (!isFinite(lo) || !isFinite(hi)) { lo = -1; hi = 1; }
    if (bipolar) {
      // Bipolar/time data: symmetric range about 0, as
      // in NVHLab (a +/-4 V waveform on a -4..4 axis),
      // never a 0-based magnitude axis.
      const peak = Math.max(Math.abs(lo), Math.abs(hi));
      const top = peak > 0 ? peak * 1.05 : 1;
      return { y0: -top, y1: top };
    }
    if (!(hi > lo)) { const c = lo; lo = c - 0.5; hi = c + 0.5; }
    const span = hi - lo, pad = span * 0.05;
    let y0 = lo - pad, y1 = hi + pad;
    if (lo >= 0 && lo <= span * 0.1) y0 = 0;
    if (hi <= 0 && -hi <= span * 0.1) y1 = 0;
    if (!(y1 > y0)) { y0 = lo - pad; y1 = hi + pad; }
    return { y0: y0, y1: y1 };
  }
  function xValue2d(d, i) {
    if (d.xValues && i >= 0 && i < d.xValues.length
        && isFinite(d.xValues[i]))
      return d.xValues[i];
    return d.xFirst + d.xDelta * i;
  }
  function autoView2d(d) {
    const r = autoRange2d(d.yMin, d.yMax, d.bipolar);
    // Valid-data extent, not the padded sample count:
    // trailing padding samples used to stretch the axis
    // (data ending near 13 s on a 0..30 axis, squeezed
    // into the left half of the plot).
    const i0 = isFinite(d.firstValid) ? d.firstValid : 0;
    const i1 = isFinite(d.lastValid) ? d.lastValid
                                     : d.count - 1;
    let x0 = xValue2d(d, i0);
    let x1 = xValue2d(d, i1);
    if (d.logX && x0 > 0 && x1 > x0 && d.count > 1) {
      // CPB: axis runs lower band edge to upper edge.
      const ratio = Math.pow(x1 / x0,
                             1 / Math.max(1, i1 - i0));
      const edge = Math.sqrt(ratio);
      x0 /= edge; x1 *= edge;
    }
    if (x1 < x0) { const t = x0; x0 = x1; x1 = t; }
    if (!(x1 > x0)) x1 = x0 + 1;
    return { x0: x0, x1: x1, y0: r.y0, y1: r.y1 };
  }
  // Identity of the embedded data itself, so a view saved
  // for one graph (or for older data re-embedded under the
  // same object id) is never restored over different data.
  // Samples values across every series, not just min/max.
  function fingerprint2d(d) {
    let h = 0x811c9dc5;
    const mix = s => {
      s = String(s);
      for (let i = 0; i < s.length; i++) {
        h ^= s.charCodeAt(i);
        h = Math.imul(h, 0x01000193) >>> 0;
      }
      h ^= 0x2c; h = Math.imul(h, 0x01000193) >>> 0;
    };
    mix(d.objectId || ""); mix(d.name || "");
    mix(d.count); mix(d.xFirst); mix(d.xDelta);
    mix(d.kind || "");
    if (d.xValues && d.xValues.length) {
      mix(d.xValues.length);
      mix(d.xValues[0]);
      mix(d.xValues[d.xValues.length - 1]);
    }
    mix(d.yMin); mix(d.yMax);
    for (const s of d.series) {
      mix(s.name); mix(s.values.length);
      const n = s.values.length;
      const steps = Math.min(n, 33);
      for (let k = 0; k < steps; k++) {
        const v = s.values[Math.floor(k * (n - 1)
                                      / Math.max(1, steps - 1))];
        mix(isFinite(v) ? v.toPrecision(12) : "nan");
      }
    }
    return ("0000000" + h.toString(16)).slice(-8);
  }
  let pendingSavedView2d = null;
  let lastFingerprint2d = null;
  function apply2dPayload(data) {
    if (!data || !Array.isArray(data.series)
        || !data.series.length) return false;
    // Legacy payloads (NVHLab <= v69) shipped a
    // Vold-Kalman Amplitude envelope as signed raw Pa
    // (isDb false, bipolar true), so Word drew it on a
    // symmetric -0.6..0.6 Pa axis instead of the
    // 20..100 dB axis NVHLab shows. An all-nonnegative
    // Amplitude series with a dB reference is a
    // magnitude envelope, not signed time data; the
    // per-series realTime test below keeps it on the
    // magnitude / dB path so old documents also display
    // correctly without re-embedding.
    const isDb = !!data.isDb;
    const dbRef = isFinite(data.dbReference)
      ? +data.dbReference : 0;
    const numArr = a => Array.isArray(a) ? a.map(v => {
      if (v === null || v === "") return NaN;
      const n = +v;
      return isFinite(n) ? n : NaN;
    }) : null;
    const series = [];
    let count = 0;
    for (const entry of data.series) {
      if (!entry || !Array.isArray(entry.values)
          || entry.values.length < 2) continue;
      // Keep non-finite samples as NaN (drawn as a gap);
      // mapping them to 0 invented data and Infinity used
      // to poison the auto range.
      const baseValues = entry.values.map(v => {
        if (v === null || v === "") return NaN;
        const n = +v;
        if (!isFinite(n)) return NaN;
        // NVHLab writes -200 dB for zero magnitude; that
        // is padding/no-data, not a -200 dB measurement.
        if (isDb && n <= -199) return NaN;
        return n;
      });
      // NVHLab v71 payloads also carry the raw complex
      // samples and header fields, so the Function page
      // conversion (Coordinate / Spectral Unit / acoustic
      // + jw weighting / DBReference) works in Office
      // exactly as in NVHLab instead of being a note.
      const real = numArr(entry.real);
      const imag = numArr(entry.imag);
      const hasRaw = real && real.length >= 2;
      const dataKind = String(entry.dataKind
        || data.dataKind || "");
      const kind = String(entry.kind || data.kind || "");
      const entryDbRef = isFinite(entry.dbReference)
        ? +entry.dbReference : dbRef;
      let anyNegative = false, anyValue = false;
      const probe = hasRaw ? real : baseValues;
      for (const v of probe) {
        if (!isFinite(v)) continue;
        anyValue = true;
        if (v < 0) { anyNegative = true; break; }
      }
      const signed = entry.bipolar != null
        ? !!entry.bipolar
        : (!!data.bipolar || anyNegative);
      // Signed time data (waveform): Function conversion
      // disabled, Y scale applies to the signed samples.
      // A nonnegative envelope (Amplitude, RPM) is a
      // magnitude even though its header kind is Time.
      const realTime = !imag
        && (dataKind === "Time"
            || dataKind === "CompressedTime"
            || kind === "Time" || signed)
        && (signed || anyNegative)
        && !(anyValue && !anyNegative
             && /Amplitude/.test(String(entry.name || "")));
      count = Math.max(count, baseValues.length);
      series.push({
        name: String(entry.name || "Series"),
        values: baseValues.slice(), baseValues,
        baseIsDb: isDb && !hasRaw,
        real: hasRaw ? real : null,
        imag: imag && imag.length >= 2 ? imag : null,
        power: !!entry.power, bipolar: signed, realTime,
        dataKind, kind, dbReference: entryDbRef,
        nbw: isFinite(entry.nbw) ? +entry.nbw : 1.5,
        df: isFinite(entry.df) && +entry.df !== 0
          ? Math.abs(+entry.df)
          : (isFinite(data.xDelta) && +data.xDelta !== 0
             ? Math.abs(+data.xDelta) : 1),
        amplitudeUnit: String(entry.amplitudeUnit
          || data.amplitudeUnit || ""),
        visible: entry.visible !== false });
    }
    if (!series.length || count < 2) return false;
    const xFirst = isFinite(data.xFirst) ? +data.xFirst : 0;
    const xDelta = isFinite(data.xDelta) && +data.xDelta !== 0
      ? +data.xDelta : 1;
    const xValues = Array.isArray(data.xValues)
      ? data.xValues.map(v => +v) : null;
    const kind = String(data.kind || "");
    const dataKind = String(data.dataKind || "");
    data2d = {
      series, count, xFirst, xDelta,
      firstValid: 0, lastValid: count - 1,
      xValues: xValues && xValues.length >= 2
        ? xValues : null,
      kind: kind, dataKind: dataKind,
      logX: kind === "CPB" || dataKind === "CPB",
      realTime: series.length > 0 && series[0].realTime,
      bipolar: false, yMin: 0, yMax: 1,
      dbReference: dbRef,
      inputRange: isFinite(data.inputRange)
        ? +data.inputRange : 0,
      amplitudeUnit: String(data.amplitudeUnit || ""),
      xUnit: String(data.xUnit || ""), yUnit: "",
      name: String(data.name || data.title || "NVHLab graph"),
      objectId: String(data.objectId || "")
    };
    data2d.fingerprint = fingerprint2d(data2d);
    cursor2d = null;
    if (props2d && lastFingerprint2d
        && lastFingerprint2d !== data2d.fingerprint) {
      props2d.coordinate = "Magnitude";
      props2d.spectral = "Root Mean Square";
      props2d.acoustic = "None";
      props2d.jw = "None";
      props2d.dbReference = 0;
      props2d.xScale = "";
      props2d.yScale = "";
      props2d.seriesStyle = [];
      props2d.activeSeries = 0;
    }
    lastFingerprint2d = data2d.fingerprint;
    mode2d = true;
    if (!props2d) props2d = defaultProps2d();
    // Payload title first, then saved edits on top (the
    // old order overwrote a saved title edit on reopen).
    if (data.title) props.title = String(data.title);
    if (data.subtitle) props.subtitle = String(data.subtitle);
    if (data2d.logX)
      data2d.series.forEach((entry, si) => {
        seriesStyle2d(si).graphType = "Bar"; });
    pendingSavedView2d = null;
    load2dState();
    recompute2d();
    view2d = autoView2d(data2d);
    if (pendingSavedView2d) {
      const view = resolveSavedView2d(
        pendingSavedView2d, data2d);
      if (view) view2d = view;
      pendingSavedView2d = null;
    }
    props.titleVisible = props2d.titleVisible;
    props.subtitleVisible = props2d.subtitleVisible;
    props.colors.titleFont = props2d.titleFontColor;
    props.colors.title1Font = props2d.subtitleFontColor;
    applyTitle();
    externalData = { name: data2d.name };
    functionMode = false;
    props.functionName = data2d.name;
    invalidatePropertySheets();
    ensureOverlay2d();
    return true;
  }
  // Double-click / Home: back to the auto range for the
  // data actually shown. This must not go through
  // apply2dPayload/load2dState, which restored the saved
  // view and made reset a no-op. Props and series
  // visibility are kept; only the view (and cursor) reset.
  function resetView2d() {
    if (!data2d) return false;
    view2d = autoView2d(data2d);
    cursor2d = null;
    return true;
  }
  function ensureOverlay2d() {
    if (overlay2d || !canvas || !canvas.parentNode) return;
    overlay2d = document.createElement("canvas");
    overlay2d.id = "gl2d";
    overlay2d.style.cssText =
      "position:absolute;display:none;outline:none;"
      + "touch-action:none;z-index:5;";
    overlay2d.tabIndex = 0;
    canvas.parentNode.appendChild(overlay2d);
    let drag = null;
    const plotRect = () => overlay2d._plot
      || { x: 0, y: 0, w: 1, h: 1 };
    const xAt = px => {
      const r = plotRect();
      const t = (px - r.x) / Math.max(1, r.w);
      if (data2d.logX && view2d.x0 > 0 && view2d.x1 > 0)
        return Math.exp(Math.log(view2d.x0) + t
          * (Math.log(view2d.x1) - Math.log(view2d.x0)));
      return view2d.x0 + t * (view2d.x1 - view2d.x0);
    };
    const setCursorAt = px => {
      const x = xAt(px);
      let index;
      if (data2d.xValues) {
        index = 0;
        let best = Infinity;
        for (let i = 0; i < data2d.count; i++) {
          const xv = xValue2d(data2d, i);
          const d = data2d.logX && xv > 0 && x > 0
            ? Math.abs(Math.log(xv / x))
            : Math.abs(xv - x);
          if (d < best) { best = d; index = i; }
        }
      } else {
        index = Math.round(
          (x - data2d.xFirst) / data2d.xDelta);
      }
      index = Math.max(0, Math.min(data2d.count - 1, index));
      cursor2d = index;
    };
    overlay2d.addEventListener("pointerdown", e => {
      if (e.button !== 0) return;
      try { overlay2d.setPointerCapture(e.pointerId); }
      catch (err) {}
      drag = { x: e.clientX, y: e.clientY,
               view: Object.assign({}, view2d),
               moved: false };
      setCursorAt(e.offsetX);
      overlay2d.focus();
    });
    overlay2d.addEventListener("pointermove", e => {
      if (!drag) return;
      const dx = e.clientX - drag.x;
      const dy = e.clientY - drag.y;
      if (Math.abs(dx) + Math.abs(dy) > 4) drag.moved = true;
      if (!drag.moved) { setCursorAt(e.offsetX); return; }
      const r = plotRect();
      const xSpan = drag.view.x1 - drag.view.x0;
      const ySpan = drag.view.y1 - drag.view.y0;
      const shiftX = -dx / Math.max(1, r.w) * xSpan;
      const shiftY = dy / Math.max(1, r.h) * ySpan;
      view2d.x0 = drag.view.x0 + shiftX;
      view2d.x1 = drag.view.x1 + shiftX;
      view2d.y0 = drag.view.y0 + shiftY;
      view2d.y1 = drag.view.y1 + shiftY;
    });
    overlay2d.addEventListener("pointerup", () => {
      drag = null;
    });
    overlay2d.addEventListener("wheel", e => {
      e.preventDefault();
      if (!view2d) return;
      const factor = e.deltaY < 0 ? 0.85 : 1 / 0.85;
      const cx = xAt(e.offsetX);
      view2d.x0 = cx + (view2d.x0 - cx) * factor;
      view2d.x1 = cx + (view2d.x1 - cx) * factor;
      if (e.shiftKey) {
        const cy = (view2d.y0 + view2d.y1) / 2;
        view2d.y0 = cy + (view2d.y0 - cy) * factor;
        view2d.y1 = cy + (view2d.y1 - cy) * factor;
      }
    }, { passive: false });
    overlay2d.addEventListener("dblclick", () => {
      resetView2d();
    });
    overlay2d.addEventListener("contextmenu", e => {
      e.preventDefault();
      open2dSheet();
    });
    overlay2d.addEventListener("pointerup", e => {
      if (e.button === 2) open2dSheet();
    });
    overlay2d.addEventListener("keydown", e => {
      if (!data2d) return;
      // Unified 2D/3D arrows: Left/Right = X (one tap
      // ~1px of samples), Up/Down = 1-sample fine X
      // (Z in 3D), Shift or Ctrl = x10.
      const fine = e.key === "ArrowUp" ||
                   e.key === "ArrowDown";
      let step = fine ? 1
        : (data2d.count <= 2000 ? 1
           : Math.max(1, Math.floor(data2d.count / 500)));
      if (e.shiftKey || e.ctrlKey) step *= 10;
      if (e.key.startsWith("Arrow")) {
        e.preventDefault();
        if (cursor2d === null) cursor2d = 0;
        const fwd = e.key === "ArrowRight" ||
                    e.key === "ArrowUp";
        cursor2d = Math.max(0, Math.min(
          data2d.count - 1,
          cursor2d + (fwd ? step : -step)));
      } else if (e.key === "Home") {
        e.preventDefault();
        resetView2d();
      }
    });
  }
  function tickStep(range, target) {
    const raw = Math.abs(range) / Math.max(1, target);
    if (!(raw > 0) || !isFinite(raw)) return 1;
    const mag = Math.pow(10, Math.floor(Math.log10(raw)));
    const norm = raw / mag;
    return (norm < 1.5 ? 1 : norm < 3.5 ? 2
            : norm < 7.5 ? 5 : 10) * mag;
  }
  function formatValue(v) {
    if (!isFinite(v)) return "";
    const a = Math.abs(v);
    if (a !== 0 && (a >= 100000 || a < 0.001))
      return v.toExponential(2);
    return String(Math.round(v * 1000) / 1000);
  }
  function fitText2d(ctx, text, maxW) {
    text = String(text == null ? "" : text);
    if (maxW <= 0) return "";
    if (ctx.measureText(text).width <= maxW) return text;
    let t = text;
    while (t.length > 1
           && ctx.measureText(t + "...").width > maxW)
      t = t.slice(0, -1);
    return t + "...";
  }
  // Draw the 2D graph into any 2D context at logical size
  // w x h (CSS pixels). The live overlay and the report
  // snapshot share this, so the snapshot is a true
  // re-render at the report aspect, not a stretched copy
  // of the task-pane canvas. Margins and the legend are
  // measured from the actual labels: fixed margins and a
  // fixed 150 px legend clipped "-15000" tick labels and
  // long series names in the narrow Word task pane.
  function formatAxis2d(v, format, precision) {
    if (!isFinite(v)) return "";
    const p = Math.max(1, Math.min(6, precision || 4));
    if (format === "Scientific")
      return v.toExponential(p - 1);
    if (format === "Fixed") {
      const a = Math.abs(v);
      const dec = a >= 100 ? 0 : a >= 10 ? 1
        : a >= 1 ? Math.min(p, 2) : p;
      return v.toFixed(dec);
    }
    // Engineering: mantissa with k/M/m suffixes.
    const a = Math.abs(v);
    if (a !== 0 && a < 0.001)
      return String(Math.round(v * 1e6) / 1e3) + "m";
    if (a >= 1000 && a < 1e6)
      return String(Math.round(v) / 1000) + "k";
    if (a >= 1e6)
      return String(Math.round(v / 1e5) / 10) + "M";
    return formatValue(v);
  }
  function dash2d(style, width) {
    const w = Math.max(1, width || 1);
    switch (style) {
    case "Dash": return [6 * w, 4 * w];
    case "Dot": return [1.5 * w, 3 * w];
    case "DashDot": return [7 * w, 3 * w, 1.5 * w, 3 * w];
    case "DashDotDot":
      return [7 * w, 3 * w, 1.5 * w, 3 * w, 1.5 * w, 3 * w];
    default: return [];
    }
  }
  function draw2d(ctx, w, h) {
    if (!data2d || !view2d || !(w >= 10) || !(h >= 10))
      return null;
    if (!(view2d.x1 > view2d.x0)
        || !(view2d.y1 > view2d.y0)) return null;
    const P = props2d || defaultProps2d();
    const back = P.backStyle === "Solid"
      ? P.backColor : (P.controlBack || "#ffffff");
    ctx.fillStyle = back;
    ctx.fillRect(0, 0, w, h);
    ctx.font = "11px Segoe UI, sans-serif";
    const xScale = effXScale2d(), yScale = effYScale2d();
    const logX = xScale !== "Linear" && view2d.x0 > 0
      && view2d.x1 > view2d.x0;
    const logY = yScale === "Logarithmic"
      && view2d.y0 > 0 && view2d.y1 > view2d.y0;
    const xStep = tickStep(view2d.x1 - view2d.x0, 7);
    const yStep = tickStep(view2d.y1 - view2d.y0, 6);
    const yTicks2 = [];
    if (logY) {
      for (let e = Math.ceil(Math.log10(view2d.y0));
           e <= Math.floor(Math.log10(view2d.y1)); e++)
        yTicks2.push(Math.pow(10, e));
      if (!yTicks2.length) yTicks2.push(view2d.y0, view2d.y1);
    } else {
      for (let y = Math.ceil(view2d.y0 / yStep) * yStep;
           y <= view2d.y1 + yStep * 1e-9; y += yStep)
        yTicks2.push(y);
    }
    let yLabelW = 0;
    for (const y of yTicks2)
      yLabelW = Math.max(yLabelW, ctx.measureText(
        formatAxis2d(y, P.yFormat, P.yPrecision)).width);
    const left = P.yVisible
      ? Math.max(52, Math.min(yLabelW + 30,
                              Math.max(52, w * 0.38)))
      : 12;
    const plot = { x: left, y: 10,
                   w: w - left - 12, h: h - 52 };
    if (plot.w < 40 || plot.h < 40) return null;
    const xPix = x => logX
      ? plot.x + (Math.log(Math.max(x, view2d.x0))
          - Math.log(view2d.x0))
          / (Math.log(view2d.x1) - Math.log(view2d.x0))
          * plot.w
      : plot.x + (x - view2d.x0)
          / (view2d.x1 - view2d.x0) * plot.w;
    const yPix = y => logY
      ? plot.y + plot.h
        - (Math.log10(Math.max(y, view2d.y0))
           - Math.log10(view2d.y0))
          / (Math.log10(view2d.y1)
             - Math.log10(view2d.y0)) * plot.h
      : plot.y + plot.h
        - (y - view2d.y0) / (view2d.y1 - view2d.y0) * plot.h;
    // Grid + tick labels (labels clamped inside canvas).
    ctx.textAlign = "center";
    const xTicks = [];
    if (logX) {
      const mant = xScale === "CPB"
        ? [1, 1.25, 1.6, 2, 2.5, 3.15, 4, 5, 6.3, 8]
        : [1, 2, 5];
      for (let e = Math.floor(Math.log10(view2d.x0));
           e <= Math.ceil(Math.log10(view2d.x1)); e++)
        for (const m of mant) {
          const v = m * Math.pow(10, e);
          if (v >= view2d.x0 * 0.999
              && v <= view2d.x1 * 1.001)
            xTicks.push(v);
        }
    } else {
      for (let x = Math.ceil(view2d.x0 / xStep) * xStep;
           x <= view2d.x1 + xStep * 1e-9; x += xStep)
        xTicks.push(x);
    }
    // Thin labels that would overlap (CPB mantissas).
    const xLabels = [];
    let lastLabelRight = -Infinity;
    for (const x of xTicks) {
      const label = formatAxis2d(x, P.xFormat, P.xPrecision);
      const px = xPix(x);
      const half = ctx.measureText(label).width / 2;
      if (px - half < lastLabelRight + 2
          && x !== xTicks[xTicks.length - 1]) continue;
      xLabels.push({ x, label, px, half });
      lastLabelRight = px + half;
    }
    for (const x of xTicks) {
      if (!P.xGridVisible || P.xGridStyle === "None")
        break;
      const px = xPix(x);
      ctx.strokeStyle = P.xGridColor;
      ctx.lineWidth = P.xGridWidth || 1;
      ctx.setLineDash(dash2d(P.xGridStyle, P.xGridWidth));
      ctx.beginPath();
      ctx.moveTo(px, plot.y);
      ctx.lineTo(px, plot.y + plot.h);
      ctx.stroke();
    }
    ctx.setLineDash([]);
    if (P.xVisible)
      for (const t of xLabels) {
        ctx.fillStyle = P.xFontColor;
        ctx.fillText(t.label,
          Math.max(t.half + 1, Math.min(w - t.half - 1, t.px)),
          plot.y + plot.h + 16);
      }
    ctx.textAlign = "right";
    for (const y of yTicks2) {
      const py = yPix(y);
      if (P.yGridVisible && P.yGridStyle !== "None") {
        ctx.strokeStyle = P.yGridColor;
        ctx.lineWidth = P.yGridWidth || 1;
        ctx.setLineDash(dash2d(P.yGridStyle, P.yGridWidth));
        ctx.beginPath();
        ctx.moveTo(plot.x, py);
        ctx.lineTo(plot.x + plot.w, py);
        ctx.stroke();
        ctx.setLineDash([]);
      }
      if (P.yVisible) {
        ctx.fillStyle = P.yFontColor;
        ctx.fillText(
          formatAxis2d(y, P.yFormat, P.yPrecision),
          plot.x - 6, py + 4);
      }
    }
    // Zero lines, so a bipolar waveform reads against 0.
    ctx.strokeStyle = P.axisColor;
    ctx.lineWidth = 1;
    if (!logY && view2d.y0 < 0 && view2d.y1 > 0) {
      ctx.save(); ctx.globalAlpha = 0.55;
      ctx.beginPath();
      ctx.moveTo(plot.x, yPix(0));
      ctx.lineTo(plot.x + plot.w, yPix(0));
      ctx.stroke(); ctx.restore();
    }
    if (!logX && view2d.x0 < 0 && view2d.x1 > 0) {
      ctx.save(); ctx.globalAlpha = 0.55;
      ctx.beginPath();
      ctx.moveTo(xPix(0), plot.y);
      ctx.lineTo(xPix(0), plot.y + plot.h);
      ctx.stroke(); ctx.restore();
    }
    // Frame + axis titles.
    ctx.strokeStyle = P.axisColor;
    ctx.strokeRect(plot.x, plot.y, plot.w, plot.h);
    const xUnit = P.xUnitText || data2d.xUnit;
    const yUnit = P.yUnitText || data2d.yUnit;
    ctx.textAlign = "center";
    if (P.xVisible) {
      ctx.fillStyle = P.xFontColor;
      ctx.fillText(fitText2d(ctx,
        "XAxis" + (P.xUnitVisible && xUnit
                   ? "[" + xUnit + "]" : ""),
        Math.max(10, w - 8)),
        plot.x + plot.w / 2, h - 6);
    }
    if (P.yVisible) {
      ctx.save();
      ctx.translate(12, plot.y + plot.h / 2);
      ctx.rotate(-Math.PI / 2);
      ctx.fillStyle = P.yFontColor;
      ctx.fillText(fitText2d(ctx,
        "YAxis" + (P.yUnitVisible && yUnit
                   ? "[" + yUnit + "]" : ""),
        Math.max(10, plot.h)), 0, 0);
      ctx.restore();
    }
    // Series, clipped to the plot. Non-finite samples
    // break the line instead of drawing to 0. Per-series
    // color / line style / graph type / fill follow the
    // Function and Graph2D pages (Sync Graph / Sync
    // FillStyle make later series follow the first).
    ctx.save();
    ctx.beginPath();
    ctx.rect(plot.x, plot.y, plot.w, plot.h);
    ctx.clip();
    ctx.lineJoin = "round";
    const baseY = yPix(logY ? view2d.y0
      : Math.max(view2d.y0, Math.min(0, view2d.y1)));
    data2d.series.forEach((entry, si) => {
      if (entry.visible === false) return;
      const st = seriesStyle2d(si);
      const st0 = seriesStyle2d(0);
      const gtype = P.syncGraph && si > 0
        ? st0.graphType : st.graphType;
      const fstyle = P.syncFill && si > 0
        ? st0.fillStyle : st.fillStyle;
      const pts = [];
      for (let i = 0; i < entry.values.length; i++) {
        const v = entry.values[i];
        const x = xValue2d(data2d, i);
        if (!isFinite(v)) { pts.push(null); continue; }
        pts.push({ i, x, v, px: xPix(x), py: yPix(v),
                   neg: !!(entry.negative
                           && entry.negative[i]) });
      }
      const fillPath = () => {
        ctx.beginPath();
        let started = false, lastPx = 0;
        for (const pt of pts) {
          if (!pt) {
            if (started) {
              ctx.lineTo(lastPx, baseY);
              ctx.closePath(); ctx.fill();
              started = false;
            }
            continue;
          }
          if (!started) {
            ctx.moveTo(pt.px, baseY);
            ctx.lineTo(pt.px, pt.py);
            started = true;
          } else ctx.lineTo(pt.px, pt.py);
          lastPx = pt.px;
        }
        if (started) {
          ctx.lineTo(lastPx, baseY);
          ctx.closePath(); ctx.fill();
        }
      };
      if (fstyle !== "None" && gtype !== "Bar"
          && gtype !== "Nyquist") {
        if (fstyle === "Single Color Solid") {
          ctx.fillStyle = st.fillColor;
          ctx.globalAlpha = 0.45;
        } else {
          const grad = ctx.createLinearGradient(
            0, plot.y + plot.h, 0, plot.y);
          const bands = fstyle === "Multi Color Flat Solid"
            ? Math.max(2, Math.min(32, P.colorTableNumber))
            : 32;
          for (let b = 0; b <= bands; b++) {
            const t = b / bands;
            grad.addColorStop(t,
              "hsl(" + Math.round(240 - 240 * t)
              + ",90%,50%)");
          }
          ctx.fillStyle = grad;
          ctx.globalAlpha = 0.55;
        }
        fillPath();
        ctx.globalAlpha = 1;
      }
      if (gtype === "Bar") {
        ctx.fillStyle = st.fillColor;
        ctx.strokeStyle = st.color;
        ctx.lineWidth = st.lineWidth;
        for (const pt of pts) {
          if (!pt || !(pt.x > 0) && logX) continue;
          let px0, px1;
          if (logX && pt.x > 0) {
            const ratio = pt.i + 1 < entry.values.length
              ? xValue2d(data2d, pt.i + 1) / pt.x
              : pt.i > 0
                ? pt.x / xValue2d(data2d, pt.i - 1) : 1;
            const half = Math.pow(ratio, 0.5 * 0.7);
            px0 = xPix(pt.x / half); px1 = xPix(pt.x * half);
          } else {
            const stepPx = entry.values.length > 1
              ? Math.abs(xPix(xValue2d(data2d, 1))
                         - xPix(xValue2d(data2d, 0)))
              : 8;
            const bw = Math.max(1, stepPx * 0.7);
            px0 = pt.px - bw / 2; px1 = pt.px + bw / 2;
          }
          ctx.globalAlpha = 0.75;
          ctx.fillRect(px0, Math.min(pt.py, baseY),
                       Math.max(1, px1 - px0),
                       Math.abs(baseY - pt.py));
          ctx.globalAlpha = 1;
          if (st.lineStyle !== "None")
            ctx.strokeRect(px0, Math.min(pt.py, baseY),
                           Math.max(1, px1 - px0),
                           Math.abs(baseY - pt.py));
        }
        return;
      }
      if (gtype === "Nyquist" && entry.real && entry.imag) {
        // Parametric real/imag plot, own extents.
        let mn = Infinity, mx = -Infinity;
        for (let i = 0; i < entry.real.length; i++) {
          mn = Math.min(mn, entry.real[i], entry.imag[i]);
          mx = Math.max(mx, entry.real[i], entry.imag[i]);
        }
        if (isFinite(mn) && mx > mn) {
          const map = v => plot.x
            + (v - mn) / (mx - mn) * plot.w;
          const mapY = v => plot.y + plot.h
            - (v - mn) / (mx - mn) * plot.h;
          ctx.strokeStyle = st.color;
          ctx.lineWidth = st.lineWidth;
          ctx.setLineDash(dash2d(st.lineStyle, st.lineWidth));
          ctx.beginPath();
          let started = false;
          for (let i = 0; i < entry.real.length; i++) {
            if (!isFinite(entry.real[i])
                || !isFinite(entry.imag[i])) {
              started = false; continue;
            }
            const px = map(entry.real[i]);
            const py = mapY(entry.imag[i]);
            if (!started) { ctx.moveTo(px, py); started = true; }
            else ctx.lineTo(px, py);
          }
          ctx.stroke();
          ctx.setLineDash([]);
        }
        return;
      }
      if (st.lineStyle === "None") return;
      // Line / Curve / CurveStep / Overlay. On a
      // Logarithmic/DB axis the negative stretch of a
      // bipolar waveform draws yellow, as in NVHLab.
      const drawRun = (run, neg) => {
        if (run.length < 2) {
          if (run.length === 1) {
            ctx.fillStyle = neg ? "#e6c200" : st.color;
            ctx.beginPath();
            ctx.arc(run[0].px, run[0].py, 1.6, 0,
                    Math.PI * 2);
            ctx.fill();
          }
          return;
        }
        ctx.strokeStyle = neg && yScale !== "Linear"
          ? "#e6c200" : st.color;
        ctx.lineWidth = st.lineWidth;
        ctx.setLineDash(dash2d(st.lineStyle, st.lineWidth));
        ctx.beginPath();
        ctx.moveTo(run[0].px, run[0].py);
        if (gtype === "CurveStep") {
          for (let k = 1; k < run.length; k++) {
            ctx.lineTo(run[k].px, run[k - 1].py);
            ctx.lineTo(run[k].px, run[k].py);
          }
        } else if (gtype === "Curve") {
          for (let k = 1; k < run.length - 1; k++) {
            const mx = (run[k].px + run[k + 1].px) / 2;
            const my = (run[k].py + run[k + 1].py) / 2;
            ctx.quadraticCurveTo(run[k].px, run[k].py,
                                 mx, my);
          }
          ctx.lineTo(run[run.length - 1].px,
                     run[run.length - 1].py);
        } else {
          for (let k = 1; k < run.length; k++)
            ctx.lineTo(run[k].px, run[k].py);
        }
        ctx.stroke();
        ctx.setLineDash([]);
      };
      let run = [], runNeg = null;
      const flush = () => {
        if (run.length) drawRun(run, runNeg);
        run = []; runNeg = null;
      };
      for (const pt of pts) {
        if (!pt || pt.px < plot.x - plot.w
            || pt.px > plot.x + plot.w * 2) { flush(); continue; }
        if (runNeg === null) runNeg = pt.neg;
        if (pt.neg !== runNeg) {
          // Keep the boundary point in both runs.
          const last = run[run.length - 1];
          flush();
          if (last) run.push(last);
          runNeg = pt.neg;
        }
        run.push(pt);
      }
      flush();
    });
    // Cursor lines + markers (visible series only).
    if (cursor2d !== null && P.cursor) {
      const x = xValue2d(data2d, cursor2d);
      const px = xPix(x);
      if (P.cursorXVisible && P.cursorXStyle !== "None") {
        ctx.strokeStyle = P.xCursorColor;
        ctx.lineWidth = 1;
        ctx.setLineDash(dash2d(P.cursorXStyle, 1));
        ctx.beginPath();
        ctx.moveTo(px, plot.y);
        ctx.lineTo(px, plot.y + plot.h);
        ctx.stroke();
        ctx.setLineDash([]);
      }
      const active = Math.min(P.activeSeries,
                              data2d.series.length - 1);
      data2d.series.forEach((entry, si) => {
        if (entry.visible === false
            || cursor2d >= entry.values.length
            || !isFinite(entry.values[cursor2d])) return;
        const py = yPix(entry.values[cursor2d]);
        if (si === active && P.cursorYVisible
            && P.cursorYStyle !== "None") {
          ctx.strokeStyle = P.yCursorColor;
          ctx.lineWidth = 1;
          ctx.setLineDash(dash2d(P.cursorYStyle, 1));
          ctx.beginPath();
          ctx.moveTo(plot.x, py);
          ctx.lineTo(plot.x + plot.w, py);
          ctx.stroke();
          ctx.setLineDash([]);
        }
        ctx.fillStyle = seriesStyle2d(si).color;
        ctx.beginPath();
        ctx.arc(px, py, 3.5, 0, Math.PI * 2);
        ctx.fill();
      });
      // Harmonic cursor: lines at multiples of cursor X.
      if (P.cursorMode === "Harmonic" && x > 0) {
        ctx.strokeStyle = P.xCursorColor;
        ctx.globalAlpha = 0.45;
        for (let m = 2; m <= 10; m++) {
          const hx = xPix(x * m);
          if (hx > plot.x + plot.w) break;
          ctx.beginPath();
          ctx.moveTo(hx, plot.y);
          ctx.lineTo(hx, plot.y + plot.h);
          ctx.stroke();
        }
        ctx.globalAlpha = 1;
      }
    }
    ctx.restore();
    // Color table strip (General page), right inside plot.
    if (P.colorTableVisible) {
      const tw = Math.max(8, Math.min(
        P.colorTableWidth || 100, plot.w * 0.25));
      const tx = plot.x + plot.w - tw - 4;
      const bands = Math.max(2,
        Math.min(256, P.colorTableNumber || 100));
      for (let b = 0; b < bands; b++) {
        const t = b / (bands - 1);
        ctx.fillStyle = "hsl(" + Math.round(240 - 240 * t)
          + ",90%,50%)";
        const y0 = plot.y + plot.h
          - (b + 1) / bands * plot.h;
        ctx.fillRect(tx, y0, tw, plot.h / bands + 1);
      }
      ctx.strokeStyle = P.axisColor;
      ctx.strokeRect(tx, plot.y, tw, plot.h);
    }
    // Legend: measured, clamped inside the plot, names
    // ellipsized to fit, on a translucent backing so the
    // waveform does not strike through the text.
    if (P.legend) {
      const entries = [];
      data2d.series.forEach((entry, si) => {
        if (entry.visible !== false)
          entries.push({ entry: entry, si: si });
      });
      if (entries.length) {
        const rowH = 16;
        const maxRows = Math.max(1,
          Math.floor((plot.h - 8) / rowH));
        const shown = entries.length > maxRows
          ? entries.slice(0, Math.max(0, maxRows - 1))
          : entries;
        const extra = entries.length - shown.length;
        let nameW = 0;
        for (const e of shown)
          nameW = Math.max(nameW,
            ctx.measureText(e.entry.name).width);
        if (extra > 0)
          nameW = Math.max(nameW, ctx.measureText(
            "+" + extra + " more").width);
        const boxW = Math.max(56, Math.min(
          plot.w - 8, nameW + 46));
        const rows = shown.length + (extra > 0 ? 1 : 0);
        const boxH = rows * rowH + 8;
        const boxX = plot.x + plot.w - boxW - 4
          - (P.colorTableVisible
             ? Math.min(P.colorTableWidth || 100,
                        plot.w * 0.25) + 8 : 0);
        const boxY = plot.y + 4;
        ctx.save();
        ctx.globalAlpha = 0.85;
        ctx.fillStyle = back;
        ctx.fillRect(boxX, boxY, boxW, boxH);
        ctx.globalAlpha = 0.35;
        ctx.strokeStyle = P.axisColor;
        ctx.lineWidth = 1;
        ctx.strokeRect(boxX, boxY, boxW, boxH);
        ctx.restore();
        ctx.textAlign = "left";
        shown.forEach((e, k) => {
          const ly = boxY + 16 + k * rowH;
          ctx.strokeStyle = seriesStyle2d(e.si).color;
          ctx.lineWidth = 2;
          ctx.beginPath();
          ctx.moveTo(boxX + 8, ly - 4);
          ctx.lineTo(boxX + 30, ly - 4);
          ctx.stroke();
          ctx.fillStyle = "#222222";
          ctx.fillText(fitText2d(ctx, e.entry.name,
                                 boxW - 42),
                       boxX + 36, ly);
        });
        if (extra > 0) {
          ctx.fillStyle = "#222222";
          ctx.fillText("+" + extra + " more",
            boxX + 36, boxY + 16 + shown.length * rowH);
        }
      }
    }
    return plot;
  }
  function reportAspect() {
    const iw = isFinite(props.imageWidth)
      && props.imageWidth > 0 ? props.imageWidth : 640;
    const ih = isFinite(props.imageHeight)
      && props.imageHeight > 0 ? props.imageHeight : 480;
    return Math.max(0.25, Math.min(4, iw / ih));
  }
  function draw2dFrame() {
    if (!canvas || !data2d || !view2d) return;
    ensureOverlay2d();
    if (!overlay2d) return;
    // Position/size from the canvas bounding rect, not
    // offsetLeft/Top (relative to the offset parent) plus
    // integer client size: with a scrolled or re-laid-out
    // task pane those disagreed and the overlay was offset
    // or sized differently from the canvas under it.
    const rect = canvas.getBoundingClientRect
      ? canvas.getBoundingClientRect() : null;
    const w = rect && rect.width > 0
      ? rect.width : canvas.clientWidth;
    const h = rect && rect.height > 0
      ? rect.height : canvas.clientHeight;
    if (w < 10 || h < 10) return;
    const scrollX = typeof window !== "undefined"
      ? (window.scrollX || 0) : 0;
    const scrollY = typeof window !== "undefined"
      ? (window.scrollY || 0) : 0;
    // Letterbox to the report aspect (imageWidth x
    // imageHeight, default 640x480): filling a tall or
    // wide task pane stretched the graph away from the
    // document picture aspect. Centered in the canvas;
    // the snapshot uses the same aspect. A host page
    // that is not a report picture (the web demo) sets
    // window.ActiveGLFill2d to fill the canvas instead,
    // so maximizing / zooming the browser does not
    // leave blank bands around a 4:3 graph.
    const fill2d = typeof window !== "undefined"
      && !!window.ActiveGLFill2d;
    const aspect = reportAspect();
    let fw = w, fh = w / aspect;
    if (fh > h) { fh = h; fw = h * aspect; }
    if (fill2d) { fw = w; fh = h; }
    overlay2d.style.display = "block";
    // The overlay is position:absolute, so left/top are
    // relative to its containing block (the nearest
    // positioned ancestor), not the document. Writing
    // document coordinates (rect + scroll) double-added
    // that ancestor's offset: in a centered card the
    // graph shifted right/down by the card position and
    // was clipped at the card edge, worse the wider /
    // more zoomed the window. Convert to containing-
    // block coordinates; with no positioned ancestor
    // the containing block is the document itself.
    let baseX = (rect ? rect.left : canvas.offsetLeft)
      + scrollX;
    let baseY = (rect ? rect.top : canvas.offsetTop)
      + scrollY;
    const op = overlay2d.offsetParent;
    if (op && rect && typeof getComputedStyle === "function"
        && getComputedStyle(op).position !== "static") {
      const opRect = op.getBoundingClientRect();
      baseX = rect.left - opRect.left - (op.clientLeft || 0);
      baseY = rect.top - opRect.top - (op.clientTop || 0);
    }
    overlay2d.style.left = (baseX + (w - fw) / 2) + "px";
    overlay2d.style.top = (baseY + (h - fh) / 2) + "px";
    overlay2d.style.width = fw + "px";
    overlay2d.style.height = fh + "px";
    const dpr = Math.min(3,
      (typeof devicePixelRatio !== "undefined"
       && devicePixelRatio) || 1);
    const bw = Math.max(1, Math.round(fw * dpr));
    const bh = Math.max(1, Math.round(fh * dpr));
    if (overlay2d.width !== bw || overlay2d.height !== bh) {
      overlay2d.width = bw;
      overlay2d.height = bh;
    }
    const ctx = overlay2d.getContext("2d");
    if (!ctx) return;
    // Map logical (CSS) pixels exactly onto the backing
    // store: bw/w and bh/h separately, so rounding the
    // backing size at fractional DPR (1.25/1.5 display
    // scaling) cannot squash the drawing.
    ctx.setTransform(bw / fw, 0, 0, bh / fh, 0, 0);
    overlay2d._plot = draw2d(ctx, fw, fh);
    // Cursor values live in the right split pane; the
    // bottom line is only the status hint.
    const P = props2d || defaultProps2d();
    const pane2d = cursorPaneBlocks2d(P);
    updateCursorSplit(pane2d.visible,
      P.cursorInfoWidth || 180, pane2d.blocks,
      data2d.name
        + "  (NVHLab 2D data, click: cursor, wheel: zoom,"
        + " drag: pan, double-click: reset,"
        + " right-click: Properties)");
  }

  // ---- 2D property sheet (v24) ------------------------------
  // Right-click on a 2D object (and the Properties button
  // while a 2D payload is shown) opens the ActiveGL2D
  // property page, mirroring the NVHLab 2D sheet tabs:
  // Function | XAxis | YAxis | Graph2D | Cursor | General |
  // Color. Before v24 the 2D overlay swallowed the
  // right-click and the button opened the 3D sheet.
  const SETTINGS_2D_KEY = "activegl2d.props.v1";
  // One document can hold several graphs (Word Graph
  // 1/2); a single shared key made Apply on one graph
  // overwrite the other's saved view/hidden series, so
  // edits vanished when switching back. Save per object;
  // the legacy shared key is still read as a fallback.
  function settings2dKey() {
    const id = data2d
      && (data2d.objectId || data2d.fingerprint);
    return id ? SETTINGS_2D_KEY + "." + id
              : SETTINGS_2D_KEY;
  }
  let props2d = null, panel2dEl = null, sheet2dState = null;
  // Full ActiveGL2D property set (v36), mirroring the
  // NVHLab DLL sheet pages field for field: Function
  // (Coordinate / Spectral Unit / Acoustic + jw Weighting
  // / Graph Type / marked-graph color + line style /
  // CompareMode), XAxis, YAxis (DBReference, Linear /
  // Logarithmic / DB radios, AutoScale buttons), Graph2D,
  // Cursor, General and Color. The pre-v36 sheet only had
  // a series check list and a note saying conversion stays
  // in NVHLab, so it never matched the NVHLab sheet.
  // Legacy keys (grid/legend/cursor/lineWidth/backColor/
  // gridColor/axisColor) are kept as mirrors so saved
  // state from older versions still loads.
  const COORD2D = ["Magnitude", "Phase", "Real Part",
                   "Imaginary Part", "Nyquist"];
  const SPECTRAL2D = ["Power", "Root Mean Square",
    "Power Spectral Density", "Root Spectral Density",
    "Energy Spectral Density"];
  const ACOUSTIC2D = ["None", "A", "B", "C", "D", "L"];
  const JW2D = ["1/(jw)^2", "1/(jw)", "None", "jw", "(jw)^2"];
  const GTYPE2D = ["Line", "Bar", "Curve", "CurveStep",
                   "Overlay", "Nyquist"];
  const LSTYLE2D = ["None", "Solid", "Dash", "Dot",
                    "DashDot", "DashDotDot"];
  const FSTYLE2D = ["None", "Single Color Solid",
    "Multi Color Flat Solid", "Multi Color Smooth Solid"];
  function defaultSeriesStyle2d(si) {
    return { color: SERIES_COLORS[si % SERIES_COLORS.length],
             fillColor: SERIES_COLORS[si % SERIES_COLORS.length],
             lineStyle: "Solid", graphType: "Line",
             fillStyle: "None", lineWidth: 1.5 };
  }
  function defaultProps2d() {
    return { grid: true, legend: true, cursor: true,
             lineWidth: 1.5, backColor: "#ffffff",
             gridColor: "#dddddd", axisColor: "#333333",
             coordinate: "Magnitude",
             spectral: "Root Mean Square", acoustic: "None",
             jw: "None", dbReference: 0, compareMode: false,
             activeSeries: 0, seriesStyle: [],
             xScale: "", xFormat: "Engineering",
             xPrecision: 4, xSelection: "Nominal Values",
             xUnitVisible: true, xUnitText: "",
             xVisible: true,
             yScale: "", yFormat: "Engineering",
             yPrecision: 4, syncYScale: true,
             syncWeighting: false, yUnitVisible: true,
             yUnitText: "", yVisible: true,
             backStyle: "Transparent", syncGraph: false,
             syncFill: false,
             xGridVisible: true, xGridStyle: "Solid",
             xGridWidth: 1, yGridVisible: true,
             yGridStyle: "Solid", yGridWidth: 1,
             cursorXVisible: true, cursorXStyle: "Solid",
             cursorYVisible: true, cursorYStyle: "Solid",
             cursorMode: "Main", cursorActiveMode: "Main",
             cursorInfo: true, viewAllData: false,
             cursorItems: { indices: true, values: true,
               deltaMax: false, deltaMin: false,
               maximum: true, minimum: true,
               reverberation: false, total: false },
             viewGraphInfo: false, cursorInfoWidth: 180,
             autoCursorInfo: false,
             titleVisible: true, subtitleVisible: true,
             colorTableVisible: false, colorTableWidth: 100,
             colorTableNumber: 100,
             controlBack: "#ffffff",
             xCursorColor: "#ff0000", yCursorColor: "#ff0000",
             xGridColor: "#dddddd", yGridColor: "#dddddd",
             xFontColor: "#333333", yFontColor: "#333333",
             titleFontColor: "#000000",
             subtitleFontColor: "#000000" };
  }
  function sanitizeProps2d(p) {
    const dflt = defaultProps2d();
    const dfltItems = Object.assign({}, dflt.cursorItems);
    const out = Object.assign(dflt,
      p && typeof p === "object" ? p : {});
    const pick = (v, list, d) =>
      list.indexOf(v) >= 0 ? v : d;
    const bool = k => { out[k] = !!out[k]; };
    ["grid", "legend", "cursor", "compareMode",
     "xUnitVisible", "xVisible", "syncYScale",
     "syncWeighting", "yUnitVisible", "yVisible",
     "syncGraph", "syncFill", "xGridVisible",
     "yGridVisible", "cursorXVisible", "cursorYVisible",
     "cursorInfo", "viewAllData", "viewGraphInfo",
     "autoCursorInfo", "titleVisible", "subtitleVisible",
     "colorTableVisible"].forEach(bool);
    out.lineWidth = isFinite(out.lineWidth)
      ? Math.max(0.5, Math.min(5, +out.lineWidth)) : 1.5;
    out.coordinate = pick(out.coordinate, COORD2D,
                          "Magnitude");
    out.spectral = pick(out.spectral, SPECTRAL2D,
                        "Root Mean Square");
    out.acoustic = pick(out.acoustic, ACOUSTIC2D, "None");
    out.jw = pick(out.jw, JW2D, "None");
    out.dbReference = isFinite(out.dbReference)
      && +out.dbReference > 0 ? +out.dbReference : 0;
    out.activeSeries = isFinite(out.activeSeries)
      ? Math.max(0, Math.floor(+out.activeSeries)) : 0;
    out.xScale = pick(out.xScale,
      ["", "Linear", "Logarithmic", "CPB"], "");
    out.yScale = pick(out.yScale,
      ["", "Linear", "Logarithmic", "DB"], "");
    for (const k of ["xFormat", "yFormat"])
      out[k] = pick(out[k],
        ["Engineering", "Fixed", "Scientific"],
        "Engineering");
    for (const k of ["xPrecision", "yPrecision"])
      out[k] = isFinite(out[k])
        ? Math.max(1, Math.min(6, Math.floor(+out[k]))) : 4;
    out.xSelection = pick(out.xSelection,
      ["Nominal Values", "Actual Values"],
      "Nominal Values");
    out.backStyle = pick(out.backStyle,
      ["Transparent", "Solid"], "Transparent");
    for (const k of ["xGridStyle", "yGridStyle",
                     "cursorXStyle", "cursorYStyle"])
      out[k] = pick(out[k], LSTYLE2D, "Solid");
    for (const k of ["xGridWidth", "yGridWidth"])
      out[k] = isFinite(out[k])
        ? Math.max(1, Math.min(5, Math.floor(+out[k]))) : 1;
    for (const k of ["cursorMode", "cursorActiveMode"])
      out[k] = pick(out[k], ["Main", "Delta", "Harmonic"],
                    "Main");
    out.cursorInfoWidth = isFinite(out.cursorInfoWidth)
      ? Math.max(80, Math.min(400,
          Math.floor(+out.cursorInfoWidth))) : 180;
    out.colorTableWidth = isFinite(out.colorTableWidth)
      ? Math.max(20, Math.min(300,
          Math.floor(+out.colorTableWidth))) : 100;
    out.colorTableNumber = isFinite(out.colorTableNumber)
      ? Math.max(2, Math.min(256,
          Math.floor(+out.colorTableNumber))) : 100;
    for (const k of ["xUnitText", "yUnitText"])
      out[k] = String(out[k] || "").slice(0, 32);
    for (const k of ["backColor", "gridColor", "axisColor",
                     "controlBack", "xCursorColor",
                     "yCursorColor", "xGridColor",
                     "yGridColor", "xFontColor",
                     "yFontColor", "titleFontColor",
                     "subtitleFontColor"])
      if (!/^#[0-9a-fA-F]{6}$/.test(String(out[k] || "")))
        out[k] = defaultProps2d()[k];
    // Legacy mirrors stay in step with the full fields.
    out.grid = out.xGridVisible || out.yGridVisible;
    out.cursor = out.cursorXVisible || out.cursorYVisible;
    out.gridColor = out.xGridColor;
    const items = Object.assign({},
      dfltItems,
      out.cursorItems && typeof out.cursorItems === "object"
        ? out.cursorItems : {});
    for (const k in items) items[k] = !!items[k];
    out.cursorItems = items;
    const styles = [];
    if (Array.isArray(out.seriesStyle))
      out.seriesStyle.slice(0, 64).forEach((st, si) => {
        const base = defaultSeriesStyle2d(si);
        const baseColor = base.color;
        const baseFill = base.fillColor;
        const one = Object.assign(base,
          st && typeof st === "object" ? st : {});
        if (!/^#[0-9a-fA-F]{6}$/.test(String(one.color || "")))
          one.color = baseColor;
        if (!/^#[0-9a-fA-F]{6}$/.test(
              String(one.fillColor || "")))
          one.fillColor = baseFill;
        one.lineStyle = pick(one.lineStyle, LSTYLE2D,
                             "Solid");
        one.graphType = pick(one.graphType, GTYPE2D, "Line");
        one.fillStyle = pick(one.fillStyle, FSTYLE2D,
                             "None");
        one.lineWidth = isFinite(one.lineWidth)
          ? Math.max(0.5, Math.min(5, +one.lineWidth)) : 1.5;
        styles.push(one);
      });
    out.seriesStyle = styles;
    return out;
  }
  function seriesStyle2d(si) {
    if (!props2d) props2d = defaultProps2d();
    if (!Array.isArray(props2d.seriesStyle))
      props2d.seriesStyle = [];
    while (props2d.seriesStyle.length <= si)
      props2d.seriesStyle.push(
        defaultSeriesStyle2d(props2d.seriesStyle.length));
    return props2d.seriesStyle[si];
  }
  // Effective axis scales: "" means follow the payload
  // (CPB -> CPB log X; signed time -> Linear Y; a dB
  // reference spectrum -> DB Y), as NVHLab opens them.
  function effXScale2d() {
    if (props2d && props2d.xScale) return props2d.xScale;
    return data2d && data2d.logX ? "CPB" : "Linear";
  }
  function effYScale2d() {
    if (props2d && props2d.yScale) return props2d.yScale;
    if (!data2d) return "Linear";
    if (data2d.realTime) return "Linear";
    return data2d.dbReference > 0
      && data2d.dbReference !== 1 ? "DB" : "Linear";
  }
  function effDbRef2d(entry) {
    if (props2d && props2d.dbReference > 0)
      return props2d.dbReference;
    if (entry && entry.dbReference > 0)
      return entry.dbReference;
    return data2d && data2d.dbReference > 0
      ? data2d.dbReference : 2e-5;
  }
  // Acoustic weighting in dB, same A/C formulas as the
  // ActiveGL2D DLL (B/D/L kept as settings only).
  function acousticDb2d(kind, f) {
    if (!(f > 0)) return 0;
    const f2 = f * f;
    if (kind === "A") {
      const ra = (12194.0 * 12194.0 * f2 * f2)
        / ((f2 + 20.6 * 20.6)
           * Math.sqrt((f2 + 107.7 * 107.7)
                       * (f2 + 737.9 * 737.9))
           * (f2 + 12194.0 * 12194.0));
      return 20.0 * Math.log10(ra) + 2.0;
    }
    if (kind === "C") {
      const rc = (12194.0 * 12194.0 * f2)
        / ((f2 + 20.6 * 20.6) * (f2 + 12194.0 * 12194.0));
      return 20.0 * Math.log10(rc) + 0.06;
    }
    return 0;
  }
  // Recompute every series display values from the raw
  // complex samples (NVHLab v71 payload) or, for legacy
  // display-value payloads, from the embedded magnitude /
  // signed samples, applying the Function page conversion
  // and the YAxis scale exactly as the DLL reconvert_one:
  // real time data keeps its sign under Linear, |v| under
  // Logarithmic and 20*log10(|v|/ref) under DB (negative
  // stretches flagged for the yellow draw); spectra take
  // Coordinate, then (Magnitude only) acoustic + jw
  // weighting and the spectral unit, then dB under DB.
  function recompute2d() {
    if (!data2d) return;
    if (!props2d) props2d = defaultProps2d();
    const yScale = effYScale2d();
    let yLo = Infinity, yHi = -Infinity;
    let firstValid = Infinity, lastValid = -Infinity;
    data2d.series.forEach(entry => {
      const n = entry.baseValues.length;
      const values = new Array(n);
      const negative = new Array(n).fill(false);
      const ref = effDbRef2d(entry);
      const realTime = entry.realTime;
      for (let i = 0; i < n; i++) {
        let v;
        if (realTime) {
          const raw = entry.real ? entry.real[i]
                                 : entry.baseValues[i];
          if (!isFinite(raw)) { values[i] = NaN; continue; }
          negative[i] = raw < 0;
          if (yScale === "DB")
            v = 20 * Math.log10(
              Math.max(Math.abs(raw), ref * 1e-10) / ref);
          else if (yScale === "Logarithmic")
            v = Math.abs(raw);
          else v = raw;
        } else {
          let re, im;
          if (entry.real) {
            re = entry.real[i];
            im = entry.imag ? entry.imag[i] : 0;
            if (!isFinite(re) || !isFinite(im)) {
              values[i] = NaN; continue;
            }
          } else if (isFinite(entry.baseValues[i])) {
            // Legacy display values: dB payloads invert to
            // the linear magnitude, others are magnitude.
            re = entry.baseIsDb
              ? ref * Math.pow(10, entry.baseValues[i] / 20)
              : Math.abs(entry.baseValues[i]);
            im = 0;
          } else { values[i] = NaN; continue; }
          const mag = entry.power
            ? Math.sqrt(Math.abs(re)) : Math.hypot(re, im);
          switch (props2d.coordinate) {
          case "Phase":
            v = Math.atan2(im, re) * 180 / Math.PI; break;
          case "Real Part": v = re; break;
          case "Imaginary Part": v = im; break;
          default: v = mag; break;
          }
          if (props2d.coordinate === "Magnitude"
              || props2d.coordinate === "Nyquist") {
            const f = xValue2d(data2d, i);
            v *= Math.pow(10,
              acousticDb2d(props2d.acoustic, f) / 20);
            const om = 2 * Math.PI
              * (f > 0 ? f : (entry.df > 0 ? entry.df : 1));
            if (props2d.jw === "1/(jw)^2") v /= om * om;
            else if (props2d.jw === "1/(jw)") v /= om;
            else if (props2d.jw === "jw") v *= om;
            else if (props2d.jw === "(jw)^2") v *= om * om;
            let df = entry.df > 0 ? entry.df : 1;
            if (entry.dataKind === "CPB" && f > 0
                && i + 1 < n) {
              const fn = xValue2d(data2d, i + 1);
              if (fn > f)
                df = f * (Math.sqrt(fn / f)
                          - Math.sqrt(f / fn));
            }
            const nbw = entry.nbw > 0 ? entry.nbw : 1;
            if (props2d.spectral === "Power") v = v * v;
            else if (props2d.spectral
                     === "Power Spectral Density")
              v = v * v / (df * nbw);
            else if (props2d.spectral
                     === "Root Spectral Density")
              v = v / Math.sqrt(df * nbw);
            else if (props2d.spectral
                     === "Energy Spectral Density")
              v = v * v / df;
            if (yScale === "DB") {
              const powerLike =
                props2d.spectral === "Power"
                || props2d.spectral
                   === "Power Spectral Density"
                || props2d.spectral
                   === "Energy Spectral Density";
              const lin = powerLike
                ? Math.sqrt(Math.abs(v)) : v;
              v = 20 * Math.log10(
                Math.max(lin, ref * 1e-10) / ref);
            }
          }
        }
        values[i] = v;
        if (isFinite(v)) {
          if (v < yLo) yLo = v;
          if (v > yHi) yHi = v;
          if (i < firstValid) firstValid = i;
          if (i > lastValid) lastValid = i;
        }
      }
      entry.values = values;
      entry.negative = negative;
    });
    if (isFinite(yLo) && isFinite(yHi)) {
      data2d.yMin = yLo; data2d.yMax = yHi;
    }
    if (isFinite(firstValid)) {
      data2d.firstValid = firstValid;
      data2d.lastValid = lastValid;
    }
    data2d.bipolar = yScale === "Linear"
      && data2d.series.some(e => e.realTime)
      && data2d.yMin < 0;
    const amp = data2d.amplitudeUnit || "";
    data2d.yUnit = yScale === "DB"
      ? "dB/" + formatRef(effDbRef2d(null))
        + (amp ? " [" + amp + "]" : "")
      : amp;
  }
  // Function / Y-scale change: reconvert and re-level Y
  // (X view kept), as the DLL sheet does.
  function functionChanged2d() {
    recompute2d();
    if (data2d && view2d) {
      const auto = autoView2d(data2d);
      view2d.y0 = auto.y0; view2d.y1 = auto.y1;
    }
  }
  // A saved X view extending far past the data (zoomed
  // out, or saved before trailing padding was excluded)
  // squeezes the curve into part of the plot; pull such
  // a side back to the data extent. Zoomed-in views and
  // modest margins, and the Y range the user set on the
  // YAxis page, are kept as saved.
  function clampSavedViewX(view, d) {
    const auto = autoView2d(d);
    const span = Math.abs(auto.x1 - auto.x0) || 1;
    if (view.x0 < auto.x0 - span * 0.25) view.x0 = auto.x0;
    if (view.x1 > auto.x1 + span * 0.25) view.x1 = auto.x1;
    if (!(view.x1 > view.x0)) { view.x0 = auto.x0;
                                view.x1 = auto.x1; }
    return view;
  }
  // Which saved view, if any, may be restored over d?
  //  * Fingerprinted save (v28+): only the exact same
  //    data gets its saved view back (an intentional zoom
  //    persists; different/re-embedded data starts auto).
  //  * Legacy save (no fingerprint): a view that contains
  //    the data is kept, but a view that clips the data
  //    -- the reported 0..15000 axis over a negative-going
  //    waveform, saved from another graph or older data
  //    under the same/empty object id -- is widened to
  //    the union with the auto range, never clipped.
  function resolveSavedView2d(saved, d) {
    if (!saved || !d || !saved.view) return null;
    const v = saved.view;
    if (!isFinite(v.x0) || !isFinite(v.x1)
        || !isFinite(v.y0) || !isFinite(v.y1)
        || !(v.x1 > v.x0) || !(v.y1 > v.y0)) return null;
    if (saved.fingerprint) {
      if (saved.fingerprint !== d.fingerprint) return null;
      return clampSavedViewX(
        { x0: +v.x0, x1: +v.x1, y0: +v.y0, y1: +v.y1 }, d);
    }
    if (saved.objectId && d.objectId
        && String(saved.objectId) !== String(d.objectId))
      return null;
    const auto = autoView2d(d);
    const epsX = Math.abs(auto.x1 - auto.x0) * 1e-9;
    const epsY = Math.abs(auto.y1 - auto.y0) * 1e-9;
    const contains =
      v.x0 <= auto.x0 + epsX && v.x1 >= auto.x1 - epsX
      && v.y0 <= d.yMin + epsY && v.y1 >= d.yMax - epsY;
    if (contains)
      return clampSavedViewX(
        { x0: +v.x0, x1: +v.x1, y0: +v.y0, y1: +v.y1 }, d);
    return clampSavedViewX(
      { x0: Math.min(v.x0, auto.x0),
        x1: Math.max(v.x1, auto.x1),
        y0: Math.min(v.y0, auto.y0),
        y1: Math.max(v.y1, auto.y1) }, d);
  }
  function save2dState() {
    if (!data2d || !view2d) return;
    const payload = JSON.stringify({
      version: 3,
      objectId: data2d.objectId,
      fingerprint: data2d.fingerprint,
      view: view2d,
      props: sanitizeProps2d(props2d), title: props.title,
      subtitle: props.subtitle,
      hidden: data2d.series.map(s => !s.visible) });
    const st = officeSettings();
    if (st) {
      try { st.set(settings2dKey(), payload);
            st.saveAsync(() => {}); } catch (err) {}
    } else if (!inOffice()) {
      try { localStorage.setItem(settings2dKey(), payload); }
      catch (err) {}
    }
  }
  function load2dState() {
    let raw = null;
    const st = officeSettings();
    if (st) {
      try { raw = st.get(settings2dKey())
               || st.get(SETTINGS_2D_KEY); }
      catch (err) {}
    } else if (!inOffice()) {
      try { raw = localStorage.getItem(settings2dKey())
               || localStorage.getItem(SETTINGS_2D_KEY); }
      catch (err) {}
    }
    if (!raw || !data2d) return;
    try {
      const data = typeof raw === "string"
        ? JSON.parse(raw) : raw;
      if (!data || typeof data !== "object") return;
      // Display preferences (grid/legend/colors/...) are
      // the user's and carry across graphs; view, hidden
      // series and title belong to one data set only.
      if (data.props) props2d = sanitizeProps2d(data.props);
      const sameData = data.fingerprint
        ? data.fingerprint === data2d.fingerprint
        : !(data.objectId && data2d.objectId
            && String(data.objectId)
               !== String(data2d.objectId));
      if (!sameData) {
        // Per-graph style belongs to one data set; the
        // Function conversion preferences carry over, as
        // the NVHLab registry settings do. Switching to
        // signed time data opens Linear (DLL rule), and a
        // CPB graph opens as Bar.
        props2d.seriesStyle = [];
        props2d.activeSeries = 0;
        props2d.coordinate = "Magnitude";
        props2d.spectral = "Root Mean Square";
        props2d.acoustic = "None";
        props2d.jw = "None";
        props2d.dbReference = 0;
        props2d.xScale = "";
        props2d.yScale = data2d.realTime ? "Linear" : "";
        if (data2d.logX)
          data2d.series.forEach((entry, si) => {
            seriesStyle2d(si).graphType = "Bar"; });
      }
      // Resolved by apply2dPayload after recompute2d, so
      // the saved view is checked against the converted
      // values actually shown.
      pendingSavedView2d = data;
      if (sameData && Array.isArray(data.hidden)
          && data.hidden.length === data2d.series.length)
        data2d.series.forEach((s, i) => {
          s.visible = !data.hidden[i]; });
      if (sameData && data.title)
        props.title = String(data.title);
      if (sameData && data.subtitle)
        props.subtitle = String(data.subtitle);
    } catch (err) { /* keep defaults */ }
  }
  function openPropertySheet(page) {
    if (mode2d && data2d) { open2dSheet(); return; }
    // Rebuild after a payload change dropped the sheet
    // (invalidatePropertySheets), so the Function list
    // and fields belong to the graph now shown.
    if (!sheetApi) sheetApi = buildPropertySheet();
    if (sheetApi) sheetApi.open(page || "Function");
  }
  function open2dSheet() {
    if (!data2d || !view2d) return;
    if (!props2d) props2d = defaultProps2d();
    // Already open for this data: keep it (and its Cancel
    // snapshot). A right-click fires both contextmenu and
    // pointerup in some webviews, and re-opening rebuilt
    // the sheet and re-snapshotted over the user's edits.
    if (panel2dEl && panel2dEl.style.display === "block"
        && sheet2dState
        && sheet2dState.fingerprint === data2d.fingerprint)
      return;
    if (panel2dEl) panel2dEl.remove();
    // Snapshot for Cancel, like the 3D sheet.
    sheet2dState = {
      view: Object.assign({}, view2d),
      props: JSON.parse(JSON.stringify(props2d)),
      title: props.title, subtitle: props.subtitle,
      hidden: data2d.series.map(s => !s.visible),
      fingerprint: data2d.fingerprint,
      dirty: false, page: "Function" };
    build2dSheet();
    panel2dEl.style.display = "block";
  }
  function build2dSheet() {
    if (!document.getElementById("ag3d-style")) {
      // Reuse the 3D sheet styles; build it once (hidden).
      sheetApi = buildPropertySheet();
    }
    panel2dEl = el("div", "ag3d-panel");
    // Keep OK/Cancel/Apply captions in English; the
    // Office webview auto-translate renamed them.
    panel2dEl.setAttribute("translate", "no");
    panel2dEl.setAttribute("lang", "en");
    panel2dEl.id = "ag2dPanel";
    panel2dEl.style.display = "none";
    const head = el("div", "ag3d-head");
    head.appendChild(
      el("span", null, "ActiveGL2D Property Page"));
    const closeBtn = el("button", null, "\u00D7");
    closeBtn.type = "button"; closeBtn.title = "Close";
    head.appendChild(closeBtn);
    panel2dEl.appendChild(head);
    const NAMES = ["Function", "XAxis", "YAxis", "Graph2D",
                   "Cursor", "General", "Color"];
    const tabs = el("div", "ag3d-tabs");
    const row = el("div", "ag3d-tabrow");
    const pages = {}, tabBtns = {};
    for (const name of NAMES) {
      const b = el("button", null, name);
      b.type = "button";
      b.addEventListener("click", () => showPage(name));
      row.appendChild(b); tabBtns[name] = b;
      pages[name] = el("div", "ag3d-page");
    }
    tabs.appendChild(row);
    panel2dEl.appendChild(tabs);
    let helpApi2d = null;
    function showPage(name) {
      sheet2dState.page = name;
      for (const k in pages) {
        pages[k].classList.toggle("on", k === name);
        tabBtns[k].classList.toggle("on", k === name);
      }
      if (helpApi2d) helpApi2d.pageChanged();
    }
    helpApi2d = attachHelp(panel2dEl, head, tabs,
                           () => sheet2dState.page);
    const col = page => {
      const c = el("div", "ag3d-col");
      page.appendChild(c); return c;
    };
    // Every control registers a reader that copies its
    // current field value into the live state. Edits apply
    // live (like the 3D sheet), and Apply/OK re-reads all
    // fields before saving, so a value whose input/change
    // event never fired (unblurred field, color picker in
    // the Office webview) is still applied -- before, Apply
    // only saved whatever the live handlers had caught.
    // Readers resolve series/props/view through the current
    // objects by index/key, never captured entries, so a
    // payload reload cannot detach the sheet.
    const readers = [];
    sheet2dReaders = readers;
    const refresh = () => {
      try { draw2dFrame(); } catch (err) {}
    };
    const check = (label, value, apply) => {
      const r = el("div", "ag3d-row ag3d-check");
      const box = el("input"); box.type = "checkbox";
      box.checked = !!value;
      box.addEventListener("change",
        () => apply(box.checked));
      readers.push(() => apply(box.checked));
      r.appendChild(box);
      r.appendChild(el("label", null, label));
      return r;
    };
    const fieldRow = (label, type, value, attrs, apply) => {
      const r = el("div", "ag3d-row");
      if (label) r.appendChild(el("label", null, label));
      const inp = el("input");
      inp.type = type; inp.value = value;
      for (const k in attrs) inp.setAttribute(k, attrs[k]);
      inp.addEventListener("input", () => apply(inp));
      inp.addEventListener("change", () => apply(inp));
      readers.push(() => apply(inp));
      r.appendChild(inp);
      return { row: r, inp: inp };
    };
    const numRow = (label, value, apply) =>
      fieldRow(label, "number", formatValue(value),
        { step: "any" }, inp => {
          const v = parseFloat(inp.value);
          if (isFinite(v)) apply(v);
        }).row;
    // Axis Minimum/Maximum as a pair. Before, each field
    // was rejected silently when it crossed the other end
    // (set Minimum above the current Maximum, press Apply,
    // nothing changed). Now the pair is read together:
    // moving one end past the other shifts the other end
    // by the old span (and updates its field), so the new
    // range can then be typed in either order.
    const axisPair = (parent, loKey, hiKey) => {
      let minInp = null, maxInp = null;
      const applyPair = which => {
        if (!view2d || !minInp || !maxInp) return;
        const lo = parseFloat(minInp.value);
        const hi = parseFloat(maxInp.value);
        const span = view2d[hiKey] - view2d[loKey];
        if (isFinite(lo) && isFinite(hi)) {
          if (lo < hi) {
            view2d[loKey] = lo; view2d[hiKey] = hi;
          } else if (which === "min") {
            view2d[loKey] = lo;
            view2d[hiKey] = lo + Math.abs(span || 1);
            maxInp.value = formatValue(view2d[hiKey]);
          } else if (which === "max") {
            view2d[hiKey] = hi;
            view2d[loKey] = hi - Math.abs(span || 1);
            minInp.value = formatValue(view2d[loKey]);
          } else if (lo > hi) {
            view2d[loKey] = hi; view2d[hiKey] = lo;
          } else {
            view2d[loKey] = lo - Math.abs(span || 1) / 2;
            view2d[hiKey] = hi + Math.abs(span || 1) / 2;
          }
        } else if (isFinite(lo) && lo < view2d[hiKey]) {
          view2d[loKey] = lo;
        } else if (isFinite(hi) && hi > view2d[loKey]) {
          view2d[hiKey] = hi;
        }
      };
      const minF = fieldRow("Minimum", "number",
        formatValue(view2d[loKey]), { step: "any" },
        () => applyPair("min"));
      const maxF = fieldRow("Maximum", "number",
        formatValue(view2d[hiKey]), { step: "any" },
        () => applyPair("max"));
      minInp = minF.inp; maxInp = maxF.inp;
      // fieldRow registered per-field readers; replace
      // them with one pair reader for Apply/OK.
      readers.splice(readers.length - 2, 2,
                     () => applyPair("commit"));
      parent.appendChild(maxF.row);
      parent.appendChild(minF.row);
    };
    // ---- Pages, mirroring the NVHLab ActiveGL2D sheet ----
    const rebuild = () => {
      panel2dEl.remove();
      build2dSheet();
      panel2dEl.style.display = "block";
    };
    const groupLabel = text => {
      const d = el("div", null, text);
      d.className = "ag3d-section";
      return d;
    };
    const selRow = (label, options, value, apply,
                    disabled) => {
      const r = el("div", "ag3d-row ag3d-above");
      if (label) r.appendChild(el("label", null, label));
      const sel = el("select");
      for (const o of options) {
        const opt = el("option", null, o);
        opt.value = o;
        if (o === value) opt.selected = true;
        sel.appendChild(opt);
      }
      sel.disabled = !!disabled;
      sel.addEventListener("change", () => apply(sel.value));
      readers.push(() => { if (!sel.disabled)
                             apply(sel.value); });
      r.appendChild(sel);
      return r;
    };
    const radioRow = (name, options, value, apply,
                      disabledValues) => {
      const r = el("div", "ag3d-row");
      r.style.flexWrap = "wrap";
      for (const o of options) {
        const lab = el("label");
        lab.style.cssText =
          "display:flex;align-items:center;gap:3px;flex:none";
        const inp = el("input");
        inp.type = "radio"; inp.name = name; inp.value = o;
        inp.checked = o === value;
        inp.disabled = !!(disabledValues
                          && disabledValues.indexOf(o) >= 0);
        inp.addEventListener("change", () => {
          if (inp.checked) apply(o);
        });
        readers.push(() => {
          if (inp.checked && !inp.disabled) apply(o);
        });
        lab.appendChild(inp);
        lab.appendChild(el("span", null, o));
        r.appendChild(lab);
      }
      return r;
    };
    const btnRow = (label, onClick, disabled) => {
      const r = el("div", "ag3d-row");
      const b = el("button", null, label);
      b.type = "button"; b.disabled = !!disabled;
      b.style.cssText = "flex:1;padding:4px 6px;cursor:pointer;background:#fff;border:1px solid #D6DEE8;border-radius:6px;color:#1B1B1B";
      b.addEventListener("click", onClick);
      r.appendChild(b);
      return r;
    };
    // Color button like the NVHLab sheet: the button face
    // is the color, clicking opens the color picker.
    const colorBtn = (label, get, set) => {
      const r = el("div", "ag3d-row ag3d-above");
      if (label) r.appendChild(el("label", null, label));
      const b = el("button", "ag3d-colorbtn", label || "");
      b.type = "button";
      b.style.background = get();
      const inp = el("input");
      inp.type = "color"; inp.value = get();
      inp.style.display = "none";
      const apply = () => {
        if (/^#[0-9a-fA-F]{6}$/.test(inp.value)
            && inp.value !== get()) {
          set(inp.value);
          b.style.background = inp.value;
        }
      };
      inp.addEventListener("input", apply);
      inp.addEventListener("change", apply);
      readers.push(apply);
      b.addEventListener("click", () => inp.click());
      r.appendChild(b);
      r.appendChild(inp);
      return r;
    };
    const marked = () => Math.max(0, Math.min(
      props2d.activeSeries || 0, data2d.series.length - 1));
    const realTime = !!data2d.realTime;

    // Function page.
    const fLeft = col(pages.Function);
    const fRight = col(pages.Function);
    fLeft.appendChild(groupLabel("Function List"));
    const list = el("div", "ag3d-list");
    data2d.series.forEach((entry, si) => {
      const item = el("div");
      if (si === marked()) item.className = "on";
      const box = el("input"); box.type = "checkbox";
      box.checked = entry.visible !== false;
      const apply = () => {
        if (data2d && data2d.series[si])
          data2d.series[si].visible = box.checked;
      };
      box.addEventListener("change", apply);
      box.addEventListener("click", e => e.stopPropagation());
      readers.push(apply);
      item.appendChild(box);
      item.appendChild(el("span", null, " " + entry.name));
      item.title = entry.name;
      item.style.color = seriesStyle2d(si).color;
      item.addEventListener("click", () => {
        if (props2d.activeSeries !== si) {
          props2d.activeSeries = si;
          rebuild();
        }
      });
      list.appendChild(item);
    });
    fLeft.appendChild(list);
    const colorStyleRow = el("div", "ag3d-row2");
    colorStyleRow.appendChild(colorBtn("Graph Line Color",
      () => seriesStyle2d(marked()).color,
      v => { seriesStyle2d(marked()).color = v; }));
    const lsWrap = el("div");
    lsWrap.appendChild(selRow("", LSTYLE2D,
      seriesStyle2d(marked()).lineStyle, v => {
        const st = seriesStyle2d(marked());
        if (st.lineStyle !== v) st.lineStyle = v;
      }));
    colorStyleRow.appendChild(lsWrap);
    fLeft.appendChild(colorStyleRow);
    fLeft.appendChild(check("CompareMode",
      props2d.compareMode,
      v => { props2d.compareMode = v; }));
    // Coordinate / Spectral / Acoustic / jw do not apply
    // to real time data; keep the layout, disabled, as
    // the NVHLab sheet does.
    fRight.appendChild(selRow("Coordinate", COORD2D,
      props2d.coordinate, v => {
        if (props2d.coordinate !== v) {
          props2d.coordinate = v;
          functionChanged2d();
        }
      }, realTime));
    fRight.appendChild(selRow("Spectral Unit", SPECTRAL2D,
      props2d.spectral, v => {
        if (props2d.spectral !== v) {
          props2d.spectral = v;
          functionChanged2d();
        }
      }, realTime));
    const weightRow = el("div", "ag3d-row2");
    const awWrap = el("div");
    awWrap.appendChild(selRow("Acoustic Weighting",
      ACOUSTIC2D, props2d.acoustic, v => {
        if (props2d.acoustic !== v) {
          props2d.acoustic = v;
          functionChanged2d();
        }
      }, realTime));
    const jwWrap = el("div");
    jwWrap.appendChild(selRow("jw Weighting", JW2D,
      props2d.jw, v => {
        if (props2d.jw !== v) {
          props2d.jw = v;
          functionChanged2d();
        }
      }, realTime));
    weightRow.appendChild(awWrap);
    weightRow.appendChild(jwWrap);
    fRight.appendChild(weightRow);
    fRight.appendChild(selRow("Graph Type", GTYPE2D,
      seriesStyle2d(marked()).graphType, v => {
        const st = seriesStyle2d(marked());
        if (st.graphType !== v) st.graphType = v;
      }));

    // XAxis page.
    const xLeft = col(pages.XAxis);
    const xRight = col(pages.XAxis);
    axisPair(xLeft, "x0", "x1");
    xLeft.appendChild(radioRow("ag2dXScale",
      ["Linear", "Logarithmic", "CPB"], effXScale2d(),
      v => {
        if (effXScale2d() !== v) {
          props2d.xScale = v;
          if (v !== "Linear" && view2d.x0 <= 0) {
            const auto = autoView2d(data2d);
            view2d.x0 = auto.x0 > 0 ? auto.x0
              : Math.max(1e-9, view2d.x1 / 1000);
          }
          refresh();
        }
      }, realTime ? ["Logarithmic", "CPB"] : null));
    xLeft.appendChild(selRow("Number Format",
      ["Engineering", "Fixed", "Scientific"],
      props2d.xFormat, v => { props2d.xFormat = v; }));
    xLeft.appendChild(selRow("Precision",
      ["1 digits", "2 digits", "3 digits", "4 digits",
       "5 digits", "6 digits"],
      props2d.xPrecision + " digits",
      v => { props2d.xPrecision = parseInt(v, 10) || 4; }));
    xRight.appendChild(btnRow("AutoScale", () => {
      const auto = autoView2d(data2d);
      view2d.x0 = auto.x0; view2d.x1 = auto.x1;
      refresh(); rebuild();
    }));
    xRight.appendChild(selRow("X-axis Selection",
      ["Nominal Values", "Actual Values"],
      props2d.xSelection,
      v => { props2d.xSelection = v; }));
    xRight.appendChild(check("Unit", props2d.xUnitVisible,
      v => { props2d.xUnitVisible = v; }));
    xRight.appendChild(fieldRow("", "text",
      props2d.xUnitText || data2d.xUnit || {}, {},
      inp => { props2d.xUnitText = inp.value; }).row);
    xRight.appendChild(check("Visible", props2d.xVisible,
      v => { props2d.xVisible = v; }));

    // YAxis page. The second field is Minimum under
    // Linear and Range (dB span / decades) under DB /
    // Logarithmic, as on the NVHLab sheet.
    const yLeft = col(pages.YAxis);
    const yRight = col(pages.YAxis);
    const yScaleNow = effYScale2d();
    let yMaxInp = null, ySecondInp = null;
    const applyYPair = () => {
      if (!view2d || !yMaxInp || !ySecondInp) return;
      const hi = parseFloat(yMaxInp.value);
      const second = parseFloat(ySecondInp.value);
      if (!isFinite(hi) || !isFinite(second)) return;
      if (yScaleNow === "DB") {
        if (second > 0) {
          view2d.y1 = hi; view2d.y0 = hi - second;
        }
      } else if (yScaleNow === "Logarithmic") {
        if (hi > 0 && second > 0) {
          view2d.y1 = hi;
          view2d.y0 = hi / Math.pow(10, second);
        }
      } else if (second < hi) {
        view2d.y0 = second; view2d.y1 = hi;
      }
    };
    const yMaxF = fieldRow("Maximum", "number",
      formatValue(view2d.y1), { step: "any" },
      () => applyYPair());
    const ySecondVal = yScaleNow === "DB"
      ? view2d.y1 - view2d.y0
      : yScaleNow === "Logarithmic"
        ? (view2d.y1 > 0 && view2d.y0 > 0
           ? Math.log10(view2d.y1 / view2d.y0) : 4)
        : view2d.y0;
    const ySecondF = fieldRow(
      yScaleNow === "Linear" ? "Minimum" : "Range",
      "number", formatValue(ySecondVal), { step: "any" },
      () => applyYPair());
    yMaxInp = yMaxF.inp; ySecondInp = ySecondF.inp;
    readers.splice(readers.length - 2, 2, applyYPair);
    yLeft.appendChild(yMaxF.row);
    yLeft.appendChild(ySecondF.row);
    yLeft.appendChild(fieldRow("DBReference", "text",
      formatRef(effDbRef2d(null)), { spellcheck: "false" },
      inp => {
        const v = parseFloat(inp.value);
        if (isFinite(v) && v > 0
            && v !== effDbRef2d(null)) {
          props2d.dbReference = v;
          functionChanged2d();
        }
      }).row);
    yLeft.appendChild(radioRow("ag2dYScale",
      ["Linear", "Logarithmic", "DB"], yScaleNow, v => {
        if (effYScale2d() !== v) {
          props2d.yScale = v;
          functionChanged2d();
          refresh();
          rebuild();
        }
      }));
    yLeft.appendChild(selRow("Number Format",
      ["Engineering", "Fixed", "Scientific"],
      props2d.yFormat, v => { props2d.yFormat = v; }));
    yLeft.appendChild(selRow("Precision",
      ["1 digits", "2 digits", "3 digits", "4 digits",
       "5 digits", "6 digits"],
      props2d.yPrecision + " digits",
      v => { props2d.yPrecision = parseInt(v, 10) || 4; }));
    const autoY = mode => {
      const auto = autoView2d(data2d);
      if (mode === "input"
          && data2d.inputRange > 0
          && effYScale2d() === "Linear") {
        view2d.y0 = -data2d.inputRange;
        view2d.y1 = data2d.inputRange;
      } else if (mode === "max") {
        const span = view2d.y1 - view2d.y0;
        view2d.y1 = auto.y1;
        view2d.y0 = effYScale2d() === "Logarithmic"
          ? auto.y1 / Math.pow(10,
              Math.max(0.1, Math.log10(
                Math.max(1e-30, auto.y1))
                - Math.log10(Math.max(1e-30, auto.y0))))
          : auto.y1 - span;
      } else {
        view2d.y0 = auto.y0; view2d.y1 = auto.y1;
      }
      refresh(); rebuild();
    };
    yRight.appendChild(btnRow("AutoScale",
      () => autoY("auto")));
    yRight.appendChild(btnRow("AutoScale (InputRange)",
      () => autoY("input")));
    yRight.appendChild(btnRow("AutoScale (Max)",
      () => autoY("max")));
    yRight.appendChild(check("Sync YAxis Scale",
      props2d.syncYScale,
      v => { props2d.syncYScale = v; }));
    yRight.appendChild(check("Sync Weighting",
      props2d.syncWeighting,
      v => { props2d.syncWeighting = v; }));
    yRight.appendChild(check("Unit", props2d.yUnitVisible,
      v => { props2d.yUnitVisible = v; }));
    yRight.appendChild(fieldRow("", "text",
      props2d.yUnitText || data2d.yUnit || {}, {},
      inp => { props2d.yUnitText = inp.value; }).row);
    yRight.appendChild(check("Visible", props2d.yVisible,
      v => { props2d.yVisible = v; }));

    // Graph2D page.
    const gLeft = col(pages.Graph2D);
    const gRight = col(pages.Graph2D);
    gLeft.appendChild(groupLabel("GraphArea"));
    gLeft.appendChild(selRow("BackStyle",
      ["Transparent", "Solid"], props2d.backStyle,
      v => { props2d.backStyle = v; }));
    gLeft.appendChild(check("Sync Graph", props2d.syncGraph,
      v => { props2d.syncGraph = v; }));
    gLeft.appendChild(check("Sync FillStyle",
      props2d.syncFill, v => { props2d.syncFill = v; }));
    gLeft.appendChild(selRow("LineStyle", LSTYLE2D,
      seriesStyle2d(marked()).lineStyle, v => {
        seriesStyle2d(marked()).lineStyle = v; }));
    gLeft.appendChild(selRow("FillStyle", FSTYLE2D,
      seriesStyle2d(marked()).fillStyle, v => {
        seriesStyle2d(marked()).fillStyle = v; }));
    gLeft.appendChild(numRow("LineWidth",
      seriesStyle2d(marked()).lineWidth, v => {
        seriesStyle2d(marked()).lineWidth =
          Math.max(0.5, Math.min(5, v));
        props2d.lineWidth = seriesStyle2d(marked()).lineWidth;
      }));
    gLeft.appendChild(check("Legend", props2d.legend,
      v => { props2d.legend = v; }));
    gRight.appendChild(groupLabel("X - Grid"));
    gRight.appendChild(check("Visible", props2d.xGridVisible,
      v => { props2d.xGridVisible = v; }));
    gRight.appendChild(selRow("LineStyle", LSTYLE2D,
      props2d.xGridStyle, v => { props2d.xGridStyle = v; }));
    gRight.appendChild(numRow("Width", props2d.xGridWidth,
      v => { props2d.xGridWidth =
               Math.max(1, Math.min(5, Math.floor(v))); }));
    gRight.appendChild(groupLabel("Y - Grid"));
    gRight.appendChild(check("Visible", props2d.yGridVisible,
      v => { props2d.yGridVisible = v; }));
    gRight.appendChild(selRow("LineStyle", LSTYLE2D,
      props2d.yGridStyle, v => { props2d.yGridStyle = v; }));
    gRight.appendChild(numRow("Width", props2d.yGridWidth,
      v => { props2d.yGridWidth =
               Math.max(1, Math.min(5, Math.floor(v))); }));

    // Cursor page.
    const cLeft = col(pages.Cursor);
    const cRight = col(pages.Cursor);
    cLeft.appendChild(groupLabel("X - Cursor"));
    cLeft.appendChild(check("Visible",
      props2d.cursorXVisible,
      v => { props2d.cursorXVisible = v; }));
    cLeft.appendChild(selRow("", LSTYLE2D,
      props2d.cursorXStyle,
      v => { props2d.cursorXStyle = v; }));
    cLeft.appendChild(groupLabel("Y - Cursor"));
    cLeft.appendChild(check("Visible",
      props2d.cursorYVisible,
      v => { props2d.cursorYVisible = v; }));
    cLeft.appendChild(selRow("", LSTYLE2D,
      props2d.cursorYStyle,
      v => { props2d.cursorYStyle = v; }));
    cLeft.appendChild(selRow("CursorMode",
      ["Main", "Delta", "Harmonic"], props2d.cursorMode,
      v => { props2d.cursorMode = v; }));
    cLeft.appendChild(selRow("Cursor Active Mode",
      ["Main", "Delta", "Harmonic"],
      props2d.cursorActiveMode,
      v => { props2d.cursorActiveMode = v; }));
    cRight.appendChild(check("Cursor Info.",
      props2d.cursorInfo, v => { props2d.cursorInfo = v; }));
    cRight.appendChild(check("ViewAllData",
      props2d.viewAllData, v => { props2d.viewAllData = v; }));
    const cursorItems = [
      ["indices", "Cursor Indices"],
      ["values", "Cursor Values"],
      ["deltaMax", "DeltaMaximumValue Class"],
      ["deltaMin", "DeltaMinimumValue Class"],
      ["maximum", "Maximum Value"],
      ["minimum", "MinimumValue"],
      ["reverberation", "ReverberationTime"],
      ["total", "Total"]];
    for (const [key, label] of cursorItems)
      cRight.appendChild(check(label,
        props2d.cursorItems[key],
        v => { props2d.cursorItems[key] = v; }));
    cRight.appendChild(check("View Graph Infomation",
      props2d.viewGraphInfo,
      v => { props2d.viewGraphInfo = v; }));
    cRight.appendChild(numRow("CursorInfo Width",
      props2d.cursorInfoWidth, v => {
        props2d.cursorInfoWidth =
          Math.max(80, Math.min(400, Math.floor(v))); }));
    cRight.appendChild(check(
      "Show Cursor Info. Automatically",
      props2d.autoCursorInfo,
      v => { props2d.autoCursorInfo = v; }));

    // General page.
    const nLeft = col(pages.General);
    const nRight = col(pages.General);
    nLeft.appendChild(check("ChartTitle Visible",
      props2d.titleVisible, v => {
        props2d.titleVisible = v;
        props.titleVisible = v; applyTitle(); }));
    nLeft.appendChild(fieldRow("", "text", props.title, {},
      inp => { props.title = inp.value;
               applyTitle(); }).row);
    nLeft.appendChild(check("ChartSubTitle Visible",
      props2d.subtitleVisible, v => {
        props2d.subtitleVisible = v;
        props.subtitleVisible = v; applyTitle(); }));
    nLeft.appendChild(fieldRow("", "text", props.subtitle,
      {}, inp => { props.subtitle = inp.value;
                   applyTitle(); }).row);
    nLeft.appendChild(check("ColorTable Visible",
      props2d.colorTableVisible,
      v => { props2d.colorTableVisible = v; }));
    nLeft.appendChild(numRow("ColorTable Width",
      props2d.colorTableWidth, v => {
        props2d.colorTableWidth =
          Math.max(20, Math.min(300, Math.floor(v))); }));
    nLeft.appendChild(numRow("ColorTable Color Number",
      props2d.colorTableNumber, v => {
        props2d.colorTableNumber =
          Math.max(2, Math.min(256, Math.floor(v))); }));
    nRight.appendChild(numRow("Width", props.imageWidth,
      v => { props.imageWidth =
               Math.max(16, Math.min(4096, Math.floor(v))); }));
    nRight.appendChild(btnRow("Copy", () => {
      try {
        const cv = renderSnapshotCanvas(2);
        if (cv && navigator.clipboard
            && window.ClipboardItem)
          cv.toBlob(blob => {
            if (blob)
              navigator.clipboard.write(
                [new ClipboardItem({ "image/png": blob })]);
          });
      } catch (err) {}
    }));
    nRight.appendChild(numRow("Height", props.imageHeight,
      v => { props.imageHeight =
               Math.max(16, Math.min(4096, Math.floor(v))); }));
    nRight.appendChild(btnRow("Print", () => {}, true));
    nRight.appendChild(radioRow("ag2dImageKind",
      ["Bitmap File", "Meta File"],
      props.copyFileKind === "Metafile"
        ? "Meta File" : "Bitmap File",
      v => { props.copyFileKind =
               v === "Meta File" ? "Metafile" : "Bitmapfile"; }));
    nRight.appendChild(selRow("Bitmap File Resolution",
      ["72", "150", "300", "600"],
      String(props.bitmapDpi || 300),
      v => { props.bitmapDpi = parseInt(v, 10) || 300; }));
    nRight.appendChild(btnRow("Save", () => {
      try {
        const cv = renderSnapshotCanvas(2);
        if (!cv) return;
        const a = document.createElement("a");
        a.href = cv.toDataURL("image/png");
        a.download = (data2d.name || "NVHLab graph")
          + ".png";
        a.click();
      } catch (err) {}
    }));

    // Color page.
    const colLeft = col(pages.Color);
    const colRight = col(pages.Color);
    const colorField = (parent, label, get, set) =>
      parent.appendChild(colorBtn(label, get, set));
    colorField(colLeft, "Control Back Color",
      () => props2d.controlBack,
      v => { props2d.controlBack = v; });
    colorField(colLeft, "Graph Back Color",
      () => props2d.backColor,
      v => { props2d.backColor = v; });
    colorField(colLeft, "Graph Fill Color",
      () => seriesStyle2d(marked()).fillColor,
      v => { seriesStyle2d(marked()).fillColor = v; });
    colorField(colLeft, "Graph Line Color",
      () => seriesStyle2d(marked()).color,
      v => { seriesStyle2d(marked()).color = v; });
    colorField(colLeft, "X - Cursor Color",
      () => props2d.xCursorColor,
      v => { props2d.xCursorColor = v; });
    colorField(colLeft, "Y - Cursor Color",
      () => props2d.yCursorColor,
      v => { props2d.yCursorColor = v; });
    colorField(colRight, "X - Grid Color",
      () => props2d.xGridColor,
      v => { props2d.xGridColor = v;
             props2d.gridColor = v; });
    colorField(colRight, "Y - Grid Color",
      () => props2d.yGridColor,
      v => { props2d.yGridColor = v; });
    colorField(colRight, "XAxis Font Color",
      () => props2d.xFontColor,
      v => { props2d.xFontColor = v; });
    colorField(colRight, "YAxis Font Color",
      () => props2d.yFontColor,
      v => { props2d.yFontColor = v; });
    colorField(colRight, "Title1 Font Color",
      () => props2d.titleFontColor, v => {
        props2d.titleFontColor = v;
        props.colors.titleFont = v; applyTitle(); });
    colorField(colRight, "Title Font Color",
      () => props2d.subtitleFontColor, v => {
        props2d.subtitleFontColor = v;
        props.colors.title1Font = v; applyTitle(); });
    for (const k in pages) panel2dEl.appendChild(pages[k]);
    const foot = el("div", "ag3d-foot");
    const okBtn = el("button", null, "OK");
    const cancelBtn = el("button", null, "Cancel");
    const applyBtn = el("button", null, "Apply");
    for (const b of [okBtn, cancelBtn, applyBtn])
      b.type = "button";
    const close = () => {
      panel2dEl.style.display = "none"; };
    const commit = () => {
      // Re-read every field first (see readers above),
      // then snapshot for Cancel, save, and redraw now
      // instead of waiting for the next animation frame.
      for (const read of readers) {
        try { read(); } catch (err) {}
      }
      props2d = sanitizeProps2d(props2d);
      applyTitle();
      sheet2dState.view = Object.assign({}, view2d);
      sheet2dState.props =
        JSON.parse(JSON.stringify(props2d));
      sheet2dState.title = props.title;
      sheet2dState.subtitle = props.subtitle;
      sheet2dState.hidden =
        data2d.series.map(s => !s.visible);
      save2dState();
      refresh();
      updateWordGraphPicture();
    };
    const cancel = () => {
      view2d = Object.assign({}, sheet2dState.view);
      props2d = sanitizeProps2d(JSON.parse(
        JSON.stringify(sheet2dState.props)));
      recompute2d();
      props.title = sheet2dState.title;
      props.subtitle = sheet2dState.subtitle;
      data2d.series.forEach((s, i) => {
        s.visible = !sheet2dState.hidden[i]; });
      applyTitle();
      refresh();
      close();
    };
    okBtn.addEventListener("click",
      () => { commit(); close(); });
    applyBtn.addEventListener("click", commit);
    cancelBtn.addEventListener("click", cancel);
    closeBtn.addEventListener("click", cancel);
    panel2dEl.addEventListener("keydown", e => {
      if (e.key === "Escape") cancel();
    });
    // Immediate redraw after any live edit, even if the
    // animation loop is throttled in the task pane.
    panel2dEl.addEventListener("input", refresh);
    panel2dEl.addEventListener("change", refresh);
    foot.appendChild(okBtn);
    foot.appendChild(cancelBtn);
    foot.appendChild(applyBtn);
    panel2dEl.appendChild(foot);
    document.body.appendChild(panel2dEl);
    showPage(sheet2dState.page || "Function");
  }

  // ---- Persistence ------------------------------------------
  // Property-sheet changes committed with Apply/OK survive
  // the next run/refresh. Preferred store is the Office
  // document settings (travels with the document, works in
  // both the content and taskpane add-ins); localStorage is
  // the fallback outside Office or when saveAsync fails.
  // Cancel never saves. Plane bitmaps travel with the
  // settings as downscaled data URLs (see encodePlaneImage)
  // and are restored into planeTex on load, so a saved and
  // reopened document shows the texture again.
  const SETTINGS_KEY = "activegl3d.props.v1";
  const PLANE_IMAGE_MAX_CHARS = 262144; // ~192 KB binary
  const PLANE_IMAGE_MAX_DIM = 1024;
  // Encode a loaded bitmap small enough for document
  // settings: cap the long side, prefer PNG when it fits
  // (keeps alpha), otherwise JPEG on white with falling
  // quality, shrinking further until it fits the budget.
  function encodePlaneImage(img) {
    try {
      if (typeof document === "undefined" || !img
          || !(img.naturalWidth > 0)
          || !(img.naturalHeight > 0)) return null;
      let dim = PLANE_IMAGE_MAX_DIM;
      while (dim >= 256) {
        const scale = Math.min(1, dim / Math.max(
          img.naturalWidth, img.naturalHeight));
        const cv = document.createElement("canvas");
        cv.width = Math.max(1, Math.round(img.naturalWidth * scale));
        cv.height = Math.max(1, Math.round(img.naturalHeight * scale));
        const ctx = cv.getContext("2d");
        if (!ctx) return null;
        ctx.drawImage(img, 0, 0, cv.width, cv.height);
        const png = cv.toDataURL("image/png");
        if (png.length <= PLANE_IMAGE_MAX_CHARS) return png;
        // JPEG has no alpha: composite on white first.
        const flat = document.createElement("canvas");
        flat.width = cv.width; flat.height = cv.height;
        const fctx = flat.getContext("2d");
        if (!fctx) return null;
        fctx.fillStyle = "#ffffff";
        fctx.fillRect(0, 0, flat.width, flat.height);
        fctx.drawImage(cv, 0, 0);
        for (const q of [0.85, 0.75, 0.65, 0.55]) {
          const jpg = flat.toDataURL("image/jpeg", q);
          if (jpg.length <= PLANE_IMAGE_MAX_CHARS) return jpg;
        }
        dim = Math.round(dim * 0.75);
      }
    } catch (err) { /* encoding unavailable */ }
    return null;
  }
  function restorePlaneImages(images) {
    if (!images || typeof images !== "object") return 0;
    let count = 0;
    for (const name in images) {
      const rec = images[name];
      const data = rec && typeof rec === "object" ? rec.data : rec;
      if (!props.planes[name] || typeof data !== "string"
          || data.indexOf("data:image/") !== 0
          || data.length > PLANE_IMAGE_MAX_CHARS * 2) continue;
      if (planeTex[name] && planeTex[name].dataUrl === data) {
        count++;
        continue;
      }
      if (typeof Image === "undefined") continue;
      const img = new Image();
      img.onload = () => {
        planeTex[name] = { img: img, glTex: null, dirty: true,
                           dataUrl: data };
      };
      img.onerror = () => { /* keep the plane without image */ };
      img.src = data;
      count++;
    }
    return count;
  }
  function inOffice() {
    try {
      return !!(typeof window !== "undefined" && window.Office
        && Office.context && Office.context.document);
    } catch (err) { return false; }
  }
  function officeSettings() {
    try {
      if (typeof window !== "undefined" && window.Office
          && Office.context && Office.context.document
          && Office.context.document.settings) {
        const st = Office.context.document.settings;
        if (typeof st.get === "function"
            && typeof st.set === "function"
            && typeof st.saveAsync === "function") return st;
      }
    } catch (err) { /* fall through to localStorage */ }
    return null;
  }
  function serializeState() {
    const planeImages = {};
    for (const name in planeTex) {
      const entry = planeTex[name];
      if (entry && entry.dataUrl)
        planeImages[name] = {
          name: props.planes[name]
            ? props.planes[name].textureName : "",
          data: entry.dataUrl
        };
    }
    return JSON.stringify({
      version: 17,
      props: JSON.parse(JSON.stringify(props)),
      planeImages: planeImages,
      functionMode: functionMode,
      azimuth: azimuth, elevation: elevation, zoom: zoom,
      panX: panX, panY: panY,
      prevView: sheetState.prevView
    });
  }
  function mergeProps(dst, src) {
    for (const k in src) {
      const v = src[k];
      if (v && typeof v === "object" && !Array.isArray(v)
          && dst[k] && typeof dst[k] === "object"
          && !Array.isArray(dst[k]))
        mergeProps(dst[k], v);
      else if (v !== undefined)
        dst[k] = JSON.parse(JSON.stringify(v));
    }
  }
  function applySavedState(data) {
    if (!data || typeof data !== "object" || !data.props)
      return false;
    mergeProps(props, data.props);
    // Migrate pre-v10 graph type variants to the unified
    // types plus Color mode (DLL v13 saved-settings rule).
    migrateGraphType(props);
    if (COLOR_MAP_NAMES.indexOf(props.colorMap) < 0)
      props.colorMap = "Default";
    if (Array.isArray(props.graphItems))
      props.graphItems.forEach(migrateGraphType);
    const activeItem = props.graphItems
      && props.graphItems[props.activeGraph];
    if (activeItem) {
      props.graphType = activeItem.graphType;
      props.colorMode = activeItem.colorMode;
    }
    yCanon.valid = false;
    plainSurfaceActive = false;
    // Canonicalize scale names saved by older versions
    // ("dB"/"Db"/numeric) so the checked radio, conversion
    // and tick generation all see the same value.
    for (const ax of [props.xAxis, props.yAxis, props.zAxis]) {
      if (!ax) continue;
      const v = String(ax.scale || "").toLowerCase();
      ax.scale = v === "db" ? "DB"
        : v === "logarithmic" || v === "log" ? "Logarithmic"
        : v === "cpb" ? "CPB" : "Linear";
    }
    if (typeof data.functionMode === "boolean")
      functionMode = data.functionMode;
    if (functionMode) {
      // Re-convert/re-level once so restored Function data
      // matches the restored scale immediately.
      computeHeights(0);
      buildBuffer();
    }
    const num = (v, lo, hi, cur) =>
      (typeof v === "number" && isFinite(v))
        ? Math.max(lo, Math.min(hi, v)) : cur;
    azimuth = num(data.azimuth, -720, 720, azimuth);
    elevation = num(data.elevation, -90, 90, elevation);
    zoom = num(data.zoom, 0.3, 4, zoom);
    panX = num(data.panX, -2, 2, panX);
    panY = num(data.panY, -2, 2, panY);
    if (data.prevView && typeof data.prevView === "object")
      sheetState.prevView = {
        azimuth: num(data.prevView.azimuth, -720, 720, -10),
        elevation: num(data.prevView.elevation, -90, 90, 70),
        zoom: num(data.prevView.zoom, 0.3, 4, 1),
        panX: num(data.prevView.panX, -2, 2, 0),
        panY: num(data.prevView.panY, -2, 2, 0) };
    if (props.topViewMode) {
      // Saved with TopView on: show the fitted top view even
      // if an older version saved a rotated/zoomed camera.
      if (!sheetState.prevView)
        sheetState.prevView = { azimuth: azimuth,
          elevation: elevation, zoom: zoom,
          panX: panX, panY: panY };
      const ta = topViewAngles();
      azimuth = ta.azimuth; elevation = ta.elevation; zoom = 1;
      panX = 0; panY = 0;
    }
    restorePlaneImages(data.planeImages);
    // v13 migration: documents saved by v12 or earlier
    // with a plane photo had the plane forced translucent
    // and the surface opaque, so the photo barely showed.
    // Match the DLL screen: plane near-opaque, surface
    // blending on.
    if (!(data.version >= 13) && data.planeImages
        && Object.keys(data.planeImages).length) {
      for (const name in data.planeImages)
        if (props.planes[name]) props.planes[name].transparent = false;
      for (const gi of props.graphItems) gi.blending = true;
    }
    return true;
  }
  function parseSaved(raw) {
    if (!raw) return null;
    if (typeof raw === "object") return raw;
    try { return JSON.parse(raw); } catch (err) { return null; }
  }
  function loadSavedState() {
    const st = officeSettings();
    if (st) {
      let data = null;
      try { data = parseSaved(st.get(SETTINGS_KEY)); }
      catch (err) { data = null; }
      if (applySavedState(data)) return "office";
    }
    // Inside Office the document settings are the only
    // store: the webview localStorage is shared across
    // documents, so falling back to it resurrects the
    // previous document's graph (title, axes, demo mode)
    // in a fresh NVHLab workbook.
    if (inOffice()) return null;
    try {
      if (typeof localStorage !== "undefined"
          && applySavedState(parseSaved(
               localStorage.getItem(SETTINGS_KEY))))
        return "local";
    } catch (err) { /* storage unavailable */ }
    return null;
  }
  function saveToLocal(payload) {
    try {
      if (typeof localStorage !== "undefined")
        localStorage.setItem(SETTINGS_KEY, payload);
    } catch (err) { /* storage unavailable */ }
  }
  function saveState() {
    const payload = serializeState();
    const st = officeSettings();
    if (!st) {
      if (!inOffice()) saveToLocal(payload);
      return;
    }
    try {
      st.set(SETTINGS_KEY, payload);
      st.saveAsync(result => {
        const ok = !result || !window.Office
          || result.status === Office.AsyncResultStatus.Succeeded;
        if (!ok && !inOffice()) saveToLocal(payload);
      });
    } catch (err) {
      if (!inOffice()) saveToLocal(payload);
    }
  }

  // ---- Property sheet UI ------------------------------------
  let panelEl = null;
  function el(tag, cls, text) {
    const e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text != null) e.textContent = text;
    return e;
  }

  // ! help for the property panels: page descriptions plus
  // per-item descriptions matched by row-label substring
  // (first match wins, specific labels first). Korean text
  // is written as \u escapes to keep the source ASCII.
  const HELP_PAGES = {
    Function: "\uD568\uC218 \uBAA9\uB85D\uACFC \uC88C\uD45C\uACC4(Magnitude/Phase \uB4F1), \uC2A4\uD399\uD2B8\uB7FC \uB2E8\uC704, \uC74C\uD5A5\u00B7jw \uAC00\uC911, \uADF8\uB798\uD504 \uC885\uB958\uB97C \uC815\uD569\uB2C8\uB2E4. \uD56D\uBAA9\uC744 \uB204\uB974\uBA74 \uADF8 \uD56D\uBAA9 \uC124\uBA85\uC774 \uC5EC\uAE30\uC5D0 \uD45C\uC2DC\uB429\uB2C8\uB2E4.",
    General: "\uCC28\uD2B8 \uC81C\uBAA9\u00B7\uBD80\uC81C\uBAA9, \uCE7C\uB77C\uD14C\uC774\uBE14, \uC774\uBBF8\uC9C0 \uD06C\uAE30\uC640 \uBCF5\uC0AC\u00B7\uC778\uC1C4\u00B7\uC800\uC7A5 \uB4F1 \uC804\uCCB4 \uD45C\uC2DC\uB97C \uC815\uD569\uB2C8\uB2E4.",
    XAxis: "X\uCD95\uC758 \uCD5C\uB300\u00B7\uCD5C\uC18C\uAC12, \uC2A4\uCF00\uC77C(Linear/Logarithmic/CPB), \uC22B\uC790 \uD615\uC2DD\uACFC \uB2E8\uC704 \uD45C\uC2DC\uB97C \uC815\uD569\uB2C8\uB2E4. AutoScale\uC740 \uB370\uC774\uD130\uC5D0 \uB9DE\uCDB0 \uBC94\uC704\uB97C \uB2E4\uC2DC \uC7A1\uC2B5\uB2C8\uB2E4.",
    YAxis: "Y\uCD95\uC758 \uCD5C\uB300\uAC12\uACFC \uBC94\uC704(Range), dB \uAE30\uC900\uAC12(DBReference), \uC2A4\uCF00\uC77C(Linear/Logarithmic/DB)\uACFC \uC22B\uC790 \uD615\uC2DD\uC744 \uC815\uD569\uB2C8\uB2E4.",
    ZAxis: "Z\uCD95\uC758 \uCD5C\uB300\u00B7\uCD5C\uC18C\uAC12, \uC2A4\uCF00\uC77C(Linear/Logarithmic/CPB), \uC22B\uC790 \uD615\uC2DD\uACFC \uB2E8\uC704 \uD45C\uC2DC\uB97C \uC815\uD569\uB2C8\uB2E4. AutoScale\uC740 \uB370\uC774\uD130\uC5D0 \uB9DE\uCDB0 \uBC94\uC704\uB97C \uB2E4\uC2DC \uC7A1\uC2B5\uB2C8\uB2E4.",
    Graph3D: "\uADF8\uB798\uD504 \uD56D\uBAA9\uC744 \uCD94\uAC00\u00B7\uC0AD\uC81C\uD558\uACE0 \uC120\uD0DD\uD55C \uD56D\uBAA9\uC758 \uC885\uB958, \uC0C9\uC0C1, \uC870\uBA85(Light), \uD22C\uBA85\uB3C4(Alpha)\uC640 \uC74C\uC601 \uBC29\uC2DD\uC744 \uC815\uD569\uB2C8\uB2E4.",
    Graph2D: "\uADF8\uB798\uD504 \uC601\uC5ED \uBC30\uACBD, \uC120\u00B7\uCC44\uC6B0\uAE30 \uC885\uB958\uC640 \uAD75\uAE30, \uBC94\uB840, X/Y \uACA9\uC790\uC120(Grid)\uC744 \uC815\uD569\uB2C8\uB2E4.",
    Plane: "\uC55E\u00B7\uB4A4\u00B7\uC88C\u00B7\uC6B0\u00B7\uC0C1\u00B7\uD558 \uD3C9\uBA74 \uC911 \uC120\uD0DD\uD55C \uD3C9\uBA74\uC758 \uD22C\uBA85\uB3C4, \uD14D\uC2A4\uCC98 \uADF8\uB9BC, \uB4A4\uC9D1\uAE30\u00B7\uD68C\uC804\uACFC \uACA9\uC790\uC120(Gridline)\uC744 \uC815\uD569\uB2C8\uB2E4.",
    Cursor: "\uCEE4\uC11C\uC758 \uD45C\uC2DC\uC640 \uC120 \uC885\uB958, \uCEE4\uC11C \uC815\uBCF4\uCC3D\uC5D0 \uBCF4\uC5EC \uC904 \uAC12(\uC778\uB371\uC2A4\u00B7\uAC12\u00B7\uCD5C\uB300\u00B7\uCD5C\uC18C \uB4F1)\uC744 \uC815\uD569\uB2C8\uB2E4.",
    Color: "\uBC30\uACBD\u00B7\uC120\u00B7\uCEE4\uC11C\u00B7\uAE00\uC790 \uC0C9\uC0C1\uC744 \uC815\uD569\uB2C8\uB2E4. \uC0C9\uC0C1 \uBC84\uD2BC\uC744 \uB204\uB974\uBA74 \uC0C9\uC0C1 \uC120\uD0DD\uCC3D\uC774 \uC5F4\uB9AC\uACE0, Color Map\uC740 \uD45C\uBA74 \uC0C9\uC0C1 \uB2E8\uACC4\uB97C \uC815\uD569\uB2C8\uB2E4.",
  };
  const HELP_ITEMS = [
    ["Color Map", "\uD45C\uBA74 \uC0C9\uC0C1 \uB2E8\uACC4\uC758 \uC0C9\uC0C1\uD45C(Default/Jet/Turbo \uB4F1)\uB97C \uACE0\uB985\uB2C8\uB2E4."],
    ["CursorInfo Width", "\uCEE4\uC11C \uC815\uBCF4\uCC3D\uC758 \uB108\uBE44\uB97C \uD53D\uC140 \uB2E8\uC704\uB85C \uC815\uD569\uB2C8\uB2E4."],
    ["Graph Information", "\uCEE4\uC11C \uC815\uBCF4\uC640 \uD568\uAED8 \uBCF4\uC5EC \uC904 \uADF8\uB798\uD504 \uC124\uBA85 \uBB38\uAD6C\uC785\uB2C8\uB2E4."],
    ["Show Cursor Info", "\uCEE4\uC11C\uB97C \uC6C0\uC9C1\uC77C \uB54C \uCEE4\uC11C \uC815\uBCF4\uCC3D\uC744 \uC790\uB3D9\uC73C\uB85C \uBCF4\uC5EC \uC90D\uB2C8\uB2E4."],
    ["View Graph Infomation", "\uCEE4\uC11C \uC815\uBCF4\uCC3D\uC5D0 \uADF8\uB798\uD504 \uC815\uBCF4\uB97C \uD568\uAED8 \uD45C\uC2DC\uD569\uB2C8\uB2E4."],
    ["View Graph Information", "\uCEE4\uC11C \uC815\uBCF4\uCC3D\uC5D0 \uADF8\uB798\uD504 \uC815\uBCF4\uB97C \uD568\uAED8 \uD45C\uC2DC\uD569\uB2C8\uB2E4."],
    ["ViewAllData", "\uBAA8\uB4E0 \uC2DC\uB9AC\uC988\uC758 \uCEE4\uC11C \uAC12\uC744 \uD55C\uAEBC\uBC88\uC5D0 \uD45C\uC2DC\uD569\uB2C8\uB2E4."],
    ["Cursor Indices", "\uCEE4\uC11C \uC704\uCE58\uC758 \uB370\uC774\uD130 \uC778\uB371\uC2A4\uB97C \uD45C\uC2DC\uD569\uB2C8\uB2E4."],
    ["Cursor Values", "\uCEE4\uC11C \uC704\uCE58\uC758 \uB370\uC774\uD130 \uAC12\uC744 \uD45C\uC2DC\uD569\uB2C8\uB2E4."],
    ["DeltaMaximumValue", "\uCEE4\uC11C \uAD6C\uAC04\uC758 \uCD5C\uB300\uAC12 \uCC28\uC774\uB97C \uD45C\uC2DC\uD569\uB2C8\uB2E4."],
    ["DeltaMinimumValue", "\uCEE4\uC11C \uAD6C\uAC04\uC758 \uCD5C\uC18C\uAC12 \uCC28\uC774\uB97C \uD45C\uC2DC\uD569\uB2C8\uB2E4."],
    ["ReverberationTime", "\uC794\uD5A5\uC2DC\uAC04(RT) \uAC12\uC744 \uCEE4\uC11C \uC815\uBCF4\uC5D0 \uD45C\uC2DC\uD569\uB2C8\uB2E4."],
    ["Maximum Value", "\uB370\uC774\uD130 \uCD5C\uB300\uAC12\uC744 \uCEE4\uC11C \uC815\uBCF4\uC5D0 \uD45C\uC2DC\uD569\uB2C8\uB2E4."],
    ["MinimumValue", "\uB370\uC774\uD130 \uCD5C\uC18C\uAC12\uC744 \uCEE4\uC11C \uC815\uBCF4\uC5D0 \uD45C\uC2DC\uD569\uB2C8\uB2E4."],
    ["Cursor Active Mode", "\uCEE4\uC11C \uB3D9\uC791 \uBC29\uC2DD(Main/Delta/Harmonic)\uC744 \uACE0\uB985\uB2C8\uB2E4."],
    ["CursorMode", "\uCEE4\uC11C \uBC29\uC2DD(Main/Delta/Harmonic)\uC744 \uACE0\uB985\uB2C8\uB2E4."],
    ["AutoScale (InputRange)", "\uC785\uB825 \uBC94\uC704(InputRange)\uC5D0 \uB9DE\uCDB0 Y\uCD95 \uBC94\uC704\uB97C \uC7A1\uC2B5\uB2C8\uB2E4."],
    ["AutoScale (Max)", "\uB370\uC774\uD130 \uCD5C\uB300\uAC12\uC5D0 \uB9DE\uCDB0 Y\uCD95 \uCD5C\uB300\uAC12\uC744 \uC7A1\uACE0 \uBC94\uC704\uB294 \uC720\uC9C0\uD569\uB2C8\uB2E4."],
    ["AutoScale", "\uB370\uC774\uD130\uC5D0 \uB9DE\uCDB0 \uCD95 \uBC94\uC704\uB97C \uC790\uB3D9\uC73C\uB85C \uB2E4\uC2DC \uC7A1\uC2B5\uB2C8\uB2E4."],
    ["DBReference", "dB \uBCC0\uD658\uC758 \uAE30\uC900\uAC12\uC785\uB2C8\uB2E4. \uC74C\uC555\uC740 \uBCF4\uD1B5 20uPa(0.00002Pa)\uB97C \uC501\uB2C8\uB2E4."],
    ["DbReference", "dB \uBCC0\uD658\uC758 \uAE30\uC900\uAC12\uC785\uB2C8\uB2E4. \uC74C\uC555\uC740 \uBCF4\uD1B5 20uPa(0.00002Pa)\uB97C \uC501\uB2C8\uB2E4."],
    ["Range", "\uCD95 \uD45C\uC2DC \uBC94\uC704\uC785\uB2C8\uB2E4. DB\uC5D0\uC11C\uB294 dB \uD3ED, Logarithmic\uC5D0\uC11C\uB294 decade \uC218\uC785\uB2C8\uB2E4."],
    ["Maximum", "\uCD95\uC5D0 \uD45C\uC2DC\uD560 \uCD5C\uB300\uAC12\uC785\uB2C8\uB2E4."],
    ["Minimum", "\uCD95\uC5D0 \uD45C\uC2DC\uD560 \uCD5C\uC18C\uAC12\uC785\uB2C8\uB2E4."],
    ["Number Format", "\uCD95 \uC22B\uC790 \uD45C\uAE30 \uBC29\uC2DD(Engineering/Fixed/Scientific)\uC744 \uACE0\uB985\uB2C8\uB2E4."],
    ["Precision", "\uCD95 \uC22B\uC790\uC758 \uC720\uD6A8 \uC790\uB9BF\uC218\uB97C \uACE0\uB985\uB2C8\uB2E4."],
    ["Selection", "\uCD95 \uAC12\uC744 \uACF5\uCE6D\uAC12(Nominal)\uACFC \uC2E4\uC81C\uAC12(Actual) \uC911 \uBB34\uC5C7\uC73C\uB85C \uD45C\uC2DC\uD560\uC9C0 \uACE0\uB985\uB2C8\uB2E4."],
    ["Linear", "\uCD95 \uC2A4\uCF00\uC77C\uC785\uB2C8\uB2E4. Linear\uB294 \uC120\uD615, Logarithmic\uC740 \uB85C\uADF8, DB\uB294 dB, CPB\uB294 \uC625\uD0C0\uBE0C \uBC34\uB4DC \uD45C\uC2DC\uC785\uB2C8\uB2E4."],
    ["Scale", "\uCD95 \uC2A4\uCF00\uC77C\uC785\uB2C8\uB2E4. Linear\uB294 \uC120\uD615, Logarithmic\uC740 \uB85C\uADF8, DB\uB294 dB, CPB\uB294 \uC625\uD0C0\uBE0C \uBC34\uB4DC \uD45C\uC2DC\uC785\uB2C8\uB2E4."],
    ["Coordinate", "\uBCF5\uC18C \uB370\uC774\uD130 \uD45C\uC2DC \uC88C\uD45C(Magnitude/Phase/Real/Imaginary/Nyquist)\uB97C \uACE0\uB985\uB2C8\uB2E4."],
    ["Spectral Unit", "\uC2A4\uD399\uD2B8\uB7FC \uB2E8\uC704(PWR/RMS/PSD/RSD/ESD)\uB97C \uACE0\uB985\uB2C8\uB2E4."],
    ["Acoustic Weighting", "\uC74C\uD5A5 \uAC00\uC911(A/B/C/D \uB4F1)\uC744 \uC801\uC6A9\uD569\uB2C8\uB2E4."],
    ["jw Weighting", "jw \uAC00\uC911\uC73C\uB85C \uBCC0\uC704\u00B7\uC18D\uB3C4\u00B7\uAC00\uC18D\uB3C4 \uC0AC\uC774\uB97C \uBCC0\uD658\uD569\uB2C8\uB2E4."],
    ["Graph Type", "\uADF8\uB798\uD504 \uD45C\uC2DC \uC885\uB958\uB97C \uACE0\uB985\uB2C8\uB2E4."],
    ["GraphType", "\uC120\uD0DD\uD55C \uADF8\uB798\uD504 \uD56D\uBAA9\uC758 \uD45C\uC2DC \uC885\uB958\uB97C \uACE0\uB985\uB2C8\uB2E4."],
    ["CompareMode", "\uBE44\uAD50\uC6A9 \uADF8\uB798\uD504\uB97C \uACB9\uCCD0 \uD45C\uC2DC\uD569\uB2C8\uB2E4."],
    ["Graph List", "\uADF8\uB798\uD504 \uD56D\uBAA9\uC744 \uACE0\uB985\uB2C8\uB2E4. \uCCB4\uD06C\uB97C \uB204\uB974\uBA74 \uD45C\uC2DC \uC5EC\uBD80\uAC00 \uBC14\uB00C\uB2C8\uB2E4."],
    ["Plane List", "\uC124\uC815\uD560 \uD3C9\uBA74\uC744 \uACE0\uB985\uB2C8\uB2E4. \uCCB4\uD06C\uB97C \uB204\uB974\uBA74 \uD45C\uC2DC \uC5EC\uBD80\uAC00 \uBC14\uB00C\uB2C8\uB2E4."],
    ["Function List", "\uD45C\uC2DC\uD560 \uD568\uC218\uB97C \uACE0\uB985\uB2C8\uB2E4. \uCCB4\uD06C\uB97C \uB204\uB974\uBA74 \uD45C\uC2DC \uC5EC\uBD80\uAC00 \uBC14\uB01D\uB2C8\uB2E4."],
    ["ChartTitle Visible", "\uCC28\uD2B8 \uC81C\uBAA9\uC744 \uD45C\uC2DC\uD558\uAC70\uB098 \uC228\uAE41\uB2C8\uB2E4."],
    ["ChartSubTitle Visible", "\uCC28\uD2B8 \uBD80\uC81C\uBAA9\uC744 \uD45C\uC2DC\uD558\uAC70\uB098 \uC228\uAE41\uB2C8\uB2E4."],
    ["ChartSubTitle", "\uCC28\uD2B8 \uBD80\uC81C\uBAA9 \uBB38\uAD6C\uC785\uB2C8\uB2E4."],
    ["ChartTitle", "\uCC28\uD2B8 \uC81C\uBAA9 \uBB38\uAD6C\uC785\uB2C8\uB2E4."],
    ["Axis Info Font Size", "\uCD95 \uC815\uBCF4 \uAE00\uC790 \uD06C\uAE30\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["Title Font Size", "\uCC28\uD2B8 \uC81C\uBAA9 \uAE00\uC790 \uD06C\uAE30\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["SubTitle Font Size", "\uCC28\uD2B8 \uBD80\uC81C\uBAA9 \uAE00\uC790 \uD06C\uAE30\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["ColorTable Color Number", "\uC0C9\uC0C1 \uB2E8\uACC4 \uAC1C\uC218\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["ColorTable Width", "\uCE7C\uB77C\uD14C\uC774\uBE14 \uB108\uBE44\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["ColorTable Visible", "\uC0C9\uC0C1 \uB2E8\uACC4 \uD45C(\uCE7C\uB77C\uD14C\uC774\uBE14)\uB97C \uD45C\uC2DC\uD558\uAC70\uB098 \uC228\uAE41\uB2C8\uB2E4."],
    ["Colortable Visible", "\uC0C9\uC0C1 \uB2E8\uACC4 \uD45C(\uCE7C\uB77C\uD14C\uC774\uBE14)\uB97C \uD45C\uC2DC\uD558\uAC70\uB098 \uC228\uAE41\uB2C8\uB2E4."],
    ["Color Number", "\uC0C9\uC0C1 \uB2E8\uACC4 \uAC1C\uC218\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["Object Height", "3D \uADF8\uB798\uD504 \uBB3C\uCCB4\uC758 \uB192\uC774 \uBE44\uC728\uC744 \uC815\uD569\uB2C8\uB2E4."],
    ["Image Size", "\uBCF5\uC0AC\u00B7\uC800\uC7A5\uD560 \uC774\uBBF8\uC9C0 \uD06C\uAE30\uC640 \uD615\uC2DD\uC744 \uC815\uD569\uB2C8\uB2E4."],
    ["Bitmap File Resolution", "\uBE44\uD2B8\uB9F5 \uC800\uC7A5 \uD574\uC0C1\uB3C4(DPI)\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["Bitmap", "\uC800\uC7A5 \uD30C\uC77C \uD615\uC2DD(Bitmap/Meta)\uC744 \uACE0\uB985\uB2C8\uB2E4."],
    ["Copy", "\uADF8\uB798\uD504 \uC774\uBBF8\uC9C0\uB97C \uD074\uB9BD\uBCF4\uB4DC\uB85C \uBCF5\uC0AC\uD569\uB2C8\uB2E4."],
    ["Print", "\uADF8\uB798\uD504\uB97C \uC778\uC1C4\uD569\uB2C8\uB2E4."],
    ["Save", "\uADF8\uB798\uD504\uB97C \uC774\uBBF8\uC9C0 \uD30C\uC77C\uB85C \uC800\uC7A5\uD569\uB2C8\uB2E4."],
    ["Axis Arrow Visible", "\uCD95 \uBC29\uD5A5 \uD654\uC0B4\uD45C\uB97C \uD45C\uC2DC\uD558\uAC70\uB098 \uC228\uAE41\uB2C8\uB2E4."],
    ["Transform Mode", "\uB9C8\uC6B0\uC2A4 \uC870\uC791 \uBC29\uC2DD(\uD68C\uC804\u00B7\uC774\uB3D9\u00B7\uD655\uB300\u00B7\uD53C\uD0B9)\uC744 \uACE0\uB985\uB2C8\uB2E4."],
    ["Rotation", "\uB9C8\uC6B0\uC2A4 \uC870\uC791 \uBC29\uC2DD(\uD68C\uC804\u00B7\uC774\uB3D9\u00B7\uD655\uB300\u00B7\uD53C\uD0B9)\uC744 \uACE0\uB985\uB2C8\uB2E4."],
    ["Memory save mode", "\uBA54\uBAA8\uB9AC \uC808\uC57D \uBAA8\uB4DC\uB85C \uD45C\uC2DC\uD569\uB2C8\uB2E4."],
    ["AxisConvert", "\uCD95 \uBCC0\uD658 \uD45C\uC2DC\uB97C \uCF1C\uAC70\uB098 \uB055\uB2C8\uB2E4."],
    ["TopView Mode", "\uC704\uC5D0\uC11C \uB0B4\uB824\uB2E4\uBCF4\uB294 2D \uD615\uD0DC(TopView)\uB85C \uD45C\uC2DC\uD569\uB2C8\uB2E4."],
    ["Sync YAxis Scale", "\uC5EC\uB7EC \uADF8\uB798\uD504\uC758 Y\uCD95 \uC2A4\uCF00\uC77C\uC744 \uB9DE\uCDA5\uB2C8\uB2E4."],
    ["Sync Weighting", "\uC5EC\uB7EC \uADF8\uB798\uD504\uC758 \uAC00\uC911 \uC124\uC815\uC744 \uB9DE\uCDA5\uB2C8\uB2E4."],
    ["Sync Graph", "\uC5EC\uB7EC \uADF8\uB798\uD504\uC758 \uC124\uC815\uC744 \uB9DE\uCDA5\uB2C8\uB2E4."],
    ["Sync FillStyle", "\uC5EC\uB7EC \uADF8\uB798\uD504\uC758 \uCC44\uC6B0\uAE30 \uBC29\uC2DD\uC744 \uB9DE\uCDA5\uB2C8\uB2E4."],
    ["BackStyle", "\uADF8\uB798\uD504 \uC601\uC5ED \uBC30\uACBD\uC744 \uD22C\uBA85/\uB2E8\uC0C9 \uC911 \uACE0\uB985\uB2C8\uB2E4."],
    ["FillStyle", "\uADF8\uB798\uD504 \uC544\uB798 \uCC44\uC6B0\uAE30 \uBC29\uC2DD\uC744 \uACE0\uB985\uB2C8\uB2E4."],
    ["LineStyle", "\uC120 \uC885\uB958(\uC2E4\uC120\u00B7\uC810\uC120 \uB4F1)\uB97C \uACE0\uB985\uB2C8\uB2E4."],
    ["LineWidth", "\uC120 \uAD75\uAE30\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["Legend", "\uBC94\uB840\uB97C \uD45C\uC2DC\uD558\uAC70\uB098 \uC228\uAE41\uB2C8\uB2E4."],
    ["GraphArea", "\uADF8\uB798\uD504 \uC601\uC5ED \uD45C\uC2DC \uBC29\uC2DD\uC744 \uC815\uD569\uB2C8\uB2E4."],
    ["X - Grid", "X\uCD95 \uACA9\uC790\uC120\uC758 \uD45C\uC2DC\u00B7\uC885\uB958\u00B7\uAD75\uAE30\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["Y - Grid", "Y\uCD95 \uACA9\uC790\uC120\uC758 \uD45C\uC2DC\u00B7\uC885\uB958\u00B7\uAD75\uAE30\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["Gridline", "\uACA9\uC790\uC120 \uC885\uB958\u00B7\uAD75\uAE30\u00B7\uC0C9\uC0C1\uC744 \uC815\uD569\uB2C8\uB2E4."],
    ["Light Position", "\uC870\uBA85 \uC704\uCE58(X/Y/Z)\uB97C \uC785\uB825\uD569\uB2C8\uB2E4."],
    ["Light", "\uC870\uBA85 \uD6A8\uACFC\uB97C \uCF1C\uAC70\uB098 \uB055\uB2C8\uB2E4."],
    ["Blending", "\uD22C\uBA85\uB3C4 \uBE14\uB80C\uB529\uC744 \uCF1C\uAC70\uB098 \uB055\uB2C8\uB2E4."],
    ["Antialiasing", "\uAC00\uC7A5\uC790\uB9AC \uACC4\uB2E8 \uD604\uC0C1\uC744 \uC904\uC774\uB294 \uC548\uD2F0\uC5D0\uC77C\uB9AC\uC5B4\uC2F1\uC744 \uCF2D\uB2C8\uB2E4."],
    ["Phong", "Phong \uC74C\uC601\uC744 \uCF1C\uAC70\uB098 \uB055\uB2C8\uB2E4."],
    ["Color Shade", "\uC0C9\uC0C1 \uB2E8\uACC4 \uBC29\uC2DD\uC785\uB2C8\uB2E4. Flat\uC740 \uC774\uC0B0 \uBC34\uB4DC, Smooth\uB294 \uC5F0\uC18D \uADF8\uB77C\uB370\uC774\uC158\uC785\uB2C8\uB2E4."],
    ["Smooth", "\uC0C9\uC0C1 \uB2E8\uACC4 \uBC29\uC2DD\uC785\uB2C8\uB2E4. Flat\uC740 \uC774\uC0B0 \uBC34\uB4DC, Smooth\uB294 \uC5F0\uC18D \uADF8\uB77C\uB370\uC774\uC158\uC785\uB2C8\uB2E4."],
    ["Ambient", "\uC8FC\uBCC0\uAD11 \uC138\uAE30\uB97C \uC870\uC808\uD569\uB2C8\uB2E4."],
    ["Diffuse", "\uD655\uC0B0\uAD11 \uC138\uAE30\uB97C \uC870\uC808\uD569\uB2C8\uB2E4."],
    ["Alpha", "\uD22C\uBA85\uB3C4\uB97C \uC870\uC808\uD569\uB2C8\uB2E4. \uAC12\uC774 \uD074\uC218\uB85D \uBD88\uD22C\uBA85\uD569\uB2C8\uB2E4."],
    ["Transparent", "\uD22C\uBA85 \uD45C\uC2DC\uC640 \uADF8 \uC815\uB3C4\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["Texture", "\uD3C9\uBA74\uC5D0 \uD14D\uC2A4\uCC98 \uADF8\uB9BC\uC744 \uD45C\uC2DC\uD569\uB2C8\uB2E4."],
    ["Load Bitmap", "\uD3C9\uBA74\uC5D0 \uBD99\uC77C \uBE44\uD2B8\uB9F5 \uADF8\uB9BC\uC744 \uBD88\uB7EC\uC635\uB2C8\uB2E4."],
    ["Adjust Plane", "\uD3C9\uBA74 \uADF8\uB9BC\uC744 \uB4A4\uC9D1\uAC70\uB098 \uD68C\uC804\uD569\uB2C8\uB2E4."],
    ["Flip", "\uD3C9\uBA74 \uADF8\uB9BC\uC744 \uB4A4\uC9D1\uC2B5\uB2C8\uB2E4."],
    ["Rotate", "\uD3C9\uBA74 \uADF8\uB9BC\uC744 90\uB3C4 \uD68C\uC804\uD569\uB2C8\uB2E4."],
    ["AutoYZ", "Y/Z \uD3C9\uBA74 \uD06C\uAE30\uB97C \uC790\uB3D9\uC73C\uB85C \uB9DE\uCDA5\uB2C8\uB2E4."],
    ["Default", "\uC120\uD0DD\uD55C \uD3C9\uBA74 \uC124\uC815\uC744 \uAE30\uBCF8\uAC12\uC73C\uB85C \uB418\uB3CC\uB9BD\uB2C8\uB2E4."],
    ["Add Cursor", "\uCD94\uAC00 \uCEE4\uC11C\uC758 \uD45C\uC2DC\uC640 \uC120 \uC885\uB958\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["X - Cursor", "X \uCEE4\uC11C\uC758 \uD45C\uC2DC\uC640 \uC120 \uC885\uB958\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["Y - Cursor", "Y \uCEE4\uC11C\uC758 \uD45C\uC2DC\uC640 \uC120 \uC885\uB958\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["X Cursor", "X \uCEE4\uC11C\uC758 \uD45C\uC2DC\uC640 \uC120 \uC885\uB958\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["Z Cursor", "Z \uCEE4\uC11C\uC758 \uD45C\uC2DC\uC640 \uC120 \uC885\uB958\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["Cursor Info", "\uCEE4\uC11C \uC815\uBCF4\uCC3D\uC744 \uD45C\uC2DC\uD558\uAC70\uB098 \uC228\uAE41\uB2C8\uB2E4."],
    ["Cursor", "\uCEE4\uC11C \uD45C\uC2DC\uC640 \uC120 \uC885\uB958\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["Total", "\uC804\uCCB4 \uAC12(Total)\uC744 \uCEE4\uC11C \uC815\uBCF4\uC5D0 \uD45C\uC2DC\uD569\uB2C8\uB2E4."],
    ["Add", "\uADF8\uB798\uD504 \uD56D\uBAA9\uC744 \uD558\uB098 \uCD94\uAC00\uD569\uB2C8\uB2E4."],
    ["Delete", "\uC120\uD0DD\uD55C \uADF8\uB798\uD504 \uD56D\uBAA9\uC744 \uC0AD\uC81C\uD569\uB2C8\uB2E4."],
    ["Width", "\uB108\uBE44\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["Height", "\uB192\uC774\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["Unit", "\uCD95 \uB2E8\uC704 \uBB38\uAD6C\uC640 \uD45C\uC2DC \uC5EC\uBD80\uB97C \uC815\uD569\uB2C8\uB2E4."],
    ["Font Color", "\uAE00\uC790 \uC0C9\uC0C1\uC744 \uACE0\uB985\uB2C8\uB2E4. \uBC84\uD2BC\uC744 \uB204\uB974\uBA74 \uC0C9\uC0C1 \uC120\uD0DD\uCC3D\uC774 \uC5F4\uB9BD\uB2C8\uB2E4."],
    ["Color", "\uC0C9\uC0C1\uC744 \uACE0\uB985\uB2C8\uB2E4. \uBC84\uD2BC\uC744 \uB204\uB974\uBA74 \uC0C9\uC0C1 \uC120\uD0DD\uCC3D\uC774 \uC5F4\uB9BD\uB2C8\uB2E4."],
    ["Visible", "\uC774 \uD56D\uBAA9\uC744 \uD45C\uC2DC\uD558\uAC70\uB098 \uC228\uAE41\uB2C8\uB2E4."],
  ];
  // English help, used when the host page sets
  // window.ActiveGLHelpLanguage = "en" (the public web
  // demo). The Office add-in does not set it, so its
  // property help stays in Korean as before.
  const HELP_PAGES_EN = {
    Function: "Sets the function list and coordinate system (Magnitude/Phase etc.), spectral unit, acoustic and jw weighting, and graph type. Click an item to see its description here.",
    General: "Sets the chart title and subtitle, color table, image size, and copy / print / save options for the whole display.",
    XAxis: "Sets the X axis maximum and minimum, scale (Linear/Logarithmic/CPB), number format and unit display. AutoScale refits the range to the data.",
    YAxis: "Sets the Y axis maximum and range, the dB reference value (DBReference), scale (Linear/Logarithmic/DB) and number format.",
    ZAxis: "Sets the Z axis maximum and minimum, scale (Linear/Logarithmic/CPB), number format and unit display. AutoScale refits the range to the data.",
    Graph3D: "Adds or deletes graph items and sets the selected item type, color, lighting (Light), transparency (Alpha) and shading mode.",
    Graph2D: "Sets the graph area background, line and fill type and width, legend, and X/Y grid lines.",
    Plane: "Sets transparency, texture picture, flip/rotate and gridlines for the selected front/back/left/right/top/bottom plane.",
    Cursor: "Sets cursor display and line type, and the values shown in the cursor info pane (index, value, maximum, minimum etc.).",
    Color: "Sets background, line, cursor and text colors. Click a color button to open the color picker; Color Map sets the surface color steps.",
  };
  const HELP_ITEMS_EN = [
    ["Color Map", "Chooses the color table for the surface color steps (Default/Jet/Turbo etc.)."],
    ["CursorInfo Width", "Sets the cursor info pane width in pixels."],
    ["Graph Information", "Graph description text shown together with the cursor info."],
    ["Show Cursor Info", "Shows the cursor info pane automatically when the cursor moves."],
    ["View Graph Infomation", "Shows graph information in the cursor info pane."],
    ["View Graph Information", "Shows graph information in the cursor info pane."],
    ["ViewAllData", "Shows cursor values for all series at once."],
    ["Cursor Indices", "Shows the data index at the cursor position."],
    ["Cursor Values", "Shows the data value at the cursor position."],
    ["DeltaMaximumValue", "Shows the maximum-value difference over the cursor interval."],
    ["DeltaMinimumValue", "Shows the minimum-value difference over the cursor interval."],
    ["ReverberationTime", "Shows the reverberation time (RT) value in the cursor info."],
    ["Maximum Value", "Shows the data maximum in the cursor info."],
    ["MinimumValue", "Shows the data minimum in the cursor info."],
    ["Cursor Active Mode", "Chooses the cursor mode (Main/Delta/Harmonic)."],
    ["CursorMode", "Chooses the cursor mode (Main/Delta/Harmonic)."],
    ["AutoScale (InputRange)", "Fits the Y axis range to the input range (InputRange)."],
    ["AutoScale (Max)", "Fits the Y axis maximum to the data maximum and keeps the range."],
    ["AutoScale", "Refits the axis range to the data automatically."],
    ["DBReference", "Reference value for dB conversion. For sound pressure, 20 uPa (0.00002 Pa) is usual."],
    ["DbReference", "Reference value for dB conversion. For sound pressure, 20 uPa (0.00002 Pa) is usual."],
    ["Range", "Axis display range. In DB it is the dB span; in Logarithmic, the number of decades."],
    ["Maximum", "Maximum value shown on the axis."],
    ["Minimum", "Minimum value shown on the axis."],
    ["Number Format", "Chooses the axis number format (Engineering/Fixed/Scientific)."],
    ["Precision", "Chooses the number of significant digits for axis numbers."],
    ["Selection", "Chooses whether axis values are shown as nominal or actual values."],
    ["Linear", "Axis scale: Linear, Logarithmic, DB, or CPB octave-band display."],
    ["Scale", "Axis scale: Linear, Logarithmic, DB, or CPB octave-band display."],
    ["Coordinate", "Chooses the complex-data display coordinate (Magnitude/Phase/Real/Imaginary/Nyquist)."],
    ["Spectral Unit", "Chooses the spectral unit (PWR/RMS/PSD/RSD/ESD)."],
    ["Acoustic Weighting", "Applies acoustic weighting (A/B/C/D etc.)."],
    ["jw Weighting", "Converts between displacement, velocity and acceleration by jw weighting."],
    ["Graph Type", "Chooses the graph display type."],
    ["GraphType", "Chooses the display type of the selected graph item."],
    ["CompareMode", "Overlays comparison graphs."],
    ["Graph List", "Chooses a graph item. Click the check to show or hide it."],
    ["Plane List", "Chooses the plane to set. Click the check to show or hide it."],
    ["Function List", "Chooses the functions to display. Click the check to show or hide one."],
    ["ChartTitle Visible", "Shows or hides the chart title."],
    ["ChartSubTitle Visible", "Shows or hides the chart subtitle."],
    ["ChartSubTitle", "Chart subtitle text."],
    ["ChartTitle", "Chart title text."],
    ["Axis Info Font Size", "Sets the axis info font size."],
    ["Title Font Size", "Sets the chart title font size."],
    ["SubTitle Font Size", "Sets the chart subtitle font size."],
    ["ColorTable Color Number", "Sets the number of color steps."],
    ["ColorTable Width", "Sets the color table width."],
    ["ColorTable Visible", "Shows or hides the color step table (color table)."],
    ["Colortable Visible", "Shows or hides the color step table (color table)."],
    ["Color Number", "Sets the number of color steps."],
    ["Object Height", "Sets the height ratio of the 3D graph object."],
    ["Image Size", "Sets the size and format of copied/saved images."],
    ["Bitmap File Resolution", "Sets the bitmap save resolution (DPI)."],
    ["Bitmap", "Chooses the save file format (Bitmap/Meta)."],
    ["Copy", "Copies the graph image to the clipboard."],
    ["Print", "Prints the graph."],
    ["Save", "Saves the graph as an image file."],
    ["Axis Arrow Visible", "Shows or hides the axis direction arrows."],
    ["Transform Mode", "Chooses the mouse operation mode (rotate/move/zoom/pick)."],
    ["Rotation", "Chooses the mouse operation mode (rotate/move/zoom/pick)."],
    ["Memory save mode", "Displays in memory-saving mode."],
    ["AxisConvert", "Turns axis conversion display on or off."],
    ["TopView Mode", "Displays as a 2D-style top view (TopView)."],
    ["Sync YAxis Scale", "Matches the Y axis scale across graphs."],
    ["Sync Weighting", "Matches weighting settings across graphs."],
    ["Sync Graph", "Matches settings across graphs."],
    ["Sync FillStyle", "Matches the fill style across graphs."],
    ["BackStyle", "Chooses a transparent or solid graph area background."],
    ["FillStyle", "Chooses how the area under the graph is filled."],
    ["LineStyle", "Chooses the line type (solid, dashed etc.)."],
    ["LineWidth", "Sets the line width."],
    ["Legend", "Shows or hides the legend."],
    ["GraphArea", "Sets how the graph area is displayed."],
    ["X - Grid", "Sets X axis gridline display, type and width."],
    ["Y - Grid", "Sets Y axis gridline display, type and width."],
    ["Gridline", "Sets gridline type, width and color."],
    ["Light Position", "Enters the light position (X/Y/Z)."],
    ["Light", "Turns the lighting effect on or off."],
    ["Blending", "Turns transparency blending on or off."],
    ["Antialiasing", "Turns on antialiasing to reduce jagged edges."],
    ["Phong", "Turns Phong shading on or off."],
    ["Color Shade", "Color step mode: Flat is discrete bands, Smooth is a continuous gradient."],
    ["Smooth", "Color step mode: Flat is discrete bands, Smooth is a continuous gradient."],
    ["Ambient", "Adjusts the ambient light intensity."],
    ["Diffuse", "Adjusts the diffuse light intensity."],
    ["Alpha", "Adjusts transparency. Larger values are more opaque."],
    ["Transparent", "Sets transparent display and its degree."],
    ["Texture", "Shows a texture picture on the plane."],
    ["Load Bitmap", "Loads a bitmap picture to attach to the plane."],
    ["Adjust Plane", "Flips or rotates the plane picture."],
    ["Flip", "Flips the plane picture."],
    ["Rotate", "Rotates the plane picture by 90 degrees."],
    ["AutoYZ", "Fits the Y/Z plane size automatically."],
    ["Default", "Restores the selected plane settings to defaults."],
    ["Add Cursor", "Sets display and line type of the additional cursor."],
    ["X - Cursor", "Sets display and line type of the X cursor."],
    ["Y - Cursor", "Sets display and line type of the Y cursor."],
    ["X Cursor", "Sets display and line type of the X cursor."],
    ["Z Cursor", "Sets display and line type of the Z cursor."],
    ["Cursor Info", "Shows or hides the cursor info pane."],
    ["Cursor", "Sets cursor display and line type."],
    ["Total", "Shows the total value in the cursor info."],
    ["Add", "Adds one graph item."],
    ["Delete", "Deletes the selected graph item."],
    ["Width", "Sets the width."],
    ["Height", "Sets the height."],
    ["Unit", "Sets the axis unit text and whether it is shown."],
    ["Font Color", "Chooses the text color. Click the button to open the color picker."],
    ["Color", "Chooses a color. Click the button to open the color picker."],
    ["Visible", "Shows or hides this item."],
  ];
  function helpForLabel(label, page) {
    const en = typeof window !== "undefined"
      && window.ActiveGLHelpLanguage === "en";
    const items = en ? HELP_ITEMS_EN : HELP_ITEMS;
    const pages = en ? HELP_PAGES_EN : HELP_PAGES;
    if (label) {
      const low = label.toLowerCase();
      for (const [keyword, text] of items)
        if (low.indexOf(keyword.toLowerCase()) >= 0)
          return label + ": " + text;
    }
    return page + ": " + (pages[page] || "");
  }
  // Adds the round ! button to the panel header and the
  // help area under the tabs. Opening shows the current
  // page description; focus/click on a control switches
  // to that item's description (row label based).
  function attachHelp(panel, head, tabs, getPage) {
    const btn = el("button", "ag3d-helpbtn", "!");
    btn.type = "button";
    btn.title = "Help";
    btn.setAttribute("aria-expanded", "false");
    head.insertBefore(btn, head.lastChild);
    const box = el("div", "ag3d-help");
    tabs.after(box);
    let open = false;
    const showPage = () => {
      box.textContent = helpForLabel(null, getPage());
    };
    showPage();
    btn.addEventListener("click", () => {
      open = !open;
      box.classList.toggle("on", open);
      btn.setAttribute("aria-expanded", String(open));
      if (open) showPage();
    });
    const onEvent = e => {
      const t = e.target;
      if (!t || !t.closest) return;
      if (t.closest(".ag3d-helpbtn")
          || t.closest(".ag3d-foot")) return;
      if (t.closest(".ag3d-tabs")) { showPage(); return; }
      if (t.closest(".ag3d-head")) return;
      let label = "";
      const row = t.closest(".ag3d-row, .ag3d-btns");
      if (row) {
        const lab = row.querySelector("label");
        label = lab ? lab.textContent.trim() : "";
        if (!label) {
          const b = row.querySelector("button");
          if (b) label = b.textContent.trim();
        }
        if (!label && row.previousElementSibling)
          label = row.previousElementSibling
            .textContent.trim();
      }
      if (!label && t.closest(".ag3d-colorbtn"))
        label = t.closest(".ag3d-colorbtn")
          .textContent.trim();
      if (!label && t.closest(".ag3d-list"))
        label = getPage() === "Graph3D" ? "Graph List"
          : getPage() === "Plane" ? "Plane List"
          : "Function List";
      if (!label) {
        const group = t.closest(".ag3d-group");
        const legend = group
          ? group.querySelector("legend") : null;
        if (legend) label = legend.textContent.trim();
      }
      if (!label && t.title) label = t.title;
      if (!label && t.textContent)
        label = t.textContent.trim().slice(0, 64);
      // Title text field under its Visible check row.
      if ((t.type === "text" || t.type === "number")
          && / Visible$/.test(label))
        label = label.replace(/ Visible$/, "");
      box.textContent = helpForLabel(label, getPage());
    };
    panel.addEventListener("focusin", onEvent);
    panel.addEventListener("click", onEvent);
    return { pageChanged: () => { if (open) showPage(); } };
  }
  function selectRow(label, options, value, onChange) {
    const row = el("div", "ag3d-row");
    if (label) row.appendChild(el("label", null, label));
    const sel = el("select");
    for (const o of options) {
      const opt = el("option", null, o.label);
      opt.value = o.value;
      if (o.value === value) opt.selected = true;
      sel.appendChild(opt);
    }
    sel.addEventListener("change", () => onChange(sel.value));
    row.appendChild(sel);
    return row;
  }
  function inputRow(label, type, value, attrs, onChange) {
    const row = el("div", "ag3d-row");
    if (label) row.appendChild(el("label", null, label));
    const inp = el("input");
    inp.type = type; inp.value = value;
    for (const k in attrs) inp.setAttribute(k, attrs[k]);
    inp.addEventListener("input", () => onChange(inp));
    inp.addEventListener("change", () => onChange(inp));
    row.appendChild(inp);
    return row;
  }
  function applyTitle() {
    if (typeof document === "undefined") return;
    const t = document.getElementById("title");
    if (t) {
      t.textContent = props.title;
      t.style.display = props.titleVisible ? "" : "none";
      t.style.fontSize = (props.titleFontSize+4)+"px";
      t.style.color = props.colors.titleFont;
    }
    let s = document.getElementById("subtitle");
    if (!s && t) {
      s = el("div"); s.id = "subtitle";
      s.style.cssText = "padding:0 10px 4px;font-size:12px;color:#444;";
      t.after(s);
    }
    if (s) {
      s.textContent = props.subtitle;
      s.style.display = props.subtitleVisible ? "" : "none";
      s.style.fontSize = (props.subtitleFontSize+2)+"px";
      s.style.color = props.colors.title1Font;
    }
  }
  function applyColorTable() {
    let bar=document.getElementById("ag3dColorTable");
    if (!props.colorTableVisible) { if(bar) bar.style.display="none"; return; }
    if (!bar) {
      bar=el("div"); bar.id="ag3dColorTable";
      bar.style.cssText="position:fixed;top:60px;right:8px;z-index:15;height:60%;border:1px solid #999";
      document.body.appendChild(bar);
    }
    bar.style.display="block";
    bar.style.width=(props.colorTableWidth||70)+"px";
    const stops=[];
    for (let i=0;i<=20;i++) {
      const c=colorMapRgb(props.colorMap, i/20)
        .map(v=>Math.round(v*255));
      stops.push("rgb("+c.join(",")+") "+(i*5)+"%");
    }
    bar.style.background=
      "linear-gradient(to top,"+stops.join(",")+")";
  }
  function applyColors() {
    document.body.style.background=props.colors.controlBack;
    applyTitle();
  }
  function applyAntialiasing() {
    // DLL Antialiasing is MSAA on edges, never a blur.
    // The WebGL context is created with antialias:true
    // (the MSAA default framebuffer); a CSS blur here
    // smeared the whole graph, colors and photo alike.
    if (canvas) canvas.style.filter = "";
  }
  // Report snapshot, re-rendered at the Image Size
  // (imageWidth x imageHeight, default 640x480) times a
  // supersample factor. Before, the live canvas was
  // stretched into that box with drawImage, so a tall,
  // narrow Word task-pane graph was squashed vertically
  // (legend and all) in the inserted picture; and in 2D
  // mode it copied the WebGL canvas under the overlay,
  // not the 2D graph at all.
  // Re-read every field of the open 2D sheet so a value
  // whose input/change event never fired (unblurred
  // field, color picker) still reaches the snapshot.
  let sheet2dReaders = null;
  function flush2dSheetEdits() {
    if (!sheet2dReaders || !panel2dEl
        || panel2dEl.style.display !== "block") return;
    for (const read of sheet2dReaders) {
      try { read(); } catch (err) {}
    }
    if (props2d) props2d = sanitizeProps2d(props2d);
    applyTitle();
  }
  function renderSnapshotCanvas(scale, aspectOverride) {
    flush2dSheetEdits();
    const ss = isFinite(scale)
      ? Math.max(0.25, Math.min(4, +scale)) : 1;
    let iw = Math.max(16, Math.min(4096,
      Math.round(props.imageWidth || 640)));
    let ih = Math.max(16, Math.min(4096,
      Math.round(props.imageHeight || 480)));
    // Render at the document picture frame aspect when
    // replacing it, so forcing the PNG into that frame
    // cannot stretch the graph.
    if (isFinite(aspectOverride) && aspectOverride > 0) {
      const a = Math.max(0.25, Math.min(4, aspectOverride));
      iw = 960; ih = Math.max(16, Math.round(iw / a));
    }
    const out = document.createElement("canvas");
    out.width = Math.max(1, Math.round(iw * ss));
    out.height = Math.max(1, Math.round(ih * ss));
    const ctx = out.getContext("2d");
    ctx.fillStyle = (mode2d && props2d
                     && props2d.backColor)
      || props.colors.graphBack || "#ffffff";
    ctx.fillRect(0, 0, out.width, out.height);
    if (mode2d && data2d && view2d) {
      ctx.setTransform(out.width / iw, 0, 0,
                       out.height / ih, 0, 0);
      draw2d(ctx, iw, ih);
      return out;
    }
    if (canvas && gl && canvas.clientWidth > 0
        && canvas.clientHeight > 0) {
      // Temporarily size the WebGL canvas to the report
      // aspect and draw one frame there, then restore.
      // Synchronous, so nothing paints at the wrong size;
      // the ResizeObserver also re-syncs the backing
      // store afterwards.
      const savedCss = canvas.style.cssText;
      const savedW = canvas.width, savedH = canvas.height;
      try {
        canvas.style.cssText = savedCss
          + ";width:" + iw + "px;height:" + ih
          + "px;flex:none;";
        canvas.width = out.width;
        canvas.height = out.height;
        drawFrame();
        ctx.drawImage(canvas, 0, 0, out.width, out.height);
        return out;
      } finally {
        canvas.style.cssText = savedCss;
        const dpr = Math.min(3,
          (typeof devicePixelRatio !== "undefined"
           && devicePixelRatio) || 1);
        canvas.width = canvas.clientWidth > 0
          ? Math.max(1, Math.round(canvas.clientWidth * dpr))
          : savedW;
        canvas.height = canvas.clientHeight > 0
          ? Math.max(1, Math.round(canvas.clientHeight * dpr))
          : savedH;
      }
    }
    // Fallback: fit the current canvas inside the box
    // without changing its aspect (letterbox).
    const src = (mode2d && overlay2d) ? overlay2d : canvas;
    if (src && src.width > 0 && src.height > 0) {
      const f = Math.min(out.width / src.width,
                         out.height / src.height);
      const dw = src.width * f, dh = src.height * f;
      ctx.drawImage(src, (out.width - dw) / 2,
                    (out.height - dh) / 2, dw, dh);
    }
    return out;
  }
  function snapshotCanvas(scale) {
    return renderSnapshotCanvas(scale || 1);
  }
  // Insert/replace a PNG pHYs chunk so Word inserts the
  // snapshot at its intended physical size. A canvas PNG
  // carries no DPI, so Word assumes 96 dpi and a 2x
  // (1280x960) snapshot arrived 13.3 inches wide and had
  // to be dragged back into the picture frame, distorting
  // it. At 192 dpi it arrives 6.67 x 5 inches, the 640x480
  // report size. Returns the input unchanged on any
  // problem.
  function pngWithDpi(base64, dpi) {
    try {
      if (typeof atob === "undefined"
          || typeof btoa === "undefined"
          || !isFinite(dpi) || dpi <= 0) return base64;
      const bin = atob(base64);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++)
        bytes[i] = bin.charCodeAt(i);
      const sig = [137, 80, 78, 71, 13, 10, 26, 10];
      if (bytes.length < 33
          || sig.some((b, i) => bytes[i] !== b))
        return base64;
      const ppm = Math.round(dpi / 0.0254);
      const data = new Uint8Array(9);
      const put32 = (arr, off, v) => {
        arr[off] = (v >>> 24) & 255;
        arr[off + 1] = (v >>> 16) & 255;
        arr[off + 2] = (v >>> 8) & 255;
        arr[off + 3] = v & 255;
      };
      put32(data, 0, ppm); put32(data, 4, ppm); data[8] = 1;
      const crcTable = pngWithDpi._crc
        || (pngWithDpi._crc = (() => {
          const t = new Int32Array(256);
          for (let n = 0; n < 256; n++) {
            let c = n;
            for (let k = 0; k < 8; k++)
              c = (c & 1) ? (0xedb88320 ^ (c >>> 1))
                          : (c >>> 1);
            t[n] = c;
          }
          return t;
        })());
      const crc32 = arr => {
        let c = 0xffffffff;
        for (let i = 0; i < arr.length; i++)
          c = crcTable[(c ^ arr[i]) & 255] ^ (c >>> 8);
        return (c ^ 0xffffffff) >>> 0;
      };
      const type = [112, 72, 89, 115]; // pHYs
      const chunk = new Uint8Array(21);
      put32(chunk, 0, 9);
      chunk.set(type, 4);
      chunk.set(data, 8);
      put32(chunk, 17, crc32(chunk.subarray(4, 17)));
      // Walk all chunks first: replace an existing pHYs
      // wherever it sits, else insert right after IHDR
      // (the first chunk, ending at 33).
      let out = null, off = 8, ihdrEnd = -1;
      while (off + 8 <= bytes.length) {
        const len = (bytes[off] << 24)
          | (bytes[off + 1] << 16)
          | (bytes[off + 2] << 8) | bytes[off + 3];
        const name = String.fromCharCode(
          bytes[off + 4], bytes[off + 5],
          bytes[off + 6], bytes[off + 7]);
        if (len < 0 || off + 12 + len > bytes.length) break;
        if (name === "pHYs" && len === 9) {
          out = new Uint8Array(bytes);
          out.set(chunk, off);
          break;
        }
        off += 12 + len;
        if (name === "IHDR") ihdrEnd = off;
      }
      if (!out && ihdrEnd > 0) {
        out = new Uint8Array(bytes.length + chunk.length);
        out.set(bytes.subarray(0, ihdrEnd), 0);
        out.set(chunk, ihdrEnd);
        out.set(bytes.subarray(ihdrEnd),
                ihdrEnd + chunk.length);
      }
      if (!out) return base64;
      let s = "";
      for (let i = 0; i < out.length; i += 0x8000)
        s += String.fromCharCode.apply(null,
          out.subarray(i, i + 0x8000));
      return btoa(s);
    } catch (err) {
      return base64;
    }
  }
  // Base64 PNG for Insert snapshot into the document:
  // report aspect at 2x, with matching DPI metadata.
  function snapshotPngBase64(aspectOverride) {
    const cv = renderSnapshotCanvas(2, aspectOverride);
    const base64 = cv.toDataURL("image/png").split(",")[1];
    return pngWithDpi(base64, 192);
  }
  function saveImage() {
    // Bitmap DPI scales the saved image (96 DPI = 1x).
    // Metafile cannot be produced in the browser; PNG is
    // saved either way, as documented in the README.
    const scale = Math.max(0.25, Math.min(4,
      (props.bitmapDpi || 96) / 96));
    const a=document.createElement("a");
    a.download="ActiveGL3D.png";
    a.href=snapshotCanvas(scale).toDataURL("image/png");
    document.body.appendChild(a);
    a.click();
    a.remove();
  }
  function copyImage() {
    if (!navigator.clipboard || !window.ClipboardItem) {
      alert("Copy is not available in this browser; use Save.");
      return;
    }
    snapshotCanvas().toBlob(blob => {
      if (!blob) return;
      navigator.clipboard.write(
        [new ClipboardItem({"image/png":blob})])
        .catch(() => alert(
          "Copy failed; use Save instead."));
    });
  }
  let sheetApi=null;
  function rebuildSheet(page) {
    if (panelEl) panelEl.remove();
    sheetState.rebuilding = true;
    sheetApi=buildPropertySheet();
    sheetApi.open(page||sheetState.page||"Function");
  }
  // Sheet state survives rebuildSheet() (list add/delete,
  // plane select, bitmap load): the snapshot taken when the
  // sheet opens from closed is what Cancel reverts to, and
  // Apply/OK commit it. Edits still apply live, as before.
  const sheetState = { snapshot: null, dirty: false,
    page: "Function", rebuilding: false, prevView: null,
    open: false };
  function takeSnapshot() {
    sheetState.snapshot = {
      props: JSON.parse(JSON.stringify(props)),
      functionMode: functionMode,
      azimuth: azimuth, elevation: elevation, zoom: zoom,
      panX: panX, panY: panY,
      prevView: sheetState.prevView
        ? Object.assign({}, sheetState.prevView) : null,
      tex: Object.assign({}, planeTex)
    };
    sheetState.dirty = false;
  }
  function restoreSnapshot() {
    const snap = sheetState.snapshot;
    if (!snap) return;
    const copy = JSON.parse(JSON.stringify(snap.props));
    for (const k in props) delete props[k];
    Object.assign(props, copy);
    functionMode = snap.functionMode;
    azimuth = snap.azimuth; elevation = snap.elevation;
    zoom = snap.zoom; panX = snap.panX; panY = snap.panY;
    sheetState.prevView = snap.prevView;
    yCanon.valid = false;
    plainSurfaceActive = false;
    for (const name in planeTex)
      if (!(name in snap.tex)) delete planeTex[name];
    for (const name in snap.tex) {
      planeTex[name] = snap.tex[name];
      planeTex[name].dirty = true;
    }
    loadNvhlabPayload(() => { applyTitle(); });
    applyTitle(); applyColors(); applyColorTable();
    applyAntialiasing();
    sheetState.dirty = false;
  }
  // YAxis Scale radio, DLL v11 behavior: Maximum/Range/ticks
  // convert from the canonical linear interval in every mode
  // (plain and Function data alike), the number format
  // switches with the scale (Fixed for DB, Engineering
  // otherwise), and Function data re-converts/re-levels.
  // Returns true; the caller rebuilds the Y page so the
  // converted fields and unit labels show at once.
  function onYScaleChange(v) {
    yCanonInit();
    props.yAxis.scale = v;
    props.yAxis.format = v === "DB" ? "Fixed" : "Engineering";
    yWriteDisplay();
    if (functionMode) {
      props.yAxis.manual = false;
      computeHeights(0);
      buildBuffer();
    }
    return true;
  }
  function buildPropertySheet() {
    if (!document.getElementById("ag3d-style")) {
      const style = el("style");
      style.id = "ag3d-style";
      style.textContent =
        ".ag3d-btn{position:fixed;top:8px;right:8px;z-index:20;padding:5px 12px;font:12px 'Segoe UI',sans-serif;color:#0F6CBD;background:#fff;border:1px solid #D6DEE8;border-radius:6px;cursor:pointer;box-shadow:0 2px 8px rgba(27,27,27,.12);opacity:.95}"
        + ".ag3d-btn:hover{background:#EFF6FC}"
        + ".ag3d-panel{position:fixed;top:8px;right:8px;z-index:21;width:444px;max-width:calc(100% - 16px);max-height:calc(100% - 16px);overflow:auto;background:#F7F9FC;border:1px solid #D6DEE8;border-radius:8px;box-shadow:0 8px 28px rgba(27,27,27,.22);font:11px 'Segoe UI',sans-serif;color:#1B1B1B;display:none}"
        + ".ag3d-head{display:flex;align-items:center;gap:8px;padding:7px 10px;background:#fff;border-bottom:1px solid #D6DEE8}"
        + ".ag3d-head>span{flex:1;font-size:12px;font-weight:600;color:#0F6CBD}"
        + ".ag3d-head button{border:none;background:none;font-size:16px;line-height:1;color:#5A6B7C;cursor:pointer;padding:2px}"
        + ".ag3d-head button:hover{color:#0F6CBD}"
        + ".ag3d-head .ag3d-helpbtn{flex:none;width:20px;height:20px;border-radius:50%;background:#0F6CBD;color:#fff;font-size:13px;font-weight:700;padding:0}"
        + ".ag3d-head .ag3d-helpbtn:hover{background:#0B5594;color:#fff}"
        + ".ag3d-help{display:none;margin:8px 8px 0;padding:8px 10px;background:#EFF6FC;border:1px solid #D6DEE8;border-radius:8px;color:#1B1B1B;line-height:1.5}"
        + ".ag3d-help.on{display:block}"
        + ".ag3d-tabs{padding:6px 8px 0;background:#F7F9FC}"
        + ".ag3d-tabrow{display:flex;gap:3px;margin-bottom:3px}"
        + ".ag3d-tabrow button{flex:1 1 0;padding:4px 2px;border:1px solid #D6DEE8;border-radius:6px;background:#EEF3F8;color:#5A6B7C;cursor:pointer;font:12px 'Segoe UI',sans-serif;white-space:nowrap}"
        + ".ag3d-tabrow button:hover{color:#0F6CBD;background:#EFF6FC}"
        + ".ag3d-tabrow button.on{background:#fff;color:#0F6CBD;font-weight:600;box-shadow:inset 0 2px 0 #0F6CBD}"
        + ".ag3d-page{padding:10px;display:none;background:#fff;border-top:1px solid #D6DEE8;min-height:300px}"
        + ".ag3d-page.on{display:grid;grid-template-columns:1fr 1fr;gap:0 14px;align-content:start}"
        + ".ag3d-col{display:flex;flex-direction:column;gap:5px;min-width:0}"
        + ".ag3d-row{display:flex;align-items:center;gap:6px;margin:0;min-height:22px}"
        + ".ag3d-row>label{flex:0 0 92px;color:#1B1B1B}"
        + ".ag3d-check>label{flex:1 1 auto}"
        + ".ag3d-above{flex-direction:column;align-items:stretch;gap:2px}"
        + ".ag3d-above>label{flex:none}"
        + ".ag3d-row select,.ag3d-row input[type=text],.ag3d-row input[type=number]{flex:1;min-width:0;padding:3px 6px;font:11px 'Segoe UI',sans-serif;color:#1B1B1B;background:#fff;border:1px solid #D6DEE8;border-radius:6px}"
        + ".ag3d-row select:focus,.ag3d-row input[type=text]:focus,.ag3d-row input[type=number]:focus{outline:none;border-color:#0F6CBD;box-shadow:0 0 0 2px rgba(15,108,189,.18)}"
        + ".ag3d-row input[type=checkbox],.ag3d-row input[type=radio],.ag3d-list input[type=checkbox]{accent-color:#0F6CBD}"
        + ".ag3d-row input[type=range]{flex:1;min-width:0;accent-color:#0F6CBD}"
        + ".ag3d-row2{display:flex;gap:8px}"
        + ".ag3d-row2>*{flex:1;min-width:0}"
        + ".ag3d-note{font-size:11px;color:#5A6B7C;line-height:1.45;margin:8px 0 0}"
        + ".ag3d-section{font-weight:600;color:#0F6CBD;margin:2px 0 0}"
        + ".ag3d-list{border:1px solid #D6DEE8;border-radius:8px;background:#fff;padding:6px;margin:0;height:168px;overflow:auto}"
        + ".ag3d-list.tall{height:196px}"
        + ".ag3d-list div{padding:3px 4px;border-radius:4px;cursor:pointer;white-space:normal;word-break:break-word}"
        + ".ag3d-list div.on{background:#E5F1FB}"
        + ".ag3d-btns{display:flex;gap:8px;margin:0;flex-wrap:wrap}"
        + ".ag3d-btns button{flex:1;padding:5px 8px;font:12px 'Segoe UI',sans-serif;color:#1B1B1B;background:#fff;border:1px solid #D6DEE8;border-radius:6px;cursor:pointer;white-space:nowrap}"
        + ".ag3d-btns button:hover:not(:disabled){background:#EFF6FC;border-color:#0F6CBD;color:#0F6CBD}"
        + ".ag3d-group{border:1px solid #D6DEE8;border-radius:8px;padding:8px;margin:0;display:flex;flex-direction:column;gap:5px;background:#fff}"
        + ".ag3d-group legend{font-size:12px;font-weight:600;color:#0F6CBD;padding:0 4px}"
        + ".ag3d-colorbtn{width:100%;height:26px;border:1px solid #D6DEE8;border-radius:6px;cursor:pointer;font:12px 'Segoe UI',sans-serif}"
        + ".ag3d-colorbtn:focus{outline:none;border-color:#0F6CBD;box-shadow:0 0 0 2px rgba(15,108,189,.25)}"
        + ".ag3d-swatch{flex:0 0 44px;height:24px;border:1px solid #D6DEE8;border-radius:6px;cursor:pointer;padding:0}"
        + ".ag3d-foot{display:flex;justify-content:flex-end;gap:8px;padding:8px 10px;background:#F7F9FC;border-top:1px solid #D6DEE8}"
        + ".ag3d-foot button{width:82px;padding:5px 0;font:12px 'Segoe UI',sans-serif;color:#1B1B1B;background:#fff;border:1px solid #D6DEE8;border-radius:6px;cursor:pointer}"
        + ".ag3d-foot button:hover:not(:disabled){background:#EFF6FC;border-color:#0F6CBD;color:#0F6CBD}"
        + ".ag3d-foot button:first-child{background:#0F6CBD;border-color:#0F6CBD;color:#fff;font-weight:600}"
        + ".ag3d-foot button:first-child:hover:not(:disabled){background:#0B5594;color:#fff}"
        + ".ag3d-foot button:disabled{color:#5A6B7C;cursor:default;opacity:.55}"
        + ".ag3d-file{font-size:11px;color:#5A6B7C;word-break:break-all}";
      document.head.appendChild(style);
      const btn = el("button", "ag3d-btn", "Properties");
      btn.type = "button"; btn.id = "ag3dPropsBtn";
      btn.addEventListener("click",
        () => openPropertySheet("Function"));
      document.body.appendChild(btn);
      document.addEventListener("keydown", e => {
        if (e.key === "Escape" && sheetApi
            && panelEl && panelEl.style.display === "block")
          sheetApi.cancel();
      });
    }
    panelEl = el("div", "ag3d-panel");
    panelEl.setAttribute("translate", "no");
    panelEl.setAttribute("lang", "en");
    panelEl.style.display = "none";
    const head = el("div", "ag3d-head");
    head.appendChild(el("span", null, "ActiveGL3D Property Page"));
    const closeBtn = el("button", null, "\u00D7");
    closeBtn.type = "button"; closeBtn.title = "Close";
    head.appendChild(closeBtn);
    panelEl.appendChild(head);
    // Two tab rows, as specified: Plane/Cursor/Color on the
    // top row, Function..Graph3D on the bottom row.
    const TAB_ROWS = [["Plane", "Cursor", "Color"],
      ["Function", "General", "XAxis", "YAxis", "ZAxis", "Graph3D"]];
    const PAGE_NAMES = TAB_ROWS[1].concat(TAB_ROWS[0]);
    const tabs = el("div", "ag3d-tabs");
    const pages = {}, tabBtns = {};
    for (const rowNames of TAB_ROWS) {
      const row = el("div", "ag3d-tabrow");
      for (const name of rowNames) {
        const b = el("button", null, name);
        b.type = "button";
        b.addEventListener("click", () => showPage(name));
        row.appendChild(b); tabBtns[name] = b;
      }
      tabs.appendChild(row);
    }
    for (const name of PAGE_NAMES)
      pages[name] = el("div", "ag3d-page");
    panelEl.appendChild(tabs);
    let helpApi = null;
    function showPage(name) {
      sheetState.page = name;
      for (const k in pages) {
        pages[k].classList.toggle("on", k === name);
        tabBtns[k].classList.toggle("on", k === name);
      }
      if (helpApi) helpApi.pageChanged();
    }
    helpApi = attachHelp(panelEl, head, tabs,
                         () => sheetState.page);
    const opts = list => list.map(v => ({ value: v, label: v }));
    const col = page => {
      const c = el("div", "ag3d-col");
      page.appendChild(c);
      return c;
    };
    const row2 = (a, b) => {
      const r = el("div", "ag3d-row2");
      r.appendChild(a); if (b) r.appendChild(b);
      return r;
    };
    const checkRow = (label, value, onChange) => {
      const row = el("div", "ag3d-row ag3d-check");
      const box = el("input"); box.type = "checkbox"; box.checked = value;
      box.addEventListener("change", () => onChange(box.checked));
      row.appendChild(box);
      row.appendChild(el("label", null, label));
      return row;
    };
    let radioSeq = 0;
    const radioRow = (label, options, value, onChange) => {
      const row = el("div", "ag3d-row");
      row.style.flexWrap = "wrap";
      if (label) row.appendChild(el("label", null, label));
      const group = "ag3d-radio-" + (++radioSeq);
      for (const o of options) {
        const lab = el("label", null);
        lab.style.flex = "none";
        const r = el("input"); r.type = "radio";
        r.name = group; r.checked = (o === value);
        r.addEventListener("change", () => { if (r.checked) onChange(o); });
        lab.appendChild(r);
        lab.appendChild(document.createTextNode(" " + o));
        row.appendChild(lab);
      }
      return row;
    };
    const sliderRow = (label, value, min, max, onChange) => {
      const row = el("div", "ag3d-row");
      row.appendChild(el("label", null, label));
      const val = el("span", null, String(value));
      val.style.flex = "0 0 28px";
      const inp = el("input"); inp.type = "range";
      inp.min = min; inp.max = max; inp.value = value;
      inp.addEventListener("input", () => {
        val.textContent = inp.value;
        onChange(parseFloat(inp.value));
      });
      row.appendChild(val); row.appendChild(inp);
      return row;
    };
    const pickColor = (value, onChange) => {
      const inp = el("input"); inp.type = "color"; inp.value = value;
      inp.style.display = "none";
      document.body.appendChild(inp);
      inp.addEventListener("input", () => onChange(inp.value));
      inp.addEventListener("change", () => inp.remove());
      inp.addEventListener("blur",
        () => setTimeout(() => inp.remove(), 300));
      inp.click();
    };
    const contrast = hex => {
      const c = hexRgb(hex);
      return (0.299*c[0] + 0.587*c[1] + 0.114*c[2]) > 0.55
        ? "#000" : "#fff";
    };
    // Color page style: a button filled with its own color.
    const colorButton = (label, value, onChange) => {
      const b = el("button", "ag3d-colorbtn", label);
      b.type = "button";
      b.style.background = value;
      b.style.color = contrast(value);
      b.addEventListener("click", () => pickColor(value, v => {
        value = v;
        b.style.background = v;
        b.style.color = contrast(v);
        onChange(v);
      }));
      return b;
    };
    const swatchButton = (value, title, onChange) => {
      const b = el("button", "ag3d-swatch");
      b.type = "button"; b.title = title;
      b.style.background = value;
      b.addEventListener("click", () => pickColor(value, v => {
        value = v; b.style.background = v; onChange(v);
      }));
      return b;
    };
    const buttonRow = (buttons) => {
      const row = el("div", "ag3d-btns");
      for (const [label, fn, disabled] of buttons) {
        const b = el("button", null, label);
        b.type = "button"; if (disabled) b.disabled = true;
        b.addEventListener("click", fn);
        row.appendChild(b);
      }
      return row;
    };
    const num = (inp, fn) => {
      const v = parseFloat(inp.value);
      if (isFinite(v)) fn(v);
    };
    const above = row => { row.classList.add("ag3d-above"); return row; };
    const syncDbRef = inp => {
      document.querySelectorAll(".ag3d-dbref").forEach(o => {
        if (o !== inp) o.value = inp.value;
      });
    };
    const dbRefRow = label => {
      const row = inputRow(label || "DbReference", "text",
        formatRef(props.dbReference), { spellcheck: "false" },
        inp => num(inp, v => {
          if (v > 0 && v !== props.dbReference) {
            yCanonInit();
            props.dbReference = v; syncDbRef(inp);
            // DBReference-only change re-references the dB
            // Maximum from canonical state (DLL behavior);
            // Function data also re-converts/re-levels.
            yWriteDisplay();
            if (functionMode && !props.yAxis.manual) {
              computeHeights(0); buildBuffer();
            }
          }
        }));
      row.querySelector("input").classList.add("ag3d-dbref");
      return row;
    };

    // ---- Function page (page4): list left, combos right ----
    const functionChanged = () => {
      functionMode = true;
      // DLL re-converts and re-levels Y on a conversion
      // change; a manual range from the old settings would
      // clamp the new data flat.
      props.yAxis.manual = false;
    };
    const fnLeft = col(pages.Function), fnRight = col(pages.Function);
    const fnList = el("div", "ag3d-list");
    const fnItem = el("div", "on");
    const fnCheck = el("input"); fnCheck.type = "checkbox";
    fnCheck.checked = props.functionVisible;
    fnCheck.addEventListener("change",
      () => { props.functionVisible = fnCheck.checked; });
    fnItem.appendChild(fnCheck);
    fnItem.appendChild(document.createTextNode(" " + props.functionName));
    fnList.appendChild(fnItem);
    fnLeft.appendChild(el("div", "ag3d-section",
      "Function List"));
    fnLeft.appendChild(fnList);
    fnLeft.appendChild(checkRow("CompareMode", props.compareMode,
      v => { props.compareMode = v; }));
    fnRight.appendChild(above(selectRow("Coordinate",
      [{value:"Magnitude",label:"Magnitude"},{value:"Phase",label:"Phase"},
       {value:"Real",label:"Real Part"},{value:"Imaginary",label:"Imaginary Part"},
       {value:"Nyquist",label:"Nyquist"}],
      props.coordinate, v => { props.coordinate = v; functionChanged(); })));
    fnRight.appendChild(above(selectRow("Spectral Unit",
      [{value:"PWR",label:"Power"},{value:"RMS",label:"Root Mean Square"},
       {value:"PSD",label:"Power Spectral Density"},
       {value:"RSD",label:"Root Spectral Density"},
       {value:"ESD",label:"Energy Spectral Density"}],
      props.spectral, v => { props.spectral = v; functionChanged(); })));
    fnRight.appendChild(row2(
      above(selectRow("Acoustic Weighting",
        opts(["None","A","B","C","D","L"]), props.acoustic,
        v => { props.acoustic = v; functionChanged(); })),
      above(selectRow("jw Weighting",
        [{value:"-2",label:"1/(jw)^2"},{value:"-1",label:"1/(jw)"},
         {value:"0",label:"None"},{value:"1",label:"jw"},
         {value:"2",label:"(jw)^2"}],
        String(props.jw),
        v => { props.jw = parseInt(v,10); functionChanged(); }))));
    fnRight.appendChild(above(dbRefRow()));
    fnRight.appendChild(above(selectRow("Graph Type",
      opts(GRAPH_TYPES), props.graphType, v => {
        props.graphType = v;
        props.graphItems[props.activeGraph].graphType = v;
      })));
    fnRight.appendChild(el("p", "ag3d-note",
      "Function settings convert the complex demo data with the "
      + "original AvissFunctionEx math and the Y level follows "
      + "at once. CompareMode draws a second mesh copy."));

    // ---- General page (page5) ----
    const genLeft = col(pages.General), genRight = col(pages.General);
    genLeft.appendChild(checkRow("ChartTitle Visible",
      props.titleVisible, v => { props.titleVisible = v; applyTitle(); }));
    genLeft.appendChild(inputRow(null, "text", props.title, {},
      inp => { props.title = inp.value; applyTitle(); }));
    genLeft.appendChild(checkRow("ChartSubTitle Visible",
      props.subtitleVisible, v => { props.subtitleVisible = v; applyTitle(); }));
    genLeft.appendChild(inputRow(null, "text", props.subtitle, {},
      inp => { props.subtitle = inp.value; applyTitle(); }));
    genLeft.appendChild(checkRow("Colortable Visible",
      props.colorTableVisible,
      v => { props.colorTableVisible = v; applyColorTable(); }));
    genLeft.appendChild(inputRow("ColorTable Width", "number",
      props.colorTableWidth, {min:20,max:200},
      inp => num(inp, v => { props.colorTableWidth = v; applyColorTable(); })));
    genLeft.appendChild(inputRow("Color Number", "number",
      props.colorNumber, {min:2,max:256},
      inp => num(inp, v => {
        props.colorNumber = Math.max(2, Math.min(256, Math.round(v))); })));
    genLeft.appendChild(inputRow("Object Height", "number",
      props.objectHeight, {min:0.1,max:3,step:0.05},
      inp => num(inp, v => { props.objectHeight = v; })));
    genLeft.appendChild(inputRow("Title Font Size", "number",
      props.titleFontSize, {min:6,max:24},
      inp => num(inp, v => { props.titleFontSize = v; applyTitle(); })));
    genLeft.appendChild(inputRow("SubTitle Font Size", "number",
      props.subtitleFontSize, {min:6,max:24},
      inp => num(inp, v => { props.subtitleFontSize = v; applyTitle(); })));
    const imgGroup = el("fieldset", "ag3d-group");
    imgGroup.appendChild(el("legend", null, "Image Size"));
    imgGroup.appendChild(row2(
      inputRow("Width", "number", props.imageWidth, {min:16,max:4096},
        inp => num(inp, v => {
          props.imageWidth = Math.max(16, Math.min(4096, Math.round(v))); })),
      buttonRow([["Copy", copyImage]])));
    imgGroup.appendChild(row2(
      inputRow("Height", "number", props.imageHeight, {min:16,max:4096},
        inp => num(inp, v => {
          props.imageHeight = Math.max(16, Math.min(4096, Math.round(v))); })),
      buttonRow([["Print", () => window.print()]])));
    imgGroup.appendChild(radioRow(null, ["Bitmapfile","Metafile"],
      props.copyFileKind, v => { props.copyFileKind = v; }));
    const dpiRow = inputRow("Bitmap File Resolution", "number",
      props.bitmapDpi, {min:36,max:1200},
      inp => num(inp, v => { props.bitmapDpi = v; }));
    dpiRow.appendChild(el("span", null, "DPI"));
    imgGroup.appendChild(dpiRow);
    imgGroup.appendChild(buttonRow([["Save", saveImage]]));
    genRight.appendChild(imgGroup);
    genRight.appendChild(row2(
      checkRow("Axis Arrow Visible", props.axisArrowVisible,
        v => { props.axisArrowVisible = v; }),
      selectRow(null,
        opts(["Rotation","Picking","Translation","Zoom","ZoomWindow"]),
        props.transformMode, v => { props.transformMode = v; })));
    genRight.appendChild(checkRow("Memory save mode",
      props.memorySaveMode, v => { props.memorySaveMode = v; }));
    genRight.appendChild(row2(
      checkRow("AxisConvert", props.axisConvert,
        v => { props.axisConvert = v; }),
      checkRow("TopView Mode", props.topViewMode, v => {
        props.topViewMode = v;
        if (v) {
          // Axis-aligned fitted top view: azimuth 0 (X right,
          // Z up), zoom 1 so computeLayout fills the canvas
          // under the title, no pan. Previous view is kept
          // whole so unchecking returns to it exactly.
          sheetState.prevView = { azimuth: azimuth,
            elevation: elevation, zoom: zoom,
            panX: panX, panY: panY };
          const ta = topViewAngles();
      azimuth = ta.azimuth; elevation = ta.elevation; zoom = 1;
          panX = 0; panY = 0;
        } else if (sheetState.prevView) {
          azimuth = sheetState.prevView.azimuth;
          elevation = sheetState.prevView.elevation;
          zoom = sheetState.prevView.zoom;
          panX = sheetState.prevView.panX;
          panY = sheetState.prevView.panY;
          sheetState.prevView = null;
        }
      })));
    genRight.appendChild(inputRow("Axis Info Font Size", "number",
      props.axisFontSize, {min:6,max:24},
      inp => num(inp, v => {
        props.axisFontSize = Math.max(6, Math.min(24, v)); })));

    // ---- Axis pages (page6/7/8): values left, actions right --
    function axisPage(page, cfg, name) {
      const left = col(page), right = col(page);
      const suffix = text => {
        const sp = el("span", "ag3d-unit-" + name, text);
        return sp;
      };
      const valueRow = (label, value, suffixEl, onChange) => {
        const wrap = el("div", "ag3d-col");
        wrap.style.gap = "2px";
        wrap.appendChild(el("div", null, label));
        const line = el("div", "ag3d-row");
        const inp = el("input"); inp.type = "number";
        inp.step = "any"; inp.value = value;
        inp.addEventListener("input", () => num(inp, onChange));
        line.appendChild(inp);
        if (suffixEl) line.appendChild(suffixEl);
        wrap.appendChild(line);
        return wrap;
      };
      left.appendChild(valueRow("Maximum", cfg.max,
        suffix(name === "Y" ? yUnitLabels().max : cfg.unit),
        v => {
          cfg.max = v; cfg.manual = true;
          if (name === "Y") {
            if (cfg.scale === "Linear") cfg.min = v - cfg.range;
            yReadDisplay(); yWriteDisplay();
          }
        }));
      if (name === "Y") {
        const rangeSuffix = el("span", "ag3d-unit-Y-range",
                               yUnitLabels().range);
        left.appendChild(valueRow("Range", cfg.range,
          rangeSuffix,
          v => {
            cfg.range = v; cfg.manual = true;
            if (cfg.scale === "Linear") cfg.min = cfg.max - v;
            yReadDisplay(); yWriteDisplay();
          }));
        const dbRow = above(dbRefRow("DBReference"));
        dbRow.appendChild(el("span", null, "Pa"));
        left.appendChild(dbRow);
      } else {
        left.appendChild(valueRow("Minimum", cfg.min,
          suffix(cfg.unit),
          v => { cfg.min = v; cfg.manual = true; }));
      }
      left.appendChild(radioRow(null,
        name === "Y" ? ["Linear","Logarithmic","DB"]
                     : ["Linear","Logarithmic","CPB"],
        cfg.scale, v => {
          if (name === "Y") {
            // DLL v11: fields convert from the canonical
            // interval; rebuild so Maximum/Range and the
            // unit labels show the converted values.
            if (onYScaleChange(v)) {
              sheetState.dirty = true;
              rebuildSheet("YAxis");
            }
          } else {
            cfg.scale = v;
          }
        }));
      left.appendChild(row2(
        above(selectRow("Number Format",
          opts(["Engineering","Fixed","Scientific"]), cfg.format,
          v => { cfg.format = v; })),
        above(selectRow("Precision",
          [4,3,5].map(n => ({value:String(n), label:n + " digits"})),
          String(cfg.precision),
          v => { cfg.precision = parseInt(v, 10); }))));
      const unitRow = inputRow("Unit", "text", cfg.unit, {},
        inp => {
          cfg.unit = inp.value;
          document.querySelectorAll(".ag3d-unit-" + name)
            .forEach(sp => {
              sp.textContent = name === "Y"
                ? yUnitLabels().max : cfg.unit;
            });
          if (name === "Y")
            document.querySelectorAll(".ag3d-unit-Y-range")
              .forEach(sp => {
                sp.textContent = yUnitLabels().range;
              });
        });
      return { left, right, unitRow };
    }
    {
      const { right, unitRow } = axisPage(pages.XAxis, props.xAxis, "X");
      right.appendChild(buttonRow([["AutoScale", () => {
        props.xAxis.min = 0; props.xAxis.max = X_MAX;
        props.xAxis.manual = false; rebuildSheet("XAxis");
      }]]));
      const viewBtns = buttonRow(
        ["NONE","Freq2Order","Order2Freq"].map(mode => [mode, () => {
          props.xAxisViewMode = mode; rebuildSheet("XAxis");
        }]));
      viewBtns.querySelectorAll("button").forEach(b => {
        if (b.textContent === props.xAxisViewMode)
          b.style.fontWeight = "700";
      });
      right.appendChild(viewBtns);
      right.appendChild(unitRow);
      right.appendChild(above(selectRow("XAxis Selection",
        opts(["Nominal Value","Actual Value"]), props.xAxis.selection,
        v => { props.xAxis.selection = v; })));
      right.appendChild(checkRow("Visible", props.xAxis.visible,
        v => { props.xAxis.visible = v; }));
    }
    {
      const { right, unitRow } = axisPage(pages.YAxis, props.yAxis, "Y");
      const auto = mode => () => {
        // DLL AutoScale: Plain/InputRange re-level exactly to
        // the data and clear the manual latch; Max/MinMax
        // latch the current canonical interval as manual.
        if (mode === "Max" || mode === "MinMax") {
          yCanonInit();
          props.yAxis.manual = true;
          yWriteDisplay();
        } else {
          props.yAxis.manual = false;
          plainSurfaceActive = false;
          computeHeights(0);
          buildBuffer();
        }
        rebuildSheet("YAxis");
      };
      right.appendChild(buttonRow([["AutoScale", auto("Plain")]]));
      right.appendChild(buttonRow(
        [["AutoScale (InputRange)", auto("InputRange")]]));
      right.appendChild(buttonRow([["AutoScale (Max)", auto("Max")]]));
      right.appendChild(buttonRow(
        [["AutoScale (MinMax)", auto("MinMax")]]));
      right.appendChild(unitRow);
      right.appendChild(checkRow("Visible", props.yAxis.visible,
        v => { props.yAxis.visible = v; }));
    }
    {
      const { right, unitRow } = axisPage(pages.ZAxis, props.zAxis, "Z");
      right.appendChild(buttonRow([["AutoScale", () => {
        props.zAxis.min = Z_MIN; props.zAxis.max = Z_MAX;
        props.zAxis.manual = false; rebuildSheet("ZAxis");
      }]]));
      right.appendChild(unitRow);
      right.appendChild(above(selectRow("ZAxis Selection",
        opts(["Nominal Value","Actual Value"]), props.zAxis.selection,
        v => { props.zAxis.selection = v; })));
      right.appendChild(checkRow("Visible", props.zAxis.visible,
        v => { props.zAxis.visible = v; }));
    }

    // ---- Graph3D page (page9): list left, settings right ----
    const gLeft = col(pages.Graph3D), gRight = col(pages.Graph3D);
    const gList = el("div", "ag3d-list tall");
    props.graphItems.forEach((item, idx) => {
      const row = el("div", idx === props.activeGraph ? "on" : "");
      const box = el("input"); box.type = "checkbox";
      box.checked = item.visible;
      box.addEventListener("change",
        () => { item.visible = box.checked; });
      row.appendChild(box);
      row.appendChild(document.createTextNode(" " + item.title));
      row.addEventListener("click", e => {
        if (e.target !== box) {
          props.activeGraph = idx; rebuildSheet("Graph3D");
        }
      });
      gList.appendChild(row);
    });
    gLeft.appendChild(gList);
    gLeft.appendChild(buttonRow([
      ["Add", () => {
        const item = defaultGraphItem();
        item.title = props.functionName;
        props.graphItems.push(item);
        props.activeGraph = props.graphItems.length - 1;
        rebuildSheet("Graph3D");
      }],
      ["Delete", () => {
        if (props.graphItems.length > 1) {
          props.graphItems.splice(props.activeGraph, 1);
          props.activeGraph = 0; rebuildSheet("Graph3D");
        }
      }, props.graphItems.length <= 1]]));
    const gi = props.graphItems[props.activeGraph];
    const lightPos = el("div", "ag3d-col");
    lightPos.style.display = "none";
    lightPos.appendChild(inputRow("Light X", "number", gi.lightX, {},
      inp => num(inp, v => { gi.lightX = v; })));
    lightPos.appendChild(inputRow("Light Y", "number", gi.lightY, {},
      inp => num(inp, v => { gi.lightY = v; })));
    lightPos.appendChild(inputRow("Light Z", "number", gi.lightZ, {},
      inp => num(inp, v => { gi.lightZ = v; })));
    gRight.appendChild(row2(
      checkRow("Light", gi.light, v => { gi.light = v; }),
      buttonRow([["Light Position", () => {
        lightPos.style.display =
          lightPos.style.display === "none" ? "" : "none";
      }]])));
    gRight.appendChild(lightPos);
    gRight.appendChild(row2(
      checkRow("Blending", gi.blending, v => { gi.blending = v; }),
      checkRow("Antialiasing", gi.antialiasing, v => {
        gi.antialiasing = v; applyAntialiasing(); })));
    gRight.appendChild(row2(
      checkRow("Phong", gi.phong, v => { gi.phong = v; }),
      checkRow("Mesh", gi.mesh, v => { gi.mesh = v; props.mesh = v; })));
    gRight.appendChild(selectRow("GraphType", opts(GRAPH_TYPES),
      gi.graphType, v => { gi.graphType = v; props.graphType = v; }));
    gRight.appendChild(row2(el("span", null, "Color"),
      radioRow(null, ["Smooth","Flat"], gi.colorMode,
        v => { gi.colorMode = v; props.colorMode = v; })));
    // Plain button, as in the DLL dialog: the click opens
    // the color picker; the button is not filled magenta.
    gRight.appendChild(buttonRow([["Color", () =>
      pickColor(gi.color, v => { gi.color = v; })]]));
    gRight.appendChild(sliderRow("Ambient", gi.ambient, 0, 255,
      v => { gi.ambient = v; }));
    gRight.appendChild(sliderRow("Diffuse", gi.diffuse, 0, 255,
      v => { gi.diffuse = v; }));
    gRight.appendChild(sliderRow("Alpha", gi.alpha, 0, 255,
      v => { gi.alpha = v; }));

    // ---- Plane page (page1): list left, settings right ----
    const pLeft = col(pages.Plane), pRight = col(pages.Plane);
    const planeList = el("div", "ag3d-list tall");
    for (const name of ["Front","Back","Left","Right","Top","Bottom"]) {
      const row = el("div", name === props.selectedPlane ? "on" : "");
      const box = el("input"); box.type = "checkbox";
      box.checked = props.planes[name].visible;
      box.addEventListener("change",
        () => { props.planes[name].visible = box.checked; });
      row.appendChild(box);
      row.appendChild(document.createTextNode(" " + name + " Plane"));
      row.addEventListener("click", e => {
        if (e.target !== box) {
          props.selectedPlane = name; rebuildSheet("Plane");
        }
      });
      planeList.appendChild(row);
    }
    pLeft.appendChild(planeList);
    pLeft.appendChild(buttonRow([["Default", () => {
      props.planes = { Front:defaultPlane(false,"Front"),
        Back:defaultPlane(true,"Back"),
        Left:defaultPlane(true,"Left"),
        Right:defaultPlane(true,"Right"),
        Top:defaultPlane(false,"Top"),
        Bottom:defaultPlane(true,"Bottom") };
      for (const name in planeTex) delete planeTex[name];
      rebuildSheet("Plane");
    }]]));
    const pl = props.planes[props.selectedPlane];
    const transRow = el("div", "ag3d-row");
    const transCheck = checkRow("Transparent", pl.transparent,
      v => { pl.transparent = v; });
    transCheck.style.flex = "0 0 auto";
    transRow.appendChild(transCheck);
    const alphaVal = el("span", null, String(pl.alpha));
    alphaVal.style.flex = "0 0 28px";
    const alphaSlider = el("input"); alphaSlider.type = "range";
    alphaSlider.min = 0; alphaSlider.max = 255;
    alphaSlider.value = pl.alpha;
    alphaSlider.addEventListener("input", () => {
      pl.alpha = parseFloat(alphaSlider.value);
      alphaVal.textContent = alphaSlider.value;
    });
    transRow.appendChild(alphaVal);
    transRow.appendChild(alphaSlider);
    pRight.appendChild(transRow);
    pRight.appendChild(checkRow("Texture", pl.texture, v => {
      pl.texture = v;
      if (v) { pl.visible = true; rebuildSheet("Plane"); }
    }));
    const fileInp = el("input"); fileInp.type = "file";
    fileInp.accept = "image/*";
    fileInp.style.display = "none";
    fileInp.addEventListener("change", () => {
      const f = fileInp.files && fileInp.files[0];
      fileInp.value = "";
      if (!f) return;
      const planeName = props.selectedPlane;
      const target = props.planes[planeName];
      const url = URL.createObjectURL(f);
      const img = new Image();
      img.onload = () => {
        planeTex[planeName] = { img: img, glTex: null, dirty: true,
          dataUrl: encodePlaneImage(img) };
        target.textureName = f.name;
        target.texture = true;
        target.visible = true;
        // DLL Load Bitmap only sets the texture; the plane
        // stays near-opaque (0.92) so the photo reads
        // clearly. For the contour-over-photo look the
        // surface itself blends: enable Blending on the
        // graph items (Alpha 125 default), as in the DLL
        // screen the user compares against. The user can
        // turn Blending off again on the Graph3D page.
        target.transparent = false;
        for (const gi of props.graphItems) gi.blending = true;
        URL.revokeObjectURL(url);
        rebuildSheet("Plane");
      };
      img.onerror = () => {
        URL.revokeObjectURL(url);
        alert("Could not load image: " + f.name);
      };
      img.src = url;
    });
    pRight.appendChild(fileInp);
    pRight.appendChild(buttonRow(
      [["Load Bitmap", () => fileInp.click()]]));
    pRight.appendChild(el("div", "ag3d-file",
      "Texture File: " + (pl.textureName || "(none)")));
    pRight.appendChild(el("div", "ag3d-section",
      "Adjust Plane"));
    pRight.appendChild(row2(
      buttonRow([["Flip horizontal", () => { pl.flipH = !pl.flipH; }]]),
      buttonRow([["Flip vertical", () => { pl.flipV = !pl.flipV; }]])));
    pRight.appendChild(row2(
      buttonRow([["Rotate CW",
        () => { pl.rotate = (pl.rotate + 1) % 4; }]]),
      buttonRow([["Rotate CCW",
        () => { pl.rotate = (pl.rotate + 3) % 4; }]])));
    const planeColorRow = el("div", "ag3d-row");
    planeColorRow.appendChild(el("label", null, "Back Color"));
    planeColorRow.appendChild(
      swatchButton(pl.color, "Back Color", v => { pl.color = v; }));
    planeColorRow.appendChild(
      checkRow("AutoYZ", props.autoYZ, v => { props.autoYZ = v; }));
    pRight.appendChild(planeColorRow);
    pRight.appendChild(selectRow("Gridline Style",
      opts(["Solid","Dash","Dot","DashDot","DashDotDot"]), pl.gridStyle,
      v => { pl.gridStyle = v; }));
    const gridRow = inputRow("Gridline Width", "number", pl.gridWidth,
      {min:1,max:10},
      inp => num(inp, v => {
        pl.gridWidth = Math.max(1, Math.min(10, v)); }));
    gridRow.appendChild(
      swatchButton(pl.gridColor, "Gridline Color",
        v => { pl.gridColor = v; }));
    pRight.appendChild(gridRow);

    // ---- Cursor page (page2) ----
    const cLeft = col(pages.Cursor), cRight = col(pages.Cursor);
    const cursorGroup = el("fieldset", "ag3d-group");
    cursorGroup.appendChild(el("legend", null, "Cursor"));
    for (const name of ["X","Z","Add"]) {
      const c = props.cursors[name];
      const row = el("div", "ag3d-row");
      const lab = el("label", null, name + " Cursor");
      lab.style.flex = "0 0 58px";
      row.appendChild(lab);
      const box = el("input"); box.type = "checkbox";
      box.checked = c.visible;
      box.addEventListener("change", () => { c.visible = box.checked; });
      row.appendChild(box);
      row.appendChild(el("span", null, "Visible"));
      const sel = el("select");
      for (const o of ["Solid","Dash","Dot","DashDot","DashDotDot"]) {
        const opt = el("option", null, o); opt.value = o;
        if (o === c.style) opt.selected = true;
        sel.appendChild(opt);
      }
      sel.addEventListener("change", () => { c.style = sel.value; });
      row.appendChild(sel);
      cursorGroup.appendChild(row);
    }
    cLeft.appendChild(cursorGroup);
    const graphInfoRow = above(inputRow("Graph Information", "text",
      props.graphInfo, {}, inp => { props.graphInfo = inp.value; }));
    cLeft.appendChild(graphInfoRow);
    const cursorInfoRow = checkRow("Cursor info.", props.cursorInfo,
      v => { props.cursorInfo = v; });
    const cursorInfoBox = cursorInfoRow.querySelector("input");
    const markCursorInfo = () => {
      props.cursorInfo = true;
      cursorInfoBox.checked = true;
    };
    cRight.appendChild(row2(cursorInfoRow,
      checkRow("ViewAllData", props.viewAllData, v => {
        props.viewAllData = v;
        if (v) markCursorInfo();
      })));
    const itemGroup = el("fieldset", "ag3d-group");
    const itemDefs = [["indices","Cursor Indices"],
      ["values","Cursor Values"],
      ["deltaMax","DeltaMaximumValue Class"],
      ["deltaMin","DeltaMinimumValue Class"],
      ["maximum","Maximum Value"],["minimum","MinimumValue"],
      ["reverberation","ReverberationTime"]];
    for (const [key, label] of itemDefs)
      itemGroup.appendChild(checkRow(label, props.cursorItems[key],
        v => { props.cursorItems[key] = v; if (v) markCursorInfo(); }));
    cRight.appendChild(itemGroup);
    cRight.appendChild(checkRow("View Graph Information",
      props.graphInfoVisible, v => { props.graphInfoVisible = v; }));
    cRight.appendChild(buttonRow([["Graph Information Edit", () => {
      const inp = graphInfoRow.querySelector("input");
      inp.focus(); inp.select();
    }]]));
    cRight.appendChild(inputRow("CursorInfo Width", "number",
      props.cursorInfoWidth, {min:1,max:10},
      inp => num(inp, v => {
        props.cursorInfoWidth = Math.max(1, Math.min(10, v)); })));
    cRight.appendChild(checkRow("Show Cursor Info. Automatically",
      props.autoCursorView, v => { props.autoCursorView = v; }));

    // ---- Color page (page3): six buttons left, five right --
    const colLeft = col(pages.Color), colRight = col(pages.Color);
    const colorDefs = [["controlBack","Control Back Color"],
      ["graphBack","Graph Back Color"],["graphLine","Graph Line Color"],
      ["xCursor","X Cursor Color"],["yCursor","Y Cursor Color"],
      ["addCursor","Add Cursor Color"],["titleFont","Title Font Color"],
      ["title1Font","Title1 Font Color"],["xAxisFont","XAxis Font Color"],
      ["yAxisFont","YAxis Font Color"],["zAxisFont","ZAxis Font Color"]];
    colorDefs.forEach(([key, label], idx) => {
      const b = colorButton(label, props.colors[key], v => {
        props.colors[key] = v; applyColors();
      });
      (idx < 6 ? colLeft : colRight).appendChild(b);
    });
    colRight.appendChild(selectRow("Color Map",
      opts(COLOR_MAP_NAMES), props.colorMap,
      v => { props.colorMap = v; applyColorTable(); }));

    for (const k in pages) panelEl.appendChild(pages[k]);

    // ---- Footer: OK / Cancel / Apply (original captions) ----
    const foot = el("div", "ag3d-foot");
    const okBtn = el("button", null, "OK");
    const cancelBtn = el("button", null, "Cancel");
    const applyBtn = el("button", null, "Apply");
    for (const b of [okBtn, cancelBtn, applyBtn]) b.type = "button";
    const updateApply = () => { applyBtn.disabled = !sheetState.dirty; };
    okBtn.addEventListener("click", () => {
      takeSnapshot(); saveState(); close();
      updateWordGraphPicture();
    });
    cancelBtn.addEventListener("click", () => cancel());
    applyBtn.addEventListener("click", () => {
      takeSnapshot(); saveState(); updateApply();
      updateWordGraphPicture();
    });
    foot.appendChild(okBtn);
    foot.appendChild(cancelBtn);
    foot.appendChild(applyBtn);
    panelEl.appendChild(foot);
    document.body.appendChild(panelEl);
    const markDirty = e => {
      if (e.target.closest(".ag3d-foot")
          || e.target.closest(".ag3d-tabs")
          || e.target.closest(".ag3d-head")
          || e.target.closest(".ag3d-help")) return;
      if (!sheetState.dirty) {
        sheetState.dirty = true;
        updateApply();
      }
    };
    panelEl.addEventListener("input", markDirty);
    panelEl.addEventListener("change", markDirty);
    panelEl.addEventListener("click", markDirty);
    const open = page => {
      if (!sheetState.open && !sheetState.rebuilding)
        takeSnapshot();
      sheetState.rebuilding = false;
      sheetState.open = true;
      panelEl.style.display = "block";
      showPage(page || sheetState.page);
      updateApply();
    };
    const close = () => {
      sheetState.open = false;
      panelEl.style.display = "none";
    };
    const cancel = () => {
      restoreSnapshot();
      rebuildSheet(sheetState.page);
      if (sheetApi) sheetApi.close();
    };
    closeBtn.addEventListener("click", cancel);
    showPage(sheetState.page);
    updateApply();
    return { open, close, cancel, showPage };
  }

  // ---- Init --------------------------------------------------
  function makeProgram(vsSrc, fsSrc) {
    const sh = (type, src) => {
      const s = gl.createShader(type);
      gl.shaderSource(s, src); gl.compileShader(s); return s;
    };
    const p = gl.createProgram();
    gl.attachShader(p, sh(gl.VERTEX_SHADER, vsSrc));
    gl.attachShader(p, sh(gl.FRAGMENT_SHADER, fsSrc));
    gl.linkProgram(p);
    return p;
  }
  function init() {
    canvas = document.getElementById("gl");
    gl = canvas.getContext("webgl2",
      { preserveDrawingBuffer: true, antialias: true });
    if (!gl) { document.body.textContent = "WebGL2 not available"; return; }
    prog = makeProgram(
      "#version 300 es\nlayout(location=0) in vec3 p;\n"
      + "layout(location=1) in vec4 c;\n"
      + "layout(location=2) in vec4 inf;\n"
      + "uniform mat4 m;\nout vec4 vc;\nout vec4 vi;\n"
      + "void main(){ vc=c; vi=inf; gl_Position=m*vec4(p,1.0); }",
      // Color ramp in the fragment shader: Color Flat
      // quantizes the height fraction per pixel into discrete
      // bands (DLL band texture, GL_NEAREST), Smooth keeps
      // the continuous ramp. No contour lines are drawn.
      "#version 300 es\nprecision mediump float;\n"
      + "in vec4 vc;\nin vec4 vi;\nout vec4 o;\n"
      // Default: DLL ramp formula. Jet / Turbo / Gist
      // Earth / Viridis / Inferno: 100x1 texture of the
      // sampled matplotlib
      // entries, linear between texel centers (u maps
      // t=0..1 onto entry 0..99 exactly).
      + "uniform sampler2D u_cmap;\n"
      + "uniform int u_cmap_use;\n"
      + "vec3 ramp(float t){ float x=clamp(t,0.,1.);\n"
      + " if(u_cmap_use!=0)\n"
      + "  return texture(u_cmap,"
      + "vec2((x*99.+0.5)/100.,0.5)).rgb;\n"
      + " return clamp(vec3(1.5-abs(4.*x-3.),"
      + "1.5-abs(4.*x-2.),1.5-abs(4.*x-1.)),0.,1.); }\n"
      + "void main(){\n"
      + " if(vi.z>0.5){ float t=clamp(vi.x,0.,1.);\n"
      + "  if(vi.y>1.5) t=(min(vi.y-1.,floor(t*vi.y))+0.5)/vi.y;\n"
      + "  o=vec4(min(ramp(t)*vi.w,vec3(1.)),vc.a); }\n"
      + " else o=vc; }");
    mvpLoc = gl.getUniformLocation(prog, "m");
    cmapLoc = gl.getUniformLocation(prog, "u_cmap");
    cmapUseLoc = gl.getUniformLocation(prog, "u_cmap_use");
    for (const name in COLOR_MAP_TABLES) {
      const data = new Uint8Array(100 * 4);
      COLOR_MAP_TABLES[name].forEach((rgb, i) => {
        data[i * 4] = rgb[0]; data[i * 4 + 1] = rgb[1];
        data[i * 4 + 2] = rgb[2]; data[i * 4 + 3] = 255;
      });
      const tex = gl.createTexture();
      gl.bindTexture(gl.TEXTURE_2D, tex);
      gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_S,
        gl.CLAMP_TO_EDGE);
      gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_T,
        gl.CLAMP_TO_EDGE);
      gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MAG_FILTER,
        gl.LINEAR);
      gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MIN_FILTER,
        gl.LINEAR);
      gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, 100, 1, 0,
        gl.RGBA, gl.UNSIGNED_BYTE, data);
      cmapTex[name] = tex;
    }
    texProg = makeProgram(
      "#version 300 es\nlayout(location=0) in vec3 p;\n"
      + "layout(location=1) in vec2 uv;\nout vec2 vuv;\n"
      + "void main(){ vuv=uv; gl_Position=vec4(p,1.0); }",
      "#version 300 es\nprecision mediump float;\nin vec2 vuv;\n"
      + "uniform sampler2D tex;\nuniform float alpha;\nout vec4 o;\n"
      + "void main(){ vec4 c=texture(tex,vuv);"
      + " o=vec4(c.rgb, c.a*alpha); }");
    texLoc = gl.getUniformLocation(texProg, "tex");
    texAlphaLoc = gl.getUniformLocation(texProg, "alpha");

    const restored = loadSavedState();
    const titleEl = document.getElementById("title");
    if (!restored && titleEl && titleEl.textContent.trim())
      props.title = titleEl.textContent.trim();
    const subEl = document.getElementById("subtitle");
    if (!restored && subEl && subEl.textContent.trim())
      props.subtitle = subEl.textContent.trim();
    applyTitle(); applyColors(); applyColorTable();
    applyAntialiasing();
    ensureSplitLayout();
    sheetApi = buildPropertySheet(); const sheet = sheetApi;
    canvas.addEventListener("contextmenu", e => {
      e.preventDefault();
      if (mode2d) { open2dSheet(); return; }
      let page = "Function";
      for (const panel of lastPanels) {
        if (panel.hidden || !panel.quad) continue;
        // Point-in-quad test (two triangles).
        const q=panel.quad, x=e.offsetX, y=e.offsetY;
        const tri=(a,b,c)=>{
          const d=(b[1]-c[1])*(a[0]-c[0])+(c[0]-b[0])*(a[1]-c[1]);
          if(!d) return false;
          const u=((b[1]-c[1])*(x-c[0])+(c[0]-b[0])*(y-c[1]))/d;
          const v=((c[1]-a[1])*(x-c[0])+(a[0]-c[0])*(y-c[1]))/d;
          return u>=0&&v>=0&&u+v<=1;
        };
        if (tri(q[0],q[1],q[2])||tri(q[0],q[2],q[3])) {
          page = panel.name+"Axis"; break;
        }
      }
      openPropertySheet(page);
    });

    const resize = () => {
      const dpr = Math.min(3,
        (typeof devicePixelRatio !== "undefined"
         && devicePixelRatio) || 1);
      const bw = Math.max(1, Math.round(
        canvas.clientWidth * dpr));
      const bh = Math.max(1, Math.round(
        canvas.clientHeight * dpr));
      // Assigning width/height clears the drawing buffer
      // even when unchanged; only resize on a real change.
      if (canvas.width !== bw) canvas.width = bw;
      if (canvas.height !== bh) canvas.height = bh;
    };
    new ResizeObserver(resize).observe(canvas); resize();
    let dragging = false, lx = 0, ly = 0;
    canvas.addEventListener("pointerdown", e => {
      if (e.button !== 0) return;
      try { canvas.setPointerCapture(e.pointerId); } catch (err) {}
      if (e.ctrlKey || props.transformMode==="Picking") {
        pick(e.offsetX, e.offsetY); dragging = "pick";
      }
      else { dragging = true; lx = e.clientX; ly = e.clientY; }
      canvas.focus();
    });
    canvas.addEventListener("pointermove", e => {
      if (dragging === "pick") {
        if (e.ctrlKey || props.transformMode==="Picking")
          pick(e.offsetX, e.offsetY);
        return;
      }
      if (!dragging) return;
      if (props.transformMode==="Translation") {
        panX += (e.clientX-lx)*0.003; panY -= (e.clientY-ly)*0.003;
      } else if (props.transformMode==="Zoom"
          || props.transformMode==="ZoomWindow") {
        zoom = Math.max(0.3, Math.min(4, zoom*(1-(e.clientY-ly)*0.005)));
      } else {
        azimuth -= (e.clientX - lx) * 0.4;
        elevation = Math.max(-90, Math.min(90,
          elevation + (e.clientY - ly) * 0.4));
      }
      lx = e.clientX; ly = e.clientY;
    });
    canvas.addEventListener("pointerup", e => {
      dragging = false;
      if (e.button === 2) openPropertySheet("Function");
    });
    canvas.addEventListener("wheel", e => {
      e.preventDefault();
      zoom = Math.max(0.3, Math.min(4, zoom * (e.deltaY < 0 ? 1.1 : 0.9)));
    }, { passive: false });
    canvas.tabIndex = 0;
    canvas.addEventListener("keydown", e => {
      const step = (e.shiftKey || e.ctrlKey) ? 10 : 1;
      if (e.code === "Space") {
        e.preventDefault();
        if (!paused) { paused = true; pauseStart = performance.now(); }
        else { paused = false; pauseAccum += performance.now() - pauseStart; }
      } else if (e.key === "f" || e.key === "F") {
        externalData = null;
        functionMode = !functionMode;
      } else if (e.key.startsWith("Arrow")) {
        e.preventDefault();
        if (!cursor) cursor = { i: 40, j: 40 };
        if (e.key === "ArrowLeft") cursor.i -= step;
        if (e.key === "ArrowRight") cursor.i += step;
        if (e.key === "ArrowUp") cursor.j += step;
        if (e.key === "ArrowDown") cursor.j -= step;
        cursor.i = Math.max(0, Math.min(NX - 1, cursor.i));
        cursor.j = Math.max(0, Math.min(NZ - 1, cursor.j));
      }
    });
    // NVHLab workbook: replace the demo / restored surface
    // with the embedded payload. This call was missing, so
    // the object showed the previous saved graph instead.
    // Retry a few times: custom XML parts can lag behind
    // Office.onReady on first open.
    let payloadTries = 0;
    const tryPayload = () => {
      loadNvhlabPayload(ok => {
        if (ok) {
          applyTitle(); applyColors(); applyColorTable();
          applyAntialiasing();
          watchWordPictureSelection();
          syncWordSelection();
        } else if (++payloadTries < 5) {
          setTimeout(tryPayload, 700);
        }
      });
    };
    watchWordPictureSelection();
    tryPayload();
    startTime = performance.now();
    requestAnimationFrame(draw);
  }
  const api = {
    init, showWaveDemo,
    canvas: () => (mode2d && overlay2d) ? overlay2d
                                        : canvas,
    properties: () => props,
    currentObjectId, tagInsertedSnapshot,
    snapshotPngBase64,
    // Pure-logic hooks for headless tests.
    _test: { convertValue, formatTick, formatRef, niceRange,
             manualTicks, computePanels, computeLayout,
             axisArrowGeometry, arrowMetrics, acousticWeighting,
             props, planeTextureCorners, planeTextureUV,
             planeTextureAlpha, planeTextureVisible,
             anyPlaneTexture, planeTex,
             serializeState, applySavedState, mergeProps,
             buildBuffer, computeHeights, yFraction, yAxisTitle,
             yAxisTicks, onYScaleChange, yUnitLabels,
             yCanon, GRAPH_TYPES, migrateGraphType,
             COLOR_MAP_NAMES, COLOR_MAP_TABLES, colorMapRgb,
             colorFor,
             encodePlaneImage,
             restorePlaneImages,
             getWaves: () => waves.map(w => Object.assign({}, w)),
             getWaveClock: () => waveClock,
             getSurfRange: () => ({ lo: surfLo, hi: surfHi }),
             colorFor, vertexLight, computeEyeNormals,
             alphaOfItem: item => (item && item.blending
               ? Math.max(0, Math.min(255,
                   item.alpha == null ? 125 : item.alpha)) / 255
               : 1),
             vertex,
             setFunctionMode: v => { functionMode = !!v; },
             getFunctionMode: () => functionMode,
             getYRange: () => ({ lo: yLo, hi: yHi, ticks: yTicks }),
             loadSavedState, saveState, SETTINGS_KEY,
             applyNvhlabPayload, showWaveDemo,
             payloadFromXml,
             loadNvhlabPayload, inOffice,
             collectNvhlabPayloads, showNvhlabPayload,
             showNvhlabPayloadById, pictureTagId,
             syncWordSelection, watchWordPictureSelection,
             currentObjectId,
             getNvhlabPayloads: () => nvhlabPayloads,
             getNvhlabPayloadIndex: () =>
               nvhlabPayloadIndex,
             getExternalData: () => externalData,
             apply2dPayload,
             getMode2d: () => mode2d,
             getData2d: () => data2d,
             getView2d: () => view2d,
             openPropertySheet, open2dSheet,
             getProps2d: () => props2d,
             autoRange2d, autoView2d, fingerprint2d,
             resolveSavedView2d, clampSavedViewX,
             settings2dKey, reportAspect,
             updateWordGraphPicture, flush2dSheetEdits,
             sanitizeProps2d, recompute2d,
             effXScale2d, effYScale2d, seriesStyle2d,
             formatAxis2d,
             resetView2d, draw2d, fitText2d, tickStep,
             formatValue, pngWithDpi,
             renderSnapshotCanvas, snapshotPngBase64,
             ensureSplitLayout, updateCursorSplit,
             cursorPaneBlocks2d, cursorPaneBlocks3d,
             cursorBlocksHtml, clampSplitWidth,
             getSplitState: () => ({
               pane: cursorPaneEl, split: cursorSplitEl,
               status: statusBarEl,
               manualWidth: splitManualWidth }),
             getHeights: () => heights }
  };
  if (typeof window !== "undefined") window.ActiveGL3D = api;
  if (typeof module !== "undefined" && module.exports)
    module.exports = api;
})();
