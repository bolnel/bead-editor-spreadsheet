/* =========================================================
   PATTERN SYSTEM - BEAD PATTERN TOOLKIT
   Pattern   = visual grid (rows 1..PATTERN_HEIGHT, all columns)
   Cylinder  = visual grid (rows 1..CYLINDER_HEIGHT, all columns)
   Palette   = dataset: Color / Letter / Bead Count / Color ID /
               Swapper / Delica count
   NOTE: pure white (#ffffff) is treated as "empty cell".
         If a pattern uses white beads, use #fefefe instead.
   ========================================================= */


/* =========================================================
   CONFIG
   ========================================================= */

const PATTERN_SHEET = "Pattern";
const CYLINDER_SHEET = "Cylinder";
const PALETTE_SHEET = "Palette";

const PATTERN_HEIGHT = 26;       // rows 1..N used in Pattern
const CYLINDER_HEIGHT = 26;      // rows 1..N used in Cylinder
const CYLINDER_MIDDLE_COL = 60;  // column marked in red on Cylinder

const GRID_COLOR = "gray";
const MIDDLE_COLOR = "red";
const CELL_WIDTH = 17;           // px, column width on a new Cylinder tab
const CELL_HEIGHT = 15;          // px, row height on a new Cylinder tab
const EMPTY_COLOR = "#ffffff";

// Palette header names (lowercase, matched case-insensitively)
const PALETTE_HEADERS = {
  color: "color",
  letter: "letter",
  beads: "bead count",
  delica: "delica count",
  swapper: "swapper"
};


/* =========================================================
   HELPERS
   ========================================================= */

function ss_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

// Lowercase, 6-digit hex
function normColor_(c) {
  c = String(c || "").trim().toLowerCase();
  if (/^#[0-9a-f]{3}$/.test(c)) {
    c = "#" + c[1] + c[1] + c[2] + c[2] + c[3] + c[3];
  }
  return c;
}

function isEmpty_(c) {
  const n = normColor_(c);
  return n === "" || n === EMPTY_COLOR;
}

function isDark_(hex) {
  const c = normColor_(hex).replace("#", "");
  const r = parseInt(c.substring(0, 2), 16);
  const g = parseInt(c.substring(2, 4), 16);
  const b = parseInt(c.substring(4, 6), 16);
  return 0.299 * r + 0.587 * g + 0.114 * b < 140;
}

// A, B, ... Z, AA, AB, ... (no duplicate letters after 26 colors)
function letterFor_(index) {
  let n = index + 1;
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

// Returns the grid ranges of Pattern (required) and Cylinder (if it exists)
function getGrids_() {
  const defs = [
    [PATTERN_SHEET, PATTERN_HEIGHT, true],
    [CYLINDER_SHEET, CYLINDER_HEIGHT, false]
  ];
  const grids = [];

  for (const [name, height, required] of defs) {
    const sheet = ss_().getSheetByName(name);
    if (!sheet) {
      if (required) throw new Error("Tab '" + name + "' not found.");
      continue;
    }
    const rows = Math.min(height, sheet.getMaxRows());
    grids.push({
      name: name,
      sheet: sheet,
      range: sheet.getRange(1, 1, rows, sheet.getMaxColumns())
    });
  }
  return grids;
}

// Finds Palette columns by header name. keys = list of PALETTE_HEADERS keys
function paletteLayout_(keys) {
  const sheet = ss_().getSheetByName(PALETTE_SHEET);
  if (!sheet) throw new Error("Tab '" + PALETTE_SHEET + "' not found.");

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(h => String(h).trim().toLowerCase());

  const cols = {};
  const missing = [];

  for (const key of keys) {
    const idx = headers.indexOf(PALETTE_HEADERS[key]);
    if (idx === -1) missing.push(PALETTE_HEADERS[key]);
    else cols[key] = idx + 1;
  }
  if (missing.length) {
    throw new Error("Palette headers not found in row 1: " + missing.join(", "));
  }

  // Color cells hold only backgrounds, so read all rows, not getLastRow()
  return { sheet: sheet, cols: cols, rows: sheet.getMaxRows() - 1 };
}

// Normalized Palette colors, trimmed to the last row that has a color
function paletteColors_(p) {
  const all = p.sheet.getRange(2, p.cols.color, p.rows, 1)
    .getBackgrounds().flat().map(normColor_);
  const n = all.reduce((m, c, i) => (isEmpty_(c) ? m : i + 1), 0);
  return { colors: all.slice(0, n), n: n };
}

function markMiddleColumn_(sheet) {
  if (sheet.getMaxColumns() < CYLINDER_MIDDLE_COL) return;
  const rows = Math.min(CYLINDER_HEIGHT, sheet.getMaxRows());
  sheet.getRange(1, CYLINDER_MIDDLE_COL, rows, 1)
    .setBorder(true, true, true, true, true, true,
      MIDDLE_COLOR, SpreadsheetApp.BorderStyle.SOLID);
}

// Clears text only (keeps colors and borders) - used by the pipeline
function clearPatternContent_() {
  getGrids_().forEach(g => g.range.clearContent());
}


/* =========================================================
   MAIN PIPELINE
   Runs full rebuild: grids -> Palette -> grids
   ========================================================= */

function countAddLetters() {
  clearPatternContent_();  // reset text (borders stay)
  countColors();           // Pattern -> Bead Count, Cylinder -> Delica count
  addPaletteLetters();     // assign letters based on counts
  lettersToPattern();      // render letters into Pattern and Cylinder
}


/* =========================================================
   GRID TOOLS (Pattern + Cylinder)
   ========================================================= */

// Applies 5x5 grid borders to Pattern and Cylinder
function setFiveByFiveGrid() {
  for (const g of getGrids_()) {
    const rows = g.range.getNumRows();
    const cols = g.range.getNumColumns();

    g.range.setBorder(false, false, false, false, false, false);

    for (let r = 5; r <= rows; r += 5) {
      g.sheet.getRange(r, 1, 1, cols)
        .setBorder(null, null, true, null, null, null,
          GRID_COLOR, SpreadsheetApp.BorderStyle.SOLID);
    }

    for (let c = 5; c <= cols; c += 5) {
      g.sheet.getRange(1, c, rows, 1)
        .setBorder(null, null, null, true, null, null,
          GRID_COLOR, SpreadsheetApp.BorderStyle.SOLID);
    }
  }
}

// Clears all text AND all borders in Pattern and Cylinder (keeps colors)
function clearAllPatternText() {
  for (const g of getGrids_()) {
    g.range.clearContent();
    g.range.setBorder(false, false, false, false, false, false);
  }
}


/* =========================================================
   PALETTE CREATION / MANAGEMENT
   ========================================================= */

// Scans Pattern and Cylinder, appends new unique colors to Palette
function populatePalette() {
  const p = paletteLayout_(["color"]);
  const existing = p.sheet.getRange(2, p.cols.color, p.rows, 1)
    .getBackgrounds().flat().map(normColor_);

  const known = new Set();
  let last = -1;
  existing.forEach((c, i) => {
    if (!isEmpty_(c)) {
      known.add(c);
      last = i;
    }
  });

  const found = [];
  for (const g of getGrids_()) {
    for (const row of g.range.getBackgrounds()) {
      for (const color of row) {
        const c = normColor_(color);
        if (isEmpty_(c) || known.has(c)) continue;
        known.add(c);
        found.push([c]);
      }
    }
  }
  if (!found.length) return;

  const startRow = last + 3; // first row after the last used color
  const missingRows = startRow + found.length - 1 - p.sheet.getMaxRows();
  if (missingRows > 0) p.sheet.insertRowsAfter(p.sheet.getMaxRows(), missingRows);

  p.sheet.getRange(startRow, p.cols.color, found.length, 1).setBackgrounds(found);
}

// Pattern counts -> "Bead Count", Cylinder counts -> "Delica count"
function countColors() {
  const p = paletteLayout_(["color", "beads", "delica"]);
  const { colors, n } = paletteColors_(p);
  if (!n) return;

  for (const g of getGrids_()) {
    const counts = new Map();
    for (const row of g.range.getBackgrounds()) {
      for (const color of row) {
        const c = normColor_(color);
        if (isEmpty_(c)) continue;
        counts.set(c, (counts.get(c) || 0) + 1);
      }
    }

    // one output row per Palette row, so counts stay aligned
    const seen = new Set();
    const out = colors.map(c => {
      if (isEmpty_(c) || seen.has(c)) return [""];
      seen.add(c);
      return [counts.get(c) || ""];
    });

    const key = g.name === CYLINDER_SHEET ? "delica" : "beads";
    p.sheet.getRange(2, p.cols[key], n, 1).setValues(out);
  }
}

// Assigns letters to Palette rows used in Pattern OR Cylinder
function addPaletteLetters() {
  const p = paletteLayout_(["color", "letter", "beads", "delica"]);
  const { colors, n } = paletteColors_(p);
  if (!n) return;

  const beads = p.sheet.getRange(2, p.cols.beads, n, 1).getValues().flat();
  const delica = p.sheet.getRange(2, p.cols.delica, n, 1).getValues().flat();

  const seen = new Set();
  let idx = 0;

  const out = colors.map((c, i) => {
    const used = Number(beads[i]) > 0 || Number(delica[i]) > 0;
    if (isEmpty_(c) || seen.has(c) || !used) return [""];
    seen.add(c);
    return [letterFor_(idx++)];
  });

  p.sheet.getRange(2, p.cols.letter, n, 1).setValues(out);
}


/* =========================================================
   PATTERN RENDERING
   ========================================================= */

// Writes Palette letters into Pattern and Cylinder by background match
// Auto-contrast font (white on dark backgrounds)
function lettersToPattern() {
  const p = paletteLayout_(["color", "letter"]);
  const { colors, n } = paletteColors_(p);
  if (!n) return;

  const letters = p.sheet.getRange(2, p.cols.letter, n, 1).getValues().flat();

  const map = new Map();
  colors.forEach((c, i) => {
    if (!isEmpty_(c) && letters[i] !== "" && !map.has(c)) {
      map.set(c, String(letters[i]));
    }
  });

  for (const g of getGrids_()) {
    const bgs = g.range.getBackgrounds();
    const vals = g.range.getValues();
    const fonts = g.range.getFontColors();

    for (let r = 0; r < bgs.length; r++) {
      for (let c = 0; c < bgs[r].length; c++) {
        const key = normColor_(bgs[r][c]);
        const letter = map.get(key);
        if (letter === undefined) continue;

        vals[r][c] = letter;
        fonts[r][c] = isDark_(key) ? "#ffffff" : "#000000";
      }
    }

    g.range.setValues(vals);
    g.range.setFontColors(fonts);
  }
}


/* =========================================================
   COLOR SWAPPING
   Palette: "Color" cell + "Swapper" cell (both background-only)
   ========================================================= */

// Replaces Color -> Swapper in Pattern, Cylinder and Palette
function swapColors() {
  const p = paletteLayout_(["color", "swapper"]);

  const colorRange = p.sheet.getRange(2, p.cols.color, p.rows, 1);
  const swapRange = p.sheet.getRange(2, p.cols.swapper, p.rows, 1);
  const colorBg = colorRange.getBackgrounds();
  const swapBg = swapRange.getBackgrounds();

  const map = new Map(); // oldHex -> newHex

  for (let i = 0; i < p.rows; i++) {
    const oldC = normColor_(colorBg[i][0]);
    const newC = normColor_(swapBg[i][0]);

    // ignore empty/white Swapper cells and unchanged colors
    if (isEmpty_(oldC) || isEmpty_(newC) || oldC === newC) continue;

    map.set(oldC, newC);
    colorBg[i][0] = newC;          // Palette now shows the new color
    swapBg[i][0] = EMPTY_COLOR;    // clear the Swapper cell
  }

  if (!map.size) {
    ss_().toast("No swaps found. Fill the Swapper column with colors.", "Swap colors");
    return;
  }

  for (const g of getGrids_()) {
    const bgs = g.range.getBackgrounds();
    const vals = g.range.getValues();
    const fonts = g.range.getFontColors();

    for (let r = 0; r < bgs.length; r++) {
      for (let c = 0; c < bgs[r].length; c++) {
        const newC = map.get(normColor_(bgs[r][c]));
        if (!newC) continue;

        bgs[r][c] = newC;
        if (vals[r][c] !== "") {
          fonts[r][c] = isDark_(newC) ? "#ffffff" : "#000000";
        }
      }
    }

    g.range.setBackgrounds(bgs);
    g.range.setFontColors(fonts);
  }

  colorRange.setBackgrounds(colorBg);
  swapRange.setBackgrounds(swapBg);

  ss_().toast(map.size + " color(s) swapped.", "Swap colors");
}


/* =========================================================
   CYLINDER-SPECIFIC
   ========================================================= */

// Creates Cylinder (copy of Pattern, placed to its right, 15x17 px cells) if missing,
// copies Pattern background colors, marks the middle column in red
function copySetMiddle() {
  const ss = ss_();
  const pattern = ss.getSheetByName(PATTERN_SHEET);
  if (!pattern) throw new Error("Tab '" + PATTERN_SHEET + "' not found.");

  let cyl = ss.getSheetByName(CYLINDER_SHEET);

  if (!cyl) {
    cyl = pattern.copyTo(ss).setName(CYLINDER_SHEET);
    ss.setActiveSheet(cyl);
    ss.moveActiveSheet(pattern.getIndex() + 1);
    // start clean: only colors should come from Pattern
    cyl.getRange(1, 1, Math.min(CYLINDER_HEIGHT, cyl.getMaxRows()), cyl.getMaxColumns())
      .clearContent();

    // cell size: 15px wide columns, 17px tall rows
    cyl.setColumnWidths(1, cyl.getMaxColumns(), CELL_WIDTH);
    cyl.setRowHeights(1, Math.min(CYLINDER_HEIGHT, cyl.getMaxRows()), CELL_HEIGHT);
  }

  const rows = Math.min(PATTERN_HEIGHT, CYLINDER_HEIGHT);
  const cols = pattern.getMaxColumns();

  if (cyl.getMaxRows() < rows) cyl.insertRowsAfter(cyl.getMaxRows(), rows - cyl.getMaxRows());
  if (cyl.getMaxColumns() < cols) cyl.insertColumnsAfter(cyl.getMaxColumns(), cols - cyl.getMaxColumns());

  const bgs = pattern.getRange(1, 1, rows, cols).getBackgrounds();
  cyl.getRange(1, 1, rows, cols).setBackgrounds(bgs);

  markMiddleColumn_(cyl);
}

// Row below the Cylinder grid: column numbers, every 5th one bold
function countCylinderColumns() {
  const sheet = ss_().getSheetByName(CYLINDER_SHEET);
  if (!sheet) {
    throw new Error("Tab '" + CYLINDER_SHEET + "' not found. Run 'Copy from Pattern' first.");
  }

  const row = CYLINDER_HEIGHT + 1;
  if (sheet.getMaxRows() < row) {
    sheet.insertRowsAfter(sheet.getMaxRows(), row - sheet.getMaxRows());
  }

  const cols = sheet.getMaxColumns();
  const range = sheet.getRange(row, 1, 1, cols);
  range.clear();

  const nums = [];
  const weights = [];
  for (let c = 1; c <= cols; c++) {
    nums.push(c);
    weights.push(c % 5 === 0 ? "bold" : "normal");
  }

  range.setValues([nums]);
  range.setFontWeights([weights]);
}


/* =========================================================
   MENU SYSTEM
   ========================================================= */

function onOpen() {
  const ui = SpreadsheetApp.getUi();

  ui.createMenu("Bead pattern")

    // TOP-LEVEL ACTIONS
    .addItem("Count beads + letters to pattern", "countAddLetters")
    .addItem("Populate palette from pattern", "populatePalette")
    .addItem("Clear pattern text", "clearAllPatternText")
    .addItem("Swap colors", "swapColors")

    // CYLINDER
    .addSubMenu(
      ui.createMenu("Cylinder-specific")
        .addItem("Copy from Pattern", "copySetMiddle")
        .addItem("Count columns", "countCylinderColumns")
    )

    // TOOLS (ADVANCED / ATOMIC)
    .addSubMenu(
      ui.createMenu("Tools")
        .addItem("Set grid (5x5)", "setFiveByFiveGrid")
        .addItem("Count colors", "countColors")
        .addItem("Add palette letters", "addPaletteLetters")
        .addItem("Render letters → Pattern", "lettersToPattern")
    )

    .addToUi();
}
