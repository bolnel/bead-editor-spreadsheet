
/* =========================================================
   PATTERN SYSTEM - BEAD PATTERN TOOLKIT
   Pattern = visual grid (A1:DP26)
   Palette = structured dataset (Color / Letter / Count)
   ========================================================= */


/* =========================================================
   MAIN PIPELINE
   Runs full rebuild: Pattern → Palette → Pattern
   ========================================================= */

// Full rebuild pipeline: clears Pattern, counts colors, assigns letters, renders pattern
function countAddLetters() {
  clearAllPatternText(); // reset Pattern before recalculation
  countColors();         // count colors from Pattern into Palette
  addPaletteLetters();   // assign letters based on counts
  lettersToPattern();    // render letters back into Pattern
}


/* =========================================================
   PATTERN GRID TOOLS
   ========================================================= */

// Applies bold 5x5 grid borders for visual structure
function setFiveByFiveGrid() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Pattern");

  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  const borderColor = "gray";

  sheet.getRange(1, 1, lastRow, lastColumn)
    .setBorder(false, false, false, false, false, false);

  for (let i = 5; i <= lastRow; i += 5) {
    sheet.getRange(i, 1, 1, lastColumn)
      .setBorder(false, false, true, false, false, false, borderColor);
  }

  for (let col = 5; col <= lastColumn; col += 5) {
    sheet.getRange(1, col, lastRow, 1)
      .setBorder(null, null, null, true, null, null, borderColor);
  }
}

// Clears all text in Pattern grid (keeps formatting/colors)
function clearAllPatternText() {
  SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName("Pattern")
    .getRange("A1:DP26")
    .clearContent();
}


/* =========================================================
   PALETTE CREATION / MANAGEMENT
   ========================================================= */

// Scans Pattern and appends new unique colors into Palette
function populatePalette() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const patternSheet = ss.getSheetByName("Pattern");
  const paletteSheet = ss.getSheetByName("Palette");

  const patternColors = patternSheet.getRange("A1:DP26").getBackgrounds();

  const colorBackgrounds = paletteSheet.getRange("A2:A").getBackgrounds().flat();

  const existingSet = new Set();
  let startRow = 2;

  for (let i = 0; i < colorBackgrounds.length; i++) {
    if (colorBackgrounds[i] === "#ffffff") {
      startRow = i + 2;
      break;
    }
    existingSet.add(colorBackgrounds[i]);
    startRow = i + 3;
  }

  const newColors = [];

  for (const row of patternColors) {
    for (const color of row) {
      if (!existingSet.has(color)) {
        existingSet.add(color);
        newColors.push([color]);
      }
    }
  }

  if (newColors.length > 0) {
    const range = paletteSheet.getRange(startRow, 1, newColors.length, 1);

    range.setValues(newColors.map(() => [""]));
    range.setBackgrounds(newColors);
  }
}

// Counts how many times each Palette color appears in Pattern
function countColors() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const patternSheet = ss.getSheetByName("Pattern");
  const paletteSheet = ss.getSheetByName("Palette");

  const patternColors = patternSheet.getRange("A1:DP26").getBackgrounds();

  const counts = new Map();

  for (const row of patternColors) {
    for (const color of row) {
      if (!color) continue;
      counts.set(color, (counts.get(color) || 0) + 1);
    }
  }

  const colorColumn = paletteSheet.getRange("A2:A").getBackgrounds().flat();

  const seen = new Set();
  const output = [];

  for (let i = 0; i < colorColumn.length; i++) {
    const color = colorColumn[i];

    if (!color) continue;
    if (seen.has(color)) continue;

    seen.add(color);

    const count = counts.get(color) || 0;

    if (count === 0) continue;

    output.push([count]);
  }

  if (output.length > 0) {
    paletteSheet.getRange(2, 3, output.length, 1).setValues(output);
  }
}

// Assigns letters to Palette rows based on active counts
function addPaletteLetters() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Palette");

  const letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
  let letterIndex = 0;

  const colorColumn = sheet.getRange("A2:A").getBackgrounds().flat();
  const countColumn = sheet.getRange("C2:C").getValues().flat();

  const output = [];

  for (let i = 0; i < colorColumn.length; i++) {
    const color = colorColumn[i];
    const count = countColumn[i];

    if (!color) {
      output.push([""]);
      continue;
    }

    if (!count) {
      output.push([""]);
      continue;
    }

    const letter = letters[letterIndex % letters.length];
    letterIndex++;

    output.push([letter]);
  }

  sheet.getRange(2, 2, output.length, 1).setValues(output);
}


/* =========================================================
   PATTERN RENDERING
   ========================================================= */

// Writes Palette letters into Pattern based on background color match
// Applies auto-contrast text color (white on dark backgrounds)
function lettersToPattern() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const patternSheet = ss.getSheetByName("Pattern");
  const paletteSheet = ss.getSheetByName("Palette");

  const lastRow = paletteSheet.getLastRow();
  if (lastRow < 2) return;

  const colors = paletteSheet.getRange("A2:A" + lastRow).getBackgrounds().flat();
  const letters = paletteSheet.getRange("B2:B" + lastRow).getValues().flat();
  const counts = paletteSheet.getRange("C2:C" + lastRow).getValues().flat();

  const map = new Map();

  for (let i = 0; i < colors.length; i++) {
    const color = colors[i];
    const letter = letters[i];
    const count = counts[i];

    if (!color || !letter || !count) continue;

    map.set(color.toLowerCase(), letter);
  }

  const range = patternSheet.getRange("A1:DP26");
  const backgrounds = range.getBackgrounds();
  const values = range.getValues();
  const fontColors = range.getFontColors();

  function isDark(hex) {
    const c = hex.replace("#", "");
    const r = parseInt(c.substring(0, 2), 16);
    const g = parseInt(c.substring(2, 4), 16);
    const b = parseInt(c.substring(4, 6), 16);

    const brightness = 0.299 * r + 0.587 * g + 0.114 * b;

    return brightness < 140;
  }

  for (let r = 0; r < backgrounds.length; r++) {
    for (let c = 0; c < backgrounds[r].length; c++) {
      const bg = backgrounds[r][c];

      if (!bg) continue;

      const key = bg.toLowerCase();

      if (map.has(key)) {
        values[r][c] = map.get(key);
        fontColors[r][c] = isDark(key) ? "#ffffff" : "#000000";
      }
    }
  }

  range.setValues(values);
  range.setFontColors(fontColors);
}


/* =========================================================
   COLOR SWAPPING
   ========================================================= */

// Swaps colors in Palette + Pattern using Swapper column (background-based)
function swapColors() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const patternSheet = ss.getSheetByName("Pattern");
  const paletteSheet = ss.getSheetByName("Palette");

  const lastRow = paletteSheet.getLastRow();
  if (lastRow < 2) return;

  const headers = paletteSheet.getRange(1, 1, 1, paletteSheet.getLastColumn()).getValues()[0];

  const colorCol = headers.indexOf("Color") + 1;
  const swapperCol = headers.indexOf("Swapper") + 1;

  const normalize = (c) => (c || "").toLowerCase();

  const isWhite = (c) => {
    c = normalize(c);
    return c === "#fff" || c === "#ffffff" || c === "";
  };

  const paletteRange = paletteSheet.getRange(2, 1, lastRow - 1, paletteSheet.getLastColumn());

  const values = paletteRange.getValues();
  const backgrounds = paletteRange.getBackgrounds();

  const swapMap = new Map();

  for (let i = 0; i < values.length; i++) {
    const oldColor = backgrounds[i][colorCol - 1];
    const newColor = backgrounds[i][swapperCol - 1];

    if (!oldColor || !newColor || isWhite(newColor)) continue;

    const oldKey = normalize(oldColor);
    const newKey = normalize(newColor);

    swapMap.set(oldKey, newKey);

    backgrounds[i][colorCol - 1] = newColor;
    backgrounds[i][swapperCol - 1] = "";
  }

  const range = patternSheet.getRange("A1:DP26");
  const patternBg = range.getBackgrounds();

  for (let r = 0; r < patternBg.length; r++) {
    for (let c = 0; c < patternBg[r].length; c++) {
      const bg = patternBg[r][c];

      if (!bg) continue;

      const key = normalize(bg);

      if (swapMap.has(key)) {
        patternBg[r][c] = swapMap.get(key);
      }
    }
  }

  range.setBackgrounds(patternBg);
  paletteRange.setBackgrounds(backgrounds);
}


/* =========================================================
   MENU SYSTEM
   ========================================================= */

// Bead pattern menu (runs on spreadsheet open)
function onOpen() {
  const ui = SpreadsheetApp.getUi();

  ui.createMenu("Bead pattern")

    // -------------------------
    // TOP-LEVEL ACTIONS
    // -------------------------
    .addItem("Count beads + letters to pattern", "countAddLetters")
    .addItem("Populate palette from pattern", "populatePalette")
    .addItem("Clear pattern text", "clearAllPatternText")
    .addItem("Swap colors", "swapColors")

    // -------------------------
    // TOOLS (ADVANCED / ATOMIC)
    // -------------------------
    .addSubMenu(
      ui.createMenu("Tools")
        .addItem("Set grid (5x5)", "setFiveByFiveGrid")
        .addItem("Count colors", "countColors")
        .addItem("Add palette letters", "addPaletteLetters")
        .addItem("Render letters → Pattern", "lettersToPattern")
    )

    .addToUi();
}
