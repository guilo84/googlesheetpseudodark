function applyCompletePseudoDarkMode() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  
  // Get the absolute maximum dimensions of the sheet, not just where data lives
  const maxRows = sheet.getMaxRows();
  const maxCols = sheet.getMaxColumns();
  
  // Select the entire grid
  const range = sheet.getRange(1, 1, maxRows, maxCols); 
  
  // Fetch backgrounds and font colors
  const backgrounds = range.getBackgrounds();
  const fontColors = range.getFontColors();

  // Customize your dark mode colors here (Hex codes)
  const darkBackground = '#333333'; // Dark grey
  const lightText = '#eeeeee'; // Light grey/white

  for (let i = 0; i < backgrounds.length; i++) {
    for (let j = 0; j < backgrounds[i].length; j++) {
      
      // We removed the "not empty" check. 
      // Now we ONLY check if the cell is uncolored (white).
      if (backgrounds[i][j] === '#ffffff') {
        
        // Apply the dark background and light text
        backgrounds[i][j] = darkBackground;
        fontColors[i][j] = lightText;
      }
    }
  }

  // Push all changes back to the entire sheet at once
  range.setBackgrounds(backgrounds);
  range.setFontColors(fontColors);
}
