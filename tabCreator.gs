/**
 * Main entry point to create new sheets based on tab names in the NOTES sheet
 * @returns {void}
 */
function createSheetsFromNotesList() {
  try {
    const config = {
      notesSheetName: 'NOTES',
      columnIndex: 1, // Column A
      maxRows: 10,
      maxColumns: 12
    };
    
    const sheetManager = new SheetManager(config);
    sheetManager.createSheetsFromList();
    
  } catch (error) {
    Logger.log(`Error in main execution: ${error.message}`);
    SpreadsheetApp.getUi().alert(`Error: ${error.message}`);
  }
}

/**
 * Class to manage sheet creation operations
 */
class SheetManager {
  /**
   * @param {Object} config - Configuration object
   * @param {string} config.notesSheetName - Name of the sheet containing tab names
   * @param {number} config.columnIndex - Column number to read from (1-indexed)
   * @param {number} config.maxRows - Maximum rows for new sheets
   * @param {number} config.maxColumns - Maximum columns for new sheets
   */
  constructor(config) {
    this.spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    this.notesSheetName = config.notesSheetName;
    this.columnIndex = config.columnIndex;
    this.maxRows = config.maxRows;
    this.maxColumns = config.maxColumns;
  }
  
  /**
   * Reads the list of tab names from the NOTES sheet
   * @returns {string[]} Array of tab names (excluding header and empty values)
   */
  getTabNamesFromNotes() {
    const notesSheet = this.spreadsheet.getSheetByName(this.notesSheetName);
    
    if (!notesSheet) {
      throw new Error(`Sheet "${this.notesSheetName}" not found`);
    }
    
    const lastRow = notesSheet.getLastRow();
    
    if (lastRow < 2) {
      Logger.log('No tab names found in NOTES sheet');
      return [];
    }
    
    // Get values from column A, starting from row 2 (skip header)
    const range = notesSheet.getRange(2, this.columnIndex, lastRow - 1, 1);
    const values = range.getValues();
    
    // Filter out empty values and flatten the 2D array
    return values
      .map(row => row[0])
      .filter(name => name !== null && name !== undefined && String(name).trim() !== '')
      .map(name => String(name).trim());
  }
  
  /**
   * Gets existing sheet names in the spreadsheet
   * @returns {Set<string>} Set of existing sheet names
   */
  getExistingSheetNames() {
    return new Set(
      this.spreadsheet.getSheets().map(sheet => sheet.getName())
    );
  }
  
  /**
   * Creates a new sheet with specified dimensions
   * @param {string} sheetName - Name of the sheet to create
   * @returns {GoogleAppsScript.Spreadsheet.Sheet} The newly created sheet
   */
  createSheet(sheetName) {
    const newSheet = this.spreadsheet.insertSheet(sheetName);
    
    // Set the sheet to have exactly the specified number of rows and columns
    const currentRows = newSheet.getMaxRows();
    const currentCols = newSheet.getMaxColumns();
    
    // Adjust rows if needed
    if (currentRows > this.maxRows) {
      newSheet.deleteRows(this.maxRows + 1, currentRows - this.maxRows);
    } else if (currentRows < this.maxRows) {
      newSheet.insertRowsAfter(currentRows, this.maxRows - currentRows);
    }
    
    // Adjust columns if needed
    if (currentCols > this.maxColumns) {
      newSheet.deleteColumns(this.maxColumns + 1, currentCols - this.maxColumns);
    } else if (currentCols < this.maxColumns) {
      newSheet.insertColumnsAfter(currentCols, this.maxColumns - currentCols);
    }
    
    Logger.log(`Created sheet: ${sheetName} with ${this.maxRows} rows and ${this.maxColumns} columns`);
    return newSheet;
  }
  
  /**
   * Main method to create all sheets from the list
   * @returns {Object} Summary of operations performed
   */
  createSheetsFromList() {
    const tabNames = this.getTabNamesFromNotes();
    
    if (tabNames.length === 0) {
      const message = 'No tab names found to create';
      Logger.log(message);
      SpreadsheetApp.getUi().alert(message);
      return { created: 0, skipped: 0, errors: 0 };
    }
    
    const existingSheets = this.getExistingSheetNames();
    const summary = { created: 0, skipped: 0, errors: 0 };
    
    tabNames.forEach(tabName => {
      try {
        if (existingSheets.has(tabName)) {
          Logger.log(`Sheet "${tabName}" already exists, skipping`);
          summary.skipped++;
        } else {
          this.createSheet(tabName);
          summary.created++;
        }
      } catch (error) {
        Logger.log(`Error creating sheet "${tabName}": ${error.message}`);
        summary.errors++;
      }
    });
    
    // Display summary to user
    const message = `Operation complete!\nCreated: ${summary.created}\nSkipped: ${summary.skipped}\nErrors: ${summary.errors}`;
    SpreadsheetApp.getUi().alert(message);
    
    return summary;
  }
}

// /**
//  * Creates a custom menu in the spreadsheet UI
//  * This function runs automatically when the spreadsheet is opened
//  */
// function onOpen() {
//   const ui = SpreadsheetApp.getUi();
//   ui.createMenu('Sheet Manager')
//     .addItem('Create Sheets from NOTES', 'createSheetsFromNotesList')
//     .addToUi();
// }