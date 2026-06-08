/**
 * setup.gs
 * Database Initialization & Structure Formatting
 * Created by ZettBOT for SPEEDHOME Market Analyzer
 * Fixed: Integrated Sewa_Type Column for Rental Term Segmentation
 */

function setupDatabase() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // 1. Buat atau ambil sheet "Search_Log"
    let logSheet = ss.getSheetByName("Search_Log");
    if (!logSheet) {
      logSheet = ss.insertSheet("Search_Log");
    }
    logSheet.clear();
    const logHeaders = ["Log_ID", "Timestamp", "Area_Search", "Source_URL", "Total_Units"];
    logSheet.appendRow(logHeaders);
    formatHeaderRow(logSheet, logHeaders.length);
    
    // 2. Buat atau ambil sheet "Scraped_Units"
    let unitSheet = ss.getSheetByName("Scraped_Units");
    if (!unitSheet) {
      unitSheet = ss.insertSheet("Scraped_Units");
    }
    unitSheet.clear();
    
    // Diperbarui: Menambahkan kolom "Sewa_Type" di akhir daftar kolom untuk merekam tipe jangka sewa
    const unitHeaders = [
      "Unit_ID", 
      "Log_ID", 
      "Title", 
      "Property_Name", 
      "Room_Type", 
      "Price_Daily_RM", 
      "Price_Month_RM", 
      "Price_Year_RM", 
      "Size_Sqft", 
      "Furnishing", 
      "Unit_Link",
      "Sewa_Type"
    ];
    unitSheet.appendRow(unitHeaders);
    formatHeaderRow(unitSheet, unitHeaders.length);
    
    SpreadsheetApp.flush();
    SpreadsheetApp.getUi().alert("ZettBOT System Alert:\nBasis data SPEEDHOME dengan kolom Jangka Sewa berhasil diinisialisasi!");
    return "Database berhasil dibuat & diformat!";
  } catch (error) {
    Logger.log("Error setupDatabase: " + error.toString());
    throw new Error("Gagal menginisialisasi database: " + error.message);
  }
}

/**
 * Memformat baris header agar terlihat premium dan rapi
 */
function formatHeaderRow(sheet, numColumns) {
  sheet.setFrozenRows(1);
  
  try {
    if (typeof sheet.setHideGridlines === 'function') {
      sheet.setHideGridlines(false);
    }
  } catch (e) {
    Logger.log("Peringatan: Fungsi setHideGridlines dilewati karena tidak didukung runtime: " + e.toString());
  }
  
  const headerRange = sheet.getRange(1, 1, 1, numColumns);
  headerRange.setBackground("#0d0e12") // Tema Zettbot Dark
             .setFontColor("#39FF14")  // Neon Green
             .setFontWeight("bold")
             .setFontFamily("Roboto")
             .setHorizontalAlignment("center")
             .setVerticalAlignment("middle");
             
  sheet.setRowHeight(1, 35);
  
  // Auto fit kolom
  for (let i = 1; i <= numColumns; i++) {
    sheet.autoResizeColumn(i);
  }
}
