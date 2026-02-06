// UUID Generator Helper
// Copy script ini ke Google Sheets untuk auto-generate ID

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('KOPASTI Tools')
    .addItem('Generate UUID untuk Row Kosong', 'generateUUIDs')
    .addItem('Generate UUID untuk Semua Row', 'generateAllUUIDs')
    .addToUi();
}

function generateUUID() {
  // Simple UUID v4 generator
  return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function(c) {
    const r = Math.random() * 16 | 0;
    const v = c === 'x' ? r : (r & 0x3 | 0x8);
    return v.toString(16);
  });
}

function generateUUIDs() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sheet1');
  const lastRow = sheet.getLastRow();
  
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert('Tidak ada data untuk di-generate UUID');
    return;
  }
  
  let count = 0;
  
  // Start from row 2 (after header)
  for (let i = 2; i <= lastRow; i++) {
    const idCell = sheet.getRange(i, 1); // Column A (id)
    
    if (!idCell.getValue() || idCell.getValue() === '') {
      idCell.setValue(generateUUID());
      count++;
    }
  }
  
  SpreadsheetApp.getUi().alert(`Berhasil generate ${count} UUID untuk row kosong`);
}

function generateAllUUIDs() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sheet1');
  const lastRow = sheet.getLastRow();
  
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert('Tidak ada data untuk di-generate UUID');
    return;
  }
  
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    'Konfirmasi',
    `Generate UUID baru untuk SEMUA ${lastRow - 1} row?\n\nPeringatan: UUID yang sudah ada akan diganti!`,
    ui.ButtonSet.YES_NO
  );
  
  if (response !== ui.Button.YES) {
    return;
  }
  
  // Start from row 2 (after header)
  for (let i = 2; i <= lastRow; i++) {
    const idCell = sheet.getRange(i, 1); // Column A (id)
    idCell.setValue(generateUUID());
  }
  
  SpreadsheetApp.getUi().alert(`Berhasil generate UUID untuk ${lastRow - 1} row`);
}

// Function untuk validasi data
function validateData() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sheet1');
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert('Tidak ada data untuk divalidasi');
    return;
  }
  
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const requiredHeaders = [
    'id', 'nomor_induk', 'nama', 'jabatan', 'satuan_terminal', 'angkatan',
    'kedisiplinan', 'kepemimpinan', 'kerajinan', 'public_speaking',
    'teamwork', 'teknis_kopasti', 'pengambilan_keputusan', 'kreativitas', 'photo_url'
  ];
  
  let errors = [];
  
  // Check headers
  requiredHeaders.forEach((header, index) => {
    if (headers[index] !== header) {
      errors.push(`Header kolom ${index + 1} harus "${header}" bukan "${headers[index]}"`);
    }
  });
  
  // Check data
  for (let i = 2; i <= lastRow; i++) {
    const row = sheet.getRange(i, 1, 1, lastCol).getValues()[0];
    
    // Check required fields
    if (!row[0] || row[0] === '') {
      errors.push(`Row ${i}: ID kosong`);
    }
    if (!row[1] || row[1] === '') {
      errors.push(`Row ${i}: Nomor Induk kosong`);
    }
    if (!row[2] || row[2] === '') {
      errors.push(`Row ${i}: Nama kosong`);
    }
    
    // Check score values (columns 7-14)
    for (let j = 6; j < 14; j++) {
      const value = row[j];
      if (value !== '' && value !== null) {
        const numValue = parseFloat(value);
        if (isNaN(numValue) || numValue < 0 || numValue > 100) {
          errors.push(`Row ${i}, Kolom ${j + 1} (${headers[j]}): Nilai harus 0-100, bukan "${value}"`);
        }
      }
    }
  }
  
  if (errors.length === 0) {
    SpreadsheetApp.getUi().alert('✓ Data valid! Tidak ada error ditemukan.');
  } else {
    const errorMsg = `Ditemukan ${errors.length} error:\n\n` + errors.slice(0, 10).join('\n') +
                     (errors.length > 10 ? `\n\n... dan ${errors.length - 10} error lainnya` : '');
    SpreadsheetApp.getUi().alert(errorMsg);
  }
}
