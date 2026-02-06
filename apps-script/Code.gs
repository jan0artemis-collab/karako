function doGet(e) {
  const ss = SpreadsheetApp.openById("1Qz8V11JuwdI32oOmMxbyizRulFKKCJqB2njC0FW-xIk");
  const sheet = ss.getSheetByName("Sheet1");
  const rows = sheet.getDataRange().getValues();
  const headers = rows.shift();
  
  const criteriaColumns = [
    'kedisiplinan', 'kepemimpinan', 'kerajinan', 'public_speaking', 
    'teamwork', 'teknis_kopasti', 'pengambilan_keputusan', 'kreativitas'
  ];
  
  const data = rows.map((r, rowIndex) => {
    const obj = {};
    headers.forEach((h, i) => {
      obj[h] = r[i];
    });
    obj._sheetRow = rowIndex + 2;
    
    // Compute criteria_list with cell references
    const criteria_list = [];
    let totalScore = 0;
    let validCount = 0;
    
    criteriaColumns.forEach(key => {
      const colIndex = headers.indexOf(key);
      if (colIndex !== -1) {
        const value = obj[key];
        const numValue = parseFloat(value);
        const isValid = !isNaN(numValue) && value !== '' && value !== null;
        
        criteria_list.push({
          key: key,
          label: key.replace(/_/g, ' ').replace(/\b\w/g, l => l.toUpperCase()),
          value: isValid ? numValue : null,
          sheetRow: rowIndex + 2,
          sheetCol: String.fromCharCode(65 + colIndex)
        });
        
        if (isValid) {
          totalScore += numValue;
          validCount++;
        }
      }
    });
    
    obj.criteria_list = criteria_list;
    obj.average_score = validCount > 0 ? Math.round(totalScore / validCount) : 0;
    
    return obj;
  });
  
  // Handle query parameters
  const id = e.parameter.id;
  const q = e.parameter.q;
  const angkatan = e.parameter.angkatan;
  const satuan_terminal = e.parameter.satuan_terminal;
  const limit = parseInt(e.parameter.limit) || 50;
  const offset = parseInt(e.parameter.offset) || 0;
  
  let result = data;
  
  // Filter by ID
  if (id) {
    result = data.find(x => String(x.id) === String(id));
    const output = JSON.stringify(result || {});
    return ContentService.createTextOutput(output).setMimeType(ContentService.MimeType.JSON);
  }
  
  // Filter by query
  if (q) {
    const query = q.toLowerCase();
    result = result.filter(x => 
      (x.nama && String(x.nama).toLowerCase().includes(query)) ||
      (x.nomor_induk && String(x.nomor_induk).toLowerCase().includes(query))
    );
  }
  
  // Filter by angkatan
  if (angkatan) {
    result = result.filter(x => String(x.angkatan) === String(angkatan));
  }
  
  // Filter by satuan_terminal
  if (satuan_terminal) {
    result = result.filter(x => 
      x.satuan_terminal && String(x.satuan_terminal).toLowerCase() === satuan_terminal.toLowerCase()
    );
  }
  
  // Pagination
  const total = result.length;
  result = result.slice(offset, offset + limit);
  
  const output = JSON.stringify({
    data: result,
    total: total,
    limit: limit,
    offset: offset
  });
  
  return ContentService.createTextOutput(output).setMimeType(ContentService.MimeType.JSON);
}
