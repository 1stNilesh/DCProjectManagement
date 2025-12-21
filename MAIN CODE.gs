// MAIN CODE.GS - Consolidated Backend

const CONFIG = {
  SHEET_NAME: 'Master_Sheet',
  DRIVE_FOLDERS: {
    STOCK: '1wQ2_s-kHwIvIXZwn5I3slgcc4CAW-ZOf',
    WORK_UPDATE: '1uMuorEYYbC3OnR5UeNJR3nfivgI_9xxb'
  },
  ROLES: ['admin', 'manager', 'user']
};

//MAIN APP ENTRY 
function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Design Consortia Supervisor Portal')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  try {
    return HtmlService.createHtmlOutputFromFile(filename).getContent();
  } catch (e) {
    console.error(`Error including file ${filename}:`, e.toString());
    return `<div style="color: red;">Error loading ${filename}: ${e.message}</div>`;
  }
}

// AUTHENTICATION 
function authenticateUser(userId, password) {
  console.log('Auth attempt for:', userId);
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Users_Login');
  
  if (!sheet) {
    console.error('Users_Login sheet not found!');
    return JSON.stringify({ 
      status: 'error', 
      message: 'System configuration error' 
    });
  }
  
  const data = sheet.getDataRange().getValues();
  console.log('Total users in sheet:', data.length);
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    console.log(`Checking row ${i}: ${row[0]} / ${row[1]}`);
    
    if (row[0] === userId && row[1] === password) {
      console.log('Authentication successful!');
      
      // Get assigned projects - BUT CLEAN THEM!
      const supervisorName = row[2] || userId;
      const rawProjects = getAssignedProjects(supervisorName);
      
      // CRITICAL: Clean projects to remove Date objects
      const cleanProjects = rawProjects.map(project => {
        return {
          id: project.id || '',
          clientName: project.clientName || '',
          siteAddress: project.siteAddress || '',
          phone: project.phone || '',
          type: project.type || '',
          area: project.area || '',
          // DO NOT include rawData - it contains Date objects!
        };
      });
      
      console.log(`Returning ${cleanProjects.length} cleaned projects`);
      
      // Return PLAIN JavaScript objects only (no Date objects)
      return {
        status: 'success',
        userId: userId,
        name: row[2] || 'User',
        role: (row[3] || 'user').toString(), // Ensure string
        projects: cleanProjects
      };
    }
  }
  
  console.log('Authentication failed - no matching user found');
  return { 
    status: 'error', 
    message: 'Invalid credentials' 
  };
}

function getAssignedProjects(supervisorName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Projects_Data');
  
  if (!sheet) {
    console.error('Projects_Data sheet not found!');
    return [];
  }
  
  const data = sheet.getDataRange().getValues();
  const projects = [];
  
  console.log(`Looking for projects assigned to: "${supervisorName}"`);
  console.log(`Total rows in sheet: ${data.length}`);
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rowSupervisor = row[8]; // Column I (Supervisor Name)
    
    if (rowSupervisor && rowSupervisor.toString().trim() === supervisorName.toString().trim()) {
      console.log(`✅ Match found in row ${i}: ${row[2]} - ${row[3]}`);
      
      // CRITICAL: Convert any Date objects to strings
      const timestamp = row[1]; // Column B (Timestamp)
      let safeTimestamp = '';
      
      if (timestamp instanceof Date) {
        safeTimestamp = timestamp.toISOString();
      } else if (timestamp) {
        safeTimestamp = timestamp.toString();
      }
      
      projects.push({
        id: String(row[0] || `project-${i}`), // Ensure string
        clientName: String(row[2] || 'Unknown Client'),
        siteAddress: String(row[3] || 'No Address'),
        phone: String(row[4] || ''),
        type: String(row[6] || ''),
        area: String(row[7] || ''),
        // Don't include rawData at all
      });
    }
  }
  
  console.log(`Found ${projects.length} projects for "${supervisorName}"`);
  
  return projects;
}
// MANPOWER FUNCTIONS 
function getLabourTypes() {
  try {
    console.log('📋 Fetching labour types...');
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Labour_Data');
    
    if (!sheet) {
      console.error('Labour_Data sheet not found!');
      return [];
    }
    
    //column A data
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      console.log('No labour data found');
      return [];
    }
    
    const range = sheet.getRange(2, 1, lastRow - 1, 1); // A2:A
    const data = range.getValues();
    
    // Filter and clean data
    const labourTypes = data
      .flat()
      .filter(item => item && item.toString().trim() !== '')
      .map(item => item.toString().trim());
    
    console.log(`Found ${labourTypes.length} labour types`);
    
    // Return at least some sample data if empty
    if (labourTypes.length === 0) {
      console.log('Returning default labour types');
      return ['Mason', 'Labour', 'Electrician', 'Carpenter', 'Plumber'];
    }
    
    return labourTypes;
    
  } catch (error) {
    console.error('Error in getLabourTypes:', error);
    return ['Mason', 'Labour', 'Electrician', 'Carpenter']; // Fallback
  }
}

function saveManpowerData(data) {
  try {
    console.log('💾 Saving manpower data for:', data.userId);
    console.log('Data received:', Object.keys(data));
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Manpower_Master');
    
    if (!sheet) {
      console.error('Manpower_Master sheet not found');
      return JSON.stringify({ status: 'error', message: 'Sheet not found' });
    }
    
    // Create timestamp
    const timestamp = new Date();
    
    // Get ALL headers from the sheet
    const lastCol = sheet.getLastColumn();
    let headers = [];
    if (lastCol > 0) {
      headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    }
    
    console.log('Total headers in sheet:', headers.length);
    console.log('All headers:', headers);
    
    // Create a row with empty values for all columns
    const rowData = new Array(Math.max(lastCol, 3)).fill("");
    
    // Method 1: Try common column names for timestamp
    let timestampSet = false;
    const timestampPatterns = ['Timestamp', 'TimeStamp', 'Date', 'TIME', 'Time'];
    for (const pattern of timestampPatterns) {
      const index = headers.findIndex(h => h && h.toString().trim().toLowerCase() === pattern.toLowerCase());
      if (index !== -1) {
        rowData[index] = timestamp;
        console.log(`✓ Timestamp set in column "${headers[index]}" (index ${index})`);
        timestampSet = true;
        break;
      }
    }
    
    // Method 2: If not found, use column A (index 0) by default
    if (!timestampSet && headers.length > 0) {
      rowData[0] = timestamp;
      console.log(`✓ Timestamp set in column A (default)`);
      timestampSet = true;
    }
    
    // Set UserID - try different column names
    let userIdSet = false;
    const userIdPatterns = ['UserID', 'UserId', 'User ID', 'User', 'USER', 'User Id'];
    for (const pattern of userIdPatterns) {
      const index = headers.findIndex(h => h && h.toString().trim().toLowerCase() === pattern.toLowerCase());
      if (index !== -1) {
        rowData[index] = data.userId || 'unknown';
        console.log(`✓ UserID set in column "${headers[index]}" (index ${index})`);
        userIdSet = true;
        break;
      }
    }
    
    // If not found, use column B (index 1) by default
    if (!userIdSet && headers.length > 1) {
      rowData[1] = data.userId || 'unknown';
      console.log(`✓ UserID set in column B (default)`);
      userIdSet = true;
    }
    
    // Set ProjectID - try different column names
    let projectIdSet = false;
    const projectIdPatterns = ['ProjectID', 'ProjectId', 'Project ID', 'Project', 'PROJECT', 'Project Id'];
    for (const pattern of projectIdPatterns) {
      const index = headers.findIndex(h => h && h.toString().trim().toLowerCase() === pattern.toLowerCase());
      if (index !== -1) {
        rowData[index] = data.projectId || 'unknown';
        console.log(`✓ ProjectID set in column "${headers[index]}" (index ${index})`);
        projectIdSet = true;
        break;
      }
    }
    
    // If not found, use column C (index 2) by default
    if (!projectIdSet && headers.length > 2) {
      rowData[2] = data.projectId || 'unknown';
      console.log(`✓ ProjectID set in column C (default)`);
      projectIdSet = true;
    }
    
    console.log('Basic data set:');
    console.log('  Timestamp:', timestampSet ? '✓' : '✗');
    console.log('  UserID:', userIdSet ? '✓' : '✗');
    console.log('  ProjectID:', projectIdSet ? '✓' : '✗');
    
    // Process each labour type from the data
    let labourCount = 0;
    for (let labourName in data) {
      if (labourName === 'userId' || labourName === 'projectId' || labourName === 'timestamp') {
        continue;
      }
      
      const labourData = data[labourName];
      if (!labourData) continue;
      
      labourCount++;
      
      // Find the exact column names as they appear in the sheet
      const countColumnName = findColumnName(headers, labourName, 'Count');
      const shiftColumnName = findColumnName(headers, labourName, 'Shift');
      
      console.log(`Processing ${labourName} (${labourCount}):`);
      console.log(`  Count column: "${countColumnName}"`);
      console.log(`  Shift column: "${shiftColumnName}"`);
      
      // Set count value
      if (countColumnName) {
        const countIndex = headers.indexOf(countColumnName);
        if (countIndex !== -1) {
          rowData[countIndex] = labourData.count || 0;
          console.log(`  ✓ Set count: ${labourData.count || 0}`);
        } else {
          console.log(`  ✗ Count column not found in headers`);
        }
      } else {
        console.log(`  ✗ Count column name not found`);
      }
      
      // Set shift value
      if (shiftColumnName) {
        const shiftIndex = headers.indexOf(shiftColumnName);
        if (shiftIndex !== -1) {
          rowData[shiftIndex] = labourData.shift || 'Full Day';
          console.log(`  ✓ Set shift: ${labourData.shift || 'Full Day'}`);
        } else {
          console.log(`  ✗ Shift column not found in headers`);
        }
      } else {
        console.log(`  ✗ Shift column name not found`);
      }
    }
    
    console.log(`Processed ${labourCount} labour types`);
    
    // Clean up the row data (remove trailing empty cells)
    let lastDataIndex = 0;
    for (let i = rowData.length - 1; i >= 0; i--) {
      if (rowData[i] !== "" && rowData[i] !== null && rowData[i] !== undefined) {
        lastDataIndex = i;
        break;
      }
    }
    const finalRow = rowData.slice(0, lastDataIndex + 1);
    
    console.log('Final row length:', finalRow.length);
    console.log('Row preview (first 10 values):', finalRow.slice(0, 10));
    
    // Append to sheet
    sheet.appendRow(finalRow);
    
    console.log('✅ Data saved successfully');
    
    return JSON.stringify({ 
      status: 'success', 
      message: 'Manpower data saved successfully',
      timestamp: timestamp.toISOString(),
      rowsAdded: 1
    });
    
  } catch (error) {
    console.error('❌ Error in saveManpowerData:', error.toString(), error.stack);
    return JSON.stringify({ 
      status: 'error', 
      message: 'Server error: ' + error.message 
    });
  }
}

// Helper function to find column names (keep this as is)
function findColumnName(headers, labourName, suffix) {
  // Try different patterns to find the column
  const patterns = [
    `${labourName} ${suffix}`,      // "Mason Count"
    `${labourName} ${suffix}s`,     // "Mason Counts" (plural)
    `${labourName}${suffix}`,       // "MasonCount"
    `${labourName}_${suffix}`,      // "Mason_Count"
    `${suffix} ${labourName}`,      // "Count Mason" (reversed)
  ];
  
  // First try exact match
  for (const pattern of patterns) {
    const exactMatch = headers.find(h => h && h.toString().trim() === pattern);
    if (exactMatch) return exactMatch;
  }
  
  // Then try partial match
  const searchTerm1 = labourName.toLowerCase() + ' ' + suffix.toLowerCase();
  const searchTerm2 = suffix.toLowerCase() + ' ' + labourName.toLowerCase();
  
  for (const header of headers) {
    if (!header) continue;
    const headerLower = header.toString().toLowerCase();
    
    // Check if header contains both labour name and suffix
    if (headerLower.includes(labourName.toLowerCase()) && 
        headerLower.includes(suffix.toLowerCase())) {
      return header;
    }
  }
  
  console.log(`⚠️ Column not found for ${labourName} ${suffix}`);
  return null;
}



function updateManpowerHeaders(labourTypes, sheet) {
  try {
    const lastCol = sheet.getLastColumn();
    let headers = [];
    if (lastCol >= 3) {
      headers = sheet.getRange(1, 3, 1, lastCol - 2).getValues()[0];
    }
    
    let needsUpdate = false;
    const newHeaders = [...headers];
    
    // Add missing headers
    labourTypes.forEach(labour => {
      const countHeader = labour + " Count";
      const shiftHeader = labour + " Shift";
      
      if (!headers.includes(countHeader)) {
        newHeaders.push(countHeader);
        needsUpdate = true;
      }
      
      if (!headers.includes(shiftHeader)) {
        newHeaders.push(shiftHeader);
        needsUpdate = true;
      }
    });
    
    // Update headers if needed
    if (needsUpdate) {
      console.log('Updating headers with', newHeaders.length, 'columns');
      sheet.getRange(1, 3, 1, newHeaders.length).setValues([newHeaders]);
    }
    
  } catch (error) {
    console.error('Error updating headers:', error);
  }
}

//  WORK UPDATE FUNCTIONS 
function saveWorkUpdate(data) {
  const folder = DriveApp.getFolderById(CONFIG.DRIVE_FOLDERS.WORK_UPDATE);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Work_Updates');
  
  const timestamp = new Date();
  const row = [timestamp, data.userId, data.projectId, data.name];
  
  // Process images
  for (let i = 0; i < 4; i++) {
    if (data.images[i]) {
      const blob = Utilities.newBlob(
        Utilities.base64Decode(data.images[i].split(',')[1]),
        'image/png',
        `work_${timestamp.getTime()}_${i}.png`
      );
      const file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      row.push(file.getUrl(), data.remarks[i] || '');
    } else {
      row.push('', '');
    }
  }
  
  sheet.appendRow(row);
  return { status: 'success', message: 'Work update saved' };
}

// STOCK FUNCTIONS 
function saveStockEntry(data) {
  try {
    console.log('📦 Saving stock entry:', data.stockType);
    console.log('Data:', JSON.stringify(data).substring(0, 500));
    
    const folder = DriveApp.getFolderById(CONFIG.DRIVE_FOLDERS.STOCK);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Stock_Entries');
    
    if (!sheet) {
      sheet = ss.insertSheet('Stock_Entries');
      sheet.appendRow([
        'Timestamp', 'UserID', 'ProjectID', 'Doer Name', 'Stock Type', 
        'Description', 'Quantity', 'Unit', 'Bill Amount', 'Supplier Name',
        'Vehicle Number', 'Location', 'Required Date', 'Priority', 'Image Links'
      ]);
    }
    
    const timestamp = new Date();
    const imageUrls = [];
    
    // Process images
    if (data.images && data.images.length > 0) {
      data.images.forEach((img, index) => {
        if (img) {
          const blob = Utilities.newBlob(
            Utilities.base64Decode(img.split(',')[1]),
            'image/png',
            `stock_${timestamp.getTime()}_${index}.png`
          );
          const file = folder.createFile(blob);
          imageUrls.push(file.getUrl());
        }
      });
    }
    
    // Prepare row based on stock type
    let row = [
      timestamp,
      data.userId,
      data.projectId,
      data.doerName,
      data.stockType,
      data.description || ''
    ];
    
    // Add type-specific fields
    switch(data.stockType) {
      case 'Consumption':
        row = row.concat([
          data.quantity || 0,
          data.unit || 'Pieces',
          0, // Bill Amount (not applicable)
          '', // Supplier Name
          '', // Vehicle Number
          data.location || '', // Location/Used For
          '', // Required Date
          '', // Priority
          imageUrls.join(', ')
        ]);
        break;
        
      case 'Gate Entry':
        row = row.concat([
          data.quantity || 0,
          data.unit || 'Pieces',
          data.billAmount || 0,
          data.supplier || '',
          data.vehicle || '',
          '', // Location
          '', // Required Date
          '', // Priority
          imageUrls.join(', ')
        ]);
        break;
        
      case 'Purchase':
        row = row.concat([
          data.quantity || 0,
          data.unit || 'Pieces',
          0, // Bill Amount
          '', // Supplier Name
          '', // Vehicle Number
          '', // Location
          data.requiredDate || '',
          data.priority || 'Medium',
          '' // No images for purchase
        ]);
        break;
        
      default:
        // Generic entry
        row = row.concat([
          data.quantity || 0,
          data.unit || 'Pieces',
          data.billAmount || 0,
          data.supplier || '',
          data.vehicle || '',
          data.location || '',
          data.requiredDate || '',
          data.priority || '',
          imageUrls.join(', ')
        ]);
    }
    
    console.log('Appending row:', row);
    sheet.appendRow(row);
    
    return JSON.stringify({ 
      status: 'success', 
      message: `${data.stockType} entry saved successfully`,
      timestamp: new Date().toISOString()
    });
    
  } catch (error) {
    console.error('❌ Error in saveStockEntry:', error.toString());
    return JSON.stringify({ 
      status: 'error', 
      message: 'Server error: ' + error.message 
    });
  }
}

//  DASHBOARD DATA 
function getDashboardData(userId, role) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  
  // Get today's manpower entries
  const manpowerSheet = ss.getSheetByName('Manpower_Master');
  const manpowerData = manpowerSheet.getDataRange().getValues();
  
  // Get today's work updates
  const workSheet = ss.getSheetByName('Work_Updates');
  const workData = workSheet.getDataRange().getValues();
  
  // Get today's stock entries
  const stockSheet = ss.getSheetByName('Stock_Entries');
  const stockData = stockSheet.getDataRange().getValues();
  
  // Filter today's data
  const todayManpower = manpowerData.filter(row => {
    const rowDate = new Date(row[0]);
    return rowDate >= today && (role === 'admin' || row[1] === userId);
  });
  
  const todayWork = workData.filter(row => {
    const rowDate = new Date(row[0]);
    return rowDate >= today && (role === 'admin' || row[1] === userId);
  });
  
  const todayStock = stockData.filter(row => {
    const rowDate = new Date(row[0]);
    return rowDate >= today && (role === 'admin' || row[1] === userId);
  });
  
  return {
    manpowerCount: todayManpower.length,
    workUpdateCount: todayWork.length,
    stockEntryCount: todayStock.length,
    recentActivities: [
      ...todayManpower.map(m => ({ type: 'manpower', time: m[0], user: m[1] })),
      ...todayWork.map(w => ({ type: 'work', time: w[0], user: w[1] })),
      ...todayStock.map(s => ({ type: 'stock', time: s[0], user: s[1] }))
    ].sort((a, b) => new Date(b.time) - new Date(a.time)).slice(0, 10)
  };
}

//  ADMIN FUNCTIONS 
function getAllUsers() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Users_Login');
  const data = sheet.getDataRange().getValues();
  return data.slice(1).map(row => ({
    userId: row[0],
    name: row[2],
    role: row[3],
    activeProjects: getAssignedProjects(row[2]).length
  }));
}

function updateUserRole(userId, newRole) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Users_Login');
  const data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === userId) {
      sheet.getRange(i + 1, 4).setValue(newRole);
      return { status: 'success', message: 'Role updated' };
    }
  }
  return { status: 'error', message: 'User not found' };
}


function refreshProjects() {
  console.log('🔄 Manually refreshing projects...');
  
  const loadingDiv = document.getElementById('projectLoading');
  const errorDiv = document.getElementById('projectError');
  const selector = document.getElementById('projectSelector');
  
  // Show loading
  loadingDiv.classList.remove('hidden');
  errorDiv.classList.add('hidden');
  selector.innerHTML = '';
  selector.disabled = true;
  
  // Force reload from server
  google.script.run
    .withSuccessHandler(function(projects) {
      console.log('📦 Projects refreshed:', projects);
      
      // Update AppState
      AppState.user.projects = projects;
      AppState.projects = projects;
      
      // Update UI
      updateProjectSelector(projects);
    })
    .withFailureHandler(function(error) {
      console.error('❌ Refresh failed:', error);
      errorDiv.textContent = 'Failed to load projects: ' + error.message;
      errorDiv.classList.remove('hidden');
      loadingDiv.classList.add('hidden');
    })
    .getAssignedProjects(AppState.user.name);
}


// Add this function to get machinery types from Labour_Data column C

function getMachineryTypes() {
  try {
    console.log('🚜 Fetching machinery types...');
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Labour_Data');
    
    if (!sheet) {
      console.error('Labour_Data sheet not found!');
      return ['Crane', 'JCB', 'Concrete Mixer', 'Excavator'];
    }
    
    // Get column C data (Column C = index 2, 0-based)
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      console.log('No machinery data found');
      return ['Crane', 'JCB', 'Concrete Mixer', 'Excavator'];
    }
    
    const range = sheet.getRange(2, 3, lastRow - 1, 1); // C2:C
    const data = range.getValues();
    
    // Filter and clean data
    const machineryTypes = data
      .flat()
      .filter(item => item && item.toString().trim() !== '')
      .map(item => item.toString().trim());
    
    console.log(`Found ${machineryTypes.length} machinery types`);
    
    // Return at least some sample data if empty
    if (machineryTypes.length === 0) {
      console.log('Returning default machinery types');
      return ['Crane', 'JCB', 'Concrete Mixer', 'Excavator', 'Dozer', 'Loader'];
    }
    
    return machineryTypes;
    
  } catch (error) {
    console.error('Error in getMachineryTypes:', error);
    return ['Crane', 'JCB', 'Concrete Mixer', 'Excavator'];
  }
}

// Add this function to save machinery data
function saveMachineryData(data) {
  try {
    console.log('🚜 Saving machinery data for:', data.userId);
    console.log('Data received:', Object.keys(data));
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('Machinery');
    
    // Create sheet if it doesn't exist
    if (!sheet) {
      sheet = ss.insertSheet('Machinery');
      // Create headers
      const headers = [
        'Timestamp', 'UserID', 'ProjectID', 
        'Machinery Type', 'Count', 'Hours', 'Fuel Used (Ltrs)', 'Operator Name', 'Remarks'
      ];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      
      // Format headers
      const headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setBackground('#FFD700');
      headerRange.setFontWeight('bold');
    }
    
    const timestamp = new Date();
    
    // Prepare row data
    const rowData = [
      timestamp,
      data.userId || 'unknown',
      data.projectId || 'unknown',
      data.machineryType || '',
      data.count || 0,
      data.hours || 0,
      data.fuelUsed || 0,
      data.operatorName || '',
      data.remarks || ''
    ];
    
    console.log('Appending machinery row:', rowData);
    sheet.appendRow(rowData);
    
    return JSON.stringify({ 
      status: 'success', 
      message: 'Machinery data saved successfully',
      timestamp: timestamp.toISOString(),
      rowsAdded: 1
    });
    
  } catch (error) {
    console.error('❌ Error in saveMachineryData:', error.toString());
    return JSON.stringify({ 
      status: 'error', 
      message: 'Server error: ' + error.message 
    });
  }
}

// Add this function to get organisation types (for Action By dropdown)
function getOrganisationTypes() {
  try {
    console.log('🏢 Fetching organisation types...');
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Labour_Data');
    
    if (!sheet) {
      console.error('Labour_Data sheet not found!');
      return ['Client', 'Contractor', 'PMC', 'Consultant', 'Sub-contractor'];
    }
    
    // Get organisation types from column D or E (adjust as needed)
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      console.log('No organisation data found');
      return ['Client', 'Contractor', 'PMC', 'Consultant', 'Sub-contractor'];
    }
    
    // Assuming organisations in column D (index 4)
    const range = sheet.getRange(2, 4, lastRow - 1, 1);
    const data = range.getValues();
    
    // Filter and clean data
    const orgTypes = data
      .flat()
      .filter(item => item && item.toString().trim() !== '')
      .map(item => item.toString().trim());
    
    // Add default types
    const defaultOrgs = ['Client', 'Contractor', 'PMC', 'Consultant', 'Sub-contractor'];
    const allOrgs = [...new Set([...orgTypes, ...defaultOrgs])];
    
    console.log(`Found ${allOrgs.length} organisation types`);
    return allOrgs;
    
  } catch (error) {
    console.error('Error in getOrganisationTypes:', error);
    return ['Client', 'Contractor', 'PMC', 'Consultant', 'Sub-contractor'];
  }
}

//  function to save MOM data with PDF generation
function saveMOMData(data) {
  try {
    console.log('📋 Saving MOM data for:', data.userId);
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('MOM');
    
    // Create sheet if it doesn't exist
    if (!sheet) {
      sheet = ss.insertSheet('MOM');
      // Create headers
      const headers = [
        'Timestamp', 'UserID', 'ProjectID', 
        'Meeting Date', 'Meeting Time', 'Location',
        'Total Attendees', 'Attendees List',
        'Total Agenda Items', 'Agenda Items',
        'PMC Remarks', 'Submitted Date',
        'PDF File ID', 'PDF URL', 'Drive Folder ID'
      ];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      
      // Format headers
      const headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setBackground('#4F46E5');
      headerRange.setFontWeight('bold');
      headerRange.setFontColor('#FFFFFF');
    }
    
    const timestamp = new Date();
    const submittedDate = Utilities.formatDate(timestamp, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
    
    // Format attendees as readable text
    const attendeesText = data.attendees.map(attendee => 
      `${attendee.name} (${attendee.organisation})`
    ).join(', ');
    
    // Format agenda items as readable text
    const agendaText = data.agendaItems.map((item, index) => 
      `${index + 1}. Point: ${item.point}\n   Action: ${item.action}\n   Responsible: ${item.responsible}\n   Remarks: ${item.remarks}`
    ).join('\n\n');
    
    // Generate PDF and save to Drive
    console.log('📄 Generating and saving PDF...');
    const driveInfo = saveMOMToDrive(data);
    
    // Prepare row data
    const rowData = [
      timestamp,
      data.userId || 'unknown',
      data.projectId || 'unknown',
      data.meetingDate || '',
      data.meetingTime || '',
      data.location || '',
      data.attendees.length || 0,
      attendeesText,
      data.agendaItems.length || 0,
      agendaText,
      data.pmcRemarks || '',
      submittedDate,
      driveInfo.fileId,
      driveInfo.fileUrl,
      driveInfo.folderId
    ];
    
    console.log('Appending MOM row with data');
    sheet.appendRow(rowData);
    
    // Auto-resize columns for readability
    sheet.autoResizeColumns(1, headers.length);
    
    return JSON.stringify({ 
      status: 'success', 
      message: 'Meeting minutes saved successfully',
      timestamp: timestamp.toISOString(),
      attendeesCount: data.attendees.length,
      agendaItemsCount: data.agendaItems.length,
      pdfUrl: driveInfo.fileUrl,
      folderUrl: driveInfo.folderUrl
    });
    
  } catch (error) {
    console.error('❌ Error in saveMOMData:', error.toString());
    return JSON.stringify({ 
      status: 'error', 
      message: 'Server error: ' + error.message 
    });
  }
}

function saveMOMToDrive(data) {
  try {
    console.log('💾 Saving MOM to Google Drive...');
    
    // Generate PDF
    const pdfBlob = generateMOMPDF(data);
    
    // Get or create main folder "Minutes of Meeting"
    const mainFolderName = "Minutes of Meeting";
    let mainFolder;
    
    const mainFolders = DriveApp.getFoldersByName(mainFolderName);
    if (mainFolders.hasNext()) {
      mainFolder = mainFolders.next();
    } else {
      mainFolder = DriveApp.createFolder(mainFolderName);
      console.log('Created main folder:', mainFolderName);
    }
    
    // Get or create project subfolder
    const projectFolderName = data.projectId;
    let projectFolder;
    
    const projectFolders = mainFolder.getFoldersByName(projectFolderName);
    if (projectFolders.hasNext()) {
      projectFolder = projectFolders.next();
    } else {
      projectFolder = mainFolder.createFolder(projectFolderName);
      console.log('Created project folder:', projectFolderName);
    }
    
    // Format meeting date for filename
    const meetingDate = new Date(data.meetingDate);
    const formattedDate = Utilities.formatDate(meetingDate, Session.getScriptTimeZone(), 'yyyyMMdd');
    
    // Create filename
    const fileName = `MOM_${formattedDate}_${data.projectId}_${Utilities.getUuid().substring(0, 8)}.pdf`;
    
    // Save PDF to Drive
    const file = projectFolder.createFile(pdfBlob);
    file.setName(fileName);
    file.setDescription(`Minutes of Meeting for ${data.projectId} on ${data.meetingDate}`);
    
    // Set sharing permissions (viewable by anyone with link)
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    console.log('✅ PDF saved to Drive:', file.getName());
    
    return {
      fileId: file.getId(),
      fileUrl: file.getUrl(),
      folderId: projectFolder.getId(),
      folderUrl: projectFolder.getUrl(),
      fileName: fileName
    };
    
  } catch (error) {
    console.error('❌ Error saving to Drive:', error);
    throw error;
  }
}

// Add this function to generate PDF from MOM data
function generateMOMPDF(data) {
  try {
    console.log('📄 Generating MOM PDF...');
    
    const template = createMOMPDFTemplate(data);
    
    // Create HTML content with CSS
    const htmlContent = `
      <!DOCTYPE html>
      <html>
      <head>
        <style>
          body {
            font-family: 'Arial', sans-serif;
            margin: 0;
            padding: 20px;
            color: #333;
          }
          .header {
            text-align: center;
            margin-bottom: 30px;
            border-bottom: 3px solid #4F46E5;
            padding-bottom: 20px;
          }
          .company-name {
            font-size: 24px;
            font-weight: bold;
            color: #f29b0f;
            margin-bottom: 5px;
          }
          .document-title {
            font-size: 20px;
            font-weight: bold;
            margin: 10px 0;
            color: #1F2937;
          }
          .section {
            margin-bottom: 25px;
            page-break-inside: avoid;
          }
          .section-title {
            font-size: 16px;
            font-weight: bold;
            color: #4F46E5;
            margin-bottom: 10px;
            border-bottom: 1px solid #E5E7EB;
            padding-bottom: 5px;
          }
          .info-grid {
            display: grid;
            grid-template-columns: repeat(2, 1fr);
            gap: 15px;
            margin-bottom: 15px;
          }
          .info-item {
            margin-bottom: 8px;
          }
          .info-label {
            font-weight: bold;
            color: #6B7280;
            font-size: 14px;
            margin-bottom: 3px;
          }
          .info-value {
            font-size: 14px;
            color: #1F2937;
          }
          table {
            width: 100%;
            border-collapse: collapse;
            margin: 15px 0;
            font-size: 12px;
          }
          th {
            background-color: #4F46E5;
            color: white;
            text-align: left;
            padding: 8px;
            font-weight: bold;
          }
          td {
            border: 1px solid #E5E7EB;
            padding: 8px;
          }
          tr:nth-child(even) {
            background-color: #F9FAFB;
          }
          .footer {
            margin-top: 40px;
            padding-top: 20px;
            border-top: 1px solid #E5E7EB;
            font-size: 12px;
            color: #6B7280;
            text-align: center;
          }
          .page-break {
            page-break-before: always;
          }
        </style>
      </head>
      <body>
        ${template}
      </body>
      </html>
    `;
    
    // Create PDF blob
    const blob = Utilities.newBlob(htmlContent, 'text/html', 'MOM.html');
    const pdf = blob.getAs('application/pdf');
    pdf.setName(`MOM_${data.meetingDate.replace(/-/g, '')}_${data.projectId}.pdf`);
    
    return pdf;
    
  } catch (error) {
    console.error('❌ Error generating PDF:', error);
    throw error;
  }
}

function createMOMPDFTemplate(data) {
  const now = new Date();
  const generatedDate = Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
  
  // Format meeting date
  const meetingDate = new Date(data.meetingDate);
  const formattedMeetingDate = Utilities.formatDate(meetingDate, Session.getScriptTimeZone(), 'dd/MM/yyyy');
  
  let html = `
    <div class="header">
      <div class="company-name">DESIGN CONSORTIA</div>
      <div style="color: #6B7280; margin-bottom: 10px;">Project Management Consultants</div>
      <div class="document-title">MINUTES OF MEETING</div>
    </div>
    
    <div class="section">
      <div class="section-title">Meeting Details</div>
      <div class="info-grid">
        <div class="info-item">
          <div class="info-label">Project</div>
          <div class="info-value">${data.projectId}</div>
        </div>
        <div class="info-item">
          <div class="info-label">Meeting Date</div>
          <div class="info-value">${formattedMeetingDate}</div>
        </div>
        <div class="info-item">
          <div class="info-label">Meeting Time</div>
          <div class="info-value">${data.meetingTime}</div>
        </div>
        <div class="info-item">
          <div class="info-label">Location</div>
          <div class="info-value">${data.location}</div>
        </div>
      </div>
    </div>
    
    <div class="section">
      <div class="section-title">Attendees (${data.attendees.length})</div>
      <table>
        <thead>
          <tr>
            <th>Name</th>
            <th>Organisation</th>
            <th>Designation</th>
            <th>Contact</th>
          </tr>
        </thead>
        <tbody>
  `;
  
  // Add attendees rows
  data.attendees.forEach((attendee, index) => {
    html += `
      <tr>
        <td>${attendee.name || '-'}</td>
        <td>${attendee.organisation || '-'}</td>
        <td>${attendee.designation || '-'}</td>
        <td>${attendee.contact || '-'}</td>
      </tr>
    `;
  });
  
  html += `
        </tbody>
      </table>
    </div>
    
    <div class="section">
      <div class="section-title">Agenda / Discussion Points (${data.agendaItems.length})</div>
      <table>
        <thead>
          <tr>
            <th width="5%">#</th>
            <th width="30%">Point Discussed</th>
            <th width="25%">Action Required</th>
            <th width="15%">Responsible</th>
            <th width="25%">Remarks</th>
          </tr>
        </thead>
        <tbody>
  `;
  
  // Add agenda items rows
  data.agendaItems.forEach((item, index) => {
    html += `
      <tr>
        <td>${index + 1}</td>
        <td>${item.point || '-'}</td>
        <td>${item.action || '-'}</td>
        <td>${item.responsible || '-'}</td>
        <td>${item.remarks || '-'}</td>
      </tr>
    `;
  });
  
  html += `
        </tbody>
      </table>
    </div>
    
    <div class="section">
      <div class="section-title">PMC Remarks</div>
      <div style="background-color: #F9FAFB; padding: 15px; border-radius: 5px; border-left: 4px solid #4F46E5;">
        ${data.pmcRemarks || 'No additional remarks.'}
      </div>
    </div>
    
    <div class="footer">
      <div>Document Generated: ${generatedDate}</div>
      <div>Generated By: ${data.userId}</div>
      <div style="margin-top: 10px;">This is a system generated document.</div>
    </div>
  `;
  
  return html;
}

// Updated function to save schedule data - EACH TASK AS SEPARATE ROW
function saveScheduleData(data) {
  try {
    console.log('📅 Saving schedule data for:', data.userId);
    console.log('Total tasks to save:', data.tasks.length);
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('Schedule');
    
    // Create sheet if it doesn't exist
    if (!sheet) {
      sheet = ss.insertSheet('Schedule');
      // Create headers - EACH TASK GETS ITS OWN ROW
      const headers = [
        'Timestamp', 'UserID', 'ProjectID', 'Schedule Date',
        'Task Number', 'Task Description', 'Work Area', 
        'Priority', 'Assigned Team', 'Task Remarks',
        'General Remarks', 'Submitted Date'
      ];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      
      // Format headers
      const headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setBackground('#059669'); // Green color
      headerRange.setFontWeight('bold');
      headerRange.setFontColor('#FFFFFF');
    }
    
    const timestamp = new Date();
    const submittedDate = Utilities.formatDate(timestamp, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
    
    let rowsAdded = 0;
    
    data.tasks.forEach((task, index) => {
      // Prepare row data for EACH task
      const rowData = [
        timestamp,                            // Timestamp
        data.userId || 'unknown',             // UserID
        data.projectId || 'unknown',          // ProjectID
        data.scheduleDate || '',              // Schedule Date
        index + 1,                            // Task Number
        task.description || '',               // Task Description
        task.area || '',                      // Work Area
        task.priority || 'Medium',            // Priority
        task.team || '',                      // Assigned Team
        task.remarks || '',                   // Task Remarks
        data.remarks || '',                   // General Remarks (same for all tasks)
        submittedDate                         // Submitted Date
      ];
      
      console.log(`Appending task ${index + 1} row:`, rowData);
      sheet.appendRow(rowData);
      rowsAdded++;
    });
    
    // Auto-resize columns for readability
    sheet.autoResizeColumns(1, sheet.getLastColumn());
    
    return JSON.stringify({ 
      status: 'success', 
      message: 'Schedule saved successfully',
      timestamp: timestamp.toISOString(),
      tasksCount: data.tasks.length,
      rowsAdded: rowsAdded,
      scheduleDate: data.scheduleDate
    });
    
  } catch (error) {
    console.error('❌ Error in saveScheduleData:', error.toString());
    return JSON.stringify({ 
      status: 'error', 
      message: 'Server error: ' + error.message 
    });
  }
}

// MY PROJECTS FUNCTIONS
// ============================================

function getMyProjectsData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const projectsSheet = ss.getSheetByName("Projects_Data");
    
    if (!projectsSheet) {
      return { 
        success: true, 
        totalProjects: 0, 
        activeProjects: 0, 
        timelinesCount: 0, 
        recentProjects: [] 
      };
    }
    
    // Get all data
    const lastRow = projectsSheet.getLastRow();
    const lastColumn = projectsSheet.getLastColumn();
    
    if (lastRow <= 1) { // Only header or empty sheet
      return { 
        success: true, 
        totalProjects: 0, 
        activeProjects: 0, 
        timelinesCount: 0, 
        recentProjects: [] 
      };
    }
    
    const data = projectsSheet.getRange(1, 1, lastRow, lastColumn).getValues();
    const headers = data[0];
    
    // Find project ID column index
    const projectIdIndex = headers.indexOf("Unique ID");
    //const projectIdIndex = headers.indexOf("ProjectID"); CHAT 44
    
    if (projectIdIndex === -1) {
      return { 
        success: true, 
        totalProjects: 0, 
        activeProjects: 0, 
        timelinesCount: 0, 
        recentProjects: [] 
      };
    }
    
    // Collect projects (rows with ProjectID in column A)
    const projects = [];
    
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const projectId = row[projectIdIndex];
      
      // Check if this is a project row (has ProjectID and no schedule data in column O)
      if (projectId && projectId.toString().trim() !== '') {
        // Check if column O (index 14) is empty - this indicates it's a project row, not schedule row
        // If Supervisor Name is not assigned then it will ignore the Project List. CHAT 44
        if (row[8] === '' || row[8] === null || row[8] === undefined) {
          const project = {};
          headers.forEach((header, index) => {
            project[header] = row[index];
          });
          projects.push(project);
        }
      }
    }
    
    // Get total projects
    const totalProjects = projects.length;
    const activeProjects = totalProjects; // For now, all are active
    
    // Count projects with schedule data
    let timelinesCount = 0;
    const projectIdsWithSchedule = new Set();
    
    // Check schedule rows (rows where column O has data)
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const scheduleProjectId = row[14]; // Column O (ProjectID in schedule data)
      
      if (scheduleProjectId && scheduleProjectId.toString().trim() !== '') {
        projectIdsWithSchedule.add(scheduleProjectId);
      }
    }
    
    timelinesCount = projectIdsWithSchedule.size;
    
    // Get recent projects (last 5)
    const recentProjects = projects.slice(-5).reverse();
    
    return {
      success: true,
      totalProjects: totalProjects,
      activeProjects: activeProjects,
      timelinesCount: timelinesCount,
      recentProjects: recentProjects
    };
    
  } catch (error) {
    console.error("Error in getMyProjectsData:", error);
    return { 
      success: false, 
      message: error.toString(),
      totalProjects: 0, 
      activeProjects: 0, 
      timelinesCount: 0, 
      recentProjects: [] 
    };
  }
}

function getProjectScheduleData(projectId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const projectsSheet = ss.getSheetByName("Projects_Data");
    
    if (!projectsSheet) {
      return [];
    }
    
    const lastRow = projectsSheet.getLastRow();
    const lastColumn = projectsSheet.getLastColumn();
    
    if (lastRow <= 1) {
      return [];
    }
    
    const data = projectsSheet.getRange(1, 1, lastRow, lastColumn).getValues();
    const headers = data[0];
    
    const scheduleData = [];
    
    // Schedule data starts from column O (index 14)
    // Column O should contain the ProjectID for schedule rows
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const scheduleProjectId = row[14]; // Column O
      
      if (scheduleProjectId && scheduleProjectId.toString().trim() === projectId) {
        const task = {};
        
        // Map all columns from O onwards
        for (let j = 14; j < Math.min(headers.length, row.length); j++) {
          task[headers[j]] = row[j];
        }
        
        scheduleData.push(task);
      }
    }
    
    return scheduleData;
    
  } catch (error) {
    console.error("Error in getProjectScheduleData:", error);
    return [];
  }
}

function getSupervisorsList() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const usersSheet = ss.getSheetByName("Users_Login");
    if (!usersSheet) return [];
    
    const data = usersSheet.getDataRange().getValues();
    const headers = data[0];
    const supervisorIndex = headers.indexOf("Supervisor Name");
    
    if (supervisorIndex === -1) return [];
    
    // Get unique supervisor names
    const supervisors = new Set();
    for (let i = 1; i < data.length; i++) {
      const supervisor = data[i][supervisorIndex];
      if (supervisor && supervisor.toString().trim() !== '') {
        supervisors.add(supervisor);
      }
    }
    
    return Array.from(supervisors).sort();
    
  } catch (error) {
    console.error("Error in getSupervisorsList:", error);
    return [];
  }
}

function getLabourPhases() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const labourSheet = ss.getSheetByName("Labour_Data");
    if (!labourSheet) return [];
    
    const data = labourSheet.getDataRange().getValues();
    const headers = data[0];
    const phaseIndex = headers.indexOf("Phase");
    const phaseCodeIndex = headers.indexOf("Phase Code");
    
    if (phaseIndex === -1 || phaseCodeIndex === -1) return [];
    
    // Get unique phases with codes
    const phases = new Map();
    for (let i = 1; i < data.length; i++) {
      const phase = data[i][phaseIndex];
      const phaseCode = data[i][phaseCodeIndex];
      
      if (phase && phase.toString().trim() !== '' && phaseCode && phaseCode.toString().trim() !== '') {
        phases.set(phase, phaseCode);
      }
    }
    
    // Convert to array of objects
    const phaseList = [];
    phases.forEach((code, name) => {
      phaseList.push({ name: name, code: code });
    });
    
    return phaseList;
    
  } catch (error) {
    console.error("Error in getLabourPhases:", error);
    return [];
  }
}

function getLabourResources() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const labourSheet = ss.getSheetByName("Labour_Data");
    
    if (!labourSheet) {
      return {
        success: true,
        crew: [],
        equipment: []
      };
    }
    
    const data = labourSheet.getDataRange().getValues();
    const headers = data[0];
    
    // Find column indices
    const crewIndex = headers.indexOf("Crew Composition");
    const equipmentIndex = headers.indexOf("Equipment/Plant");
    
    const crewSet = new Set();
    const equipmentSet = new Set();
    
    // Start from row 1 (skip header)
    for (let i = 1; i < data.length; i++) {
      if (crewIndex !== -1) {
        const crew = data[i][crewIndex];
        if (crew && typeof crew === 'string' && crew.trim() !== '') {
          // Handle comma-separated values if needed
          const crewItems = crew.split(',').map(item => item.trim()).filter(item => item !== '');
          crewItems.forEach(item => crewSet.add(item));
        }
      }
      
      if (equipmentIndex !== -1) {
        const equipment = data[i][equipmentIndex];
        if (equipment && typeof equipment === 'string' && equipment.trim() !== '') {
          // Handle comma-separated values if needed
          const equipmentItems = equipment.split(',').map(item => item.trim()).filter(item => item !== '');
          equipmentItems.forEach(item => equipmentSet.add(item));
        }
      }
    }
    
    return {
      success: true,
      crew: Array.from(crewSet).sort(),
      equipment: Array.from(equipmentSet).sort()
    };
    
  } catch (error) {
    console.error("Error in getLabourResources:", error);
    return {
      success: true,
      crew: [],
      equipment: []
    };
  }
}

function generateProjectId() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const projectsSheet = ss.getSheetByName("Projects_Data");
    
    if (!projectsSheet) {
      return "DCP0100"; // Starting ID
    }
    
    const data = projectsSheet.getDataRange().getValues();
    let lastNumber = 99; // Start from DCP0100
    
    // Find the highest existing DCP number
    for (let i = 1; i < data.length; i++) {
      const projectId = data[i][0]; // Assuming ProjectID is in column A
      if (projectId && typeof projectId === 'string' && projectId.startsWith('DCP')) {
        const numPart = projectId.substring(3);
        const num = parseInt(numPart);
        if (!isNaN(num) && num > lastNumber) {
          lastNumber = num;
        }
      }
    }
    
    const nextNumber = lastNumber + 1;
    return `DCP${nextNumber.toString().padStart(4, '0')}`;
    
  } catch (error) {
    console.error("Error in generateProjectId:", error);
    return `DCP${Math.floor(Math.random() * 9000 + 1000)}`;
  }
}

function saveNewProject(formData) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const projectsSheet = ss.getSheetByName("Projects_Data");
    
    if (!projectsSheet) {
      return {
        success: false,
        message: "Projects_Data sheet not found"
      };
    }
    
    // Generate timestamp
    const timestamp = new Date();
    
    // Find the last row with data in columns A:I ONLY
    const lastRow = findLastRowInRange(projectsSheet, 1, 9); // Columns A:I
    
    // Prepare project data row (columns A:I)
    const projectData = [
      formData.projectId,           // A: ProjectID
      timestamp,                    // B: Timestamp
      formData.clientName,          // C: Client Name
      formData.projectAddress,      // D: Project Address
      formData.phoneNumber,         // E: Phone No.
      formData.drawingLinks || '',  // F: Drawing Links
      formData.projectType,         // G: Type
      formData.areaSqFt,           // H: Area Sq Ft
      formData.supervisorName       // I: Supervisor Name
    ];
    
    // Write to the correct row (next empty row after last filled row in A:I)
    const targetRow = lastRow + 1;
    projectsSheet.getRange(targetRow, 1, 1, 9).setValues([projectData]);
    
    // Handle drawing file upload if exists
    let drawingLinks = '';
    if (formData.drawingFile && formData.drawingFile.data) {
      try {
        const folderId = '1LrCgC0Gr_hlU710OEuSokzThzdoIxIt9nu8atbpfe5h8DT_w7elUBp_-vgLXuEnHi0zY-seW';
        const folder = DriveApp.getFolderById(folderId);
        
        const blob = Utilities.newBlob(
          Utilities.base64Decode(formData.drawingFile.data),
          formData.drawingFile.mimeType,
          formData.drawingFile.name
        );
        
        const file = folder.createFile(blob);
        drawingLinks = `https://drive.google.com/file/d/${file.getId()}/view`;
        
        // Update the drawing links in the sheet (Column F)
        projectsSheet.getRange(targetRow, 6).setValue(drawingLinks);
        
      } catch (fileError) {
        console.error("Error uploading drawing file:", fileError);
      }
    }
    
    return {
      success: true,
      message: "Project saved successfully!",
      projectId: formData.projectId,
      drawingLinks: drawingLinks
    };
    
  } catch (error) {
    console.error("Error in saveNewProject:", error);
    return {
      success: false,
      message: "Error saving project: " + error.toString()
    };
  }
}


// Helper function to find last row with data in specific columns
function findLastRowInRange(sheet, startCol, endCol) {
  const data = sheet.getDataRange().getValues();
  let lastRow = 0;
  
  for (let i = data.length - 1; i >= 0; i--) {
    // Check if any cell in columns startCol to endCol has data
    let hasData = false;
    for (let j = startCol - 1; j < endCol; j++) {
      if (data[i][j] && data[i][j].toString().trim() !== '') {
        hasData = true;
        break;
      }
    }
    
    if (hasData) {
      lastRow = i + 1; // +1 because array is 0-indexed, sheet rows are 1-indexed
      break;
    }
  }
  
  return lastRow;
}

// Save project timeline to Projects_Data sheet (APPEND mode)
function saveProjectTimeline(timelineTasks) {
  console.log('=== SAVE PROJECT TIMELINE DEBUG ===');
  console.log('Number of tasks:', timelineTasks.length);
  
  if (timelineTasks.length > 0) {
    console.log('First task data:', JSON.stringify(timelineTasks[0], null, 2));
    console.log('ProjectID in first task:', timelineTasks[0].ProjectID);
    console.log('Code in first task:', timelineTasks[0].Code);
    console.log('Crew Composition in first task:', timelineTasks[0]['Crew Composition']);
    console.log('Equipment in first task:', timelineTasks[0]['Equipment/Plant']);
  }
  
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const projectsSheet = ss.getSheetByName("Projects_Data");
    
    if (!projectsSheet) {
      console.error('Projects_Data sheet not found');
      return {
        success: false,
        message: "Projects_Data sheet not found"
      };
    }
    
    // Get the last row with data
    const lastRow = projectsSheet.getLastRow();
    const lastColumn = projectsSheet.getLastColumn();
    
    console.log('Sheet info - Last Row:', lastRow, 'Last Column:', lastColumn);
    
    // Prepare headers for schedule data (starting from column O)
    const scheduleHeaders = [
      'ProjectID', 'Task ID', 'Code', 'Task', 'Phase', 'Duration (days)', 
      'Start Day', 'End Day', 'Dependencies', 'Crew Composition', 'Avg Crew Size',
      'Equipment/Plant', 'Planned Start Date', 'Planned End Date', 
      'Actual Start Date', 'Actual End Date', 'Status', 'Comment'
    ];
    
    // Check if headers exist in column O onwards
    const headerRange = projectsSheet.getRange(1, 15, 1, scheduleHeaders.length); // Column O is 15
    const existingHeaders = headerRange.getValues()[0];
    
    console.log('Existing headers in O-AF:', existingHeaders);
    
    // Write headers if they don't exist
    let headersWritten = false;
    for (let i = 0; i < scheduleHeaders.length; i++) {
      if (!existingHeaders[i] || existingHeaders[i].toString().trim() === '') {
        headerRange.getCell(1, i + 1).setValue(scheduleHeaders[i]);
        headersWritten = true;
      }
    }
    
    if (headersWritten) {
      console.log('Headers were written/updated');
    }
    
    // Find where to start adding new tasks
    let startRow = lastRow + 1;
    
    // If the last row has some data in columns A-N but nothing in O onward, use that row
    if (lastRow > 1) {
      const lastRowData = projectsSheet.getRange(lastRow, 1, 1, lastColumn).getValues()[0];
      const hasDataInScheduleCols = lastRowData.slice(14, 14 + scheduleHeaders.length).some(cell => 
        cell && cell.toString().trim() !== ''
      );
      
      console.log('Last row schedule data check:', hasDataInScheduleCols);
      
      if (!hasDataInScheduleCols) {
        // Check if this is a project row (has data in A-N)
        const hasDataInProjectCols = lastRowData.slice(0, 14).some(cell => 
          cell && cell.toString().trim() !== ''
        );
        
        console.log('Last row project data check:', hasDataInProjectCols);
        
        if (hasDataInProjectCols) {
          startRow = lastRow + 1; // Start on new row after project data
        }
      }
    }
    
    // If we're at row 1 (only headers), start at row 2
    if (startRow === 1) {
      startRow = 2;
    }
    
    console.log('Will start writing at row:', startRow);
    
    // Prepare task data
    const taskData = timelineTasks.map((task, index) => {
      console.log(`Preparing task ${index + 1}:`, {
        ProjectID: task.ProjectID,
        Code: task.Code,
        Crew: task['Crew Composition'],
        Equipment: task['Equipment/Plant']
      });
      
      return [
        task.ProjectID,           // O: ProjectID
        task.TaskID,              // P: Task ID
        task.Code,                // Q: Code
        task.Task,                // R: Task
        task.Phase,               // S: Phase
        task['Duration (days)'],  // T: Duration (days)
        task['Start Day'],        // U: Start Day
        task['End Day'],          // V: End Day
        task.Dependencies,        // W: Dependencies
        task['Crew Composition'], // X: Crew Composition
        task['Avg Crew Size'],    // Y: Avg Crew Size
        task['Equipment/Plant'],  // Z: Equipment/Plant
        task['Planned Start Date'], // AA: Planned Start Date
        task['Planned End Date'],   // AB: Planned End Date
        task['Actual Start Date'],  // AC: Actual Start Date
        task['Actual End Date'],    // AD: Actual End Date
        task.Status,              // AE: Status
        task.Comment              // AF: Comment
      ];
    });
    
    console.log('Task data prepared (first row):', taskData[0]);
    
    // Write task data to sheet (APPEND)
    if (taskData.length > 0) {
      const targetRange = projectsSheet.getRange(startRow, 15, taskData.length, taskData[0].length);
      targetRange.setValues(taskData);
      
      // Format the new rows
      targetRange.setHorizontalAlignment('left');
      targetRange.setVerticalAlignment('middle');
      
      // Add borders
      targetRange.setBorder(true, true, true, true, true, true);
      
      // Apply background color to distinguish schedule data
      targetRange.setBackground('#f0f9ff'); // Light blue background
      
      console.log(`Written ${taskData.length} tasks to rows ${startRow}-${startRow + taskData.length - 1}`);
      console.log('Range written:', targetRange.getA1Notation());
    }
    
    return {
      success: true,
      message: `Timeline saved successfully with ${taskData.length} tasks (appended to existing data)`,
      tasksCount: taskData.length,
      startRow: startRow
    };
    
  } catch (error) {
    console.error("Error in saveProjectTimeline:", error);
    console.error("Error stack:", error.stack);
    return {
      success: false,
      message: "Error saving timeline: " + error.toString()
    };
  }
}

// Get project details including schedule
function getProjectWithSchedule(projectId) {
  try {
    const projectDetails = getProjectDetails(projectId);
    const scheduleData = getProjectScheduleData(projectId);
    
    return {
      success: true,
      project: projectDetails,
      schedule: scheduleData
    };
    
  } catch (error) {
    console.error("Error in getProjectWithSchedule:", error);
    return {
      success: false,
      message: error.toString()
    };
  }
}

// Get unique phases from schedule data
function getSchedulePhases(projectId) {
  try {
    const scheduleData = getProjectScheduleData(projectId);
    const phases = new Set();
    
    scheduleData.forEach(task => {
      if (task.Phase) {
        phases.add(task.Phase);
      }
    });
    
    return Array.from(phases);
    
  } catch (error) {
    console.error("Error in getSchedulePhases:", error);
    return [];
  }
}

// Get ALL projects data (columns A-I)
function getAllProjectsData() {
  try {
    console.log('📋 Getting all projects data...');
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const projectsSheet = ss.getSheetByName("Projects_Data");
    
    if (!projectsSheet) {
      console.error('Projects_Data sheet not found');
      return [];
    }
    
    const lastRow = projectsSheet.getLastRow();
    const lastColumn = projectsSheet.getLastColumn();
    
    if (lastRow <= 1) {
      console.log('No project data found');
      return [];
    }
    
    // Get all data
    const data = projectsSheet.getRange(1, 1, lastRow, Math.min(lastColumn, 9)).getValues(); // A-I columns
    const headers = data[0];
    
    console.log('Headers found:', headers);
    console.log('Total rows:', data.length);
    
    const projects = [];
    
    // Process each row (skip header)
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const columnOData = projectsSheet.getRange(i + 1, 15).getValue(); // Column O (15th column)
      
      // Skip rows that have data in column O (schedule rows)
      if (columnOData && columnOData.toString().trim() !== '') {
        console.log(`Skipping row ${i + 1} - has schedule data in column O`);
        continue;
      }
      
      // Skip rows without Unique ID
      if (!row[0] || row[0].toString().trim() === '') {
        continue;
      }
      
      // Create project object
      const project = {};
      headers.forEach((header, index) => {
        project[header] = row[index];
      });
      
      projects.push(project);
    }
    
    console.log(`✅ Found ${projects.length} projects`);
    
    // Log first project for debugging
    if (projects.length > 0) {
      console.log('First project:', projects[0]);
    }
    
    return projects;
    
  } catch (error) {
    console.error('❌ Error in getAllProjectsData:', error);
    return [];
  }
}

// Get ALL projects data (columns A:I) - SIMPLIFIED VERSION
function getAllProjectsWithDetails() {
  console.log('📋 Loading all projects data...');
  
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const projectsSheet = ss.getSheetByName("Projects_Data");
    
    if (!projectsSheet) {
      console.error('Projects_Data sheet not found');
      return JSON.stringify([]);
    }
    
    // Get only columns A:I (project data, not schedule data)
    const lastRow = projectsSheet.getLastRow();
    
    if (lastRow <= 1) {
      console.log('No project data found');
      return JSON.stringify([]);
    }
    
    // Get columns A to I (9 columns)
    const data = projectsSheet.getRange(1, 1, lastRow, 9).getValues();
    const headers = data[0];
    
    console.log('Headers found:', headers);
    
    const projects = [];
    
    // Process each row starting from row 2 (skip header)
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      
      // Check if this row has project data (has Unique ID in column A)
      if (row[0] && row[0].toString().trim() !== '') {
        const project = {
          projectId: row[0],           // A: Unique ID (use as projectId)
          timestamp: row[1],           // B: Timestamp
          clientName: row[2],          // C: Client Name
          projectAddress: row[3],      // D: Project Address
          phoneNumber: row[4],         // E: Phone No.
          drawingLinks: row[5],        // F: Drawings
          projectType: row[6],         // G: Type
          areaSqFt: row[7],           // H: Area Sq Ft
          supervisorName: row[8]       // I: Supervisor Name
        };
        
        // Clean up any undefined values
        Object.keys(project).forEach(key => {
          if (project[key] === undefined || project[key] === null) {
            project[key] = '';
          }
        });
        
        projects.push(project);
        console.log(`Added project: ${project.projectId}`);
      }
    }
    
    console.log(`✅ Found ${projects.length} projects`);
    
    // Return as JSON string
    return JSON.stringify(projects);
    
  } catch (error) {
    console.error('❌ Error in getAllProjectsWithDetails:', error);
    return JSON.stringify([]);
  }
}

// Get project details by ID - ADD TO MAIN_CODE.gs
function getProjectDetails(projectId) {
  console.log('📋 Getting project details for:', projectId);
  
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const projectsSheet = ss.getSheetByName("Projects_Data");
    
    if (!projectsSheet) {
      console.error('Projects_Data sheet not found');
      return null;
    }
    
    const data = projectsSheet.getDataRange().getValues();
    const headers = data[0];
    
    // Find column indices
    const projectIdIndex = headers.indexOf("Unique ID") !== -1 ? headers.indexOf("Unique ID") : 0;
    const clientNameIndex = headers.indexOf("Client Name") !== -1 ? headers.indexOf("Client Name") : 2;
    const addressIndex = headers.indexOf("Project Address") !== -1 ? headers.indexOf("Project Address") : 3;
    const phoneIndex = headers.indexOf("Phone No.") !== -1 ? headers.indexOf("Phone No.") : 4;
    const typeIndex = headers.indexOf("Type") !== -1 ? headers.indexOf("Type") : 6;
    const areaIndex = headers.indexOf("Area Sq Ft") !== -1 ? headers.indexOf("Area Sq Ft") : 7;
    const supervisorIndex = headers.indexOf("Supervisor Name") !== -1 ? headers.indexOf("Supervisor Name") : 8;
    
    console.log('Column indices:', { projectIdIndex, clientNameIndex, addressIndex, phoneIndex, typeIndex, areaIndex, supervisorIndex });
    
    // Search for the project
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const rowProjectId = row[projectIdIndex];
      
      if (rowProjectId && rowProjectId.toString().trim() === projectId) {
        // Check if this is a project row (empty column O)
        const columnOData = row[14]; // Column O
        if (columnOData && columnOData.toString().trim() !== '') {
          console.log('Skipping schedule row for project:', projectId);
          continue;
        }
        
        console.log('✅ Found project at row:', i + 1);
        
        const projectDetails = {
          projectId: row[projectIdIndex] || '',
          clientName: row[clientNameIndex] || '',
          projectAddress: row[addressIndex] || '',
          phoneNumber: row[phoneIndex] || '',
          projectType: row[typeIndex] || '',
          areaSqFt: row[areaIndex] || '',
          supervisorName: row[supervisorIndex] || '',
          // Add any other fields you need
        };
        
        console.log('📄 Project details extracted:', projectDetails);
        return projectDetails;
      }
    }
    
    console.log('❌ Project not found:', projectId);
    return null;
    
  } catch (error) {
    console.error('❌ Error in getProjectDetails:', error);
    return null;
  }
}


/// Chat 44
// TEST FUNCTION - Corrected version
function testGetAllProjectsWithDetails() {
  console.log('🔍 TEST: Getting all projects with details...');
  
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const projectsSheet = ss.getSheetByName("Projects_Data");
    
    console.log('✅ Sheet found:', projectsSheet.getName());
    


    // Get all data from columns A:I only
    const lastRow = projectsSheet.getLastRow();
    const lastColumn = Math.min(projectsSheet.getLastColumn(), 9); // Get up to column I only
    
    console.log('📊 Last row:', lastRow, 'Last column:', lastColumn);
    
    if (lastRow <= 1) {
      console.log('📊 No data found (only headers or empty sheet)');
      return JSON.stringify({ 
        success: true, 
        message: "No projects found", 
        data: [] 
      });
    }
    
    const data = projectsSheet.getRange(1, 1, lastRow, lastColumn).getValues();
    console.log('📊 Total rows loaded:', data.length);
    console.log('📊 Total columns loaded:', data[0].length);
    
    // Log headers
    const headers = data[0];
    console.log('📋 Headers (A-I):');
    headers.forEach((header, index) => {
      console.log(`  ${String.fromCharCode(65 + index)}: "${header}"`);
    });
    
    const projects = [];
    
    // Process each row (skip header)
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      
      // Check if this row has any data in columns A:I
      let hasData = false;
      for (let j = 0; j < Math.min(9, row.length); j++) {
        if (row[j] && row[j].toString().trim() !== '') {
          hasData = true;
          break;
        }
      }
      
      if (hasData) {
        const project = {
          uniqueId: row[0] || '',           // A: Unique ID (NOT ProjectID)
          timestamp: row[1] || '',          // B: Timestamp
          clientName: row[2] || '',         // C: Client Name
          projectAddress: row[3] || '',     // D: Project Address
          phoneNumber: row[4] || '',        // E: Phone No.
          drawingLinks: row[5] || '',       // F: Drawings
          projectType: row[6] || '',        // G: Type
          areaSqFt: row[7] || '',          // H: Area Sq Ft
          supervisorName: row[8] || ''      // I: Supervisor Name
        };
        
        // Only add if it has a Unique ID
        if (project.uniqueId && project.uniqueId.toString().trim() !== '') {
          console.log(`✅ Adding project: ${project.uniqueId} - ${project.clientName}`);
          projects.push(project);
        } else {
          console.log(`⏭️ Skipping row ${i + 1} - no Unique ID`);
        }
      } else {
        console.log(`⏭️ Skipping row ${i + 1} - no data in columns A:I`);
      }
    }
    
    console.log(`📊 Total projects found: ${projects.length}`);
    
    // Return test data - MUST RETURN JSON STRING for Google Apps Script
    return JSON.stringify({ 
      success: true,
      message: `Found ${projects.length} projects`,
      data: projects,
      debug: {
        totalRows: data.length,
        headers: headers,
        lastRow: lastRow,
        lastColumn: lastColumn
      }
    });
    
  } catch (error) {
    console.error('❌ TEST ERROR:', error.toString());
    console.error('Stack:', error.stack);
    return JSON.stringify({
      success: false,
      message: error.toString(),
      data: [],
      error: error.stack
    });
  }
}
