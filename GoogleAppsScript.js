/**
 * IEEE SAC 2026 Competition Manager - Google Apps Script
 * 
 * SETUP INSTRUCTIONS:
 * 1. Create a new Google Sheet
 * 2. Go to Extensions > Apps Script
 * 3. Delete the default code and paste this entire file
 * 4. Click Deploy > New Deployment
 * 5. Select Type: Web app
 * 6. Set "Execute as" to "Me"
 * 7. Set "Who has access" to "Anyone"
 * 8. Click Deploy and copy the Web App URL
 * 9. Paste the URL in the Judge Checklist admin panel
 */

// Configuration
const SHEET_NAMES = {
  TEAMS: 'Teams',
  BRACKET: 'Bracket',
  RESULTS: 'Results',
  LOG: 'Log'
};

/**
 * Initialize sheets on first run
 */
function initializeSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Create Teams sheet
  let teamsSheet = ss.getSheetByName(SHEET_NAMES.TEAMS);
  if (!teamsSheet) {
    teamsSheet = ss.insertSheet(SHEET_NAMES.TEAMS);
    teamsSheet.appendRow(['ID', 'Team Name', 'University', 'Students', 'Competition', 'Category', 'Approved At', 'Judge']);
    teamsSheet.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#9b59b6').setFontColor('white');
    teamsSheet.setFrozenRows(1);
  }
  
  // Create Results sheet
  let resultsSheet = ss.getSheetByName(SHEET_NAMES.RESULTS);
  if (!resultsSheet) {
    resultsSheet = ss.insertSheet(SHEET_NAMES.RESULTS);
    resultsSheet.appendRow(['Competition', 'Rank', 'Team Name', 'University', 'Students', 'Timestamp']);
    resultsSheet.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#27ae60').setFontColor('white');
    resultsSheet.setFrozenRows(1);
  }
  
  // Create Bracket sheet (stores JSON data)
  let bracketSheet = ss.getSheetByName(SHEET_NAMES.BRACKET);
  if (!bracketSheet) {
    bracketSheet = ss.insertSheet(SHEET_NAMES.BRACKET);
    bracketSheet.appendRow(['Competition', 'Bracket JSON', 'Updated At']);
    bracketSheet.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#3498db').setFontColor('white');
    bracketSheet.setFrozenRows(1);
  }
  
  // Create Log sheet
  let logSheet = ss.getSheetByName(SHEET_NAMES.LOG);
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_NAMES.LOG);
    logSheet.appendRow(['Timestamp', 'Action', 'Details']);
    logSheet.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#e74c3c').setFontColor('white');
    logSheet.setFrozenRows(1);
  }
  
  return { success: true, message: 'Sheets initialized' };
}

/**
 * Handle GET requests
 */
function doGet(e) {
  const action = e.parameter.action || 'ping';
  
  let result;
  
  switch (action) {
    case 'ping':
      result = { success: true, message: 'Connected to IEEE SAC 2026 Backend' };
      break;
      
    case 'load':
      result = loadAllData();
      break;
      
    case 'init':
      result = initializeSheets();
      break;
      
    default:
      result = { success: false, message: 'Unknown action' };
  }
  
  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Handle POST requests
 */
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action || 'sync';
    
    let result;
    
    switch (action) {
      case 'sync':
        result = syncData(payload.data);
        break;
        
      case 'addTeam':
        result = addTeam(payload.team);
        break;
        
      case 'updateResults':
        result = updateResults(payload.results);
        break;
        
      default:
        result = { success: false, message: 'Unknown action' };
    }
    
    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (error) {
    logAction('ERROR', error.toString());
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Sync all data from the web app
 */
function syncData(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Sync teams
  if (data.teams && data.teams.length > 0) {
    const teamsSheet = ss.getSheetByName(SHEET_NAMES.TEAMS);
    if (teamsSheet) {
      // Clear existing data (keep header)
      const lastRow = teamsSheet.getLastRow();
      if (lastRow > 1) {
        teamsSheet.getRange(2, 1, lastRow - 1, 8).clearContent();
      }
      
      // Add new data
      data.teams.forEach(team => {
        teamsSheet.appendRow([
          team.id,
          team.name,
          team.university || '',
          team.students || '',
          team.competition,
          team.category,
          team.approvedAt,
          team.judge || ''
        ]);
      });
    }
  }
  
  // Sync bracket data
  if (data.bracket) {
    const bracketSheet = ss.getSheetByName(SHEET_NAMES.BRACKET);
    if (bracketSheet) {
      // Clear existing data
      const lastRow = bracketSheet.getLastRow();
      if (lastRow > 1) {
        bracketSheet.getRange(2, 1, lastRow - 1, 3).clearContent();
      }
      
      // Save each competition's bracket
      Object.keys(data.bracket).forEach(comp => {
        bracketSheet.appendRow([
          comp,
          JSON.stringify(data.bracket[comp]),
          new Date().toISOString()
        ]);
      });
    }
  }
  
  // Sync results
  if (data.results) {
    const resultsSheet = ss.getSheetByName(SHEET_NAMES.RESULTS);
    if (resultsSheet) {
      // Clear existing data
      const lastRow = resultsSheet.getLastRow();
      if (lastRow > 1) {
        resultsSheet.getRange(2, 1, lastRow - 1, 6).clearContent();
      }
      
      // Save results
      Object.keys(data.results).forEach(comp => {
        const compResults = data.results[comp];
        if (compResults && compResults.length > 0) {
          compResults.forEach((team, index) => {
            resultsSheet.appendRow([
              comp,
              index + 1,
              team.name,
              team.university || '',
              team.students || '',
              new Date().toISOString()
            ]);
          });
        }
      });
    }
  }
  
  logAction('SYNC', 'Data synced from web app');
  
  return { success: true, message: 'Data synced successfully' };
}

/**
 * Load all data to send to web app
 */
function loadAllData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Load teams
  const teamsSheet = ss.getSheetByName(SHEET_NAMES.TEAMS);
  let teams = [];
  if (teamsSheet && teamsSheet.getLastRow() > 1) {
    const data = teamsSheet.getRange(2, 1, teamsSheet.getLastRow() - 1, 8).getValues();
    teams = data.map(row => ({
      id: row[0],
      name: row[1],
      university: row[2],
      students: row[3],
      competition: row[4],
      category: row[5],
      approvedAt: row[6],
      judge: row[7]
    }));
  }
  
  // Load bracket
  const bracketSheet = ss.getSheetByName(SHEET_NAMES.BRACKET);
  let bracket = {};
  if (bracketSheet && bracketSheet.getLastRow() > 1) {
    const data = bracketSheet.getRange(2, 1, bracketSheet.getLastRow() - 1, 3).getValues();
    data.forEach(row => {
      try {
        bracket[row[0]] = JSON.parse(row[1]);
      } catch (e) {
        // Skip invalid JSON
      }
    });
  }
  
  // Load results
  const resultsSheet = ss.getSheetByName(SHEET_NAMES.RESULTS);
  let results = {};
  if (resultsSheet && resultsSheet.getLastRow() > 1) {
    const data = resultsSheet.getRange(2, 1, resultsSheet.getLastRow() - 1, 6).getValues();
    data.forEach(row => {
      const comp = row[0];
      if (!results[comp]) results[comp] = [];
      results[comp].push({
        rank: row[1],
        name: row[2],
        university: row[3],
        students: row[4]
      });
    });
    
    // Sort by rank
    Object.keys(results).forEach(comp => {
      results[comp].sort((a, b) => a.rank - b.rank);
    });
  }
  
  logAction('LOAD', 'Data loaded for web app');
  
  return {
    success: true,
    teams: teams,
    bracket: bracket,
    results: results
  };
}

/**
 * Add a single team
 */
function addTeam(team) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const teamsSheet = ss.getSheetByName(SHEET_NAMES.TEAMS);
  
  if (!teamsSheet) {
    initializeSheets();
  }
  
  teamsSheet.appendRow([
    team.id || Date.now(),
    team.name,
    team.university || '',
    team.students || '',
    team.competition,
    team.category,
    team.approvedAt || new Date().toLocaleTimeString(),
    team.judge || ''
  ]);
  
  logAction('ADD_TEAM', team.name);
  
  return { success: true, message: 'Team added' };
}

/**
 * Update competition results
 */
function updateResults(results) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const resultsSheet = ss.getSheetByName(SHEET_NAMES.RESULTS);
  
  if (!resultsSheet) {
    initializeSheets();
  }
  
  // Clear existing results for this competition
  const competition = Object.keys(results)[0];
  const existingData = resultsSheet.getDataRange().getValues();
  
  // Remove rows for this competition (reverse to avoid index issues)
  for (let i = existingData.length - 1; i > 0; i--) {
    if (existingData[i][0] === competition) {
      resultsSheet.deleteRow(i + 1);
    }
  }
  
  // Add new results
  Object.keys(results).forEach(comp => {
    results[comp].forEach((team, index) => {
      resultsSheet.appendRow([
        comp,
        index + 1,
        team.name,
        team.university || '',
        team.students || '',
        new Date().toISOString()
      ]);
    });
  });
  
  logAction('UPDATE_RESULTS', 'Results updated for ' + competition);
  
  return { success: true, message: 'Results updated' };
}

/**
 * Log an action
 */
function logAction(action, details) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let logSheet = ss.getSheetByName(SHEET_NAMES.LOG);
  
  if (!logSheet) {
    initializeSheets();
    logSheet = ss.getSheetByName(SHEET_NAMES.LOG);
  }
  
  logSheet.appendRow([
    new Date().toISOString(),
    action,
    details
  ]);
}

/**
 * Menu for manual operations
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('IEEE SAC 2026')
    .addItem('Initialize Sheets', 'initializeSheets')
    .addItem('View Dashboard', 'showDashboard')
    .addToUi();
}

/**
 * Show a simple dashboard
 */
function showDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const teamsSheet = ss.getSheetByName(SHEET_NAMES.TEAMS);
  const resultsSheet = ss.getSheetByName(SHEET_NAMES.RESULTS);
  
  const teamCount = teamsSheet ? Math.max(0, teamsSheet.getLastRow() - 1) : 0;
  const resultsCount = resultsSheet ? Math.max(0, resultsSheet.getLastRow() - 1) : 0;
  
  const html = HtmlService.createHtmlOutput(`
    <style>
      body { font-family: Arial, sans-serif; padding: 20px; }
      h2 { color: #9b59b6; }
      .stat { background: #f0f0f0; padding: 15px; border-radius: 8px; margin: 10px 0; }
      .stat h3 { margin: 0; color: #333; }
      .stat p { margin: 5px 0 0 0; font-size: 24px; color: #9b59b6; }
    </style>
    <h2>🤖 IEEE SAC 2026 Dashboard</h2>
    <div class="stat">
      <h3>Approved Teams</h3>
      <p>${teamCount}</p>
    </div>
    <div class="stat">
      <h3>Competition Results</h3>
      <p>${resultsCount}</p>
    </div>
    <p style="margin-top: 20px; color: #666;">
      Use the Judge Checklist web app to manage teams and run competitions.
    </p>
  `)
    .setWidth(300)
    .setHeight(300);
  
  SpreadsheetApp.getUi().showModalDialog(html, 'Dashboard');
}
