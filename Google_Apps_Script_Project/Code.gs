const CONFIG = {
  ROOT_FOLDER_NAME: 'TMAX BIM Suite',
  DATABASE_FILE_NAME: 'TMAX BIM Suite Database',
  PROPERTY_SPREADSHEET_ID: 'TMAX_BIM_SUITE_SPREADSHEET_ID',
  PROPERTY_FOLDER_ID: 'TMAX_BIM_SUITE_FOLDER_ID'
};

const PAGES = [
  'index','eir','bep','tidp','midp','eir_analysis','eir_compliance',
  'pre_appointment_bep','capability_capacity_assessment',
  'information_obligation_list','mobilization_execution_plan',
  'training_completion_log'
];

function doGet(e) {
  const requested = e && e.parameter && e.parameter.page ? String(e.parameter.page) : 'index';
  const page = PAGES.indexOf(requested) >= 0 ? requested : 'index';
  return HtmlService.createTemplateFromFile(page)
    .evaluate()
    .setTitle('TMAX BIM Suite')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Run this function once from the Apps Script editor.
 * It creates the TMAX BIM Suite Drive folder and Google Sheets database.
 */
function setup() {
  const props = PropertiesService.getScriptProperties();
  let folder = null;
  const existingFolderId = props.getProperty(CONFIG.PROPERTY_FOLDER_ID);
  if (existingFolderId) {
    try { folder = DriveApp.getFolderById(existingFolderId); } catch (err) {}
  }
  if (!folder) {
    const matches = DriveApp.getFoldersByName(CONFIG.ROOT_FOLDER_NAME);
    folder = matches.hasNext() ? matches.next() : DriveApp.createFolder(CONFIG.ROOT_FOLDER_NAME);
    props.setProperty(CONFIG.PROPERTY_FOLDER_ID, folder.getId());
  }

  let spreadsheet = null;
  const existingSpreadsheetId = props.getProperty(CONFIG.PROPERTY_SPREADSHEET_ID);
  if (existingSpreadsheetId) {
    try { spreadsheet = SpreadsheetApp.openById(existingSpreadsheetId); } catch (err) {}
  }
  if (!spreadsheet) {
    spreadsheet = SpreadsheetApp.create(CONFIG.DATABASE_FILE_NAME);
    const file = DriveApp.getFileById(spreadsheet.getId());
    file.moveTo(folder);
    props.setProperty(CONFIG.PROPERTY_SPREADSHEET_ID, spreadsheet.getId());
  }

  ensureSheets_(spreadsheet);
  return {
    success: true,
    folderId: folder.getId(),
    folderUrl: folder.getUrl(),
    spreadsheetId: spreadsheet.getId(),
    spreadsheetUrl: spreadsheet.getUrl()
  };
}

function getBootstrap() {
  const ss = getDatabase_();
  ensureSheets_(ss);
  return {
    userEmail: currentUser_(),
    temporaryUserKey: Session.getTemporaryActiveUserKey(),
    projects: listProjects(),
    spreadsheetUrl: ss.getUrl(),
    folderUrl: DriveApp.getFolderById(
      PropertiesService.getScriptProperties().getProperty(CONFIG.PROPERTY_FOLDER_ID)
    ).getUrl()
  };
}

function createProject(record) {
  validateProject_(record);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getDatabase_();
    const sheet = ss.getSheetByName('Projects');
    const now = new Date();
    const id = Utilities.getUuid();
    const user = currentUser_();
    const project = {
      id: id,
      code: clean_(record.code),
      name: clean_(record.name),
      owner: clean_(record.owner),
      location: clean_(record.location),
      status: clean_(record.status) || 'Active',
      createdBy: user,
      createdAt: now.toISOString(),
      updatedAt: now.toISOString()
    };
    sheet.appendRow([
      project.id, project.code, project.name, project.owner, project.location,
      project.status, project.createdBy, project.createdAt, project.updatedAt
    ]);
    appendAudit_(ss, project.id, 'dashboard', 'CREATE_PROJECT', 1, user, {
      code: project.code, name: project.name
    });
    return project;
  } finally {
    lock.releaseLock();
  }
}

function listProjects() {
  const ss = getDatabase_();
  const sheet = ss.getSheetByName('Projects');
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).filter(r => r[0]).map(r => ({
    id: String(r[0]), code: String(r[1] || ''), name: String(r[2] || ''),
    owner: String(r[3] || ''), location: String(r[4] || ''),
    status: String(r[5] || ''), createdBy: String(r[6] || ''),
    createdAt: iso_(r[7]), updatedAt: iso_(r[8])
  })).sort((a,b)=>String(b.updatedAt).localeCompare(String(a.updatedAt)));
}

function saveModuleRecord(projectId, moduleId, payload) {
  if (!projectId) throw new Error('A project must be selected.');
  if (!moduleId) throw new Error('Module ID is required.');
  const json = JSON.stringify(payload || {});
  if (json.length > 8000000) throw new Error('This document is too large for one cloud save.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getDatabase_();
    ensureProjectExists_(ss, projectId);
    const records = ss.getSheetByName('Records');
    const revisions = ss.getSheetByName('Revisions');
    const values = records.getDataRange().getValues();
    let rowNumber = 0;
    let oldRevision = 0;
    for (let i=1; i<values.length; i++) {
      if (String(values[i][0]) === String(projectId) && String(values[i][1]) === String(moduleId)) {
        rowNumber = i + 1;
        oldRevision = Number(values[i][2] || 0);
        break;
      }
    }
    const revision = oldRevision + 1;
    const now = new Date();
    const user = currentUser_();
    const row = [projectId, moduleId, revision, json, user, now.toISOString()];
    if (rowNumber) records.getRange(rowNumber,1,1,row.length).setValues([row]);
    else records.appendRow(row);

    revisions.appendRow([
      Utilities.getUuid(), projectId, moduleId, revision, json, user, now.toISOString()
    ]);
    touchProject_(ss, projectId, now);
    appendAudit_(ss, projectId, moduleId, 'SAVE', revision, user, {
      pageTitle: payload && payload.pageTitle ? payload.pageTitle : ''
    });
    return {success:true, revision:revision, savedAt:now.toISOString(), savedBy:user};
  } finally {
    lock.releaseLock();
  }
}

function getModuleRecord(projectId, moduleId) {
  const ss = getDatabase_();
  const sheet = ss.getSheetByName('Records');
  const values = sheet.getDataRange().getValues();
  for (let i=1; i<values.length; i++) {
    if (String(values[i][0]) === String(projectId) && String(values[i][1]) === String(moduleId)) {
      let payload = {};
      try { payload = JSON.parse(values[i][3] || '{}'); } catch (err) {}
      return {
        projectId:String(values[i][0]), moduleId:String(values[i][1]),
        revision:Number(values[i][2] || 0), payload:payload,
        updatedBy:String(values[i][4] || ''), updatedAt:iso_(values[i][5])
      };
    }
  }
  return null;
}

function getRevisionHistory(projectId, moduleId, limit) {
  limit = Math.max(1, Math.min(Number(limit || 20), 100));
  const ss = getDatabase_();
  const values = ss.getSheetByName('Revisions').getDataRange().getValues();
  return values.slice(1).filter(r =>
    String(r[1]) === String(projectId) && String(r[2]) === String(moduleId)
  ).slice(-limit).reverse().map(r => ({
    id:String(r[0]), projectId:String(r[1]), moduleId:String(r[2]),
    revision:Number(r[3] || 0), updatedBy:String(r[5] || ''),
    updatedAt:iso_(r[6])
  }));
}

function exportProjectBackup(projectId) {
  const ss = getDatabase_();
  ensureProjectExists_(ss, projectId);
  const project = listProjects().filter(p => p.id === projectId)[0];
  const records = ss.getSheetByName('Records').getDataRange().getValues()
    .slice(1).filter(r => String(r[0]) === String(projectId))
    .map(r => ({
      moduleId:String(r[1]), revision:Number(r[2] || 0),
      payload:JSON.parse(r[3] || '{}'), updatedBy:String(r[4] || ''),
      updatedAt:iso_(r[5])
    }));
  const folder = getOrCreateProjectFolder_(project);
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss');
  const blob = Utilities.newBlob(
    JSON.stringify({project:project, records:records, exportedAt:new Date().toISOString()}, null, 2),
    'application/json',
    `${project.code || 'PROJECT'}-BIM-Suite-Backup-${stamp}.json`
  );
  const file = folder.createFile(blob);
  appendAudit_(ss, projectId, 'dashboard', 'EXPORT_BACKUP', 0, currentUser_(), {fileId:file.getId()});
  return {name:file.getName(), url:file.getUrl(), id:file.getId()};
}

function getDatabase_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(CONFIG.PROPERTY_SPREADSHEET_ID);
  if (!id) {
    throw new Error('Database is not configured. Run setup() once from the Apps Script editor.');
  }
  return SpreadsheetApp.openById(id);
}

function ensureSheets_(ss) {
  const definitions = {
    Projects: ['Project ID','Project Code','Project Name','Client / Owner','Location','Status','Created By','Created At','Updated At'],
    Records: ['Project ID','Module ID','Revision','Payload JSON','Updated By','Updated At'],
    Revisions: ['Revision ID','Project ID','Module ID','Revision','Payload JSON','Updated By','Updated At'],
    Audit_Log: ['Audit ID','Project ID','Module ID','Action','Revision','User','Timestamp','Details JSON']
  };
  Object.keys(definitions).forEach(name => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1,1,1,definitions[name].length).setValues([definitions[name]]);
      sheet.setFrozenRows(1);
      sheet.getRange(1,1,1,definitions[name].length)
        .setFontWeight('bold').setBackground('#17324f').setFontColor('#ffffff');
    }
  });
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1) ss.deleteSheet(defaultSheet);
}

function appendAudit_(ss, projectId, moduleId, action, revision, user, details) {
  ss.getSheetByName('Audit_Log').appendRow([
    Utilities.getUuid(), projectId, moduleId, action, revision,
    user, new Date().toISOString(), JSON.stringify(details || {})
  ]);
}

function ensureProjectExists_(ss, projectId) {
  const values = ss.getSheetByName('Projects').getRange('A:A').getValues();
  if (!values.some(r => String(r[0]) === String(projectId))) {
    throw new Error('The selected project does not exist.');
  }
}

function touchProject_(ss, projectId, date) {
  const sheet = ss.getSheetByName('Projects');
  const values = sheet.getRange('A:A').getValues();
  for (let i=1; i<values.length; i++) {
    if (String(values[i][0]) === String(projectId)) {
      sheet.getRange(i+1,9).setValue(date.toISOString());
      return;
    }
  }
}

function getOrCreateProjectFolder_(project) {
  const rootId = PropertiesService.getScriptProperties().getProperty(CONFIG.PROPERTY_FOLDER_ID);
  const root = DriveApp.getFolderById(rootId);
  const safeName = `${project.code || 'PROJECT'} - ${project.name || 'Unnamed Project'}`;
  const matches = root.getFoldersByName(safeName);
  return matches.hasNext() ? matches.next() : root.createFolder(safeName);
}

function validateProject_(record) {
  if (!record || !clean_(record.code) || !clean_(record.name)) {
    throw new Error('Project code and project name are required.');
  }
}

function currentUser_() {
  const email = Session.getActiveUser().getEmail();
  return email || ('user-' + Session.getTemporaryActiveUserKey());
}

function clean_(value) {
  return String(value == null ? '' : value).trim().slice(0,500);
}

function iso_(value) {
  if (!value) return '';
  if (value instanceof Date) return value.toISOString();
  return String(value);
}
