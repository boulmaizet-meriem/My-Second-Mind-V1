const APP_ICON_URL = 'https://raw.githubusercontent.com/boulmaizet-meriem/My-Second-Mind-V1/main/the-second-mind-icon.png';
function doGet() {
  const output = HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('The Second Mind — Boulmaizet Meriem')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');

  if (APP_ICON_URL) {
    output.setFaviconUrl(APP_ICON_URL);
  }
  return output;
}

function getOrCreateSheet() {
  const props = PropertiesService.getUserProperties();
  let sheetId = props.getProperty('SECOND_MIND_SHEET_ID');
  let ss;

  if (sheetId) {
    try {
      ss = SpreadsheetApp.openById(sheetId);
    } catch (e) {
      ss = null;
    }
  }

  if (!ss) {
    ss = SpreadsheetApp.create('The Second Mind - Ideas Vault');
    props.setProperty('SECOND_MIND_SHEET_ID', ss.getId());
    const sheet = ss.getSheets()[0];
    sheet.setName('Ideas');
    const headers = ['ID', 'CreatedAt', 'Title', 'Content', 'Category', 'Tags', 'Pinned'];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#fce7f3')
      .setFontColor('#831843')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
    return sheet;
  }

  return ss.getSheetByName('Ideas') || ss.getSheets()[0];
}

function getInitialData() {
  return {
    ideas: getIdeas()
  };
}

function getIdeas() {
  const sheet = getOrCreateSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const data = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
  const ideas = [];

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;

    const rawTags = String(row[5] || '').trim();
    const tags = rawTags
      ? rawTags.split(',').map(function (s) { return s.trim(); }).filter(Boolean)
      : [];

    const createdAt = row[1] instanceof Date
      ? row[1].toISOString()
      : String(row[1] || '').replace(/^'/, '').trim();

    const pinnedVal = row[6] === true || String(row[6]).toUpperCase() === 'TRUE';

    ideas.push({
      id: String(row[0]),
      created_at: createdAt,
      title: String(row[2] || ''),
      content: String(row[3] || ''),
      category: String(row[4] || 'random'),
      tags: tags,
      pinned: pinnedVal
    });
  }

  return ideas.reverse();
}

function saveIdea(payload) {
  if (!payload || !payload.content || !String(payload.content).trim()) {
    throw new Error('Idea content is required.');
  }

  const sheet = getOrCreateSheet();
  const id = Utilities.getUuid();
  const createdAt = new Date().toISOString();
  const title = String(payload.title || '').trim();
  const content = String(payload.content || '').trim();
  const category = String(payload.category || 'random').trim();
  const tags = Array.isArray(payload.tags) ? payload.tags.join(',') : String(payload.tags || '');
  const pinned = Boolean(payload.pinned);

  sheet.appendRow([
    id,
    "'" + createdAt,
    title,
    content,
    category,
    tags,
    pinned
  ]);

  return {
    success: true,
    ideas: getIdeas()
  };
}

function updateIdea(payload) {
  if (!payload || !payload.id) {
    throw new Error('Idea ID is required.');
  }

  const sheet = getOrCreateSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { success: false, ideas: [] };

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(payload.id)) {
      const rowNum = i + 2;
      if (typeof payload.title !== 'undefined') {
        sheet.getRange(rowNum, 3).setValue(String(payload.title || '').trim());
      }
      if (typeof payload.content !== 'undefined') {
        sheet.getRange(rowNum, 4).setValue(String(payload.content || '').trim());
      }
      if (typeof payload.category !== 'undefined') {
        sheet.getRange(rowNum, 5).setValue(String(payload.category || 'random').trim());
      }
      if (typeof payload.tags !== 'undefined') {
        const tagsStr = Array.isArray(payload.tags) ? payload.tags.join(',') : String(payload.tags || '');
        sheet.getRange(rowNum, 6).setValue(tagsStr);
      }
      if (typeof payload.pinned !== 'undefined') {
        sheet.getRange(rowNum, 7).setValue(Boolean(payload.pinned));
      }
      break;
    }
  }

  return {
    success: true,
    ideas: getIdeas()
  };
}

function deleteIdea(id) {
  const sheet = getOrCreateSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { success: false, ideas: [] };

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) {
      sheet.deleteRow(i + 2);
      break;
    }
  }

  return {
    success: true,
    ideas: getIdeas()
  };
}
