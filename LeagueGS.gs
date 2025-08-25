//Created by Cade Larrabee

//Edit the fields below with your values. You can apply for a riot personal API key on the developer website.

const apiKey = 'YOUR PERSONAL USE API KEY HERE';
const region = 'americas';
const riotGameName = 'INGAME NAME';
const riotTagLine = 'NA1';

//
// API CALLS
//

function getPUUID() {
  const url = `https://${region}.api.riotgames.com/riot/account/v1/accounts/by-riot-id/${encodeURIComponent(riotGameName)}/${encodeURIComponent(riotTagLine)}`;
  const resp = UrlFetchApp.fetch(url, { method: 'get', muteHttpExceptions: true, headers: { 'X-Riot-Token': apiKey } });
  if (resp.getResponseCode() !== 200) throw new Error("Error fetching PUUID: " + resp.getContentText());
  return JSON.parse(resp.getContentText()).puuid;
}

function getMatchIds(puuid, count = 20) {
  const url = `https://${region}.api.riotgames.com/lol/match/v5/matches/by-puuid/${puuid}/ids?start=0&count=${count}&queue=420`;
  const resp = UrlFetchApp.fetch(url, { headers: { 'X-Riot-Token': apiKey } });
  return JSON.parse(resp.getContentText());
}

function getMatchDetail(matchId) {
  const url = `https://${region}.api.riotgames.com/lol/match/v5/matches/${matchId}`;
  const resp = UrlFetchApp.fetch(url, { headers: { 'X-Riot-Token': apiKey } });
  return JSON.parse(resp.getContentText());
}

function getMatchTimeline(matchId) {
  const url = `https://${region}.api.riotgames.com/lol/match/v5/matches/${matchId}/timeline`;
  const resp = UrlFetchApp.fetch(url, { headers: { 'X-Riot-Token': apiKey } });
  return JSON.parse(resp.getContentText());
}

function getCSAtMinute(timeline, participantId, minute) {
  const frameIndex = Math.min(minute, timeline.info.frames.length - 1);
  const pf = timeline.info.frames[frameIndex].participantFrames[String(participantId)];
  return pf.minionsKilled + pf.jungleMinionsKilled;
}

//
// FORMATTING
//

function applyCSDiffFormatting(sheet) {
  const csDiffCols = ['G', 'H', 'I']; // CS diff columns
  let rules = sheet.getConditionalFormatRules();

  csDiffCols.forEach(col => {
    if (sheet.getLastRow() > 1) {
      const range = sheet.getRange(`${col}2:${col}${sheet.getLastRow()}`);
      const rule = SpreadsheetApp.newConditionalFormatRule()
        .setGradientMinpointWithValue("#ff0000", SpreadsheetApp.InterpolationType.NUMBER, -50)
        .setGradientMidpointWithValue("#ffffff", SpreadsheetApp.InterpolationType.NUMBER, 0)
        .setGradientMaxpointWithValue("#00ff00", SpreadsheetApp.InterpolationType.NUMBER, 50)
        .setRanges([range])
        .build();
      rules.push(rule);
    }
  });

  sheet.setConditionalFormatRules(rules);
}


function applyGoldDiffFormatting(sheet) {
  let rules = sheet.getConditionalFormatRules();

  if (sheet.getLastRow() > 1) {
    const range = sheet.getRange(`J2:J${sheet.getLastRow()}`); // Column J
    const rule = SpreadsheetApp.newConditionalFormatRule()
      .setGradientMinpointWithValue("#ff0000", SpreadsheetApp.InterpolationType.NUMBER, -5000)
      .setGradientMidpointWithValue("#ffffff", SpreadsheetApp.InterpolationType.NUMBER, 0)
      .setGradientMaxpointWithValue("#00ff00", SpreadsheetApp.InterpolationType.NUMBER, 5000)
      .setRanges([range])
      .build();
    rules.push(rule);
  }

  sheet.setConditionalFormatRules(rules);
}

//
//SPREADSHEET GENERATION
//

function writeMatchHistory() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('match history');
  if (!sheet) sheet = ss.insertSheet('match history');
  //sheet.clearFormats();

  // Headers
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 14).setValues([
      ['Match ID', 'Champion', 'Position', 'Matchup (Team)', 'KDA', 'Won?', 'CSDiff@10', 'CSDiff@20', 'CSDiff@30', 'GoldDiff', 'Date', 'VOD Reviewed?', 'Notes', 'timestamp']
    ]);
  }

  // Existing match IDs
  let existingIdsSet = new Set();
  if (sheet.getLastRow() > 1) {
    const existingIdsValues = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().flat();
    existingIdsSet = new Set(existingIdsValues);
  }

  const puuid = getPUUID();
  const matchIds = getMatchIds(puuid, 20);
  const newMatchIds = matchIds.filter(id => !existingIdsSet.has(id));

  newMatchIds.forEach((matchId) => {
    try {
      const data = getMatchDetail(matchId);
      const timeline = getMatchTimeline(matchId);

      const meIdx = data.metadata.participants.indexOf(puuid);
      if (meIdx < 0) return;

      const p = data.info.participants[meIdx];
      const champ = p.championName;
      const won = p.win;
      const myTeam = p.teamId;
      const myPosition = p.teamPosition;
      const kda = `'${p.kills}/${p.deaths}/${p.assists}`;

      // Enemy laner
      const enemy = data.info.participants.find(x => x.teamId !== myTeam && x.teamPosition === myPosition);
      if (!enemy) return;

      const duration = data.info.gameDuration; // in seconds
      const myPartId = p.participantId;
      const enemyPartId = enemy.participantId;

      // CS differences
      let csDiff10 = "";
      let csDiff20 = "";
      let csDiff30 = "";

      if (duration >= 600) {
        csDiff10 = getCSAtMinute(timeline, myPartId, 10) - getCSAtMinute(timeline, enemyPartId, 10);
        if (duration >= 1200) {
          csDiff20 = getCSAtMinute(timeline, myPartId, 20) - getCSAtMinute(timeline, enemyPartId, 20);
          if (duration >= 1800) {
            csDiff30 = getCSAtMinute(timeline, myPartId, 30) - getCSAtMinute(timeline, enemyPartId, 30);
          }
        }
      }

      // Gold difference
      const myGold = p.goldEarned;
      const enemyGold = enemy.goldEarned;
      const goldDiff = myGold - enemyGold;

      const matchDate = new Date(data.info.gameStartTimestamp);
      const formattedDate = Utilities.formatDate(matchDate, Session.getScriptTimeZone(), "yyyy-MM-dd");
      const timestamp = data.info.gameStartTimestamp; // full datetime in ms

      const enemyChamps = enemy.championName;

      const row = sheet.getLastRow() + 1;
      sheet.getRange(row, 1, 1, 14).setValues([
        [matchId, champ, myPosition, enemyChamps, kda, won ? 'Win' : 'Loss',
          csDiff10, csDiff20, csDiff30, goldDiff, formattedDate, false, '', timestamp]
      ]);

      sheet.getRange(row, 12).insertCheckboxes(); // 'VOD Reviewed?'

    } catch (err) {
      Logger.log(`Error fetching details for ${matchId}: ${err}`);
      const row = sheet.getLastRow() + 1;
      sheet.getRange(row, 1, 1, 1).setValue(matchId + ' error');
    }
  });

  // Sort by Date (column 11), newest first
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, 14)
      .sort({ column: 14, ascending: false });
  }

  // Conditional formatting for Win/Loss column (F)
  const ruleWin = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('Win')
    .setBackground('#b6d7a8')
    .setRanges([sheet.getRange(2, 6, sheet.getLastRow() - 1, 1)])
    .build();

  const ruleLoss = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('Loss')
    .setBackground('#f4cccc')
    .setRanges([sheet.getRange(2, 6, sheet.getLastRow() - 1, 1)])
    .build();

  const rules = sheet.getConditionalFormatRules();
  rules.push(ruleWin, ruleLoss);
  sheet.setConditionalFormatRules(rules);

  //Additional formatting rules

  applyCSDiffFormatting(sheet);
  applyGoldDiffFormatting(sheet);

  //Hide the timestamp in ms, its only for sorting.
  sheet.hideColumn(sheet.getRange(14, 1));
}
