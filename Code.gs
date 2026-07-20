function _run() { populateSheet(); }

const SHEET_ID = '1VxhFPHlqwq7OFWMjPpmUyxqj2vn0C8_faA_S4lq6HAw';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('27BSD WC2026 — Bracket Performance Flow')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSheet_() {
  return SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
}

function getData() {
  try {
    const sheet = getSheet_();
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 2 || lastCol < 2) return null;
    const vals = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    const headers = vals[0].map(String);
    // Detect format: populateSheet writes Rank | Name | Total Bracket Points | stage...
    // Simple format: Name | stage...
    let nameCol, stageStart;
    if (headers[0].toLowerCase() === 'rank') {
      nameCol = 1; stageStart = 3;
    } else {
      nameCol = 0; stageStart = 1;
    }
    const stages = headers.slice(stageStart).filter(s => s.trim());
    const players = vals.slice(1)
      .filter(row => row[nameCol])
      .map(row => ({
        name: String(row[nameCol]),
        pts: row.slice(stageStart, stageStart + stages.length).map(v => Number(v) || 0)
      }));
    return { stages, players };
  } catch(e) {
    return { error: e.toString() };
  }
}

function saveAllData(data) {
  try {
    const sheet = getSheet_();
    const stages = data.stages;
    const players = data.players;
    players.forEach(p => { p.total = p.pts.reduce((a,b) => a+b, 0); });
    players.sort((a,b) => b.total - a.total);
    let rank = 1;
    for (let i = 0; i < players.length; i++) {
      if (i > 0 && players[i].total === players[i-1].total) {
        players[i].rank = players[i-1].rank;
      } else {
        players[i].rank = rank;
      }
      rank++;
    }
    const headers = ['Rank', 'Name', 'Total Bracket Points'].concat(stages);
    const rows = [headers];
    players.forEach(p => {
      rows.push([p.rank, p.name, p.total].concat(p.pts.slice(0, stages.length)));
    });
    sheet.clearContents();
    sheet.getRange(1, 1, rows.length, headers.length).setValues(rows);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    return { ok: true };
  } catch(e) {
    return { error: e.toString() };
  }
}

function populateSheet() {
  var players = [
    {name:"Chris Condron",       pts:[17,3,24,24,24,16,32]},
    {name:"Fontina Kelley",      pts:[17,4,28,16,16,0,0]},
    {name:"Abigail Chase",       pts:[15,2,24,20,32,16,0]},
    {name:"Brian G",             pts:[16,3,22,20,24,16,32]},
    {name:"Amanda Bradway",      pts:[15,2,22,20,24,0,0]},
    {name:"Dan Goodman",         pts:[13,4,22,20,16,32,0]},
    {name:"mcantone",            pts:[13,2,22,20,24,16,0]},
    {name:"Kara Ford",           pts:[15,2,20,20,32,16,32]},
    {name:"Katherine Lafferty",  pts:[14,2,20,20,24,0,0]},
    {name:"Matthew Coole",       pts:[10,4,26,16,16,16,32]},
    {name:"Edyta Malolepsza",    pts:[12,1,24,16,16,16,0]},
    {name:"Jacquelyn Schneider", pts:[16,2,18,16,32,0,0]},
    {name:"Sofia Sadde",         pts:[16,1,20,12,16,16,0]},
    {name:"Jonathan Lawson",     pts:[16,1,20,12,8,16,0]},
    {name:"Ryn Winner",          pts:[15,1,20,12,16,16,0]},
    {name:"Christina Gearin",    pts:[10,3,22,12,16,16,0]},
    {name:"Sophie Low",          pts:[12,2,20,8,16,0,0]},
    {name:"NUNZIO",              pts:[13,3,22,4,0,0,0]},
    {name:"Allyson Curran",      pts:[9,3,16,8,16,16,0]},
    {name:"Caitlyn",             pts:[7,1,16,8,8,0,0]},
    {name:"Quinton Celuzza",     pts:[8,0,12,4,8,0,0]}
  ];
  var stages = ["Group Stage","Advancing 3rd","Entering Round of 16","Entering Quarterfinal","Entering Semi-Final","Entering Final","Final Results"];
  players.forEach(function(p) {
    p.total = p.pts.reduce(function(a,b){return a+b;},0);
  });
  players.sort(function(a,b){ return b.total - a.total; });
  var rank = 1;
  for (var i = 0; i < players.length; i++) {
    if (i > 0 && players[i].total === players[i-1].total) {
      players[i].rank = players[i-1].rank;
    } else {
      players[i].rank = rank;
    }
    rank++;
  }
  var sheet = getSheet_();
  sheet.clearContents();
  var headers = ['Rank','Name','Total Bracket Points'].concat(stages);
  var rows = [headers];
  players.forEach(function(p) {
    rows.push([p.rank, p.name, p.total].concat(p.pts));
  });
  sheet.getRange(1,1,rows.length,headers.length).setValues(rows);
  sheet.getRange(1,1,1,headers.length).setFontWeight('bold');
  return {ok:true, rows: rows.length-1};
}
