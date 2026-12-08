/** 가로세로 낱말퀴즈 v1.1.1 — Google Apps Script (시트에 바인딩) */
const APP = { RESULTS: '_응답기록', CONFIG: '_설정', MAX_WORDS: 80, MAX_SIZE: 65 };

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('가로세로 낱말퀴즈')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getQuizzes() {
  // 안내사항, 사용법, 응답기록 등 문제/정답 헤더가 없는 시트는 퀴즈가 아닙니다.
  // 개별 안내 시트 때문에 전체 퀴즈 목록이 로딩 실패하지 않도록 먼저 판별합니다.
  const sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  const quizzes = [];
  for (const sheet of sheets) {
    if (sheet.getName().startsWith('_') || !isQuizSheet_(sheet)) continue;
    const count = parseRows_(sheet).length;
    if (count > 0) quizzes.push({name: sheet.getName(), count});
  }
  return quizzes;
}

function isQuizSheet_(sheet) {
  if (sheet.getLastRow() < 1 || sheet.getLastColumn() < 1) return false;
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn())
    .getDisplayValues()[0].map(v => String(v).trim().replace(/\s/g, ''));
  return headers.includes('문제') && headers.includes('정답');
}

function getPuzzle(sheetName) {
  const sheet = getQuizSheet_(sheetName);
  const words = parseRows_(sheet);
  if (!words.length) throw new Error('이 시트에 사용 가능한 문제가 없습니다.');
  const placed = layout_(words);
  return sanitizePuzzle_(sheetName, placed);
}

function submitPuzzle(payload) {
  if (!payload || typeof payload.sheetName !== 'string') throw new Error('잘못된 요청입니다.');
  const sheet = getQuizSheet_(payload.sheetName);
  const rawWords = layout_(parseRows_(sheet));
  const normalized = sanitizePuzzle_(sheet.getName(), rawWords);
  const positions = new Map(normalized.words.map(w=>[w.id,w]));
  const words = rawWords.map(w=>({...w,row:positions.get(w.id).row,col:positions.get(w.id).col}));
  const inputs = payload.cells && typeof payload.cells === 'object' ? payload.cells : {};
  const answers = words.map(w => {
    const typed = Array.from({length:w.letters.length}, (_,i) => {
      const y = w.row + (w.direction === '세로' ? i : 0);
      const x = w.col + (w.direction === '가로' ? i : 0);
      const v = String(inputs[`${y},${x}`] || '').trim().normalize('NFC').toUpperCase();
      return Array.from(v)[0] || '';
    });
    const response = typed.join('');
    return { id: w.id, status: typed.every(Boolean) ? (response === w.answer ? 'correct' : 'wrong') : 'blank' };
  });
  const correct = answers.filter(v=>v.status==='correct').length;
  const wrong = answers.filter(v=>v.status==='wrong').length;
  const blank = answers.filter(v=>v.status==='blank').length;
  const nickname = String(payload.nickname || '익명').trim().slice(0,40) || '익명';
  saveResult_([new Date(), sheet.getName(), nickname, words.length, correct, wrong, blank]);
  return { total: words.length, correct, wrong, blank, answers };
}

function saveResult_(record) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const book = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = book.getSheetByName(APP.RESULTS);
    if (!sheet) {
      sheet = book.insertSheet(APP.RESULTS);
      sheet.appendRow(['제출일시','퀴즈','학생 이름/별명','총 문제','정답','오답','미응답']);
      sheet.setFrozenRows(1);
      sheet.getRange('A1:G1').setFontWeight('bold').setBackground('#e0e7ff');
    }
    sheet.appendRow(record);
  } finally { lock.releaseLock(); }
}

function getQuizSheet_(name) {
  if (!name || name.startsWith('_')) throw new Error('허용되지 않은 퀴즈입니다.');
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error('퀴즈를 찾을 수 없습니다.');
  if (!isQuizSheet_(sheet)) throw new Error('퀴즈 시트의 첫 행에 문제, 정답 열이 필요합니다.');
  return sheet;
}

function parseRows_(sheet) {
  const values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) return [];
  const head = values[0].map(v => String(v).trim().replace(/\s/g, ''));
  const q = head.indexOf('문제');
  const a = head.indexOf('정답');
  const enabled = head.indexOf('사용');
  // 이전 v1.0 데이터(방향/행/열 열 포함)도 문제와 정답만 읽어 자동 배치합니다.
  if (q < 0 || a < 0) throw new Error(`${sheet.getName()}: 첫 행에 문제, 정답 열이 필요합니다.`);
  const parsed = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (enabled >= 0 && ['N', 'NO', 'FALSE', '0', '미사용'].includes(String(row[enabled]).trim().toUpperCase())) continue;
    const clue = String(row[q] || '').trim();
    const answer = String(row[a] || '').replace(/\s+/g, '').normalize('NFC').toUpperCase();
    if (!clue && !answer) continue;
    if (!clue || !answer) throw new Error(`${sheet.getName()} ${i + 1}행: 문제 또는 정답이 비었습니다.`);
    const letters = Array.from(answer);
    if (letters.length < 2 || letters.length > 20) throw new Error(`${sheet.getName()} ${i + 1}행: 정답은 2~20글자여야 합니다.`);
    if (!letters.every(ch => /^[가-힣A-Z0-9]$/u.test(ch))) throw new Error(`${sheet.getName()} ${i + 1}행: 정답에는 완성형 한글·영문·숫자만 입력하세요.`);
    parsed.push({ id: `w${i + 1}`, clue, answer, letters, sourceRow: i + 1 });
    if (parsed.length > APP.MAX_WORDS) throw new Error(`문제는 ${APP.MAX_WORDS}개까지 지원합니다.`);
  }
  return parsed;
}

function layout_(words) {
  // 동일한 문제 데이터라면 항상 같은 배치가 나오므로 서버 채점과 위치가 일치합니다.
  const board = new Map();
  const placed = [];
  const coord = (r, c) => `${r},${c}`;
  const other = d => d === '가로' ? '세로' : '가로';
  function extent(word, row, col, direction) {
    return { minR: row, minC: col,
      maxR: row + (direction === '세로' ? word.letters.length - 1 : 0),
      maxC: col + (direction === '가로' ? word.letters.length - 1 : 0) };
  }
  function boxScore(w, row, col, direction) {
    const rectangles = placed.map(p => extent(p, p.row, p.col, p.direction));
    rectangles.push(extent(w, row, col, direction));
    const minR = Math.min(...rectangles.map(x => x.minR));
    const minC = Math.min(...rectangles.map(x => x.minC));
    const height = Math.max(...rectangles.map(x => x.maxR)) - minR + 1;
    const width = Math.max(...rectangles.map(x => x.maxC)) - minC + 1;
    return height * width + Math.abs(height - width) * 0.5;
  }
  function canPlace(w, row, col, direction) {
    const vertical = direction === '세로';
    if (row < 0 || col < 0 || row + (vertical ? w.letters.length : 1) > APP.MAX_SIZE ||
        col + (vertical ? 1 : w.letters.length) > APP.MAX_SIZE) return -1;
    const before = board.get(coord(row - (vertical ? 1 : 0), col - (vertical ? 0 : 1)));
    const after = board.get(coord(row + (vertical ? w.letters.length : 0), col + (vertical ? 0 : w.letters.length)));
    if (before || after) return -1;
    let crosses = 0;
    for (let i = 0; i < w.letters.length; i++) {
      const r = row + (vertical ? i : 0), c = col + (vertical ? 0 : i);
      const old = board.get(coord(r, c));
      if (old) {
        if (old.letter !== w.letters[i] || old.dirs.includes(direction)) return -1;
        crosses++;
      } else {
        if (vertical ? (board.has(coord(r, c - 1)) || board.has(coord(r, c + 1))) :
          (board.has(coord(r - 1, c)) || board.has(coord(r + 1, c)))) return -1;
      }
    }
    return crosses;
  }
  function insert(w, row, col, direction) {
    const vertical = direction === '세로';
    placed.push({ ...w, row, col, direction });
    w.letters.forEach((letter, i) => {
      const key = coord(row + (vertical ? i : 0), col + (vertical ? 0 : i));
      const old = board.get(key);
      board.set(key, { letter, dirs: [...(old ? old.dirs : []), direction] });
    });
  }
  const pending = words.slice().sort((a, b) => b.letters.length - a.letters.length || a.sourceRow - b.sourceRow);
  if (!pending.length) return placed;
  insert(pending.shift(), 22, 22, '가로');
  // 단순 순차 탐욕 배치보다 먼저 교차 가능성이 큰 단어를 배치합니다.
  // 단어마다 가로/세로를 모두 탐색하며 교차 수와 낱말판 크기로 선택합니다.
  while (pending.length) {
    let best = null;
    for (let wi = 0; wi < pending.length; wi++) {
      const w = pending[wi];
      for (const p of placed) {
        for (let j = 0; j < p.letters.length; j++) {
          for (let i = 0; i < w.letters.length; i++) {
            if (w.letters[i] !== p.letters[j]) continue;
            const direction = other(p.direction);
            const row = p.row + (p.direction === '세로' ? j : 0) - (direction === '세로' ? i : 0);
            const col = p.col + (p.direction === '가로' ? j : 0) - (direction === '가로' ? i : 0);
            const crosses = canPlace(w, row, col, direction);
            if (crosses < 1) continue;
            const area = boxScore(w, row, col, direction);
            const score = crosses * 10000 - area;
            if (!best || score > best.score || (score === best.score && w.sourceRow < best.word.sourceRow))
              best = { word: w, wi, row, col, direction, score };
          }
        }
      }
    }
    if (best) {
      insert(best.word, best.row, best.col, best.direction);
      pending.splice(best.wi, 1);
      continue;
    }
    // 교차할 수 없는 단어는 독립 구역에 배치하되 나머지 모든 문항을 누락 없이 표시합니다.
    // 가능하면 기존 낱말판에 가까운 빈 공간을 고릅니다.
    const w = pending.shift();
    let fallback = null;
    const countAcross = placed.filter(p => p.direction === '가로').length;
    const countDown = placed.length - countAcross;
    const preferred = countAcross > countDown ? '세로' : '가로';
    for (const direction of [preferred, other(preferred)]) {
      for (let row = 0; row < APP.MAX_SIZE; row++) {
        for (let col = 0; col < APP.MAX_SIZE; col++) {
          if (canPlace(w, row, col, direction) !== 0) continue;
          const score = boxScore(w, row, col, direction);
          if (!fallback || score < fallback.score)
            fallback = { row, col, direction, score };
        }
      }
    }
    if (!fallback) throw new Error('낱말판 공간이 부족합니다. 사용 문항 수를 줄여 주세요.');
    insert(w, fallback.row, fallback.col, fallback.direction);
  }
  return placed;
}

function sanitizePuzzle_(name, words) {
  const minRow=Math.min(...words.map(w=>w.row));
  const minCol=Math.min(...words.map(w=>w.col));
  const result=words.map(w=>({
    id:w.id, direction:w.direction, clue:w.clue,
    row:w.row-minRow,col:w.col-minCol,length:w.letters.length
  }));
  const maxRow=Math.max(...result.map(w=>w.row+(w.direction==='세로'?w.length-1:0)));
  const maxCol=Math.max(...result.map(w=>w.col+(w.direction==='가로'?w.length-1:0)));
  const cells={};
  result.forEach(w=>{for(let i=0;i<w.length;i++){
    const row=w.row+(w.direction==='세로'?i:0),col=w.col+(w.direction==='가로'?i:0);
    const key=`${row},${col}`;
    if(!cells[key])cells[key]={row,col,wordIds:[],numbers:[]};
    cells[key].wordIds.push(w.id);
  }});
  const nums={};let next=1;
  result.slice().sort((a,b)=>a.row-b.row||a.col-b.col).forEach(w=>{
    const k=`${w.row},${w.col}`;if(!nums[k])nums[k]=next++;
    w.number=nums[k];
  });
  Object.values(cells).forEach(c=>c.number=nums[`${c.row},${c.col}`]||null);
  return {name,rows:maxRow+1,cols:maxCol+1,words:result,cells:Object.values(cells)};
}
