/** @OnlyCurrentDoc */
const pieces = {
  '♙': { player: 'white', piece: 'pawn' },
  '♗': { player: 'white', piece: 'bishop' },
  '♘': { player: 'white', piece: 'knight' },
  '♖': { player: 'white', piece: 'rook' },
  '♕': { player: 'white', piece: 'queen' },
  '♔': { player: 'white', piece: 'king' },
  '♟': { player: 'black', piece: 'pawn' },
  '♝': { player: 'black', piece: 'bishop' },
  '♞': { player: 'black', piece: 'knight' },
  '♜': { player: 'black', piece: 'rook' },
  '♛': { player: 'black', piece: 'queen' },
  '♚': { player: 'black', piece: 'king' },
}

const sheets = {
  moves() { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Moves') },
  board() { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Board') },
  boardState() { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName('BoardState') },
}

const namedRanges = {
  board() { return getBoardRange(sheets.board()) },
  boardState() { return getBoardRange(sheets.boardState()) },
}

let boardColors = {white: null, black: null}

function onOpen(e) {
  boardColors = getBoardColors();

  SpreadsheetApp.getUi()
      .createMenu('Chess')
      .addItem('Reset game', 'exec_resetGame')
      .addToUi();
}

/**
 * @param {ScriptApp.Event} event
 */
function onEdit(event) {
  /** @type {SpreadsheetApp.Range} range */
  const range = event.range;
  const sheet = range.getSheet();

  if (sheet.getName() !== 'Board') return;

  if (!rangeInsideBoard(range)) return;

  formatBoard(sheet);

  const diff = getBoardStateDiff();

  if (range.getNumColumns() > 1 || range.getNumRows() > 1) {
    recordMove(null, null, null, null, diff);
    updateBoardState();
    return;
  }
  
  const newValue = range.getValue();
  const piece = getPiece(newValue);
  if (piece == null) {
    recordMove(null, null, null, null, diff);
    updateBoardState();
    return;
  }

  recordMove(piece.player, piece.piece, null, range.getA1Notation(), diff);
  updateBoardState();
}


/** @param {SpreadsheetApp.Range} range */
function rangeInsideBoard(range) {
  if (range.getRow() > 8) return false;
  if (range.getColumn() > 8) return false;
  return true;
}

/**
 * @param {SpreadsheetApp.Sheet} sheet
 * @return {SpreadsheetApp.Range}
 */
function getBoardRange(sheet) {
  return sheet.getRange('A1:H8');
}

function getBoardColors() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  return {
    black: spreadsheet.getRangeByName('Tile_Black').getBackground(),
    white: spreadsheet.getRangeByName('Tile_White').getBackground(),
  }
}

/**
 * @param {SpreadsheetApp.Sheet} sheet
 */
function formatBoard(sheet) {
  boardColors = getBoardColors();
  const range = getBoardRange(sheet);
  range.setBackground(boardColors.white);
  for (let i = 1; i <= 8; i++) {
    for (let j = 1; j <= 8; j++) {
      if ((i + j) % 2 == 0) continue;
      range.getCell(i, j).setBackground(boardColors.black);
    }
  }
}

function getPiece(stringValue) {
  if (!stringValue || typeof stringValue !== 'string') return null;
  return pieces[stringValue] || null;
}

function resetGame(sheet) {
  const emptyRange = SpreadsheetApp.getActiveSpreadsheet().getRangeByName('EmptyBoard');

  const range = getBoardRange(sheet);
  range.setValues(emptyRange.getValues());
  emptyRange.copyFormatToRange(range.getGridId(), range.getColumn(), range.getLastColumn(), range.getRow(), range.getLastRow());

  const moves = sheets.moves();
  moves.clear();
  moves.appendRow(["time", "player", "piece", "from", "to"]);

  updateBoardState();
}

function getBoardStateDiff() {
  const oldValues = namedRanges.boardState().getValues();
  const newValues = namedRanges.board().getValues();

  return compareBoardStates(oldValues, newValues)
}

function indexToA1Notation(row, column) {
  const columns = 'ABCDEFGH';
  const rows = '12345678';
  
  return columns[column] + rows[row];
}

/**
 * @param {string[][]} oldValues
 * @param {string[][]} newValues
 */
function compareBoardStates(oldValues, newValues) {
  const differences = [];

  for (let i = 0; i < 7; i++) {
    for (let j = 0; j < 7; j++) {
      if (oldValues[i][j] !== newValues[i][j]) {
        differences.push({
          address: indexToA1Notation(i, j),
          oldPiece: getPiece(oldValues[i][j]),
          newPiece: getPiece(newValues[i][j]),
        })
      }
    }
  }

  console.log('diff', differences);

  return differences;
}

function updateBoardState() {
  const values = namedRanges.board().getValues()
  namedRanges.boardState().setValues(values);
}

function recordMove(player, piece, oldPos, newPos, data) {
  const now = new Date();
  const sheet = sheets.moves();
  sheet.appendRow([now, player, piece, oldPos, newPos, JSON.stringify(data)]);
}

function exec_resetGame() {
  resetGame(sheets.board());
}

function exec_formatBoard() {
  formatBoard(sheets.board());
}
