// Loads the cleaning rules the same way the page does.
const fs = require('fs'), path = require('path'), XLSX = require('@e965/xlsx');
const read = f => fs.readFileSync(path.join(__dirname, '../src', f), 'utf8').replace(/if \(typeof module.*/, '');
const api = new Function(read('engine.js') + read('clean.js') + ';return {openFile,cleanSheet,makeBook,stripChars,trimEdges,toNumber}')();
module.exports = { api, XLSX };
