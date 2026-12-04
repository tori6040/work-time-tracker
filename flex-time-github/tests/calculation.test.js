const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const path = require('node:path');
const root = path.join(__dirname, '..');
const server = { Logger: { log() {} } };
vm.createContext(server);
vm.runInContext(fs.readFileSync(path.join(root, 'Code.gs'), 'utf8'), server);
assert.equal(server.runCalculationTests(), '모든 계산 테스트 통과');
const html = fs.readFileSync(path.join(root, 'index.html'), 'utf8');
const script = html.match(/<script>([\s\S]*?)<\/script>/)[1];
new vm.Script(script);
const client = {};
vm.createContext(client);
vm.runInContext(script.slice(script.indexOf('function minutes'), script.indexOf('function fmt')), client);
for (const [start, end, away, returned, expected] of [
  ['08:00', '17:00', '14:00', '15:00', 420],
  ['08:00', '17:00', '11:30', '13:30', 420],
  ['08:00', '17:00', '12:00', '13:00', 480],
  ['06:00', '08:00', '06:15', '07:30', 30],
]) {
  assert.equal(client.calc(start, end, away, returned).work, expected);
  assert.equal(server.calculate_(start, end, away, returned).work, expected);
}
assert.throws(() => client.validateAbsence('08:00', '17:00', '16:00', '18:00'));
console.log('근무시간 및 외출시간 계산 테스트 통과');
