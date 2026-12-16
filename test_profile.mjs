// node test_profile.mjs — профиль игрока из index.html: соперники, личные рекорды, серии, коронная игра.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const html = readFileSync(new URL('./index.html', import.meta.url), 'utf8');
const line = start => html.split('\n').find(l => l.startsWith(start));
const between = (a, b) => html.slice(html.indexOf(a), html.indexOf(b));
const ctx = vm.createContext({ db: {} });
vm.runInContext(['const COL =', 'const LOG =', 'const num =', 'const norm =', 'const byName =', 'const splitNames =', 'const scorePart =', 'const parseScores ='].map(line)
  .concat(html.slice(html.indexOf('function parseDate('), html.indexOf('\n}', html.indexOf('function parseDate(')) + 2), between('/* ---------- Профиль: соперники', '// Профиль игрока —')).join('\n'), ctx);
const run = () => JSON.parse(JSON.stringify(vm.runInContext("playerExtras('Аня')", ctx)));
const play = (day, game, winners, scores = '', players = 'Аня, Боря') => ({ Дата: `${day}.12.2026`, Игра: game, Игроки: players, Победители: winners, Очки: scores });

ctx.db.games = [{ Название: 'Ханаби', Coop: 1 }, { Название: 'Brass', Noncoop: 1 }];
ctx.db.log = [
  play('05', 'Brass', 'Аня', 'Аня: 90, Боря: 120'),  // записана первой, но по дате — последняя
  play('01', 'Brass', 'Аня', 'Аня: 110'),
  play('02', 'Brass', 'Боря'),
  play('03', 'Brass', 'Аня, Боря'),                  // победили оба — в счёт никому
  play('04', 'Ханаби', 'Аня, Боря', 'Аня: 25'),      // кооператив
  play('06', 'Brass', 'Боря', 'Боря: 999', 'Боря'),  // без Ани
];
assert.deepEqual(run(), {
  streak: 3, longest: 3,
  crown: { name: 'Brass', n: 4, w: 3 },
  rivals: [{ name: 'Боря', n: 4, w: 2, l: 1 }],
  records: [{ game: 'Ханаби', v: 25, house: true }, { game: 'Brass', v: 110, house: false }],
});
ctx.db.log = [];
assert.deepEqual(run(), { streak: 0, longest: 0, crown: null, rivals: [], records: [] });
console.log('профиль игрока: все проверки прошли');
