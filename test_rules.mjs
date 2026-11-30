// node test_rules.mjs — поиск по правилам из index.html: какие слова находятся в тексте PDF.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const html = readFileSync(new URL('./index.html', import.meta.url), 'utf8');
const block = html.slice(html.indexOf('/* ---------- Поиск по правилам'), html.indexOf('/* ---------- Конец поиска по правилам'));
const wordRe = vm.runInContext(`${block}\nwordRe`, vm.createContext({}));
const find = (q, text) => [...text.matchAll(wordRe(q))].map(m => m[0]);

// с начала слова, без учёта регистра
assert.deepEqual(find('Ход', 'Ход. В свой ход, ходы и ХОДИТЬ'), ['Ход', 'ход', 'ход', 'ХОД']);
assert.deepEqual(find('ход', 'находится, входит, выход'), []);
// перенос внутри слова; хвост перенесённого слова — не начало нового
assert.deepEqual(find('действует', 'карта дей-\nствует, дей­ствует'), ['дей-\nствует', 'дей­ствует']);
assert.deepEqual(find('ход', 'фишка на-\nходится'), []);
// обычный дефис — граница слов, дефис в запросе может стоять в конце строки
assert.deepEqual(find('то', 'какой-то'), ['то']);
assert.deepEqual(find('мини-игра', 'мини-\nигра'), ['мини-\nигра']);
// «е» и «ё» — одно и то же, фраза может переходить на другую строку
assert.deepEqual(find('счет', 'Счёт'), ['Счёт']);
assert.deepEqual(find('  ход  игрока ', 'ход\nигрока'), ['ход\nигрока']);
// знаки ищутся как есть
assert.deepEqual(find('+1 (2', 'получите +1 (2 карты)'), ['+1 (2']);

console.log('поиск по правилам: все проверки прошли');
