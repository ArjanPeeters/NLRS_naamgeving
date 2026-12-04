// node test.js — elke generator moet met de voorbeeldwaarden uit de Excel
// dezelfde naam geven als de (gecachte) RESULTAAT-formule in de Excel.
global.DATA = require('./data.js');
const { GENS, defaults, buildName } = require('./app.js');
const assert = require('assert');

// Bewuste verschillen met de Excel: spaties achter codes ("bwk _") zijn weg,
// en een lege optionele positie geeft geen dubbele underscore.
const norm = s => s.replace(/ +_/g, '_').replace(/_+/g, '_');

for (const g of GENS) {
  const { name, missing } = buildName(g, defaults(g, true));
  assert.strictEqual(norm(name), norm(g.expected), `rij ${g.row}: ${g.title}`);
  assert.deepStrictEqual(missing, [], `rij ${g.row}: verplichte velden leeg`);
  console.log('ok ', name);
}
// lege verplichte positie wordt gemeld, lege optionele vervalt
const types = GENS.find(g => g.row === 17);
assert.strictEqual(buildName(types, { B: 'Binnendeur', C: 'gen' }).name, 'Binnendeur_gen');
assert.strictEqual(buildName(types, { C: 'gen' }).missing.length, 1);
console.log(`${GENS.length} generators gelijk aan de Excel`);
