const test = require('node:test');
const assert = require('node:assert/strict');
const { extractIncome } = require('../api/_guests-bi-ine-report');
test('selects only the specified property, month and income categories', () => {
  const rows = [
    {type:'INCOME',year_month:'2026-10',cc:'H',category:'Accomodation',total_amount:106},
    {type:'INCOME',year_month:'2026-10',cc:'H',category:'Drinks',total_amount:123},
    {type:'INCOME',year_month:'2026-10',cc:'H',category:'Tours',total_amount:999},
    {type:'INCOME',year_month:'2026-10',cc:'A',category:'Accomodation',total_amount:53},
  ];
  assert.deepEqual(extractIncome(rows,'2026-10','H',true),{accommodationGross:106,drinksGross:123});
  assert.deepEqual(extractIncome(rows,'2026-10','A',false),{accommodationGross:53,drinksGross:0});
  assert.deepEqual(extractIncome(rows,'2026-11','H',false),{accommodationGross:null,drinksGross:null});
  assert.deepEqual(extractIncome(rows,'2026-11','H',true),{accommodationGross:null,drinksGross:null});
  assert.deepEqual(extractIncome(rows,'2026-11','H',true,true,true),{accommodationGross:null,drinksGross:0});
  assert.deepEqual(extractIncome(rows,'2026-10','H',false,false),{accommodationGross:null,drinksGross:null});
});
