const test = require('node:test');
const assert = require('node:assert/strict');
const { sanitizeIneSettings, validateIneSettings, buildIneReportValues } = require('../api/_guests-bi-ine');
const { sanitizeBiSettings } = require('../api/_bi-settings');

test('settings preserve separate properties and existing BI configuration', () => {
  const result = sanitizeBiSettings({saleItemCategories:[{saleItem:'Tea',saleCategory:'Drinks'}], ine:{properties:{H:{roomsAvailable:21}, A:{roomsAvailable:4}}}});
  assert.equal(result.ine.properties.H.roomsAvailable,21);
  assert.equal(result.ine.properties.A.roomsAvailable,4);
  assert.equal(result.saleItemCategories[0].saleItem,'Tea');
  assert.deepEqual(result.ine.payrollAllocation, {H:50,A:50});
});

test('double beds are saved per property and must be a non-negative integer', () => {
  const settings = sanitizeBiSettings({ine:{properties:{H:{doubleBeds:3},A:{doubleBeds:0}}}});
  assert.equal(settings.ine.properties.H.doubleBeds,3);
  assert.equal(settings.ine.properties.A.doubleBeds,0);
  assert.throws(() => validateIneSettings(sanitizeIneSettings({properties:{H:{doubleBeds:-1}}})), /doubleBeds/);
});

test('allocation must add to 100 and invalid values are rejected', () => {
  assert.doesNotThrow(() => validateIneSettings(sanitizeIneSettings({payrollAllocation:{H:50,A:50}})));
  assert.throws(() => validateIneSettings(sanitizeIneSettings({payrollAllocation:{H:60,A:50}})), /100/);
});

test('report applies VAT, half-cent payroll, leap month and explicit zero days', () => {
  const settings = sanitizeIneSettings({properties:{H:{roomsAvailable:21},A:{roomsAvailable:4}}});
  const args = {settings,month:'2024-02',property:'H',accommodationGross:106,drinksGross:123,payroll:{remuneration:29229.61,charges:6099.87,other:null}};
  const h = buildIneReportValues(args);
  assert.equal(h.openingDays,29); assert.equal(h.accommodation,100); assert.equal(h.drinks,100);
  assert.equal(h.payroll.remuneration,14614.805); assert.equal(h.payroll.charges,3049.935);
  assert.equal(h.payroll.other,null); assert.equal(h.payroll.total,17664.74);
  const a = buildIneReportValues({...args,property:'A',openingDays:0,drinksGross:null,payroll:{remuneration:0,charges:0,other:0}});
  assert.equal(a.openingDays,0); assert.equal(a.drinks,0); assert.equal(a.payroll.total,0); assert.equal(a.propertySettings.roomsAvailable,4);
});

test('missing revenue stays missing and totals are not treated as zero', () => {
  const result = buildIneReportValues({settings:sanitizeIneSettings({}),month:'2026-10',property:'H',accommodationGross:null,drinksGross:0,payroll:null});
  assert.equal(result.accommodation,null); assert.equal(result.revenueTotal,null); assert.equal(result.payroll.remuneration,null); assert.equal(result.payroll.total,null);
});
