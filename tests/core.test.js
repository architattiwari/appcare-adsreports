const test=require('node:test'),assert=require('node:assert');
const C=require('../js/core.js');
test('number parsing',()=>{assert.strictEqual(C.num('Rs. 500'),500);assert.strictEqual(C.num('₹1,23,456.50'),123456.5);assert.strictEqual(C.num('INR 70'),70);assert.strictEqual(C.num(''),null);assert.strictEqual(C.num('abc'),null);});
