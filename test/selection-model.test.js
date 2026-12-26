'use strict';
const assert=require('node:assert/strict');const {test}=require('node:test');const SelectionModel=require('../src/renderer/selection-model');
test('selection supports one record and cancellation',()=>{const s=new SelectionModel();s.toggle('stable-id',true);assert.equal(s.size,1);assert.equal(s.has('stable-id'),true);s.clear();assert.equal(s.size,0)});
test('selection supports multiple records and page selection',()=>{const s=new SelectionModel();s.selectPage(['a','b','c']);assert.deepEqual([...s],['a','b','c']);s.clearPage(['a','c']);assert.deepEqual([...s],['b'])});
test('selection remains stable across pages',()=>{const s=new SelectionModel();s.selectPage(['page1-a','page1-b']);s.selectPage(['page2-a']);s.clearPage(['page2-a']);assert.deepEqual([...s],['page1-a','page1-b'])});
