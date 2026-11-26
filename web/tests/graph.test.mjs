import test from 'node:test';
import assert from 'node:assert/strict';
import {graphStages,edgePairs,visibleIndices} from '../static/graph.mjs';

test('MLP graph distinguishes dense, elementwise, and reduction connections',()=>{
 const stages=graphStages({input:{kind:'Rand',features:5,batch:6},layers:[{type:'Linear',units:4},{type:'ReLU'},{type:'Linear',units:3},{type:'Softmax'},{type:'CELoss'}]});
 assert.deepEqual(stages.map(s=>s.count),[5,4,4,3,3,1]);
 assert.deepEqual(stages.slice(1).map((s,i)=>edgePairs(stages[i],s).length),[20,4,12,9,3]);
 assert.deepEqual(edgePairs(stages[1],stages[2]),[[0,0],[1,1],[2,2],[3,3]]);
});

test('images flatten to pixel features and large layers retain their real sizes',()=>{
 const stages=graphStages({input:{kind:'Image',features:3,batch:2},layers:[{type:'Flatten'},{type:'Linear',units:64}]});
 assert.equal(stages[0].shape,'3 × 3');
 assert.deepEqual(stages.map(s=>s.count),[9,9,64]);
 assert.equal(edgePairs(stages[1],stages[2]).length,108);
});

test('an unfinished dimension does not invent nodes or connections',()=>{
 const stages=graphStages({input:{kind:'Rand',features:5,batch:1},layers:[{type:'Linear',units:null},{type:'ReLU'}]});
 assert.deepEqual(stages.map(s=>s.count),[5,null,null]);
 assert.deepEqual(edgePairs(stages[0],stages[1]),[]);
});


test('tinyDigits grid expands into the correct row-major Flatten features',()=>{
 const stages=graphStages({input:{kind:'tinyDigits',features:25,batch:3},layers:[{type:'Flatten'},{type:'Linear',units:10}]});
 assert.equal(stages[0].gridSize,5);
 assert.equal(stages[1].gridSize,undefined);
 assert.equal(visibleIndices(stages[0]).length,25);
 assert.deepEqual(visibleIndices(stages[1]),[0,1,2,3,4,5,19,20,21,22,23,24]);
 assert.deepEqual(edgePairs(stages[0],stages[1]),[[0,0],[1,1],[2,2],[3,3],[4,4],[5,5],[19,6],[20,7],[21,8],[22,9],[23,10],[24,11]]);
});
