import test from 'node:test';
import assert from 'node:assert/strict';
import {ensureFlatten,isRequiredFlatten} from '../static/editor.mjs';

for(const kind of ['Image','tinyDigits']){
  test(`${kind}: inserts required Flatten and preserves existing layers`,()=>{
    const linear={type:'Linear',units:10};
    const config={input:{kind},layers:[linear]};
    ensureFlatten(config);
    assert.deepEqual(config.layers,[{type:'Flatten'},linear]);
    ensureFlatten(config);
    assert.equal(config.layers.length,2);
    assert.equal(isRequiredFlatten(config,0),true);
    assert.equal(isRequiredFlatten(config,1),false);
    config.layers=[];
    ensureFlatten(config);
    assert.deepEqual(config.layers,[{type:'Flatten'}]);
  });
}

test('Rand layers remain editable without an automatic Flatten',()=>{
  const config={input:{kind:'Rand'},layers:[{type:'Linear',units:4}]};
  ensureFlatten(config);
  assert.equal(config.layers[0].type,'Linear');
  assert.equal(isRequiredFlatten(config,0),false);
});
