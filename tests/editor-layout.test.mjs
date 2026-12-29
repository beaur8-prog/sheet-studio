import test from 'node:test';
import assert from 'node:assert/strict';
import {androidEditorLayout,androidTabletWindow} from '../src/editor-layout.mjs';

test('Android phone auto layout keeps touch controls in landscape and keyboard-reduced windows',()=>{
  for(const preference of ['auto','touch'])for(const [width,height] of [[412,915],[915,412],[839,900],[1280,599]])
    assert.equal(androidEditorLayout({preference,width,height,finePointer:true,keyboard:true}),'touch');
});
test('Android tablets and explicit PC layout retain commands in short split windows',()=>{
  for(const [width,height] of [[600,340],[420,800],[320,800],[1280,340]]){
    assert.equal(androidEditorLayout({width,height,tablet:true}),'desktop');
    assert.equal(androidEditorLayout({width,height,preference:'desktop'}),'desktop');
    assert.equal(androidEditorLayout({width,height,preference:'touch',tablet:true}),'touch');
  }
  assert.equal(androidEditorLayout({width:300,height:800,tablet:true}),'touch');
});
test('Android tablet classification uses host or physical screen without mistaking a phone rotation',()=>{
  assert.equal(androidTabletWindow({nativeTablet:true,width:420,height:700}),true);
  assert.equal(androidTabletWindow({screenWidth:800,screenHeight:1280,width:420,height:700}),true);
  assert.equal(androidTabletWindow({screenWidth:390,screenHeight:844,width:844,height:390}),false);
  assert.equal(androidTabletWindow({width:1280,height:800}),true);
});
test('large Android editors follow an explicit choice or connected input devices',()=>{
  const size={width:1280,height:800};
  assert.equal(androidEditorLayout(size),'touch');
  assert.equal(androidEditorLayout({...size,finePointer:true}),'desktop');
  assert.equal(androidEditorLayout({...size,keyboard:true}),'desktop');
  assert.equal(androidEditorLayout({...size,preference:'touch',keyboard:true}),'touch');
  assert.equal(androidEditorLayout({...size,preference:'desktop'}),'desktop');
});
