'use strict';
import {renderGraph} from './graph.mjs';
import {randomize,generate} from './backend.mjs';
import {usesImages,ensureFlatten,isRequiredFlatten} from './editor.mjs';
const operations=['Linear','ReLU','Tanh','GELU','LayerNorm','Softmax','Flatten','CELoss','MSELoss'];
const initial={input:{kind:'Rand',features:5,batch:6},layers:[{type:'Linear',units:4},{type:'ReLU'},{type:'Linear',units:3},{type:'Softmax'},{type:'CELoss'}]};
const tbody=document.querySelector('tbody'),form=document.querySelector('form'),status=document.querySelector('#status'),result=document.querySelector('#result');
let config=structuredClone(initial);
function invalidate(){result.hidden=true;status.textContent='';status.className='';renderGraph(config);}
function select(options,value,label,onchange){const el=document.createElement('select');el.setAttribute('aria-label',label);for(const name of options){const o=new Option(name,name);o.selected=name===value;el.add(o);}el.addEventListener('change',()=>{if(onchange(el.value)!==false)invalidate();});return el;}
function numeric(value,label,min,max,onchange){const el=document.createElement('input');el.type='number';el.min=min;el.max=max;el.step='1';el.value=value??'';el.required=true;el.setAttribute('aria-label',label);el.addEventListener('input',()=>{onchange(el.value===''?null:Number(el.value));invalidate();});return el;}
function cell(row,control,inactive=false){const td=row.insertCell();if(inactive)td.className='inactive';if(control)td.append(control);return td;}
function insertLayer(index){if(usesImages(config))index=Math.max(1,index);config.layers.splice(index,0,{type:'Linear',units:4});invalidate();render();tbody.rows[index+1].querySelector('select').focus();}
function rowControls(row,index){
  const controls=cell(row,null,true);controls.className='row-controls';
  const insert=document.createElement('button');insert.type='button';insert.className='insert';insert.textContent='+';
  const label=index===0?'Insert layer after input':`Insert layer after layer ${index}`;
  insert.setAttribute('aria-label',label);insert.title=label;insert.disabled=config.layers.length>=24;
  insert.addEventListener('click',()=>insertLayer(index));if(index>0||!usesImages(config))controls.append(insert);
  if(index>0&&!isRequiredFlatten(config,index-1)){
    const remove=document.createElement('button');remove.type='button';remove.className='remove';remove.textContent='×';
    remove.setAttribute('aria-label',`Remove layer ${index}`);remove.title=`Remove layer ${index}`;
    remove.addEventListener('click',()=>{config.layers.splice(index-1,1);invalidate();render();});controls.append(remove);
  }
}
function render(){
  ensureFlatten(config);
  tbody.replaceChildren();const input=tbody.insertRow();
  cell(input,select(['Rand','Image','tinyDigits'],config.input.kind,'Input type',kind=>{
    if(kind!=='Rand'&&config.layers[0]?.type!=='Flatten'&&config.layers.length>=24){
      render();status.className='error';status.textContent='Remove one layer to make room for the required Flatten layer.';return false;
    }
    config.input.kind=kind;config.input.features=kind==='tinyDigits'?25:5;render();
  }));
  document.querySelector('#dataset-link').hidden=config.input.kind!=='tinyDigits';
  cell(input,config.input.kind==='tinyDigits'?null:numeric(config.input.features,'Input dimension',1,config.input.kind==='Image'?8:32,v=>config.input.features=v),config.input.kind==='tinyDigits');
  cell(input,numeric(config.input.batch,'Batch size',1,16,v=>config.input.batch=v));rowControls(input,0);
  config.layers.forEach((layer,i)=>{
    const row=tbody.insertRow();if(layer.type==='Linear')row.className='linear-row';
    const operation=select(operations,layer.type,`Layer ${i+1} operation`,type=>{layer.type=type;if(type==='Linear')layer.units??=4;else delete layer.units;render();});
    if(isRequiredFlatten(config,i)){operation.disabled=true;operation.title='Flatten is required immediately after image input.';}
    cell(row,operation);
    cell(row,layer.type==='Linear'?numeric(layer.units,`Layer ${i+1} dimension`,1,64,v=>layer.units=v):null,layer.type!=='Linear');
    cell(row,null,true);rowControls(row,i+1);
  });
  document.querySelector('#add').disabled=config.layers.length>=24;renderGraph(config);
}
document.querySelector('#add').addEventListener('click',()=>{config.layers.push({type:'Linear',units:4});invalidate();render();});document.querySelector('#clear').addEventListener('click',()=>{config.layers=[];invalidate();render();});document.querySelector('#reset').addEventListener('click',()=>{config=structuredClone(initial);invalidate();render();});
document.querySelector('#randomize').addEventListener('click',async()=>{
  const button=document.querySelector('#randomize');
  button.disabled=true;
  const previous=JSON.stringify(config);
  try{
    const data=await randomize(message=>{status.textContent=message;});
    if(JSON.stringify(config)!==previous)return;
    config=data;
    invalidate();
    render();
  }catch(error){status.className='error';status.textContent=error.message;}
  finally{button.disabled=false;}
});
form.addEventListener('submit',async event=>{event.preventDefault();const button=document.querySelector('#generate');button.disabled=true;status.className='';status.textContent='Generating workbook…';result.hidden=true;const submitted=JSON.stringify(config);try{const data=await generate(JSON.parse(submitted),message=>{status.textContent=message;});if(JSON.stringify(config)!==submitted){status.textContent='Configuration changed. Generate again to use the current settings.';return;}document.querySelector('#download').href=data.workbook;document.querySelector('#python').href=data.code;result.hidden=false;status.textContent='Workbook ready.';}catch(error){status.className='error';status.textContent=error.message;}finally{button.disabled=false;}});
render();
