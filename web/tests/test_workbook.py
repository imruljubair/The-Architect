from copy import deepcopy
from io import BytesIO
from pathlib import Path
import ast
import json
import math
import xml.etree.ElementTree as ET
import zipfile
import numpy as np
import openpyxl
import pytest
from architect import generate_workbook, validate_config, DEFAULT_CONFIG
from architect.workbook import lcg

ROOT=Path(__file__).resolve().parents[1]
CASES=json.loads((ROOT/'reference/forward-layouts.json').read_text())


def config_for(rows):
    return {'input':{'kind':rows[0][0],'features':rows[0][1],'batch':rows[0][2]},
            'layers':[{'type':r[0],**({'units':r[1]} if r[0]=='Linear' else {})} for r in rows[1:]]}


@pytest.mark.parametrize('name',CASES)
def test_original_office_script_geometry(name):
    fixture=CASES[name]
    content,code,meta=generate_workbook(config_for(fixture['layers']))
    # Independently captured original Office Script names: every mathematical
    # matrix must occupy exactly the same cells, including intermediate outputs.
    for key,expected in fixture['names'].items():
        if key.startswith('code_') or key in ('torchcode','lossfn'): continue
        assert meta['names'][key]==expected, key
    book=openpyxl.load_workbook(BytesIO(content),data_only=False)
    sheet=book['Blueprint']
    assert sheet['C1'].value=='👷🏼 Blueprint'
    assert sheet['B2'].fill.fgColor.rgb=='FFFFA500'
    assert sheet['B2'].font.name=='Ink Free'
    assert sheet.freeze_panes=='B3'
    assert sheet.row_dimensions[1].height==pytest.approx(40,abs=.3)
    assert sheet.row_dimensions[2].height==pytest.approx(25,abs=.3)
    assert sheet.sheet_view.showGridLines is False
    assert sheet['D20'].border.top.style=='thin' if name=='classification' else True
    assert sheet['K28'].fill.fgColor.rgb=='FFF1F4ED' if name=='classification' else True
    assert book.sheetnames==['Architect','Blueprint','tinyDigits']
    assert all('backward' not in str(cell.value) and 'optimizer' not in str(cell.value) for row in sheet for cell in row)
    ast.parse(code)
    assert 'nn.Sequential(' in code
    assert '.backward(' not in code
    with zipfile.ZipFile(BytesIO(content)) as z:
        assert z.testzip() is None
        assert not any('vbaProject' in p or 'customXml' in p for p in z.namelist())
        # Dynamic array metadata and future function prefixes are present.
        xml=z.read('xl/worksheets/sheet2.xml').decode()
        assert 't="array"' in xml and 'MMULT(' in xml
        assert '#REF!' not in xml
        assert 'LAMBDA(col,' not in xml
        assert '_xlpm.col' in xml
        root=ET.fromstring(xml)
        ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        mean=meta['names']['LossMean']
        from xlsxwriter.utility import xl_rowcol_to_cell
        mean_formula=root.find(f".//s:c[@r='{xl_rowcol_to_cell(mean['r'],mean['c'])}']/s:f",ns)
        assert mean_formula is not None and mean_formula.get('t') is None


def test_full_default_code_layout_matches_original():
    _,_,meta=generate_workbook(DEFAULT_CONFIG)
    assert meta['names']==CASES['classification']['names']


@pytest.mark.parametrize('name',CASES)
def test_cached_results_against_independent_forward_calculation(name):
    config=config_for(CASES[name]['layers'])
    content,_,meta=generate_workbook(config)
    x=lcg(config['input']['features'],config['input']['batch'],102)
    for layer,entry in zip(config['layers'],meta['trace']):
        op=layer['type']
        if op=='Linear':
            augmented=np.vstack([x,np.ones((1,x.shape[1]))])
            x=lcg(layer['units'],x.shape[0]+1)@augmented
        elif op=='ReLU': x=np.maximum(x,0)
        elif op=='Tanh': x=np.tanh(x)
        elif op=='GELU': x=.5*x*(1+np.vectorize(math.erf)(x/math.sqrt(2)))
        elif op=='LayerNorm': x=(x-x.mean(axis=0))/(np.sqrt(x.var(axis=0)+1e-8))
        elif op=='Softmax':
            exp=np.exp(x-x.max(axis=0)); x=exp/exp.sum(axis=0)
        elif op in ('CELoss','MSELoss'):
            targets=np.eye(x.shape[0])[:,np.arange(x.shape[1])%x.shape[0]]
            x=-(targets*np.log(x+1e-9)).sum(axis=0,keepdims=True) if op=='CELoss' else ((x-targets)**2).mean(axis=0,keepdims=True)
        actual=np.array(entry['data'])[:x.shape[0]]
        np.testing.assert_allclose(actual,x,rtol=1e-12,atol=1e-12)
    cached=openpyxl.load_workbook(BytesIO(content),data_only=True)['Blueprint']
    last=meta['names'][meta['trace'][-1]['name']]
    for i in range(last['nr']):
        for j in range(last['nc']): assert cached.cell(last['r']+i+1,last['c']+j+1).value==pytest.approx(x[i,j])


@pytest.mark.parametrize('kind,features',[('Image',3),('tinyDigits',25)])
def test_image_and_digit_inputs(kind,features):
    config={'input':{'kind':kind,'features':features,'batch':3},'layers':[{'type':'Flatten'},{'type':'Linear','units':10},{'type':'Softmax'},{'type':'CELoss'}]}
    content,code,meta=generate_workbook(config)
    assert 'nn.Flatten()' in code
    assert 'nn.Linear(9, 10)' in code if kind=='Image' else 'nn.Linear(25, 10)' in code
    book=openpyxl.load_workbook(BytesIO(content),data_only=True)
    assert len([c for row in book['tinyDigits'] for c in row if isinstance(c.value,(int,float))])==110*25
    assert np.isfinite(np.array(meta['trace'][-1]['data'])).all()
    # The original image band stays at the top, with Flatten underneath it.
    side=5 if kind=='tinyDigits' else features
    assert meta['names']['X']['r']==(7 if kind=='tinyDigits' else 5)
    assert meta['names']['X']['c']==4
    assert meta['names']['X']['nr']==side
    flattened=meta['names']['X_0']
    assert flattened['r']>5+side
    assert flattened['c']==max(side*side,10)+5
    formula_book=openpyxl.load_workbook(BytesIO(content))['Blueprint']
    anchor=formula_book.cell(flattened['r']+1,flattened['c']+1).value.text
    assert 'HSTACK(' in anchor and 'TOCOL(' in anchor
    for pixel in meta['names']:
        if pixel.startswith('image_'):
            assert meta['names'][pixel]['r']+side<=flattened['r']
    # Cached vectors use the row-major order of the visible editable pixels.
    actual=np.array(meta['trace'][0]['data'])[:side*side]
    for j in range(3):
        image=meta['names'][f'image_{j+1}']
        pixels=np.array([[book['Blueprint'].cell(image['r']+r+1,image['c']+c+1).value for c in range(side)] for r in range(side)])
        np.testing.assert_allclose(actual[:,j],pixels.reshape(-1))


@pytest.mark.parametrize('with_loss',[False,True])
def test_tiny_digits_selectors_link_images_flatten_and_targets(with_loss):
    config={'input':{'kind':'tinyDigits','batch':16},'layers':[
        {'type':'Flatten'},{'type':'Linear','units':10},{'type':'Softmax'}
    ]+([{'type':'CELoss'}] if with_loss else [])}
    content,_,meta=generate_workbook(config)
    formulas=openpyxl.load_workbook(BytesIO(content))['Blueprint']
    cached_book=openpyxl.load_workbook(BytesIO(content),data_only=True)
    cached=cached_book['Blueprint']
    from xlsxwriter.utility import xl_rowcol_to_cell
    for j in range(16):
        image=meta['names'][f'image_{j+1}']
        selector_col=image['c']+1
        class_ref=xl_rowcol_to_cell(5,selector_col,True,True)
        sample_ref=xl_rowcol_to_cell(6,selector_col,True,True)
        anchor=formulas.cell(image['r']+1,image['c']+1)
        assert anchor.value.text==f'=OFFSET(tinyDigits!$C$4,7*{class_ref},7*{sample_ref},5,5)'
        for row,maximum in [(6,9),(7,10)]:
            cell=formulas.cell(row,selector_col+1)
            validation=next(v for v in formulas.data_validations.dataValidation if cell.coordinate in v.sqref)
            assert validation.type=='list'
            assert validation.formula1=='"'+','.join(str(i) for i in range(maximum+1))+'"'
        digit=cached.cell(6,selector_col+1).value
        variant=cached.cell(7,selector_col+1).value
        source=cached_book['tinyDigits']
        for r in range(5):
            for c in range(5):
                assert cached.cell(image['r']+r+1,image['c']+c+1).value==pytest.approx(source.cell(4+7*digit+r,3+7*variant+c).value,abs=1e-14)
        if with_loss:
            target=meta['names']['ohe']
            assert formulas.cell(target['r'],target['c']+j+1).value=='='+class_ref
            assert formulas.cell(target['r']+1,target['c']+j+1).value.text.replace('_xlfn.','')==f'=TRANSPOSE(--(SEQUENCE(1,10)=1+{class_ref}))'
            assert [cached.cell(target['r']+r+1,target['c']+j+1).value for r in range(10)]==[int(r==digit) for r in range(10)]
    # Every legal selector combination resolves to the preserved original data.
    dataset=json.loads((ROOT/'architect/tiny-digits.json').read_text())['samples']
    for sample in dataset:
        pixels=[cached_book['tinyDigits'].cell(4+7*sample['digit']+r,3+7*sample['variant']+c).value for r in range(5) for c in range(5)]
        np.testing.assert_allclose(pixels,sample['pixels'])


def test_loss_is_optional_and_consecutive_linear_layers_work():
    c={'input':{'kind':'Rand','features':2,'batch':1},'layers':[{'type':'Linear','units':3},{'type':'Linear','units':1}]}
    data,code,meta=generate_workbook(c)
    assert meta['names']['X_0']['nr']==4
    assert meta['names']['W_1']['nc']==4
    assert 'loss_fn' not in code
    assert 'nn.Linear(3, 1)' in code


@pytest.mark.parametrize('mutate',[
    lambda c:c['input'].update(batch=0), lambda c:c['input'].update(batch=True),
    lambda c:c['layers'][0].update(units=1.5),lambda c:c.update(layers=[]),
    lambda c:c['layers'].insert(0,{'type':'CELoss'}),
    lambda c:c['layers'].__setitem__(-2,{'type':'ReLU'}),
    lambda c:c['layers'].__setitem__(0,{'type':'Attention'}),
])
def test_invalid_configs_are_rejected_before_authoring(mutate):
    c=deepcopy(DEFAULT_CONFIG);mutate(c)
    with pytest.raises(ValueError):generate_workbook(c)


def test_inputs_and_weights_are_editable_numbers_and_outputs_remain_formulas():
    content,_,_=generate_workbook(DEFAULT_CONFIG)
    sheet=openpyxl.load_workbook(BytesIO(content))['Blueprint']
    assert isinstance(sheet['K5'].value,float)
    assert isinstance(sheet['D20'].value,float)
    assert 'MMULT' in sheet['K20'].value.text
    assert sheet['K20'].data_type=='f'
    assert len(sheet.conditional_formatting)>10


@pytest.mark.parametrize('batch',[1,3,11,16])
def test_image_batch_does_not_push_network_to_the_right(batch):
    config={'input':{'kind':'Image','features':4,'batch':batch},'layers':[{'type':'Flatten'},{'type':'Linear','units':8},{'type':'ReLU'}]}
    data,_,meta=generate_workbook(config)
    assert meta['names']['X_0']['c']==21
    assert meta['names']['X_0']['r']>8
    assert meta['names']['W_1']['c']==3
    assert meta['names']['torchcode']['r']>8
    assert meta['names']['torchcode']['c']>meta['names'][f'image_{batch}']['c']+3
    assert meta['names']['X_0']['nc']==batch
