from pathlib import Path
import json
import random
import pytest
from architect import validate_config, generate_workbook
from architect.random_structure import office_script_rows, rows_to_config, random_structure

FIXTURES=json.loads((Path(__file__).resolve().parents[1]/'reference/random-structures.json').read_text())


def lcg_draw(seed):
    def draw():
        nonlocal seed
        seed=(1664525*seed+1013904223)&0xffffffff
        return seed/4294967296
    return draw


@pytest.mark.parametrize('fixture',FIXTURES,ids=lambda c:str(c['seed']))
def test_rows_and_random_consumption_match_original_office_script(fixture):
    source=lcg_draw(fixture['seed']);calls=0
    def draw():
        nonlocal calls
        calls+=1
        return source()
    assert office_script_rows(draw)==fixture['rows']
    assert calls==fixture['draws']


def test_random_structures_follow_original_ranges_and_transitions():
    seen=set()
    for seed in range(500):
        config=random_structure(random.Random(seed).random)
        assert validate_config(config)==config
        inp,layers=config['input'],config['layers'];seen.add(inp['kind'])
        assert 3<=inp['batch']<=11
        if inp['kind']=='Rand':assert 4<=inp['features']<=11
        if inp['kind']=='Image':assert 2<=inp['features']<=5
        if inp['kind']!='Rand':assert layers[0]['type']=='Flatten'
        assert layers[-1]['type'] in ('CELoss','MSELoss')
        if layers[-1]['type']=='CELoss':assert layers[-2]['type']=='Softmax'
        for i,layer in enumerate(layers):
            if layer['type']=='Linear':
                assert 4<=layer['units']<=11
                if i>0:assert layers[i-1]['type']!='Linear'
            if layer['type']=='LayerNorm':assert layers[i+1]['type']=='Linear'
        if inp['kind']=='tinyDigits':assert [l for l in layers if l['type']=='Linear'][-1]['units']==10
    assert seen=={'Rand','Image','tinyDigits'}


@pytest.mark.parametrize('seed',[1,4,8,12,23])
def test_randomized_network_can_generate_workbook(seed):
    config=random_structure(random.Random(seed).random)
    content,code,meta=generate_workbook(config)
    assert content[:2]==b'PK'
    assert len(meta['trace'])==len(config['layers'])
    assert 'nn.Sequential' in code
