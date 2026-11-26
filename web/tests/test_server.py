from http.server import ThreadingHTTPServer
from io import BytesIO
from threading import Thread
from urllib.error import HTTPError
from urllib.request import Request, urlopen
import json
import openpyxl
import pytest
from server import Handler
from architect import DEFAULT_CONFIG


@pytest.fixture(scope='module')
def address():
    server=ThreadingHTTPServer(('127.0.0.1',0),Handler)
    thread=Thread(target=server.serve_forever,daemon=True);thread.start()
    yield f'http://127.0.0.1:{server.server_port}'
    server.shutdown();server.server_close();thread.join(timeout=2)


def post(address,payload):
    return urlopen(Request(address+'/api/generate',json.dumps(payload).encode(),{'Content-Type':'application/json'}))


def test_generate_and_download_real_workbook(address):
    response=post(address,DEFAULT_CONFIG)
    assert response.status==200
    data=json.load(response)
    file=urlopen(address+data['workbook'])
    assert file.headers['Content-Type']=='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    assert 'attachment' in file.headers['Content-Disposition']
    workbook=openpyxl.load_workbook(BytesIO(file.read()),data_only=True)
    assert workbook['Blueprint']['K67'].value>0
    code=urlopen(address+data['code']).read().decode()
    assert 'nn.Linear(5, 4)' in code and 'L.backward()' not in code


def test_reject_invalid_network(address):
    with pytest.raises(HTTPError) as caught:post(address,{'input':{'kind':'Rand'},'layers':[]})
    assert caught.value.code==400
    assert 'layers' in json.load(caught.value)['error']


def test_does_not_expose_source_files(address):
    for path in ['/server.py','/../requirements.txt','/download/not-a-token/architect.xlsx']:
        with pytest.raises(HTTPError) as caught:urlopen(address+path)
        assert caught.value.code==404


def test_page_and_assets_are_self_contained(address):
    assert urlopen(address+'/').status==200
    assert urlopen(address+'/app.js').status==200
    assert urlopen(address+'/assets/ArchitectsDaughter-Regular.ttf').status==200


def test_randomize_endpoint_produces_usable_config(address):
    response=urlopen(address+'/api/randomize')
    assert response.status==200
    config=json.load(response)
    assert 3<=config['input']['batch']<=11
    assert config['layers'][-1]['type'] in ('CELoss','MSELoss')
    assert post(address,config).status==200
