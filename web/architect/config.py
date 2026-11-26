"""Validated MLP configuration shared by the page and generator."""
from copy import deepcopy

OPERATIONS = ('Linear', 'ReLU', 'Tanh', 'GELU', 'LayerNorm', 'Softmax', 'Flatten', 'CELoss', 'MSELoss')
DEFAULT_CONFIG = {'input': {'kind': 'Rand', 'features': 5, 'batch': 6}, 'layers': [
    {'type': 'Linear', 'units': 4}, {'type': 'ReLU'}, {'type': 'Linear', 'units': 3},
    {'type': 'Softmax'}, {'type': 'CELoss'}]}


def integer(value, label, lo, hi):
    if isinstance(value, bool) or not isinstance(value, (int, float)) or int(value) != value or not lo <= value <= hi:
        raise ValueError(f'{label} must be a whole number from {lo} to {hi}.')
    return int(value)


def validate_config(raw):
    if not isinstance(raw, dict):
        raise ValueError('Provide a network configuration.')
    inp = raw.get('input', {})
    if not isinstance(inp, dict):
        raise ValueError('Provide the input configuration.')
    kind = inp.get('kind', 'Rand')
    if kind not in ('Rand', 'Image', 'tinyDigits'):
        raise ValueError('Input must be Rand, Image, or tinyDigits.')
    batch = integer(inp.get('batch', 6), 'Batch', 1, 16)
    features = 25 if kind == 'tinyDigits' else integer(inp.get('features', 5), 'Input dimension', 1, 32 if kind == 'Rand' else 8)
    layers = raw.get('layers')
    if not isinstance(layers, list) or not 1 <= len(layers) <= 24:
        raise ValueError('Add between 1 and 24 layers.')
    clean = []
    for i, layer in enumerate(layers):
        if not isinstance(layer, dict) or layer.get('type') not in OPERATIONS:
            raise ValueError(f'Choose a supported operation for layer {i + 1}.')
        op = layer['type']
        row = {'type': op}
        if op == 'Linear':
            row['units'] = integer(layer.get('units'), f'Layer {i + 1} dimension', 1, 64)
        if op in ('CELoss', 'MSELoss') and i != len(layers) - 1:
            raise ValueError('A loss must be the final layer.')
        if op == 'CELoss' and (i == 0 or layers[i - 1].get('type') != 'Softmax'):
            raise ValueError('Place Softmax directly before CELoss.')
        clean.append(row)
    if kind != 'Rand' and clean[0]['type'] != 'Flatten':
        raise ValueError('Place Flatten immediately after image input.')
    if clean[0]['type'] in ('CELoss', 'MSELoss'):
        raise ValueError('Add a model layer before the loss.')
    if kind == 'tinyDigits':
        linears = [i for i, l in enumerate(clean) if l['type'] == 'Linear']
        if not linears:
            raise ValueError('tinyDigits needs a Linear layer with 10 outputs.')
        if clean[linears[-1]]['units'] != 10:
            raise ValueError('The final Linear dimension must be 10 for tinyDigits.')
    return {'input': {'kind': kind, 'features': features, 'batch': batch}, 'layers': clean}
