"""Random architecture rules ported from the original RandomInputs Office Script."""
import random
from .config import validate_config

NONLINEARS = ('ReLU', 'Tanh', 'GELU', 'Softmax', 'LayerNorm')
FIRST_CHOICES = ('Rand', 'Rand', 'Rand', 'Image', 'tinyDigits')


def office_script_rows(draw):
    """Reproduce the Office Script's rows, including its random draw order.

    `draw` has the Math.random contract: returns a float in [0, 1).
    """
    def rand_int(low, high):
        return int(draw() * (high - low + 1)) + low

    def pick(items):
        return items[rand_int(0, len(items) - 1)]

    def hidden(previous):
        if previous == 'LayerNorm':
            return 'Linear'
        options = ['Linear'] * 5 + ['ReLU', 'Tanh', 'GELU', 'LayerNorm']
        if previous == 'Linear':
            options = [op for op in options if op not in ('Linear', 'LayerNorm')]
        if previous in NONLINEARS:
            options = [op for op in options if op != previous]
        return pick(options)

    def final(previous):
        options = ['Softmax', 'ReLU', 'Tanh', 'GELU']
        if previous in NONLINEARS:
            options = [op for op in options if op != previous]
        return pick(options)

    total_rows = rand_int(5, 20)
    first = pick(FIRST_CHOICES)
    layers = [first]
    if first in ('Image', 'tinyDigits'):
        layers.append('Flatten')
    while len(layers) < total_rows - 1:
        previous = layers[-1]
        remaining = total_rows - 1 - len(layers)
        if remaining == 1:
            layers.append(final(previous))
            break
        layers.append(hidden(previous))
    loss = pick(['CELoss', 'MSELoss'])
    if loss == 'CELoss':
        layers[-1] = 'Softmax'
        if len(layers) >= 2 and layers[-2] == 'Softmax':
            layers[-2] = pick(['ReLU', 'Tanh', 'GELU'])
    elif layers[-1] == 'Linear':
        layers[-1] = final(layers[-2] if len(layers) >= 2 else '')
    layers.append(loss)

    processed = []
    for i, layer in enumerate(layers):
        if layer == 'LayerNorm':
            continue
        if layer == 'Linear' and i > 0 and layers[i - 1] == 'LayerNorm':
            following = layers[i + 1] if i + 1 < len(layers) else ''
            if following not in ('CELoss', 'MSELoss'):
                processed.append('LayerNorm')
        processed.append(layer)
    layers = processed
    linear_indices = [i for i, op in enumerate(layers) if op == 'Linear']
    last_linear = linear_indices[-1] if linear_indices else -1
    output = []
    for i, op in enumerate(layers):
        dimension = ''
        if op == 'tinyDigits':
            dimension = 5
        elif op == 'Image':
            dimension = rand_int(2, 5)
        elif op in ('Rand', 'Linear'):
            dimension = 10 if first == 'tinyDigits' and op == 'Linear' and i == last_linear else rand_int(4, 11)
        batch = rand_int(3, 11) if i == 0 else ''
        output.append([op, dimension, batch])
    return output


def rows_to_config(rows):
    kind, dimension, batch = rows[0]
    return {
        'input': {'kind': kind, 'features': 25 if kind == 'tinyDigits' else dimension, 'batch': batch},
        'layers': [{'type': op, **({'units': dimension} if op == 'Linear' else {})}
                   for op, dimension, _ in rows[1:]],
    }


def random_structure(draw=None):
    """Draw a structure accepted by the current forward workbook generator.

    The original can occasionally select tinyDigits without any Linear layer.
    Those unusable classifier candidates are redrawn, never silently rewritten.
    """
    draw = draw or random.random
    for _ in range(100):
        candidate = rows_to_config(office_script_rows(draw))
        try:
            return validate_config(candidate)
        except ValueError:
            if candidate['input']['kind'] == 'tinyDigits' and not any(l['type'] == 'Linear' for l in candidate['layers']):
                continue
            raise
    raise ValueError('Could not draw a valid architecture. Please randomize again.')
