"""Native Python/XlsxWriter port of The Architect's forward Blueprint.

Geometry and styles follow the preserved Office Script. No Office Script, Node,
Excel installation, macro, or Python-in-Excel subscription is used at runtime.
"""
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
import json
import math
import numpy as np
import xlsxwriter
from xlsxwriter.utility import xl_range_abs, xl_rowcol_to_cell
from .config import validate_config

ROOT = Path(__file__).resolve().parent
BLUE, RED, GREEN, PALE = '#6495ED', '#FF6347', '#228B22', '#98FB98'
BASE = {'font_name': 'Ink Free', 'font_size': 7, 'align': 'center', 'valign': 'vcenter', 'num_format': '0.##;-0.##;0'}
SUB = str.maketrans('0123456789', '₀₁₂₃₄₅₆₇₈₉')


def sub(index):
    return str(index).translate(SUB)


def lcg(rows, cols, seed=42, low=-1, high=1):
    state = seed & 0xffffffff
    data = []
    for _ in range(rows * cols):
        state = (1664525 * state + 1013904223) & 0xffffffff
        data.append(low + state / 4294967296 * (high - low))
    return np.array(data).reshape(rows, cols)


@dataclass
class Matrix:
    row: int
    col: int
    data: np.ndarray

    @property
    def rows(self): return self.data.shape[0]
    @property
    def cols(self): return self.data.shape[1]
    @property
    def ref(self):
        return xl_range_abs(self.row, self.col, self.row + self.rows - 1, self.col + self.cols - 1)
    def without_bias(self): return Matrix(self.row, self.col, self.data[:-1])


class Blueprint:
    def __init__(self, book, config):
        self.book, self.config = book, config
        self.sheet = book.add_worksheet('Blueprint')
        self.sheet.hide_gridlines(2)
        self.sheet.hide_row_col_headers()
        self.sheet.freeze_panes(2, 1)
        self.sheet.set_tab_color('#4169E1')
        self.sheet.set_default_row(20)
        self.sheet.set_row(0, 40)
        self.sheet.set_row(1, 25)
        # Office Scripts column widths are in points; XlsxWriter pixels are 4/3 points.
        self.sheet.set_column_pixels(0, 255, 20 * 4 / 3)
        self.sheet.set_column_pixels(0, 0, 25 * 4 / 3)
        self.sheet.set_zoom(85)
        self.cells, self.merges, self.names, self.scales = {}, [], {}, []
        self.image_scales = []
        self.formats = {}
        self.text(0, 2, '👷🏼 Blueprint', font_size=25, font_color='#800000', align='left')
        self.link(0, 0, 'Architect!A1', '⏎', font_size=15)
        self.weights = []
        self.trace = []

    def fmt(self, **style):
        key = tuple(sorted((BASE | style).items()))
        if key not in self.formats:
            self.formats[key] = self.book.add_format(dict(key))
        return self.formats[key]

    def text(self, row, col, value, **style):
        previous = self.cells.get((row, col), {})
        self.cells[row, col] = {'value': value, 'style': previous.get('style', {}) | style}

    def style(self, r1, c1, r2, c2, **style):
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                cell = self.cells.setdefault((r, c), {'value': '', 'style': {}})
                cell['style'].update(style)

    def merge(self, r1, c1, r2, c2, value, **style):
        self.merges.append((r1, c1, r2, c2))
        self.text(r1, c1, value, **style)
        self.style(r1, c1, r2, c2, **style)

    def link(self, row, col, target, label, **style):
        self.text(row, col, label, font_color='#808080', **style)
        self.cells[row, col]['link'] = target

    def name(self, name, matrix):
        self.names[name] = matrix
        self.book.define_name('Blueprint!' + name, '=Blueprint!' + matrix.ref)

    def heading(self, row, col, text):
        self.text(row, col, text, font_size=11, align='left')

    def equation(self, row, col, text):
        self.text(row, col, '✏️ ' + text, font_size=9, font_color='#FF0000', align='left')

    def matrix(self, row, col, data, formula=None, bias=False, palette=(BLUE, RED), weight=False, image=False):
        data = np.asarray(data, dtype=float)
        if data.ndim == 1: data = data.reshape(1, -1)
        if not np.isfinite(data).all():
            raise ValueError('The network produced non-finite values. Use smaller dimensions or add LayerNorm.')
        if bias: data = np.vstack([data, np.ones((1, data.shape[1]))])
        matrix = Matrix(row, col, data)
        nr = matrix.rows - int(bias)
        for i in range(matrix.rows):
            for j in range(matrix.cols):
                style = {}
                if i < nr:
                    style = {'left': 1 if not weight or j == 0 else 0,
                             'right': 1 if not weight or j == matrix.cols - 1 else 0,
                             'top': 1 if weight or i == 0 else 0,
                             'bottom': 1 if weight or i == nr - 1 else 0,
                             'border_color': '#000000'}
                    if image:
                        style.update(left=2 if j == 0 else 0,
                                     right=2 if j == matrix.cols - 1 else 0,
                                     top=2 if i == 0 else 0,
                                     bottom=2 if i == nr - 1 else 0)
                self.text(row + i, col + j, float(data[i, j]), **style)
        if formula:
            if bias:
                formula = f'=VSTACK({formula.lstrip("=")},SEQUENCE(1,{matrix.cols})*0+1)'
            self.cells[row, col]['formula'] = formula
            self.cells[row, col]['array_shape'] = data.shape
        (self.image_scales if image else self.scales).append((row, col, row + nr - 1, col + matrix.cols - 1, palette))
        return matrix

    def header(self, start, end, text, color):
        self.merge(1, start, 1, end, text, font_size=15, bg_color=color, bottom=2, bottom_color='#A6A6A6')

    def arrows(self, row, col, count):
        for j in range(count): self.text(row, col + j, '↓', font_size=9, font_color=BLUE)

    def band(self, start, end, index, op, right):
        bg = '#E0F0F0' if index % 2 == 0 else '#F1F4ED'
        # Apply behind pre-existing content; matrices keep their borders and CF.
        self.style(start, 1, end, right, bg_color=bg)
        self.merge(start, 0, end, 0, f'{index}. {op}', rotation=90, bold=True,
                   font_size=16, font_color='#FFFFFF', bg_color='#305858' if index % 2 == 0 else '#6F7368')

    def flush(self):
        merged_children = set()
        for r1, c1, r2, c2 in self.merges:
            cell = self.cells[r1, c1]
            self.sheet.merge_range(r1, c1, r2, c2, '', self.fmt(**cell['style']))
            merged_children.update((r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1) if (r, c) != (r1, c1))
        for (r, c), cell in sorted(self.cells.items()):
            if (r, c) in merged_children: continue
            fmt = self.fmt(**cell['style'])
            if 'formula' in cell:
                if 'array_shape' in cell:
                    nr, nc = cell['array_shape']
                    self.sheet.write_dynamic_array_formula(r, c, r + nr - 1, c + nc - 1, cell['formula'], fmt, cell['value'])
                else:
                    self.sheet.write_formula(r, c, cell['formula'], fmt, cell['value'])
            elif 'link' in cell:
                self.sheet.write_url(r, c, 'internal:' + cell['link'], fmt, str(cell['value']))
            else:
                self.sheet.write(r, c, cell['value'], fmt)
        for r1, c1, r2, c2, palette in self.scales:
            if r2 < r1: continue
            self.sheet.conditional_format(r1, c1, r2, c2, {
                'type': '3_color_scale', 'min_type': 'min', 'min_color': palette[0],
                'mid_type': 'percentile', 'mid_value': 50, 'mid_color': '#F5F5F5',
                'max_type': 'max', 'max_color': palette[1]})
        for r1, c1, r2, c2, palette in self.image_scales:
            self.sheet.conditional_format(r1, c1, r2, c2, {
                'type': '2_color_scale', 'min_type': 'num', 'min_value': 0, 'min_color': palette[0],
                'max_type': 'num', 'max_value': 1, 'max_color': palette[1]})
        self.sheet.set_landscape()
        self.sheet.fit_to_pages(1, 0)
        self.sheet.print_area(0, 0, max(r for r, _ in self.cells), max(c for _, c in self.cells))


def make_input(b, layers):
    inp = b.config['input']; kind, d, batch = inp['kind'], inp['features'], inp['batch']
    dims = [d if kind == 'Rand' else d * d if kind == 'Image' else 25] + [l['units'] for l in layers if l['type'] == 'Linear']
    col = max(dims) + 5
    b.col, b.batch = col, batch
    loss = layers[-1]['type'] if layers[-1]['type'].endswith('Loss') else None
    outputs = dims[-1]
    bias = layers[0]['type'] == 'Linear'
    if kind == 'Rand':
        b.heading(3, col, 'X=Rand')
        x = b.matrix(4, col, lcg(d, batch, 102), bias=bias)
        cursor = 4 + x.rows
        code_top = cursor - 3
    else:
        side = 5 if kind == 'tinyDigits' else d
        images, classes = [], []
        b.image_sources = []
        b.image_class_cells = []
        b.heading(3, 4, f'X = {kind} ({side}x{side})')
        dataset = json.loads((ROOT / 'tiny-digits.json').read_text())['samples'] if kind == 'tinyDigits' else None
        for j in range(batch):
            sample = dataset[(j * 11) % len(dataset)] if dataset else None
            data = np.array(sample['pixels']).reshape(side, side) if sample else lcg(side, side, 201 + j * 100, 0, 1)
            images.append(data); classes.append(sample['digit'] if sample else j % outputs)
            image_col = 4 + j * (side + 1)
            b.heading(4, image_col, f'Image # {j + 1}')
            image_row, image_formula = 5, None
            if sample:
                # Match displayImages2: both the image and OHE read the
                # class selector; the sample selector chooses its variant.
                selector_col = image_col + 1
                for row, label, value, maximum in (
                    (5, 'class:', sample['digit'], 9),
                    (6, 'sample:', sample['variant'], 10),
                ):
                    b.text(row, image_col, label, align='right')
                    b.text(row, selector_col, value, bg_color='#F1F4ED')
                    b.sheet.data_validation(row, selector_col, row, selector_col, {
                        'validate': 'list', 'source': [str(n) for n in range(maximum + 1)],
                        'error_type': 'stop', 'error_message': f'Choose a value from 0 to {maximum}.'})
                class_cell = xl_rowcol_to_cell(5, selector_col, True, True)
                sample_cell = xl_rowcol_to_cell(6, selector_col, True, True)
                b.image_class_cells.append(class_cell)
                image_row = 7
                image_formula = f'=OFFSET(tinyDigits!$C$4,7*{class_cell},7*{sample_cell},5,5)'
            image = b.matrix(image_row, image_col, data, image_formula, palette=('#696969', '#F5F5F5'), image=True)
            b.image_sources.append(image)
            b.name(f'image_{j + 1}', image)
        # X names the actual image band, rather than drawing a duplicate vector.
        # Flatten below reads each editable image in row-major pixel order.
        image_band = np.hstack([np.hstack([im, np.zeros((side, 1))]) for im in images])[:, :-1]
        x = Matrix(b.image_sources[0].row, 4, image_band)
        b.image_right = x.col + x.cols - 1
        cursor = x.row + side
        code_top = cursor
    b.name('X', x)
    b.input_data = x.data[:d] if kind == 'Rand' else np.column_stack([m.data.reshape(-1) for m in b.image_sources])
    target = None
    if loss:
        tr = cursor + 1
        b.heading(tr, col, f'target = OHE(class={outputs})')
        b.text(tr + 1, col - 1, 'Class ⟶  ', align='right')
        labels = np.array([j % outputs for j in range(batch)], dtype=int)
        if kind == 'tinyDigits': labels = np.array(classes)
        for j, label in enumerate(labels):
            b.text(tr + 1, col + j, int(label), bg_color='#F1F4ED')
            if kind == 'tinyDigits':
                b.cells[tr + 1, col + j]['formula'] = '=' + b.image_class_cells[j]
            else:
                b.sheet.data_validation(tr + 1, col + j, tr + 1, col + j, {'validate': 'integer', 'criteria': 'between', 'minimum': 0, 'maximum': outputs - 1, 'error_type': 'stop', 'error_message': 'Choose a valid class index.'})
        target_values = np.eye(outputs)[:, labels]
        formula = f'=--(SEQUENCE({outputs},1,0)={xl_range_abs(tr+1,col,tr+1,col+batch-1)})'
        target = b.matrix(tr + 2, col, target_values, None if kind == 'tinyDigits' else formula, palette=('#F5F5F5', '#FF0000'))
        if kind == 'tinyDigits':
            for j, class_cell in enumerate(b.image_class_cells):
                b.cells[tr + 2, col + j].update(
                    formula=f'=TRANSPOSE(--(SEQUENCE(1,{outputs})=1+{class_cell}))',
                    array_shape=(outputs, 1))
        b.name('ohe', target)
        cursor += outputs + 3
        code_top = cursor - outputs - 3
    return x, target, cursor, max(3, code_top)


def build_blueprint(book, config):
    b = Blueprint(book, config)
    layers = config['layers']; x, target, cursor, code_top = make_input(b, layers)
    batch, col = b.batch, b.col
    code_layers = []
    code_links = []
    loss = None
    last_output = 'X'
    for index, layer in enumerate(layers):
        op = layer['type']; next_op = layers[index + 1]['type'] if index + 1 < len(layers) else ''
        bias = next_op == 'Linear'
        start = cursor + 1
        row = start
        name = ('L_' if op == 'CELoss' else 'X_') + str(index)
        incoming = 'X' if index == 0 else f'X_{index-1}'
        display_in = 'X' if index == 0 else 'X' + sub(index - 1)
        display_out = ('L' if op == 'CELoss' else 'X') + sub(index)
        b.heading(row, col, f'{display_out} = {op}({display_in})')
        nr = x.rows
        if op == 'Linear':
            out = layer['units']; wc = col - nr - 1
            weights = lcg(out, nr)
            b.text(row + 1, wc + nr - 1, 'W' + sub(index) + '|b' + sub(index), font_size=11, align='right')
            w = b.matrix(row + 2, wc, weights, palette=('#FFA500', '#FFFF00'), weight=True)
            b.name(f'W_{index}', w); b.weights.append((index, weights))
            b.equation(row + 1, col, f'{display_out} = W{sub(index)} {display_in} + b{sub(index)}')
            for r in range(out): b.text(row + 2 + r, col - 1, '⟶', font_size=9, font_color='#808080')
            values = weights @ x.data
            y = b.matrix(row + 2, col, values, f'=MMULT({w.ref},{x.ref})', bias=bias)
            cursor = y.row + y.rows
            code_layers.append(f'nn.Linear({nr - 1}, {out})'); code_links.append((index, name))
        elif op == 'Flatten':
            b.equation(row + 1, col, f'{display_out} = Flatten({display_in})')
            if index == 0 and hasattr(b, 'image_sources'):
                values = np.column_stack([image.data.reshape(-1) for image in b.image_sources])
                columns = ','.join(f'TOCOL({image.ref},0,FALSE)' for image in b.image_sources)
                y = b.matrix(row + 2, col, values, f'=HSTACK({columns})', bias=bias)
            else:
                y = b.matrix(row + 2, col, x.data, f'={x.ref}', bias=bias)
            cursor = y.row + y.rows
            if config['input']['kind'] != 'Rand':
                code_layers.append('nn.Flatten()'); code_links.append((index, name))
            else:
                code_layers.append('nn.Identity()'); code_links.append((index, name))
        elif op == 'ReLU':
            b.equation(row + 1, col, f'{display_out} = max({display_in}, 0)')
            y = b.matrix(row + 2, col, np.maximum(x.data, 0), f'=IF({x.ref}>0,{x.ref},0)', bias=bias)
            cursor = y.row + y.rows
            code_layers.append('nn.ReLU()'); code_links.append((index, name))
        elif op == 'Tanh':
            b.equation(row + 1, col, f'𝑒 = exp({display_in})')
            exp = b.matrix(row + 2, col, np.exp(x.data), f'=EXP({x.ref})', palette=(GREEN, PALE))
            r = exp.row + nr
            b.equation(r, col, f'𝑒⁻ = exp(−{display_in})')
            neg = b.matrix(r + 1, col, np.exp(-x.data), f'=EXP(-{x.ref})', palette=(GREEN, PALE))
            r = neg.row + nr
            b.equation(r, col, f'{display_out} = (𝑒−𝑒⁻)∕(𝑒+𝑒⁻)')
            y = b.matrix(r + 1, col, np.tanh(x.data), f'=({exp.ref}-{neg.ref})/({exp.ref}+{neg.ref})', bias=bias)
            cursor = y.row + y.rows
            code_layers.append('nn.Tanh()'); code_links.append((index, name))
        elif op == 'GELU':
            b.equation(row + 1, col, f'u{sub(index)} = 1+erf({display_in}/√2)')
            erf = 1 + np.vectorize(math.erf)(x.data / math.sqrt(2))
            u = b.matrix(row + 2, col, erf, f'=1+ERF({x.ref}/SQRT(2))', palette=(GREEN, PALE))
            b.name(f'erf_{index}', u)
            r = u.row + nr
            b.equation(r, col, f'{display_out} = 0.5{display_in} ⊙ u{sub(index)}')
            y = b.matrix(r + 1, col, .5 * x.data * erf, f'=0.5*{x.ref}*{u.ref}', bias=bias)
            cursor = y.row + y.rows
            code_layers.append('nn.GELU()'); code_links.append((index, name))
        elif op == 'LayerNorm':
            b.equation(row + 1, col, f'µ{sub(index)} = mean({display_in})')
            mean = b.matrix(row + 2, col, x.data.mean(axis=0, keepdims=True), f'=BYCOL({x.ref},LAMBDA(_xlpm.col,AVERAGE(_xlpm.col)))', palette=(GREEN, PALE))
            b.equation(row + 3, col, f'σ²{sub(index)} = var({display_in})')
            var = b.matrix(row + 4, col, x.data.var(axis=0, keepdims=True), f'=BYCOL({x.ref},LAMBDA(_xlpm.col,VAR.P(_xlpm.col)))', palette=(GREEN, PALE))
            b.equation(row + 5, col, f'{display_out} = ({display_in}−µ{sub(index)})∕√(σ²{sub(index)}+ε)')
            y = b.matrix(row + 6, col, (x.data - mean.data) / np.sqrt(var.data + 1e-8), f'=({x.ref}-{mean.ref})/SQRT({var.ref}+0.00000001)', bias=bias)
            cursor = y.row + y.rows
            code_layers.append(f'nn.LayerNorm({nr}, eps=1e-8, elementwise_affine=False)'); code_links.append((index, name))
        elif op == 'Softmax':
            b.equation(row + 1, col, f'𝑒 = exp({display_in})')
            exp = b.matrix(row + 2, col, np.exp(x.data), f'=EXP({x.ref})', palette=(GREEN, PALE))
            r = exp.row + nr
            b.equation(r, col, '∑𝑒')
            total = b.matrix(r + 1, col, exp.data.sum(axis=0, keepdims=True), f'=BYCOL({exp.ref},LAMBDA(_xlpm.col,SUM(_xlpm.col)))', palette=(GREEN, PALE))
            b.equation(r + 2, col, f'{display_out} = 𝑒∕∑𝑒')
            y = b.matrix(r + 3, col, exp.data / total.data, f'={exp.ref}/{total.ref}', bias=bias)
            cursor = y.row + y.rows
            if next_op != 'CELoss':
                code_layers.append('nn.Softmax(dim=1)'); code_links.append((index, name))
        else:
            loss = op
            b.equation(row + 1, col, f'𝓁 = ln({display_in})' if op == 'CELoss' else f'd = ({display_in}−target)')
            first_data = np.log(x.data + 1e-9) if op == 'CELoss' else x.data - target.data
            first = b.matrix(row + 2, col, first_data, f'=LN({x.ref}+1E-9)' if op == 'CELoss' else f'={x.ref}-{target.ref}')
            r = first.row + nr
            b.equation(r, col, 'p = target.𝓁' if op == 'CELoss' else 'd²')
            second_data = first.data * target.data if op == 'CELoss' else first.data ** 2
            second = b.matrix(r + 1, col, second_data, f'={first.ref}*{target.ref}' if op == 'CELoss' else f'={first.ref}^2')
            r = second.row + nr
            b.equation(r, col, f'{display_out} = −∑p' if op == 'CELoss' else f'{display_out} = mean(d²)')
            reduce_formula = f'=-BYCOL({second.ref},LAMBDA(_xlpm.col,SUM(_xlpm.col)))' if op == 'CELoss' else f'=BYCOL({second.ref},LAMBDA(_xlpm.col,AVERAGE(_xlpm.col)))'
            values = -second.data.sum(axis=0, keepdims=True) if op == 'CELoss' else second.data.mean(axis=0, keepdims=True)
            y = b.matrix(r + 1, col, values, reduce_formula)
            b.heading(r + 2, col, f'mean({display_out})')
            b.merge(r + 3, col, r + 3, col + 1, float(values.mean()), font_size=9, bold=True, font_color='#FFFF00', bg_color='#FF0000', border=1)
            b.cells[r+3,col]['formula'] = f'=AVERAGE({y.ref})'
            b.name('LossMean', Matrix(r + 3, col, np.array([[values.mean(), values.mean()]])))
            cursor = r + 4
        b.name(name, y)
        b.trace.append({'operation': op, 'name': name, 'data': y.data.tolist()})
        b.band(start, cursor, index, op, col + batch + 1)
        if op in ('CELoss', 'MSELoss'):
            mean = b.names['LossMean']
            b.style(mean.row, mean.col, mean.row, mean.col + mean.cols - 1, bg_color='#FF0000')
        b.text(cursor, col, '')
        b.link(cursor - 1, col + batch + 1, f'Blueprint!code_layer_{index}', '</>', font_size=10)
        b.link(cursor, col + batch + 1, 'Blueprint!X', '▲', font_size=11)
        cursor += 1
        if index < len(layers) - 1: b.arrows(cursor, col, batch)
        last_output = name
        x = y
    b.forward_end = max(col + batch + 1, getattr(b, 'image_right', 0))
    b.header(1, b.forward_end, 'Forward ▼', '#FFA500')
    b.code = write_code_panel(b, code_layers, code_links, loss, code_top, last_output)
    b.flush()
    return b


def write_code_panel(b, modules, module_links, loss, top, output_name):
    inp = b.config['input']; batch = inp['batch']; feature = inp['features']
    side = 5 if inp['kind'] == 'tinyDigits' else feature
    input_line = f'X = torch.randn({batch}, {feature})' if inp['kind'] == 'Rand' else f'X = torch.randn({batch}, 1, {side}, {side})'
    lines = ['import torch', 'import torch.nn as nn', '', input_line]
    links = ['', '', '', 'X']; anchors = {}
    if loss:
        out = b.names['ohe'].rows
        lines.append(f'target = torch.randint(0, {out}, ({batch},))' if loss == 'CELoss' else f'target = torch.randn({batch}, {out})')
        links.append('ohe')
    lines += ['', 'model = nn.Sequential(']; links += ['', '']
    for i, (module, (index, name)) in enumerate(zip(modules, module_links)):
        anchors[f'code_layer_{index}'] = len(lines)
        lines.append('    ' + module + (',' if i < len(modules) - 1 else '')); links.append(name)
    lines += [')', '']; links += ['', '']
    if loss:
        anchors['lossfn'] = len(lines)
        for index, layer in enumerate(b.config['layers']):
            if layer['type'] in ('CELoss','MSELoss') or (layer['type']=='Softmax' and loss=='CELoss' and index == len(b.config['layers'])-2):
                anchors[f'code_layer_{index}'] = len(lines) if layer['type'] != 'MSELoss' else len(lines) + 3
        lines.append('loss_fn = nn.CrossEntropyLoss()' if loss=='CELoss' else 'loss_fn = nn.MSELoss()'); links.append(output_name)
    lines += ['# Forward pass', 'X_out = model(X)']; links += ['', module_links[-1][1] if module_links else 'X']
    if loss: lines.append('L = loss_fn(X_out, target)'); links.append(output_name)
    # The code is intentionally forward-only, just like the selected scope.
    start = max(b.col + b.batch + 4, b.forward_end + 3)
    code_col = start + 4
    width = max(22, math.ceil(max(map(len, lines)) * 10.5 / (20 * 4 / 3)))
    b.header(start - 1, code_col + width - 1, 'PyTorch Code', '#DDA0DD')
    for i, (line, link) in enumerate(zip(lines, links)):
        r = top + i
        b.merge(r, start + 1, r, start + 2, 'view' if link else '', font_name='Courier New', font_size=11, font_color='#355C9A', bg_color='#E5EBF5', align='right')
        if link: b.cells[r,start+1]['link'] = 'Blueprint!' + link
        b.text(r, start + 3, '>>', font_name='Courier New', font_size=11, font_color='#355C9A', bg_color='#E5EBF5', align='left')
        b.merge(r, code_col, r, code_col + width - 1, line, font_name='Courier New', font_size=13, font_color='#1F2937', bg_color='#F6F8FC', align='left')
    b.name('torchcode', Matrix(top, start, np.zeros((len(lines), width + 4))))
    for name, line in anchors.items(): b.name(name, Matrix(top+line, code_col, np.zeros((1,width))))
    return '\n'.join(lines) + '\n'


def architect_sheet(book, config):
    sheet = book.add_worksheet('Architect')
    sheet.hide_gridlines(2); sheet.freeze_panes(2, 1); sheet.set_tab_color('#FFFF00')
    sheet.set_default_row(25); sheet.set_row(0, 40); sheet.set_column_pixels(0,0,60)
    sheet.set_column_pixels(1,1,155); sheet.set_column_pixels(2,3,65); sheet.set_column_pixels(4,5,30); sheet.set_column_pixels(6,10,85)
    fmt=lambda **kw:book.add_format({'font_name':'Ink Free','font_size':14,'valign':'vcenter',**kw})
    title=fmt(font_size=25,font_color='#800000');sheet.write(0,1,'✍️ Architect',title)
    head=fmt(bg_color='#D8E4BC',bold=True,border=1,align='center')
    for c,t in enumerate(['Layers ↓','Dims ↓','Batch ↓'],1):sheet.write(3,c,t,head)
    inp=config['input'];rows=[{'type':inp['kind'],'units':inp['features'] if inp['kind']!='tinyDigits' else ''}]+config['layers']
    cell=fmt(bg_color='#FFC7CE',font_color='#9C0006',border=1,align='center')
    for i in range(max(12,len(rows))):
        item=rows[i] if i<len(rows) else {}
        sheet.write(i+4,1,item.get('type',''),cell);sheet.write(i+4,2,item.get('units',''),cell);sheet.write(i+4,3,inp['batch'] if i==0 else '',cell)
    sheet.merge_range('G5:K5','Forward pass',fmt(font_color='#800000',bold=True))
    for r,target,label,color in [(6,'Blueprint!X','📌 Blueprint Tab','#000000'),(7,'Blueprint!torchcode','📌 PyTorch Code','#0000FF')]:
        sheet.merge_range(r,6,r,10,'',fmt(font_size=11,align='left',font_color=color))
        sheet.write_url(r,6,'internal:'+target,fmt(font_size=11,align='left',font_color=color),label)
    sheet.merge_range('G10:K11','Change the architecture on the web page, then generate again.',fmt(font_size=11,text_wrap=True))
    sheet.merge_range('G13:K14','Edit Blueprint inputs and weights to inspect live recalculation in Excel.',fmt(font_size=11,text_wrap=True))
    sheet.merge_range('G16:K17','No Office Scripts or macros required.',fmt(font_size=11,text_wrap=True,font_color='#008000'))
    sheet.activate()
    return sheet


def add_dataset(book):
    dataset=json.loads((ROOT/'tiny-digits.json').read_text())
    sheet=book.add_worksheet('tinyDigits');sheet.hide_gridlines(2);sheet.set_tab_color('#FF0000')
    sheet.set_default_row(20);sheet.set_column_pixels(0,80,27)
    label=book.add_format({'font_name':'Ink Free','font_size':11})
    pixel=book.add_format({'font_name':'Ink Free','font_size':7,'num_format':'0.##','align':'center'})
    for sample in dataset['samples']:
        r=3+sample['digit']*7;c=2+sample['variant']*7
        sheet.write(r-1,c,f"{sample['digit']} · {sample['name']}",label)
        for i in range(5):sheet.write_row(r+i,c,sample['pixels'][5*i:5*i+5],pixel)
        sheet.conditional_format(r,c,r+4,c+4,{'type':'2_color_scale','min_type':'num','min_value':0,'min_color':'#696969','max_type':'num','max_value':1,'max_color':'#F5F5F5'})
    return sheet


def generate_workbook(raw_config):
    """Return (xlsx bytes, forward Python code, geometry/numerical metadata)."""
    config=validate_config(raw_config)
    buffer=BytesIO()
    book=xlsxwriter.Workbook(buffer,{'in_memory':True,'use_future_functions':True})
    book.set_properties({'title':'The Architect — Forward Pass','author':'The Architect','comments':'Generated by the native Python implementation.'})
    book.set_calc_mode('auto')
    architect_sheet(book,config)
    b=build_blueprint(book,config)
    add_dataset(book)
    book.close()
    metadata={'config':config,'names':{n:{'r':m.row,'c':m.col,'nr':m.rows,'nc':m.cols} for n,m in b.names.items()},'trace':b.trace}
    return buffer.getvalue(),b.code,metadata
