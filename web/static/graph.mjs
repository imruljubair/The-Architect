// A structural view of one example. Batch size does not duplicate neurons.
const MAX_VISIBLE = 12;

export function graphStages(config) {
  const input = config.input;
  let count = input.kind === 'tinyDigits' ? 25 : input.kind === 'Image'
    ? input.features * input.features : input.features;
  const validCount = value => Number.isInteger(value) && value > 0 ? value : null;
  count = validCount(count);
  const gridSize = input.kind === 'tinyDigits' ? 5 : input.kind === 'Image' && count ? input.features : null;
  const stages = [{label: input.kind, count, operation: 'Input', gridSize,
    shape: input.kind === 'tinyDigits' ? '5 × 5' : input.kind === 'Image' && count ? `${input.features} × ${input.features}` : null}];
  for (const layer of config.layers) {
    if (layer.type === 'Linear') count = validCount(layer.units);
    else if (layer.type.endsWith('Loss')) count = 1;
    stages.push({label: layer.type, count, operation: layer.type});
  }
  return stages;
}

export function visibleIndices(stage) {
  if (!stage.count) return [];
  if (stage.gridSize || stage.count <= MAX_VISIBLE) {
    return Array.from({length: stage.count}, (_, i) => i);
  }
  return [...Array.from({length: 6}, (_, i) => i),
          ...Array.from({length: 6}, (_, i) => stage.count - 6 + i)];
}

export function edgePairs(previous, next) {
  const before = visibleIndices(previous);
  const after = visibleIndices(next);
  if (['Linear', 'LayerNorm', 'Softmax', 'CELoss', 'MSELoss'].includes(next.operation)) {
    return before.flatMap((_, a) => after.map((_, b) => [a, b]));
  }
  // Flatten preserves row-major feature identity, including omitted middle dots.
  const source = new Map(before.map((feature, position) => [feature, position]));
  return after.flatMap((feature, b) => source.has(feature) ? [[source.get(feature), b]] : []);
}

const NS = 'http://www.w3.org/2000/svg';
let latestConfig;
let tableObserver;
function element(tag, attrs = {}, text) {
  const node = document.createElementNS(NS, tag);
  for (const [key, value] of Object.entries(attrs)) node.setAttribute(key, value);
  if (text !== undefined) node.textContent = text;
  return node;
}

export function renderGraph(config) {
  latestConfig = config;
  const svg = document.querySelector('#structure-graph');
  const table = document.querySelector('#layers');
  const rows = [...table.querySelectorAll('tbody tr')];
  const tableBounds = table.getBoundingClientRect();
  const headerHeight = table.querySelector('thead').getBoundingClientRect().height;
  const height = Math.max(1, tableBounds.height - headerHeight);
  const rowCenters = rows.map(row => {
    const bounds = row.getBoundingClientRect();
    return bounds.top - tableBounds.top - headerHeight + bounds.height / 2;
  });
  document.querySelector('.structure').style.setProperty('--graph-header-height', `${headerHeight}px`);
  document.querySelector('.configuration').style.setProperty('--dataset-row-center', `${headerHeight + (rowCenters[0] || 0)}px`);
  document.querySelector('.graph-scroll').style.height = `${height}px`;
  if (!tableObserver) {
    tableObserver = new ResizeObserver(() => renderGraph(latestConfig));
    tableObserver.observe(table);
    document.fonts.ready.then(() => renderGraph(latestConfig));
  }
  const stages = graphStages(config);
  const visibleMax = Math.max(1, ...stages.map(s => s.gridSize ? 1 : Math.min(MAX_VISIBLE, s.count || 1)));
  const nodeWidth = Math.max(30, (visibleMax - 1 + Number(stages.some(s => !s.gridSize && s.count > MAX_VISIBLE))) * 15);
  const nodeCenter = 12 + nodeWidth / 2;
  const labelX = 12 + nodeWidth + 22;
  const width = Math.max(300, labelX + 155);
  svg.replaceChildren();
  svg.setAttribute('viewBox', `0 0 ${width} ${height}`);
  svg.style.width = `${width}px`;
  svg.style.height = `${height}px`;
  svg.append(element('title', {id: 'graph-title'}, 'Network structure'));
  svg.append(element('desc', {id: 'graph-description'}, stages.map(s => s.gridSize ? `${s.label}: ${s.gridSize} by ${s.gridSize} pixel grid` : `${s.label}: ${s.count ?? 'unspecified'} ${s.count === 1 ? 'node' : 'nodes'}`).join('; ')));
  const positions = stages.map((stage, i) => {
    if (stage.gridSize) {
      const step = 30 / stage.gridSize;
      return visibleIndices(stage).map(index => ({
        x: nodeCenter + (index % stage.gridSize - (stage.gridSize - 1) / 2) * step,
        y: rowCenters[i] + (Math.floor(index / stage.gridSize) - (stage.gridSize - 1) / 2) * step,
      }));
    }
    const n = Math.min(MAX_VISIBLE, stage.count || 0);
    const slots = n + Number(stage.count > MAX_VISIBLE);
    return Array.from({length: n}, (_, j) => ({x: nodeCenter + (j + (stage.count > MAX_VISIBLE && j >= 6 ? 1 : 0) - (slots - 1) / 2) * 15,
      y: rowCenters[i]}));
  });
  const edges = element('g', {class: 'graph-edges', 'aria-hidden': 'true'});
  for (let i = 1; i < stages.length; i++) {
    for (const [a, b] of edgePairs(stages[i - 1], stages[i])) {
      const p = positions[i - 1][a], q = positions[i][b];
      edges.append(element('line', {x1: p.x, y1: p.y, x2: q.x, y2: q.y,
        class: stages[i].operation === 'Linear' ? 'weighted-edge' : 'operation-edge'}));
    }
  }
  svg.append(edges);
  for (let i = 0; i < stages.length; i++) {
    const stage = stages[i], x = nodeCenter, y = rowCenters[i];
    svg.append(element('text', {x: labelX, y: y - 10, class: 'graph-label'}, stage.label));
    svg.append(element('text', {x: labelX, y: y + 8, class: 'graph-dimension'}, stage.shape || `${stage.count ?? '?'} ${stage.count === 1 ? 'node' : 'nodes'}`));
    const group = element('g', {class: stage.operation === 'Input' ? 'input-nodes' : stage.operation.endsWith('Loss') ? 'loss-nodes' : 'layer-nodes'});
    if (stage.gridSize) {
      group.setAttribute('class', 'input-grid');
      const radius = Math.min(2.7, 30 / stage.gridSize * .32);
      for (const p of positions[i]) {
        group.append(element('circle', {cx: p.x, cy: p.y, r: radius}));
      }
    } else {
      for (const p of positions[i]) group.append(element('circle', {cx: p.x, cy: p.y, r: 2.7}));
    }
    svg.append(group);
    if (i === 0) {
      svg.append(element('text', {id: 'graph-batch', x: labelX + 75, y: y + 8,
        class: 'graph-batch'}, `Batch ${config.input.batch ?? '?'}`));
    }
    if (!stage.gridSize && stage.count > MAX_VISIBLE) {
      const middle = (positions[i][5].x + positions[i][6].x) / 2;
      svg.append(element('rect', {x: middle - 7, y: y - 7, width: 14, height: 14, fill: '#fff'}));
      svg.append(element('text', {x: middle, y: y + 4, class: 'graph-omission'}, '⋯'));
    }
    if (!stage.count) svg.append(element('text', {x, y, class: 'graph-dimension'}, '?'));
  }
  document.querySelector('#graph-note').textContent = stages.some(s => !s.gridSize && s.count > MAX_VISIBLE)
    ? (stages[0].gridSize ? 'Pixel grid becomes a feature vector at Flatten. Large layers show 12 dots; labels give the full size.' : 'One example shown. Large layers show 12 dots; labels give the full size.')
    : (stages[0].gridSize ? 'Pixel grid becomes a feature vector at Flatten. One example shown.' : 'One example shown. Each dot is a feature; edges show the layer connections.');
}
