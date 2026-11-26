// The same interface supports the local server and the GitHub Pages edition.
const inBrowser = document.documentElement.dataset.runtime === 'browser';
let worker, sequence = 0;
const pending = new Map();
let downloadURLs = [];

function browserRequest(action, config, progress) {
  if (!worker) {
    worker = new Worker(new URL('./python-worker.mjs', import.meta.url), {type: 'module'});
    worker.onmessage = ({data}) => {
      const request = pending.get(data.id);
      if (!request) return;
      if (data.progress) return request.progress?.(data.progress);
      pending.delete(data.id);
      if (data.error) request.reject(new Error(data.error));
      else request.resolve(data.result);
    };
    worker.onerror = () => {
      for (const request of pending.values()) request.reject(new Error('Could not load the workbook generator. Check your connection and try again.'));
      pending.clear();
      worker.terminate();
      worker = undefined;
    };
  }
  return new Promise((resolve, reject) => {
    const id = ++sequence;
    pending.set(id, {resolve, reject, progress});
    worker.postMessage({id, action, config});
  });
}

async function serverRequest(path, config) {
  const response = await fetch(path, config ? {
    method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(config),
  } : {});
  const data = await response.json();
  if (!response.ok) throw new Error(data.error || 'Generation failed.');
  return data;
}

export async function randomize(progress) {
  return inBrowser ? browserRequest('randomize', null, progress) : serverRequest('/api/randomize');
}

export async function generate(config, progress) {
  if (!inBrowser) return serverRequest('/api/generate', config);
  const result = await browserRequest('generate', config, progress);
  downloadURLs.forEach(url => URL.revokeObjectURL(url));
  const workbook = URL.createObjectURL(new Blob([result.xlsx], {type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
  const code = URL.createObjectURL(new Blob([result.code], {type: 'text/x-python;charset=utf-8'}));
  downloadURLs = [workbook, code];
  return {workbook, code};
}
