// Keep workbook calculations off the UI thread and use the original Python code.
const indexURL = 'https://cdn.jsdelivr.net/pyodide/v314.0.8/full/';
let runtimePromise;

async function checkedFetch(path) {
  const response = await fetch(new URL(path, import.meta.url));
  if (!response.ok) throw new Error('Could not download the workbook generator. Please try again.');
  return response;
}

function runtime(progress) {
  if (!runtimePromise) {
    runtimePromise = (async () => {
      progress('Loading generator for the first time…');
      const {loadPyodide} = await import(indexURL + 'pyodide.mjs');
      const py = await loadPyodide({indexURL});
      progress('Loading workbook libraries…');
      await py.loadPackage('numpy');
      const manifest = await (await checkedFetch('./runtime.json')).json();
      const archives = await Promise.all(manifest.archives.map(async path => (await checkedFetch(path)).arrayBuffer()));
      py.FS.mkdirTree('/app');
      for (const archive of archives) py.unpackArchive(archive, 'zip', {extractDir: '/app'});
      await py.runPythonAsync(`
import sys, json
sys.path.insert(0, '/app')
from architect import generate_workbook
from architect.random_structure import random_structure
`);
      return py;
    })().catch(error => {runtimePromise = undefined; throw error;});
  }
  return runtimePromise;
}

let queue = Promise.resolve();
self.onmessage = ({data: {id, action, config}}) => {
  queue = queue.then(async () => {
    try {
      const py = await runtime(progress => self.postMessage({id, progress}));
      if (action === 'randomize') {
        const json = py.runPython('json.dumps(random_structure())');
        self.postMessage({id, result: JSON.parse(json)});
      } else if (action === 'generate') {
        self.postMessage({id, progress: 'Generating workbook…'});
        py.globals.set('_request_json', JSON.stringify(config));
        let bytes;
        try {
          py.runPython('_xlsx, _code, _metadata = generate_workbook(json.loads(_request_json))');
          bytes = py.globals.get('_xlsx');
          const xlsx = new Uint8Array(bytes.toJs());
          self.postMessage({id, result: {xlsx, code: py.globals.get('_code')}}, [xlsx.buffer]);
        } finally {
          bytes?.destroy();
          py.runPython("for _name in ('_request_json', '_xlsx', '_code', '_metadata'):\n    globals().pop(_name, None)");
        }
      } else throw new Error('Unknown generator request.');
    } catch (error) {
      const message = error.message || 'Could not generate the workbook.';
      self.postMessage({id, error: message.includes('ValueError:') ? message.split('ValueError:').pop().trim() : message});
    }
  });
};
