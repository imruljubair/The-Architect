# The Architect — Python

A plain web version of the Architect configuration table. Choose the MLP layers,
press **Generate Excel**, and download an Excel workbook containing the forward
Blueprint and linked PyTorch code. The workbook uses ordinary Excel formulas;
Office Scripts, VBA, and Python in Excel are not needed.

## Live website and deployment

The public app is hosted at https://imruljubair.github.io/The-Architect/.
The `Publish Architect web app` GitHub Actions workflow tests and builds this
directory, then publishes `web/dist` to GitHub Pages whenever `web/` changes on
`main`. Existing repository workbooks and Office Scripts stay independent.

GitHub Pages serves static files. `static/python-worker.mjs` loads pinned Pyodide
314.0.8 and NumPy from the official Pyodide distribution on jsDelivr, then runs
the same `architect/` Python modules in a Web Worker. XlsxWriter 3.3.4 is packaged
by `build_site.py` from its PyPI wheel with SHA-256 verification. Workbook and
PyTorch downloads use browser Blob URLs. Configurations are processed in the
browser and are not uploaded to a workbook-generation server. The first Generate
or Randomize action needs time to download the Python runtime and libraries.
An internet connection is required for those libraries; browsers normally cache
them. The external tinyDigits Excel link uses the workbook's SharePoint permissions.

To preview the same static release locally:

```sh
python3 build_site.py
python3 -m http.server 8031 --directory dist
```

Open http://localhost:8031/. This mode needs no installed Python runtime on
visitors' devices. The local server mode below remains available for development.

## Run locally

Python 3.10 or newer:

```sh
./start
```

Open [The Architect](http://127.0.0.1:8030). The first run creates `.venv` and
installs the Python dependencies. Use `./start --port 8031` to choose another port.
The server binds to your computer only by default. Stop it with Ctrl+C.

If you prefer manual setup:

```sh
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python server.py
```

## Configure and generate

The action buttons appear above the configuration table. A live network diagram
on the right flows from top to bottom and shows feature dots and connections as
the configuration changes. Image and tinyDigits inputs are square grids of dots;
Flatten turns their pixels into a feature-vector row.
Graph rows align with the corresponding table rows, and its height follows the
table. Large layers show up to 12 dots with their full sizes in the labels;
long architectures scroll with the page. On narrow phones the diagram follows the table.

The first row selects Rand, Image, or tinyDigits input, the input dimension, and
batch size. Other rows select operations. Set Dims for each Linear layer. Layers
are evaluated in table order. **Randomize** fills the table using the original
Office Script rules. Add or remove rows as needed. A loss is optional;
for classification, place Softmax immediately before CELoss.

Supported operations: Linear, ReLU, Tanh, exact GELU, LayerNorm, Softmax, Flatten,
CELoss, and MSELoss. Image and tinyDigits inputs automatically start with a
protected Flatten layer; its delete control is hidden, and new layers go after it.
Image Dims is the side length;
tinyDigits uses the original 110 samples with 5 × 5 pixels and requires 10 outputs
in its final Linear layer. The generator rejects invalid configurations.
Each tinyDigits image has class (0–9) and sample (0–10) dropdowns, matching
the original Office Script. The image reads the selected dataset cells;
the OHE target reads the same class selector, and Flatten reads the image.
Changing the sample variant preserves its class; changing class updates OHE.

Downloads include:

- `The-Architect-Forward.xlsx`: Architect, Blueprint, and tinyDigits worksheets.
- `forward.py`: the same illustrative forward code shown in the workbook.

Inputs and weights are editable numbers. Activations, intermediate calculations,
and losses remain live Excel formulas. Cached results are supplied for every
formula output so numbers are visible before recalculation. Changing inputs or
weights recalculates the Blueprint; changing the architecture requires generating
a new workbook on the page. Limits are 24 operations, 64 Linear outputs, 32 input
features, 8 × 8 images, and 16 examples per batch.

The code panel follows the original model/loss/forward-pass format. It generates
new random examples and model weights when executed; it is an architecture
illustration, not an export of values edited in Excel. LayerNorm uses the original
non-affine normalization with epsilon 1e-8; its code explicitly matches that rule.
Softmax is omitted from the PyTorch model immediately before CrossEntropyLoss,
since that PyTorch loss takes logits. No backpropagation or training is generated.

## Random structures

The Randomize button ports `RandomInputs.osts` directly: an initial draw of 5–20
rows including input and loss; Rand/Image/tinyDigits weighted 3:1:1; Rand and
Linear dimensions 4–11; image sides 2–5; batch sizes 3–11; and a random CELoss or
MSELoss ending. Images receive Flatten. CELoss gets Softmax directly before it,
and tinyDigits gets 10 outputs in its last Linear layer. Hidden Linear has the
original fivefold weight, cannot follow Linear, and cannot be followed directly
by LayerNorm. LayerNorm placeholders are kept immediately before Linear using
the original post-processing rules. Repeated identical nonlinearities are
avoided by the same selection logic. Post-processing can shorten the initial
row count, exactly as in the script.

The original occasionally draws tinyDigits with no Linear layer. The current
classifier validator cannot generate those candidates, so Randomize redraws
them. All other selection rules and random draw order are preserved. Regression
fixtures compare this port against rows produced by the actual Office Script.

## Open in free Excel for the web

Download the workbook, select **Open Excel for the web**, sign in to a free
Microsoft account, and choose **Upload and open**. Microsoft stores that uploaded
copy in your OneDrive. The app does not upload files to your account or require
Microsoft OAuth credentials. Direct automatic upload is not implemented.

The file uses current Excel dynamic-array functions (including VSTACK and BYCOL).
Use current Excel for the web or Microsoft 365 desktop Excel; older perpetual
Excel releases may not support these formulas.

## Original visual format

The Python writer follows the original forward Blueprint's cell positions,
20-point grid, Ink Free font, rotated layer labels, alternating teal/sage bands,
orange Forward header, plum PyTorch header, vertical/horizontal matrix borders,
three-color conditional scales, red equations, and linked code gutter. For the
included classification, regression, and normalization fixtures, the mathematical
matrix ranges match the Office Script exactly. The default example also matches
all code-anchor positions and ranges.

The Architect control worksheet is adapted for the web workflow: it records the
configuration and links to generated views. It has no inactive Run button or
training controls. Image batches occupy the top of Blueprint. Flatten and subsequent layers start
below the images, with computation columns independent of batch width. Flatten
formulas read the editable pixels directly. The code panel widens for longer
lines. Workbook font rendering depends on Excel and
the fonts installed on the viewer's device. The web page uses Ink Free when
available, with a locally bundled Architects Daughter fallback.

## Generate without the page

```sh
.venv/bin/python generate.py -o examples/The-Architect-Forward.xlsx
.venv/bin/python generate.py my-config.json -o my-network.xlsx
```

## Verify

```sh
.venv/bin/python -m pip install -r requirements-dev.txt
.venv/bin/python -m pytest -q
```

Tests compare layout against snapshots from the original forward generator,
check cached numerical results against an independent forward calculation, inspect
workbook formulas/styles/links, preserve all 110 digit samples, and reject invalid
architectures. HTTP tests verify the complete generate/download flow. Rendering
checks and a browser download were also performed during implementation; free
Excel for the web recalculation has not been verified in a signed-in Microsoft
account. The final file has not been re-opened in desktop Excel after correcting
the stored LAMBDA parameter prefix; review the example in your Excel environment.

## Files and provenance

- `architect/workbook.py`: native Python/XlsxWriter workbook authoring.
- `architect/config.py`: validation and the default MLP.
- `server.py`: standard-library HTTP server and temporary download storage.
- `static/`: plain HTML, CSS, and JavaScript configuration page.
- `generate.py`: command-line generation.
- `reference/`: forward-layout fixtures and random architecture draws captured
  from the original Office Scripts.

The root repository retains the original workbook and forward Office Scripts.
Those scripts are not executed by this app. Runtime generation uses Python,
NumPy, and XlsxWriter; there is no Excel automation or dependency on sibling
projects. The hosted browser loads Python through Pyodide.

This web edition is distributed in The Architect repository alongside its Excel
edition. Backpropagation remains in the separate Hack Propagation project.

Library references: [XlsxWriter formula storage](https://xlsxwriter.readthedocs.io/working_with_formulas.html) and [Microsoft's Excel for the web workflow](https://support.microsoft.com/en-us/excel/basic-tasks-in-excel-for-the-web).
