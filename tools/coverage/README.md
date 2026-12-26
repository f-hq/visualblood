# Coverage page

`tools/coverage/` generates Visual Blood's private compatibility and speed report as a single self-contained HTML page (`index.html`) backed by aggregate JSON data (`coverage.json`).

## Running the collector

Set `F_DATASET_URL` and `F_DATASET_TOKEN` in the environment, then run the collector from the repository root. The script pulls the visible splits into a temporary directory and runs `vb inspect` and `vb check` over each file. It deletes the temporary directory on exit. After collecting the numbers, it updates the history file and writes `coverage.json` plus `index.html`.

```sh
python3 tools/coverage/collect.py --out target/coverage --store target/coverage/history.json
```

Pass `--include-validation` to measure aggregate pass counts on the validation split. Holdout is skipped unless you explicitly pass `--include-holdout`. Pass `--vb path/to/vb` to reuse an existing binary.

To rebuild `index.html` from a saved JSON snapshot without downloading datasets again, run the renderer directly.

```sh
python3 tools/coverage/render.py --in target/coverage/coverage.json --out target/coverage/index.html
```

## Privacy rules

`coverage.json` and `index.html` store aggregate pass totals along with sanitized symptom counts from the visible split. Output files never include document identifiers, filenames, local paths, URLs, or credentials. Validation and holdout measurements store counts only and drop individual error messages.

The renderer emits static HTML with inline CSS and an inline SVG trend chart. It loads no script and makes no network request.

## Tests

Run the unit tests with standard Python `unittest`.

```sh
python3 -m unittest discover -s tools/coverage -p "test_*.py"
```
