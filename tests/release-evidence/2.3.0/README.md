# Release evidence 2.3.0

`results-2.3.0.json` records all 35 built-userscript browser scenarios, with
synthetic accounts, storage and API traffic. `visual-results.json` records
16 captures for four UI states at two widths and two color-scheme media values.
The PNG filenames refer to local generated screenshots under the ignored
`tests/browser-evidence/current/` directory. Regenerate them with
`uv run tests/visual_check.py`; they are not embedded in this summary directory.

The final Node command `node --test tests/*.test.cjs` passed 170/170 with zero
failures, cancellations or skips on Node v25.9.0. The complete scenario names and
fixtures are versioned in `tests/`. No live tenant operation is proven by these results.
