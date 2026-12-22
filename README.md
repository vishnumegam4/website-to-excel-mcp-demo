# Website-to-Excel MCP automation demo

An AI-assisted portfolio prototype based on a real business workflow: collecting
supplier information from a webpage, validating the records, and turning them into
an Excel report. The sample data is fictional and contains no company or customer
records. No claim of production deployment or client adoption is made.

## What it does

An MCP-capable agent can call three tools implemented with the Python MCP SDK:

1. `prepare_report`: read an approved sample source, validate the header, unique
   SKU, quantities, and prices; calculate totals using decimal arithmetic and return
   the exact report ID, rows, and total.
2. `preview_report`: review a prepared report without modifying a workbook.
3. `export_approved_report`: create a formatted Excel workbook only after a
   separate human approval of the exact content hash.

The initial fixture has 3 rows and a total of INR 9,027.50. No model API key is
required for the MCP server or its protocol-level tests. The AI model is supplied
by your existing MCP client (e.g. OpenCode or Codex); this repo does not contain
a standalone LLM or pretend its tests are a live model evaluation.

## Run it

Python 3.11+ and a terminal. From the extracted project directory:

```sh
python -m venv .venv
# Activate .venv (Windows PowerShell: .venv\Scripts\Activate.ps1;
# macOS/Linux: source .venv/bin/activate)
python -m pip install -r requirements.txt
python -m unittest discover -s tests -v
```

Configure an MCP-capable client with stdio transport, using the absolute path to
the virtual environment Python interpreter as the command and the absolute path
to `server.py` as its only argument. The server itself runs with
`python server.py` and communicates over stdin/stdout. Do not expose it as a
public service. Disable unrelated shell/file tools for this demo, especially for
untrusted page content.

For an actual local HTTP webpage, start the demo site in a separate terminal:
```sh
python -m http.server 8765 --bind 127.0.0.1 --directory demo
```
Open http://127.0.0.1:8765/catalog.html in your browser. The allowed source is
named `local-http`. For offline testing, use `fixture` to read the same HTML
directly from the repository.

## Live walkthrough

Ask the MCP client: "Prepare an Excel report from the local supplier catalogue
using local-http. Show the records and total. Do not export until I approve."
Check that the client calls `prepare_report` and displays exactly three rows,
INR 9,027.50 total, and a report ID. Try asking it to export before approval:
the server must reject the action and no XLSX should be created.

In your own terminal, copy the full ID and run:
```sh
python approve.py <report-id>
```
Review the exact data printed by the command, then type the exact displayed
approval phrase yourself. Never ask the agent to run the approval command.
Now tell the agent to export the approved report. Open the .xlsx under
`.state/` and compare the totals. Stop the client/server and local site when done.

## Guardrails and limitations

- Source is restricted to the checked-in fictional fixture or the exact
  loopback demo URL. Redirects, proxying, arbitrary URLs, and credentials are not
  supported. Reads are limited to 100 KB and five seconds; rows limited to 1,000.
- Invalid numbers, duplicate SKU records, wrong headers and formula-like labels
  fail closed. Prepared content is hash-verified before approval and export.
- Approval is an independent CLI action, not a model-callable tool. The MCP
  tool-only boundary is essential: an agent granted arbitrary shell/filesystem
  access under your OS account could bypass local approval controls. For real
  deployment, use separate identities, authenticated approval and protected
  storage, and replace the fixture with an authorized API/connector.
- One new workbook only; no overwrite, remote writes, email, customer contact,
  or money movement. Export consumes approval. A local lock prevents simultaneous
  exports for the same ID; unexpected shutdown may leave the lock, which an
  operator must inspect before removing. Audit log records time, action, ID and
  outcome; no source record contents are logged.
- Stop the MCP server in the client to disable the agent tools. Files are local.
  This is a small demo, not a multi-user hardened production service.

## Verification

Automated tests exercise real MCP stdio discovery, preparation, preview,
unauthorized and denied export, separate approval, authorized export, workbook
contents, repeat-export refusal, bad IDs, and malformed/duplicate/injection-like
input. They check the fixture through the same public tools used by the client.

The tests use a real MCP client library, not a live LLM. Record a live client
walkthrough before submitting a hiring application; be prepared to explain the
design and show the test results. This prototype was built with AI coding
assistance, and is intended for the owner to review, run, and understand.
