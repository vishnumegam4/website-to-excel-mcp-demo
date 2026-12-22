import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from functools import partial
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
from threading import Thread

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client
from openpyxl import load_workbook
from report_core import parse_catalog, read_source

ROOT = Path(__file__).resolve().parents[1]

class ParserTests(unittest.TestCase):
    def test_catalogue_totals(self):
        rows = parse_catalog(read_source("fixture"))
        self.assertEqual(len(rows), 3)
        self.assertEqual(rows[0]["line_total"], "5400.00")

    def test_bad_value(self):
        for invalid in ("-2", "=SUM(A1)", "1e3"):
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                parse_catalog(read_source("fixture").replace("<td>12</td>", f"<td>{invalid}</td>"))
    def test_duplicates(self):
        with self.assertRaises(ValueError):
            parse_catalog(read_source("fixture").replace("P002", "P001"))

    def test_formula_label(self):
        with self.assertRaises(ValueError):
            parse_catalog(read_source("fixture").replace("Water filter", "=1+1"))

    def test_local_http(self):
        server=ThreadingHTTPServer(("127.0.0.1",8765), partial(SimpleHTTPRequestHandler,directory=ROOT/"demo"))
        thread=Thread(target=server.serve_forever,daemon=True)
        thread.start()
        try:
            self.assertEqual(parse_catalog(read_source("local-http")),parse_catalog(read_source("fixture")))
        finally:
            server.shutdown()
            server.server_close()
    def test_unapproved_source(self):
        with self.assertRaises(ValueError):
            read_source("https://example.com")

class MCPTests(unittest.IsolatedAsyncioTestCase):
    async def test_tool_flow(self):
        with tempfile.TemporaryDirectory() as tmp:
            env = {**os.environ, "REPORT_AGENT_STATE":tmp}
            params = StdioServerParameters(command=sys.executable,args=[str(ROOT / "server.py")],env=env)
            async with stdio_client(params) as (read,write):
                async with ClientSession(read, write) as s:
                    await s.initialize()
                    self.assertEqual({t.name for t in (await s.list_tools()).tools},
                                     {"prepare_report","preview_report","export_approved_report"})
                    r = await s.call_tool("prepare_report", {"source":"fixture"})
                    self.assertFalse(r.isError)
                    draft = r.structuredContent or json.loads(r.content[0].text)
                    if "result" in draft: draft = draft["result"]
                    rid = draft["report_id"]
                    self.assertEqual(draft["total_inr"], "9027.50")
                    p = await s.call_tool("preview_report", {"report_id":rid})
                    self.assertFalse(p.isError)
                    blocked = await s.call_tool("export_approved_report", {"report_id":rid})
                    self.assertTrue(blocked.isError)
                    self.assertEqual(list(Path(tmp).glob("*.xlsx")),[])
                    denied = subprocess.run([sys.executable,str(ROOT/"approve.py"),rid],input="NO
",
                                            text=True,capture_output=True,env=env)
                    self.assertEqual(denied.returncode,1)
                    self.assertTrue((await s.call_tool("export_approved_report",{"report_id":rid})).isError)
                    approved = subprocess.run([sys.executable,str(ROOT/"approve.py"),rid],
                                            input=f"APPROVE {rid}
",text=True,capture_output=True,env=env)
                    self.assertEqual(approved.returncode,0,approved.stderr)
                    result = await s.call_tool("export_approved_report", {"report_id":rid})
                    self.assertFalse(result.isError)
                    path, = Path(tmp).glob("*.xlsx")
                    ws = load_workbook(path,data_only=True).active
                    self.assertEqual(ws["E5"].value,9027.50)
                    self.assertEqual(ws["B2"].value,"Water filter")
                    self.assertFalse((Path(tmp)/f"{rid}.approval").exists())
                    self.assertTrue((await s.call_tool("export_approved_report",{"report_id":rid})).isError)
                    self.assertTrue((await s.call_tool("export_approved_report",{"report_id":"../bad"})).isError)
                    events = [json.loads(line) for line in (Path(tmp)/"audit.jsonl").read_text().splitlines()]
                    self.assertEqual(sum(e["action"]=="export" and e["result"]=="ok" for e in events),1)

if __name__ == "__main__":
    unittest.main()
