"""Talk to 'formulint mcp' over stdio with raw JSON-RPC, as an MCP client would."""

import json
import subprocess
import sys
from pathlib import Path

SAMPLE = (Path(__file__).parent.parent / "examples" / "sample.xlsx").resolve()


class Client:
    def __init__(self):
        self.proc = subprocess.Popen(
            [sys.executable, "-m", "formulint", "mcp"],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )
        self.next_id = 0

    def send(self, method, params=None, notify=False):
        msg = {"jsonrpc": "2.0", "method": method}
        if params is not None:
            msg["params"] = params
        if not notify:
            self.next_id += 1
            msg["id"] = self.next_id
        self.proc.stdin.write(json.dumps(msg) + "\n")
        self.proc.stdin.flush()
        if notify:
            return None
        while True:
            line = self.proc.stdout.readline()
            assert line, self.proc.stderr.read()
            reply = json.loads(line)
            if reply.get("id") == self.next_id:
                return reply

    def close(self):
        self.proc.stdin.close()
        try:
            self.proc.wait(timeout=10)
        except subprocess.TimeoutExpired:
            self.proc.kill()


def _payload(result):
    if result.get("structuredContent") is not None:
        data = result["structuredContent"]
        return data.get("result", data) if set(data) == {"result"} else data
    return json.loads(result["content"][0]["text"])


def test_mcp_stdio_roundtrip():
    c = Client()
    try:
        init = c.send(
            "initialize",
            {
                "protocolVersion": "2025-06-18",
                "capabilities": {},
                "clientInfo": {"name": "formulint-tests", "version": "0"},
            },
        )
        assert init["result"]["serverInfo"]["name"] == "formulint"
        c.send("notifications/initialized", notify=True)

        tools = c.send("tools/list", {})["result"]["tools"]
        assert {t["name"] for t in tools} >= {"list_formulas", "check_workbook", "explain_cell"}

        res = c.send("tools/call", {"name": "check_workbook", "arguments": {"path": str(SAMPLE)}})["result"]
        assert not res.get("isError"), res
        data = _payload(res)
        assert data["formula_count"] == 33
        assert any(f["rule"] == "FL203" and f["cell"] == "B3" for f in data["findings"])

        res = c.send("tools/call", {"name": "explain_cell", "arguments": {"path": str(SAMPLE), "cell": "Sales!E5"}})
        data = _payload(res["result"])
        assert {f["rule"] for f in data["findings"]} == {"FL401", "FL501"}

        res = c.send("tools/call", {"name": "list_formulas", "arguments": {"path": str(SAMPLE), "limit": 3}})
        data = _payload(res["result"])
        assert data["total"] == 33 and len(data["formulas"]) == 3 and data["truncated"]
    finally:
        c.close()
