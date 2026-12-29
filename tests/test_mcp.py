"""Exercise the installed SDK over stdio, including the exposed tool schema."""

import sys
import unittest
from pathlib import Path

from mcp import Client, StdioServerParameters


class ServerTests(unittest.IsolatedAsyncioTestCase):
    async def test_check_snapshot(self):
        path = Path(__file__).resolve().parent.parent / "examples" / "miss.xlsx"
        params = StdioServerParameters(
            command=sys.executable,
            args=["-m", "sheetcase.mcp", str(path), "--sheet", "Quote"],
        )
        async with Client(params, read_timeout_seconds=20) as client:
            tools = (await client.list_tools()).tools
            self.assertEqual([tool.name for tool in tools], ["check_delta"])
            self.assertEqual(
                set(tools[0].input_schema["properties"]),
                {"inputs", "output", "step", "expect_change", "tol"},
            )
            data = {"inputs": "B3:B7", "output": "B9", "step": 7, "expect_change": 7}
            for inputs, status in [
                ("B3:B7", "fail"),
                ("B3:B6", "pass"),
                ("A1", "inconclusive"),
            ]:
                data["inputs"] = inputs
                result = await client.call_tool("check_delta", data)
                self.assertFalse(result.is_error, result)
                self.assertEqual(result.structured_content["status"], status)
                self.assertNotIn("420", str(result.content))
                if status == "fail":
                    self.assertEqual(
                        result.structured_content["failures"], [{"input": "B7"}]
                    )
