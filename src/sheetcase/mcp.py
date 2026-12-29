"""Serve redacted checks for one trusted workbook snapshot over stdio."""

import argparse
from pathlib import Path
from typing import Any

from mcp.server import MCPServer

from .cli import MODEL_ERRORS, read_model, redact, verify


def make_server(model):
    server = MCPServer("SheetCase", version="0.1.0", log_level="WARNING")

    @server.tool(structured_output=True)
    def check_delta(
        inputs: str, output: str, step: float, expect_change: float, tol: float = 1e-7
    ) -> dict[str, Any]:
        """Change each input separately. Check an independent expected output delta. Use uppercase A1 cells or a range."""
        args = argparse.Namespace(
            inputs=inputs,
            output=output,
            step=step,
            expect_change=expect_change,
            tol=tol,
            sheet=None,
        )
        try:
            return redact(verify(model, None, args))
        except MODEL_ERRORS:
            return {
                "status": "inconclusive",
                "reason": "Cannot verify the supplied range, rule or numeric output.",
            }

    return server


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("file", type=Path)
    parser.add_argument("--sheet", required=True)
    args = parser.parse_args()
    try:
        model = read_model(args.file, args.sheet)
    except MODEL_ERRORS:
        parser.error("Cannot load this workbook and sheet. Check locally with the CLI.")
    make_server(model).run(transport="stdio")


if __name__ == "__main__":
    main()
