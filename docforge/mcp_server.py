"""Minimal MCP server over stdio. No dependencies, plain JSON-RPC.

Tools: edit_document, describe_document, read_document, create_document,
convert_document, list_operations.
"""

import json
import sys

from . import __version__, apply_ops, convert, create_docx, describe, list_ops, read_tables, read_text

TOOLS = [
    {
        "name": "edit_document",
        "description": "Apply a list of document operations to a .docx and save the result. Ops are the same ones list_operations returns.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input": {"type": "string", "description": "Input .docx path"},
                "output": {"type": "string", "description": "Output .docx path"},
                "ops": {"type": "array", "items": {"type": "object"}, "description": "Ops to apply, e.g. [{\"op\": \"add_paragraph\", \"text\": \"hi\"}]"},
            },
            "required": ["input", "output", "ops"],
        },
    },
    {
        "name": "describe_document",
        "description": "Get format, paragraph/word/table counts, pages and title/author of a .docx or .pdf.",
        "inputSchema": {
            "type": "object",
            "properties": {"input": {"type": "string", "description": "Document path"}},
            "required": ["input"],
        },
    },
    {
        "name": "read_document",
        "description": "Read the full plain text of a .docx or .pdf, or its tables with as=tables.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input": {"type": "string", "description": "Document path"},
                "as": {"type": "string", "description": "text (default) or tables", "enum": ["text", "tables"]},
            },
            "required": ["input"],
        },
    },
    {
        "name": "create_document",
        "description": "Build a .docx from a structure dict: title, author, sections with heading, level, paragraphs and table.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "structure": {"type": "object", "description": "Document structure dict"},
                "output": {"type": "string", "description": "Output .docx path"},
            },
            "required": ["structure", "output"],
        },
    },
    {
        "name": "convert_document",
        "description": "Convert between formats: docx/txt -> pdf, docx/pdf -> md, docx -> txt. The output extension picks the format.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input": {"type": "string", "description": "Input document path"},
                "output": {"type": "string", "description": "Output path"},
            },
            "required": ["input", "output"],
        },
    },
    {
        "name": "list_operations",
        "description": "List every operation with its parameters.",
        "inputSchema": {"type": "object", "properties": {}},
    },
]


def _text(payload):
    return {"content": [{"type": "text", "text": json.dumps(payload)}]}


def _call(name, args):
    if name == "list_operations":
        return _text(list_ops())
    if name == "describe_document":
        return _text(describe(args["input"]))
    if name == "read_document":
        if args.get("as") == "tables":
            return _text(read_tables(args["input"]))
        return _text(read_text(args["input"]))
    if name == "edit_document":
        return _text(apply_ops(args["input"], args["output"], args["ops"]))
    if name == "create_document":
        return _text(create_docx(args["structure"], args["output"]))
    if name == "convert_document":
        return _text(convert(args["input"], args["output"]))
    raise ValueError(f"unknown tool '{name}'")


def run():
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            req = json.loads(line)
        except json.JSONDecodeError:
            continue
        method = req.get("method", "")
        req_id = req.get("id")
        if method in ("notifications/initialized", "notifications/cancelled"):
            continue
        if method == "initialize":
            result = {
                "protocolVersion": req.get("params", {}).get("protocolVersion", "2024-11-05"),
                "capabilities": {"tools": {}},
                "serverInfo": {"name": "docforge", "version": __version__},
            }
            resp = {"result": result}
        elif method == "ping":
            resp = {"result": {}}
        elif method == "tools/list":
            resp = {"result": {"tools": TOOLS}}
        elif method == "tools/call":
            try:
                resp = {"result": _call(req["params"]["name"], req["params"].get("arguments", {}))}
            except Exception as e:
                resp = {"result": {"content": [{"type": "text", "text": json.dumps({"error": str(e)})}], "isError": True}}
        else:
            resp = {"error": {"code": -32601, "message": f"method not found: {method}"}}
        if req_id is not None:
            print(json.dumps({"jsonrpc": "2.0", "id": req_id, **resp}), flush=True)
