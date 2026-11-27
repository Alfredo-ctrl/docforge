"""docforge command line. Built for agents: JSON in, JSON out."""

import argparse
import json
import sys

from . import (
    __version__,
    apply_ops,
    convert,
    create_docx,
    describe,
    list_ops,
    markdown_text,
    read_tables,
    read_text,
)


def _fail(msg):
    print(json.dumps({"error": msg}), file=sys.stderr)
    raise SystemExit(1)


def _ok(payload):
    print(json.dumps(payload))


def cmd_edit(args):
    try:
        ops = json.loads(args.ops)
        result = apply_ops(args.input, args.output, ops)
    except (ValueError, RuntimeError, json.JSONDecodeError) as e:
        _fail(str(e))
    _ok(result)


def cmd_ops(args):
    _ok(list_ops())


def cmd_describe(args):
    try:
        result = describe(args.input)
    except ValueError as e:
        _fail(str(e))
    _ok(result)


def cmd_read(args):
    try:
        if args.as_format == "tables":
            result = read_tables(args.input)
        else:
            result = read_text(args.input)
            if args.as_format == "markdown":
                result = {"format": result["format"], "markdown": markdown_text(args.input)}
    except ValueError as e:
        _fail(str(e))
    _ok(result)


def cmd_create(args):
    try:
        structure = json.loads(args.structure)
        result = create_docx(structure, args.output)
    except (ValueError, json.JSONDecodeError) as e:
        _fail(str(e))
    _ok(result)


def cmd_convert(args):
    try:
        result = convert(args.input, args.output)
    except ValueError as e:
        _fail(str(e))
    _ok(result)


def cmd_mcp(args):
    from .mcp_server import run

    run()


def main(argv=None):
    parser = argparse.ArgumentParser(prog="docforge", description="Document editing for AI agents.")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    p_edit = sub.add_parser("edit", help="Apply operations to a .docx and save the result.")
    p_edit.add_argument("-i", "--input", required=True, help="Input .docx path")
    p_edit.add_argument("-o", "--output", required=True, help="Output .docx path")
    p_edit.add_argument("--ops", required=True, help='JSON list of ops, e.g. \'[{"op": "add_paragraph", "text": "hi"}]\'')
    p_edit.set_defaults(func=cmd_edit)

    p_ops = sub.add_parser("ops", help="List every operation with its parameters.")
    p_ops.set_defaults(func=cmd_ops)

    p_desc = sub.add_parser("describe", help="Print document info as JSON.")
    p_desc.add_argument("-i", "--input", required=True, help="Input document path")
    p_desc.set_defaults(func=cmd_describe)

    p_read = sub.add_parser("read", help="Read a document as text (or tables).")
    p_read.add_argument("-i", "--input", required=True, help="Input document path")
    p_read.add_argument("--as", dest="as_format", choices=["text", "markdown", "tables"], default="text",
                        help="Output form: text (default), markdown, or tables")
    p_read.set_defaults(func=cmd_read)

    p_create = sub.add_parser("create", help="Build a .docx from a JSON structure.")
    p_create.add_argument("-o", "--output", required=True, help="Output .docx path")
    p_create.add_argument("--structure", required=True, help='JSON structure, e.g. \'{"title": "Report", "sections": [{"heading": "Intro", "paragraphs": ["..."]}]}\'')
    p_create.set_defaults(func=cmd_create)

    p_conv = sub.add_parser("convert", help="Convert between document formats (docx/txt -> pdf, docx/pdf -> md, docx -> txt).")
    p_conv.add_argument("-i", "--input", required=True, help="Input document path")
    p_conv.add_argument("-o", "--output", required=True, help="Output path; the extension picks the format")
    p_conv.set_defaults(func=cmd_convert)

    p_mcp = sub.add_parser("mcp", help="Start the MCP server on stdio.")
    p_mcp.set_defaults(func=cmd_mcp)

    args = parser.parse_args(argv)
    args.func(args)


if __name__ == "__main__":
    main()
