# docforge

Document editing for AI agents. No GUI, no account, no vendor lock-in: a CLI, a Python API and an MCP server that any agent can drive — Muse, Antigravity, Codex, Claude Code, or a local model.

It works on .docx and .pdf files with python-docx, pypdf and reportlab, so install the package and you are set.

## Install

```sh
pip install docforge
```

## Use it from the terminal

```sh
# what can it do?
docforge ops

# describe a file
docforge describe -i report.docx

# read it as text
docforge read -i report.docx

# edit it: add a section, replace a phrase, set the author
docforge edit -i report.docx -o report-v2.docx --ops '[
  {"op": "add_heading", "text": "Results", "level": 1},
  {"op": "add_paragraph", "text": "The model scored 0.98 F1."},
  {"op": "replace_text", "old": "draft", "new": "final"},
  {"op": "set_metadata", "author": "Alfredo Ramos"}
]'

# build a document from a structure
docforge create -o report.docx --structure '{
  "title": "Weekly report", "author": "Alfredo Ramos",
  "sections": [{"heading": "Summary", "paragraphs": ["All good this week."],
                "table": [["Task", "Status"], ["Build", "Done"]]}]
}'

# convert it
docforge convert -i report.docx -o report.pdf
docforge convert -i report.docx -o report.md
```

Output is JSON, so it is easy to parse:

```json
{"output": "report-v2.docx", "ops_applied": ["add_heading", "add_paragraph", "replace_text", "set_metadata"], "format": "docx", "paragraphs": 5, "words": 42, "tables": 1, "pages": null, "title": null, "author": "Alfredo Ramos"}
```

## How an agent uses it

You translate the user's words into ops. `docforge ops` lists every operation with its parameters, so there is nothing to guess. Examples:

- "add a summary section at the end" -> add_heading, add_paragraph
- "fix the company name everywhere" -> replace_text
- "turn this into a PDF" -> convert
- "what is in this file?" -> describe, read

If the user asks for something that is not an op yet, add it — see CONTRIBUTING.md. That is the whole point: the tool grows with what people ask for.

## Use it from Python

```python
from docforge import apply_ops, create_docx, describe, read_text

print(describe("report.docx"))
print(read_text("report.pdf")["pages"][0])

out = create_docx({
    "title": "Weekly report",
    "sections": [{"heading": "Summary", "paragraphs": ["All good this week."]}],
}, "report.docx")

out = apply_ops("report.docx", "report-v2.docx", [
    {"op": "add_paragraph", "text": "One more thing."},
])
```

## MCP server

Any MCP client can use docforge as tools:

```sh
docforge mcp
```

It speaks MCP over stdio and exposes `edit_document`, `describe_document`, `read_document`, `create_document`, `convert_document` and `list_operations`. Example client config:

```json
{
  "mcpServers": {
    "docforge": {"command": "docforge", "args": ["mcp"]}
  }
}
```

## License

MIT
