# docforge

Edit Word documents from the terminal: add headings and paragraphs, replace text, set the author. It also reads .docx and .pdf, and converts between .docx, .pdf, .md and .txt.

## Install

```sh
pip install git+https://github.com/Alfredo-ctrl/docforge.git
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

You turn the user's words into ops. `docforge ops` lists every operation with its parameters, so there is nothing to guess.

A real example: the weekly class report. Your notes are rough; the delivery is a .docx with a title, your name, and a PDF copy:

```sh
docforge create -o reporte.docx --structure '{
  "title": "Reporte semanal — Análisis y minería de datos",
  "author": "Alfredo Ramos",
  "sections": [{"heading": "Avance", "paragraphs": ["EDA del dataset terminada: 32,581 filas, 12 columnas."]}]
}'

docforge convert -i reporte.docx -o reporte.pdf
```

Same shape as the usual requests — "add a summary section at the end" -> add_heading, add_paragraph; "fix the company name everywhere" -> replace_text; "turn this into a PDF" -> convert; "what is in this file, as Markdown?" -> read --as markdown; "pull the tables out of it" -> read --as tables.

If a document job is not an op yet, add it following CONTRIBUTING.md — one function, one entry, one test.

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

Any MCP client can use docforge as tools, including create_document:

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
